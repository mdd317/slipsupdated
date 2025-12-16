import pandas as pd
import re
import tempfile
import os
from pathlib import Path
from collections import Counter
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit
import PyPDF2
from PyPDF2 import PdfReader, PdfWriter


# Load the Excel file
excel_path = r'C:\Users\micha\Downloads\exc2.xlsx'
pdf_path = r'C:\Users\micha\Downloads\pd2.pdf'  # Original PDF path
output_pdf_path = r'C:\Users\micha\Downloads\Updated_PDF.pdf'  # Updated PDF path

# Step 1: Read the Excel file and group items by username (stripped and lowercased)
excel_data = pd.read_excel(excel_path).fillna('')
user_items = excel_data.groupby('Name', group_keys=False).apply(lambda x: x[['Item', 'Price']].values.tolist()).to_dict()

# Normalize the keys in user_items to prevent mismatches
user_items = {k.strip().lower(): v for k, v in user_items.items()}

# Dictionary to store original usernames and counts
original_usernames_dict = Counter()

# Logging function to track operations
def log_info(message):
    print(f"[INFO] {message}")

# Function to create a PDF page with user's items and handle page overflow
def create_user_page(username, items, page_size):
    try:
        temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
        filename = temp_pdf.name
        temp_pdf.close()

        # Create and write to the PDF
        c = canvas.Canvas(filename, pagesize=page_size)
        width, height = page_size
        c.setFont("Helvetica-Bold", 12)
        c.drawString(20, height - 30, f"Items for user: {username}")

        y = height - 50
        c.setFont("Helvetica-Bold", 10)
        c.drawString(20, y, "No.")
        c.drawString(50, y, "Item")
        c.drawString(width - 50, y, "Price")
        y -= 15
        c.setFont("Helvetica", 10)
        max_item_width = width - 120

        for idx, (item, price) in enumerate(items, 1):
            item = str(item)
            c.drawString(20, y, str(idx))
            item_lines = simpleSplit(item, 'Helvetica', 10, max_item_width)
            line_y = y
            for line in item_lines:
                c.drawString(50, line_y, line)
                line_y -= 12
                if line_y < 30:
                    c.showPage()
                    line_y = height - 30
                    c.setFont("Helvetica-Bold", 12)
                    c.drawString(20, line_y, f"Items for user: {username}")
                    line_y -= 20
                    c.setFont("Helvetica-Bold", 10)
                    c.drawString(20, line_y, "No.")
                    c.drawString(50, line_y, "Item")
                    c.drawString(width - 50, line_y, "Price")
                    line_y -= 15
                    c.setFont("Helvetica", 10)
            c.drawRightString(width - 50, y, str(price))
            y = line_y - 5

        c.save()  # Save and close the canvas
        return filename
    except Exception as e:
        log_info(f"Error creating slip for user '{username}': {e}")
        return None

# Step 2: Read the original PDF and collect usernames
pdf_reader = PdfReader(pdf_path)
output_pages = []
user_pages_dict = {}  # Track assigned pages for each user

page_num = 0
total_pages = len(pdf_reader.pages)

while page_num < total_pages:
    page = pdf_reader.pages[page_num]
    text = page.extract_text()

    page_media_box = page.mediabox
    page_width = float(page_media_box.width)
    page_height = float(page_media_box.height)
    page_size = (page_width, page_height)

    if 'Ships to:' in text:
        try:
            # Convert the whole "Ships to:" section text into a single string
            text_after_shipsto = text.split('Ships to:')[1]
            text_combined = ' '.join(text_after_shipsto.strip().split('\n'))

            # Find all parentheses content
            all_parentheses_matches = re.findall(r'\(([^)]+)\)', text_combined)
            current_username = None

            # Loop over all matches and skip "(NEW BUYER!)" if it appears
            for match in all_parentheses_matches:
                if "NEW BUYER!" in match:
                    continue  # Skip "NEW BUYER!" and proceed to the next match
                current_username = match.strip().lower()
                original_usernames_dict[current_username] += 1
                break  # Exit loop after finding the first valid username

            if current_username is None:
                # Move to the next page if no valid username found
                output_pages.append(page)
                page_num += 1
                continue

            # Handle adding items for the current user
            items = user_items.get(current_username, [])
            if items:
                log_info(f"Adding slip for user '{current_username}' on page {page_num + 1}")
                user_page_pdf_filename = create_user_page(current_username, items, page_size)
                if user_page_pdf_filename:
                    user_page_pdf_reader = PdfReader(user_page_pdf_filename)
                    for user_page in user_page_pdf_reader.pages:
                        output_pages.append(user_page)
                    del user_page_pdf_reader  # Explicitly delete reader
                    Path(user_page_pdf_filename).unlink(missing_ok=True)  # Delete using Pathlib
                else:
                    log_info(f"Failed to create slip for user '{current_username}'")
            else:
                log_info(f"No items found for user '{current_username}', skipping slip creation.")

            user_pages_dict[current_username] = user_pages_dict.get(current_username, []) + [page_num]

        except IndexError:
            pass

    # Append the original page (either because it's not a "Ships to" page or already processed)
    output_pages.append(page)
    page_num += 1

# Final clean-up of the reader
del pdf_reader







# Step 3: Write the output PDF with proper page order and handling
pdf_writer = PdfWriter()
for page_index, page in enumerate(output_pages):
    pdf_writer.add_page(page)
    log_info(f"Writing page {page_index + 1}")

with open(output_pdf_path, 'wb') as f_out:
    pdf_writer.write(f_out)
del pdf_writer  # Explicitly delete the writer

print("PDF updated successfully.")

# Function to compare usernames from the attached slips in updated PDF against original usernames
def compare_usernames_in_attached_slips(original_usernames_dict, pdf_path):
    attached_slip_usernames = Counter()

    pdf_reader = PdfReader(pdf_path)
    total_pages = len(pdf_reader.pages)

    for page_num in range(total_pages):
        page = pdf_reader.pages[page_num]
        text = page.extract_text()

        # Look for pages created by the script's slips (e.g., containing "Items for user:")
        if "Items for user:" in text:
            # Extract username from the custom slip
            username_line = text.split("Items for user:")[1].strip().split('\n')[0]
            username = username_line.strip().lower()
            if username:
                attached_slip_usernames[username] += 1
                log_info(f"Extracted attached slip username: '{username}' on page {page_num + 1}")

    # Compare the attached slip usernames with the original usernames
    discrepancies = {}
    for username, count in original_usernames_dict.items():
        if attached_slip_usernames[username] != count:
            discrepancies[username] = {
                'original_count': count,
                'attached_slip_count': attached_slip_usernames.get(username, 0)
            }

    if discrepancies:
        print("Discrepancies found in attached slips:")
        for username, counts in discrepancies.items():
            print(f"Username '{username}': original count = {counts['original_count']}, attached slip count = {counts['attached_slip_count']}")
    else:
        print("All usernames from attached slips match the original usernames.")

# Run the comparison on attached slips
compare_usernames_in_attached_slips(original_usernames_dict, output_pdf_path)
