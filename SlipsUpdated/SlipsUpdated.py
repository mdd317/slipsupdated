import pandas as pd
from fpdf import FPDF
from PyPDF2 import PdfReader, PdfWriter
import re

# Load the Excel file
#excel_path = r'C:\Users\micha\Downloads\excel.xlsx'
excel_path = r"/Users/xanderkicks/Downloads/Slips/excel.xlsx" # Update with your file path
#pdf_path = r'C:\Users\micha\Downloads\pdf.pdf'
pdf_path = r"/Users/xanderkicks/Downloads/Slips/pdf.pdf"  
#output_pdf_path = r'C:\Users\micha\Downloads\Updated_PDF.pdf'
output_pdf_path = r"/Users/xanderkicks/Downloads/Slips/Updated_pdf.pdf"

df = pd.read_excel(excel_path)

# Column names in the Excel file
name_column = 'Name'
product_column = 'Item'
price_column = 'Price'

# Function to remove non-ASCII characters
def remove_non_ascii(text, context="Unknown context"):
    try:
        if not isinstance(text, str):
            text = str(text)
        return re.sub(r'[^\x00-\x7F]+', '', text)
    except Exception as e:
        raise

# Function to create a PDF page with items for a specific nickname, with specific dimensions
def create_item_page(nickname, items, width, height, is_duplicate=False):
    pdf = FPDF(unit='pt', format=[width, height])
    pdf.add_page()
    pdf.set_font("Arial", size=8)

    nickname_box_height = 25
    nickname_box_y = 20
    nickname_box_margin = 5
    nickname_box_width = width * 0.7

    if is_duplicate:
        pdf.set_line_width(1.5)
        pdf.set_draw_color(0, 0, 0)
        pdf.rect(
            (width - nickname_box_width) / 2,
            nickname_box_y - nickname_box_margin,
            nickname_box_width,
            nickname_box_height + 2 * nickname_box_margin
        )

    pdf.set_xy((width - nickname_box_width) / 2 + nickname_box_margin, nickname_box_y)
    pdf.cell(nickname_box_width - 2 * nickname_box_margin, nickname_box_height,
             txt=f"Items for {remove_non_ascii(nickname, context=f'Nickname on page')}", ln=True, align="C")

    available_height = height - (nickname_box_y + nickname_box_height + 40)
    line_height = 15
    max_lines_per_page = int(available_height / line_height)

    pdf.set_xy(nickname_box_margin, nickname_box_y + nickname_box_height + 10)

    for i, item in enumerate(items):
        if i > 0 and i % max_lines_per_page == 0:
            pdf.add_page()
            pdf.set_xy(nickname_box_margin, 10)

        item_text = f"{i + 1}. Product: {remove_non_ascii(item['Item'], context=f'Item for {nickname}')}," \
                    f" Price: ${item['Price']}"
        pdf.multi_cell(0, line_height, txt=item_text)

    return pdf

# Function to extract nickname using regex
def extract_nickname(page_content):
    # Remove non-ASCII characters
    page_content = remove_non_ascii(page_content)

    # Check if 'Ships to:' is in the page content
    if 'Ships to:' not in page_content:
        return None

    # Use regex to extract the nickname
    # This regex looks for 'Ships to:' followed by any characters, then a '(', then captures the nickname until ')'
    match = re.search(r'Ships to:.*?\(\s*(.*?)\s*\)', page_content, re.DOTALL)
    if match:
        nickname = match.group(1).strip().lower()
        return nickname
    else:
        return None

# Function to count occurrences of nicknames in a PDF
def count_nickname_occurrences(pdf_path, nicknames):
    input_pdf = PdfReader(open(pdf_path, 'rb'))
    nickname_count = {nickname: 0 for nickname in nicknames}
    for page_num in range(len(input_pdf.pages)):
        page = input_pdf.pages[page_num]
        text = page.extract_text()
        if text:
            text = remove_non_ascii(text)
            for nickname in nicknames:
                if nickname in text:
                    nickname_count[nickname] += 1
    return nickname_count

# Function to create the updated PDF with item pages and check for duplicates
def create_updated_pdf(excel_path, pdf_path, output_pdf_path, nickname_count):
    # Read the original PDF
    input_pdf = PdfReader(open(pdf_path, 'rb'))
    output_pdf = PdfWriter()

    # Extract the page size from the first page of the PDF
    first_page = input_pdf.pages[0]
    page_width = float(first_page.mediabox.right)
    page_height = float(first_page.mediabox.top)

    # Extract nicknames from the PDF and create a dictionary to store items for each nickname
    nicknames = []
    page_nicknames = {}  # Map page numbers to nicknames
    for page_num in range(len(input_pdf.pages)):
        page = input_pdf.pages[page_num]
        text = page.extract_text()
        if text:
            nickname = extract_nickname(text)
            if nickname:
                print(f"Page {page_num}: Extracted nickname: {nickname}")
                page_nicknames[page_num] = nickname
                if nickname not in nicknames:
                    nicknames.append(nickname)
            else:
                print(f"Page {page_num}: No nickname found.")

    # Create a dictionary to store items for each nickname
    items_dict = {nickname: [] for nickname in nicknames}

    # Fill the dictionary with items from the Excel file
    for _, row in df.iterrows():
        nickname = str(row[name_column]).strip().lower()  # Normalize to lowercase for consistent matching
        if nickname in items_dict:
            items_dict[nickname].append({
                'Item': row[product_column],
                'Price': row[price_column]
            })

    # Track seen nicknames to identify duplicates
    seen_nicknames = set()

    # Insert the item pages above each label page
    for page_num in range(len(input_pdf.pages)):
        page = input_pdf.pages[page_num]
        nickname = page_nicknames.get(page_num, None)
        if nickname:
            print(f"Processing page {page_num}, nickname: {nickname}")
            # Ensure the nickname is correctly mapped and avoid duplicate processing
            if nickname in items_dict:
                if nickname not in seen_nicknames:
                    seen_nicknames.add(nickname)  # Mark this nickname as processed
                    items = items_dict[nickname]
                    is_duplicate = nickname_count.get(nickname, 0) > 1  # Check for duplicates
                    if is_duplicate:
                        print(f"Duplicate nickname found: {nickname}")

                    item_page_pdf = create_item_page(nickname, items, page_width, page_height, is_duplicate=is_duplicate)
                    item_page_path = f'{nickname}_items.pdf'
                    item_page_pdf.output(item_page_path, 'F')

                    item_page = PdfReader(open(item_page_path, 'rb')).pages[0]
                    output_pdf.add_page(item_page)
                else:
                    print(f"Nickname {nickname} already processed.")
            else:
                print(f"Nickname {nickname} not found in items_dict.")
        else:
            print(f"No nickname to process for page {page_num}.")

        output_pdf.add_page(page)

    # Save the new PDF with added pages
    with open(output_pdf_path, 'wb') as f:
        output_pdf.write(f)

    print(f'Updated PDF saved as {output_pdf_path}')
    return nicknames


###### PATHS

######################################################
output_pdf_path = r'C:\Users\micha\Downloads\Updated_PDF3.pdf'

#output_pdf_path = r"/Users/xanderkicks/Downloads/Slips/Updated_pdf.pdf"

nickname_count = {nickname: 0 for nickname in df[name_column].unique()}

# Create the updated PDF
nicknames = create_updated_pdf(excel_path, pdf_path, output_pdf_path, nickname_count)

# Count occurrences to check for duplicates
nickname_count = count_nickname_occurrences(output_pdf_path, nicknames)

# Check for unjustified duplicates
rerun_needed = False
for nickname, count in nickname_count.items():
    if count > 2:
        print(f"Detected more than 2 occurrences for nickname: {nickname}. Adjusting process to prevent duplicates.")
        rerun_needed = True

if rerun_needed:
    print("Duplicate handling should be reviewed within the PDF generation process to prevent continuous reruns.")
else:
    print("PDF generated without exceeding duplicate limits.")