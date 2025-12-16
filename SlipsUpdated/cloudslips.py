import pandas as pd
import re
import tempfile
from collections import Counter
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit
from PyPDF2 import PdfReader, PdfWriter
from google.cloud import storage
import io

# Initialize the Cloud Storage client
storage_client = storage.Client()

# Function to download a file from Google Cloud Storage
def download_file_from_gcs(bucket_name, source_blob_name):
    bucket = storage_client.bucket(bucket_name)
    blob = bucket.blob(source_blob_name)
    contents = blob.download_as_bytes()
    return io.BytesIO(contents)

# Function to upload a file to Google Cloud Storage
def upload_file_to_gcs(bucket_name, destination_blob_name, content):
    bucket = storage_client.bucket(bucket_name)
    blob = bucket.blob(destination_blob_name)
    blob.upload_from_file(content)

# Main function for Google Cloud Functions
def process_pdf_and_excel(request):
    bucket_name = 'your-gcs-bucket-name'  # Replace with your bucket name
    excel_blob_name = 'path/to/excel.xlsx'  # Replace with the path in your bucket
    pdf_blob_name = 'path/to/pdf.pdf'  # Replace with the path in your bucket
    output_pdf_blob_name = 'path/to/output/Updated_pdf.pdf'  # Replace with desired output path

    # Download Excel and PDF files from GCS
    excel_file = download_file_from_gcs(bucket_name, excel_blob_name)
    pdf_file = download_file_from_gcs(bucket_name, pdf_blob_name)

    # Step 1: Read the Excel file and group items by username (stripped and lowercased)
    excel_data = pd.read_excel(excel_file).fillna('')
    user_items = excel_data.groupby('Name', group_keys=False).apply(lambda x: x[['Item', 'Price']].values.tolist()).to_dict()
    user_items = {k.strip().lower(): v for k, v in user_items.items()}

    # Dictionary to store original usernames and counts
    original_usernames_dict = Counter()

    # Step 2: Read the original PDF and collect usernames
    pdf_reader = PdfReader(pdf_file)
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
                text_after_shipsto = text.split('Ships to:')[1]
                text_combined = ' '.join(text_after_shipsto.strip().split('\n'))
                all_parentheses_matches = re.findall(r'\(([^)]+)\)', text_combined)
                current_username = None

                for match in all_parentheses_matches:
                    if "NEW BUYER!" in match:
                        continue
                    current_username = match.strip().lower()
                    original_usernames_dict[current_username] += 1
                    break

                if current_username is None:
                    output_pages.append(page)
                    page_num += 1
                    continue

                items = user_items.get(current_username, [])
                if items:
                    user_page_pdf_filename = create_user_page(current_username, items, page_size)
                    if user_page_pdf_filename:
                        with open(user_page_pdf_filename, 'rb') as user_pdf:
                            user_page_pdf_reader = PdfReader(user_pdf)
                            for user_page in user_page_pdf_reader.pages:
                                output_pages.append(user_page)
                        Path(user_page_pdf_filename).unlink(missing_ok=True)
                user_pages_dict[current_username] = user_pages_dict.get(current_username, []) + [page_num]
            except IndexError:
                pass

        output_pages.append(page)
        page_num += 1

    # Step 3: Write the output PDF to a temporary file
    temp_output_pdf = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
    pdf_writer = PdfWriter()
    for page in output_pages:
        pdf_writer.add_page(page)
    pdf_writer.write(temp_output_pdf)
    temp_output_pdf.close()

    # Upload the output PDF to GCS
    with open(temp_output_pdf.name, 'rb') as output_pdf_file:
        upload_file_to_gcs(bucket_name, output_pdf_blob_name, output_pdf_file)

    Path(temp_output_pdf.name).unlink(missing_ok=True)  # Clean up

    return 'PDF updated and uploaded successfully.'

# Function to create a PDF page
def create_user_page(username, items, page_size):
    try:
        temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
        filename = temp_pdf.name
        temp_pdf.close()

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

        c.save()
        return filename
    except Exception as e:
        log_info(f"Error creating slip for user '{username}': {e}")
        return None


    # Trigger the download at the end of the script run
output_blob_name = 'path/to/output/Updated_pdf.pdf'
output_file_content = download_file_from_gcs(bucket_name, output_blob_name)

# Save the output locally
with open('/path/to/your/local/directory/Updated_pdf.pdf', 'wb') as f:
    f.write(output_file_content.getvalue())

print("Downloaded and saved the output PDF locally.")
