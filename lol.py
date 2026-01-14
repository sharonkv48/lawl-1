import logging
import azure.functions as func
import os
import glob
import base64
import extract_msg
from weasyprint import HTML, CSS
from bs4 import BeautifulSoup
from datetime import datetime

# --- CONFIGURATION ---
# You can hardcode paths here, or use os.environ to get them from App Settings
# Example for Azure Mounted Shares: "/mount/input" and "/mount/output"
DEFAULT_INPUT_DIR = "/tmp/email_input" 
DEFAULT_OUTPUT_DIR = "/tmp/pdf_output"

def get_base64_image(data, content_type="image/png"):
    """Helper: Converts raw image bytes to base64 for HTML embedding."""
    if not data: return None
    b64_str = base64.b64encode(data).decode('utf-8')
    return f"data:{content_type};base64,{b64_str}"

def clean_cid_key(cid):
    """Helper: Cleans Outlook Content-IDs (removes < >)."""
    if cid: return cid.strip('<> \t\n\r')
    return None

def process_msg_file(file_path):
    """Parses a single .msg file and extracts HTML + Images."""
    try:
        msg = extract_msg.Message(file_path)
        
        # 1. Extract HTML Body
        html_body = msg.htmlBody
        if isinstance(html_body, bytes):
            html_body = html_body.decode('utf-8', errors='ignore')
        
        # Fallback if no HTML found
        if not html_body:
            html_body = f"<pre>{msg.body}</pre>"

        # 2. Extract Embedded Images (CID)
        images_map = {}
        for attachment in msg.attachments:
            cid = getattr(attachment, 'cid', None) or getattr(attachment, 'contentId', None)
            if cid:
                cid = clean_cid_key(cid)
                mime = getattr(attachment, 'mimetype', 'image/png')
                images_map[cid] = get_base64_image(attachment.data, mime)

        # 3. Metadata
        meta = {
            "subject": msg.subject or "No Subject",
            "from": msg.sender or "Unknown",
            "to": msg.to or "Unknown",
            "date": str(msg.date) if msg.date else str(datetime.now())
        }
        msg.close()
        return html_body, images_map, meta

    except Exception as e:
        logging.error(f"Failed to parse MSG: {file_path} - Error: {e}")
        return None, None, None

def render_pdf(html_body, images_map, metadata, output_path):
    """Generates a high-fidelity PDF using WeasyPrint."""
    
    # 1. Clean HTML & Inject Images
    if not html_body: return
    soup = BeautifulSoup(html_body, 'html.parser')

    # Replace cid: references with base64 images
    for img in soup.find_all('img'):
        src = img.get('src', '')
        if src.startswith('cid:'):
            cid = clean_cid_key(src.replace('cid:', ''))
            if cid in images_map:
                img['src'] = images_map[cid]

    # Remove Outlook-specific junk tags
    for tag in soup.find_all(True):
        if ':' in tag.name: tag.unwrap()

    clean_html = str(soup)

    # 2. Apply CSS for "Print View" Alignment
    css = CSS(string="""
        @page { size: A4; margin: 1.5cm; }
        body { font-family: 'Segoe UI', Arial, sans-serif; font-size: 10pt; line-height: 1.4; }
        
        /* Header Block */
        .header-container { 
            background: #f4f4f4; padding: 15px; 
            border-bottom: 2px solid #333; margin-bottom: 20px; 
        }
        .header-row { margin-bottom: 5px; }
        .label { font-weight: bold; width: 80px; display: inline-block; color: #444; }
        
        /* Content Fixes */
        img { max-width: 100% !important; height: auto; display: block; }
        table { width: 100% !important; border-collapse: collapse; table-layout: fixed; }
        td, th { word-wrap: break-word; overflow-wrap: break-word; }
        a { color: #0066cc; text-decoration: none; word-wrap: break-word; }
        pre { white-space: pre-wrap; background: #eee; padding: 10px; }
    """)

    # 3. Build Full HTML
    full_doc = f"""
    <!DOCTYPE html>
    <html>
    <head><meta charset="utf-8"></head>
    <body>
        <div class="header-container">
            <div class="header-row"><span class="label">Subject:</span> {metadata['subject']}</div>
            <div class="header-row"><span class="label">From:</span> {metadata['from']}</div>
            <div class="header-row"><span class="label">To:</span> {metadata['to']}</div>
            <div class="header-row"><span class="label">Date:</span> {metadata['date']}</div>
        </div>
        <div class="email-body">
            {clean_html}
        </div>
    </body>
    </html>
    """

    # 4. Save PDF
    HTML(string=full_doc).write_pdf(output_path, stylesheets=[css])

def main(req: func.HttpRequest) -> func.HttpResponse:
    logging.info("Python http trigger function processed a request.")

    # 1. Define Folders
    # You can change these to specific paths provided by your team
    INPUT_FOLDER = os.environ.get('INPUT_FOLDER_PATH', DEFAULT_INPUT_DIR)
    OUTPUT_FOLDER = os.environ.get('OUTPUT_FOLDER_PATH', DEFAULT_OUTPUT_DIR)

    if not os.path.exists(INPUT_FOLDER):
        return func.HttpResponse(f"Error: Input folder does not exist: {INPUT_FOLDER}", status_code=400)
    
    if not os.path.exists(OUTPUT_FOLDER):
        try:
            os.makedirs(OUTPUT_FOLDER)
        except Exception as e:
            return func.HttpResponse(f"Error: Cannot create output folder: {e}", status_code=500)

    processed_count = 0
    errors = []

    # 2. Iterate and Process
    # We look for all .msg files in the input folder
    files = glob.glob(os.path.join(INPUT_FOLDER, '*.msg'))
    
    if not files:
        return func.HttpResponse(f"No .msg files found in {INPUT_FOLDER}", status_code=200)

    for file_path in files:
        try:
            file_name = os.path.basename(file_path)
            name_only = os.path.splitext(file_name)[0]
            output_pdf_path = os.path.join(OUTPUT_FOLDER, f"{name_only}.pdf")

            logging.info(f"Processing: {file_name}")

            # Parse
            html, imgs, meta = process_msg_file(file_path)
            
            # Render
            if html:
                render_pdf(html, imgs, meta, output_pdf_path)
                processed_count += 1
            else:
                errors.append(f"Could not extract HTML from {file_name}")

        except Exception as e:
            error_msg = f"Error converting {file_name}: {str(e)}"
            logging.error(error_msg)
            errors.append(error_msg)

    # 3. Return Summary
    return func.HttpResponse(
        f"Conversion Complete. Processed: {processed_count}. Errors: {len(errors)}.\nDetails: {errors}",
        status_code=200
    )