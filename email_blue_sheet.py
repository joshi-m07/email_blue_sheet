import imaplib
import email
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import smtplib
import os
import base64
from datetime import datetime, timedelta
import logging
import json
import re
import hashlib


# For PDF processing
PyPDF2 = None
fitz = None
try:
    import PyPDF2
    import fitz  # PyMuPDF - alternative for better text extraction
    PDF_AVAILABLE = True
except ImportError:
    print("PDF processing unavailable. Install with: pip install PyPDF2 PyMuPDF")
    PDF_AVAILABLE = False


# For image processing (OCR) - Made optional due to dependency conflicts
Image = None
pytesseract = None
cv2 = None
try:
    from PIL import Image
    import pytesseract
    import cv2
    import numpy as np
    OCR_AVAILABLE = True
    
    # Configure tesseract path (update this path based on your installation)
    try:
        pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    except:
        pass
        
except ImportError:
    print("OCR processing unavailable. Install with: pip install pillow pytesseract opencv-python")
    OCR_AVAILABLE = False


class EmailProcessor:
    def __init__(self, email_server, email_user, email_pass, smtp_server=None, smtp_port=587, use_ssl=True):
        self.server = email_server
        self.user = email_user
        self.password = email_pass
        self.smtp_server = smtp_server or email_server.replace('imap', 'smtp')
        self.smtp_port = smtp_port
        self.use_ssl = use_ssl
        self.mail = None
        
        # Enhanced conversation tracking with customer-based sequencing
        self.customer_conversations = {}  # customer_name -> list of conversation data
        self.processed_email_ids = set()  # Track processed email IDs
        self.customer_sequence = {}  # customer_name -> sequence_number
        
        # Set up logging
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('email_processor.log'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        # Create directories
        self.create_directories()
        
        # Load existing customer data
        self.load_customer_conversations()
    
    def create_directories(self):
        """Create necessary directories"""
        directories = ['customer_data', 'attachments', 'reports', 'customer_enquiries']
        for directory in directories:
            os.makedirs(directory, exist_ok=True)
    
    def load_customer_conversations(self):
        """Load existing customer conversation data"""
        try:
            customer_data_file = os.path.join('customer_data', 'customer_conversations.json')
            if os.path.exists(customer_data_file):
                with open(customer_data_file, 'r', encoding='utf-8') as f:
                    saved_data = json.load(f)
                    self.customer_conversations = saved_data.get('conversations', {})
                    self.customer_sequence = saved_data.get('sequences', {})
                    self.processed_email_ids = set(saved_data.get('processed_ids', []))
                self.logger.info("Loaded existing customer conversation data")
        except Exception as e:
            self.logger.error(f"Error loading customer data: {str(e)}")
    
    def save_customer_conversations(self):
        """Save customer conversation data"""
        try:
            customer_data_file = os.path.join('customer_data', 'customer_conversations.json')
            save_data = {
                'conversations': self.customer_conversations,
                'sequences': self.customer_sequence,
                'processed_ids': list(self.processed_email_ids),
                'last_updated': datetime.now().isoformat()
            }
            with open(customer_data_file, 'w', encoding='utf-8') as f:
                json.dump(save_data, f, indent=2, ensure_ascii=False)
            self.logger.info("Saved customer conversation data")
        except Exception as e:
            self.logger.error(f"Error saving customer data: {str(e)}")
    
    def test_email_connection(self):
        """Test email connection before main operations"""
        try:
            mail = imaplib.IMAP4_SSL(self.server)
            mail.login(self.user, self.password)
            mail.select('inbox')
            print("✅ Email connection test successful!")
            mail.logout()
            return True
        except Exception as e:
            print(f"❌ Email connection test failed: {e}")
            print("Please check:")
            print("1. Email credentials are correct")
            print("2. App Password is enabled for Gmail")
            print("3. IMAP is enabled in Gmail settings")
            return False
    
    def connect_to_email(self):
        """Connect to email server with improved error handling"""
        try:
            self.mail = imaplib.IMAP4_SSL(self.server)
            self.mail.login(self.user, self.password)
            self.mail.select('inbox')
            self.logger.info("Successfully connected to email server")
            return True
        except imaplib.IMAP4.error as e:
            if "authentication failed" in str(e).lower():
                self.logger.error("Authentication failed - check email credentials and App Password")
                print("❌ Authentication Error:")
                print("1. Make sure you're using an App Password (not regular password)")
                print("2. Enable 2-Factor Authentication in Gmail")
                print("3. Generate App Password in Google Account settings")
            else:
                self.logger.error(f"IMAP error: {str(e)}")
            return False
        except Exception as e:
            self.logger.error(f"Failed to connect to email: {str(e)}")
            return False
    
    def close_connection(self):
        """Close email connection"""
        try:
            if self.mail:
                self.mail.close()
                self.mail.logout()
                self.logger.info("Email connection closed")
        except Exception as e:
            self.logger.error(f"Error closing email connection: {str(e)}")
    
    def get_top_email(self):
        """Get the most recent email"""
        try:
            # Search for all emails
            result, email_ids = self.mail.search(None, 'ALL')
            if result != 'OK':
                self.logger.error("Failed to search emails")
                return None
            
            # Get the latest email ID
            email_id_list = email_ids[0].split()
            if not email_id_list:
                self.logger.info("No emails found")
                return None
            
            latest_email_id = email_id_list[-1]
            
            # Fetch the email
            result, email_data = self.mail.fetch(latest_email_id, '(RFC822)')
            if result != 'OK':
                self.logger.error("Failed to fetch email")
                return None
            
            # Parse the email
            email_message = email.message_from_bytes(email_data[0][1])
            
            # Extract email details
            email_details = self.extract_email_details(email_message)
            
            return email_details
            
        except Exception as e:
            self.logger.error(f"Error getting email: {str(e)}")
            return None
    
    def extract_text_from_pdf(self, file_path):
        """Enhanced PDF text extraction with multiple fallback methods"""
        if not PDF_AVAILABLE:
            return "PDF processing not available. Install with: pip install PyPDF2 PyMuPDF"
        
        if not os.path.exists(file_path):
            return f"PDF file not found: {file_path}"
        
        text = ""
        try:
            # Method 1: Try with PyMuPDF first (better for complex PDFs)
            if fitz:
                doc = fitz.open(file_path)
                for page_num in range(len(doc)):
                    page = doc.load_page(page_num)
                    page_text = page.get_text()
                    if page_text:
                        text += f"--- Page {page_num + 1} ---\n{page_text}\n"
                doc.close()
                
                if text.strip():
                    self.logger.info(f"PDF text extracted using PyMuPDF: {len(text)} characters")
                    return text
            
            # Method 2: Fallback to PyPDF2
            if PyPDF2:
                with open(file_path, 'rb') as file:
                    pdf_reader = PyPDF2.PdfReader(file)
                    
                    if pdf_reader.is_encrypted:
                        return "PDF is password protected and cannot be read"
                    
                    for page_num, page in enumerate(pdf_reader.pages):
                        try:
                            page_text = page.extract_text()
                            if page_text:
                                text += f"--- Page {page_num + 1} ---\n{page_text}\n"
                        except Exception as page_error:
                            self.logger.warning(f"Error reading page {page_num + 1}: {page_error}")
                            continue
                
                if text.strip():
                    self.logger.info(f"PDF text extracted using PyPDF2: {len(text)} characters")
                    return text
            
            return "No text could be extracted from PDF (may be image-based)"
            
        except Exception as e:
            self.logger.error(f"Error extracting text from PDF: {str(e)}")
            return f"Error reading PDF: {str(e)}"
    
    def extract_text_from_image(self, file_path):
        """Enhanced image OCR with preprocessing"""
        if not OCR_AVAILABLE:
            return "OCR processing not available. Install with: pip install pillow pytesseract opencv-python"
        
        if not os.path.exists(file_path):
            return f"Image file not found: {file_path}"
        
        try:
            # Method 1: Try with OpenCV preprocessing
            if cv2:
                img = cv2.imread(file_path)
                if img is None:
                    return f"Could not read image file: {file_path}"
                
                # Convert to grayscale
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                
                # Apply preprocessing to improve OCR accuracy
                gray = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
                
                # Additional noise removal
                kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2))
                gray = cv2.morphologyEx(gray, cv2.MORPH_CLOSE, kernel)
                
                text = pytesseract.image_to_string(gray, config='--psm 6')
            else:
                # Method 2: Fallback to PIL only
                img = Image.open(file_path)
                text = pytesseract.image_to_string(img, config='--psm 6')
            
            if text.strip():
                self.logger.info(f"Image OCR extracted: {len(text)} characters from {file_path}")
                return text.strip()
            else:
                return f"No text detected in image: {file_path}"
            
        except Exception as e:
            self.logger.error(f"Error extracting text from image: {str(e)}")
            return f"Error reading image: {str(e)}"
    
    def process_attachment(self, part, email_details):
        """Enhanced attachment processing with better error handling"""
        try:
            filename = part.get_filename()
            if filename:
                # Create safe filename
                safe_filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
                filepath = os.path.join('attachments', safe_filename)
                
                # Save attachment
                payload = part.get_payload(decode=True)
                if payload:
                    with open(filepath, 'wb') as f:
                        f.write(payload)
                    
                    email_details['attachments'].append(filepath)
                    
                    # Extract text based on file type
                    extracted_text = ""
                    file_ext = os.path.splitext(filename)[1].lower()
                    
                    print(f"📎 Processing attachment: {filename} ({file_ext})")
                    
                    if file_ext == '.pdf':
                        extracted_text = self.extract_text_from_pdf(filepath)
                    elif file_ext in ['.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.gif']:
                        extracted_text = self.extract_text_from_image(filepath)
                    elif file_ext in ['.txt', '.csv']:
                        # Handle text files
                        try:
                            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                                extracted_text = f.read()
                        except Exception:
                            extracted_text = "Could not read text file"
                    else:
                        extracted_text = f"Unsupported file type for text extraction: {file_ext}"
                    
                    # Store attachment details
                    attachment_info = {
                        'filename': filename,
                        'filepath': filepath,
                        'file_type': file_ext,
                        'file_size': len(payload),
                        'extracted_text': extracted_text
                    }
                    email_details['attachment_details'].append(attachment_info)
                    
                    if extracted_text and not extracted_text.startswith(('Error', 'Unsupported', 'No text')):
                        print(f"✅ Text extracted from {filename}: {len(extracted_text)} characters")
                    else:
                        print(f"⚠️  {extracted_text}")
                    
                    self.logger.info(f"Processed attachment: {filename}")
                
        except Exception as e:
            self.logger.error(f"Error processing attachment: {str(e)}")
            print(f"❌ Error processing attachment: {str(e)}")
    
    def get_customer_enquiry_template(self):
        """Template for customer enquiry information"""
        return {
            "customer_enquiry_details": {
                # MANDATORY from Customer
                "name_of_customer": {"value": "", "required": True, "field_name": "Name of the Customer"},
                "rep_name": {"value": "", "required": True, "field_name": "Rep. Name"},
                "enquiry_reference": {"value": "", "required": True, "field_name": "Enquiry Reference"},
                "product_required": {"value": "", "required": True, "field_name": "Product Required"},
                "quantity": {"value": "", "required": True, "field_name": "Quantity"},
                "delivery_schedule": {"value": "", "required": True, "field_name": "Delivery Schedule"},
                "gst_number": {"value": "", "required": True, "field_name": "GST Number"},
                
                # OPTIONAL from Customer
                "quotation_no_date": {"value": "", "required": False, "field_name": "Quotation No. / Date (if referring to previous quote)"},
                "discount_expectations": {"value": "", "required": False, "field_name": "Discount Expectations"}
            }
        }
    
    def extract_customer_enquiry_data(self, text, enquiry_data):
        """Extract customer information using improved regex patterns"""
        print("\n" + "=" * 60)
        print("EXTRACTING CUSTOMER ENQUIRY INFORMATION")
        print("=" * 60)
        
        # 1. Customer Name (MANDATORY)
        customer_patterns = [
            r'Name\s+of\s+the\s+Customer\s*:\s*([A-Za-z\s&.]+)',
            r'(?:^|\n)(?:name|customer|client|company)\s*:\s*([A-Za-z\s&.]+)(?:\n|$)',
            r'(?:customer|client|company)\s*[\s:=]+([A-Z][A-Za-z\s&.]+(?:LTD|LIMITED|ENTERPRISES|SYSTEMS|COMPANY|CORP|INC|INDUSTRIES))',
        ]
        
        customer_found = False
        for pattern in customer_patterns:
            matches = re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)
            for match in matches:
                clean_name = match.strip()
                if len(clean_name) > 1 and not clean_name.isdigit():
                    enquiry_data['customer_enquiry_details']['name_of_customer']['value'] = clean_name
                    print(f"✅ Customer Name Found: {clean_name}")
                    customer_found = True
                    break
            if customer_found:
                break
        
        if not customer_found:
            print("❌ Customer Name: Not found (MANDATORY)")
        
        # Add other extraction patterns here (rep_name, enquiry_reference, etc.)
        # [Copy the rest of the extraction logic from your original code]
        
        return enquiry_data
    
    def extract_enquiry_data(self, email_details):
        """Extract customer enquiry data only"""
        # Initialize enquiry template
        enquiry_data = self.get_customer_enquiry_template()
        
        # Combine all text sources
        all_text = email_details['body_text']
        
        # Add attachment text
        for attachment in email_details['attachment_details']:
            if attachment['extracted_text']:
                all_text += "\n" + attachment['extracted_text']
        
        # Extract customer enquiry data
        enquiry_data = self.extract_customer_enquiry_data(all_text, enquiry_data)
        
        return enquiry_data
    
    def extract_customer_name_early(self, text):
        """Extract customer name early"""
        customer_patterns = [
            r'Name\s+of\s+the\s+Customer\s*:\s*([A-Za-z]+)',
            r'(?:^|\n)name\s*:\s*([A-Za-z]+)(?:\s|$|\n)',
            r'(?:customer|client|company)\s*:\s*([A-Za-z\s]+)(?:\n|$)',
        ]
        
        for pattern in customer_patterns:
            matches = re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)
            for match in matches:
                clean_name = match.strip()
                if len(clean_name) > 1 and not clean_name.isdigit():
                    return re.sub(r'\s+', ' ', clean_name).title()
        
        return None
    
    def get_email_unique_id(self, email_message):
        """Generate unique ID for email"""
        message_id = email_message.get('Message-ID', '')
        date = email_message.get('Date', '')
        sender = email_message.get('From', '')
        subject = email_message.get('Subject', '')
        
        unique_string = f"{message_id}_{date}_{sender}_{subject}"
        return hashlib.md5(unique_string.encode()).hexdigest()[:12]
    
    def is_reply_email(self, subject):
        """Check if email is a reply"""
        return bool(re.match(r'(RE:|re:)', subject.strip()))
    
    def extract_email_details(self, email_message):
        """Extract email details and customer enquiry information"""
        
        email_unique_id = self.get_email_unique_id(email_message)
        
        if email_unique_id in self.processed_email_ids:
            print(f"⚠️ Email {email_unique_id} already processed. Skipping.")
            return None
        
        email_details = {
            'sender': email_message.get('From', ''),
            'sender_name': email.utils.parseaddr(email_message.get('From', ''))[0],
            'sender_email': email.utils.parseaddr(email_message.get('From', ''))[1],
            'recipient': email_message.get('To', ''),
            'subject': email_message.get('Subject', ''),
            'date': email_message.get('Date', ''),
            'message_id': email_message.get('Message-ID', ''),
            'email_unique_id': email_unique_id,
            'body_text': '',
            'body_html': '',
            'attachments': [],
            'attachment_details': [],
            'enquiry_data': None,
            'missing_information': [],
            'is_reply': False,
            'customer_name': None,
            'sequence_number': 1,
            'combined_with_previous': False
        }
        
        email_details['is_reply'] = self.is_reply_email(email_details['subject'])
        
        print("\n" + "=" * 80)
        print("CUSTOMER ENQUIRY PROCESSING STARTED")
        print("=" * 80)
        print(f"Email ID: {email_unique_id}")
        print(f"From: {email_details['sender']}")
        print(f"Subject: {email_details['subject']}")
        print(f"Is Reply: {'Yes' if email_details['is_reply'] else 'No'}")
        
        # Extract body content
        if email_message.is_multipart():
            for part in email_message.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get('Content-Disposition', ''))
                
                if content_type == 'text/plain' and 'attachment' not in content_disposition:
                    email_details['body_text'] += part.get_payload(decode=True).decode('utf-8', errors='ignore')
                elif content_type == 'text/html' and 'attachment' not in content_disposition:
                    email_details['body_html'] += part.get_payload(decode=True).decode('utf-8', errors='ignore')
                elif 'attachment' in content_disposition:
                    self.process_attachment(part, email_details)
        else:
            content_type = email_message.get_content_type()
            if content_type == 'text/plain':
                email_details['body_text'] = email_message.get_payload(decode=True).decode('utf-8', errors='ignore')
            elif content_type == 'text/html':
                email_details['body_html'] = email_message.get_payload(decode=True).decode('utf-8', errors='ignore')
        
        # Early extraction of customer name
        all_text = email_details['body_text']
        for attachment in email_details['attachment_details']:
            if attachment['extracted_text']:
                all_text += "\n" + attachment['extracted_text']
        
        customer_name = self.extract_customer_name_early(all_text)
        email_details['customer_name'] = customer_name
        
        print(f"Customer Name Detected: {customer_name if customer_name else 'Not found'}")
        
        # Process customer enquiry data
        email_details['enquiry_data'] = self.extract_enquiry_data(email_details)
        
        # Store the processed email ID
        self.processed_email_ids.add(email_unique_id)
        
        return email_details
    
    def identify_missing_information(self, enquiry_data):
        """Identify missing mandatory customer information"""
        missing = []
        
        for field_name, field_data in enquiry_data['customer_enquiry_details'].items():
            if field_data.get('required', False) and not field_data.get('value', '').strip():
                missing.append(field_data.get('field_name', field_name))
        
        return missing

    def send_extracted_text_email(self, email_details, extracted_text):
        """Send extracted PDF/image text back to the sender via email"""
        try:
            msg = MIMEMultipart()
            msg['From'] = self.user
            msg['To'] = email_details['sender_email']
            
            # Create proper subject line
            subject_prefix = "Re: " if not email_details['subject'].startswith('Re:') else ""
            msg['Subject'] = f"{subject_prefix}Text Extraction - {email_details['subject']}"

            # Create email body with extracted text
            body = f"""
            <html>
            <head>
                <style>
                    body {{ font-family: Arial, sans-serif; line-height: 1.6; color: #333; }}
                    .header {{ background-color: #2c3e50; color: white; padding: 20px; text-align: center; }}
                    .content {{ padding: 20px; }}
                    .extracted-text {{ background-color: #f8f9fa; padding: 15px; border: 1px solid #dee2e6; margin: 10px 0; }}
                </style>
            </head>
            <body>
                <div class="header">
                    <h2>📄 Text Extraction Results</h2>
                </div>
                
                <div class="content">
                    <p>Dear {email_details['sender_name']},</p>
                    
                    <p>Thank you for your email. We have successfully extracted text from your PDF attachment.</p>
                    
                    <div class="extracted-text">
                        <h3>📋 Extracted Text:</h3>
                        <pre>{extracted_text}</pre>
                    </div>
                    
                    <p>If you need any further assistance, please don't hesitate to contact us.</p>
                    
                    <p>Best regards,<br>
                    Customer Service Team</p>
                </div>
            </body>
            </html>
            """

            msg.attach(MIMEText(body, 'html'))

            # Send the email
            server = smtplib.SMTP(self.smtp_server, self.smtp_port)
            server.starttls()
            server.login(self.user, self.password)
            server.sendmail(self.user, email_details['sender_email'], msg.as_string())
            server.quit()

            self.logger.info(f"Extracted text email sent to: {email_details['sender_email']}")
            print(f"📧 Extracted text email sent to: {email_details['sender_email']}")
            return True
            
        except Exception as e:
            self.logger.error(f"Error sending extracted text email: {str(e)}")
            print(f"❌ Error sending extracted text email: {str(e)}")
            return False


def main():
    # Configuration
    EMAIL_SERVER = 'imap.gmail.com'
    SMTP_SERVER = 'smtp.gmail.com'
    EMAIL_USER = 'joshi7180504@gmail.com'
    EMAIL_PASS = 'hzjc lwyj wqmg jgcl'  # Replace with your actual App Password
    
    # Initialize processor
    processor = EmailProcessor(EMAIL_SERVER, EMAIL_USER, EMAIL_PASS, SMTP_SERVER)
    
    # Test connection first
    print("🔍 Testing email connection...")
    if not processor.test_email_connection():
        print("❌ Connection test failed. Please fix the issues above before proceeding.")
        return
    
    try:
        if processor.connect_to_email():
            print("🔍 Checking for new emails...")
            
            email_data = processor.get_top_email()
            
            if email_data:
                print("\n" + "=" * 80)
                print("EMAIL EXTRACTION SUCCESS")
                print("=" * 80)
                
                print(f"📧 From: {email_data['sender']}")
                print(f"📧 Subject: {email_data['subject']}")
                print(f"📧 Body text length: {len(email_data['body_text'])} characters")
                
                # Print email body text if available
                if email_data['body_text'].strip():
                    print("\n" + "=" * 60)
                    print("📄 EMAIL BODY TEXT:")
                    print("=" * 60)
                    print(email_data['body_text'])
                    print("=" * 60)
                
                print(f"\n📎 Attachments: {len(email_data['attachment_details'])}")
                
                # Process and display extracted text from attachments
                extracted_texts = []
                for attachment in email_data['attachment_details']:
                    print(f"\n📎 Attachment: {attachment['filename']} ({attachment['file_type']})")
                    print(f"   📏 File size: {attachment['file_size']} bytes")
                    
                    if attachment['extracted_text']:
                        text_length = len(attachment['extracted_text'])
                        print(f"   ✅ Text extracted: {text_length} characters")
                        
                        # Print the actual extracted text in a box
                        print("\n" + "=" * 80)
                        print(f"📄 EXTRACTED TEXT FROM: {attachment['filename']}")
                        print("=" * 80)
                        print(attachment['extracted_text'])  # THIS PRINTS THE EXTRACTED TEXT
                        print("=" * 80)
                        
                        # Add to extracted texts for emailing back
                        extracted_texts.append({
                            'filename': attachment['filename'],
                            'text': attachment['extracted_text']
                        })
                    else:
                        print(f"   ❌ No text extracted from this file")
                
                # Send extracted text via email if any PDF/image text was found
                if extracted_texts:
                    # Combine all extracted texts
                    combined_text = "\n\n".join([
                        f"=== {item['filename']} ===\n{item['text']}"
                        for item in extracted_texts
                    ])
                    
                    # Send email with extracted text
                    success = processor.send_extracted_text_email(email_data, combined_text)
                    if success:
                        print("✅ Extracted text sent via email successfully!")
                    else:
                        print("❌ Failed to send extracted text via email")
                else:
                    print("ℹ️  No text extracted from attachments to send")
                
                print(f"\n✅ Email processing completed successfully!")
            
            else:
                print("No new email found or error occurred")
    
    finally:
        processor.close_connection()


if __name__ == "__main__":
    main()
