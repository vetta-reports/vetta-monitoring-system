import os, re, json, logging, requests
from flask import Flask, request, jsonify, render_template_string
from datetime import datetime, timedelta
from collections import defaultdict
from threading import Lock
import shutil
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import io
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
import atexit

# -----------------------------------------------------------
# 🔧 CONFIGURATION - VETTA V5.0 PRODUCTION (Twilio Fixed)
# -----------------------------------------------------------
app = Flask(__name__)

# Load configuration from Environment Variables (Replit Secrets)
ADMIN_PHONE = os.getenv("ADMIN_PHONE") 
TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN")
TWILIO_WHATSAPP_NUMBER = os.getenv("TWILIO_WHATSAPP_NUMBER")

# Email Configuration
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")

# General Settings
VERIFY_TOKEN = "vetta_verify_token"
SHEET_WEBHOOK_URL = os.getenv("SHEET_WEBHOOK_URL")
ADMIN_API_KEY = os.getenv("ADMIN_API_KEY", "test_key_2024")

DATA_FILE = "business_data.json"
METRICS_FILE = "metrics_history.json"
BACKUP_DIR = "backups"

data_lock = Lock()

logging.basicConfig(
    filename='vetta_errors.log', 
    level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# -----------------------------------------------------------
# 🧠 DATA MANAGEMENT
# -----------------------------------------------------------

def ensure_backup_dir():
    if not os.path.exists(BACKUP_DIR):
        os.makedirs(BACKUP_DIR)

def load_businesses():
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, "r") as f:
                data = json.load(f)
                print(f"✅ Loaded {len(data)} businesses")
                return data
        except json.JSONDecodeError as e:
            logging.error(f"Corrupted data file: {e}")
            return {}
        except Exception as e:
            logging.error(f"Failed to load businesses: {e}")
            return {}
    return {}

def save_businesses(data):
    with data_lock:
        try:
            ensure_backup_dir()
            if os.path.exists(DATA_FILE):
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                backup_path = os.path.join(BACKUP_DIR, f"backup_{timestamp}.json")
                shutil.copy2(DATA_FILE, backup_path)

            temp_file = DATA_FILE + ".tmp"
            with open(temp_file, "w") as f:
                json.dump(data, f, indent=2)

            os.replace(temp_file, DATA_FILE)
            print(f"✅ Saved {len(data)} businesses")
            return True
        except Exception as e:
            logging.error(f"Failed to save businesses: {e}")
            return False

def load_metrics_history():
    if os.path.exists(METRICS_FILE):
        try:
            with open(METRICS_FILE, "r") as f:
                return json.load(f)
        except Exception as e:
            logging.error(f"Failed to load metrics: {e}")
    return {}

def save_metrics_history(history):
    try:
        with open(METRICS_FILE, "w") as f:
            json.dump(history, f, indent=2)
    except Exception as e:
        logging.error(f"Failed to save metrics: {e}")

BUSINESSES = load_businesses()
METRICS_HISTORY = load_metrics_history()

DAILY_METRICS = defaultdict(lambda: {
    'date': datetime.now().date(),
    'total_messages': 0,
    'unique_customers': set(),
    'alerts_triggered': 0,
    'last_reset': datetime.now().date(),
    'payments_verified': 0,
    'unattended_chats': 0
})

# -----------------------------------------------------------
# 📱 TWILIO WHATSAPP FUNCTIONS 
# -----------------------------------------------------------

def send_twilio_whatsapp_message(phone, text):
    """
    Send WhatsApp message via Twilio API.
    """
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN or not TWILIO_WHATSAPP_NUMBER:
        print("❌ Missing Twilio credentials")
        return False

    try:
        from requests.auth import HTTPBasicAuth
        
        url = f"https://api.twilio.com/2010-04-01/Accounts/{TWILIO_ACCOUNT_SID}/Messages.json"

        # Clean phone number and format for WhatsApp
        clean_phone = re.sub(r'\D', '', phone)
        to_number = f"whatsapp:+{clean_phone}"
        
        # Format From number correctly
        from_number = TWILIO_WHATSAPP_NUMBER.strip()
        
        # Ensure whatsapp: prefix
        if not from_number.startswith('whatsapp:'):
            # If it already has +, use as-is
            if from_number.startswith('+'):
                from_number = f"whatsapp:{from_number}"
            else:
                # Add both whatsapp: and +
                from_number = f"whatsapp:+{from_number}"
        
        # Debug log
        print(f"📤 Sending via Twilio:")
        print(f"   From: {from_number}")
        print(f"   To: {to_number}")

        payload = {
            "From": from_number,
            "To": to_number,
            "Body": text
        }

        response = requests.post(
            url, 
            data=payload,
            auth=HTTPBasicAuth(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN),
            timeout=10
        )

        if response.status_code in [200, 201]:
            print(f"✅ Twilio WhatsApp message sent to {phone}")
            return True
        else:
            print(f"❌ Twilio API error: {response.status_code}")
            print(f"   Response: {response.text}")
            logging.error(f"Twilio send failed: {response.text}")
            return False

    except Exception as e:
        print(f"❌ send_twilio_whatsapp_message error: {e}")
        logging.exception("Twilio send exception")
        return False

send_whatsapp_message = send_twilio_whatsapp_message

def send_admin_notification(title, message):
    """Send notification to Vetta admin"""
    if ADMIN_PHONE:
        clean_admin_phone = re.sub(r'\D', '', ADMIN_PHONE)
        full_message = f"📢 *{title}*\n\n{message}\n\nTime: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        send_whatsapp_message(clean_admin_phone, full_message)
    print(f"[ADMIN] {title}: {message}")

# -----------------------------------------------------------
# 📧 EMAIL FUNCTIONS WITH EXCEL ATTACHMENTS
# -----------------------------------------------------------

def create_excel_report(business, metrics_data, report_type='daily'):
    """
    Create an Excel report with detailed metrics.
    Returns: BytesIO object containing the Excel file
    """
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = f"{report_type.capitalize()} Report"
        
        business_name = business.get('business_name', 'Unknown')
        staff_name = business.get('staff_name', 'Unknown')
        
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=12)
        
        ws['A1'] = f"VETTA {report_type.upper()} REPORT"
        ws['A1'].font = Font(bold=True, size=14)
        ws.merge_cells('A1:D1')
        
        ws['A3'] = "Business:"
        ws['B3'] = business_name
        ws['A4'] = "Staff/Line:"
        ws['B4'] = staff_name
        ws['A5'] = "Report Date:"
        ws['B5'] = datetime.now().strftime('%B %d, %Y')
        ws['A6'] = "Report Type:"
        ws['B6'] = report_type.capitalize()
        
        ws['A8'] = "Metric"
        ws['B8'] = "Value"
        ws['A8'].fill = header_fill
        ws['B8'].fill = header_fill
        ws['A8'].font = header_font
        ws['B8'].font = header_font
        
        row = 9
        metrics_display = {
            'total_messages': 'Total Messages',
            'unique_customers': 'Unique Customers',
            'payments_verified': 'Payments Verified',
            'unattended_chats': 'Unattended Chats',
            'alerts_triggered': 'Fraud Alerts Triggered'
        }
        
        for key, label in metrics_display.items():
            value = metrics_data.get(key, 0)
            if isinstance(value, set):
                value = len(value)
            ws[f'A{row}'] = label
            ws[f'B{row}'] = value
            row += 1
        
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    cell_value = str(cell.value) if cell.value is not None else ""
                    if len(cell_value) > max_length:
                        max_length = len(cell_value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        return excel_buffer
        
    except Exception as e:
        logging.exception(f"Error creating Excel report: {e}")
        return None

def send_email_report(to_email, subject, body_text, excel_attachment=None, filename="report.xlsx"):
    """
    Send email with optional Excel attachment.
    """
    if not SENDER_EMAIL or not SENDER_PASSWORD:
        print("❌ Email credentials not configured")
        return False
    
    if not to_email or '@' not in to_email:
        print("❌ Invalid email address")
        return False
    
    try:
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = to_email
        msg['Subject'] = subject
        
        body = MIMEText(body_text, 'plain')
        msg.attach(body)
        
        if excel_attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(excel_attachment.read())
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename={filename}')
            msg.attach(part)
        
        with smtplib.SMTP('smtp.gmail.com', 587) as server:
            server.starttls()
            server.login(SENDER_EMAIL, SENDER_PASSWORD)
            server.send_message(msg)
        
        print(f"✅ Email sent to {to_email}")
        return True
        
    except Exception as e:
        logging.exception(f"Failed to send email: {e}")
        print(f"❌ Email error: {e}")
        return False

# -----------------------------------------------------------
# 📊 SUBSCRIPTION MANAGEMENT
# -----------------------------------------------------------

def check_subscription(business):
    """
    Check if business subscription is active.
    Returns: (is_active, status_message)
    """
    subscription = business.get('subscription', {})
    status = subscription.get('status', 'trial')
    expiry_date_str = subscription.get('expiry_date')
    
    if status == 'active':
        if expiry_date_str:
            try:
                expiry_date = datetime.fromisoformat(expiry_date_str).date()
                if datetime.now().date() > expiry_date:
                    return False, "Subscription expired"
                days_left = (expiry_date - datetime.now().date()).days
                if days_left <= 7:
                    return True, f"Expires in {days_left} days"
            except:
                pass
        return True, "Active"
    
    elif status == 'trial':
        if expiry_date_str:
            try:
                expiry_date = datetime.fromisoformat(expiry_date_str).date()
                if datetime.now().date() > expiry_date:
                    return False, "Trial ended"
                days_left = (expiry_date - datetime.now().date()).days
                return True, f"Trial - {days_left} days left"
            except:
                pass
        return True, "Trial active"
    
    return False, "Subscription expired"

def ensure_business_defaults(business):
    """
    Ensure business has all required default settings.
    """
    if 'report_settings' not in business:
        business['report_settings'] = {
            'channel': 'whatsapp',
            'email': business.get('owner_email'),
            'auto_send': {
                'daily': True,
                'weekly': True,
                'monthly': True
            }
        }
    
    if 'subscription' not in business:
        now = datetime.now()
        trial_end = now + timedelta(days=30)
        business['subscription'] = {
            'plan': 'trial',
            'status': 'trial',
            'started_at': now.isoformat(),
            'expiry_date': trial_end.date().isoformat(),
        }
    
    if 'last_report_sent' not in business:
        business['last_report_sent'] = {
            'daily': None,
            'weekly': None,
            'monthly': None
        }
    
    return business

# -----------------------------------------------------------
# 📈 METRICS AGGREGATION
# -----------------------------------------------------------

def get_metrics_range(business_phone, start_date, end_date):
    """
    Aggregate metrics across a date range.
    """
    if business_phone not in METRICS_HISTORY:
        return {
            'total_messages': 0,
            'unique_customers': 0,
            'payments_verified': 0,
            'unattended_chats': 0,
            'alerts_triggered': 0
        }
    
    aggregated = {
        'total_messages': 0,
        'unique_customers_set': set(),
        'payments_verified': 0,
        'unattended_chats': 0,
        'alerts_triggered': 0
    }
    
    history = METRICS_HISTORY[business_phone]
    
    current = start_date
    while current <= end_date:
        date_key = current.isoformat()
        if date_key in history:
            day_data = history[date_key]
            aggregated['total_messages'] += day_data.get('total_messages', 0)
            aggregated['payments_verified'] += day_data.get('payments_verified', 0)
            aggregated['unattended_chats'] += day_data.get('unattended_chats', 0)
            aggregated['alerts_triggered'] += day_data.get('alerts_triggered', 0)
            
            customers = day_data.get('unique_customers', [])
            if isinstance(customers, list):
                aggregated['unique_customers_set'].update(customers)
        
        current += timedelta(days=1)
    
    return {
        'total_messages': aggregated['total_messages'],
        'unique_customers': len(aggregated['unique_customers_set']),
        'payments_verified': aggregated['payments_verified'],
        'unattended_chats': aggregated['unattended_chats'],
        'alerts_triggered': aggregated['alerts_triggered']
    }

# -----------------------------------------------------------
# 🔍 FRAUD DETECTION
# -----------------------------------------------------------

def detect_fraud(message, business, customer_phone):
    """
    Detect unauthorized account numbers in messages.
    """
    try:
        business_name = business.get('business_name', 'Unknown')
        approved_patterns = business.get('approved_accounts', [])
        staff_name = business.get('staff_name', 'Unassigned Staff')
        owner_phone = business.get('owner_phone')
        business_phone = business.get('business_whatsapp')

        detected_accounts = re.findall(r'\b\d{10}\b', message)

        if not detected_accounts:
            return False

        print(f"🔍 Detected accounts: {detected_accounts}")

        approved_account_numbers = []
        for pattern in approved_patterns:
            match = re.search(r'\b\d{10}\b', pattern)
            if match:
                approved_account_numbers.append(match.group(0))

        print(f"✅ Approved accounts: {approved_account_numbers}")

        unauthorized_accounts = [acc for acc in detected_accounts if acc not in approved_account_numbers]

        if not unauthorized_accounts:
            print(f"✅ All accounts authorized")
            if business_phone:
                DAILY_METRICS[business_phone]['payments_verified'] += 1
            return False

        # FRAUD DETECTED
        unauthorized_list = ', '.join(unauthorized_accounts)
        message_excerpt = message[:100].replace('\n', ' ')
        if len(message) > 100:
            message_excerpt += "..."

        if owner_phone:
            alert_text = f"""🚨 *VETTA FRAUD ALERT*

Business: {business_name}
Staff: {staff_name}
Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

⚠️ *UNAUTHORIZED ACCOUNT DETECTED!*
Unauthorized: {unauthorized_list}

From: {customer_phone}
Message: "{message_excerpt}"

✅ Your Approved Accounts:
{chr(10).join(approved_patterns)}

🔍 Contact your staff immediately!

---
Vetta V5.0"""
            send_whatsapp_message(owner_phone, alert_text)

        send_admin_notification(
            "🚨 Fraud Detected",
            f"Business: {business_name}\nStaff: {staff_name}\nUnauthorized: {unauthorized_list}"
        )

        if business_phone:
            DAILY_METRICS[business_phone]['alerts_triggered'] += 1

        return True

    except Exception as e:
        logging.exception("Error in detect_fraud")
        return False

# -----------------------------------------------------------
# 📊 METRICS & REPORTING
# -----------------------------------------------------------

def archive_daily_metrics(business_phone):
    if business_phone not in DAILY_METRICS:
        return

    try:
        yesterday = DAILY_METRICS[business_phone]['date'].isoformat()

        if business_phone not in METRICS_HISTORY:
            METRICS_HISTORY[business_phone] = {}

        archived = DAILY_METRICS[business_phone].copy()
        archived['unique_customers'] = list(archived['unique_customers'])
        archived['date'] = str(archived['date'])
        archived['last_reset'] = str(archived['last_reset'])

        METRICS_HISTORY[business_phone][yesterday] = archived
        save_metrics_history(METRICS_HISTORY)

    except Exception as e:
        logging.error(f"Archive metrics error: {e}")

def reset_metrics_if_needed(business_phone):
    """
    Reset metrics if we're on a new day.
    """
    today = datetime.now().date()
    pre_reset_snapshot = None

    if business_phone not in DAILY_METRICS or DAILY_METRICS[business_phone]['last_reset'] != today:
        if business_phone in DAILY_METRICS:
            pre_reset_snapshot = DAILY_METRICS[business_phone].copy()
            pre_reset_snapshot['unique_customers'] = set(pre_reset_snapshot.get('unique_customers', set()))
        
        archive_daily_metrics(business_phone)

        DAILY_METRICS[business_phone] = {
            'date': today,
            'total_messages': 0,
            'unique_customers': set(),
            'alerts_triggered': 0,
            'last_reset': today,
            'payments_verified': 0,
            'unattended_chats': 0
        }
        print(f"📊 Metrics reset for {business_phone}")
    
    return pre_reset_snapshot

def prepare_report_payload(business, metrics, report_type='daily'):
    """
    Prepare report payload with text and Excel.
    """
    business_name = business.get('business_name', 'Unknown')
    staff_name = business.get('staff_name', 'Unknown')
    
    unique_customers = metrics.get('unique_customers', 0)
    if isinstance(unique_customers, set):
        unique_customers = len(unique_customers)
    
    status_line = "✅ All clear - no suspicious activity"
    if metrics.get('alerts_triggered', 0) > 0:
        status_line = f"⚠️ {metrics['alerts_triggered']} fraud alert(s) triggered"
    
    report_text = f"""📊 *VETTA {report_type.upper()} REPORT*

Business: {business_name}
Staff: {staff_name}
Date: {datetime.now().strftime('%B %d, %Y')}

📈 *{report_type.capitalize()} Activity:*
• Total Messages: {metrics.get('total_messages', 0)}
• Unique Customers: {unique_customers}
• Payments Verified: {metrics.get('payments_verified', 0)}
• Unattended Chats: {metrics.get('unattended_chats', 0)}
• *Fraud Alerts:* {metrics.get('alerts_triggered', 0)}

💰 *Status:*
{status_line}

---
Vetta V5.0 - Twilio
Reply #help for commands"""
    
    excel_buffer = create_excel_report(business, metrics, report_type)
    
    return {
        'text': report_text,
        'excel': excel_buffer,
        'subject': f"Vetta {report_type.capitalize()} Report - {business_name}"
    }

def send_report_via_preferences(business, payload, business_phone):
    """
    Send report via preferred channel.
    """
    report_settings = business.get('report_settings', {})
    channel = report_settings.get('channel', 'whatsapp')
    owner_phone = business.get('owner_phone')
    owner_email = report_settings.get('email') or business.get('owner_email')
    
    success = False
    
    if channel in ['whatsapp', 'both']:
        if owner_phone:
            success = send_whatsapp_message(owner_phone, payload['text'])
    
    if channel in ['email', 'both']:
        if owner_email and payload['excel']:
            payload['excel'].seek(0)
            email_success = send_email_report(
                owner_email,
                payload['subject'],
                payload['text'],
                payload['excel'],
                f"{payload['subject'].replace(' ', '_')}.xlsx"
            )
            if email_success:
                success = True
    
    return success

def generate_daily_report(business, business_phone):
    """Generate and send daily report."""
    try:
        owner_phone = business.get('owner_phone')
        if not owner_phone:
            return False
        
        ensure_business_defaults(business)
        
        today = datetime.now().date()
        yesterday = today - timedelta(days=1)
        yesterday_str = yesterday.isoformat()
        
        pre_reset_snapshot = reset_metrics_if_needed(business_phone)
        
        if business_phone in METRICS_HISTORY and yesterday_str in METRICS_HISTORY[business_phone]:
            archived = METRICS_HISTORY[business_phone][yesterday_str]
            metrics = {
                'date': archived.get('date', yesterday_str),
                'total_messages': archived.get('total_messages', 0),
                'unique_customers': set(archived.get('unique_customers', [])),
                'alerts_triggered': archived.get('alerts_triggered', 0),
                'payments_verified': archived.get('payments_verified', 0),
                'unattended_chats': archived.get('unattended_chats', 0),
            }
        elif pre_reset_snapshot:
            metrics = pre_reset_snapshot
        else:
            metrics = {
                'total_messages': 0,
                'unique_customers': set(),
                'alerts_triggered': 0,
                'payments_verified': 0,
                'unattended_chats': 0,
            }
        
        payload = prepare_report_payload(business, metrics, 'daily')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Error generating daily report")
        return False

def generate_weekly_report(business, business_phone):
    """Generate and send weekly report."""
    try:
        ensure_business_defaults(business)
        archive_daily_metrics(business_phone)
        
        end_date = datetime.now().date()
        start_date = end_date - timedelta(days=6)
        
        metrics = get_metrics_range(business_phone, start_date, end_date)
        payload = prepare_report_payload(business, metrics, 'weekly')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Error generating weekly report")
        return False

def generate_monthly_report(business, business_phone):
    """Generate and send monthly report."""
    try:
        ensure_business_defaults(business)
        archive_daily_metrics(business_phone)
        
        end_date = datetime.now().date()
        start_date = end_date - timedelta(days=29)
        
        metrics = get_metrics_range(business_phone, start_date, end_date)
        payload = prepare_report_payload(business, metrics, 'monthly')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Error generating monthly report")
        return False

# -----------------------------------------------------------
# 💬 TWILIO WEBHOOK (FIXED FOR PRODUCTION)
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle Twilio WhatsApp webhook - PRODUCTION READY"""

    # GET - Webhook verification
    if request.method == "GET":
        return "Webhook Active", 200

    # POST - Process incoming messages
    try:
        # Twilio sends form data, NOT JSON
        data = request.form.to_dict()
        
        # Log for debugging
        print(f"📥 Twilio webhook: {data}")
        
        # Extract Twilio fields
        from_number = data.get("From", "")        # whatsapp:+2347055635507
        to_number = data.get("To", "")            # whatsapp:+2347055635507
        message_text = data.get("Body", "")
        message_sid = data.get("MessageSid", "")
        
        # Clean phone numbers
        customer_phone = re.sub(r'\D', '', from_number)
        to_business_phone = re.sub(r'\D', '', to_number)
        
        print(f"📩 From {customer_phone} to {to_business_phone}: {message_text[:50]}...")

        if not customer_phone or not message_text:
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Find matching business
        business = None
        business_phone = None
        
        for phone_key, biz in BUSINESSES.items():
            biz_whatsapp_clean = re.sub(r'\D', '', biz.get('business_whatsapp', ''))
            if biz_whatsapp_clean == to_business_phone:
                business = biz
                business_phone = phone_key
                print(f"✅ Matched: {biz.get('business_name')}")
                break
        
        # Fallback to first business
        if not business and BUSINESSES:
            business_phone = list(BUSINESSES.keys())[0]
            business = BUSINESSES[business_phone]
            print(f"⚠️ Fallback: {business.get('business_name')}")
        
        if not business:
            print("❌ No business registered")
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Update metrics
        reset_metrics_if_needed(business_phone)
        DAILY_METRICS[business_phone]['total_messages'] += 1
        DAILY_METRICS[business_phone]['unique_customers'].add(customer_phone)

        # Check if from owner (commands)
        owner_phone = re.sub(r'\D', '', business.get('owner_phone', ''))
        
        if customer_phone == owner_phone:
            command = message_text.strip().lower()
            
            ensure_business_defaults(business)
            is_active, sub_message = check_subscription(business)
            
            # Handle commands
            if command in ['#report', '#daily', '#dailyreport']:
                generate_daily_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200
            
            elif command in ['#weekly', '#weeklyreport']:
                generate_weekly_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200
            
            elif command in ['#monthly', '#monthlyreport']:
                generate_monthly_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200
            
            elif command == '#status':
                status_msg = f"""📊 *VETTA STATUS*

Business: {business.get('business_name')}
Staff: {business.get('staff_name')}
Status: ✅ Active

*Today's Stats:*
• Messages: {DAILY_METRICS[business_phone]['total_messages']}
• Alerts: {DAILY_METRICS[business_phone]['alerts_triggered']}
• Safe Payments: {DAILY_METRICS[business_phone]['payments_verified']}
• Customers: {len(DAILY_METRICS[business_phone]['unique_customers'])}

*Subscription:* {sub_message}

Vetta V5.0 - Twilio
Commands: #help"""
                send_whatsapp_message(owner_phone, status_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200
            
            elif command == '#subscription':
                subscription = business.get('subscription', {})
                plan = subscription.get('plan', 'trial')
                status = subscription.get('status', 'trial')
                expiry = subscription.get('expiry_date', 'N/A')
                
                sub_msg = f"""📋 *SUBSCRIPTION DETAILS*

Plan: {plan.upper()}
Status: {status.upper()}
Expiry: {expiry}

{sub_message}

To renew:
📧 vetta.reports@gmail.com
💬 +234 705 336 7539

---
Vetta V5.0"""
                send_whatsapp_message(owner_phone, sub_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200
            
            elif command == '#settings':
                report_settings = business.get('report_settings', {})
                channel = report_settings.get('channel', 'whatsapp')
                email = report_settings.get('email', 'Not set')
                
                settings_msg = f"""⚙️ *REPORT SETTINGS*

*Delivery:* {channel.upper()}
*Email:* {email}

To change settings:
📧 vetta.reports@gmail.com

---
Vetta V5.0"""
                send_whatsapp_message(owner_phone, settings_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

            elif command == '#help':
                help_msg = """💡 *VETTA COMMANDS*

*Reports:*
• #daily - Today's report
• #weekly - Last 7 days
• #monthly - Last 30 days

*Info:*
• #status - System check
• #subscription - Plan info
• #settings - Preferences
• #help - This menu

*Auto Features:*
• Instant fraud alerts 🚨
• Payment verification ✅
• Daily reports 📊

---
Vetta V5.0 - Twilio"""
                send_whatsapp_message(owner_phone, help_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Check for fraud (all non-owner messages)
        detect_fraud(message_text, business, customer_phone)

        # Return TwiML response (required by Twilio)
        return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

    except Exception as e:
        logging.exception("Webhook error")
        print(f"❌ Webhook error: {e}")
        return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 500

# -----------------------------------------------------------
# 🌐 FRONTEND
# -----------------------------------------------------------

@app.route("/")
def home():
    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Vetta V5.0 - Production</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            * { margin: 0; padding: 0; box-sizing: border-box; }
            body { 
                font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                display: flex;
                align-items: center;
                justify-content: center;
                padding: 20px;
            }
            .container {
                max-width: 500px;
                width: 100%;
                background: white;
                border-radius: 20px;
                box-shadow: 0 20px 60px rgba(0,0,0,0.3);
                padding: 40px;
                text-align: center;
            }
            .logo { font-size: 60px; margin-bottom: 10px; }
            h1 { color: #128C7E; font-size: 36px; margin-bottom: 10px; }
            .tagline { color: #666; font-size: 16px; margin-bottom: 10px; }
            .version { color: #999; font-size: 12px; margin-bottom: 20px; }
            .badge {
                display: inline-block;
                background: #f0f0f0;
                padding: 8px 16px;
                border-radius: 20px;
                font-size: 14px;
                color: #666;
                margin-bottom: 20px;
            }
            .stats {
                background: #f8f9fa;
                border-radius: 10px;
                padding: 20px;
                margin: 30px 0;
            }
            .stat-number { font-size: 48px; font-weight: bold; color: #128C7E; }
            .stat-label { color: #666; font-size: 14px; margin-top: 5px; }
            .buttons { display: flex; flex-direction: column; gap: 15px; }
            .btn {
                background: #25D366;
                color: white;
                padding: 16px 30px;
                border: none;
                border-radius: 12px;
                cursor: pointer;
                font-size: 16px;
                font-weight: 600;
                text-decoration: none;
                display: inline-block;
                transition: all 0.3s;
            }
            .btn:hover { background: #128C7E; transform: translateY(-2px); }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="logo">🛡️</div>
            <h1>VETTA</h1>
            <p class="tagline">WhatsApp Monitoring & Risk Alert</p>
            <p class="version">Version 5.0 - Production Ready</p>
            <div class="badge">Powered by Twilio</div>

            <div class="stats">
                <div class="stat-number">{{ business_count }}</div>
                <div class="stat-label">Businesses Protected</div>
            </div>

            <div class="buttons">
                <a href="/onboard" class="btn">Register Business</a>
                <a href="/status" class="btn" style="background:#075E54">System Status</a>
            </div>
        </div>
    </body>
    </html>
    """, business_count=len(BUSINESSES))

@app.route("/onboard", methods=["GET", "POST"])
def onboard():
    """Business onboarding - FULLY AUTOMATED (No Manual Setup Required)"""
    if request.method == "POST":
        try:
            business_name = request.form.get("business_name", "").strip()
            owner_phone = re.sub(r'\D', '', request.form.get("owner_phone", "").strip())
            business_phone = re.sub(r'\D', '', request.form.get("business_whatsapp", "").strip())
            staff_name = request.form.get("staff_name", "").strip()
            owner_email = request.form.get("owner_email", "").strip().lower()

            bank_name = request.form.get("bank_name", "").strip().upper()
            account_number = re.sub(r'\D', '', request.form.get("account_number", "").strip())
            account_name = request.form.get("account_name", "").strip().upper()

            # Basic validations only
            if not business_name or not staff_name:
                return "❌ Business name and Staff Name required", 400
            if not re.match(r"^\d{10,15}$", owner_phone):
                return "❌ Invalid owner phone (10-15 digits required)", 400
            if not re.match(r"^\d{10,15}$", business_phone):
                return "❌ Invalid business phone (10-15 digits required)", 400
            
            # Email validation (optional)
            if owner_email and '@' not in owner_email:
                return "❌ Invalid email format", 400

            # Account validation
            if not bank_name or not account_name or not re.match(r"^\d{10}$", account_number):
                return "❌ Provide Bank Name, Account Name, and 10-digit Account Number", 400

            # Create approved account pattern
            approved_pattern = f"{bank_name} - {account_name} - {account_number}"
            
            # Check if business already exists
            is_new = business_phone not in BUSINESSES

            # Create business data with all defaults
            business_data = {
                "business_name": business_name,
                "owner_phone": owner_phone,
                "owner_email": owner_email if owner_email else None,
                "business_whatsapp": business_phone,
                "staff_name": staff_name,
                "approved_accounts": [approved_pattern],
                "onboarded_date": BUSINESSES.get(business_phone, {}).get(
                    "onboarded_date", 
                    datetime.now().isoformat()
                ),
                "status": "active",
                "report_settings": {
                    "channel": "whatsapp",
                    "email": owner_email if owner_email else None,
                    "auto_send": {
                        "daily": True,
                        "weekly": False,
                        "monthly": False
                    }
                },
                "subscription": {
                    "plan": "trial",
                    "status": "trial",
                    "started_at": datetime.now().isoformat(),
                    "expiry_date": (datetime.now() + timedelta(days=30)).date().isoformat()
                },
                "last_report_sent": {
                    "daily": None,
                    "weekly": None,
                    "monthly": None
                }
            }

            # Save to database
            BUSINESSES[business_phone] = business_data
            save_businesses(BUSINESSES)

            action = "registered" if is_new else "updated"

            # Send welcome message to owner
            welcome_msg = f"""👋 *Welcome to VETTA!*

Your business has been successfully {action}.

*Business:* {business_name}
*Staff/Line:* {staff_name}
*Status:* ✅ Active & Monitoring

*What We Protect:*
✓ Fraud detection (instant alerts)
✓ Unauthorized account monitoring
✓ Daily activity reports

*Your Approved Account:*
🔒 {approved_pattern}

*Owner Commands:*
• #report - Daily summary
• #status - System check
• #help - All commands

You'll receive instant alerts for any suspicious activity!

---
Powered by Vetta 🛡️"""

            # Try to send welcome message (don't fail registration if this fails)
            try:
                send_whatsapp_message(owner_phone, welcome_msg)
            except Exception as e:
                logging.error(f"Failed to send welcome message: {e}")
                print(f"⚠️ Welcome message failed (non-critical): {e}")

            # Notify admin
            send_admin_notification(
                f"✅ New Business {action.title()}", 
                f"Business: {business_name}\nOwner: +{owner_phone}\nStaff: {staff_name}\nAccount: {approved_pattern}"
            )

            # Success page
            return f"""<!DOCTYPE html><html>
            <head>
                <meta name="viewport" content="width=device-width, initial-scale=1">
                <style>
                    body {{ 
                        font-family: -apple-system, sans-serif; 
                        background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                        min-height: 100vh;
                        display: flex;
                        align-items: center;
                        justify-content: center;
                        padding: 20px;
                    }}
                    .container {{
                        max-width: 600px;
                        background: white;
                        padding: 40px;
                        border-radius: 20px;
                        text-align: center;
                        box-shadow: 0 20px 60px rgba(0,0,0,0.3);
                    }}
                    .success-icon {{ font-size: 80px; margin-bottom: 20px; }}
                    h2 {{ color: #128C7E; margin-bottom: 10px; }}
                    .subtitle {{ color: #666; margin-bottom: 30px; }}
                    .info-box {{
                        background: #f8f9fa;
                        padding: 20px;
                        border-radius: 12px;
                        margin: 20px 0;
                        text-align: left;
                    }}
                    .info-box h3 {{ color: #128C7E; margin-bottom: 15px; font-size: 16px; }}
                    .info-item {{ 
                        padding: 10px 0; 
                        border-bottom: 1px solid #e0e0e0;
                        font-size: 14px;
                    }}
                    .info-item:last-child {{ border-bottom: none; }}
                    .info-item strong {{ color: #333; }}
                    .account-box {{
                        background: #e8f5e9;
                        padding: 20px;
                        border-radius: 12px;
                        margin: 20px 0;
                        font-family: monospace;
                        font-size: 15px;
                        border-left: 4px solid #25D366;
                    }}
                    .next-steps {{
                        background: #fff3cd;
                        padding: 20px;
                        border-radius: 12px;
                        margin: 20px 0;
                        text-align: left;
                    }}
                    .next-steps h3 {{ color: #856404; margin-bottom: 15px; }}
                    .next-steps ul {{ margin: 0; padding-left: 20px; }}
                    .next-steps li {{ margin: 8px 0; color: #856404; }}
                    .btn {{
                        display: inline-block;
                        background: #25D366;
                        color: white;
                        padding: 16px 40px;
                        border-radius: 12px;
                        text-decoration: none;
                        margin-top: 20px;
                        font-weight: 600;
                        transition: all 0.3s;
                    }}
                    .btn:hover {{ background: #128C7E; transform: translateY(-2px); }}
                </style>
            </head>
            <body>
                <div class="container">
                    <div class="success-icon">✅</div>
                    <h2>Registration Successful!</h2>
                    <p class="subtitle"><strong>{business_name}</strong> is now protected by Vetta</p>
                    
                    <div class="info-box">
                        <h3>📋 Business Details</h3>
                        <div class="info-item"><strong>Business:</strong> {business_name}</div>
                        <div class="info-item"><strong>Staff/Line:</strong> {staff_name}</div>
                        <div class="info-item"><strong>Owner WhatsApp:</strong> +{owner_phone}</div>
                        <div class="info-item"><strong>Business WhatsApp:</strong> +{business_phone}</div>
                        {f'<div class="info-item"><strong>Email:</strong> {owner_email}</div>' if owner_email else ''}
                        <div class="info-item"><strong>Status:</strong> ✅ Active</div>
                    </div>
                    
                    <div class="account-box">
                        <strong>🔒 Protected Account</strong><br>
                        {approved_pattern}
                    </div>
                    
                    <div class="next-steps">
                        <h3>📱 Next Steps:</h3>
                        <ul>
                            <li>Check your WhatsApp (+{owner_phone}) for welcome message</li>
                            <li>You'll receive instant alerts for unauthorized accounts</li>
                            <li>Send <strong>#help</strong> to see all commands</li>
                            <li>Send <strong>#status</strong> to check system status</li>
                        </ul>
                    </div>
                    
                    <p style="color: #666; font-size: 14px; margin-top: 30px;">
                        Your business is now monitored 24/7. You'll receive real-time fraud alerts.
                    </p>
                    
                    <a href="/" class="btn">← Back to Home</a>
                </div>
            </body>
            </html>"""

        except Exception as e:
            logging.exception("Onboarding error")
            return f"""<!DOCTYPE html><html>
            <head>
                <meta name="viewport" content="width=device-width, initial-scale=1">
                <style>
                    body {{ 
                        font-family: sans-serif; 
                        background: #f5f5f5;
                        padding: 20px;
                        text-align: center;
                    }}
                    .error-box {{
                        max-width: 500px;
                        margin: 50px auto;
                        background: white;
                        padding: 40px;
                        border-radius: 12px;
                        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                    }}
                    .error-icon {{ font-size: 60px; margin-bottom: 20px; }}
                    h2 {{ color: #d32f2f; }}
                    .btn {{
                        display: inline-block;
                        background: #25D366;
                        color: white;
                        padding: 12px 30px;
                        border-radius: 8px;
                        text-decoration: none;
                        margin-top: 20px;
                    }}
                </style>
            </head>
            <body>
                <div class="error-box">
                    <div class="error-icon">❌</div>
                    <h2>Registration Failed</h2>
                    <p>{str(e)}</p>
                    <a href="/onboard" class="btn">← Try Again</a>
                </div>
            </body>
            </html>""", 500

    # GET - Show registration form
    return render_template_string("""<!DOCTYPE html><html>
    <head>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>Register Your Business - Vetta</title>
        <style>
            body { 
                font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; 
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .form-container { 
                max-width: 650px; 
                margin: 40px auto; 
                background: white; 
                padding: 40px; 
                border-radius: 20px;
                box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            }
            h2 { 
                color: #128C7E; 
                text-align: center;
                margin-bottom: 10px;
            }
            .subtitle {
                text-align: center;
                color: #666;
                margin-bottom: 30px;
                font-size: 14px;
            }
            .info-banner {
                background: #e8f5e9;
                border-left: 4px solid #25D366;
                padding: 15px;
                margin: 20px 0;
                border-radius: 6px;
            }
            .info-banner h3 {
                color: #128C7E;
                margin: 0 0 10px 0;
                font-size: 16px;
            }
            .info-banner ul {
                margin: 0;
                padding-left: 20px;
                color: #666;
            }
            .info-banner li {
                margin: 5px 0;
                font-size: 14px;
            }
            label { 
                display: block; 
                margin-top: 20px; 
                font-weight: 600; 
                color: #333;
                font-size: 14px;
            }
            input { 
                width: 100%; 
                padding: 12px; 
                margin-top: 5px; 
                border: 2px solid #ddd; 
                border-radius: 8px;
                font-size: 14px;
                box-sizing: border-box;
            }
            input:focus { 
                border-color: #25D366; 
                outline: none;
            }
            .help-text {
                font-size: 12px;
                color: #999;
                margin-top: 5px;
            }
            .section { 
                background: #f8f9fa; 
                padding: 20px; 
                border-radius: 12px; 
                margin: 25px 0; 
            }
            .section h3 { 
                color: #128C7E; 
                margin: 0 0 15px 0;
                font-size: 16px;
            }
            button { 
                width: 100%; 
                padding: 16px; 
                background: #25D366; 
                color: white; 
                border: none; 
                border-radius: 12px; 
                font-size: 16px; 
                font-weight: 600; 
                cursor: pointer; 
                margin-top: 30px;
                transition: all 0.3s;
            }
            button:hover { 
                background: #128C7E;
                transform: translateY(-2px);
            }
            .back-link {
                display: block;
                text-align: center;
                margin-top: 20px;
                color: #666;
                text-decoration: none;
                font-size: 14px;
            }
            .required { color: #d32f2f; }
        </style>
    </head>
    <body>
        <div class="form-container">
            <h2>🛡️ Register Your Business</h2>
            <p class="subtitle">Get 24/7 fraud protection and real-time alerts</p>
            
            <div class="info-banner">
                <h3>✅ What You Get:</h3>
                <ul>
                    <li>Instant fraud alerts on unauthorized accounts</li>
                    <li>Daily activity reports via WhatsApp</li>
                    <li>Payment verification monitoring</li>
                    <li>30-day FREE trial (no credit card required)</li>
                </ul>
            </div>

            <form method="POST">
                <label>Business Name <span class="required">*</span></label>
                <input name="business_name" placeholder="e.g., Ada's Fashion Store" required>
                <div class="help-text">Your business or store name</div>

                <label>Owner WhatsApp Number <span class="required">*</span></label>
                <input name="owner_phone" type="tel" placeholder="e.g., 2348012345678" required>
                <div class="help-text">Number where you'll receive fraud alerts (include country code, no +)</div>

                <label>Business WhatsApp Number <span class="required">*</span></label>
                <input name="business_whatsapp" type="tel" placeholder="e.g., 2349087654321" required>
                <div class="help-text">The WhatsApp line your staff uses to chat with customers</div>

                <label>Staff/Line Name <span class="required">*</span></label>
                <input name="staff_name" placeholder="e.g., Tunde - Sales Team" required>
                <div class="help-text">Who handles this WhatsApp line?</div>

                <label>Email Address (Optional)</label>
                <input name="owner_email" type="email" placeholder="e.g., ada@example.com">
                <div class="help-text">For weekly Excel reports (optional)</div>

                <div class="section">
                    <h3>💳 Your Approved Payment Account</h3>
                    <p style="font-size: 13px; color: #666; margin-bottom: 15px;">
                        We'll alert you if customers are asked to pay into any OTHER account
                    </p>
                    
                    <label>Bank Name <span class="required">*</span></label>
                    <input name="bank_name" placeholder="e.g., UBA, GTBank, Access Bank" required>

                    <label>Account Number <span class="required">*</span></label>
                    <input name="account_number" type="tel" maxlength="10" placeholder="e.g., 1234567890" required>
                    <div class="help-text">Must be exactly 10 digits</div>

                    <label>Account Name <span class="required">*</span></label>
                    <input name="account_name" placeholder="e.g., ADA FASHION STORE" required>
                    <div class="help-text">Name as it appears on your bank account</div>
                </div>

                <button type="submit">🚀 Register My Business (FREE)</button>
            </form>
            
            <a href="/" class="back-link">← Back to Home</a>
        </div>
    </body>
    </html>""")

@app.route("/status")
def status():
    """System status page"""
    total_businesses = len(BUSINESSES)
    total_messages = sum(m['total_messages'] for m in DAILY_METRICS.values())
    total_alerts = sum(m['alerts_triggered'] for m in DAILY_METRICS.values())
    total_verified = sum(m['payments_verified'] for m in DAILY_METRICS.values())

    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>System Status - Vetta V5.0</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <meta http-equiv="refresh" content="30">
        <style>
            body {
                font-family: -apple-system, sans-serif;
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .container {
                max-width: 900px;
                margin: 40px auto;
                background: white;
                border-radius: 20px;
                padding: 40px;
            }
            h1 { color: #128C7E; text-align: center; margin-bottom: 10px; }
            .version { text-align: center; color: #999; margin-bottom: 30px; }
            .pulse {
                display: inline-block;
                width: 12px;
                height: 12px;
                background: #25D366;
                border-radius: 50%;
                margin-right: 8px;
                animation: pulse 2s infinite;
            }
            @keyframes pulse { 0%, 100% { opacity: 1; } 50% { opacity: 0.5; } }
            .stats-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
                gap: 20px;
                margin-bottom: 30px;
            }
            .stat-card {
                background: #f8f9fa;
                padding: 25px;
                border-radius: 15px;
                text-align: center;
            }
            .stat-value {
                font-size: 48px;
                font-weight: bold;
                color: #128C7E;
            }
            .stat-label { color: #666; font-size: 14px; margin-top: 10px; }
            .business-item {
                background: #f8f9fa;
                padding: 20px;
                border-radius: 12px;
                margin-bottom: 15px;
            }
            .business-name { font-weight: 600; font-size: 18px; color: #333; }
            .business-detail { color: #666; font-size: 14px; margin: 5px 0; }
            .account-box {
                background: #e8f5e9;
                padding: 10px;
                border-radius: 6px;
                margin-top: 10px;
                font-family: monospace;
                font-size: 13px;
            }
            .back-btn {
                display: block;
                text-align: center;
                background: #25D366;
                color: white;
                padding: 16px;
                border-radius: 12px;
                text-decoration: none;
                margin-top: 30px;
                font-weight: 600;
            }
            .back-btn:hover { background: #128C7E; }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>🛡️ System Status</h1>
            <p class="version">Vetta V5.0 - Production</p>
            <p style="text-align: center; color: #666; margin-bottom: 30px;">
                <span class="pulse"></span>
                All Systems Operational
            </p>

            <div class="stats-grid">
                <div class="stat-card">
                    <div class="stat-value">{{ total_businesses }}</div>
                    <div class="stat-label">Active Lines</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">{{ total_messages }}</div>
                    <div class="stat-label">Messages Today</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">{{ total_alerts }}</div>
                    <div class="stat-label">Fraud Alerts</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">{{ total_verified }}</div>
                    <div class="stat-label">Safe Payments</div>
                </div>
            </div>

            {% if businesses %}
            <h3 style="margin: 30px 0 20px 0; color: #333;">Protected Businesses</h3>
            {% for phone, business in businesses.items() %}
            <div class="business-item">
                <div class="business-name">{{ business.business_name }}</div>
                <div class="business-detail">📞 {{ phone }}</div>
                <div class="business-detail">👤 Staff: {{ business.staff_name }}</div>
                <div class="business-detail">✅ Status: Active</div>
                {% if business.approved_accounts %}
                <div class="account-box">
                    🔒 {{ business.approved_accounts[0] }}
                </div>
                {% endif %}
            </div>
            {% endfor %}
            {% endif %}

            <a href="/" class="back-btn">← Back Home</a>
        </div>
    </body>
    </html>
    """, 
    total_businesses=total_businesses,
    total_messages=total_messages,
    total_alerts=total_alerts,
    total_verified=total_verified,
    businesses=BUSINESSES)

# -----------------------------------------------------------
# 🔧 UTILITY ENDPOINTS
# -----------------------------------------------------------

@app.route("/test")
def test():
    """Test system"""
    api_key = request.args.get('api_key')

    if api_key != ADMIN_API_KEY:
        return jsonify({"error": "Invalid API key"}), 403

    if not BUSINESSES:
        return jsonify({"error": "No businesses registered"}), 400

    first_phone = list(BUSINESSES.keys())[0]
    business = BUSINESSES[first_phone]
    owner_phone = business.get('owner_phone')

    test_msg = f"""🧪 *VETTA V5.0 TEST*

Business: {business.get('business_name')}
Staff: {business.get('staff_name')}

✅ System working!

Your fraud detection is active.

Test: Send a message with an unauthorized account number to trigger an alert.

---
Vetta V5.0"""

    success = send_whatsapp_message(owner_phone, test_msg)

    return jsonify({
        "status": "test_sent" if success else "failed",
        "business": business.get('business_name'),
        "owner_phone": owner_phone,
        "message": "Test message sent" if success else "Failed to send"
    })

@app.route("/health")
def health():
    """Health check"""
    return jsonify({
        "status": "healthy",
        "version": "5.0-production",
        "businesses": len(BUSINESSES),
        "timestamp": datetime.now().isoformat(),
        "twilio_configured": bool(TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN),
        "admin_phone": bool(ADMIN_PHONE),
        "email_configured": bool(SENDER_EMAIL and SENDER_PASSWORD)
    })

# -----------------------------------------------------------
# 🚀 STARTUP
# -----------------------------------------------------------

if __name__ == "__main__":
    if not ADMIN_PHONE:
        print("⚠️  WARNING: ADMIN_PHONE not set!")
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN:
        print("⚠️  WARNING: Twilio credentials incomplete!")

    print("=" * 70)
    print("🚀 VETTA WHATSAPP MONITORING SYSTEM V5.0")
    print("   PRODUCTION READY - Twilio Integration")
    print("=" * 70)
    print(f"📊 Businesses: {len(BUSINESSES)}")
    print(f"✅ Twilio: {'Configured' if TWILIO_ACCOUNT_SID else 'NOT SET'}")
    print(f"✅ WhatsApp: {TWILIO_WHATSAPP_NUMBER if TWILIO_WHATSAPP_NUMBER else 'NOT SET'}")
    print(f"✅ Admin: {ADMIN_PHONE if ADMIN_PHONE else 'NOT SET'}")
    print(f"✅ Email: {'Configured' if SENDER_EMAIL else 'NOT SET'}")
    print("=" * 70)
    print("🎯 Production Features:")
    print("   • Real-time fraud detection")
    print("   • Twilio WhatsApp messaging")
    print("   • Daily/Weekly/Monthly reports")
    print("   • Excel email reports")
    print("   • Subscription management")
    print("   • No sandbox restrictions")
    print("=" * 70)
    print("🌐 Webhook: https://your-app.repl.co/webhook")
    print("📊 Dashboard: https://your-app.repl.co/status")
    print("=" * 70)

    app.run(host="0.0.0.0", port=5000, debug=False)