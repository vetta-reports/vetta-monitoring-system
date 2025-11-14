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
# 🔧 CONFIGURATION - VETTA V5.0 (Twilio WhatsApp Integration)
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

        # Clean phone number
        clean_phone = re.sub(r'\D', '', phone)
        
        # Twilio WhatsApp requires whatsapp: prefix
        to_number = f"whatsapp:+{clean_phone}"
        from_number = f"whatsapp:{TWILIO_WHATSAPP_NUMBER}"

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

        if response.status_code == 200 or response.status_code == 201:
            print(f"✅ Twilio WhatsApp message sent to {phone}")
            return True
        else:
            print(f"❌ Twilio API error: {response.status_code} - {response.text}")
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
# 📧 EMAIL FUNCTIONS WITH EXCEL ATTACHMENTS (V5.0)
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
# 📊 SUBSCRIPTION MANAGEMENT (V5.0)
# -----------------------------------------------------------

def check_subscription(business):
    """
    Check if business subscription is active.
    Returns: (is_active, status_message)
    """
    subscription = business.get('subscription', {})
    status = subscription.get('status', 'trial')
    expiry_date_str = subscription.get('expiry_date')
    grace_until_str = subscription.get('grace_until')
    
    if status == 'active':
        if expiry_date_str:
            try:
                expiry_date = datetime.fromisoformat(expiry_date_str).date()
                if datetime.now().date() > expiry_date:
                    return False, "Subscription expired. Please renew to continue using Vetta services."
                days_left = (expiry_date - datetime.now().date()).days
                if days_left <= 7:
                    return True, f"Subscription expires in {days_left} days. Please renew soon."
            except:
                pass
        return True, "Active"
    
    elif status == 'grace':
        if grace_until_str:
            try:
                grace_until = datetime.fromisoformat(grace_until_str).date()
                if datetime.now().date() > grace_until:
                    return False, "Grace period ended. Please renew your subscription."
                days_left = (grace_until - datetime.now().date()).days
                return True, f"Grace period - {days_left} days remaining to renew."
            except:
                pass
        return False, "Subscription in grace period. Please renew."
    
    elif status == 'trial':
        if expiry_date_str:
            try:
                expiry_date = datetime.fromisoformat(expiry_date_str).date()
                if datetime.now().date() > expiry_date:
                    return False, "Trial period ended. Please subscribe to continue."
                days_left = (expiry_date - datetime.now().date()).days
                return True, f"Trial - {days_left} days remaining."
            except:
                pass
        return True, "Trial period"
    
    return False, "Subscription expired. Contact Vetta support."

def update_subscription(business_phone, plan, duration_days, payment_reference=None):
    """
    Update business subscription details.
    """
    if business_phone not in BUSINESSES:
        return False
    
    business = BUSINESSES[business_phone]
    now = datetime.now()
    expiry_date = now + timedelta(days=duration_days)
    
    if 'subscription' not in business:
        business['subscription'] = {}
    
    business['subscription'].update({
        'plan': plan,
        'status': 'active',
        'started_at': now.isoformat(),
        'expiry_date': expiry_date.date().isoformat(),
        'last_payment_at': now.isoformat(),
        'payment_reference': payment_reference or f"REF-{now.strftime('%Y%m%d%H%M%S')}",
        'grace_until': None
    })
    
    save_businesses(BUSINESSES)
    print(f"✅ Subscription updated for {business_phone}: {plan} - {duration_days} days")
    return True

# -----------------------------------------------------------
# 📈 METRICS AGGREGATION (V5.0)
# -----------------------------------------------------------

def get_metrics_range(business_phone, start_date, end_date):
    """
    Aggregate metrics across a date range.
    Returns: Dictionary with aggregated metrics (unique_customers as count)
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
            'last_payment_at': None,
            'payment_reference': None,
            'grace_until': None
        }
    
    if 'last_report_sent' not in business:
        business['last_report_sent'] = {
            'daily': None,
            'weekly': None,
            'monthly': None
        }
    
    return business

# -----------------------------------------------------------
# 🕐 AUTOMATIC SCHEDULED REPORTS (V5.0)
# -----------------------------------------------------------

def check_and_send_pending_reports(business_phone, business):
    """
    Check if any reports are due and send them automatically.
    IMPORTANT: This function modifies business data and must be called
    with proper locking to prevent concurrent modification issues.
    
    Returns: dict with sent report types and status
    """
    ensure_business_defaults(business)
    
    is_active, _ = check_subscription(business)
    if not is_active:
        return {'sent': [], 'reason': 'Subscription inactive', 'success': False}
    
    report_settings = business.get('report_settings', {})
    auto_send = report_settings.get('auto_send', {})
    last_sent = business.get('last_report_sent', {})
    
    now = datetime.now()
    today = now.date()
    sent_reports = []
    errors = []
    
    try:
        if auto_send.get('daily', True):
            last_daily = last_sent.get('daily')
            should_send = False
            
            if last_daily:
                last_daily_date = datetime.fromisoformat(last_daily).date()
                should_send = last_daily_date < today
            else:
                should_send = True
            
            if should_send:
                try:
                    if generate_daily_report(business, business_phone):
                        business['last_report_sent']['daily'] = now.isoformat()
                        sent_reports.append('daily')
                        print(f"📊 Auto-sent daily report for {business.get('business_name')}")
                    else:
                        errors.append('daily_send_failed')
                except Exception as e:
                    errors.append(f'daily_error: {str(e)}')
                    logging.exception(f"Daily report error for {business.get('business_name')}: {e}")
        
        if auto_send.get('weekly', True):
            last_weekly = last_sent.get('weekly')
            days_since_weekly = 999
            if last_weekly:
                last_weekly_date = datetime.fromisoformat(last_weekly).date()
                days_since_weekly = (today - last_weekly_date).days
            
            if days_since_weekly >= 7:
                try:
                    if generate_weekly_report(business, business_phone):
                        business['last_report_sent']['weekly'] = now.isoformat()
                        sent_reports.append('weekly')
                        print(f"📊 Auto-sent weekly report for {business.get('business_name')}")
                    else:
                        errors.append('weekly_send_failed')
                except Exception as e:
                    errors.append(f'weekly_error: {str(e)}')
                    logging.exception(f"Weekly report error for {business.get('business_name')}: {e}")
        
        if auto_send.get('monthly', True):
            last_monthly = last_sent.get('monthly')
            days_since_monthly = 999
            if last_monthly:
                last_monthly_date = datetime.fromisoformat(last_monthly).date()
                days_since_monthly = (today - last_monthly_date).days
            
            if days_since_monthly >= 30:
                try:
                    if generate_monthly_report(business, business_phone):
                        business['last_report_sent']['monthly'] = now.isoformat()
                        sent_reports.append('monthly')
                        print(f"📊 Auto-sent monthly report for {business.get('business_name')}")
                    else:
                        errors.append('monthly_send_failed')
                except Exception as e:
                    errors.append(f'monthly_error: {str(e)}')
                    logging.exception(f"Monthly report error for {business.get('business_name')}: {e}")
        
        return {
            'sent': sent_reports,
            'errors': errors,
            'reason': 'Success' if not errors else 'Partial success',
            'success': len(errors) == 0
        }
    
    except Exception as e:
        logging.exception(f"Error in check_and_send_pending_reports: {e}")
        return {
            'sent': sent_reports,
            'errors': errors + [str(e)],
            'reason': f'Error: {str(e)}',
            'success': False
        }

# -----------------------------------------------------------
# 🔍 FRAUD DETECTION (V5.0 - Twilio)
# -----------------------------------------------------------

def detect_fraud(message, business, customer_phone):
    """
    V5.0 LOGIC:
    - If the 10-digit account number is approved, mark as SAFE (no alert)
    - Only trigger alert if the account number is NOT in approved list
    - This prevents false positives when customers don't include bank/name details
    """
    try:
        business_name = business.get('business_name', 'Unknown')
        approved_patterns = business.get('approved_accounts', [])
        staff_name = business.get('staff_name', 'Unassigned Staff')
        owner_phone = business.get('owner_phone')
        business_phone = business.get('business_whatsapp')

        # Step 1: Extract all 10-digit account numbers from the message
        detected_accounts = re.findall(r'\b\d{10}\b', message)

        if not detected_accounts:
            # No account numbers found, nothing to check
            return False

        print(f"🔍 Detected accounts in message: {detected_accounts}")

        # Step 2: Extract approved account numbers from the patterns
        # Pattern format: "BANK - ACCOUNT_NAME - 1234567890"
        approved_account_numbers = []
        for pattern in approved_patterns:
            # Extract the 10-digit number from the pattern
            match = re.search(r'\b\d{10}\b', pattern)
            if match:
                approved_account_numbers.append(match.group(0))

        print(f"✅ Approved account numbers: {approved_account_numbers}")

        # Step 3: Check each detected account
        unauthorized_accounts = []
        for account in detected_accounts:
            if account not in approved_account_numbers:
                unauthorized_accounts.append(account)
                print(f"🚨 UNAUTHORIZED: {account}")
            else:
                print(f"✅ AUTHORIZED: {account}")

        # Step 4: If no unauthorized accounts, transaction is safe
        if not unauthorized_accounts:
            print(f"✅ All accounts authorized. No fraud alert needed.")
            # Optional: Increment a "safe transaction" counter
            if business_phone:
                DAILY_METRICS[business_phone]['payments_verified'] += 1
            return False

        # Step 5: FRAUD DETECTED - Send alert
        unauthorized_list = ', '.join(unauthorized_accounts)
        message_excerpt = message[:100].replace('\n', ' ')
        if len(message) > 100:
            message_excerpt += "..."

        if owner_phone:
            alert_text = """🚨 *VETTA FRAUD ALERT*

Business: {business_name}
Staff/Line: {staff_name}
Time: {current_time}

⚠️ *UNAUTHORIZED ACCOUNT NUMBER DETECTED!*
Unauthorized Account(s): {unauthorized_list}

From Customer: {customer_phone}
Message Preview: "{message_excerpt}"

✅ Your Approved Payment Details:
{approved_patterns_list}

🔍 *Action Required:* Contact your staff immediately!

---
Vetta Alert System (V5.0)""".format(
                business_name=business_name,
                staff_name=staff_name,
                current_time=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                unauthorized_list=unauthorized_list,
                customer_phone=customer_phone,
                message_excerpt=message_excerpt,
                approved_patterns_list='\n'.join(approved_patterns)
            )

            print(f"🚨 Sending fraud alert for {business_name} (Staff: {staff_name})")
            send_whatsapp_message(owner_phone, alert_text)

        send_admin_notification(
            "🚨 Fraud Detected (V5.0)",
            f"Business: {business_name}\nStaff: {staff_name}\nUnauthorized: {unauthorized_list}"
        )

        log_to_google_sheet({
            "event_type": "fraud_alert_v50",
            "business_name": business_name,
            "business_phone": business_phone,
            "details": {
                "staff_name": staff_name,
                "unauthorized_accounts": unauthorized_accounts,
                "customer_phone": customer_phone,
                "message_preview": message_excerpt
            }
        })

        if business_phone:
            DAILY_METRICS[business_phone]['alerts_triggered'] += 1

        return True

    except Exception as e:
        logging.exception("Error in detect_fraud")
        print(f"❌ Fraud detection error: {e}")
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
    Returns the pre-reset metrics snapshot for yesterday's report.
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

def log_to_google_sheet(data):
    if not SHEET_WEBHOOK_URL:
        return

    try:
        formatted_data = {
            "timestamp": datetime.now().isoformat(),
            "event_type": data.get("event_type", "unknown"),
            "business_name": data.get("business_name", ""),
            "business_phone": data.get("business_phone", ""),
            "details": json.dumps(data.get("details", {}))
        }

        response = requests.post(
            SHEET_WEBHOOK_URL, 
            json=formatted_data, 
            timeout=3
        )

        if response.status_code == 200:
            print("📊 Logged to Google Sheets")

    except requests.Timeout:
        print("⚠️ Google Sheets timeout")
    except Exception as e:
        logging.error(f"Google Sheets error: {e}")

def prepare_report_payload(business, metrics, report_type='daily'):
    """
    Prepare report payload with text and Excel for any report period.
    Returns: {'text': str, 'excel': BytesIO or None, 'subject': str}
    """
    business_name = business.get('business_name', 'Unknown')
    staff_name = business.get('staff_name', 'Unknown')
    
    unique_customers = metrics.get('unique_customers', 0)
    if isinstance(unique_customers, set):
        unique_customers = len(unique_customers)
    
    status_line = "✅ All clear - no suspicious activity detected"
    if metrics.get('alerts_triggered', 0) > 0:
        status_line = f"⚠️ {metrics['alerts_triggered']} fraud alert(s) triggered. Review your alerts."
    
    report_text = f"""📊 *VETTA {report_type.upper()} REPORT*

Business: {business_name}
Staff/Line: {staff_name}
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
Vetta Monitoring System V5.0
Reply #help for commands"""
    
    excel_buffer = create_excel_report(business, metrics, report_type)
    
    return {
        'text': report_text,
        'excel': excel_buffer,
        'subject': f"Vetta {report_type.capitalize()} Report - {business_name}"
    }

def send_report_via_preferences(business, payload, business_phone):
    """
    Send report via preferred channel (WhatsApp, Email, or Both).
    """
    report_settings = business.get('report_settings', {})
    channel = report_settings.get('channel', 'whatsapp')
    owner_phone = business.get('owner_phone')
    owner_email = report_settings.get('email') or business.get('owner_email')
    
    success = False
    
    if channel in ['whatsapp', 'both']:
        if owner_phone:
            success = send_whatsapp_message(owner_phone, payload['text'])
            if success:
                print(f"✅ WhatsApp report sent to {owner_phone}")
    
    if channel in ['email', 'both']:
        if owner_email:
            if payload['excel']:
                payload['excel'].seek(0)
            email_success = send_email_report(
                owner_email,
                payload['subject'],
                payload['text'],
                payload['excel'],
                f"{payload['subject'].replace(' ', '_')}.xlsx"
            )
            if email_success:
                print(f"✅ Email report sent to {owner_email}")
                success = True
    
    return success

def generate_daily_report(business, business_phone):
    """
    Generate and send daily report via preferred channel.
    
    CRITICAL: Reads yesterday's data from METRICS_HISTORY archive to avoid zero-data bug.
    
    Logic:
    1. Calculate yesterday's date
    2. Ensure reset has happened and data is archived (reset returns pre-reset snapshot)
    3. Read yesterday's data from METRICS_HISTORY archive
    4. If no archive exists, use the snapshot returned by reset
    5. Send report with actual yesterday's data
    """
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
                'last_reset': archived.get('last_reset', yesterday_str)
            }
        elif pre_reset_snapshot:
            metrics = pre_reset_snapshot
        else:
            metrics = {
                'date': yesterday,
                'total_messages': 0,
                'unique_customers': set(),
                'alerts_triggered': 0,
                'payments_verified': 0,
                'unattended_chats': 0,
                'last_reset': yesterday
            }
        
        payload = prepare_report_payload(business, metrics, 'daily')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Error generating daily report")
        return False

def generate_weekly_report(business, business_phone):
    """Generate and send weekly report via preferred channel."""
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
    """Generate and send monthly report via preferred channel."""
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
# 💬 TWILIO WEBHOOK (V5.0)
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle Twilio WhatsApp webhook and route message to correct business."""

    # Webhook verification (GET) - Twilio uses different verification
    if request.method == "GET":
        # Twilio doesn't use hub.verify_token, but keeping for compatibility
        token = request.args.get("hub.verify_token") or request.args.get("verify_token")
        challenge = request.args.get("hub.challenge")

        if token == VERIFY_TOKEN and challenge:
            print("✅ Webhook verified!")
            return challenge
        
        # If no challenge, just return OK for Twilio
        return "OK", 200

    # Message processing (POST) - Twilio format
    try:
        data = request.form.to_dict()  # Twilio sends form data, not JSON
        
        # Twilio payload structure
        from_number = data.get("From", "")  # whatsapp:+1234567890
        to_number = data.get("To", "")      # whatsapp:+17124850910
        message_text = data.get("Body", "")
        
        print(f"📥 Twilio webhook: From={from_number}, To={to_number}, Body={message_text[:50]}")

        # Extract phone numbers (remove whatsapp: prefix)
        customer_phone = re.sub(r'\D', '', from_number)
        to_business_phone = re.sub(r'\D', '', to_number)

        if not customer_phone or not message_text:
            return jsonify(success=True), 200

        # Find business by matching the business_whatsapp field
        business = None
        business_phone = None
        
        for phone_key, biz in BUSINESSES.items():
            biz_whatsapp = re.sub(r'\D', '', biz.get('business_whatsapp', ''))
            if biz_whatsapp == to_business_phone:
                business = biz
                business_phone = phone_key
                break
        
        if not business:
            # Try fallback to first business
            if BUSINESSES:
                business_phone = list(BUSINESSES.keys())[0]
                business = BUSINESSES[business_phone]
                print(f"⚠️ Fallback to first business: {business_phone}")
            else:
                print("⚠️ No business registered. Ignoring.")
                return jsonify(success=True), 200

        # Process the message
        print(f"📩 Message for {business['business_name']} from {customer_phone}: {message_text[:50]}...")

        # Update metrics
        reset_metrics_if_needed(business_phone)
        DAILY_METRICS[business_phone]['total_messages'] += 1
        DAILY_METRICS[business_phone]['unique_customers'].add(customer_phone)

        # Check for owner commands
        owner_phone = business.get('owner_phone', '')
        clean_customer_phone = re.sub(r'\D', '', customer_phone)

        if clean_customer_phone == owner_phone:
            command = message_text.strip().lower()
            
            ensure_business_defaults(business)
            is_active, sub_message = check_subscription(business)
            
            if not is_active and command not in ['#subscription', '#help']:
                expired_msg = f"""⚠️ *SUBSCRIPTION REQUIRED*

{sub_message}

Reply #subscription for renewal details.
Contact support: vetta.reports@gmail.com

---
Vetta Monitoring V5.0"""
                send_whatsapp_message(owner_phone, expired_msg)
                return jsonify(success=True), 200

            if command in ['#dailyreport', '#report', '#daily']:
                generate_daily_report(business, business_phone)
                return jsonify(success=True), 200
            
            elif command == '#weekly' or command == '#weeklyreport':
                generate_weekly_report(business, business_phone)
                return jsonify(success=True), 200
            
            elif command == '#monthly' or command == '#monthlyreport':
                generate_monthly_report(business, business_phone)
                return jsonify(success=True), 200

            elif command == '#status':
                report_settings = business.get('report_settings', {})
                channel = report_settings.get('channel', 'whatsapp')
                status_msg = f"""📊 *VETTA STATUS*

Business: {business.get('business_name')}  
Staff: {business.get('staff_name')}
Status: ✅ Active & Monitoring

*Today's Stats:*
• Messages: {DAILY_METRICS[business_phone]['total_messages']}
• Alerts: {DAILY_METRICS[business_phone]['alerts_triggered']}
• Safe Payments: {DAILY_METRICS[business_phone]['payments_verified']}
• Unique Customers: {len(DAILY_METRICS[business_phone]['unique_customers'])}

*Settings:*
• Report Delivery: {channel.upper()}
• Subscription: {sub_message}

All systems operational 🛡️
Powered by Twilio (V5.0)

Commands: #help for full list"""
                send_whatsapp_message(owner_phone, status_msg)
                return jsonify(success=True), 200
            
            elif command == '#subscription':
                subscription = business.get('subscription', {})
                plan = subscription.get('plan', 'trial')
                status = subscription.get('status', 'trial')
                expiry = subscription.get('expiry_date', 'N/A')
                
                sub_msg = f"""📋 *SUBSCRIPTION DETAILS*

Plan: {plan.upper()}
Status: {status.upper()}
Expiry Date: {expiry}

{sub_message}

To renew or upgrade:
📧 Email: vetta.reports@gmail.com
💬 WhatsApp: +234 705 336 7539

---
Vetta Monitoring V5.0"""
                send_whatsapp_message(owner_phone, sub_msg)
                return jsonify(success=True), 200
            
            elif command == '#settings':
                report_settings = business.get('report_settings', {})
                channel = report_settings.get('channel', 'whatsapp')
                email = report_settings.get('email', 'Not set')
                auto_send = report_settings.get('auto_send', {})
                
                settings_msg = f"""⚙️ *REPORT SETTINGS*

*Delivery Channel:* {channel.upper()}
*Email Address:* {email}

*Auto-Send Reports:*
• Daily: {'✅' if auto_send.get('daily') else '❌'}
• Weekly: {'✅' if auto_send.get('weekly') else '❌'}
• Monthly: {'✅' if auto_send.get('monthly') else '❌'}

To change settings, contact support:
📧 vetta.reports@gmail.com

---
Vetta Monitoring V5.0"""
                send_whatsapp_message(owner_phone, settings_msg)
                return jsonify(success=True), 200

            elif command == '#help':
                help_msg = f"""💡 *VETTA COMMANDS*

*Reports:*
• #daily - Today's summary
• #weekly - Last 7 days report
• #monthly - Last 30 days report

*Information:*
• #status - System & stats
• #subscription - Plan details
• #settings - Report preferences

*Auto Features:*
• Instant fraud alerts 🚨
• Unauthorized account detection
• Payment verification ✅
• Excel email reports 📊

Questions? Reply "support"  

---
Vetta Monitoring V5.0"""
                send_whatsapp_message(owner_phone, help_msg)
                return jsonify(success=True), 200

        # Check for fraud
        detect_fraud(message_text, business, customer_phone)

        return jsonify(success=True), 200

    except Exception as e:
        logging.exception("Webhook processing error")
        return jsonify(success=False, error=str(e)), 500

# -----------------------------------------------------------
# 🌐 FRONTEND
# -----------------------------------------------------------

@app.route("/")
def home():
    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Vetta Monitoring V5.0</title>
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
            button, .btn {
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
            button:hover, .btn:hover { background: #128C7E; transform: translateY(-2px); }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="logo">🛡️</div>
            <h1>VETTA</h1>
            <p class="tagline">WhatsApp Monitoring & Risk Alert System</p>
            <p class="version">Version 5.0 - Twilio Integration</p>
            <div class="badge">Powered by Twilio</div>

            <div class="stats">
                <div class="stat-number">{{ business_count }}</div>
                <div class="stat-label">Business Lines Protected</div>
            </div>

            <div class="buttons">
                <a href="/onboard" class="btn">Register Business Line</a>
                <a href="/status" class="btn" style="background:#075E54">System Status</a>
            </div>
        </div>
    </body>
    </html>
    """, business_count=len(BUSINESSES))

@app.route("/onboard", methods=["GET", "POST"])
def onboard():
    """Business onboarding (V5.0)"""
    if request.method == "POST":
        try:
            business_name = request.form.get("business_name", "").strip()
            owner_phone = re.sub(r'\D', '', request.form.get("owner_phone", "").strip())
            business_phone = re.sub(r'\D', '', request.form.get("business_whatsapp", "").strip())
            staff_name = request.form.get("staff_name", "").strip()

            bank_name = request.form.get("bank_name", "").strip().upper()
            account_number = re.sub(r'\D', '', request.form.get("account_number", "").strip())
            account_name = request.form.get("account_name", "").strip().upper()

            if not business_name or not staff_name:
                return "❌ Business name and Staff Name are required", 400
            if not re.match(r"^\d{10,15}$", owner_phone):
                return "❌ Invalid owner phone (10-15 digits required)", 400
            if not re.match(r"^\d{10,15}$", business_phone):
                return "❌ Invalid business phone (10-15 digits required)", 400

            # Twilio WhatsApp number constraint
            twilio_phone_clean = re.sub(r'\D', '', TWILIO_WHATSAPP_NUMBER) if TWILIO_WHATSAPP_NUMBER else ""
            if business_phone != twilio_phone_clean:
                return f"❌ Business WhatsApp must be your Twilio number: {TWILIO_WHATSAPP_NUMBER}", 400
            if owner_phone != ADMIN_PHONE:
                return f"❌ Owner Phone must be: {ADMIN_PHONE}", 400

            # Validate account details
            if not bank_name or not account_name or not re.match(r"^\d{10}$", account_number):
                return "❌ Provide Bank Name, Account Name, and 10-digit Account Number", 400

            # Create standardized pattern
            approved_pattern = f"{bank_name} - {account_name} - {account_number}"
            approved_accounts = [approved_pattern]

            is_new = business_phone not in BUSINESSES

            business_data = {
                "business_name": business_name,
                "owner_phone": owner_phone,
                "business_whatsapp": business_phone,
                "staff_name": staff_name,
                "approved_accounts": approved_accounts,
                "onboarded_date": BUSINESSES.get(business_phone, {}).get(
                    "onboarded_date", 
                    datetime.now().isoformat()
                ),
                "status": "active"
            }

            BUSINESSES[business_phone] = business_data
            save_businesses(BUSINESSES)

            action = "registered" if is_new else "updated"

            welcome_msg = """👋 *Welcome to VETTA V5.0!*

Your business line has been successfully {action}.

*Business:* {business_name}
*Staff/Line:* {staff_name}
*Status:* ✅ Active & Monitoring

*What We Monitor:*
• Unauthorized account numbers
• Suspicious payment requests

*Approved Payment Details:*
{approved_accounts_list}

*Your Commands:*
• #report - Daily summary
• #status - System check
• #help - Command list

You'll receive instant alerts for any unauthorized accounts!

---
Powered by Twilio 🛡️""".format(
                action=action,
                business_name=business_name,
                staff_name=staff_name,
                approved_accounts_list='\n• '.join(approved_accounts)
            )

            send_whatsapp_message(owner_phone, welcome_msg)

            send_admin_notification(
                f"Business {action.title()} (V5.0)",
                f"{business_name} ({staff_name})\nAccount: {approved_pattern}"
            )

            return f"""<html><body style="text-align:center;padding:50px;font-family:sans-serif;">
                <h2>✅ Success!</h2>
                <p>Your business has been {action}!</p>
                <p><strong>Monitored Account:</strong></p>
                <p style="background:#f0f0f0;padding:15px;border-radius:8px;margin:20px 0;">{approved_pattern}</p>
                <p>Check WhatsApp for your welcome message!</p>
                <p style="margin-top:30px;"><a href="/" style="color:#25D366;">← Back to Home</a></p>
                </body></html>"""

        except Exception as e:
            logging.exception("Onboarding error")
            return f"❌ Error: {str(e)}", 500

    # Display form
    admin_phone_display = ADMIN_PHONE if ADMIN_PHONE else "YOUR_VERIFIED_PHONE"
    twilio_phone_display = TWILIO_WHATSAPP_NUMBER if TWILIO_WHATSAPP_NUMBER else "YOUR_TWILIO_NUMBER"
    return render_template_string(f"""<!DOCTYPE html><html>
    <head>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {{ font-family: sans-serif; padding: 20px; background: #f5f5f5; }}
            .form-container {{ max-width: 600px; margin: 0 auto; background: white; padding: 40px; border-radius: 12px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }}
            h2 {{ color: #128C7E; margin-bottom: 10px; }}
            .notice {{ background: #fff3cd; border-left: 4px solid #ffc107; padding: 15px; margin: 20px 0; border-radius: 4px; }}
            .notice strong {{ color: #856404; }}
            label {{ display: block; margin-top: 20px; font-weight: 600; color: #333; }}
            input, textarea {{ width: 100%; padding: 12px; margin-top: 5px; border: 2px solid #ddd; border-radius: 8px; font-size: 14px; }}
            input:focus {{ border-color: #25D366; outline: none; }}
            .section {{ background: #f8f9fa; padding: 20px; border-radius: 8px; margin: 20px 0; }}
            .section h3 {{ color: #128C7E; margin-bottom: 15px; }}
            button {{ width: 100%; padding: 16px; background: #25D366; color: white; border: none; border-radius: 8px; font-size: 16px; font-weight: 600; cursor: pointer; margin-top: 30px; }}
            button:hover {{ background: #128C7E; }}
            .back-link {{ display: block; text-align: center; margin-top: 20px; color: #666; text-decoration: none; }}
        </style>
    </head>
    <body>
        <div class="form-container">
            <h2>📋 Register Business Line</h2>
            <p style="color: #666; margin-bottom: 20px;">Version 5.0 - Twilio WhatsApp</p>

            <div class="notice">
                <strong>⚠️ Configuration Notice:</strong><br>
                • Owner Phone must be: <strong>{admin_phone_display}</strong><br>
                • Business WhatsApp must be: <strong>{twilio_phone_display}</strong>
            </div>

            <form method="POST">
                <label>Business Name *</label>
                <input name="business_name" placeholder="e.g., Ada's Fashion Store" required>

                <label>Owner WhatsApp Number *</label>
                <input name="owner_phone" value="{admin_phone_display}" placeholder="{admin_phone_display}" required>

                <label>Business WhatsApp Number *</label>
                <input name="business_whatsapp" value="{twilio_phone_display}" placeholder="{twilio_phone_display}" required>

                <label>Staff/Line Name *</label>
                <input name="staff_name" placeholder="e.g., Tunde - Sales Line" required>

                <div class="section">
                    <h3>Approved Payment Account</h3>

                    <label>Bank Name *</label>
                    <input name="bank_name" placeholder="e.g., UBA, GTBank, Access Bank" required>

                    <label>Account Number *</label>
                    <input name="account_number" type="text" pattern="[0-9]{10}" title="Enter exactly 10 digits" inputmode="numeric" placeholder="10 digits (e.g., 1234567890)" required>

                    <label>Account Name *</label>
                    <input name="account_name" placeholder="e.g., JOHN DOE" required>
                </div>

                <button type="submit">Register Business Line</button>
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
                font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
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
                box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            }
            h1 {
                color: #128C7E;
                text-align: center;
                margin-bottom: 10px;
            }
            .version {
                text-align: center;
                color: #999;
                font-size: 14px;
                margin-bottom: 30px;
            }
            .status-indicator {
                display: inline-block;
                width: 12px;
                height: 12px;
                background: #25D366;
                border-radius: 50%;
                margin-right: 8px;
                animation: pulse 2s infinite;
            }
            @keyframes pulse {
                0%, 100% { opacity: 1; }
                50% { opacity: 0.5; }
            }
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
                margin-bottom: 10px;
            }
            .stat-label {
                color: #666;
                font-size: 14px;
            }
            .businesses-list {
                margin-top: 30px;
            }
            .business-item {
                background: #f8f9fa;
                padding: 20px;
                border-radius: 12px;
                margin-bottom: 15px;
            }
            .business-name {
                font-weight: 600;
                color: #333;
                font-size: 18px;
                margin-bottom: 8px;
            }
            .business-detail {
                color: #666;
                font-size: 14px;
                margin: 5px 0;
            }
            .approved-account {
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
                transition: all 0.3s;
            }
            .back-btn:hover {
                background: #128C7E;
                transform: translateY(-2px);
            }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>🛡️ System Status</h1>
            <p class="version">Vetta V5.0 - Twilio Integration</p>
            <p style="text-align: center; color: #666; margin-bottom: 30px;">
                <span class="status-indicator"></span>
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
            <div class="businesses-list">
                <h3 style="margin-bottom: 20px; color: #333;">Monitored Businesses</h3>
                {% for phone, business in businesses.items() %}
                <div class="business-item">
                    <div class="business-name">{{ business.business_name }}</div>
                    <div class="business-detail">📞 Line: {{ phone }}</div>
                    <div class="business-detail">👤 Staff: {{ business.staff_name }}</div>
                    <div class="business-detail">✅ Status: Active & Monitoring</div>
                    {% if business.approved_accounts %}
                    <div class="approved-account">
                        🔒 Protected Account: {{ business.approved_accounts[0] }}
                    </div>
                    {% endif %}
                </div>
                {% endfor %}
            </div>
            {% endif %}

            <a href="/" class="back-btn">← Back to Home</a>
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
    """Test fraud detection manually"""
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

✅ System is working correctly!

Your fraud detection is active and monitoring for unauthorized accounts.

Test Cases:
1. Send authorized account number → No alert
2. Send unauthorized number → Alert triggered

---
Vetta V5.0 Test System"""

    success = send_whatsapp_message(owner_phone, test_msg)

    return jsonify({
        "status": "test_sent" if success else "test_failed",
        "business": business.get('business_name'),
        "owner_phone": owner_phone
    })

@app.route("/health")
def health():
    """Health check endpoint"""
    return jsonify({
        "status": "healthy",
        "version": "5.0",
        "businesses": len(BUSINESSES),
        "timestamp": datetime.now().isoformat(),
        "twilio_configured": bool(TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN and TWILIO_WHATSAPP_NUMBER),
        "admin_phone_set": bool(ADMIN_PHONE),
        "email_configured": bool(SENDER_EMAIL and SENDER_PASSWORD)
    })

@app.route("/cron/send-reports")
def cron_send_reports():
    """
    Cron endpoint to automatically check and send pending reports for all businesses.
    Can be triggered by Replit Cron Jobs, APScheduler, or external schedulers.
    
    Usage: GET /cron/send-reports?api_key=YOUR_API_KEY
    
    This endpoint uses proper locking to prevent concurrent execution issues.
    """
    api_key = request.args.get('api_key')
    
    if api_key != ADMIN_API_KEY:
        return jsonify({"error": "Invalid API key"}), 403
    
    if not BUSINESSES:
        return jsonify({
            "status": "no_businesses",
            "message": "No businesses registered",
            "timestamp": datetime.now().isoformat()
        }), 200
    
    with data_lock:
        results = {}
        total_sent = 0
        total_errors = 0
        has_failures = False
        
        for business_phone, business in BUSINESSES.items():
            try:
                result = check_and_send_pending_reports(business_phone, business)
                business_name = business.get('business_name', 'Unknown')
                results[business_name] = result
                total_sent += len(result.get('sent', []))
                
                if not result.get('success', False):
                    has_failures = True
                    total_errors += len(result.get('errors', []))
            
            except Exception as e:
                business_name = business.get('business_name', 'Unknown')
                results[business_name] = {
                    'sent': [],
                    'errors': [str(e)],
                    'reason': f'Exception: {str(e)}',
                    'success': False
                }
                has_failures = True
                total_errors += 1
                logging.exception(f"Error processing reports for {business_name}: {e}")
        
        if results:
            save_businesses(BUSINESSES)
    
    status_code = 207 if has_failures else 200
    
    return jsonify({
        "status": "partial_success" if has_failures else "success",
        "timestamp": datetime.now().isoformat(),
        "total_businesses_checked": len(BUSINESSES),
        "total_reports_sent": total_sent,
        "total_errors": total_errors,
        "has_failures": has_failures,
        "details": results
    }), status_code

# -----------------------------------------------------------
# 🕐 APSCHEDULER SETUP (Optional - for Always On deployments)
# -----------------------------------------------------------

def scheduled_report_job():
    """
    Job function called by APScheduler to send automatic reports.
    Makes authenticated request to the cron endpoint.
    """
    try:
        import requests
        base_url = f"http://localhost:5000"
        response = requests.get(
            f"{base_url}/cron/send-reports",
            params={'api_key': ADMIN_API_KEY},
            timeout=60
        )
        if response.status_code in [200, 207]:
            data = response.json()
            print(f"✅ Scheduled job completed: {data.get('total_reports_sent', 0)} reports sent")
        else:
            print(f"⚠️ Scheduled job failed with status {response.status_code}")
    except Exception as e:
        logging.exception(f"Scheduled job error: {e}")

scheduler = None
ENABLE_SCHEDULER = os.getenv('ENABLE_SCHEDULER', 'false').lower() == 'true'

def init_scheduler():
    """Initialize APScheduler for automatic report sending (Always On only)"""
    global scheduler
    
    if not ENABLE_SCHEDULER:
        print("⏰ APScheduler DISABLED (use ENABLE_SCHEDULER=true for Always On)")
        print("   Using external cron endpoint: /cron/send-reports")
        return
    
    try:
        scheduler = BackgroundScheduler()
        
        scheduler.add_job(
            func=scheduled_report_job,
            trigger=CronTrigger(hour=9, minute=0),
            id='daily_reports',
            name='Send daily reports at 9:00 AM',
            replace_existing=True
        )
        
        scheduler.add_job(
            func=scheduled_report_job,
            trigger=CronTrigger(day_of_week='mon', hour=9, minute=0),
            id='weekly_reports',
            name='Send weekly reports on Monday at 9:00 AM',
            replace_existing=True
        )
        
        scheduler.add_job(
            func=scheduled_report_job,
            trigger=CronTrigger(day=1, hour=9, minute=0),
            id='monthly_reports',
            name='Send monthly reports on 1st at 9:00 AM',
            replace_existing=True
        )
        
        scheduler.start()
        print("✅ APScheduler ENABLED - Background jobs scheduled")
        print("   • Daily: 9:00 AM")
        print("   • Weekly: Monday 9:00 AM")
        print("   • Monthly: 1st of month 9:00 AM")
        
        atexit.register(lambda: scheduler.shutdown())
        
    except Exception as e:
        logging.exception(f"Failed to initialize scheduler: {e}")
        print(f"⚠️ APScheduler initialization failed: {e}")

# -----------------------------------------------------------
# 🚀 STARTUP
# -----------------------------------------------------------

if __name__ == "__main__":
    if not ADMIN_PHONE:
        print("!!! FATAL: ADMIN_PHONE not set in Secrets !!!")
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN or not TWILIO_WHATSAPP_NUMBER:
        print("!!! FATAL: Twilio credentials not complete in Secrets !!!")

    print("=" * 60)
    print("🚀 VETTA WHATSAPP MONITORING SYSTEM V5.0")
    print("   Twilio WhatsApp Integration")
    print("=" * 60)
    print(f"📊 Business lines loaded: {len(BUSINESSES)}")
    print(f"✅ Twilio API configured")
    print(f"✅ Twilio WhatsApp Number: {TWILIO_WHATSAPP_NUMBER}")
    print(f"✅ Verified Phone: {ADMIN_PHONE}")
    print(f"✅ Email configured: {bool(SENDER_EMAIL)}")
    print("=" * 60)
    print("🎯 V5.0 Features:")
    print("   • Migrated to Twilio WhatsApp API")
    print("   • Real-time fraud detection")
    print("   • AUTOMATIC Daily/Weekly/Monthly Reports")
    print("   • Email reports with Excel attachments")
    print("   • Subscription management")
    print("=" * 60)
    
    init_scheduler()
    
    print("=" * 60)
    app.run(host="0.0.0.0", port=5000, debug=False)