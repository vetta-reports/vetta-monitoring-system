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
from openpyxl.styles import Font, PatternFill
import io

from threading import Thread
import time

# -----------------------------------------------------------
# 🔄 KEEP-ALIVE (Prevents Replit from sleeping)
# -----------------------------------------------------------

def keep_alive():
    """Ping the app every 5 minutes to keep it awake"""
    while True:
        try:
            time.sleep(300)  # Wait 5 minutes (300 seconds)
            requests.get("http://localhost:5000/health", timeout=5)
            print("🔄 Keep-alive ping")
        except Exception as e:
            print(f"Keep-alive error: {e}")

# -----------------------------------------------------------
# 🔧 CONFIGURATION - VETTA V5.0 FINAL
# -----------------------------------------------------------
app = Flask(__name__)

# Twilio Configuration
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
ADMIN_API_KEY = os.getenv("ADMIN_API_KEY", "vetta_secure_2024")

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
    """Send WhatsApp message via Twilio API"""
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN or not TWILIO_WHATSAPP_NUMBER:
        print("❌ Missing Twilio credentials")
        return False

    try:
        from requests.auth import HTTPBasicAuth

        url = f"https://api.twilio.com/2010-04-01/Accounts/{TWILIO_ACCOUNT_SID}/Messages.json"

        clean_phone = re.sub(r'\D', '', phone)
        to_number = f"whatsapp:+{clean_phone}"

        from_number = TWILIO_WHATSAPP_NUMBER.strip()
        if not from_number.startswith('whatsapp:'):
            if from_number.startswith('+'):
                from_number = f"whatsapp:{from_number}"
            else:
                from_number = f"whatsapp:+{from_number}"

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
            print(f"✅ Twilio message sent to {phone}")
            return True
        else:
            print(f"❌ Twilio error: {response.status_code}")
            print(f"   Response: {response.text}")
            logging.error(f"Twilio failed: {response.text}")
            return False

    except Exception as e:
        print(f"❌ Send error: {e}")
        logging.exception("Twilio exception")
        return False

send_whatsapp_message = send_twilio_whatsapp_message

def send_admin_notification(title, message):
    """Send notification to admin"""
    if ADMIN_PHONE:
        clean_admin_phone = re.sub(r'\D', '', ADMIN_PHONE)
        full_message = f"{title}\n\n{message}\n\nTime: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        send_whatsapp_message(clean_admin_phone, full_message)
    print(f"[ADMIN] {title}: {message}")

# -----------------------------------------------------------
# 📧 EMAIL FUNCTIONS
# -----------------------------------------------------------

def create_excel_report(business, metrics_data, report_type='daily'):
    """Create Excel report"""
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

        ws['A7'] = "Metric"
        ws['B7'] = "Value"
        ws['A7'].fill = header_fill
        ws['B7'].fill = header_fill
        ws['A7'].font = header_font
        ws['B7'].font = header_font

        row = 8
        metrics_display = {
            'total_messages': 'Total Messages',
            'unique_customers': 'Unique Customers',
            'payments_verified': 'Payments Verified',
            'alerts_triggered': 'Fraud Alerts'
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
        logging.exception(f"Excel error: {e}")
        return None

def send_email_report(to_email, subject, body_text, excel_attachment=None, filename="report.xlsx"):
    """Send email with Excel attachment"""
    if not SENDER_EMAIL or not SENDER_PASSWORD:
        print("❌ Email not configured")
        return False

    if not to_email or '@' not in to_email:
        print("❌ Invalid email")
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
        logging.exception(f"Email error: {e}")
        return False

# -----------------------------------------------------------
# 📊 SUBSCRIPTION & BUSINESS DEFAULTS
# -----------------------------------------------------------

def check_subscription(business):
    """Check subscription status"""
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
                return True, f"Trial - {days_left} days"
            except:
                pass
        return True, "Trial"

    return False, "Expired"

def ensure_business_defaults(business):
    """Ensure business has all defaults"""
    if 'report_settings' not in business:
        business['report_settings'] = {
            'channel': 'whatsapp',
            'email': business.get('owner_email'),
            'auto_send': {'daily': True, 'weekly': False, 'monthly': False}
        }

    if 'subscription' not in business:
        now = datetime.now()
        trial_end = now + timedelta(days=30)
        business['subscription'] = {
            'plan': 'trial',
            'status': 'trial',
            'started_at': now.isoformat(),
            'expiry_date': trial_end.date().isoformat()
        }

    if 'last_report_sent' not in business:
        business['last_report_sent'] = {'daily': None, 'weekly': None, 'monthly': None}

    return business

# -----------------------------------------------------------
# 📈 METRICS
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
        logging.error(f"Archive error: {e}")

def reset_metrics_if_needed(business_phone):
    """Reset daily metrics"""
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

def get_metrics_range(business_phone, start_date, end_date):
    """Aggregate metrics over date range"""
    if business_phone not in METRICS_HISTORY:
        return {
            'total_messages': 0,
            'unique_customers': 0,
            'payments_verified': 0,
            'alerts_triggered': 0
        }

    aggregated = {
        'total_messages': 0,
        'unique_customers_set': set(),
        'payments_verified': 0,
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
            aggregated['alerts_triggered'] += day_data.get('alerts_triggered', 0)

            customers = day_data.get('unique_customers', [])
            if isinstance(customers, list):
                aggregated['unique_customers_set'].update(customers)
        current += timedelta(days=1)

    return {
        'total_messages': aggregated['total_messages'],
        'unique_customers': len(aggregated['unique_customers_set']),
        'payments_verified': aggregated['payments_verified'],
        'alerts_triggered': aggregated['alerts_triggered']
    }

# -----------------------------------------------------------
# 🔍 FRAUD DETECTION
# -----------------------------------------------------------

def detect_fraud(message, business, customer_phone):
    """Detect unauthorized accounts"""
    try:
        business_name = business.get('business_name', 'Unknown')
        approved_patterns = business.get('approved_accounts', [])
        staff_name = business.get('staff_name', 'Staff')
        owner_phone = business.get('owner_phone')
        business_phone = business.get('business_whatsapp')

        detected_accounts = re.findall(r'\b\d{10}\b', message)
        if not detected_accounts:
            return False

        print(f"🔍 Detected: {detected_accounts}")

        approved_account_numbers = []
        for pattern in approved_patterns:
            match = re.search(r'\b\d{10}\b', pattern)
            if match:
                approved_account_numbers.append(match.group(0))

        unauthorized_accounts = [acc for acc in detected_accounts if acc not in approved_account_numbers]

        if not unauthorized_accounts:
            print(f"✅ All authorized")
            if business_phone:
                DAILY_METRICS[business_phone]['payments_verified'] += 1
            return False

        # FRAUD ALERT
        unauthorized_list = ', '.join(unauthorized_accounts)
        message_excerpt = message[:100]

        if owner_phone:
            alert_text = f"""VETTA FRAUD ALERT

Business: {business_name}
Staff: {staff_name}
Time: {datetime.now().strftime('%H:%M')}

UNAUTHORIZED ACCOUNT DETECTED
Account: {unauthorized_list}

From: {customer_phone}
Message: {message_excerpt}

Your Approved Accounts:
{chr(10).join(approved_patterns)}

Contact your staff immediately!

Vetta Alert System"""
            send_whatsapp_message(owner_phone, alert_text)

        send_admin_notification(
            "Fraud Detected",
            f"Business: {business_name}\nStaff: {staff_name}\nAccount: {unauthorized_list}"
        )

        if business_phone:
            DAILY_METRICS[business_phone]['alerts_triggered'] += 1

        return True

    except Exception as e:
        logging.exception("Fraud detection error")
        return False

# -----------------------------------------------------------
# 📊 REPORT GENERATION
# -----------------------------------------------------------

def prepare_report_payload(business, metrics, report_type='daily'):
    """Prepare report"""
    business_name = business.get('business_name', 'Unknown')
    staff_name = business.get('staff_name', 'Unknown')

    unique_customers = metrics.get('unique_customers', 0)
    if isinstance(unique_customers, set):
        unique_customers = len(unique_customers)

    status_line = "All clear" if metrics.get('alerts_triggered', 0) == 0 else f"{metrics['alerts_triggered']} fraud alerts"

    report_text = f"""VETTA {report_type.upper()} REPORT

Business: {business_name}
Staff: {staff_name}
Date: {datetime.now().strftime('%B %d, %Y')}

Activity:
- Messages: {metrics.get('total_messages', 0)}
- Customers: {unique_customers}
- Verified Payments: {metrics.get('payments_verified', 0)}
- Fraud Alerts: {metrics.get('alerts_triggered', 0)}

Status: {status_line}

Vetta Monitoring
Reply #help for commands"""

    excel_buffer = create_excel_report(business, metrics, report_type)

    return {
        'text': report_text,
        'excel': excel_buffer,
        'subject': f"Vetta {report_type.capitalize()} Report - {business_name}"
    }

def send_report_via_preferences(business, payload, business_phone):
    """Send report via preferred channel"""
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
    """Generate daily report"""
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
                'total_messages': archived.get('total_messages', 0),
                'unique_customers': set(archived.get('unique_customers', [])),
                'alerts_triggered': archived.get('alerts_triggered', 0),
                'payments_verified': archived.get('payments_verified', 0)
            }
        elif pre_reset_snapshot:
            metrics = pre_reset_snapshot
        else:
            metrics = DAILY_METRICS[business_phone]

        payload = prepare_report_payload(business, metrics, 'daily')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Daily report error")
        return False

def generate_weekly_report(business, business_phone):
    """Generate weekly report"""
    try:
        ensure_business_defaults(business)
        archive_daily_metrics(business_phone)

        end_date = datetime.now().date()
        start_date = end_date - timedelta(days=6)

        metrics = get_metrics_range(business_phone, start_date, end_date)
        payload = prepare_report_payload(business, metrics, 'weekly')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Weekly report error")
        return False

def generate_monthly_report(business, business_phone):
    """Generate monthly report"""
    try:
        ensure_business_defaults(business)
        archive_daily_metrics(business_phone)

        end_date = datetime.now().date()
        start_date = end_date - timedelta(days=29)

        metrics = get_metrics_range(business_phone, start_date, end_date)
        payload = prepare_report_payload(business, metrics, 'monthly')
        return send_report_via_preferences(business, payload, business_phone)

    except Exception as e:
        logging.exception("Monthly report error")
        return False

# -----------------------------------------------------------
# 💬 TWILIO WEBHOOK
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle Twilio WhatsApp webhook"""

    if request.method == "GET":
        return "Webhook Active", 200

    try:
        data = request.form.to_dict()
        print(f"📥 Webhook: {data}")

        from_number = data.get("From", "")
        to_number = data.get("To", "")
        message_text = data.get("Body", "")

        customer_phone = re.sub(r'\D', '', from_number)
        to_business_phone = re.sub(r'\D', '', to_number)

        print(f"📩 From {customer_phone} to {to_business_phone}: {message_text[:50]}...")

        if not customer_phone or not message_text:
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Find business
        business = None
        business_phone = None

        for phone_key, biz in BUSINESSES.items():
            biz_whatsapp_clean = re.sub(r'\D', '', biz.get('business_whatsapp', ''))
            if biz_whatsapp_clean == to_business_phone:
                business = biz
                business_phone = phone_key
                break

        if not business and BUSINESSES:
            business_phone = list(BUSINESSES.keys())[0]
            business = BUSINESSES[business_phone]

        if not business:
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Update metrics
        reset_metrics_if_needed(business_phone)
        DAILY_METRICS[business_phone]['total_messages'] += 1
        DAILY_METRICS[business_phone]['unique_customers'].add(customer_phone)

        # Owner commands
        owner_phone = re.sub(r'\D', '', business.get('owner_phone', ''))

        if customer_phone == owner_phone:
            command = message_text.strip().lower()

            ensure_business_defaults(business)
            is_active, sub_message = check_subscription(business)

            if command in ['#report', '#daily']:
                generate_daily_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

            elif command == '#weekly':
                generate_weekly_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

            elif command == '#monthly':
                generate_monthly_report(business, business_phone)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

            elif command == '#status':
                status_msg = f"""VETTA STATUS

Business: {business.get('business_name')}
Staff: {business.get('staff_name')}
Status: Active

Today:
- Messages: {DAILY_METRICS[business_phone]['total_messages']}
- Alerts: {DAILY_METRICS[business_phone]['alerts_triggered']}
- Verified: {DAILY_METRICS[business_phone]['payments_verified']}

Subscription: {sub_message}

Commands: #help"""
                send_whatsapp_message(owner_phone, status_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

            elif command == '#help':
                help_msg = """VETTA COMMANDS

Reports:
#daily - Today's report
#weekly - Last 7 days
#monthly - Last 30 days

Info:
#status - System check
#help - This menu

Features:
- Instant fraud alerts
- Payment verification
- Daily reports

Vetta Monitoring"""
                send_whatsapp_message(owner_phone, help_msg)
                return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Fraud detection
        detect_fraud(message_text, business, customer_phone)

        return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

    except Exception as e:
        logging.exception("Webhook error")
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
        <title>Vetta - WhatsApp Monitoring</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            * { margin: 0; padding: 0; box-sizing: border-box; }
            body { 
                font-family: -apple-system, sans-serif;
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
            .tagline { color: #666; margin-bottom: 20px; }
            .stats {
                background: #f8f9fa;
                border-radius: 10px;
                padding: 20px;
                margin: 30px 0;
            }
            .stat-number { font-size: 48px; font-weight: bold; color: #128C7E; }
            .stat-label { color: #666; margin-top: 5px; }
            .buttons { display: flex; flex-direction: column; gap: 15px; }
            .btn {
                background: #25D366;
                color: white;
                padding: 16px;
                border-radius: 12px;
                text-decoration: none;
                font-weight: 600;
                transition: all 0.3s;
            }
            .btn:hover { background: #128C7E; transform: translateY(-2px); }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="logo">🛡️</div>
            <h1>VETTA</h1>
            <p class="tagline">WhatsApp Fraud Protection</p>

            <div class="stats">
                <div class="stat-number">{{ business_count }}</div>
                <div class="stat-label">Protected Businesses</div>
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
    """Business onboarding with auto phone formatting"""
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

            # Validations
            if not business_name or not staff_name:
                return "❌ Business name and Staff Name required", 400
            if not re.match(r"^\d{10,15}$", owner_phone):
                return "❌ Invalid owner phone", 400
            if not re.match(r"^\d{10,15}$", business_phone):
                return "❌ Invalid business phone", 400

            if owner_email and '@' not in owner_email:
                return "❌ Invalid email", 400

            if not bank_name or not account_name or not re.match(r"^\d{10}$", account_number):
                return "❌ Provide Bank, Account Name, 10-digit Number", 400

            # Create business
            approved_pattern = f"{bank_name} - {account_name} - {account_number}"
            is_new = business_phone not in BUSINESSES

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
                    "auto_send": {"daily": True, "weekly": False, "monthly": False}
                },
                "subscription": {
                    "plan": "trial",
                    "status": "trial",
                    "started_at": datetime.now().isoformat(),
                    "expiry_date": (datetime.now() + timedelta(days=30)).date().isoformat()
                },
                "last_report_sent": {"daily": None, "weekly": None, "monthly": None}
            }

            BUSINESSES[business_phone] = business_data
            save_businesses(BUSINESSES)

            action = "registered" if is_new else "updated"

            # Simplified welcome message
            welcome_msg = f"""Welcome to VETTA!

Your business {business_name} has been {action}.

Staff: {staff_name}
Status: Active

Protected Account:
{approved_pattern}

Commands:
#report - Daily summary
#status - System check
#help - All commands

You will receive instant fraud alerts.

Vetta Monitoring"""

            try:
                send_result = send_whatsapp_message(owner_phone, welcome_msg)
                if not send_result:
                    print(f"⚠️ Welcome message failed - but registration succeeded")
            except Exception as e:
                logging.error(f"Welcome msg error: {e}")

            send_admin_notification(
                f"New Business {action.title()}", 
                f"Business: {business_name}\nOwner: +{owner_phone}\nStaff: {staff_name}\nAccount: {approved_pattern}"
            )

            return f"""<!DOCTYPE html><html>
            <head>
                <meta name="viewport" content="width=device-width, initial-scale=1">
                <style>
                    body {{ 
                        font-family: sans-serif; 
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
                    }}
                    .icon {{ font-size: 80px; margin-bottom: 20px; }}
                    h2 {{ color: #128C7E; margin-bottom: 10px; }}
                    .info-box {{
                        background: #f8f9fa;
                        padding: 20px;
                        border-radius: 12px;
                        margin: 20px 0;
                        text-align: left;
                    }}
                    .info-item {{ padding: 10px 0; border-bottom: 1px solid #e0e0e0; }}
                    .info-item:last-child {{ border-bottom: none; }}
                    .account-box {{
                        background: #e8f5e9;
                        padding: 20px;
                        border-radius: 12px;
                        margin: 20px 0;
                        font-family: monospace;
                        border-left: 4px solid #25D366;
                    }}
                    .btn {{
                        display: inline-block;
                        background: #25D366;
                        color: white;
                        padding: 16px 40px;
                        border-radius: 12px;
                        text-decoration: none;
                        margin-top: 20px;
                        font-weight: 600;
                    }}
                    .btn:hover {{ background: #128C7E; }}
                </style>
            </head>
            <body>
                <div class="container">
                    <div class="icon">✅</div>
                    <h2>Registration Successful!</h2>
                    <p><strong>{business_name}</strong> is now protected</p>

                    <div class="info-box">
                        <div class="info-item"><strong>Business:</strong> {business_name}</div>
                        <div class="info-item"><strong>Staff:</strong> {staff_name}</div>
                        <div class="info-item"><strong>Owner:</strong> +{owner_phone}</div>
                        <div class="info-item"><strong>Status:</strong> ✅ Active</div>
                    </div>

                    <div class="account-box">
                        <strong>🔒 Protected Account</strong><br>
                        {approved_pattern}
                    </div>

                    <p style="color: #666; margin: 20px 0;">
                        Check WhatsApp for welcome message<br>
                        You'll receive instant fraud alerts
                    </p>

                    <a href="/" class="btn">← Back Home</a>
                </div>
            </body>
            </html>"""

        except Exception as e:
            logging.exception("Onboarding error")
            return f"❌ Error: {str(e)}", 500

    # Show form with phone auto-formatting
    return render_template_string("""<!DOCTYPE html><html>
    <head>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>Register - Vetta</title>
        <style>
            body { 
                font-family: sans-serif; 
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .container { 
                max-width: 650px; 
                margin: 40px auto; 
                background: white; 
                padding: 40px; 
                border-radius: 20px;
            }
            h2 { color: #128C7E; text-align: center; }
            .info {
                background: #e8f5e9;
                border-left: 4px solid #25D366;
                padding: 15px;
                margin: 20px 0;
                border-radius: 6px;
            }
            label { display: block; margin-top: 20px; font-weight: 600; }
            input { 
                width: 100%; 
                padding: 12px; 
                margin-top: 5px; 
                border: 2px solid #ddd; 
                border-radius: 8px;
                box-sizing: border-box;
            }
            input:focus { border-color: #25D366; outline: none; }
            input.valid { border-color: #25D366; }
            input.invalid { border-color: #f44336; }
            .help { font-size: 12px; color: #999; margin-top: 5px; }
            .error { font-size: 12px; color: #f44336; margin-top: 5px; display: none; }
            .preview { font-size: 12px; color: #128C7E; margin-top: 5px; font-weight: 600; display: none; }
            .section { background: #f8f9fa; padding: 20px; border-radius: 12px; margin: 25px 0; }
            .section h3 { color: #128C7E; margin: 0 0 15px 0; }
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
            }
            button:hover { background: #128C7E; }
        </style>
        <script>
            function formatPhone(input) {
                let value = input.value.replace(/\D/g, '');
                const errorDiv = input.parentElement.querySelector('.error');
                const previewDiv = input.parentElement.querySelector('.preview');

                value = value.replace(/^0+/, '');
                if (value.length > 0 && !value.startsWith('234')) {
                    value = '234' + value;
                }

                if (value.length === 13 && value.startsWith('234')) {
                    input.classList.remove('invalid');
                    input.classList.add('valid');
                    if (errorDiv) errorDiv.style.display = 'none';
                    if (previewDiv) {
                        previewDiv.textContent = '✓ Will send to: +' + value;
                        previewDiv.style.display = 'block';
                    }
                    input.value = value;
                    return true;
                } else if (value.length > 0) {
                    input.classList.add('invalid');
                    input.classList.remove('valid');
                    if (errorDiv) {
                        errorDiv.textContent = '⚠️ Enter 11 digits (e.g., 09029054996)';
                        errorDiv.style.display = 'block';
                    }
                    if (previewDiv) previewDiv.style.display = 'none';
                    input.value = value;
                    return false;
                } else {
                    input.classList.remove('valid', 'invalid');
                    if (errorDiv) errorDiv.style.display = 'none';
                    if (previewDiv) previewDiv.style.display = 'none';
                    return false;
                }
            }

            function validateForm() {
                const ownerPhone = document.getElementById('owner_phone');
                const businessPhone = document.getElementById('business_phone');
                const accountNumber = document.getElementById('account_number');

                const ownerValid = formatPhone(ownerPhone);
                const businessValid = formatPhone(businessPhone);

                const accountValue = accountNumber.value.replace(/\D/g, '');
                accountNumber.value = accountValue;
                const accountValid = accountValue.length === 10;

                return ownerValid && businessValid && accountValid;
            }

            function setup() {
                const ownerPhone = document.getElementById('owner_phone');
                const businessPhone = document.getElementById('business_phone');
                const form = document.getElementById('regForm');

                ownerPhone.addEventListener('input', () => formatPhone(ownerPhone));
                businessPhone.addEventListener('input', () => formatPhone(businessPhone));

                form.addEventListener('submit', function(e) {
                    if (!validateForm()) {
                        e.preventDefault();
                        alert('Please fix errors before submitting.');
                        return false;
                    }
                });
            }

            window.addEventListener('DOMContentLoaded', setup);
        </script>
    </head>
    <body>
        <div class="container">
            <h2>🛡️ Register Your Business</h2>
            <p style="text-align: center; color: #666; margin-bottom: 20px;">
                Get 24/7 fraud protection
            </p>

            <div class="info">
                <strong>✅ What You Get:</strong>
                <ul style="margin: 10px 0 0 20px;">
                    <li>Instant fraud alerts</li>
                    <li>Daily activity reports</li>
                    <li>Payment verification</li>
                    <li>30-day FREE trial</li>
                </ul>
            </div>

            <form method="POST" id="regForm">
                <label>Business Name *</label>
                <input name="business_name" placeholder="Ada's Fashion Store" required>

                <label>Owner WhatsApp *</label>
                <input 
                    id="owner_phone"
                    name="owner_phone" 
                    type="tel" 
                    placeholder="09029054996" 
                    required>
                <div class="error"></div>
                <div class="preview"></div>
                <div class="help">Your number for fraud alerts</div>

                <label>Business WhatsApp *</label>
                <input 
                    id="business_phone"
                    name="business_whatsapp" 
                    type="tel" 
                    placeholder="08028950282" 
                    required>
                <div class="error"></div>
                <div class="preview"></div>
                <div class="help">Staff customer service line</div>

                <label>Staff/Line Name *</label>
                <input name="staff_name" placeholder="Tunde - Sales" required>

                <label>Email (Optional)</label>
                <input name="owner_email" type="email" placeholder="ada@example.com">

                <div class="section">
                    <h3>💳 Approved Payment Account</h3>
                    <p style="color: #666; font-size: 13px;">
                        We'll alert you if customers are asked to pay elsewhere
                    </p>

                    <label>Bank Name *</label>
                    <input name="bank_name" placeholder="UBA" required>

                    <label>Account Number *</label>
                    <input 
                        id="account_number"
                        name="account_number" 
                        maxlength="10" 
                        placeholder="1700662356" 
                        required>
                    <div class="help">Exactly 10 digits</div>

                    <label>Account Name *</label>
                    <input name="account_name" placeholder="ADA FASHION" required>
                </div>

                <button type="submit">🚀 Register (FREE)</button>
            </form>

            <p style="text-align: center; margin-top: 20px;">
                <a href="/" style="color: #666;">← Back</a>
            </p>
        </div>
    </body>
    </html>""")

@app.route("/status")
def status():
    """System status"""
    total_businesses = len(BUSINESSES)
    total_messages = sum(m['total_messages'] for m in DAILY_METRICS.values())
    total_alerts = sum(m['alerts_triggered'] for m in DAILY_METRICS.values())
    total_verified = sum(m['payments_verified'] for m in DAILY_METRICS.values())

    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Status - Vetta</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <meta http-equiv="refresh" content="30">
        <style>
            body {
                font-family: sans-serif;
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
            h1 { color: #128C7E; text-align: center; }
            .stats-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
                gap: 20px;
                margin: 30px 0;
            }
            .stat-card {
                background: #f8f9fa;
                padding: 25px;
                border-radius: 15px;
                text-align: center;
            }
            .stat-value { font-size: 48px; font-weight: bold; color: #128C7E; }
            .stat-label { color: #666; margin-top: 10px; }
            .business-item {
                background: #f8f9fa;
                padding: 20px;
                border-radius: 12px;
                margin-bottom: 15px;
            }
            .business-name { font-weight: 600; font-size: 18px; }
            .account-box {
                background: #e8f5e9;
                padding: 10px;
                border-radius: 6px;
                margin-top: 10px;
                font-family: monospace;
                font-size: 13px;
            }
            .btn {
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
        </style>
    </head>
    <body>
        <div class="container">
            <h1>🛡️ System Status</h1>
            <p style="text-align: center; color: #666; margin-bottom: 30px;">
                All Systems Operational
            </p>

            <div class="stats-grid">
                <div class="stat-card">
                    <div class="stat-value">{{ total_businesses }}</div>
                    <div class="stat-label">Protected Lines</div>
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
            <h3 style="margin: 30px 0 20px 0;">Protected Businesses</h3>
            {% for phone, business in businesses.items() %}
            <div class="business-item">
                <div class="business-name">{{ business.business_name }}</div>
                <div style="color: #666; font-size: 14px; margin: 5px 0;">
                    📞 {{ phone }}<br>
                    👤 {{ business.staff_name }}<br>
                    ✅ Active
                </div>
                {% if business.approved_accounts %}
                <div class="account-box">
                    🔒 {{ business.approved_accounts[0] }}
                </div>
                {% endif %}
            </div>
            {% endfor %}
            {% endif %}

            <a href="/" class="btn">← Back Home</a>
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
# 🔧 TEST ENDPOINTS
# -----------------------------------------------------------

@app.route("/test")
def test():
    """Test message sending"""
    api_key = request.args.get('api_key')
    test_to = request.args.get('to')

    if api_key != ADMIN_API_KEY:
        return jsonify({"error": "Invalid API key"}), 403

    test_phone = test_to if test_to else ADMIN_PHONE

    if not test_phone:
        return jsonify({"error": "No phone number"}), 400

    test_msg = f"""VETTA Test Message

Time: {datetime.now().strftime('%H:%M:%S')}

If you receive this, the system is working.

Reply #help for commands."""

    print(f"🧪 Testing to: {test_phone}")
    success = send_whatsapp_message(test_phone, test_msg)

    return jsonify({
        "status": "success" if success else "failed",
        "test_phone": test_phone,
        "message_sent": success,
        "timestamp": datetime.now().isoformat(),
        "note": "Check WhatsApp and Twilio logs"
    })

@app.route("/test-business")
def test_business():
    """Test business owner message"""
    api_key = request.args.get('api_key')

    if api_key != ADMIN_API_KEY:
        return jsonify({"error": "Invalid API key"}), 403

    if not BUSINESSES:
        return jsonify({"error": "No businesses"}), 400

    first_phone = list(BUSINESSES.keys())[0]
    business = BUSINESSES[first_phone]
    owner_phone = business.get('owner_phone')

    test_msg = f"""VETTA System Test

Business: {business.get('business_name')}
Staff: {business.get('staff_name')}

Your fraud detection is ACTIVE.

Commands:
#status - Check system
#report - Daily report
#help - All commands"""

    print(f"🧪 Testing: {business.get('business_name')}")
    print(f"   Owner: {owner_phone}")

    success = send_whatsapp_message(owner_phone, test_msg)

    return jsonify({
        "status": "success" if success else "failed",
        "business": business.get('business_name'),
        "owner_phone": owner_phone,
        "message_sent": success
    })

@app.route("/health")
def health():
    """Health check"""
    return jsonify({
        "status": "healthy",
        "version": "5.0-final",
        "businesses": len(BUSINESSES),
        "timestamp": datetime.now().isoformat(),
        "twilio": bool(TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN),
        "email": bool(SENDER_EMAIL and SENDER_PASSWORD)
    })

# -----------------------------------------------------------
# 🚀 STARTUP
# -----------------------------------------------------------

# Start keep-alive background thread
Thread(target=keep_alive, daemon=True).start()

if __name__ == "__main__":
    if not ADMIN_PHONE:
        print("⚠️  WARNING: ADMIN_PHONE not set!")
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN:
        print("⚠️  WARNING: Twilio not configured!")

    print("=" * 70)
    print("🚀 VETTA V5.0 FINAL - PRODUCTION READY")
    print("=" * 70)
    print(f"📊 Businesses: {len(BUSINESSES)}")
    print(f"✅ Twilio: {'OK' if TWILIO_ACCOUNT_SID else 'NOT SET'}")
    print(f"✅ WhatsApp: {TWILIO_WHATSAPP_NUMBER if TWILIO_WHATSAPP_NUMBER else 'NOT SET'}")
    print(f"✅ Admin: {ADMIN_PHONE if ADMIN_PHONE else 'NOT SET'}")
    print(f"✅ Email: {'OK' if SENDER_EMAIL else 'NOT SET'}")
    print("=" * 70)
    print("Features:")
    print("  • Fraud detection")
    print("  • Payment tracking")
    print("  • Daily/Weekly/Monthly reports")
    print("  • Email reports (Excel)")
    print("  • Phone auto-formatting")
    print("=" * 70)

    app.run(host="0.0.0.0", port=5000, debug=False)