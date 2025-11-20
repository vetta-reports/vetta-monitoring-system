import os, re, json, logging, requests
from flask import Flask, request, jsonify, render_template_string, redirect, url_for
from datetime import datetime, timedelta
from collections import defaultdict
from threading import Lock, Thread
import time
import shutil
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import io
from whatsapp_service import WhatsAppService

# -----------------------------------------------------------
# 🔧 CONFIGURATION - VETTA V6.1 (Fully Automated)
# -----------------------------------------------------------
app = Flask(__name__)

# Environment Variables
ADMIN_PHONE = os.getenv("ADMIN_PHONE_NUMBER")
TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN")
TWILIO_WHATSAPP_NUMBER = os.getenv("TWILIO_WHATSAPP_NUMBER", "+2348082255802")  # UPDATED

# Meta-Approved Template SIDs (Updated November 2025)
TEMPLATE_WELCOME = "HXeb05773758cc5230923dc76d76103012"  # vetta_welcome_alert_v2 (4 variables)
TEMPLATE_FRAUD_ALERT = "HXec45841027b47201dfe6af41cdc007b9"  # vetta_fraud_alert_v2 (6 variables)
TEMPLATE_DAILY_REPORT = "HX9ed4aa0d6fa67f0955d2d8fdbda96c65"  # vetta_daily_report (7 variables)

# Email & Payment
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")
PAYSTACK_SECRET_KEY = os.getenv("PAYSTACK_SECRET_KEY")

# Settings
VERIFY_TOKEN = "vetta_verify_token"
ADMIN_API_KEY = os.getenv("ADMIN_API_KEY", "test_key_2024")
DATA_FILE = "business_data.json"
METRICS_FILE = "metrics_history.json"
BACKUP_DIR = "backups"

data_lock = Lock()

# Initialize WhatsApp Service with CORRECT NUMBER
wa = WhatsAppService(
    TWILIO_ACCOUNT_SID,
    TWILIO_AUTH_TOKEN,
    TWILIO_WHATSAPP_NUMBER  # FIXED: Now uses the correct new number
)

logging.basicConfig(
    filename='vetta_errors.log', 
    level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# -----------------------------------------------------------
# 💾 DATA MANAGEMENT
# -----------------------------------------------------------

def ensure_backup_dir():
    if not os.path.exists(BACKUP_DIR):
        os.makedirs(BACKUP_DIR)

def load_businesses():
    """Load businesses from JSON"""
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
    """Load metrics with proper set deserialization"""
    if os.path.exists(METRICS_FILE):
        try:
            with open(METRICS_FILE, "r") as f:
                data = json.load(f)
                # Convert customer lists back to sets
                for phone, metrics in data.items():
                    if 'unique_customers' in metrics and isinstance(metrics['unique_customers'], list):
                        metrics['unique_customers'] = set(metrics['unique_customers'])
                    if 'last_reset' in metrics:
                        metrics['last_reset'] = datetime.fromisoformat(metrics['last_reset']).date()
                    if 'date' in metrics:
                        metrics['date'] = datetime.fromisoformat(metrics['date']).date()
                return data
        except Exception as e:
            logging.error(f"Failed to load metrics: {e}")
    return {}

def save_metrics_history(history):
    """Save metrics with proper set serialization"""
    try:
        serializable_history = {}
        for phone, metrics in history.items():
            serializable_metrics = metrics.copy()
            # Convert sets to lists for JSON
            if 'unique_customers' in serializable_metrics:
                serializable_metrics['unique_customers'] = list(serializable_metrics['unique_customers'])
            # Convert dates to ISO strings
            if 'last_reset' in serializable_metrics:
                serializable_metrics['last_reset'] = serializable_metrics['last_reset'].isoformat()
            if 'date' in serializable_metrics:
                serializable_metrics['date'] = serializable_metrics['date'].isoformat()
            serializable_history[phone] = serializable_metrics

        with open(METRICS_FILE, "w") as f:
            json.dump(serializable_history, f, indent=2)
        print("✅ Metrics saved")
    except Exception as e:
        logging.error(f"Failed to save metrics: {e}")

BUSINESSES = load_businesses()
DAILY_METRICS = load_metrics_history()

# Initialize metrics for existing lines if not present
for biz_id, business in BUSINESSES.items():
    for line in business.get('whatsapp_lines', []):
        line_phone = line.get('phone')
        if line_phone and line_phone not in DAILY_METRICS:
            DAILY_METRICS[line_phone] = {
                'date': datetime.now().date(),
                'total_messages': 0,
                'unique_customers': set(),
                'alerts_triggered': 0,
                'last_reset': datetime.now().date(),
                'payments_verified': 0,
                'unattended_chats': 0
            }

# -----------------------------------------------------------
# 📱 TWILIO TEMPLATE MESSAGING (FIXED)
# -----------------------------------------------------------

def send_template_message(phone, template_sid, variables=None):
    """
    Production-grade wrapper for WhatsApp template sending.

    Args:
        phone: Phone number (e.g., "2349029054996")
        template_sid: Twilio template SID
        variables: Dict with string keys {"1": "val1", "2": "val2", ...}

    Returns:
        Boolean: True if sent successfully
    """
    try:
        if variables is None:
            variables = {}

        # Ensure all keys and values are strings
        safe_vars = {str(k): str(v) for k, v in variables.items()}

        # Normalize phone
        clean_phone = re.sub(r'\D', '', str(phone))
        if not clean_phone:
            print("❌ Empty phone provided")
            return False

        print(f"📤 Sending template {template_sid[:20]}... to {clean_phone}")

        # Call WhatsAppService (it handles retry logic)
        msg_sid = wa.send_template(
            to_number=clean_phone,
            template_sid=str(template_sid),
            variables=safe_vars
        )

        if msg_sid:
            print(f"✅ Template sent (SID={msg_sid})")
            return True
        else:
            print("❌ Template send failed")
            return False

    except Exception as e:
        print(f"❌ send_template_message error: {e}")
        logging.exception("send_template_message error")
        return False

def send_admin_notification(title, message):
    """Send notification to admin using welcome template (4 variables)"""
    if ADMIN_PHONE:
        clean_admin_phone = re.sub(r'\D', '', str(ADMIN_PHONE))
        # vetta_welcome_alert_v2 requires 4 variables: {{1}}, {{2}}, {{3}}, {{4}}
        template_vars = {
            '1': 'Vetta Admin Panel',                    # {{1}} = Business name
            '2': str(title),                             # {{2}} = Message/Title
            '3': 'N/A',                                  # {{3}} = Monitored line (N/A for admin)
            '4': datetime.now().strftime('%B %d, %Y')   # {{4}} = Date
        }
        send_template_message(clean_admin_phone, TEMPLATE_WELCOME, template_vars)
    print(f"[ADMIN] {title}: {message}")

# -----------------------------------------------------------
# 📊 AUTOMATED REPORTING SYSTEM
# -----------------------------------------------------------

def send_daily_report(business_id, business, line):
    """Send automated daily report"""
    try:
        owner_phone = business.get('owner_phone')
        business_name = business.get('business_name', 'Your Business')
        staff_name = line.get('staff_name', 'Staff')
        line_phone = line.get('phone')

        if not owner_phone or not line_phone:
            return False

        # Check subscription
        is_active, sub_message = check_subscription(business)
        if not is_active:
            print(f"⏭️ Skipping report for {business_name} - {sub_message}")
            return False

        # Get today's metrics
        metrics = DAILY_METRICS.get(line_phone, {})
        total_messages = metrics.get('total_messages', 0)
        unique_customers = len(metrics.get('unique_customers', set()))
        alerts = metrics.get('alerts_triggered', 0)
        payments_verified = metrics.get('payments_verified', 0)

        # Template variables (vetta_daily_report - 7 variables)
        today = datetime.now().strftime('%B %d, %Y')
        status_msg = '✅ All clear - no suspicious activity' if alerts == 0 else f'⚠️ {alerts} security alerts detected'

        template_vars = {
            '1': str(business_name),
            '2': str(today),
            '3': str(total_messages),
            '4': str(unique_customers),
            '5': str(alerts),
            '6': str(payments_verified),
            '7': str(status_msg)
        }

        # CRITICAL DEBUG
        print(f"\n{'='*60}")
        print(f"📊 DAILY REPORT")
        print(f"   Business: {business_name}")
        print(f"   Staff Line: {line_phone}")
        print(f"   👤 Report Recipient (OWNER): {owner_phone}")
        print(f"   Messages: {total_messages} | Customers: {unique_customers}")
        print(f"   Alerts: {alerts} | Payments: {payments_verified}")
        print(f"{'='*60}\n")

        # CRITICAL: Send to OWNER_PHONE, not line_phone!
        success = send_template_message(owner_phone, TEMPLATE_DAILY_REPORT, template_vars)

        if success:
            if 'automation' not in business:
                business['automation'] = {}
            business['automation']['last_daily_report'] = datetime.now().isoformat()
            save_businesses(BUSINESSES)
            print(f"✅ Daily report sent to OWNER: +{owner_phone}")
        else:
            print(f"❌ Failed to send daily report")

        return success

    except Exception as e:
        logging.exception(f"Error sending daily report: {e}")
        return False

def send_weekly_report(business_id, business):
    """Send automated weekly report"""
    try:
        owner_phone = business.get('owner_phone')
        business_name = business.get('business_name', 'Your Business')

        if not owner_phone:
            return False

        is_active, sub_message = check_subscription(business)
        if not is_active:
            print(f"⏭️ Skipping weekly report for {business_name} - {sub_message}")
            return False

        # Aggregate metrics across all lines
        total_messages = 0
        unique_customers_set = set()
        total_alerts = 0
        total_payments = 0

        for line in business.get('whatsapp_lines', []):
            line_phone = line.get('phone')
            if line_phone in DAILY_METRICS:
                metrics = DAILY_METRICS[line_phone]
                total_messages += metrics.get('total_messages', 0)
                unique_customers_set.update(metrics.get('unique_customers', set()))
                total_alerts += metrics.get('alerts_triggered', 0)
                total_payments += metrics.get('payments_verified', 0)

        week_period = f"{(datetime.now() - timedelta(days=7)).strftime('%b %d')} - {datetime.now().strftime('%b %d, %Y')}"
        status_msg = '✅ All clear - no suspicious activity' if total_alerts == 0 else f'⚠️ {total_alerts} security alerts detected'

        template_vars = {
            '1': str(business_name),
            '2': f"Week: {week_period}",
            '3': str(total_messages),
            '4': str(len(unique_customers_set)),
            '5': str(total_alerts),
            '6': str(total_payments),
            '7': str(status_msg)
        }

        success = send_template_message(owner_phone, TEMPLATE_DAILY_REPORT, template_vars)

        if success:
            if 'automation' not in business:
                business['automation'] = {}
            business['automation']['last_weekly_report'] = datetime.now().isoformat()
            save_businesses(BUSINESSES)
            print(f"✅ Weekly report sent to {business_name}")

        return success

    except Exception as e:
        logging.exception(f"Error sending weekly report: {e}")
        return False

def send_monthly_report(business_id, business):
    """Send automated monthly report"""
    try:
        owner_phone = business.get('owner_phone')
        business_name = business.get('business_name', 'Your Business')

        if not owner_phone:
            return False

        is_active, sub_message = check_subscription(business)
        if not is_active:
            print(f"⏭️ Skipping monthly report for {business_name} - {sub_message}")
            return False

        # Aggregate metrics
        total_messages = 0
        unique_customers_set = set()
        total_alerts = 0
        total_payments = 0

        for line in business.get('whatsapp_lines', []):
            line_phone = line.get('phone')
            if line_phone in DAILY_METRICS:
                metrics = DAILY_METRICS[line_phone]
                total_messages += metrics.get('total_messages', 0)
                unique_customers_set.update(metrics.get('unique_customers', set()))
                total_alerts += metrics.get('alerts_triggered', 0)
                total_payments += metrics.get('payments_verified', 0)

        month_period = f"{(datetime.now() - timedelta(days=30)).strftime('%b %d')} - {datetime.now().strftime('%b %d, %Y')}"
        status_msg = '✅ All clear - no suspicious activity' if total_alerts == 0 else f'⚠️ {total_alerts} security alerts detected'

        template_vars = {
            '1': str(business_name),
            '2': f"Month: {month_period}",
            '3': str(total_messages),
            '4': str(len(unique_customers_set)),
            '5': str(total_alerts),
            '6': str(total_payments),
            '7': str(status_msg)
        }

        success = send_template_message(owner_phone, TEMPLATE_DAILY_REPORT, template_vars)

        if success:
            if 'automation' not in business:
                business['automation'] = {}
            business['automation']['last_monthly_report'] = datetime.now().isoformat()
            save_businesses(BUSINESSES)
            print(f"✅ Monthly report sent to {business_name}")

        return success

    except Exception as e:
        logging.exception(f"Error sending monthly report: {e}")
        return False

def send_all_daily_reports():
    """Send daily reports to all active businesses"""
    print(f"\n{'='*60}")
    print(f"📊 AUTOMATED DAILY REPORTS - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*60}")

    sent_count = 0
    for biz_id, business in BUSINESSES.items():
        for line in business.get('whatsapp_lines', []):
            if line.get('status') == 'active':
                if send_daily_report(biz_id, business, line):
                    sent_count += 1

    print(f"✅ Sent {sent_count} daily reports\n")
    return sent_count

def send_all_weekly_reports():
    """Send weekly reports to all active businesses"""
    print(f"\n{'='*60}")
    print(f"📊 AUTOMATED WEEKLY REPORTS - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*60}")

    sent_count = 0
    for biz_id, business in BUSINESSES.items():
        if send_weekly_report(biz_id, business):
            sent_count += 1

    print(f"✅ Sent {sent_count} weekly reports\n")
    return sent_count

def send_all_monthly_reports():
    """Send monthly reports to all active businesses"""
    print(f"\n{'='*60}")
    print(f"📊 AUTOMATED MONTHLY REPORTS - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*60}")

    sent_count = 0
    for biz_id, business in BUSINESSES.items():
        if send_monthly_report(biz_id, business):
            sent_count += 1

    print(f"✅ Sent {sent_count} monthly reports\n")
    return sent_count

def reset_daily_metrics():
    """Reset daily metrics at midnight (automated)"""
    print(f"\n{'='*60}")
    print(f"🔄 RESETTING DAILY METRICS - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*60}")

    today = datetime.now().date()

    for line_phone in DAILY_METRICS.keys():
        DAILY_METRICS[line_phone] = {
            'date': today,
            'total_messages': 0,
            'unique_customers': set(),
            'alerts_triggered': 0,
            'last_reset': today,
            'payments_verified': 0,
            'unattended_chats': 0
        }

    save_metrics_history(DAILY_METRICS)
    print(f"✅ Metrics reset for {len(DAILY_METRICS)} lines\n")

# -----------------------------------------------------------
# 🆔 BUSINESS ID MANAGEMENT
# -----------------------------------------------------------

def generate_business_id(owner_phone):
    """Generate unique business ID"""
    clean_phone = re.sub(r'\D', '', owner_phone)
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
    return f"BIZ_{clean_phone}_{timestamp}"

def find_business_by_owner(owner_phone):
    """Find business by owner phone"""
    clean_owner = re.sub(r'\D', '', owner_phone)
    for biz_id, biz in BUSINESSES.items():
        if re.sub(r'\D', '', biz.get('owner_phone', '')) == clean_owner:
            return biz_id, biz
    return None, None

def find_business_by_whatsapp_line(whatsapp_phone):
    """Find business and line by WhatsApp number"""
    clean_wa = re.sub(r'\D', '', whatsapp_phone)
    for biz_id, biz in BUSINESSES.items():
        for line in biz.get('whatsapp_lines', []):
            if re.sub(r'\D', '', line.get('phone', '')) == clean_wa:
                return biz_id, biz, line
    return None, None, None

# -----------------------------------------------------------
# 📊 SUBSCRIPTION MANAGEMENT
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
                return True, f"Trial - {days_left} days left"
            except:
                pass
        return True, "Trial active"

    return False, "Subscription expired"

def initialize_paystack_payment(email, amount, business_id):
    """Initialize Paystack payment for subscription"""
    if not PAYSTACK_SECRET_KEY:
        return None

    try:
        url = "https://api.paystack.co/transaction/initialize"
        headers = {
            "Authorization": f"Bearer {PAYSTACK_SECRET_KEY}",
            "Content-Type": "application/json"
        }

        data = {
            "email": email,
            "amount": amount * 100,
            "reference": f"VETTA_{business_id}_{datetime.now().strftime('%Y%m%d%H%M%S')}",
            "callback_url": f"{request.host_url}payment/verify",
            "metadata": {
                "business_id": business_id,
                "plan": "monthly" if amount == 5000 else "annual"
            }
        }

        response = requests.post(url, json=data, headers=headers)

        if response.status_code == 200:
            result = response.json()
            if result.get('status'):
                return result['data']['authorization_url']

        return None

    except Exception as e:
        logging.error(f"Paystack init error: {e}")
        return None

# -----------------------------------------------------------
# 🔍 FRAUD DETECTION
# -----------------------------------------------------------

def detect_fraud(message, business, line, customer_phone):
    """Detect unauthorized accounts in messages"""
    try:
        business_name = business.get('business_name', 'Unknown')
        staff_name = line.get('staff_name', 'Unassigned')
        approved_patterns = line.get('approved_accounts', [])
        owner_phone = business.get('owner_phone')
        line_phone = line.get('phone')

        detected_accounts = re.findall(r'\b\d{10}\b', message)

        if not detected_accounts:
            return False

        approved_account_numbers = []
        for pattern in approved_patterns:
            match = re.search(r'\b\d{10}\b', pattern)
            if match:
                approved_account_numbers.append(match.group(0))

        unauthorized_accounts = [acc for acc in detected_accounts if acc not in approved_account_numbers]

        if not unauthorized_accounts:
            if line_phone:
                DAILY_METRICS[line_phone]['payments_verified'] += 1
                save_metrics_history(DAILY_METRICS)
            return False

        # FRAUD DETECTED - vetta_fraud_alert_v2 requires 6 variables
        unauthorized_list = ', '.join(unauthorized_accounts)

        if owner_phone:
            # CRITICAL DEBUG: Verify alert goes to OWNER, not staff line
            print(f"\n{'='*60}")
            print(f"🚨 FRAUD ALERT TRIGGERED")
            print(f"   Business: {business_name}")
            print(f"   Staff Line: {line_phone}")
            print(f"   Unauthorized Accounts: {unauthorized_list}")
            print(f"   👤 Alert Recipient (OWNER): {owner_phone}")
            print(f"   ❌ NOT sending to staff line: {line_phone}")
            print(f"{'='*60}\n")

            # Template variables for vetta_fraud_alert_v2 (6 variables)
            template_vars = {
                '1': str(business_name),          # {{1}} = Business name
                '2': str(staff_name),             # {{2}} = Staff name
                '3': str(line_phone),             # {{3}} = WhatsApp line
                '4': str(unauthorized_list),      # {{4}} = Unauthorized account(s)
                '5': str(customer_phone),         # {{5}} = Customer phone
                '6': datetime.now().strftime('%B %d, %Y at %I:%M %p')  # {{6}} = Timestamp
            }

            # CRITICAL: Send to OWNER_PHONE, not line_phone!
            alert_sent = send_template_message(owner_phone, TEMPLATE_FRAUD_ALERT, template_vars)

            if alert_sent:
                print(f"✅ Fraud alert sent to OWNER: +{owner_phone}")
            else:
                print(f"❌ Failed to send fraud alert to owner")
                logging.error(f"Fraud alert failed for {business_name}")

        if line_phone:
            DAILY_METRICS[line_phone]['alerts_triggered'] += 1
            save_metrics_history(DAILY_METRICS)

        return True

    except Exception as e:
        logging.exception("Error in detect_fraud")
        return False

# -----------------------------------------------------------
# 💬 TWILIO WEBHOOK
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle incoming WhatsApp messages"""

    if request.method == "GET":
        return "Webhook Active - Vetta V6.1", 200

    try:
        data = request.form.to_dict()
        print(f"📥 Webhook: {data}")

        from_number = data.get("From", "")
        to_number = data.get("To", "")
        message_text = data.get("Body", "")

        customer_phone = re.sub(r'\D', '', from_number)
        to_business_phone = re.sub(r'\D', '', to_number)

        if not customer_phone or not message_text:
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        # Find business and line
        biz_id, business, line = find_business_by_whatsapp_line(to_business_phone)

        if not business or not line:
            print(f"❌ No business found for {to_business_phone}")
            return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

        line_phone = line.get('phone')

        # Update metrics
        if line_phone:
            if line_phone not in DAILY_METRICS or DAILY_METRICS[line_phone]['last_reset'] != datetime.now().date():
                DAILY_METRICS[line_phone] = {
                    'date': datetime.now().date(),
                    'total_messages': 0,
                    'unique_customers': set(),
                    'alerts_triggered': 0,
                    'last_reset': datetime.now().date(),
                    'payments_verified': 0,
                    'unattended_chats': 0
                }

            DAILY_METRICS[line_phone]['total_messages'] += 1
            DAILY_METRICS[line_phone]['unique_customers'].add(customer_phone)
            save_metrics_history(DAILY_METRICS)

        # Check for fraud
        detect_fraud(message_text, business, line, customer_phone)

        return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 200

    except Exception as e:
        logging.exception("Webhook error")
        return '<?xml version="1.0" encoding="UTF-8"?><Response></Response>', 500

# -----------------------------------------------------------
# 🌐 FRONTEND ROUTES (keeping all your existing routes)
# -----------------------------------------------------------

@app.route("/")
def home():
    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Vetta - WhatsApp Business Protection</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            * { margin: 0; padding: 0; box-sizing: border-box; }
            body { 
                font-family: -apple-system, sans-serif;
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .container {
                max-width: 500px;
                margin: 40px auto;
                background: white;
                border-radius: 20px;
                padding: 40px;
                text-align: center;
                box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            }
            .logo { font-size: 80px; margin-bottom: 20px; }
            h1 { color: #128C7E; font-size: 42px; margin-bottom: 10px; }
            .tagline { color: #666; font-size: 18px; margin-bottom: 30px; }
            .features {
                background: #f8f9fa;
                padding: 25px;
                border-radius: 12px;
                margin: 30px 0;
                text-align: left;
            }
            .features h3 { color: #128C7E; margin-bottom: 15px; }
            .feature-item {
                padding: 12px 0;
                font-size: 16px;
                color: #333;
            }
            .feature-item::before {
                content: "✓ ";
                color: #25D366;
                font-weight: bold;
                margin-right: 8px;
            }
            .btn {
                display: block;
                background: #25D366;
                color: white;
                padding: 18px;
                border-radius: 12px;
                text-decoration: none;
                font-size: 18px;
                font-weight: 600;
                margin: 15px 0;
                transition: all 0.3s;
            }
            .btn:hover { background: #128C7E; transform: translateY(-2px); }
            .btn-secondary {
                background: #075E54;
            }
            .stats {
                margin-top: 30px;
                padding-top: 30px;
                border-top: 2px solid #f0f0f0;
            }
            .stat-number {
                font-size: 48px;
                font-weight: bold;
                color: #128C7E;
            }
            .stat-label {
                color: #666;
                font-size: 14px;
                margin-top: 5px;
            }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="logo">🛡️</div>
            <h1>VETTA</h1>
            <p class="tagline">Stop Fraud on Your WhatsApp Business</p>

            <div class="features">
                <h3>🎯 What We Do:</h3>
                <div class="feature-item">Catch staff sharing wrong account numbers</div>
                <div class="feature-item">Get instant fraud alerts on your phone</div>
                <div class="feature-item">Monitor multiple WhatsApp lines</div>
                <div class="feature-item">Daily reports on your business</div>
            </div>

            <a href="/register" class="btn">🚀 Start Free Trial (30 Days)</a>
            <a href="/manage" class="btn btn-secondary">⚙️ Manage My Business</a>

            <div class="stats">
                <div class="stat-number">{{ business_count }}</div>
                <div class="stat-label">Businesses Protected</div>
            </div>
        </div>
    </body>
    </html>
    """, business_count=len(BUSINESSES))

@app.route("/register", methods=["GET", "POST"])
def register():
    """Simplified registration"""
    if request.method == "POST":
        try:
            business_name = request.form.get("business_name", "").strip()
            owner_phone = re.sub(r'\D', '', request.form.get("owner_phone", "").strip())
            owner_email = request.form.get("owner_email", "").strip().lower()

            line1_phone = re.sub(r'\D', '', request.form.get("line1_phone", "").strip())
            line1_staff = request.form.get("line1_staff", "").strip()
            line1_bank = request.form.get("line1_bank", "").strip().upper()
            line1_account = re.sub(r'\D', '', request.form.get("line1_account", "").strip())
            line1_name = request.form.get("line1_name", "").strip().upper()

            if not line1_staff:
                line1_staff = "Staff"

            # Validation
            if not business_name or not owner_phone or not line1_phone:
                return "❌ Please fill all required fields", 400

            if not re.match(r"^\d{13}$", owner_phone):
                return "❌ Invalid owner phone number (must be 234...)", 400

            if not re.match(r"^\d{13}$", line1_phone):
                return "❌ Invalid WhatsApp line number (must be 234...)", 400

            if not re.match(r"^\d{10}$", line1_account):
                return "❌ Account number must be 10 digits", 400

            # CRITICAL CHECK: Ensure owner phone ≠ monitored line
            if owner_phone == line1_phone:
                return "❌ ERROR: Owner phone and monitored WhatsApp line cannot be the same! The owner must use a DIFFERENT number to receive alerts.", 400

            existing_biz_id, existing_biz = find_business_by_owner(owner_phone)

            if existing_biz_id:
                return redirect(url_for('manage', message='You already have a business registered. Use Manage to add more lines.'))

            business_id = generate_business_id(owner_phone)

            business_data = {
                "business_name": business_name,
                "owner_phone": owner_phone,
                "owner_email": owner_email if owner_email else None,
                "whatsapp_lines": [
                    {
                        "phone": line1_phone,
                        "staff_name": line1_staff,
                        "approved_accounts": [f"{line1_bank} - {line1_name} - {line1_account}"],
                        "status": "active",
                        "added_date": datetime.now().isoformat()
                    }
                ],
                "subscription": {
                    "plan": "trial",
                    "status": "trial",
                    "started_at": datetime.now().isoformat(),
                    "expiry_date": (datetime.now() + timedelta(days=30)).date().isoformat()
                },
                "created_at": datetime.now().isoformat(),
                "status": "active"
            }

            BUSINESSES[business_id] = business_data
            save_businesses(BUSINESSES)

            # Initialize metrics for new line
            DAILY_METRICS[line1_phone] = {
                'date': datetime.now().date(),
                'total_messages': 0,
                'unique_customers': set(),
                'alerts_triggered': 0,
                'last_reset': datetime.now().date(),
                'payments_verified': 0,
                'unattended_chats': 0
            }
            save_metrics_history(DAILY_METRICS)

            # FIXED: Send welcome message to OWNER'S phone, NOT the monitored line
            start_date = datetime.now().strftime('%B %d, %Y')
            template_vars = {
                '1': business_name,
                '2': business_name,
                '3': line1_phone,  # FIXED: Show the MONITORED line number, not owner
                '4': start_date
            }

            # CRITICAL DEBUG: Log to verify correct recipient
            print(f"\n{'='*60}")
            print(f"📤 SENDING WELCOME MESSAGE")
            print(f"   Business: {business_name}")
            print(f"   👤 Owner Phone (RECIPIENT): {owner_phone}")
            print(f"   📱 Monitored Line (shown in message): {line1_phone}")
            print(f"   Template: TEMPLATE_WELCOME")
            print(f"{'='*60}\n")

            # Send to OWNER_PHONE, not line1_phone!
            welcome_sent = send_template_message(owner_phone, TEMPLATE_WELCOME, template_vars)

            if welcome_sent:
                print(f"✅ Welcome message sent to OWNER: +{owner_phone}")
            else:
                print(f"❌ Failed to send welcome message to owner")
                logging.error(f"Welcome message failed for business {business_name}")

            send_admin_notification(
                "✅ New Business Registered",
                f"Business: {business_name}\nOwner: +{owner_phone}\nLine: {line1_staff}"
            )

            return redirect(url_for('success', biz_id=business_id))

        except Exception as e:
            logging.exception("Registration error")
            return f"❌ Registration failed: {str(e)}", 500

    # GET - Show form
    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Register - Vetta</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {
                font-family: -apple-system, sans-serif;
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .container {
                max-width: 600px;
                margin: 20px auto;
                background: white;
                border-radius: 20px;
                padding: 40px;
            }
            h2 { color: #128C7E; margin-bottom: 30px; }
            .section {
                background: #f8f9fa;
                padding: 20px;
                border-radius: 12px;
                margin: 25px 0;
            }
            .section h3 {
                color: #128C7E;
                margin: 0 0 15px 0;
                font-size: 18px;
            }
            label {
                display: block;
                margin-top: 15px;
                font-weight: 600;
                color: #333;
            }
            input {
                width: 100%;
                padding: 12px;
                margin-top: 5px;
                border: 2px solid #ddd;
                border-radius: 8px;
                font-size: 16px;
            }
            input:focus { border-color: #25D366; outline: none; }
            .help-text {
                font-size: 13px;
                color: #999;
                margin-top: 5px;
            }
            button {
                width: 100%;
                padding: 18px;
                background: #25D366;
                color: white;
                border: none;
                border-radius: 12px;
                font-size: 18px;
                font-weight: 600;
                cursor: pointer;
                margin-top: 30px;
            }
            button:hover { background: #128C7E; }
            .required { color: #d32f2f; }
        </style>
    </head>
    <body>
        <div class="container">
            <h2>🚀 Start Your Free Trial</h2>
            <p style="color: #666; margin-bottom: 20px;">30 days free - No credit card needed</p>

            <form method="POST">
                <div class="section">
                    <h3>👤 Your Information</h3>
                    <p style="color: #d32f2f; background: #ffebee; padding: 10px; border-radius: 6px; font-size: 14px; margin-bottom: 15px;">
                        <strong>⚠️ IMPORTANT:</strong> Use your PERSONAL WhatsApp number here. All fraud alerts and reports will be sent to THIS number only. Your staff will NOT receive any notifications.
                    </p>

                    <label>Business Name <span class="required">*</span></label>
                    <input name="business_name" placeholder="E.g., Ada's Fashion Store" required>

                    <label>Your WhatsApp Number (Owner) <span class="required">*</span></label>
                    <input name="owner_phone" type="tel" placeholder="E.g., 2349029054996" required>
                    <div class="help-text">🔒 Only YOU will receive alerts here (staff won't know they're being monitored)</div>

                    <label>Your Email (Optional)</label>
                    <input name="owner_email" type="email" placeholder="E.g., ada@gmail.com">
                    <div class="help-text">For weekly reports</div>
                </div>

                <div class="section">
                    <h3>📱 First WhatsApp Line to Monitor</h3>
                    <p style="color: #666; font-size: 14px; margin-bottom: 15px;">
                        This is the WhatsApp number your staff uses to chat with customers. It should be DIFFERENT from your personal number above.
                    </p>

                    <label>WhatsApp Number (Staff Line) <span class="required">*</span></label>
                    <input name="line1_phone" type="tel" placeholder="E.g., 2348028950282" required>
                    <div class="help-text">The line your staff uses (must be different from owner number)</div>

                    <label>Staff Name (Optional)</label>
                    <input name="line1_staff" placeholder="E.g., Tunde - Sales (leave empty if you operate it yourself)">
                </div>

                <div class="section">
                    <h3>💳 Your Approved Account</h3>
                    <p style="color: #666; font-size: 14px; margin-bottom: 15px;">
                        We'll alert you if customers are asked to pay anywhere else
                    </p>

                    <label>Bank Name <span class="required">*</span></label>
                    <input name="line1_bank" placeholder="E.g., UBA" required>

                    <label>Account Number <span class="required">*</span></label>
                    <input name="line1_account" type="tel" maxlength="10" placeholder="E.g., 1234567890" required>

                    <label>Account Name <span class="required">*</span></label>
                    <input name="line1_name" placeholder="E.g., ADA FASHION STORE" required>
                </div>

                <button type="submit">✅ Register My Business (FREE)</button>
            </form>

            <a href="/" style="display: block; text-align: center; margin-top: 20px; color: #666; text-decoration: none;">← Back</a>
        </div>
    </body>
    </html>
    """)

@app.route("/success")
def success():
    """Registration success page"""
    biz_id = request.args.get('biz_id')
    business = BUSINESSES.get(biz_id)

    if not business:
        return redirect(url_for('home'))

    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Success - Vetta</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {
                font-family: -apple-system, sans-serif;
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                min-height: 100vh;
                padding: 20px;
            }
            .container {
                max-width: 600px;
                margin: 40px auto;
                background: white;
                border-radius: 20px;
                padding: 40px;
                text-align: center;
            }
            .success-icon { font-size: 100px; margin-bottom: 20px; }
            h2 { color: #128C7E; margin-bottom: 20px; }
            .info-box {
                background: #e8f5e9;
                padding: 20px;
                border-radius: 12px;
                margin: 30px 0;
                text-align: left;
            }
            .info-item {
                padding: 10px 0;
                border-bottom: 1px solid #c8e6c9;
            }
            .info-item:last-child { border-bottom: none; }
            .btn {
                display: inline-block;
                background: #25D366;
                color: white;
                padding: 16px 40px;
                border-radius: 12px;
                text-decoration: none;
                margin: 10px;
                font-weight: 600;
            }
            .btn:hover { background: #128C7E; }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="success-icon">✅</div>
            <h2>Welcome to Vetta!</h2>
            <p style="color: #666; margin-bottom: 30px;">Your business is now protected</p>

            <div class="info-box">
                <h3 style="color: #128C7E; margin-bottom: 15px;">What happens next:</h3>
                <div class="info-item">✓ Check your WhatsApp for welcome message</div>
                <div class="info-item">✓ You'll get instant alerts for fraud</div>
                <div class="info-item">✓ Daily reports every evening at 8 PM</div>
                <div class="info-item">✓ 30 days free trial starts now</div>
            </div>

            <a href="/manage?owner={{ owner_phone }}" class="btn">⚙️ Manage Business</a>
            <a href="/" class="btn" style="background: #075E54;">← Home</a>
        </div>
    </body>
    </html>
    """, owner_phone=business.get('owner_phone'))

@app.route("/manage", methods=["GET", "POST"])
def manage():
    """Business management dashboard"""

    if request.method == "POST":
        action = request.form.get("action")
        owner_phone = request.form.get("owner_phone")

        if not owner_phone:
            return "❌ Owner phone required", 400

        clean_owner = re.sub(r'\D', '', owner_phone)
        biz_id, business = find_business_by_owner(clean_owner)

        if not business:
            return "❌ Business not found", 404

        if action == "add_line":
            new_phone = re.sub(r'\D', '', request.form.get("new_line_phone", "").strip())
            new_staff = request.form.get("new_line_staff", "").strip()
            new_bank = request.form.get("new_line_bank", "").strip().upper()
            new_account = re.sub(r'\D', '', request.form.get("new_line_account", "").strip())
            new_name = request.form.get("new_line_name", "").strip().upper()

            if not new_staff:
                new_staff = "Staff"

            if not new_phone or not new_account:
                return "❌ All fields required", 400

            if not re.match(r"^\d{13}$", new_phone):
                return "❌ Invalid phone number", 400

            if not re.match(r"^\d{10}$", new_account):
                return "❌ Invalid account number", 400

            for line in business.get('whatsapp_lines', []):
                if re.sub(r'\D', '', line.get('phone', '')) == new_phone:
                    return "❌ This WhatsApp line is already registered", 400

            new_line = {
                "phone": new_phone,
                "staff_name": new_staff,
                "approved_accounts": [f"{new_bank} - {new_name} - {new_account}"],
                "status": "active",
                "added_date": datetime.now().isoformat()
            }

            business['whatsapp_lines'].append(new_line)
            save_businesses(BUSINESSES)

            # Initialize metrics for new line
            DAILY_METRICS[new_phone] = {
                'date': datetime.now().date(),
                'total_messages': 0,
                'unique_customers': set(),
                'alerts_triggered': 0,
                'last_reset': datetime.now().date(),
                'payments_verified': 0,
                'unattended_chats': 0
            }
            save_metrics_history(DAILY_METRICS)

            return redirect(url_for('manage', owner=clean_owner, message='Line added successfully!'))

        elif action == "update_line":
            line_index = int(request.form.get("line_index", 0))
            update_staff = request.form.get("update_staff", "").strip()
            update_bank = request.form.get("update_bank", "").strip().upper()
            update_account = re.sub(r'\D', '', request.form.get("update_account", "").strip())
            update_name = request.form.get("update_name", "").strip().upper()

            if line_index < len(business['whatsapp_lines']):
                line = business['whatsapp_lines'][line_index]

                if update_staff:
                    line['staff_name'] = update_staff

                if update_bank and update_account and update_name:
                    if re.match(r"^\d{10}$", update_account):
                        line['approved_accounts'] = [f"{update_bank} - {update_name} - {update_account}"]

                save_businesses(BUSINESSES)
                return redirect(url_for('manage', owner=clean_owner, message='Line updated!'))

            return "❌ Line not found", 404

        elif action == "deactivate_line":
            line_index = int(request.form.get("line_index", 0))

            if line_index < len(business['whatsapp_lines']):
                business['whatsapp_lines'][line_index]['status'] = 'inactive'
                save_businesses(BUSINESSES)
                return redirect(url_for('manage', owner=clean_owner, message='Line deactivated'))

            return "❌ Line not found", 404

        elif action == "activate_line":
            line_index = int(request.form.get("line_index", 0))

            if line_index < len(business['whatsapp_lines']):
                business['whatsapp_lines'][line_index]['status'] = 'active'
                save_businesses(BUSINESSES)
                return redirect(url_for('manage', owner=clean_owner, message='Line activated'))

            return "❌ Line not found", 404

    # GET - Show management page
    owner_param = request.args.get('owner')
    message = request.args.get('message')

    if not owner_param:
        return render_template_string("""
        <!DOCTYPE html>
        <html>
        <head>
            <title>Manage Business - Vetta</title>
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <style>
                body {
                    font-family: -apple-system, sans-serif;
                    background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                    min-height: 100vh;
                    padding: 20px;
                }
                .container {
                    max-width: 500px;
                    margin: 80px auto;
                    background: white;
                    border-radius: 20px;
                    padding: 40px;
                }
                h2 { color: #128C7E; margin-bottom: 30px; text-align: center; }
                input {
                    width: 100%;
                    padding: 15px;
                    border: 2px solid #ddd;
                    border-radius: 8px;
                    font-size: 16px;
                    margin-bottom: 20px;
                }
                input:focus { border-color: #25D366; outline: none; }
                button {
                    width: 100%;
                    padding: 16px;
                    background: #25D366;
                    color: white;
                    border: none;
                    border-radius: 12px;
                    font-size: 18px;
                    font-weight: 600;
                    cursor: pointer;
                }
                button:hover { background: #128C7E; }
                .help-text {
                    text-align: center;
                    color: #666;
                    font-size: 14px;
                    margin-top: 20px;
                }
            </style>
        </head>
        <body>
            <div class="container">
                <h2>⚙️ Manage Your Business</h2>
                <form method="GET">
                    <input name="owner" type="tel" placeholder="Enter your WhatsApp number (e.g., 2349029054996)" required>
                    <button type="submit">Continue</button>
                </form>
                <p class="help-text">Enter the owner phone number you registered with</p>
                <a href="/" style="display: block; text-align: center; margin-top: 20px; color: #666; text-decoration: none;">← Back</a>
            </div>
        </body>
        </html>
        """)

    clean_owner = re.sub(r'\D', '', owner_param)
    biz_id, business = find_business_by_owner(clean_owner)

    if not business:
        return """
        <html>
        <body style="font-family: sans-serif; text-align: center; padding: 50px;">
            <h2>❌ Business Not Found</h2>
            <p>No business registered with this phone number.</p>
            <a href="/register" style="display: inline-block; background: #25D366; color: white; padding: 12px 30px; border-radius: 8px; text-decoration: none; margin-top: 20px;">Register Now</a>
        </body>
        </html>
        """

    is_active, sub_status = check_subscription(business)
    lines = business.get('whatsapp_lines', [])

    # Build management dashboard HTML (continuing in next part due to length)
    return render_template_string("""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Manage - {{ business_name }}</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {
                font-family: -apple-system, sans-serif;
                background: #f5f5f5;
                padding: 20px;
            }
            .container { max-width: 900px; margin: 0 auto; }
            .header {
                background: linear-gradient(135deg, #128C7E 0%, #075E54 100%);
                color: white;
                padding: 30px;
                border-radius: 15px;
                margin-bottom: 30px;
            }
            .header h1 { margin: 0 0 10px 0; font-size: 32px; }
            .header p { margin: 5px 0; opacity: 0.9; }
            {% if message %}
            .alert {
                background: #d4edda;
                color: #155724;
                padding: 15px;
                border-radius: 8px;
                margin-bottom: 20px;
                border-left: 4px solid #28a745;
            }
            {% endif %}
            .card {
                background: white;
                padding: 25px;
                border-radius: 12px;
                margin-bottom: 20px;
                box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            }
            .card h2 {
                color: #128C7E;
                margin: 0 0 20px 0;
                font-size: 24px;
            }
            .line-item {
                background: #f8f9fa;
                padding: 20px;
                border-radius: 10px;
                margin-bottom: 15px;
                border-left: 4px solid #25D366;
            }
            .line-item.inactive {
                border-left-color: #ccc;
                opacity: 0.6;
            }
            .line-header {
                display: flex;
                justify-content: space-between;
                align-items: center;
                margin-bottom: 10px;
            }
            .line-title {
                font-weight: 600;
                font-size: 18px;
                color: #333;
            }
            .status-badge {
                padding: 5px 15px;
                border-radius: 20px;
                font-size: 12px;
                font-weight: 600;
            }
            .status-active {
                background: #d4edda;
                color: #155724;
            }
            .status-inactive {
                background: #f8d7da;
                color: #721c24;
            }
            .line-detail {
                color: #666;
                font-size: 14px;
                margin: 5px 0;
            }
            .account-box {
                background: #e8f5e9;
                padding: 12px;
                border-radius: 6px;
                margin-top: 10px;
                font-family: monospace;
                font-size: 13px;
            }
            .btn {
                display: inline-block;
                padding: 10px 20px;
                border-radius: 8px;
                text-decoration: none;
                font-weight: 600;
                font-size: 14px;
                cursor: pointer;
                border: none;
                margin: 5px;
            }
            .btn-primary { background: #25D366; color: white; }
            .btn-secondary { background: #6c757d; color: white; }
            .btn-danger { background: #dc3545; color: white; }
            .btn:hover { opacity: 0.9; }
            input, select {
                width: 100%;
                padding: 12px;
                margin: 8px 0;
                border: 2px solid #ddd;
                border-radius: 8px;
                font-size: 14px;
            }
            input:focus { border-color: #25D366; outline: none; }
            label {
                display: block;
                margin-top: 15px;
                font-weight: 600;
                color: #333;
                font-size: 14px;
            }
            .subscription-box {
                background: {% if is_active %}#d4edda{% else %}#f8d7da{% endif %};
                padding: 20px;
                border-radius: 10px;
                margin-bottom: 20px;
            }
            .subscription-box h3 {
                color: {% if is_active %}#155724{% else %}#721c24{% endif %};
                margin: 0 0 10px 0;
            }
            .subscription-box p {
                color: {% if is_active %}#155724{% else %}#721c24{% endif %};
                margin: 5px 0;
            }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>🛡️ {{ business_name }}</h1>
                <p>📞 {{ owner_phone }}</p>
                {% if owner_email %}<p>📧 {{ owner_email }}</p>{% endif %}
            </div>

            {% if message %}
            <div class="alert">✅ {{ message }}</div>
            {% endif %}

            <div class="subscription-box">
                <h3>💳 Subscription Status</h3>
                <p><strong>{{ sub_status }}</strong></p>
                {% if not is_active %}
                <a href="/subscribe?owner={{ owner_phone }}" class="btn btn-primary" style="margin-top: 10px;">Renew Now - ₦5,000/month</a>
                {% endif %}
            </div>

            <div class="card">
                <h2>📱 Your WhatsApp Lines ({{ lines|length }})</h2>

                {% for line in lines %}
                <div class="line-item {% if line.status != 'active' %}inactive{% endif %}">
                    <div class="line-header">
                        <div class="line-title">{{ line.staff_name }}</div>
                        <span class="status-badge status-{{ line.status }}">{{ line.status|upper }}</span>
                    </div>
                    <div class="line-detail">📞 {{ line.phone }}</div>
                    {% if line.approved_accounts %}
                    <div class="account-box">
                        🔒 {{ line.approved_accounts[0] }}
                    </div>
                    {% endif %}

                    <div style="margin-top: 15px;">
                        {% if line.status == 'active' %}
                        <button onclick="document.getElementById('update{{ loop.index0 }}').style.display='block'" class="btn btn-primary">✏️ Update</button>
                        <form method="POST" style="display: inline;">
                            <input type="hidden" name="owner_phone" value="{{ owner_phone }}">
                            <input type="hidden" name="action" value="deactivate_line">
                            <input type="hidden" name="line_index" value="{{ loop.index0 }}">
                            <button type="submit" class="btn btn-secondary" onclick="return confirm('Deactivate this line?')">⸺ Deactivate</button>
                        </form>
                        {% else %}
                        <form method="POST" style="display: inline;">
                            <input type="hidden" name="owner_phone" value="{{ owner_phone }}">
                            <input type="hidden" name="action" value="activate_line">
                            <input type="hidden" name="line_index" value="{{ loop.index0 }}">
                            <button type="submit" class="btn btn-primary">▶️ Activate</button>
                        </form>
                        {% endif %}
                    </div>

                    <div id="update{{ loop.index0 }}" style="display: none; margin-top: 20px; padding-top: 20px; border-top: 2px dashed #ddd;">
                        <h4 style="color: #128C7E;">Update Line Details</h4>
                        <form method="POST">
                            <input type="hidden" name="owner_phone" value="{{ owner_phone }}">
                            <input type="hidden" name="action" value="update_line">
                            <input type="hidden" name="line_index" value="{{ loop.index0 }}">

                            <label>Staff Name</label>
                            <input name="update_staff" value="{{ line.staff_name }}">

                            <label>Bank Name</label>
                            <input name="update_bank" placeholder="E.g., UBA">

                            <label>Account Number</label>
                            <input name="update_account" type="tel" maxlength="10" placeholder="10 digits">

                            <label>Account Name</label>
                            <input name="update_name" placeholder="E.g., ABC STORE">

                            <button type="submit" class="btn btn-primary">💾 Save Changes</button>
                            <button type="button" onclick="document.getElementById('update{{ loop.index0 }}').style.display='none'" class="btn btn-secondary">Cancel</button>
                        </form>
                    </div>
                </div>
                {% endfor %}

                <button onclick="document.getElementById('addLine').style.display='block'" class="btn btn-primary" style="width: 100%; margin-top: 20px;">➕ Add New WhatsApp Line</button>

                <div id="addLine" style="display: none; margin-top: 30px; padding-top: 30px; border-top: 2px solid #ddd;">
                    <h3 style="color: #128C7E;">Add New Line</h3>
                    <form method="POST">
                        <input type="hidden" name="owner_phone" value="{{ owner_phone }}">
                        <input type="hidden" name="action" value="add_line">

                        <label>WhatsApp Number</label>
                        <input name="new_line_phone" type="tel" placeholder="E.g., 2348028950282" required>

                        <label>Staff Name (Optional)</label>
                        <input name="new_line_staff" placeholder="E.g., Jane - Customer Care (leave empty if you operate it yourself)">

                        <label>Bank Name</label>
                        <input name="new_line_bank" placeholder="E.g., GTBank" required>

                        <label>Account Number</label>
                        <input name="new_line_account" type="tel" maxlength="10" placeholder="10 digits" required>

                        <label>Account Name</label>
                        <input name="new_line_name" placeholder="E.g., ABC STORE" required>

                        <button type="submit" class="btn btn-primary">✅ Add Line</button>
                        <button type="button" onclick="document.getElementById('addLine').style.display='none'" class="btn btn-secondary">Cancel</button>
                    </form>
                </div>
            </div>

            <a href="/" style="display: block; text-align: center; margin: 30px 0; color: #666; text-decoration: none;">← Back to Home</a>
        </div>
    </body>
    </html>
    """, 
    business_name=business.get('business_name'),
    owner_phone=business.get('owner_phone'),
    owner_email=business.get('owner_email'),
    lines=lines,
    is_active=is_active,
    sub_status=sub_status,
    message=message)

@app.route("/subscribe")
def subscribe():
    """Subscription payment page"""
    owner_phone = request.args.get('owner')

    if not owner_phone:
        return redirect(url_for('manage'))

    clean_owner = re.sub(r'\D', '', owner_phone)
    biz_id, business = find_business_by_owner(clean_owner)

    if not business:
        return redirect(url_for('manage'))

    owner_email = business.get('owner_email') or f"{clean_owner}@placeholder.com"

    payment_url = initialize_paystack_payment(owner_email, 5000, biz_id)

    if payment_url:
        return redirect(payment_url)
    else:
        return """
        <html>
        <body style="font-family: sans-serif; text-align: center; padding: 50px;">
            <h2>💳 Subscribe to Vetta</h2>
            <p>Monthly Plan: ₦5,000</p>
            <p>Annual Plan: ₦50,000 (Save ₦10,000)</p>
            <p style="color: #666; margin-top: 30px;">Contact: vetta.reports@gmail.com or +234 705 336 7539</p>
        </body>
        </html>
        """

@app.route("/payment/verify")
def verify_payment():
    """Verify Paystack payment"""
    reference = request.args.get('reference')

    if not reference or not PAYSTACK_SECRET_KEY:
        return "Payment verification failed", 400

    try:
        url = f"https://api.paystack.co/transaction/verify/{reference}"
        headers = {"Authorization": f"Bearer {PAYSTACK_SECRET_KEY}"}

        response = requests.get(url, headers=headers)

        if response.status_code == 200:
            result = response.json()
            if result.get('status') and result['data']['status'] == 'success':
                metadata = result['data']['metadata']
                biz_id = metadata.get('business_id')
                plan = metadata.get('plan', 'monthly')

                if biz_id in BUSINESSES:
                    business = BUSINESSES[biz_id]
                    expiry_date = datetime.now() + timedelta(days=365 if plan == 'annual' else 30)

                    business['subscription'] = {
                        'plan': plan,
                        'status': 'active',
                        'started_at': datetime.now().isoformat(),
                        'expiry_date': expiry_date.date().isoformat(),
                        'last_payment': datetime.now().isoformat(),
                        'payment_reference': reference
                    }

                    save_businesses(BUSINESSES)

                    return """
                    <html>
                    <body style="font-family: sans-serif; text-align: center; padding: 50px;">
                        <h2 style="color: #25D366;">✅ Payment Successful!</h2>
                        <p>Your subscription is now active.</p>
                        <a href="/manage?owner={}" style="display: inline-block; background: #25D366; color: white; padding: 12px 30px; border-radius: 8px; text-decoration: none; margin-top: 20px;">Go to Dashboard</a>
                    </body>
                    </html>
                    """.format(business.get('owner_phone'))

        return "Payment verification failed", 400

    except Exception as e:
        logging.error(f"Payment verification error: {e}")
        return "Payment verification error", 500

@app.route("/test-template")
def test_template():
    """Test template sending"""
    phone = request.args.get('phone')
    template_type = request.args.get('template', 'welcome')

    if not phone:
        return """
        <h2>Template Test</h2>
        <form>
            <label>Phone Number (e.g., 2349029054996):</label><br>
            <input name="phone" placeholder="2349029054996" required><br><br>

            <label>Template:</label><br>
            <select name="template">
                <option value="welcome">Welcome Message</option>
                <option value="fraud">Fraud Alert</option>
                <option value="daily">Daily Report</option>
            </select><br><br>

            <button type="submit">Send Test</button>
        </form>
        """

    clean_phone = re.sub(r'\D', '', phone)

    result = {"success": False, "message": ""}

    try:
        if template_type == "welcome":
            template_sid = TEMPLATE_WELCOME
            # vetta_welcome_alert_v2 (4 variables)
            variables = {
                '1': 'Test Business Store',      # {{1}} = Business name
                '2': 'Test Business Store',      # {{2}} = Business name again
                '3': '+2348028950282',           # {{3}} = Monitored line number
                '4': datetime.now().strftime('%B %d, %Y')  # {{4}} = Date
            }

        elif template_type == "fraud":
            template_sid = TEMPLATE_FRAUD_ALERT
            # vetta_fraud_alert_v2 (6 variables)
            variables = {
                '1': 'Test Business',                              # {{1}} = Business name
                '2': 'Test Staff',                                 # {{2}} = Staff name
                '3': '+2348028950282',                             # {{3}} = WhatsApp line
                '4': '1234567890',                                 # {{4}} = Unauthorized account
                '5': '+2349012345678',                             # {{5}} = Customer phone
                '6': datetime.now().strftime('%B %d, %Y at %I:%M %p')  # {{6}} = Timestamp
            }

        elif template_type == "daily":
            template_sid = TEMPLATE_DAILY_REPORT
            # vetta_daily_report (7 variables)
            variables = {
                '1': 'Test Business',                    # {{1}} = Business name
                '2': datetime.now().strftime('%B %d, %Y'),  # {{2}} = Date/Period
                '3': '25',                                # {{3}} = Messages processed
                '4': '8',                                 # {{4}} = Customers served
                '5': '0',                                 # {{5}} = Security alerts
                '6': '23',                                # {{6}} = Payments verified
                '7': '✅ All clear - no suspicious activity'  # {{7}} = Status message
            }
        else:
            return "Invalid template type", 400

        if not template_sid or template_sid.startswith('HXxxxxxxxx'):
            return f"""
            <h2>❌ Template Not Configured</h2>
            <p>Template SID for '{template_type}' is not set in environment variables.</p>
            <p>Current value: {template_sid}</p>
            <p><strong>Action:</strong> Add the correct SID to Replit Secrets</p>
            <a href="/test-template">← Back</a>
            """

        print(f"\n{'='*60}")
        print(f"🧪 TESTING TEMPLATE: {template_type}")
        print(f"📱 Phone: {clean_phone}")
        print(f"📋 Template SID: {template_sid}")
        print(f"📢 Variables: {variables}")
        print(f"{'='*60}\n")

        success = send_template_message(clean_phone, template_sid, variables)

        if success:
            result = {
                "success": True,
                "message": f"✅ Template sent successfully to +{clean_phone}",
                "template": template_type,
                "sid": template_sid[:20] + "...",
                "variables": variables
            }
        else:
            result = {
                "success": False,
                "message": "❌ Failed to send template. Check console logs.",
                "template": template_type,
                "sid": template_sid[:20] + "..."
            }

    except Exception as e:
        result = {
            "success": False,
            "message": f"❌ Error: {str(e)}",
            "template": template_type
        }
        logging.exception("Template test error")

    return f"""
    <html>
    <head>
        <style>
            body {{ font-family: monospace; padding: 40px; background: #f5f5f5; }}
            .result {{ 
                background: {'#d4edda' if result['success'] else '#f8d7da'}; 
                padding: 20px; 
                border-radius: 8px; 
                max-width: 600px;
                border-left: 4px solid {'#28a745' if result['success'] else '#dc3545'};
            }}
            h2 {{ color: {'#155724' if result['success'] else '#721c24'}; }}
            pre {{ background: white; padding: 15px; border-radius: 5px; overflow-x: auto; }}
            .back {{ display: inline-block; margin-top: 20px; padding: 10px 20px; 
                     background: #007bff; color: white; text-decoration: none; 
                     border-radius: 5px; }}
        </style>
    </head>
    <body>
        <div class="result">
            <h2>{'✅ Success!' if result['success'] else '❌ Failed'}</h2>
            <p><strong>Message:</strong> {result['message']}</p>
            <p><strong>Template:</strong> {result.get('template', 'N/A')}</p>
            <p><strong>SID:</strong> {result.get('sid', 'N/A')}</p>

            {f"<p><strong>Variables:</strong></p><pre>{json.dumps(result.get('variables', {}), indent=2)}</pre>" if 'variables' in result else ''}

            <a href="/test-template" class="back">← Test Again</a>
        </div>

        <div style="margin-top: 30px; padding: 20px; background: white; border-radius: 8px; max-width: 600px;">
            <h3>📋 Troubleshooting Checklist:</h3>
            <ul>
                <li>✓ Template is <strong>Approved</strong> in Twilio Console?</li>
                <li>✓ Template SID is correct in environment variables?</li>
                <li>✓ WhatsApp number is production (not sandbox)?</li>
                <li>✓ WhatsApp number status is <strong>ONLINE</strong>?</li>
                <li>✓ Recipient phone number is correct format (234...)?</li>
            </ul>
        </div>
    </body>
    </html>
    """

@app.route("/health")
def health():
    """Health check endpoint"""
    total_lines = sum(len(b.get('whatsapp_lines', [])) for b in BUSINESSES.values())

    return jsonify({
        "status": "healthy",
        "version": "6.1-fully-automated",
        "businesses": len(BUSINESSES),
        "total_lines": total_lines,
        "timestamp": datetime.now().isoformat(),
        "twilio_configured": bool(TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN),
        "twilio_number": TWILIO_WHATSAPP_NUMBER,
        "templates_configured": bool(TEMPLATE_WELCOME and TEMPLATE_FRAUD_ALERT and TEMPLATE_DAILY_REPORT),
        "paystack_configured": bool(PAYSTACK_SECRET_KEY),
        "scheduler_running": scheduler.running
    })

@app.route("/cron/send-reports")
def cron_send_reports():
    """
    External cron endpoint for automated report sending
    Usage: /cron/send-reports?api_key=YOUR_KEY&type=daily
    Types: daily, weekly, monthly, all
    """
    api_key = request.args.get('api_key')
    report_type = request.args.get('type', 'daily')

    if api_key != ADMIN_API_KEY:
        return jsonify({"error": "Invalid API key"}), 403

    results = {
        "timestamp": datetime.now().isoformat(),
        "type": report_type,
        "sent": 0
    }

    try:
        if report_type == 'daily':
            results['sent'] = send_all_daily_reports()
        elif report_type == 'weekly':
            results['sent'] = send_all_weekly_reports()
        elif report_type == 'monthly':
            results['sent'] = send_all_monthly_reports()
        elif report_type == 'all':
            results['daily'] = send_all_daily_reports()
            results['weekly'] = send_all_weekly_reports()
            results['monthly'] = send_all_monthly_reports()
            results['sent'] = results['daily'] + results['weekly'] + results['monthly']
        else:
            return jsonify({"error": "Invalid type. Use: daily, weekly, monthly, or all"}), 400

        return jsonify(results), 200

    except Exception as e:
        logging.exception("Cron endpoint error")
        return jsonify({"error": str(e)}), 500

# -----------------------------------------------------------
# 🔄 KEEP-ALIVE & SCHEDULER INITIALIZATION
# -----------------------------------------------------------

def keep_alive():
    """Ping the app every 5 minutes to keep it awake"""
    while True:
        try:
            time.sleep(300)  # Wait 5 minutes
            requests.get("http://localhost:5000/health", timeout=5)
            print("🔄 Keep-alive ping")
        except Exception as e:
            print(f"Keep-alive error: {e}")

# Initialize APScheduler for automated reports
scheduler = BackgroundScheduler()

# Daily reports at 8:00 PM every day
scheduler.add_job(
    func=send_all_daily_reports,
    trigger=CronTrigger(hour=20, minute=0),
    id='daily_reports',
    name='Send Daily Reports',
    replace_existing=True
)

# Weekly reports every Monday at 9:00 AM
scheduler.add_job(
    func=send_all_weekly_reports,
    trigger=CronTrigger(day_of_week='mon', hour=9, minute=0),
    id='weekly_reports',
    name='Send Weekly Reports',
    replace_existing=True
)

# Monthly reports on the 1st of each month at 9:00 AM
scheduler.add_job(
    func=send_all_monthly_reports,
    trigger=CronTrigger(day=1, hour=9, minute=0),
    id='monthly_reports',
    name='Send Monthly Reports',
    replace_existing=True
)

# Reset daily metrics at midnight
scheduler.add_job(
    func=reset_daily_metrics,
    trigger=CronTrigger(hour=0, minute=0),
    id='reset_metrics',
    name='Reset Daily Metrics',
    replace_existing=True
)

# Auto-save metrics every 30 minutes
scheduler.add_job(
    func=lambda: save_metrics_history(DAILY_METRICS),
    trigger=CronTrigger(minute='*/30'),
    id='save_metrics',
    name='Save Metrics',
    replace_existing=True
)

# Start scheduler
scheduler.start()
print("✅ APScheduler started - Automated reports enabled")

# Start keep-alive background thread
Thread(target=keep_alive, daemon=True).start()
print("✅ Keep-alive thread started")

# -----------------------------------------------------------
# 🚀 STARTUP
# -----------------------------------------------------------

if __name__ == "__main__":
    print("=" * 70)
    print("🚀 VETTA V6.1 - FULLY AUTOMATED WHATSAPP MONITORING")
    print("   Multi-Line | Templates | Auto Reports | Scheduler")
    print("=" * 70)
    print(f"📊 Businesses: {len(BUSINESSES)}")
    total_lines = sum(len(b.get('whatsapp_lines', [])) for b in BUSINESSES.values())
    print(f"📱 Active Lines: {total_lines}")
    print(f"✅ Twilio: {'Configured' if TWILIO_ACCOUNT_SID else 'NOT SET'}")
    print(f"✅ Twilio Number: {TWILIO_WHATSAPP_NUMBER}")
    print(f"✅ Templates: {'Configured' if TEMPLATE_WELCOME else 'NOT SET'}")
    print(f"✅ Paystack: {'Configured' if PAYSTACK_SECRET_KEY else 'NOT SET'}")
    print("=" * 70)
    print("🤖 AUTOMATED FEATURES:")
    print("   ✅ Fraud detection (real-time)")
    print("   ✅ Daily reports (8:00 PM)")
    print("   ✅ Weekly reports (Monday 9:00 AM)")
    print("   ✅ Monthly reports (1st 9:00 AM)")
    print("   ✅ Metrics reset (midnight)")
    print("   ✅ Auto-save metrics (every 30 min)")
    print("   ✅ APScheduler (background)")
    print("   ✅ Keep-alive (5 min ping)")
    print("=" * 70)
    print("🌐 Endpoints:")
    print("   • Webhook: /webhook")
    print("   • Register: /register")
    print("   • Manage: /manage")
    print("   • Health: /health")
    print("   • Test: /test-template")
    print("   • Cron: /cron/send-reports?api_key=XXX&type=daily")
    print("=" * 70)

    app.run(host="0.0.0.0", port=5000, debug=False)