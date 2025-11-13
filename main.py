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
import io
import csv

# -----------------------------------------------------------
# 🔧 CONFIGURATION - VETTA V4.0 (COMPLETE SYSTEM)
# -----------------------------------------------------------
app = Flask(__name__)

# Load configuration from Environment Variables (Replit Secrets)
ADMIN_PHONE = os.getenv("ADMIN_PHONE") 
DIALOG_360_API_KEY = os.getenv("DIALOG_360_API_KEY")

VETTA_SANDBOX_PHONE = "4930609859535" 
DIALOG_360_BASE_URL = os.getenv("DIALOG_360_BASE_URL", "https://waba-sandbox.360dialog.io")

# Email Configuration
EMAIL_SERVICE = os.getenv("EMAIL_SERVICE", "gmail")
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")
SENDGRID_API_KEY = os.getenv("SENDGRID_API_KEY")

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
    'unattended_chats': 0,
    'payments_received': [],
    'total_revenue': 0
})

# -----------------------------------------------------------
# 📱 360DIALOG WHATSAPP FUNCTIONS 
# -----------------------------------------------------------

def send_360dialog_message(phone, text):
    """Send WhatsApp message via 360dialog API"""
    if not DIALOG_360_API_KEY:
        print("❌ Missing DIALOG_360_API_KEY")
        return False

    try:
        url = f"{DIALOG_360_BASE_URL}/v1/messages"
        headers = {
            "D360-API-KEY": DIALOG_360_API_KEY, 
            "Content-Type": "application/json"
        }
        clean_phone = re.sub(r'\D', '', phone)
        payload = {
            "recipient_type": "individual",
            "to": clean_phone,
            "type": "text",
            "text": {"body": text},
            "messaging_product": "whatsapp"
        }

        response = requests.post(url, headers=headers, json=payload, timeout=10)

        if response.status_code in [200, 201]:
            print(f"✅ Message sent to {phone}")
            return True
        else:
            print(f"❌ 360dialog error: {response.status_code}")
            logging.error(f"360dialog send failed: {response.text}")
            return False

    except Exception as e:
        print(f"❌ send_360dialog_message error: {e}")
        logging.exception("360dialog send exception")
        return False

send_whatsapp_message = send_360dialog_message

def send_admin_notification(title, message):
    """Send notification to Vetta admin"""
    if ADMIN_PHONE:
        clean_admin_phone = re.sub(r'\D', '', ADMIN_PHONE)
        full_message = f"📢 *{title}*\n\n{message}\n\nTime: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        send_whatsapp_message(clean_admin_phone, full_message)
    print(f"[ADMIN] {title}: {message}")

# -----------------------------------------------------------
# 📧 EMAIL FUNCTIONS
# -----------------------------------------------------------

def send_email_via_gmail(to_email, subject, body, attachment_data=None, attachment_name='report.csv'):
    """Send email using Gmail SMTP"""
    if not SENDER_EMAIL or not SENDER_PASSWORD:
        print("❌ Missing email credentials")
        return False

    try:
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = to_email
        msg['Subject'] = subject
        msg.attach(MIMEText(body, 'html'))

        if attachment_data:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment_data.encode('utf-8'))
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename={attachment_name}')
            msg.attach(part)

        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.send_message(msg)
        server.quit()

        print(f"✅ Email sent to {to_email}")
        return True

    except Exception as e:
        print(f"❌ Email send failed: {e}")
        logging.exception("Email send error")
        return False

def send_email_via_sendgrid(to_email, subject, body, attachment_data=None, attachment_name='report.csv'):
    """Send email using SendGrid API"""
    if not SENDGRID_API_KEY:
        print("❌ Missing SendGrid API key")
        return False

    try:
        import base64

        url = "https://api.sendgrid.com/v3/mail/send"
        headers = {
            "Authorization": f"Bearer {SENDGRID_API_KEY}",
            "Content-Type": "application/json"
        }

        payload = {
            "personalizations": [{"to": [{"email": to_email}]}],
            "from": {"email": SENDER_EMAIL, "name": "Vetta Reports"},
            "subject": subject,
            "content": [{"type": "text/html", "value": body}]
        }

        if attachment_data:
            encoded = base64.b64encode(attachment_data.encode('utf-8')).decode()
            payload["attachments"] = [{
                "content": encoded,
                "filename": attachment_name,
                "type": "text/csv",
                "disposition": "attachment"
            }]

        response = requests.post(url, headers=headers, json=payload, timeout=10)

        if response.status_code == 202:
            print(f"✅ Email sent via SendGrid to {to_email}")
            return True
        else:
            print(f"❌ SendGrid error: {response.status_code}")
            return False

    except Exception as e:
        print(f"❌ SendGrid send failed: {e}")
        logging.exception("SendGrid error")
        return False

# -----------------------------------------------------------
# 📊 EXCEL REPORT GENERATION
# -----------------------------------------------------------

def generate_excel_report(business, business_phone, report_type='daily'):
    """Generate CSV report with accounting details"""

    metrics = DAILY_METRICS[business_phone]
    business_name = business.get('business_name', 'Unknown')

    output = io.StringIO()
    writer = csv.writer(output)

    # Header
    writer.writerow(['VETTA BUSINESS REPORT'])
    writer.writerow(['Business Name:', business_name])
    writer.writerow(['Staff/Line:', business.get('staff_name', 'N/A')])
    writer.writerow(['Report Date:', datetime.now().strftime('%B %d, %Y')])
    writer.writerow(['Report Type:', report_type.upper()])
    writer.writerow([])

    # Summary
    writer.writerow(['SUMMARY'])
    writer.writerow(['Total Messages:', metrics['total_messages']])
    writer.writerow(['Unique Customers:', len(metrics['unique_customers'])])
    writer.writerow(['Total Payments:', len(metrics['payments_received'])])
    writer.writerow(['Total Revenue:', f"₦{metrics['total_revenue']:,}"])
    writer.writerow(['Fraud Alerts:', metrics['alerts_triggered']])
    writer.writerow(['Safe Payments:', metrics['payments_verified']])
    writer.writerow([])

    # Payments
    writer.writerow(['PAYMENT DETAILS'])
    writer.writerow(['#', 'Time', 'Customer', 'Amount (₦)', 'Status', 'Message Preview'])

    for i, payment in enumerate(metrics['payments_received'], 1):
        status = 'Confirmed' if payment.get('confirmed', False) else 'Pending'
        amount = f"{payment['amount']:,}" if payment['amount'] > 0 else 'Not detected'
        time_str = datetime.fromisoformat(payment['timestamp']).strftime('%I:%M %p')
        msg_preview = payment['message'][:50] + '...' if len(payment['message']) > 50 else payment['message']

        writer.writerow([i, time_str, payment['customer_phone'], amount, status, msg_preview])

    writer.writerow([])

    # Customers
    writer.writerow(['CUSTOMER INTERACTIONS'])
    writer.writerow(['Unique Customers:', len(metrics['unique_customers'])])
    for customer in list(metrics['unique_customers'])[:50]:
        writer.writerow(['', customer])

    writer.writerow([])
    writer.writerow(['Report generated by VETTA Monitoring System V4.0'])
    writer.writerow(['www.vetta.ng'])

    csv_content = output.getvalue()
    output.close()
    return csv_content

def send_report_email(business, business_phone, report_type='daily'):
    """Send report email to business owner"""

    owner_email = business.get('owner_email')
    if not owner_email:
        return False

    business_name = business.get('business_name', 'Your Business')
    metrics = DAILY_METRICS[business_phone]

    csv_data = generate_excel_report(business, business_phone, report_type)

    subject = f"Vetta {report_type.title()} Report - {business_name} - {datetime.now().strftime('%B %d, %Y')}"

    body = f"""
    <html>
    <head>
        <style>
            body {{ font-family: Arial, sans-serif; line-height: 1.6; color: #333; }}
            .header {{ background: linear-gradient(135deg, #128C7E 0%, #075E54 100%); color: white; padding: 30px; text-align: center; }}
            .content {{ padding: 20px; }}
            .summary {{ background: #f8f9fa; padding: 20px; border-radius: 8px; margin: 20px 0; }}
            .stat {{ display: inline-block; margin: 10px 20px; }}
            .stat-value {{ font-size: 32px; font-weight: bold; color: #128C7E; }}
            .stat-label {{ font-size: 14px; color: #666; }}
            .footer {{ background: #f8f9fa; padding: 20px; text-align: center; margin-top: 30px; }}
        </style>
    </head>
    <body>
        <div class="header">
            <h1>🛡️ VETTA {report_type.upper()} REPORT</h1>
            <p>{business_name}</p>
            <p>{datetime.now().strftime('%B %d, %Y')}</p>
        </div>

        <div class="content">
            <h2>Quick Summary</h2>
            <div class="summary">
                <div class="stat">
                    <div class="stat-value">{len(metrics['payments_received'])}</div>
                    <div class="stat-label">Payments</div>
                </div>
                <div class="stat">
                    <div class="stat-value">₦{metrics['total_revenue']:,}</div>
                    <div class="stat-label">Revenue</div>
                </div>
                <div class="stat">
                    <div class="stat-value">{metrics['alerts_triggered']}</div>
                    <div class="stat-label">Fraud Alerts</div>
                </div>
                <div class="stat">
                    <div class="stat-value">{len(metrics['unique_customers'])}</div>
                    <div class="stat-label">Customers</div>
                </div>
            </div>

            <h3>📎 Detailed Report Attached</h3>
            <p>Your complete {report_type} report is attached as an Excel file (CSV format).</p>
            <p>Open in Excel or Google Sheets for full details.</p>
        </div>

        <div class="footer">
            <p>Powered by <strong>Vetta Monitoring System V4.0</strong></p>
            <p style="color: #999;">360dialog Integration</p>
        </div>
    </body>
    </html>
    """

    filename = f"Vetta_{report_type}_{business_name.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.csv"

    if SENDGRID_API_KEY:
        return send_email_via_sendgrid(owner_email, subject, body, csv_data, filename)
    else:
        return send_email_via_gmail(owner_email, subject, body, csv_data, filename)

# -----------------------------------------------------------
# 🔍 FRAUD DETECTION
# -----------------------------------------------------------

def detect_fraud(message, business, customer_phone):
    """Detect unauthorized account numbers"""
    try:
        business_name = business.get('business_name', 'Unknown')
        approved_patterns = business.get('approved_accounts', [])
        staff_name = business.get('staff_name', 'Unassigned Staff')
        owner_phone = business.get('owner_phone')
        business_phone = business.get('business_whatsapp')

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
Staff/Line: {staff_name}
Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

⚠️ *UNAUTHORIZED ACCOUNT DETECTED!*
Unauthorized: {unauthorized_list}

From: {customer_phone}
Message: "{message_excerpt}"

✅ Your Approved Accounts:
{chr(10).join(approved_patterns)}

🔍 Contact your staff immediately!

---
Vetta Alert System V4.0"""
            send_whatsapp_message(owner_phone, alert_text)

        send_admin_notification(
            "🚨 Fraud Detected",
            f"Business: {business_name}\nStaff: {staff_name}\nUnauthorized: {unauthorized_list}"
        )

        log_to_google_sheet({
            "event_type": "fraud_alert",
            "business_name": business_name,
            "business_phone": business_phone,
            "details": {
                "staff_name": staff_name,
                "unauthorized_accounts": unauthorized_accounts,
                "customer_phone": customer_phone
            }
        })

        if business_phone:
            DAILY_METRICS[business_phone]['alerts_triggered'] += 1

        return True

    except Exception as e:
        logging.exception("Error in detect_fraud")
        return False

# -----------------------------------------------------------
# 💰 PAYMENT TRACKING
# -----------------------------------------------------------

def extract_payment_amount(message):
    """Extract payment amount from message"""
    patterns = [
        r'₦\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)',
        r'NGN\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)',
        r'paid\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)',
        r'transferred\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)'
    ]

    for pattern in patterns:
        match = re.search(pattern, message, re.IGNORECASE)
        if match:
            amount_str = match.group(1).replace(',', '')
            return float(amount_str)

    return 0

def track_payment(message, customer_phone, business_phone):
    """Track payment received"""
    amount = extract_payment_amount(message)

    payment_keywords = ['paid', 'transferred', 'sent', 'payment', '₦', 'NGN']
    is_payment = any(keyword.lower() in message.lower() for keyword in payment_keywords)

    if is_payment or amount > 0:
        payment_record = {
            'timestamp': datetime.now().isoformat(),
            'customer_phone': customer_phone,
            'amount': amount,
            'message': message,
            'confirmed': False
        }

        DAILY_METRICS[business_phone]['payments_received'].append(payment_record)
        if amount > 0:
            DAILY_METRICS[business_phone]['total_revenue'] += amount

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
    today = datetime.now().date()

    if business_phone not in DAILY_METRICS or DAILY_METRICS[business_phone]['last_reset'] != today:
        archive_daily_metrics(business_phone)

        DAILY_METRICS[business_phone] = {
            'date': today,
            'total_messages': 0,
            'unique_customers': set(),
            'alerts_triggered': 0,
            'last_reset': today,
            'payments_verified': 0,
            'unattended_chats': 0,
            'payments_received': [],
            'total_revenue': 0
        }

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

        response = requests.post(SHEET_WEBHOOK_URL, json=formatted_data, timeout=3)
        if response.status_code == 200:
            print("📊 Logged to Google Sheets")

    except Exception as e:
        logging.error(f"Google Sheets error: {e}")

def generate_accounting_summary(business_phone):
    """Generate accounting summary message"""
    metrics = DAILY_METRICS[business_phone]

    summary = f"""💰 *ACCOUNTING SUMMARY*

Date: {datetime.now().strftime('%B %d, %Y')}

📊 *Today's Business:*
• Total Messages: {metrics['total_messages']}
• Unique Customers: {len(metrics['unique_customers'])}
• Payments Received: {len(metrics['payments_received'])}
• Total Revenue: ₦{metrics['total_revenue']:,}

🛡️ *Security:*
• Safe Payments: {metrics['payments_verified']}
• Fraud Alerts: {metrics['alerts_triggered']}

"""

    if metrics['payments_received']:
        summary += "\n💵 *Recent Payments:*\n"
        for payment in metrics['payments_received'][-5:]:
            time = datetime.fromisoformat(payment['timestamp']).strftime('%I:%M %p')
            amount = f"₦{payment['amount']:,}" if payment['amount'] > 0 else "Amount TBD"
            summary += f"• {time} - {amount}\n"

    summary += "\n---\nVetta Accounting System V4.0"
    return summary

def send_report_based_on_preference(business, business_phone, report_type='daily'):
    """Send report via preferred method"""

    prefs = business.get('report_preferences', {})
    delivery = prefs.get('delivery_method', 'whatsapp')
    owner_phone = business.get('owner_phone')
    owner_email = business.get('owner_email')

    if delivery == 'email' and owner_email:
        return send_report_email(business, business_phone, report_type)

    elif delivery == 'whatsapp' and owner_phone:
        summary = generate_accounting_summary(business_phone)
        return send_whatsapp_message(owner_phone, summary)

    elif delivery == 'both':
        email_success = send_report_email(business, business_phone, report_type) if owner_email else False

        if owner_phone:
            short_msg = f"""📊 *REPORT READY*

Business: {business.get('business_name')}
Today: {len(DAILY_METRICS[business_phone]['payments_received'])} payments, ₦{DAILY_METRICS[business_phone]['total_revenue']:,}

📧 Full Excel report sent to: {owner_email}

Reply #accounting for WhatsApp summary"""
            whatsapp_success = send_whatsapp_message(owner_phone, short_msg)
        else:
            whatsapp_success = False

        return email_success or whatsapp_success

    return False

# -----------------------------------------------------------
# 💬 WEBHOOK
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle 360dialog webhook"""

    if request.method == "GET":
        token = request.args.get("hub.verify_token") or request.args.get("verify_token")
        challenge = request.args.get("hub.challenge")

        if token == VERIFY_TOKEN:
            print("✅ Webhook verified!")
            return challenge
        else:
            return "Invalid verify token", 403

    try:
        data = request.get_json()
        entry = data.get("entry", [{}])[0]
        changes = entry.get("changes", [{}])[0]
        value = changes.get("value", {})

        to_business_phone = value.get("metadata", {}).get("display_phone_number", "")
        if to_business_phone:
            to_business_phone = re.sub(r'\D', '', to_business_phone)

        if not to_business_phone:
            if BUSINESSES:
                to_business_phone = list(BUSINESSES.keys())[0]
            else:
                return jsonify(success=True), 200

        business = BUSINESSES.get(to_business_phone)
        if not business:
            return jsonify(success=True), 200

        messages = value.get("messages", [])
        business_phone = to_business_phone 

        for message in messages:
            customer_phone = message.get("from", "")
            message_type = message.get("type", "")

            if message_type != "text":
                continue

            message_text = message.get("text", {}).get("body", "")

            reset_metrics_if_needed(business_phone)
            DAILY_METRICS[business_phone]['total_messages'] += 1
            DAILY_METRICS[business_phone]['unique_customers'].add(customer_phone)

            # Track potential payment
            track_payment(message_text, customer_phone, business_phone)

            owner_phone = business.get('owner_phone', '')
            clean_customer_phone = re.sub(r'\D', '', customer_phone)

            # Owner commands
            if clean_customer_phone == owner_phone:
                command = message_text.strip().lower()

                if command in ['#report', '#dailyreport']:
                    send_report_based_on_preference(business, business_phone, 'daily')
                    continue

                elif command == '#accounting':
                    summary = generate_accounting_summary(business_phone)
                    send_whatsapp_message(owner_phone, summary)
                    continue

                elif command == '#status':
                    status_msg = f"""📊 *VETTA STATUS*

Business: {business.get('business_name')}
Staff: {business.get('staff_name')}
Status: ✅ Active

*Today:*
• Messages: {DAILY_METRICS[business_phone]['total_messages']}
• Revenue: ₦{DAILY_METRICS[business_phone]['total_revenue']:,}
• Alerts: {DAILY_METRICS[business_phone]['alerts_triggered']}

All systems operational 🛡️
V4.0 - Powered by 360dialog"""
                    send_whatsapp_message(owner_phone, status_msg)
                    continue

                elif command.startswith('#email '):
                    new_email = command.replace('#email ', '').strip()
                    if '@' in new_email and '.' in new_email:
                        business['owner_email'] = new_email
                        save_businesses(BUSINESSES)
                        send_whatsapp_message(owner_phone, f"✅ Email updated: {new_email}")
                    else:
                        send_whatsapp_message(owner_phone, "❌ Invalid email format")
                    continue

                elif command == '#settings email':
                    if business.get('owner_email'):
                        if 'report_preferences' not in business:
                            business['report_preferences'] = {}
                        business['report_preferences']['delivery_method'] = 'email'
                        save_businesses(BUSINESSES)
                        send_whatsapp_message(owner_phone, f"✅ Reports → Email: {business['owner_email']}")
                    else:
                        send_whatsapp_message(owner_phone, "❌ Set email first: #email your@email.com")
                    continue

                elif command == '#help':
                    help_msg = f"""💡 *VETTA COMMANDS*

*Reports & Analytics:*
• #report - Daily summary
• #accounting - Revenue summary
• #status - System check

*Settings:*
• #email your@email.com - Set email
• #settings email - Email reports
• #settings whatsapp - WhatsApp reports
• #settings both - Both methods

*Auto Features:*
• Instant fraud alerts
• Payment tracking
• Revenue calculation

Questions? Reply "support"

---
Vetta V4.0"""
                    send_whatsapp_message(owner_phone, help_msg)
                    continue

            # Check for fraud
            detect_fraud(message_text, business, customer_phone)

        return jsonify(success=True), 200

    except Exception as e:
        logging.exception("Webhook error")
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
        <title>Vetta Monitoring V4.0</title>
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
                margin: 5px;
            }
            .stats {
                background: #f8f9fa;
                border-radius: 10px;
                padding: 20px;
                margin: 30px 0;
            }
            .stat-number { font-size: 48px; font-weight: bold; color: #128C7E; }
            .stat-label { color: #666; font-size: 14px; margin-top: 5px; }
            .features {
                text-align: left;
                background: #f8f9fa;
                padding: 20px;
                border-radius: 10px;
                margin: 20px 0;
            }
            .features h3 { color: #128C7E; margin-bottom: 10px; font-size: 16px; }
            .features ul { list-style: none; padding: 0; }
            .features li { padding: 5px 0; color: #666; font-size: 14px; }
            .features li:before { content: "✓ "; color: #25D366; font-weight: bold; }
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
            <p class="tagline">Complete WhatsApp Business Protection</p>
            <p class="version">Version 4.0 - Full Integration</p>
            <div>
                <div class="badge">Fraud Detection</div>
                <div class="badge">Accounting</div>
                <div class="badge">Email Reports</div>
            </div>

            <div class="stats">
                <div class="stat-number">{{ business_count }}</div>
                <div class="stat-label">Businesses Protected</div>
            </div>

            <div class="features">
                <h3>🚀 Complete System Features:</h3>
                <ul>
                    <li>Real-time fraud detection</li>
                    <li>Automatic payment tracking</li>
                    <li>Revenue calculation</li>
                    <li>Excel report generation</li>
                    <li>Email & WhatsApp delivery</li>
                    <li>Customer analytics</li>
                </ul>
            </div>

            <div class="buttons">
                <a href="/onboard" class="btn">Register Your Business</a>
                <a href="/status" class="btn" style="background:#075E54">System Dashboard</a>
            </div>
        </div>
    </body>
    </html>
    """, business_count=len(BUSINESSES))

@app.route("/onboard", methods=["GET", "POST"])
def onboard():
    """Business onboarding with email and preferences"""
    if request.method == "POST":
        try:
            business_name = request.form.get("business_name", "").strip()
            owner_phone = re.sub(r'\D', '', request.form.get("owner_phone", "").strip())
            business_phone = re.sub(r'\D', '', request.form.get("business_whatsapp", "").strip())
            staff_name = request.form.get("staff_name", "").strip()
            owner_email = request.form.get("owner_email", "").strip().lower()
            report_delivery = request.form.get("report_delivery", "whatsapp")
            expected_orders = request.form.get("expected_orders", "low")

            bank_name = request.form.get("bank_name", "").strip().upper()
            account_number = re.sub(r'\D', '', request.form.get("account_number", "").strip())
            account_name = request.form.get("account_name", "").strip().upper()

            # Validations
            if not business_name or not staff_name:
                return "❌ Business name and Staff Name required", 400

            if owner_email and ('@' not in owner_email or '.' not in owner_email):
                return "❌ Invalid email format", 400

            if not re.match(r"^\d{10,15}$", owner_phone):
                return "❌ Invalid owner phone", 400
            if not re.match(r"^\d{10,15}$", business_phone):
                return "❌ Invalid business phone", 400

            # Sandbox validation
            if business_phone != VETTA_SANDBOX_PHONE:
                 return f"❌ Sandbox: Business phone must be {VETTA_SANDBOX_PHONE}", 400
            if owner_phone != re.sub(r'\D', '', ADMIN_PHONE):
                 return f"❌ Sandbox: Owner phone must be {ADMIN_PHONE}", 400

            if not bank_name or not account_name or not re.match(r"^\d{10}$", account_number):
                return "❌ Provide Bank, Account Name, and 10-digit Number", 400

            # Auto-suggest delivery
            if not owner_email:
                report_delivery = "whatsapp"
            elif expected_orders == "high" and report_delivery == "whatsapp":
                report_delivery = "email"
            elif expected_orders == "medium" and report_delivery == "whatsapp":
                report_delivery = "both"

            approved_pattern = f"{bank_name} - {account_name} - {account_number}"

            business_data = {
                "business_name": business_name,
                "owner_phone": owner_phone,
                "owner_email": owner_email,
                "business_whatsapp": business_phone,
                "staff_name": staff_name,
                "approved_accounts": [approved_pattern],
                "expected_orders": expected_orders,
                "report_preferences": {
                    "delivery_method": report_delivery,
                    "frequency": "daily",
                    "email_reports": owner_email and report_delivery in ["email", "both"],
                    "whatsapp_alerts": True,
                    "daily_summary_time": "20:00"
                },
                "onboarded_date": BUSINESSES.get(business_phone, {}).get(
                    "onboarded_date", 
                    datetime.now().isoformat()
                ),
                "status": "active"
            }

            is_new = business_phone not in BUSINESSES
            BUSINESSES[business_phone] = business_data
            save_businesses(BUSINESSES)

            action = "registered" if is_new else "updated"

            delivery_info = ""
            if report_delivery == "email":
                delivery_info = f"\n\n📧 *Reports to Email:*\n{owner_email}"
            elif report_delivery == "both":
                delivery_info = f"\n\n📧 *Reports to BOTH:*\n• WhatsApp (quick)\n• Email: {owner_email} (detailed)"

            welcome_msg = f"""👋 *Welcome to VETTA V4.0!*

Your business has been {action}.

*Business:* {business_name}
*Staff:* {staff_name}
*Status:* ✅ Active

*What We Do:*
✓ Fraud detection (instant alerts)
✓ Payment tracking (automatic)
✓ Revenue calculation (daily)
✓ Excel reports (email/WhatsApp)

*Protected Account:*
{approved_pattern}
{delivery_info}

*Your Commands:*
• #accounting - Revenue summary
• #report - Full report
• #status - System check
• #settings - Change preferences
• #help - All commands

You're fully protected! 🛡️

---
Vetta V4.0"""

            send_whatsapp_message(owner_phone, welcome_msg)

            send_admin_notification(
                f"Business {action.title()}",
                f"{business_name}\nStaff: {staff_name}\nEmail: {owner_email or 'None'}\nDelivery: {report_delivery}"
            )

            delivery_display = {
                "whatsapp": "📱 WhatsApp only",
                "email": f"📧 Email: {owner_email}",
                "both": f"📱 WhatsApp + 📧 {owner_email}"
            }

            return f"""<html>
            <head>
                <meta name="viewport" content="width=device-width, initial-scale=1">
                <style>
                    body {{ font-family: sans-serif; padding: 20px; background: #f5f5f5; }}
                    .container {{ max-width: 600px; margin: 0 auto; background: white; padding: 40px; border-radius: 12px; text-align: center; }}
                    h2 {{ color: #128C7E; }}
                    .box {{ background: #e8f5e9; padding: 20px; border-radius: 8px; margin: 20px 0; font-family: monospace; }}
                    .info {{ background: #f0f0f0; padding: 15px; border-radius: 8px; margin: 10px 0; text-align: left; }}
                    .btn {{ display: inline-block; background: #25D366; color: white; padding: 15px 30px; border-radius: 8px; text-decoration: none; margin-top: 20px; }}
                </style>
            </head>
            <body>
                <div class="container">
                    <h2>✅ Success!</h2>
                    <p><strong>{business_name}</strong> is now protected!</p>

                    <div class="box">
                        <strong>Protected Account:</strong><br>
                        {approved_pattern}
                    </div>

                    <div class="info">
                        <strong>📊 Reports:</strong> {delivery_display[report_delivery]}<br>
                        <strong>🔔 Fraud Alerts:</strong> Instant (WhatsApp)<br>
                        <strong>💰 Accounting:</strong> Automatic daily
                    </div>

                    <p>Check WhatsApp for your welcome message!</p>
                    <a href="/" class="btn">← Back Home</a>
                </div>
            </body>
            </html>"""

        except Exception as e:
            logging.exception("Onboarding error")
            return f"❌ Error: {str(e)}", 500

    # GET - Show form
    admin_display = ADMIN_PHONE if ADMIN_PHONE else "YOUR_PHONE"

    return render_template_string(f"""<!DOCTYPE html>
    <html>
    <head>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {{ font-family: sans-serif; padding: 20px; background: #f5f5f5; }}
            .form-container {{ max-width: 700px; margin: 0 auto; background: white; padding: 40px; border-radius: 12px; }}
            h2 {{ color: #128C7E; }}
            .notice {{ background: #fff3cd; border-left: 4px solid #ffc107; padding: 15px; margin: 20px 0; }}
            label {{ display: block; margin-top: 20px; font-weight: 600; }}
            input, select {{ width: 100%; padding: 12px; margin-top: 5px; border: 2px solid #ddd; border-radius: 8px; box-sizing: border-box; }}
            .section {{ background: #f8f9fa; padding: 20px; border-radius: 8px; margin: 20px 0; }}
            .section h3 {{ color: #128C7E; margin: 0 0 15px 0; }}
            .help-text {{ font-size: 13px; color: #666; margin-top: 5px; }}
            .radio-option {{ display: block; padding: 12px; border: 2px solid #ddd; border-radius: 8px; margin: 8px 0; cursor: pointer; }}
            .radio-option:hover {{ border-color: #25D366; background: #f0fff0; }}
            button {{ width: 100%; padding: 16px; background: #25D366; color: white; border: none; border-radius: 8px; font-size: 16px; font-weight: 600; cursor: pointer; margin-top: 30px; }}
            button:hover {{ background: #128C7E; }}
        </style>
        <script>
            function updateRecommendation() {{
                const orders = document.getElementById('expected_orders').value;
                const email = document.getElementById('owner_email').value;
                const rec = document.getElementById('recommendation');

                if (!email) {{
                    rec.innerHTML = '💡 WhatsApp only (no email)';
                    document.querySelector('input[value="whatsapp"]').checked = true;
                }} else if (orders === 'high') {{
                    rec.innerHTML = '💡 Recommended: Email (50+ orders)';
                    document.querySelector('input[value="email"]').checked = true;
                }} else if (orders === 'medium') {{
                    rec.innerHTML = '💡 Recommended: Both';
                    document.querySelector('input[value="both"]').checked = true;
                }} else {{
                    rec.innerHTML = '💡 Recommended: WhatsApp';
                    document.querySelector('input[value="whatsapp"]').checked = true;
                }}
            }}
        </script>
    </head>
    <body>
        <div class="form-container">
            <h2>📋 Register Business - V4.0</h2>
            <p style="color: #666;">Fraud Detection + Accounting + Email Reports</p>

            <div class="notice">
                <strong>⚠️ Sandbox:</strong><br>
                Owner Phone: <strong>{admin_display}</strong><br>
                Business Phone: <strong>{VETTA_SANDBOX_PHONE}</strong>
            </div>

            <form method="POST">
                <div class="section">
                    <h3>Business Info</h3>
                    <label>Business Name *</label>
                    <input name="business_name" placeholder="Ada's Fashion" required>

                    <label>Staff/Line Name *</label>
                    <input name="staff_name" placeholder="Tunde - Sales" required>
                </div>

                <div class="section">
                    <h3>Contact</h3>
                    <label>Owner WhatsApp *</label>
                    <input name="owner_phone" value="{admin_display}" required>

                    <label>Owner Email (Optional)</label>
                    <input type="email" name="owner_email" id="owner_email" placeholder="ada@example.com" onchange="updateRecommendation()">
                    <div class="help-text">For Excel reports</div>

                    <label>Business WhatsApp *</label>
                    <input name="business_whatsapp" value="{VETTA_SANDBOX_PHONE}" required>
                </div>

                <div class="section">
                    <h3>Approved Account</h3>
                    <label>Bank Name *</label>
                    <input name="bank_name" placeholder="UBA" required>

                    <label>Account Number *</label>
                    <input name="account_number" maxlength="10" placeholder="1234567890" required>

                    <label>Account Name *</label>
                    <input name="account_name" placeholder="ADA FASHION" required>
                </div>

                <div class="section">
                    <h3>Report Preferences</h3>
                    <label>Daily Order Volume?</label>
                    <select name="expected_orders" id="expected_orders" onchange="updateRecommendation()">
                        <option value="low">1-20 orders/day</option>
                        <option value="medium">20-50 orders/day</option>
                        <option value="high">50+ orders/day</option>
                    </select>

                    <div id="recommendation" style="background: #e8f5e9; padding: 10px; border-radius: 6px; margin: 15px 0;">
                        💡 WhatsApp only (no email)
                    </div>

                    <label class="radio-option">
                        <input type="radio" name="report_delivery" value="whatsapp" checked>
                        <strong>📱 WhatsApp Only</strong> - Quick summaries
                    </label>

                    <label class="radio-option">
                        <input type="radio" name="report_delivery" value="email">
                        <strong>📧 Email Only</strong> - Excel reports
                    </label>

                    <label class="radio-option">
                        <input type="radio" name="report_delivery" value="both">
                        <strong>📱📧 Both</strong> - Alerts + Excel
                    </label>
                </div>

                <button type="submit">Register Business</button>
            </form>

            <p style="text-align: center; margin-top: 20px;"><a href="/">← Home</a></p>
        </div>
    </body>
    </html>""")

if __name__ == "__main__":
    if not ADMIN_PHONE:
        print("!!! FATAL CONFIG ERROR: ADMIN_PHONE MISSING. Please set the ADMIN_PHONE secret. !!!")
    if not DIALOG_360_API_KEY:
        print("!!! FATAL CONFIG ERROR: DIALOG_360_API_KEY MISSING. Please set the DIALOG_360_API_KEY secret. !!!")

    print("=" * 60)
    print("🚀 VETTA WHATSAPP MONITORING SYSTEM v3.6 (Strict Three-Field Onboarding)")
    print("    Powered by 360dialog")
    print("=" * 60)
    print(f"📊 Business lines loaded: {len(BUSINESSES)}")
    print(f"✅ Sandbox API key configured (via Secret)")
    print(f"✅ Sandbox Number: {VETTA_SANDBOX_PHONE}")
    print(f"✅ **Verified Sender Phone (ADMIN_PHONE): {ADMIN_PHONE}**")
    print("=" * 60)

    app.run(host="0.0.0.0", port=5000, debug=False)