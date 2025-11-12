import os, re, json, logging, requests
from flask import Flask, request, jsonify, render_template_string
from datetime import datetime
from collections import defaultdict
from threading import Lock
import shutil

# -----------------------------------------------------------
# 🔧 CONFIGURATION - VETTA SANDBOX TESTING V3.6 (Three-Field Onboarding)
# -----------------------------------------------------------
app = Flask(__name__)

# Load configuration from Environment Variables (Replit Secrets)
ADMIN_PHONE = os.getenv("ADMIN_PHONE") 
DIALOG_360_API_KEY = os.getenv("DIALOG_360_API_KEY")

VETTA_SANDBOX_PHONE = "4930609859535" 
DIALOG_360_BASE_URL = os.getenv("DIALOG_360_BASE_URL", "https://waba-sandbox.360dialog.io")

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
# 🧠 DATA MANAGEMENT (No Change)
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
# 📱 360DIALOG WHATSAPP FUNCTIONS 
# -----------------------------------------------------------

def send_360dialog_message(phone, text):
    """
    Send WhatsApp message via 360dialog API using D360-API-KEY header.
    Includes 'messaging_product' fix.
    """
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
            "text": {
                "body": text
            },
            "messaging_product": "whatsapp"
        }

        response = requests.post(url, headers=headers, json=payload, timeout=10)

        if response.status_code == 200 or response.status_code == 201:
            print(f"✅ 360dialog message sent to {phone}")
            return True
        else:
            print(f"❌ 360dialog API error: {response.status_code} - {response.text}")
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
# 🔍 FRAUD DETECTION (V3.6)
# -----------------------------------------------------------

def detect_fraud(message, business, customer_phone):
    try:
        business_name = business.get('business_name', 'Unknown')
        approved_patterns = business.get('approved_accounts', [])
        staff_name = business.get('staff_name', 'Unassigned Staff')
        owner_phone = business.get('owner_phone')
        business_phone = business.get('business_whatsapp')

        # Regex to find 10-digit account numbers (still the primary trigger)
        detected_accounts = re.findall(r'\b\d{10}\b', message)

        if not detected_accounts:
            return False

        # --- V3.0 LOGIC: Check for FULL Unauthorized Payment Details ---

        unauthorized_details = []

        # 1. Check for unauthorized 10-digit numbers (Fallback check)
        approved_account_numbers = [
            re.search(r'\b\d{10}\b', pattern).group(0) 
            for pattern in approved_patterns 
            if re.search(r'\b\d{10}\b', pattern)
        ]

        for acc in detected_accounts:
            if acc not in approved_account_numbers:
                unauthorized_details.append(f"Account: {acc} (Number Not Approved)")

        # 2. Check for unauthorized Bank/Name combination (Primary check)
        message_clean = message.lower().replace('-', ' ').replace(':', ' ')

        for acc_num in detected_accounts:
            is_approved_combo = False
            for approved_pattern in approved_patterns:
                approved_normalized = approved_pattern.lower().replace('-', ' ').replace(':', ' ')

                # V3.6: Check against the standardized pattern (Bank - Name - Account)
                if approved_normalized in message_clean:
                    is_approved_combo = True
                    break

            if not is_approved_combo:
                if acc_num in message_clean and not any(f"Account: {acc_num} (Number Not Approved)" in detail for detail in unauthorized_details):
                    unauthorized_details.append(f"Account: {acc_num} (Details Mismatch or Unauthorized)")

        if not unauthorized_details:
            return False

        # If we reach here, a fraud condition was met

        unauthorized_list = '\n• '.join(unauthorized_details)
        message_excerpt = message[:100].replace('\n', ' ')
        if len(message) > 100:
            message_excerpt += "..."

        if owner_phone:
            # V3.4 Fix: Using clean .format()
            alert_text = """🚨 *VETTA FRAUD ALERT*

Business: {business_name}
Staff/Line: {staff_name}
Time: {current_time}

⚠️ *UNAUTHORIZED PAYMENT DETAIL DETECTED!*
Reason(s):
• {unauthorized_list}

From Customer: {customer_phone}
Message Preview: "{message_excerpt}"

✅ Your Approved Payment Details (Pattern: Bank - Name - Account):
{approved_patterns_list}

🔍 *Action Required:* Contact your staff immediately!

---
Vetta Alert System""".format(
                business_name=business_name,
                staff_name=staff_name,
                current_time=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                unauthorized_list=unauthorized_list,
                customer_phone=customer_phone,
                message_excerpt=message_excerpt,
                approved_patterns_list='\n• '.join(approved_patterns)
            )

            print(f"🚨 Sending fraud alert for {business_name} (Staff: {staff_name})")
            send_whatsapp_message(owner_phone, alert_text)

        send_admin_notification(
            "🚨 Fraud Detected (V3.6)",
            f"Business: {business_name}\nStaff: {staff_name}\nReasons: {unauthorized_list}"
        )

        log_to_google_sheet({
            "event_type": "fraud_alert_v3",
            "business_name": business_name,
            "business_phone": business_phone,
            "details": {
                "staff_name": staff_name,
                "unauthorized_reasons": unauthorized_details,
                "customer_phone": customer_phone,
                "message_preview": message_excerpt
            }
        })

        if business_phone:
            DAILY_METRICS[business_phone]['alerts_triggered'] += 1

        return True

    except Exception as e:
        logging.exception("Error in detect_fraud")
        return False

# -----------------------------------------------------------
# 📊 REPORT GENERATION, METRICS, ETC (No Change)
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
            'unattended_chats': 0
        }
        print(f"📊 Metrics reset for {business_phone}")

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

def generate_daily_report(business, business_phone):
    try:
        reset_metrics_if_needed(business_phone)
        metrics = DAILY_METRICS[business_phone]
        business_name = business.get('business_name', 'Unknown')
        staff_name = business.get('staff_name', 'Unknown')
        owner_phone = business.get('owner_phone')

        if not owner_phone:
            return False

        unique_customers = len(metrics['unique_customers'])

        # V3.5 Fix: Move conditional logic outside of the f-string for robustness
        status_line = "✅ All clear - no suspicious activity detected"
        if metrics['alerts_triggered'] > 0:
            status_line = f"⚠️ {metrics['alerts_triggered']} fraud alert(s) triggered today. Review your alerts."

        report = f"""📊 *VETTA DAILY REPORT*

Business: {business_name}
Staff/Line: {staff_name}
Date: {datetime.now().strftime('%B %d, %Y')}

📈 *Today's Activity:*
• Total Messages: {metrics['total_messages']}
• Unique Customers: {unique_customers}
• Payments Verified: {metrics['payments_verified']}
• Unattended Chats: {metrics['unattended_chats']}
• *Fraud Alerts:* {metrics['alerts_triggered']}

💰 *Status:*
{status_line}

---
Vetta Monitoring System
Reply #help for commands"""

        send_whatsapp_message(owner_phone, report)
        print(f"📊 Daily report sent to {business_name} owner")
        return True

    except Exception as e:
        logging.exception("Error generating daily report")
        return False

# -----------------------------------------------------------
# 💬 360DIALOG WEBHOOK (V3.7 - Robust Verification Fix)
# -----------------------------------------------------------

@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    """Handle 360dialog webhook and route message to correct business."""

    # Webhook verification (GET) - UPDATED FOR V3.7
    if request.method == "GET":
        # 1. Try to get the standard Facebook token
        token = request.args.get("hub.verify_token")
        challenge = request.args.get("hub.challenge")

        # 2. If standard token is missing, check for direct URL token (Sandbox Fix)
        if not token:
            token = request.args.get("verify_token")
            print(f"DEBUG: Found token via direct URL param: {token}")

        if token == VERIFY_TOKEN:
            print("✅ Webhook verified!")
            return challenge
        else:
            print("❌ Invalid verify token")
            return "Invalid verify token", 403

    # Message processing (POST)
    try:
        data = request.get_json()

        entry = data.get("entry", [{}])[0]
        changes = entry.get("changes", [{}])[0]
        value = changes.get("value", {})

        to_business_phone = value.get("metadata", {}).get("display_phone_number", "")

        if to_business_phone:
            to_business_phone = re.sub(r'\D', '', to_business_phone)

        if not to_business_phone:
            if not data.get("messages") and not data.get("statuses"):
                return jsonify(success=True), 200

            if BUSINESSES:
                to_business_phone = list(BUSINESSES.keys())[0]
                print(f"⚠️ Could not find receiving phone in payload. Falling back to first business: {to_business_phone}")
            else:
                print("⚠️ Could not find receiving phone number in payload. Ignoring.")
                return jsonify(success=True), 200

        business = BUSINESSES.get(to_business_phone)

        if not business:
            print(f"⚠️ Message received on unregistered line: {to_business_phone}")
            return jsonify(success=True), 200

        messages = value.get("messages", [])

        business_phone = to_business_phone 

        for message in messages:
            customer_phone = message.get("from", "")
            message_type = message.get("type", "")

            if message_type != "text":
                continue

            message_text = message.get("text", {}).get("body", "")
            print(f"📩 Message for {business['business_name']} from {customer_phone}: {message_text[:50]}...")

            # 1. Update metrics
            reset_metrics_if_needed(business_phone)
            DAILY_METRICS[business_phone]['total_messages'] += 1
            DAILY_METRICS[business_phone]['unique_customers'].add(customer_phone)

            # 2. Check for owner commands
            owner_phone = business.get('owner_phone', '')

            clean_customer_phone = re.sub(r'\D', '', customer_phone)

            if clean_customer_phone == owner_phone:
                command = message_text.strip().lower()

                if command == '#dailyreport' or command == '#report':
                    generate_daily_report(business, business_phone)
                    continue

                elif command == '#status':
                    status_msg = f"""📊 *VETTA STATUS*

Business: {business.get('business_name')}  
Staff: {business.get('staff_name')}
Status: ✅ Active & Monitoring

*Today's Stats:*
• Messages: {DAILY_METRICS[business_phone]['total_messages']}
• Alerts: {DAILY_METRICS[business_phone]['alerts_triggered']}
• Unique Customers: {len(DAILY_METRICS[business_phone]['unique_customers'])}

All systems operational 🛡️
Powered by 360dialog

Commands: #report #status #help"""
                    send_whatsapp_message(owner_phone, status_msg)
                    continue

                elif command == '#help':
                    help_msg = f"""💡 *VETTA COMMANDS*

*Owner Commands:*
• #report - Get today's summary
• #status - System status check
• #help - Show this menu

*Auto Features:*
• Instant fraud alerts
• Unauthorized account detection
• Daily activity tracking

Questions? Reply "support"  

---
Vetta Monitoring"""
                    send_whatsapp_message(owner_phone, help_msg)
                    continue

            # 3. Check for fraud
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
        <title>Vetta Monitoring</title>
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
            .tagline { color: #666; font-size: 16px; margin-bottom: 30px; }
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
            <div class="badge">Powered by 360dialog</div>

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
    """Business onboarding (UPDATED FOR V3.6 - Strict Three-Field Input)"""
    if request.method == "POST":
        try:
            business_name = request.form.get("business_name", "").strip()
            owner_phone = re.sub(r'\D', '', request.form.get("owner_phone", "").strip())
            business_phone = re.sub(r'\D', '', request.form.get("business_whatsapp", "").strip())
            staff_name = request.form.get("staff_name", "").strip()

            # V3.6: Get individual fields
            bank_name = request.form.get("bank_name", "").strip().upper()
            account_number = re.sub(r'\D', '', request.form.get("account_number", "").strip())
            account_name = request.form.get("account_name", "").strip().upper()

            if not business_name or not staff_name:
                return "❌ Business name and Staff Name are required", 400
            if not re.match(r"^\d{10,15}$", owner_phone):
                return "❌ Invalid owner phone (10-15 digits required)", 400
            if not re.match(r"^\d{10,15}$", business_phone):
                return "❌ Invalid business phone (10-15 digits required)", 400

            # --- Sandbox Constraints Enforcement ---
            if business_phone != VETTA_SANDBOX_PHONE:
                 return f"❌ Error: For sandbox testing, the Business WhatsApp must be the sandbox number: {VETTA_SANDBOX_PHONE}", 400
            if owner_phone != ADMIN_PHONE:
                 return f"❌ Error: For sandbox testing, the Owner Phone MUST be your verified number ({ADMIN_PHONE}) to receive messages. Your number: {owner_phone}", 400
            # ----------------------------------------------------

            # --- V3.6 VALIDATION: Checking three fields for ONE approved account ---
            if not bank_name or not account_name or not re.match(r"^\d{10}$", account_number):
                return "❌ You must provide a Bank Name, Account Name, and a valid 10-digit Account Number.", 400

            # Create the standardized, single approved pattern
            approved_pattern = f"{bank_name} - {account_name} - {account_number}"
            approved_accounts = [approved_pattern]
            # --- End V3.6 VALIDATION ---

            is_new = business_phone not in BUSINESSES

            business_data = {
                "business_name": business_name,
                "owner_phone": owner_phone,
                "business_whatsapp": business_phone,
                "staff_name": staff_name,
                "approved_accounts": approved_accounts, # Stores the single standardized pattern
                "onboarded_date": BUSINESSES.get(business_phone, {}).get(
                    "onboarded_date", 
                    datetime.now().isoformat()
                ),
                "status": "active"
            }

            BUSINESSES[business_phone] = business_data
            save_businesses(BUSINESSES)

            action = "registered" if is_new else "updated"

            # V3.4: Use format for the welcome message too for consistency
            welcome_msg = """👋 *Welcome to VETTA!*

Your business line has been successfully {action}.

*Business:* {business_name}
*Staff/Line:* {staff_name}
*Status:* ✅ Active & Monitoring

*What We Monitor:*
• Unauthorized account numbers
• Suspicious payment requests
• **Mismatched Bank/Name details (V3.6)**

*Approved Payment Details:*
{approved_accounts_list}

*Your Commands:*
• #report - Daily summary
• #status - System check  

---
Powered by 360dialog 🛡️""".format(
                action=action,
                business_name=business_name,
                staff_name=staff_name,
                approved_accounts_list='\n• '.join(approved_accounts)
            )

            send_whatsapp_message(owner_phone, welcome_msg)

            send_admin_notification(
                f"Business {action.title()} (V3.6)",
                f"{business_name} ({staff_name})\nOwner: {owner_phone}"
            )

            return f"""<html><body style="text-align:center;padding:50px;font-family:sans-serif;">
                <h2>✅ Success!</h2>
                <p>Check WhatsApp for your welcome message!</p>
                <p>Monitored Account: **{approved_pattern}**</p>
                <p><a href="/">← Back</a></p>
                </body></html>"""

        except Exception as e:
            logging.exception("Onboarding error")
            return f"❌ Error: {str(e)}", 500

    # Frontend display form (UPDATED FOR V3.6 - Three fields)
    return render_template_string(f"""<!DOCTYPE html><html><body>
        <form method="POST" style="max-width:500px;margin:50px auto;padding:30px;">
            <h2>Register Business (V3.6)</h2>
            <p style="color:red;margin-bottom:15px;">**IMPORTANT:** Owner Phone must be your verified WhatsApp number: **{ADMIN_PHONE}**</p>
            <input name="business_name" placeholder="Business Name" required style="width:100%;padding:10px;margin:10px 0;"><br>
            <input name="owner_phone" placeholder="Owner Phone (e.g. {ADMIN_PHONE})" value="{ADMIN_PHONE}" required style="width:100%;padding:10px;margin:10px 0;"><br>
            <input name="business_whatsapp" placeholder="Business WhatsApp ({VETTA_SANDBOX_PHONE})" value="{VETTA_SANDBOX_PHONE}" required style="width:100%;padding:10px;margin:10px 0;"><br>
            <input name="staff_name" placeholder="Staff Name" required style="width:100%;padding:10px;margin:10px 0;"><br>

            <h3 style="margin-top:20px;margin-bottom:10px;text-align:left;">Primary Approved Payment Account</h3>
            <input name="bank_name" placeholder="Bank Name (e.g. UBA)" required style="width:100%;padding:10px;margin:10px 0;"><br>
            <input name="account_number" type="number" placeholder="10-digit Account Number (e.g. 1234567890)" pattern="\\d{10}" required style="width:100%;padding:10px;margin:10px 0;"><br>
            <input name="account_name" placeholder="Account Name (e.g. JOHN DOE)" required style="width:100%;padding:10px;margin:10px 0;"><br>

            <button type="submit" style="width:100%;padding:15px;background:#25D366;color:white;border:none;border-radius:8px;font-size:16px;">Register</button>
        </form>
    </body></html>""")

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