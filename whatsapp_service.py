import requests
import json
import time
import logging
from datetime import datetime
from urllib.parse import urlencode

# Logging setup
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("whatsapp.log"),
        logging.StreamHandler()
    ]
)

class WhatsAppService:
    def __init__(self, account_sid, auth_token, from_number):
        self.account_sid = account_sid
        self.auth_token = auth_token
        self.from_number = from_number
        self.api_base = f"https://api.twilio.com/2010-04-01/Accounts/{account_sid}/Messages.json"

    def _format_number(self, number):
        """Ensures +234 format"""
        number = str(number).replace(" ", "").replace("+", "")
        if number.startswith("0"):
            number = "234" + number[1:]
        if not number.startswith("234"):
            number = "234" + number
        return "+" + number

    def send_template(self, to_number, template_sid, variables, retries=3):
        """
        Sends a WhatsApp template message using Twilio with retry logic.
        
        Args:
            to_number: Phone number (will be formatted to +234...)
            template_sid: Twilio template SID (e.g., "HXbeb61228a9188f6f31128410a94923fc")
            variables: List of variables ["var1", "var2", ...] (supports 4 or 7 variables)
            retries: Number of retry attempts (default: 3)
            
        Returns:
            Message SID on success, None on failure
        """
        to_number = self._format_number(to_number)
        
        # Convert list to dict for Twilio ContentVariables format
        if isinstance(variables, list):
            content_vars_dict = {str(i+1): str(v) for i, v in enumerate(variables)}
        elif isinstance(variables, dict):
            # Already a dict, just ensure string keys/values
            content_vars_dict = {str(k): str(v) for k, v in variables.items()}
        else:
            logging.error(f"Invalid variables type: {type(variables)}")
            return None

        payload = {
            "To": f"whatsapp:{to_number}",
            "From": f"whatsapp:{self.from_number}",
            "ContentSid": template_sid,
            "ContentVariables": json.dumps(content_vars_dict)
        }

        logging.info(f"Sending WhatsApp template {template_sid} → {to_number}")
        logging.info(f"Variables: {content_vars_dict}")

        attempt = 1
        delay = 1  # seconds

        while attempt <= retries:
            try:
                response = requests.post(
                    self.api_base,
                    data=payload,
                    auth=(self.account_sid, self.auth_token),
                    timeout=10
                )

                print(f"\n--- WHATSAPP SEND (Attempt {attempt}/{retries}) ---")
                print("Status:", response.status_code)
                
                if response.status_code in [200, 201]:
                    result = response.json()
                    msg_sid = result.get('sid', 'N/A')
                    print(f"✅ Success! Message SID: {msg_sid}")
                    print("---------------------------------------\n")
                    logging.info(f"Message queued successfully (SID={msg_sid})")
                    return msg_sid
                else:
                    print(f"❌ Failed! Body: {response.text}")
                    print("---------------------------------------\n")
                    logging.error(f"Attempt {attempt} failed: {response.status_code} - {response.text}")
                    
                    if attempt == retries:
                        logging.critical("All retry attempts failed.")
                        return None
                    
                    time.sleep(delay)
                    delay *= 2  # Exponential backoff
                    attempt += 1

            except requests.exceptions.Timeout:
                logging.error(f"Attempt {attempt} timeout")
                if attempt == retries:
                    logging.critical("All retry attempts failed (timeout).")
                    return None
                time.sleep(delay)
                delay *= 2
                attempt += 1
                
            except Exception as e:
                logging.error(f"Attempt {attempt} exception: {e}")
                if attempt == retries:
                    logging.critical(f"All retry attempts failed: {e}")
                    return None
                time.sleep(delay)
                delay *= 2
                attempt += 1

        return None
