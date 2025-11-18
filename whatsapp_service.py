import os
import json
import time
import logging
from typing import Dict, Optional
from twilio.rest import Client
from twilio.base.exceptions import TwilioException

# ---------------------------------------------------------------------
# CONFIG - Load from environment variables (secure)
# ---------------------------------------------------------------------

TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN")
TWILIO_WHATSAPP_NUMBER = os.getenv("TWILIO_WHATSAPP_NUMBER")

# Logging setup
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("whatsapp.log"),
        logging.StreamHandler()
    ]
)

# ---------------------------------------------------------------------
# WHATSAPP MESSAGING MODULE
# ---------------------------------------------------------------------

class WhatsAppService:
    """
    Production-grade wrapper for Twilio WhatsApp Messaging.
    Includes:
      - Retry logic
      - Automatic variable validation
      - Centralized logging
      - Template registry
    """

    def __init__(self, account_sid: str, auth_token: str, whatsapp_from: str):
        self.client = Client(account_sid, auth_token)
        self.whatsapp_from = whatsapp_from

        # Register your templates here
        self.templates = {
            "welcome_alert": {
                "sid": "HXbeb61228a9188f6f31128410a94923fc",
                "required_vars": ["1", "2", "3", "4"]
            },
            "fraud_alert": {
                "sid": "HXec45841027b47201dfe6af41cdc007b9",
                "required_vars": ["1", "2", "3", "4"]
            },
            "daily_report": {
                "sid": "HX9ed4aa0d6fa67f0955d2d8fdbda96c65",
                "required_vars": ["1", "2", "3", "4", "5", "6", "7"]
            },
        }

    # -----------------------------------------------------------------
    # Helper: Validate variables match template requirements
    # -----------------------------------------------------------------
    def _validate_variables(self, template_name: str, variables: Dict[str, str]):
        required = self.templates[template_name]["required_vars"]
        missing = [k for k in required if k not in variables or variables[k] in ("", None)]

        if missing:
            raise ValueError(
                f"Missing required template variable(s): {missing}. "
                f"Expected: {required} | Received: {variables}"
            )

    # -----------------------------------------------------------------
    # Helper: Send using retries and backoff
    # -----------------------------------------------------------------
    def _send_with_retry(self, to: str, content_sid: str, content_vars: str, retries: int = 3):
        attempt = 1
        delay = 2  # seconds

        while attempt <= retries:
            try:
                msg = self.client.messages.create(
                    from_=self.whatsapp_from,
                    to=to,
                    content_sid=content_sid,
                    content_variables=content_vars
                )
                logging.info(f"Message queued successfully (SID={msg.sid}).")
                return msg.sid

            except TwilioException as e:
                logging.error(f"Attempt {attempt} failed: {e}")

                if attempt == retries:
                    logging.critical("All retry attempts failed.")
                    raise e

                time.sleep(delay)
                delay *= 2  # Exponential backoff
                attempt += 1

    # -----------------------------------------------------------------
    # Main public method: send a template message
    # -----------------------------------------------------------------
    def send_template(self, to_number: str, template_name: str, variables: Dict[str, str],
                      retries: int = 3) -> Optional[str]:

        if template_name not in self.templates:
            raise ValueError(f"Unknown template: {template_name}")

        # Validate variable structure
        self._validate_variables(template_name, variables)

        try:
            content_vars = json.dumps(variables)
        except Exception as e:
            raise ValueError(f"Failed to encode template variables: {e}")

        content_sid = self.templates[template_name]["sid"]
        
        # Ensure phone number has '+' prefix
        clean_number = to_number.strip()
        if not clean_number.startswith('+'):
            clean_number = f"+{clean_number}"
        
        to = f"whatsapp:{clean_number}"

        logging.info(f"Sending WhatsApp template '{template_name}' → {to}")
        logging.info(f"Variables: {variables}")

        try:
            msg_sid = self._send_with_retry(to, content_sid, content_vars, retries=retries)
            return msg_sid

        except Exception as e:
            logging.error(f"Message send failed after retries. Error: {e}")
            return None


# ---------------------------------------------------------------------
# DELIVERY STATUS WEBHOOK HANDLER (OPTIONAL)
# ---------------------------------------------------------------------

from flask import Flask, request

def create_whatsapp_webhook_app():
    app = Flask(__name__)

    @app.route("/whatsapp/status", methods=["POST"])
    def whatsapp_status():
        data = request.form.to_dict()

        logging.info("WhatsApp Delivery Webhook Received:")
        logging.info(json.dumps(data, indent=2))

        """
        Webhook fields include:
            MessageStatus: delivered / failed / read
            ErrorCode
            ErrorMessage
            To / From
            MessageSid
        """

        return "OK", 200

    return app
