import requests
import json
from datetime import datetime
from urllib.parse import urlencode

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

    def send_template(self, to_number, template_sid, variables):
        """
        Sends a WhatsApp template message using Twilio.
        variables must be a list: ["var1", "var2", "var3", "var4"]
        """
        to_number = self._format_number(to_number)

        payload = {
            "To": f"whatsapp:{to_number}",
            "From": f"whatsapp:{self.from_number}",
            "ContentSid": template_sid,
            "ContentVariables": json.dumps({
                "1": variables[0],
                "2": variables[1],
                "3": variables[2],
                "4": variables[3]
            })
        }

        response = requests.post(
            self.api_base,
            data=payload,
            auth=(self.account_sid, self.auth_token)
        )

        print("\n--- WHATSAPP TEMPLATE SEND RESPONSE ---")
        print("Status:", response.status_code)
        print("Body:", response.text)
        print("---------------------------------------\n")

        return response.json()
