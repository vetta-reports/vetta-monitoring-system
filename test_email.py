import smtplib
from email.mime.text import MIMEText

SENDER_EMAIL = "vetta.reports@gmail.com"
SENDER_PASSWORD = "pvtngwrfeozatqfa"

try:
    msg = MIMEText("Test email from Vetta!")
    msg['Subject'] = 'Vetta Test Email'
    msg['From'] = SENDER_EMAIL
    msg['To'] = "vetta_kaloziira@outlook.com"

    server = smtplib.SMTP('smtp.gmail.com', 587)
    server.starttls()
    server.login(SENDER_EMAIL, SENDER_PASSWORD)
    server.send_message(msg)
    server.quit()

    print("✅ Email sent successfully!")

except Exception as e:
    print(f"❌ Error: {e}")
```