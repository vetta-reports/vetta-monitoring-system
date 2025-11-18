# How Vetta Works - 100% Automatic Registration

## ✅ NO MANUAL CODE CHANGES NEEDED!

Your Vetta system is **fully automatic**. You never need to add customer phone numbers to the code.

---

## 🎯 How Customer Registration Works

### 1️⃣ Customer Visits Your Website
```
URL: https://your-replit-app.com/register
```

### 2️⃣ Customer Fills Registration Form (One Time)
```
✅ Business Name: "Ada's Fashion Store"
✅ Owner Phone: 2349029054996
✅ WhatsApp Line: 2348028950282
✅ Bank Account: UBA - 1234567890
```

### 3️⃣ System Automatically Saves to Database
```json
{
  "biz_2349029054996": {
    "business_name": "Ada's Fashion Store",
    "owner_phone": "2349029054996",
    "whatsapp_lines": [...],
    "subscription": {
      "plan": "trial",
      "status": "active"
    }
  }
}
```

### 4️⃣ All Messages Sent Automatically Forever
```
✅ Welcome message → Sent immediately
✅ Fraud alerts → Sent when suspicious activity detected
✅ Daily reports → Sent every day at 8 PM
✅ Weekly reports → Sent every Monday at 9 AM
✅ Monthly reports → Sent 1st of month at 9 AM
```

**All messages go to the stored `owner_phone` automatically!**

---

## 📞 Understanding Phone Numbers in the Code

### The ONLY Hardcoded Number (Your Business WhatsApp)
```python
wa = WhatsAppService(
    TWILIO_ACCOUNT_SID,
    TWILIO_AUTH_TOKEN,
    "whatsapp:+2347055635507"  ← This is YOUR company's WhatsApp number
)
```

**This number NEVER changes** because it's YOUR WhatsApp Business number (the sender).

### Customer Numbers (100% Automatic)
```python
# Registration saves customer phone
owner_phone = "2349029054996"  ← From registration form
BUSINESSES[business_id] = {
    "owner_phone": owner_phone  ← Saved to database
}

# All messages use saved phone
wa.send_template(
    to_number=owner_phone,  ← Retrieved from database automatically
    template_name="welcome_alert",
    ...
)
```

---

## 🔄 Complete Workflow Example

### New Customer: "Tunde's Electronics"

**Day 1 - Registration:**
1. Tunde visits `/register`
2. Enters phone: `2348012345678`
3. System saves to database ✅
4. Welcome message sent automatically ✅

**Day 2-30 - Automated Monitoring:**
- Fraud detection: Running 24/7 ✅
- Daily reports: Sent at 8 PM automatically ✅
- Weekly reports: Sent Monday 9 AM automatically ✅

**Day 31 - Subscription Expires:**
- Status changes to "expired"
- Reports stop automatically
- Fraud alerts continue (always active)

**YOU NEVER TOUCHED THE CODE!** 🎉

---

## 💡 Key Points

1. **One-Time Setup:** Customer registers once
2. **Automatic Storage:** Phone saved to `business_data.json`
3. **Automatic Messaging:** All reports sent to stored phone
4. **Zero Maintenance:** No manual intervention needed
5. **Unlimited Customers:** System handles infinite registrations

---

## 🛡️ Security

- Customer phone numbers stored in `business_data.json` (excluded from Git)
- Twilio credentials in environment variables (never in code)
- Database backups created automatically

---

## 📊 For Operators

### To see all customers:
```
Check: business_data.json
```

### To manually send a test message:
```
Visit: /test-template?type=welcome
```

### To trigger reports manually:
```
Visit: /cron/send-reports?api_key=YOUR_KEY&type=daily
```

---

**Your system is production-ready and fully automatic! 🚀**
