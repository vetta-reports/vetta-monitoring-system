# Vetta WhatsApp Business Management System - V6.1

## Overview

Vetta is a WhatsApp-based business management platform that enables businesses to onboard staff, track orders, manage payments through a wallet system, and receive automated reports. The system integrates with WhatsApp via Twilio's API to provide conversational interfaces for business operations including staff onboarding, account verification, payment processing, order tracking, and comprehensive reporting with Excel attachments.

## Recent Changes (V6.1 - November 2025)

### Major Features Added (V6.1)
1. **Updated Template SIDs** - Configured with Meta-approved template content SIDs:
   - TEMPLATE_WELCOME: HXbeb61228a9188f6f31128410a94923fc (vetta_welcome_alert)
   - TEMPLATE_FRAUD_ALERT: HXec45841027b47201dfe6af41cdc007b9 (vetta_fraud_alert_v2)
   - TEMPLATE_DAILY_REPORT: HX9ed4aa0d6fa67f0955d2d8fdbda96c65 (vetta_daily_report)

2. **Optional Staff Names** - Staff name field is now fully optional in registration and management
   - Users can operate the platform themselves without staff
   - Defaults to 'Staff' if left empty
   - Works in both registration form and "Add New Line" form

3. **Improved String Handling** - Enhanced template message function with explicit string conversion for all variables

4. **Updated Report Template Variables** - Aligned with new Meta-approved template format:
   - Business name, Date/Period, Messages, Customers, Alerts, Payments, Status

### Technical Improvements (V6.1)
- **Official Twilio SDK** - Migrated from requests library to official Twilio Python SDK for better reliability and error handling
- **Explicit String Conversion** - All template variables converted to strings: `{str(k): str(v) for k, v in variables.items()}`
- **Payment Tracking in Reports** - Weekly/monthly reports now include payments_verified aggregation
- **Improved Status Messages** - Consistent format: "✅ All clear - no suspicious activity" or "⚠️ X security alerts detected"
- **Template Variable Mapping** - Simplified to 7 variables for daily/weekly/monthly consistency
- **Default Staff Handling** - `line.get('staff_name', 'Staff')` ensures graceful fallback

### Previous Features (V6.0)
1. **FULLY AUTOMATED Reporting System** - Zero manual input required, 100% automated
   - Daily reports: Auto-sent at 8:00 PM every day
   - Weekly reports: Auto-sent Monday 9:00 AM
   - Monthly reports: Auto-sent 1st of month 9:00 AM
   
2. **APScheduler Integration** - Background scheduler with 3 cron jobs for reliable automatic delivery

3. **External Cron Endpoint** - `/cron/send-reports` for external triggering (backup/testing)

4. **Template-Based Messaging** - All communications use Meta-approved WhatsApp templates via Twilio

5. **Subscription Enforcement** - Reports only sent to trial/active subscriptions

6. **Keep-Alive System** - Background thread pings app every 5 minutes to prevent sleeping

7. **APScheduler BackgroundScheduler** - Runs 3 scheduled jobs (daily 8PM, weekly Mon 9AM, monthly 1st 9AM)

8. **Thread-Safe Reporting** - All report functions use data_lock for concurrent safety

9. **Automated Timestamp Tracking** - business['automation'] field tracks last_daily/weekly/monthly_report

10. **Subscription Tuple Handling** - Fixed critical bug: properly unpacks (bool, str) from check_subscription()

11. **Metrics aggregation** across all business lines (current snapshot-based)

## User Preferences

Preferred communication style: Simple, everyday language.

## System Architecture

### Application Framework
**Technology:** Python Flask web application  
**Rationale:** Flask provides a lightweight, flexible framework suitable for webhook-based integrations and rapid development. The application is designed to run on Replit's hosting platform with minimal configuration.

**Key Design Decisions:**
- RESTful webhook endpoints for receiving WhatsApp messages via Twilio
- Stateless request handling with persistent JSON-based storage
- Thread-safe operations using locks for concurrent message handling
- Comprehensive error logging to file system for debugging

### Data Persistence Layer
**Primary Storage:** JSON file-based system (`business_data.json`)  
**Backup Strategy:** Timestamped backup files in dedicated `backups/` directory  
**Additional Storage:** Metrics history tracking (`metrics_history.json`)

**Rationale:** File-based JSON storage provides simplicity and portability on Replit without requiring database infrastructure. While not suitable for high-concurrency scenarios, it matches the expected low-to-medium transaction volume for small business operations.

**Trade-offs:**
- Pros: Simple deployment, human-readable data, easy debugging, version control friendly
- Cons: Limited scalability, potential race conditions (mitigated with threading locks), no complex query capabilities
- Alternative considered: PostgreSQL/SQLite (rejected for v1.0 to minimize deployment complexity)

### Business Logic Architecture

**Core Domain Models:**
1. **Business Entity** - Contains business metadata, staff information, approved payment accounts
2. **Wallet System** - Payment tracking with balance management and transaction history
3. **Onboarding Flow** - Multi-step conversational workflow for staff registration
4. **Order Tracking** - (Planned feature based on code structure)

**State Management:**
- In-memory conversation state tracking using Python dictionaries
- Conversation context maintained per WhatsApp number
- Regex-based message parsing for command extraction

### Authentication & Authorization
**Admin Access:** API key-based authentication for administrative endpoints  
**Business Verification:** WhatsApp number-based identity with phone number verification  
**Staff Authorization:** Account approval system linking staff WhatsApp to business owner's phone

**Security Considerations:**
- Environment variable-based secret management (Replit Secrets)
- Webhook verification token for incoming message validation
- Phone number sanitization and validation

### Messaging Infrastructure
**Provider:** Twilio WhatsApp Business API  
**Architecture Pattern:** Webhook-driven event processing

**Message Flow:**
1. User sends WhatsApp message → Twilio receives
2. Twilio POSTs to Flask webhook endpoint
3. Application processes message, updates state
4. Application sends response via Twilio API
5. Optional: External webhook notification to Google Sheets

**Design Choice Rationale:** Twilio provides enterprise-grade reliability for WhatsApp messaging with simpler integration compared to direct Meta WhatsApp Business API (which requires business verification and more complex setup).

### Reporting & Notifications
**Email Reports:** SMTP-based email delivery (Gmail SMTP)  
**WhatsApp Alerts:** Real-time notifications via Twilio API  
**Report Types:** Daily summaries, payment confirmations, system alerts

### Automatic Scheduled Reports (V5.0)
**Architecture:** Hybrid scheduling system for reliable zero-input automation  
**Primary Trigger:** External cron endpoint `/cron/send-reports?api_key=XXX`  
**Secondary Trigger:** APScheduler (optional, for Always On deployments)

**Design Principles:**
- **Timestamp-Based Idempotency:** Each business tracks `last_report_sent` for daily/weekly/monthly
- **Zero-Metrics Bug Fix:** Reports read from METRICS_HISTORY archive, not live metrics (avoids reading zeros after reset)
- **Snapshot-Before-Reset Pattern:** `reset_metrics_if_needed()` captures pre-reset data for first-run scenarios
- **Webhook Protection:** No expensive I/O operations in webhook path (prevents 500 errors to Twilio)
- **Full Transaction Locking:** Cron endpoint uses `data_lock` for concurrent safety

**Report Scheduling Logic:**
- Daily: Sent when `last_daily_sent` < today (reports yesterday's metrics)
- Weekly: Sent when ≥7 days since last send
- Monthly: Sent when ≥30 days since last send

**APScheduler Jobs (Optional):**
- Daily: 8:00 PM every day
- Weekly: Monday 9:00 AM
- Monthly: 1st of month 9:00 AM
- Enable with: `ENABLE_SCHEDULER=true` environment variable

**Implementation Details:**
- Cron endpoint returns HTTP 200 (success) or 207 (partial failures)
- All report types enabled by default (`auto_send: True`)
- Reports respect subscription status (only active subscriptions)
- Per-business error tracking with detailed failure reporting
- Archive-first reading ensures historical data accuracy

### Error Handling & Resilience
**Logging Strategy:** File-based error logging (`vetta_errors.log`)  
**Data Recovery:** Automatic backup creation before modifications  
**Graceful Degradation:** Try-except blocks with fallback responses for API failures

## External Dependencies

### Third-Party Services
1. **Twilio WhatsApp Business API**
   - Purpose: WhatsApp message sending/receiving
   - Configuration: Account SID, Auth Token, WhatsApp Number (via environment variables)
   - Critical dependency for core functionality

2. **Google Sheets Webhook** (Optional)
   - Purpose: External data synchronization
   - Configuration: Webhook URL (via `SHEET_WEBHOOK_URL` environment variable)
   - Used for order/business data export to spreadsheets

3. **Gmail SMTP Server**
   - Purpose: Email report delivery with Excel attachments
   - Configuration: Sender email and app-specific password (via environment variables)
   - Used for email-based report delivery option

### Python Package Dependencies
- **Flask 2.3.0** - Web framework for webhook endpoints
- **requests 2.31.0** - HTTP client for external API calls (Twilio, Google Sheets)
- **openpyxl 3.1.5** - Excel file generation with formatting for email reports
- **APScheduler 3.10.4** - Background job scheduling for automatic reports (optional)
- **gunicorn 21.2.0** - Production WSGI server for deployment

### Environment Configuration
Required secrets (configured via Replit Secrets):
- `TWILIO_ACCOUNT_SID` - Twilio account identifier
- `TWILIO_AUTH_TOKEN` - Twilio API authentication
- `TWILIO_WHATSAPP_NUMBER` - Registered WhatsApp business number
- `SENDER_EMAIL` - Gmail address for sending email reports (vetta.reports@gmail.com)
- `SENDER_PASSWORD` - Gmail app-specific password for SMTP authentication
- `ADMIN_PHONE` - System administrator WhatsApp number
- `SHEET_WEBHOOK_URL` - Google Sheets integration endpoint (optional)
- `ADMIN_API_KEY` - Authentication for administrative API endpoints

### Platform Dependencies
**Hosting Platform:** Replit  
**File System Requirements:** Write access for JSON data files and backups  
**Network Requirements:** Outbound HTTPS for Twilio API, Gmail SMTP, Google Sheets webhook