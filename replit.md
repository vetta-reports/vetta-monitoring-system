# Vetta WhatsApp Business Management System - V5.0

## Overview

Vetta is a WhatsApp-based business management platform that enables businesses to onboard staff, track orders, manage payments through a wallet system, and receive automated reports. The system integrates with WhatsApp via Twilio's API to provide conversational interfaces for business operations including staff onboarding, account verification, payment processing, order tracking, and comprehensive reporting with Excel attachments.

## Recent Changes (V5.0 - November 2025)

### Major Features Added
1. **Email Reporting with Excel Attachments** - Automated Excel report generation with professional formatting, sent via email
2. **Weekly & Monthly Reports** - Aggregated reports covering 7-day and 30-day periods with customer de-duplication
3. **Flexible Report Delivery** - Businesses can choose WhatsApp, Email, or Both for report delivery
4. **Subscription Management** - Trial/Active/Grace/Expired status tracking with expiry enforcement
5. **Enhanced Commands** - New commands: #weekly, #monthly, #subscription, #settings

### Technical Improvements
- Migrated from 360dialog to Twilio WhatsApp API for improved reliability
- Added openpyxl for Excel workbook generation with formatting
- Implemented metrics aggregation across date ranges
- Added business-level report preferences and subscription data structures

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