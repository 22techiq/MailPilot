# MailPilot by McOwino

A deployable starter implementation for a multi-tenant email marketing SaaS.

## Stack
- Frontend: static HTML/CSS/JavaScript (GitHub Pages or Vercel)
- Backend: Google Apps Script Web App
- Data: Google Sheets
- Email delivery: SendGrid (primary); Mailchimp integration can be enabled separately
- Payments: IntaSend (subscription checkout integration point)

## Important deployment notes
1. Create a Google Spreadsheet for MailPilot data.
2. Open Extensions → Apps Script and paste `apps-script/Code.gs`.
3. In Apps Script Project Settings → Script Properties, configure:
   - `SPREADSHEET_ID` = spreadsheet ID
   - `SENDGRID_API_KEY` = SendGrid API key
   - `FROM_EMAIL` = verified sender address
   - `APP_URL` = deployed frontend URL
   - `ADMIN_EMAIL` = your administrator email
   - `INTASEND_PUBLISHABLE_KEY` and `INTASEND_SECRET_KEY` only when enabling billing
4. Run `setupMailPilot` once and authorize it.
5. Deploy Apps Script as a Web App: Execute as **Me**; access **Anyone**.
6. Copy the Web App `/exec` URL into `frontend/app.js` as `API_URL`.
7. Deploy the `frontend` folder to GitHub Pages or Vercel.

## First administrator
Register an account using the email configured in `ADMIN_EMAIL`. The backend assigns the `admin` role to that address. Change this property before deployment.

## Security and production checklist
- Use a verified sender domain in SendGrid and configure SPF, DKIM and DMARC.
- Never put provider secret keys in frontend JavaScript.
- Use double opt-in or another documented consent process appropriate to your jurisdiction.
- Include a working unsubscribe mechanism and suppress unsubscribed/bounced contacts.
- Set sending limits and monitor provider reputation.
- Apps Script + Sheets is suitable for an MVP / modest volume, not high-volume production sending. Move to a dedicated database and queue when usage grows.
- This starter uses hashed passwords and expiring cache-backed sessions. For a public commercial launch, add rate limiting, CAPTCHA, stronger audit controls, transactional email verification, and a dedicated durable session store.

## Included modules
- Registration / login / logout
- Tenant-isolated subscriber records
- Subscriber add and CSV import (frontend parser)
- Campaign drafting and SendGrid send
- Campaign list and basic reporting
- Admin overview
- Provider credentials kept in Script Properties

Mailchimp and IntaSend are integration extensions, not fully activated by default. Their API credentials and account-specific setup are required.
