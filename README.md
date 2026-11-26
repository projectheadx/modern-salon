# MODERN SALON — Appointment & Salon Management

Premium dark/gold salon booking system built with GitHub Pages + Google Apps Script + Google Sheets.

## Included
- Public customer booking page
- Service and barber selection
- Live slot lookup, service-duration-aware booking
- Automatic barber assignment (least booked among eligible barbers)
- Booking lock to reduce double-booking races
- Admin PIN login and session token
- Admin appointment list, confirm/cancel/complete/reschedule/reassign
- Barber and service creation
- Payment tracking and collection summary
- Activity logs and customer history tables

## Project structure
```
modern-salon/
  frontend/index.html
  backend/Code.gs
  backend/appsscript.json
  README.md
```

## 1. Create the Google Sheet database
1. Create a new Google Spreadsheet, for example `Modern Salon Database`.
2. Open **Extensions → Apps Script**.
3. Replace the editor contents with `backend/Code.gs`.
4. In **Project Settings**, set timezone to `Asia/Kolkata`.
5. Save, select `setupDatabase` in the function list and click **Run**.
6. Authorize the script. The setup creates all required tabs and demo services/barbers.
7. Open **Project Settings → Script Properties** and change:
   - `ADMIN_PIN` to a unique PIN (do not use the sample PIN)
   - `SALON_PHONE` to the salon WhatsApp number with country code, e.g. `91XXXXXXXXXX`
   - `SALON_NAME`, `OPEN_TIME`, `CLOSE_TIME`, `TIMEZONE` as needed.
8. Edit `Barber_Shifts` to match each barber's actual weekly working days, timings and breaks. `dayOfWeek`: Sunday=0, Monday=1, ... Saturday=6. Use `HH:MM` 24-hour format.
9. Add actual services/prices and barbers. Demo data can be edited or deleted.

## 2. Deploy Apps Script as the backend
1. In Apps Script click **Deploy → New deployment**.
2. Select type **Web app**.
3. Execute as: **Me**.
4. Who has access: **Anyone** (required for a public GitHub Pages booking page).
5. Deploy and copy the `/exec` URL.
6. If you change backend code later, use **Deploy → Manage deployments → Edit → New version → Deploy**.

> Security note: public booking endpoints are intentionally public. Admin operations require a PIN-authenticated random session token. Use a strong PIN and do not share the Apps Script editor. Anyone with the public API URL can attempt bookings; add CAPTCHA/rate limiting or a Cloudflare proxy before high-volume production.

## 3. Connect the frontend
1. Open `frontend/index.html`.
2. Find `const API_URL = "PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE";`
3. Replace the placeholder with the deployed `/exec` URL.
4. Test the page locally or deploy to GitHub Pages.

The frontend sends JSON POST requests (`Content-Type: text/plain`) to the Apps Script web app. Test cross-origin access from the actual GitHub Pages URL after deployment. Some Google account/deployment configurations may redirect or restrict browser CORS. If the browser console reports a CORS error, serve the frontend from Apps Script HTML Service (same-origin) or place a small CORS-enabled proxy/API gateway in front of Apps Script; do not use `no-cors`, because the browser then cannot read API responses.

## 4. Publish on GitHub Pages
1. Create a GitHub repository named `modern-salon`.
2. Upload the contents of `frontend/` to the repository root (or configure Pages to publish `/frontend` if using a branch-based Pages setup).
3. Repository → **Settings → Pages**.
4. Select **Deploy from a branch**, choose `main` and `/root`, then Save.
5. Open the published Pages URL and test a booking.

## 5. Admin usage
- Click **Admin** on the site.
- Sign in with the PIN configured in Script Properties.
- Appointments: confirm, cancel, complete (records payment), reschedule/reassign.
- Barbers: add barber.
- Services: add service.
- Payments: view lifetime collection totals by method.

## 6. Important operational notes
- This is a functional starter release, not a certified POS or high-scale booking platform.
- Payments are tracked manually when an appointment is marked Completed. No payment gateway is connected.
- WhatsApp integration currently opens a pre-filled WhatsApp message after booking. Automated WhatsApp templates/reminders require WhatsApp Business Platform credentials and approved templates.
- SMS/email reminders, customer self-service cancellation/rescheduling, staff-specific logins/roles, advanced reports, GST invoices, exports and CAPTCHA are planned extensions.
- Back up the Google Sheet regularly. Restrict spreadsheet sharing to trusted staff.
- For production, test slot conflicts, barber leave, breaks, timezones, rescheduling and payment reconciliation before taking live bookings.

## Default demo data
The setup script creates sample services and three sample barbers. The initial PIN is `246810`; change it immediately before publishing.
