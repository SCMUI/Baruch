# Baruch - SCM UI reporting

Baruch is a React / Next.js static frontend hosted on Cloudflare Pages. A Google Apps Script web app in the SCM UI Google account provides authenticated administration, report tracking, contact management, and email reminders. Sheets store metadata and links; report documents stay in SCM UI Drive.

## Live site

- Reporting portal: https://baruch-qgw.pages.dev/
- Admin workspace: https://baruch-qgw.pages.dev/admin/ (approved SCM UI admins only)

## Admin actions

- Google sign-in and admin allow-list verification.
- Create, update, close, delete, and manually remind report requests.
- Set request deadlines and reminder dates; hourly Apps Script trigger sends due reminders.
- View report submissions and open their saved links.
- Import a CSV mailing list, add contacts, and pause or activate recipients.
- Add/edit/delete committees and report links.
- Set shared weekly form and Drive folder references.
- Run one-time sheet/trigger initialization from Settings after Apps Script properties are set.

## Public report history

Members can sign in with Google to view their own submissions. Current executives are identified by an active row in the Contacts sheet and see reports for their listed unit, all committee reports, and all one-time reports. Admin emails are maintained separately in the private `BARUCH_ADMIN_EMAILS` Script Property and can see all records. Weekly submissions are recorded by the Google Form submit trigger. The weekly form URL is the existing SCM UI responder link.

## Local development

```sh
npm install
npm run dev
```

## SCM UI account setup

The source is ready for the SCM UI account, but the integrations must be connected from that account before the live admin actions can run.

1. In the SCM UI Google account, create/open a Google Sheet for Baruch's operational records. In Apps Script project settings, add these Script Properties:
   - `BARUCH_SPREADSHEET_ID`: the Sheet ID.
   - `BARUCH_GOOGLE_CLIENT_ID`: the Google OAuth web client ID.
   - `BARUCH_ADMIN_EMAILS`: comma-separated current SCM UI admin Google emails.
   - `BARUCH_WEEKLY_FORM_ID`: the weekly form ID from its edit URL, so Apps Script can install a submission trigger.
2. Deploy `apps-script/Code.js` as a Google Apps Script web app owned by SCM UI. Execute as the SCM account. The endpoint can be publicly reachable because each data action verifies a Google ID token and checks the admin allow-list server-side. Keep script properties private.
3. In Cloudflare Pages project `baruch`, add `BARUCH_APPS_SCRIPT_URL` with the deployed `/exec` URL for both Production and Preview. The frontend gets the public OAuth client ID through the Apps Script config response; no tokens or roster data belong in Git.
4. Configure the Google OAuth client with JavaScript origin `https://baruch-qgw.pages.dev` (and the SCM UI production domain if one is added). Add the current admins as allowed users if the consent screen remains in testing mode.
5. Sign in to `/admin/` as an allowed admin. Open **Settings → Initialize sheets and reminders** once. This creates the operational tabs and hourly reminder trigger. Set the weekly form and Drive folder URLs in Settings and save.
6. Import a CSV with columns `Unit,Name,Email,Phone`. Verify all emails before activating the mailing list. Forms that submit directly to a different response sheet should still use the weekly form ID property so its trigger writes Baruch records.

## Current implementation limits

- PDF roster import is not supported; export or save it as CSV first.
- Sheets and Drive folder IDs stay in Script Properties and Drive links are stored as references. The app does not move uploaded or generated files.
- Do not distribute the reporting portal as an active workflow until the SCM UI owner completes the account setup above and verifies the current roster and form trigger.
- The built-in sample dashboard data has been removed from admin actions; empty data means the connected spreadsheet has no recorded rows yet.

The report workflow is adapted from Jesutoni Aderibigbe's SmartReport Generator and is credited in the UI: report algorithm by `@jesutoniaderibigbe`; report system by `@adeogunoluwakorede`.
