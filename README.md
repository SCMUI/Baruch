# Baruch — SCM UI reporting

React / Next.js static frontend with a Google Apps Script backend. The frontend can be deployed on Cloudflare Pages free tier; Google Apps Script handles Google Workspace actions and Sheets is the operational record store. SCM UI should own both GitHub and Google assets.

## Local UI

```sh
npm install
npm run dev
```

## Free hosting plan

Deploy this static export to Cloudflare Pages using the SCM UI GitHub repository, build command `npm run build`, output directory `out`. Configure a custom domain only if SCM UI already has one; domain registration is usually paid. Add environment configuration for the Apps Script endpoint before enabling live data.

## Data and integrations

The current screen is a UI prototype. Do not treat its sample data as real SCM UI records. The Apps Script backend is a separate deployable project under `apps-script/`; configure it from the SCM UI owned account, with Google Sheets as source of truth and Drive retaining generated report documents. Configure Forms and templates in Script Properties. Never commit OAuth tokens, private rosters, sheet IDs, or personal contact information.

## SCM UI reporting defaults

- Weekly unit reports are due Tuesday at 11:59 PM (Africa/Lagos).
- Weekly reminders are scheduled Thursday and Monday at 9:00 PM (Africa/Lagos), skipping contacts marked submitted for the active reporting cycle.
- Other report requests and committee reporting schedules are admin-configured.
- Store both Drive folder IDs in the private Apps Script properties/settings during setup; do not commit them to the repository.

Before activating reminder triggers, complete the Contacts sheet with verified current-tenure email addresses. The supplied roster contains incomplete names and email addresses, so it is not imported as an active mailing list. The current reminder backend is a foundation: weekly cycle IDs need to be assigned consistently when form submissions are connected, and per-request reminder dates need their worker added before those mailings are live.

## Create the weekly Google Form

From the Apps Script project signed in to SCM UI's Google account, run `createWeeklyUnitReportForm()` once and authorize its Google Forms/Sheets access. It creates a new form based on the sample report and logs both public and edit URLs. This session cannot create the form inside the SCM UI account because that requires an authenticated session there. Confirm the new form's wording and ownership before distributing its public URL.

The predecessor SmartReport Generator workflow is credited in the report experience as `Report system by @jesutoniaderibigbe`. Its original files in Downloads were not changed. Baruch adapts its form-submit → formatted Google Doc → PDF → email → Drive archive flow.
