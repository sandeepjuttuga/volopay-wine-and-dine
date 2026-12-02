# Volopay Wine & Dine: setup steps

The site has two parts:

- `site/` is the website (six pages). It is published by Netlify or Cloudflare Pages from GitHub.
- `apps-script/Code.gs` is the backend. It lives inside the Google Sheet "Volopay Wine & Dine 2026: Registrations", saves registrations and sends every email from your Volopay Gmail.

## Step 1. Put the script into the Google Sheet (about 10 minutes)

1. Open the Google Sheet "Volopay Wine & Dine 2026: Registrations".
2. Menu: Extensions > Apps Script. A new tab opens with a file called `Code.gs`.
3. Delete everything in that file, paste the full contents of `apps-script/Code.gs`, and click the save icon.
4. In the toolbar, choose the function `setup` from the dropdown and click Run.
5. Google asks for permission. Click Review permissions, choose your Volopay account, then Allow. (If you see "Google hasn't verified this app", click Advanced, then Go to project. This is your own script.)
6. Click Deploy > New deployment. Click the gear next to "Select type" and choose Web app.
   - Description: Wine and Dine API
   - Execute as: Me
   - Who has access: Anyone
7. Click Deploy, then copy the Web app URL. It ends in `/exec`. Send it to Claude, or paste it into `site/assets/app.js` in place of `PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE`.

If you change the script later, use Deploy > Manage deployments > Edit > Version: New version, so the same URL keeps working.

## Step 2. GitHub

1. Create a new private repository, for example `volopay-wine-and-dine`. Leave it empty.
2. Upload the contents of this folder (or give Claude a fine grained token for that one repository with Contents: Read and write, and Claude pushes it).

## Step 3. Hosting (Netlify, about 5 minutes)

1. Sign in to Netlify with GitHub. Add new site > Import an existing project > GitHub > choose the repository.
2. Build command: leave empty. Publish directory: `site` (already set in `netlify.toml`).
3. Deploy. Netlify gives you an address like `volopay-wine-and-dine.netlify.app`. You can rename it under Site configuration.
4. Paste that address into the Settings tab of the Google Sheet, in "Website address" (for example `https://volopay-wine-and-dine.netlify.app`). Emails use it for every link.

Cloudflare Pages works the same way: build command empty, output directory `site`.

## Step 4. Fill the Settings tab

Required before launch: Sender name, Reply to email, Website address.
Required before 8 December: Venue name, Venue address, Map link, Parking notes, Contact name, Contact phone.
Required before 12 December: Feedback form link.

Also replace `[VOLOPAY_PRIVACY_POLICY_URL]` and `[PRIVACY_CONTACT_EMAIL]` in `site/privacy.html`.

## Step 5. Test before launch

1. In Apps Script, choose `sendTestEmailsToMe` and click Run. You receive all seven emails, with test details, to check wording and layout.
2. Register on the live site with your own email, invite a colleague, and change your Status to Approved in the Guests tab. Check that the confirmation email arrives with the calendar invite.
3. Delete the test rows from Guests, Invites and Email log before sending real invites.

## Admin page

Go to `/admin.html` on the live site (for example `https://volopay-wine-and-dine.netlify.app/admin.html`).
Set the password first: type it in the "Admin password" row of the Settings tab (at least 8 characters). Share it only with the events team.
The admin page shows live counts, lets you Approve, Waitlist or Decline with one click (Approve sends the confirmation email), add notes, and export a CSV. After 10 wrong passwords it locks for 10 minutes.

## Running the event

- Approve a guest: change Status to Approved in the Guests tab. The confirmation email and calendar invite go out within seconds.
- Waitlist or decline: choose Waitlist or Declined. No email is sent for these.
- If a confirmation fails to send, run `sendMissingConfirmations` in Apps Script.
- Close registrations: untick "Registrations open" in Settings.
- Stop all scheduled emails: untick "Send scheduled emails" in Settings.
- The Summary tab shows live counts for seats, food, drinks, reconfirmations and invites.

Scheduled emails run on their own, to Approved guests who have not said they can't come:

| Date | Email | From |
|---|---|---|
| 8 Dec | Venue details | 10 AM |
| 9 Dec | Reconfirmation with Yes and No buttons | 10 AM |
| 11 Dec | Day of reminder | 10 AM |
| 12 Dec | Thank you and feedback | 11 AM |

The venue and day of emails are skipped, and logged in the Email log tab, if Venue name is empty in Settings.

## Security notes

- The admin password lives in Settings!B21 and must be at least 12 characters. Use a long passphrase, not the company name.
- Admin sign in gives a 6 hour session token; the password is never stored in the browser.
- Invites from guests whose seat is not yet confirmed are held as "Queued" and sent automatically when the guest is approved.
- Registrations are limited to 40 every 10 minutes, and each guest can try 8 invites an hour, to stop the form being used to send mass email.
- Emails are sent with MailApp, which only needs permission to send email (not read your inbox).
- When the script changes, publish with Deploy > Manage deployments > edit > New version, and archive every older deployment.
