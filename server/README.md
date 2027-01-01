# Member login server

Runs as a Google Apps Script attached to the private "Website logins" Google Sheet, on the MMA Google account.
The website (`index.html`) holds no member data. It asks this server.

- **Members:** cell number, then a code by text or call (Twilio Verify). Only numbers on the sheet marked `Yes` get one.
- **Admin:** password plus an authenticator app code.
- **Papers:** sent from the member's own Drive folder by this server, so folders don't need link sharing.

Never put phone numbers, folder links, or keys in this repository. It is public.

## Setup
1. Share the sheet (editor) and the Member Documents folder (viewer) with the MMA account.
2. As the MMA account, open the sheet, then Extensions > Apps Script. Add `Code.gs`, `Setup.html` and `appsscript.json`.
3. Reload the sheet. Use the **MMA logins** menu: *Set up my admin login*, then *Connect Twilio*. *Check the Twilio connection* tells you if the saved key works; it sends no texts.
4. Deploy > New deployment > Web app, run as the MMA account, access Anyone. Put its address in `index.html` as `API`.
5. Finish the go-live checklist kept in the project notes.

Tests: `node --test server/tests/*.test.js`
