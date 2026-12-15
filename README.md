# Student Form

Use Node.js 22.12 or newer. Run `npm ci`, then `npm start` to open the desktop app.
Run `npm test` to check the export flow with local fixtures and `npm run build` to
package the Windows x64 app under `dist/`.

Set `GOOGLE_APPLICATION_CREDENTIALS` to the absolute path of a service-account JSON
file stored outside the repository. Share the Google Sheet and Drive attachments
with that account. Revoke the service-account key previously committed to this repository.

Each run creates a separate folder inside `Документы/Факультеты` and keeps
earlier exports. The app reads the first tab of the spreadsheet.
