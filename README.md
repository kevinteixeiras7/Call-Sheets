# Call Sheets

Seventy7 London call sheets, filled automatically from WorkBook.

Website: https://kevinteixeiras7.github.io/Call-Sheets/ (GitHub Pages serves `public/`).
API: Firebase function `callSheetApi` (codebase `call-sheets`, `europe-west2`) in the existing `seventy7-daily-schedule-prod` project, so it reuses Google sign-in, the WorkBook token secret and the resource roster. It is a separate site and deploys separately; Daily Schedule is not changed.

## Where each field comes from

| Call sheet field | Source |
| --- | --- |
| Shoot title, job number, client heading | WorkBook job (`JobName`, `Id`, `CustomerName`) |
| Client logo, top right | `public/logos.js`, matched on the client's name in WorkBook (see below) |
| Date | The day chosen |
| Crew (photographer, stylist, HMU, assistant, art director, video) | WorkBook bookings that day on the job's tasks, role from the task name |
| Talent | WorkBook bookings on talent/model tasks, otherwise "No talent booked" |
| Crew call / talent call / client call | Earliest booked task start time in WorkBook, otherwise `defaultCall` in `public/settings.js` |
| Contact line and Production row | Job project manager (`ResponsibleId`) phone and email from `/resource/{id}` |
| Client Services row | Job account manager (`JobResponsibleId`) |
| Client contact | Job contact (`ContactId`) name, title, phone, email |
| Studio and set | Daily Schedule's room placement for the job (read only), including manual moves |
| Seventy7 Studio Assistant | Daily Schedule assistant override, otherwise the assistant rota |
| Location address, nearest police, lunch time, schedule template | `public/settings.js` |
| Schedule times | Template moved to the crew call time; stills days without talent use the shorter template |
| Catering | "all" when talent is booked, otherwise "crew" |

Everything stays editable. Edits save automatically to the database (`callSheets/drafts`) so they follow you between computers. "Reset to WorkBook" refills a sheet; a notice appears when WorkBook or the room changes after a sheet was edited.

## Lists and sending

- The job and date lists cover today and the next seven days (two weeks until 28 December 2026, while testing: `daysAhead` in functions/workbook.mjs). When WorkBook has no shoots in that time, the page says so.
- **Open in Outlook** opens a new message in the Outlook app (`ms-outlook://`), addressed to everyone on the sheet except the producer, with a link that downloads the Word call sheet. The link stays the same for a sheet and stops working 45 days after the shoot. "Use your default email app" does the same through `mailto:`.

## Client logos

- Built-in logos are PNGs in `public/assets/logos/`, listed in `public/logos.js`. To add one, crop the picture to the artwork, save it there as a PNG with a clear or white background, and add a line to `LOGOS` with its size in pixels. Raise the `?v=` on the `logos.js` import in `app.js` and on `app.js` in `index.html`.
- `docx.js` sizes every logo to the same visual area, inside the header space of the Word template, so wide and square logos look balanced.
- When a client has no logo, the sheet shows "Add client logo". A picture added there is saved with that sheet and remembered in that browser for the client's next sheets.

## Setup (once)

1. Create a GitHub repository `Call-Sheets`, push this folder, and turn on Pages with "GitHub Actions" as the source.
2. Deploy the API: `npm ci --prefix functions` then `firebase deploy --only functions:call-sheets --project seventy7-daily-schedule-prod`.

## Checks

`node --test test/*.test.mjs` runs the WorkBook extraction against a mocked WorkBook.
The extraction uses the same WorkBook calls Daily Schedule already relies on, plus `GET /resource/{Id}` for phone and email. The first live run should be checked against WorkBook for one job: in particular that task start times carry a time of day, and that `ResponsibleId` / `JobResponsibleId` match who you treat as producer and client services.

`scripts/make-template.py` rebuilds `public/assets/call-sheet-template.docx` from the Word template (S7 Call Sheet LDN, December 2026). It stops if a yellow field has been left without a value.
