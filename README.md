# Call Sheets

Seventy7 London call sheets, filled automatically from WorkBook.

Website: https://kevinteixeiras7.github.io/Call-Sheets/ (GitHub Pages serves `public/`).
API: Firebase function `callSheetApi` (codebase `call-sheets`, `europe-west2`) in the existing `seventy7-daily-schedule-prod` project, so it reuses Google sign-in, the WorkBook token secret and the resource roster. It is a separate site and deploys separately; Daily Schedule is not changed.

## Where each field comes from

| Call sheet field | Source |
| --- | --- |
| Shoot title, job number, client heading | WorkBook job (`JobName`, `Id`, `CustomerName`) |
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

- The job and date lists cover today and the next seven days only.
- **Open in Outlook** saves a draft email (.eml) with the Word call sheet attached and the subject filled in. Opening it in desktop Outlook gives a new message; add the recipients there.

## Setup (once)

1. Create a GitHub repository `Call-Sheets`, push this folder, and turn on Pages with "GitHub Actions" as the source.
2. Deploy the API: `npm ci --prefix functions` then `firebase deploy --only functions:call-sheets --project seventy7-daily-schedule-prod`.
3. Fill `public/settings.js` (nearest police station).

## Checks

`node --test test/*.test.mjs` runs the WorkBook extraction against a mocked WorkBook.
The extraction uses the same WorkBook calls Daily Schedule already relies on, plus `GET /resource/{Id}` for phone and email. The first live run should be checked against WorkBook for one job: in particular that task start times carry a time of day, and that `ResponsibleId` / `JobResponsibleId` match who you treat as producer and client services.

`scripts/make-template.py` rebuilds `public/assets/call-sheet-template.docx` from a new version of the Word template.
