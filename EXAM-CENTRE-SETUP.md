# Exam Centre Selection and Address Setup

The student chooses their preferred Exam Centre during registration. The selected centre is saved in the existing `Applications` sheet. Students are not asked for the centre address.

## Exam Settings sheet

- A:B remains the existing general settings table, including `Examination Date` in B2.
- D1:E1 contains the centre master table: `Exam Centre` | `Centre Address`.
- `setupProject()` adds these default centre choices if they are missing: Purnia, Araria, Katihar, Kishanganj, Other.
- Add any new centre by entering its name in column D and its address in column E.
- Enter or update addresses later, when the Foundation is ready to release admit cards.

The Vercel registration form loads its centre dropdown dynamically from the centre names in Exam Settings column D. The admit-card backend uses the student's saved centre selection from Applications and looks up its current address in Exam Settings column E. If the address is blank, the admit card will show `--` for Centre Address until the Foundation fills it in.

Address changes are read live on the next admit-card request; no Vercel redeployment is required. Deploy the updated Apps Script as a new Web App version. Keep the existing `GAS_WEB_APP_URL` environment variable unchanged if the deployment URL remains the same.

The old `Exam Centre Management` sheet, if already present from a previous setup, is no longer used for admit-card centre/address assignment and can be left in place or removed manually after backup.
