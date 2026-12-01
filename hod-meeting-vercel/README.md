# HOD Meeting Automation (Vercel)

Emails every HOD who misses the daily 10:45 AM Google Meet HOD meeting.

- `api/cron.js`: daily run (Vercel Cron, see `vercel.json`, Mon–Sat 06:15 UTC = 11:45 IST)
- `api/run.js`: dashboard preview (`dryRun`) or manual run
- `api/setup.js`: creates the tabs in the Google Sheet
- `api/status.js`: dashboard status
- `api/auth/start.js` and `api/auth/callback.js`: one-time Google connection (gets the refresh token)
- `lib/check.js`: attendance logic. `lib/google.js`: Meet / Sheets / Gmail via REST (no packages)
- `public/index.html`: dashboard. `public/privacy.html`: privacy policy for the Google consent screen

Environment variables: see `.env.example`.
Full beginner setup: `SETUP GUIDE - Vercel version.html` in the parent folder.

Test the logic locally: `npm test`
