# Rehearsal reminders – one-time setup

Runs in your Google account (free). Subscriber emails stay in a Google Sheet there, never in this repo.

1. On a computer, open https://script.google.com → **New project**. Name it `LTBR reminders`.
2. Delete what's in `Code.gs` and paste the whole of `reminders/Code.gs` from this repo. Save.
3. On the left, **Services (+)** → **Google Calendar API** → **Add**.
4. At the top, pick the function `setup` → **Run** → approve the permissions (Google warns "unverified app" because it's your own script: Advanced → Go to LTBR reminders).
   This creates the calendar "LTBR – חזרות", the sheet "LTBR – מנויים לתזכורות", the hourly sync and the 18:00 daily reminder.
5. **Deploy → New deployment** → type **Web app** → Execute as: **Me**, Who has access: **Anyone** → **Deploy**. Copy the URL ending in `/exec`.
6. Put that URL in `index.html` (`const REMIND_URL='…'`). The 🔔 button then appears on the site.

Changing the script later: edit, then **Deploy → Manage deployments → ✎ → Version: New version → Deploy** (the URL stays the same).

To remove someone: in the sheet set their `status` to `off` (the next hourly sync cancels their invites).
