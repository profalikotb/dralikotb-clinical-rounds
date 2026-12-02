# Dr Ali Kotb · Clinical Examination and Rounds

Fixed link for residents: **https://dralikotb-clinical-rounds.vercel.app**

It forwards to the Google Apps Script web app. Residents keep this link; only the target changes.

## Changing the target (rarely needed)
1. Open `vercel.json` on GitHub → pencil icon.
2. Replace the `script.google.com/.../exec` URL in the `redirects` entry.
3. Also replace it in `index.html` (fallback page, 3 places).
4. Commit to `main`. Vercel redeploys in ~20 s.

## Upgrading the app itself — keeps the same /exec URL
Apps Script → Deploy → Manage deployments → ✏️ Edit → Version: **New version** → Deploy.
Do **not** use "New deployment": that creates a new /exec URL and you would have to update this repo.
