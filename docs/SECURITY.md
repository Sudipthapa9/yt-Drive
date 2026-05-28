# Security Notes

This project works with local account cookies, download history, and media files. Treat the generated files as private.

## Files That Must Stay Private

The `.gitignore` file is configured to keep these out of Git:

```text
cookies.txt
state.json
videos.txt
downloads/
*.log
*.xlsx
.venv/
.env
.env.*
```

Why they matter:

- `cookies.txt` may allow access to your YouTube session.
- `state.json` stores download history and source URLs.
- `videos.txt` may contain a private playlist or study list.
- `video_log.xlsx` stores names, URLs, statuses, and timestamps.
- `downloads/` contains the downloaded media files.
- Logs can contain paths, URLs, and failure details.

## Before Pushing to GitHub

Run:

```powershell
git status --ignored --short
```

Only source code, documentation, and safe examples should be tracked.

Check tracked files with:

```powershell
git ls-files
```

If a private file is tracked by mistake, stop tracking it while keeping the local copy:

```powershell
git rm --cached path\to\file
```

Then commit the updated `.gitignore`.

## If a Private File Was Already Pushed

Removing it in a later commit does not erase it from Git history. If a sensitive file such as `cookies.txt` was ever pushed:

1. Revoke or rotate the exposed credential if possible.
2. Remove the file from repository history.
3. Force-push the cleaned history only if you understand the impact on collaborators.

For `cookies.txt`, the safest response is to log out of the browser session or regenerate fresh cookies.

## Recommended GitHub Settings

- Keep the repository private if it contains personal automation.
- Enable GitHub secret scanning if available.
- Review every file listed by `git status` before committing.
- Never paste account cookies, rclone config, or API credentials into issues or commits.
