# yt-drive

Download YouTube videos with `yt-dlp`, keep a local progress log, and move completed files to Google Drive with `rclone`.

This project is built for batch downloads from a simple `videos.txt` queue. It tracks completed and failed items locally so repeated runs skip videos that already finished.

## Features

- Batch download YouTube videos from a text file
- Uses `yt-dlp` for best available MP4 output
- Supports YouTube cookies through a local `cookies.txt` file
- Retries failed downloads automatically
- Logs results to plain-text logs and an Excel workbook
- Persists state in `state.json` so completed videos are skipped later
- Uploads completed downloads to a configured Google Drive remote using `rclone move`

## Repository Contents

```text
script.py                  Main downloader and uploader script
requirements.txt           Python dependencies
examples/videos.example.txt Example input file format
docs/SETUP.md              Detailed setup instructions
docs/SECURITY.md           Notes about private files and Git safety
docs/TROUBLESHOOTING.md    Common fixes for setup and runtime issues
```

Runtime files such as cookies, logs, downloads, Excel reports, and local state are intentionally ignored by Git.

## Quick Start

1. Install Python 3.10 or newer.
2. Install FFmpeg and make sure `ffmpeg` is available from PowerShell:

   ```powershell
   ffmpeg -version
   ```

3. Install Python dependencies:

   ```powershell
   pip install -r requirements.txt
   ```

4. Install and configure `rclone` with a Google Drive remote.
5. Create a local `videos.txt` file:

   ```text
   https://www.youtube.com/watch?v=VIDEO_ID>>>My video name
   ```

6. Optional: export YouTube cookies to `cookies.txt` if the videos require login.
7. Run:

   ```powershell
   python script.py
   ```

For full setup instructions, see [docs/SETUP.md](docs/SETUP.md).
If something fails, see [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md).

## Configuration

The main settings are currently defined near the top of `script.py`:

```python
DOWNLOAD_FOLDER = Path("downloads")
DRIVE_FOLDER    = "study/videos"
RCLONE_REMOTE   = "gdrive2"
INPUT_FILE      = Path("videos.txt")
```

You can also override the `rclone` executable path with the `RCLONE_PATH` environment variable.

## Input Format

Each non-empty line in `videos.txt` must use:

```text
youtube_url>>>filename_without_extension
```

Lines starting with `#` are ignored.

## Privacy Notice

Do not commit these files:

- `cookies.txt`
- `state.json`
- `videos.txt`
- `downloads/`
- `*.log`
- `*.xlsx`

These may contain account cookies, personal video lists, download history, or local machine details. See [docs/SECURITY.md](docs/SECURITY.md).

## Notes

FFmpeg is required because the script asks `yt-dlp` to download best video and best audio separately, then merge them into a final MP4 file.

Use this project responsibly and only download content you have the right to access and store. Respect YouTube's terms, copyright rules, and the policies of any account or organization involved.
