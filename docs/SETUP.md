# Setup Guide

This guide explains how to run `yt-drive` on Windows PowerShell.

## 1. Create a Virtual Environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

## 2. Install Python Dependencies

Install FFmpeg first. The script needs it to merge video and audio streams into one MP4 file.

Check that PowerShell can find it:

```powershell
ffmpeg -version
```

Then install Python dependencies:

```powershell
pip install -r requirements.txt
```

## 3. Prepare `videos.txt`

Create a file named `videos.txt` in the project root.

Each line must use this format:

```text
https://www.youtube.com/watch?v=VIDEO_ID>>>filename_without_extension
```

Example:

```text
https://www.youtube.com/watch?v=dQw4w9WgXcQ>>>example-video-name
```

Blank lines and lines beginning with `#` are skipped.

## 4. Configure YouTube Cookies

If a video needs login access, export your browser cookies for YouTube and save them as:

```text
cookies.txt
```

Keep this file private. It is ignored by Git.

## 5. Configure rclone

Install `rclone`, then configure a Google Drive remote:

```powershell
rclone config
```

The script currently expects this remote name:

```text
gdrive2
```

The upload destination inside that remote is:

```text
study/videos
```

To change either value, edit these constants near the top of `script.py`:

```python
RCLONE_REMOTE = "gdrive2"
DRIVE_FOLDER  = "study/videos"
```

If `rclone.exe` is not at the path hardcoded in `script.py`, set `RCLONE_PATH` before running:

```powershell
$env:RCLONE_PATH = "C:\path\to\rclone.exe"
python script.py
```

## 6. Run the Script

```powershell
python script.py
```

The script will:

1. Create `downloads/` if needed.
2. Read video tasks from `videos.txt`.
3. Skip videos already recorded in `state.json`.
4. Download videos using `yt-dlp`.
5. Update logs and `video_log.xlsx`.
6. Move completed downloads to Google Drive with `rclone`.

When best video and best audio are downloaded separately, `yt-dlp` uses FFmpeg to merge them into the final MP4.

## Runtime Files

These files are generated locally and ignored by Git:

```text
cookies.txt
state.json
videos.txt
downloads/
downloaded_log.txt
failed_log.txt
run.log
video_log.xlsx
```

Do not publish them unless you intentionally want to share that data.
