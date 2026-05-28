# Troubleshooting

Common issues and quick fixes for `yt-drive`.

## `Input file not found: videos.txt`

Create `videos.txt` in the project root.

Use this format:

```text
https://www.youtube.com/watch?v=VIDEO_ID>>>filename_without_extension
```

You can copy the structure from:

```text
examples/videos.example.txt
```

## A Video Requires Login

Export YouTube cookies from your browser and save them as:

```text
cookies.txt
```

Make sure the cookies are current. If downloads suddenly stop working, refresh the cookie export.

## Downloads Work But Upload Fails

Check that `rclone` is installed:

```powershell
rclone version
```

Check that the expected remote exists:

```powershell
rclone listremotes
```

The script expects:

```text
gdrive2
```

If your remote has a different name, edit `RCLONE_REMOTE` in `script.py`.

## Download Finishes But Merge Fails

The script uses `yt-dlp` with separate best video and best audio streams:

```text
bestvideo[ext=mp4]+bestaudio[ext=m4a]
```

That requires FFmpeg to merge the streams into a final MP4.

Check FFmpeg:

```powershell
ffmpeg -version
```

If PowerShell cannot find it, install FFmpeg and add its `bin` folder to your PATH.

## `rclone not found`

Set the path manually before running:

```powershell
$env:RCLONE_PATH = "C:\path\to\rclone.exe"
python script.py
```

## Videos Are Being Skipped

The script skips names already recorded in `state.json`.

To retry a specific video, remove that entry from `state.json`.

To start over completely, move or delete `state.json`, then run the script again.

## Filename Problems

The script sanitizes filenames for Windows by replacing unsafe characters with underscores. If two entries end up with the same cleaned name, rename one of them in `videos.txt`.

## Large Downloads Are Slow

The script uses:

```python
MAX_WORKERS = 6
```

Lower this if your network or computer becomes unstable. Increase it carefully if your connection can handle more parallel downloads.

## Git Shows Private Files As Ignored

That is expected. Check ignored files with:

```powershell
git status --ignored --short
```

Files like `cookies.txt`, `videos.txt`, logs, Excel files, and `downloads/` should remain ignored.
