"""
yt-drive.py  –  Download YouTube videos in best quality → upload to Google Drive
                 Logs every result to video_log.xlsx immediately.

videos.txt format (one per line):
    https://www.youtube.com/watch?v=XXXX>>>filename_without_extension

Requirements:
    pip install yt-dlp openpyxl
"""

import os
import sys
import json
import time
import logging
import subprocess
import threading
from pathlib import Path
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

# ─────────────────────────────────────────────────────────────
# CONFIG  –  edit these as needed
# ─────────────────────────────────────────────────────────────
SEPARATOR       = ">>>"
DOWNLOAD_FOLDER = Path("downloads")
DRIVE_FOLDER    = "study/videos"
RCLONE_REMOTE   = "gdrive2"
INPUT_FILE      = Path("videos.txt")
LOG_FILE        = Path("downloaded_log.txt")
FAILED_FILE     = Path("failed_log.txt")
STATE_FILE      = Path("state.json")
EXCEL_FILE      = Path("video_log.xlsx")

MAX_WORKERS = 6
MAX_RETRIES = 3
RETRY_DELAY = 5

RCLONE_PATH = Path(os.environ.get(
    "RCLONE_PATH",
    r"C:\Users\A C E R\Downloads\rclone-v1.73.5-windows-amd64\rclone.exe"
))

# ─────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("run.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────
# EXCEL  (thread-safe)
# ─────────────────────────────────────────────────────────────
_excel_lock   = threading.Lock()
HEADERS       = ["#", "Video Name", "URL", "Status", "Downloaded At"]
COL_WIDTHS    = [6,   30,           58,    12,        22             ]
STATUS_COLORS = {"success": "CCFFCC", "failed": "FFCCCC"}


def _style_header(cell: object) -> None:
    cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.fill      = PatternFill("solid", start_color="2F4F6F")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border    = Border(
        bottom=Side(style="medium", color="FFFFFF"),
        right=Side(style="thin",   color="FFFFFF"),
    )


def _create_excel_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Video Log"
    ws.append(HEADERS)
    for col, cell in enumerate(ws[1], 1):
        _style_header(cell)
        ws.column_dimensions[get_column_letter(col)].width = COL_WIDTHS[col - 1]
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"
    wb.save(path)
    log.info(f"📊 Created {path}")


def _recover_excel_path(exc: Exception) -> Path:
    backup_path = EXCEL_FILE.with_suffix(
        f"{EXCEL_FILE.suffix}.corrupt-{datetime.now():%Y%m%d%H%M%S}"
    )
    try:
        if EXCEL_FILE.exists():
            EXCEL_FILE.replace(backup_path)
        log.warning(f"⚠ Excel workbook was invalid; recreated it. Backup: {backup_path} ({exc})")
        return EXCEL_FILE
    except PermissionError as lock_error:
        recovered_path = EXCEL_FILE.with_name(f"{EXCEL_FILE.stem}.recovered{EXCEL_FILE.suffix}")
        log.warning(
            f"⚠ Excel workbook is locked by another process; using a fresh recovery file. "
            f"{recovered_path} ({lock_error})"
        )
        return recovered_path


def _load_excel_workbook():
    global EXCEL_FILE

    if not EXCEL_FILE.exists():
        _create_excel_workbook(EXCEL_FILE)
        return load_workbook(EXCEL_FILE)

    try:
        return load_workbook(EXCEL_FILE)
    except (InvalidFileException, KeyError, OSError, ValueError, Exception) as exc:
        EXCEL_FILE = _recover_excel_path(exc)
        _create_excel_workbook(EXCEL_FILE)
        return load_workbook(EXCEL_FILE)


def init_excel() -> None:
    global EXCEL_FILE

    if EXCEL_FILE.exists():
        try:
            load_workbook(EXCEL_FILE)
            return
        except (InvalidFileException, KeyError, OSError, ValueError, Exception) as exc:
            EXCEL_FILE = _recover_excel_path(exc)
    _create_excel_workbook(EXCEL_FILE)


def _refresh_summary(ws: object) -> None:
    last = ws.max_row
    if ws.cell(last, 1).value == "TOTAL":
        ws.delete_rows(last)
        last -= 1
    data_end    = last
    summary_row = data_end + 1
    ws.append([
        "TOTAL", "", "",
        (
            f'=COUNTIF(D2:D{data_end},"Success")'
            f'&" success / "&'
            f'COUNTIF(D2:D{data_end},"Failed")&" failed"'
        ),
        f'=COUNTA(E2:E{data_end})&" videos logged"',
    ])
    for cell in ws[summary_row]:
        cell.font      = Font(bold=True, name="Arial", size=10)
        cell.fill      = PatternFill("solid", start_color="D9E1F2")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def log_to_excel(name: str, url: str, status: str) -> None:
    with _excel_lock:
        wb = _load_excel_workbook()
        ws = wb.active

        last = ws.max_row
        if ws.cell(last, 1).value == "TOTAL":
            ws.delete_rows(last)

        row_num  = ws.max_row + 1
        seq      = row_num - 1
        bg_color = STATUS_COLORS.get(status.lower(), "F2F2F2")
        now      = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        ws.append([seq, name, url, status.capitalize(), now])

        fill   = PatternFill("solid", start_color=bg_color)
        border = Border(
            bottom=Side(style="thin", color="DDDDDD"),
            right=Side(style="thin",  color="DDDDDD"),
        )
        center_cols = {1, 4, 5}
        for col, cell in enumerate(ws[row_num], 1):
            cell.font      = Font(name="Arial", size=10)
            cell.fill      = fill
            cell.border    = border
            cell.alignment = Alignment(
                horizontal="center" if col in center_cols else "left",
                vertical="center",
            )

        _refresh_summary(ws)
        wb.save(EXCEL_FILE)


# ─────────────────────────────────────────────────────────────
# STATE
# ─────────────────────────────────────────────────────────────
def load_state() -> dict:
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            log.warning("state.json is corrupt – starting fresh.")
    return {"downloaded": {}, "failed": {}}


def save_state(state: dict) -> None:
    STATE_FILE.write_text(json.dumps(state, indent=2), encoding="utf-8")


# ─────────────────────────────────────────────────────────────
# INPUT PARSING
# ─────────────────────────────────────────────────────────────
def parse_input(path: Path) -> list:
    """
    Parse videos.txt → list of (url, name) tuples.
    Each line must be:  url>>>name
    Blank lines and lines starting with # are ignored.
    """
    if not path.exists():
        log.error(f"Input file not found: {path}")
        sys.exit(1)

    tasks      = []
    seen_names = set()

    for i, raw in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        line = raw.strip()
        if not line or line.startswith("#"):
            continue

        if SEPARATOR not in line:
            log.warning(f"Line {i} skipped (expected url>>>name): {raw!r}")
            continue

        url, _, name = line.partition(SEPARATOR)
        url  = url.strip()
        name = name.strip()

        if not url or not name:
            log.warning(f"Line {i} skipped (empty field): {raw!r}")
            continue

        if name in seen_names:
            log.warning(f"Line {i} duplicate name '{name}' – skipping.")
            continue

        seen_names.add(name)
        tasks.append((url, name))

    return tasks


# ─────────────────────────────────────────────────────────────
# DOWNLOAD
# ─────────────────────────────────────────────────────────────
def _safe_name(name: str) -> str:
    """Build a Windows-safe filename from a YouTube title."""
    cleaned = []
    for c in name:
        if c.isalnum() or c in " ._-()":
            cleaned.append(c)
        else:
            cleaned.append("_")

    safe = "".join(cleaned).strip()
    if not safe:
        safe = "video"

    # Keep the filename below common Windows path limits while preserving the title.
    max_name_length = 180
    if len(safe) > max_name_length:
        safe = safe[: max_name_length].rstrip(" ._")

    return safe


def download_video(url: str, name: str) -> tuple:
    output_template = str(DOWNLOAD_FOLDER / f"{_safe_name(name)}.%(ext)s")

    cmd = [
        sys.executable, "-m", "yt_dlp",
        "--no-playlist",
        "--no-colors",
        "--no-update",
        "--retries",              "3",
        "--fragment-retries",     "3",
        "--concurrent-fragments", "8",
        "--cookies",              "cookies.txt",   # ✅ YouTube login cookies
        "--remote-components",    "ejs:github",    # ✅ JS challenge solver
        "-f", "bestvideo[ext=mp4]+bestaudio[ext=m4a]/bestvideo+bestaudio/best",
        "--merge-output-format",  "mp4",
        "-o", output_template,
        url,
    ]

    for attempt in range(1, MAX_RETRIES + 1):
        log.info(f"⬇  [{attempt}/{MAX_RETRIES}] {name}")
        try:
            result = subprocess.run(
                cmd, capture_output=True, text=True, timeout=1800,
            )
            if result.returncode == 0:
                log.info(f"✅ Done: {name}")
                return ("success", url, name)

            log.warning(
                f"⚠  Attempt {attempt} failed for '{name}' "
                f"(exit {result.returncode}):\n{result.stderr[-500:]}"
            )
        except subprocess.TimeoutExpired:
            log.warning(f"⚠  Attempt {attempt} timed out: {name}")
        except Exception as exc:
            log.warning(f"⚠  Attempt {attempt} error for '{name}': {exc}")

        if attempt < MAX_RETRIES:
            log.info(f"   Retrying in {RETRY_DELAY}s …")
            time.sleep(RETRY_DELAY)

    log.error(f"❌ All retries failed: {name}")
    return ("failed", url, name)


# ─────────────────────────────────────────────────────────────
# UPLOAD
# ─────────────────────────────────────────────────────────────
def upload_to_drive() -> None:
    if not DOWNLOAD_FOLDER.exists() or not any(DOWNLOAD_FOLDER.iterdir()):
        log.info("📂 Nothing to upload – downloads folder is empty.")
        return

    if not RCLONE_PATH.exists():
        log.error(f"rclone not found: {RCLONE_PATH}")
        log.error("Set the RCLONE_PATH environment variable to the correct path.")
        return

    log.info("☁  Uploading to Google Drive …")
    result = subprocess.run([
        str(RCLONE_PATH),
        "move", str(DOWNLOAD_FOLDER), f"{RCLONE_REMOTE}:{DRIVE_FOLDER}",
        "--progress",
        "--transfers",        "8",
        "--drive-chunk-size", "128M",
        "--checkers",         "16",
    ])
    if result.returncode == 0:
        log.info("☁  Upload complete.")
    else:
        log.error(f"☁  rclone exited with code {result.returncode}.")


# ─────────────────────────────────────────────────────────────
# SUMMARY
# ─────────────────────────────────────────────────────────────
def print_summary(results: list, skipped: int) -> None:
    success = [r for r in results if r[0] == "success"]
    failed  = [r for r in results if r[0] == "failed"]

    print("\n" + "─" * 52)
    print(f"  📊  RUN SUMMARY  –  {datetime.now():%Y-%m-%d %H:%M}")
    print("─" * 52)
    print(f"  ⏭  Skipped  : {skipped}")
    print(f"  ✅  Success  : {len(success)}")
    print(f"  ❌  Failed   : {len(failed)}")
    if failed:
        print("\n  Failed videos:")
        for _, url, name in failed:
            print(f"    • {name}")
            print(f"      {url}")
    print(f"\n  📄  Excel log : {EXCEL_FILE.resolve()}")
    print("─" * 52 + "\n")


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────
def main() -> None:
    DOWNLOAD_FOLDER.mkdir(parents=True, exist_ok=True)
    init_excel()

    state     = load_state()
    all_tasks = parse_input(INPUT_FILE)

    tasks, skipped = [], 0
    for url, name in all_tasks:
        if name in state["downloaded"]:
            log.info(f"⏭  Skipping (already done): {name}")
            skipped += 1
        else:
            tasks.append((url, name))

    if not tasks:
        log.info("Nothing new to download.")
    else:
        log.info(f"📋 {len(tasks)} video(s) queued  |  workers={MAX_WORKERS}")

    results = []

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_map = {
            executor.submit(download_video, url, name): (url, name)
            for url, name in tasks
        }
        for future in as_completed(future_map):
            try:
                status, url, name = future.result()
            except Exception as exc:
                url, name = future_map[future]
                log.error(f"Unexpected error for '{name}': {exc}")
                status = "failed"

            results.append((status, url, name))

            # Update Excel immediately
            log_to_excel(name, url, status)
            log.info(f"📊 Excel updated: {name} → {status}")

            # Persist state
            ts = datetime.now().isoformat(timespec="seconds")
            if status == "success":
                state["downloaded"][name] = {"url": url, "at": ts}
                state["failed"].pop(name, None)
            else:
                state["failed"][name] = {"url": url, "at": ts}
            save_state(state)

    # Plain-text logs
    with open(LOG_FILE,    "a", encoding="utf-8") as lf, \
         open(FAILED_FILE, "a", encoding="utf-8") as ff:
        for status, url, name in results:
            target = lf if status == "success" else ff
            target.write(f"{url}>>>{name}\n")

    print_summary(results, skipped)
    upload_to_drive()
    log.info("🚀 All done.")


if __name__ == "__main__":
    main()