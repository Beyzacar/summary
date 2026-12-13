import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import glob
import json
import os
import re
import shutil
import subprocess
import sys
from PIL import Image, ImageChops, ImageStat
from youtube_transcript_api import YouTubeTranscriptApi
from docx import Document
from docx.shared import Inches, Pt

try:
    from rapidocr_onnxruntime import RapidOCR
    OCR_ENABLED = True
except ImportError:
    OCR_ENABLED = False

# --- DEFAULT SETTINGS ---
DEFAULT_YOUTUBE_URL = "http://www.youtube.com/watch?v=htZRCE2GgIs"
DEFAULT_START_SEC = 0
DEFAULT_END_SEC = None       # None = process until the end of the video
DEFAULT_VIDEO_LANG = "en"    # Spoken language in the video ("en" or "tr")
DEFAULT_OUTPUT_LANG = "English"

DEFAULT_OUTPUT_DIR = os.path.join(os.path.expanduser("~"), "Videos", "SummaryNotes")
DEFAULT_EXPORT_DIR = None    # Optional directory to auto-copy generated .docx files
DEFAULT_COOKIES_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cookies.txt")
FRAME_DIFF_THRESHOLD = 13.0
MIN_FRAME_INTERVAL_SEC = 25

CODE_KEYWORDS = [
    "METHOD ", "ENDMETHOD", "DATA:", "DATA(", "LOOP AT",
    "SELECT ", "APPEND ", "TYPES:", "IF ", "ENDIF", "ZCL_", "CLASS ",
    "DEF ", "IMPORT ", "FUNCTION ", "CONST ", "RETURN "
]


def extract_video_id(url):
    """Extract the YouTube video ID from a standard or shortened URL."""
    if "v=" in url:
        return url.split("v=")[1].split("&")[0]
    if "youtu.be/" in url:
        return url.split("youtu.be/")[1].split("?")[0]
    return url


def sanitize_filename(text):
    """Remove characters that are invalid in Windows/POSIX folder and file names."""
    cleaned = re.sub(r'[\\/*?:"<>|]', "", text)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:90] if cleaned else "YouTube_Tutorial"


def format_timestamp(seconds):
    """Format seconds as MM:SS."""
    seconds = max(0, int(seconds))
    return f"{seconds // 60:02d}:{seconds % 60:02d}"


def _resolve_cookies_path(cookies_path):
    if cookies_path and os.path.exists(cookies_path):
        return cookies_path
    if os.path.exists(DEFAULT_COOKIES_FILE):
        return DEFAULT_COOKIES_FILE
    return None


def _ytdlp_auth_args(cookies_path=None, cookies_browser=None):
    if cookies_browser:
        return ["--cookies-from-browser", cookies_browser]
    cookies_file = _resolve_cookies_path(cookies_path)
    if cookies_file:
        return ["--cookies", cookies_file]
    return []


def get_video_info(url, cookies_path=None, cookies_browser=None):
    """Fetch video title, stream URL, and total duration using yt-dlp."""
    print("1. Fetching video title, stream URL, and total duration...")
    cmd = [
        sys.executable, "-m", "yt_dlp",
        "--no-playlist",
        "--js-runtimes", "node",
        "--remote-components", "ejs:github",
    ]
    cmd.extend(_ytdlp_auth_args(cookies_path=cookies_path, cookies_browser=cookies_browser))
    cmd.extend([
        "--print", "title",
        "--print", "duration",
        "-g",
        "-f", "bestvideo[height<=720][ext=mp4]/best[height<=720][ext=mp4]/best[ext=mp4]/best",
        url,
    ])
    result = subprocess.run(cmd, capture_output=True, text=True, check=True)
    lines = [line.strip() for line in result.stdout.splitlines() if line.strip()]
    video_title = sanitize_filename(lines[0])
    total_duration = int(float(lines[1]))
    stream_url = lines[2]
    return video_title, stream_url, total_duration


def _fetch_ytdlp_json3_transcript(url, languages, start_sec, end_sec, temp_dir, cookies_path=None, cookies_browser=None):
    """Fallback transcript fetcher using yt-dlp json3 subtitles (supports private/restricted videos)."""
    os.makedirs(temp_dir, exist_ok=True)
    template = os.path.join(temp_dir, "sub_%(id)s.%(ext)s")
    cmd = [
        sys.executable, "-m", "yt_dlp",
        "--no-playlist",
        "--js-runtimes", "node",
        "--remote-components", "ejs:github",
        "--skip-download",
        "--write-sub",
        "--write-auto-sub",
        "--sub-langs", ",".join(languages),
        "--sub-format", "json3",
        "-o", template,
    ]
    cmd.extend(_ytdlp_auth_args(cookies_path=cookies_path, cookies_browser=cookies_browser))
    cmd.append(url)
    subprocess.run(cmd, capture_output=True, text=True)

    json3_files = sorted(glob.glob(os.path.join(temp_dir, "*.json3")))
    if not json3_files:
        return []

    selected = json3_files[0]
    for lang in languages:
        matches = [p for p in json3_files if p.endswith(f".{lang}.json3")]
        if matches:
            selected = matches[0]
            break

    with open(selected, "r", encoding="utf-8") as f:
        data = json.load(f)

    entries = []
    for event in data.get("events", []):
        segs = event.get("segs")
        if not segs:
            continue
        text = "".join(s.get("utf8", "") for s in segs).replace("\n", " ").strip()
        if not text:
            continue
        start = event.get("tStartMs", 0) / 1000.0
        duration = event.get("dDurationMs", 0) / 1000.0
        end = start + duration
        if end < start_sec:
            continue
        if start > end_sec:
            break
        entries.append((start, end, text))
    return entries


def fetch_youtube_transcript(url, start_sec, end_sec, range_label, transcript_path, video_lang, cookies_path=None, cookies_browser=None):
    """Fetch transcript lines for the specified time range and save them to a text file."""
    print(f"2. Fetching YouTube transcript ({range_label})...")
    vid_id = extract_video_id(url)
    languages = list(dict.fromkeys([video_lang, "en", "tr"]))

    entries = []
    try:
        ytt_api = YouTubeTranscriptApi()
        try:
            raw_list = ytt_api.fetch(vid_id, languages=languages)
        except AttributeError:
            raw_list = YouTubeTranscriptApi.get_transcript(vid_id, languages=languages)

        for item in raw_list:
            start = item.start if hasattr(item, "start") else item["start"]
            duration = item.duration if hasattr(item, "duration") else item["duration"]
            text = (item.text if hasattr(item, "text") else item["text"]).replace("\n", " ").strip()
            end = start + duration

            if end < start_sec:
                continue
            if start > end_sec:
                break
            entries.append((start, end, text))
    except Exception:
        print("   YouTubeTranscriptApi failed (video may be private/restricted), falling back to yt-dlp...")
        temp_sub_dir = os.path.join(os.path.dirname(transcript_path), "_temp_subtitles")
        try:
            entries = _fetch_ytdlp_json3_transcript(
                url, languages, start_sec, end_sec, temp_sub_dir,
                cookies_path=cookies_path, cookies_browser=cookies_browser,
            )
        finally:
            if os.path.exists(temp_sub_dir):
                shutil.rmtree(temp_sub_dir, ignore_errors=True)

    formatted_lines = [f"[{format_timestamp(start)}]: {text}" for start, _, text in entries]
    with open(transcript_path, "w", encoding="utf-8") as f:
        f.write("\n".join(formatted_lines))

    print(f"   Retrieved {len(entries)} transcript lines for this range.")
    return entries


def detect_crop_margins(video_stream_url, start_sec, end_sec, temp_dir):
    """Automatically detect dark sidebars (e.g., Teams panel) and letterbox bars to crop."""
    os.makedirs(temp_dir, exist_ok=True)
    duration = max(1, end_sec - start_sec)
    ratios = [0.20, 0.55]
    right_ratios, top_ratios, bottom_ratios = [], [], []

    for i, ratio in enumerate(ratios, 1):
        sec = start_sec + int(duration * ratio)
        sample_path = os.path.join(temp_dir, f"auto_sample_{i}.jpg")
        subprocess.run(
            ["ffmpeg", "-y", "-ss", str(sec), "-i", video_stream_url, "-frames:v", "1", "-q:v", "3", sample_path],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=25,
        )
        if not os.path.exists(sample_path) or os.path.getsize(sample_path) == 0:
            continue
        img = Image.open(sample_path).convert("RGB")
        w, h = img.size
        col_means = [
            sum(sum(img.getpixel((x, y))) for y in range(int(h * 0.15), int(h * 0.85), 10))
            / (max(1, len(range(int(h * 0.15), int(h * 0.85), 10))) * 3)
            for x in range(w)
        ]
        dark_x = [x for x in range(int(w * 0.72), w) if col_means[x] < 12.0]
        if dark_x and dark_x[0] < w - 30:
            right_ratios.append(round(1.0 - (dark_x[0] / w), 4))
        row_means = [
            sum(sum(img.getpixel((x, y))) for x in range(int(w * 0.05), int(w * 0.75), 20))
            / (max(1, len(range(int(w * 0.05), int(w * 0.75), 20))) * 3)
            for y in range(h)
        ]
        bright_y = [y for y in range(h) if row_means[y] > 15.0]
        if bright_y:
            if bright_y[0] > 15:
                top_ratios.append(round(bright_y[0] / h, 4))
            if h - bright_y[-1] > 15:
                bottom_ratios.append(round(1.0 - (bright_y[-1] / h), 4))

    shutil.rmtree(temp_dir, ignore_errors=True)
    crop_right = min(right_ratios) if len(right_ratios) == len(ratios) else 0.0
    crop_top = min(top_ratios) if len(top_ratios) == len(ratios) else 0.0
    crop_bottom = min(bottom_ratios) if len(bottom_ratios) == len(ratios) else 0.0
    return crop_right, crop_top, crop_bottom


def extract_unique_screens(
    video_stream_url,
    start_sec,
    end_sec,
    range_label,
    screens_dir,
    raw_frames_dir,
    crop_left=0.0,
    crop_right=0.0,
    crop_top=0.0,
    crop_bottom=0.0,
):
    """Capture frames in parallel and keep only visually distinct screens."""
    print(f"3. Extracting unique screens for {range_label}...", flush=True)
    for folder in [screens_dir, raw_frames_dir]:
        if os.path.exists(folder):
            shutil.rmtree(folder)
        os.makedirs(folder, exist_ok=True)

    step_sec = 15
    timestamps = list(range(start_sec, end_sec, step_sec))
    total_targets = len(timestamps)
    print(f"   Capturing frames in parallel across {total_targets} timestamps...", flush=True)

    def _capture_frame(idx_sec):
        idx, sec = idx_sec
        target = os.path.join(raw_frames_dir, f"raw_{idx:04d}.jpg")
        cmd = [
            "ffmpeg", "-y", "-ss", str(sec), "-i", video_stream_url,
            "-frames:v", "1", "-q:v", "2", target,
        ]
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=25)
            if os.path.exists(target) and os.path.getsize(target) > 0:
                return (sec, target)
        except Exception:
            pass
        return None

    raw_frames = []
    completed = 0
    with ThreadPoolExecutor(max_workers=8) as pool:
        tasks = [pool.submit(_capture_frame, (i, sec)) for i, sec in enumerate(timestamps)]
        for future in as_completed(tasks):
            result = future.result()
            if result:
                raw_frames.append(result)
            completed += 1
            if completed % 30 == 0 or completed == total_targets:
                print(f"   Progress: {completed}/{total_targets} ({len(raw_frames)} frames captured)", flush=True)

    raw_frames.sort(key=lambda x: x[0])
    print(f"   Extracted {len(raw_frames)} raw frames, filtering unique screens...", flush=True)
    selected_screens = []
    saved_thumbnails = []
    last_selected_sec = -999

    for sec, filepath in raw_frames:
        if sec - last_selected_sec < MIN_FRAME_INTERVAL_SEC:
            continue

        img = Image.open(filepath).convert("RGB")
        if any(v > 0 for v in (crop_left, crop_right, crop_top, crop_bottom)):
            w, h = img.size
            x1 = int(w * crop_left)
            y1 = int(h * crop_top)
            x2 = int(w * (1.0 - crop_right))
            y2 = int(h * (1.0 - crop_bottom))
            if x2 > x1 + 50 and y2 > y1 + 50:
                img = img.crop((x1, y1, x2, y2))

        thumbnail = img.resize((240, 140))

        # Skip completely black transition frames while preserving dark-theme slides
        brightness = sum(ImageStat.Stat(thumbnail).mean) / 3.0
        if brightness < 12.0:
            continue

        min_diff = 100.0
        for prev_img in saved_thumbnails:
            diff = ImageChops.difference(thumbnail, prev_img)
            stat = ImageStat.Stat(diff)
            score = sum(stat.mean) / 3.0
            if score < min_diff:
                min_diff = score

        if min_diff > FRAME_DIFF_THRESHOLD:
            out_path = os.path.join(screens_dir, f"screen_{len(selected_screens) + 1:02d}.jpg")
            img.save(out_path, quality=95)
            selected_screens.append((sec, out_path))
            saved_thumbnails.append(thumbnail)
            last_selected_sec = sec

    shutil.rmtree(raw_frames_dir)
    print(f"   Selected {len(selected_screens)} unique screens.")
    return selected_screens


def prepare_data_package(
    url=DEFAULT_YOUTUBE_URL,
    start_sec=DEFAULT_START_SEC,
    end_sec=DEFAULT_END_SEC,
    video_lang=DEFAULT_VIDEO_LANG,
    output_lang=DEFAULT_OUTPUT_LANG,
    root_output_dir=DEFAULT_OUTPUT_DIR,
    crop_left=0.0,
    crop_right=0.0,
    crop_top=0.0,
    crop_bottom=0.0,
    cookies_path=None,
    cookies_browser=None,
    auto_crop=False,
):
    """Extract transcript, unique screenshots, and OCR text into data_package.json."""
    print("Starting data preparation...")
    video_title, stream_url, total_duration = get_video_info(
        url, cookies_path=cookies_path, cookies_browser=cookies_browser
    )

    if end_sec is None or end_sec > total_duration:
        end_sec = total_duration

    range_tag = f"{start_sec // 60}_{end_sec // 60}min"
    range_label = f"{format_timestamp(start_sec)} - {format_timestamp(end_sec)}"
    output_dir = os.path.join(root_output_dir, f"{video_title}_{range_tag}")

    os.makedirs(output_dir, exist_ok=True)
    screens_dir = os.path.join(output_dir, "unique_screens")
    raw_frames_dir = os.path.join(output_dir, "raw_frames")
    transcript_path = os.path.join(output_dir, f"transcript_{range_tag}.txt")

    if auto_crop and all(v == 0.0 for v in (crop_left, crop_right, crop_top, crop_bottom)):
        print("   Auto-detecting sidebar/letterbox crop margins...")
        crop_right, crop_top, crop_bottom = detect_crop_margins(
            stream_url, start_sec, end_sec, os.path.join(output_dir, "_auto_crop")
        )
        print(f"   Auto-crop margins: right={crop_right}, top={crop_top}, bottom={crop_bottom}")

    print(f"Video Title: {video_title} | Output Folder: {output_dir}")
    transcript = fetch_youtube_transcript(
        url, start_sec, end_sec, range_label, transcript_path, video_lang,
        cookies_path=cookies_path, cookies_browser=cookies_browser,
    )
    screens = extract_unique_screens(
        stream_url, start_sec, end_sec, range_label, screens_dir, raw_frames_dir,
        crop_left=crop_left, crop_right=crop_right, crop_top=crop_top, crop_bottom=crop_bottom,
    )

    ocr = RapidOCR() if OCR_ENABLED else None
    if ocr:
        print("4. Running OCR on extracted screenshots...")
    else:
        print("4. RapidOCR is not installed; screenshots will be inspected visually.")

    screen_entries = []
    for i, (s_start, img_path) in enumerate(screens):
        s_end = screens[i + 1][0] if i + 1 < len(screens) else end_sec
        ts_start = format_timestamp(s_start)
        ts_end = format_timestamp(s_end)

        search_start = start_sec if i == 0 else s_start
        speech = " ".join([text for b, e, text in transcript if e >= search_start and b < s_end]).strip()

        ocr_text = ""
        has_code = False
        if ocr:
            try:
                ocr_result, _ = ocr(img_path)
                if ocr_result:
                    ocr_text = "\n".join([line[1] for line in ocr_result])
                    has_code = any(kw in ocr_text.upper() for kw in CODE_KEYWORDS)
            except Exception:
                pass

        screen_entries.append({
            "screen_no": i + 1,
            "start_sec": s_start,
            "end_sec": s_end,
            "ts_start": ts_start,
            "ts_end": ts_end,
            "image_path": img_path,
            "ocr_text": ocr_text,
            "contains_code": has_code,
            "speech": speech,
        })

    full_speech = " ".join([text for _, _, text in transcript]).strip()
    data_package = {
        "video_url": url,
        "video_title": video_title,
        "video_lang": video_lang,
        "output_lang": output_lang,
        "start_sec": start_sec,
        "end_sec": end_sec,
        "range_tag": range_tag,
        "range_label": range_label,
        "output_dir": output_dir,
        "transcript_path": transcript_path,
        "docx_path": os.path.join(output_dir, f"{video_title}_{range_tag}.docx"),
        "full_speech": full_speech,
        "screens": screen_entries,
    }

    package_path = os.path.join(output_dir, "data_package.json")
    with open(package_path, "w", encoding="utf-8") as f:
        json.dump(data_package, f, ensure_ascii=False, indent=2)

    print("\nPreparation complete!")
    print(f"Data package: {package_path}")
    print("You can now generate notes.json from this data package and screenshots,")
    print("then run 'python summary.py build <notes.json>' to create the Word document.")
    return package_path


def _add_inline_formatting(paragraph, text):
    """Render inline **bold** and `code` spans inside a python-docx paragraph."""
    parts = re.split(r"(\*\*.*?\*\*|`[^`]+`)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            run = paragraph.add_run(part[1:-1])
            run.font.name = "Consolas"
            run.font.size = Pt(9.5)
        else:
            paragraph.add_run(part)


def append_markdown_lines(doc, text):
    """Parse lightweight Markdown (headings, lists, code blocks) into a Word document."""
    if not text:
        return

    in_code_block = False
    code_lines = []

    for raw_line in text.splitlines():
        stripped = raw_line.strip()

        if stripped.startswith("```"):
            if in_code_block:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.25)
                run = p.add_run("\n".join(code_lines))
                run.font.name = "Consolas"
                run.font.size = Pt(9)
                code_lines = []
                in_code_block = False
            else:
                in_code_block = True
                code_lines = []
            continue

        if in_code_block:
            code_lines.append(raw_line.rstrip())
            continue

        if not stripped:
            continue

        if stripped.startswith("### "):
            doc.add_heading(stripped[4:].strip(), level=3)
        elif stripped.startswith("## "):
            doc.add_heading(stripped[3:].strip(), level=2)
        elif stripped.startswith("- ") or stripped.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            _add_inline_formatting(p, stripped[2:].strip())
        elif re.match(r"^\d+\.\s+", stripped):
            content = re.sub(r"^\d+\.\s+", "", stripped)
            p = doc.add_paragraph(style="List Number")
            _add_inline_formatting(p, content)
        else:
            p = doc.add_paragraph()
            _add_inline_formatting(p, stripped)

    if in_code_block and code_lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        run = p.add_run("\n".join(code_lines))
        run.font.name = "Consolas"
        run.font.size = Pt(9)


def build_docx(notes_json_path, output_path=None, export_dir=DEFAULT_EXPORT_DIR):
    """Build a structured 3-section .docx study guide from a notes.json file."""
    with open(notes_json_path, "r", encoding="utf-8") as f:
        notes = json.load(f)

    doc = Document()
    title = notes.get("title", "Study Guide")
    doc.add_heading(title, level=0)

    # =========================================================================
    # SECTION 1: SYSTEM CONFIGURATIONS & SCREEN WALKTHROUGHS
    # =========================================================================
    s1_title = notes.get("section1_title", "Section 1: System Configurations & Screen Walkthroughs")
    doc.add_heading(s1_title, level=1)

    for screen in notes.get("section1_screens", []):
        screen_title = screen.get("title", f"Screen {screen.get('screen_no', '')}")
        doc.add_heading(screen_title, level=2)

        img_path = screen.get("image_path")
        if img_path and os.path.exists(img_path):
            doc.add_picture(img_path, width=Inches(5.8))

        append_markdown_lines(doc, screen.get("content", ""))

    # =========================================================================
    # SECTION 2: FULL CODE & LINE-BY-LINE EXPLANATION
    # =========================================================================
    doc.add_page_break()
    s2_title = notes.get("section2_title", "Section 2: Full Code & Line-by-Line Explanation")
    doc.add_heading(s2_title, level=1)
    s2_content = notes.get("section2_code") or "No code was displayed on screen during this video segment."
    append_markdown_lines(doc, s2_content)

    # =========================================================================
    # SECTION 3: MENTOR TIPS & REAL-CASE USAGES
    # =========================================================================
    doc.add_page_break()
    s3_title = notes.get("section3_title", "Section 3: Mentor Tips & Real-Case Usages")
    doc.add_heading(s3_title, level=1)
    s3_content = notes.get("section3_tips") or "No specific mentor tips or real-case scenarios were mentioned in this segment."
    append_markdown_lines(doc, s3_content)

    target_path = output_path or notes.get("docx_path")
    if not target_path:
        target_path = os.path.join(os.path.dirname(os.path.abspath(notes_json_path)), "study_guide.docx")

    os.makedirs(os.path.dirname(os.path.abspath(target_path)), exist_ok=True)
    doc.save(target_path)

    if export_dir:
        os.makedirs(export_dir, exist_ok=True)
        export_target = os.path.join(export_dir, os.path.basename(target_path))
        if os.path.abspath(target_path) != os.path.abspath(export_target):
            shutil.copy2(target_path, export_target)
            print(f"Copied to: {export_target}")

    print(f"\nDone! Study guide saved to: {target_path}")
    return target_path


def main():
    parser = argparse.ArgumentParser(
        description="Extract video transcripts/screenshots and build structured Word (.docx) study guides."
    )
    subparsers = parser.add_subparsers(dest="command")

    p_prepare = subparsers.add_parser(
        "prepare",
        help="Extract transcript, unique screenshots, OCR text, and data_package.json.",
    )
    p_prepare.add_argument("--url", default=DEFAULT_YOUTUBE_URL, help="YouTube video URL")
    p_prepare.add_argument("--start", type=int, default=DEFAULT_START_SEC, help="Start time in seconds")
    p_prepare.add_argument("--end", type=int, default=DEFAULT_END_SEC, help="End time in seconds (default: end of video)")
    p_prepare.add_argument("--video-lang", default=DEFAULT_VIDEO_LANG, help="Video spoken language (e.g., en, tr)")
    p_prepare.add_argument("--output-lang", default=DEFAULT_OUTPUT_LANG, help="Target study guide language")
    p_prepare.add_argument("--output-dir", default=DEFAULT_OUTPUT_DIR, help="Root output directory")
    p_prepare.add_argument("--crop-left", type=float, default=0.0, help="Left crop ratio (0.0 - 0.45)")
    p_prepare.add_argument("--crop-right", type=float, default=0.0, help="Right crop ratio (0.0 - 0.45)")
    p_prepare.add_argument("--crop-top", type=float, default=0.0, help="Top crop ratio (0.0 - 0.45)")
    p_prepare.add_argument("--crop-bottom", type=float, default=0.0, help="Bottom crop ratio (0.0 - 0.45)")
    p_prepare.add_argument("--cookies", default=None, help="Path to cookies.txt")
    p_prepare.add_argument("--cookies-browser", default=None, help="Browser to read cookies from (e.g., firefox)")
    p_prepare.add_argument("--auto-crop", action="store_true", help="Automatically detect and crop dark sidebars/bars")

    p_build = subparsers.add_parser(
        "build",
        help="Generate a .docx study guide from a notes.json file.",
    )
    p_build.add_argument("notes_json", help="Path to notes.json")
    p_build.add_argument("--output", default=None, help="Optional custom .docx output path")
    p_build.add_argument("--export-dir", default=DEFAULT_EXPORT_DIR, help="Optional directory to copy the .docx file")

    args = parser.parse_args()

    if args.command == "build":
        build_docx(args.notes_json, args.output, export_dir=args.export_dir)
    else:
        prepare_data_package(
            url=getattr(args, "url", DEFAULT_YOUTUBE_URL),
            start_sec=getattr(args, "start", DEFAULT_START_SEC),
            end_sec=getattr(args, "end", DEFAULT_END_SEC),
            video_lang=getattr(args, "video_lang", DEFAULT_VIDEO_LANG),
            output_lang=getattr(args, "output_lang", DEFAULT_OUTPUT_LANG),
            root_output_dir=getattr(args, "output_dir", DEFAULT_OUTPUT_DIR),
            crop_left=getattr(args, "crop_left", 0.0),
            crop_right=getattr(args, "crop_right", 0.0),
            crop_top=getattr(args, "crop_top", 0.0),
            crop_bottom=getattr(args, "crop_bottom", 0.0),
            cookies_path=getattr(args, "cookies", None),
            cookies_browser=getattr(args, "cookies_browser", None),
            auto_crop=getattr(args, "auto_crop", False),
        )


if __name__ == "__main__":
    main()
