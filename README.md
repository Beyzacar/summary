# ozetlee

A two-stage Python CLI tool that extracts transcripts, visually distinct screenshots, and OCR text from YouTube tutorial videos, then compiles structured Word (`.docx`) study guides.

## Features

- **Two-stage workflow (`prepare` → `build`):**
  1. `prepare`: Uses `yt-dlp` and `ffmpeg` to capture visually distinct frames from the video stream, optionally auto-crops meeting sidebars and letterbox bars (`--auto-crop`), runs `RapidOCR` on screenshots, fetches transcripts via `youtube-transcript-api` (with a `yt-dlp` `json3` fallback for private/unlisted videos), and outputs `data_package.json`.
  2. `build`: Compiles a structured 3-section `.docx` study guide (Screen Walkthroughs, Full Code & Line-by-Line Explanation, Mentor Tips & Real-Case Usages) from `notes.json`.
- **Private & Unlisted Video Support:** Read authenticated sessions directly from a browser (`--cookies-browser firefox`) or a `cookies.txt` file (`--cookies`).

## Requirements

- Python 3.10+
- External tools in `PATH`: `ffmpeg` and `node` (required by `yt-dlp` EJS support)

Install Python dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### 1. Prepare Video Data Package (`prepare`)

```bash
python summary.py prepare --url "https://www.youtube.com/watch?v=VIDEO_ID" --cookies-browser firefox --auto-crop
```

Key options:
- `--url`: YouTube video URL
- `--cookies-browser`: Browser profile to read cookies from (e.g., `firefox`)
- `--auto-crop`: Automatically detect and crop dark sidebars/letterbox bars
- `--start` / `--end`: Time range in seconds
- `--output-dir`: Root output directory

### 2. Build Word Study Guide (`build`)

```bash
python summary.py build "path/to/notes.json"
```
