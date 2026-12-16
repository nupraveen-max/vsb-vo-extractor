# VSB VO Extractor

A clean, lightweight standalone desktop app for **macOS** and **Windows** that converts Visual Storyboard (VSB) `.docx` files into stripped-down, plain-text-style `.docx` files containing **only the Video Title, ROW numbers, and VO / Audio Transcript text**.

All On-Screen Content (OST), template notes, GD instructions, cues, thumbnails/images, and appendices are automatically removed.

---

## How to Use (For Teammates)

### Download & Install
- **macOS:** Download `VSB-VO-Extractor-macOS.zip` from the latest GitHub Release, double-click to unzip, and drag **VSB VO Extractor.app** to your Applications folder (or Desktop).
  > *First launch on macOS:* If macOS warns about an unidentified developer, **right-click (or Control-click)** `VSB VO Extractor.app` → click **Open** → click **Open**.
- **Windows:** Download `VSB-VO-Extractor-Setup.exe` from the latest GitHub Release and run the installer (installs per-user; no Administrator rights required).
  > *First launch on Windows:* If SmartScreen appears, click **More info** → **Run anyway**.

### Converting VSB Files
1. Launch **VSB VO Extractor**.
2. **Drag and drop** one or multiple VSB `.docx` files onto the dashed drop zone (or click anywhere in the zone to browse).
3. By default, **Auto-convert immediately on drop/select** is enabled — conversion happens instantly.
4. Your clean output file is saved in the **same folder** as the original file with `_VO_Only.docx` appended:
   - Example: `Faster_Triage_VSB.docx` → `Faster_Triage_VSB_VO_Only.docx`
5. Click **Open Folder** to reveal the file in Finder / Explorer, or click any converted row to open the `.docx` directly.

---

## Output Format Example

```text
Faster Triage Workflow

ROW 01

ROW 02
VO / Audio Transcript
Welcome to Faster Triage. Here is how the updated workflow saves time.

ROW 03
VO / Audio Transcript
First, open the intake queue and check the priority tag.
Next, route urgent tickets directly to tier two.
```

---

## Development & Local Build

### Project Layout
- `app.py` — PySide6 dark-mode GUI with native drag-and-drop and batch conversion
- `parser.py` — Pure `python-docx` VSB parser & `_VO_Only.docx` generator
- `test_parser.py` — Pytest suite covering title variants, row normalization, cues, and appendices
- `build_mac.sh` — macOS PyInstaller `--windowed` `.app` + ZIP build script
- `windows/` — Windows icon generator, PyInstaller `.spec`, and Inno Setup 6 `installer.iss`
- `.github/workflows/build.yml` — Automated macOS + Windows builds and GitHub Release publishing

### Run Tests Locally
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt pytest
pytest -v
```

### Run App Locally
```bash
python app.py
```

### Build macOS `.app` Bundle
```bash
chmod +x build_mac.sh
./build_mac.sh
```
