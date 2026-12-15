# Thomas More ECTS Programme & Syllabus Scraper
![Platform](https://img.shields.io/badge/platform-linux%20%7C%20macos%20%7C%20windows-lightgrey)


An independent student utility for fetching public programme and syllabus pages (English and Dutch) from `onderwijsaanbod.thomasmore.be` and exporting them into structured **Word (`.docx`)**, **Markdown (`.md`)**, and **JSON** files.

Made with the help of **Antigravity**.  
GitHub repository: [Idrijas/ThomasMore-ECTS-Scraper](https://github.com/Idrijas/ThomasMore-ECTS-Scraper)

> **Disclaimer:** This tool is an independent student utility and is **not** affiliated with, endorsed by, or an official service of Thomas More University of Applied Sciences. Users must comply with Thomas More's terms of use and `robots.txt`. All course details (ECTS credits, schedules, and assessment rules) should be verified on the official Thomas More programme guide.

## Why Use This?
- **Resume & CV building:** Quickly pull exact course titles, ECTS credits, and learning objectives to describe your coursework accurately on a resume, LinkedIn profile, or portfolio.
- **Coursework & programme overview:** Get a single searchable Word or Markdown document summarizing every course, learning activity, and assessment method across your programme.
- **Works for any public programme or course:** Supports both English (`/opleidingen/e/`, `/syllabi/e/`) and Dutch (`/opleidingen/n/`, `/syllabi/n/`) pages, while respecting `robots.txt` exclusions.

---

## Beginner Tutorial & Guide

*(You can also read these same steps offline in [`TUTORIAL.txt`](TUTORIAL.txt).)*

### Step 1: Install Python (one-time setup) <-- if you don't have python installed on your pc
1. Download Python from [python.org/downloads](https://www.python.org/downloads/).
2. Open the installer.
3. **Important (Windows):** On the first screen, **check the box `Add python.exe to PATH`** at the bottom, then click **Install Now**.

![Check Add python.exe to PATH during installation](assets/step1-python-path.png)
![Check Add python.exe to PATH during installation through customization](assets/step1-python-path-1.png)

### Step 2: Download this project from GitHub
1. On this GitHub page, click the green **`<> Code`** button near the top right.
2. Click **`Download ZIP`**.
3. Right-click the downloaded `.zip` file and choose **Extract All...** (on Mac, double-click the `.zip` file).
4. Open the extracted folder.

![Click Code and Download ZIP on GitHub](assets/step2-github-download-zip.png)

### Step 3: Copy your Thomas More programme link
1. Open the Thomas More programme guide in your browser:
   - English: `https://onderwijsaanbod.thomasmore.be/opleidingen/e/`
   - Dutch: `https://onderwijsaanbod.thomasmore.be/opleidingen/n/`
2. Open your study programme (and filter by stages/specialisation if needed).
3. Copy the full URL from your browser's address bar, for example:
   ```text
   https://onderwijsaanbod.thomasmore.be/opleidingen/e/SC_53605009?faseIds=1%2C2%2C3&ids=5360501057308577
   ```

![Copy link from ects website searchbar](assets/step3-copy-program-url.png)

### Step 4: Run the scraper
- **On Windows:** Double-click **`run.bat`** inside the extracted folder.
  - *(If Windows Defender shows a blue popup, click **More info** → **Run anyway**.)*
  - On the first run, it automatically sets up its own Python environment and installs the required packages.
- **On Mac / Linux:** Open Terminal in the extracted folder and run:
  ```bash
  chmod +x run.sh && ./run.sh
  ```

When the window asks:
1. **Paste your programme URL** (right-click or `Ctrl+V` / `Cmd+V`) and press `Enter`.
2. **Pick your track/variation:** If the programme has multiple majors, specialisations, or start months, a numbered list appears:
   ```text
   Found 7 programme tracks / variations:
     1. Major International Business and Trade - Start September (89 course rows)
     2. Major International Business and Trade - Initially start(ed) in February (85 course rows)
     ...
     0. All tracks
   ```
   Type the number of your track (e.g. `1`) and press `Enter`.
3. Wait until it says **`Done!`**.

![terminal input: ects link & specific course](assets/step4-run-bat-terminal.png)

### Step 5: Open your results
Open the **`exports`** folder inside the project folder:
- `exports/courses_export.docx` — **Word document** with a summary table at the top and full course details below.
- `exports/courses_export.md` — Markdown version.
- `exports/courses_export.json` — Raw structured JSON data.

![exports folder with all your scraped course data](assets/step5-exports-folder.png)

---

## Advanced / Command-Line Usage (Optional)

If you prefer using `git` and running `scrape_courses.py` directly:

```bash
git clone https://github.com/Idrijas/ThomasMore-ECTS-Scraper.git
cd ThomasMore-ECTS-Scraper
python -m venv .venv
```

Activate the virtual environment and install dependencies:
- **Windows (PowerShell):** `.\.venv\Scripts\Activate.ps1` then `pip install -r requirements.txt`
- **macOS / Linux:** `source .venv/bin/activate` then `pip install -r requirements.txt`

Useful CLI flags:
```bash
# Non-interactive run for a specific programme and track
python scrape_courses.py --program-url "https://onderwijsaanbod.thomasmore.be/opleidingen/e/SC_53605009?faseIds=1%2C2%2C3&ids=5360501057308577" --track 1

# Regenerate exports from cache/ without making any network requests
python scrape_courses.py --cache-only

# Force re-downloading fresh HTML instead of using cache/
python scrape_courses.py --refresh

# Filter to specific stages (e.g. Stage 1 and 2 only)
python scrape_courses.py --stages 1 2

# Export only specific formats
python scrape_courses.py --format md docx

# Scrape one or more individual course syllabi directly
python scrape_courses.py --syllabus-url "https://onderwijsaanbod.thomasmore.be/syllabi/e/YB1463E"
```
