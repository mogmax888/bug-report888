# Job Entry → Google Sheet แท็บ "บันทึกรวม"

The data-entry page for 5 people. No login: pick your name at the top and start. Every entry goes to the same tab, `บันทึกรวม`, which has the same columns as `Template Mint`. The chosen name is remembered on each computer, so after saving or refreshing the page it doesn't need to be picked again.

| File | What it does |
|---|---|
| `index.html` | The data-entry page (hosted on GitHub Pages like report888) |
| `Code.gs` | The backend (Google Apps Script) that writes to the Sheet / checks for duplicates / uploads logos to Drive / auto-fills from a link |

## Features
1. **Enter data**: writes to the `บันทึกรวม` tab, columns A–AD in the same order as `Template Mint`. Order is fixed in `COLUMNS` in `Code.gs`, so no column gets shifted
2. **Pick from the dropdowns**: job_type / work_style / salary_type as buttons; category and province as a search box (type Thai or English). Lists are loaded straight from the `Code งาน` tab
3. **Count totals**: the right-hand panel shows my count today, my total, the next company_id and my progress through my block of 100, and the whole team's count
4. **Upload a logo to Drive**: drag, drop, pick a file, or Ctrl+V to paste an image. Files are named `DBD_company.png`, and the link goes into a separate tab, `Logo Links` (so the column order isn't touched)
5. **Paste a link → auto-fill**: the "ดึงข้อมูล" (fetch) button reads the job page's data (JSON-LD JobPosting, used by JobThai, JobsDB, LinkedIn and others) and fills only the empty fields
- **Duplicate check**: checks the **Link** (blocked) and the **DBD ID** (warning; tick a box if it's a different position at the same company) in the บันทึกรวม tab (the old data from Template Mint was copied in already), both as you type and again when saving (with a lock so two people can't save at the same moment)
- Checks the DBD ID's 13-digit checksum to catch typos
- `company_id` blocks per person: Dream 1–100, Noey 101–200, Luksorn 201–300, Mint 301–400, frey 401–500. A new entry goes into the first empty row in that person's block, and the block can be changed in `OWNER_BLOCKS` in `Code.gs`, `วันที่ใส่ข้อมูล` (entry date) = today, and columns R–V (gray) are always left blank
- Auto-saves a draft, so refreshing the page loses nothing

## Setup (once)
1. Open the Google Sheet → **ส่วนขยาย (Extensions) → Apps Script**
2. Delete the existing code and paste in all of `Code.gs`
3. Edit the settings at the top of the file if needed:
   - `OWNERS`: the 5 workers' names (Mint, Dream, Noey, Luksorn, frey)
   - `LOGO_FOLDER_ID`: the ID of the Drive folder for logos (the part after `folders/` in the URL). Leave it empty to have a `Job Logos` folder created automatically
4. Pick the `testSetup` function → **Run** → grant access (Sheets, Drive, external URLs)
5. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Copy the URL ending in `/exec` and put it in `index.html`:
   ```js
   const SCRIPT_URL = "https://script.google.com/macros/s/xxxx/exec";
   ```
7. Push to GitHub and open `https://<user>.github.io/bug-report888/mint/`

> If you edit `Code.gs` later: **Deploy → Manage deployments → ✏️ → Version: New version** (keeps the same URL)

## Note
- Some sites block automated reads (or have no JSON-LD) → fill in by hand as usual
