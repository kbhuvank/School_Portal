# Smart School Directory Website with Dual QR Codes

A clean, mobile-first, full-stack **Flask + SQLite + Bootstrap 5** web application that turns class-wise school Excel files (`.xlsx`) into a live, QR-powered school directory.

- **QR Code 1 – School Details (`/school-details`)**: School name, district/address, UDISE code, Principal name, phone number, and email ID.
- **QR Code 2 – Interactive Menu (`/menu`)**: Publicly visible menu with 5 Bootstrap modal popups:
  1. **No. of Students** (total count + class/group-wise breakdown)
  2. **No. of Teachers** (total count + Name, Assigned Class, Position/Subject)
  3. **Get Student Details** (search by Class & Roll Number)
  4. **Get Teacher Details** (search by Aadhaar Number or fallback Name)
  5. **Get Principal Details** (complete Principal & school contact card)
- **Admin Upload & Sync (`/admin`)**: PIN-protected page (`ADMIN_PIN`, default `1234`) to upload/replace `.xlsx` files, re-sync SQLite, toggle Aadhaar masking, and edit school details.

---

## Project Structure

```text
smart-school-directory/
├── app.py                # Flask routes, QR generator, JSON APIs & Admin panel
├── excel_sync.py         # SQLite schema & flexible Excel (.xlsx) parser
├── requirements.txt      # Python dependencies
├── Procfile              # Deployment start command (Render / Railway)
├── .gitignore
├── school.db             # Auto-created SQLite database on startup
├── uploads/              # Uploaded class-wise Excel (.xlsx) files
├── templates/
│   ├── base.html
│   ├── index.html        # Dual scannable & printable QR codes page
│   ├── school_details.html
│   ├── menu.html         # 5 interactive cards + Bootstrap modals
│   ├── admin_login.html
│   └── admin.html
└── static/
    ├── css/style.css     # Mobile-first + print stylesheet
    └── js/
        ├── menu.js       # Vanilla JS fetch() handlers for modals
        └── admin.js      # Upload preview & delete confirmation
```

---

## 1. Run Locally

```bash
cd smart-school-directory

# Create and activate virtual environment (Windows PowerShell)
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt

# (Optional) set a custom Admin PIN
$env:ADMIN_PIN="1234"

# Start the Flask app
python app.py
```

Open your browser at `http://localhost:5000`.

- Home (Dual QR Codes): `http://localhost:5000/`
- School Details: `http://localhost:5000/school-details`
- Interactive Menu: `http://localhost:5000/menu`
- Admin Upload / Sync: `http://localhost:5000/admin` (default PIN: `1234`)

> **Tip for testing QR codes with your phone on local Wi-Fi:** Set `BASE_URL=http://<YOUR-PC-IP>:5000` before running `python app.py` so your phone can reach the server over the same Wi-Fi network.

---

## 2. Deploy Online (Render or Railway)

### Option A: Deploy to Render
1. Push this folder to a **GitHub** repository.
2. Go to [render.com](https://render.com) → **New +** → **Web Service**.
3. Connect your GitHub repository.
4. Configure the service:
   - **Runtime:** Python 3
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app --bind 0.0.0.0:$PORT --workers 2`
5. Add **Environment Variables**:
   - `ADMIN_PIN` = your secret PIN (e.g., `5678`)
   - `SECRET_KEY` = any long random string
6. Click **Create Web Service**.
7. Once deployed, open your live URL (e.g. `https://smart-school-directory.onrender.com`). Both QR codes automatically point to the live HTTPS URL!

### Option B: Deploy to Railway
1. Push this folder to **GitHub**.
2. Go to [railway.app](https://railway.app) → **New Project** → **Deploy from GitHub repo**.
3. Railway automatically detects `requirements.txt` and `Procfile`.
4. Add **Variables**: `ADMIN_PIN` and `SECRET_KEY`.
5. Generate a public domain under **Settings → Networking**.

---

## 3. Update Excel Files via Admin Page

1. Click **Admin Upload / Sync** in the top navigation bar (or visit `/admin`).
2. Enter your Admin PIN (default: `1234`).
3. Under **Upload Excel (.xlsx) Files**, select one or more `.xlsx` files:
   - Standard class files (e.g., `6  Th Class  A  details.xlsx`, `9th_class_details.xlsx`, `Jr Inter CEC details.xlsx`)
   - 10th Master Sheet (`Eluru Level 2 Jangareddygedem.xlsx` with sheet `10TH NR 2026-27`)
   - Teachers file (`Teachers details.xlsx` — optionally include `Aadhaar No` and `Experience` columns anytime in the future!)
4. Click **Upload & Auto-Sync Database**.
5. Use **Re-sync Database** anytime to rebuild SQLite cleanly from `uploads/`.
6. Use **School Profile & Display Settings** to edit the District/Address, Principal Qualification, or toggle student Aadhaar display between **Masked** (`XXXX XXXX 1234`) and **Full Number**.

---

## 4. Excel Cleanup Rules Built into `excel_sync.py`

- **Flexible Header Matching:** Ignores extra spaces, case differences, newlines, and punctuation.
- **Known Typos Handled:**
  - `Ganga` → `student_name` (in `Jr Inter CEC details.xlsx`)
  - `Mather Name` → `mother_name` (in `6  Th Class  A  details.xlsx`)
  - `JR.Collge` → `JR. College` (school name cleanup)
- **Blank Class / Roll Numbers:** Inferred from filename (`6th A`, `6th B`, `7th B`, `9th`, `Jr Inter CEC`, `Jr Inter MEC`) and auto-assigned sequentially when missing.
- **Date Normalization:** Converts Excel datetime objects, `2015-01-05`, `14/3/2015`, `23/10/16`, `9/11//2015`, `25/ 4/2011`, and `19/52013` into clean `DD/MM/YYYY`.
- **Aadhaar Cleanup:** Removes spaces/backticks (e.g. ``8661` 8583 3474``) and formats 12-digit numbers as `XXXX XXXX XXXX`.
- **10th Class Master Sheet:** Automatically reads `10TH NR 2026-27`, skips sub-header rows, merges `DD`, `MM`, `YYYY` columns into `DD/MM/YYYY`, normalizes `XTH`/`XTH (A)` to `10th`, and extracts school & Principal metadata.
- **Empty Rows Ignored:** Trailing rows without a student name are automatically skipped.
