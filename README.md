# AttainmentPro — Institutional CO–PO Attainment Automation Platform

An enterprise-grade Outcome-Based Education (OBE) automation platform built with **Python Django**, **OpenPyXL**, **Scikit-Learn**, and **Chart.js**. It consolidates four institutional evaluation methodologies into a unified web application with audit-grade Excel workbook generation, ML cohort analytics, and AI-assisted accreditation reporting:

1. **70-30 Model**: 70% Semester End Examination (SEE) + 30% Continuous Internal Evaluation (CIE).
2. **60-40 Model**: 60% External Examination + 40% Internal Assessment, combined with 80:20 Direct and Indirect (Course End Survey) metrics.
3. **50-50 Model (MR25 Autonomous)**: 50 Marks CIE (MID I/II + PPT Viva) + 50 Marks SEE Part A, supporting full question-level workbooks, summary sheets, and consolidated `INT`/`EXT` ledgers with optional `Student Name` columns.
4. **Lab Model**: Continuous Laboratory Assessment (Viva, Day-to-Day, Internal Exam, Lab Project) + Semester End Lab Exam with 80/60 threshold rubrics.

---

## 📁 Project Structure

```text
AttainmentPro-(CO-PO) Automation Platform/
├── manage.py                        # Django CLI management script
├── requirements.txt                 # Core Python dependencies
├── build.sh                         # Production build script (collectstatic & migrate)
├── render.yaml                      # Render deployment configuration
├── db.sqlite3                       # Default SQLite database
├── config/                          # Central Django configuration
│   ├── settings.py                  # Environment, database, auth & static settings
│   ├── urls.py                      # Root URL routing
│   └── wsgi.py                      # WSGI entrypoint
│
├── apps/
│   ├── core/                        # Shared models & OpenPyXL utilities
│   │   ├── models.py                # CourseConfig, UploadedFile, GeneratedReport
│   │   ├── excel_utils.py           # Formula value caching patch & border helpers
│   │   └── migrations/              # Database migrations
│   │
│   ├── mode_70_30/                  # 70-30 Calculation Engine (59-column workbook)
│   ├── mode_60_40/                  # 60-40 Calculation Engine + 80:20 Survey
│   ├── mode_50_50/                  # 50-50 MR25 Engine (70/71-column workbook, optional Name)
│   ├── mode_lab/                    # Laboratory Attainment Engine
│   │
│   ├── ml_engine/                   # K-Means + PCA clustering, Risk Predictor, Anomaly Scan
│   ├── ai_engine/                   # CQI Action Plan, RAG Course Copilot, Bloom's Classifier
│   └── web/                         # Views, Forms, Auth APIs, AI/ML endpoints & URLs
│
├── templates/                       # Responsive Bootstrap 5 UI templates
│   ├── landing.html                 # Public landing page
│   ├── login.html / signup.html     # Institutional authentication pages
│   ├── base.html                    # App shell, sidebar navigation, search & modals
│   ├── dashboard.html               # Main dashboard with quick-launch cards & history
│   ├── select_mode.html             # Direct 4-mode selection grid
│   ├── workflow_upload.html         # Drag-and-drop Excel upload & metadata config
│   ├── workflow_process.html        # Multi-step validation & calculation progress screen
│   ├── workflow_results.html        # Chart.js charts, ML cohorts, CQI & Excel download
│   └── reports_list.html            # Filterable & searchable generated reports archive
│
├── static/                          # Source CSS & JavaScript assets
├── staticfiles/                     # Collected static assets (WhiteNoise)
├── media/                           # Runtime storage (uploads/ & reports/)
└── tests/                           # Automated unit, regression, math audit & E2E tests
```

---

## ⚙️ Environment Variables

| Variable | Description | Default |
| :--- | :--- | :--- |
| `SECRET_KEY` | Django cryptographic secret key | Development fallback key |
| `DEBUG` | Enable debug mode (`True` / `False`) | `False` |
| `ALLOWED_HOSTS` | Comma-separated allowed hostnames | `*` |
| `DATABASE_URL` | Optional PostgreSQL / external DB connection string | Uses `db.sqlite3` |
| `CSRF_TRUSTED_ORIGINS` | Comma-separated trusted HTTPS origins | Render origin |
| `OPENAI_API_KEY` | Optional OpenAI API key for live CQI/Copilot LLM calls | Falls back to built-in OBE engine |
| `GEMINI_API_KEY` | Optional Google Gemini API key for live CQI/Copilot LLM calls | Falls back to built-in OBE engine |

---

## 🚀 Setup & Running Locally

### 1. Activate Virtual Environment & Install Dependencies
```powershell
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Apply Migrations & Collect Static Files
```powershell
python manage.py migrate
python manage.py collectstatic --no-input
```

### 3. Run the Development Server
```powershell
python manage.py runserver 127.0.0.1:8000
```
Open **`http://127.0.0.1:8000/`** in your browser.

---

## 🧪 Running Tests

Run the full Django test suite covering all 4 modes, ML/AI endpoints, UI form validation, and navigation flows:
```powershell
python manage.py test tests
```
Run Django system & migration checks:
```powershell
python manage.py check
python manage.py makemigrations --check --dry-run
```
