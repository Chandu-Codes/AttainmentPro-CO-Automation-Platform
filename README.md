# Unified CO–PO Attainment Automation System (AttainSync)

An enterprise-grade, unified academic accreditation and Outcome-Based Education (OBE) platform built using **Python Django** and **OpenPyXL**. It seamlessly consolidates three institutional evaluation models into a single application with dynamic workflows, strict calculation isolation, and identical institutional Excel workbooks:

1. **70-30 Model**: 70% Semester End Examination (SEE) + 30% Continuous Internal Evaluation (CIE).
2. **60-40 Model**: 60% External Examination + 40% Internal Assessment, combined with 80:20 Direct and Indirect (Course End Survey) metrics.
3. **Lab Model**: Continuous Laboratory Assessment (Viva, Day-to-Day, Lab Internal, Lab Project) + Semester End Lab Exam with specialized 80/60/lower attainment rubrics.

---

## 📁 System Architecture

```text
unified_attainment/
├── manage.py                        # Django CLI management script
├── requirements.txt                 # Core dependencies
├── db.sqlite3                       # Database storage
├── config/                          # Central Django configuration
│   ├── settings.py                  # Environment & app configurations
│   ├── urls.py                      # Root URL routing
│   └── wsgi.py                      # WSGI web server interface
│
├── apps/
│   ├── core/                        # Shared infrastructure & base models
│   │   ├── models.py                # Unified CourseConfig, UploadedFile, GeneratedReport
│   │   └── excel_utils.py           # Shared styling, borders, formula value caching
│   │
│   ├── mode_70_30/                  # 70-30 Calculation Engine
│   │   ├── calc_engine.py           # Proportional marks distribution (50/50/70)
│   │   ├── excel_reader.py          # Input parser for 70-30 format
│   │   ├── excel_writer.py          # 2-sheet generator ("1", "Attainment of CO & PO Mapping")
│   │   └── report_generator.py      # Orchestrator & statistics calculator
│   │
│   ├── mode_60_40/                  # 60-40 Calculation Engine
│   │   ├── calc_engine.py           # Reconcile marks, PPT viva, TS formula (15:12, 40:60)
│   │   ├── excel_reader.py          # Book1 and Result export multi-format parser
│   │   ├── excel_writer.py          # 2-sheet generator ("1", "Attainment of CO")
│   │   ├── validator.py             # Post-generation cell-level validator
│   │   └── report_generator.py      # Orchestrator & 80:20 attainment calculator
│   │
│   ├── mode_lab/                    # Lab Calculation Engine
│   │   ├── calc_engine.py           # Lab marks summation, 80/60 threshold rubric
│   │   ├── excel_reader.py          # Lab input format parser (Int 40 + End Sem 60)
│   │   ├── excel_writer.py          # 2-sheet generator ("1", "Assessment Table & Graph")
│   │   └── report_generator.py      # Lab orchestrator
│   │
│   └── web/                         # Unified UI Controller & Routing
│       ├── forms.py                 # Dynamic upload forms tailored per mode
│       ├── views.py                 # Dashboard, Mode Selection, Processing, Results
│       └── urls.py                  # Endpoint routing
│
├── templates/                       # Premium Glassmorphic / Modern Dark UI
│   ├── base.html                    # Unified layout, sidebar navigation, mode switcher
│   ├── dashboard.html               # Main dashboard with statistics & quick-launch cards
│   ├── select_mode.html             # First-screen interactive mode selection (70-30, 60-40, LAB)
│   ├── workflow_upload.html         # Dynamic upload page with drag-and-drop & metadata
│   ├── workflow_process.html        # Step-by-step progress animation screen
│   ├── workflow_results.html        # Chart.js visualizations & one-click download
│   └── reports_list.html            # Searchable history of all generated reports
│
├── static/                          # Static assets (CSS Design System, JS, Chart.js)
│   ├── css/style.css                # Glassmorphic dark design system
│   └── js/app.js                    # Drag-and-drop file upload, Chart.js graphs, animations
│
├── media/                           # Storage for raw uploads and generated workbooks
│   ├── uploads/                     # Uploaded student marks files
│   └── reports/                     # Institutional Excel workbooks
│
└── tests/                           # Automated Regression & Verification Suite
    ├── test_70_30_regression.py     # Verifies exact output against 70-30 sample data
    ├── test_60_40_regression.py     # Verifies exact output against 60-40 sample data
    ├── test_lab_regression.py       # Verifies exact output against Lab sample data
    ├── test_unified_workflow.py     # Integration tests for web routes & forms
    └── verify_e2e_journey.py        # End-to-end user journey verification script
```

---

## 🚀 Installation

### 1. Prerequisites
Ensure Python 3.10+ is installed on your Windows system.

### 2. Activate Virtual Environment
Use the existing virtual environment or create a new one:
```powershell
cd "c:\Soft Projects\CO-PO Project\CO-PO Attainment Automation\unified_attainment"
# Activate the existing virtual environment:
& "..\CO PO Attainment Project (70-30)\.venv\Scripts\Activate.ps1"
```

Or create a dedicated virtual environment:
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 3. Apply Database Migrations
Initialize the SQLite database with all tables:
```powershell
python manage.py migrate
```

---

## 🖥️ Running the Application

Start the local development server:
```powershell
python manage.py runserver 127.0.0.1:8000
```
Open your browser and navigate to: **`http://127.0.0.1:8000/`**

---

## 📖 User Workflow

1. **Dashboard**: Access the central dashboard displaying system metrics, recent reports, and methodology cards.
2. **Select Attainment Type**: Click **Start New Attainment Analysis** or navigate to `/select-mode/`. Select one of the three interactive cards:
   - **70–30 CO–PO Attainment**
   - **60–40 CO–PO Attainment**
   - **LAB Attainment**
   Click **Continue →**.
3. **Dynamic Upload & Configuration**:
   - Drag and drop your raw marks Excel file (`.xlsx` or `.xls`).
   - Review or modify course metadata (Course Code, Name, Regulation, Academic Year, Faculty Name).
   - If **60-40** or **LAB** is selected, enter or adjust Course End Survey formulas.
   - Click **Validate & Process Attainment**.
4. **Processing Screen**: Watch the multi-step real-time progress indicator validate columns, compute marks, evaluate CO/PO attainments, and format Excel workbooks.
5. **Results & Analytics**: Review KPI summaries, interactive **Chart.js Bar & Radar Charts**, and CO attainment levels.
6. **Download Report**: Click **Download Excel Workbook** to download the institutional-grade `.xlsx` file with preserved formulas, borders, merged cells, and embedded charts.

---

## 🧪 Testing & Verification

Run the automated test suite covering all 3 modes:
```powershell
python manage.py test tests
```

Execute the end-to-end user journey script:
```powershell
python tests\verify_e2e_journey.py
```

---

## 🛠️ Troubleshooting

| Issue | Cause | Solution |
| :--- | :--- | :--- |
| `FileNotFoundError` on upload | Temporary upload directory not created | Directories under `media/uploads/` and `media/reports/` are auto-created. Ensure write permissions. |
| `Missing required columns` | Uploaded sheet has mismatched header names | Ensure your input Excel contains the required columns shown in the upload card (e.g. `Hall Ticket`, `MID I`, `MID II`, `End Semester`). |
| Port 8000 already in use | Previous Django server still running | Run on a different port: `python manage.py runserver 127.0.0.1:8080`. |
