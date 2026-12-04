# AttainmentPro — Complete Technical & Functional Documentation

**Unified Outcome-Based Education (OBE) CO–PO Attainment Automation, Machine Learning & AI Accreditation Intelligence Platform**

---

## 1. Project Overview

**AttainmentPro** (powered internally by the **AttainSync OBE Engine**) is a full-stack institutional web platform built to automate **Course Outcome (CO)**, **Program Outcome (PO 1–12)**, and **Program Specific Outcome (PSO 1–3)** attainment calculations under **Washington Accord**, **NBA (National Board of Accreditation – Criterion 3)**, and **NAAC** frameworks.

Faculty traditionally spend days manually splitting mid-term, assignment, PPT, and semester-end totals across 50-to-70+ column Excel spreadsheets, verifying rounding rules, merging Course End Surveys, and preparing NBA CQI documentation. AttainmentPro converts that multi-day manual workflow into an automated pipeline completing end-to-end workbook generation, cohort analytics, and accreditation reporting in seconds.

### Key Capabilities
- **Four Institutional Evaluation Engines:** Unified support for **70–30 Theory**, **60–40 Theory (+ 80:20 Survey)**, **50–50 (MR25 Autonomous)**, and **Laboratory Practical (Lab)** schemes.
- **Exact Excel Parity & Protected View Compatibility:** Writes live Excel formulas alongside pre-cached evaluated values (`apps/core/excel_utils.py`) so spreadsheets display cleanly immediately even in Microsoft Excel Protected View.
- **Optional `Student Name` Hygiene:** Input files that contain only `Roll No / Hall Ticket No` automatically omit the `Name` column from generated output sheets while shifting every Excel formula coordinate dynamically—preventing blank columns.
- **Unsupervised & Predictive ML Pipeline:** Runs `scikit-learn` **K-Means Cohort Clustering**, **2D PCA Visualization**, **Early At-Risk Student Detection**, and **Grading Anomaly Audits**.
- **AI Accreditation Engine:** Provides **Bloom's Taxonomy (L1–L6) & CO Classification**, **NBA Criterion 3 Continuous Quality Improvement (CQI) Action Plans**, and a **RAG-grounded Course Copilot** backed by OpenAI / Google Gemini with a deterministic expert-system fallback.

---

## 2. Project Domains

AttainmentPro spans seven interrelated engineering and academic domains:

1. **Outcome-Based Education (OBE) & Academic Accreditation**
   - Direct attainment modeling (`MID`, `Formative Assessment`, `Assignment`, `PPT Viva`, `SEE`, `Lab Continuous Evaluation`), Indirect Course End Surveys (`80:20` weighting), 3-tier OBE attainment rubrics (`Level 1 / 2 / 3`), and `5 × 15` CO–PO/PSO correlation matrix calculations.
2. **Data Engineering & Spreadsheet Automation**
   - Multi-sheet dynamic header detection, absent flag normalization (`AB`, `-`, blanks), largest-remainder proportional mark allocation, Excel-compatible half-away-from-zero `ROUND` parity, and programmatic styling/chart generation with `OpenPyXL`.
3. **Full-Stack Web Engineering**
   - Modular Django 5 MVT + REST JSON API architecture (`apps/web`, `apps/core`), UUID primary keys, session-based PBKDF2 authentication, CSRF protection, sanitized cross-OS download filenames, and WhiteNoise static asset serving.
4. **Machine Learning & Educational Data Mining**
   - Multi-dimensional student CO vector modeling (`NumPy`), unsupervised cohort segmentation (`KMeans`), dimensionality reduction (`PCA`), rule-based academic risk stratification, and statistical grading discrepancy checks.
5. **Applied Artificial Intelligence & NLP / RAG**
   - Dual-provider LLM orchestration (OpenAI Chat Completions & Google Gemini) paired with deterministic rule-based domain reasoning, Retrieval-Augmented Generation (RAG) context assembly, and Bloom's cognitive verb taxonomy tagging.
6. **Frontend Data Visualization & UI/UX Engineering**
   - Google/Material-inspired glassmorphic light design system using Bootstrap 5.3.3, custom CSS design tokens (`static/css/style.css`), Chart.js v4.4.2 (`Bar`, `Radar`, and `2D PCA Scatter`), and asynchronous Fetch workflows (`static/js/app.js`).
7. **Automated Quality Assurance & Verification**
   - Regression, cell-by-cell mathematical audit, security/auth, form state, and end-to-end integration test suites (`tests/`).

---

## 3. Technology Stack

### Backend & Core Processing
| Layer | Technology / Library | Purpose |
| :--- | :--- | :--- |
| **Web Framework** | Python, **Django >= 5.0.0** | MVT routing, ORM, session auth, CSRF security, JSON APIs |
| **Database** | **SQLite** (`db.sqlite3`) / PostgreSQL (`DATABASE_URL` ready) | Stores `CourseConfig`, `UploadedFile`, `GeneratedReport`, ML/AI JSON snapshots |
| **Spreadsheet Engine** | **OpenPyXL >= 3.1.0**, `et_xmlfile >= 2.0.0` | Workbook creation, live Excel formulas, BarCharts, styling, XML formula value caching |
| **Numerical Computing** | **NumPy >= 1.26.0** | Feature vectors, cohort statistics, mean/min/argmin risk calculations |
| **Machine Learning** | **Scikit-Learn >= 1.4.0** (`KMeans`, `PCA`) | Unsupervised student persona clustering and 2D PCA dimensionality reduction |
| **AI / HTTP Gateway** | **Requests >= 2.31.0**, OpenAI API / Google Gemini API | Live LLM calls (`gpt-4o-mini` / `gemini-1.5-flash`) with offline expert fallback |
| **Production Serving** | **Gunicorn >= 21.2.0**, **WhiteNoise >= 6.6.0** | WSGI HTTP server and compressed static file delivery |

### Frontend & Interactive Visualization
| Layer | Technology / Library | Purpose |
| :--- | :--- | :--- |
| **UI Framework** | **Bootstrap 5.3.3** (CSS & JS Bundle) | Responsive 12-column grid, modals, tables, form controls, alert badges |
| **Design System** | Custom CSS (`static/css/style.css`, CSS Variables) | Mode-color accents (`#1a73e8`, `#059669`, `#0284c7`, `#7c3aed`), cards, steppers |
| **Typography & Icons** | **Google Fonts** (`Inter`, `Outfit`, `Caveat`), **FontAwesome 6.5.2** | Clean UI typography and vector iconography |
| **Data Visualization** | **Chart.js 4.4.2** | CO Attainment Bar Chart, Attainment Radar Chart, and 2D PCA Cluster Scatter Plot |
| **Client Interactivity** | Vanilla **ES6 JavaScript** (`static/js/app.js`, inline template scripts) | Drag-and-drop upload preview, stepped workflow animation, live table search, single-eye password toggle, Fetch API calls for CQI tuning, Copilot chat & Bloom's Classifier |

---

## 4. Repository & Component Architecture

```text
AttainmentPro-(CO-PO) Automation Platform/
├── manage.py                       # Django management CLI
├── requirements.txt                # Python dependencies
├── build.sh / render.yaml          # Deployment build & Render config
├── config/
│   ├── settings.py                 # App registry, SQLite/DATABASE_URL, WhiteNoise, TZ Asia/Kolkata
│   ├── urls.py                     # Root routing (admin/ + apps.web.urls)
│   └── wsgi.py                     # WSGI entrypoint
├── apps/
│   ├── core/                       # Shared ORM models & OpenPyXL XML caching patch
│   │   ├── models.py               # CourseConfig, UploadedFile, GeneratedReport, sanitize_filename()
│   │   └── excel_utils.py          # Protected-view cached formula writer + shared borders/safe_eval_math()
│   ├── mode_70_30/                 # 70-30 Theory Pipeline (excel_reader, calc_engine, excel_writer, report_generator, validator)
│   ├── mode_60_40/                 # 60-40 Theory + 80:20 Survey Pipeline
│   ├── mode_50_50/                 # 50-50 MR25 Autonomous Pipeline
│   ├── mode_lab/                   # Laboratory Attainment + Exit Survey Pipeline
│   ├── ml_engine/                  # clustering.py, risk_predictor.py, anomaly_detector.py, ml_service.py
│   ├── ai_engine/                  # ai_service.py, blooms_classifier.py, cqi_generator.py, rag_copilot.py
│   └── web/                        # views.py, forms.py, urls.py (Web pages + Auth + AI/ML APIs)
├── templates/                      # landing, login, signup, base, dashboard, select_mode, workflow_upload, workflow_process, workflow_results, reports_list
├── static/                         # css/style.css, js/app.js
└── tests/                          # Unit, regression, cell-by-cell mathematical audit & E2E verification tests
```

---

## 5. End-to-End Processing Lifecycle

Every attainment job follows a deterministic multi-stage lifecycle managed across `apps/web/views.py`, `apps/core/models.py`, and the selected mode package:

1. **Authentication & Session Gate (`login_view`, `signup_view`, `@login_required`)**
   - Supports email or username login (`login_view`), creates accounts with Django PBKDF2 SHA-256 hashing (`User.objects.create_user`), and supports `Remember me` session expiry (`0` on browser close vs. `1209600` seconds / 2 weeks).
   - Both `login.html` and `signup.html` wrap password inputs in `.password-input-group` handled by `static/js/app.js` for a single clean visibility eye toggle.
2. **Mode Selection (`select_mode` -> `/select-mode/`)**
   - Displays all four institutional methodologies (`70_30`, `60_40`, `50_50`, `LAB`) alongside their scaling formula and rubric badges defined in `MODE_INFO`.
3. **Configuration & File Upload (`workflow_upload` -> `/upload/<attainment_type>/`)**
   - Form metadata fields (`course_name`, `course_code`, `academic_year`, `regulation`, `year_semester`, `department`, `college_name`, `faculty_name`) start blank so prior defaults never leak into a user's report; if left blank on submit, backend fallbacks apply cleanly.
   - Course End Survey formulas (`survey_co1`–`survey_co5`) are pre-populated for convenience across Theory (`52`-student scale) and Lab (`50`-student scale).
   - Creates linked `CourseConfig` and `UploadedFile` records (`status='uploaded'`, file saved under `media/uploads/`).
4. **Stepped Execution (`workflow_process` -> `/process/<upload_id>/`)**
   - `workflow_process.html` + `app.js` animate the progress stepper and submit `POST` to trigger the corresponding generator:
     - `70_30` → `generate_70_30_report()`
     - `60_40` → `generate_60_40_report()`
     - `50_50` → `generate_50_50_report()`
     - `LAB` → `generate_lab_report()`
5. **Parsing, Proportional Allocation & Formula-Cached Excel Generation**
   - Each mode's `excel_reader` scans sheets dynamically, identifies header rows, normalizes `AB`/absent/blank marks, and detects whether `Student Name` is present.
   - `calc_engine` allocates exam totals into question-level scores (when question-wise columns aren't already present) via constrained **Largest Remainder Proportional Allocation** so sub-question marks sum exactly to the student's raw score without exceeding individual question caps.
   - `excel_writer` writes **Sheet `1`** (detailed student-by-student calculation table with live Excel formulas + optional-Name coordinate shifting) and **Sheet `Attainment of CO`** (CO summary table, clustered OpenPyXL `BarChart`, Indirect Survey where applicable, and `5 × 15` PO/PSO attainment matrix).
   - `apps/core/excel_utils.py` patches `openpyxl.worksheet._writer.write_cell` (`_cached_write_cell`) so every formula cell stores both `<f>formula</f>` and cached `<v>evaluated_value</v>` from `worksheet._formula_values`.
6. **ML & AI Post-Processing & Database Persistence**
   - `GeneratedReport` stores `co_attainments`, `po_attainments`, `ml_insights`, and `ai_insights` as JSON fields alongside the saved `.xlsx` in `media/reports/`.
   - Downloading uses `GeneratedReport.clean_download_name`, which runs `sanitize_filename()` on `course_name` (or `course_code`) to strip illegal OS characters cleanly.
7. **Interactive Analytics, Archive & Follow-up APIs**
   - `workflow_results` renders live KPIs, Chart.js plots, AI CQI, ML cohorts/risk/anomalies, and the RAG Copilot.
   - `reports_list` (`/reports/?mode=...`) provides mode-filtered archive browsing across `All Reports`, `70_30`, `60_40`, `50_50`, and `LAB`.

---

## 6. How Each Component & Mode Works

### 6.1 Core Shared Layer (`apps/core/`)
- **`CourseConfig` (`models.py`)**: UUID primary key, `attainment_type` (`70_30`, `60_40`, `50_50`, `LAB`), institution/course metadata, Course End Survey formulas (`survey_co1`–`survey_co5`, `survey_inputs` JSON), and default mode-specific `5 × 15` `co_po_mapping` initialized automatically in `save()`.
- **`UploadedFile` & `GeneratedReport` (`models.py`)**: Track upload lifecycle (`uploaded` -> `processing` -> `completed` / `failed`), student count, output `.xlsx` path, and JSON snapshots (`co_attainments`, `po_attainments`, `ml_insights`, `ai_insights`).
- **`excel_utils.py`**: Implements `_cached_write_cell`, shared border/alignment constants (`BORDER_THIN`, `BORDER_MEDIUM`, `ALIGN_CENTER`, `ALIGN_LEFT`, `ALIGN_RIGHT`), `style_range()`, `apply_border_range()`, and `safe_eval_math()` (character-whitelisted arithmetic evaluator for Course End Survey expressions).

### 6.2 Mode 1: 70–30 Theory Engine (`apps/mode_70_30/`)
- **Marks Structure:** `MID I` (Max 50: questions `[8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]`), `MID II` (Max 50: `[4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]`), `SEE` (Max 70: `[14, 14, 14, 14, 14]`).
- **CO Question Mapping:**
  - `CO1`: MID I Q1, Q4, Q5, Q9 (Max 20) + SEE Q1 (Max 14)
  - `CO2`: MID I Q2, Q6, Q7, Q10 (Max 20) + SEE Q2 (Max 14)
  - `CO3`: MID I Q3, Q8, Q11 + MID II Q1, Q4, Q9 (Max 20) + SEE Q3 (Max 14)
  - `CO4`: MID II Q2, Q5, Q6, Q10 (Max 20) + SEE Q4 (Max 14)
  - `CO5`: MID II Q3, Q7, Q8, Q11 (Max 20) + SEE Q5 (Max 14)
- **Scaling Formula & Rubric:**
  $$\text{TS} = \text{ROUND}\left(\left(\frac{\text{MID}}{20}\right) \times 30 + \left(\frac{\text{SEE}}{14}\right) \times 70,\; 0\right)$$
  - `TS >= 60` → **Level 3** | `50 <= TS < 60` → **Level 2** | `TS < 50` → **Level 1**
- **Excel Output Upgrades (`excel_writer.py`):** Removed the duplicate `"Average of MID I and MID II"` column and dynamically shifts column coordinates between **58 columns** (when student names are present) and **57 columns** (when `Student Name` is omitted). Includes Course End Survey formulas and `validate_70_30_integrity()`.

### 6.3 Mode 2: 60–40 Theory + Survey Engine (`apps/mode_60_40/`)
- **Marks Structure:** `MID I` (Max 35: `[4, 4, 2, 4, 4, 4, 4, 4, 2, 2, 1]`), `MID II` (Max 35: `[2, 4, 4, 4, 4, 4, 4, 4, 1, 2, 2]`), `PPT Viva` (Max 5, optional/default 5 distributed `[1,1,1,1,1]`), `SEE Part A` (Max 10: `[2,2,2,2,2]`) + `SEE Part B` (Max 50: `[10,10,10,10,10]`). Also supports consolidated university `INT (40)` / `EXT (60)` sheets.
- **Scaling, Rounding & Blending (`calc_engine.py`):**
  - Uses `excel_round(val, 0)` (half away from zero) for `Average of MIDs` and `TS`:
    $$\text{TS} = \text{ROUND}\left(\left(\frac{\text{MID}}{15}\right) \times 40 + \left(\frac{\text{SEE}}{12}\right) \times 60,\; 0\right)$$
  - **Direct + Indirect Blending:** $\text{Final CO} = 0.8 \times \text{Direct Avg} + 0.2 \times \text{Course End Survey}$.
- **Excel Output (`excel_writer.py`):** Dynamically omits the Name column when not supplied in the input (`_col_idx`, `_col_let`, `_shift_coord`, `_f` regex coordinate shifter).

### 6.4 Mode 3: 50–50 MR25 Autonomous Engine (`apps/mode_50_50/`)
- **Input Flexibility (`excel_reader.py`):** Accepts three input formats seamlessly:
  1. Consolidated university `INT` (Max 50) & `EXT` (Max 50) result ledgers (including multi-sheet/subject workbooks like `Input book (50-50).xlsx` with 719 students on `Sheet2` where only `S.No`, `Roll No`, `INT`, `EXT` are provided).
  2. Summary `MID I (40)`, `MID II (40)`, `PPT (10)`, `SEE (50)` tables.
  3. Full pre-populated 70/71-column attainment workbooks.
- **Marks Structure (`calc_engine.py`):**
  - `MID I` (Max 40: `[4, 4, 2, 5, 5, 5, 5, 5, 2, 2, 1]`)
  - `MID II` (Max 40: `[2, 4, 4, 5, 5, 5, 5, 5, 1, 2, 2]`)
  - `PPT Viva` (Max 10: `[2, 2, 2, 2, 2]`)
  - `SEE Part A` (Max 50: `[10, 10, 10, 10, 10]`)
  - Per CO: $\text{MID}_{\max} = 16$, $\text{PPT}_{\max} = 2$, $\text{SEE}_{\max} = 10$.
- **Scaling Formula & Rubric:**
  $$\text{TS} = \text{ROUND}\left(\left(\frac{\text{MID}}{16}\right) \times 40 + \left(\frac{\text{PPT}}{2}\right) \times 10 + \left(\frac{\text{SEE}}{10}\right) \times 50,\; 0\right)$$
  - `TS >= 60` → **Level 3** | `50 <= TS < 60` → **Level 2** | `TS < 50` → **Level 1**
- **Excel Output (`excel_writer.py`):** Generates Sheet `1` (71 columns with Student Name or 70 columns without Name) and Sheet `Attainment of CO` with MR25-aligned formulas under the course details header, BarChart, and PO/PSO matrix.

### 6.5 Mode 4: Laboratory Practical Engine (`apps/mode_lab/`)
- **Marks Structure (`calc_engine.py`, `excel_reader.py`):**
  - Accepts `Int (40)` (or detailed `Viva 10 + Day-to-Day 10 + Internal 10 + Lab Project 10`) and `End Sem (60)`. When `Int (40)` is given, it is split evenly via `excel_round(int_40 / 4.0)` using Excel half-away-from-zero rounding.
- **Rubric & Blending:**
  - Total = `excel_round(Viva + DayToDay + Internal10 + Project10 + EndSem60)` out of 100.
  - **Lab Threshold Rubric:** `Total >= 80` → **Level 3** | `60 <= Total < 80` → **Level 2** | `Total < 60` → **Level 1**.
  - **Final Lab CO:** $\text{Final CO} = 0.8 \times \text{Direct Avg} + 0.2 \times \text{Lab Exit Survey}$ (`safe_eval_survey()`).
- **Excel Output (`excel_writer.py`):** Dynamically writes **19 columns** (with Name) or **18 columns** (without Name) on Sheet `1` plus Sheet `Attainment of CO` with Survey evaluation and `5 × 15` PO/PSO table.

---

## 7. Machine Learning & AI Algorithms (Backend & Frontend)

### 7.1 Backend Machine Learning Engine (`apps/ml_engine/`)

#### A. Feature Vector Construction (`ml_service.py`)
`generate_comprehensive_ml_insights(students, mode, co_stats)` constructs a **5-dimensional attainment vector** $\mathbf{x}_i = [\text{CO1}_i, \text{CO2}_i, \text{CO3}_i, \text{CO4}_i, \text{CO5}_i]$ for every student:
- Uses computed `ts_list` / `co{1..5}_ts` scores directly when available.
- When only consolidated exam marks exist, synthesizes balanced 0–100 CO vectors weighted by the active mode (`70_30`, `60_40`, `50_50`, or `LAB`).

#### B. K-Means Cohort Clustering + 2D PCA Projection (`clustering.py`)
`perform_cohort_clustering(students_co_features, student_identifiers, n_clusters=4)`:
1. **Unsupervised K-Means (`sklearn.cluster.KMeans`)**:
   - Fits `KMeans(n_clusters=min(4, max(1, N)), random_state=42, n_init='auto')` on the $N \times 5$ matrix $X$.
2. **Centroid Ranking & Persona Assignment**:
   - Computes the mean attainment of each cluster centroid and sorts descending (`np.argsort(centroid_means)[::-1]`).
   - Automatically maps ranked clusters to four interpretable pedagogical personas (`PERSONA_DEFINITIONS`):
     - **Advanced Achievers** (`#10b981`, Green) — *High Bloom Cognitive Mastery*
     - **Core Application Learners** (`#3b82f6`, Blue) — *Proficient Application*
     - **Borderline Achievers** (`#f59e0b`, Amber) — *Targeted Push Needed*
     - **Foundational Support Required** (`#ef4444`, Red) — *Priority Remedial Attention*
3. **2D Principal Component Analysis (`sklearn.decomposition.PCA`)**:
   - Reduces 5-dimensional CO vectors to 2D coordinates `(x, y)` via `PCA(n_components=2, random_state=42).fit_transform(X)` for visualization (with a deterministic fallback for $N < 2$).

#### C. Predictive Early At-Risk Engine (`risk_predictor.py`)
`predict_student_risk(students_data)` computes per-student `mean_score = np.mean(co_scores)`, `min_score = np.min(co_scores)`, and `weakest_co = f"CO{np.argmin(co_scores) + 1}"`, then applies multi-criteria stratification:
- **High Risk (`Critical Attention`):** $\ge 2$ outcomes below `50%` (Level 1) **or** `mean_score < 48%`.
- **Moderate Risk (`Borderline Vulnerable`):** $1$ outcome below `50%`, **or** $\ge 2$ outcomes in `50%–59%` (Level 2), **or** `mean_score < 58%`.
- **Low Risk (`On Track`):** All remaining students.
- Outputs priority-sorted remediation rosters (`High Risk` first, ascending `mean_score`) and `co_struggle_distribution`.

#### D. Grading & Score Anomaly Detector (`anomaly_detector.py`)
`detect_grading_anomalies(students_data)` audits each student record across three statistical rules:
1. **Internal Exam Score Divergence (`Warning`):** Triggers when both `MID I > 0` and `MID II > 0` and $\frac{|\text{MID I} - \text{MID II}|}{\max\_\text{mid}} \ge 0.55$ ($\max\_\text{mid} \in \{35, 50\}$).
2. **Internal–External Discrepancy:**
   - **High (`#ef4444`):** Average internal $\ge 80\%$ paired with SEE $\le 30\%$ (flags possible rote coaching / grading inflation or exam distress).
   - **Info (`#3b82f6`):** Average internal $\le 30\%$ paired with SEE $\ge 80\%$ (marks strong external recovery).
3. **Out-of-Bounds Integrity (`Critical`, `#dc2626`):** Flags marks outside permitted ranges (`MID I/II ∈ [0, 50]`, `SEE ∈ [0, 70]`, `Internal ∈ [0, 40]`).

---

### 7.2 Backend Artificial Intelligence Engine (`apps/ai_engine/`)

#### A. Dual-Mode LLM Gateway (`ai_service.py`)
`query_llm(prompt, system_instruction, fallback_generator, max_tokens)`:
1. If `OPENAI_API_KEY` is configured → calls OpenAI-compatible `/chat/completions` (`AI_MODEL_NAME`, default `gpt-4o-mini`, `temperature=0.4`, 15s timeout).
2. Else if `GEMINI_API_KEY` is configured → calls Google Gemini `gemini-1.5-flash:generateContent` (`temperature=0.4`, 15s timeout).
3. If no key is provided or a remote call fails → seamlessly executes the deterministic **`AttainSync OBE Intelligence Engine`** fallback (`source='expert_system'`), guaranteeing zero downtime in air-gapped or local college labs.

#### B. Bloom's Taxonomy & CO Classifier (`blooms_classifier.py`)
`classify_question_text(question_text)` parses any exam/assignment prompt:
- Tokenizes lowercase words via regex (`\b[a-z]{3,}\b`) and checks against curated cognitive verb lexicons across **Revised Bloom's Levels `L6` down to `L1`** (`Creating` → `Evaluating` → `Analyzing` → `Applying` → `Understanding` → `Remembering`), prioritizing higher-order cognitive demands first.
- Falls back to leading-phrase pattern matching (`"what is"`, `"explain"`, `"solve"`, `"compare"`, `"design"`, etc.) when no explicit verb intersects.
- Assigns cognitive complexity (`Foundational`, `Intermediate`, `Advanced`, `Expert`), badge color, matched action verbs, and recommended outcome (`CO1`–`CO5`).

#### C. Continuous Quality Improvement (CQI) Generator (`cqi_generator.py`)
`generate_cqi_action_plan(course_name, course_code, co_attainments, po_attainments, target_threshold=2.0)`:
- Evaluates every outcome (`CO1`–`CO5`) against the configurable `target_threshold` (`1.0`–`3.0`), computing `gap = target_threshold - val`.
- Generates an NBA Criterion 3 / NAAC-formatted Markdown report featuring an Attainment Gap Analysis Table, targeted pedagogical remediation for gap COs, sustenance actions when all targets are met, and PO/PSO impact analysis (highlighting POs `< 1.8`).

#### D. RAG Course Copilot (`rag_copilot.py`)
`ask_course_copilot(query, report_data)`:
1. **Retrieval & Grounding Context (`build_course_knowledge_context`)**: Assembles a structured text knowledge base from `CourseConfig` metadata, `CO1–CO5` averages & Level 1/2/3 percentages, `PO/PSO` scores, ML risk summary, top 5 at-risk students (Hall Ticket + weakest CO), and K-Means cohort distribution.
2. **Generation**: Passes `KNOWLEDGE BASE CONTEXT` + faculty question to `query_llm` (instructed to cite only retrieved numbers/IDs) or uses intent-matched fallback reasoning (`lowest/weakest`, `risk/remedial`, `po/program outcome`, `summary/overview`).

---

### 7.3 Frontend Visualizations & Async AI/ML Architecture
- **Chart.js Bar & Radar (`static/js/app.js`):** Renders `coAttainmentBarChart` (`type: 'bar'`, scale `0.0–3.0`, step `0.5`) and `coAttainmentRadarChart` (`type: 'radar'`) from server-serialized `co_labels_json` and `co_values_json`.
- **Chart.js 2D PCA Cluster Scatter (`templates/workflow_results.html`):** Plots `cohortScatterChart` (`type: 'scatter'`) directly from `clustering_json.scatter_points`, grouping points into color-coded persona datasets with interactive student tooltips (`roll_no`, `name`, `mean_score%`, `persona_title`).
- **Async Fetch + CSRF API Endpoints (`apps/web/urls.py` & `views.py`):**
  - `POST /api/ai/cqi/<uuid:report_id>/` (`api_ai_cqi`): Dynamically re-tunes the target threshold (`1.0`–`3.0`), persists `report.ai_insights`, and updates the DOM without page reload; paired with `navigator.clipboard.writeText()` for one-click Copy Plan.
  - `POST /api/ai/chat/<uuid:report_id>/` (`api_ai_chat`): Drives the **AttainSync Course Copilot** chat interface and quick-prompt pills.
  - `POST /api/ai/classify-question/` (`api_ai_classify_question`): Powers the global sidebar **AI Bloom's Taxonomy & CO Classifier** modal in `templates/base.html`.
  - `GET /api/ml/insights/<uuid:report_id>/` (`api_ml_insights`): Exposes the persisted ML clustering, risk, and anomaly JSON snapshot.

---

## 8. Database Schema (`apps/core/models.py`)

1. **`CourseConfig`**: Stores UUID `id`, `attainment_type` (`70_30` / `60_40` / `50_50` / `LAB`), course/college/faculty metadata, `total_students`, `survey_co1`–`survey_co5`, `survey_inputs` (`JSONField`), `year_admitted`, `class_name`, and `co_po_mapping` (`5 × 15` `JSONField`).
2. **`UploadedFile`**: Linked via `ForeignKey(CourseConfig)` (`related_name='uploads'`), storing uploaded `.xlsx`/`.xls` file, `original_filename`, processing `status`, `student_count`, and `error_message`.
3. **`GeneratedReport`**: Linked `OneToOneField(UploadedFile)` + `ForeignKey(CourseConfig)`, storing generated workbook `file` (`media/reports/`), `filename`, `co_attainments`, `po_attainments`, `ml_insights`, and `ai_insights`, plus `@property clean_download_name`.

---

## 9. Verification & Automated Testing (`tests/`)

The platform is verified using Django's test runner (`python manage.py test tests`) covering:
- **Regression & Cell-by-Cell Audits:** `test_70_30_regression.py`, `test_60_40_regression.py`, `test_50_50_regression.py`, `test_lab_regression.py`, `cell_by_cell_validator.py`, `independent_audit_engine.py`, `test_audit_suite.py` (verifying duplicate column removal, optional Name shifting, formula integrity, and reference output parity).
- **Workflow, UI & Auth Suites:** `test_unified_workflow.py`, `test_mode_switching.py`, `test_upload_form_clean.py`, `test_password_visibility.py`, `test_ml_ai_features.py`, and `verify_e2e_journey.py` — **48 automated tests passing** alongside `python manage.py check` (`0` issues).
