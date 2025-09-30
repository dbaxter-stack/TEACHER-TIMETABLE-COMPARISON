# Teacher Timetable Change Report (Streamlit)

A simple browser app for generating a **teachers-only TOC Word report** by comparing `OLD.csv` and `NEW.csv`.

## Quick Start
1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Run the app:
   ```bash
   streamlit run app.py
   ```
3. In the browser:
   - Upload `OLD.csv` and `NEW.csv`
   - Click **Generate Report**
   - Click **Download Word Report**

## CSV Requirements
Your CSVs must contain these columns:
- `Teacher Code`
- `Class Code`
- `Day Number` (integer)
- `Period Code` (e.g., `P1`)
- `Space Code` (room)

## What the report includes
- **Teachers-only clickable Table of Contents**
- For each teacher:
  - **New classes (gained)** — with total periods
  - **Old classes (lost)** — with total periods
  - **Net change** (MORE / FEWER / SAME)
  - **Detailed period changes**:
    - `MOVED: Day X PY (OldRoom) → Day Z PW (NewRoom)` (adds `[room changed]` if needed)
    - `ADDED: Day X PY (Room)`
    - `REMOVED: Day X PY (Room)`
    - `Day X PY: Room Old → New` (room-only change)

> Tip: In Word, right‑click the TOC and choose **Update Field** to refresh links/page numbers.
