# Clinic Call Scheduler

Builds a year of FTE-weighted doctor call (Mon-Thu, Friday, weekend) with day-off, request,
spacing and same-week rules, and writes an Excel workbook, CSVs and calendar files.

**Use it through the website** (no coding needed). See the *Help* tab in the app.

| File | What it is |
|---|---|
| `app.py` | The website (Streamlit) |
| `call_scheduler.py` | The scheduler itself (also runs from the command line) |
| `*_Template.csv` | Column layouts for the doctors, holidays and requests files |

Uploaded files are used for one run and not stored.

## Command line (optional)
```bash
pip install -r requirements.txt
python call_scheduler.py --help
streamlit run app.py
```
