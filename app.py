"""Web front end for the clinic call scheduler (Streamlit).

Run locally:   streamlit run app.py
The scheduling logic lives in call_scheduler.py (unchanged from the desktop app).
Each run works in its own temporary folder; nothing uploaded is stored.
"""
import io
import tempfile
import zipfile
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

import call_scheduler as cs

HERE = Path(__file__).parent
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
TEMPLATES = [('Doctors', 'Doctors_Template.csv'), ('Holidays', 'Holidays_Template.csv'),
             ('Requests', 'Requests_Template.csv')]

st.set_page_config(page_title='Clinic Call Scheduler', page_icon='📅', layout='wide')


def save(upload, folder: Path, name: str):
    """Write an uploaded file into the run folder; return its path (or None)."""
    if upload is None:
        return None
    path = folder / name
    path.write_bytes(upload.getvalue())
    return path


def build(doctors_up, holidays_up, requests_up, year, min_spacing, start_d, end_d, restarts, seed):
    """Run the scheduler exactly as the desktop app did; return results to show and download."""
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        doc_path = save(doctors_up, folder, 'Doctors.csv')
        hol_path = save(holidays_up, folder, 'Holidays.csv')
        req_path = save(requests_up, folder, 'Requests.csv')

        doctors = cs.load_doctors(doc_path)
        holidays = cs.load_holidays(hol_path, year) if hol_path else set()
        holiday_details = cs.load_holiday_details(hol_path, year) if hol_path else []
        requests = cs.load_requests(req_path) if req_path else {}

        names = {d.name for d in doctors}
        unknown = sorted(n for n in requests if n not in names)

        slots = cs.build_slots(year, holidays, start_date=start_d, end_date=end_d)
        if not slots:
            raise ValueError('There are no call days between the start and end dates.')
        assigned, totals, kc, mc = cs.make_assignments(
            doctors=doctors, slots=slots, min_spacing_days=min_spacing,
            restarts=restarts, seed=seed, requests=requests)
        errors = cs.validate(doctors, slots, assigned, requests, min_spacing)

        sc, tc, xp = cs.write_outputs(str(folder / 'call_schedule'), year, doctors, holidays,
                                      assigned, holiday_details)

        cal_zip = io.BytesIO()
        with zipfile.ZipFile(cal_zip, 'w', zipfile.ZIP_DEFLATED) as z:
            for f in sorted((folder / 'doctor_calendars').glob('*.ics')):
                z.write(f, f.name)

        return {
            'year': year,
            'slots': len(slots),
            'errors': errors,
            'unknown': unknown,
            'files': {
                'excel': Path(xp).read_bytes() if xp else None,
                'schedule': Path(sc).read_bytes(),
                'tally': Path(tc).read_bytes(),
                'master': (folder / 'call_schedule_master.ics').read_bytes(),
                'calendars': cal_zip.getvalue(),
            },
        }


# ----------------------------------------------------------------------------- sidebar
with st.sidebar:
    st.header('Files')
    doctors_up = st.file_uploader('Doctors (.csv)', type=['csv'],
                                  help='Columns: Doctor, Day off, FTE. Day off can be blank or several days, e.g. "Tue/Thu".')
    holidays_up = st.file_uploader('Holidays (.csv, optional)', type=['csv'],
                                   help='Columns: Holidays, Date. Holidays are left off the schedule and listed '
                                        'on the Holidays tab of the Excel file to assign by hand.')
    requests_up = st.file_uploader('Vacations and requests (.csv, optional)', type=['csv'],
                                   help='Columns: Doctor, Start Date, End Date. No call is given on these days.')
    st.divider()
    st.caption('Templates')
    for label, name in TEMPLATES:
        st.download_button(f'{label} template', (HERE / name).read_bytes(), name, mime='text/csv')

# ----------------------------------------------------------------------------- main
st.title('📅 Clinic Call Scheduler')
st.caption('Uploads are used only for this run and are not stored.')

tab_build, tab_help = st.tabs(['Build schedule', 'Help'])

with tab_build:
    c1, c2, c3, c4 = st.columns(4)
    year = c1.number_input('Year', min_value=2000, max_value=2100, value=date.today().year + 1, step=1)
    min_spacing = c2.number_input('Min spacing (days)', min_value=0, max_value=14, value=3, step=1,
                                  help='Smallest gap between two calls for the same doctor.')
    use_range = c3.checkbox('Only part of the year')
    start_d = end_d = None
    if use_range:
        d1, d2 = st.columns(2)
        start_d = d1.date_input('Start date', value=date(int(year), 1, 1))
        end_d = d2.date_input('End date', value=date(int(year), 12, 31))

    with st.expander('Advanced'):
        a1, a2 = st.columns(2)
        restarts = a1.number_input('Attempts', min_value=50, max_value=5000, value=500, step=50,
                                   help='How many schedules to try; the fairest one is kept. More is slower.')
        seed = a2.number_input('Random seed', min_value=0, value=12345, step=1,
                               help='The same files and seed always give the same schedule. '
                                    'Change it to get a different, equally valid one.')

    if st.button('Generate schedule', type='primary'):
        if doctors_up is None:
            st.warning('Upload the Doctors CSV in the sidebar first.')
        elif use_range and (start_d.year != year or end_d.year != year):
            st.warning('The start and end dates must be in the year chosen above.')
        elif use_range and end_d < start_d:
            st.warning('The end date is before the start date.')
        else:
            with st.spinner('Building the schedule...'):
                try:
                    st.session_state['res'] = build(doctors_up, holidays_up, requests_up, int(year),
                                                    int(min_spacing), start_d, end_d, int(restarts), int(seed))
                except Exception as e:
                    st.session_state.pop('res', None)
                    st.error(f'Could not build the schedule: {e}')

    res = st.session_state.get('res')
    if res:
        if res['errors']:
            st.error(f"{len(res['errors'])} rule problem(s) found:")
            st.code('\n'.join(res['errors'][:20]))
        else:
            st.success(f"Schedule built: all {res['slots']} call shifts covered and every rule checked.")
        if res['unknown']:
            st.warning('These names in the requests file are not in the doctors file, so their requests were '
                       'ignored: ' + ', '.join(res['unknown']))

        f, y = res['files'], res['year']
        b1, b2, b3, b4, b5 = st.columns(5)
        if f['excel']:
            b1.download_button('Excel workbook', f['excel'], f'Call_schedule_{y}.xlsx', mime=XLSX, type='primary')
        b2.download_button('Schedule CSV', f['schedule'], 'call_schedule_schedule.csv', mime='text/csv')
        b3.download_button('Tally CSV', f['tally'], 'call_schedule_tally.csv', mime='text/csv')
        b4.download_button('Master calendar', f['master'], 'call_schedule_master.ics', mime='text/calendar')
        b5.download_button('Doctor calendars (.zip)', f['calendars'], 'doctor_calendars.zip', mime='application/zip')

        tally = pd.read_csv(io.BytesIO(f['tally']))
        st.subheader('Totals')
        st.dataframe(tally[['Doctor', 'FTE', 'Annual Mon-Thu', 'Annual Friday', 'Annual Weekend', 'Annual Total']],
                     use_container_width=True, hide_index=True)

        sched = pd.read_csv(io.BytesIO(f['schedule']))
        st.subheader('Schedule')
        who = st.selectbox('Show', ['Everyone'] + sorted(sched['Doctor'].unique()))
        if who != 'Everyone':
            sched = sched[sched['Doctor'] == who]
        st.dataframe(sched, use_container_width=True, hide_index=True)

with tab_help:
    st.markdown('''
**Steps**
1. Upload the **Doctors** CSV (required), and the **Holidays** and **Vacations and requests** CSVs if you have them.
   Templates are in the sidebar.
2. Set the year and the minimum spacing, then press **Generate schedule**.
3. Download the Excel workbook. Assign the holidays by hand on its **Holidays** tab.

**Doctors file**

| Doctor | Day off | FTE |
|---|---|---|
| Doctor A | Monday | 1 |
| Doctor B | Tue/Thu | 0.6 |
| Doctor C |  | 1 |

*Day off* may be blank, one day, or several (Mon, Tue/Thu, "Monday, Friday"). A Friday day off still allows Friday call.
*FTE* sets each doctor's share of call; blank means 1.

**Holidays file**: columns *Holidays* (name) and *Date* (e.g. 07/04/2027). A holiday on a Saturday or Sunday
takes the whole weekend off the schedule.

**Requests file**: columns *Doctor*, *Start Date*, *End Date*. Names must match the doctors file exactly.

**How call is shared out**
- Call types: Mon-Thu, Friday, and weekend (Saturday + Sunday together).
- Each doctor gets a share of each type in proportion to FTE.
- No call on a day off, on a requested day, or within the minimum spacing of another call.
- No weekday call in the same week as a Friday or weekend call, and never Friday plus the same weekend.
- A doctor's weekends are spread out across the year where possible, and calls in the same month are kept low.

**Downloads**: the Excel workbook (Schedule, Tally, Holidays and Inputs tabs), the schedule and tally as CSV,
one calendar file with everyone, and a zip of one calendar file per doctor to import into Outlook, Google or Apple Calendar.
''')
