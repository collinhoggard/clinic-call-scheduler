#!/usr/bin/env python3
"""Call scheduler v5: FTE-weighted fairness with day-off, request, spacing, and anti-clustering rules."""
import argparse, csv, os, random
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple

DAY_NAMES=["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]

# Cached holiday names/dates so GUI calls using the legacy write_outputs signature
# can still populate the Holidays worksheet.
_LOADED_HOLIDAY_DETAILS = []
KINDS=("weekday","friday","weekend")

@dataclass(frozen=True)
class Doctor:
    name:str
    days_off:Tuple[int,...]
    fte:float=1.0

    @property
    def day_off(self):
        """Backward-compatible view for older code; returns the sole day off, if exactly one."""
        return self.days_off[0] if len(self.days_off)==1 else None

def read_csv_rows(path):
    with open(path,"r",newline="",encoding="utf-8-sig") as f: return list(csv.DictReader(f))

def parse_days_off(raw):
    """Parse one or more fixed days off from flexible CSV text."""
    raw=(raw or "").strip()
    if not raw or raw.lower() in {"none","no","n/a","na","varies","variable"}:
        return tuple()

    aliases={
        "m":0,"mon":0,"monday":0,
        "tu":1,"tue":1,"tues":1,"tuesday":1,
        "w":2,"wed":2,"weds":2,"wednesday":2,
        "th":3,"thu":3,"thur":3,"thurs":3,"thursday":3,
        "f":4,"fri":4,"friday":4,
        "sa":5,"sat":5,"saturday":5,
        "su":6,"sun":6,"sunday":6,
    }
    # Accept slash, comma, semicolon, ampersand, plus, or whitespace separators.
    cleaned=raw.lower().replace("&",",").replace("+",",").replace("/",",").replace(";",",")
    tokens=[]
    for part in cleaned.split(","):
        tokens.extend(part.split())
    days=[]
    unknown=[]
    for token in tokens:
        token=token.strip().rstrip(".")
        if not token: continue
        if token in aliases:
            days.append(aliases[token])
        else:
            unknown.append(token)
    if unknown:
        raise ValueError(f"Unrecognized day-off value '{raw}' (unrecognized: {', '.join(unknown)})")
    return tuple(sorted(set(days)))

def load_doctors(path):
    out=[]
    for r in read_csv_rows(path):
        name=(r.get("Doctor") or "").strip(); raw=(r.get("Day off") or "").strip(); fr=(r.get("FTE") or "1").strip()
        if not name: continue
        try: fte=float(fr)
        except ValueError: fte=1.0
        if fte<=0: raise ValueError(f"FTE must be > 0 for {name}")
        days_off=parse_days_off(raw)
        out.append(Doctor(name,days_off,fte))
    if not out: raise ValueError("No doctors found")
    return out

def parse_date_flexible(s):
    for fmt in ("%m/%d/%Y","%m/%d/%y","%Y-%m-%d","%m-%d-%Y"):
        try:return datetime.strptime(s.strip(),fmt).date()
        except ValueError:pass
    raise ValueError(f"Cannot parse date: {s}")

def load_holidays(path,year):
    global _LOADED_HOLIDAY_DETAILS
    _LOADED_HOLIDAY_DETAILS = []
    if not path or not os.path.exists(path):return set()
    ans=set()
    for r in read_csv_rows(path):
        raw=(r.get("Date") or r.get("date") or "").strip()
        if raw:
            try:d=parse_date_flexible(raw)
            except ValueError:continue
            if d.year==year:
                ans.add(d)
                name=(r.get("Holidays") or r.get("Holiday") or r.get("Name") or "Holiday").strip()
                _LOADED_HOLIDAY_DETAILS.append((name or "Holiday", d))
    _LOADED_HOLIDAY_DETAILS.sort(key=lambda x:x[1])
    return ans

def load_holiday_details(path, year):
    """Return holiday rows as (name, date) for the manual-coverage Excel tab."""
    details = []
    if not path or not os.path.exists(path):
        return details
    for r in read_csv_rows(path):
        name = (r.get("Holidays") or r.get("Holiday") or r.get("Name") or "Holiday").strip()
        raw = (r.get("Date") or r.get("date") or "").strip()
        if not raw:
            continue
        try:
            d = parse_date_flexible(raw)
        except ValueError:
            continue
        if d.year == year:
            details.append((name or "Holiday", d))
    return sorted(details, key=lambda x: x[1])

def load_requests(path):
    ans=defaultdict(list)
    if not path or not os.path.exists(path):return ans
    for r in read_csv_rows(path):
        n=(r.get("Doctor") or "").strip(); a=(r.get("Start Date") or "").strip(); b=(r.get("End Date") or "").strip()
        if n and a and b:
            try:
                x,y=parse_date_flexible(a),parse_date_flexible(b)
                if y<x:x,y=y,x
                ans[n].append((x,y))
            except ValueError:pass
    return ans

def build_slots(year,holidays,start_date=None,end_date=None):
    slots=[]; cur=start_date or date(year,1,1); lim=end_date or date(year,12,31)
    while cur<=lim:
        wd=cur.weekday()
        if cur not in holidays:
            if wd<=3: slots.append((cur,cur,"weekday"))
            elif wd==4: slots.append((cur,cur,"friday"))
            elif wd==5:
                sun=cur+timedelta(days=1)
                # Preserve prior behavior: a holiday on either Sat or Sun removes the whole weekend slot.
                if sun<=lim and sun not in holidays: slots.append((cur,sun,"weekend"))
        cur+=timedelta(days=1)
    return slots

def overlaps(a,b,c,d): return max(a,c)<=min(b,d)

def iso_week_key(d):
    x=d.isocalendar(); return (x.year,x.week)

def gap_days(a_start,a_end,b_start,b_end):
    if overlaps(a_start,a_end,b_start,b_end):return -1
    if b_start>a_end:return (b_start-a_end).days
    return (a_start-b_end).days

def base_eligible(doc,start,end,kind,assigned,requests,min_spacing_days,strict_week=True):
    for a,b in requests.get(doc.name,[]):
        if overlaps(start,end,a,b):return False
    # Day off applies to Mon-Thu and weekends; Friday remains eligible when Friday is normal day off.
    cur=start
    while cur<=end:
        if cur.weekday() in doc.days_off:
            if not (kind=="friday" and cur.weekday()==4):return False
        cur+=timedelta(days=1)
    # Same-week anti-clustering: no weekday plus Fri/weekend, and never Fri + same weekend.
    new_week=iso_week_key(start)
    for ps,pe,pk in assigned[doc.name]:
        if overlaps(start,end,ps,pe):return False
        if gap_days(ps,pe,start,end) < min_spacing_days:return False
        if strict_week and iso_week_key(ps)==new_week:
            if kind!=pk and ({kind,pk}&{"friday","weekend"}):return False
    return True

def make_assignments(doctors,slots,min_spacing_days=2,restarts=2000,seed=12345,requests=None):
    requests=requests or {}; rng=random.Random(seed); total_fte=sum(d.fte for d in doctors)
    kind_totals={k:sum(1 for s in slots if s[2]==k) for k in KINDS}
    targets={d.name:{k:d.fte/total_fte*kind_totals[k] for k in KINDS} for d in doctors}
    total_targets={d.name:d.fte/total_fte*len(slots) for d in doctors}
    best=None; best_score=float("inf")
    # Harder categories first; dates within each category shuffled each restart.
    for attempt in range(restarts):
        assigned=defaultdict(list); kc=defaultdict(lambda:defaultdict(int)); mc=defaultdict(lambda:defaultdict(int)); totals=defaultdict(int)
        groups={k:[s for s in slots if s[2]==k] for k in KINDS}
        for g in groups.values():rng.shuffle(g)
        order=groups["weekend"]+groups["friday"]+groups["weekday"]
        possible=True
        for start,end,kind in order:
            month=start.month
            cand=[]
            for d in doctors:
                if not base_eligible(d,start,end,kind,assigned,requests,min_spacing_days,strict_week=True):continue
                # Primary: normalized category load relative to FTE target.
                kt=max(targets[d.name][kind],0.001); tt=max(total_targets[d.name],0.001)
                cat_ratio=(kc[d.name][kind]+1)/kt
                total_ratio=(totals[d.name]+1)/tt
                # Secondary: avoid stacking same type / total in a month.
                month_kind=mc[(d.name,month)][kind]
                month_total=mc[(d.name,month)]["total"]
                # Soft weekend-spacing preference. This does NOT make a doctor ineligible;
                # it simply prefers to spread a doctor's weekend assignments across the year.
                weekend_spacing_penalty = 0
                if kind == "weekend":
                    prior_weekends = [prev_start for prev_start, _, prev_kind in assigned[d.name] if prev_kind == "weekend"]
                    if prior_weekends:
                        closest_month_gap = min(
                            abs((start.year - prev.year) * 12 + (start.month - prev.month))
                            for prev in prior_weekends
                        )
                        if closest_month_gap <= 1:
                            weekend_spacing_penalty = 3
                        elif closest_month_gap == 2:
                            weekend_spacing_penalty = 2
                        elif closest_month_gap == 3:
                            weekend_spacing_penalty = 1

                # FTE/category fairness stays primary. Weekend spacing is a secondary preference,
                # ahead of ordinary monthly clustering but never a hard constraint.
                key=(cat_ratio, weekend_spacing_penalty, month_kind, total_ratio, month_total, rng.random())
                cand.append((key,d))
            if not cand:
                possible=False; break
            cand.sort(key=lambda x:x[0]); chosen=cand[0][1]
            assigned[chosen.name].append((start,end,kind)); kc[chosen.name][kind]+=1; totals[chosen.name]+=1
            mc[(chosen.name,month)][kind]+=1; mc[(chosen.name,month)]["total"]+=1
        if not possible:continue
        # Score deviations from FTE targets; Fri/weekend weighted more heavily, plus monthly clustering.
        score=0.0
        for d in doctors:
            score+=2*((totals[d.name]-total_targets[d.name])**2)
            for k,w in (("weekday",1),("friday",6),("weekend",6)):
                score+=w*((kc[d.name][k]-targets[d.name][k])**2)
            for m in range(1,13):
                c=mc[(d.name,m)]["total"]
                if c>1:score+=2.5*(c-1)**2

            # Prefer wider separation between multiple weekend assignments. Adjacent-month
            # weekends receive the strongest penalty, but remain allowed when needed.
            weekend_starts = sorted(s for s, _, k in assigned[d.name] if k == "weekend")
            for i in range(len(weekend_starts)):
                for j in range(i + 1, len(weekend_starts)):
                    gap = abs((weekend_starts[j].year - weekend_starts[i].year) * 12 +
                              (weekend_starts[j].month - weekend_starts[i].month))
                    if gap <= 1:
                        score += 30.0
                    elif gap == 2:
                        score += 10.0
                    elif gap == 3:
                        score += 3.0
        if score<best_score:
            best_score=score; best=(assigned,totals,kc,mc)
    if best is None:
        raise RuntimeError("Could not generate a valid schedule. Try --min-spacing 1 or increase --restarts; also check requests/day-off constraints.")
    return best

def write_ics_file(filepath,events,calendar_name="Call Schedule"):
    lines=["BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//Call Scheduler v5//EN",f"X-WR-CALNAME:{calendar_name}","CALSCALE:GREGORIAN","METHOD:PUBLISH"]
    stamp=datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    for e in events:
        s=datetime.strptime(e["Date"],"%Y-%m-%d").date(); en=datetime.strptime(e["End Date"],"%Y-%m-%d").date()+timedelta(days=1)
        ss=s.strftime("%Y%m%d"); es=en.strftime("%Y%m%d"); safe=e['Doctor'].replace(' ','_')
        lines += ["BEGIN:VEVENT",f"UID:call-{ss}-{safe}@callscheduler",f"DTSTAMP:{stamp}",f"DTSTART;VALUE=DATE:{ss}",f"DTEND;VALUE=DATE:{es}",f"SUMMARY:Call: {e['Doctor']}",f"DESCRIPTION:Call Shift Type: {e['Type'].capitalize()}","STATUS:CONFIRMED","END:VEVENT"]
    lines.append("END:VCALENDAR")
    with open(filepath,"w",encoding="utf-8",newline="") as f:f.write("\r\n".join(lines)+"\r\n")

def write_outputs(prefix,year,doctors,holidays,assigned,holiday_details=None):
    # The GUI historically calls this function without holiday_details.
    # Fall back to the details cached by load_holidays() so the Holidays tab
    # is populated in both GUI/app and command-line use.
    if holiday_details is None:
        holiday_details = list(_LOADED_HOLIDAY_DETAILS)
    pp=Path(prefix); sc=pp.with_name(pp.name+"_schedule.csv"); tc=pp.with_name(pp.name+"_tally.csv"); xp=pp.parent / f"Call_schedule_{year}.xlsx"
    rows=[]
    for d in doctors:
        for s,e,k in sorted(assigned[d.name]):rows.append({"Date":s.isoformat(),"End Date":e.isoformat(),"Day":DAY_NAMES[s.weekday()],"Type":k,"Doctor":d.name})
    rows.sort(key=lambda r:(r["Date"],r["Doctor"]))
    with open(sc,"w",newline="",encoding="utf-8") as f:
        w=csv.DictWriter(f,fieldnames=["Date","End Date","Day","Type","Doctor"]);w.writeheader();w.writerows(rows)
    write_ics_file(pp.with_name(pp.name+"_master.ics"),rows,"Master Call Schedule")
    idir=pp.parent/"doctor_calendars";idir.mkdir(exist_ok=True)
    for d in doctors:write_ics_file(idir/f"{d.name.replace(' ','_')}_call_schedule.ics",[r for r in rows if r["Doctor"]==d.name],f"Call Schedule - {d.name}")
    monthly=defaultdict(lambda:defaultdict(lambda:defaultdict(int)))
    for d in doctors:
        for s,e,k in assigned[d.name]:monthly[d.name][s.month][k]+=1;monthly[d.name][s.month]["total"]+=1
    mn=["January","February","March","April","May","June","July","August","September","October","November","December"]
    fields=["Doctor","FTE"]
    for n in mn:fields += [f"{n} Mon-Thu",f"{n} Friday",f"{n} Weekend",f"{n} Total"]
    fields += ["Annual Mon-Thu","Annual Friday","Annual Weekend","Annual Total"]
    tally=[]
    for d in doctors:
        r={"Doctor":d.name,"FTE":d.fte}
        for m,n in enumerate(mn,1):
            for key,label in (("weekday","Mon-Thu"),("friday","Friday"),("weekend","Weekend"),("total","Total")):r[f"{n} {label}"]=monthly[d.name][m][key]
        r["Annual Mon-Thu"]=sum(monthly[d.name][m]["weekday"] for m in range(1,13));r["Annual Friday"]=sum(monthly[d.name][m]["friday"] for m in range(1,13));r["Annual Weekend"]=sum(monthly[d.name][m]["weekend"] for m in range(1,13));r["Annual Total"]=sum(monthly[d.name][m]["total"] for m in range(1,13));tally.append(r)
    with open(tc,"w",newline="",encoding="utf-8") as f:w=csv.DictWriter(f,fieldnames=fields);w.writeheader();w.writerows(tally)
    # OpenPyXL Workbook - restored original formatted layout
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, Side
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "Schedule"

        schedule_fields = ["Date", "End Date", "Day", "Type", "Doctor"]
        ws.append(schedule_fields)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        for row in rows:
            ws.append([row[field] for field in schedule_fields])

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col in range(1, len(schedule_fields) + 1):
            ws.column_dimensions[get_column_letter(col)].width = 16

        # Tally Sheet - original grouped formatting
        ws = wb.create_sheet("Tally")
        ws.views.sheetView[0].showGridLines = True

        thin_border = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )
        thick_border = Border(
            left=Side(style="medium", color="000000"),
            right=Side(style="medium", color="000000"),
            top=Side(style="medium", color="000000"),
            bottom=Side(style="medium", color="000000"),
        )
        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center")
        bold_font = Font(bold=True, size=10)
        regular_font = Font(size=10)

        def get_initials(name: str) -> str:
            parts = name.strip().split()
            if len(parts) == 1:
                return parts[0][:2].upper()
            return "".join(part[0].upper() for part in parts if part)

        months_short = ["Jan", "Feb", "Mar", "Apr", "May", "June", "July", "Aug", "Sept", "Oct", "Nov", "Dec"]

        # Super-Headers
        ws.merge_cells("C1:O1")
        ws["C1"] = "Weekdays"
        ws.merge_cells("R1:AD1")
        ws["R1"] = "Fridays"
        ws.merge_cells("AG1:AS1")
        ws["AG1"] = "Weekends"

        for top_cell in ["C1", "R1", "AG1"]:
            ws[top_cell].font = bold_font
            ws[top_cell].alignment = center_align

        # Sub-Headers
        ws.cell(row=2, column=1, value="")
        for m_idx, m_name in enumerate(months_short, start=3):
            ws.cell(row=2, column=m_idx, value=m_name)
        ws.cell(row=2, column=15, value="Total")

        for m_idx, m_name in enumerate(months_short, start=18):
            ws.cell(row=2, column=m_idx, value=m_name)
        ws.cell(row=2, column=30, value="Total")

        for m_idx, m_name in enumerate(months_short, start=33):
            ws.cell(row=2, column=m_idx, value=m_name)
        ws.cell(row=2, column=45, value="Total")

        ws.cell(row=2, column=46, value="Total call shifts")
        ws.cell(row=2, column=47, value="Holidays")

        for col in range(1, 48):
            cell = ws.cell(row=2, column=col)
            cell.font = regular_font
            cell.alignment = center_align
            cell.border = thin_border

        for start_col, end_col in [(3, 15), (18, 30), (33, 45)]:
            for c in range(start_col, end_col + 1):
                ws.cell(row=1, column=c).border = thick_border

        # Populate Data Rows
        for row_idx, doc in enumerate(doctors, start=3):
            doc_name = doc.name
            initials = get_initials(doc_name)

            ws.cell(row=row_idx, column=1, value=doc_name).alignment = left_align
            for m in range(1, 13):
                val = monthly[doc_name][m]["weekday"]
                ws.cell(row=row_idx, column=m + 2, value=val if val > 0 else "")
            ws.cell(row=row_idx, column=15, value=f"=SUM(C{row_idx}:N{row_idx})")

            ws.cell(row=row_idx, column=16, value=initials).alignment = center_align
            for m in range(1, 13):
                val = monthly[doc_name][m]["friday"]
                ws.cell(row=row_idx, column=m + 17, value=val if val > 0 else "")
            ws.cell(row=row_idx, column=30, value=f"=SUM(R{row_idx}:AC{row_idx})")

            ws.cell(row=row_idx, column=31, value=initials).alignment = center_align
            for m in range(1, 13):
                val = monthly[doc_name][m]["weekend"]
                ws.cell(row=row_idx, column=m + 32, value=val if val > 0 else "")
            ws.cell(row=row_idx, column=45, value=f"=SUM(AG{row_idx}:AR{row_idx})")

            ws.cell(row=row_idx, column=46, value=f"=O{row_idx}+AD{row_idx}+AS{row_idx}")
            ws.cell(row=row_idx, column=47, value="")

            for col in range(1, 48):
                cell = ws.cell(row=row_idx, column=col)
                cell.font = regular_font
                cell.border = thin_border
                if col not in (1, 16, 31):
                    cell.alignment = center_align

        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["P"].width = 6
        ws.column_dimensions["AE"].width = 6
        ws.column_dimensions["AT"].width = 16
        ws.column_dimensions["AU"].width = 12

        grid_cols = list(range(2, 16)) + list(range(17, 31)) + list(range(32, 46))
        for col_num in grid_cols:
            ws.column_dimensions[get_column_letter(col_num)].width = 5.5

        ws.freeze_panes = "B3"


        # Holidays Sheet - excluded from automatic scheduling and assigned manually
        ws = wb.create_sheet("Holidays")
        ws.append(["Holiday", "Date", "Day", "Assigned Doctor", "Notes"])
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = center_align
            cell.border = thin_border

        # Put every excluded holiday/manual-coverage date on its own row.
        # Weekend call remains one Sat-Sun scheduling unit; this only changes
        # how the manually covered dates are displayed in the workbook.
        holiday_map = {d: name for name, d in (holiday_details or [])}
        holiday_rows = {}

        for holiday_name, holiday_date in (holiday_details or []):
            holiday_rows[holiday_date] = holiday_name

            if holiday_date.weekday() == 5:  # Saturday holiday -> add Sunday
                companion = holiday_date + timedelta(days=1)
                if companion.year == year and companion not in holiday_map:
                    holiday_rows.setdefault(companion, f"{holiday_name} Weekend")

            elif holiday_date.weekday() == 6:  # Sunday holiday -> add Saturday
                companion = holiday_date - timedelta(days=1)
                if companion.year == year and companion not in holiday_map:
                    holiday_rows.setdefault(companion, f"{holiday_name} Weekend")

        for holiday_date in sorted(holiday_rows):
            ws.append([
                holiday_rows[holiday_date],
                holiday_date,
                DAY_NAMES[holiday_date.weekday()],
                "",
                ""
            ])

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=5):
            for cell in row:
                cell.border = thin_border
                cell.alignment = left_align if cell.column in (1, 4, 5) else center_align
        for cell in ws["B"][1:]:
            if isinstance(cell.value, (date, datetime)):
                cell.number_format = "mm/dd/yyyy"

        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 24
        ws.column_dimensions["E"].width = 36
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        # Inputs Sheet
        ws = wb.create_sheet("Inputs")
        ws.append(["Setting", "Value"])
        ws["A1"].font = Font(bold=True)
        ws["B1"].font = Font(bold=True)

        ws.append(["Year", year])
        ws.append(["Number of doctors", len(doctors)])
        ws.append(["Number of holidays excluded", len(holidays)])

        ws.append([])
        ws.append(["Doctor", "Day off", "FTE"])
        ws["A6"].font = Font(bold=True)
        ws["B6"].font = Font(bold=True)
        ws["C6"].font = Font(bold=True)

        for doctor in doctors:
            days_off = ", ".join(DAY_NAMES[d] for d in doctor.days_off)
            ws.append([doctor.name, days_off, doctor.fte])

        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 10

        wb.save(xp)

    except ImportError:
        xp = None
    return sc,tc,xp

def validate(doctors,slots,assigned,requests,min_spacing):
    errors=[]; slot_map={(s,e,k) for s,e,k in slots}; got=set()
    for d in doctors:
        arr=assigned[d.name]
        for item in arr:
            if item in got:errors.append(f"Duplicate slot assignment: {item}")
            got.add(item)
            if not base_eligible(d,*item,defaultdict(list),requests,0,strict_week=False):errors.append(f"Day-off/request violation: {d.name} {item}")
        for i,a in enumerate(arr):
            for b in arr[i+1:]:
                if gap_days(a[0],a[1],b[0],b[1])<min_spacing:errors.append(f"Spacing violation: {d.name} {a} {b}")
                if iso_week_key(a[0])==iso_week_key(b[0]) and a[2]!=b[2] and ({a[2],b[2]}&{"friday","weekend"}):errors.append(f"Same-week clustering: {d.name} {a} {b}")
    if got!=slot_map:errors.append(f"Coverage mismatch: scheduled {len(got)} of {len(slot_map)} slots")
    return errors

def main():
    p=argparse.ArgumentParser(description="Generate an FTE-weighted doctor call schedule.")
    p.add_argument("--doctors",default="Call_Schedule_Test.csv");p.add_argument("--holidays",default="Holidays_2027.csv");p.add_argument("--requests",default="Vacations_and_Requests.csv");p.add_argument("--year",type=int,default=2027);p.add_argument("--output",default="call_schedule");p.add_argument("--min-spacing",type=int,default=2,help="Minimum clear days between call assignments.");p.add_argument("--start-date");p.add_argument("--end-date");p.add_argument("--restarts",type=int,default=500);p.add_argument("--seed",type=int,default=12345)
    a=p.parse_args();docs=load_doctors(a.doctors);hol=load_holidays(a.holidays,a.year);holiday_details=load_holiday_details(a.holidays,a.year);req=load_requests(a.requests);sd=parse_date_flexible(a.start_date) if a.start_date else None;ed=parse_date_flexible(a.end_date) if a.end_date else None;slots=build_slots(a.year,hol,sd,ed)
    assigned,totals,kc,mc=make_assignments(docs,slots,a.min_spacing,a.restarts,a.seed,req)
    errs=validate(docs,slots,assigned,req,a.min_spacing)
    if errs:raise RuntimeError("Validation failed:\n"+"\n".join(errs[:20]))
    sc,tc,xp=write_outputs(a.output,a.year,docs,hol,assigned,holiday_details);print(f"Schedule CSV: {sc}\nTally CSV:    {tc}");print(f"Excel file:   {xp}" if xp else "Excel file not written (openpyxl unavailable)");print(f"Validation:   PASS ({len(slots)} assignments covered)")
if __name__=="__main__":main()
