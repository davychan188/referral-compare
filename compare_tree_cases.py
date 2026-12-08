#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Referral compare. Supports weekly KC/WTT sheets and Summary table format."""
import sys, re, ctypes
from pathlib import Path
from datetime import datetime, date, timedelta

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:
    print("ERROR: openpyxl missing"); input("Press Enter..."); sys.exit(1)

def _win_dialog(title, save=False, default=""):
    if sys.platform != "win32":
        return input(title + " (full path): ").strip().strip('"')
    class OPENFILENAME(ctypes.Structure):
        _fields_ = [
            ("lStructSize", ctypes.c_uint), ("hwndOwner", ctypes.c_void_p),
            ("hInstance", ctypes.c_void_p), ("lpstrFilter", ctypes.c_wchar_p),
            ("lpstrCustomFilter", ctypes.c_wchar_p), ("nMaxCustFilter", ctypes.c_uint),
            ("nFilterIndex", ctypes.c_uint), ("lpstrFile", ctypes.c_wchar_p),
            ("nMaxFile", ctypes.c_uint), ("lpstrFileTitle", ctypes.c_wchar_p),
            ("nMaxFileTitle", ctypes.c_uint), ("lpstrInitialDir", ctypes.c_wchar_p),
            ("lpstrTitle", ctypes.c_wchar_p), ("Flags", ctypes.c_uint),
            ("nFileOffset", ctypes.c_ushort), ("nFileExtension", ctypes.c_ushort),
            ("lpstrDefExt", ctypes.c_wchar_p), ("lCustData", ctypes.c_void_p),
            ("lpfnHook", ctypes.c_void_p), ("lpTemplateName", ctypes.c_wchar_p),
            ("pvReserved", ctypes.c_void_p), ("dwReserved", ctypes.c_uint), ("FlagsEx", ctypes.c_uint),
        ]
    buf = ctypes.create_unicode_buffer(4096)
    if default: buf.value = default
    ofn = OPENFILENAME()
    ofn.lStructSize = ctypes.sizeof(ofn)
    ofn.lpstrFilter = "Excel\0*.xlsx;*.xls;*.xlsm\0All\0*.*\0"
    ofn.lpstrFile = ctypes.cast(buf, ctypes.c_wchar_p)
    ofn.nMaxFile = 4096
    ofn.lpstrTitle = title
    ofn.lpstrDefExt = "xlsx"
    ofn.Flags = 0x2 if save else 0x1000
    fn = ctypes.windll.comdlg32.GetSaveFileNameW if save else ctypes.windll.comdlg32.GetOpenFileNameW
    return buf.value if fn(ctypes.byref(ofn)) else ""

def win_open_file(t="Select Excel"): return _win_dialog(t)
def win_save_file(t="Save report", default="Diff.xlsx"): return _win_dialog(t, True, default)

HEADER_MAP = {
    "source of referral": "Source of Referral", "estate": "Estate", "estate (eng)": "Estate",
    "case no.": "Case No.", "case no": "Case No.", "case number": "Case No.",
    "date received": "Date Received", "date of referral request": "Date Received",
    "tree id": "Tree ID", "tree no.": "Tree ID", "tree no": "Tree ID",
    "observatrion": "Observation", "observation": "Observation", "case description": "Observation",
    "mitigation": "Mitigation", "recommendation": "Mitigation",
    "case deadline*\n(normal case)": "Case deadline", "case deadline* (normal case)": "Case deadline",
    "case deadline": "Case deadline", "anticipated completion date by ts": "Case deadline",
    "works completion date": "Works Completion Date", "actual completion date": "Works Completion Date",
    "remarks": "Remarks", "region": "Region",
    "tree removal authovy": "Mitigation", "tree removal authority": "Mitigation",
    "approval granted": "Approval Date", "date of approval to ts contactor": "Approval Date",
    "deadline": "Case deadline", "anticipated date of completion": "Case deadline",
    "removal date": "Works Completion Date", "actual date of completion": "Works Completion Date",
    "estate / project": "Estate",
}
WORD_NORMALIZE = [(r"\bbranches\b","branch"),(r"\btwigs\b","twig"),(r"\bleaves\b","leaf"),(r"\bfronds\b","frond"),
                  (r"\bwounds\b","wound"),(r"\bcavities\b","cavity"),(r"\broots\b","root"),(r"\btrees\b","tree"),
                  (r"\bstubs\b","stub"),(r"\bhangers\b","hanger")]
TEXT_COLS = {"Observation","Mitigation","Remarks","Source of Referral","Estate"}
COMPARE_COLS = ["Observation", "Mitigation", "Works Completion Date", "Date Received", "Case deadline"]
RISK_WORDS = ("dead tree", "wilting", "wilted", "severe sparse foliage", "root plate movement", "fungal fruiting")

def norm_header(h):
    if h is None: return None
    s = str(h).strip().lower().replace("\r\n","\n").replace("\r","\n")
    s2 = re.sub(r"\s+"," ", s.replace("\n"," ")).strip()
    if s2 in HEADER_MAP: return HEADER_MAP[s2]
    if "case no" in s2: return "Case No."
    if s2.startswith("tree id") or s2.startswith("tree no"): return "Tree ID"
    if "observ" in s2 or "description" in s2: return "Observation"
    if "mitigation" in s2 or s2=="recommendation": return "Mitigation"
    if "completion date" in s2 and "actual" in s2: return "Works Completion Date"
    if "anticipated completion" in s2 or "deadline" in s2: return "Case deadline"
    if "referral request" in s2 or "date received" in s2: return "Date Received"
    if s2=="estate": return "Estate"
    if "remarks" in s2: return "Remarks"
    if s2=="region": return "Region"
    if "removal date" in s2 or "actual date of completion" in s2: return "Works Completion Date"
    if "approval" in s2 and "date" in s2: return "Approval Date"
    if "anticipated date of completion" in s2: return "Case deadline"
    if "tree removal" in s2: return "Mitigation"
    if "estate" in s2: return "Estate"
    return str(h).strip()

def norm_val(v):
    if v is None or v=="" or str(v).strip().upper() in ("N/A","NA","NONE","-"): return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    s=str(v).strip()
    for fmt in ("%Y-%m-%d","%d/%m/%Y","%Y/%m/%d","%d-%m-%Y"):
        try: return datetime.strptime(s, fmt).date()
        except ValueError: pass
    return s

def norm_text(v):
    if v is None: return None
    s=str(v).strip().lower().replace("&"," and ")
    s=re.sub(r"[^\w\s]"," ", s)
    s=re.sub(r"\s+"," ", s).strip()
    for pat,rep in WORD_NORMALIZE: s=re.sub(pat, rep, s)
    return s

def values_equal(col, va, vb):
    if va is None and vb is None: return True
    if va is None or vb is None: return False
    if isinstance(va, date) and isinstance(vb, date): return abs((va-vb).days)<=1
    if isinstance(va, date) or isinstance(vb, date): return va==vb
    if col in TEXT_COLS or isinstance(va,str) or isinstance(vb,str):
        return norm_text(va)==norm_text(vb)
    return va==vb

def deadline_is_one_day_from_received(rec):
    a,b=rec.get("Date Received"), rec.get("Case deadline")
    return isinstance(a,date) and isinstance(b,date) and abs((b-a).days)<=1

def is_incomplete(rec):
    return rec.get("Works Completion Date") is None

def is_overdue_incomplete(rec, as_of=None):
    if not is_incomplete(rec) or deadline_is_one_day_from_received(rec): return False
    d=rec.get("Case deadline")
    if not isinstance(d, date): return False
    return d <= (as_of or date.today())

def risk_hits(rec):
    obs = norm_text(rec.get("Observation")) or ""
    return [w for w in RISK_WORDS if w in obs]

def follow_up_status(rec):
    done = rec.get("Works Completion Date")
    mit = norm_text(rec.get("Mitigation")) or ""
    acted = any(w in mit for w in ("removal","remove","fell","felling","tpc","pruning","prune","done"))
    return "已跟進" if done or acted else "未跟進"

def is_dead_tree_not_removal(rec):
    obs=norm_text(rec.get("Observation")) or ""
    mit=norm_text(rec.get("Mitigation")) or ""
    if "dead tree" not in obs: return False
    return not any(w in mit for w in ("removal","remove","fell","felling","tpc","non tpc","nontpc"))

def is_delayed_remark(rec):
    raw=str(rec.get("Remarks") or "").lower()
    return any(k in raw for k in ("liaised with emo","traffic obstruction","attempt to carry out work","延後"))

def norm_case(case_no):
    """Ignore content after ( for matching."""
    if case_no is None: return ""
    s = str(case_no).strip()
    if "(" in s:
        s = s.split("(", 1)[0].strip()
    return s

def make_key(case_no, tree_id):
    c = norm_case(case_no)
    t = str(tree_id).strip() if tree_id is not None else ""
    return (c, t)

def display_row(rec, key=None):
    return [rec.get("Source of Referral"), rec.get("Estate"), key[0] if key else rec.get("Case No."),
            rec.get("Date Received"), key[1] if key else rec.get("Tree ID"),
            rec.get("Observation"), rec.get("Mitigation"), rec.get("Case deadline")]

def load_sheet(ws, date_from=None, date_to=None):
    rows=ws.iter_rows(values_only=True)
    headers=None
    for _ in range(8):
        try: row=next(rows)
        except StopIteration: return {}
        cand=[norm_header(h) for h in row]
        if "Tree ID" in cand and ("Case No." in cand or "Region" in cand or "Estate" in cand):
            headers=cand; break
    if not headers:
        print(f"  [WARN] no usable header in {ws.title}")
        return {}
    ci = headers.index("Case No.") if "Case No." in headers else None
    ti = headers.index("Tree ID")
    records={}
    for row in rows:
        if not row or all(c is None or str(c).strip()=="" for c in row[:8]): continue
        case_val = row[ci] if ci is not None and ci < len(row) else None
        key=make_key(case_val, row[ti] if ti<len(row) else None)
        if key==("",""): continue
        rec={}
        for i,h in enumerate(headers):
            if not h: continue
            v=norm_val(row[i] if i<len(row) else None)
            # Duplicate canonical headers (e.g. "Tree removal Authovy" + empty "Tree Removal PO recrived"):
            # keep the first non-empty value instead of letting a later blank column overwrite it.
            if h in rec and rec[h] is not None:
                continue
            rec[h]=v
        d=rec.get("Date Received")
        if isinstance(d, date):
            if date_from and d < date_from: continue
            if date_to and d > date_to: continue
        elif date_from or date_to:
            continue
        records[key]=rec
    return records

def compare_rec(a,b):
    diffs=[]
    for col in COMPARE_COLS:
        va,vb=a.get(col), b.get(col)
        if vb is None: continue
        if not values_equal(col, va, vb): diffs.append((col, va, vb))
    return diffs

def style_header(ws, row=1):
    fill=PatternFill("solid", fgColor="1F4E79"); font=Font(bold=True, color="FFFFFF", size=11)
    thin=Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    for cell in ws[row]:
        cell.fill, cell.font = fill, font
        cell.alignment=Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border=thin

def auto_width(ws):
    for i in range(1, min(ws.max_column+1, 12)):
        letter=get_column_letter(i)
        m=max((min(len(str(c.value)),55) for c in ws[letter] if c.value), default=10)
        ws.column_dimensions[letter].width=min(max(m+2,10),45)

def sort_rows(rows, by="received", reverse=False):
    idx=7 if by=="deadline" else 3
    def k(r):
        v=r[idx] if len(r)>idx else None
        if isinstance(v, datetime): v=v.date()
        if isinstance(v, date): return (0, v.toordinal(), str(r[2] or ""), str(r[4] or ""))
        return (1,0,str(r[2] or ""), str(r[4] or ""))
    return sorted(rows, key=k, reverse=reverse)

def write_block(ws, title, rows, headers, fill, table_name, sort_by="received", newest_first=True):
    ws.append([title])
    ws.cell(ws.max_row,1).font=Font(bold=True, size=12, color="1F4E79")
    header_row=ws.max_row+1
    ws.append(headers)
    style_header(ws, header_row)
    rows=sort_rows(rows, sort_by, newest_first)
    for row in rows:
        ws.append(row)
        if fill:
            for cell in ws[ws.max_row]: cell.fill=fill
    end=ws.max_row
    if end==header_row:
        ws.append([""]*len(headers)); end=ws.max_row
    ref=f"A{header_row}:{get_column_letter(len(headers))}{end}"
    try:
        tab=Table(displayName=table_name, ref=ref)
        tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tab)
    except Exception:
        pass
    ws.append([])

def safe_name(s):
    s=re.sub(r"[^A-Za-z0-9_]", "", s)[:12] or "X"
    if s[0].isdigit(): s="N"+s
    return s

GROUPS = {
    "KC & WTT": ("KC", "WTT"),
    "TY & TNS": ("TY", "TNS"),
}

def is_tpc_sheet(name):
    """TPC / Non-TPC sheets inside the referral-list workbook (e.g. TNS_TPC & Non-TPC,
    TY_TPC & Non-TPC1, hidden TY_TPC / TNS_Non-TPC). They correspond to Tree Removal Progress (C)."""
    n=str(name or "").strip().lower()
    return "tpc" in n and not n.startswith("old")

def is_aux_sheet(name, hidden=False):
    """Group mode: ignore archive (old_*) and Crystal maintenance sheets.
    TPC / Non-TPC sheets are NOT junk: they are kept as a link pool for C (see collect_tpc_links)."""
    n=str(name or "").strip().lower()
    if n.startswith("old") or "crystal" in n:
        return True
    if is_tpc_sheet(n):
        return True  # handled separately as TPC link pool, not merged into A/B
    return bool(hidden)

def align_group_regions(raw_map, group, hidden_names=()):
    """Re-bucket {sheet_or_region: records} into the group's regions.

    - Sheet named exactly like a group region (KC / WTT / TY / TNS) -> that region.
    - Otherwise (Summary split, TNS.TY, Sheet1, Tree Removal Progress) -> split by Region column.
    - Archive (old_*), Crystal maintenance, TPC sheets and hidden sheets are dropped.
    """
    regs=GROUPS[group]
    out={r:{} for r in regs}
    hidden=set(hidden_names or ())
    for name, recs in raw_map.items():
        if is_aux_sheet(name, name in hidden):
            continue
        sheet_region = name.strip() if name.strip() in regs else None
        for k, r in recs.items():
            row_region=str(r.get("Region") or "").strip()
            target = sheet_region
            if row_region in regs and (sheet_region is None or row_region != sheet_region):
                target = row_region if sheet_region is None else sheet_region
            if target in regs:
                out[target][k]=r
    return out

def load_all(wb, date_from, date_to):
    """Load every sheet that has Case No. + Tree ID. Return {region: records}."""
    out={}
    for name in wb.sheetnames:
        recs=load_sheet(wb[name], date_from, date_to)
        if not recs: continue
        # Summary sheet: split by Region column if present
        if name=="Summary":
            for k,r in recs.items():
                reg=(r.get("Region") or "Summary")
                out.setdefault(str(reg), {})[k]=r
        else:
            out[name]=recs
    return out

def hidden_sheet_names(wb):
    names=set()
    for ws in wb.worksheets:
        if getattr(ws, "sheet_state", "visible") != "visible":
            names.add(ws.title)
    return names

ENRICH_COLS = ("Mitigation", "Works Completion Date", "Case deadline")

def distribute_supplement(c_map, a_map, b_map, base_regions):
    """Generic mode (no group): re-bucket supplemental sheets (e.g. "Sheet1",
    "Tree Removal Progress") into the A/B regions by Region column, then by
    which region holds the Tree ID."""
    out={}
    for name, recs in c_map.items():
        sheet_region = name.strip() if name.strip() in base_regions else None
        for k, r in recs.items():
            target=sheet_region
            row_region=str(r.get("Region") or "").strip()
            if target is None and row_region in base_regions:
                target=row_region
            if target is None and k[1]:
                hits=[reg for reg in base_regions
                      if any(x[1]==k[1] for x in a_map.get(reg, {})) or any(x[1]==k[1] for x in b_map.get(reg, {}))]
                if len(hits)==1:
                    target=hits[0]
            if target is None:
                target=name
            out.setdefault(target, {})[k]=r
    return out

CASE_LIKE = re.compile(r"[A-Za-z&].*\d{4}\s*-\s*\d+")

def _case_aliases(k, r):
    """Other case numbers written for the same record:
    text inside (...) of Case No. (e.g. TMU-TY-BE-2026-007(T&Y-BE-2026-007)) and
    the Summary column "Non TPC/ TPC Case Number"."""
    out=set()
    raw=str(r.get("Case No.") or "")
    for x in re.findall(r"\(([^)]*)\)", raw):
        if x.strip(): out.add(x.strip())
    v=r.get("Non TPC/ TPC Case Number")
    if v is not None and str(v).strip():
        out.add(str(v).strip())
    out.discard(k[0])
    return out

def collect_tpc_links(wb, group=None, base_regions=()):
    """Load TPC / Non-TPC sheets of a workbook without date scope.
    Returns {region: {tree: [dict(sheet, case, rec)]}}. The application-form layout
    (TNS_TPC & Non-TPC, TY_TPC & Non-TPC1) has no Case No. column; its case number is
    written in "Remarks (if any)"."""
    out={}
    regs=GROUPS.get(group) if group else tuple(dict.fromkeys(r for g in GROUPS.values() for r in g))
    for ws in wb.worksheets:
        if not is_tpc_sheet(ws.title):
            continue
        recs=load_sheet(ws, None, None)
        if not recs:
            continue
        name=ws.title.strip()
        sheet_region=None
        if regs:
            if name in regs:
                sheet_region=name
            else:
                for rg in regs:
                    if re.match(r"^"+re.escape(rg)+r"[_\s]", name):
                        sheet_region=rg; break
        for k, r in recs.items():
            tree=k[1]
            if not tree:
                continue
            target=sheet_region
            row_region=str(r.get("Region") or "").strip()
            if target is None and regs and row_region in regs:
                target=row_region
            case=k[0]
            if not case:
                rem=str(r.get("Remarks") or "").strip()
                if CASE_LIKE.search(rem):
                    case=norm_case(rem)
            out.setdefault(target, {}).setdefault(tree, []).append(dict(sheet=name, case=case, rec=r))
    return out

def match_supplement(ckey, a_recs, b_recs):
    """Match a Tree Removal Progress row to an A/B key.
    1 exact key; 2 unique Tree ID in B; 3 several in B but exactly one of them also in A;
    4 none in B and unique Tree ID in A. Otherwise ambiguous / unmatched."""
    if ckey in b_recs or ckey in a_recs:
        return ckey, "exact"
    tree=ckey[1]
    if not tree:
        return None, "unmatched"
    b_c=[k for k in b_recs if k[1]==tree]
    a_c=[k for k in a_recs if k[1]==tree]
    if len(b_c)==1:
        return b_c[0], "tree"
    if len(b_c)>1:
        inter=[k for k in b_c if k in a_recs]
        if len(inter)==1:
            return inter[0], "tree+weekly"
        return None, "ambiguous"
    if len(a_c)==1:
        return a_c[0], "tree"
    if len(a_c)>1:
        return None, "ambiguous"
    return None, "unmatched"

def _alias_hits(ckey, recs):
    c, tree = ckey
    if not c or not tree:
        return []
    return [k for k, r in recs.items() if k[1] == tree and c in _case_aliases(k, r)]

def is_ts_regular(rec):
    """Source of Referral == "TS regular inspection／TS Regulation" (case / spacing insensitive).
    KC & WTT: these Summary rows are trees slated for removal -> correspond to C."""
    s=re.sub(r"\s+", " ", str(rec.get("Source of Referral") or "")).strip().lower()
    return s in ("ts regular inspection", "ts regulation")

def collect_ts_links(wb, label, group=None):
    """All rows (no date scope) whose Source of Referral is TS regular inspection／TS Regulation.
    Returns {tree: [dict(key, rec, region, src)]}; region "" when unknown."""
    out={}
    regs=GROUPS.get(group) if group else None
    hidden=hidden_sheet_names(wb)
    for ws in wb.worksheets:
        name=ws.title.strip()
        nl=name.lower()
        if nl.startswith("old") or "crystal" in nl or is_tpc_sheet(nl):
            continue
        if name in hidden and not is_tpc_sheet(nl):
            continue
        recs=load_sheet(ws, None, None)
        sheet_region=None
        if regs:
            if name in regs:
                sheet_region=name
            elif name == "Summary":
                sheet_region=None
        for k, r in recs.items():
            if not k[1] or not is_ts_regular(r):
                continue
            row_region=str(r.get("Region") or "").strip()
            region=row_region if (regs is None or row_region in regs) else (sheet_region or "")
            if regs and region not in regs:
                region=sheet_region or ""
            out.setdefault(k[1], []).append(dict(key=k, rec=r, region=region, src=label))
    return out

def _recv_ord(rec):
    d=rec.get("Date Received")
    if isinstance(d, datetime):
        return d.date().toordinal()
    if isinstance(d, date):
        return d.toordinal()
    return -1

def ts_link_supplement(ckey, region, ts_by_tree, group, region_maps):
    """Use TS regular inspection／TS Regulation rows as removal-side candidates for a C row.
    region_maps: {region: (a_recs, b_recs)} for the regions of this comparison.
    Returns (mkey, how, info, base_rec, base_region).
    how: "ts" one TS candidate loaded in this region; "ts-latest" several, latest Date Received unique;
         "ts-cross" TS candidate loaded only in another region of the group;
         "ts-outside" TS candidate exists but is outside the date scope / not loaded."""
    links=(ts_by_tree or {}).get(ckey[1], [])
    if not links:
        return None, None, None, None, None
    by_key={}
    for l in links:
        by_key.setdefault(l["key"], l)
    def where_loaded(k):
        for rg, (a_r, b_r) in region_maps.items():
            if k in b_r or k in a_r:
                return rg
        return None
    info=dict(cases=sorted({k[0] for k in by_key}),
              srcs=sorted({l["src"] for l in links}),
              regions=sorted({l["region"] for l in links if l["region"]}))
    same_loaded={}
    cross_loaded={}
    for k, l in by_key.items():
        rg=where_loaded(k)
        if rg is None:
            continue
        if rg == region:
            same_loaded[k]=l
        elif group:
            cross_loaded[k]=l
    def pick(pool):
        if len(pool) == 1:
            return next(iter(pool)), False
        ords={k:_recv_ord(l["rec"]) for k,l in pool.items()}
        mx=max(ords.values())
        top=[k for k,o in ords.items() if o == mx]
        if len(top) == 1 and mx >= 0:
            return top[0], True
        return None, False
    if same_loaded:
        k, latest=pick(same_loaded)
        if k is not None:
            return k, ("ts-latest" if latest else "ts"), info, None, region
        return None, None, info, None, None
    if cross_loaded:
        k, latest=pick(cross_loaded)
        if k is not None:
            rg=where_loaded(k)
            return k, "ts-cross", info, None, rg
        return None, None, info, None, None
    k, latest=pick(by_key)
    if k is not None:
        return None, "ts-outside", info, by_key[k]["rec"], None
    return None, None, info, None, None

def link_supplement(ckey, a_recs, b_recs, tpc_by_tree):
    """Extra links for a C row that plain matching left unmatched / ambiguous.
    Returns (mkey, how, tpc_info).
    - alias: C Case No. equals a case alias of an A/B record with the same Tree ID
      (parenthesis text, or Summary "Non TPC/ TPC Case Number").
    - tpc: the Tree ID is in a TPC / Non-TPC sheet of the referral list. If that sheet's
      case equals the C case and a unique A/B record has the tree -> matched.
      If the tree is in no A/B record -> "tpc-only" (linked to the TPC sheet only)."""
    tree=ckey[1]
    hits_b=_alias_hits(ckey, b_recs)
    hits_a=_alias_hits(ckey, a_recs)
    alias=list(dict.fromkeys(hits_b + hits_a))
    links=(tpc_by_tree or {}).get(tree, [])
    info=None
    if links:
        sheets=sorted({l["sheet"] for l in links})
        cases=sorted({l["case"] for l in links if l["case"]})
        info=dict(sheets=sheets, cases=cases, case_same=(ckey[0] in cases) if ckey[0] else False)
    if len(alias) == 1:
        return alias[0], "alias", info
    if not links:
        return None, None, None
    b_c=[k for k in b_recs if k[1] == tree]
    a_c=[k for k in a_recs if k[1] == tree]
    if not b_c and not a_c:
        return None, "tpc-only", info
    if info["case_same"]:
        if len(b_c) == 1:
            return b_c[0], "tpc", info
        if not b_c and len(a_c) == 1:
            return a_c[0], "tpc", info
    return None, None, info

def tpc_class(v):
    """Light normalization of TPC / Non-TPC wording: C.NonTPC, Non TPC, non-TPC, Non -TPC -> non-tpc;
    C.TPC, TPC -> tpc. Returns None for anything else (e.g. pruning)."""
    if v is None:
        return None
    s=re.sub(r"[^a-z]", "", str(v).lower())
    if s in ("nontpc", "cnontpc"):
        return "non-tpc"
    if s in ("tpc", "ctpc"):
        return "tpc"
    return None

def enrich_values_equal(col, tv, cv):
    if col == "Mitigation":
        a, b = tpc_class(tv), tpc_class(cv)
        if a is not None and a == b:
            return True
    return values_equal(col, tv, cv)

def enrich_from_supplement(target, c_rec):
    filled=[]; conflicts=[]
    for col in ENRICH_COLS:
        cv=c_rec.get(col)
        if cv is None:
            continue
        tv=target.get(col)
        if tv is None:
            target[col]=cv; filled.append(col)
        elif not enrich_values_equal(col, tv, cv):
            conflicts.append(col)
    return filled, conflicts

def run_compare(a_path, b_path, output_path, name_a="A", name_b="B", date_from=None, date_to=None, as_of=None, c_path=None, group=None, name_c="Tree Removal Progress"):
    print(f"Compare: {name_a} vs {name_b}" + (f" + {name_c}" if c_path else ""))
    if group: print(f"Group: {group}")
    print(f"Scope: {date_from or '不限'} 至 {date_to or '不限'}")
    print(f"Overdue as of: {as_of or date.today()}")
    wb_a=load_workbook(a_path, data_only=True, read_only=True)
    wb_b=load_workbook(b_path, data_only=True, read_only=True)
    out=Workbook(); out.remove(out.active)
    a_map=load_all(wb_a, date_from, date_to)
    b_map=load_all(wb_b, date_from, date_to)
    c_map={}
    if c_path:
        wb_c=load_workbook(c_path, data_only=True, read_only=True)
        # Supplemental removal-progress rows carry no Date Received; never drop them by scope.
        c_map=load_all(wb_c, None, None)
    if group:
        if group not in GROUPS:
            raise ValueError(f"未知組別：{group}（可用：{', '.join(GROUPS)}）")
        a_map=align_group_regions(a_map, group, hidden_sheet_names(wb_a))
        b_map=align_group_regions(b_map, group, hidden_sheet_names(wb_b))
        if c_path:
            c_map=align_group_regions(c_map, group, hidden_sheet_names(wb_c))
    elif c_path:
        base_regions=list(dict.fromkeys(list(a_map)+list(b_map)))
        c_map=distribute_supplement(c_map, a_map, b_map, base_regions)
    tpc_links={}
    ts_links={}
    if c_path:
        base_regions=list(dict.fromkeys(list(a_map)+list(b_map)))
        for wb_x in (wb_a, wb_b):
            for rg, trees in collect_tpc_links(wb_x, group, base_regions).items():
                for tree, links in trees.items():
                    tpc_links.setdefault(rg, {}).setdefault(tree, []).extend(links)
        for wb_x, label in (((wb_a, "A"), (wb_b, "B")) if group == "KC & WTT" else ()):
            for tree, links in collect_ts_links(wb_x, label, group).items():
                ts_links.setdefault(tree, []).extend(links)
    if not a_map and not b_map:
        raise ValueError(f"兩邊都讀唔到 Case No./Tree ID。A={wb_a.sheetnames} B={wb_b.sheetnames}")
    if group:
        regions=[r for r in GROUPS[group] if a_map.get(r) or b_map.get(r) or c_map.get(r)]
    else:
        regions=list(dict.fromkeys(list(a_map)+list(b_map)+list(c_map)))
    print("A sheets/regions:", list(a_map))
    print("B sheets/regions:", list(b_map))
    loaded={r: dict(a_recs=a_map.get(r, {}), b_recs=b_map.get(r, {})) for r in regions}
    all_a=set(); all_b=set()
    for region in regions:
        a_recs, b_recs = loaded[region]["a_recs"], loaded[region]["b_recs"]
        # Build Tree-ID index for fallback when Case No. is empty
        def by_tree(recs):
            idx = {}
            for k in recs:
                if k[1]: idx.setdefault(k[1], []).append(k)
            return idx
        a_by_tree, b_by_tree = by_tree(a_recs), by_tree(b_recs)
        # Remap empty-case keys to matching full keys if unique
        def remap(recs, other_by_tree):
            out = {}
            for k, r in recs.items():
                if k[0] == "" and k[1] and k[1] in other_by_tree and len(other_by_tree[k[1]]) == 1:
                    out[other_by_tree[k[1]][0]] = r
                else:
                    out[k] = r
            return out
        a_recs = remap(a_recs, b_by_tree)
        b_recs = remap(b_recs, a_by_tree)
        loaded[region]["a_recs"], loaded[region]["b_recs"] = a_recs, b_recs
    region_maps={rg:(loaded[rg]["a_recs"], loaded[rg]["b_recs"]) for rg in regions}
    for region in regions:
        a_recs, b_recs = loaded[region]["a_recs"], loaded[region]["b_recs"]
        removal_rows=[]
        if c_path:
            region_tpc=dict(tpc_links.get(region, {}))
            if None in tpc_links and None != region:
                for tree, links in tpc_links[None].items():
                    region_tpc.setdefault(tree, []).extend(links)
            for ckey, c_rec in c_map.get(region, {}).items():
                mkey, how = match_supplement(ckey, a_recs, b_recs)
                tpc_info=None
                if how in ("unmatched", "ambiguous"):
                    lk, lhow, tpc_info = link_supplement(ckey, a_recs, b_recs, region_tpc)
                    if lhow is not None:
                        mkey, how = lk, lhow
                else:
                    _, _, tpc_info = link_supplement(ckey, a_recs, b_recs, region_tpc)
                base = None
                if mkey is not None:
                    base = b_recs.get(mkey) or a_recs.get(mkey)
                filled=[]; conflicts=[]
                if mkey is not None:
                    for side in (a_recs, b_recs):
                        if mkey in side:
                            f, cf = enrich_from_supplement(side[mkey], c_rec)
                            if side[mkey] is base:
                                filled, conflicts = f, cf
                ts_info=None; ts_how=None
                if ts_links:
                    tk, thow, ts_info, tbase, treg = ts_link_supplement(ckey, region, ts_links, group, region_maps)
                    ts_how=thow
                    if thow in ("ts", "ts-latest"):
                        if not (mkey is not None and tk == mkey and how in ("exact","tree","tree+weekly","alias","tpc")):
                            mkey, how = tk, thow
                            base = b_recs.get(mkey) or a_recs.get(mkey)
                            filled=[]; conflicts=[]
                            for side in (a_recs, b_recs):
                                if mkey in side:
                                    f, cf = enrich_from_supplement(side[mkey], c_rec)
                                    if side[mkey] is base:
                                        filled, conflicts = f, cf
                    elif thow == "ts-cross" and (how in ("unmatched", "ambiguous", "tpc-only")
                            or (mkey is not None and not is_ts_regular(b_recs.get(mkey) or a_recs.get(mkey) or {}))):
                        mkey, how = tk, thow
                        a2, b2 = region_maps[treg]
                        base = b2.get(mkey) or a2.get(mkey)
                        filled=[]; conflicts=[]
                        for side in (a2, b2):
                            if mkey in side:
                                f, cf = enrich_from_supplement(side[mkey], c_rec)
                                if side[mkey] is base:
                                    filled, conflicts = f, cf
                        if ts_info is not None:
                            ts_info=dict(ts_info, matched_region=treg)
                    elif thow == "ts-outside" and how in ("unmatched", "ambiguous", "tpc-only"):
                        how = thow
                        base = tbase
                removal_rows.append(dict(ckey=ckey, c=c_rec, mkey=mkey, how=how, base=base, filled=filled, conflicts=conflicts, tpc=tpc_info, ts=ts_info))
            loaded[region]["removal_rows"]=removal_rows
        a_set, b_set = set(a_recs), set(b_recs)
        only_a, only_b = sorted(a_set-b_set), sorted(b_set-a_set)
        common = sorted(a_set & b_set)
        content_diff=[x for x in ((k, compare_rec(a_recs[k], b_recs[k])) for k in common) if x[1]]
        print(f"  [{region}] A {len(a_recs)} B {len(b_recs)} onlyA {len(only_a)} onlyB {len(only_b)} diff {len(content_diff)}")
        all_a |= {k[0] for k in a_set if k[0]}
        all_b |= {k[0] for k in b_set if k[0]}
        loaded[region].update(only_a=only_a, only_b=only_b, content_diff=content_diff)
    na, nb = safe_name(name_a), safe_name(name_b)
    per={}
    for region in regions:
        d=loaded[region]; a_recs,b_recs=d["a_recs"], d["b_recs"]
        new, seen=[], set()
        for key in d["only_b"]:
            if key[0] and key[0] not in all_a and key[0] not in seen:
                seen.add(key[0]); new.append(display_row(b_recs[key], key))
        overdue, dead, delayed, risk = [], [], [], []
        combined=list(b_recs.items())+[(k, a_recs[k]) for k in d["only_a"]]
        for key, rec in combined:
            hits = risk_hits(rec)
            if hits:
                risk.append(display_row(rec, key)+[", ".join(hits), follow_up_status(rec), rec.get("Works Completion Date")])
            if deadline_is_one_day_from_received(rec): continue
            row=display_row(rec, key)
            if is_overdue_incomplete(rec, as_of): overdue.append(row)
            if is_dead_tree_not_removal(rec): dead.append(row)
            if is_delayed_remark(rec): delayed.append(row)
        per[region]=dict(new=new, overdue=overdue, dead=dead, delayed=delayed, risk=risk)
        for label, keys, recs in ((f"{region}_Only_{na}", d["only_a"], a_recs),(f"{region}_Only_{nb}", d["only_b"], b_recs)):
            if not keys: continue
            ws=out.create_sheet(label[:31])
            ws.append(["Source of Referral","Estate","Case No.","Date Received","Tree ID","Observation","Mitigation","Case deadline"])
            style_header(ws)
            for key in keys: ws.append(display_row(recs[key], key))
            auto_width(ws)
        if d["content_diff"]:
            ws=out.create_sheet(f"{region}_Diff")
            ws.append(["Case No.","Tree ID","Estate","Date Received","Field", f"{name_a} Value", f"{name_b} Value"])
            style_header(ws)
            yellow=PatternFill("solid", fgColor="FFF2CC")
            for key, diffs in d["content_diff"]:
                estate=a_recs[key].get("Estate") or b_recs[key].get("Estate")
                dr=a_recs[key].get("Date Received") or b_recs[key].get("Date Received")
                for col,va,vb in diffs:
                    ws.append([key[0], key[1], estate, dr, col, "" if va is None else str(va), "" if vb is None else str(vb)])
                    for cell in ws[ws.max_row]: cell.fill=yellow
            auto_width(ws)
    cols=["Source of Referral","Estate","Case No.","Date Received","Tree ID","Observation","Mitigation","Case deadline"]
    fills=[PatternFill("solid", fgColor=c) for c in ("E2EFDA","FCE4D6","F8CBAD","DDEBF7")]
    first=True
    scope=f"{date_from or '不限'} 至 {date_to or '不限'}" if (date_from or date_to) else "全部日期"
    for region in regions:
        d=per[region]
        ws=out.create_sheet(f"Summary_{region}", 0 if first else None)
        first=False
        ws.append([f"{region}  {name_a} vs {name_b}"])
        ws["A1"].font=Font(bold=True, size=14, color="1F4E79")
        ws.append([f"範圍: {scope}   逾期以 {as_of or date.today()} 計"])
        ws.append([])
        rn=safe_name(region)
        write_block(ws, f"1. {name_b} 有、{name_a} 沒有的 Case No. — {len(d['new'])}", d["new"], cols, fills[0], f"{rn}_{nb}New", newest_first=True)
        write_block(ws, f"2. 已過 Case deadline 且未完成 — {len(d['overdue'])}", d["overdue"], cols, fills[1], f"{rn}Overdue", sort_by="deadline", newest_first=False)
        write_block(ws, f"3. Dead tree 但 Mitigation 不是 removal/fell/TPC/Non-TPC — {len(d['dead'])}", d["dead"], cols, fills[2], f"{rn}Dead")
        write_block(ws, f"4. 延後 — {len(d['delayed'])}", d["delayed"], cols, fills[3], f"{rn}Delayed")
        open_n=sum(1 for r in d["risk"] if r[-2]=="未跟進")
        write_block(ws, f"5. 高風險未跟進 {open_n} / 共 {len(d['risk'])}", [r[:8] for r in d["risk"] if r[-2]=="未跟進"], cols, PatternFill("solid", fgColor="F4B183"), f"{rn}RiskOpen")
        auto_width(ws)
        if d["risk"]:
            ws2=out.create_sheet(f"{region}_Risk")
            headers=cols+["命中字眼","有冇跟進","Works Completion Date"]
            ws2.append(headers); style_header(ws2)
            red=PatternFill("solid", fgColor="F4B183"); green=PatternFill("solid", fgColor="C6EFCE")
            for row in sort_rows(d["risk"], "received", True):
                ws2.append(row)
                fill=red if row[-2]=="未跟進" else green
                for cell in ws2[ws2.max_row]: cell.fill=fill
            auto_width(ws2)
        if c_path and loaded[region].get("removal_rows"):
            ws3=out.create_sheet(f"{region}_Removal"[:31])
            headers=["Region","C Case No.","C Tree ID","Estate","配對結果","配對 Case No.","配對 Tree ID",
                     "C Mitigation","原 Mitigation","C Case deadline","原 Case deadline",
                     "C Removal date","原 Works Completion Date","C 補充咗","C 與原資料不同",
                     "A TPC/Non-TPC 工作表","TPC 工作表 Case No.","TPC Case 同 C 一樣",
                     "TS regular inspection／TS Regulation Case No.","TS 來源文件","TS 所在 Region"]
            ws3.append(headers); style_header(ws3)
            green=PatternFill("solid", fgColor="E2EFDA"); amber=PatternFill("solid", fgColor="FFF2CC"); grey=PatternFill("solid", fgColor="EDEDED")
            blue=PatternFill("solid", fgColor="DDEBF7")
            for rr in loaded[region].get("removal_rows", []):
                c_rec=rr["c"]; base=rr["base"] or {}; mkey=rr["mkey"]
                tpc=rr.get("tpc") or {}
                ts=rr.get("ts") or {}
                label=MATCH_LABEL.get(rr["how"], rr["how"])
                if ts.get("matched_region"):
                    label=f"{label}（{ts['matched_region']}）"
                mcase=mkey[0] if mkey else ""
                if ts.get("cases") and rr["how"] not in ("ts","ts-latest","ts-cross","ts-outside") and not (mcase and mcase in ts["cases"]):
                    label=f"{label}；另有 TS regular inspection／TS Regulation"
                ws3.append([
                    region, rr["ckey"][0], rr["ckey"][1], c_rec.get("Estate") or base.get("Estate"),
                    label,
                    mkey[0] if mkey else "", mkey[1] if mkey else "",
                    c_rec.get("Mitigation"), base.get("Mitigation"),
                    c_rec.get("Case deadline"), base.get("Case deadline"),
                    c_rec.get("Works Completion Date"), base.get("Works Completion Date"),
                    ", ".join(rr["filled"]), ", ".join(rr["conflicts"]),
                    ", ".join(tpc.get("sheets", [])), ", ".join(tpc.get("cases", [])),
                    ("是" if tpc.get("case_same") else "否") if tpc else "",
                    ", ".join(ts.get("cases", [])), ", ".join(ts.get("srcs", [])), ", ".join(ts.get("regions", [])),
                ])
                fill = green if rr["how"] in ("exact","tree","tree+weekly","alias","tpc","ts","ts-latest") else (blue if rr["how"] in ("tpc-only","ts-cross","ts-outside") else (amber if rr["how"]=="ambiguous" else grey))
                for cell in ws3[ws3.max_row]: cell.fill=fill
            auto_width(ws3)
    out.save(output_path)
    print("Done", output_path)

MATCH_LABEL = {
    "exact": "完全配對（Case No. + Tree ID）",
    "tree": "Tree ID 唯一配對",
    "tree+weekly": "Tree ID 多個，用週報鎖定一個",
    "ambiguous": "Tree ID 對到多個，未能確定",
    "unmatched": "A、B 都冇此 Tree ID",
    "alias": "Case 別名配對（括號內 Case／Non TPC/TPC Case Number）",
    "tpc": "經 A 嘅 TPC/Non-TPC 工作表配對",
    "tpc-only": "A 嘅 TPC/Non-TPC 工作表有，但週報／Summary 冇此 Tree ID",
    "ts": "經 TS regular inspection／TS Regulation 配對",
    "ts-latest": "TS regular inspection／TS Regulation 多個 Case，用最新 Date Received",
    "ts-cross": "TS regular inspection／TS Regulation 喺同組另一個 Region",
    "ts-outside": "TS regular inspection／TS Regulation 有此 Tree ID（範圍外／未載入），冇加入 A/B 對比",
}

def parse_month(s, end=False):
    s=(s or "").strip().replace("-","").replace("/","")
    if not s: return None
    if len(s)==6 and s.isdigit():
        y,m=int(s[:4]), int(s[4:6])
        if not 1<=m<=12: raise ValueError(f"月份要 01-12：{s}")
        if not end: return date(y,m,1)
        return date(y,12,31) if m==12 else date(y,m+1,1)-timedelta(days=1)
    raise ValueError(f"月份格式要 202607：{s}")

def pick_files():
    print("\n=== 對比設定 ===")
    na=input("A 名稱（預設 A公司）: ").strip() or "A公司"
    nb=input("B 名稱（預設 B公司）: ").strip() or "B公司"
    print("對比時間：1=全部  2=最近3個月  3=自訂月份（202607）")
    choice=input("選擇 [2]: ").strip() or "2"
    d1=d2=None
    if choice=="2":
        d2=date.today(); d1=d2-timedelta(days=90)
    elif choice=="3":
        d1=parse_month(input("開始月份（例如 202607）: ").strip(), False)
        d2=parse_month(input("結束月份（例如 202609）: ").strip(), True)
    asof_s=input("Audit 日期（例如 20261028，留空用今日）: ").strip()
    as_of=None
    if len(asof_s)==8 and asof_s.isdigit():
        as_of=date(int(asof_s[:4]), int(asof_s[4:6]), int(asof_s[6:8]))
    print("\n請選擇 A 公司 Excel...")
    a=win_open_file("選擇 "+na+" Excel")
    if not a: return {}
    print("請選擇 B 公司 Excel...")
    b=win_open_file("選擇 "+nb+" Excel")
    if not b: return {}
    default=f"Diff_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    print("請選擇報告儲存位置...")
    out=win_save_file("儲存報告", default) or str(Path(a).parent/default)
    return dict(a=a,b=b,out=out,na=na,nb=nb,d1=d1,d2=d2,as_of=as_of)

def main():
    print("Housing Referral Compare")
    try:
        argv=sys.argv[1:]
        c_path=None; group=None
        if "--c" in argv:
            i=argv.index("--c"); c_path=argv[i+1]; del argv[i:i+2]
        if "--group" in argv:
            i=argv.index("--group"); group=argv[i+1]; del argv[i:i+2]
        if len(argv)>=2:
            a,b=argv[0],argv[1]
            out=argv[2] if len(argv)>=3 else str(Path(a).parent/f"Diff_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
            na=argv[3] if len(argv)>=4 else "A"
            nb=argv[4] if len(argv)>=5 else "B"
            run_compare(a,b,out,na,nb,c_path=c_path,group=group)
        else:
            r=pick_files()
            if not r: print("Cancelled"); input("Press Enter..."); return
            print(f"A: {r['a']}\nB: {r['b']}\nOut: {r['out']}")
            run_compare(r["a"],r["b"],r["out"],r["na"],r["nb"],r["d1"],r["d2"],r.get("as_of"))
            print(f"\n報告已儲存:\n{r['out']}")
    except Exception as e:
        print("\n=== ERROR ===")
        import traceback; traceback.print_exc()
        print(f"\n錯誤: {e}")
    input("\nPress Enter to exit...")

if __name__=="__main__":
    main()
