# -*- coding: utf-8 -*-
"""
Oracle for the completeness fixtures (gap_model.py): cells expected by hand,
read with openpyxl.  Nothing here imports the script.

    python3 validate_gaps.py <out_dir>
"""
from __future__ import print_function
import os
import sys

import openpyxl

OUT = sys.argv[1]
FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)


# (what is lost otherwise, category, element id, header, expected)
CELLS = [
    ("same count, another set", u"Generic Models", 1002, u"Only Here", u"found"),
    ("same count, another set", u"Generic Models", 1001, u"Beta", u"b1"),
    ("empty instance value", u"Furniture", 1101, u"Finish", None),
    ("type value kept beside it", u"Furniture", 1101, u"Finish [Type]", u"Oak"),
    ("instance value", u"Furniture", 1102, u"Finish", u"Walnut"),
    ("type value kept beside it", u"Furniture", 1102, u"Finish [Type]", u"Oak"),
    ("Length and Number of one name", u"Specialty Equipment", 1201,
     u"Nominal (m)", 0.5),
    ("Length and Number of one name", u"Specialty Equipment", 1202,
     u"Nominal", 7.25),
    ("Length and Number of one name", u"Specialty Equipment", 1202,
     u"Nominal (m)", None),
    ("integer with separator", u"Casework", 1401, u"Quantity", 1234),
    ("enumeration text", u"Casework", 1401, u"Mounting", u"Wall"),
    ("<By Category>", u"Casework", 1401, u"Body Material", u"<By Category>"),
    ("late element", u"Electrical Fixtures", 1817, u"Late Shared", u"late"),
    ("late element", u"Electrical Fixtures", 1816, u"Late Shared", None),
    ("fabrication length", u"MEP Fabrication Ductwork", 2001,
     u"BOQ Length (m)", 1.25),
    ("IFC class of the type", u"Doors", 2101, u"IFC Class", u"IfcWindow"),
    ("slow parameter in the BOQ", u"Mechanical Equipment", 2501,
     u"BOQ Volume (m³)", 0.5),
    ("slow parameter in the BOQ", u"Mechanical Equipment", 2530,
     u"BOQ Volume (m³)", 0.5),
    ("element data", u"Columns", 2201, u"UniqueId", u"uid-2201"),
    ("element data", u"Columns", 2201, u"Associated Level", u"Level 2"),
    ("element data", u"Columns", 2201, u"Host ElementID", u"2101"),
    ("element data", u"Columns", 2201, u"In Room", u"1.01 - Office"),
    ("element data", u"Columns", 2202, u"In Room", None),
    ("element data", u"Columns", 2202, u"In Group", u"Group A"),
    ("element data", u"Columns", 2203, u"Location X (m)", 6),
    ("element data", u"Columns", 2203, u"Location Z (m)", 3.25),
    ("element data", u"Walls", 2301, u"End X (m)", 4),
]


def table(ws, hr):
    heads = [c.value for c in ws[hr]]
    out = {}
    for row in ws.iter_rows(min_row=hr + 1, values_only=True):
        if row[0]:
            out[row[0]] = dict(zip(heads, row))
    return heads, out


def rows_of(ws, hr=3):
    heads = [c.value for c in ws[hr]]
    return [dict(zip(heads, r)) for r in
            ws.iter_rows(min_row=hr + 1, values_only=True) if r[0]]


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-9
    return a == b


for name, hr in ((u"GAPS", 1), (u"GAPS_SL", 3), (u"GAPS_ONE", 1)):
    path = os.path.join(OUT, name + ".xlsx")
    if not os.path.exists(path):
        check(False, name + ": no workbook")
        continue
    wb = openpyxl.load_workbook(path, data_only=True)
    one = name == u"GAPS_ONE"
    for what, cat, eid, head, want in CELLS:
        if one and head.startswith(u"BOQ "):
            head = head[4:]
        sheet = u"All Elements" if one else cat
        if sheet not in wb.sheetnames:
            check(False, u"{0}: no sheet {1}".format(name, sheet))
            continue
        heads, rows = table(wb[sheet], hr)
        row = rows.get(str(eid))
        if row is None:
            check(False, u"{0}/{1}: {2} not on the sheet".format(name, cat, eid))
            continue
        if head not in heads:
            cand = [h for h in heads if (h or u"").startswith(head + u" [")]
            if len(cand) == 1 and want is not None:
                head = cand[0]       # origin in brackets
        if head not in heads:
            check(False, u"{0}/{1}: {2}: no column '{3}'".format(
                name, cat, what, head))
            continue
        check(same(row[head], want), u"{0}/{1} {2} '{3}': got {4!r}, expected "
              u"{5!r} ({6})".format(name, cat, eid, head, row[head], want, what))
    if one:
        _h, rows = table(wb[u"All Elements"], hr)
        check(sorted(r[u"Category"] for r in rows.values()
                     if (r[u"Category"] or u"").startswith(u"Pipes")) ==
              [u"Pipes", u"Pipes (line style)"], name + ": line style mixed")
    else:
        # the line style is its own category
        check(u"Pipes" in wb.sheetnames and sorted(table(
            wb[u"Pipes"], hr)[1]) == [u"1302"],
            name + ": a line style is mixed with the category Pipes")
        # two parameters of one name keep their columns
        heads, rows = table(wb[u"Planting"], hr)
        cols = [h for h in heads if (h or u"").startswith(u"Note")]
        check(len(cols) == 2 and
              set(tuple(rows[k].get(c) for k in (u"1501", u"1502"))
                  for c in cols) == set([(u"x1", u"x2"), (u"y1", u"y2")]),
              name + ": two parameters named alike: " + repr(
                  [[rows[k].get(c) for c in cols] for k in (u"1501", u"1502")]))
    # Element data after every parameter, coordinates in the order X Y Z
    heads, _r = table(wb[u"All Elements" if one else u"Columns"], hr)
    pos = [heads.index(h) for h in (u"Mark", u"UniqueId", u"Location X (m)",
                                    u"Location Y (m)", u"Location Z (m)")
           if h in heads]
    check(len(pos) == 5 and pos == sorted(pos), name + ": element data order")
    if one and u"UniqueId" in heads:
        late = [h for h in (u"Finish", u"Nominal", u"Late Shared")
                if h in heads and heads.index(h) > heads.index(u"UniqueId")]
        check(not late, name + ": parameters after the element data " +
              repr(late))
    # Data Quality
    if u"Data Quality" not in wb.sheetnames:
        check(False, name + ": no Data Quality sheet")
    else:
        got = set((r[u"Finding"].split(u" (")[0], r[u"Category"],
                   r[u"Elements"], r[u"ElementIDs (first 20)"] if
                   u"ElementIDs (first 20)" in r else
                   [v for k, v in r.items() if k.startswith(u"ElementIDs")][0])
                  for r in rows_of(wb[u"Data Quality"]))
        want = set([
            (u"Same Mark on several elements", u"Columns", 2, u"2201, 2202"),
            (u"Same type at the same place", u"Columns", 2, u"2201, 2202"),
            (u"Same type at the same place", u"Walls", 2, u"2302, 2303"),
            (u"Demolished element exported", u"Columns", 1, u"2203"),
            (u"No level", u"Casework", 1, u"1401"),
            (u"Zero area", u"Walls", 1, u"2301")])
        check(all(r[u"Source"] == u"Host model" for r in
                  rows_of(wb[u"Data Quality"])),
              name + ": a finding without its model")
        check(got == want, name + ": Data Quality: " + repr(
            sorted(got ^ want)))
    if u"Material Takeoff" not in wb.sheetnames:
        check(False, name + ": no Material Takeoff sheet")
    else:
        got = dict(((r[u"Material"], r[u"Applied as"]),
                    (r[u"Elements"], round(r[u"Area (m²)"], 6),
                     round(r[u"Volume (m³)"], 6)))
                   for r in rows_of(wb[u"Material Takeoff"])
                   if r[u"Material"])
        check(got == {(u"Concrete C30/37", u"Body"): (3, 10.8, 0.81),
                      (u"White Paint", u"Paint"): (3, 1.5, 0.0)},
              name + ": materials " + repr(got))
    checks = dict((r[u"Check"], r) for r in rows_of(wb[u"Checks"]))
    bad = [k for k, r in checks.items() if r[u"Result"] not in (u"PASS", u"INFO")]
    check(not bad, name + ": Checks not PASS: " + repr(bad))
    acc = checks.get(u"Every element Revit returned is accounted for")
    # the elements of gap_model without a category: 91-95 and 2401
    check(acc is not None and u"6 without a category" in (acc[u"Note"] or u""),
          name + ": elements without a category not reported")

import io
import json
_g = json.load(io.open(os.path.join(OUT, "gaps.json"), encoding="utf-8"))
# 30 slow volumes, three workbooks: each read once
check(_g.get("slow_calls") == 90, "slow volume read {0} times, not 90".format(
    _g.get("slow_calls")))
print("GAPS FAILS: {0}".format(len(FAILS)))
for f in FAILS:
    print("  FAIL " + f)
sys.exit(1 if FAILS else 0)
