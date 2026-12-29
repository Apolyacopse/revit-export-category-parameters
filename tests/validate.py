# -*- coding: utf-8 -*-
"""
Independent oracle (CPython + openpyxl + LibreOffice) for the workbooks the
IronPython runs wrote.  Nothing here imports the script: expected rows and
values are recomputed from model.json (the stub model as plain data) with
this file's own unit factors and rules.

    python3 validate.py <out_dir>
"""
from __future__ import print_function
import decimal
import io
import json
import math
import os
import subprocess
import sys
import zipfile

import openpyxl

OUT = sys.argv[1]
FAILS = []
NOTES = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    return cond


# -- independent unit model -----------------------------------------------
FT = 0.3048
FACTOR = {   # (a, b, symbol): display = a + b * internal
    "m": (0, FT, u"m"), "mm": (0, FT * 1000, u"mm"), "cm": (0, FT * 100, u"cm"),
    "ft": (0, 1.0, u"ft"), "in": (0, 12.0, u"in"),
    "m2": (0, FT * FT, u"m²"), "mm2": (0, FT * FT * 1e6, u"mm²"),
    "m3": (0, FT ** 3, u"m³"), "L": (0, FT ** 3 * 1000, u"L"),
    "C": (-273.15, 1.0, u"°C"), "F": (-459.67, 1.8, u"°F"),
    "Ls": (0, FT ** 3 * 1000, u"L/s"), "CFM": (0, 60.0, u"CFM"),
    "W": (0, FT * FT, u"W"), "kW": (0, FT * FT / 1000, u"kW"),
    "A": (0, 1.0, u"A"), "ftp": (0, 1.0, u"ft"), "SF": (0, 1.0, u"SF"),
    "CF": (0, 1.0, u"CF"), "inp": (0, 12.0, u"Inches"),
}
LEN = {u"m": "m", u"mm": "mm", u"cm": "cm", u"ft": "ft", u"in": "in"}
AREA = {u"m²": "m2", u"mm²": "mm2"}
VOL = {u"m³": "m3", u"L": "L"}


def unit_for(spec, units):
    length, area, vol, other = units[:4]
    if spec in ("Length", "Distance"):
        return LEN[length]
    if spec == "Area":
        return AREA[area]
    if spec == "Volume":
        return VOL[vol]
    if other == "metric":
        return {"DuctSize": "mm", "CableTraySize": "mm", "AirFlow": "Ls",
                "HvacTemperature": "C", "ElectricalPower": "W",
                "Current": "A"}.get(spec)
    return {"DuctSize": "inp", "CableTraySize": "inp", "AirFlow": "CFM",
            "HvacTemperature": "F", "ElectricalPower": "kW",
            "Current": "A"}.get(spec)


def round_half_up(x, d):
    """Oracle: decimal half-up of the shortest decimal form of x (2.675 ->
    2.68), independent of the script's float arithmetic."""
    if d is None:
        return float("%.10g" % x)
    q = decimal.Decimal(repr(abs(x))).quantize(
        decimal.Decimal(1).scaleb(-d), rounding=decimal.ROUND_HALF_UP)
    v = float(q)
    return v if (x >= 0 or not v) else -v


DUP_BIPS = set(["ELEM_CATEGORY_PARAM", "ELEM_CATEGORY_PARAM_MT", "ELEM_FAMILY_PARAM",
                "ELEM_TYPE_PARAM", "ELEM_FAMILY_AND_TYPE_PARAM", "SYMBOL_ID_PARAM",
                "SYMBOL_NAME_PARAM", "SYMBOL_FAMILY_NAME_PARAM",
                "SYMBOL_FAMILY_AND_TYPE_NAMES_PARAM", "ALL_MODEL_TYPE_NAME",
                "ALL_MODEL_FAMILY_NAME"])
NOT_BOQ = set([u"Piping Systems", u"Levels", u"Generic Annotations",
               u"Legend Components", u"Sun Path", u"Survey Point", u"Areas",
               u"Area Based Load Type", u"Material Assets", u"Plan_A.dwg",
               u"Site Survey.DXF", u"<Sketch>", u"Shaft Openings",
               u"Railing Rail Path Extension Lines", u"Mass",
               u"Elementi di dettaglio",
               u"General arrangement import",
               u"Center line", u"<Path of Travel Lines>", u"Medium Lines",
               u"Electrical Analytical Bus", u"Circuiti interni"])


def converted(p, units):
    u = unit_for(p["spec"], units)
    if u is None:
        return float(p["value"])
    a, b, _ = FACTOR[u]
    return a + b * float(p["value"])


def expected_value(p, units, refs):
    v = p["value"]
    if v is None:
        return None
    st = p["storage"]
    if st == "String":
        return v if v != u"" else None
    if st == "Double":
        return round_half_up(converted(p, units), units[4] if len(units) > 4 else 2)
    if st == "Integer":
        if p["yesno"]:
            return u"Yes" if v else u"No"
        if p["vs"] is not None and p["vs"] != str(v):
            return p["vs"]
        return int(v)
    if st == "ElementId":
        if p["vs"]:
            return p["vs"]
        return refs.get(str(v["ref"]), str(v["ref"]))
    return v


# Element data (1.5.0): not parameters.  The stub elements of this model
# know only their UniqueId; the other columns are checked by validate_gaps.
INFO_ROWS = (u"Slow quantities left out", u"Types with a picture",
             u"Data Quality findings", u"Linked models placed more than once")


def header_for(p, units):
    if p["storage"] == "Double":
        u = unit_for(p["spec"], units)
        if u is not None:
            return u"{0} ({1})".format(p["name"], FACTOR[u][2])
    return p["name"]


def pkey(p):
    if p["bip"]:
        return "B:" + p["bip"]
    if p["guid"]:
        return "S:" + p["guid"]
    # a name alone does not tell a Length from a Number (1.5.0)
    return "N:" + p["name"] + "/" + (
        p["spec"] or "" if p["storage"] == "Double" else
        "YesNo" if p["yesno"] else p["storage"])


def origin(p):
    if p["bip"]:
        return u"Built-in"
    if p["guid"]:
        return u"Shared"
    return u"Project" if p["name"] in (u"Fire Rating", u"Zone") else u"Family"


def num_eq(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-8 * max(1.0, abs(b))
    return a == b


def recalc(path):
    d = os.path.join(OUT, "recalc")
    if not os.path.isdir(d):
        os.makedirs(d)
    subprocess.call(["soffice", "--headless", "--calc", "--convert-to", "xlsx",
                     "--outdir", d, path], stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL, timeout=240)
    out = os.path.join(d, os.path.basename(path))
    return out if os.path.exists(out) else None


def structure(path, wb):
    name = os.path.basename(path)
    check(wb.sheetnames[0] == u"Summary", name + ": first sheet is not Summary")
    check(wb.active.title == u"Summary", name + ": active sheet is not Summary")
    fonts = set()
    for ws in wb.worksheets:
        check(len(ws.merged_cells.ranges) == 0,
              u"{0}/{1}: merged cells".format(name, ws.title))
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    fonts.add(c.font.name)
    check(fonts == set([u"Tahoma"]), name + ": fonts " + repr(fonts))
    with zipfile.ZipFile(path) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        check("creator" not in core and "lastModifiedBy" not in core,
              name + ": author in core properties")
    defined = []
    try:
        defined = [dn for dn in wb.defined_names]
    except Exception:
        pass
    return fonts


NO_BBOX = set([u"Piping Systems", u"Generic Annotations", u"Levels",
               u"Sun Path"])
JPEG_SIG = b"\xff\xd8\xff"
PNG_SIG = b"\x89PNG\r\n\x1a\n"


def picture_fill(data):
    """(share of the picture's width or height the content spans, grey
    level of the corner): the element must be zoomed to, on white."""
    import io as _io
    from PIL import Image
    im = Image.open(_io.BytesIO(data)).convert("L")
    im = im.crop((3, 3, im.size[0] - 3, im.size[1] - 3))   # resampling edge
    w, h = im.size
    bg = im.getpixel((2, 2))
    box = im.point(lambda v: 255 if abs(v - bg) > 24 else 0).getbbox()
    if box is None:
        return 0.0, bg
    return (max((box[2] - box[0]) / float(w), (box[3] - box[1]) / float(h)),
            im.getpixel((2, 2)))


def _sheet_part(z, title):
    """xl/worksheets/sheetN.xml of the sheet named *title*."""
    import re as _re
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = _re.search(u'<sheet name="{0}" sheetId="\\d+" r:id="(rId\\d+)"'
                   .format(_re.escape(title)), wbx)
    if not m:
        return None
    t = _re.search(u'Id="{0}" [^>]*Target="([^"]+)"'.format(m.group(1)), rels)
    return u"xl/" + t.group(1) if t else None


def check_catalogue(path, wb, sc, model):
    """Type Catalogue (pictures option): rows recounted from the model data,
    pictures anchored on their rows, media valid, links on the right rows."""
    import re as _re
    name = os.path.basename(path)
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if not sc["options"].get("pictures"):
            check(u"Type Catalogue" not in wb.sheetnames and
                  not any(n.startswith("xl/drawings/") or
                          n.startswith("xl/media/") for n in names),
                  name + ": pictures written although the option is off")
            return
        if not check(u"Type Catalogue" in wb.sheetnames,
                     name + ": no Type Catalogue sheet"):
            return
        ws = wb[u"Type Catalogue"]
        heads, rows = read_table(ws, 3)
        rows = []
        for r in range(4, ws.max_row + 1):
            if ws.cell(r, 2).value is None:
                continue
            rows.append((r, dict(zip(heads, [ws.cell(r, c).value for c in
                                              range(1, len(heads) + 1)]))))
        # expected: one row per category + source + family + type
        exp = {}
        for e in scenario_elements(model, sc):
            k = (e["category"], e["source"], e["family"], e["type"])
            exp[k] = exp.get(k, 0) + 1
        gotk = {}
        for r, row in rows:
            k = (row[u"Category"], row[u"Source"], row[u"Family"] or u"",
                 row[u"Type"] or u"")
            gotk[k] = gotk.get(k, 0) + (row[u"Elements"] or 0)
        check(gotk == exp, name + ": Type Catalogue rows " + repr(
            sorted(set(gotk.items()) ^ set(exp.items()))[:6]))
        # no picture: no 3D extent; no own geometry (linked); nothing visible
        NO_GEO = {(u"Host model", u"Mass"): u"nothing visible",
                  (u"Linked MEP", u"Walls"): u"no 3D geometry of its own"}
        want_pic = set(r for r, row in rows if row[u"Category"] not in NO_BBOX
                       and (row[u"Source"], row[u"Category"]) not in NO_GEO)
        for r, row in rows:
            if r in want_pic:
                continue
            why = NO_GEO.get((row[u"Source"], row[u"Category"]),
                             u"no 3D extent")
            check(why in (row[u"Picture"] or u""),
                  u"{0}: row {1} note {2!r}, expected {3!r}".format(
                      name, r, row[u"Picture"], why))
        # drawing: one anchor per picture row, column A, valid media
        part = _sheet_part(z, u"Type Catalogue")
        srels = part.replace(u"worksheets/", u"worksheets/_rels/") + u".rels"
        check(srels in names, name + ": sheet relationships missing")
        sx = z.read(part).decode("utf-8")
        check(u'<drawing r:id="rId1"/>' in sx, name + ": no drawing in sheet")
        dpath = u"xl/drawings/" + _re.search(
            u'Target="../drawings/([^"]+)"', z.read(srels).decode("utf-8")).group(1)
        dx = z.read(dpath).decode("utf-8")
        drels = z.read(dpath.replace(u"drawings/", u"drawings/_rels/") +
                       u".rels").decode("utf-8")
        targets = dict(_re.findall(u'Id="(rId\\d+)"[^>]*Target="../media/([^"]+)"',
                                   drels))
        anchored = set()
        for m in _re.finditer(
                u"<xdr:from><xdr:col>(\\d+)</xdr:col>.*?<xdr:row>(\\d+)</xdr:row>"
                u".*?<xdr:to><xdr:col>(\\d+)</xdr:col>.*?<xdr:row>(\\d+)</xdr:row>"
                u".*?r:embed=\"(rId\\d+)\"", dx):
            c0, r0, c1, r1, rid = m.groups()
            check(c0 == u"0" and c1 == u"1" and int(r1) == int(r0) + 1,
                  name + ": picture anchor not in one cell of column A")
            anchored.add(int(r0) + 1)
            media = u"xl/media/" + targets.get(rid, u"?")
            if check(media in names, name + ": media missing " + media):
                head = z.read(media)[:8]
                check(head.startswith(JPEG_SIG) or head.startswith(PNG_SIG),
                      name + ": media is not JPEG / PNG " + media)
                fill, corner = picture_fill(z.read(media))
                check(corner >= 235, u"{0}: picture background not white "
                      u"({1}) {2}".format(name, corner, media))
                check(fill >= 0.5, u"{0}: element fills {1:.0%} of the "
                      u"picture - not zoomed to it {2}".format(name, fill, media))
        trays = (RESULTS.get("tray_ids") or [None, None])
        for r, row in rows:
            if row[u"Category"] == u"Cable Trays" and r in want_pic:
                # first sample has no geometry: the second one is pictured
                check(row[u"Pictured ElementID"] == trays[1],
                      u"{0}: cable tray pictured {1}, expected {2}".format(
                          name, row[u"Pictured ElementID"], trays[1]))
        check(anchored == want_pic, u"{0}: pictures on rows {1} expected {2}"
              .format(name, sorted(anchored)[:8], sorted(want_pic)[:8]))
        ct = z.read("[Content_Types].xml").decode("utf-8")
        check(u'Extension="jpg"' in ct and u'Extension="png"' in ct,
              name + ": picture content types")
        check(u'PartName="/' + dpath + u'"' in ct, name + ": drawing content type")
    # "Go to rows": first data row of the type, same family / type
    for r, row in rows:
        link = ws.cell(r, 8).hyperlink
        if not check(link is not None and link.location,
                     u"{0}: row {1} without link".format(name, r)):
            continue
        sh, cell = link.location.rsplit(u"!", 1)
        sh = sh.strip(u"'").replace(u"''", u"'")
        rr = int(cell[1:])
        dws = wb[sh]
        hr = 3 if sc["layout"] == "sheet_link" else 1
        dheads = [dws.cell(hr, c).value for c in range(1, dws.max_column + 1)]
        drow = dict(zip(dheads, [dws.cell(rr, c).value for c in
                                 range(1, len(dheads) + 1)]))
        prev = dict(zip(dheads, [dws.cell(rr - 1, c).value for c in
                                 range(1, len(dheads) + 1)]))
        same = lambda d: ((d.get(u"Family") or u"") == (row[u"Family"] or u"") and
                          (d.get(u"Type") or u"") == (row[u"Type"] or u"") and
                          d.get(u"Category", row[u"Category"]) == row[u"Category"])
        check(same(drow), u"{0}: row {1} links to another type ({2})".format(
            name, r, link.location))
        check(rr == hr + 1 or not same(prev),
              u"{0}: row {1} link is not the first row of the type".format(name, r))


def register(wb):
    """Summary sheet register -> {sheet name: (contents, category)}."""
    ws = wb["Summary"]
    out = {}
    head = None
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == u"Sheet" and ws.cell(r, 2).value == u"Contents":
            head = r
            continue
        if head and ws.cell(r, 1).value:
            out[ws.cell(r, 1).value] = (ws.cell(r, 2).value, ws.cell(r, 3).value,
                                        ws.cell(r, 6).value)
    return out


def scenario_elements(model, sc):
    els = []
    srcs = set(sc["sources"])
    for e in model["elements"]:
        if e["source"] not in srcs:
            continue
        if e["source"] != u"Host model" and sc["scope"] == "view" and \
                RESULTS["revit"] >= 2024 and e["id"] not in model["link_view_ids"]:
            continue
        if e["source"] == u"Host model":
            if sc["scope"] == "view" and e["id"] not in model["view_ids"]:
                continue
            if sc["scope"] == "selection" and e["id"] not in model["selection"]:
                continue
        if sc["options"]["skip_center_lines"] and e["category"] == u"Center line":
            continue
        f = sc["filters"]
        if f[0] is not None and e["phase"] not in f[0]:
            continue
        if f[1] is not None and e["workset"] not in f[1]:
            continue
        if f[2] is not None and e["option"] not in f[2]:
            continue
        if sc["categories"] and e["category"] not in sc["categories"]:
            continue
        els.append(e)
    return els


def expected_columns(e, sc, units):
    """{header: value} for the parameters the scenario exports."""
    mode = sc["mode"]
    if mode == "identity":
        return {}
    params = {}
    for p in e["type_params"]:
        params[pkey(p)] = p
    for p in e["params"]:
        params[pkey(p)] = p
    if mode == "all":
        params = dict((k, p) for k, p in params.items()
                      if p["bip"] not in DUP_BIPS)
    if mode == "picked":
        names = sc["custom"].get(e["category"], sc["shared"])
        keep = {}
        for k, p in params.items():
            if p["name"] in names and not (p["name"] == u"Width" and
                                           not p["bip"]):
                if p["name"] == u"Length" and not p["bip"] and \
                        e["category"] not in sc["custom"]:
                    continue     # the picked Length is the built-in one
                keep[k] = p
        params = keep
    # same-name parameters get their origin in brackets (validator rule)
    out = {}
    for k, p in params.items():
        out[k] = (header_for(p, units), expected_value(p, units, REFS), p)
    return out


def data_sheets(wb, reg, layout):
    return [n for n, v in reg.items() if v[0] == u"Category data"]


def read_table(ws, header_row):
    heads = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if vals[0] is None:
            continue
        rows.append(dict(zip(heads, vals)))
    return heads, rows


INDEX = {}


def load_index(wb, hr):
    """Parameter Index -> {(category, parameter, built-in/GUID): header}."""
    INDEX.clear()
    if u"Parameter Index" not in wb.sheetnames:
        return
    ws = wb[u"Parameter Index"]
    for r in range(4, ws.max_row + 1):
        cat, par = ws.cell(r, 1).value, ws.cell(r, 2).value
        if not cat:
            continue
        link = ws.cell(r, 8).hyperlink
        if link is None:
            continue
        loc = link.location
        sheet, ref = loc.rsplit(u"!", 1)
        sheet = sheet.strip(u"'").replace(u"''", u"'")
        col = u"".join(ch for ch in ref if ch.isalpha())
        header = wb[sheet][u"{0}{1}".format(col, hr)].value
        INDEX[(cat, par, ws.cell(r, 13).value or u"")] = header


EMPTY_COLS = set()
HAS_VALUE = set()          # (category, parameter name) with a value somewhere


def empty_columns(exp, sc):
    """(category, header) of parameters without a value on every element."""
    seen = {}
    for e in exp:
        for k, (h, v, p) in expected_columns(e, sc, sc["units"]).items():
            key = (e["category"], h)
            seen[key] = seen.get(key, False) or (v is not None)
    return set(k for k, has in seen.items() if not has)


def check_data(path, wb, sc, model):
    name = os.path.basename(path)
    units = sc["units"]
    EMPTY_COLS.clear()
    EMPTY_COLS.update(empty_columns(scenario_elements(model, sc), sc))
    HAS_VALUE.clear()
    for e in scenario_elements(model, sc):
        for k, (h, v, p) in expected_columns(e, sc, sc["units"]).items():
            if v is not None:
                HAS_VALUE.add((e["category"], p["name"]))
    reg = register(wb)
    layout = sc["layout"]
    hr = 3 if layout == "sheet_link" else 1
    exp = scenario_elements(model, sc)
    load_index(wb, hr)
    got = {}
    heads_by_cat = {}
    for sheet in data_sheets(wb, reg, layout):
        ws = wb[sheet]
        heads, rows = read_table(ws, hr)
        if layout == "sheet_link":
            kinds = [ws.cell(2, c).value for c in range(1, len(heads) + 1)]
            check(kinds[:3] == [u"Identity"] * 3, name + ": kind row " + repr(kinds[:4]))
            check(ws.cell(1, 1).value == u"← Summary", name + ": A1 link")
            check(heads[:3] == [u"ElementID", u"Family", u"Type"],
                  name + ": sheet link identity " + repr(heads[:4]))
            check(ws.freeze_panes == u"B4", name + ": freeze " + repr(ws.freeze_panes))
        else:
            check(heads[0] == u"ElementID", name + ": first header")
            check(ws.freeze_panes == u"B2", name + ": freeze " + repr(ws.freeze_panes))
        check(ws.auto_filter.ref is not None, name + "/" + sheet + ": no AutoFilter")
        for row in rows:
            eid = row[u"ElementID"]
            check(isinstance(eid, str), name + ": ElementID not text " + repr(eid))
            cat = row.get(u"Category") or reg[sheet][1]
            got[(cat, eid)] = row
            heads_by_cat.setdefault(cat, heads)
    exp_keys = set((e["category"], e["id"]) for e in exp)
    check(set(got.keys()) == exp_keys,
          u"{0}: rows differ: missing {1} extra {2}".format(
              name, sorted(exp_keys - set(got))[:5], sorted(set(got) - exp_keys)[:5]))
    n_cmp = 0
    for e in exp:
        row = got.get((e["category"], e["id"]))
        if row is None:
            continue
        check(row.get(u"Family", u"") in (e["family"], None) or
              (row.get(u"Family") or u"") == e["family"],
              u"{0}: family {1} {2}".format(name, row.get(u"Family"), e["family"]))
        check((row.get(u"Type") or u"") == e["type"],
              u"{0}: type {1} {2}".format(name, row.get(u"Type"), e["type"]))
        cols = expected_columns(e, sc, units)
        heads = heads_by_cat[e["category"]]
        for k, (h, v, p) in cols.items():
            cands = [x for x in heads if x == h or (x or u"").startswith(h + u" [")]
            if len(cands) > 1:
                ident = p["bip"] or p["guid"] or u""
                hit = INDEX.get((e["category"], p["name"], ident))
                cands = [hit] if hit in heads else []
            if not cands and sc["options"].get("drop_empty", True) and \
                    (e["category"], h) in EMPTY_COLS:
                check(v is None, u"{0}: column {1} left out but {2} has {3!r}"
                      .format(name, h, e["id"], v))
                continue
            if not check(len(cands) == 1, u"{0}: header {1} not unique/found {2}"
                         .format(name, h, cands)):
                continue
            cell = row.get(cands[0])
            n_cmp += 1
            check(num_eq(cell, v), u"{0}: {1} {2} {3}: got {4!r} expected {5!r}"
                  .format(name, e["category"], e["id"], cands[0], cell, v))
        want_uid = sc["options"].get("element_data") and \
            sc["mode"] != "identity"
        check(row.get(u"UniqueId") == (u"uid-" + e["id"] if want_uid else None),
              u"{0}: UniqueId of {1}: {2!r}".format(name, e["id"],
                                                    row.get(u"UniqueId")))
        # nothing written that the model does not have
        known = set(x[0] for x in cols.values())
        for h, val in row.items():
            if val is None or h in (u"ElementID", u"Family", u"Type", u"Source",
                                    u"Source Link", u"Category", u"IFC Class",
                                    u"BOQ Code", u"BOQ Length (m)",
                                    u"BOQ Area (m²)", u"BOQ Volume (m³)",
                                    u"Length (m)", u"Area (m²)",
                                    u"Volume (m³)") or h is None or \
                    h == u"UniqueId" or \
                    h.startswith(u"←"):
                continue
            base = h.split(u" [")[0]
            check(base in known, u"{0}: unexpected value in {1}: {2!r}".format(
                name, h, val))
    NOTES.append(u"{0}: {1} rows, {2} values compared".format(name, len(got), n_cmp))
    return got


def check_boq(path, wb, sc, got):
    if u"BOQ" not in wb.sheetnames:
        return
    name = os.path.basename(path)
    ws = wb["BOQ"]
    lines = {}
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 2).value == u"Line":
            lines[ws.cell(r, 1).value] = [ws.cell(r, c).value for c in range(1, 15)]
    # recompute from the data rows (BOQ Code + quantity columns)
    agg = {}
    one = sc["layout"] == "one_sheet"
    for (cat, eid), row in got.items():
        code = row.get(u"BOQ Code")
        if cat in NOT_BOQ:
            check(code is None, u"{0}: {1} should not be in the BOQ".format(name,
                                                                          cat))
            continue
        if not check(code is not None, name + ": row without BOQ Code " + cat):
            continue
        a = agg.setdefault(code, [0, 0.0, 0.0, 0.0, cat])
        a[0] += 1
        for i, h in enumerate((u"Length (m)", u"Area (m²)", u"Volume (m³)")):
            v = row.get(h if one else u"BOQ " + h)
            if v is not None:
                a[1 + i] += v
    check(set(agg) == set(lines), name + ": BOQ codes differ")
    for code, a in agg.items():
        ln = lines.get(code)
        if ln is None:
            continue
        check(ln[6] == a[0], u"{0}: BOQ {1} elements {2} vs {3}".format(
            name, code, ln[6], a[0]))
        for i in range(3):
            check(num_eq(ln[7 + i], a[1 + i]), u"{0}: BOQ {1} qty {2} {3} vs {4}"
                  .format(name, code, i, ln[7 + i], a[1 + i]))
    # unit rule: Walls m², Ducts m, Lighting Fixtures pcs; insulation split
    units = {}
    for ln in lines.values():
        units.setdefault(ln[2], set()).add(ln[10])
    MAIN = {u"Walls": u"m²", u"Ducts": u"m", u"Lighting Fixtures": u"pcs",
            u"Cable Trays": u"m", u"Rooms": u"m²", u"Pipe Insulations": u"m"}
    for cat, u in MAIN.items():
        if cat in units:
            check(units[cat] <= set([u, u"pcs"]),
                  u"{0}: BOQ units {1} = {2}".format(name, cat, sorted(units[cat])))
    # a metre line: every element has a Length; a pcs line of a metre
    # category: no element has one
    for code, ln in lines.items():
        a = agg.get(code)
        main = MAIN.get(ln[2])
        if a is None or main not in (u"m", u"m²"):
            continue
        qh = u"Length (m)" if main == u"m" else u"Area (m²)"
        n_q = sum(1 for (cat, eid), row in got.items()
                  if row.get(u"BOQ Code") == code and
                  row.get(qh if one else u"BOQ " + qh) is not None)
        if ln[10] == main:
            check(n_q == a[0], u"{0}: {1} {2} line with elements without it"
                  .format(name, code, main))
            check(num_eq(ln[11], a[1] if main == u"m" else a[2]),
                  u"{0}: {1} BOQ Qty".format(name, code))
        else:
            word = u"No Length" if main == u"m" else u"No Area"
            check(n_q == 0 and ln[11] == a[0] and word in (ln[13] or ""),
                  u"{0}: {1} pcs line {2}".format(name, code, ln))


def check_index_and_counts(path, wb, sc, got):
    """Recount Parameter Index, Value Counts and IFC Class from the data."""
    name = os.path.basename(path)
    hr = 3 if sc["layout"] == "sheet_link" else 1
    by_cat = {}
    for (cat, eid), row in got.items():
        by_cat.setdefault(cat, []).append(row)
    if u"Parameter Index" in wb.sheetnames:
        ws = wb[u"Parameter Index"]
        n = 0
        for r in range(4, ws.max_row + 1):
            cat = ws.cell(r, 1).value
            if not cat:
                continue
            if ws.cell(r, 8).hyperlink is None:
                n += 1
                check(ws.cell(r, 12).value == u"Empty - left out" and
                      ws.cell(r, 9).value == 0, u"{0}: left-out Index row {1}/{2}"
                      .format(name, cat, ws.cell(r, 2).value))
                check((cat, ws.cell(r, 2).value) not in HAS_VALUE,
                      u"{0}: {1}/{2} left out but has values".format(
                          name, cat, ws.cell(r, 2).value))
                continue
            loc = ws.cell(r, 8).hyperlink.location
            sheet, ref = loc.rsplit(u"!", 1)
            sheet = sheet.strip(u"'").replace(u"''", u"'")
            col = u"".join(ch for ch in ref if ch.isalpha())
            header = wb[sheet][u"{0}{1}".format(col, hr)].value
            rows = by_cat.get(cat, [])
            filled = sum(1 for x in rows if x.get(header) not in (None, u""))
            n += 1
            check(ws.cell(r, 9).value == filled, u"{0}: Index {1}/{2} filled {3} "
                  u"vs {4}".format(name, cat, header, ws.cell(r, 9).value, filled))
            check(ws.cell(r, 10).value == len(rows), u"{0}: Index rows {1}".format(
                name, cat))
            word = u"Empty" if filled == 0 else (u"Full" if filled == len(rows)
                                                 else u"Partial")
            check(ws.cell(r, 12).value == word, u"{0}: Index coverage {1}/{2}"
                  .format(name, cat, header))
            check(ws.cell(r, 2).value in (header or u""), u"{0}: Index name {1} "
                  u"not in header {2}".format(name, ws.cell(r, 2).value, header))
        NOTES.append(u"{0}: {1} Parameter Index rows recounted".format(name, n))
    if u"Value Counts" in wb.sheetnames:
        ws = wb[u"Value Counts"]
        n = 0
        for r in range(4, ws.max_row + 1):
            if ws.cell(r, 6).value != u"Value":
                continue
            cat, header, val = (ws.cell(r, 1).value, ws.cell(r, 2).value,
                                ws.cell(r, 3).value)
            rows = by_cat.get(cat, [])
            if val == u"(empty)":
                want = sum(1 for x in rows if x.get(header) in (None, u""))
            elif isinstance(val, str):
                want = sum(1 for x in rows if isinstance(x.get(header), str)
                           and x.get(header).lower() == val.lower())
            else:
                want = sum(1 for x in rows if isinstance(x.get(header), (int, float))
                           and abs(x.get(header) - val) < 1e-9)
            n += 1
            check(ws.cell(r, 4).value == want, u"{0}: Value Counts {1}/{2}/{3!r}: "
                  u"{4} vs {5}".format(name, cat, header, val, ws.cell(r, 4).value,
                                       want))
        NOTES.append(u"{0}: {1} Value Counts rows recounted".format(name, n))
    if sc["options"].get("ifc"):
        want = {u"Walls": u"IfcWall", u"Ducts": u"IfcDuctSegment",
                u"Lighting Fixtures": u"IfcLightFixture", u"Rooms": u"IfcSpace",
                u"Cable Trays": u"IfcCableCarrierSegment",
                u"Levels": u"IfcBuildingStorey", u"Areas": u"IfcSpatialZone"}
        for (cat, eid), row in got.items():
            exp = want.get(cat, None)
            if cat == u"Walls" and eid.endswith(u"1004"):
                exp = u"IfcWallStandardCase"
            check((row.get(u"IFC Class") or None) == exp,
                  u"{0}: IFC {1} {2} {3!r}".format(name, cat, eid,
                                                    row.get(u"IFC Class")))


ZEROED = {}
OVERALL = {}


def expected_zeroed(exp, sc):
    """Values rounded to 0 that are not 0: instance values per element, type
    values once per type (the script reads a type once)."""
    d = sc["units"][4] if len(sc["units"]) > 4 else 2
    if d is None:
        return 0
    n = 0
    seen_types = set()
    for e in exp:
        cols = expected_columns(e, sc, sc["units"])
        inst_keys = set(pkey(p) for p in e["params"])
        tkey = (e["source"], e["family"], e["type"])
        for k, (h, v, p) in cols.items():
            if p["storage"] != "Double" or p["value"] in (None, 0, 0.0):
                continue
            if round_half_up(converted(p, sc["units"]), d) != 0:
                continue
            if k in inst_keys:
                n += 1
            elif (tkey, k) not in seen_types:
                seen_types.add((tkey, k))
                n += 1
    return n


def compare_recalc(path, rec):
    name = os.path.basename(path)
    a = openpyxl.load_workbook(path, data_only=True)
    f = openpyxl.load_workbook(path)
    b = openpyxl.load_workbook(rec, data_only=True)
    n = 0
    for ws in f.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(u"="):
                    n += 1
                    cv = a[ws.title][c.coordinate].value
                    rv = b[ws.title][c.coordinate].value
                    if isinstance(cv, (int, float)) or isinstance(rv, (int, float)):
                        ok = isinstance(rv, (int, float)) and isinstance(
                            cv, (int, float)) and abs(cv - rv) <= 1e-6 * max(1, abs(rv))
                    else:
                        ok = (cv or u"") == (rv or u"")
                    check(ok, u"{0}/{1}!{2}: cached {3!r} recalculated {4!r} ({5})"
                          .format(name, ws.title, c.coordinate, cv, rv, c.value[:80]))
    ck = b["Checks"]
    res = []
    for r in range(4, ck.max_row + 1):
        if not ck.cell(r, 1).value:
            continue
        word = ck.cell(r, 5).value
        if ck.cell(r, 1).value == u"Non-zero values shown as 0 after rounding":
            want = ZEROED.get(name, 0)
            check(ck.cell(r, 4).value == want, u"{0}: zeroed {1} vs independent {2}"
                  .format(name, ck.cell(r, 4).value, want))
            check(word == (u"INFO" if want else u"PASS"),
                  name + ": rounding row " + repr(word))
            res.append(u"PASS" if word in (u"PASS", u"INFO") else word)
            OVERALL[name] = u"PASS"
            continue
        if ck.cell(r, 1).value in INFO_ROWS:
            check(word in (u"PASS", u"INFO"), u"{0}: {1}: {2!r}".format(
                name, ck.cell(r, 1).value, word))
            res.append(u"PASS")
            continue
        res.append(word)
    check(res and all(x == u"PASS" for x in res),
          u"{0}: Checks after recalculation {1}".format(name, res))
    s = b["Summary"]
    overall = [s.cell(r, 2).value for r in range(1, 25)
               if s.cell(r, 1).value == u"Checks result"]
    check(overall == [OVERALL.get(name, u"PASS")],
          name + ": Summary Checks result " + repr(overall))
    NOTES.append(u"{0}: {1} formulas recalculated by LibreOffice, Checks {2}"
                 .format(name, n, sorted(set(res))))


model = json.load(io.open(os.path.join(OUT, "model.json"), encoding="utf-8"))
REFS = model["refs"]
results = json.load(io.open(os.path.join(OUT, "results.json"), encoding="utf-8"))
RESULTS = results
check(results.get("G_part_left") is False and results.get("G_file") is False,
      "cancel left a file behind")
check(results["sources"] == [[u"Host model", True, 1], [u"Linked MEP", True, 2],
                              [u"Structure.rvt", False, 0]],
      "sources: " + repr(results["sources"]))
# every picture: only the element (no linked model, at most one copy of a
# linked element, one host element - or the wall with its hosted light),
# view Coordination / Shaded / Fine, Thin Lines on while exporting
pair = set(results.get("dep_pair") or [])
for k, ex in enumerate(results.get("exports") or []):
    vis = set(ex["visible"])
    links = [v for v in vis if v.startswith(u"L:")]
    shapes = [v for v in vis if v.startswith(u"S:")]
    host = set(v for v in vis if v.startswith(u"H:"))
    alone = not links and len(shapes) <= 1 and not (shapes and host) and \
        (len(host) <= 1 or host == pair)
    check(alone, u"picture {0} shows more than the element: {1}".format(
        k, sorted(vis)[:8]))
    check(ex["thin"] is True and ex["style"] == u"Shading" and
          ex["detail"] == u"Fine" and ex["discipline"] == u"Coordination" and
          ex.get("parts") == u"ShowPartsAndOriginal",
          u"picture {0} view settings: {1}".format(k, ex))
check(any(set(e["visible"]) == pair for e in results.get("exports") or []),
      "the wall was never pictured with its hosted light")
check(any(any(v.startswith(u"S:") for v in e["visible"])
          for e in results.get("exports") or []),
      "no linked element was pictured as a copy")
check(results.get("thin_after") is False, "Thin Lines not restored")
check(results.get("mesh_copies", 0) >= 1,
      "an open shell of a linked element was not copied as triangles")
ps = results.get("pic_state") or {}
check(ps.get("views_left") == 0 and ps.get("shapes_left") == 0 and
      ps.get("committed_outside_group") == 0 and
      ps.get("modified") is False and not ps.get("tx_open") and
      not ps.get("group_open"),
      "pictures left the model changed: " + repr(ps))
check(ps.get("group_starts") == ps.get("group_rollbacks") and
      ps.get("group_starts", 0) >= 3, "transaction groups: " + repr(ps))
pc = results.get("pic_cancel") or {}
check(pc.get("cancelled") and not pc.get("file") and not pc.get("part") and
      pc.get("exports") == 2, "cancel during pictures: " + repr(pc))
check(results.get("link_cancel") == [[True, False], [False, True]],
      "per link, cancelled after the first: " + repr(results.get("link_cancel")))
pr = results.get("pic_readonly") or {}
# no picture asked for could be taken: reported, the export itself is fine
check(pr.get("ok") and pr.get("groups") == 0 and pr.get("overall") == u"REVIEW",
      "read-only model: " + repr(pr))
# slow quantity (hidden duct Volume, 25 ms a call): left out after a sample
check(results.get("slow_calls", 10 ** 9) < 1000,
      "slow duct Volume read {0} times".format(results.get("slow_calls")))
for sname, sc in sorted(results["scenarios"].items()):
    if sname.startswith("A_"):
        wba = openpyxl.load_workbook(sc["results"][0]["path"], read_only=True)
        notes = [r[5] for r in wba["Checks"].iter_rows(min_row=4, values_only=True)
                 if r[0] == u"Slow quantities left out"]
        check(notes and u"Ducts / Volume" in (notes[0] or u""),
              "slow quantities not reported on Checks: " + repr(notes))
sc_ = results.get("selfcheck") or {}
check(sc_.get("round") == [2.68, 1.01, -2.68, 0.13, 0.0, 0.0, 8.53],
      "round half up: " + repr(sc_.get("round")))
check(sc_.get("round0") == [1.0, 2.0, 3.0, -1.0],
      "round half up (0): " + repr(sc_.get("round0")))
check(not any(math.copysign(1, v) < 0 for v in (sc_.get("round") or [])[4:6]),
      "round half up returned -0.0")
check(sc_.get("number_text") == u"123456789.46",
      "number text cut: " + repr(sc_.get("number_text")))
check(sc_.get("plan_outputs") == [u"X - Host model.xlsx", u"X - MEP.xlsx",
                                  u"X - MEP (2).xlsx"],
      "per-link names: " + repr(sc_.get("plan_outputs")))
check(sc_.get("history") not in (None, u"History"),
      "reserved sheet name: " + repr(sc_.get("history")))
check(sc_.get("count_ok") is True, "filtered_count differs from filtered_items")
for sname, sc in sorted(results["scenarios"].items()):
    if sc["layout"] == "one_sheet":
        for r in sc["results"]:
            if r["ok"]:
                names = openpyxl.load_workbook(r["path"], read_only=True).sheetnames
                check(u"All Elements" in names,
                      sname + ": one-sheet data sheet named " + repr(names))
    if sc["mode"] == "identity":
        for r in sc["results"]:
            if r["ok"]:
                names = openpyxl.load_workbook(r["path"], read_only=True).sheetnames
                check(u"Parameter Index" not in names,
                      sname + ": empty Parameter Index written (Identity only)")
    if sname.startswith("M_"):
        # one sheet without BOQ: Length / Area / Volume still filled
        for r in sc["results"]:
            wbm = openpyxl.load_workbook(r["path"], data_only=True)
            hm, rm = read_table(wbm[u"All Elements"], 1)
            n_len = sum(1 for x in rm if x.get(u"Length (m)") is not None)
            check(n_len > 0, sname + ": Length (m) column empty")
            check(u"BOQ" not in wbm.sheetnames, sname + ": BOQ sheet written")
for sname, sc in sorted(results["scenarios"].items()):
    if sname.startswith("G_"):
        check(all(r["cancelled"] for r in sc["results"]), "G not cancelled")
        continue
    paths = [r["path"] for r in sc["results"]]
    for r in sc["results"]:
        check(r["ok"], u"{0}: export failed {1}".format(sname, r["error"]))
    if sc["per_link"]:
        check(len(paths) == 2, "per link: {0} files".format(len(paths)))
    for path in paths:
        if not os.path.exists(path):
            check(False, "missing " + path)
            continue
        wb = openpyxl.load_workbook(path)
        structure(path, wb)
        wb = openpyxl.load_workbook(path, data_only=True)
        sc2 = dict(sc)
        if sc["per_link"]:
            sc2["sources"] = [u"Linked MEP"] if path.endswith(u"Linked MEP.xlsx") \
                else [u"Host model"]
        got = check_data(path, wb, sc2, model)
        ZEROED[os.path.basename(path)] = expected_zeroed(
            scenario_elements(model, sc2), sc2)
        check_boq(path, wb, sc2, got)
        check_index_and_counts(path, wb, sc2, got)
        check_catalogue(path, wb, sc2, model)
        rec = recalc(path)
        if check(rec is not None, "LibreOffice could not recalculate " + path):
            compare_recalc(path, rec)

for n in NOTES:
    print(u"  " + n)
print(u"FAILS: {0}".format(len(FAILS)))
for f in FAILS[:60]:
    print(u"  FAIL " + f)
sys.exit(1 if FAILS else 0)
