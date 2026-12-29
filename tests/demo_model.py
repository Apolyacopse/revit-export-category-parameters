# -*- coding: utf-8 -*-
"""
Invented project for the documentation pictures and the video: no data of a
real building.  Run: run_ipy.py demo <out_dir>
"""
from __future__ import print_function
import fake_revit as R

S, D, E = R.S, R.D, R.E
B, SP, FT, G = R.B, R.SPECS, R.FT, R.GROUP
P = R.Parameter


class _Loc(object):
    def __init__(self, x, y, z):
        self.Point = R.XYZ(x / FT, y / FT, z / FT)


def build(version=2025, out_json=None):
    doc = R.Document(u"Demo Office Building",
                     u"C:\\Projects\\Demo Office Building.rvt",
                     project_params=[u"Zone"])
    levels = [doc.add(R.Element(doc, 50 + i, R.Category(u"Levels", -2000240),
                                u"Level {0:02d}".format(i))) for i in range(4)]
    phase = doc.add(R.Element(doc, 60, None, u"New Construction"))
    doc.Phases = [phase]
    doc._extra.append(R.ViewFamilyType(doc, 6002,
                                       R.ViewFamily.ThreeDimensional))
    n = [200, 310000]

    def cat(name, cid, materials=False):
        c = R.Category(name, cid)
        c.HasMaterialQuantities = materials
        return c

    def typ(c, fam, name, *params):
        n[0] += 1
        t = doc.add(R.ElementType(doc, n[0], c, name))
        t.add(P(u"Family Name", S, fam, bip=B.SYMBOL_FAMILY_NAME_PARAM))
        t.add(P(u"Type Name", S, name, bip=B.SYMBOL_NAME_PARAM))
        for p in params:
            t.add(p)
        return t

    def el(c, t, i, *params):
        n[1] += 1
        e = doc.add(R.Element(doc, n[1], c, t._name, t.Id.Value))
        e.LevelId = levels[i % 4].Id
        e.CreatedPhaseId = phase.Id
        e.Location = _Loc(1.5 + (i * 37 % 480) / 10.0, 2 + (i * 53 % 310) / 10.0,
                          3.5 * (i % 4) + 2.8)
        for p in params:
            e.add(p)
        e.add(P(u"Zone", S, u"Zone " + u"ABCD"[i % 4]))
        return e

    def length(v):
        return P(u"Length", D, v / FT, SP["Length"], G("geometry"),
                 B.CURVE_ELEM_LENGTH, read_only=True)

    def area(v):
        return P(u"Area", D, v / FT ** 2, SP["Area"], G("geometry"),
                 B.HOST_AREA_COMPUTED, read_only=True)

    def volume(v):
        return P(u"Volume", D, v / FT ** 3, SP["Volume"], G("geometry"),
                 B.HOST_VOLUME_COMPUTED, read_only=True)

    def size(v):
        return P(u"Size", S, v, bip=B.RBS_CALCULATED_SIZE, read_only=True)

    def mark(v):
        return P(u"Mark", S, v, bip=B.ALL_MODEL_MARK)
    c = cat(u"Walls", -2000011, True)
    mats = [doc.add(R.Element(doc, 70 + i, None, m)) for i, m in enumerate(
        (u"Concrete C30/37", u"Gypsum Board", u"Mineral Wool"))]
    for k, (name, w, fire) in enumerate(((u"Concrete 200 mm", 0.2, u"REI 120"),
                                         (u"Partition 100 mm", 0.1, u"EI 30"),
                                         (u"Shaft 150 mm", 0.15, u"EI 90"))):
        t = typ(c, u"Basic Wall", name, P(u"Fire Rating", S, fire))
        for i in range((64, 118, 22)[k]):
            L = 2.4 + (i * 7 % 23) * 0.3
            e = el(c, t, i, length(L), area(L * 3.0), volume(L * 3.0 * w),
                   mark(u"W{0}-{1:03d}".format(k + 1, i + 1)))
            ids = [mats[0].Id] if k == 0 else [mats[1].Id, mats[2].Id]
            e.GetMaterialIds = lambda pt, _i=ids: [] if pt else _i
            e.GetMaterialArea = lambda m, pt, _a=L * 3.0: _a / FT ** 2
            e.GetMaterialVolume = lambda m, _v=L * 3.0 * w / len(ids): \
                _v / FT ** 3
    c = cat(u"Cable Trays", -2008130)
    for w in (100, 200, 300, 400):
        t = typ(c, u"Ladder Cable Tray", u"Galvanised {0} mm".format(w))
        for i in range(46):
            el(c, t, i, length(1.5 + (i * 11 % 19) * 0.35),
               size(u"{0} mm x 60 mm".format(w)),
               P(u"Service Type", S, (u"Power", u"Data", u"Fire Alarm")[i % 3]))
    c = cat(u"Conduits", -2008132)
    t = typ(c, u"Conduit with Fittings", u"Rigid PVC")
    for i in range(240):
        el(c, t, i, length(0.8 + (i * 13 % 29) * 0.2),
           size(u"{0} mm".format((20, 25, 32)[i % 3])))
    c = cat(u"Lighting Fixtures", -2001120)
    for k, (fam, name, watt) in enumerate((
            (u"Recessed Panel", u"600x600 LED", 36),
            (u"Downlight", u"LED Round", 18),
            (u"Emergency Luminaire", u"3 h Self-contained", 8))):
        t = typ(c, fam, name, P(u"Wattage", D, watt / 0.09290304,
                                SP["ElectricalPower"], G("electrical")))
        for i in range((212, 146, 58)[k]):
            e = el(c, t, i, mark(u"L{0}-{1:03d}".format(k + 1, i + 1)),
                   P(u"Circuit Number", S, u"DB{0}/{1}".format(
                       i % 4 + 1, i % 12 + 1)))
            if k == 1 and i in (30, 31):        # drawn twice
                e.Location = _Loc(12.4, 8.2, 2.8)
            if k == 1 and i == 31:
                e.LookupParameter(u"Mark")._v = u"L2-031"
    c = cat(u"Electrical Equipment", -2001040)
    t = typ(c, u"Distribution Board", u"IP54 - 72 modules")
    for i in range(12):
        el(c, t, i, mark(u"DB-{0:02d}".format(i + 1)),
           P(u"Panel Name", S, u"DB-{0:02d}".format(i + 1)))
    c = cat(u"Ducts", -2008000)
    t = typ(c, u"Rectangular Duct", u"Mitered Elbows / Taps")
    for i in range(320):
        el(c, t, i, length(1.0 + (i * 17 % 31) * 0.15),
           size((u"400x200", u"600x300", u"800x400")[i % 3]),
           P(u"Flow", D, 0.18 + 0.02 * (i % 9), SP["AirFlow"],
             G("mechanical"), B.RBS_DUCT_FLOW_PARAM),
           P(u"System Name", S, u"Supply Air {0}".format(i % 3 + 1),
             bip=B.RBS_SYSTEM_NAME_PARAM))
    c = cat(u"Pipes", -2008044)
    t = typ(c, u"Pipe Types", u"Steel - Welded")
    for i in range(410):
        el(c, t, i, length(0.6 + (i * 19 % 37) * 0.16),
           size(u"DN{0}".format((25, 50, 80, 100)[i % 4])),
           P(u"System Name", S, u"Sprinkler {0}".format(i % 2 + 1),
             bip=B.RBS_SYSTEM_NAME_PARAM))
    c = cat(u"Sprinklers", -2008099)
    t = typ(c, u"Pendent Sprinkler", u"K80 - 68 C")
    for i in range(286):
        e = el(c, t, i, size(u"DN15"))
        if i % 41 == 7:
            e.LevelId = R.ElementId(-1)
    c = cat(u"Doors", -2000023, True)
    t = typ(c, u"Single Flush", u"900 x 2100", P(u"Fire Rating", S, u"EI2 30"))
    for i in range(74):
        e = el(c, t, i, mark(u"D-{0:03d}".format(i + 1)))
        e.GetMaterialIds = lambda pt: []
    doc.ActiveView = R._View(u"Level 01 - Power", 999001, [])
    return doc, []
