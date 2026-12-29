# -*- coding: utf-8 -*-
"""
Completeness fixtures (1.5.0): a small model in which every category holds
one situation where an export can lose, mix or misread data.  The expected
cells are written by hand in validate_gaps.py, from the values below.
"""
from __future__ import print_function
import fake_revit as R

S, I, D, E = R.S, R.I, R.D, R.E
B, SP, FT = R.B, R.SPECS, R.FT
P = R.Parameter
GUID_FIN = "aaaaaaaa-0000-0000-0000-000000000001"
GUID_LATE = "aaaaaaaa-0000-0000-0000-000000000002"


class _Loc(object):
    def __init__(self, a, b=None):
        if b is None:
            self.Point = a
        else:
            self.Curve = _Line(a, b)


class _Line(object):
    def __init__(self, a, b):
        self._p = (a, b)

    def GetEndPoint(self, i):
        return self._p[i]


def _m(x, y, z):
    return R.XYZ(x / FT, y / FT, z / FT)


def build(version=2025, out_json=None):
    doc = R.Document(u"Gap Model", u"C:\\Projects\\Gap Model.rvt",
                     project_params=[u"Zone"])
    n = [100]

    def cat(name, cid, parent=None):
        c = R.Category(name, cid)
        c.Parent = parent
        c.HasMaterialQuantities = False
        return c

    def typ(c, fam, name, *params):
        n[0] += 1
        t = doc.add(R.ElementType(doc, n[0], c, name))
        t.add(P(u"Family Name", S, fam, bip=B.SYMBOL_FAMILY_NAME_PARAM))
        t.add(P(u"Type Name", S, name, bip=B.SYMBOL_NAME_PARAM))
        for p in params:
            t.add(p)
        return t

    def el(c, t, eid, *params):
        e = doc.add(R.Element(doc, eid, c, u"e%d" % eid,
                              t.Id.Value if t is not None else -1))
        for p in params:
            e.add(p)
        return e

    # 1  same parameter COUNT, another set: 'Only Here' on the 2nd element
    c = cat(u"Generic Models", -2000151)
    t = typ(c, u"Box", u"B1")
    el(c, t, 1001, P(u"Alpha", S, u"a1"), P(u"Beta", S, u"b1"))
    el(c, t, 1002, P(u"Alpha", S, u"a2"), P(u"Only Here", S, u"found"))
    el(c, t, 1003, P(u"Alpha", S, u"a3"), P(u"Beta", S, u"b3"))
    # 2  one shared parameter on instance AND type, empty on an instance
    c = cat(u"Furniture", -2000080)
    t = typ(c, u"Desk", u"D1", P(u"Finish", S, u"Oak", guid=GUID_FIN))
    el(c, t, 1101, P(u"Finish", S, None, guid=GUID_FIN))
    el(c, t, 1102, P(u"Finish", S, u"Walnut", guid=GUID_FIN))
    # 3  one name, two kinds: a Length and a Number in two families
    c = cat(u"Specialty Equipment", -2001350 - 5000)
    t1 = typ(c, u"Pump", u"P1")
    t2 = typ(c, u"Valve", u"V1")
    el(c, t1, 1201, P(u"Nominal", D, 0.5 / FT, SP["Length"], pid="a"))
    el(c, t2, 1202, P(u"Nominal", D, 7.25, SP["Number"], pid="b"))
    # 4  a line style named like a category
    real = cat(u"Pipes", -2008044)
    lines = cat(u"Lines", -2000051)
    style = cat(u"Pipes", 77100, lines)
    t = typ(real, u"Pipe Types", u"Steel")
    el(style, None, 1301)
    el(real, t, 1302, P(u"Length", D, 4.0 / FT, SP["Length"],
                        bip=B.CURVE_ELEM_LENGTH))
    # 5  an integer Revit shows with a thousands separator, an enumeration
    #    '<By Category>' and '<None>' references
    c = cat(u"Casework", -2001000)
    t = typ(c, u"Cabinet", u"C1")
    el(c, t, 1401, P(u"Quantity", I, 1234, SP["Int"], value_string=u"1,234"),
       P(u"Mounting", I, 2, SP["Int"], value_string=u"Wall"),
       P(u"Body Material", E, R.ElementId(-1), value_string=u"<By Category>"),
       P(u"Top Material", E, R.ElementId(-1), value_string=u"<None>"),
       # lost its host: Revit has no level for it (1.5.2)
       P(u"Host", S, u"<not associated>", bip=B.INSTANCE_FREE_HOST_PARAM)
       ).Location = _Loc(_m(50, 50, 6))
    # 6  two parameters named alike on one element, listed in another order
    c = cat(u"Planting", -2001360)
    t = typ(c, u"Tree", u"T1")

    def pair(a, b, swap):
        x = [P(u"Note", S, a, pid="x"), P(u"Note", S, b, pid="y")]
        return x[::-1] if swap else x
    el(c, t, 1501, *pair(u"x1", u"y1", False))
    el(c, t, 1502, *pair(u"x2", u"y2", True))
    # 7  a parameter only one late element of a type has (300 elements)
    c = cat(u"Electrical Fixtures", -2001060)
    t = typ(c, u"Socket", u"S1")
    for i in range(300):
        p = P(u"Circuit", S, u"c%d" % i)
        if i == 217:
            p = P(u"Late Shared", S, u"late", guid=GUID_LATE)
        el(c, t, 1600 + i, p)
    # 8  fabrication part: its length has a built-in parameter of its own
    c = cat(u"MEP Fabrication Ductwork", -2008193)
    t = typ(c, u"Straight", u"F1")
    el(c, t, 2001, P(u"Length", D, 1.25 / FT, SP["Length"],
                     bip=B.FABRICATION_PART_LENGTH))
    # 9  the type is exported to IFC as another class
    c = cat(u"Doors", -2000023)
    t = typ(c, u"Flush", u"D9", P(u"Export Type to IFC As", S, u"IfcWindow",
                                  bip=B.IFC_EXPORT_ELEMENT_TYPE_AS))
    d = el(c, t, 2101, P(u"Mark", S, u"D-1", bip=B.ALL_MODEL_MARK))
    # 10 element data, repeated mark, two at one place, demolished, material
    c = cat(u"Columns", -2000100)
    c.HasMaterialQuantities = True
    lvl = doc.add(R.Element(doc, 90, cat(u"Levels", -2000240), u"Level 2"))
    ph = doc.add(R.Element(doc, 91, None, u"New Construction"))
    doc.Phases = [doc.add(R.Element(doc, 92, None, u"Existing")), ph]
    grp = doc.add(R.Element(doc, 93, None, u"Group A"))
    mat = doc.add(R.Element(doc, 94, None, u"Concrete C30/37"))
    paint = doc.add(R.Element(doc, 95, None, u"White Paint"))
    room = R.Element(doc, 96, None, u"Office 1")
    room.add(P(u"Number", S, u"1.01", bip=B.ROOM_NUMBER))
    room.add(P(u"Name", S, u"Office", bip=B.ROOM_NAME))
    t = typ(c, u"Rect", u"300x300")
    for i, x in enumerate((1.5, 1.5, 6.0)):
        e = el(c, t, 2201 + i, P(u"Mark", S, u"C-1" if i < 2 else u"C-3",
                                 bip=B.ALL_MODEL_MARK))
        e.Location = _Loc(_m(x, 2.0, 3.25))
        e.LevelId = lvl.Id
        e.Host = d if i == 0 else None
        e.GroupId = grp.Id if i == 1 else R.ElementId(-1)
        e.AssemblyInstanceId = R.ElementId(-1)
        e.DemolishedPhaseId = ph.Id if i == 2 else R.ElementId(-1)
        e.get_Room = lambda p, _i=i: room if (p is ph and _i == 0) else None
        e.get_Space = lambda p: None
        e.GetMaterialIds = lambda pt: [paint.Id] if pt else [mat.Id]
        e.GetMaterialArea = lambda m, pt: (0.5 if pt else 3.6) / FT ** 2
        e.GetMaterialVolume = lambda m: 0.27 / FT ** 3
    # 11 walls stacked on one line (base offset) are no duplicates;
    #    one drawn twice (other direction) is
    c = cat(u"Walls", -2000011)
    t = typ(c, u"Basic Wall", u"W1")
    for i, (off, rev) in enumerate(((0.0, 0), (1.5, 0), (1.5, 1))):
        e = el(c, t, 2301 + i,
               P(u"Base Offset", D, off / FT, SP["Length"],
                 bip=B.WALL_BASE_OFFSET),
               P(u"Area", D, (6.0 if i else 0.0) / FT ** 2, SP["Area"],
                 bip=B.HOST_AREA_COMPUTED))
        a, b = _m(0, 0, 0), _m(4, 0, 0)
        e.Location = _Loc(b, a) if rev else _Loc(a, b)
        e.LevelId = lvl.Id
    # 13 a volume that is slow AND listed as a parameter: it is read for its
    #    column anyway, so the BOQ must have it too, without a second read
    c = cat(u"Mechanical Equipment", -2001140)
    t = typ(c, u"Chiller", u"M1")
    for i in range(30):
        el(c, t, 2501 + i, R.SlowParameter(
            u"Volume", D, 0.5 / FT ** 3, SP["Volume"],
            bip=B.HOST_VOLUME_COMPUTED))
    # 12 an element without a category: counted, not lost without a word
    doc.add(R.Element(doc, 2401, None, u"internal"))
    return doc, []
