# -*- coding: utf-8 -*-
"""
Stub Revit API for running AVA_CategoryParameterExport.py outside Revit, in
real IronPython 2.7 / 3.4 on Mono.

Only the API surface the script touches is modelled, with Revit semantics:
internal units (feet, square feet, cubic feet, kelvin, cubic feet per second),
ForgeTypeId specs and units with version suffixes, InternalDefinition with
BuiltInParameter (INVALID for non-built-in), shared parameters with GUIDs,
type / instance parameters, links (one document loaded twice, one link not
loaded), worksets, design options, phases.  Revit 2026+ emulation removes
ElementId.IntegerValue; 2024+ uses element ids above Int32.

build_model() also writes the model as plain data (model.json) so the
validator can compute the expected workbook independently of the script.
"""
from __future__ import print_function
import sys
import types
import json
import io

try:
    import System
    _Guid = System.Guid
except Exception:                       # CPython (not used for runs)
    import uuid

    class _Guid(object):
        def __init__(self, s):
            self._u = uuid.UUID(s)

        def ToString(self):
            return str(self._u)

        def __str__(self):
            return str(self._u)

        def __eq__(self, o):
            return isinstance(o, _Guid) and o._u == self._u

        def __hash__(self):
            return hash(self._u)


# ── ForgeTypeId / specs / units ─────────────────────────────────────────────
class ForgeTypeId(object):
    def __init__(self, tid=u""):
        self.TypeId = tid

    def __eq__(self, o):
        return isinstance(o, ForgeTypeId) and o.TypeId == self.TypeId

    def __ne__(self, o):
        return not self.__eq__(o)

    def __hash__(self):
        return hash(self.TypeId)

    def __str__(self):
        return self.TypeId


def _unit(name):
    return ForgeTypeId(u"autodesk.unit.unit:" + name[0].lower() + name[1:] + u"-1.0.1")


def _spec(name, sub=u""):
    pre = u"autodesk.spec.aec" + (u"." + sub if sub else u"")
    return ForgeTypeId(pre + u":" + name[0].lower() + name[1:] + u"-2.0.0")


# display value = a + b * internal   (internal: ft, ft², ft³, K, ft³/s, ...)
UNIT_AFFINE = {
    "Meters": (0.0, 0.3048), "Millimeters": (0.0, 304.8),
    "Centimeters": (0.0, 30.48), "Feet": (0.0, 1.0), "Inches": (0.0, 12.0),
    "SquareMeters": (0.0, 0.09290304), "SquareMillimeters": (0.0, 92903.04),
    "SquareCentimeters": (0.0, 929.0304), "SquareFeet": (0.0, 1.0),
    "CubicMeters": (0.0, 0.028316846592), "Liters": (0.0, 28.316846592),
    "CubicFeet": (0.0, 1.0),
    "Degrees": (0.0, 57.29577951308232), "Radians": (0.0, 1.0),
    "Celsius": (-273.15, 1.0), "Kelvin": (0.0, 1.0),
    "Fahrenheit": (-459.67, 1.8),
    "LitersPerSecond": (0.0, 28.316846592),
    "CubicFeetPerMinute": (0.0, 60.0),
    "Watts": (0.0, 0.09290304), "Kilowatts": (0.0, 0.00009290304),
    "VoltAmperes": (0.0, 0.09290304),
    "Amperes": (0.0, 1.0), "Volts": (0.0, 0.09290304),
    "Kilograms": (0.0, 0.45359237), "Pascals": (0.0, 3.280839895),
    "General": (0.0, 1.0), "Currency": (0.0, 1.0),
}
UNIT_SYMBOL = {"Meters": u"m", "Millimeters": u"mm", "Feet": u"ft",
               "SquareMeters": u"m\u00b2", "SquareFeet": u"SF",
               "CubicMeters": u"m\u00b3", "CubicFeet": u"CF",
               "Celsius": u"\u00b0C", "Fahrenheit": u"\u00b0F",
               "LitersPerSecond": u"L/s", "CubicFeetPerMinute": u"CFM",
               "Watts": u"W", "Kilowatts": u"kW", "Degrees": u"\u00b0"}


class _UnitTypeIdMeta(type):
    def __getattr__(cls, name):
        if name.startswith("_") or name not in UNIT_AFFINE:
            raise AttributeError(name)
        return _unit(name)


UnitTypeId = _UnitTypeIdMeta("UnitTypeId", (object,), {})


def _unit_name(uid):
    s = uid.TypeId.split(":")[-1].split("-")[0].lower()
    for k in UNIT_AFFINE:
        if k.lower() == s:
            return k
    return None


SPECS = {
    "Length": _spec("Length"), "Area": _spec("Area"), "Volume": _spec("Volume"),
    "Distance": _spec("Distance"), "Angle": _spec("Angle"),
    "DuctSize": _spec("DuctSize", "hvac"), "AirFlow": _spec("AirFlow", "hvac"),
    "HvacTemperature": _spec("HvacTemperature", "hvac"),
    "ElectricalPower": _spec("ElectricalPower", "electrical"),
    "Current": _spec("Current", "electrical"),
    "CableTraySize": _spec("CableTraySize", "electrical"),
    "Number": ForgeTypeId(u"autodesk.spec.aec:number-2.0.0"),
    "Currency": ForgeTypeId(u"autodesk.spec.aec:currency-2.0.0"),
    "Int": ForgeTypeId(u"autodesk.spec:spec.int64-2.0.0"),
    "String": ForgeTypeId(u"autodesk.spec:spec.string-2.0.0"),
}
SPEC_UNITS = {   # valid units per spec (IsValidUnit)
    "Length": ["Meters", "Millimeters", "Centimeters", "Feet", "Inches"],
    "Distance": ["Meters", "Millimeters", "Feet"],
    "Area": ["SquareMeters", "SquareMillimeters", "SquareCentimeters", "SquareFeet"],
    "Volume": ["CubicMeters", "Liters", "CubicFeet"],
    "Angle": ["Degrees", "Radians"],
    "DuctSize": ["Millimeters", "Inches", "Feet"],
    "CableTraySize": ["Millimeters", "Inches", "Feet"],
    "AirFlow": ["LitersPerSecond", "CubicFeetPerMinute"],
    "HvacTemperature": ["Celsius", "Kelvin", "Fahrenheit"],
    "ElectricalPower": ["Watts", "Kilowatts"],
    "Current": ["Amperes"],
    "Number": ["General"], "Currency": ["Currency"],
}
# project display unit per spec (an imperial-looking project on purpose, so
# 'Project units' and 'Metric' give different results)
PROJECT_UNIT = {"Length": "Feet", "Distance": "Feet", "Area": "SquareFeet",
                "Volume": "CubicFeet", "Angle": "Degrees", "DuctSize": "Inches",
                "CableTraySize": "Inches", "AirFlow": "CubicFeetPerMinute",
                "Number": "General", "Currency": "Currency",
                "HvacTemperature": "Fahrenheit", "ElectricalPower": "Kilowatts",
                "Current": "Amperes"}


def _spec_name(spec):
    for k, v in SPECS.items():
        if v == spec:
            return k
    return None


class _BoolSpecs(object):
    YesNo = ForgeTypeId(u"autodesk.spec:spec.bool-1.0.0")


class _SpecTypeIdMeta(type):
    def __getattr__(cls, name):
        if name == "Boolean":
            return _BoolSpecs
        if name in SPECS:
            return SPECS[name]
        raise AttributeError(name)


SpecTypeId = _SpecTypeIdMeta("SpecTypeId", (object,), {})


class UnitUtils(object):
    @staticmethod
    def IsMeasurableSpec(spec):
        if spec is None:
            raise Exception("spec is null")
        return _spec_name(spec) in SPEC_UNITS

    @staticmethod
    def IsValidUnit(spec, uid):
        return _unit_name(uid) in SPEC_UNITS.get(_spec_name(spec), [])

    @staticmethod
    def ConvertFromInternalUnits(value, uid):
        a, b = UNIT_AFFINE[_unit_name(uid)]
        return a + b * value

    @staticmethod
    def ConvertToInternalUnits(value, uid):
        a, b = UNIT_AFFINE[_unit_name(uid)]
        return (value - a) / b


class LabelUtils(object):
    @staticmethod
    def GetLabelForSymbol(sid):
        return sid.TypeId.split("|")[-1]

    @staticmethod
    def GetLabelForUnit(uid):
        return _unit_name(uid) or u"?"

    @staticmethod
    def GetLabelForSpec(spec):
        return _spec_name(spec) or u"Spec"

    @staticmethod
    def GetLabelForGroup(gid):
        return {u"autodesk.parameter.group:geometry-1.0.0": u"Dimensions",
                u"autodesk.parameter.group:identityData-1.0.0": u"Identity Data",
                u"autodesk.parameter.group:constraints-1.0.0": u"Constraints",
                u"autodesk.parameter.group:electrical-1.0.0": u"Electrical",
                u"autodesk.parameter.group:mechanical-1.0.0": u"Mechanical",
                u"autodesk.parameter.group:phasing-1.0.0": u"Phasing",
                }.get(gid.TypeId, u"Other")


class FormatOptions(object):
    def __init__(self, unit_name):
        self._u = unit_name

    def GetUnitTypeId(self):
        return _unit(self._u)

    def GetSymbolTypeId(self):
        sym = UNIT_SYMBOL.get(self._u)
        if not sym:
            return ForgeTypeId(u"")
        return ForgeTypeId(u"autodesk.unit.symbol:x-1.0.0|" + sym)


class Units(object):
    def GetFormatOptions(self, spec):
        n = _spec_name(spec)
        return FormatOptions(PROJECT_UNIT.get(n, "Feet"))


# ── enums ─────────────────────────────────────────────────────────────────
class _Enum(object):
    def __init__(self, name, value=0):
        self.name = name
        self.value = value

    def __int__(self):
        return self.value

    def __index__(self):
        return self.value

    def __str__(self):
        return self.name

    def __repr__(self):
        return "<{0}>".format(self.name)

    def __eq__(self, o):
        return isinstance(o, _Enum) and o.name == self.name

    def __ne__(self, o):
        return not self.__eq__(o)

    def __hash__(self):
        return hash(self.name)


class StorageType(object):
    String = _Enum("String", 3)
    Integer = _Enum("Integer", 1)
    Double = _Enum("Double", 2)
    ElementId = _Enum("ElementId", 4)


setattr(StorageType, "None", _Enum("None", 0))


class CategoryType(object):
    Model = _Enum("Model", 1)
    Annotation = _Enum("Annotation", 2)
    AnalyticalModel = _Enum("AnalyticalModel", 4)
    Internal = _Enum("Internal", 3)


_BIP_NAMES = [
    "CURVE_ELEM_LENGTH", "HOST_AREA_COMPUTED", "HOST_VOLUME_COMPUTED",
    "RBS_CALCULATED_SIZE", "ALL_MODEL_MARK", "ALL_MODEL_INSTANCE_COMMENTS",
    "ALL_MODEL_TYPE_COMMENTS", "WALL_USER_HEIGHT_PARAM", "PHASE_CREATED",
    "SYMBOL_NAME_PARAM", "SYMBOL_FAMILY_NAME_PARAM", "ALL_MODEL_TYPE_NAME",
    "ALL_MODEL_FAMILY_NAME", "IFC_EXPORT_ELEMENT_AS", "OPTION_SET_ID",
    "ROOM_AREA", "ROOM_VOLUME", "ROOM_NAME", "ROOM_NUMBER",
    "RBS_DUCT_FLOW_PARAM", "RBS_SYSTEM_NAME_PARAM", "WALL_ATTR_WIDTH_PARAM",
    "INSTANCE_ELEVATION_PARAM", "LEVEL_PARAM", "ELEM_CATEGORY_PARAM",
    "ELEM_FAMILY_PARAM", "ELEM_TYPE_PARAM", "ALL_MODEL_COST",
    "IFC_EXPORT_ELEMENT_TYPE_AS", "FABRICATION_PART_LENGTH",
    "WALL_BASE_OFFSET", "INSTANCE_FREE_HOST_PARAM",
]


class BuiltInParameter(object):
    INVALID = _Enum("INVALID", -1)


for _i, _n in enumerate(_BIP_NAMES):
    setattr(BuiltInParameter, _n, _Enum(_n, -1001000 - _i))


class BuiltInCategory(object):
    pass


_BIC = {"OST_Walls": -2000011, "OST_DuctCurves": -2008000,
        "OST_LightingFixtures": -2001120, "OST_Rooms": -2000160,
        "OST_CableTray": -2008130, "OST_CableTrayFitting": -2008126,
        "OST_DuctCurvesCenterLine": -2008013, "OST_Levels": -2000240,
        "OST_GenericAnnotation": -2000150, "OST_PipingSystem": -2008043,
        "OST_PipeInsulations": -2008122, "OST_LegendComponents": -2000575,
        "OST_SunPath": -2001350, "OST_SharedBasePoint": -2001272,
        "OST_Areas": -2003200, "OST_SketchLines": -2000045,
        "OST_ShaftOpening": -2000996, "OST_DetailComponents": -2002000,
        "OST_RailingRailPathExtensionLines": -2000178, "OST_Mass": -2003400,
        "OST_SectionBox": -2000301}
for _n, _v in _BIC.items():
    setattr(BuiltInCategory, _n, _Enum(_n, _v))


# ── ids, definitions, parameters ────────────────────────────────────────────
class ElementId(object):
    def __init__(self, v):
        self.Value = int(v)

    @property
    def IntegerValue(self):
        return int(self.Value)

    def __eq__(self, o):
        return isinstance(o, ElementId) and o.Value == self.Value

    def __ne__(self, o):
        return not self.__eq__(o)

    def __hash__(self):
        return hash(self.Value)


ElementId.InvalidElementId = ElementId(-1)


class WorksetId(object):
    def __init__(self, v):
        self.IntegerValue = v


GROUP = lambda name: ForgeTypeId(u"autodesk.parameter.group:" + name + u"-1.0.0")  # noqa: E731


class Definition(object):
    def __init__(self, name, spec, group):
        self.Name = name
        self._spec = spec
        self._group = group

    def GetDataType(self):
        return self._spec

    def GetGroupTypeId(self):
        return self._group


class InternalDefinition(Definition):
    def __init__(self, name, spec, group, bip=None):
        Definition.__init__(self, name, spec, group)
        self.BuiltInParameter = bip if bip is not None else BuiltInParameter.INVALID


API_CALLS = {}                    # member -> times the script asked for it


def _count(name):
    API_CALLS[name] = API_CALLS.get(name, 0) + 1


_PARAM_IDS = {}


class Parameter(object):
    """value: text / int / float (internal units) / ElementId / None."""

    @property
    def Definition(self):
        _count("Parameter.Definition")
        return self._def

    @Definition.setter
    def Definition(self, d):
        self._def = d

    @property
    def Id(self):
        """Built-in: the BuiltInParameter number; else the id of the
        parameter element of the document: one per GUID, one per project
        parameter name, one per family parameter (*pid* tells two apart)."""
        _count("Parameter.Id")
        if self.bip is not None:
            return ElementId(self.bip.value)
        if self._eid is None:
            d = self._def
            doc = self.Element.Document
            if self.GUID is not None:
                k = (id(doc), "S", str(self.GUID).lower())
            elif self._pid is None and d.Name in doc.ParameterBindings._names:
                k = (id(doc), "P", d.Name)
            else:
                k = (id(doc), "F", d.Name, str(d.GetDataType()), self._pid)
            self._eid = ElementId(_PARAM_IDS.setdefault(
                k, 500000 + len(_PARAM_IDS)))
        return self._eid

    def __init__(self, name, storage, value, spec=None, group=None, bip=None,
                 guid=None, read_only=False, value_string=None, pid=None):
        self._pid = pid
        self._eid = None
        self.Definition = InternalDefinition(
            name, spec if spec is not None else SPECS["String"],
            group or GROUP("identityData"), bip)
        self.StorageType = storage
        self._v = value
        self.IsReadOnly = read_only
        self.IsShared = guid is not None
        self.GUID = _Guid(guid) if guid else None
        self._vs = value_string
        self.bip = bip
        self.Element = None

    @property
    def HasValue(self):
        return self._v is not None

    def AsString(self):
        if self.StorageType != StorageType.String:
            return None
        return self._v

    def AsDouble(self):
        return float(self._v or 0.0)

    def AsInteger(self):
        return int(self._v or 0)

    def AsElementId(self):
        return self._v if isinstance(self._v, ElementId) else ElementId(-1)

    def AsValueString(self):
        _count("Parameter.AsValueString")
        if self._vs is not None:
            return self._vs
        if self._v is None:
            return None
        if self.StorageType == StorageType.ElementId:
            d = self.Element.Document if self.Element is not None else None
            e = d.GetElement(self._v) if d is not None else None
            return e.Name if e is not None else u""
        return u"{0}".format(self._v)


class SlowParameter(Parameter):
    CALLS = [0]

    def AsDouble(self):
        import time as _t
        SlowParameter.CALLS[0] += 1
        _t.sleep(0.025)
        return Parameter.AsDouble(self)


class Category(object):
    def __init__(self, name, cid, ctype=None):
        self.Name = name
        self.Id = ElementId(cid)
        self.CategoryType = ctype or CategoryType.Model
        self.Parent = None


# ── elements ────────────────────────────────────────────────────────────────
class Element(object):
    def __init__(self, document, eid, category, name=u"", type_id=-1):
        self.Document = document
        self.Id = ElementId(eid)
        self.Category = category
        self._name = name
        self._params = []
        self._bip = {}
        self._guid = {}
        self._type_id = type_id
        self.WorksetId = WorksetId(0)
        self.DesignOption = None
        self.CreatedPhaseId = ElementId(-1)
        self.ViewSpecific = False
        self._deps = []               # ids of dependent elements
        self._no_geometry = False     # 2D only / drawn by another element
        self._open_shell = False      # geometry is an open shell (volume 0)
        self._x = None                # position (default: from the id)
        self.UniqueId = u"uid-{0}".format(eid)

    @property
    def Name(self):
        return self._name

    def add(self, p):
        p.Element = self
        self._params.append(p)
        if p.bip is not None:
            self._bip[p.bip.name] = p
        if p.GUID is not None:
            self._guid[str(p.GUID).lower()] = p
        return p

    @property
    def Parameters(self):
        _count("Element.Parameters")
        return list(self._params)

    def GetOrderedParameters(self):
        return sorted(self._params, key=lambda p: p._def.Name)

    def get_Parameter(self, key):
        _count("Element.get_Parameter")
        if isinstance(key, _Enum):
            return self._bip.get(key.name)
        return self._guid.get(str(key).lower())

    def LookupParameter(self, name):
        _count("Element.LookupParameter")
        for p in self._params:
            if p.Definition.Name == name:
                return p
        return None

    def GetTypeId(self):
        return ElementId(self._type_id)

    def add_hidden(self, p):
        """A parameter get_Parameter finds but Parameters does not list."""
        p.Element = self
        if p.bip is not None:
            self._bip[p.bip.name] = p
        return p

    def CanBeHidden(self, view):
        return True

    def GetDependentElements(self, flt):
        return list(self._deps)

    def get_Geometry(self, opts):
        """One solid per element (none for 2D-only elements)."""
        bb = self.get_BoundingBox(None)
        if bb is None or self._no_geometry:
            return []
        sol = Solid(bb.Min, bb.Max, [self.Id.Value])
        if self._open_shell:
            sol.Volume = 0.0
        return [sol]

    def get_BoundingBox(self, view):
        """Model elements: a box derived from the id; systems, annotation,
        levels: None (as Revit gives for elements without 3D geometry)."""
        cat = self.Category
        if cat is None or cat.Name in NO_BBOX_CATEGORIES:
            return None
        v = self.Id.Value % 1000 if self._x is None else self._x
        bb = BoundingBoxXYZ()
        bb.Min = XYZ(v * 1.0, 0.0, 0.0)
        bb.Max = XYZ(v * 1.0 + 3.0, 2.0, 1.0)
        return bb


NO_BBOX_CATEGORIES = set([u"Piping Systems", u"Generic Annotations",
                          u"Levels", u"Sun Path"])


class ElementType(Element):
    def get_BoundingBox(self, view):
        return None                   # types have no place in the model


class FamilyInstance(Element):
    pass


class RevitLinkInstance(Element):
    def __init__(self, document, eid, name, link_doc):
        Element.__init__(self, document, eid, None, name)
        self._ld = link_doc

    def GetLinkDocument(self):
        return self._ld

    def GetTotalTransform(self):
        return Transform(100.0, 0.0, 0.0)


class DesignOption(Element):
    pass


class _View(object):
    def __init__(self, name, vid, ids, link_ids=()):
        self.Name = name
        self.Id = ElementId(vid)
        self.ids = set(ids)
        self.link_ids = set(link_ids)


class _Workset(object):
    def __init__(self, name):
        self.Name = name


class _WorksetTable(object):
    def __init__(self, names):
        self._n = names

    def GetWorkset(self, wid):
        return _Workset(self._n.get(wid.IntegerValue, u"?"))


class _Bindings(object):
    def __init__(self, names, doc=None):
        self._names = names
        self._doc = doc

    def ForwardIterator(self):
        names = list(self._names)
        doc = self._doc

        class _Key(object):
            def __init__(self, n):
                self.Name = n
                self.Id = ElementId(_PARAM_IDS.setdefault(
                    (id(doc), "P", n), 500000 + len(_PARAM_IDS)))

        class _It(object):
            def __init__(self):
                self.i = -1

            def MoveNext(self):
                self.i += 1
                return self.i < len(names)

            @property
            def Key(self):
                return _Key(names[self.i])
        return _It()


class Document(object):
    def __init__(self, title, path, workshared=False, project_params=()):
        self.Title = title
        self.PathName = path
        self.IsFamilyDocument = False
        self.IsWorkshared = workshared
        self._els = {}
        self._order = []
        self.ActiveView = None
        self._ws = {}
        self.ParameterBindings = _Bindings(project_params, self)
        # transactions (Type Catalogue pictures)
        self._extra = []              # views and view types (not elements)
        self._shapes = []             # DirectShapes made in a transaction
        self._tx = None
        self._group = None
        self.IsReadOnly = False
        self.IsModified = False
        self.committed_outside_group = 0

    @property
    def IsModifiable(self):
        return self._tx is not None

    def Delete(self, eid):
        self._need_tx()
        for ds in list(self._shapes):
            if ds.Id == eid:
                self._shapes.remove(ds)
                return [eid]
        raise InvalidOperationException("only DirectShapes are deleted here")

    def _need_tx(self):
        if self._tx is None:
            raise InvalidOperationException(
                "Attempt to modify the model outside of a transaction.")

    def ExportImage(self, opts):
        if self._tx is not None:
            raise InvalidOperationException(
                "Export is not allowed while a transaction is open.")
        view = None
        for e in self._extra:
            if isinstance(e, View3D) and e.Id in opts._views:
                view = e
        if view is None:
            raise InvalidOperationException("no view to export")
        EXPORTS.append({"visible": sorted(_visible(view)),
                        "thin": ThinLinesOptions.AreThinLinesEnabled,
                        "style": str(view.DisplayStyle),
                        "detail": str(view.DetailLevel),
                        "discipline": str(view.Discipline),
                        "parts": str(view.PartsVisibility)})
        _write_png(opts.FilePath + u" - 3D View - " + view.Name + u".png",
                   opts.PixelSize, view)

    def add(self, el):
        self._els[el.Id.Value] = el
        self._order.append(el)
        return el

    def GetElement(self, eid):
        v = eid.Value if isinstance(eid, ElementId) else int(eid)
        return self._els.get(v)

    def GetUnits(self):
        return Units()

    def GetWorksetTable(self):
        return _WorksetTable(self._ws)

    def all(self):
        return list(self._order)


COLLECTOR_CALLS = []
_STATE = {"version": 2025}


class FilteredElementCollector(object):
    def __init__(self, document, view_id=None, link_id=None):
        self._doc = document
        COLLECTOR_CALLS.append((document.Title, view_id is not None,
                                link_id is not None))
        if link_id is not None:
            # Revit 2024+: elements of the link visible in the host view
            if _STATE["version"] < 2024:
                raise TypeError("no such constructor before Revit 2024")
            li = document.GetElement(link_id)
            ld = li.GetLinkDocument()
            v = document.ActiveView
            self._items = [e for e in ld.all() if e.Id.Value in v.link_ids]
            return
        items = document.all()
        if view_id is not None:
            v = document.ActiveView
            items = [e for e in items if e.Id.Value in v.ids]
        self._items = items

    def WherePasses(self, flt):
        self._items = [e for e in self._items + list(self._doc._shapes)
                       if flt.passes(e)]
        return self

    def WhereElementIsNotElementType(self):
        self._items = [e for e in self._items if not isinstance(e, ElementType)]
        return self

    def OfClass(self, cls):
        if cls in (ViewFamilyType, View3D):
            self._items = [e for e in self._doc._extra if isinstance(e, cls)]
            return self
        self._items = [e for e in self._items if isinstance(e, cls)]
        return self

    def __iter__(self):
        return iter(list(self._items))


# ── geometry, views, transactions, image export (Type Catalogue) ─────────────
class InvalidOperationException(Exception):
    pass


class _Faces(object):
    def __init__(self, n, solid=None):
        self.Size = n
        self._solid = solid

    def __iter__(self):
        return iter([Face(self._solid) for _ in range(self.Size)])


class GeometryObject(object):
    pass


class Solid(GeometryObject):
    """Box-shaped solid; remembers the element(s) it came from."""

    def __init__(self, mn, mx, src_ids):
        self.Min, self.Max, self.src_ids = mn, mx, list(src_ids)
        self.Faces = _Faces(6, self)
        self.Volume = max(0.0, (mx.X - mn.X) * (mx.Y - mn.Y) * (mx.Z - mn.Z))


class Mesh(GeometryObject):
    def __init__(self, mn=None, mx=None, src_ids=()):
        self.Min, self.Max, self.src_ids = mn, mx, list(src_ids)
        self.NumTriangles = 2


class Face(object):
    def __init__(self, solid):
        self._s = solid

    def Triangulate(self):
        return Mesh(self._s.Min, self._s.Max, self._s.src_ids)


class GeometryInstance(GeometryObject):
    pass


class GeometryElement(GeometryObject):
    pass


class SolidUtils(object):
    @staticmethod
    def CreateTransformed(solid, tf):
        out = Solid(tf.OfPoint(solid.Min), tf.OfPoint(solid.Max),
                    solid.src_ids)
        if solid.Volume <= 0:
            out.Volume = 0.0              # still an open shell
        return out


class Options(object):
    def __init__(self):
        self.DetailLevel = None


class Outline(object):
    def __init__(self, mn, mx):
        self.Min, self.Max = mn, mx


def _meets(bmin, bmax, omin, omax):
    return not (bmax.X < omin.X or bmin.X > omax.X or bmax.Y < omin.Y or
                bmin.Y > omax.Y or bmax.Z < omin.Z or bmin.Z > omax.Z)


class BoundingBoxIntersectsFilter(object):
    def __init__(self, outline):
        self.outline = outline

    def passes(self, e):
        b = e.get_BoundingBox(None)
        return b is not None and _meets(b.Min, b.Max, self.outline.Min,
                                        self.outline.Max)


class DirectShape(Element):
    """Host element made of copied geometry (a linked element's)."""

    def __init__(self, document, eid, cat_id):
        Element.__init__(self, document, eid, None, u"")
        self.cat_id = cat_id
        self.shapes = []

    @staticmethod
    def IsValidCategoryId(cat_id, document):
        return cat_id.Value < 0

    @staticmethod
    def CreateElement(document, cat_id):
        document._need_tx()
        ds = DirectShape(document, 880000 + len(SHAPES_MADE), cat_id)
        SHAPES_MADE.append(ds)
        document._shapes.append(ds)
        document._tx._made.append(ds)
        return ds

    @staticmethod
    def _check(geo):
        for g in geo:
            if isinstance(g, Solid) and g.Volume <= 0:
                raise InvalidOperationException("invalid shape (open solid)")

    def SetShape(self, geo):
        self.Document._need_tx()
        geo = list(geo)
        self._check(geo)
        self.shapes = geo

    def AppendShape(self, geo):
        self.Document._need_tx()
        geo = list(geo)
        self._check(geo)
        self.shapes.extend(geo)

    def get_BoundingBox(self, view):
        if not self.shapes:
            return None
        bb = BoundingBoxXYZ()
        bb.Min = XYZ(min(g.Min.X for g in self.shapes),
                     min(g.Min.Y for g in self.shapes),
                     min(g.Min.Z for g in self.shapes))
        bb.Max = XYZ(max(g.Max.X for g in self.shapes),
                     max(g.Max.Y for g in self.shapes),
                     max(g.Max.Z for g in self.shapes))
        return bb


class PartsVisibility(object):
    ShowOriginalOnly = _Enum("ShowOriginalOnly", 1)
    ShowPartsAndOriginal = _Enum("ShowPartsAndOriginal", 2)


class ViewDiscipline(object):
    Architectural = _Enum("Architectural", 1)
    Coordination = _Enum("Coordination", 4095)


class ThinLinesOptions(object):
    """Autodesk.Revit.UI.ThinLinesOptions: a session setting, not the model."""
    AreThinLinesEnabled = False


SHAPES_MADE = []
DEP_PAIR = []
TRAY_IDS = []


class XYZ(object):
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)


class Transform(object):
    def __init__(self, dx=0.0, dy=0.0, dz=0.0):
        self._d = (dx, dy, dz)

    def OfPoint(self, p):
        return XYZ(p.X + self._d[0], p.Y + self._d[1], p.Z + self._d[2])

    @property
    def Inverse(self):
        return Transform(-self._d[0], -self._d[1], -self._d[2])


class ViewDisplayBackground(object):
    def __init__(self, sky):
        self.sky = sky

    @staticmethod
    def CreateGradient(sky, horizon, ground):
        return ViewDisplayBackground(sky)


class BoundingBoxXYZ(object):
    def __init__(self):
        self.Min = XYZ()
        self.Max = XYZ()
        self.Transform = Transform()


class Color(object):
    def __init__(self, r, g, b):
        self.Red, self.Green, self.Blue = r, g, b


class OverrideGraphicSettings(object):
    def __init__(self):
        self.line_color = None
        self.line_weight = -1

    def SetProjectionLineColor(self, c):
        self.line_color = c
        return self

    def SetProjectionLineWeight(self, w):
        self.line_weight = w
        return self


class ViewFamily(object):
    ThreeDimensional = _Enum("ThreeDimensional", 1)
    FloorPlan = _Enum("FloorPlan", 2)


class DisplayStyle(object):
    Shading = _Enum("Shading", 3)
    ShadingWithEdges = _Enum("ShadingWithEdges", 4)


class ViewDetailLevel(object):
    Fine = _Enum("Fine", 3)


class TransactionStatus(object):
    Uninitialized = _Enum("Uninitialized", 0)
    Started = _Enum("Started", 1)
    RolledBack = _Enum("RolledBack", 2)
    Committed = _Enum("Committed", 3)


class ExportRange(object):
    SetOfViews = _Enum("SetOfViews", 2)


class ImageFileType(object):
    PNG = _Enum("PNG", 4)


class ImageResolution(object):
    DPI_150 = _Enum("DPI_150", 1)


class ZoomFitType(object):
    FitToPage = _Enum("FitToPage", 0)


class FitDirectionType(object):
    Horizontal = _Enum("Horizontal", 0)


class ViewFamilyType(ElementType):
    def __init__(self, document, eid, family):
        ElementType.__init__(self, document, eid, None, u"3D View")
        self.ViewFamily = family


class View3D(Element):
    """A 3D view: every change needs an open transaction."""
    _counter = [0]

    def __init__(self, document, eid):
        Element.__init__(self, document, eid, None, u"")
        View3D._counter[0] += 1
        self._name = u"3D View {0}".format(View3D._counter[0])
        self._props = {"ViewTemplateId": ElementId(-1), "DisplayStyle":
                       DisplayStyle.ShadingWithEdges, "DetailLevel": None,
                       "Discipline": ViewDiscipline.Architectural,
                       "PartsVisibility": PartsVisibility.ShowOriginalOnly}
        self.hidden_ids = set()
        self.hidden = set()
        self.section_box = None
        self.overrides = {}
        self.crop = None              # (x0, y0, x1, y1) in view coordinates
        self.crop_active = False
        self.crop_visible = True
        self.background = None        # None: the canvas theme (dark here)

    @staticmethod
    def CreateIsometric(document, vft_id):
        document._need_tx()
        vft = [e for e in document._extra if isinstance(e, ViewFamilyType)
               and e.Id == vft_id]
        if not vft or vft[0].ViewFamily != ViewFamily.ThreeDimensional:
            raise InvalidOperationException("not a 3D view type")
        v = View3D(document, 777000 + View3D._counter[0])
        document._extra.append(v)
        document._tx._made.append(v)
        return v

    def _set(self, k, val):
        self.Document._need_tx()
        self._props[k] = val

    ViewTemplateId = property(lambda s: s._props["ViewTemplateId"],
                              lambda s, v: s._set("ViewTemplateId", v))
    DisplayStyle = property(lambda s: s._props["DisplayStyle"],
                            lambda s, v: s._set("DisplayStyle", v))
    DetailLevel = property(lambda s: s._props["DetailLevel"],
                           lambda s, v: s._set("DetailLevel", v))
    Discipline = property(lambda s: s._props["Discipline"],
                          lambda s, v: s._set("Discipline", v))
    PartsVisibility = property(lambda s: s._props["PartsVisibility"],
                               lambda s, v: s._set("PartsVisibility", v))

    def HideElements(self, ids):
        self.Document._need_tx()
        for i in ids:
            self.hidden_ids.add(i.Value)

    def UnhideElements(self, ids):
        self.Document._need_tx()
        for i in ids:
            self.hidden_ids.discard(i.Value)

    # the crop box of a view: view coordinates (here = model X right, Y up)
    def _get_crop(self):
        bb = BoundingBoxXYZ()
        c = self.crop or (-1000.0, -1000.0, 1000.0, 1000.0)
        bb.Min = XYZ(c[0], c[1], -1000.0)
        bb.Max = XYZ(c[2], c[3], 1000.0)
        bb.Transform = Transform()
        return bb

    def _set_crop(self, bb):
        self.Document._need_tx()
        if bb.Max.X <= bb.Min.X or bb.Max.Y <= bb.Min.Y:
            raise InvalidOperationException("empty crop box")
        self.crop = (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y)

    CropBox = property(_get_crop, _set_crop)
    CropBoxActive = property(lambda s: s.crop_active,
                             lambda s, v: (s.Document._need_tx(),
                                           setattr(s, "crop_active", bool(v))))
    CropBoxVisible = property(lambda s: s.crop_visible,
                              lambda s, v: (s.Document._need_tx(),
                                            setattr(s, "crop_visible", bool(v))))

    def SetBackground(self, bg):
        self.Document._need_tx()
        self.background = bg

    def SetCategoryHidden(self, cat_id, hidden):
        self.Document._need_tx()
        self.hidden.add(cat_id.Value)

    def SetSectionBox(self, box):
        self.Document._need_tx()
        if box.Max.X <= box.Min.X or box.Max.Y <= box.Min.Y or \
                box.Max.Z <= box.Min.Z:
            raise InvalidOperationException("empty section box")
        self.section_box = (box.Min.X, box.Min.Y, box.Min.Z,
                            box.Max.X, box.Max.Y, box.Max.Z)

    def SetElementOverrides(self, eid, ogs):
        self.Document._need_tx()
        self.overrides[eid.Value] = ogs


class Transaction(object):
    def __init__(self, document, name):
        self._doc = document
        self.name = name
        self._made = []
        self._state = TransactionStatus.Uninitialized

    def Start(self):
        if self._doc._tx is not None:
            raise InvalidOperationException("a transaction is already open")
        self._doc._tx = self
        self._state = TransactionStatus.Started
        TX_LOG.append(("start", self.name))
        return self._state

    def HasStarted(self):
        return self._state != TransactionStatus.Uninitialized

    def HasEnded(self):
        return self._state in (TransactionStatus.RolledBack,
                               TransactionStatus.Committed)

    def Commit(self):
        self._doc._tx = None
        self._state = TransactionStatus.Committed
        TX_LOG.append(("commit", self.name))
        if self._doc._group is None:
            self._doc.committed_outside_group += 1
            self._doc.IsModified = True
        else:
            self._doc._group._made.extend(self._made)
        self._doc.IsModified = True
        return self._state

    def RollBack(self):
        self._doc._tx = None
        for v in self._made:
            if v in self._doc._extra:
                self._doc._extra.remove(v)
            if v in self._doc._shapes:
                self._doc._shapes.remove(v)
        self._state = TransactionStatus.RolledBack
        TX_LOG.append(("rollback", self.name))
        return self._state


class TransactionGroup(object):
    def __init__(self, document, name):
        self._doc = document
        self.name = name
        self._made = []
        self._was_modified = None
        self._started = False

    def Start(self):
        if self._doc._group is not None or self._doc._tx is not None:
            raise InvalidOperationException("cannot start the group")
        self._doc._group = self
        self._was_modified = self._doc.IsModified
        self._started = True
        TX_LOG.append(("group-start", self.name))
        return TransactionStatus.Started

    def HasStarted(self):
        return self._started

    def RollBack(self):
        if self._doc._tx is not None:
            raise InvalidOperationException("a transaction is still open")
        for v in self._made:
            if v in self._doc._extra:
                self._doc._extra.remove(v)
            if v in self._doc._shapes:
                self._doc._shapes.remove(v)
        self._doc._group = None
        self._doc.IsModified = self._was_modified
        TX_LOG.append(("group-rollback", self.name))
        return TransactionStatus.RolledBack


class ImageExportOptions(object):
    def __init__(self):
        self._views = []
        self.FilePath = u""
        self.PixelSize = 512
        self.ExportRange = None
        self.HLRandWFViewsFileType = None
        self.ShadowViewsFileType = None
        self.ImageResolution = None
        self.ZoomType = None
        self.FitDirection = None

    def SetViewsAndSheets(self, ids):
        self._views = list(ids)


TX_LOG = []
EXPORTS = []


def _visible(view, boxes=False):
    """What the export shows: host elements with geometry, the elements of
    links whose instance is not hidden, DirectShapes - inside the section box
    and not hidden in the view.  Keys 'H:id' / 'L:id' / 'S:source ids'."""
    d = view.Document
    sb = view.section_box
    lo, hi = XYZ(sb[0], sb[1], sb[2]), XYZ(sb[3], sb[4], sb[5])
    out = []
    for e in d.all() + list(d._shapes):
        if e.Id.Value in view.hidden_ids:
            continue
        if isinstance(e, RevitLinkInstance):
            ld = e.GetLinkDocument()
            if ld is None:
                continue
            tf = e.GetTotalTransform()
            for le in ld.all():
                b = le.get_BoundingBox(None)
                if b is None or le._no_geometry:
                    continue
                mn, mx = tf.OfPoint(b.Min), tf.OfPoint(b.Max)
                if _meets(mn, mx, lo, hi):
                    out.append(("L:%d" % le.Id.Value, mn, mx))
            continue
        b = e.get_BoundingBox(None)
        if b is None or e._no_geometry or not _meets(b.Min, b.Max, lo, hi):
            continue
        if isinstance(e, DirectShape):
            out.append(("S:" + ",".join(str(i) for g in e.shapes
                                        for i in g.src_ids), b.Min, b.Max))
        else:
            out.append(("H:%d" % e.Id.Value, b.Min, b.Max))
    if boxes:
        return out
    return set(k for k, _a, _b in out)


def _write_png(path, width, view):
    """Like Revit's export with FitToPage: the frame is the crop box when it
    is active, else the extents of the whole model - the section box does
    NOT zoom.  The background is the canvas theme (dark) unless the view has
    its own background.  Every visible thing is drawn as its box."""
    import clr
    clr.AddReference("System.Drawing")
    import System.Drawing as _SD
    if view.crop_active and view.crop is not None:
        fx0, fy0, fx1, fy1 = view.crop
    else:
        xs, ys = [], []
        for e in view.Document.all():
            b = e.get_BoundingBox(None)
            if b is not None:
                xs += [b.Min.X, b.Max.X]
                ys += [b.Min.Y, b.Max.Y]
        fx0, fx1 = min(xs) - 50, max(xs) + 150
        cy, half = (min(ys) + max(ys)) / 2.0, 0.375 * (fx1 - fx0)
        fy0, fy1 = cy - half, cy + half         # page aspect 4:3, as Revit
    h = int(width * (fy1 - fy0) / (fx1 - fx0))
    bmp = _SD.Bitmap(int(width), max(1, h))
    g = _SD.Graphics.FromImage(bmp)
    g.Clear(_SD.Color.White if view.background is not None else
            _SD.Color.FromArgb(35, 43, 53))
    sb = view.section_box

    def px(x, y):
        return (width * (x - fx0) / (fx1 - fx0),
                h * (1.0 - (y - fy0) / (fy1 - fy0)))
    br = _SD.SolidBrush(_SD.Color.FromArgb(150, 150, 165))
    pen = _SD.Pen(_SD.Color.FromArgb(60, 60, 70), 1.0)
    for _k, mn, mx in _visible(view, boxes=True):
        x0, y0 = max(mn.X, sb[0]), max(mn.Y, sb[1])     # cut by the box
        x1, y1 = min(mx.X, sb[3]), min(mx.Y, sb[4])
        a = px(x0, y1)
        b = px(x1, y0)
        g.FillRectangle(br, float(a[0]), float(a[1]),
                        float(max(1, b[0] - a[0])), float(max(1, b[1] - a[1])))
        g.DrawRectangle(pen, float(a[0]), float(a[1]),
                        float(max(1, b[0] - a[0])), float(max(1, b[1] - a[1])))
    g.Dispose()
    bmp.Save(path, _SD.Imaging.ImageFormat.Png)
    bmp.Dispose()


# ── the fixture model ──────────────────────────────────────────────────────
S, I, D, E = (StorageType.String, StorageType.Integer, StorageType.Double,
              StorageType.ElementId)
B = BuiltInParameter
FT = 0.3048
GUID_INSULATED = "6f5c2b4e-1a2b-4c3d-9e8f-0a1b2c3d4e5f"
GUID_ASSET = "11111111-2222-3333-4444-555555555555"


class _Recorder(object):
    """Plain-data copy of the model for the independent validator."""

    def __init__(self):
        self.elements = []

    def element(self, src, cat, el, fam, typ, params, type_params):
        self.elements.append({
            "source": src, "category": cat, "id": str(el.Id.Value),
            "family": fam, "type": typ, "params": params,
            "type_params": type_params,
            "phase": getattr(el, "_phase_name", u"(no phase)"),
            "workset": getattr(el, "_ws_name", u"(not workshared)"),
            "option": getattr(el, "_opt_name", u"Main Model"),
        })


def _pdata(p):
    v = p._v
    if isinstance(v, ElementId):
        v = {"ref": v.Value}
    return {"name": p.Definition.Name, "storage": p.StorageType.name,
            "value": v, "spec": _spec_name(p.Definition.GetDataType()),
            "yesno": p.Definition.GetDataType() == _BoolSpecs.YesNo,
            "vs": p._vs, "bip": p.bip.name if p.bip is not None else None,
            "guid": str(p.GUID).lower() if p.GUID is not None else None}


def build_model(version=2025, out_json=None):
    big = 3000000000 if version >= 2024 else 0
    rec = _Recorder()
    host = Document(u"Test Project", u"C:\\Projects\\Test Project.rvt",
                    workshared=True, project_params=[u"Fire Rating", u"Zone"])
    host._ws = {1: u"Architecture", 2: u"MEP"}
    # view types: a plan type first, then the 3D one (the script must look)
    host._extra.append(ViewFamilyType(host, 6001, ViewFamily.FloorPlan))
    host._extra.append(ViewFamilyType(host, 6002, ViewFamily.ThreeDimensional))
    walls = Category(u"Walls", -2000011)
    ducts = Category(u"Ducts", -2008000)
    lights = Category(u"Lighting Fixtures", -2001120)
    rooms = Category(u"Rooms", -2000160)
    cline = Category(u"Center line", -2008013)
    notes = Category(u"Generic Annotations", -2000150, CategoryType.Annotation)
    internal = Category(u"Internal Origin", -2000999, CategoryType.Internal)
    lvl = Element(host, 90, Category(u"Levels", -2000240), u"Level 1")
    host.add(lvl)
    ph1 = host.add(Element(host, 9001, None, u"Existing"))
    ph2 = host.add(Element(host, 9002, None, u"New Construction"))
    opt = host.add(DesignOption(host, 9101, None, u"Option A"))
    opt.add(Parameter(u"Option Set", S, u"Facade", bip=B.OPTION_SET_ID))

    def type_el(doc, eid, cat, fam, typ, params=()):
        t = doc.add(ElementType(doc, eid, cat, typ))
        t.add(Parameter(u"Family Name", S, fam, bip=B.SYMBOL_FAMILY_NAME_PARAM,
                        read_only=True))
        t.add(Parameter(u"Type Name", S, typ, bip=B.SYMBOL_NAME_PARAM,
                        read_only=True))
        for p in params:
            t.add(p)
        return t

    wt = type_el(host, 600, walls, u"Basic Wall", u"Generic - 200mm", [
        Parameter(u"Width", D, 200 / 304.8, SPECS["Length"], GROUP("geometry"),
                  B.WALL_ATTR_WIDTH_PARAM),
        Parameter(u"Type Comments", S, u"WT", bip=B.ALL_MODEL_TYPE_COMMENTS),
        Parameter(u"Fire Rating", S, u"EI 60")])
    wt2 = type_el(host, 601, walls, u"Basic Wall", u"Generic - 100mm", [
        Parameter(u"Width", D, 100 / 304.8, SPECS["Length"], GROUP("geometry"),
                  B.WALL_ATTR_WIDTH_PARAM),
        Parameter(u"Type Comments", S, None, bip=B.ALL_MODEL_TYPE_COMMENTS),
        Parameter(u"Fire Rating", S, u"EI 30")])
    eid = 1000 + big
    walls_out = []
    for i in range(7):
        eid += 1
        t = wt if i < 5 else wt2
        w = host.add(Element(host, eid, walls, u"Wall", t.Id.Value))
        L = 3.0 + i
        w.add(Parameter(u"Length", D, L / FT, SPECS["Length"], GROUP("geometry"),
                        B.CURVE_ELEM_LENGTH, read_only=True))
        w.add(Parameter(u"Area", D, (L * 3.0) / (FT * FT), SPECS["Area"],
                        GROUP("geometry"), B.HOST_AREA_COMPUTED, read_only=True))
        w.add(Parameter(u"Volume", D, (L * 3.0 * 0.2) / (FT ** 3), SPECS["Volume"],
                        GROUP("geometry"), B.HOST_VOLUME_COMPUTED, read_only=True))
        w.add(Parameter(u"Unconnected Height", D, 3.0 / FT, SPECS["Length"],
                        GROUP("constraints"), B.WALL_USER_HEIGHT_PARAM))
        w.add(Parameter(u"Mark", S, u"W-{0:02d}".format(i), bip=B.ALL_MODEL_MARK))
        w.add(Parameter(u"Comments", S, [u"=SUM(A1)", u"  leading space",
                                         u"a*b?c~d", u'Quote "x"', u"Kablo tavas\u0131 \u00d8300 \u2013 \u00e7elik, \u0151r\u00fc",
                                         u"line1\nline2", None][i],
                        bip=B.ALL_MODEL_INSTANCE_COMMENTS))
        ph = ph2 if i % 2 else ph1
        w.add(Parameter(u"Phase Created", E, ph.Id, group=GROUP("phasing"),
                        bip=B.PHASE_CREATED))
        w.CreatedPhaseId = ph.Id
        w._phase_name = ph.Name
        w.WorksetId = WorksetId(1)
        w._ws_name = u"Architecture"
        if i == 6:
            w.DesignOption = opt
            w._opt_name = u"Facade : Option A"
        w.add(Parameter(u"Zone", S, u"Z{0}".format(i % 2 + 1)))
        if i == 3:
            w.add(Parameter(u"IfcExportAs", S, u"IfcWallStandardCase",
                            bip=B.IFC_EXPORT_ELEMENT_AS))
        walls_out.append(w)
    dt = type_el(host, 610, ducts, u"Rectangular Duct", u"Radius Elbows", [
        Parameter(u"Roughness", D, 0.0003, SPECS["Length"], GROUP("mechanical"))])
    ducts_out = []
    import os as _os
    n_ducts = int(_os.environ.get("AVA_TEST_DUCTS", "420"))
    for i in range(n_ducts):        # > 300 rows: exercises the streaming path
        eid += 1
        du = host.add(Element(host, eid, ducts, u"Duct", dt.Id.Value))
        L = 1.5 + (i % 10) * 0.25
        du.add(Parameter(u"Length", D, L / FT, SPECS["Length"], GROUP("geometry"),
                         B.CURVE_ELEM_LENGTH, read_only=True))
        du.add(Parameter(u"Size", S, u"{0}x200".format(300 + 100 * (i % 3)),
                         bip=B.RBS_CALCULATED_SIZE, read_only=True))
        du.add(Parameter(u"Flow", D, (0.25 + 0.01 * (i % 7)), SPECS["AirFlow"],
                         GROUP("mechanical"), B.RBS_DUCT_FLOW_PARAM))
        du.add(Parameter(u"System Name", S, u"SA {0}".format(i % 4),
                         bip=B.RBS_SYSTEM_NAME_PARAM, read_only=True))
        du.add(Parameter(u"Insulated", I, i % 2, _BoolSpecs.YesNo,
                         GROUP("mechanical"), guid=GUID_INSULATED))
        # a family/project parameter with the same name as a built-in one
        if i % 5 == 0:
            du.add(Parameter(u"Length", D, 9.0 / FT, SPECS["Length"],
                             GROUP("identityData")))
        du.WorksetId = WorksetId(2)
        du._ws_name = u"MEP"
        du.CreatedPhaseId = ph2.Id
        du._phase_name = ph2.Name
        # a Volume Revit computes from geometry on every call (25 ms) and
        # does not list in Parameters: Ducts are measured in m, so the
        # tool leaves it out after a sample
        du.add_hidden(SlowParameter(u"Volume", D, 0.01, SPECS["Volume"],
                                    GROUP("geometry"), B.HOST_VOLUME_COMPUTED,
                                    read_only=True))
        ducts_out.append(du)
    lt = type_el(host, 620, lights, u"Downlight", u"LED 20W", [
        Parameter(u"Wattage", D, 20.0 / 0.09290304, SPECS["ElectricalPower"],
                  GROUP("electrical")),
        Parameter(u"Lamp", S, u"LED"),
        Parameter(u"Asset Code", S, u"LT-T", guid=GUID_ASSET)])
    lights_out = []
    for i in range(6):
        eid += 1
        lf = host.add(FamilyInstance(host, eid, lights, u"Downlight", lt.Id.Value))
        lf.add(Parameter(u"Circuit Number", S, u"L1/{0}".format(i % 3 + 1)))
        lf.add(Parameter(u"Elevation", D, (2.4 + 0.1 * i) / FT, SPECS["Length"],
                         GROUP("constraints"), B.INSTANCE_ELEVATION_PARAM))
        lf.add(Parameter(u"Mounting", I, i % 2, SPECS["Int"], GROUP("constraints"),
                         value_string=[u"Recessed", u"Surface"][i % 2]))
        lf.add(Parameter(u"Count", I, i + 1, SPECS["Int"]))
        lf.add(Parameter(u"Design Temp", D, 273.15 + 20 + i,
                         SPECS["HvacTemperature"], GROUP("mechanical")))
        lf.add(Parameter(u"Level", E, lvl.Id, group=GROUP("constraints"),
                         bip=B.LEVEL_PARAM))
        lf.add(Parameter(u"Comments", S, u"spot" if i < 4 else u"SPOT",
                         bip=B.ALL_MODEL_INSTANCE_COMMENTS))
        # both point at the type id but show different texts (Revit does this)
        lf.add(Parameter(u"Family", E, lt.Id, bip=B.ELEM_FAMILY_PARAM,
                         read_only=True, value_string=u"Downlight"))
        lf.add(Parameter(u"Type", E, lt.Id, bip=B.ELEM_TYPE_PARAM,
                         value_string=u"LED 20W"))
        lf.add(Parameter(u"Cost", D, None, SPECS["Currency"],
                         GROUP("identityData"), B.ALL_MODEL_COST))
        lf.add(Parameter(u"Tiny Volume", D, 1e-6 * (i + 1), SPECS["Volume"],
                         GROUP("geometry")))
        lf.add(Parameter(u"K Coefficient", D, 0.0525 + i, SPECS["Number"],
                         GROUP("mechanical")))
        lf.CreatedPhaseId = ph2.Id
        lf._phase_name = ph2.Name
        lf.WorksetId = WorksetId(2)
        lf._ws_name = u"MEP"
        lights_out.append(lf)
    rooms_out = []
    for i in range(3):
        eid += 1
        r = host.add(Element(host, eid, rooms, u"Room"))
        r.add(Parameter(u"Area", D, (20.0 + i) / (FT * FT), SPECS["Area"],
                        GROUP("geometry"), B.ROOM_AREA, read_only=True))
        r.add(Parameter(u"Volume", D, (60.0 + i) / (FT ** 3), SPECS["Volume"],
                        GROUP("geometry"), B.ROOM_VOLUME, read_only=True))
        r.add(Parameter(u"Name", S, u"Office {0}".format(i), bip=B.ROOM_NAME))
        r.add(Parameter(u"Number", S, u"{0:03d}".format(i + 1), bip=B.ROOM_NUMBER))
        r.WorksetId = WorksetId(1)
        r._ws_name = u"Architecture"
        rooms_out.append(r)
    psys = Category(u"Piping Systems", -2008043)
    systems = []
    for i in range(2):
        eid += 1
        ps_ = host.add(Element(host, eid, psys, u"System"))
        ps_.add(Parameter(u"System Name", S, u"SPR {0}".format(i),
                          bip=B.RBS_SYSTEM_NAME_PARAM, read_only=True))
        systems.append(ps_)
    # pipe insulation: on pipes (with Length) and on fittings (without)
    pins = Category(u"Pipe Insulations", -2008122)
    pit = type_el(host, 630, pins, u"Pipe Insulation Types", u"Fiberglass 25mm")
    insul = []
    for i in range(5):
        eid += 1
        e_ = host.add(Element(host, eid, pins, u"Insulation", pit.Id.Value))
        if i < 3:
            e_.add(Parameter(u"Length", D, (2.0 + i) / FT, SPECS["Length"],
                             GROUP("geometry"), B.CURVE_ELEM_LENGTH,
                             read_only=True))
        e_.add(Parameter(u"Size", S, u"25 mm\u00f8", bip=B.RBS_CALCULATED_SIZE,
                         read_only=True))
        insul.append(e_)
    # non-physical model categories seen in a "tick all" run
    odd = []
    for cname, cid in ((u"Legend Components", -2000575), (u"Sun Path", -2001350),
                       (u"Survey Point", -2001272), (u"Areas", -2003200),
                       (u"Area Based Load Type", -2008999),
                       (u"Material Assets", -2008998),
                       (u"Plan_A.dwg", 77001), (u"Site Survey.DXF", 77002),
                       # 1.3.0: Categories list review
                       (u"<Sketch>", -2000045), (u"Shaft Openings", -2000996),
                       (u"Railing Rail Path Extension Lines", -2000178),
                       (u"Mass", -2003400),
                       # built-in id only (a non-English name): id rule
                       (u"Elementi di dettaglio", -2002000),
                       # CAD import whose category name has no extension
                       (u"General arrangement import", 77003),
                       # 1.4.4: line styles (subcategories of Lines) - a
                       # built-in one and a user one (positive id) - and an
                       # analytical category
                       (u"<Path of Travel Lines>", -2000830),
                       (u"Medium Lines", 77010),
                       (u"Electrical Analytical Bus", -2001010),
                       (u"Circuiti interni", -2008150)):
        eid += 1
        cat_ = Category(cname, cid)
        if cname in (u"<Path of Travel Lines>", u"Medium Lines"):
            cat_.Parent = Category(u"Lines", -2000051)
        oe = host.add(Element(host, eid, cat_, cname))
        if cname == u"Areas":
            oe.add(Parameter(u"Area", D, 50.0 / (FT * FT), SPECS["Area"],
                             GROUP("geometry"), B.ROOM_AREA, read_only=True))
        odd.append((cname, oe))
    clines = []
    for i in range(2):
        eid += 1
        clines.append(host.add(Element(host, eid, cline, u"CL")))
    eid += 1
    note = host.add(Element(host, eid, notes, u"Note"))
    note.add(Parameter(u"Text", S, u"Hello"))
    eid += 1
    host.add(Element(host, eid, internal, u"Origin"))
    eid += 1
    host.add(Element(host, eid, None, u"No category"))
    # 1.4.2 pictures: a light hosted by the first wall (shown with the wall),
    # a mass with no 3D geometry of its own (nothing visible)
    # the light sits on the wall; the room also depends on the wall but is
    # far away (left out of the picture: it would shrink the wall)
    lights_out[0]._x = (walls_out[0].Id.Value % 1000) + 1.0
    rooms_out[0]._x = 600.0
    walls_out[0]._deps = [lights_out[0].Id, rooms_out[0].Id]
    DEP_PAIR[:] = [walls_out[0].Id.Value, lights_out[0].Id.Value]
    for cname, oe in odd:
        if cname == u"Mass":
            oe._no_geometry = True
    # link: one document loaded twice + one link not loaded
    ld = Document(u"Linked MEP", u"C:\\Projects\\Linked MEP.rvt")
    tray = Category(u"Cable Trays", -2008130)
    ctt = type_el(ld, 700, tray, u"Cable Tray with Fittings", u"Ladder 300", [
        Parameter(u"Width", D, 300 / 304.8, SPECS["CableTraySize"],
                  GROUP("geometry"))])
    trays_out = []
    for i in range(4):
        e = ld.add(Element(ld, 1001 + big + i, tray, u"Cable Tray", ctt.Id.Value))
        e.add(Parameter(u"Length", D, (4.0 + i) / FT, SPECS["Length"],
                        GROUP("geometry"), B.CURVE_ELEM_LENGTH, read_only=True))
        e.add(Parameter(u"Comments", S, u"tray", bip=B.ALL_MODEL_INSTANCE_COMMENTS))
        trays_out.append(e)
    # a wall in the link too: same category name as the host
    lwt = type_el(ld, 701, walls, u"Basic Wall", u"Shaft - 150mm", [])
    lw = ld.add(Element(ld, 5001 + big, walls, u"Wall", lwt.Id.Value))
    lw.add(Parameter(u"Length", D, 2.0 / FT, SPECS["Length"], GROUP("geometry"),
                     B.CURVE_ELEM_LENGTH, read_only=True))
    lw._no_geometry = True            # linked, drawn by another element
    # cable trays: the first has no geometry of its own (the picture uses
    # the second), the second is an open shell (copied as triangles)
    trays_out[0]._no_geometry = True
    trays_out[1]._open_shell = True
    TRAY_IDS[:] = [t.Id.Value for t in trays_out]
    host.add(RevitLinkInstance(host, 8001, u"Linked MEP.rvt : 1 : location 1", ld))
    host.add(RevitLinkInstance(host, 8002, u"Linked MEP.rvt : 2 : location 2", ld))
    host.add(RevitLinkInstance(host, 8003, u"Structure.rvt : 1", None))
    # a second instance of the link that is not loaded: listed once
    host.add(RevitLinkInstance(host, 8004, u"Structure.rvt : 2 : location B",
                               None))
    view_ids = [w.Id.Value for w in walls_out[:3]] + \
        [d.Id.Value for d in ducts_out[:10]]
    host.ActiveView = _View(u"Level 1 - Plan", 999001, view_ids,
                            [t.Id.Value for t in trays_out[:2]])
    # record the plain-data copy
    def rec_all(src, cat, elems, doc):
        for el in elems:
            t = doc.GetElement(ElementId(el._type_id)) if el._type_id > 0 else None
            fam = t.LookupParameter(u"Family Name")._v if t else u""
            typ = t.LookupParameter(u"Type Name")._v if t else u""
            rec.element(src, cat, el, fam, typ,
                        [_pdata(p) for p in el._params],
                        [_pdata(p) for p in t._params] if t else [])
    rec_all(u"Host model", u"Walls", walls_out, host)
    rec_all(u"Host model", u"Ducts", ducts_out, host)
    rec_all(u"Host model", u"Lighting Fixtures", lights_out, host)
    rec_all(u"Host model", u"Rooms", rooms_out, host)
    rec_all(u"Host model", u"Center line", clines, host)
    rec_all(u"Host model", u"Generic Annotations", [note], host)
    rec_all(u"Host model", u"Levels", [lvl], host)
    rec_all(u"Host model", u"Piping Systems", systems, host)
    rec_all(u"Host model", u"Pipe Insulations", insul, host)
    for cname, oe in odd:
        rec_all(u"Host model", cname, [oe], host)
    rec_all(u"Linked MEP", u"Cable Trays", trays_out, ld)
    rec_all(u"Linked MEP", u"Walls", [lw], ld)
    lvl_name = {"90": u"Level 1", "9001": u"Existing", "9002": u"New Construction"}
    if out_json:
        txt = json.dumps({"elements": rec.elements, "refs": lvl_name,
                          "view_ids": [str(x) for x in view_ids],
                          "link_view_ids": [str(t.Id.Value) for t in trays_out[:2]],
                          "selection": [str(walls_out[0].Id.Value),
                                        str(lights_out[0].Id.Value)]},
                         indent=0, ensure_ascii=False)
        if not isinstance(txt, type(u"")):
            txt = txt.decode("utf-8")
        f = io.open(out_json, "w", encoding="utf-8")
        f.write(txt)
        f.close()
    return host, [walls_out[0].Id, lights_out[0].Id]


# ── install ────────────────────────────────────────────────────────────────
class _Selection(object):
    def __init__(self, ids):
        self._ids = ids

    def GetElementIds(self):
        return list(self._ids)


class _UIDoc(object):
    def __init__(self, d, sel):
        self.Document = d
        self.Selection = _Selection(sel)


class _App(object):
    def __init__(self, ver):
        self.VersionNumber = str(ver)


class _Revit(object):
    def __init__(self, d, ver, sel):
        self.ActiveUIDocument = _UIDoc(d, sel)
        self.Application = _App(ver)


def _no_integer_value(self):
    raise AttributeError("ElementId.IntegerValue was removed in Revit 2026")


def install(version=2025, out_json=None, builder=None):
    version = int(version)
    _STATE["version"] = version
    # renamed in Revit 2026 (RevitAPI.dll of 2024 and 2026 compared)
    setattr(BuiltInCategory, "OST_ElectricalInternalCircuits" +
            ("_Obsolete" if version >= 2026 else ""),
            _Enum("OST_ElectricalInternalCircuits", -2008150))
    if version >= 2026:
        ElementId.IntegerValue = property(_no_integer_value)
    mod_db = types.ModuleType("Autodesk.Revit.DB")
    g = globals()
    for name in ("FilteredElementCollector", "ElementId", "StorageType",
                 "CategoryType", "BuiltInParameter", "RevitLinkInstance",
                 "InternalDefinition", "UnitUtils", "SpecTypeId", "UnitTypeId",
                 "LabelUtils", "ElementType", "BuiltInCategory", "Element",
                 "Transaction", "TransactionGroup", "TransactionStatus",
                 "View3D", "ViewFamilyType", "ViewFamily", "ImageExportOptions",
                 "ExportRange", "ImageFileType", "ImageResolution",
                 "ZoomFitType", "FitDirectionType", "BoundingBoxXYZ", "XYZ",
                 "OverrideGraphicSettings", "Color", "ViewDetailLevel",
                 "DisplayStyle", "Transform", "ViewDisplayBackground",
                 "Solid", "Mesh", "GeometryInstance", "GeometryElement",
                 "GeometryObject", "SolidUtils", "Options", "Outline",
                 "BoundingBoxIntersectsFilter", "DirectShape",
                 "ViewDiscipline", "PartsVisibility"):
        setattr(mod_db, name, g[name])
    pkg = types.ModuleType("Autodesk")
    rev = types.ModuleType("Autodesk.Revit")
    pkg.Revit = rev
    rev.DB = mod_db
    sys.modules["Autodesk"] = pkg
    sys.modules["Autodesk.Revit"] = rev
    sys.modules["Autodesk.Revit.DB"] = mod_db
    mod_ui = types.ModuleType("Autodesk.Revit.UI")
    mod_ui.ThinLinesOptions = ThinLinesOptions
    rev.UI = mod_ui
    sys.modules["Autodesk.Revit.UI"] = mod_ui
    import clr
    _orig = clr.AddReference

    def _add_ref(name):
        if str(name).startswith("RevitAPI"):
            return None
        return _orig(name)
    clr.AddReference = _add_ref
    doc, sel = (builder or build_model)(version, out_json)
    return doc, _Revit(doc, version, sel)
