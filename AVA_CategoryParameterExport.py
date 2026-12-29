# -*- coding: utf-8 -*-
"""
AVA Tools - Export Category Parameters (RevitPythonShell)

Every parameter of every element of the chosen categories, to one Excel
workbook in house style, without Excel and without touching the model.

  Revit       2022 - 2027
  IronPython  2.7 (Revit 2022), 3.4 (Revit 2023+)
  .NET        Framework 4.8 (2022-2024), .NET 8 (2025-2026), .NET 10 (2027)

The script changes nothing in the model.  It opens no Transaction, except for
the optional Type Catalogue pictures: those need a temporary 3D view, made in
one transaction group that is always rolled back.  The workbook is written by a built-in OpenXML writer (no Excel, no COM).

Sections
  1  Environment and compatibility shims
  2  Settings, presets and run history (%APPDATA%\\AVA_Tools)
  3  Revit helpers (ids, names, documents, links, filters)
  4  Units (fixed metric with overrides, or project units)
  5  Parameter catalogue (discovery, column identity)
  6  Element collection and filters
  7  Value reading (one pass over every parameter of every element)
  8  BOQ rules
  9  OpenXML (.xlsx) writer
 10  Workbook builder
 11  Export runner
 12  Window (card design, Design Sync tokens)
 13  Entry point
"""
from __future__ import print_function, division

import sys
import os
import re
import json
import math
import time
import datetime

import clr

clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")
clr.AddReference("System")
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")

import System                                   # noqa: E402
import System.IO as IO                          # noqa: E402
import System.Windows.Forms as WF               # noqa: E402
import System.Drawing as SD                     # noqa: E402
from System.Text import UTF8Encoding            # noqa: E402

from Autodesk.Revit.DB import (                 # noqa: E402
    FilteredElementCollector,
    StorageType,
    CategoryType,
    BuiltInParameter,
    RevitLinkInstance,
    InternalDefinition,
    UnitUtils,
    SpecTypeId,
    UnitTypeId,
    LabelUtils,
)

TOOL_NAME = u"Export Category Parameters"
TOOL_FAMILY = u"AVA Tools"
TOOL_VERSION = u"1.5.2"
SETTINGS_DIR_NAME = u"AVA_Tools"
SETTINGS_PREFIX = u"CategoryParameterExport"


# =============================================================================
# 1  ENVIRONMENT AND COMPATIBILITY SHIMS
# =============================================================================
class _Env(object):
    """Detected once; every version branch reads this object."""

    def __init__(self):
        self.uiapp = __revit__                                  # noqa: F821
        self.app = self.uiapp.Application
        self.uidoc = self.uiapp.ActiveUIDocument
        self.doc = self.uidoc.Document if self.uidoc is not None else None
        try:
            self.revit_version = int(self.app.VersionNumber)
        except Exception:
            self.revit_version = 2022
        self.is_py3 = sys.version_info[0] >= 3
        self.ipy_version = u".".join(str(x) for x in sys.version_info[:3])
        self.runtime = u""
        try:
            self.runtime = System.Runtime.InteropServices.RuntimeInformation \
                .FrameworkDescription
        except Exception:
            try:
                self.runtime = u".NET " + System.Environment.Version.ToString()
            except Exception:
                self.runtime = u".NET"
        self.is_net_core = (u"Framework" not in self.runtime
                            and self.revit_version >= 2025)
        self.use_eid_value = self.revit_version >= 2024


ENV = _Env()

if ENV.is_py3:
    text_type = str
    _string_types = (str,)
    _int_types = (int,)
else:
    text_type = unicode                                         # noqa: F821
    _string_types = (str, unicode)                              # noqa: F821
    _int_types = (int, long)                                    # noqa: F821


def safe_str(value):
    """Text of any value; never raises (Py2 unicode / .NET strings)."""
    if value is None:
        return u""
    try:
        return text_type(value)
    except Exception:
        try:
            return text_type(repr(value))
        except Exception:
            return u""


def safe_error_msg(ex):
    """Readable message of a Python or .NET exception; never raises."""
    try:
        msg = getattr(ex, "Message", None)
        if msg:
            return safe_str(msg)
    except Exception:
        pass
    try:
        txt = safe_str(ex)
        if txt:
            return txt
    except Exception:
        pass
    try:
        return safe_str(type(ex).__name__)
    except Exception:
        return u"(unprintable error)"


_POW10 = [10.0 ** _i for _i in range(16)]
_INF = float("inf")
_NINF = float("-inf")


def round_half_up(value, ndigits=0):
    """Deterministic half-up rounding (Py3 round() is banker's rounding).
    A value whose decimal form ends in 5 is usually stored a hair below it
    (2.675 -> 2.67499999999999982...), and floor(x * 100 + 0.5) then rounds
    it down; a relative nudge of 1e-12 - far below Revit's own precision -
    puts it back on the half."""
    mult = _POW10[ndigits] if 0 <= ndigits < 16 else 10.0 ** ndigits
    x = abs(value) * mult
    r = math.floor(x + 0.5 + 1e-12 * (x if x > 1.0 else 1.0)) / mult
    return r if (value >= 0 or not r) else -r      # never -0.0


def element_id_value(eid):
    """ElementId -> Python int.  .Value on 2024+ (IntegerValue removed 2026)."""
    if eid is None:
        return -1
    try:
        if ENV.use_eid_value:
            return int(eid.Value)
        return int(eid.IntegerValue)
    except Exception:
        try:
            return int(eid.Value)
        except Exception:
            return -1


def as_int(value, default=0):
    """int of a settings value (hand-edited JSON may hold "2" or 2.0)."""
    try:
        return int(value)
    except Exception:
        return default


try:
    _ticks = System.Diagnostics.Stopwatch.GetTimestamp
    _TICK_S = 1.0 / float(System.Diagnostics.Stopwatch.Frequency)
except Exception:                       # pragma: no cover
    _ticks = time.time
    _TICK_S = 1.0


def fmt_int(n):
    try:
        return u"{0:,}".format(int(n))
    except Exception:
        return safe_str(n)


def fmt_duration(seconds):
    seconds = int(round_half_up(max(0.0, seconds)))
    m, s = divmod(seconds, 60)
    h, m = divmod(m, 60)
    if h:
        return u"{0}:{1:02d}:{2:02d}".format(h, m, s)
    return u"{0}:{1:02d}".format(m, s)


def bip_member(name):
    """BuiltInParameter member by name, or None when this Revit lacks it."""
    try:
        return getattr(BuiltInParameter, name, None)
    except Exception:
        return None


def bip_int(bip):
    try:
        return int(bip)
    except Exception:
        return None


def _tid(forge_id):
    """ForgeTypeId -> TypeId text ('' for None / empty)."""
    if forge_id is None:
        return u""
    try:
        return safe_str(forge_id.TypeId)
    except Exception:
        return u""


def _tid_base(forge_id):
    """'autodesk.spec.aec:length-2.0.0' -> 'autodesk.spec.aec:length'."""
    t = _tid(forge_id).lower()
    m = re.match(u"^(.*?)-\\d+(\\.\\d+)*$", t)
    return m.group(1) if m else t


def _tid_short(forge_id):
    """'autodesk.spec.aec.piping:pipeSize-2.0.0' -> 'pipesize'."""
    b = _tid_base(forge_id)
    return b.split(u":")[-1]


def _spec_attr(path):
    """SpecTypeId member by dotted path ('Boolean.YesNo'), or None."""
    obj = SpecTypeId
    for part in path.split("."):
        obj = getattr(obj, part, None)
        if obj is None:
            return None
    return obj


_LENGTH_BASE = _tid_base(_spec_attr("Length"))
_AREA_BASE = _tid_base(_spec_attr("Area"))
_VOLUME_BASE = _tid_base(_spec_attr("Volume"))
_YESNO_BASE = _tid_base(_spec_attr("Boolean.YesNo"))


def log_console(msg):
    try:
        print(msg)
    except Exception:
        try:
            print(safe_str(msg).encode("ascii", "replace"))
        except Exception:
            pass


# =============================================================================
# 2  SETTINGS, PRESETS AND RUN HISTORY
# =============================================================================
def _settings_dir():
    base = None
    try:
        base = System.Environment.GetFolderPath(
            System.Environment.SpecialFolder.ApplicationData)
    except Exception:
        base = None
    if not base:
        base = os.environ.get("APPDATA") or os.path.expanduser(u"~")
    path = IO.Path.Combine(base, SETTINGS_DIR_NAME)
    try:
        if not IO.Directory.Exists(path):
            IO.Directory.CreateDirectory(path)
    except Exception:
        pass
    return path


def _settings_file(suffix):
    return IO.Path.Combine(_settings_dir(),
                           u"{0}_{1}".format(SETTINGS_PREFIX, suffix))


def _read_json(path, default):
    try:
        if not IO.File.Exists(path):
            return default
        txt = IO.File.ReadAllText(path, UTF8Encoding(False))
        data = json.loads(safe_str(txt))
        if isinstance(data, type(default)):
            return data
    except Exception as ex:
        log_console(u"[WARN] Settings file unreadable, defaults used: {0}"
                    .format(safe_error_msg(ex)))
    return default


def _write_json(path, data):
    try:
        txt = json.dumps(data, indent=1, sort_keys=True, ensure_ascii=False)
        if not isinstance(txt, text_type):
            txt = txt.decode("utf-8")
        tmp = path + u".tmp"
        IO.File.WriteAllText(tmp, txt, UTF8Encoding(False))
        if IO.File.Exists(path):
            IO.File.Delete(path)
        IO.File.Move(tmp, path)
        return True
    except Exception as ex:
        log_console(u"[WARN] Could not save settings: {0}"
                    .format(safe_error_msg(ex)))
        return False


def load_settings():
    return _read_json(_settings_file(u"settings.json"), {})


def save_settings(data):
    return _write_json(_settings_file(u"settings.json"), data)


def load_presets():
    return _read_json(_settings_file(u"presets.json"), {})


def save_presets(data):
    return _write_json(_settings_file(u"presets.json"), data)


def append_run_history(row):
    """One CSV line per run (UTF-8 with BOM so Excel opens it correctly)."""
    path = _settings_file(u"runlog.csv")
    head = [u"Started", u"Model", u"Output", u"Result", u"Elements",
            u"Sheets", u"Duration (s)", u"Revit", u"IronPython"]
    try:
        def cell(v):
            t = safe_str(v).replace(u'"', u'""')
            return u'"{0}"'.format(t)
        line = u";".join(cell(row.get(h, u"")) for h in head) + u"\r\n"
        if not IO.File.Exists(path):
            IO.File.WriteAllText(path, u";".join(cell(h) for h in head)
                                 + u"\r\n", UTF8Encoding(True))
        IO.File.AppendAllText(path, line, UTF8Encoding(False))
    except Exception as ex:
        log_console(u"[WARN] Run history not written: {0}"
                    .format(safe_error_msg(ex)))


# =============================================================================
# 3  REVIT HELPERS
# =============================================================================
from Autodesk.Revit.DB import ElementType, BuiltInCategory      # noqa: E402

GROUP_NON_PHYSICAL = u"Non-physical"
GROUP_ORDER = [u"Model", u"Annotation", u"Analytical", GROUP_NON_PHYSICAL,
               u"Other"]


def category_group(cat):
    try:
        ct = cat.CategoryType
        if ct == CategoryType.Model:
            return u"Model"
        if ct == CategoryType.Annotation:
            return u"Annotation"
        if ct == getattr(CategoryType, "AnalyticalModel", None):
            return u"Analytical"
    except Exception:
        pass
    return u"Other"


def is_internal_category(cat):
    try:
        return cat.CategoryType == CategoryType.Internal
    except Exception:
        return False


def is_center_line_name(name):
    """'Center line', 'Center Lines', 'Centre line', any case."""
    n = safe_str(name).strip().lower().replace(u"centre", u"center")
    n = re.sub(u"\\s+", u" ", n)
    if n.endswith(u"s"):
        n = n[:-1]
    return n in (u"center line", u"centerline", u"mep center line")


def _bic_ids(names):
    out = set()
    for n in names:
        b = getattr(BuiltInCategory, n, None)
        if b is not None:
            try:
                out.add(int(b))
            except Exception:
                pass
    return out


def elem_name(elem):
    """Element.Name - via the property getter for types (IronPython quirk)."""
    if elem is None:
        return u""
    try:
        return safe_str(elem.Name)
    except Exception:
        pass
    try:
        from Autodesk.Revit.DB import Element as _DbElement
        return safe_str(_DbElement.Name.__get__(elem))
    except Exception:
        return u""


_P_SYMBOL_NAME = bip_member("SYMBOL_NAME_PARAM")
_P_SYMBOL_FAMILY = bip_member("SYMBOL_FAMILY_NAME_PARAM")
_P_ALL_TYPE_NAME = bip_member("ALL_MODEL_TYPE_NAME")
_P_ALL_FAMILY_NAME = bip_member("ALL_MODEL_FAMILY_NAME")


def _param_text(owner, bip):
    if owner is None or bip is None:
        return u""
    try:
        p = owner.get_Parameter(bip)
        if p is None:
            return u""
        s = p.AsString()
        # a text parameter that is empty stays empty: AsValueString (a
        # formatting call) only for numbers / ids, e.g. Size, Family Name
        if not s and p.StorageType != StorageType.String:
            s = p.AsValueString()
        return safe_str(s).strip()
    except Exception:
        return u""


def family_and_type(type_elem):
    """(family, type) text of a type element; ('', '') without a type."""
    if type_elem is None:
        return u"", u""
    fam = _param_text(type_elem, _P_SYMBOL_FAMILY) or \
        _param_text(type_elem, _P_ALL_FAMILY_NAME)
    if not fam:
        try:
            fam = safe_str(getattr(type_elem, "FamilyName", u"")).strip()
        except Exception:
            fam = u""
    typ = _param_text(type_elem, _P_SYMBOL_NAME) or \
        _param_text(type_elem, _P_ALL_TYPE_NAME) or elem_name(type_elem)
    return fam, typ


class Source(object):
    """The host model or one linked model (one per link DOCUMENT)."""

    def __init__(self, index, doc, label, is_host, loaded=True,
                 instances=1, path=u""):
        self.index = index
        self.doc = doc
        self.label = label
        self.is_host = is_host
        self.loaded = loaded
        self.instances = instances
        self.path = path
        self.link_ids = []            # RevitLinkInstance ids (host document)
        self.project_param_names = None
        self.project_param_ids = set()
        self.param_cols = {}          # Parameter.Id -> PCol (this document)

    def is_project_param(self, name, pid):
        """Bound project parameter?  By id (exact); by name only when the
        bindings gave no ids."""
        names = self.project_names()
        if self.project_param_ids and pid != -1:
            return pid in self.project_param_ids
        return name in names

    def project_names(self):
        """Names of project / shared parameters bound in this document."""
        if self.project_param_names is None:
            names = set()
            try:
                it = self.doc.ParameterBindings.ForwardIterator()
                while it.MoveNext():
                    try:
                        k = it.Key
                        names.add(safe_str(k.Name).strip())
                        pid = element_id_value(getattr(k, "Id", None))
                        if pid != -1:
                            self.project_param_ids.add(pid)
                    except Exception:
                        continue
            except Exception:
                pass
            self.project_param_names = names
        return self.project_param_names


def list_sources(doc):
    """Host first, then one entry per distinct link document."""
    out = [Source(0, doc, u"Host model", True, True, 1,
                  safe_str(getattr(doc, "PathName", u"")))]
    seen = {}
    try:
        links = list(FilteredElementCollector(doc).OfClass(RevitLinkInstance))
    except Exception:
        links = []
    unloaded = []
    for li in links:
        ld = None
        try:
            ld = li.GetLinkDocument()
        except Exception:
            ld = None
        if ld is None:
            # 'Structure.rvt : 2 : location B' -> 'Structure.rvt': a link that
            # is not loaded is listed once, not once per instance
            nm = elem_name(li)
            unloaded.append(nm.split(u" : ")[0].strip() or nm)
            continue
        key = safe_str(getattr(ld, "PathName", u"")) or safe_str(ld.Title)
        if key in seen:
            seen[key].instances += 1
            seen[key].link_ids.append(li.Id)
            continue
        label = safe_str(ld.Title).strip() or elem_name(li)
        src = Source(len(out), ld, label, False, True, 1,
                     safe_str(getattr(ld, "PathName", u"")))
        src.link_ids.append(li.Id)
        seen[key] = src
        out.append(src)
    for name in sorted(set(unloaded)):
        if any(s.label == name for s in out):
            continue
        out.append(Source(len(out), None, name, False, False, 0))
    return out


# -- facets for the filters (phase created, workset, design option) ---------
_P_PHASE_CREATED = bip_member("PHASE_CREATED")
_P_OPTION_SET = bip_member("OPTION_SET_ID")
MAIN_MODEL = u"Main Model"
NO_PHASE = u"(no phase)"
NOT_WORKSHARED = u"(not workshared)"


class FacetReader(object):
    """Phase created / workset / design option NAME of an element (cached)."""

    def __init__(self):
        self._cache = {}
        self._workshared = {}         # source index -> bool (asked once)

    def _is_workshared(self, src):
        hit = self._workshared.get(src.index)
        if hit is None:
            try:
                hit = bool(src.doc.IsWorkshared)
            except Exception:
                hit = False
            self._workshared[src.index] = hit
        return hit

    def _cached(self, key, fn):
        hit = self._cache.get(key)
        if hit is None:
            try:
                hit = fn()
            except Exception:
                hit = u""
            self._cache[key] = hit
        return hit

    def phase(self, src, elem):
        pid = None
        try:
            pid = getattr(elem, "CreatedPhaseId", None)
        except Exception:
            pid = None
        if pid is None and _P_PHASE_CREATED is not None:
            try:
                p = elem.get_Parameter(_P_PHASE_CREATED)
                pid = p.AsElementId() if p is not None else None
            except Exception:
                pid = None
        v = element_id_value(pid)
        if v < 0:
            return NO_PHASE
        return self._cached(("ph", src.index, v),
                            lambda: elem_name(src.doc.GetElement(pid))
                            or NO_PHASE)

    def workset(self, src, elem):
        if not self._is_workshared(src):
            return NOT_WORKSHARED
        try:
            wid = elem.WorksetId
        except Exception:
            return NOT_WORKSHARED
        k = getattr(wid, "IntegerValue", None)
        if k is None:
            k = safe_str(wid)

        def _name():
            ws = src.doc.GetWorksetTable().GetWorkset(wid)
            return safe_str(ws.Name)
        return self._cached(("ws", src.index, k), _name) or NOT_WORKSHARED

    def option(self, src, elem):
        try:
            do = getattr(elem, "DesignOption", None)
        except Exception:
            do = None
        if do is None:
            return MAIN_MODEL
        v = element_id_value(do.Id)

        def _name():
            opt = elem_name(do)
            st = _param_text(do, _P_OPTION_SET)
            return u"{0} : {1}".format(st, opt) if st else opt
        return self._cached(("do", src.index, v), _name) or MAIN_MODEL


# =============================================================================
# 4  UNITS
# =============================================================================
LENGTH_CHOICES = [(u"Meters", u"m", u"Metres (m)"),
                  (u"Millimeters", u"mm", u"Millimetres (mm)"),
                  (u"Centimeters", u"cm", u"Centimetres (cm)"),
                  (u"Feet", u"ft", u"Feet (ft)"),
                  (u"Inches", u"in", u"Inches (in)")]
AREA_CHOICES = [(u"SquareMeters", u"m²", u"Square metres (m²)"),
                (u"SquareMillimeters", u"mm²", u"Square millimetres (mm²)"),
                (u"SquareCentimeters", u"cm²", u"Square centimetres (cm²)"),
                (u"SquareFeet", u"ft²", u"Square feet (ft²)")]
VOLUME_CHOICES = [(u"CubicMeters", u"m³", u"Cubic metres (m³)"),
                  (u"Liters", u"L", u"Litres (L)"),
                  (u"CubicFeet", u"ft³", u"Cubic feet (ft³)")]
OTHER_UNIT_MODES = [(u"metric", u"Metric (SI)"),
                    (u"project", u"Project units")]
DECIMAL_CHOICES = [(0, u"0"), (1, u"1"), (2, u"2"), (3, u"3"), (4, u"4"),
                   (None, u"All (10 significant digits)")]
DECIMAL_DEFAULT_IDX = 2
_NO_SYMBOL_UNITS = (u"general", u"currency")

# SpecTypeId member -> (UnitTypeId member, symbol).  Resolved by API member
# name at run time; a member missing on this Revit is simply skipped, and a
# unit Revit rejects for the spec (UnitUtils.IsValidUnit) falls back to the
# project unit.
_METRIC_SPEC_UNITS = [
    ("PipeSize", "Millimeters", u"mm"), ("DuctSize", "Millimeters", u"mm"),
    ("CableTraySize", "Millimeters", u"mm"),
    ("ConduitSize", "Millimeters", u"mm"),
    ("BarDiameter", "Millimeters", u"mm"),
    ("WireDiameter", "Millimeters", u"mm"),
    ("PipeDimension", "Millimeters", u"mm"),
    ("PipeInsulationThickness", "Millimeters", u"mm"),
    ("DuctInsulationThickness", "Millimeters", u"mm"),
    ("DuctLiningThickness", "Millimeters", u"mm"),
    ("ReinforcementCover", "Millimeters", u"mm"),
    ("ReinforcementSpacing", "Millimeters", u"mm"),
    ("CrackWidth", "Millimeters", u"mm"),
    ("Displacement", "Millimeters", u"mm"),
    ("Angle", "Degrees", u"°"), ("RotationAngle", "Degrees", u"°"),
    ("HvacTemperature", "Celsius", u"°C"),
    ("PipingTemperature", "Celsius", u"°C"),
    ("ElectricalTemperature", "Celsius", u"°C"),
    ("AirFlow", "LitersPerSecond", u"L/s"), ("Flow", "LitersPerSecond", u"L/s"),
    ("HvacPressure", "Pascals", u"Pa"), ("PipingPressure", "Pascals", u"Pa"),
    ("HvacVelocity", "MetersPerSecond", u"m/s"),
    ("PipingVelocity", "MetersPerSecond", u"m/s"),
    ("Speed", "MetersPerSecond", u"m/s"),
    ("ElectricalPower", "Watts", u"W"), ("HvacPower", "Watts", u"W"),
    ("Wattage", "Watts", u"W"), ("HeatGain", "Watts", u"W"),
    ("CoolingLoad", "Watts", u"W"), ("HeatingLoad", "Watts", u"W"),
    ("ApparentPower", "VoltAmperes", u"VA"),
    ("Current", "Amperes", u"A"),
    ("ElectricalPotential", "Volts", u"V"),
    ("ElectricalFrequency", "Hertz", u"Hz"),
    ("Illuminance", "Lux", u"lx"), ("LuminousFlux", "Lumens", u"lm"),
    ("LuminousIntensity", "Candelas", u"cd"),
    ("Luminance", "CandelasPerSquareMeter", u"cd/m²"),
    ("ColorTemperature", "Kelvin", u"K"),
    ("Efficacy", "LumensPerWatt", u"lm/W"),
    ("Mass", "Kilograms", u"kg"), ("PipingMass", "Kilograms", u"kg"),
    ("Force", "Kilonewtons", u"kN"), ("Stress", "Megapascals", u"MPa"),
    ("MassDensity", "KilogramsPerCubicMeter", u"kg/m³"),
    ("Time", "Seconds", u"s"),
    # 1.5.0: every other measurable spec of the API (names checked against
    # the RevitAPI.xml of 2022, 2024, 2026 and 2027).  Without them these
    # values came out in the project's unit although Metric was chosen.
    ("DecimalSheetLength", "Millimeters", u"mm"),
    ("SheetLength", "Millimeters", u"mm"),
    ("SectionDimension", "Millimeters", u"mm"),
    ("SectionProperty", "Millimeters", u"mm"),
    ("ReinforcementLength", "Millimeters", u"mm"),
    ("HvacRoughness", "Millimeters", u"mm"),
    ("PipingRoughness", "Millimeters", u"mm"),
    ("CrossSection", "SquareMillimeters", u"mm²"),
    ("ReinforcementArea", "SquareCentimeters", u"cm²"),
    ("SectionArea", "SquareCentimeters", u"cm²"),
    ("SectionModulus", "CubicCentimeters", u"cm³"),
    ("MomentOfInertia", "CentimetersToTheFourthPower", u"cm⁴"),
    ("WarpingConstant", "CentimetersToTheSixthPower", u"cm⁶"),
    ("ReinforcementVolume", "CubicCentimeters", u"cm³"),
    ("ReinforcementAreaPerUnitLength", "SquareCentimetersPerMeter", u"cm²/m"),
    ("SurfaceAreaPerUnitLength", "SquareMetersPerMeter", u"m²/m"),
    ("PipingVolume", "Liters", u"L"),
    ("Rotation", "Degrees", u"°"), ("SiteAngle", "Degrees", u"°"),
    ("Slope", "Percentage", u"%"), ("HvacSlope", "Percentage", u"%"),
    ("PipingSlope", "Percentage", u"%"),
    ("DemandFactor", "Percentage", u"%"),
    ("HvacTemperatureDifference", "CelsiusInterval", u"Δ°C"),
    ("PipingTemperatureDifference", "CelsiusInterval", u"Δ°C"),
    ("ElectricalTemperatureDifference", "CelsiusInterval", u"Δ°C"),
    ("HvacFriction", "PascalsPerMeter", u"Pa/m"),
    ("PipingFriction", "PascalsPerMeter", u"Pa/m"),
    ("HvacDensity", "KilogramsPerCubicMeter", u"kg/m³"),
    ("PipingDensity", "KilogramsPerCubicMeter", u"kg/m³"),
    ("HvacViscosity", "Centipoises", u"cP"),
    ("PipingViscosity", "Centipoises", u"cP"),
    ("HvacMassPerTime", "KilogramsPerSecond", u"kg/s"),
    ("PipingMassPerTime", "KilogramsPerSecond", u"kg/s"),
    ("PipeMassPerUnitLength", "KilogramsPerMeter", u"kg/m"),
    ("MassPerUnitLength", "KilogramsPerMeter", u"kg/m"),
    ("MassPerUnitArea", "KilogramsPerSquareMeter", u"kg/m²"),
    ("HvacEnergy", "KilowattHours", u"kWh"),
    ("Energy", "Kilojoules", u"kJ"),
    ("ElectricalPowerDensity", "WattsPerSquareMeter", u"W/m²"),
    ("HvacPowerDensity", "WattsPerSquareMeter", u"W/m²"),
    ("ApparentPowerDensity", "VoltAmperesPerSquareMeter", u"VA/m²"),
    ("PowerPerLength", "WattsPerMeter", u"W/m"),
    ("CoolingLoadDividedByArea", "WattsPerSquareMeter", u"W/m²"),
    ("HeatingLoadDividedByArea", "WattsPerSquareMeter", u"W/m²"),
    ("CoolingLoadDividedByVolume", "WattsPerCubicMeter", u"W/m³"),
    ("HeatingLoadDividedByVolume", "WattsPerCubicMeter", u"W/m³"),
    ("AirFlowDensity", "LitersPerSecondSquareMeter", u"L/(s·m²)"),
    ("AirFlowDividedByVolume", "LitersPerSecondCubicMeter", u"L/(s·m³)"),
    ("AirFlowDividedByCoolingLoad", "LitersPerSecondKilowatt", u"L/(s·kW)"),
    ("AreaDividedByCoolingLoad", "SquareMetersPerKilowatt", u"m²/kW"),
    ("AreaDividedByHeatingLoad", "SquareMetersPerKilowatt", u"m²/kW"),
    ("ElectricalResistivity", "OhmMeters", u"Ω·m"),
    ("HeatTransferCoefficient", "WattsPerSquareMeterKelvin", u"W/(m²·K)"),
    ("ThermalConductivity", "WattsPerMeterKelvin", u"W/(m·K)"),
    ("ThermalResistance", "SquareMeterKelvinsPerWatt", u"m²·K/W"),
    ("ThermalMass", "KilojoulesPerKelvin", u"kJ/K"),
    ("ThermalExpansionCoefficient", "MicrometersPerMeterDegreeCelsius",
     u"µm/(m·°C)"),
    ("SpecificHeat", "JoulesPerKilogramDegreeCelsius", u"J/(kg·°C)"),
    ("SpecificHeatOfVaporization", "JoulesPerGram", u"J/g"),
    ("Weight", "Kilonewtons", u"kN"),
    ("UnitWeight", "KilonewtonsPerCubicMeter", u"kN/m³"),
    ("AreaForce", "KilonewtonsPerSquareMeter", u"kN/m²"),
    ("LinearForce", "KilonewtonsPerMeter", u"kN/m"),
    ("WeightPerUnitLength", "KilonewtonsPerMeter", u"kN/m"),
    ("Moment", "KilonewtonMeters", u"kN·m"),
    ("LinearMoment", "KilonewtonMetersPerMeter", u"kN·m/m"),
    ("Acceleration", "MetersPerSecondSquared", u"m/s²"),
    ("StructuralVelocity", "MetersPerSecond", u"m/s"),
    ("StructuralFrequency", "Hertz", u"Hz"),
    ("AngularSpeed", "RevolutionsPerMinute", u"rpm"),
    ("Pulsation", "RadiansPerSecond", u"rad/s"),
    ("Period", "Seconds", u"s"),
]


class UnitRule(object):
    """How the values of one spec are written: value = a + b * internal."""

    def __init__(self, unit_id, symbol, a=0.0, b=1.0, exact=True,
                 source=u"", label=u""):
        self.unit_id = unit_id
        self.symbol = symbol
        self.a = a
        self.b = b
        self.exact = exact          # False -> call ConvertFromInternalUnits
        self.source = source        # 'Metric', 'Chosen', 'Project', 'Raw'
        self.label = label          # spec label for the Method sheet

    def convert(self, raw):
        if self.unit_id is None:
            return raw
        if self.exact:
            return self.a + self.b * raw
        return UnitUtils.ConvertFromInternalUnits(raw, self.unit_id)

    def to_internal(self, value):
        if self.unit_id is None:
            return value
        return UnitUtils.ConvertToInternalUnits(value, self.unit_id)


def _affine(unit_id):
    """(a, b, exact) so that ConvertFromInternalUnits(x) = a + b * x."""
    try:
        f0 = UnitUtils.ConvertFromInternalUnits(0.0, unit_id)
        f1 = UnitUtils.ConvertFromInternalUnits(1.0, unit_id)
        f10 = UnitUtils.ConvertFromInternalUnits(10.0, unit_id)
        b = f1 - f0
        ok = abs((f0 + 10.0 * b) - f10) <= 1e-9 * max(1.0, abs(f10))
        return f0, b, ok
    except Exception:
        return 0.0, 1.0, False


class UnitPolicy(object):
    def __init__(self, host_doc, length_idx=0, area_idx=0, volume_idx=0,
                 other_mode=u"metric", decimals_idx=DECIMAL_DEFAULT_IDX):
        self.host_doc = host_doc
        if not (0 <= decimals_idx < len(DECIMAL_CHOICES)):
            decimals_idx = DECIMAL_DEFAULT_IDX
        self.decimals = DECIMAL_CHOICES[decimals_idx][0]
        self.length = LENGTH_CHOICES[length_idx if 0 <= length_idx < len(LENGTH_CHOICES) else 0]
        self.area = AREA_CHOICES[area_idx if 0 <= area_idx < len(AREA_CHOICES) else 0]
        self.volume = VOLUME_CHOICES[volume_idx if 0 <= volume_idx < len(VOLUME_CHOICES) else 0]
        self.other_mode = other_mode if other_mode in (u"metric", u"project") \
            else u"metric"
        self._cache = {}
        self._metric = {}
        for spec_name, unit_name, sym in _METRIC_SPEC_UNITS:
            spec = _spec_attr(spec_name)
            if spec is None:
                continue
            self._metric[_tid_base(spec)] = (unit_name, sym)
        dist = _spec_attr("Distance")
        self._distance_base = _tid_base(dist) if dist is not None else u"#"

    def describe(self):
        return u"Length {0} · Area {1} · Volume {2} · other values {3} · {4}".format(
            self.length[1], self.area[1], self.volume[1],
            u"metric (SI)" if self.other_mode == u"metric" else u"project units",
            self.decimals_text())

    def decimals_text(self):
        if self.decimals is None:
            return u"numbers to 10 significant digits"
        return u"numbers rounded to {0} decimal(s)".format(self.decimals)

    def _rule(self, unit_name, symbol, spec, source):
        uid = getattr(UnitTypeId, unit_name, None)
        if uid is None:
            return None
        try:
            if spec is not None and not UnitUtils.IsValidUnit(spec, uid):
                return None
        except Exception:
            pass
        a, b, exact = _affine(uid)
        return UnitRule(uid, symbol, a, b, exact, source)

    def _project_rule(self, spec):
        try:
            fo = self.host_doc.GetUnits().GetFormatOptions(spec)
            uid = fo.GetUnitTypeId()
        except Exception:
            return None
        sym = u""
        try:
            sid = fo.GetSymbolTypeId()
            if _tid(sid):
                sym = safe_str(LabelUtils.GetLabelForSymbol(sid))
        except Exception:
            sym = u""
        if _tid_short(uid) in _NO_SYMBOL_UNITS:
            sym = u""          # 'General' / 'Currency' are not units
        elif not sym:
            try:
                sym = safe_str(LabelUtils.GetLabelForUnit(uid))
            except Exception:
                sym = u""
        a, b, exact = _affine(uid)
        return UnitRule(uid, sym, a, b, exact, u"Project")

    def rule_for(self, spec):
        base = _tid_base(spec)
        hit = self._cache.get(base)
        if hit is not None:
            return hit
        rule = None
        measurable = False
        try:
            measurable = bool(UnitUtils.IsMeasurableSpec(spec))
        except Exception:
            measurable = False
        if measurable:
            if base == _LENGTH_BASE or base == self._distance_base:
                rule = self._rule(self.length[0], self.length[1], spec, u"Chosen")
            elif base == _AREA_BASE:
                rule = self._rule(self.area[0], self.area[1], spec, u"Chosen")
            elif base == _VOLUME_BASE:
                rule = self._rule(self.volume[0], self.volume[1], spec, u"Chosen")
            elif self.other_mode == u"metric" and base in self._metric:
                un, sym = self._metric[base]
                rule = self._rule(un, sym, spec, u"Metric")
            if rule is None:
                rule = self._project_rule(spec)
        if rule is None:
            rule = UnitRule(None, u"", 0.0, 1.0, True, u"Raw")
        try:
            rule.label = safe_str(LabelUtils.GetLabelForSpec(spec))
        except Exception:
            rule.label = base
        self._cache[base] = rule
        return rule

    def fixed(self, unit_name, symbol):
        """BOQ quantities: always m / m² / m³."""
        key = u"fixed:" + unit_name
        hit = self._cache.get(key)
        if hit is None:
            hit = self._rule(unit_name, symbol, None, u"BOQ") or \
                UnitRule(None, symbol, 0.0, 1.0, True, u"Raw")
            self._cache[key] = hit
        return hit

    def rules_used(self):
        return [(k, v) for k, v in sorted(self._cache.items())
                if not k.startswith(u"fixed:")]


_NUM_FMT = u"%.15g"         # every double with <= 15 digits round-trips
_SIG10_FMT = u"%.10g"       # 10 significant digits: strips conversion noise


def number_text(value, fmt=_NUM_FMT):
    """Number -> text for the sheet XML.  15 significant digits keep a value
    already rounded to its decimals intact (10 digits cut 123456789.46 to
    123456789.5); noise is removed where the value is made (number_value,
    RowReader.value), not here."""
    try:
        if isinstance(value, bool):
            return u"1" if value else u"0"
        if isinstance(value, _int_types):
            return safe_str(int(value))
        v = float(value)
        if v != v or v == _INF or v == _NINF:
            return None
        t = fmt % v
        if t in (u"-0", u"-0.0"):
            t = u"0"
        return t
    except Exception:
        return None


def number_value(value):
    """Float with 10 significant digits (conversion noise removed)."""
    t = number_text(value, _SIG10_FMT)
    if t is None:
        return None
    try:
        return float(t)
    except Exception:
        return None


# =============================================================================
# 5  PARAMETER CATALOGUE
# =============================================================================
ORIGIN_BUILTIN = u"Built-in"
ORIGIN_SHARED = u"Shared"
ORIGIN_PROJECT = u"Project"
ORIGIN_FAMILY = u"Family"
ORIGIN_ELEMENT = u"Element data"      # API properties, not parameters

_GROUP_LABELS = {}


def _group_label(definition):
    try:
        gid = definition.GetGroupTypeId()
    except Exception:
        return u"Other"
    t = _tid(gid)
    if not t:
        return u"Other"
    hit = _GROUP_LABELS.get(t)
    if hit is None:
        try:
            hit = safe_str(LabelUtils.GetLabelForGroup(gid)) or u"Other"
        except Exception:
            hit = u"Other"
        _GROUP_LABELS[t] = hit
    return hit


_ST_STRING = StorageType.String
_ST_DOUBLE = StorageType.Double
_ST_INTEGER = StorageType.Integer
_ST_ELEMENTID = StorageType.ElementId


def _storage_name(st):
    for n in ("String", "Double", "Integer", "ElementId"):
        if st == getattr(StorageType, n, None):
            return n
    return u"None"


class PCol(object):
    """One parameter column: identity, how it is read, how it is written."""

    def __init__(self, key, name, origin, bip=None, guid=None, storage=None,
                 spec=None):
        self.key = key
        self.name = name
        self.origin = origin
        self.bip = bip
        self.guid = guid
        self.storage = storage
        self.storage_name = _storage_name(storage)
        self.spec = spec
        self.spec_base = _tid_base(spec)
        self.is_yesno = bool(_YESNO_BASE) and self.spec_base == _YESNO_BASE
        if not self.is_yesno and u"bool" in self.spec_base:
            self.is_yesno = True
        self.group = u"Other"
        self.read_only = True
        self.bip_name = safe_str(bip) if bip is not None else u""
        self.guid_text = safe_str(guid) if guid is not None else u""
        # integer display texts are asked once per value only for built-in
        # and shared parameters (enumerations, workset names)
        self.same_texts = bip is not None or guid is not None
        self.suffix = u""             # ' [Type]' / ' [2]' of a derived column

    def ident(self):
        if self.bip is not None:
            return self.bip_name
        if self.guid is not None:
            return self.guid_text
        return u""


CATALOGUE = {}          # key -> PCol (shared by every category)

# Built-in parameters that repeat ElementID / Category / Family / Type: left
# out of "All parameters" (still in the picker).
IDENTITY_DUP_BIPS = [
    "ELEM_CATEGORY_PARAM", "ELEM_CATEGORY_PARAM_MT", "ELEM_FAMILY_PARAM",
    "ELEM_TYPE_PARAM", "ELEM_FAMILY_AND_TYPE_PARAM", "SYMBOL_ID_PARAM",
    "SYMBOL_NAME_PARAM", "SYMBOL_FAMILY_NAME_PARAM",
    "SYMBOL_FAMILY_AND_TYPE_NAMES_PARAM", "ALL_MODEL_TYPE_NAME",
    "ALL_MODEL_FAMILY_NAME"]
IDENTITY_DUP_KEYS = set(u"B:{0}".format(bip_int(b)) for b in
                        [bip_member(n) for n in IDENTITY_DUP_BIPS]
                        if b is not None)


KEY_SEP = u"\x1f"
KEY_TYPE = KEY_SEP + u"type"          # the type's value beside the instance's
KEY_DUP = KEY_SEP + u"dup"            # a second parameter of one identity
# Built-in parameters every element AND every type carries, each about
# itself (its workset, its last editor): no '[Type]' column for them.
_NO_TWIN_BIPS = set(bip_int(b) for b in
                    [bip_member(n) for n in ("ELEM_PARTITION_PARAM", "EDITED_BY",
                                             "DESIGN_OPTION_ID")]
                    if b is not None)


def _value_kind(p, spec):
    """What a name-keyed parameter holds.  Two families may both have a
    'Width': one a Length, the other a Number - different columns, because
    one unit rule cannot serve both."""
    st = p.StorageType
    if st == _ST_DOUBLE:
        return _tid_base(spec) or u"Double"
    if st == _ST_INTEGER and u"bool" in _tid_base(spec):
        return u"YesNo"
    return _storage_name(st)


def legacy_key(key):
    """'N:<name>' of a family / project key: the form up to 1.4.4, still
    found in saved settings and presets.  Other keys: unchanged."""
    if key[:2] in (u"N:", u"P:"):
        return u"N:" + key[2:].split(KEY_SEP)[0]
    return key


def resolve_keys(keys, available):
    """Saved keys -> keys of *available* (dict or set), in order; a key of
    1.4.4 or older stands for every parameter with that name."""
    out = []
    seen = set()
    by_old = None
    for k in keys:
        if k in available:
            hits = [k]
        elif k.startswith(u"N:") and KEY_SEP not in k:
            if by_old is None:
                by_old = {}
                for a in available:
                    if a[:2] in (u"N:", u"P:") and KEY_TYPE not in a and \
                            KEY_DUP not in a:
                        by_old.setdefault(legacy_key(a), []).append(a)
            hits = sorted(by_old.get(k, []))
        else:
            hits = []
        for h in hits:
            if h not in seen:
                seen.add(h)
                out.append(h)
    return out


def _param_id(p):
    try:
        return element_id_value(p.Id)
    except Exception:
        return -1


def register_param(p, src):
    """PCol of a parameter, from its own definition (built-in id, GUID, or
    name + kind of value); registered in the catalogue.  None: no name."""
    d = p.Definition
    if d is None:
        return None
    name = safe_str(d.Name).strip()
    if not name:
        return None
    bip = guid = None
    try:
        if isinstance(d, InternalDefinition):
            b = d.BuiltInParameter
            bi = bip_int(b)
            if bi is not None and bi != -1:
                bip = b
    except Exception:
        bip = None
    if bip is None:
        try:
            if p.IsShared:
                guid = p.GUID
        except Exception:
            guid = None
    spec = None
    try:
        spec = d.GetDataType()
    except Exception:
        spec = None
    if bip is not None:
        key, origin = u"B:{0}".format(bip_int(bip)), ORIGIN_BUILTIN
    elif guid is not None:
        key, origin = u"S:" + safe_str(guid).lower(), ORIGIN_SHARED
    else:
        project = src.is_project_param(name, _param_id(p))
        origin = ORIGIN_PROJECT if project else ORIGIN_FAMILY
        key = (u"P:" if project else u"N:") + name + KEY_SEP + \
            _value_kind(p, spec)
    col = CATALOGUE.get(key)
    if col is None:
        col = PCol(key, name, origin, bip, guid, p.StorageType, spec)
        col.group = _group_label(d)
        CATALOGUE[key] = col
    return col


def note_writable(p, col):
    if col.read_only:
        try:
            if not p.IsReadOnly:
                col.read_only = False
        except Exception:
            pass


def param_col(p, src):
    """register_param once per Parameter.Id and document: a parameter's
    definition does not change, and asking it for every element costs four
    API calls a parameter."""
    pid = _param_id(p)
    if pid == -1:
        return register_param(p, src)
    try:
        return src.param_cols[pid]
    except KeyError:
        col = register_param(p, src)
        src.param_cols[pid] = col
        return col


def derived_col(base, tail, suffix, is_type):
    """A second column beside *base* ('Width [Type]', 'Width [2]')."""
    key = base.key + tail
    col = CATALOGUE.get(key)
    if col is None:
        col = PCol(key, base.name, base.origin, base.bip, base.guid,
                   base.storage, base.spec)
        col.group = base.group
        col.suffix = base.suffix + suffix
        CATALOGUE[key] = col
    return col


class CategoryParams(object):
    """Parameters found on one category: key -> [on instance, on type]."""

    def __init__(self):
        self.kinds = {}
        self.order = []

    def add(self, col, is_type):
        k = self.kinds.get(col.key)
        if k is None:
            k = [False, False]
            self.kinds[col.key] = k
            self.order.append(col.key)
        if is_type:
            k[1] = True
        else:
            k[0] = True

    def kind_text(self, key):
        k = self.kinds.get(key, [False, False])
        if k[0] and k[1]:
            return u"Instance+Type"
        return u"Type" if k[1] else u"Instance"

    def default_keys(self):
        """Properties-palette-like order: group, then name."""
        def sk(key):
            c = CATALOGUE[key]
            if c.origin == ORIGIN_ELEMENT:       # after the parameters, as
                return (1, u"%02d" % self.order.index(key), u"", key)  # read
            return (0, c.group.lower(), c.name.lower(), key)
        return sorted(self.order, key=sk)


def type_key(src, elem):
    try:
        tid = elem.GetTypeId()
    except Exception:
        return (src.index, -1), None
    v = element_id_value(tid)
    return (src.index, v), tid


DISCOVER_SPREAD = 24     # elements per type looked at besides the new counts


def discover_category(cat_info, sources, progress=None, cancelled=None):
    """Parameters of a category for the picker: per type the first element,
    every element with a new parameter COUNT, and a spread of others; plus
    the type itself.  (The export does not depend on this list: it reads
    every parameter of every element, see RowReader.)
    Returns None when *cancelled* - a half-read list is never kept."""
    cp = CategoryParams()
    groups = {}
    for src_idx, elem in cat_info.items:
        k, _ = type_key(sources[src_idx], elem)
        if k[1] <= 0:                 # no type: one group per element class
            k = (k[0], type(elem).__name__)
        groups.setdefault(k, []).append(elem)
    done = 0
    total = len(cat_info.items)

    def scan(owner, src, is_type, pset=None):
        try:
            for p in (owner.Parameters if pset is None else pset):
                try:
                    col = param_col(p, src)
                    if col is not None:
                        cp.add(col, is_type)
                except Exception:
                    continue
        except Exception:
            pass
    for (src_idx, tv), elems in groups.items():
        src = sources[src_idx]
        seen_counts = set()
        step = max(1, len(elems) // DISCOVER_SPREAD)
        for i, e in enumerate(elems):
            done += 1
            # progress before any skip: most elements are skipped, and the
            # window must keep painting while a large category is read
            if (done & 1023) == 0:
                if progress is not None:
                    progress(done, total)
                if cancelled is not None and cancelled():
                    return None
            try:
                pset = e.Parameters
                try:
                    n = pset.Size
                except AttributeError:
                    n = len(list(pset))
            except Exception:
                continue
            if n in seen_counts and i % step:
                continue
            seen_counts.add(n)
            scan(e, src, False, pset)
        if isinstance(tv, _int_types):
            try:
                te = src.doc.GetElement(elems[0].GetTypeId())
            except Exception:
                te = None
            if te is not None:
                scan(te, src, True)
    if progress is not None:
        progress(total, total)
    return cp


# =============================================================================
# 6  ELEMENT COLLECTION AND FILTERS
# =============================================================================
SCOPE_MODEL = u"model"
SCOPE_VIEW = u"view"
SCOPE_SELECTION = u"selection"


class CategoryInfo(object):
    def __init__(self, name, group, cat_id, subcategory=False):
        self.name = name
        self.group = group
        self.cat_id = cat_id          # int (built-in categories: negative)
        self.items = []               # [(source index, element)]
        self.facets = None            # [(phase, workset, option)] parallel
        self.center_line = is_center_line_name(name)
        self.np_reason = None         # why the category is non-physical
        if group in (u"Model", u"Other"):
            self.np_reason = non_physical_reason(name, cat_id,
                                                 self.center_line,
                                                 subcategory)
            if self.np_reason:
                self.group = GROUP_NON_PHYSICAL
        self.params = None            # CategoryParams (lazy)

    def count(self):
        return len(self.items)


class Collection(object):
    """Elements per category over the chosen sources and scope."""

    def __init__(self, sources):
        self.sources = sources
        self.cats = {}                # shown name -> CategoryInfo
        self._by_id = {}              # (source index, category id) -> info
        self._infos = {}              # (name, class of category) -> info
        self.scanned = 0
        self.skipped_internal = 0
        self.no_category = {}         # element class -> count
        self.errors = []              # collectors that stopped early
        self.notes = []

    def _add(self, src_idx, elem):
        self.scanned += 1
        try:
            cat = elem.Category
        except Exception:
            cat = None
        if cat is None:
            n = type(elem).__name__
            self.no_category[n] = self.no_category.get(n, 0) + 1
            return
        # name, kind and parent are asked once per category, not per element
        try:
            key = (src_idx, element_id_value(cat.Id))
        except Exception:
            key = None
        try:
            ci = self._by_id[key]
        except KeyError:
            ci = self._info(cat)
            if key is not None and key[1] != -1:
                self._by_id[key] = ci
        if ci is None:
            self.skipped_internal += 1
            return
        ci.items.append((src_idx, elem))

    def _info(self, cat):
        """CategoryInfo of a category; None = internal (or nameless)."""
        if is_internal_category(cat):
            return None
        name = safe_str(cat.Name).strip()
        if not name:
            return None
        # model / detail lines and sketches report their LINE STYLE (a
        # subcategory of Lines) as category: '<Stair/Ramp Sketch: Run>'
        sub = False
        try:
            sub = cat.Parent is not None
        except Exception:
            sub = False
        cid = element_id_value(cat.Id)
        # a line style or CAD import named like a real category ('Pipes')
        # is another category: it must not be mixed with it
        cls = 1 if sub else (2 if cid > 0 else 0)
        ci = self._infos.get((name, cls))
        if ci is None:
            ci = CategoryInfo(name, category_group(cat), cid, sub)
            self._infos[(name, cls)] = ci
        return ci

    def finish(self):
        """Names shown in the list and on the sheets: the real category
        keeps its name, whatever the order the elements came in."""
        self.cats = {}
        for (name, cls), ci in sorted(self._infos.items(),
                                      key=lambda kv: (kv[0][1], kv[0][0])):
            if not ci.items:
                continue
            shown = name
            if shown in self.cats:
                shown = u"{0} ({1})".format(name, u"line style" if cls == 1
                                            else u"CAD import")
            ci.name = shown
            self.cats[shown] = ci
        return self

    def names(self):
        return sorted(self.cats.keys(), key=lambda s: s.lower())


def _each(coll, fec, label):
    """Elements of a collector.  An error while it runs is recorded (Checks:
    FAIL), not raised: what was read before it is still exported."""
    try:
        for e in fec:
            yield e
    except Exception as ex:
        txt = u"{0}: reading the elements stopped early ({1})".format(
            label, safe_error_msg(ex))
        coll.errors.append(txt)
        log_console(u"[WARN] " + txt)


def collect(sources, src_indices, scope, sel_ids=None, progress=None,
            cancelled=None):
    """One collector pass per document (see _collect)."""
    return _collect(sources, src_indices, scope, sel_ids, progress,
                    cancelled).finish()


def _collect(sources, src_indices, scope, sel_ids, progress, cancelled):
    coll = Collection(sources)
    tick = [time.time()]
    host = sources[0].doc if sources else None
    view = None
    if scope == SCOPE_VIEW and host is not None:
        try:
            view = host.ActiveView
        except Exception:
            view = None
    for si in src_indices:
        src = sources[si]
        if not src.loaded or src.doc is None:
            continue
        d = src.doc
        if not src.is_host and view is not None:
            if link_view_supported() and src.link_ids:
                ok = True
                seen = set()
                for lid in src.link_ids:
                    try:
                        fec = FilteredElementCollector(host, view.Id, lid) \
                            .WhereElementIsNotElementType()
                    except Exception as ex:
                        coll.notes.append(
                            u"{0}: elements visible in the view could not be "
                            u"collected ({1}); the whole linked model was "
                            u"exported.".format(src.label, safe_error_msg(ex)))
                        ok = False
                        break
                    for e in _each(coll, fec, src.label):
                        v = element_id_value(e.Id)
                        if v in seen:
                            continue
                        seen.add(v)
                        coll._add(si, e)
                        if progress is not None and (coll.scanned & 1023) == 0:
                            now = time.time()
                            if now - tick[0] > 0.15:
                                tick[0] = now
                                progress(coll.scanned, src.label)
                                if cancelled is not None and cancelled():
                                    return coll
                if ok:
                    coll.notes.append(u"{0}: elements visible in '{1}'.".format(
                        src.label, elem_name(view)))
                    continue
                for ci in coll._infos.values():
                    ci.items = [it for it in ci.items if it[0] != si]
                coll.scanned -= len(seen)
            else:
                coll.notes.append(u"{0}: whole linked model (elements of a link "
                                  u"visible in a view need Revit 2024 or later)."
                                  .format(src.label))
        elif not src.is_host and scope == SCOPE_SELECTION:
            coll.notes.append(u"{0}: whole linked model (a selection applies to "
                              u"the host model).".format(src.label))
        if src.is_host and scope == SCOPE_SELECTION:
            seen = set()
            for eid in (sel_ids or []):
                v = element_id_value(eid)
                if v in seen:
                    continue
                seen.add(v)
                try:
                    e = d.GetElement(eid)
                except Exception:
                    e = None
                if e is None or isinstance(e, ElementType):
                    continue
                coll._add(si, e)
            continue
        try:
            if src.is_host and scope == SCOPE_VIEW and d.ActiveView is not None:
                fec = FilteredElementCollector(d, d.ActiveView.Id)
            else:
                fec = FilteredElementCollector(d)
            fec = fec.WhereElementIsNotElementType()
        except Exception as ex:
            # e.g. a view type the collector rejects: say so on the
            # Method sheet instead of exporting nothing without a word
            log_console(u"[WARN] Collector failed for {0}: {1}".format(
                src.label, safe_error_msg(ex)))
            coll.notes.append(u"{0}: elements could not be collected ({1}); "
                              u"nothing exported from it.".format(
                                  src.label, safe_error_msg(ex)))
            coll.errors.append(coll.notes[-1])
            continue
        for e in _each(coll, fec, src.label):
            coll._add(si, e)
            if progress is not None and (coll.scanned & 1023) == 0:
                now = time.time()
                if now - tick[0] > 0.15:
                    tick[0] = now
                    progress(coll.scanned, src.label)
                    if cancelled is not None and cancelled():
                        return coll
    return coll


def link_view_supported():
    """FilteredElementCollector(host, viewId, linkId) exists from Revit 2024."""
    return ENV.revit_version >= 2024


FACET_NAMES = [u"Phase created", u"Workset", u"Design option"]


def ensure_facets(coll, progress=None):
    reader = FacetReader()
    n = 0
    for ci in coll.cats.values():
        if ci.facets is not None:
            continue
        out = []
        for src_idx, e in ci.items:
            src = coll.sources[src_idx]
            out.append((reader.phase(src, e), reader.workset(src, e),
                        reader.option(src, e)))
            n += 1
            if progress is not None and (n & 1023) == 0:
                progress(n)
        ci.facets = out


def facet_values(coll):
    """[{value: count}] per facet over every collected element."""
    out = [{}, {}, {}]
    for ci in coll.cats.values():
        for f in (ci.facets or []):
            for i in range(3):
                out[i][f[i]] = out[i].get(f[i], 0) + 1
    return out


def filtered_items(ci, filters):
    """Items of a category passing the facet filters (None = no filter)."""
    if not filters or all(f is None for f in filters) or ci.facets is None:
        return list(ci.items)
    out = []
    for item, fac in zip(ci.items, ci.facets):
        ok = True
        for i in range(3):
            allowed = filters[i]
            if allowed is not None and fac[i] not in allowed:
                ok = False
                break
        if ok:
            out.append(item)
    return out


def filtered_count(ci, filters):
    """len(filtered_items(ci, filters)) without building the list (the
    window counts every category on every refresh)."""
    if not filters or all(f is None for f in filters) or ci.facets is None:
        return len(ci.items)
    active = [(i, f) for i, f in enumerate(filters) if f is not None]
    n = 0
    for fac in ci.facets:
        for i, allowed in active:
            if fac[i] not in allowed:
                break
        else:
            n += 1
    return n


# =============================================================================
# 7  VALUE READING
# =============================================================================
_P_IFC_AS = bip_member("IFC_EXPORT_ELEMENT_AS")             # instance
_P_IFC_TYPE_AS = bip_member("IFC_EXPORT_ELEMENT_TYPE_AS")   # type
_P_BASE_OFFSET = bip_member("WALL_BASE_OFFSET")
_P_FREE_HOST = bip_member("INSTANCE_FREE_HOST_PARAM")
_P_MARK = bip_member("ALL_MODEL_MARK")
_P_ROOM_NUMBER = bip_member("ROOM_NUMBER")
_P_ROOM_NAME = bip_member("ROOM_NAME")
_P_SIZE = bip_member("RBS_CALCULATED_SIZE")
_QTY_BIPS = {
    u"length": [bip_member(n) for n in (
        "CURVE_ELEM_LENGTH", "FABRICATION_PART_LENGTH",
        "RBS_CABLETRAYCONDUITRUN_LENGTH_PARAM", "CONTINUOUSRAIL_LENGTH_PARAM",
        "DPART_LENGTH_COMPUTED", "INSTANCE_LENGTH_PARAM")],
    u"area": [bip_member(n) for n in (
        "HOST_AREA_COMPUTED", "ROOM_AREA", "RBS_CURVE_SURFACE_AREA",
        "DPART_AREA_COMPUTED")],
    u"volume": [bip_member(n) for n in (
        "HOST_VOLUME_COMPUTED", "ROOM_VOLUME", "DPART_VOLUME_COMPUTED")],
}
for _k in list(_QTY_BIPS.keys()):
    _QTY_BIPS[_k] = [(b, bip_int(b)) for b in _QTY_BIPS[_k] if b is not None]
_QTY_INTS = set(n for _v in _QTY_BIPS.values() for _b, n in _v)

IFC_CATEGORY_MAP = {
    u"Cable Trays": u"IfcCableCarrierSegment",
    u"Cable Tray Fittings": u"IfcCableCarrierFitting",
    u"Conduits": u"IfcCableCarrierSegment",
    u"Conduit Fittings": u"IfcCableCarrierFitting",
    u"Ducts": u"IfcDuctSegment", u"Duct Fittings": u"IfcDuctFitting",
    u"Duct Accessories": u"IfcDamper", u"Flex Ducts": u"IfcDuctSegment",
    u"Pipes": u"IfcPipeSegment", u"Pipe Fittings": u"IfcPipeFitting",
    u"Pipe Accessories": u"IfcValve", u"Flex Pipes": u"IfcPipeSegment",
    u"Electrical Equipment": u"IfcElectricDistributionBoard",
    u"Electrical Fixtures": u"IfcElectricAppliance",
    u"Lighting Fixtures": u"IfcLightFixture",
    u"Lighting Devices": u"IfcSwitchingDevice",
    u"Fire Alarm Devices": u"IfcAlarm",
    u"Data Devices": u"IfcCommunicationsAppliance",
    u"Communication Devices": u"IfcCommunicationsAppliance",
    u"Security Devices": u"IfcSensor",
    u"Nurse Call Devices": u"IfcCommunicationsAppliance",
    u"Telephone Devices": u"IfcCommunicationsAppliance",
    u"Mechanical Equipment": u"IfcUnitaryEquipment",
    u"Plumbing Fixtures": u"IfcSanitaryTerminal",
    u"Sprinklers": u"IfcFireSuppressionTerminal",
    u"Air Terminals": u"IfcAirTerminal",
    u"Walls": u"IfcWall", u"Floors": u"IfcSlab", u"Ceilings": u"IfcCovering",
    u"Roofs": u"IfcRoof", u"Doors": u"IfcDoor", u"Windows": u"IfcWindow",
    u"Stairs": u"IfcStair", u"Railings": u"IfcRailing", u"Ramps": u"IfcRamp",
    u"Columns": u"IfcColumn", u"Structural Columns": u"IfcColumn",
    u"Structural Framing": u"IfcBeam",
    u"Structural Foundations": u"IfcFooting",
    u"Curtain Panels": u"IfcPlate",
    u"Curtain Wall Mullions": u"IfcMember",
    u"Furniture": u"IfcFurniture", u"Casework": u"IfcFurniture",
    u"Generic Models": u"IfcBuildingElementProxy",
    u"Specialty Equipment": u"IfcBuildingElementProxy",
    u"Rooms": u"IfcSpace", u"Areas": u"IfcSpatialZone",
    u"Levels": u"IfcBuildingStorey", u"Grids": u"IfcGrid",
    u"Parking": u"IfcBuildingElementProxy", u"Site": u"IfcSite",
    u"Topography": u"IfcSite",
}


# the same map by built-in category id, so it works in every language
_IFC_BICS = {
    "OST_CableTray": u"Cable Trays", "OST_Conduit": u"Conduits",
    "OST_CableTrayFitting": u"Cable Tray Fittings",
    "OST_ConduitFitting": u"Conduit Fittings",
    "OST_DuctCurves": u"Ducts", "OST_DuctFitting": u"Duct Fittings",
    "OST_DuctAccessory": u"Duct Accessories",
    "OST_FlexDuctCurves": u"Flex Ducts", "OST_PipeCurves": u"Pipes",
    "OST_PipeFitting": u"Pipe Fittings",
    "OST_PipeAccessory": u"Pipe Accessories",
    "OST_FlexPipeCurves": u"Flex Pipes",
    "OST_ElectricalEquipment": u"Electrical Equipment",
    "OST_ElectricalFixtures": u"Electrical Fixtures",
    "OST_LightingFixtures": u"Lighting Fixtures",
    "OST_LightingDevices": u"Lighting Devices",
    "OST_FireAlarmDevices": u"Fire Alarm Devices",
    "OST_DataDevices": u"Data Devices",
    "OST_CommunicationDevices": u"Communication Devices",
    "OST_SecurityDevices": u"Security Devices",
    "OST_NurseCallDevices": u"Nurse Call Devices",
    "OST_TelephoneDevices": u"Telephone Devices",
    "OST_MechanicalEquipment": u"Mechanical Equipment",
    "OST_PlumbingFixtures": u"Plumbing Fixtures",
    "OST_Sprinklers": u"Sprinklers", "OST_DuctTerminal": u"Air Terminals",
    "OST_Walls": u"Walls", "OST_Floors": u"Floors",
    "OST_Ceilings": u"Ceilings", "OST_Roofs": u"Roofs",
    "OST_Doors": u"Doors", "OST_Windows": u"Windows",
    "OST_Stairs": u"Stairs", "OST_StairsRailing": u"Railings",
    "OST_Ramps": u"Ramps", "OST_Columns": u"Columns",
    "OST_StructuralColumns": u"Structural Columns",
    "OST_StructuralFraming": u"Structural Framing",
    "OST_StructuralFoundation": u"Structural Foundations",
    "OST_CurtainWallPanels": u"Curtain Panels",
    "OST_CurtainWallMullions": u"Curtain Wall Mullions",
    "OST_Furniture": u"Furniture", "OST_Casework": u"Casework",
    "OST_GenericModel": u"Generic Models",
    "OST_SpecialityEquipment": u"Specialty Equipment",
    "OST_Rooms": u"Rooms", "OST_Areas": u"Areas", "OST_Levels": u"Levels",
    "OST_Grids": u"Grids", "OST_Parking": u"Parking", "OST_Site": u"Site",
    "OST_Topography": u"Topography"}
IFC_ID_MAP = {}
for _n, _c in _IFC_BICS.items():
    for _i in _bic_ids([_n]):
        IFC_ID_MAP[_i] = IFC_CATEGORY_MAP[_c]


class ExportLog(object):
    MAX_ROWS = 5000

    def __init__(self):
        self.rows = []
        self.total = 0
        self.lines = []

    def problem(self, category, eid_text, parameter, text):
        self.total += 1
        if len(self.rows) < self.MAX_ROWS:
            self.rows.append((category, eid_text, parameter, text))

    def info(self, text):
        stamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.lines.append(u"{0}  {1}".format(stamp, safe_str(text)))
        log_console(text)


class UnitCheck(object):
    """Written value converted back to internal units vs the raw value."""
    SAMPLE_PER_COLUMN = 50

    def __init__(self):
        self.compared = 0
        self.mismatches = []
        self._seen = {}

    def want(self, key):
        n = self._seen.get(key, 0)
        if n >= self.SAMPLE_PER_COLUMN:
            return False
        self._seen[key] = n + 1
        return True

    def check(self, label, rule, raw, written, half=0.0):
        """*half*: half a step of the last written decimal (rounding)."""
        try:
            back = rule.to_internal(float(written))
        except Exception:
            return
        self.compared += 1
        tol = 2e-9 * max(abs(raw), 1e-9) + 1e-12
        if half and rule.b:
            tol += half / abs(rule.b) * 1.000001
        if abs(back - raw) > tol and len(self.mismatches) < 200:
            self.mismatches.append((label, raw, written, back))


class RowData(object):
    __slots__ = ("src", "eid", "eid_text", "family", "type", "ifc", "qty",
                 "size", "values", "elem", "type_id")

    def __init__(self):
        self.elem = None              # the element (Type Catalogue sample)
        self.type_id = -1
        self.src = 0
        self.eid = 0
        self.eid_text = u""
        self.family = u""
        self.type = u""
        self.ifc = u""
        self.qty = (None, None, None)
        self.size = u""
        self.values = []


QTY_SAMPLE = 25          # elements measured before a quantity is judged slow
QTY_SLOW_MS = 20.0       # ms per element: a kind the BOQ unit does not use
AUDIT_MAX = 3000         # elements re-read through a second API path


def _grouped_int(text, value):
    """'1,234' / '1 234' / "1'234" shown for the integer 1234?"""
    t = re.sub(u"[\\s.,'’\u00a0\u202f]", u"", text)
    return t == safe_str(value)


class ColumnGrid(object):
    """The parameter columns of one category, added as parameters are met
    while the elements are read - so there is no list to be missing from.

    *wanted*: None = every parameter, else the picked keys.  *skip*: keys
    never exported (the ones that repeat Family, Type...)."""

    def __init__(self, wanted=None, skip=()):
        self.wanted = None if wanted is None else set(wanted)
        self.skip = skip
        self.cols = []
        self.pos = {}                 # key -> position
        self.cp = CategoryParams()    # kinds (instance / type)
        self._ids = {}                # (source, is type) -> {id: position}
        self._pids = {}               # position -> parameter ids seen
        self.multi = set()            # positions fed by several ids
        self._twin = {}               # position -> position of '[Type]'
        self._dup = {}
        self.twin_used = set()        # '[Type]' that differ somewhere

    def ids(self, src, is_type):
        return self._ids.setdefault((src.index, is_type), {})

    def _add(self, col, is_type):
        self.cp.add(col, is_type)
        i = self.pos.get(col.key)
        if i is None:
            i = len(self.cols)
            self.cols.append(col)
            self.pos[col.key] = i
        return i

    def place(self, p, src, is_type, cache, pid):
        """Position of a parameter met for the first time; -1 = left out."""
        col = param_col(p, src)
        if col is None or col.key in self.skip or (
                self.wanted is not None and col.key not in self.wanted and
                legacy_key(col.key) not in self.wanted):
            i = -1
        else:
            i = self._add(col, is_type)
            seen = self._pids.setdefault((i, src.index), set())
            seen.add(pid)
            if len(seen) > 1 or pid == -1:
                self.multi.add(i)
        if pid != -1:
            cache[pid] = i
        return i

    def twin(self, i):
        """Position of the '[Type]' column beside instance column *i*."""
        j = self._twin.get(i)
        if j is None:
            col = self.cols[i]
            if col.bip is not None and bip_int(col.bip) in _NO_TWIN_BIPS:
                j = -1
            else:
                j = self._add(derived_col(col, KEY_TYPE, u" [Type]", True), True)
            self._twin[i] = j
        return j

    def dup(self, i, is_type, cache, pid):
        """Position for a second parameter with the identity of *i* on the
        same element (two parameters named alike).  The id keeps that column
        from now on: Revit lists parameters in no fixed order, and the two
        must not change places from one element to the next."""
        j = self._dup.get(i)
        if j is None:
            c = self.cols[i]
            nth = c.key.count(KEY_DUP) + 2
            j = self._add(derived_col(c, KEY_DUP, u" [{0}]".format(nth),
                                      False), is_type)
            self.cols[j].suffix = u" [{0}]".format(nth)
            self._dup[i] = j
            self.multi.add(j)
        if pid != -1:
            cache[pid] = j
        return j

    def same_identity(self, key):
        """Positions of a key and of its '[2]', '[3]'... columns."""
        out = []
        i = self.pos.get(key)
        while i is not None and i not in out:
            out.append(i)
            i = self._dup.get(i)
        return out

    def element_col(self, key, name, storage, spec):
        k = u"E:" + key
        col = CATALOGUE.get(k)
        if col is None:
            col = PCol(k, name, ORIGIN_ELEMENT, None, None, storage, spec)
            col.group = ORIGIN_ELEMENT
            CATALOGUE[k] = col
        return self._add(col, False)

    def unused(self):
        """Keys of '[Type]' columns that never differ from the instance."""
        return set(self.cols[j].key for j in self._twin.values()
                   if j >= 0 and j not in self.twin_used)


class ElementData(object):
    """What the API knows of an element beside its parameters: unique id,
    place, level, host, group, assembly, room, space, parent component."""

    def __init__(self, sources):
        self.sources = sources
        self._names = {}
        self._last_phase = {}

    COLUMNS = [("UniqueId", u"UniqueId", _ST_STRING),
               ("Level", u"Associated Level", _ST_STRING),
               ("Host", u"Host Element", _ST_STRING),
               ("HostId", u"Host ElementID", _ST_STRING),
               ("Room", u"In Room", _ST_STRING),
               ("Space", u"In Space", _ST_STRING),
               ("Group", u"In Group", _ST_STRING),
               ("Assembly", u"In Assembly", _ST_STRING),
               ("ParentId", u"Parent Component ElementID", _ST_STRING),
               ("X", u"Location X", _ST_DOUBLE),
               ("Y", u"Location Y", _ST_DOUBLE),
               ("Z", u"Location Z", _ST_DOUBLE),
               ("EndX", u"End X", _ST_DOUBLE),
               ("EndY", u"End Y", _ST_DOUBLE),
               ("EndZ", u"End Z", _ST_DOUBLE)]

    def _name(self, src, eid):
        v = element_id_value(eid)
        if v == -1:
            return None
        key = (src.index, v)
        try:
            return self._names[key]
        except KeyError:
            try:
                n = elem_name(src.doc.GetElement(eid)) or safe_str(v)
            except Exception:
                n = safe_str(v)
            self._names[key] = n
            return n

    def _spatial(self, src, sp):
        if sp is None:
            return None
        key = (src.index, element_id_value(sp.Id))
        hit = self._names.get(key)
        if hit is None:
            hit = u" - ".join(x for x in (_param_text(sp, _P_ROOM_NUMBER),
                                          _param_text(sp, _P_ROOM_NAME)) if x) \
                or elem_name(sp)
            self._names[key] = hit
        return hit or None

    def _phase(self, src):
        """Last phase of the document (rooms and spaces belong to a phase)."""
        if src.index not in self._last_phase:
            ph = None
            try:
                for ph in src.doc.Phases:
                    pass
            except Exception:
                ph = None
            self._last_phase[src.index] = ph
        return self._last_phase[src.index]

    @staticmethod
    def points(elem):
        """(start or insertion point, end point or None)."""
        try:
            loc = elem.Location
        except Exception:
            return None, None
        if loc is None:
            return None, None
        try:
            c = loc.Curve
            return c.GetEndPoint(0), c.GetEndPoint(1)
        except Exception:
            pass
        try:
            return loc.Point, None
        except Exception:
            return None, None

    def read(self, src, elem):
        """Raw values in the order of COLUMNS (lengths in feet)."""
        def get(name):
            try:
                return getattr(elem, name, None)
            except Exception:
                return None
        host = get("Host")
        hid = None
        try:
            hid = host.Id if host is not None else get("HostElementId")
        except Exception:
            hid = None
        hv = element_id_value(hid)
        room = space = None
        get_room = get("get_Room")
        if get_room is not None:
            # the method form: 'Room' is overloaded (with and without phase)
            # and IronPython returns the indexer, not the room
            ph = self._phase(src)
            if ph is not None:
                try:
                    room = self._spatial(src, get_room(ph))
                except Exception:
                    room = None
                try:
                    space = self._spatial(src, elem.get_Space(ph))
                except Exception:
                    space = None
        level = self._name(src, get("LevelId"))
        if level is None:
            level = elem_name(get("ReferenceLevel")) or None
        parent = get("SuperComponent")
        a, b = self.points(elem)
        return [safe_str(get("UniqueId")) or None, level,
                self._name(src, hid) if hv != -1 else None,
                safe_str(hv) if hv != -1 else None, room, space,
                self._name(src, get("GroupId")),
                self._name(src, get("AssemblyInstanceId")),
                safe_str(element_id_value(parent.Id)) if parent is not None
                else None,
                a.X if a is not None else None, a.Y if a is not None else None,
                a.Z if a is not None else None, b.X if b is not None else None,
                b.Y if b is not None else None, b.Z if b is not None else None]


class RowReader(object):
    def __init__(self, sources, units, log, unit_check, want_ifc, want_boq,
                 want_data=False):
        self.sources = sources
        self.want_data = want_data
        self.data = ElementData(sources)
        self.k_data = 0
        self.audit_elems = 0          # second-path audit (see _audit)
        self.audit_values = 0
        self.audit_missed = 0
        self.units = units
        self.log = log
        self.unit_check = unit_check
        self.want_ifc = want_ifc
        self.want_boq = want_boq
        self._ref = {}
        self._rules = {}
        self._ivs = {}                # (source, column, integer) -> text
        self.decimals = units.decimals
        self._half = (0.5 * 10 ** -units.decimals) if units.decimals is not None \
            else 0.0
        self.zeroed = {}              # (category, parameter) -> count
        self.q_len = units.fixed(u"Meters", u"m")
        self.q_area = units.fixed(u"SquareMeters", u"m²")
        self.q_vol = units.fixed(u"CubicMeters", u"m³")
        self.values_read = 0
        self.types_n = 0              # types read (all categories)
        self.setup_s = 0.0            # time spent on per-type set-up
        # where the reading time goes (high-resolution ticks): parameter
        # values, BOQ quantities + size, IFC class - logged per category
        self.k_vals = 0
        self.k_qty = 0
        self.k_ifc = 0
        # slow quantities: a kind the category's BOQ unit does not use is
        # left out when it costs more than QTY_SLOW_MS an element - measured
        # BEFORE the rows are read, so the column is whole or absent
        self.qty_skipped = {}         # (category, kind) -> ms per element

    def timing(self):
        """(type set-up, values, quantities, IFC, element data) seconds."""
        return (self.setup_s, self.k_vals * _TICK_S, self.k_qty * _TICK_S,
                self.k_ifc * _TICK_S, self.k_data * _TICK_S)

    # -- values ---------------------------------------------------------------
    def value(self, p, col, src, cat_name, eid_text, known=False, raw=None):
        """Cell value of a parameter.  The hot path of the export: one call
        per element and column, so the storage type of built-in / shared
        columns is not asked again, numbers are not round-tripped through
        text, and integer display texts are asked once per value.
        *known*: the number was read already (*raw*, None = no value)."""
        try:
            st = col.storage
            if st == _ST_STRING:
                s = p.AsString()
                return safe_str(s) if s else None
            if known:
                if raw is None:
                    return None
            elif not p.HasValue:
                return None
            if st == _ST_DOUBLE:
                if not known:
                    raw = p.AsDouble()
                rule = self._rules.get(col.key)
                if rule is None:
                    rule = self.units.rule_for(col.spec)
                    self._rules[col.key] = rule
                v = rule.convert(raw)
                if v != v or v == _INF or v == _NINF:
                    return None
                if self.decimals is not None:
                    v = round_half_up(v, self.decimals)
                    if v == 0 and raw != 0:
                        k = (cat_name, col.name)
                        self.zeroed[k] = self.zeroed.get(k, 0) + 1
                else:
                    v = float(_SIG10_FMT % v)
                    if v == 0:
                        v = 0.0                          # no -0
                if rule.unit_id is not None and \
                        self.unit_check.want(col.key):
                    self.unit_check.check(col.name, rule, raw, v, self._half)
                return v
            if st == _ST_INTEGER:
                iv = p.AsInteger()
                if col.is_yesno:
                    return u"Yes" if iv else u"No"
                key = None
                if col.same_texts:
                    # enumerations, workset names...: one text per value
                    key = (src.index, col.key, iv)
                    hit = self._ivs.get(key)
                    if hit is not None:
                        return hit if hit != u"" else int(iv)
                vs = p.AsValueString()
                out = u""
                if vs:
                    vs = safe_str(vs)
                    if vs.strip() != safe_str(iv) and \
                            not _grouped_int(vs, iv):
                        out = vs
                if key is not None:
                    self._ivs[key] = out
                return out if out else int(iv)
            if st == _ST_ELEMENTID:
                eid = p.AsElementId()
                v = element_id_value(eid)
                if v == -1:
                    # '<By Category>' is a value; '<None>' is not
                    key = (src.index, col.key, v)
                    if col.same_texts and key in self._ref:
                        return self._ref[key]
                    t = safe_str(p.AsValueString() or u"").strip()
                    if not t.startswith(u"<") or t.lower() == u"<none>":
                        t = None
                    self._ref[key] = t
                    return t
                # per column: ELEM_FAMILY_PARAM, ELEM_TYPE_PARAM... all point
                # at the type id but show different texts
                key = (src.index, col.key, v)
                hit = self._ref.get(key)
                if hit is None:
                    hit = safe_str(p.AsValueString() or u"").strip()
                    if not hit:
                        try:
                            hit = elem_name(src.doc.GetElement(eid))
                        except Exception:
                            hit = u""
                    if not hit:
                        hit = safe_str(v)
                    self._ref[key] = hit
                return hit
        except Exception as ex:
            self.log.problem(cat_name, eid_text, col.name,
                             u"Value not read: " + safe_error_msg(ex))
        return None

    @staticmethod
    def _listed(elems):
        """Quantity parameters every one of *elems* lists among its own."""
        out = None
        for e in elems:
            try:
                ids = set(_param_id(p) for p in e.Parameters) & _QTY_INTS
            except Exception:
                ids = set()
            out = ids if out is None else out & ids
        return out or set()

    def _measure_slow(self, ci, elems, read_all):
        """Which quantity kinds are too slow for this category.  A quantity
        that is a listed parameter is read for its own column in any case
        (*read_all*): the BOQ takes that value, there is nothing to save."""
        need = {u"m": u"length", u"m²": u"area"}.get(boq_unit(ci))
        step = max(1, len(elems) // QTY_SAMPLE)
        sample = elems[::step][:QTY_SAMPLE]
        limit = QTY_SLOW_MS / 1000.0
        listed = self._listed(sample[:5]) if read_all else set()
        for kind, rule in ((u"length", self.q_len), (u"area", self.q_area),
                           (u"volume", self.q_vol)):
            if kind == need or not sample or \
                    any(n in listed for _b, n in _QTY_BIPS[kind]):
                continue
            k0 = _ticks()
            n = 0
            for e in sample:
                self._qty(e, kind, rule)
                n += 1
                spent = (_ticks() - k0) * _TICK_S
                if spent > limit * QTY_SAMPLE:       # judged: stop early
                    break
            if len(elems) >= QTY_SAMPLE and spent > limit * n:
                self.qty_skipped[(ci.name, kind)] = spent * 1000.0 / n

    def _qty(self, elem, kind, rule, caught=None):
        """A quantity in the BOQ unit, not rounded.  *caught*: numbers the
        parameter columns read already (built-in id -> feet, or None).
        Revit computes some areas and volumes on every call, so none is
        asked for twice."""
        for b, n in _QTY_BIPS[kind]:
            if caught and n in caught:
                if caught[n] is None:
                    continue
                return number_value(rule.convert(caught[n]))
            try:
                p = elem.get_Parameter(b)
                if p is not None and p.HasValue and \
                        p.StorageType == StorageType.Double:
                    return number_value(rule.convert(p.AsDouble()))
            except Exception:
                continue
        return None

    @staticmethod
    def _named_text(owner, names):
        for nm in names:
            try:
                p = owner.LookupParameter(nm)
                if p is not None and p.StorageType == StorageType.String:
                    t = safe_str(p.AsString()).strip()
                    if t:
                        return t
            except Exception:
                continue
        return u""

    def ifc_type_class(self, te, ci):
        """IFC class of a type: 'Export Type to IFC As', the older shared
        parameters, else the default class of the category."""
        if te is not None:
            for b in (_P_IFC_TYPE_AS, _P_IFC_AS):
                t = _param_text(te, b)
                if t:
                    return t
            t = self._named_text(te, (u"IfcExportAs", u"IfcExportAs[Type]",
                                      u"Export Type to IFC As"))
            if t:
                return t
        return IFC_ID_MAP.get(ci.cat_id) or IFC_CATEGORY_MAP.get(ci.name, u"")

    # -- audit ----------------------------------------------------------------
    def _audit(self, elem, src, vals, grid, cat_name, eid_text):
        """Second API path: the element's parameters as Revit lists them for
        the Properties palette (GetOrderedParameters), identified without
        the id cache.  Each one with a value must have a value in the row."""
        try:
            plist = elem.GetOrderedParameters()
        except Exception:
            return
        self.audit_elems += 1
        for p in plist:
            try:
                st = p.StorageType
                if st == _ST_STRING:
                    has = bool(p.AsString())
                elif st == _ST_ELEMENTID:
                    has = p.HasValue and element_id_value(p.AsElementId()) != -1
                elif st == _ST_DOUBLE or st == _ST_INTEGER:
                    has = p.HasValue
                else:
                    has = False
                if not has:
                    continue
                col = register_param(p, src)
                if col is None or col.key in grid.skip:
                    continue
            except Exception:
                continue
            self.audit_values += 1
            if not any(j < len(vals) and vals[j] is not None
                       for j in grid.same_identity(col.key)):
                self.audit_missed += 1
                self.log.problem(cat_name, eid_text, col.name,
                                 u"Audit: Revit shows a value, the row has "
                                 u"none")

    # -- rows -----------------------------------------------------------------
    def rows(self, ci, items, grid, cancelled=None, tick=None):
        """RowData per element, ordered by family, type, element id.

        Every parameter the element carries is read: the element's own list
        is walked once and each parameter finds its column in *grid* by its
        id.  Nothing is assumed from another element of the type, so an
        element with parameters of its own loses none.  A row may be shorter
        than the grid (columns met later): missing = empty."""
        groups = {}
        for src_idx, elem in items:
            k, tid = type_key(self.sources[src_idx], elem)
            g = groups.get(k)
            if g is None:
                g = [tid, []]
                groups[k] = g
            g[1].append(elem)
        ordered = []
        for k, (tid, elems) in groups.items():
            src = self.sources[k[0]]
            te = None
            if k[1] > 0:
                try:
                    te = src.doc.GetElement(tid)
                except Exception:
                    te = None
            fam, typ = family_and_type(te)
            ordered.append(((fam.lower(), typ.lower(), k), src, te, fam, typ,
                            elems))
        ordered.sort(key=lambda x: x[0])
        cat_name = ci.name
        self._ivs = {}          # one value may show differently elsewhere
        if self.want_boq:
            self._measure_slow(ci, [e for _i, e in items],
                               grid.wanted is None)
        q_len, q_area, q_vol = [
            None if (cat_name, k) in self.qty_skipped else r for k, r in (
                (u"length", self.q_len), (u"area", self.q_area),
                (u"volume", self.q_vol))]
        qty = self._qty
        value = self.value
        cols = grid.cols
        multi = grid.multi
        read_params = grid.wanted is None or len(grid.wanted) > 0
        audit = grid.wanted is None
        qpos = {}                     # grid position -> quantity parameter
        data_pos = None
        if self.want_data:
            length = _spec_attr("Length")
            data_pos = [(grid.element_col(k, n, st, length if st == _ST_DOUBLE
                                          else None))
                        for k, n, st in ElementData.COLUMNS]
        n = 0
        for _sk, src, te, fam, typ, elems in ordered:
            # the id is read once per element (sort key and cell)
            keyed = sorted(((element_id_value(e.Id), e) for e in elems),
                           key=lambda t: t[0])
            t_set = time.time()
            self.types_n += 1
            type_vals = [None] * len(cols)
            type_has = set()          # columns with a value on the type
            if te is not None and read_params:
                cache = grid.ids(src, True)
                taken = set()
                try:
                    pset = list(te.Parameters)
                except Exception as ex:
                    pset = []
                    self.log.problem(cat_name, u"type " + typ, u"",
                                     u"Parameters not read: " +
                                     safe_error_msg(ex))
                for p in pset:
                    try:
                        pid = _param_id(p)
                        i = cache.get(pid)
                        if i is None:
                            i = grid.place(p, src, True, cache, pid)
                        if i < 0:
                            continue
                        while i in taken:
                            i = grid.dup(i, True, cache, pid)
                        taken.add(i)
                        note_writable(p, cols[i])
                    except Exception as ex:
                        self.log.problem(cat_name, u"type " + typ, u"",
                                         u"Parameter not read: " +
                                         safe_error_msg(ex))
                        continue
                    while len(type_vals) <= i:
                        type_vals.append(None)
                    v = value(p, cols[i], src, cat_name, u"type " + typ)
                    type_vals[i] = v
                    if v is not None:
                        type_has.add(i)
            cache = grid.ids(src, False)
            ifc_type = self.ifc_type_class(te, ci) if self.want_ifc else u""
            ifc_named = None
            self.setup_s += time.time() - t_set
            last = len(keyed) - 1
            for pos, (eid, elem) in enumerate(keyed):
                eid_text = safe_str(eid)
                k0 = _ticks()
                vals = list(type_vals)
                caught = {}
                if read_params:
                    nv = len(vals)
                    taken = []
                    try:
                        for p in elem.Parameters:
                            pid = _param_id(p)
                            i = cache.get(pid)
                            if i is None:
                                i = grid.place(p, src, False, cache, pid)
                                if i >= 0 and pid in _QTY_INTS and \
                                        cols[i].storage == _ST_DOUBLE:
                                    qpos[i] = pid
                            if i < 0:
                                continue
                            if i in multi:
                                while i in taken:
                                    i = grid.dup(i, False, cache, pid)
                            taken.append(i)
                            if pos == 0:
                                note_writable(p, cols[i])
                            while nv <= i:
                                vals.append(None)
                                nv += 1
                            if i in qpos:
                                # a computed area / volume: one call when
                                # there is a value (0 may mean 'no value')
                                raw = p.AsDouble()
                                if raw == 0 and not p.HasValue:
                                    raw = None
                                caught[qpos[i]] = raw
                                v = value(p, cols[i], src, cat_name, eid_text,
                                          True, raw)
                            else:
                                v = value(p, cols[i], src, cat_name, eid_text)
                            vals[i] = v
                            if i in type_has:
                                # on the instance AND the type: both kept
                                j = grid.twin(i)
                                if j >= 0:
                                    tv = type_vals[i]
                                    while nv <= j:
                                        vals.append(None)
                                        nv += 1
                                    vals[j] = tv
                                    if v != tv:
                                        grid.twin_used.add(j)
                    except Exception as ex:
                        self.log.problem(cat_name, eid_text, u"",
                                         u"Parameters not read: " +
                                         safe_error_msg(ex))
                    self.values_read += len(taken)
                k1 = _ticks()
                self.k_vals += k1 - k0
                if data_pos is not None:
                    raw = self.data.read(src, elem)
                    while len(vals) <= data_pos[-1]:
                        vals.append(None)
                    for j, x in zip(data_pos, raw):
                        if x is not None and cols[j].storage == _ST_DOUBLE:
                            x = self._length(x, cols[j])
                        vals[j] = x
                    k2 = _ticks()
                    self.k_data += k2 - k1
                    k1 = k2
                # the last element of the type: the one furthest from the
                # element the columns were first met on
                if audit and pos == last and self.audit_elems < AUDIT_MAX:
                    self._audit(elem, src, vals, grid, cat_name, eid_text)
                    k1 = _ticks()
                r = RowData()
                r.elem = elem
                r.type_id = _sk[2][1]
                r.src = src.index
                r.eid = eid
                r.eid_text = eid_text
                r.family = fam
                r.type = typ
                r.values = vals
                if self.want_ifc:
                    inst = _param_text(elem, _P_IFC_AS)
                    if not inst and ifc_named is not False:
                        inst = self._named_text(elem, (u"IfcExportAs",
                                                       u"Export to IFC As"))
                        if ifc_named is None:
                            # shared parameter absent on the first element:
                            # not searched by name on the rest of the type
                            try:
                                ifc_named = elem.LookupParameter(
                                    u"IfcExportAs") is not None
                            except Exception:
                                ifc_named = False
                    r.ifc = inst or ifc_type
                    k2 = _ticks()
                    self.k_ifc += k2 - k1
                    k1 = k2
                if self.want_boq:
                    r.qty = (
                        qty(elem, u"length", q_len, caught) if q_len else None,
                        qty(elem, u"area", q_area, caught) if q_area else None,
                        qty(elem, u"volume", q_vol, caught) if q_vol else None)
                    r.size = _param_text(elem, _P_SIZE)
                    self.k_qty += _ticks() - k1
                n += 1
                if tick is not None and (n & 255) == 0:
                    tick(n)
                    if cancelled is not None and cancelled():
                        return
                yield r

    def _length(self, feet, col):
        """A coordinate in the chosen length unit, rounded like the rest."""
        rule = self._rules.get(col.key)
        if rule is None:
            rule = self.units.rule_for(col.spec)
            self._rules[col.key] = rule
        v = rule.convert(feet)
        if self.decimals is not None:
            return round_half_up(v, self.decimals)
        return float(_SIG10_FMT % v) or 0.0


# =============================================================================
# 8  BOQ RULES (design defaults - disclosed on the Method sheet)
# =============================================================================
BOQ_LENGTH_CATS = _bic_ids([
    "OST_PipeCurves", "OST_DuctCurves", "OST_CableTray", "OST_Conduit",
    "OST_FlexPipeCurves", "OST_FlexDuctCurves", "OST_StructuralFraming",
    "OST_StairsRailing", "OST_Railings", "OST_Wire", "OST_CurtainWallMullions",
    "OST_PipeInsulations", "OST_DuctInsulations", "OST_DuctLinings"])
BOQ_AREA_CATS = _bic_ids([
    "OST_Walls", "OST_Floors", "OST_Ceilings", "OST_Roofs",
    "OST_CurtainWallPanels", "OST_Rooms", "OST_MEPSpaces"])
BOQ_LENGTH_NAMES = set([u"Pipes", u"Ducts", u"Cable Trays", u"Conduits",
                        u"Flex Pipes", u"Flex Ducts", u"Structural Framing",
                        u"Railings", u"Wires", u"Curtain Wall Mullions",
                        u"Pipe Insulations", u"Duct Insulations",
                        u"Duct Linings"])
BOQ_AREA_NAMES = set([u"Walls", u"Floors", u"Ceilings", u"Roofs",
                      u"Curtain Panels", u"Rooms", u"Spaces"])


BOQ_EXCLUDED_CATS = _bic_ids([
    "OST_PipeSegments", "OST_PipingSystem", "OST_DuctSystem",
    "OST_ElectricalCircuit", "OST_HVAC_Zones", "OST_Levels", "OST_Grids",
    "OST_RvtLinks", "OST_IOSModelGroups", "OST_ProjectInformation",
    "OST_Materials", "OST_Views", "OST_Sheets", "OST_Cameras",
    "OST_ElectricalLoadClassifications", "OST_ElectricalDemandFactorDefinitions",
    "OST_PipeConnections",
    # non-physical categories seen in a "tick all" run
    "OST_LegendComponents", "OST_SunStudy", "OST_Sun", "OST_SunPath1",
    "OST_SunPath2", "OST_ProjectBasePoint",
    "OST_SharedBasePoint", "OST_IOS_GeoSite", "OST_Lines", "OST_Areas",
    "OST_AreaSchemes", "OST_AppearanceAsset", "OST_TopographyContours",
    "OST_SecondaryTopographyContours", "OST_ElectricalLoadZoneType",
    "OST_ElectricalLoadZoneInstance", "OST_MEPLoadAreas",
    "OST_MEPLoadAreaSeparationLines", "OST_MEPSystemZone",
    "OST_RasterImages", "OST_ImportObjectStyles", "OST_Elev", "OST_Sections",
    "OST_Viewers", "OST_Matchline", "OST_VolumeOfInterest",
    "OST_SectionBox", "OST_CLines", "OST_Constraints",
    # sketches, 2D details, paths, voids,
    # conceptual masses, separation / boundary lines, circuit and run systems
    "OST_SketchLines", "OST_DetailComponents",
    "OST_RailingRailPathExtensionLines", "OST_RailingRailPathLines",
    "OST_ShaftOpening", "OST_Mass", "OST_MassFloor", "OST_SiteProperty",
    "OST_RoomSeparationLines", "OST_MEPSpaceSeparationLines",
    "OST_AreaSchemeLines", "OST_ElectricalInternalCircuits",
    "OST_ElectricalInternalCircuits_Obsolete",       # its name from Revit 2026
    "OST_CableTrayRun", "OST_ConduitRun", "OST_SwitchSystem"])
BOQ_EXCLUDED_NAMES = set([u"Pipe Segments", u"Piping Systems", u"Duct Systems",
                          u"Electrical Circuits", u"HVAC Zones", u"Levels",
                          u"Grids", u"RVT Links", u"Model Groups",
                          u"Project Information", u"Materials", u"Views",
                          u"Sheets", u"Cameras",
                          u"Legend Components", u"Material Assets", u"Sun Path",
                          u"Project Base Point", u"Survey Point",
                          u"Internal Origin", u"Lines", u"Primary Contours",
                          u"Secondary Contours", u"Areas", u"Area Schemes",
                          u"Area Based Load Type", u"Area Based Load Types",
                          u"Raster Images", u"Elevations", u"Sections",
                          u"Matchline", u"Scope Boxes", u"Reference Planes",
                          u"Section Boxes", u"Imports in Families",
                          u"<Sketch>", u"Detail Items",
                          u"Railing Rail Path Extension Lines",
                          u"Railing Rail Path Lines", u"Shaft Openings",
                          u"Mass", u"Mass Floor", u"Property Lines",
                          u"Room Separation", u"Space Separation",
                          u"Area Boundary", u"Cable Tray Runs",
                          u"Conduit Runs", u"Switch System"])
# Imported / linked CAD and image files appear as a category named after the
# file ("Plan_A.dwg"): never physical elements of the model.
BOQ_EXCLUDED_FILE_RE = re.compile(
    u"\\.(dwg|dxf|dgn|dwf|dwfx|sat|skp|3dm|ifc|nwc|nwd|pdf|png|jpe?g|bmp|tiff?)$",
    re.IGNORECASE)


def non_physical_reason(name, cat_id, center_line=False, subcategory=False):
    """Why a model category is not a physical element of the model, or None.
    A subcategory as an element's category is a line style (model lines,
    sketch lines: '<Path of Travel Lines>', '<Stair/Ramp Sketch: Run>');
    Revit writes its own line styles in angle brackets.  Analytical
    categories (Electrical Analytical Bus...) are calculation objects.
    Top-level categories with a positive id are not built-in: in a project
    those are the categories Revit makes for imported / linked CAD files,
    whether or not the name keeps its extension."""
    name = safe_str(name).strip()
    if center_line:
        return u"centre line"
    if subcategory or (name.startswith(u"<") and name.endswith(u">")):
        return u"line style (lines / sketch)"
    if u"analytical" in name.lower():
        return u"analytical element"
    if (cat_id is not None and cat_id > 0) or \
            BOQ_EXCLUDED_FILE_RE.search(name) is not None:
        return u"CAD import"
    if cat_id in BOQ_EXCLUDED_CATS or name in BOQ_EXCLUDED_NAMES:
        return u"not a physical element"
    return None


def boq_excluded(ci):
    """True for categories that never go into the BOQ."""
    return (ci.group != u"Model" or ci.np_reason is not None or
            ci.cat_id in BOQ_EXCLUDED_CATS or
            ci.name in BOQ_EXCLUDED_NAMES or ci.center_line or
            BOQ_EXCLUDED_FILE_RE.search(ci.name.strip()) is not None)


def boq_unit(ci):
    """'m', 'm²' or 'pcs' for a category (by built-in id, then by name);
    None for categories that are not physical model elements (systems,
    segments, levels, groups...) - those stay out of the BOQ."""
    if boq_excluded(ci):
        return None
    if ci.cat_id in BOQ_LENGTH_CATS or ci.name in BOQ_LENGTH_NAMES:
        return u"m"
    if ci.cat_id in BOQ_AREA_CATS or ci.name in BOQ_AREA_NAMES:
        return u"m²"
    return u"pcs"


def boq_prefixes(names):
    """Short unique code prefix per category ('Cable Trays' -> 'CT')."""
    out = {}
    used = set()
    for name in sorted(names, key=lambda s: s.lower()):
        words = [w for w in re.split(u"[^0-9A-Za-z]+", name) if w]
        if len(words) >= 2:
            base = u"".join(w[0] for w in words[:3]).upper()
        elif words:
            base = words[0][:3].upper()
        else:
            base = u"X"
        cand = base
        k = 2
        while cand in used:
            cand = u"{0}{1}".format(base, k)
            k += 1
        used.add(cand)
        out[name] = cand
    return out


# =============================================================================
# 9  OPENXML (.xlsx) WRITER - no Excel, no COM
# =============================================================================
XL_MAX_ROWS = 1048576
XL_MAX_COLS = 16384
XL_MAX_TEXT = 32767
MAX_COL_WIDTH = 45.0
MIN_COL_WIDTH = 8.0

_XML_BAD = re.compile(u"[\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f]")
_XML_ANY = re.compile(u"[&<>\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f" + u"\ufffe\uffff" + u"]")


def xml_text(s):
    s = safe_str(s)
    if not _XML_ANY.search(s):
        return s
    if _XML_BAD.search(s):
        s = _XML_BAD.sub(u"", s)
    if u"￾" in s or u"￿" in s:
        s = s.replace(u"￾", u"").replace(u"￿", u"")
    return s.replace(u"&", u"&amp;").replace(u"<", u"&lt;") \
        .replace(u">", u"&gt;")


def xml_attr(s):
    return xml_text(s).replace(u'"', u"&quot;")


_COL_CACHE = {}


def col_letter(n):
    hit = _COL_CACHE.get(n)
    if hit is None:
        k = n
        out = u""
        while k > 0:
            k, rem = divmod(k - 1, 26)
            out = u"ABCDEFGHIJKLMNOPQRSTUVWXYZ"[rem] + out
        hit = out
        _COL_CACHE[n] = hit
    return hit


def quote_sheet(name):
    return u"'" + safe_str(name).replace(u"'", u"''") + u"'"


# -- cell styles (index into cellXfs) ----------------------------------------
S_DEFAULT = 0
S_HEADER = 1
S_TEXT = 2          # + 1 = zebra
S_NUM = 4           # + 1 = zebra
S_TITLE = 6
S_LINK = 7
S_LABEL = 8
S_CAPTION = 9
S_PCT = 10          # + 1 = zebra
S_KIND_IDENTITY = 12
S_KIND_READONLY = 13
S_KIND_TYPE = 14
S_KIND_INSTANCE = 15
S_INT = 16          # + 1 = zebra
S_CENTER = 18       # + 1 = zebra
S_SUB_TEXT = 20
S_SUB_NUM = 21
S_WRAP = 22
S_LINK_CELL = 23    # bordered link inside a table
S_VALUE = 24        # Summary value cell
S_NUM2 = 25         # + 1 = zebra: number shown with 2 decimals (#,##0.00)
S_SUB_NUM2 = 27

DXF_FAIL = 0
DXF_REVIEW = 1
DXF_PASS = 2
DXF_NA = 3

RED = u"FFC70D19"
TEXT = u"FF202020"
MUTED = u"FF595959"
LINK_BLUE = u"FF0563C1"
ZEBRA = u"FFFAFAFA"
BORDER = u"FFD0D0D0"
TINT_HIGH = u"FFFBE4E4"
TINT_MED = u"FFFFF3CD"
TINT_LOW = u"FFE6F4EA"
TINT_NA = u"FFF4F6F8"


def _styles_xml():
    fonts = [
        (u"10.5", TEXT, u"", u""),               # 0 body
        (u"11", u"FFFFFFFF", u"<b/>", u""),      # 1 header
        (u"14", RED, u"<b/>", u""),              # 2 title
        (u"10.5", LINK_BLUE, u"", u"<u/>"),      # 3 link
        (u"10.5", TEXT, u"<b/>", u""),           # 4 label / subtotal
        (u"10.5", MUTED, u"", u""),              # 5 caption
    ]
    fx = []
    for sz, color, b, u in fonts:
        fx.append(u'<font>{0}{1}<sz val="{2}"/><color rgb="{3}"/>'
                  u'<name val="Tahoma"/><family val="2"/></font>'
                  .format(b, u, sz, color))
    fills = [u'<fill><patternFill patternType="none"/></fill>',
             u'<fill><patternFill patternType="gray125"/></fill>']
    for c in (RED, ZEBRA, TINT_HIGH, TINT_MED, TINT_LOW, TINT_NA):
        fills.append(u'<fill><patternFill patternType="solid"><fgColor rgb="{0}"/>'
                     u'<bgColor indexed="64"/></patternFill></fill>'.format(c))
    # fill ids: 2 red, 3 zebra, 4 high, 5 medium, 6 low, 7 n/a
    borders = [u'<border><left/><right/><top/><bottom/><diagonal/></border>',
               u'<border><left style="thin"><color rgb="{0}"/></left>'
               u'<right style="thin"><color rgb="{0}"/></right>'
               u'<top style="thin"><color rgb="{0}"/></top>'
               u'<bottom style="thin"><color rgb="{0}"/></bottom><diagonal/>'
               u'</border>'.format(BORDER)]

    def xf(font=0, fill=0, border=0, numfmt=0, h=None, v=u"top", wrap=False):
        al = u""
        attrs = []
        if h:
            attrs.append(u'horizontal="{0}"'.format(h))
        if v:
            attrs.append(u'vertical="{0}"'.format(v))
        if wrap:
            attrs.append(u'wrapText="1"')
        if attrs:
            al = u"<alignment {0}/>".format(u" ".join(attrs))
        return (u'<xf numFmtId="{0}" fontId="{1}" fillId="{2}" borderId="{3}" xfId="0"'
                u'{4}{5}{6}{7}>{8}</xf>').format(
            numfmt, font, fill, border,
            u' applyNumberFormat="1"' if numfmt else u"",
            u' applyFont="1"' if font else u"",
            u' applyFill="1"' if fill else u"",
            u' applyBorder="1"' if border else u"",
            al)
    xfs = [
        xf(),                                                   # 0
        xf(1, 2, 1, 0, u"center", u"center", True),             # 1 header
        xf(0, 0, 1, 0, u"left"),                                # 2 text
        xf(0, 3, 1, 0, u"left"),                                # 3 text zebra
        xf(0, 0, 1, 0, u"right"),                               # 4 number
        xf(0, 3, 1, 0, u"right"),                               # 5 number zebra
        xf(2, 0, 0, 0, None, u"center"),                        # 6 title
        xf(3, 0, 0, 0, None, u"center"),                        # 7 link
        xf(4, 0, 0, 0, u"left"),                                # 8 label
        xf(5, 0, 0, 0, u"left", u"top", False),                 # 9 caption
        xf(0, 0, 1, 164, u"right"),                             # 10 pct
        xf(0, 3, 1, 164, u"right"),                             # 11 pct zebra
        xf(0, 7, 1, 0, u"center", u"center"),                   # 12 Identity
        xf(0, 4, 1, 0, u"center", u"center"),                   # 13 Read-only
        xf(0, 5, 1, 0, u"center", u"center"),                   # 14 Type
        xf(0, 6, 1, 0, u"center", u"center"),                   # 15 Instance
        xf(0, 0, 1, 3, u"right"),                               # 16 int #,##0
        xf(0, 3, 1, 3, u"right"),                               # 17 int zebra
        xf(0, 0, 1, 0, u"center"),                              # 18 center
        xf(0, 3, 1, 0, u"center"),                              # 19 center zebra
        xf(4, 7, 1, 0, u"left"),                                # 20 subtotal text
        xf(4, 7, 1, 0, u"right"),                               # 21 subtotal num
        xf(0, 0, 1, 0, u"left", u"top", True),                  # 22 wrap
        xf(3, 0, 1, 0, u"left"),                                # 23 link in table
        xf(0, 0, 0, 0, u"left", u"top", True),                  # 24 summary value
        xf(0, 0, 1, 4, u"right"),                               # 25 number #,##0.00
        xf(0, 3, 1, 4, u"right"),                               # 26 zebra
        xf(4, 7, 1, 4, u"right"),                               # 27 subtotal 0.00
    ]
    dx = []
    for c in (TINT_HIGH, TINT_MED, TINT_LOW, TINT_NA):
        dx.append(u'<dxf><font><color rgb="{0}"/></font><fill><patternFill>'
                  u'<bgColor rgb="{1}"/></patternFill></fill></dxf>'
                  .format(TEXT, c))
    return (u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            u'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            u'<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>'
            u'<fonts count="{0}">{1}</fonts>'
            u'<fills count="{2}">{3}</fills>'
            u'<borders count="{4}">{5}</borders>'
            u'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            u'<cellXfs count="{6}">{7}</cellXfs>'
            u'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            u'<dxfs count="{8}">{9}</dxfs>'
            u'<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
            u'</styleSheet>').format(len(fx), u"".join(fx), len(fills),
                                     u"".join(fills), len(borders),
                                     u"".join(borders), len(xfs), u"".join(xfs),
                                     len(dx), u"".join(dx))


# -- zip backends -------------------------------------------------------------
class _NetZip(object):
    """System.IO.Compression (present on .NET Framework 4.5+ and .NET 5+)."""

    def __init__(self, path):
        clr.AddReference("System.IO.Compression")
        from System.IO.Compression import (ZipArchive, ZipArchiveMode,
                                           CompressionLevel)
        self._level_fast = CompressionLevel.Fastest
        self._level_opt = CompressionLevel.Optimal
        self._level_none = CompressionLevel.NoCompression
        self._fs = IO.FileStream(path, IO.FileMode.Create, IO.FileAccess.Write,
                                 getattr(IO.FileShare, "None"))
        self._za = ZipArchive(self._fs, ZipArchiveMode.Create, False)
        self._w = None
        self.kind = u".NET System.IO.Compression"

    def open(self, name, big=False):
        e = self._za.CreateEntry(name, self._level_fast if big
                                 else self._level_opt)
        self._w = IO.StreamWriter(e.Open(), UTF8Encoding(False), 1 << 16)
        return self

    def write(self, text):
        self._w.Write(text)

    def close_entry(self):
        if self._w is not None:
            self._w.Flush()
            self._w.Dispose()
            self._w = None

    def write_file(self, name, path):
        """A binary entry (picture) copied from a file; stored, since JPEG /
        PNG are compressed already."""
        self.close_entry()
        e = self._za.CreateEntry(name, self._level_none)
        st = e.Open()
        try:
            data = IO.File.ReadAllBytes(path)
            st.Write(data, 0, data.Length)
        finally:
            st.Dispose()

    def close(self):
        self.close_entry()
        try:
            self._za.Dispose()
        finally:
            self._fs.Dispose()


class _PyZip(object):
    """Python zipfile fallback (entry text buffered until the entry ends)."""

    def __init__(self, path):
        import zipfile
        self._zf = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
        self._name = None
        self._buf = []
        self.kind = u"Python zipfile"

    def open(self, name, big=False):
        self._name = name
        self._buf = []
        return self

    def write(self, text):
        self._buf.append(text)

    def close_entry(self):
        if self._name is not None:
            data = u"".join(self._buf)
            self._zf.writestr(self._name, data.encode("utf-8", "replace"))
            self._name = None
            self._buf = []

    def write_file(self, name, path):
        import zipfile
        self.close_entry()
        self._zf.write(path, name, zipfile.ZIP_STORED)

    def close(self):
        self.close_entry()
        self._zf.close()


def _open_zip(path):
    try:
        return _NetZip(path)
    except Exception as ex:
        log_console(u"[INFO] .NET zip unavailable ({0}); using Python zipfile."
                    .format(safe_error_msg(ex)))
        try:
            if IO.File.Exists(path):
                IO.File.Delete(path)
        except Exception:
            pass
        return _PyZip(path)


# -- workbook / sheets ---------------------------------------------------------
class SheetWriter(object):
    """Streams one worksheet.  Call begin(), rows, then end()."""

    def __init__(self, book, index, name):
        self.book = book
        self.index = index
        self.name = name
        self.links = []
        self.conds = []
        self.print_rows = None
        self.filter_ref = None
        self.max_row = 0
        self.max_col = 0
        self.pictures = []            # (row, col, file, description)
        self._buf = []
        self._n = 0
        self._zip = None

    def begin(self, widths, freeze_row=0, freeze_col=0, landscape=True,
              tab=None):
        self._zip = self.book._zip.open(
            u"xl/worksheets/sheet{0}.xml".format(self.index), big=True)
        w = self._zip.write
        w(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          u'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          u'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
        w(u'<sheetPr>{0}<pageSetUpPr fitToPage="1"/></sheetPr>'.format(
            u'<tabColor rgb="{0}"/>'.format(tab) if tab else u""))
        w(u'<sheetViews><sheetView workbookViewId="0"{0}>'.format(
            u' tabSelected="1"' if self.index == 1 else u""))
        if freeze_row or freeze_col:
            tl = u"{0}{1}".format(col_letter(freeze_col + 1), freeze_row + 1)
            pane = u"bottomRight" if (freeze_row and freeze_col) else \
                (u"bottomLeft" if freeze_row else u"topRight")
            w(u'<pane{0}{1} topLeftCell="{2}" activePane="{3}" state="frozen"/>'
              .format(u' xSplit="{0}"'.format(freeze_col) if freeze_col else u"",
                      u' ySplit="{0}"'.format(freeze_row) if freeze_row else u"",
                      tl, pane))
            w(u'<selection pane="{0}" activeCell="{1}" sqref="{1}"/>'.format(
                pane, tl))
        w(u'</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>')
        if widths:
            w(u"<cols>")
            for i, wd in enumerate(widths):
                w(u'<col min="{0}" max="{0}" width="{1:.2f}" customWidth="1"/>'
                  .format(i + 1, float(wd)))
            w(u"</cols>")
        w(u"<sheetData>")
        self.landscape = landscape

    # cells: list of (col, kind, value, style); kind: s n fs fn link
    def row(self, r, cells, ht=None):
        parts = [u'<row r="{0}"{1}>'.format(
            r, u' ht="{0:.1f}" customHeight="1"'.format(float(ht)) if ht else u"")]
        for c, kind, value, style in cells:
            ref = col_letter(c) + safe_str(r)
            if c > self.max_col:
                self.max_col = c
            if kind == u"s":
                if value is None or value == u"":
                    if style:
                        parts.append(u'<c r="{0}" s="{1}"/>'.format(ref, style))
                    continue
                parts.append(self._str_cell(ref, value, style))
            elif kind == u"n":
                t = number_text(value)
                if t is None:
                    parts.append(u'<c r="{0}" s="{1}"/>'.format(ref, style))
                else:
                    parts.append(u'<c r="{0}" s="{1}"><v>{2}</v></c>'.format(
                        ref, style, t))
            elif kind == u"fn":
                f, cached = value
                t = number_text(cached)
                parts.append(u'<c r="{0}" s="{1}"><f>{2}</f>{3}</c>'.format(
                    ref, style, xml_text(f),
                    u"<v>{0}</v>".format(t) if t is not None else u""))
            elif kind == u"fs":
                f, cached = value
                parts.append(u'<c r="{0}" s="{1}" t="str"><f>{2}</f><v>{3}</v></c>'
                             .format(ref, style, xml_text(f),
                                     xml_text(cached)))
            elif kind == u"link":
                text, location = value
                parts.append(self._str_cell(ref, text, style))
                self.links.append((ref, location, text))
        parts.append(u"</row>")
        self._emit(u"".join(parts))
        if r > self.max_row:
            self.max_row = r

    def _str_cell(self, ref, value, style):
        return u'<c r="' + ref + u'" s="' + safe_str(style) + u'" t="s"><v>' + \
            self.book.si(value) + u"</v></c>"

    def data_row(self, r, values, zebra, num2=None, ht=None):
        """Fast path: text -> shared string, numbers -> numbers.  *num2*:
        1-based columns whose numbers are shown with 2 decimals."""
        z = 1 if zebra else 0
        st_t = safe_str(S_TEXT + z)
        st_n = safe_str(S_NUM + z)
        st_2 = safe_str(S_NUM2 + z)
        rs = safe_str(r)
        si = self.book.si
        parts = [u'<row r="' + rs + u'"' + (
            u' ht="{0:.1f}" customHeight="1"'.format(float(ht)) if ht else u"") + u">"]
        c = 0
        for v in values:
            c += 1
            if v is None:
                continue
            if isinstance(v, _string_types):
                if v == u"":
                    continue
                parts.append(u'<c r="' + col_letter(c) + rs + u'" s="' + st_t +
                             u'" t="s"><v>' + si(v) + u"</v></c>")
            else:
                if isinstance(v, float):
                    if v != v or v == _INF or v == _NINF:
                        continue
                    t = _NUM_FMT % v
                    if t == u"-0":
                        t = u"0"
                else:
                    t = number_text(v)
                    if t is None:
                        continue
                parts.append(u'<c r="' + col_letter(c) + rs + u'" s="' +
                             (st_2 if num2 and c in num2 else st_n) +
                             u'"><v>' + t + u"</v></c>")
        if c > self.max_col:
            self.max_col = c
        parts.append(u"</row>")
        self._emit(u"".join(parts))
        if r > self.max_row:
            self.max_row = r

    def _emit(self, text):
        self._buf.append(text)
        self._n += 1
        if self._n >= 400:
            self._zip.write(u"".join(self._buf))
            self._buf = []
            self._n = 0

    def link(self, ref, location, display):
        self.links.append((ref, location, display))

    def cond(self, ref, rules):
        """rules: [(text value, dxf id)] - tint cells equal to the word."""
        self.conds.append((ref, rules))

    def cond_contains(self, ref, text, dxf):
        self.conds.append((ref, [(u"#contains", text, dxf)]))

    def picture(self, row, col, path, description=u""):
        """A picture filling the cell (row, col), 1-based; it moves, sizes
        and hides with its row (filter)."""
        self.pictures.append((row, col, path, description))

    def end(self, autofilter=None, print_rows=None):
        if self._buf:
            self._zip.write(u"".join(self._buf))
            self._buf = []
        w = self._zip.write
        w(u"</sheetData>")
        if autofilter:
            r1, c1, r2, c2 = autofilter
            r2 = max(r2, r1)
            self.filter_ref = u"{0}{1}:{2}{3}".format(col_letter(c1), r1,
                                                      col_letter(c2), r2)
            w(u'<autoFilter ref="{0}"/>'.format(self.filter_ref))
        prio = 1
        for ref, rules in self.conds:
            w(u'<conditionalFormatting sqref="{0}">'.format(ref))
            first = ref.split(u":")[0]
            for rule in rules:
                if rule[0] == u"#contains":
                    _, text, dxf = rule
                    w(u'<cfRule type="containsText" dxfId="{0}" priority="{1}" '
                      u'operator="containsText" text="{2}"><formula>NOT(ISERROR(SEARCH("{3}",{4})))</formula></cfRule>'
                      .format(dxf, prio, xml_attr(text), xml_text(text), first))
                else:
                    value, dxf = rule
                    w(u'<cfRule type="cellIs" dxfId="{0}" priority="{1}" operator="equal">'
                      u'<formula>"{2}"</formula></cfRule>'.format(
                          dxf, prio, xml_text(value)))
                prio += 1
            w(u"</conditionalFormatting>")
        if self.links:
            w(u"<hyperlinks>")
            for ref, loc, disp in self.links:
                w(u'<hyperlink ref="{0}" location="{1}" display="{2}"/>'.format(
                    ref, xml_attr(loc), xml_attr(disp)))
            w(u"</hyperlinks>")
        w(u'<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" '
          u'header="0.3" footer="0.3"/>')
        w(u'<pageSetup paperSize="9" orientation="{0}" fitToWidth="1" fitToHeight="0"/>'
          .format(u"landscape" if self.landscape else u"portrait"))
        w(u'<headerFooter><oddFooter>&amp;L&amp;A&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter>')
        if self.pictures:
            w(u'<drawing r:id="rId1"/>')
        w(u"</worksheet>")
        self.book._zip.close_entry()
        if self.pictures:
            self.book._write_drawing(self)
        self.print_rows = print_rows
        self._zip = None


class XlsxBook(object):
    def __init__(self, path, title=u""):
        self.path = path
        self.tmp = path + u".part"
        self.title = title
        self.sheets = []           # in tab order
        self._order = []
        self.truncated = 0
        self._sst = {}             # text -> index (shared strings)
        self._sst_list = []
        self.sst_refs = 0
        self._drawings = 0         # drawing parts written
        self._media = 0            # pictures written
        if IO.File.Exists(self.tmp):
            IO.File.Delete(self.tmp)
        self._zip = _open_zip(self.tmp)
        self.zip_kind = self._zip.kind

    def si(self, value):
        """Index (as text) of *value* in the shared-string table."""
        t = value if isinstance(value, _string_types) else safe_str(value)
        self.sst_refs += 1
        hit = self._sst.get(t)
        if hit is None:
            stored = t
            if len(stored) > XL_MAX_TEXT:
                stored = stored[:XL_MAX_TEXT - 20] + u" [truncated]"
                self.truncated += 1
            hit = safe_str(len(self._sst_list))
            self._sst[t] = hit
            self._sst_list.append(stored)
        return hit

    def _write_sst(self, z):
        z.open(u"xl/sharedStrings.xml", big=True)
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                u'count="{0}" uniqueCount="{1}">'.format(self.sst_refs,
                                                       len(self._sst_list)))
        buf = []
        for t in self._sst_list:
            if t[:1].isspace() or t[-1:].isspace() or u"\n" in t:
                buf.append(u'<si><t xml:space="preserve">' + xml_text(t) +
                           u"</t></si>")
            else:
                buf.append(u"<si><t>" + xml_text(t) + u"</t></si>")
            if len(buf) >= 2000:
                z.write(u"".join(buf))
                buf = []
        if buf:
            z.write(u"".join(buf))
        z.write(u"</sst>")
        z.close_entry()

    _NS_XDR = u"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    _NS_A = u"http://schemas.openxmlformats.org/drawingml/2006/main"
    _NS_R = u"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    _PAD_EMU = 4 * 9525            # 4 px inside the cell border

    def _write_drawing(self, sw):
        """Pictures of one sheet: media files, the drawing part with one
        two-cell anchor per picture, and the relationships between them."""
        z = self._zip
        self._drawings += 1
        dn = self._drawings
        rels = []
        anchors = []
        for k, (row, col, path, descr) in enumerate(sw.pictures):
            self._media += 1
            ext = IO.Path.GetExtension(path).lower().lstrip(u".") or u"png"
            media = u"image{0}.{1}".format(self._media, ext)
            z.write_file(u"xl/media/" + media, path)
            rid = u"rId{0}".format(k + 1)
            rels.append(u'<Relationship Id="{0}" Type="{1}/image" '
                        u'Target="../media/{2}"/>'.format(rid, self._NS_R, media))
            pid = k + 2
            anchors.append(
                u'<xdr:twoCellAnchor editAs="twoCell">'
                u'<xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>{pad}</xdr:colOff>'
                u'<xdr:row>{r0}</xdr:row><xdr:rowOff>{pad}</xdr:rowOff></xdr:from>'
                u'<xdr:to><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff>'
                u'<xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
                u'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{pid}" name="Picture {pid}" '
                u'descr="{d}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/>'
                u'</xdr:cNvPicPr></xdr:nvPicPr>'
                u'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/>'
                u'</a:stretch></xdr:blipFill>'
                u'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/>'
                u'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
                u'</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>'.format(
                    c0=col - 1, r0=row - 1, c1=col, r1=row, pad=self._PAD_EMU,
                    pid=pid, d=xml_attr(descr), rid=rid,
                    cx=PICTURE_W * 9525, cy=PICTURE_H * 9525))
        z.open(u"xl/drawings/drawing{0}.xml".format(dn))
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<xdr:wsDr xmlns:xdr="{0}" xmlns:a="{1}" xmlns:r="{2}">'
                .format(self._NS_XDR, self._NS_A, self._NS_R))
        for a in anchors:
            z.write(a)
        z.write(u"</xdr:wsDr>")
        z.close_entry()
        z.open(u"xl/drawings/_rels/drawing{0}.xml.rels".format(dn))
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + u"".join(rels) + u"</Relationships>")
        z.close_entry()
        z.open(u"xl/worksheets/_rels/sheet{0}.xml.rels".format(sw.index))
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                u'<Relationship Id="rId1" Type="{0}/drawing" '
                u'Target="../drawings/drawing{1}.xml"/></Relationships>'
                .format(self._NS_R, dn))
        z.close_entry()

    def reserve(self, name):
        """Fix the tab position of a sheet before it is written."""
        sw = SheetWriter(self, len(self.sheets) + 1, name)
        self.sheets.append(sw)
        return sw

    def save(self):
        z = self._zip
        sheets = [s for s in self.sheets if getattr(s, "landscape", None)
                  is not None]
        # workbook.xml
        z.open(u"xl/workbook.xml")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                u'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                u'<workbookPr defaultThemeVersion="124226"/>'
                u'<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" '
                u'windowHeight="15000" activeTab="0"/></bookViews><sheets>')
        for i, s in enumerate(sheets):
            z.write(u'<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>'.format(
                xml_attr(s.name), i + 1))
        z.write(u"</sheets>")
        names = []
        for i, s in enumerate(sheets):
            if s.filter_ref:
                a, b = s.filter_ref.split(u":")
                names.append(u'<definedName name="_xlnm._FilterDatabase" '
                             u'localSheetId="{0}" hidden="1">{1}!{2}</definedName>'
                             .format(i, xml_text(quote_sheet(s.name)),
                                     u"${0}:${1}".format(
                                         re.sub(u"(\\d+)", u"$\\1", a),
                                         re.sub(u"(\\d+)", u"$\\1", b))))
            if s.print_rows:
                names.append(u'<definedName name="_xlnm.Print_Titles" '
                             u'localSheetId="{0}">{1}!${2}:${3}</definedName>'
                             .format(i, xml_text(quote_sheet(s.name)),
                                     s.print_rows[0], s.print_rows[1]))
        if names:
            z.write(u"<definedNames>" + u"".join(names) + u"</definedNames>")
        z.write(u'<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        z.close_entry()
        # relationships, content types, styles, properties
        z.open(u"xl/_rels/workbook.xml.rels")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
        for i, s in enumerate(sheets):
            z.write(u'<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                    u'Target="worksheets/sheet{1}.xml"/>'.format(i + 1, s.index))
        z.write(u'<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                u'Target="styles.xml"/>'.format(len(sheets) + 1))
        z.write(u'<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
                u'Target="sharedStrings.xml"/></Relationships>'.format(len(sheets) + 2))
        z.close_entry()
        z.open(u"[Content_Types].xml")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                u'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                u'<Default Extension="xml" ContentType="application/xml"/>'
                + (u'<Default Extension="jpg" ContentType="image/jpeg"/>'
                   u'<Default Extension="png" ContentType="image/png"/>'
                   if self._drawings else u"") +
                u'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                u'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                u'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
                u'<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                u'<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
        for s in sheets:
            z.write(u'<Override PartName="/xl/worksheets/sheet{0}.xml" '
                    u'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                    .format(s.index))
        if self._drawings:
            for dn in range(1, self._drawings + 1):
                z.write(u'<Override PartName="/xl/drawings/drawing{0}.xml" '
                        u'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
                        .format(dn))
        z.write(u"</Types>")
        z.close_entry()
        z.open(u"_rels/.rels")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                u'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                u'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                u'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
                u"</Relationships>")
        z.close_entry()
        z.open(u"xl/styles.xml")
        z.write(_styles_xml())
        z.close_entry()
        self._write_sst(z)
        now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
        z.open(u"docProps/core.xml")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                u'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                u'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                u'<dc:title>{0}</dc:title>'
                u'<dcterms:created xsi:type="dcterms:W3CDTF">{1}</dcterms:created>'
                u'</cp:coreProperties>'.format(xml_text(self.title), now))
        z.close_entry()
        z.open(u"docProps/app.xml")
        z.write(u'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                u'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
                u'<Application>{0} - {1}</Application></Properties>'.format(
                    xml_text(TOOL_FAMILY), xml_text(TOOL_NAME)))
        z.close_entry()
        z.close()
        # the previous workbook goes away only once the new one is in place
        old = None
        if IO.File.Exists(self.path):
            old = self.path + u".old"
            if IO.File.Exists(old):
                IO.File.Delete(old)
            IO.File.Move(self.path, old)
        try:
            IO.File.Move(self.tmp, self.path)
        except Exception:
            if old is not None:
                IO.File.Move(old, self.path)
            raise
        if old is not None:
            try:
                IO.File.Delete(old)
            except Exception:
                pass

    def abort(self):
        try:
            self._zip.close()
        except Exception:
            pass
        try:
            if IO.File.Exists(self.tmp):
                IO.File.Delete(self.tmp)
        except Exception:
            pass


class RowSpool(object):
    """The rows of one data sheet on disk, between reading and writing, so
    columns that turn out empty for every element can be left out before
    the sheet is written.  One line per row; values separated by U+001F."""
    SEP = u"\x1f"

    def __init__(self):
        self.path = IO.Path.GetTempFileName()
        self._w = IO.StreamWriter(self.path, False, UTF8Encoding(False), 1 << 16)
        self.count = 0

    @staticmethod
    def _enc(v):
        if v is None:
            return u""
        if isinstance(v, _string_types):
            if v == u"":
                return u""
            return u"s" + v.replace(u"\x1f", u" ").replace(u"\r", u"\x1c") \
                .replace(u"\n", u"\x1d")
        if isinstance(v, float):
            return u"f" + repr(v)
        return u"i" + safe_str(int(v))

    def write(self, vals):
        enc = self._enc
        self._w.WriteLine(self.SEP.join([enc(v) for v in vals]))
        self.count += 1

    def rows(self):
        """Yields the rows once; the file is deleted afterwards."""
        self._close_writer()
        reader = IO.StreamReader(self.path, UTF8Encoding(False))
        try:
            while True:
                line = reader.ReadLine()
                if line is None:
                    break
                out = []
                for tok in line.split(self.SEP):
                    if not tok:
                        out.append(None)
                        continue
                    k = tok[0]
                    if k == u"s":
                        out.append(tok[1:].replace(u"\x1d", u"\n")
                                   .replace(u"\x1c", u"\r"))
                    elif k == u"f":
                        out.append(float(tok[1:]))
                    else:
                        out.append(int(tok[1:]))
                yield out
        finally:
            reader.Dispose()
            self.delete()

    def _close_writer(self):
        if self._w is not None:
            self._w.Flush()
            self._w.Dispose()
            self._w = None

    def delete(self):
        try:
            self._close_writer()
        except Exception:
            pass
        try:
            if IO.File.Exists(self.path):
                IO.File.Delete(self.path)
        except Exception:
            pass


def text_width(s):
    """Approximate Excel width units of a text (wide CJK counts twice)."""
    s = safe_str(s)
    n = 0
    for ch in s:
        n += 2 if ord(ch) >= 0x2E80 else 1
    return n


def column_widths(headers, sample_rows, numeric=None):
    out = []
    for i, h in enumerate(headers):
        hw = text_width(h) * 1.25
        lw = 0
        for row in sample_rows:
            if i < len(row):
                v = row[i]
                if v is None:
                    continue
                if isinstance(v, _string_types):
                    lw = max(lw, text_width(v.split(u"\n")[0]))
                else:
                    lw = max(lw, len(number_text(v) or u""))
        want = max(lw + 2, min(hw, MAX_COL_WIDTH) / 2.0 + 2, MIN_COL_WIDTH)
        if numeric and i in numeric:
            want = max(want, 10)
        out.append(min(max(want, MIN_COL_WIDTH), MAX_COL_WIDTH))
    return out


def header_height(headers, widths):
    lines = 1
    for h, w in zip(headers, widths):
        need = text_width(h) * 1.25
        per = max(1.0, w - 1.5)
        lines = max(lines, int((need + per - 1) // per))
    return min(15.0 * lines + 6, 120.0)


# =============================================================================
# 9b TYPE CATALOGUE PICTURES (option, off by default)
# =============================================================================
PICTURE_W = 320              # picture in the workbook, pixels (4:3)
PICTURE_H = 240
PICTURE_EXPORT_PX = 960      # width Revit renders before it is scaled down
PICTURE_CROP_PAD = 0.08      # crop box: element + 8 % on every side
PICTURE_MAX = 3000           # types with a picture per workbook
PICTURE_COL_WIDTH = 34.0     # Excel width units, about 243 px
PICTURE_ROW_HT = 135.0       # points = 180 px (4:3 with the column)
PICTURE_KEEP_MAX = 500       # dependent elements shown with an element
# reasons that describe the element (no failure): not on the Export Log
PICTURE_NOT_3D = (u"no 3D extent", u"no 3D geometry", u"nothing visible")


class TypeEntry(object):
    """One type of one category from one model: a Type Catalogue row."""
    __slots__ = ("category", "group", "family", "type", "src", "count",
                 "samples", "ordinal", "res", "picture", "note", "sample_eid")

    def __init__(self, res, r, ordinal):
        self.category = res.ci.name
        self.group = res.ci.group
        self.family = r.family
        self.type = r.type
        self.src = r.src
        self.count = 0
        self.samples = []             # up to 3 elements, first with a box wins
        self.ordinal = ordinal        # position of the first row of the type
        self.res = res
        self.picture = None           # file of the picture
        self.note = u""
        self.sample_eid = r.eid_text


def normalize_picture(src_path, out_base):
    """Revit's export -> a PICTURE_W x PICTURE_H picture on white, centred,
    JPEG (PNG when no JPEG encoder).  Returns (file written, share of the
    sampled pixels that are not background) - 0 means an empty picture."""
    import System.Drawing.Drawing2D as _D2
    import System.Drawing.Imaging as _DI
    img = SD.Image.FromFile(src_path)
    canvas = SD.Bitmap(PICTURE_W, PICTURE_H)
    try:
        g = SD.Graphics.FromImage(canvas)
        try:
            g.Clear(SD.Color.White)
            g.InterpolationMode = _D2.InterpolationMode.HighQualityBicubic
            g.PixelOffsetMode = _D2.PixelOffsetMode.HighQuality
            sc = min(float(PICTURE_W) / max(1, img.Width),
                     float(PICTURE_H) / max(1, img.Height))
            dw = max(1, int(img.Width * sc))
            dh = max(1, int(img.Height * sc))
            attrs = _DI.ImageAttributes()
            # no light seam along the edges when scaling down
            attrs.SetWrapMode(_D2.WrapMode.TileFlipXY)
            # a dark canvas theme gives a dark background: make it white
            # (the colour of the corner pixel, which is background)
            try:
                bg = img.GetPixel(0, 0)
                if int(bg.R) + int(bg.G) + int(bg.B) < 720:
                    cm = _DI.ColorMap()
                    cm.OldColor = bg
                    cm.NewColor = SD.Color.White
                    attrs.SetRemapTable(System.Array[_DI.ColorMap]([cm]))
            except Exception:
                pass
            g.DrawImage(img, SD.Rectangle((PICTURE_W - dw) // 2,
                                          (PICTURE_H - dh) // 2, dw, dh),
                        0, 0, img.Width, img.Height, SD.GraphicsUnit.Pixel,
                        attrs)
            attrs.Dispose()
        finally:
            g.Dispose()
    finally:
        img.Dispose()                 # releases Revit's file
    try:
        # content: the picture shrunk to 64 x 48 with averaging, so even a
        # 1 px line (a long thin pipe) leaves a trace; share of non-white
        small = SD.Bitmap(64, 48)
        try:
            gs = SD.Graphics.FromImage(small)
            try:
                gs.Clear(SD.Color.White)
                gs.InterpolationMode = _D2.InterpolationMode.HighQualityBilinear
                gs.DrawImage(canvas, 0, 0, 64, 48)
            finally:
                gs.Dispose()
            hit = 0
            for y in range(48):
                for x in range(64):
                    c = small.GetPixel(x, y)
                    if int(c.R) + int(c.G) + int(c.B) < 762:
                        hit += 1
        finally:
            small.Dispose()
        filled = hit / float(64 * 48)
        try:
            enc = None
            for c in _DI.ImageCodecInfo.GetImageEncoders():
                if safe_str(c.MimeType).lower() == u"image/jpeg":
                    enc = c
                    break
            if enc is None:
                raise Exception("no JPEG encoder")
            ps = _DI.EncoderParameters(1)
            ps.Param[0] = _DI.EncoderParameter(_DI.Encoder.Quality,
                                               System.Int64(85))
            out = out_base + u".jpg"
            canvas.Save(out, enc, ps)
        except Exception:
            out = out_base + u".png"
            canvas.Save(out, _DI.ImageFormat.Png)
        return out, filled
    finally:
        canvas.Dispose()


class PictureTaker(object):
    """A 3D picture of one element per type - only that element.

    View: temporary isometric 3D view, Coordination discipline, Shaded, Fine,
    white background, Thin Lines on (a UI setting, restored at the end).
    Every linked model and CAD import is hidden in it.

    Host element: the element and the elements that belong to it (nested
    components, dependents such as stair runs, panels, hosted doors) stay;
    every other element whose box meets the section box is hidden.

    Linked element: an element inside a link cannot be hidden on its own, so
    its 3D geometry (with its components / dependents), moved by the link's
    transform, is copied into the host as a temporary DirectShape, and that
    copy is pictured alone (category colour - the link's materials are not
    in the host).

    Everything this changes in the model is made inside ONE TransactionGroup
    that finish() rolls back: the model ends exactly as it was and nothing is
    left in the undo list.  Pictures are exported between transactions (no
    transaction open), into a private temporary folder."""

    def __init__(self, host_doc, sources, folder):
        self.doc = host_doc
        self.sources = sources
        self.folder = folder
        self.tmp = IO.Path.Combine(folder, u"_revit")
        self.DB = None
        self.group = None
        self.view = None
        self.rolled_back = None       # None = nothing started
        self.undo_note = u""
        self.taken = 0
        self.failed = 0
        self.copies = 0               # DirectShape copies of linked elements
        self._n = 0
        self._transforms = {}
        self._hidden_once = set()     # link / import instances (whole run)
        self._hidden = []             # neighbours of the last picture
        self._copy_id = None          # DirectShape of the last picture
        self._thin = None             # (ThinLinesOptions, value before)

    # -- start / finish -----------------------------------------------------
    def start(self):
        """'' when ready, else why no picture can be taken."""
        try:
            import Autodesk.Revit.DB as DB
            from System.Collections.Generic import List
            self.DB = DB
            self._List = List
        except Exception as ex:
            return u"Revit API for pictures not available ({0})".format(
                safe_error_msg(ex))
        d = self.doc
        if d is None:
            return u"no host model"
        try:
            if d.IsReadOnly:
                return u"the model is read-only"
        except Exception:
            pass
        try:
            if d.IsModifiable:
                return u"another change is in progress in the model"
        except Exception:
            pass
        try:
            IO.Directory.CreateDirectory(self.tmp)
        except Exception as ex:
            return u"temporary folder not made ({0})".format(safe_error_msg(ex))
        DB = self.DB
        try:
            self.group = DB.TransactionGroup(
                d, u"AVA Type Catalogue pictures (undone)")
            self.group.Start()
            self.rolled_back = False
        except Exception as ex:
            self.group = None
            return u"transaction group not started ({0})".format(
                safe_error_msg(ex))
        t = DB.Transaction(d, u"AVA temporary 3D view")
        try:
            t.Start()
            vft = None
            for x in DB.FilteredElementCollector(d).OfClass(DB.ViewFamilyType):
                if x.ViewFamily == DB.ViewFamily.ThreeDimensional:
                    vft = x
                    break
            if vft is None:
                raise Exception(u"the model has no 3D view type")
            v = DB.View3D.CreateIsometric(d, vft.Id)
            white = DB.Color(255, 255, 255)
            for setter in (
                    lambda: setattr(v, "ViewTemplateId",
                                    DB.ElementId.InvalidElementId),
                    lambda: setattr(v, "Discipline",
                                    DB.ViewDiscipline.Coordination),
                    lambda: setattr(v, "DisplayStyle", DB.DisplayStyle.Shading),
                    lambda: setattr(v, "DetailLevel", DB.ViewDetailLevel.Fine),
                    # a new view shows originals only: Parts would be empty
                    lambda: setattr(v, "PartsVisibility",
                                    DB.PartsVisibility.ShowPartsAndOriginal),
                    # white instead of a dark canvas theme (Revit 2024+)
                    lambda: v.SetBackground(
                        DB.ViewDisplayBackground.CreateGradient(white, white,
                                                                white))):
                try:
                    setter()
                except Exception:
                    pass
            for bic in ("OST_SectionBox", "OST_Levels", "OST_Grids",
                        "OST_Cameras"):
                b = getattr(DB.BuiltInCategory, bic, None)
                if b is None:
                    continue
                try:
                    v.SetCategoryHidden(DB.ElementId(b), True)
                except Exception:
                    pass
            # linked models and CAD imports: hidden for the whole run
            ids = self._List[DB.ElementId]()
            for cls_name in ("RevitLinkInstance", "ImportInstance"):
                cls = getattr(DB, cls_name, None)
                if cls is None:
                    continue
                for x in DB.FilteredElementCollector(d).OfClass(cls):
                    try:
                        if x.CanBeHidden(v):
                            ids.Add(x.Id)
                            self._hidden_once.add(element_id_value(x.Id))
                    except Exception:
                        pass
            if ids.Count:
                v.HideElements(ids)
            t.Commit()
            self.view = v
        except Exception as ex:
            try:
                if t.HasStarted() and not t.HasEnded():
                    t.RollBack()
            except Exception:
                pass
            self.finish()
            return u"temporary 3D view not made ({0})".format(
                safe_error_msg(ex))
        # Thin Lines (View > Thin Lines): a UI setting, not the model
        try:
            from Autodesk.Revit.UI import ThinLinesOptions
            self._thin = (ThinLinesOptions,
                          bool(ThinLinesOptions.AreThinLinesEnabled))
            ThinLinesOptions.AreThinLinesEnabled = True
        except Exception:
            self._thin = None
        return u""

    def finish(self):
        """Undo every change (roll the group back), Thin Lines as before,
        Revit's files deleted."""
        if self._thin is not None:
            try:
                self._thin[0].AreThinLinesEnabled = self._thin[1]
            except Exception:
                pass
            self._thin = None
        if self.group is not None:
            try:
                st = self.group.RollBack()
                self.rolled_back = (st == self.DB.TransactionStatus.RolledBack)
                if not self.rolled_back:
                    self.undo_note = u"roll back returned {0}".format(safe_str(st))
            except Exception as ex:
                self.rolled_back = False
                self.undo_note = u"roll back failed: " + safe_error_msg(ex)
            self.group = None
            self.view = None
        try:
            if IO.Directory.Exists(self.tmp):
                IO.Directory.Delete(self.tmp, True)
        except Exception:
            pass

    # -- helpers ----------------------------------------------------------------
    def _link_transform(self, src):
        hit = self._transforms.get(src.index)
        if hit is None and src.link_ids:
            try:
                hit = self.doc.GetElement(src.link_ids[0]).GetTotalTransform()
            except Exception:
                hit = None
            self._transforms[src.index] = hit
        return hit

    def _belongs(self, elem, doc):
        """The element and what is part of it: nested components and the
        elements that depend on it (stair runs, curtain panels, hosted
        doors...) - model elements only, at most PICTURE_KEEP_MAX, and only
        those that meet the element's own box (a far dependent would shrink
        the element in the picture)."""
        DB = self.DB
        out = [elem]
        own = None
        try:
            b = elem.get_BoundingBox(None)
            if b is not None:
                pad = 0.05 + 0.05 * max(b.Max.X - b.Min.X, b.Max.Y - b.Min.Y,
                                        b.Max.Z - b.Min.Z)
                own = (b.Min.X - pad, b.Min.Y - pad, b.Min.Z - pad,
                       b.Max.X + pad, b.Max.Y + pad, b.Max.Z + pad)
        except Exception:
            own = None
        seen = set([element_id_value(elem.Id)])
        cand = []
        try:
            cand.extend(elem.GetSubComponentIds())
        except Exception:
            pass
        try:
            cand.extend(elem.GetDependentElements(None))
        except Exception:
            pass
        for i in cand:
            if len(out) >= PICTURE_KEEP_MAX:
                break
            v = element_id_value(i)
            if v in seen:
                continue
            seen.add(v)
            try:
                e = doc.GetElement(i)
                if e is None or isinstance(e, ElementType) or e.ViewSpecific:
                    continue
                cat = e.Category
                if cat is None or cat.CategoryType != CategoryType.Model:
                    continue
                if own is not None:
                    b = e.get_BoundingBox(None)
                    if b is None or b.Max.X < own[0] or b.Min.X > own[3] or \
                            b.Max.Y < own[1] or b.Min.Y > own[4] or \
                            b.Max.Z < own[2] or b.Min.Z > own[5]:
                        continue
            except Exception:
                continue
            out.append(e)
        return out

    def _geometry(self, elems, tf):
        """Solids and meshes of *elems* (a linked model's), moved by *tf*."""
        DB = self.DB
        opt = DB.Options()
        try:
            opt.DetailLevel = DB.ViewDetailLevel.Fine
        except Exception:
            pass
        out = []

        def walk(geo):
            if geo is None:
                return
            for g in geo:
                try:
                    if isinstance(g, DB.Solid):
                        # open shells (volume 0) too: if Revit refuses them
                        # as a solid they are copied as triangles
                        if g.Faces.Size > 0:
                            out.append(DB.SolidUtils.CreateTransformed(g, tf))
                    elif isinstance(g, DB.Mesh):
                        if g.NumTriangles > 0:
                            out.append(g.get_Transformed(tf))
                    elif isinstance(g, DB.GeometryInstance):
                        walk(g.GetInstanceGeometry())
                    elif isinstance(g, DB.GeometryElement):
                        walk(g)
                except Exception:
                    continue
        for e in elems:
            try:
                walk(e.get_Geometry(opt))
            except Exception:
                continue
        return out

    def _copy_linked(self, elems, tf):
        """Temporary DirectShape of linked elements in the host; its id, or
        None when they have no 3D geometry of their own."""
        DB = self.DB
        geo = self._geometry(elems, tf)
        if not geo:
            return None
        cid = None
        try:
            c = elems[0].Category.Id
            if element_id_value(c) < 0:       # built-in: same id in the host
                cid = c
        except Exception:
            cid = None
        try:
            if cid is None or not DB.DirectShape.IsValidCategoryId(cid, self.doc):
                cid = DB.ElementId(DB.BuiltInCategory.OST_GenericModel)
        except Exception:
            cid = DB.ElementId(DB.BuiltInCategory.OST_GenericModel)
        ds = DB.DirectShape.CreateElement(self.doc, cid)
        lst = self._List[DB.GeometryObject]()
        for g in geo:
            lst.Add(g)
        try:
            ds.SetShape(lst)
        except Exception:
            ok = 0
            for g in geo:                     # keep what Revit accepts
                if self._append(ds, g):
                    ok += 1
                    continue
                # a solid Revit refuses (open, or invalid for a
                # DirectShape): its faces as triangles
                if isinstance(g, DB.Solid):
                    for f in g.Faces:
                        try:
                            m = f.Triangulate()
                        except Exception:
                            m = None
                        if m is not None and self._append(ds, m):
                            ok += 1
            if not ok:
                self.doc.Delete(ds.Id)
                return None
        self.copies += 1
        return ds.Id

    def _append(self, ds, g):
        one = self._List[self.DB.GeometryObject]()
        one.Add(g)
        try:
            ds.AppendShape(one)
            return True
        except Exception:
            return False

    def _hide_around(self, box, keep):
        """Hide every host element whose box meets *box*, except *keep*."""
        DB = self.DB
        ids = self._List[DB.ElementId]()
        hidden = []
        try:
            flt = DB.BoundingBoxIntersectsFilter(DB.Outline(box.Min, box.Max))
            col = DB.FilteredElementCollector(self.doc).WherePasses(flt) \
                .WhereElementIsNotElementType()
        except Exception:
            return
        for e in col:
            try:
                v = element_id_value(e.Id)
                if v in keep or v in self._hidden_once or e.ViewSpecific:
                    continue
                if not e.CanBeHidden(self.view):
                    continue
            except Exception:
                continue
            ids.Add(e.Id)
            hidden.append(e.Id)
        if ids.Count:
            self.view.HideElements(ids)
        self._hidden = hidden

    def _reset(self):
        """Undo the previous picture's hiding and copy (same transaction)."""
        DB = self.DB
        if self._hidden:
            ids = self._List[DB.ElementId]()
            for i in self._hidden:
                ids.Add(i)
            try:
                self.view.UnhideElements(ids)
            except Exception:
                pass
            self._hidden = []
        if self._copy_id is not None:
            try:
                self.doc.Delete(self._copy_id)
            except Exception:
                pass
            self._copy_id = None

    # -- one picture ----------------------------------------------------------
    def _crop_to(self, box):
        """Crop box of the view around *box* (model coordinates): its 8
        corners in view coordinates, plus a margin, widened to the picture's
        4:3, crop on and its frame hidden."""
        DB = self.DB
        cb = self.view.CropBox
        inv = cb.Transform.Inverse
        us, vs = [], []
        for x in (box.Min.X, box.Max.X):
            for y in (box.Min.Y, box.Max.Y):
                for z in (box.Min.Z, box.Max.Z):
                    q = inv.OfPoint(DB.XYZ(x, y, z))
                    us.append(q.X)
                    vs.append(q.Y)
        w = max(max(us) - min(us), 1e-3)
        h = max(max(vs) - min(vs), 1e-3)
        cu = (max(us) + min(us)) / 2.0
        cv = (max(vs) + min(vs)) / 2.0
        w *= 1.0 + 2 * PICTURE_CROP_PAD
        h *= 1.0 + 2 * PICTURE_CROP_PAD
        aspect = float(PICTURE_W) / PICTURE_H
        if w / h < aspect:
            w = h * aspect
        else:
            h = w / aspect
        cb.Min = DB.XYZ(cu - w / 2.0, cv - h / 2.0, cb.Min.Z)
        cb.Max = DB.XYZ(cu + w / 2.0, cv + h / 2.0, cb.Max.Z)
        self.view.CropBox = cb
        self.view.CropBoxActive = True
        try:
            self.view.CropBoxVisible = False
        except Exception:
            pass

    def _box(self, belong, tf):
        """Section box: the boxes of *belong* in host coordinates + 10 %
        (at least 15 mm)."""
        DB = self.DB
        pts = []
        for e in belong:
            try:
                b = e.get_BoundingBox(None)
            except Exception:
                b = None
            if b is None:
                continue
            btf = getattr(b, "Transform", None)
            for x in (b.Min.X, b.Max.X):
                for y in (b.Min.Y, b.Max.Y):
                    for z in (b.Min.Z, b.Max.Z):
                        p = DB.XYZ(x, y, z)
                        if btf is not None:
                            try:
                                p = btf.OfPoint(p)
                            except Exception:
                                pass
                        if tf is not None:
                            p = tf.OfPoint(p)
                        pts.append(p)
        lo = [min(p.X for p in pts), min(p.Y for p in pts), min(p.Z for p in pts)]
        hi = [max(p.X for p in pts), max(p.Y for p in pts), max(p.Z for p in pts)]
        size = max(hi[0] - lo[0], hi[1] - lo[1], hi[2] - lo[2])
        # feet: a little context; small (a 100 mm diffuser fills the picture)
        m = max(0.05, 0.10 * size)
        box = DB.BoundingBoxXYZ()
        box.Min = DB.XYZ(lo[0] - m, lo[1] - m, lo[2] - m)
        box.Max = DB.XYZ(hi[0] + m, hi[1] + m, hi[2] + m)
        return box

    def take(self, entry):
        """(picture file, '') or (None, why not)."""
        DB = self.DB
        src = self.sources[entry.src]
        tf = None
        if not src.is_host:
            tf = self._link_transform(src)
            if tf is None:
                return None, u"position of the linked model unknown"
        cands = []
        for e in entry.samples:
            try:
                if e.get_BoundingBox(None) is not None:
                    cands.append(e)
            except Exception:
                continue
        if not cands:
            return None, u"no 3D extent (not a model element)"
        t = DB.Transaction(self.doc, u"AVA picture")
        try:
            t.Start()
            self._reset()
            elem = belong = None
            if src.is_host:
                elem = cands[0]
                belong = self._belongs(elem, src.doc)
                keep = set(element_id_value(e.Id) for e in belong)
            else:
                # the first sample whose geometry can be copied
                for e in cands:
                    bl = self._belongs(e, src.doc)
                    cid = self._copy_linked(bl, tf)
                    if cid is not None:
                        elem, belong = e, bl
                        self._copy_id = cid
                        break
                if elem is None:
                    t.Commit()
                    return None, u"no 3D geometry of its own (drawn as part " \
                                 u"of another element, or 2D only)"
                keep = set([element_id_value(self._copy_id)])
            entry.sample_eid = safe_str(element_id_value(elem.Id))
            box = self._box(belong, tf)
            self._hide_around(box, keep)
            self.view.SetSectionBox(box)
            # the zoom: FitToPage frames the crop box (the section box only
            # cuts the model away, the frame stays the whole model)
            self._crop_to(box)
            t.Commit()
        except Exception as ex:
            try:
                if t.HasStarted() and not t.HasEnded():
                    t.RollBack()
            except Exception:
                pass
            self._hidden = []
            self._copy_id = None
            return None, u"view not set ({0})".format(safe_error_msg(ex))
        for f in IO.Directory.GetFiles(self.tmp):
            try:
                IO.File.Delete(f)
            except Exception:
                pass
        opts = DB.ImageExportOptions()
        opts.ExportRange = DB.ExportRange.SetOfViews
        ids = self._List[DB.ElementId]()
        ids.Add(self.view.Id)
        opts.SetViewsAndSheets(ids)
        opts.FilePath = IO.Path.Combine(self.tmp, u"pic")
        opts.HLRandWFViewsFileType = DB.ImageFileType.PNG
        opts.ShadowViewsFileType = DB.ImageFileType.PNG
        opts.ImageResolution = DB.ImageResolution.DPI_150
        opts.ZoomType = DB.ZoomFitType.FitToPage
        opts.FitDirection = DB.FitDirectionType.Horizontal
        opts.PixelSize = PICTURE_EXPORT_PX
        try:
            self.doc.ExportImage(opts)
        except Exception as ex:
            return None, u"export failed ({0})".format(safe_error_msg(ex))
        files = [f for f in IO.Directory.GetFiles(self.tmp)
                 if safe_str(f).lower().endswith((u".png", u".jpg", u".bmp"))]
        if not files:
            return None, u"Revit wrote no picture"
        self._n += 1
        try:
            out, filled = normalize_picture(files[0], IO.Path.Combine(
                self.folder, u"p{0:05d}".format(self._n)))
        except Exception as ex:
            return None, u"picture not converted ({0})".format(
                safe_error_msg(ex))
        if filled <= 0.0:
            try:
                IO.File.Delete(out)
            except Exception:
                pass
            return None, u"nothing visible in 3D (no geometry of its own, " \
                         u"or 2D only)"
        return out, u""


# =============================================================================
# 10  WORKBOOK BUILDER
# =============================================================================
LAYOUT_PER_CATEGORY = u"per_category"
LAYOUT_SHEET_LINK = u"sheet_link"
LAYOUT_ONE_SHEET = u"one_sheet"
LAYOUT_LABELS = {LAYOUT_PER_CATEGORY: u"Sheet per category",
                 LAYOUT_SHEET_LINK: u"Sheet Link layout (import-ready)",
                 LAYOUT_ONE_SHEET: u"All on one sheet"}
PARAMS_ALL = u"all"
PARAMS_IDENTITY = u"identity"
PARAMS_PICKED = u"picked"
PARAM_LABELS = {PARAMS_ALL: u"All parameters", PARAMS_IDENTITY: u"Identity only",
                PARAMS_PICKED: u"Picked list"}

SHEET_SUMMARY = u"Summary"
SHEET_CHECKS = u"Checks"
SHEET_INDEX = u"Parameter Index"
SHEET_BOQ = u"BOQ"
SHEET_COUNTS = u"Value Counts"
SHEET_PICTURES = u"Type Catalogue"
SHEET_QUALITY = u"Data Quality"
SHEET_MATERIALS = u"Material Takeoff"
SHEET_ALL = u"All Elements"
SHEET_METHOD = u"Method & Assumptions"
SHEET_LOG = u"Export Log"
RESERVED_SHEETS = [SHEET_SUMMARY, SHEET_CHECKS, SHEET_INDEX, SHEET_BOQ,
                   SHEET_COUNTS, SHEET_PICTURES, SHEET_ALL, SHEET_METHOD,
                   SHEET_LOG, SHEET_QUALITY, SHEET_MATERIALS]
BACK_TEXT = u"← Summary"
VALUE_COUNT_MAX_DISTINCT = 50
VALUE_COUNT_MAX_ROWS = 20000
INDEX_SAMPLE_ROWS = 300
QUALITY_MAX_ROWS = 5000       # findings listed (all are counted)
QUALITY_IDS = 20              # element ids named per finding


class ExportOptions(object):
    def __init__(self):
        self.boq = True
        self.index = True
        self.value_counts = False
        self.ifc = False
        self.skip_center_lines = True
        self.open_when_done = True
        self.per_link = False
        self.drop_empty = True
        self.pictures = False         # Type Catalogue with 3D pictures
        self.element_data = True      # id, place, level, host, room ...
        self.quality = True           # Data Quality sheet
        self.materials = False        # Material Takeoff sheet

    def to_dict(self):
        return dict((k, bool(v)) for k, v in self.__dict__.items())

    def load(self, d):
        for k in self.__dict__.keys():
            if k in (d or {}):
                setattr(self, k, bool(d[k]))


class ExportJob(object):
    def __init__(self):
        self.sources = []
        self.src_indices = [0]
        self.collection = None
        self.categories = []
        self.layout = LAYOUT_PER_CATEGORY
        self.param_mode = PARAMS_ALL
        self.shared_keys = []
        self.custom = {}
        self.filters = [None, None, None]
        self.options = ExportOptions()
        self.units = None
        self.out_path = u""
        self.scope = SCOPE_MODEL
        self.scope_label = u"Whole model"
        self.filter_label = u"None"
        self.model_title = u""


def sanitize_sheet_name(name, used):
    s = u"".join(ch for ch in safe_str(name)
                 if ch not in u"[]:*?/\\" and ord(ch) >= 32).strip().strip(u"'")
    if not s:
        s = u"Unnamed"
    s = s[:31].rstrip().rstrip(u"'")
    cand = s
    k = 2
    # 'History' is reserved by Excel (the file would need a repair)
    low = set(u.lower() for u in used) | set([u"history"])
    while cand.lower() in low:
        suf = u" ({0})".format(k)
        cand = s[:31 - len(suf)].rstrip() + suf
        k += 1
    used.append(cand)
    return cand


def wanted_keys(job, ci):
    """Keys the export of a category reads: None = every parameter."""
    if job.param_mode == PARAMS_ALL:
        return None
    if job.param_mode == PARAMS_IDENTITY:
        return []
    return list(job.custom[ci.name] if ci.name in job.custom
                else job.shared_keys)


def columns_for(job, ci, cp=None):
    """The columns of a category in their final order.  *cp*: the parameters
    met while reading (default: the ones the picker found)."""
    cp = cp if cp is not None else ci.params
    if cp is None:
        return []
    data = [k for k in cp.order if CATALOGUE[k].origin == ORIGIN_ELEMENT]
    want = wanted_keys(job, ci)
    if want is None:
        keys = [k for k in cp.default_keys() if k not in IDENTITY_DUP_KEYS]
    else:
        keys = []
        for k in resolve_keys(want, cp.kinds):
            keys.append(k)
            # what belongs to it: '[Type]' and '[2]' columns
            keys.extend(x for x in cp.order if x.startswith(k + KEY_TYPE) or
                        x.startswith(k + KEY_DUP))
        keys += data
    seen = set()
    out = []
    for k in keys:
        if k in seen or k not in CATALOGUE:
            continue
        seen.add(k)
        out.append(CATALOGUE[k])
    if job.layout == LAYOUT_SHEET_LINK:
        def grp(c):
            if c.origin == ORIGIN_ELEMENT:
                return 3                  # after the parameters, as elsewhere
            if c.read_only:
                return 0
            return 1 if cp.kind_text(c.key) == u"Type" else 2
        out = [c for _i, c in sorted(enumerate(out),
                                      key=lambda t: (grp(t[1]), t[0]))]
    return out


def kind_word(col, cp):
    if col.read_only:
        return u"Read-only"
    return u"Type" if cp.kind_text(col.key) == u"Type" else u"Instance"


def param_headers(cols, units, reserved=()):
    """Header per column: name (unit).  Names that clash (with each other or
    with the identity columns) get the origin in brackets; if that still
    clashes, the built-in parameter name or the start of the GUID."""
    heads = []
    for c in cols:
        h = c.name
        if c.storage_name == u"Double":
            rule = units.rule_for(c.spec)
            if rule.symbol:
                h = u"{0} ({1})".format(c.name, rule.symbol)
        heads.append(h + c.suffix)
    taken = set(r.lower() for r in reserved)
    counts = {}
    for h in heads:
        counts[h.lower()] = counts.get(h.lower(), 0) + 1
    first = []
    for h, c in zip(heads, cols):
        if counts[h.lower()] > 1 or h.lower() in taken:
            h = u"{0} [{1}]".format(h, c.origin)
        first.append(h)
    counts2 = {}
    for h in first:
        counts2[h.lower()] = counts2.get(h.lower(), 0) + 1
    out = []
    used = set(taken)
    for h0, h, c in zip(heads, first, cols):
        if counts2[h.lower()] > 1:
            ident = c.bip_name if c.bip is not None else (
                c.guid_text[:8] if c.guid is not None else
                u"{0}, {1}".format(c.origin, u"Yes/No" if c.is_yesno
                                   else c.storage_name))
            h = u"{0} [{1}]".format(h0, ident)
        base = h
        k = 2
        while h.lower() in used:
            h = u"{0} [{1}]".format(base, k)
            k += 1
        used.add(h.lower())
        out.append(h)
    return out


class SheetStat(object):
    """What one data sheet holds (for Summary, Checks, Index, BOQ, Counts)."""

    def __init__(self, name, category, first_row):
        self.name = name
        self.category = category
        self.first_row = first_row
        self.rows = 0
        self.columns = 0
        self.last_row = first_row - 1


class ColumnTrack(object):
    """Per data column: filled count and (capped) distinct values."""

    def __init__(self, header, tracked):
        self.header = header             # parameters: known after reading
        self.col_index = None            # final 1-based column, None = left out
        self.filled = 0
        self.tracked = tracked
        self.values = {}             # key -> [display, count]
        self.too_many = False

    def add(self, v):
        if v is None or v == u"":
            return
        self.filled += 1
        if not self.tracked or self.too_many:
            return
        if isinstance(v, _string_types):
            key = (u"s", v.lower())
        else:
            key = (u"n", float(v))
        hit = self.values.get(key)
        if hit is None:
            if len(self.values) >= VALUE_COUNT_MAX_DISTINCT:
                self.too_many = True
                self.values = {}
                return
            self.values[key] = [v, 1]
        else:
            hit[1] += 1


class CategoryResult(object):
    def __init__(self, ci):
        self.ci = ci
        self.cp = None               # CategoryParams met while reading
        self.cols = []               # PCol in final order
        self.written_rows = 0
        self.expected = 0
        self.sheets = []             # SheetStat (several if over row limit)
        self.param_tracks = []       # ColumnTrack per column of cols
        self.count_tracks = []       # the ones Value Counts lists
        self.code_col = 0
        self.len_col = 0
        self.area_col = 0
        self.vol_col = 0
        self.cat_col = 0             # one-sheet layout: Category column
        self.boq = {}                # code -> [category, fam, type, size, n, len, area, vol, n_len, n_area, n_vol]
        self.boq_order = []
        self.unit = boq_unit(ci)
        self.in_boq = self.unit is not None
        self.src_seen = set()        # source indices that gave rows
        self.dropped = []            # PCol left out (empty for every element)


class QualityLog(object):
    """Findings about the model data, collected while the rows are read.
    Information for the engineer: a finding is not an export error."""

    def __init__(self):
        self.marks = {}         # (category, source, mark) -> [count, ids]
        self.places = {}        # (cat, src, fam, type, type id, place) -> same
        self.others = {}        # (finding, cat, src, fam, type, detail) -> same
        self.facets = FacetReader()

    @staticmethod
    def _put(d, key, eid):
        hit = d.get(key)
        if hit is None:
            d[key] = [1, [eid]]
        else:
            hit[0] += 1
            if len(hit[1]) < QUALITY_IDS:
                hit[1].append(eid)

    @staticmethod
    def _no_level(e):
        """No level in LevelId nor ReferenceLevel (pipes, ducts, beams)."""
        try:
            return element_id_value(getattr(e, "LevelId", None)) == -1 and \
                getattr(e, "ReferenceLevel", None) is None
        except Exception:
            return False

    def add(self, src, r, res):
        """One element.  *res*: CategoryResult."""
        cat = res.ci.name
        e = r.elem
        put = self._put
        if res.ci.group == u"Model":
            mark = _param_text(e, _P_MARK)
            if mark:
                put(self.marks, (cat, src.index, mark), r.eid_text)
            a, b = ElementData.points(e)
            if a is not None:
                # feet to 1/300 ft = about 1 mm
                def mm(p):
                    return (int(round(p.X * 300)), int(round(p.Y * 300)),
                            int(round(p.Z * 300)))
                ends = [mm(a)] + ([mm(b)] if b is not None else [])
                # walls stacked on one line differ only in the base offset
                off = _param_text(e, _P_BASE_OFFSET) if b is not None else u""
                put(self.places, (cat, src.index, r.family, r.type, r.type_id,
                                  tuple(sorted(ends)), off), r.eid_text)
                if self._no_level(e):
                    host = _param_text(e, _P_FREE_HOST)
                    put(self.others, (
                        u"No level (cannot be listed per storey)", cat,
                        src.index, r.family, r.type,
                        u"Host: " + host if host else u""), r.eid_text)
        try:
            pid = getattr(e, "DemolishedPhaseId", None)
        except Exception:
            pid = None
        if element_id_value(pid) != -1:
            name = elem_name(src.doc.GetElement(pid))
            put(self.others, (u"Demolished element exported", cat, src.index,
                              u"", u"", u"Demolished in: " + name), r.eid_text)
        opt = self.facets.option(src, e)
        if opt != MAIN_MODEL:
            put(self.others, (u"Element of a design option exported", cat,
                              src.index, u"", u"", opt), r.eid_text)
        unit = res.unit
        q = {u"m": 0, u"m²": 1}.get(unit)
        if q is not None and r.qty[q] is not None and r.qty[q] <= 0:
            put(self.others, (u"Zero {0} (not placed, not enclosed?)".format(
                (u"length", u"area")[q]), cat, src.index, r.family, r.type,
                u""), r.eid_text)

    def findings(self, sources):
        """[(finding, category, source, family, type, detail, n, ids)]"""
        out = []
        for (cat, si, mark), (n, ids) in self.marks.items():
            if n > 1:
                out.append((u"Same Mark on several elements", cat,
                            sources[si].label, u"", u"", u"Mark: " + mark, n,
                            ids))
        for k, (n, ids) in self.places.items():
            if n > 1:
                out.append((u"Same type at the same place (duplicate?)", k[0],
                            sources[k[1]].label, k[2], k[3],
                            u"Insertion point / ends equal to about 1 mm", n,
                            ids))
        for (what, cat, si, fam, typ, det), (n, ids) in self.others.items():
            out.append((what, cat, sources[si].label, fam, typ, det, n, ids))
        out.sort(key=lambda x: (x[0], x[1].lower(), -x[6], x[5]))
        return out


class WorkbookBuilder(object):
    def __init__(self, job, sources_in_book, log, progress=None,
                 cancelled=None):
        self.job = job
        self.src_set = set(sources_in_book)
        self.log = log
        self.progress = progress
        self.cancelled = cancelled or (lambda: False)
        self.units = job.units
        self.unit_check = UnitCheck()
        self.used_names = list(RESERVED_SHEETS)
        self.results = []
        self.started = time.time()
        self.show_source = len(self.src_set) > 1 or any(
            not job.sources[i].is_host for i in self.src_set)
        self.left_out = []
        self.total_elements = 0
        self.done_elements = 0
        self.max_cols_used = 0
        self.max_rows_used = 0
        self._items_cache = {}
        # Type Catalogue (option): one entry per category + model + type
        self.want_pictures = bool(getattr(job.options, "pictures", False))
        self.types = {}
        self.type_entries = []
        self.pic_taker = None
        self.pic_note = u""
        self.pic_folder = None
        self.pic_seconds = 0.0
        self.want_quality = bool(job.options.quality)
        self.quality = QualityLog()
        self.want_materials = bool(job.options.materials)
        self.materials = {}          # (cat, fam, type, material, kind) -> [..]
        self.material_seconds = 0.0
        self._mat_cats = {}
        self._mat_names = {}

    # -- helpers ----------------------------------------------------------------
    def _tick(self, text):
        if self.progress is None:
            return
        total = max(1, self.total_elements)
        share = 0.85 if self.want_pictures else 1.0    # rest: the pictures
        self.progress(min(0.98, share * self.done_elements / float(total)),
                      text)

    def _track_type(self, res, r, ordinal):
        """Type Catalogue: count the element under its type; keep the first
        three elements as picture candidates and the first row's position."""
        key = (res.ci.name, r.src, r.type_id)
        te = self.types.get(key)
        if te is None:
            te = TypeEntry(res, r, ordinal)
            self.types[key] = te
        te.count += 1
        if len(te.samples) < 3 and r.elem is not None:
            te.samples.append(r.elem)

    @staticmethod
    def _timing_text(reader, before):
        """'; 48 type(s) - set-up 0.4 s, values 1.2 s, quantities 30.1 s,
        IFC 0.0 s' since *before* = (types, reader.timing())."""
        t0 = before[1]
        t1 = reader.timing()
        return (u"; {0} type(s) - set-up {1:.1f} s, values {2:.1f} s, "
                u"quantities {3:.1f} s, IFC {4:.1f} s, element data {5:.1f} s"
                .format(reader.types_n - before[0], t1[0] - t0[0],
                        t1[1] - t0[1], t1[2] - t0[2], t1[3] - t0[3],
                        t1[4] - t0[4]))

    def _analyse(self, res, r):
        """Per element, for the analysis sheets."""
        if self.want_quality:
            try:
                self.quality.add(self.job.sources[r.src], r, res)
            except Exception as ex:
                self.log.problem(res.ci.name, r.eid_text, u"",
                                 u"Data Quality: " + safe_error_msg(ex))
        if self.want_materials:
            t0 = _ticks()
            self._take_materials(res, r)
            self.material_seconds += (_ticks() - t0) * _TICK_S

    def _take_materials(self, res, r):
        """Material areas and volumes Revit reports for the element
        (GetMaterialArea / GetMaterialVolume), body and paint apart."""
        e = r.elem
        ok = self._mat_cats.get(res.ci.name)
        if ok is None:
            try:
                ok = bool(e.Category.HasMaterialQuantities)
            except Exception:
                ok = False
            ok = ok and res.ci.group == u"Model"
            self._mat_cats[res.ci.name] = ok
        if not ok:
            return
        for paint in (False, True):
            try:
                ids = list(e.GetMaterialIds(paint))
            except Exception as ex:
                self.log.problem(res.ci.name, r.eid_text, u"",
                                 u"Materials not read: " + safe_error_msg(ex))
                return
            for mid in ids:
                try:
                    k = (r.src, element_id_value(mid))
                    name = self._mat_names.get(k)
                    if name is None:
                        name = elem_name(self.job.sources[r.src].doc
                                         .GetElement(mid)) or safe_str(k[1])
                        self._mat_names[k] = name
                    # UnitRule.convert: internal square / cubic feet to m2 / m3
                    a = self.units.fixed(u"SquareMeters", u"m²").convert(
                        e.GetMaterialArea(mid, paint))
                    v = 0.0 if paint else self.units.fixed(
                        u"CubicMeters", u"m³").convert(e.GetMaterialVolume(mid))
                except Exception as ex:
                    self.log.problem(res.ci.name, r.eid_text, u"",
                                     u"Material quantity not read: " +
                                     safe_error_msg(ex))
                    continue
                key = (res.ci.name, r.family, r.type, name,
                       u"Paint" if paint else u"Body")
                line = self.materials.get(key)
                if line is None:
                    line = [0, 0.0, 0.0]
                    self.materials[key] = line
                line[0] += 1
                line[1] += a
                line[2] += v

    def _items(self, ci):
        """Elements of a category in this workbook (filters and sources),
        worked out once per category."""
        hit = self._items_cache.get(ci.name)
        if hit is None:
            src_set = self.src_set
            hit = [it for it in filtered_items(ci, self.job.filters)
                   if it[0] in src_set]
            self._items_cache[ci.name] = hit
        return hit

    def _identity_headers(self):
        L = self.job.layout
        o = self.job.options
        if L == LAYOUT_SHEET_LINK:
            h = [u"ElementID", u"Family", u"Type"]
            if self.show_source:
                h.append(u"Source Link")
        elif L == LAYOUT_ONE_SHEET:
            h = [u"ElementID"]
            if self.show_source:
                h.append(u"Source")
            h += [u"Category", u"Family", u"Type"]
        else:
            h = [u"ElementID"]
            if self.show_source:
                h.append(u"Source")
            h += [u"Family", u"Type"]
        if o.ifc:
            h.append(u"IFC Class")
        if L == LAYOUT_ONE_SHEET:
            h += [u"Length (m)", u"Area (m²)", u"Volume (m³)"]
        return h

    def _identity_values(self, r, ci):
        L = self.job.layout
        src_label = self.job.sources[r.src].label
        if L == LAYOUT_SHEET_LINK:
            v = [r.eid_text, r.family, r.type]
            if self.show_source:
                v.append(src_label)
        elif L == LAYOUT_ONE_SHEET:
            v = [r.eid_text]
            if self.show_source:
                v.append(src_label)
            v += [ci.name, r.family, r.type]
        else:
            v = [r.eid_text]
            if self.show_source:
                v.append(src_label)
            v += [r.family, r.type]
        if self.job.options.ifc:
            v.append(r.ifc)
        if L == LAYOUT_ONE_SHEET:
            v += list(r.qty)
        return v

    def _boq_code(self, res, r, prefix):
        # Length / area categories: an element without that quantity (e.g.
        # insulation on a fitting) goes on its own line, counted in pieces.
        unit = res.unit
        if unit == u"m" and r.qty[0] is None:
            unit = u"pcs"
        elif unit == u"m²" and r.qty[1] is None:
            unit = u"pcs"
        key = (r.family, r.type, r.size, unit)
        line = res.boq.get(key)
        if line is None:
            code = u"{0}-{1:03d}".format(prefix, len(res.boq_order) + 1)
            line = [code, res.ci.name, r.family, r.type, r.size, 0, 0.0, 0.0,
                    0.0, 0, 0, 0, unit]
            res.boq[key] = line
            res.boq_order.append(key)
        line[5] += 1
        for i in range(3):
            q = r.qty[i]
            if q is not None:
                line[6 + i] += q
                line[9 + i] += 1
        return line[0]

    # -- data sheets ------------------------------------------------------------
    def _open_data_sheet(self, book, base_name, res, headers, kinds, part):
        name = sanitize_sheet_name(base_name if part == 1 else
                                   u"{0} ({1})".format(base_name, part),
                                   self.used_names)
        sw = book.reserve(name)
        L = self.job.layout
        first = 4 if L == LAYOUT_SHEET_LINK else 2
        st = SheetStat(name, res.ci.name if (L != LAYOUT_ONE_SHEET and res is not None)
                       else u"", first)
        st.columns = len(headers)
        return sw, st

    def _begin_data_sheet(self, sw, st, headers, kinds, sample, caption):
        L = self.job.layout
        numeric = set(i for i, h in enumerate(headers) if h.endswith(u")")
                      and u"(" in h)
        widths = column_widths(headers, sample, numeric)
        widths.append(14.0)
        freeze_col = 1
        if L == LAYOUT_SHEET_LINK:
            sw.begin(widths, freeze_row=3, freeze_col=freeze_col)
            sw.row(1, [(1, u"link", (BACK_TEXT, u"{0}!A1".format(
                quote_sheet(SHEET_SUMMARY))), S_LINK),
                (2, u"s", caption, S_CAPTION)], ht=20)
            cells = []
            for i, k in enumerate(kinds):
                style = {u"Identity": S_KIND_IDENTITY,
                         u"Read-only": S_KIND_READONLY,
                         u"Type": S_KIND_TYPE}.get(k, S_KIND_INSTANCE)
                cells.append((i + 1, u"s", k, style))
            sw.row(2, cells, ht=18)
            sw.row(3, [(i + 1, u"s", h, S_HEADER) for i, h in
                       enumerate(headers)], ht=header_height(headers, widths))
        else:
            sw.begin(widths, freeze_row=1, freeze_col=freeze_col)
            cells = [(i + 1, u"s", h, S_HEADER) for i, h in enumerate(headers)]
            cells.append((len(headers) + 1, u"link", (BACK_TEXT, u"{0}!A1".format(
                quote_sheet(SHEET_SUMMARY))), S_LINK))
            sw.row(1, cells, ht=header_height(headers, widths))

    def _end_data_sheet(self, sw, st, ncols):
        hr = st.first_row - 1
        sw.end(autofilter=(hr, 1, max(hr, st.last_row), ncols),
               print_rows=(hr, hr))
        self.max_rows_used = max(self.max_rows_used, st.last_row)
        self.max_cols_used = max(self.max_cols_used, ncols)

    def _write_spooled(self, book, base_name, res, spool, keep, headers,
                       kinds, caption, num2, on_row=None):
        """Second pass: rows from the spool, only the kept columns, split into
        further sheets beyond the Excel row limit."""
        k_heads = [headers[i] for i in keep]
        k_kinds = [kinds[i] for i in keep] if kinds else []
        gen = spool.rows()
        sample = []
        width = max(keep) + 1

        def pick(row):
            # rows written before a column was met are shorter
            if len(row) < width:
                row = row + [None] * (width - len(row))
            return [row[i] for i in keep]
        for row in gen:
            sample.append(pick(row))
            if len(sample) >= INDEX_SAMPLE_ROWS:
                break
        part = 1
        sw, st = self._open_data_sheet(book, base_name, res, k_heads, k_kinds,
                                       part)
        self._begin_data_sheet(sw, st, k_heads, k_kinds, sample, caption)
        sheets = []

        def emit(vals, holder):
            sw_, st_ = holder
            if st_.last_row >= XL_MAX_ROWS:
                if on_row is not None:
                    # one-sheet layout: no second sheet; the row is reported
                    on_row(vals, False)
                    return
                self._end_data_sheet(sw_, st_, len(k_heads))
                sheets.append(st_)
                holder[1] = None
                n = len(sheets) + 1
                sw_, st_ = self._open_data_sheet(book, base_name, res, k_heads,
                                                 k_kinds, n)
                self._begin_data_sheet(sw_, st_, k_heads, k_kinds, [vals],
                                       caption)
                holder[0], holder[1] = sw_, st_
            st_.last_row += 1
            st_.rows += 1
            sw_.data_row(st_.last_row, vals, st_.rows % 2 == 0, num2)
            if on_row is not None:
                on_row(vals, True)
        holder = [sw, st]
        for vals in sample:
            emit(vals, holder)
        n = 0
        for row in gen:
            emit(pick(row), holder)
            n += 1
            if (n & 4095) == 0:
                self._tick(u"{0}: writing row {1}".format(base_name, fmt_int(n)))
        self._end_data_sheet(holder[0], holder[1], len(k_heads))
        sheets.append(holder[1])
        return sheets, len(k_heads)

    def _grid(self, ci):
        """Column grid of a category for this job."""
        return ColumnGrid(wanted_keys(self.job, ci), IDENTITY_DUP_KEYS
                          if self.job.param_mode == PARAMS_ALL else ())

    def _final_columns(self, res, grid):
        """Fills res.cp / res.cols once every element is read."""
        gone = grid.unused()
        cp = CategoryParams()
        for k in grid.cp.order:
            if k not in gone:
                cp.order.append(k)
                cp.kinds[k] = grid.cp.kinds[k]
        res.cp = cp
        res.cols = columns_for(self.job, res.ci, cp)

    def _fit_columns(self, cols, limit, category):
        if len(cols) <= limit:
            return cols
        self.log.problem(category, u"", u"", u"{0} parameter columns with a "
                         u"value: cut to the Excel column limit ({1})".format(
                             fmt_int(len(cols)), fmt_int(limit)))
        return cols[:limit]

    def write_category(self, book, ci, reader, prefix):
        """Per-category layouts: one sheet (or more beyond the row limit).
        One pass over the elements fills the spool; columns are added as
        parameters are met, then put in order for the sheet."""
        t0 = time.time()
        items = self._items(ci)
        ident = self._identity_headers()
        n_ident = len(ident)
        res = CategoryResult(ci)
        res.expected = len(items)
        want_boq = self.job.options.boq and res.in_boq
        # spool: identity, BOQ, then the parameters as they are met
        fixed = ident + ([u"BOQ Code", u"BOQ Length (m)", u"BOQ Area (m²)",
                          u"BOQ Volume (m³)"] if want_boq else [])
        n_fixed = len(fixed)
        vc = self.job.options.value_counts
        tracks = [ColumnTrack(h, vc and 0 < i < n_ident)
                  for i, h in enumerate(fixed)]
        grid = self._grid(ci)
        before = (reader.types_n, reader.timing())
        rows_iter = reader.rows(ci, items, grid, cancelled=self.cancelled,
                                tick=lambda n: self._tick(
                                    u"{0}: reading {1} of {2}".format(
                                        ci.name, fmt_int(n), fmt_int(len(items)))))
        spool = RowSpool()
        try:
            for r in rows_iter:
                res.src_seen.add(r.src)
                vals = self._identity_values(r, ci)
                if want_boq:
                    vals += [self._boq_code(res, r, prefix)] + list(r.qty)
                vals += r.values
                if self.want_pictures:
                    self._track_type(res, r, spool.count)
                self._analyse(res, r)
                while len(tracks) < len(vals):
                    tracks.append(ColumnTrack(u"", vc))
                for t, v in zip(tracks, vals):
                    if v is None or v == u"":
                        continue
                    if t.tracked:
                        t.add(v)
                    else:
                        t.filled += 1
                spool.write(vals)
                self.done_elements += 1
            if self.cancelled():
                spool.delete()
                return None
            t_read = time.time() - t0
            self._final_columns(res, grid)
            cols = res.cols
            while len(tracks) < n_fixed + len(grid.cols):
                tracks.append(ColumnTrack(u"", vc))
            res.param_tracks = [tracks[n_fixed + grid.pos[c.key]]
                                for c in cols]
            for t, h in zip(res.param_tracks,
                            param_headers(cols, self.units, reserved=ident)):
                t.header = h
            kept = [i for i, t in enumerate(res.param_tracks)
                    if t.filled or not self.job.options.drop_empty]
            kept = self._fit_columns(kept, XL_MAX_COLS - 20, ci.name)
            keep = list(range(n_ident)) + \
                [n_fixed + grid.pos[cols[i].key] for i in kept] + \
                list(range(n_ident, n_fixed))
            for k, i in enumerate(keep):
                tracks[i].col_index = k + 1
            res.count_tracks = tracks[1:n_ident] + res.param_tracks
            res.dropped = [c for c, t in zip(cols, res.param_tracks)
                           if t.col_index is None]
            headers = [t.header for t in tracks]
            kinds = [u"Identity"] * len(tracks)
            for c in cols:
                kinds[n_fixed + grid.pos[c.key]] = kind_word(c, res.cp)
            num2 = set()
            if want_boq:
                res.code_col, res.len_col, res.area_col, res.vol_col = [
                    tracks[n_ident + i].col_index for i in range(4)]
                num2 = set([res.len_col, res.area_col, res.vol_col])
            t1 = time.time()
            caption = u"{0} — {1} element(s)".format(ci.name,
                                                      fmt_int(len(items)))
            res.sheets, _n = self._write_spooled(book, ci.name, res, spool, keep,
                                                 headers, kinds, caption, num2)
        finally:
            spool.delete()
        res.written_rows = sum(x.rows for x in res.sheets)
        self.results.append(res)
        self.log.info(u"{0}: {1} rows, {2} of {3} parameter columns kept, "
                      u"read {4:.1f} s, write {5:.1f} s{6}".format(
                          ci.name, fmt_int(res.written_rows),
                          len(cols) - len(res.dropped), len(cols), t_read,
                          time.time() - t1, self._timing_text(reader, before)))
        return res

    def write_one_sheet(self, book, cats, reader, prefixes):
        """All categories on one sheet: union of the columns by key."""
        t0 = time.time()
        name = SHEET_ALL
        # SHEET_ALL is reserved so that no category sheet takes it; this is
        # the sheet it is reserved for (else it became 'All Elements (2)')
        if name in self.used_names:
            self.used_names.remove(name)
        ident = self._identity_headers()
        n_ident = len(ident)
        want_boq = self.job.options.boq
        fixed = ident + ([u"BOQ Code"] if want_boq else [])
        n_fixed = len(fixed)
        q0 = n_ident - 2                     # Length column (1-based)
        cat_col = 3 if self.show_source else 2
        vc = self.job.options.value_counts
        upos = {}                            # key -> position after n_fixed
        ufilled = {}
        order = []                           # PCol, final order
        by_name = {}
        all_results = []
        spool = RowSpool()
        try:
            for ci in cats:
                items = self._items(ci)
                res = CategoryResult(ci)
                res.expected = len(items)
                res.cat_col = cat_col
                res.len_col, res.area_col, res.vol_col = q0, q0 + 1, q0 + 2
                ident_tracks = [ColumnTrack(h, vc and i > 0 and h != u"Category")
                                for i, h in enumerate(ident)]
                tracks = []
                grid = self._grid(ci)
                to_union = []                # grid position -> union position
                before = (reader.types_n, reader.timing())
                t_cat = time.time()
                rows_iter = reader.rows(ci, items, grid, cancelled=self.cancelled,
                                        tick=lambda n, _c=ci, _t=len(items):
                                        self._tick(u"{0}: reading {1} of {2}".format(
                                            _c.name, fmt_int(n), fmt_int(_t))))
                for r in rows_iter:
                    ivals = self._identity_values(r, ci)
                    while len(tracks) < len(grid.cols):
                        c = grid.cols[len(tracks)]
                        tracks.append(ColumnTrack(u"", vc))
                        to_union.append(upos.setdefault(c.key, len(upos)))
                    pvals = [None] * len(upos)
                    for t, j, v in zip(tracks, to_union, r.values):
                        if v is not None and v != u"":
                            pvals[j] = v
                            t.add(v)
                    if want_boq:
                        ivals.append(self._boq_code(res, r, prefixes[ci.name])
                                     if res.in_boq else None)
                    if self.want_pictures:
                        self._track_type(res, r, spool.count)
                    self._analyse(res, r)
                    for t, v in zip(ident_tracks, ivals):
                        t.add(v)
                    spool.write(ivals + pvals)
                    res.written_rows += 1
                    self.done_elements += 1
                if self.cancelled():
                    spool.delete()
                    return None
                while len(tracks) < len(grid.cols):
                    c = grid.cols[len(tracks)]
                    tracks.append(ColumnTrack(u"", vc))
                    to_union.append(upos.setdefault(c.key, len(upos)))
                self._final_columns(res, grid)
                res.param_tracks = [tracks[grid.pos[c.key]] for c in res.cols]
                res.ident_tracks = ident_tracks
                for c, t in zip(res.cols, res.param_tracks):
                    if c.key not in ufilled:
                        ufilled[c.key] = 0
                        order.append(c)
                    ufilled[c.key] += t.filled
                all_results.append(res)
                by_name[ci.name] = res
                self.log.info(u"  {0}: {1} rows, {2} parameter columns, read "
                              u"{3:.1f} s{4}".format(
                                  ci.name, fmt_int(res.written_rows),
                                  len(res.cols), time.time() - t_cat,
                                  self._timing_text(reader, before)))
            t_read = time.time() - t0
            order.sort(key=lambda c: c.origin == ORIGIN_ELEMENT)   # last
            p_heads = param_headers(order, self.units, reserved=ident)
            kept = [i for i, c in enumerate(order)
                    if ufilled[c.key] or not self.job.options.drop_empty]
            kept = self._fit_columns(kept, XL_MAX_COLS - 30, u"")
            keep = list(range(n_ident)) + \
                [n_fixed + upos[order[i].key] for i in kept] + \
                list(range(n_ident, n_fixed))
            headers = fixed + [u""] * len(upos)
            for c, h in zip(order, p_heads):
                headers[n_fixed + upos[c.key]] = h
            newpos = dict((i, k + 1) for k, i in enumerate(keep))
            for res in all_results:
                for i, t in enumerate(res.ident_tracks):
                    t.col_index = newpos[i]
                for c, t in zip(res.cols, res.param_tracks):
                    t.header = headers[n_fixed + upos[c.key]]
                    t.col_index = newpos.get(n_fixed + upos[c.key])
                res.count_tracks = res.ident_tracks[1:] + res.param_tracks
                res.dropped = [c for c, t in zip(res.cols, res.param_tracks)
                               if t.col_index is None]
                res.code_col = newpos[n_ident] if want_boq else 0
            cat_i = cat_col - 1

            def on_row(vals, written):
                if not written:
                    res_ = by_name.get(vals[cat_i])
                    if res_ is not None:
                        res_.written_rows -= 1
                    self.log.problem(vals[cat_i], vals[0], u"",
                                     u"Row limit of the sheet reached; element "
                                     u"not written")
            t1 = time.time()
            num2 = set([q0, q0 + 1, q0 + 2])
            sheets, _n = self._write_spooled(book, name, None, spool,
                                             keep, headers, [], u"", num2,
                                             on_row=on_row)
        finally:
            spool.delete()
        st = sheets[0]
        for res in all_results:
            res.sheets = [st]
        self.results.extend(all_results)
        self.log.info(u"{0}: {1} rows, {2} of {3} parameter columns kept, read "
                      u"{4:.1f} s, write {5:.1f} s".format(
                          name, fmt_int(st.rows), len(kept), len(order),
                          t_read, time.time() - t1))
        return st

    # -- Type Catalogue (option) ------------------------------------------------
    def _type_row(self, te):
        """(sheet name, row) of the first data row of a type, or None."""
        res = te.res
        if not res.sheets:
            return None
        st0 = res.sheets[0]
        if self.job.layout == LAYOUT_ONE_SHEET:
            row = st0.first_row + te.ordinal
            return (st0.name, row) if row <= st0.last_row else None
        cap = XL_MAX_ROWS - st0.first_row + 1
        part = te.ordinal // cap
        if part >= len(res.sheets):
            return None
        st = res.sheets[part]
        return st.name, st.first_row + te.ordinal % cap

    def take_pictures(self):
        """One picture per type; False when cancelled.  The model is changed
        only inside the taker's transaction group, which is always rolled
        back (finally) - also on cancel and on errors."""
        t0 = time.time()
        entries = sorted(self.types.values(), key=lambda t: (
            t.category.lower(), t.family.lower(), t.type.lower(), t.src))
        self.type_entries = entries
        if not entries:
            return True
        self.pic_folder = IO.Path.Combine(
            IO.Path.GetTempPath(),
            u"AVA_CPE_" + System.Guid.NewGuid().ToString("N"))
        IO.Directory.CreateDirectory(self.pic_folder)
        taker = PictureTaker(self.job.sources[0].doc, self.job.sources,
                             self.pic_folder)
        self.pic_taker = taker
        why = taker.start()
        if why:
            self.pic_note = why
            for te in entries:
                te.note = u"No picture: " + why
            self.log.problem(SHEET_PICTURES, u"", u"",
                             u"No pictures taken: " + why)
            return True
        try:
            n = len(entries)
            for k, te in enumerate(entries):
                if self.cancelled():
                    return False
                if k >= PICTURE_MAX:
                    te.note = u"No picture: more than {0} types".format(
                        fmt_int(PICTURE_MAX))
                    continue
                if self.progress is not None:
                    self.progress(min(0.98, 0.85 + 0.13 * k / float(n)),
                                  u"Picture {0} of {1}: {2} - {3}".format(
                                      fmt_int(k + 1), fmt_int(n), te.category,
                                      te.type or te.family or u"(no type)"))
                try:
                    path, why = taker.take(te)
                except Exception as ex:
                    path, why = None, safe_error_msg(ex)
                if path:
                    te.picture = path
                    taker.taken += 1
                else:
                    te.note = u"No picture: " + why
                    # no 3D extent / geometry / nothing visible: what the
                    # element is, not a failure (the note says it)
                    if not why.startswith(PICTURE_NOT_3D):
                        taker.failed += 1
                        self.log.problem(te.category, te.sample_eid, u"",
                                         u"Picture not taken: " + why)
        finally:
            taker.finish()
            self.pic_seconds = time.time() - t0
            self.log.info(u"Pictures: {0} of {1} types, {2:.1f} s; model "
                          u"changes undone: {3}".format(
                              taker.taken, len(entries), self.pic_seconds,
                              u"yes" if taker.rolled_back else
                              (u"NO - " + taker.undo_note)))
        return True

    def write_catalogue(self, sw):
        heads = [u"Picture", u"Category", u"Family", u"Type", u"Source",
                 u"Elements", u"Pictured ElementID", u"Data rows"]
        widths = [PICTURE_COL_WIDTH, 24, 28, 30, 18, 10, 14, 13]
        sw.begin(widths, freeze_row=3, freeze_col=0)
        self._title(sw, SHEET_PICTURES,
                    u"One row per type: a 3D picture of one of its elements, "
                    u"alone (linked elements as a grey copy), the "
                    u"number of elements and a link to the type's first data "
                    u"row. Pictures come from a temporary 3D view that is "
                    u"undone after the export.", 10)
        self._header(sw, 3, heads)
        r = 3
        for te in self.type_entries:
            r += 1
            z = (r - 4) % 2
            cells = [(1, u"s", te.note if not te.picture else u"",
                      S_WRAP if te.note else S_TEXT + z),
                     (2, u"s", te.category, S_TEXT + z),
                     (3, u"s", te.family, S_TEXT + z),
                     (4, u"s", te.type, S_TEXT + z),
                     (5, u"s", self.job.sources[te.src].label, S_TEXT + z),
                     (6, u"n", te.count, S_INT + z),
                     (7, u"s", te.sample_eid, S_CENTER + z)]
            loc = self._type_row(te)
            if loc is not None:
                cells.append((8, u"link", (u"Go to rows", u"{0}!A{1}".format(
                    quote_sheet(loc[0]), loc[1])), S_LINK_CELL))
            sw.row(r, cells, ht=PICTURE_ROW_HT if te.picture else None)
            if te.picture:
                sw.picture(r, 1, te.picture, u"{0} - {1} - {2}".format(
                    te.category, te.family, te.type))
        sw.end(autofilter=(3, 1, max(r, 4), len(heads)), print_rows=(3, 3))
        return r - 3

    def _drop_pictures(self):
        if self.pic_folder:
            try:
                if IO.Directory.Exists(self.pic_folder):
                    IO.Directory.Delete(self.pic_folder, True)
            except Exception:
                pass
            self.pic_folder = None

    # -- report sheets -------------------------------------------------------
    def _title(self, sw, title, caption, back_col):
        sw.row(1, [(1, u"s", title, S_TITLE),
                   (back_col, u"link", (BACK_TEXT, u"{0}!A1".format(
                       quote_sheet(SHEET_SUMMARY))), S_LINK)], ht=22)
        if caption:
            sw.row(2, [(1, u"s", caption, S_CAPTION)])

    @staticmethod
    def _header(sw, r, heads, ht=30):
        sw.row(r, [(i + 1, u"s", h, S_HEADER) for i, h in enumerate(heads)],
               ht=ht)

    def _data_rows_formula(self, res):
        """Live count of the rows a category occupies."""
        parts = []
        if self.job.layout == LAYOUT_ONE_SHEET:
            st = res.sheets[0]
            rng = u"{0}!${1}${2}:${1}${3}".format(
                quote_sheet(st.name), col_letter(res.cat_col), st.first_row,
                max(st.first_row, st.last_row))
            crit = u'"' + res.ci.name.replace(u'"', u'""') + u'"'
            return u"COUNTIF({0},{1})".format(rng, crit)
        for st in res.sheets:
            parts.append(u"COUNTA({0}!$A${1}:$A${2})".format(
                quote_sheet(st.name), st.first_row, XL_MAX_ROWS))
        return u"+".join(parts) if parts else u"0"

    def _col_range(self, st, col, last=None):
        return u"{0}!${1}${2}:${1}${3}".format(
            quote_sheet(st.name), col_letter(col), st.first_row,
            max(st.first_row, last if last is not None else st.last_row))

    def write_index(self, sw):
        heads = [u"Category", u"Parameter", u"Kind", u"Origin", u"Group",
                 u"Storage", u"Unit", u"Column", u"Elements with a value",
                 u"Elements on the sheet", u"Filled (%)", u"Coverage",
                 u"Built-in name / GUID"]
        widths = [26, 32, 13, 11, 22, 11, 9, 10, 14, 14, 10, 12, 40]
        sw.begin(widths, freeze_row=3, freeze_col=2)
        self._title(sw, SHEET_INDEX, u"Every parameter found on every category: "
                    u"how many elements carry a value (live COUNTA / COUNTIFS). "
                    u"'Empty - left out' = no element has a value, so the column "
                    u"is not on the data sheet.", 15)
        self._header(sw, 3, heads)
        r = 3
        one = self.job.layout == LAYOUT_ONE_SHEET
        for res in self.results:
            cp = res.cp
            for col, track in zip(res.cols, res.param_tracks):
                if track.col_index is None and col.origin == ORIGIN_ELEMENT:
                    continue                     # not a parameter: no row
                r += 1
                z = (r - 4) % 2
                st = res.sheets[0]
                if track.col_index is None:
                    unit = u""
                    if col.storage_name == u"Double":
                        unit = self.units.rule_for(col.spec).symbol
                    sw.row(r, [
                        (1, u"s", res.ci.name, S_TEXT + z),
                        (2, u"s", col.name, S_TEXT + z),
                        (3, u"s", cp.kind_text(col.key), S_CENTER + z),
                        (4, u"s", col.origin, S_CENTER + z),
                        (5, u"s", col.group, S_TEXT + z),
                        (6, u"s", col.storage_name, S_CENTER + z),
                        (7, u"s", unit, S_CENTER + z),
                        (8, u"s", u"\u2013", S_CENTER + z),
                        (9, u"n", 0, S_INT + z),
                        (10, u"n", res.written_rows, S_INT + z),
                        (11, u"n", 0, S_PCT + z),
                        (12, u"s", u"Empty - left out", S_CENTER + z),
                        (13, u"s", col.ident(), S_TEXT + z)])
                    continue
                letter = col_letter(track.col_index)
                hdr_row = st.first_row - 1
                if one:
                    f_val = u"COUNTIFS({0},{1},{2},\"<>\")".format(
                        self._col_range(st, res.cat_col),
                        u'"' + res.ci.name.replace(u'"', u'""') + u'"',
                        self._col_range(st, track.col_index))
                else:
                    f_val = u"+".join(u"COUNTA({0})".format(
                        self._col_range(s, track.col_index)) for s in res.sheets)
                filled = track.filled
                rows = res.written_rows
                unit = u""
                if col.storage_name == u"Double":
                    unit = self.units.rule_for(col.spec).symbol
                cov = u"Empty" if filled == 0 else (u"Full" if filled == rows
                                                    else u"Partial")
                sw.row(r, [
                    (1, u"s", res.ci.name, S_TEXT + z),
                    (2, u"s", col.name, S_TEXT + z),
                    (3, u"s", cp.kind_text(col.key), S_CENTER + z),
                    (4, u"s", col.origin, S_CENTER + z),
                    (5, u"s", col.group, S_TEXT + z),
                    (6, u"s", col.storage_name, S_CENTER + z),
                    (7, u"s", unit, S_CENTER + z),
                    (8, u"link", (letter, u"{0}!{1}{2}".format(
                        quote_sheet(st.name), letter, hdr_row)), S_LINK_CELL),
                    (9, u"fn", (f_val, filled), S_INT + z),
                    (10, u"n", rows, S_INT + z),
                    (11, u"fn", (u"IF(J{0}=0,0,I{0}/J{0})".format(r),
                                 (filled / float(rows)) if rows else 0), S_PCT + z),
                    (12, u"fs", (u'IF(I{0}=0,"Empty",IF(I{0}=J{0},"Full","Partial"))'
                                 .format(r), cov), S_CENTER + z),
                    (13, u"s", col.ident(), S_TEXT + z)])
        last = max(r, 4)
        sw.cond(u"L4:L{0}".format(last), [(u"Empty", DXF_FAIL),
                                          (u"Empty - left out", DXF_NA),
                                          (u"Partial", DXF_REVIEW),
                                          (u"Full", DXF_PASS)])
        sw.end(autofilter=(3, 1, last, len(heads)), print_rows=(3, 3))
        return r - 3

    def write_boq(self, sw):
        heads = [u"Code", u"Row Type", u"Category", u"Family", u"Type", u"Size",
                 u"Elements", u"Length (m)", u"Area (m²)",
                 u"Volume (m³)", u"BOQ Unit", u"BOQ Qty", u"Measured",
                 u"Note"]
        widths = [10, 10, 24, 28, 28, 14, 10, 12, 12, 12, 9, 12, 10, 34]
        sw.begin(widths, freeze_row=3, freeze_col=1)
        self._title(sw, u"Bill of Quantities (BOQ)",
                    u"One line per Category + Family + Type + Size. Elements, "
                    u"Length, Area and Volume are live COUNTIF / SUMIF on the BOQ "
                    u"columns of the data sheets. BOQ Unit per category is a design "
                    u"default (see Method & Assumptions).", 16)
        self._header(sw, 3, heads)
        r = 3
        subtotal_rows = []
        qty_col_by_unit = {u"m": u"H", u"m²": u"I", u"m³": u"J",
                           u"pcs": u"G"}
        qty_name = {u"m": u"Length", u"m²": u"Area", u"m³": u"Volume"}
        lines_total = 0
        blocks = []
        for res in self.results:
            if not res.boq_order:
                continue
            units = []
            for key in res.boq_order:
                u_ = res.boq[key][12]
                if u_ not in units:
                    units.append(u_)
            units.sort(key=lambda u_: 0 if u_ == res.unit else 1)
            for u_ in units:
                blocks.append((res, u_, [k for k in res.boq_order
                                         if res.boq[k][12] == u_]))
        for res, unit, keys in blocks:
            split = unit != res.unit
            first = r + 1
            for key in keys:
                line = res.boq[key]
                r += 1
                lines_total += 1
                z = (lines_total - 1) % 2
                code = line[0]
                crit = u"$A{0}".format(r)

                def agg(fn, col):
                    parts = []
                    for st in res.sheets:
                        cr = self._col_range(st, res.code_col)
                        if fn == u"COUNTIF":
                            parts.append(u"COUNTIF({0},{1})".format(cr, crit))
                        else:
                            parts.append(u"SUMIF({0},{1},{2})".format(
                                cr, crit, self._col_range(st, col)))
                    return u"+".join(parts)

                def measured():
                    if unit == u"pcs":
                        return u"G{0}".format(r), line[5]
                    col = {u"m": res.len_col, u"m²": res.area_col,
                           u"m³": res.vol_col}[unit]
                    parts = [u'COUNTIFS({0},{1},{2},"<>")'.format(
                        self._col_range(st, res.code_col), crit,
                        self._col_range(st, col)) for st in res.sheets]
                    n = {u"m": line[9], u"m²": line[10],
                         u"m³": line[11]}[unit]
                    return u"+".join(parts), n
                mf, mv = measured()
                qc = qty_col_by_unit[unit]
                qv = {u"m": line[6], u"m²": line[7], u"m³": line[8],
                      u"pcs": line[5]}[unit]
                note = u""
                if split:
                    note = u"No {0} on these elements - counted in pcs".format(
                        qty_name[res.unit])
                if unit != u"pcs" and mv < line[5]:
                    note = u"REVIEW - {0} without {1}".format(line[5] - mv,
                                                              qty_name[unit])
                note_f = (u'IF(M{0}<G{0},"REVIEW - "&(G{0}-M{0})&" without {1}","")'
                          .format(r, qty_name.get(unit, u""))) if unit != u"pcs" \
                    else u'"' + note.replace(u'"', u'""') + u'"'
                sw.row(r, [
                    (1, u"s", code, S_CENTER + z),
                    (2, u"s", u"Line", S_CENTER + z),
                    (3, u"s", line[1], S_TEXT + z),
                    (4, u"s", line[2], S_TEXT + z),
                    (5, u"s", line[3], S_TEXT + z),
                    (6, u"s", line[4], S_TEXT + z),
                    (7, u"fn", (agg(u"COUNTIF", None), line[5]), S_INT + z),
                    (8, u"fn", (agg(u"SUMIF", res.len_col), line[6]), S_NUM2 + z),
                    (9, u"fn", (agg(u"SUMIF", res.area_col), line[7]), S_NUM2 + z),
                    (10, u"fn", (agg(u"SUMIF", res.vol_col), line[8]), S_NUM2 + z),
                    (11, u"s", unit, S_CENTER + z),
                    (12, u"fn", (u"{0}{1}".format(qc, r), qv), S_NUM2 + z),
                    (13, u"fn", (mf, mv), S_INT + z),
                    (14, u"fs", (note_f, note), S_TEXT + z)])
            last = r
            r += 1
            sums = [sum(res.boq[k][i] for k in keys) for i in range(5, 9)]
            qv = {u"m": sums[1], u"m²": sums[2], u"m³": sums[3],
                  u"pcs": sums[0]}[unit]
            sw.row(r, [
                (1, u"s", u"", S_SUB_TEXT),
                (2, u"s", u"Subtotal", S_SUB_TEXT),
                (3, u"s", res.ci.name, S_SUB_TEXT),
                (4, u"s", u"{0} line(s)".format(len(keys)), S_SUB_TEXT),
                (5, u"s", (u"without {0}".format(qty_name[res.unit])
                           if split else u""), S_SUB_TEXT),
                (6, u"s", u"", S_SUB_TEXT),
                (7, u"fn", (u"SUM(G{0}:G{1})".format(first, last), sums[0]),
                 S_SUB_NUM),
                (8, u"fn", (u"SUM(H{0}:H{1})".format(first, last), sums[1]),
                 S_SUB_NUM2),
                (9, u"fn", (u"SUM(I{0}:I{1})".format(first, last), sums[2]),
                 S_SUB_NUM2),
                (10, u"fn", (u"SUM(J{0}:J{1})".format(first, last), sums[3]),
                 S_SUB_NUM2),
                (11, u"s", unit, S_SUB_TEXT),
                (12, u"fn", (u"SUM(L{0}:L{1})".format(first, last), qv), S_SUB_NUM2),
                (13, u"s", u"", S_SUB_TEXT), (14, u"s", u"", S_SUB_TEXT)])
            subtotal_rows.append((r, sums, unit, qv))
        last_table = max(r, 4)
        r += 2
        tot_elems = sum(s[1][0] for s in subtotal_rows)
        self.boq_total_cell = u"{0}!$G${1}".format(quote_sheet(SHEET_BOQ), r)
        self.boq_total_value = tot_elems
        sw.row(r, [(2, u"s", u"Total", S_SUB_TEXT),
                   (3, u"s", u"Elements in the BOQ", S_SUB_TEXT),
                   (7, u"fn", (u'SUMIF(B4:B{0},"Subtotal",G4:G{0})'.format(
                       last_table), tot_elems), S_SUB_NUM)])
        for unit in (u"pcs", u"m", u"m²", u"m³"):
            vals = [s[3] for s in subtotal_rows if s[2] == unit]
            if not vals:
                continue
            r += 1
            sw.row(r, [(2, u"s", u"Total", S_SUB_TEXT),
                       (3, u"s", u"BOQ Qty in {0}".format(unit), S_SUB_TEXT),
                       (11, u"s", unit, S_SUB_TEXT),
                       (12, u"fn", (u'SUMIFS(L4:L{0},B4:B{0},"Subtotal",K4:K{0},"{1}")'
                                    .format(last_table, unit), sum(vals)),
                        S_SUB_NUM2)])
        sw.cond_contains(u"N4:N{0}".format(last_table), u"REVIEW", DXF_REVIEW)
        sw.end(autofilter=(3, 1, last_table, len(heads)), print_rows=(3, 3))
        return lines_total

    def write_counts(self, sw):
        heads = [u"Category", u"Parameter", u"Value", u"Elements", u"Share (%)",
                 u"Row Type", u"Block check"]
        widths = [26, 32, 40, 11, 10, 10, 12]
        sw.begin(widths, freeze_row=3, freeze_col=2)
        self._title(sw, SHEET_COUNTS,
                    u"Parameters with at most {0} different values: elements per "
                    u"value (live COUNTIF; letter case is ignored, as in Excel). "
                    u"Each block ends with a Total row checked against the sheet's "
                    u"rows.".format(VALUE_COUNT_MAX_DISTINCT), 9)
        self._header(sw, 3, heads)
        r = 3
        one = self.job.layout == LAYOUT_ONE_SHEET
        capped = False
        self.counts_failed = 0
        for res in self.results:
            rows = res.written_rows
            tracks = res.count_tracks
            for t in tracks:
                if t.col_index is None or not t.tracked or t.too_many or \
                        not t.values:
                    continue
                if r - 3 + len(t.values) + 2 > VALUE_COUNT_MAX_ROWS:
                    capped = True
                    break
                first = r + 1
                st = res.sheets[0]

                def rng(col_index):
                    return [self._col_range(s, col_index) for s in res.sheets]
                vals = sorted(t.values.values(),
                              key=lambda x: (-x[1], safe_str(x[0]).lower()))
                for disp, cnt in vals:
                    r += 1
                    z = (r - 4) % 2
                    if isinstance(disp, _string_types):
                        if len(disp) > 250:
                            crit = None
                        else:
                            esc = disp.replace(u"~", u"~~").replace(
                                u"*", u"~*").replace(u"?", u"~?")
                            crit = u'"=' + esc.replace(u'"', u'""') + u'"'
                    else:
                        crit = number_text(disp)
                    if crit is None:
                        cell = (4, u"n", cnt, S_INT + z)
                    elif one:
                        cell = (4, u"fn", (u"COUNTIFS({0},{1},{2},{3})".format(
                            self._col_range(st, res.cat_col),
                            u'"' + res.ci.name.replace(u'"', u'""') + u'"',
                            self._col_range(st, t.col_index), crit), cnt), S_INT + z)
                    else:
                        cell = (4, u"fn", (u"+".join(u"COUNTIF({0},{1})".format(
                            x, crit) for x in rng(t.col_index)), cnt), S_INT + z)
                    sw.row(r, [(1, u"s", res.ci.name, S_TEXT + z),
                               (2, u"s", t.header, S_TEXT + z),
                               ((3, u"s", disp, S_TEXT + z) if isinstance(
                                   disp, _string_types) else (3, u"n", disp, S_NUM + z)),
                               cell,
                               (5, u"fn", (u"IF({0}=0,0,D{1}/{0})".format(rows, r),
                                           cnt / float(rows) if rows else 0),
                                S_PCT + z),
                               (6, u"s", u"Value", S_CENTER + z)])
                r += 1
                z = (r - 4) % 2
                empty = rows - t.filled
                if one:
                    ef = u'{0}-COUNTIFS({1},{2},{3},"<>")'.format(
                        rows, self._col_range(st, res.cat_col),
                        u'"' + res.ci.name.replace(u'"', u'""') + u'"',
                        self._col_range(st, t.col_index))
                else:
                    ef = u"{0}-({1})".format(rows, u"+".join(
                        u"COUNTA({0})".format(x) for x in rng(t.col_index)))
                sw.row(r, [(1, u"s", res.ci.name, S_TEXT + z),
                           (2, u"s", t.header, S_TEXT + z),
                           (3, u"s", u"(empty)", S_TEXT + z),
                           (4, u"fn", (ef, empty), S_INT + z),
                           (5, u"fn", (u"IF({0}=0,0,D{1}/{0})".format(rows, r),
                                       empty / float(rows) if rows else 0),
                            S_PCT + z),
                           (6, u"s", u"Value", S_CENTER + z)])
                r += 1
                total = sum(c for _d, c in vals) + empty
                if total != rows:
                    self.counts_failed += 1
                sw.row(r, [(1, u"s", res.ci.name, S_SUB_TEXT),
                           (2, u"s", t.header, S_SUB_TEXT),
                           (3, u"s", u"Total", S_SUB_TEXT),
                           (4, u"fn", (u"SUM(D{0}:D{1})".format(first, r - 1),
                                       total), S_SUB_NUM),
                           (5, u"s", u"", S_SUB_TEXT),
                           (6, u"s", u"Total", S_SUB_TEXT),
                           (7, u"fs", (u'IF(D{0}={1},"PASS","FAIL")'.format(r, rows),
                                       u"PASS" if total == rows else u"FAIL"),
                            S_CENTER)])
            if capped:
                break
        last = max(r, 4)
        sw.cond(u"G4:G{0}".format(last), [(u"PASS", DXF_PASS), (u"FAIL", DXF_FAIL)])
        sw.end(autofilter=(3, 1, last, len(heads)), print_rows=(3, 3))
        if capped:
            self.log.problem(u"", u"", u"", u"Value Counts stopped at {0} rows"
                             .format(VALUE_COUNT_MAX_ROWS))
        self.counts_last_row = last
        return r - 3

    def write_quality(self, sw):
        heads = [u"Finding", u"Category", u"Source", u"Family", u"Type",
                 u"Detail", u"Elements", u"ElementIDs (first {0})".format(
                     QUALITY_IDS)]
        widths = [40, 24, 18, 26, 28, 40, 10, 60]
        sw.begin(widths, freeze_row=3, freeze_col=0)
        n = len(self.quality_rows)
        self._title(sw, SHEET_QUALITY, u"What the model data itself shows: "
                    u"repeated marks, possible duplicates, no level, demolished and "
                    u"option elements, zero quantities. These elements ARE in "
                    u"the export and the BOQ; decide case by case." + (
                        u" First {0} of {1} listed.".format(
                            fmt_int(QUALITY_MAX_ROWS), fmt_int(n))
                        if n > QUALITY_MAX_ROWS else u""), 10)
        self._header(sw, 3, heads)
        r = 3
        for what, cat, src, fam, typ, det, cnt, ids in \
                self.quality_rows[:QUALITY_MAX_ROWS]:
            r += 1
            z = (r - 4) % 2
            sw.row(r, [(1, u"s", what, S_TEXT + z), (2, u"s", cat, S_TEXT + z),
                       (3, u"s", src, S_TEXT + z), (4, u"s", fam, S_TEXT + z),
                       (5, u"s", typ, S_TEXT + z), (6, u"s", det, S_TEXT + z),
                       (7, u"n", cnt, S_INT + z),
                       (8, u"s", u", ".join(ids), S_TEXT + z)])
        if r == 3:
            r = 4
            sw.row(r, [(1, u"s", u"No findings", S_TEXT)])
        sw.end(autofilter=(3, 1, r, len(heads)), print_rows=(3, 3))
        return min(n, QUALITY_MAX_ROWS)

    def write_materials(self, sw):
        heads = [u"Category", u"Family", u"Type", u"Material", u"Applied as",
                 u"Elements", u"Area (m²)", u"Volume (m³)"]
        sw.begin([26, 28, 30, 34, 11, 10, 13, 13], freeze_row=3, freeze_col=0)
        self._title(sw, SHEET_MATERIALS, u"Areas and volumes per material as "
                    u"Revit reports them (GetMaterialArea / GetMaterialVolume). "
                    u"Body = the element's own material; Paint = the Paint tool "
                    u"(area only). The area of a body material counts every "
                    u"face or layer side Revit counts: it is not the wall or "
                    u"floor area.", 10)
        self._header(sw, 3, heads)
        r = 3
        sums = [0.0, 0.0]
        for key, line in sorted(self.materials.items(),
                                key=lambda kv: [x.lower() for x in kv[0]]):
            r += 1
            z = (r - 4) % 2
            cells = [(i + 1, u"s", x, S_TEXT + z) for i, x in enumerate(key)]
            cells += [(6, u"n", line[0], S_INT + z),
                      (7, u"n", line[1], S_NUM2 + z),
                      (8, u"n", line[2], S_NUM2 + z)]
            sums[0] += line[1]
            sums[1] += line[2]
            sw.row(r, cells)
        last = max(r, 4)
        if r > 3:
            sw.row(r + 2, [(1, u"s", u"Total", S_SUB_TEXT)] + [
                (c, u"s", u"", S_SUB_TEXT) for c in range(2, 7)] + [
                (c, u"fn", (u"SUM({0}4:{0}{1})".format(col_letter(c), last), v),
                 S_SUB_NUM2) for c, v in ((7, sums[0]), (8, sums[1]))])
        sw.end(autofilter=(3, 1, last, len(heads)), print_rows=(3, 3))
        return r - 3

    def write_checks(self, sw, have_boq, have_counts):
        heads = [u"Check", u"Scope", u"Expected", u"Actual", u"Result", u"Note"]
        widths = [34, 30, 14, 14, 11, 45]
        sw.begin(widths, freeze_row=3, freeze_col=0, landscape=False)
        self._title(sw, u"Checks", u"PASS / FAIL cross-checks of this export. "
                    u"Counts are live formulas on the sheets; Expected comes from "
                    u"Revit at export time. INFO rows do not change the overall "
                    u"result.", 8)
        self._header(sw, 3, heads)
        r = 3
        results = []

        def put(check, scope, exp, act, res_f, res_v, note=u""):
            r_ = self._r[0] + 1
            self._r[0] = r_
            z = (r_ - 4) % 2
            cells = [(1, u"s", check, S_TEXT + z), (2, u"s", scope, S_TEXT + z)]
            for c, v in ((3, exp), (4, act)):
                if isinstance(v, tuple):
                    cells.append((c, u"fn", v, S_INT + z))
                elif v is None:
                    cells.append((c, u"s", u"", S_TEXT + z))
                else:
                    cells.append((c, u"n", v, S_INT + z))
            cells.append((5, u"fs", (res_f.format(r=r_), res_v), S_CENTER + z))
            cells.append((6, u"s", note, S_TEXT + z))
            sw.row(r_, cells)
            results.append(res_v)
        self._r = [r]
        first_cat = r + 1
        for res in self.results:
            f = self._data_rows_formula(res)
            act = res.written_rows
            put(u"Rows written = elements collected", res.ci.name,
                res.expected, (f, act), u'IF(C{r}=D{r},"PASS","FAIL")',
                u"PASS" if act == res.expected else u"FAIL")
        last_cat = self._r[0]
        tot_exp = sum(x.expected for x in self.results)
        tot_act = sum(x.written_rows for x in self.results)
        put(u"Total rows = total elements", u"All categories",
            (u"SUM(C{0}:C{1})".format(first_cat, max(first_cat, last_cat)), tot_exp),
            (u"SUM(D{0}:D{1})".format(first_cat, max(first_cat, last_cat)), tot_act),
            u'IF(C{r}=D{r},"PASS","FAIL")',
            u"PASS" if tot_exp == tot_act else u"FAIL")
        total_row = self._r[0]
        coll = self.job.collection
        listed = sum(len(x.items) for x in coll.cats.values())
        nocat = sum(coll.no_category.values())
        top = sorted(coll.no_category.items(), key=lambda kv: (-kv[1], kv[0]))
        put(u"Every element Revit returned is accounted for",
            u"All ticked models, before categories and filters",
            coll.scanned, listed + nocat + coll.skipped_internal,
            u'IF(C{r}=D{r},"PASS","FAIL")',
            u"PASS" if coll.scanned == listed + nocat + coll.skipped_internal
            else u"FAIL",
            u"{0} in the categories of the window; {1} without a category "
            u"(internal data, cannot be ticked){2}; {3} in internal categories"
            .format(fmt_int(listed), fmt_int(nocat),
                    u": " + u", ".join(u"{0} {1}".format(k, fmt_int(v))
                                       for k, v in top[:6]) if top else u"",
                    fmt_int(coll.skipped_internal)))
        put(u"Models read to the end", u"Element collectors stopped early", 0,
            len(coll.errors), u'IF(D{r}=0,"PASS","FAIL")',
            u"FAIL" if coll.errors else u"PASS", u" ".join(coll.errors))
        rd = self.reader
        if rd.audit_elems:
            put(u"Values Revit shows are on the sheet (second reading)",
                u"{0} element(s): the last one of every type".format(
                    fmt_int(rd.audit_elems)), rd.audit_values,
                rd.audit_values - rd.audit_missed,
                u'IF(C{r}=D{r},"PASS","FAIL")',
                u"FAIL" if rd.audit_missed else u"PASS",
                u"Parameters with a value read again through another API call "
                u"(Element.GetOrderedParameters) and looked up in the row; the "
                u"missing ones are on the Export Log")
        if have_boq:
            boq_rows = [i for i, x in enumerate(self.results) if x.in_boq]
            exp_boq = sum(self.results[i].written_rows for i in boq_rows)
            left = [x.ci.name for x in self.results if not x.in_boq]
            if len(boq_rows) == len(self.results):
                f_exp = u"D{0}".format(total_row)
            else:
                f_exp = u"+".join(u"D{0}".format(first_cat + i)
                                  for i in boq_rows) or u"0"
            put(u"Elements in the BOQ = rows of the BOQ categories", SHEET_BOQ,
                (f_exp, exp_boq),
                (self.boq_total_cell, self.boq_total_value),
                u'IF(C{r}=D{r},"PASS","FAIL")',
                u"PASS" if self.boq_total_value == exp_boq else u"FAIL",
                (u"Not in the BOQ (not physical elements): " + u", ".join(left))
                if left else u"")
        if have_counts:
            fails = self.counts_failed
            put(u"Value Counts blocks add up to their rows", SHEET_COUNTS, 0,
                (u'COUNTIF({0}!$G$4:$G${1},"FAIL")'.format(
                    quote_sheet(SHEET_COUNTS), self.counts_last_row), fails),
                u'IF(D{r}=0,"PASS","FAIL")',
                u"FAIL" if fails else u"PASS",
                u"Number of blocks marked FAIL")
        put(u"Rows within the Excel limit", u"Largest sheet", XL_MAX_ROWS,
            self.max_rows_used, u'IF(D{r}<=C{r},"PASS","FAIL")',
            u"PASS" if self.max_rows_used <= XL_MAX_ROWS else u"FAIL")
        put(u"Columns within the Excel limit", u"Widest sheet", XL_MAX_COLS,
            self.max_cols_used, u'IF(D{r}<=C{r},"PASS","FAIL")',
            u"PASS" if self.max_cols_used <= XL_MAX_COLS else u"FAIL")
        uc = self.unit_check
        put(u"Unit round trip (sample)", u"{0} value(s) compared".format(
            fmt_int(uc.compared)), 0, len(uc.mismatches),
            u'IF(D{r}=C{r},"PASS","FAIL")',
            u"PASS" if not uc.mismatches else u"FAIL",
            u"Written value converted back to Revit internal units "
            u"(UnitUtils.ConvertToInternalUnits) = raw value")
        if self.units.decimals is not None:
            zeroed = getattr(self, "zeroed", {}) or {}
            n_z = sum(zeroed.values())
            worst = sorted(zeroed.items(), key=lambda kv: -kv[1])[:3]
            note = u"Rounded to {0} decimal(s).".format(self.units.decimals)
            if worst:
                note += u" Most: " + u"; ".join(
                    u"{0} / {1}: {2}".format(c, p_, fmt_int(n_))
                    for (c, p_), n_ in worst) + u". Choose more decimals or a " \
                    u"smaller unit (e.g. litres) to keep them."
            note = u"Information only - BOQ quantities are never rounded. " + note
            put(u"Non-zero values shown as 0 after rounding", u"Parameter columns",
                0, n_z, u'IF(D{r}=C{r},"PASS","INFO")',
                u"PASS" if n_z == 0 else u"INFO", note)
        if self.want_pictures:
            tk = self.pic_taker
            n_types = len(self.type_entries)
            n_pic = len([t for t in self.type_entries if t.picture])
            n_cnt = sum(t.count for t in self.type_entries)
            put(u"Type Catalogue elements = rows written", SHEET_PICTURES,
                tot_act, n_cnt, u'IF(C{r}=D{r},"PASS","FAIL")',
                u"PASS" if n_cnt == tot_act else u"FAIL",
                u"Every exported element is counted under one type")
            put(u"Types with a picture", SHEET_PICTURES, n_types, n_pic,
                u'IF(D{r}=C{r},"PASS","INFO")',
                u"PASS" if n_pic == n_types else u"INFO",
                (u"No picture: " + self.pic_note) if self.pic_note else
                u"Types without a 3D extent (systems, annotation...) or "
                u"over the limit have none; reasons in the Picture column")
            if tk is not None and tk.rolled_back is not None:
                put(u"Model changes for pictures undone", u"Host model",
                    None, None,
                    u'"{0}"'.format(u"PASS" if tk.rolled_back else u"FAIL"),
                    u"PASS" if tk.rolled_back else u"FAIL",
                    u"Temporary 3D view, hidden elements and copies of linked "
                    u"elements made in one transaction group, rolled back" + (
                        u"" if tk.rolled_back else u" - " + tk.undo_note +
                        u". Close the model WITHOUT saving."))
        skipped = getattr(self, "qty_skipped", {}) or {}
        if skipped:
            put(u"Slow quantities left out", u"BOQ / quantity columns", 0,
                len(skipped), u'IF(D{r}=C{r},"PASS","INFO")', u"INFO",
                u"Not read: over {1:.0f} ms an element, measured on up to {0} "
                u"elements (not the category's BOQ unit, so BOQ Qty is "
                u"complete): ".format(QTY_SAMPLE, QTY_SLOW_MS) + u"; ".join(
                    u"{0} / {1} {2:.0f} ms".format(c, k.capitalize(), ms)
                    for (c, k), ms in sorted(skipped.items())))
        multi = [self.job.sources[i] for i in sorted(self.src_set)
                 if self.job.sources[i].instances > 1]
        if multi:
            put(u"Linked models placed more than once", u"Counted once", 0,
                len(multi), u'IF(D{r}=C{r},"PASS","INFO")', u"INFO",
                u"Quantities are of ONE copy: " + u"; ".join(
                    u"{0} is placed {1} times".format(s.label, s.instances)
                    for s in multi))
        if self.want_quality:
            n_q = len(self.quality_rows)
            put(u"Data Quality findings", SHEET_QUALITY, 0, n_q,
                u'IF(D{r}=C{r},"PASS","INFO")', u"INFO" if n_q else u"PASS",
                u"About the model, not the export: see the sheet")
        put(u"Values read without problems", SHEET_LOG, 0, self.log.total,
            u'IF(D{r}=C{r},"PASS","REVIEW")',
            u"PASS" if self.log.total == 0 else u"REVIEW",
            u"Problems are listed on the Export Log sheet")
        put(u"Texts within the Excel cell limit", u"All sheets", 0,
            self.book_truncated, u'IF(D{r}=C{r},"PASS","REVIEW")',
            u"PASS" if self.book_truncated == 0 else u"REVIEW",
            u"Texts over 32,767 characters are cut")
        last = self._r[0]
        sw.cond(u"E4:E{0}".format(last), [(u"PASS", DXF_PASS), (u"FAIL", DXF_FAIL),
                                          (u"REVIEW", DXF_REVIEW),
                                          (u"INFO", DXF_NA)])
        sw.end(autofilter=(3, 1, last, len(heads)), print_rows=(3, 3))
        self.checks_last_row = last
        if any(x == u"FAIL" for x in results):
            self.overall = u"FAIL"
        elif any(x == u"REVIEW" for x in results):
            self.overall = u"REVIEW"
        else:
            self.overall = u"PASS"
        return last - 3

    def write_method(self, sw):
        job = self.job
        sw.begin([34, 110], freeze_row=1, freeze_col=0, landscape=False)
        sw.row(1, [(1, u"s", SHEET_METHOD, S_TITLE),
                   (3, u"link", (BACK_TEXT, u"{0}!A1".format(
                       quote_sheet(SHEET_SUMMARY))), S_LINK)], ht=22)
        rows = [
            (u"Tool", u"{0} {1} {2} (RevitPythonShell script)".format(
                TOOL_FAMILY, TOOL_NAME, TOOL_VERSION)),
            (u"Model safety", u"Read-only: this run opened no transaction and "
             u"changed nothing in the model (no unit settings either)."
             if not self.want_pictures else
             u"Values read only. For the Type Catalogue pictures a temporary "
             u"3D view is made inside one transaction group that is rolled "
             u"back - see Checks 'Model changes for pictures undone'."),
            (u"Scope", job.scope_label + (
                u" " + u" ".join(job.collection.notes)
                if job.collection is not None and job.collection.notes else u"")),
            (u"Filters", job.filter_label),
            (u"Layout", LAYOUT_LABELS.get(job.layout, job.layout)),
            (u"Parameters", PARAM_LABELS.get(job.param_mode, job.param_mode)),
            (u"Elements", u"Instances only (type parameters are on the instance "
             u"rows). Elements without a category or in an internal category "
             u"cannot be ticked; Checks counts them."),
            (u"Left out", (u"Centre-line categories (any spelling): " +
                           (u", ".join(u"{0} ({1})".format(n, fmt_int(c))
                                       for n, c in self.left_out) or u"none")
                           if job.options.skip_center_lines else
                           u"Nothing left out (centre-line categories included).")),
            (u"Column identity", u"Built-in parameters by BuiltInParameter, shared "
             u"parameters by GUID, project and family parameters by name and "
             u"kind of value (a Width that is a Length and a Width that is a "
             u"Number are two columns). Parameters with the same name on one "
             u"sheet get their origin in brackets."),
            (u"Instance and type", u"Type values are read once per type and repeated on "
             u"its instances. A parameter that is on the instance AND on the "
             u"type shows the instance value; where the two differ, the type "
             u"value is in a second column '[Type]'."),
            (u"Numbers", u"Measurable values converted from Revit internal units "
             u"with UnitUtils.ConvertFromInternalUnits and written as numbers; "
             u"the unit is in the header. Parameter values: {0} (round half up). "
             u"BOQ quantity columns keep full precision and are shown with 2 "
             u"decimals, so the BOQ totals are exact.".format(
                 self.units.decimals_text())),
            (u"Columns left out", (u"Parameters without a value on any element "
             u"of a category are not written (listed on Parameter Index as "
             u"'Empty - left out'): {0}.".format(fmt_int(sum(
                 len([c for c in x.dropped if c.origin != ORIGIN_ELEMENT])
                 for x in self.results))))
             if job.options.drop_empty else u"None (empty columns kept)."),
            (u"Identity duplicates", u"In 'All parameters' the built-in "
             u"parameters that repeat ElementID, Category, Family or Type "
             u"(Category, Family, Type, Family and Type, Family Name, Type Name, "
             u"Type Id) are not exported; they can still be picked."),
            (u"Units", self.units.describe()),
            (u"Yes/No, lists, references", u"Yes/No parameters as Yes / No; "
             u"integer lists as their display text; element references as the "
             u"referenced element's display text."),
            (u"Completeness", u"The parameter list of EVERY element is read "
             u"(Element.Parameters); no element stands for another. Checks "
             u"reads the last element of every type a second time through "
             u"another API call. Parameters Revit keeps hidden from its own "
             u"Properties palette and schedules are not listed by the API."),
            (u"Element data", (u"API properties, not parameters: UniqueId, "
             u"level, host, room / space (last phase), group, assembly, parent "
             u"component, location. Coordinates are from the internal origin "
             u"of the element's OWN model, in the length unit; the position of "
             u"a link in the host is not applied.")
             if job.options.element_data and
             job.param_mode != PARAMS_IDENTITY else u"Not exported."),
            (u"Element IDs", u"Written as text (ids above 2,147,483,647 occur from "
             u"Revit 2024)."),
            (u"Row order", u"Family, Type, ElementID."),
            (u"BOQ", u"One line per Category + Family + Type + Size (Size = "
             u"RBS_CALCULATED_SIZE). BOQ Length / Area / Volume from CURVE_ELEM_LENGTH, "
             u"HOST_AREA_COMPUTED, HOST_VOLUME_COMPUTED, ROOM_AREA, ROOM_VOLUME and "
             u"related built-in parameters, always in m / m² / m³. "
             u"BOQ Unit (design default, not a project specification): metres for "
             u"pipes, ducts, cable trays, conduits, flex pipes / ducts, structural "
             u"framing, railings, wires, mullions, insulation and lining; square "
             u"metres for walls, floors, ceilings, roofs, curtain panels, rooms "
             u"and spaces; pieces for every other category. In metre / square "
             u"metre categories, elements without a Length / Area (e.g. "
             u"insulation on fittings) get their own line counted in pieces. "
             u"Not in the BOQ: non-model categories, systems, segments, levels, "
             u"grids, groups, links, centre lines, legend components, sun path, "
             u"base / survey "
             u"points, internal origin, lines, contours, areas, area based load "
             u"types, raster images, sketch lines, detail items, rail paths, "
             u"shaft openings, masses, separation lines, circuits and runs, "
             u"line styles of model / sketch lines ('<...>'), analytical "
             u"elements (the "
             u"Non-physical group of the window) and every category that is not "
             u"built-in (CAD imports) or is named after an imported "
             u"file (.dwg, .dxf, .dgn, .dwf ...). Codes are numbered in row "
             u"order per category. A Length / Area / Volume that is not the "
             u"category's BOQ unit and costs over {0:.0f} ms an element (Revit "
             u"computing it from geometry; measured on up to {1} elements) is "
             u"left out - named on Checks. Demolished elements and elements of "
             u"design options are counted unless filtered out.".format(QTY_SLOW_MS, QTY_SAMPLE)),
            (u"IFC Class", u"Export to IFC As (IFC_EXPORT_ELEMENT_AS) of the "
             u"instance, then Export Type to IFC As (IFC_EXPORT_ELEMENT_TYPE_AS) "
             u"of the type, then a default class per category (a design default "
             u"of this tool, not Revit's own mapping table)." if job.options.ifc else
             u"Not exported."),
            (u"Sheet Link layout", u"Row 1 link and caption, row 2 kind word "
             u"(Identity / Read-only / Type / Instance), row 3 headers, data from "
             u"row 4 - the layout of the AVA Sheet Link importer. The round trip "
             u"with that importer is not tested by this tool."
             if job.layout == LAYOUT_SHEET_LINK else u"Not used."),
            (u"Writer", u"Built-in OpenXML writer ({0}); no Excel, no COM. Excel "
             u"recalculates every formula when the file opens.".format(
                 self.zip_kind)),
            (u"Revit / IronPython", u"Revit {0} · IronPython {1} · {2}"
             .format(ENV.revit_version, ENV.ipy_version, ENV.runtime)),
        ]
        if self.want_pictures:
            rows.insert(2, (u"Type Catalogue pictures", (
                u"One picture per type (category + model + type), of the first "
                u"element with a 3D extent, shown ALONE: a temporary isometric "
                u"3D view (Coordination, Shaded, Fine, white background, Thin "
                u"Lines on while the pictures are taken), section box around "
                u"the element plus 10 % (at least 15 mm), view cropped to it "
                u"(the zoom). Kept with the element: its nested components and "
                u"the elements that depend on it (stair runs, curtain panels, "
                u"hosted doors...). Hidden: every linked model and CAD import, "
                u"and every other element in the section box. A linked element "
                u"cannot be hidden on its own, so its 3D geometry is copied "
                u"into the host as a temporary DirectShape and pictured alone "
                u"(in its category colour, without the link's materials). "
                u"View, hiding and copies are made in ONE transaction group "
                u"that is rolled back after the pictures, so the model is "
                u"unchanged and the undo list empty. The view shows the last "
                u"phase and the main model: elements of other phases or design "
                u"options may not be visible. Elements without 3D geometry of "
                u"their own (balusters drawn by their railing, 2D families) get "
                u"no picture. At most {0} pictures; {1} x {2} px JPEG.").format(
                    fmt_int(PICTURE_MAX), PICTURE_W, PICTURE_H)))
        used = self.units.rules_used()
        counts = {}
        for k, v in used:
            counts[v.label or k] = counts.get(v.label or k, 0) + 1
        for base, rule in used:
            if rule.unit_id is None:
                txt = u"raw value (not a measurable unit)"
            else:
                txt = u"{0} ({1})".format(rule.symbol or u"no unit symbol",
                                          rule.source)
            lab = rule.label or base
            if counts.get(lab, 0) > 1:
                lab = u"{0} [{1}]".format(lab, base.split(u":")[-1])
            rows.append((u"Unit: " + lab, txt))
        r = 2
        for label, text in rows:
            r += 1
            sw.row(r, [(1, u"s", label, S_LABEL), (2, u"s", text, S_WRAP)])
        sw.end(print_rows=None)
        return len(rows)

    def write_log(self, sw):
        heads = [u"Category", u"ElementID", u"Parameter", u"Problem"]
        sw.begin([26, 14, 30, 80], freeze_row=3, freeze_col=0)
        cap = u""
        if self.log.total > len(self.log.rows):
            cap = u" First {0} of {1} listed.".format(fmt_int(len(self.log.rows)),
                                                     fmt_int(self.log.total))
        self._title(sw, SHEET_LOG, u"Values or elements that could not be read, "
                    u"and limits reached." + cap, 6)
        self._header(sw, 3, heads, ht=24)
        r = 3
        for cat, eid, par, text in self.log.rows:
            r += 1
            z = (r - 4) % 2
            sw.row(r, [(1, u"s", cat, S_TEXT + z), (2, u"s", eid, S_TEXT + z),
                       (3, u"s", par, S_TEXT + z), (4, u"s", text, S_TEXT + z)])
        sw.end(autofilter=(3, 1, max(r, 4), 4), print_rows=(3, 3))
        return r - 3

    def write_summary(self, sw, register, sources_label):
        sw.begin([30, 70, 26, 14, 26, 12, 10], freeze_row=0, freeze_col=0)
        sw.row(1, [(1, u"s", TOOL_NAME, S_TITLE)], ht=24)
        sw.row(2, [(1, u"s", u"{0} · {1}".format(
            TOOL_FAMILY, u"values read only; the temporary view for the "
            u"pictures is undone (see Checks)" if self.want_pictures else
            u"read-only export · no model changes"), S_CAPTION)])
        job = self.job
        dur = time.time() - self.started
        n_elem = sum(x.written_rows for x in self.results)
        info = [
            (u"Model", job.model_title),
            (u"Sources", sources_label),
            (u"Scope", job.scope_label),
            (u"Filters", job.filter_label),
            (u"Layout", LAYOUT_LABELS.get(job.layout, job.layout)),
            (u"Parameters", PARAM_LABELS.get(job.param_mode, job.param_mode)),
            (u"Units", self.units.describe()),
            (u"Started", datetime.datetime.fromtimestamp(self.started)
             .strftime("%Y-%m-%d %H:%M")),
            (u"Duration", fmt_duration(dur)),
            (u"Revit / IronPython", u"{0} / {1}".format(ENV.revit_version,
                                                         ENV.ipy_version)),
        ]
        r = 3
        for label, val in info:
            r += 1
            sw.row(r, [(1, u"s", label, S_LABEL), (2, u"s", val, S_VALUE)])
        reg_head = r + 4
        first = reg_head + 1
        last = reg_head + len(register)
        r += 1
        sw.row(r, [(1, u"s", u"Elements exported", S_LABEL),
                   (2, u"fn", (u'SUMIF(B{0}:B{1},"Category data",F{0}:F{1})'.format(
                       first, max(first, last)), n_elem), S_VALUE)])
        r += 1
        sw.row(r, [(1, u"s", u"Checks result", S_LABEL),
                   (2, u"fs", (u'IF(COUNTIF({0}!$E$4:$E${1},"FAIL")>0,"FAIL",'
                               u'IF(COUNTIF({0}!$E$4:$E${1},"REVIEW")>0,"REVIEW","PASS"))'
                               .format(quote_sheet(SHEET_CHECKS), self.checks_last_row),
                               self.overall), S_VALUE)])
        sw.cond(u"B{0}".format(r), [(u"PASS", DXF_PASS), (u"FAIL", DXF_FAIL),
                                    (u"REVIEW", DXF_REVIEW)])
        sw.row(reg_head - 1, [(1, u"s", u"Sheets", S_LABEL)])
        heads = [u"Sheet", u"Contents", u"Category", u"Group", u"Source", u"Rows",
                 u"Columns"]
        self._header(sw, reg_head, heads, ht=24)
        r = reg_head
        for name, contents, cat, group, source, rows, cols in register:
            r += 1
            z = (r - reg_head - 1) % 2
            cells = [(1, u"link", (name, u"{0}!A1".format(quote_sheet(name))),
                      S_LINK_CELL),
                     (2, u"s", contents, S_TEXT + z), (3, u"s", cat, S_TEXT + z),
                     (4, u"s", group, S_TEXT + z), (5, u"s", source, S_TEXT + z)]
            if isinstance(rows, tuple):
                cells.append((6, u"fn", rows, S_INT + z))
            else:
                cells.append((6, u"n", rows, S_INT + z))
            cells.append((7, u"n", cols, S_INT + z))
            sw.row(r, cells)
        sw.end(autofilter=(reg_head, 1, max(r, reg_head + 1), len(heads)),
               print_rows=None)

    # -- the whole workbook ---------------------------------------------------
    def build(self, path):
        job = self.job
        cats = []
        for name in job.categories:
            ci = job.collection.cats.get(name)
            if ci is None:
                continue
            if job.options.skip_center_lines and ci.center_line:
                n = len(self._items(ci))
                if n:
                    self.left_out.append((ci.name, n))
                continue
            if not self._items(ci):
                continue
            cats.append(ci)
        self.total_elements = sum(len(self._items(ci)) for ci in cats)
        book = XlsxBook(path, title=u"{0} - {1}".format(TOOL_NAME,
                                                       job.model_title))
        self.zip_kind = book.zip_kind
        try:
            sw_sum = book.reserve(SHEET_SUMMARY)
            sw_chk = book.reserve(SHEET_CHECKS)
            # Identity only: no parameter column, so no Parameter Index
            sw_idx = book.reserve(SHEET_INDEX) if (
                job.options.index and job.param_mode != PARAMS_IDENTITY) \
                else None
            sw_boq = book.reserve(SHEET_BOQ) if job.options.boq else None
            sw_cnt = book.reserve(SHEET_COUNTS) if job.options.value_counts \
                else None
            sw_mat = book.reserve(SHEET_MATERIALS) if self.want_materials \
                else None
            sw_qua = book.reserve(SHEET_QUALITY) if self.want_quality \
                else None
            sw_pic = book.reserve(SHEET_PICTURES) if self.want_pictures \
                else None
            # the one-sheet layout always has Length / Area / Volume columns
            reader = RowReader(job.sources, self.units, self.log,
                               self.unit_check, job.options.ifc,
                               job.options.boq or job.layout == LAYOUT_ONE_SHEET,
                               job.options.element_data and
                               job.param_mode != PARAMS_IDENTITY)
            self.reader = reader
            prefixes = boq_prefixes([c.name for c in cats])
            register_data = []
            if job.layout == LAYOUT_ONE_SHEET:
                st = self.write_one_sheet(book, cats, reader, prefixes)
                if st is None:
                    book.abort()
                    return None
                register_data.append((st.name, u"Category data",
                                      u"{0} categories".format(len(cats)), u"",
                                      self._sources_text(),
                                      (u"COUNTA({0}!$A$2:$A${1})".format(
                                          quote_sheet(st.name), XL_MAX_ROWS),
                                       st.rows), st.columns))
            else:
                for ci in cats:
                    if self.cancelled():
                        book.abort()
                        return None
                    res = self.write_category(book, ci, reader, prefixes[ci.name])
                    if res is None:
                        book.abort()
                        return None
                    res.written_rows = sum(s.rows for s in res.sheets)
                    for st in res.sheets:
                        register_data.append((st.name, u"Category data", ci.name,
                                              ci.group, self._sources_text(
                                                  res.src_seen),
                                              (u"COUNTA({0}!$A${1}:$A${2})".format(
                                                  quote_sheet(st.name), st.first_row,
                                                  XL_MAX_ROWS), st.rows), st.columns))
            if sw_pic is not None and not self.take_pictures():
                book.abort()
                return None
            self._tick(u"Writing report sheets")
            self.zeroed = reader.zeroed
            self.qty_skipped = reader.qty_skipped
            for (c, k), ms in sorted(reader.qty_skipped.items()):
                self.log.info(u"{0}: {1} not read ({2:.0f} ms an element)"
                              .format(c, k, ms))
            self.book_truncated = book.truncated
            reg = []
            reg.append((SHEET_CHECKS, u"PASS / FAIL cross-checks", u"", u"", u"",
                        0, 6))
            n_idx = self.write_index(sw_idx) if sw_idx is not None else 0
            if sw_idx is not None:
                reg.append((SHEET_INDEX, u"Every parameter column, fill rate",
                            u"", u"", u"", n_idx, 13))
            have_boq = sw_boq is not None
            if have_boq:
                n_boq = self.write_boq(sw_boq)
                reg.append((SHEET_BOQ, u"Bill of quantities", u"", u"", u"",
                            n_boq, 14))
            if sw_cnt is not None:
                n_cnt = self.write_counts(sw_cnt)
                reg.append((SHEET_COUNTS, u"Elements per parameter value", u"",
                            u"", u"", n_cnt, 7))
            if sw_mat is not None:
                n_mat = self.write_materials(sw_mat)
                reg.append((SHEET_MATERIALS, u"Areas and volumes per material",
                            u"", u"", u"", n_mat, 8))
                self.log.info(u"Material quantities: {0:.1f} s".format(
                    self.material_seconds))
            if sw_qua is not None:
                self.quality_rows = self.quality.findings(job.sources)
                n_qua = self.write_quality(sw_qua)
                reg.append((SHEET_QUALITY, u"Findings about the model data",
                            u"", u"", u"", n_qua, 8))
            if sw_pic is not None:
                n_pic = self.write_catalogue(sw_pic)
                reg.append((SHEET_PICTURES, u"One 3D picture per type", u"",
                            u"", u"", n_pic, 8))
            reg.extend(register_data)
            sw_met = book.reserve(SHEET_METHOD)
            sw_log = book.reserve(SHEET_LOG)
            n_met = self.write_method(sw_met)
            n_log = self.write_log(sw_log)
            self.book_truncated = book.truncated
            n_chk = self.write_checks(sw_chk, have_boq, sw_cnt is not None)
            reg[0] = (SHEET_CHECKS, u"PASS / FAIL cross-checks", u"", u"", u"",
                      n_chk, 6)
            reg.append((SHEET_METHOD, u"Rules and defaults of this run", u"", u"",
                        u"", n_met, 2))
            reg.append((SHEET_LOG, u"Problems while reading", u"", u"", u"",
                        n_log, 4))
            self.write_summary(sw_sum, reg, self._sources_text())
            book.save()
        except Exception:
            book.abort()
            raise
        finally:
            self._drop_pictures()
        self.sheet_count = len([s for s in book.sheets
                                if getattr(s, "landscape", None) is not None])
        return path

    def _sources_text(self, indices=None):
        idx = self.src_set if indices is None else indices
        labels = [self.job.sources[i].label for i in sorted(idx)]
        return u", ".join(labels)


# =============================================================================
# 11  EXPORT RUNNER
# =============================================================================
MAX_PATH_LEN = 259


def scope_label(scope, view_name, n_sel, any_link):
    if scope == SCOPE_VIEW:
        t = u"Active view '{0}'".format(view_name)
        if any_link:
            t += (u" - host and linked models: elements visible in the view"
                  if link_view_supported() else
                  u" - host model; linked models whole (Revit 2024+ needed for "
                  u"linked elements in a view)")
        return t
    if scope == SCOPE_SELECTION:
        t = u"Selection ({0} elements)".format(fmt_int(n_sel))
        return t + (u" - linked models whole" if any_link else u"")
    return u"Whole model"


def safe_file_part(text):
    t = u"".join(ch if ch not in u'<>:"/\\|?*' and ord(ch) >= 32 else u"_"
                 for ch in safe_str(text)).strip().rstrip(u".")
    return t or u"Model"


def check_target(path):
    """'' when *path* can be written, else the reason."""
    if not path:
        return u"Choose where to save the workbook."
    if not path.lower().endswith(u".xlsx"):
        return u"The file name must end in .xlsx."
    if len(path) > MAX_PATH_LEN:
        return (u"The path is {0} characters long; Windows allows {1}. "
                u"Choose a shorter folder or file name.".format(len(path),
                                                                MAX_PATH_LEN))
    folder = IO.Path.GetDirectoryName(path)
    if not folder or not IO.Directory.Exists(folder):
        return u"The folder does not exist:\n{0}".format(folder)
    if IO.File.Exists(path):
        fs = None
        try:
            fs = IO.FileStream(path, IO.FileMode.Open, IO.FileAccess.ReadWrite,
                               getattr(IO.FileShare, "None"))
        except Exception:
            return (u"The file is open in another program (Excel?). Close it "
                    u"or choose another name:\n{0}".format(path))
        finally:
            if fs is not None:
                fs.Dispose()
    return u""


def plan_outputs(job):
    """[(path, [source indices])] - one workbook, or one per source."""
    chosen = [i for i in job.src_indices
              if job.sources[i].loaded and job.sources[i].doc is not None]
    if job.options.per_link and len(chosen) > 1:
        folder = IO.Path.GetDirectoryName(job.out_path)
        stem = IO.Path.GetFileNameWithoutExtension(job.out_path)
        out = []
        used = set()
        for i in chosen:
            base = u"{0} - {1}".format(stem, safe_file_part(
                job.sources[i].label))
            name = base
            k = 2
            # two links with one title (different folders) must not write
            # the same file - the second would replace the first
            while name.lower() in used:
                name = u"{0} ({1})".format(base, k)
                k += 1
            used.add(name.lower())
            out.append((IO.Path.Combine(folder, name + u".xlsx"), [i]))
        return out
    return [(job.out_path, chosen)]


def write_text_log(path, lines):
    try:
        IO.File.WriteAllText(path, u"\r\n".join(lines) + u"\r\n",
                             UTF8Encoding(True))
        return path
    except Exception as ex:
        log_console(u"[WARN] Log not written: {0}".format(safe_error_msg(ex)))
        return u""


def run_export(job, progress=None, cancelled=None):
    """Writes every workbook of the job.  Returns a list of result dicts."""
    outputs = plan_outputs(job)
    results = []
    n = len(outputs)
    for k, (path, srcs) in enumerate(outputs):
        if cancelled is not None and cancelled():
            results.append({
                u"path": path, u"ok": False, u"cancelled": True, u"error": u"",
                u"sheets": 0, u"elements": 0, u"overall": u"",
                u"duration": 0.0, u"problems": 0, u"log": u""})
            break

        def prog(f, text, _k=k, _p=path):
            if progress is not None:
                label = text if n == 1 else u"{0} ({1} of {2}): {3}".format(
                    IO.Path.GetFileName(_p), _k + 1, n, text)
                progress((_k + f) / float(n), label)
        log = ExportLog()
        log.info(u"{0} {1} - started".format(TOOL_NAME, TOOL_VERSION))
        log.info(u"Model: {0}".format(job.model_title))
        log.info(u"Output: {0}".format(path))
        log.info(u"Revit {0} | IronPython {1} | {2}".format(
            ENV.revit_version, ENV.ipy_version, ENV.runtime))
        builder = WorkbookBuilder(job, srcs, log, prog, cancelled)
        t0 = time.time()
        res = {u"path": path, u"ok": False, u"cancelled": False,
               u"error": u"", u"sheets": 0, u"elements": 0, u"overall": u"",
               u"duration": 0.0, u"problems": 0, u"log": u""}
        try:
            out = builder.build(path)
            if out is None:
                res[u"cancelled"] = True
                log.info(u"Cancelled - no workbook written.")
            else:
                res[u"ok"] = True
                res[u"sheets"] = builder.sheet_count
                res[u"elements"] = sum(x.written_rows for x in builder.results)
                res[u"overall"] = builder.overall
                res[u"problems"] = log.total
                log.info(u"Written: {0} sheets, {1} elements, Checks {2}".format(
                    res[u"sheets"], fmt_int(res[u"elements"]), res[u"overall"]))
        except Exception as ex:
            res[u"error"] = safe_error_msg(ex)
            log.info(u"FAILED: " + res[u"error"])
            try:
                import traceback
                for line in traceback.format_exc().splitlines():
                    log.lines.append(u"    " + safe_str(line))
            except Exception:
                pass
        res[u"duration"] = time.time() - t0
        log.info(u"Duration: {0}".format(fmt_duration(res[u"duration"])))
        if not res[u"cancelled"]:
            # also after a failure: the traceback is what explains it
            for cat, eid, par, text in log.rows[:2000]:
                log.lines.append(u"  problem | {0} | {1} | {2} | {3}".format(
                    cat, eid, par, text))
            res[u"log"] = write_text_log(
                IO.Path.Combine(IO.Path.GetDirectoryName(path),
                                IO.Path.GetFileNameWithoutExtension(path)
                                + u".log.txt"), log.lines)
        append_run_history({
            u"Started": datetime.datetime.fromtimestamp(t0).strftime(
                "%Y-%m-%d %H:%M:%S"),
            u"Model": job.model_title, u"Output": path,
            u"Result": (u"Cancelled" if res[u"cancelled"] else
                        (res[u"overall"] if res[u"ok"] else u"Failed")),
            u"Elements": res[u"elements"], u"Sheets": res[u"sheets"],
            u"Duration (s)": int(round_half_up(res[u"duration"])),
            u"Revit": ENV.revit_version, u"IronPython": ENV.ipy_version})
        results.append(res)
        if res[u"cancelled"]:
            break
    if progress is not None:
        progress(1.0, u"Done")
    return results


# =============================================================================
# 12  WINDOW - card design, colours and type from Design Sync design_tokens.py
# =============================================================================
import System.Drawing.Drawing2D as D2          # noqa: E402


def _rgb(hex6):
    h = hex6.lstrip(u"#")
    return SD.Color.FromArgb(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


class T(object):
    """Design Sync tokens (design_tokens.py)."""
    FONT = u"Tahoma"
    BRAND_50 = _rgb(u"FBECED")
    BRAND_400 = _rgb(u"D44750")
    BRAND_500 = _rgb(u"C70D19")
    BRAND_600 = _rgb(u"AB0C16")
    BRAND_700 = _rgb(u"8F0A12")
    N0 = _rgb(u"FFFFFF")
    N50 = _rgb(u"FAFAFA")
    N100 = _rgb(u"EFEFF1")
    N200 = _rgb(u"E2E2E5")
    N300 = _rgb(u"D0D0D0")
    N400 = _rgb(u"9D9DA6")
    N500 = _rgb(u"71717A")
    TEXT = _rgb(u"202020")
    MUTED = _rgb(u"595959")
    PASS = _rgb(u"E6F4EA")
    REVIEW = _rgb(u"FFF3CD")
    FAIL = _rgb(u"FBE4E4")
    NA = _rgb(u"F4F6F8")


def _detect_scale():
    try:
        env = os.environ.get("AVA_TEST_SCALE")
        if env:
            return float(env)
    except Exception:
        pass
    try:
        c = WF.Control()
        g = c.CreateGraphics()
        s = g.DpiX / 96.0
        g.Dispose()
        c.Dispose()
        return max(1.0, s)
    except Exception:
        return 1.0


_UI = {"scale": None}


def px(v):
    if _UI["scale"] is None:
        _UI["scale"] = _detect_scale()
    return int(round(v * _UI["scale"]))


_FONTS = {}


def font(size=9.0, bold=False):
    px(0)
    k = (size, bold)
    f = _FONTS.get(k)
    if f is None:
        f = SD.Font(T.FONT, float(size) * (_UI["scale"] or 1.0)
                    if os.environ.get("AVA_TEST_SCALE") else float(size),
                    SD.FontStyle.Bold if bold else SD.FontStyle.Regular)
        _FONTS[k] = f
    return f


TF_WRAP = (WF.TextFormatFlags.WordBreak | WF.TextFormatFlags.Left |
           WF.TextFormatFlags.Top | WF.TextFormatFlags.NoPrefix)
TF_LINE = (WF.TextFormatFlags.Left | WF.TextFormatFlags.VerticalCenter |
           WF.TextFormatFlags.NoPrefix | WF.TextFormatFlags.EndEllipsis |
           WF.TextFormatFlags.SingleLine)


def measure(text, fnt, width):
    sz = WF.TextRenderer.MeasureText(safe_str(text), fnt,
                                     SD.Size(max(1, width), 0), TF_WRAP)
    return sz.Height


def _pump():
    try:
        WF.Application.DoEvents()
    except Exception:
        pass


_TIP = {"tip": None}


def tooltip(control, text):
    if _TIP["tip"] is None:
        t = WF.ToolTip()
        t.AutoPopDelay = 30000
        t.InitialDelay = 300
        t.ReshowDelay = 100
        _TIP["tip"] = t
    _TIP["tip"].SetToolTip(control, safe_str(text))


def wrap_text(text, n=70):
    out = []
    for para in safe_str(text).split(u"\n"):
        line = u""
        for w in para.split(u" "):
            if len(line) + len(w) + 1 > n and line:
                out.append(line)
                line = w
            else:
                line = (line + u" " + w).strip()
        out.append(line)
    return u"\n".join(out)


def button(text, primary=False, width=None):
    b = WF.Button()
    b.Text = text
    b.FlatStyle = WF.FlatStyle.Flat
    b.Font = font(9, True)
    b.Cursor = WF.Cursors.Hand
    b.UseVisualStyleBackColor = False
    b.Height = px(32)
    tw = WF.TextRenderer.MeasureText(text.replace(u"&", u""), b.Font).Width
    b.Width = width or max(px(88), tw + px(28))
    b.Margin = WF.Padding(px(4), 0, 0, 0)

    def paint_state():
        if primary:
            b.BackColor = T.BRAND_500 if b.Enabled else T.N200
            b.ForeColor = T.N0 if b.Enabled else T.N500
            b.FlatAppearance.BorderSize = 0 if b.Enabled else 1
            b.FlatAppearance.BorderColor = T.N300
            b.FlatAppearance.MouseOverBackColor = T.BRAND_600
            b.FlatAppearance.MouseDownBackColor = T.BRAND_700
        else:
            b.BackColor = T.N0 if b.Enabled else T.N100
            b.ForeColor = T.TEXT if b.Enabled else T.N500
            b.FlatAppearance.BorderSize = 1
            b.FlatAppearance.BorderColor = T.N300
            b.FlatAppearance.MouseOverBackColor = T.N100
            b.FlatAppearance.MouseDownBackColor = T.N200
    paint_state()
    b.EnabledChanged += lambda s, e: paint_state()
    return b


def label(text, size=9.0, bold=False, muted=False, width=None, wrap=True):
    lb = WF.Label()
    lb.Text = text
    lb.Font = font(size, bold)
    lb.ForeColor = T.MUTED if muted else T.TEXT
    lb.BackColor = SD.Color.Transparent
    lb.UseMnemonic = False
    lb.Margin = WF.Padding(0, 0, 0, px(2))
    if width:
        lb.AutoSize = False
        lb.Width = width
        lb.Height = measure(text, lb.Font, width) + px(2) if wrap else px(20)
    else:
        lb.AutoSize = True
    return lb


class SectionHeader(object):
    """'1  What to export': red number badge, bold title, optional (i)."""

    def __init__(self, number, title, width, info=None):
        p = WF.Panel()
        p.Width = width
        p.Height = px(28)
        p.Margin = WF.Padding(0, px(14), 0, px(6))
        p.BackColor = SD.Color.Transparent
        self.panel = p
        f_num = font(8.5, True)
        f_title = font(9.75, True)

        def paint(s, e):
            g = e.Graphics
            g.SmoothingMode = D2.SmoothingMode.AntiAlias
            d = px(22)
            y = (p.Height - d) // 2
            br = SD.SolidBrush(T.BRAND_500)
            g.FillEllipse(br, 0, y, d, d)
            br.Dispose()
            WF.TextRenderer.DrawText(g, safe_str(number), f_num,
                                     SD.Rectangle(0, y, d, d), T.N0,
                                     WF.TextFormatFlags.HorizontalCenter |
                                     WF.TextFormatFlags.VerticalCenter)
            WF.TextRenderer.DrawText(g, title, f_title,
                                     SD.Rectangle(d + px(8), 0, p.Width - d - px(36),
                                                  p.Height), T.TEXT, TF_LINE)
        p.Paint += paint
        if info:
            tw = WF.TextRenderer.MeasureText(title, f_title).Width
            tip = InfoTip(info)
            tip.control.Location = SD.Point(px(22) + px(8) + tw + px(4),
                                            (p.Height - tip.control.Height) // 2)
            p.Controls.Add(tip.control)


class InfoTip(object):
    def __init__(self, text):
        c = WF.Label()
        c.AutoSize = False
        c.Size = SD.Size(px(16), px(16))
        c.BackColor = SD.Color.Transparent
        c.Cursor = WF.Cursors.Help
        c.AccessibleName = u"More information"
        c.AccessibleDescription = text
        c.Text = u""
        f = font(7.5, True)

        def paint(s, e):
            g = e.Graphics
            g.SmoothingMode = D2.SmoothingMode.AntiAlias
            pen = SD.Pen(T.N500, max(1.0, px(1) * 1.0))
            g.DrawEllipse(pen, 1, 1, c.Width - 3, c.Height - 3)
            pen.Dispose()
            WF.TextRenderer.DrawText(g, u"i", f, SD.Rectangle(0, 0, c.Width,
                                                               c.Height), T.MUTED,
                                     WF.TextFormatFlags.HorizontalCenter |
                                     WF.TextFormatFlags.VerticalCenter)
        c.Paint += paint
        tooltip(c, wrap_text(text))
        self.control = c


class OptionCard(object):
    """A single-choice card: a RadioButton painted as a card with a badge."""

    def __init__(self, title, caption, width, on_change=None):
        rb = WF.RadioButton()
        rb.Appearance = WF.Appearance.Button
        rb.FlatStyle = WF.FlatStyle.Flat
        rb.FlatAppearance.BorderSize = 0
        rb.FlatAppearance.CheckedBackColor = T.BRAND_50
        rb.FlatAppearance.MouseOverBackColor = T.N50
        rb.UseVisualStyleBackColor = False
        rb.Text = u""
        rb.AccessibleName = title
        rb.AccessibleDescription = caption
        rb.Width = width
        rb.Margin = WF.Padding(0, 0, 0, px(6))
        rb.Cursor = WF.Cursors.Hand
        rb.TabStop = True
        self.rb = rb
        self.title = title
        self.caption = caption
        self.f_title = font(9, True)
        self.f_cap = font(9)
        self.relayout(width)

        def paint(s, e):
            self._paint(e.Graphics)
        rb.Paint += paint
        rb.CheckedChanged += lambda s, e: (rb.Invalidate(),
                                           on_change() if on_change and rb.Checked
                                           else None)
        rb.EnabledChanged += lambda s, e: rb.Invalidate()
        rb.GotFocus += lambda s, e: rb.Invalidate()
        rb.LostFocus += lambda s, e: rb.Invalidate()

    def relayout(self, width):
        self.rb.Width = width
        tw = width - px(56)
        h = px(10) + measure(self.title, self.f_title, tw) + px(2) + \
            measure(self.caption, self.f_cap, tw) + px(10)
        self.rb.Height = max(px(48), h)

    def set_caption(self, caption):
        self.caption = caption
        self.rb.AccessibleDescription = caption
        self.relayout(self.rb.Width)
        self.rb.Invalidate()

    def _paint(self, g):
        rb = self.rb
        g.SmoothingMode = D2.SmoothingMode.AntiAlias
        w, h = rb.Width, rb.Height
        on = rb.Checked
        en = rb.Enabled
        bg = T.BRAND_50 if on else (T.N0 if en else T.N50)
        g.Clear(rb.Parent.BackColor if rb.Parent is not None else T.N0)
        path = _round_rect(1, 1, w - 3, h - 3, px(6))
        br = SD.SolidBrush(bg)
        g.FillPath(br, path)
        br.Dispose()
        pen = SD.Pen(T.BRAND_500 if on else (T.BRAND_400 if rb.Focused else T.N300),
                     float(px(2) if (on or rb.Focused) else 1))
        g.DrawPath(pen, path)
        pen.Dispose()
        # badge: a tick (chosen) or an empty ring - never colour alone
        d = px(18)
        bx, by = w - d - px(12), px(12)
        if on:
            br = SD.SolidBrush(T.BRAND_500)
            g.FillEllipse(br, bx, by, d, d)
            br.Dispose()
            pen = SD.Pen(T.N0, float(px(2)))
            g.DrawLines(pen, System.Array[SD.Point]([
                SD.Point(bx + d * 27 // 100, by + d * 52 // 100),
                SD.Point(bx + d * 44 // 100, by + d * 68 // 100),
                SD.Point(bx + d * 74 // 100, by + d * 34 // 100)]))
            pen.Dispose()
        else:
            pen = SD.Pen(T.N500 if en else T.N400, 1.5)
            g.DrawEllipse(pen, bx, by, d, d)
            pen.Dispose()
        tw = w - px(56)
        th = measure(self.title, self.f_title, tw)
        WF.TextRenderer.DrawText(g, self.title, self.f_title,
                                 SD.Rectangle(px(14), px(10), tw, th + px(2)),
                                 T.TEXT if en else T.N500, TF_WRAP)
        WF.TextRenderer.DrawText(g, self.caption, self.f_cap,
                                 SD.Rectangle(px(14), px(12) + th, tw,
                                              h - th - px(14)),
                                 T.MUTED if en else T.N500, TF_WRAP)


def _round_rect(x, y, w, h, r):
    path = D2.GraphicsPath()
    d = max(1, r * 2)
    path.AddArc(x, y, d, d, 180, 90)
    path.AddArc(x + w - d, y, d, d, 270, 90)
    path.AddArc(x + w - d, y + h - d, d, d, 0, 90)
    path.AddArc(x, y + h - d, d, d, 90, 90)
    path.CloseFigure()
    return path


class Toggle(object):
    """A switch: a CheckBox painted as track + knob + text."""

    def __init__(self, text, on, width, on_change=None, info=None):
        cb = WF.CheckBox()
        cb.Appearance = WF.Appearance.Normal
        cb.Checked = bool(on)
        cb.Text = u""
        cb.AccessibleName = text
        cb.AutoSize = False
        cb.Width = width
        cb.Cursor = WF.Cursors.Hand
        cb.Margin = WF.Padding(0, 0, 0, px(4))
        cb.BackColor = T.N0
        self.cb = cb
        self.text = text
        self.f = font(9)
        tw = width - px(44)
        cb.Height = max(px(24), measure(text, self.f, tw) + px(6))

        def paint(s, e):
            g = e.Graphics
            g.SmoothingMode = D2.SmoothingMode.AntiAlias
            g.Clear(cb.BackColor)
            tw_, th_ = px(32), px(18)
            y = px(3)
            path = _round_rect(0, y, tw_, th_, th_ // 2)
            en = cb.Enabled
            if cb.Checked:
                br = SD.SolidBrush(T.BRAND_500 if en else T.N400)
                g.FillPath(br, path)
                br.Dispose()
                kx = tw_ - th_ + px(2)
                kc = T.N0
            else:
                br = SD.SolidBrush(T.N0)
                g.FillPath(br, path)
                br.Dispose()
                pen = SD.Pen(T.N500 if en else T.N400, 1.5)
                g.DrawPath(pen, path)
                pen.Dispose()
                kx = px(2)
                kc = T.N500 if en else T.N400
            br = SD.SolidBrush(kc)
            g.FillEllipse(br, kx, y + px(2), th_ - px(4), th_ - px(4))
            br.Dispose()
            if cb.Focused:
                pen = SD.Pen(T.BRAND_400, 1.0)
                pen.DashStyle = D2.DashStyle.Dot
                g.DrawRectangle(pen, px(40), 0, cb.Width - px(41), cb.Height - 1)
                pen.Dispose()
            WF.TextRenderer.DrawText(g, self.text, self.f,
                                     SD.Rectangle(px(44), px(3), cb.Width - px(44),
                                                  cb.Height - px(3)),
                                     T.TEXT if en else T.N500, TF_WRAP)
        cb.Paint += paint
        cb.CheckedChanged += lambda s, e: (cb.Invalidate(),
                                           on_change() if on_change else None)
        cb.EnabledChanged += lambda s, e: cb.Invalidate()
        cb.GotFocus += lambda s, e: cb.Invalidate()
        cb.LostFocus += lambda s, e: cb.Invalidate()
        if info:
            tooltip(cb, wrap_text(info))

    @property
    def checked(self):
        return bool(self.cb.Checked)


class Segmented(object):
    """A short single choice: flat buttons side by side."""

    def __init__(self, items, selected, on_change=None, name=u""):
        fl = WF.FlowLayoutPanel()
        fl.FlowDirection = WF.FlowDirection.LeftToRight
        fl.WrapContents = False
        fl.AutoSize = True
        fl.Margin = WF.Padding(0, 0, 0, px(6))
        fl.AccessibleName = name
        self.panel = fl
        self.buttons = []
        self.on_change = None           # not during construction
        for i, text in enumerate(items):
            rb = WF.RadioButton()
            rb.Appearance = WF.Appearance.Button
            rb.FlatStyle = WF.FlatStyle.Flat
            rb.FlatAppearance.BorderColor = T.N300
            rb.FlatAppearance.BorderSize = 1
            rb.FlatAppearance.CheckedBackColor = T.BRAND_500
            rb.FlatAppearance.MouseOverBackColor = T.N100
            rb.UseVisualStyleBackColor = False
            rb.TextAlign = SD.ContentAlignment.MiddleCenter
            rb.Text = text
            rb.Font = font(9)
            rb.Height = px(28)
            rb.Width = WF.TextRenderer.MeasureText(text, font(9, True)).Width + px(24)
            rb.Margin = WF.Padding(0, 0, 0, 0)
            rb.Cursor = WF.Cursors.Hand
            self.buttons.append(rb)
            fl.Controls.Add(rb)
            rb.CheckedChanged += self._make_handler(rb)
        self.set(selected)
        self.on_change = on_change

    def _make_handler(self, rb):
        def h(s, e):
            self._style()
            if rb.Checked and self.on_change is not None:
                self.on_change()
        return h

    def _style(self):
        for b in self.buttons:
            if b.Checked:
                b.BackColor = T.BRAND_500
                b.ForeColor = T.N0
                b.Font = font(9, True)
            else:
                b.BackColor = T.N0
                b.ForeColor = T.TEXT if b.Enabled else T.N500
                b.Font = font(9)

    def set(self, index):
        for i, b in enumerate(self.buttons):
            b.Checked = (i == index)
        self._style()

    @property
    def index(self):
        for i, b in enumerate(self.buttons):
            if b.Checked:
                return i
        return 0


def list_view(columns, checkboxes=True, multi=True):
    lv = WF.ListView()
    lv.View = WF.View.Details
    lv.CheckBoxes = checkboxes
    lv.FullRowSelect = True
    lv.HideSelection = False
    lv.MultiSelect = multi
    lv.GridLines = False
    lv.BorderStyle = WF.BorderStyle.FixedSingle
    lv.Font = font(9)
    lv.HeaderStyle = WF.ColumnHeaderStyle.Clickable
    for text, w, align in columns:
        ch = lv.Columns.Add(text, px(w))
        if align == u"r":
            ch.TextAlign = WF.HorizontalAlignment.Right
    return lv


def fit_first_column(lv):
    try:
        others = sum(lv.Columns[i].Width for i in range(1, lv.Columns.Count))
        avail = lv.ClientSize.Width - others - px(4)
        lv.Columns[0].Width = max(px(140), avail)
    except Exception:
        pass


def form_base(title, w, h):
    f = WF.Form()
    f.Text = u"{0} — {1}".format(TOOL_FAMILY, title)
    f.Font = font(9)
    f.BackColor = T.N0
    f.ForeColor = T.TEXT
    f.AutoScaleMode = getattr(WF.AutoScaleMode, "None")
    f.StartPosition = WF.FormStartPosition.CenterScreen
    f.ShowInTaskbar = False
    f.KeyPreview = True
    area = WF.Screen.FromPoint(WF.Cursor.Position).WorkingArea
    f.Size = SD.Size(min(px(w), area.Width - px(20)), min(px(h), area.Height - px(20)))
    return f


def header_band(form, purpose, context):
    p = WF.Panel()
    p.Dock = WF.DockStyle.Top
    p.Height = px(64)
    p.BackColor = T.N50
    f_title = font(12, True)
    f_sub = font(9)

    def paint(s, e):
        g = e.Graphics
        g.SmoothingMode = D2.SmoothingMode.AntiAlias
        # pictogram: a sheet with a header band and rows
        x, y, d = px(16), px(12), px(40)
        br = SD.SolidBrush(T.N100)
        g.FillPath(br, _round_rect(x, y, d, d, px(6)))
        br.Dispose()
        pen = SD.Pen(T.BRAND_500, float(px(2)))
        g.DrawRectangle(pen, x + px(9), y + px(9), px(22), px(22))
        g.DrawLine(pen, x + px(9), y + px(16), x + px(31), y + px(16))
        pen2 = SD.Pen(T.BRAND_500, 1.0)
        for k in (22, 27):
            g.DrawLine(pen2, x + px(11), y + px(k), x + px(29), y + px(k))
        g.DrawLine(pen2, x + px(17), y + px(16), x + px(17), y + px(31))
        pen.Dispose()
        pen2.Dispose()
        tx = x + d + px(12)
        WF.TextRenderer.DrawText(g, TOOL_NAME, f_title,
                                 SD.Rectangle(tx, px(9), p.Width - tx - px(16),
                                              px(24)), T.TEXT, TF_LINE)
        WF.TextRenderer.DrawText(g, purpose + u"   ·   " + context[0], f_sub,
                                 SD.Rectangle(tx, px(34), p.Width - tx - px(16),
                                              px(20)), T.MUTED, TF_LINE)
        pen = SD.Pen(T.N300, 1.0)
        g.DrawLine(pen, 0, p.Height - 1, p.Width, p.Height - 1)
        pen.Dispose()
    p.Paint += paint
    p.Resize += lambda s, e: p.Invalidate()
    form.Controls.Add(p)
    return p


# -- small dialogs ---------------------------------------------------------------
def ask_text(owner, title, prompt, value=u""):
    f = form_base(title, 460, 190)
    f.FormBorderStyle = WF.FormBorderStyle.FixedDialog
    f.MaximizeBox = False
    f.MinimizeBox = False
    lb = label(prompt, width=px(420))
    lb.Location = SD.Point(px(16), px(16))
    tb = WF.TextBox()
    tb.Text = value
    tb.Font = font(9)
    tb.Location = SD.Point(px(16), lb.Bottom + px(6))
    tb.Width = px(420)
    ok = button(u"OK", True)
    ca = button(u"Cancel")
    ok.DialogResult = WF.DialogResult.OK
    ca.DialogResult = WF.DialogResult.Cancel
    ok.Location = SD.Point(px(436) - ok.Width - ca.Width - px(8), tb.Bottom + px(18))
    ca.Location = SD.Point(px(436) - ca.Width, tb.Bottom + px(18))
    for c in (lb, tb, ok, ca):
        f.Controls.Add(c)
    f.ClientSize = SD.Size(px(452), ok.Bottom + px(16))
    f.AcceptButton = ok
    f.CancelButton = ca
    res = f.ShowDialog(owner)
    txt = safe_str(tb.Text).strip()
    f.Dispose()
    return txt if res == WF.DialogResult.OK else None


def message(owner, title, text, kind=u"info"):
    icon = {u"info": WF.MessageBoxIcon.Information,
            u"warn": WF.MessageBoxIcon.Warning,
            u"error": WF.MessageBoxIcon.Error}.get(kind, WF.MessageBoxIcon.Information)
    if os.environ.get("AVA_TEST_NO_MODAL"):
        _UI.setdefault("messages", []).append((title, text))
        return
    WF.MessageBox.Show(owner, text, u"{0} — {1}".format(TOOL_FAMILY, title),
                       WF.MessageBoxButtons.OK, icon)


def confirm(owner, title, text):
    if os.environ.get("AVA_TEST_NO_MODAL"):
        return True
    return WF.MessageBox.Show(owner, text, u"{0} — {1}".format(
        TOOL_FAMILY, title), WF.MessageBoxButtons.YesNo,
        WF.MessageBoxIcon.Question) == WF.DialogResult.Yes


def open_path(path, folder=False):
    try:
        from System.Diagnostics import Process, ProcessStartInfo
        if folder:
            psi = ProcessStartInfo(u"explorer.exe", u'/select,"{0}"'.format(path))
        else:
            psi = ProcessStartInfo(path)
        psi.UseShellExecute = True
        Process.Start(psi)
    except Exception as ex:
        log_console(u"[WARN] Could not open {0}: {1}".format(path,
                                                             safe_error_msg(ex)))


class FiltersDialog(object):
    """Phase created / Workset / Design option, with element counts."""

    def __init__(self, values, current):
        self.result = None
        f = form_base(u"Filters", 940, 560)
        f.MinimumSize = SD.Size(px(700), px(420))
        self.form = f
        header_band(f, u"Export only elements of the ticked phases, worksets "
                       u"and design options", [u"Untick a value to leave its "
                                               u"elements out"])
        foot = WF.Panel()
        foot.Dock = WF.DockStyle.Bottom
        foot.Height = px(56)
        foot.BackColor = T.N50
        body = WF.TableLayoutPanel()
        body.Dock = WF.DockStyle.Fill
        body.ColumnCount = 3
        body.RowCount = 2
        body.Padding = WF.Padding(px(16), px(12), px(16), px(8))
        for i in range(3):
            body.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 33.33))
        body.RowStyles.Add(WF.RowStyle(WF.SizeType.Absolute, px(30)))
        body.RowStyles.Add(WF.RowStyle(WF.SizeType.Percent, 100))
        self.lists = []
        for i, name in enumerate(FACET_NAMES):
            body.Controls.Add(label(name, 9.75, True), i, 0)
            clb = WF.CheckedListBox()
            clb.CheckOnClick = True
            clb.Dock = WF.DockStyle.Fill
            clb.Font = font(9)
            clb.IntegralHeight = False
            clb.Margin = WF.Padding(0, 0, px(12), 0)
            vals = sorted(values[i].items(), key=lambda kv: kv[0].lower())
            keys = []
            for v, n in vals:
                idx = clb.Items.Add(u"{0}  ({1})".format(v, fmt_int(n)))
                allowed = current[i]
                clb.SetItemChecked(idx, allowed is None or v in allowed)
                keys.append(v)
            body.Controls.Add(clb, i, 1)
            self.lists.append((clb, keys))
        ok = button(u"Apply", True)
        ca = button(u"Cancel")
        allb = button(u"Tick all")
        ok.DialogResult = WF.DialogResult.OK
        ca.DialogResult = WF.DialogResult.Cancel

        def tick_all(s, e):
            for clb, keys in self.lists:
                for k in range(clb.Items.Count):
                    clb.SetItemChecked(k, True)
        allb.Click += tick_all

        def place(s=None, e=None):
            y = (foot.Height - ok.Height) // 2
            ca.Location = SD.Point(foot.Width - ca.Width - px(16), y)
            ok.Location = SD.Point(ca.Left - ok.Width - px(8), y)
            allb.Location = SD.Point(px(16), y)
        foot.Resize += place
        for c in (ok, ca, allb):
            foot.Controls.Add(c)
        f.Controls.Add(body)
        f.Controls.Add(foot)
        body.BringToFront()
        f.AcceptButton = ok
        f.CancelButton = ca
        place()

    def show(self, owner):
        if self.form.ShowDialog(owner) == WF.DialogResult.OK:
            out = []
            for clb, keys in self.lists:
                ticked = set(keys[k] for k in range(len(keys))
                             if clb.GetItemChecked(k))
                out.append(None if len(ticked) == len(keys) else ticked)
            self.result = out
        self.form.Dispose()
        return self.result


class PickerDialog(object):
    """Shared list for every ticked category + per-category custom lists."""
    SHARED = u"__shared__"

    def __init__(self, cats, shared, custom, units):
        self.cats = cats
        # keys saved by 1.4.4 and older name a family / project parameter
        # only by its name: replaced by the parameters found now
        found = {}
        for ci in cats:
            for k in ci.params.kinds:
                found[k] = True

        def renew(keys, avail):
            out = []
            for k in keys:
                for h in (resolve_keys([k], avail) or [k]):
                    if h not in out:
                        out.append(h)
            return out
        self.shared = renew(shared, found)
        own = dict((ci.name, ci.params.kinds) for ci in cats)
        self.custom = dict((k, renew(v, own.get(k, found)))
                           for k, v in custom.items())
        self.units = units
        self.view = self.SHARED
        self._loading = False
        self._rows = []
        f = form_base(u"Pick parameters", 1180, 760)
        f.MinimumSize = SD.Size(px(860), px(520))
        self.form = f
        header_band(f, u"Tick the parameters to export",
                    [u"Shared list: every ticked category that has the parameter. "
                     u"A category with its own list uses that instead."])
        foot = WF.Panel()
        foot.Dock = WF.DockStyle.Bottom
        foot.Height = px(56)
        foot.BackColor = T.N50
        self.status = label(u"", muted=True)
        self.status.AutoSize = False
        self.status.Height = px(20)
        ok = button(u"Use these parameters", True)
        ca = button(u"Cancel")
        ok.DialogResult = WF.DialogResult.OK
        ca.DialogResult = WF.DialogResult.Cancel

        def place(s=None, e=None):
            y = (foot.Height - ok.Height) // 2
            ca.Location = SD.Point(foot.Width - ca.Width - px(16), y)
            ok.Location = SD.Point(ca.Left - ok.Width - px(8), y)
            self.status.Location = SD.Point(px(16), (foot.Height - px(20)) // 2)
            self.status.Width = max(px(100), ok.Left - px(32))
        foot.Resize += place
        for c in (self.status, ok, ca):
            foot.Controls.Add(c)

        body = WF.TableLayoutPanel()
        body.Dock = WF.DockStyle.Fill
        body.ColumnCount = 2
        body.RowCount = 1
        body.Padding = WF.Padding(px(16), px(12), px(16), px(8))
        body.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Absolute, px(320)))
        body.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100))
        # left: list of views
        left = WF.TableLayoutPanel()
        left.Dock = WF.DockStyle.Fill
        left.RowCount = 3
        left.ColumnCount = 1
        left.RowStyles.Add(WF.RowStyle(WF.SizeType.Absolute, px(26)))
        left.RowStyles.Add(WF.RowStyle(WF.SizeType.Percent, 100))
        left.RowStyles.Add(WF.RowStyle(WF.SizeType.Absolute, px(44)))
        left.Margin = WF.Padding(0, 0, px(12), 0)
        left.Controls.Add(label(u"Categories", 9.75, True), 0, 0)
        self.lv_cat = list_view([(u"List", 190, u"l"), (u"Parameters", 100, u"l")],
                                checkboxes=False, multi=False)
        self.lv_cat.Dock = WF.DockStyle.Fill
        left.Controls.Add(self.lv_cat, 0, 1)
        self.btn_reset = button(u"Use shared list")
        tooltip(self.btn_reset, u"Remove this category's own list; it then uses "
                                u"the shared list again.")
        left.Controls.Add(self.btn_reset, 0, 2)
        # right: parameters
        right = WF.TableLayoutPanel()
        right.Dock = WF.DockStyle.Fill
        right.RowCount = 3
        right.ColumnCount = 1
        right.RowStyles.Add(WF.RowStyle(WF.SizeType.Absolute, px(40)))
        right.RowStyles.Add(WF.RowStyle(WF.SizeType.Percent, 100))
        right.RowStyles.Add(WF.RowStyle(WF.SizeType.Absolute, px(44)))
        bar = WF.FlowLayoutPanel()
        bar.Dock = WF.DockStyle.Fill
        bar.WrapContents = False
        bar.Controls.Add(label(u"Search", muted=True))
        self.search = WF.TextBox()
        self.search.Width = px(220)
        self.search.Font = font(9)
        self.search.Margin = WF.Padding(px(6), px(2), px(12), 0)
        self.search.AccessibleName = u"Search parameters"
        bar.Controls.Add(self.search)
        self.kind = Segmented([u"All", u"Instance", u"Type", u"Ticked"], 0,
                              self._reload, u"Show")
        bar.Controls.Add(self.kind.panel)
        right.Controls.Add(bar, 0, 0)
        self.lv = list_view([(u"Parameter", 260, u"l"), (u"Kind", 100, u"l"),
                             (u"Origin", 80, u"l"), (u"Group", 150, u"l"),
                             (u"Unit", 60, u"l"), (u"Categories", 80, u"r")])
        self.lv.Dock = WF.DockStyle.Fill
        right.Controls.Add(self.lv, 0, 1)
        tools = WF.FlowLayoutPanel()
        tools.Dock = WF.DockStyle.Fill
        tools.WrapContents = False
        tools.Padding = WF.Padding(0, px(6), 0, 0)
        self.btn_tick = button(u"Tick shown")
        self.btn_untick = button(u"Untick shown")
        self.btn_up = button(u"Move up")
        self.btn_down = button(u"Move down")
        self.btn_az = button(u"Ticked A–Z")
        for b in (self.btn_tick, self.btn_untick, self.btn_up, self.btn_down,
                  self.btn_az):
            tools.Controls.Add(b)
        right.Controls.Add(tools, 0, 2)
        body.Controls.Add(left, 0, 0)
        body.Controls.Add(right, 1, 0)
        f.Controls.Add(body)
        f.Controls.Add(foot)
        body.BringToFront()
        f.AcceptButton = None
        f.CancelButton = ca
        place()
        # data
        self.union = {}
        for ci in cats:
            cp = ci.params
            for key in cp.order:
                u_ = self.union.get(key)
                if u_ is None:
                    u_ = [set(), 0]
                    self.union[key] = u_
                u_[0].add(cp.kind_text(key))
                u_[1] += 1
        self.default_order = sorted(self.union.keys(), key=lambda k: (
            CATALOGUE[k].group.lower(), CATALOGUE[k].name.lower(), k))
        # events
        self.lv_cat.SelectedIndexChanged += lambda s, e: self._on_view()
        self.lv.ItemChecked += self._on_checked
        self.search.TextChanged += lambda s, e: self._reload()
        self.btn_tick.Click += lambda s, e: self._tick_shown(True)
        self.btn_untick.Click += lambda s, e: self._tick_shown(False)
        self.btn_up.Click += lambda s, e: self._move(-1)
        self.btn_down.Click += lambda s, e: self._move(1)
        self.btn_az.Click += lambda s, e: self._az()
        self.btn_reset.Click += lambda s, e: self._reset()
        self.lv.Resize += lambda s, e: fit_first_column(self.lv)
        self.lv_cat.Resize += lambda s, e: fit_first_column(self.lv_cat)
        self._fill_views()
        self.lv_cat.Items[0].Selected = True
        self._on_view()

    # -- state -----------------------------------------------------------------
    def _active(self):
        """The list being edited (shared, or the category's own)."""
        if self.view == self.SHARED:
            return self.shared
        return self.custom.get(self.view)

    def _effective(self, ci):
        if ci.name in self.custom:
            return self.custom[ci.name]
        return [k for k in self.shared if k in ci.params.kinds]

    def _cat(self, name):
        for ci in self.cats:
            if ci.name == name:
                return ci
        return None

    def _fill_views(self):
        self.lv_cat.BeginUpdate()
        self.lv_cat.Items.Clear()
        it = WF.ListViewItem(u"All ticked categories (shared list)")
        it.SubItems.Add(u"{0} ticked".format(len(self.shared)))
        it.Tag = self.SHARED
        it.Font = font(9, True)
        self.lv_cat.Items.Add(it)
        for ci in self.cats:
            it = WF.ListViewItem(ci.name)
            if ci.name in self.custom:
                it.SubItems.Add(u"Own list ({0})".format(len(self.custom[ci.name])))
            else:
                it.SubItems.Add(u"Shared ({0})".format(len(self._effective(ci))))
            it.Tag = ci.name
            self.lv_cat.Items.Add(it)
        self.lv_cat.EndUpdate()
        fit_first_column(self.lv_cat)

    def _refresh_view_labels(self):
        for it in self.lv_cat.Items:
            tag = safe_str(it.Tag)
            if tag == self.SHARED:
                it.SubItems[1].Text = u"{0} ticked".format(len(self.shared))
            else:
                ci = self._cat(tag)
                if tag in self.custom:
                    it.SubItems[1].Text = u"Own list ({0})".format(
                        len(self.custom[tag]))
                elif ci is not None:
                    it.SubItems[1].Text = u"Shared ({0})".format(
                        len(self._effective(ci)))

    def _on_view(self):
        sel = self.lv_cat.SelectedItems
        if sel.Count == 0:
            return
        self.view = safe_str(sel[0].Tag)
        self.btn_reset.Enabled = self.view != self.SHARED and \
            self.view in self.custom
        self._reload()

    def _keys_for_view(self):
        if self.view == self.SHARED:
            return self.default_order, self.shared
        ci = self._cat(self.view)
        keys = ci.params.default_keys() if ci is not None else []
        return keys, self._effective(ci) if ci is not None else []

    def _reload(self):
        keys, ticked = self._keys_for_view()
        tset = set(ticked)
        kset = set(keys)                # once, not once per ticked key
        order = [k for k in ticked if k in kset] + \
            [k for k in keys if k not in tset]
        q = safe_str(self.search.Text).strip().lower()
        mode = self.kind.index
        view_cp = None
        if self.view != self.SHARED:
            ci_view = self._cat(self.view)
            view_cp = ci_view.params if ci_view is not None else None
        self._loading = True
        self.lv.BeginUpdate()
        self.lv.Items.Clear()
        shown = 0
        for k in order:
            col = CATALOGUE.get(k)
            if col is None:
                continue
            if self.view == self.SHARED:
                kinds = self.union[k][0]
                kind = u"Instance+Type" if (u"Instance+Type" in kinds or
                                            len(kinds) > 1) else list(kinds)[0]
                ncat = self.union[k][1]
            else:
                kind = view_cp.kind_text(k) if view_cp is not None else u""
                ncat = 1
            if mode == 1 and kind == u"Type":
                continue
            if mode == 2 and kind == u"Instance":
                continue
            if mode == 3 and k not in tset:
                continue
            if q and q not in col.name.lower() and q not in col.group.lower() \
                    and q not in col.origin.lower():
                continue
            unit = u""
            if col.storage_name == u"Double":
                unit = self.units.rule_for(col.spec).symbol
            it = WF.ListViewItem(col.name)
            for t in (kind, col.origin, col.group, unit, fmt_int(ncat)):
                it.SubItems.Add(t)
            it.Tag = k
            it.Checked = k in tset
            self.lv.Items.Add(it)
            shown += 1
        self.lv.EndUpdate()
        self._loading = False
        fit_first_column(self.lv)
        self._status(shown)

    def _status(self, shown=None):
        if shown is None:
            shown = self.lv.Items.Count
        if self.view == self.SHARED:
            txt = u"Shared list: {0} parameter(s) ticked · {1} shown · " \
                  u"{2} categories with their own list".format(
                      len(self.shared), shown, len(self.custom))
        else:
            own = self.view in self.custom
            txt = u"{0}: {1} · {2} ticked · {3} shown".format(
                self.view, u"own list" if own else
                u"uses the shared list (a change here starts its own list)",
                len(self._effective(self._cat(self.view))), shown)
        self.status.Text = txt

    def _ensure_active(self):
        if self.view != self.SHARED and self.view not in self.custom:
            self.custom[self.view] = list(self._effective(self._cat(self.view)))
            self.btn_reset.Enabled = True
        return self._active()

    def _on_checked(self, sender, e):
        if self._loading:
            return
        key = safe_str(e.Item.Tag)
        lst = self._ensure_active()
        if e.Item.Checked and key not in lst:
            lst.append(key)
        elif not e.Item.Checked and key in lst:
            lst.remove(key)
        self._refresh_view_labels()
        self._status()

    def _tick_shown(self, on):
        lst = self._ensure_active()
        self._loading = True
        self.lv.BeginUpdate()
        shown = []
        for it in self.lv.Items:
            shown.append(safe_str(it.Tag))
            it.Checked = on
        self.lv.EndUpdate()
        have = set(lst)
        if on:
            for k in shown:
                if k not in have:
                    have.add(k)
                    lst.append(k)
        else:
            gone = set(shown)
            lst[:] = [k for k in lst if k not in gone]
        self._loading = False
        self._refresh_view_labels()
        self._status()

    def _move(self, delta):
        if self.lv.SelectedItems.Count != 1:
            return
        key = safe_str(self.lv.SelectedItems[0].Tag)
        lst = self._ensure_active()
        if key not in lst:
            return
        i = lst.index(key)
        j = i + delta
        if j < 0 or j >= len(lst):
            return
        lst[i], lst[j] = lst[j], lst[i]
        self._reload()
        for it in self.lv.Items:
            if safe_str(it.Tag) == key:
                it.Selected = True
                it.EnsureVisible()
                break

    def _az(self):
        lst = self._ensure_active()
        lst.sort(key=lambda k: CATALOGUE[k].name.lower() if k in CATALOGUE else k)
        self._reload()

    def _reset(self):
        if self.view in self.custom:
            del self.custom[self.view]
        self.btn_reset.Enabled = False
        self._refresh_view_labels()
        self._reload()

    def show(self, owner):
        res = self.form.ShowDialog(owner)
        self.form.Dispose()
        return res == WF.DialogResult.OK


class ResultDialog(object):
    def __init__(self, results):
        f = form_base(u"Export finished", 720, 400)
        f.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        f.MaximizeBox = False
        f.MinimizeBox = False
        self.form = f
        ok_all = bool(results) and all(r[u"ok"] for r in results)
        cancelled = any(r[u"cancelled"] for r in results) or not results
        overall = u"FAIL"
        if ok_all:
            vals = [r[u"overall"] for r in results]
            overall = u"FAIL" if u"FAIL" in vals else (u"REVIEW" if u"REVIEW"
                                                       in vals else u"PASS")
        if cancelled:
            word, tint = u"Cancelled", T.NA
            n_ok = len([r for r in results if r[u"ok"]])
            head = u"The export was cancelled; no workbook was written." \
                if not n_ok else u"The export was cancelled after {0} " \
                u"finished workbook(s), listed below.".format(n_ok)
        elif not ok_all:
            word, tint = u"Failed", T.FAIL
            head = u"The export failed: " + u"; ".join(
                r[u"error"] for r in results if r[u"error"])
        else:
            word = {u"PASS": u"Completed", u"REVIEW": u"Completed - review",
                    u"FAIL": u"Completed - checks failed"}[overall]
            tint = {u"PASS": T.PASS, u"REVIEW": T.REVIEW, u"FAIL": T.FAIL}[overall]
            head = u"Checks result: {0}".format(overall)
        band = WF.Panel()
        band.Dock = WF.DockStyle.Top
        band.Height = px(64)
        band.BackColor = tint
        lw = label(word, 13, True)
        lw.Location = SD.Point(px(16), px(8))
        lh = label(head, 9, False, width=px(680))
        lh.Location = SD.Point(px(16), px(38))
        band.Controls.Add(lw)
        band.Controls.Add(lh)
        body = WF.FlowLayoutPanel()
        body.Dock = WF.DockStyle.Fill
        body.FlowDirection = WF.FlowDirection.TopDown
        body.WrapContents = False
        body.AutoScroll = True
        body.Padding = WF.Padding(px(16), px(12), px(16), px(8))
        for r in results:
            if not r[u"ok"]:
                continue
            body.Controls.Add(label(IO.Path.GetFileName(r[u"path"]), 9.75, True))
            body.Controls.Add(label(
                u"{0} sheets · {1} elements · {2} · problems listed: {3}"
                .format(r[u"sheets"], fmt_int(r[u"elements"]),
                        fmt_duration(r[u"duration"]), fmt_int(r[u"problems"])),
                muted=True))
            body.Controls.Add(label(r[u"path"], muted=True, width=px(660)))
        foot = WF.Panel()
        foot.Dock = WF.DockStyle.Bottom
        foot.Height = px(56)
        foot.BackColor = T.N50
        first = next((r for r in results if r[u"ok"]), None)
        b_file = button(u"Open file", True)
        b_dir = button(u"Open folder")
        b_close = button(u"Close")
        b_close.DialogResult = WF.DialogResult.Cancel
        b_file.Enabled = first is not None
        b_dir.Enabled = first is not None
        if first is not None:
            b_file.Click += lambda s, e: (open_path(first[u"path"]), f.Close())
            b_dir.Click += lambda s, e: open_path(first[u"path"], folder=True)

        def place(s=None, e=None):
            y = (foot.Height - b_close.Height) // 2
            b_close.Location = SD.Point(foot.Width - b_close.Width - px(16), y)
            b_dir.Location = SD.Point(b_close.Left - b_dir.Width - px(8), y)
            b_file.Location = SD.Point(b_dir.Left - b_file.Width - px(8), y)
        foot.Resize += place
        for c in (b_file, b_dir, b_close):
            foot.Controls.Add(c)
        f.Controls.Add(body)
        f.Controls.Add(foot)
        f.Controls.Add(band)
        body.BringToFront()
        f.CancelButton = b_close
        place()
        self.first = first

    def show(self, owner):
        self.form.ShowDialog(owner)
        self.form.Dispose()


class MainWindow(object):
    """The single window: choose, pick, export - progress shown inline."""

    def __init__(self, doc, uidoc):
        self.doc = doc
        self.settings = load_settings()
        self.presets = load_presets()
        self.sources = list_sources(doc)
        try:
            self.sel_ids = list(uidoc.Selection.GetElementIds())
        except Exception:
            self.sel_ids = []
        try:
            self.view_name = elem_name(doc.ActiveView)
        except Exception:
            self.view_name = u""
        self.coll = None
        self._coll_cache = {}
        self.filters = [None, None, None]
        s = self.settings
        self.shared = [k for k in s.get(u"shared_keys", []) if isinstance(k, _string_types)]
        self.custom = dict((k, list(v)) for k, v in (s.get(u"custom", {}) or {}).items())
        self.ticked = set(s.get(u"categories", []) or [])
        self.busy = False
        self.working = False
        self.cancel = False
        self._loading = False
        self._last_pump = 0.0
        self.last_results = None
        self._build()

    # -- layout -----------------------------------------------------------------
    def _build(self):
        s = self.settings
        f = form_base(TOOL_NAME, 1260, 840)
        f.MinimumSize = SD.Size(px(1000), px(640))
        f.FormBorderStyle = WF.FormBorderStyle.Sizable
        self.form = f
        n_sel = len(self.sel_ids)
        ctx = u"{0}  ·  Revit {1}  ·  {2}".format(
            safe_str(self.doc.Title), ENV.revit_version,
            (u"{0} element(s) selected".format(fmt_int(n_sel)) if n_sel
             else u"nothing selected"))
        header_band(f, u"Every parameter of every element, to one Excel workbook",
                    [ctx])
        self._build_footer()
        body = WF.TableLayoutPanel()
        body.Dock = WF.DockStyle.Fill
        body.ColumnCount = 2
        body.RowCount = 1
        body.Padding = WF.Padding(px(16), 0, px(16), px(4))
        body.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Absolute, px(452)))
        body.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100))
        body.RowStyles.Add(WF.RowStyle(WF.SizeType.Percent, 100))
        self.body = body
        f.Controls.Add(body)
        body.BringToFront()
        # ---------------- left column (scrolls)
        lwrap = WF.Panel()
        lwrap.Dock = WF.DockStyle.Fill
        lwrap.AutoScroll = True
        lwrap.Margin = WF.Padding(0, 0, px(12), 0)
        lf = WF.FlowLayoutPanel()
        lf.FlowDirection = WF.FlowDirection.TopDown
        lf.WrapContents = False
        lf.AutoSize = True
        lf.AutoSizeMode = WF.AutoSizeMode.GrowAndShrink
        lf.Location = SD.Point(0, 0)
        lf.Padding = WF.Padding(0, 0, 0, px(12))
        lwrap.Controls.Add(lf)
        body.Controls.Add(lwrap, 0, 0)
        W = px(410)
        self.left_w = W
        # 1 What to export
        lf.Controls.Add(SectionHeader(1, u"What to export", W,
                                      u"Whole model: every element of the ticked "
                                      u"models. Active view and Selection apply to "
                                      u"the host model; linked models are always "
                                      u"exported whole. Element types are not "
                                      u"exported as rows - their parameters appear "
                                      u"on the instances.").panel)
        scope_box = WF.FlowLayoutPanel()
        scope_box.FlowDirection = WF.FlowDirection.TopDown
        scope_box.WrapContents = False
        scope_box.AutoSize = True
        scope_box.Margin = WF.Padding(0)
        self.card_model = OptionCard(u"Whole model", u"Every element of the ticked "
                                     u"models", W, self._on_scope)
        self.card_view = OptionCard(u"Active view", u"Elements visible in '{0}' - {1}"
                                    .format(self.view_name or u"the active view",
                                            u"host and linked models"
                                            if link_view_supported() else
                                            u"host model (linked models whole "
                                            u"before Revit 2024)"),
                                    W, self._on_scope)
        self.card_sel = OptionCard(u"Selection", (u"The {0} selected element(s), "
                                   u"exactly as selected".format(fmt_int(n_sel))
                                   if n_sel else u"Select elements in Revit first"),
                                   W, self._on_scope)
        self.card_sel.rb.Enabled = n_sel > 0
        for c in (self.card_model, self.card_view, self.card_sel):
            scope_box.Controls.Add(c.rb)
        lf.Controls.Add(scope_box)
        lf.Controls.Add(label(u"Models", 9, True))
        self.clb_src = WF.CheckedListBox()
        self.clb_src.CheckOnClick = True
        self.clb_src.Font = font(9)
        self.clb_src.Width = W
        self.clb_src.IntegralHeight = False
        self.clb_src.Height = px(22) * min(6, max(2, len(self.sources))) + px(6)
        self.clb_src.AccessibleName = u"Models to export"
        for src in self.sources:
            if src.is_host:
                txt = u"Host model: {0}".format(safe_str(self.doc.Title))
            elif src.loaded:
                txt = u"Link: {0}{1}".format(src.label, u"  ({0} instances)".format(
                    src.instances) if src.instances > 1 else u"")
            else:
                txt = u"Link: {0}  (not loaded)".format(src.label)
            i = self.clb_src.Items.Add(txt)
            self.clb_src.SetItemChecked(i, src.is_host)
        self.clb_src.ItemCheck += self._on_src_check
        lf.Controls.Add(self.clb_src)
        self.tg_perlink = Toggle(u"One workbook per model (file name + model name)",
                                 s.get(u"options", {}).get(u"per_link", False), W,
                                 self._update_summary)
        lf.Controls.Add(self.tg_perlink.cb)
        # 2 Filters
        lf.Controls.Add(SectionHeader(2, u"Filters", W,
                                      u"Leave out elements by phase created, workset "
                                      u"or design option. The lists show the values "
                                      u"found in the collected elements, with counts.")
                        .panel)
        self.lb_filters = label(u"No filter: every phase, workset and design option",
                                muted=True, width=W)
        lf.Controls.Add(self.lb_filters)
        self.btn_filters = button(u"Filters...")
        self.btn_filters.Click += lambda s_, e: self._on_filters()
        lf.Controls.Add(self.btn_filters)
        # 3 Layout
        lf.Controls.Add(SectionHeader(3, u"Layout", W,
                                      u"Sheet per category: flat house tables, header "
                                      u"in row 1. Sheet Link layout: header in row 3, "
                                      u"the kind of every column in row 2 (Identity, "
                                      u"Read-only, Type, Instance) - the layout the AVA "
                                      u"Sheet Link importer reads. All on one sheet: "
                                      u"every element of every category on one sheet.")
                        .panel)
        lay_box = WF.FlowLayoutPanel()
        lay_box.FlowDirection = WF.FlowDirection.TopDown
        lay_box.WrapContents = False
        lay_box.AutoSize = True
        lay_box.Margin = WF.Padding(0)
        self.card_per = OptionCard(u"Sheet per category", u"Flat tables, header in "
                                   u"row 1, one sheet per category", W,
                                   self._update_summary)
        self.card_link = OptionCard(u"Sheet Link layout", u"Header in row 3, column "
                                    u"kinds in row 2 - ready for the Sheet Link "
                                    u"import", W, self._update_summary)
        self.card_one = OptionCard(u"All on one sheet", u"Every element on one sheet; "
                                   u"Category, Family, Type, Length, Area, Volume "
                                   u"first", W, self._update_summary)
        for c in (self.card_per, self.card_link, self.card_one):
            lay_box.Controls.Add(c.rb)
        lf.Controls.Add(lay_box)
        # 4 Workbook
        lf.Controls.Add(SectionHeader(4, u"Workbook", W).panel)
        o = s.get(u"options", {}) or {}
        self.tg_boq = Toggle(u"BOQ - one line per Category + Family + Type + Size",
                             o.get(u"boq", True), W, self._update_summary,
                             u"Elements, Length (m), Area (m²), Volume (m³) per "
                             u"line as live COUNTIF / SUMIF on the data sheets.")
        self.tg_index = Toggle(u"Parameter Index - fill rate of every parameter",
                               o.get(u"index", True), W, self._update_summary)
        self.tg_counts = Toggle(u"Value Counts - elements per value (parameters "
                                u"with up to 50 values)", o.get(u"value_counts", False),
                                W, self._update_summary)
        self.tg_data = Toggle(u"Element data - UniqueId, level, host, room, "
                              u"group, location X Y Z",
                              o.get(u"element_data", True), W,
                              self._update_summary,
                              u"What Revit knows of an element beside its "
                              u"parameters, as extra columns at the end of the "
                              u"parameters. Coordinates from the internal "
                              u"origin of the element's own model. Empty "
                              u"columns are left out. Not with Identity only.")
        self.tg_quality = Toggle(u"Data Quality - repeated marks, duplicates, "
                                 u"demolished, zero quantities",
                                 o.get(u"quality", True), W,
                                 self._update_summary,
                                 u"Findings about the model on a sheet of their "
                                 u"own; nothing is left out of the export.")
        self.tg_mat = Toggle(u"Material Takeoff - area and volume per material "
                             u"(slower)", o.get(u"materials", False), W,
                             self._update_summary,
                             u"The areas and volumes Revit computes per "
                             u"material, body and paint apart. Revit works "
                             u"them out from the geometry of every element.")
        self.tg_pics = Toggle(u"Type Catalogue - a 3D picture of every type "
                              u"(slower)", o.get(u"pictures", False), W,
                              self._update_summary,
                              u"One row per type with a 3D picture of one of its "
                              u"elements. The pictures need a temporary 3D view: "
                              u"it is made inside one transaction group that is "
                              u"rolled back at the end, so the model stays "
                              u"unchanged (checked on the Checks sheet). Takes "
                              u"about a second per type.")
        self.tg_ifc = Toggle(u"IFC Class column", o.get(u"ifc", False), W,
                             self._update_summary,
                             u"Export to IFC As of the instance or type, else a "
                             u"default class by category.")
        self.tg_center = Toggle(u"Leave out centre-line categories (counted on the "
                                u"Method sheet)", o.get(u"skip_center_lines", True),
                                W, self._refresh_categories)
        self.tg_drop = Toggle(u"Leave out parameter columns that are empty for "
                              u"every element (listed on Parameter Index)",
                              o.get(u"drop_empty", True), W, self._update_summary)
        self.tg_open = Toggle(u"Open the workbook when done",
                              o.get(u"open_when_done", True), W)
        for t in (self.tg_boq, self.tg_index, self.tg_counts, self.tg_data,
                  self.tg_quality, self.tg_mat, self.tg_pics,
                  self.tg_ifc, self.tg_center, self.tg_drop, self.tg_open):
            lf.Controls.Add(t.cb)
        # 5 Units
        lf.Controls.Add(SectionHeader(5, u"Units", W,
                                      u"Length, Area and Volume as chosen. Other "
                                      u"measurable values: Metric (SI) - mm for "
                                      u"sizes, °C, L/s, Pa, W, VA, A, V, lx, lm, "
                                      u"kg, kN... where Revit accepts the unit, else "
                                      u"the project unit; or Project units for all of "
                                      u"them.").panel)
        u = s.get(u"units", {}) or {}
        self.cb_len = self._unit_row(lf, u"Length", [c[2] for c in LENGTH_CHOICES],
                                     u.get(u"length", 0), W)
        self.cb_area = self._unit_row(lf, u"Area", [c[2] for c in AREA_CHOICES],
                                      u.get(u"area", 0), W)
        self.cb_vol = self._unit_row(lf, u"Volume", [c[2] for c in VOLUME_CHOICES],
                                     u.get(u"volume", 0), W)
        mode_idx = 1 if u.get(u"other", u"metric") == u"project" else 0
        self.cb_other = self._unit_row(lf, u"Other values",
                                       [m[1] for m in OTHER_UNIT_MODES], mode_idx, W)
        self.cb_dec = self._unit_row(lf, u"Decimals",
                                     [d[1] for d in DECIMAL_CHOICES],
                                     u.get(u"decimals", DECIMAL_DEFAULT_IDX), W)
        # ---------------- right column
        right = WF.TableLayoutPanel()
        right.Dock = WF.DockStyle.Fill
        right.ColumnCount = 1
        right.RowCount = 5
        right.Margin = WF.Padding(0)
        for kind, v in ((WF.SizeType.Absolute, 48), (WF.SizeType.AutoSize, 0),
                        (WF.SizeType.Percent, 100), (WF.SizeType.Absolute, 48),
                        (WF.SizeType.AutoSize, 0)):
            right.RowStyles.Add(WF.RowStyle(kind, px(v) if kind ==
                                            WF.SizeType.Absolute else v))
        body.Controls.Add(right, 1, 0)
        self.right = right
        self.hdr_cats = SectionHeader(6, u"Categories", px(600),
                                      u"Tick the categories to export. Elements = "
                                      u"count after the filters. BOQ = the unit the "
                                      u"category is measured in on the BOQ sheet "
                                      u"(m, m², pcs); '-' = not in the BOQ (not a "
                                      u"physical element: systems, levels, legends, "
                                      u"imported .dwg files...). Non-physical = "
                                      u"model categories that are no building "
                                      u"elements (sketches, origins, systems, "
                                      u"CAD imports...): kept off the Model tab "
                                      u"and skipped by Tick shown on the All tab. "
                                      u"Parameters = which list the category "
                                      u"uses.")
        right.Controls.Add(self.hdr_cats.panel, 0, 0)
        bar = WF.FlowLayoutPanel()
        bar.Dock = WF.DockStyle.Fill
        bar.WrapContents = True
        bar.AutoSize = True
        bar.AutoSizeMode = WF.AutoSizeMode.GrowAndShrink
        bar.Margin = WF.Padding(0, 0, 0, px(6))
        lbs = label(u"Search", muted=True)
        lbs.Margin = WF.Padding(0, px(6), px(6), 0)
        bar.Controls.Add(lbs)
        self.tb_search = WF.TextBox()
        self.tb_search.Width = px(180)
        self.tb_search.Font = font(9)
        self.tb_search.Margin = WF.Padding(0, px(3), px(10), 0)
        self.tb_search.AccessibleName = u"Search categories"
        self.tb_search.TextChanged += lambda s_, e: self._refresh_categories()
        bar.Controls.Add(self.tb_search)
        self.seg_group = Segmented([u"All"] + GROUP_ORDER, 1,
                                   self._refresh_categories, u"Category group")
        self.seg_group.panel.Margin = WF.Padding(0, 0, px(10), 0)
        bar.Controls.Add(self.seg_group.panel)
        self.btn_tick = button(u"Tick shown")
        self.btn_untick = button(u"Untick shown")
        self.btn_tick.Click += lambda s_, e: self._tick_shown(True)
        self.btn_untick.Click += lambda s_, e: self._tick_shown(False)
        bar.Controls.Add(self.btn_tick)
        bar.Controls.Add(self.btn_untick)
        right.Controls.Add(bar, 0, 1)
        self.lv = list_view([(u"Category", 240, u"l"), (u"Group", 90, u"l"),
                             (u"Elements", 80, u"r"), (u"BOQ", 60, u"l"),
                             (u"Parameters", 140, u"l")])
        self.lv.Dock = WF.DockStyle.Fill
        self.lv.ItemChecked += self._on_cat_checked
        self.lv.Resize += lambda s_, e: fit_first_column(self.lv)
        right.Controls.Add(self.lv, 0, 2)
        self.hdr_par = SectionHeader(7, u"Parameters", px(600),
                                     u"All parameters: every parameter found on the "
                                     u"category. Identity only: ElementID, Family, "
                                     u"Type (and the BOQ / IFC columns). Picked list: "
                                     u"the parameters ticked in 'Pick parameters...' "
                                     u"- a shared list plus, where you want, a list of "
                                     u"a category's own.")
        right.Controls.Add(self.hdr_par.panel, 0, 3)
        prow = WF.FlowLayoutPanel()
        prow.Dock = WF.DockStyle.Fill
        prow.WrapContents = True
        prow.AutoSize = True
        prow.AutoSizeMode = WF.AutoSizeMode.GrowAndShrink
        prow.Margin = WF.Padding(0, 0, 0, px(8))
        modes = [PARAMS_ALL, PARAMS_IDENTITY, PARAMS_PICKED]
        pm = s.get(u"param_mode", PARAMS_ALL)
        self.seg_params = Segmented([PARAM_LABELS[m] for m in modes],
                                    modes.index(pm) if pm in modes else 0,
                                    self._on_param_mode, u"Parameters")
        self.seg_params.panel.Margin = WF.Padding(0, 0, px(10), 0)
        prow.Controls.Add(self.seg_params.panel)
        self.btn_pick = button(u"Pick parameters...")
        self.btn_pick.Click += lambda s_, e: self._on_pick()
        prow.Controls.Add(self.btn_pick)
        self.lb_params = label(u"", muted=True)
        self.lb_params.Margin = WF.Padding(px(10), px(8), 0, 0)
        prow.Controls.Add(self.lb_params)
        right.Controls.Add(prow, 0, 4)
        # initial state
        lay = s.get(u"layout", LAYOUT_PER_CATEGORY)
        {LAYOUT_SHEET_LINK: self.card_link, LAYOUT_ONE_SHEET: self.card_one}.get(
            lay, self.card_per).rb.Checked = True
        self._loading = True
        self.card_model.rb.Checked = True
        self._loading = False
        f.Shown += lambda s_, e: self._on_shown()
        f.FormClosing += self._on_closing
        f.KeyDown += self._on_key
        f.Resize += lambda s_, e: self._place_footer()

    def _unit_row(self, parent, text, items, idx, W):
        row = WF.FlowLayoutPanel()
        row.FlowDirection = WF.FlowDirection.LeftToRight
        row.WrapContents = False
        row.AutoSize = True
        row.Margin = WF.Padding(0, 0, 0, px(4))
        lb = label(text, width=px(110), wrap=False)
        lb.Margin = WF.Padding(0, px(4), 0, 0)
        cb = WF.ComboBox()
        cb.DropDownStyle = WF.ComboBoxStyle.DropDownList
        cb.Font = font(9)
        cb.Width = W - px(120)
        cb.AccessibleName = text + u" unit"
        for it in items:
            cb.Items.Add(it)
        idx = as_int(idx, 0)
        cb.SelectedIndex = idx if 0 <= idx < len(items) else 0
        cb.SelectedIndexChanged += lambda s_, e: self._update_summary()
        row.Controls.Add(lb)
        row.Controls.Add(cb)
        parent.Controls.Add(row)
        return cb

    def _build_footer(self):
        f = self.form
        foot = WF.Panel()
        foot.Dock = WF.DockStyle.Bottom
        foot.Height = px(104)
        foot.BackColor = T.N50

        def paint(s_, e):
            pen = SD.Pen(T.N300, 1.0)
            e.Graphics.DrawLine(pen, 0, 0, foot.Width, 0)
            pen.Dispose()
        foot.Paint += paint
        self.foot = foot
        s = self.settings
        self.lb_save = label(u"Save to", 9, True)
        self.tb_path = WF.TextBox()
        self.tb_path.Font = font(9)
        self.tb_path.AccessibleName = u"Workbook path"
        folder = s.get(u"last_folder") or u""
        if not folder or not IO.Directory.Exists(folder):
            try:
                folder = IO.Path.GetDirectoryName(self.doc.PathName) or u""
            except Exception:
                folder = u""
        if not folder or not IO.Directory.Exists(folder):
            folder = System.Environment.GetFolderPath(
                System.Environment.SpecialFolder.MyDocuments)
        name = u"{0} - Category Parameters.xlsx".format(
            safe_file_part(IO.Path.GetFileNameWithoutExtension(
                safe_str(self.doc.Title)) or u"Model"))
        self.tb_path.Text = IO.Path.Combine(folder, name)
        self.btn_browse = button(u"Browse...")
        self.btn_browse.Click += lambda s_, e: self._on_browse()
        self.lb_preset = label(u"Preset", 9, True)
        self.cb_preset = WF.ComboBox()
        self.cb_preset.DropDownStyle = WF.ComboBoxStyle.DropDownList
        self.cb_preset.Font = font(9)
        self.cb_preset.Width = px(180)
        self.cb_preset.AccessibleName = u"Preset"
        self.btn_load = button(u"Load")
        self.btn_save = button(u"Save as...")
        self.btn_del = button(u"Delete")
        self.btn_load.Click += lambda s_, e: self._preset_load()
        self.btn_save.Click += lambda s_, e: self._preset_save()
        self.btn_del.Click += lambda s_, e: self._preset_delete()
        self.lb_summary = label(u"", muted=True)
        self.lb_summary.AutoSize = False
        self.bar = WF.ProgressBar()
        self.bar.Minimum = 0
        self.bar.Maximum = 1000
        self.bar.Visible = False
        self.lb_status = label(u"", muted=True)
        self.lb_status.AutoSize = False
        self.lb_status.Visible = False
        self.btn_cancel = button(u"Cancel export")
        self.btn_cancel.Visible = False
        self.btn_cancel.Click += lambda s_, e: self._on_cancel()
        self.btn_export = button(u"Export", True, px(120))
        self.btn_export.Click += lambda s_, e: self._on_export()
        self.btn_close = button(u"Close")
        self.btn_close.Click += lambda s_, e: self.form.Close()
        for c in (self.lb_save, self.tb_path, self.btn_browse, self.lb_preset,
                  self.cb_preset, self.btn_load, self.btn_save, self.btn_del,
                  self.lb_summary, self.bar, self.lb_status, self.btn_cancel,
                  self.btn_export, self.btn_close):
            foot.Controls.Add(c)
        foot.Resize += lambda s_, e: self._place_footer()
        f.Controls.Add(foot)
        self._fill_presets()

    def _place_footer(self):
        foot = self.foot
        W = foot.ClientSize.Width
        m = px(16)
        y1 = px(12)
        h = px(32)
        self.lb_save.Location = SD.Point(m, y1 + px(8))
        x = m + self.lb_save.PreferredWidth + px(8)
        right_block = (self.lb_preset.PreferredWidth + px(8) + self.cb_preset.Width +
                       self.btn_load.Width + self.btn_save.Width +
                       self.btn_del.Width + px(36))
        path_w = max(px(200), W - x - self.btn_browse.Width - right_block - m - px(16))
        self.tb_path.Location = SD.Point(x, y1 + px(5))
        self.tb_path.Width = path_w
        self.btn_browse.Location = SD.Point(self.tb_path.Right + px(6), y1)
        xr = self.btn_browse.Right + px(24)
        self.lb_preset.Location = SD.Point(xr, y1 + px(8))
        self.cb_preset.Location = SD.Point(self.lb_preset.Right + px(8), y1 + px(5))
        self.btn_load.Location = SD.Point(self.cb_preset.Right + px(6), y1)
        self.btn_save.Location = SD.Point(self.btn_load.Right + px(6), y1)
        self.btn_del.Location = SD.Point(self.btn_save.Right + px(6), y1)
        y2 = y1 + h + px(14)
        self.btn_close.Location = SD.Point(W - m - self.btn_close.Width, y2)
        self.btn_export.Location = SD.Point(self.btn_close.Left - px(8) -
                                            self.btn_export.Width, y2)
        self.btn_cancel.Location = SD.Point(self.btn_export.Left - px(8) -
                                            self.btn_cancel.Width, y2)
        left_end = (self.btn_cancel.Left if self.btn_cancel.Visible
                    else self.btn_export.Left) - px(16)
        self.lb_summary.Location = SD.Point(m, y2 + px(8))
        self.lb_summary.Size = SD.Size(max(px(100), left_end - m), px(20))
        self.bar.Location = SD.Point(m, y2 + px(2))
        self.bar.Size = SD.Size(max(px(100), (left_end - m) // 3), px(12))
        self.lb_status.Location = SD.Point(m, y2 + px(16))
        self.lb_status.Size = SD.Size(max(px(100), left_end - m), px(18))

    # -- state helpers -------------------------------------------------------------
    def _scope(self):
        if self.card_sel.rb.Checked:
            return SCOPE_SELECTION
        if self.card_view.rb.Checked:
            return SCOPE_VIEW
        return SCOPE_MODEL

    def _layout(self):
        if self.card_link.rb.Checked:
            return LAYOUT_SHEET_LINK
        if self.card_one.rb.Checked:
            return LAYOUT_ONE_SHEET
        return LAYOUT_PER_CATEGORY

    def _param_mode(self):
        return [PARAMS_ALL, PARAMS_IDENTITY, PARAMS_PICKED][self.seg_params.index]

    def _src_indices(self, override=None):
        out = []
        for i in range(self.clb_src.Items.Count):
            on = self.clb_src.GetItemChecked(i)
            if override is not None and override[0] == i:
                on = override[1]
            if on and self.sources[i].loaded:
                out.append(i)
        return out

    def _options(self):
        o = ExportOptions()
        o.boq = self.tg_boq.checked
        o.index = self.tg_index.checked
        o.value_counts = self.tg_counts.checked
        o.ifc = self.tg_ifc.checked
        o.skip_center_lines = self.tg_center.checked
        o.open_when_done = self.tg_open.checked
        o.per_link = self.tg_perlink.checked
        o.drop_empty = self.tg_drop.checked
        o.pictures = self.tg_pics.checked
        o.element_data = self.tg_data.checked
        o.quality = self.tg_quality.checked
        o.materials = self.tg_mat.checked
        return o

    def _units(self):
        return UnitPolicy(self.doc, self.cb_len.SelectedIndex,
                          self.cb_area.SelectedIndex, self.cb_vol.SelectedIndex,
                          OTHER_UNIT_MODES[self.cb_other.SelectedIndex][0],
                          self.cb_dec.SelectedIndex)

    def _status(self, text):
        self.lb_status.Text = text
        if not self.busy:
            self.lb_summary.Text = text
        now = time.time()
        if now - self._last_pump > 0.1:
            self._last_pump = now
            _pump()

    # -- collection --------------------------------------------------------------
    def _on_shown(self):
        self._place_footer()
        fit_first_column(self.lv)
        self._collect()
        self.lv.Focus()

    def _on_scope(self):
        if self._loading:
            return
        self._collect()

    def _on_src_check(self, sender, e):
        if self._loading:
            return
        if not self.sources[e.Index].loaded:
            e.NewValue = WF.CheckState.Unchecked
            return
        on = e.NewValue == WF.CheckState.Checked
        self._collect(override=(e.Index, on))

    def _collect(self, override=None):
        srcs = tuple(self._src_indices(override))
        key = (srcs, self._scope())
        coll = self._coll_cache.get(key)
        if coll is None:
            self._set_enabled(False)
            try:
                self._status(u"Reading the model...")
                coll = collect(self.sources, list(srcs), self._scope(),
                               self.sel_ids,
                               progress=lambda n, lbl: self._status(
                                   u"Reading {0}: {1} elements".format(
                                       lbl, fmt_int(n))))
                self._coll_cache[key] = coll
            finally:
                self._set_enabled(True)
        self.coll = coll
        if any(x is not None for x in self.filters) and \
                any(ci.facets is None for ci in coll.cats.values()):
            self._set_enabled(False)
            try:
                ensure_facets(coll, lambda n: self._status(
                    u"Reading phases / worksets / options: {0}".format(
                        fmt_int(n))))
            finally:
                self._set_enabled(True)
        self._refresh_categories()

    # -- categories list -------------------------------------------------------
    def _refresh_categories(self):
        if self.coll is None:
            return
        q = safe_str(self.tb_search.Text).strip().lower()
        gi = self.seg_group.index
        group = None if gi == 0 else GROUP_ORDER[gi - 1]
        skip = self.tg_center.checked
        self._loading = True
        self.lv.BeginUpdate()
        self.lv.Items.Clear()
        for name in self.coll.names():
            ci = self.coll.cats[name]
            if group and ci.group != group:
                continue
            if q and q not in name.lower():
                continue
            n = filtered_count(ci, self.filters)
            it = WF.ListViewItem(name)
            it.SubItems.Add(ci.group)
            it.SubItems.Add(fmt_int(n))
            bu = boq_unit(ci)
            it.SubItems.Add(bu if bu else u"\u2013")
            left_out = skip and ci.center_line
            it.SubItems.Add(u"Left out (centre line)" if left_out else
                            self._param_state(ci))
            it.Tag = name
            if left_out or n == 0 or ci.np_reason:
                it.ForeColor = T.N500
            it.Checked = (name in self.ticked) and not left_out
            self.lv.Items.Add(it)
        self.lv.EndUpdate()
        self._loading = False
        fit_first_column(self.lv)
        self._update_summary()

    def _param_state(self, ci):
        mode = self._param_mode()
        if mode == PARAMS_ALL:
            return u"All" + (u" ({0})".format(len(ci.params.order))
                             if ci.params else u"")
        if mode == PARAMS_IDENTITY:
            return u"Identity only"
        if ci.name in self.custom:
            return u"Own list ({0})".format(len(self.custom[ci.name]))
        if ci.params is not None:
            return u"Shared list ({0})".format(
                len(resolve_keys(self.shared, ci.params.kinds)))
        return u"Shared list"

    def _on_cat_checked(self, sender, e):
        if self._loading:
            return
        name = safe_str(e.Item.Tag)
        ci = self.coll.cats.get(name) if self.coll else None
        if ci is not None and self.tg_center.checked and ci.center_line \
                and e.Item.Checked:
            self._loading = True
            e.Item.Checked = False
            self._loading = False
            return
        if e.Item.Checked:
            self.ticked.add(name)
        else:
            self.ticked.discard(name)
        self._update_summary()

    def _tick_shown(self, on):
        self._loading = True
        for it in self.lv.Items:
            name = safe_str(it.Tag)
            ci = self.coll.cats.get(name)
            if on and self.tg_center.checked and ci.center_line:
                continue
            if on and self.seg_group.index == 0 and ci.np_reason:
                continue                # All tab: never bulk-tick these
            it.Checked = on
            if on:
                self.ticked.add(name)
            else:
                self.ticked.discard(name)
        self._loading = False
        self._update_summary()

    def _chosen(self):
        if self.coll is None:
            return []
        skip = self.tg_center.checked
        return [n for n in self.coll.names() if n in self.ticked and
                not (skip and self.coll.cats[n].center_line)]

    def _update_summary(self):
        if self._loading or not hasattr(self, "lb_params"):
            return
        names = self._chosen()
        n_el = sum(filtered_count(self.coll.cats[n], self.filters)
                   for n in names) if self.coll else 0
        parts = [u"{0} categor{1}".format(len(names), u"y" if len(names) == 1
                                          else u"ies"),
                 u"{0} elements".format(fmt_int(n_el)),
                 LAYOUT_LABELS[self._layout()],
                 PARAM_LABELS[self._param_mode()]]
        if self.tg_perlink.checked and len(self._src_indices()) > 1:
            parts.append(u"one workbook per model")
        if self.tg_pics.checked:
            parts.append(u"pictures of every type")
        gi = self.seg_group.index if hasattr(self, "seg_group") else 0
        if gi > 0 and self.coll is not None:
            hidden = len([n for n in names
                          if self.coll.cats[n].group != GROUP_ORDER[gi - 1]])
            if hidden:
                parts.append(u"{0} ticked on other tabs".format(hidden))
        if not self.busy:
            self.lb_summary.Text = u"  ·  ".join(parts)
        mode = self._param_mode()
        self.btn_pick.Enabled = not self.busy
        if mode == PARAMS_PICKED:
            self.lb_params.Text = u"Shared list: {0} · own lists: {1}".format(
                len(self.shared), len(self.custom))
        elif mode == PARAMS_ALL:
            self.lb_params.Text = u"Every parameter found on each category"
        else:
            self.lb_params.Text = u"ElementID, Family, Type only"

    def _on_param_mode(self):
        if self._loading or self.coll is None:
            return
        self._refresh_categories()

    # -- filters / picker -------------------------------------------------------
    def _on_filters(self):
        if self.coll is None:
            return
        self._set_enabled(False)
        try:
            ensure_facets(self.coll, lambda n: self._status(
                u"Reading phases / worksets / options: {0}".format(fmt_int(n))))
        finally:
            self._set_enabled(True)
        dlg = FiltersDialog(facet_values(self.coll), self.filters)
        res = dlg.show(self.form)
        if res is not None:
            self.filters = res
            self._filters_label()
            self._refresh_categories()

    def _filters_label(self):
        parts = []
        for name, f in zip(FACET_NAMES, self.filters):
            if f is not None:
                parts.append(u"{0}: {1}".format(name, u", ".join(sorted(f)) or
                                                u"none"))
        txt = u"; ".join(parts) if parts else \
            u"No filter: every phase, workset and design option"
        self.lb_filters.Text = txt
        self.lb_filters.Height = measure(txt, self.lb_filters.Font,
                                         self.lb_filters.Width) + px(2)
        return txt

    def _discover(self, names):
        todo = [self.coll.cats[n] for n in names if self.coll.cats[n].params is None]
        for k, ci in enumerate(todo):
            head = u"Reading parameters of {0} ({1} of {2})".format(
                ci.name, k + 1, len(todo))
            self._status(head)
            ci.params = discover_category(
                ci, self.sources,
                progress=lambda d, t, _h=head: self._status(
                    u"{0}: {1} of {2} elements".format(_h, fmt_int(d),
                                                       fmt_int(t))))
            _pump()

    def _on_pick(self):
        names = self._chosen()
        if not names:
            message(self.form, u"Pick parameters", u"Tick at least one category "
                    u"first; the list shows the parameters of the ticked categories.")
            return
        self._set_enabled(False)
        try:
            self._discover(names)
        finally:
            self._set_enabled(True)
        cats = [self.coll.cats[n] for n in names]
        dlg = PickerDialog(cats, self.shared, self.custom, self._units())
        if dlg.show(self.form):
            self.shared = dlg.shared
            self.custom = dlg.custom
            if self._param_mode() != PARAMS_PICKED:
                self.seg_params.set(2)
            self._refresh_categories()
        self._status(u"")
        self._update_summary()

    # -- output / presets ------------------------------------------------------
    def _on_browse(self):
        d = WF.SaveFileDialog()
        d.Title = u"Save the workbook as"
        d.Filter = u"Excel workbook (*.xlsx)|*.xlsx"
        d.DefaultExt = u"xlsx"
        d.OverwritePrompt = True
        try:
            d.InitialDirectory = IO.Path.GetDirectoryName(self.tb_path.Text)
            d.FileName = IO.Path.GetFileName(self.tb_path.Text)
        except Exception:
            pass
        if d.ShowDialog(self.form) == WF.DialogResult.OK:
            self.tb_path.Text = d.FileName
        d.Dispose()

    def _state(self):
        return {
            u"layout": self._layout(),
            u"options": self._options().to_dict(),
            u"units": {u"length": self.cb_len.SelectedIndex,
                       u"area": self.cb_area.SelectedIndex,
                       u"volume": self.cb_vol.SelectedIndex,
                       u"other": OTHER_UNIT_MODES[self.cb_other.SelectedIndex][0],
                       u"decimals": self.cb_dec.SelectedIndex},
            u"param_mode": self._param_mode(),
            u"shared_keys": list(self.shared),
            u"custom": dict((k, list(v)) for k, v in self.custom.items()),
            u"categories": sorted(self.ticked),
        }

    def _apply_state(self, st):
        self._loading = True
        lay = st.get(u"layout", LAYOUT_PER_CATEGORY)
        {LAYOUT_SHEET_LINK: self.card_link, LAYOUT_ONE_SHEET: self.card_one}.get(
            lay, self.card_per).rb.Checked = True
        o = st.get(u"options", {}) or {}
        for t, k in ((self.tg_boq, u"boq"), (self.tg_index, u"index"),
                     (self.tg_counts, u"value_counts"), (self.tg_ifc, u"ifc"),
                     (self.tg_center, u"skip_center_lines"),
                     (self.tg_open, u"open_when_done"),
                     (self.tg_perlink, u"per_link"),
                     (self.tg_drop, u"drop_empty"),
                     (self.tg_pics, u"pictures"),
                     (self.tg_data, u"element_data"),
                     (self.tg_quality, u"quality"),
                     (self.tg_mat, u"materials")):
            if k in o:
                t.cb.Checked = bool(o[k])
        u = st.get(u"units", {}) or {}
        for cb, k in ((self.cb_len, u"length"), (self.cb_area, u"area"),
                      (self.cb_vol, u"volume"), (self.cb_dec, u"decimals")):
            v = as_int(u.get(k, 0), -1)
            if 0 <= v < cb.Items.Count:
                cb.SelectedIndex = v
        self.cb_other.SelectedIndex = 1 if u.get(u"other") == u"project" else 0
        modes = [PARAMS_ALL, PARAMS_IDENTITY, PARAMS_PICKED]
        pm = st.get(u"param_mode", PARAMS_ALL)
        self.seg_params.set(modes.index(pm) if pm in modes else 0)
        self.shared = list(st.get(u"shared_keys", []) or [])
        self.custom = dict((k, list(v)) for k, v in
                           (st.get(u"custom", {}) or {}).items())
        self.ticked = set(st.get(u"categories", []) or [])
        self._loading = False
        self._refresh_categories()

    def _fill_presets(self, select=None):
        self.cb_preset.Items.Clear()
        for name in sorted(self.presets.keys(), key=lambda s: s.lower()):
            self.cb_preset.Items.Add(name)
        if select is not None and select in self.presets:
            self.cb_preset.SelectedItem = select
        elif self.cb_preset.Items.Count:
            self.cb_preset.SelectedIndex = 0
        has = self.cb_preset.Items.Count > 0
        if hasattr(self, "btn_load"):
            self.btn_load.Enabled = has
            self.btn_del.Enabled = has

    def _preset_save(self):
        cur = safe_str(self.cb_preset.SelectedItem) if self.cb_preset.SelectedItem \
            is not None else u""
        name = ask_text(self.form, u"Save preset", u"Name of the preset (layout, "
                        u"options, units, categories and parameter lists):", cur)
        if not name:
            return
        if name in self.presets and not confirm(
                self.form, u"Save preset", u"Replace the preset '{0}'?".format(name)):
            return
        self.presets[name] = self._state()
        save_presets(self.presets)
        self._fill_presets(name)

    def _preset_load(self):
        if self.cb_preset.SelectedItem is None:
            return
        name = safe_str(self.cb_preset.SelectedItem)
        st = self.presets.get(name)
        if st:
            self._apply_state(st)
            self._status(u"Preset '{0}' loaded".format(name))

    def _preset_delete(self):
        if self.cb_preset.SelectedItem is None:
            return
        name = safe_str(self.cb_preset.SelectedItem)
        if not confirm(self.form, u"Delete preset",
                       u"Delete the preset '{0}'?".format(name)):
            return
        self.presets.pop(name, None)
        save_presets(self.presets)
        self._fill_presets()

    # -- export -----------------------------------------------------------------
    def _set_enabled(self, on):
        self.working = not on           # model read / discovery / export
        self.body.Enabled = on
        for c in (self.tb_path, self.btn_browse, self.cb_preset, self.btn_load,
                  self.btn_save, self.btn_del, self.btn_export):
            c.Enabled = on
        if on:
            self._fill_presets(safe_str(self.cb_preset.SelectedItem)
                               if self.cb_preset.SelectedItem is not None else None)

    def _progress(self, frac, text):
        self.bar.Value = max(0, min(1000, int(frac * 1000)))
        self.lb_status.Text = text
        now = time.time()
        if now - self._last_pump > 0.1:
            self._last_pump = now
            _pump()

    def _on_cancel(self):
        self.cancel = True
        self.lb_status.Text = u"Cancelling..."

    def build_job(self):
        job = ExportJob()
        job.sources = self.sources
        job.src_indices = self._src_indices()
        job.collection = self.coll
        job.categories = self._chosen()
        job.layout = self._layout()
        job.param_mode = self._param_mode()
        job.shared_keys = list(self.shared)
        job.custom = dict((k, list(v)) for k, v in self.custom.items())
        job.filters = list(self.filters)
        job.options = self._options()
        job.units = self._units()
        job.out_path = safe_str(self.tb_path.Text).strip()
        job.scope = self._scope()
        job.scope_label = scope_label(job.scope, self.view_name, len(self.sel_ids),
                                      any(not self.sources[i].is_host
                                          for i in job.src_indices))
        job.filter_label = self._filters_label() if any(
            f is not None for f in self.filters) else u"None"
        job.model_title = safe_str(self.doc.Title)
        return job

    def _on_export(self):
        if self.busy or getattr(self, "working", False):
            return
        names = self._chosen()
        # ticks the list does not show (another tab, the search, or a tick
        # remembered from an earlier run) are named before they are exported
        shown = set(safe_str(it.Tag) for it in self.lv.Items)
        off = [n for n in names if n not in shown]
        if off:
            listed = u", ".join(u"{0} ({1})".format(n, self.coll.cats[n].group)
                                for n in off[:25])
            if len(off) > 25:
                listed += u" and {0} more".format(len(off) - 25)
            if not confirm(self.form, u"Categories not shown",
                           u"{0} ticked categor{1} not shown in the list now "
                           u"(another tab, the search, or ticked in an earlier "
                           u"run):\n\n{2}\n\nExport {3} as well?\n\nYes = "
                           u"export them too.  No = untick them and export the "
                           u"rest.".format(len(off), u"y is" if len(off) == 1
                                           else u"ies are", listed,
                                           u"it" if len(off) == 1 else u"them")):
                for n in off:
                    self.ticked.discard(n)
                self._refresh_categories()
                names = self._chosen()
        if not names:
            message(self.form, u"Nothing to export", u"Tick at least one category.",
                    u"warn")
            return
        if not self._src_indices():
            message(self.form, u"Nothing to export", u"Tick at least one model.",
                    u"warn")
            return
        job = self.build_job()
        for path, _srcs in plan_outputs(job):
            err = check_target(path)
            if err:
                message(self.form, u"Cannot save", err, u"warn")
                return
        if job.param_mode == PARAMS_PICKED and not job.shared_keys and \
                not job.custom:
            if not confirm(self.form, u"No parameters picked",
                           u"No parameter is picked, so only ElementID, Family and "
                           u"Type are exported. Continue?"):
                return
        self.busy = True
        self.cancel = False
        self._set_enabled(False)
        self.btn_close.Enabled = False
        self.lb_summary.Visible = False
        self.bar.Visible = True
        self.lb_status.Visible = True
        self.bar.Value = 0
        self.btn_cancel.Visible = True
        self._place_footer()
        _pump()
        results = []
        try:
            results = run_export(job, progress=self._progress,
                                 cancelled=lambda: self.cancel)
        except Exception as ex:
            results = [{u"path": job.out_path, u"ok": False, u"cancelled": False,
                        u"error": safe_error_msg(ex), u"sheets": 0,
                        u"elements": 0, u"overall": u"", u"duration": 0.0,
                        u"problems": 0, u"log": u""}]
        finally:
            self.busy = False
            self._set_enabled(True)
            self.btn_close.Enabled = True
            self.bar.Visible = False
            self.lb_status.Visible = False
            self.btn_cancel.Visible = False
            self.lb_summary.Visible = True
            self.lb_status.Text = u""
            self._place_footer()
        self.last_results = results
        self._save_settings()
        try:
            self.settings[u"last_folder"] = IO.Path.GetDirectoryName(job.out_path)
            save_settings(self.settings)
        except Exception:
            pass
        self._refresh_categories()
        ok = [r for r in results if r[u"ok"]]
        if ok and job.options.open_when_done and \
                not os.environ.get("AVA_TEST_NO_MODAL"):
            open_path(ok[0][u"path"])
        if not os.environ.get("AVA_TEST_NO_MODAL"):
            ResultDialog(results).show(self.form)

    # -- window events -------------------------------------------------------------
    def _save_settings(self):
        st = self._state()
        self.settings.update(st)
        try:
            folder = IO.Path.GetDirectoryName(safe_str(self.tb_path.Text))
            if folder and IO.Directory.Exists(folder):
                self.settings[u"last_folder"] = folder
        except Exception:
            pass
        save_settings(self.settings)

    def _on_closing(self, sender, e):
        if self.busy:
            self.cancel = True
            e.Cancel = True
            return
        if getattr(self, "working", False):
            # the model is being read (events are pumped meanwhile): closing
            # now would dispose the window under the running loop
            e.Cancel = True
            return
        self._save_settings()

    def _on_key(self, sender, e):
        if e.Control and e.KeyCode == WF.Keys.Enter:
            # the shortcut must not bypass a disabled Export button (model
            # still being read, export running)
            if self.btn_export.Enabled and not self.busy:
                self._on_export()
            e.Handled = True
        elif e.Control and e.KeyCode == WF.Keys.F and not self.busy:
            self.tb_search.Focus()
            e.Handled = True

    def show(self):
        self.form.ShowDialog()
        self.form.Dispose()


# =============================================================================
# 13  ENTRY POINT
# =============================================================================
def close_rps_window():
    """Best effort: close the RevitPythonShell console after a clean run."""
    try:
        __window__.Close()                                     # noqa: F821
    except Exception:
        pass


def main():
    doc = ENV.doc
    if doc is None:
        message(None, TOOL_NAME, u"Open a Revit project first.", u"warn")
        return False
    try:
        if doc.IsFamilyDocument:
            message(None, TOOL_NAME, u"This tool exports project models. Open a "
                    u"project, not a family.", u"warn")
            return False
    except Exception:
        pass
    log_console(u"{0} {1} | Revit {2} | IronPython {3} | {4}".format(
        TOOL_NAME, TOOL_VERSION, ENV.revit_version, ENV.ipy_version, ENV.runtime))
    try:
        WF.Application.EnableVisualStyles()
    except Exception:
        pass
    MainWindow(doc, ENV.uidoc).show()
    return True


if not globals().get("_AVA_NO_AUTORUN"):
    _clean = False
    try:
        main()
        _clean = True
    except System.Exception as _net_ex:
        log_console(u"[.NET ERROR] {0}".format(safe_error_msg(_net_ex)))
        message(None, TOOL_NAME, u"Unexpected error:\n\n" + safe_error_msg(_net_ex),
                u"error")
    except Exception as _py_ex:
        import traceback
        log_console(u"[ERROR] {0}".format(safe_error_msg(_py_ex)))
        traceback.print_exc()
        message(None, TOOL_NAME, u"Unexpected error:\n\n" + safe_error_msg(_py_ex),
                u"error")
    finally:
        if _clean:
            close_rps_window()
