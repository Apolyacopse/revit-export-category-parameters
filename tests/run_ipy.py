# -*- coding: utf-8 -*-
"""
IronPython driver (2.7 and 3.4 on Mono): runs the REAL script against
fake_revit.

    mono ipy.exe run_ipy.py export <out_dir>     headless exports (scenarios)
    mono ipy.exe run_ipy.py ui <out_dir>         window, dialogs, export via UI
    mono ipy.exe run_ipy.py gaps <out_dir>       completeness fixtures (1.5.0)
    mono ipy.exe run_ipy.py perf <out_dir>       timing and API calls

AVA_SCRIPT runs another version of the script (to show what it missed).

AVA_REVIT selects the emulated Revit version (2022 / 2025 / 2026).
"""
from __future__ import print_function
import sys
import os
import io
import json
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
SCRIPT = os.environ.get("AVA_SCRIPT") or os.path.join(
    os.path.dirname(HERE), "AVA_CategoryParameterExport.py")

import fake_revit  # noqa: E402

phase = sys.argv[1]
out_dir = sys.argv[2]
version = int(os.environ.get("AVA_REVIT", "2025"))
_builder = None
if phase == "gaps":
    import gap_model
    _builder = gap_model.build
elif phase == "demo":
    import demo_model
    _builder = demo_model.build
doc, revit = fake_revit.install(version, os.path.join(out_dir, "model.json"),
                                _builder)
G = {"__name__": "ava_test", "__revit__": revit, "_AVA_NO_AUTORUN": True,
     "__file__": SCRIPT}
src = io.open(SCRIPT, encoding="utf-8").read()
t0 = time.time()
exec(compile(src, SCRIPT, "exec"), G)
print("LOADED OK  python", sys.version.split()[0], "in %.2fs" % (time.time() - t0))


def jdump(name, obj):
    txt = json.dumps(obj, indent=1, sort_keys=True, ensure_ascii=False)
    if not isinstance(txt, type(u"")):
        txt = txt.decode("utf-8")
    f = io.open(os.path.join(out_dir, name), "w", encoding="utf-8")
    f.write(txt)
    f.close()


def key_of(name, origin=None):
    for k, c in G["CATALOGUE"].items():
        if c.name == name and (origin is None or c.origin == origin):
            return k
    raise KeyError(name)


sources = G["list_sources"](doc)
sel_ids = list(revit.ActiveUIDocument.Selection.GetElementIds())


def make_job(path, layout, mode, srcs=(0,), scope="model", cats=None,
             opts=None, units=(0, 0, 0, u"metric", 2), shared=None, custom=None,
             filters=None):
    coll = G["collect"](sources, list(srcs), scope, sel_ids)
    if filters:
        G["ensure_facets"](coll)
    job = G["ExportJob"]()
    job.sources = sources
    job.src_indices = list(srcs)
    job.collection = coll
    job.categories = cats if cats is not None else coll.names()
    job.layout = layout
    job.param_mode = mode
    for n in job.categories:
        ci = coll.cats.get(n)
        if ci is not None and ci.params is None:
            ci.params = G["discover_category"](ci, sources)
    job.shared_keys = shared() if callable(shared) else list(shared or [])
    job.custom = custom() if callable(custom) else dict(custom or {})
    job.filters = filters or [None, None, None]
    o = G["ExportOptions"]()
    for k, v in (opts or {}).items():
        setattr(o, k, v)
    job.options = o
    job.units = G["UnitPolicy"](doc, units[0], units[1], units[2], units[3],
                                units[4] if len(units) > 4 else 2)
    job.out_path = path
    job.scope = scope
    job.scope_label = scope
    job.filter_label = u"test"
    job.model_title = doc.Title
    return job


RES = {"python": sys.version.split()[0], "revit": version, "scenarios": {}}


def run(name, job, cancel_after=None):
    calls = {"n": 0}

    def cancelled():
        calls["n"] += 1
        return cancel_after is not None and calls["n"] > cancel_after
    t = time.time()
    results = G["run_export"](job, progress=None, cancelled=cancelled)
    RES["scenarios"][name] = {
        "seconds": round(time.time() - t, 2),
        "results": [dict((k, (v if not isinstance(v, float) else round(v, 3)))
                         for k, v in r.items()) for r in results],
        "layout": job.layout, "mode": job.param_mode, "scope": job.scope,
        "sources": [sources[i].label for i in job.src_indices],
        "categories": list(job.categories),
        "options": job.options.to_dict(),
        "units": [job.units.length[1], job.units.area[1], job.units.volume[1],
                  job.units.other_mode, job.units.decimals],
        "filters": [sorted(f) if f is not None else None for f in job.filters],
        "shared": [G["CATALOGUE"][k].name for k in job.shared_keys],
        "custom": dict((c, [G["CATALOGUE"][k].name for k in v])
                       for c, v in job.custom.items()),
        "per_link": job.options.per_link,
    }
    for r in results:
        print(name, "->", r.get("path"), "ok" if r.get("ok") else
              ("cancelled" if r.get("cancelled") else "FAILED " + r.get("error", "")),
              r.get("overall"))


P = lambda n: os.path.join(out_dir, n)      # noqa: E731

if phase == "perf":
    t = time.time()
    job = make_job(P("PERF.xlsx"), "per_category", "all", cats=[u"Ducts"],
                   opts={"boq": True, "index": True})
    t_prep = time.time() - t
    ci = job.collection.cats[u"Ducts"]
    rd = G["RowReader"](sources, job.units, G["ExportLog"](), G["UnitCheck"](),
                        False, True)
    t = time.time()
    fake_revit.API_CALLS.clear()
    n_read = sum(1 for _ in rd.rows(
        ci, ci.items, G["ColumnGrid"]() if "ColumnGrid" in G else
        G["columns_for"](job, ci)))
    print("PERF reading only: %d rows in %.1fs" % (n_read, time.time() - t))
    print("PERF API calls while reading:", sorted(fake_revit.API_CALLS.items()))
    t = time.time()
    res = G["run_export"](job)
    t_exp = time.time() - t
    n = res[0]["elements"]
    print("PERF elements=%d collect+discover=%.1fs export=%.1fs (%.0f elements/s) "
          "size=%d bytes ok=%s checks=%s" % (n, t_prep, t_exp, n / max(t_exp, 1e-6),
                                             os.path.getsize(P("PERF.xlsx")),
                                             res[0]["ok"], res[0]["overall"]))

if phase == "gaps":
    on = {"boq": True, "index": True, "value_counts": True, "ifc": True,
          "materials": True}
    run("GAPS", make_job(P("GAPS.xlsx"), "per_category", "all", opts=on))
    run("GAPS_ONE", make_job(P("GAPS_ONE.xlsx"), "one_sheet", "all", opts=on))
    run("GAPS_SL", make_job(P("GAPS_SL.xlsx"), "sheet_link", "all", opts=on))
    RES["slow_calls"] = fake_revit.SlowParameter.CALLS[0]
    jdump("gaps.json", RES)
    print("GAPS PHASE DONE")

if phase == "demo":
    # pictures of the window and a workbook of the invented project
    import clr
    clr.AddReference("System.Windows.Forms")
    clr.AddReference("System.Drawing")
    import System
    import System.Windows.Forms as WF
    os.environ["AVA_TEST_NO_MODAL"] = "1"
    os.environ["APPDATA"] = out_dir

    def snap(form, name):
        for _ in range(25):
            WF.Application.DoEvents()
            time.sleep(0.02)
        System.Diagnostics.Process.Start(
            "import", "-window root -crop {0}x{1}+{2}+{3} +repage {4}".format(
                form.Width, form.Height, form.Left, form.Top,
                P(name + ".png"))).WaitForExit()
    # the stub draws boxes; the demo has a drawing per type instead (made for
    # it, demo_pictures) - in Revit the pictures come from the model
    SD = System.Drawing

    def demo_png(path, width, view):
        ids = [k[2:] for k in fake_revit._visible(view) if k[:2] == "H:"]
        e = doc.GetElement(fake_revit.ElementId(int(ids[0])))
        name = doc.GetElement(e.GetTypeId())._name
        name = name.replace(u" / ", u" - ").replace(u"Galvanised ", u"Tray ")
        name = name.replace(u" mm", u"") if name[:4] == u"Tray" else name
        bmp = SD.Bitmap(int(width), int(width * 0.75))
        g = SD.Graphics.FromImage(bmp)
        g.Clear(SD.Color.White)
        img = SD.Image.FromFile(os.path.join(HERE, "demo_pictures",
                                             name + ".png"))
        g.DrawImage(img, SD.Rectangle(0, 0, bmp.Width, bmp.Height))
        g.Dispose()
        bmp.Save(path, SD.Imaging.ImageFormat.Png)
    fake_revit._write_png = demo_png
    win = G["MainWindow"](doc, revit.ActiveUIDocument)
    f = win.form
    f.StartPosition = WF.FormStartPosition.Manual
    f.Location = System.Drawing.Point(0, 0)
    f.Show()
    win.tb_path.Text = u"C:\\Projects\\Demo Office Building.xlsx"
    snap(f, "w1_open")
    win._tick_shown(True)
    snap(f, "w2_ticked")
    for tg in (win.tg_boq, win.tg_index, win.tg_counts, win.tg_mat,
               win.tg_pics):
        tg.cb.Checked = True
    win.tg_mat.cb.Parent.Parent.ScrollControlIntoView(win.tg_open.cb if hasattr(
        win, "tg_open") else win.tg_mat.cb)
    snap(f, "w3_options")
    win._discover(win._chosen())
    pk = G["PickerDialog"]([win.coll.cats[c] for c in win._chosen()], [], {},
                           win._units())
    pk.form.StartPosition = WF.FormStartPosition.Manual
    pk.form.Location = System.Drawing.Point(0, 0)
    pk.form.Show()
    pk.form.BringToFront()
    pk._tick_shown(True)
    snap(pk.form, "w4_picker")
    pk.form.Close()
    f.Close()
    on = {"boq": True, "index": True, "value_counts": True, "ifc": True,
          "materials": True, "pictures": True}
    run("DEMO", make_job(P("Demo Office Building.xlsx"), "per_category", "all",
                         cats=[c for c in G["collect"](
                             sources, [0], "model", []).names()
                             if c != u"Levels"], opts=on))
    print("DEMO PHASE DONE")

if phase == "export":
    RES["sources"] = [(s.label, s.loaded, s.instances) for s in sources]
    all_on = {"boq": True, "index": True, "value_counts": True, "ifc": True}
    run("A_per_category_all", make_job(P("A.xlsx"), "per_category", "all",
                                       srcs=(0, 1), opts=all_on))
    run("B_sheet_link_picked", make_job(
        P("B.xlsx"), "sheet_link", "picked", srcs=(0,), units=(1, 1, 1, u"metric", 2),
        opts={"boq": True, "index": True, "value_counts": False, "ifc": False},
        shared=lambda: [key_of(u"Mark"), key_of(u"Comments"),
                        key_of(u"Length", u"Built-in"), key_of(u"Flow"),
                        key_of(u"Insulated"), key_of(u"Width", u"Built-in")],
        custom=lambda: {u"Lighting Fixtures": [key_of(u"Wattage"),
                                               key_of(u"Circuit Number"),
                                               key_of(u"Design Temp"),
                                               key_of(u"Family", u"Built-in"),
                                               key_of(u"Type", u"Built-in")]}))
    run("C_one_sheet_project_units", make_job(
        P("C.xlsx"), "one_sheet", "all", srcs=(0, 1),
        units=(0, 0, 0, u"project", 2), opts=all_on))
    run("D_per_link", make_job(P("D.xlsx"), "per_category", "all", srcs=(0, 1),
                               opts={"per_link": True}))
    run("E_view_phase_filter", make_job(
        P("E.xlsx"), "per_category", "all", srcs=(0,), scope="view",
        filters=[set([u"New Construction"]), None, None]))
    run("K_view_with_link", make_job(P("K.xlsx"), "per_category", "all",
                                     srcs=(0, 1), scope="view"))
    run("L_all_decimals_keep_empty", make_job(
        P("L.xlsx"), "per_category", "all", srcs=(0,),
        units=(0, 0, 0, u"metric", 5), opts={"drop_empty": False}))
    run("F_selection", make_job(P("F.xlsx"), "per_category", "all", srcs=(0,),
                                scope="selection"))
    run("G_cancel", make_job(P("G.xlsx"), "per_category", "all", srcs=(0, 1)),
        cancel_after=3)
    run("H_identity_center_lines", make_job(
        P("H.xlsx"), "per_category", "identity", srcs=(0,),
        opts={"skip_center_lines": False, "boq": False, "index": False}))
    run("I_option_filter_workset", make_job(
        P("I.xlsx"), "sheet_link", "all", srcs=(0,),
        filters=[None, set([u"Architecture"]), set([u"Main Model"])]))
    run("M_one_sheet_no_boq", make_job(
        P("M.xlsx"), "one_sheet", "identity", srcs=(0,),
        opts={"boq": False, "index": True}))
    # 1.4.0 Type Catalogue pictures (temporary view, rolled back)
    run("N_pictures_per_category", make_job(
        P("N.xlsx"), "per_category", "all", srcs=(0, 1),
        opts={"pictures": True, "boq": True, "index": True}))
    run("O_pictures_one_sheet", make_job(
        P("O.xlsx"), "one_sheet", "identity", srcs=(0, 1),
        opts={"pictures": True, "boq": True, "index": False}))
    # a Revit that refuses the view background (dark canvas theme stays):
    # the picture's background is made white when it is converted
    _set_bg = fake_revit.View3D.SetBackground
    del fake_revit.View3D.SetBackground
    run("Q_pictures_dark_canvas", make_job(
        P("Q.xlsx"), "per_category", "identity", srcs=(0,),
        cats=[u"Walls", u"Ducts", u"Lighting Fixtures"],
        opts={"pictures": True, "boq": False, "index": False}))
    fake_revit.View3D.SetBackground = _set_bg
    # per link, cancelled after the first workbook: the first one is listed
    # as written, the second as cancelled
    prog = {"n": 0}
    jl = make_job(P("DC.xlsx"), "per_category", "all", srcs=(0, 1),
                  opts={"per_link": True})
    first = G["plan_outputs"](jl)[0][0]
    rl = G["run_export"](jl, progress=None,
                         cancelled=lambda: os.path.exists(first))
    RES["link_cancel"] = [[bool(r["ok"]), bool(r.get("cancelled"))]
                          for r in rl]
    # cancel in the middle of the pictures: no file, model restored
    n0 = len(fake_revit.EXPORTS)
    jc = make_job(P("PC.xlsx"), "per_category", "identity", srcs=(0,),
                  opts={"pictures": True})
    rc = G["run_export"](jc, progress=None,
                         cancelled=lambda: len(fake_revit.EXPORTS) >= n0 + 2)
    RES["pic_cancel"] = {"cancelled": bool(rc and rc[0]["cancelled"]),
                         "file": os.path.exists(P("PC.xlsx")),
                         "part": os.path.exists(P("PC.xlsx.part")),
                         "exports": len(fake_revit.EXPORTS) - n0}
    # a read-only model: no pictures, export still written, nothing started
    g0 = len([x for x in fake_revit.TX_LOG if x[0] == "group-start"])
    doc.IsReadOnly = True
    rr = G["run_export"](make_job(P("RO.xlsx"), "per_category", "identity",
                                  srcs=(0,), cats=[u"Walls"],
                                  opts={"pictures": True}))
    doc.IsReadOnly = False
    RES["pic_readonly"] = {"ok": rr[0]["ok"], "overall": rr[0]["overall"],
                           "groups": len([x for x in fake_revit.TX_LOG
                                          if x[0] == "group-start"]) - g0}
    RES["slow_calls"] = fake_revit.SlowParameter.CALLS[0]
    RES["exports"] = list(fake_revit.EXPORTS)
    RES["dep_pair"] = ["H:%d" % v for v in fake_revit.DEP_PAIR]
    RES["thin_after"] = fake_revit.ThinLinesOptions.AreThinLinesEnabled
    RES["mesh_copies"] = len([d for d in fake_revit.SHAPES_MADE
                              if any(isinstance(g, fake_revit.Mesh)
                                     for g in d.shapes)])
    RES["tray_ids"] = [str(v) for v in fake_revit.TRAY_IDS]
    RES["pic_state"] = {
        "views_left": len([e for e in doc._extra
                           if isinstance(e, fake_revit.View3D)]),
        "shapes_left": len(doc._shapes),
        "committed_outside_group": doc.committed_outside_group,
        "modified": doc.IsModified, "tx_open": doc._tx is not None,
        "group_open": doc._group is not None,
        "group_starts": len([x for x in fake_revit.TX_LOG
                             if x[0] == "group-start"]),
        "group_rollbacks": len([x for x in fake_revit.TX_LOG
                                if x[0] == "group-rollback"]),
        "exports": len(fake_revit.EXPORTS)}
    # 1.3.1 regressions: helpers checked directly
    class _Src(object):
        def __init__(self, label):
            self.label, self.loaded, self.doc = label, True, doc
    pj = G["ExportJob"]()
    pj.sources = [_Src(u"Host model"), _Src(u"MEP"), _Src(u"MEP")]
    pj.src_indices = [0, 1, 2]
    pj.options.per_link = True
    pj.out_path = os.path.join(out_dir, u"X.xlsx")
    fc = G["collect"](sources, [0], "model", sel_ids)
    G["ensure_facets"](fc)
    flt = [set([u"New Construction"]), None, set([u"Main Model"])]
    RES["selfcheck"] = {
        "round": [G["round_half_up"](v, 2) for v in
                  (2.675, 1.005, -2.675, 0.125, 0.004, -0.004, 8.52884908)],
        "round0": [G["round_half_up"](v, 0) for v in (0.5, 1.5, 2.5, -0.5)],
        "number_text": G["number_text"](123456789.46),
        "plan_outputs": [os.path.basename(p_) for p_, _s in
                         G["plan_outputs"](pj)],
        "history": G["sanitize_sheet_name"](u"History", []),
        "count_ok": all(G["filtered_count"](ci, f) ==
                        len(G["filtered_items"](ci, f))
                        for ci in fc.cats.values()
                        for f in (flt, [None, None, None])),
    }
    RES["collector_calls"] = [list(c) for c in fake_revit.COLLECTOR_CALLS]
    RES["G_part_left"] = os.path.exists(P("G.xlsx.part"))
    RES["G_file"] = os.path.exists(P("G.xlsx"))
    # performance probe: discovery + export of the 420 ducts, all parameters
    t = time.time()
    run("J_perf_ducts", make_job(P("J.xlsx"), "per_category", "all",
                                 cats=[u"Ducts"]))
    RES["J_seconds"] = round(time.time() - t, 2)
    jdump("results.json", RES)
    print("EXPORT PHASE DONE")

elif phase == "ui":
    import clr
    clr.AddReference("System.Windows.Forms")
    clr.AddReference("System.Drawing")
    import System
    import System.Windows.Forms as WF
    os.environ["AVA_TEST_NO_MODAL"] = "1"
    os.environ["APPDATA"] = out_dir
    shots = []

    def pump(n=20):
        for _ in range(n):
            WF.Application.DoEvents()
            time.sleep(0.02)

    def shot(name):
        pump(15)
        path = os.path.join(out_dir, name + ".png")
        p = System.Diagnostics.Process.Start("import", "-window root " + path)
        p.WaitForExit()
        shots.append(name)

    win = G["MainWindow"](doc, revit.ActiveUIDocument)
    f = win.form
    f.StartPosition = WF.FormStartPosition.Manual
    f.Location = System.Drawing.Point(0, 0)
    f.Show()
    f.Activate()
    f.Refresh()
    pump(60)
    print("MAIN", f.Visible, f.Bounds, f.WindowState, f.IsHandleCreated)
    shot("ui_01_open")
    try:
        bmp = System.Drawing.Bitmap(f.Width, f.Height)
        f.DrawToBitmap(bmp, System.Drawing.Rectangle(0, 0, f.Width, f.Height))
        bmp.Save(os.path.join(out_dir, "ui_01_form.png"))
    except Exception as ex:
        print("DrawToBitmap failed", ex)
    # tick three categories through the list
    for it in win.lv.Items:
        if str(it.Tag) in (u"Walls", u"Ducts", u"Lighting Fixtures"):
            it.Checked = True
    pump()
    RES_UI = {"ticked_after_click": sorted(win.ticked),
              "categories_listed": [str(it.Tag) for it in win.lv.Items],
              "summary": win.lb_summary.Text}
    # 1.3.0 Categories list: non-physical categories off the Model tab
    ui_fail = []
    NP = set([u"<Sketch>", u"Plan_A.dwg", u"Site Survey.DXF", u"Sun Path",
              u"General arrangement import", u"Shaft Openings",
              u"Elementi di dettaglio", u"Mass", u"Piping Systems",
              u"Legend Components", u"Center line",
              u"Railing Rail Path Extension Lines", u"Areas",
              u"<Path of Travel Lines>", u"Medium Lines",
              u"Electrical Analytical Bus", u"Circuiti interni"])
    if win.seg_group.index != 1:
        ui_fail.append("default tab is not Model")
    leak = sorted(n for n in RES_UI["categories_listed"] if n in NP)
    if leak:
        ui_fail.append("non-physical on the Model tab: {0}".format(leak))
    for n in (u"Walls", u"Ducts", u"Lighting Fixtures", u"Pipe Insulations"):
        if n not in RES_UI["categories_listed"]:
            ui_fail.append("physical category missing on Model tab: " + n)
    win.seg_group.buttons[0].Checked = True          # All
    pump()
    all_listed = [str(it.Tag) for it in win.lv.Items]
    win._tick_shown(True)
    pump()
    np_ticked = sorted(n for n in win.ticked if win.coll.cats[n].np_reason)
    if np_ticked:
        ui_fail.append("Tick shown on All ticked: {0}".format(np_ticked))
    win.seg_group.buttons[4].Checked = True          # Non-physical
    pump()
    np_listed = [str(it.Tag) for it in win.lv.Items]
    miss = sorted(n for n in NP if n in all_listed and n not in np_listed)
    if miss:
        ui_fail.append("missing on the Non-physical tab: {0}".format(miss))
    if u"ticked on other tabs" not in win.lb_summary.Text:
        ui_fail.append("summary does not say ticks are on other tabs: "
                       + win.lb_summary.Text)
    RES_UI["np_listed"] = np_listed
    RES_UI["np_summary"] = win.lb_summary.Text
    win.seg_group.buttons[0].Checked = True
    pump()
    win._tick_shown(False)
    for it in win.lv.Items:
        if str(it.Tag) in (u"Walls", u"Ducts", u"Lighting Fixtures"):
            it.Checked = True
    win.seg_group.buttons[1].Checked = True          # back to Model
    pump()
    if sorted(win.ticked) != RES_UI["ticked_after_click"]:
        ui_fail.append("ticks not restored: {0}".format(sorted(win.ticked)))
    RES_UI["ui_checks"] = ui_fail
    # link source on
    win.clb_src.SetItemChecked(1, True)
    pump(30)
    RES_UI["listed_with_link"] = [str(it.Tag) for it in win.lv.Items]
    # try to tick the unloaded link: must stay unticked
    win.clb_src.SetItemChecked(2, True)
    pump()
    RES_UI["unloaded_link_checked"] = bool(win.clb_src.GetItemChecked(2))
    # layout card, toggles, search
    win.card_link.rb.Checked = True
    win.tb_search.Text = u"duc"
    pump()
    RES_UI["search_rows"] = [str(it.Tag) for it in win.lv.Items]
    win.tb_search.Text = u""
    win.card_per.rb.Checked = True
    pump()
    shot("ui_02_ticked")
    # filters dialog (shown modeless for the screenshot)
    win._set_enabled(False)
    G["ensure_facets"](win.coll)
    win._set_enabled(True)
    fd = G["FiltersDialog"](G["facet_values"](win.coll), win.filters)
    fd.form.Show()
    shot("ui_03_filters")
    fd.form.Close()
    # picker
    win._discover(win._chosen())
    cats = [win.coll.cats[n] for n in win._chosen()]
    pk = G["PickerDialog"](cats, [], {}, win._units())
    pk.form.Show()
    pump()
    pk._tick_shown(True)
    pump()
    n_shared = len(pk.shared)
    pk.lv_cat.Items[2].Selected = True       # second ticked category
    pump()
    view2 = pk.view
    pk.search.Text = u"Mark"
    pump()
    pk._tick_shown(False)                    # makes an own list without Mark
    pk.search.Text = u""
    pump()
    shot("ui_04_picker")
    RES_UI["picker"] = {"shared_n": n_shared, "custom": dict(
        (k, len(v)) for k, v in pk.custom.items()), "view2": view2}
    pk._reset()
    RES_UI["picker_after_reset"] = sorted(pk.custom.keys())
    pk.form.Close()
    # presets save / load round trip
    win.presets = {}
    st = win._state()
    win.presets[u"Test preset"] = st
    G["save_presets"](win.presets)
    win.ticked = set()
    win._apply_state(G["load_presets"]()[u"Test preset"])
    pump()
    RES_UI["preset_restored"] = sorted(win.ticked)
    # export through the window
    win.tb_path.Text = os.path.join(out_dir, "UI.xlsx")
    win._on_export()
    pump()
    RES_UI["ui_export"] = [dict((k, (v if not isinstance(v, float) else round(v, 2)))
                                for k, v in r.items())
                           for r in (win.last_results or [])]
    rd = G["ResultDialog"](win.last_results or [])
    rd.form.Show()
    shot("ui_05_result")
    rd.form.Close()
    # 1.4.0 Type Catalogue option: off by default, on -> export with pictures
    chk = RES_UI["ui_checks"]
    # 1.4.3: a tick the list does not show (Piping Systems is Non-physical,
    # not on the Model tab) is named before the export; No = untick it
    win.seg_group.buttons[1].Checked = True          # Model tab
    pump()
    win.ticked.add(u"Piping Systems")
    asked = []
    _confirm = G["confirm"]
    G["confirm"] = lambda o, t, x: (asked.append(x), False)[1]
    win.tb_path.Text = os.path.join(out_dir, "UI_offtab.xlsx")
    win._on_export()
    pump()
    G["confirm"] = _confirm
    ro = (win.last_results or [{}])[0]
    if not asked or u"Piping Systems" not in asked[0]:
        chk.append("off-tab tick not named before the export: " + repr(asked))
    if u"Piping Systems" in win.ticked:
        chk.append("off-tab tick kept after No")
    if ro.get("ok"):
        import zipfile as _zf
        wbx = _zf.ZipFile(ro["path"]).read("xl/workbook.xml").decode("utf-8")
        if u'name="Piping Systems"' in wbx:
            chk.append("Piping Systems exported after No")
    else:
        chk.append("export after No failed: " + repr(ro))
    if win.tg_pics.checked:
        chk.append("pictures option is on by default")
    win.tg_pics.cb.Checked = True
    pump()
    if u"pictures of every type" not in win.lb_summary.Text:
        chk.append("summary does not mention pictures: " + win.lb_summary.Text)
    win.tg_pics.cb.Parent.Parent.ScrollControlIntoView(win.tg_pics.cb)
    shot("ui_06_pictures_option")
    win.tb_path.Text = os.path.join(out_dir, "UI_pictures.xlsx")
    win._on_export()
    pump()
    rp = (win.last_results or [{}])[0]
    import zipfile
    has_pics = False
    if rp.get("ok"):
        zn = zipfile.ZipFile(rp["path"]).namelist()
        has_pics = any(n.startswith("xl/media/") for n in zn)
    if not (rp.get("ok") and has_pics):
        chk.append("export with pictures from the window: " + repr(rp))
    if win._state()["options"].get("pictures") is not True:
        chk.append("pictures option not in the saved state")
    win.tg_pics.cb.Checked = False
    pump()
    # 1.5.0: the three new options, saved and restored
    if not (win.tg_data.checked and win.tg_quality.checked) or \
            win.tg_mat.checked:
        chk.append("defaults of the 1.5.0 options")
    win.tg_data.cb.Checked = False
    win.tg_mat.cb.Checked = True
    pump()
    st = win._state()
    win.tg_data.cb.Checked = True
    win.tg_mat.cb.Checked = False
    win._apply_state(st)
    pump()
    if win.tg_data.checked or not win.tg_mat.checked:
        chk.append("1.5.0 options not restored from a preset")
    win.tg_mat.cb.Parent.Parent.ScrollControlIntoView(win.tg_mat.cb)
    shot("ui_07_analysis_options")
    # keys saved by 1.4.4 ('N:<name>') still find their parameters
    lk = G["resolve_keys"]([u"N:Circuit Number", u"N:Nothing"],
                           win.coll.cats[u"Lighting Fixtures"].params.kinds)
    if [G["CATALOGUE"][k].name for k in lk] != [u"Circuit Number"]:
        chk.append("key of 1.4.4 not found: " + repr(lk))
    p2 = G["PickerDialog"](cats, [u"N:Circuit Number"],
                           {u"Lighting Fixtures": [u"N:Lamp"]}, win._units())
    if [G["CATALOGUE"][k].name for k in p2.shared] != [u"Circuit Number"] or \
            [G["CATALOGUE"][k].name for k in
             p2.custom[u"Lighting Fixtures"]] != [u"Lamp"]:
        chk.append("picker lost the keys of 1.4.4")
    RES_UI["offscreen"] = []
    wa = WF.Screen.PrimaryScreen.WorkingArea
    if not wa.Contains(f.Bounds):
        RES_UI["offscreen"].append(str(f.Bounds))
    RES_UI["messages"] = [list(m) for m in G["_UI"].get("messages", [])]
    RES_UI["shots"] = shots
    f.Close()
    pump()
    jdump("ui.json", RES_UI)
    if RES_UI["ui_checks"]:
        for m in RES_UI["ui_checks"]:
            print("UI CHECK FAIL", m)
        sys.exit(1)
    print("UI PHASE DONE")
