"""AutoCAD MCP server: lets Claude draw in a running AutoCAD (Windows, full AutoCAD, COM API).

Run:  uv run server.py   (Claude Desktop starts it for you once it's in claude_desktop_config.json)
Units: drawing units are INCHES; dimensions display in feet-inches (architectural).
"""
import math
import os
import time

import pythoncom
import win32com.client
from shapely.geometry import LineString, Polygon
from shapely.ops import polygonize, unary_union
try:  # MCP Python SDK 2.x name
    from mcp.server import MCPServer
except ImportError:  # SDK 1.x name
    from mcp.server.fastmcp import FastMCP as MCPServer

mcp = MCPServer("autocad", instructions=(
    "Workflow for a plan: setup_drawing -> draw_wall (all walls) -> merge_walls -> place_door / place_window -> "
    "draw_outline -> add_dimension_chain -> add_room_tag -> audit_drawing (fix and re-run until clean) -> "
    "add_title_block (makes sheet A-101) -> check_drawing (compare every dimension with the sketch) -> save_drawing."))

LAYERS = {  # AIA / US National CAD Standard layer names: (colour, lineweight in 1/100 mm, plots?)
    # Black-and-white construction-drawing look: everything colour 7, only the wall poche is light grey.
    "A-WALL": (7, 50, True), "A-WALL-PATT": (253, 0, True), "A-DOOR": (7, 25, True), "A-DOOR-SWNG": (7, 13, True),
    "A-GLAZ": (7, 25, True), "A-GLAZ-GLAS": (7, 13, True), "A-FLOR-OTLN": (7, 25, True),
    "A-ANNO-DIMS": (7, 18, True), "A-ANNO-TEXT": (7, 25, True), "A-ANNO-TTLB": (7, 35, True),
    "A-ANNO-TTLB-BRDR": (7, 70, True), "A-ANNO-NPLT": (7, 13, False),
}
SCALE = 48  # 1/4" = 1'-0": 1 paper inch = 48 model inches
TEXT_H = 0.09375 * SCALE  # 3/32" on paper


# ---------- helpers: talking to AutoCAD through COM ----------
# Which AutoCAD to talk to. "AutoCAD.Application" is whichever full AutoCAD is registered on this PC.
# To pin a release, set the AUTOCAD_PROGID environment variable, e.g. "AutoCAD.Application.25" for AutoCAD 2025.
PROGID = os.environ.get("AUTOCAD_PROGID", "AutoCAD.Application")


def acad():
    """Attach to the running AutoCAD (or start it)."""
    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject(PROGID)
    except Exception:
        app = win32com.client.Dispatch(PROGID)
        app.Visible = True
        return app


_DRAWING = {"name": None}  # the drawing this server created; it never draws into anyone else's


def doc():
    app = acad()
    if _DRAWING["name"]:
        for d in app.Documents:
            if d.Name == _DRAWING["name"]:
                return d
        raise RuntimeError(f"Drawing {_DRAWING['name']} was closed. Call setup_drawing to start a new one.")
    return app.ActiveDocument


def ms():
    return doc().ModelSpace


def pt(x, y):
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x), float(y), 0.0])


def pts2d(coords):
    flat = [float(v) for xy in coords for v in xy]
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat)


def _follow():
    """After each step, zoom the model view to the whole drawing so a viewer sees every change as it happens."""
    try:
        app = acad()
        d = app.ActiveDocument
        if d.ActiveSpace == 1 and d.GetVariable("TILEMODE") == 1 and (_DRAWING["name"] in (None, d.Name)):
            app.ZoomExtents()
            app.ZoomScaled(0.85, 1)  # about 15% margin around the plan
    except (pythoncom.com_error, AttributeError):
        pass
    _wait_idle()


def _wait_idle(timeout=20):
    """Wait until AutoCAD has finished redrawing / switching. While it is busy, win32com fails even to look up
    names and raises AttributeError ("Property 'X.CustomScale' can not be set", "AutoCAD.Application.25.Documents")
    instead of a 'busy' COM error, so the busy check must happen before each step, not after a failure."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            if acad().GetAcadState().IsQuiescent:
                return True
        except (pythoncom.com_error, AttributeError):
            pass
        time.sleep(0.25)
    return False


def retry(fn, tries=20, safe_to_repeat=False):
    """AutoCAD rejects COM calls while it's busy; wait for idle first, and on a 'busy' answer try again.
    Steps that can safely run again from the start (read-only checks, the rebuild-from-scratch sheet) pass
    safe_to_repeat=True: then any COM or lookup error waits for AutoCAD to go idle and runs the whole step again."""
    _wait_idle()
    for i in range(tries):
        try:
            result = fn()
            _follow()
            return result
        except (pythoncom.com_error, AttributeError) as e:
            busy = getattr(e, "hresult", None) in (-2147418111, -2147417846)
            if i == tries - 1 or not (busy or (safe_to_repeat and i < 4)):
                raise
            if not busy:
                try:
                    _idle(acad().ActiveDocument, 20)
                except (pythoncom.com_error, AttributeError):
                    time.sleep(2)
            time.sleep(0.25 if busy else 1.0)


def on(obj, layer):
    obj.Layer = layer
    return obj


def rect(x1, y1, x2, y2, a, t, layer):
    """Closed polyline for a wall piece running from (x1,y1) to (x2,y2), thickness t, centred."""
    nx, ny = -math.sin(a) * t / 2, math.cos(a) * t / 2
    p = ms().AddLightWeightPolyline(pts2d([(x1 + nx, y1 + ny), (x2 + nx, y2 + ny), (x2 - nx, y2 - ny), (x1 - nx, y1 - ny)]))
    p.Closed = True
    return on(p, layer)


def objs(items):
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, list(items))


def to_back(items):
    """Draw order: send objects behind everything else (so the grey poche never covers lines)."""
    ext = ms().GetExtensionDictionary()
    try:
        table = ext.GetObject("ACAD_SORTENTS")
    except (pythoncom.com_error, AttributeError):
        table = ext.AddObject("ACAD_SORTENTS", "AcDbSortentsTable")
    table.MoveToBottom(objs(items))


def poche(boundary):
    """Solid light-grey wall fill inside a wall outline, sent to the back."""
    h = ms().AddHatch(0, "SOLID", True)
    h.Layer = "A-WALL-PATT"
    h.AppendOuterLoop(objs([boundary]))
    h.Evaluate()
    to_back([h])
    return h


# ---------- tools Claude can call ----------
@mcp.tool()
def setup_drawing(title: str) -> str:
    """Start a new architectural drawing: inches, feet-inch units, standard black-and-white layers (A-WALL,
    A-DOOR, A-GLAZ, A-FLOR-OTLN, A-ANNO-DIMS, A-ANNO-TEXT, A-ANNO-TTLB) with a lineweight hierarchy,
    text style ARCH (Arial) and dimension style ARCH-48 (architectural ticks, 3/32" text at 1/4" = 1'-0").
    Call this first."""
    def go():
        d = acad().Documents.Add()
        _DRAWING["name"] = d.Name
        for name, (colour, lw, plots) in LAYERS.items():
            lay = d.Layers.Add(name)
            lay.Color, lay.Lineweight, lay.Plottable = colour, lw, plots
        st = d.TextStyles.Add("ARCH")
        st.SetFont("Arial", False, False, 0, 34)
        d.ActiveTextStyle = st
        for var, val in [("INSUNITS", 1), ("LUNITS", 4), ("LUPREC", 4), ("LWDISPLAY", 1),
                         ("DIMSCALE", float(SCALE)), ("DIMTXSTY", "ARCH"), ("DIMTXT", 0.09375),
                         ("DIMBLK", "_ARCHTICK"), ("DIMASZ", 0.0625), ("DIMTSZ", 0.0), ("DIMDLE", 0.0),
                         ("DIMEXO", 0.0625), ("DIMEXE", 0.0625), ("DIMGAP", 0.03125), ("DIMTAD", 1),
                         ("DIMTIH", 0), ("DIMTOH", 0), ("DIMTIX", 0), ("DIMATFIT", 3), ("DIMTMOVE", 2),
                         ("DIMLUNIT", 4), ("DIMRND", 0.0), ("DIMZIN", 3), ("DIMCLRD", 0), ("DIMCLRE", 0),
                         ("DIMCLRT", 0), ("DIMLWD", -2), ("DIMLWE", -2)]:
            d.SetVariable(var, val)
        ds = d.DimStyles.Add("ARCH-48")
        ds.CopyFrom(d)  # store those settings in the style itself (not as overrides)
        d.ActiveDimStyle = ds
        return f"New drawing ready for '{title}'. Units: inches, architectural. Text style ARCH, dim style ARCH-48."
    return retry(go)


@mcp.tool()
def draw_wall(x1: float, y1: float, x2: float, y2: float, thickness: float = 6.0,
              openings: list[list[float]] | None = None) -> str:
    """Draw a straight wall on its centreline from (x1,y1) to (x2,y2), all in inches, with grey poche.
    openings: optional [[distance_from_start, width], ...] for door/window gaps, measured along the wall.
    After ALL walls are drawn, run merge_walls so corners and T-junctions have no lines across them."""
    def go():
        a = math.atan2(y2 - y1, x2 - x1)
        length = math.hypot(x2 - x1, y2 - y1)
        cuts, start, pieces = sorted(openings or []), 0.0, 0
        for s, w in cuts + [[length, 0]]:
            if s - start > 0.01:
                p = rect(x1 + math.cos(a) * start, y1 + math.sin(a) * start,
                         x1 + math.cos(a) * s, y1 + math.sin(a) * s, a, thickness, "A-WALL")
                poche(p)
                pieces += 1
            start = s + w
        return f"Wall drawn: {length:.1f} in long, {thickness} in thick, {len(cuts)} opening(s), {pieces} piece(s)."
    return retry(go)


@mcp.tool()
def place_door(hinge_x: float, hinge_y: float, width: float, wall_angle_deg: float,
               swing: str = "left") -> str:
    """Draw a door (leaf + 90-degree swing arc) in a wall opening. (hinge_x, hinge_y) is the hinge point on the
    wall centreline; the door opens along wall_angle_deg. swing 'left' or 'right' = which side of the wall it opens to."""
    def go():
        a = math.radians(wall_angle_deg)
        side = 1 if swing == "left" else -1
        leaf = a + side * math.pi / 2
        end = (hinge_x + math.cos(leaf) * width, hinge_y + math.sin(leaf) * width)
        on(ms().AddLine(pt(hinge_x, hinge_y), pt(*end)), "A-DOOR")
        s, e = (a, leaf) if side == 1 else (leaf, a)
        on(ms().AddArc(pt(hinge_x, hinge_y), width, s, e), "A-DOOR-SWNG")
        return f"Door {width} in wide placed."
    return retry(go)


@mcp.tool()
def place_window(x1: float, y1: float, x2: float, y2: float, wall_thickness: float = 6.0) -> str:
    """Draw a window symbol (frame lines + glass line) between two points on a wall centreline, inside an opening."""
    def go():
        a = math.atan2(y2 - y1, x2 - x1)
        for off, layer in ((-wall_thickness / 2, "A-GLAZ"), (-0.5, "A-GLAZ-GLAS"), (0.5, "A-GLAZ-GLAS"),
                           (wall_thickness / 2, "A-GLAZ")):  # sill lines on the wall faces, thin double glass line
            nx, ny = -math.sin(a) * off, math.cos(a) * off
            on(ms().AddLine(pt(x1 + nx, y1 + ny), pt(x2 + nx, y2 + ny)), layer)
        return f"Window {math.hypot(x2 - x1, y2 - y1):.1f} in wide placed."
    return retry(go)


@mcp.tool()
def draw_outline(points: list[list[float]], closed: bool = False) -> str:
    """Draw a thin outline (porches, steps, posts, fixtures) through [[x,y], ...] in inches on A-FLOR-OTLN."""
    def go():
        p = on(ms().AddLightWeightPolyline(pts2d(points)), "A-FLOR-OTLN")
        p.Closed = closed
        return f"Outline with {len(points)} points drawn."
    return retry(go)


@mcp.tool()
def add_dimension_chain(points: list[list[float]], offset: float, direction: str = "horizontal") -> str:
    """Add a chain of linear dimensions through [[x,y], ...] (inches). direction 'horizontal' or 'vertical'.
    offset = distance in inches from the first point to the dimension line (negative = below/left)."""
    def go():
        ang = 0.0 if direction == "horizontal" else math.pi / 2
        out = []
        for (ax, ay), (bx, by) in zip(points, points[1:]):
            loc = pt((ax + bx) / 2, ay + offset) if direction == "horizontal" else pt(ax + offset, (ay + by) / 2)
            dim = on(ms().AddDimRotated(pt(ax, ay), pt(bx, by), loc, ang), "A-ANNO-DIMS")
            # remember the measured points and dimension-line position, so audit_drawing can check the extension lines
            doc().RegisteredApplications.Add("MCPDIM")
            ly = ay + offset if direction == "horizontal" else ax + offset
            dim.SetXData(win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, [1001, 1040, 1040, 1040, 1040, 1040, 1040]),
                         win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT,
                                                 ["MCPDIM", float(ax), float(ay), float(bx), float(by), float(ly),
                                                  0.0 if direction == "horizontal" else 1.0]))
            out.append(round(dim.Measurement, 2))
        return f"{len(out)} dimension(s) added, measured (in): {out}"
    return retry(go)


@mcp.tool()
def add_room_tag(x: float, y: float, name: str, size: str = "", small: bool = False,
                 rotation_deg: float = 0.0) -> str:
    """Write a room tag centred at (x, y): name in bold caps, optional size line (e.g. 13'-6\" x 19'-0\") smaller
    and regular, text style ARCH on A-ANNO-TEXT. small=True for tight spaces (pantry, closet);
    rotation_deg=90 to run the text up a narrow space."""
    def go():
        txt = f"{{\\fArial|b1;{name.upper()}}}" + (f"\\P{{\\fArial|b0;\\H0.75x;{size}}}" if size else "")
        t = ms().AddMText(pt(x, y), 0, txt)  # width 0 = no wrapping, box hugs the text
        t.StyleName = "ARCH"
        t.Height, t.AttachmentPoint = (TEXT_H if small else 0.125 * SCALE), 5
        t.InsertionPoint = pt(x, y)
        t.Rotation = math.radians(rotation_deg)
        t.Layer = "A-ANNO-TEXT"
        return f"Room tag '{name}' placed."
    return retry(go)


def _ptext(ps, x, y, text, h, width=3.2, attach=1, layer="A-ANNO-TEXT"):
    """Paper-space text (inches on the sheet). attach 1 = top left, 5 = middle centre."""
    t = ps.AddMText(pt(x, y), width, text)
    t.StyleName, t.Height, t.AttachmentPoint = "ARCH", h, attach
    t.InsertionPoint = pt(x, y)
    t.Layer = layer
    return t


def _idle(d, timeout=15):
    """Wait until AutoCAD is idle (no command or redraw running)."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            if d.Application.GetAcadState().IsQuiescent:
                return True
        except (pythoncom.com_error, AttributeError):
            pass
        time.sleep(0.25)
    return False


def _try_vp(d, fn, tries=6):
    """Run a viewport step; on refusal wait for idle, regen all viewports and try again."""
    for _ in range(tries):
        try:
            fn()
            return True
        except (pythoncom.com_error, AttributeError):
            _idle(d)
            try:
                d.Regen(1)
            except (pythoncom.com_error, AttributeError):
                pass
            time.sleep(0.5)
    return False


def _cmd(d, text):
    """Send AutoCAD commands to this document and wait for them to finish."""
    _idle(d)
    d.SendCommand(text)
    _idle(d)


@mcp.tool()
def add_title_block(project: str, drawing_title: str, location: str = "", sheet: str = "A-101",
                    scale: str = '1/4" = 1\'-0"', date: str = "", drawn_by: str = "Claude via MCP",
                    note: str = "") -> str:
    """Make the issue sheet: a paper-space layout (ARCH B 18x12) with border, title block, one viewport at
    1/4" = 1'-0" showing the plan, and a view title. Call it after the plan is finished and audited."""
    def go():
        d = doc()
        d.Application.ActiveDocument = d  # sheet and viewport work only in the document AutoCAD has active
        _idle(d)
        # plan extents in model space
        xs, ys = [], []
        for e in _ents():
            mn, mx = e.GetBoundingBox()
            xs += [mn[0], mx[0]]
            ys += [mn[1], mx[1]]
        cx, cy = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
        pw, ph = (max(xs) - min(xs)) / SCALE, (max(ys) - min(ys)) / SCALE  # plan size on paper
        # idempotent: a sheet of the same name (e.g. from a failed earlier try) is deleted and rebuilt
        d.ActiveLayout = d.Layouts.Item("Model")
        for i in range(d.Layouts.Count - 1, -1, -1):
            if d.Layouts.Item(i).Name.upper() == sheet.upper():
                d.Layouts.Item(i).Delete()
        lay = d.Layouts.Add(sheet)
        lay.ConfigName = "DWG To PDF.pc3"
        lay.RefreshPlotDeviceInfo()
        lay.CanonicalMediaName = next(n for n in lay.GetCanonicalMediaNames() if n.startswith("ARCH_full_bleed_B"))
        lay.PaperUnits, lay.PlotRotation, lay.PlotType, lay.StandardScale = 0, 1, 5, 16  # inches, 90 deg = landscape, layout, 1:1
        lay.StyleSheet, lay.PlotWithPlotStyles, lay.PlotWithLineweights = "Grayscale.ctb", True, True
        d.ActiveLayout = lay
        _idle(d)
        ps = d.PaperSpace
        for e in [ps.Item(i) for i in range(ps.Count)]:  # remove the default viewport
            if e.ObjectName == "AcDbViewport":
                try:
                    e.Delete()
                except (pythoncom.com_error, AttributeError):
                    pass
        b = on(ps.AddLightWeightPolyline(pts2d([(0.5, 0.5), (17.5, 0.5), (17.5, 11.5), (0.5, 11.5)])), "A-ANNO-TTLB-BRDR")
        b.Closed = True
        on(ps.AddLine(pt(14.0, 0.5), pt(14.0, 11.5)), "A-ANNO-TTLB-BRDR")
        for y in (9.5, 8.3, 7.6, 6.9, 6.2, 4.0):
            on(ps.AddLine(pt(14.0, y), pt(17.5, y)), "A-ANNO-TTLB")
        L, small = 14.15, 0.07
        _ptext(ps, 15.75, 10.75, f"{{\\fArial|b1;{project.upper()}}}", 0.2, 3.2, 5)
        if location:
            _ptext(ps, 15.75, 10.0, location.upper(), 0.11, 3.2, 5)
        rows = [(9.5, "DRAWING", f"{{\\fArial|b1;{drawing_title.upper()}}}", 0.15),
                (8.3, "SCALE", scale, 0.11), (7.6, "DATE", date or time.strftime("%d %b %Y").upper(), 0.11),
                (6.9, "DRAWN", drawn_by, 0.11), (6.2, "NOTES", note, 0.09)]
        for top, label, value, h in rows:
            _ptext(ps, L, top - 0.1, label, small)
            if value:
                _ptext(ps, L, top - 0.3, value, h)
        _ptext(ps, L, 3.9, "SHEET", small)
        _ptext(ps, 15.75, 2.2, f"{{\\fArial|b1;{sheet}}}", 0.5, 3.2, 5)
        # viewport: drawing area x 0.75..13.75, y 0.75..11.25; plan pushed right, view title bottom-left
        vw, vh = 13.0, 10.5
        vp = on(ps.AddPViewport(pt(0.75 + vw / 2, 0.75 + vh / 2), vw, vh), "A-ANNO-NPLT")
        px = 13.75 - 0.4 - pw / 2  # plan centre on paper
        mcx = cx - (px - (0.75 + vw / 2)) * SCALE  # model point at the viewport centre
        # Viewport properties (ActivePViewport, CustomScale, DisplayLocked) are only accepted when this drawing
        # is AutoCAD's active document, its sheet is the current layout and AutoCAD is idle. A server started by
        # Claude Desktop calls in while AutoCAD may still be busy redrawing the new layout, so: wait for idle,
        # regen, retry; and if COM still refuses, do the same with AutoCAD's own commands.
        ok = _try_vp(d, lambda: vp.Display(True))
        if ok:
            def com_zoom():
                d.MSpace = True
                d.ActivePViewport = vp
                d.Application.ZoomCenter(pt(mcx, cy), 1.0)
                vp.CustomScale = 1.0 / SCALE
                d.MSpace = False
            ok = _try_vp(d, com_zoom)
        locked = ok and _try_vp(d, lambda: setattr(vp, "DisplayLocked", True))
        if not locked:  # command fallback: zoom to centre at 1/48 of paper space, then lock that viewport
            try:
                d.MSpace = False
            except (pythoncom.com_error, AttributeError):
                pass
            _cmd(d, f'_.MSPACE _.ZOOM _C {mcx:.4f},{cy:.4f} 1/{SCALE}xp _.PSPACE ')
            _cmd(d, f'_.MVIEW _L _ON (handent "{vp.Handle}")  ')
            locked = bool(vp.DisplayLocked)
        _ptext(ps, 1.0, 1.55, f"{{\\fArial|b1;{drawing_title.upper()}}}", 0.16, 5.0)
        on(ps.AddLine(pt(1.0, 1.25), pt(5.0, 1.25)), "A-ANNO-TTLB")
        _ptext(ps, 1.0, 1.15, f"SCALE: {scale}", 0.09, 5.0)
        d.Application.ZoomExtents()
        fits = "fits" if pw <= vw - 4.4 and ph <= vh - 0.2 else "DOES NOT FIT - use a smaller scale"
        return (f"Sheet {sheet} made (ARCH B 18x12). Plan is {pw:.2f} x {ph:.2f} in on paper: {fits}."
                + ("" if locked else " Viewport scale set but not locked."))
    return retry(go, safe_to_repeat=True)


@mcp.tool()
def check_drawing() -> str:
    """Read the drawing back: object count per layer and every dimension value, so the numbers can be checked
    against the sketch."""
    def go():
        counts, dims = {}, []
        for e in _ents():
            counts[e.Layer] = counts.get(e.Layer, 0) + 1
            if e.ObjectName.startswith("AcDb") and "Dimension" in e.ObjectName:
                m = round(e.Measurement * 16) / 16  # nearest 1/16" removes floating-point noise
                dims.append(f"{int(m // 12)}'-{m % 12:g}\"")
        return f"Objects per layer: {counts}\nDimensions: {dims}"
    return retry(go, safe_to_repeat=True)


def _ents():
    """All model space objects (index loop: iterating the COM collection directly can skip items)."""
    m = ms()
    return [m.Item(i) for i in range(m.Count)]


def _shape(e):
    """Real outline of a wall (polyline or region) as a shapely polygon."""
    if e.ObjectName == "AcDbPolyline":
        c = list(e.Coordinates)
        return Polygon(list(zip(c[0::2], c[1::2])))
    segs = []
    for part in e.Explode():  # region -> temporary lines, read them, then delete them
        segs.append(LineString([tuple(part.StartPoint[:2]), tuple(part.EndPoint[:2])]))
        part.Delete()
    return unary_union(list(polygonize(unary_union(segs))))


def _wall_groups():
    """Group A-WALL outlines that really overlap or touch (true geometry within 0.01 in, not just bounding boxes)."""
    walls = [e for e in _ents() if e.Layer == "A-WALL" and e.ObjectName in ("AcDbPolyline", "AcDbRegion")]
    shapes = [_shape(w) for w in walls]
    boxes = []
    for w in walls:
        mn, mx = w.GetBoundingBox()
        boxes.append((mn[0] - 0.01, mn[1] - 0.01, mx[0] + 0.01, mx[1] + 0.01))
    parent = list(range(len(walls)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i
    joints = 0
    for i in range(len(walls)):
        for j in range(i + 1, len(walls)):
            a, b = boxes[i], boxes[j]
            if (a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]
                    and shapes[i].distance(shapes[j]) < 0.01):
                joints += 1
                parent[find(i)] = find(j)
    groups = {}
    for i, w in enumerate(walls):
        groups.setdefault(find(i), []).append(w)
    return list(groups.values()), joints


def _segments(e):
    """Straight pieces of a line / polyline / arc (arcs sampled), as shapely LineStrings."""
    n = e.ObjectName
    if n == "AcDbLine":
        return [LineString([tuple(e.StartPoint[:2]), tuple(e.EndPoint[:2])])]
    if n == "AcDbPolyline":
        c = list(e.Coordinates)
        p = list(zip(c[0::2], c[1::2]))
        if e.Closed:
            p.append(p[0])
        return [LineString(p)] if len(p) > 1 else []
    if n == "AcDbArc":
        cx, cy = e.Center[:2]
        a0, a1 = e.StartAngle, e.EndAngle
        a1 += 2 * math.pi if a1 < a0 else 0
        return [LineString([(cx + e.Radius * math.cos(a0 + (a1 - a0) * k / 24),
                             cy + e.Radius * math.sin(a0 + (a1 - a0) * k / 24)) for k in range(25)])]
    return []


def _loose_wall_lines():
    """Single lines/arcs on A-WALL: walls are always closed polylines or regions, so these are leftovers."""
    return [e for e in _ents() if e.Layer == "A-WALL" and e.ObjectName not in ("AcDbPolyline", "AcDbRegion")]


def _corner_problems():
    """Lines that cross a wall, and dimension lines that touch or run along a wall (the '+' at corners)."""
    walls = unary_union([_shape(e) for e in _ents()
                         if e.Layer == "A-WALL" and e.ObjectName in ("AcDbPolyline", "AcDbRegion")])
    if walls.is_empty:
        return []
    inner = walls.buffer(-0.25)
    found = []
    for e in _ents():
        if e.Layer in ("A-WALL", "A-WALL-PATT", "A-ANNO-TEXT"):
            continue
        if "Dimension" in e.ObjectName:
            _, vals = e.GetXData("MCPDIM")
            if not vals:
                found.append(f"{e.Layer} dimension {e.Handle}: not made by add_dimension_chain, check it by eye")
                continue
            ax, ay, bx, by, ly, vertical = vals[1:7]
            gap = doc().GetVariable("DIMEXO") * doc().GetVariable("DIMSCALE")
            ext = []
            for px, py in ((ax, ay), (bx, by)):  # rebuild the two extension lines exactly as AutoCAD draws them
                if vertical:
                    s = 1 if ly > px else -1
                    ext.append(LineString([(px + s * gap, py), (ly, py)]))
                else:
                    s = 1 if ly > py else -1
                    ext.append(LineString([(px, py + s * gap), (px, ly)]))
            if any(x.length > 0 and x.distance(walls) < 0.5 for x in ext):
                found.append(f"{e.Layer} dimension {e.Handle} ({round(e.Measurement)} in): "
                             "extension line touches or runs along a wall")
            continue
        for s in _segments(e):
            if s.intersection(inner).length > 0.5 and s.difference(walls).length > 0.5:
                found.append(f"{e.Layer} {e.ObjectName[4:]} {e.Handle}: crosses a wall")
                break
    return found


@mcp.tool()
def audit_drawing() -> str:
    """QA check before issuing: finds wall pieces that overlap or touch without being merged (double lines at
    corners and T-junctions) and duplicate objects drawn twice in the same place. Run merge_walls to fix walls."""
    def go():
        groups, joints = _wall_groups()
        seen, dups, texts = set(), 0, []
        for e in _ents():
            mn, mx = e.GetBoundingBox()
            key = (e.ObjectName, e.Layer, *(round(v, 2) for v in (*mn[:2], *mx[:2])))
            dups += key in seen
            seen.add(key)
            if e.ObjectName == "AcDbMText" and e.Layer == "A-ANNO-TEXT":
                s = e.TextString
                texts.append((s.split("b1;")[1].split("}")[0] if "b1;" in s else s.split("\\P")[0], mn, mx))
        clashes = [f"'{a[0]}' / '{b[0]}'" for i, a in enumerate(texts) for b in texts[i + 1:]
                   if a[1][0] < b[2][0] and b[1][0] < a[2][0] and a[1][1] < b[2][1] and b[1][1] < a[2][1]]
        wall_shapes = [_shape(w) for g in groups for w in g] if groups else []
        if not wall_shapes:  # after merge_walls every wall is its own clean group
            wall_shapes = [_shape(e) for e in _ents()
                           if e.Layer == "A-WALL" and e.ObjectName in ("AcDbPolyline", "AcDbRegion")]
        on_walls = [n for n, mn, mx in texts
                    if any(s.intersects(Polygon([(mn[0], mn[1]), (mx[0], mn[1]), (mx[0], mx[1]), (mn[0], mx[1])]))
                           for s in wall_shapes)]
        unmerged = sum(len(g) - 1 for g in groups)
        corners = _corner_problems()
        loose = _loose_wall_lines()
        fixes = ((["run merge_walls"] if unmerged or loose else []) + (["move one tag of each clashing pair"] if clashes else [])
                 + (["move, shrink (small=True) or rotate the tags that sit on walls"] if on_walls else [])
                 + (["dimension to the OUTSIDE face of walls so extension lines start at corners with a gap, never "
                     "along a wall; start outlines at the wall face"] if corners else []))
        return (f"Wall joints with double lines: {joints} (in {sum(len(g) > 1 for g in groups)} groups, "
                f"{unmerged} pieces to merge)\nDuplicate objects: {dups}\n"
                f"Overlapping text: {len(clashes)} {clashes if clashes else ''}\n"
                f"Text on top of walls: {len(on_walls)} {on_walls if on_walls else ''}\n"
                f"Lines crossing or extending past wall corners: {len(corners)}"
                + ("".join(f"\n  - {c}" for c in corners)) + "\n"
                f"Loose lines on the wall layer: {len(loose)}"
                + ("".join(f"\n  - {e.ObjectName[4:]} {e.Handle}" for e in loose)) + "\n"
                + ("Fix: " + "; ".join(fixes) + "." if fixes else "Drawing is clean."))
    return retry(go, safe_to_repeat=True)


@mcp.tool()
def merge_walls() -> str:
    """Fix wall joints: unions every group of overlapping/touching wall pieces into one clean outline
    (no double lines at corners or T-junctions), then re-hatches it. Safe to run more than once."""
    def go():
        for h in [e for e in _ents() if e.Layer == "A-WALL-PATT"]:
            h.Delete()
        for e in _loose_wall_lines():  # stray single lines on the wall layer (leftover edges) are removed
            e.Delete()
        groups, _ = _wall_groups()
        merged = 0
        for g in groups:
            regions = []
            for w in g:
                if w.ObjectName == "AcDbRegion":
                    regions.append(w)
                else:
                    r = ms().AddRegion(win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [w]))[0]
                    w.Delete()
                    regions.append(r)
            base = regions[0]
            for r in regions[1:]:
                base.Boolean(0, r)  # 0 = union
                merged += 1
            base.Layer = "A-WALL"
            poche(base)
        return f"Merged {merged} overlapping wall pieces into {len(groups)} clean wall outlines and re-hatched them."
    return retry(go)


@mcp.tool()
def save_drawing(path: str) -> str:
    """Save the drawing as a DWG to the given full Windows path (e.g. C:\\Users\\me\\Desktop\\plan.dwg)."""
    return retry(lambda: (doc().SaveAs(path), f"Saved to {path}")[1])


if __name__ == "__main__":
    mcp.run(transport="stdio")
