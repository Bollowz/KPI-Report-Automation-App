"""
Google Earth helpers:
  - build '<original> - EDITED.kmz' with 2G drive-test points (2 colors) + a camera view on the route
  - open it in Google Earth Pro
  - capture a screenshot of the Google Earth Pro map view (Windows only)
"""
import ctypes
import math
import os
import re
import shutil
import subprocess
import zipfile
from ctypes import wintypes

from lxml import etree

import config

DT_FOLDER_NAME = "Drive Test 2G - RxLev"


# ==========================================
# KMZ FILES
# ==========================================
def _is_edited(stem: str) -> bool:
    return re.search(r"[\s_\-]*edited\s*$", stem, re.IGNORECASE) is not None


def find_source_kmz(folder: str) -> list:
    """Original (non-EDITED) .kmz files in the folder."""
    return sorted(
        os.path.join(folder, f) for f in os.listdir(folder)
        if f.lower().endswith(".kmz") and not f.startswith("~$")
        and not _is_edited(os.path.splitext(f)[0])
    )


def edited_kmz_path(src_kmz: str) -> str:
    folder = os.path.dirname(src_kmz)
    stem = os.path.splitext(os.path.basename(src_kmz))[0]
    return os.path.join(folder, stem + config.GOOGLE_EARTH.get("kmz_edited_suffix", " - EDITED") + ".kmz")


# KML Feature children must appear in this order (features/sub-folders come after all of these)
_FEATURE_ORDER = ["name", "visibility", "open", "author", "link", "address", "AddressDetails", "phoneNumber",
                  "Snippet", "description", "LookAt", "Camera", "TimeStamp", "TimeSpan", "styleUrl",
                  "Style", "StyleMap", "Region", "ExtendedData"]


def _local(tag) -> str:
    return etree.QName(tag).localname if isinstance(tag, str) else ""


def _insert_ordered(parent, el):
    """Inserts a header element (LookAt, Style...) at its schema position, before any child features."""
    rank = _FEATURE_ORDER.index(_local(el.tag))
    for i, child in enumerate(parent):
        ln = _local(child.tag)
        if not ln:
            continue  # comments / processing instructions
        if ln not in _FEATURE_ORDER or _FEATURE_ORDER.index(ln) > rank:
            parent.insert(i, el)
            return
    parent.append(el)


def _look_at(K, lats, lons):
    """Camera looking straight down at the whole route."""
    lat_min, lat_max, lon_min, lon_max = min(lats), max(lats), min(lons), max(lons)
    lat_c, lon_c = (lat_min + lat_max) / 2, (lon_min + lon_max) / 2
    height_m = (lat_max - lat_min) * 111_000
    width_m = (lon_max - lon_min) * 111_000 * math.cos(math.radians(lat_c))
    rng = max(height_m, width_m * 0.6, 300) * 1.6 + 200
    la = etree.Element(K("LookAt"))
    for tag, val in (("longitude", f"{lon_c:.7f}"), ("latitude", f"{lat_c:.7f}"), ("altitude", "0"),
                     ("heading", "0"), ("tilt", "0"), ("range", f"{rng:.0f}"), ("altitudeMode", "relativeToGround")):
        etree.SubElement(la, K(tag)).text = val
    return la


class KmzStructureError(Exception):
    """The KMZ does not have the expected layout (exactly one main folder)."""


def _read_kml(zin):
    names = zin.namelist()
    kml_name = "doc.kml" if "doc.kml" in names else next(
        (n for n in names if n.lower().endswith(".kml") and "/" not in n),
        next((n for n in names if n.lower().endswith(".kml")), None)
    )
    if not kml_name:
        raise KmzStructureError("No .kml file found inside the .kmz")
    root = etree.fromstring(zin.read(kml_name), etree.XMLParser(huge_tree=True, remove_blank_text=False))
    ns = etree.QName(root).namespace
    K = (lambda t: f"{{{ns}}}{t}") if ns else (lambda t: t)
    doc_el = root.find(K("Document"))
    if doc_el is None:  # KML without a <Document>: wrap the content in one
        doc_el = etree.Element(K("Document"))
        for child in list(root):
            doc_el.append(child)
        root.append(doc_el)
    return kml_name, root, doc_el, K


def _name_of(el, K) -> str:
    n = el.find(K("name"))
    return (n.text or "").strip() if n is not None else ""


def get_main_folder(src_kmz: str):
    """
    Returns the name of the single main folder of the KMZ ('' if the KMZ has no folder).
    Raises KmzStructureError if there is more than one main folder.
    """
    with zipfile.ZipFile(src_kmz) as zin:
        _, _, doc_el, K = _read_kml(zin)
    folders = doc_el.findall(K("Folder"))
    if len(folders) > 1:
        names = "\n".join(f"  • {_name_of(f, K) or '(no name)'}" for f in folders)
        raise KmzStructureError(
            f"{os.path.basename(src_kmz)} has {len(folders)} main folders (expected only 1):\n{names}"
        )
    return _name_of(folders[0], K) if folders else ""


def _set_visibility(el, K, value: str):
    vis = el.find(K("visibility"))
    if vis is None:
        vis = etree.Element(K("visibility"))
        _insert_ordered(el, vis)
    vis.text = value


def _hide_other_point_sets(doc_el, keep, K) -> list:
    """
    Unticks every other folder/document that holds points (older imports like Book2.txt, previous runs),
    so only the new drive test shows when Google Earth opens. Loose placemarks (P1, P2, polygons) stay.
    Returns the names of the hidden sets.
    """
    keep_line = {a for a in keep.iterancestors() if _local(a.tag) in ("Document", "Folder")}
    for el in keep_line | {keep}:
        _set_visibility(el, K, "1")  # make sure the new points' own path is ticked
    hidden = []

    def walk(parent):
        for child in parent:
            if _local(child.tag) not in ("Document", "Folder") or child is keep:
                continue
            if child in keep_line:
                walk(child)
            elif child.find(f".//{K('Point')}") is not None:
                # Untick the set AND everything inside it: Google Earth re-ticks a parent whose children are visible
                _set_visibility(child, K, "0")
                for sub in child.iter(K("Folder"), K("Document"), K("Placemark"), K("ScreenOverlay")):
                    _set_visibility(sub, K, "0")
                hidden.append(_name_of(child, K) or "(no name)")

    walk(doc_el)
    return hidden


KML_NS = "http://www.opengis.net/kml/2.2"


def hex_to_kml_color(hex_color: str) -> str:
    """'#RRGGBB' -> KML 'aabbggrr' (opaque)."""
    h = hex_color.lstrip("#")
    return f"ff{h[4:6]}{h[2:4]}{h[0:2]}".lower()


def _point_style(K, color=None):
    """
    Inline style of one point (like Google Earth's own .txt import): a shared styleUrl inside a nested
    Document is not always applied, which shows yellow pins instead. color: '#RRGGBB' tint, None = icon as it is.
    """
    ge = config.GOOGLE_EARTH
    st = etree.Element(K("Style"))
    icon_style = etree.SubElement(st, K("IconStyle"))
    if color:
        etree.SubElement(icon_style, K("color")).text = hex_to_kml_color(color)
    etree.SubElement(icon_style, K("scale")).text = f"{ge.get('icon_scale', 1.0):g}"
    icon = etree.SubElement(icon_style, K("Icon"))
    etree.SubElement(icon, K("href")).text = ge["icon_href"]
    return st


def _legend_overlay(K, href: str):
    """Legend image pinned to the top-left corner of the map view."""
    so = etree.Element(K("ScreenOverlay"))
    etree.SubElement(so, K("name")).text = "Legend"
    etree.SubElement(etree.SubElement(so, K("Icon")), K("href")).text = href
    for tag, x, y, unit in (("overlayXY", "0", "1", "fraction"), ("screenXY", "0.01", "0.98", "fraction"),
                            ("size", "0", "0", "pixels")):
        etree.SubElement(so, K(tag), x=x, y=y, xunits=unit, yunits=unit)
    return so


def make_legend_png(title: str, rows: list, notes: list = ()) -> bytes:
    """PNG legend: a title, one '● label' line per (hex color, label) in rows, then plain note lines."""
    import io
    from PIL import Image, ImageDraw, ImageFont
    try:
        font, bold = ImageFont.truetype("arial.ttf", 17), ImageFont.truetype("arialbd.ttf", 18)
    except OSError:
        font = bold = ImageFont.load_default()
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    text_w = max([probe.textlength(title, font=bold)] + [probe.textlength(lbl, font=font) + 26 for _, lbl in rows]
                 + [probe.textlength(n, font=font) for n in notes])
    line_h, pad, dot = 26, 12, 16
    gap = 8 if notes else 0
    w, h = int(text_w + 2 * pad), pad * 2 + line_h * (len(rows) + len(notes) + 1) + gap
    img = Image.new("RGBA", (w, h), (255, 255, 255, 230))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w - 1, h - 1], outline=(90, 90, 90, 255))
    d.text((pad, pad), title, fill=(0, 0, 0, 255), font=bold)
    for i, (color, label) in enumerate(rows, start=1):
        y = pad + i * line_h
        d.ellipse([pad, y + 4, pad + dot, y + 4 + dot], fill=color or "#FFFFFF", outline=(60, 60, 60, 255))
        d.text((pad + dot + 10, y + 2), label, fill=(0, 0, 0, 255), font=font)
    y0 = pad + (len(rows) + 1) * line_h + gap
    if notes:
        d.line([pad, y0 - gap // 2 - 2, w - pad, y0 - gap // 2 - 2], fill=(160, 160, 160, 255))
    for i, note in enumerate(notes):
        d.text((pad, y0 + i * line_h + 2), note, fill=(20, 20, 20, 255), font=font)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


# ==========================================
# AREA SHAPES (polygons / circles drawn in the KMZ)
# ==========================================
_COLOR_NAMES = {"yellow": (255, 255, 0), "red": (255, 0, 0), "green": (0, 160, 0), "light green": (205, 245, 195),
                "blue": (0, 0, 255), "light blue": (120, 180, 255), "cyan": (0, 255, 255), "magenta": (255, 0, 255),
                "orange": (255, 140, 0), "purple": (128, 0, 160), "white": (255, 255, 255), "black": (0, 0, 0),
                "grey": (128, 128, 128)}


def _kml_color(text):
    """KML 'aabbggrr' -> ('#RRGGBB', alpha 0-255) or None."""
    t = (text or "").strip().lstrip("#")
    if len(t) != 8:
        return None
    try:
        a, b, g, r = (int(t[i:i + 2], 16) for i in (0, 2, 4, 6))
    except ValueError:
        return None
    return f"#{r:02X}{g:02X}{b:02X}", a


def _color_name(hex_color: str) -> str:
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (1, 3, 5))
    return min(_COLOR_NAMES, key=lambda n: sum((x - y) ** 2 for x, y in zip((r, g, b), _COLOR_NAMES[n])))


def _parse_coords(text) -> list:
    pts = []
    for tok in (text or "").split():
        parts = tok.split(",")
        try:
            pts.append((float(parts[0]), float(parts[1])))
        except (ValueError, IndexError):
            continue
    return pts


def _style_of(pm, styles: dict, K):
    """(line color, fill color) of a placemark: inline Style, else its styleUrl (Style or StyleMap 'normal')."""
    st = pm.find(K("Style"))
    if st is None:
        url = pm.find(K("styleUrl"))
        sid = (url.text or "").strip().lstrip("#") if url is not None else ""
        st = styles.get(sid)
        for _ in range(3):  # StyleMap -> its 'normal' Style
            if st is None or _local(st.tag) != "StyleMap":
                break
            pair = next((p for p in st.findall(K("Pair")) if (p.findtext(K("key")) or "").strip() == "normal"), None)
            nxt = pair.find(K("Style")) if pair is not None else None
            if nxt is None and pair is not None:
                st = styles.get((pair.findtext(K("styleUrl")) or "").strip().lstrip("#"))
            else:
                st = nxt
    line = fill = None
    if st is not None:
        line = _kml_color(st.findtext(f"{K('LineStyle')}/{K('color')}"))
        fill = _kml_color(st.findtext(f"{K('PolyStyle')}/{K('color')}"))
    return line or ("#FFFFFF", 255), fill or ("#FFFFFF", 255)


def _describe_shape(rings: list, line, fill, is_line: bool) -> tuple:
    """('yellow outline, circle ≈ 795 m radius', is_circle)."""
    outer = [p for r in rings for p in r["outer"]]
    lon_c = sum(p[0] for p in outer) / len(outer)
    lat_c = sum(p[1] for p in outer) / len(outer)
    kx, ky = 111_320 * math.cos(math.radians(lat_c)), 110_540
    dist = [math.hypot((p[0] - lon_c) * kx, (p[1] - lat_c) * ky) for p in outer]
    is_circle = len(rings) == 1 and len(outer) >= 16 and min(dist) > 0.93 * max(dist)
    colors = []
    if fill[1] > 20 and not is_line:
        colors.append(f"{_color_name(fill[0])} fill")
    if line[1] > 20:
        colors.append(f"{_color_name(line[0])} outline")
    fmt = lambda m: f"{m / 1000:.1f} km" if m >= 1000 else f"{m:.0f} m"
    if is_circle:
        size = f"circle ≈ {fmt(sum(dist) / len(dist))} radius"
    else:
        w = (max(p[0] for p in outer) - min(p[0] for p in outer)) * kx
        h = (max(p[1] for p in outer) - min(p[1] for p in outer)) * ky
        size = f"shape {fmt(w)} × {fmt(h)}"
    return ", ".join(colors + [size]), is_circle


def list_area_shapes(src_kmz: str) -> list:
    """
    Closed shapes in the KMZ that points can be inside of: polygons (with holes, MultiGeometry) and closed
    lines (Google Earth's ruler circle/path saved as a line). Circles first, then yellow ones.
    Returns [{label, name, rings: [{outer: [(lon, lat)], holes: [[(lon, lat)]]}], circle, line_color}].
    """
    with zipfile.ZipFile(src_kmz) as zin:
        _, root, _, K = _read_kml(zin)
    styles = {el.get("id"): el for el in root.iter(K("Style"), K("StyleMap")) if el.get("id")}
    shapes = []
    for pm in root.iter(K("Placemark")):
        rings, is_line = [], False
        for poly in pm.iter(K("Polygon")):
            outer = _parse_coords(poly.findtext(f"{K('outerBoundaryIs')}/{K('LinearRing')}/{K('coordinates')}"))
            holes = [_parse_coords(c.text) for c in poly.iterfind(
                f"{K('innerBoundaryIs')}/{K('LinearRing')}/{K('coordinates')}")]
            if len(outer) >= 3:
                rings.append({"outer": outer, "holes": [h for h in holes if len(h) >= 3]})
        if not rings:
            for geo in list(pm.iter(K("LineString"))) + [r for r in pm.iter(K("LinearRing"))]:
                pts = _parse_coords(geo.findtext(K("coordinates")))
                if len(pts) >= 4 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 1e-4:
                    rings.append({"outer": pts, "holes": []})
                    is_line = True
        if not rings:
            continue
        line, fill = _style_of(pm, styles, K)
        desc, is_circle = _describe_shape(rings, line, fill, is_line)
        name = _name_of(pm, K) or "(no name)"
        shapes.append({"name": name, "desc": desc, "rings": rings, "circle": is_circle, "line_color": line[0]})
    shapes.sort(key=lambda s: (not s["circle"], _color_name(s["line_color"]) != "yellow"))
    for i, s in enumerate(shapes, start=1):
        s["label"] = f"{i}. {s['name']} - {s['desc']}"
    return shapes


def _ray_inside(lons, lats, ring):
    """numpy bool array: points inside the ring (even-odd rule)."""
    import numpy as np
    inside = np.zeros(len(lons), dtype=bool)
    n = len(ring)
    for i in range(n):
        x1, y1 = ring[i]
        x2, y2 = ring[(i + 1) % n]
        if y1 == y2:
            continue
        crosses = (y1 > lats) != (y2 > lats)
        x_cross = x1 + (lats - y1) * (x2 - x1) / (y2 - y1)
        inside ^= crosses & (lons < x_cross)
    return inside


def points_inside(points: list, shape: dict) -> list:
    """[True/False] per point {lat, lon}: inside the shape (any of its polygons, not in a hole)."""
    import numpy as np
    if not points:
        return []
    lons = np.array([p["lon"] for p in points], dtype=float)
    lats = np.array([p["lat"] for p in points], dtype=float)
    result = np.zeros(len(points), dtype=bool)
    for ring in shape["rings"]:
        hit = _ray_inside(lons, lats, ring["outer"])
        for hole in ring["holes"]:
            hit &= ~_ray_inside(lons, lats, hole)
        result |= hit
    return result.tolist()


def _flat_points(groups: list) -> list:
    out = []
    for g in groups:
        out += _flat_points(g["groups"]) if "groups" in g else g["points"]
    return out


def build_points_kmz(src_kmz, groups: list, out_path: str, data_name: str, legend_png: bytes = None,
                     hide_others: bool = True, strict: bool = True) -> dict:
    """
    Copies src_kmz to out_path and adds the points INSIDE the KMZ's main folder, the same way Google Earth's
    'Import .txt' does: a '<data_name>' document with one sub-folder per group (easy to toggle).
    groups: [{label, color ('#RRGGBB' or None = icon as it is), points: [{lat, lon, desc}]}]; a group can
    instead hold sub-groups ({label, groups: [...]}), and 'visible': False builds it unticked.
    src_kmz None = a new KMZ holding only the points. The original KMZ is never modified.
    More than one main folder: KmzStructureError if strict, else the points go to the top level.
    Returns {counts: [n per group], hidden, main_folder, top_level}.
    """
    zin = zipfile.ZipFile(src_kmz) if src_kmz else None
    try:
        if zin:
            kml_name, root, doc_el, K = _read_kml(zin)
        else:
            kml_name, K = "doc.kml", (lambda t: f"{{{KML_NS}}}{t}")
            root = etree.Element(K("kml"), nsmap={None: KML_NS})
            doc_el = etree.SubElement(root, K("Document"))
            etree.SubElement(doc_el, K("name")).text = os.path.splitext(os.path.basename(out_path))[0]

        folders = doc_el.findall(K("Folder"))
        if len(folders) > 1 and strict:
            get_main_folder(src_kmz)  # raises with the folder list
        target = folders[0] if len(folders) == 1 else doc_el

        # Remove a previous copy of our data (same name), and the old top-level layout
        for el in list(target.findall(K("Document"))) + list(target.findall(K("Folder"))):
            if _name_of(el, K) == data_name:
                target.remove(el)
        for f in doc_el.findall(K("Folder")):
            if _name_of(f, K) == DT_FOLDER_NAME:
                doc_el.remove(f)

        # Camera on the top document: Google Earth opens the file straight on the route
        for view in doc_el.findall(K("LookAt")) + doc_el.findall(K("Camera")):
            doc_el.remove(view)
        all_points = _flat_points(groups)
        lats, lons = [p["lat"] for p in all_points], [p["lon"] for p in all_points]
        _insert_ordered(doc_el, _look_at(K, lats, lons))

        folder = etree.SubElement(target, K("Document"))
        etree.SubElement(folder, K("name")).text = data_name
        etree.SubElement(folder, K("open")).text = "1"
        folder.append(_look_at(K, lats, lons))

        def add_groups(parent, items, hidden_parent=False):
            for g in items:
                hide = hidden_parent or g.get("visible") is False
                sub = etree.SubElement(parent, K("Folder"))
                etree.SubElement(sub, K("name")).text = g["label"]
                if hide:  # untick the folder AND its content (Google Earth re-ticks a parent of visible items)
                    etree.SubElement(sub, K("visibility")).text = "0"
                if "groups" in g:
                    add_groups(sub, g["groups"], hide)
                    continue
                for p in g["points"]:
                    pm = etree.SubElement(sub, K("Placemark"))
                    if hide:
                        etree.SubElement(pm, K("visibility")).text = "0"
                    etree.SubElement(pm, K("description")).text = p["desc"]
                    pm.append(_point_style(K, g.get("color")))
                    pt = etree.SubElement(pm, K("Point"))
                    etree.SubElement(pt, K("coordinates")).text = f"{p['lon']:.7f},{p['lat']:.7f},0"

        add_groups(folder, groups)

        extra = {}
        if legend_png:
            safe = re.sub(r"[^\w\-]+", "_", data_name, flags=re.ASCII).strip("_") or "points"
            href = f"files/legend_{safe}.png"
            extra[href] = legend_png
            folder.append(_legend_overlay(K, href))

        hidden = _hide_other_point_sets(doc_el, folder, K) if hide_others else []
        new_kml = etree.tostring(root, xml_declaration=True, encoding="UTF-8")

        # Write to a temp file first, then replace (never leaves a half-written KMZ)
        tmp_path = out_path + ".tmp"
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            if zin:
                for item in zin.infolist():
                    if item.filename in extra:
                        continue
                    data = new_kml if item.filename == kml_name else zin.read(item.filename)
                    zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)
            else:
                zout.writestr(kml_name, new_kml)
            for name, data in extra.items():
                zout.writestr(name, data)
    finally:
        if zin:
            zin.close()
    os.replace(tmp_path, out_path)
    return {"counts": [len(_flat_points([g])) for g in groups], "hidden": hidden, "top_level": target is doc_el,
            "main_folder": _name_of(target, K) if target is not doc_el else ""}


def build_edited_kmz(src_kmz: str, points: list, threshold: float, out_path: str, data_name: str) -> dict:
    """
    Step 4: the 2G drive-test points in two sub-folders (RxLev >= threshold / below it), icon without color.
    points: list of dicts with keys lat, lon, rx, time, date. Raises KmzStructureError if the KMZ has more
    than one main folder.
    """
    def with_desc(group):
        return [dict(p, desc=f"{p['date']} {p['time']} | RxLev: "
                             f"{'n/a' if p['rx'] is None else format(p['rx'], '.1f') + ' dBm'}") for p in group]
    good = with_desc([p for p in points if p["rx"] is not None and p["rx"] >= threshold])
    bad = with_desc([p for p in points if p["rx"] is None or p["rx"] < threshold])
    res = build_points_kmz(src_kmz, [
        {"label": f"RxLev >= {threshold:g} dBm ({len(good)})", "color": None, "points": good},
        {"label": f"RxLev < {threshold:g} dBm ({len(bad)})", "color": None, "points": bad},
    ], out_path, data_name)
    return {"good": len(good), "bad": len(bad), "hidden": res["hidden"], "main_folder": res["main_folder"]}


# ==========================================
# GOOGLE EARTH PRO
# ==========================================
def find_google_earth_exe():
    for p in config.GOOGLE_EARTH.get("exe_paths", []):
        if os.path.isfile(p):
            return p
    return shutil.which("googleearth")


def open_in_google_earth(path: str):
    exe = find_google_earth_exe()
    if exe:
        subprocess.Popen([exe, path])
    else:
        os.startfile(path)  # fall back to the Windows file association


# ---------- Window capture (Windows) ----------
_user32 = ctypes.WinDLL("user32", use_last_error=True)
_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
_kernel32.OpenProcess.restype = wintypes.HANDLE
_kernel32.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
_kernel32.QueryFullProcessImageNameW.argtypes = (wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                 ctypes.POINTER(wintypes.DWORD))
_kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
_WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


def _process_name(hwnd) -> str:
    pid = wintypes.DWORD()
    _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    h = _kernel32.OpenProcess(0x1000, False, pid.value)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = wintypes.DWORD(1024)
        if _kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
            return os.path.basename(buf.value).lower()
        return ""
    finally:
        _kernel32.CloseHandle(h)


class _DpiAware:
    """Temporarily makes this thread DPI-aware so window coordinates are real screen pixels."""
    def __enter__(self):
        self.old = None
        try:
            fn = _user32.SetThreadDpiAwarenessContext
            fn.restype = ctypes.c_void_p
            fn.argtypes = (ctypes.c_void_p,)
            self.old = fn(ctypes.c_void_p(-4))  # PER_MONITOR_AWARE_V2
        except AttributeError:
            pass
        return self

    def __exit__(self, *exc):
        if self.old:
            _user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(self.old))


def _rect(hwnd):
    r = wintypes.RECT()
    _user32.GetWindowRect(hwnd, ctypes.byref(r))
    return r.left, r.top, r.right, r.bottom


def _frame_rect(hwnd):
    """Visible window bounds (without the invisible resize border)."""
    r = wintypes.RECT()
    try:
        if ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(r), ctypes.sizeof(r)) == 0:
            return r.left, r.top, r.right, r.bottom
    except OSError:
        pass
    return _rect(hwnd)


def _area(rect):
    return max(0, rect[2] - rect[0]) * max(0, rect[3] - rect[1])


def find_google_earth_window():
    """Main Google Earth Pro window handle (largest visible googleearth.exe window), or None."""
    found = []

    def cb(hwnd, _):
        if _user32.IsWindowVisible(hwnd) and _process_name(hwnd) == "googleearth.exe":
            found.append(hwnd)
        return True

    _user32.EnumWindows(_WNDENUMPROC(cb), 0)
    if not found:
        return None
    with _DpiAware():
        return max(found, key=lambda h: _area(_rect(h)))


def _map_view_rect(hwnd):
    """
    Screen rectangle of the 3D map view inside Google Earth (without the sidebar/toolbar).
    Google Earth's panels are nested (whole content > right pane with toolbar > map), so the map is
    the SMALLEST visible child that still covers a large part of the window. Falls back to the whole window.
    """
    main_rect = _frame_rect(hwnd)
    main_area = _area(main_rect)
    children = []

    def cb(child, _):
        if _user32.IsWindowVisible(child):
            r = _rect(child)
            if 0.35 * main_area <= _area(r) < 0.97 * main_area:
                children.append(r)
        return True

    _user32.EnumChildWindows(hwnd, _WNDENUMPROC(cb), 0)
    return min(children, key=_area) if children else main_rect


def bring_to_front(hwnd):
    if _user32.IsIconic(hwnd):
        _user32.ShowWindow(hwnd, 9)  # SW_RESTORE
    _user32.SetForegroundWindow(hwnd)


def capture_google_earth(hwnd, out_path: str, map_only: bool = True) -> tuple:
    """Saves a PNG of the Google Earth map view (or whole window). Returns the image size."""
    from PIL import ImageGrab
    with _DpiAware():
        rect = _map_view_rect(hwnd) if map_only else _frame_rect(hwnd)
    img = ImageGrab.grab(bbox=rect, all_screens=True)
    img.save(out_path)
    return img.size
