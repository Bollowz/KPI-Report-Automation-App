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
                for sub in child.iter(K("Folder"), K("Document"), K("Placemark")):
                    _set_visibility(sub, K, "0")
                hidden.append(_name_of(child, K) or "(no name)")

    walk(doc_el)
    return hidden


def build_edited_kmz(src_kmz: str, points: list, threshold: float, out_path: str, data_name: str) -> dict:
    """
    Copies src_kmz to out_path and adds the drive-test points INSIDE the KMZ's main folder,
    the same way Google Earth's 'Import .txt' does: a '<data_name>' document with a green and a red sub-folder.
    points: list of dicts with keys lat, lon, rx, time, date. The original KMZ is never modified.
    Raises KmzStructureError if the KMZ has more than one main folder.
    """
    with zipfile.ZipFile(src_kmz) as zin:
        kml_name, root, doc_el, K = _read_kml(zin)

        folders = doc_el.findall(K("Folder"))
        if len(folders) > 1:
            get_main_folder(src_kmz)  # raises with the folder list
        target = folders[0] if folders else doc_el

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
        lats, lons = [p["lat"] for p in points], [p["lon"] for p in points]
        _insert_ordered(doc_el, _look_at(K, lats, lons))

        # Our data: <Document name="<data_name>"> + 2 sub-folders (easy to toggle).
        # One style: the configured icon and scale only (no color).
        ge = config.GOOGLE_EARTH
        good = [p for p in points if p["rx"] is not None and p["rx"] >= threshold]
        bad = [p for p in points if p["rx"] is None or p["rx"] < threshold]
        folder = etree.SubElement(target, K("Document"))
        etree.SubElement(folder, K("name")).text = data_name
        etree.SubElement(folder, K("open")).text = "1"
        folder.append(_look_at(K, lats, lons))

        def point_style():
            # Inline on every point (like Google Earth's own .txt import): a shared styleUrl
            # inside a nested Document is not always applied, which shows yellow pins instead.
            st = etree.Element(K("Style"))
            icon_style = etree.SubElement(st, K("IconStyle"))
            etree.SubElement(icon_style, K("scale")).text = f"{ge.get('icon_scale', 1.0):g}"
            icon = etree.SubElement(icon_style, K("Icon"))
            etree.SubElement(icon, K("href")).text = ge["icon_href"]
            return st
        for label, group in (
            (f"RxLev >= {threshold:g} dBm ({len(good)})", good),
            (f"RxLev < {threshold:g} dBm ({len(bad)})", bad),
        ):
            sub = etree.SubElement(folder, K("Folder"))
            etree.SubElement(sub, K("name")).text = label
            for p in group:
                pm = etree.SubElement(sub, K("Placemark"))
                rx_txt = "n/a" if p["rx"] is None else f"{p['rx']:.1f} dBm"
                etree.SubElement(pm, K("description")).text = f"{p['date']} {p['time']} | RxLev: {rx_txt}"
                pm.append(point_style())
                pt = etree.SubElement(pm, K("Point"))
                etree.SubElement(pt, K("coordinates")).text = f"{p['lon']:.7f},{p['lat']:.7f},0"

        hidden = _hide_other_point_sets(doc_el, folder, K)
        new_kml = etree.tostring(root, xml_declaration=True, encoding="UTF-8")

        # Write to a temp file first, then replace (never leaves a half-written KMZ)
        tmp_path = out_path + ".tmp"
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = new_kml if item.filename == kml_name else zin.read(item.filename)
                zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)
    os.replace(tmp_path, out_path)
    return {"good": len(good), "bad": len(bad), "hidden": hidden,
            "main_folder": _name_of(target, K) if target is not doc_el else ""}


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
