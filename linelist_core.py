"""Core logic for the Trail Camera Linelist tool.

Reads:
  - an AddaxAI spreadsheet export (.xlsx)
  - an existing linelist workbook (old HRFN format or one made by this tool)
Writes (via workbook_builder.py) the full linelist + analysis workbook.

Command line:
    python linelist_core.py output.xlsx --addax export.xlsx [--existing old.xlsx] [--photos folder]
"""
import argparse
import math
import os
import re
import struct
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta

import openpyxl

# ---------------------------------------------------------------------------
# Defaults (all editable later in the workbook's Setup / Species sheets)
# ---------------------------------------------------------------------------

UTM_ZONE = 11

DEFAULT_CAMERAS = {  # camera number -> (easting, northing)
    6: (575866, 6254653),
    10: (578788, 6254447),
    16: (576829, 6253756),
    19: (576963, 6254718),
}

DEFAULT_SEASONS = [  # season name, start date
    ("Fall 2025", date(2025, 9, 22)),
    ("Winter 2025 - 2026", date(2025, 12, 21)),
    ("Spring 2026", date(2026, 3, 20)),
    ("Summer 2026", date(2026, 6, 21)),
    ("Fall 2026", date(2026, 9, 22)),
    ("Winter 2026 - 2027", date(2026, 12, 21)),
    ("Spring 2027", date(2027, 3, 20)),
    ("Summer 2027", date(2027, 6, 21)),
]

DAY_START = time(7, 0)
NIGHT_START = time(19, 0)

# Environment and Climate Change Canada monthly average temperatures carried over
# from the previous HRFN workbook (MONTH sheet, "ECCC Avg. Temp").
DEFAULT_ECCC = {
    date(2025, 11, 1): -3.7, date(2025, 12, 1): -20.4, date(2026, 1, 1): -8.9,
    date(2026, 2, 1): -9.5, date(2026, 3, 1): -11.1, date(2026, 4, 1): 1.9,
    date(2026, 5, 1): 11.8, date(2026, 6, 1): 15.0, date(2026, 7, 1): 16.7,
    date(2026, 8, 1): 16.0, date(2026, 9, 1): 11.6,
}

# Species master list: common name -> (scientific name, colour, counts toward diversity)
SPECIES = {
    "American Robin": ("Turdus migratorius", "E6C500", "Y"),
    "American Three-toed Woodpecker": ("Picoides dorsalis", "8C6D1F", "Y"),
    "Black Bear": ("Ursus americanus", "36454F", "Y"),
    "Canada Lynx": ("Lynx canadensis", "B57AE8", "Y"),
    "Cougar": ("Puma concolor", "7020A0", "Y"),
    "Coyote": ("Canis latrans", "00A6D6", "Y"),
    "Elk": ("Cervus canadensis", "F58220", "Y"),
    "Grey Wolf": ("Canis lupus", "17177F", "Y"),
    "Grizzly Bear": ("Ursus arctos", "006B38", "Y"),
    "Groundhog": ("Marmota monax", "9C7A54", "Y"),
    "Moose": ("Alces alces", "784421", "Y"),
    "Mule Deer": ("Odocoileus hemionus", "F032A0", "Y"),
    "Pine Marten": ("Martes americana", "5C4033", "Y"),
    "Raven": ("Corvus corax", "1A1A1A", "Y"),
    "Red Fox": ("Vulpes vulpes", "2455D6", "Y"),
    "Red Squirrel": ("Tamiasciurus hudsonicus", "FF0000", "Y"),
    "Sandhill Crane": ("Antigone canadensis", "A6D608", "Y"),
    "Snowshoe Hare": ("Lepus americanus", "FF756B", "Y"),
    "Trumpeter Swan": ("Cygnus buccinator", "777000", "Y"),
    "White-tailed Deer": ("Odocoileus virginianus", "C9008B", "Y"),
    "Unknown": ("N/A", "A0A0A0", "N"),
    "Unknown Deer": ("Odocoileus spp.", "F5B6D2", "N"),
    "Unknown Ungulate": ("N/A", "B94A00", "N"),
}

# AddaxAI label (lower case) -> (common name, needs_check)
AI_LABEL_MAP = {
    "moose": ("Moose", False),
    "elk": ("Elk", False),
    "red deer": ("Elk", False),
    "cervus species": ("Elk", False),
    "mule deer": ("Mule Deer", False),
    "white-tailed deer": ("White-tailed Deer", False),
    "odocoileus species": ("Unknown Deer", False),
    "coyote": ("Coyote", False),
    "grey wolf": ("Grey Wolf", False),
    "gray wolf": ("Grey Wolf", False),
    "american black bear": ("Black Bear", False),
    "black bear": ("Black Bear", False),
    "brown bear": ("Grizzly Bear", True),
    "grizzly bear": ("Grizzly Bear", False),
    "canada lynx": ("Canada Lynx", False),
    "bobcat": ("Canada Lynx", False),
    "lynx species": ("Canada Lynx", False),
    "cougar": ("Cougar", False),
    "puma": ("Cougar", False),
    "snowshoe hare": ("Snowshoe Hare", False),
    "lepus species": ("Snowshoe Hare", False),
    "rabbit and hare family": ("Snowshoe Hare", False),
    "sylvilagus species": ("Snowshoe Hare", False),
    "white-tailed jackrabbit": ("Snowshoe Hare", False),
    "red fox": ("Red Fox", False),
    "american red squirrel": ("Red Squirrel", False),
    "red squirrel": ("Red Squirrel", False),
    "sandhill crane": ("Sandhill Crane", False),
    "trumpeter swan": ("Trumpeter Swan", False),
    "american robin": ("American Robin", False),
    "groundhog": ("Groundhog", False),
    "woodchuck": ("Groundhog", False),
    "american marten": ("Pine Marten", False),
    "pine marten": ("Pine Marten", False),
    "common raven": ("Raven", False),
    "american three-toed woodpecker": ("American Three-toed Woodpecker", False),
    "domestic cattle": ("Unknown Ungulate", True),
    "bovidae family": ("Unknown Ungulate", True),
    "wild boar": ("Unknown Ungulate", True),
    "suidae family": ("Unknown Ungulate", True),
    "artiodactyla": ("Unknown Ungulate", True),
    "cervidae family": ("Unknown Ungulate", True),
}
SKIP_LABELS = {"person", "human", "vehicle", "blank", "empty"}

# Old-workbook spellings -> standard common name
COMMON_NAME_FIXES = {"gray wolf": "Grey Wolf", "grey wolf": "Grey Wolf", "unknown": "Unknown"}

NUMBER_WORDS = ["Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten"]

LINELIST_FIELDS = ["images", "camera", "date", "start", "end", "common", "temp", "direction",
                   "count", "sex", "juveniles", "comment", "ai_check", "ai_labels", "first_photo"]


def blank_row(**kw):
    r = {k: None for k in LINELIST_FIELDS}
    r.update(kw)
    return r


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------


def read_sheet(wb, name):
    rows = wb[name].iter_rows(values_only=True)
    header = next(rows)
    return [dict(zip(header, r)) for r in rows if any(v is not None for v in r)]


def is_true(v):
    return str(v).strip().upper() == "TRUE"


def parse_dt(s):
    return datetime.fromisoformat(str(s)).replace(tzinfo=None)


def as_time(v):
    if isinstance(v, datetime):
        return v.time()
    if isinstance(v, time):
        return v
    if isinstance(v, (int, float)):  # Excel fraction of a day
        secs = round((v % 1) * 86400)
        return time(secs // 3600 % 24, secs // 60 % 60, secs % 60)
    return None


def as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return None


def clean_common(name):
    n = str(name or "").strip()
    if not n:
        return "Unknown"
    if n.lower() in COMMON_NAME_FIXES:
        return COMMON_NAME_FIXES[n.lower()]
    for known in SPECIES:
        if known.lower() == n.lower():
            return known
    return n


def map_ai_label(label):
    key = (label or "").strip().lower()
    if key in SKIP_LABELS:
        return None
    return AI_LABEL_MAP.get(key, ("Unknown", True))


def image_ranges(names):
    """['RCNX0793.JPG','RCNX0794.JPG','RCNX0802.JPG'] -> 'RCNX0793 - RCNX0794 & RCNX0802'"""
    items = []
    for n in names:
        stem = os.path.splitext(os.path.basename(str(n)))[0]
        m = re.match(r"^(.*?)(\d+)$", stem)
        items.append((m.group(1), int(m.group(2)), stem) if m else (stem, -1, stem))
    items.sort(key=lambda x: (x[0], x[1]))
    groups = []
    for prefix, num, stem in items:
        if groups and groups[-1][0] == prefix and num >= 0 and num == groups[-1][2] + 1:
            groups[-1][2] = num
            groups[-1][4] = stem
        else:
            groups.append([prefix, num, num, stem, stem])
    return " & ".join(g[3] if g[3] == g[4] else f"{g[3]} - {g[4]}" for g in groups)


def camera_number(site_name):
    nums = re.findall(r"\d+", str(site_name or ""))
    return int(nums[-1]) if nums else None


def latlon_to_utm(lat, lon, zone=UTM_ZONE):
    a, f, k0 = 6378137.0, 1 / 298.257223563, 0.9996
    e2 = f * (2 - f)
    ep2 = e2 / (1 - e2)
    lat_r, lon_r = math.radians(lat), math.radians(lon)
    lon0 = math.radians((zone - 1) * 6 - 180 + 3)
    n = a / math.sqrt(1 - e2 * math.sin(lat_r) ** 2)
    t, c = math.tan(lat_r) ** 2, ep2 * math.cos(lat_r) ** 2
    A = math.cos(lat_r) * (lon_r - lon0)
    e4, e6 = e2 * e2, e2 * e2 * e2
    M = a * ((1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256) * lat_r
             - (3 * e2 / 8 + 3 * e4 / 32 + 45 * e6 / 1024) * math.sin(2 * lat_r)
             + (15 * e4 / 256 + 45 * e6 / 1024) * math.sin(4 * lat_r)
             - (35 * e6 / 3072) * math.sin(6 * lat_r))
    x = k0 * n * (A + (1 - t + c) * A ** 3 / 6 + (5 - 18 * t + t * t + 72 * c - 58 * ep2) * A ** 5 / 120) + 500000
    y = k0 * (M + n * math.tan(lat_r) * (A * A / 2 + (5 - t + 9 * c + 4 * c * c) * A ** 4 / 24
                                         + (61 - 58 * t + t * t + 600 * c - 330 * ep2) * A ** 6 / 720))
    return round(x), round(y)


def parse_utm_text(s):
    """'578,788 E, 6,254,447 N' or '576963, 6254718' -> (578788, 6254447)"""
    nums = [int(x.replace(",", "")) for x in re.findall(r"\d[\d,]*", str(s or ""))]
    nums = [n for n in nums if n > 1000]
    if len(nums) >= 2:
        return nums[0], nums[1]
    return None


def comment_text(count, common):
    count = count or 1
    word = NUMBER_WORDS[count] if 0 <= count < len(NUMBER_WORDS) else str(count)
    name = common.lower().replace("canada lynx", "Canada lynx")
    return f"{word} {name}"


# ---------------------------------------------------------------------------
# Reconyx temperature from the photo itself
# ---------------------------------------------------------------------------


def _temp_from_makernote(b):
    if not b:
        return None
    candidates = [78] if b[:9] == b"RECONYXH2" else []  # HyperFire 2: deg F then deg C
    candidates += range(0, min(len(b), 200) - 3, 2)
    for off in candidates:
        f, c = struct.unpack_from("<hh", b, off)
        if -45 <= c <= 50 and abs((f - 32) * 5 / 9 - c) <= 1 and not (f == 0 and c == 0):
            return c
    return None


def read_temperature(path):
    try:
        from PIL import Image

        with Image.open(path) as im:
            mn = im.getexif().get_ifd(0x8769).get(0x927C)
        return _temp_from_makernote(bytes(mn) if mn else None)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# AddaxAI export -> rows
# ---------------------------------------------------------------------------


def rows_from_addax(export_path, photo_folder=None):
    """Returns (rows, cameras) where cameras = {num: dict(easting, northing, start, end)}."""
    wb = openpyxl.load_workbook(export_path, read_only=True)
    files = read_sheet(wb, "Files")
    dets = read_sheet(wb, "Detections")
    counts = read_sheet(wb, "Counts")
    deployments = read_sheet(wb, "Deployments") if "Deployments" in wb.sheetnames else []

    cameras = {}
    for d in deployments:
        cam = camera_number(d.get("site_name"))
        if cam is None:
            continue
        en = DEFAULT_CAMERAS.get(cam)
        if not en and d.get("latitude") is not None:
            en = latlon_to_utm(float(d["latitude"]), float(d["longitude"]))
        cameras[cam] = {
            "easting": en[0] if en else None, "northing": en[1] if en else None,
            "start": as_date(datetime.fromisoformat(str(d["deployment_start"]))) if d.get("deployment_start") else None,
            "end": as_date(datetime.fromisoformat(str(d["deployment_end"]))) if d.get("deployment_end") else None,
        }

    file_by_id = {f["file_id"]: f for f in files}
    count_rows = defaultdict(list)
    for c in counts:
        count_rows[c["sequence_id"]].append(c)

    by_seq = defaultdict(list)
    for d in dets:
        if d.get("detection_category") != "animal":
            continue
        label = d.get("classification_label") or d.get("common_name") or "animal"
        mapped = map_ai_label(label)
        if mapped is None:
            continue
        by_seq[d["sequence_id"]].append((d, label, mapped))

    def photo_path(f):
        if photo_folder:
            return os.path.join(photo_folder, f.get("relative_path") or "")
        return f.get("absolute_path") or ""

    rows = []
    for seq_id, items in by_seq.items():
        verified = [x for x in items if is_true(x[0].get("is_verified"))]
        score = Counter()
        for d, label, (common, _) in items:
            score[common] += float(d.get("classification_confidence") or d.get("detection_confidence") or 0.5)
        keep = {m[0] for _, _, m in verified} if verified else {score.most_common(1)[0][0]}
        ai_labels = Counter(label for _, label, _ in items)

        for common in sorted(keep):
            sel = [x for x in items if x[2][0] == common] if verified else items
            # Flag when the AI was split between species (<80% agreement) or its top label is odd for the area
            total = sum(score.values()) or 1
            raw = Counter()
            for d, label, m in sel:
                raw[label.lower()] += float(d.get("classification_confidence") or d.get("detection_confidence") or 0.5)
            top_label = raw.most_common(1)[0][0] if raw else ""
            flagged = (not verified) and (score[common] / total < 0.8 or map_ai_label(top_label)[1])
            per_file = Counter(d["file_id"] for d, _, _ in sel)
            fobjs = sorted((file_by_id[fid] for fid in per_file if fid in file_by_id), key=lambda f: f["datetime"])
            if not fobjs:
                continue
            times = [parse_dt(f["datetime"]) for f in fobjs]

            count = max(per_file.values())
            sex, juveniles = "U", 0
            for c in count_rows.get(seq_id, []):
                if map_ai_label(c.get("classification_label") or c.get("common_name")) and \
                        (map_ai_label(c.get("classification_label") or c.get("common_name"))[0] == common):
                    if c.get("human_count") not in (None, ""):
                        count = int(c["human_count"])
                    s = str(c.get("sex") or "").lower()
                    sex = {"male": "M", "female": "F"}.get(s, sex)
                    if str(c.get("life_stage") or "").lower() in ("juvenile", "young", "calf", "fawn", "kit", "cub"):
                        juveniles = max(juveniles, 1)

            temp = None
            for f in fobjs[:5]:
                p = photo_path(f)
                if p and os.path.exists(p):
                    temp = read_temperature(p)
                    if temp is not None:
                        break

            rows.append(blank_row(
                images=image_ranges([f["relative_path"] for f in fobjs]),
                camera=camera_number(fobjs[0].get("site_name")),
                date=times[0].date(), start=times[0].time(), end=times[-1].time(),
                common=common, temp=temp, count=count, sex=sex, juveniles=juveniles,
                comment=comment_text(count, common),
                ai_check="CHECK" if flagged else ("Verified" if verified else ""),
                ai_labels="AI saw " + ", ".join(f"{k} ({v})" for k, v in ai_labels.most_common()),
                first_photo=photo_path(fobjs[0]),
            ))
    return rows, cameras


# ---------------------------------------------------------------------------
# Existing workbook -> rows + setup
# ---------------------------------------------------------------------------


def rows_from_workbook(path):
    """Read an old HRFN linelist (Sheet1) or a workbook made by this tool (Linelist).
    Returns (rows, setup) where setup may hold cameras/seasons/species/eccc/day-night."""
    wb = openpyxl.load_workbook(path, data_only=True)
    setup = {}
    if "Linelist" in wb.sheetnames:
        ws = wb["Linelist"]
        setup = _read_setup(wb)
    else:
        ws = wb[wb.sheetnames[0]]

    header_row = None
    for r in range(1, 12):
        if str(ws.cell(r, 1).value or "").strip().lower().startswith("image number"):
            header_row = r
            break
    if header_row is None:
        raise ValueError("Could not find the 'Image Number' header in the linelist sheet.")
    headers = [str(ws.cell(header_row, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]

    def col(name):
        for i, h in enumerate(headers):
            if h.startswith(name):
                return i
        return None

    ci = {k: col(h) for k, h in [("images", "image number"), ("camera", "camera number"), ("location", "location"),
                                  ("date", "date"), ("start", "time start"), ("end", "time end"),
                                  ("common", "common name"), ("temp", "temperature"), ("direction", "direction"),
                                  ("count", "# of individuals"), ("sex", "sex"), ("juveniles", "# of juveniles"),
                                  ("comment", "comments"), ("ai_check", "ai check"), ("ai_labels", "ai labels"),
                                  ("ai_note", "ai note"), ("first_photo", "first photo")]}
    if ci.get("first_photo") is None:
        ci["first_photo"] = col("photo")
    rows, cams = [], {}
    for cells in ws.iter_rows(min_row=header_row + 1):
        vals = [c.value for c in cells]
        g = lambda k: vals[ci[k]] if ci.get(k) is not None and ci[k] < len(vals) else None
        photo = None
        if ci.get("first_photo") is not None and ci["first_photo"] < len(cells):
            pc_ = cells[ci["first_photo"]]
            photo = pc_.hyperlink.target if pc_.hyperlink is not None and pc_.hyperlink.target else pc_.value
            if photo and str(photo).startswith("file:///"):
                photo = str(photo)[8:]
        cam, d = g("camera"), as_date(g("date"))
        if not isinstance(cam, (int, float)) or d is None:
            continue
        cam = int(cam)
        en = parse_utm_text(g("location"))
        if en and cam not in cams:
            cams[cam] = en
        cnt = g("count")
        chk, labels = g("ai_check"), g("ai_labels")
        nt = str(g("ai_note") or "")
        if nt.startswith("Check"):
            chk, labels = "CHECK", nt.split(":", 1)[1].strip() if ":" in nt else None
        elif nt.startswith("Verified"):
            chk = "Verified"
        elif nt.startswith("Missed by AI"):
            chk = "Not found by AI"
        rows.append(blank_row(
            images=str(g("images") or "").strip(), camera=cam, date=d,
            start=as_time(g("start")), end=as_time(g("end")),
            common=clean_common(g("common")),
            temp=g("temp") if isinstance(g("temp"), (int, float)) else None,
            direction=g("direction"), count=int(cnt) if isinstance(cnt, (int, float)) else cnt,
            sex=g("sex"), juveniles=g("juveniles"), comment=g("comment"),
            ai_check=chk, ai_labels=labels, first_photo=photo,
        ))
    if "cameras" not in setup:
        setup["cameras"] = {}
        for cam in sorted({r["camera"] for r in rows}):
            ds = [r["date"] for r in rows if r["camera"] == cam]
            en = cams.get(cam) or DEFAULT_CAMERAS.get(cam) or (None, None)
            setup["cameras"][cam] = {"easting": en[0], "northing": en[1], "start": min(ds), "end": max(ds),
                                     "note": "Start/end estimated from first and last detection; edit to actual deployment dates"}
    return rows, setup


def _read_setup(wb):
    import workbook_builder as wbld

    setup = {}
    ws = wb["Setup"]
    setup["day_start"] = as_time(ws[wbld.SET_DAY].value) or DAY_START
    setup["night_start"] = as_time(ws[wbld.SET_NIGHT].value) or NIGHT_START
    cams = {}
    for r in range(wbld.CAM_ROWS[0], wbld.CAM_ROWS[1] + 1):
        cam = ws.cell(r, 2).value
        if isinstance(cam, (int, float)):
            cams[int(cam)] = {"easting": ws.cell(r, 3).value, "northing": ws.cell(r, 4).value,
                              "start": as_date(ws.cell(r, 5).value), "end": as_date(ws.cell(r, 6).value),
                              "note": ws.cell(r, 8).value}
    setup["cameras"] = cams
    seasons = []
    for r in range(wbld.SEASON_ROWS[0], wbld.SEASON_ROWS[1] + 1):
        name, start = ws.cell(r, 10).value, as_date(ws.cell(r, 11).value)
        if name and start:
            seasons.append((name, start))
    setup["seasons"] = seasons
    sp = {}
    for vals in ws.iter_rows(min_row=wbld.SP_FIRST, min_col=wbld.SP_COL, max_col=wbld.SP_COL + 3, values_only=True):
        name, sci, col, div = vals
        if name and sci and re.fullmatch(r"#?[0-9A-Fa-f]{6}", str(col or "")):
            sp[str(name).strip()] = (sci, str(col).lstrip("#").upper(), div or "Y")
    setup["species"] = sp
    if wbld.PAT_SHEET in wb.sheetnames:
        ws = wb[wbld.PAT_SHEET]
        hdr = [ws.cell(wbld.MON_HEAD, c).value for c in range(1, ws.max_column + 1)]
        if "ECCC Temp (°C)" in hdr:
            c = hdr.index("ECCC Temp (°C)") + 1
            eccc = {}
            for r in range(wbld.MON_HEAD + 1, ws.max_row + 1):
                m, v = as_date(ws.cell(r, 2).value), ws.cell(r, c).value
                if m is None:
                    break
                if isinstance(v, (int, float)):
                    eccc[m] = v
            setup["eccc"] = eccc
    return setup


# ---------------------------------------------------------------------------
# Merge new AI rows into existing rows
# ---------------------------------------------------------------------------


def merge_rows(existing, new):
    """Add AI rows for the cameras in `new`.
    - Existing rows for other cameras are untouched.
    - When an AI row matches an existing row (same camera and date, start within 2 min),
      the hand-entered fields carry over (direction, sex, juveniles, comments, count) and
      the existing species is kept; if the AI disagrees on species the row is flagged.
    - Existing rows the AI did not find are kept and marked "Not found by AI",
      so nothing entered by hand is ever lost.
    Returns (rows, number of matched rows)."""
    new_cams = {r["camera"] for r in new}
    out = [r for r in existing if r["camera"] not in new_cams]
    old_same = [r for r in existing if r["camera"] in new_cams]
    used = set()
    matched = 0

    def ts(r):
        return datetime.combine(r["date"], r["start"] or time(0))

    for nrow in new:
        best = None
        for i, o in enumerate(old_same):
            if i in used or o["camera"] != nrow["camera"] or o["date"] != nrow["date"]:
                continue
            gap = abs((ts(nrow) - ts(o)).total_seconds())
            if gap <= 120 and (best is None or gap < best[0]):
                best = (gap, i)
        if best:
            o = old_same[best[1]]
            used.add(best[1])
            matched += 1
            for k in ("direction", "sex", "juveniles", "comment", "count", "temp"):
                if o.get(k) not in (None, "") and not (k == "temp" and nrow.get("temp") is not None):
                    nrow[k] = o[k]
            if o["common"] != nrow["common"]:
                nrow["ai_labels"] = f"linelist had {o['common']}, {(nrow.get('ai_labels') or 'AI saw ' + nrow['common'])}"
                nrow["common"] = o["common"]
                nrow["ai_check"] = "CHECK"
        out.append(nrow)
    for i, o in enumerate(old_same):
        if i not in used:
            o = dict(o)
            o["ai_check"] = "Not found by AI"
            out.append(o)
    return out, matched


def merge_cameras(existing, addax):
    """Coordinates and notes typed in Setup win; deployment dates come from AddaxAI."""
    out = {k: dict(v) for k, v in (existing or {}).items()}
    for cam, a in addax.items():
        b = out.get(cam, {})
        est = "estimated" in str(b.get("note") or "").lower()
        out[cam] = {
            "easting": b.get("easting") or a.get("easting"),
            "northing": b.get("northing") or a.get("northing"),
            "start": a.get("start") or b.get("start"),
            "end": a.get("end") or b.get("end"),
            "note": "Deployment dates from AddaxAI" if (est or not b.get("note")) else b.get("note"),
        }
    return out


def sort_rows(rows):
    return sorted(rows, key=lambda r: (r["camera"] or 0, r["date"], r["start"] or time(0)))


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    from workbook_builder import build_workbook

    ap = argparse.ArgumentParser()
    ap.add_argument("output")
    ap.add_argument("--addax")
    ap.add_argument("--existing")
    ap.add_argument("--photos")
    a = ap.parse_args()
    rows, setup = [], {}
    if a.existing:
        rows, setup = rows_from_workbook(a.existing)
    if a.addax:
        new, cams = rows_from_addax(a.addax, a.photos)
        rows, carried = merge_rows(rows, new)
        setup["cameras"] = merge_cameras(setup.get("cameras"), cams)
        print(f"AI rows: {len(new)}, matched to existing rows: {carried}")
    build_workbook(sort_rows(rows), setup, a.output)
    print(f"Saved {a.output} with {len(rows)} rows")
