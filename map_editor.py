"""
map_editor.py — Interactive GIS Timber Damage Assessment (prototype)
=====================================================================

Replaces the QGIS step: upload a footprint, view it on satellite imagery,
split it into tree-stand chunks, click a chunk to fill in stand attributes,
and export a fully attributed shapefile + running volume totals.

Run standalone to test:
    pip install streamlit streamlit-folium folium geopandas shapely pandas openpyxl
    streamlit run map_editor.py

Integration with avi_app.py:
    This module is self-contained on purpose. Once you're happy with it,
    the cleanest integration is to make this the main page and import your
    fill_template() Word-export function for the final report step.

Expects (optional, same as your current app):
    BOREAL_TDA.xlsx / FOOTHILLS_TDA.xlsx in the same directory.
    If missing, the app still works — volumes just show as 0 with a warning.
"""

import hashlib
import io
import os
import datetime
import math
import re
import tempfile
import threading
import time
import zipfile
from pathlib import Path

import folium
import geopandas as gpd
import pandas as pd
import streamlit as st
from folium.plugins import Draw, MeasureControl
from shapely.geometry import LineString, Point, shape
from shapely.ops import split as shapely_split

from streamlit_folium import st_folium

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

# ---------------------------------------------------------------------------
# Constants (same species logic as avi_app.py)
# ---------------------------------------------------------------------------

SPECIES_NAMES = {
    "Sw": "White spruce", "Sb": "Black spruce", "P": "Pine",
    "Fb": "Balsam fir", "Fd": "Douglas fir", "Lt": "Larch",
    "Aw": "Aspen", "Pb": "Balsam poplar", "Bw": "White birch",
}
SPECIES_CHOICES = [f"{c} ({SPECIES_NAMES[c]})" for c in sorted(SPECIES_NAMES)]
CONIFERS = {"Sw", "Sb", "P", "Fb", "Fd", "Lt"}
DECIDUOUS = {"Aw", "Pb", "Bw"}

EQUAL_AREA_EPSG = 3347   # Canada LCC — area calcs
DISPLAY_EPSG = 4326      # folium works in lon/lat
MIN_CHUNK_HA = 0.0005    # discard split slivers below this

ATTR_DEFAULTS = {
    "crown_density": 70, "avg_height": 0,
    "dom_sp": "Sw", "dom_pct": 70,
    "sec_sp": "", "sec_pct": 30,
    "region": "Boreal", "region_raw": "", "filled": False,
    "avi": "", "c_vol": 0.0, "d_vol": 0.0, "c_load": 0.0, "d_load": 0.0,
    "c_vol_ha": 0.0, "d_vol_ha": 0.0, "p3_code": "", "notes": "", "no_merch": False,
    "src": "",
}


# ---------------------------------------------------------------------------
# TDA table + volume calculation (pure-function rewrite of your global version)
# ---------------------------------------------------------------------------

@st.cache_data
def load_tda(region: str):
    path = Path(__file__).resolve().parent / f"{region.upper()}_TDA.xlsx"
    if not path.exists():
        return None
    return pd.read_excel(path)


def _density_class(d):
    return "AB" if 6 <= d <= 50 else "CD"


def _height_bin(h):
    if h <= 4:
        return "0-4"
    if h <= 8:
        return "5-8"
    if h <= 10:
        return "9-10"
    if h <= 25:
        return str(h)
    if h <= 28:
        return "26-28"
    return "29+"


def _structure_group(dom_sp, dom_pct, sec_sp, sec_pct):
    t_dec = (dom_pct if dom_sp in DECIDUOUS else 0) + (sec_pct if sec_sp in DECIDUOUS else 0)
    t_con = (dom_pct if dom_sp in CONIFERS else 0) + (sec_pct if sec_sp in CONIFERS else 0)
    if t_dec >= 70:
        return "D"
    if t_con >= 70:
        if dom_sp == "Sw":
            return "C-Sw"
        if dom_sp == "P":
            return "C-P"
        if dom_sp == "Sb":
            return "C-Sb"
        return "C-Sw"  # Fb/Fd/Lt fall back to conifer-dominant table
    if t_con > 30 and t_dec < 70:
        return "MX-P" if dom_sp == "P" else "MX-Sx"
    return None


def build_avi_code(crown_density, avg_height, dom_sp, dom_pct, sec_sp, sec_pct, is_merch=True):
    code = "m" if is_merch else ""
    if 6 <= crown_density <= 30:
        code += "A"
    elif 31 <= crown_density <= 50:
        code += "B"
    elif 51 <= crown_density <= 70:
        code += "C"
    elif 71 <= crown_density <= 100:
        code += "D"
    code += str(avg_height) + dom_sp + str(dom_pct // 10)
    if dom_pct < 100 and sec_sp:
        code += sec_sp + str(sec_pct // 10)
    return code


def calc_volumes(crown_density, avg_height, dom_sp, dom_pct, sec_sp, sec_pct, area_ha, region):
    """Pure function version of calculate_avi_and_volumes(). Returns a dict."""
    out = {
        "avi": build_avi_code(crown_density, avg_height, dom_sp, dom_pct, sec_sp, sec_pct),
        "c_vol": 0.0, "d_vol": 0.0, "c_load": 0.0, "d_load": 0.0,
        "c_vol_ha": None, "d_vol_ha": 0.0, "group": None, "tda_total": 0,
        "warning": "",
    }
    df = load_tda(region)
    if df is None:
        out["warning"] = f"{region.upper()}_TDA.xlsx not found — volumes set to 0."
        return out
    try:
        key = f"{_height_bin(avg_height)} ({_density_class(crown_density)})"
        row = df[df["Height_and_Density"].str.strip() == key]
        group = _structure_group(dom_sp, dom_pct, sec_sp, sec_pct)
        valid = {"D", "MX-P", "MX-Sx", "C-Sw", "C-P", "C-Sb"}
        col = f"Total ({group})" if group in valid else "Total (D)"
        total = row[col].values[0] if (not row.empty and col in df.columns) else 0
        out["group"], out["tda_total"] = group, total

        if dom_pct == 100:
            c_vol_ha = total if dom_sp in CONIFERS else None
            d_vol_ha = total if dom_sp in DECIDUOUS else 0
        else:
            c_pct = (dom_pct if dom_sp in CONIFERS else 0) + (sec_pct if sec_sp in CONIFERS else 0)
            d_pct = (dom_pct if dom_sp in DECIDUOUS else 0) + (sec_pct if sec_sp in DECIDUOUS else 0)
            c_vol_ha = round((c_pct / 100) * total, 1) if c_pct > 0 else None
            d_vol_ha = round((d_pct / 100) * total, 1) if d_pct > 0 else 0

        out["c_vol_ha"], out["d_vol_ha"] = c_vol_ha, d_vol_ha
        out["c_vol"] = round(c_vol_ha * area_ha, 5) if c_vol_ha is not None else 0.0
        out["d_vol"] = round(d_vol_ha * area_ha, 5) if d_vol_ha is not None else 0.0
        out["c_load"] = round(out["c_vol"] / 40, 5)
        out["d_load"] = round(out["d_vol"] / 40, 5)
    except Exception as e:  # bad TDA table structure etc.
        out["warning"] = f"TDA table error: {e}"
    return out


# ---------------------------------------------------------------------------
# Geometry helpers
# ---------------------------------------------------------------------------

def _clean(gdf):
    gdf = gdf[gdf.geometry.notna()]
    gdf = gdf[~gdf.geometry.is_empty].copy()
    if gdf.empty:
        return gdf
    try:
        gdf["geometry"] = gdf.geometry.make_valid()
    except Exception:
        gdf["geometry"] = gdf.geometry.buffer(0)
    return gdf[~gdf.geometry.is_empty]


def _union(gs):
    try:
        return gs.union_all()
    except AttributeError:
        return gs.unary_union


def geom_area_ha(geom, crs=DISPLAY_EPSG):
    """Equal-area hectares for a single geometry."""
    s = gpd.GeoSeries([geom], crs=crs).to_crs(epsg=EQUAL_AREA_EPSG)
    return round(float(s.area.iloc[0]) / 10000, 4)


FOOTPRINT_TYPES = ["zip", "kmz", "kml", "gpx"]
CLOSE_GAP_M = 30   # a line whose ends are this close is treated as a closed boundary


def _polys_from_file(path, layers=None):
    """Polygons from a KML or GPX file (all folders/tracks). Lines that come back
    to their start (a walked or traced boundary) are closed into polygons."""
    import pyogrio
    import shapely
    from shapely.geometry import Polygon
    names = layers or [str(n) for n, _ in pyogrio.list_layers(str(path))]
    polys = []
    for n in names:
        try:
            df = pyogrio.read_dataframe(str(path), layer=n)
        except Exception:
            continue
        if df is None or df.empty or df.geometry is None:
            continue
        for g in df.geometry:
            if g is None or g.is_empty:
                continue
            g = shapely.force_2d(g)
            for part in getattr(g, "geoms", [g]):
                if part.geom_type == "Polygon":
                    polys.append(part)
                elif part.geom_type in ("LineString", "LinearRing") and len(part.coords) >= 4:
                    a, b = part.coords[0], part.coords[-1]
                    gap = gpd.GeoSeries([shapely.geometry.Point(a), shapely.geometry.Point(b)],
                                        crs=4326).to_crs(EQUAL_AREA_EPSG)
                    if gap.iloc[0].distance(gap.iloc[1]) <= CLOSE_GAP_M:
                        polys.append(Polygon(list(part.coords) + [a]))
    if not polys:
        return gpd.GeoDataFrame(geometry=[], crs=4326)
    return gpd.GeoDataFrame(geometry=polys, crs=4326)


def load_footprint_from_zip(uploaded_file):
    """Read the footprint (zipped shapefile, KMZ/KML or GPX), dissolve to one
    footprint, return in EPSG:4326."""
    tmp = Path(tempfile.mkdtemp(prefix="fp_"))
    zpath = tmp / uploaded_file.name
    zpath.write_bytes(uploaded_file.getbuffer())
    ext = zpath.suffix.lower()
    if ext == ".gpx":
        gdf = _polys_from_file(zpath, ["tracks", "routes"])
        if gdf.empty:
            raise ValueError("No closed track or route in the GPX. Walk or draw the "
                             "boundary so it ends back where it started.")
    elif ext == ".kml":
        gdf = _polys_from_file(zpath)
    elif ext in (".kmz", ".zip"):
        if not zipfile.is_zipfile(zpath):
            raise ValueError("Uploaded file is not a readable zip.")
        with zipfile.ZipFile(zpath) as z:
            z.extractall(tmp)
        shps = sorted(tmp.rglob("*.shp"))
        kmls = sorted(tmp.rglob("*.kml"))
        if shps:
            gdf = gpd.read_file(shps[0])
            if gdf.crs is None:
                raise ValueError("Shapefile has no CRS (.prj missing).")
        elif kmls:
            gdf = pd.concat([_polys_from_file(k) for k in kmls], ignore_index=True)
            gdf = gpd.GeoDataFrame(gdf, geometry="geometry", crs=4326)
        else:
            raise ValueError("No .shp or .kml found inside the file.")
    else:
        raise ValueError("Use a zipped shapefile, KMZ, KML or GPX.")
    if gdf.empty:
        raise ValueError("No footprint polygon found in the file.")
    gdf = _clean(gdf.explode(ignore_index=True))
    gdf = gdf[gdf.geometry.geom_type.isin(["Polygon", "MultiPolygon"])]
    if gdf.empty:
        raise ValueError("No valid polygon geometry after cleaning.")
    footprint = _union(gdf.geometry)
    # Snap-merge: buffer out/in by 0.5 m (in equal-area CRS) so adjacent
    # polygons with tiny gaps dissolve into ONE clean shape — no zigzag
    # internal lines left over from the original feature boundaries.
    eq = gpd.GeoSeries([footprint], crs=gdf.crs).to_crs(epsg=EQUAL_AREA_EPSG)
    merged = eq.buffer(0.5).buffer(-0.5)
    merged = merged.make_valid() if hasattr(merged, "make_valid") else merged.buffer(0)
    return gpd.GeoDataFrame(geometry=merged, crs=f"EPSG:{EQUAL_AREA_EPSG}").to_crs(epsg=DISPLAY_EPSG)


def new_chunks_gdf(geoms):
    """Build a fresh chunks GeoDataFrame (partition of the footprint)."""
    rows = []
    for i, g in enumerate(geoms, start=1):
        row = {"chunk_id": i, "area_ha": geom_area_ha(g), **ATTR_DEFAULTS}
        rows.append(row)
    gdf = gpd.GeoDataFrame(rows, geometry=list(geoms), crs=DISPLAY_EPSG)
    return gdf


def _renumber(gdf):
    gdf = gdf.reset_index(drop=True)
    gdf["chunk_id"] = range(1, len(gdf) + 1)
    return gdf


def apply_cut_line(chunks, line):
    """Split every chunk crossed by the line. Attributes are inherited by pieces."""
    new_rows, new_geoms = [], []
    for _, row in chunks.iterrows():
        geom = row.geometry
        if not line.intersects(geom):
            new_rows.append(row.drop(labels="geometry").to_dict())
            new_geoms.append(geom)
            continue
        try:
            pieces = [g for g in shapely_split(geom, line).geoms
                      if g.geom_type in ("Polygon", "MultiPolygon")]
        except Exception:
            pieces = [geom]
        if len(pieces) <= 1:
            new_rows.append(row.drop(labels="geometry").to_dict())
            new_geoms.append(geom)
            continue
        for p in pieces:
            ha = geom_area_ha(p)
            if ha < MIN_CHUNK_HA:
                continue
            d = row.drop(labels="geometry").to_dict()
            d["area_ha"] = ha
            d["filled"] = False  # geometry changed → needs review
            new_rows.append(d)
            new_geoms.append(p)
    return _renumber(gpd.GeoDataFrame(new_rows, geometry=new_geoms, crs=DISPLAY_EPSG))


def _carry_attributes(new, old):
    """Give rebuilt stands the data of the old stand they came from. If a stand
    is still one piece (its boundary was just moved), it keeps everything and
    its volumes are rescaled to the new area. If it was split into several
    pieces, they keep its values but are marked as not filled, to review."""
    if old is None or old.empty:
        return new
    new = new.copy()
    best_old = {}
    for i, row in new.iterrows():
        best, best_a = None, 0.0
        for j, orow in old.iterrows():
            try:
                a = row.geometry.intersection(orow.geometry).area
            except Exception:
                a = 0.0
            if a > best_a:
                best, best_a = j, a
        best_old[i] = best
    pieces = {}
    for i, j in best_old.items():
        if j is not None:
            pieces[j] = pieces.get(j, 0) + 1
    for i, j in best_old.items():
        if j is None:
            continue
        o = old.loc[j]
        for c in ATTR_DEFAULTS:
            if c in o.index:
                new.at[i, c] = o[c]
        if pieces[j] > 1:
            new.at[i, "filled"] = False
        elif bool(o["filled"]) and not bool(o.get("no_merch", False)):
            area = float(new.at[i, "area_ha"])
            cv = round(float(o["c_vol_ha"] or 0) * area, 5)
            dv = round(float(o["d_vol_ha"] or 0) * area, 5)
            new.at[i, "c_vol"], new.at[i, "d_vol"] = cv, dv
            new.at[i, "c_load"], new.at[i, "d_load"] = round(cv / 40, 5), round(dv / 40, 5)
    return new


def apply_merges(ch, merges):
    """Each merge is a list of points, one inside each stand that was merged.
    Re-join whichever stands now contain those points."""
    for pts in merges or []:
        idxs = []
        for x, y in pts:
            hit = ch.index[ch.geometry.intersects(Point(x, y).buffer(1e-9))]
            for h in hit[:1]:
                if h not in idxs:
                    idxs.append(h)
        if len(idxs) < 2:
            continue
        keep = idxs[0]
        geom = _union(ch.loc[idxs].geometry)
        ch.at[keep, "geometry"] = geom
        ch.at[keep, "area_ha"] = geom_area_ha(geom)
        ch = ch.drop(index=idxs[1:])
    return _renumber(ch)


def rebuild_stands(footprint_geom, lines, old_chunks, merges=None, base=None):
    """Stands = footprint (or the history-based starting stands) split by every
    cut line (in drawing order), then merges re-applied, then each stand's
    details carried over."""
    ch = base.copy() if base is not None else new_chunks_gdf([footprint_geom])
    for ln in lines:
        ch = apply_cut_line(ch, ln)
    ch = apply_merges(ch, merges)
    return _carry_attributes(ch, old_chunks)


def apply_drawn_polygon(chunks, poly):
    """Carve a drawn polygon out of existing chunks: each intersected chunk
    becomes (chunk ∩ poly) + (chunk − poly). Keeps the partition intact."""
    new_rows, new_geoms = [], []
    for _, row in chunks.iterrows():
        geom = row.geometry
        inter = geom.intersection(poly)
        if inter.is_empty or geom_area_ha(inter) < MIN_CHUNK_HA:
            new_rows.append(row.drop(labels="geometry").to_dict())
            new_geoms.append(geom)
            continue
        remainder = geom.difference(poly)
        for part in (inter, remainder):
            if part.is_empty:
                continue
            ha = geom_area_ha(part)
            if ha < MIN_CHUNK_HA:
                continue
            d = row.drop(labels="geometry").to_dict()
            d["area_ha"] = ha
            d["filled"] = False
            new_rows.append(d)
            new_geoms.append(part)
    return _renumber(gpd.GeoDataFrame(new_rows, geometry=new_geoms, crs=DISPLAY_EPSG))


# ---------------------------------------------------------------------------
# ATS + Natural Regions layers (same files as avi_app.py)
#   ATS_QRT.zip  (contains .gpkg or .shp)  — app folder or ATS/ subfolder
#   Regions/     (Natural Regions shapefile)
# ---------------------------------------------------------------------------

APP_DIR = Path(__file__).resolve().parent


@st.cache_resource(show_spinner="Loading ATS layer (first run only, big file)…")
def load_ats_layer():
    candidates = [APP_DIR / "ATS_QRT.zip", APP_DIR / "ATS" / "ATS_QRT.zip"]
    zpath = next((c for c in candidates if c.exists()), None)
    if zpath is None or not zipfile.is_zipfile(zpath):
        return None
    ext = Path(tempfile.mkdtemp(prefix="ats_"))
    with zipfile.ZipFile(zpath) as z:
        z.extractall(ext)
    files = sorted(ext.rglob("*.gpkg")) or sorted(ext.rglob("*.shp"))
    if not files:
        return None
    try:
        return gpd.read_file(files[0])
    except Exception:
        return None


@st.cache_resource(show_spinner=False)
def load_regions_layer():
    folder = APP_DIR / "Regions"
    if not folder.exists():
        return None
    shps = sorted(folder.glob("*.shp"))
    if not shps:
        return None
    try:
        return gpd.read_file(shps[0])
    except Exception:
        return None


def _find_field(gdf, names):
    low = {c.lower(): c for c in gdf.columns}
    for n in names:
        if n.lower() in low:
            return low[n.lower()]
    return None


def _num(v, w):
    if v is None or str(v).strip() == "" or (isinstance(v, float) and pd.isna(v)):
        return ""
    m = re.search(r"\d+", str(v))
    return m.group(0).zfill(w) if m else str(v).strip()


def _ats_label(row, f):
    sec = _num(row.get(f["sec"], ""), 2) if f["sec"] else ""
    twp = _num(row.get(f["twp"], ""), 3) if f["twp"] else ""
    rge = _num(row.get(f["rge"], ""), 2) if f["rge"] else ""
    mer = str(row.get(f["m"], "") or "").strip().upper().replace(" ", "") if f["m"] else ""
    if mer and not mer.startswith("W"):
        mm = re.search(r"\d+", mer)
        mer = f"W{mm.group(0)}" if mm else mer
    qs = str(row.get(f["qs"], "") or "").strip().upper() if f["qs"] else ""
    if qs in {"NAN", "NONE", "NULL", "0", "-"}:
        qs = ""
    if sec and twp and rge and mer:
        return f"{qs + '-' if qs else ''}{sec}-{twp}-{rge}-{mer}"
    if f["label"] and str(row.get(f["label"], "") or "").strip():
        return str(row.get(f["label"])).strip()
    return ""


def ats_query(geom_4326, ats):
    """Returns (sorted list of ATS labels intersected, display subset in 4326)."""
    if ats is None or ats.crs is None:
        return [], None
    g = gpd.GeoSeries([geom_4326], crs=DISPLAY_EPSG).to_crs(ats.crs).iloc[0]
    try:
        idx = ats.sindex.query(g, predicate="intersects")
        cand = ats.iloc[idx].copy()
    except Exception:
        cand = ats[ats.geometry.intersects(g)].copy()
    if cand.empty:
        return [], None
    f = {
        "qs": _find_field(cand, ["QS", "QTR", "QUARTER", "QUARTERSEC"]),
        "sec": _find_field(cand, ["SEC", "SECTION"]),
        "twp": _find_field(cand, ["TWP", "TOWNSHIP"]),
        "rge": _find_field(cand, ["RGE", "RANGE"]),
        "m": _find_field(cand, ["M", "MER", "MERIDIAN"]),
        "label": _find_field(cand, ["Label", "LABEL", "ATS", "ATS_LABEL"]),
    }
    labels, keep = [], []
    for i, row in cand.iterrows():
        try:
            if not row.geometry.intersects(g):
                continue
        except Exception:
            continue
        lab = _ats_label(row, f)
        if lab:
            labels.append(lab)
            keep.append(i)
    if not labels:
        return [], None
    subset = cand.loc[keep].copy()
    subset["ats_label"] = labels
    subset = subset[["ats_label", "geometry"]].to_crs(epsg=DISPLAY_EPSG)
    return sorted(set(labels)), subset


def detect_region(geom_4326, regions):
    """Dominant natural region for ONE geometry (largest overlap wins when it
    spans more than one). Returns (tda_region '' if outside Boreal/Foothills,
    raw NRNAME)."""
    if regions is None or regions.crs is None:
        return "", ""
    nr = _find_field(regions, ["NRNAME", "Natural_Region", "NAT_REGION", "REGION"])
    if nr is None:
        return "", ""
    g = gpd.GeoSeries([geom_4326], crs=DISPLAY_EPSG).to_crs(regions.crs).iloc[0]
    cand = regions[regions.geometry.intersects(g)]
    if cand.empty:
        return "", ""
    g_eq = gpd.GeoSeries([geom_4326], crs=DISPLAY_EPSG).to_crs(epsg=EQUAL_AREA_EPSG).iloc[0]
    cand_eq = cand.to_crs(epsg=EQUAL_AREA_EPSG)
    areas = {}
    for i, row in cand_eq.iterrows():
        try:
            a = row.geometry.intersection(g_eq).area
        except Exception:
            a = 0
        name = str(cand.loc[i, nr]).strip()
        areas[name] = areas.get(name, 0) + a
    raw = max(areas, key=areas.get)
    low = raw.lower()
    tda = "Boreal" if "boreal" in low else ("Foothills" if "foothill" in low else "")
    return tda, raw


def assign_regions(chunks, regions=None):
    """Auto-detect the natural region of every stand; dropdown defaults follow."""
    if regions is None:
        regions = load_regions_layer()
    if regions is None or chunks is None or chunks.empty:
        return chunks
    for i, row in chunks.iterrows():
        tda, raw = detect_region(row.geometry, regions)
        chunks.loc[i, "region_raw"] = raw
        if tda:
            chunks.loc[i, "region"] = tda
    return chunks


# ---------------------------------------------------------------------------
# Sun position + tree height from shadows (same NOAA maths sunearthtools uses)
# ---------------------------------------------------------------------------

def _sun_core(dt_utc):
    """Declination and equation of time (minutes) for a UTC datetime."""
    r = math.radians
    ts = dt_utc.replace(tzinfo=datetime.timezone.utc).timestamp()
    jc = (ts / 86400.0 + 2440587.5 - 2451545.0) / 36525.0
    L0 = (280.46646 + jc * (36000.76983 + jc * 0.0003032)) % 360
    M = 357.52911 + jc * (35999.05029 - 0.0001537 * jc)
    e = 0.016708634 - jc * (0.000042037 + 0.0000001267 * jc)
    C = (math.sin(r(M)) * (1.914602 - jc * (0.004817 + 0.000014 * jc))
         + math.sin(r(2 * M)) * (0.019993 - 0.000101 * jc) + math.sin(r(3 * M)) * 0.000289)
    omega = 125.04 - 1934.136 * jc
    app_long = L0 + C - 0.00569 - 0.00478 * math.sin(r(omega))
    obliq = (23 + (26 + (21.448 - jc * (46.815 + jc * (0.00059 - jc * 0.001813))) / 60) / 60
             + 0.00256 * math.cos(r(omega)))
    decl = math.degrees(math.asin(math.sin(r(obliq)) * math.sin(r(app_long))))
    y = math.tan(r(obliq / 2)) ** 2
    eq_time = 4 * math.degrees(y * math.sin(2 * r(L0)) - 2 * e * math.sin(r(M))
                               + 4 * e * y * math.sin(r(M)) * math.cos(2 * r(L0))
                               - 0.5 * y * y * math.sin(4 * r(L0))
                               - 1.25 * e * e * math.sin(2 * r(M)))
    return decl, eq_time


def sun_position(lat, lon, dt_utc):
    """Sun elevation (deg, refraction corrected) and azimuth (deg from north)."""
    r = math.radians
    decl, eq_time = _sun_core(dt_utc)
    minutes = dt_utc.hour * 60 + dt_utc.minute + dt_utc.second / 60
    tst = (minutes + eq_time + 4 * lon) % 1440
    ha = tst / 4 - 180
    cz = (math.sin(r(lat)) * math.sin(r(decl))
          + math.cos(r(lat)) * math.cos(r(decl)) * math.cos(r(ha)))
    zen = math.degrees(math.acos(max(-1.0, min(1.0, cz))))
    elev = 90 - zen
    if elev > 85:
        refr = 0.0
    elif elev > 5:
        t = math.tan(r(elev))
        refr = 58.1 / t - 0.07 / t ** 3 + 0.000086 / t ** 5
    elif elev > -0.575:
        refr = 1735 + elev * (-518.2 + elev * (103.4 + elev * (-12.79 + elev * 0.711)))
    else:
        refr = -20.772 / math.tan(r(elev))
    elev += refr / 3600
    den = math.cos(r(lat)) * math.sin(r(zen))
    if abs(den) < 1e-9:
        az = 180.0
    else:
        a = math.degrees(math.acos(max(-1.0, min(1.0, (math.sin(r(lat)) * math.cos(r(zen))
                                                        - math.sin(r(decl))) / den))))
        az = (a + 180) % 360 if ha > 0 else (540 - a) % 360
    return elev, az


def alberta_utc_offset(d):
    """Alberta clock offset from UTC: -6 in summer (MDT), -7 in winter (MST)."""
    def nth_sunday(y, m, n):
        first = datetime.date(y, m, 1)
        return first + datetime.timedelta(days=(6 - first.weekday()) % 7 + 7 * (n - 1))
    return -6 if nth_sunday(d.year, 3, 2) <= d < nth_sunday(d.year, 11, 1) else -7


def local_to_utc(d, t):
    """Alberta clock date + time -> naive UTC datetime."""
    return datetime.datetime.combine(d, t) - datetime.timedelta(hours=alberta_utc_offset(d))


def solar_time_to_utc(d, lon, solar_minutes=630):
    """UTC datetime when local sun time is solar_minutes (630 = 10:30, the
    usual pass time for high-resolution imaging satellites)."""
    utc = solar_minutes - 4 * lon
    for _ in range(2):
        dt = datetime.datetime.combine(d, datetime.time()) + datetime.timedelta(minutes=utc)
        _, eq = _sun_core(dt)
        utc = solar_minutes - eq - 4 * lon
    return datetime.datetime.combine(d, datetime.time()) + datetime.timedelta(minutes=utc)


def time_from_shadow(lat, lon, d, shadow_az):
    """When was the sun opposite this shadow on date d? Returns
    (utc_datetime, elevation, azimuth) or None if no daylight time fits."""
    target = (shadow_az + 180) % 360
    noon = solar_time_to_utc(d, lon, 720)

    def diff(t):
        el, az = sun_position(lat, lon, t)
        return abs((az - target + 180) % 360 - 180), el, az

    best = None
    for k in range(-540, 541, 3):
        t = noon + datetime.timedelta(minutes=k)
        dv, el, az = diff(t)
        if el > 1 and (best is None or dv < best[0]):
            best = (dv, t)
    if best is None or best[0] > 8:
        return None
    t = best[1]
    for step in (60, 15, 3):  # refine to a few seconds
        cands = [t + datetime.timedelta(seconds=s) for s in range(-6 * step, 6 * step + 1, step)]
        t = min(cands, key=lambda c: diff(c)[0])
    _, el, az = diff(t)
    return t, el, az


def circular_mean(degs):
    s = sum(math.sin(math.radians(a)) for a in degs)
    c = sum(math.cos(math.radians(a)) for a in degs)
    return math.degrees(math.atan2(s, c)) % 360


def compass(deg):
    pts = ["N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
           "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"]
    return pts[int((deg % 360) / 22.5 + 0.5) % 16]


def _parse_esri_date(attrs):
    for k, v in attrs.items():
        if "date" not in k.lower() or v in (None, "", "Null"):
            continue
        s = str(v).strip()
        try:
            if re.fullmatch(r"\d{8}", s):
                return datetime.date(int(s[:4]), int(s[4:6]), int(s[6:]))
            if re.fullmatch(r"\d{11,13}", s):
                return datetime.datetime.utcfromtimestamp(int(s) / 1000).date()
            for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y"):
                try:
                    return datetime.datetime.strptime(s.split(" ")[0], fmt).date()
                except ValueError:
                    pass
        except Exception:
            continue
    return None


def maxar_wms_layer():
    """The Maxar WMS entry from layers.json, if there is one."""
    for lyr in load_custom_layers():
        if lyr.get("type") == "wms" and "maxar" in (lyr["name"] + lyr["url"]).lower():
            return lyr
    return None


def _dates_in_text(text):
    """Pull the capture date out of a feature-info reply. Capture-type fields
    (acquisition / collection / image date) win; publish or update dates are
    ignored."""
    strong = ("acqui", "acq_", "acqdate", "collect", "capture", "taken", "image_date",
              "imagedate", "img_date", "src_date", "sensing")
    skip = ("publish", "update", "modif", "creat", "load", "insert", "process",
            "expir", "edit", "ingest", "deliver")
    pats = [(r"((?:19|20)\d{2})-(\d{2})-(\d{2})", (1, 2, 3)),
            (r"((?:19|20)\d{2})/(\d{2})/(\d{2})", (1, 2, 3)),
            (r"\b((?:19|20)\d{2})(\d{2})(\d{2})\b", (1, 2, 3)),
            (r"\b(\d{1,2})/(\d{1,2})/((?:19|20)\d{2})\b", (3, 1, 2))]
    ranked = {0: [], 1: [], 2: []}   # 0 = capture field, 1 = generic date, 2 = unlabelled
    chunks = re.split(r"[\n,{}]|</tr>", text)
    for chunk in chunks:
        low = chunk.lower()
        if any(s in low for s in skip) and not any(s in low for s in strong):
            continue
        rank = 0 if any(s in low for s in strong) else (1 if "date" in low else 2)
        for pat, (yi, mi, di) in pats:
            for m in re.finditer(pat, chunk):
                try:
                    d = datetime.date(int(m.group(yi)), int(m.group(mi)), int(m.group(di)))
                except ValueError:
                    continue
                if datetime.date(1999, 1, 1) <= d <= datetime.date.today():
                    ranked[rank].append(d)
    for rank in (0, 1, 2):
        if ranked[rank]:
            return max(ranked[rank])
    return None


@st.cache_data(ttl=86400, show_spinner=False)
def maxar_imagery_date(lat, lon):
    """Look for a queryable date / footprint layer in the Maxar WMS and ask it
    for the capture date at this point. Returns {'date', 'layer'} or None."""
    import urllib.parse
    import urllib.request
    import xml.etree.ElementTree as ET
    lyr = maxar_wms_layer()
    if lyr is None:
        return None
    base = lyr["url"]
    sep = "&" if "?" in base else "?"

    def get(params):
        req = urllib.request.Request(base + sep + urllib.parse.urlencode(params),
                                     headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=20) as resp:
            return resp.read().decode("utf-8", "ignore")

    try:
        cap = ET.fromstring(get({"SERVICE": "WMS", "REQUEST": "GetCapabilities",
                                 "VERSION": "1.1.1"}))
    except Exception:
        return None
    layers = []
    for el in cap.iter():
        if not el.tag.endswith("Layer") or el.get("queryable") not in ("1", "true"):
            continue
        name = next((c.text for c in el if c.tag.endswith("Name")), None)
        title = next((c.text for c in el if c.tag.endswith("Title")), "") or ""
        if name:
            layers.append((name, title))
    keys = ("meta", "footprint", "seam", "date", "acqui", "collect", "strip", "catalog", "index")
    ranked = sorted(layers, key=lambda nt: (
        not any(k in (nt[0] + nt[1]).lower() for k in keys),
        "recent" not in (nt[0] + nt[1]).lower()))
    ranked = [nt for nt in ranked if nt[0] != lyr["layers"]] + [(lyr["layers"], "")]
    d = 0.0005
    for name, _ in ranked[:6]:
        for fmt in ("application/json", "text/plain", "text/html"):
            try:
                txt = get({"SERVICE": "WMS", "VERSION": "1.1.1", "REQUEST": "GetFeatureInfo",
                           "LAYERS": name, "QUERY_LAYERS": name, "STYLES": "",
                           "SRS": "EPSG:4326", "BBOX": f"{lon - d},{lat - d},{lon + d},{lat + d}",
                           "WIDTH": "101", "HEIGHT": "101", "X": "50", "Y": "50",
                           "INFO_FORMAT": fmt, "FEATURE_COUNT": "10"})
            except Exception:
                continue
            found = _dates_in_text(txt)
            if found:
                return {"date": found.isoformat(), "layer": name}
    return None


@st.cache_data(ttl=86400, show_spinner=False)
def sentinel_wms_layer():
    """The Sentinel-2 (Copernicus) WMS entry from layers.json, if there is one."""
    for lyr in load_custom_layers():
        if lyr.get("type") == "wms" and ("sentinel" in lyr["name"].lower()
                                         or "copernicus" in lyr["url"].lower()):
            return lyr
    return None


@st.cache_data(ttl=3 * 3600, show_spinner=False)
def sentinel_imagery_date(lat, lon):
    """Date of the newest Sentinel-2 image the map is showing at this point
    (same cloud limit and date window as the layer). {'date', 'cloud'} or None."""
    import json
    import urllib.parse
    import urllib.request
    lyr = sentinel_wms_layer()
    if lyr is None:
        return None
    url = lyr["url"].split("?")[0].replace("/ogc/wms/", "/ogc/wfs/")
    prm = {k.upper(): v for k, v in lyr.get("params", {}).items()}
    d = 0.002
    q = {"SERVICE": "WFS", "REQUEST": "GetFeature", "TYPENAMES": "DSS2",
         "BBOX": f"{lat - d},{lon - d},{lat + d},{lon + d}", "SRSNAME": "EPSG:4326",
         "OUTPUTFORMAT": "application/json", "MAXFEATURES": "100"}
    if prm.get("TIME"):
        a, _, b = str(prm["TIME"]).partition("/")
        q["TIME"] = f"{a}T00:00:00Z/{(b or a)}T23:59:59Z"
    if prm.get("MAXCC") not in (None, ""):
        q["MAXCC"] = str(prm["MAXCC"])
    try:
        req = urllib.request.Request(url + "?" + urllib.parse.urlencode(q),
                                     headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            text = resp.read().decode("utf-8", "replace")
    except Exception:
        return None
    best = None
    try:
        for f in json.loads(text).get("features", []):
            pr = f.get("properties", {}) or {}
            ds = str(pr.get("date") or "")[:10]
            try:
                dt = datetime.date.fromisoformat(ds)
            except ValueError:
                continue
            cc = pr.get("cloudCoverPercentage")
            if best is None or dt > best[0]:
                best = (dt, cc)
    except Exception:
        found = _dates_in_text(text)
        if found:
            best = (max(found), None)
    if best is None:
        return None
    return {"date": best[0].isoformat(), "cloud": best[1]}


def esri_imagery_date(lat, lon):
    """Capture date of the Esri World Imagery at a point (finest source wins).
    Returns {'date', 'res', 'source'} or None if it can't be reached."""
    import json
    import urllib.parse
    import urllib.request
    d = 0.0005
    params = {"geometry": f"{lon},{lat}", "geometryType": "esriGeometryPoint",
              "sr": "4326", "layers": "all", "tolerance": "1",
              "mapExtent": f"{lon - d},{lat - d},{lon + d},{lat + d}",
              "imageDisplay": "256,256,96", "returnGeometry": "false", "f": "json"}
    url = ("https://services.arcgisonline.com/arcgis/rest/services/World_Imagery/"
           "MapServer/identify?" + urllib.parse.urlencode(params))
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None
    best = None
    for res in data.get("results", []):
        a = res.get("attributes", {}) or {}
        dt = _parse_esri_date(a)
        if not dt:
            continue
        rv = next((v for k, v in a.items() if "res" in k.lower() and "desc" not in k.lower()), None)
        try:
            rsl = float(rv)
        except Exception:
            rsl = 999.0
        src = next((str(v) for k, v in a.items()
                    if k.upper() in ("SRC_DESC", "NICE_DESC", "SOURCE")), "")
        if best is None or rsl < best["res"]:
            best = {"date": dt.isoformat(), "res": rsl, "source": src}
    return best


# ---------------------------------------------------------------------------
# Historical imagery (Esri World Imagery Wayback), like Google Earth's history
# slider. Only the captures that are really different at this site are kept,
# each labelled with its capture date. Worked out once per site, in the
# background while the project loads.
# ---------------------------------------------------------------------------

WAYBACK_CONFIG = ("https://s3-us-west-2.amazonaws.com/config.maptiles.arcgis.com/"
                  "waybackconfig.json")
WAYBACK_TILEMAP = ("https://wayback.maptiles.arcgis.com/arcgis/rest/services/World_Imagery/"
                   "MapServer/tilemap/{rel}/{z}/{y}/{x}")
WAYBACK_TILE = ("https://wayback.maptiles.arcgis.com/arcgis/rest/services/World_Imagery/WMTS/"
                "1.0.0/default028mm/MapServer/tile/{rel}/{{z}}/{{y}}/{{x}}?blankTile=false")
ESRI_TILEMAP = ("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/"
                "MapServer/tilemap/{z}/{y}/{x}/1/1?f=json")
WAYBACK_MAX = 40

_WB = getattr(st, "_tda_wayback", None)
if _WB is None:
    _WB = {"sites": {}, "threads": {}, "lock": threading.Lock()}
    st._tda_wayback = _WB


def _get_json(url, timeout=12):
    import json
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def _tile_xy(lat, lon, z):
    n = 2 ** z
    lr = math.radians(lat)
    x = int((lon + 180.0) / 360.0 * n)
    y = int((1 - math.log(math.tan(lr) + 1 / math.cos(lr)) / math.pi) / 2 * n)
    return x, y


def _tm_has_data(j):
    d = (j or {}).get("data")
    return bool(d) and d[0] not in (0, None)


def _wayback_releases():
    """Every Wayback release, newest first: [{rel, rel_date, meta}]."""
    out = []
    for k, v in _get_json(WAYBACK_CONFIG, 20).items():
        try:
            rel = int(k)
        except ValueError:
            continue
        m = re.search(r"(\d{4}-\d{2}-\d{2})\)?\s*$", str(v.get("itemTitle", "")))
        out.append({"rel": rel, "rel_date": m.group(1) if m else "",
                    "meta": str(v.get("metadataLayerUrl", "")).rstrip("/")})
    out.sort(key=lambda r: (r["rel_date"], r["rel"]), reverse=True)
    return out


def _wayback_distinct(rels, lat, lon, z=16):
    """Walk back through the releases, keeping only ones with new imagery here."""
    x, y = _tile_xy(lat, lon, z)
    idx = {r["rel"]: i for i, r in enumerate(rels)}
    keep, i, fails = [], 0, 0
    while i < len(rels) and len(keep) < WAYBACK_MAX:
        try:
            j = _get_json(WAYBACK_TILEMAP.format(rel=rels[i]["rel"], z=z, y=y, x=x))
            fails = 0
        except Exception:
            fails += 1
            if fails >= 3:
                break
            i += 1
            continue
        if not _tm_has_data(j):
            break
        sel = (j.get("select") or [rels[i]["rel"]])[0]
        k = idx.get(sel, i)
        keep.append(dict(rels[k]))
        i = max(k, i) + 1
    return keep


def _wayback_capture_date(meta, lat, lon, z):
    """Capture date of a release's imagery at the point (SRC_DATE2 / SRC_DATE)."""
    import urllib.parse
    if not meta:
        return None
    q = urllib.parse.urlencode({
        "f": "json", "geometry": f"{lon},{lat}", "geometryType": "esriGeometryPoint",
        "inSR": "4326", "spatialRel": "esriSpatialRelIntersects", "outFields": "*",
        "returnGeometry": "false"})
    for d in (0, 1, -1, 2, -2):
        layer = 23 - z + d
        if layer < 0:
            continue
        try:
            j = _get_json(f"{meta}/{layer}/query?{q}")
        except Exception:
            continue
        for f in j.get("features") or []:
            a = f.get("attributes") or {}
            for key in ("SRC_DATE2", "SRC_DATE"):
                if a.get(key) not in (None, "", "Null"):
                    dt = _parse_esri_date({key: a[key]})
                    if dt:
                        return dt
    return None


def wayback_compute(lat, lon):
    """{'versions': [{rel, name, date, maxz}] newest first, 'esri_maxz': int}."""
    from concurrent.futures import ThreadPoolExecutor
    vers = _wayback_distinct(_wayback_releases(), lat, lon)
    zooms = range(13, 21)

    def has(url):
        try:
            return _tm_has_data(_get_json(url))
        except Exception:
            return False

    jobs = [(i, z, WAYBACK_TILEMAP.format(rel=v["rel"], z=z, y=_tile_xy(lat, lon, z)[1],
                                          x=_tile_xy(lat, lon, z)[0]))
            for i, v in enumerate(vers) for z in zooms]
    jobs += [(-1, z, ESRI_TILEMAP.format(z=z, y=_tile_xy(lat, lon, z)[1],
                                         x=_tile_xy(lat, lon, z)[0])) for z in zooms]
    with ThreadPoolExecutor(24) as ex:
        found = list(ex.map(lambda jb: has(jb[2]), jobs))
        best = {}
        for (i, z, _), ok in zip(jobs, found):
            if ok:
                best[i] = max(best.get(i, 0), z)
        for i, v in enumerate(vers):
            v["maxz"] = best.get(i, 17)
        dates = list(ex.map(lambda v: _wayback_capture_date(v["meta"], lat, lon, v["maxz"]),
                            vers))
    out, seen = [], set()
    for v, d in zip(vers, dates):
        name = f"Esri {d.isoformat()} (captured)" if d else f"Esri release {v['rel_date']}"
        if name in seen:
            continue
        seen.add(name)
        out.append({"rel": v["rel"], "name": name, "maxz": v["maxz"],
                    "date": d.isoformat() if d else v["rel_date"]})
    out.sort(key=lambda o: o["date"], reverse=True)
    return {"versions": out, "esri_maxz": best.get(-1, 17)}


def _wayback_key(lat, lon):
    return (round(float(lat), 3), round(float(lon), 3))


def wayback_start(lat, lon):
    """Start the lookup for a site in the background (once per site)."""
    key = _wayback_key(lat, lon)
    with _WB["lock"]:
        if key in _WB["sites"] or key in _WB["threads"]:
            return key

        def run():
            try:
                _WB["sites"][key] = wayback_compute(lat, lon)
            except Exception:
                pass          # not reachable: try again next time
            finally:
                _WB["threads"].pop(key, None)

        t = threading.Thread(target=run, daemon=True)
        _WB["threads"][key] = t
        t.start()
    return key


def wayback_get(lat, lon, wait=0.0):
    """The site's result if ready (waits up to `wait` seconds), else None."""
    key = wayback_start(lat, lon)
    t = _WB["threads"].get(key)
    if t is not None and wait:
        t.join(wait)
    return _WB["sites"].get(key)


def wayback_layers():
    """Historical layers for the open project (newest first)."""
    try:
        return list(st.session_state.get("wayback") or [])
    except Exception:
        return []


# ---------------------------------------------------------------------------
# FMA (Forest Management Agreement) lookup — same approach as avi_app.py:
#   1. local shapefile in an "FMA" folder next to this script, or
#   2. Alberta's public FMA web service (live, no file needed).
# ---------------------------------------------------------------------------

FMA_FOLDER = APP_DIR / "FMA"
FMA_SERVICE_QUERY_URL = (
    "https://geospatial.alberta.ca/titan/rest/services/boundaries/"
    "forest_management_agreement_public/FeatureServer/0/query"
)


def _load_fma_from_service():
    import json
    import urllib.parse
    import urllib.request
    params = {"where": "1=1", "outFields": "FMA_NAME,FMA_NUM,FMA_CODE",
              "returnGeometry": "true", "outSR": "4326", "f": "geojson"}
    url = FMA_SERVICE_QUERY_URL + "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    feats = data.get("features", [])
    if not feats:
        raise ValueError("FMA service returned no features")
    return gpd.GeoDataFrame.from_features(feats, crs="EPSG:4326")


@st.cache_resource(show_spinner="Loading FMA boundaries…")
def load_fma_layer():
    """Returns (gdf or None, source description)."""
    if FMA_FOLDER.exists():
        shps = sorted(FMA_FOLDER.glob("*.shp"))
        if shps:
            try:
                gdf = gpd.read_file(shps[0])
                if not gdf.empty:
                    return gdf, f"local file ({shps[0].name})"
            except Exception:
                pass
    try:
        return _load_fma_from_service(), "Alberta FMA web service"
    except Exception:
        return None, "not available (no FMA folder and no internet)"


def _fma_label(name, num):
    name = "" if str(name).strip().lower() in {"", "nan", "none", "null"} else str(name).strip()
    num = "" if str(num).strip().lower() in {"", "nan", "none", "null"} else str(num).strip()
    if name and num:
        return f"{name} ({num})"
    return name or num


def fma_for_footprint(geom_4326):
    """FMA labels overlapping the footprint, largest overlap first."""
    fma, _ = load_fma_layer()
    if fma is None or fma.empty or fma.crs is None:
        return []
    try:
        fma = _clean(fma)
        g = gpd.GeoSeries([geom_4326], crs=DISPLAY_EPSG).to_crs(fma.crs).iloc[0]
        cand = fma[fma.geometry.intersects(g)]
        if cand.empty:
            return []
        name_f = _find_field(cand, ["FMA_NAME", "NAME", "HOLDER", "COMPANY"])
        num_f = _find_field(cand, ["FMA_NUM", "FMA_NUMBER", "FMA_CODE", "DISPOSITION", "NUMBER"])
        g_eq = gpd.GeoSeries([geom_4326], crs=DISPLAY_EPSG).to_crs(epsg=EQUAL_AREA_EPSG).iloc[0]
        cand_eq = cand.to_crs(epsg=EQUAL_AREA_EPSG)
        areas = {}
        for i, row in cand_eq.iterrows():
            try:
                a = row.geometry.intersection(g_eq).area
            except Exception:
                a = 0
            lab = _fma_label(cand.loc[i, name_f] if name_f else "",
                             cand.loc[i, num_f] if num_f else "")
            if lab and a > 0:
                areas[lab] = areas.get(lab, 0) + a
        return [k for k, _ in sorted(areas.items(), key=lambda kv: -kv[1])]
    except Exception:
        return []


# ---------------------------------------------------------------------------
# Master timber layer (all past assessments) — a GeoPackage next to the app.
# Point it somewhere else (e.g. a shared drive) with tda_settings.json:
#   {"master_path": "S:/Timber/Timber_Master.gpkg"}
# ---------------------------------------------------------------------------

import sqlite3
import struct

MASTER_LAYER = "Timber_Master"
MASTER_BACKUPS = 15
_MASTER_FIELDS = ["AVI", "C_Vol_Ha", "D_Vol_Ha", "C_Vol", "D_Vol", "C_Load", "D_Load",
                  "Area_Ha", "Status", "Add_Date", "Drop_Date", "Project_Co", "P3_Code",
                  "Notes", "SHAPE_Leng", "SHAPE_Area"]
_SP_MAP = {"sw": "Sw", "sb": "Sb", "sx": "Sw", "se": "Sw", "s": "Sw", "fb": "Fb", "fd": "Fd",
           "fa": "Fb", "f": "Fb", "lt": "Lt", "l": "Lt", "aw": "Aw", "a": "Aw", "pb": "Pb",
           "bw": "Bw", "pl": "P", "pj": "P", "p": "P"}
_SP_TOK = r"(?:Sw|Sb|Sx|Se|Fb|Fd|Fa|Lt|Aw|Pb|Bw|Pl|Pj|P|A|S|F|L)"
_NOTIMBER = re.compile(r"^\s*(n\s*/?\s*a\b|non[\s-]*merch|none\b|no\s+merch|cleared)", re.I)
_DENS_MID = {"A": 18, "B": 40, "C": 60, "D": 85}


def parse_avi(avi):
    """Old AVI code -> dict of stand fields, {'no_merch': True}, or None if unreadable.
    Handles m/M prefix, A for aspen, Sx, grouped species (SbP8 = Sb+P 80%)."""
    s = str(avi or "").strip()
    if not s:
        return None
    if _NOTIMBER.match(s):
        return {"no_merch": True}
    m = re.match(r"^[mM]?([ABCDabcd])(\d{1,2})(.+)$", s)
    if not m:
        return None
    dens, height, rest = m.group(1).upper(), int(m.group(2)), m.group(3)
    groups = re.findall(rf"({_SP_TOK}+)(10|\d)", rest, re.I)
    if not groups or "".join(a + b for a, b in groups).lower() != rest.lower():
        return None
    def first_sp(tok):
        t = re.match(_SP_TOK, tok, re.I).group(0).lower()
        return _SP_MAP.get(t)
    dom, dpct = first_sp(groups[0][0]), int(groups[0][1]) * 10
    sec, spct = ("", 0)
    if len(groups) > 1:
        sec, spct = first_sp(groups[1][0]), int(groups[1][1]) * 10
    if not dom or dpct <= 0:
        return None
    if sec == dom:
        sec, spct = "", 0
    dpct = min(dpct, 100)
    return {"no_merch": False, "crown_density": _DENS_MID[dens], "avg_height": min(height, 40),
            "dom_sp": dom, "dom_pct": dpct, "sec_sp": sec or "",
            "sec_pct": (100 - dpct) if sec else 0}


def _gpkg_geom(blob):
    """(is_empty, (minx, miny, maxx, maxy) or None) from a GeoPackage geometry blob."""
    if blob is None or len(blob) < 8 or blob[:2] != b"GP":
        return True, None
    flags = blob[3]
    empty = bool((flags >> 4) & 1)
    env = (flags >> 1) & 7
    order = "<" if flags & 1 else ">"
    if env in (1, 2, 3, 4):
        minx, maxx, miny, maxy = struct.unpack(order + "4d", blob[8:40])
        return empty, (minx, miny, maxx, maxy)
    size = 8 + {0: 0, 1: 32, 2: 48, 3: 48, 4: 64}.get(env, 0)
    try:
        from shapely import wkb
        g = wkb.loads(bytes(blob[size:]))
        return g.is_empty, (None if g.is_empty else g.bounds)
    except Exception:
        return empty, None

def gpkg_connect(path):
    """sqlite3 connection with the spatial helper functions GeoPackage triggers use."""
    con = sqlite3.connect(path, timeout=30)
    con.create_function("ST_IsEmpty", 1, lambda b: 1 if _gpkg_geom(b)[0] else 0)
    for i, name in enumerate(["ST_MinX", "ST_MinY", "ST_MaxX", "ST_MaxY"]):
        con.create_function(name, 1, lambda b, i=i: (_gpkg_geom(b)[1] or (None,) * 4)[i])
    return con


def master_path():
    f = APP_DIR / "tda_settings.json"
    if f.exists():
        try:
            import json
            p = json.loads(f.read_text()).get("master_path")
            if p:
                return Path(p)
        except Exception:
            pass
    return APP_DIR / "Timber_Master.gpkg"


def _polys_only(geom):
    from shapely.geometry import MultiPolygon, Polygon
    from shapely.validation import make_valid
    if geom is None or geom.is_empty:
        return None
    if not geom.is_valid:
        geom = make_valid(geom)
    if isinstance(geom, (Polygon, MultiPolygon)):
        return geom
    flat = []
    for p in getattr(geom, "geoms", []):
        if isinstance(p, Polygon):
            flat.append(p)
        elif isinstance(p, MultiPolygon):
            flat += list(p.geoms)
    return MultiPolygon(flat) if flat else None


def import_master(src_path, dest=None):
    """Convert a master shapefile (or zip of one) into the GeoPackage the app uses."""
    import pyarrow as pa
    dest = Path(dest or master_path())
    src_path = Path(src_path)
    if src_path.suffix.lower() == ".zip":
        tmp = Path(tempfile.mkdtemp(prefix="master_"))
        with zipfile.ZipFile(src_path) as z:
            z.extractall(tmp)
        src_path = sorted(tmp.rglob("*.shp"))[0]
    g = gpd.read_file(src_path)
    g = g[g.geometry.notna() & ~g.geometry.is_empty].copy()
    g["geometry"] = g.geometry.map(_polys_only)
    g = g[g.geometry.notna()]
    for c in ("Add_Date", "Drop_Date"):
        if c in g:
            g[c] = pd.to_datetime(g[c], errors="coerce").dt.date.astype(pd.ArrowDtype(pa.date32()))
    g.to_file(dest, layer=MASTER_LAYER, driver="GPKG", engine="pyogrio",
              promote_to_multi=True, use_arrow=True)
    return dest


def ensure_master():
    """Path to the master GeoPackage, importing a shapefile found in a
    'Timber_Master' folder the first time. None if there's no master."""
    p = master_path()
    if p.exists():
        return p
    folder = APP_DIR / "Timber_Master"
    cands = sorted(folder.glob("*.shp")) + sorted(folder.glob("*.zip")) if folder.exists() else []
    if cands:
        try:
            return import_master(cands[0], p)
        except Exception:
            return None
    return None


def _file_sig(p):
    try:
        s = Path(p).stat()
        return (int(s.st_size), int(s.st_mtime_ns))
    except Exception:
        return (0, 0)


@st.cache_data(show_spinner=False)
def _master_near_cached(path_str, sig, bounds_4326, buffer_m):
    import pyogrio
    info = pyogrio.read_info(path_str, layer=MASTER_LAYER)
    crs = info["crs"]
    minx, miny, maxx, maxy = gpd.GeoSeries(
        [__import__("shapely.geometry", fromlist=["box"]).box(*bounds_4326)],
        crs=DISPLAY_EPSG).to_crs(crs).buffer(buffer_m).total_bounds
    g = gpd.read_file(path_str, layer=MASTER_LAYER, engine="pyogrio", fid_as_index=True,
                      bbox=(minx, miny, maxx, maxy))
    if g.empty:
        return None
    g = g[g.geometry.notna()].copy()
    g["_fid"] = g.index.astype(int)
    for c in ("Add_Date", "Drop_Date"):
        if c in g:
            g[c] = pd.to_datetime(g[c], errors="coerce")
    return g.to_crs(epsg=DISPLAY_EPSG).reset_index(drop=True)


def master_near(geom_4326, buffer_m=250):
    """Past stands within buffer_m of the footprint (EPSG:4326), or None."""
    p = ensure_master()
    if p is None:
        return None
    try:
        return _master_near_cached(str(p), _file_sig(p),
                                   tuple(round(v, 6) for v in geom_4326.bounds), buffer_m)
    except Exception:
        return None


def history_overlap(fp_geom, hist):
    """Current (not retired) past stands that overlap the footprint."""
    if hist is None or hist.empty:
        return None
    act = hist[hist["Drop_Date"].isna()] if "Drop_Date" in hist else hist
    act = act[act.geometry.intersects(fp_geom)]
    if act.empty:
        return None
    keep = [i for i, r in act.iterrows()
            if geom_area_ha(r.geometry.intersection(fp_geom)) >= MIN_CHUNK_HA]
    return act.loc[keep] if keep else None


def _fnum(v):
    try:
        f = float(v)
        return 0.0 if math.isnan(f) else f
    except Exception:
        return 0.0


# ---------------------------------------------------------------------------
# AVI (Alberta Vegetation Inventory): public forest stand layer, read near the footprint
# ---------------------------------------------------------------------------
def avi_source():
    """(path, layer) of the AVI data, or None. Looks at "avi_path" in
    tda_settings.json, then an AVI folder in the app folder (any .gdb, .gpkg or
    .shp), then any AlbertaVegetationInventory*.gdb next to the app."""
    import json
    cands = []
    f = APP_DIR / "tda_settings.json"
    if f.exists():
        try:
            p = json.loads(f.read_text()).get("avi_path")
            if p:
                cands.append(Path(p))
        except Exception:
            pass
    avi_dir = APP_DIR / "AVI"
    _AVI_WHY["msg"] = (f"no AVI folder in {APP_DIR}" if not avi_dir.exists()
                       else f"no .gpkg, .gdb or .shp in {avi_dir}")
    if avi_dir.exists():
        cands += sorted(avi_dir.rglob("*.gdb")) + sorted(avi_dir.rglob("*.gpkg")) + sorted(avi_dir.rglob("*.shp"))
    cands += sorted(APP_DIR.glob("AlbertaVegetationInventory*.gdb"))
    for c in cands:
        if not c.exists():
            continue
        try:
            import pyogrio
            layers = pyogrio.list_layers(str(c))
            polys = [str(n) for n, g in layers if g and "polygon" in str(g).lower()] or \
                    [str(n) for n, _ in layers]
            if not polys:
                continue
            # the download also holds a "Post Inventory Cutblocks" layer: skip it and
            # take the main stand layer (the biggest one left)
            main = [n for n in polys if not any(w in n.lower() for w in ("cut", "harvest", "block"))] or polys
            def _count(n):
                try:
                    return int(pyogrio.read_info(str(c), layer=n).get("features") or 0)
                except Exception:
                    return 0
            pick = max(main, key=_count)
            return str(c), pick
        except Exception as e:
            _AVI_WHY["msg"] = f"found {c.name} but couldn't open it: {str(e)[:150]}"
            continue
    return None


_AVI_WHY = {"msg": ""}   # why avi_source() found nothing, shown in the loader


def _avi_get(r, *names):
    for n in names:
        v = r.get(n)
        if v is None:
            continue
        t = _txt(v)
        if t:
            return t
    return ""


def avi_label(r):
    """Short AVI call for a polygon, e.g. C18Sw7Aw3, or its non-forest code."""
    r = {str(k).upper(): v for k, v in r.items()}
    dens = _avi_get(r, "DENSITY", "CROWN_CLOSURE", "CC")
    ht = _avi_get(r, "HEIGHT", "HT")
    try:
        ht = str(int(round(float(ht)))) if ht else ""
    except ValueError:
        pass
    parts = []
    for i in range(1, 6):
        sp = _avi_get(r, f"SP{i}", f"SPECIES{i}")
        if not sp:
            continue
        per = _avi_get(r, f"SP{i}_PER", f"SP{i}_PCT", f"SP{i}PER", f"SP{i}_PERCENT")
        try:
            pv = float(per)
            pv = pv / 10 if pv > 10 else pv      # stored as tenths (7) or percent (70)
            per = str(int(round(pv)))
        except ValueError:
            pass
        parts.append(f"{sp}{per}")
    if parts:
        return f"{dens}{ht}{''.join(parts)}"
    return _avi_get(r, "NAT_NON", "ANTH_NON", "ANTH_VEG", "NFL") or ""


@st.cache_data(show_spinner=False, ttl=6 * 3600)
def avi_near(wkt, buffer_m=300):
    """AVI polygons within buffer_m of the footprint, in lat/lon, with a 'Label'
    and 'Info' column. None if there is no AVI data or nothing nearby.
    Read errors are raised (and not cached) so the loader can show them."""
    import pyogrio
    from shapely import wkt as _wkt
    src = avi_source()
    if src is None:
        return None
    path, layer = src
    info = pyogrio.read_info(path, layer=layer)
    crs = info.get("crs") or "EPSG:3400"
    g = gpd.GeoSeries([_wkt.loads(wkt)], crs=DISPLAY_EPSG).to_crs(crs).iloc[0]
    g = g.buffer(buffer_m)
    df = pyogrio.read_dataframe(path, layer=layer, bbox=tuple(g.bounds))
    if df is None or df.empty:
        return None
    if df.crs is None:
        df = df.set_crs(crs)
    df = df[df.geometry.notna()]
    df = df.set_geometry(df.geometry.force_2d()) if hasattr(df.geometry, "force_2d") else df
    df = df[df.geometry.intersects(g)]
    if df.empty:
        return None
    # label each stand where it meets the footprint, so the AVI call shows up on
    # screen even when the stand is much bigger than the footprint
    near = gpd.GeoSeries([_wkt.loads(wkt)], crs=DISPLAY_EPSG).to_crs(crs).iloc[0].buffer(40)
    pts = []
    for geom in df.geometry:
        try:
            part = geom.intersection(near)
            pt = (part if not part.is_empty else geom).representative_point()
        except Exception:
            pt = geom.representative_point()
        pts.append(pt)
    lab_pts = gpd.GeoSeries(pts, crs=df.crs).to_crs(DISPLAY_EPSG)
    df = df.to_crs(DISPLAY_EPSG)
    up = {c: str(c).upper() for c in df.columns}
    labels, infos = [], []
    for _, row in df.iterrows():
        r = {up[k]: v for k, v in row.items() if k != "geometry"}
        lab = avi_label(r)
        labels.append(lab)
        bits = [lab or "no AVI call"]
        for key, name in (("ORIGIN", "origin"), ("PHOTO_YR", "photo"), ("STRUC", "structure"),
                          ("MOIST_REG", "moisture"), ("TPR", "TPR")):
            v = _txt(r.get(key))
            if v.endswith(".0") and v[:-2].isdigit():
                v = v[:-2]
            if v:
                bits.append(f"{name} {v}")
        und = avi_label({k[1:]: v for k, v in r.items() if k.startswith("U")})
        if und and und != lab:
            bits.append(f"understorey {und}")
        infos.append(" · ".join(bits))
    out = gpd.GeoDataFrame({"Label": labels, "Info": infos,
                            "lx": lab_pts.x.values, "ly": lab_pts.y.values},
                           geometry=df.geometry.values, crs=DISPLAY_EPSG)
    return out


def _txt(v):
    s = "" if v is None else str(v)
    return "" if s.lower() in ("nan", "none", "nat", "<null>") else s.strip()


def _hist_attrs(row, area):
    """Stand fields for a piece of footprint inheriting a past stand."""
    d = dict(ATTR_DEFAULTS)
    avi = _txt(row.get("AVI")).splitlines()[0].strip() if _txt(row.get("AVI")) else ""
    p = parse_avi(avi)
    when = row.get("Add_Date")
    when = "" if when is None or pd.isna(when) else pd.Timestamp(when).strftime("%Y-%m-%d")
    d["src"] = " ".join(x for x in [_txt(row.get("Project_Co")), when] if x) or "past stand"
    d["p3_code"], d["notes"] = _txt(row.get("P3_Code")), _txt(row.get("Notes"))
    if p and p.get("no_merch"):
        d.update(no_merch=True, avi="N/A", filled=True,
                 notes=d["notes"] or "No merchantable timber.")
        return d
    if p:
        if p["sec_sp"] and p["sec_pct"] > p["dom_pct"]:  # bigger share is dominant
            p["dom_sp"], p["sec_sp"] = p["sec_sp"], p["dom_sp"]
            p["dom_pct"], p["sec_pct"] = p["sec_pct"], p["dom_pct"]
        for k in ("crown_density", "avg_height", "dom_sp", "dom_pct", "sec_sp", "sec_pct"):
            d[k] = p[k]
    cvh, dvh = _fnum(row.get("C_Vol_Ha")), _fnum(row.get("D_Vol_Ha"))
    cv, dv = round(cvh * area, 5), round(dvh * area, 5)
    d.update(avi=avi, c_vol_ha=cvh, d_vol_ha=dvh, c_vol=cv, d_vol=dv,
             c_load=round(cv / 40, 5), d_load=round(dv / 40, 5), filled=bool(avi))
    return d


def _merge_slivers(gdf, min_ha=0.001):
    """Fold tiny leftover pieces (boundary mismatch slivers) into the neighbour
    they share the longest edge with."""
    gdf = gdf.copy()
    changed = True
    while changed:
        changed = False
        for i in list(gdf.index):
            if i not in gdf.index or gdf.at[i, "area_ha"] >= min_ha or len(gdf) < 2:
                continue
            g = gdf.at[i, "geometry"]
            best, best_len = None, 0.0
            for j in gdf.index:
                if j == i:
                    continue
                try:
                    ln = g.boundary.intersection(gdf.at[j, "geometry"].buffer(1e-9)).length
                except Exception:
                    ln = 0.0
                if ln > best_len:
                    best, best_len = j, ln
            if best is None:
                continue
            u = _polys_only(gdf.at[best, "geometry"].union(g))
            gdf.at[best, "geometry"] = u
            gdf.at[best, "area_ha"] = geom_area_ha(u)
            area = gdf.at[best, "area_ha"]
            if gdf.at[best, "filled"] and not gdf.at[best, "no_merch"]:
                cv = round(_fnum(gdf.at[best, "c_vol_ha"]) * area, 5)
                dv = round(_fnum(gdf.at[best, "d_vol_ha"]) * area, 5)
                gdf.at[best, "c_vol"], gdf.at[best, "d_vol"] = cv, dv
                gdf.at[best, "c_load"], gdf.at[best, "d_load"] = round(cv / 40, 5), round(dv / 40, 5)
            gdf = gdf.drop(index=i)
            changed = True
    return gdf


def stands_from_history(fp_geom, hist_overlap):
    """Cut the new footprint along the past stand boundaries. Each piece takes
    the past stand's details with hectares and volumes recalculated; area with
    no history becomes blank stands. Newest past stand wins where they overlap."""
    h = hist_overlap.copy()
    h["_d"] = h["Add_Date"] if "Add_Date" in h else pd.NaT
    h = h.sort_values(["_d", "_fid"], ascending=[False, False], na_position="last")
    remaining, rows, geoms = fp_geom, [], []
    for _, r in h.iterrows():
        inter = _polys_only(remaining.intersection(r.geometry))
        if inter is None:
            continue
        a = geom_area_ha(inter)
        if a < MIN_CHUNK_HA / 5:
            continue
        rows.append({**_hist_attrs(r, a), "area_ha": a})
        geoms.append(inter)
        remaining = remaining.difference(r.geometry)
    rest = _polys_only(remaining)
    if rest is not None:
        for part in getattr(rest, "geoms", [rest]):
            a = geom_area_ha(part)
            if a >= MIN_CHUNK_HA / 5:
                rows.append({**ATTR_DEFAULTS, "area_ha": a})
                geoms.append(part)
    g = gpd.GeoDataFrame(rows, geometry=geoms, crs=DISPLAY_EPSG)
    g = _merge_slivers(g)
    g["chunk_id"] = 0
    return _renumber(g)


def save_to_master(chunks, project_code, fp_geom, retire=True):
    """Add finished stands to the master (Status 1, today's date) and, if asked,
    retire current past stands that are mostly inside this footprint (fills
    their Drop_Date). A backup copy is made first. Returns (added, retired, backup)."""
    import pyogrio
    import shutil
    p = ensure_master()
    if p is None:
        raise FileNotFoundError("No master layer found.")
    info = pyogrio.read_info(str(p), layer=MASTER_LAYER)
    fields, crs = list(info["fields"]), info["crs"]

    bdir = p.parent / (p.stem + "_backups")
    bdir.mkdir(exist_ok=True)
    backup = bdir / f"{p.stem}_{datetime.datetime.now():%Y-%m-%d_%H%M%S}.gpkg"
    shutil.copy2(p, backup)
    for old in sorted(bdir.glob(p.stem + "_*.gpkg"))[:-MASTER_BACKUPS]:
        try:
            old.unlink()
        except Exception:
            pass

    retire_ids = []
    if retire:
        fp_m = gpd.GeoSeries([fp_geom], crs=DISPLAY_EPSG).to_crs(crs).iloc[0]
        near = gpd.read_file(str(p), layer=MASTER_LAYER, engine="pyogrio",
                             fid_as_index=True, bbox=tuple(fp_m.bounds))
        if not near.empty:
            if "Drop_Date" in near:
                near = near[pd.to_datetime(near["Drop_Date"], errors="coerce").isna()]
            for fid, r in near.iterrows():
                if r.geometry is None or r.geometry.is_empty or r.geometry.area <= 0:
                    continue
                if r.geometry.intersection(fp_m).area / r.geometry.area >= 0.5:
                    retire_ids.append(int(fid))

    today = datetime.date.today().isoformat()
    out = chunks.to_crs(crs)
    vals = {
        "AVI": [("N/A" if bool(r.get("no_merch", False)) else _txt(r["avi"])) for _, r in chunks.iterrows()],
        "C_Vol_Ha": chunks["c_vol_ha"].astype(float).values, "D_Vol_Ha": chunks["d_vol_ha"].astype(float).values,
        "C_Vol": chunks["c_vol"].astype(float).values, "D_Vol": chunks["d_vol"].astype(float).values,
        "C_Load": chunks["c_load"].astype(float).values, "D_Load": chunks["d_load"].astype(float).values,
        "Area_Ha": chunks["area_ha"].astype(float).values, "Status": [1.0] * len(chunks),
        "Add_Date": [today] * len(chunks), "Drop_Date": [None] * len(chunks),
        "Project_Co": [str(project_code).strip()] * len(chunks),
        "P3_Code": chunks["p3_code"].astype(str).values, "Notes": chunks["notes"].astype(str).values,
        "SHAPE_Leng": out.geometry.length.values, "SHAPE_Area": out.geometry.area.values,
    }
    new = gpd.GeoDataFrame({k: v for k, v in vals.items() if k in fields},
                           geometry=[_polys_only(g) for g in out.geometry], crs=crs)
    new.to_file(str(p), layer=MASTER_LAYER, driver="GPKG", engine="pyogrio",
                mode="a", promote_to_multi=True)
    if retire_ids and "Drop_Date" in fields:
        con = gpkg_connect(str(p))
        try:
            con.execute(f'UPDATE "{MASTER_LAYER}" SET "Drop_Date" = ? WHERE "fid" IN '
                        f'({",".join("?" * len(retire_ids))})', [today, *retire_ids])
            con.commit()
        finally:
            con.close()
    return len(new), len(retire_ids), backup


# ---------------------------------------------------------------------------
# P3 map viewer (reads local "P3 Maps" folder; filenames must contain the
# 6-digit P3 code MRRTTT, e.g. 511048)
# ---------------------------------------------------------------------------

P3_FOLDER = APP_DIR / "P3 Maps"
P3_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".gif", ".bmp"}


def ats_to_p3(value):
    """NE-20-48-11-W5 -> 511048. Also accepts P3:511048* or bare 511048."""
    value = str(value).strip()
    m = re.search(r"(?:P3\s*:\s*)?(\d{6})\*?", value, re.IGNORECASE)
    if m and "-" not in value:
        return m.group(1)
    mm = re.match(r"^(?:[A-Za-z]{2}-)?\d{1,2}-\d{1,3}-\d{1,2}-[Ww](\d)$",
                  value, re.IGNORECASE)
    if mm:
        parts = value.replace(" ", "-").split("-")
        rge = re.search(r"\d+", parts[-2]).group(0).zfill(2)
        twp = re.search(r"\d+", parts[-3]).group(0).zfill(3)
        return f"{mm.group(1)}{rge}{twp}"
    return None


def find_p3_files(code):
    return list(_find_p3_files_cached(code))


@st.cache_data(ttl=120, show_spinner=False)
def _find_p3_files_cached(code):
    if not P3_FOLDER.exists() or not code:
        return []
    return sorted(p for p in P3_FOLDER.rglob("*")
                  if p.is_file() and code in p.name and p.suffix.lower() in P3_EXTS)


def _grid_xy(sec):
    """Expected grid coords of a section centre: x in columns from west,
    y in rows from top (each 0-6)."""
    row = (sec - 1) // 6
    pos = (sec - 1) % 6
    col = pos if row % 2 == 1 else 5 - pos
    return col + 0.5, (5 - row) + 0.5


OCR_RENDER_WIDTH = 4800
P3_CALIB_DIRNAME = ".calibration"


# Streamlit re-executes this file on every interaction, which resets normal
# module variables. Anything that must persist (background results, the OCR
# engine, the local image server) lives in one dict parked on the streamlit
# module, which is NOT re-executed.
_SHARED = getattr(st, "_tda_shared", None)
if _SHARED is None:
    _SHARED = {"species": {}, "running": set(), "lock": threading.Lock(),
               "ocr": None, "ocr_lock": threading.Lock(),
               "img_server": None, "img_dir": None, "img_urls": {}}
    st._tda_shared = _SHARED
_OCR_LOCK = _SHARED["ocr_lock"]


def _ocr_engine():
    """One shared OCR engine (thread-safe to create; calls go through _OCR_LOCK)."""
    if _SHARED["ocr"] is None:
        with _OCR_LOCK:
            if _SHARED["ocr"] is None:
                from rapidocr_onnxruntime import RapidOCR
                _SHARED["ocr"] = RapidOCR()
    return _SHARED["ocr"]


_TILE_PX = 512   # pixels per map tile (shown at 256, so sharp on high-DPI screens)


def _merc_y(lat):
    import math
    lat = max(min(lat, 85.0), -85.0)
    r = math.radians(lat)
    return (1 - math.log(math.tan(r) + 1 / math.cos(r)) / math.pi) / 2


def _p3_tile_source(path_str, sig, clip_to_grid):
    """Register a P3 sheet so the local server can cut map tiles from the
    original scan at whatever detail each zoom needs. Returns (key, bounds)."""
    import base64
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    ov = georeference_p3_cached(path_str, sig)
    if not ov:
        return None
    key = hashlib.md5(repr((path_str, sig, bool(clip_to_grid), "t1")).encode()).hexdigest()[:16]
    tiles = _SHARED.setdefault("p3_tiles", {})
    if key not in tiles:
        W, H = Image.open(io.BytesIO(base64.b64decode(ov["uri"].split(",", 1)[1]))).size
        if clip_to_grid and ov.get("grid_box"):
            box, corners = tuple(ov["grid_box"]), ov["grid_ll"]
        else:
            box, corners = (0, 0, W, H), ov["corners_ll"]
        lons = [c[0] for c in corners]
        lats = [c[1] for c in corners]
        pay = Image.open(io.BytesIO(base64.b64decode(ov["uri"].split(",", 1)[1]))).convert("L")
        tiles[key] = {"path": path_str, "W": W, "H": H, "box": box, "pay": pay,
                      "w": min(lons), "e": max(lons), "s": min(lats), "n": max(lats),
                      "lock": threading.Lock(), "full": None}

        def _warm(tt=tiles[key], k=key):
            _p3_prebuild(k, range(10, 15))    # zoomed-out tiles: instant when you zoom out
            with tt["lock"]:
                _p3_native(tt)                # full-detail scan for zooming in
        threading.Thread(target=_warm, daemon=True).start()
    t = tiles[key]
    return key, [[t["s"], t["w"]], [t["n"], t["e"]]]


_TILE_CACHE_MAX = 800   # rendered tiles kept in memory (revisits are instant)


def _p3_prebuild(key, zooms):
    """Render the tiles covering a sheet at the given zooms ahead of time."""
    import math
    t = _SHARED.get("p3_tiles", {}).get(key)
    if t is None:
        return
    for z in zooms:
        n = 2 ** z
        x0 = int((t["w"] + 180) / 360 * n)
        x1 = int((t["e"] + 180) / 360 * n)
        y0 = int(_merc_y(t["n"]) * n)
        y1 = int(_merc_y(t["s"]) * n)
        if (x1 - x0 + 1) * (y1 - y0 + 1) > 400:
            break
        for x in range(x0, x1 + 1):
            for y in range(y0, y1 + 1):
                try:
                    _p3_tile(key, z, x, y)
                except Exception:
                    pass


def _p3_tile(key, z, x, y):
    """PNG for map tile z/x/y of a registered P3 sheet (cached after the first
    time). Rendered from the original scan: never more detail than the scan has,
    smooth beyond that. Placement matches the old single image exactly."""
    from collections import OrderedDict
    cache = _SHARED.setdefault("p3_tile_cache", OrderedDict())
    ck = (key, z, x, y)
    hit = cache.get(ck)
    if hit is not None:
        try:
            cache.move_to_end(ck)
        except KeyError:
            pass
        return hit
    png = _p3_tile_render(key, z, x, y)
    if png is not None:
        cache[ck] = png
        while len(cache) > _TILE_CACHE_MAX:
            try:
                cache.popitem(last=False)
            except KeyError:
                break
    return png


def _p3_tile_render(key, z, x, y):
    from PIL import Image
    t = _SHARED.get("p3_tiles", {}).get(key)
    if t is None:
        return None
    n = 2 ** z
    tx0, tx1, ty0, ty1 = x / n, (x + 1) / n, y / n, (y + 1) / n
    X0, X1 = (t["w"] + 180) / 360, (t["e"] + 180) / 360
    Y0, Y1 = _merc_y(t["n"]), _merc_y(t["s"])
    ix0, ix1, iy0, iy1 = max(tx0, X0), min(tx1, X1), max(ty0, Y0), min(ty1, Y1)
    T = _TILE_PX
    out = Image.new("LA", (T, T), (255, 0))
    if ix1 > ix0 and iy1 > iy0:
        ox0, ox1 = round((ix0 - tx0) / (tx1 - tx0) * T), round((ix1 - tx0) / (tx1 - tx0) * T)
        oy0, oy1 = round((iy0 - ty0) / (ty1 - ty0) * T), round((iy1 - ty0) / (ty1 - ty0) * T)
        ow, oh = ox1 - ox0, oy1 - oy0
        if ow >= 1 and oh >= 1:
            bx0, by0, bx1, by1 = t["box"]
            px0 = bx0 + (ix0 - X0) / (X1 - X0) * (bx1 - bx0)
            px1 = bx0 + (ix1 - X0) / (X1 - X0) * (bx1 - bx0)
            py0 = by0 + (iy0 - Y0) / (Y1 - Y0) * (by1 - by0)
            py1 = by0 + (iy1 - Y0) / (Y1 - Y0) * (by1 - by0)
            piece = _p3_render(t, px0, py0, px1, py1, ow, oh)
            if piece is not None:
                out.paste(Image.merge("LA", (piece, Image.new("L", piece.size, 255))), (ox0, oy0))
    buf = io.BytesIO()
    out.save(buf, format="PNG", compress_level=1)
    return buf.getvalue()


def _p3_native(t):
    """Decode the full-detail scan once (kept as a 1-bit image, ~30 MB) plus how
    page points map onto it. Sets t['full'] to the image or False if not possible."""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    if t.get("full") is not None:
        return
    # t["full"] stays None until the scan is ready, so no tile is ever made
    # (and cached) from the lighter copy while the scan is still loading
    path = Path(t["path"])
    try:
        if path.suffix.lower() == ".pdf":
            import fitz
            doc = fitz.open(str(path))
            pg = doc[0]
            infos = [i for i in pg.get_image_info(xrefs=True) if i.get("xref")]
            if not infos:
                t["full"] = False
                return
            info = max(infos, key=lambda i: i["width"] * i["height"])
            a, b_, c, d, e, f = info["transform"]
            if abs(b_) > 1e-6 or abs(c) > 1e-6 or a <= 0 or d <= 0:
                t["full"] = False
                return  # rotated/flipped scan: use the payload copy only
            pix = fitz.Pixmap(doc, info["xref"])
            if pix.n != 1 or pix.alpha:
                pix = fitz.Pixmap(fitz.csGRAY, pix)
            img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
            del pix
            if info.get("bpc", 8) == 1:
                img = img.convert("1")
            x0, y0, x1, y1 = info["bbox"]
            # payload px -> page pt -> scan px
            t["nat_map"] = (pg.rect.width / t["W"], pg.rect.height / t["H"], x0, y0,
                            img.width / (x1 - x0), img.height / (y1 - y0))
            t["full"] = img
        else:
            img = Image.open(str(path))
            img = img.convert("1") if img.mode == "1" else img.convert("L")
            t["nat_map"] = (1.0, 1.0, 0.0, 0.0, img.width / t["W"], img.height / t["H"])
            t["full"] = img
    except Exception:
        t["full"] = False


def _p3_render(t, px0, py0, px1, py1, ow, oh):
    """Grey image (ow x oh) of payload-pixel rectangle px0..px1, py0..py1.
    Zoomed out it comes from the 4800 px copy; zoomed in from the full-detail
    scan (smoothed past the scan's own detail)."""
    from PIL import Image
    if px1 <= px0 or py1 <= py0:
        return None
    need = ow / (px1 - px0)          # output pixels per payload pixel
    full = t.get("full")
    if need > 1.05 and full is None:
        with t["lock"]:              # first close-up tile waits for the scan once
            _p3_native(t)
        full = t.get("full")
    if need <= 1.05 or not full:
        return t["pay"].resize((ow, oh), Image.LANCZOS if need < 1 else Image.BILINEAR,
                               box=(px0, py0, px1, py1))
    kx, ky, ox, oy, ix, iy = t["nat_map"]
    sx0, sx1 = (px0 * kx - ox) * ix, (px1 * kx - ox) * ix
    sy0, sy1 = (py0 * ky - oy) * iy, (py1 * ky - oy) * iy
    cx0, cy0 = max(0, int(sx0) - 1), max(0, int(sy0) - 1)
    cx1, cy1 = min(full.width, int(sx1) + 2), min(full.height, int(sy1) + 2)
    if cx1 <= cx0 or cy1 <= cy0:
        return None
    piece = full.crop((cx0, cy0, cx1, cy1)).convert("L")
    up = ow > (sx1 - sx0)
    return piece.resize((ow, oh), Image.BILINEAR if up else Image.LANCZOS,
                        box=(sx0 - cx0, sy0 - cy0, sx1 - cx0, sy1 - cy0))


def _img_server_port():
    """Port of the local image/tile server (starts it if needed), or None."""
    if _SHARED.get("img_server") is None:
        _serve_image("_ping.txt", b"ok")
    srv = _SHARED.get("img_server")
    return srv.server_address[1] if srv else None


def _serve_image(name, data_bytes):
    """Serve an image from a tiny local web server and return its link. Linking
    the big P3 image (instead of embedding it in the map) makes every click
    about 60x cheaper. Returns None if the server can't start."""
    try:
        if _SHARED["img_server"] is None:
            import functools
            from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

            class _Quiet(SimpleHTTPRequestHandler):
                def log_message(self, *a):
                    pass

                def do_GET(self):
                    if self.path.startswith("/p3t/"):
                        try:
                            _, _, key, z, x, y = self.path.split("?")[0].split("/")
                            png = _p3_tile(key, int(z), int(x), int(y.split(".")[0]))
                        except Exception:
                            png = None
                        if png is None:
                            self.send_response(404)
                            self.end_headers()
                            return
                        try:
                            self.send_response(200)
                            self.send_header("Content-Type", "image/png")
                            self.send_header("Cache-Control", "max-age=86400")
                            self.send_header("Content-Length", str(len(png)))
                            self.end_headers()
                            self.wfile.write(png)
                        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
                            pass  # map moved on before the tile arrived
                        return
                    return super().do_GET()

                def end_headers(self):
                    self.send_header("Cache-Control", "max-age=86400")
                    self.send_header("Access-Control-Allow-Origin", "*")
                    super().end_headers()

            d = tempfile.mkdtemp(prefix="tda_img_")
            srv = ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(_Quiet, directory=d))
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            _SHARED["img_dir"], _SHARED["img_server"] = d, srv
        p = Path(_SHARED["img_dir"]) / name
        if not p.exists():
            p.write_bytes(data_bytes)
        return f"http://127.0.0.1:{_SHARED['img_server'].server_address[1]}/{name}"
    except Exception:
        return None


def _ocr_run(ocr, img):
    with _OCR_LOCK:
        return ocr(img)


def _robust_fit(cands):
    """RANSAC-style consensus fit of grid -> pixel from OCR'd section numbers.
    Bad reads get voted out because they don't agree with the grid geometry.
    cands: list of (sec, px, py, h). Returns (ax, bx, ay, by, found) or None."""
    import itertools
    import numpy as np
    if not cands:
        return None
    hmax = max(c[3] for c in cands)
    big = [c for c in cands if c[3] >= 0.55 * hmax]
    dd = []
    for c in big:  # dedupe near-identical detections (tile overlap)
        if not any(c[0] == d[0] and abs(c[1] - d[1]) < 30 and abs(c[2] - d[2]) < 30
                   for d in dd):
            dd.append(c)
    pts = [(v, _grid_xy(v), (x, y)) for v, x, y, h in dd]

    def ransac(axis):
        best = None
        for a, b in itertools.combinations(pts, 2):
            g1, g2 = a[1][axis], b[1][axis]
            if abs(g1 - g2) < 1:
                continue
            s = (a[2][axis] - b[2][axis]) / (g1 - g2)
            if s <= 0:
                continue
            off = a[2][axis] - s * g1
            inl = {p[0] for p in pts
                   if abs(s * p[1][axis] + off - p[2][axis]) < 0.2 * s}
            if best is None or len(inl) > len(best[1]):
                best = (s, inl)
        return best

    fx, fy = ransac(0), ransac(1)
    if not fx or not fy:
        return None
    common = [p for p in pts if p[0] in fx[1] and p[0] in fy[1]]
    if len({p[0] for p in common}) < 3:
        return None
    G = np.array([p[1] for p in common])
    P = np.array([p[2] for p in common])

    def lsq(g, p):
        A = np.vstack([g, np.ones_like(g)]).T
        (a, b), *_ = np.linalg.lstsq(A, p, rcond=None)
        return float(a), float(b)

    ax, bx = lsq(G[:, 0], P[:, 0])
    ay, by = lsq(G[:, 1], P[:, 1])
    if not (0.7 < ax / ay < 1.4):  # sections are square on the sheet
        return None
    labels = {p[0]: (float(p[2][0]), float(p[2][1])) for p in common}
    return ax, bx, ay, by, sorted(labels), labels


def _calibrate_bytes(data, suffix, page=0):
    """Hi-res tiled OCR of the sheet -> grid calibration dict, or None."""
    import numpy as np
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    if suffix == ".pdf":
        import fitz
        doc = fitz.open(stream=data, filetype="pdf")
        pg = doc[min(page, len(doc) - 1)]
        scale = OCR_RENDER_WIDTH / max(pg.rect.width, 1)
        pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale))
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        img = Image.open(io.BytesIO(data)).convert("RGB")
        if img.width < OCR_RENDER_WIDTH * 0.6:  # upscale small scans for OCR
            r = OCR_RENDER_WIDTH / img.width
            img = img.resize((int(img.width * r), int(img.height * r)))

    arr = np.array(img)
    H, W = arr.shape[:2]
    TILE, OV = 1300, 180
    tiles = [(ty, tx) for ty in range(0, H, TILE - OV)
             for tx in range(0, W, TILE - OV)]
    import random
    random.Random(0).shuffle(tiles)  # stratified-ish: cover the whole sheet early

    ocr = _ocr_engine()
    cands, fit, n = [], None, 0
    for ty, tx in tiles:
        tile = arr[ty:ty + TILE, tx:tx + TILE]
        if tile.size == 0 or tile.std() < 8:  # blank
            continue
        try:
            res, _ = _ocr_run(ocr, tile)
        except Exception:
            continue
        n += 1
        for item in (res or []):
            box, text = item[0], str(item[1]).strip()
            if not re.fullmatch(r"\d{1,2}", text):
                continue
            v = int(text)
            if not (1 <= v <= 36):
                continue
            bx_ = [p[0] for p in box]
            by_ = [p[1] for p in box]
            cands.append((v, tx + (min(bx_) + max(bx_)) / 2,
                          ty + (min(by_) + max(by_)) / 2,
                          max(by_) - min(by_)))
        # stop as soon as the grid is confidently locked in
        if n % 3 == 0 and cands:
            fit = _robust_fit(cands)
            if fit and len(fit[4]) >= 4:
                break
    if fit is None:
        fit = _robust_fit(cands)
    if fit is None:
        return None
    ax, bx, ay, by, found, labels = fit
    offs = []
    for v, (px, py) in labels.items():
        gx, gy = _grid_xy(v)
        offs.append((px - (ax * gx + bx), py - (ay * gy + by)))
    n = max(len(offs), 1)
    label_offset = (sum(o[0] for o in offs) / n, sum(o[1] for o in offs) / n)
    return {"transform": (ax, bx, ay, by), "found": found,
            "labels": {str(k): v for k, v in labels.items()},
            "label_offset": label_offset, "img_size": (W, H)}


def _grid_lines_1d(profile, n=7):
    """Find n equally-spaced strong lines in an ink projection (6x6 township
    grid = 7 lines). Returns (first, last) positions or None."""
    try:
        from scipy.signal import find_peaks
    except ImportError:
        return None
    import numpy as np
    if profile.max() <= 0:
        return None
    pk, _ = find_peaks(profile, prominence=profile.max() * 0.12,
                       distance=max(1, int(len(profile) * 0.04)))
    if len(pk) < n:
        return None
    pk = np.array(pk)
    best = None
    for i in range(len(pk)):
        for j in range(i + 1, len(pk)):
            d = (pk[j] - pk[i]) / (n - 1)
            if d < len(profile) * 0.07:
                continue
            exp = pk[i] + d * np.arange(n)
            ok, err = True, 0
            for e in exp:
                near = pk[np.argmin(np.abs(pk - e))]
                if abs(near - e) > d * 0.25:
                    ok = False
                    break
                err += abs(near - e)
            if ok and (best is None or err < best[2]):
                best = (pk[i], pk[j], err)
    return None if best is None else (float(best[0]), float(best[1]))


def _grid_support(profile, first, last, n=7):
    """How many of the n expected grid lines actually have an ink peak."""
    try:
        from scipy.signal import find_peaks
    except ImportError:
        return 0
    import numpy as np
    pk, _ = find_peaks(profile, prominence=profile.max() * 0.10,
                       distance=max(1, int(len(profile) * 0.03)))
    if len(pk) == 0:
        return 0
    d = (last - first) / (n - 1)
    return sum(1 for k in range(n)
               if np.min(np.abs(pk - (first + k * d))) <= d * 0.2)


def _anchor_lines(profile, d, n=7):
    """Partial-grid fallback: given the known section spacing d (from the other
    axis, since sections are square), find the grid start line that lines up
    the most detected lines. Handles townships where part of the grid is water
    or off-sheet (e.g. Cold Lake). Returns (first, last) or None."""
    try:
        from scipy.signal import find_peaks
    except ImportError:
        return None
    import numpy as np
    if profile.max() <= 0 or d <= 0:
        return None
    pk, pr = find_peaks(profile, prominence=profile.max() * 0.10,
                        distance=max(1, int(len(profile) * 0.03)))
    if len(pk) < 3:
        return None
    prom = pr["prominences"]
    best = None
    for i, p0 in enumerate(pk):
        if p0 + (n - 1) * d > len(profile) + d * 0.5:
            continue  # grid would run off the sheet
        count = 0
        for k in range(n):
            e = p0 + k * d
            if np.min(np.abs(pk - e)) <= d * 0.2:
                count += 1
        score = (count, prom[i])
        if best is None or score > best[0]:
            best = (score, float(p0))
    if best is None or best[0][0] < 3:
        return None
    p0 = best[1]
    return (p0, p0 + (n - 1) * d)


@st.cache_data(show_spinner=False)
def detect_grid_box(data, suffix, page=0):
    return _detect_grid_box_impl(data, suffix, page)


def _detect_grid_box_impl(data, suffix, page=0):
    """Find the 6x6 township grid box directly from the map lines (no OCR).
    The regular grid is a unique signature no legend panel has, robust to panel
    position. Returns a calibration dict like detect_section_grid, or None."""
    import numpy as np
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    try:
        if suffix == ".pdf":
            import fitz
            pg = fitz.open(stream=data, filetype="pdf")[0]
            scale = 2400 / max(pg.rect.width, 1)
            pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale))
            img = Image.frombytes("RGB", (pix.width, pix.height),
                                  pix.samples).convert("L")
        else:
            img = Image.open(io.BytesIO(data)).convert("L")
            if img.width < 1600:
                r = 2400 / img.width
                img = img.resize((int(img.width * r), int(img.height * r)))
        W, H = img.size
        a = np.array(img).astype("float32")
        ink = (a < 128).astype("float32")
        xprof, yprof = ink.sum(axis=0), ink.sum(axis=1)
        gx0 = _grid_lines_1d(xprof)
        gy0 = _grid_lines_1d(yprof)
        # Build candidate grids. Sections are square, so if one axis is
        # missing or disagrees (partial township, water, stand lines fooling
        # the detector), re-anchor it using the other axis's spacing.
        cands = []
        if gx0 and gy0:
            cands.append((gx0, gy0))
        if gx0:
            ay_ = _anchor_lines(yprof, (gx0[1] - gx0[0]) / 6.0)
            if ay_:
                cands.append((gx0, ay_))
        if gy0:
            ax_ = _anchor_lines(xprof, (gy0[1] - gy0[0]) / 6.0)
            if ax_:
                cands.append((ax_, gy0))
        best = None
        for cx, cy in cands:
            sxx = (cx[1] - cx[0]) / 6.0
            syy = (cy[1] - cy[0]) / 6.0
            if sxx <= 0 or syy <= 0 or not (0.85 < sxx / syy < 1.18):
                continue
            score = _grid_support(xprof, *cx) + _grid_support(yprof, *cy)
            if best is None or score > best[0]:
                best = (score, cx, cy)
        if best is None:
            return None
        gx, gy = best[1], best[2]
        left, right = gx
        top, bottom = gy
        sx = (right - left) / 6.0
        sy = (bottom - top) / 6.0
        if sx <= 0 or sy <= 0 or not (0.85 < sx / sy < 1.18):
            return None  # not a square township grid
        # pixel = ax*gx + bx with gx from _grid_xy (0.5..5.5), gx=0 at west edge
        return {"transform": (sx, left, sy, top), "found": list(range(1, 37)),
                "labels": {}, "label_offset": (0.0, 0.0),
                "img_size": (W, H), "method": "gridbox"}
    except Exception:
        return None


@st.cache_data(show_spinner="Reading the P3 sheet grid (first time per sheet)…")
def detect_section_grid(path_str, page=0):
    return _detect_section_grid_impl(path_str, page)


def _detect_section_grid_impl(path_str, page=0):
    """Calibration with a persistent sidecar file, so the OCR cost is paid once
    per map ever — restarts included. Sidecars live in 'P3 Maps/.calibration'."""
    import json
    path = Path(path_str)
    try:
        stat = path.stat()
        sig = [int(stat.st_size), int(stat.st_mtime), 4]  # v4: partial-grid support
    except Exception:
        sig = None
    calib_dir = P3_FOLDER / P3_CALIB_DIRNAME
    calib_file = calib_dir / f"{path.name}.p{page}.json"
    if sig and calib_file.exists():
        try:
            j = json.loads(calib_file.read_text())
            if j.get("sig") == sig:
                return j["result"]
        except Exception:
            pass
    data = path.read_bytes()
    # Primary: detect the township grid box from map lines (no OCR, robust).
    result = _detect_grid_box_impl(data, path.suffix.lower(), page)
    # Fallback: OCR the printed section numbers (slower, noisier on dense sheets).
    if result is None:
        result = _calibrate_bytes(data, path.suffix.lower(), page)
    if sig:
        try:
            calib_dir.mkdir(exist_ok=True)
            calib_file.write_text(json.dumps({"sig": sig, "result": result}))
        except Exception:
            pass  # read-only folder etc. — in-memory cache still applies
    return result


AVI_CODE_RE = re.compile(r"[A-Za-z][A-Za-z0-9]{1,7}(?:-[A-Za-z])?")


def _codeish(txt):
    """Keep AVI-style stand codes (C2ASw-U, A3A-U, B2A-H); drop the site/density
    tokens like 92-G and junk. Requires >=2 letters and a leading letter."""
    t = txt.strip()
    if not re.fullmatch(r"[A-Za-z][A-Za-z0-9\-]{1,8}", t):
        return False
    if re.fullmatch(r"\d{1,2}-[A-Za-z]", t):  # site line e.g. 92-G
        return False
    return len(re.findall(r"[A-Za-z]", t)) >= 2


def quarter_bbox_frac(sec, qs, transform, img_size, pad=0.30):
    """Fractional bbox (0-1) on the sheet for a section's quarter (or whole
    section if qs blank), from the OCR grid calibration."""
    ax, bx, ay, by = transform
    oW, oH = img_size
    gx, gy = _grid_xy(sec)
    dx = 0.25 if qs in ("NE", "SE") else (-0.25 if qs in ("NW", "SW") else 0.0)
    dy = -0.25 if qs in ("NE", "NW") else (0.25 if qs in ("SE", "SW") else 0.0)
    fx = (ax * (gx + dx) + bx) / oW
    fy = (ay * (gy + dy) + by) / oH
    q = 0.25 if qs in ("NE", "NW", "SE", "SW") else 0.5
    hx = abs(ax) / oW * (q + pad)
    hy = abs(ay) / oH * (q + pad)
    return (fx - hx, fy - hy, fx + hx, fy + hy)


def _union_bbox(boxes):
    xs0 = min(b[0] for b in boxes); ys0 = min(b[1] for b in boxes)
    xs1 = max(b[2] for b in boxes); ys1 = max(b[3] for b in boxes)
    return (max(0, xs0), max(0, ys0), min(1, xs1), min(1, ys1))


def detect_codes_in_bbox(data, suffix, page, bbox_frac):
    return _detect_codes_in_bbox_impl(data, suffix, page, bbox_frac)


def _detect_codes_in_bbox_impl(data, suffix, page, bbox_frac):
    """OCR AVI-style stand codes inside a fractional bbox of the sheet.
    Returns [(code, confidence)] sorted best-first. Renders only the clipped
    region at high DPI, so it's fast and memory-light."""
    import numpy as np
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    fx0, fy0, fx1, fy1 = bbox_frac
    if suffix == ".pdf":
        import fitz
        doc = fitz.open(stream=data, filetype="pdf")
        pg = doc[min(page, len(doc) - 1)]
        R = pg.rect
        clip = fitz.Rect(fx0 * R.width, fy0 * R.height, fx1 * R.width, fy1 * R.height)
        scale = 9600 / max(R.width, 1)
        pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        full = Image.open(io.BytesIO(data)).convert("RGB")
        W, H = full.size
        img = full.crop((int(fx0 * W), int(fy0 * H), int(fx1 * W), int(fy1 * H)))
        if max(img.size) < 2000:
            r = 2400 / max(img.size)
            img = img.resize((int(img.width * r), int(img.height * r)))
    arr = np.array(img)
    ocr = _ocr_engine()
    TILE, OV = 1100, 140
    found = {}
    for ty in range(0, arr.shape[0], TILE - OV):
        for tx in range(0, arr.shape[1], TILE - OV):
            t = arr[ty:ty + TILE, tx:tx + TILE]
            if t.size == 0 or t.std() < 6:
                continue
            try:
                res, _ = _ocr_run(ocr, t)
            except Exception:
                continue
            for it in (res or []):
                txt = str(it[1]).strip()
                cf = float(it[2]) if len(it) > 2 else 0.0
                if _codeish(txt) and (txt not in found or cf > found[txt]):
                    found[txt] = round(cf, 2)
    return sorted(found.items(), key=lambda x: -x[1])


def parse_ats_section(value):
    """Pull quarter + section out of an ATS string. Returns (qs, sec) or ('', None)."""
    mm = re.match(r"^(?:([A-Za-z]{2})-)?(\d{1,2})-(\d{1,3})-(\d{1,2})-[Ww]\d$",
                  str(value).strip(), re.IGNORECASE)
    if not mm:
        return "", None
    qs = (mm.group(1) or "").upper()
    sec = int(mm.group(2))
    if not (1 <= sec <= 36):
        return "", None
    return (qs if qs in {"NE", "NW", "SE", "SW"} else ""), sec


def section_center_frac(sec, qs=""):
    """Position of a section's centre on a township sheet (fractions of the grid,
    x from west, y from top). ATS grid: 6x6 serpentine, section 1 = SE corner."""
    row = (sec - 1) // 6          # 0 = south row
    pos = (sec - 1) % 6
    col = pos if row % 2 == 1 else 5 - pos   # column from west
    x = (col + 0.5) / 6
    y = (5 - row + 0.5) / 6
    q = 0.25 / 6                  # nudge toward the requested quarter
    if qs == "NE":
        x += q; y -= q
    elif qs == "NW":
        x -= q; y -= q
    elif qs == "SE":
        x += q; y += q
    elif qs == "SW":
        x -= q; y += q
    return x, y


@st.cache_data(show_spinner="Rendering P3 map…")
def render_p3_image(data, suffix, page=0):
    """Rasterize a P3 map (PDF page or image file) to a PIL image."""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None  # big scanned maps
    if suffix == ".pdf":
        import fitz  # PyMuPDF
        doc = fitz.open(stream=data, filetype="pdf")
        pg = doc[min(page, len(doc) - 1)]
        scale = min(3.0, 2400 / max(pg.rect.width, 1))
        pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale))
        return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return Image.open(io.BytesIO(data)).convert("RGB")


def crop_to_section(img, sec, qs, sections_across, margins):
    """Crop the sheet to a window centred on the section. margins = (l, r, t, b)
    fractions of the sheet occupied by border/legend outside the township grid."""
    ml, mr, mt, mb = margins
    W, H = img.size
    gx0, gy0 = W * ml, H * mt
    gw, gh = W * (1 - ml - mr), H * (1 - mt - mb)
    cx, cy = section_center_frac(sec, qs)
    px, py = gx0 + cx * gw, gy0 + cy * gh
    hw = (sections_across / 6) * gw / 2
    hh = (sections_across / 6) * gh / 2
    box = (max(0, px - hw), max(0, py - hh), min(W, px + hw), min(H, py + hh))
    return img.crop(tuple(int(v) for v in box))


@st.cache_data(show_spinner="Preparing P3 map…")
def p3_image_payload(data, suffix, page=0):
    """Rasterize a P3 map and return (base64 PNG data-uri, (width, height)).
    Rendered hi-res in grayscale: sharper when zoomed AND a smaller file
    than the old lower-res colour version (these sheets are line art)."""
    import base64
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    if suffix == ".pdf":
        import fitz
        doc = fitz.open(stream=data, filetype="pdf")
        pg = doc[min(page, len(doc) - 1)]
        scale = 4800 / max(pg.rect.width, 1)
        pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale))
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        img = Image.open(io.BytesIO(data))
    img = img.convert("L")
    maxdim = 5200
    if max(img.size) > maxdim:
        r = maxdim / max(img.size)
        img = img.resize((int(img.width * r), int(img.height * r)))
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    uri = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    return uri, img.size


def render_p3_section(ss):
    st.markdown("### 🗺️ P3 Map")
    if not P3_FOLDER.exists():
        st.caption('Folder "P3 Maps" not found next to map_editor.py — P3 viewer off.')
        return

    first_ats = ss.ats_text.split(",")[0].strip() if ss.ats_text else ""
    if "p3_query" not in ss:
        ss.p3_query = first_ats  # auto: first ATS intersected
    query = st.text_input(
        "ATS or P3 code", key="p3_query",
        placeholder="NE-20-48-11-W5 or P3:511048*",
        help="Autofilled with the first ATS the footprint intersects. Paste any "
             "other ATS from the list above to view its map.")
    if not query.strip():
        return

    code = ats_to_p3(query)
    if not code:
        st.warning("Could not read that input. Try NE-20-48-11-W5 or P3:511048*.")
        return

    matches = find_p3_files(code)
    if not matches:
        st.warning(f"No file containing P3 code {code} found in the P3 Maps folder.")
        return

    if len(matches) > 1:
        pick = st.selectbox("Multiple maps match — choose one:",
                            [p.name for p in matches], key=f"p3_pick_{code}")
        path = next(p for p in matches if p.name == pick)
    else:
        path = matches[0]

    st.caption(f"P3 {code} · {path.name}")
    data = path.read_bytes()
    suffix = path.suffix.lower()
    qs, sec = parse_ats_section(query)

    try:
        page = 0
        if suffix == ".pdf":
            import fitz
            npages = len(fitz.open(stream=data, filetype="pdf"))
            if npages > 1:
                page = st.number_input("PDF page", 1, npages, 1,
                                       key=f"p3_page_{code}") - 1
        uri, (W, H) = p3_image_payload(data, suffix, page)

        # Where is the section? Prefer OCR calibration from the big section
        # numbers printed on the sheet; fall back to blind grid math.
        calibrated = False
        found = []
        if sec:
            grid = detect_section_grid(str(path), page)
            if grid:
                ax, bx, ay, by = grid["transform"]
                oW, oH = grid["img_size"]
                labels = grid.get("labels", {})
                if str(sec) in labels:
                    # circle goes exactly on the printed section number
                    px0, py0 = labels[str(sec)]
                else:
                    # estimate where the number would be: grid position plus
                    # the average number-offset learned from detected sections
                    gx, gy = _grid_xy(sec)
                    ox, oy = grid.get("label_offset", (0, 0))
                    px0 = ax * gx + bx + ox
                    py0 = ay * gy + by + oy
                px = px0 * (W / oW)
                py = py0 * (H / oH)
                if 0 <= px <= W and 0 <= py <= H:
                    center = [H - py, px]
                    calibrated = True
                    found = grid["found"]
        if sec and calibrated:
            zoom = int(math.floor(math.log2(700 / (W / 2))))   # ~3 sections across
        elif sec:
            cx, cy = section_center_frac(sec, qs)
            center = [H - cy * H, cx * W]                      # y flips in CRS.Simple
            zoom = int(math.floor(math.log2(700 / (W / 2))))
        else:
            center = [H / 2, W / 2]
            zoom = int(math.floor(math.log2(min(700 / W, 620 / H))))

        # overlay toggle (only meaningful once the grid is calibrated)
        show_grid = False
        if calibrated:
            show_grid = st.toggle("Show section / quarter grid", value=True,
                                  key=f"p3grid_{code}")

        pm = folium.Map(location=center, zoom_start=zoom, crs="Simple",
                        tiles=None, min_zoom=-6, max_zoom=5, zoom_control=True)
        folium.raster_layers.ImageOverlay(image=uri, bounds=[[0, 0], [H, W]]).add_to(pm)

        def gpt(gx, gy):
            """grid coord -> folium CRS.Simple [lat, lng] on the payload image."""
            ax, bx, ay, by = grid["transform"]
            oW, oH = grid["img_size"]
            px = (ax * gx + bx) * (W / oW)
            py = (ay * gy + by) * (H / oH)
            return [H - py, px]

        if show_grid and calibrated:
            for gx in range(7):  # section lines
                folium.PolyLine([gpt(gx, 0), gpt(gx, 6)], color="#00B0FF",
                                weight=2, opacity=0.7).add_to(pm)
            for gy in range(7):
                folium.PolyLine([gpt(0, gy), gpt(6, gy)], color="#00B0FF",
                                weight=2, opacity=0.7).add_to(pm)
            for h in [i + 0.5 for i in range(6)]:  # quarter lines (dashed)
                folium.PolyLine([gpt(h, 0), gpt(h, 6)], color="#00B0FF",
                                weight=1, opacity=0.4, dash_array="4 6").add_to(pm)
                folium.PolyLine([gpt(0, h), gpt(6, h)], color="#00B0FF",
                                weight=1, opacity=0.4, dash_array="4 6").add_to(pm)

        if sec:
            folium.CircleMarker(center, radius=14, color="#FF3D00", weight=3,
                                fill=False,
                                tooltip=f"Section {sec}{' ' + qs if qs else ''}"
                                ).add_to(pm)
        st_folium(pm, height=620, use_container_width=True,
                  key=f"p3view_{code}_{path.name}_{page}", returned_objects=[])

    except ImportError:
        st.warning("PDF viewing needs PyMuPDF — run: pip install pymupdf")
    except Exception as e:
        st.warning(f"Could not display map ({e}).")
    st.download_button("⬇️ Download this P3 map", data, file_name=path.name,
                       key=f"p3_dl_{path.name}")


# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------

def init_state():
    ss = st.session_state
    ss.setdefault("chunks", None)            # GeoDataFrame partition of footprint
    ss.setdefault("footprint", None)         # 1-row GeoDataFrame, EPSG:4326
    ss.setdefault("selected_chunk", None)    # chunk_id or None
    ss.setdefault("processed_drawings", set())
    ss.setdefault("footprint_name", "")
    ss.setdefault("ats_text", "")
    ss.setdefault("ats_subset", None)  # GeoDataFrame of intersected ATS quarters (4326)
    ss.setdefault("chunk_history", [])  # (chunks, cut_lines) snapshots for Undo
    ss.setdefault("cut_lines", [])      # every cut line, in drawing order
    ss.setdefault("merges", [])         # merged stands (points inside each part)
    ss.setdefault("merge_nonce", 0)
    ss.setdefault("shadow_meas", [])    # shadow measurements (lat, lon, length m, bearing)
    ss.setdefault("shadow_clear", 0)
    ss.setdefault("shadow_on", False)
    ss.setdefault("base_stands", None)    # starting stands built from past assessments
    ss.setdefault("history", None)        # past stands near the footprint (4326)
    ss.setdefault("avi", None)            # AVI stands near the footprint (4326)
    ss.setdefault("hist_overlap", None)   # current past stands overlapping it
    ss.setdefault("master_saved", None)   # {"key", "added", "retired", "when"}
    ss.setdefault("work_mode", "✂️ Cut into stands")
    ss.setdefault("last_click_count", None)
    ss.setdefault("draw_seq", 0)
    ss.setdefault("flash", "")
    ss.setdefault("fma_list", [])
    ss.setdefault("region_raw", "")
    ss.setdefault("multi_region", False)
    ss.setdefault("p3_on", True)
    ss.setdefault("p3_op", 0.5)
    ss.setdefault("step", 1)
    ss.setdefault("show_summary", False)
    ss.setdefault("region_tda", "")
    ss.setdefault("p3_sheet", "")
    ss.setdefault("table_nonce", 0)


def drawing_hash(geojson_geom):
    return hashlib.md5(str(geojson_geom).encode()).hexdigest()


# ---------------------------------------------------------------------------
# Map construction
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _layer_params(params):
    """Extra WMS settings from layers.json. "{recent}" (or "{recent:N}") becomes
    the last 120 (or N) days up to today, e.g. for Sentinel-2 TIME."""
    out = {}
    for k, v in dict(params).items():
        if isinstance(v, str):
            m = re.fullmatch(r"\{recent(?::(\d+))?\}", v.strip())
            if m:
                today = datetime.date.today()
                start = today - datetime.timedelta(days=int(m.group(1) or 120))
                v = f"{start.isoformat()}/{today.isoformat()}"
        out[str(k)] = v
    return out


# Sentinel-2 (Copernicus, free account): newest image under 30% cloud, last 120 days
SENTINEL_DEFAULT = {
    "name": "Sentinel-2 (latest)", "type": "wms",
    "url": "https://sh.dataspace.copernicus.eu/ogc/wms/656344c3-b3d9-49f4-a10f-109fb5ca8e65",
    "layers": "TRUE_COLOR", "format": "image/jpeg", "version": "1.1.1",
    "attribution": "Copernicus Sentinel-2 (ESA)", "max_zoom": 16,
    "params": {"MAXCC": 30, "TIME": "{recent:120}", "PRIORITY": "mostRecent",
               "SHOWLOGO": False},
}


def load_custom_layers():
    """Optional custom basemaps from layers.json (and layers_*.json) next to map_editor.py.
    Format: [{"name": "...", "url": "...", "tms": false, "max_zoom": 20,
              "default": false}, ...]
    QGIS-style {-y} in the URL is converted automatically (implies TMS)."""
    import json
    files = [APP_DIR / "layers.json"] + sorted(APP_DIR.glob("layers_*.json"))
    raw = []
    for f in files:  # layers.json, plus any add-on files like layers_sentinel.json
        if not f.exists():
            continue
        try:
            got = json.loads(f.read_text())
            raw += got if isinstance(got, list) else [got]
        except Exception:
            continue
    if not any("sentinel" in str(i.get("name", "")).lower()
               or "copernicus" in str(i.get("url", "")).lower() for i in raw):
        raw.append(SENTINEL_DEFAULT)
    try:
        out = []
        for item in raw:
            url = str(item.get("url", "")).strip()
            if not url:
                continue
            kind = str(item.get("type", "xyz")).lower()
            tms = bool(item.get("tms", False))
            if "{-y}" in url:
                url = url.replace("{-y}", "{y}")
                tms = True
            out.append({"name": str(item.get("name", "Custom layer")).strip(),
                        "url": url, "tms": tms, "type": kind,
                        "layers": str(item.get("layers", "")),
                        "fmt": str(item.get("format", "image/jpeg")),
                        "version": str(item.get("version", "1.1.1")),
                        "max_zoom": int(item.get("max_zoom", 20)),
                        "attr": str(item.get("attribution",
                                             item.get("name", "Custom"))),
                        "default": bool(item.get("default", False)),
                        "params": _layer_params(item.get("params") or {})})
        return out
    except Exception:
        return []


from branca.element import MacroElement as _MacroElement
from jinja2 import Template as _Template


class _GroupScript(_MacroElement):
    """JS that runs every time the stands layer is refreshed (window.map is the
    live map). Used to arm/disarm the cut tool, tidy up finished cut lines and
    set the P3 overlay opacity without rebuilding the map."""
    _template = _Template("""
        {% macro script(this, kwargs) %}
        (function() { try { var map = window.map; if (!map) return;
            {{ this.code }}
        } catch (e) { console.log(e); } })();
        {% endmacro %}
    """)

    def __init__(self, code):
        super().__init__()
        self._name = "GroupScript"
        self.code = code


CUT_COLOR = "#00E5FF"

_JS_CLEAN_CUT_LINES = """
for (var k in map._layers) { var l = map._layers[k];
  if (l instanceof L.Polyline && !(l instanceof L.Polygon) && !l.feature
      && l.options && l.options.color === '%s') { map.removeLayer(l); } }
""" % CUT_COLOR

_JS_ARM_CUT = """
function drawing() { var a = document.querySelectorAll('.leaflet-draw-actions');
  for (var i = 0; i < a.length; i++) { if (a[i].offsetParent !== null) return true; }
  return false; }
function arm(n) { var b = document.querySelector('.leaflet-draw-draw-polyline');
  if (b && !drawing()) { b.click(); }
  else if (!b && n > 0) { setTimeout(function() { arm(n - 1); }, 250); } }
setTimeout(function() { arm(20); }, 150);
"""

_JS_DISARM_CUT = """
var links = document.querySelectorAll('.leaflet-draw-actions a');
for (var i = 0; i < links.length; i++) { var t = (links[i].title || '').toLowerCase();
  if (t.indexOf('cancel') >= 0 && links[i].offsetParent !== null) { links[i].click(); } }
"""


_JS_MAP_CSS = """
if (!document.getElementById('tda-map-css')) {
  var st = document.createElement('style'); st.id = 'tda-map-css';
  st.innerHTML =
    '.leaflet-control-measure h3, .leaflet-control-measure p, .leaflet-control-measure span,' +
    '.leaflet-control-measure .results, .leaflet-control-measure .group,' +
    '.leaflet-popup-content, .leaflet-popup-content p, .leaflet-popup-content h3,' +
    '.leaflet-control-layers label {color:#222 !important;}' +
    '.leaflet-control-measure a, .leaflet-popup-content a {color:#1565c0 !important;}' +
    '.p3-overlay img, img.p3-overlay {image-rendering: auto !important;}' +
    '.leaflet-control-zoom a, .leaflet-draw-actions a {background:#0b0f12 !important;' +
    ' color:#e6eaed !important; border-color:#26303a !important;}' +
    '.leaflet-control-zoom a:hover, .leaflet-draw-actions a:hover {background:#1F86B3 !important;' +
    ' color:#fff !important;}' +
    '.leaflet-draw-actions a {font:500 12px/30px "Source Sans Pro",Segoe UI,sans-serif !important;' +
    ' height:30px !important; padding:0 12px !important;}' +
    '.leaflet-draw-actions li:first-child a {border-radius:0 !important;}' +
    '.leaflet-draw-actions li:last-child a {border-radius:0 8px 8px 0 !important;}' +
    '.leaflet-bar {border:1px solid #26303a !important; border-radius:8px !important;' +
    ' overflow:hidden; box-shadow:0 2px 10px rgba(0,0,0,.45) !important;}' +
    '.leaflet-draw-toolbar a {background-color:#f1f3f4 !important; filter:invert(.94) hue-rotate(180deg);}';
  document.head.appendChild(st); }
if (!document.getElementById('tda-map-fill')) {
  // map grows with the window (outer page sets this frame's height)
  var sf = document.createElement('style'); sf.id = 'tda-map-fill';
  sf.innerHTML = '#map_div {height: 100vh !important;} .folium-map {height: 100% !important;}';
  document.head.appendChild(sf);
  if (window.ResizeObserver) {
    new ResizeObserver(function() { map.invalidateSize(); }).observe(document.body);
  }
  setTimeout(function() { map.invalidateSize(); }, 50);
}
"""

_JS_SHADOW = """
var SH_ON = %s, SH_CLEAR = %d;
if (!map._tdaSh) {
  map._tdaSh = {pts: [], layers: [], clear: -1, on: false};
  map.on('click', function(e) {
    var s = map._tdaSh; if (!s.on) return;
    s.pts.push(e.latlng);
    s.layers.push(L.circleMarker(e.latlng, {radius: 5, color: '#00E5FF', weight: 2,
      fillColor: '#fff', fillOpacity: 1, interactive: false}).addTo(map));
    if (s.pts.length === 2) {
      var pl = L.polyline(s.pts, {color: '#00E5FF', weight: 3, dashArray: '6 4',
        interactive: false}).addTo(map);
      pl.feature = {type: 'Feature', properties: {shadow: true}};
      s.layers.push(pl); s.pts = [];
      map.fire('draw:edited', {layer: pl});
    }
  });
}
var s = map._tdaSh;
s.on = SH_ON;
if (s.clear !== SH_CLEAR || !SH_ON) {
  s.layers.forEach(function(l) { map.removeLayer(l); });
  s.layers = []; s.pts = []; s.clear = SH_CLEAR;
}
map.getContainer().style.cursor = SH_ON ? 'crosshair' : '';
"""

_JS_BASEMAP = """
var BASES = %s, BELIEF = %s;
function tdaBase() {
  var found = null;
  for (var k in map._layers) { var l = map._layers[k];
    if (l instanceof L.TileLayer && l._url) {
      for (var i = 0; i < BASES.length; i++) {
        if (l._url.indexOf(BASES[i][0]) >= 0) { found = BASES[i][1]; } } } }
  return found;
}
function tdaReport(name) {
  if (!name) return;
  var mk = L.marker(map.getCenter());
  mk.feature = {type: 'Feature', properties: {basemap: name}};
  map.fire('draw:edited', {layer: mk});
}
if (!map._tdaBaseInit) {
  map._tdaBaseInit = true;
  map._tdaLast = BELIEF;
  var tdaCheck = function() { setTimeout(function() {
    var c = tdaBase();
    if (c && c !== map._tdaLast) { map._tdaLast = c; tdaReport(c); } }, 150); };
  map.on('baselayerchange', tdaCheck);
  map.on('layeradd layerremove', function(e) {
    if (e.layer instanceof L.TileLayer) { tdaCheck(); } });
}
var cur = tdaBase();
if (cur && cur !== BELIEF) { map._tdaLast = cur; setTimeout(function() { tdaReport(cur); }, 300); }
"""

_JS_EDIT_LINES = """
if (window._tdaCut) { window._tdaCut.forEach(function(l) { map.removeLayer(l); }); }
window._tdaCut = [];
var LINES = %s;
LINES.forEach(function(coords, i) {
  var pl = L.polyline(coords, {color: '#FFEB3B', weight: 4, opacity: 0.95, interactive: false});
  pl.feature = {type: 'Feature', properties: {cut_index: i}};
  pl.addTo(map);
  window._tdaCut.push(pl);
  coords.forEach(function(c, j) {
    var mk = L.marker(c, {draggable: true, autoPan: true, zIndexOffset: 1000,
      icon: L.divIcon({className: '', iconSize: [18, 18], iconAnchor: [9, 9],
        html: '<div style="width:18px;height:18px;border-radius:9px;background:#fff;' +
              'border:3px solid #FFB300;box-shadow:0 0 4px rgba(0,0,0,.7);cursor:move"></div>'})});
    mk.on('drag', function(e) {
      var ll = pl.getLatLngs(); ll[j] = e.target.getLatLng(); pl.setLatLngs(ll); });
    mk.on('dragend', function() { map.fire('draw:edited', {layer: pl}); });
    mk.addTo(map);
    window._tdaCut.push(mk);
  });
});
"""


def basemap_catalog():
    """[(url fragment, layer name), ...] for every basemap, and the default one."""
    custom = load_custom_layers()
    cat = [("openstreetmap", "Streets"),
           ("server.arcgisonline.com/ArcGIS/rest/services/World_Imagery", "Satellite")]
    for lyr in custom:
        frag = re.split(r"[{?]", re.sub(r"^https?://", "", lyr["url"]))[0]
        cat.append((frag, lyr["name"]))
    for v in wayback_layers():
        cat.append((f"MapServer/tile/{v['rel']}/", v["name"]))
    defaults = [c["name"] for c in custom if c["default"]]
    return cat, (defaults[-1] if defaults else "Satellite")


def imagery_kind(name):
    n = str(name).lower()
    if "maxar" in n:
        return "maxar"
    if "sentinel" in n or "copernicus" in n:
        return "sentinel"
    if re.match(r"esri (\d{4}-\d{2}-\d{2} \(captured\)|release)", n):
        return "wayback"
    if n == "satellite" or "esri" in n:
        return "esri"
    if "street" in n or "osm" in n or "topo" in n:
        return "map"
    return "manual"


def chunk_style(row, selected_id):
    if row["chunk_id"] == selected_id:
        return {"color": "#FF9800", "weight": 3, "fillColor": "#FF9800", "fillOpacity": 0.35}
    if row["filled"]:
        return {"color": "#2e7d32", "weight": 2, "fillColor": "#4CAF50", "fillOpacity": 0.25}
    return {"color": "#c62828", "weight": 2, "fillColor": "#f44336", "fillOpacity": 0.20}


def build_base_map(footprint, ats_subset=None, p3_overlay=None,
                   canopy_layers=None, hover_grid=None, history=None, avi=None,
                   wayback=None, esri_maxz=None):
    """Everything that does NOT change while you cut and fill stands. It only
    rebuilds when a layer is switched on/off in the sidebar, so the map no
    longer jumps back to the footprint after every click."""
    bounds = footprint.total_bounds
    center = [(bounds[1] + bounds[3]) / 2, (bounds[0] + bounds[2]) / 2]
    # Small footprints open zoomed in past 18, and Leaflet greys out any layer
    # whose max zoom is lower than the map's. Allow every basemap to zoom to
    # MAP_MAX_ZOOM (tiles upscale past their native detail instead of vanishing).
    MAP_MAX_ZOOM = 22
    m = folium.Map(location=center, zoom_start=15, tiles=None, max_zoom=MAP_MAX_ZOOM)

    custom = load_custom_layers()
    default_base = basemap_catalog()[1]  # only this one loads at start

    def _add_custom(lyr):
        if lyr["type"] == "wms":
            folium.raster_layers.WmsTileLayer(
                url=lyr["url"], layers=lyr["layers"], fmt=lyr["fmt"],
                version=lyr["version"], transparent=False, name=lyr["name"],
                attr=lyr["attr"], overlay=False, control=True,
                max_zoom=MAP_MAX_ZOOM, show=lyr["name"] == default_base,
                **lyr.get("params", {})).add_to(m)
        else:
            folium.TileLayer(tiles=lyr["url"], name=lyr["name"], attr=lyr["attr"],
                             tms=lyr["tms"], max_zoom=MAP_MAX_ZOOM,
                             max_native_zoom=min(lyr["max_zoom"], MAP_MAX_ZOOM),
                             show=lyr["name"] == default_base).add_to(m)

    folium.TileLayer("OpenStreetMap", name="Streets", max_zoom=MAP_MAX_ZOOM,
                     max_native_zoom=19, show=default_base == "Streets").add_to(m)
    for lyr in [c for c in custom if not c["default"]]:
        _add_custom(lyr)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery", name="Satellite",
        max_zoom=MAP_MAX_ZOOM, max_native_zoom=int(esri_maxz or 19),
        show=default_base == "Satellite").add_to(m)
    for lyr in [c for c in custom if c["default"]]:
        _add_custom(lyr)
    # historical Esri imagery, newest first; past its deepest real zoom the
    # last real tile is stretched instead of showing grey placeholder tiles
    for v in (wayback or []):
        folium.TileLayer(tiles=WAYBACK_TILE.format(rel=v["rel"]), name=v["name"],
                         attr="Esri World Imagery Wayback", max_zoom=MAP_MAX_ZOOM,
                         max_native_zoom=int(v.get("maxz") or 17), show=False).add_to(m)

    if p3_overlay:
        for ov in (p3_overlay if isinstance(p3_overlay, list) else [p3_overlay]):
            if "tiles" in ov:   # live tiles cut from the original scan
                folium.TileLayer(
                    tiles=ov["tiles"], attr="P3", name="P3 sheet", overlay=True,
                    control=False, opacity=0.5, max_zoom=MAP_MAX_ZOOM,
                    max_native_zoom=MAP_MAX_ZOOM, class_name="p3-overlay",
                    bounds=ov["bounds"], z_index=50, keep_buffer=6,
                    update_when_zooming=False).add_to(m)
                continue
            if "bounds" in ov:
                bnds = ov["bounds"]
            else:
                corners = ov["corners_ll"]
                lats = [c[1] for c in corners]
                lons = [c[0] for c in corners]
                bnds = [[min(lats), min(lons)], [max(lats), max(lons)]]
            folium.raster_layers.ImageOverlay(
                image=ov["uri"],
                bounds=bnds,
                opacity=0.5, name="P3 sheet", class_name="p3-overlay",
                control=False).add_to(m)

    for name, ov in (canopy_layers or []):
        if ov:
            folium.raster_layers.ImageOverlay(
                image=ov[0], bounds=ov[1], opacity=0.6, name=name,
                control=False).add_to(m)

    if hover_grid:
        folium.GeoJson(
            hover_grid, name="Canopy height (hover)", control=False,
            style_function=lambda f: {"fillColor": "#ffffff", "fillOpacity": 0.0,
                                      "color": "#66ccff", "weight": 0.4, "opacity": 0.35},
            highlight_function=lambda f: {"fillOpacity": 0.25, "weight": 1.5,
                                          "color": "#ffffff", "fillColor": "#ffcc00"},
            tooltip=folium.GeoJsonTooltip(fields=["h"], aliases=["Height:"],
                                          sticky=True)).add_to(m)

    if ats_subset is not None and not ats_subset.empty:
        folium.GeoJson(
            ats_subset.__geo_interface__, name="ATS quarters",
            style_function=lambda f: {"color": "#FFD54F", "weight": 1.5,
                                      "fill": False, "dashArray": "2 6"},
            tooltip=folium.GeoJsonTooltip(fields=["ats_label"], labels=False),
        ).add_to(m)

    if history is not None and not history.empty:
        h = history.copy()
        h["Past"] = h.apply(lambda r: " · ".join(x for x in [
            _txt(r.get("AVI")).splitlines()[0] if _txt(r.get("AVI")) else "",
            _txt(r.get("Project_Co")),
            (pd.Timestamp(r["Add_Date"]).strftime("%Y-%m-%d")
             if "Add_Date" in r and not pd.isna(r["Add_Date"]) else ""),
            ("retired " + pd.Timestamp(r["Drop_Date"]).strftime("%Y-%m-%d")
             if "Drop_Date" in r and not pd.isna(r["Drop_Date"]) else ""),
        ] if x), axis=1)
        h["_ret"] = h["Drop_Date"].notna() if "Drop_Date" in h else False
        past = folium.FeatureGroup(name="Past assessments")
        folium.GeoJson(
            h[["Past", "_ret", "geometry"]].__geo_interface__, control=False,
            style_function=lambda f: (
                {"color": "#B0BEC5", "weight": 1, "fill": False, "dashArray": "1 5"}
                if f["properties"]["_ret"] else
                {"color": "#64B5F6", "weight": 2, "fill": False, "dashArray": "6 3"}),
            tooltip=folium.GeoJsonTooltip(fields=["Past"], labels=False),
        ).add_to(past)
        # AVI code written on each current past stand, so old calls show at a glance
        import html as _html
        for _, r in h[~h["_ret"].astype(bool)].iterrows():
            plab = _txt(r.get("AVI")).splitlines()[0].strip() if _txt(r.get("AVI")) else ""
            if not plab or r.geometry is None or r.geometry.is_empty:
                continue
            pt = r.geometry.representative_point()
            folium.Marker(
                [pt.y, pt.x], interactive=False,
                icon=folium.DivIcon(icon_size=(0, 0), icon_anchor=(0, 0), html=(
                    "<div style='transform:translate(-50%,-50%);white-space:nowrap;"
                    "pointer-events:none;font:italic 600 11px Arial,sans-serif;"
                    "color:#BBDEFB;text-shadow:0 0 3px #000,0 0 3px #000,0 0 2px #000'>"
                    f"{_html.escape(plab)}</div>"))).add_to(past)
        past.add_to(m)

    if avi is not None and len(avi):
        # AVI stands: purple outlines with the AVI call written on each
        import html as _html
        av = folium.FeatureGroup(name="AVI stands")
        folium.GeoJson(
            avi[["Label", "Info", "geometry"]].__geo_interface__, control=False,
            style_function=lambda f: {"color": "#CE93D8", "weight": 1.5, "fill": False},
            tooltip=folium.GeoJsonTooltip(fields=["Info"], labels=False),
        ).add_to(av)
        for _, r in avi.iterrows():
            if not r["Label"] or r.geometry is None or r.geometry.is_empty:
                continue
            if "lx" in avi.columns and pd.notna(r.get("lx")):
                ly, lx = float(r["ly"]), float(r["lx"])
            else:
                pt = r.geometry.representative_point()
                ly, lx = pt.y, pt.x
            folium.Marker(
                [ly, lx], interactive=False,
                icon=folium.DivIcon(icon_size=(0, 0), icon_anchor=(0, 0), html=(
                    "<div style='transform:translate(-50%,-50%);white-space:nowrap;"
                    "pointer-events:none;font:600 11px Arial,sans-serif;"
                    "color:#F3E5F5;text-shadow:0 0 3px #4A148C,0 0 3px #000,0 0 2px #000'>"
                    f"{_html.escape(r['Label'])}</div>"))).add_to(av)
        av.add_to(m)

    folium.GeoJson(
        footprint.__geo_interface__, name="Footprint",
        style_function=lambda f: {"color": "#FFFFFF", "weight": 3, "fill": False,
                                  "dashArray": "6 4"}).add_to(m)

    # cut tool is always on the map; the stands layer arms/disarms it
    Draw(draw_options={"polyline": {"shapeOptions": {"color": CUT_COLOR, "weight": 3}},
                       "polygon": False, "rectangle": False, "circle": False,
                       "marker": False, "circlemarker": False},
         edit_options={"edit": False, "remove": False}).add_to(m)

    MeasureControl(primary_length_unit="meters", secondary_length_unit="kilometers",
                   primary_area_unit="hectares").add_to(m)
    folium.LayerControl().add_to(m)
    m.fit_bounds([[bounds[1], bounds[0]], [bounds[3], bounds[2]]])
    return m


def build_stands_group(chunks, selected_id, cut_mode, p3_opacity=None, seq=0,
                       cut_lines=None, adjust=False, shadow_on=False, shadow_clear=0,
                       active_base=None):
    """The part of the map that changes: stand polygons + numbers, plus the
    small scripts that keep the cut tool ready. Swapped in place, no reload."""
    fg = folium.FeatureGroup(name="Stands", control=False)
    for _, row in chunks.iterrows():
        style = chunk_style(row, selected_id)
        tip = (f"Stand {int(row['chunk_id'])} · {row['area_ha']:.3f} ha"
               + (f" · {row['avi']}" if row["avi"] else "")
               + (" · done" if row["filled"] else ""))
        folium.GeoJson(
            gpd.GeoSeries([row.geometry], crs=DISPLAY_EPSG).__geo_interface__,
            style_function=lambda f, s=style: s, tooltip=tip).add_to(fg)
        try:
            p = row.geometry.representative_point()
            folium.Marker(
                [p.y, p.x], tooltip=None if shadow_on else tip, interactive=not shadow_on,
                icon=folium.DivIcon(icon_size=(22, 22), icon_anchor=(11, 11), html=(
                    '<div style="width:22px;height:22px;border-radius:11px;'
                    'background:rgba(0,0,0,.65);color:#fff;font:600 12px sans-serif;'
                    'display:flex;align-items:center;justify-content:center;'
                    'border:1px solid #fff">%d</div>' % int(row["chunk_id"])))).add_to(fg)
        except Exception:
            pass

    import json as _json
    lines_js = _json.dumps([[[round(y, 7), round(x, 7)] for x, y in ln.coords]
                            for ln in (cut_lines or [])]) if adjust else "[]"
    if shadow_on:
        lines_js = "[]"
    armed = cut_mode and not adjust and not shadow_on
    code = _JS_CLEAN_CUT_LINES + (_JS_ARM_CUT if armed else _JS_DISARM_CUT)
    code += _JS_EDIT_LINES % lines_js
    code += _JS_SHADOW % ("true" if shadow_on else "false", int(shadow_clear))
    cat, default_base = basemap_catalog()
    code += _JS_BASEMAP % (_json.dumps([[f, n] for f, n in cat]),
                           _json.dumps(active_base or default_base))
    code += _JS_MAP_CSS
    if p3_opacity is not None:
        code += ("for (var k in map._layers) { var l = map._layers[k];"
                 " if ((l instanceof L.ImageOverlay || l instanceof L.TileLayer)"
                 " && l.options.className === 'p3-overlay')"
                 " { l.setOpacity(%s); } }" % float(p3_opacity))
    code += "/* %d */" % int(seq)   # forces a refresh after every cut attempt
    _GroupScript(code).add_to(fg)
    return fg


# ---------------------------------------------------------------------------
# Attribute form for the selected chunk
# ---------------------------------------------------------------------------

_P3_SYMS = sorted([("Sw", "Sw"), ("Sb", "Sb"), ("Fb", "Fb"), ("Fd", "Fd"),
                   ("Lt", "Lt"), ("Pb", "Pb"), ("Po", "Pb"), ("Bw", "Bw"),
                   ("Aw", "Aw"), ("Pl", "P"), ("Pj", "P"), ("A", "Aw"),
                   ("P", "P"), ("L", "Lt"), ("S", "Sw"), ("F", "Fb")],
                  key=lambda s: -len(s[0]))
_P3_DENS = {"A": 18, "B": 40, "C": 60, "D": 85}


def parse_p3_code(code):
    """Old P3/AVI code -> {density letter, species list}. e.g. C2ASw -> Aw+Sw."""
    t = re.sub(r"-[A-Za-z]$", "", str(code).strip())
    dens = t[0].upper() if t and t[0].upper() in _P3_DENS else ""
    body = t[1:] if dens else t
    body = re.sub(r"^[0-9IOol]+", "", body)  # strip height digit (+ OCR I/O/l)
    sp, i = [], 0
    while i < len(body):
        for sym, mapped in _P3_SYMS:
            if body[i:i + len(sym)].lower() == sym.lower():
                sp.append(mapped)
                i += len(sym)
                break
        else:
            i += 1
    seen = []
    for s in sp:
        if s not in seen:
            seen.append(s)
    return {"density": dens, "species": seen}


def georeference_p3(path, ats):
    """Fit a grid-space -> lat/lon affine for a P3 sheet, using the OCR'd
    section numbers matched to their real ATS section centroids. Returns dict
    with the sheet image (data-uri), its geographic corner bounds, and a
    rotation, or None. Loosely accurate: good for visual cross-reference."""
    grid = detect_section_grid(str(path), 0)
    if not grid or ats is None:
        return None
    code = ats_to_p3(path.name)
    m = re.search(r"(\d)(\d{2})(\d{3})", str(code) if code else "")
    if not m:
        return None
    mer, rge, twp = int(m.group(1)), int(m.group(2)), int(m.group(3))
    sec_f = _find_field(ats, ["SEC", "SECTION"])
    twp_f = _find_field(ats, ["TWP", "TOWNSHIP"])
    rge_f = _find_field(ats, ["RGE", "RANGE"])
    mer_f = _find_field(ats, ["M", "MER", "MERIDIAN"])
    if not all([sec_f, twp_f, rge_f]):
        return None
    import numpy as np

    def as_int(v):
        mm = re.search(r"\d+", str(v))
        return int(mm.group(0)) if mm else None

    sub = ats[(ats[twp_f].map(as_int) == twp) & (ats[rge_f].map(as_int) == rge)]
    if mer_f is not None:
        sub = sub[sub[mer_f].map(as_int) == mer]
    if sub.empty:
        return None
    cent = sub.to_crs(epsg=4326).geometry.centroid
    sub = sub.assign(_lon=cent.x, _lat=cent.y, _sec=sub[sec_f].map(as_int))
    # average duplicate quarter rows to one centroid per section
    persec = sub.groupby("_sec")[["_lon", "_lat"]].mean()

    ax, bx, ay, by = grid["transform"]
    oW, oH = grid["img_size"]
    G, LL = [], []
    for sec in grid["found"]:
        if sec in persec.index:
            gx, gy = _grid_xy(sec)
            G.append([gx, gy])
            LL.append([persec.loc[sec, "_lon"], persec.loc[sec, "_lat"]])
    if len(G) < 2:
        return None
    G = np.array(G)
    LL = np.array(LL)

    # fit lon = a*gx + b*gy + c ; lat = d*gx + e*gy + f (full affine)
    A = np.hstack([G, np.ones((len(G), 1))])
    (clon, *_), (clat, *_) = (np.linalg.lstsq(A, LL[:, 0], rcond=None),
                              np.linalg.lstsq(A, LL[:, 1], rcond=None))
    plon = np.linalg.lstsq(A, LL[:, 0], rcond=None)[0]
    plat = np.linalg.lstsq(A, LL[:, 1], rcond=None)[0]

    def g2ll(gx, gy):
        return (float(plon[0] * gx + plon[1] * gy + plon[2]),
                float(plat[0] * gx + plat[1] * gy + plat[2]))

    # Use the EXACT same sharp image the P3 viewer uses (full 4800px payload,
    # cached). The four IMAGE corners map to grid coords via the calibration,
    # so the whole sheet is placed correctly and stays pixel-sharp.
    uri, (imgW, imgH) = p3_image_payload(path.read_bytes(), path.suffix.lower(), 0)
    # image pixel (0,0)=top-left .. (imgW,imgH)=bottom-right, in the SAME space
    # as the calibration transform (oW,oH). Scale calibration to the payload:
    sx, sy = imgW / oW, imgH / oH

    def px_to_grid(px, py):
        return (px / sx - bx) / ax, (py / sy - by) / ay

    # grid coords at the four image corners
    tl = px_to_grid(0, 0)
    tr = px_to_grid(imgW, 0)
    br = px_to_grid(imgW, imgH)
    bl = px_to_grid(0, imgH)
    corners_ll = [g2ll(*tl), g2ll(*tr), g2ll(*br), g2ll(*bl)]  # TL,TR,BR,BL
    # township grid (sections area, no legend/border) in payload pixels + lat/lon
    xs = sorted([(ax * 0 + bx) * sx, (ax * 6 + bx) * sx])
    ys = sorted([(ay * 0 + by) * sy, (ay * 6 + by) * sy])
    grid_box = (max(0, int(xs[0])), max(0, int(ys[0])),
                min(imgW, int(round(xs[1]))), min(imgH, int(round(ys[1]))))
    grid_ll = [g2ll(*px_to_grid(grid_box[0], grid_box[1])),
               g2ll(*px_to_grid(grid_box[2], grid_box[1])),
               g2ll(*px_to_grid(grid_box[2], grid_box[3])),
               g2ll(*px_to_grid(grid_box[0], grid_box[3]))]
    return {"uri": uri, "corners_ll": corners_ll, "grid_box": grid_box, "grid_ll": grid_ll}


def _png(img):
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


@st.cache_data(show_spinner="Sharpening the P3 sheet…")
def p3_sheet_layers(path_str, sig, clip_to_grid, fp_bounds, buffer_m=800):
    """Images to lay on the map for one P3 sheet: [(png bytes, [[s, w], [n, e]])].

    1. The whole sheet (or just its section grid when several sheets sit side by
       side) at the normal 4800 px detail, with a see-through hole around the
       footprint.
    2. That hole filled with the scan at full detail, so the area you work in
       stays sharp when zoomed right in.
    fp_bounds = footprint (minlon, minlat, maxlon, maxlat)."""
    import base64, math
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    path = Path(path_str)
    ov = georeference_p3_cached(path_str, sig)
    if not ov:
        return None
    pay = Image.open(io.BytesIO(base64.b64decode(ov["uri"].split(",", 1)[1]))).convert("L")
    W, H = pay.size
    if clip_to_grid and ov.get("grid_box"):
        box, corners = tuple(ov["grid_box"]), ov["grid_ll"]
    else:
        box, corners = (0, 0, W, H), ov["corners_ll"]
    lons = [c[0] for c in corners]
    lats = [c[1] for c in corners]
    w_, e_, s_, n_ = min(lons), max(lons), min(lats), max(lats)
    bx0, by0, bx1, by1 = box
    base = pay.crop(box)

    def to_px(lon, lat):  # same straight-line placement the map uses
        return (bx0 + (lon - w_) / (e_ - w_) * (bx1 - bx0),
                by0 + (n_ - lat) / (n_ - s_) * (by1 - by0))

    def to_ll(px, py):
        return (w_ + (px - bx0) / (bx1 - bx0) * (e_ - w_),
                n_ - (py - by0) / (by1 - by0) * (n_ - s_))

    out = []
    detail = None
    try:
        mnx, mny, mxx, mxy = fp_bounds
        dlat = buffer_m / 111320.0
        dlon = dlat / max(math.cos(math.radians((mny + mxy) / 2)), 0.2)
        x0, y0 = to_px(mnx - dlon, mxy + dlat)
        x1, y1 = to_px(mxx + dlon, mny - dlat)
        x0, x1 = int(max(bx0, math.floor(x0))), int(min(bx1, math.ceil(x1)))
        y0, y1 = int(max(by0, math.floor(y0))), int(min(by1, math.ceil(y1)))
        if x1 - x0 > 4 and y1 - y0 > 4:
            data = path.read_bytes()
            if path.suffix.lower() == ".pdf":
                import fitz
                doc = fitz.open(stream=data, filetype="pdf")
                pg = doc[0]
                pay_scale = W / pg.rect.width          # payload px per PDF point
                native = max([im[2] for im in pg.get_images(full=True)] or [0]) / pg.rect.width
                hi = min(max(native, pay_scale * 2), pay_scale * 4)
                clip = fitz.Rect(x0 / pay_scale, y0 / pay_scale, x1 / pay_scale, y1 / pay_scale)
                hi = min(hi, math.sqrt(60e6 / max(clip.width * clip.height, 1)))  # keep it light
                if hi > pay_scale * 1.2:
                    pix = pg.get_pixmap(matrix=fitz.Matrix(hi, hi), clip=clip,
                                        colorspace=fitz.csGRAY)
                    detail = Image.frombytes("L", (pix.width, pix.height), pix.samples)
            else:
                orig = Image.open(io.BytesIO(data)).convert("L")
                r = orig.width / W
                if r > 1.2:
                    detail = orig.crop((int(x0 * r), int(y0 * r), int(x1 * r), int(y1 * r)))
    except Exception:
        detail = None

    if detail is not None:
        hole = base.convert("LA")
        alpha = hole.getchannel("A")
        alpha.paste(0, (x0 - bx0, y0 - by0, x1 - bx0, y1 - by0))
        hole.putalpha(alpha)
        out.append((_png(hole), [[s_, w_], [n_, e_]]))
        (dw, dn), (de, ds) = to_ll(x0, y0), to_ll(x1, y1)
        out.append((_png(detail), [[ds, dw], [dn, de]]))
    else:
        out.append((_png(base), [[s_, w_], [n_, e_]]))
    return out


@st.cache_data(show_spinner=False)
def georeference_p3_cached(path_str, sig):
    """Cached georeference so adjusting the overlay opacity doesn't recompute."""
    return georeference_p3(Path(path_str), load_ats_layer())


# ---------------------------------------------------------------------------
# P3 species detection (runs in the background after upload so clicking a
# stand never freezes the app). Results are kept per ATS quarter.
# ---------------------------------------------------------------------------

_SPECIES = _SHARED["species"]          # (sheet_path, sec, qs) -> [(code, conf), ...]
_SPECIES_RUNNING = _SHARED["running"]
_SPECIES_LOCK = _SHARED["lock"]


def _quarter_jobs(labels):
    """ATS labels -> list of (sheet_path, section, quarter) that have a P3 sheet."""
    jobs = []
    for lab in labels:
        code = ats_to_p3(lab)
        qs, sec = parse_ats_section(lab)
        if not code or sec is None:
            continue
        files = find_p3_files(code)
        if files:
            jobs.append((str(files[0]), sec, qs))
    return jobs


def _quarter_codes_impl(path_str, sec, qs):
    grid = _detect_section_grid_impl(path_str, 0)
    if not grid:
        return []
    bbox = quarter_bbox_frac(sec, qs, grid["transform"], grid["img_size"])
    p = Path(path_str)
    return _detect_codes_in_bbox_impl(p.read_bytes(), p.suffix.lower(), 0, bbox)


def start_species_warmup(labels):
    """Read species codes for these ATS quarters in a background thread."""
    with _SPECIES_LOCK:
        jobs = [j for j in _quarter_jobs(labels)
                if j not in _SPECIES and j not in _SPECIES_RUNNING]
        _SPECIES_RUNNING.update(jobs)
    if not jobs:
        return

    def work():
        for job in jobs:
            try:
                res = _quarter_codes_impl(*job)
            except Exception:
                res = []
            with _SPECIES_LOCK:
                _SPECIES[job] = res
                _SPECIES_RUNNING.discard(job)

    threading.Thread(target=work, daemon=True).start()


def stand_ats_labels(geom_4326):
    """ATS quarters a stand actually overlaps (uses the footprint's ATS subset)."""
    sub = st.session_state.get("ats_subset")
    if sub is None or getattr(sub, "empty", True):
        ats = load_ats_layer()
        return ats_query(geom_4326, ats)[0] if ats is not None else []
    labs = []
    for _, r in sub[sub.geometry.intersects(geom_4326)].iterrows():
        try:
            if r.geometry.intersection(geom_4326).area > 0:
                labs.append(r["ats_label"])
        except Exception:
            labs.append(r["ats_label"])
    return sorted(set(labs))


def _detect_stand_codes(geom_4326):
    """Codes from the quarters this stand overlaps. Returns (codes, pending, has_sheet)."""
    jobs = _quarter_jobs(stand_ats_labels(geom_4326))
    if not jobs:
        return [], False, False
    found, pending = {}, False
    with _SPECIES_LOCK:
        for job in jobs:
            if job not in _SPECIES:
                pending = True
                continue
            for cd, cf in _SPECIES[job]:
                if cd not in found or cf > found[cd]:
                    found[cd] = cf
        missing = [j for j in jobs if j not in _SPECIES and j not in _SPECIES_RUNNING]
    if missing:
        start_species_warmup(stand_ats_labels(geom_4326))
    return sorted(found.items(), key=lambda x: -x[1]), pending, True


def detect_stand_profile(geom_4326):
    """Species list (ranked by frequency) + modal crown density for one stand."""
    codes, pending, has_sheet = _detect_stand_codes(geom_4326)
    from collections import Counter
    sp_count, dens_count = Counter(), Counter()
    for code, conf in codes:
        p = parse_p3_code(code)
        for s in p["species"]:
            sp_count[s] += 1
        if p["density"]:
            dens_count[p["density"]] += 1
    dens_letter = dens_count.most_common(1)[0][0] if dens_count else ""
    return {"codes": codes, "species_ranked": [s for s, _ in sp_count.most_common()],
            "density_letter": dens_letter,
            "density_pct": _P3_DENS.get(dens_letter, None),
            "pending": pending, "has_sheet": has_sheet}


def _rerun_workspace():
    """Rerun just the map + stand panel (smooth); falls back to a full rerun."""
    try:
        st.rerun(scope="fragment")
    except Exception:
        st.rerun()


def _finish_stand(chunks, cid, go_next):
    """After saving: jump to the next unfilled stand, or close the form."""
    ss = st.session_state
    ss.chunks = chunks
    nxt = None
    if go_next:
        ids = [int(c) for c in chunks["chunk_id"]]
        todo = [int(c) for c in chunks.loc[~chunks["filled"].astype(bool), "chunk_id"]]
        if todo:
            later = [c for c in todo if c > cid]
            nxt = later[0] if later else todo[0]
    ss.selected_chunk = nxt
    if nxt is None and go_next:
        ss.flash = "All stands are filled in. Head to step 3 when you're ready."
    _rerun_workspace()


NO_MERCH_NOTE = "No merchantable timber."


def _load_form_values(row, cid, force):
    """Fill this stand's form fields from its saved values. force=True when the
    stand is first opened; otherwise only refill fields Streamlit has dropped."""
    ss = st.session_state
    dom = f"{row['dom_sp']} ({SPECIES_NAMES.get(row['dom_sp'], '')})"
    sec = f"{row['sec_sp']} ({SPECIES_NAMES.get(row['sec_sp'], '')})" if row["sec_sp"] else ""
    notes = str(row.get("notes", "") or "")
    vals = {
        f"nomerch_{cid}": bool(row.get("no_merch", False)),
        f"cd_{cid}": int(row["crown_density"]),
        f"ht_{cid}": int(row["avg_height"]),
        f"dom_{cid}": dom if dom in SPECIES_CHOICES else SPECIES_CHOICES[0],
        f"dp_{cid}": int(round(int(row["dom_pct"]) / 10) * 10),
        f"sec_{cid}": sec if sec in SPECIES_CHOICES else "",
        f"p3c_{cid}": str(row.get("p3_code", "") or ""),
        f"nt_{cid}": notes,
        f"nmnotes_{cid}": notes or NO_MERCH_NOTE,
    }
    for key, val in vals.items():
        if force or key not in ss:
            ss[key] = val
    ss._form_cid = cid


def _save_stand_cb(cid, go_next, no_merch):
    """Runs when Save is pressed: reads the form, calculates, stores. One refresh."""
    ss = st.session_state
    chunks = ss.chunks
    idx = chunks.index[chunks["chunk_id"] == cid]
    if not len(idx):
        return
    i = idx[0]
    if no_merch:
        chunks.loc[i, ["no_merch", "avi", "c_vol", "d_vol", "c_load", "d_load",
                       "c_vol_ha", "d_vol_ha", "notes", "filled"]] = [
            True, "N/A", 0.0, 0.0, 0.0, 0.0, 0.0, 0.0,
            ss.get(f"nmnotes_{cid}") or NO_MERCH_NOTE, True]
        msg = f"Stand {cid} saved · no merchantable timber"
    else:
        crown, height = int(ss[f"cd_{cid}"]), int(ss[f"ht_{cid}"])
        dom = ss[f"dom_{cid}"].split(" ")[0]
        dpct = int(ss[f"dp_{cid}"])
        sec_sel = ss.get(f"sec_{cid}") or ""
        sec = sec_sel.split(" ")[0] if sec_sel else ""
        if sec == dom or dpct >= 100:
            sec = ""
        spct = 100 - dpct if sec else 0
        region = chunks.loc[i, "region"]
        region = region if region in ("Boreal", "Foothills") else "Boreal"
        res = calc_volumes(crown, height, dom, dpct, sec, spct,
                           float(chunks.loc[i, "area_ha"]), region)
        chunks.loc[i, ["no_merch", "crown_density", "avg_height", "dom_sp", "dom_pct",
                       "sec_sp", "sec_pct", "region", "avi", "c_vol", "d_vol",
                       "c_load", "d_load", "c_vol_ha", "d_vol_ha", "p3_code",
                       "notes", "filled"]] = [
            False, crown, height, dom, dpct, sec, spct, region, res["avi"],
            res["c_vol"], res["d_vol"], res["c_load"], res["d_load"],
            res["c_vol_ha"] or 0.0, res["d_vol_ha"] or 0.0,
            ss.get(f"p3c_{cid}", ""), ss.get(f"nt_{cid}", ""), True]
        msg = (f"Stand {cid} saved · {res['avi']} · "
               f"{res['c_load'] + res['d_load']:.2f} loads")
        if res["warning"]:
            ss.flash = res["warning"]
    ss.chunks = chunks
    nxt = None
    if go_next:
        todo = [int(c) for c in chunks.loc[~chunks["filled"].astype(bool), "chunk_id"]]
        if todo:
            later = [c for c in todo if c > cid]
            nxt = later[0] if later else todo[0]
        else:
            msg += ". All stands filled in, head to step 3."
    ss.selected_chunk = nxt
    ss._form_cid = None
    if nxt is None:
        ss.shadow_on = False
    ss.toast = msg


def _nav_stand(ids, cid, step):
    """Jump to the previous / next stand without touching the map."""
    ss = st.session_state
    i = ids.index(cid) if cid in ids else 0
    ss.selected_chunk = ids[(i + step) % len(ids)]
    ss._form_cid = None


def _close_stand():
    st.session_state.selected_chunk = None
    st.session_state._form_cid = None
    st.session_state.shadow_on = False


def render_chunk_form(chunks, cid):
    """Stand editor. Inputs sit in a form, so changing them doesn't reload
    anything; the work happens once, when you press Save."""
    ss = st.session_state
    idx = chunks.index[chunks["chunk_id"] == cid]
    if len(idx) == 0:
        ss.selected_chunk = None
        return chunks
    row = chunks.loc[idx[0]]
    _load_form_values(row, cid, force=ss.get("_form_cid") != cid)

    ids = [int(c) for c in chunks["chunk_id"]]
    hc1, hp, hn, hx = _cols([4, 0.7, 0.7, 0.7], vertical_alignment="center")
    hc1.markdown(f"<div class='tda-standh'>Stand {cid}<span>{row['area_ha']:.3f} ha"
                 f" · {ids.index(cid) + 1} of {len(ids)}</span></div>", unsafe_allow_html=True)
    hp.button("←", key=f"prev_{cid}", help="Previous stand", use_container_width=True,
              on_click=_nav_stand, args=(ids, cid, -1), disabled=len(ids) < 2)
    hn.button("→", key=f"next_{cid}", help="Next stand", use_container_width=True,
              on_click=_nav_stand, args=(ids, cid, 1), disabled=len(ids) < 2)
    hx.button("✕", key=f"x_{cid}", help="Close this stand", use_container_width=True,
              on_click=_close_stand)

    no_merch = st.checkbox("No merchantable timber", key=f"nomerch_{cid}",
                           help="Tick if there are no trees in this stand, or the trees are "
                                "too small to be merchantable (below the FMA's utilization "
                                "standard in its Operating Ground Rules).")

    if no_merch:
        with st.form(f"form_nm_{cid}", border=False):
            st.text_area("Notes", key=f"nmnotes_{cid}")
            b1, b2 = st.columns(2)
            b1.form_submit_button("Save & next →", type="primary", use_container_width=True,
                                  on_click=_save_stand_cb, args=(cid, True, True))
            b2.form_submit_button("Save", use_container_width=True,
                                  on_click=_save_stand_cb, args=(cid, False, True))
        return chunks

    # helpers shown above the form (they never trigger a reload on their own)
    rp = find_canopy_raster()
    if rp is not None:
        ch = canopy_height_for_bounds(row.geometry.wkt, str(rp), _raster_sig(rp))
        if ch:
            c1, c2 = st.columns([3, 1], vertical_alignment="center") \
                if "vertical_alignment" in str(inspect_signature(st.columns)) else st.columns([3, 1])
            c1.caption(f"🛰️ Canopy model (2022): about **{ch['mean']:.0f} m** "
                       f"(range {ch['min']:.0f} to {ch['max']:.0f} m)")
            c2.button(f"Use {ch['mean']:.0f} m", key=f"usech_{cid}",
                      on_click=lambda v=int(round(ch["mean"])): ss.__setitem__(f"ht_{cid}", v))

    shadow = _shadow_active(ss)
    if shadow:
        cen = ss.footprint.geometry.iloc[0].centroid
        sh_dates = shadow_date_inputs(ss, cen.y, cen.x)

    with st.form(f"form_{cid}", border=False):
        # 1. species first (the height tool grows trees by species)
        grp1 = st.container(key=f"grp_sp_{cid}")
        grp1.markdown("<div class='tda-grp-t sp'><i>1</i>Species<span>Fill first</span></div>",
                      unsafe_allow_html=True)
        grp1.text_input("P3 code", key=f"p3c_{cid}", placeholder="e.g. C2ASw-U",
                      help="Enter every P3 code that covers this stand, e.g. C3ASw, B2Sw.")
        c1, c2 = grp1.columns([3, 2])
        c1.selectbox("Dominant species", SPECIES_CHOICES, key=f"dom_{cid}",
                     help="First species in the P3 code, e.g. C3ASw means A (aspen) is "
                          "dominant. Or use the imagery: leaves (deciduous) vs needles "
                          "(coniferous), easiest to tell apart in leaf-off imagery.")
        c2.slider("Cover %", 0, 100, step=10, key=f"dp_{cid}",
                  help="How much of the stand the dominant species covers. "
                       "The 2nd species gets the rest.")
        e1, _ = grp1.columns([3, 2])
        e1.selectbox("2nd species", [""] + SPECIES_CHOICES, key=f"sec_{cid}",
                     help="Second species in the P3 code, e.g. C3ASw means Sw (white "
                          "spruce) is 2nd. Or judge it from the imagery the same way. "
                          "2nd cover is set to 100 minus the dominant cover.")
        # 2. then density and height
        grp2 = st.container(key=f"grp_ht_{cid}")
        grp2.markdown("<div class='tda-grp-t ht'><i>2</i>Density &amp; height<span>Then these</span></div>",
                      unsafe_allow_html=True)
        d1, d2 = grp2.columns(2)
        d1.slider("Crown density (%)", 6, 100, key=f"cd_{cid}",
                  help="How much of the ground the tree crowns cover. Estimate it from the "
                       "imagery. Switching between seasonal layers (leaf-on and leaf-off) "
                       "helps show how dense the trees are.")
        d2.slider("Average height (m)", 0, 40, key=f"ht_{cid}",
                  help="Use the tree shadow tool below, or DBH / tree data from the plans. "
                       "Google Street View can help too: compare the trees to things of "
                       "known height nearby, like power poles or trucks.")
        if shadow:
            with grp2:
                shadow_results(ss, cen.y, cen.x, sh_dates, cid=cid, in_form=True)
        else:
            grp2.form_submit_button("Measure height from tree shadows",
                                  use_container_width=True, on_click=_shadow_start,
                                  help="Set the species above first. Works on Maxar, or Esri "
                                       "imagery with a capture date. Heights are grown to "
                                       "today for the dominant species.")
        st.text_input("Notes", key=f"nt_{cid}")
        b1, b2 = st.columns(2)
        b1.form_submit_button("Save & next →", type="primary", use_container_width=True,
                              on_click=_save_stand_cb, args=(cid, True, False))
        b2.form_submit_button("Save", use_container_width=True,
                              on_click=_save_stand_cb, args=(cid, False, False))

    raw = str(row.get("region_raw", "") or "")
    if raw and not ("boreal" in raw.lower() or "foothill" in raw.lower()):
        st.caption(f"Natural region here is {raw}, which has no TDA table.")
    if row["filled"] and not row.get("no_merch", False):
        st.caption(f"Saved: {row['avi']} · con {row['c_vol']:.2f} m³, dec {row['d_vol']:.2f} m³")
    return chunks


# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

def export_shapefile_zip(chunks, project_code="", add_date=None):
    """Attributed shapefile as a zip — AiM Timber layer schema, exact labels:
    AVI, C_VOL_Ha, D_Vol_Ha, C_Vol, D_Vol, C_load, D_Load, Area_Ha, Status,
    Add_Date, Project_Co, P3_Code, Notes."""
    import datetime as _dt
    if add_date is None:
        add_date = _dt.date.today()
    out = gpd.GeoDataFrame(geometry=chunks.geometry, crs=chunks.crs)
    out["AVI"] = chunks["avi"]
    out["C_VOL_Ha"] = chunks["c_vol_ha"].astype(float)
    out["D_Vol_Ha"] = chunks["d_vol_ha"].astype(float)
    out["C_Vol"] = chunks["c_vol"].astype(float)
    out["D_Vol"] = chunks["d_vol"].astype(float)
    out["C_load"] = chunks["c_load"].astype(float)
    out["D_Load"] = chunks["d_load"].astype(float)
    out["Area_Ha"] = chunks["area_ha"].astype(float)
    out["Status"] = "1"
    out["Add_Date"] = add_date.strftime("%Y-%m-%d")
    out["Project_Co"] = str(project_code).strip()
    out["P3_Code"] = chunks["p3_code"].astype(str)
    out["Notes"] = chunks["notes"].astype(str)
    tmp = Path(tempfile.mkdtemp(prefix="export_"))
    shp = tmp / "tda_stands.shp"
    out.to_file(shp)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in tmp.iterdir():
            z.write(f, f.name)
    buf.seek(0)
    return buf


def export_summary_csv(chunks):
    cols = ["chunk_id", "area_ha", "region", "avi", "dom_sp", "dom_pct",
            "sec_sp", "sec_pct", "crown_density", "avg_height",
            "c_vol", "c_load", "d_vol", "d_load", "filled"]
    return chunks[cols].to_csv(index=False).encode()


# ---------------------------------------------------------------------------
# Canopy height reference (Sothe et al. 2022, GEDI/ICESat-2, 250 m, 2020)
#   Download the 490 MB zip from 4TU (link in the UI), unzip, and drop the
#   two GeoTIFFs into a "Canopy Height" folder next to map_editor.py.
#   Filenames contain "GEDI" and "ICESat" respectively.
# ---------------------------------------------------------------------------

CANOPY_FOLDER = APP_DIR / "Tree_Height_2022"


def _rio_source(path_or_url):
    """Wrap remote URLs for GDAL streaming (/vsicurl/), pass local paths through."""
    s = str(path_or_url)
    if s.startswith(("http://", "https://")):
        os.environ.setdefault("GDAL_DISABLE_READDIR_ON_OPEN", "EMPTY_DIR")
        os.environ.setdefault("CPL_VSIL_CURL_ALLOWED_EXTENSIONS", ".tif,.tiff")
        os.environ.setdefault("GDAL_HTTP_MULTIRANGE", "YES")
        os.environ.setdefault("VSI_CACHE", "TRUE")
        return "/vsicurl/" + s
    return s


def _raster_sig(path_or_url):
    """Cache signature. Local: (size, mtime). Remote: hash of the URL."""
    s = str(path_or_url)
    if s.startswith(("http://", "https://")):
        return (abs(hash(s)) % (10 ** 12), 0)
    try:
        st = Path(s).stat()
        return (int(st.st_size), int(st.st_mtime))
    except Exception:
        return (0, 0)


def _canopy_url_sources():
    """URLs listed in Tree_Height_2022/sources.txt (one per line, '#' comments).
    Streamed remotely via GDAL — no download needed."""
    f = CANOPY_FOLDER / "sources.txt"
    if not f.exists():
        return []
    out = []
    for line in f.read_text().splitlines():
        u = line.strip()
        if not u or u.startswith("#"):
            continue
        name = u.rsplit("/", 1)[-1] or u
        low = name.lower()
        if "eth" in low:
            label = f"ETH 10m ({name})"
        elif "meta" in low or "chm" in low:
            label = f"Meta 1m ({name})"
        else:
            label = name
        out.append((label + " [stream]", u))
    return out


def _product_key(name):
    """Group tiles of the same product (strip the NxxWyyy tile id + suffix)."""
    n = name.lower()
    if "eth" in n or "sentinel" in n:
        return "ETH 10m"
    if "ca_canopy" in n or "nfis" in n or "ntems" in n:
        return "NFIS 30m"
    if "gedi" in n:
        return "GEDI"
    if "icesat" in n:
        return "ICESat-2"
    # strip a trailing tile code like _N51W117 so siblings group together
    return re.sub(r"[_-]?[NS]\d{2}[EW]\d{3}.*$", "", name, flags=re.IGNORECASE) or name


def list_canopy_rasters():
    """Canopy sources as (label, path_or_grouptag). Tiles of the same product
    are collapsed into ONE seamless entry (e.g. all ETH tiles -> 'ETH 10m'),
    so you never pick a tile — the app reads whichever covers the footprint."""
    if not CANOPY_FOLDER.exists():
        return _canopy_url_sources()
    tifs = sorted(p for p in CANOPY_FOLDER.rglob("*")
                  if p.suffix.lower() in (".tif", ".tiff"))
    groups = {}
    for p in tifs:
        groups.setdefault(_product_key(p.name), []).append(p)
    out = []
    for key, paths in groups.items():
        if len(paths) == 1:
            out.append((f"{key} ({paths[0].stem})", str(paths[0])))
        else:
            # seamless multi-tile product: label carries a group:// tag
            out.append((f"{key} ({len(paths)} tiles, seamless)",
                        "group://" + key))
    out.extend(_canopy_url_sources())
    return out


def eth_tiles_for_geom(geom_4326):
    """Which ETH 3-degree tiles cover a footprint. Tiles are named by their
    lower-left corner in 3-degree steps. Returns list of tile names."""
    import math as _m
    minx, miny, maxx, maxy = geom_4326.bounds
    names = set()
    lat = _m.floor(miny / 3) * 3
    while lat <= maxy:
        lon = _m.floor(minx / 3) * 3
        while lon <= maxx:
            ns = "N" if lat >= 0 else "S"
            ew = "W" if lon < 0 else "E"
            names.add(f"{ns}{abs(lat):02d}{ew}{abs(lon):03d}")
            lon += 3
        lat += 3
    return sorted(names)


@st.cache_data(show_spinner=False)
def _covering_tiles(product_key, bounds):
    """Cached: which tiles of a product cover a footprint bbox (4326 bounds).
    Opening every tile to check bounds was the slow part on each refresh."""
    import rasterio
    from rasterio.warp import transform_bounds
    from shapely.geometry import box as _box
    box = _box(*bounds)
    tifs = sorted(p for p in CANOPY_FOLDER.rglob("*")
                  if p.suffix.lower() in (".tif", ".tiff")
                  and _product_key(p.name) == product_key)
    covering = []
    for p in tifs:
        try:
            with rasterio.open(_rio_source(p)) as ds:
                w, s2, e, n = transform_bounds(ds.crs, DISPLAY_EPSG, *ds.bounds)
            if box.intersects(_box(w, s2, e, n)):
                covering.append(str(p))
        except Exception:
            continue
    return covering


@st.cache_data(show_spinner="Merging canopy tiles…")
def _merge_tiles(paths):
    """Cached: merge tiles that a footprint spans into one temp GeoTIFF."""
    import rasterio
    from rasterio.merge import merge as rio_merge
    srcs = [rasterio.open(_rio_source(p)) for p in paths]
    mosaic, mtr = rio_merge(srcs)
    meta = srcs[0].meta.copy()
    meta.update(height=mosaic.shape[1], width=mosaic.shape[2], transform=mtr)
    outp = Path(tempfile.mkdtemp(prefix="canopy_merge_")) / "merged.tif"
    with rasterio.open(outp, "w", **meta) as dst:
        dst.write(mosaic)
    for sds in srcs:
        sds.close()
    return str(outp)


def _resolve_source_for_geom(source, geom_4326):
    """A canopy 'source' may be a real path/URL or a 'group://Product' tag.
    For a group, return the tile that covers geom (or a merged temp GeoTIFF if
    geom spans several). Tile-coverage lookup is cached for speed. Returns a
    path/URL string or None."""
    s = str(source)
    if not s.startswith("group://"):
        return s
    key = s[len("group://"):]
    bounds = tuple(round(v, 5) for v in geom_4326.bounds)
    covering = _covering_tiles(key, bounds)
    if not covering:
        return None
    if len(covering) == 1:
        return covering[0]
    try:
        return _merge_tiles(tuple(covering))
    except Exception:
        return covering[0]


def find_canopy_raster(preferred=None):
    """Default canopy source (path string or group:// tag) for readouts.
    NFIS/GEDI preferred, else first available. Resolve per-geometry with
    _resolve_source_for_geom() before opening."""
    rasters = list_canopy_rasters()
    if not rasters:
        return None
    if preferred:
        for _, srcv in rasters:
            if str(srcv) == str(preferred):
                return srcv
    for key in ("nfis", "ca_canopy", "gedi", "icesat"):
        for lb, srcv in rasters:
            if key in lb.lower() or key in str(srcv).lower():
                return srcv
    return rasters[0][1]


def canopy_source_label(source):
    """Short label for a source string, for captions."""
    s = str(source)
    if s.startswith("group://"):
        return s[len("group://"):]
    return Path(s).stem


@st.cache_data(show_spinner=False)
def canopy_height_for_bounds(_geom_wkt, raster_path_str, raster_sig):
    """Mean/min/max canopy height (m) over one stand geometry.
    raster_sig (size, mtime) is part of the cache key so edits invalidate it.
    Returns dict or None. Geometry passed as WKT so it's hashable for caching."""
    import numpy as np
    import rasterio
    from rasterio.mask import mask as rio_mask
    from shapely import wkt as _wkt
    from shapely.geometry import mapping
    geom = _wkt.loads(_geom_wkt)
    raster_path_str = _resolve_source_for_geom(raster_path_str, geom)
    if not raster_path_str:
        return None
    try:
        with rasterio.open(_rio_source(raster_path_str)) as ds:
            g = gpd.GeoSeries([geom], crs=DISPLAY_EPSG).to_crs(ds.crs).iloc[0]
            out, _ = rio_mask(ds, [mapping(g)], crop=True, filled=True)
            band = out[0].astype("float32")
            nod = ds.nodata
        vals = band.flatten()
        vals = vals[np.isfinite(vals) & (vals > -1e30)]
        # exclude 0 (model non-forest) and implausible values from the height mean
        vals = vals[(vals >= 0.5) & (vals < 80)]
        if vals.size == 0:
            return None
        return {"mean": float(np.mean(vals)), "min": float(np.min(vals)),
                "max": float(np.max(vals)), "n": int(vals.size)}
    except Exception:
        return None


@st.cache_data(show_spinner="Rendering canopy-height overlay…")
def canopy_overlay(footprint_wkt, raster_path_str, raster_sig, hmax=25.0):
    """Clip the canopy raster to the footprint's buffered box, reproject to
    EPSG:4326 (so it aligns with the basemap), and colour by height.
    Orange = 0/non-forest (model, not ground truth), red = low <2m,
    green ramp = taller, grey = no data. Returns (uri, bounds, coverage)."""
    import numpy as np
    import rasterio
    from rasterio.mask import mask as rio_mask
    from rasterio.warp import calculate_default_transform, reproject, Resampling
    from rasterio.transform import array_bounds
    from shapely import wkt as _wkt
    from shapely.geometry import box as _box, mapping
    from PIL import Image
    import base64
    geom = _wkt.loads(footprint_wkt)
    raster_path_str = _resolve_source_for_geom(raster_path_str, geom)
    if not raster_path_str:
        return None
    try:
        with rasterio.open(_rio_source(raster_path_str)) as ds:
            g = gpd.GeoSeries([geom], crs=DISPLAY_EPSG).to_crs(ds.crs).iloc[0]
            minx, miny, maxx, maxy = g.bounds
            bufm = max(300.0, 0.5 * max(maxx - minx, maxy - miny))
            win = _box(minx - bufm, miny - bufm, maxx + bufm, maxy + bufm)
            arr, tr = rio_mask(ds, [mapping(win)], crop=True, filled=True)
            src = arr[0].astype("float32")
            nod = ds.nodata if ds.nodata is not None else -3.4e38
            scrs = ds.crs
            H0, W0 = src.shape
            l, b, r, t = array_bounds(H0, W0, tr)        # reproject window to 4326 so the image lines up with satellite tiles.
        # cap the target grid so fine-res rasters (10m/1m) don't blow up memory
        # or exceed Streamlit's message size limit.
        dtr, dw, dh = calculate_default_transform(scrs, "EPSG:4326", W0, H0,
                                                  left=l, bottom=b, right=r, top=t)
        OV_MAXDIM = 1600
        if max(dw, dh) > OV_MAXDIM:
            sf = OV_MAXDIM / max(dw, dh)
            dw2, dh2 = max(1, int(dw * sf)), max(1, int(dh * sf))
            from rasterio.transform import Affine
            dtr = dtr * Affine.scale(dw / dw2, dh / dh2)
            dw, dh = dw2, dh2
        band = np.full((dh, dw), nod, dtype="float32")
        reproject(src, band, src_transform=tr, src_crs=scrs,
                  dst_transform=dtr, dst_crs="EPSG:4326",
                  src_nodata=nod, dst_nodata=nod, resampling=Resampling.nearest)
        w2, s2, e2, n2 = array_bounds(dh, dw, dtr)

        valid = np.isfinite(band) & (band > -1e30) & (band != nod)
        h = np.clip(np.where(valid, band, 0.0), 0, hmax)
        H, W = band.shape
        rgba = np.zeros((H, W, 4), dtype="uint8")
        nonforest = valid & (band < 0.5)              # 0 = model non-forest
        low = valid & (band >= 0.5) & (band < 2)      # genuine very low canopy
        tree = valid & (band >= 2)
        rgba[nonforest] = [255, 150, 0, 150]          # orange
        rgba[low] = [220, 40, 40, 170]                # red
        frac = np.clip((h - 2) / max(hmax - 2, 1), 0, 1)
        rgba[..., 0] = np.where(tree, (200 * (1 - frac)).astype("uint8"), rgba[..., 0])
        rgba[..., 1] = np.where(tree, (120 + 100 * frac).astype("uint8"), rgba[..., 1])
        rgba[..., 2] = np.where(tree, (60 * (1 - frac)).astype("uint8"), rgba[..., 2])
        rgba[..., 3] = np.where(tree, 170, rgba[..., 3])
        rgba[~valid] = [130, 130, 130, 80]            # grey = no data
        cover = float(valid.mean()) if valid.size else 0.0
        img = Image.fromarray(rgba, "RGBA")
        if max(img.size) < 600:
            rr = 600 / max(img.size)
            img = img.resize((int(W * rr), int(H * rr)), Image.NEAREST)
        buf = __import__("io").BytesIO()
        img.save(buf, "PNG")
        uri = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
        return uri, [[s2, w2], [n2, e2]], cover
    except Exception:
        return None


@st.cache_data(show_spinner=False)
def canopy_hover_grid(footprint_wkt, raster_path_str, raster_sig, max_cells=700):
    """Downsampled vector grid of canopy heights over the footprint's buffered
    box, for hover tooltips. Returns a GeoJSON FeatureCollection (props: h)."""
    import math as _m
    import numpy as np
    import rasterio
    from rasterio.mask import mask as rio_mask
    from shapely import wkt as _wkt
    from shapely.geometry import box as _box, mapping
    geom = _wkt.loads(footprint_wkt)
    raster_path_str = _resolve_source_for_geom(raster_path_str, geom)
    if not raster_path_str:
        return None
    try:
        with rasterio.open(_rio_source(raster_path_str)) as ds:
            g = gpd.GeoSeries([geom], crs=DISPLAY_EPSG).to_crs(ds.crs).iloc[0]
            minx, miny, maxx, maxy = g.bounds
            bufm = max(300.0, 0.5 * max(maxx - minx, maxy - miny))
            win = _box(minx - bufm, miny - bufm, maxx + bufm, maxy + bufm)
            arr, tr = rio_mask(ds, [mapping(win)], crop=True, filled=True)
            band = arr[0].astype("float32")
            nod = ds.nodata
            rcrs = ds.crs
        H, W = band.shape
        valid = np.isfinite(band)
        if nod is not None:
            valid &= (band != nod)
        blk = max(1, int(_m.ceil(_m.sqrt(H * W / max(max_cells, 1)))))
        geoms, hs = [], []
        for r0 in range(0, H, blk):
            for c0 in range(0, W, blk):
                sub = band[r0:r0 + blk, c0:c0 + blk]
                vsub = valid[r0:r0 + blk, c0:c0 + blk]
                if not vsub.any():
                    continue
                mh = float(sub[vsub].mean())
                x_left, y_top = tr * (c0, r0)
                x_right, y_bot = tr * (min(c0 + blk, W), min(r0 + blk, H))
                geoms.append(_box(min(x_left, x_right), min(y_top, y_bot),
                                  max(x_left, x_right), max(y_top, y_bot)))
                hs.append(round(mh, 1))
        if not geoms:
            return None
        gdf = gpd.GeoDataFrame({"h": hs}, geometry=geoms, crs=rcrs).to_crs(epsg=DISPLAY_EPSG)
        gdf["h"] = gdf["h"].map(lambda v: f"{v:.0f} m")
        return gdf.__geo_interface__
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Salvage report (port of avi_app.py fill_template — same Word layout)
# ---------------------------------------------------------------------------

VEG_TYPES = [
    "Native grassland", "Tame pasture", "Cropland", "Sparsely or non-vegetated",
    "Cutblock - planted", "Natural regeneration >2m", "Treed wetland",
    "Shrubby wetland", "Grass or grass-like wetland", "Native aspen parkland",
    "Other (specify)",
]
DEFAULT_WAIVER_JUSTIFICATION = ("Timber salvage is not considered economically viable, "
                                "given that the estimated volume is below 0.5 truckloads.")


def stand_percentages(done):
    """Con/dec + species split percentages from saved stands (same math as avi_app)."""
    def s(col_sp, col_pct, group):
        return sum(r[col_pct] for _, r in done.iterrows() if r[col_sp] in group)

    raw_con = s("dom_sp", "dom_pct", CONIFERS) + s("sec_sp", "sec_pct", CONIFERS)
    raw_dec = s("dom_sp", "dom_pct", DECIDUOUS) + s("sec_sp", "sec_pct", DECIDUOUS)
    pct_con = round(raw_con / (raw_con + raw_dec) * 100, 0) if (raw_con + raw_dec) > 0 else 0

    spruce = s("dom_sp", "dom_pct", {"Sw", "Sb"}) + s("sec_sp", "sec_pct", {"Sw", "Sb"})
    pine = s("dom_sp", "dom_pct", {"P"}) + s("sec_sp", "sec_pct", {"P"})
    if raw_con > 0:
        spruce_pct = int(round(spruce / raw_con * 100, 0))
        pine_pct = int(round(pine / raw_con * 100, 0))
        other_con_pct = int(round(100 - spruce_pct - pine_pct, 0))
    else:
        spruce_pct = pine_pct = other_con_pct = 0

    aspen = s("dom_sp", "dom_pct", {"Aw"}) + s("sec_sp", "sec_pct", {"Aw"})
    if raw_dec > 0:
        aspen_pct = int(round(aspen / raw_dec * 100, 0))
        other_dec_pct = int(round(100 - aspen_pct, 0))
    else:
        aspen_pct = other_dec_pct = 0

    return pct_con, spruce_pct, pine_pct, other_con_pct, aspen_pct, other_dec_pct


def _para(doc, before=0, after=0, align=None, hang=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    if hang:   # wrapped lines line up under the text, not at the page margin
        p.paragraph_format.left_indent = Inches(0.5)
        p.paragraph_format.first_line_indent = Inches(-0.5)
    return p


def _run(p, text, size=10, bold=True, underline=False):
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.underline = underline
    return r


def build_salvage_docx(done, disposition, legal_loc, vegetation, other_specify,
                       disposition_fma, no_disposition_fma, ctlr_list,
                       salvage_waiver, justification):
    """Returns docx bytes. `done` = filled stands GeoDataFrame."""
    pct_con, spruce_pct, pine_pct, other_con_pct, aspen_pct, other_dec_pct = stand_percentages(done)
    # every stand empty of merchantable timber (all volumes 0)
    no_merch = float(done["c_vol"].fillna(0).sum() + done["d_vol"].fillna(0).sum()) <= 0
    if no_merch:
        spruce_pct = pine_pct = other_con_pct = aspen_pct = other_dec_pct = 0

    total_c_vol = math.ceil(done["c_vol"].sum() * 10) / 10
    total_c_load = math.ceil(done["c_load"].sum() * 10) / 10
    total_d_vol = math.ceil(done["d_vol"].sum() * 10) / 10
    total_d_load = math.ceil(done["d_load"].sum() * 10) / 10

    def con_class_box(label):
        if no_merch:          # no forest cover to classify
            return "☐"
        if label == "D" and pct_con < 30:
            return "☒"
        if label == "C" and pct_con > 70:
            return "☒"
        if label == "CD" and 50 <= pct_con <= 70:
            return "☒"
        if label == "DC" and 30 <= pct_con < 50:
            return "☒"
        return "☐"

    def box(l):
        return "☒" if l in vegetation else "☐"

    doc = Document()

    p = _para(doc, after=0, align=1)
    _run(p, "Vegetation and Timber Salvage Information", size=11, underline=True)

    p = _para(doc, after=0, align=1)
    _run(p, "Disposition: ")
    _run(p, disposition, bold=False)

    p = _para(doc, after=0, align=1)
    _run(p, "Legal Land Location: ")
    _run(p, legal_loc, bold=False)

    # Horizontal line
    p = doc.add_paragraph()
    p_pr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "24")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    bdr.append(bottom)
    p_pr.append(bdr)

    p = _para(doc, before=0, after=6)
    _run(p, "Vegetation and Timber Cover", size=12)

    p = _para(doc)
    _run(p, "Vegetation (check all that apply)")

    rows = [
        ("Native grassland", "Treed wetland"),
        ("Tame pasture", "Shrubby wetland"),
        ("Cropland", "Grass or grass-like wetland"),
        ("Sparsely or non-vegetated", "Native aspen parkland"),
        ("Cutblock - planted", "Other (specify)"),
    ]
    for left, right in rows:
        p = _para(doc)
        left_indent = ""  # all lefts in the pairs above are non-indented in original
        right_indent = (
            "\t\t" if left in ["Tame pasture", "Cropland"]
            else "\t" if left not in ["Sparsely or non-vegetated", "Tame pasture", "Cropland"]
            else ""
        )
        if right == "Treed wetland":
            _run(p, f"{left_indent}{box(left)} {left}{right_indent}\t{box(right)} {right}\t\t")
            _run(p, "Deciduous-dominant Forest:", underline=True)
        elif right == "Shrubby wetland":
            _run(p, f"{left_indent}{box(left)} {left}{right_indent}\t{box(right)} {right}"
                    f"\t\t{con_class_box('D')} D less than 30% coniferous")
        elif right == "Grass or grass-like wetland":
            _run(p, f"{left_indent}{box(left)} {left}{right_indent}\t{box(right)} {right}\t")
            _run(p, "Coniferous-dominant Forest:", underline=True)
        elif right == "Native aspen parkland":
            _run(p, f"{left_indent}{box(left)} {left}{right_indent}\t{box(right)} {right}"
                    f"\t\t{con_class_box('C')} C More than 70% coniferous")
        elif right == "Other (specify)":
            other_txt = str(other_specify or "").strip()
            label = other_txt if ("Other (specify)" in vegetation and other_txt) else right
            _run(p, f"{left_indent}{box(left)} {left}{right_indent}\t{box(right)} {label}")
            _run(p, "\t\t")
            _run(p, "Mixedwood Forest:", underline=True)

    p = _para(doc)
    _run(p, f"{box('Natural regeneration >2m')} Natural regeneration >2m"
            f"\t\t\t\t\t{con_class_box('CD')} CD 70% to 50% coniferous")
    p = _para(doc)
    _run(p, f"\t\t\t\t\t\t\t\t{con_class_box('DC')} DC 50% to 30% coniferous")

    p = _para(doc, before=6)
    _run(p, "Timber Salvage:", underline=True)

    p = _para(doc, before=6, hang=True)
    if no_merch:
        _run(p, "1.\tMerchantable timber present?   ☐ Yes    ☒ No")
    else:
        _run(p, "1.\tMerchantable timber present?   ☒ Yes    ☐ No")
    p = _para(doc, hang=True)
    _run(p, "\tProvide a volume inventory as follows:")

    p = _para(doc, hang=True)
    _run(p, "\tConiferous approx. volume: ")
    _run(p, f"{total_c_vol:.1f}", bold=False, underline=True)
    _run(p, " m³", bold=False, underline=True)
    _run(p, "  or  ")
    _run(p, f"{total_c_load:.1f}", bold=False, underline=True)
    _run(p, " loads", bold=False, underline=True)

    p = _para(doc, hang=True)
    _run(p, "\tSpruce ")
    _run(p, f"{spruce_pct}%", bold=False, underline=True)
    _run(p, "    Pine ")
    _run(p, f"{pine_pct}%", bold=False, underline=True)
    _run(p, "    Other ")
    _run(p, f"{other_con_pct}%", bold=False, underline=True)

    p = _para(doc, hang=True)
    _run(p, "\tDeciduous approx. volume: ")
    _run(p, f"{total_d_vol:.1f}", bold=False, underline=True)
    _run(p, " m³", bold=False, underline=True)
    _run(p, "  or  ")
    _run(p, f"{total_d_load:.1f}", bold=False, underline=True)
    _run(p, " loads", bold=False, underline=True)

    p = _para(doc, hang=True)
    _run(p, "\tAspen ")
    _run(p, f"{aspen_pct}%", bold=False, underline=True)
    _run(p, "    Other ")
    _run(p, f"{other_dec_pct}%", bold=False, underline=True)

    p = _para(doc, before=6, hang=True)
    _run(p, "2.\tSpecify the timber disposition or FMA(s) shown on LSAS:")
    p = _para(doc, hang=True)
    _run(p, f"\t{'☒' if no_disposition_fma else '☐'} No disposition (Contact SRD field office)")
    p = _para(doc, hang=True)
    _run(p, "\tDisposition number & Holder name of FMA: ")
    _run(p, disposition_fma, bold=False, underline=True)

    for ctlr in ctlr_list:
        if str(ctlr.get("type", "")).strip() or str(ctlr.get("number_holder", "")).strip():
            p = _para(doc, hang=True)
            _run(p, f"\tDisposition number & Holder name of {ctlr['type']}: ")
            _run(p, ctlr["number_holder"], bold=False, underline=True)

    p = _para(doc, before=6, hang=True)
    _run(p, "3.\tUtilization Standards:")
    p = _para(doc, hang=True)
    _run(p, "\tConiferous ")
    _run(p, "15", bold=False, underline=True)
    _run(p, " cm stump diameter to a ")
    _run(p, "11", bold=False, underline=True)
    _run(p, " cm top diameter.")
    p = _para(doc, hang=True)
    _run(p, "\tDeciduous ")
    _run(p, "15", bold=False, underline=True)
    _run(p, " cm stump diameter to a ")
    _run(p, "10", bold=False, underline=True)
    _run(p, " cm top diameter.")

    box_yes = "☒" if salvage_waiver == "Yes" else "☐"
    box_no = "☒" if salvage_waiver == "No" else "☐"
    p = _para(doc, before=6, hang=True)
    _run(p, f"4.\tTimber salvage waiver requested?   {box_yes} Yes   {box_no} No")
    p = _para(doc, hang=True)
    _run(p, "\tIf ‘Yes’, provide justification: ")
    if salvage_waiver == "Yes":
        _run(p, justification, bold=False, underline=True)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def downloads_dir():
    """The user's Downloads folder (follows Windows if it was moved)."""
    if os.name == "nt":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows"
                                r"\CurrentVersion\Explorer\User Shell Folders") as k:
                v, _ = winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")
            d = Path(os.path.expandvars(v))
            if d.exists():
                return d
        except Exception:
            pass
    d = Path.home() / "Downloads"
    return d if d.exists() else Path.home()


def _free_stem(folder, stem):
    """A file name stem with no existing .docx or .pdf, adding (2), (3)... if needed."""
    cand, n = stem, 1
    while (folder / f"{cand}.docx").exists() or (folder / f"{cand}.pdf").exists():
        n += 1
        cand = f"{stem} ({n})"
    return cand


_PDF_PS = (
    "$ErrorActionPreference='Stop';"
    "$w=New-Object -ComObject Word.Application;$w.Visible=$false;$w.DisplayAlerts=0;"
    "try{$d=$w.Documents.Open($env:TDA_IN,$false,$true);"
    "try{$d.ExportAsFixedFormat($env:TDA_OUT,17)}catch{$d.SaveAs2($env:TDA_OUT,17)};"
    "$d.Close(0)}finally{$w.Quit()}")


def docx_to_pdf(docx_path, pdf_path):
    """Save a PDF copy using Word on this computer. Returns '' or an error message."""
    if os.name != "nt":
        return "PDF needs Word on Windows"
    import subprocess
    env = dict(os.environ, TDA_IN=str(docx_path), TDA_OUT=str(pdf_path))
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-Command", _PDF_PS], env=env, capture_output=True, text=True,
                           timeout=120, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as e:
        return str(e)
    if Path(pdf_path).exists():
        return ""
    return (r.stderr or r.stdout or "Word couldn't make the PDF").strip()[:200]


def show_in_folder(path):
    if os.name == "nt":
        import subprocess
        try:
            subprocess.Popen(["explorer", f"/select,{path}"])
        except Exception:
            pass


def report_file_name(disposition, project_code, day=None):
    """Timber_Damage_Assessment_[Disposition]_[Project code]_[YYYY-MM-DD].docx
    Blank parts are skipped; characters Windows won't allow become '-'."""
    def clean(s):
        s = re.sub(r'[\\/:*?"<>|]+', "-", str(s or "").strip())
        return re.sub(r"\s+", "_", s).strip("._-")
    day = day or datetime.date.today()
    parts = ["Timber_Damage_Assessment", clean(disposition), clean(project_code),
             day.isoformat()]
    return "_".join(p for p in parts if p) + ".docx"


def render_report_section(ss):
    done = ss.chunks[ss.chunks["filled"]]
    if done.empty:
        st.info("Save at least one stand before generating the report.")
        return

    unfilled = len(ss.chunks) - len(done)
    if unfilled:
        st.warning(f"{unfilled} stand(s) not filled in yet — the report only "
                   f"includes the {len(done)} completed stand(s).")

    total_c_load = done["c_load"].sum()
    total_d_load = done["d_load"].sum()

    r1, r2 = st.columns(2)
    with r1:
        disposition = st.text_input(
            "Disposition", key="rep_disposition",
            help="The public land disposition type this work falls under, e.g. RTF.  \n"
                 "If it has been applied for in OneStop, add the number too, e.g. RTF10243.")
        legal_loc = ss.get("ats_text") or ""   # added to the report automatically
        # Parkland natural region (Central, Foothills or Peace River Parkland):
        # tick Native aspen parkland once per project; it can still be unticked
        if not ss.get("_veg_auto") and "parkland" in (
                f"{ss.get('region_raw', '')} {ss.get('region_tda', '')}").lower():
            ss.rep_veg = list(dict.fromkeys(list(ss.get("rep_veg") or [])
                                            + ["Native aspen parkland"]))
        ss._veg_auto = True
        vegetation = st.multiselect("Vegetation (check all that apply):",
                                    VEG_TYPES, key="rep_veg",
                                    help="Pick what covers the site area. Use the plans, or "
                                         "look at the imagery over the whole footprint. "
                                         "Native aspen parkland is ticked for you in the "
                                         "Parkland natural region; untick it if the site is "
                                         "cropland or tame pasture.")
        other_specify = ""
        if "Other (specify)" in vegetation:
            other_specify = st.text_input("Other (specify):", key="rep_other")
    with r2:
        # FMA comes from the FMA lookup automatically (shown in the header chips)
        disposition_fma = ", ".join(ss.get("fma_list") or [])
        no_disposition_fma = not disposition_fma

        st.markdown("Coniferous/Deciduous Dispositions (Type–Number–Holder):",
                    help="Timber dispositions (CTL, DTL, CTLR, CTLC, CTLD) over the footprint. "
                         "Check the PLSR (best source), sketch plan, EDP or project plans for "
                         "the number and holder. Often there are none; leave blank if so.")
        if "ctlr_list" not in ss:
            ss.ctlr_list = [{"type": "", "number_holder": ""}]
        for i in range(len(ss.ctlr_list)):
            c1, c2 = st.columns([1, 2])
            with c1:
                ss.ctlr_list[i]["type"] = st.text_input(
                    f"Type {i+1}", ss.ctlr_list[i]["type"], key=f"rep_ctlr_t{i}",
                    help="e.g. CTL, DTL, CTLR, CTLC, CTLD")
            with c2:
                ss.ctlr_list[i]["number_holder"] = st.text_input(
                    f"Number & Holder {i+1}", ss.ctlr_list[i]["number_holder"],
                    key=f"rep_ctlr_n{i}")
        if st.button("Add Another Disposition", key="rep_addctlr"):
            ss.ctlr_list.append({"type": "", "number_holder": ""})
            st.rerun()

    ss.setdefault("rep_waiver", "No")
    salvage_waiver = st.radio("Timber Salvage Waiver Requested? (only if timber is not "
                              "economical to salvage)", ["Yes", "No"],
                              horizontal=True, key="rep_waiver",
                              help="Don't use if there is no timber.  \n"
                                   "Only for merchantable timber that is not economical to "
                                   "salvage, e.g. less than 0.5 truckloads. The waiver comes "
                                   "from a Forest Officer; rules vary by region and FMA.")
    st.caption(f"Total loads: coniferous {total_c_load:.2f} · deciduous {total_d_load:.2f}")

    justification = ""
    if salvage_waiver == "Yes":
        if not str(ss.get("rep_just", "")).strip():
            ss.rep_just = DEFAULT_WAIVER_JUSTIFICATION
        justification = st.text_area("Provide justification:", key="rep_just")

    if st.button("Done (Generate Report)", type="primary", key="rep_generate",
                 help="Saves the Timber form as Word and PDF in your Downloads folder. "
                      "Provide to AIM Lands staff for submission to the FMA."):
        data = build_salvage_docx(done, disposition, legal_loc, vegetation,
                                  other_specify, disposition_fma, no_disposition_fma,
                                  ss.ctlr_list, salvage_waiver, justification)
        fname = report_file_name(disposition, ss.get("project_code", ""))
        # one click: Word + PDF saved straight to Downloads, then the folder opens
        status = st.empty()
        saved = None
        try:
            folder = downloads_dir()
            stem = _free_stem(folder, Path(fname).stem)
            docx_p, pdf_p = folder / f"{stem}.docx", folder / f"{stem}.pdf"
            docx_p.write_bytes(data)
            saved = docx_p
            status.info("Report saved. Making the PDF...")
            err = docx_to_pdf(docx_p, pdf_p)
            if err:
                status.warning(f"Saved **{docx_p.name}** to {folder}. The PDF couldn't be "
                               f"made ({err}). Open the Word file and use Save As › PDF.")
                show_in_folder(docx_p)
            else:
                status.success(f"Saved to **{folder.name}**: {docx_p.name} and {pdf_p.name}")
                show_in_folder(pdf_p)
        except Exception as e:
            status.warning(f"Couldn't save to your Downloads folder ({e}). "
                           "Use the button below instead.")
        if saved is None:
            st.download_button("Download report", data, file_name=fname,
                               mime="application/vnd.openxmlformats-officedocument."
                                    "wordprocessingml.document",
                               key="rep_download")


# ---------------------------------------------------------------------------
# Export (cached so it is only rebuilt when the stands change)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _export_zip_bytes(key, project_code, _chunks):
    return export_shapefile_zip(_chunks, project_code).getvalue()


@st.cache_data(show_spinner=False)
def _export_csv_bytes(key, _chunks):
    return export_summary_csv(_chunks)


def inspect_signature(f):
    import inspect
    try:
        return inspect.signature(f)
    except Exception:
        return ""


def render_export(ss):
    key = hashlib.md5(ss.chunks.to_json().encode()).hexdigest()
    done = int(ss.chunks["filled"].sum())
    if done < len(ss.chunks):
        st.caption(f"{len(ss.chunks) - done} stand(s) still unfilled. They export "
                   f"with blank values.")
    c0, c1, _ = st.columns([1, 1, 1], vertical_alignment="bottom") \
        if "vertical_alignment" in str(inspect_signature(st.columns)) else st.columns(3)
    c0.text_input("Project code", key="project_code",
                  help="Written to every stand as Project_Co.")
    c1.download_button("Download shapefile (.zip)",
                       _export_zip_bytes(key, ss.get("project_code", ""), ss.chunks),
                       file_name=f"{ss.footprint_name}_tda_stands.zip",
                       mime="application/zip", use_container_width=True)


# ---------------------------------------------------------------------------
# App screens
# ---------------------------------------------------------------------------

_fragment = getattr(st, "fragment", None) or (lambda f: f)

STEPS = {1: "1 · Cut into stands", 2: "2 · Fill in stands", 3: "3 · Report & export"}

_APP_CSS = """
<style>
/* use the whole window: no Streamlit top bar, slim margins */
header[data-testid="stHeader"] {display:none;}
/* pure black background */
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {background-color:#000 !important;}
.block-container {padding: 1.1rem 1.6rem 1rem 1.6rem; max-width: 100%;}
/* main map fills the window height */
.st-key-tda_map_box iframe {height: calc(100vh - 150px) !important; min-height: 420px;}
/* map column stays in view while the stand form scrolls */
.stColumn:has(.st-key-tda_map_box) {position: sticky; top: .6rem; align-self: flex-start;}
.tda-chips {display:flex; flex-wrap:wrap; gap:6px; margin:0 0 8px 0;}
.tda-chip {background:#0b0f12; border:1px solid #232b33; color:#c4ccd2;
           border-radius:999px; padding:3px 12px; font-size:.78rem; letter-spacing:.01em;}
/* ---- polished look: AiM blue accents, quiet surfaces ---- */
.tda-sec {margin:.1rem 0 .8rem;}
.tda-sec-t {font-size:1.08rem; font-weight:650; color:#eef2f4; letter-spacing:.01em;}
.tda-sec-s {font-size:.84rem; color:#8a949c; margin-top:2px;}
[class*="st-key-tda_card"] {background:#07090b; border:1px solid #1c242b !important;
  border-radius:14px !important; padding:18px 20px !important; margin-bottom:14px;}
.st-key-tda_map_box iframe {border-radius:14px; border:1px solid #1c242b !important;}
.stButton > button, .stDownloadButton > button, [data-testid="stPopover"] > div > button {
  border-radius:10px !important; border:1px solid #26303a; background:#0b0f12;
  transition:border-color .15s, background .15s;}
.stButton > button:hover, .stDownloadButton > button:hover,
[data-testid="stPopover"] > div > button:hover {border-color:#1F86B3; color:#fff;}
.stButton > button[kind="primary"], .stButton > button[data-testid="stBaseButton-primary"] {
  background:#1F86B3; border-color:#1F86B3; color:#fff; font-weight:600;}
.stButton > button[kind="primary"]:hover, .stButton > button[data-testid="stBaseButton-primary"]:hover {
  background:#2595c6; border-color:#2595c6;}
[data-baseweb="input"], [data-baseweb="textarea"], [data-baseweb="select"] > div {
  background:#0b0f12 !important; border-color:#232b33 !important; border-radius:10px !important;}
[data-testid="stDataFrame"] {border:1px solid #1c242b; border-radius:12px; overflow:hidden;}
[data-testid="stMetric"] {background:#07090b; border:1px solid #1c242b; border-radius:14px;
  padding:14px 16px;}
[data-testid="stMetricLabel"] p {text-transform:uppercase; letter-spacing:.06em; font-size:.74rem;
  color:#8a949c;}
hr {border-color:#1c242b !important;}
.tda-head {display:flex; align-items:center; gap:14px; flex-wrap:wrap; margin:.1rem 0 .2rem;}
.tda-vr {width:1px; height:24px; background:#2c343b;}
.tda-title {font-size:1.05rem; font-weight:600; white-space:nowrap; overflow:hidden;
  text-overflow:ellipsis; min-width:0;}
.tda-head {flex-wrap:nowrap !important; min-width:0;}
.tda-details {display:flex; flex-direction:column; gap:10px; min-width:300px; font-size:.9rem;}
.tda-details span {display:block; font-size:.7rem; text-transform:uppercase; letter-spacing:.06em;
  color:#8a949c; margin-bottom:1px;}
.tda-head .tda-chips {margin:0;}
.tda-mini {font-size:.82rem; color:#8a949c; margin:-.2rem 0 .35rem;}
.tda-pill {display:inline-block; font-size:.82rem; padding:3px 10px; border-radius:999px;
  background:rgba(127,149,58,.14); border:1px solid rgba(127,149,58,.35); color:#c9d8a0;}
.tda-standh {font-size:1.25rem; font-weight:650;}
.tda-standh span {font-size:.85rem; font-weight:400; color:#8a949c; margin-left:6px;}
.block-container [data-testid="stVerticalBlock"] {gap:.7rem;}
.stButton > button:disabled, .stDownloadButton > button:disabled {background:#0b0f12 !important;
  border-color:#1f262d !important; color:#59636b !important; cursor:not-allowed;}
[data-testid="stHeaderActionElements"], .stMarkdown h1 a, .stMarkdown h2 a, .stMarkdown h3 a {display:none !important;}
.tda-hint {opacity:.72; font-size:.88rem; line-height:1.4; margin-bottom:.5rem;}
.tda-card {border:1px solid rgba(128,128,128,.28); border-radius:12px;
           padding:12px 16px; margin-bottom:10px; height:100%;}
.tda-card .k {opacity:.65; font-size:.74rem; text-transform:uppercase; letter-spacing:.05em;}
.tda-card .v {font-size:1.05rem; font-weight:600; margin-top:2px;}
.tda-card .s {opacity:.7; font-size:.84rem; margin-top:2px;}
/* step 1 panel */
.st-key-tda_hist {background:#07090b; border:1px solid #1c242b; border-left:3px solid #1F86B3;
  border-radius:12px; padding:12px 14px; gap:.55rem !important;}
.tda-hist-t {font-weight:600; font-size:.95rem; margin:0 0 2px !important; line-height:1.5;}
.tda-hist-t span {font-weight:400; color:#8a949c; font-size:.82rem; margin-left:8px;}
.tda-count {font-size:1.05rem; margin:0 !important; line-height:2rem;}
[data-testid="stMarkdownContainer"]:has(> .tda-hist-t),
[data-testid="stMarkdownContainer"]:has(> .tda-count) {margin-bottom:0 !important;}
.tda-count b {font-size:1.25rem; font-weight:650; margin-right:2px;}
.tda-count span {color:#8a949c; font-size:.85rem; margin-left:10px;}
.stButton > button[data-testid="stBaseButton-tertiary"] {background:transparent !important;
  border:none !important; color:#8fc6de; min-height:2rem;}
.stButton > button[data-testid="stBaseButton-tertiary"]:hover {color:#fff;}
/* P3 opacity: just the bar, no numbers */
.st-key-p3_op_box [data-testid="stSliderThumbValue"],
.st-key-p3_op_box [data-testid="stSliderTickBar"] {display:none !important;}
/* ================= polish: steps, stand form, buttons ================= */
/* the 3 steps: one calm bar, each step its own colour, current step glows */
.st-key-step [data-testid="stButtonGroup"] > div, .st-key-step div[role="radiogroup"] {
  gap:6px !important; background:#06080a; border:1px solid #161c22; border-radius:14px; padding:5px;}
.st-key-step button {border-radius:10px !important; font-weight:600 !important; letter-spacing:.01em;
  background:transparent !important; color:#7d8890 !important; border:1px solid transparent !important;
  min-height:2.55rem; transition:all .18s ease;}
.st-key-step button:hover {color:#e6ebee !important; background:#0d1216 !important;}
.st-key-step button p::before {content:""; display:inline-block; width:8px; height:8px;
  border-radius:50%; margin-right:9px; vertical-align:1px; background:currentColor; opacity:.9;}
.st-key-step button:nth-of-type(1) p::before {background:#2BA3D6;}
.st-key-step button:nth-of-type(2) p::before {background:#E0953F;}
.st-key-step button:nth-of-type(3) p::before {background:#86B24A;}
.st-key-step button:nth-of-type(1)[aria-checked="true"] {color:#fff !important;
  background:linear-gradient(180deg,rgba(43,163,214,.30),rgba(43,163,214,.12)) !important;
  border-color:rgba(43,163,214,.55) !important; box-shadow:0 0 18px rgba(43,163,214,.18);}
.st-key-step button:nth-of-type(2)[aria-checked="true"] {color:#fff !important;
  background:linear-gradient(180deg,rgba(224,149,63,.30),rgba(224,149,63,.12)) !important;
  border-color:rgba(224,149,63,.55) !important; box-shadow:0 0 18px rgba(224,149,63,.18);}
.st-key-step button:nth-of-type(3)[aria-checked="true"] {color:#fff !important;
  background:linear-gradient(180deg,rgba(134,178,74,.30),rgba(134,178,74,.12)) !important;
  border-color:rgba(134,178,74,.55) !important; box-shadow:0 0 18px rgba(134,178,74,.18);}
.st-key-step button p {overflow:visible !important; padding-left:2px;}
.st-key-step button[aria-checked="true"] p::before {width:9px; height:9px;}

/* stand header */
.tda-standh {font-size:1.45rem !important; font-weight:700 !important; letter-spacing:-.01em;}
.tda-standh span {font-size:.82rem !important; color:#7d8890 !important; margin-left:10px !important;
  padding:2px 9px; border:1px solid #1d252c; border-radius:999px; background:#0a0e11;}

/* progress bar: thin, soft */
[data-testid="stProgress"] p {font-size:.78rem !important; color:#8a949c !important;
  text-transform:uppercase; letter-spacing:.07em; font-weight:600;}
[data-testid="stProgressBarTrack"] {height:6px !important; border-radius:999px !important;
  background:#11171c !important; overflow:hidden;}
[data-testid="stProgressBarTrack"] > div {border-radius:999px !important;
  background:linear-gradient(90deg,#E0953F,#f4bd77) !important;}

/* the two form cards: numbered badge, soft tint, coloured edge */
[class*="st-key-grp_sp"], [class*="st-key-grp_ht"] {position:relative; border-radius:16px;
  padding:16px 18px 14px !important; gap:.75rem !important; border:1px solid #182027;
  box-shadow:0 1px 0 rgba(255,255,255,.02) inset, 0 10px 30px rgba(0,0,0,.35);}
[class*="st-key-grp_sp"] {background:linear-gradient(180deg,rgba(45,190,170,.07),rgba(45,190,170,.015) 55%,#07090b);
  border-top:2px solid rgba(45,190,170,.75) !important;}
[class*="st-key-grp_ht"] {background:linear-gradient(180deg,rgba(160,125,225,.07),rgba(160,125,225,.015) 55%,#07090b);
  border-top:2px solid rgba(160,125,225,.75) !important;}
.tda-grp-t {display:flex; align-items:center; gap:10px; font-weight:700; font-size:1rem;
  margin:0 0 2px !important; line-height:1.4; color:#eef2f4 !important;}
.tda-grp-t i {font-style:normal; display:inline-flex; align-items:center; justify-content:center;
  width:24px; height:24px; border-radius:50%; font-size:.8rem; font-weight:700; color:#06080a;}
.tda-grp-t.sp i {background:#3cc7b4; box-shadow:0 0 12px rgba(60,199,180,.45);}
.tda-grp-t.ht i {background:#ad8ce8; box-shadow:0 0 12px rgba(173,140,232,.45);}
.tda-grp-t span {font-weight:500; color:#7d8890; font-size:.78rem; margin-left:auto;
  text-transform:uppercase; letter-spacing:.07em;}
[data-testid="stMarkdownContainer"]:has(> .tda-grp-t) {margin-bottom:0 !important;}
/* labels and help icons quieter */
[class*="st-key-grp_"] label p {font-size:.85rem !important; color:#b9c2c8 !important; font-weight:500;}
[data-testid="stTooltipIcon"] svg {opacity:.45;}
[data-testid="stTooltipIcon"]:hover svg {opacity:1;}
/* inputs: one height, one surface, focus ring in the card colour */
[class*="st-key-grp_"] [data-testid="stTextInputRootElement"],
[class*="st-key-grp_"] [data-testid="stSelectbox"] [role="group"] {
  background:#0c1115 !important; border:1px solid #1e272e !important; border-radius:10px !important;
  transition:border-color .15s, box-shadow .15s;}
[class*="st-key-grp_sp"] [data-testid="stTextInputRootElement"]:focus-within,
[class*="st-key-grp_sp"] [data-testid="stSelectbox"] [role="group"]:focus-within {border-color:#3cc7b4 !important;
  box-shadow:0 0 0 3px rgba(60,199,180,.15);}
/* sliders coloured per card */
/* slider fill + thumb follow the card colour (hue-shift of the app blue) */
[class*="st-key-grp_sp"] [data-testid="stSlider"] [style*="touch-action"] > div:first-child,
[class*="st-key-grp_sp"] [data-testid="stSlider"] [style*="translate(-50%, -50%)"] {filter:hue-rotate(-26deg) saturate(1.15);}
[class*="st-key-grp_ht"] [data-testid="stSlider"] [style*="touch-action"] > div:first-child,
[class*="st-key-grp_ht"] [data-testid="stSlider"] [style*="translate(-50%, -50%)"] {filter:hue-rotate(68deg) saturate(.9) brightness(1.25);}
[class*="st-key-grp_"] [data-testid="stSlider"] [style*="translate(-50%, -50%)"] {box-shadow:0 0 0 4px rgba(255,255,255,.06);}
[class*="st-key-grp_"] [data-testid="stSliderThumbValue"] {filter:none;}
[class*="st-key-grp_sp"] [data-testid="stSliderThumbValue"] {color:#5fd6c6 !important; font-weight:700;}
[class*="st-key-grp_ht"] [data-testid="stSliderThumbValue"] {color:#c3a9f0 !important; font-weight:700;}
/* save row: big primary, quiet secondary */
[data-testid="stFormSubmitButton"] button {border-radius:12px !important; min-height:2.9rem;}
[data-testid="stFormSubmitButton"] button[kind="primaryFormSubmit"],
[data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-primaryFormSubmit"] {
  background:linear-gradient(180deg,#2a9fd2,#1F86B3) !important; border:none !important; color:#fff !important;
  font-weight:700 !important; box-shadow:0 6px 20px rgba(31,134,179,.35);}
[data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-secondaryFormSubmit"] {
  background:#0b0f12 !important; border:1px solid #26303a !important; color:#c4ccd2 !important;}
/* shadow tool button: dashed, inviting */
[class*="st-key-grp_ht"] [data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-secondaryFormSubmit"] {background:rgba(173,140,232,.06) !important;
  border:1px dashed rgba(173,140,232,.55) !important; color:#d9cbf5 !important; font-weight:600;}
[class*="st-key-grp_ht"] [data-testid="stFormSubmitButton"] button[data-testid="stBaseButton-secondaryFormSubmit"]:hover {background:rgba(173,140,232,.14) !important;
  border-style:solid !important; color:#fff !important;}
/* no-merch checkbox as a quiet chip */
[class*="st-key-nomerch"] {background:#0a0e11; border:1px solid #1a2128; border-radius:12px; padding:8px 12px;}
</style>
"""

# widget values that must survive when their step isn't on screen
_KEEP_KEYS = ["project_code", "rep_disposition", "rep_legal", "rep_veg", "rep_other",
              "rep_fma", "rep_nofma", "rep_waiver", "rep_just", "p3_on", "p3_op",
              "show_p3_viewer"]


def _keep_widget_state():
    ss = st.session_state
    for k in _KEEP_KEYS:
        if k in ss:
            ss[k] = ss[k]


def _section(title, sub=None):
    """Clean section heading (replaces the old emoji headings)."""
    st.markdown(f"<div class='tda-sec'><div class='tda-sec-t'>{_esc(title)}</div>"
                + (f"<div class='tda-sec-s'>{_esc(sub)}</div>" if sub else "") + "</div>",
                unsafe_allow_html=True)


def _card(name):
    """Bordered card for a section (plain container on older Streamlit)."""
    for kw in ({"border": True, "key": f"tda_card_{name}"}, {"border": True}, {}):
        try:
            return st.container(**kw)
        except TypeError:
            continue
    return st.container()


def _cols(spec, **kw):
    try:
        return st.columns(spec, **kw)
    except TypeError:
        kw.pop("vertical_alignment", None)
        return st.columns(spec, **kw)


def _esc(s):
    import html
    return html.escape(str(s))


def reset_project():
    ss = st.session_state
    for key in list(ss.keys()):
        del ss[key]


def _go_step(n):
    st.session_state.step = n
    st.session_state.selected_chunk = None
    st.session_state._form_cid = None
    st.session_state.shadow_on = False


def _region_text(ss):
    tda, raw = ss.region_tda, ss.region_raw
    if not tda and not raw:
        return "Not found", ""
    if not tda:
        return raw, "No TDA table for this region, Boreal is used by default"
    return tda, (raw if raw and raw.lower() != tda.lower() else "")


def p3_sheets_for(ats_text):
    """One P3 sheet per township the footprint touches, in order: [(code, path or None)]."""
    out, seen = [], set()
    for lab in [l.strip() for l in (ats_text or "").split(",") if l.strip()]:
        code = ats_to_p3(lab)
        if not code or code in seen:
            continue
        seen.add(code)
        files = find_p3_files(code)
        out.append((code, files[0] if files else None))
    return out


def get_p3_overlay(ss):
    """The P3 sheet(s) for this footprint, lined up on the map. Returns
    (list of overlays or None, short message if something couldn't be shown).
    A footprint inside one township shows the whole sheet as before. A long
    footprint (e.g. a pipeline) shows every township's sheet, each trimmed to
    its section grid so they sit side by side."""
    sheets = p3_sheets_for(ss.ats_text)
    found = [(c, f) for c, f in sheets if f is not None]
    missing = [c for c, f in sheets if f is None]
    if not found:
        code = sheets[0][0] if sheets else None
        return None, f"No P3 sheet in the P3 Maps folder for {code or 'this location'}."
    multi = len(found) > 1
    fpb = tuple(round(v, 5) for v in ss.footprint.total_bounds) if ss.get("footprint") is not None else None
    overlays, problems = [], []
    port = _img_server_port()
    for code, f in found:
        sig = _raster_sig(f)
        if port:
            try:
                src = _p3_tile_source(str(f), sig, multi)
            except Exception:
                src = None
            if src:
                key, bounds = src
                overlays.append({"tiles": f"http://127.0.0.1:{port}/p3t/{key}/{{z}}/{{x}}/{{y}}.png",
                                 "bounds": bounds})
                continue
        try:
            layers = p3_sheet_layers(str(f), sig, multi, fpb) if fpb else None
        except Exception as e:
            problems.append(f"{f.name} ({e})")
            continue
        if not layers:
            problems.append(f.name)
            continue
        for i, (png, bounds) in enumerate(layers):
            key = (str(f), sig, multi, fpb, i)
            url = _SHARED["img_urls"].get(key)
            if url is None:
                name = hashlib.md5(repr(key).encode()).hexdigest() + ".png"
                url = _serve_image(name, png)
                if url:
                    _SHARED["img_urls"][key] = url
            if url is None:
                import base64
                url = "data:image/png;base64," + base64.b64encode(png).decode()
            overlays.append({"uri": url, "bounds": bounds})
    msg = []
    if problems:
        msg.append("Couldn't line up " + ", ".join(problems) + ".")
    if missing:
        msg.append("No P3 sheet for " + ", ".join(missing) + ".")
    return (overlays or None), " ".join(msg)


# ---------------------------------------------------------------------------
# Upload + summary
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _logo_uri(sig):
    import base64
    f = APP_DIR / "AiM_White.png"
    return "data:image/png;base64," + base64.b64encode(f.read_bytes()).decode()


def logo_html(height):
    """AiM logo (AiM_White.png in the app folder), straight on the black
    background. Empty if the file isn't there."""
    f = APP_DIR / "AiM_White.png"
    if not f.exists():
        return ""
    try:
        uri = _logo_uri(f.stat().st_mtime)
    except Exception:
        return ""
    return f"<img src='{uri}' alt='AiM' style='height:{height}px;display:block'>"


_START_CSS = """
<style>
.tda-hero {display:flex;flex-direction:column;align-items:center;text-align:center;
  margin:7vh 0 2.4rem;position:relative;}
.tda-hero::before {content:"";position:absolute;top:-40px;left:50%;width:520px;height:260px;
  transform:translateX(-50%);pointer-events:none;
  background:radial-gradient(ellipse at center, rgba(24,113,149,.22), rgba(0,0,0,0) 70%);}
.tda-hero img {position:relative;filter:drop-shadow(0 4px 18px rgba(0,0,0,.6));}
.tda-bar {width:72px;height:3px;border-radius:2px;margin:1.5rem 0 1.2rem;
  background:linear-gradient(90deg,#187195,#B7742A,#B7A732,#7F953A);}
.tda-h1 {font-size:2.3rem;font-weight:700;letter-spacing:.01em;position:relative;}
.tda-sub {color:#9aa3ab;font-size:1rem;margin-top:.45rem;position:relative;}
.st-key-tda_upload [data-testid="stFileUploaderDropzone"] {
  border:1.5px dashed #3c4650;border-radius:16px;background:#0a0d10;
  padding:2.4rem 1.6rem;transition:border-color .15s, background .15s;}
.st-key-tda_upload [data-testid="stFileUploaderDropzone"]:hover {
  border-color:#187195;background:#0c1418;}
.tda-steps {display:flex;gap:14px;justify-content:center;margin:2.2rem auto 0;max-width:900px;
  flex-wrap:wrap;}
.tda-step {flex:1 1 220px;max-width:290px;background:#0a0d10;border:1px solid #1d242b;
  border-radius:14px;padding:16px 18px;text-align:left;}
.tda-step b {display:block;font-size:.98rem;margin:6px 0 4px;color:#e8ecef;}
.tda-desc {font-size:.86rem;color:#8d969e;line-height:1.4;}
.tda-num {display:inline-flex;width:26px;height:26px;border-radius:50%;align-items:center;
  justify-content:center;font-weight:700;font-size:.85rem;color:#fff;}
.tda-foot {text-align:center;color:#55606a;font-size:.8rem;margin-top:3rem;letter-spacing:.04em;}
[data-testid="stSpinner"] {display:none !important;}
@keyframes tdaGrow {from {width:72px;} to {width:340px;}}
@keyframes tdaSweep {from {background-position:0% 0;} to {background-position:-200% 0;}}
.tda-bar.loading {width:340px;height:4px;
  background:linear-gradient(90deg,#187195,#B7742A,#B7A732,#7F953A,#187195,#B7742A,#B7A732,#7F953A,#187195);
  background-size:200% 100%;box-shadow:0 0 14px rgba(24,113,149,.55);
  animation:tdaGrow .6s ease-out, tdaSweep 1.4s linear infinite;}
.tda-bar.failed {width:340px;height:4px;background:#C0392B;box-shadow:0 0 12px rgba(192,57,43,.5);}
.tda-loadtxt {text-align:center;color:#9aa3ab;font-size:.95rem;margin:-1.3rem 0 1.6rem;
  letter-spacing:.01em;}
.tda-track {width:360px;height:4px;border-radius:3px;background:#161c21;margin:1.5rem 0 .45rem;
  overflow:hidden;position:relative;}
.tda-fill {height:100%;border-radius:3px;
  background:linear-gradient(90deg,#187195,#B7742A,#B7A732,#7F953A,#187195,#B7742A,#B7A732,#7F953A,#187195);
  background-size:200% 100%;box-shadow:0 0 14px rgba(24,113,149,.6);}
.tda-pct {font-size:.78rem;color:#6f7a83;letter-spacing:.08em;margin-bottom:.8rem;}
.tda-list {margin-top:1.4rem;width:420px;max-width:92vw;text-align:left;position:relative;}
.tda-li {display:flex;align-items:center;gap:12px;padding:7px 4px;font-size:.93rem;
  border-bottom:1px solid #12171b;transition:opacity .3s;}
.tda-li .l {flex:1;}
.tda-li .r {color:#8fb8cc;font-size:.82rem;max-width:200px;overflow:hidden;text-overflow:ellipsis;
  white-space:nowrap;}
.tda-li.todo {opacity:.35;}
.tda-li.now .l {color:#fff;font-weight:600;}
.tda-ok {width:18px;height:18px;border-radius:50%;background:#7F953A;color:#000;font-size:.7rem;
  display:inline-flex;align-items:center;justify-content:center;font-weight:800;
  animation:tdaPop .35s ease-out;}
.tda-dot {width:18px;height:18px;display:inline-flex;align-items:center;justify-content:center;}
.tda-dot::after {content:"";width:6px;height:6px;border-radius:50%;background:#3a444c;}
.tda-spin {width:18px;height:18px;border-radius:50%;border:2px solid #23303a;
  border-top-color:#1F86B3;border-right-color:#1F86B3;animation:tdaRot .7s linear infinite;
  box-sizing:border-box;}
@keyframes tdaRot {to {transform:rotate(360deg);}}
@keyframes tdaPop {0% {transform:scale(.3);opacity:0;} 70% {transform:scale(1.15);} 100% {transform:scale(1);opacity:1;}}
</style>
"""


def _hero_html(state="", sub="Drop in a project footprint to get started"):
    logo = logo_html(110) or "<div style='font-size:64px'>🌲</div>"
    return ("<div class='tda-hero'>" + logo +
            f"<div class='tda-bar {state}'></div><div class='tda-h1'>Timber Damage Assessment</div>"
            f"<div class='tda-sub'>{_esc(sub)}</div></div>")


class _Loader:
    """Loading screen: the AiM line fills up as a progress bar, and a checklist
    ticks off each step with what it found."""
    def __init__(self, hero_ph, name, steps):
        self.ph, self.name = hero_ph, name
        self.steps = list(steps)           # [(key, label)]
        self.state = {k: "todo" for k, _ in self.steps}
        self.result = {}
        self.pct = 0.0
        self.n = 0

    def _render(self):
        done = sum(v == "done" for v in self.state.values())
        cur = 0.5 if any(v == "now" for v in self.state.values()) else 0
        pct = min(100.0, 100.0 * (done + cur) / len(self.steps))
        self.n += 1
        anim = f"tdaFill{self.n}"
        rows = []
        for k, label in self.steps:
            stt = self.state[k]
            icon = ("<span class='tda-ok'>✓</span>" if stt == "done" else
                    "<span class='tda-spin'></span>" if stt == "now" else
                    "<span class='tda-dot'></span>")
            res = self.result.get(k, "")
            rows.append(f"<div class='tda-li {stt}'>{icon}<span class='l'>{_esc(label)}</span>"
                        f"<span class='r'>{_esc(res)}</span></div>")
        logo = logo_html(110) or "<div style='font-size:64px'>🌲</div>"
        html = (f"<style>@keyframes {anim} {{from {{width:{self.pct:.1f}%;}} "
                f"to {{width:{pct:.1f}%;}}}}</style>"
                "<div class='tda-hero'>" + logo +
                "<div class='tda-track'><div class='tda-fill' "
                f"style='width:{pct:.1f}%;animation:{anim} .5s ease-out, tdaSweep 1.4s linear infinite'>"
                "</div></div>"
                f"<div class='tda-pct'>{pct:.0f}%</div>"
                "<div class='tda-h1'>Timber Damage Assessment</div>"
                f"<div class='tda-sub'>Setting up {_esc(self.name)}</div>"
                "<div class='tda-list'>" + "".join(rows) + "</div></div>")
        self.pct = pct
        self.ph.markdown(html, unsafe_allow_html=True)

    def go(self, key):
        for k in self.state:
            if self.state[k] == "now":
                self.state[k] = "done"
        if key in self.state:
            self.state[key] = "now"
        self._render()

    def done(self, key, result=""):
        if key in self.state:
            self.state[key] = "done"
            self.result[key] = result
        self._render()

    def skip(self, key, result="skipped"):
        self.done(key, result)


def render_upload_screen():
    st.markdown(_START_CSS, unsafe_allow_html=True)
    hero = st.empty()
    msg = st.empty()
    _l, mid, _r = st.columns([1, 1.5, 1])
    with mid:
        try:
            box = st.container(key="tda_upload")
        except TypeError:  # older Streamlit
            box = st.container()
        with box:
            up = st.file_uploader("Footprint: zipped shapefile, KMZ, KML or GPX",
                                  type=FOOTPRINT_TYPES)
    if up:
        msg.markdown("<style>.st-key-tda_upload{display:none}</style>",
                     unsafe_allow_html=True)   # only the loader shows while loading
        hero.markdown(_hero_html("loading", f"Setting up {Path(up.name).stem}"),
                      unsafe_allow_html=True)
    else:
        hero.markdown(_hero_html(), unsafe_allow_html=True)
    cards = st.empty()   # step cards; cleared while a project loads
    if not up:
        steps = [("#187195", "1", "Cut into stands", "Split the footprint along stand lines, "
                  "with P3 sheets, AVI and past assessments on the map."),
                 ("#B7742A", "2", "Fill in stands", "Density, height and species. AVI codes, "
                  "volumes and loads are worked out for you."),
                 ("#7F953A", "3", "Report & export", "Shapefile, master layer record and the "
                  "Timber Salvage form in one click.")]
        cards.markdown("<div class='tda-steps'>" + "".join(
            f"<div class='tda-step'><span class='tda-num' style='background:{c}'>{n}</span>"
            f"<b>{t}</b><div class='tda-desc'>{d}</div></div>" for c, n, t, d in steps) + "</div>"
            "<div class='tda-foot'>AiM LAND SERVICES LTD.  ·  ENVIRONMENTAL</div>",
            unsafe_allow_html=True)
    if not up:
        return
    ss = st.session_state
    steps = [("fp", "Reading the footprint"), ("ats", "Legal land location"),
             ("reg", "Natural region"), ("fma", "FMA"), ("hist", "Past assessments")]
    steps.append(("avi", "AVI stands"))
    if P3_FOLDER.exists():
        steps.append(("p3", "P3 sheets"))
    steps.append(("wb", "Imagery history"))
    steps.append(("map", "Opening the map"))
    load = _Loader(hero, Path(up.name).stem, steps)
    if True:
        try:
            load.go("fp")
            fp = load_footprint_from_zip(up)
            geom = fp.geometry.iloc[0]
            wayback_start(geom.centroid.y, geom.centroid.x)   # runs while the rest loads
            load.done("fp", f"{geom_area_ha(geom):.3f} ha")
            load.go("ats")
            labels, subset = ats_query(geom, load_ats_layer())
            load.done("ats", (labels[0] + (f" +{len(labels) - 1}" if len(labels) > 1 else ""))
                      if labels else "not found")
            load.go("reg")
            regions = load_regions_layer()
            region_tda, region_raw, multi = "", "", False
            if regions is not None:
                region_tda, region_raw = detect_region(geom, regions)
                nr = _find_field(regions, ["NRNAME", "Natural_Region", "NAT_REGION", "REGION"])
                try:
                    g = gpd.GeoSeries([geom], crs=DISPLAY_EPSG).to_crs(regions.crs).iloc[0]
                    multi = bool(nr) and regions[regions.geometry.intersects(g)][nr].nunique() > 1
                except Exception:
                    multi = False
            load.done("reg", region_raw or region_tda or "not found")
            load.go("fma")
            fma_list = fma_for_footprint(geom)
            load.done("fma", (fma_list[0].split(" (")[0] if fma_list else "none"))
            load.go("hist")
            history = master_near(geom)
            hist_ov = history_overlap(geom, history)
            load.done("hist", f"{len(hist_ov)} stands overlap" if hist_ov is not None else "none")
            avi = None
            load.go("avi")
            src = avi_source()
            if src is None:
                load.done("avi", _AVI_WHY.get("msg") or "no AVI data found")
            else:
                try:
                    avi = avi_near(geom.wkt)
                    load.done("avi", f"{len(avi)} nearby" if avi is not None
                              else f"none near here ({Path(src[0]).name}, {src[1]})")
                except Exception as e:
                    load.done("avi", f"couldn't read it: {str(e)[:120]}")
            ss.avi_status = load.result.get("avi", "")
        except Exception as e:
            hero.markdown(_hero_html("failed", "Could not load that footprint"),
                          unsafe_allow_html=True)
            msg.markdown(f"<div class='tda-loadtxt' style='color:#e57373'>{_esc(str(e))}</div>",
                         unsafe_allow_html=True)
            return
        ss.footprint = fp
        ss.footprint_name = Path(up.name).stem
        ss.chunks = assign_regions(new_chunks_gdf([geom]), regions)
        ss.cut_lines = []
        ss.merges = []
        ss.chunk_history = []
        ss.base_stands = None
        ss.history, ss.hist_overlap = history, hist_ov
        ss.avi = avi
        ss.master_saved = None
        ss.ats_text = ", ".join(labels)
        ss.ats_subset = subset
        ss.region_tda, ss.region_raw, ss.multi_region = region_tda, region_raw, multi
        ss.fma_list = fma_list
        ss.p3_sheet = ""
        if P3_FOLDER.exists():
            load.go("p3")
            names = [f.name for _, f in p3_sheets_for(ss.ats_text) if f is not None] if labels else []
            if names:
                ss.p3_sheet = ", ".join(names)
                get_p3_overlay(ss)
                load.done("p3", f"{len(names)} sheet{'s' if len(names) > 1 else ''} lined up")
            else:
                load.done("p3", "none for this location")
            if labels:
                start_species_warmup(labels)  # reads P3 species in the background
        ss.step = 1
        ss.show_summary = False  # go straight to cutting
        region, sub = _region_text(ss)
        bits = [region + (f" ({sub})" if sub else ""),
                "FMA: " + (ss.fma_list[0] if ss.fma_list else "none found"),
                (f"{len(ss.p3_sheet.split(', '))} P3 sheets found"
                 if ", " in ss.p3_sheet else "P3 sheet found") if ss.p3_sheet else "no P3 sheet"]
        if hist_ov is not None:
            projs = sorted({_txt(p) for p in hist_ov.get("Project_Co", []) if _txt(p)})
            bits.append(f"{len(hist_ov)} past stands here"
                        + (f" ({', '.join(projs[:2])}{'…' if len(projs) > 2 else ''})" if projs else ""))
        ss.toast = "Loaded · " + " · ".join(bits)
        if ss.region_raw and not ss.region_tda:
            ss.flash = (f"This footprint is in the {ss.region_raw} region, which has no TDA "
                        f"table. The Boreal table is used.")
        load.go("wb")
        c = geom.centroid
        wb = wayback_get(c.y, c.x, wait=25)
        ss.wayback = wb["versions"] if wb else []
        ss.esri_maxz = wb["esri_maxz"] if wb else None
        if wb and wb["versions"]:
            n = len(wb["versions"])
            load.done("wb", f"{n} date{'s' if n != 1 else ''}, back to "
                            f"{wb['versions'][-1]['date'][:4]}")
        else:
            load.done("wb", "not reachable" if wb is None else "none here")
        load.go("map")
        time.sleep(0.35)   # let the last tick show
    st.rerun()


def render_summary(ss):
    fp_ha = geom_area_ha(ss.footprint.geometry.iloc[0])
    st.markdown("## ✅ Footprint loaded")
    st.markdown(f"<div class='tda-hint'>{_esc(ss.footprint_name)}</div>",
                unsafe_allow_html=True)
    region, region_sub = _region_text(ss)
    fma = ss.fma_list[0] if ss.fma_list else "None found"
    fma_sub = (f"+ {len(ss.fma_list) - 1} more" if len(ss.fma_list) > 1 else
               ("" if ss.fma_list else "You can tick None in the report"))
    labels = [l for l in ss.ats_text.split(", ") if l]
    legal = labels[0] if labels else "Not found"
    legal_sub = f"+ {len(labels) - 1} more quarter(s)" if len(labels) > 1 else ""
    p3_names = [n for n in ss.p3_sheet.split(", ") if n]
    p3 = p3_names[0] if p3_names else "Not found"
    p3_sub = ((f"+ {len(p3_names) - 1} more sheet(s). " if len(p3_names) > 1 else "")
              + "Shown on the map. Species are read in the background."
              if p3_names else "No matching sheet in the P3 Maps folder")
    cards = [("Area", f"{fp_ha:.3f} ha", ""),
             ("Natural region", region, region_sub),
             ("FMA", fma, fma_sub),
             ("Legal land location", legal, legal_sub),
             ("P3 sheet", p3, p3_sub)]
    for col, (k, v, s) in zip(st.columns(len(cards)), cards):
        col.markdown(f"<div class='tda-card'><div class='k'>{_esc(k)}</div>"
                     f"<div class='v'>{_esc(v)}</div><div class='s'>{_esc(s)}</div></div>",
                     unsafe_allow_html=True)
    if ss.region_raw and not ss.region_tda:
        st.warning(f"This footprint is in the {ss.region_raw} region, which has no TDA "
                   f"table. The Boreal table is used; you can change it per stand.")
    st.write("")
    c1, c2, _ = st.columns([1, 1, 3])
    if c1.button("Start cutting →", type="primary", use_container_width=True):
        ss.show_summary = False
        st.rerun()
    if c2.button("Load a different file", use_container_width=True):
        reset_project()
        st.rerun()


# ---------------------------------------------------------------------------
# Main screen
# ---------------------------------------------------------------------------

def render_header(ss):
    """One slim row: logo and project name, the three steps, project details
    (tucked in a popover) and New project. Returns the current step."""
    fp_ha = geom_area_ha(ss.footprint.geometry.iloc[0])
    region, region_sub = _region_text(ss)
    labels = [l for l in ss.ats_text.split(", ") if l]
    h1, h2, h3, h4 = _cols([2.4, 5, 0.85, 0.95], vertical_alignment="center")
    logo = logo_html(26) or "<span style='font-size:1.3rem'>🌲</span>"
    h1.markdown(f"<div class='tda-head'>{logo}<span class='tda-vr'></span>"
                f"<span class='tda-title' title='{_esc(ss.footprint_name)}'>"
                f"{_esc(ss.footprint_name)}</span></div>", unsafe_allow_html=True)
    with h2:
        step = step_picker(ss)
    with h3.popover("Details", use_container_width=True):
        rows = [("Area", f"{fp_ha:.3f} ha"),
                ("Natural region", region + (f" · {region_sub}" if region_sub else "")),
                ("FMA", ", ".join(ss.fma_list) if ss.fma_list else "None found"),
                ("Legal land location", ", ".join(labels) if labels else "Not found"),
                ("P3 sheet", ss.p3_sheet or "Not found")]
        if ss.get("hist_overlap") is not None:
            rows.append(("Past assessments", f"{len(ss.hist_overlap)} stands overlap"))
        if ss.get("avi_status"):
            rows.append(("AVI", ss.avi_status))
        ll = footprint_centroid(ss)
        if ll:
            rows.append(("Centroid (lat, long)", f"{ll[0]:.6f}, {ll[1]:.6f}"))
        st.markdown("<div class='tda-details'>" + "".join(
            f"<div><span>{_esc(k)}</span>{_esc(v)}</div>" for k, v in rows) + "</div>",
            unsafe_allow_html=True)
    with h4.popover("New project", use_container_width=True):
        st.caption("Clears this project. Export first if you need it.")
        if st.button("Start over", type="primary", use_container_width=True):
            reset_project()
            st.rerun()
    return step


def step_picker(ss):
    opts = [1, 2, 3]
    picker = getattr(st, "segmented_control", None)
    val = None
    if picker is not None:
        for kw in ({"required": True, "width": "stretch"}, {"required": True}, {}):
            try:
                val = picker("Step", opts, format_func=STEPS.get, key="step",
                             label_visibility="collapsed", **kw)
                break
            except TypeError:
                continue
    else:
        val = st.radio("Step", opts, format_func=STEPS.get, key="step",
                       horizontal=True, label_visibility="collapsed")
    if val is None:
        val = ss.get("step_last", 1)
    ss.step_last = val
    return val


def _undo():
    ss = st.session_state
    last = ss.chunk_history.pop()
    if isinstance(last, tuple):
        ss.chunks, ss.cut_lines = last[0], list(last[1])
        ss.merges = list(last[2]) if len(last) > 2 else ss.merges
        if len(last) > 3:
            ss.base_stands = last[3]
    else:
        ss.chunks = last


def _merge_cb(key):
    """Merge the stands picked in the list into one stand."""
    ss = st.session_state
    ids = [int(c) for c in (ss.get(key) or [])]
    if len(ids) < 2:
        return
    old = ss.chunks
    rows = [old[old["chunk_id"] == c].iloc[0] for c in ids if (old["chunk_id"] == c).any()]
    pts = []
    for r in rows:
        p = r.geometry.representative_point()
        pts.append((p.x, p.y))
    ss.chunk_history = (ss.chunk_history + [(old.copy(), list(ss.cut_lines),
                                             list(ss.merges), ss.get("base_stands"))])[-20:]
    merges = list(ss.merges) + [pts]
    new = rebuild_stands(ss.footprint.geometry.iloc[0], ss.cut_lines, old, merges,
                         ss.get("base_stands"))
    # the merged stand takes the details of the first filled stand picked
    src = next((r for r in rows if bool(r["filled"])), rows[0])
    hit = new.index[new.geometry.intersects(Point(*pts[0]).buffer(1e-9))]
    if len(hit):
        i = hit[0]
        for c in ATTR_DEFAULTS:
            if c in src.index:
                new.at[i, c] = src[c]
        if bool(src["filled"]) and not bool(src.get("no_merch", False)):
            area = float(new.at[i, "area_ha"])
            cv = round(float(src["c_vol_ha"] or 0) * area, 5)
            dv = round(float(src["d_vol_ha"] or 0) * area, 5)
            new.at[i, "c_vol"], new.at[i, "d_vol"] = cv, dv
            new.at[i, "c_load"], new.at[i, "d_load"] = round(cv / 40, 5), round(dv / 40, 5)
    ss.chunks = assign_regions(new) if ss.multi_region else new
    ss.merges = merges
    ss.merge_nonce += 1
    ss.selected_chunk = None
    ss._form_cid = None
    ss.draw_seq += 1
    ss.toast = f"Merged stands {', '.join(map(str, ids))}"


def render_merge_control(ss):
    if len(ss.chunks) < 2:
        return
    def label(cid):
        r = ss.chunks[ss.chunks["chunk_id"] == cid].iloc[0]
        tag = ""
        if bool(r["filled"]):
            tag = " · no timber" if bool(r.get("no_merch", False)) else f" · {r['avi']}"
        return f"Stand {cid} ({r['area_ha']:.3f} ha{tag})"
    key = f"merge_pick_{ss.merge_nonce}"
    m1, m2 = _cols([3, 1], vertical_alignment="bottom")
    m1.multiselect("Merge stands", [int(c) for c in ss.chunks["chunk_id"]],
                   format_func=label, key=key, placeholder="Pick 2 or more stands",
                   help="Joins the stands into one. Works for neighbours or separate "
                        "pieces. The merged stand keeps the details of the first "
                        "filled stand you pick.")
    m2.button("Merge", use_container_width=True,
              disabled=len(ss.get(key) or []) < 2, on_click=_merge_cb, args=(key,))


def _shadow_active(ss):
    """Shadow measuring only runs while a stand is open in step 2."""
    return (bool(ss.get("shadow_on")) and ss.get("step") == 2
            and ss.get("selected_chunk") is not None)


def _shadow_start():
    st.session_state.shadow_on = True


def _shadow_stop():
    st.session_state.shadow_on = False


def _clear_shadows():
    ss = st.session_state
    ss.shadow_meas = []
    ss.shadow_clear += 1


def _use_shadow_height(cid, h):
    st.session_state[f"ht_{cid}"] = max(0, min(40, int(round(h))))
    _shadow_stop()   # close the measuring tool once the height is used


def imagery_date_label(ss):
    """Short label for the basemap on screen, e.g. '🛰️ Maxar · Aug 2023'."""
    base = ss.get("active_basemap") or basemap_catalog()[1]
    kind = imagery_kind(base)
    if kind == "map":
        return ""
    if kind == "wayback":
        d = _auto_imagery_date(base, 0, 0)
        return f"Esri history · {d:%d %b %Y}" if d else f"{base} · capture date unknown"
    c = ss.footprint.geometry.iloc[0].centroid
    lat, lon = round(c.y, 4), round(c.x, 4)
    info = (maxar_imagery_date(lat, lon) if kind == "maxar" else
            esri_imagery_date(lat, lon) if kind == "esri" else
            sentinel_imagery_date(lat, lon) if kind == "sentinel" else None)
    short = ("Maxar" if kind == "maxar" else "Satellite" if kind == "esri" else
             "Sentinel-2" if kind == "sentinel" else base)
    if info:
        fmt = "%d %b %Y" if kind == "sentinel" else "%b %Y"   # Sentinel is days old
        return f"{short} · {datetime.date.fromisoformat(info['date']):{fmt}}"
    if kind in ("maxar", "esri", "sentinel"):
        return f"{short} · date unavailable"
    return f"{short} · no date published"


def _auto_imagery_date(base, lat, lon):
    """Capture date looked up automatically (Maxar, Esri), else None."""
    kind = imagery_kind(base)
    if kind == "wayback":
        m = re.search(r"(\d{4}-\d{2}-\d{2}) \(captured\)", str(base))
        return datetime.date.fromisoformat(m.group(1)) if m else None
    info = (maxar_imagery_date(round(lat, 4), round(lon, 4)) if kind == "maxar" else
            esri_imagery_date(round(lat, 4), round(lon, 4)) if kind == "esri" else
            sentinel_imagery_date(round(lat, 4), round(lon, 4)) if kind == "sentinel" else None)
    return datetime.date.fromisoformat(info["date"]) if info else None


def shadow_layer_problem(base, lat=None, lon=None):
    """Why tree shadows can't be measured on this layer, or '' if they can.
    Only imagery with a capture date the app finds itself (Maxar, Esri) is allowed,
    so nobody has to type a date."""
    kind = imagery_kind(base)
    if kind == "map":
        return "This is a map, not imagery. Switch to Maxar to measure shadows."
    if kind == "sentinel":
        return ("Sentinel-2 is too coarse (10 m pixels) to see tree shadows. "
                "Switch to Maxar to measure shadows.")
    if kind == "manual":
        return (f"{base} doesn't publish its image date, so heights can't be worked out. "
                "Switch to Maxar to measure shadows.")
    if lat is not None and _auto_imagery_date(base, lat, lon) is None:
        return (f"No capture date found for {base}, so heights can't be worked out. "
                "Switch to Maxar to measure shadows.")
    return ""


# ---------------------------------------------------------------------------
# Tree growth since the imagery date.
# Shadows give the height on the day the photo was taken. Trees have grown since,
# so heights are brought forward to today with a height-age curve by species.
# Site index = dominant height (m) at 50 years breast height age. Defaults are the
# Mixedwood Growth Model's Alberta defaults (Sw 16, pine 18, aspen 18, Sb 10);
# species without their own curve borrow one the same way MGM does (Fb, Fd -> Sw;
# Pb, Bw -> aspen; Lt -> Sb). Years to breast height are rough averages.
# Override site index per species in tda_settings.json, e.g. {"site_index": {"Aw": 20}}.
# ---------------------------------------------------------------------------
GROWTH = {   # species: (site index m @ 50 yr BH age, years to breast height)
    "Aw": (18, 3), "Pb": (18, 3), "Bw": (18, 4),
    "P": (18, 7),
    "Sw": (16, 10), "Fb": (16, 12), "Fd": (16, 10),
    "Sb": (10, 15), "Lt": (10, 8),
}
_GROWTH_SHAPE = 1.5      # Chapman-Richards shape: slow start, fast middle, levels off
_GROWTH_TOP = 1.6        # mature height ~1.6 x site index


def _site_index(sp):
    si, bh = GROWTH.get(sp, (None, None))
    try:
        import json
        f = APP_DIR / "tda_settings.json"
        if f.exists():
            si = float(json.loads(f.read_text()).get("site_index", {}).get(sp, si))
    except Exception:
        pass
    return si, bh


def grow_height(h, sp, years):
    """Height h (m) measured `years` ago, grown forward to today for species sp."""
    si, bh = _site_index(sp)
    if not si or years <= 0 or h <= 0:
        return h
    # a tree already taller than the typical curve allows is on a better site:
    # move it to a higher curve where it sits at 90% of mature height
    si = max(si, h / (0.9 * _GROWTH_TOP))
    top, p = _GROWTH_TOP * si, _GROWTH_SHAPE
    k = -math.log(1 - (si / top) ** (1 / p)) / (50 + bh)     # curve passes through SI
    age = -math.log(1 - (h / top) ** (1 / p)) / k            # how old a tree this tall is
    return top * (1 - math.exp(-k * (age + years))) ** p


def _stand_species(cid):
    v = st.session_state.get(f"dom_{cid}") if cid is not None else None
    return str(v).split(" ")[0] if v else None


def _fp_latlon(ss):
    c = ss.footprint.geometry.iloc[0].centroid
    return c.y, c.x


def _shadow_bases(ss):
    active = ss.get("active_basemap") or basemap_catalog()[1]
    bases = list(dict.fromkeys([m.get("base", active) for m in ss.shadow_meas]))
    if not shadow_layer_problem(active, *_fp_latlon(ss)) and active not in bases:
        bases.append(active)
    return active, bases


def shadow_date_inputs(ss, lat, lon):
    """Capture dates for the layers measured on. Only layers whose date the app
    finds itself are measurable, so there is nothing to type.
    Returns {base: (date, True)}."""
    _, bases = _shadow_bases(ss)
    dates = {}
    for base in bases:
        d = _auto_imagery_date(base, lat, lon)
        if d is not None:
            dates[base] = (d, True)
    return dates


def shadow_results(ss, lat, lon, dates, cid=None, in_form=False):
    """Sun angle, per-tree heights, average, and Clear / Use buttons."""
    def button(label, key, **kw):
        if in_form:
            return st.form_submit_button(label, use_container_width=True, **kw)
        return st.button(label, key=key, use_container_width=True, **kw)

    active, bases = _shadow_bases(ss)
    why = shadow_layer_problem(active, lat, lon)
    if why:
        st.info("📐 " + why + " (Layers menu, top right of the map.)")
    meas = ss.shadow_meas
    if not meas:
        st.caption(f"Measuring on **{active}**: click the base of a tree, then the "
                   f"tip of its shadow. Do a few trees for a good average.")
    sp = _stand_species(cid)
    today = datetime.date.today()
    rows, heights, n, ages = [], [], 0, []
    for base in bases:
        group = [m for m in meas if m.get("base", active) == base]
        if not group:
            continue
        d, auto = dates.get(base, (None, False))
        if d is None:
            continue
        shadow_dir = circular_mean([m["az"] for m in group])
        sol = time_from_shadow(lat, lon, d, shadow_dir)
        if sol is None:
            st.warning(f"On {d:%d %b %Y} the sun never casts shadows toward "
                       f"{compass(shadow_dir)} ({shadow_dir:.0f}°) on {base}. Check the "
                       f"date, and that you clicked the tree base first, then the tip.")
            continue
        when, elev, _ = sol
        local = when + datetime.timedelta(hours=alberta_utc_offset(d))
        st.caption(f"{base} · {d:%d %b %Y}{' (automatic)' if auto else ''} · "
                   f"sun {elev:.1f}° high, taken about {local:%H:%M}")
        tanv = math.tan(math.radians(elev))
        years = max(0.0, (today - d).days / 365.25)
        grow = sp in GROWTH and years >= 0.5
        ages.append((base, d, years))
        for mz in group:
            n += 1
            h = mz["len"] * tanv
            off = abs((mz["az"] - shadow_dir + 180) % 360 - 180)
            now = grow_height(h, sp, years) if grow else h
            heights.append(now)
            row = {"Tree": n, "Imagery": base, "Shadow (m)": round(mz["len"], 1),
                   "Measured (m)": round(h, 1)}
            if grow:
                row["Now (m)"] = round(now, 1)
            row["Check"] = "" if off <= 15 or len(group) < 2 else "not lined up"
            rows.append(row)
    avg = sum(heights) / len(heights) if heights else None
    if ages:
        oldest = max(ages, key=lambda a: a[2])
        yrs = oldest[2]
        age_txt = ("less than a year old" if yrs < 1 else
                   f"{yrs:.0f} yr{'s' if round(yrs) != 1 else ''} old")
        if sp in GROWTH and yrs >= 0.5:
            st.caption(f"🌱 Imagery {oldest[1].year} ({age_txt}). Heights are grown to "
                       f"today for {sp} ({SPECIES_NAMES[sp]}), the dominant species, using "
                       f"Alberta growth curves. Young stands gain more, mature stands "
                       f"barely change.")
        elif yrs >= 0.5:
            st.caption(f"🗓️ Imagery {oldest[1].year} ({age_txt}). Pick the dominant "
                       f"species to grow heights to today.")
    if rows:
        df = pd.DataFrame(rows)
        if df["Imagery"].nunique() == 1:
            df = df.drop(columns=["Imagery"])
        df = df[[c for c in df.columns if c != "Check"] + ["Check"]]
        st.dataframe(df, hide_index=True, use_container_width=True,
                     height=min(38 + 35 * len(rows), 250))
        if any(r["Check"] for r in rows):
            st.caption("\"not lined up\" means that shadow points a different way from "
                       "the others. Re-click it, or clear and measure again.")
        if avg > 40:
            st.warning("That's over 40 m, taller than any stand here. Zoom in closer "
                       "and re-click the tree base and shadow tip.")
    b0, b1, b2 = st.columns(3)
    with b0:
        button("Done", "sh_done", on_click=_shadow_stop)
    with b1:
        button("Clear", "sh_clear", on_click=_clear_shadows, disabled=not meas)
    if cid is not None and avg is not None and 0 < avg <= 40:
        with b2:
            grown = any("Now (m)" in r for r in rows)
            button(f"Use {avg:.0f} m{' now' if grown else ''} ({len(heights)} tree"
                   f"{'s' if len(heights) != 1 else ''})",
                   "sh_use", type="primary", on_click=_use_shadow_height, args=(cid, avg))


def render_shadow_panel(ss):
    """Shadow tool when no stand is open (top of the side panel)."""
    _section("Tree height from shadows")
    c = ss.footprint.geometry.iloc[0].centroid
    dates = shadow_date_inputs(ss, c.y, c.x)
    shadow_results(ss, c.y, c.x, dates)


def _apply_history():
    ss = st.session_state
    base = stands_from_history(ss.footprint.geometry.iloc[0], ss.hist_overlap)
    base = assign_regions(base)
    ss.chunk_history = (ss.chunk_history + [(ss.chunks.copy(), list(ss.cut_lines),
                                             list(ss.merges), ss.get("base_stands"))])[-20:]
    ss.base_stands = base.copy()
    ss.chunks, ss.cut_lines, ss.merges = base, [], []
    ss.selected_chunk, ss._form_cid = None, None
    ss.draw_seq += 1
    inh = int((base["src"] != "").sum())
    ss.toast = (f"Started from {inh} past stand{'s' if inh != 1 else ''}"
                + (f", plus {len(base) - inh} new piece{'s' if len(base) - inh != 1 else ''} to fill in"
                   if len(base) > inh else "") + ". Hectares and volumes recalculated.")


def render_history_box(ss):
    ov = ss.get("hist_overlap")
    if ov is None:
        return
    projs = sorted({_txt(p) for p in ov.get("Project_Co", []) if _txt(p)})
    n = len(ov)
    sub = ", ".join(projs[:2]) + ("…" if len(projs) > 2 else "")
    with st.container(key="tda_hist"):
        st.markdown(f"<div class='tda-hist-t'>↺ {n} past stand{'s' if n != 1 else ''} here"
                    + (f"<span>{_esc(sub)}</span>" if sub else "") + "</div>",
                    unsafe_allow_html=True)
        if ss.get("base_stands") is None:
            st.button("Use previous assessment", type="primary", use_container_width=True,
                      on_click=_apply_history,
                      help="Cuts along the old stand lines and keeps their AVI, species and "
                           "volumes per ha. Hectares are recalculated; new ground starts blank.")
        else:
            st.markdown("<div class='tda-mini' style='margin:0'>Using the previous "
                        "assessment.</div>", unsafe_allow_html=True)


def footprint_centroid(ss):
    """(lat, lon) of the footprint's centre, worked out in metres (Alberta 10-TM)."""
    try:
        g = ss.footprint.to_crs(3400).geometry
        c = (g.union_all() if hasattr(g, "union_all") else g.unary_union).centroid
        pt = gpd.GeoSeries([c], crs=3400).to_crs(4326).iloc[0]
        return pt.y, pt.x
    except Exception:
        return None


def _merge_all():
    ss = st.session_state
    ss.chunk_history = (ss.chunk_history + [(ss.chunks.copy(), list(ss.cut_lines),
                                             list(ss.merges), ss.get("base_stands"))])[-20:]
    ss.chunks = assign_regions(new_chunks_gdf([ss.footprint.geometry.iloc[0]]))
    ss.cut_lines, ss.merges, ss.base_stands = [], [], None
    ss.draw_seq += 1
    ss._form_cid = None


def _undo_cb():
    _undo()
    st.session_state.draw_seq += 1
    st.session_state._form_cid = None


def render_cut_panel(ss):
    n = len(ss.chunks)
    render_history_box(ss)
    if not ss.get("adjust_lines"):
        st.markdown("<div class='tda-mini'>Click across the stand, <b>double-click</b> to "
                    "finish. Start and end outside it.</div>", unsafe_allow_html=True)
    # one quiet row: stand count + area, with Undo / Merge all only when they do something
    total = float(ss.chunks["area_ha"].sum())
    s1, s2, s3 = _cols([2.2, 1, 1.25], vertical_alignment="center")
    s1.markdown(f"<div class='tda-count'><b>{n}</b> stand{'s' if n != 1 else ''}"
                f"<span>{total:.3f} ha</span></div>", unsafe_allow_html=True)
    if ss.chunk_history:
        s2.button("↶ Undo", type="tertiary", use_container_width=True, on_click=_undo_cb)
    if n > 1:
        s3.button("Merge all", type="tertiary", use_container_width=True, on_click=_merge_all,
                  help="Remove every cut and start again with one stand.")
    if ss.cut_lines:
        st.toggle("Adjust cut lines", key="adjust_lines",
                  help="Shows your cut lines in yellow with white dots. Drag a dot to move "
                       "the line; the stands update when you let go.")
    if n > 1:
        cols = ["chunk_id", "area_ha", "avi", "src"] if (ss.chunks["src"] != "").any() \
            else ["chunk_id", "area_ha"]
        view = ss.chunks[cols].rename(
            columns={"chunk_id": "Stand", "area_ha": "Area (ha)", "avi": "AVI", "src": "From"})
        st.dataframe(view, hide_index=True, use_container_width=True,
                     height=min(38 + 35 * n, 280))
        render_merge_control(ss)
    if st.button("Next: fill in stands →", type="primary", use_container_width=True,
                 on_click=_go_step, args=(2,)):
        st.rerun()
    ll = footprint_centroid(ss)
    if ll:
        st.markdown("<div class='tda-mini' style='margin:.8rem 0 1.1rem'>Centroid "
                    "(lat, long)</div>", unsafe_allow_html=True)
        st.code(f"{ll[0]:.6f}, {ll[1]:.6f}", language=None)


def render_fill_panel(ss):
    n = len(ss.chunks)
    done = int(ss.chunks["filled"].sum())
    st.progress(done / n if n else 0.0, text=f"{done} of {n} stands filled in")
    if ss.selected_chunk is not None:
        ss.chunks = render_chunk_form(ss.chunks, ss.selected_chunk)
        return
    has_src = (ss.chunks["src"] != "").any()
    view = ss.chunks[["chunk_id", "area_ha", "avi", "filled"] + (["src"] if has_src else [])].copy()
    view["filled"] = view["filled"].map(lambda v: "✓" if v else "")
    view = view.rename(columns={"chunk_id": "Stand", "area_ha": "Area (ha)",
                                "avi": "AVI", "filled": "Done", "src": "From"})
    tkey = f"stand_tbl_{ss.table_nonce}"

    def _pick():
        sel = st.session_state.get(tkey)
        rows = sel.selection.rows if sel is not None else []
        if rows:
            st.session_state.selected_chunk = int(view.iloc[rows[0]]["Stand"])
            st.session_state.table_nonce += 1

    filled = ss.chunks[ss.chunks["filled"]]
    c1, c2 = st.columns(2)
    c1.metric("Coniferous", f"{filled['c_vol'].sum():.1f} m³",
              f"{math.ceil(filled['c_load'].sum() * 10) / 10:.1f} loads", delta_color="off")
    c2.metric("Deciduous", f"{filled['d_vol'].sum():.1f} m³",
              f"{math.ceil(filled['d_load'].sum() * 10) / 10:.1f} loads", delta_color="off")
    if n and done == n:
        if st.button("Next: report & export →", type="primary", use_container_width=True,
                     on_click=_go_step, args=(3,)):
            st.rerun()
    else:
        st.markdown("<div class='tda-mini'>Click a stand on the map or in the list.</div>",
                    unsafe_allow_html=True)
    try:
        st.dataframe(view, hide_index=True, use_container_width=True,
                     height=min(38 + 35 * n, 320), on_select=_pick,
                     selection_mode="single-row", key=tkey)
    except TypeError:
        st.dataframe(view, hide_index=True, use_container_width=True)
    render_merge_control(ss)


def _apply_map_event(ss, out, cut_mode):
    """Apply a finished cut line or a stand click. Returns True if anything changed."""
    changed = False
    drawing = (out or {}).get("last_active_drawing")
    if drawing:
        props = drawing.get("properties") or {}
        gtype = (drawing.get("geometry") or {}).get("type")
        if props.get("basemap"):
            # which basemap is showing (sent by the map whenever it changes)
            if ss.get("active_basemap") != str(props["basemap"]):
                ss.active_basemap = str(props["basemap"])
                changed = True
            drawing = None
        elif gtype != "LineString":
            drawing = None  # a plain click on a stand / label, not something drawn
    if drawing:
        import json as _json
        h = drawing_hash(_json.dumps({"g": drawing.get("geometry"), "p": props},
                                     sort_keys=True))
        if h not in ss.processed_drawings:
            ss.processed_drawings.add(h)
            ss.draw_seq += 1
            changed = True
            geom = shape(drawing["geometry"])
            if props.get("shadow") and isinstance(geom, LineString):
                why = shadow_layer_problem(ss.get("active_basemap") or basemap_catalog()[1],
                                           *_fp_latlon(ss))
                if why:
                    ss.toast = "Shadow not counted. " + why
                    return True
                from pyproj import Geod
                (lon1, lat1), (lon2, lat2) = list(geom.coords)[:2]
                az, _, dist = Geod(ellps="WGS84").inv(lon1, lat1, lon2, lat2)
                ss.shadow_meas = list(ss.shadow_meas) + [
                    {"lat": lat1, "lon": lon1, "len": float(dist), "az": float(az) % 360,
                     "base": ss.get("active_basemap") or basemap_catalog()[1]}]
                return True
            fp_geom = ss.footprint.geometry.iloc[0]
            snapshot = (ss.chunks.copy(), list(ss.cut_lines), list(ss.merges),
                        ss.get("base_stands"))
            if isinstance(geom, LineString) and "cut_index" in props:
                # a cut line was adjusted: rebuild the stands around it
                k = int(props["cut_index"])
                if 0 <= k < len(ss.cut_lines):
                    lines = list(ss.cut_lines)
                    lines[k] = geom
                    new = rebuild_stands(fp_geom, lines, ss.chunks, ss.merges, ss.get("base_stands"))
                    ss.chunk_history = (ss.chunk_history + [snapshot])[-20:]
                    ss.cut_lines = lines
                    ss.chunks = assign_regions(new) if ss.multi_region else new
                    ss.selected_chunk = None
                    ss._form_cid = None
            elif isinstance(geom, LineString):
                before = len(ss.chunks)
                lines = list(ss.cut_lines) + [geom]
                new = rebuild_stands(fp_geom, lines, ss.chunks, ss.merges, ss.get("base_stands"))
                if len(new) == before:
                    ss.flash = ("That line didn't fully cross a stand. Start and end "
                                "it outside the stand you want to split.")
                else:
                    ss.chunk_history = (ss.chunk_history + [snapshot])[-20:]
                    ss.cut_lines = lines
                    ss.chunks = assign_regions(new) if ss.multi_region else new
                    ss.selected_chunk = None
                    ss._form_cid = None
    clicked = (out or {}).get("last_object_clicked")
    click_key = ((out.get("last_object_clicked_count"),
                  round(clicked["lat"], 7), round(clicked["lng"], 7)) if clicked else None)
    if clicked and click_key != ss.last_click_count:
        ss.last_click_count = click_key
        if not cut_mode and not _shadow_active(ss):
            pt = Point(clicked["lng"], clicked["lat"])
            hits = ss.chunks[ss.chunks.geometry.intersects(pt.buffer(1e-7))]
            if not hits.empty:
                cid = int(hits.iloc[0]["chunk_id"])
                if cid != ss.selected_chunk:
                    ss.selected_chunk = cid
                    changed = True
    return changed


def _on_map_event():
    ss = st.session_state
    _apply_map_event(ss, ss.get("tda_map") or {}, ss.get("_cut_mode", True))


@_fragment
def workspace(step, p3_overlay, p3_msg):
    """Map + side panel for steps 1 and 2. Runs on its own, so cutting and
    clicking only refresh this part of the page."""
    ss = st.session_state
    cut_mode = step == 1
    if ss.get("toast"):
        st.toast(ss.toast, icon="⚠️" if ss.toast.startswith("Shadow not") else "✅")
        ss.toast = ""
    if ss.flash:
        st.info(ss.flash)
        ss.flash = ""

    map_col, panel_col = st.columns([2.3, 1], gap="medium")
    with map_col:
        # slim bar above the map: P3 sheet on/off + opacity, and other layers
        r1, r2, _sp, r5, r3 = _cols([0.9, 1.5, 1.4, 1.5, 0.8], vertical_alignment="center")
        p3_opacity = None
        if p3_overlay is not None:
            on = r1.toggle("P3 sheet", key="p3_on")
            op = 0.0
            if on:   # opacity slider only while the sheet is showing
                with r2.container(key="p3_op_box"):
                    op = st.slider("P3 opacity", 0.0, 1.0, step=0.05, key="p3_op",
                                   label_visibility="collapsed")
            p3_opacity = op if on else 0.0
        elif p3_msg:
            r1.markdown("<div class='tda-mini' style='white-space:nowrap;margin:0'>"
                        "No P3 sheet here</div>", unsafe_allow_html=True)
        lbl = imagery_date_label(ss)
        if lbl:
            r5.markdown(f"<div style='text-align:right;font-size:.85rem;opacity:.85;"
                        f"white-space:nowrap'>{_esc(lbl)}</div>", unsafe_allow_html=True)
        with r3.popover("Layers", use_container_width=True):
            show_viewer = st.toggle("P3 sheet viewer", key="show_p3_viewer",
                                    help="Full P3 sheet below the map.")

        if not ss.get("wayback"):     # history still loading: pick it up when ready
            c = ss.footprint.geometry.iloc[0].centroid
            wb = wayback_get(c.y, c.x)
            if wb:
                ss.wayback, ss.esri_maxz = wb["versions"], wb["esri_maxz"]
        base = build_base_map(ss.footprint, ss.ats_subset, p3_overlay,
                              None, None, ss.get("history"), ss.get("avi"),
                              ss.get("wayback"), ss.get("esri_maxz"))
        stands = build_stands_group(ss.chunks, None if cut_mode else ss.selected_chunk,
                                    cut_mode, p3_opacity, ss.draw_seq, ss.cut_lines,
                                    adjust=cut_mode and bool(ss.get("adjust_lines")),
                                    shadow_on=_shadow_active(ss),
                                    shadow_clear=ss.shadow_clear,
                                    active_base=ss.get("active_basemap"))
        ss._cut_mode = cut_mode
        fol_kw = dict(key="tda_map", height=620, use_container_width=True,
                      feature_group_to_add=stands, pixelated=True,
                      returned_objects=["last_active_drawing", "last_object_clicked",
                                        "last_object_clicked_count"])
        try:
            map_box = st.container(key="tda_map_box")  # lets the map fill the window
        except TypeError:  # older Streamlit: fixed height map
            map_box = st.container()
        with map_box:
            try:
                # handled in a callback, so each cut/click needs only one refresh
                st_folium(base, on_change=_on_map_event, **fol_kw)
            except TypeError:  # older streamlit-folium: handle after the fact
                out = st_folium(base, **fol_kw) or {}
                if _apply_map_event(ss, out, cut_mode):
                    _rerun_workspace()

        if show_viewer:
            render_p3_section(ss)

    with panel_col:
        if cut_mode:
            render_cut_panel(ss)
        else:
            render_fill_panel(ss)


def _save_master_cb(retire):
    ss = st.session_state
    try:
        added, retired, backup = save_to_master(
            ss.chunks, ss.get("project_code", ""), ss.footprint.geometry.iloc[0], retire)
        ss.master_saved = {"key": hashlib.md5(ss.chunks.to_json().encode()).hexdigest(),
                           "added": added, "retired": retired,
                           "when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                           "backup": backup.name, "error": ""}
        ss.history = master_near(ss.footprint.geometry.iloc[0])
    except PermissionError:
        ss.master_saved = {"error": "The master layer is locked. If it's being edited in "
                                    "QGIS, save or stop editing there and try again."}
    except Exception as e:
        msg = str(e)
        if "locked" in msg.lower() or "busy" in msg.lower():
            msg = ("The master layer is locked. If it's being edited in QGIS, save or stop "
                   "editing there and try again.")
        ss.master_saved = {"error": msg}


def render_master_save(ss):
    _section("Master layer", "Add these stands to the shared Timber_Master.gpkg")
    p = master_path()
    if ensure_master() is None:
        st.caption(f"No master layer found. Put Timber_Master.gpkg in the app folder "
                   f"(or set master_path in tda_settings.json).")
        return
    n = len(ss.chunks)
    left = n - int(ss.chunks["filled"].sum())
    pc = str(ss.get("project_code", "")).strip()
    saved = ss.get("master_saved") or {}
    key = hashlib.md5(ss.chunks.to_json().encode()).hexdigest()
    if saved.get("error"):
        st.error(saved["error"])
    elif saved.get("key") == key:
        st.success(f"Saved {saved['added']} stands to {p.name} on {saved['when']}"
                   + (f", retired {saved['retired']} older stands" if saved["retired"] else "")
                   + f". Backup: {saved['backup']}")
        return
    elif saved.get("key"):
        st.info("Stands changed since you saved. Saving again retires the earlier copy.")
    retire = True   # older stands this footprint replaces always get a Drop_Date
    blocked = ""
    if left:
        blocked = f"Fill in all stands first ({left} left)."
    elif not pc:
        blocked = "Enter the project code above first."
    if blocked:
        st.caption(blocked)
    st.button("Save to master", type="primary", disabled=bool(blocked),
              on_click=_save_master_cb, args=(retire,))


def render_step3(ss):
    with _card("export"):
        _section("Export", "Optional: download the stands as a shapefile with all attributes")
        render_export(ss)
    with _card("master"):
        render_master_save(ss)
    with _card("report"):
        _section("Salvage report", "Timber Salvage form for the FMA or disposition holder")
        render_report_section(ss)


def main():
    st.set_page_config(layout="wide", page_title="Timber Damage Assessment", page_icon="🌲")
    init_state()
    _keep_widget_state()
    st.markdown(_APP_CSS, unsafe_allow_html=True)
    ss = st.session_state

    if ss.footprint is None:
        render_upload_screen()
        return
    if ss.show_summary:
        render_summary(ss)
        return

    step = render_header(ss)
    if step in (1, 2):
        p3_overlay, p3_msg = get_p3_overlay(ss)
        workspace(step, p3_overlay, p3_msg)
    else:
        render_step3(ss)


if __name__ == "__main__":
    main()
