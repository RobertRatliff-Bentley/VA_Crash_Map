"""
Virginia Roadway Crash Map for MicroStation (Python / MSPy)  -  Version 2.13.0
==========================================================
Created By: Robert Ratliff  |  Build Date: 2026-11-12

Workflow:

  1. Configure county, road, years and output in one window; County and Road are searchable
     drop-downs (type to narrow the list); picking a county lists its VDOT LRS routes
  2. Inspect active DGN (model, GCS, units, existing levels/crash output)
  3. Query authoritative VDOT / Virginia Roads ArcGIS services, verify schemas,
     resolve county + VDOT route identifiers (RTE_NM), page through all crashes,
     de-duplicate on DOCUMENT_NBR across current + historical datasets
     After the route is picked, its VDOT LRS milepost range in the county
     (route M values) is shown and a From/To milepost range can be chosen; the
     road, intersections and crashes (RNS_MP) are limited to that range
  4. Reproject with MicroStation's GCS engine (no manual move/scale) and draw
     county outline, roadway, crash markers and labeled intersection triangles.
     Each crash marker circle carries the "VA_Crash_Map > Crash" Item Type
     (document number, date/time, severity, collision type, injuries,
     conditions, route/milepost, crashes at the location, ...) shown in the
     Properties dialog and usable in Explorer > Items and item-type reports
  5. Optional severity colorization + legend (RGB true colors, read back/verified)
  6. Optional summary table (measured text bounds)
  7. Stage a WGS84 GIS package, save new geometry before replacing owned output,
     publish a run manifest, fit the generated map, and write a report
  8. Optional "Create shapefiles" button (completion dialog, or the form for a
     previous run folder) writes every GeoJSON layer as a shapefile
     (.shp/.shx/.dbf/.prj/.cpg) in the DGN's coordinate system (e.g. Virginia
     State Plane, US survey feet) plus ArcGIS Pro .lyrx files that reproduce the
     drawing colors, in <run folder>\\shapefiles - no extra packages
  9. Optional "Create KML" button (same places) writes the layers as Google
     Earth KML (one file per layer plus crash_map.kml / crash_map.kmz with all
     layers) in WGS84 with the drawing colors, in <run folder>\\kml

Run in MicroStation:  Utilities > Python Manager > Load/Run this file
    (or key-in:  python run "C:\\path\\VA_Crash_Map_MicroStation.py")
Run in OpenRoads Designer 2025 (and 2026): open the Python Manager (type
    "Python Manager" in the ribbon search box) or use the key-in above. Store the script anywhere, or in WorkSet Standards\\Macros
    (MS_PYTHONSCRIPTS) so it is listed in the Python Manager. Open the 2D design
    model before running; the script asks before drawing in a civil-managed model
    (e.g. Default-3D, profile or cross-section models), where OpenRoads may
    regenerate graphics.
Requirements: MicroStation 2025/2026 or OpenRoads Designer 2025/2026 (MSPy on the
shared PowerPlatform Python 3.12 runtime, numpy + tkinter included), internet
access, and a geographic coordinate system already assigned to the active model.
API differences between the 2025 and 2026 MSPy bindings (color read-back
signature, None vs "" name arguments, enum spelling) are handled at run time;
the host product/version is recorded in the report and manifest.

Only elements identified by this version's run manifests are automatically
replaced. Legacy output and other elements on the same levels are preserved.
Choose the same export folder on subsequent runs to discover previous output.
Replacement is save-first, not a native atomic undo transaction: old output is
retained until new geometry and staged exports are ready and the first save
succeeds. If deletion or the final save fails, a recovery manifest is retained.
Review the selected viewport's target file/model in the form before proceeding.
MSPy calls and Tk updates remain on the script thread; only HTTP uses a worker.
The selected viewport is fitted to the roadway/crashes and annotation in top
view; the county outline remains in the model as geographic context.
PRESET additionally accepts marker_ft (radius, feet), text_ft (height, feet),
theme ("Dark CAD" / "Light / print"), output_dir and replace (boolean).
label_collision (boolean, default False) labels each crash marker with its
collision type on level VA_Crash_Collision_Labels.
The summary table is followed by a second table, "Crashes by collision type"
(type, crashes, percent; most frequent first).  Green and red diamonds labeled
BEGIN MP / END MP mark the start and end of the mapped section of the main
route direction (level VA_Crash_Mileposts).
label_mileposts (boolean, default True) draws green VDOT-style "MILE" panels
(white text, stacked digits, leader tick to the road) at every
milepost_interval miles (default 0.5) of the main route direction, located by
interpolating the official LRS M-values (same method as Vdot Milepost
Labeler.py); panels sit left of increasing milepost on level
VA_Crash_Milepost_Labels.
The form opens with the county and road used last time; years default to all.
On the form, "Label collision type on crashes" starts checked and "Label
intersections on map" starts unchecked; the PRESET defaults above are unchanged.
label_intersections (boolean, default True) controls intersection text and
leader lines and triangle symbols; unchecked, no intersections are drawn
(they are still written to the GIS exports).
Legacy marker_m/text_m presets are converted to feet for compatibility.
PRESET mp_from / mp_to (mileposts; blank or omitted = route start/end in the
county) select the milepost range without prompting.
Intersections use VDOT LRS Road Intersections and its unabridged
RTE_ALL_INTERSECTION_DSC labels. Every junction at an end of the selected
route's VDOT LRS edges (LRS_Edge_Rte_Overlap) is included, then kept only if it
lies within 30 meters of the selected, county-clipped route. Names in the
description other than the selected route and its own VDOT street names are
labeled as connecting routes (yellow). If the edge layer is unavailable, the
script falls back to matching the route name inside the description.
The proximity tolerance accommodates generalized junction locations; it is
not used to move symbols. Intersections are current GIS inventory, independent
of the selected crash years. Triangle size and label height follow the
existing feet-based marker/annotation settings.
"""

import json
import math
import os
import re
import shutil
import ssl
import struct
import sys
import time
import datetime
import urllib.parse
import urllib.request
import urllib.error
import threading
import queue
import tempfile
import uuid
import zipfile
from xml.sax.saxutils import escape as xml_escape

import numpy as np

from MSPyBentley import *
from MSPyBentleyGeom import *
from MSPyECObjects import *
# MicroStation 2026: register DgnModelRef/NamedDgnModel before modules
# that expose session and view APIs returning active model references.
from MSPyDgnPlatform import *
from MSPyDgnView import *
from MSPyMstnPlatform import *


# ------------------------------------------------- host / MSPy version compatibility
def host_product():
    """Identify the running Bentley product from the MSPy install location.

    MicroStation 2025/2026 and OpenRoads Designer 2025 share the same MSPy API
    and the PowerPlatform Python 3.12 runtime; only the install folder differs.
    """
    paths = []
    try:
        import MSPyBentley as _mspy
        paths.append(os.path.dirname(os.path.abspath(_mspy.__file__)))
    except Exception:
        pass
    paths.append(sys.executable or "")
    text = " ".join(paths)
    low = text.lower()
    if "openroads" in low:
        name = "OpenRoads Designer"
    elif "openbridge" in low or "openrail" in low or "opensite" in low:
        name = "Bentley civil product"
    else:
        name = "MicroStation"
    year = re.search(r"(?<!\d)(20\d\d)(?:\.\d+)?(?!\d)", text)
    return {"name": name, "version": year.group(1) if year else "",
            "civil": name != "MicroStation", "path": paths[0] if paths else "",
            "python": "%d.%d.%d" % sys.version_info[:3]}


def enum_member(enum_cls, *names):
    """First existing enum member; MSPy builds differ in member capitalization."""
    for n in names:
        v = getattr(enum_cls, n, None)
        if v is not None:
            return v
    raise AttributeError("%s has none of: %s" % (getattr(enum_cls, "__name__", enum_cls), ", ".join(names)))


def save_reason():
    return enum_member(DgnSaveReason, "eUserInitiated", "eSaveReason_UserInitiated", "UserInitiated")


def rgb_from_color_info(result, cdef=None):
    """RGB from DgnColorMap.ExtractElementColorInfo across MSPy signatures.

    MicroStation/ORD 2025-2026 return (status, IntColorDef, index, isTrueColor,
    bookName, colorName); older builds fill an IntColorDef argument in place.
    """
    status, found = None, cdef
    if isinstance(result, (tuple, list)):
        status = result[0] if result else None
        for item in result[1:]:
            if hasattr(item, "m_rgb") or hasattr(item, "red"):
                found = item
                break
    elif result is not None and (hasattr(result, "m_rgb") or hasattr(result, "red")):
        found = result
    else:
        status = result
    if status is not None and not isinstance(status, bool):
        try:
            if int(status) != 0:
                return None
        except (TypeError, ValueError):
            if not str(status).upper().endswith("SUCCESS"):
                return None
    if found is None:
        return None
    c = found.m_rgb if hasattr(found, "m_rgb") else found
    try:
        return (int(c.red), int(c.green), int(c.blue))
    except (AttributeError, TypeError, ValueError):
        return None


def parse_wkt_result(result):
    """(status, wkt) from BaseGCS.GetWellKnownText in any MSPy return order.

    MicroStation 2026 returns (status, wkt); OpenRoads 2025 returns (wkt, status)
    or the bare string. The WKT is whichever item is a PROJCS/GEOGCS string.
    """
    # The text is an MSPyBentley WString (not a Python str), so test str(item).
    items = list(result) if isinstance(result, (tuple, list)) else [result]
    wkt, status = None, None
    for item in items:
        try:
            text = str(item).strip()
        except Exception:
            text = ""
        if wkt is None and text.upper().startswith(("PROJCS[", "GEOGCS[", "PROJCRS[", "GEOGCRS[")):
            wkt = text
        elif status is None:
            status = item
    return status, wkt


CIVIL_MODEL_RE = re.compile(r"(^|[-_ ])3d$|^default-3d$|profile|cross ?section|^xs[-_ ]", re.I)
CREATED_BY = "Created By: Robert Ratliff"
APP_NAME = "Virginia Roadway Crash Map"
# Bump on every change: MAJOR.MINOR.PATCH
APP_VERSION = "2.13.1"
BUILD_DATE = "2026-12-17"
APP_TITLE = "%s v%s" % (APP_NAME, APP_VERSION)
CREATE_BUTTON_BG = "#0B5394"        # VDOT blue
CREATE_BUTTON_ACTIVE = "#1C6FC0"
# VDOT logo (PNG, 171x46) for the form header
VDOT_LOGO_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAKsAAAAuCAYAAABXlelyAAAX5klEQVR42u19e5ReVZXnb+9z7v2+r6q+JEQIL5lGHqJJy6zpRlt5"
    "hXSDIs5o+/gqLx6DLjLtdAPa9jgihFs3EfBBr0ZcMgOCNJAEqK9V7LEdHZcdioegLWKjqW4ezcsAhsSkHt/z3nP2nj/uV5WqpJL6"
    "6hECveqsdRZrwce95+7z2/vs/dv77CLsMTSKmOJYAKAeLT1WnHufFzkV4hcBANi8yoY2D5rge0fHfTsAQBVEBMXcmBsHcNA4oJZg"
    "qAz/SnTOovnp8OdVdWVgeJEhjCKRADgBnOqzonxDV3jO1ymOJYrAcQyZ/JVK+1nKAQL8Pt855rN0tsWqB2a/9EDDQacux9cEqrtf"
    "rr0w1A0/dMXpSwPy38iHdGIjESRedU8JKUAFSxRYRjXx39ke5j/+lrhvQAGamTSVxgDoDT6UUCozAGDxFkUc6/QA3HpOeYsCsbxm"
    "687WLHi9WdbeEkx3GX7wqlM/mINsMKBiPfUORIb2sL6jn6QQQKVYsLaayD82ggUfflP8g2FkiJ1wU0649Ku5o4dOpkXHbpfhnV1U"
    "XPgfFOjH8M4u+qOFBR/Hy9xsC55AeuZFt+cXHftOAYDhnS8S8DQG7JH86FYkKHf7KNps73/+eTvym+mO4Z0v0vbmIvnFLaekE5qo"
    "Uq9BuSTtK+Ru5SUAokrdPeUAWHxAwLAYS9y6mGR0cVHEI4AtlXrNqx3VYKYymq5ci7+tONIITDFkcO2p7wnF/5BAxcSJJyLTljiB"
    "tJg3wXBT75x33SMXafaB461x66OP+njvSTuq6T2eyECVoEogUqgSsU07mS8e3NT9S0TKiGlmQmm9s7Dy7k+mZC5TlyQADEACYzlQ"
    "99xxC49a2X/Tskq4fOON3oTnwCUJoGZG6qHwIFSh2GWYnjTQx4PQ/LRy18qndBxou30bhkSPW9M7/5Uhd37q9RwhOZKIOqA4IMex"
    "QhsM2m6tfTjHycbBDRc+h2izRbzMHX7+PRf/TsxndRZkNEV7KmSsLbD/ks2CqqWHVpLG3waGi9XUe24TqC2JBtW6dx0hXzh85Rnf"
    "pzi+V0swKGP3ZsSxIIr45bj7Sbt80xM+KF6IZgVgbklJAFtANRm+moCPKHpmKHUlEHTRipMO/52Xtd6GR4IsQAyIB0weJq18s/+m"
    "ZRUC4KDHi8m/Dd5lv5nxYUUAMYToPKcezUazyss3PhYy7jmaZeMzG7uHWso0sWvQ+m/F1b0nvTDoy2Ly71ASQBWAAAfMcyQIMRz4"
    "3DTVSztXbDq/Gi/7EQA0RY5wpnOWZDQ17QfnkLqhI5hiyFDa/ExXaN5aTSWhzMf2OgX/SgAWhULS9frFs+ejF6L7EOnhxdyV3Bza"
    "BlIPn3i4VCBe0BzynsyfFldsOhdxLCj1Tl97u8sMkO6CXOZt/kgkNQfvBC5JwUZMUnnsPfnkJkTRiNSbcInA+xQulXHTJ35qs+nh"
    "Gx6u5pFWvaZNUaJOz+GZDeRuejY1j+aXb1jeYlwU+3KzoKim6Ze8LbxDk2oKV/dwjWmuqY3pUoFLBK7ukVRTz8GihsjNJ1zcexgA"
    "EFNKPvEQl0ztmRPNZArf4FL4xJPhhIevOm0Jq/4PEKGYM2ExZ01HYAwBlPmlbegjgRvOS1fAJw4P1i4ngqKE8erXAuBLt350qyX5"
    "a5jQtJSZQdlvlSxVvUSLS71hFlDQ9I7/ckkWrfq747ynT8I1FaCRdxgAHFq9tu+Oixt45SgzalIIDFIeXQ+BQcQga9qfJpsYczIR"
    "CKoK1/Dq6l7YvL1J4T3h8o1fXRptthlex0TZkTLiWA5duekkqL4PSVVAZAEy2XrA2XvsLM8RGZEBUQBX996Eb9laaS5rGbgw+zYO"
    "p/zMvSZPQa4cgIxRVWtF8f6QzXeHmvoQARUFjmfV05jo9FxAXEvFU7bJk0GWG07UQD81EJ2+geKHnhvxh0d/Uu4WIOI3zZ//9W0D"
    "Q+eLyZ0M1xQQZUJyDZEg/+7nkawG4tvb9O0mOMxId/kNn5Gg4xCkVQ8iA6hHUDDW1//xXSc98/d9UcTAy36SQ9ERdAjaBmVDpC1l"
    "CJSoA7ZgVBVwDUBVMOJauUQUhCTsvOyRf32pqIpPUE8PIW4Z1P4yAUBN6ffVBHm4REBjtVaVVAYB+PH/fqb+KuYBsOO/ySgZswQA"
    "GFQjSQdAmgK+zXhG5wFk99odSALV4TbXLxBniEzNNuxR/3t+XL5+vJugVLn69LMbzl1TDMw7h1M/KWAJoFTEF0N7yGDirwbwXyc4"
    "4hSlJfzKLR+sFVZs6mlAvz0+ViCoiDZVrnrzJ3q/u/W2LQNTorNavt6C7jt/f0D5IqR1BcDZXjCxpK6Y46gvjl2mCFv28Vz1MHnD"
    "2vynI4qF7ppLCD4hmHC/6wgVpuZMznJ6WJI2T0lE3+uJ3yfG8qhSEjGgqmnFpUHnxYUVm57BvfG1oz7sq1sIAJzoAjWcnW9ZrKUg"
    "Q1AZNGTfOy/PL6vWDQlPOxBVlxLZQAsAXk3o26kJ3wnf9LtPBqJU9GgA0M433T6/vuvbxNr2+3Ym+BZM+K7dBkk9bN6Qa/zw6CL/"
    "WSVNbTvr16TBXJy/yx4elysagbGklKGmDIBIisCPtn/pg49iYPttxcCU2gEsQFxNnOSYV9eipbdS3PfQ2IzYqHWNIq7Fq+4LSnd9"
    "3wWF8+DqmYAIDEm8DzqP21FtXArEMUpLxgdrbbDmVdAVanOdSGstwauHLRjra+WBuy54KANGSYAttD/fhoRqL9/60a3TIEefBPAQ"
    "ATfMu3DDskozvd4H+T9A2hg5RQhQo2lDEqYrF6zY9L2BeNUTiCLG/a0NYs2BaCKmUVx9+MWdvZdsm03+0nZvaOz9PoBZ8wRg1y3n"
    "DAIYnNKDP3ZX9syxVCYRiFDZ+s1VL09VrlYByo7q8ng095YMdZeH9auXXlD77WMdxZA/MNT0wrTvUJAAEkAKhmy12VyvN695L16O"
    "/R7JAkX/EiZA5ofB2mGXLhOYHDDyMyK4piaQy+af33vn4Ibu59uiskq9BnG3L67c+K6K0Md2W1VVEDP5RjUMcusSAEBPK3sV0SS7"
    "yFdHEccA0N9PWLy4Pfn2L8nC1MVbdDA+f/PiT/Se83Q1/U5q82fCjQWsFzEdHRVp/BUBF2YsSBtMCHeFreCQs/h2mqP1TVcDuPZf"
    "JjmSSyXT9vePPp/28UwxokrU02PaXn8cq91Xxom6y763VDJ0+dealc+fcUk1TR7JW/69plMhwn4AS6aaeOkMzVmV53+9vHgdNmip"
    "ZFAu+zHW1SNSHorpF3b5hlslKFyKtDpy/DDUebEdC6tp/fMEXNJWpLV4ixKAmpO1EhRCSH2MVc0b62u3VTZ296NUMoipbUu9bvep"
    "QNPKQC3dbPtvW7bz8Iu+c9GOev2nnu1hUNdSTDBcUwX6XxYsv/uYXTH9BqVeOzlYnbboQMwwy0QAdF1mWSeR7+KpZ7RKG/aZOmUi"
    "RRTJVJ7J+2eAyl5LJdN17YOviOG/ImrXoyd4VVV1V2u0dAEWl3UvwPVAFUrzrV7Hrv5bcDDGShDDNdQrX1BcsekUxCRjaKZ9WNVY"
    "wtV3/4nn4DykTWkBVUGWOa1vK+ZyXwaUpmwdZjr6ljks3Wy33fHh50OWb8DmaMx3EkRUTbigTm5plq555SDm31/fY3J2t1wWjSIu"
    "rn/kWw2nP+rMGRbZv+nOqCyRYs6eOJQkn6IYglKJ94qeS2XesfGCV3JEXwQHlJHeIxovoibM1bxfF+0PqABQ3qJLo83WpW6tsmFg"
    "NGMosCFZpht33tn9EkplPij57rPOEkCpMxd+h9Oaa50gOkI5KFn1Su+ag+MMwUqAor+fiKA2CNc3nfeGMWlVEYGonohaksvqVy47"
    "fgT040FWEkQRL8ofdbNx9V/C5hg6Em2SQdoQZ8L3f/mpt35gn4mCUq8BYvnZUy9/SDi3dNSqqgo4ZE5rTxfyyU2ZVd1ycIpkYihA"
    "2tGRPkuk28AWuxVTCSoE0NsZAOon+zlYTteyAqBy2WsE7lj/wIOp0N2dOcOKSSkMTlWkw5pDUmlcPbFvTIr+JfTCHcsaHYFdSxCM"
    "j0izBE/iJXp3qbeQgW0s55kB8NxLv59LvHxO96hwIzYUWL5u8I6LBw6aVR1TifnCTasGLZsXQQxQ63RSIqjAiRx+RrTZ4qz7ZQ6W"
    "MwDrOJbAhuvqiQxYItbJrStXEy+WZNXQ2jPPoDiewLpmwVZl08rvGZ/eB5vP+LjMVWC4pogt/OHjNr0ws67l3f9/C4Cbd+xa5U3+"
    "FKQtPk9VYHPMvv6zYw49ZNNIVusgylkBJSKSpvcD2Kv0QgFQ8G/92wPEPXNF7DMFK8WQ3hLM/C888LRXurEQGsIk1jWjslTzhq2m"
    "yTV685oAWaqGJthNdBkTkU9qIDMm8iaod5o6/dyRKzcemoFOs2qRcklOPv+HnamTz0JkHJcHiOZMED/ztfOaGZV08OtkGUBgTLgP"
    "Hdf8EV2CqGcuwJoNy1oqQ1VBfv7CGyqJPJs3zJPVDxDIVBIvXQGdUX3xVysy0O8RbMUkiJQH7ln1REj+f8HmeFQRCAyfqgQdx+7w"
    "+ikCKaIeQqmXAdJ/ddvXSFB4G3yiY7IkbCX9h+qm5f83s6rd/qAXYoP0vDV/3wHF0RCfHf+jasogUOXpG9+fjHC0c2OGYCVA0F3i"
    "BVf8wy5is46Z2rx71aKyvEQD0bsXlspl0T1rMuPsqDyqy3zFuPpLYMsYUQQCwTXUg/780AvvPh5xLCiX5KgLvv0mL/ppeKeZNVUF"
    "DJEkSYHNF4hIMdNyw9kYmbWkh+uNQ534o6F+9y0NgoIZlunfeHd9wdyYDZ91JKrv/I9Hbag7faAzZNMuldWVM8dTopcRoOjew7oi"
    "o7Keu23VNmtoPTigLC/eeoJ6EZtfsKvh17Z2WXck9T/3tuMY+FRHszk2xwaysXLPqp9maVU6+AFLZi01Sd1pMPkiRPaMJMEkTygA"
    "DHfNWdbZAusoldVd9mrt1U2vaTtUFpS4nopawmWD6848MWMYJqaylh16yN8aqT0KkzejwRaIkTZEyK6ad8Gm//SOT37vEKe4HC7R"
    "0YtuZJh9Y6jAdJ2OplUPulnlrMZGuaH6Z9kdFdWx9RScNiUIwvsBAMXKXIA1a5Z1lMqKeN76h/pSoU2dOcOiOpl1JScZlUX1NNr3"
    "bdMe/OBr5zXzNriK1EvLt9NWSRbEBEGtqdGTA4Ox2PxCiNOsDlMFNkcGetPw3aufnpWrMTPhqqKIsTSyQCxU7vZffGrT1cJhVhsw"
    "SgeohwkByK8WcvVxAMCrh81RV/sYFjNkuhth+IVa2vxgyDw/FdX9ZWRHgq2AaUV97am3URxv1lLJ0Ni6gVZqtRav/HGwfENvEhZW"
    "jFZPETHSOhzRh+AUQL0VVEHAltnVX1oYFv5mG5Sy5c2YcKIzl0a2DwAqrxC6jtz/Mxct0dFbqNmVFTlh9V3zXhK+sqHms+qTVhHL"
    "WHNhiEVve+GOixso9Rq8en871e4GSyOLfjCWRtMHd+ubzgTwEyX6dwtWiiFaKplCXH5m4IpTb5gfapw2xAP7v78lqsgZNsOpX69r"
    "1izDkbf4fRCTmBd2RDuT+geETFd206Z16UZVd192GrmnE1JOm9dv2/DRV6dbtD2BdqUP9MVuqk0YLrn558F9jzz7tqGmP+f51F/i"
    "TO5t8A0df5Kph8kZ42q/OuTQ3O3bs3tjgqVbDACIqO7j3FPUdBemsK7JxgMAbPfGdOL9+ndhWYGexWVVBQ30HHZjJXn1grzlExqT"
    "VGUxEVcSL105c1r1sF+d3xXj9r2ta3bBcEf8kady3RtuTGz+Sk1rfkykTGO2TmBDZl/bcmKo33gCSihjZkepEkEcVPXYztX3/HcV"
    "5f0WsqsGqVIuMLRAvJx024+fPF6hb1VbyCk7jNbr7q5uF5AhVmnmbXD59pu6Kzgs4qwvQOYhGaKmqE6QW9BCfj7/Ba3c+Dso2fH+"
    "7/SGAWvd+WNGKbXxNrauY8oe37BgjWNIT3/JHFIuDwxfeWoPMza0V0VH8F5VBVcNfO70+3BdOWuQMZYGi3sU6KEjCvdd/5t6dZVy"
    "eCx8KthLEbLeRWFgrnliw6oqSvmZW1UCQxw88YlVDb4+aakZAQqCAwDWLCb0KZDWfLb5Y08b9WBjiC1ykl5e3bR680gt7qgrAcAS"
    "73TqoQrO3p+lZUHc0eTcNa2i5tlKrwHUBMRhvHxVLdNzDsDIDYY3XIA1EZXVZYN7W1QW62gEPwmVFfBxRP4zRPumsl6448MDAWg9"
    "mGnC6ydBnq1LH/ijE44sz3oCQEU1rfl2JtKqR1pzcDUPl0h2gJLJ7hlphmBVgc0bJmoUNP1vjd7VN+/lsrSKbUIO/5l8WgUZHV+g"
    "rFBX9+2uq7211zx0jwNfABJPIvrEWCV6Q4OVAC339xPFfU4tX9V06hjtOOstKgt6aWPd2SeOFMvsUTcgiCJ+99uPusv45oMIcgzV"
    "NEsWtJh18dLB4bq+eJmb9lGlJFCV7J8YM1WhoLbm2F5Q2b0p36LdCGQJtmAoyLPR5Ccd6s+u3bv6Fp1IueJYgIiHNn3sWcu4D7mu"
    "kUo0lwEe0vaapjRbCpW9I0Wu07Amv35LZ1ffSGp7GpLdQ64tOWN6LM2sdCvoHqWyfvKgU9rQGZp2rCulItoR8rykXolbnOTeJ1T/"
    "EuqLl7mCobUsXmHzAWzI4MAgN89add8durf045ZVnaavKgUEeYax2bNHZ67NmWeYvIHJG9i8ge0wCDosgg5DxGB1O6wk/yfHsuoj"
    "HwnOrPSe//BIwfjEytOjClBXLvyfJq30UZC3CAoWtmBG39f22qYy8wZBh6EwHxhpPtlp7cef/OafDmfXf6ZVW9ExTq7GBgjyrKqF"
    "19xnnZDK6uxaV60NfShgXpD6/VNZTMTVppfQUPfwlafdQnF8/17BVrnbQ5WqRH22+87rRYNzoa4OwFBaTcM896R7uF9TCBFVEYMJ"
    "/WgOvxmSPXc6tjlgdlAVD9Rzhl51QlsJeDkI8USO/ZO77rzgJQegvHHkFu5+3JUs7Uo77+x+ac2an59z19BT/1lEz/Kqb1eloodY"
    "zHJfFkPkCKjDmKcN6JHDOivf3XrbJTtbLZ6mG7D+M5rVHMQ3QcoAPJrDBQL/i8605eVMR2+pZLrLZT901Wlri6zrhppuvxcMW/Dy"
    "HSGbWqoPdP3BMX+MLYt1r15ZY+9AlUoG5d6sOmnW6lOVgG4GpnvlpUe5ZXl0n1oz0g2wW9pXqvHX0Gm310rA7FZnUatDoU7QL2xm"
    "ct1jnaV+QrlXpmOpaZbbEhEA/K7n3GKY7PqngqG31lIVpv27Gwr4rtCY4UQ+Pf+Lj97w8zV/GJxyy2Npey0xX29tMpUQ9dA4/7m3"
    "JC1rObPWmVPqQDhNzJZ6X6t3HVzLOta61q46bVVAsrGeeKFJrKsq1DIpEWqpyZ87b/39D2u01FLc5yZZs76OZKFv5H07gOun2XrX"
    "gWmd2GqaMfSLF/9fMTB/XEmdp0kyW6qQvCV2Slubgf3QIfGDv9AIjP4SYXFZ0QNFDwiIQK+zJrdz442robut69rTTyPxm70Xo2PT"
    "o/tMxUIKljgV7BCmy4rXPHL33BbNjQMK1rGAHfzce26dl8MnhpreMybv+6oKCQ0xCPCCHwrMnTa0P3OJGa5ItdARFg6fx4c9TnE5"
    "mds+zJUIzsYoLV6sCpDmOq6tprIrZGZto1UMETjxqolX7QjofQUrG12z8bhK9fGFlreQTy4DFjudrJfA3JgDa/tVWbEgimhB/ONn"
    "BfSVvGUac1l+MsASATSceF9LRJioKzR0pFcNPNvrM581ntu9OTdgVsNL6olAPTi3a7g58POCwYk1NzmVNeHfLciZYDjRG+Zd98in"
    "9+r7OjfmLOts1A0s6QdR/IMhMF9BTGDKktDtPkNUXTE0QS2Rx4phGGsERs/cH4ibA+sBGMvLyOoGrv3Jt2oef9OVt4ayGmyZrCuE"
    "ZkC1Nae/8Sa8gOK+gZFiubmtm3MDDpg7gAiEJSWq/nLrlwsGfwkFqqns6w+ZkWWiQs6gkfpfO5tbWYz7fr1XY+K5MQfWAwXYkXz/"
    "8JWnl1j9VQQ9OWf2XoIXhVPsANHfORuunRf37ZjzU+cGvcYNn2jEl33lK+d0dg5W3s+Cs5XozVD1IDUAbyOlh11gH1gQ9z0zkhGb"
    "A+rc+P8DLwJrdBFDkgAAAABJRU5ErkJggg=="
)

# Optional configured answers (ambiguous matches/replacement still require confirmation), e.g.
# PRESET = {"county": "Washington", "road": "700", "years": "all", "table": True, "color": True}
PRESET = None

# ---------------------------------------------------------------- data sources
AGOL = "https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services"
URL_JURIS = AGOL + "/VA_Jurisdictions/FeatureServer/0"
URL_ROUTES = AGOL + "/VDOT_Routes/FeatureServer/0"
URL_INTERSECTIONS = AGOL + "/LRS_Road_Intersections/FeatureServer/0"
INTERSECTION_DESCRIPTION = "RTE_ALL_INTERSECTION_DSC"
INTERSECTION_TOLERANCE_M = 30.0
URL_ROUTE_EDGES = AGOL + "/LRS_Edge_Rte_Overlap/FeatureServer/0"
CRASH_LAYERS = [
    ("Full_Crash (current)", AGOL + "/Full_Crash/FeatureServer/0"),
    ("CrashData (historical)", AGOL + "/CrashData/FeatureServer/0"),
]
PORTAL = "https://www.virginiaroads.org/search?groupIds=aef4d1831da7425aad16504337ce7142"
REQUIRED_CRASH_FIELDS = ["DOCUMENT_NBR", "CRASH_YEAR", "CRASH_SEVERITY", "PHYSICAL_JURIS", "RTE_NM"]
CRASH_MILEPOST_FIELD = "RNS_MP"     # crash milepost on the VDOT LRS route
MP_TOLERANCE = 0.005                # half of VDOT's 0.01-mile milepost rounding
MILEPOST_INTERVALS = ("0.5", "1", "2", "5", "10")    # milepost label spacing choices, miles
DEFAULT_MILEPOST_INTERVAL = 0.5
MILEPOST_PANEL_RGB = (0, 100, 55)   # VDOT green milepost panel; text/border are white
MILEPOST_TEXT_SCALE = 0.5           # panel digit height as a fraction of the annotation height

# GCS keynames for source spatial references (EPSG -> Bentley GCS library key)
SRC_GCS_KEYS = {4326: "LL84", 4269: "LL83"}

LEVELS = {
    "county": "VA_Crash_County_Boundary",
    "road": "VA_Crash_Roadway",
    "crash": "VA_Crash_Points",
    "intersection": "VA_Crash_Intersections",
    "intersection_label": "VA_Crash_Intersection_Labels",
    "collision_label": "VA_Crash_Collision_Labels",
    "milepost": "VA_Crash_Mileposts",
    "milepost_label": "VA_Crash_Milepost_Labels",
    "legend": "VA_Crash_Legend",
    "table": "VA_Crash_Summary_Table",
}

SEV_ORDER = ["K", "A", "B", "C", "O", "U"]
SEV_LABEL = {"K": "Fatal", "A": "Severe injury", "B": "Visible injury",
             "C": "Nonvisible injury", "O": "Property damage only", "U": "Unknown / unmapped"}
SEV_RGB = {"K": (230, 0, 0), "A": (255, 140, 0), "B": (235, 200, 0),
           "C": (30, 100, 255), "O": (150, 150, 150), "U": (255, 0, 255)}
SEV_COLOR_NAME = {"K": "Red", "A": "Orange", "B": "Yellow", "C": "Blue", "O": "Gray", "U": "Magenta"}
SINGLE_RGB = (0, 200, 255)          # used when colorization is declined
ROAD_RGB = (0, 170, 0)
COUNTY_RGB = (110, 110, 110)
TEXT_RGB = (255, 255, 255)          # white table/legend text and grid lines
DISCLAIMER_RGB = (255, 0, 0)        # red data disclaimer under the collision-type table
CRASH_DISCLAIMER = ("The crash information was provided through the GIS from Traffic Engineering. "
                    "This data may not be up to date. Please consult with your traffic engineering on these crashes.")
CONNECTING_RGB = (255, 255, 0)      # yellow connecting-route names on intersection labels
CONNECTING_LIGHT_RGB = (190, 140, 0)  # dark gold: pure yellow is unreadable on a white print sheet
METERS_PER_FOOT = 0.3048
DEFAULT_MARKER_FT = 50.0   # crash marker radius shown in the form
DEFAULT_TEXT_FT = 130.0    # annotation text height shown in the form


def fmt_ft(value):
    return ("%.3f" % float(value)).rstrip("0").rstrip(".")

LOG = []
WARNINGS = []
ACTIVE_UI = None


class Cancelled(Exception):
    pass


def log(msg):
    LOG.append(msg)
    print(msg)
    if ACTIVE_UI:
        ACTIVE_UI.append_log(msg)


def warn(msg):
    WARNINGS.append(msg)
    log("WARNING: " + msg)


# ======================================================================= UI
class SearchDropdown:
    """Searchable drop-down for a ttk.Combobox: a list opens under the field and narrows as you type.

    Typing never loses focus (unlike the stock combobox list). Up/Down move, Enter or a click
    picks, Esc closes, and the arrow button opens the complete list.
    """
    NAV_KEYS = ("Up", "Down", "Return", "KP_Enter", "Escape", "Tab", "Shift_L", "Shift_R",
                "Control_L", "Control_R", "Alt_L", "Alt_R", "Left", "Right", "Home", "End")

    def __init__(self, tk, root, field, var, get_items, on_pick=None, rows=12):
        self.root, self.field, self.var = root, field, var
        self.get_items, self.on_pick, self.rows = get_items, on_pick, rows
        self.items, self.visible = [], False
        self.popup = tk.Toplevel(root)
        self.popup.withdraw()
        self.popup.overrideredirect(True)
        frame = tk.Frame(self.popup, bd=1, relief="solid")
        frame.pack(fill="both", expand=True)
        scroll = tk.Scrollbar(frame, orient="vertical")
        self.listbox = tk.Listbox(frame, exportselection=False, activestyle="none", takefocus=0, bd=0,
                                  highlightthickness=0, font=("Segoe UI", 10), yscrollcommand=scroll.set)
        scroll.configure(command=self.listbox.yview)
        scroll.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<ButtonRelease-1>", lambda e: self.pick(self.listbox.nearest(e.y)))
        self.listbox.bind("<Motion>", lambda e: self.select(self.listbox.nearest(e.y)))
        field.bind("<KeyRelease>", self.on_key)
        field.bind("<Down>", lambda e: self.move(1))
        field.bind("<Up>", lambda e: self.move(-1))
        field.bind("<Return>", self.on_enter)
        field.bind("<Escape>", lambda e: self.hide() or "break")
        field.bind("<Button-1>", self.on_click)
        field.bind("<MouseWheel>", self.on_wheel)
        field.bind("<FocusOut>", lambda e: root.after(150, self.hide_if_unfocused), add="+")
        root.bind("<Configure>", lambda e: self.place() if self.visible and e.widget is root else None, add="+")

    def enabled(self):
        return str(self.field.cget("state")) != "disabled"

    def search(self, typed=None):
        """Open the list with the items matching the typed text (the field's text by default)."""
        self.show(filter_routes(self.get_items(), self.var.get() if typed is None else typed))

    def show(self, items):
        self.items = list(items)
        if not self.items or not self.enabled():
            self.hide()
            return
        self.listbox.delete(0, "end")
        self.listbox.insert("end", *self.items)
        self.listbox.configure(height=min(len(self.items), self.rows))
        current = self.var.get().strip().lower()
        self.select(next((i for i, item in enumerate(self.items) if item.lower() == current), 0))
        self.visible = True
        self.place()
        self.popup.deiconify()
        self.popup.lift()

    def place(self):
        self.popup.update_idletasks()
        self.popup.geometry("%dx%d+%d+%d" % (self.field.winfo_width(), self.listbox.winfo_reqheight() + 2,
                                             self.field.winfo_rootx(),
                                             self.field.winfo_rooty() + self.field.winfo_height()))

    def hide(self):
        if self.visible:
            self.visible = False
            self.popup.withdraw()

    def hide_if_unfocused(self):
        try:
            focus = self.root.focus_get()
        except Exception:
            focus = None
        if focus is not self.field and focus is not self.listbox:
            self.hide()

    def select(self, index):
        if self.items:
            index = max(0, min(len(self.items) - 1, index))
            self.listbox.selection_clear(0, "end")
            self.listbox.selection_set(index)
            self.listbox.see(index)

    def selected(self):
        chosen = self.listbox.curselection()
        return chosen[0] if chosen else None

    def move(self, step):
        if not self.enabled():
            return "break"
        if not self.visible:
            matches = filter_routes(self.get_items(), self.var.get())
            # A field that already holds a complete choice opens the whole list.
            self.show(self.get_items() if len(matches) <= 1 else matches)
        else:
            self.select((self.selected() if self.selected() is not None else -step) + step)
        return "break"

    def pick(self, index):
        if not self.items or index is None:
            return
        self.var.set(self.items[index])
        self.hide()
        self.field.focus_set()
        self.field.icursor("end")
        self.field.selection_clear()
        if self.on_pick:
            self.on_pick()

    def on_key(self, event):
        if event.keysym not in self.NAV_KEYS:
            self.search()

    def on_enter(self, _event):
        if self.visible and self.selected() is not None:
            self.pick(self.selected())
            return "break"

    def on_click(self, event):
        # The arrow button opens (or closes) the complete list; a click in the text just edits.
        if self.enabled() and "arrow" in str(self.field.identify(event.x, event.y)):
            self.field.focus_set()
            if self.visible:
                self.hide()
            else:
                self.show(self.get_items())
            return "break"

    def on_wheel(self, event):
        if self.visible:
            self.listbox.yview_scroll(-1 if event.delta > 0 else 1, "units")
            return "break"


class UI:
    def __init__(self):
        self.tk = None
        self.cancelled = False
        self.cancel_event = threading.Event()
        self.running = False
        self.progress_value = 0
        self.committing = False
        try:
            import tkinter as tk
            from tkinter import ttk, simpledialog, messagebox, filedialog
            self.tkmod, self.ttk, self.sd, self.mb, self.fd = tk, ttk, simpledialog, messagebox, filedialog
            self.tk = tk.Tk()
            self.tk.withdraw()
            self.tk.title(APP_TITLE)
            self.tk.minsize(760, 700)
            style = ttk.Style(self.tk)
            if "vista" in style.theme_names():
                style.theme_use("vista")
            style.configure("Title.TLabel", font=("Segoe UI", 17, "bold"))
            style.configure("Heading.TLabel", font=("Segoe UI", 10, "bold"))
            self.tk.protocol("WM_DELETE_WINDOW", self.request_cancel)
        except Exception as e:
            if self.tk is not None:
                self.tk.destroy()
                self.tk = None
            log("tkinter unavailable (%s); falling back to console input." % e)

    def append_log(self, msg):
        if self.tk and hasattr(self, "details"):
            self.details.configure(state="normal")
            self.details.insert("end", msg + "\n")
            self.details.see("end")
            self.details.configure(state="disabled")

    def request_cancel(self):
        if self.committing:
            if self.tk and hasattr(self, "status"):
                self.status.set("Finishing save/replacement; cancellation is temporarily disabled.")
            return
        self.cancelled = True
        self.cancel_event.set()
        if self.tk and hasattr(self, "status"):
            self.status.set("Cancelling after the current operation...")

    def check_cancel(self):
        if self.tk:
            self.tk.update_idletasks()
            self.tk.update()
        if self.cancelled:
            raise Cancelled("Cancelled by user.")

    def set_status(self, msg, progress=None):
        if self.tk and hasattr(self, "status"):
            self.status.set(msg)
            if progress is not None:
                self.progress_value = progress
                self.bar["value"] = progress
        self.check_cancel()

    def network(self, fn):
        """Run only HTTP in a worker; the calling thread services Tk."""
        if not self.tk:
            self.check_cancel()
            return fn()
        results = queue.Queue()

        def work():
            try:
                results.put((True, fn()))
            except Exception as e:
                results.put((False, e))

        worker = threading.Thread(target=work, name="VA-Crash-HTTP", daemon=True)
        worker.start()
        while worker.is_alive():
            # Wait for the bounded HTTP operation before admitting cancellation.
            self.tk.update_idletasks()
            self.tk.update()
            worker.join(0.05)
        ok, result = results.get()
        self.check_cancel()
        if not ok:
            raise result
        return result

    def collect(self, info, counties, preset, default_output):
        if preset:
            return validate_options(dict(preset), default_output)
        if not self.tk:
            return validate_options({
                "county": self.ask("County:"),
                "road": self.ask("Route number or road name:"),
                "years": self.ask("Years (all, 2019-2023, or 2021,2023):", "all"),
                "table": self.yesno("Include summary table?"),
                "color": self.yesno("Color by severity?"),
                "label_intersections": self.yesno("Label intersections on the map?"),
                "label_collision": self.yesno("Label each crash with its collision type?"),
                "label_mileposts": self.yesno("Label mileposts on the map?"),
                "milepost_interval": self.ask("Milepost label interval in miles:", "0.5"),
                "marker_ft": self.ask("Marker radius in feet:", fmt_ft(DEFAULT_MARKER_FT)),
                "text_ft": self.ask("Annotation height in feet:", fmt_ft(DEFAULT_TEXT_FT)),
                "theme": "Dark CAD", "replace": True}, default_output)
        tk, ttk = self.tkmod, self.ttk
        root = self.tk
        body = ttk.Frame(root, padding=20)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)
        header = ttk.Frame(body)
        header.grid(row=0, column=0, columnspan=3, sticky="w")
        try:
            # Keep a reference on self, or Tk garbage-collects the image and shows a blank.
            self.logo = tk.PhotoImage(master=root, data="".join(VDOT_LOGO_PNG))
            ttk.Label(header, image=self.logo).pack(side="left", padx=(0, 14))
        except Exception as e:
            log("VDOT logo unavailable: %s" % e)
        ttk.Label(header, text=APP_TITLE, style="Title.TLabel").pack(side="left", anchor="center")
        ttk.Label(body, text="%s  |  Build %s  |  VDOT / Virginia Roads  |  Georeferenced DGN + GIS exports"
                  % (CREATED_BY, BUILD_DATE)).grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(4, 12))
        host = info.get("host") or {}
        target = "%s\nModel: %s   |   GCS: %s   |   Units: %s%s" % (
            info["file"], info["model"], info["gcs"], info.get("master_units", "unknown"),
            ("   |   %s %s" % (host.get("name"), host.get("version"))).rstrip() if host else "")
        ttk.Label(body, text=target, wraplength=710).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(0, 12))
        # Bind every Tk variable to this root: MicroStation keeps Python alive between
        # runs, so an unbound variable can attach to a stale default root.
        # County and road start with what was used last time; years always start as "all".
        last = load_last_inputs()
        vars_ = {k: tk.StringVar(master=root, value=v) for k, v in {
            "county": last.get("county", ""), "road": last.get("road", ""), "years": "all",
            "marker_ft": fmt_ft(DEFAULT_MARKER_FT),
            "text_ft": fmt_ft(DEFAULT_TEXT_FT),
            "output_dir": os.path.normpath(default_output)}.items()}
        fields = {}
        for row, (key, label) in enumerate((
                ("county", "County: pick, or type to search"), ("road", "Road: pick, or type to search"),
                ("years", "Years: all, range, or list"), ("marker_ft", "Marker radius (feet)"),
                ("text_ft", "Annotation height (feet)"),
                ("output_dir", "Export folder")), start=3):
            ttk.Label(body, text=label).grid(row=row, column=0, sticky="w", padx=(0, 14), pady=6)
            if key in ("county", "road"):
                field = ttk.Combobox(body, textvariable=vars_[key], state="normal")
            else:
                field = ttk.Entry(body, textvariable=vars_[key])
            fields[key] = field
            field.grid(row=row, column=1, columnspan=2 if key in ("county", "road", "years") else 1,
                       sticky="ew", pady=6)
            if key == "output_dir":
                def browse():
                    current = vars_["output_dir"].get().strip() or default_output
                    folder = self.fd.askdirectory(parent=root, initialdir=existing_parent(current),
                                                  mustexist=False, title="Choose export folder")
                    root.lift()
                    root.focus_force()
                    if folder:
                        vars_["output_dir"].set(os.path.normpath(folder))
                        self.status.set("Export folder: " + vars_["output_dir"].get())
                ttk.Button(body, text="Browse...", command=browse).grid(row=row, column=2, padx=(8, 0))
            elif key == "marker_ft":
                def reset_sizes():
                    vars_["marker_ft"].set(fmt_ft(DEFAULT_MARKER_FT))
                    vars_["text_ft"].set(fmt_ft(DEFAULT_TEXT_FT))
                    self.status.set("Sizes reset: marker %s ft, annotation %s ft." %
                                    (fmt_ft(DEFAULT_MARKER_FT), fmt_ft(DEFAULT_TEXT_FT)))
                ttk.Button(body, text="Reset to defaults", command=reset_sizes).grid(
                    row=row, column=2, rowspan=2, padx=(8, 0))
        flags = {k: tk.BooleanVar(master=root, value=k != "label_intersections")
                 for k in ("table", "color", "replace", "label_intersections", "label_collision",
                           "label_mileposts")}
        options = ttk.Frame(body)
        options.grid(row=10, column=0, columnspan=3, sticky="w", pady=10)
        for i, (k, label) in enumerate((("color", "Severity colors"), ("table", "Summary tables"),
                                       ("replace", "Replace prior owned output"),
                                       ("label_intersections", "Label intersections on map"),
                                       ("label_collision", "Label collision type on crashes"),
                                       ("label_mileposts", "Label mileposts on map, every (miles):"))):
            ttk.Checkbutton(options, text=label, variable=flags[k]).grid(
                row=i // 2, column=i % 2, sticky="w", padx=(0, 20), pady=3)
        mp_step = tk.StringVar(master=root, value=fmt_ft(DEFAULT_MILEPOST_INTERVAL))
        ttk.Combobox(options, textvariable=mp_step, values=MILEPOST_INTERVALS, width=5).grid(
            row=2, column=2, sticky="w", pady=3)
        ttk.Label(body, text="Mileposts are green VDOT-style panels placed from the official LRS measures.\n"
                  "Label intersections draws VDOT route intersections as labeled triangles; unchecked, none are drawn.\n"
                  "Route matches and available service years are verified before drawing.\n"
                  "Legacy/untracked elements are preserved. Sizes are physical, not county-based.",
                  wraplength=710).grid(row=11, column=0, columnspan=3, sticky="w")
        self.status = tk.StringVar(master=root, value="Ready. Verify the target file and model above.")
        ttk.Label(body, textvariable=self.status, wraplength=710).grid(
            row=12, column=0, columnspan=3, sticky="w", pady=(12, 5))
        self.bar = ttk.Progressbar(body, maximum=100)
        self.bar.grid(row=13, column=0, columnspan=3, sticky="ew")

        # County and Road are searchable drop-downs. Road lists every VDOT LRS route of the county.
        lister = getattr(self, "route_lister", None)
        road_state = {"county": None, "routes": [], "loading": False}

        def road_status(_event=None):
            if _event is not None and _event.keysym in SearchDropdown.NAV_KEYS:
                return
            if not road_state["routes"]:
                return
            typed = vars_["road"].get()
            matches = filter_routes(road_state["routes"], typed)
            if not typed.strip():
                self.status.set("%d VDOT LRS routes in %s County. Type in Road to search them." %
                                (len(road_state["routes"]), road_state["county"]))
            elif typed in road_state["routes"]:
                self.status.set("Route %s selected." % typed)
            elif matches:
                self.status.set("%d of %d routes contain '%s'. Pick one from the list." %
                                (len(matches), len(road_state["routes"]), typed.strip()))
            else:
                self.status.set("No listed route contains '%s'; it will be looked up as a route number "
                                "or street name." % typed.strip())

        def load_routes(_event=None):
            name = next((c for c in counties if c.lower() == vars_["county"].get().strip().lower()), None)
            if lister is None or name is None or name == road_state["county"] or road_state["loading"] or self.running:
                return
            road_state["loading"] = True
            self.status.set("Loading the VDOT LRS routes in %s County..." % name)
            try:
                routes = list(lister(name))
            except Cancelled:
                raise
            except Exception as e:
                road_state["loading"] = False
                self.status.set("The route list could not be loaded (%s). Type a route number or street name." % e)
                return
            road_state.update(county=name, routes=routes, loading=False)
            road_status()
            root.after(50, load_routes)      # the county may have been changed while loading

        self.dropdowns = {
            "county": SearchDropdown(tk, root, fields["county"], vars_["county"], lambda: counties, load_routes),
            "road": SearchDropdown(tk, root, fields["road"], vars_["road"], lambda: road_state["routes"], road_status)}
        if lister is not None:
            fields["county"].bind("<FocusOut>", load_routes, add="+")
            fields["road"].bind("<KeyRelease>", road_status, add="+")
            root.after(300, load_routes)
        self.details = tk.Text(body, height=7, wrap="word", state="disabled",
                               font=("Consolas", 9), relief="flat")
        details_frame = ttk.Frame(body)
        details_frame.grid(row=15, column=0, columnspan=3, sticky="ew")
        show_details = tk.BooleanVar(master=root, value=False)

        def toggle_details():
            if show_details.get():
                self.details.grid(row=14, column=0, columnspan=3, sticky="nsew", pady=8)
            else:
                self.details.grid_remove()

        ttk.Checkbutton(details_frame, text="Show details", variable=show_details,
                        command=toggle_details).pack(side="left")
        answer = {}

        def submit():
            try:
                candidate = {k: v.get() for k, v in vars_.items()}
                candidate.update({k: v.get() for k, v in flags.items()})
                candidate["milepost_interval"] = mp_step.get()
                checked = validate_options(candidate, default_output)
                prepare_output_dir(checked["output_dir"])
                answer.update(checked)
                save_last_inputs(checked)
            except (ValueError, OSError) as e:
                self.status.set(str(e))
                return
            for dropdown in self.dropdowns.values():
                dropdown.hide()
            for child in body.winfo_children():
                if isinstance(child, (ttk.Entry, ttk.Combobox)):
                    child.configure(state="disabled")
            for child in options.winfo_children():
                child.configure(state="disabled")
            create.configure(state="disabled", bg="#7F9DB9", cursor="")
            shp_button.configure(state="disabled")
            kml_button.configure(state="disabled")
            self.running = True

        ttk.Button(details_frame, text="Cancel", command=self.request_cancel).pack(side="right", padx=(8, 0))

        def pick_run_dir():
            root_dir = os.path.expandvars(vars_["output_dir"].get().strip().strip('"')) or default_output
            start = latest_run_dir(root_dir) or existing_parent(root_dir)
            folder = self.fd.askdirectory(parent=root, initialdir=start, mustexist=True,
                                          title="Choose a crash-map run folder (run_...) or export folder")
            root.lift()
            root.focus_force()
            if not folder:
                return None
            run_dir = latest_run_dir(os.path.normpath(folder))
            if not run_dir:
                self.status.set("No crash-map GIS exports (GeoJSON) found in " + os.path.normpath(folder))
            return run_dir

        def shapefiles_from_run():
            run_dir = pick_run_dir()
            if run_dir:
                self.create_shapefiles(run_dir)

        def kml_from_run():
            run_dir = pick_run_dir()
            if run_dir:
                self.create_kml(run_dir)

        kml_button = ttk.Button(details_frame, text="Create KML...", command=kml_from_run)
        kml_button.pack(side="right", padx=(0, 8))
        shp_button = ttk.Button(details_frame, text="Create shapefiles...", command=shapefiles_from_run)
        shp_button.pack(side="right", padx=(0, 8))
        # Packed last on the right so it is the first button; tk.Button because ttk ignores colors.
        create = tk.Button(details_frame, text="Create Map", command=submit,
                           bg=CREATE_BUTTON_BG, fg="white", activebackground=CREATE_BUTTON_ACTIVE,
                           activeforeground="white", disabledforeground="#C8D3E0",
                           font=("Segoe UI", 10, "bold"), relief="flat", bd=0,
                           padx=18, pady=4, cursor="hand2")
        create.pack(side="right", padx=(0, 8))
        create.bind("<Enter>", lambda _e: create.configure(bg=CREATE_BUTTON_ACTIVE)
                    if str(create["state"]) == "normal" else None)
        create.bind("<Leave>", lambda _e: create.configure(bg=CREATE_BUTTON_BG)
                    if str(create["state"]) == "normal" else None)
        root.deiconify()
        while not self.running:
            self.check_cancel()
            time.sleep(0.03)
        return answer

    def close(self):
        if self.tk:
            self.tk.destroy()
            self.tk = None

    def ask(self, q, default=""):
        if self.tk:
            r = self.sd.askstring("Virginia Crash Map", q, initialvalue=default, parent=self.tk)
            if r is None:
                raise Cancelled("Cancelled by user.")
            return r.strip()
        return input(q + " [%s] " % default).strip() or default

    def yesno(self, q):
        if self.tk:
            return bool(self.mb.askyesno("Virginia Crash Map", q, parent=self.tk))
        return input(q + " [y/n] ").strip().lower().startswith("y")

    def info(self, msg):
        if self.tk:
            self.mb.showinfo("Virginia Crash Map", msg, parent=self.tk)
        else:
            print(msg)

    def create_shapefiles(self, run_dir):
        """Never raises: the drawing is already saved when this is offered."""
        try:
            projector = getattr(self, "projector", None)
            if projector is None:
                raise RuntimeError("No active DGN coordinate system is available for the shapefiles.")
            projector = projector()
            run_gcs = (run_manifest(run_dir).get("dgn_gcs") or "").split(" | ")[0].strip()
            if run_gcs and projector["name"] and run_gcs != projector["name"] and not self.yesno(
                    "This run was drawn in %s, but the active DGN uses %s.\n\n"
                    "Create the shapefiles in the active DGN coordinate system (%s)?" %
                    (run_gcs, projector["name"], projector["label"])):
                return None
            target, summary = export_shapefiles(run_dir, projector)
        except Exception as e:
            msg = "Shapefile export failed for %s: %s" % (run_dir, e)
            log("ERROR: " + msg)
            if self.tk and hasattr(self, "status"):
                self.status.set(msg)
            if self.tk:
                self.mb.showerror("Virginia Crash Map", msg, parent=self.tk)
            else:
                print(msg)
            return None
        lines = ["  %s.shp: %d features%s" % (name, s["features"],
                 " (%d without geometry)" % s["null_geometry"] if s["null_geometry"] else "")
                 for name, s in summary.items()]
        text = ("Shapefiles created in %s (%s), with ArcGIS Pro layer files using the drawing colors "
                "(add %s to show all layers):\n" % (projector["label"], projector["units"] or "DGN units",
                                                    LAYER_FILE_ALL) + "\n".join(lines) + "\n\n" + target)
        log(text)
        if self.tk and hasattr(self, "status"):
            self.status.set("Shapefiles created: " + target)
        if not self.tk:
            print(text)
        elif self.yesno(text + "\n\nOpen the shapefile folder?") and hasattr(os, "startfile"):
            try:
                os.startfile(target)
            except OSError as e:
                warn("Could not open shapefile folder: %s" % e)
        return target

    def create_kml(self, run_dir):
        """Never raises: the drawing is already saved when this is offered."""
        try:
            target, summary = export_kml(run_dir)
        except Exception as e:
            msg = "KML export failed for %s: %s" % (run_dir, e)
            log("ERROR: " + msg)
            if self.tk and hasattr(self, "status"):
                self.status.set(msg)
            if self.tk:
                self.mb.showerror(APP_TITLE, msg, parent=self.tk)
            else:
                print(msg)
            return None
        lines = ["  %s: %d features%s" % (s["file"], s["features"],
                 " (%d without geometry)" % s["skipped"] if s["skipped"] else "")
                 for s in summary.values()]
        text = ("KML created for Google Earth (WGS84, drawing colors). Open %s for every layer, or share "
                "%s:\n" % (KML_FILE_ALL, KML_FILE_KMZ) + "\n".join(lines) + "\n\n" + target)
        log(text)
        if self.tk and hasattr(self, "status"):
            self.status.set("KML created: " + target)
        if not self.tk:
            print(text)
        elif self.yesno(text + "\n\nOpen the KML folder?") and hasattr(os, "startfile"):
            try:
                os.startfile(target)
            except OSError as e:
                warn("Could not open KML folder: %s" % e)
        return target

    def finish(self, msg, out_dir):
        """Completion dialog with shapefile / KML / open-folder buttons."""
        if not self.tk:
            print(msg)
            if self.yesno("Create shapefiles of the map features now?"):
                self.create_shapefiles(out_dir)
            if self.yesno("Create KML files of the map features now?"):
                self.create_kml(out_dir)
            return
        ttk = self.ttk
        top = self.tkmod.Toplevel(self.tk)
        top.title(APP_TITLE)
        top.transient(self.tk)
        ttk.Label(top, text=msg, justify="left", wraplength=620).pack(padx=18, pady=(16, 10), anchor="w")
        buttons = ttk.Frame(top)
        buttons.pack(fill="x", padx=18, pady=(0, 16))

        def make_shapefiles():
            if self.create_shapefiles(out_dir):
                shp.configure(text="Shapefiles created", state="disabled")

        def make_kml():
            if self.create_kml(out_dir):
                kml.configure(text="KML created", state="disabled")

        def open_folder():
            try:
                os.startfile(out_dir)
            except (OSError, AttributeError) as e:
                warn("Could not open export folder: %s" % e)

        ttk.Button(buttons, text="Close", command=top.destroy).pack(side="right")
        if hasattr(os, "startfile"):
            ttk.Button(buttons, text="Open export folder", command=open_folder).pack(side="right", padx=(0, 8))
        kml = ttk.Button(buttons, text="Create KML", command=make_kml)
        kml.pack(side="right", padx=(0, 8))
        shp = ttk.Button(buttons, text="Create shapefiles", command=make_shapefiles)
        shp.pack(side="right", padx=(0, 8))
        top.protocol("WM_DELETE_WINDOW", top.destroy)
        top.grab_set()
        shp.focus_set()
        self.tk.wait_window(top)

    def choose(self, q, options, multi=False):
        """Return list of selected indices."""
        if not self.tk:
            for i, o in enumerate(options):
                print("  [%d] %s" % (i, o))
            r = input(q + (" (comma-separated numbers) " if multi else " (number) "))
            selected = [int(x) for x in r.replace(" ", "").split(",") if x != ""]
            if not selected or any(i < 0 or i >= len(options) for i in selected) or (not multi and len(selected) != 1):
                raise ValueError("Select a valid route/county index.")
            return sorted(set(selected))
        tk = self.tkmod
        top = tk.Toplevel(self.tk)
        top.title(APP_TITLE)
        top.transient(self.tk)
        top.minsize(640, 220)
        self.ttk.Label(top, text=q, justify="left", wraplength=640).pack(padx=16, pady=12, anchor="w")
        list_frame = self.ttk.Frame(top)
        list_frame.pack(padx=16, fill="both", expand=True)
        lb = tk.Listbox(list_frame, selectmode="extended" if multi else "browse", width=100,
                        height=min(18, max(4, len(options))), exportselection=False,
                        font=("Segoe UI", 10), relief="flat")
        for o in options:
            lb.insert("end", o)
        scrollbar = self.ttk.Scrollbar(list_frame, orient="vertical", command=lb.yview)
        scrollbar.pack(side="right", fill="y")
        lb.configure(yscrollcommand=scrollbar.set)
        lb.pack(side="left", fill="both", expand=True)
        if options:
            lb.selection_set(0)
        res = {"sel": None}

        def ok():
            res["sel"] = list(lb.curselection())
            top.destroy()

        self.ttk.Button(top, text="Use selected", width=16, command=ok).pack(pady=12)
        top.protocol("WM_DELETE_WINDOW", top.destroy)
        top.grab_set()
        self.tk.wait_window(top)
        if not res["sel"]:
            raise Cancelled("Cancelled by user.")
        return res["sel"]

    def milepost_range(self, q, low, high):
        """Show the route's LRS mileposts; return the (from, to) range to map."""
        if not self.tk:
            print(q)
            while True:
                try:
                    return parse_milepost_range(input("From milepost [%.2f] " % low),
                                                input("To milepost [%.2f] " % high), low, high)
                except ValueError as e:
                    print("ERROR: %s" % e)
        tk = self.tkmod
        top = tk.Toplevel(self.tk)
        top.title("%s - Mileposts" % APP_TITLE)
        top.transient(self.tk)
        top.resizable(False, False)
        self.ttk.Label(top, text=q, justify="left", wraplength=560).grid(
            row=0, column=0, columnspan=4, padx=16, pady=(14, 10), sticky="w")
        from_var = tk.StringVar(master=top, value="%.2f" % low)
        to_var = tk.StringVar(master=top, value="%.2f" % high)
        self.ttk.Label(top, text="From milepost:").grid(row=1, column=0, padx=(16, 6), sticky="e")
        from_entry = self.ttk.Entry(top, textvariable=from_var, width=12)
        from_entry.grid(row=1, column=1, sticky="w")
        self.ttk.Label(top, text="To milepost:").grid(row=1, column=2, padx=(16, 6), sticky="e")
        self.ttk.Entry(top, textvariable=to_var, width=12).grid(row=1, column=3, padx=(0, 16), sticky="w")
        res = {"range": None}

        def use(full=False):
            try:
                res["range"] = (low, high) if full else parse_milepost_range(from_var.get(), to_var.get(), low, high)
            except ValueError as e:
                self.mb.showerror(APP_TITLE, str(e), parent=top)
                return
            top.destroy()

        buttons = self.ttk.Frame(top)
        buttons.grid(row=2, column=0, columnspan=4, pady=14)
        self.ttk.Button(buttons, text="Use Milepost Range", width=20, command=use).pack(side="left", padx=6)
        self.ttk.Button(buttons, text="Full Route", width=14, command=lambda: use(True)).pack(side="left", padx=6)
        self.ttk.Button(buttons, text="Cancel", width=10, command=top.destroy).pack(side="left", padx=6)
        top.bind("<Return>", lambda _event: use())
        top.protocol("WM_DELETE_WINDOW", top.destroy)
        top.grab_set()
        from_entry.focus_set()
        from_entry.select_range(0, "end")
        self.tk.wait_window(top)
        if res["range"] is None:
            raise Cancelled("Cancelled: milepost range not chosen.")
        return res["range"]


def last_inputs_file():
    return os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "VA_Crash_Map", "last_inputs.json")


def load_last_inputs():
    """County and road used last time (the form's defaults); {} when unavailable."""
    try:
        with open(last_inputs_file(), encoding="utf-8") as fh:
            data = json.load(fh)
        return {k: str(data[k]) for k in ("county", "road") if isinstance(data.get(k), str)}
    except (OSError, ValueError, AttributeError):
        return {}


def save_last_inputs(options):
    try:
        path = last_inputs_file()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        atomic_json(path, {"county": options.get("county", ""), "road": options.get("road", "")})
    except OSError as e:
        log("Last-used county/road not saved: %s" % e)


def validate_options(options, default_output):
    for key in ("county", "road"):
        options[key] = str(options.get(key, "")).strip()
        if not options[key]:
            raise ValueError("Enter a %s before creating the map." % key)
    options["years"] = str(options.get("years", "all")).strip()
    parse_years(options["years"])
    for key, legacy, default in (("marker_ft", "marker_m", DEFAULT_MARKER_FT),
                                 ("text_ft", "text_m", DEFAULT_TEXT_FT)):
        try:
            blank = key in options and str(options[key]).strip() == ""
            value = default if blank else float(options[key]) if key in options else (
                float(options[legacy]) / METERS_PER_FOOT if legacy in options else default)
        except (ValueError, TypeError):
            raise ValueError("%s must be a positive number in feet." % key)
        if not math.isfinite(value) or value <= 0:
            raise ValueError("%s must be finite and greater than zero." % key)
        options[key] = value
        options.pop(legacy, None)
    for key in ("table", "color", "replace", "label_intersections", "label_mileposts"):
        if not isinstance(options.get(key, True), bool):
            raise ValueError("%s must be True or False." % key)
        options.setdefault(key, True)
    if not isinstance(options.get("label_collision", False), bool):
        raise ValueError("label_collision must be True or False.")
    options.setdefault("label_collision", False)
    raw_step = options.get("milepost_interval", DEFAULT_MILEPOST_INTERVAL)
    try:
        step = DEFAULT_MILEPOST_INTERVAL if str(raw_step).strip() == "" else float(raw_step)
    except (ValueError, TypeError):
        raise ValueError("milepost_interval must be a positive number of miles.")
    if not math.isfinite(step) or step < 0.1:
        raise ValueError("milepost_interval must be at least 0.1 mile.")
    options["milepost_interval"] = step
    for key in ("mp_from", "mp_to"):
        value = options.get(key)
        options[key] = "" if value is None else str(value).strip()
        if options[key]:
            try:
                if not math.isfinite(float(options[key])):
                    raise ValueError
            except ValueError:
                raise ValueError("%s must be a milepost number or blank." % key)
    options.setdefault("theme", "Dark CAD")
    if options["theme"] not in ("Dark CAD", "Light / print"):
        raise ValueError("Choose Dark CAD or Light / print.")
    folder = os.path.expandvars(os.path.expanduser(
        str(options.get("output_dir") or "").strip().strip('"')))
    if folder and not os.path.isabs(folder):
        raise ValueError("Export folder must be a full path, such as C:\\Projects\\CrashGIS.")
    options["output_dir"] = os.path.normpath(os.path.abspath(folder or default_output))
    return options


def existing_parent(path):
    """Nearest existing folder, so the Browse dialog opens at a real location."""
    path = os.path.abspath(os.path.expanduser(path or os.getcwd()))
    while not os.path.isdir(path):
        parent = os.path.dirname(path)
        if parent == path:
            return os.getcwd()
        path = parent
    return path


def prepare_output_dir(path):
    """Create the export folder and prove it is writable; raises OSError with a clear message."""
    try:
        os.makedirs(path, exist_ok=True)
        with tempfile.TemporaryFile(dir=path) as probe:
            probe.write(b"VA crash map output preflight")
            probe.flush()
    except OSError as e:
        raise OSError("Export folder is not writable: %s (%s)" % (path, e.strerror or e)) from e
    return path


def parse_years(value, available=None):
    text = str(value).strip().lower()
    if text == "all":
        return sorted(available) if available is not None else None
    if re.fullmatch(r"\d{4}\s*-\s*\d{4}", text):
        a, b = (int(v.strip()) for v in text.split("-"))
        if a > b:
            raise ValueError("The start year must not be after the end year.")
        years = list(range(a, b + 1))
    elif re.fullmatch(r"\d{4}(?:\s*,\s*\d{4})*", text):
        years = sorted(set(int(v.strip()) for v in text.split(",")))
    else:
        raise ValueError("Use 'all', a four-digit year range, or comma-separated years.")
    if available is not None:
        missing = sorted(set(years) - set(available))
        if missing:
            raise ValueError("Requested years unavailable: %s. Available: %s." % (
                ", ".join(map(str, missing)), ", ".join(map(str, sorted(available)))))
    return years


# ================================================================= HTTP / ArcGIS
_SSL = ssl.create_default_context()


def http_json(url, params=None, tries=4):
    fn = lambda: _http_json(url, params, tries)
    return ACTIVE_UI.network(fn) if ACTIVE_UI else fn()


def _http_json(url, params=None, tries=4):
    params = dict(params or {})
    params["f"] = "json"
    data = urllib.parse.urlencode(params).encode("utf-8")
    last = None
    cancel_event = ACTIVE_UI.cancel_event if ACTIVE_UI else None
    for i in range(tries):
        if cancel_event is not None and cancel_event.is_set():
            raise Cancelled("Cancelled before the next network request.")
        try:
            req = urllib.request.Request(url, data=data, headers={"User-Agent": "MicroStation-VA-CrashMap"})
            with urllib.request.urlopen(req, timeout=30, context=_SSL) as r:
                j = json.loads(r.read().decode("utf-8"))
            if "error" in j:
                error = j["error"]
                if error.get("code") in (429, 500, 502, 503, 504):
                    raise urllib.error.HTTPError(url, error["code"], str(error), {}, None)
                raise RuntimeError("ArcGIS rejected %s: %s" % (url, error))
            return j
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            if isinstance(e, urllib.error.HTTPError) and e.code not in (408, 429, 500, 502, 503, 504):
                raise RuntimeError("HTTP %s from %s: %s" % (e.code, url, e)) from e
            last = e
            if i + 1 < tries:
                delay = 2 * (i + 1)
                if isinstance(e, urllib.error.HTTPError):
                    retry_after = e.headers.get("Retry-After", "") if e.headers else ""
                    if retry_after.isdigit():
                        delay = min(60, int(retry_after))
                if cancel_event is None:
                    time.sleep(delay)
                elif cancel_event.wait(delay):
                    raise Cancelled("Cancelled during network retry backoff.")
    raise RuntimeError("Request failed after %d tries: %s (%s)" % (tries, url, last))


def layer_meta(url):
    m = http_json(url)
    m["_fields"] = {f["name"]: f for f in m.get("fields", [])}
    return m


def require_fields(meta, names, description):
    missing = sorted(set(names) - set(meta["_fields"]))
    if missing:
        raise RuntimeError("%s missing required fields: %s" % (description, ", ".join(missing)))


def sql_str(s):
    return "'" + str(s).replace("'", "''") + "'"


def query_count(url, where, extra=None):
    p = {"where": where, "returnCountOnly": "true"}
    p.update(extra or {})
    result = http_json(url + "/query", p)
    if "count" not in result:
        raise RuntimeError("Missing count in ArcGIS response from " + url)
    return int(result["count"])


def verify_projection(response, out_sr, geometry, url):
    if out_sr is None or not geometry or not any(f.get("geometry") for f in response.get("features", [])):
        return
    sr = response.get("spatialReference") or {}
    if (sr.get("latestWkid") or sr.get("wkid")) != out_sr:
        raise RuntimeError("Requested EPSG:%s but service returned spatial reference %s: %s" %
                           (out_sr, sr or "missing", url))


def query_all(url, meta, where, out_fields, out_sr=None, geometry=True, extra=None):
    """Page through every record; verifies the total against returnCountOnly."""
    expected = query_count(url, where, extra)
    oid = meta.get("objectIdField")
    if not oid:
        raise RuntimeError("Layer has no objectIdField: " + url)
    if expected == 0:
        return []
    fields = out_fields if out_fields == "*" else ",".join(dict.fromkeys(out_fields.split(",") + [oid]))
    capabilities = meta.get("advancedQueryCapabilities") or {}
    page = max(1, min(int(meta.get("maxRecordCount") or 1000), 1000))
    if not (capabilities.get("supportsPagination") and capabilities.get("supportsOrderBy")):
        ids_params = dict(extra or {}, where=where, returnIdsOnly="true")
        ids = http_json(url + "/query", ids_params).get("objectIds")
        if ids is None or len(ids) != expected or len(set(ids)) != expected:
            raise RuntimeError("Incomplete/duplicate ArcGIS object-ID list from " + url)
        feats = []
        for start in range(0, len(ids), page):
            chunk = ids[start:start + page]
            params = dict(extra or {}, where=where, objectIds=",".join(map(str, chunk)),
                          outFields=fields, returnGeometry="true" if geometry else "false")
            if out_sr is not None:
                params["outSR"] = out_sr
            result = http_json(url + "/query", params)
            verify_projection(result, out_sr, geometry, url)
            batch = result.get("features")
            if batch is None or result.get("exceededTransferLimit"):
                raise RuntimeError("Incomplete object-ID batch from " + url)
            batch_ids = [f["attributes"].get(oid) for f in batch]
            if len(batch_ids) != len(chunk) or set(batch_ids) != set(chunk):
                raise RuntimeError("Object-ID batch changed during download from " + url)
            feats.extend(batch)
        if query_count(url, where, extra) != expected:
            raise RuntimeError("Layer count changed during download; retry: " + url)
        return feats
    feats, offset = [], 0
    seen = set()
    while True:
        p = {"where": where, "outFields": fields, "returnGeometry": "true" if geometry else "false",
             "orderByFields": oid + " ASC", "resultOffset": offset, "resultRecordCount": page}
        if out_sr:
            p["outSR"] = out_sr
        p.update(extra or {})
        j = http_json(url + "/query", p)
        verify_projection(j, out_sr, geometry, url)
        if "features" not in j:
            raise RuntimeError("Missing features in ArcGIS response from " + url)
        batch = j["features"]
        batch_ids = [f["attributes"].get(oid) for f in batch]
        if any(v is None for v in batch_ids) or len(set(batch_ids)) != len(batch_ids) or seen.intersection(batch_ids):
            raise RuntimeError("Repeated/missing object IDs; pagination is unreliable for " + url)
        seen.update(batch_ids)
        feats.extend(batch)
        offset += len(batch)
        if offset > expected:
            raise RuntimeError("Layer changed or pagination exceeded expected count: " + url)
        if not batch or (not j.get("exceededTransferLimit") and len(batch) < page):
            break
    if len(feats) != expected or query_count(url, where, extra) != expected:
        raise RuntimeError("Incomplete download from %s: got %d of %d" % (url, len(feats), expected))
    return feats


def ms_to_date(ms):
    if not ms:
        return "unknown"
    try:
        return datetime.datetime.fromtimestamp(ms / 1000.0, datetime.timezone.utc).strftime("%Y-%m-%d")
    except (ValueError, TypeError, OverflowError, OSError):
        return "unknown"


# ================================================================= geometry helpers
def points_in_rings(xs, ys, rings):
    """Even-odd point-in-polygon (numpy). Used for QC/clipping only."""
    xs = np.asarray(xs, float)
    ys = np.asarray(ys, float)
    inside = np.zeros(len(xs), bool)
    if len(xs) == 0:
        return inside
    with np.errstate(divide="ignore", invalid="ignore"):
        for ring in rings:
            r = np.asarray(ring, float)
            x1, y1, x2, y2 = r[:-1, 0], r[:-1, 1], r[1:, 0], r[1:, 1]
            for s in range(0, len(xs), 2000):
                px = xs[s:s + 2000, None]
                py = ys[s:s + 2000, None]
                c = ((y1 > py) != (y2 > py)) & (px < (x2 - x1) * (py - y1) / (y2 - y1) + x1)
                inside[s:s + 2000] ^= (c.sum(axis=1) % 2 == 1)
    return inside


def rings_bbox(rings):
    a = np.vstack([np.asarray(r, float) for r in rings])
    return a[:, 0].min(), a[:, 1].min(), a[:, 0].max(), a[:, 1].max()


def clip_paths_to_rings(paths, rings):
    """Intersect every segment with polygon edges; retain inside intervals."""
    edges = np.vstack([np.column_stack((np.asarray(r, float)[:-1, :2],
                                       np.asarray(r, float)[1:, :2])) for r in rings])
    starts, vectors = edges[:, :2], edges[:, 2:] - edges[:, :2]
    out = []
    for path in paths:
        a = np.asarray(path, float)[:, :2]
        if not np.isfinite(a).all():
            raise RuntimeError("Route contains nonfinite coordinates.")
        run = []
        for p, q in zip(a[:-1], a[1:]):
            direction = q - p
            if np.linalg.norm(direction) < 1e-12:
                continue
            denominator = direction[0] * vectors[:, 1] - direction[1] * vectors[:, 0]
            delta = starts - p
            nonparallel = np.abs(denominator) > 1e-14
            cuts = [0.0, 1.0]
            t = np.zeros(len(edges))
            u = np.zeros(len(edges))
            t[nonparallel] = (delta[:, 0] * vectors[:, 1] - delta[:, 1] * vectors[:, 0])[nonparallel] / denominator[nonparallel]
            u[nonparallel] = (delta[:, 0] * direction[1] - delta[:, 1] * direction[0])[nonparallel] / denominator[nonparallel]
            crossed = nonparallel & (t >= 0) & (t <= 1) & (u >= 0) & (u <= 1)
            cuts.extend(t[crossed].tolist())
            # Include endpoints of collinear boundary edges as interval cuts.
            collinear = (~nonparallel) & (np.abs(delta[:, 0] * direction[1] - delta[:, 1] * direction[0]) < 1e-14)
            for edge in edges[collinear]:
                for vertex in (edge[:2], edge[2:]):
                    v = float(np.dot(vertex - p, direction) / np.dot(direction, direction))
                    if 0 < v < 1:
                        cuts.append(v)
            cuts = sorted(set(round(v, 12) for v in cuts))
            for low, high in zip(cuts[:-1], cuts[1:]):
                if high - low < 1e-12:
                    continue
                mid = p + direction * ((low + high) / 2)
                inside = bool(points_in_rings([mid[0]], [mid[1]], rings)[0])
                delta_mid = mid - starts
                cross = delta_mid[:, 0] * vectors[:, 1] - delta_mid[:, 1] * vectors[:, 0]
                dot = (delta_mid * vectors).sum(axis=1)
                length_sq = (vectors * vectors).sum(axis=1)
                boundary = ((length_sq > 0) & (np.abs(cross) < 1e-12) &
                            (dot >= -1e-12) & (dot <= length_sq + 1e-12)).any()
                if inside or boundary:
                    start, end = p + direction * low, p + direction * high
                    if run and not np.allclose(run[-1], start, atol=1e-10, rtol=0):
                        out.append(run)
                        run = []
                    if not run:
                        run.append(start.tolist())
                    run.append(end.tolist())
                elif run:
                    out.append(run)
                    run = []
        if len(run) > 1:
            out.append(run)
    return out


# ================================================================= LRS mileposts
def measure_value(point):
    """LRS measure (milepost) stored as the M value of an [x, y, m] vertex."""
    if len(point) < 3 or point[2] is None:
        return None
    try:
        m = float(point[2])
    except (TypeError, ValueError):
        return None
    return m if math.isfinite(m) else None


def path_measure_range(paths, rings):
    """(min, max) LRS milepost of route vertices inside the county; None without M values."""
    xs, ys, ms = [], [], []
    for path in paths:
        for point in path:
            m = measure_value(point)
            if m is not None:
                xs.append(float(point[0]))
                ys.append(float(point[1]))
                ms.append(m)
    if not ms:
        return None
    inside = points_in_rings(xs, ys, rings)
    ms = [m for m, ok in zip(ms, inside) if ok]
    return (min(ms), max(ms)) if ms else None


def clip_paths_to_measures(paths, low, high):
    """Keep only the parts of M-aware paths between two mileposts (interpolated)."""
    out = []
    for path in paths:
        ms = [measure_value(p) for p in path]
        if len(path) < 2 or any(m is None for m in ms):
            continue
        run = []
        for p, q, m0, m1 in zip(path[:-1], path[1:], ms[:-1], ms[1:]):
            if abs(m1 - m0) < 1e-12:
                span = (0.0, 1.0) if low - 1e-9 <= m0 <= high + 1e-9 else None
            else:
                t1, t2 = sorted(((low - m0) / (m1 - m0), (high - m0) / (m1 - m0)))
                span = (max(0.0, t1), min(1.0, t2))
                if span[1] - span[0] < 1e-12:
                    span = None
            if span is None:
                if len(run) > 1:
                    out.append(run)
                run = []
                continue
            start = [p[0] + (q[0] - p[0]) * span[0], p[1] + (q[1] - p[1]) * span[0], m0 + (m1 - m0) * span[0]]
            end = [p[0] + (q[0] - p[0]) * span[1], p[1] + (q[1] - p[1]) * span[1], m0 + (m1 - m0) * span[1]]
            if run and abs(run[-1][0] - start[0]) < 1e-10 and abs(run[-1][1] - start[1]) < 1e-10:
                run.append(end)
            else:
                if len(run) > 1:
                    out.append(run)
                run = [start, end]
            if span[1] < 1.0:
                out.append(run)
                run = []
        if len(run) > 1:
            out.append(run)
    return out


def parse_milepost_range(from_text, to_text, low, high):
    """Blank values mean the start/end of the route's LRS range in the county."""
    values = []
    for label, text, default in (("From", from_text, low), ("To", to_text, high)):
        text = "" if text is None else str(text).strip()
        if not text:
            values.append(default)
            continue
        try:
            value = float(text)
        except ValueError:
            raise ValueError("%s milepost must be a number (route range MP %.2f - %.2f)." % (label, low, high))
        if not math.isfinite(value):
            raise ValueError("%s milepost must be a finite number." % label)
        values.append(value)
    a, b = values
    if a > b:
        raise ValueError("From milepost %.2f is greater than To milepost %.2f." % (a, b))
    if b < low - MP_TOLERANCE or a > high + MP_TOLERANCE:
        raise ValueError("MP %.2f - %.2f is outside the route's LRS range MP %.2f - %.2f in this county." %
                         (a, b, low, high))
    return max(a, low), min(b, high)


def milepost_where(mp_range):
    """Crash RNS_MP filter; tolerance covers VDOT's two-decimal milepost rounding."""
    if not mp_range:
        return ""
    return "%s >= %.4f AND %s <= %.4f" % (CRASH_MILEPOST_FIELD, mp_range[0] - MP_TOLERANCE,
                                         CRASH_MILEPOST_FIELD, mp_range[1] + MP_TOLERANCE)


ROUTE_CLASS_RANK = {"IS": 0, "I": 0, "US": 1, "SR": 2, "VA": 2, "SC": 3}


def route_search_key(text):
    """Search form of a route name or of typed text: 'us 58', 'US-58' and 'us58' all give 'US58'."""
    return re.sub(r"[\s\-]+", "", str(text or "")).upper()


def filter_routes(routes, typed):
    """Routes whose name contains the typed route number / road name (all when nothing is typed)."""
    key = route_search_key(typed)
    return [r for r in routes if key in route_search_key(r)] if key else list(routes)


def county_polygon_filter(rings, max_vertices=1500):
    """County outline, generalized, as an ArcGIS spatial filter."""
    simple = []
    for ring in rings:
        step = len(ring) // max_vertices + 1
        points = [[round(p[0], 6), round(p[1], 6)] for p in ring[:-1:step]]
        simple.append(points + [points[0]])
    return {"geometry": json.dumps({"rings": simple, "spatialReference": {"wkid": 4326}}),
            "geometryType": "esriGeometryPolygon", "inSR": 4326, "spatialRel": "esriSpatialRelIntersects"}


def county_route_choices(ccode, rings):
    """Every VDOT LRS route in a county (ramps excluded) for the form's Road list.

    Returns {display text: {"base", "names", "label"}} ordered interstates, US routes, state
    routes, secondary routes by number, then everything else by name.
    """
    meta = layer_meta(URL_ROUTES)
    fields = "RTE_NM,RTE_COMMON_NM,RTE_STREET_NM,RTE_OPPOSITE_DIRECTION_RTE_NM"
    feats = query_all(URL_ROUTES, meta, "RTE_JURIS_CD=%s" % sql_str(ccode), fields, geometry=False)
    feats += query_all(URL_ROUTES, meta, "(RTE_JURIS_CD IS NULL OR RTE_JURIS_CD='' OR RTE_JURIS_CD='000')",
                       fields, geometry=False, extra=county_polygon_filter(rings))
    groups = {}
    for f in feats:
        a = f["attributes"]
        name = a.get("RTE_NM") or ""
        if not name or "RMP" in name.upper():
            continue
        base = name.strip()
        base = base[:-2] if base[-2:] in ("NB", "SB", "EB", "WB") else base
        g = groups.setdefault(base, {"names": set(), "common": set(), "street": set()})
        g["names"].add(name)
        if a.get("RTE_OPPOSITE_DIRECTION_RTE_NM"):
            g["names"].add(a["RTE_OPPOSITE_DIRECTION_RTE_NM"])
        if a.get("RTE_COMMON_NM"):
            g["common"].add(a["RTE_COMMON_NM"])
        if a.get("RTE_STREET_NM"):
            g["street"].add(a["RTE_STREET_NM"])
    rows = []
    for base, g in groups.items():
        match = next((m for m in (re.match(r"^([A-Z]{1,4})-0*(\d+)", c.strip().upper()) for c in sorted(g["common"])) if m),
                     None) or re.match(r"^R-VA.{3}([A-Z]{1,4})0*(\d+)$", base.upper())
        if match:
            label, rank, number = "%s-%d" % (match[1], int(match[2])), ROUTE_CLASS_RANK.get(match[1], 4), int(match[2])
        else:
            label = re.sub(r"\s*\([^)]*\)\s*$", "", sorted(g["common"])[0]) if g["common"] else re.sub(r"\s+", " ", base)
            rank, number = 5, 0
        street = "; ".join(sorted(g["street"]))[:48]
        display = label + ("  -  " + street if street and street.upper() != label.upper() else "")
        rows.append((rank, number, display.upper(), display, base, label, sorted(g["names"])))
    choices = {}
    for _, _, _, display, base, label, names in sorted(rows):
        if display in choices:
            display = "%s  [%s]" % (display, re.sub(r"\s+", " ", base))
        choices[display] = {"base": base, "names": names, "label": label}
    return choices


def milepost_endpoints(raw_by_name, rings, mp_range=None):
    """Start and end of the mapped section of the main route direction.

    The direction with the longest milepost span inside the county is used (ramps and the
    opposite direction have their own, separate measures).  Returns (route name,
    (mp, lon, lat) start, (mp, lon, lat) end), or None without LRS measures.
    """
    best = None
    for name in sorted(raw_by_name):
        paths = raw_by_name[name]
        if mp_range:
            paths = clip_paths_to_measures(paths, mp_range[0], mp_range[1])
        points = [(measure_value(p), float(p[0]), float(p[1])) for path in paths for p in path
                  if measure_value(p) is not None]
        if not points:
            continue
        inside = points_in_rings([p[1] for p in points], [p[2] for p in points], rings)
        points = [p for p, ok in zip(points, inside) if ok]
        if len(points) < 2:
            continue
        low, high = min(points), max(points)
        if high[0] - low[0] > 1e-9 and (best is None or high[0] - low[0] > best[2][0] - best[1][0]):
            best = (name, low, high)
    return best


def milepost_label_points(paths, rings, low=None, high=None, step=DEFAULT_MILEPOST_INTERVAL):
    """Every `step`-mile milepost along LRS route paths, located by M-value interpolation.

    Same method as Vdot Milepost Labeler.py: each target measure is interpolated on the
    segment whose M values bracket it, and the tangent points toward increasing milepost.
    Returns [{"mp", "x", "y", "dx", "dy"}] sorted by milepost, inside the county rings and
    the optional [low, high] milepost window.
    """
    step = float(step)
    if not math.isfinite(step) or step <= 0:
        raise ValueError("Milepost interval must be positive.")
    seen, found = set(), []
    for path in paths:
        for a, b in zip(path, path[1:]):
            m0, m1 = measure_value(a), measure_value(b)
            if m0 is None or m1 is None or abs(m1 - m0) < 1e-12:
                continue
            lo, hi = min(m0, m1), max(m0, m1)
            if low is not None:
                lo = max(lo, low - 1e-9)
            if high is not None:
                hi = min(hi, high + 1e-9)
            if lo > hi:
                continue
            sign = 1.0 if m1 > m0 else -1.0
            ax, ay, bx, by = float(a[0]), float(a[1]), float(b[0]), float(b[1])
            for n in range(int(math.ceil(lo / step - 1e-9)), int(math.floor(hi / step + 1e-9)) + 1):
                mp = round(n * step, 6)
                t = min(1.0, max(0.0, (mp - m0) / (m1 - m0)))
                x, y = ax + t * (bx - ax), ay + t * (by - ay)
                key = (mp, round(x, 7), round(y, 7))
                if key in seen:
                    continue
                seen.add(key)
                found.append({"mp": mp, "x": x, "y": y,
                              "dx": sign * (bx - ax), "dy": sign * (by - ay)})
    if found and rings:
        inside = points_in_rings([p["x"] for p in found], [p["y"] for p in found], rings)
        found = [p for p, ok in zip(found, inside) if ok]
    return sorted(found, key=lambda p: (p["mp"], p["x"], p["y"]))


def milepost_sign_layout(ax, ay, ux, uy, mp, t):
    """VDOT-style milepost panel geometry (model units), modeled on Vdot Milepost Labeler.py.

    (ax, ay) is the road anchor and (ux, uy) the unit direction of increasing milepost. The
    panel stands left of travel: "MILE", the whole-mile digits stacked vertically, then a
    white divider and the fraction (".5") when the milepost is not whole.
    Returns {"outline", "texts" [(s, cx, cy, h)], "divider", "leader"}.
    """
    whole = int(math.floor(mp + 1e-9))
    frac = mp - whole
    digits = list(str(whole))
    frac_text = ("%.2f" % frac).rstrip("0").lstrip("0") if frac > 1e-6 else ""
    gap, width = t * 0.25, t * 2.6
    mile_h, frac_h = t * 0.55, t * 0.8
    height = t * 0.5 + mile_h + gap + len(digits) * t + (len(digits) - 1) * gap + t * 0.5
    if frac_text:
        height += gap * 2 + frac_h
    nx, ny = -uy, ux
    # Distance from the panel center to its edge along the road normal.
    edge = min(width / 2 / abs(nx) if abs(nx) > 1e-9 else float("inf"),
               height / 2 / abs(ny) if abs(ny) > 1e-9 else float("inf"))
    offset = t * 1.5 + edge
    cx, cy = ax + nx * offset, ay + ny * offset
    left, right, top, bottom = cx - width / 2, cx + width / 2, cy + height / 2, cy - height / 2
    r = min(width * 0.12, t * 0.5)
    outline = []
    for (ox, oy, a0) in ((right - r, top - r, 0), (left + r, top - r, 90),
                         (left + r, bottom + r, 180), (right - r, bottom + r, 270)):
        for k in range(4):
            angle = math.radians(a0 + k * 30)
            outline.append((ox + r * math.cos(angle), oy + r * math.sin(angle)))
    outline.append(outline[0])
    texts, y = [], top - t * 0.5
    texts.append(("MILE", cx, y - mile_h / 2, mile_h))
    y -= mile_h + gap
    for d in digits:
        texts.append((d, cx, y - t / 2, t))
        y -= t + gap
    divider = None
    if frac_text:
        divider = [(left + width * 0.15, y), (right - width * 0.15, y)]
        y -= gap
        texts.append((frac_text, cx, y - frac_h / 2, frac_h))
    leader = [(ax + nx * t * 0.3, ay + ny * t * 0.3), (cx - nx * edge, cy - ny * edge)]
    return {"outline": outline, "texts": texts, "divider": divider, "leader": leader}


def collision_type_label(crash, domains=None):
    """Readable collision type of one crash ("10. Deer" -> "Deer"); "Not reported" when blank."""
    value = (crash.get("attrs") or {}).get("COLLISION_TYPE")
    if value is None or not str(value).strip():
        return "Not reported"
    text = str(value).strip()
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    text = str(((domains or {}).get(crash.get("layer")) or {}).get("COLLISION_TYPE", {}).get(text, text))
    return re.sub(r"^\s*\d+\s*[.\-:]\s*", "", text).strip() or "Not reported"


def collision_type_counts(crashes, domains=None):
    """[(collision type, crashes)] with the most frequent type first."""
    counts = {}
    for crash in crashes:
        label = collision_type_label(crash, domains)
        counts[label] = counts.get(label, 0) + 1
    return sorted(counts.items(), key=lambda item: (-item[1], item[0]))


def normalize_rings(rings):
    result = []
    for ring in rings:
        a = np.asarray(ring, float)
        if a.ndim != 2 or a.shape[1] < 2 or len(a) < 3 or not np.isfinite(a[:, :2]).all():
            raise RuntimeError("County boundary contains an invalid ring.")
        points = a[:, :2].tolist()
        if points[0] != points[-1]:
            points.append(points[0])
        if abs(ring_area(points)) < 1e-15:
            raise RuntimeError("County boundary contains a degenerate ring.")
        result.append(points)
    if not result:
        raise RuntimeError("County boundary has no polygon rings.")
    return result


def ring_area(ring):
    # Translate before summing to avoid cancellation for small geographic rings.
    a = np.asarray(ring, float)[:, :2]
    a = a - a[0]
    return float((a[:-1, 0] * a[1:, 1] - a[1:, 0] * a[:-1, 1]).sum() / 2)


def county_geojson(rings):
    """Classify nested rings; RFC 7946 exteriors are CCW, holes CW."""
    rings = normalize_rings(rings)
    areas = [abs(ring_area(r)) for r in rings]
    parents = []
    for i, ring in enumerate(rings):
        x, y = ring[0]
        containers = [j for j, outer in enumerate(rings) if areas[j] > areas[i] and
                      points_in_rings([x], [y], [outer])[0]]
        parents.append(min(containers, key=lambda j: areas[j]) if containers else None)
    depths = []
    for i in range(len(rings)):
        depth, parent = 0, parents[i]
        while parent is not None:
            depth += 1
            parent = parents[parent]
        depths.append(depth)
    polygons = {}
    for i, ring in enumerate(rings):
        exterior = depths[i] % 2 == 0
        oriented = ring if (ring_area(ring) > 0) == exterior else list(reversed(ring))
        if exterior:
            polygons[i] = [oriented]
    for i, ring in enumerate(rings):
        if depths[i] % 2:
            oriented = ring if ring_area(ring) < 0 else list(reversed(ring))
            polygons[parents[i]].append(oriented)
    coords = list(polygons.values())
    return {"type": "Polygon", "coordinates": coords[0]} if len(coords) == 1 else {
        "type": "MultiPolygon", "coordinates": coords}


def document_key(value, layer, oid):
    if value is None or str(value).strip() in ("", "0"):
        if oid is None:
            raise RuntimeError("Crash has neither DOCUMENT_NBR nor an object ID.")
        return ("OID", layer, str(oid))
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return ("DOC", str(value).strip())


def valid_xy(x, y):
    try:
        return (x is not None and y is not None and math.isfinite(float(x)) and
                math.isfinite(float(y)) and -180 <= float(x) <= 180 and -90 <= float(y) <= 90)
    except (TypeError, ValueError):
        return False


def intersection_aliases(groups, keys):
    """Use VDOT route classes/numbers, not the user's ambiguous road input."""
    aliases, numbered_aliases = set(), set()
    for key in keys:
        numbered, named = set(), set()
        group = groups[key]
        for name in group["common"]:
            match = re.match(r"^([A-Z]{1,4})-0*(\d+)(?:[NESW](?:/[NESW])?)?(?:\s|\(|$)",
                             name.strip().upper())
            if match:
                numbered.add((match[1], str(int(match[2]))))
            else:
                name = re.sub(r"\s*\([^)]*\)\s*$", "", name).strip()
                name = re.sub(r"\s+(?:PR/NP|NP|PR)$", "", name, flags=re.I).strip()
                if name:
                    named.add(name.upper())
        # The LRS key supplies class/number when RTE_COMMON_NM is absent.
        for name in group["names"]:
            match = re.fullmatch(r"R-VA\d{3}([A-Z]{1,4}?)(\d+)(?:NB|SB|EB|WB)?", name.upper())
            if match:
                numbered.add((match[1], str(int(match[2]))))
        named.update(name.strip().upper() for name in group["street"] if name.strip())
        # Prefer numbered membership separately for each selected route.
        if numbered:
            values = {"%s-%s" % pair for pair in numbered}
            aliases.update(values)
            numbered_aliases.update(values)
        elif named:
            aliases.update(named)
        else:
            raise RuntimeError("Selected route %s has no usable VDOT intersection identifiers." % key)
    return sorted(aliases), numbered_aliases


def intersection_matches(description, aliases, numbered):
    for alias in aliases:
        if alias in numbered:
            route_class, number = alias.split("-")
            pattern = r"(?<![A-Z0-9-])%s-0*%s(?:[NESW](?:/[NESW])?)?(?![A-Z0-9/])" % (
                re.escape(route_class), re.escape(number))
        else:
            pattern = r"(?<!\w)%s(?!\w)" % re.escape(alias)
        if re.search(pattern, description, flags=re.I):
            return True
    return False


def street_key(name):
    """Normalize "Rich Valley Rd PR/NP (Washington Cnty)" and "Rich Valley RD" alike."""
    name = re.sub(r"\s*\([^)]*\)\s*$", "", str(name or "")).strip()
    name = re.sub(r"\s+(?:PR/NP|NP|PR)$", "", name, flags=re.I)
    return re.sub(r"\s+", " ", name).strip().upper()


def split_intersection_routes(description, aliases, numbered, own_streets=()):
    """Split a VDOT description into (note, selected routes, connecting routes).

    Every listed road that is not the selected route (by route number or one of
    its own VDOT street names) is a connecting route.
    Example: "Dead End; Benhams Rd PR/NP (Washington Cnty), SC-627E/W (Washington Cnty)"
    with own street "BENHAMS RD" -> ("Dead End", ["Benhams Rd PR/NP (Washington Cnty)"],
    ["SC-627E/W (Washington Cnty)"]).
    """
    text = description.strip()
    note = ""
    if ";" in text:
        note, text = (part.strip() for part in text.rsplit(";", 1))
    parts, depth, current = [], 0, ""
    for char in text:
        depth += {"(": 1, ")": -1}.get(char, 0)
        if char == "," and depth <= 0:
            parts.append(current.strip())
            current = ""
        else:
            current += char
    parts.append(current.strip())
    selected, connecting = [], []
    for part in filter(None, parts):
        own = intersection_matches(part, aliases, numbered) or street_key(part) in own_streets
        (selected if own else connecting).append(part)
    return note, selected, connecting


def chunked(values, size):
    values = list(values)
    return [values[i:i + size] for i in range(0, len(values), size)]


def route_junctions(groups, keys, spatial, mp_range=None):
    """All junction IDs and own street names on the selected route's LRS edges.

    VDOT junction descriptions often omit the route being travelled, so text
    matching alone misses most junctions; edge endpoints do not.  With a
    milepost range, edges are clipped by their LRS M values.
    """
    meta = layer_meta(URL_ROUTE_EDGES)
    require_fields(meta, ("RTE_NM", "FROM_INTERSECTION_ID", "TO_INTERSECTION_ID", "STREET_NM"),
                   "VDOT route edge layer")
    names = sorted({name for key in keys for name in groups[key]["names"] if name})
    extra = dict(spatial, returnM="true") if mp_range else spatial
    junctions, streets, paths, edges = set(), set(), [], 0
    for chunk in chunked(names, 50):
        where = "RTE_NM IN (%s)" % ",".join(map(sql_str, chunk))
        for feature in query_all(URL_ROUTE_EDGES, meta, where,
                                 "RTE_NM,FROM_INTERSECTION_ID,TO_INTERSECTION_ID,STREET_NM",
                                 out_sr=4326, geometry=True, extra=extra):
            attrs = feature["attributes"]
            # Edge geometry covers concurrent sections (e.g. US-58 on I-81)
            # that VDOT_Routes draws only under the master route.
            edge_paths = (feature.get("geometry") or {}).get("paths") or []
            if mp_range:
                edge_paths = clip_paths_to_measures(edge_paths, mp_range[0], mp_range[1])
                if not edge_paths:
                    continue
            edges += 1
            paths += edge_paths
            for field in ("FROM_INTERSECTION_ID", "TO_INTERSECTION_ID"):
                if attrs.get(field) is not None:
                    junctions.add(int(attrs[field]))
            if attrs.get("STREET_NM"):
                streets.add(street_key(attrs["STREET_NM"]))
    return junctions, streets, paths, edges


def distance_to_paths_m(x, y, paths):
    """Local equirectangular distance for QC only; drawing uses the GCS engine."""
    scale = np.array([math.cos(math.radians(y)), 1.0]) * (math.pi * 6371008.8 / 180)
    best = math.inf
    for path in paths:
        points = (np.asarray(path, float)[:, :2] - [x, y]) * scale
        starts, vectors = points[:-1], points[1:] - points[:-1]
        squared = (vectors * vectors).sum(axis=1)
        if not len(squared):
            continue
        t = np.divide(-(starts * vectors).sum(axis=1), squared,
                      out=np.zeros(len(squared)), where=squared > 0)
        closest = starts + np.clip(t, 0, 1)[:, None] * vectors
        best = min(best, float(np.sqrt((closest * closest).sum(axis=1)).min()))
    return best


def load_intersections(groups, keys, rings, ui, mp_range=None):
    ui.set_status("Loading VDOT route intersections...", 12)
    meta = layer_meta(URL_INTERSECTIONS)
    require_fields(meta, ("INTERSECTION_ID", INTERSECTION_DESCRIPTION), "VDOT intersection layer")
    if meta.get("geometryType") != "esriGeometryPoint":
        raise RuntimeError("VDOT intersection layer is no longer a point layer.")
    aliases, numbered = intersection_aliases(groups, keys)
    spatial = {"geometry": json.dumps({"rings": rings, "spatialReference": {"wkid": 4326}}),
               "geometryType": "esriGeometryPolygon", "inSR": 4326,
               "spatialRel": "esriSpatialRelIntersects"}
    own_streets = {street_key(name) for key in keys for name in groups[key]["street"] if street_key(name)}
    junctions, edge_paths = None, []
    try:
        ui.set_status("Finding every junction on the selected route (VDOT LRS edges)...", 12)
        junctions, edge_streets, edge_paths, edge_count = route_junctions(groups, keys, spatial, mp_range)
        own_streets |= edge_streets
        if not junctions:
            raise RuntimeError("no route edges found in the county")
        log("VDOT route edges: %d; junctions on route: %d; route street names: %s" %
            (edge_count, len(junctions), "; ".join(sorted(edge_streets)) or "none"))
    except (RuntimeError, OSError, ValueError, KeyError) as e:
        junctions, edge_paths = None, []
        warn("VDOT route-edge lookup unavailable (%s); using description matching, which can "
             "miss junctions whose VDOT description omits the selected route." % e)
    if junctions is not None:
        method = "route_edges"
        where = "INTERSECTION_ID IN (<%d junction IDs from %s>)" % (len(junctions), URL_ROUTE_EDGES)
        features = []
        for chunk in chunked(sorted(junctions), 400):
            features += query_all(URL_INTERSECTIONS, meta, "INTERSECTION_ID IN (%s)" % ",".join(map(str, chunk)),
                                  "*", out_sr=4326, geometry=True, extra=spatial)
    else:
        method = "description_match"
        # LIKE only narrows the download; token matching below excludes SC-7000
        # and other classes/directions which can share a substring.
        terms = [re.sub(r"-0*(\d+)$", r"-%\1", alias) if alias in numbered else alias for alias in aliases]
        where = "(" + " OR ".join("UPPER(%s) LIKE %s" % (
            INTERSECTION_DESCRIPTION, sql_str("%" + term + "%")) for term in terms) + ")"
        features = query_all(URL_INTERSECTIONS, meta, where, "*", out_sr=4326, geometry=True, extra=spatial)
    paths = [path for key in keys for path in groups[key]["paths"]] + edge_paths
    records, seen = [], set()
    qc = {"candidates": len(features), "description_mismatch": 0, "off_route": 0,
          "invalid_geometry": 0, "missing_description": 0, "duplicates": 0}
    for index, feature in enumerate(features):
        if index % 100 == 0:
            ui.set_status("Checking intersection locations: %d / %d" % (index, len(features)), 13)
        attrs = feature["attributes"]
        description = attrs.get(INTERSECTION_DESCRIPTION)
        if not isinstance(description, str) or not description.strip():
            qc["missing_description"] += 1
            continue
        if method == "description_match" and not intersection_matches(description, aliases, numbered):
            qc["description_mismatch"] += 1
            continue
        geometry = feature.get("geometry") or {}
        x, y = geometry.get("x"), geometry.get("y")
        if not valid_xy(x, y):
            qc["invalid_geometry"] += 1
            continue
        distance = distance_to_paths_m(float(x), float(y), paths)
        if distance > INTERSECTION_TOLERANCE_M:
            qc["off_route"] += 1
            continue
        identity = attrs.get("INTERSECTION_ID")
        if identity is None:
            identity = attrs.get(meta["objectIdField"])
        key = (str(identity), float(x), float(y))
        if key in seen:
            qc["duplicates"] += 1
            continue
        seen.add(key)
        note, selected, connecting = split_intersection_routes(description, aliases, numbered, own_streets)
        records.append({"key": key, "attrs": attrs, "description": description,
                        "note": note, "selected_routes": selected, "connecting_routes": connecting,
                        "x": float(x), "y": float(y), "distance_m": distance})
    if qc["invalid_geometry"] or qc["missing_description"]:
        warn("Intersection records excluded for invalid geometry: %d; missing descriptions: %d." %
             (qc["invalid_geometry"], qc["missing_description"]))
    if not records:
        warn("No VDOT intersections were found on the selected route within %.0f meters." %
             INTERSECTION_TOLERANCE_M)
    log("VDOT intersections (%s): %d mapped; %d candidates; %d beyond %.0f-meter route tolerance; "
        "%d connecting route names." %
        (method, len(records), len(features), qc["off_route"], INTERSECTION_TOLERANCE_M,
         len({name for rec in records for name in rec["connecting_routes"]})))
    return records, {"url": URL_INTERSECTIONS, "description_field": INTERSECTION_DESCRIPTION,
                     "snapshot_lastEditDate": ms_to_date((meta.get("editingInfo") or {}).get("lastEditDate")),
                     "route_aliases": aliases, "route_tolerance_m": INTERSECTION_TOLERANCE_M,
                     "method": method, "route_edges_url": URL_ROUTE_EDGES,
                     "route_street_names": sorted(own_streets),
                     "filter": where, "qc": qc, "count": len(records)}


def intersection_label_lines(record, dgn, h):
    """Return [(text, kind)]: connecting routes first ("connecting", drawn yellow),
    then the selected route and any VDOT note ("route", normal text color)."""
    connecting = record.get("connecting_routes")
    if connecting is None:
        return [(line, "route") for line in dgn.wrap_lines(record["description"], h, h * 26)]
    lines = []
    for name in connecting:
        lines.extend((line, "connecting") for line in dgn.wrap_lines(name, h, h * 26))
    tail = ", ".join(record.get("selected_routes") or [])
    if record.get("note"):
        tail = "%s; %s" % (record["note"], tail) if tail else record["note"]
    if tail:
        lines.extend((line, "route") for line in dgn.wrap_lines(tail, h, h * 26))
    return lines


def plan_intersection_labels(records, points, dgn, radius, h, table_x, crash_points):
    """Reserve measured text boxes away from markers, prior labels and table."""
    padding = h * 0.3
    occupied = [(p.x - radius * 1.5, p.y - radius * 1.5,
                 p.x + radius * 1.5, p.y + radius * 1.5)
                for p in list(points.values()) + list(crash_points.values())]
    layouts = {}
    for record in sorted(records, key=lambda rec: (-points[rec["key"]].y, points[rec["key"]].x)):
        if ACTIVE_UI:
            ACTIVE_UI.check_cancel()
        point = points[record["key"]]
        lines = intersection_label_lines(record, dgn, h)
        sizes = [dgn.measure(line, h) for line, _ in lines]
        width = max(size[0] for size in sizes)
        height = sum(size[1] for size in sizes) + h * 0.5 * (len(lines) - 1)
        right_x = point.x + radius * 2 + h
        left_x = point.x - radius * 2 - h - width
        positions = [right_x, left_x] if right_x + width < table_x - padding else [left_x]
        top = point.y + height / 2
        while True:
            for x in positions:
                bounds = (x, top - height, x + width, top)
                if not any(bounds[0] < box[2] + padding and bounds[2] > box[0] - padding and
                           bounds[1] < box[3] + padding and bounds[3] > box[1] - padding for box in occupied):
                    break
            else:
                top += height + h
                continue
            break
        occupied.append(bounds)
        layouts[record["key"]] = {"lines": lines, "bounds": bounds,
                                  "leader": (bounds[0] if x > point.x else bounds[2],
                                             (bounds[1] + bounds[3]) / 2)}
    return layouts


# ================================================================= MicroStation helpers
class Dgn:
    def __init__(self):
        # Avoid ISessionMgr.ActiveDgnModelRef and GetActiveDgnFile(): their
        # NamedDgnModel/UstnDgnFile return values are not registered in this
        # MSPy build.  The selected viewport exposes a registered DgnModelRef.
        self.viewport = IViewManager.GetActiveViewSet().GetSelectedViewport()
        if self.viewport is None:
            raise RuntimeError("No selected MicroStation viewport is available.")
        self.modelRef = self.viewport.GetViewInfo().GetTargetModelRef()
        if self.modelRef is None:
            raise RuntimeError("The selected viewport has no target DGN model reference.")
        self.model = self.modelRef.GetDgnModel()
        self.file = self.modelRef.GetDgnFile()
        if self.file is None:
            raise RuntimeError("The selected viewport model has no DGN file.")
        if self.modelRef.IsDgnAttachment():
            raise RuntimeError("The selected viewport targets a reference attachment. Select the editable design model.")
        if self.file.IsReadOnly():
            raise RuntimeError("The selected viewport's DGN file is read-only.")
        self.is3d = self.model.Is3d()
        self.gcs = None
        self.src_gcs = {}
        self.reproj_warn = 0
        self.color_cache = {}
        self.color_report = {}
        self.drawn_rgb = {}
        self.crash_item = None
        self.items_attached = 0
        self.item_failures = 0
        self.fill_ok = None
        self.linestyle_warned = set()
        self.created_ids = []
        self.text_rgb = TEXT_RGB
        self.aux_rgb = (170, 170, 170)
        self.marker_radius = None
        self.annotation_height = None
        self.generated_bounds = None
        self.run_level_ids = set()
        self.rollback_allowed = True
        self.saved_new = False
        self.manifest = None
        self.manifest_path = None
        self.stage_dir = None

    # ---- inspection
    def inspect(self):
        info = {}
        try:
            info["file"] = str(self.file.GetFileName())
        except Exception:
            info["file"] = "unknown"
        try:
            info["model"] = str(self.model.GetModelName())
        except Exception:
            info["model"] = "unknown"
        info["is3d"] = bool(self.is3d)
        info["host"] = host_product()
        try:
            mi = self.model.GetModelInfo()
            info["master_units"] = str(mi.GetMasterUnit().GetLabel())
            info["uor_per_meter"] = mi.GetUorPerMeter()
        except Exception as e:
            info["units_error"] = str(e)
        try:
            self.gcs = DgnGCS.FromModel(self.modelRef, True)
        except Exception as e:
            log("GCS lookup error: %s" % e)
            self.gcs = None
        if self.gcs is None or not self.gcs.IsValid():
            info["gcs"] = None
        else:
            try:
                info["gcs"] = "%s | %s" % (self.gcs.GetName(), self.gcs.GetDescription())
            except Exception:
                info["gcs"] = "assigned (name unavailable)"
        try:
            n = self.modelRef.GetReferenceList().GetCount() if hasattr(self.modelRef, "GetReferenceList") else None
            info["references"] = n
        except Exception:
            info["references"] = "n/a"
        return info

    # ---- coordinate transformation (GCS engine; never manual move/scale)
    def _source_gcs(self, epsg):
        src = self.src_gcs.get(epsg)
        if src is None:
            key = SRC_GCS_KEYS.get(epsg)
            if not key:
                raise RuntimeError("No GCS mapping for source EPSG %s" % epsg)
            src = DgnGCS.CreateGCS(key, self.modelRef)
            if src is None or not src.IsValid():
                raise RuntimeError("Could not create source GCS %s" % key)
            self.src_gcs[epsg] = src
        return src

    def gcs_projector(self):
        """WGS84 lon/lat -> DGN GCS cartesian (e.g. Virginia State Plane US feet) plus ESRI .prj text."""
        if self.gcs is None:
            self.inspect()
        gcs = self.gcs
        if gcs is None or not gcs.IsValid():
            raise RuntimeError("The active DGN model has no geographic coordinate system; "
                               "assign a Virginia State Plane GCS before creating shapefiles.")
        src = self._source_gcs(4326)
        result = gcs.GetWellKnownText(enum_member(BaseGCS.WktFlavor, "ewktFlavorESRI", "eWktFlavorESRI"),
                                      False, False, False)
        status, wkt = parse_wkt_result(result)
        if not wkt or (status is not None and not self._ok(status)):
            raise RuntimeError("Could not read the DGN coordinate system as ESRI WKT (status %s; %s)." %
                               (status, str(result)[:300]))

        def project(lon, lat):
            gp = GeoPoint()
            gp.longitude, gp.latitude, gp.elevation = lon, lat, 0.0
            gp2 = GeoPoint()
            s1 = gcs.LatLongFromLatLong(gp2, gp, src)
            out = DPoint3d(0, 0, 0)
            s2 = gcs.CartesianFromLatLong(out, gp2) if self._ok(s1) else s1
            if not self._ok(s2) or not (math.isfinite(out.x) and math.isfinite(out.y)):
                raise RuntimeError("DGN GCS projection failed at (%s, %s): %s / %s" % (lon, lat, s1, s2))
            return out.x, out.y

        def safe(call, default=None):
            try:
                return call()
            except Exception:
                return default
        name = str(safe(gcs.GetName, "") or "")
        epsg = safe(lambda: int(gcs.GetEPSGCode(False)))
        units = str(safe(lambda: gcs.GetUnits(WString()), "") or "")
        match = re.match(r'(?:PROJCS|GEOGCS)\["([^"]+)"', wkt)
        label = "%s%s" % (match.group(1) if match else name, " (EPSG:%d)" % epsg if epsg and epsg > 0 else "")
        return {"project": project, "wkt": wkt, "name": name, "epsg": epsg if epsg and epsg > 0 else None,
                "units": units, "label": label}

    def to_uor(self, lon, lat, epsg):
        src = self._source_gcs(epsg)
        gp = GeoPoint()
        gp.longitude, gp.latitude, gp.elevation = lon, lat, 0.0
        gp2 = GeoPoint()
        s1 = self.gcs.LatLongFromLatLong(gp2, gp, src)
        if not self._ok(s1):
            self.reproj_warn += 1
            raise RuntimeError("GCS transform failed at EPSG:%s (%s, %s): %s" % (epsg, lon, lat, s1))
        uor = DPoint3d(0, 0, 0)
        s2 = self.gcs.UorsFromLatLong(uor, gp2)
        if not self._ok(s1) or not self._ok(s2) or not all(math.isfinite(v) for v in (uor.x, uor.y, uor.z)):
            self.reproj_warn += 1
            raise RuntimeError("GCS transform failed at EPSG:%s (%s, %s): %s / %s" %
                               (epsg, lon, lat, s1, s2))
        uor.z = 0.0
        return uor

    @staticmethod
    def _ok(st):
        if isinstance(st, bool):
            return st
        try:
            return int(st) == 0
        except Exception:
            return str(st).endswith("Success") or str(st).endswith("SUCCESS")

    # ---- levels
    def level(self, name):
        lc = self.file.GetLevelCache()
        lh = lc.GetLevelByName(name)
        if lh.IsValid():
            return lh.GetLevelId(), False
        null_code = globals().get("LEVEL_NULL_CODE", 0xFFFFFFFF)
        null_id = globals().get("LEVEL_NULL_ID", 0xFFFFFFFF)
        elh = lc.CreateLevel(name, null_code, null_id)
        if not elh.IsValid():
            raise RuntimeError("Failed to create level " + name)
        status = lc.Write()
        if status is not None and not self._ok(status):
            raise RuntimeError("Failed to persist level %s: %s" % (name, status))
        lh = lc.GetLevelByName(name)
        if not lh.IsValid():
            raise RuntimeError("Failed to create level " + name)
        return lh.GetLevelId(), True

    def elements_on_levels(self, level_ids):
        refs = []
        for elRef in self.model.GetElementsCollection():
            if elRef.GetLevel() in level_ids:
                refs.append(elRef)
        return refs

    def ref_id(self, ref):
        return str(EditElementHandle(ref, self.model).GetElementId())

    def delete_refs(self, refs):
        n = 0
        for r in refs:
            eeh = EditElementHandle(r, self.model)
            if self._ok(eeh.DeleteFromModel()):
                n += 1
            else:
                raise RuntimeError("Failed to delete element %s; removed %d of %d." %
                                   (eeh.GetElementId(), n, len(refs)))
        return n

    def rollback_new(self, level_ids):
        owned = set(map(str, self.created_ids))
        refs = [r for r in self.elements_on_levels(level_ids) if self.ref_id(r) in owned]
        if refs:
            self.delete_refs(refs)
        log("Rolled back %d newly created elements; previous output was preserved." % len(refs))

    # ---- colors (true RGB, verified by read-back or nearest color-table index)
    def color(self, rgb):
        if rgb in self.color_cache:
            return self.color_cache[rgb]
        val, method = None, None
        try:
            cdef = IntColorDef(rgb[0], rgb[1], rgb[2])
            val, errors = None, []
            # 2026 bindings accept None for book/color names; 2025 documents str.
            for names in ((None, None), ("", "")):
                try:
                    val = DgnColorMap.CreateElementColor(cdef, names[0], names[1], self.file)
                    break
                except Exception as create_error:
                    errors.append(str(create_error))
            if val is None:
                raise RuntimeError("; ".join(errors) or "no color value")
            method = "true color"
            got = self._read_rgb(val)
            if got is None or tuple(got) != tuple(rgb):
                raise RuntimeError("RGB verification returned %s rather than %s." % (got, rgb))
        except Exception as e:
            val = None
            warn("True-color creation failed for %s (%s); using nearest color-table index." % (rgb, e))
        got = tuple(rgb)
        if val is None:
            val, got = self._nearest_index(rgb)
            method = "nearest index %d -> %s" % (val, got)
        self.color_cache[rgb] = val
        self.color_report[rgb] = method
        self.drawn_rgb[tuple(rgb)] = tuple(int(v) for v in got)
        return val

    def _read_rgb(self, elem_color):
        try:
            got = rgb_from_color_info(DgnColorMap.ExtractElementColorInfo(elem_color, self.file))
            if got is not None:
                return got
        except Exception:
            pass
        try:  # legacy out-parameter signature
            cdef = IntColorDef()
            r = DgnColorMap.ExtractElementColorInfo(cdef, None, None, None, None, elem_color, self.file)
            return rgb_from_color_info(r, cdef)
        except Exception:
            return None

    def _nearest_index(self, rgb):
        cmap = DgnColorMap.GetForFile(self.file)
        best, bi, bc = 1e18, 0, None
        for i in range(256):
            try:
                c = cmap.GetColor(i)
                c = c.m_rgb if hasattr(c, "m_rgb") else c
                cc = (c.red, c.green, c.blue)
            except Exception:
                continue
            d = sum((a - b) ** 2 for a, b in zip(cc, rgb))
            if d < best:
                best, bi, bc = d, i, cc
        if bc is None:
            raise RuntimeError("No readable colors in the DGN color table.")
        return bi, bc

    # ---- element creation
    def crash_item_type(self):
        """(library, ItemType) for VA_Crash_Map:Crash, created once; None if unavailable.

        The ItemType is owned by its library object, so the pair is always kept together
        (a lone ItemType dangles once the library is garbage collected).
        """
        if self.__dict__.get("crash_item") is None:
            self.crash_item = False
            try:
                types_ = {k: enum_member(CustomProperty.Type1, e) for k, e in
                          (("string", "eString"), ("integer", "eInteger"), ("double", "eDouble"))}
                lib = ItemTypeLibrary.FindByName(CRASH_ITEM_LIBRARY, self.file)
                if lib is None:
                    lib = ItemTypeLibrary(CRASH_ITEM_LIBRARY, self.file, False)
                it = lib.GetItemTypeByName(CRASH_ITEM_TYPE)
                if it is None:
                    it = lib.AddItemType(CRASH_ITEM_TYPE, False)
                    for name, kind, _ in CRASH_ITEM_PROPERTIES:
                        it.AddProperty(name, False).SetType(types_[kind])
                    if not lib.Write():
                        raise RuntimeError("ItemTypeLibrary.Write failed")
                    lib = ItemTypeLibrary.FindByName(CRASH_ITEM_LIBRARY, self.file)
                    it = lib.GetItemTypeByName(CRASH_ITEM_TYPE) if lib is not None else None
                if it is None:
                    raise RuntimeError("Item Type could not be created")
                missing = [n for n, _, _ in CRASH_ITEM_PROPERTIES if it.GetPropertyByName(n) is None]
                if missing:
                    raise RuntimeError("existing %s:%s Item Type lacks %s; rename or delete it in the "
                                       "Item Types dialog" % (CRASH_ITEM_LIBRARY, CRASH_ITEM_TYPE,
                                                              ", ".join(missing[:5])))
                self.crash_item = (lib, it)
                log("Crash Item Type: %s:%s" % (CRASH_ITEM_LIBRARY, CRASH_ITEM_TYPE))
            except Exception as e:
                warn("Crash Item Type unavailable; markers drawn without crash properties: %s" % e)
        return self.crash_item or None

    def _attach_item(self, eeh, values):
        """Schedule the crash item on a NEW element so AddToModel writes it with the element."""
        pair = self.crash_item_type()
        if pair is None:
            return None
        lib, it = pair
        try:
            host = CustomItemHost(eeh, True)
            inst = host.ApplyCustomItem(it)
            if inst is None:
                raise RuntimeError("ApplyCustomItem returned None")
            kinds = {n: k for n, k, _ in CRASH_ITEM_PROPERTIES}
            for name, v in values.items():
                kind = kinds.get(name)
                if kind is None or v is None:
                    continue
                if kind == "string":
                    ec = ECValue(str(v))
                else:
                    ec = ECValue()
                    if kind == "integer":
                        ec.SetInteger(int(v))
                    else:
                        ec.SetDouble(float(v))
                inst.SetValue(name, ec)
            status = inst.ScheduleWriteChanges(eeh)
            if not self._ok(status):
                raise RuntimeError("ScheduleWriteChanges returned %s" % status)
            self.items_attached += 1
            return (lib, host, inst)
        except Exception as e:
            self.item_failures += 1
            if self.item_failures == 1:
                warn("Crash Item Type could not be attached to a marker: %s" % e)
            return None

    def _finish(self, eeh, level_id, rgb, weight=0, style=0, fill=False, item=None):
        if ACTIVE_UI:
            ACTIVE_UI.check_cancel()
        col = self.color(rgb)
        st = ElementPropertiesSetter()
        st.SetLevel(level_id)
        st.SetColor(col)
        st.SetWeight(weight)
        try:
            st.SetLinestyle(style, None)
        except Exception as e:
            if style not in self.linestyle_warned:
                warn("Requested linestyle %s could not be applied: %s" % (style, e))
                self.linestyle_warned.add(style)
        status = st.Apply(eeh)
        if status is not None and not self._ok(status):
            raise RuntimeError("Element property application failed: %s" % status)
        if fill:
            try:
                result = eeh.GetHandler().AddSolidFill(eeh, col, True)
                if result is not None and not self._ok(result):
                    raise RuntimeError("AddSolidFill returned %s" % result)
                self.fill_ok = True if self.fill_ok is None else self.fill_ok
            except Exception as e:
                self.fill_ok = False
                raise RuntimeError("Solid marker fill could not be applied: %s" % e) from e
        keep_alive = self._attach_item(eeh, item) if item is not None else None
        if not self._ok(eeh.AddToModel()):
            raise RuntimeError("AddToModel failed")
        del keep_alive
        eid = eeh.GetElementId()
        self.created_ids.append(eid)
        return eid

    def linestring(self, pts, level_id, rgb, weight, style=0):
        ids = []
        step = 4900
        i = 0
        while i < len(pts) - 1:
            chunk = pts[i:i + step + 1]
            arr = DPoint3dArray()
            for p in chunk:
                arr.append(p)
            eeh = EditElementHandle()
            status = LineStringHandler.CreateLineStringElement(eeh, None, arr, self.is3d, self.modelRef)
            if not self._ok(status):
                raise RuntimeError("Line string creation failed: %s" % status)
            ids.append(self._finish(eeh, level_id, rgb, weight, style))
            i += step
        return ids

    def circle(self, center, radius, level_id, rgb, weight=1, fill=True, item=None):
        eeh = EditElementHandle()
        ell = DEllipse3d.FromCenterRadiusXY(center, radius)
        if not self._ok(EllipseHandler.CreateEllipseElement(eeh, None, ell, self.is3d, self.modelRef)):
            raise RuntimeError("Ellipse creation failed")
        return self._finish(eeh, level_id, rgb, weight, 0, fill, item)

    def textblock(self, s, h):
        font = None
        for fn in ("GetDefaultTrueTypeFont", "GetLastResortTrueTypeFont"):
            try:
                font = getattr(DgnFontManager, fn)()
                if font is not None:
                    break
            except Exception:
                pass
        if font is None:
            raise RuntimeError("No TrueType font is available for crash-map text.")
        # Text properties and TextBlock require DgnModel, not DgnModelRef.
        run = RunProperties.Create(font, DPoint2d(h, h), self.model)
        tb = TextBlock(TextBlockProperties.Create(self.model), ParagraphProperties.Create(self.model),
                       run, self.model)
        tb.AppendText(s)
        return tb

    @staticmethod
    def tb_range(tb):
        # Nominal bounds are local; this script creates unrotated XY text.
        r = tb.GetNominalRange()
        origin = tb.GetUserOrigin()
        return (r.low.x + origin.x, r.low.y + origin.y,
                r.high.x + origin.x, r.high.y + origin.y)

    def text(self, s, x_left, y_top, h, level_id, rgb=None):
        """Place text so its *measured* bounds start at (x_left, y_top). Returns bounds."""
        tb = self.textblock(s, h)
        tb.SetUserOrigin(DPoint3d(x_left, y_top, 0))
        lx, ly, hx, hy = self.tb_range(tb)
        tb.SetUserOrigin(DPoint3d(x_left - (lx - x_left), y_top - (hy - y_top), 0))
        lx, ly, hx, hy = self.tb_range(tb)
        eeh = EditElementHandle()
        res = TextHandlerBase.CreateElement(eeh, None, tb)
        if "Success" not in str(res) and not self._ok(res):
            raise RuntimeError("Text creation failed: %s" % res)
        self._finish(eeh, level_id, self.text_rgb if rgb is None else rgb)
        return lx, ly, hx, hy

    def measure(self, s, h):
        lx, ly, hx, hy = self.tb_range(self.textblock(s, h))
        return hx - lx, hy - ly

    def wrap_lines(self, text, h, max_width):
        lines, current = [], ""
        for word in text.split():
            candidate = (current + " " + word).strip()
            if current and self.measure(candidate, h)[0] > max_width:
                lines.append(current)
                current = word
            else:
                current = candidate
            while current and self.measure(current, h)[0] > max_width:
                cut = len(current) - 1
                while cut > 1 and self.measure(current[:cut], h)[0] > max_width:
                    cut -= 1
                lines.append(current[:cut])
                current = current[cut:]
        if current:
            lines.append(current)
        return lines

    def wrapped_text(self, text, x, y, h, level_id, max_width, rgb=None):
        lines = self.wrap_lines(text, h, max_width)
        for line in lines:
            bounds = self.text(line, x, y, h, level_id, rgb)
            y = bounds[1] - h * 0.5
        return y, len(lines)

    def marker(self, center, radius, level_id, rgb, item=None):
        return self.circle(center, radius, level_id, rgb, 1, True, item=item)

    def shape(self, pts, level_id, rgb, fill=True, weight=1):
        """Closed (optionally solid-filled) shape through model points, e.g. a milepost panel."""
        arr = DPoint3dArray()
        for p in pts:
            arr.append(p)
        eeh = EditElementHandle()
        status = ShapeHandler.CreateShapeElement(eeh, None, arr, self.is3d, self.modelRef)
        if not self._ok(status):
            raise RuntimeError("Shape creation failed: %s" % status)
        return self._finish(eeh, level_id, rgb, weight, 0, fill)

    def polygon(self, center, radius, level_id, rgb, sides=3, start=math.pi / 2):
        """Filled regular polygon: 3 sides = intersection triangle, 4 = milepost diamond."""
        points = DPoint3dArray()
        for i in list(range(sides)) + [0]:
            angle = start + 2 * math.pi * i / sides
            points.append(DPoint3d(center.x + radius * math.cos(angle),
                                  center.y + radius * math.sin(angle), 0))
        eeh = EditElementHandle()
        status = ShapeHandler.CreateShapeElement(eeh, None, points, self.is3d, self.modelRef)
        if not self._ok(status):
            raise RuntimeError("Symbol creation failed: %s" % status)
        return self._finish(eeh, level_id, rgb, weight=1, fill=True)

    def triangle(self, center, radius, level_id, rgb):
        points = DPoint3dArray()
        for i in (0, 1, 2, 0):
            angle = math.pi / 2 + 2 * math.pi * i / 3
            points.append(DPoint3d(center.x + radius * math.cos(angle),
                                  center.y + radius * math.sin(angle), 0))
        eeh = EditElementHandle()
        status = ShapeHandler.CreateShapeElement(eeh, None, points, self.is3d, self.modelRef)
        if not self._ok(status):
            raise RuntimeError("Intersection triangle creation failed: %s" % status)
        return self._finish(eeh, level_id, rgb, weight=1, fill=True)

    def fit_focus(self):
        """Fit XY map bounds using APIs demonstrated in Bentley's ViewInfo sample."""
        index = self.viewport.GetViewNumber()
        group = self.file.GetViewGroups().GetActive()
        if group is None:
            raise RuntimeError("No active view group is available for map fitting.")
        view = group.GetViewInfo(index)
        if view is None:
            raise RuntimeError("The selected view's configuration is unavailable.")
        old_delta = view.GetDelta()
        if not all(math.isfinite(v) and v > 0 for v in (abs(old_delta.x), abs(old_delta.y))):
            raise RuntimeError("The selected view has invalid extents.")
        aspect = abs(old_delta.x / old_delta.y)
        xmin, ymin, xmax, ymax = self.generated_bounds
        width, height = max(xmax - xmin, self.marker_radius * 10), max(ymax - ymin, self.annotation_height * 4)
        width, height = max(width, height * aspect) * 1.08, max(height, width / aspect) * 1.08
        center_x, center_y = (xmin + xmax) / 2, (ymin + ymax) / 2
        origin = DPoint3d(center_x - width / 2, center_y - height / 2, 0)
        delta = DPoint3d(width, height, old_delta.z)
        rotation = RotMatrix()
        status = ViewInfo.GetStandardViewByName(rotation, StandardView.eTop, "Top")
        if status is not None and not self._ok(status):
            raise RuntimeError("Could not resolve the top-view rotation: %s" % status)
        view.SetGeometry(origin, delta, rotation)
        status = group.SetViewInfo(view, index)
        if status is not None and not self._ok(status):
            raise RuntimeError("Could not update the selected view: %s" % status)
        group.SynchViewDisplay(index, False, False, False)
        update = IndexedViewSet.FullUpdateInfo()
        update.SetStartEndMsg(True)
        IViewManager.GetActiveViewSet().UpdateView(self.viewport, DgnDrawMode.eDRAW_MODE_Normal,
                                                 DrawPurpose.eUpdate, update)
        return "Selected view %d fitted to roadway/crashes and annotations (top view)." % (index + 1)


# ================================================================= crash Item Type
# Attached to each crash marker circle so crash data appears in MicroStation /
# OpenRoads Properties, Explorer > Items and item-type reports.
CRASH_ITEM_LIBRARY = "VA_Crash_Map"
CRASH_ITEM_TYPE = "Crash"
CRASH_ITEM_PROPERTIES = [   # (property, type, VDOT source field or None when computed)
    ("DocumentNumber", "string", "DOCUMENT_NBR"),
    ("CrashDate", "string", "CRASH_DT"),
    ("CrashTime", "string", "CRASH_MILITARY_TM"),
    ("CrashYear", "integer", "CRASH_YEAR"),
    ("Severity", "string", None),
    ("SeverityDescription", "string", None),
    ("CollisionType", "string", "COLLISION_TYPE"),
    ("Killed", "integer", "K_PEOPLE"),
    ("SeriousInjuries", "integer", "A_PEOPLE"),
    ("MinorInjuries", "integer", "B_PEOPLE"),
    ("PossibleInjuries", "integer", "C_PEOPLE"),
    ("PersonsInjured", "integer", "PERSONS_INJURED"),
    ("PedestriansKilled", "integer", "PEDESTRIANS_KILLED"),
    ("PedestriansInjured", "integer", "PEDESTRIANS_INJURED"),
    ("VehicleCount", "integer", "VEH_COUNT"),
    ("WeatherCondition", "string", "WEATHER_CONDITION"),
    ("LightCondition", "string", "LIGHT_CONDITION"),
    ("SurfaceCondition", "string", "ROADWAY_SURFACE_COND"),
    ("RelationToRoadway", "string", "RELATION_TO_ROADWAY"),
    ("IntersectionType", "string", "INTERSECTION_TYPE"),
    ("FirstHarmfulEvent", "string", "FIRST_HARMFUL_EVENT"),
    ("WorkZone", "string", "WORK_ZONE_RELATED"),
    ("Alcohol", "string", "ALCOHOL_NOTALCOHOL"),
    ("Speed", "string", "SPEED_NOTSPEED"),
    ("Distracted", "string", "DISTRACTED_NOTDISTRACTED"),
    ("Pedestrian", "string", "PED_NONPED"),
    ("Bicycle", "string", "BIKE_NONBIKE"),
    ("Route", "string", "RTE_NM"),
    ("StreetName", "string", "ROUTE_OR_STREET_NM"),
    ("Milepost", "double", "RNS_MP"),
    ("Latitude", "double", None),
    ("Longitude", "double", None),
    ("CrashesAtLocation", "integer", None),
    ("LocationSeverityCounts", "string", None),
    ("DocumentNumbers", "string", None),
    ("SourceLayer", "string", None),
]


def coded_domains(meta):
    """{field: {code: description}} for every coded-value domain in a layer."""
    out = {}
    for name, f in (meta.get("_fields") or {}).items():
        values = (f.get("domain") or {}).get("codedValues") if isinstance(f, dict) else None
        if values:
            out[name] = {str(cv["code"]).strip(): str(cv["name"]) for cv in values}
    return out


def crash_item_values(records, rep, domains=None):
    """Item Type values for one marker: the drawn (highest-severity) crash plus location totals."""
    a = rep.get("attrs") or {}
    dom = (domains or {}).get(rep.get("layer")) or {}
    out = {}
    for prop, kind, field in CRASH_ITEM_PROPERTIES:
        if field is None:
            continue
        v = a.get(field)
        if v is None or (isinstance(v, str) and not v.strip()):
            continue
        try:
            if field == "CRASH_DT" and isinstance(v, (int, float)):
                v = datetime.datetime.fromtimestamp(v / 1000.0, datetime.timezone.utc).date().isoformat()
            elif field == "CRASH_MILITARY_TM":
                t = int(float(v))
                v = "%02d:%02d" % (t // 100, t % 100) if 0 <= t < 2400 and t % 100 < 60 else str(v)
            elif kind == "integer":
                v = int(float(v))
            elif kind == "double":
                v = float(v)
                if not math.isfinite(v):
                    continue
            else:
                v = str(v).strip()
                v = dom.get(field, {}).get(v, v)
        except (TypeError, ValueError, OverflowError, OSError):
            v = str(v)
            if kind != "string":
                continue
        out[prop] = v
    out["Severity"] = rep.get("sev") or "U"
    if rep.get("sev_label"):
        out["SeverityDescription"] = str(rep["sev_label"])
    lat, lon = rep.get("y"), rep.get("x")
    if rep.get("epsg", 4326) == 4326 and lat is not None and lon is not None:
        out["Latitude"], out["Longitude"] = float(lat), float(lon)
    counts = {}
    for r in records:
        counts[r.get("sev") or "U"] = counts.get(r.get("sev") or "U", 0) + 1
    out["CrashesAtLocation"] = len(records)
    out["LocationSeverityCounts"] = ", ".join("%s:%d" % (k, counts[k]) for k in "KABCOU" if k in counts)
    docs = [str(r["attrs"].get("DOCUMENT_NBR")) for r in records
            if (r.get("attrs") or {}).get("DOCUMENT_NBR") not in (None, "")]
    out["DocumentNumbers"] = ", ".join(docs)[:1000]
    out["SourceLayer"] = str(rep.get("layer") or "")
    return out


# ================================================================= severity
def build_sev_decoder(meta):
    f = meta["_fields"].get("CRASH_SEVERITY", {})
    dom = {}
    if f.get("domain") and f["domain"].get("codedValues"):
        dom = {str(cv["code"]).strip(): cv["name"] for cv in f["domain"]["codedValues"]}

    def decode(v):
        if v is None:
            return "U", None
        raw = str(v).strip()
        label = dom.get(raw, raw)
        s = label.upper().replace(" ", "")
        if raw.upper() in ("K", "A", "B", "C", "O"):
            return raw.upper(), label
        if s.startswith("PDO") or s.startswith("O.") or s.startswith("PROPERTYDAMAGE"):
            return "O", label
        for k in ("K", "A", "B", "C"):
            if s.startswith(k + "."):
                return k, label
        descriptive = {
            "FATAL": "K", "FATALCRASH": "K", "FATALINJURY": "K",
            "SEVEREINJURY": "A", "SERIOUSINJURY": "A", "SUSPECTEDSERIOUSINJURY": "A",
            "VISIBLEINJURY": "B", "MINORINJURY": "B", "SUSPECTEDMINORINJURY": "B",
            "NONVISIBLEINJURY": "C", "POSSIBLEINJURY": "C",
            "PROPERTYDAMAGEONLY": "O", "NOAPPARENTINJURY": "O"}
        if s in descriptive:
            return descriptive[s], label
        return "U", label

    return decode, dom


def manifest_paths(root):
    for entry in os.scandir(root):
        if entry.is_file() and entry.name.startswith("manifest_") and entry.name.endswith(".json"):
            yield entry.path
        elif entry.is_dir() and entry.name.startswith("run_"):
            for child in os.scandir(entry.path):
                if child.is_file() and child.name.startswith("manifest_") and child.name.endswith(".json"):
                    yield child.path


def previous_ids(root, dgn_path, model_name):
    owned = set()
    for path in manifest_paths(root):
        try:
            with open(path, encoding="utf-8") as fh:
                manifest = json.load(fh)
        except (OSError, ValueError) as e:
            warn("Cannot read ownership manifest %s; its elements will not be replaced: %s" % (path, e))
            continue
        if (manifest.get("generator") == "VA_Crash_Map_MicroStation_v2" and
                os.path.normcase(os.path.abspath(str(manifest.get("dgn", "")))) == os.path.normcase(dgn_path) and
                manifest.get("model") == model_name and manifest.get("status") != "rolled_back"):
            owned.update(str(v) for v in manifest.get("element_ids", []))
    return owned


def atomic_json(path, obj):
    pending = path + ".pending"
    try:
        with open(pending, "w", encoding="utf-8") as fh:
            json.dump(obj, fh, indent=2, default=str, allow_nan=False)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(pending, path)
    finally:
        if os.path.isfile(pending):
            os.remove(pending)


def publish_directory(staged, target):
    # Windows indexers can briefly hold a directory after export files close.
    for attempt in range(5):
        try:
            os.rename(staged, target)
            return
        except PermissionError as e:
            if getattr(e, "winerror", None) not in (5, 32, 33) or attempt == 4:
                raise
            time.sleep(0.1 * (attempt + 1))


# ============================================================ shapefile export
WGS84_PRJ = ('GEOGCS["GCS_WGS_1984",DATUM["D_WGS_1984",SPHEROID["WGS_1984",6378137.0,298.257223563]],'
             'PRIMEM["Greenwich",0.0],UNIT["Degree",0.0174532925199433]]')
SHAPEFILE_DIR = "shapefiles"
LAYER_FILE_ALL = "crash_map_layers.lyrx"


def severity_palette(light):
    palette = dict(SEV_RGB)
    if light:
        palette.update({"B": (145, 110, 0), "O": (85, 85, 85), "C": (20, 75, 180)})
    return palette


def single_crash_rgb(light):
    return (0, 100, 140) if light else SINGLE_RGB


def road_map_rgb(light):
    return (0, 110, 85) if light else (40, 190, 150)


def intersection_map_rgb(light):
    return (0, 100, 130) if light else (0, 230, 220)


def rgb_hex(rgb):
    return "#%02X%02X%02X" % tuple(int(v) for v in rgb)


def map_color_props(rgb, name):
    """Drawing color as shapefile-friendly attributes (MAP_R/G/B, MAP_HEX)."""
    r, g, b = (int(v) for v in rgb)
    return {"_MAP_COLOR": name, "_MAP_R": r, "_MAP_G": g, "_MAP_B": b, "_MAP_HEX": rgb_hex(rgb)}


SEV_DRAW_ORDER = {s: i for i, s in enumerate(["O", "U", "C", "B", "A", "K"])}   # severe drawn last (on top)


def assign_map_colors(features, manifest):
    """Older runs lack MAP_* fields: rebuild the drawn color (highest severity at each location)."""
    appearance = (manifest or {}).get("appearance") or {}
    light = appearance.get("theme") == "Light / print"
    colorized = (manifest or {}).get("colorized", True)
    palette = severity_palette(light)
    locations = {}
    for feature in features:
        geometry = feature.get("geometry") or {}
        props = feature.setdefault("properties", {})
        if geometry.get("type") == "Point" and props.get("_SEV_NORM") in palette:
            locations.setdefault(tuple(geometry["coordinates"][:2]), []).append(props)
    for group in locations.values():
        sev = max((p["_SEV_NORM"] for p in group), key=SEV_DRAW_ORDER.get)
        rgb = palette[sev] if colorized else single_crash_rgb(light)
        for props in group:
            props.update(map_color_props(rgb, SEV_COLOR_NAME[sev] if colorized else "Single color"),
                         _MAP_SEV=sev, _MAP_LABEL="%s - %s" % (sev, SEV_LABEL[sev]))


def project_geometry(geometry, project):
    """Apply a (lon, lat) -> (x, y) projector to every GeoJSON vertex."""
    if not geometry or project is None:
        return geometry

    def walk(coords):
        if coords and isinstance(coords[0], (int, float)) and not isinstance(coords[0], bool):
            return list(project(float(coords[0]), float(coords[1])))
        return [walk(item) for item in coords]
    try:
        return dict(geometry, coordinates=walk(geometry.get("coordinates") or []))
    except (TypeError, IndexError, ValueError):
        return None   # malformed source geometry becomes a null shape, never an unprojected one


# ---- ArcGIS Pro layer files (CIM JSON) reproducing the DGN symbology
def cim_color(rgb):
    return {"type": "CIMRGBColor", "values": [int(rgb[0]), int(rgb[1]), int(rgb[2]), 100]}


def cim_stroke(rgb, width, dashed=False):
    stroke = {"type": "CIMSolidStroke", "enable": True, "capStyle": "Butt" if dashed else "Round",
              "joinStyle": "Round", "lineStyle3D": "Strip", "miterLimit": 10, "width": width,
              "color": cim_color(rgb)}
    if dashed:
        stroke["effects"] = [{"type": "CIMGeometricEffectDashes", "dashTemplate": [6, 3],
                              "lineDashEnding": "NoConstraint", "offsetAlongLine": 0}]
    return stroke


def cim_marker(rgb, shape="circle", size=8):
    if shape == "triangle":
        ring = [[0.0, 5.0], [-4.33, -2.5], [4.33, -2.5]]
    else:
        ring = [[round(5 * math.cos(2 * math.pi * i / 36), 4), round(5 * math.sin(2 * math.pi * i / 36), 4)]
                for i in range(36)]
    ring = ring[::-1]                 # counter-clockwise source -> clockwise Esri exterior ring
    ring.append(ring[0])
    return {"type": "CIMPointSymbol", "haloSize": 1, "scaleX": 1, "angleAlignment": "Display",
            "symbolLayers": [{
                "type": "CIMVectorMarker", "enable": True, "anchorPointUnits": "Relative",
                "dominantSizeAxis3D": "Z", "size": size, "billboardMode3D": "FaceNearPlane",
                "frame": {"xmin": -5, "ymin": -5, "xmax": 5, "ymax": 5},
                "markerGraphics": [{"type": "CIMMarkerGraphic", "geometry": {"rings": [ring]},
                                    "symbol": {"type": "CIMPolygonSymbol", "symbolLayers": [
                                        {"type": "CIMSolidFill", "enable": True, "color": cim_color(rgb)}]}}],
                "scaleSymbolsProportionally": True, "respectFrame": True}]}


def cim_ref(symbol):
    return {"type": "CIMSymbolReference", "symbol": symbol}


def layer_style(kind, features, fields):
    """CIM renderer matching the drawing for a crash-map layer, from its MAP_* attributes."""
    def first_rgb(default):
        for feature in features:
            p = feature.get("properties") or {}
            if all(isinstance(p.get(k), int) for k in ("_MAP_R", "_MAP_G", "_MAP_B")):
                return p["_MAP_R"], p["_MAP_G"], p["_MAP_B"]
        return default

    def simple(symbol, label):
        return {"type": "CIMSimpleRenderer", "patch": "Default", "symbol": cim_ref(symbol), "label": label}
    if kind == "crashes":
        classes = {}
        for feature in features:
            p = feature.get("properties") or {}
            if p.get("_MAP_SEV") in SEV_RGB and isinstance(p.get("_MAP_R"), int):
                classes.setdefault(p["_MAP_SEV"], (p["_MAP_R"], p["_MAP_G"], p["_MAP_B"]))
        field = fields.get("_MAP_SEV")
        if not classes or not field:
            return simple(cim_marker(SINGLE_RGB), "Crash"), None
        order = sorted(classes, key=SEV_DRAW_ORDER.get, reverse=True)
        return {
            "type": "CIMUniqueValueRenderer", "fields": [field], "useDefaultSymbol": False,
            "defaultLabel": "<all other values>", "defaultSymbolPatch": "Default",
            "defaultSymbol": cim_ref(cim_marker((150, 150, 150))), "polygonSymbolColorTarget": "Fill",
            "groups": [{"type": "CIMUniqueValueGroup", "heading": "Crash severity (map color)", "classes": [
                {"type": "CIMUniqueValueClass", "label": "%s - %s" % (s, SEV_LABEL[s]), "patch": "Default",
                 "symbol": cim_ref(cim_marker(classes[s])), "visible": True,
                 "values": [{"type": "CIMUniqueValue", "fieldValues": [s]}]} for s in order]}],
        }, field
    if kind == "intersections":
        return simple(cim_marker(first_rgb(intersection_map_rgb(False)), "triangle", 10), "VDOT intersection"), None
    if kind == "road":
        return simple({"type": "CIMLineSymbol", "symbolLayers": [cim_stroke(first_rgb(road_map_rgb(False)), 3)]},
                      "Selected route"), None
    return simple({"type": "CIMPolygonSymbol", "symbolLayers": [cim_stroke(first_rgb(COUNTY_RGB), 1.5, True)]},
                  "County boundary"), None


def cim_layer(name, folder, dataset, renderer, display_field):
    uri = "CIMPATH=crash_map/%s.json" % re.sub(r"[^a-z0-9_]", "_", dataset.lower())
    return uri, {
        "type": "CIMFeatureLayer", "name": name, "uRI": uri, "useSourceMetadata": True, "expanded": True,
        "layerType": "Operational", "showLegends": True, "visibility": True, "displayCacheType": "Permanent",
        "maxDisplayCacheAge": 5, "showPopups": True, "serviceLayerID": -1, "refreshRate": -1,
        "refreshRateUnit": "esriTimeUnitsSeconds", "autoGenerateFeatureTemplates": True,
        "featureTable": {
            "type": "CIMFeatureTable", "editable": True, "displayField": display_field or "",
            "dataConnection": {"type": "CIMStandardDataConnection", "workspaceFactory": "Shapefile",
                               "workspaceConnectionString": "DATABASE=" + folder,
                               "dataset": dataset + ".shp", "datasetType": "esriDTFeatureClass"},
            "studyAreaSpatialRel": "esriSpatialRelUndefined", "searchOrder": "esriSearchOrderSpatial"},
        "htmlPopupEnabled": True, "selectable": True, "featureCacheType": "Session",
        "renderer": renderer, "scaleSymbols": True, "snappable": True}


def cim_document(layers):
    return {"type": "CIMLayerDocument", "version": "2.9.0", "build": 32739,
            "layers": [uri for uri, _ in layers], "layerDefinitions": [d for _, d in layers]}


LAYER_KINDS = (("intersections", "VDOT intersections"), ("crashes", "Crashes"),
               ("road", "Selected route"), ("county", "County boundary"))   # top-to-bottom draw order


def layer_kind(base):
    return next((kind for kind, _ in LAYER_KINDS if base.lower().startswith(kind + "_")), None)


def run_manifest(run_dir):
    paths = sorted((os.path.join(run_dir, n) for n in os.listdir(run_dir)
                    if n.startswith("manifest_") and n.endswith(".json")), key=os.path.getmtime)
    for path in reversed(paths):
        try:
            with open(path, encoding="utf-8") as fh:
                return json.load(fh)
        except (OSError, ValueError):
            continue
    return {}


def shp_parts(geometry):
    """(ESRI shape type, parts) for GeoJSON; (None, []) for empty/invalid geometry."""
    if not geometry:
        return None, []
    kind, coords = geometry.get("type"), geometry.get("coordinates")

    def pts(seq):
        out = [(float(c[0]), float(c[1])) for c in seq or []]
        if not all(math.isfinite(v) for p in out for v in p):
            raise ValueError("non-finite coordinate")
        return out
    try:
        if kind == "Point":
            parts, shape = [pts([coords])], 1
        elif kind == "MultiPoint":
            parts, shape = [pts(coords)], 8
        elif kind in ("LineString", "MultiLineString"):
            lines = [coords] if kind == "LineString" else coords
            parts, shape = [p for p in map(pts, lines) if len(p) >= 2], 3
        elif kind in ("Polygon", "MultiPolygon"):
            polygons = [coords] if kind == "Polygon" else coords
            parts, shape = [], 5
            for polygon in polygons:
                for index, ring in enumerate(map(pts, polygon)):
                    if len(ring) < 3:
                        continue
                    if ring[0] != ring[-1]:
                        ring.append(ring[0])
                    # Shapefile exteriors are clockwise and holes counter-clockwise.
                    if (ring_area(ring) < 0) != (index == 0):
                        ring.reverse()
                    parts.append(ring)
        else:
            raise ValueError("Unsupported GeoJSON geometry for shapefile: %s" % kind)
    except (TypeError, IndexError, ValueError) as e:
        if str(e).startswith("Unsupported"):
            raise
        return None, []
    parts = [p for p in parts if p]
    return (shape, parts) if parts else (None, [])


def shp_record(shape, parts):
    if shape is None:
        return struct.pack("<i", 0)
    if shape == 1:
        return struct.pack("<idd", 1, parts[0][0][0], parts[0][0][1])
    points = [p for part in parts for p in part]
    xs, ys = [p[0] for p in points], [p[1] for p in points]
    head = struct.pack("<i4d", shape, min(xs), min(ys), max(xs), max(ys))
    coords = struct.pack("<%dd" % (2 * len(points)), *[v for p in points for v in p])
    if shape == 8:
        return head + struct.pack("<i", len(points)) + coords
    starts, n = [], 0
    for part in parts:
        starts.append(n)
        n += len(part)
    return head + struct.pack("<2i", len(parts), len(points)) + struct.pack("<%di" % len(parts), *starts) + coords


def dbf_value(value):
    if isinstance(value, (list, tuple, set)):
        return "; ".join("" if v is None else str(v) for v in value)
    if isinstance(value, dict):
        return json.dumps(value, sort_keys=True, default=str)
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return value


def dbf_fields(rows):
    """Infer dBase fields; names are 10-character, letter-first and unique."""
    keys = []
    for row in rows:
        keys += [k for k in row if k not in keys]
    fields, used = [], set()
    for key in keys:
        base = re.sub(r"[^A-Za-z0-9_]", "_", str(key)).strip("_").upper() or "FIELD"
        if not base[0].isalpha():
            base = "F_" + base
        name, n = base[:10], 1
        while name in used:
            suffix = str(n)
            name, n = base[:10 - len(suffix)] + suffix, n + 1
        used.add(name)
        values = [row.get(key) for row in rows if row.get(key) is not None]
        if values and all(isinstance(v, bool) for v in values):
            spec = ("L", 1, 0)
        elif values and all(isinstance(v, int) and not isinstance(v, bool) for v in values) and \
                max(len(str(v)) for v in values) <= 18:
            spec = ("N", max(len(str(v)) for v in values), 0)
        elif values and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values):
            dec = min(10, max(len(repr(float(v)).split(".")[1]) if "e" not in repr(float(v)) else 10
                              for v in values))
            width = max(len("%.*f" % (dec, v)) for v in values)
            spec = ("N", width, dec) if width <= 19 else ("C", min(254, max(len(repr(v)) for v in values)), 0)
        else:
            spec = ("C", max([1] + [min(254, len(str(v).encode("utf-8"))) for v in values]), 0)
        fields.append((key, name) + spec)
    return fields or [("_ROW", "ROW_ID", "N", 10, 0)]


def dbf_cell(value, kind, width, dec):
    if value is None:
        return b" " * width
    if kind == "L":
        return b"T" if value else b"F"
    if kind == "N":
        text = ("%d" % value) if dec == 0 else ("%.*f" % (dec, value))
        return text.rjust(width).encode("ascii")
    raw = (value if isinstance(value, str) else repr(value) if isinstance(value, float) else str(value))
    data = raw.encode("utf-8")[:width].decode("utf-8", "ignore").encode("utf-8")
    return data.ljust(width, b" ")


def write_shapefile(base, features, prj=WGS84_PRJ):
    """Write .shp/.shx/.dbf/.prj/.cpg for one GeoJSON layer (single geometry type)."""
    shapes, rows, kind = [], [], None
    for feature in features:
        shape, parts = shp_parts(feature.get("geometry"))
        if shape is not None:
            if kind is None:
                kind = shape
            elif shape != kind:
                raise ValueError("%s mixes geometry types." % os.path.basename(base))
        shapes.append((shape, parts))
        rows.append({k: dbf_value(v) for k, v in (feature.get("properties") or {}).items()})
    kind = kind or 1
    fields = dbf_fields(rows)
    if fields[0][0] == "_ROW":
        rows = [{"_ROW": i + 1} for i in range(len(rows))]
    records = [shp_record(shape, parts) for shape, parts in shapes]
    points = [p for shape, parts in shapes if shape is not None for part in parts for p in part]
    box = (min(p[0] for p in points), min(p[1] for p in points),
           max(p[0] for p in points), max(p[1] for p in points)) if points else (0.0,) * 4

    def header(length_words):
        return (struct.pack(">7i", 9994, 0, 0, 0, 0, 0, length_words) +
                struct.pack("<2i8d", 1000, kind, *(box + (0.0,) * 4)))
    shp_words = 50 + sum(4 + len(r) // 2 for r in records)
    with open(base + ".shp", "wb") as shp, open(base + ".shx", "wb") as shx:
        shp.write(header(shp_words))
        shx.write(header(50 + 4 * len(records)))
        offset = 50
        for number, record in enumerate(records, start=1):
            shp.write(struct.pack(">2i", number, len(record) // 2) + record)
            shx.write(struct.pack(">2i", offset, len(record) // 2))
            offset += 4 + len(record) // 2
    today = datetime.date.today()
    record_len = 1 + sum(f[3] for f in fields)
    with open(base + ".dbf", "wb") as dbf:
        dbf.write(struct.pack("<4BIHH20x", 3, today.year - 1900, today.month, today.day,
                              len(rows), 33 + 32 * len(fields), record_len))
        for key, name, ftype, width, dec in fields:
            dbf.write(struct.pack("<11sc4xBB14x", name.encode("ascii"), ftype.encode("ascii"), width, dec))
        dbf.write(b"\r")
        for row in rows:
            dbf.write(b" " + b"".join(dbf_cell(row.get(key), ftype, width, dec)
                                      for key, name, ftype, width, dec in fields))
        dbf.write(b"\x1a")
    with open(base + ".prj", "w", encoding="ascii") as fh:
        fh.write(prj)
    with open(base + ".cpg", "w", encoding="ascii") as fh:
        fh.write("UTF-8")
    return {"features": len(records), "null_geometry": sum(s is None for s, _ in shapes),
            "fields": {key: name for key, name, *_ in fields if key != "_ROW"}}


def run_has_exports(folder):
    try:
        return any(name.lower().endswith(".geojson") for name in os.listdir(folder))
    except OSError:
        return False


def latest_run_dir(folder):
    """The folder itself if it holds a GIS package, else its newest run_* package."""
    if not folder or not os.path.isdir(folder):
        return None
    if run_has_exports(folder):
        return folder
    runs = [e.path for e in os.scandir(folder)
            if e.is_dir() and e.name.startswith("run_") and run_has_exports(e.path)]
    return max(runs, key=os.path.getmtime) if runs else None


def export_shapefiles(run_dir, projector=None):
    """Convert every GeoJSON layer in a run package into <run>\\shapefiles.

    projector (from Dgn.gcs_projector) puts the shapefiles in the DGN's coordinate system,
    e.g. Virginia State Plane feet; without one the output stays WGS84 lon/lat.
    """
    sources = sorted(n for n in os.listdir(run_dir) if n.lower().endswith(".geojson"))
    if not sources:
        raise ValueError("No crash-map GeoJSON exports were found in %s." % run_dir)
    target = os.path.join(run_dir, SHAPEFILE_DIR)
    project = projector["project"] if projector else None
    prj = projector["wkt"] if projector else WGS84_PRJ
    crs = projector["label"] if projector else "WGS84 geographic (EPSG:4326)"
    manifest = run_manifest(run_dir)
    stage = tempfile.mkdtemp(prefix=".shp-stage-", dir=run_dir)
    try:
        summary, layers = {}, {}
        for name in sources:
            with open(os.path.join(run_dir, name), encoding="utf-8") as fh:
                data = json.load(fh)
            base = os.path.splitext(name)[0]
            features = data.get("features") or []
            kind = layer_kind(base)
            if kind == "crashes" and not any("_MAP_HEX" in (f.get("properties") or {}) for f in features):
                assign_map_colors(features, manifest)
            features = [dict(f, geometry=project_geometry(f.get("geometry"), project)) for f in features]
            summary[base] = write_shapefile(os.path.join(stage, base), features, prj)
            if kind:
                renderer, field = layer_style(kind, features, summary[base]["fields"])
                layers[base] = (kind, renderer, field)
                summary[base]["layer_file"] = base + ".lyrx"
        definitions = {}
        for base, (kind, renderer, field) in layers.items():
            title = dict(LAYER_KINDS)[kind]
            definitions[base] = cim_layer(title, target, base, renderer, field)
            atomic_json(os.path.join(stage, base + ".lyrx"), cim_document([definitions[base]]))
        ordered = [definitions[b] for kind, _ in LAYER_KINDS for b in sorted(layers) if layers[b][0] == kind]
        if ordered:
            atomic_json(os.path.join(stage, LAYER_FILE_ALL), cim_document(ordered))
        atomic_json(os.path.join(stage, "shapefile_fields.json"), {
            "coordinate_system": crs, "epsg": projector.get("epsg") if projector else 4326,
            "units": projector.get("units") if projector else "degree", "prj_wkt": prj, "encoding": "UTF-8",
            "symbology": "Layer files (.lyrx) reproduce the DGN colors; crash color fields MAP_SEV, "
                         "MAP_COLOR, MAP_R, MAP_G, MAP_B and MAP_HEX hold the drawn marker color "
                         "(highest severity at each location, as in the drawing).",
            "note": "dBase limits field names to 10 characters and text to 254 bytes; "
                    "the companion GeoJSON/CSV keep full names and values.",
            "layers": summary})
        if os.path.isdir(target):
            old = target + ".old-" + uuid.uuid4().hex[:8]
            os.rename(target, old)
            publish_directory(stage, target)
            shutil.rmtree(old, ignore_errors=True)
        else:
            publish_directory(stage, target)
    except Exception:
        shutil.rmtree(stage, ignore_errors=True)
        raise
    return target, summary


# ================================================================== KML export
KML_DIR = "kml"
KML_FILE_ALL = "crash_map.kml"
KML_FILE_KMZ = "crash_map.kmz"
KML_ICONS = {"crashes": "http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png",
             "intersections": "http://maps.google.com/mapfiles/kml/shapes/triangle.png"}
KML_HIDDEN = re.compile(r"^_(DGN_|COORD_EPSG$|MAP_[RGB]$|MAP_HEX$|MAP_SEV$|SEV_NORM$|GEOMETRY_SOURCE)")
KML_DRAW_ORDER = ("county", "road", "crashes", "intersections")   # later folders draw on top


def kml_color(hex_rgb, alpha="ff"):
    """'#RRGGBB' -> KML 'aabbggrr'."""
    h = str(hex_rgb or "").lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", h):
        h = "969696"
    return (alpha + h[4:6] + h[2:4] + h[0:2]).lower()


def kml_geometry(geometry):
    """GeoJSON (lon/lat) -> KML geometry XML; None for empty or malformed geometry."""
    if not geometry:
        return None
    kind, coords = geometry.get("type"), geometry.get("coordinates")

    def text(seq):
        pts = ["%.8f,%.8f,0" % (float(c[0]), float(c[1])) for c in seq or []]
        for p in pts:
            if "nan" in p or "inf" in p:
                raise ValueError("non-finite coordinate")
        return " ".join(pts)

    def line(seq):
        return "<LineString><tessellate>1</tessellate><coordinates>%s</coordinates></LineString>" % text(seq)

    def polygon(rings):
        rings = [r for r in rings or [] if len(r) >= 4]
        if not rings:
            return ""
        out = "<Polygon><tessellate>1</tessellate><outerBoundaryIs><LinearRing><coordinates>%s" \
              "</coordinates></LinearRing></outerBoundaryIs>" % text(rings[0])
        out += "".join("<innerBoundaryIs><LinearRing><coordinates>%s</coordinates></LinearRing>"
                       "</innerBoundaryIs>" % text(r) for r in rings[1:])
        return out + "</Polygon>"

    def multi(parts):
        parts = [p for p in parts if p]
        if not parts:
            return None
        return parts[0] if len(parts) == 1 else "<MultiGeometry>%s</MultiGeometry>" % "".join(parts)
    try:
        if kind == "Point":
            return "<Point><coordinates>%s</coordinates></Point>" % text([coords])
        if kind == "MultiPoint":
            return multi(["<Point><coordinates>%s</coordinates></Point>" % text([c]) for c in coords or []])
        if kind == "LineString":
            return line(coords) if len(coords or []) >= 2 else None
        if kind == "MultiLineString":
            return multi([line(c) for c in coords or [] if len(c) >= 2])
        if kind == "Polygon":
            return multi([polygon(coords)])
        if kind == "MultiPolygon":
            return multi([polygon(c) for c in coords or []])
        if kind == "GeometryCollection":
            return multi([kml_geometry(g) for g in geometry.get("geometries") or []])
    except (TypeError, IndexError, ValueError):
        return None
    return None


def kml_value(key, value):
    if value is None or value == "" or value == []:
        return None
    if key == "CRASH_DT" and isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return datetime.datetime.fromtimestamp(value / 1000.0, datetime.timezone.utc).date().isoformat()
        except (OverflowError, OSError, ValueError):
            return str(value)
    if isinstance(value, (list, tuple)):
        return "; ".join(str(v) for v in value)
    if isinstance(value, dict):
        return json.dumps(value, default=str)
    return str(value)


def kml_description(props):
    rows = []
    for key in sorted(props, key=lambda k: (k.startswith("_"), k)):
        if KML_HIDDEN.match(key):
            continue
        value = kml_value(key, props[key])
        if value is not None:
            rows.append("<tr><td><b>%s</b></td><td>%s</td></tr>" % (xml_escape(key.lstrip("_")),
                                                                   xml_escape(value)))
    return "<table border=\"1\" cellpadding=\"2\" cellspacing=\"0\">%s</table>" % "".join(rows)


def kml_placemark_name(kind, props):
    if kind == "crashes":
        label = props.get("_MAP_LABEL") or props.get("_SEV_NORM") or ""
        return ("Crash %s" % (props.get("DOCUMENT_NBR") or "")).strip() + (" (%s)" % label if label else "")
    if kind == "intersections":
        return props.get(INTERSECTION_DESCRIPTION) or "Intersection %s" % (props.get("INTERSECTION_ID") or "")
    if kind == "road":
        names = props.get("RTE_NM")
        return "; ".join(names) if isinstance(names, list) else str(names or props.get("RTE_BASE") or "Route")
    if kind == "county":
        return props.get("NAMELSAD") or props.get("NAME") or "County boundary"
    return ""


def kml_style(kind, hex_rgb, labels):
    """(style id, KML Style XML) reproducing the drawing symbology for one layer/color."""
    sid = "%s_%s" % (kind or "layer", str(hex_rgb or "default").lstrip("#"))
    color = kml_color(hex_rgb)
    if kind in KML_ICONS:
        scale = "0.8" if kind == "crashes" else "1.0"
        label = "0.8" if kind == "intersections" and labels else "0"
        body = ("<IconStyle><color>%s</color><scale>%s</scale><Icon><href>%s</href></Icon></IconStyle>"
                "<LabelStyle><scale>%s</scale></LabelStyle>" % (color, scale, KML_ICONS[kind], label))
    elif kind == "county":
        body = ("<LineStyle><color>%s</color><width>2</width></LineStyle>"
                "<PolyStyle><fill>0</fill><outline>1</outline></PolyStyle>" % color)
    else:
        body = "<LineStyle><color>%s</color><width>4</width></LineStyle>" % color
    return sid, '<Style id="%s">%s</Style>' % (sid, body)


def kml_document(name, description, folders):
    """folders: [(folder name, [(style id, style xml)], [placemark xml])]."""
    styles = {}
    for _, folder_styles, _ in folders:
        for sid, xml in folder_styles:
            styles.setdefault(sid, xml)
    body = "".join("<Folder><name>%s</name><open>0</open>%s</Folder>" % (xml_escape(fname), "".join(marks))
                   for fname, _, marks in folders)
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<kml xmlns="http://www.opengis.net/kml/2.2"><Document><name>%s</name><open>1</open>'
            '<description>%s</description>%s%s</Document></kml>\n' %
            (xml_escape(name), xml_escape(description), "".join(styles.values()), body))


def kml_layer(kind, features, labels):
    """(style list, placemark list, summary) for one GeoJSON layer."""
    styles, marks, skipped = {}, [], 0
    for feature in features:
        props = feature.get("properties") or {}
        geometry = kml_geometry(feature.get("geometry"))
        if geometry is None:
            skipped += 1
            continue
        sid, xml = kml_style(kind, props.get("_MAP_HEX"), labels)
        styles[sid] = xml
        when = kml_value("CRASH_DT", props.get("CRASH_DT")) if kind == "crashes" else None
        marks.append("<Placemark><name>%s</name>%s<styleUrl>#%s</styleUrl><description>%s</description>%s"
                     "</Placemark>" % (xml_escape(kml_placemark_name(kind, props)),
                                       "<TimeStamp><when>%s</when></TimeStamp>" % when
                                       if when and re.fullmatch(r"\d{4}-\d{2}-\d{2}", when) else "",
                                       sid, xml_escape(kml_description(props)), geometry))
    return list(styles.items()), marks, {"features": len(marks), "skipped": skipped}


def export_kml(run_dir):
    """Write the run's GeoJSON layers as Google Earth KML/KMZ in <run>\\kml (WGS84, drawing colors)."""
    sources = sorted(n for n in os.listdir(run_dir) if n.lower().endswith(".geojson"))
    if not sources:
        raise ValueError("No crash-map GeoJSON exports were found in %s." % run_dir)
    target = os.path.join(run_dir, KML_DIR)
    manifest = run_manifest(run_dir)
    labels = ((manifest.get("intersections") or {}).get("labels_enabled", True))
    county = (manifest.get("county") or {}).get("name") or ""
    road = manifest.get("road_input") or ""
    years = manifest.get("years") or []
    years_txt = ("%s-%s" % (years[0], years[-1]) if len(years) > 1 else str(years[0])) if years else ""
    mileposts = manifest.get("mileposts") or {}
    mp_txt = mileposts.get("label") if mileposts.get("applied") else ""
    title = " - ".join(p for p in ("Virginia Crash Map", county, road, mp_txt, years_txt) if p)
    about = "%s | %s | Version %s | Build %s | Run %s | WGS84 (EPSG:4326). Colors match the DGN drawing." % (
        title, CREATED_BY, manifest.get("app_version") or APP_VERSION, manifest.get("build_date") or BUILD_DATE,
        manifest.get("run_id") or os.path.basename(run_dir))
    stage = tempfile.mkdtemp(prefix=".kml-stage-", dir=run_dir)
    try:
        summary, layers = {}, []
        for name in sources:
            with open(os.path.join(run_dir, name), encoding="utf-8") as fh:
                data = json.load(fh)
            base = os.path.splitext(name)[0]
            kind = layer_kind(base)
            features = data.get("features") or []
            if kind == "crashes" and not any("_MAP_HEX" in (f.get("properties") or {}) for f in features):
                assign_map_colors(features, manifest)
            styles, marks, summary[base] = kml_layer(kind, features, labels)
            folder_name = dict(LAYER_KINDS).get(kind, base)
            layers.append((KML_DRAW_ORDER.index(kind) if kind in KML_DRAW_ORDER else -1, base,
                           (folder_name, styles, marks)))
            with open(os.path.join(stage, base + ".kml"), "w", encoding="utf-8") as fh:
                fh.write(kml_document("%s - %s" % (title, folder_name), about, [(folder_name, styles, marks)]))
            summary[base]["file"] = base + ".kml"
        layers.sort(key=lambda item: (item[0], item[1]))
        combined = kml_document(title, about, [folder for _, _, folder in layers])
        with open(os.path.join(stage, KML_FILE_ALL), "w", encoding="utf-8") as fh:
            fh.write(combined)
        with zipfile.ZipFile(os.path.join(stage, KML_FILE_KMZ), "w", zipfile.ZIP_DEFLATED) as kmz:
            kmz.writestr("doc.kml", combined.encode("utf-8"))
        if os.path.isdir(target):
            old = target + ".old-" + uuid.uuid4().hex[:8]
            os.rename(target, old)
            publish_directory(stage, target)
            shutil.rmtree(old, ignore_errors=True)
        else:
            publish_directory(stage, target)
    except Exception:
        shutil.rmtree(stage, ignore_errors=True)
        raise
    return target, summary


# ================================================================= main workflow
def build_map(ui, dgn):
    today = datetime.date.today()

    # ---------------- 2. inspect DGN (before asking, so we can stop early on a blocker)
    info = dgn.inspect()
    log("DGN: %s | model: %s | 3D: %s | units: %s" % (info.get("file"), info.get("model"),
                                                      info.get("is3d"), info.get("master_units")))
    if not info.get("gcs"):
        msg = ("The active model has no geographic coordinate system.\n"
               "Assign the correct GCS (Utilities > Geographic Coordinate System) and re-run.\n"
               "This script will not guess a coordinate system.")
        log(msg)
        ui.info(msg)
        return
    log("%s (build %s) | %s" % (APP_TITLE, BUILD_DATE, CREATED_BY))
    log("DGN GCS: %s" % info["gcs"])
    host = info.get("host") or {}
    if host:
        log("Host: %s %s | MSPy %s | Python %s" % (host.get("name"), host.get("version"),
                                                   host.get("path"), host.get("python")))
    if host.get("civil") and CIVIL_MODEL_RE.search(str(info.get("model") or "")):
        if not ui.yesno("The target model '%s' looks like an OpenRoads civil-managed model "
                        "(3D, profile or cross-section). OpenRoads may regenerate or ignore graphics "
                        "placed there.\n\nDraw the crash map in the 2D design model instead (recommended): "
                        "choose No, open the design model, and re-run.\n\nContinue in '%s' anyway?" %
                        (info.get("model"), info.get("model"))):
            raise Cancelled("Cancelled: select the 2D design model in OpenRoads and re-run.")
        warn("Map drawn in civil-managed model '%s' at user request." % info.get("model"))

    if info.get("file") in (None, "", "unknown") or info.get("model") in (None, "", "unknown"):
        raise RuntimeError("The target DGN file/model could not be identified; output will not be created.")
    dgn_path = os.path.abspath(info["file"])
    if not os.path.isfile(dgn_path):
        raise RuntimeError("Save the target DGN to a local file before creating the map.")
    ui.set_status("Loading Virginia counties...", 3)
    jm = layer_meta(URL_JURIS)
    require_fields(jm, ("NAME", "NAMELSAD", "JURISTYPE", "JURIS_CODE", "STCOFIPS"), "Jurisdiction layer")
    all_counties = query_all(URL_JURIS, jm, "JURISTYPE='CO'",
                             "NAME,NAMELSAD,JURIS_CODE,STCOFIPS", geometry=False)
    default_output = os.path.join(os.path.dirname(dgn_path),
                                  os.path.splitext(os.path.basename(dgn_path))[0] + "_VA_CrashGIS")
    ring_cache = {}

    def county_rings(attrs):
        code = attrs["JURIS_CODE"]
        if code not in ring_cache:
            feats = query_all(URL_JURIS, jm, "JURISTYPE='CO' AND JURIS_CODE=%s" % sql_str(code),
                              "NAME", out_sr=4326, geometry=True)
            ring_cache[code] = normalize_rings([r for f in feats for r in (f.get("geometry") or {}).get("rings", [])])
        return ring_cache[code]

    def list_routes(name):
        """Road list for the form: every VDOT LRS route in the named county."""
        attrs = next((c["attributes"] for c in all_counties
                      if c["attributes"]["NAME"].lower() == name.strip().lower()), None)
        if attrs is None:
            return []
        choices = county_route_choices(str(attrs["JURIS_CODE"]).zfill(3), county_rings(attrs))
        ui.route_choices = (attrs["JURIS_CODE"], choices)
        return list(choices)

    ui.route_lister = list_routes
    P = ui.collect(info, sorted(c["attributes"]["NAME"] for c in all_counties), PRESET, default_output)
    county_in = P["county"]
    output_root = prepare_output_dir(P["output_dir"])
    log("Export folder: " + output_root)
    ui.set_status("Resolving county and route...", 8)
    key = county_in.upper().replace(" COUNTY", "").strip()
    cands = [c for c in all_counties if key in c["attributes"]["NAME"].upper()]
    if not cands:
        raise ValueError("No Virginia county matched '%s'." % county_in)
    exact = [c for c in cands if c["attributes"]["NAME"].upper() == key]
    if len(exact) == 1:
        cands = exact
    if len(cands) > 1:
        idx = ui.choose("Several counties matched. Select one:",
                        ["%s (VDOT code %s, FIPS %s)" % (c["attributes"]["NAMELSAD"], c["attributes"]["JURIS_CODE"],
                                                        c["attributes"]["STCOFIPS"]) for c in cands])[0]
        cands = [cands[idx]]
    county = cands[0]["attributes"]
    ccode = str(county["JURIS_CODE"]).zfill(3)
    cname = county["NAMELSAD"]
    log("County: %s | VDOT jurisdiction code %s | FIPS %s" % (cname, ccode, county["STCOFIPS"]))

    rings = county_rings(county)
    xmin, ymin, xmax, ymax = rings_bbox(rings)
    env = json.dumps({"xmin": xmin, "ymin": ymin, "xmax": xmax, "ymax": ymax, "spatialReference": {"wkid": 4326}})
    spatial = {"geometry": env, "geometryType": "esriGeometryEnvelope", "inSR": 4326,
               "spatialRel": "esriSpatialRelIntersects"}

    # road
    road_in = P["road"]
    rm = layer_meta(URL_ROUTES)
    require_fields(rm, ("RTE_NBR", "RTE_NM", "RTE_COMMON_NM", "RTE_JURIS_CD", "RTE_STREET_NM",
                        "RTE_OPPOSITE_DIRECTION_RTE_NM", "RTE_DIRECTION_CD", "RTE_RAMP_CD"), "Route layer")
    mnum = re.fullmatch(r"\s*(?:ROUTE|RTE|RT|SR|SC|VA|US|I)?[\s\-\.]*(\d+)\s*", road_in.upper())
    listed = getattr(ui, "route_choices", None)
    picked = listed[1].get(road_in) if listed and listed[0] == county["JURIS_CODE"] else None
    if picked:
        # Picked from the county's route list: use exactly that LRS route, no confirmation needed.
        rwhere = "RTE_NM IN (%s)" % ",".join(sql_str(n) for n in picked["names"])
        road_in = picked["label"]
    elif mnum:
        rwhere = "RTE_NBR=%d" % int(mnum.group(1))
    else:
        nm = road_in.upper().strip()
        rwhere = "(UPPER(RTE_STREET_NM) LIKE %s OR UPPER(RTE_COMMON_NM) LIKE %s)" % (
            sql_str("%" + nm + "%"), sql_str("%" + nm + "%"))
    if not picked:
        rwhere += " AND (RTE_JURIS_CD=%s OR RTE_JURIS_CD IS NULL OR RTE_JURIS_CD='' OR RTE_JURIS_CD='000')" % sql_str(ccode)
    rfeats = query_all(URL_ROUTES, rm, rwhere,
                       "RTE_NM,RTE_COMMON_NM,RTE_JURIS_CD,RTE_STREET_NM,RTE_OPPOSITE_DIRECTION_RTE_NM,RTE_DIRECTION_CD,RTE_RAMP_CD",
                       out_sr=4326, geometry=True, extra=dict(spatial, returnM="true"))
    groups = {}
    for f in rfeats:
        a = f["attributes"]
        raw_paths = f.get("geometry", {}).get("paths", [])
        paths = clip_paths_to_rings(raw_paths, rings)
        if not paths:
            continue    # touches envelope only, not the county itself
        if not a.get("RTE_NM"):
            raise RuntimeError("Route feature is missing RTE_NM.")
        base = a["RTE_NM"].strip()
        base = base[:-2] if base[-2:] in ("NB", "SB", "EB", "WB") else base
        g = groups.setdefault(base, {"names": set(), "common": set(), "street": set(), "paths": [],
                                     "raw": [], "raw_by_name": {}, "measures": {}})
        g["names"].add(a["RTE_NM"])
        if a.get("RTE_OPPOSITE_DIRECTION_RTE_NM"):
            g["names"].add(a["RTE_OPPOSITE_DIRECTION_RTE_NM"])
        g["common"].add(a.get("RTE_COMMON_NM") or "")
        if a.get("RTE_STREET_NM"):
            g["street"].add(a["RTE_STREET_NM"])
        g["paths"].extend(paths)
        g["raw"].extend(raw_paths)
        g["raw_by_name"].setdefault(a["RTE_NM"], []).extend(raw_paths)
        rng = path_measure_range(raw_paths, rings)
        if rng:
            old = g["measures"].get(a["RTE_NM"])
            g["measures"][a["RTE_NM"]] = (min(old[0], rng[0]), max(old[1], rng[1])) if old else rng
    if not groups:
        raise ValueError("No VDOT LRS route matching '%s' was found inside %s." % (road_in, cname))
    keys = sorted(groups)
    if len(keys) > 1:
        sel = ui.choose("'%s' matched several VDOT routes in %s. Select the intended route(s) "
                        "(Ctrl/Shift for multiple):" % (road_in, cname),
                        ["%s | %s | %s" % (k, "; ".join(sorted(groups[k]["common"]))[:60],
                                           "; ".join(sorted(groups[k]["street"]))[:50]) for k in keys], multi=True)
        keys = [keys[i] for i in sel]
    elif not PRESET and not picked and not ui.yesno("Use VDOT route %s (%s) in %s?" % (keys[0], "; ".join(sorted(groups[keys[0]]["common"])), cname)):
        raise Cancelled("Cancelled: route not confirmed.")
    rte_names = sorted(set(n for k in keys for n in groups[k]["names"]))
    road_label = "; ".join(sorted(set(c for k in keys for c in groups[k]["common"] if c))) or road_in
    log("Route(s): %s | RTE_NM filter: %s" % (road_label, ", ".join(rte_names)))

    # mileposts (VDOT LRS measures of the selected route inside the county)
    lrs_ranges = {n: r for k in keys for n, r in groups[k]["measures"].items()}
    mp_range, mp_label = None, "All mileposts"
    if lrs_ranges:
        mp_low = min(r[0] for r in lrs_ranges.values())
        mp_high = max(r[1] for r in lrs_ranges.values())
        mp_lines = ["%s: MP %.2f - %.2f" % (re.sub(r"\s+", " ", n.strip()), r[0], r[1])
                    for n, r in sorted(lrs_ranges.items())]
        log("VDOT LRS mileposts in %s: %s" % (cname, "; ".join(mp_lines)))
        if PRESET:
            mp_from, mp_to = parse_milepost_range(P.get("mp_from"), P.get("mp_to"), mp_low, mp_high)
        else:
            mp_from, mp_to = ui.milepost_range(
                "VDOT LRS mileposts for %s in %s:\n\n%s\n\nEnter the milepost range to map "
                "(defaults are the full route in the county)." % (road_label, cname, "\n".join(mp_lines)),
                mp_low, mp_high)
        if mp_from > mp_low + MP_TOLERANCE or mp_to < mp_high - MP_TOLERANCE:
            mp_range = (mp_from, mp_to)
            mp_label = "MP %.2f - %.2f" % mp_range
            for k in keys:
                groups[k]["paths"] = clip_paths_to_rings(clip_paths_to_measures(groups[k]["raw"], mp_from, mp_to),
                                                         rings)
            if not any(groups[k]["paths"] for k in keys):
                raise ValueError("No part of %s lies between %s in %s." % (road_label, mp_label, cname))
        else:
            mp_label = "All mileposts (MP %.2f - %.2f)" % (mp_low, mp_high)
        log("Milepost range: %s" % mp_label)
    else:
        warn("The selected VDOT route has no LRS measures; the full route in the county is mapped.")
    raw_by_name = {n: p for k in keys for n, p in groups[k]["raw_by_name"].items()}
    mile_ends = milepost_endpoints(raw_by_name, rings, mp_range)
    if mile_ends:
        log("Mile markers: %s start MP %.2f, end MP %.2f" % (re.sub(r"\s+", " ", mile_ends[0].strip()),
                                                              mile_ends[1][0], mile_ends[2][0]))
    milepost_points = []
    if P["label_mileposts"]:
        if mile_ends:
            milepost_points = milepost_label_points(raw_by_name[mile_ends[0]], rings, mile_ends[1][0],
                                                    mile_ends[2][0], P["milepost_interval"])
            log("Milepost labels: %d every %s mi" % (len(milepost_points), fmt_ft(P["milepost_interval"])))
        else:
            warn("Milepost labels skipped: the selected route has no LRS milepost measures.")
    intersections, intersection_source = load_intersections(groups, keys, rings, ui, mp_range)

    # years
    ui.set_status("Checking crash schemas and available years...", 15)
    layers = []
    for lname, url in CRASH_LAYERS:
        m = layer_meta(url)
        miss = [f for f in REQUIRED_CRASH_FIELDS if f not in m["_fields"]]
        if miss:
            raise RuntimeError("%s missing fields %s; refusing a silently incomplete analysis." % (lname, miss))
        st = http_json(url + "/query", {"where": "CRASH_YEAR IS NOT NULL", "outFields": "CRASH_YEAR",
                                       "returnGeometry": "false", "returnDistinctValues": "true"})
        if "features" not in st or st.get("exceededTransferLimit"):
            raise RuntimeError("Unable to enumerate available years from " + lname)
        available = sorted(set(int(f["attributes"]["CRASH_YEAR"]) for f in st["features"]))
        if not available:
            warn("%s has no dated records and will not contribute crashes." % lname)
            continue
        m["_available_years"] = available
        m["_years"] = (min(available), max(available))
        m["_snapshot"] = ms_to_date((m.get("editingInfo") or {}).get("lastEditDate", 0))
        wkid = (m.get("extent", {}).get("spatialReference", {}) or {})
        m["_epsg"] = wkid.get("latestWkid") or wkid.get("wkid")
        layers.append((lname, url, m))
        log("%s: years %d-%d, snapshot %s, SR EPSG:%s" % (lname, m["_years"][0], m["_years"][1], m["_snapshot"], m["_epsg"]))
    if not layers:
        raise RuntimeError("No usable crash layers with dated records are available.")
    available = sorted(set(y for _, _, m in layers for y in m["_available_years"]))
    while True:
        try:
            years = parse_years(P["years"], available)
            break
        except ValueError as e:
            if PRESET:
                raise
            ui.set_status(str(e), 18)
            P["years"] = ui.ask("%s\nEnter corrected years or 'all'." % e, "all")
    log("Verified service years: %s; requested: %s" % (available, years))
    want_table, want_color = P["table"], P["color"]

    # ---------------- 3. download crashes (route attribution + verified county field)
    ui.set_status("Downloading and checking crash records...", 25)
    crashes, by_doc, dup_count, qc_other_juris = [], {}, 0, 0
    duplicate_conflicts = []
    filters = {}
    crash_domains = {}
    rte_in = "RTE_NM IN (%s)" % ",".join(sql_str(n) for n in rte_names)
    if mp_range:
        rte_in += " AND " + milepost_where(mp_range)
    for lname, url, m in layers:
        lys = [y for y in years if y in m["_available_years"]]
        if not lys:
            continue
        F = m["_fields"]
        if mp_range and CRASH_MILEPOST_FIELD not in F:
            raise RuntimeError("%s has no %s field; it cannot be filtered by milepost." %
                               (lname, CRASH_MILEPOST_FIELD))
        yq = (lambda y: sql_str(str(y))) if "String" in F["CRASH_YEAR"]["type"] else (lambda y: str(y))
        pj = F["PHYSICAL_JURIS"]
        if pj.get("domain") and pj["domain"].get("codedValues"):
            codes = [cv["code"] for cv in pj["domain"]["codedValues"] if str(cv["name"]).startswith(ccode + ".")]
            if not codes:
                raise RuntimeError("County code %s not in %s PHYSICAL_JURIS domain" % (ccode, lname))
            lst = ",".join(sql_str(c) if "String" in pj["type"] else str(c) for c in codes)
            jw, jnot = "PHYSICAL_JURIS IN (%s)" % lst, "PHYSICAL_JURIS NOT IN (%s)" % lst
        elif "String" in pj["type"]:
            jw = "PHYSICAL_JURIS LIKE %s" % sql_str(ccode + ".%")
            jnot = "PHYSICAL_JURIS NOT LIKE %s" % sql_str(ccode + ".%")
        else:
            jw, jnot = "PHYSICAL_JURIS=%d" % int(ccode), "PHYSICAL_JURIS<>%d" % int(ccode)
        yw = "CRASH_YEAR IN (%s)" % ",".join(yq(y) for y in lys)
        where = "%s AND %s AND %s" % (jw, rte_in, yw)
        filters[lname] = where
        decode, dom = build_sev_decoder(m)
        crash_domains[lname] = coded_domains(m)
        epsg = 4326
        feats = query_all(url, m, where, "*", out_sr=4326, geometry=True)
        log("%s: %d records  [%s]" % (lname, len(feats), where))
        for f in feats:
            a = f["attributes"]
            g = f.get("geometry") or {}
            doc = a.get("DOCUMENT_NBR")
            k = document_key(doc, lname, a.get(m["objectIdField"]))
            code, label = decode(a.get("CRASH_SEVERITY"))
            rec = {"key": k, "layer": lname, "epsg": epsg, "x": g.get("x"), "y": g.get("y"),
                   "year": int(a["CRASH_YEAR"]) if a.get("CRASH_YEAR") not in (None, "") else None,
                   "sev": code, "sev_src": a.get("CRASH_SEVERITY"), "sev_label": label, "attrs": a}
            if k in by_doc:
                dup_count += 1
                old = by_doc[k]
                if any(old[field] != rec[field] for field in ("year", "sev", "x", "y")):
                    duplicate_conflicts.append({"document_key": k, "kept_layer": old["layer"],
                                                "other_layer": lname, "kept_year": old["year"],
                                                "other_year": rec["year"], "kept_severity": old["sev"],
                                                "other_severity": rec["sev"]})
                if not valid_xy(old["x"], old["y"]) and valid_xy(rec["x"], rec["y"]):
                    # Preserve preferred-source attributes; only repair missing geometry.
                    old["x"], old["y"] = rec["x"], rec["y"]
                    old["geometry_source_layer"] = lname
                continue
            by_doc[k] = rec
        # QC only: same route & years, other jurisdiction code, physically inside county polygon
        try:
            other = query_all(url, m, "%s AND %s AND %s" % (jnot, rte_in, yw), "DOCUMENT_NBR",
                              out_sr=4326, geometry=True, extra=spatial)
            other_valid = [o for o in other if valid_xy((o.get("geometry") or {}).get("x"),
                                                       (o.get("geometry") or {}).get("y"))]
            ox = [o["geometry"]["x"] for o in other_valid]
            oy = [o["geometry"]["y"] for o in other_valid]
            qc_other_juris += int(points_in_rings(ox, oy, rings).sum())
        except Exception as e:
            if isinstance(e, Cancelled):
                raise
            warn("QC query skipped for %s: %s" % (lname, e))
    crashes = list(by_doc.values())
    if duplicate_conflicts:
        warn("%d conflicting duplicate records; preferred-source values retained. See manifest." % len(duplicate_conflicts))
    log("Unique crashes: %d | duplicates removed (DOCUMENT_NBR): %d" % (len(crashes), dup_count))

    no_geom = [c for c in crashes if not valid_xy(c["x"], c["y"])]
    valid = [c for c in crashes if valid_xy(c["x"], c["y"])]
    if no_geom:
        warn("%d crashes have missing/invalid coordinates; counted but not mapped." % len(no_geom))
    # All county, road and crash coordinates are EPSG:4326.
    qx = np.array([c["x"] for c in valid], float)
    qy = np.array([c["y"] for c in valid], float)
    outside = int((~points_in_rings(qx, qy, rings)).sum()) if len(valid) else 0

    # ---------------- summaries
    counts = {s: 0 for s in SEV_ORDER}
    by_year = {}
    unk_values = {}
    for c in crashes:
        counts[c["sev"]] += 1
        by_year.setdefault(c["year"], {s: 0 for s in SEV_ORDER})[c["sev"]] += 1
        if c["sev"] == "U":
            unk_values[str(c["sev_src"])] = unk_values.get(str(c["sev_src"]), 0) + 1
    total = sum(counts.values())
    if total != len(crashes) or total != sum(sum(v.values()) for v in by_year.values()):
        raise RuntimeError("Crash summary totals do not reconcile.")
    if counts["U"]:
        warn("%d crashes have unknown/unmapped severity values: %s." % (counts["U"], unk_values))
    partial = []
    for lname, url, m in layers:
        if m["_years"][1] in years and m["_years"][1] >= today.year:
            partial.append("%d is partial/preliminary (year in progress; snapshot %s)" % (m["_years"][1], m["_snapshot"]))
        elif m["_years"][1] in years and m["_years"][1] == today.year - 1:
            partial.append("%d may be preliminary (recent year)" % m["_years"][1])

    # ---------------- preflight every transform before replacing anything
    ui.set_status("Preparing coordinates and map layout...", 50)
    county_uor = [[dgn.to_uor(x, y, 4326) for x, y in r] for r in rings]
    road_uor = {k: [[dgn.to_uor(x, y, 4326) for x, y in path] for path in groups[k]["paths"]] for k in keys}
    crash_uor = {}
    for index, c in enumerate(valid):
        if index % 100 == 0:
            ui.set_status("Preparing crash coordinates: %d / %d" % (index, len(valid)), 55)
        crash_uor[c["key"]] = dgn.to_uor(c["x"], c["y"], 4326)
    intersection_uor = {}
    for index, record in enumerate(intersections):
        if index % 100 == 0:
            ui.set_status("Preparing intersection coordinates: %d / %d" % (index, len(intersections)), 58)
        intersection_uor[record["key"]] = dgn.to_uor(record["x"], record["y"], 4326)
    uor_m = float(dgn.model.GetModelInfo().GetUorPerMeter())
    if not math.isfinite(uor_m) or uor_m <= 0:
        raise RuntimeError("The target model has invalid UOR-per-meter units.")
    radius, h = P["marker_ft"] * METERS_PER_FOOT * uor_m, P["text_ft"] * METERS_PER_FOOT * uor_m
    dgn.marker_radius, dgn.annotation_height = radius, h
    light = P["theme"] == "Light / print"
    dgn.text_rgb = TEXT_RGB
    dgn.aux_rgb = (130, 130, 130) if light else (150, 150, 150)
    severity_rgb = severity_palette(light)
    road_rgb = road_map_rgb(light)
    dgn.measure("VIRGINIA ROADWAY CRASH SUMMARY", h)
    # Road/crash extent drives annotation placement, rather than county size.
    focus = ([p for paths in road_uor.values() for path in paths for p in path] +
             list(crash_uor.values()) + list(intersection_uor.values()))
    if not focus:
        raise RuntimeError("No roadway geometry is available for the generated map.")
    cxmin, cxmax = min(p.x for p in focus), max(p.x for p in focus)
    cymin, cymax = min(p.y for p in focus), max(p.y for p in focus)
    span = max(cxmax - cxmin, cymax - cymin, radius * 20, h * 10)
    gap = h * 0.6
    x0, y = cxmax + max(span * 0.05, radius * 3), cymax
    annotation_width = max(h * 30, span * 0.35)
    intersection_layouts = (plan_intersection_labels(
        intersections, intersection_uor, dgn, radius, h, x0, crash_uor)
        if P["label_intersections"] else {})
    mile_rgb = ((0, 130, 50), (190, 0, 0)) if light else ((0, 200, 80), (255, 70, 70))
    mile_markers = []
    if mile_ends:
        for which, (mp, mx, my), rgb in (("BEGIN", mile_ends[1], mile_rgb[0]), ("END", mile_ends[2], mile_rgb[1])):
            mile_markers.append({"which": which, "milepost": round(mp, 3), "x": mx, "y": my, "rgb": rgb,
                                 "route": mile_ends[0], "label": "%s MP %.2f" % (which, mp),
                                 "point": dgn.to_uor(mx, my, 4326)})
    milepost_labels = []
    for p in milepost_points:
        norm = math.hypot(p["dx"], p["dy"])
        if norm <= 0:
            continue
        anchor = dgn.to_uor(p["x"], p["y"], 4326)
        ahead = dgn.to_uor(p["x"] + p["dx"] / norm * 1e-4, p["y"] + p["dy"] / norm * 1e-4, 4326)
        ux, uy = ahead.x - anchor.x, ahead.y - anchor.y
        length = math.hypot(ux, uy)
        if length > 0:
            milepost_labels.append({"milepost": p["mp"], "x": p["x"], "y": p["y"],
                                    "anchor": (anchor.x, anchor.y), "dir": (ux / length, uy / length)})
    collision_counts = collision_type_counts(crashes, crash_domains)
    owned = previous_ids(output_root, dgn_path, info["model"])

    # ---------------- 4. levels and existing output
    lvl = {}
    for k, name in LEVELS.items():
        cache_level = dgn.file.GetLevelCache().GetLevelByName(name)
        needed = (k in ("county", "road", "crash") or
                  (k in ("intersection", "intersection_label") and P["label_intersections"]) or
                  (k == "collision_label" and P["label_collision"]) or (k == "milepost" and mile_markers) or
                  (k == "milepost_label" and milepost_labels) or
                  (k == "table" and want_table) or (k == "legend" and want_color and not want_table))
        if needed:
            lvl[k], created = dgn.level(name)
            log("Level %s: %s" % (name, "created" if created else "reused"))
        elif cache_level.IsValid():
            lvl[k] = cache_level.GetLevelId()
    dgn.run_level_ids = set(lvl.values())
    all_existing = dgn.elements_on_levels(dgn.run_level_ids)
    existing = [r for r in all_existing if dgn.ref_id(r) in owned] if P["replace"] else []
    untracked = [r for r in all_existing if dgn.ref_id(r) not in owned]
    if untracked:
        warn("%d untracked/legacy elements on map levels will be preserved." % len(untracked))
    if existing:
        if not ui.yesno("Replace %d elements identified by previous run manifests?\n"
                        "New output will be prepared and saved first. Legacy elements are preserved." % len(existing)):
            raise Cancelled("Cancelled to preserve existing crash-map elements.")

    # ---------------- draw county / road / crashes
    ui.set_status("Drawing county and selected roadway...", 65)
    ids = {"county": [], "road": [], "crash": [], "intersection": [], "intersection_label": [],
           "collision_label": [], "milepost": [], "milepost_label": []}
    extra_bounds = []
    for r in county_uor:
        ids["county"] += dgn.linestring(r, lvl["county"], COUNTY_RGB, 1, 2)
    for k in keys:
        for path in road_uor[k]:
            ids["road"] += dgn.linestring(path, lvl["road"], road_rgb, 4)
    elem_of, map_of = {}, {}
    order = SEV_DRAW_ORDER   # draw severe last (on top)
    locations = {}
    for c in valid:
        locations.setdefault((float(c["x"]), float(c["y"])), []).append(c)
    coincident_locations = sum(len(records) > 1 for records in locations.values())
    for index, records in enumerate(sorted(locations.values(), key=lambda rs: max(order[c["sev"]] for c in rs))):
        if index % 100 == 0:
            ui.set_status("Drawing crash locations: %d / %d" % (index, len(locations)), 72)
        c = max(records, key=lambda rec: order[rec["sev"]])
        rgb = severity_rgb[c["sev"]] if want_color else single_crash_rgb(light)
        p = crash_uor[c["key"]]
        eid = dgn.marker(p, radius, lvl["crash"], rgb, item=crash_item_values(records, c, crash_domains))
        ids["crash"].append(eid)
        for rec in records:
            elem_of[rec["key"]] = eid
            map_of[rec["key"]] = (c["sev"], rgb)
        if len(records) > 1:
            dgn.circle(p, radius * 1.4, lvl["crash"], rgb, 1, False)
            dgn.text(str(len(records)), p.x + radius * 1.7, p.y + radius,
                     radius * 1.2, lvl["crash"])
        if P["label_collision"]:
            kinds = list(dict.fromkeys(collision_type_label(rec, crash_domains) for rec in
                                       sorted(records, key=lambda rec: -order[rec["sev"]])))
            label = " / ".join(kinds[:3]) + (" ..." if len(kinds) > 3 else "")
            start_id = len(dgn.created_ids)
            extra_bounds.append(dgn.text(label, p.x + radius * 1.7, p.y - radius * 0.4, h * 0.5,
                                         lvl["collision_label"], rgb))
            ids["collision_label"].extend(dgn.created_ids[start_id:])
    if coincident_locations:
        log("%d coincident crash locations use a count label and the highest-severity color." % coincident_locations)
    if P["label_collision"]:
        log("Collision type labels: %d (level %s)." % (len(ids["collision_label"]), LEVELS["collision_label"]))

    if P["label_intersections"]:
        ui.set_status("Drawing intersection triangles and VDOT descriptions...", 78)
    else:
        log("Intersections are not drawn (Label intersections on map is unchecked); they are still exported.")
    intersection_rgb = intersection_map_rgb(light)
    intersection_text_rgb = {"route": (30, 30, 30) if light else TEXT_RGB,
                             "connecting": CONNECTING_LIGHT_RGB if light else CONNECTING_RGB}
    for index, record in enumerate(intersections):
        record["element_id"], record["label_element_ids"] = None, []
        if not P["label_intersections"]:
            continue
        if index % 50 == 0:
            ui.set_status("Drawing intersections: %d / %d" % (index, len(intersections)), 78)
        point = intersection_uor[record["key"]]
        record["element_id"] = dgn.triangle(point, radius, lvl["intersection"], intersection_rgb)
        ids["intersection"].append(record["element_id"])
        layout = intersection_layouts[record["key"]]
        x, bottom, right, top = layout["bounds"]
        start_id = len(dgn.created_ids)
        leader_x, leader_y = layout["leader"]
        dgn.linestring([point, DPoint3d(leader_x, leader_y, 0)], lvl["intersection_label"], intersection_rgb, 0)
        for line, kind in layout["lines"]:
            bounds = dgn.text(line, x, top, h, lvl["intersection_label"], intersection_text_rgb[kind])
            top = bounds[1] - h * 0.5
        record["label_element_ids"] = list(dgn.created_ids[start_id:])
        ids["intersection_label"].extend(record["label_element_ids"])

    # ---------------- begin / end mile markers of the mapped section
    for marker in mile_markers:
        point = marker.pop("point")
        start_id = len(dgn.created_ids)
        dgn.polygon(point, radius * 1.6, lvl["milepost"], marker["rgb"], sides=4, start=0)
        extra_bounds.append(dgn.text(marker["label"], point.x + radius * 2.2, point.y + radius * 2.2 + h, h,
                                     lvl["milepost"], marker["rgb"]))
        marker["element_ids"] = list(dgn.created_ids[start_id:])
        ids["milepost"].extend(marker["element_ids"])

    # ---------------- milepost label panels (VDOT style, left of increasing milepost)
    if milepost_labels:
        ui.set_status("Labeling %d mileposts..." % len(milepost_labels), 72)
    sign_t = h * MILEPOST_TEXT_SCALE
    for label in milepost_labels:
        anchor, direction = label.pop("anchor"), label.pop("dir")
        sign = milepost_sign_layout(anchor[0], anchor[1], direction[0], direction[1], label["milepost"], sign_t)
        start_id = len(dgn.created_ids)
        level_id = lvl["milepost_label"]
        dgn.linestring([DPoint3d(x, y, 0) for x, y in sign["leader"]], level_id, MILEPOST_PANEL_RGB, 2)
        dgn.shape([DPoint3d(x, y, 0) for x, y in sign["outline"]], level_id, MILEPOST_PANEL_RGB, True, 1)
        dgn.linestring([DPoint3d(x, y, 0) for x, y in sign["outline"]], level_id, TEXT_RGB, 2)
        if sign["divider"]:
            dgn.linestring([DPoint3d(x, y, 0) for x, y in sign["divider"]], level_id, TEXT_RGB, 2)
        for s, tx, ty, th in sign["texts"]:
            width = dgn.measure(s, th)[0]
            dgn.text(s, tx - width / 2, ty + th / 2, th, level_id, TEXT_RGB)
        xs = [x for x, _ in sign["outline"]]
        ys = [y for _, y in sign["outline"]]
        extra_bounds.append((min(xs), min(ys), max(xs), max(ys)))
        label["element_ids"] = list(dgn.created_ids[start_id:])
        ids["milepost_label"].extend(label["element_ids"])

    # ---------------- 5/6. legend / table
    years_txt = ("%d" % years[0]) if len(years) == 1 else ("%d-%d" % (years[0], years[-1])
                                                          if years == list(range(years[0], years[-1] + 1))
                                                          else ", ".join(map(str, years)))
    snaps = "; ".join("%s %s" % (l, m["_snapshot"]) for l, _, m in layers)
    table_ids = 0
    annotation_right = x0

    def rows_block(level_id, include_counts):
        nonlocal y, table_ids, annotation_right
        title = ["VIRGINIA ROADWAY CRASH SUMMARY" if include_counts else "CRASH SEVERITY LEGEND",
                 "%s  |  Version %s  |  Build %s" % (CREATED_BY, APP_VERSION, BUILD_DATE),
                 "County: %s (VDOT %s)" % (cname, ccode),
                 "Road: %s" % road_label,
                 "Mileposts: %s" % mp_label,
                 "VDOT RTE_NM: %s" % ", ".join(rte_names),
                 "Years: %s" % years_txt,
                 "VDOT crash data last updated: %s" % snaps]
        for i, t in enumerate(title):
            y, n = dgn.wrapped_text(t, x0, y, h * (1.3 if i == 0 else 1),
                                    level_id, annotation_width)
            table_ids += n
        y -= gap
        # columns sized from measured text
        hdr = ["Code", "Severity"] + (["Crashes"] if include_counts else []) + (["Color"] if want_color else [])
        rows = []
        for s in SEV_ORDER:
            r = [s if s != "U" else "?", SEV_LABEL[s]]
            if include_counts:
                r.append(str(counts[s]))
            if want_color:
                r.append(SEV_COLOR_NAME[s])
            rows.append((s, r))
        if include_counts:
            rows.append((None, ["", "TOTAL CRASHES", str(total)] + ([""] if want_color else [])))
        if intersections and P["label_intersections"]:
            r = ["", "VDOT intersection"]
            if include_counts:
                r.append(str(len(intersections)))
            if want_color:
                r.append("Teal" if light else "Cyan")
            rows.append(("INT", r))
        widths = [max(dgn.measure(t, h)[0] for t in [hdr[i]] + [r[i] for _, r in rows if r[i]]) for i in range(len(hdr))]
        if want_color:
            widths[-1] += h * 2.0
        pad = h * 0.6
        colx = [x0]
        for w in widths:
            colx.append(colx[-1] + w + 2 * pad)
        annotation_right = max(annotation_right, colx[-1], x0 + annotation_width)
        row_h = h + 2 * pad
        top = y
        allrows = [(None, hdr)] + rows
        for ri, (s, r) in enumerate(allrows):
            for ci, t in enumerate(r):
                if not t:
                    continue
                tx = colx[ci] + pad + (h * 2.0 if (want_color and ci == len(hdr) - 1 and s) else 0)
                if include_counts and ci == 2:
                    tx = colx[ci + 1] - pad - dgn.measure(t, h)[0]
                dgn.text(t, tx, y - pad, h, level_id)
                table_ids += 1
            if s == "INT":
                # Same filled triangle as the map; color column if present, else the Code column.
                sx = colx[-2] + pad + h * 0.7 if want_color else (colx[0] + colx[1]) / 2.0
                dgn.triangle(DPoint3d(sx, y - row_h / 2.0, 0), h * 0.55, level_id, intersection_rgb)
            elif want_color and s:
                dgn.marker(DPoint3d(colx[-2] + pad + h * 0.7, y - row_h / 2.0, 0),
                           h * 0.45, level_id, severity_rgb[s])
            y -= row_h
        for yy in [top - i * row_h for i in range(len(allrows) + 1)]:
            dgn.linestring([DPoint3d(colx[0], yy, 0), DPoint3d(colx[-1], yy, 0)], level_id, dgn.aux_rgb, 0)
        y -= gap * 2
        notes = []
        if include_counts:
            notes.append("Counts are crashes (unique DOCUMENT_NBR), not persons injured or killed.")
            notes.append("Total crashes: %d. Mapped crashes: %d. Marker locations: %d." %
                         (total, len(valid), len(locations)))
            if counts["U"]:
                notes.append("Unknown/unmapped severity values: %d (%s)." % (counts["U"], ", ".join(unk_values)))
            notes.append("Selection: VDOT route attribution (RTE_NM) + PHYSICAL_JURIS = %s." % ccode)
        notes += partial
        if coincident_locations:
            notes.append("Numbered rings indicate coincident crashes; marker color shows highest severity at that location.")
        if want_color:
            notes.append("Solid circular markers are colored by severity.")
        if P["label_intersections"]:
            notes.append("Triangles: %d current VDOT route intersections; connecting routes labeled in yellow." %
                         len(intersections))
        if mile_markers:
            notes.append("Diamonds: %s (green) and %s (red) of the mapped section, %s." % (
                mile_markers[0]["label"], mile_markers[1]["label"], re.sub(r"\s+", " ", mile_markers[0]["route"].strip())))
        if milepost_labels:
            notes.append("Green MILE panels: %d mileposts every %s mi from VDOT LRS measures (level %s)." % (
                len(milepost_labels), fmt_ft(P["milepost_interval"]), LEVELS["milepost_label"]))
        if P["label_collision"]:
            notes.append("Crash labels show the collision type (level %s)." % LEVELS["collision_label"])
        notes.append("Source: VDOT / Virginia Roads (virginiaroads.org).")
        notes.append("Map generated %s." % today.isoformat())
        for t in notes:
            y, n = dgn.wrapped_text(t, x0, y, h * 0.8, level_id, annotation_width, TEXT_RGB)
            table_ids += n

    def collision_block(level_id):
        """Second table: crashes by collision type, most frequent first."""
        nonlocal y, table_ids, annotation_right
        y -= gap * 2
        y, n = dgn.wrapped_text("CRASHES BY COLLISION TYPE", x0, y, h * 1.3, level_id, annotation_width)
        table_ids += n
        y, n = dgn.wrapped_text("Mileposts: %s  |  Years: %s" % (mp_label, years_txt), x0, y, h, level_id,
                                annotation_width)
        table_ids += n
        y -= gap
        rows = [["Collision type", "Crashes", "Percent"]]
        rows += [[name, str(count), "%.1f%%" % (100.0 * count / total)] for name, count in collision_counts]
        rows.append(["TOTAL CRASHES", str(total), "100.0%" if total else ""])
        widths = [max(dgn.measure(r[i], h)[0] for r in rows if r[i]) for i in range(3)]
        pad = h * 0.6
        colx = [x0]
        for w in widths:
            colx.append(colx[-1] + w + 2 * pad)
        annotation_right = max(annotation_right, colx[-1])
        row_h = h + 2 * pad
        top = y
        for r in rows:
            for ci, t in enumerate(r):
                if not t:
                    continue
                tx = colx[ci] + pad if ci == 0 else colx[ci + 1] - pad - dgn.measure(t, h)[0]
                dgn.text(t, tx, y - pad, h, level_id)
                table_ids += 1
            y -= row_h
        for yy in [top - i * row_h for i in range(len(rows) + 1)]:
            dgn.linestring([DPoint3d(colx[0], yy, 0), DPoint3d(colx[-1], yy, 0)], level_id, dgn.aux_rgb, 0)
        y -= gap * 2
        y, n = dgn.wrapped_text(CRASH_DISCLAIMER, x0, y, h, level_id, max(annotation_width, colx[-1] - x0),
                                DISCLAIMER_RGB)
        table_ids += n

    if want_table:
        rows_block(lvl["table"], True)
        collision_block(lvl["table"])
    elif want_color:
        rows_block(lvl["legend"], False)
    ui.set_status("Staging GIS exports and verification report...", 85)
    dgn.generated_bounds = (cxmin - radius * 3, min(cymin, y), max(cxmax + radius * 5, annotation_right),
                            cymax + h * 2)
    for bounds in [layout["bounds"] for layout in intersection_layouts.values()] + extra_bounds:
        a, b, c, e = bounds
        left, bottom, right, top = dgn.generated_bounds
        dgn.generated_bounds = (min(left, a), min(bottom, b), max(right, c), max(top, e))

    # ---------------- stage a unique companion GIS package
    run_id = datetime.datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
    # Keep the longest export path (the tag appears in the folder and the file name) under Windows' 260 characters.
    years_tag = years_txt.replace(", ", "_")[:24]
    max_route = (235 - len(output_root) - 37) // 2 - (len(ccode) + 3 + len(years_tag) + len(run_id))
    route_tag = re.sub(r"[^A-Za-z0-9_-]", "_", "_".join(keys))[:max(6, min(40, max_route))]
    tag = "%s_%s_%s_%s" % (ccode, route_tag, years_tag, run_id)
    final_dir = os.path.join(output_root, "run_" + tag)
    out_dir = tempfile.mkdtemp(prefix=".va-crash-stage-", dir=output_root)
    dgn.stage_dir = out_dir

    def write_json(name, obj):
        atomic_json(os.path.join(out_dir, name), obj)

    def drawn(rgb):
        return getattr(dgn, "drawn_rgb", {}).get(tuple(rgb), tuple(rgb))

    def crash_colors(c):
        if c["key"] not in map_of:
            return {}
        sev, rgb = map_of[c["key"]]
        props = map_color_props(drawn(rgb), SEV_COLOR_NAME[sev] if want_color else "Single color")
        props.update(_MAP_SEV=sev, _MAP_LABEL="%s - %s" % (sev, SEV_LABEL[sev]))
        return props

    write_json("county_%s.geojson" % tag, {"type": "FeatureCollection", "features": [
        {"type": "Feature", "properties": dict(county, **map_color_props(drawn(COUNTY_RGB), "Gray dashed")),
         "geometry": county_geojson(rings)}]})
    write_json("road_%s.geojson" % tag, {"type": "FeatureCollection", "features": [
        {"type": "Feature", "properties": dict({"RTE_BASE": k, "RTE_NM": sorted(groups[k]["names"])},
                                               **map_color_props(drawn(road_rgb), "Green")),
         "geometry": {"type": "MultiLineString", "coordinates": groups[k]["paths"]}} for k in keys]})
    write_json("intersections_%s.geojson" % tag, {"type": "FeatureCollection", "features": [
        {"type": "Feature", "properties": dict(record["attrs"], _COORD_EPSG=4326,
            _DGN_ELEMENT_ID=record["element_id"], _DGN_LABEL_ELEMENT_IDS=record["label_element_ids"],
            _ROUTE_DISTANCE_M=record["distance_m"],
            _CONNECTING_ROUTES="; ".join(record.get("connecting_routes") or []),
            _SELECTED_ROUTES="; ".join(record.get("selected_routes") or []),
            _NOTE=record.get("note", ""),
            **map_color_props(drawn(intersection_rgb), "Teal" if light else "Cyan")),
         "geometry": {"type": "Point", "coordinates": [record["x"], record["y"]]}}
        for record in intersections]})
    write_json("crashes_%s.geojson" % tag, {"type": "FeatureCollection", "features": [
        {"type": "Feature", "properties": dict(c["attrs"], _SOURCE_LAYER=c["layer"], _SEV_NORM=c["sev"],
                                               _COORD_EPSG=4326, _DGN_ELEMENT_ID=elem_of.get(c["key"]),
                                               _GEOMETRY_SOURCE_LAYER=c.get("geometry_source_layer", c["layer"]),
                                               **crash_colors(c)),
         "geometry": None if not valid_xy(c["x"], c["y"]) else {
             "type": "Point", "coordinates": [float(c["x"]), float(c["y"])]}}
        for c in crashes]})
    import csv
    allf = sorted({k for c in crashes for k in c["attrs"]})
    with open(os.path.join(out_dir, "crashes_%s.csv" % tag), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["_DGN_ELEMENT_ID", "_SOURCE_LAYER", "_SEV_NORM", "_COORD_EPSG", "_X", "_Y"] + allf)
        for c in crashes:
            w.writerow([elem_of.get(c["key"]), c["layer"], c["sev"], c["epsg"], c["x"], c["y"]] +
                       [c["attrs"].get(k) for k in allf])
    manifest = {
        "generator": "VA_Crash_Map_MicroStation_v2", "app_version": APP_VERSION, "build_date": BUILD_DATE,
        "created_by": CREATED_BY.split(":", 1)[1].strip(), "run_id": run_id, "status": "staged",
        "element_ids": list(map(str, dgn.created_ids)),
        "previous_element_ids": [dgn.ref_id(r) for r in existing],
        "created": datetime.datetime.now().isoformat(timespec="seconds"),
        "dgn": dgn_path, "model": info.get("model"), "dgn_gcs": info.get("gcs"),
        "host": info.get("host"),
        "county": {"name": cname, "vdot_code": ccode, "fips": county["STCOFIPS"]},
        "road_input": road_in, "routes": keys, "rte_nm_filter": rte_names, "years": years,
        "mileposts": {"applied": bool(mp_range), "label": mp_label,
                      "from": mp_range[0] if mp_range else None, "to": mp_range[1] if mp_range else None,
                      "crash_field": CRASH_MILEPOST_FIELD, "tolerance": MP_TOLERANCE,
                      "lrs_ranges_in_county": {n: list(r) for n, r in sorted(lrs_ranges.items())}},
        "sources": {l: {"url": u, "snapshot_lastEditDate": m["_snapshot"], "native_epsg": m["_epsg"],
                        "years_available": m["_available_years"]} for l, u, m in layers},
        "boundary_source": URL_JURIS, "route_source": URL_ROUTES, "portal": PORTAL,
        "intersections": dict(intersection_source, labels_enabled=P["label_intersections"]),
        "collision_types": dict(collision_counts), "collision_labels": P["label_collision"],
        "mile_markers": [{k: v for k, v in marker.items() if k != "rgb"} for marker in mile_markers],
        "milepost_labels": milepost_labels,
        "milepost_interval_mi": P["milepost_interval"] if P["label_mileposts"] else None,
        "filters": filters, "counts": counts, "total": total,
        "counts_by_year": {str(k): v for k, v in sorted(by_year.items(), key=lambda kv: (kv[0] is None, kv[0]))},
        "duplicates_removed": dup_count, "no_geometry": len(no_geom),
        "duplicate_conflicts": duplicate_conflicts,
        "mapped_crashes": len(valid), "marker_locations": len(locations),
        "coincident_locations": coincident_locations, "coordinate_epsg": 4326,
        "appearance": {"marker_radius_ft": P["marker_ft"], "text_height_ft": P["text_ft"],
                       "theme": P["theme"], "table_text_rgb": TEXT_RGB, "marker_style": "solid circle"},
        "symbology": {"crash_colors": ({s: rgb_hex(drawn(severity_rgb[s])) for s in SEV_ORDER} if want_color
                                       else {"all": rgb_hex(drawn(single_crash_rgb(light)))}),
                      "road": rgb_hex(drawn(road_rgb)), "county": rgb_hex(drawn(COUNTY_RGB)),
                      "intersection": rgb_hex(drawn(intersection_rgb)),
                      "rule": "Each crash takes the color of its drawn marker: the highest severity at its location."},
        "focus_bounds_uor": dgn.generated_bounds,
        "item_type": {"library": CRASH_ITEM_LIBRARY, "item_type": CRASH_ITEM_TYPE,
                      "markers_tagged": getattr(dgn, "items_attached", 0),
                      "failures": getattr(dgn, "item_failures", 0),
                      "properties": [n for n, _, _ in CRASH_ITEM_PROPERTIES]},
        "qc_outside_county_polygon": outside, "qc_other_jurisdiction_inside_county": qc_other_juris,
        "reprojection_warnings": dgn.reproj_warn, "colors": {str(k): v for k, v in dgn.color_report.items()},
        "levels": {k: LEVELS[k] for k in lvl}, "table": want_table, "colorized": want_color,
        "field_name_mapping": "GeoJSON/CSV keep full source field names (no shapefile truncation).",
        "note": "Dated VDOT snapshot. Coincident crashes share a marker ID; color shows highest severity.",
        "warnings": list(WARNINGS), "package": final_dir,
    }
    dgn.manifest = manifest
    dgn.manifest_path = os.path.join(out_dir, "manifest_%s.json" % tag)
    write_json("manifest_%s.json" % tag, manifest)

    created = {k: len(v) for k, v in ids.items()}
    verify = dgn.elements_on_levels(set(lvl.values()))
    verified_ids = {dgn.ref_id(r) for r in verify}
    if not set(map(str, dgn.created_ids)).issubset(verified_ids):
        raise RuntimeError("Some generated elements could not be read back from the target model.")
    rep = []
    rep.append("VIRGINIA ROADWAY CRASH MAP v%s - REPORT (%s)" % (APP_VERSION,
                                                              datetime.datetime.now().isoformat(timespec="seconds")))
    rep.append("%s  |  Build %s" % (CREATED_BY, BUILD_DATE))
    rep.append("DGN: %s  | model: %s" % (dgn_path, info.get("model")))
    rep.append("DGN GCS: %s | units: %s" % (info.get("gcs"), info.get("master_units")))
    if info.get("host"):
        rep.append("Host: %s %s (Python %s)" % (info["host"].get("name"), info["host"].get("version"),
                                                info["host"].get("python")))
    rep.append("Transform: all service geometry requested in EPSG:4326 -> DGN GCS via MicroStation "
               "(LatLongFromLatLong + UorsFromLatLong). GeoJSON/CSV coordinate EPSG:4326. "
               "Reprojection failures: %d." % dgn.reproj_warn)
    rep.append("County: %s (VDOT code %s, FIPS %s)" % (cname, ccode, county["STCOFIPS"]))
    rep.append("Road: %s | RTE_NM: %s" % (road_label, ", ".join(rte_names)))
    rep.append("Mileposts: %s%s" % (mp_label, " (crash %s filter, +/- %.3f mi)" % (CRASH_MILEPOST_FIELD, MP_TOLERANCE)
                                    if mp_range else ""))
    rep.append("Intersections: %d current VDOT GIS junctions, %s." %
               (len(intersections), "solid triangles; " + INTERSECTION_DESCRIPTION + " labels; connecting routes in yellow"
                if P["label_intersections"] else "not drawn (intersection labels unchecked); exported only"))
    rep.append("Intersection source: %s | snapshot: %s | method: %s + %.0f-meter route tolerance; "
               "not filtered by crash years. Route street names: %s. QC: %s" %
               (URL_INTERSECTIONS, intersection_source["snapshot_lastEditDate"],
                intersection_source.get("method", "unknown"), INTERSECTION_TOLERANCE_M,
                ", ".join(intersection_source.get("route_street_names") or []) or "none",
                intersection_source["qc"]))
    rep.append("Years: %s" % years_txt)
    for l, wq in filters.items():
        rep.append("Filter [%s]: %s" % (l, wq))
    rep.append("Sources: " + snaps + " | " + PORTAL)
    rep.append("Unique crashes: %d | mapped crashes: %d | marker locations: %d | missing/invalid geometry: %d" %
               (total, len(valid), len(locations), len(no_geom)))
    rep.append("Duplicates removed: %d | conflicting duplicates: %d | coincident locations: %d" %
               (dup_count, len(duplicate_conflicts), coincident_locations))
    rep.append("By severity: " + ", ".join("%s %s=%d" % (s, SEV_LABEL[s], counts[s]) for s in SEV_ORDER))
    for yv in sorted(by_year, key=lambda v: (v is None, v)):
        rep.append("  %s: %s (total %d)" % (yv, ", ".join("%s=%d" % (s, by_year[yv][s]) for s in SEV_ORDER),
                                          sum(by_year[yv].values())))
    if unk_values:
        rep.append("Unknown/unmapped severity values: %s" % unk_values)
    rep.append("By collision type: " + "; ".join("%s=%d" % item for item in collision_counts))
    if mile_markers:
        rep.append("Mile markers (%s): %s; %s." % (re.sub(r"\s+", " ", mile_markers[0]["route"].strip()),
                                                   mile_markers[0]["label"], mile_markers[1]["label"]))
    rep.append("Milepost labels: %s" % ("%d every %s mi" % (len(milepost_labels), fmt_ft(P["milepost_interval"]))
                                        if P["label_mileposts"] else "off"))
    rep.append("Collision type labels on crashes: %s" % ("on (%d)" % len(ids["collision_label"])
                                                         if P["label_collision"] else "off"))
    rep.append("QC: %d selected crashes plot outside the county polygon (positional discrepancy; still included "
               "because selection is by VDOT attribution)." % outside)
    rep.append("QC: %d crashes on the same route(s) inside the county polygon are coded to another jurisdiction "
               "(e.g. incorporated towns) and were NOT included." % qc_other_juris)
    rep.append("Elements created: %s | pre-replacement elements on crash-map levels: %d | text/table items: %d"
               % (created, len(verify), table_ids))
    rep.append("Marker fill: %s" % ({True: "solid fill applied", False: "solid fill failed",
                                     None: "n/a"}[dgn.fill_ok]))
    rep.append("Colors: " + "; ".join("%s -> %s" % (k, v) for k, v in dgn.color_report.items()))
    rep.append("Crash Item Type %s:%s attached to %d of %d crash markers." %
               (CRASH_ITEM_LIBRARY, CRASH_ITEM_TYPE, getattr(dgn, "items_attached", 0), len(locations)))
    rep.append("Levels: " + ", ".join(LEVELS[k] for k in lvl))
    rep.append("Table: %s | Colorized: %s" % (want_table, want_color))
    for pnote in partial:
        rep.append("Note: " + pnote)
    rep.append("Sizes: marker radius %.2f feet; text height %.2f feet. Theme: %s. Table text: white." %
               (P["marker_ft"], P["text_ft"], P["theme"]))
    rep.append("Companion package: %s" % final_dir)
    rep.append("Limitations: attributes are preserved in the companion GeoJSON/CSV keyed by element ID, not as "
               "DGN business properties; route geometry is clipped to the county for display only.")
    report_path = os.path.join(out_dir, "report_%s.txt" % tag)
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(rep + ["", "STATUS: STAGED - replacement and final save have not completed.", "", "LOG:"] + LOG))

    # Save the replacement while old geometry still exists; publish recovery
    # metadata before the only irreversible step (deleting previous output).
    ui.set_status("Saving new geometry; previous output is still retained...", 92)
    save_status = dgn.file.ProcessChanges(save_reason())
    if not Dgn._ok(save_status):
        raise RuntimeError("Initial DGN save failed: %s. Previous output has not been deleted." % save_status)
    dgn.saved_new = True
    manifest["status"] = "new_saved_previous_retained"
    write_json("manifest_%s.json" % tag, manifest)
    ui.check_cancel()
    publish_directory(out_dir, final_dir)
    dgn.stage_dir = None
    out_dir = final_dir
    dgn.manifest_path = os.path.join(final_dir, "manifest_%s.json" % tag)
    report_path = os.path.join(final_dir, "report_%s.txt" % tag)
    ui.committing = True
    ui.set_status("Replacing prior owned output and completing save...", 96)
    dgn.rollback_allowed = False
    manifest["status"] = "replacement_in_progress"
    atomic_json(dgn.manifest_path, manifest)
    removed = dgn.delete_refs(existing) if existing else 0
    try:
        view_msg = dgn.fit_focus()
    except Exception as e:
        view_msg = "Focused view fitting unavailable; current view retained where possible: %s" % e
        warn(view_msg)
    final_status = dgn.file.ProcessChanges(save_reason())
    if not Dgn._ok(final_status):
        raise RuntimeError("Final save failed: %s. Recovery manifest: %s" % (final_status, dgn.manifest_path))
    verified_ids = {dgn.ref_id(r) for r in dgn.elements_on_levels(dgn.run_level_ids)}
    if not set(map(str, dgn.created_ids)).issubset(verified_ids) or set(manifest["previous_element_ids"]) & verified_ids:
        raise RuntimeError("Post-replacement verification failed. Recovery manifest: " + dgn.manifest_path)
    rep.append("Previous owned elements removed: %d. Legacy elements preserved: %d." % (removed, len(untracked)))
    rep.append("Design saved: YES (initial %s, final %s). %s" % (save_status, final_status, view_msg))
    manifest.update({"status": "complete_with_warnings" if WARNINGS else "complete",
                     "warnings": list(WARNINGS), "removed_previous_elements": removed,
                     "save_confirmed": True, "view": view_msg})
    atomic_json(dgn.manifest_path, manifest)
    text = "\n".join(rep + ["", "WARNINGS:"] + WARNINGS + ["", "LOG:"] + LOG)
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(text)
    ui.set_status("Complete%s: %d mapped crashes at %d locations; %d intersections." %
                  (" with warnings" if WARNINGS else "", len(valid), len(locations), len(intersections)), 100)
    print(text)
    try:
        MessageCenter.ShowInfoMessage("VA crash map complete%s: %d crashes" %
                                     (" with warnings" if WARNINGS else "", total), text, False)
    except Exception as e:
        log("MicroStation notification unavailable: %s" % e)
    ui.finish("Complete%s\n\nTotal crashes: %d\nMapped crashes: %d\nMarker locations: %d\n"
              "VDOT intersections: %d (labels %s)\n"
              "Warnings: %d\n\nFull report and GIS package:\n%s\n\n"
              "Create shapefiles writes the county, road, crashes and intersections in the drawing's "
              "coordinate system (%s) with ArcGIS Pro layer files (.lyrx) that use the drawing colors, "
              "in a 'shapefiles' subfolder. Create KML writes the same layers for Google Earth "
              "(.kml + .kmz, drawing colors) in a 'kml' subfolder." %
              (" with warnings" if WARNINGS else "", total, len(valid), len(locations),
               len(intersections), "on" if P["label_intersections"] else "off", len(WARNINGS), out_dir,
               (info.get("gcs") or "DGN GCS").split(" | ")[0]),
              out_dir)


def main():
    global ACTIVE_UI
    LOG.clear()
    WARNINGS.clear()
    ui, dgn = UI(), None
    ACTIVE_UI = ui
    try:
        dgn = Dgn()
        ui.projector = dgn.gcs_projector
        build_map(ui, dgn)
    except Exception as error:
        if dgn is not None:
            recovery = "failed_before_drawing"
            if dgn.rollback_allowed and dgn.created_ids:
                try:
                    dgn.rollback_new(dgn.run_level_ids)
                    if dgn.saved_new:
                        status = dgn.file.ProcessChanges(save_reason())
                        if not Dgn._ok(status):
                            raise RuntimeError("Rollback save failed: %s" % status)
                    recovery = "rolled_back"
                except Exception as rollback_error:
                    recovery = "rollback_failed"
                    log("ERROR: %s; original failure: %s" % (rollback_error, error))
            elif not dgn.rollback_allowed:
                recovery = "replacement_failed_recovery_required"
            if dgn.manifest is not None and dgn.manifest_path:
                dgn.manifest.update({"status": recovery, "error": str(error), "warnings": list(WARNINGS)})
                try:
                    atomic_json(dgn.manifest_path, dgn.manifest)
                    log("Failure/recovery manifest: " + dgn.manifest_path)
                except OSError as manifest_error:
                    log("ERROR: Could not update recovery manifest: %s" % manifest_error)
            if dgn.stage_dir and recovery in ("rolled_back", "failed_before_drawing"):
                # Staging folders contain only this run's flat, explicitly named files.
                try:
                    with os.scandir(dgn.stage_dir) as entries:
                        files = [entry.path for entry in entries if entry.is_file()]
                    for path in files:
                        os.remove(path)
                    os.rmdir(dgn.stage_dir)
                except OSError as cleanup_error:
                    log("ERROR: Staging cleanup failed at %s: %s; original failure: %s" %
                        (dgn.stage_dir, cleanup_error, error))
        if isinstance(error, Cancelled):
            ui.info(str(error))
        else:
            if ui.tk:
                ui.mb.showerror("Virginia Crash Map failed", str(error), parent=ui.tk)
        raise
    finally:
        ACTIVE_UI = None
        ui.close()


if __name__ == "__main__":
    try:
        main()
    except Cancelled as e:
        print(str(e))
        try:
            MessageCenter.ShowInfoMessage(str(e), str(e), False)
        except Exception as notification_error:
            print("MicroStation notification unavailable: %s" % notification_error)
    except Exception as e:
        import traceback
        traceback.print_exc()
        try:
            MessageCenter.ShowErrorMessage("VA crash map failed: %s" % e, traceback.format_exc(), True)
        except Exception as notification_error:
            print("MicroStation error notification unavailable: %s" % notification_error)
