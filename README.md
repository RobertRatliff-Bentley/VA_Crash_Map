# Virginia Crash Map for MicroStation

**Website:** https://robertratliff-bentley.github.io/VA_Crash_Map/

Draws a georeferenced crash map for a Virginia county and route in the active
MicroStation / OpenRoads Designer DGN. It uses the public VDOT and Virginia Roads
ArcGIS crash and LRS services and includes:

- Crash markers colored by severity, with optional collision-type labels
- Summary tables: severity, collision type, mile-marker start and end, and the
  date the VDOT crash service was last updated
- A searchable County and Road drop-down built from the county's LRS routes
- Optional intersection labels and half-mile milepost labels (green VDOT-style panels)
- A red disclaimer under the collision-type table
- Exports (CSV, GeoJSON, KML, shapefile)

Current version: **2.13.1**

## Demo

https://github.com/user-attachments/assets/16a0cbcb-a7d0-43d4-be14-7e11991f4346

## Job Aid

Step-by-step guide for the VBA macro (load, run, options, results, troubleshooting):

- [Job Aid (PDF)](docs/VA_Crash_Map_2.13.1_Job_Aid.pdf)
- [Job Aid (PowerPoint)](docs/VA_Crash_Map_2.13.1_Job_Aid.pptx)

## Install (Python macro, recommended)

1. Download the latest release zip from the **Releases** page and unzip it.
2. Double-click `Install.bat`.
   - Copies `VA_Crash_Map_MicroStation.py` to `%LOCALAPPDATA%\VA_Crash_Map`.
   - Also copies it into each `Standards\Macros` / `Organization\Macros` folder
     found under `C:\ProgramData\Bentley`, so it appears in the Python Manager.
     Run as administrator if those folders are read-only.
   - To install somewhere else:
     `powershell -ExecutionPolicy Bypass -File Install-VACrashMap.ps1 -Target "D:\CAD\Macros"`
3. In MicroStation: **Utilities > Python Manager**, load and run
   `VA_Crash_Map_MicroStation.py`, or key in
   `python run "%LOCALAPPDATA%\VA_Crash_Map\VA_Crash_Map_MicroStation.py"`.

To uninstall, run `Install.bat /uninstall`.

Requirements: MicroStation 2024+ or OpenRoads Designer 2025+ with Python
enabled, and network access to `*.arcgis.com` and VDOT GIS services.

## VBA version

The compiled macro is [`vba/Virginia_Crash_Map_VBA.mvba`](vba/Virginia_Crash_Map_VBA.mvba) (also attached to each release). In MicroStation,
key in `vba load "<path>\Virginia_Crash_Map_VBA.mvba"`, then `vba run [VACrashMap]VA_Crash_Map`.
If your security software removes the `.mvba`, ask IT to allow it.

`vba/` also holds the VBA port as importable source (`.bas`, `.frm`, `.frx`).
See [`vba/README.txt`](vba/README.txt) to build it yourself.

## Repository layout

| Path | Contents |
|---|---|
| `src/` | Python macro |
| `installer/` | `Install.bat` and `Install-VACrashMap.ps1` |
| `vba/` | VBA source and build notes |
| `docs/` | Job Aid (PDF and PowerPoint) |
| `build-release.ps1` | Builds the release zip in `dist/` |

## Data

Crash data: Virginia Department of Transportation, via public ArcGIS REST
services. Results depend on the services being available and up to date.
