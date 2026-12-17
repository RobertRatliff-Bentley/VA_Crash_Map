Virginia Roadway Crash Map for MicroStation VBA  -  source files, version 2.13.1
Created By: Robert Ratliff
================================================================================

This folder holds the Visual Basic source of the crash-map macro. Follow the steps
below to build it into a MicroStation VBA project (.mvba) yourself.


FILES
-----
  modCrashRun.bas        The one macro shown in MicroStation's macro list: VA_Crash_Map
  modCrashMap.bas        Main program: VDOT queries, map, tables, exports
  modCrashLib.bas        Web requests, JSON, geometry and file helpers
  modCrashDraw.bas       Drawing in the DGN (levels, lines, markers, text)
  modCrashLogo.bas       VDOT logo used on the form

  frmCrashMap.frm/.frx       Options form (county, road, years, options, export folder)
  frmCrashPick.frm/.frx      List picker (several counties or routes matched)
  frmCrashMP.frm/.frx        Milepost range form
  frmCrashProgress.frm/.frx  Progress bar with Cancel

Each .frm must stay in the same folder as its .frx. The .frx is the form's layout
and cannot be opened in a text editor.


READ THIS FIRST
---------------
1. This exact version has not been compiled.
   The last version that was built and tested in MicroStation was 2.10.1. The
   modules were then changed to 2.13.1 without being compiled, so Debug > Compile
   will probably stop on a few errors the first time. See "IF COMPILE STOPS ON AN
   ERROR" below. Added since 2.10.1:
     - "VDOT crash data last updated" line in the summary table heading
     - second table "Crashes by collision type" (type, count, percent)
     - green BEGIN and red END mile-marker diamonds labeled with their milepost
     - option "Label collision type on crashes" (checked by default;
       "Label intersections" is unchecked by default)
     - County and Road start with the last ones used; Years always starts as "all"
     - with "Label intersections" unchecked, no intersection triangles are drawn
       (intersections are still exported)
     - option "Label mileposts on map, every (miles):" (checked, 0.5 mi by default):
       green VDOT-style milepost panels (MILE, stacked digits, .5) beside the route,
       placed from the LRS milepost measures, on level VA_Crash_Milepost_Labels
     - red data disclaimer (Traffic Engineering GIS) under the collision-type table

2. Saved copies of this macro have been removed on this PC.
   On 2026-11-12 every newly saved .mvba containing this project was deleted from
   disk seconds after it was written. The cause was not confirmed; it looked like
   the PC's security software. If your saved project disappears after step 7, that
   is what happened, and IT has to allow the file. These steps do not get around it.


BUILD STEPS (MicroStation 2026 / CONNECT Edition)
-------------------------------------------------
1. Open MicroStation and any DGN file.

2. Create an empty VBA project.
   Ribbon: Utilities tab > Macros group > Project Manager.
   Click "New Project", choose a folder, and name the file, for example
       Virginia Crash Map for VBA.mvba

3. Open the Visual Basic Editor.
   In Project Manager select the new project and click the Visual Basic Editor
   button (or press Alt+F11).

4. Name the project VACrashMap.
   Click the project in the Project Explorer (Ctrl+R), press F4 for Properties,
   and change (Name) to
       VACrashMap
   The run key-ins in step 8 use this name.

5. Import the nine source files.
   File > Import File... (Ctrl+M), one file at a time:
       modCrashLib.bas
       modCrashDraw.bas
       modCrashLogo.bas
       modCrashMap.bas
       modCrashRun.bas
       frmCrashPick.frm
       frmCrashMP.frm
       frmCrashProgress.frm
       frmCrashMap.frm
   You should end up with five entries under Modules and four under Forms.

   Updating a project you already built: right-click each old module and form >
   Remove (answer No to exporting), then import all nine files again.
   If the new project came with an empty "Module1", right-click it > Remove
   (answer No to exporting it).

6. Compile.
   Debug > Compile VACrashMap.
   No message means it compiled. No extra references are needed: Tools > References
   only needs the two that are set automatically ("Bentley MicroStation DGN ...
   Object Library" and, once a form is imported, "Microsoft Forms 2.0 Object
   Library"). Everything else (web requests, dictionaries, folder picker) is created
   at run time.

7. Save.
   File > Save (Ctrl+S) in the Visual Basic Editor.

8. Run it.
   MicroStation key-in:
       vba run [VACrashMap]VA_Crash_Map
   or pick VA_Crash_Map in the Utilities > Macros drop-down and press Play.
   It is the only entry the project shows in that list.

   KML for an earlier run: use the "Create KML..." button on the form.
   The unattended macros VA_Crash_Map_KML and VA_Crash_Map_Preset are still in
   modCrashMap but are hidden from the list (Option Private Module); whether the
   "vba run" key-in can still start a hidden macro has not been tested.

   In a later MicroStation session, load the project first:
       vba load "C:\full\path\Virginia Crash Map for VBA.mvba"
   or tick Auto-Load for it in Project Manager.


IF COMPILE STOPS ON AN ERROR
----------------------------
The editor highlights the line and shows a message such as "Variable not defined"
or "Sub or Function not defined". Note
    - the message,
    - the module name (title bar),
    - the highlighted line,
and send those back. Fix, then Debug > Compile again until it is silent; the
compiler reports one error at a time.


NOTES
-----
- "Label collision type on crashes": the form layout file (frmCrashMap.frx) is from
  2.10.1 and has no such check box, so the form adds it when it opens and moves the
  controls below it down. The "Label mileposts" check box and its interval list
  are added the same way. This code is also new and uncompiled.
- The macro needs internet access to the VDOT / Virginia Roads ArcGIS services.
- Different from the Python script: no shapefile export and no KMZ. County is a
  drop-down that jumps to the name as you type (it completes from the first
  letters); Road filters its list by any part of the route number or name.
- Output goes to the export folder chosen on the form, in a run_... subfolder
  (GeoJSON, CSV, KML, manifest and report).
