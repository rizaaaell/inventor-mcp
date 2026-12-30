---
name: inventor-drawing
description: Make 2D engineering drawings (.idw) of Inventor parts and assemblies through the inventor-mcp server - views, sections, details, centerlines, dimensions, hole and chamfer notes, tolerances, GD&T, datums, surface finish, title block, parts list, balloons, exploded views, PDF export. Use whenever the user asks for a drawing, gambar teknik, gamtek, drawing kerja, technical drawing, gambar komposit, composite or layup drawing, section view, potongan, parts list, balon, BOM on a drawing, or a PDF of a part or assembly, and whenever the mcp__inventor__ drawing tools (create_drawing, add_base_view, add_dimension, list_views, ...) are involved.
---

# Inventor drawings through MCP

The drawing tools build a whole sheet from a saved model: views, annotations, title block,
then PDF. The judgement calls (which views, which dimensions, where things go) are yours;
the tools place things where you say and tell you when something collides.

## Before you start

- Inventor must be running; call `connect`. If a call hangs, Inventor is probably showing a
  dialog. Ask the user to click it; you cannot. Do not start a second Inventor.
- The model must be saved (`save_document("C:/.../part.ipt")`). Views reference files.
- Work only in the user's test or project folders. Do not delete or overwrite other files.

**Ask first, once.** Look in the model, its iProperties and files the user pointed to. Then
ask in one message for whatever is still missing and only the user can know:

- who reads the drawing and what for (workshop, cost report, both);
- raw material and stock; for a laminate the layup: plies in order, material, gsm, core, inserts;
- **function: how the part is mounted (which holes, faces or edges), what mates with it and
  what must line up.** Datums, fits and GD&T follow from this and the model does not show it,
  so always ask unless the user or an assembly already tells you;
- **what counts as one part**: CAD may split a part to make modelling easier (a hoop drawn as
  ten tube pieces). Name the pieces you would join and let the user confirm;
- title block: part number, revision, who made and who checked it.

Do not hold up the views and sizes while waiting. What stays unanswered is printed as "TBD",
never guessed, and listed as a question in the report.

## Two coordinate frames (the most common source of mistakes)

| Used by | Frame |
|---|---|
| `add_base_view`, `add_projected_view`, `add_section_view` (its `x, y`), `add_detail_view` (its `x, y`), `add_parts_list` | **sheet mm** from the sheet's bottom-left corner |
| everything that points at geometry inside a view: section line ends, detail centre, `add_dimension`, notes, GD&T, datums, surface finish, `move_dimension` | **model mm from the view centre**, x right and y up on the sheet |

Inside a view, a point (x, y) means "x model-mm right of the view centre", whatever the
scale. For a flange of Ø120 in a 1:2 view, its rim is at y = ±60, not ±30.

A3 landscape: sheet 420 x 297, border 10..410 x 10..287. The Arjuna title block covers
about x 128..410, y 10..40; a parts list goes on top of it at the right. Read the exact
boxes from `list_views` (`border_mm`, `title_block_mm`).

## Profiles

`create_drawing(profile="default")` sets the template and the drawing standard:

- `default`: Arjuna A3 template, **third angle**, mm, one decimal with a comma and no
  trailing zeros, labels like `A-A ( 1 : 1 )`, letter-only section marks, chain-line
  centerlines, general tolerances in the title block, DOCUMENT TYPE and APPROVED BY
  filled on the first view, Arjuna parts list layout. Needs the migrated template in
  `references/templates/2027/` (not in git).
- `iso`: Inventor's own ISO.idw with the same settings, for machines without team files.

Profiles are JSON in `drawing_profiles/`, documented in `docs/drawing-profiles.md`.
Third angle: a projected view placed **above** the parent is the top view, to the
**right** the right-side view.

## Choosing views

1. **Front view = the most informative view.** `orientation="front"` looks along the
   model's -Z axis. A turned part or flange modelled about Z shows its circular face.
2. **Fewest views that define the part.** Usually front + one projected or section view.
   A plain (not sectioned) orthographic view of a part with bores or holes gets
   `style="hidden"`, so the bore shows as dashed lines even when a section also shows it
   (a hollow shaft's side view, a flange's edge view). Section views stay without hidden
   lines (ISO 128); the iso view stays `visible`.
3. **Section** when there are internal features (bores, counterbores, through holes).
   Draw the section line across the whole part (extend past the outline), through the
   features you want cut. A section through two opposite bolt holes shows them cut.
4. **Detail view** for small features (grooves, small chamfers) at 2:1 or more.
5. **Isometric** in a free corner at a smaller scale, as Arjuna drawings have one.
6. Scale: standard ratios only (1:1, 1:2, 1:5, 2:1). Small parts (under ~100 mm) on A3
   read better at 2:1. Leave 25-35 mm around each view for dimensions. Fix a view later
   with `move_view(view, x, y, scale)` (projected views follow; a spot outside the border
   or on something else is refused) or `delete_view(view)` (its child views go too).
   Move views before dimensioning; annotations do not follow a rescale well. `add_base_view` refuses a view that leaves the border or overlaps the
   title block, another view or the parts list, and says where it would sit; move it or
   change the scale.
7. View names come back in tool results (`VIEW1`, `A`, ...). A rejected view still uses up
   its name, so read the name from the result.

## Annotating

Run `add_centerlines(view)` on every view that shows holes, cylinders or revolved
features. It draws axes over the full feature length and center marks that run past
each circle, in chain line.

### Dimension strategy

1. `retrieve_dimensions(view)` on the view where the model's sketch dimensions read best
   (often a side or top view). It arranges them and pushes overlapping texts apart.
2. `list_dimensions()` then `delete_dimension("i,j")` for duplicates and dimensions that
   belong elsewhere. Every size appears once.
3. Add what is missing with `add_dimension`:
   - turned parts: diameters as `vertical` (or `horizontal`) dimensions with `prefix="Ø"`
     in the section or side view, stacked outside the outline, smallest nearest;
   - `diameter` / `radius` for circles seen as circles;
   - `angle` for hole spacing (vertex on the bore circle);
   - the length of one edge: `horizontal` / `vertical` / `aligned` with both points on
     that edge;
   - a sloped wall: `line_angle` with one point on the slope and one on the face it is
     measured from;
   - a size from an axis: put that point on the straight centerline (from
     `add_centerlines`), away from any edge; a centerline nearer than every curve wins.
   - A rounded corner on a curved face (torus, fillet across a revolve) shows as a spline
     and takes no `radius` dimension; the tool refuses a point more than 1,5 mm from a
     real arc. State such radii with `add_note` (with `leader_x/leader_y` for an arrow).
4. Text goes **outside the part**: dimensions, radius and hole notes, frames, datums. Also when the extension lines are long; inside
   is a last resort (see "Crowded corner" in `inventor-drawing-audit`). Never dimension to a hidden line. The text
   lands a few mm from where you ask (the dimension line snaps); check the result.
5. Section and detail labels ("A-A ( 1 : 1 )") sit **above** their view. Keep dimensions
   on the other sides of a section, or leave a clear band above the label; the checker
   catches text on text, not a label sitting between extension lines.
6. Decimals follow the model: a length of 121,42 prints with two decimals even though the
   profile shows one; more than two is rounded (more would tighten the general
   tolerance). Check that the design value and `ModelValue` agree.
7. Distance between hole centres: use `horizontal` / `vertical` with points **on the two
   circles** (e.g. their tops, (-30, 5.5) and (30, 5.5)); it measures centre to centre.
   Points exactly at the centres hit no curve and fail with a COM error.
8. Holes on a bolt circle: **one note, no separate PCD dimension.**
   `add_dimension(view, "diameter", <point on one hole, outer side>, tx, ty, prefix="4x ",
   suffix=" THRU
ON PCD 76, EQ SP")` reads "4x Ø8 THRU / ON PCD 76, EQ SP"; it works for
   holes cut in one sketch as well as for patterned ones. `add_hole_note(...,
   second_line="ON PCD 76, EQ SP")` does the same for `hole()` features (count by itself
   only for one patterned feature, else `count=4`); a frame under a hole note is placed by
   hand with `leader=False`, so prefer the dimension form. The pitch circle centerline from
   `add_centerlines` stays on the view. A wrong note: `list_notes()`, `delete_note("i")`.
   A diameter leader lands where the line from its text to the centre meets the circle:
   point it at a hole, text outside the part.
   **Orientation:** holes that do not sit on the centerlines (e.g. at 45°) get the angle
   from an axis: `add_dimension(view, "angle", hx, hy, vertex_x=0, vertex_y=0, text_x,
   text_y)` (no x2/y2) measures from the horizontal centerline (right side, 0°) to that hole; pick a hole in
   the upper right quadrant so the angle reads small (45°, not 135°). Holes on the
   centerlines need no angle: EQ SP and the centerlines define them.
9. External threads: `add_hole_note` with the point on the thread line in a side view
   gives the thread note ("M42x1.5 - 6g").
10. Chamfers: `add_chamfer_note` on a view where the chamfer is a slanted line,
   `prefix="2x "` for equal chamfers.

11. Sheet metal parts: the folded part in front and side views (bend radius, flange
   heights, angles) plus the blank: `add_base_view(model, x, y, 1, flat_pattern=True)`,
   then `add_bend_notes(view)` puts "UP 90° R2" / "DOWN 90° R2" on every bend line, and
   overall length and width of the blank go on that view. Label it with a note such as
   "FLAT PATTERN" if the profile has no view label. Holes in the blank are dimensioned
   there, from one edge.

### Priority: overall, cost, then the rest

Dimension in this order, and give up space in the reverse order:

1. overall length, width and height;
2. everything that affects cost: material and stock or layup, thickness, holes (size and
   count), cutouts, bends, welds, inserts, threads, finish;
3. the positions of those features;
4. datums, GD&T, fits and surface finish.

One size block per feature: the hole note, its frame directly below (`add_gdt(note=i)` or
`dimension=i`), its datum on that frame (`add_datum(note=i)`). A hole's datum never sits on
the hole circle, and no frame floats next to its size. `tidy_dimensions(view)` spaces the rows.

### Tolerances, datums and GD&T: required on every machined part

A part drawing without datums is not finished. The general tolerances in the title block
cover plain sizes only; every functional feature needs its own control. Before export,
each machined part drawing has **all** of these:

0. **Function comes from the user** (see "Ask first, once"). Without an answer, choose
   datums that are easy to measure from, and say in the report which feature each one is, why,
   and that it is provisional. Never present a guessed datum as functional.
1. **Datums.** A: the primary functional face (the face it mounts or seats on) or the
   main bore/axis for a turned part. B: the locating axis or bore (or the second face).
   C only when a third direction matters. A face datum: `add_datum` with the triangle on
   the face line (or its extension line), box beside it outside the part. An axis datum
   (bore, seat): `add_datum(view, 0, 0, "B", 0, 0, dimension=i)` puts the triangle on the
   shoulder of that size dimension (Ø51 H8), never loose inside the bore; in a side or
   section view `attach=False` on the dimension line of the Ø dimension does the same.
2. **Fits** on every mating diameter: `set_tolerance(index, "fit", fit="H7")` for a bore
   on a shaft or bearing, "h6"/"k6"/"m6" for the shaft side, "H8" for a sliding or weld
   locating fit.
3. **GD&T on what makes the part work:**
   - mating faces: flatness, or perpendicularity to the axis datum;
   - bolt or stud hole patterns: position Ø, `diameter_zone=True`, to A and B, directly
     under the hole note: `add_gdt(view, 0, 0, 0, 0, "position", 0.2, "A,B",
     diameter_zone=True, dimension=i)` with i the note's index;
   - clearance holes for bolts: position at MMC, `modifier="mmc"` (Ø0,2Ⓜ), so the
     tolerance grows as the hole comes out larger and a gauge pin can check it; press
     fits and locating pins stay without a modifier. A datum that is a size feature (a
     bore) may be referenced at MMC too: `datums="A,B(M)"`;
   - a frame for a size feature (bore, seat) goes under its dimension the same way; a
     frame for a surface gets a leader to that surface or its extension line;
   - turned seats and faces that run: circular runout (or total runout) to the axis datum;
   - coaxial steps: runout rather than concentricity.
4. **Surface finish:** "Ra 1,6" on fits and bearing seats, "Ra 3,2" on machined mating
   faces, the general finish (e.g. "Ra 6,3") in the title block field SURFACE FINISH.

Every frame refers only to datums that exist on the sheet. Values you choose are
proposals unless the user gave them; say so in the report. Exceptions: flame or laser cut
plates that are not machined still get datum A/B and hole position, but no fit or Ra;
standard (Content Center) parts get no drawing. An assembly or weldment drawing carries the
controls that only exist after joining (e.g. runout of a welded flange face to the shaft
axis) with datums on the assembly view.

Overall sizes that end on a bend, curve or coped tube: `add_overall_dimensions(view)`.
`add_dimension` picks arc centres or corners there. `corners=True` measures between curve
ends. Tubular frames: see "Tubular frames" in the `inventor-weld` skill.

### Composite and freeform parts

A laminate is defined by its layup as much as by its shape. The drawing must stand on its
own: the reader often has no CAD, so never write "per 3D model". Ask who reads it. For a
cost report the drawing has to confirm what the report claims (raw material, plies, size,
holes, inserts), so keep it simple.

1. **Layup table** ("Materials": Ply No., Material, Specification) with every ply in order,
   core and inserts included, and the fibre orientation (0/90, ±45). State which side ply 1
   is on. Ask the user for the layup; leave "TBD" rather than guess. It must match the
   cost report line by line.
2. **Layer detail** when there is more than one ply, a core, an insert or a local
   reinforcement: a section, then a detail of it with each layer hatched differently and
   leaders to the table and inserts. Choose a scale that shows the true thickness
   (20:1 makes a 0,3 mm ply 6 mm) instead of drawing plies thicker than they are; if they
   must be exaggerated, the label says NTS, not a scale. One ply needs only the table.
3. **Check the thickness.** Cured ply thickness in mm is about gsm / (1000 x fibre density
   in g/cm3 x fibre volume fraction). A 220 gsm carbon ply (1,8; 0,4 for hand layup) is
   about 0,3 mm, resin included. A 3 mm CAD shell is then not one ply: ask, and mark
   the thickness (REF) until it is settled.
4. **Shape.** A standard section is defined by name plus chord, span and angle of attack
   ("EPPLER 423 AIRFOIL"). A free contour gets overall sizes, the sizes of every trim edge
   and end, and one or more sections. **No coordinate tables of contour points**: a
   version with 391 points was correct, but its readers could not use it. Offer one only
   when the part must be made from the drawing alone.
5. **Surface area** in a note ("OUTER SURFACE AREA 0,54 m²"): it lets the reader check the
   cloth and resin quantities. Read it from the outer face, `face.Evaluator.Area` (cm²).
6. **Datums and tolerances.** Use a flat end face, trim edge or mounting hole when there is
   one. A datum target (divided circle: area size above, letter and number such as A1
   below) is for a curved part that is really supported there when measured; three small
   areas are stable, one large one is not. Its area lies on the part and its position is
   dimensioned. The contour gets profile of a **surface** (⌓), not of a line (⌒).
7. Every hole has a size **and** a location. A cut that is open at the edge is a NOTCH, not
   THRU.

Freeform geometry breaks some drawing tools:

- Visible work surfaces of the model are left out of new base views, and of the views made from
  them; the result says how many. Views made earlier or by hand can still show them:
  `audit_drawing` reports it, `view.SetIncludeStatus(work_surface, False)` with
  `execute_python` cures it. Do not change the visibility in the user's model.
- `add_dimension` on splines and slanted edges measures between the two points you give, an end
  of a curve within 1 mm of the point wins, and it refuses a value that does not match. For
  the outermost width or height of a curved outline use `add_overall_dimensions`: a point
  near the top of a curve is not its top. Still compare overall sizes with the model.
- Holes in freeform faces are splines too: no automatic centre mark or diameter. Draw the
  centre cross in the view sketch and state the size with `add_note`.
- `sectionView.SectionDepth = 0.1` (cm) shows only the cut, without the curved part behind.
- A part modelled in another orientation: `AddBaseView` with view orientation 10763
  (arbitrary) and the camera of an existing view.

### Gears, sprockets, splines and springs

Teeth and coils are bought or cut by their data, not by dimensions on the flanks. The sheet
needs few views, the ordinary dimensions of the blank (bore, hub, lengths, holes) and a data
table:

- `add_data_table(kind, path, values, pitch_circle_view="VIEW1")` reads the model, prints the
  table and draws the pitch circle. A part with teeth and a splined bore gets two tables; the
  second stands on the first.
- It reads Design Accelerator gears, rings of roller seats (sprocket), spline arcs, Coil
  features and straight springs imported as a solid. Anything else goes in `values`.
- The model cannot tell: chain designation (520), roller diameter, spline standard, spring end
  type, hand and rate, material when it says Generic. Ask for them; `ask_user_for` lists what the
  table prints as TBD.
- Values that contradict each other are refused. Do not get past that by leaving one out; tell
  the user which two disagree and ask. The rules, also for checking old drawings:
  gear pitch Ø = module x teeth; sprocket pitch Ø = chain pitch / sin(180°/teeth);
  spring inner Ø = outer Ø - 2 x wire; gap = pitch - wire; a pitch circle inside tip and root.
- Mating parts share data: both gears of a pair have one module and pressure angle, shaft and
  hub one spline (teeth, major, minor). Compare their tables.
- Views: teeth seen as circles plus one section through the bore. Choose the side that shows pins
  and hubs as the front. A spring needs one side view and an isometric; its sizes stay in the
  table and are not dimensioned again.
- Pins or holes a few degrees off the axes (often half a tooth) give slanted dimensions that look
  like mistakes. Place the view with `add_base_view(..., rotate=a)`. Then the section passes through
  their centres and the sizes are level.
- An `aligned` size between a flat and an arc can come out at its own wrong slant (2,99 for 3).
  Take such a size in the section.
- `add_centerlines` keeps only full circles on toothed parts. Point `add_dimension` at the edge of
  a hole or pin, and read the value back: a tooth flank is an arc too.

### Bought parts, line diagrams, installation drawings

What Rizal decided for the Arjuna cost drawings:

- **Line drawing (brake, cooling)**: two A2 sheets in one file, as Arjuna drew it.
  Sheet 1: shaded isometric of the lines with the assemblies they connect, a label on each,
  a detail for what is hidden. Lines and assemblies often come from different CAD versions:
  in a copy, put every assembly with its fitting on the end of its line.
  Sheet 2: `add_line_diagram`, a box per destination with a shaded picture, straight lines,
  cut lengths (solid volume / section area of the line part, "±20"). A judge asked which
  parts every destination consists of: give each box its own `parts` table **beside it**, not
  one big table elsewhere. Fill what the model gives, "TBD" for the rest, and ask. Tables only on
  this sheet, not on the isometric one. Leave tyres and rims out of the pictures (suppress them
  in the copy); look at all six orientations once on a scratch sheet before choosing.
- **Installation drawing**: components and fastener tables as placeholders. `add_fastener_table`
  counts fasteners by file name, suppressed ones included; the user fills in the steps.
- **Bought part**: no drawing. The manufacturer's datasheet goes into the supplement as it
  is; ask the user for the PDF.
- **3D-printed part**: an ordinary part drawing, no table of print settings. Pockets are
  dimensioned like every other feature: a row of widths and ribs, height, depth, corner
  radius, and the radius where the edge follows a bearing seat.
- **SHEET field**: counted per part number (decided for this year, as ISO 7200 does). It counts
  by itself over the sheets of one .idw, so keep one part number per file: a one-sheet part
  reads 1/1, a two-sheet one 1/2 and 2/2. Last year's supplements mostly counted through a
  whole main assembly (A2300: 1/119 to 119/119); do not copy that.
- **Wiring harness**: not drawn through this server.

### Title block

`set_title_block('{"TITLE": "...", "PART NUMBER": "...", "ENGINEER": "...",
"REVISION NUMBER": "1"}')`. Unknown names make it list the fields the block has. Some
fields live in the model, so `save_document` on the drawing saves the model too: in the
Arjuna template TITLE, ENGINEER, CHECKED BY and REVISION NUMBER are model iProperties,
while PART NUMBER, SURFACE FINISH and MATERIAL are prompts on the sheet. The tool result's
`model_changed` lists what went to the model.

**MATERIAL is always stated.** The first view fills it: the part's material; for an
assembly the one material all its parts share, or the statement "VARIOUS, SEE PART
DRAWINGS" when they differ; "NONE" when nothing is assigned (Generic). Pass a library
material name ("Aluminum 6061") to give a part that material and print it, any other text
("NONE", "AS PER PARTS LIST") to print just that, or "auto" to work it out again after
changing materials. The statements are profile keys `material_mixed` / `material_none`.

The parts list prints each part's Part Number and Description iProperties (Part Number is
the file name until set). Fill them before drawing:
`set_properties("C:/.../Flens.ipt", '{"Part Number": "KF-001", "Description": "Coupling flange"}')`.

## Verify, every time

0. Checklist for a part drawing, all yes before export: views define every feature;
   each size appears once, outside the part; datums A (and B) shown; every mating
   diameter has a fit; hole patterns have position to the datums; mating or running faces
   have flatness, perpendicularity or runout; Ra on fits and in the SURFACE FINISH field;
   title block complete (MATERIAL stated, PART NUMBER, TITLE). A composite part follows
   "Composite and freeform parts" instead of the fit and Ra items.
1. `audit_drawing()` and the loop in the `inventor-drawing-audit` skill: no error left that
   you can fix. (`list_views()` gives only the overlaps, for a quick look while placing.)
2. `export_sheet_png(path)` and **open the PNG with Read**. Look for dimensions inside
   the part, leaders pointing at the wrong thing, crowded corners, missing centerlines.
   The checks do not see all of these.
3. Fix with `move_dimension`, `delete_dimension`, `move_view_label` (a section label on
   a dimension) and new placements, then check again.
4. **One sheet not enough?** `add_sheet()` adds a sheet with the same border and title
   block (the sheet field counts "2/2" by itself) and makes it active; place more views
   of the model there (details, extra sections) with `add_base_view`/`add_section_view`.
   `activate_sheet("1")` goes back; `list_views()` reports the active sheet and all
   sheets. `export_pdf` writes every sheet.
5. `save_document("C:/.../name.idw")`, then `export_pdf(path)`.
6. For a close look at the PDF: `powershell -File tools\pdf2png.ps1 -Pdf <pdf> -OutDir <dir>`
   renders pages with Windows' own PDF engine.

## Assembly drawings: exploded view by default

An assembly drawing of a **bolted or loose assembly** is an **exploded isometric view
with a parts list and balloons**, as in the Arjuna assembly drawings. A **welded assembly
(weldment)** is drawn **assembled** instead, with welding symbols: see the
`inventor-weld` skill. Draw a non-welded assembly in its assembled state (with a section)
only when the user asks for it, e.g. to show fits.

Inventor 2027's presentation API cannot add tweaks or snapshot views, so the exploded
view comes from a free copy of the assembly:

```text
set_properties(each part, '{"Part Number": "...", "Description": "..."}')   # what the parts list prints
create_exploded_copy("C:/.../Kopling.iam", "C:/.../Kopling_exploded.iam")
auto_explode(spacing=20, axis="Z")       # from the source's constraint log
save_document("")
create_drawing()
add_base_view("C:/.../Kopling_exploded.iam", 160, 165, 0.5, "iso_top_right", spin=30)
add_explode_trails("VIEW1")              # chain lines back to the assembled position
add_parts_list("VIEW1")                  # before balloons, so item numbers match
add_balloons("VIEW1")
set_title_block(...); list_views(); export_sheet_png(...); save_document(...); export_pdf(...)
```

- `auto_explode` needs the source assembly built with `add_constraint` and saved with
  `save_document` (that writes `<name>.constraints.json`). Each part moves off the face it
  was inserted or mated onto, clear of it plus `spacing`, in assembly order: washer, then
  the bolt beyond it; flange, its washer, the nut further still; a shaft out of its hub.
  The grounded part stays. It handles stacks along one axis; move anything else (radial
  parts, a second axis) with `explode_components(names, dx, dy, dz)` on the same copy.
- Pick the axis the parts were assembled along, and a scale that fits the longer exploded
  length (often half the assembled scale).
- `spin=30` (about that axis) stops bolts at 0/90/180/270 degrees from hiding each other
  in pairs, which happens in every standard iso orientation.
- `add_parts_list` with no x, y stacks on the title block against the right border
  (ITEM, QTY, PART NUMBER, DESCRIPTION, heading at the bottom).
- `add_balloons(view)`: one balloon per parts-list item visible in the view, rows above
  and below it, leaders not crossing, each on an edge no other component shares. Check
  the PNG.
- The copy does not follow later changes to the original; make it again.

### Variant and reference parts

An assembly may hold parts that are not delivered (an alternative shaft, a reference
body). Hide them in each view with `set_component_visibility(view, "Name:1", False)` and
leave them out of the parts list with `add_parts_list(view, hide="part number or file")`;
the other items are renumbered. Nothing in the assembly changes.

### Assembled section (when asked)

Base view of the `.iam` (`design_view=` / `positional=` pick a representation), then a
section through the main axis. Content Center fasteners stay unhatched by themselves;
pass shafts cut along their axis in `no_hatch="Poros:1, Poros:2"`. Parts list and balloons
as above.

## Pitfalls

- A template saved by an older Inventor shows a "needs to be migrated" dialog and fails;
  open and save it once in 2027. A template that is open in Inventor cannot be used.
- Closing a part that an open drawing or assembly still uses raises an "improper argument"
  dialog; after that Inventor ignores further closes and may crash. In scripts, close a
  folder's documents with `inv.close_documents_in(folder)` (drawings, then assemblies,
  then parts). Never close all documents; the user may have work open.
- Decimal marks: profile `default` prints commas. Text you pass (roughness, notes) should
  use the same mark ("Ra 3,2").
- `add_dimension` and notes snap to the nearest visible curve; if a result says
  "within 4.8 mm", the point was off and another curve may have been picked.
- Retrieved dimensions can land outside the border; `list_views` reports it.

## Example: part drawing (flange, A3, approved by the team)

```text
create_drawing()
add_base_view(MODEL, 115, 150, 1)                     -> VIEW1 (circular face)
add_projected_view("VIEW1", 115, 255, style="hidden") -> VIEW2 (top, holes hidden)
add_section_view("VIEW1", 0, -70, 0, 70, 255, 150, "A")  # through two bolt holes
add_base_view(MODEL, 350, 220, 0.5, "iso_top_right")
add_centerlines on VIEW1, VIEW2, A
retrieve_dimensions("VIEW2"); keep the lengths, delete the rest
add_dimension("A", "vertical", -15, 15, -15, -15, text_x=-37, text_y=0, prefix="Ø")  # Ø30 bore, and Ø60, Ø120 further out
add_dimension("VIEW1", "diameter", 0, -50.5, -55, -74, prefix="4x ", suffix=" THRU
ON PCD 90, EQ SP")  -> index n
add_chamfer_note("A", 24.6, 59.6, 25, 45, 32, 72, prefix="2x ")
set_tolerance(<Ø30 index>, "fit", fit="H7")
add_gdt("VIEW1", 0, 0, 0, 0, "position", 0.2, "A,B", diameter_zone=True, dimension=n)  # under the note
add_datum("A", 25, 40, "A", 45, 40); add_datum("A", -31, -15, "B", -31, -23, attach=False)
add_surface_finish("A", -24.5, 15, -31, 16, "Ra 1,6")
set_title_block(...); list_views(); export_sheet_png(...); save_document(...); export_pdf(...)
```

Full scripts: `experiments/drawing_flange.py`, `experiments/drawing_coupling.py`,
`experiments/drawing_coupling_exploded.py`. API details behind the tools:
`docs/inventor-2027-notes.md`.
