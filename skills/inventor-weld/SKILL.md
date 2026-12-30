---
name: inventor-weld
description: Build welded assemblies (weldments) in Inventor through the inventor-mcp server and draw them - create a weldment, place and constrain plates and tubes, add cosmetic welds, and put ISO 2553 welding symbols (fillet, butt, plug, spot ...) on the drawing with the assembled views, parts list and balloons. Use whenever the user asks for a weldment, las, pengelasan, welded frame, rangka las, chassis, sasis, tubular frame, roll hoop, tube flat pattern, weld symbol, simbol las, fillet weld, butt weld, or a drawing of a welded part, and whenever the mcp__inventor__ weld tools (create_weldment, add_cosmetic_weld, add_weld_symbol) are involved.
---

# Weldments through MCP

Read `inventor-assembly` (placing, selectors, constraints) and `inventor-drawing` (views,
layout, title block) first; this skill adds what is different for welded work.

## What the API can and cannot do (Inventor 2027)

| Can | Cannot |
|---|---|
| create a weldment document (`create_weldment`) | create weld beads (solid fillet or groove welds): `WeldBeads` has no Add |
| cosmetic welds along edges (`add_cosmetic_weld`), counted in mass when a leg is given | weld preparations or machining features through these tools |
| welding symbols on drawings (`add_weld_symbol`) | model welding symbols (they need weld beads) |
| show a drawing view in the welds, preparations, machining or assembly state | |

So a weld is specified the way most shop drawings do it: the **welding symbol on the
drawing** carries the weld, the cosmetic weld marks the joint in the model.

## Assembled view for welded work, exploded for the rest

- **Welded assembly (weldment)**: draw it **assembled**, the way it is welded and
  delivered: front and side views of the joints, an iso view, welding symbols on the
  joints, overall dimensions, parts list, balloons. An exploded view would separate parts
  that are welded together.
- **Bolted or loose assembly**: exploded view only (see `inventor-drawing`).
- An assembly that is partly welded: the welded sub-assembly gets its own assembled
  drawing; the top-level drawing is exploded and shows that sub-assembly as one item.

An assembly that was not built as a weldment can still be drawn as a welded assembly:
`add_weld_symbol` works on any assembly view. Model the welds as a weldment only when the
cosmetic welds (or the weld mass) are wanted in the model.

## Workflow

```text
create_part / sketch / extrude for each plate or tube; save_document(...)
set_properties(part, '{"Part Number": "WB-001", "Description": "Base plate 100x60x10", "MATERIAL": "Steel"}')
create_weldment()                                      # ISO weldment template
place_component(base, grounded=True)
place_component(upright, 0, 0, 60, rx=90)              # rough pose
add_constraint("mate",  "Base_Plate:1", "face:0,0,10", "Upright_Plate:1", "face:0,-30,5")
add_constraint("flush", "Base_Plate:1", "plane:YZ",    "Upright_Plate:1", "plane:XY")
add_constraint("flush", "Base_Plate:1", "plane:XZ",    "Upright_Plate:1", "plane:YZ")
get_dof()                                              # fully constrained
add_cosmetic_weld("Upright_Plate:1", "edge:0,-30,0; edge:0,-30,10", leg=6)
analyze_interference()                                 # [] for plates that only touch
save_document("C:/.../Bracket_Weldment.iam")
```

- Weld joints are edges where two parts meet. Pick them on one component with edge
  selectors in its part coordinates, several separated by `;`. `leg` (mm) gives the
  cosmetic weld its cross-section (leg² / 2) for mass.
- The weldment template keeps the welds in an unnamed component without a file; the
  assembly tools leave it out of occurrence lists, BOM and interference.

## Drawing a weldment

```text
create_drawing()
add_base_view(iam, 120, 180, 1)           # weldment views open in the "welds" state
add_projected_view("VIEW1", 240, 180)
add_base_view(iam, 340, 230, 0.5, "iso_top_right")
add_weld_symbol("VIEW1", 0, -24, -45, 25, "fillet", "a4", sides="both", tail="135")
add_dimension(...)                        # overall sizes and positions of the parts
add_parts_list("VIEW1"); add_balloons("VIEW1")
set_title_block(...); list_views(); export_sheet_png(...); save_document(...); export_pdf(...)
```

### Welding symbols (ISO 2553, system A)

`add_weld_symbol(view, x, y, text_x, text_y, kind, size, length, sides, all_around, field, tail)`

- `(x, y)`: a point on the joint line in the view (model mm from the view centre); the
  arrow lands on the nearest curve there. `(text_x, text_y)`: where the reference line
  starts; keep it outside the part, clear of dimensions.
- `kind`: `fillet`, `square` (I butt), `v`, `bevel`, `u`, `j`, `flare_v`, `flare_bevel`,
  `plug`, `slot`, `spot`, `seam`, `back`, `surfacing`, `scarf`, `stud`.
- `size`: fillets `"a4"` (throat) or `"z6"` (leg); butt welds `"s8"` (penetration);
  spot welds `"d5"`. The tool puts it in the field that kind uses.
- `length`: `"60"`, or `"3x50(100)"` for 3 welds of 50 at a pitch of 100.
- `sides`: `arrow` (weld on the side the arrow touches: symbol on the full reference
  line, dashed identification line underneath), `other` (far side: symbol on the dashed
  line), `both` (symmetrical, e.g. fillets on both sides of a plate; no dashed line).
- `all_around=True`: circle at the knee, weld all around a profile.
  `field=True`: flag, weld made on site. `tail`: process number (ISO 4063: 111 MMA,
  135 MAG, 141 TIG) or a note.
- Fillet size rule of thumb: throat a ≈ 0.7 x thinner plate thickness, at least 3 mm.
  Say that sizes are proposals unless the user gave them.

### Checks

- One symbol per joint (or per group of identical joints with a note), pointing at the
  joint line, not at a face far from it.
- `list_views()` problems empty, PNG checked: symbols clear of dimensions and balloons.
- MATERIAL states itself: one material for all plates, a statement if they differ.

## Tubular frames (chassis)

Pattern of the Arjuna frame set (cost report supplement): one or more assembly sheets, then
one sheet per tube. The drawings confirm the cost report, so every tube, bend, end cut and
weld in it must be found here with the same number.

**Ask before drawing which pieces make one part.** Teams split a tube in CAD to make modelling
easier (a roll hoop as ten Frame Generator members) although it is bent from one length. The
model does not say so. List the pieces you think belong together and ask, for example "Main
Hoop 24060 = these 10 members, one bent tube?". Signs of one tube: same section, ends meet
square and tangent, no cope between them. Then `merge_components(...)` makes them one part.
Never merge or split on a guess; an unanswered case goes into the report as a question.

Work on a copy of the frame with its project file (.ipj); the members resolve through it.

| Sheet | Content |
|---|---|
| Assembly stage | side view, front view to its right (third angle), iso; overall length, width, height (`add_overall_dimensions`); balloons and parts list; numbered weld symbols; weld table; notes "ALL WELD USE GTAW" |
| Straight tube | iso with leader note "Ø25,4 x 1,6", flat pattern with circumference, overall length and length along the seam |
| Bent tube | front and side view with overall sizes, true length of each straight, true bend angles, bend radius to the centerline, developed length for the raw material |

- **Welds**: `add_weld_symbol(..., all_around=True, tail="1")` with only the number in the
  tail and the length in a table: `add_table('["No","Length of Weld"]', '[["2","117"],["1","117"]]')`.
  The number order runs upwards because the heading is at the bottom. The length is the edge
  loop of the coped end on the outside of the tube. It is in mm; the cost report uses cm
  (117 = 11,70 cm). Point the arrow in a view where the joint is visible.
- **Straight tubes**: `create_tube_flat_pattern(tube, copy)`, then
  `add_base_view(copy, ..., flat_pattern=True)`. It is the flat pattern a person makes from the
  tube itself. Do not build an unrolled part by hand. The tool slits the copy first: `Unfold`
  on a closed coped tube gives scraps of the end cuts without any error.
- **Notches (copes) carry no dimensions and no note.** Judges do not need them: the flat
  pattern with circumference, overall and seam length is enough. Only when the user asks for
  a cutting template for the workshop: `create_drawing()`, then
  `add_notch_templates(flat copy, "24290", "LOWER END", "HOOP END")`, saved as a separate
  file. Find out from the model which end is left and right in the flat pattern; a left tube
  often runs the other way than the right one. Measure the check line in the exported PDF.
- **Trimming a tube changes the overall sizes.** `add_overall_dimensions` does not follow the
  model: call it again after a model change (it replaces the old ones), then run `audit_drawing`.
- A tube that should mirror its partner but does not: compare all tubes at that joint, not
  only the one drawn. Trimming one alone can leave a gap to the others.
- **Bends out of the view plane**: an angle between tube axes that both slant is only a
  projection in the front and side views (155,8° and 145,3° for a real 139°).
  `create_turned_copy(part, copy, eye, up)` with eye = cross product of the two axes shows the
  true angle and length; draw its front view and title it, e.g. "VIEW SQUARE TO LOWER BEND".
- Frames take one decimal (`decimals=1`).
- Compare left and right tubes. A pair that should mirror but has different end cuts is a
  question for the user (unfinished trimming in the model, or intended).
- Compare each weld length and tube size with the cost report and report differences.

## Pitfalls

- Two constraints between the same pair of components used to clash on their default
  name; the tool now numbers them (`Flush_A_B`, `Flush_A_B_2`).
- Drawing views of a weldment contain weld curves whose geometry the API refuses
  (E_NOTIMPL); the drawing tools skip them. If you script against `DrawingCurves`
  yourself, wrap segment access in try/except.
- Cosmetic welds are not drawn as beads in the views; the symbol is what tells the welder.

Full script: `experiments/weldment_bracket.py`.
