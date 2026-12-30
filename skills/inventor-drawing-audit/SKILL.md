---
name: inventor-drawing-audit
description: Audit a finished 2D drawing (.idw) through the inventor-mcp server before a person reviews it - overall sizes, cost data, legibility, datums and GD&T - then fix and check again. Use after every generated drawing, before export or delivery, and whenever the user asks to audit, check, review, QC or tidy a drawing: audit gamtek, cek gamtek, periksa gambar, dimensi numpuk, rapikan dimensi, crowded dimensions, datum or FCF looks wrong.
---

# Drawing audit

The person who checks a drawing should spend their time on what only they can judge, not on
finding overlapping text. Run this after the last annotation and before `export_pdf`.

## The order that matters

Check and fix in this order. A drawing with perfect GD&T and no overall length is useless; the
other way round it can still be quoted.

1. **Overall sizes**: length, width, height of the part as delivered.
2. **What drives cost**: material and raw stock or layup, thickness, holes with size and
   count, cutouts, bends, welds, inserts, threads, surface finish, surface area of laminates.
3. **Legibility**: every size readable without guessing which line it belongs to.
4. **Datums, GD&T, fits**: attached to the size they control, only where the function needs it.

When space runs out, drop from the bottom of the list, never from the top.

## Loop

1. `audit_drawing()` checks all sheets and returns findings in the order above, each with a fix.
2. Fix every `error`. Look at each `warning`: fix it, or be able to say why it stays.
3. `export_sheet_png(path)` and open the picture. The tool cannot see everything (next section).
4. Repeat until no error is left that you can fix. Stop after three rounds and report what
   remains; do not trade one overlap for another forever.
5. `save_document`, `export_pdf`.

Never make a finding disappear by guessing data. "TBD" in the material table is an open
question for the user, not something to fill in.

## Fixes that work

| Finding | Fix |
|---|---|
| overall size not dimensioned | `add_dimension`, then `tidy_dimensions(view)` puts it outermost |
| rows uneven or too close | `tidy_dimensions(view)`: first line 10 mm off the part, 8 mm apart, shortest nearest |
| several extension lines within a few mm | see "Crowded corner" |
| datum on a hole edge | delete it; `add_datum(..., dimension=i)` or `note=i` of the hole size |
| frame floats | delete it; `add_gdt(..., dimension=i)` or `note=i` |
| size, position and datum of one hole | hole note, then `add_gdt(note=i)`, then `add_datum(note=i)`: one block |
| text crossed by a line | `move_dimension`; a leader note is deleted and placed again |
| text inside the part | dimensions, notes, radii, frames and datums all go outside; the leader crosses the outline |
| data table contradicts itself or shows TBD | ask which value is right; see "Gears, sprockets, splines and springs" in `inventor-drawing` |
| dozens of center marks on teeth | delete them, run `add_centerlines(view)` again |
| detached dimension | delete and place again; compare its value with the model |

**Crowded corner.** Small steps dimensioned far from their features (20,4 and 19,1 at the
edge of a 1400 mm panel) cannot be read. In this order:

1. Measure all of them from one common base instead of from each other (234,7 / 253,8 /
   274,2 from the notch). Large values give long dimension lines with room for the text.
2. Stack them outside the part with `tidy_dimensions`, shortest nearest. The team prefers this
   even when extension lines then cross the part; the "extension lines within" warning may
   stay once every text and arrow is readable.
3. A detail view at a larger scale.
4. Inside the outline only when 1 to 3 fail and the area is empty. The standards allow it,
   but readers find it odd. `tidy_dimensions` leaves such dimensions alone.

Changing the base also changes how tolerances add up. For a mating pattern keep the
functional distance (hole to hole) and move something else.

## Look at the picture

The tool does not see these:

- section letters on an outline or extension line; section line close to a dimension;
- a leader that points at the wrong edge, or crosses another leader;
- loose lines left over from a moved section or a helper sketch;
- unequal decimals in one group (234,65 beside 253,8);
- views squeezed into one half of the sheet while the other half is empty;
- a leader that runs along or through a dimension line on its way out of the part.

## Limits of the tool

- Box sizes of feature control frames and section letters are estimates.
- Hole counts come from round openings in one view. A boss or a concentric step also counts;
  read the warning before changing a note.
- Aligned (sloped) dimensions are not checked for spacing or lines.
- It compares numbers, not meaning: 616,7 may be there and still measure the wrong hole.

## Report

Short, in the user's language: what was wrong and is fixed, what is still open, and what the
person has to check. The last part is always the same three: values and material agree with
the cost report, no cost feature is missing, the tolerances suit how the part is mounted.
State open data (layup, material, name in CREATED BY) as questions.
