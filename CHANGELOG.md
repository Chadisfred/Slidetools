# Changelog

All notable changes to Slide Tools are listed here, newest first. Version numbers follow [Semantic Versioning](https://semver.org/): a major number for changes to how the panel is organised, a minor number for new features and a patch number for fixes.

## [4.33.2] 2026-12-28

### Fixed

1. Values saved in a presentation or carried by a settings code are checked before the panel and the assembly builder use them.
2. The panel and the assembly builder run scripts only from this site and Microsoft's Office library.
3. The uninstaller removes only the add-in's install file, and its folder when nothing else is in it. Before, it deleted everything in the folder.

## [4.33.1] 2026-12-25

### Changed

1. The size readout at the top of the panel is a plain card like the rest of the panel, in light and dark. The amber gradient is gone, and amber stays on the tick marks.

## [4.33.0] 2026-12-24

### Added

1. Size: Resize as one scales several shapes together, like one drawing, to a typed width or height. Text, line spacing and margins scale with them, outlines keep their weight and pictures are never stretched.
2. Size: with Resize as one on, Use selection reads the size of the whole selection.
3. Deck check finds shapes almost in line with their neighbours, up to 6 pt off, and moves them onto the line with what sits on them.
4. Deck check finds rows and columns with almost equal gaps and evens them out by moving as few shapes as it can.
5. Assembly: when callouts leave no room for a readable drawing, nothing is placed, and the panel and the builder name the text size or callout style that fits.
6. Assembly: the builder previews the drawing in the area set in Grid.

### Changed

1. Deck check has two new chips, Almost in line and Uneven gaps. Turn them on once if you have used Deck check before, since your saved choice is kept.
2. Deck check leaves the drawing and callouts of a placed assembly alone. Before, Fix all could move them apart.
3. Assembly: an edited assembly keeps its callout layout and stays in the area it was placed in, unless it was moved or resized.

### Fixed

1. Assembly: roofs with numbered callouts at 14 or 18 pt got a tiny drawing that ran off the slide. Walls and floors at 18 pt had the same fault.
2. Assembly: numbers 10 and up broke onto two lines in their circle.
3. Assembly: a grid set for a wider slide ran an assembly off a 4:3 slide.

## [4.32.0] 2026-12-24

### Added

1. Size, at More: X, Y and Move put the selection at a typed place, measured from the slide's top left corner to the reference point. Several shapes move together as one. The boxes take the same formulas as Width and Height, with x and y for where the point is now.
2. Size: Match size can match only the width or only the height.
3. Grid: Save in deck keeps your grid in the presentation. A colleague who opens the deck with a different grid is offered it at the top of the panel, and nothing changes until they click Use deck grid. Replacing a grid that is already in the deck asks first.
4. Grid: Back to my grid returns the grid you had before you used a deck's.
5. Position: Tidy rows and columns turns a rough layout into rows and columns with the gap in Gap between shapes, without resizing. Photos of different sizes get equal gaps along each row, and text on a card moves with it. Lines stay where they are, and the message says when shapes run off the slide or a divider now crosses one. When Tidy can't tell which shapes belong together, it moves nothing.
6. Recent actions: the last five actions are buttons at the bottom of the panel, so a run of steps can be repeated on the next slide. Clear empties the list. Nudge, Swap and Paste in Position aren't recorded.

### Changed

1. Size: Use selection also reads the place. With several shapes selected it leaves Width and Height empty, so Resize can't give a whole drawing the first shape's size.
2. Repeated steps run one after another, and a step that can't be done, or waits for an answer for 30 seconds, stops the ones waiting.

### Fixed

1. Size: with Measure to the outline on, Use selection includes the outline, so Resize gives the same size back.
2. Repeating a colour uses the fill, outline or text it was first used on. Repeating column widths or row heights uses the columns or rows first chosen. Round corners with Enter can be repeated.

## [4.31.0] 2026-12-24

### Added

1. Check this PowerPoint, in the settings menu, tries turning, outlines, snapping, placing a picture and cropping on a scratch slide, removes the slide and lists what passed. Copy results gives a report with the PowerPoint and Slide Tools versions.
2. Assembly: Edit selected assembly opens a placed assembly in the builder and replaces it where it stands. Its settings are saved in the presentation, so a colleague can edit it too. The drawing keeps its middle and its scale, also when it was moved or resized on the slide. The panel warns first when callouts were typed in or moved. Assemblies placed before this version can't be edited.

### Changed

1. Grid and Snap: shapes stay selected after Fit selection or Snap crops a picture, so you can try another grid.
2. Position: a line pasted onto from another line takes its length and keeps its own direction.
3. Size, Grid Fit and Snap share one way to size pictures, `ST.crop.resize` and `ST.crop.place`.

### Fixed

1. Snap and Grid Fit no longer stop with an error on shapes turned 90 degrees, or on outlined shapes with Measure to the outline on. Not yet confirmed in PowerPoint itself.
2. Position: align, Across, Down, Even gaps, Swap and Paste place a shape turned 90 or 270 degrees by the box you see. Before, a 200 by 100 pt shape turned 90 degrees landed 50 pt off the line. Other angles are placed by their frame as before.
3. Position: Measure to the outline now counts here too, so the outside of an outline sits on the line and gaps are measured between outlines.
4. Grid and Snap: Fit selection, and Snap when it resizes, crop pictures, SVG ones included, to fill their new frame instead of stretching them. With Crop pictures to fit off, pictures stay whole and in proportion.
5. Grid and Snap: the crop starts from Crop position in Images, never brings back what was cropped out by hand, and keeps its place when you try another grid.
6. Size, Grid and Snap no longer count a picture as done when PowerPoint refused the change.

## [4.30.0] 2026-12-23

### Added

1. Assembly builder: Sheathing with membrane, for panels with the air and water barrier built in and taped joints. It is in the material list under Boards, and in the guided questions as an answer to the air barrier question for walls with plywood or OSB sheathing.

### Fixed

1. Assembly builder, 3D with Material colours: batts are 48 inches tall and stack from the bottom up. They were drawn with a joint every 24 inches.
2. Assembly builder, 3D with Material colours: membranes outside the framing are opaque. The sheathing membrane is a matte grey instead of a pale blue that looked clear, and a vapor control layer or polyethylene placed there is drawn the same way.
3. Assembly builder, 3D: the floor between units shows its Safe'n'Sound, which was named but left out.
4. Assembly builder, 3D with Material colours: sheets follow their real sizes. Insulation boards are 24 by 48 inches with staggered ends, TOPROCK is 48 by 48 inches, a second layer is offset from the first, and sheathing shows the joints between panels.
5. Assembly builder, 3D with Material colours: insulation washers are black, 2 inches wide, and sit on the studs where there is no strapping, plywood subfloor grain runs across the joists, OSB shows its strands, steel and composite panels have rails behind them, and double stud walls show three batts.
6. Assembly builder, 3D: strapping is 2½ inches wide and shingles have the size that goes with their exposure.

## [4.29.0] 2026-12-23

### Changed

1. Assembly builder: Material colours in 3D now looks like a coloured technical illustration, with soft matte surfaces, thin lines in a deeper shade of each material and a gentle shadow where one layer lies over the next. Every material has its own painted surface, and nothing extra is downloaded for them.
2. Assembly builder: with Material colours on, 3D opens with the layers cut back along a curve. Straight and Diagonal are still there.
3. Assembly builder: with Fasteners on, 3D shows the round washers that hold exterior insulation boards.

## [4.28.0] 2026-12-23

### Added

1. Assembly builder: a 3D view of walls, floors and roofs, drawn like the 3D details in the ROCKWOOL guides. Cut sides carry the insulation patterns of the 2D drawing, and names with arrows follow as you turn it. A switch cuts the layers back straight or on a diagonal, a slider pulls them apart, and Material colours shows real materials. 3D is for looking: Place on slide still places the 2D drawing.
2. Assembly builder: Ctrl+K searches materials, starters and settings, Browse shows the starters as pictures, and Magnify enlarges the drawing under the pointer.
3. Assembly builder: a slider sets the thickness of the selected layer, and removing a layer offers Undo.

### Changed

1. The assembly builder window is built with React and Tailwind. Its source is in `react/`, and `npm run build` there writes the files the add-in loads. Everything else in the add-in is as before, and nothing needs to be installed again.

## [4.27.0] 2026-12-23

### Added

1. Snap is its own tool, with its guides, columns and steps in one place. It was a section inside Grid, Position and Size, and keeps its settings.
2. The ruler counts to the new size when a shape changes, the outline of a chosen option glides to the next one, and moved assembly layers travel to their new place. All of it stays still when Windows is set to show fewer animations.
3. Assembly builder: pointing at a layer picks it out in the drawing.

### Changed

1. The tools are in four groups, Arrange, Style, Insert and Finish, and every button shows its name. Pins, hidden tools, detail levels and the one list view work as before. The order of the tools goes back to the default once.
2. A new look, light and dark: solid ink for actions, an ink outline for what is chosen, and amber for measurements only.
3. Move earlier and Move later move a tool inside its group.
4. Size no longer repeats the size of a single shape that the ruler shows.
5. Assembly builder: the drawing and callout settings are in a panel right of the drawing, the starters are in a menu, and long layer names wrap instead of being cut off.

### Fixed

1. Grid shows its gap choices when it is opened after another tool. They stayed empty until a setting changed.
2. Animation no longer says it couldn't start when the panel opens with it.

## [4.26.0] 2026-12-20

### Added

1. Assembly builder: a Colour button in the Drawing settings fills the materials with the colours of the Illustrator details: olive boards and CAVITYROCK, pale batts, tan wood framing, strapping and sheathing, and brown lap siding. It is off by default, so drawings keep the PDF look. The material swatches follow the switch, and the choice is saved with the assembly.

## [4.25.4] 2026-12-18

### Fixed

1. Assembly: numbered callouts on a roof or floor placed on a slide no longer point past the end of the drawing. When the numbers run longer than the drawing, the arrows fan back onto their layers.

## [4.25.3] 2026-12-18

### Changed

1. Assembly: the selected toolbar option is a raised white tab in dark text, so Place on slide is the only blue button in the header.
2. Assembly: the Studs picker greys out in Section view instead of hiding.
3. Assembly: layer list headings use sentence case, and the drag, move and remove controls are line icons. The selected row has a softer outline.
4. Assembly: starter buttons have square corners like the other buttons, and a selected starter shows a light tint.
5. Assembly: the hint under the builder is one row of shortcut keys, with the ROCKWOOL note on the right.
6. Assembly: spacing follows a 4px grid, with fewer font sizes and weights.

## [4.25.2] 2026-12-18

### Fixed

1. Animation: with Replace the same kind on, shapes staggered after one whose effect was replaced now play beside it, instead of joining the last click on the slide.
2. Animation: captured presets that build text by paragraph keep building by paragraph when applied, as pasted sets already did.
3. Tables: a line check test table left on the slide when the panel closed before an answer is removed when the next check starts.

### Changed

1. Animation: Capture and Paste share one way of adding copied effects. Presets captured before this version still apply.
2. Tables, Assembly and the panel styles: unused and repeated code removed.

## [4.25.1] 2026-12-18

### Fixed

1. Styles: a new style never takes the id of a deleted one, so shapes and text that used the deleted style no longer count as linked to the new style in Update all. The highest id used is saved with each list.
2. Share settings: Replace keeps the id of a style with the same name, so shapes and text that use it stay linked, and removes the rest first, so a full list of text styles has room for the new ones.
3. Share settings: an import stops at 63 text styles and says how many it left out, instead of giving styles ids their colour code can't hold.
4. Length boxes: a whole number with a fraction, such as 1 1/2 or 3 1/2", reads as 1.5 or 3.5 instead of 5.5 or 15.5.
5. Slide changes with no slide selected say to click a slide, instead of "PowerPoint said: No slide."
6. Share settings: animation and Layout presets added by one import each get their own id, so deleting one no longer deletes the others.

## [4.25.0] 2026-12-17

### Changed

1. Assembly builder: a roof with no insulation above the deck is drawn vented, with a minimum 2½" ventilated air space with baffles under the deck, a Comfortbatt in the rafters and a vapor control layer.
2. Assembly builder: a roof with a Comfortbatt in the rafters takes a vapor control layer by default.
3. Assembly builder: a floor between units defaults to resilient channel and 2 layers of ⅝" Type X gypsum board, and asks whether to use the channel.
4. Assembly builder: stucco has building paper as a bond break behind the lath.
5. Assembly builder: exterior walls always have an air barrier, so the guided question no longer offers No.
6. Assembly builder: a slab on grade defaults to Comfortboard 110.
7. Assembly builder: the steel panel and stucco wall starters and the exposed floor starter have a vapor control layer, and every exterior wall starter names its framing.

### Fixed

1. Assembly builder: staggered studs have insulation in both stud rows, with one callout.
2. Assembly builder: roof insulation in layers is drawn and labelled at each layer's thickness.
3. Assembly builder: a batt that is thicker than its framing, such as 9½" in a 2x10, keeps its own thickness in the callout.

## [4.24.2] 2026-12-17

### Fixed

1. Assembly builder: in Plan with numbered callouts, the arrows no longer point past the cut ends when the wall shows few studs. The row of numbers only slides to put the framing arrow on a stud when every arrow still lands on the wall.

## [4.24.1] 2026-12-17

### Fixed

1. Assembly builder: switching to Plan or Across joists no longer pushes the toolbar onto a third row. Studs is now a short list that keeps its place, and the toolbar is a little tighter.
2. Assembly builder: Across joists on a floor whose joists are drawn in their own layer now shows the chosen number of joists.
3. Assembly builder: thicknesses are typed, with no list of sizes. 1 5/8, 1-5/8, 1"-5/8", 1 5/8 in, 1⅝ and 1.625 all read as the same size.

## [4.24.0] 2026-12-17

### Changed

1. Assembly builder: stud and joist spacing is a row of buttons (12, 16, 24, and 19.2 for floors) under the cavity, so it changes in one click.
2. Assembly builder: a resilient channel has its own spacing buttons (12, 16, 24), and its callout follows. Joist layers drawn in the section get spacing buttons too.
3. Assembly builder: joists in a floor section are centred, with the same space at both cut ends.
4. Assembly builder: the Z of a break line sits in the middle of the assembly.
5. Assembly builder: in a floor section that shows the joists cut, a resilient channel runs along the cut, screwed to each joist, with the board screwed to it between them.
6. Assembly builder: clicking a thickness selects it, so typing 3/4 replaces ½, and common sizes are offered as you type.

## [4.23.0] 2026-12-17

### Changed

1. Assembly builder: a resilient channel now shows how it carries the board. In section each channel shows its profile against the face of the studs or joists, with the board screwed to it. In plan the channel is screwed to each stud and the board is screwed to the channel between the studs, never to the studs.
2. Assembly builder: a wall can be set as an exterior or an interior wall in the editor, and the side headings follow (Exterior and Interior, or Side 1 and Side 2). A new wall with nothing added yet takes the framing that suits the type.

### Added

1. Assembly builder: with the stud or joist cavity selected, insulation picked from the shelf goes between the framing, at the largest size that fits, with an air space for the rest.
2. Assembly builder: clicking a side heading marks where the next layer from the shelf goes, so layers can be added on either side of the framing in a new assembly. Empty sides say so.
3. Assembly builder: a Fasteners button in the Drawing settings shows or hides screws. It is on by default.

## [4.22.0] 2026-12-17

### Changed

1. Assembly builder: the toolbar has two rows. The top row holds the mode, the assembly type, Cancel and Place on slide, so the actions stay in one place. The second row groups Drawing settings (exterior side, view, studs, break lines) apart from Callouts settings (layout, text size, labels or numbers, units).
2. Assembly builder: every control shows a focus ring when reached with the keyboard, toggle groups are named for screen readers, and Break lines reports whether it is on.
3. Assembly builder: Alt+Up and Alt+Down move the selected layer, so the list can be reordered without dragging. Tabbing into a row selects its layer.
4. Assembly builder: small text in the sidebar is at least 12 px, buttons and pickers are at least 28 px tall, the sidebar widens on larger screens, and a layer's full name shows on hover. The hint under the preview matches the mode.
5. Assembly builder: each layer row has Move up and Move down buttons.
6. Assembly builder: each material group on the shelf folds away, and stays folded the next time the builder opens.

## [4.21.0] 2026-12-17

### Changed

1. Assembly builder: Drawing and On slide become Layout: Detail or Slide, and Place on slide places the layout picked. Detail sets the callouts as on the detail sheets, with the key below and text that scales with the drawing. Slide sets callout text in points, with a wall's key beside the drawing. Both preview on a 16:9 slide, and Slide is the default.

## [4.20.0] 2026-12-17

### Added

1. Assembly builder: Resilient channel, a new layer under Framing (RC-1, ½" deep, 24" o.c.). It runs across the framing, so a section along the studs or joists shows its profile at each spacing, with the mounting flange on the framing and the face under the board. Plan and Across joists show it as a strip, with a screw through the flange into each stud or joist.

## [4.19.0] 2026-12-17

### Added

1. Assembly builder: New starts an assembly from the framing alone, and Interior wood wall and Interior steel wall join the starters.
2. Assembly builder: the cavity row has pickers for wood or steel framing, framing type, stud or joist size and spacing. The label, the framing drawn in plan and the cavity depth follow the picks, and a part fill keeps its insulation with the air space resized.
3. Assembly builder: Studs sets how many studs or joists the plan shows, from 2 to 5. Fewer draw each one larger on the slide.

### Changed

1. Assembly: break lines are one heavy line past both faces with a single Z at the cavity's outer face, as in the Illustrator details.
2. Assembly: callout text uses the template's body font, such as Avenir, instead of Arial.

### Fixed

1. Assembly: Convert to Shape no longer lets batt loops, board zigzags and hatches spill past their layers. The placed drawing is made of plain paths already cut to each layer, with no clipping paths or pattern fills.

## [4.18.0] 2026-12-17

### Added

1. Assembly, a new tool under Content. Open builder shows the wall, floor and roof assembly builder in its own window: a guided mode that asks for the assembly type, framing, cavity insulation and layers in order, and an editor with Exterior, Stud cavity and Interior rows that can be dragged, renamed and resized. Drawings follow the ROCKWOOL detail style, in Section and Plan (Across joists for floors), with the exterior on either side and optional break lines.
2. Assembly: Place on slide puts the drawing on the current slide as one picture, with its labels, leaders, numbered circles and key as native PowerPoint shapes grouped apart from it. Callout text is set at 12, 14 or 18 pt on the slide and the drawing is scaled to fit the grid area or a selected shape, which it replaces. Place last assembly places the last one again.

## [4.17.0] 2026-12-15

### Added

1. Deck check, a new tool under Content. It looks through all slides or the slide you are on for shapes off the grid steps, outlines, margins other than 0, g/4, g/2 or g, and fonts that aren't the theme's. Each finding is a row that goes to the shape, with Fix, and Fix all fixes the list.

## [4.16.0] 2026-12-15

### Changed

1. Elements: Stat tiles and Number stack are typed in rows of boxes, one box per part, instead of lines with | between the parts. Enter adds a row, the arrows move a row and the cross removes it. Pasting several lines, or cells copied from a spreadsheet, fills a row for each. Lists saved by earlier versions load as rows unchanged.

## [4.15.0] 2026-12-15

### Added

1. Typography: margins come first, above Font. Quick picks (0, g/4, g/2 and g) set all four margins of the selected shapes in one click, and Repeat last action repeats them.
2. Typography: Same on all sides. Typing in one margin box fills the other three.
3. Typography: an empty margin box shows the selected shape's margin, such as 7.2 now, read in the same trip as its font.

## [4.14.1] 2026-12-15

### Fixed

1. Snap and Grid Fit: a shape turned 90 or 270 degrees now lands where it looks. PowerPoint reports a turned shape's frame as it was before the turn, so a 2 x 1 in shape turned 90 degrees was placed as if it were still lying flat and showed half an inch off the line. Snap (Guides, Columns and Steps) and Grid Fit now use the box you see, and Grid Fit fills the cell with it. Shapes at other angles are placed by their frame as before. Needs PowerPoint API 1.10 to read the angle.

## [4.14.0] 2026-12-15

### Added

1. Measure to the outline, in the settings menu. PowerPoint centres an outline on a shape's edge, so a 1 pt outline shows 0.5 pt outside each side and a 2 x 1 in rectangle looks 2.014 x 1.014 in. With this on, Size, Snap (Guides, Columns and Steps) and Grid Fit work with the box you see, so the outside of the outline lands on the line. Off by default. Lines, pictures and shapes without an outline are measured as before.
2. Grid: Draw without outlines, on by default. Draw on slide makes cells with no outline, so the shape you see is exactly the cell. Turn it off to keep PowerPoint's default outline.

## [4.13.0] 2026-12-15

### Added

1. Colours: Swap, No fill and No outline buttons under Fill, Outline and Text. Swap trades each selected shape's fill and outline colours, as in Illustrator, and a side that is off turns the other side off. Gradient, picture and pattern fills are left as they are, and the message says how many.
2. Colours: outline weight buttons (0.25, 0.5, 1 and 2 pt) when Outline is chosen. Each turns the outline on at that weight.
3. Repeat last action (Ctrl+Alt+Shift+D) repeats Swap, No fill, No outline and a weight, so an outline can be cleared from shape after shape without opening the panel.

## [4.12.6] 2026-12-15

### Changed

1. Text styles, Shape styles, Tables and Charts draw their style list and style editor with one shared part, `ST.styleEditor` in `js/styleeditor.js`. Each tool now gives only its own fields. The editor looks and works the same in all four: Style name first, then the tool's settings, then Cancel and Save changes (Save style for a new one), then Duplicate where the tool has it and Delete style.
2. Pressing Enter in Style name saves in Tables and Charts too, as it already did in Text styles and Shape styles.
3. Tables and Charts refuse a style name that is already in use, as Text styles and Shape styles did, so a settings code never holds two styles with the same name.
4. The check for functions written twice now also reads option callbacks, such as the Share settings `out`, `make` and `update` of each list. Lists that save `id`, `name` and their settings no longer write their own `out`: `ST.library` gives it. Layout and Animation presets share `ST.shareable.copyFields`.

### Added

1. A check (`tests/checks/17-style-editor.js`) opens the editor in all four tools and fails when the frame, the buttons, Enter, a repeated name, Duplicate or Delete behave differently in one of them, or when a tool draws style rows or editor buttons itself.

## [4.12.5] 2026-12-15

### Fixed

1. Images and Image fade: photos saved in CMYK print colours no longer come out faded. The Resolution setting made large pictures smaller inside the panel, and the panel's browser turns CMYK into screen colours without the picture's colour profile, which washed them out. CMYK JPEGs are now placed as they are, at full size, so PowerPoint converts their colours as its own Insert does, and the message says why the picture was kept.

## [4.12.4] 2026-12-14

### Added

1. GitHub runs the lint and the tests on every pull request and every push to main (`.github/workflows/tests.yml`). `package.json` pins the versions of Playwright and ESLint the run uses. The add-in still has no build step.
2. A lint pass (`npm run lint`, `eslint.config.js`) fails on a name used without being defined, a variable declared twice, a repeated object key or unreachable code, and on syntax newer than ES5.
3. A release check (`tests/checks/16-release.js`) fails when a file in `taskpane.html` lacks the version in `version.json`, when a script in `js/` is never loaded, or when the newest changelog entry is another version.

## [4.12.3] 2026-12-14

### Changed

1. Three more shared helpers in `js/core.js`: `ST.readJson` reads saved settings and shape tags, `ST.failText` words a failed change ("Couldn't change the slide." plus the reason), and `ST.ui.linkButton` adds small text buttons such as Unlink. Charts and Tables no longer keep their own tag reader, Images and Resize their own failure message, and Text styles and Shape styles their own button maker. Text styles keeps one copy of its style link lookup instead of two.
2. A new check fails when the same function body is written in two places, in one file or across files. Other new checks fail when a tool parses JSON, words a failed change or makes link buttons by hand.

## [4.12.2] 2026-12-14

### Changed

1. Segmented buttons are made one way: `ST.ui.seg` fills an empty row, `ST.ui.segHtml` gives the markup for a tool's panel, and `ST.ui.onSeg` wires the clicks. Animate and Elements no longer keep their own builder, and Animate, Elements, Colours, Copies and Typography no longer wire button rows by hand.
2. Tests: the picture checks are now `15-pictures.js`, so every check file has its own number, and the sample text style font that several checks typed out is in `tests/fixtures/text-style-font.json`. New checks fail when a tool builds or wires segmented buttons by hand, or when two check files share a number.

## [4.12.1] 2026-12-14

### Changed

1. Update all in Text styles and Shape styles runs through one shared review, `ST.review` in `js/review.js`, instead of a copy in each tool. Each tool only says how to scan, sort and write its own text or shapes. What you see and the PowerPoint work it does are unchanged.
2. New checks cover Update all in both tools from scan to review to update, and fail when a tool builds its own Update all review. Tables' Update all has no review step and stays as it is.

## [4.12.0] 2026-12-14

### Added

1. Share settings carries chart styles and animation presets too. Codes made with earlier versions still import.

### Changed

1. Text styles, shape styles, table styles, chart styles and animation presets are read and saved through one helper, `ST.library`, instead of a copy in each tool. Each list registers with Share settings (`ST.shareable`), so a new saved list is shareable without changing `js/share.js`. Colours and Layout presets register too.
2. A new check fails when a tool reads or saves a list in the presentation without `ST.library`.

## [4.11.2] 2026-12-14

### Changed

1. Reading, resizing and cropping pictures moved from the Images tool into `js/picture.js` (`ST.picture`), which Images and Image fade in Elements both use.
2. Tools reach each other through public names: `ST.position` (nudge and resize for keyboard shortcuts, placement for Select similar), `ST.snap` (Snap inside Grid, Position and Size) and `ST.palette.mine` and `ST.palette.template` (colours for Elements). `ST._` handles are for tests only, and a new check fails when another file uses one.

## [4.11.1] 2026-12-14

### Changed

1. A feature this version of PowerPoint lacks is reported in one wording everywhere: "This version of PowerPoint can't" and the action, naming the PowerPoint API version it needs where known.
2. Number boxes in the style editors, typed hex colours and the text style colour code use shared helpers in core (`ST.fieldNumber`, `ST.color.hex`, `ST.color.toRgb`, `ST.color.fromRgb`) instead of copies in each tool. Colours and Images use the XML namespaces from the slide rebuild instead of their own.
3. New tools check PowerPoint features with `ST.require(need, action, api)`. A new check fails when a tool keeps its own copy of these helpers.

## [4.11.0] 2026-12-10

### Added

1. Images: a Resolution setting (220 ppi, 330 ppi or Full, 330 by default). A picture with far more pixels than its frame can show is made smaller when it is placed, like PowerPoint's own Insert. Very large photos, such as 90 megapixel camera files, made PowerPoint slow to move, crop or recolour. The whole picture is kept, so the crop can still be changed. Image fade in Elements follows the same setting.

### Changed

1. Pictures placed by the add-in are marked so PowerPoint may compress them on save, as it marks pictures it inserts itself.
2. A shape turned into a picture no longer carries a style entry whose outline is hidden and that has no effect.

## [4.10.1] 2026-12-10

### Fixed

1. Size: Use selection, with plain numbers as steps of g, put the size in as inches that were then read as g. It now puts in g for a whole step, such as 6g, and inches with the unit otherwise, so the boxes match the size at the top of the panel. The boxes filled after a resize work the same way.
2. Snap: the guides found are shown as soon as the panel opens in a saved presentation, in Grid, Position and Size, instead of reading as not read yet until the first snap.
3. Snap: template guides from the slide layout and master are saved with the presentation too, so snapping after reopening doesn't read the file or copy the slide again.

## [4.10.0] 2026-12-10

### Added

1. Elements: Stat tiles, a row of outlined tiles each with a big number and a short label, typed one per line as `number | label`. One table.
2. Elements: Number stack, a title over labels and big numbers with smaller units, with thin lines between entries, in an outlined panel. One table.
3. Elements: Callout box, an outlined box with a coloured title and a sentence or two. One table cell.
4. Elements: Info grid, items in 2 to 5 columns, each with a bold heading and lines of text, as grey columns or in one outlined box. For profiles, dates and facts. One table.
5. Elements: Progress ring, a ring that fills clockwise to a value with the value in the centre, an optional goal tick, and a title and caption under it. A thick donut style gives a share donut.
6. Elements: the Big number takes an optional Title above it and a Unit, a smaller word after the number.

## [4.9.0] 2026-12-10

### Added

1. Plain numbers are steps of g, in the settings menu. With it on, a plain number in Size, Position and Copies means steps of g instead of inches, so `1.5` is `1.5g`. A number added to a size is in g too (`w+1` is the width plus one step, `+1` grows by one step), numbers that multiply or divide stay plain (`w*2` doubles), and typed units such as `1in`, `12pt` and `2cm` always win.
2. With the setting on, the Size and Position readouts and the ruler under the title show g first, with inches in their tooltips.

### Changed

1. Formulas know which values are lengths, so units, names and plain numbers combine correctly. Without the setting every formula gives the same result as before.

## [4.8.1] 2026-12-10

### Fixed

1. Elements: the Stat card header has no seam between the title and the value. The edge between the two cells is a line in the header colour.

## [4.8.0] 2026-12-10

### Changed

1. Elements: the Stat card is now one PowerPoint table. The title and value share the header row, and the summary, bullets and footer are rows below it. The outline and the rules between bands are cell lines, so where two bands meet there is one line, and each row grows as you type. It used to be seven shapes, with the value and the lines laid over the bands.
2. Elements: the Big number is now one table cell, with a thick left line in the colour as the bar, instead of a bar shape beside a text box.
3. Elements: the Image fade holds its headline inside the fade shape, kept in the solid part by the text margins, so it is the picture and one shape instead of three.
4. Elements: Pointer card bands start and end on whole points, so they meet with no gap.
5. A shared table builder writes tables in the slide rebuild, with theme colours, per cell lines, merged cells and real bullets.

## [4.7.0] 2026-12-09

### Added

1. Charts: Title and Unit line boxes for the selected chart. The title goes at the chart's top left in bold at the title size, with the unit line under it at the base size, both in the highlight colour. They replace the chart's built-in title, and a first format starts with the chart's own title text.
2. Charts: a side legend, now the default. Coloured squares, or short lines for line series, with the series names, in two columns at the chart's bottom right, beside the plot. The plot area makes room for the title and the legend. Bottom and Top still use PowerPoint's own legend.
3. Chart styles have a title size and a number of legend columns.

### Changed

1. The default chart text is 10 pt, with 14 pt titles. Styles already saved in a presentation keep their sizes.
2. Formatting a chart again replaces its title and legend, so they never pile up.
3. The shape builders that Elements uses are shared with Charts, with a font name option for chart text.

## [4.6.0] 2026-12-09

### Added

1. Charts, a new tool in the Content group, formats the selected bar, line or combo chart with a named chart style saved in the presentation, the way Tables formats tables. Selecting a chart opens it.
2. Each series has a role: bars or a line, a colour (Accent, Highlight, Muted or Dark) and the left or right axis. Changing a series to a line, or moving it to the right axis, rebuilds the chart's groups and adds or removes the right axis as needed. The roles are saved on the chart.
3. Highlight shows one category, such as the current year, in the highlight colour and mutes the others.
4. The default chart style: muted past years with the current year in accent1, a dark line without markers on the right axis, dotted grey gridlines, a solid baseline under bold category labels, no value axis lines or tick marks, thousands separators on the left axis and percent on the right. Colours are theme colours, so charts follow the theme. The style editor changes every part.
5. Selecting a chart reads it once, and selecting it again reads nothing. Formatting takes one slide rebuild. The chart's data workbook is never changed.

### Changed

1. Colour boxes in the style editors show theme colours such as accent1 in their swatch once the theme has been read.
2. With a tool open, the tool buttons stay in two even rows however many tools are shown.
3. Theme colour reading, the colour helpers for shades and the drawing helpers for fills and lines are shared by Colours, Elements and Charts instead of kept in each tool. The style list rows, colour boxes and On and Off menus are shared by Tables, Shape styles, Text styles and Charts.

### Fixed

1. A colour box with text that isn't a colour no longer counts it as black.

## [4.5.3] 2026-12-09

### Added

1. Test charts on this slide, in the settings menu, rebuilds the selected slide with its charts read and written back unchanged, then lists each chart with its series and whether its data is inside the file. It checks that charts come through a slide rebuild intact, the first step towards a Charts tool that formats bar, line and combo charts to a style.

## [4.5.2] 2026-12-09

### Changed

1. Shared code for the panel's tools is kept in one place: reading zip files, safe text for the page, colour helpers, button groups and tabs, walking the deck through groups, and slide XML helpers such as shape ids and picture crops. Tools that had their own copies now use the shared ones. Nothing changes in how the panel works.

## [4.5.1] 2026-12-09

### Fixed

1. Snapping to guides is much quicker on large decks. Presentation guides are read from only the parts of the file that hold them, instead of the whole file, which on a deck with pictures or video meant copying every byte of it. On a mock deck of about 9 MB, the first read went from the whole file to 2 slices of 1 MB.
2. The presentation guides found are saved with the presentation, so snapping after you reopen the panel or the file doesn't read the file again. Moving to another slide doesn't read it again either. Read again reads the file and saves the new guides.

### Added

1. Guides from, at the More level under Snap, picks Presentation, Template or Both. Presentation never copies the slide, so it's the quickest. The guide report says when the presentation guides were read.

## [4.5.0] 2026-12-09

### Changed

1. Tables Update all reads every linked table in one step, then formats each table with far fewer trips to PowerPoint. Trimming and decimals are written together, and the cell formatting is sent in large batches. If PowerPoint refuses a batch, the table is formatted step by step as before. On a mock deck with three tables, Update all went from 46 trips to 21, and Insert table from 22 to 14.
2. Colouring text works on every selected shape together. Plain shapes are coloured in one step, and shapes with styled text are read and recoloured together. Colouring four shapes, two of them styled, went from 11 trips to 4.
3. The theme is read from the slide once per master and shared by Colours, Elements and Typography, instead of each tool exporting the slide again.
4. Typography fonts and Animation copy and capture read the slide without taking the lock used for changing slides, and without unpacking pictures.

## [4.4.1] 2026-12-09

### Fixed

1. Typing in a box saves the settings once you pause, instead of on every key. Anything waiting is saved when the panel closes.
2. Closed tools no longer redraw while you type or select. A tool catches up with the latest settings and selection when you open it.
3. The tool buttons at the top are updated in place when the selection changes, instead of being built again.
4. Reading the selection takes one trip to PowerPoint instead of two when one shape is selected.
5. Resizing the panel redraws the Grid preview once per frame, and info tips follow the page while scrolling only when one is open.

## [4.4.0] 2026-12-09

### Changed

1. The panel starts faster. Each tool is set up the first time you open it, instead of all fourteen at startup, and the panel no longer reads the slide, the theme or saved lists for tools that are closed. Startup now asks PowerPoint for the selection only.
2. Saved styles, colours and animation presets are read from the presentation the first time a tool needs them, and lists needed at the same time are read together in one step. Tools that use another tool's list, such as Tables with text styles or Elements with your colours, read it themselves while that tool stays closed.

### Added

1. A test suite in the tests folder runs the panel against a simulated PowerPoint and holds startup and common actions to a budget of PowerPoint calls. The panel never loads it.

## [4.3.0] 2026-12-03

### Changed

1. Animation builds an entrance, an emphasis and an exit on one shape. Replace the same kind (it was Replace their animations) now swaps only an earlier effect of the same kind, in its place in the order, instead of removing every effect on the shape. It shows at Basic, and the message after applying lists what the shape now has.

### Fixed

1. Slide updates check that nobody else changed the slide in the meantime, for files that others are editing too. If someone did, nothing is changed and a message asks you to try again. A refusal from PowerPoint gives a plain message instead of its own error text.
2. Only one slide update runs at a time, so a double click can't start two.
3. Pictures stay packed while a slide is updated, which uses less memory and is faster on slides with large pictures. They go back byte for byte.
4. Quick clicks and nudges read the selection once after a short pause, and Tables reads the selected table only while it is open. Typography no longer re-reads a slide's fonts after the panel updates that slide.

## [4.2.1] 2026-12-03

### Fixed

1. The active tool in the icon strip is a pale blue tile with a blue icon, so each tool's main button and preview stand out more than the strip. Pinned tools keep their dot.
2. Info buttons use the Lucide info icon, drawn cleanly at every size, instead of a small letter i.
3. Titles no longer have tightened letter spacing, and the style status badge is 12 px like the rest of the small text.
4. Corners and gaps follow a 4 px rhythm, and corners inside rounded boxes match the box around them.
5. Colours hides its tab row when only one set of colours is available, instead of showing a single tab.

## [4.2.0] 2026-12-03

### Added

1. Image fade in Elements: a picture with a colour fading over it, from solid to clear, and a headline in the solid part. Choose, drop or paste a picture, or use one selected on the slide. Pick the side or corner the fade starts from on a compass, or type any angle, where it stays solid and where it is clear, and whether the headline is dark, white or picked from the colour.
2. White and Light 2 in the Theme tab of the Elements colour picker, for light fades.

### Changed

1. Sizes in steps of g that fall between steps read ≈3.33g instead of about 3.33g, in Size, Copies, Position, Elements and Tables, matching the ruler.

## [4.1.0] 2026-12-02

### Changed

1. One main button per tool. Snap is a plain button inside Grid, Position and Size, beside each tool's own main action, and Round selection is the main button in Corners.
2. Readouts under the boxes in Size, Copies, Position and Tables show their numbers in the mono face and their words in the interface type, so figures line up like a ruler and messages read like sentences.
3. Tool headers leave out the icon while the icon strip is showing, so longer names such as Typography and Select similar fit.
4. The first section in a tool no longer starts with a dashed rule right under the header.
5. With a tool open, the tool icons sit in two even rows of seven, so every tool shows at once with no scrolling sideways.
6. New tool icons from the free Lucide set, chosen so each one says what its tool does: columns for Grid, an align icon for Position, a resize arrow for Size, a rounded corner for Corners, a dashed selection for Similar, and so on. The licence is in THIRD-PARTY-NOTICES.md.

## [4.0.0] 2026-12-02

### Changed

1. A new look built around precise layout: a cool grey board, white tool sheets, ink-navy text and a deeper blue for actions, with matching dark colours. Headings use Segoe UI Variable's display cut.
2. A live ruler under the title shows the selection's size in inches and in steps of g, over tick marks spaced at g. It replaces the small selection pill, which cut the size off.
3. With a tool open, the tool buttons shrink to one row of icons, grouped by job, so the tool starts near the top of the panel. With nothing open they show their names under Placing shapes, Text and colour, and Content.
4. Grid and other previews sit on graph paper, and sections start with a light dashed rule.
5. Accessibility: every button shows a clear focus ring from the keyboard, text is at least 12 px, and motion is turned off when the system asks for reduced motion.

## [3.13.0] 2026-12-02

### Added

1. Size now includes Snap, the same as in Grid and Position. All three share their settings.

## [3.12.0] 2026-11-26

### Added

1. Elements: Colour has Theme, Template and Yours tabs, the same colours the Colours tool offers. Template and your colours get the same darker header and lighter tints as theme colours, and stay fixed when the theme changes.

## [3.11.1] 2026-11-26

### Removed

1. Start with this presentation and Show the panel when it starts. With the installer's way of adding Slide Tools, PowerPoint reported the add-in as unavailable when a file tried to start it. Open the panel from the Home tab as before.

### Fixed

1. A file saved with Start with this presentation turned on is cleared the next time the panel opens in it. Save the file to keep the change.

## [3.11.0] 2026-11-26

### Added

1. Start with this presentation, in the settings menu: Slide Tools loads by itself when the file opens, so shortcuts and follow selection work at once. Show the panel when it starts opens the panel with the file too. Both are saved in the file, so a company template carries them to every deck made from it.
2. Keyboard shortcut Ctrl+Alt+Shift+P shows the Slide Tools panel.

### Changed

1. Elements opens with a picture of each element, all the same size and drawn in the chosen colour. Picking one shows its settings.
2. Elements: white text and white bands are always white, even when a template's Light 1 theme colour is grey or mapped to a dark colour.
3. The Home tab button is now called Slide Tools Panel, in a Slide Tools group, instead of Grid Panel in Slide Panel. Run the installer once more to get the new name and the new shortcut.

### Fixed

1. Elements: Type a size places the element when nothing is selected. It used to ask for a selection first.

## [3.10.0] 2026-11-26

### Added

1. Elements, a new tool for prebuilt design elements in theme colours and fonts: Stat card (a bordered card with a header holding a title and a value with an automatic up, down or flat arrow, a summary band, bullets and a footer figure, with rules between the bands in the header colour, as thick as the outline), Pointer card (a dark header, a band of bullets and a light footer joined by small pointers) and Big number. An element replaces the selected shape at its size and place, or takes a typed width such as `3col` at the grid area's top left.

## [3.9.0] 2026-11-26

### Changed

1. Animation is laid out like an inspector: Entrance, Emphasis or Exit first, then a searchable gallery of effects with category chips, the preview, and folding Effect, Motion, Timing and Presets sections that show a summary when closed. Copy, Paste, Repeat and Remove sit in one row, and Apply to selection stays at the bottom while you scroll.

## [3.8.0] 2026-11-25

### Added

1. Animation: Repeat for emphasis. Play a pulse, spin, dim or Attention effect such as Flash a number of times, until the next click, or until the end of the slide.
2. Animation: Copy animations and Paste animations. Copy the selected shapes' animations as a set, keeping their order, clicks, with and after, and delays, and paste the set onto other shapes on any slide.
3. Animation: Repeat set adds the selected shapes' animations again, after themselves.

## [3.7.1] 2026-11-25

### Fixed

1. Animation, Images and Copies find the selected shape more reliably in the slide: by its box, then by its name when its position reads slightly differently, then by its id. Shapes that use newer PowerPoint features with a fallback are found too.
2. When a shape still can't be found, the message names it and says why, for example when it sits inside a group and the whole group needs selecting.

## [3.7.0] 2026-11-25

### Added

1. Tables: Row heights, alongside Column widths. Pick rows with chips that show their height in g, then type a height such as `g`, `g/2`, `+g` or `*1.5`. Round to g and Equal work on rows too. A row whose text needs more room stays taller, and the panel says which rows did.

## [3.6.0] 2026-11-24

### Added

1. Tables: Column widths. Pick one or more columns with chips that show their width in g, then type a width such as `2g`, `col`, `+g` or `*1.5`. Round to g and Equal adjust the chosen columns too. The change is direct, with no slide swap.
2. Animation: 44 keyframed effects in new groups, Fade and slide, Back, Bounce, Zoom, Roll and spin, Attention and Exits, including Bounce in, Jack in the box, Rubber band, Heartbeat, Tada, Wobble and Back out. Several are inspired by Animate.css (MIT).

### Changed

1. Animation: presets sit in groups that fold open one at a time, so the list stays short.
2. Animation: keyframed effects use GSAP's elastic, back, expo and power curves, so overshoots and slides move smoothly instead of in stops and starts. Curves are written with about one point every 20 ms, which adds around 1 KB per effect to a saved file.

## [3.5.0] 2026-11-24

### Changed

1. Typography keeps only the settings that change the slide directly, so every change shows on the slide straight away: font, size, style, case, colour, margins, autofit and wrap.
2. Position now includes Snap, the same as in Grid. The two share their settings.

### Removed

1. Typography: character spacing, line spacing, space before and after, kerning and baseline. Add-ins can't set these directly, so they needed a slide swap and couldn't be seen before applying. PowerPoint's own Paragraph and Font settings cover them.
2. Typography: the live preview. It couldn't use Office cloud fonts, so it didn't match the slide.

## [3.4.2] 2026-11-24

### Fixed

1. Images: pasting a new picture onto an existing one no longer keeps the old image in the file unseen. Any slide change made by the panel now drops picture links the slide no longer uses, which keeps files smaller.

## [3.4.1] 2026-11-24

### Changed

1. Size: steps of g show as decimals, such as 2.5g or 3.375g, which are easier to read than fractions.

## [3.4.0] 2026-11-24

### Added

1. Size: the line under Width and Height shows sizes in steps of g as well as inches, such as 6g x 2½g. With the boxes empty, it shows the selected shape's own size. Sizes on whole, half, quarter or eighth steps show as fractions, and others as about, for example about 3.33g.

## [3.3.0] 2026-11-24

### Added

1. Animation, a new tool. Build entrances, exits and emphasis that PowerPoint's menus can't make: real easing curves with GSAP's names (power, sine, expo, circ, back, elastic, bounce, with in, out and in out), several effects at once (fade, move, scale and rotate), exact durations, delays and distances (including grid names), and a preview in the panel that plays the same keyframes written to the slide.
2. Animation: a stagger for several shapes, in picked, left to right or top to bottom order.
3. Animation: starter presets (Fade up, Pop, Slide in, Drop in, Zoom in, Swing in, Elastic grow, Rise out, Shrink out, Pulse, Gentle spin), your own presets saved in the presentation, Capture to reuse an existing shape's animations, and Remove animations from selection.

## [3.2.1] 2026-11-24

### Fixed

1. Startup is more robust. The panel tells PowerPoint it is ready straight away instead of after building every tool, its scripts load without holding up the page, and the update check waits until after launch. This makes the occasional "Error loading add-ins" message at launch less likely.
2. A tool that fails to start shows a note in its card instead of stopping the rest of the panel and the keyboard shortcuts.

## [3.2.0] 2026-11-23

### Added

1. Typography: minus and plus on Character spacing, Line spacing, Space before and Space after. Each box shows the value in use now, read from the shape or its layout, master or default text style, and the steps start from it. The preview shows the result straight away, and Apply spacing sets it.

### Fixed

1. Typography: the Font box no longer turns red for a font name.
2. Typography: the preview shrinks the text the same way PowerPoint does when Shrink text on overflow is on, so it fits the dashed box as it does on the slide.
3. Typography: the preview tries a font's family at the right weight, such as Avenir Next LT Pro at Light, and says when a font isn't available to the panel, as with Office cloud fonts, instead of quietly showing another font.
4. Typography: Case buttons no longer look half on when PowerPoint can't report them.

## [3.1.1] 2026-11-23

### Fixed

1. Typography: selecting a shape with no text no longer shows a large empty preview. The preview only appears when there is text to show.

## [3.1.0] 2026-11-23

### Added

1. Typography: font controls. Font (with the theme's heading and body fonts first in the list), Size with minus and plus, Bold, Italic and Underline, and at More, All caps, Small caps and Strike. They apply straight away to the highlighted text, or to all the text in the selected shapes, and show the current settings.
2. Typography: a text colour button that opens Colours set to Text, with Typography pinned beside it.
3. Typography: every points box takes grid formulas in points, such as `2g` for a size, `g/2` for a margin or `g` for line spacing. Size also takes `+2` or `*1.5`, worked out from each text's own size. A box that can't be read turns red and says why.

## [3.0.0] 2026-11-23

### Changed

1. Tool buttons at the top of the panel replace the long scrolling stack. Every tool is named in one small grid, grouped by job: Grid, Position, Size and Copies, then Typography, Colours, Text styles and Shape styles, then Images, Tables, Corners and Similar. Clicking a button opens that tool and closes the others, so there is little to scroll. Show all tools in one list, in the settings menu, brings back the stacked view.
2. Arrange, Transform, Layout and Match are regrouped by job. Layout is now Grid and holds Snap, Arrange is now Position and holds copy and paste position, Transform is now Size, and Match is now Select similar. In detail:
   1. Layout is now Grid, and Snap (guides, columns, steps and the guide report) moves into it. Use in Layout is now Use for grid.
   2. Arrange is now Position, and copy and paste position and size moves into it from Match.
   3. Transform is now Size: width and height, lock, reference point and match size.
   4. Match is now Select similar.
3. Saved panel arrangements start once from the new grouped order. Settings, styles, presets and keyboard shortcuts carry over unchanged.

### Added

1. Copies, its own tool, split out of Transform with all the same settings. It shares the reference point with Size.
2. Pin a tool from its header to keep it open while you open another, such as Size and Position together.
3. The panel follows the selection: selecting a picture opens Images, a table opens Tables, and clicking into text opens Typography. Selecting shapes never changes what is open. Open tools with the selection, in the settings menu, turns this off.

## [2.31.0] 2026-11-23

### Added

1. Typography: a live preview. A scaled copy of the first selected text box, with its font, size, colour, width and margins, updates as you type spacing and margin values, so you can see line breaks and tightness before applying. The dashed line marks the shape's height. A switch at More hides it.

### Fixed

1. Typography: the Autofit buttons are now Off, Shrink and Resize, and margin labels are Left, Right, Top and Bottom, so nothing breaks onto two lines on narrow panels.
2. On panels 330 px wide or less, the level button shows just its dots, so tool titles aren't cut off, and the fold button no longer sticks out past the edge.

## [2.30.0] 2026-11-23

### Added

1. Typography, a new tool. Set exact character spacing, line spacing in points or lines, space before and after paragraphs, kerning and baseline for all the text in the selected shapes. Empty boxes are left alone. Margins, autofit and wrapping apply straight away. Read from selection copies a shape's settings into the boxes.

## [2.29.0] 2026-11-23

### Added

1. Images, a new tool. Paste into shape turns the selected shapes into real pictures with the same position, size, corners and outline, cropped to fill without stretching. The whole picture is kept, so PowerPoint's Crop button can pan and zoom it afterwards. Pasting onto a picture swaps its image, and an empty picture placeholder stays a placeholder.
2. Images: Crop position moves the crop of selected pictures to any of nine points, keeping how much is cropped, and sets where new pictures are cropped from. Reset crop shows the whole picture again.

### Changed

1. Crop pictures to fit moves from Transform to Images.

### Removed

1. Transform: Picture fill, replaced by Images, since a filled shape's crop couldn't be adjusted afterwards.

## [2.28.0] 2026-11-23

### Added

1. Versions and updates in the settings menu. The top of the menu shows the panel and install versions. The panel checks for updates when it opens and puts a dot on the settings button when one is ready. Update panel reloads it with the new version, and a short What's new list shows the changes. When a new install file is out, Download installer gets it, ready to double click.

### Changed

1. The install file tells the panel which install it is. Run the installer once more so the panel can track it.

## [2.27.2] 2026-11-23

### Changed

1. Size shortcuts: Ctrl+Alt+Shift+I now makes the selection taller and K makes it shorter.

## [2.27.1] 2026-11-23

### Fixed

1. Changed shortcut keys could be ignored because PowerPoint kept an old copy of the key list. The install file now gives the list a versioned address, so PowerPoint fetches the current keys. Run the installer once more to pick this up.

## [2.27.0] 2026-11-23

### Added

1. Transform: Picture fill. Select shapes, then paste, drop or choose a picture to fill them like a picture placeholder. Fill and crop crops the picture to each shape's proportions so it never stretches, with the crop following the reference point. Fit inside, at More, shows the whole picture. The picture is cropped inside the panel and stays on this computer. Paste again to swap it.

## [2.26.1] 2026-11-23

### Changed

1. The size shortcuts move to Ctrl+Alt+Shift+I, J, K and L, laid out like the arrow keys (L wider, J narrower, K taller, I shorter, Cmd+Option+Shift on a Mac), because PowerPoint keeps Alt+Shift with the arrows for moving text.

### Removed

1. The align and distribute shortcuts, to free the keys. The Align and Distribute buttons in Arrange are unchanged.

## [2.26.0] 2026-11-23

### Added

1. Size shortcuts: Alt+Shift+Right and Down make the selection wider and taller, and Left and Up make it narrower and shorter, by Arrange's Nudge by amount (Option+Shift on a Mac). Sizes change around Transform's reference point, a straight line only changes along its length, and nothing shrinks below 1 pt.

## [2.25.1] 2026-11-23

### Fixed

1. Keyboard shortcuts could show "This add-in could not be started". The install file now names the panel page as the add-in's function file, so PowerPoint can start Slide Tools when a shortcut is pressed, and the shortcut actions are registered as soon as the page loads. Run the installer once more to pick this up.

## [2.25.0] 2026-11-23

### Added

1. Keyboard shortcuts that work while the slide has focus: Ctrl+Alt+Shift with an arrow to nudge, D to repeat the last action, L, C, R, T, M and B to align, and H and V to distribute (Cmd+Option+Shift on a Mac). They need PowerPoint for Windows 2601 or later, PowerPoint for Mac 16.105.2 or later, or PowerPoint on the web. Keyboard shortcuts in the settings menu lists them, and the Arrange buttons show their keys in their tooltips.

### Changed

1. The install file now uses a shared runtime and links the shortcut keys. Installs from before 2.25.0 need the installer run once more for the shortcuts. Everything else keeps working without it.

## [2.24.0] 2026-11-23

### Changed

1. Arrange: Nudge is now part of the Basic level.
2. Transform: when a Move box can't be read, the box turns red and the message says what to change, such as "Move down ends with +", or which name isn't known. The message shows at every level, before Make copies is clicked.

### Removed

1. Colours: the Contrast check.

### Fixed

1. Colours: colouring text could fail with "PowerPoint didn't accept one of the values". Text without a Slide Tools style is now coloured in one step, and styled text falls back to a plain colour if PowerPoint refuses the detailed edit.

## [2.23.0] 2026-11-23

### Added

1. Colours: a Contrast check at the More level. For the selected shape it shows the text colour on the fill, the contrast ratio, and whether it passes for body text (4.5 to 1) and large text (3 to 1). When body text fails, it suggests a passing colour from the theme, your colours, white or black, and applies it with one click while keeping style links.
2. Tables: Paste data. Cells copied from Excel build the new table, with the first row as the header and column roles worked out from the values. Quoted cells with line breaks are handled, up to 40 rows and 20 columns.
3. Tables: Line up decimals, a style setting on by default. Numbers in data columns are padded to the same number of decimal places so the points line up, keeping currency signs, separators, percent signs and brackets. Only cells that change are rewritten.

## [2.22.0] 2026-11-23

### Added

1. Layout: Column ratio and Row ratio for unequal columns and rows, such as `2:1:1`. The number of parts sets Columns or Rows, Draw, Fit and the preview follow the ratios, and Arrange's Columns snapping uses the same cells. Ratios are saved in presets.
2. Transform: Rows for copies, which makes a grid in one step. Each row repeats the original and its copies across, one Move down lower, or the shape's height plus the row gap apart when Move down is empty.

### Changed

1. Layout: the cell size readout lists each width and height when they differ, in a smaller size when it is long.

## [2.21.0] 2026-11-23

### Added

1. Share settings, in the settings menu. Export copies a settings code with any of your text styles, shape styles, table styles, colours and Layout presets. Import takes a pasted code and merges it (adding new items and updating ones with the same name) or replaces the chosen lists. Shape styles stay linked to their text styles.
2. A Repeat button in the top bar runs the last action again on the current selection with the same values: Resize, Match size, Make copies, Align, Distribute, Even gaps, Snap, Round corners, and applying a style or colour.
3. A Replace this slide? message before cropping pictures or making copies, explaining that comments may not carry over and Undo takes more than one step, with Don't ask again. Cancelling a crop keeps the pictures in proportion instead. Ask before replacing a slide again, in the settings menu, brings the message back.

## [2.20.2] 2026-11-23

### Changed

1. The install guide is now a page in the manual, in the same design, linked from the top bar, the sidebar and Getting started. INSTALL.md is a short pointer to it.

## [2.20.1] 2026-11-23

### Changed

1. Manual: the same design polish as the panel. Content, layout and navigation are unchanged.
   1. Sidebar and table headings are in normal case instead of small spaced capitals, and headings are a little lighter.
   2. Numbered markers and table numbers are ink circles with monospaced digits, and step numbers are outlined circles.
   3. Level tags show the panel's dots: one for Basic, two for More, three for Full.
   4. Diagram guides are neutral dashed lines, code and keys use the panel's monospaced face, and spacing sits on a 4 px grid.
   5. Markers show a ring on hover instead of growing.

## [2.20.0] 2026-11-23

### Changed

1. A design polish across the panel. Every tool, control and behaviour is unchanged.
   1. Section labels are in normal case instead of small spaced capitals, and the Layout tiles read Across, Down, Grid and Cells.
   2. Measurements (cell size, selection details, tile values and result lines) use a monospaced face with even digits, in ink instead of blue.
   3. Blue is kept for main buttons, selections and switches. Tool icons and stepper buttons are grey.
   4. The Layout preview shows the grid area as a slide with a dashed guide on a grey canvas, with flat cells and ink outlines for selected shapes. The Copies preview uses the same canvas.
   5. Sizes sit on a 4 px grid, buttons match the height of input boxes, badges and chips have small rounded corners, and nothing is heavier than weight 600.
   6. Motion uses short named fades with one easing curve. Swatches show a ring on hover instead of growing.
   7. Single sentence status lines no longer end with a period.

## [2.19.0] 2026-11-20

### Added

1. Transform: Copies, working like Illustrator's Transform effect. Set a number of copies, Move across and down, Scale across and down, Rotate and Reflect X and Y, around the reference point. Each copy is transformed from the one before. Space by Distance or Gap. All boxes take formulas such as `w+gap`, and a live preview shows the result. Copies are exact, including text, formatting, pictures, groups and tables, and are selected afterwards.

### Changed

1. Resize is now called Transform. Saved settings, order and levels carry over.
2. Resize from is now Reference point, shared by resizing, matching, cropping and copies.
3. Picture cropping and copies share one in-memory slide rebuild. Only the slide is edited, never masters or layouts, and nothing leaves the panel.

### Fixed

1. Layout: the gap rows show all six choices on one line.

## [2.18.0] 2026-11-17

### Added

1. Layout: None in both gap rows, so cells sit edge to edge.
2. Resize: lines are resized by their length from either box, keeping their direction. Horizontal, vertical and diagonal lines all work, and the result line shows the length.
3. Resize: Crop pictures to fit. When a picture's frame changes shape, the picture is cropped to fill it instead of being stretched. The picture keeps its scale and the Resize from point stays still, and it grows only when the frame would run past its edges. The crop is written to a copy of the slide in memory, which replaces the original. Masters and layouts are never edited, and nothing leaves the panel.

### Changed

1. Resize: Match size compares lines by length and matches them to each other, separately from other shapes.
2. Resize: Use selection puts a line's length in Width.

## [2.17.0] 2026-11-17

### Added

1. Tables: spaces, tabs and line breaks at the start and end of each cell are trimmed before formatting, so text pasted from Excel wraps properly and column widths fit the real text. Spaces inside the text are kept, and only cells that change are rewritten. A style setting turns it off.
2. Tables: a Trim spaces button for a one-off clean up of the selected table.

## [2.16.0] 2026-11-17

### Added

1. A full manual page for every tool in `manual/`: overview and quick start, an annotated screenshot with a numbered marker on each control, a reference table covering every button, box, switch and chip (level, what it does, values and defaults, notes), how it works, recipes, limits and edge cases, messages and what to do, and related tools.
2. Reference pages: Formulas and units, Glossary, and Expert tips.
3. A new manual home page with panel basics, what is saved where, PowerPoint requirements and troubleshooting.
4. Shared navigation on every page: top bar, a sidebar of all pages, an "On this page" list, and Previous and Next links. Light and dark themes, and readable on a phone.

### Changed

1. How to use in each tool's menu now opens that tool's own manual page.

## [2.15.0] 2026-11-17

### Added

1. User manual at `manual.html`: getting started, then a section per tool with quick start steps, a before and after example, panel screenshots, what each level shows, and tips. Light and dark, and readable on a phone.
2. How to use in every tool's ... menu, opening that tool's section of the manual.

### Changed

1. Every tool's i tip is now one line saying what the tool does, followed by up to three steps. Layout and Corners have one for the first time.
2. Explanations that sat under controls moved into small i icons next to the setting they describe (grid spacing, gaps, formulas, corners, distribute, snap modes, match by, paste from, table columns, table fonts, column fill and sizes).
3. Shorter empty states and clearer button hover text.

## [2.14.0] 2026-11-16

### Changed

1. Tables: with only one category column, the lines between groups are 1/4 pt instead of 1 pt. The header, total and bottom rules stay 1 pt. A setting in the style editor turns this off.

## [2.13.2] 2026-11-16

### Fixed

1. Tables: tables inside content placeholders, which is how the table icon in a layout creates them, weren't recognised, so applying a style said no table was selected. They're now found when selected, with the cursor in a cell, and by Update all.
2. Tables: when the selection isn't a table, the message names what is selected.
3. Tables: total rows are ignored when guessing column roles, so an empty label cell in a total row no longer turns a label column into a category.

### Added

1. Tables: a line at the More level showing what PowerPoint reports about the selection.

## [2.13.1] 2026-11-16

### Fixed

1. Tables: clicking a table style could say "Select a table first" even with a table selected, most often on the first click when the line check runs. The table is now found before the check and selected again afterwards.
2. Tables: with the cursor inside a cell, where PowerPoint reports no selected shape, the panel uses the table it last saw on the slide, or the only table on the slide. The column chips show in that case too.

## [2.13.0] 2026-11-16

### Added

1. Tables: grid-based sizes. The table fills the Layout grid area in whole steps of the grid spacing g, category and data columns fit their text, label columns take the rest, and rows are 1g tall, growing in 1/4 g steps when text wraps. Adjustable or switchable in the style editor.
2. Tables: Check lines, a one-time test that finds out how this PowerPoint shows table lines, remembered on this computer and repeatable from the More level.

### Fixed

1. Tables: on PowerPoint versions that apply table line transparency the opposite way round, lines meant to show were hidden and lines meant to be hidden showed as thin grey lines. Lines now follow the result of the line check.

## [2.12.1] 2026-11-16

### Fixed

1. Tables: Insert table could fail with "PowerPoint didn't accept one of the values". It now adds a plain table first and then formats it, falling back to a simpler request if PowerPoint refuses the first one.
2. Tables: formatting is sent in separate groups (lines, fill, fonts, padding, alignment). If PowerPoint refuses one group, the rest still apply, and the message names the group that was refused.

## [2.12.0] 2026-11-16

### Added

1. Tables tool: named table styles saved in the presentation. Insert a formatted table at the Layout grid area, or format the selected table with one click.
2. Column roles per table (Category, Label, Data), guessed from the contents and changed with a click. Roles set alignment, which columns get group rules, and where the thin vertical lines go.
3. Default table style: 1 pt rules under the header and the table, 1 pt rules above new groups and total rows, 1/4 pt row lines, banded 2nd, 4th, 6th... columns, Avenir Next LT Pro fonts, and 0.05 in padding with flush outer edges.
4. Style editor for fonts (or text styles), every line's weight, colour and visibility, column fill, padding and the total row word. Update all reformats every linked table.
5. Stack repeats: blanks category labels that repeat the row above within the same group.

## [2.11.0] 2026-11-16

### Added

1. INSTALL.md: a step by step install guide for new users, with quick install, manual install, uninstall and troubleshooting.
2. A one click installer, `install/Install-SlideTools.cmd`, that downloads the install file into the user's folder and adds the per user PowerPoint setting. No admin rights needed.
3. A matching uninstaller, `install/Uninstall-SlideTools.cmd`.

## [2.10.1] 2026-11-13

### Fixed

1. Arrange: Guides found no guides in decks whose guides are presentation guides (the kind you can drag on any slide, usually brought in by the template). The panel now reads the open file, read only, and finds presentation guides as well as the current slide's layout and master guides.
2. Arrange: the guide report says where the guides were found, and what was checked when none were.

## [2.10.0] 2026-11-13

### Added

1. Arrange: Snap to template guides. The guides built into your template are read from the current slide's layout and master, and shapes snap to the nearest real guide. Snap all four edges works with guides too.
2. Arrange: a report on the template's guides at the More level, with their spacing and any guide slightly off the pattern, and Use in Layout to copy the spacing and starting position into the Layout tool.
3. Number boxes accept units: `30pt`, `1.5cm` and `12mm` are converted to inches.

### Changed

1. Arrange: the snap modes are now Guides, Columns and Steps (previously Grid cells and Fine grid), shown at every level, with a line describing what the chosen mode does.
2. The snap button is now just Snap, and the Grid heading is now Snap.

### Fixed

1. Number boxes rounded values to three decimal places when you clicked away, so a precise spacing such as 5/12 became 0.417 and shapes drifted from 30 pt guides across the slide. Values now keep five decimal places.
2. Use selection as area keeps five decimal places too.

## [2.9.0] 2026-11-13

### Added

1. Match tool: select every shape on the slide that matches the selected one by fill colour, outline, shape style, text style, size or type.
2. Match: Previous slide and Next slide jump to the next slide with matches and select them there, with a count for the slide and the whole presentation.
3. Match: copy a shape's position and size and paste the position, the size or both onto selected shapes, lined up by any of nine anchor points.

### Changed

1. PowerPoint errors are shown as plain sentences, for example "A shape or slide changed while this was running", instead of PowerPoint's own wording.
2. Styles: scanning the slides for Update all and font suggestions takes about a third as many trips to PowerPoint, which is noticeably faster on large presentations.
3. Colours and Layout load only the slide details they need, which helps on large presentations.

### Fixed

1. Resize with Lock aspect ratio on a straight line no longer produces an invalid size.
2. Draw on slide and Fit selection explain why when the grid doesn't fit its area, instead of doing nothing.

## [2.8.0] 2026-11-12

### Changed

1. Colours: Theme, Template and Yours are now tabs under the Fill, Outline and Text switch, and the panel remembers the last one used.
2. Colours: template colours are split into single colours and colour families (a colour with its tints in a column). Empty white slots are left out, and the grids keep their columns at any width instead of wrapping.
3. Narrow panels hide the detail level word in tool headers so the fold arrow stays on screen.
4. The install file's provider name is now "Slide Tools". Manifest version 1.0.0.2.

## [2.7.0] 2026-11-12

### Added

1. Colours: the five rows of tints and shades under each theme colour, worked out the same way as PowerPoint's colour menu and named the same way, for example "Accent 1, Lighter 40%".
2. Colours: Template colours, the Custom Colors saved in the template's theme, read from a copy of the first slide without changing the deck.

### Changed

1. Colours: theme colours now follow PowerPoint's order and names (Background 1, Text 1, Background 2, Text 2, Accent 1 to 6).

### Removed

1. The Consistency check tool. It was too granular to be useful, listing hundreds of tiny grid offsets on a single slide.

## [2.6.0] 2026-11-12

### Added

1. Consistency check tool: one scan of normal slides for shapes nearly on the grid, text with no style, unlinked text and shape lookalikes, odd corner radii, and colours outside the palette.
2. Click an item to select it on its slide. Snap, Link and Set fixes per item, and Fix all per group.
3. Choose which checks run and the grid tolerance at the More level.

### Changed

1. Each tool's i icon now sits in its header, so it no longer covers the tool's first row.

## [2.5.0] 2026-11-12

### Added

1. Colours tool: theme colours (read only) and your own palette saved in the presentation, applied to fill, outline or text with one click.
2. Add colours by hex, colour picker, or from the selected shape's fill or text's colour. Rename, reorder and remove them at the More level.
3. Recolouring styled text from the Colours tool keeps its text style link, recording the colour as a local change.
4. The colour pickers in the Styles and Shape styles editors suggest palette and theme colours.

## [2.4.0] 2026-11-12

### Added

1. Arrange tool: align left, centre, right, top, middle or bottom, relative to the selection, the Layout grid area or the largest shape.
2. Distribute across or down with an exact gap that accepts formulas such as g, and even gaps that keep the outer shapes still.
3. Snap to grid: to the nearest Layout cell corner, optionally resizing to whole cells, or to a fine grid in steps of g, optionally snapping all four edges.
4. Nudge by an amount or formula, and swap two shapes.

## [2.3.0] 2026-11-12

### Added

1. Shape styles tool, saved inside the presentation, covering fill (solid or none, transparency), outline (on or off, colour, weight, dash, line type, transparency), corner radius, text box margins, vertical alignment, wrap and autofit.
2. A shape style can include a text style, applied to the text inside.
3. Sample a shape, apply with one click, and Update all for shapes, which keeps hand changes on linked shapes and offers lookalikes with a choice to leave them, apply the style, or apply it and keep their colours.
4. Selection status at the More level with reset, unlink and link buttons.

## [2.2.1] 2026-11-12

### Fixed

1. The i info tips were cut off by the edge of their tool, so the Resize tool had to be at Full to read the whole tip. Tips now open over the rest of the panel, above the icon when there isn't room below, and scroll if they're taller than the panel.

## [2.2.0] 2026-11-12

### Added

1. Styles tool for character styles, saved inside the presentation.
2. Sample a style from selected text, or start from a blank style. Mixed settings are left out.
3. Apply a style to selected text or whole text boxes with one click.
4. Edit styles, then Update all pushes the edits to every normal slide after showing what will change. Masters and layouts are never touched.
5. Local changes on linked text are kept when a style is updated.
6. Lookalike detection for text that matches a style but has lost its link, for example after recolouring from the ribbon. Choose to leave it, apply the style and colour, or apply the style and keep its colour, for the whole group or item by item.
7. Selection status at the More level shows the style in use, a "+" for local changes, and buttons to reset, unlink or relink.
8. Font suggestions in the style editor: fonts used in the presentation, fonts in saved styles, and installed fonts where PowerPoint's browser allows listing them. A refused or unavailable font check is remembered for about 12 hours so you aren't asked again.
9. Weight safeguards: weighted fonts such as Semibold, Black or Light get Bold set to Off automatically, with a warning if you switch it back on. Applying a weighted font with Bold on Leave switches leftover bold off. Bold On with no font warns about fake bold.

### Changed

1. Reset to defaults is greyed out in the tool menu for tools that have nothing to reset.

## [2.1.0] 2026-11-12

### Changed

1. Resize: Resize from (the anchor picker) now shows at the More level as well as Full.
2. Resize: the formula help is now a small i icon at the top right of the tool. Hover over it, or tab to it, to read the help. It's available at every level.

## [2.0.0] 2026-11-12

### Changed

1. The panel is now a stack of dockable tool panels, one per tool, in the style of Illustrator's panels.
2. Grid, Layout presets, Position on slide and the preview are combined into a single Layout tool.
3. The preview sits inside the Layout tool instead of staying pinned over everything else.
4. Draw on slide and Fit selection moved from the bottom bar into the Layout tool.
5. Max width and Max height are now called Area width and Area height.
6. The code is split into separate files per tool so new tools can be added without touching the others.

### Added

Panel:

1. Each tool has detail levels (Basic, More, Full), cycled with a button in its header. Tools only show the levels they need.
2. Fold any tool down to its header.
3. Drag tools by the grip to reorder them, or use Move up and Move down in the tool menu.
4. Hide and show tools from the settings button, plus Unfold all, Fold all and Reset panel arrangement.
5. Reset any tool to its defaults from its menu.
6. Order, detail levels, folding and hidden tools are remembered.
7. Dark theme that follows PowerPoint.

Layout:

1. Use selection as area sets the grid position and size from the selected shapes.
2. Save your own presets with a name, and delete them again.
3. New shapes are selected after drawing, and can optionally be grouped.
4. Selected shapes appear as dashed outlines on the preview.

Resize:

1. Lock aspect ratio.
2. Resize from any of nine anchor points.
3. Match selected shapes to the largest or smallest.
4. Recent formulas, with one click to reuse.

Corners:

1. Radius presets (2, 4, 8, 12 and 16 pt).
2. Read radius from a selected rounded rectangle.
3. Press Enter in the Radius box to round the selection.

Project:

1. README with install, usage, troubleshooting and a guide to adding tools.
2. This changelog.
3. `slidetools-manifest.xml` kept in the repository, with the corrected `Slidetools` address.

## [1.0.0] 2026-11-12

### Added

1. First release of the side panel: grid calculator with presets and preview, Draw on slide, Fit selection, formula based Resize, and Corners for rounded rectangles.
2. Settings saved between sessions.
