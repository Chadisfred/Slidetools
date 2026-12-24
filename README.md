# Slide Tools

A PowerPoint side panel for laying out grids, resizing shapes with formulas, rounding corners, selecting and matching similar shapes, and managing character, shape and table styles. It runs as an Office web add-in and is hosted on GitHub Pages:

https://chadisfred.github.io/Slidetools/taskpane.html

Open that address in a browser to try the panel in preview mode. The calculator works there, and the slide buttons work once the panel is opened from PowerPoint.

Note the capital S in `Slidetools`. The address doesn't work with a lowercase s.

New to the tools? The [user manual](https://chadisfred.github.io/Slidetools/manual.html) has a full page for every tool: an annotated screenshot with a reference entry for every control, how it works, recipes for real tasks, limits and messages. It also has reference pages for [formulas and units](https://chadisfred.github.io/Slidetools/manual/formulas.html), a [glossary](https://chadisfred.github.io/Slidetools/manual/glossary.html) and [expert tips](https://chadisfred.github.io/Slidetools/manual/tips.html). In the panel, How to use in each tool's ... menu opens that tool's page.

## Contents

1. [Installing](#installing)
2. [Using the panel](#using-the-panel)
3. [The tools](#the-tools)
4. [Keyboard shortcuts](#keyboard-shortcuts)
5. [Formulas](#formulas)
6. [Updating](#updating)
7. [Troubleshooting](#troubleshooting)
8. [Project layout](#project-layout)
9. [Adding a new tool](#adding-a-new-tool)

## Installing

The easiest way is the one click installer. See the [install guide](https://chadisfred.github.io/Slidetools/manual/install.html), which is written to be handed to anyone who wants the add-in. The options below are for doing it by hand or for whole teams.

The install file is `slidetools-manifest.xml`. Save it somewhere permanent on your PC, for example `C:\Users\<you>\Slidetools\slidetools-manifest.xml`. Don't move or rename it afterwards, because PowerPoint looks for it at that exact path.

### Option 1: per user setting (no admin rights needed)

1. Close PowerPoint completely.
2. Open Command Prompt (not as administrator) and run, with your own path:

   ```
   reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v SlideTools /t REG_SZ /d "C:\Users\<you>\Slidetools\slidetools-manifest.xml" /f
   ```

3. Open PowerPoint. A Slide Tools Panel button appears at the right of the Home tab, in a group called Slide Tools. If it doesn't, look under Home, Add-ins, More Add-ins, My Add-ins.

To remove it:

```
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v SlideTools /f
```

### Option 2: shared folder catalog (needs folder sharing rights)

1. Share the folder that holds the manifest and copy its network path, such as `\\YOURPC\Slidetools`.
2. In PowerPoint, go to File, Options, Trust Center, Trust Center Settings, Trusted Add-in Catalogs.
3. Paste the path into Catalog Url, click Add catalog, tick Show in Menu, click OK and restart PowerPoint.
4. On the Home tab, click Add-ins, then Advanced or More Add-ins, choose Shared Folder, pick Slide Tools Panel and click Add.

### For a whole team

Ask IT to deploy `slidetools-manifest.xml` from the Microsoft 365 admin center under Integrated apps. Everyone then gets the button without any local setup.

## Using the panel

Under the title, a dark ruler shows the selected shape's size in inches and in steps of g, such as `2.778 × 1.389 in` and `≈6.61g × ≈3.31g`, over tick marks spaced at g. The numbers count to the new size when a shape changes. With several shapes selected it shows how many.

The tools sit in four groups. Pick a group, then a tool. Opening a tool any other way shows its group. The icons come from Lucide (see THIRD-PARTY-NOTICES.md):

| Group | Tools |
| --- | --- |
| Arrange | Size, Snap, Position, Grid, Copies |
| Style | Typography, Colours, Text styles, Shape styles, Corners |
| Insert | Elements, Images, Tables, Charts, Assembly |
| Finish | Animation, Similar, Deck check |

Click a button to open that tool. The other tools close, so there is little scrolling. Click the open tool's button again to close it.

1. Pin a tool with the pin in its header to keep it open while you open another, for example Size and Position together. Pinned tools show first and have a dot on their button.
2. The panel follows the selection. Selecting a picture opens Images, a table opens Tables, a chart opens Charts, and clicking into text opens Typography. Selecting shapes never changes what is open. The matching button, or its group, gets a dashed outline either way, and Open tools with the selection in the settings menu turns the opening off.
3. Show all tools in one list, in the settings menu, brings back the stacked view, where each tool folds and unfolds on its own.
4. Plain numbers are steps of g, in the settings menu, makes a plain number in Size, Position and Copies mean steps of g instead of inches, so `1.5` is `1.5g` and `w+1` is the width plus one step. Numbers that multiply stay plain (`w*2` doubles), typed units such as `1in` or `12pt` always win, and the readouts and ruler show g first with inches in their tooltips.
5. Measure to the outline, in the settings menu, makes Size, Snap, Position and Grid Fit work with the box you see. PowerPoint centres an outline on the edge, so a 1 pt outline shows 0.5 pt outside each side. With this on, a typed size and a snapped edge include the outline. Grid's Draw on slide makes shapes without outlines unless Draw without outlines is turned off.
6. Check this PowerPoint, in the settings menu, tries turning, outlines, snapping, placing a picture and cropping on a scratch slide, removes the slide and lists what passed, with the versions, to copy. Scripts get the same results from `ST.selfcheck.run()`.

Every tool header has the same controls:

| Control | What it does |
| --- | --- |
| Dotted grip on the left | Drag to change the order of the pinned tools, or of the list |
| Tool name or the cross on the right | Close the tool. In the one list view it is an arrow that folds the tool |
| Pin | Keep the tool open when you open another |
| Detail button (Basic, More, Full) | Click to cycle how much of the tool is shown |
| i icon | Hover or tab to it for a short guide to the tool |
| Three dots | Move earlier or later in its group, reset the tool to its defaults, or hide it |

The sliders button at the top right shows the versions and updates, and lists every tool so you can show or hide each one. It also has Show all tools in one list, Open tools with the selection, Plain numbers are steps of g, Unpin all (or Unfold all and Fold all in the one list view), Share settings, Keyboard shortcuts, Ask before replacing a slide again and Reset panel arrangement.

The circular arrow next to it repeats the last action on the current selection, with the same values. Hover it to see what it will do. It covers Resize, Move, Match size, Make copies, Align, Distribute, Even gaps, Snap, Round corners, and applying a style or colour.

Share settings copies a settings code for your text styles, shape styles, table styles, chart styles, colours, grid presets and animation presets. Send it to someone, and they paste it under Import, then choose Merge (add new items and update ones with the same name) or Replace. The code is plain text you copy and paste yourself.

Cropping pictures and making copies replace the slide with an edited copy. The first time, a message explains that slide comments may not carry over and Undo takes more than one step, with a Don't ask again box. The copy goes in before the original is removed, pictures go back exactly as they were, and if someone else changes the slide in the meantime, nothing is changed and a message asks you to try again.

Detail levels:

1. Basic shows just enough for the everyday job.
2. More adds the common settings.
3. Full shows everything, including help text and less used options.

Tools that don't need three levels only offer the ones they use. Corners has Basic and Full. On a narrow panel the level button shows just its dots, and its tooltip names the level.

The panel remembers your values, tool order, the open and pinned tools, detail levels, folded panels and hidden tools between sessions. If PowerPoint uses a dark theme, the panel follows it.

## The tools

### Grid

Works out an evenly spaced grid, draws it on the slide, and fits selected shapes into it.

| Level | Shows |
| --- | --- |
| Basic | Presets, columns and rows, Draw on slide, Fit selection |
| More | Preview, cell size, grid spacing, area width and height, Use selection as area, gap sizes, ratios, the grid saved in the deck |
| Full | Gap and grid tiles, left and top position, draw with rounded corners, group after drawing, save your own presets |

Tips:

1. Use selection as area: select a box or placeholder and the grid takes its position and size. With several shapes selected, it uses the box around all of them.
2. The preview shows selected shapes as dashed outlines, so you can see where they sit against the grid before you click Fit.
3. Fit places shapes in reading order: top to bottom, then left to right.
4. Your own presets appear after the built in ones. Hover a preset and click the small cross to delete it. Resetting the tool doesn't delete them.
5. After drawing, the new shapes are selected. With Group shapes after drawing on, they're grouped first. Both need a recent version of PowerPoint.
6. Choose None for a gap to put cells edge to edge.
7. Column ratio and Row ratio make unequal columns and rows. Type `2:1:1` for a first column twice as wide as the other two. The number of parts sets Columns or Rows, and changing the count by hand clears the ratio.
8. Fit crops pictures to fill their cells and never stretches them. It trims from Crop position in Images, the centre unless you change it, and never brings back what you cropped out by hand. Trying another grid starts again from what showed before, until the panel closes. To keep a head or a tower in view, select the picture and click a Crop position. The next grid keeps that choice, and pictures fitted for the first time start from the last one clicked. This replaces the slide with an edited copy, as Size does when it crops. With Crop pictures to fit off, or if you cancel that message, each picture stays whole and in proportion inside its cell. A group takes its cell's size as a whole, so ungroup a photo and its caption first.
9. Save in deck keeps the grid in the presentation. A colleague whose grid differs sees an offer at the top of the panel when they open it, and nothing changes until they click Use deck grid. Back to my grid returns the one they had. After Keep mine the offer comes back only when the deck's grid is saved again, or when their own spacing, area or gaps change. Replacing a grid already in the deck asks first.

### Position

Lines shapes up, spaces them exactly, nudges them by the grid step, and copies one shape's position and size onto others.

| Level | Shows |
| --- | --- |
| Basic | Align buttons (left, centre, right, top, middle, bottom), distribute across or down with a gap, Tidy rows and columns, Nudge by an amount, Copy and Paste with Position, Size or Both. Nudge has [keyboard shortcuts](#keyboard-shortcuts) |
| More | Align to the selection, the grid area or the largest shape, gap result, even gaps, Paste from (anchor point) |
| Full | Swap two shapes |

Tips:

1. The gap and nudge boxes take formulas, such as `g`, `0.5g` or `gap`, using the grid's values.
2. Distribute keeps the first shape where it is and places the rest after it with the exact gap. Even gaps keeps the outer shapes still and shares the space between them equally.
3. Aligning a single shape to the selection aligns it to the grid area instead.
4. Copy position and size: select a shape and click Copy. The panel shows its position and size until it is closed. Go to another slide, select one or more shapes, choose Position, Size or Both, and click Paste.
5. At More, Paste from chooses which point lines up when the sizes differ. Centre places shapes on the copied shape's centre, and with Size only, keeps each shape's own centre still while it is resized.
6. Shapes turned 90 or 270 degrees are placed by the box you see. Other angles are placed by their frame from before the turn. A pasted size goes by the shape's own sides, so a turned label keeps its length along its text.
7. Tidy turns a rough layout into rows and columns with the gap in Gap between shapes, and never resizes. Columns line up when that keeps the gaps along each row even, as with cards. Photos of different sizes get equal gaps along each row instead. Text on a card moves with the card, a line on its own stays, and pictures pasted in a pile are dealt out in order. The message says when shapes run off the slide.

### Snap

Moves each selected shape's top left corner to the nearest line.

| Level | Shows |
| --- | --- |
| Basic | Guides, Columns or Steps, and Snap |
| More | Resize to the cells it covers, Snap all four edges, Guides from, the template guide report, Read again and Use for grid |

1. Guides: the guides you see on the slide. That covers presentation guides (the ones you can drag on any slide, which a template usually brings with it) and guides in the current slide's layout and master. "Snap all four edges" also moves the right and bottom edges to the nearest guide.
2. Columns: the column and row corners of the grid. "Resize to the cells it covers" also sizes the shape to span whole cells.
3. Steps: every `g` from the grid area's top left. Can snap all four edges. When Snap changes a picture's frame shape, the picture is cropped the way Fit selection does it.
4. With Guides chosen, the More level reports the guides: how many there are, their spacing, any that sit slightly off the pattern, for example "8.34722 in (1 pt right)", and where they were found. Use for grid sets the grid spacing and the grid area's left and top from the guides at full precision. Read again refreshes them after you move, add or remove guides.

Guides from, at the More level, picks Presentation, Template or Both (the default). Presentation guides are read from a read only copy of the open file, so they're never changed, and only the parts of the copy that hold them are fetched. The guides found, presentation and template, are saved with the presentation, so the report shows them when you reopen the panel or the file, and snapping doesn't read the file again. Click Read again after moving guides. Template guides come from the same read, or from a copy of the slide when only Template is chosen, and are saved for each layout. If PowerPoint won't hand over the file, presentation guides can't be checked, and the report says so.

If shapes drift a little further from the guides the further they are across the slide, the step size is slightly off. PowerPoint shows guide positions to two decimal places, so a 30 pt guide grid (0.41667 in) looks like 0.42. Use for grid, or typing `30pt` in Grid spacing, fixes it.

### Size

Sets the width and height of every selected shape, and the place of the selection on the slide, using plain numbers or formulas, and matches sizes.

| Level | Shows |
| --- | --- |
| Basic | Width, Height, Resize |
| More | Live result, X, Y and Move, lock aspect ratio, Resize as one, reference point, Use selection, match size, width or height to largest or smallest |
| Full | Recent formulas |

Hover over the small i in the tool's header, or tab to it, to read how formulas work.

Tips:

1. Press Enter in Width or Height to apply just that one.
2. With Lock aspect ratio on, the other side follows. If both boxes are filled, Resize uses Width.
3. The reference point sets which point stays still: a corner, an edge or the centre. Copies and the size shortcuts use the same point.
4. Match makes every selected shape the size of the largest or smallest one by area, or matches only the width or the height. Lines are matched to each other by length.
5. Recent formulas keeps your last six. Click one to put it back in the boxes.
6. At More, the line under the boxes shows what a formula works out to, the length of a selected line, or the first shape's size when several are selected, in inches and in steps of g, such as `6g x 2.5g`. Sizes that land on whole, half, quarter or eighth steps show exactly, such as `3.375g`, and others with ≈ in front, for example `≈3.33g`.
7. Lines are resized by length, whichever box you type in. Horizontal, vertical and diagonal lines keep their direction.
8. X and Y are where the reference point goes, from the top left corner of the slide. Several shapes move together as one. To put a drawing at the same spot on another slide, click Use selection, select the drawing there and click Move.
9. With Crop pictures to fit on (in Images), a picture whose frame changes shape is cropped to fill it instead of being stretched. PowerPoint add-ins can't crop directly, so the slide is swapped for an identical copy with the new crop. This happens in memory inside the panel and nothing is sent anywhere. Slide comments may not carry over, and Undo takes more than one step. Turn it off to keep pictures in proportion instead.
10. Resize as one scales the whole selection like one drawing, to a typed width or height, and keeps the arrangement. Text, line spacing and text margins scale with it, outlines keep their weight and pictures are never cropped. PowerPoint add-ins can't scale the text in a group, so a selection with text or a group swaps the slide in the same way as cropping. The message names the smallest text when it ends up under 12 pt.

### Copies

Makes spaced copies of the selected shapes in one step, like Illustrator's Transform effect.

| Level | Shows |
| --- | --- |
| Basic | Copies, Move across and down, Make copies |
| More | Rows, Space by, scale, rotate, reference point, copies preview and summary |
| Full | Reflect X and Y |

Tips:

1. Set how many, then Move across and Move down (formulas such as `w+gap`), and optionally Scale, Rotate and Reflect. Each copy is transformed from the one before, so a rotate of 45 with 7 copies makes a ring. Space by Gap measures the move as space between edges. Leave a Move box empty for no movement that way. If a box can't be read, such as `h+` with nothing after the plus, it turns red and the message says what to change.
2. Copies use the same in-memory slide swap as cropping, so they are exact copies of text, formatting, pictures, groups and tables. A copied placeholder becomes an ordinary shape, and tables and charts don't rotate or flip.
3. Rows turns copies into a grid. With 3 copies and 3 rows you get 4 across by 3 down. Move down is the step between rows, and left empty it is the shape's height plus the row gap.
4. The reference point is shared with Size, so changing it in either tool changes both.

### Images

Puts pictures into shapes like a picture placeholder, and moves or resets their crop.

| Level | Shows |
| --- | --- |
| Basic | Paste into shape, Crop position, Reset crop |
| More | Crop pictures to fit (used by Size, Fit selection and Snap), Resolution |

Tips:

1. Select a shape, such as a rounded card, click the paste box and press Ctrl+V. You can also drop a picture on the box or choose a file. The shape becomes a real picture with the same position, size, corners and outline, cropped to fill it without stretching.
2. The whole picture is kept, so PowerPoint's Crop button can pan or zoom it afterwards. Pasting onto a picture swaps its image and keeps its frame.
3. Crop position sets which part of the picture stays in view. With pictures selected, clicking a point moves their crop there. Reset crop shows the whole picture again.
4. The slide is swapped for an identical copy, in memory, to place or crop pictures, so slide comments may not carry over and Undo takes more than one step. Text in a shape is removed when a picture is placed in it.
5. Pictures are placed in their own format. One with far more pixels than its frame can show is made smaller to the Resolution setting (220 ppi, 330 ppi, or Full to keep it as it is), since very large photos make PowerPoint slow to move, crop or recolour. The whole picture is kept, so the crop can still change. For pictures placed before, use Picture Format, Compress Pictures. Swapping a picture removes the old image from the slide, so it doesn't add to the file size.

### Animation

Smooth custom animations that PowerPoint's menus can't make: real easing curves, several effects at once, exact numbers, a stagger across shapes, and presets.

The panel reads top to bottom like an inspector:

1. Entrance, Emphasis or Exit.
2. Search effects, then category chips (All, Simple, Fade and slide, Back, Bounce, Zoom, Roll and spin, Attention, Exits, Mine) and the effects themselves. Custom builds your own.
3. The preview with Play.
4. Folding sections, each with a one-line summary when closed: Effect (the switches and Repeat), Motion (ease and duration), Timing (start, delay, stagger, order, replace) and Presets (save and Capture).
5. Copy, Paste, Repeat and Remove for the selected shapes' animations.
6. Apply to selection, which stays at the bottom of the panel while you scroll.

| Level | Shows |
| --- | --- |
| Basic | Everything above |
| More | Stagger and Order in Timing, and Capture in Presets |

Tips:

1. Eases use GSAP's names and settings: `none`, `power1` to `power4`, `sine`, `expo`, `circ`, `back(overshoot)`, `elastic(amplitude, period)` and `bounce`, each with `.in`, `.out` or `.inOut`. Type one such as `back.out(1.7)` or pick it from the list. The curve is written to the slide as keyframes, so it plays the same as the preview.
2. Starters sit in groups that fold open one at a time: Basics, Fade and slide, Back, Bounce, Zoom, Roll and spin, Attention, Exits, and Your presets. Basics fill the controls, so you can adjust them. The other groups are keyframed effects, such as Bounce in, Rubber band, Heartbeat, Tada or Back out, that move through several steps. Duration, delay, start and stagger still apply to them, and changing an effect or the ease goes back to your own settings. Several are inspired by [Animate.css](https://animate.style) (MIT), rewritten as PowerPoint keyframes.
3. With several shapes selected, the first one uses Start and the rest follow by the stagger, in the order you choose.
4. Emphasis can repeat: a number of times (1 to 99), until the next click, or until the end of the slide. This works for Pulse, Spin, Dim and the Attention effects such as Flash.
5. Copy and paste. Select shapes and click Copy animations to keep their animations as a set, with their order, clicks, with and after, and delays. Select other shapes, on this slide or another, and click Paste animations: the first copied shape's animations go to the first selected shape, and so on, after their own animations. Repeat set adds the selected shapes' animations again, after themselves.
4. Save keeps the settings as a preset in the presentation. Capture keeps the selected shape's own animations, exactly as they are, so you can reuse an animation from any deck you can use.
5. Replace the same kind, on by default, swaps a shape's earlier effect of the same kind for the new one, in its place in the order. Apply an entrance, then an emphasis, then an exit to build all three. Applying another entrance replaces only the entrance. Turn it off to add every effect.
6. PowerPoint add-ins can't add animations directly, so the slide is swapped for an identical copy with the animation, in memory. The result is a normal PowerPoint animation that shows in the Animation Pane and can be retimed there.

### Elements

Prebuilt design elements in your theme colours: a stat card with a value and an up or down arrow, a pointer card with bands joined by small pointers, a big number (with an optional title and unit), an image fade (a picture with your colour fading over it under a headline), a row of stat tiles, a number stack, a callout box, an info grid of items in grey columns or an outlined box, and a progress ring that fills to a value with an optional goal tick.

| Level | Shows |
| --- | --- |
| Basic | Elements, Colour, the text fields for the chosen element, Replace shape or Type a size with Width and Height, Place element |

Tips:

1. Click the picture of the element you want. Its settings appear below.
2. Draw a rectangle where the element should go, select it, and click Place element. The element takes its size and place, and the rectangle is removed.
3. Or choose Type a size and give a width such as `3col`, `2col+gap` or `8g`. Leave Height empty to fit the text. The element goes at the grid area's top left.
4. Colour has the same tabs as Colours: Theme, Template and Yours. Theme colours follow the theme, so a new theme recolours the element. Template colours (your template's extra colours and families) and Yours (colours saved in Colours) are fixed colours. Either way, headers use a darker shade and lighter bands use tints. Fonts are the theme's heading and body fonts.
5. In a Stat card, a value starting with + gets ▲, one starting with - gets ▼, and 0 gets ▶.
6. Elements use as few boxes as possible, with the text inside its band and real bullets. The Stat card and the Big number are PowerPoint tables: their rows grow as you type, and where two bands meet there is one shared line. The Pointer card is a group of three bands and two small pointers, and the Image fade is the picture plus one fade shape that holds the headline.
7. Add-ins can't set bullets or theme tints directly, so the slide is swapped for an identical copy with the element, in memory.
8. Image fade takes a picture you choose, drop or paste, or a picture selected on the slide. Fade from is a compass of the four sides and four corners, where the colour is solid. A corner fades straight across to the opposite corner, whatever the picture's shape. Angle takes any angle instead, with 0 at the top turning clockwise, so 30 is a little right of the top. Solid until and Clear by set where the fade starts and ends, and the headline sits in the solid part. Headline colour Auto picks dark text on a light colour and white on a dark one. A chosen file goes in at full resolution and in its own format, cropped to fill the box. A selected picture keeps its crop, and PowerPoint's Crop still works on it inside the group. A very large picture is made smaller to suit the element, following the Resolution setting in Images.
9. Stat tiles take one row per tile, with a Number and a Label box, and a Number stack one row per entry, with Label, Number and Unit boxes. Enter adds a row, the arrows move it and the cross removes it, and pasting several lines or spreadsheet cells fills a row for each. Info grid items are separated by an empty line: the first line is the bold heading, and a line such as `Since: 2020` gets a bold label. Progress ring takes a Value and an optional Goal as percentages.

### Typography

Font, size, style and case, plus text box margins, autofit and wrap, for the highlighted text or the selected shapes. Every change shows on the slide straight away.

| Level | Shows |
| --- | --- |
| Basic | Margins first (0, g/4, g/2 and g picks, Same on all sides), then Font, Size with minus and plus, Bold, Italic, Underline, text colour, autofit, wrap |
| More | Case (All caps, Small caps, Strike), Read from selection |

Tips:

1. Margins sit at the top. A pick sets all four sides of the selected shapes in one click. An empty margin box shows the selected shape's margin, such as 7.2 now.
2. Font, size, style and case apply straight away, to the highlighted text when there is some, otherwise to all the text in the selected shapes. The buttons light up for styles that are on, and half light when the text is mixed.
3. The font list starts with the theme's heading and body fonts, then fonts used on the slide. Type a name and press Enter, or pick one.
4. Size and the margin boxes take formulas with the grid names in points: `2g` in Size makes text two grid steps tall, and `g/2` in a margin gives half a step. Size also takes `+2` or `*1.5`, worked out from each text's own size. A box that can't be read turns red and says why.
5. The colour button shows the text colour and opens Colours with the target set to Text, keeping Typography pinned beside it.
6. Read from selection copies a shape's margins into the boxes, ready to apply to others.
7. Add-ins can't set line spacing, character spacing or space before and after directly, so Typography leaves them to PowerPoint's Paragraph and Font settings on the Home tab.

### Corners

Sets the corner radius of rounded rectangles in points, so corners match across shapes of different sizes.

| Level | Shows |
| --- | --- |
| Basic | Radius, Round selection |
| Full | Radius presets, Read radius from selection, notes |

Press Enter in the Radius box to round the selection straight away. Square rectangles can't be converted from the panel. Draw them rounded, or use Round in the VBA Slide Tools. Corner changes need PowerPoint API 1.10 or later.

### Select similar

Finds shapes like the one you've selected, on this slide or slide by slide. Its button in the grid is called Similar.

| Level | Shows |
| --- | --- |
| Basic | Match by chips, Select similar on slide |
| More | Previous slide and Next slide with a count of matches |

1. Select an example shape, tick what to match by (Fill colour, Outline, Shape style, Text style, Size, Type), then click Select similar on slide. Every matching shape on that slide is selected.
2. PowerPoint can only select shapes on one slide at a time. Next slide and Previous slide jump to the next slide that has matches and select them there, wrapping round at the end. The status line shows how many matches are on that slide and in the whole presentation.
3. The example is remembered after you click Select similar, so you can keep stepping through slides after the selection changes. Changing the ticks applies to the next step.
4. Size allows half a point of difference. Pictures, tables and groups can only be matched by Type and Size.
5. Masters and layouts are never searched.

### Deck check

Finds what breaks the grid and the theme across the deck, and fixes it.

| Level | Shows |
| --- | --- |
| Basic | All slides or This slide, Find chips, Check deck, the list of findings with Fix and Fix all |

1. Off the grid: a left or top edge more than 0.05 pt from a step of g, counted from the grid area in Grid. Fix moves it to the nearest step, like Snap with Steps, using the box you see for turned shapes and with Measure to the outline.
2. Outlines: shapes, text boxes and placeholders with an outline on. Fix turns it off.
3. Margins: text with a margin other than 0, g/4, g/2 or g. Fix sets each side to the nearest of those.
4. Almost in line: a left, centre or right edge, or a top, middle or bottom, up to 6 pt off a line that at least two neighbours keep, or off a neighbour of the same size. Fix moves the shape, with what sits on it, onto the line.
5. Uneven gaps: three or more shapes in a row or column whose gaps are almost equal. Fix makes the gaps equal by moving as little as it can. A heading lined up with a card moves with it.
6. Both leave alone what looks meant: offsets over 6 pt or half a grid step, repeating gaps such as icon, number, icon, number, overlapping shapes, lines and tilted shapes (where PowerPoint can read the rotation, API 1.10). A group counts as one shape. With Off the grid on as well, shapes on a grid step stay there and Fix all ends with single shapes on the grid. Groups are not checked against the grid.
7. Fonts: text in one font that isn't the theme's heading or body font. Fix sets the body font, or the heading font when the shape's name has Title in it.
8. Click a row to go to its slide and select the shape, or all the shapes of an uneven row. Shapes inside groups are checked where PowerPoint can read them. Masters and layouts are not.

### Styles

Character styles in the spirit of InDesign: save the look of some text once, apply it anywhere, then change it everywhere at once. Styles are saved inside the presentation, so they travel with the file.

| Level | Shows |
| --- | --- |
| Basic | Your styles (click one to apply it), Sample, Update all |
| More | What style the selected text uses, each style's settings, New blank style |

A style can set font, size, colour, bold, italic, underline, strikethrough, caps (normal, all caps, small caps) and position (normal, superscript, subscript). Any setting can be left out with Leave. Every style needs a colour and at least a font or a size.

Fonts and weights:

1. The Font box suggests fonts used in this presentation first, then fonts in your styles, then your installed fonts. Typing any other name works too.
2. Listing installed fonts depends on the browser inside PowerPoint. The first time, it may ask for permission. If it's refused or unavailable, the panel remembers that for about 12 hours and doesn't ask again. Fonts from the presentation still appear.
3. Fonts that already carry a weight in their name, such as Segoe UI Semibold, Arial Black or Roboto Light, automatically get Bold set to Off, because PowerPoint's bold on top would thicken them artificially. You can switch it back on, with a warning.
4. When a style with a weighted font has Bold on Leave, applying it switches bold off on the text, so leftover bold doesn't stack.
5. A style with Bold On but no font gets a warning, because on a light or regular font that gives a fake bold. Pick the font's real bold version instead.

Making and using styles:

1. Select some text and click Sample. The panel fills in the settings from that text. Settings that are mixed in the selection are left out. Name it and click Save style. The sampled text is linked to the new style straight away.
2. To apply a style, select text, or whole text boxes, and click the style.
3. To change a style, click its pencil, edit and save. It shows Edited until you push the change.
4. Click Update all to push edits through the presentation. Nothing changes until you confirm.

Update all checks every normal slide. It never touches slide masters or layouts. For each style it reports:

1. Linked text, which will update. Settings you changed by hand on linked text, such as a different colour or italic, are kept.
2. Lookalikes: text that matches a style's font settings but isn't linked, usually because it was recoloured from the ribbon or written before the style existed. Choose to leave them alone, apply the style and its colour, or apply the style but keep their own colour. Review each one lists them by slide. Click an item to select it on the slide, or give it its own choice.

At the More level, selecting text shows its style. A "+" means it has local changes. You can reset it to the style, unlink it, or relink a lookalike while keeping its colour.

How linking works: add-ins can't attach data to individual characters, so each style's number is hidden in a tiny shift of the text colour, at most 3 out of 255 per channel, which can't be seen. Text boxes using a style also carry a hidden label. This means:

1. A style's exact hex code may differ slightly from the value you typed. #0071E3 might be stored on the text as #0070E1.
2. Recolouring styled text from the ribbon breaks its link. Update all then offers it as a lookalike, so nothing is silently lost.
3. Copying text with Format Painter or the eyedropper copies its style code too.
4. A presentation can hold up to 63 styles.
5. Colours are fixed values, not theme colours.
6. Paragraph settings such as space before and after, line spacing and kerning aren't available to add-ins, so styles cover character settings only.
7. Tables aren't checked by Update all.
8. Update all can be undone with Ctrl+Z, though it may take several presses.

### Shape styles

Named looks for shapes: fill, outline, corners and text box settings, optionally with one of your text styles for the text inside. Saved in the presentation, like text styles.

| Level | Shows |
| --- | --- |
| Basic | Your shape styles (click one to apply it to the selected shapes), Sample, Update all |
| More | What style the selected shape uses, each style's settings, New blank style |

A shape style can set:

| Area | Settings |
| --- | --- |
| Fill | Solid colour or no fill, transparency |
| Outline | Line or no line, colour, weight, dash, line type (single, double, thick and thin, triple), transparency |
| Corners | Radius in points, on rounded rectangles |
| Text box | Left, right, top and bottom margins, vertical alignment, wrap text, autofit |
| Text | One of your text styles, applied to all the text inside |

Any setting can be left out with Leave.

Using it:

1. Select a shape and click Sample. Name the style and click Save style. The sampled shape is linked and gets any changes you made before saving.
2. Select shapes and click a style to apply it, including its text style.
3. Edit a style with its pencil, then click Update all. It only updates shapes. Text styles have their own Update all in the Styles tool.
4. Update all lists linked shapes, which update while keeping settings you changed by hand, and lookalikes: unlinked shapes with the same fill and outline. For lookalikes choose to leave them, apply the style, or apply the style but keep their own fill and outline colours, for the whole group or one by one.
5. At the More level, selecting a shape shows its style, a "+" for local changes, and buttons to reset, unlink or link a lookalike.

Shapes are linked by a hidden label on the shape, so recolouring a shape never breaks its link. If a style's text style changes, Update all applies the new text style to linked shapes' text.

Limits:

1. Gradient, picture and pattern fills can't be set or sampled. Sampling leaves the fill out.
2. Shadows, glow, soft edges, 3D and arrowheads aren't available to add-ins.
3. Lines, pictures, charts and tables aren't included.
4. Only normal slides are changed, never masters or layouts.

### Tables

Inserts tables that are already formatted, or formats the selected table, using named table styles saved in the presentation.

| Level | Shows |
| --- | --- |
| Basic | Column roles for the selected table, Column widths, Row heights, Stack repeats, table styles, Insert table |
| More | Style editor, New style, Update all, the style to insert with, which style the table uses and Unlink |

Column roles. Select a table and each column appears as a chip. Click a chip to cycle its role:

1. Category: stacked labels such as a year or a team, shown once per group. Left aligned.
2. Label: row text that doesn't repeat, such as an item name. Left aligned.
3. Data: numbers. Right aligned, with a thin line on the left of the column.

Column widths. Select a table and each column appears as a chip with its width in g, such as "B 2.5g". Click the columns to change, then type a width and press Enter or Apply. Only the chosen columns change, so the table gets wider or narrower.

1. The width box takes points or formulas: `2g`, `col`, `gap`, `1in` or `36`.
2. Starting with an operator works from each column's own width: `+g` adds a grid step, `-g/2` takes half a step off, `*1.5` makes it half as wide again.
3. Round to g rounds each chosen column to the nearest whole g. Equal shares the chosen columns' total width equally.
4. Widths change straight away, with no slide swap, and Repeat works on another table.

Row heights work the same way, with rows numbered from 1 and heights such as `g`, `g/2` or `+g`. PowerPoint keeps a row tall enough for its text, so a row can stay taller than the height you set, and the panel says which ones did.

The first column starts as a Category. Text columns next to it that repeat or leave blanks are guessed as Category, mostly numeric columns as Data, and the rest as Label. Roles are saved with the table.

The default table style:

1. A 1 pt black rule under the header row and under the table.
2. A 1 pt rule above each new group. A new value in a category column draws the rule from that column to the right edge, so a new year runs the full width and a new sub-group starts at its own column. With only one category column, these group lines are 1/4 pt instead, so only the header, total and bottom rules are heavy. The style editor can switch this off.
3. Total rows, found when the row's first filled cell starts with "Total", get Demi text and a 1 pt rule above, from the Total cell to the right edge.
4. 1/4 pt black lines between rows in label and data columns. Category columns only get a line where a group starts.
5. #F2F2F2 fill on the 2nd, 4th, 6th... columns, body rows only.
6. Fonts: header Avenir Next LT Pro with Bold on, first column Avenir Next LT Pro Demi, body Avenir Next LT Pro, 12 pt black.
7. Padding of 0.05 in (3.6 pt) on every side, except none on the first column's left and the last column's right, so text lines up with the table edges.
8. The header row sits at the bottom of its cells, body rows in the middle, and merged cells at the top.

Every part can be changed in the style editor: each part's font (or a text style from the Styles tool, which wins over the font settings), each line's weight, colour and visibility, the column fill, padding, and the word that marks total rows.

Tips:

1. Insert table adds a table at the grid area set in Grid, at its full width, with header text and roles set (Category, Sub-category, Item, then Value columns).
2. Clicking a style on a table that's already formatted reapplies it, keeping the table's roles. Changing a role reformats a linked table straight away.
3. Stack repeats blanks a category label when it repeats the row above within the same group. It never touches label or data columns or total rows, and PowerPoint's Undo brings the labels back.
4. Spaces, tabs and line breaks at the start and end of cells, common in text pasted from Excel, are trimmed before formatting so wrapping and column widths use the clean text. Only cells that change are rewritten. Turn it off in the style editor, or click Trim spaces for a one-off clean up.
4. Edit a style, then Update all reformats every table on normal slides that uses it.
5. Inserting needs PowerPoint API 1.8. Formatting an existing table needs 1.9. Only the top left cell of a merged area can be formatted.
6. Tables inside content placeholders (made with the table icon in a layout) work the same as other tables.
7. At the More level, a line under the column chips shows what PowerPoint reports about the selection, such as "1 selected shape (Placeholder holding Table), slide 3, 1 table on the slide". It helps when a table isn't being picked up.
8. Paste data: copy cells in Excel and paste them into the box under Insert table. Insert table then builds the table from them, with the first row as the header and column roles worked out from the values. Up to 40 rows and 20 columns.
9. Line up decimals, a style setting that is on by default, pads numbers in data columns to the same number of decimal places (1.5 next to 2.25 becomes 1.50), since add-ins can't set decimal tab stops.

Grid-based sizes. With the grid spacing as g:

1. The table fills the grid area width, rounded down to whole g.
2. Category and data columns are as wide as their longest text needs, rounded up to whole g. Label columns share the rest, also in whole g. With no label column, the spare room goes to the data columns.
3. Every row, header included, is 1g tall. A row whose text wraps grows in steps of 1/4 g.
4. The style editor can switch this off, turn off fitting to text (equal columns instead), or change the minimum row height and the step.

Check lines. Some PowerPoint versions show table lines the opposite way round, so lines that should show are hidden and the other way round. The first time a table is formatted, the panel adds a small test table with cells A and B and asks which one has a thick line under it. The answer is remembered on this computer and the test table is deleted. Run it again from Check lines at the More level after an Office update.


### Charts

Formats the selected bar, line or combo chart with a named chart style saved in the presentation.

| Level | Shows |
| --- | --- |
| Basic | The selected chart, its title and unit line, a role for each series, what to highlight, chart styles |
| More | Style editor, New style |

Series roles. Select a chart and each series appears with three choices:

1. Type: Bar or Line. Changing it moves the series between the chart's bar and line groups, so a bar chart becomes a combo chart.
2. Colour: Accent takes the next colour in the style's accent order. Highlight shows the highlighted category in the highlight colour and the rest muted. Muted and Dark use the style's muted and dark colours.
3. Axis: Left or Right. A right axis is added when a series needs one, and removed when none does.

Highlight picks the category that Highlight series show in the highlight colour: the last category (such as the current year), none, or any category.

Title and unit line. A title such as "Investments" and a unit line such as "(MEUR)" go at the chart's top left as text boxes, in the highlight colour: the title bold at the title size (14 pt), the unit line at the base size (10 pt). They replace the chart's built-in title. The title, unit line, roles and highlight are saved on the chart when it is formatted.

The default style: past years muted in light grey with the current year in accent1, a 2.25 pt line in a darker accent1 with no markers on the right axis, dotted grey gridlines, a solid baseline under bold category labels, no value axis lines or tick marks, `#,##0` on the left axis and `0%` on the right, a 60% gap between bars, thin white edges between stacked segments, Avenir Next LT Pro at 10 pt with 14 pt titles, and a side legend when there is more than one series. The side legend is made of coloured squares (short lines for line series) with the series names, in two columns at the chart's bottom right, beside the plot. Bottom and Top use PowerPoint's own legend instead. Colours are theme colours, so charts follow the theme. A colour box takes a hex value or a theme colour such as `accent1`, with `/50` for a darker shade or `/60/40` for a lighter one.

Tips:

1. PowerPoint's add-in API can't format charts, so formatting rebuilds the slide, like Copies and Animation. The chart's data workbook isn't changed, and Edit Data works as before. Needs PowerPoint API 1.8.
2. Selecting a chart reads it once. Selecting the same chart again reads nothing.
3. The title, unit line and side legend are shapes named after the chart, such as "Chart 1 legend". Formatting again replaces them, so move or resize the chart and format it again to put them back in place.
4. Pie, area, scatter and 3D charts aren't changed.
### Colours

Your template's colours and your own, one click away.

| Level | Shows |
| --- | --- |
| Basic | Fill, Outline or Text switch, Swap, No fill and No outline buttons, outline weights when Outline is on, and three tabs: Theme, Template and Yours |
| More | On the Yours tab, rename, reorder and remove your colours |

Swap trades the fill and outline colours of each selected shape, as in Illustrator. A shape with no outline gets its fill colour as the outline and loses its fill, and the other way round. Gradient, picture and pattern fills are left alone. No fill and No outline turn either side off, and the weight buttons (0.25, 0.5, 1 and 2 pt) turn the outline on at that weight. Repeat last action (Ctrl+Alt+Shift+D) repeats any of them.

The tabs:

1. Theme: the ten theme colours in PowerPoint's order (Background 1, Text 1, Background 2, Text 2, Accent 1 to 6), with the same five rows of tints and shades as PowerPoint's colour menu. Hover a swatch for its name, such as "Accent 1, Lighter 40%".
2. Template: the Custom Colors saved in the template's theme. Single colours sit in one row, and each colour family (a colour with its tints) is a column, the same way the theme tints work. Empty white slots from PowerPoint's 10 column layout are left out. The grids keep their columns at any panel width, so nothing wraps.
3. Yours: your own colours, saved in the presentation. Add one by hex code, the colour picker, or Add from selection, which takes the selected shape's fill or the selected text's colour.

The panel remembers the last tab you used. Tabs for colours the deck doesn't have are hidden.

Notes:

1. Theme and template colours are read only. They belong to the slide master, so the panel never changes them. Template colours are read from a copy of the first slide, which needs PowerPoint API 1.8.
2. Colouring styled text from here keeps it linked to its text style, recording the new colour as a local change. The ribbon's font colour button breaks the link. Shapes keep their shape style link either way.
3. The colour pickers in the Styles and Shape styles editors suggest these colours.

## Opening the panel

Open the panel from Slide Tools Panel at the right of the Home tab, or from Home, Add-ins. Once it has been opened, Ctrl+Alt+Shift+P shows it again. Installs from before 3.11.0 show the Home button as Grid Panel, so run the installer once more to get the new name and the shortcut.

## Keyboard shortcuts

These work while the slide has focus. On a Mac use Cmd+Option+Shift instead of Ctrl+Alt+Shift. They need PowerPoint for Windows 2601 or later, PowerPoint for Mac 16.105.2 or later, or PowerPoint on the web. The list is also in the panel's settings menu.

| Action | Keys |
| --- | --- |
| Nudge left, up, down, right | Ctrl+Alt+Shift+Left, Up, Down, Right |
| Wider, narrower, taller, shorter | Ctrl+Alt+Shift+L, J, I, K |
| Repeat last action | Ctrl+Alt+Shift+D |
| Show the Slide Tools panel | Ctrl+Alt+Shift+P |

Nudge and the size keys step by the Nudge by amount in Position, and sizes change around the reference point in Size. I, J, K and L are laid out like the arrow keys. Repeat covers panel actions only. From the second action, the last five are also buttons at the bottom of the panel (Recent actions), so a run of steps can be repeated on the next slide: select the shapes there and click the buttons from left to right. They keep the order they were first done in, a sixth action drops the one used longest ago, and Clear or closing the panel empties the list. Quick clicks run one after another (`inTurn` in `js/share.js`), and a step that fails, or takes over 30 seconds, stops the ones waiting. The label given to `ST.setRepeat` is the action's identity, so it must name what sets two actions apart. To repeat a copy dragged with the mouse, use PowerPoint's Ctrl+D: duplicate, drag the copy into place, and each further Ctrl+D uses the same offset. Shortcuts were added in 2.25.0 with a change to the install file, so an install from before 2.25.0 needs the installer run once more.

The keys are declared in `shortcuts.json`, which the manifest links with `ExtendedOverrides`, and connected to the tools in `js/shortcuts.js`. Shortcuts need the shared runtime set in the manifest. Keep the two files in step when adding one. When the keys change, raise the `?v=` on the `shortcuts.json` address in the manifest and the manifest `<Version>`, so PowerPoint fetches the new list, and ask users to run the installer again.

## Formulas

Every number box accepts maths, for example `12.5-2*0.42`. Values are in inches unless you add a unit: `30pt`, `1.5cm` or `12mm`. Boxes keep five decimal places, so `30pt` becomes 0.41667. The Size, Copies and Position boxes also understand these names:

| Name | Meaning |
| --- | --- |
| `g` | Grid spacing |
| `col` | Width of the first column |
| `row` | Row height |
| `gap` | Horizontal gap |
| `vgap` | Vertical gap |
| `w` | The shape's current width |
| `h` | The shape's current height |

Examples: `1.5g`, `10g`, `2col+gap`, `*2` (double the current size), `1.4*2`. All sizes are in inches.

Typography's boxes are in points instead, and take the same names in points: with a 30 pt grid, `g` is 30 and `g/2` is 15. Its Size box also takes `+2` and `*1.5`.

## Updating

Changes to the panel itself go live without reinstalling:

1. Changes are made on a branch and opened as a pull request.
2. Merging the pull request into `main` publishes it through GitHub Pages within a minute or two.
3. Close and reopen the panel in PowerPoint.

Only changes to the ribbon button (its name, group or icons), the runtime or `shortcuts.json` links need an updated `slidetools-manifest.xml`. Replace your local copy, raise the `<Version>` number and restart PowerPoint.

Script and style links in `taskpane.html` end in `?v=` plus the version number. Raise that number with each release so PowerPoint doesn't keep old copies.

The panel reads its own version from the `?v=` on `js/update.js`, and its install version from `?install=` on the panel address in the manifest. `version.json` says what's current:

1. Each release sets `"panel"` to the new version, matching the `?v=` numbers.
2. A release that changes the manifest raises `"install"`, the `?install=` number on both panel addresses in the manifest and the manifest `<Version>`, and can say why in `"installNote"`.

The panel checks `version.json` when it opens. When it's out of date, a dot appears on the settings button, and the top of the settings menu offers Update panel (a reload) or Download installer, with What's new taken from this changelog.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| The panel shows an old version | Close PowerPoint, delete the contents of `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`, reopen |
| The panel is blank or shows an error | Check the web address above loads in a browser, then reopen the panel |
| "Error loading add-ins" at launch | It can happen when the network is slow as PowerPoint starts. Restart PowerPoint. If it keeps happening, check the web address above loads in a browser |
| The Slide Tools Panel button is missing | Run `reg query "HKCU\Software\Microsoft\Office\16.0\WEF\Developer"` and check the path is right, then fully restart PowerPoint (end any PowerPoint entries in Task Manager) |
| A slide button says the version is too old | Update Office. Draw, Fit, Snap, Resize, Select similar and Styles need PowerPoint API 1.5. Grouping, caps, strikethrough and superscript in styles, and Update all inside groups need 1.8. Inserting tables needs 1.8. Formatting existing tables needs 1.9. Corners need 1.10 |
| Update all reports something you didn't expect | Click Cancel. Nothing changes until you click Update |

## Project layout

```
taskpane.html            Page shell: top bar, tool buttons, tool stack, script order
slidetools-manifest.xml  Office install file (ribbon button, panel address, shared runtime)
shortcuts.json           Keyboard shortcut keys, linked from the manifest
version.json             The current panel and install versions, read by the panel to offer updates
css/panel.css            All styling, light and dark themes, detail level rules
js/core.js               Shared state, saved settings, formula evaluator, grid maths, PowerPoint helpers, saved lists, deck walk, shared controls
js/panels.js             Panel framework: tool buttons, pins, following the selection, headers, detail levels, folding, drag to reorder, menus
js/tools/snap.js         Snap tool (guides, columns, steps)
js/tools/layout.js       Grid tool (id layout)
js/tools/resize.js       Size tool (id resize: resize, move to X and Y, lines, crop, match size, shared reference point)
js/tools/copies.js       Copies tool
js/animcore.js           Eases (GSAP-style names) and slide timing XML for animations
js/chartcore.js          Chart XML: finds the charts on a slide, reads their series and formats them
js/tools/animate.js      Animation tool (custom effects, stagger, presets, capture)
js/tools/images.js       Images tool (paste into shape, crop position, reset crop)
js/tools/typography.js   Typography tool (spacing, kerning, baseline, margins, autofit)
js/rebuild.js            In-memory slide rebuild used to crop pictures and make copies, plus zip reading and the shared theme cache
js/crop.js               Picture cropping for Size, Grid Fit and Snap
js/picture.js            Reading, resizing and crop maths for pictures, shared by Images and Elements
js/review.js             Update all: scan the slides, review linked items and lookalikes, apply, shared by Text styles and Shape styles
js/styleeditor.js        Style list rows and the style editor frame (name, Cancel, Save, Duplicate, Delete), shared by Text styles, Shape styles, Tables and Charts
js/clone.js              Copy maths and slide edits for Copies
js/shortcuts.js          Keyboard shortcuts: names each action and connects it to the tools
js/update.js             Versions and updates in the settings menu
js/selfcheck.js          Check this PowerPoint in the settings menu: tries the real PowerPoint on a scratch slide
js/tools/corners.js      Corners tool
js/tools/arrange.js      Position tool (id arrange: align, distribute, tidy, nudge, swap, copy and paste position)
js/tools/match.js        Select similar tool (id match)
js/tools/deckcheck.js    Deck check tool (id deckcheck)
js/tools/styles.js       Styles tool (character styles)
js/tools/shapestyles.js  Shape styles tool
js/tools/tables.js       Tables tool (table styles, insert and format)
js/tools/charts.js       Charts tool (chart styles and series roles)
js/tools/colours.js      Colours tool (palette)
assembly.html            The assembly builder window, opened by the Assembly tool
react/                   Source of that window (React, Tailwind, three.js) and its build
js/builder/              That window, built from react/. Do not edit
css/builder.css          Its styling, built from react/. Do not edit
js/app.js                Starts everything and connects to PowerPoint
assets/                  Ribbon icons
install/                 One click installer and uninstaller for Windows
INSTALL.md               Short pointer to the install guide in the manual
```

GitHub Pages serves the files as they are, with no build step. The one part that is built is the assembly builder window: after a change in `react/src`, or to the colours at the top of `css/panel.css`, run `npm ci` once and then `npm run build` in `react/`, and commit `js/builder/` and `css/builder.css` with the change. A check fails when they are out of date.

## Adding a new tool

1. Create `js/tools/yourtool.js` and register the tool:

   ```js
   (function () {
     var ST = window.ST;
     var defaults = { myValue: "1" };
     ST.addDefaults(defaults);

     ST.registerTool({
       id: "yourtool",            // unique, used to save its order and level
       title: "Your tool",
       icon: '<svg viewBox="0 0 18 18">...</svg>',
       levels: [1, 2, 3],         // any of 1 Basic, 2 More, 3 Full
       defaultLevel: 1,
       defaults: defaults,        // what "Reset to defaults" restores
       tip: { what: "One line saying what the tool does.", steps: ["First step.", "Second step."] },
       build: function (body) {
         body.appendChild(ST.html(
           '<label class="field"><span class="label-row">My value' + ST.info("One short sentence about this setting.") + '</span>' +
           '<input type="text" id="myValue"></label>'));
         ST.bindField(ST.$("myValue"), "myValue", { number: true });
       }
     });
   })();
   ```

2. Add a `<script>` line for it in `taskpane.html`, after the other tools and before `js/app.js`.

3. Control what each level shows with attributes on any element:

   | Attribute | Shown at |
   | --- | --- |
   | none | Every level |
   | `data-min="2"` | More and Full |
   | `data-min="3"` | Full only |
   | `data-max="1"` | Basic only |

4. Useful helpers on `window.ST`: `state`, `changed()`, `on("change" | "selection" | "reset" | "layout", fn)`, `selection`, `withSelection(props, task)`, `run(task)`, `toast(message, isBad)`, `supports(version)`, `require(need, action, api)` (checks a PowerPoint feature and says why it is missing), `evaluate(text, vars)`, `fieldNumber(input, fallback, max)`, `ui.seg`, `ui.segHtml` and `ui.onSeg` (segmented buttons), `ui.linkButton(el, label, fn)`, `ui.chips(el, key, options)` (toggle chips saved as a list), `ui.rows(el, key, columns)` (a row editor for a list saved as text, one line per row with cells split by |), `splitRows(text, n)`, `readJson(text, fallback)`, `failText(action, error)`, `color` (hex, RGB, HSL and shades). Check these before writing a helper of your own: a function two tools need belongs in `js/core.js` or a shared module, and a check fails when the same function body is written twice. A tool that another tool calls gives that part a public name, such as `ST.position` or `ST.palette`. `ST._<tool>` handles are for tests only. A list saved in the presentation uses `ST.library({ key, noun, get, set, ..., share })`, which reads and saves it and adds it to Share settings.

5. Add a manual page `manual/<id>.html` named after the tool's `id`, so How to use in the tool's menu opens it. Follow the other tool pages: overview, annotated panel with a reference row (`data-control`) for every control, how it works, recipes, limits, messages and related tools. Link it from `manual.html` and the sidebar on every page.

New tools appear at the end of their group for anyone who already has a saved arrangement. Add its `id` to a group in `GROUPS` in `js/panels.js`.

### Writing panel text

1. No paragraphs in the panel. Any explanation goes behind an i icon (`ST.info(text)`).
2. The header tip (`tip`) is one line saying what the tool does, then up to 3 short steps, about 40 words at most.
3. Inline tips cover one setting each, in one or two short sentences.
4. Visible text is only labels, buttons and live status, such as "3 matches on slide 4". Empty states are one short line saying what to do.
5. Buttons start with a verb. Hover titles are 3 to 8 words. Use the same terms everywhere: grid area, g, category, label, data.

See [CHANGELOG.md](CHANGELOG.md) for the history of changes.
