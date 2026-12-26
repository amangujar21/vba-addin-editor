# VBA Add-in Editor

Edit VBA source inside Excel, PowerPoint and Word files — directly, in place,
without the VBA IDE, and without reinstalling an add-in. Existing XML package
parts (`.xml`, `.rels`, `[Content_Types].xml`) can be edited too.

| | Add-in | Document |
|---|---|---|
| Excel | `.xlam` | `.xlsm` |
| PowerPoint | `.ppam` | `.pptm` |
| Word | `.dotm` (a template loaded as an add-in) | `.docm` |

"Add-in" below means any of these files unless a paragraph says otherwise;
**Workbooks, presentations and Word files** has what is different about them.

VBA Add-in Editor safely patches the VBA project inside the actual installed
add-in file, verifies the edited add-in before replacing anything, keeps a
backup (unless you turn that off), and keeps the same path. If Excel,
PowerPoint or Word has the add-in loaded, Save closes just that add-in there, replaces
the file and loads it again, so new macros and buttons are usable straight
away without restarting Office (see **Saving while Office is open** below).

## What it does

1. You can open and save the add-in while Excel or PowerPoint is running.
   When Office has it loaded, Save reloads it there (below). When Office runs
   without it, Save goes ahead as long as no program holds the file. With
   **Settings → Save While Office Is Open** off, or when Office cannot be asked
   (pywin32 missing, Office not responding), the old rule applies: close the
   program the file belongs to; the others never block saving. If the file is held (by Office, or still shutting down, or
   by another program), the editor first gives a briefly held file
   (antivirus, cloud sync, indexing) a few seconds, and names the program
   holding it when Windows can tell. Otherwise it offers to wait: a bar shows
   it is waiting, and it saves as soon as the file is free (**Cancel
   Auto-Save** stops waiting). Edits made while it waits are reviewed again
   before saving. Keep the window open — do not reload.
   If Office saved the add-in itself in the meantime (an add-in that calls
   `ThisWorkbook.Save`, Ctrl+S in the VBE), Save rebases your edits onto that
   version: changes that do not overlap merge automatically and the save goes
   ahead; overlapping ones open **Compare External Changes** so you choose,
   then Save again. Nothing is overwritten until the merge is resolved.
2. Edit code; add/rename/delete standard modules and ordinary class modules.
   Add, design, copy and delete UserForms (below); an existing UserForm cannot
   be renamed. Host document modules and other designer components stay
   locked for rename/delete. The switch at the top left picks one of four views
   (Ctrl+1–4): **Code** (modules and the procedures of the open module),
   **Ribbon** (the ribbon designer, below), **Forms** (the UserForm designer,
   below) and **XML** (the existing package parts of the
   file, edited as text).
3. **Save** (Ctrl+S) reviews the current draft, verifies the original has not
   changed, builds a verified candidate, and atomically replaces the original,
   keeping the old file as a same-folder backup. The button itself says how
   much is unsaved (**Save 2 changes**, then **Saved**). **Settings → Review
   Changes Before Saving** (also **Always show this** in the review) turns the
   review off; it still appears when there is something to warn about or no
   backup is kept. **Settings → Back Up Automatically on Save** turns that
   backup off (the choice is remembered); **File → Back Up Now** makes one
   whenever you want. **Save a Copy** writes a
   separate file and does not clear the original dirty state.
4. Closing the window with unsaved changes asks Save / Discard / Cancel (once,
   for every tab with changes). Cancel keeps the drafts. A blocked save keeps
   the window open.
5. Reopen Office — the same installed file path now contains the new content.
   Draft recovery is written separately from add-in saves; a crash may lose
   only changes since the last recovery checkpoint. If the original file is
   missing, in-place Save stays disabled and **Save a Copy** writes the
   recovered draft to a new path. If the original changed, compare and resolve
   external changes before saving in place.
6. **Find** (Ctrl+F) and **Replace** (Ctrl+H) open a small box over the
   editor you are in: Enter / F3 for the next match, Shift+Enter / Shift+F3 for the
   previous, Esc to close. **Find in Project** (Ctrl+Shift+F) searches the
   current draft, not disk.
   Replace applies one undoable batch. **Restore Backup** is a verified
   replace with a pre-restore safety copy; it does not run automatically after
   a failed final verification.
7. The window is dark by default; **Settings → Light Theme** switches it, and
   **View → Zoom In / Zoom Out** (Ctrl+= / Ctrl+-, Ctrl+0 to reset) sizes the
   code font. Both are remembered. With no file open the window offers
   **Open file…** and your recently opened files (also under **File → Open
   Recent**). In the module list, **M** marks an edited module, **A** a new
   one and **R** a renamed one; a greyed name cannot be renamed or deleted
   (its code can still be edited; selecting it says why). Right-click a module
   to rename, delete or export it (F2 and Del work too). Under it,
   **Procedures** lists the open module's Subs, Functions (`fn`) and
   properties (`get`/`let`/`set`), follows the cursor, and marks the macros a
   ribbon control runs; **+** adds a new Sub. With the cursor in a macro,
   **Add to ribbon** (or **Show on ribbon**) is at the top right of the code.
   VBA and XML are syntax-coloured.
   In every view, the two arrow buttons beside the list's filter are
   **Expand all** and **Collapse all** (also in the **View** menu); each open
   file keeps what you closed.
   Every command is in the menu at the top left (F10, or Alt with a menu's
   first letter) and in **Search** (Ctrl+K), which also finds modules and
   procedures by name.
8. **File → New File…** (Ctrl+N) makes a new, empty file of any of
   the six types (pick it in the file dialog) and opens it. It starts from the
   blank file Office itself writes (shipped inside pyOpenVBA):
   `ThisWorkbook`, `Sheet1` and an empty `Module1` for Excel, an empty
   `Module1` for PowerPoint, `ThisDocument` and `Module1` for Word. An add-in is
   that same file with its main part typed as an add-in. The form that follows offers a ribbon tab with
   one group for your buttons (**No Ribbon** skips it); the ribbon is an
   unsaved edit until **Save File**. An existing file is never replaced.

## Pasting a macro written elsewhere

Copy the code of a macro (from Notion, a chat, an e-mail) and press **Paste
macro** at the top right (Ctrl+Shift+V, also in the Module menu). It takes the
whole module, not a part of it:

- **A new macro** gets a module of its own and, unless you untick it, a ribbon
  button. A macro without a `(control As IRibbonControl)` callback gets one.
- **A macro the add-in already has** is updated where it is, whatever its module
  is called. The window shows the lines that change; its button stays as it is.
  Differences only in spacing or upper/lower case, which the VBA editor makes on
  its own, do not count. Procedures only the add-in has are listed and can be kept.
- **UserForm code** makes the form (empty: its code adds the controls) or goes
  into the form that has it. A copied page with several code blocks brings the
  macro and its forms in one go.

- **Class modules** are recognised by what only a class can hold (properties,
  `WithEvents`, `Class_Initialize`), by their name in a heading or a `' Class:`
  comment, or by how the macro uses them (`New clsLedger`). Code that says none of
  this could be either: choose **New class module** under *Goes into*.

Before anything changes it says what looks wrong: code that is cut off (refused),
an `If` without `End If`, a procedure, class or form the add-in does not have, a name two
modules share, a helper other modules use that became Private, characters VBA
cannot store, and edits made here since the last paste. It does not compile the
code. The paste is one Undo step and nothing is written until you save.

Comments at the top of the code can fill in the form:

```vba
' Button: Monthly summary
' Group: Reports > Build
' Icon: ChartInsert
' Size: large
' Tip: Totals the ledger by month
' Module: modSummary
```

The button can go into any group, menu or submenu, or into new ones: a longer
path continues with menus (`' Group: Reports > Build > Exports > Month end`), and
*In a new menu* in the window takes the same (`Exports > Month end`). What does not
exist yet is added. The icon is a built-in one by name, or your own picture, pasted
or from a file. `' UserForm: frmOptions` names
the form a block of form code belongs to, `' Class: clsLedger` a class module.

## Several add-ins at once (tabs)

Each add-in you open gets a tab in the top row, as in a browser. Opening
another file adds a tab; opening one that is already open shows its tab (and
re-reads it from disk only when it has no unsaved changes). **Ctrl+Tab** /
**Ctrl+Shift+Tab** (or Ctrl+PgDn / Ctrl+PgUp) switch tabs, **Ctrl+W** (or
Ctrl+F4, or a middle click) closes one, asking first when it has unsaved
changes, and dragging a tab along the strip reorders it. Pointing at a tab
shows the file's folder; right-click offers **Open File Location** and **Copy
Path**. A dot on a tab means unsaved changes. Each tab keeps its own draft, undo history, recovery
checkpoint and place in every view. **File → Save All** (Ctrl+Alt+S) saves
every tab with changes, each through its own review. The tabs open when the
editor closes are reopened next time (**Settings → Reopen Tabs on Start** turns
that off); files that no longer exist are skipped.

## Copying between add-ins

**File → Copy to Another File…** copies from the add-in you are in into
another open tab, or into a file it then opens in a new tab. **File → Copy
from Another File…** does the reverse, from an open tab or from a file that
is only read. The same dialog opens from **Export Macro to Another File…**
(right-click a procedure in the outline, or a button or menu in the Ribbon
view), **Module → Copy Module to Another File…** and the **Ribbon** menu,
with what you clicked already ticked; dragging a procedure, a module or a
ribbon control onto another add-in's tab opens it too. **Export Everything to
Another File…** (File menu, Ribbon menu, or right-click empty space in the
Ribbon view) opens it with the whole add-in ticked.

The dialog fits any screen, from a small laptop at 150 % up. On the left is
what the add-in has, with a **Find** box; on the right, in plain words, what
will happen. **Show details** adds every rename and reference, **More options**
the group name, the name suffix and a second copy.

**Copying again updates the earlier copy.** A button, macro, module, form or
worksheet you copied before is found and brought up to date where it is: no
deleting first, no second copy. It keeps its place on the ribbon, its names,
and anything you added to the copied module. The list says **changed** or **up
to date** beside everything copied before, and a bar on top updates all that
changed with one click. Edits you made to the copied code itself are replaced
by the source's; a worksheet that did not change in the source is left as it
is. To move a copy choose another place for it; for a second copy tick **Add a
second copy** under **More options**. Copies made by older versions are
recognised by their names and code.

Tick any mix of: whole custom tabs, groups, menus, buttons and other
controls (a ticked tab or group brings everything in it), single macros,
whole standard or class modules, and UserForms. Each ticked ribbon control
gets a place in the other add-in: a whole tab becomes a new tab there, a group
goes on one of its tabs, and buttons share one new group unless you choose a
group or menu of theirs. Everything they need comes along and is copied once,
even when several items share it: called procedures, declarations, classes,
UserForms (layout byte for byte) and custom icons (`imageMso` icons simply
stay). The preview shows every addition and rename before anything changes;
the copy lands as one Undo step in the other add-in's tab, unsaved.

Renames follow the **Import Button** rules below, so both add-ins can be
loaded together: every macro that can be run by name (ribbon callbacks, the
macros you ticked, the argument-less public Subs of a ticked module, and
anything run with `Application.Run`, `OnTime`, `OnKey`, `OnAction`) gets the
name suffix; modules, other public names and control ids only when the other
add-in already uses them (custom control ids belong to each add-in, so equal
ids in two loaded add-ins do not clash). A copied tab's label gets the other
add-in's name, `My Tools (Reports)`, so both tabs can be told apart. Controls
in a file without a ribbon need one first (**Ribbon → Create Ribbon**);
macros, modules and UserForms do not.

What else comes along, so the copy works on its own and the two add-ins stay
independent:

- **Worksheet functions** used in a sheet's formulas are copied and renamed
  like macros; the formulas follow the new names.
- **Startup and shutdown code** (`Workbook_Open`/`BeforeClose` and
  `Auto_Open`/`Auto_Close`): the source's `ThisWorkbook` code becomes a class
  module that the other add-in's `ThisWorkbook` runs from its own events
  (an event written on one line, `Sub Workbook_Open(): ...: End Sub`, is
  split so the call goes inside it).
- **The ribbon's `onLoad`**: when the source ribbon's `onLoad` is copied
  (Export Everything copies it), the other add-in's ribbon runs the copy:
  it becomes its `onLoad`, or its own `onLoad` calls it. When a button is
  copied without it and the `onLoad` sets state the button's code uses, the
  preview says so.
- **Shared state**: registry settings (`SaveSetting`/`GetSetting` app names),
  toolbars and control tags get names of their own. A keyboard shortcut
  (`OnKey`) both add-ins set is reported: with both loaded, the one loaded
  last gets it.
- **Library references** (Tools → References) the source has and the other
  add-in lacks are added, declared as the source declares them, including
  another host's object library (an Excel add-in that drives PowerPoint keeps
  its PowerPoint reference). A reference to another VBA project or a control
  library cannot be added that way; it is reported.
- **Worksheets and defined names** (Excel): code that reads its own add-in's
  sheets (`Sheet1.Range(...)`, `ThisWorkbook.Worksheets("Rates")`,
  `ThisWorkbook.Names("TaxRate")`) brings those sheets, with their cell
  values, formulas, formats and sheet code, their pictures, shapes, charts,
  notes and tables, and the sheets and names their formulas use. So do
  templates whose names stand in cells of a sheet the code reads (an index of
  templates), start with a text the code has (`"TPL_" & id`) or are reached
  through a variable (`Set wb = ThisWorkbook`). A sheet that comes along is
  marked in the list; untick it to leave it out. Defined names come along even when no sheet does (a constant
  like `TaxRate = 0.25`). A sheet whose name the other add-in already has is copied as
  `Rates (Source)` with a code name of its own, and the code follows. Copied
  sheets come after the other add-in's own, so a sheet picked by its place,
  `ThisWorkbook.Worksheets(1)`, is named instead: `Worksheets("Data")`; a
  place worked out as the code runs, a count or a loop over the sheets is
  reported. Between a workbook on the 1904 date system and one on the 1900
  system, date-formatted cells move by 1462 days so they show the same date. Formulas
  that read other workbooks keep their values only, threaded comments become
  notes, and form controls, ActiveX controls, slicers and pivot tables on a
  sheet are not copied (the preview says so). The dialog
  lists every worksheet and the defined names; **Export Everything** ticks
  the ones in use. A copied sheet's code module goes with its sheet: it cannot
  be renamed or deleted on its own before the save.

## UserForms

The **UserForms** view (Ctrl+3) is a form designer. On the left are the
add-in's forms and their controls. In the middle the selected form is drawn to
scale. On the right are the properties of the selected control (or the form).

- **Select** a control in the drawing or the list. **Drag** it to move it, and
  drag the small square at its corner (or the form's) to resize it. The arrow
  keys nudge it by a point, and Delete removes it.
- **Properties:** Name, Caption, Left, Top, Width, Height, Tip text, Font, size
  and Bold for a control; Caption, Width and Height for the form. Renaming a
  control also renames it in the form's code, event procedures included
  (`cmdOK_Click` → `cmdGo_Click`). Below them is every property the file stores
  for the control.
- **Add control** adds a Label, TextBox, ComboBox, ListBox, CheckBox,
  OptionButton, ToggleButton, Frame, CommandButton, TabStrip, MultiPage,
  ScrollBar, SpinButton or Image. It goes into the selected Frame or MultiPage
  page, or onto the form, and is named as the VBA editor names it
  (`CommandButton1`). A MultiPage or TabStrip keeps the size it was made at.
- **Double-click** a control to open its event procedure in the Code view. It
  is added if missing: `Click` for buttons, `Change` for text boxes, and so on.
  **View code** opens the form's code.
- **+** (or **Module → Add UserForm…**) adds an empty form.

**Copy a UserForm from another add-in** (**Import…** in the view, or **Module
→ Import UserForm from Another File…**). Pick a file
and one of its forms. The form is copied without going through `.frm`/`.frx`
files: its designer storage inside `vbaProject.bin` is copied byte for byte.
Every control, property, font and picture arrives exactly as Office wrote it.
Exporting and re-importing in the VBA editor is where `.frx` problems come
from, and nothing is re-encoded here. The copy also:

- gets new class ids (`VB_Base`), so it can sit beside its original;
- brings the code it calls, as **Import Button** does: procedures, classes and
  other forms from the other add-in. Code this file already has is reused, and
  a name that clashes is renamed with a suffix;
- gets the Microsoft Forms 2.0 reference when the file has no form yet.

Forms can be copied between Excel and PowerPoint files. A form whose code uses
Excel objects will not run in PowerPoint, and the import summary says so. A
ribbon button imported with **Import Button** now brings the forms its macro
shows.

Every designer edit is one Undo step, and nothing is written until **Save
File**. The save review lists each new or changed layout as a readable control
list, with a diff. Saving checks that every form in the saved file holds
exactly the layout the editor meant to write, and that every other form is
byte-identical.

## Ribbon buttons ↔ macros

**Ribbon → Create Ribbon…** gives a file that has no ribbon XML a first one:
a custom tab with one empty group, in a new `customUI/customUI14.xml` linked
from `_rels/.rels` (one Undo removes it again; nothing is written until Save
File). **Add Ribbon Button**, **Add Ribbon Menu** and **Import Button** offer
the same when the file has no ribbon yet. Files with an OPC package signature,
or whose `_rels/.rels` already links a ribbon part that is missing, are
refused with the reason.

For files with ribbon XML (`customUI/customUI.xml` or `customUI14.xml`):

- **Ribbon view** (Ctrl+2, or **Ribbon → Design Ribbon**) edits the ribbon as
  a form instead of XML. On the left is the ribbon as a tree (tab › group ›
  menu › button) with a filter and a health line ("2 callbacks need a macro";
  click it to show only the problems). On the right: a drawing of the tab, a
  form for the selected control (Label, Macro, Icon, Size, Screentip,
  Supertip, Id and its other callbacks), and the code of the macro it runs
  (F12 or double-click opens it in the Code view).
  - **+** or **Ins** adds a button at the selection and puts the cursor in
    Label; its id follows the label until you give it one. The + menu also
    adds a menu, group or separator.
  - Clicking a menu (or split button) in the drawing drops down its list,
    as Office does: each row shows the macro it runs (⚠ when it is
    missing). A click on a row or button only selects it; a **double click**
    opens its macro in the Code view (a row with no macro asks for one). A
    submenu opens beside its row. Hover the line
    between two rows for **+ Macro**, **+ Submenu** and **+ Separator**
    there; the same buttons at the bottom add at the end. **+ Macro** opens a
    list of your Subs to filter; a name that is not a Sub yet becomes a new
    empty callback Sub (in the module the menu's other macros use) that you
    can click to write. A new submenu is named in place. Right-click a row to
    change its macro, rename, insert above/below, move or delete it. Esc or a
    click elsewhere closes the list.
  - The faint **+** after a custom group's name in the drawing adds a button
    for a macro, a menu or a separator at the end of that group.
  - Typing a macro name that exists links it; a plain `Sub X()` gets its
    `XCallback(control As IRibbonControl)` wrapper. A name that does not
    exist shows **Create Sub**.
  - In the tree: **Alt+Up/Down** moves, **Del** deletes (asks first when a
    group or menu still holds controls), **F2** renames, drag and drop moves
    before, after or into another control (only where the ribbon schema
    allows it). Select several controls to delete them or group them into a
    menu.
  - **Delete with Its Code…** (right-click a button, menu, group or tab, or
    **Ribbon → Delete Control with Its Code…**) deletes the control together
    with the VBA behind it. A dialog lists the code its callbacks reach,
    directly or through a chain of calls: whole standard modules, class
    modules and UserForms, plus the worksheets that code uses. Worksheets are
    only listed, never deleted. Tick what to delete. Anything that something
    else still uses starts unticked and is marked ⚠, with the path that uses
    it: another ribbon control (`Other button → Report.Run → Helpers.Format`),
    the ribbon's onLoad, startup and event code (Auto_Open, ThisWorkbook,
    sheet modules), or a function used in a worksheet formula. A module that
    code you are keeping still calls is marked ⚠ too, because that code would
    stop compiling. When a module stays because something else uses it (for
    example the module of ribbon callbacks that also holds the onLoad), the
    procedures in it that only the deleted controls use are listed under it.
    They start ticked and are removed on their own. The details pane names
    what else a module holds, since a deleted module takes all of it. Delete
    asks before going ahead when something ticked is still needed elsewhere.
    Icons only the deleted controls showed go too. Document modules
    (ThisWorkbook, sheets) are never offered, and locked modules show 🔒.
    It is one Undo step, and nothing is written until Save File.
  - Every change is an ordinary text edit of the ribbon XML: one Undo step
    each, untouched XML stays byte-identical, and **Edit XML** shows the
    control in the Package XML view. A ribbon part shown there has a
    **Design view** button that goes back to the same control.
  - Results of ribbon commands (add button or menu, icons, import, F12 from
    the code) appear in whichever ribbon view, designer or XML, you used last.
  - The Ribbon menu commands below that work on "the control under the
    cursor" (move, group into menu, icons, Go to Macro) use the designer's
    selection while the Ribbon view is showing.
  - **Drag** a button, menu, submenu, separator, group or tab to move it: in the
    drawing, in the lists and between them. A line shows where it lands, a box
    that it goes into a menu. Rest on a menu, submenu or tab for half a second
    to open it; drop on a group's name to add at its end; Esc cancels. Each
    move is one undo step. Dropping on another add-in's file tab copies it there.
  - Icons are the ones Office shows: built-in (`imageMso`) and custom pictures
    in the drawing, the lists, the tree and the icon box. A control without an
    icon shows none, as in Office; a neutral square stands for one that a macro
    supplies (`getImage`). Office gives out its icons only from inside, so the
    first time a ribbon uses new ones the editor starts a hidden Excel of its
    own for about ten seconds and keeps them in
    `%LOCALAPPDATA%\VBAAddinEditor\office-icons`. It needs Excel installed
    (also for PowerPoint add-ins) and never touches the Excel you work in.
- **Go to Macro** — in the Package XML view, Ctrl+click (or right-click, or F12) any
  `onAction="…"` or other callback attribute to jump to that Sub. If it does
  not exist, you are offered a stub with the right callback signature,
  placed in the module that already holds most of your ribbon callbacks.
- **Add Ribbon Button for This Macro** — right-click inside a Sub in the VBA
  code tab. Pick the label, group or menu, icon and size. The id is generated
  and unique, the XML is inserted with matching indentation, and a small
  `…Callback(control As IRibbonControl)` wrapper is added when the Sub has
  no ribbon argument. One Undo reverts both.
- **Add Ribbon Menu** — Ribbon menu, or right-click in the ribbon XML. Pick
  the label, the group or menu to put it in (the one under the cursor is
  preselected), icon and sizes, and optionally tick the macros to add as its
  buttons. The `<menu>` block is inserted with matching indentation and
  unique ids; more buttons can be added to it later with Add Ribbon Button.
- **Move Up / Move Down** — put the cursor on a button, menu, group or tab in
  the ribbon XML and press **Alt+Up** / **Alt+Down**, click ▲ / ▼ above the
  part list, or right-click. The control swaps places with its neighbour;
  comments between them stay put. Elements whose order Office fixes (the
  dialog box launcher, the parts of a split button, items before buttons in a
  gallery) are not moved.
- **Group Selected into Menu** — select one or more buttons in the ribbon XML,
  right-click and pick a label and icon. They are wrapped in a new `<menu>`
  with matching indentation; their `size` attribute is removed, since buttons
  in a menu have none.
- **Custom icons** — in the browser, right-click a picture and choose **Copy
  image**; then put the cursor on a button (or menu, group…) in the ribbon XML,
  right-click and choose **Set Icon from Clipboard** (or **Set Icon from
  File…**). The **Add Ribbon Button** and **Group into Menu** forms have the
  same **Paste Image** / **Browse…** buttons with a preview. The picture is
  trimmed, centred on a transparent square and resized to a 32×32 PNG (a few
  KB, so the add-in loads as fast as with a built-in icon), stored as
  `customUI/images/<id>.png`, linked from the ribbon's relationships part
  (created if missing) and given the `image="rId…"` attribute in place of
  `imageMso`. `[Content_Types].xml` gets a `png` entry when it lacks one. One
  Undo reverts all of it. Replacing a saved icon removes the old image unless
  another control still shows it; **Ribbon → Remove Unused Icons** removes
  images no control shows. Icons saved by 0.6.0 show blank in Office (wrong
  relationship type); opening such a file offers to repair them, as does
  **Ribbon → Repair Custom Icons**. Mind the picture's licence when you share
  the add-in.
- **Import Button from Another File** — **Ribbon → Import Button from
  Another File…**, then pick another file. It is only
  read (it may stay loaded in Office). Choose one of its buttons (or toggles,
  menus, whole groups…), and choose where it goes in this file: a group,
  menu or tab of yours, or a new group on one of your tabs. The preview lists
  everything that will be added and renamed. Imported along with the control:
  - every procedure its callbacks call, followed through the whole call
    chain. That includes constants, module variables, `Declare` statements
    (with their `#If VBA7` blocks), Types and Enums, and macros run by name
    (`Application.Run`, `OnTime`, `OnKey`, `OnAction`). Each source module
    becomes one new module here, keeping its `Option` lines, and Private
    names keep their meaning. Class modules it uses are copied whole, with
    their attributes;
  - its icon, if it has a custom one.

  So that it works with both add-ins loaded at once, the button's macros (and
  macros run by name) always get a new name: the **name suffix**, `_<this
  file's name>` by default. Any other module, procedure, variable or control
  id that this file already uses is renamed with the same suffix. Every
  reference follows the renames: calls, `Module.Proc`, control ids in strings
  (`InvalidateControl "btnX"`), and `"'Other.xlam'!Proc"` strings, which then
  name this file. Code this file already has, character for character, is
  reused rather than copied again, but only when everything it uses (the
  constants, procedures and classes it calls) is the same here too, and it
  keeps no state of its own. If the code keeps the ribbon in an
  `IRibbonUI` variable that no copied `onLoad` sets, a small `RibbonLoaded…`
  Sub that sets it is added and called from this ribbon's `onLoad` (or
  becomes the `onLoad`). Attributes
  that are not valid in the new place are dropped: `size` outside a group,
  `description` outside a menu, and `insertAfter…`/`insertBefore…`. One Undo
  reverts it all; nothing is written until Save File.

  A UserForm the code uses is copied with it, layout included (see
  UserForms above). The summary lists what to check
  afterwards: references this file lacks (Tools → References), sheets of the
  other add-in the code reads, and a cross-host import (Excel ↔ PowerPoint).
- **Show Ribbon Buttons Using This Macro** — F12 or right-click in the VBA code tab.
- **Ribbon → Ribbon Buttons…** lists every callback with its module and
  status; **Check Ribbon Callbacks** and **Validate XML** report callbacks
  that point to missing, ambiguous or class-module procedures, and duplicate
  control ids. Save warns (never blocks) only about problems your edits
  introduced.

## Safety model

- **Backups are automatic unless you switch them off.** By default every
  in-place save keeps the replaced file as a same-folder backup. With
  **Back Up Automatically on Save** off, a save leaves no backup file; use
  **Back Up Now** before risky edits.
- **Candidate verification.** The edited copy is fully parsed and validated
  (VBA structure, ZIP entry set, non-VBA payload byte-equality, module set and
  bodies) *before* the original is touched. Any failure leaves the original
  untouched.
- **Atomic commit.** The verified candidate is written beside the original and
  moved over it. When the original carries security settings, attributes or
  alternate data streams the new file would not have, Windows `ReplaceFileW`
  does the move so they are kept.
- **No change means no write.** Saving without edits never rewrites the file.
- **All files open and stay editable.** Password-protection detection was
  removed after it produced false positives on legitimate files; an
  authentication layer will be added in a future version.
- **Strict encoding.** Characters that cannot be stored in the project's code
  page block the save instead of being silently replaced.
- **XML edits stay inside their package.** Only the exact XML parts you edited
  may differ; every other payload is verified byte-identical. An XML-only save
  never touches `vbaProject.bin`. The only members a save may add are the ones
  the draft adds (a first ribbon part, ribbon icons, made or imported with a
  button, and their relationships part); each must hold
  exactly the draft's bytes, and none may already exist. The only members a
  save may remove are images no ribbon control shows any more; nothing else is
  ever removed.
- **Digitally signed projects** require explicit confirmation; saving removes
  the (now invalid) VBA signature. Files with an **OPC package digital
  signature** block XML editing entirely.
- The tool never executes VBA, never changes Trust Center settings, never
  installs/uninstalls add-ins, and makes no network calls.

## Speed and antivirus

Windows Defender scans a macro package the first time it is opened for reading
after it was written, and for a large VBA project that takes seconds. The
editor therefore keeps the package in memory, builds and verifies the edited
file there, writes it once and never reads it back while you wait.

The scan itself cannot be skipped, so the editor starts it as soon as a save
(or Save a Copy) returns: it opens the saved file on a background thread and
the status bar shows **Antivirus scanning *name*…**, then ***name* ready for
Office** when the scan is done. Start Excel or PowerPoint after that and it
loads the add-in without waiting. If you start Office sooner, it waits for the
scan. If you save again while a scan is still running, that save waits for it
to finish first.

The same scan runs if you open an add-in that nothing has read since it was
last written.

Decoded module source is cached under
`%LOCALAPPDATA%\VBAAddinEditor\source-cache` so reopening an add-in does not
decompress modules that have not changed. The folder can be deleted at any time.

## Limitations (honest scope)

- The tool validates structure, not VBA compilation. A syntax error you type
  will surface when Office runs the macro. Use a backup to roll back.
- **XML editing** covers existing parts. The only parts the editor adds are
  a first ribbon part (`customUI/customUI14.xml`, for a file without one),
  ribbon icons (made, or imported with a button) and the relationships part
  that links them, and the only parts
  it removes are icon images nothing shows; it never renames package parts.
  No schema validation against the full OOXML schemas (syntax and
  package integrity are validated; PowerPoint remains the final format
  validator), no re-signing, and no editing of binary parts such as
  `vbaProject.bin`, images, or ActiveX `.bin`.
- Existing document/designer modules (`ThisWorkbook`, `Sheet1`, UserForm
  code-behind) can be viewed and their body edited, but renaming/deleting them
  is disabled. Ordinary class modules are classified from the VBA PROJECT
  stream plus dir records and can be deleted or renamed when that metadata
  agrees. Unknown or conflicting components stay locked.
- A UserForm can be deleted when the PROJECT stream declares it (`BaseClass`),
  the dir record agrees, and its designer storage holds a form. Deleting
  removes the code, the layout storage and every declaration; verification
  confirms nothing is left behind and that every other form's layout is
  byte-identical. Renaming an existing UserForm stays disabled (the layout
  storage would be orphaned); a form added in this session can be renamed
  until it is saved. A deleted form's name cannot be reused until the deletion
  is saved. Folder import never deletes a UserForm.
- **Import Button** and **Copy to Another File** follow calls lexically (no VBA compiler): a macro whose
  name is only built at run time (`Application.Run "Do" & n`) is not found,
  and library references are reported but not added. Sheets, names and other
  workbook content of the other add-in are never copied.
- UserForm layouts are edited through pyOpenVBA's form writer, which covers
  the properties the designer shows (and Microsoft Forms' own controls; an
  ActiveX control from another library is kept as it is but cannot be edited).
  An edited form drops the `TypeInfoVer` line from its designer header. Excel
  refuses an edited form that keeps it ("The ActiveX Designer's Type
  Information does not match what was saved"); without it, VBA rebuilds the
  form's type information on load, as it does for a new form.
  `.frm`/`.frx` files are not read or written: forms are copied add-in to
  add-in instead. `.bas`/`.cls` import/export is unchanged.
- A VBA signature is detected both inside `vbaProject.bin` and in the package
  parts beside it (where Office stores it). After you confirm, a save that
  changes VBA removes the stale signature parts, their relationships and
  content-type overrides as Office does; verification allows exactly those
  package edits.
- A loaded add-in is never patched in memory: Save closes it in Office,
  replaces the file, and loads it again (**Saving while Office is open**).
  The tool does not otherwise manage add-in registration or change file
  locations — the edited file keeps the same path, so existing registration
  stays valid.

## Saving while Office is open

Office keeps a loaded add-in's file locked, and builds an add-in's ribbon only
when it loads it. So when you save an add-in that Excel or PowerPoint has
loaded (**Settings → Save While Office Is Open (Reload the File)**, on by
default), the editor:

1. builds and verifies the edited file while the add-in stays loaded;
2. closes only that add-in in Office. Your workbooks, presentations and other
   add-ins stay open. Excel runs the add-in's `Auto_Close` and
   `Workbook_BeforeClose`; PowerPoint its `Auto_Close`;
3. replaces the file exactly as a normal save does (same checks, backup and
   verification);
4. loads the add-in again from the same path: Excel runs `Workbook_Open` and
   `Auto_Open`, as at startup; PowerPoint restores the add-in's
   registration and auto-load flags.

Office is unloaded only for the commit itself, under a second for a small
add-in. If the save fails, the old file is loaded again. Switch to Office
afterwards: it rebuilds the add-in's ribbon when its window becomes active,
so new tabs, groups and buttons appear then. Quick Access Toolbar entries for
the add-in's buttons come back as long as their control ids are unchanged.

**Updating in place (Excel).** A save changes the add-in Excel has loaded,
without closing it: macros, modules, classes and UserForms added, edited,
renamed or deleted, library references, and anything on the ribbon (controls
added, changed, moved or removed, custom icons, callbacks). It takes about half
a second or less, and the tab you are on stays selected. PowerPoint reloads the
add-in, which takes it a fraction of a second.

For this Excel has to load the add-in once in a special way. The editor does
that when you open the file, in the background (three to five seconds for a
large add-in); for an add-in that runs code when it loads, only at a pause
after your first edit. The file is not changed by it. It waits while you are in
Excel, a form or dialog is open there, Excel is busy, or Excel holds unsaved
changes to the add-in; if you save before it could, the save does it and takes
that much longer.

- It needs **Trust access to the VBA project object model** (Excel: File →
  Options → Trust Center → Macro Settings) and an unlocked, unsigned project.
- Changed code clears the add-in's variables, as a reload does. Code that runs
  when it closes and loads (`Auto_Close`, `Workbook_BeforeClose`,
  `Workbook_Open`, `Auto_Open`, the ribbon's `onLoad`) runs again then.
- Until Excel restarts or the add-in is reloaded plainly, Excel has it open
  read-only: code changed in Excel's own VBA editor cannot be saved to the file
  from there. Edit in this editor. Its ribbon comes from a small helper add-in
  (`vbaae-live-….xlam`, never saved in your folders) for as long.
- Worksheets that came with a copy show at once too: Excel copies them from a
  file opened for a moment, which takes it a second or two. A sheet with
  controls on it, or a workbook with a protected structure, needs a reload.
- These still reload the add-in: other edits to package
  XML than the ribbon and sheets, an add-in whose code saves its own file, and hidden
  `Attribute` lines in a sheet's or the workbook's module.
- Buttons and macros pinned to Excel's Quick Access Toolbar keep working. A
  pinned button you change yourself looks and acts as before on the toolbar
  until your next pause in editing, and one with `get…` callbacks is not
  refreshed there by `Invalidate`. Pin new buttons after restarting Excel:
  until then Excel ties the pin to the helper add-in, and it is lost.
- With a huge workbook open, saves are about as quick as without it. Excel checks
  the formulas on screen for errors after an add-in is loaded, you scroll or a
  cell changes, and answers other programs slowly meanwhile (17 s with a screen
  of `SUMIFS` over a million rows). The editor holds that check off while it
  updates the add-in: Excel ignores the keyboard and mouse for that moment.
  Your error checking options are not changed.
- The editor remembers which add-ins Excel already has ready, so closing and
  opening the editor again needs no new load while Excel stays open.
- If the add-in calls `ActivateTab`, Excel may go to Home after a ribbon change.

- If Office holds unsaved changes to the add-in (edits in its VBA editor),
  Save asks first: reloading discards them. After a reload the editor marks
  the add-in saved in Office (loading it recompiles its VBA, which Office
  counts as a change), and when Office lets it inspect the VBA project
  (Trust access to the VBA project object model) it asks only when the code
  itself was edited there.
- If Office is busy (a cell being edited, a dialog open), Save says so and
  writes nothing; finish in Office and save again.
- If Office cannot load the saved file again, the save still stands and the
  editor says so; load it from Office's Add-ins dialog or restart Office.
- Excel is found by the file's path (it registers every open workbook), so
  several Excel instances are fine. PowerPoint runs one instance. A `.pptm`
  presentation is closed and reopened in a new window.
- This uses COM through pywin32 (bundled in the release executable), and
  only on Save. Everything else in the editor stays offline and Office-free.

## Workbooks, presentations and Word files

- **A file without macros.** Office puts no VBA project into a `.xlsm`, `.docm`
  and so on until its first macro. Opening one offers to add an empty `Module1`;
  that changes the file at once (with a backup, unless that is off).
- **What you have not saved in Office is kept.** When the open workbook,
  presentation or document has unsaved changes, Save asks: **Yes** has Office
  save them first and puts your edits on top, **No** discards them, **Cancel**
  does nothing. What only Office changed (a new sheet, slide, module) needs no
  decision; you are asked only where both sides changed the same thing.
- **You stay where you were.** Office closes the file and opens it again: the
  sheet, selection and scroll position, the slide or the place of the cursor
  come back. The file's own Undo list in Office does not.
- A presentation that is being shown as a slide show is not saved; end the show.
- A file opened **from OneDrive or SharePoint** in Office is saved there, not on
  your disk: close it in Office first.
- **Excel**: a `.xlsm` is always closed and reopened; updating in place is for
  `.xlam` only.
- **Word add-ins** (`.dotm`): Save unticks the add-in under Templates and
  Add-ins, replaces the file and ticks it again. Documents based on the template
  are given Normal for that moment and stay open and unsaved as they are.
  `Normal.dotm` itself cannot be saved while Word runs.
- **Office Tab**: this third-party add-in sometimes crashes Word when a document
  is closed and opened again by another program, which is what saving an open
  `.docm` does. If it is running and other documents have unsaved changes, Save
  names them and asks before it touches Word. The saved file is not affected.
- **Word's Auto macros**: Word does not run `AutoOpen`, `AutoClose`, `AutoExec`
  and `AutoExit` for another program, so the editor runs them. If another loaded
  template has a macro of the same module and name, Word cannot tell them apart:
  it is not run, and the editor says so.
- **Copying between programs**: startup code goes along where both programs run
  it by itself (`ThisDocument` events between Word files, `ThisWorkbook` events
  between Excel files). Otherwise you are told that it will not run.
- **Deleting code**: macros run by the document itself count as used: buttons
  and shapes on a sheet, actions on a slide, Word's `MACROBUTTON` fields and
  keyboard shortcuts, and Word macros that replace a command (`FileSave`).

## Development

```powershell
pip install -e .[dev]
scripts/test.ps1          # pytest
scripts/build.ps1         # development onedir package (not a qualified release)
scripts/build.ps1 -Onefile   # development onefile package
scripts/build.ps1 -Release   # strict gate: tests, lint, fixtures, onedir+onefile
```

Headless verification (also runs inside the packaged exe):

```text
VBAAddinEditor.exe --self-test path\to\addin.xlam
VBAAddinEditor.exe --self-roundtrip path\to\addin.ppam
VBAAddinEditor.exe --self-roundtrip path\to\RealPresentation.pptm
VBAAddinEditor.exe --version-json
```

### Release gating

Parser tests use a synthetic add-in built from pyOpenVBA's Excel-authored
template. The release promise (Office opens the edited add-in with no repair
dialog and runs the updated macro from the same installed path) requires the
live Office qualification run (`pytest tests -m live`) against authentic
Office-authored fixtures placed in `tests/fixtures/` (`xlam/RealAddin.xlam`,
`ppam/RealAddin.ppam`, `pptm/RealPresentation.pptm`; the PPAM/PPTM need a
`customUI` part containing `VBAAE_XML_ORIGINAL`). The automated live cycle
edits that XML marker and VBA code in one save; a human then verifies Excel or
PowerPoint opens the saved file with **no repair dialog** and runs the macro.

Saving while Office is open has a live gate too:
`tests/integration/test_live_reload_office.py` (with `VBAAE_LIVE_OFFICE=1`)
loads a copy of the Excel and PowerPoint fixtures in a visible Office, then,
through the editor window, adds a module and a ribbon tab with a button and
saves while the add-in stays loaded. It asks Office to run the new macro, and
finds the new button on Office's ribbon by its label with UI Automation
(`scripts/ribbon_click.ps1`) and clicks it, which runs its macro. A second
round adds another macro and button the same way.

`tests/integration/test_live_file_types.py` does the same for `.xlsm`, `.pptm`,
`.docm` and `.dotm`, with unsaved work in Office, files Office saved without a
macro, and new files of every type. Word needs no access to its VBA project.

UserForms have their own live gate. `python scripts/make_office_fixtures.py`
has Excel and PowerPoint author the fixtures (Excel needs "Trust access to the
VBA project object model"; PowerPoint does not). Among them is
`xlam/FormSource.xlam`: a form with a frame, a MultiPage, pictures, and code
that calls another module. `tests/integration/test_live_userforms.py` copies
that form into Office-authored `.xlam`, `.ppam` and `.pptm` files, edits its
layout, and builds a form with one control of each kind. All of it is saved
through the real pipeline. With `VBAAE_LIVE_OFFICE=1`, each saved file is then
loaded in real Excel or PowerPoint by `scripts/office_check.py`. That script
loads every form, which compiles its code and runs its `Initialize`, and
checks what Office reports for each control: type, position, size, caption,
tip, font, picture and value. The scripts refuse to run while PowerPoint is
open, because it runs a single instance they would quit.

### Dependency pin

- `pyopenvba==6.6.0` (MIT) — see `THIRD_PARTY_NOTICES.md`.
- `pillow>=10.1,<13` (HPND) for custom ribbon icons; loaded only when an icon
  is used. The packaged build leaves out its font, colour-management, WebP
  and Tk modules.
- Python 3.10+; build with one pinned Python minor version.
