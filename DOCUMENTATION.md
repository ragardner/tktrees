# TKTREES DOCUMENTATION

TkTrees is an app for managing hierarchy data.

To start the app, use Python 3.9 or newer to run the file named "TKTREES.pyw". tkinter (which usually comes with Python installations on Windows) is required.

After starting the app or opening a file, a treeview shows the items (IDs) on the left, and their respective rows to their right. To change the view, such as to view the underlying table, go to View -> Layout or the File menu then Settings.

TkTrees is licensed under AGPL-3.0 and is the copyright of ragardner.

- Author: github.com/ragardner
- Source Code: github.com/ragardner/tktrees
- Contact Email: github@ragardner.simplelogin.com

---

# PROGRAM BASICS

If using the program for the first time you can go to the "File" menu or right click in the empty space to get started. File -> Open loads an existing file.

Words used here:

- ID: the item itself (a name or code)
- Parent: the ID it sits under
- Hierarchy: one parent column. Extra parent columns are extra hierarchies for the same IDs
- Detail: extra info on an ID, such as a name or note
- Flattened: levels spread across columns, usually one row per path from top to bottom

A tree is just items nested under other items. For example:

| ID      | Parent  | Name        |
|---------|---------|-------------|
| Animals |         | All animals |
| Cats    | Animals | Cat family  |
| Lion    | Cats    | Lion        |

The examples below use Top, Mid and Base for the same idea, so the file shapes are easy to compare.

Please note:

- Save writes a new file. It does not update the old file in place. If you save over an existing file, that file is replaced. Other sheets, charts, macros, pictures and anything else that was in it are gone. Only what TkTrees writes remains.
- Delete in this hierarchy removes the ID from the hierarchy you are viewing. If that was its last appearance, the ID is removed completely.
- Delete in all hierarchies removes the ID everywhere.
- If you save with app data, the hidden app sheet is what loads next time, not later edits you make in the visible Excel sheet.
- Undo does not survive closing the file. The changelog can be saved; the undo history cannot.

Supported file formats are:

- .xlsx, .xlsm
- .json JavaScript object notation where the full table is under the key 'records'
- .csv/.tsv (comma or tab delimited)

The following data formats are supported for loading:

| Data Structure                    | Header Requirement   | Details Requirement |
|-----------------------------------|----------------------|---------------------|
| ID, Parent                        | Must have header     | Optional, Unlimited |
| Top -> Base                       | Must have header     | Optional, Unlimited |
| Top -> Base (Unique Details)      | Must have header     | Optional, Unlimited |
| Base -> Top                       | Must have header     | Optional, Unlimited |
| Base -> Top (Unique Details)      | Must have header     | Optional, Unlimited |
| Level-Indent Columns              | Must NOT have header | Optional, Max. 1    |
| Level-Indent Columns Multi-Detail | Must NOT have header | Optional, Unlimited |
| Level-Indent Columns with Header  | Must have header     | Optional, Unlimited |

Unique details means each level keeps its own detail columns, instead of one shared detail column.

**Example: ID, Parent**

| ID    | Parent    | Detail           |
|-------|-----------|------------------|
| Top   |           | Top Description  |
| Mid   | Top       | Mid Description  |
| Base  | Mid       | Base Description |

**Example: Top -> Base**

| Level0 | Description0    | Level1 | Description1    | Level2 | Description2     |
|--------|-----------------|--------|-----------------|--------|------------------|
| Top    | Top Description | Mid    | Mid Description | Base   | Base Description |

**Output Example: Top -> Base with normal Mode ->**

| ID    | Parent    | Description0     |
|-------|-----------|------------------|
| Top   |           | Top Description  |
| Mid   | Top       | Mid Description  |
| Base  | Mid       | Base Description |

**Output Example: Top -> Base with Unique Details Mode ->**

| ID    | Parent    | Description0     | Description1    | Description2     |
|-------|-----------|------------------|-----------------|------------------|
| Top   |           | Top Description  |                 |                  |
| Mid   | Top       |                  | Mid Description |                  |
| Base  | Mid       |                  |                 | Base Description |

**Example: Base -> Top**

| Level2 | Description2     | Level1 | Description1    | Level0 | Description0    |
|--------|------------------|--------|-----------------|--------|-----------------|
| Base   | Base Description | Mid    | Mid Description | Top    | Top Description |

**Example: Level-Indent Columns**

|     |                 |                 |                  |
|-----|-----------------|-----------------|------------------|
| Top | Top Description |                 |                  |
|     | Mid             | Mid Description |                  |
|     |                 | Base            | Base Description |

**Example: Level-Indent Columns Multi-Detail**

|     |                   |                   |                    |                    |
|-----|-------------------|-------------------|--------------------|--------------------|
| Top | Top Description 1 | Top Description 2 |                    |                    |
|     | Mid               | Mid Description 1 | Mid Description 2  |                    |
|     |                   | Base              | Base Description 1 | Base Description 2 |

**Example: Level-Indent Columns with Header**

| Level0 | Level1 | Level2 | Description 1      | Description 2      |
|--------|--------|--------|--------------------|--------------------|
| Top    |        |        | Top Description 1  | Top Description 2  |
|        | Mid    |        | Mid Description 1  | Mid Description 2  |
|        |        | Base   | Base Description 1 | Base Description 2 |

**Notes:**

- Additional settings and data such as the changelog, formatting and column types can be saved with the formats .xlsx and .json.
- There is no limit to the number of characters allowed for headers, details or ID names. To allow spaces in ID/Header names go to File -> Settings on the main menubar while in the Treeview. Details are exempt from this rule.
- Any mistakes in the sheet such as infinite loops of children, IDs appearing in a parent column but not in the ID column and duplications will be corrected upon creating the tree.
- The corrections will not be made to the original sheet unless you choose to save the sheet. Such corrections will appear as warnings when you first view the treeview window.
- Upon opening a file if an ID has no parents or children in any hierarchy it will be placed in the first hierarchy (in order of the columns).

---

# HELPFUL TIPS AND TUTORIALS

#### Adding an ID

To add a single ID in the treeview:

1. Right click an existing ID.
2. Go to Add and choose Add child (under that ID), Add sibling (next to it), or Add top ID (at the top, with no parent).
3. Type the new ID name and confirm.

On the sheet you can also right click a row and choose Add top ID.

To add many IDs at once, see Guides -> Merge sheets.

#### Adding a column

Right click a column header and choose Add detail or Add hierarchy.

- Add detail: extra information such as a name or note. You pick a name for the column.
- Add hierarchy: another parent column, so the same IDs can sit in a second tree.

The new column is inserted where you right clicked, or at the end if you did not right click a header.

Formatting is under Managing Columns.

#### Renaming an ID

Right click the ID in the tree or sheet and choose Rename ID, then type the new name. This changes the ID everywhere it appears.

#### Editing a detail

Double click a cell to edit it. Confirm with the cell empty to clear it. Right click and choose Edit if you want a larger window.

#### Looking at a different hierarchy

Use the Hierarchy dropdown at the top of the tree. Each parent column is a different hierarchy.

#### Finding an ID or detail

Use the Find box at the top of the tree or the sheet. Choose whether to search for an ID or a detail. A tree search lists a match for every hierarchy that ID belongs to, and choosing a result opens that hierarchy. Search is not case sensitive.

When the tree or sheet has focus, Ctrl + F opens a find and replace window. This searches the cells you can see, and can also replace text. Ctrl + H shows the replace box if it is hidden.

#### Moving IDs between hierarchies

To move an ID to another hierarchy or add an ID to another hierarchy:

1. Right click on the ID in the treeview panel and go to Cut or Copy and then either Detach ID or Copy ID.
2. Then using the dropdown box labeled "Hierarchy" at the top of the treeview panel select the hierarchy you would like to move / add the ID to.
3. Go to the position or ID where you would like to place the Detached / Copied ID and right click and select a paste option.

To move multiple IDs in one go you can use Shift + Left Click or Ctrl + Left Click to select multiple IDs then use Ctrl + X (Cut) or Ctrl + C (Copy) or Right Click on one of the selected IDs.

#### Moving IDs by drag and drop

You can move IDs that are at the same level as one another around in a specific hierarchy by using the mouse to drag and drop:

1. Selecting the IDs by left clicking and holding the mouse button down.
2. Moving the mouse to drag IDs from their existing locations to a new location.
3. Release the mouse button to drop them.

If any dragged IDs are on different levels from one another then they will not be included in the move.

#### Deleting IDs

- When using Delete on an ID in the sheet panel or Delete in all hierarchies in the treeview panel it will delete an ID completely; across all hierarchies.
- When using any other delete option it will only delete an ID in the currently selected hierarchy. However, if that ID is the last appearance of the ID across all hierarchies then it will completely delete it, just like with Delete in all hierarchies.

#### Deleting a column

- To delete a column right click on the column you wish to delete and select Delete column. Note you cannot delete a parent column if it is the only parent column in the sheet and you cannot delete a parent column if you are currently viewing it.

#### Getting all information on an ID

- An easy way to get an ID's complete information within the sheet, including parents and children across all hierarchies and all details is to select an ID in the treeview or sheet panel and then go to View -> Treeview IDs information or View -> Sheet IDs information.
- You can also get a more concise view of an ID by right clicking on it and selecting ID concise view.

#### Changing the order of IDs in the treeview

To disable automatic ordering of IDs in the treeview go to:

1. The File menu then Settings.
2. Select Auto-sort tree IDs.

You can re-order children by selecting a single row in the tree and dragging using the left mouse button. To move an ID between parents see the above section on "Moving IDs between hierarchies".

---

# MANAGING COLUMNS

Right clicking on columns in the header will show a popup menu with a few column specific options.

Detail columns hold text. You can still restrict a column to a list of allowed values with Validation.

#### Conditional Formatting:

You can add conditional formatting to columns, meaning when certain conditions are met the cells in that column will be filled with a chosen color. You can set a maximum of 35 conditions.

Conditions are text matching: the cell must contain exactly the user input. Conditions are not case sensitive.

#### Fill column

Right click a detail column header and choose Fill column, or use Edit -> Fill column. ID and parent columns do not have this item. Fill column writes to one detail column. The cells then contain ordinary text, and they are not updated if you later change the tree.

The Column dropdown chooses which detail column is written to. If you opened the window from a column header, the dropdown starts on that column. If you opened it from the Edit menu, it starts on the detail column selected in the panel you were using, or on the leftmost detail column. If every detail column has been deleted, the Edit menu tells you that there is no detail column to fill.

Only Selected, Descendants of selection, and Same level as selection are available when you open Fill column from the Edit menu. A fill opened from a column header does not include them.

The text you enter is what gets written into the cells. Press Add to insert a token at the cursor. You can type your own words around a token. A token is replaced by the text it stands for when you press Fill column. A token with nothing to copy becomes an empty string, and the row is still written. `WIP-{parent}-A` on a top becomes `WIP--A`. A name that is not a column, or a column number past the sheet, is rejected before anything is written.

**Which cells to fill**

You can limit which rows are written with "Only where this column is empty", "Only where this column already has text", or "Every row". The window starts on empty cells.

Only Tagged fills tagged IDs. Only Selected fills the IDs that are selected in the tree or on the sheet. If you turn both on, a row has to be tagged and selected.

Cell is exactly, Cell starts with, Cell contains, and Cell ends with compare the cells in one column with the text you type. A dropdown lists the ID column, each parent column, and each detail column, and it starts on the ID column. That column can be different from the column Fill column writes to. Turn a check on and enter the text. If you turn a check on and leave the text blank, the window asks you to enter the text and nothing is written. A check you leave off is ignored, and text left in it has no effect. A row is written only when it matches every check you turn on and also meets the other choices under Which cells to fill. These four checks are available from the Edit menu and from a column header.

Cell is exactly requires the whole cell to match. All four checks ignore capital letters. The text you type is literal, and a star or a dot is not a wildcard. Spaces at the ends of the text you type are removed. The cell is compared as it is stored, so a space in the cell still counts. A blank cell does not match, and that row is skipped. On a parent column, the cell holds that row's parent ID. The check uses that cell and no other cell in the tree.

In this hierarchy, Depth equals, Descendants of selection, Same level as selection, and the children choice all use one parent column. That dropdown starts on the hierarchy you are viewing. For children, you can choose "Rows with or without children", "Only rows without children", or "Only rows with children".

In this hierarchy fills IDs that belong to that parent column. A blank parent cell counts as a top. An ID is skipped only when it has no link in that parent column.

Depth equals fills IDs at that depth in that parent column. Depth 1 is a top. An ID with no link in that parent column is skipped.

Descendants of selection fills the children of the selected IDs in that parent column. Same level as selection fills every ID at the same depth as a selected ID in that parent column. If nothing is selected, those two fill no rows.

**Add words**

The Parent column dropdown chooses the hierarchy used by `{parent}`, `{grandparent}`, `{great-grandparent}`, `{great-great-grandparent}`, `{root}`, `{path}`, and `{depth}`.

Insert an ID or a cell copies a column from This ID, Parent, Grandparent, Great-grandparent, Great-great-grandparent, or Root.

Insert label, depth, or path inserts Label, Depth, or Path. Depth is the item's current depth, and 1 is a top. Path is the names from the top down, such as Animals > Cats > Lion.

Add inserts a token for the column you chose. For an ordinary header this is the name itself, such as `{Description}` or `{parent.Description}`.

A few names cannot be used that way, and Add inserts the column number instead. `{parent.Notes}` already means the Notes cell on the parent row, so a header that is actually called `parent.Notes` becomes a number. The same thing happens when the header contains only a number, such as `5`, and when you choose This ID for a header named `parent`. `{5}` is column 5 on this row, and column 1 is the first column. `{parent.5}` is column 5 on the parent's row. A header such as `cost.centre` is not one of these cases, and Add inserts that name. You can type a column number yourself as well.

Tokens you can type, as well as the ones Add inserts:

- `{id}` this ID
- `{parent}` `{grandparent}` `{great-grandparent}` `{great-great-grandparent}` `{root}` that ID, using the Parent column under Add words
- `{Description}` this row, that column. A name with spaces is written as it is, `{Cost centre}`
- `{parent.Description}` that column on the parent's row. The same for grandparent, great-grandparent, great-great-grandparent, and root
- `{5}` column 5 on this row. Column 1 is the first column
- `{parent.5}` column 5 on the parent's row
- `{label}` the name shown in the tree
- `{depth}` the item's current depth, using the Parent column under Add words. 1 is a top/root
- `{path}` the names from the top down, joined with ` > `. A top is just its name

Each changed cell is its own changelog row. Undo reverts the whole fill.

---

# GUIDES

#### Changelog

Every change you make is recorded. Open the list with View -> Changelog, Export -> Specific changes, or Ctrl + L.

The list has seven columns: date and time, type, ID (or column name), old value (red), new value (green), from column, to column.

One action can be several lines. A paste, a delete, a multi-cell edit, an import, or a merge writes a line per ID or cell. A summary line is included when the action has one, such as `Delete 2 IDs` or `Imported 3 changes from: other.csv`. Undo and prune remove the whole action. The status line is `Total changes: N (M rows)`. N is the number of actions. M is the number of lines.

A new action stores one local time, in ISO-8601 form such as `2026-09-27T15:04:05`. That time is shown on every line of the action. To put your operating system username after that time, go to File -> Settings and turn on Add username to changelog dates. Only dates recorded after that are changed. The switch starts off.

Names and headers are whole cells. They are never packed into a sentence. An empty old or new parent means the ID is (or becomes) a top. From/To column hold the hierarchy or detail header name when the action uses one.

From that window you can:

- Export all: save the whole list as .csv, .tsv, .xlsx or .json
- Export selected as: save only the lines you have selected
- Prune up to selected: delete from the start of the list through the action that contains the selected line. The success text counts actions. This can be undone.

Two other export menu items skip the window:

- File session changes: lines recorded since this file was opened. Undo drops an action out of that set. Prune moves the start of it back when earlier actions are removed.
- All changes: the whole list, straight to a file

The changelog can be stored with app data, and you can also save a viewable changelog sheet (see XLSX Files). Undo does not survive closing the file, but the changelog can be saved.

#### Import changes

Import -> Changes replays a saved changelog on the file you have open. Use this to apply the same edits to another file, or to replay an exported list.

The file must be .csv, .tsv, .xlsx, .xlsm or .json. For Excel, only the first sheet is read. The table must have exactly seven columns, the same as an exported changelog.

Lines that already start with "Imported change |" or "Merge |" are treated as the action after that prefix, so you can export and import the same list again.

Each row is tried on its own. A change is applied only if the sheet still matches what the row expects, for example:

- The column named in From/To still exists
- The ID still exists
- For a cell edit, the current value is still the old value in the row
- For a move or delete, the parent is still the parent recorded in the Old column (empty means top)
- Detail values still pass that column's validation

If the new value is already what the sheet has, that row is counted as unnecessary, not as a failure.

When it finishes, a window lists the rows that were tried. Green applied, red did not. The status line shows how many succeeded. It does not say why a row failed.

The whole import can be undone as one step.

#### Merge sheets

Import -> Merge Sheets / Add rows combines another table with the open file.

You can open a file, paste from the clipboard, or type in the sheet on the right. Pick the same kind of file shape you would when opening a file, and set the ID and parent columns if asked. Opening a file resets the merge sheet.

Options (on unless you turn them off):

- Add new rows: IDs that are not in the open file are added as rows.
- Add new detail columns / Add new parent columns: columns whose names are not already in the open file are added. New detail columns are Text.
- Overwrite details / Overwrite parents: for IDs that exist in both, copy values from columns with the same name.
- Add new parent ids: When enabled, IDs that exist only in the parent columns of the merge data (and have no row of their own) are added as new rows in the sheet.

IDs and column names are matched without caring about case. A detail is only written if it is valid for that column's type. After the merge the tree is rebuilt, so parent values on new IDs are applied then.

If nothing applies you get "No applicable changes were made". The merge can be undone.

Right-click insert row uses the same window, already showing the sheet so you can paste extra rows.

Import -> Paste Clipboard & Overwrite Sheet replaces the whole open sheet with clipboard data. That can be undone. It is not a merge.

#### Export flattened sheet

Export -> Flattened sheet opens a window with levels across columns. The open file is not changed.

Pick which hierarchy (parent column) to flatten. Then:

- Include detail columns
- Justify left
- Reverse order: bottom of the tree on the left, top on the right
- Add index column
- Remove End IDs: drop that many levels from the end of each path

Selectors opens the column lists. Press Flatten sheet after changing either list.

Show Detail Excluder opens Include Details. Every detail column starts selected. Turn a column off to leave it out. These columns are written beside each ID. While End ID Details has a selection, this list is used for the other IDs, and also beside an end ID that stops before the deepest level.

Show End Details opens End ID Details. Nothing is selected at first. Leave it empty and every ID uses the Include Details columns, with the level number on each header. Select one or more columns and those are written in the deepest level for the end ID of each row. They are not also written beside an end ID that already sits in that level. An ID that stops earlier keeps its Include Details columns beside it, and its end-detail values are still written in the deepest level. The hierarchy cell there stays empty. On a shorter branch the deepest Include Details cells stay empty, because no ID sits there. The end-detail cells on that row are still filled from that row's end ID. The end-detail headers use the column name without the level number, unless that name is already used by another header. The End ID Details columns sit on the outer side of the base column, in sheet order reading away from that column. With Reverse order they are to the left of the base column. Otherwise they are the last columns. The numbered Include Details columns stay beside their own level.

Keep other columns sits under that list and starts on. A column selected in Include Details but not in End ID Details is still written, including beside an ID in the deepest level. Turn it off to leave those columns off the deepest level. It does nothing while End ID Details is empty.

Do not unflatten a sheet made with one or more End ID Details columns selected. Those detail values can come back under another column's name. Leave End ID Details empty when the sheet needs to be unflattened.

File -> Save As writes .xlsx, .csv, .tsv or .json. Edit has copy as tab-separated, comma-separated or json.

Saving the main file can also add a flattened sheet. That uses File -> Settings -> xlsx Flatten Settings, not this window. The sheet is the hierarchy you are viewing.

#### Export level-indent sheet

Export -> Level-indent sheet opens a window with one item on each row, indented by how deep that item sits in the tree. The open file is not changed. The format dropdown starts on One detail.

The hierarchy dropdown chooses which parent column to write. Each export is a single hierarchy, and the rows come out in the order that hierarchy shows in the tree.

The text in the indented cell is the ID. If the treeview label has been set to a detail column, the window shows a Use treeview label switch, and that switch starts off. Turning it on writes that column in the indented cell and leaves the column out of the detail list. When the treeview label is already the ID column, the switch is not shown.

File -> Save As writes .xlsx, .csv, .tsv, or .json. The Edit menu can copy the sheet as tab-separated text, comma-separated text, or json.

**One detail**

View -> Show Detail Excluder opens the list of detail columns, and every column in that list is highlighted when you first open it. This format writes only one of them, the leftmost highlighted column, in the cell after the ID. To use a column further to the right, click the columns to its left so they are no longer highlighted. The sheet has no header row. The usual json save would take that first row as the column names, which would drop the first item when you opened the file. Json for this format is the rows themselves, so the first row is still the first item.

**Multi-detail**

This format uses the same detail list. Every column that is still highlighted is written, from left to right, in the cells after the ID. Click a column when you want to leave it out. The sheet has no header row. Json is saved the same way as One detail, as the rows themselves, so the first row is still the first item.

**With header**

This format uses the same detail list. Every column that is still highlighted is written from left to right, in fixed columns to the right of the indented names, under that column's own name. Click a column when you want to leave it out. The first row of the sheet is a header, with Level0, Level1, and so on for each depth, followed by the names of the detail columns you included. Saving as json uses the json format chosen in File -> Settings.

#### Check IDs using list

Edit -> Check IDs using list. A cell with no text is ignored. A cell that contains only spaces is still a term.

You can type the list, open a file, or use Get data from clipboard. A .csv, .tsv, or .json file loads directly. An Excel file loads its first sheet, and Load sheet loads another sheet from that file. Only the first column is used, and a header row counts as a term. Get data from clipboard splits on tabs, commas, and pipes. Pasting into the table splits on tabs only.

Find IDs looks through the ID column of every row on the sheet. Find Details looks through detail columns. Parent columns are left out of both, and Find Details leaves out the ID column. At least one of Find IDs and Find Details stays on.

With Exact Match off, the term can appear anywhere in the cell. With it on, the whole cell must equal the term. Capital letters are ignored either way. The same term on two rows counts as two terms.

With Tag on, Check tags the ID of every row that matched. A tag that is already there stays on. One term can match many rows, so the number of IDs can be higher than the number of terms. IDs that already had a tag are included in that count.

Check leaves the sheet as it is, apart from those tags. Terms that were found move to the top and turn green. Terms that were not found turn red beneath them. Empty rows stay at the bottom with no color. The status line is like `8/12 terms matched` or `8/12 terms matched, 15 IDs tagged`. If there is nothing to look for, it says `No terms to search`. Loading a new list clears the green and red marks.

#### Delete IDs using list

Edit -> Delete IDs using list. A cell with no text is ignored. Names are matched without capital letters, and the same ID on two rows counts once.

You can type the list, open a file, or use Get data from clipboard. A .csv, .tsv, or .json file loads directly. An Excel file loads its first sheet, and Load sheet loads another sheet from that file. Only the first column is used, and a header row counts as an ID. Get data from clipboard splits on tabs, commas, and pipes. Pasting into the table splits on tabs only.

Allow spaces in ID names, under File -> Settings, changes how a name is read. With it off, spaces in the cell are removed, so `O a k` is read as Oak. With it on, spaces at the ends of the cell are removed and spaces inside the name are kept.

Delete IDs and Delete IDs + children use the hierarchy you are viewing.

Delete IDs removes each listed ID from that hierarchy. The IDs directly under it stay, and they move up under the parent it had. If Base is under Mid and Mid is under Top, deleting Mid leaves Base under Top. If Mid was a top, Base becomes a top.

Delete IDs + children removes each listed ID and every ID under it in that hierarchy, including IDs further down the branch.

In both cases, an ID that also belongs to another hierarchy stays on the sheet and is removed from this hierarchy only. An ID that belonged only to this hierarchy is removed from the sheet. An ID that is not in the hierarchy you are viewing is skipped.

Delete IDs all hierarchies removes each listed ID from every hierarchy and deletes its row. In each hierarchy, the IDs that were under it move up in the same way. An ID that is not on the sheet is skipped.

Deleting an ID and the IDs under it from every hierarchy is on the tree right-click menu: Delete IDs + children, all hierarchies.

The status line counts the listed IDs, for example `5/10 ids deleted`. IDs that were not in the list are outside that count. One undo restores the whole delete. If none of the listed IDs could be deleted, nothing is added to the undo list.

#### Replace using mapping

Edit -> Replace using mapping. Capital letters are ignored, and the replacement is written as you typed it.

The find text can sit anywhere in the cell, and only that text is replaced. In `Oak`, a find of `a` changes the `a` and leaves the `O` and the `k`. An empty replacement removes the text that was found. Each cell is compared with its original text. If more than one row matches that cell, the last of those rows is the one written. An empty find replaces empty cells. If several rows have an empty find, the last of them is used. A row with both cells empty is ignored.

Replace in chooses which rows are changed, and it starts on All hierarchies. The Columns list includes every column on the sheet, including the ID column and the parent columns. Every column starts included. Turn a column off to leave it out. If every column is off, nothing is changed.

All hierarchies with every column included changes the whole sheet. A hierarchy name changes only the rows that belong to that parent column, and only in the columns that are still included. A blank parent cell counts as a top and is included. An ID with no link in that parent column is skipped. An ID that belongs to two hierarchies is one row, so a change to that row shows in both.

The status line says how many cells changed, for example `Replaced 12 cells.` If nothing matched, it says `Could not find anything to replace.` If anything was replaced, one undo puts those cells back.

You can type the list, open a file, or use Get data from clipboard. A .csv, .tsv, or .json file loads directly. An Excel file loads its first sheet, and Load sheet loads another sheet from that file. Only the first two columns are used, and a header row counts as a normal row. Get data from clipboard splits on tabs, commas, and pipes. Pasting into the table splits on tabs only.

**Rename IDs**

Rename IDs is directly under All hierarchies. It renames the listed IDs, and each find has to be the whole ID.

A blank find is ignored. A find that is not an ID is left unchanged. An empty new name is left unchanged. An ID listed with two different new names is left unchanged. If Top is given both Oak and Elm, Top stays as it is. Two IDs given the same new name are both left unchanged, even when another row is leaving that name. A swap is left unchanged, such as Top to Mid and Mid to Top. A loop is left unchanged, such as Top to Mid, Mid to Base, and Base back to Top. Other rows in the list can still be renamed.

If one ID is given a name that another row is leaving, and the name it moves to is free, those rows are renamed. The order of the rows does not matter. Mid to Base, Base to Oak, and Top to Mid all go through. Parent cells that named the old ID show the new name. A tag on a renamed ID stays with the new name. Changing only the capitals, such as Top to top, is still a rename.

Allow spaces in ID names, under File -> Settings, decides how spaces are read. With it off, spaces in the find and the new name are removed, in the same way as renaming a single ID. A cell that contains only spaces is then treated as blank. With it on, the text is kept as you typed it.

The same ID with the same new name on two rows counts as one ID. If it is renamed, both rows turn green.

If the list has one ID and that ID is renamed, the status line says `Renamed 1 ID.` Otherwise it says how many were renamed, such as `Renamed 3/3 IDs.` If none were renamed, it says `Nothing was renamed.` It can also say that an ID was not on the sheet, or was already that name. A row left because the new name was still taken is only marked in red.

Rows that were renamed turn green, and rows that were not turn red. A blank find stays plain. Choosing another entry in Replace in clears the marks, and so does loading a new list. The marks come back the next time you rename.

One undo puts the renamed IDs back. A click that renames nothing is not added to the undo list.

#### Save new version

File -> Save new version writes a new file next to the current one (letting you pick the folder). It looks for other files with the same name and a number on the end, then uses a higher number. If the name has no number, one is added.

This still writes a new file. It does not update an old Excel workbook in place. See XLSX Files.

---

# TREE BUTTONS

In the tree panel:

1. Find: Clicking the find button will attempt to find either an ID or detail.
    - This depends on which is selected in the drop-down box on the right of "Find".
    - The drop-down box below the Find button lists a match for every hierarchy that ID belongs to. Choosing a result from another hierarchy switches to it.
    - All finds are not case sensitive, including "exact match".
2. Hierarchy: This is the drop-down box where you can select which parent column/hierarchy to view.
3. Tag ID: tags the selection. Tagged IDs show up in the dropdown next to the button.

In the sheet panel:

- Tagged IDs (Ctrl + T): same tagging as in the tree.
- Find: Works the same way that the Find button for the Tree panel works except it searches the sheet instead.

---

# TREE FUNCTIONS

By right clicking on an ID in the tree panel you can select various functions. The main functions are Detach, Copy and Delete.

To detach or copy an ID between different hierarchies:

- Right click on the ID and select whichever option you want then switch hierarchy and right click in empty space or on the ID you want to paste the detached/copied ID to as a sibling or child.
- If you want to paste an ID as an ID without a parent right click on a top ID and choose paste as sibling.
- You can also detach all of an ID's children, including grandchildren and so on, and paste them under where you right click.
- Using shift click you can select multiple up or down of an existing selection. Using Ctrl click you can make multiple selections.
- When using the Ctrl X, C and V keys to cut/copy and paste they will work on the selected ID, not on the position where the mouse is hovering (unless pasting over empty space using Ctrl V).
- Cutting and copying using this method will only perform on IDs that are on the same level as the top most (index-wise) ID, after pressing Ctrl X or C it will deselect any selections that were not cut or copied.

ID Deletion:

- Pressing the Delete key on multiple selections will work the same way, except performing a Delete immediately. The delete key uses the typical Delete ID function, not deleting its children.
- Delete ID removes the ID from the hierarchy you are viewing. If that was its only hierarchy, the row is removed.
- Delete ID all hierarchies removes the ID everywhere. Delete ID + children does the same as Delete ID for that ID and every ID under it. Delete ID + children, all hierarchies does that in every hierarchy. Delete ID, orphan children, and Delete ID all hierarchies, orphan children, leave those children as tops.

Editing cells:

- You can quickly edit a detail by double clicking on the detail/cell you want to edit. To delete a detail press Confirm when editing a detail with the cell empty.
- Right clicking in a cell and selecting edit will pop up a larger window so the text may be easier to view.
- Pasting a detail or details will work between both panels. You can drag and drop rows in the sheet panel to change their order.
- When using drag and drop you can use your mousewheel to scroll down, move the mouse a little after scrolling to cause the selection to move.

---

# TREE COMPARE

File -> Compare sheets. Two panels, left and right. You can mix file types.

1. Open a file on each side. Opening another file on that side resets it.
2. For Excel without app data, pick the sheet and click Load sheet. If the workbook has a program_data sheet, that is used and you skip the sheet picker.
3. Set the ID column and at least one parent column on each side. An ID column cannot also be a parent column.
4. Create Report. You can save the report as .xlsx.

The report can include:

- Warnings from building each tree
- Different ID column index or name
- Parent or detail columns that exist on only one side, or in different positions
- IDs that exist on only one side
- Different parents or details on IDs that exist on both sides

IDs are matched without caring about case. If nothing differs, the header says the sheets are identical.

---

# XLSX FILES

The default save format is .xlsx.

Save writes a new workbook. It does not open the old Excel file and update it. If you save over an existing .xlsx, the whole file is replaced. Other sheets, charts, macros, pictures and anything else that was in that file are gone. Only what TkTrees writes remains.

When saving .xlsx files you can also save program data to keep your changelog, row heights, column widths, formatting, validation, treeview ID order and more. That is stored on a sheet named program_data.

When loading a file saved with program data the sheet and changelog in the program data, not the visible sheet, will take precedence. This means any edits in the viewable sheet will not be loaded.

To disable saving with program data go to File -> Settings -> xlsx save options -> Save with app data.

You can also add a viewable changelog sheet, a tree sheet, and a flattened sheet. The flattened sheet is the hierarchy you are viewing. The tree sheet includes every hierarchy.

When comparing or merging if the workbook contains program data then it will take precedence, else a sheet will need to be selected to load data.

---

# JSON FILES

There are four loadable json formats, with each one the entire sheet is kept under the key "records". However the program will also look for the keys: sheet, data and table. The first format, also the first option under "File -> Settings -> json save options -> json format" is displayed as an example below:

A dictionary of key (column header) and value (list of column cells)
```
{"records":
    {
        "ID":
                    [
                     "ID_1",
                     "ID_2"
                    ],
        "DETAIL_1":
                    [
                     "",
                     ""
                    ],
        "PARENT_1":
                    [
                     "ID_1s_Parent",
                     "ID_2s_Parent"
                    ]
    }
}
```


The second json format option example is displayed below:

A list of dictionaries (rows) where inside each dictionary the key is the header and the
value is the cell
```
{
 "records": [
        {
         "ID":       "ID_1",
         "DETAIL_1": "",
         "PARENT_1": "ID1s_Parent"
         },
        {
         "ID":       "ID1s_Parent",
         "DETAIL_1": "",
         "PARENT_1": ""
         }
            ]
}
```

The third json format option is displayed below:

A list of lists (rows) where each row simply contains values that are the cells
```
{
 "records":
    [
        [
         "ID",
         "DETAIL_1",
         "PARENT_1"
        ],
        [
         "ID_1",
         "",
         "ID_1s_parent"
        ]
    ]
}
```

The fourth json format option is displayed below:

A tab delimited csv stored as a string under the key 'records', this format is really non-
typical so only use it if you really need to.
```
{
 "records":
    "ID\\tDetail-1\\tParent-1\\nID_1\\t\\tID_1s_Parent"
}
```

Program data is only included if Save is used as opposed to Copy to clipboard. It is in the following format:
```
{
    "version": "1.00",
    "records": <full sheet including headers stored here>,
    "changelog": [],
    "program_data": "base32string"
}
```

---

# BUNDLED LIBRARIES

TkTrees itself is AGPL-3.0. The libraries below are unmodified copies, and each one stays under its own license.

**openpyxl**

- Version: 3.1.5
- Original source: https://foss.heptapod.net/openpyxl
- License: MIT License
- Full license text and conditions: See `openpyxl/LICENCE.rst`
- Authors and copyright holders: See `openpyxl/AUTHORS.rst`
- Note: This library is bundled to handle Excel file operations.

**et_xmlfile**

- Version: 2.0.0
- Original source: https://foss.heptapod.net/openpyxl/et_xmlfile
- License: MIT License
- Full license text and conditions: See `et_xmlfile/LICENCE.rst`
- Copyright: Copyright (c) 2010 openpyxl
- Note: This library is bundled because openpyxl uses it to write xlsx files when lxml is not used.

**defusedxml**

- Version: 0.7.1
- Original source: https://github.com/tiran/defusedxml
- License: Python Software Foundation License (PSFL)
- Full license text and conditions: See `defusedxml/LICENSE.txt`
- Copyright: Copyright (c) 2013-2023 by Christian Heimes
- Note: This library is bundled for secure XML parsing.

**tksheet**

- Version: 7.6.1
- Original source: https://github.com/ragardner/tksheet
- License: MIT License
- Full license text and conditions: See `tksheet/LICENSE.txt`
- Copyright: Copyright (c) ragardner
- Note: This library is bundled for tkinter sheet/table functionality.

# USING THE API

The API reads a file, flattens or unflattens it, and writes a new file. It does not open the GUI.

How `TKTREES.pyw` starts:

- No arguments: GUI
- A data file path (`.xlsx`, `.xlsm`, `.csv`, `.tsv`, `.json`), or any existing file: GUI
- `flatten` or `unflatten` (also `--help` / `--version`): file-to-file API. Never the GUI
- `cli`: reserved for a future interactive command line. Not available yet. Does not open the GUI
- Anything else, including typos: error, exit `2`, does not open the GUI

```
python TKTREES.pyw --help
python TKTREES.pyw flatten --help
python TKTREES.pyw unflatten --help
```

If any value has spaces, quote it, e.g. `"New Sheet"`.

The input file must be .xlsx, .xlsm, .csv, .tsv or .json.

The output file must be .csv, .tsv, .xlsx or .json. Suffix case is ignored when deciding the type (`.CSV` is csv). The filename is used as given.

#### Commands

`flatten` turns an ID/parent table into levels across columns.

`unflatten` turns a levels-across-columns table back into ID, parent, details. Do not use it on a sheet made with end-detail columns, whether that sheet came from `--end-detail-columns` or from End ID Details in the Flatten sheet window. Those detail values can come back under another column's name.

#### Required for both

- Input filepath
- Output filepath
- `--parents` every parent/hierarchy column in the file, comma-separated indexes or letters. `0` is the first column. Examples: `--parents 2,3` or `--parents C,D`

#### Required only for `flatten`

- `--id` ID column, e.g. `--id 0` or `--id A`
- `--parent` parent column of the hierarchy to flatten, e.g. `--parent 2` or `--parent C`

#### Required only for `unflatten`

- `--order top-base` or `--order base-top`. You have to pass this; the API will not guess. Look at the input file: `top-base` means the root is on the left, `base-top` means the leaf is on the left. If `--order` does not match the file, every parent comes out the wrong way around.

#### Optional

- `--input-sheet NAME` xlsx input sheet. Default: first sheet
- `--output-sheet NAME` xlsx output sheet. Default: input sheet name, or Sheet1
- `--delim CHAR` delimiter for csv/tsv output. Default: comma, or tab if the output filepath ends with `.tsv`. `--delim` overrides that. Examples: `--delim tab`, `--delim ,`, `--delim "|"`
- `--order top-base` or `--order base-top` for **flatten** output direction. Default `top-base`. `base-top` is the same as GUI Reverse order.
- `--detail-columns COLUMNS` for **flatten**, together with `--details`. Comma-separated indexes or letters, for example `--detail-columns C` or `--detail-columns 2,3`. This chooses which detail columns to include. Without this flag, `--details` includes every detail column. With `--end-detail-columns`, this list is used for the other IDs only. The columns are written in sheet order. The ID column and parent columns are rejected.
- `--end-detail-columns COLUMNS` for **flatten**, together with `--details`. Comma-separated indexes or letters, for example `--end-detail-columns C` or `--end-detail-columns 2,3`. These columns are written in the deepest level for the end ID of each row, and are not also written beside an end ID that already sits in that level. An ID that stops in an earlier column keeps the `--detail-columns` list beside it, or every detail column when that flag is omitted, and its end-detail values are still written in the deepest level. The hierarchy cell there stays empty. Those headers use the column name without the level number, unless that name is already used by another header. Without this flag, every ID uses the same detail columns, and every detail header keeps its level number. The columns are written in sheet order. The ID column and parent columns are rejected. Do not unflatten a file made with this flag. Those detail values can come back under another column's name. A flatten made without this flag still unflattens as before. The Flatten sheet window has the same limit when End ID Details has any column selected. By default, a column in `--detail-columns` but not in this list is still written beside its own level. The end columns sit on the outer side of the base column. With `--order base-top` they are to the left of that column. With `--order top-base` they are the last columns.
- `--keep-other-columns` / `--no-keep-other-columns` for **flatten**, together with `--end-detail-columns`. Keeping the other columns is the default. `--no-keep-other-columns` leaves an Include Details column that is not in the end list off the deepest level. Either form requires `--end-detail-columns`. The Flatten sheet window calls this Keep other columns, and it starts on.

If the delimiter is a shell special character such as `|`, `;`, `>` or `&`, quote it e.g. `--delim "|"`. Without quotes the shell treats those characters as operators and they never reach the program.

Omitted flags are off.

| Flag        | Used for                        | Applies to         |
|-------------|---------------------------------|--------------------|
| --overwrite | Replace output if it exists     | flatten, unflatten |
| --details   | Include detail columns          | flatten            |
| --detail-columns | Which detail columns to include. Requires --details. Default with --details: every detail column. With --end-detail-columns, this list is for the other IDs only | flatten |
| --end-detail-columns | Detail columns for the end ID of each row, written in the deepest level. Requires --details. An earlier end ID also keeps the ordinary detail columns beside it. Without this flag, every ID uses the same detail columns. Do not unflatten a file made with this flag | flatten |
| --keep-other-columns | With --end-detail-columns, keep Include Details columns that are not in the end list. This is the default. --no-keep-other-columns leaves those columns off the deepest level. Requires --end-detail-columns | flatten |
| --justify   | Pack shorter paths to the left  | flatten            |
| --index     | Add an index column             | flatten            |
| --order     | top-base (default) or base-top  | flatten            |
| --unique    | One detail column set per level | unflatten          |

`--justify` packs shorter paths to the left, with details to the right of each ID.

Without `--overwrite`, the API fails if the output file already exists (it does not replace it). Errors are written to `TKTREES-ERROR.txt` next to the app, and the process exits `1`. Bad arguments exit `2` and do not open the GUI.

Examples:

Flatten an xlsx hierarchy at column C, output top-base, with details and justify, overwriting if needed:
```
python TKTREES.pyw flatten "input filepath here.xlsx" "output filepath here.xlsx" --parents C,D --id A --parent C --input-sheet Sheet1 --output-sheet "New Sheet" --details --justify --overwrite
```

Unflatten a file whose hierarchy columns are left to right Top -> Base:
```
python TKTREES.pyw unflatten "input filepath here.csv" "output filepath here.csv" --parents 0,2,4,6 --order top-base --delim tab --overwrite
```

Unflatten a file whose hierarchy columns are left to right Base -> Top:
```
python TKTREES.pyw unflatten "input filepath here.csv" "output filepath here.csv" --parents 0,2,4,6 --order base-top --overwrite
```

Unflatten with unique details (each level keeps its own detail columns):
```
python TKTREES.pyw unflatten "input filepath here.csv" "output filepath here.csv" --parents 0,2,4,6 --order top-base --unique --overwrite
```
