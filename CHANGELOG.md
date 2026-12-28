# Changelog

All notable changes to WWPTools will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [3.1.2] - 2026-12-27

### Changed
- **Excel Export, Add columns:** the list has three groups: Project Information, Instance parameters (each element has its own value) and Type parameters (shared by all elements of a type).
- **Excel Export, category:** a value that is empty in Revit stays empty. Before, an empty number, length or Yes/No arrived as 0, as if somebody had entered it.

### Fixed
- **Excel Export, category:** whole numbers of 2 and more, such as a number of occupants, arrive as numbers. Before, only 0 and 1 did and the rest was text, so a sum in Excel left them out.

## [3.1.1] - 2026-12-27

### Added
- **Excel Export:** a **+** above the list at the left opens the same menu as New.

### Changed
- **Excel Export:** New > "Schedule, as Revit shows it" opens a list to pick the schedule from. Before, you had to look for it at the right.
- **Excel Export:** a category export with the columns of a schedule now also takes its rows, in the same order. Turn off "Only the rows of the schedule" to get every element of the category.

### Fixed
- **Excel Export, columns of a schedule:**
  - Combined fields, such as a drawing number made of several parameters, are filled. Before, they were left out.
  - When a model has two parameters with the same name, the one of the schedule is read. Before, it could be the other one, for example with only zeros.

## [3.1.0] - 2026-12-27

### Changed
- **Mass Stats counts only the primary design option** when you count the whole model or use a filter. Before, every option was added up, so numbers could come out double. The window says how many floors are left out. To count another option, select its masses, or filter or group by Design Option. The older By Filters window follows the same rule.
- **Eight old buttons are gone**, because they could change more than you asked. The new windows do their jobs:
  - Delete Current Sheet, Delete Sheets from List, Delete Views, Delete Views on Sheet: use **Clean Up Sheets and Views**.
  - Revit Local File Cleaner: use **Project Cleaner**. It leaves the Windows Temp folder alone.
  - Parking Generator: use **Parking**. Setup Levels: use **Levels and Views**. Import Type Layers: use **Type Layers**.
- The box in About says what usage and error reports contain: your Revit name, the PC name and the model name.
- When Revit refuses a change, the message names the elements.

### Added
- Errors in the new windows are reported too, like those of the older buttons. The box in About switches this off.
- Mass Stats names the unit types that have no number of bedrooms in their name. They count as 1 bed.

### Fixed
- **Updates:** two update windows at the same time (for example from Revit 2024 and Revit 2025) no longer delete the WWPTools toolbar. When an update cannot be installed, your old version stays. An update also works when Revit was started from PowerShell 7.
- **Check for updates** says so when GitHub cannot be reached. Before, it said that you have the latest version.
- **Revit starts faster on a bad network:** it no longer waits 5 seconds for each tool you used last time. All reports together get 6 seconds, and so does the daily question for a new version, also when a firewall blocks them.
- **Mass Stats:**
  - Unit types named Studio, 2 Bed, 2 BR or 2 Bed 3P are read. Before, they counted as one bedroom, so beds, people, bikes and bins were wrong.
  - Write to masses follows only the conditions that are filled in. Before, an empty row could write 0 to all masses.
  - A mass in a linked copy of the model no longer counts when you select the mass with the same id in your own model.
  - Canada: a line for one program and one mass name is used when its category is empty.
  - A saved set no longer changes when you edit a condition after saving it.
- **Fire Rating Lines** reads 1-1/2 HR as one and a half hours, not as half an hour. It also reads 2 - 1/2 HR and 1,5 HR.
- **Excel Export:** a number with a zero in front stays as it is. 0101 no longer becomes 101.
- **Excel Export, Type Layers and Color Schemes:** when you export into a workbook again, your named ranges and charts still work. A lost network connection while saving no longer breaks the workbook.
- **Older Excel export buttons:** when the workbook cannot be saved, it stays as it was, and a message says so. Before, all formulas, charts and formats in it could be lost.
- **Print and Export:**
  - Two runs that start at the same time get a folder each.
  - A central model that stays locked no longer stops a later run. After 5 minutes the files are made without the sync, and the message says so.
  - When the one PDF with all sheets cannot be made, the finished sheets are kept, and the message says where.
- **Family Swapper and Match Property** no longer stop because of elements in Revit groups. Those stay as they are, and the window says how many.
- **Shared models:** Clean Up, Super Editor, Family Swapper and Match Property no longer stop because a colleague is working on one of the elements. They do the rest and name what was left out.
- **Clean Up** does not list key schedules as unused. If you tick one yourself, the question says that its keys are deleted too.
- **Random Planting** no longer makes trees bigger when a colleague runs it. The first size of each tree is kept in the model. Trees that you sized before start once from the size they have now.

### Removed
- About 300 files that no button used, so updates are smaller. Also 15 old Dynamo graphs: with an older pyRevit, a button could start the graph instead of the tool.

## [3.0.1] - 2026-12-26

### Fixed
- **Check for updates** works when WWPTools was installed with the pyRevit Extension Manager and Git is on the PC. Before, it stopped with "The update failed", and nothing was installed.

## [3.0.0] - 2026-12-26

### Added
- **New look for all windows**, in the WW+P colors. Windows are light; the button at the top right changes all of them to dark, or to the look of Revit.
- **New ribbon icons**: every button shows the same picture as its window, on a tile in the color of its panel. The buttons in Old Tools keep their old icons.
- **The same places in every tool**: commands at the top left, search at the top right, the result in the middle, settings at the right, the one main button at the bottom right.
  - Tools with several jobs have a tab for each: Doors, Levels and Views, Key Schedules, Type Layers, Parking, Mass Values, Copy and Renumber, Super Editor, From CAD.
  - Check-ups start with cards that count what they found: Check Title Blocks, Fix Angles, Project Cleaner, Clean Up Sheets and Views, Fire Rating Lines. Click a card to see only that.
- **Check Title Blocks**: the parameters it uses are always in sight at the right. With one card chosen, only that check is corrected.
- **One export tool.** Print and Export makes every file that is given out: PDFs and DWGs of sheets, one PDF with all sheets, and now also a 3D DWG, an IFC and an NWC of the model (also of the existing building). PD Export is not needed any more; it is in Old Tools.
  - A **setup** keeps all choices under a name: on your PC, or in the model for the whole team. **GTAA Submission** and **GTAA Weekly** are ready to use, and a GTAA model opens with GTAA Submission.
  - Several sheet sets can go into one delivery: **Several sheet sets…** under "Sheets to show". A GTAA model asks once which ones belong to it, because a model can have a set for each building.
  - The 3D files take the view 3D_COORD (or 3D_COORD_EXISTING) by themselves. When a model has no such view, the window asks once and remembers the answer.
  - The files can go into the folders 2D_Sheets and 3D_Models. Every run gets its own folder, or replaces the files of the last time, or moves them to a folder _previous.
  - An older file stays until the whole new one is next to it, so a network drive that drops off costs nothing. The window looks before the start whether it can save there, and waits up to two minutes when the folder is away during a run.
  - **Start later** makes the sheets that were ticked, for the model that was open, whatever is in front in Revit at that time. A model that was closed or a sheet that went away is named, and the rest is made.
  - What a model lacks is said before the start: the sheet set, the DWG or PDF setup, or an IFC setting that cannot be followed. A GTAA model without its DWG setup makes nothing until another one is chosen.
  - All of this works for every project, not only for GTAA.
- **Print and Export knows GTAA models.** Without typing anything, files get the names of the PDF setup PDF_TAXONOMY in the model (L-AC-IC-PD-F0141-ARC0-DRG-10101), the same as in the title block. "Insert" offers the names of every PDF setup.
  - Sheet collections (Revit 2025) can be chosen under "Sheets to show" and are named with every sheet. A sheet index works when two collections have the same sheet number.
  - A name in the Excel list is never given to another sheet that only has the same title, or the same number in another collection.
- **"Sandbox_" and the user name are left out** wherever a tool makes a file name from the name of the model, also in PD Export.
- **Color Schemes**: area types are shown by name. Between two area schemes, colors go to the type of the same name; before, types were added that Revit then dropped, and they were counted as added.
- **Context Builder** stays in its own window until the end: Revit no longer opens a preview, a box with hundreds of warnings and a report. The window says what was imported.
- **Fix Angles** also turns reference planes, and says which lines stay as they are at a round angle.
- **Fire Rating Lines** says when lines get a style without FRR in its name, because those cannot be found again to replace or remove them.
- **Warnings of Revit no longer stop a change.** Before, one warning (two areas in one region, for example) took the whole change back without telling why. The change is now made, and the window shows what Revit warned about. An error still takes the change back, and its text is shown.
- **Excel Export**: the list at the left, the first rows of the chosen export in the middle, its settings at the right.
  - The rows appear by themselves. Click a heading to move or remove that column; "Add columns" lists the parameters.
  - An export without an Excel file goes into a workbook called like the model, in Documents. Type or choose another one to change that.
  - New export "with the columns of a schedule": takes over the category and the columns in one step, and says which ones only the schedule itself can work out.
- **Shared Parameters** (Project Setup): one window instead of Bulk Import Shared Parameters and Create Template. It lists what is new, there already or changing. Categories that a parameter has always stay, and so does "vary by group instance", which the older tool switched off.
- **Transfer Standards** (Project Setup): all kinds in one searchable list, from another open model or a link, with what is new or different. Project information is no longer overwritten unseen.
- **Project Upgrader** (Project Setup): lists each file with its version, saves copies to another folder, and has progress and Stop. Originals are replaced only when asked for, and never when Revit had to solve errors on the way.
- **Line Types** (Project Setup, was Add Line Type): every new or changed line pattern and line style is listed first. Lengths in mm or inches are read as such, and Excel is not needed.
- **Levels and Views** (Project Setup): one window instead of Levels Setup, Views Creator and Propagate Views. The levels are set up in a section: it starts with FLOOR 01 at the project origin, + adds a level on top, below or in between, and "Typical" makes a line stand for many floors, such as FLOOR 03-50. Names and numbers follow by themselves, also with FLOOR GR or a mezzanine. Levels that are in the model already become the levels of the drawing, with their plans; the ones without a place are listed before they are deleted.
  - Type a number of floors, heights or a name; every level is listed before it is made, moved, renamed or deleted, and names can be typed over. Before a level is deleted, the window says how many views and elements go with it.
  - Makes floor, ceiling and area plans for the ticked levels, or repeats the views of another level with type, template and settings. Views that are there are not made twice.
- **Type Layers** (Project Setup): one window instead of Export Type Layers, Import Type Layers and Export Materials JSON.
  - Shows old and new layers of every type before an import, and says per type what is wrong. Core, wrapping and decks stay as they are; the older import lost them.
  - Older workbooks still work, also those with thicknesses in feet. Missing materials can be made, replaced or left by category.
- **Mass Values** (Site and Massing): one window instead of Sync Mass and Publish Level Counts. Lists the old and new value for every mass, from masses to their floors or back. IFC numbers are no longer copied to mass floors.
- **Convert Masses** (Site and Massing): one window instead of DirectShape To Mass and Mass to In-Place. Says what is kept and lost, and marks what was converted before. Two parts of the same size no longer become one.
- **Floor Heights** (Site and Massing): one window instead of Fix Floor Heights, with a plan of the points. The unit of the file is found by itself. Floors that were shaped before now get the right heights; the older tool set wrong ones.
- **Random Planting** (Site and Massing): one window instead of Random Tree. The same number gives the same arrangement again, and trees no longer grow with every run.
- **From CAD** (Site and Massing): one window instead of CAD Builder and CAD Line Tool. Tick the layers of a drawing and make masses with random heights from closed outlines, or detail lines with a line style for each layer. Everything is listed first, and earlier masses of the same layers can be replaced.
- **Import Site Data** (Site and Massing): one window instead of Building Importer and QuickOSM Urban. It recognises the file, shows what is in it and where, and updates an earlier import instead of doubling it. Buildings now follow the true north of the project.
- **Color Schemes** (Edit): one window instead of Copy Within Model, Export to Excel and Import from Excel.
  - Every entry is shown with its old and new color before anything changes. Workbooks of the older tool still work.
  - Says which entries Revit keeps because they are in use. Colors that Revit changes by itself on the way are put back.
- **Match Property** (Edit): new window that follows the selection and shows for each value how many elements differ. It no longer copies the IFC number from one element to another.
- **Family Swapper** (Edit): new window that matches types and parameters by name, lists every sheet or element, and says which values would be lost. Names that the new family does not have are asked for in a popup, which opens again with "Match names". One undo step instead of batches.
- **Fix Angles** (Clean Up and Help): one window instead of the Round Angles buttons. It lists walls, grids and other lines that are slightly off, with the angle before and after. Straight grids stay as they are when only one is crooked.
- **Project Cleaner** (Clean Up and Help): one window that lists what can be removed from the model, and which local copies of cloud models and journals can go. Copies and journals that changed in the last 30 days (or as many as you type) stay, and so do the copies of a Revit version that is open; the older Delete Local Files deleted them too. An older copy is ticked also when it holds changes that were never synced, so the window warns about that and asks before it deletes. Temporary files are not touched.
- **Print and Export** (Sheets and Export): one window instead of Print Sheets, Combined Print Set and PD Export.
  - Tick sheets, or choose a sheet set or sheet index, from the open model, its links, other open models or a model on disk. Drag sheets to change their order.
  - Makes a PDF for each sheet, one PDF with all of them and a bookmark for each, and a DWG for each sheet, in one go.
  - Every file name is shown before anything is made, and names that are empty or used twice are marked. Patterns and Excel or csv lists of the older tool still work; missing sheets can be added to a list without touching names that are there.
  - Works sheet by sheet with progress and Stop. One sheet that fails no longer stops the others.
  - Start later stays, now with a tick box for the sync with central that the older tool did without asking.
- **Check Title Blocks** (Sheets and Export): one window instead of Titleblock Updater and Manual Rev updater. It opens with the sheets whose title block is not right, with the old and the new value: scale, true and project north, arrows on or off, and revisions as text. Tick the sheets and correct them in one step.
  - The parameters of the title block are found by themselves, also when a model has several title blocks. They can be chosen by hand under Title block parameters.
  - An arrow that is off on every sheet counts as not used. When the plans of a sheet point in different directions, both arrows go off, as before, and the window says so.
  - Revisions as text fill the columns strictly in order. The older tool could put a later revision before an earlier one. A list typed by hand on a sheet without revisions is left alone.
- **New Sheet from Views** (Sheets and Export): one window instead of Lay Views on Sheet. Views are arranged in the area that other sheets with the same title block use, so the strip with the project data stays free. They snap in line while dragging, and views that overlap or do not fit are marked. Views that are on a sheet already are not listed.
- **Marketing and Key Plans** (Rooms and Doors): one window instead of Make Marketing Views and Make KeyPlans. Choose the suites of an area plan and see every sheet number, name and entry door before anything is made.
  - The entry is the door that really leads out of the suite. The older tool took the nearest door with "entry" in its name, which could be the neighbour's, and turned the plan the other way round when a door was flipped.
  - "Make it again" deletes only sheets that hold nothing but plans made by this tool. The older tool deleted any sheet with that number, and left its views behind.
  - One suite that cannot be made no longer stops the others. Only view templates that fit an area plan are offered.
- **Install QGIS Exporter** (Site and Massing, Import Site): a button of its own to put the QuickOSM Urban exporter into QGIS or update it, in every QGIS profile. Before, it needed a Shift-click on QuickOSM Urban, which nobody could see.
- **Context Builder draws real property lines** ("Lots (property lines)") for Toronto, Mississauga, York Region and Oshawa, from the open data of the city: one shape for each lot in the category Site, with the area, the lot number, and the address where the city publishes it. The window says before the import where they come from and how many there are. A second import replaces them.
- **Options of the older tools that were missing in the new windows are back:**
  - Print and Export: choose a paper size for the PDFs (sheets are fitted, for example A1 on A3) or a PDF export setup of the model; save file name patterns under a name; see, filter and sort by the revision of every sheet; copy the file names for a transmittal.
  - Excel Export: "Add columns" ticks many columns at once and can show only what can be edited. The list of exports can be saved to a file and loaded in another project, also files of the older tools.
  - Mass Stats: load the UK unit mix from an Excel file; the exported sheet Floors shows for every floor whether it counts, with key, areas and units; a saved set also brings back whether linked models are counted.
  - Color Schemes: copy a whole scheme onto another one, with the parameter it colors by and its ranges.
  - Clean Up Sheets and Views: delete only the views of a sheet and keep the sheet; find views by the sheet they are on.
  - Check Title Blocks: one value can fill several parameters ("Also fill"), for title blocks with two arrows or scales. Long revision descriptions get line breaks, so each date stays beside its description.
  - Fire Rating Lines: "No line" for a rating; area plans and structural plans; lines in drafting views can be removed and converted.
  - Fix Angles: "Show" selects the floor, roof, ceiling or wall that a sketch line belongs to.
  - Copy View Filters: tick all shown views at once, and search by kind of view.
  - Key Schedules: column choices can be saved to a file and are offered in the next model.
  - Parking: a button deletes the stalls of a room without placing new ones; stalls on a ramp count with the rooms under them.
  - Doors: leave out doors by words in their type name; type the exact name of a new type; change only the width or only the height.
  - Convert Masses: lists the buildings of the UK import and of the QGIS package too.
- **The help link of every button** opens its page in the new WWPTools chapter of the guidebook.

- Web and UK Context Builder: address, map data, ground heights and building heights now download behind a progress window with **Cancel**, instead of freezing Revit. The import itself shows pyRevit's progress bar.
- **Copy and Renumber** (Sheets and Export): one window instead of Sheet Duplicator, Views Duplicator and Sheets Renumber. It starts with what is selected in Revit, copies any number of sheets or views at once, and shows every new number and name, which can be typed over, before anything changes. A copied sheet keeps its title block, parameters and viewport settings. The older Lay Views on Sheet, which New Sheet from Views replaces, is in Old Tools under Lay Out and Update Sheets (old).
- **Areas** (Rooms and Doors): one window instead of Area Plan Duplicator and Room to Area Boundaries. Makes area plans from rooms or from another area scheme and shows for every level what is there and what will happen. A missing area plan is made. Tags take the type and place of the plan they are copied from.
- **Key Schedules** (Rooms and Doors): one window instead of Import from Excel and Map by Name. The first time, a popup asks which column goes to which parameter; "Match columns" opens it again. It lists every key that is added, changed or deleted, with the old and the new value, before anything happens. It reads the workbook while it is open in Excel and follows when it is saved again.
  - Unused keys that are not in the workbook are deleted only when asked for; the older tool deleted them without a word.
  - Lengths and other values with a unit are read in the unit of the project. The older tool took 2500 as 2500 feet.
  - "Saleable" and "Salable" columns find their parameter. No parameter goes to two columns.
  - Keys by name: one line for each room name, with the key to choose when several fit. Rooms that have another key already stay as they are, unless asked for.
  - Column choices saved by the older tool still work.
- **Parking** (Rooms and Doors): one window instead of Parking Generator and Parking Count. Fills a room or area with stalls and draws the layout while you type, with the number of stalls for both kinds of layout. Several stall types with their own size, and the stalls that are there now can be deleted or kept. The second job writes the number of stalls into rooms or areas, for the open view or the whole model, and lists only what changes.
- **Doors** (Rooms and Doors): one window instead of four buttons. Door marks from room numbers, fire and sound ratings from walls to doors, and new door sizes, several at once. For the whole model, the open view or the selected doors, with every change listed first. Doors that get nothing are counted and can be selected in Revit.
- **Super Editor** (Edit): one window for names, parameter values and worksets, of the selection or the whole model. Every change is listed while you type, and each line can be switched off. It also does what Copy Parameter did (start from another parameter), and says per line why Revit refused a change.
- **Copy View Filters** (Edit): one window instead of three buttons: from any view or template to any number of others. Views whose view template decides the filters are left alone, unless you choose to take the template off.
- **Clean Up Sheets and Views** (Clean Up and Help): one window instead of seven delete buttons. Filter by any project parameter, or list what is not on a sheet; views can go along with their sheet unless another sheet uses them. Revit first tries the deletion and takes it back, so you see everything that would go before you confirm.
- **Fire Rating Lines** (Rooms and Doors): one window instead of six buttons: draw for the selection, the open view or several FRR views, replace, remove, and convert to detail items.
- **Context Builder** (Site and Massing): one window with a map for every country, instead of Web and UK Context Builder. Search an address, type coordinates, click the map or use the project's location; the source of the ground heights follows from the place. The import in Revit makes the same as before, without a preview. The two older buttons stay, marked "(old)"; the new window needs them on the ribbon.
- **Excel Export** (Sheets and Export): one window and one list for schedules and categories, instead of By Schedule and By Category. Saved sets of both tools are in the list without importing, on this PC or shared in the model, and still work in the old buttons. It shows a preview of the rows, says what is missing before you export, writes each workbook once, and leaves Revit free in between. Two exports can no longer overwrite each other on the same sheet. The two older buttons stay, marked "(old)", until the new one has been checked in practice.
- Excel Export: the list is kept in the model by default, so the team shares it. The parameter for it (`! P_STATS_Export_Text` on Project Information) is added by itself at the first save when the model does not have it, with the definition of the office's shared parameter file, or else always the same GUID instead of a new one for every model. A list that is only on this PC is shown and can be saved in the model with one click.
- Excel Export: the ElementId column is filled, where one element matches the row. In the older tools it is always empty, because they ask Revit for something it does not offer (#19).
- **Mass Stats** (Sheets and Export): one window for filters, selection, the UK and the Canada calculation. It is a program of its own, so Revit stays free while it is open; it follows the Revit selection and mass edits by itself, and without Revit it shows the last model it read. The first use downloads the WWPTools app (about 90 MB). The three older buttons stay, marked "(old)", until the new one has been checked in practice.

### Changed
- Windows cannot be made so small any more that their middle part vanishes.

- **No new IronPython.** The buttons of all new windows now run on CPython 3, and a test refuses new IronPython scripts. The older scripts stay on IronPython until their windows are replaced.
- First use of the WWPTools app: it downloads in the background and the tool opens by itself afterwards, so Revit is not blocked.
- A tool that cannot open says so, with the reason. Context Builder did not open at all in the last test version.
- **The ribbon is sorted by what you want to do**: Project Setup, Site and Massing, Sheets and Export, Edit, Rooms and Doors, Clean Up and Help. The most used tools are in the middle. Replaced buttons are together in Old Tools until the new windows have been checked in practice. Keyboard shortcuts to moved buttons have to be set again in Revit.
- Sync Mass: one button. It syncs the selected masses, or asks to sync all when none is selected.
- About: checking for updates, running the updater and reinstalling are now buttons in the About window, which also opens without a model.
- When a tool fails it now says so in one sentence, with the Python details folded away behind **Technical details** and a **Copy details** button.
- Mass Stats (By Filters, By Selection): all result cards are visible when the window opens. The log is hidden until you press **Show log**, and the version number is gone from the title.
- Export to Excel: messages say "Export by Category" and "Export Schedules" instead of "Export2Ex Beta" and "Multiple Schedules Exporter". Saved sets are unchanged.
- Copy Areas uses the shared WWPTools look.
- Mass Stats, new window only: a Canada program line without a category now counts every category (the old window left the line out without saying so), and programs that have no assumptions are named.

### Fixed

- Print and Export: the sheets of a set that Revit fills by itself come in the order of the set. They came in a random order, also as pages of the PDF with all sheets.
- Print and Export: the pictures on a sheet, such as logos, are saved next to its DWG, which needs them. They were left out without a word.
- Found and fixed in the first full test in Revit 2024, 2025 and 2026, before these windows were released:
  - A dialog of Revit can no longer hide behind a window while the tool waits for it. It is answered in the way that changes least, and the window tells what it said.
  - Convert Masses: works when Revit's template folder is the one of a newer Revit on the same PC.
  - Match Property: levels and heights are not part of "Tick all", because copying them moves the elements.
  - Fire Rating Lines: also reads the Fire Rating in the wall type. "NR" and the like count as not rated.
  - New Sheet from Views: starts with the title block that most sheets have, and no longer stops Revit for 40 seconds to find the free part of it.
  - Check Title Blocks: the revision list has revisions with hidden clouds too, as Revit prints them.
  - Floor Heights: no longer reads floors that were never shaped over and over, which emptied Redo in Revit.
  - Warnings of Revit are shown in Mass Values, Convert Masses, Floor Heights, Random Planting, From CAD, Import Site Data and Transfer Standards too.
  - A path that you type is used when you press Enter, in every window.
  - Sheet collections (Revit 2025): the same number can be used in each collection, in Copy and Renumber, New Sheet from Views and PD Export. PD Export gives each of these sheets its own values.
  - Context Builder: an empty answer of an overloaded map server was kept, so the place stayed empty. It is now asked again. Everything you ticked that was not found is named, and it opens at the place of the last import into the same model.
  - Import Site Data: remembers for each model where the buildings go, and says the place before it replaces them.
  - Line Types: a new line pattern that a ticked line style needs is added with it.
  - Type Layers: the export has the material once, in Material: Name.
  - Transfer Standards: says when a type that is here already has other layers.
  - Shared Parameters: what you ticked stays ticked when you change to an Excel list and back.
  - PD Export: available only when a model is open; two greyed-out options that did nothing are removed; the first export folder is on the desktop you see, also when OneDrive has moved it.
- Mass Stats, building keys and unit types:
  - Two building keys or two unit types with the same name stopped the calculation, and Mass Stats did not open again. Such settings now open. Of a building key that is there twice the first line counts, and the window names it. A new line gets a name that is free, and a typed name that exists already is not taken; the window says so.
  - "Add unit type" changed 1B2P when the building key had it already. It now adds a type that is not there yet, with the share that is left to 100%.
  - "Add building key" starts with a building key that the masses have and the assumptions do not.
  - Building keys of the masses that are not in the assumptions are named, as programs are. The line at the bottom says how many mass floors have no building key.
  - When you removed the last building key, the four standard ones came back and the settings for bikes, bins, plant and cars went back to the standard. Now the list stays empty and the settings stay yours.
- Mass Stats: "Write units to" offers only whole-number instance parameters of the masses. Yes/No parameters, Workset and type parameters are gone from the list; masses of one type wrote over each other's number.
- **Mass Stats, saved sets in Revit 2022 to 2024**: a saved set was gone after Refresh, and every save took away the other sets. The sets now stay, and sets that were saved earlier show up again if no later save took them away. This holds for the old Mass Stats buttons too.
- Mass Stats: the first saved set adds the parameter `! P_STATS_Export` to Project Information when the model does not have it. Saving or deleting a set no longer takes away sets that a colleague added in the meantime, and other text in that parameter is not written over.
- **Excel Export deleted a worksheet called "Sheet"** from an existing workbook, also with content. The new window now replaces only the sheet that it exports; the older By Schedule button is unchanged.
- Excel Export, Units: "Feet" always gives feet, square feet and cubic feet, and "Metres" gives metres, square metres and cubic metres. Before, it was the first unit in Revit's list, which could be acres or decimeters. Values without a length, such as angles, come as in the project; before, 45 degrees came out as 0.785.
- Color Schemes: a color typed in the column Color of an exported workbook counts, and text there that is not a color is reported. An export no longer replaces a sheet of your own that is called ColorScheme.
- **Context Builder no longer doubles the site.** When buildings, roads, water or ground of an earlier import are in the model, the window says how many and asks: Replace, Keep both or Cancel. Old elements go only when their new ones are there; what is in a group or has something else on it stays, and the window says so.
- Context Builder: when the ground heights cannot be downloaded, or the model has no toposolid type, the rest is still imported and the window says in plain words that there is no ground. Before, nothing was imported.
- **Context Builder: ground in Canada works again.** The government's server of ground heights has a new address, and the older script could not follow. A server that moves is now followed by itself.
- **Context Builder: right heights in projects whose levels count from a datum**, as at GTAA (Level 1 shows 6.58 m and is at 171.80 m in Revit). Buildings came in 165 m under the roads, and Revit refused the ground. The same is corrected in Import Site Data and for lots.
- **Context Builder: buildings stand on the ground of their own place.** The middle of small buildings was calculated wrong by up to 270 m, so on sloping ground they stood too high or too low.
- Context Builder: ground is switched off in Scotland, Wales and Northern Ireland, because the heights are those of England. The switch "Site parcels" is now called "Lots (property lines)".
- Context Builder: roads, parks and water came in as Structural Foundations when the first floor type of the model was a foundation slab. They are floors now.
- Convert Masses: an in-place mass that was drawn in Revit can be made into a mass family. Comments now say what something was really made from, not "DirectShape" for everything.
- Parking: says when a typed stall width or length is used for several stall types, also for accessible stalls.
- Door marks: a separator without a prefix no longer comes in front of the number, so 101-A is possible.
- Door ratings: "(none)" for the fire or sound rating parameter stays chosen after a run and after Refresh.
- Fire Rating Lines: when a model has several parameters for the fire rating, the one that is filled in is chosen.
- Fire Rating Lines: a wall marked NR, N/A or None has no rating, whatever its type says. Before, it got the line of its type.
- Fire Rating Lines: "Lines to detail items" places nothing where an item is already. With a 3D view open, the window says that a plan, section or elevation is needed.
- Marketing and Key Plans: finds the key plan of a suite again when its number has a character that Revit does not allow in names, such as a colon. Before, it made another one.
- Check Title Blocks: the card "Revision list" no longer says that all is right when no list was checked.
- Fix Angles: a line in a group cannot be corrected by a tool, because Revit answers no tool while a group is open. The row says so and selects the group. A line that stays slightly off axis, such as 0.05°, says that the warning of Revit stays.
- Print and Export: with the automatic names of a GTAA model, a sheet with an empty part in its file name (L-AC--PD) is marked, with the parameter to fill in, and is not exported.
- Clean Up Sheets and Views: the question before deleting names every view that disappears from a sheet you did not tick, also dependent views. Before, only views on more than one sheet.
- Context Builder turned the site the wrong way in projects with an angle to true north, by twice that angle.
- Create Parameter Import Template was missing from the ribbon because of a wrong name in a list.
- **Fire rating lines could get the wrong rating.** The older buttons compared ratings as text, so a 3HR wall could get the 3/4H line style and a 1HR wall the 1.5H one, and the FRR Views button found no style at all. Ratings are now compared as numbers. Check drawings that were made with these buttons.
- Super Editor: renaming rooms, areas or spaces no longer adds the number to the name, and a backslash in the replacement text is kept as it is.
- Renumbering sheets, new window only: A1-100 counts on to A1-101. The older button joined all digits and counted from 1100.
- Door marks, new window only: a door from a corridor to the outside gets the number of the corridor. The older button skipped it.
- New door sizes, new window only: a size that the family does not accept is reported and the type is not made. The older button made the type with the wrong size without saying so.
- Parking, new window only: the layout uses the whole room (the older button left out the last quarter), stalls in corners no longer overlap, columns stay clear of stalls and aisles, and placing twice does not put a second set on top. A room whose stalls are gone gets 0 instead of keeping its old count, and two rooms with the same number and name are both counted.
- Areas, new window only: running it twice updates the areas instead of placing a second set on top, starting again also deletes the old areas and not only their lines, and rooms of other phases are left out.
- Copy Parameter: an empty source no longer writes the word "None".
- **Delete Unused Views** also deleted schedules that are on a sheet. It now leaves them alone.
- Mass Stats, write unit counts: masses in linked models are left out instead of counted as failures, and the message no longer reports success when Revit refused the change.
- Mass Stats CA: Export CSV no longer splits numbers of 1,000 or more over two columns (#18). CSV files exported before this version should be exported again.
- Mass Stats: the last result card of a row no longer wraps because of the scroll bar.
- UK Context Builder: missing building heights are looked up before the import starts, not inside the Revit transaction.
- Build: WWPTools.WpfUI (net8) compiles again on PCs with Revit 2025.5 / 2026.5, using the same Revit API reference package as WWPTools.Export.

## [2.7.1] - 2026-11-20

### Added

- PD Export saved settings: the window now remembers your settings per Windows user in `%APPDATA%\WWPTools\PDExport\settings.json` (export folder, preset and ticked formats, settings folder and the four settings-file overrides, view-set / sheet-set / export-setup names, IFC source, Convert Linked Files and PDF setup name). They are saved automatically when you press Run and when you close the window, and Advanced has **Save settings** (save now) and **Reset to defaults** buttons. The sheet selection from Edit Set is still session-only and is not saved. A settings folder that no longer exists falls back to the default, and an unreadable settings file is ignored with a note in the log.

### Fixed

- PD Export Advanced: the four settings-file boxes (ReNumber rule, PDF naming JSON, IFC JSON, Navisworks XML) now show the default file inside the settings folder when the window opens (in grey), so nothing has to be browsed manually; they follow a changed settings folder until you pick or type a different file (shown in the normal colour), and the x puts the default back. Untouched boxes still use the settings folder at run time.
- PD Export Edit Set: it now starts from the Sheet Export Set name typed under Advanced instead of always PD_ExportSet_Sheets (header and "not in saved set" flags follow that name).
- PD Export NWC: the warnings about Navisworks XML options Revit's API cannot apply no longer read like errors; they now say "NWC exported OK. Setting 'nwexportrevit_embed_textures' = 'true' from the Navisworks XML cannot be applied through Revit's API; the Navisworks exporter's own current setting was used." (short option name, one warning per option).

## [2.7.0] - 2026-11-20

### Added

- PD Export (Sheets > Super Printer > PD Export): one window that replaces the Ideate Automation exports (PD_Export_All). Phase 1 runs on the open model; phase 2 (run from the Revit landing page and batch-open multiple files, including cloud models) is planned. Edit Set (the "Edit Set..." button inside the PD Export window, enabled when Sheet PDF or Sheet 2D DWG is ticked; there is no separate ribbon button): pick which sheets PD Export exports as PDF and 2D DWG. The selection is session-only (kept in memory per model until reset or Revit closes, nothing is saved to the model), always starts from the saved sheet set PD_ExportSet_Sheets, flags sheets missing from that set, and shows in PD Export as "Sheets: custom selection (N sheets)" with a Reset button; the results summary and log state which sheet source was used. Placeholder sheets are skipped. With a search filter active, Select all / Select none change only the rows shown (Saved set resets all rows); Enter in the search box no longer accepts the dialog and Esc clears the box first.
  - Advanced options (same options as the Ideate PD_Export_All task, per run, not saved, defaults unchanged): Coordination / Existing 3D View Set and Sheet Export Set; separate 3D DWG and Sheet DWG export setups (each checked by name before running); per-file pickers with a reset x for the ReNumber naming rule, PDF naming JSON, IFC JSON and Navisworks XML (blank = the file in the settings folder); IFC setup source (the in-project option is shown but disabled until it is verified in Revit); Navisworks Convert Linked Files (starts from the XML value, only changing it overrides); PDF Export Setup name (informational: the Revit API cannot read saved PDF setups); Allow Schema Conflict and Continue and Discard Changes are disabled until phase 2 (opening files). Sheet DWG File Name is not needed: names come from the ReNumber rule.
  - Settings-file rows in Advanced: the hover tooltip now shows "Blank = default file. Effective file: ..." (or says no settings folder is selected).
  - Presets and checkboxes: Submission and Weekly presets tick the formats (editable), plus export folder and advanced view-set / sheet-set / setup names; settings default to `lib/PDExportSettings` (copied from the Ideate scripts).
  - Formats: sheet DWG and PDF, 3D DWG, IFC (IFC4x3) and NWC, with per-model preflight checks (3D_COORD / 3D_COORD_EXISTING view sets, DWG setup, Navisworks exporter installed).
  - Naming: model file names follow the M3D / M3X naming rule and sheet DWG file names follow the ReNumber taxonomy rule (verified against Ideate output) and sheet PDF file names follow the tool-owned `lib/PDExportSettings/PD_ExportSetting_PdfNaming.json` (the Revit API cannot read the saved PDF setup, so edit that file if it changes; pattern `L-AC-IN-PD-F0141-ARC1-DRG-20001.pdf`, with no dash between discipline and sub-discipline via its optional `noSeparatorBefore` list of field names); all naming problems are reported before any export starts. An existing (M3X) model cannot export IFC or 3D DWG, and NWC (coordination) plus NWC (existing) together would share one file name, so both are preflight errors.
  - Repeated warnings in the result summary are collapsed into one line with an (xN) count.
  - Staging and backups: each run exports to a `PD_Export_*` staging folder, validates the files, publishes with a SHA-256 verified copy to `2D_Sheets` / `3D_Models`, and keeps previous destination files under `_previous`.
  - Warnings for API gaps: IFC / NWC setup options and PDF options the Revit API cannot apply are reported as warnings in a per-format result summary instead of failing the run.
  - Navisworks exporter detection asks the Revit API first and falls back to an add-in folder scan; if neither finds it, untick the NWC formats to export the rest.
  - Files Revit writes next to an export (for example images a DWG references) are not published; they are listed in the log and a warning when present.
  - Old `PD_Export_*` staging folders are never deleted automatically; a warning appears when those older than 14 days add up to more than 2 GB.
  - Revit 2025 and 2026 only (net8.0-windows).
  - Launched by a CPython pyRevit button (`#! python3`) that loads `WWPTools.Export.Core.dll` then `WWPTools.Export.dll` from `lib/`.

- QuickOSM Urban exporter accepts an optional QuickOSM building polygon layer. It is exported whole (never clipped to the road extent) into the same package as a `Buildings` category with a `height_m` per footprint. Height comes from an optional building-height column you choose in the QGIS dialog, else OSM `height`, else `building:levels` x 3 m, else a stable pseudo-random 6-8 m. Revit imports buildings as native Mass-category extrusions (DirectShapes) in the category colour; roads remain flat floors. Updates replace the package's masses like its floors.

## [2.6.9] - 2026-11-12

### Added

- QuickOSM Urban Context: Shift-click installs a QGIS Processing exporter; normal click imports its road-only JSON package into native 10 mm floors with separate Urban renderer category types/materials and editable road-name TextNotes. Export includes an explicit projected metric CRS, source CRS/WKT, units and local origin. Repeat imports retain placement across changed export extents, update only owned elements, and preserve unrelated model content. Invalid input and failures leave the previous import intact. Buildings, terrain and decorative line overlays are excluded.
- Urban exports default to the full road layer regardless of screen zoom, with an optional explicit crop. Revit provides a road-group checklist with colours/counts and remembers the previous selection; excluded groups also exclude their road-name text.
- Choose road widths from the QGIS colored-body style frozen at a reference scale, or from OSM physical widths with lane/class estimates. Export records width mode/provenance and the Revit review dialog shows the selected mode.

### Fixed

- Urban context imports remove returning polygon spikes below Revit's geometry tolerance before native boundary validation. This handles valid QGIS polygons with nearly coincident junction edges without requiring a new export or omitting whole road surfaces.

## [2.6.8] - 2026-11-05

### Added

- Import Key Schedule from Excel: standard door-workbook headers now automatically select the requested mappings for Key Name, Door Panel Material/Finish, Frame Material/Finish, Fire Rating (Min.), Temp. Rise, Hardware, PDO, Exit Device, Weather Strip, Thermally Insulated Y/N, and Comments. Fire Rating targets `! S_DOORS_FireRating-Instance_Text`, PDO targets PowerDoorOperator, and Exit Device targets PanicHardware. Matching ignores Excel column prefixes, case and punctuation, and selects parameters available in the current project.

## [2.6.7] - 2026-11-04

### Added

- Export2Ex - By Schedule and By Category: choose local user settings or shared Project Information settings when opening either tool. Local mode stores both tools in `%APPDATA%\pyRevit\WWPTools\ExportSchedules.user.json`, with separate sections for each project and tool, without requiring or creating the export text parameter. The previous storage choice is listed first; existing sets stay in their original storage and can be transferred using Sets file.
- Local export storage uses atomic writes and a shared file lock across Revit sessions. It preserves other projects and tools, reports file errors, and refuses to overwrite invalid JSON.
- Titleblock Updater: separate Reverse rotation controls for True North and Project North. Family angle parameters use clockwise rotation by default; Reverse rotation switches to counterclockwise. Each tab's setting is saved when Remember my choices is enabled.

### Changed

- Import Key Schedule from Excel: Target Type now lists the categories supported by Revit's key schedule API, including Doors, instead of a fixed category list; Supports categories are excluded. Existing category labels and saved mappings are retained. Unsupported saved targets are rejected instead of silently importing into a different category.
- Titleblock Updater: target and visibility parameter selections on all three tabs now default to the current sheet's titleblock family. Matching saved parameter names are retained within that family; other families remain available for manual selection. When no current sheet family has eligible parameters, the existing defaults are retained.
- Titleblock Updater: Project/Construction North uses the assigned scope box's directed top through the view's crop transform, including inherited dependent-view assignments. Unscoped views retain the model's Project North. North angles also account for viewport rotation on the sheet.
- Both north update tabs now inspect every placed plan view. Different Construction North directions or displayed north angles hide both titleblock north arrows using the visibility controls selected on the two North tabs. Different scope boxes with matching directions remain compatible. The report lists affected views, scope boxes, and angles for manual placement of per-view symbols; missing or read-only visibility controls are reported as failures.

## [2.6.6] - 2026-10-30

### Changed

- Import Key Schedule from Excel: selecting a workbook with Browse now loads it automatically. Opening the tool refreshes the previously assigned workbook, including saved paths that use `%USERPROFILE%`.
- Import Key Schedule from Excel: compact source controls and collapsible saved mapping sets give the column mapping table more height. The table fills the remaining window space; Refresh rereads the workbook and Import applies the mapping.

### Fixed

- Excel imports: the shared workbook reader now opens files with read access and allows Excel to keep them open for editing. This avoids sharing-lock errors when reading the last saved workbook and does not require write access to the source.

## [2.6.5] - 2026-10-28

### Changed

- About: the ribbon button now shows the installed release version directly below its name, with the same version in its tooltip. Release publishing keeps this label synchronized with `WWPTools.version.json`.

### Fixed

- Titleblock Updater: corrected the True North vector and fallback angle direction. A True North plan could receive an incorrect titleblock arrow rotation (for example, 269.04 degrees instead of 0 degrees). Angles that round to a full turn now normalize to 0 degrees.
- Added regression checks for the reported Revit view, positive and negative project-location angles, fallback calculations, and near-zero rounding. The corrected calculation was checked read-only in Revit 2025 on sheet 21100: True North 0 degrees and Project North 314.52 degrees.

## [2.6.4] - 2026-10-24

### Added

- Export2Ex - By Category: "Copy from By Schedule sets" (under the sets table) copies sets saved in Export2Ex - By Schedule. Each becomes a "from schedule" set with the schedule's category, visible fields, Excel file and sheet name; Edit then adds more parameters. CSV sets, missing or multi-category schedules and names already in use are listed and skipped
- Super Editor: Element names can now rename Families (all categories), Fill Patterns, Line Patterns, Line Styles, Schedules, Scope Boxes, Text Types, Dimension Types, Filled Region Types and Group Types, and a new "Family names" target renames the families of one category. Line styles fall back to their graphics style because Revit 2024 cannot rename a category directly; a style Revit will not rename is listed as failed

### Changed

- Export2Ex (By Schedule and By Category): a "+ Add set" line under the last row replaces the toolbar Add set button, Load / Save to file are one "Sets file" menu, and the Sheet column moves into the Output lane
- Export2Ex - By Schedule: no more Save button, and Cancel is now Close. Renames, schedule choices, output paths, new sets and deletions are saved to Project Information when the window closes (Close or Export selected), and only when something changed
- Export2Ex - By Category: sheet-name and path edits in the sets table are saved when the window closes (Cancel is now Close)
- Export2Ex - By Category: after an Export from the set editor, the chosen file is remembered on the saved set of that name, so batch export reuses it
- Export2Ex - By Category: output paths are saved and shown like By Schedule's, with the user folder as `%userprofile%` (for example `%userprofile%\DC\ACC Docs\...`), so a set saved by one person points at the same ACC folder for everyone. Paths saved before stay valid and are not rewritten until they change
- Import Key Schedule from Excel: the schedule name box is now a Key Schedule list: the key schedules of the chosen Target Type that are already in the model, then "Add new...". An existing key schedule is selected by default; "Add new..." shows a name box that starts as the Excel file name, always creates a new schedule, and refuses the name of an existing one. The import summary names the key schedule it wrote to
- Bulk Import Shared Parameters: no file picker before the window. It opens with the firm Shared Parameters file (or the file Revit already uses); "Choose another..." in the window changes it

### Fixed

- Shared theme loading (`WWP_uiUtils`): a Revit session that already held an older theme (merged by a compiled dialog, or loaded before WWPTools was updated) kept it, so dialogs using newer theme keys failed to open. The theme file is now merged on top whenever one of the newest keys is missing
- Export2Ex - By Schedule: the Sheet column could show the schedule name (or the half-typed filter) instead of the category plural until Settings was applied again. Picking a schedule read the combo box text before WPF updated it; the label now uses the picked schedule and stays blank until the row names a schedule in the model
- Export2Ex - By Schedule: adding or deleting a set no longer drops unsaved renames and schedule choices in the other rows, deleting a set no longer drops the saved export settings, and a set that lists several schedules keeps them unless its schedule is changed
- Export2Ex - By Category: typed sheet names were lost whenever a set was added, edited or deleted; a set without a sheet name now defaults to its category plural instead of the set name. Choosing a file with another extension in the editor now says so instead of doing nothing
- Import Key Schedule from Excel: changing the Target Type replaced the typed schedule name with the last one used for that type (for example "wwp_Area Key Schedule_ON"), so the import updated that schedule instead of creating the named one

## [2.6.3] - 2026-10-24

### Added

- Room to Area Boundaries: moved from Suite Plan Tools pulldown to a new Area Plan Tools pulldown alongside Area Plan Duplicator
- Room to Area Boundaries: area plan view list now sorts by scheme name, then level elevation (numeric), then view name
- Room to Area Boundaries: added option to delete all existing area boundaries in selected views before processing

### Changed

- All dialogs now share the Landscape Data Manager look: light grey page, white cards with soft borders and 10px corners, a single teal accent, a page title and subtitle, and Fluent-style inputs, check boxes, toggles and scroll bars (shared `FlatTheme.xaml`, compiled and pyRevit copies kept identical)
- Data tables use the LIM table language: related columns sit in pale swim lanes (green for results, blue for inputs), headers show the name over the unit, and numbers are right-aligned
- Buttons: plain buttons are now neutral; each dialog marks its one main action in teal
- Export2Ex - By Schedule: the main window is now a XAML dialog (`BatchExportDialog.xaml`) with a laned sets table (Source: schedule and sheet; Output: file or folder), a toolbar for Add set / Settings / Load / Save to file, and icon buttons for browse and delete; the Settings window is now `ExportSchedulesDialog.xaml`
- Export2Ex - By Category: the main window is now `BatchExportDialog.xaml` with the same table, and each row shows the set's category and field count; the set editor is laid out as Source / Available parameters / Exported columns lanes, with Save set as the main action
- Mass Stats CA results: area columns (GCA, GFA, NSA) and yield columns (units, population, jobs) are grouped in swim lanes with two-line headers and right-aligned numbers
- Ribbon icons: the Area Plan Tools pulldown has its own icon, and Export Materials to JSON no longer reuses the Export Type Layers icon

### Fixed

- Export2Ex (By Schedule and By Category): exporting to a workbook that is open in Excel showed a raw error (`errno 13` / "used by another process"). It now says "The Excel file '...' is open in Excel (or another program)... Close it and try again". Batch export lists the locked set in its summary and carries on with the other sets instead of stopping. `WWP_xlsx.Workbook.save()` no longer swallows the sharing violation and retries through the fallback writer (which deleted the target first); new helpers `WWP_xlsx.is_file_locked()` / `is_file_lock_error()`
- Export2Ex - By Category: Export in the set editor always failed with "Choose an Excel file path" because the editor no longer had a path box. It now checks the category and parameters, then asks where to save (pre-filled with the set's saved path or the last one used); cancelling keeps the editor open
- Text boxes in every dialog were about 10px too tall with their text pushed right: the shared template applied the box padding twice
- Dialogs built on pyRevit `forms.WPFWindow` (Bulk Import Shared Parameters, Family Swapper, Print Sheets, Edit Naming Formats, About) kept pyRevit's control styles because pyRevit merges its own theme into each window; the new `WWP_uiUtils.uiUtils_apply_window_theme(window)` merges the WWPTools theme in last. Bulk Import also loads the theme before parsing its XAML, so it opens in a fresh Revit session
- Built-in OK/Cancel and toggle prompts (`WWPTools.WpfUI` `DialogStyles`) now use the theme's buttons and switches instead of the old blue styles
- Export2Ex - By Category: the WWPTools logo never appeared in the set editor (wrong path to `lib`)
- Export2Ex - By Schedule: removed the unused single-export form whose code referenced controls that no longer existed

## [2.6.2] - 2026-10-21

### Changed

- Update system: ported the LandscapeDataManager updater pattern -- startup and manual update checks now show a Revit TaskDialog with "Download and install when Revit closes" / "Remind me later" / "Skip this version" options instead of a toast notification
- Update system: replaced .bat deferred updaters with a PowerShell installer script that downloads in the background (via BITS Transfer) while the user keeps working, then waits for Revit to close and installs automatically
- Update system: update state (last check time, skipped version) now persists in `%LOCALAPPDATA%\WWPTools\Updates\update-state.json` instead of pyRevit script data

### Added

- Export2Ex: paths under the user profile (e.g. ACC Desktop Connector `DC` folders) are saved and shown as `%userprofile%\...` so saved sets resolve for every user; the token is expanded before export, and typing it manually also works

- `WWP_update_service.py`: new shared update service module (GitHub release check, version comparison, state management, PowerShell installer generation, TaskDialog prompt)

### Fixed

- Import Color Scheme from Excel: theme-based cell fills and their lighter/darker tints are now resolved to RGB in both color override and mapped import modes. Previously, these rows were silently skipped, leaving existing Revit colors unchanged (including the gray `RES_SHAFT_ABOVE-GRADE` and waste chute entries). The Excel reader reloads on each import so the fix is available immediately.
- Super Editor: family renaming now also finds families directly by `Family.FamilyCategory`, so annotation symbol/tag families that have no placed instances (or a null `Family.Category`) are included

- Batch Export dialog (and other dialogs using the shared theme): button text was dark on dark buttons because the global TextBlock style overrode the button foreground; Set Name box text was clipped by oversized padding

- Titleblock Updater and Import Key Schedule dialogs threw `Provide value on 'System.Windows.StaticResourceExtension' threw an exception` on open -- their loose XAML referenced shared theme brushes/styles (`WindowBrush`, `BrandLogoFooter`, `SelectedBrush`, etc.) that weren't defined locally. Fixed by defining the missing resources directly in each dialog's own `Window.Resources`.
- 24 more command dialogs (UK/Web Context Builder, Area Scheme Copy, Copy Color Scheme, Copy Filter x3, Door Fire Rating Wall, Door Type Duplicator, Fire Line, Fire Rating + FRR Mapping, Fire Rating FRR Views, Parking Generator, Parking to Room, Make Key Plan View, Make Views, Export2Ex x2, Sheet Duplicator, Lay Views on Sheet, Delete Unused Views, Combined Print Set, About) had the same latent bug: their scripts loaded loose XAML via `XamlReader` without first calling `WWP_uiUtils.uiUtils_ensure_theme()`, which merges the shared `FlatTheme.xaml` into `Application.Resources`. The dialogs could still open if another theme-loading tool had already run earlier in the same Revit session (masking the bug), but failed when run first. Fixed by adding the missing `uiUtils_ensure_theme()` call before each dialog's XAML load.
- Dialogs using `uiUtils_ensure_theme()` (e.g. UK/Web Context Builder) failed with `open() got an unexpected keyword argument 'encoding'` under IronPython 2.7. `WWP_uiUtils` now reads `FlatTheme.xaml` and loose XAML files via `io.open` instead of the built-in `open`.

### Removed

- Removed orphaned `FireRatingConvertWindow.xaml` (Fire Rating Convert Detail Item) -- unreferenced by any script in the extension.

## [2.6.1] - 2026-08-14

### Fixed

- Titleblock Updater: `_is_angle_parameter()` still missed "Rotation Angle" family parameters (a data type distinct from plain "Angle" that north arrow/key plan rotation parameters are conventionally authored as) after the earlier same-day fix -- the code checked a nested `SpecTypeId.Rotation.Angle` path that doesn't exist in the Revit API; `SpecTypeId.RotationAngle` is its own flat top-level property. Verified against `RevitAPI.dll` for Revit 2024/2025/2026 via reflection before fixing.

## [2.6.0] - 2026-08-14

### Added

- Telemetry: unhandled command errors are now also filed (or updated) as a deduplicated GitHub issue, detected the next time Revit starts (via the existing pyRevit telemetry replay in app-init.py, not in real time) -- via a new, independent reporting endpoint separate from the existing Neon-backed usage log, so a bug reporting outage never affects usage telemetry or vice versa.
- Push Room Numbers to Door Mark: added an optional prefix and separator (`-`, `_`, `.`, `/`), prompted before assignment and applied to every door Mark value. Doors now resolve to the non-circulation room on either side -- if the room a door faces is a circulation/lobby/corridor/car park space, the tool falls back to the room on the other side instead of stamping the door with a circulation room's number.
- Titleblock Updater: the True North tab can now also compute and write a Project North angle onto titleblocks in the same run, with its own target parameter and optional visibility parameter -- opt-in via an "Also update" checkbox next to the Project North parameter dropdown, so existing True-North-only setups and saved settings are unaffected. The "hide on elevation/section" option applies to whichever of True North/Project North visibility toggles are active, and each arrow's hide/skip decision gates on its own visibility toggle and parameter independently. Dialog validation blocks picking the same target parameter for both, so one angle can't silently overwrite the other.

### Changed

- Merged True North Updater and Sheet Scale Updater into a single **Titleblock Updater** tool (Sheets panel > Sheet Updater pulldown), with a tabbed dialog (True North / Scale) so either or both can be run in one pass. Each tab keeps its own sheet list, target parameter dropdown, and visibility options, reorganized into labeled sections (with a further True North / Project North subsection split) so related controls are visually grouped instead of one long flat stack of checkboxes.
- Bulk Import Shared Parameters: added a multi-select parameter picker and a selected-row bulk editor for Instance/Type, Parameter Group, and Category. Bulk edits fill missing values only by default, with an option to overwrite existing selected-row values.
- Import Key Schedule: added an Excel worksheet selector. The chosen sheet is remembered, and the importer requires reloading whenever the workbook path or sheet changes so mappings cannot be applied to stale data from another tab.
- Import Key Schedule: added an editable Schedule Name field, and Export Setting/Import Setting now also carry the source Excel file path, selected sheet, and schedule name (not just the column mapping), so a saved setting file can restore the full setup on another machine or project.
- Super Editor: the Preview & Apply report is now an interactive checklist instead of read-only text. Every planned change gets its own checkbox (checked by default), with Select All/Select None buttons, so you can exclude specific elements from a batch without cancelling the whole operation. Skipped (invalid/conflicting) items remain a read-only list. Family renames (from "Also rename family name") appear as their own checkable section.

### Removed

- True North Updater and Sheet Scale Updater pushbuttons removed -- replaced by Titleblock Updater (see Changed and Added).

### Fixed

- Titleblock Updater: the True North target parameter dropdown could show only one candidate even when a titleblock family had several angle parameters. `_is_angle_parameter()` returned as soon as the modern `GetDataType()` check ran, whether it matched Angle or not, so it never fell through to the legacy `ParameterType.Angle` check for parameters the modern check missed. Fixed to only return early on a match, so the legacy check is still tried otherwise.
- Error reporting service: the "match found" branch in report-error.js no longer throws if a GitHub issue's body is null/absent -- introduced a single `body` local (`existing.body || ''`) used consistently for both the marker match and the marker replace.
- app-init.py: the telemetry replay loop now respects the user's telemetry opt-out (`WWP_telemetry.is_telemetry_enabled()`) before sending the usage-log worker post or the deduplicated error report; the local debug log write remains unconditional since it never leaves the machine.

## [2.2.0] - 2026-07-03

### Added

- Mass Stats CA: new tool under the MassStats pulldown for Canadian/Toronto projects. Reads mass floor areas from selected mass elements; auto-discovers program combinations from up to three user-selected Revit parameters (e.g. Program, Mass Category, Mass Name) whose column header labels are editable; reports GCA (raw Revit area), GFA, NSA, unit counts, population and jobs -- total and by program. Supports up to 5 grouping parameters with subtotals; repeated group values are suppressed (shown only on change) with a blank spacer row after each subtotal. Settings (ratios per classifier combination) saved to AppData XML and also embedded in the Revit project via ExtensibleStorage so they sync with the model during cloud/central worksharing.
- Mass Stats (UK): fixed numbers in the MASS SETTINGS right panel being clipped in the BoH section. Removed WPF local height/padding overrides from dynamically created TextBoxes so the FlatTheme minimum height (34px) takes effect.

- Super Renamer: renamed "Element names" option to "Element names (Views, Sheets, Rooms...)" and added hover tooltips to all Rename dropdown options so users can tell at a glance which option covers views, sheets, levels, etc.
- Super Renamer: merged "Family names" into "Type names" as an "Also rename family name" checkbox, so types and their parent family can be renamed in one pass. Family renames appear in the preview and results separately.
- Super Renamer: category dropdown now includes families that are loaded but have no placed instances (e.g. Doors, Windows), and filters out internal `<...>` Revit categories.
- Super Renamer: instance/type parameter modes now include Sheets and Views in the category list, and include Annotation categories (e.g. Title Blocks) alongside Model categories.
- Super Editor: added "Assign workset" as a new target mode -- reassign placed instances in a category (or the current selection) to a different user-created workset, with the same preview/apply flow used for renaming. Only appears in workshared documents.
- Super Editor: the preview report for parameter value changes (instance and type) and workset assignment now shows the owning element's name alongside each old -> new value, so identical value changes across many elements can be told apart.

### Changed

- Renamed "Super Renamer" to "Super Editor" (by Category / by Selections) to reflect parameter and workset editing beyond simple renaming.
- Super Editor: expanded the pulldown tooltip to describe all three capabilities (renaming, parameter editing, workset assignment) instead of just renaming.

### Fixed

- Propagate Views To Levels: fixed `ImportError: Cannot import name Process` crash when opening the level picker. The `from System.Diagnostics import Process` import was outside the try/except guarding its usage, so on environments where that import fails it crashed instead of falling back gracefully -- moved the import inside the try block, matching the pattern already used in `WWP_uiUtils._get_owner_handle()`.
- Super Renamer: "Type names" returned no results for loadable families (Doors, Windows, etc.) because `OfCategoryId + WhereElementIsElementType` can silently return empty in IronPython 3. Added a `OfClass(DB.FamilySymbol)` fallback with integer-based category ID comparison. Also replaced `cat.CategoryType in (...)` tuple checks with explicit `==` comparisons for IronPython 3 enum reliability.
- Super Renamer: added a third-stage fallback to "Type names" collection that scans `DB.Family` objects by category name string and collects types via `GetFamilySymbolIds()`. This is immune to `ElementId` comparison issues in IronPython 3 and ensures loadable families like Doors are always found.
- Super Renamer: fixed `_get_name()` to fall back to `SYMBOL_NAME_PARAM` / `ALL_MODEL_TYPE_NAME` built-in parameters when `element.Name` raises `AttributeError`. Root cause: `DB.Element.Name` has no getter (`CanRead=False`) for `FamilySymbol` in this IronPython 3 / Revit build -- the property is write-only. The setter (`element.Name = ...`) continues to work and is unchanged.

### Removed

- Rename Param Value (by Category) and Rename Param Value (by Selections) ribbon buttons removed -- Super Renamer now covers all their functionality plus type params, auto-load, and the full category list.
- Super Renamer: parameter list now loads automatically when the category changes in param mode -- the "Load Params" button has been removed.
- Import Key Schedule: added **Door Key Schedule** as a third target category alongside Area and Room. The `resolve_schedule_target` function now uses an indexed lookup table (`_TARGET_MAP`) instead of a hard-coded if/else, making future category additions a one-liner.

### Fixed

- Import Key Schedule: replaced non-ASCII em dash in a source comment that caused IronPython to fail importing the script.

## [2.1.0] - 2026-06-23

### Added

- Renumber Sheets: added **ISO 19650 mode** checkbox. When checked, the "Starting Number" field is replaced by a single **Pattern** field. Type the full sheet number with the segment to increment wrapped in brackets - e.g. `515T[200]D1`. The tool increments only that bracketed segment, leaving the surrounding characters fixed. Example: selecting 12 sheets and entering `515T[200]D1` renumbers them `515T200D1` to `515T211D1`.

### Changed

- Family Swapper: now works with all loadable family categories, not just Titleblocks. The family dropdowns are populated from every `FamilySymbol` in the document, and auto-detection from selection works for any `FamilyInstance`.

### Fixed

- Super Renamer: replaced non-ASCII em dash characters in two UI strings that caused IronPython encoding errors.
- Renumber Sheets: added pre-flight check — target sheet numbers are validated against all unselected sheets before the transaction starts, preventing a mid-rename rollback when a new number conflicts with an existing sheet.
- Renumber Sheets: added no-op guard — if the pattern or starting number generates the same sheet numbers as the current selection, the tool now shows a clear error explaining what to enter instead of silently committing an invisible rename.
- Renumber Sheets: two-pass rename now uses an index-based `_tmp_{n}` temp name instead of `_renumber_tmp_<original>`, eliminating length-overflow risk on long sheet numbers.
- Renumber Sheets: regex in ISO 19650 parser was greedy and would pick the **last** bracket group when a pattern contained multiple (e.g. `[100]T[200]D1` would have incremented `[200]` incorrectly). Fixed with non-greedy match to always pick the first bracket group.
- Renumber Sheets: guard checking for the UI helper function was checking the wrong function name, so a stale DLL would crash with `AttributeError` instead of showing a friendly reload prompt.
- Renumber Sheets: `build_new_numbers` had a dead `reference_list` parameter that callers were passing, believing conflict-checking was happening. Removed the parameter; no conflict-checking was ever implemented.
- Renumber Sheets: `result.Iso19650Mode` access in `WWP_uiUtils.py` is now guarded with `getattr(..., False)` so a stale in-process DLL does not crash on tool launch.
- Renumber Sheets: `__main__` block now pre-loads the UI object before the try block so the error alert is available even if `load_uiutils()` itself is the failure source. Added telemetry tracking.
- Family Swapper: auto-detection from selection now only fires when all selected `FamilyInstance` elements share the same family — a mixed selection no longer pre-populates the wrong source family.
- Family Swapper: `_run()` now reuses the type-ID map built at dialog open instead of issuing a redundant `FilteredElementCollector` query on every Run click.
- Import Key Schedule: `_elem_id_int` fallback branch used `.Value` (Revit 2024+ attribute) instead of `.IntegerValue`, causing `AttributeError` on Revit 2023 and earlier.
- Import Key Schedule: replaced the schedule-probe transaction in `_get_schedulable_parameter_options` with a transaction-free `doc.ParameterBindings` lookup. The old probe created a temporary `ViewSchedule` inside a `DB.Transaction` and rolled it back, which corrupted Revit's undo stack and made the import operation non-undoable.

## [2.0.1] - 2026-06-22

### Changed

- Parking Count in Room: now also collects areas (OST_Areas) from the active view, so the tool works in area plan views as well as floor plan views. The dialog list and result report use "rooms/areas" terminology.
- Parking Count in Room: target parameter dropdown is now restricted to text (string) parameters only.
- Parking Count in Room: added a **Parking families to include** multi-select list (pre-populated from the view). A text box and **+ Add** button let users include families not currently visible. Only selected families contribute to the count.
- Parking Count in Room: replaced the always-on type-source combo with an **Include parking type breakdowns** checkbox. When unchecked, the tool writes just the total count. When checked, a Type parameter combo appears and the written value becomes a multi-line breakdown ("TypeA: 3\nTypeB: 2\n\nTotal: 5").

## [2.0.1] - 2026-06-26

### Fixed
- Update WWPTools: structural-change updates no longer attempt a pyRevit hot-reload, which caused a `'The name already exists: MatchProperty'` ribbon error when updating from older versions. Users are now prompted to restart Revit instead, which is the only reliable way to rebuild the ribbon cleanly.

## [2.0.1] - 2026-06-18

### Changed
- Import Key Schedule, Export to Excel/CSV: file paths saved to config now store `%USERPROFILE%` in place of `C:\Users\<username>` so settings are portable across user accounts. Paths are expanded back via `%USERPROFILE%` when the dialog reopens.
- Export to Excel/CSV: if `! P_STATS_Export_Text` is absent from Project Information, the tool now prompts the user to select any existing writable text parameter as the saved-sets store instead. The chosen parameter is remembered per project. Previously, the tool silently returned empty sets on read and attempted to auto-create the parameter on write.
- Export2Ex Beta: moved the Delete button from the bottom toolbar into each row, next to the Edit button. Each set can now be deleted directly without checking a checkbox first.
- Export to Excel (both tools): added **Save Settings...** and **Load Settings...** buttons to the batch/manage dialog. Save Settings exports all saved sets to a portable `.settings` JSON file; Load Settings imports them and merges into the project, allowing settings to be shared across projects or team members.
- Export2Ex Beta: redesigned main dialog to match the by-schedule workflow — removed the Saved Set dropdown and Excel file path from the top; added editable **Set name** field; **Batch Export** button replaced by **Save** which saves the current configuration under the given name. File paths are managed per-set in the Manage Sets dialog.
- Export to Excel (by schedule): completely redesigned as a single **Batch Export** primary interface. Each row shows an editable Set Name, a **Schedule** dropdown with live contains-filtering (type any substring to narrow), a read-only **Sheet Name** preview, and File Path. Inline **Export** and **Delete** per row replace the old Edit button. Footer: **Settings** (export mode, header toggles, CSV options, use-category-as-sheet-name defaults to on), **Add Set**, **Save** (persists all row edits to Project Information), **Export Selected**, **Cancel**. The separate configuration dialog is no longer shown on tool launch.

### Added
- Update WWPTools: converted the updater into a pulldown with three commands: **Update WWPTools**, **Generate Updater Manually**, and **Force Updater**.
- Update WWPTools: added **Generate Updater Manually** to create and launch the external updater batch file regardless of the detected update condition.
- Update WWPTools: added **Force Updater** to prepare a fresh git clone with pyRevit's bundled git support, launch a visible batch window, wait for Revit to close, delete the installed extension folder, move the prepared clone into place, verify `.git`, and clean temporary marker files.
- GitBook: added Update WWPTools subpages for the normal updater, manual updater generation, and force updater workflows.

### Changed
- Update WWPTools: normal updates now classify incoming changes before updating. Existing non-DLL file edits update without reloading pyRevit; file/folder structure changes update then reload pyRevit; DLL changes generate and launch a batch updater that waits for all Revit processes to close.
- Update WWPTools: no-Git machines now use a PowerShell GitHub ZIP fallback for standard installs and updates instead of relying on `pyrevit.exe extend`.
- Force Updater: the batch window now appears before clone preparation, shows preparation status while pyRevit downloads the fresh clone, and only asks users to close Revit after the temp clone is ready.

### Fixed
- Update WWPTools: repair flow now detects when `WWP_Revit_WWPTools.extension` exists as a file instead of a folder and replaces it cleanly.
- Force Updater: no longer requires Git for Windows; the real git clone is created by pyRevit before Revit closes, then moved into place by the batch.

## [2.0.1] - 2026-06-17

### Changed
- Print Sheets: Naming Format editor replaced drag-and-drop tag panel with categorised clickable tag buttons (Sheet, Revision, Project, System) and dropdown pickers for Sheet, TitleBlock, Project Info, and Global parameters — dropdowns are populated from the open model at dialog load time and are also editable for custom parameter names.
- Print Sheets: Naming Format editor now has a "Create" button (alongside Duplicate and Delete) to start a new blank format from scratch.

### Fixed
- Combined Print Set: PDF merge error now reports the actual WWPTools.IO failure reason alongside the fallback pypdf error instead of only showing "invalid syntax".

## [2.0.1] - 2026-06-15

### Added
- Export2Ex (by Category): categories and parameters from Revit linked files are now included — the category list and parameter sampling both scan all loaded linked documents in addition to the host model.
- Export2Ex (by Category): Units selector ("Project units" / "Internal (feet)") — defaults to project units so length/area values now export in the document's display unit instead of always imperial feet.
- Export2Ex (by Category): "Id -- always exported" shown as a permanent first entry in Selected Properties so it is always visible that the Id column will be present in the export.

### Changed
- Export2Ex (by Category): dialog layout redesigned — sheet name and file path moved to top, mode selector replaced with a "Category From Schedule" checkbox toggle (By Category is now the default), source list given its own full-width section, Available Parameters and Selected Properties are equal-width side-by-side panels, Move Up/Down buttons moved to the centre column alongside Add/Remove.
- Export2Ex (by Category): "Linked properties" panel renamed to "Selected Properties".
- Export2Ex (by Category): tool pushbutton folder renamed from `export2ex_beta` to `export2ex_byCategory`.

### Fixed
- Export2Ex (by Category): categories and schedules in the source list were displaying as "IronPython.NewTypes.System.Object_1$1" instead of their names.
- Export2Ex (by Category): read-only parameters no longer display in grey — label and tooltip still indicate read-only status.

## [2.0.1] - 2026-06-12

### Changed
- Sheet Scale Updater: Target Parameter dropdown now groups parameters by titleblock family name, with a bold family header and separator between groups — prevents parameters from a different titleblock family appearing as if they apply to all sheets.
- True North Updater: same grouping applied to the Target Parameter dropdown.

## [2.0.1] - 2026-06-11

### Changed
- All tools: removed version number from tooltip text in all bundle.yaml files.

### Fixed
- Renamer (param_value_renamer_common.py): replaced em dash with ASCII hyphen on line 453 to fix IronPython SyntaxError (non-ASCII character '\xe2').

## [2.0.1] - 2026-06-08

### Added
- Export to Excel (Beta): **Batch Export manager is now the primary screen** — launching Export2Ex Beta opens the set manager directly. Add, Edit, and Delete buttons let you create or modify sets without leaving the manager; clicking Add or Edit opens the full config form. Clicking Export Selected runs the batch export.
- Export to Excel (Beta): **Batch Export** button — select multiple saved sets and export them all in one click. A table shows **Set Name**, **Sheet Name** (editable inline), and **File Path** columns; each row has a **...** button to choose or change the output file. Path and sheet name changes are written back to the project so they persist for future runs. If the `! P_STATS_Export_Text` parameter does not exist it is created automatically.
- Export to Excel (Beta): **excel_path** is now saved as part of each named set, so each set remembers its destination file across sessions. Loading a saved set restores the file path into the Export dialog.
- Export to Excel (Classic): added **Use Category as Sheet Name** toggle — when enabled, each exported sheet is named after the schedule's Revit category pluralised (e.g. "Parkings", "Areas", "Walls") instead of the full schedule view name. Multiple schedules with the same category get `_1`, `_2` suffixes as normal.
- Export to Excel (Classic): **per-set destination path** — the Excel file path and CSV folder are now saved as part of each named set so each set always exports to its own file.
- Export to Excel (Classic): **Batch Export** button — select multiple saved sets and export them all in one click; each set uses its stored destination path. A summary reports how many succeeded and lists any skipped sets with the reason.
- Export to Excel (Classic): Batch Export now shows a table with **Schedule Name**, **Sheet Name**, and **File Path** columns. Each row has a **...** button to choose or change the output file path before exporting. Unchecking a row skips that set. Path changes are written back to the project saved sets so they persist for future runs. If the `! P_STATS_Export_Text` parameter does not exist on the project, it is created automatically.

### Changed
- Export to Excel (Classic): **Excel file path** moved above the Search schedules field (below Saved set) so it is always visible without scrolling.
- Export to Excel (Classic): **CSV output options** (CSV folder, delimiter, text qualifier, quote all fields) are now hidden when Excel mode is selected and only appear when CSV mode is active.

### Added
- New compiled I/O layer (`WWPTools.IO`): a Revit-free C# DLL bundling Excel (ClosedXML) and PDF (PdfSharp) so file I/O runs in engine-agnostic compiled code instead of CPython-only Python libraries. All dependencies are ILRepack-merged into a single self-contained DLL per target framework (`lib/WWPTools.IO.net48.dll`, `lib/WWPTools.IO.net8.0-windows.dll`).

### Changed
- Excel **writing** now routes through `WWPTools.IO.ExcelService` (ClosedXML) for all four exporters — **Export to Excel (Classic)**, **Export to Excel (Beta)**, **Export Type Layers**, and **Copy Color Scheme** export. Appending into an existing workbook now preserves the styling/formulas/charts of sheets the tool doesn't touch (the native writer kept only values). If the DLL is unavailable the tools fall back to the native writer, so writes never fail hard. Excel **reading** continues to use the native in-process reader.
- Super Printer (Combine PDFs) now merges via `WWPTools.IO.PdfService` (PdfSharp), falling back to the bundled `pypdf` if the DLL is unavailable.

### Fixed
- Import Color Scheme from Excel: importing into a scheme that colors by a different parameter type no longer crashes with a raw Revit traceback (`...whose storage type is different with the scheme. Parameter name: colorFillData`). The merge now detects the target scheme's value type, skips new entries whose type doesn't match, applies the compatible ones, and folds a plain-language warning listing what was skipped into the final success message. If `SetEntries` still rejects the batch (e.g. an empty target scheme), the tool shows the same warning instead of terminating. The rejection is detected by the API parameter name (`colorFillData`), not the English message text, so it also works on non-English Revit installs, and both the initial and post-regenerate `SetEntries` calls are guarded.
- Import Color Scheme from Excel: fixed a crash that closed Revit every time the tool ran. `_elem_id_int()` called itself unconditionally, causing infinite recursion / `StackOverflowException` (which .NET cannot catch, so it terminated the process). It now reads `ElementId.Value` (Revit 2024+) / `IntegerValue` (2023-) directly.
- Excel tools on pyRevit 6.4: fixed "openpyxl is not available / module is not callable". openpyxl is a CPython-only library and cannot import under IronPython, but pyRevit 6.4's CPython engine breaks the WPF event delegates these dialogs rely on — so neither engine worked. Added `lib/WWP_xlsx.py`, a native .NET (`System.IO.Compression` + `System.Xml.Linq`) `.xlsx` reader/writer that mimics the slice of the openpyxl API these scripts use, so they stay on IronPython (delegates work) with no openpyxl dependency. Affected tools now using it: **Import Key Schedule from Excel**, **Import Type Layers**, **Export Type Layers**, **Export to Excel (Classic)**, **Export to Excel (Beta)**, and **Copy Color Scheme** (import/export, including reading cell fill colours). Notes: date cells are read as their raw Excel serial number rather than a formatted date; appending into an existing workbook preserves the cell values of pre-existing sheets but not their original styling/formulas/charts; `.xlsm` macros are not preserved on save.
- Mass Stats CSV export was already IronPython-safe (uses the `csv` module, not openpyxl) and is unaffected.
- Export to Excel (Classic + Beta): saved sets were silently failing to persist in the project. Parameter creation and value write are now combined in a single transaction with `doc.Regenerate()` between binding creation and the `LookupParameter` call, fixing the stale-reference issue on first use. Classic now also shows an alert if writing fails instead of silently discarding the save.
- Export to Excel (Classic + Beta): fixed namespace collision — Classic was misreading Beta's saved sets (and vice versa) because the legacy-data fallback in `read_saved_sets` and `_looks_like_legacy_saved_sets` only checked for its own namespace key. Both functions now check all known namespaces (`export2ex`, `export2ex_beta`, `mass_stats`) before falling back to legacy mode.

### Fixed
- Add Line Type: replaced wildcard `from Autodesk.Revit.DB import *` with explicit symbol imports to reduce first-click load overhead.

### Added
- Renamed "Duplicate Views For Level" to **Propagate Views to Levels**. Fixed P-level view naming (views now carry the full target level name, e.g. "LEVEL P1", instead of losing the "P" prefix). Fixed ceiling plan / floor plan collision: tracking is now per view type so both can be created with the same name.
- Level Setup: existing levels are now renamed to the canonical FLOOR XX format when their elevation is updated (e.g. "Level 1" becomes "FLOOR 01"). Avoids name collisions by excluding the level's own current name from the uniqueness check.
- Level Setup: diagram now draws L1 (or L00) nearest the ground line and the highest floor at the top, matching a real building section orientation.
- Level Setup: added "Numbering Convention" toggle — choose L01/L02 (North America) or L00/L01 (UK/Europe). The dialog labels, live section diagram, and Revit level names all update accordingly. Levels are created as FLOOR 00, FLOOR 01... in UK mode.
- Level Setup: redesigned input dialog with two-column layout — structured form (Above Ground / Underground sections with inline label + value rows) alongside a live building cross-section diagram that updates in real time as you type. Floor slabs, level labels (L1, L2… / P1, P2…), and height annotations are drawn dynamically on a sky/earth canvas.
- Update WWPTools: split update strategy for DLL-containing updates. Python/config files that changed are now updated in-place immediately (no restart needed), and pyRevit reload is offered. DLL files get a one-click `UpdateWWPTools.bat` written to `%LOCALAPPDATA%\WWPTools\PendingUpdates\` — Explorer opens to it automatically. Close Revit, double-click the script. No git CLI? The bat falls back to PowerShell zip download from GitHub (DLLs only; run Update once more after to sync the git record).
- Mass Stats: status bar now shows "Calculating..." immediately when a refresh is triggered (Refresh button or auto-refresh debounce), giving instant feedback on slow or linked models.
- Mass Stats: Delete Set now requires confirmation before removing a saved set (the action is non-undoable).
- Mass Stats: "Write units to mass" button is now disabled until a write target parameter is selected; enables automatically when a parameter is chosen.
- Mass Stats: "Export CSV..." button exports one row per mass floor to a CSV file. Columns include all string parameters found on the mass floor and its parent mass (in priority order: Mass ID, Building ID, Block, Program, Site, then alphabetical), plus fixed columns for Level, Design Option, area, and — for rows that match the current filter — GIA ratio, NIA ratio, GIA sqm, NIA sqm, estimated total units, and unit-type breakdown (Studios through 4-Bed+). Opens a Save dialog; the file is UTF-8 with BOM for Excel compatibility. Works in both By Filters and By Selection modes.

### Fixed
- Mass Stats: all hardcoded hex colour values in XAML replaced with theme token references (`SurfaceBrush`, `AccentSoftBrush`, `DangerBrush`, `DangerSoftBrush`, `TextBrush`) — error panel and accent card were visually mismatched against the rest of the UI.
- Mass Stats: `FontWeight="Medium"` on the Button base style in `FlatTheme.xaml` changed to `SemiBold`; `Segoe UI Variable` has no weight-500 face so all buttons were silently rendering at Normal weight.
- Mass Stats: filter row labels ("Parameter", "Operator", "Value") now use the `MutedBrush` theme token instead of `Brushes.Gray` (#808080 vs the theme's #5F7185).
- Mass Stats: combo boxes (`CboSavedSet`, `CboMixParam`, `CboWriteParam`) no longer override `Height="28"` — they now use the theme's `MinHeight="34"` and render at the same height as adjacent buttons.
- Mass Stats: removed the unused `CardValueLarge` XAML style (dead code, was never applied).
- Mass Stats (By Filters): removed UTF-8 BOM, box-drawing characters, and Unicode arrow from script — IronPython defaulted to ASCII and raised `SyntaxError: Non-ASCII character` at parse time, preventing the tool from loading.
- Mass Stats (By Filters, By Selection): DLL loader now selects `net8.0-windows.dll` for Revit 2025+ and `net48.dll` for Revit 2024 and earlier, matching the pattern used by other WPF tools; previously `net48.dll` was always loaded first regardless of Revit version, causing type-resolution errors on Revit 2025+. Switched to `clr.AddReferenceToFileAndPath` where available.
- Mass Stats: `_isExecuting = true` is now set before `_refreshQueued = false` in the external event handler, closing a race window where a `DocumentChanged` event could permanently block all future dashboard refreshes.
- Mass Stats: dashboard now auto-refreshes after Save Settings, Save Set, and Delete Set operations; previously the display stayed stale until the user manually clicked Refresh.
- Mass Stats: `GetElementIdValue` now returns `long` instead of `int`, preventing silent overflow for large Revit 2025+ element IDs (> 2 billion) that corrupted selection-scope filtering in By Selection mode.
- Mass Stats: `GetDesignOptionSetName` now constructs `ElementId` from `(long)param.AsInteger()` to be compatible with the Revit 2025+ API where the `ElementId(int)` constructor was removed.
- Mass Stats: `GetFloorAreaFt2` generic fallback now requires an exact "Floor Area" name match instead of a substring `Contains("area")` check, preventing false matches against custom parameters like "Fill Area" or "Surface Area" that would silently produce wrong GEA totals.
- Mass Stats: removed unreachable `switch(p.StorageType)` block in `WriteUnitCountsToMass` — the preceding guard already ensures `StorageType == Integer`, making the switch and its dead `default` branch unnecessary.

### Changed
- Bundled `openpyxl 3.0.10` and `et_xmlfile 1.1.0` into `lib/` (pure-Python, no C extensions). The 5 previously CPython-only scripts (`ExportTypeLayers`, `ImportTypeLayers`, `Export2ex`, `Export2exBeta`, `Key Schedule`) have had their `#! python3` engine headers removed and now run under IronPython using the bundled library. No Python installation required on team machines — the packages are distributed automatically via the extension's git update.
- Family Swapper: source family is now auto-detected from the current Revit selection (falls back to first available family); target family is a sorted dropdown of all titleblock families in the model; type mapping rows now use `DataGridComboBoxColumn` dropdowns populated from each family's types, with auto-matching by name on family change; parameter mapping rows now use editable `DataGridComboBoxColumn` dropdowns populated by the Discover button.
- Rolled back 10 scripts from `#! python3` (CPython) to IronPython by removing the engine header — pyRevit 6.4 does not support `forms` under CPython. Scripts that remain on CPython are those with a hard `openpyxl` dependency: `ImportTypeLayers`, `ExportTypeLayers`, `Export2ex`, `Export2exBeta`, `Key Schedule`. Rolled-back scripts: `Add Line Type`, `SetupLevel`, `DuplicateViewsForLevel`, `CreateViewsFromLevel`, `WipeDataExchange`, `massstats-byfilters`, `massstats-byselection`, `Push Room Numbers to Door Mark`, `ukcontextbuilder`, `webcontextbuilder`.
- UI theme overhaul (`FlatTheme.xaml`): rounded corners on TextBox, ListBox, ComboBox, and ListBox; blue focus ring on text inputs; pressed state on buttons; modernised CheckBox and RadioButton with custom templates; GroupBox chrome replaced with clean card-style header; slim 6 px scrollbars with pill-shaped thumbs; dark tooltip style; DataGrid row hover highlight; ListViewItem hover/selection added. Font upgraded to `Segoe UI Variable` (Windows 11) with `Segoe UI` fallback.
- `MatchPropertyWindow.xaml`: removed `FontFamily="Arial Narrow"` override so the window inherits the theme font.

### Fixed
- Family Swapper: added "Set target" button next to the target family dropdown; clicking it discovers parameters without requiring a placed instance of the target family -- both instance and type parameters are read from `doc.ParameterBindings` filtered to the source family's actual category (not hardcoded to `OST_TitleBlocks`), so the tool is not limited to titleblocks. All element collectors in `_run`, `_instances_of_family`, and `_discover_click` now use `OfCategoryId(_src_cat_id)` instead of `OfCategory(OST_TitleBlocks)`. Target type ID resolution now filters by target family name in addition to type name, preventing accidental matches when source and target families share type names. Type parameter writes during run are now skipped with a post-run notice (writing type params would silently affect all instances sharing that type, not just the current sheet). Previously the target parameter column was incorrectly showing source family parameters because `Discover` matched target types by name across all families rather than by family. Parameter discovery and run now also include type parameters in addition to instance parameters; the run step falls back to writing type parameters when the target instance parameter is not found.
- `FamilySwapper-script.py`: replaced three em dash characters (`\xe2\x80\x94`) with plain hyphens — IronPython defaults to ASCII and raised `SyntaxError: Non-ASCII character '\xe2'` on load.
- `FamilySwapper-script.py`: added `clr.AddReference('PresentationFramework')` before the `System.Windows.Controls` import — IronPython raises `ImportError: No module named Controls` without it.
- `ukcontextbuilder-script.py`, `webcontextbuilder-script.py`: added `clr.AddReference` calls for `System`, `System.Xml`, `PresentationFramework`, `PresentationCore`, and `WindowsBase` before the `from System.*` imports — IronPython does not auto-load these assemblies unlike CPython/pythonnet.
- `ExportTypeLayers`, `ImportTypeLayers`, `Export2ex`, `Export2exBeta`, `Key Schedule`: added `clr.AddReference('System.Xml')` (and `import clr` where missing) immediately before each lazy `import openpyxl` call. IronPython's `xml.etree.ElementTree` internally uses `System.Xml.XmlReader`; without an explicit reference the runtime raised `ImportError: Cannot import name XmlReader` on first use.
- `Export2ex`, `Export2exBeta`, `Key Schedule`: moved `clr.AddReference('System.Xml')` to the top of each script (right after `import clr`) so it runs before the WPF dialog loader calls `from System.Xml import XmlReader`. Previously the reference was only added inside `export_to_excel` / `read_workbook`, which runs after the dialog — causing `ImportError: Cannot import name XmlReader` on every launch.
- Patched all 19 f-strings, 1 underscore numeric literal (`1_000_000` in `utils/datetime.py`), and 1 module/class name collision (`xml/functions.py`: changed `from et_xmlfile import xmlfile` to `from et_xmlfile.xmlfile import xmlfile` to avoid IronPython returning the `et_xmlfile.xmlfile` module object instead of the `xmlfile` class — caused `TypeError: module is not callable`) in bundled `openpyxl 3.0.10` (`cell/cell.py`, `cell/_writer.py`, `drawing/spreadsheet_drawing.py`, `formula/tokenizer.py`, `styles/numbers.py`, `utils/cell.py`, `workbook/_writer.py`, `worksheet/worksheet.py`, `worksheet/_reader.py`, `worksheet/_read_only.py`, `worksheet/_writer.py`). IronPython 3.4 (pyRevit 6.4) does not support f-strings (Python 3.6 syntax); the syntax error was masking as "openpyxl is not available. invalid syntax".
- `webcontextbuilder-script.py`, `ukcontextbuilder-script.py`: added `_el_name(el)` helper that wraps `.Name` in a `try/except` returning `''` on failure. All `floor_type.Name.lower()` and `topo_type.Name.lower()` sort keys and inline reads now go through this helper. IronPython 3 converts internal C# `NullReferenceException` in the `.Name` getter to `AttributeError: Name`, which previously crashed the floor/topo type pickers.
- `Export2exBeta-script.py`: added `clr.AddReference('PresentationCore')` and `clr.AddReference('PresentationFramework')` before the `from System.Windows.Media` and `from System.Windows.Controls` imports — IronPython raises `ImportError: No module named Media` without an explicit reference to `PresentationCore`.

## [2.0.0] - 2026-05-22

### Added
- Sheet Scale Updater and True North Updater: added optional "Also set a visibility parameter on the titleblock" toggle. When enabled, a Yes/No instance parameter selected from a ComboBox is set to True (1) on each updated titleblock — useful for automatically making a scale bar or north arrow visible on processed sheets. The selected parameter is persisted per-project in tool settings. Sheet Scale Updater also gains "Also hide on sheets with no scaleable views" (sets the visibility param to No when a sheet has only legends/drafting views). True North Updater also gains "Also hide on sheets where the primary view is an elevation or section" (sets the visibility param to No and reports to a separate Hidden list).
- `tools/sync_bundle_versions.py`: dev utility that reads `WWPTools.version.json` and updates every `Version: X.X.X` occurrence in all `bundle.yaml` files under `WWPTools.extension/`. Runs automatically as a CI step in the publish workflow before rsync so the distribution repo always has the correct version in every tooltip.
- Family Swapper: new tool in Manage panel → Match Property pulldown. Swaps all instances of a source titleblock family to a target family in configurable batches; runtime WPF form lets user configure source family, type mappings, parameter remapping (with auto-discover from project), shift offsets, and batch size. Match Property moved into the same pulldown.
- Auto-update on Revit close: `startup.py` registers a `UIApplication.ApplicationClosing` event at pyRevit startup. Silently checks for updates in a background thread; if updates are available when the user closes Revit, a TaskDialog prompts to install. A detached batch watcher waits for Revit to fully exit, waits 15 seconds, then runs `git fetch / reset --hard / clean` and sends a toast notification on completion.
- Script usage logging (Python): rewrote `WWP_telemetry.py` to POST log entries to a Neon Postgres database via a Vercel API endpoint. Uses `urllib` only (no pip dependencies). Adds `track_use()` function; preserves `track_current_command()` and `track_app_init()`. Falls back to a local JSONL queue at `%APPDATA%\pyRevit\WWPTools\pending_script_logs.jsonl` when offline; queue flushes automatically on next successful connection.
- Script usage logging (C#): added `ScriptLogger.cs` to `WWPTools.WpfUI` (`WWP.Revit.Logging` namespace). Fetches Neon connection string from live Vercel config endpoint (`wwp-revit-wwp-tools-logger.vercel.app`) on first call; writes directly via Npgsql. Uses same offline queue path as Python side.
- `command-executed` pyRevit hook: automatically logs every WWPTools button click without modifying individual scripts.
- Error telemetry: tool crashes are automatically logged to Neon with the exception message and traceback (truncated to 1 000 chars) via a new command-failed pyRevit hook.
- Npgsql 8.0.5 NuGet package added to `WWPTools.WpfUI`.
- About dialog: telemetry opt-out toggle — checked by default; unchecking stops all usage reports. Preference saved to `%APPDATA%\pyRevit\WWPTools\user_prefs.json`.

### Fixed
- pyRevit 6.4 IronPython rollback: removed `#!python3` engine header from 18 scripts that do not use CPython-only libraries (`openpyxl`, etc.), reverting them to IronPython to resolve `forms` compatibility issues in pyRevit 6.4. `Key Schedule-script.py` retains the header as it depends on `openpyxl`.
- pyRevit 6.4 compatibility: removed all .NET delegate type wrappers (`RoutedEventHandler`, `SelectionChangedEventHandler`, `TextChangedEventHandler`, `MouseEventHandler`, `MouseButtonEventHandler`) from WPF event bindings and imports across 36 files — pythonnet 3.x crashes on any delegate type construction; direct `event += func` works on all runtimes — pythonnet 3.x (shipped with pyRevit 6.4) fails to initialise the `Delegates` type when this wrapper is used; direct assignment (`event += func`) works on IronPython, pythonnet 2.x, and pythonnet 3.x. Also fixed `FileNotFoundError` → `IOError` in Mass Stats scripts for IronPython compatibility, and moved `#! python3` engine header to line 1 so pyRevit 6.4 correctly routes those scripts to CPython.
- Telemetry: `app-init.py` now handles both the plain-list and `{"value": [...], "Count": N}` pyRevit telemetry file formats when processing previous-session records.
- Telemetry: fixed `UnicodeEncodeError` crashes in IronPython 2.7 — `open()` defaults to ASCII encoding, which can't encode emoji characters (✅/❌) generated by `_format_details_md`. Fixed in `app-init.py` (batch JSONL write), `WWP_telemetry._write_local_log`, `_queue`, and `_flush_pending` — all now use `io.open` with explicit UTF-8 encoding.
- Telemetry: `_fire` in `WWP_telemetry.py` now calls `_worker` synchronously instead of spawning a daemon thread — daemon threads started from inside a pyRevit script context are killed when the script finishes, so the HTTP POST to Neon never completed. Affects all `track_use`, `track_app_init`, and `track_failed_command` calls.
- Telemetry: batch processing in `app-init.py` now calls `_worker` synchronously instead of spawning daemon threads for each entry — same daemon thread lifecycle issue.
- Telemetry: fixed `_post` using `ensure_ascii=False` in `json.dumps` — IronPython 2.7's json module can raise `UnicodeEncodeError` when serialising dicts containing unicode emoji with the default `ensure_ascii=True`, causing all Neon POSTs to fail silently and entries to accumulate in the pending queue indefinitely.
- Telemetry: removed `journal-command-exec.py` hook — in pyRevit, `EXEC_PARAMS.command_name` inside a hook always returns the hook's own identifier, not the button that triggered it. Tool-use logging now relies entirely on `app-init.py` batch processing of pyRevit's previous-session telemetry files.
- `#! python3` engine directive moved to line 1 in 10 scripts (`Add Line Type`, `SetupLevel`, `CreateViewsFromLevel`, `DuplicateViewsForLevel`, `FireRatingAll`, `FireRatingSelected`, `FireRatingFRRViews`, `DoorFireRating`, `CombinedPrintSet`, `Wipe Data Exchange Geometry`) that had the directive missing or on the wrong line, preventing pyRevit 6.4 from routing them to CPython.
- True North Updater: angle was written as the clockwise value (e.g. 342.8°) instead of the correct counter-clockwise value (e.g. 17.2°). Fixed sign convention in `_get_true_north_angle_for_view`.
- Distribution repo now receives a matching `V{version}` git tag on every publish, so pyRevit's extension manager displays the correct version instead of the previous tag.

### Changed
- Update WWPTools: button now available without an open Revit document (`zero-doc` context).
- Update WWPTools: removed standby updater (detached batch watcher that ran after Revit exited). If an update includes locked DLLs, the tool now simply prompts to close Revit and try again.
- `DeleteSheetSet`: fixed parameter list showing unrelated view parameters.
- Sheets-Views Manager pulldown: reordered by function group.
- Export2Ex and Beta: renamed Project Info parameter to `! P_STATS_Export_Text`.
- Export2Ex: added Project Info settings sync and named save sets.
- Script usage logging (Python): rewired to call C# ScriptLogger directly via CLR -- no separate Vercel POST endpoint required.
- Script usage logging (Python): telemetry payload now populates all Neon columns — `session_id`, `event_type`, `pyrevit_version`, `wwptools_version`, `document_name`, and `details`; `details` is a markdown-formatted human-readable report of each script run.

## [1.5.0] - 2026-05-04

### Changed
- Release flow: this is the final transition MSI release for existing installer users.
- Installation guidance: WWPTools is switching to non-installer distribution. New installs and future updates should use pyRevit Extension Manager with the Git repository URL: `https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools`.
- Installer text: updated install descriptions and license messaging to point users to the pyRevit Git extension workflow.

### Fixed
- Installer bootstrap: supports the current extension-rooted distribution repository layout when downloading from GitHub.
- Startup version check: reads the local version file correctly from Git-cloned pyRevit extension folders.

## [1.3.3] - 2026-04-23

### Changed
- Update WWPTools: switched the updater to track the `main` branch now that the old `pyrevit` branch is gone
- Release documentation: aligned the publish secret name with the working GitHub Actions workflow (`COMPANY_WRITE_TOKEN`)

### Fixed
- Export2Ex Beta: the category exporter can now resolve a category from a selected schedule or let users pick a category directly, then export actual category elements with selected type/instance/shared/project parameters to Excel

## [1.2.8] - 2026-04-06

### Added
- Renamer: grouped the renaming commands under a new `Super Renamer` pulldown in `WWPTools.extension`

### Changed
- Super Renamer: split the tools into `Super Renamer(by Category)` and `Super Renamer(by Selections)`
- Super Renamer: both commands now use the same shared renaming workflow and preview/apply dialog

### Fixed
- Super Renamer(by Category): corrected the moved tool's WPF theme loading path after the pulldown reorganization
- Super Renamer: removed the `pyrevit.revit` dependency from the renamer launch path to avoid CPython startup failures
- Super Renamer: restored the Renamer pulldown icon so the ribbon logo displays again

## [1.2.9] - 2026-04-08

### Changed
- Release flow: documented GitHub URL / pyRevit Extension Manager distribution as the primary install and update path instead of MSI installers
- DirectShape To Mass: added an output-category picker so conversions can create either `Mass` or `Generic Model` families, while keeping `Mass` as the recommended option

### Fixed
- DirectShape To Mass: automatic discovery now falls back to any `DirectShape` in the `Mass` or `Generic Models` categories when no tagged Web Context / Building Importer shapes are found
- DirectShape To Mass: automatic discovery now also recognizes Autodesk Data Exchange geometry when the source element carries an `Exchange Name` value

## [1.2.6] - 2026-03-25

## [1.2.7] - 2026-04-01

### Added
- Export2Ex: restored the local `Export2Ex` pulldown layout with separate `Classic` and `Beta` exporters

### Changed
- Cleanup: renamed `Round Angles` to `Fix Angles` for a clearer tool label

### Fixed
- Export2Ex Beta and Classic: hardened Excel save dialog startup so invalid remembered paths do not crash the tool window, with safer fallback behavior for pyRevit 5.3.1 and newer environments
- Export2Ex: preserved the locally updated exporter workflow and beta entry during branch sync/recovery

### Added
- pyRevit compatibility: added a shared runtime compatibility layer for pyRevit 5.3.1 and 6.1 file, config, and HTTP handling

### Changed
- Installer and update checker: switched GitHub release and zip-download URLs to the current `WWP-Architects-Planners/WWP_Revit_WWPTools` repository
- pyRevit compatibility: removed unnecessary `python3` engine headers from version-neutral tools so they can run under older pyRevit installs without forcing CPython

### Fixed
- Combined Print Set: fail fast when a PDF printer leaves a hidden save dialog, never creates output, or stalls at `0 KB`, instead of hanging Revit for minutes per sheet
- Web Context Builder and UK Context Builder: replaced Python-3-only urllib imports with cross-runtime compatibility helpers
- Local File Cleaner, Create Template, and Fix Floor Heights: replaced Python-3-only config/file handling with cross-runtime compatibility helpers
- Export2Ex, Import Key Schedule, and Type Layers: removed postponed-annotation syntax that made the CPython-backed workflows more brittle across pyRevit versions

## [1.2.5] - 2026-03-19

### Added
- Views Sheet Manager: new `Lay Views on Sheet` tool with a CPython/XAML window, titleblock picker, draggable sheet preview, and automatic viewport array layout
- Views Sheet Manager: searchable in-window view selector for the `Lay Views on Sheet` tool with filter-based batch selection

### Fixed
- Import Key Schedule: Excel-to-parameter mapping selections now persist and reload correctly per target type and header signature

## [1.2.4] - 2026-03-19

### Added
- Import Key Schedule: converted the tool into a pulldown with `Import from Excel` and a new `Map by Name` action
- Import Key Schedule: new `Map by Name` tool for existing Rooms and Areas that matches host `Name` to key schedule `Name` and assigns the host key parameter automatically

### Changed
- Import Key Schedule: duplicate key schedule name matches now prefer the `Program = Residential` version by default when multiple rows share the same `Name`
- Manual Revisions: moved to a CPython/XAML workflow with selectable target titleblock swapping and multi-sheet processing
- Manual Revisions: added automatic multiline wrapping, current-sheet-first selection, optional single-column ignore behavior, and resizable split-pane UI

### Fixed
- Manual Revisions: removed per-sheet titleblock lookups from dialog startup to reduce load time
- Manual Revisions: improved wrapped text layout and overflow handling for left/right revision columns

## [1.2.3] - 2026-03-17

### Added
- Web Context Builder: new pyRevit/XAML context import tool with embedded Leaflet/OpenStreetMap map, click-to-set location, cached web data, layer toggles, and square-radius extent import
- UK Context Builder: new UK-only pyRevit/XAML context import tool using Environment Agency terrain services and DSM-minus-DTM fallback heights for buildings missing OSM height data
- Web Context Builder: optional HRDEM terrain import with Toposolid generation, dense-area sampling control, terrain-aware building placement, and Toposolid subdivisions for roads, tracks, parcels, parks, and water
- DirectShape To Mass: new conversion tool for turning imported DirectShape buildings into conceptual mass families
- Copy Parameter: split into `Copy Parameter From Selected` and `Copy Parameter By Category` tools under a new pulldown

### Changed
- Building Importer: replaced the old Dynamo-based workflow with a Python OSM importer and archived the legacy Dynamo graph
- Web Context Builder: buildings now import as DirectShape in the Mass category by default for faster runs and simpler visibility control
- Web Context Builder: roads, tracks, parcels, parks, and water now create or repair dedicated `WWP CONTEXT - ...` floor types with fixed 10 mm thickness and assigned materials on the flat-floor workflow
- Web Context Builder: context floor types are repaired on each run so existing legacy `WWP` floor types are updated to the current naming, thickness, and material rules

### Fixed
- Building Importer: fixed the material picker cancel path so it no longer throws `ElementId.op_Equality` errors
- Web Context Builder: fixed flat-floor type duplication/materialization so duplicated floor types no longer silently fall back to the original base type
- Web Context Builder: restored visible DirectShape edges by removing same-color line overrides on imported buildings
- Area Plan Duplicator: fixed area boundary recreation when copying between area schemes and report actual created/failed boundary counts

## [1.2.2] - 2026-03-16
- Flat UI refresh across WPF-based tool dialogs, including new XAML-backed dialogs where needed
- Export2Ex: moved to a flat XAML dialog, fixed dialog loading errors, and improved sizing with a resizable splitter layout
- Export2Ex: converted option checkboxes to toggle-style controls for a more consistent export form
- Sheet Scale Updater: added an `Ignore Drafting Views` toggle and warnings for sheets that contain only drafting views
- Import Area Key Schedule: improved automatic column mapping with direct contains matching and stronger fuzzy matching for parameter names like `*WWP_Stats_GCA`

## [1.2.1] - 2026-03-11
- Sheet Scale Updater: merged sheet selection and target parameter selection into one dialog
- Sheet Scale Updater: target parameter list now filters to non-Yes/No parameters containing `Scale`
- Sheet Scale Updater: current sheet is surfaced first and labeled in the picker
- Sheet Scale Updater: simplified reporting to show changed sheets and failed/skipped sheets only
- Area Plan Duplicator: fixed level list scrolling and added footer logo
- Schedule2Excel/CSV: added footer logo to the export dialog

## [1.2.0] - 2026-03-06
- Installer refresh release so users on installer `1.1.9` can reinstall and pull the latest script set from `main`
- Schedule2Excel/CSV: fixed Excel save path handling so `.xlsm` stays `.xlsm` (no forced `.xlsx` append)
- Schedule2Excel/CSV: Excel picker now supports both `.xlsx` and `.xlsm`
- Schedule2Excel/CSV: preserve VBA when exporting into existing `.xlsm` files
- Schedule2Excel/CSV: hardened CPython compatibility for pyRevit 6.1 by removing `pyrevit.revit` dependency path and adding safe config fallback
- Copy Color Scheme: added overwrite-vs-create target scope option and fixed overwrite persistence for `In Use` entries
- Copy Color Scheme: simplified logging to show only actionable copy/finalize results
- Room to Area Boundary: added multi-area-plan processing and consolidated reporting

## [1.1.8] - 2026-02-17
- Sheet Scale Updater: ignore legend viewports when calculating sheet scale
- Schedule2Excel/CSV: updates and fixes
- Fixed help/documentation links across tools

## [1.1.7] - 2026-02-11
- Sheet Scale Updater: ignore legend viewports when calculating sheet scale
- Schedule2Excel/CSV: updates and fixes
- Fixed help/documentation links across tools

## [1.1.6] - 2026-02-06

### Added
- Update checker on startup with GitHub latest-release comparison
- Local version file `WWPTools.extension/lib/WWPTools.version.json`
- About button icon and version tooltip
- Update WWPTools button (fetch/pull GitHub updates with user confirmation)
- Windows 10-style toggle styling in WPF dialogs

### Changed
- Sheet Scale Updater: sorted sheet list, selectable sheets, target parameter picker (instance + type), and performance tuning
- Copy Color Scheme: source list shows category/area scheme names; target selection is category-only with single overwrite toggle
- App-init toast now reports “outdated” vs “latest” on load

### Fixed
- CPython output flushing errors in Sheet Scale Updater report
- Cancel/exit handling to avoid CPython `SystemExit` errors
- IronPython update check import error (urllib fallback)
- Update button fallback when Git is missing (opens releases page)

## [1.1.3] - 2026-01-09

### Fixed
- Installer License Agreement dialog UI errors (first active control and tab order)
- MSI build step now patches dialog metadata after banner removal

## [1.1.5] - 2026-01-28

### Added
- Separate installers for WWPTools scripts and Dynamo packages
- Dynamo packages installer (v1.0.0) for package-only deployments

### Fixed
- Installer uninstall now removes installed extension/packages via uninstall actions

## [1.1.4] - 2026-01-16

### Added
- CPython versions of the Sheet Manager tools (delete sheets, delete sheet views, duplicate sheets)
- Sheet Duplicator UI with duplicate options, prefix/suffix, and view duplication controls
- Replace View Name CPython tool with find/replace/prefix/suffix inputs
- Delete Unused Views CPython tool with confirmation prompt

### Changed
- Renumber Sheets now uses a single dialog for selection and starting number
- Sheet Manager Dynamo graphs moved into archive folders

### Fixed
- UI helper now handles null/non-iterable inputs for sheet renumber selection

## [1.1.2] - 2026-01-09

### Changed
- Updated Mass Context tool bundles for Random Plants, Mass ID Tool, Detail Line CAD, and Rename Materials
- Updated Randomtree and CADLine scripts
- Updated `WWPTools.tab/bundle.yaml`

## [1.1.1] - 2026-01-08

### Changed
- Multiple Schedules Exporter completely rewritten for CPython with WinForms UI
- Excel export now uses openpyxl via CSV pipeline; CSV export unchanged
- Export tool now remembers last schedule selection, last Excel file location, and last CSV folder
- Schedule list excludes legend views
- Sync task excludes archive folders
- Refactored Export2Ex tool from pulldown menu to single pushbutton
- Consolidated multiple schedule export tools into unified interface
- Improved user experience with streamlined export workflow

### Removed
- Deprecated separate SingleSchedule and MultipleSchedules buttons
- Removed archive Dynamo scripts for schedule export

## [1.1.0] - 2026-01-07

### Added
- Reorganized Add Project Parameter tool into a pulldown menu with multiple options
  - Create Template functionality
  - Import from Excel functionality

### Changed
- Converted CopyParameter tool from Dynamo to Python script for better performance
- Refactored project structure for better organization
- Updated various tool scripts and configurations
- Updated extension hooks and library utilities
- Enhanced bundle configurations across multiple tools
- Improved line ending consistency across files

### Removed
- Deprecated package copy tools (copyallpackages pulldown)

### Archived
- Old implementations moved to archive folders for reference

## [1.0.0] - 2026-01-06

### Added
- Initial release of WWPTools
- Published with package for WW+P users
- Useful tools and shortcuts for better productivity
- Mass Context tools
- Project Management tools
- Project Setup tools
- Revit Cleanup tools
- Views Sheet Manager tools

[1.1.4]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.4
[1.1.5]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.5
[1.1.8]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.8
[1.1.7]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.7
[1.1.6]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.6
[1.1.3]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.3
[1.1.2]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.2
[1.1.1]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.1
[1.1.0]: https://github.com/jason-svn/WWPTools/releases/tag/V1.1.0
[1.0.0]: https://github.com/jason-svn/WWPTools/releases/tag/V1.0.0
[1.2.0]: https://github.com/jason-svn/WWPTools/releases/tag/V1.2.0
[1.2.4]: https://github.com/jason-svn/WWPTools/releases/tag/V1.2.4
[1.5.0]: https://github.com/jason-svn/WWPTools/releases/tag/V1.5.0
[2.0.0]: https://github.com/jason-svn/WWPTools/releases/tag/V2.0.0
[2.6.2]: https://github.com/WWP-Architects-Planners/WWP_Revit_WWPTools/releases/tag/V2.6.2
