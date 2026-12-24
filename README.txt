ARIADNE KEY v1.0 - NONCOMMERCIAL EDITION
Customizable Record Keeping
Developed by Alabaster & Thread Software

ABOUT
Ariadne Key is a Windows program for keeping records in a local SQLite
database. It runs from a portable folder on one computer: the program, its
database, backups and activity log all stay inside that folder.

Every field has a fixed Field ID (for example record.record_number) and a name
you can change. The built-in names are plain names matching the Field IDs; a
template sets the starting names, so the same program can be a laboratory
log or an inventory log:

  Field ID              Built-in        Animal Testing    Inventory Log
  record.record_number  Record Number   Accession No.     Log No.
  record.record_type    Record Type     Test Type         Stock List
  record.organization   Organization    Clinic / Doctor   Supplier
  record.contact        Contact         Owner / Address   Location
  details.col1          Column 1        Analyte           Item
  details.col2          Column 2        Result            Quantity
  details.col4          Column 4        Reference Range   Par Level
  details.col5          Column 5        Remark            Stock Status

This README uses Field IDs, with Animal Testing / Inventory Log names as
examples.

MAIN FEATURES
- Records (record.*): entry, search and editing, linked to an organization
  (Clinic / Supplier), a contact (Owner / Location) and a responsible
  employee. Duplicate organizations and contacts can be merged.
- Details grid (details.col1-col8): 60 rows and 5 columns per record to
  start (1-200 rows, 1-8 columns in Edit Page). Paste Spreadsheet, Copy and
  Clear work on the columns ticked in Edit Page; Ctrl+C copies selected rows.
- Record types (record.record_type, up to 10 per record): each has a list of
  details.col1 items (Analytes / Items) with units, a range and an optional
  critical range. Choosing a type adds one row per item to the record.
- Remarks (details.col5): chosen from a list, or filled in automatically
  from the result and range, for example Low / Normal / High or Below Min /
  At PAR / Over PAR. Each record type can have its own choices.
- Docx and PDF reports with your heading (name, title, and a full address,
  phone and e-mail on several lines), logo and text after the results, with up
  to 50 saved text templates per record type. The report says FINAL REPORT
  when the record's status is Final, PRELIMINARY REPORT when it is In Progress
  or On Hold, and CANCELLED when it is Cancelled.
- Tasks with due dates and responsible employees, on the Home page and on
  each record.
- Settings: date and time format, backups, page setup (hide unused
  buttons, plain titles), light and dark themes and zoom (Ctrl + mouse
  wheel). Sized for screens from 1024 x 768 to 8K, of any common shape (see
  DISPLAY SCALING).

REQUIREMENTS
- Windows 10 or 11 on a 64-bit Intel/AMD computer.
- No office software is needed to make reports. A program that opens .docx
  files is needed only to open Docx reports.
- Python is needed only to build Ariadne Key yourself.

INSTALLING
There are two downloads. Both make the same program.

Ready-made program (nothing to build):
  Ariadne_Key_Noncommercial_v1_0_Program.zip
1. Right-click the zip > Extract All, into a folder of your own, for example
   C:\Users\<you>\Ariadne Key. This is the portable folder.
2. Run Ariadne_Key_v1_0.exe there (Windows may show a security warning first:
   see WINDOWS SECURITY WARNING). Keep the Ariadne_Key_Internal folder next to
   it. For a desktop icon: right-click the .exe > Send to > Desktop.

Source code, to build the program yourself:
  Ariadne_Key_Noncommercial_v1_0.zip
1. Install Python 3.14.11 or newer (3.14 series, 64-bit) from python.org, with
   the "py" launcher. The first build needs an internet connection: it
   downloads PyInstaller, python-docx, ReportLab and the packages they need.
2. Right-click the zip > Extract All. In the Setup folder, double-click
   Build_Ariadne_Key_Portable_v1_0.bat. The build log is
   Setup\Logs\Build_Ariadne_Key_Portable_v1_0_Latest.txt; it warns if paths
   come close to Windows' 260-character limit (then extract to a shorter
   folder such as C:\AK).
3. The portable folder is made next to Setup:
   Ariadne_Key_Noncommercial_v1_0\Ariadne_Key_Noncommercial_Portable_v1_0

WINDOWS SECURITY WARNING (UNKNOWN PUBLISHER)
Ariadne Key is not signed with a paid code-signing certificate, so Windows
does not know its publisher. Starting a downloaded file (.exe, .bat) can show
one of these. It does not mean a virus was found:
- "Open File - Security Warning", Publisher: Unknown Publisher. Click Run.
- "Windows protected your PC" (SmartScreen). Click More info, then Run anyway.
To avoid the warnings, before extracting: right-click the downloaded .zip >
Properties, tick Unblock (bottom of the General tab), click OK.
- Windows 11 with Smart App Control on can block unsigned files without a Run
  anyway button. It is in Windows Security > App & browser control; turning it
  off lowers the protection of the whole computer, so decide that for yourself.
Run Ariadne Key only from a copy you got from Alabaster & Thread Software, and
check the .zip first if unsure: its SHA-256 checksum must be the one on
the download page
(in Command Prompt: certutil -hashfile <file> SHA256).

FIRST START
- Ariadne Key shows its license terms (see LICENSE TERMS), then asks for a
  template: Animal Testing, Inventory Log or Match Field ID (the built-in
  names such as Record Number and Field 01, for building your own). Edit
  Tabs > Load Template loads another later; records are not changed.
- A new database is empty. Type your first record's number; the next ones are
  counted up from it. A name typed in Responsible, or an organization or
  contact, that is not on file yet can be added right there: Ariadne Key asks.
  Add Record Type opens the list where new record types are added; its items
  are then made with Edit Analyte List (Edit Item List) on the details tab.

YOUR DATA
- The database is ariadne_key.sqlite3, next to the .exe. To upgrade, close
  Ariadne Key and copy it from the old portable folder into the new one.
- Backups: a checked copy in Ariadne_Key_Backups, once a day by default,
  3 kept (Settings > Database Backups > Backup Options: hourly to weekly or
  Never, 1-100 kept, Create Backup). To restore, close Ariadne Key and copy
  a backup over ariadne_key.sqlite3 under that name (first delete the files
  ariadne_key.sqlite3-wal and -shm if they are still there).
- For an extra copy elsewhere, close Ariadne Key first so the -wal and -shm
  files are merged into ariadne_key.sqlite3.
- Ariadne_Key_Support holds the activity log (include it when reporting a
  problem), the program file list and checker, and
  Verify_Ariadne_Key_Database_v1_0.py (a read-only database check).
- Rebuilding replaces only program files; the database, backups and log are
  kept. Close Ariadne Key before rebuilding.
- Keep the portable folder in your own user folder (for example
  C:\Users\<you>\Ariadne Key). Not in OneDrive, C:\Users\Public or a shared
  folder. BitLocker or Device encryption protects it if the computer is
  lost.
- To remove Ariadne Key, delete the portable folder (copy your database first
  if you want to keep it). Nothing is installed elsewhere in Windows.

PROGRAM FILES
- The program is Ariadne_Key_v1_0.exe plus Ariadne_Key_Internal (no data
  in it). Do not move or change anything in Ariadne_Key_Internal; copy the
  whole portable folder to move Ariadne Key.
- At each start Ariadne Key checks its files against
  Ariadne_Key_Support\Ariadne_Key_Program_Files.sha256.txt and warns only if
  a file is missing or changed. If it will not start at all, run
  Ariadne_Key_Support\Check_Program_Files.bat.
- To repair: restore the file if antivirus removed it (Windows Security >
  Virus & threat protection > Protection history > Restore). Otherwise close
  Ariadne Key and extract the program zip again into the portable folder,
  choosing Replace, or run the builder again if you built it.
  Your data is kept. Never delete the portable folder: it holds your data.
- To check the .exe: certutil -hashfile Ariadne_Key_v1_0.exe SHA256, and
  compare with its line in the list.

CUSTOMIZING
- Edit Tabs (Home) renames the tabs. Edit Page (on the organization,
  contact, record entry and details tabs) renames rows and columns, hides
  rows that are not used, and on the details tab sets the rows, columns and
  each column's name on reports. Every row shows its Field ID; Restore
  Defaults puts back the names of the template the database uses.
- Record entry > Edit Page also shows each text row as a dropdown, a box of
  1-3 rows with a scroll bar, or one line.
- Edit Lists sets the dropdown choices, for example record.category
  (Species / Category) and record.record_type (Test Type / Stock List). Each
  list has an "Ask to add" tick box. A record type must be on its list
  before a record can use it; its Ask to add tick (on by default) offers to
  add a new one when you save.
- Details > Edit Analyte List (Edit Item List) keeps the items of each
  record type: units, range and critical range, for all categories or one.
  Ranges are written e.g. 10 - 100, >= 5 or <= 500, or as words (Negative).
  Changing the list never changes saved records.
- Names, lists, templates and settings are saved in the database, so they
  travel with it and its backups. Field IDs never change and are never
  reused.

DISPLAY SCALING
- Ariadne Key follows the Windows display scaling (Settings > System >
  Display > Scale), from 100% up to 500%, so it fits 1080p, 1440p, 4K, 5K
  and 8K monitors at their usual scaling.
- On a smaller screen such as 1280 x 720 (or a large one at a high scaling,
  for example 4K at 300%) everything is drawn a little smaller so the
  windows fit (at least 70%).
- Screen shapes: 16:9, 16:10, 3:2, 4:3 (from 1024 x 768), 5:4, ultrawide 21:9
  and 32:9, and monitors turned upright. On an ultrawide monitor the window
  opens about twice as wide as it is high; it can be made wider or maximized.
- The main window can be as narrow as 640 pixels (at 100% scaling), for example
  beside another program: tabs, filters and buttons then take more rows. The
  other windows can be made narrow too: texts wrap, boxes get shorter, and
  scroll bars show what still does not fit.
- It opens on the monitor with the mouse pointer. Moved to a monitor with a
  different scaling or size, it is drawn again at that monitor's scaling a
  moment after you let go of the window, and keeps its share of the screen;
  what you typed in the tabs stays. Other windows, such as Edit Sample, do the
  same when you move them. If one still looks too large or too small, close it
  and open it again.

SETUP FOLDER (SOURCE CODE DOWNLOAD)
- Build_Ariadne_Key_Portable_v1_0.bat: builds the program (the only file to
  run).
- Program\: the program's source code, the report module, the database check
  script, the program file checker and the icon.
- Builder\: the builder script and the licenses of libraries inside Python and
  lxml. The first build adds the package hash lock
  (Build_Package_Lock_v1_0.txt): later builds use exactly the same files.
- README_v1_0.txt (release notes) and SHA256SUMS.txt (file checksums).
- Made by the build: .buildvenv\, Logs\ and Build_Work\ (deleted after a
  successful build).

LICENSE TERMS
The first time Ariadne Key starts, it shows its license terms: a short notice
and the license of this edition (LICENSE.txt). Tick "I have read and accept the
license terms", then I Accept, or Decline to close without making a database.
They are asked once per database, and again only if a later version changes
them; Settings > View License Terms shows them again. The notice: Ariadne Key
runs only on your computers, and Alabaster & Thread Software never receives
or sees your records. You are responsible for your data, its protection and
any privacy law that applies to it. Ariadne Key is not designed or certified
for health information about people. Do not store payment card, bank account
or other payment processing information in Ariadne Key.

LICENSE
This is the Noncommercial Edition (local use on one computer). A Commercial
Edition with local network access is available under a commercial license.

Ariadne Key is dual-licensed by Alabaster & Thread Software.

1. Noncommercial and personal use (free)
   You may use, modify and distribute this software free of charge for
   personal, educational or other noncommercial purposes under the PolyForm
   Noncommercial License 1.0.0. See LICENSE.txt.

2. Business and commercial use (paid license required)
   Any business or commercial use requires a separate commercial license from
   Alabaster & Thread Software. This includes use in a laboratory, clinic or
   other business, internal company operations, commercial products and
   hosted services. The PolyForm Noncommercial License does not permit this
   use.

For a commercial license, contact:
AlabasterAndThreadSoftware@proton.me

See NOTICE.txt for the required copyright notice. The software Ariadne Key is
made with (Python, ReportLab, python-docx and others) keeps its own licenses:
see THIRD_PARTY_NOTICES.txt in the folder Licenses, next to the .exe.
LICENSE.txt and NOTICE.txt are there too. Keep that folder with every copy of
the program you give to someone.
