<p align="center"><img src="docs/images/ariadne-key-icon.png" alt="Ariadne Key icon" width="128"></p>

# Ariadne Key

Portable, offline record-keeping with a customizable interface for Windows 10/11.

Ariadne Key keeps records in a local SQLite database and runs from a single portable folder: the program, its
database, backups and activity log all stay inside that folder. Nothing is sent anywhere.

Every field has a fixed Field ID and a name you can change, so the same program can be a laboratory log, an
inventory log or something of your own. A template sets the starting names:

| Field ID | Built-in | Animal Testing | Inventory Log |
|---|---|---|---|
| `record.record_number` | Record Number | Accession No. | Log No. |
| `record.record_type` | Record Type | Test Type | Stock List |
| `record.organization` | Organization | Clinic / Doctor | Supplier |
| `record.contact` | Contact | Owner / Address | Location |
| `details.col1` | Column 1 | Analyte | Item |
| `details.col2` | Column 2 | Result | Quantity |
| `details.col4` | Column 4 | Reference Range | Par Level |
| `details.col5` | Column 5 | Remark | Stock Status |

## Screenshots

Ariadne Key has several starting templates. The animal testing template, using the dark mode setting:

<table>
<tr>
<th width="50%">Search</th>
<th width="50%">Results</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/program-sample-search.png" alt="Sample Search tab: 50 samples with filters for test type, status and date"></td>
<td width="50%" valign="top"><img src="docs/images/program-results.png" alt="Results tab: a chemistry panel with results, units, reference ranges and remarks"></td>
</tr>
</table>

<table>
<tr>
<th width="50%">Home, with open tasks</th>
<th width="50%">Edit Page: choose your own names</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/program-home.png" alt="Home tab with the open tasks and their due dates"></td>
<td width="50%" valign="top"><img src="docs/images/program-edit-page.png" alt="Edit Page window: each Field ID with its name on screen and on reports"></td>
</tr>
</table>

The inventory log template, using the light mode setting:

<table>
<tr>
<th width="50%">Search</th>
<th width="50%">Items</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/program-log-search.png" alt="Log Search tab: stock logs with supplier and location"></td>
<td width="50%" valign="top"><img src="docs/images/program-items.png" alt="Items tab: quantities, par levels, stock status, lot numbers and expiry dates"></td>
</tr>
</table>

## Features

- Records with entry, search and editing, linked to organizations, contacts and employees
- A details grid per record (up to 200 rows and 8 columns), with paste from a spreadsheet
- Record types with their own item lists, units, ranges and critical ranges; remarks filled in automatically
- Docx and PDF reports with your heading, logo and saved text templates
- Tasks with due dates and responsible employees
- Automatic, checked backups; light and dark themes; screens from 1024 x 768 to 8K

## Reports

Ariadne Key can generate PDF and Docx reports. Example reports using the animal testing and inventory log templates
(fictional data):

<table>
<tr>
<th width="50%">Animal Testing</th>
<th width="50%">Inventory Log</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/report-animal-testing.png" alt="PDF report of a blood panel with a logo, results, reference ranges and a comment"></td>
<td width="50%" valign="top"><img src="docs/images/report-inventory-log.png" alt="PDF stock report with quantities, par levels and stock status"></td>
</tr>
</table>

## Download

Get the latest version from [Releases](../../releases/latest). There are two downloads of the same program:

- **Ready-made program** (`Ariadne_Key_Noncommercial_v1_0_win64.zip`): extract it into a new folder and run
  `Ariadne_Key_v1_0.exe`. Nothing else to install.
- **Source code** (`Ariadne_Key_Noncommercial_v1_0_src.zip`): to build the program yourself, see below.

Ariadne Key needs Windows 10 or 11 on a 64-bit Intel/AMD computer. The program is not signed with a paid code-signing
certificate, so Windows can show "Unknown Publisher" or "Windows protected your PC" the first time. `README.txt` says
what to do, and each release page lists the SHA-256 checksum of its downloads so you can check yours:

```
certutil -hashfile Ariadne_Key_Noncommercial_v1_0_win64.zip SHA256
```

## Commercial Edition: records in the browser

The Commercial Edition has everything above and can also show and edit records in the browser of other computers on the
same local network, over an encrypted connection, with one account per employee and a history of every change. It is not
part of this repository; the contact address is in [NOTICE.txt](NOTICE.txt).

<table>
<tr>
<th width="50%">Search</th>
<th width="50%">Record</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/browser-search.png" alt="Search page in the browser: 50 samples with filters and sort order"></td>
<td width="50%" valign="top"><img src="docs/images/browser-record.png" alt="One sample in the browser with its details, tasks and report downloads"></td>
</tr>
</table>

<table>
<tr>
<th width="50%">Edit Results</th>
<th width="50%">Home</th>
</tr>
<tr>
<td width="50%" valign="top"><img src="docs/images/browser-edit-results.png" alt="Editing results in the browser, light mode"></td>
<td width="50%" valign="top"><img src="docs/images/browser-home.png" alt="Home page in the browser with the open tasks"></td>
</tr>
</table>

## Building from source

1. Install Python 3.14.11 or newer (3.14 series, 64-bit) from python.org, with the `py` launcher.
2. Download the source code and extract it to a short folder such as `C:\AK`.
3. In the `Setup` folder, double-click the `Build_Ariadne_Key_Portable_*.bat` file.

The builder downloads pinned versions of its build packages (PyInstaller, python-docx, ReportLab and what they need)
the first time and records their checksums. See `README.txt` for the full instructions.

## Your data

Records stay in one file, `ariadne_key.sqlite3`, in the program's folder, with automatic backups beside it. Ariadne Key
is not designed or certified for health information about people. You are responsible for your data and its protection.

## License

Ariadne Key is dual-licensed by Alabaster & Thread Software:

- **Noncommercial and personal use (free):** PolyForm Noncommercial License 1.0.0, see [LICENSE.txt](LICENSE.txt).
- **Business and commercial use:** requires a commercial license from Alabaster & Thread Software.

See [NOTICE.txt](NOTICE.txt) for the required copyright notice and the contact address. The third-party
software included in Ariadne Key keeps its own licenses, listed in `THIRD_PARTY_NOTICES.txt` in the program's `Licenses` folder. Contributions are
accepted only under a contributor agreement, see [CONTRIBUTING.txt](CONTRIBUTING.txt).
