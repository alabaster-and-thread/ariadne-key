ARIADNE KEY v1.0 - RELEASE NOTES
Alabaster & Thread Software

FIRST RELEASE
What Ariadne Key does, how to install it and how to use it is in README.txt.

- Records with a details grid, organizations, contacts, employees and tasks,
  in one SQLite database inside a portable folder.
- Names, hidden rows, lists and columns can be changed in the program. Three
  templates to start from: Animal Testing, Inventory Log and Match Field ID.
- Docx and PDF reports, automatic backups, dark and light mode, display
  scaling from 100% to 500%.

KNOWN LIMITS
- Windows 10 and 11 only, on 64-bit Intel/AMD computers.
- Not signed with a code-signing certificate, so Windows can show a security
  warning (see README.txt).
- One computer at a time can open the database in the program. Do not put it
  on a shared network folder or in OneDrive.
- The language is English; dates are typed as month, day, year unless another
  format is chosen in Settings.

BUILT WITH
- Python 3.14.11 or newer, PyInstaller 6.22.3, python-docx 1.2.0, ReportLab
  5.1.3, Pillow 13.0.0. The builder downloads exactly these versions from
  pypi.org and records the checksum of every file.
