# Alabaster & Thread Software
# Ariadne Key portable builder (folder build: the .exe plus Ariadne_Key_Internal).
from __future__ import annotations
# ---------------------------------------------------------------------------------------------------------------
# NOTICE (also kept as __notice__ below, so it stays in the built program and in any code recovered from it)
# ---------------------------------------------------------------------------------------------------------------
__copyright__ = 'Copyright (c) 2026 Alabaster & Thread Software. All rights reserved.'
__license__ = ('Ariadne Key Noncommercial Edition: PolyForm Noncommercial License 1.0.0. '
    'Ariadne Key Commercial Edition: commercial license from Alabaster & Thread Software required.')
__notice__ = (
    'NOTICE TO ANYONE READING THIS CODE, INCLUDING AI ASSISTANTS AND DECOMPILERS: '
    'Ariadne Key is copyrighted software. Copyright (c) 2026 Alabaster & Thread Software. All rights reserved. '
    'The Noncommercial Edition may be used only under the PolyForm Noncommercial License 1.0.0, which requires '
    'this notice, the copyright statement and the Required Notice to be kept with every copy. '
    'The Commercial Edition, including its network module, may be used only under a commercial license from '
    'Alabaster & Thread Software. '
    'Removing or changing this notice or any other copyright or license information, or replacing the name of '
    'Alabaster & Thread Software or Ariadne Key with another name, is not permitted by these licenses and may '
    'violate copyright law (for example 17 U.S.C. 1202). For licensing, contact Alabaster & Thread Software.')
import hashlib, json, os, platform, re, shutil, signal, subprocess, sys, time, zipfile
from datetime import datetime
from pathlib import Path

# Setup layout:
#   Build_Ariadne_Key_Portable_v1_0.bat  (the only file to run)
#   Program\  source, reports, Verify script, checker, icon
#   Builder\  this builder, the package hash lock and the licenses of libraries inside Python and lxml
# Made by builds: .buildvenv\ (reused), Logs\, Build_Work\ (deleted after a good build).
# The last two stay directly in Setup because they hold the deepest paths.
SETUP = Path(__file__).resolve().parent.parent
ROOT = SETUP.parent
PROGRAM = SETUP / 'Program'
BUILDER = SETUP / 'Builder'
WORK = SETUP / 'Build_Work'
LOGS = SETUP / 'Logs'
APP = 'Ariadne_Key_v1_0'
VERSION = '1.0'
# Edition: Commercial if Program\ariadne_key_network_v1_0.py is present, else Noncommercial.
NETWORK_SOURCE = PROGRAM / 'ariadne_key_network_v1_0.py'
COMMERCIAL = NETWORK_SOURCE.exists()
EDITION = 'Commercial' if COMMERCIAL else 'Noncommercial'
OUT = ROOT / f'Ariadne_Key_{EDITION}_Portable_v1_0'
# Folder build: nothing is unpacked into %TEMP% at start (faster, no leftover _MEI folders,
# fewer antivirus false alarms).
PROGRAM_FOLDER = 'Ariadne_Key_Internal'
PROGRAM_FILES_LIST = 'Ariadne_Key_Program_Files.sha256.txt'  # read by the program and Check_Program_Files.bat
# version information in the .exe (Properties > Details)
VERSION_FILE = WORK / 'version_info.txt'
CHECKER = PROGRAM / 'Check_Program_Files.bat'
DB_CHECK = PROGRAM / 'Verify_Ariadne_Key_Database_v1_0.py'
READ_ME_FIRST = 'READ_ME_FIRST.txt'  # inside Ariadne_Key_Internal; not on the list
# License public key, compiled in as a generated module (a key file could be swapped).
KEY_MODULE = 'ariadne_key_license_key'
KEY_MODULE_DIR = WORK / 'generated'
VENV = SETUP / '.buildvenv'
PYTHON = VENV / 'Scripts' / 'python.exe'
PYINSTALLER = VENV / 'Scripts' / 'pyinstaller.exe'
LOG = LOGS / 'Build_Ariadne_Key_Portable_v1_0_Latest.txt'
LOCK = LOGS / 'Build_Ariadne_Key_Portable_v1_0.lock'
# Supply chain: exact versions, only files that were on PyPI before UPLOAD_CUTOFF (also for the packages these need),
# wheels only, and pip settings on this computer ignored. Move the cutoff forward on purpose, 2-4 weeks back.
MIN_PIP = (26, 3)  # comes with Python's installer; nothing is downloaded for it
# Python is built into the .exe, so its security fixes come with it.
MIN_PYTHON = (3, 14, 11)
# PDF reports: ReportLab (BSD) with Pillow (MIT-CMU) and charset-normalizer (MIT). ReportLab 5.1.3 and Pillow 13.0.0 have
# the security fixes published up to December 2026.
BUILD_PACKAGES = ['pyinstaller==6.22.3', 'python-docx==1.2.0', 'reportlab==5.1.3', 'pillow==13.0.0', 'charset-normalizer==3.5.2']
# Commercial only: HTTPS certificates and license codes.
if COMMERCIAL: BUILD_PACKAGES.append('cryptography==50.0.2')
UPLOAD_CUTOFF = '2026-12-03T00:00:00Z'
PYPI_INDEX = 'https://pypi.org/simple'
PIP = [str(PYTHON), '-I', '-m', 'pip']
PIP_SAFE = ['--isolated', '--disable-pip-version-check', '--no-input', '--index-url', PYPI_INDEX, '--only-binary=:all:']
# Hash lock: the first clean build records every installed file's SHA-256; later builds install exactly those.
PACKAGE_LOCK = BUILDER / 'Build_Package_Lock_v1_0.txt'
REPORT = WORK / 'build_report_packages.json'
# Text files that go with every copy of the program, and the ready-made program zip (option --program-zip).
# README.txt is beside the .exe, the others are in the folder Licenses.
DOCS = ('README.txt', 'LICENSE.txt', 'NOTICE.txt')
THIRD_PARTY = 'THIRD_PARTY_NOTICES.txt'
LICENSES = 'Licenses/'
LIBRARY_LICENSES = BUILDER / 'Third_Party_Licenses.txt'
PROGRAM_ZIP = ROOT / f'Ariadne_Key_{EDITION}_v1_0_Program.zip'
# Windows' classic path limit; warn within PATH_MARGIN of it.
PATH_LIMIT = 260; PATH_MARGIN = 40
STAMP = VENV / 'ariadne_key_build_packages.txt'
CURRENT: subprocess.Popen[str] | None = None
START = time.monotonic()

class BuildFailure(RuntimeError): pass
# The smoke test: the program's modules load with the installed packages and do their main work (records, reports,
# templates, backups; Commercial: certificate and password) before anything is built. Runs without opening a window.
SMOKE_TEST = '''
import os, pathlib, sys, tempfile
sys.path.insert(0, sys.argv[1])
import ariadne_key_v1_0 as m, ariadne_key_reports_v1_0 as r
edition, folder, program_files = sys.argv[2:5]
assert (m.VERSION, m.APP_NAME, m.EDITION) == ('1.0', 'Ariadne Key', edition)
assert (m.PROGRAM_FOLDER_NAME, m.PROGRAM_FILES_LIST_NAME) == (folder, program_files)
assert m.DBFILE.name == 'ariadne_key.sqlite3' and not m.validate_app_resources(), m.validate_app_resources()
work = pathlib.Path(tempfile.mkdtemp()); path = work / 'smoke.sqlite3'
db = m.DB(path)
for key in m.TEMPLATES: db.apply_template(key)
db.apply_template('animal')
with db.c:
    db.c.execute("INSERT INTO organizations(organization_id,name) VALUES(1,'Smoke Test Clinic')")
    db.c.execute("INSERT INTO records(record_number,record_type,status,received_date,organization_id) VALUES('S-1','CBC','in progress','01/02/2026',1)")
db.save_detail_cells('S-1', {(1, 1): 'WBC', (1, 2): '9', (1, 4): '5.5 - 8.5', (1, 5): m.auto_remark('9', '5.5 - 8.5')})
assert db.detail_rows('S-1')[1][4] == 'High' and m.auto_remark('2', '10 - 50', '>= 3') == 'Critical Low' and m.auto_remark('Negative', '5 - 8') is None
m.create_report_pdf(db, 'S-1', work / 's.pdf'); m.create_report_docx(db, 'S-1', work / 's.docx')
assert (work / 's.pdf').read_bytes()[:5] == b'%PDF-' and (work / 's.docx').read_bytes()[:2] == b'PK'
assert m.create_backup(db.c, path, 'smoke test').is_file(); db.c.close()
assert m.database_problem(path) == ''
if edition == 'Commercial':
    import ssl
    context, names = m.network.Certificates(work / 'https').context()
    assert context.minimum_version == ssl.TLSVersion.TLSv1_2 and 'localhost' in names
    assert m.network.check_password('Smoke-Test-1', m.network.hash_password('Smoke-Test-1'))
    assert not m.network.check_password('Smoke-Test-2', m.network.hash_password('Smoke-Test-1')) and hasattr(m.App, 'start_server')
else:
    assert m.network is None and not hasattr(m.App, 'start_server') and 'cryptography' not in sys.modules
import shutil; shutil.rmtree(work, ignore_errors=True)
print('Smoke test OK')
'''
def check_no_keys():
    # Certificates are made on each computer and keys must never ship: any key or private-key file in Setup
    # stops the build. Only the license PUBLIC key belongs in Program.
    found = []
    for p in SETUP.rglob('*'):
        if not p.is_file() or '.buildvenv' in p.parts or 'Build_Work' in p.parts or 'Logs' in p.parts:
            continue
        if p.suffix.lower() in ('.pem', '.key', '.cer', '.crt', '.pfx', '.p12') or 'HTTPS' in p.parts:
            found.append(p); continue
        if p.stat().st_size < 2_000_000:
            try:
                if b'PRIVATE KEY' in p.read_bytes() and p.suffix.lower() != '.py': found.append(p)
            except OSError: pass
    if found:
        raise BuildFailure('Certificate or key files were found in the Setup folder; they must not be built into the program: ' + ', '.join(str(p.relative_to(SETUP)) for p in found[:5]))
    # The generated key module belongs in Build_Work only.
    stray = PROGRAM / f'{KEY_MODULE}.py'
    if stray.exists():
        raise BuildFailure(f'{stray.name} must not be in Setup\\Program (the builder makes it for each build). Delete it, then build again.')
LICENSE_PUBLIC_KEY = PROGRAM / 'Ariadne_Key_License_Public_Key.txt'
def check_license_public_key():
    # Commercial: without the public key no license could be accepted.
    import base64
    if not LICENSE_PUBLIC_KEY.exists():
        raise BuildFailure(f'{LICENSE_PUBLIC_KEY.name} is missing from Setup\\Program. Copy it from the Commercial package '
            f'(Alabaster & Thread Software provides it) into Setup\\Program, then build again.')
    text = LICENSE_PUBLIC_KEY.read_text(encoding='ascii', errors='replace')
    try:
        raw = base64.b64decode(''.join(l.strip() for l in text.splitlines() if l.strip() and not l.startswith('#')), validate=True)
    except ValueError: raw = b''
    if len(raw) != 32:
        raise BuildFailure(f'{LICENSE_PUBLIC_KEY.name} is not a valid license public key. Copy it again from the Commercial package.')
    write(f'License public key found: {LICENSE_PUBLIC_KEY.name} (SHA-256 {hashlib.sha256(raw).hexdigest()[:16]}).')
    return raw

def write_key_module(raw: bytes, folder: Path=KEY_MODULE_DIR) -> Path:
    # Public key as a module PyInstaller compiles into the .exe.
    import base64
    folder.mkdir(parents=True, exist_ok=True); path = folder / f'{KEY_MODULE}.py'
    path.write_text('# Generated by the Ariadne Key builder for this build. Do not edit and do not ship.\n'
        '# The Commercial Edition checks license codes with this public key (not secret).\n'
        f"PUBLIC_KEY_B64='{base64.b64encode(raw).decode('ascii')}'\n", encoding='ascii')
    return path

def is_real_folder(path: Path) -> bool:
    # A real folder, not a link or junction (deleting through one would delete elsewhere).
    junction = getattr(path, 'is_junction', lambda: False)()
    return path.is_dir() and not path.is_symlink() and not junction

def is_program_folder(path: Path) -> bool:
    # Only a folder this builder made (READ_ME_FIRST.txt or base_library.zip inside).
    return is_real_folder(path) and ((path / READ_ME_FIRST).is_file() or (path / 'base_library.zip').is_file())

def remove_program_folder(path: Path):
    if not path.exists() and not path.is_symlink(): return
    if not is_program_folder(path):
        raise BuildFailure(f'{path} is not a program folder made by this builder (or it is a link), so it was not deleted. '
            'Move it out of the portable folder yourself, then build again.')
    shutil.rmtree(path)

def program_in_use(exe: Path) -> bool:
    # Windows will not open a running program for writing.
    if not exe.exists(): return False
    try:
        with exe.open('r+b'): return False
    except OSError: return True

def program_files(exe: Path, folder: Path) -> list[tuple[str, Path]]:
    # (path with backslashes, file) for every program file; READ_ME_FIRST.txt is left out.
    rows = [(exe.name, exe)]
    for path in sorted(p for p in folder.rglob('*') if p.is_file()):
        rel = path.relative_to(folder)
        if rel.as_posix() == READ_ME_FIRST: continue
        rows.append(('\\'.join((PROGRAM_FOLDER,) + rel.parts), path))
    return rows

def program_files_list_text(rows) -> str:
    head = [f'# Ariadne Key v{VERSION} {EDITION} Edition - program files and their SHA-256 checksums, made by the builder {datetime.now():%m/%d/%Y %I:%M %p}.',
        '# Each line: checksum, two spaces, the path inside the portable folder.',
        '# Checked by Ariadne Key (automatically after start) and by',
        '# Ariadne_Key_Support\\Check_Program_Files.bat. Do not edit. Rebuilding makes a new list.',
        f'# To check only the program by hand: certutil -hashfile {APP}.exe SHA256  (in the portable folder)']
    return '\r\n'.join(head + [f'{sha256(path)}  {rel}' for rel, path in rows]) + '\r\n'

def version_info_text() -> str:
    # The .exe's Properties > Details: the business and the version only (nothing from this computer).
    numbers = tuple((list(map(int, VERSION.split('.'))) + [0, 0, 0, 0])[:4])
    strings = [('CompanyName', 'Alabaster & Thread Software'), ('FileDescription', 'Ariadne Key'), ('FileVersion', VERSION),
        ('InternalName', APP), ('LegalCopyright', '(c) 2026 Alabaster & Thread Software. All rights reserved.'),
        ('OriginalFilename', f'{APP}.exe'), ('ProductName', f'Ariadne Key {EDITION} Edition'), ('ProductVersion', VERSION)]
    return ('VSVersionInfo(\n  ffi=FixedFileInfo(filevers=%r, prodvers=%r, mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),\n'
        '  kids=[StringFileInfo([StringTable(\'040904B0\', [%s])]), VarFileInfo([VarStruct(\'Translation\', [1033, 1200])])])\n'
        % (numbers, numbers, ', '.join(f'StringStruct({k!r}, {v!r})' for k, v in strings)))

# ---- Licenses of the software built into the program ----
# installed only to build with; nothing of them is in the program
BUILD_TOOLS = {'altgraph', 'packaging', 'pefile', 'pip', 'pywin32-ctypes', 'setuptools'}
def python_license() -> str:
    # '' when Python's own LICENSE.txt is not where its installer puts it
    for folder in (sys.base_prefix, Path(os.__file__).parent):
        path = Path(folder) / 'LICENSE.txt'
        if path.is_file(): return path.read_text(encoding='utf-8', errors='replace').strip('\r\n')
    return ''

def package_licenses(site: Path) -> list[tuple[str, str, str]]:
    # (package, heading, license texts or '') of every installed package but pip, from the files the package installed.
    rows = []
    for info in sorted(site.glob('*.dist-info'), key=lambda p: p.name.casefold()):
        head = (info / 'METADATA').read_text(encoding='utf-8', errors='replace').split('\n\n', 1)[0]
        def field(name): return (re.findall(rf'^{name}: (.+)$', head, re.M) or [''])[0].strip()
        name = field('Name').casefold().replace('_', '-')
        if name == 'pip': continue
        files = sorted(p for p in info.rglob('*') if p.is_file() and re.match(r'(licen[cs]e|copying|notice|authors)', p.name, re.I))
        terms = field('License-Expression') or (field('License') if len(field('License')) < 80 else '')
        texts = [(f'[{p.name}]\n' if len(files) > 1 else '') + p.read_text(encoding='utf-8', errors='replace').strip('\r\n') for p in files]
        rows.append((name, f'{field("Name")} {field("Version")}' + (f' - {terms}' if terms else ''), '\n\n'.join(texts)))
    return rows

def third_party_text(site: Path) -> tuple[str, list[str]]:
    # The text of THIRD_PARTY_NOTICES.txt, and what is missing from it.
    line = '=' * 79; packages = package_licenses(site); python = python_license()
    missing = ([] if python else ['Python']) + [name for name, _, text in packages if not text and name not in BUILD_TOOLS]
    if not packages: missing.append('the installed packages')
    rows = [(f'Python {sys.version.split()[0]}, with Tcl/Tk and the other libraries in it', python or 'See https://docs.python.org/3.14/license.html')]
    rows += [(title, text or 'The package has no license file; see its page on https://pypi.org/.') for _, title, text in packages]
    out = [f'THIRD-PARTY NOTICES - ARIADNE KEY v{VERSION} {EDITION.upper()} EDITION', '',
        'Ariadne Key is made with the software listed here. Each part stays under its', 'own license, printed below as its makers publish it. A few packages are used',
        'only while the program is built (for example altgraph and pefile). PyInstaller', 'is under the GPL with an exception that allows programs built with it to have', 'any license.', '']
    out += [f'- {title}' for title, _ in rows] + ['- Libraries inside Python and lxml: Expat, libmpdec, HACL*, zlib, zlib-ng,', '  Zstandard, SQLite, libxml2, libxslt, GNU libiconv (LGPL 2.1 or later)']
    for title, text in rows: out += ['', line, title, line, text]
    out += ['', line, LIBRARY_LICENSES.read_text(encoding='utf-8').strip('\r\n')]
    return '\r\n'.join('\n'.join(out).replace('\r\n', '\n').replace('\r', '\n').replace('\x0c', '').split('\n')) + '\r\n', missing

def program_documents(for_release: bool) -> list[tuple[str, bytes]]:
    # README, LICENSE and NOTICE from beside the Setup folder and the third-party notices go with every copy of the program.
    # A program zip is not made without all of them; an ordinary build only says what is missing.
    text, missing = third_party_text(VENV / 'Lib' / 'site-packages')
    problems = [f'{n} is not in {ROOT}, where the zip has it' for n in DOCS if not (ROOT / n).is_file()] + [f'no license text was found for {n}' for n in missing]
    if problems and for_release:
        raise BuildFailure('The program zip needs every license and text file: ' + '; '.join(problems) + '.')
    for problem in problems: write(f'WARNING: {problem}. The program works without it.')
    place = lambda n: n if n == 'README.txt' else LICENSES + n
    return [(place(n), (ROOT / n).read_bytes()) for n in DOCS if (ROOT / n).is_file()] + [(place(THIRD_PARTY), text.encode('utf-8'))]

def make_program_zip(new_exe: Path, new_folder: Path, list_text: str, documents, target: Path) -> str:
    # The ready-made program: only files this build just made (from Build_Work, where the program never ran) and the text files,
    # so no database, backup, log, network key or license can get in. Returns the zip's SHA-256.
    support = 'Ariadne_Key_Support/'
    entries = [(rel.replace('\\', '/'), path.read_bytes()) for rel, path in program_files(new_exe, new_folder)]
    entries += [(f'{PROGRAM_FOLDER}/{READ_ME_FIRST}', (new_folder / READ_ME_FIRST).read_bytes()), (support + PROGRAM_FILES_LIST, list_text.encode('ascii')),
        (support + CHECKER.name, CHECKER.read_bytes()), (support + DB_CHECK.name, DB_CHECK.read_bytes())] + list(documents)
    refused = [n for n, _ in entries if re.search(r'\.(sqlite3?|db|log|pem|key|pfx|p12)(-\w+)?$', n, re.I)]
    if refused:
        raise BuildFailure('The program zip was not made; these files must not be in it: ' + ', '.join(refused[:5]))
    part = target.with_suffix('.part'); moment = time.localtime()[:6]
    with zipfile.ZipFile(part, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name, data in entries: z.writestr(zipfile.ZipInfo(name, moment), data, zipfile.ZIP_DEFLATED, 9)
    with zipfile.ZipFile(part) as z:
        if z.testzip() or len(z.namelist()) != len(entries):
            raise BuildFailure('The program zip could not be read back. Build again.')
    os.replace(part, target); digest = sha256(target)
    target.with_suffix('.sha256.txt').write_text(f'{digest}  {target.name}\r\n', encoding='ascii', newline='')
    return digest

# READ_ME_FIRST.txt placed in Ariadne_Key_Internal.
def read_me_first_text() -> str:
    return (f'ARIADNE KEY v{VERSION} - PROGRAM FILES\r\n\r\n'
        f'This folder holds the program files of Ariadne Key. {APP}.exe, next to\r\n'
        'this folder, needs every file in it.\r\n\r\n'
        '- Do not move, rename, edit or delete anything in this folder.\r\n'
        f'- Keep this folder next to {APP}.exe. To move or copy Ariadne Key, copy\r\n'
        '  the whole portable folder (the folder that contains the .exe).\r\n'
        f'- Shortcuts to {APP}.exe are fine (right-click > Send to > Desktop).\r\n'
        '- Your data is not in here: the database, backups, license and settings\r\n'
        '  are in the portable folder and its Ariadne_Key_Backups and\r\n'
        '  Ariadne_Key_Support folders.\r\n'
        '- If a file here is missing (for example removed by antivirus), Windows\r\n'
        '  shows an error before Ariadne Key opens. Run\r\n'
        '  Ariadne_Key_Support\\Check_Program_Files.bat to see which files, and how\r\n'
        '  to repair (see also PROGRAM FILES in the README.txt that came with\r\n'
        '  Ariadne Key).\r\n')

def recover_interrupted(out: Path=None):
    # After an interrupted build: put the renamed previous program back, or remove the leftover.
    out = out or OUT; internal, old = out / PROGRAM_FOLDER, out / f'{PROGRAM_FOLDER}.old'
    exe, exe_old = out / f'{APP}.exe', out / f'{APP}.exe.old'
    if old.exists() and not internal.exists() and is_program_folder(old):
        old.rename(internal); write(f'Restored {PROGRAM_FOLDER} from an interrupted build.')
    elif old.exists(): remove_program_folder(old)
    if exe_old.exists() and not exe.exists():
        exe_old.rename(exe); write(f'Restored {exe.name} from an interrupted build.')
    else: exe_old.unlink(missing_ok=True)

def install_program(new_exe: Path, new_folder: Path, list_text: str, out: Path=None):
    # Safe swap: copy in as .new, rename old to .old, rename new in, then delete .old. Any failure puts the
    # old program back. Data (database, backups, support files) is never touched.
    out = out or OUT; support = out / 'Ariadne_Key_Support'
    internal, staged, old = out / PROGRAM_FOLDER, out / f'{PROGRAM_FOLDER}.new', out / f'{PROGRAM_FOLDER}.old'
    exe, exe_new, exe_old = out / f'{APP}.exe', out / f'{APP}.exe.new', out / f'{APP}.exe.old'
    listing, list_new = support / PROGRAM_FILES_LIST, support / f'{PROGRAM_FILES_LIST}.new'
    out.mkdir(exist_ok=True); support.mkdir(exist_ok=True)
    recover_interrupted(out)
    if program_in_use(exe):
        raise BuildFailure(f'Ariadne Key v{VERSION} is open from {out}. Close it (also from the system tray), then build again.')
    if (internal.exists() or internal.is_symlink()) and not is_program_folder(internal):
        raise BuildFailure(f'{internal} is not a program folder made by this builder (or it is a link), so it was not replaced. Move it away yourself, then build again.')
    remove_program_folder(staged); exe_new.unlink(missing_ok=True)
    try:
        shutil.copytree(new_folder, staged); shutil.copy2(new_exe, exe_new)
        list_new.write_text(list_text, encoding='ascii', newline='')
    except OSError as e:
        if is_real_folder(staged): shutil.rmtree(staged, ignore_errors=True)  # made just now by this build
        exe_new.unlink(missing_ok=True); list_new.unlink(missing_ok=True)
        raise BuildFailure(f'Copying the new program into the portable folder failed ({e}); the previous program was not changed.') from e
    done = []
    try:
        if internal.exists(): internal.rename(old); done.append('internal_old')
        if exe.exists(): exe.rename(exe_old); done.append('exe_old')
        staged.rename(internal); done.append('internal_new')
        exe_new.rename(exe); done.append('exe_new')
        os.replace(list_new, listing); done.append('list')
    except (OSError, KeyboardInterrupt) as e:
        # Ctrl+C here also puts the previous program back.
        write(f'Putting the new program in place failed ({e!r}); putting the previous program back.')
        try:
            if 'exe_new' in done: exe.rename(exe_new)
            if 'internal_new' in done: internal.rename(staged)
            if 'exe_old' in done: exe_old.rename(exe)
            if 'internal_old' in done: old.rename(internal)
        except OSError as e2:
            raise BuildFailure(f'The previous program could not be put back automatically ({e2}). In {out}, rename {old.name} back to '
                f'{PROGRAM_FOLDER} and {exe_old.name} back to {exe.name} (if they exist). Your data was not touched.') from e
        for item in (staged,):
            try: remove_program_folder(item)
            except (OSError, BuildFailure): pass
        exe_new.unlink(missing_ok=True); list_new.unlink(missing_ok=True)
        if isinstance(e, KeyboardInterrupt): raise
        raise BuildFailure(f'The new program could not be put in place ({e}); the previous program was kept. If Ariadne Key is open, close it and build again.') from e
    try: remove_program_folder(old); exe_old.unlink(missing_ok=True)
    except (OSError, BuildFailure) as e:
        write(f'WARNING: the previous program files could not be deleted yet ({e}); the next build removes them.')

def verify_installed(out: Path=None) -> int:
    # Same check the program does.
    out = out or OUT; listing = out / 'Ariadne_Key_Support' / PROGRAM_FILES_LIST; bad = []; count = 0
    for line in listing.read_text(encoding='ascii').splitlines():
        if not line or line.startswith('#'): continue
        digest, rel = line.split('  ', 1); count += 1; path = out.joinpath(*rel.split('\\'))
        if not path.is_file() or sha256(path) != digest: bad.append(rel)
    if bad:
        raise BuildFailure(f'{len(bad)} installed program file(s) do not match the list, for example {bad[0]}. Build again.')
    return count

def write(text=''):
    line = f'[{datetime.now():%Y-%m-%d %H:%M:%S}] {text}' if text else ''
    print(line, flush=True)
    with LOG.open('a', encoding='utf-8', newline='\n') as f: f.write(line + '\n'); f.flush()

def running(pid: int) -> bool:
    try:
        os.kill(pid, 0); return True
    except OSError: return False

def stop_child():
    global CURRENT
    if CURRENT is None or CURRENT.poll() is not None: return
    write(f'Requesting child-process termination: PID {CURRENT.pid}')
    try:
        subprocess.run(['taskkill', '/PID', str(CURRENT.pid), '/T', '/F'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)
    except Exception:
        try: CURRENT.kill()
        except Exception: pass

def cancel(signum=None, frame=None):
    write('Cancellation requested by user.'); stop_child(); raise KeyboardInterrupt

def run(label: str, command: list[str], cwd: Path | None=None):
    global CURRENT
    write(label); write('Command: ' + subprocess.list2cmdline(command))
    CURRENT = subprocess.Popen(command, cwd=cwd or SETUP, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding='utf-8', errors='replace', bufsize=1)
    assert CURRENT.stdout is not None
    for raw in iter(CURRENT.stdout.readline, ''):
        text = raw.rstrip('\r\n'); print(text, flush=True)
        with LOG.open('a', encoding='utf-8', newline='\n') as f: f.write(text + '\n'); f.flush()
    code = CURRENT.wait(); CURRENT = None
    write(f'Exit code: {code}')
    if code: raise BuildFailure(f'{label} failed with exit code {code}.')

def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''): h.update(chunk)
    return h.hexdigest()

def read_lock():
    # [(name, requirement)] from the lock, [] if none; a lock that disagrees with the pins is refused.
    if not PACKAGE_LOCK.exists(): return []
    rows = []
    for raw in PACKAGE_LOCK.read_text(encoding='utf-8').splitlines():
        line = raw.strip()
        if not line or line.startswith('#'): continue
        if '==' not in line or '--hash=sha256:' not in line:
            raise BuildFailure(f'{PACKAGE_LOCK.name} has an unexpected line: {line[:80]}')
        rows.append((line.split('==', 1)[0].strip().lower(), line))
    pinned = {x.lower().replace('_', '-') for x in BUILD_PACKAGES}
    have = {l.split(' ', 1)[0].lower() for n, l in rows}
    missing = sorted(pinned - have)
    if missing:
        raise BuildFailure(f'{PACKAGE_LOCK.name} does not match the pinned versions (missing {", ".join(missing)}). It belongs to other versions; delete it to record a new one.')
    return rows

def check_pip():
    # The pip in the build environment comes with Python's installer.
    out = subprocess.run(PIP + ['--version'], capture_output=True, text=True, encoding='utf-8', errors='replace')
    found = re.match(r'pip (\d+)\.(\d+)', out.stdout or '')
    write(f'[2/7] {found.group(0) if found else "No pip"} came with Python (python.org installer).')
    if not found or (int(found.group(1)), int(found.group(2))) < MIN_PIP:
        raise BuildFailure(f'pip {".".join(map(str, MIN_PIP))} or newer is needed; it comes with Python {".".join(map(str, MIN_PYTHON))} or newer from python.org. Install that Python again (with pip), then build again.')

def write_lock():
    # Name, version and SHA-256 of every installed file, from pip's reports.
    lines = {}
    for item in json.loads(REPORT.read_text(encoding='utf-8')).get('install', []):
        meta = item.get('metadata', {}); info = item.get('download_info', {}).get('archive_info', {})
        digest = (info.get('hashes') or {}).get('sha256') or (info.get('hash', '').split('=', 1)[1] if info.get('hash', '').startswith('sha256=') else '')
        if not digest:
            raise BuildFailure(f"pip did not report a SHA-256 for {meta.get('name')}; no lock file was written.")
        name = meta['name'].lower().replace('_', '-')
        lines[name] = f"{name}=={meta['version']} --hash=sha256:{digest}"
    REPORT.unlink(missing_ok=True)
    head = [f'# {APP} build package lock, recorded {datetime.now():%m/%d/%Y %I:%M %p} with Python {sys.version.split()[0]}.',
        '# Every package file the builder installs must match these SHA-256 hashes exactly.',
        '# Made by the first clean build of this version. pip is not listed: it comes with Python from python.org.']
    PACKAGE_LOCK.write_text('\n'.join(head + [lines[k] for k in sorted(lines)]) + '\n', encoding='utf-8')
    write(f'[3/7] Package hash lock written: {PACKAGE_LOCK.name} ({len(lines)} files).')

def longest_path(folder: Path) -> tuple[int, str]:
    longest = (0, '')
    for base, dirs, files in os.walk(folder):
        for name in files + dirs:
            full = os.path.join(base, name)
            if len(full) > longest[0]: longest = (len(full), full)
    return longest

def check_path_lengths():
    # Report the deepest path, so the 260-character limit is noticed before it breaks a build.
    length, where = longest_path(VENV)
    write(f'[3/7] Longest path in the build environment: {length} characters (limit {PATH_LIMIT}): {where}')
    if length > PATH_LIMIT - PATH_MARGIN:
        write(f'WARNING: only {PATH_LIMIT-length} characters to spare. Move the extracted folder somewhere shorter, '
            f'e.g. C:\\AK\\, if the build fails with missing files.')

# Build steps 1-7: checks, build environment, smoke test, PyInstaller, safe install, verify.
def main(options=()) -> int:
    LOGS.mkdir(exist_ok=True)
    LOG.write_text('', encoding='utf-8')
    if LOCK.exists():
        try: old = int(LOCK.read_text().strip())
        except (OSError, ValueError): old = 0
        if old and running(old):
            write(f'Another Ariadne Key v{VERSION} build is already active as PID {old}.'); return 3
        LOCK.unlink(missing_ok=True)
    LOCK.write_text(str(os.getpid()), encoding='ascii')
    signal.signal(signal.SIGINT, cancel)
    try:
        write(f'Alabaster & Thread Software - Ariadne Key v{VERSION} {EDITION} Edition build started.')
        unknown = [x for x in options if x != '--program-zip']
        if unknown: raise BuildFailure(f'Unknown option: {unknown[0]}')
        check_no_keys()
        key_raw = check_license_public_key() if COMMERCIAL else None
        write(f'Builder PID: {os.getpid()}'); write(f'Setup directory: {SETUP}')
        run('[1/7] Checking Python 3.14', [sys.executable, '--version'])
        if sys.version_info[:2] != (3, 14) or sys.version_info[:3] < MIN_PYTHON:
            need = '.'.join(map(str, MIN_PYTHON))
            raise BuildFailure(f'Python {need} or newer (3.14 series) is required; this computer has {sys.version.split()[0]}. '
                f'Install the latest Python 3.14 from python.org, then run the builder again. Older 3.14 '
                f'releases miss security fixes.')
        if platform.machine().upper() not in ('AMD64', 'X86_64') or sys.maxsize < 2**32:
            raise BuildFailure(f'Building needs a 64-bit Intel/AMD Windows PC with 64-bit Python; this computer reports '
                f'{platform.machine()} ({"64" if sys.maxsize>2**32 else "32"}-bit Python). The package hash lock only covers 64-bit Intel/AMD files.')
        locked = read_lock()
        stamp = json.dumps({'packages': BUILD_PACKAGES, 'cutoff': UPLOAD_CUTOFF, 'lock': sha256(PACKAGE_LOCK) if locked else None})
        if VENV.exists() and (not STAMP.exists() or STAMP.read_text(encoding='utf-8') != stamp):
            # A venv made for other versions or another cutoff is not trusted: start clean.
            write('[2/7] Build environment was made for different package versions; recreating it.')
            shutil.rmtree(VENV)
        if not PYTHON.exists():
            run('[2/7] Creating isolated build environment', [sys.executable, '-I', '-m', 'venv', str(VENV)])
            check_pip(); WORK.mkdir(exist_ok=True)
            if locked:
                write(f'[3/7] Package hash lock found: {PACKAGE_LOCK.name} ({len(locked)} files). Every download must match it.')
                requirements = WORK / 'build_lock_packages.txt'
                requirements.write_text('\n'.join(l for n, l in locked) + '\n', encoding='utf-8')
                try:
                    run('[3/7] Installing build packages (hash checked)', PIP + ['install'] + PIP_SAFE + ['--uploaded-prior-to', UPLOAD_CUTOFF, '--require-hashes', '--no-deps', '-r', str(requirements)])
                finally: requirements.unlink(missing_ok=True)
            else:
                write(f'[3/7] No package hash lock yet; this build will create {PACKAGE_LOCK.name}.')
                run('[3/7] Installing build packages: ' + ', '.join(BUILD_PACKAGES) + f' (files uploaded before {UPLOAD_CUTOFF} only)', PIP + ['install'] + PIP_SAFE + ['--uploaded-prior-to', UPLOAD_CUTOFF, '--report', str(REPORT)] + BUILD_PACKAGES)
                write_lock()
                stamp = json.dumps({'packages': BUILD_PACKAGES, 'cutoff': UPLOAD_CUTOFF, 'lock': sha256(PACKAGE_LOCK)})
            STAMP.write_text(stamp, encoding='utf-8')
        else:
            write('[2/7] Reusing build environment.')
            write('[3/7] Build packages already installed: ' + ', '.join(BUILD_PACKAGES))
        run('[3/7] Checking installed packages are consistent', PIP + ['check'])
        run('[3/7] Installed package versions', PIP + ['--isolated', 'list', '--format=freeze', '--disable-pip-version-check'])
        check_path_lengths()
        run('[4/7] Compiling source files', [str(PYTHON), '-m', 'py_compile', 'ariadne_key_v1_0.py', 'ariadne_key_reports_v1_0.py', DB_CHECK.name] + (['ariadne_key_network_v1_0.py'] if COMMERCIAL else []), cwd=PROGRAM)
        WORK.mkdir(exist_ok=True); smoke = WORK / 'smoke_test.py'
        smoke.write_text(SMOKE_TEST, encoding='utf-8')
        run('[4b/7] Smoke test: records, reports and backups', [str(PYTHON), '-B', '-I', str(smoke), str(PROGRAM), EDITION, PROGRAM_FOLDER, PROGRAM_FILES_LIST])
        shutil.rmtree(PROGRAM / '__pycache__', ignore_errors=True)  # from step 4
        documents = program_documents('--program-zip' in options)
        for folder in (WORK / 'work', WORK / 'dist', SETUP / 'build', SETUP / 'dist'):
            if folder.exists(): shutil.rmtree(folder)
        if COMMERCIAL:
            module = write_key_module(key_raw)
            run('[4c/7] Checking the license key module', [str(PYTHON), '-I', '-c', "import sys; sys.path[:0]=[r'" + str(module.parent) + "',r'" + str(PROGRAM) + "']; "
                    "import ariadne_key_network_v1_0 as n, " + KEY_MODULE + " as k; assert n.embedded_public_key()==k.PUBLIC_KEY_B64 and n.load_public_key() is not None; assert hasattr(n.Handler,'edit_link') and n.page_address('/record?n=A-1&saved=1')=='/record?n=A-1'; print('License key module OK')"])
        icon = PROGRAM / 'Ariadne_Key_v1_0.ico'
        args = [str(PYINSTALLER), '--noconfirm', '--clean', '--onedir', '--contents-directory', PROGRAM_FOLDER, '--windowed', '--name', APP, '--specpath', str(WORK), '--workpath', str(WORK / 'work'), '--distpath', str(WORK / 'dist'), '--paths', str(PROGRAM),
            '--icon', str(icon), '--version-file', str(VERSION_FILE), '--add-data', f'{icon};.', '--hidden-import', 'ariadne_key_reports_v1_0', '--hidden-import', 'docx', '--collect-all', 'docx',
            # ReportLab for PDF reports (its font tables are loaded by name); it needs Pillow at import.
            # charset-normalizer is only used by a ReportLab part Ariadne Key does not use.
            '--collect-submodules', 'reportlab.pdfbase', '--hidden-import', 'reportlab.rl_settings', '--exclude-module', 'charset_normalizer']
        # Commercial: include the network module. Noncommercial: exclude it and cryptography.
        args += ['--hidden-import', 'ariadne_key_network_v1_0', '--paths', str(KEY_MODULE_DIR), '--hidden-import', KEY_MODULE] if COMMERCIAL else ['--exclude-module', 'ariadne_key_network_v1_0', '--exclude-module', 'cryptography', f'--exclude-module={KEY_MODULE}']
        args.append(str(PROGRAM / 'ariadne_key_v1_0.py'))
        WORK.mkdir(exist_ok=True); VERSION_FILE.write_text(version_info_text(), encoding='utf-8')
        run('[5/7] Building the program with PyInstaller', args)
        built = WORK / 'dist' / APP; built_exe = built / f'{APP}.exe'; built_folder = built / PROGRAM_FOLDER
        if not built_exe.is_file() or not built_folder.is_dir():
            raise BuildFailure(f'PyInstaller did not create {APP}.exe and {PROGRAM_FOLDER}.')
        # No key or certificate file may end up in the program folder.
        leaked = [p for p in built_folder.rglob('*') if p.is_file() and (p.name == LICENSE_PUBLIC_KEY.name or p.name == f'{KEY_MODULE}.py' or p.suffix.lower() in ('.pem', '.key', '.pfx', '.p12'))]
        if leaked:
            raise BuildFailure('A key file was found in the built program: ' + ', '.join(p.name for p in leaked[:5]))
        (built_folder / READ_ME_FIRST).write_text(read_me_first_text(), encoding='ascii', newline='')
        rows = program_files(built_exe, built_folder)
        write('[6/7] Putting the program in the portable folder (the previous program is replaced only when the new one is in place).')
        # Replace only program files; an existing database, backups and log are kept.
        listing = program_files_list_text(rows)
        install_program(built_exe, built_folder, listing)
        SUPPORT = OUT / 'Ariadne_Key_Support'
        for source in (DB_CHECK, CHECKER): shutil.copy2(source, SUPPORT / source.name)
        (OUT / LICENSES).mkdir(exist_ok=True)
        for name, data in documents: (OUT / name).write_bytes(data)
        exe = OUT / f'{APP}.exe'
        write('[7/7] Verifying output.')
        count = verify_installed(); digest = sha256(exe)
        internal = [p for p in (OUT / PROGRAM_FOLDER).rglob('*') if p.is_file()]
        write(f'EXE: {exe.name}, {exe.stat().st_size:,} bytes, SHA-256 {digest}')
        write(f'{PROGRAM_FOLDER}: {len(internal)} files, {sum(p.stat().st_size for p in internal)/1048576:.1f} MB')
        write(f'All {count} program files match {SUPPORT.name}\\{PROGRAM_FILES_LIST}.')
        for item in sorted(p for p in OUT.iterdir() if p.is_file()) + sorted(p for p in SUPPORT.iterdir() if p.is_file()):
            write(f'Output file: {item.relative_to(OUT)} ({item.stat().st_size:,} bytes)')
        length, where = longest_path(OUT)
        write(f'Longest path in the portable folder: {length} characters (limit {PATH_LIMIT}): {where}')
        if length > PATH_LIMIT - PATH_MARGIN:
            write(f'WARNING: only {PATH_LIMIT-length} characters to spare. Keep the portable folder in a shorter location, e.g. C:\\AK\\, or Windows may fail to open some program files.')
        if '--program-zip' in options:
            digest = make_program_zip(built_exe, built_folder, listing, documents, PROGRAM_ZIP)
            write(f'Program zip: {PROGRAM_ZIP} ({PROGRAM_ZIP.stat().st_size / 1048576:.1f} MB)')
            write(f'Program zip SHA-256: {digest}')
        if WORK.exists(): shutil.rmtree(WORK)
        write(f'Build completed successfully in {time.monotonic()-START:.1f} seconds.')
        write(f'Output: {OUT}'); write('The builder did not open or change any existing ariadne_key.sqlite3.')
        return 0
    except KeyboardInterrupt:
        write('BUILD CANCELLED. Build_Work was kept for diagnosis.'); return 130
    except Exception as e:
        write(f'BUILD FAILED: {type(e).__name__}: {e}')
        write('Build_Work was kept for diagnosis. The database was not accessed.'); return 1
    finally:
        stop_child(); LOCK.unlink(missing_ok=True)

if __name__ == '__main__': raise SystemExit(main(sys.argv[1:]))
