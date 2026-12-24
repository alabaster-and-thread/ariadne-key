# Alabaster & Thread Software
# Ariadne Key: customizable record keeping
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
# no subprocess / tempfile: PDFs need no Word helper
import calendar, ctypes, filecmp, functools, logging, logging.handlers, math, os, queue, re, sqlite3, sys, weakref, tkinter as tk, tkinter.font as tkfont, threading, time, types, hashlib, json, shutil
from ariadne_key_reports_v1_0 import generate_report_docx, generate_report_pdf, REPORT_FIELDS, REPORT_TITLE, REPORT_SUBTITLE, REPORT_CONTACT
# Commercial Edition only: the network module is missing from the Noncommercial package.
try:
    import ariadne_key_network_v1_0 as network
except ModuleNotFoundError as missing:
    # A missing package inside the network module is a real error.
    if missing.name != 'ariadne_key_network_v1_0':
        raise
    network = None
from contextlib import closing
from datetime import date, datetime, timedelta
from pathlib import Path, PureWindowsPath
from tkinter import messagebox, ttk, filedialog

VERSION = '1.0'
APP_NAME = 'Ariadne Key'
# SQLite application_id: marks database files made or opened by Ariadne Key
DB_FORMAT_ID = 1781095113
# SQLite user_version: the layout of the tables. A later version that changes the layout raises it and converts
# databases with a lower number; a database with a higher number is refused (database_problem).
DB_LAYOUT = 1
EDITION = 'Commercial' if network else 'Noncommercial'
# Public author/publisher name.
COPYRIGHT = '\u00a9 2026 Alabaster & Thread Software. All rights reserved.'
def rights_statement(licensee=None):
    # Rights line at the bottom of Home, Settings and the network pages.
    if not network:
        return COPYRIGHT + ' Free for noncommercial use under PolyForm Noncommercial 1.0.0. Commercial use requires a commercial license.'
    if licensee:
        return COPYRIGHT + f' Commercial Edition, licensed to {licensee} under the Ariadne Key Commercial License.'
    return COPYRIGHT + ' Commercial Edition. Use requires an Ariadne Key Commercial License.'
RIGHTS_STATEMENT = rights_statement()
# License terms click-through. The first time Ariadne Key starts (before the database is opened or made)
# a window shows TERMS_NOTICE and the edition's own license: the PolyForm Noncommercial License 1.0.0 (this text,
# the same as LICENSE.txt) or, in the Commercial Edition, the network module's LICENSE_TEXT. I Accept (after the
# tick box) continues; Decline or closing the window ends the program. Accepting is saved in app_settings
# license_terms (edition, a fingerprint of the text shown, date and time; no user name); it is asked again only
# when that text changes. There is no separate EULA: PolyForm's own Acceptance section asks
# for agreement; the notice adds no terms.
# payment information
TERMS_NOTICE = ('Before you accept: Ariadne Key runs only on your computers, and Alabaster & Thread Software never receives or '
    'sees your records. You are responsible for your data, its protection and any privacy law that applies to it. Ariadne '
    'Key is not designed or certified for health information about people. Do not store payment card, bank account or other '
    'payment processing information in Ariadne Key.')
NONCOMMERCIAL_LICENSE_TEXT = """Licensor: Alabaster & Thread Software
Required Notice: Copyright 2026 Alabaster & Thread Software

# PolyForm Noncommercial License 1.0.0

<https://polyformproject.org/licenses/noncommercial/1.0.0>

## Acceptance

In order to get any license under these terms, you must agree to them as both strict obligations and conditions to all your licenses.

## Copyright License

The licensor grants you a copyright license for the software to do everything you might do with the software that would otherwise infringe the licensor's copyright in it for any permitted purpose.  However, you may only distribute the software according to [Distribution License](#distribution-license) and make changes or new works based on the software according to [Changes and New Works License](#changes-and-new-works-license).

## Distribution License

The licensor grants you an additional copyright license to distribute copies of the software.  Your license to distribute covers distributing the software with changes and new works permitted by [Changes and New Works License](#changes-and-new-works-license).

## Notices

You must ensure that anyone who gets a copy of any part of the software from you also gets a copy of these terms or the URL for them above, as well as copies of any plain-text lines beginning with `Required Notice:` that the licensor provided with the software.  For example:

> Required Notice: Copyright Yoyodyne, Inc. (http://example.com)

## Changes and New Works License

The licensor grants you an additional copyright license to make changes and new works based on the software for any permitted purpose.

## Patent License

The licensor grants you a patent license for the software that covers patent claims the licensor can license, or becomes able to license, that you would infringe by using the software.

## Noncommercial Purposes

Any noncommercial purpose is a permitted purpose.

## Personal Uses

Personal use for research, experiment, and testing for the benefit of public knowledge, personal study, private entertainment, hobby projects, amateur pursuits, or religious observance, without any anticipated commercial application, is use for a permitted purpose.

## Noncommercial Organizations

Use by any charitable organization, educational institution, public research organization, public safety or health organization, environmental protection organization, or government institution is use for a permitted purpose regardless of the source of funding or obligations resulting from the funding.

## Fair Use

You may have "fair use" rights for the software under the law. These terms do not limit them.

## No Other Rights

These terms do not allow you to sublicense or transfer any of your licenses to anyone else, or prevent the licensor from granting licenses to anyone else.  These terms do not imply any other licenses.

## Patent Defense

If you make any written claim that the software infringes or contributes to infringement of any patent, your patent license for the software granted under these terms ends immediately. If your company makes such a claim, your patent license ends immediately for work on behalf of your company.

## Violations

The first time you are notified in writing that you have violated any of these terms, or done anything with the software not covered by your licenses, your licenses can nonetheless continue if you come into full compliance with these terms, and take practical steps to correct past violations, within 32 days of receiving notice.  Otherwise, all your licenses end immediately.

## No Liability

***As far as the law allows, the software comes as is, without any warranty or condition, and the licensor will not be liable to you for any damages arising out of these terms or the use or nature of the software, under any kind of legal claim.***

## Definitions

The **licensor** is the individual or entity offering these terms, and the **software** is the software the licensor makes available under these terms.

**You** refers to the individual or entity agreeing to these terms.

**Your company** is any legal entity, sole proprietorship, or other kind of organization that you work for, plus all organizations that have control over, are under the control of, or are under common control with that organization.  **Control** means ownership of substantially all the assets of an entity, or the power to direct its management and policies by vote, contract, or otherwise.  Control can be direct or indirect.

**Your licenses** are all the licenses granted to you for the software under these terms.

**Use** means anything you do with the software requiring one of your licenses."""
def license_text():
    return getattr(network, 'LICENSE_TEXT', '') if network else NONCOMMERCIAL_LICENSE_TEXT
def terms_fingerprint():
    return hashlib.sha256((TERMS_NOTICE + '\n\n' + license_text()).encode('utf-8')).hexdigest()[:16]
def terms_accepted(path=None):
    # True when this database already holds an acceptance of exactly the text shown now (read-only look: a missing
    # database is not made here).
    path = Path(path or DBFILE)
    if not path.is_file(): return False
    try:
        with closing(sqlite3.connect(f'{path.resolve().as_uri()}?mode=ro', uri=True, timeout=5)) as c:
            row = c.execute("SELECT setting_value FROM app_settings WHERE setting_key='license_terms'").fetchone()
        saved = json.loads(row[0]) if row else {}
        return saved.get('fingerprint') == terms_fingerprint() and saved.get('edition') == EDITION
    except Exception: return False
def peek_theme(path=None):
    # The theme saved in the database, read before it is opened (the License Terms window comes first); dark
    # for a new database.
    path = Path(path or DBFILE)
    if not path.is_file(): return 'dark'
    try:
        with closing(sqlite3.connect(f'{path.resolve().as_uri()}?mode=ro', uri=True, timeout=5)) as c:
            row = c.execute("SELECT setting_value FROM app_settings WHERE setting_key='ui_theme'").fetchone()
        return 'light' if row and str(row[0]).strip().casefold() == 'light' else 'dark'
    except Exception: return 'dark'
def peek_plain_titles(path=None):
    # Page Setup > Plain Titles, read before the database is opened (for the License Terms window).
    path = Path(path or DBFILE)
    if not path.is_file(): return False
    try:
        with closing(sqlite3.connect(f'{path.resolve().as_uri()}?mode=ro', uri=True, timeout=5)) as c:
            row = c.execute("SELECT setting_value FROM app_settings WHERE setting_key='plain_titles'").fetchone()
        return bool(row) and str(row[0]).strip() == '1'
    except Exception: return False
def set_plain_titles(on):
    # takes effect with the next set_palette (apply_theme recolors what is open).
    global PLAIN_TITLES; PLAIN_TITLES = bool(on)
def terms_record():
    return json.dumps({'edition': EDITION, 'fingerprint': terms_fingerprint(), 'accepted': datetime.now().isoformat(timespec='seconds')})
# Display scaling: sizes are written for 100% (96 DPI); px() scales them by UI_SCALE, set at startup.
UI_SCALE = 1.0
def detect_ui_scale(root):
    # up to 500% (5K and 8K monitors), and below 100% on small screens (screen_fit)
    try: return scale_of(float(root.tk.call('tk', 'scaling')))
    except Exception: return 1.0
def scale_of(points):
    # UI_SCALE for this many pixels per point
    scale = points / (96 / 72)
    return 1.0 if 0.97 <= scale < 1.05 else round(min(max(scale, SCREEN_FIT_MIN), 5.0), 3)
_FONT_SPELLINGS = {}
def font_spelling(scale, name='Calibri'):
    # Tk keeps the pixels of a font named (Calibri, 12) as long as something uses it, also after the display scaling changed;
    # Windows ignores capitals in font names, so each scaling gets its own spelling and with it its own pixels.
    number = _FONT_SPELLINGS.setdefault(scale, len(_FONT_SPELLINGS)) % 128
    return ''.join(c.swapcase() if number >> i & 1 else c for i, c in enumerate(name))
# Small screens such as 1280 x 720: the program is laid out for a work area of at least 1366 x 720 (at
# 100%); on a smaller one (in logical pixels, after Windows scaling) everything is drawn smaller in proportion, at
# least 70%. 1366 x 768 and larger, and 4K / 5K / 8K at their usual scaling, are drawn at 100% of their scaling.
# at least 70%, so 4:3 (1024 x 768), 5:4 and upright screens fit too.
SCREEN_FIT_BASE = (1366, 720); SCREEN_FIT_MIN = 0.7
# the main window opens at most this many times as wide as the work area is high (21:9, 32:9)
APP_WIDEST = 1.9
def app_width(sw, sh, share):
    # The main window's width: this share of the work area, at least 1150 (scaled), never past the screen.
    return min(sw - 40, max(px(1150), min(round(sw * share), round(sh * APP_WIDEST))))
def screen_fit(width, height, dpi=96):
    try: w, h = width * 96 / (dpi or 96), height * 96 / (dpi or 96)
    except (TypeError, ValueError, ZeroDivisionError): return 1.0
    if w <= 0 or h <= 0: return 1.0
    return round(max(SCREEN_FIT_MIN, min(1.0, w / SCREEN_FIT_BASE[0], h / SCREEN_FIT_BASE[1])), 3)
def px(value): return int(round(value * UI_SCALE)) if value else value
# ---- One display scaling per window ----
# A window moved to a monitor with another scaling is drawn at that monitor's scaling; the others keep theirs. A Look holds
# what depends on the scaling: px(), Tk's points, the font spellings, the program's five fonts and the ttk styles (their names
# begin with the look's prefix). Whatever runs for a window runs with its look (LookCall for events and timers, own_look for
# methods). LOOKS stays empty, and all of this unused, while every window has the scaling the program started at.
# the look in use, the window it is for
CODE_FONT = 'Consolas'; STYLE_PREFIX = ''; LOOKS = {}; LOOK_NOW = [None, None]
LOOK_FONTS = ('input_font', 'field_font', 'heading_font', 'home_font', 'subtitle_font')
TTK_KINDS = {'ttk::button': 'TButton', 'ttk::checkbutton': 'TCheckbutton', 'ttk::radiobutton': 'TRadiobutton', 'ttk::entry': 'TEntry',
    'ttk::combobox': 'TCombobox', 'ttk::spinbox': 'TSpinbox', 'ttk::treeview': 'Treeview'}
class Look:
    def __init__(self, app, scale, points, prefix):
        self.app = app; self.scale = scale; self.points = points; self.prefix = prefix; self.fonts = {}
        self.held = []
        self.family = font_spelling(scale); self.code = font_spelling(scale, 'Consolas')
    def use(self):
        global UI_SCALE, INPUT_FONT, CODE_FONT, STYLE_PREFIX
        LOOK_NOW[0] = self; UI_SCALE = self.scale; INPUT_FONT = self.family; CODE_FONT = self.code
        STYLE_PREFIX = self.prefix
        self.app.tk.call('tk', 'scaling', self.points); self.app.__dict__.update(self.fonts)
    def hold(self):
        # Hidden labels keep the fonts the styles name: Tk would measure a freed one again at whatever scaling is in use.
        n = self.app.font_size; old = self.held
        named = [(INPUT_FONT, n), (INPUT_FONT, n, 'bold'), (INPUT_FONT, max(10, n - 1)), (INPUT_FONT, 12, 'bold')]
        self.held = [tk.Label(self.app, font=f) for f in list(self.fonts.values()) + named]
        for label in old: label.destroy()
def monitor_scale(monitor):
    # (UI_SCALE, pixels per point) on this monitor
    points = monitor[1] / 72.0 * screen_fit(monitor[0][2], monitor[0][3], monitor[1])
    return scale_of(points), points
def look_of(window): return window.__dict__.get('_look') or next(iter(LOOKS.values()))
def own_window(widget):
    # The window a widget is in; None for what is in none (a variable).
    try:
        known = widget.__dict__.get('_window')
        if known is None: known = widget._window = widget.winfo_toplevel()
        return known if isinstance(known, (tk.Tk, tk.Toplevel)) else None
    except Exception: return None
def use_window(window):
    global MONITOR
    LOOK_NOW[1] = window; look = look_of(window); MONITOR = window.__dict__.get('_monitor') or MONITOR
    if look is not LOOK_NOW[0]: look.use()
class drawn_for:
    # with drawn_for(widget): sizes, fonts and styles of the window the widget is in.
    def __init__(self, widget): self.widget = widget
    def __enter__(self):
        self.before = LOOK_NOW[1]
        if LOOKS:
            window = own_window(self.widget)
            if window is not None and (window is not self.before or look_of(window) is not LOOK_NOW[0]):
                use_window(window)
    def __exit__(self, *problem):
        if not LOOKS: return
        back = self.before
        try:
            if back is None or not back.winfo_exists(): back = next(iter(LOOKS.values())).app
            use_window(back)
        except tk.TclError: pass  # the program is closing
class LookCall(getattr(tk, 'CallWrapper', object)):
    # Every event, button and timer of a widget runs with the look of its window.
    def __call__(self, *args):
        if not LOOKS: return super().__call__(*args)
        with drawn_for(self.widget): return super().__call__(*args)
if hasattr(tk, 'CallWrapper'): tk.CallWrapper = LookCall
def own_look(method):
    @functools.wraps(method)
    def run(self, *args, **options):
        # a frame being made has no window yet: its parent's
        widget = args[0] if method.__name__ == '__init__' and args else self
        if own_window(widget) is LOOK_NOW[1]: return method(self, *args, **options)
        with drawn_for(widget): return method(self, *args, **options)
    return run
def popdown_font(box):
    # The list of a dropdown takes its font from its own window (Tk makes that list when it is first opened).
    try:
        with drawn_for(box):
            name = str(box.tk.call('ttk::combobox::PopdownWindow', str(box)))
            box.tk.call(f'{name}.f.l', 'configure', '-font', str(own_window(box)._root().input_font))
    except (tk.TclError, AttributeError): pass
def start_looks(app):
    # The first window met a second scaling: from here on every window has a look.
    first = Look(app, UI_SCALE, float(app.tk.call('tk', 'scaling')), '')
    first.fonts = {k: getattr(app, k) for k in LOOK_FONTS}
    LOOKS[first.scale] = first; LOOK_NOW[:] = [first, app]; app._look = first; first.hold()
    make_ttk, make_window = ttk.Widget.__init__, tk.Toplevel.__init__
    def ttk_made(self, master, widgetname, kw=None):
        kw = dict(kw or {}); window = own_window(master) if master is not None else None
        prefix = look_of(window).prefix if window is not None else STYLE_PREFIX
        if prefix and widgetname in TTK_KINDS:
            kw['style'] = prefix + (kw.get('style') or TTK_KINDS[widgetname])
        if widgetname == 'ttk::combobox': kw.setdefault('postcommand', lambda: popdown_font(self))
        make_ttk(self, master, widgetname, kw)
    def window_made(self, *args, **options):
        make_window(self, *args, **options); self._look = LOOK_NOW[0]; self._monitor = MONITOR
    ttk.Widget.__init__ = ttk_made; tk.Toplevel.__init__ = window_made
    own = [c for c in list(globals().values()) if isinstance(c, type) and c.__module__ == __name__ and (issubclass(c, tk.Misc) or c is RecordFormWindowMixin)]
    for c in own:
        for name, item in list(vars(c).items()):
            if not isinstance(item, types.FunctionType) or name in LOOK_FREE: continue
            if name == '__init__' and issubclass(c, (tk.Tk, tk.Toplevel)): continue
            setattr(c, name, own_look(item))
# methods of the program that place or finish another window: they keep the look they are called with
LOOK_FREE = frozenset({'center_window', 'window_place', 'finish_child_window', 'apply_titlebar', 'safe_dark_titlebar', 'schedule_titlebar', 'apply_dark_titlebar',
        'schedule_dark_titlebar', 'hold_size', 'rescale', 'rescale_window', 'follow_monitor', 'style', 'app_setting', 'set_app_setting', 'report_callback_exception'})
def look_for(app, monitor):
    # The look for a monitor's scaling, made when it is first needed.
    scale, points = monitor_scale(monitor)
    if scale not in LOOKS:
        before = LOOK_NOW[0]; look = Look(app, scale, points, f'k{len(LOOKS)}.')
        look.fonts = dict(before.fonts); look.use()
        try:
            look.fonts = {k: tkfont.Font(app, family=f.cget('family'), size=f.cget('size'), weight=f.cget('weight')) for k, f in before.fonts.items()}
            LOOKS[scale] = look; look.use(); look.hold(); app.style()
        finally: before.use()
    return LOOKS[scale]
class Rescaler:
    # Changes the measures, fonts and styles of one open window from its old look to its new one, in place: what is typed,
    # chosen and scrolled stays.
    TK = ('Frame', 'Label', 'Canvas', 'Text', 'Button', 'Checkbutton', 'Radiobutton', 'Listbox', 'Toplevel', 'Labelframe')
    SIZES = ('padx', 'pady', 'wraplength', 'highlightthickness', 'borderwidth', 'selectborderwidth', 'spacing1', 'spacing2', 'spacing3', 'insertwidth', 'yscrollincrement')
    def __init__(self, old, new): self.old, self.new, self.ratio = old, new, new.scale / old.scale
    def measure(self, widget, key, value):
        # The new number, None for nothing to change. The exact value is kept beside the rounded one, so moving to and fro
        # does not add up to other sizes.
        try: value = float(str(value))
        except ValueError: return None
        kept = widget.__dict__.setdefault('_exact', {}); last = kept.get(key)
        # (lines of one pixel stay one pixel)
        if not value or abs(value) == 1 and not last: return None
        exact = (last[1] if last and last[0] == value else value) * self.ratio
        number = int(round(exact)) or (1 if exact > 0 else -1); kept[key] = (number, exact); return number
    def pads(self, widget, info, prefix, keys):
        # padx=5 or padx=(5, 10) and the like, of pack, grid and place
        out = {}
        for key in keys:
            value = info.get(key)
            parts = list(value) if isinstance(value, (tuple, list)) else str(value if value is not None else '').replace('{', ' ').replace('}', ' ').split()
            numbers = [self.measure(widget, f'{prefix}.{key}.{i}', part) for i, part in enumerate(parts)]
            if all(number is None for number in numbers): continue
            new = [int(float(str(part))) if number is None else number for number, part in zip(numbers, parts)]
            out[key] = new[0] if len(new) == 1 else tuple(new)
        return out
    def font(self, app, value):
        # The same font in the new look; None when it stays.
        value = str(value)
        for name, font in self.old.fonts.items():
            if value == str(font): return self.new.fonts[name]
        parts = value.replace('{', '').replace('}', '').split()
        names = {self.old.family: self.new.family, self.old.code: self.new.code}
        if len(parts) > 1 and parts[0] in names: return (names[parts[0]], int(float(parts[1])), *parts[2:])
        if len(parts) == 1 and value.startswith('font'):
            # a font made for this window: measured again
            made = tkfont.nametofont(value, app); made.configure(size=made.cget('size'))
        return None
    def widget(self, app, w):
        kind = w.winfo_class(); options = {}
        if kind in self.TK:
            for key in self.SIZES + (('width', 'height') if kind in ('Frame', 'Canvas', 'Toplevel') else ()):
                try: number = self.measure(w, key, w.cget(key))
                except tk.TclError: continue
                if number is not None: options[key] = number
        if kind in TTK_KINDS.values():
            style = str(w.cget('style')) or kind
            if self.old.prefix and style.startswith(self.old.prefix): style = style[len(self.old.prefix):]
            options['style'] = self.new.prefix + style
            if kind == 'TCombobox' and not str(w.cget('postcommand')):
                options['postcommand'] = lambda: popdown_font(w)
        try: font = self.font(app, w.cget('font'))
        except tk.TclError: font = None
        if font is not None: options['font'] = font
        if options: w.configure(**options)
        if kind == 'Text':
            for tag in w.tag_names():
                if tag == 'sel': continue
                marks = {k: self.measure(w, f'{tag}.{k}', w.tag_cget(tag, k)) for k in ('lmargin1', 'lmargin2', 'spacing1', 'spacing3')}
                marks = {k: v for k, v in marks.items() if v is not None}
                font = self.font(app, w.tag_cget(tag, 'font')) if str(w.tag_cget(tag, 'font')) else None
                if font is not None: marks['font'] = font
                if marks: w.tag_configure(tag, **marks)
        if kind == 'Treeview':
            for c in w['columns']:
                for key in ('minwidth', 'width'):
                    number = self.measure(w, f'{c}.{key}', w.column(c, key))
                    if number is not None: w.column(c, **{key: number})
        self.place(w)
    def place(self, w):
        manager = w.winfo_manager()
        if manager == 'pack':
            change = self.pads(w, w.pack_info(), 'pack', ('padx', 'pady', 'ipadx', 'ipady'))
            change and w.pack_configure(**change)
        elif manager == 'grid':
            change = self.pads(w, w.grid_info(), 'grid', ('padx', 'pady', 'ipadx', 'ipady'))
            change and w.grid_configure(**change)
        elif manager == 'place':
            change = self.pads(w, w.place_info(), 'place', ('x', 'y', 'width', 'height'))
            change and w.place_configure(**change)
        columns, rows = w.grid_size()
        for count, configure, word in ((columns, w.grid_columnconfigure, 'column'), (rows, w.grid_rowconfigure, 'row')):
            for i in range(count):
                change = self.pads(w, configure(i), f'{word}{i}', ('minsize', 'pad'))
                if change: configure(i, **change)
        # places kept for buttons that Page Setup hides
        for info in list(w.__dict__.get('_pack_info', {}).values()):
            info.update(self.pads(w, info, f'kept{id(info)}', ('padx', 'pady')))
    def window(self, app, window):
        found = []; todo = [window]
        while todo:
            w = todo.pop(); found.append(w)
            todo.extend(x for x in w.winfo_children() if not isinstance(x, tk.Toplevel))
        for w in found:
            try: self.widget(app, w)
            except tk.TclError: LOG.exception('A part of a window kept its size: %s', w)
        return found
def px_size(widget, width, height, margin_w=40, margin_h=80):
    # Scaled window size, kept within the screen.
    sw, sh = screen_w(widget), screen_h(widget)
    return min(px(width), max(200, sw - margin_w)), min(px(height), max(200, sh - margin_h))
TITLE_ICONS = {}  # title-bar icon handles by size, kept while the program runs
def title_bar_icon(hwnd):
    # The small (title-bar) icon at the size Windows draws it for this window's display scaling, taken
    # from the matching picture in the .ico (16 px at 100%, 40 px at 250%); without it Windows enlarges the 32 px
    # picture. Windows 10 1607+ has GetDpiForWindow / GetSystemMetricsForDpi; older systems use the plain size.
    if os.name != 'nt' or not hwnd: return
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    icon = resource_path(f'Ariadne_Key_v{VERSION.replace(".", "_")}.ico')
    if not icon.exists(): return
    user32.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
    user32.LoadImageW.restype = wintypes.HANDLE
    user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    user32.SendMessageW.restype = ctypes.c_ssize_t
    # The small icon (ICON_SMALL, SM_CXSMICON) for the title bar and the large one (ICON_BIG, SM_CXICON) for the taskbar: after a
    # move to another monitor the taskbar would show the small one enlarged.
    for which, metric in ((0, 49), (1, 11)):
        try:
            user32.GetDpiForWindow.argtypes = [wintypes.HWND]; user32.GetDpiForWindow.restype = wintypes.UINT
            user32.GetDpiForSystem.restype = wintypes.UINT
            user32.GetSystemMetricsForDpi.argtypes = [ctypes.c_int, wintypes.UINT]
            user32.GetSystemMetricsForDpi.restype = ctypes.c_int
            dpi = user32.GetDpiForWindow(hwnd)
            # the taskbar may be on a monitor with a larger scaling than the window's
            size = user32.GetSystemMetricsForDpi(metric, max(dpi, user32.GetDpiForSystem()) if which else dpi)
        except (AttributeError, OSError): size = 0
        if not size: size = user32.GetSystemMetrics(metric)
        if not 8 <= size <= 256: continue
        if size not in TITLE_ICONS:
            # IMAGE_ICON, LR_LOADFROMFILE
            TITLE_ICONS[size] = user32.LoadImageW(None, str(icon), 1, size, size, 0x10)
        if TITLE_ICONS[size]: user32.SendMessageW(hwnd, 0x0080, which, TITLE_ICONS[size])  # WM_SETICON
def zoom_size(widget, base):
    # Font size that follows Ctrl+mouse-wheel zoom (base = size at zoom 14).
    try: size = widget._root().font_size
    except Exception: size = 14
    return max(6, int(round(base * size / 14)))
def zoom_px(widget, base):
    # Pixel size that follows display scaling and zoom.
    try: size = widget._root().font_size
    except Exception: size = 14
    return px(base * size / 14)
# Work area and DPI of the monitor the program opened on.
MONITOR = None
def windows_monitor(point=None, hwnd=None):
    # ((left, top, width, height), dpi) of the monitor at a point or holding a window.
    if os.name != 'nt': return None
    try:
        from ctypes import wintypes
        user32 = ctypes.windll.user32; shcore = ctypes.windll.shcore
        # Windows API structures (ctypes).
        class MONITORINFO(ctypes.Structure):
            _fields_ = [('cbSize', wintypes.DWORD), ('rcMonitor', wintypes.RECT), ('rcWork', wintypes.RECT), ('dwFlags', wintypes.DWORD)]
        user32.MonitorFromPoint.restype = ctypes.c_void_p
        user32.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        user32.MonitorFromWindow.restype = ctypes.c_void_p
        user32.MonitorFromWindow.argtypes = [ctypes.c_void_p, wintypes.DWORD]
        user32.GetMonitorInfoW.argtypes = [ctypes.c_void_p, ctypes.POINTER(MONITORINFO)]
        shcore.GetDpiForMonitor.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.POINTER(ctypes.c_uint), ctypes.POINTER(ctypes.c_uint)]
        if hwnd is not None: handle = user32.MonitorFromWindow(ctypes.c_void_p(hwnd), 2)
        else:
            if point is None:
                pt = wintypes.POINT(); user32.GetCursorPos(ctypes.byref(pt))
            else: pt = wintypes.POINT(*point)
            handle = user32.MonitorFromPoint(pt, 2)
        info = MONITORINFO(); info.cbSize = ctypes.sizeof(MONITORINFO)
        if not user32.GetMonitorInfoW(handle, ctypes.byref(info)): return None
        dx = ctypes.c_uint(); dy = ctypes.c_uint()
        shcore.GetDpiForMonitor(handle, 0, ctypes.byref(dx), ctypes.byref(dy))
        r = info.rcWork; return ((r.left, r.top, r.right - r.left, r.bottom - r.top), int(dx.value) or 96)
    except Exception:
        LOG.exception('Could not read monitor information'); return None
def screen_w(widget): return MONITOR[0][2] if MONITOR else widget.winfo_screenwidth()
def screen_h(widget): return MONITOR[0][3] if MONITOR else widget.winfo_screenheight()
def screen_x(widget): return MONITOR[0][0] if MONITOR else 0
def screen_y(widget): return MONITOR[0][1] if MONITOR else 0
# ---- Where windows open: centered on the window they belong to, never past the edge of its monitor ----
def monitor_area(widget):
    # (left, top, width, height) without the taskbar, of the monitor the widget's window is on.
    try:
        top = widget.winfo_toplevel()
        found = windows_monitor(hwnd=int(top.wm_frame(), 16)) if os.name == 'nt' and top.winfo_viewable() else None
        if found: return found[0]
    except Exception: pass
    return screen_x(widget), screen_y(widget), screen_w(widget), screen_h(widget)
def window_frame(app):
    # (border, title bar) Windows draws around a window; Tk's sizes leave them out. Measured on the main window.
    try:
        side, top = app.winfo_rootx() - app.winfo_x(), app.winfo_rooty() - app.winfo_y()
        if app.winfo_viewable() and 0 <= side <= px(30) and px(12) <= top <= px(90): return side, top
    except Exception: pass
    return px(8), px(31)
def place_window(width, height, owner, area, frame):
    # (width, height, x, y) of a window of this content size in the middle of its owner (x, y, width, height with title bar
    # and borders; None = the middle of the monitor), whole on the monitor's area.
    left, top, room_w, room_h = area; side, bar = frame
    width = min(int(width), room_w - 2 * side); height = min(int(height), room_h - bar - side)
    full_w, full_h = width + 2 * side, height + bar + side; ox, oy, ow, oh = owner or area
    x = max(left, min(ox + (ow - full_w) // 2, left + room_w - full_w))
    y = max(top, min(oy + (oh - full_h) // 2, top + room_h - full_h))
    return width, height, x, y
def child_size(app, width, height):
    # The size a large window (Edit Sample, Results, Find ...) opens at: its usual size, at most the main window's.
    main_w = app.winfo_width() if app.winfo_viewable() else px(width)
    return min(px(width), max(px(APP_LEAST), main_w)), min(px(height), main_window_height(app))
def window_dpi(window):
    # The scaling Windows has given a window (96 = 100%), None when it cannot be told. Windows 10 before 1607: its monitor's.
    if os.name != 'nt': return None
    try:
        hwnd = int(window.wm_frame(), 16); user32 = ctypes.windll.user32
        try:
            user32.GetDpiForWindow.argtypes = [ctypes.c_void_p]
            user32.GetDpiForWindow.restype = ctypes.c_uint
            found = user32.GetDpiForWindow(hwnd)
        except AttributeError: found = 0
        return found or (windows_monitor(hwnd=hwnd) or (None, None))[1]
    except Exception: return None
def keep_size(window):
    # Remembers a window's size, but only while Windows still gives it the scaling it is drawn at: the moment a window crosses to
    # a monitor with another scaling, Windows changes its size by itself (and within its smallest size), and that size says
    # nothing about the one the person chose.
    drawn = window.__dict__.get('_drawn_dpi'); now = window_dpi(window)
    if drawn and now and now != drawn: return
    window._size_here = (window.winfo_width(), window.winfo_height())
def watch_size(window, dpi):
    window._drawn_dpi = dpi
    window.bind('<Configure>', lambda event: keep_size(window) if event.widget is window else None, add='+')
def redraw_window(window):
    # Windows leaves parts of a window black or old after a snap or a jump in size: everything is drawn once more.
    if os.name != 'nt': return
    try:
        if not window.winfo_exists(): return
        user32 = ctypes.windll.user32
        user32.RedrawWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
        # INVALIDATE, ERASE, ALLCHILDREN
        user32.RedrawWindow(int(window.wm_frame(), 16), None, None, 0x0001 | 0x0004 | 0x0080)
    except Exception: pass
def mouse_down():
    # a mouse button is held (a window is being dragged)
    return os.name == 'nt' and any(ctypes.windll.user32.GetAsyncKeyState(key) & 0x8000 for key in (1, 2))
def redraw_after_resize(window):
    def resized(event):
        if event.widget is not window or (event.width, event.height) == window.__dict__.get('_drawn_size'):
            return
        window._drawn_size = (event.width, event.height); job = window.__dict__.get('_redraw_job')
        if job:
            try: window.after_cancel(job)
            except tk.TclError: pass
            window._redraw_job = None
        # a window that just opened at its size is drawn already (once more would flash)
        if window.__dict__.get('_opens_at') == window._drawn_size:
            window._opens_at = None; return
        window._redraw_job = window.after(200, lambda: redraw_window(window))
    window.bind('<Configure>', resized, add='+')
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent
RESOURCE_DIR = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
DBFILE = APP_DIR / 'ariadne_key.sqlite3'
# Support files live in one subfolder so the portable folder stays tidy.
SUPPORT_DIR_NAME = 'Ariadne_Key_Support'
SUPPORT_DIR = APP_DIR / SUPPORT_DIR_NAME
LOGFILE = SUPPORT_DIR / 'ariadne_key_activity.log'
HTTPS_DIR = SUPPORT_DIR / 'HTTPS'  # Commercial: network certificates
# Commercial: license file
LICENSE_DIR = SUPPORT_DIR / 'License'
# default number kept (Settings > Backup Options)
BACKUP_DIR_NAME = 'Ariadne_Key_Backups'; BACKUPS_KEPT = 3
# How often automatic backups are made: key saved in app_settings 'backup_interval' -> (shown text, wording in the
# Create Backup message, time between backups; Once a day = a new calendar day). Never: only Create Backup.
BACKUP_INTERVALS = {'hour1': ('Every hour', 'every hour', timedelta(hours=1)), 'hour2': ('Every 2 hours', 'every 2 hours', timedelta(hours=2)),
    'hour4': ('Every 4 hours', 'every 4 hours', timedelta(hours=4)), 'hour12': ('Every 12 hours', 'every 12 hours', timedelta(hours=12)),
    'day': ('Once a day', 'daily', None), 'week': ('Once a week', 'weekly', timedelta(days=7)),
    'never': ('Never', 'never', 'never')}
BACKUP_INTERVAL_DEFAULT = 'day'; BACKUPS_KEPT_MAX = 100
def cloud_sync_folder(path=None):
    # OneDrive folder that contains the portable folder, or None (OneDrive would upload the database and keys).
    try: path = Path(path or APP_DIR).resolve()
    except (OSError, ValueError): return None
    for key in ('OneDrive', 'OneDriveConsumer', 'OneDriveCommercial'):
        root = os.environ.get(key)
        if not root: continue
        try:
            r = Path(root).resolve()
            if path == r or r in path.parents: return r
        except (OSError, ValueError): pass
    try:
        home = Path(os.environ.get('USERPROFILE') or Path.home()).resolve(); rel = path.relative_to(home)
        if rel.parts and rel.parts[0].casefold().startswith('onedrive'): return home / rel.parts[0]
    except (OSError, ValueError, RuntimeError): pass
    return None
# ---- Display names ----
# Every renamable name has a fixed Field ID (group.key). L() gives the screen name, RL() the report name.
# Field IDs never change or get reused; user names are stored in the display_names table.
# Tab Field ID -> (page key, default tab name).
TAB_PAGES = {'tab.home': ('home', 'Home'), 'tab.organization': ('organization', 'Clinic'), 'tab.contact': ('contact', 'Owner'), 'tab.record_entry': ('record_entry', 'Sample Entry'),
    'tab.record_search': ('record_search', 'Sample Search'), 'tab.organization_search': ('organization_search', 'Clinic Search'), 'tab.contact_search': ('contact_search', 'Owner Search'),
    'tab.details': ('details', 'Results'), 'tab.employee': ('employee', 'Employee')}
_CONTACT = [('address', 'Address'), ('city', 'City'), ('state_province', 'State / Province'), ('postal_code', 'Postal Code'), ('email', 'Email'), ('mobile_phone', 'Mobile Phone'), ('fixed_phone', 'Fixed Phone'), ('fax', 'Fax'), ('notes', 'Notes')]
# record.field_01 ... record.field_10, the Sample Entry fields in screen order
RECORD_FIELD_COUNT = 10
# The Animal Testing names; the Inventory Log template starts from these too. The built-in names are the plain Field ID
# names below (FIELD_ID_NAMES).
ANIMAL_NAMES = {
    **{fid: (caption, None) for fid, (page, caption) in TAB_PAGES.items()},
    **{'organization.' + k: (v, None) for k, v in [('name', 'Designation'), ('contact_first_name', 'Doctor First Name'), ('contact_last_name', 'Doctor Last Name')] + _CONTACT},
    **{'contact.' + k: (v, None) for k, v in [('name', 'Designation'), ('first_name', 'First Name'), ('last_name', 'Last Name')] + _CONTACT},
    'record.record_number': ('Accession No.', 'Accession No.'),
    'record.completed_date': ('Reported Date', 'Reported'),
    'record.received_date': ('Received Date', 'Received'),
    'record.responsible': ('Responsible', None),
    'record.status': ('Status', None),  # not a report row: it sets the report heading (report_heading)
    'record.record_type': ('Test Type', None),
    'record.organization': ('Clinic / Doctor', 'Clinic'),  # report name: the clinic's name
    'record.doctor': ('Doctor (reports only)', 'Doctor'),  # the clinic's doctor, printed on reports
    'record.contact': ('Owner / Address', 'Owner'),
    'record.subject_name': ('Pet Name', 'Pet Name'),
    'record.category': ('Species', 'Species'),
    'record.subcategory': ('Breed', 'Breed'),
    'record.field_01': ('Sex', 'Sex'),
    'record.field_02': ('Pet Age (yrs)', 'Pet Age'),
    'record.field_03': ('Weight (lbs)', 'Weight'),  # printed on reports
    'record.field_04': ('Diet', 'Diet'),
    'record.field_05': ('Reason For Testing', 'Reason For Testing'),  # its own row on reports
    'record.field_06': ('Medication', None),
    'record.field_07': ('Medication Amount', None),
    'record.field_08': ('How Often', None),
    'record.field_09': ('Paid', None),
    'record.field_10': ('Payment Method', None),
    'record.notes': ('Notes', 'Notes'),
    # Results columns: (screen name, report heading).
    'details.col1': ('Analyte', 'Analyte'), 'details.col2': ('Result', 'Result'), 'details.col3': ('Units', 'Units'),
    'details.col4': ('Reference Range', 'Reference Range'), 'details.col5': ('Remark', 'Remark'),
    'details.col6': ('Column 6', 'Column 6'), 'details.col7': ('Column 7', 'Column 7'), 'details.col8': ('Column 8', 'Column 8'),
}
# the built-in names: plain names matching each Field ID (also the Match Field ID template)
FIELD_ID_NAMES = {
    'tab.organization': 'Organization', 'tab.organization_search': 'Organization Search', 'tab.contact': 'Contact',
    'tab.contact_search': 'Contact Search', 'tab.record_entry': 'Record Entry', 'tab.record_search': 'Record Search', 'tab.details': 'Details',
    'organization.name': 'Name', 'organization.contact_first_name': 'Contact First Name', 'organization.contact_last_name': 'Contact Last Name',
    'contact.name': 'Name', 'record.record_number': 'Record Number', 'record.received_date': ('Received Date', 'Received'),
    'record.completed_date': ('Completed Date', 'Completed'), 'record.record_type': 'Record Type', 'record.organization': 'Organization',
    'record.doctor': ('Organization Contact (reports only)', 'Contact'), 'record.contact': 'Contact', 'record.subject_name': 'Subject Name',
    'record.category': 'Category', 'record.subcategory': 'Subcategory',
    **{f'record.field_{i:02d}': f'Field {i:02d}' for i in range(1, RECORD_FIELD_COUNT + 1)}, **{f'details.col{i}': f'Column {i}' for i in range(1, 9)}}
def _built_in_names():
    out = {}
    for field_id, (screen, report) in ANIMAL_NAMES.items():
        mine = FIELD_ID_NAMES.get(field_id)
        if mine is None: out[field_id] = (screen, report); continue
        mine = mine if isinstance(mine, tuple) else (mine, mine)
        out[field_id] = (mine[0], mine[1] if report is not None else None)
    return out
DISPLAY_DEFAULTS = _built_in_names()
DISPLAY_NAME_MAX = 40
# Field ID -> the user's (screen name, report name), loaded from the database.
NAMES = {}
# ---- Hidden rows ----
# Edit Page can hide the rows a user does not use: hidden on the Clinic, Owner and Sample Entry pages, in the
# edit windows, on reports, in the search tabs' columns and filters and on the network pages. Saved values stay
# in the database (and searchable) and come back when the row is shown again. These rows can never be hidden:
HIDE_LOCKED = frozenset({'record.record_number', 'record.status', 'record.organization', 'record.contact', 'record.subject_name',
        'organization.name', 'organization.contact_first_name', 'organization.contact_last_name', 'contact.name', 'contact.first_name', 'contact.last_name'})
HIDEABLE = frozenset(f for f in DISPLAY_DEFAULTS if f.split('.', 1)[0] in ('record', 'organization', 'contact') and f not in HIDE_LOCKED)
HIDDEN = frozenset()  # replaced in one step when loaded (network threads read it)
def shown(field_id): return field_id not in HIDDEN
# Widgets of hideable rows, shown or hidden again after Edit Page saves (grid_remove keeps their grid places).
ROW_BINDINGS = {}; _ROW_PRUNE_AT = 400
def hide_row(field_id, *widgets):
    global _ROW_PRUNE_AT
    for widget in widgets:
        if widget is None: continue
        ROW_BINDINGS[str(widget)] = (widget, field_id)
        if not shown(field_id): widget.grid_remove()
    if len(ROW_BINDINGS) >= _ROW_PRUNE_AT:
        for key, (widget, _) in list(ROW_BINDINGS.items()):
            try:
                if not widget.winfo_exists(): ROW_BINDINGS.pop(key, None)
            except Exception: ROW_BINDINGS.pop(key, None)
        _ROW_PRUNE_AT = max(400, len(ROW_BINDINGS) * 2)
def refresh_row_visibility():
    for key, (widget, field_id) in list(ROW_BINDINGS.items()):
        try:
            if not widget.winfo_exists(): ROW_BINDINGS.pop(key, None); continue
            if shown(field_id) and not button_hidden(widget):  # or hidden with Page Setup
                if not widget.winfo_manager(): widget.grid()
            elif widget.winfo_manager(): widget.grid_remove()
        except Exception: ROW_BINDINGS.pop(key, None)
# ---- Editable lists ----
# Choices offered in these Sample Entry rows. Edited lists are saved in list_choices;
# any value can still be typed.
# Test Type
# Edit Page > Sample Entry: these rows can be a Dropdown (with its own list in Edit Lists) or a box with a
# Scroll Bar of 1-3 rows; otherwise one line. Species, Breed and the other rows keep their own boxes. The two number
# rows cannot have a scroll bar. Saved in app_settings field_styles (only rows that differ from the defaults).
STYLE_FIELDS = ('record.subject_name',) + tuple(f'record.field_{i:02d}' for i in range(1, 11)) + ('record.notes',)
NUMBER_FIELDS = frozenset({'record.field_02', 'record.field_03'})
STYLE_DEFAULTS = {'record.field_01': (True, 0), 'record.field_04': (False, 2), 'record.field_05': (False, 3), 'record.field_06': (False, 1),
    'record.field_09': (True, 0), 'record.field_10': (True, 0), 'record.notes': (False, 2)}
STYLE_ROWS_MAX = 3
FIELD_STYLES = {}  # Field ID -> (dropdown, scroll bar rows); replaced in one step when loaded
def field_style(field_id): return FIELD_STYLES.get(field_id) or STYLE_DEFAULTS.get(field_id, (False, 0))
def clean_field_style(field_id, dropdown, rows):
    # one style: a dropdown has no scroll bar; rows 0 (one line) or 1-3; number rows never scroll
    if field_id not in STYLE_FIELDS:
        raise ValueError(f'{field_id}: this row has no Dropdown / Scroll Bar choice.')
    dropdown = bool(dropdown)
    try: rows = int(rows or 0)
    except (TypeError, ValueError):
        raise ValueError(f'{L(field_id)}: the scroll bar height must be 1 to {STYLE_ROWS_MAX} rows.') from None
    if dropdown or field_id in NUMBER_FIELDS: rows = 0
    if not 0 <= rows <= STYLE_ROWS_MAX:
        raise ValueError(f'{L(field_id)}: the scroll bar height must be 1 to {STYLE_ROWS_MAX} rows.')
    return dropdown, rows
# Lists edited in Edit Lists: Species, every Sample Entry row set to Dropdown, Test Type
ALL_LIST_FIELDS = ('record.category',) + STYLE_FIELDS + ('record.record_type',)
def record_list_rows():
    # the Sample Entry rows with a list: Species, the rows set to Dropdown in Edit Page, Test Type
    return ('category',) + tuple(f.split('.', 1)[1] for f in STYLE_FIELDS if field_style(f)[0]) + ('record_type',)
def list_fields():
    return ('record.category',) + tuple(f for f in STYLE_FIELDS if field_style(f)[0]) + ('record.record_type',)
# may be empty (the Test Types already used on records are still offered); and lists without built-in choices
EMPTY_OK_LISTS = {'record.record_type'}
def empty_ok(field_id): return field_id in EMPTY_OK_LISTS or not list_defaults(field_id)
# lists that can ask to add a new value typed in Sample Entry (all off by default)
BREED_LIST = 'record.subcategory'
ASK_LISTS = ALL_LIST_FIELDS + (BREED_LIST,)
ASK_DEFAULT = ('record.record_type',)  # lists that ask until the database saves its own ticks
LIST_MAX_ITEMS = 100; LIST_ITEM_MAX = 80
LISTS = {}  # Field ID -> edited list (edited lists only)
def list_defaults(field_id):
    return list({'record.category': CATEGORIES, 'record.field_01': SEX, 'record.field_09': PAID, 'record.field_10': PAY}.get(field_id, []))
def list_choices(field_id): return list(LISTS.get(field_id) or list_defaults(field_id))
def L(field_id):
    # Screen name for a Field ID.
    own = NAMES.get(field_id); return (own[0] if own and own[0] else None) or DISPLAY_DEFAULTS[field_id][0]
def RL(field_id):
    # Report name for a Field ID.
    own = NAMES.get(field_id)
    return (own[1] if own and own[1] else None) or DISPLAY_DEFAULTS[field_id][1] or L(field_id)
# Widgets showing a renamable name, so a rename updates every open window.
NAME_BINDINGS = {}; _NAME_PRUNE_AT = 400
def _bind_name(widget, field_id, fmt, kind, extra):
    # One entry per widget; closed windows' entries are pruned as the dict grows.
    NAME_BINDINGS[(str(widget), kind, extra)] = (widget, field_id, fmt, kind, extra)
    global _NAME_PRUNE_AT
    if len(NAME_BINDINGS) >= _NAME_PRUNE_AT:
        for key, item in list(NAME_BINDINGS.items()):
            try:
                if not item[0].winfo_exists(): NAME_BINDINGS.pop(key, None)
            except Exception: NAME_BINDINGS.pop(key, None)
        _NAME_PRUNE_AT = max(400, len(NAME_BINDINGS) * 2)
def name_text(widget, field_id, fmt='{}'):
    widget.configure(text=fmt.format(L(field_id))); _bind_name(widget, field_id, fmt, 'text', None)
    return widget
def name_heading(tree, column, field_id, fmt='{}'):
    tree.heading(column, text=fmt.format(L(field_id)), anchor='w')
    _bind_name(tree, field_id, fmt, 'heading', column)
# ---- Page Setup: buttons a database can hide on its tabs (Settings > Page Setup) ----
# Every button starts shown; the hidden ones are saved in the database (app_settings hidden_buttons), so they travel
# with it and its backups, and Show All puts every button back. The tab names in the window follow Edit Tabs.
# Groups: (title Field ID or plain title, [(key, label or (Field ID, format))]).
PAGE_BUTTON_GROUPS = [
    ('tab.home', [('home.edit_tabs', 'Edit Tabs'), ('home.add_task', 'Add Task'), ('home.show_completed', 'Show Completed')]),
    ('tab.organization', [('organization.edit_page', 'Edit Page')]),
    ('tab.contact', [('contact.edit_page', 'Edit Page')]),
    ('tab.record_entry', [('record.edit_page', 'Edit Page'), ('record.edit_lists', 'Edit Lists'), ('record.open_window', 'Open New Window'),
            ('record.find', 'Find (both)'), ('record.calendar', 'Calendar (both)'),
            ('record.add_type', ('record.record_type', 'Add {}'))]),
    (('@record', 'Edit {} Window'), [('record_edit.add_task', 'Add Task'), ('record_edit.delete', ('@record', 'Delete {}'))]),
    ('tab.record_search', [('record_search.results_tab', ('tab.details', '{} Tab')), ('record_search.open_window', ('tab.details', 'Open {} Window')),
            ('record_search.calendar', 'Calendar (From and To)')]),
    ('tab.organization_search', [('organization_search.merge', 'Merge Selected'), ('organization_search.samples', ('tab.record_search', '{}'))]),
    ('tab.contact_search', [('contact_search.merge', 'Merge Selected'), ('contact_search.samples', ('tab.record_search', '{}'))]),
    ('tab.details', [('details.edit_page', 'Edit Page'), ('details.edit_report', 'Edit Report'), ('details.edit_analytes', ('details.col1', 'Edit {} List')),
            ('details.add_type', ('record.record_type', 'Add {}')), ('details.paste', 'Paste Spreadsheet'), ('details.copy', ('tab.details', 'Copy {}')),
            ('details.docx', 'Generate Docx Report'), ('details.pdf', 'Generate PDF Report'), ('details.clear', ('tab.details', 'Clear {}')),
            ('details.delete_rows', 'Delete Rows'), ('details.open_window', 'Open New Window'),
            ('details.save_close', 'Save and Close')]),
    ('tab.employee', [('employee.archive', 'Archive / Unarchive Selected'), ('employee.delete', 'Delete Employee')]),
]
PAGE_BUTTON_KEYS = frozenset(k for _, items in PAGE_BUTTON_GROUPS for k, _ in items)
HIDDEN_BUTTONS = frozenset()  # replaced in one step when loaded or saved
BUTTON_SLOTS = {}; _BUTTON_JOB = [None]
def record_noun():
    # what one record is called, from the entry tab's name: Sample Entry -> Sample, Log Entry -> Log,
    # Record Entry -> Record (the whole name when it does not end in Entry)
    name = L('tab.record_entry').strip()
    return name[:-6].strip() if name.casefold().endswith(' entry') and name[:-6].strip() else name
def all_types_text(): return f'All {L("record.record_type")}s'
def plural(word):
    # 'samples', 'categories', 'boxes' ... for the renamable names in messages
    low = word.lower()
    if low.endswith('y') and low[-2:-1] not in 'aeiou': return word[:-1] + 'ies'
    if low.endswith('sis'): return word[:-2] + 'es'
    return word + ('es' if low.endswith(('s', 'x', 'z', 'ch', 'sh')) else 's')
def with_article(word): return f'{"an" if word[:1].lower() in "aeiou" else "a"} {word}'
def a_record(): return with_article(record_noun().lower())  # 'a sample', 'an item' ... in messages
def page_button_label(label):
    # '@record' stands for record_noun(); other names are Field IDs (renamable names)
    return label[1].format(record_noun() if label[0] == '@record' else L(label[0])) if isinstance(label, tuple) else label
def page_group_title(title):
    if isinstance(title, tuple): return page_button_label(title)
    return L(title) if title in DISPLAY_DEFAULTS else title
def button_hidden(widget): return getattr(widget, '_page_key', None) in HIDDEN_BUTTONS
def page_button(widget, key, relayout=None):
    # Registers a button Page Setup can hide; it is hidden or shown once the page is laid out (after_idle).
    widget._page_key = key; BUTTON_SLOTS[str(widget)] = {'w': widget, 'key': key, 'relayout': relayout}
    if _BUTTON_JOB[0] is None:
        try: _BUTTON_JOB[0] = widget._root().after_idle(apply_page_buttons)
        except (tk.TclError, AttributeError): pass
    return widget
def _relayout_pack(master):
    # Re-packs a frame's buttons in their first order, leaving out the hidden ones (pack has no "remove and keep
    # the place" like grid_remove).
    try:
        current = master.pack_slaves()
        if not hasattr(master, '_pack_order'): master._pack_order = []; master._pack_info = {}
        for w in current:
            if w not in master._pack_order: master._pack_order.append(w)
            master._pack_info[str(w)] = w.pack_info()
        master._pack_order = [w for w in master._pack_order if w.winfo_exists()]
        wanted = [w for w in master._pack_order if (w in current or str(w) in BUTTON_SLOTS) and not button_hidden(w) and str(w) in master._pack_info]
        if wanted == current: return
        for w in current: w.pack_forget()
        for w in wanted: w.pack_configure(master._pack_info[str(w)])
    except tk.TclError: pass
def apply_page_buttons():
    # Hide or show every registered button (closed windows' entries are dropped).
    _BUTTON_JOB[0] = None; masters = []; relayouts = []
    for name, slot in list(BUTTON_SLOTS.items()):
        w = slot['w']
        try:
            if not w.winfo_exists(): BUTTON_SLOTS.pop(name, None); continue
            if slot['relayout']:
                if slot['relayout'] not in relayouts: relayouts.append(slot['relayout'])
                continue
            manager = w.winfo_manager()
            if manager: slot['manager'] = manager
            manager = slot.get('manager')
            if manager == 'pack':
                if w.master not in masters: masters.append(w.master)
            elif manager == 'grid':
                if button_hidden(w): w.grid_remove()
                elif not w.winfo_manager(): w.grid()
            elif manager == 'place':
                if w.winfo_manager(): slot['info'] = w.place_info()
                if button_hidden(w): w.place_forget()
                elif not w.winfo_manager() and slot.get('info'): w.place_configure(slot['info'])
        except tk.TclError: BUTTON_SLOTS.pop(name, None)
    for master in masters: _relayout_pack(master)
    for fn in relayouts:
        try: fn()
        except tk.TclError: pass
# ---- Sort Order of the search tabs (the program remembers each tab's choice in the database; the
# network pages keep their own choice per device) ----
RECORD_SORTS = ('received', 'number_desc', 'number_asc', 'received_old', 'entered')
ENTITY_SORTS = ('name', 'name_desc', 'newest', 'city', 'samples')
def sort_labels(kind):
    if kind == 'records':
        rd, rn = L('record.received_date'), L('record.record_number')
        return {'received': f'{rd} Latest', 'number_desc': f'{rn} Highest', 'number_asc': f'{rn} Lowest', 'received_old': f'{rd} Earliest', 'entered': 'Newest Entered'}
    return {'name': 'Name A to Z', 'name_desc': 'Name Z to A', 'newest': 'Newest Added', 'city': L(kind[:-1] + '.city'), 'samples': f'Most {record_noun()}s'}
def entity_order_sql(kind, sort='name'):
    # kind 'organizations' or 'contacts' (the table; contacts' query has the Last, First name as "shown").
    table_id = f'{kind}.{kind[:-1]}_id'
    names = ['natural_key(name)', 'natural_key(contact_last_name)', 'natural_key(contact_first_name)'] if kind == 'organizations' else ['natural_key(shown)']
    if sort == 'name_desc': return ','.join(x + ' DESC' for x in names) + f',{table_id} DESC'
    if sort == 'newest': return f'{table_id} DESC'
    if sort == 'city':
        return "(trim(COALESCE(city,''))=''),natural_key(city)," + ','.join(names) + f',{table_id}'
    if sort == 'samples':
        return f'(SELECT COUNT(*) FROM records r WHERE r.{kind[:-1]}_id={table_id}) DESC,' + ','.join(names) + f',{table_id}'
    return ','.join(names) + f',{table_id}'
def name_window_title(window, field_id, fmt='{}'):
    window.title(fmt.format(L(field_id))); _bind_name(window, field_id, fmt, 'title', None)
def refresh_name_bindings():
    # Show new names everywhere after an edit.
    for key, item in list(NAME_BINDINGS.items()):
        widget, field_id, fmt, kind, extra = item
        try:
            if widget.winfo_exists():
                text = fmt.format(L(field_id))
                if kind == 'text': widget.configure(text=text)
                elif kind == 'heading': widget.heading(extra, text=text)
                elif kind == 'title': widget.title(text)
                continue
        except tk.TclError: pass
        NAME_BINDINGS.pop(key, None)
# ---- Logging and backups ----
LOG = logging.getLogger('ariadne_key')
def setup_error_log(path=LOGFILE):
    # Activity log in Ariadne_Key_Support (about 1 MB, 2 older files): the windowed program has no console.
    if LOG.handlers: return
    try:
        path = Path(path); path.parent.mkdir(exist_ok=True)
        handler = logging.handlers.RotatingFileHandler(path, maxBytes=1_000_000, backupCount=2, encoding='utf-8')
        handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
        LOG.addHandler(handler); LOG.setLevel(logging.INFO); LOG.propagate = False
    except Exception: return
    sys.excepthook = lambda kind, value, tb: LOG.error('Unhandled error', exc_info=(kind, value, tb))
    threading.excepthook = lambda args: LOG.error('Unhandled error in background thread %s', getattr(args.thread, 'name', '?'), exc_info=(args.exc_type, args.exc_value, args.exc_traceback))
def backup_folder(db_path=DBFILE): return Path(db_path).resolve().parent / BACKUP_DIR_NAME
def backup_time(path):
    # Backup time from its file name (MM-DD-YYYY or YYYY-MM-DD), else the file's modified time.
    m = re.match(r'ariadne_key_backup_(\d{2}-\d{2}-\d{4}|\d{4}-\d{2}-\d{2})_(\d{6})', path.name)
    if m:
        for fmt in ('%m-%d-%Y_%H%M%S', '%Y-%m-%d_%H%M%S'):
            try: return datetime.strptime(m.group(1) + '_' + m.group(2), fmt)
            except ValueError: pass
    return datetime.fromtimestamp(path.stat().st_mtime)
def backup_order(path):
    # Oldest first; same-second backups by their _2, _3 counter.
    m = re.search(r'_(\d+)\.sqlite3$', path.name); n = int(m.group(1)) if m and len(m.group(1)) < 6 else 1
    return (backup_time(path), n)
BACKUP_LOCK = threading.Lock()  # one backup at a time (timed backups run on their own thread)
def backup_settings(connection):
    # (interval key, number kept) from app_settings; missing or out-of-range values give the defaults.
    def get(key):
        try:
            row = connection.execute('SELECT setting_value FROM app_settings WHERE setting_key=?', (key,)).fetchone()
        except sqlite3.Error: return None
        return row[0] if row else None
    interval = get('backup_interval')
    if interval not in BACKUP_INTERVALS: interval = BACKUP_INTERVAL_DEFAULT
    try: kept = int(get('backups_kept') or BACKUPS_KEPT)
    except (TypeError, ValueError): kept = BACKUPS_KEPT
    if not 1 <= kept <= BACKUPS_KEPT_MAX: kept = BACKUPS_KEPT
    return interval, kept
def backup_files(db_path=DBFILE):
    # Backups in the backups folder, oldest first (only ariadne_key_backup_* files; rename and merge copies are never
    # counted).
    folder = backup_folder(db_path)
    if not folder.is_dir(): return []
    files = []
    for path in folder.glob('ariadne_key_backup_*.sqlite3'):
        try: files.append((backup_order(path), path))
        except OSError: pass  # removed meanwhile
    return [path for _, path in sorted(files)]
def prune_backups(db_path=DBFILE, kept=BACKUPS_KEPT, keep=None):
    # Removes the oldest backups so only the newest `kept` remain; `keep` (the backup just made) is never removed.
    removed = []
    for old in backup_files(db_path)[:-kept]:
        if keep is not None and old == keep: continue
        try: old.unlink(); removed.append(old.name)
        except Exception: LOG.exception('Could not remove old backup %s', old.name)
    if removed: LOG.info('Older backups removed (%s kept): %s', kept, ', '.join(removed))
    return removed
def backup_due(interval, times, now=None, last_attempt=None):
    # Is an automatic backup due? Backups dated in the future (clock set back) are ignored; a check that found
    # nothing changed (last_attempt) counts as a backup, so it is not repeated every minute.
    now = now or datetime.now()
    seen = [t for t in times if t <= now + timedelta(minutes=1)]
    if last_attempt is not None and last_attempt <= now: seen.append(last_attempt)
    if interval == 'never': return False
    if not seen: return True
    newest = max(seen)
    step = BACKUP_INTERVALS.get(interval, BACKUP_INTERVALS[BACKUP_INTERVAL_DEFAULT])[2]
    if step is None: return newest.date() < now.date()  # Once a day: a new calendar day
    return now - newest >= step - timedelta(minutes=1)  # checked once a minute, so a minute early is on time
def clock_text(when):
    # 1:30 PM or 13:30, as chosen in Settings > Date / Time Format.
    if DATE_STYLE['time'] == '24-hour': return when.strftime('%H:%M')
    return when.strftime('%I:%M %p').lstrip('0')
def create_backup(connection, db_path=DBFILE, reason='daily', kept=None, skip_if_same=False):
    # Online backup of the open database, checked, then only the newest `kept` (Backup Options) are kept.
    # A second backup in the same second gets _2, _3, so none is overwritten. skip_if_same: an automatic
    # backup identical to the newest backup is not kept (returns None), so older backups are not pushed out by copies.
    with BACKUP_LOCK:
        folder = backup_folder(db_path); folder.mkdir(exist_ok=True)
        for stale in folder.glob('ariadne_key_backup_*.tmp'):
            # Left by a backup cut off when the program was closed (only one backup runs at a time).
            try: stale.unlink()
            except OSError: pass
        stamp = datetime.now().strftime('%m-%d-%Y_%H%M%S')
        target = folder / f'ariadne_key_backup_{stamp}.sqlite3'; n = 2
        while target.exists(): target = folder / f'ariadne_key_backup_{stamp}_{n}.sqlite3'; n += 1
        temporary = target.with_suffix('.tmp')
        try: connection.execute('PRAGMA wal_checkpoint(PASSIVE)')
        except Exception: pass
        copy = sqlite3.connect(temporary)
        try: connection.backup(copy); ok = copy.execute('PRAGMA quick_check').fetchone()[0] == 'ok'
        except Exception:
            # no half-made .tmp file is left behind
            copy.close(); temporary.unlink(missing_ok=True); raise
        finally: copy.close()
        if not ok:
            temporary.unlink(missing_ok=True)
            raise RuntimeError('The backup copy failed its integrity check.')
        if skip_if_same:
            files = backup_files(db_path)
            try: same = bool(files) and filecmp.cmp(temporary, files[-1], shallow=False)
            except OSError: same = False
            if same:
                temporary.unlink(missing_ok=True)
                LOG.info('Automatic backup skipped (%s): nothing changed since %s', reason, files[-1].name)
                return None
        os.replace(temporary, target); LOG.info('Backup created (%s): %s', reason, target.name)
        prune_backups(db_path, kept or backup_settings(connection)[1], keep=target)
        return target
def daily_backup(connection, db_path=DBFILE):
    # On start, before any upgrade step: one automatic backup when Backup Options say one is due (by default the
    # first start of the day). Skipped when nothing changed since the newest backup.
    interval, kept = backup_settings(connection)
    if not backup_due(interval, [backup_time(x) for x in backup_files(db_path)]): return None
    return create_backup(connection, db_path, 'daily' if interval == 'day' else 'start', kept, skip_if_same=True)
def resource_path(name): return RESOURCE_DIR / name
def downloads_directory():
    path = Path.home() / 'Downloads'
    return path if path.is_dir() else Path.home()
def display_date(value):
    # A stored date as MM/DD/YYYY, the form dates are stored in (other stored forms are read too; text that is not
    # a date stays as it is). The network forms use this; what people read uses show_date.
    text = str(value or '').strip()
    if not text: return ''
    for fmt, length in (('%m/%d/%Y', 10), ('%Y-%m-%dT%H:%M:%S', 19), ('%Y-%m-%d %H:%M:%S', 19), ('%Y-%m-%d', 10)):
        try: return datetime.strptime(text[:length], fmt).strftime('%m/%d/%Y')
        except ValueError: pass
    return text
# Settings > Date / Time Format. Dates are still STORED as MM/DD/YYYY (no record is changed); they are
# shown, typed and printed in the chosen format. The network pages' calendar boxes follow each browser's own setting.
DATE_FORMATS = {'MM/DD/YYYY': '%m/%d/%Y', 'DD/MM/YYYY': '%d/%m/%Y', 'YYYY-MM-DD': '%Y-%m-%d', 'DD.MM.YYYY': '%d.%m.%Y',
    'DD-MM-YYYY': '%d-%m-%Y', 'YYYY/MM/DD': '%Y/%m/%d'}
DATE_FORMAT_NOTES = {'MM/DD/YYYY': 'United States', 'DD/MM/YYYY': 'United Kingdom, much of Europe and Latin America',
    'YYYY-MM-DD': 'ISO 8601, Canada, Sweden', 'DD.MM.YYYY': 'Germany, Switzerland, Russia', 'DD-MM-YYYY': 'India, the Netherlands',
    'YYYY/MM/DD': 'Japan, China, Korea'}
TIME_FORMATS = {'12-hour': '1:30 PM', '24-hour': '13:30'}
DATE_STYLE = {'date': 'MM/DD/YYYY', 'time': '12-hour'}
def set_date_style(date_format=None, time_format=None):
    if date_format in DATE_FORMATS: DATE_STYLE['date'] = date_format
    if time_format in TIME_FORMATS: DATE_STYLE['time'] = time_format
def day_text(day, date_format=None):
    # A date (or datetime) in the chosen format.
    return day.strftime(DATE_FORMATS.get(date_format or DATE_STYLE['date'], '%m/%d/%Y'))
def show_date(value, date_format=None):
    # A stored date in the chosen format; text that is not a date stays as it is.
    text = display_date(value)
    try: return day_text(datetime.strptime(text, '%m/%d/%Y'), date_format)
    except ValueError: return text
# typed dates must fall in these years: a typo such as 01/01/0206 would be stored as 01/01/206,
# which does not read back as a date
DATE_YEAR_MIN, DATE_YEAR_MAX = 1900, 2199
def check_date_year(when, label):
    if not DATE_YEAR_MIN <= when.year <= DATE_YEAR_MAX:
        raise ValueError(f'{label}: the year must be between {DATE_YEAR_MIN} and {DATE_YEAR_MAX}.')
    return when
def read_date(value, label='Date', date_format=None):
    # A typed date in the chosen format (or YYYY-MM-DD) -> MM/DD/YYYY to store; None when blank.
    value = str(value or '').strip()
    if not value: return None
    name = date_format if date_format in DATE_FORMATS else DATE_STYLE['date']
    for fmt in dict.fromkeys((DATE_FORMATS[name], '%Y-%m-%d')):
        try: when = datetime.strptime(value, fmt)
        except ValueError: continue
        return check_date_year(when, label).strftime('%m/%d/%Y')
    raise ValueError(f'{label} must be a valid date in {name} format.')
RECORD_NUMBER_MAX = 80  # as on the network pages
def check_record_number(db, number, current=None):
    # a new or changed record number: not too long, no control characters (tab, line break),
    # and not the same as another record's number apart from capital letters (LAB-1001 / lab-1001).
    n = str(number or '').strip(); name = L('record.record_number')
    if not n: raise ValueError(f'{name} is required.')
    if len(n) > RECORD_NUMBER_MAX: raise ValueError(f'{name} can be at most {RECORD_NUMBER_MAX} characters.')
    if re.search(r'[\x00-\x1f\x7f]', n):
        raise ValueError(f'{name} cannot contain tabs, line breaks or other control characters.')
    other = db.q('SELECT record_number FROM records WHERE lower(record_number)=lower(?) AND record_number<>? AND record_number<>? LIMIT 1', (n, n, str(current or '')))
    if other: raise ValueError(f'{name} {other[0][0]} already exists (the same apart from capital letters).')
    return n
def number_text(value):
    # a stored number as typed: 5.0 -> 5, 12345.67 stays
    return f'{value:.15g}' if math.isfinite(value) and abs(value) < 1e15 else str(value)
def parse_number(value, label):
    # a typed number (Pet Age, Weight): digits with an optional sign and decimal point. Refused:
    # commas, words, nan / inf, 1e5 and 1_0 forms, numbers too large to store. None when blank.
    text = str(value or '').strip()
    if not text: return None
    if ',' in text: raise ValueError(f'{label} must use a decimal point, not a comma (for example 1.5).')
    if not re.fullmatch(r'[+-]?(\d+(\.\d*)?|\.\d+)', text): raise ValueError(f'{label} must be a number.')
    number = float(text)
    if not math.isfinite(number) or abs(number) > 1e12: raise ValueError(f'{label} is too large.')
    return number
def date_time_text(when): return f'{day_text(when)} {clock_text(when)}'
BG = '#20242b'; PAGE = '#171b21'; CARD = '#232932'; TAB = '#2b313a'; EDGE = '#39414b'; BLUE = '#243B55'
SALMON = '#ff8888'; ACTION = '#8dc9ff'; TEXT = '#ffffff'; INPUT_BG = '#ffffff'
# mustard yellow is gone: warnings use SALMON (readable on the dark and light cards), the network
# "changed" bar uses the icon's garnet with white text.
# Home title in the icon's letter colors: garnet #8e1f30 in light mode; in dark mode the icon's lighter
# garnet #b8384e, since #8e1f30 is too dark to read on the dark page.
ICON_GARNET = '#8e1f30'; ICON_GARNET_LIT = '#b8384e'; TITLE_RED = ICON_GARNET_LIT
# Settings > Page Setup > Plain Titles: titles, tab headings, notices and warnings in the theme's text
# color instead of salmon (and message titles not blue). TITLE_FG is the title color in use. When plain it is one step
# off the text color (no visible difference), so a later theme change still knows which labels are titles.
def title_shade(color):
    blue = int(color[5:7], 16); return f'{color[:5]}{blue - 1 if blue == 255 else blue + 1:02x}'
PLAIN_TITLES = False; TITLE_FG = SALMON
TITLE_COLORS = frozenset({'#ff8888', '#cc6d6d', title_shade('#ffffff'), title_shade('#17212b')})
INPUT_FG = '#111111'; HEADING_BG = '#343b45'; HEADING_FG = '#ffffff'; INPUT_FONT = 'Calibri'
# list order In Progress, Final, On Hold, Cancelled (program and network pages); stored values unchanged.
STATUS_VALUES = ['in progress', 'final', 'on hold', 'cancelled']
STATUS = ['In Progress', 'Final', 'On Hold', 'Cancelled']; CATEGORIES = ['Canine', 'Feline', 'Other']
SEX = ['F', 'FS', 'M', 'MN']; PAID = ['Yes', 'No']
PAY = ['Shopify', 'Visa', 'Mastercard', 'Discover', 'Amex']
SUBCATEGORIES = ['French Bulldog', 'Labrador Retriever', 'Golden Retriever', 'German Shepherd', 'Dachshund', 'Poodle', 'Beagle', 'Rottweiler', 'Bulldog', 'Cane Corso', 'Cavalier King Charles Spaniel', 'Yorkshire Terrier', 'Australian Shepherd', 'Doberman Pinscher', 'Pembroke Welsh Corgi', 'Miniature Schnauzer', 'Boxer', 'Pomeranian', 'Bernese Mountain Dog', 'Shih Tzu', 'Great Dane', 'Boston Terrier', 'Chihuahua', 'Havanese', 'Border Collie', 'English Springer Spaniel', 'Shetland Sheepdog', 'Siberian Husky', 'Brittany', 'Belgian Malinois', 'Cocker Spaniel', 'Basset Hound', 'Vizsla', 'Maltese', 'Pug', 'Collie', 'Mastiff', 'Rhodesian Ridgeback', 'Papillon', 'Portuguese Water Dog', 'Shiba Inu', 'Newfoundland', 'Australian Cattle Dog', 'Whippet', 'Bichon Frise', 'Dalmatian', 'Pit Bull', 'American Staffordshire Terrier', 'Staffordshire Bull Terrier', 'Maine Coon', 'Ragdoll', 'Persian', 'Exotic Shorthair', 'Devon Rex', 'Domestic Short Haired', 'Domestic Med Haired', 'Domestic Long Haired', 'Mix']
# ---- Display-name templates ----
# Chosen on first start (a new database, after the license terms) and loadable later with Edit Page > Load Template.
# A template sets every display name (Field IDs not listed get the built-in Animal Testing name), the hidden rows,
# the Category / Sex / Payment Method lists, the built-in Subcategory suggestions and the Results column count.
# Records are never changed. app_settings setup_template keeps the last one loaded.
def _names(pairs): return {k: (v if isinstance(v, tuple) else (v, v)) for k, v in pairs.items()}
TEMPLATES = {
    # Paid / Payment Method (record.field_09 / 10) hidden and named Field 09 / Field 10
    'animal': {'title': 'Animal Testing', 'note': 'Veterinary laboratory samples: clinics, owners, pets, species and breeds, with test results.',
        'names': {**ANIMAL_NAMES, **_names({'record.field_09': 'Field 09', 'record.field_10': 'Field 10'})}, 'hidden': {'record.field_09', 'record.field_10'},
        'lists': {}, 'columns': 5,
        'subcategories': True},
    'inventory': {'title': 'Inventory Log', 'note': ('Deliveries and stock counts: suppliers, locations and items, with quantities checked '
            'against par levels (Critical Low / Below Min / At PAR / Over PAR).'),
        'names': {**ANIMAL_NAMES, **_names({
                    'tab.organization': 'Supplier', 'tab.organization_search': 'Supplier Search', 'tab.contact': 'Location',
                    'tab.contact_search': 'Location Search', 'tab.record_entry': 'Log Entry', 'tab.record_search': 'Log Search', 'tab.details': 'Items',
                    'organization.name': 'Supplier Name', 'organization.contact_first_name': 'Contact First Name',
                    'organization.contact_last_name': 'Contact Last Name', 'contact.name': 'Location Name',
                    'contact.first_name': 'Manager First Name', 'contact.last_name': 'Manager Last Name',
                    'record.record_number': 'Log No.', 'record.received_date': ('Date Received', 'Received'),
                    'record.completed_date': ('Date Closed', 'Closed'), 'record.record_type': 'Stock List', 'record.organization': 'Supplier',
                    'record.contact': 'Location', 'record.subject_name': 'Reference', 'record.category': 'Category',
                    'record.field_04': 'Invoice No.', 'record.field_05': 'Reason', 'record.field_06': 'Total Cost',
                    'details.col1': 'Item', 'details.col2': 'Quantity', 'details.col3': 'Units', 'details.col4': 'Par Level',
                    'details.col5': 'Stock Status', 'details.col6': 'Lot No.', 'details.col7': 'Expiry Date', 'record.field_09': 'Field 09', 'record.field_10': 'Field 10'})},
        'hidden': {'record.doctor', 'record.subcategory', 'record.field_01', 'record.field_02', 'record.field_03', 'record.field_07', 'record.field_08',
            'record.field_09', 'record.field_10'},
        'lists': {'record.category': ['Supplies', 'Equipment', 'Chemicals', 'Consumables', 'Other'],
            'record.field_10': ['Purchase Order', 'Credit Card', 'Check', 'Bank Transfer']},
        'columns': 7, 'subcategories': False,
        # Stock Status choices and the automatic words: Critical Low < Below Min < At PAR < Over PAR
        'remarks': ['At PAR', 'Over PAR', 'Below Min', 'Critical Low'],
        'words': {'low': 'Below Min', 'normal': 'At PAR', 'high': 'Over PAR', 'abnormal': '', 'critical_low': 'Critical Low', 'critical_high': ''}},
    'fields': {'title': 'Match Field ID', 'note': ('Plain names that match each Field ID (Organization, Contact, Record Number, Subject Name, '
            'Field 01, Column 1 ...): a neutral start for building your own database.'),
        'names': _names(FIELD_ID_NAMES),  # the built-in names
        'hidden': set(), 'lists': {'record.category': ['Category 1', 'Category 2', 'Category 3'], 'record.field_01': ['Female', 'Male', 'Other'],
            'record.field_10': ['Cash', 'Card', 'Check', 'Bank Transfer']},
        'columns': 5, 'subcategories': False},
}
def template_remarks(key):
    # (Remark choices, automatic words) of a template; the built-in ones (Animal Testing) when it has none
    template = TEMPLATES.get(key) or {}
    return list(template.get('remarks') or REMARK_DEFAULTS), dict(AUTO_WORD_DEFAULTS, **template.get('words', {}))
def template_names(key):
    # Every Field ID's (screen, report) name in this template.
    own = TEMPLATES[key]['names']; out = {}
    for field_id, (screen, report) in DISPLAY_DEFAULTS.items():
        mine = own.get(field_id)
        out[field_id] = (mine[0] if mine else screen, (mine[1] if mine else report) if report is not None else None)
    return out
# Results grid size (per database: Results > Edit Page).
DETAIL_ROWS = 60
DETAIL_ROWS_MAX = 200
DETAIL_COLUMNS = 5
# details.col2: the column Paste Spreadsheet fills unless others are chosen in Results > Edit Page (DB.detail_column_choice)
RESULT_COLUMN = 2
DETAIL_COLUMNS_MAX = 8  # record_details has col1..col8
# Tests list and Remarks. The Results columns are used by position, whatever their names:
# column 1 the test, 2 the result, 3 units, 4 reference range, 5 remark.
TEST_COLUMN = 1; UNITS_COLUMN = 3; RANGE_COLUMN = 4; REMARK_COLUMN = 5
TEST_LIST_TABLE = ("CREATE TABLE IF NOT EXISTS test_list(test_id INTEGER PRIMARY KEY AUTOINCREMENT,test_name TEXT NOT NULL COLLATE NOCASE,"
    "test_type TEXT NOT NULL DEFAULT '' COLLATE NOCASE,category TEXT NOT NULL DEFAULT '' COLLATE NOCASE,units TEXT NOT NULL DEFAULT '',"
    "reference_range TEXT NOT NULL DEFAULT '',position INTEGER NOT NULL DEFAULT 0,critical_range TEXT NOT NULL DEFAULT '',"
    "UNIQUE(test_name,test_type,category))")
TEST_LIST_MAX = 2000; TEST_NAME_MAX = 80; TEST_TEXT_MAX = 120
# Critical Low / Critical High: a Result outside the analyte's Critical Range (Edit Analyte List)
REMARK_DEFAULTS = ['Normal', 'High', 'Low', 'Critical Low', 'Critical High', 'Abnormal']
REMARK_CHOICES_MAX = 50
# The Remark written for a result below, within and above its range: chosen from the Remark choices
# in Edit Analyte List ('' = leave the Remark empty). Only a Remark that is empty or one of these is replaced.
# 'abnormal': a Result that is not one of the words of a word range (Reference Range "Negative": Positive)
# 'critical_low' / 'critical_high': below / above the Critical Range ('' = the Below / Above range word)
AUTO_WORD_KEYS = ('low', 'normal', 'high', 'abnormal', 'critical_low', 'critical_high')
AUTO_WORD_DEFAULTS = {'low': 'Low', 'normal': 'Normal', 'high': 'High', 'abnormal': 'Abnormal', 'critical_low': 'Critical Low', 'critical_high': 'Critical High'}
AUTO_WORD_LABELS = {'low': 'Below range', 'normal': 'Within range', 'high': 'Above range', 'abnormal': 'Other word',
    'critical_low': 'Below critical', 'critical_high': 'Above critical'}
AUTO_KIND_KEYS = {'Low': 'low', 'Normal': 'normal', 'High': 'high', 'Abnormal': 'abnormal', 'Critical Low': 'critical_low', 'Critical High': 'critical_high'}
def auto_word(words, kind):
    # the Remark for an auto_remark() kind; an empty critical word falls back to the Below / Above range word
    key = AUTO_KIND_KEYS.get(kind, ''); word = words.get(key, '')
    if not word and key in ('critical_low', 'critical_high'): word = words.get(key.split('_')[1], '')
    return word
_NUMBER = r'[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|[+-]?\.\d+'
def plain_number(text):
    # '12', '-3.5', '1,250', '.5' -> float; anything else (words such as Negative, '<0.1', '5 mg') -> None.
    text = str(text or '').strip()
    return float(text.replace(',', '')) if re.fullmatch(_NUMBER, text) else None
def parse_reference_range(text):
    # '5.5 - 8.5', '5.5-8.5', '5.5 to 8.5', '< 10', '<= 10', 'up to 10', '> 2', '>= 2' ->
    # (low, high, low_included, high_included) with None for an open end; anything else -> None.
    t = ' '.join(str(text or '').replace('\u2013', '-').replace('\u2014', '-').replace('\u2212', '-').replace('\u2264', '<=').replace('\u2265', '>=').split())
    m = re.fullmatch(rf'({_NUMBER}) ?(?:-|to) ?({_NUMBER})', t, re.I)
    if m:
        low, high = plain_number(m.group(1)), plain_number(m.group(2))
        return (low, high, True, True) if low <= high else None
    m = re.fullmatch(rf'(<=|<|>=|>|up to|under|below|over|above) ?({_NUMBER})', t, re.I)
    if not m: return None
    sign = m.group(1).lower(); value = plain_number(m.group(2))
    if sign in ('<=', 'up to'): return (None, value, True, True)
    if sign in ('<', 'under', 'below'): return (None, value, True, False)
    if sign == '>=': return (value, None, True, True)
    return (value, None, False, True)
RANGE_NOTE_WORDS = {'see', 'note', 'notes', 'comment', 'comments', 'refer', 'pending', 'varies', 'n/a', 'na', 'report', 'interpretation', 'attached'}
def expected_words(reference_range):
    # A word Reference Range: the Results that are normal, e.g. "Negative", "Negative / Not detected",
    # "No growth", "Negative or Equivocal" -> {'negative', ...}. Up to 5 choices of up to 4 words each, separated by
    # / , ; or "or"; no digits (number ranges are handled by parse_reference_range). Anything else -> None.
    t = ' '.join(str(reference_range or '').split())
    if not t or re.search(r'\d', t) or len(t) > 80: return None
    parts = [p.strip() for p in re.split(r'\s*(?:/|,|;|\bor\b)\s*', t, flags=re.I) if p.strip()]
    if not parts or len(parts) > 5 or any(len(p.split()) > 4 for p in parts): return None
    # a note rather than an answer ("See note", "Refer to comment", "Pending", "N/A") is not a word range
    # looked for in the whole text, so N/A is not split into N and A
    if any(w in RANGE_NOTE_WORDS for w in re.findall(r"[a-z/']+", t.casefold())): return None
    return {p.casefold() for p in parts}
def critical_problem(reference_range, critical_range):
    # '' when the Critical Range can be used with this Reference Range, else why not: both number ranges, the
    # critical limits outside (or equal to) the reference limits, a critical low only with a reference low (and high).
    if not str(critical_range or '').strip(): return ''
    crit = parse_reference_range(critical_range); limits = parse_reference_range(reference_range)
    if crit is None: return 'it is not a number range (for example 5 - 500, >= 5 or <= 500)'
    if limits is None: return 'it needs a number range as the reference range'
    c_low, c_high = crit[0], crit[1]; low, high = limits[0], limits[1]
    if c_low is not None and (low is None or c_low > low):
        return 'its low limit must be at or below the low limit of the reference range'
    if c_high is not None and (high is None or c_high < high):
        return 'its high limit must be at or above the high limit of the reference range'
    return ''
def auto_remark(result, reference_range, critical_range=''):
    # High, Low or Normal for a number result and a number range; Normal or Abnormal for a word range
    # (the Result is or is not one of its words); None otherwise. Critical Low / Critical High below /
    # above the analyte's Critical Range (only when critical_problem() finds nothing wrong).
    value = plain_number(result); limits = parse_reference_range(reference_range)
    crit = parse_reference_range(critical_range) if value is not None and not critical_problem(reference_range, critical_range) else None
    if crit is not None:
        c_low, c_high, c_low_in, c_high_in = crit
        if c_low is not None and (value < c_low or (value == c_low and not c_low_in)): return 'Critical Low'
        if c_high is not None and (value > c_high or (value == c_high and not c_high_in)):
            return 'Critical High'
    if limits is None:
        words = expected_words(reference_range)
        text = ' '.join(str(result or '').casefold().strip(' .').split())
        if words is None or not text: return None
        # a closing period and a 3+ letter abbreviation (Neg for Negative) count as the word
        same = text in words or (len(text) >= 3 and text.isalpha() and any(w.startswith(text) for w in words))
        return 'Normal' if same else 'Abnormal'
    if value is None: return None
    low, high, low_in, high_in = limits
    if low is not None and (value < low or (value == low and not low_in)): return 'Low'
    if high is not None and (value > high or (value == high and not high_in)): return 'High'
    return 'Normal'
def clean_text(value, limit):
    return ' '.join(str(value or '').split())[:limit]
def _types_key(test_types):
    # A sample's Test Types (a list, or one name) as compared: spaces tidied, capitals ignored, in their order.
    items = test_types if isinstance(test_types, (list, tuple)) else [test_types]
    return [' '.join(str(x or '').split()).casefold() for x in items if str(x or '').strip()]
def _pick_test_row(rows, test_type, category):
    # rows: (test_type, category, ...) for one analyte. test_type: the sample's Test Types (or one). The row
    # of the sample's first Test Type that has the analyte (this species first, then all species), then the next
    # Test Type; an analyte saved without a Test Type after those. A sample without a Test Type: every
    # row (this species first).
    types = _types_key(test_type)
    c = ' '.join(str(category or '').split()).casefold()
    def score(r):
        rt, rc = ' '.join(str(r[0] or '').split()).casefold(), (r[1] or '').casefold()
        if rc and rc != c: return None
        if rt:
            if types and rt not in types: return None
            base = types.index(rt) * 2 if types else 0
        else: base = 1000
        return base + (0 if rc else 1)
    scored = [(score(r), r) for r in rows]; scored = [x for x in scored if x[0] is not None]
    return min(scored, key=lambda x: x[0])[1] if scored else None
def test_defaults(db, name, category, test_type=''):
    # (units, reference range) of an analyte on the Analyte list for this record's Test Type and species
    # (see _pick_test_row). None if it is not on the list.
    name = ' '.join(str(name or '').split())
    if not name: return None
    try:
        rows = db.q('SELECT test_type,category,units,reference_range,critical_range FROM test_list WHERE test_name=? COLLATE NOCASE', (name,))
        if not rows and not name.isascii():
            # SQLite matches capitals only for A-Z: Ácido / ácido are compared here instead
            key = name.casefold()
            rows = [r[1:] for r in db.q('SELECT test_name,test_type,category,units,reference_range,critical_range FROM test_list') if ' '.join(str(r[0]).split()).casefold() == key]
    except sqlite3.OperationalError: return None
    pick = _pick_test_row(rows, test_type, category)
    # (units, reference range, critical range); and the row's Test Type
    return (pick[2] or '', pick[3] or '', pick[4] or '', pick[0] or '') if pick else None
def test_names(db, category=None, test_type=''):
    # Analytes offered for a record (A-Z, once): those of its Test Types (one or more) and those saved without a
    # Test Type, for its species or all; a record without a Test Type is offered every analyte.
    try: rows = db.q('SELECT test_name,test_type,category FROM test_list')
    except sqlite3.OperationalError: return []
    seen = {}
    for name, rt, rc in rows:
        if _pick_test_row([(rt, rc)], test_type, category) is not None: seen.setdefault(name.casefold(), name)
    return sorted(seen.values(), key=str.casefold)
def type_analytes(db, test_type, category=''):
    # [(analyte, units, reference range)] of a Test Type, in list order: the analytes listed for that
    # Test Type (for this species or all species). Analytes listed for any Test Type are not included.
    t = ' '.join(str(test_type or '').split())
    if not t: return []
    try:
        if t.isascii():
            rows = db.q('SELECT test_name,test_type,category,units,reference_range,position,test_id FROM test_list WHERE test_type=? COLLATE NOCASE ORDER BY position,test_id', (t,))
        else:  # capitals of letters beyond A-Z (Química / QUÍMICA) are compared here
            rows = [r for r in db.q("SELECT test_name,test_type,category,units,reference_range,position,test_id FROM test_list WHERE test_type<>'' ORDER BY position,test_id")
                if ' '.join(str(r[1]).split()).casefold() == t.casefold()]
    except sqlite3.OperationalError: return []
    species = ' '.join(str(category or '').split()).casefold(); best = {}
    for name, rt, rc, units, rng, pos, tid in rows:
        if rc and rc.casefold() != species: continue  # another species' row
        key = name.casefold(); order = min((pos, tid), best[key]['order']) if key in best else (pos, tid)
        # this species' row wins over the all-species row
        if key not in best or (rc and not best[key]['species']):
            best[key] = {'name': name, 'units': units or '', 'range': rng or '', 'species': bool(rc), 'order': order}
        else: best[key]['order'] = order
    return [(v['name'], v['units'], v['range']) for v in sorted(best.values(), key=lambda v: v['order'])]
def add_type_rows(db, record_number, commit=True, only=None):
    # One empty Results row per analyte of the record's Test Types (each in turn) that the record does not
    # have yet, with its Units and Reference Range, in the first free rows. Returns (added, did not fit). Nothing typed
    # is changed and no row is removed. only: just these Test Types (one just added), so rows deleted on purpose
    # for the sample's other Test Types do not come back.
    row = db.q('SELECT record_type,category FROM records WHERE record_number=?', (record_number,))
    if not row: return 0, 0
    wanted = []; names = set()
    for test_type in (record_test_types(db, record_number) if only is None else clean_test_types(only)):
        for item in type_analytes(db, test_type, row[0][1]):
            if item[0].casefold() not in names: names.add(item[0].casefold()); wanted.append(item)
    if not wanted: return 0, 0
    rows, cols = db.detail_layout()
    current = {int(r[0]): r[1] for r in db.q('SELECT row_no,col1 FROM record_details WHERE record_number=?', (record_number,))}
    have = {' '.join(str(v or '').split()).casefold() for v in current.values()}
    free = [n for n in range(1, rows + 1) if n not in current]
    todo = [a for a in wanted if a[0].casefold() not in have]
    added = list(zip(free, todo))
    names = ','.join(f'col{i}' for i in range(1, DETAIL_COLUMNS_MAX + 1))
    marks = ','.join('?' * DETAIL_COLUMNS_MAX)
    for row_no, (name, units, rng) in added:
        values = [''] * DETAIL_COLUMNS_MAX; values[TEST_COLUMN-1] = name
        if UNITS_COLUMN <= cols: values[UNITS_COLUMN-1] = units
        if RANGE_COLUMN <= cols: values[RANGE_COLUMN-1] = rng
        db.c.execute(f'INSERT INTO record_details(record_number,row_no,{names}) VALUES(?,?,{marks})', (record_number, row_no, *values))
    if commit and added: db.c.commit()
    if added:
        LOG.info('%s: %s analyte row(s) of %s added', record_number, len(added), ', '.join(record_test_types(db, record_number)))
    return len(added), len(todo) - len(added)
def type_rows_needed(db, record_number, extra_type):
    # (analyte rows a new Test Type would add, free rows left) for a record, before adding it.
    row = db.q('SELECT category FROM records WHERE record_number=?', (record_number,))
    have = {' '.join(str(r[0] or '').split()).casefold() for r in db.q('SELECT col1 FROM record_details WHERE record_number=?', (record_number,))}
    todo = [a for a in type_analytes(db, extra_type, row[0][0] if row else '') if a[0].casefold() not in have]
    rows, cols = db.detail_layout()
    used = {int(r[0]) for r in db.q('SELECT row_no FROM record_details WHERE record_number=?', (record_number,))}
    return len(todo), len([n for n in range(1, rows + 1) if n not in used])
def record_category(db, record_number):
    row = db.q('SELECT category FROM records WHERE record_number=?', (record_number,))
    return (row[0][0] or '') if row else ''
def record_test_type(db, record_number):
    row = db.q('SELECT record_type FROM records WHERE record_number=?', (record_number,))
    return (row[0][0] or '') if row else ''
# ---- several Test Types per sample: the first in records.record_type, the others in record_extra_types ----
MAX_TEST_TYPES = 10
def type_species(db, test_type):
    # the species a Test Type's rows are listed for ([''] first when some rows are for every species); [] = no rows
    t = ' '.join(str(test_type or '').split()).casefold(); out = []
    if not t: return out
    try: rows = db.q("SELECT test_type,category FROM test_list WHERE test_type<>'' ORDER BY position,test_id")
    except sqlite3.OperationalError: return out
    for rt, rc in rows:
        if ' '.join(str(rt).split()).casefold() != t: continue
        rc = ' '.join(str(rc or '').split())
        if not rc: return ['']
        if rc.casefold() not in {x.casefold() for x in out}: out.append(rc)
    return out
def record_test_types(db, record_number):
    # Every Test Type of a sample, in order (an empty list when it has none).
    row = db.q('SELECT record_type FROM records WHERE record_number=?', (record_number,))
    first = str(row[0][0] or '').strip() if row else ''
    try:
        more = [r[0] for r in db.q('SELECT test_type FROM record_extra_types WHERE record_number=? ORDER BY position', (record_number,))]
    except sqlite3.OperationalError: more = []
    return clean_test_types(([first] if first else []) + more)
def clean_test_types(types):
    # Blank ones dropped, each name once (capitals and spaces ignored); the names are kept as typed.
    out = []; seen = set()
    for t in types:
        t = str(t or '').strip()[:120]; key = ' '.join(t.split()).casefold()
        if t and key not in seen: seen.add(key); out.append(t)
    return out
def unlisted_test_types(types, old=()):
    # the Test Types of a sample that are not on the Test Type list (Edit Lists), apart from those it
    # already had: a typed Test Type that does not exist yet is never saved by itself
    norm = lambda x: ' '.join(str(x or '').split()).casefold()
    listed = {norm(x) for x in list_choices('record.record_type')}; had = {norm(x) for x in old or ()}
    return [t for t in types or () if norm(t) and norm(t) not in listed and norm(t) not in had]
def unlisted_type_message(unknown):
    TT = L('record.record_type'); names = ', '.join(f'"{x}"' for x in unknown); one = len(unknown) == 1
    return (f'{names} {"is" if one else "are"} not on the {TT} list. Choose a {TT} from the dropdown, or add '
        f'{"it" if one else "them"} in Edit Lists > {TT}.')
def check_test_types(types):
    types = clean_test_types(types)
    if len(types) > MAX_TEST_TYPES:
        raise ValueError(f'{a_record().capitalize()} can have at most {MAX_TEST_TYPES} {L("record.record_type")}s.')
    return types
def set_record_test_types(db, record_number, types):
    # In the caller's transaction (no commit): the first Test Type in records.record_type, the others in order.
    types = check_test_types(types)
    db.c.execute('UPDATE records SET record_type=? WHERE record_number=?', (types[0] if types else None, record_number))
    db.c.execute('DELETE FROM record_extra_types WHERE record_number=?', (record_number,))
    db.c.executemany('INSERT INTO record_extra_types(record_number,position,test_type) VALUES(?,?,?)', [(record_number, i, t) for i, t in enumerate(types[1:], start=2)])
    return types
def types_text(types): return ', '.join(types)
def new_test_types(old, new):
    # the Test Types in new that old does not have (capitals and spaces ignored)
    have = {' '.join(t.split()).casefold() for t in old}
    return [t for t in new if ' '.join(t.split()).casefold() not in have]
def test_types_from_form(form, current=None):
    # A network Sample form's Test Types: record_type, then record_type_2, record_type_3 ... in order. A form
    # without the other boxes keeps the sample's other Test Types; without any Test Type box (the row is
    # hidden) None: nothing changes.
    keys = sorted((k for k in form if re.fullmatch(r'record_type_\d{1,2}', k)), key=lambda k: int(k.rsplit('_', 1)[1]))
    if 'record_type' not in form and not keys: return None
    more = [form[k] for k in keys] if keys else list((current or [])[1:])
    return check_test_types([form.get('record_type', '')] + more)
def test_types_sql(alias='s'):
    # SQL: a sample's Test Types as "CBC, Chemistry Panel" (lists and search columns)
    more = f"(SELECT group_concat(test_type, ', ') FROM (SELECT test_type FROM record_extra_types x WHERE x.record_number={alias}.record_number ORDER BY position))"
    return f"trim(COALESCE({alias}.record_type,'') || COALESCE(', ' || {more}, ''), ', ')"
def test_type_match_sql(alias='s'):
    # SQL with two ? (the Test Type twice): the sample has that Test Type, first or any other.
    return f"({alias}.record_type=? OR EXISTS(SELECT 1 FROM record_extra_types x WHERE x.record_number={alias}.record_number AND x.test_type=?))"
def spreadsheet_text(value):
    # one copied cell: tabs and line breaks would split it across cells or rows, so they become spaces
    return re.sub(r'[\t\r\n]+', ' ', str('' if value is None else value)).strip()
SPREADSHEET_CELL_MAX = 40; SPREADSHEET_WORDS_MAX = 6
def spreadsheet_cells(text, labels):
    # Paste From Spreadsheet: the copied text must be spreadsheet cells (a number or a few words each, such as
    # 184, 4.8, Negative or Not detected). labels: the names of the Results columns the button fills (chosen
    # in Results > Edit Page), left to right; the copied columns go into them in that order. Returns one list of
    # values per copied row (a row may have fewer values than columns), or raises ValueError saying what is wrong
    # (more columns than chosen, a value that is a sentence or a paragraph, a cell with several lines).
    text = str(text or '').replace('\r\n', '\n').replace('\r', '\n')
    while text.endswith('\n'): text = text[:-1]
    if not text.strip(): raise ValueError('The clipboard does not contain any cells.')
    labels = list(labels); count = len(labels)
    names = labels[0] if count == 1 else ', '.join(labels[:-1]) + ' and ' + labels[-1]
    how = (f'Copy the cells of {"one column" if count == 1 else f"up to {count} columns"} in a spreadsheet program '
        f'(a number or a few words per cell, up to {SPREADSHEET_CELL_MAX} characters), then click Paste Spreadsheet.')
    def own(cell):
        # Excel puts quote marks around a cell that holds one, and doubles the one inside
        if len(cell) >= 2 and cell[0] == cell[-1] == '"': return cell[1:-1].replace('""', '"').strip()
        return cell
    out = []
    for number, line in enumerate(text.split('\n'), start=1):
        parts = line.split('\t')
        while len(parts) > count and not parts[-1].strip(): parts.pop()
        if len(parts) > count:
            raise ValueError(f'The copied cells have more than {"one column" if count == 1 else f"{count} columns"} (row {number}). '
                f'Paste Spreadsheet fills {names} (choose the columns in {L("tab.details")} > Edit Page).\n\n{how}')
        for part in parts:
            cell = part.strip(); words = cell.split()
            if cell.startswith('"') and (len(cell) == 1 or not cell.endswith('"')):
                raise ValueError(f'Row {number} has a cell with several lines. Each cell must be one line.\n\n{how}')
            if len(cell) > SPREADSHEET_CELL_MAX or len(words) > SPREADSHEET_WORDS_MAX or (len(words) >= 3 and cell[-1:] in '.!?'):
                raise ValueError(f'This looks like a sentence or a paragraph, not spreadsheet cells (row {number}: '
                    f'{len(cell)} characters, {len(words)} words).\n\n{how}')
        out.append([own(part.strip()) for part in parts])
    return out
def spreadsheet_column(text, label='Result'):
    # One column: the values of a single copied column.
    return [row[0] if row else '' for row in spreadsheet_cells(text, [label])]

def results_follow_up(db, record_number, saved, cells):
    # Cells to save after an edit, with what the Tests list and automatic Remarks add:
    # - an analyte typed or chosen in column 1 fills its Units and Reference Range when those cells are empty
    #   (the Analyte list row for the record's Test Type and species first);
    # - with automatic Remarks on, a changed Result or Reference Range sets the Remark to the word chosen for
    #   below / within / above the range , but only when the Remark is empty or already one of those
    #   words, and not changed in this edit.
    # saved: {row: [col1..col8]} before the edit; cells: {(row, column): text}. Nothing already typed is replaced.
    out = {k: str(v if v is not None else '').strip() for k, v in cells.items()}
    rows, cols = db.detail_layout(); category = None; test_type = None
    # automatic Remarks and their words per Test Type: the row's Analyte's Test Type, else the sample's
    # first Test Type (each uses the database's settings unless it has its own)
    setups = {}
    def setup_for(kind):
        if kind not in setups: setups[kind] = remark_setup(db, kind)
        return setups[kind]
    any_auto = db.auto_remarks() or any(v['auto'] for v in db.type_remark_setups().values())
    old = lambda r, c: (saved.get(r, [''] * DETAIL_COLUMNS_MAX)[c-1] or '').strip()
    new = lambda r, c: out.get((r, c), old(r, c))
    changed = lambda r, c: (r, c) in out and new(r, c) != old(r, c)
    for r in sorted({r for r, c in cells}):
        if not 1 <= r <= rows: continue
        if TEST_COLUMN <= cols and changed(r, TEST_COLUMN) and new(r, TEST_COLUMN):
            if category is None:
                # all of them
                category = record_category(db, record_number)
                test_type = record_test_types(db, record_number)
            found = test_defaults(db, new(r, TEST_COLUMN), category, test_type)
            if found:
                for c, value in ((UNITS_COLUMN, found[0]), (RANGE_COLUMN, found[1])):
                    if c <= cols and value and not new(r, c) and not changed(r, c): out[(r, c)] = value
        if any_auto and REMARK_COLUMN <= cols and (changed(r, RESULT_COLUMN) or changed(r, RANGE_COLUMN)) and not changed(r, REMARK_COLUMN):
            # the analyte's Critical Range from the list (ignored when it does not fit the row's range)
            critical = ''; row_type = None
            if category is None:
                category = record_category(db, record_number)
                test_type = record_test_types(db, record_number)
            if TEST_COLUMN <= cols and new(r, TEST_COLUMN):
                found = test_defaults(db, new(r, TEST_COLUMN), category, test_type)
                critical = found[2] if found else ''; row_type = found[3] if found and found[3] else None
            _, auto, words = setup_for(row_type or (test_type[0] if test_type else ''))
            if not auto: continue
            kind = auto_remark(new(r, RESULT_COLUMN), new(r, RANGE_COLUMN), critical)
            now = new(r, REMARK_COLUMN)
            if kind:
                # the word for below / within / above the range; a blank word leaves the Remark empty (an automatic
                # word from before is taken out)
                remark = auto_word(words, kind)
                if now != remark and (not now or now.casefold() in {x.casefold() for x in words.values() if x}):
                    out[(r, REMARK_COLUMN)] = remark
    return out

def _type_key(test_type): return ' '.join(str(test_type or '').split()).casefold()
def remark_setup(db, test_type):
    # (choices, automatic on, words) of a Test Type: its own when it has them (Edit Analyte List), else
    # the database's (All Test Types)
    own = db.type_remark_setups().get(_type_key(test_type)) if test_type else None
    if own: return list(own['choices']), bool(own['auto']), dict(own['words'])
    return db.remark_choices(), db.auto_remarks(), db.auto_remark_words()
def record_remark_choices(db, record_number):
    # the Remark choices offered on a sample: those of each of its Test Types in turn (once each)
    out, seen = [], set(); types = record_test_types(db, record_number) if record_number else []
    for test_type in (types or ['']):
        for value in remark_setup(db, test_type)[0]:
            if value.casefold() not in seen: seen.add(value.casefold()); out.append(value)
    return out
def lookup_display(row): return ' | '.join(str(value or '') for value in row[1:])
# Typed text -> (id, row): the current choice if its name still matches, else a unique exact match,
# else a unique partial match; (None, None) otherwise.
def resolve_lookup_choice(rows, typed, existing_id=None):
    text = (typed or '').strip()
    if not text: return None, None
    normalized = text.casefold()
    if existing_id is not None:
        for row in rows:
            if int(row[0]) == int(existing_id) and lookup_display(row).casefold() == normalized:
                return int(row[0]), row
    exact = [r for r in rows if lookup_display(r).casefold() == normalized or str(r[1] or '').strip().casefold() == normalized]
    if len(exact) == 1: return int(exact[0][0]), exact[0]
    hits = [r for r in rows if normalized in lookup_display(r).casefold()]
    if len(hits) == 1: return int(hits[0][0]), hits[0]
    return None, None

# ---- General names ----
# Tables, columns and Field IDs use general words (organization, contact, record, ...).
# a network account linked to an inactive employee keeps that link (no taking over the account)
NETWORK_USER_KEEP_TRIGGER = ('CREATE TRIGGER IF NOT EXISTS network_user_keeps_inactive_employee BEFORE UPDATE OF employee_id ON network_users '
    'WHEN OLD.employee_id IS NOT NULL AND NEW.employee_id IS NOT OLD.employee_id '
    'AND EXISTS (SELECT 1 FROM employees WHERE employee_id=OLD.employee_id AND active=0) '
    "BEGIN SELECT RAISE(ABORT, 'network account of an inactive employee'); END")
# Every table, index and trigger. A database lacking any of these tables or columns is not opened (database_problem).
SCHEMA = (
    'CREATE TABLE IF NOT EXISTS organizations(organization_id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT NOT NULL,contact_first_name TEXT,contact_last_name TEXT,'
    'email TEXT,address TEXT,city TEXT,state_province TEXT,postal_code TEXT,mobile_phone TEXT,fixed_phone TEXT,fax TEXT,notes TEXT)',
    'CREATE TABLE IF NOT EXISTS contacts(contact_id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT,first_name TEXT,last_name TEXT,'
    'email TEXT,address TEXT,city TEXT,state_province TEXT,postal_code TEXT,mobile_phone TEXT,fixed_phone TEXT,fax TEXT,notes TEXT)',
    'CREATE TABLE IF NOT EXISTS employees(employee_id INTEGER PRIMARY KEY,employee_name TEXT UNIQUE NOT NULL,active INTEGER NOT NULL DEFAULT 1 CHECK(active IN (0,1)))',
    'CREATE TABLE IF NOT EXISTS subcategories(subcategory_name TEXT PRIMARY KEY COLLATE NOCASE,is_custom INTEGER NOT NULL DEFAULT 0 CHECK(is_custom IN (0,1)))',
    # record_type: the first record type (the others are in record_extra_types); report_text / report_style: the text after
    # the results on this record's report, and its formatting (JSON)
    'CREATE TABLE IF NOT EXISTS records(record_number TEXT PRIMARY KEY,record_type TEXT,completed_date TEXT,received_date TEXT,'
    'responsible_employee_id INTEGER,status TEXT,organization_id INTEGER,contact_id INTEGER,subject_name TEXT,category TEXT,subcategory TEXT,'
    'field_01 TEXT,field_02 REAL,field_03 REAL,field_04 TEXT,field_05 TEXT,field_06 TEXT,field_07 TEXT,field_08 TEXT,field_09 TEXT,field_10 TEXT,'
    'notes TEXT,report_text TEXT,report_style TEXT,FOREIGN KEY(responsible_employee_id) REFERENCES employees(employee_id),'
    'FOREIGN KEY(organization_id) REFERENCES organizations(organization_id),FOREIGN KEY(contact_id) REFERENCES contacts(contact_id))',
    'CREATE TABLE IF NOT EXISTS record_extra_types(record_number TEXT NOT NULL,position INTEGER NOT NULL,test_type TEXT NOT NULL,'
    'PRIMARY KEY(record_number,position),FOREIGN KEY(record_number) REFERENCES records(record_number) ON UPDATE CASCADE ON DELETE CASCADE)',
    'CREATE TABLE IF NOT EXISTS record_details(record_number TEXT NOT NULL,row_no INTEGER NOT NULL,'
    + ','.join(f'col{n} TEXT' for n in range(1, DETAIL_COLUMNS_MAX + 1)) + ',PRIMARY KEY(record_number,row_no),'
    'FOREIGN KEY(record_number) REFERENCES records(record_number) ON UPDATE CASCADE ON DELETE CASCADE)',
    # completed_at is set on Done and cleared on Reopen; done tasks stay in the table
    'CREATE TABLE IF NOT EXISTS tasks(task_id INTEGER PRIMARY KEY AUTOINCREMENT,record_number TEXT,description TEXT NOT NULL,due_date TEXT,'
    'created_at TEXT NOT NULL,responsible_employee_id INTEGER,completed_at TEXT,'
    'FOREIGN KEY(record_number) REFERENCES records(record_number) ON UPDATE CASCADE ON DELETE CASCADE,'
    'FOREIGN KEY(responsible_employee_id) REFERENCES employees(employee_id))',
    'CREATE TABLE IF NOT EXISTS task_additional_responsible(task_id INTEGER NOT NULL,employee_id INTEGER NOT NULL,PRIMARY KEY(task_id,employee_id),'
    'FOREIGN KEY(task_id) REFERENCES tasks(task_id) ON DELETE CASCADE,FOREIGN KEY(employee_id) REFERENCES employees(employee_id))',
    'CREATE TABLE IF NOT EXISTS app_settings(setting_key TEXT PRIMARY KEY,setting_value TEXT NOT NULL)',
    # one row per Field ID; NULL = the built-in name
    'CREATE TABLE IF NOT EXISTS display_names(field_id TEXT PRIMARY KEY,screen_name TEXT,report_name TEXT)',
    'CREATE TABLE IF NOT EXISTS list_choices(field_id TEXT NOT NULL,position INTEGER NOT NULL,value TEXT NOT NULL,PRIMARY KEY(field_id,position))',
    'CREATE TABLE IF NOT EXISTS report_assets(asset_name TEXT PRIMARY KEY,data BLOB NOT NULL,updated_at TEXT NOT NULL)',
    TEST_LIST_TABLE,
    'CREATE TABLE IF NOT EXISTS record_merge_audit(audit_id INTEGER PRIMARY KEY AUTOINCREMENT,merged_at TEXT,entity_type TEXT,winner_id INTEGER,'
    'loser_id INTEGER,records_reassigned INTEGER,before_json TEXT,after_json TEXT,notes_added TEXT)',
    # Network accounts and Change History are made in both editions, so a database works in either.
    'CREATE TABLE IF NOT EXISTS network_users(user_id INTEGER PRIMARY KEY AUTOINCREMENT,username TEXT NOT NULL UNIQUE COLLATE NOCASE,display_name TEXT,'
    'password_hash TEXT NOT NULL,can_edit INTEGER NOT NULL DEFAULT 0 CHECK(can_edit IN (0,1)),active INTEGER NOT NULL DEFAULT 1 CHECK(active IN (0,1)),'
    'created_at TEXT NOT NULL,last_login TEXT,employee_id INTEGER)',
    'CREATE TABLE IF NOT EXISTS change_log(change_id INTEGER PRIMARY KEY AUTOINCREMENT,changed_at TEXT NOT NULL,user_name TEXT NOT NULL,device TEXT,'
    'item_type TEXT NOT NULL,item_key TEXT NOT NULL,action TEXT NOT NULL,details TEXT)',
    'CREATE INDEX IF NOT EXISTS idx_records_status ON records(status)', 'CREATE INDEX IF NOT EXISTS idx_records_received ON records(received_date)',
    'CREATE INDEX IF NOT EXISTS idx_records_completed ON records(completed_date)', 'CREATE INDEX IF NOT EXISTS idx_records_subject ON records(subject_name)',
    'CREATE INDEX IF NOT EXISTS idx_records_organization ON records(organization_id)', 'CREATE INDEX IF NOT EXISTS idx_records_contact ON records(contact_id)',
    'CREATE INDEX IF NOT EXISTS idx_record_extra_types_type ON record_extra_types(test_type)',
    'CREATE INDEX IF NOT EXISTS idx_tasks_created ON tasks(created_at,task_id)', 'CREATE INDEX IF NOT EXISTS idx_tasks_sample ON tasks(record_number,created_at,task_id)',
    'CREATE INDEX IF NOT EXISTS idx_tasks_responsible ON tasks(responsible_employee_id)',
    'CREATE INDEX IF NOT EXISTS idx_change_log_item ON change_log(item_type,item_key,change_id)', NETWORK_USER_KEEP_TRIGGER)
class DatabaseProblem(Exception):
    """The database file cannot be opened by this version; the text says why. The file was not changed."""
def table_columns(connection):
    tables = [r[0] for r in connection.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")]
    return {t: {r[1] for r in connection.execute(f'PRAGMA table_info("{t}")')} for t in tables}
def database_problem(path):
    # '' if this version can open the file (or there is none yet), else the reason. Only reads.
    path = Path(path)
    try:
        if not path.is_file() or not path.stat().st_size: return ''
        # without a -wal file nobody has it open: immutable then, so SQLite makes no -wal and -shm files beside it
        how = '?mode=ro' if path.with_name(path.name + '-wal').exists() else '?mode=ro&immutable=1'
        with closing(sqlite3.connect(path.resolve().as_uri() + how, uri=True, timeout=5)) as c:
            marked = c.execute('PRAGMA application_id').fetchone()[0]
            layout = c.execute('PRAGMA user_version').fetchone()[0]
            have = table_columns(c)
            current = 'app_settings' in have and c.execute("SELECT 1 FROM app_settings WHERE setting_key='names_baseline'").fetchone()
    except (sqlite3.OperationalError, OSError): return ''  # in use or not readable now: opening it says why
    except sqlite3.DatabaseError as e:
        return (f'{path.name} is damaged or is not a database ({e}). It was not changed.\n\nTo go back to the last backup: move {path.name} to '
            f'another folder, then copy the newest file from {BACKUP_DIR_NAME} here and name it {path.name}.')
    if not have and marked in (0, DB_FORMAT_ID): return ''
    keep = f'It was not changed.\n\nMove {path.name} to another folder to start with a new database.'
    if marked not in (0, DB_FORMAT_ID) or 'records' not in have and 'samples' not in have:
        return f'{path.name} was made by another program. {keep}'
    if layout > DB_LAYOUT:
        return f'{path.name} was used with a newer version of {APP_NAME}, which this version ({VERSION}) cannot read. It was not changed.\n\nOpen it with the newer version.'
    with closing(sqlite3.connect(':memory:')) as c:
        for statement in SCHEMA: c.execute(statement)
        need = table_columns(c)
    if not current or any(columns - have.get(table, set()) for table, columns in need.items()):
        return f'{path.name} was made by a test version of {APP_NAME} that is too old for this one. {keep}'
    return ''
# The program's own database connection: schema, upgrades, backups and every query and save.
class DB:
    def __init__(self, path=DBFILE):
        problem = database_problem(path)
        if problem: raise DatabaseProblem(problem)
        self.is_new_database = not Path(path).exists()
        self.c = sqlite3.connect(path, timeout=5); self.c.row_factory = sqlite3.Row
        self.c.execute('PRAGMA foreign_keys=ON'); self.c.execute('PRAGMA journal_mode=WAL')
        self.c.execute('PRAGMA synchronous=NORMAL'); self.c.execute('PRAGMA busy_timeout=5000')
        self.c.create_function('us_date', 1, sql_us_date, deterministic=True); self.path = Path(path)
        self.c.create_function('natural_key', 1, natural_key, deterministic=True)
        if not self.is_new_database:
            try: daily_backup(self.c, self.path)
            except Exception: LOG.exception('Automatic daily backup failed')
        self.schema(); self.stamp_format()
    def stamp_format(self):
        # The file header says which program's database this is (application_id) and its table layout (user_version).
        # Only the header changes, never a record.
        try:
            for name, value in (('application_id', DB_FORMAT_ID), ('user_version', DB_LAYOUT)):
                if self.c.execute(f'PRAGMA {name}').fetchone()[0] == 0:
                    self.c.execute(f'PRAGMA {name}={int(value)}'); self.c.commit()
        except sqlite3.Error: LOG.exception('Could not set the database file format ID')
    def schema(self):
        with self.c:
            for statement in SCHEMA: self.c.execute(statement)
            self.c.execute("INSERT OR IGNORE INTO app_settings(setting_key,setting_value) VALUES('names_baseline','field_id')")
            # the built-in breed suggestions, only for templates that have them
            if TEMPLATES.get(self.setup_template(), {}).get('subcategories'):
                self.c.executemany('INSERT OR IGNORE INTO subcategories(subcategory_name,is_custom) VALUES(?,0)', [(x,) for x in SUBCATEGORIES])
        # one network account per employee; a database that already has two for one employee is left as it is
        if not self.add_network_user_rule():
            LOG.warning('Network Users: an employee is linked to more than one network user; '
                'the one-account rule is added once that is changed in Settings > Network Users')
    def setup_template(self):
        # the template last loaded ('' for databases made before templates: Animal Testing names)
        try:
            return self.c.execute("SELECT setting_value FROM app_settings WHERE setting_key='setup_template'").fetchone()[0]
        except (TypeError, sqlite3.Error): return ''
    def apply_template(self, key):
        # names, hidden rows, lists, breed suggestions and Results columns of a template; records unchanged.
        # Returns a note when the Results column count had to stay (columns in use).
        template = TEMPLATES[key]; note = ''
        self.save_display_names(template_names(key), set(template['hidden']))
        self.save_lists({f: template['lists'].get(f) or list_defaults(f) for f in ('record.category', 'record.field_01', 'record.field_10')})
        rows, cols = self.detail_layout()
        if cols != template['columns']:
            try: self.set_detail_layout(rows, template['columns'])
            except ValueError as e: note = f'The {L("tab.details")} columns stay at {cols}: {e}'
        # back to Result; Copy Results back to every column
        for kind in ('paste', 'clear'):
            self.set_detail_column_choice(kind, [RESULT_COLUMN])
        self.set_detail_column_choice('copy', None)
        with self.c:
            if template['subcategories']:
                self.c.executemany('INSERT OR IGNORE INTO subcategories(subcategory_name,is_custom) VALUES(?,0)', [(x,) for x in SUBCATEGORIES])
            else: self.c.execute('DELETE FROM subcategories WHERE is_custom=0')
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('setup_template',?)", (key,))
            # Dropdown / Scroll Bar rows back to the defaults; no Test Type with its own Remark choices
            self.c.execute("DELETE FROM app_settings WHERE setting_key='field_styles'")
            self.c.execute("DELETE FROM app_settings WHERE setting_key='type_remarks'")
            # the template's Remark choices and automatic words (saved results are not changed)
            remarks, words = template_remarks(key)
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('remark_choices',?)", (json.dumps(remarks, ensure_ascii=False),))
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('auto_remark_words',?)", (json.dumps(words, ensure_ascii=False),))
        return note
    def display_names(self):
        return {r[0]: (r[1], r[2]) for r in self.c.execute('SELECT field_id,screen_name,report_name FROM display_names')}
    def hidden_fields(self):
        # Field IDs of the rows hidden with Edit Page (only rows that may be hidden).
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='hidden_fields'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.OperationalError): return frozenset()
        return frozenset(x for x in items if x in HIDEABLE) if isinstance(items, list) else frozenset()
    def field_styles(self):
        # {Field ID: (dropdown, scroll bar rows)} saved for the rows that differ from STYLE_DEFAULTS.
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='field_styles'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.OperationalError): return {}
        out = {}
        for field_id, value in (items.items() if isinstance(items, dict) else []):
            try: out[field_id] = clean_field_style(field_id, *value)
            except (ValueError, TypeError): pass
        return out
    def save_field_styles(self, styles, commit=True):
        # the full set of row styles; only those that differ from the defaults are stored
        clean = {f: clean_field_style(f, *v) for f, v in styles.items()}
        store = {f: list(v) for f, v in clean.items() if v != STYLE_DEFAULTS.get(f, (False, 0))}
        if store:
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('field_styles',?)", (json.dumps(store, sort_keys=True),))
        else: self.c.execute("DELETE FROM app_settings WHERE setting_key='field_styles'")
        if commit: self.c.commit()
        return {f: tuple(v) for f, v in store.items()}
    def hidden_buttons(self):
        # Page Setup: the buttons hidden in this database (only known keys).
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='hidden_buttons'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.OperationalError): return frozenset()
        return frozenset(x for x in items if x in PAGE_BUTTON_KEYS) if isinstance(items, list) else frozenset()
    def plain_titles(self):
        # Page Setup > Plain Titles: titles, notices and warnings in the theme's text color.
        try:
            return str(self.q("SELECT setting_value FROM app_settings WHERE setting_key='plain_titles'")[0][0]).strip() == '1'
        except (IndexError, sqlite3.OperationalError): return False
    def save_plain_titles(self, on):
        with self.c:
            if on:
                self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('plain_titles','1')")
            else: self.c.execute("DELETE FROM app_settings WHERE setting_key='plain_titles'")
        return bool(on)
    def save_hidden_buttons(self, hidden):
        hidden = sorted(x for x in hidden if x in PAGE_BUTTON_KEYS)
        with self.c:
            if hidden:
                self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('hidden_buttons',?)", (json.dumps(hidden),))
            else: self.c.execute("DELETE FROM app_settings WHERE setting_key='hidden_buttons'")
        return frozenset(hidden)
    def save_display_names(self, names, hidden=None):
        # Names equal to the default are stored as NULL, so later default changes still apply.
        # hidden: the full set of hidden rows, saved in the same transaction (None = unchanged).
        if hidden is not None:
            wrong = sorted(set(hidden) - HIDEABLE)
            if wrong: raise ValueError(f'{wrong[0]}: this row cannot be hidden.')
        clean = {}
        for field_id, (screen, report) in names.items():
            if field_id not in DISPLAY_DEFAULTS: raise ValueError(f'Unknown Field ID: {field_id}')
            default_screen, default_report = DISPLAY_DEFAULTS[field_id]
            values = []
            for value, default, what in ((screen, default_screen, 'name'), (report, default_report, 'report name')):
                value = ' '.join(str(value or '').split())
                if default is None: values.append(None); continue
                if not value: raise ValueError(f'{field_id}: the {what} cannot be blank.')
                if len(value) > DISPLAY_NAME_MAX:
                    raise ValueError(f'{field_id}: the {what} can be at most {DISPLAY_NAME_MAX} characters.')
                values.append(None if value == default else value)
            clean[field_id] = values
        tabs = {}
        for field_id in [f for f in DISPLAY_DEFAULTS if f.startswith('tab.')]:
            screen = (clean[field_id][0] if field_id in clean else None) or (NAMES.get(field_id, (None, None))[0]) or DISPLAY_DEFAULTS[field_id][0]
            if field_id in clean and clean[field_id][0] is None: screen = DISPLAY_DEFAULTS[field_id][0]
            key = screen.casefold()
            if key == 'settings':
                raise ValueError('"Settings" is used by the Settings tab; choose another tab name.')
            if key in tabs: raise ValueError(f'Two tabs cannot share the name "{screen}".')
            tabs[key] = field_id
        with self.c:
            for field_id, (screen, report) in clean.items():
                if screen is None and report is None:
                    self.c.execute('DELETE FROM display_names WHERE field_id=?', (field_id,))
                else:
                    self.c.execute('INSERT OR REPLACE INTO display_names(field_id,screen_name,report_name) VALUES(?,?,?)', (field_id, screen, report))
            if hidden is not None:
                self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('hidden_fields',?)", (json.dumps(sorted(hidden)),))
    def saved_lists(self):
        # {Field ID: [choices]} for edited lists.
        out = {}
        for field_id, value in self.c.execute('SELECT field_id,value FROM list_choices ORDER BY field_id,position'):
            out.setdefault(field_id, []).append(value)
        return out
    def save_lists(self, lists, ask=None):
        # Checks every list, then saves all in one transaction. A list equal to the built-in one is not stored.
        clean = {}
        for field_id, values in lists.items():
            if field_id not in ALL_LIST_FIELDS: raise ValueError(f'Unknown list: {field_id}')
            items = []; seen = set()
            for value in values:
                value = ' '.join(str(value or '').split())
                if not value: continue
                if len(value) > LIST_ITEM_MAX:
                    raise ValueError(f'{L(field_id)}: "{value[:30]}..." is longer than {LIST_ITEM_MAX} characters.')
                if value.casefold() in seen:
                    raise ValueError(f'{L(field_id)}: "{value}" is in the list twice.')
                if field_id in NUMBER_FIELDS:  # a number row's list holds numbers only
                    try: parse_number(value, L(field_id))
                    except ValueError:
                        raise ValueError(f'{L(field_id)}: "{value[:30]}" is not a number (this row saves numbers).') from None
                seen.add(value.casefold()); items.append(value)
            if not items and not empty_ok(field_id):
                raise ValueError(f'{L(field_id)}: the list needs at least one item (or click Restore Defaults).')
            if len(items) > LIST_MAX_ITEMS:
                raise ValueError(f'{L(field_id)}: a list can have at most {LIST_MAX_ITEMS} items.')
            clean[field_id] = None if items == list_defaults(field_id) else items
        with self.c:
            for field_id, items in clean.items():
                self.c.execute('DELETE FROM list_choices WHERE field_id=?', (field_id,))
                if items:
                    self.c.executemany('INSERT INTO list_choices(field_id,position,value) VALUES(?,?,?)', [(field_id, i, v) for i, v in enumerate(items)])
            if ask is not None:
                wrong = sorted(set(ask) - set(ASK_LISTS))
                if wrong: raise ValueError(f'Unknown list: {wrong[0]}')
                self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('ask_add_lists',?)", (json.dumps(sorted(ask)),))
        return clean
    def ask_add_lists(self):
        # Lists that ask "Add ... to the dropdown?" for a new value typed in Sample Entry. The
        # Test Type list by default (a database that saved its ticks keeps them).
        try:
            value = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='ask_add_lists'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.Error): return set(ASK_DEFAULT)
        return {x for x in value if x in ASK_LISTS} if isinstance(value, list) else set()
    def add_list_value(self, field_id, value):
        # Sample Entry: "Yes" to "Add ... to the dropdown?" adds the value at the end of that list.
        items = list_choices(field_id)
        if value.casefold() not in {x.casefold() for x in items}: self.save_lists({field_id: items + [value]})
    def add_network_user_rule(self):
        # The one-account-per-employee rule, once no employee is linked twice.
        try:
            with self.c:
                self.c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_network_users_employee ON network_users(employee_id) WHERE employee_id IS NOT NULL')
            return True
        except sqlite3.IntegrityError: return False
    def employee_rows(self):
        # Employee 2 before Employee 10
        return self.q("SELECT employee_id,employee_name,active FROM employees ORDER BY natural_key(employee_name),employee_id")
    def add_employee(self, name):
        # the new employee's number
        return self.x('INSERT INTO employees(employee_id,employee_name,active) VALUES((SELECT COALESCE(MAX(employee_id),0)+1 FROM employees),?,1)', (name,)).lastrowid
    def set_employee_active(self, employee_id, active):
        self.x("UPDATE employees SET active=? WHERE employee_id=?", (1 if active else 0, employee_id))
    def network_names(self, employee_id):
        return [r[0] for r in self.q('SELECT username FROM network_users WHERE employee_id=?', (int(employee_id),))]
    def delete_employee(self, employee_id):
        employee_id = int(employee_id)
        with self.c:
            record_count = self.c.execute('UPDATE records SET responsible_employee_id=NULL WHERE responsible_employee_id=?', (employee_id,)).rowcount
            task_count = self.c.execute('UPDATE tasks SET responsible_employee_id=NULL WHERE responsible_employee_id=?', (employee_id,)).rowcount
            self.c.execute('DELETE FROM task_additional_responsible WHERE employee_id=?', (employee_id,))
            self.c.execute('DELETE FROM employees WHERE employee_id=?', (employee_id,))
            # a new employee can get the same number, so the network account must not stay linked to it
            self.c.execute('UPDATE network_users SET employee_id=NULL WHERE employee_id=?', (employee_id,))
        return record_count, task_count

    def subcategory_values(self):
        return [r[0] for r in self.q("SELECT subcategory_name FROM subcategories ORDER BY subcategory_name COLLATE NOCASE")]
    def add_subcategory(self, name):
        self.x("INSERT OR IGNORE INTO subcategories(subcategory_name,is_custom) VALUES(?,1)", (name.strip(),))
    def rename_subcategory(self, old_name, new_name):
        old_name = old_name.strip(); new_name = new_name.strip()
        if not new_name: raise ValueError(f'{L("record.subcategory")} Name is required.')
        if old_name.casefold() == new_name.casefold(): return
        if self.q("SELECT 1 FROM subcategories WHERE subcategory_name=? COLLATE NOCASE", (new_name,)):
            raise ValueError(f'{L("record.subcategory")} Name already exists.')
        self.x("UPDATE subcategories SET subcategory_name=? WHERE subcategory_name=? COLLATE NOCASE", (new_name, old_name))
    def delete_subcategory(self, name):
        self.x("DELETE FROM subcategories WHERE subcategory_name=? COLLATE NOCASE", (name.strip(),))
    def next_record_number(self):
        rows = self.q("SELECT record_number FROM records ORDER BY rowid DESC LIMIT 200")
        latest = next((re.fullmatch(r'(.*?)(\d+)', str(r[0] or '')) for r in rows if re.fullmatch(r'(.*?)(\d+)', str(r[0] or ''))), None)
        if not latest: return ''
        prefix, width = latest.group(1), len(latest.group(2)); highest = -1
        # SQLite finds the highest plain number after the prefix (case-sensitive) instead of
        # Python reading every record. Unusual endings (over 18 digits, other digit characters) are still read
        # here, so the result is exactly the same.
        start = len(prefix) + 1
        rest = f"substr(record_number,{start})"
        same_prefix = f"substr(record_number,1,{len(prefix)})=? AND length(record_number)>{len(prefix)}"
        row = self.c.execute(f"SELECT MAX(CAST({rest} AS INTEGER)) FROM records WHERE {same_prefix} AND length({rest})<=18 AND {rest} NOT GLOB '*[^0-9]*'", (prefix,)).fetchone()
        if row and row[0] is not None: highest = int(row[0])
        for row in self.q(f"SELECT record_number FROM records WHERE {same_prefix} AND (length({rest})>18 OR {rest} GLOB '*[^0-9]*')", (prefix,)):
            match = re.fullmatch(re.escape(prefix) + r'(\d+)', str(row[0] or ''))
            if match: highest = max(highest, int(match.group(1)))
        return prefix + str(highest + 1).zfill(width) if highest >= 0 else ''
    def detail_layout(self):
        # (rows per record, columns) of the Results grid.
        def setting(key, default, top):
            row = self.c.execute('SELECT setting_value FROM app_settings WHERE setting_key=?', (key,)).fetchone()
            try: return max(1, min(top, int(row[0]))) if row else default
            except (TypeError, ValueError): return default
        return setting('result_row_count', DETAIL_ROWS, DETAIL_ROWS_MAX), setting('result_column_count', DETAIL_COLUMNS, DETAIL_COLUMNS_MAX)
    def check_detail_layout(self, rows, cols):
        # Refuses a layout that would hide results already entered.
        if not 1 <= rows <= DETAIL_ROWS_MAX:
            raise ValueError(f'Rows per record must be between 1 and {DETAIL_ROWS_MAX}.')
        if not 1 <= cols <= DETAIL_COLUMNS_MAX:
            raise ValueError(f'Columns must be between 1 and {DETAIL_COLUMNS_MAX}.')
        found = self.q("SELECT COUNT(DISTINCT record_number),MIN(record_number),MAX(row_no) FROM record_details WHERE row_no>?", (rows,))[0]
        if found[0]:
            raise ValueError(f'Rows {rows+1}-{found[2]} can\'t be removed: {found[0]} record{"s" if found[0]!=1 else ""} {"have" if found[0]!=1 else "has"} {L("tab.details")} there ({found[1]}{" and others" if found[0]>1 else ""}). Clear those {L("tab.details")} first.')
        for n in range(DETAIL_COLUMNS_MAX, cols, -1):
            used = self.q(f"SELECT COUNT(DISTINCT record_number),MIN(record_number) FROM record_details WHERE COALESCE(col{n},'')<>''")[0]
            if used[0]:
                raise ValueError(f'Column {n} ({L(f"details.col{n}")}) can\'t be removed: {used[0]} record{"s" if used[0]!=1 else ""} {"have" if used[0]!=1 else "has"} {L("tab.details")} in it ({used[1]}{" and others" if used[0]>1 else ""}). Clear those {L("tab.details")} first.')
    def set_detail_layout(self, rows, cols):
        self.check_detail_layout(rows, cols)
        with self.c:
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('result_row_count',?)", (str(rows),))
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('result_column_count',?)", (str(cols),))
    def detail_column_choice(self, kind):
        # the Results columns Paste From Spreadsheet fills (kind 'paste') or Clear Results empties
        # ('clear'), set in Results > Edit Page; sorted, only columns that exist. Default: the Result column.
        # kind 'copy': the columns Copy Results copies; default the Result column too;
        # '*' = every column (also columns added later)
        row = self.c.execute('SELECT setting_value FROM app_settings WHERE setting_key=?', (f'details_{kind}_columns',)).fetchone()
        cols = self.detail_layout()[1]
        if kind == 'copy' and row and str(row[0]).strip() == '*': return list(range(1, cols + 1))
        try:
            chosen = sorted({int(x) for x in str(row[0]).split(',') if x.strip()}) if row else [RESULT_COLUMN]
        except ValueError: chosen = [RESULT_COLUMN]
        return [c for c in chosen if 1 <= c <= cols]
    def set_detail_column_choice(self, kind, columns):
        if kind not in ('paste', 'clear', 'copy'): raise ValueError(kind)
        if columns is None:  # back to the default
            with self.c:
                self.c.execute('DELETE FROM app_settings WHERE setting_key=?', (f'details_{kind}_columns',))
            return
        if columns == '*':  # every column, also columns added later
            with self.c:
                self.c.execute('INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES(?,?)', (f'details_{kind}_columns', '*'))
            return
        columns = sorted({int(c) for c in columns if 1 <= int(c) <= DETAIL_COLUMNS_MAX})
        with self.c:
            self.c.execute('INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES(?,?)', (f'details_{kind}_columns', ','.join(map(str, columns))))
    def detail_rows(self, record_number):
        # {row_no: [col1..col8]} for rows with any text.
        cols = ','.join(f'col{i}' for i in range(1, DETAIL_COLUMNS_MAX + 1))
        return {int(r[0]): [v or '' for v in tuple(r)[1:]] for r in self.q(f'SELECT row_no,{cols} FROM record_details WHERE record_number=? ORDER BY row_no', (record_number,))}
    def save_detail_cells(self, record_number, cells):
        # {(row, column): text}; fully blank rows are removed. One transaction.
        if not cells: return
        current = self.detail_rows(record_number); rows, cols = self.detail_layout()
        names = ','.join(f'col{i}' for i in range(1, DETAIL_COLUMNS_MAX + 1))
        marks = ','.join('?' * DETAIL_COLUMNS_MAX)
        with self.c:
            for row_no in sorted({r for r, c in cells}):
                if not 1 <= row_no <= rows: continue
                values = list(current.get(row_no, [''] * DETAIL_COLUMNS_MAX))
                for (r, c), text in cells.items():
                    if r == row_no and 1 <= c <= cols:
                        values[c-1] = str(text if text is not None else '').strip()
                if any(values):
                    self.c.execute(f'INSERT OR REPLACE INTO record_details(record_number,row_no,{names}) VALUES(?,?,{marks})', (record_number, row_no, *values))
                else:
                    self.c.execute('DELETE FROM record_details WHERE record_number=? AND row_no=?', (record_number, row_no))
    # ---- report: text after the results (per record), the logo, saved texts ----
    def report_text(self, record_number):
        row = self.q('SELECT report_text FROM records WHERE record_number=?', (record_number,))
        return (row[0][0] or '') if row else ''
    def report_style(self, record_number):
        # the formatting of the text after the results (clean_report_style), or None
        try:
            row = self.q('SELECT report_text,report_style FROM records WHERE record_number=?', (record_number,))
        except sqlite3.OperationalError: return None
        if not row or not row[0][1]: return None
        try: return clean_report_style(json.loads(row[0][1]), len(row[0][0] or ''))
        except (ValueError, TypeError): return None
    def save_report_text(self, record_number, text, style=None):
        text = (text or '').strip('\n'); style = clean_report_style(style, len(text)) if text else None
        self.x('UPDATE records SET report_text=?,report_style=? WHERE record_number=?', (text or None, json.dumps(style) if style else None, record_number))
    def report_logo(self):
        try: row = self.q("SELECT data FROM report_assets WHERE asset_name='logo'")
        except sqlite3.OperationalError: return None
        return bytes(row[0][0]) if row else None
    def save_report_logo(self, png):
        if png:
            self.x("INSERT OR REPLACE INTO report_assets(asset_name,data,updated_at) VALUES('logo',?,?)", (sqlite3.Binary(png), datetime.now().isoformat(timespec='seconds')))
        else: self.x("DELETE FROM report_assets WHERE asset_name='logo'")
    def report_letterhead(self):
        # {'title', 'subtitle', 'contact'}: the heading at the top of every report (the placeholders until
        # changed in Results > Edit Report)
        try:
            value = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='report_letterhead'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.Error): value = {}
        value = value if isinstance(value, dict) else {}
        return {k: (clean_heading(k, value[k])[:REPORT_CONTACT_MAX if k == 'contact' else REPORT_HEADING_MAX] if isinstance(value.get(k), str) else d) for k, d in REPORT_HEADING_DEFAULTS.items()}
    def save_report_letterhead(self, values):
        clean = {}
        for k in REPORT_HEADING_DEFAULTS:
            text = clean_heading(k, values.get(k))
            most = REPORT_CONTACT_MAX if k == 'contact' else REPORT_HEADING_MAX
            if len(text) > most:
                raise ValueError(f'{REPORT_HEADING_LABELS[k]} can be at most {most} characters.')
            if text.count('\n') >= REPORT_CONTACT_LINES:
                raise ValueError(f'{REPORT_HEADING_LABELS[k]} can be at most {REPORT_CONTACT_LINES} lines.')
            clean[k] = text
        self.x("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('report_letterhead',?)", (json.dumps(clean, ensure_ascii=False),))
        return clean
    def report_templates(self, test_type=''):
        # [(title, text)] of the text templates for All Test Types (test_type ''), or of one Test Type
        if test_type:
            return [(name, text) for name, text, _ in self._type_templates().get(_type_key(test_type), ('', []))[1]]
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='report_text_templates'")[0][0])
        except (IndexError, ValueError, TypeError): return []
        try:
            return [(str(a), str(b)) for a, b in items if str(a).strip()][:REPORT_TEMPLATES_MAX] if isinstance(items, list) else []
        except (ValueError, TypeError): return []
    def report_template_styles(self, test_type=''):
        # {template name: formatting} of the texts in report_templates
        if test_type:
            return {name: style for name, text, style in self._type_templates().get(_type_key(test_type), ('', []))[1] if style}
        try:
            value = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='report_template_styles'")[0][0])
        except (IndexError, ValueError, TypeError): return {}
        texts = dict(self.report_templates())
        if not isinstance(value, dict): return {}
        out = {k: clean_report_style(v, len(texts[k])) for k, v in value.items() if k in texts}
        return {k: v for k, v in out.items() if v}
    def _type_templates(self):
        # {Test Type key: (Test Type, [(title, text, formatting)])}: the text templates of each Test Type,
        # in app_settings report_type_templates
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='report_type_templates'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.Error): return {}
        out = {}
        for item in items if isinstance(items, list) else []:
            try:
                test_type, name, text = (' '.join(str(item['type']).split()), str(item['name']).strip(), str(item['text']))
                if not test_type or not name: continue
                entry = out.setdefault(_type_key(test_type), (test_type, []))
                if len(entry[1]) < REPORT_TEMPLATES_MAX and name.casefold() not in {x[0].casefold() for x in entry[1]}:
                    entry[1].append((name, text, clean_report_style(item.get('style'), len(text)) if item.get('style') else None))
            except (KeyError, TypeError, AttributeError): continue
        return out
    def report_template_types(self):
        # the Test Types that have text templates of their own
        return [v[0] for v in self._type_templates().values() if v[1]]
    def save_report_templates(self, items, styles=None, test_type=''):
        items = [(name, text) for name, text in items][:REPORT_TEMPLATES_MAX]
        if test_type:
            # the text templates of one Test Type (the other Test Types' are kept)
            test_type = ' '.join(str(test_type).split()); old = self._type_templates()
            key = _type_key(test_type)
            old_styles = {name: style for name, _, style in old.get(key, ('', []))[1]} if styles is None else (styles or {})
            old[key] = (test_type, [(name, text, old_styles.get(name)) for name, text in items])
            data = [{'type': t, 'name': name, 'text': text, **({'style': style} if style else {})} for t, rows in old.values() for name, text, style in rows]
            with self.c:
                if data:
                    self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('report_type_templates',?)", (json.dumps(data, ensure_ascii=False),))
                else: self.c.execute("DELETE FROM app_settings WHERE setting_key='report_type_templates'")
            return
        data = json.dumps([[name, text] for name, text in items])
        with self.c:
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('report_text_templates',?)", (data,))
            if styles is not None:
                texts = dict(items)
                keep = {k: clean_report_style(v, len(texts[k])) for k, v in styles.items() if k in texts}
                self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('report_template_styles',?)", (json.dumps({k: v for k, v in keep.items() if v}),))
    # ---- Tests list, Remark choices, automatic Remarks ----
    def test_list(self):
        # [(analyte, test_type, category, units, reference_range, critical_range)] in list order.
        try:
            rows = self.q("SELECT test_name,test_type,category,units,reference_range,critical_range FROM test_list ORDER BY position,test_id")
        except sqlite3.OperationalError: return []
        return [tuple(str(v or '') for v in r) for r in rows]
    def auto_remark_words(self):
        # {'low', 'normal', 'high'} -> the Remark written (from the Remark choices; '' = leave empty).
        try:
            value = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='auto_remark_words'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.Error): value = None
        if not isinstance(value, dict): return dict(AUTO_WORD_DEFAULTS)
        # words saved without 'abnormal': Abnormal (when it is still a Remark choice)
        if 'abnormal' not in value:
            value = dict(value, abnormal='Abnormal' if 'abnormal' in {x.casefold() for x in self.remark_choices()} else '')
        return {k: clean_text(value.get(k, ''), LIST_ITEM_MAX) for k in AUTO_WORD_KEYS}
    def remark_choices(self):
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='remark_choices'")[0][0])
        except (IndexError, ValueError, TypeError): return list(REMARK_DEFAULTS)
        items = [clean_text(x, LIST_ITEM_MAX) for x in items] if isinstance(items, list) else []
        return [x for x in items if x][:REMARK_CHOICES_MAX] or list(REMARK_DEFAULTS)
    def type_remark_setups(self):
        # {Test Type key: {'name', 'choices', 'auto', 'words'}} for the Test Types with their own Remark
        # choices (app_settings type_remarks); damaged entries are skipped
        try:
            items = json.loads(self.q("SELECT setting_value FROM app_settings WHERE setting_key='type_remarks'")[0][0])
        except (IndexError, ValueError, TypeError, sqlite3.Error): return {}
        out = {}
        for item in items if isinstance(items, list) else []:
            try:
                name = ' '.join(str(item['name']).split())
                choices = [clean_text(x, LIST_ITEM_MAX) for x in item['choices']]
                choices = [x for x in choices if x][:REMARK_CHOICES_MAX]
                words = {k: clean_text(item.get('words', {}).get(k, ''), LIST_ITEM_MAX) for k in AUTO_WORD_KEYS}
                if name and choices:
                    out[_type_key(name)] = {'name': name, 'choices': choices, 'auto': bool(item.get('auto')), 'words': words}
            except (KeyError, TypeError, AttributeError): continue
        return out
    def auto_remarks(self):
        try: row = self.q("SELECT setting_value FROM app_settings WHERE setting_key='auto_remarks'")
        except sqlite3.OperationalError: return False
        return bool(row) and row[0][0] == '1'
    def check_test_list(self, tests):
        # rows of 5 or 6 (with the Critical Range); returned with 6
        clean = []; seen = set()
        for row in tests:
            name, test_type, category, units, reference_range, critical_range = (' '.join(str(v or '').split()) for v in (tuple(row) + ('',))[:6])
            if not name: raise ValueError(f'Every row needs an {L("details.col1")}.')
            if len(name) > TEST_NAME_MAX:
                raise ValueError(f'"{name[:30]}...": an {L("details.col1")} can be at most {TEST_NAME_MAX} characters.')
            if len(category) > LIST_ITEM_MAX or len(test_type) > 120:
                raise ValueError(f'{name}: the {L("record.record_type")} or {L("record.category")} is too long.')
            if len(units) > TEST_TEXT_MAX or len(reference_range) > TEST_TEXT_MAX or len(critical_range) > TEST_TEXT_MAX:
                raise ValueError(f'{name}: units and reference ranges can be at most {TEST_TEXT_MAX} characters.')
            problem = critical_problem(reference_range, critical_range)
            if problem:
                raise ValueError(f'{name}: the Critical Range "{critical_range}" cannot be used: {problem}.')
            key = (name.casefold(), test_type.casefold(), category.casefold())
            if key in seen:
                raise ValueError(f'"{name}" ({test_type or "any " + L("record.record_type")}, {category or "all " + L("record.category")}) is in the list twice.')
            seen.add(key); clean.append((name, test_type, category, units, reference_range, critical_range))
        if len(clean) > TEST_LIST_MAX:
            raise ValueError(f'The {L("details.col1")} list can have at most {TEST_LIST_MAX:,} rows.')
        return clean
    @staticmethod
    def check_remark_setup(remarks, words, where=''):
        # one set of Remark choices and words, checked; returns (choices, words). where: 'for CBC' ...
        items = []; seen = set(); at = f' {where}' if where else ''
        for value in remarks:
            value = ' '.join(str(value or '').split())
            if not value: continue
            if len(value) > LIST_ITEM_MAX:
                raise ValueError(f'A {L("details.col5")} choice{at} can be at most {LIST_ITEM_MAX} characters.')
            if value.casefold() in seen:
                raise ValueError(f'"{value}" is in the {L("details.col5")} choices{at} twice.')
            seen.add(value.casefold()); items.append(value)
        if not items:
            raise ValueError(f'The {L("details.col5")} choices{at} need at least one item (or click Restore Defaults).')
        if len(items) > REMARK_CHOICES_MAX:
            raise ValueError(f'The {L("details.col5")} choices{at} can have at most {REMARK_CHOICES_MAX} items.')
        words = {k: ' '.join(str(words.get(k, '') or '').split()) for k in AUTO_WORD_KEYS}
        for k, word in words.items():
            if word and word.casefold() not in seen:
                raise ValueError(f'"{word}" is not one of the {L("details.col5")} choices{at} any more: choose another word for {AUTO_WORD_LABELS[k]}.')
        return items, words
    def save_test_settings(self, tests, remarks, auto, words=None, type_setups=None):
        # Analyte list, Remark choices, automatic Remarks and the words for below / within / above the
        # range, checked first and saved together. type_setups: {Test Type: (choices, auto, words)} for
        # the Test Types with their own (None: kept as saved).
        tests = self.check_test_list(tests)
        if words is None:
            # not chosen here: the saved words, empty where the word is no longer a choice
            seen = {' '.join(str(x or '').split()).casefold() for x in remarks}
            words = {k: (w if w.casefold() in seen else '') for k, w in self.auto_remark_words().items()}
        items, words = self.check_remark_setup(remarks, words)
        own = None
        if type_setups is not None:
            own = []; keys = set()
            for name, (choices, type_auto, type_words) in type_setups.items():
                name = ' '.join(str(name or '').split())
                if not name or _type_key(name) in keys: continue
                keys.add(_type_key(name))
                choices, type_words = self.check_remark_setup(choices, type_words, f'for {name}')
                own.append({'name': name, 'choices': choices, 'auto': bool(type_auto), 'words': type_words})
        with self.c:
            if own is not None:
                if own:
                    self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('type_remarks',?)", (json.dumps(own, ensure_ascii=False),))
                else: self.c.execute("DELETE FROM app_settings WHERE setting_key='type_remarks'")
            self.c.execute('DELETE FROM test_list')
            self.c.executemany('INSERT INTO test_list(test_name,test_type,category,units,reference_range,critical_range,position) VALUES(?,?,?,?,?,?,?)', [(*t, i) for i, t in enumerate(tests)])
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('remark_choices',?)", (json.dumps(items, ensure_ascii=False),))
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('auto_remarks',?)", ('1' if auto else '0',))
            self.c.execute("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('auto_remark_words',?)", (json.dumps(words, ensure_ascii=False),))
        return tests, items
    def test_type_use(self, test_type):
        # how many Analyte rows (plus 1 for its own Remark choices or text templates) use a Test Type
        try:
            rows = self.q('SELECT COUNT(*) FROM test_list WHERE test_type=? COLLATE NOCASE', (test_type,))[0][0]
        except sqlite3.Error: rows = 0
        key = _type_key(test_type)
        return rows + (1 if key in self.type_remark_setups() or key in self._type_templates() else 0)
    def rename_test_type(self, old, new):
        # Edit Lists renamed a Test Type: its Analyte rows, own Remark choices and text templates follow (saved
        # records keep the old name). Refused when an Analyte is already listed for the new name (same species).
        old_key, new = _type_key(old), ' '.join(str(new).split())
        rows = [r for r in self.q('SELECT test_id,test_name,category,test_type FROM test_list') if _type_key(r[3]) == old_key]
        taken = {(str(r[1]).casefold(), str(r[2]).casefold()) for r in self.q('SELECT test_id,test_name,category,test_type FROM test_list') if _type_key(r[3]) == _type_key(new)}
        clash = [r[1] for r in rows if (str(r[1]).casefold(), str(r[2]).casefold()) in taken]
        if clash: raise ValueError(f'{clash[0]} is already listed for {new}.')
        def load(key):
            try:
                value = json.loads(self.q('SELECT setting_value FROM app_settings WHERE setting_key=?', (key,))[0][0])
            except (IndexError, ValueError, TypeError): return None
            return value if isinstance(value, list) else None
        remarks, templates = load('type_remarks'), load('report_type_templates')
        with self.c:
            self.c.executemany('UPDATE test_list SET test_type=? WHERE test_id=?', [(new, r[0]) for r in rows])
            for key, items, field in (('type_remarks', remarks, 'name'), ('report_type_templates', templates, 'type')):
                if not items: continue
                for item in items:
                    if isinstance(item, dict) and _type_key(item.get(field)) == old_key: item[field] = new
                self.c.execute('INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES(?,?)', (key, json.dumps(items, ensure_ascii=False)))
        return len(rows)
    def listed_record_types(self):
        # only the Test Type list (Edit Lists): what can be chosen for a sample or an Analyte
        return list(list_choices('record.record_type'))
    def record_types(self):
        # The Test Type list (Edit Lists), then Test Types used on records that are not on it.
        listed = list_choices('record.record_type'); known = {x.casefold() for x in listed}
        used = [r[0] for r in self.q("SELECT record_type FROM records WHERE COALESCE(record_type,'')<>'' UNION SELECT test_type FROM record_extra_types ORDER BY 1 COLLATE NOCASE")]
        return listed + [x for x in used if x.casefold() not in known]
    def save_record_edit(self, old_number, new_number, data, test_types=None):
        # Number change and field changes are saved together or not at all. test_types: the sample's Test Types
        # when they changed (None: kept).
        with self.c:
            self.rename_record(old_number, new_number, commit=False)
            k = list(data)
            self.c.execute('UPDATE records SET ' + ','.join(x + '=?' for x in k) + ' WHERE record_number=?', [data[x] for x in k] + [(new_number or '').strip()])
            if test_types is not None: set_record_test_types(self, (new_number or '').strip(), test_types)
    def rename_record(self, old_number, new_number, commit=True):
        old_number = (old_number or '').strip(); new_number = (new_number or '').strip()
        if not new_number: raise ValueError(f"{L('record.record_number')} is required.")
        if old_number == new_number: return
        if self.q('SELECT 1 FROM records WHERE record_number=?', (new_number,)):
            raise ValueError(f"That {L('record.record_number')} already exists.")
        check_record_number(self, new_number, old_number)
        columns = [r[1] for r in self.q('PRAGMA table_info(records)') if r[1] != 'record_number']
        names = ','.join(columns)
        def apply():
            row = self.c.execute('SELECT rowid FROM records WHERE record_number=?', (old_number,)).fetchone()
            self.c.execute(f'INSERT INTO records(record_number,{names}) SELECT ?,{names} FROM records WHERE record_number=?', (new_number, old_number))
            self.c.execute('UPDATE record_details SET record_number=? WHERE record_number=?', (new_number, old_number))
            self.c.execute('UPDATE tasks SET record_number=? WHERE record_number=?', (new_number, old_number))
            self.c.execute('UPDATE record_extra_types SET record_number=? WHERE record_number=?', (new_number, old_number))
            self.c.execute('DELETE FROM records WHERE record_number=?', (old_number,))
            # the renamed sample keeps its place in the order entered (Sort Order "Newest Entered")
            if row: self.c.execute('UPDATE records SET rowid=? WHERE record_number=?', (row[0], new_number))
        if not commit: return apply()
        with self.c: apply()
    def employee_choices(self, include_ids=()):
        # Active employees, plus archived ones already on this task.
        ids = sorted({int(x) for x in include_ids if x not in (None, '')})
        extra = (' OR employee_id IN (' + ','.join('?' * len(ids)) + ')') if ids else ''
        return self.q("SELECT employee_id,employee_name,active FROM employees WHERE active=1" + extra + " ORDER BY natural_key(employee_name),employee_id", tuple(ids))
    def task_rows(self, record_number=None, task_id=None, status='open'):
        # status 'open' (by due date, undated last), 'done' (newest first) or 'all'.
        sql = """SELECT t.task_id,t.record_number,t.description,t.due_date,t.created_at,t.responsible_employee_id,t.completed_at,e.employee_name responsible_name,
  COALESCE((SELECT group_concat(e2.employee_name, ', ') FROM task_additional_responsible ar JOIN employees e2 ON e2.employee_id=ar.employee_id WHERE ar.task_id=t.task_id),'') additional_names
  FROM tasks t LEFT JOIN employees e ON e.employee_id=t.responsible_employee_id"""
        if task_id is not None: return self.q(sql + ' WHERE t.task_id=?', (int(task_id),))
        where = []; params = []
        if record_number is not None: where.append('t.record_number=?'); params.append(record_number)
        if status == 'open': where.append('t.completed_at IS NULL')
        elif status == 'done': where.append('t.completed_at IS NOT NULL')
        rows = self.q(sql + ((' WHERE ' + ' AND '.join(where)) if where else '') + ' ORDER BY datetime(t.created_at),t.task_id', tuple(params))
        if status == 'done': return sorted(rows, key=lambda r: str(r['completed_at'] or ''), reverse=True)
        return sorted(rows, key=task_sort_key)
    def complete_task(self, task_id):
        self.x('UPDATE tasks SET completed_at=? WHERE task_id=?', (datetime.now().isoformat(timespec='seconds'), int(task_id)))
    def reopen_task(self, task_id):
        self.x('UPDATE tasks SET completed_at=NULL WHERE task_id=?', (int(task_id),))
    def task_row(self, task_id):
        rows = self.task_rows(task_id=task_id); return rows[0] if rows else None
    def task_additional_ids(self, task_id):
        return [int(r[0]) for r in self.q('SELECT employee_id FROM task_additional_responsible WHERE task_id=? ORDER BY employee_id', (int(task_id),))]
    def save_task_responsibility(self, task_id, responsible_id, additional_ids):
        responsible_id = int(responsible_id) if responsible_id not in (None, '') else None
        additional = {int(x) for x in additional_ids if x not in (None, '')}
        if responsible_id in additional: additional.remove(responsible_id)
        self.c.execute('UPDATE tasks SET responsible_employee_id=? WHERE task_id=?', (responsible_id, int(task_id)))
        self.c.execute('DELETE FROM task_additional_responsible WHERE task_id=?', (int(task_id),))
        self.c.executemany('INSERT INTO task_additional_responsible(task_id,employee_id) VALUES(?,?)', [(int(task_id), x) for x in sorted(additional)])
    def add_task(self, description, due_date=None, record_number=None, responsible_id=None, additional_ids=()):
        description = str(description or '').strip(); due_date = str(due_date or '').strip() or None
        if not description: raise ValueError('Task description is required.')
        due_date = normalize_due_date(due_date)
        with self.c:
            cur = self.c.execute('INSERT INTO tasks(record_number,description,due_date,created_at,responsible_employee_id) VALUES(?,?,?,?,?)', (record_number, description, due_date, datetime.now().isoformat(timespec='seconds'), int(responsible_id) if responsible_id else None))
            self.save_task_responsibility(cur.lastrowid, responsible_id, additional_ids)
        return cur.lastrowid
    def update_task(self, task_id, description, due_date=None, responsible_id=None, additional_ids=()):
        description = str(description or '').strip(); due_date = str(due_date or '').strip() or None
        if not description: raise ValueError('Task description is required.')
        due_date = normalize_due_date(due_date)
        with self.c:
            self.c.execute('UPDATE tasks SET description=?,due_date=? WHERE task_id=?', (description, due_date, int(task_id)))
            self.save_task_responsibility(task_id, responsible_id, additional_ids)
    def delete_task(self, task_id): self.x('DELETE FROM tasks WHERE task_id=?', (int(task_id),))
    def checkpoint(self):
        try: self.c.execute('PRAGMA wal_checkpoint(TRUNCATE)')
        except Exception: pass
    def begin_write(self):
        # Take the write lock before the conflict check, so no network save can slip in between.
        if not self.c.in_transaction: self.c.execute('BEGIN IMMEDIATE')
    def release(self):
        if self.c.in_transaction: self.c.rollback()
    def q(self, s, p=()): return self.c.execute(s, p).fetchall()
    def x(self, s, p=()):
        # a refused statement (a blank required name, a busy database) must not leave its transaction open: that
        # would keep the database locked for network saves until the next save here
        started = not self.c.in_transaction
        try: r = self.c.execute(s, p); self.c.commit(); return r
        except sqlite3.Error:
            if started and self.c.in_transaction: self.c.rollback()
            raise
    def insert(self, t, d):
        k = list(d)
        return self.x(f"INSERT INTO {t}({','.join(k)}) VALUES({','.join('?' for _ in k)})", [d[x] for x in k]).lastrowid
    def update(self, t, pk, pv, d):
        k = list(d)
        return self.x(f"UPDATE {t} SET " + ','.join(x + '=?' for x in k) + f' WHERE {pk}=?', [d[x] for x in k] + [pv]).rowcount

class ReadOnlyDB(DB):
    # Same queries as DB on a read-only connection (network pages, one per request).
    def __init__(self, path=DBFILE):
        self.path = Path(path); self.is_new_database = False
        self.c = sqlite3.connect(self.path.resolve().as_uri() + '?mode=ro', uri=True, timeout=5)
        self.c.row_factory = sqlite3.Row
        self.c.execute('PRAGMA query_only=ON'); self.c.execute('PRAGMA busy_timeout=5000')
        self.c.create_function('us_date', 1, sql_us_date, deterministic=True)
        self.c.create_function('natural_key', 1, natural_key, deterministic=True)
    def x(self, *args, **kwargs):
        raise PermissionError('This connection is read only (pages that only show information).')
    def close(self):
        try: self.c.close()
        except Exception: pass
class NetworkWriteDB(DB):
    # Commercial: short connection for one network edit; waits up to 10 s for the program.
    def __init__(self, path=DBFILE):
        self.path = Path(path); self.is_new_database = False
        self.c = sqlite3.connect(str(self.path), timeout=10); self.c.row_factory = sqlite3.Row
        self.c.execute('PRAGMA foreign_keys=ON'); self.c.execute('PRAGMA busy_timeout=10000')
        self.c.create_function('us_date', 1, sql_us_date, deterministic=True)
        self.c.create_function('natural_key', 1, natural_key, deterministic=True)
    def close(self):
        try: self.c.close()
        except Exception: pass

# ---- Change history and edit conflicts ----
# Every change is logged (who, device, old/new values). A save is refused if the record changed since
# the form opened (record_version fingerprint), instead of overwriting someone else's edit.
HOST_USER = 'Host computer'
RECORD_KEYS = {'records': 'record_number', 'organizations': 'organization_id', 'contacts': 'contact_id', 'tasks': 'task_id'}
# record fingerprints are BLAKE2b with this program's own personalization, so they never equal a
# fingerprint other software makes from the same data.
FINGERPRINT_PERSON = bytes.fromhex('61f5f1410ee19faad38bb89f6895ef7f')
def record_version(db, kind, key):
    # Short fingerprint of a record's contents ('details' = all its result rows).
    if kind == 'details':
        data = [list(r) for r in db.q('SELECT row_no,col1,col2,col3,col4,col5,col6,col7,col8 FROM record_details WHERE record_number=? ORDER BY row_no', (key,))]
    else:
        rows = db.q(f'SELECT * FROM {kind} WHERE {RECORD_KEYS[kind]}=?', (key,))
        data = dict(rows[0]) if rows else None
        if kind == 'tasks' and data:
            data['additional'] = [r[0] for r in db.q('SELECT employee_id FROM task_additional_responsible WHERE task_id=? ORDER BY employee_id', (key,))]
        if kind == 'records' and data:
            # a sample's other Test Types count too (left out when it has none, so its fingerprint stays
            # the same)
            try:
                more = [r[0] for r in db.q('SELECT test_type FROM record_extra_types WHERE record_number=? ORDER BY position', (key,))]
            except sqlite3.OperationalError: more = []
            if more: data['more_test_types'] = more
    return hashlib.blake2b(json.dumps(data, sort_keys=True, default=str).encode('utf-8'), digest_size=12, person=FINGERPRINT_PERSON).hexdigest()
def log_change(db, user, device, kind, key, action, details, commit=True):
    # Never raises: the save itself has already happened.
    started = not db.c.in_transaction
    try:
        db.c.execute('INSERT INTO change_log(changed_at,user_name,device,item_type,item_key,action,details) VALUES(?,?,?,?,?,?,?)',
            (datetime.now().isoformat(timespec='seconds'), str(user), device, kind, str(key), action, json.dumps(details, default=str, ensure_ascii=False)))
        if commit: db.c.commit()
    except Exception:
        LOG.exception('Change history could not be written')
        # no open transaction is left behind
        if started and db.c.in_transaction:
            db.c.rollback()
def delete_task_logged(db, task_id):
    # a task deleted in the program is in Change History too
    old = db.task_row(task_id); db.delete_task(task_id)
    if old:
        log_change(db, HOST_USER, None, 'tasks', task_id, 'delete', {k: old[k] or '' for k in ('description', 'due_date', 'record_number')})
def changed_fields(old, new):
    # {field: [old, new]} for changed fields (compared trimmed).
    norm = lambda v: '' if v is None else str(v).strip()
    return {k: [old.get(k), v] for k, v in new.items() if norm(old.get(k)) != norm(v)}
def opened_now(): return datetime.now().isoformat(timespec='seconds')
def last_change(db, kind, key, since=None, action=None):
    # Latest change made after "since" (same-second changes are not counted).
    rows = db.q('SELECT changed_at,user_name,device FROM change_log WHERE item_type=? AND item_key=? AND changed_at>? AND (? IS NULL OR action=?) ORDER BY change_id DESC LIMIT 1', (kind, str(key), str(since or ''), action, action))
    return rows[0] if rows else None
def conflict_message(db, kind, key, since=None):
    # Names who changed it only when that change came after the form opened; otherwise does not guess.
    # the renamable names (Clinic, Supplier ...)
    noun = {'records': record_noun().lower(), 'details': L('tab.details'), 'organizations': L('tab.organization').lower(), 'contacts': L('tab.contact').lower(), 'tasks': 'task'} [kind]
    change = last_change(db, kind, key, since); who = ''
    if change:
        try: when = date_time_text(datetime.fromisoformat(change['changed_at']))
        except ValueError: when = change['changed_at']
        who = f" by {change['user_name']}" + (f" ({change['device']})" if change['device'] and change['user_name'] != HOST_USER else '') + f' on {when}'
    subject = f'These {noun} were' if kind == 'details' else f'This {noun} was'  # shorter
    return f'{subject} changed{who} after you opened it, your changes were not saved. Reopen it and make them again.'
RECORD_TEXT_FIELDS = ('subject_name', 'field_04', 'field_05', 'field_06', 'field_07', 'field_08', 'notes')
def _norm(value): return '' if value is None else str(value).replace('\r\n', '\n').strip()
def record_display(row):
    # Text a network form shows for each stored field.
    if row is None: return {}
    r = dict(row); v = {k: _norm(r.get(k)) for k in r}
    for k in ('completed_date', 'received_date'): v[k] = display_date(r.get(k)) if r.get(k) else ''
    for k in ('field_02', 'field_03'):
        if isinstance(r.get(k), float): v[k] = number_text(r[k])
    v['responsible'] = str(r['responsible_employee_id']) if r.get('responsible_employee_id') else 'unassigned'
    v['organization_id'] = str(r.get('organization_id') or '')
    v['contact_id'] = str(r.get('contact_id') or ''); return v
def number_required_text(db):
    # No record number typed. The first one of a database is explained: the next ones are counted from it.
    N = L('record.record_number')
    if db.q('SELECT 1 FROM records LIMIT 1'): return f'{N} is required.'
    noun = record_noun()
    example = 'LAB' if noun == 'Sample' else re.sub(r'[^A-Za-z]', '', noun)[:3].upper() or 'NO'
    return f'Type your first {N}, for example {example}-1001. The next ones are filled in for you.'
def record_from_form(db, form, current=None):
    # Network Sample Entry form -> (sample_number, data), with the program's rules.
    # Fields sent unchanged keep exactly what is stored; only changed fields are checked.
    cur = dict(current) if current is not None else {}; shown = record_display(current)
    get = lambda k, limit=4000: _norm(form.get(k))[:limit]
    # a one-line box (a row set to Dropdown or one line in Edit Page) cannot hold line breaks: the browser
    # sends a stored multi-line value without them, which is the same value (not a change)
    flat_ = lambda x: str(x or '').replace('\r', '').replace('\n', '')
    same = lambda k: current is not None and (k not in form or get(k, 20000) in (_norm(shown.get(k)), flat_(_norm(shown.get(k)))))
    n = get('record_number', 80)
    if not n: raise ValueError(number_required_text(db))
    data = {}
    for k in ('completed_date', 'received_date'):
        data[k] = cur.get(k) if same(k) else normalize_us_date(get(k, 20), L('record.' + k))
    if same('status'): data['status'] = cur.get('status')
    else:
        status = get('status', 30).casefold()
        if status not in STATUS_VALUES: raise ValueError(f"Choose a {L('record.status')}.")
        data['status'] = status
    if same('responsible'): data['responsible_employee_id'] = cur.get('responsible_employee_id')
    else:
        resp = get('responsible', 12)
        if not resp: raise ValueError('Responsible employee is required.')
        if resp == 'unassigned': data['responsible_employee_id'] = None
        elif resp.isdecimal() and db.q('SELECT 1 FROM employees WHERE employee_id=? AND active=1', (int(resp),)):
            data['responsible_employee_id'] = int(resp)
        else: raise ValueError('Choose the responsible employee from the list.')
    for k, table in (('organization_id', 'organizations'), ('contact_id', 'contacts')):
        if same(k): data[k] = cur.get(k); continue
        v = get(k, 12)
        if not v: data[k] = None; continue
        if not v.isdecimal() or not db.q(f'SELECT 1 FROM {table} WHERE {k}=?', (int(v),)):
            raise ValueError(f"The {L('record.'+k[:-3])} chosen no longer exists. Choose again.")
        data[k] = int(v)
    # Species and the rows set to Dropdown in Edit Page (not the number rows)
    dropdowns = [f.split('.', 1)[1] for f in STYLE_FIELDS if field_style(f)[0] and f not in NUMBER_FIELDS]
    for k in ['category'] + dropdowns:
        # Free text; a list entry typed in other capitals takes the list spelling.
        if same(k): data[k] = cur.get(k); continue
        # a text row set to Dropdown keeps the text row's length (a longer value is not cut off)
        v = get(k, LIST_ITEM_MAX if k == 'category' else (20000 if k == 'notes' else 4000))
        values = list_choices('record.' + k)
        data[k] = next((x for x in values if x.casefold() == v.casefold()), v) if v else None
    if same('subcategory'): data['subcategory'] = cur.get('subcategory')
    else:
        b = get('subcategory', 120); known = {x.casefold(): x for x in db.subcategory_values()}
        # keep_subcategory: the person answered No to "Add ... to the dropdown?", so the typed
        # name is kept on this record only (as in the program's own Record form).
        keep = b and get('keep_subcategory', 120).casefold() == b.casefold()
        if b and b.casefold() not in known and not keep:
            raise ValueError(f"Choose {L('record.subcategory')} from the list (new ones are added in the program on the server computer).")
        data['subcategory'] = (known.get(b.casefold(), b) if keep else known.get(b.casefold())) if b else None
    data['record_type'] = cur.get('record_type') if same('record_type') else (get('record_type', 120) or None)
    for k in ('field_02', 'field_03'):
        if same(k): data[k] = cur.get(k); continue
        data[k] = parse_number(get(k, 20), L('record.' + k))  # same rules as the program's form
    for k in [f.split('.', 1)[1] for f in STYLE_FIELDS if f not in NUMBER_FIELDS and f.split('.', 1)[1] not in dropdowns]:
        data[k] = cur.get(k) if same(k) else (get(k, 20000 if k == 'notes' else 4000) or None)
    return n, data
ENTITY_FIELDS = {'organizations': ['name', 'contact_first_name', 'contact_last_name', 'address', 'city', 'state_province', 'postal_code', 'email', 'mobile_phone', 'fixed_phone', 'fax', 'notes'],
    'contacts': ['name', 'first_name', 'last_name', 'address', 'city', 'state_province', 'postal_code', 'email', 'mobile_phone', 'fixed_phone', 'fax', 'notes']}
def entity_from_form(kind, form, current=None):
    # Fields sent unchanged keep exactly what is stored.
    cur = dict(current) if current is not None else {}; data = {}
    for k in ENTITY_FIELDS[kind]:
        v = _norm(form.get(k))[:20000 if k == 'notes' else 300]
        data[k] = cur.get(k) if current is not None and (k not in form or v == _norm(cur.get(k))) else (v or None)
    if kind == 'organizations' and not _norm(data['name']):
        raise ValueError(f"{L('organization.name')} is required.")
    if kind == 'contacts' and not any(_norm(data[k]) for k in ('name', 'first_name', 'last_name')):
        raise ValueError(f"Enter {L('contact.name')} or a name.")
    return data

# Thin themed scrollbar drawn on a canvas.
def clear_combo_choice(event):
    # after the list closes Tk selects the dropdown's text: take the highlight away once it has
    widget = event.widget
    def clear():
        try: widget.selection_clear(); widget.icursor('end')
        except Exception: pass
    try: widget.after_idle(clear)
    except Exception: pass
class ModernScrollbar(tk.Canvas):
    # The program's own scroll bar (a thin rounded-looking thumb on the window's color), the same on Windows 10 and 11;
    # also across (orient='horizontal') instead of the gray Windows one
    def __init__(self, parent, command, width=12, track_color=None, orient='vertical'):
        self.track_color = track_color or PAGE; self.across = orient == 'horizontal'
        width = px(width)
        size = dict(width=1, height=width) if self.across else dict(width=width, height=1)
        super().__init__(parent, bg=self.track_color, highlightthickness=0, bd=0, **size)
        self.command = command; self.first = 0; self.last = 1; self.bind('<Button-1>', self.click)
        self.bind('<B1-Motion>', self.drag); self.start = None
        self.bind('<Configure>', lambda e: self.draw(), add='+')
    def set(self, first, last): self.first = float(first); self.last = float(last); self.draw()
    def length(self):
        return max(1, self.winfo_width() if self.__dict__.get('across') else self.winfo_height())
    def rescaled(self, ratio): self.draw()
    def draw(self):
        self.delete('all'); h = self.length(); thumb = max(px(34), (self.last - self.first) * h)
        y = self.first * h
        if self.__dict__.get('across'):
            self.create_rectangle(y, px(3), min(h, y + thumb), px(9), fill='#66717f', outline='', tags='thumb')
        else:
            self.create_rectangle(px(3), y, px(9), min(h, y + thumb), fill='#66717f', outline='', tags='thumb')
    def where(self, e): return e.x if self.__dict__.get('across') else e.y
    def click(self, e):
        self.start = self.where(e); self.command('moveto', max(0, min(1, self.where(e) / self.length())))
    def drag(self, e): self.command('moveto', max(0, min(1, self.where(e) / self.length())))

# Multi-line text box with its own themed scrollbar.
class LocalScrollText(tk.Frame):
    def __init__(self, parent, font, height=4, width=60):
        root = parent._root(); border = getattr(root, 'input_border_color', EDGE)
        super().__init__(parent, bg=INPUT_BG, bd=0, highlightthickness=1, highlightbackground=border, highlightcolor=border)
        self.text = tk.Text(self, width=width, height=height, bg=INPUT_BG, fg=INPUT_FG, insertbackground=INPUT_FG, font=font, relief='flat', bd=0, wrap='word', undo=True)
        self.scroll = ModernScrollbar(self, self.text.yview, width=12, track_color=INPUT_BG)
        self.text.configure(yscrollcommand=self._set_scroll)
        self.scroll.pack(side='right', fill='y'); self.text.pack(side='left', fill='both', expand=True)
        self.text.bind('<MouseWheel>', self._wheel)
    def _overflow(self):
        try:
            first, last = self.text.yview(); return first > 0.0 or last < 0.999999
        except Exception: return False
    def _set_scroll(self, first, last):
        self.scroll.set(first, last)
        self.scroll.configure(cursor='hand2' if float(first) > 0.0 or float(last) < 0.999999 else '')
    def _wheel(self, event):
        if not self._overflow(): return None
        self.text.yview_scroll(-1 if event.delta > 0 else 1, 'units'); return 'break'
    def get(self, *args): return self.text.get(*args)
    def delete(self, *args): return self.text.delete(*args)
    def insert(self, *args): return self.text.insert(*args)
    def bind(self, *args, **kwargs): return self.text.bind(*args, **kwargs)
    def focus_set(self): return self.text.focus_set()
# ---- Narrow windows: rows of tabs, filters and buttons go on in the next row instead of being cut off ----
APP_LEAST = 640  # the main window's smallest width (scaled, follows zoom)
def flow_rows(widths, avail, gap):
    # Positions of widgets of these widths, left to right, a new row when the next does not fit: [[index, ...], ...]
    rows = [[]]; used = 0
    for i, width in enumerate(widths):
        if rows[-1] and used + width > avail: rows.append([]); used = 0
        rows[-1].append(i); used += width + gap
    return rows
def tab_rows(widths, avail):
    # The tabs in the fewest rows that fit, in their order, the rows about equally full.
    n = len(widths)
    for count in range(1, n + 1):
        # best[k][i]: the first i tabs in k rows, with the smallest widest row
        best = [[None] * (n + 1) for _ in range(count + 1)]; best[0][0] = (0, [])
        for k in range(1, count + 1):
            for i in range(1, n + 1):
                for j in range(i):
                    if best[k-1][j] is None: continue
                    widest = max(best[k-1][j][0], sum(widths[j:i]))
                    if best[k][i] is None or widest < best[k][i][0]:
                        best[k][i] = (widest, best[k-1][j][1] + [list(range(j, i))])
        if best[count][n] and (best[count][n][0] <= avail or count == n): return best[count][n][1]
    return []
class FlowRow(tk.Frame):
    # Groups of widgets (a label with its box, or one button) placed left to right; a group that does not fit starts a new
    # row and the frame grows. visible(): False leaves a group out; buttons hidden in Page Setup are left out too. right:
    # at the right edge of its row.
    def __init__(self, parent, gap=6, inner=5):
        super().__init__(parent, bg=parent.cget('bg'), height=1); self.groups = []; self.gap = gap
        self.inner = inner; self._layout = None
        self.bind('<Configure>', lambda e: self.after_idle(self.layout), add='+')
    def add(self, *widgets, visible=None, right=False):
        self.groups.append((widgets, visible, right)); return widgets[0]
    def rescaled(self, ratio): self._layout = None; self.layout()
    def layout(self):
        try:
            if not self.winfo_exists(): return
            avail = self.winfo_width()
            if avail <= px(50): avail = 10**6
            gap, inner = px(self.gap), px(self.inner); shown_groups = []
            for widgets, visible, right in self.groups:
                on = visible is None or visible()
                for w in widgets:
                    if not on or button_hidden(w): w.place_forget()
                live = [w for w in widgets if on and not button_hidden(w)]
                if live:
                    shown_groups.append((live, [w.winfo_reqwidth() for w in live], [w.winfo_reqheight() for w in live], right))
            widths = [sum(ws) + inner * (len(ws) - 1) for _, ws, _, _ in shown_groups]
            rows = flow_rows(widths, avail, gap)
            now = (rows, [(tuple(map(str, g[0])), g[1], g[2]) for g in shown_groups], avail if any(g[3] for g in shown_groups) else None)
            if now == self._layout: return
            self._layout = now; y = 0
            for row in rows:
                high = max((max(shown_groups[i][2]) for i in row), default=0); x = 0
                for i in row:
                    live, ws, hs, right = shown_groups[i]
                    if right and avail < 10**6: x = max(x, avail - widths[i])
                    for w, width, height in zip(live, ws, hs):
                        w.place(x=x, y=y + (high - height) // 2); x += width + inner
                    x += gap - inner
                y += high + px(6)
            self.configure(height=max(1, y - px(6)))
        except tk.TclError: pass
def side_scroll(tree, holder):
    # A themed scroll bar across a list, shown only while its columns cannot all fit (a narrow window).
    bar = ModernScrollbar(holder, tree.xview, orient='horizontal'); tree.configure(xscrollcommand=bar.set)
    def show(over):
        if over and not bar.winfo_manager(): bar.pack(side='bottom', fill='x', before=tree)
        elif not over and bar.winfo_manager(): bar.pack_forget(); tree.xview_moveto(0)
    tree.show_side_scroll = show; return bar
def fit_tree_columns(tree, app, record_rows=400):
    # Column widths from their text: headings always fit, then short columns, then spare width shared.
    try:
        if not tree.winfo_exists(): return
        shown = list(tree['displaycolumns']); every = list(tree['columns'])
        cols = every if (not shown or shown == ['#all']) else shown
        avail = tree.winfo_width() - px(4)
        if avail <= px(50) or not cols: return
        head = tkfont.Font(family=INPUT_FONT, size=app.font_size, weight='bold')
        body = tkfont.Font(family=INPUT_FONT, size=app.font_size); pad = px(20)
        least = [head.measure(str(tree.heading(c, 'text'))) + pad for c in cols]; want = list(least)
        where = [every.index(c) for c in cols]
        for item in tree.get_children('')[:record_rows]:
            values = tree.item(item, 'values')
            for i, index in enumerate(where):
                if index < len(values) and values[index] != '':
                    want[i] = max(want[i], body.measure(str(values[index])) + pad)
        if sum(want) <= avail: total = sum(want); widths = [w + (avail - total) * w // total for w in want]
        elif sum(least) <= avail:
            room = avail - sum(least); short = [w - m for w, m in zip(want, least)]; gap = sum(short) or 1
            widths = [m + room * d // gap for m, d in zip(least, short)]
        else: widths = least
        widths[-1] += max(0, avail - sum(widths))
        for c, w, m in zip(cols, widths, least):
            tree.column(c, width=int(w), minwidth=min(int(m), int(w)), stretch=False)
        if hasattr(tree, 'show_side_scroll'): tree.show_side_scroll(sum(widths) > avail + px(4))
    except (tk.TclError, ZeroDivisionError): pass
def schedule_fit(owner, tree, app):
    # Refit once resizing settles.
    job = getattr(owner, '_fit_job', None)
    if job:
        try: owner.after_cancel(job)
        except Exception: pass
    owner._fit_job = owner.after(60, lambda: (setattr(owner, '_fit_job', None), fit_tree_columns(tree, app)))
FIT_OWNERS = []  # widgets refitted after zoom and renames
def register_fit_owner(widget):
    # Drop closed windows' widgets first, so opening and closing windows does not grow the list.
    alive = []
    for owner in FIT_OWNERS:
        try:
            if owner.winfo_exists(): alive.append(owner)
        except Exception: pass
    alive.append(widget); FIT_OWNERS[:] = alive

# Base page: a centered card that scrolls when the window is small.
class ScrollArea(tk.Frame):
    # The content of a resizable window: it grows with the window and scrolls (vertical and, when needed,
    # horizontal scroll bars) when the window is smaller than the content, so no button is ever cut off. The window opens
    # at the content's size, at most the screen. self.body is the frame to fill (with the padding given).
    SCROLLING = ('Treeview', 'Text', 'Listbox', 'TCombobox', 'TSpinbox', 'Canvas')
    def __init__(self, parent, padx=0, pady=0, bg=None):
        bg = bg or CARD; super().__init__(parent, bg=bg, bd=0, highlightthickness=0)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vbar = ModernScrollbar(self, self.canvas.yview, track_color=bg)
        # themed
        self.hbar = ModernScrollbar(self, self.canvas.xview, track_color=bg, orient='horizontal')
        self.canvas.configure(yscrollcommand=self.vbar.set, xscrollcommand=self.hbar.set)
        self.body = tk.Frame(self.canvas, bg=bg, padx=padx, pady=pady)
        self.item = self.canvas.create_window((0, 0), window=self.body, anchor='nw')
        self.canvas.grid(row=0, column=0, sticky='nsew'); self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.body.bind('<Configure>', lambda e: self.after_idle(self.fit))
        self.canvas.bind('<Configure>', lambda e: self.after_idle(self.fit))
        self.sized = False; self._narrow_job = None; self._narrowed = None; self._widest = None
        # parts shorter than made; being made shorter now; scroll bar changes at this window size (room, times); kept
        self._short = False; self._busy = False; self._turns = (None, []); self._kept = None
        # the size it gets when the window opens (until it has it), and when it was opened
        self._planned = None; self._opened = 0
    def room(self):
        # The size this frame has; while the window opens, the size it is going to have, so everything is laid out for it before
        # the window is shown. (Windows shows a new window before its parts have their sizes.)
        now = (self.winfo_width(), self.winfo_height())
        if self._planned:
            if not self.winfo_ismapped() or max(abs(now[0] - self._planned[0]), abs(now[1] - self._planned[1])) > 1 and time.monotonic() - self._opened < 0.5:
                return self._planned
            self._planned = None
        return now
    def bars(self, need_w, need_h):
        # (down, across, width left for the content): the scroll bars this content needs in this window. Worked out from the
        # window's own size, not from the room beside the bars shown now: two bars could switch each other on and off.
        room_w, room_h = self.room()
        wide, high = self.vbar.winfo_reqwidth(), self.hbar.winfo_reqheight()
        down = need_h > room_h + 1; left = max(1, room_w - (wide if down else 0)); across = need_w > left + 1
        return down or (across and need_h > room_h - high + 1), across, left
    def show_bars(self, down, across):
        # Shows or takes away the scroll bars. Should they still come and go at one window size, the ones shown then stay.
        room = self.room(); now = time.monotonic()
        if room != self._turns[0]: self._turns = (room, []); self._kept = None
        for bar, over, place in ((self.vbar, down, dict(row=0, column=1, sticky='ns')), (self.hbar, across, dict(row=1, column=0, sticky='ew'))):
            if over == bool(bar.winfo_manager()) or (self._kept and not over): continue
            if over: bar.grid(**place)
            else: bar.grid_remove()
            turns = [t for t in self._turns[1] if now - t < 2] + [now]; self._turns = (room, turns)
            if len(turns) > 8 and not self._kept:
                self._kept = room
                LOG.warning('Scroll bars kept in "%s": window %sx%s, content %sx%s', self.winfo_toplevel().title(), *room, self.body.winfo_reqwidth(), self.body.winfo_reqheight())
    def fit(self):
        # The content fills the window when there is room, otherwise keeps its own size and scrolls.
        try:
            if self._busy or not self.canvas.winfo_exists(): return
            need_w, need_h = self.body.winfo_reqwidth(), self.body.winfo_reqheight()
            # the window opens at the content's size (center_window keeps it on the screen)
            if not self.sized:
                self.canvas.configure(width=need_w, height=need_h)
            # scroll bars once the window's size is known
            shown = self.winfo_ismapped() or self._planned is not None
            if shown:
                down, across, left = self.bars(need_w, need_h); room_w, room_h = self.room()
                # first the content is made to fit; a new scroll bar across only when it still does not
                first = self.sized and not self._kept and self._narrowed != (left, need_w) and (across or self._short)
                if first and across and not self.hbar.winfo_manager():
                    self.show_bars(need_h > room_h + 1, False)
                else: self.show_bars(down, across)
                have_w = max(1, room_w - (self.vbar.winfo_reqwidth() if self.vbar.winfo_manager() else 0))
                have_h = max(1, room_h - (self.hbar.winfo_reqheight() if self.hbar.winfo_manager() else 0))
            else: have_w, have_h = max(1, self.canvas.winfo_width()), max(1, self.canvas.winfo_height())
            # without a scroll bar the content is exactly as large as the window (also while it is about to be made to fit),
            # so nothing in it moves twice
            size = [need_w, need_h]
            if shown and not self.hbar.winfo_manager(): size[0] = have_w
            if shown and not self.vbar.winfo_manager(): size[1] = have_h
            size = max(size[0], have_w), max(size[1], have_h)
            self.canvas.itemconfigure(self.item, width=size[0], height=size[1])
            self.canvas.configure(scrollregion=(0, 0, *size))
            if not shown: return
            if not need_h > have_h + 1: self.canvas.yview_moveto(0)
            if not need_w > have_w + 1: self.canvas.xview_moveto(0)
            self.vbar.draw()
            if first and self._narrow_job is None: self._narrow_job = self.after(60, self.narrow)
            elif self.sized and not first and not self._kept: self._narrowed = (left, need_w)
        except tk.TclError: pass
    # In a window narrower than its content the texts wrap and the boxes and lists get shorter first; the
    # scroll bar across appears only for what still does not fit. Wide again: the sizes the window was made with.
    BOXES = ('TEntry', 'TCombobox', 'TSpinbox', 'Entry', 'Text', 'Listbox'); SHORTEST = 0.35
    def parts(self):
        out = []; todo = [self.body]
        while todo:
            w = todo.pop(); todo.extend(w.winfo_children()); kind = w.winfo_class()
            if kind == 'Label' and int(float(str(w.cget('wraplength') or 0))) > 0:
                out.append((w, 'text', w.__dict__.setdefault('_made_wrap', int(float(str(w.cget('wraplength')))))))
            elif kind in self.BOXES:
                out.append((w, 'box', w.__dict__.setdefault('_made_width', int(w.cget('width')))))
            elif kind == 'Treeview':
                out.append((w, 'list', w.__dict__.setdefault('_made_columns', {c: int(w.column(c, 'width')) for c in w['columns']})))
        return out
    def shorten(self, parts, share, have):
        for w, kind, made in parts:
            if kind == 'text':
                room = have - max(0, w.winfo_rootx() - self.body.winfo_rootx()) - int(str(self.body.cget('padx')))
                wrap = made if share >= 1 else max(px(160), min(made, room))
                if int(float(str(w.cget('wraplength')))) != wrap: w.configure(wraplength=wrap)
            elif kind == 'box':
                width = max(min(made, 10), round(made * share))
                if int(w.cget('width')) != width: w.configure(width=width)
            else:
                for c, width in made.items(): w.column(c, width=max(min(width, px(50)), round(width * share)))
                # a list on screen asks for its new width only when it is configured
                w.configure(height=w.cget('height'))
        self.update_idletasks(); return self.body.winfo_reqwidth()
    def narrow(self):
        self._narrow_job = None
        try:
            if not self.canvas.winfo_exists() or not self.sized: return
            # (fit waits until all parts have their new sizes)
            self._busy = True; have = self.bars(self.body.winfo_reqwidth(), self.body.winfo_reqheight())[2]
            if self._widest is None: self._widest = self.body.winfo_reqwidth()
            parts = self.parts(); self._short = have < self._widest
            if not self._short:
                # the content may have become wider since the window was opened
                self._widest = self.shorten(parts, 1, have); self._short = have + 1 < self._widest
            if self._short and time.monotonic() - self._opened < 1:
                LOG.info('Window "%s" opened with content %s wide, room %s', self.winfo_toplevel().title(), self.body.winfo_reqwidth(), have)
            # a little too wide: everything shorter by that little, without trying the shortest sizes first (seen on screen)
            edge = 2 * int(str(self.body.cget('padx')))
            near = max(self.SHORTEST, min(0.999, (have - edge - 2) / max(1, self._widest - edge)))
            if self._short and self.shorten(parts, near, have) > have:
                least = self.shorten(parts, self.SHORTEST, have); share = self.SHORTEST
                if least < have and self._widest > least:
                    # the longest boxes that fit (a little shorter when the estimate was too long)
                    share += (1 - self.SHORTEST) * (have - least) / (self._widest - least)
                    for _ in range(4):
                        share = max(self.SHORTEST, min(0.999, share))
                        if self.shorten(parts, share, have) <= have: break
                        share -= 0.06
            self._narrowed = (have, self.body.winfo_reqwidth())
        except tk.TclError: pass
        finally: self._busy = False
        self.fit()
    def rescaled(self, ratio):
        # the sizes the parts were made with, in the new scaling
        for w, kind, made in self.parts():
            if kind == 'text': w._made_wrap = round(made * ratio)
            elif kind == 'list': w._made_columns = {c: round(width * ratio) for c, width in made.items()}
        if self._widest: self._widest = round(self._widest * ratio)
        # (_short: every part gets its size once more)
        self._narrowed = None; self._short = True; self.after_idle(self.fit)
    def opened(self, planned=None):
        # After the window is placed: from now on the window's size is the user's. planned: the size this frame gets.
        self._planned = planned; self._opened = time.monotonic(); self.after(600, self.fit)
        self.sized = True; self._widest = self.body.winfo_reqwidth(); self.parts(); self.fit()
    def wheel(self, event, start=None):
        if start is not None and start.winfo_class() in self.SCROLLING and start is not self.canvas and not isinstance(start, ModernScrollbar):
            return None
        first, last = self.canvas.yview()
        if first <= 0.0 and last >= 0.999999: return None
        self.canvas.yview_scroll(-3 if event.delta > 0 else 3, 'units'); return 'break'
def scroll_body(window, padx, pady, **pack):
    # A window's content in a ScrollArea; returns the frame to fill. The window becomes resizable.
    area = ScrollArea(window, padx=padx, pady=pady); area.pack(fill='both', expand=True, **pack)
    window.resizable(True, True); window._scroll_area = area
    return area.body
def default_app_height(a):
    # the main window's height when the program starts (App.__init__)
    sh = screen_h(a); return min(sh - 70, max(px(720), round(sh * 0.88)))
def main_window_height(a, widget=None):
    # the main window's height now (its starting height before it is shown)
    try: height = int(a.winfo_height())
    except (tk.TclError, AttributeError, TypeError, ValueError): height = 0
    return height if height and height > px(300) else default_app_height(a if widget is None else widget)
def open_scroll_window(a, window, parent=None, max_height=None, wanted_height=None):
    # Size and place a window made with scroll_body / ScrollArea: the content's size, at most the screen
    # (scroll bars then), small minimum so it can be made smaller. max_height: not taller than this; wanted_height: this
    # height. Placed once, whole on the screen.
    areas = list(window.__dict__.get('_scroll_areas', [])) + ([window._scroll_area] if '_scroll_area' in window.__dict__ else [])
    window.update_idletasks()
    for area in areas: area.fit()
    window.update_idletasks(); parent = parent or a; side, bar = window_frame(a)
    width, needed = window.winfo_reqwidth(), window.winfo_reqheight()
    height = min(int(wanted_height or needed), max_height or 10**6, monitor_area(parent)[3] - bar - side)
    # no scroll bar across by default: when the content is taller than the window, the vertical scroll
    # bar takes room from the content, so the window is made that much wider (at most the screen)
    if areas and needed > height + 1: width += max(int(area.vbar.winfo_reqwidth()) for area in areas) + px(2)
    # a list may ask for a little more once it is on screen (it fills the window, so this is not seen)
    elif any(kind == 'list' for area in areas for _, kind, _ in area.parts()): width += px(8); height += px(8)
    width, height = a.center_window(window, parent=parent, width=width, height=height) or (width, height)
    planned = [(width - window.winfo_reqwidth() + area.winfo_reqwidth(), height - needed + area.winfo_reqheight()) for area in areas]
    window.minsize(min(px(320), width), min(px(220), height))
    for area, size in zip(areas, planned): area.opened(size)
class ScrollPage(tk.Frame):
    def __init__(self, parent, title):
        super().__init__(parent, bg=PAGE, bd=0, highlightthickness=0); self.app = parent._root()
        self.canvas = tk.Canvas(self, bg=PAGE, highlightthickness=0, bd=0)
        self.sb = ModernScrollbar(self, self.canvas.yview); self.canvas.configure(yscrollcommand=self.sb.set)
        self.inner = tk.Frame(self.canvas, bg=PAGE)
        # Anchored at the left edge and as wide as the canvas: anchored in the middle the page would
        # stand beside its place, with a black bar, after the window is snapped to half the screen
        self.win = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.inner.bind('<Configure>', lambda e: (self.canvas.configure(scrollregion=self.canvas.bbox('all')), self.after_idle(self.update_scrollbar)))
        self.canvas.bind('<Configure>', lambda e: (self.canvas.itemconfigure(self.win, width=e.width), self.canvas.xview_moveto(0), self.after_idle(self.update_scrollbar)))
        self.card = tk.Frame(self.inner, bg=CARD, padx=px(42), pady=px(24), bd=0, highlightthickness=0)
        self.card.pack(pady=px(24)); self.card.grid_columnconfigure(1, weight=1)
        self.title_label = tk.Label(self.card, text=title, bg=CARD, fg=TITLE_FG, font=self.app.heading_font)
        self.title_label.grid(row=0, column=0, columnspan=3, sticky='ew', pady=(0, px(18)))

    def update_scrollbar(self):
        # Scrollbar 3 px from the right edge, shown only when the page is taller than the window.
        try:
            if not self.canvas.winfo_exists(): return
            bbox = self.canvas.bbox('all'); content = (bbox[3] - bbox[1]) if bbox else 0
            overflow = content > self.canvas.winfo_height() + 2
            if overflow:
                if not self.sb.winfo_manager():
                    self.sb.pack(side='right', fill='y', padx=(0, px(3)), before=self.canvas)
                self.sb.draw()
            else:
                if self.sb.winfo_manager(): self.sb.pack_forget()
                self.canvas.yview_moveto(0)
        except Exception: pass

# Navigation tab with a 3 px accent line on the active tab.
class NavButton(tk.Frame):
    def __init__(self, parent, text, command, font):
        super().__init__(parent, bg=EDGE, bd=0, highlightthickness=0); self.command = command
        self.top = tk.Frame(self, bg=EDGE, height=px(3)); self.top.pack(fill='x')
        self.button = tk.Label(self, text=text, bg=TAB, fg=TEXT, font=(INPUT_FONT, font, 'bold'), padx=px(18), pady=px(11), cursor='hand2', bd=0, highlightthickness=0)
        self.button.pack(fill='both', expand=True, padx=(px(1), px(1)))
        self.bottom = tk.Frame(self, bg=BLUE, height=px(3)); self.bottom.pack(fill='x')
        self.button.bind('<Button-1>', lambda e: command()); self.button.bind('<Enter>', self.hover_enter)
        self.button.bind('<Leave>', self.hover_leave)
    def hover_enter(self, event=None):
        self.button.configure(bg='#f3f6f9' if self._root().theme_mode == 'light' else '#3b434e')
    def hover_leave(self, event=None): self.button.configure(bg=TAB)
    def active(self, on): self.top.configure(bg=SALMON if on else EDGE); self.button.configure(bg=TAB)
    def scale(self, n): self.button.configure(font=(INPUT_FONT, n, 'bold'))

# Small calendar for picking a date (in the chosen date format).
_CALENDAR_ICONS = {}
def calendar_icon(widget):
    # a small calendar picture for the Sample Search date buttons (drawn here, so no image file is needed);
    # dark ink on the light-blue button, in both themes.
    size = max(14, px(16))
    if size in _CALENDAR_ICONS: return _CALENDAR_ICONS[size]
    img = tk.PhotoImage(master=widget, width=size, height=size); ink = '#102030'
    top, bottom, left, right = 2, size - 2, 1, size - 2
    img.put(ink, to=(left, top, right + 1, top + max(2, size // 5)))  # the header band
    for x in range(left, right + 1): img.put(ink, (x, bottom))
    for y in range(top, bottom + 1): img.put(ink, (left, y)); img.put(ink, (right, y))
    for x in (left + size // 4, right - size // 4): img.put(ink, to=(x, 0, x + 1, top + 2))  # the rings
    step = max(3, (right - left) // 4); y0 = top + max(2, size // 5) + 2
    for y in range(y0, bottom - 1, step):  # the day squares
        for x in range(left + 2, right - 1, step): img.put(ink, to=(x, y, x + 2, y + 2))
    _CALENDAR_ICONS[size] = img; return img
class DatePicker(tk.Toplevel):
    def __init__(self, p, setter):
        super().__init__(p); self.withdraw(); self.a = p.a; self.title('Select Date'); self.configure(bg=BG)
        self.transient(p); now = date.today(); self.m = tk.IntVar(value=now.month)
        self.y = tk.IntVar(value=now.year); h = tk.Frame(self, bg=BG); h.pack(pady=px(8))
        # the arrows show the month at once
        for var, first, last, width, gap in ((self.m, 1, 12, 5, 0), (self.y, 2000, 2100, 7, px(7))):
            box = ttk.Spinbox(h, from_=first, to=last, textvariable=var, width=width, command=self.draw)
            box.pack(side='left', padx=gap); box.bind('<Return>', lambda e: self.draw())
        ttk.Button(h, text='Show', style='Small.TButton', command=self.draw).pack(side='left')
        self.g = tk.Frame(self, bg=BG); self.g.pack(padx=px(10), pady=px(10)); self.setter = setter
        self.draw(); self.protocol('WM_DELETE_WINDOW', self.destroy); self.update_idletasks()
        self.a.center_window(self, parent=p.winfo_toplevel()); self.a.finish_child_window(self)
        self.grab_set()
    def draw(self):
        try: year, month = self.y.get(), self.m.get()
        except (tk.TclError, ValueError): year = month = 0
        if not 1 <= month <= 12 or not DATE_YEAR_MIN <= year <= DATE_YEAR_MAX:
            return messagebox.showinfo('Select Date', f'Type a month from 1 to 12 and a year from {DATE_YEAR_MIN} to {DATE_YEAR_MAX}.', parent=self)
        self.shown_month = (year, month)
        for w in self.g.winfo_children(): w.destroy()
        for c, n in enumerate(['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']):
            tk.Label(self.g, text=n, bg=BG, fg=TEXT, font=(INPUT_FONT, 11)).grid(row=0, column=c)
        for r, wk in enumerate(calendar.monthcalendar(year, month), 1):
            for c, d in enumerate(wk):
                if d:
                    ttk.Button(self.g, text=str(d), width=4, command=lambda d=d: self.pick(d)).grid(row=r, column=c, padx=px(2), pady=px(2))
    # the day of the month on screen, not of a month chosen without Show
    def pick(self, d): self.setter(day_text(date(*self.shown_month, d))); self.destroy()

def normalize_due_date(value):
    # M/D/YYYY or MM/DD/YYYY -> MM/DD/YYYY, None when blank; ValueError when invalid.
    value = str(value or '').strip()
    if not value: return None
    try: when = datetime.strptime(value, '%m/%d/%Y')
    except ValueError: raise ValueError('Due Date must be a valid date in MM/DD/YYYY format.') from None
    return check_date_year(when, 'Due Date').strftime('%m/%d/%Y')
def normalize_us_date(value, label='Date'):
    # M/D/YYYY or MM/DD/YYYY -> MM/DD/YYYY, None when blank.
    value = str(value or '').strip()
    if not value: return None
    try: when = datetime.strptime(value, '%m/%d/%Y')
    except ValueError: raise ValueError(f'{label} must be a valid date in MM/DD/YYYY format.') from None
    return check_date_year(when, label).strftime('%m/%d/%Y')
def sql_us_date(value):
    # SQL us_date(): any stored date form -> YYYY-MM-DD for comparing (data unchanged).
    text = str(value or '').strip()
    if not text: return None
    for fmt, length in (('%m/%d/%Y', None), ('%Y-%m-%dT%H:%M:%S', 19), ('%Y-%m-%d %H:%M:%S', 19), ('%Y-%m-%d', 10)):
        try: return datetime.strptime(text if length is None else text[:length], fmt).strftime('%Y-%m-%d')
        except ValueError: pass
    return None
def tick_box_pixels(size, checked):
    # The tick box picture, one '#rrggbb' per pixel, row by row: a white box with a grey border, or a
    # blue box with a dark checkmark (the clam theme draws an x). The checkmark is a round-ended line; each
    # edge pixel is shaded by how much of it the line covers (4 x 4 samples), so the line looks smooth.
    border, fill, ink = (0x5f, 0x6f, 0x80), ((0x8D, 0xC9, 0xFF) if checked else (0xff, 0xff, 0xff)), (0x10, 0x20, 0x30)
    points = [(.22 * size, .53 * size), (.42 * size, .72 * size), (.78 * size, .30 * size)]
    half = max(1.1, size / 11)  # half the line width
    def near_line(x, y):
        for (x0, y0), (x1, y1) in zip(points, points[1:]):
            dx, dy = x1 - x0, y1 - y0
            t = max(0.0, min(1.0, ((x - x0) * dx + (y - y0) * dy) / (dx * dx + dy * dy)))
            if (x - x0 - t * dx)**2 + (y - y0 - t * dy)**2 <= half * half: return True
        return False
    rows = []
    for py in range(size):
        row = []
        for px_ in range(size):
            if px_ in (0, size - 1) or py in (0, size - 1): color = border
            elif not checked: color = fill
            else:
                cover = sum(near_line(px_ + (sx + .5) / 4, py + (sy + .5) / 4) for sx in range(4) for sy in range(4)) / 16
                color = tuple(round(f + (k - f) * cover) for f, k in zip(fill, ink))
            row.append('#%02x%02x%02x' % color)
        rows.append(row)
    return rows
def natural_key(value):
    # Sort key that reads digit runs as numbers: DEMO-1500 after DEMO-999, Clinic 10 after Clinic 9
    # (letters without case). Registered on every database connection as natural_key().
    return re.sub(r'\d+', lambda g: g.group().zfill(20), str(value or '').casefold())
def date_key_sql(column):
    # SQL with the same result as us_date(column), but the usual M/D/YYYY and MM/DD/YYYY dates are
    # read by SQLite itself. A Python function in ORDER BY runs once per record under Python's lock, so with
    # thousands of records and several network users at once the Records list would take seconds. Any other
    # stored form goes to us_date(), so the order is the same.
    text = f"trim({column})"
    slash1 = f"instr({text},'/')"
    after1 = f"substr({text},{slash1}+1)"
    slash2 = f"instr({after1},'/')"
    month = f"CAST(substr({text},1,{slash1}-1) AS INTEGER)"
    day = f"CAST(substr({after1},1,{slash2}-1) AS INTEGER)"
    year = f"substr({after1},{slash2}+1)"
    iso = f"printf('%s-%02d-%02d',{year},{month},{day})"
    shapes = ('[0-9]/[0-9]', '[0-9][0-9]/[0-9]', '[0-9]/[0-9][0-9]', '[0-9][0-9]/[0-9][0-9]')
    plain = ' OR '.join(f"{text} GLOB '{shape}/[1-9][0-9][0-9][0-9]'" for shape in shapes)
    # date(x)=x is true only for a real calendar day (02/30/2026 is not).
    return f"(CASE WHEN {column} IS NULL THEN NULL WHEN ({plain}) AND date({iso})={iso} THEN {iso} ELSE us_date({column}) END)"
def record_order_sql(alias='s', sort='received'):
    # sample lists: Received Date newest first (no date last), then the Accession No. in natural order
    # (each numbering style together, highest first), then the order entered. Samples received the same day stay
    # together whatever their numbering style. the other Sort Order choices.
    key = date_key_sql(f'{alias}.received_date'); number = f'natural_key({alias}.record_number)'
    if sort == 'number_desc': return f'{number} DESC, {alias}.rowid DESC'
    if sort == 'number_asc': return f'{number}, {alias}.rowid'
    if sort == 'received_old': return f'({key} IS NULL), {key}, {number}, {alias}.rowid'
    if sort == 'entered': return f'{alias}.rowid DESC'
    return f"({key} IS NULL), {key} DESC, {number} DESC, {alias}.rowid DESC"
def received_order_problem(db, number, received, original=None, today=None):
    # A likely misclick in the Received Date: a date in the future, or a date out of order with the
    # samples just before and after this one in the same numbering series (DEMO-50 received 12/02, DEMO-51 12/01).
    # Only the same prefix is compared (ABC-# and DEMO-# do not affect each other). Returns the reason, or None.
    when = sql_us_date(received)
    if not when: return None
    when = date.fromisoformat(when); name = L('record.received_date')
    if when > (today or date.today()): return f'The {name} {show_date(received)} is in the future.'
    m = re.fullmatch(r'(.*?)(\d+)', str(number or ''))
    if not m: return None
    prefix, value = m.group(1), int(m.group(2)); before = after = None
    pattern = re.compile(re.escape(prefix) + r'(\d+)')
    for other, got in db.q('SELECT record_number,received_date FROM records WHERE substr(record_number,1,?)=? AND record_number<>? AND record_number<>?',
        (len(prefix), prefix, str(number), str(original or ''))):
        mm = pattern.fullmatch(str(other or '')); day = sql_us_date(got)
        if not mm or not day: continue
        v = int(mm.group(1))
        if v < value and (before is None or v > before[0]): before = (v, other, got, day)
        if v > value and (after is None or v < after[0]): after = (v, other, got, day)
    if before and when < date.fromisoformat(before[3]):
        return f'{number} has an earlier {name} ({show_date(received)}) than {before[1]} ({show_date(before[2])}).'
    if after and when > date.fromisoformat(after[3]):
        return f'{number} has a later {name} ({show_date(received)}) than {after[1]} ({show_date(after[2])}).'
    return None
def due_date_value(row):
    try: return datetime.strptime(str(row['due_date'] or '').strip(), '%m/%d/%Y').date()
    except Exception: return None
def task_sort_key(row):
    due = due_date_value(row)
    return (due is None, due or date.max, str(row['created_at'] or ''), int(row['task_id']))
def task_is_overdue(row):
    # Not done and due before today (due today is not overdue).
    due = due_date_value(row)
    try: done = row['completed_at']
    except Exception: done = None
    return bool(due and not done and due < date.today())
def task_responsible_text(row):
    names = [str(row['responsible_name'] or 'Unassigned').strip()] + [x.strip() for x in str(row['additional_names'] or '').split(',') if x.strip()]
    return ', '.join(x for x in names if x)

# Add / Edit Task window.
class TaskDialog(tk.Toplevel):
    def __init__(self, a, parent=None, record_number=None, task_id=None, on_saved=None):
        parent = parent or a; super().__init__(parent); self.withdraw(); self.a = a
        self.parent_window = parent; self.record_number = record_number; self.task_id = task_id
        self.on_saved = on_saved; self.title('Edit Task' if task_id else 'Add Task'); self.configure(bg=CARD)
        self.resizable(False, False); self.transient(parent); self.additional_ids = []
        row = a.db.task_row(task_id) if task_id else None
        self.loaded_version = record_version(a.db, 'tasks', task_id) if task_id else None
        self.loaded_at = opened_now()
        if row and not self.record_number: self.record_number = row['record_number']
        current_ids = ([row['responsible_employee_id']] + a.db.task_additional_ids(task_id)) if row else []
        employees = list(a.db.employee_choices(current_ids))
        self.employee_by_display = {f"{r[0]} | {r[1]}" + ('' if int(r[2]) else ' (archived)'): int(r[0]) for r in employees}
        self.employee_name = {int(r[0]): str(r[1]) for r in employees}
        # Unassigned is a choice (a new database has no employees)
        choices = list(self.employee_by_display); self.responsible = tk.StringVar()
        add_choices = list(choices); choices = choices + ['Unassigned']
        self.add_responsible = tk.StringVar()
        body = tk.Frame(self, bg=CARD, padx=px(22), pady=px(18)); body.pack(fill='both', expand=True)
        body.grid_columnconfigure(1, minsize=px(190)); body.grid_columnconfigure(2, minsize=px(100))
        title = ('Edit Task' if task_id else 'Add Task') + ((' - ' + self.record_number) if self.record_number else '')
        tk.Label(body, text=title, bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').grid(row=0, column=0, columnspan=3, sticky='ew', pady=(0, px(12)))
        tk.Label(body, text='Description', bg=CARD, fg=TEXT, font=a.input_font).grid(row=1, column=0, sticky='ne', padx=(0, px(12)), pady=px(5))
        self.description = LocalScrollText(body, a.input_font, height=5, width=34)
        self.description.grid(row=1, column=1, columnspan=2, sticky='ew', pady=px(5))
        tk.Label(body, text='Due Date', bg=CARD, fg=TEXT, font=a.input_font).grid(row=2, column=0, sticky='e', padx=(0, px(12)), pady=px(5))
        self.due = tk.StringVar(); self.due_holder = tk.Frame(body, bg=CARD, width=px(210), height=px(39))
        self.due_holder.grid(row=2, column=1, sticky='w', pady=px(5)); self.due_holder.grid_propagate(False)
        self.due_entry = ttk.Entry(self.due_holder, textvariable=self.due, font=a.input_font)
        self.due_entry.pack(fill='both', expand=True)
        ttk.Button(body, text='Calendar', style='Small.TButton', command=lambda: DatePicker(self, lambda value: self.due.set(value))).grid(row=2, column=2, sticky='w', padx=(px(10), 0), pady=px(5))
        tk.Label(body, text='Responsible', bg=CARD, fg=TEXT, font=a.input_font).grid(row=3, column=0, sticky='e', padx=(0, px(12)), pady=px(5))
        self.responsible_holder = tk.Frame(body, bg=CARD, width=px(210), height=px(39))
        self.responsible_holder.grid(row=3, column=1, sticky='w', pady=px(5))
        self.responsible_holder.grid_propagate(False)
        self.responsible_box = ttk.Combobox(self.responsible_holder, textvariable=self.responsible, values=choices, state='readonly', font=a.input_font)
        self.responsible_box.pack(fill='both', expand=True)
        tk.Label(body, text='Add Responsible', bg=CARD, fg=TEXT, font=a.input_font).grid(row=4, column=0, sticky='e', padx=(0, px(12)), pady=px(5))
        self.add_holder = tk.Frame(body, bg=CARD, width=px(210), height=px(39))
        self.add_holder.grid(row=4, column=1, sticky='w', pady=px(5)); self.add_holder.grid_propagate(False)
        self.add_box = ttk.Combobox(self.add_holder, textvariable=self.add_responsible, values=add_choices, state='readonly', font=a.input_font)
        self.add_box.pack(fill='both', expand=True)
        self.add_box.bind('<<ComboboxSelected>>', self.add_employee)
        # Additional names: fixed two-row area that scrolls; the window never resizes.
        tk.Label(body, text='Additional', bg=CARD, fg=TEXT, font=a.input_font).grid(row=5, column=0, sticky='ne', padx=(0, px(12)), pady=(px(7), px(5)))
        self.additional_shell = tk.Frame(body, bg=CARD, width=px(330), height=px(58))
        self.additional_shell.grid(row=5, column=1, columnspan=2, sticky='w', pady=(px(5), px(3)))
        self.additional_shell.grid_propagate(False); self.additional_shell.pack_propagate(False)
        self.additional_canvas = tk.Canvas(self.additional_shell, bg=CARD, highlightthickness=0, bd=0, width=1, height=1)
        self.additional_scroll = ModernScrollbar(self.additional_shell, self.additional_canvas.yview, width=12, track_color=CARD)
        self.additional_canvas.configure(yscrollcommand=self.additional_scroll.set)
        self.additional_frame = tk.Frame(self.additional_canvas, bg=CARD)
        self.additional_window = self.additional_canvas.create_window((0, 0), window=self.additional_frame, anchor='nw')
        self.additional_canvas.pack(side='left', fill='both', expand=True)
        self.additional_frame.bind('<Configure>', self.update_additional_scroll)
        self.additional_canvas.bind('<Configure>', lambda e: self.additional_canvas.itemconfigure(self.additional_window, width=e.width))
        self.chips = {}
        # The wheel scrolls the names from anywhere in the area.
        for widget in (self.additional_shell, self.additional_canvas, self.additional_frame, self.additional_scroll):
            widget.bind('<MouseWheel>', self.additional_wheel, add='+')
        self.chip_font = (INPUT_FONT, 11); self.set_additional_height()
        if row:
            self.description.insert('1.0', row['description'] or ''); self.due.set(show_date(row['due_date']))
            rid = row['responsible_employee_id']
            self.responsible.set(next((k for k, v in self.employee_by_display.items() if v == rid), 'Unassigned'))
            self.additional_ids = a.db.task_additional_ids(task_id)
            if self.additional_ids:
                self.add_responsible.set(next((k for k, v in self.employee_by_display.items() if v == self.additional_ids[-1]), ''))
        else:
            self.responsible.set(next((x for x in add_choices if x.startswith('1 | ')), add_choices[0] if add_choices else 'Unassigned'))
        self.update_additional_label(); bar = tk.Frame(body, bg=CARD)
        bar.grid(row=6, column=0, columnspan=3, pady=(px(14), 0))
        ttk.Button(bar, text='Save Changes' if task_id else 'Save Task', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        # Delete only when editing a saved task.
        if task_id:
            ttk.Button(bar, text='Delete', style='Action.TButton', command=self.delete_task).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Close', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.resize_task_window()
        a.finish_child_window(self); self.grab_set(); self.description.focus_set()
    def add_employee(self, event=None):
        employee_id = self.employee_by_display.get(self.add_responsible.get())
        primary = self.employee_by_display.get(self.responsible.get())
        if employee_id and employee_id != primary and employee_id not in self.additional_ids:
            self.additional_ids.append(employee_id)
        self.update_additional_label()
    def remove_employee(self, employee_id):
        # Deferred: the clicked X button is destroyed by this change.
        self.after_idle(lambda: self._remove_employee_now(employee_id))
    def _remove_employee_now(self, employee_id):
        if not self.winfo_exists(): return
        self.additional_ids = [x for x in self.additional_ids if int(x) != int(employee_id)]
        if self.employee_by_display.get(self.add_responsible.get()) == employee_id:
            self.add_responsible.set('')
        self.update_additional_label()
    def resize_task_window(self):
        # Sized once from the content so the buttons always show; the name area has a fixed height.
        self.minsize(px(590), 1); self.update_idletasks(); width = max(px(590), self.winfo_reqwidth())
        # never past the edge of the screen
        _, _, x, y = self.a.window_place(self, self.parent_window, width, self.winfo_reqheight())
        self.geometry(f'+{x}+{y}')
    def chip_row_height(self):
        # Row height measured with a temporary chip.
        probe = self.make_chip('Ag', None); self.additional_frame.update_idletasks()
        h = probe.winfo_reqheight() + 2 * px(3); probe.destroy(); return max(1, h)
    def rescaled(self, ratio):
        self.chip_font = (INPUT_FONT, 11)
        for chip in self.chips.values(): chip.destroy()
        self.chips = {}; self.set_additional_height(); self.update_additional_label()
    def set_additional_height(self):
        self.chip_pitch = self.chip_row_height(); self.additional_shell.configure(height=2 * self.chip_pitch)
        self.additional_canvas.configure(yscrollincrement=self.chip_pitch)
    def update_additional_scroll(self, event=None):
        # Scrollbar only when names need more than two rows.
        if not self.additional_canvas.winfo_exists(): return
        rows = getattr(self, 'additional_rows', 0)
        self.additional_canvas.configure(scrollregion=(0, 0, 1, max(1, rows * self.chip_pitch)))
        if rows > 2:
            if not self.additional_scroll.winfo_manager():
                self.additional_scroll.pack(side='right', fill='y', before=self.additional_canvas)
        else:
            if self.additional_scroll.winfo_manager(): self.additional_scroll.pack_forget()
            self.additional_canvas.yview_moveto(0)
    def additional_wheel(self, event):
        # Always 'break' so the window behind does not scroll.
        first, last = self.additional_canvas.yview()
        if first <= 0 and last >= .999999: return 'break'
        self.additional_canvas.yview_scroll(-1 if event.delta > 0 else 1, 'units'); return 'break'
    def make_chip(self, name, employee_id):
        group = tk.Frame(self.additional_frame, bg=CARD)
        label = tk.Label(group, text=name, bg=CARD, fg=TEXT, font=self.chip_font); label.pack(side='left')
        button = tk.Button(group, text='X', command=(lambda value=employee_id: self.remove_employee(value)) if employee_id is not None else None, bg=ACTION, fg='#102030', activebackground='#B7DDFF', activeforeground='#102030', bd=0, highlightthickness=0, font=(INPUT_FONT, 8, 'bold'), width=2, padx=0, pady=0, cursor='hand2')
        button.pack(side='left', padx=(px(2), 0))
        for widget in (group, label, button): widget.bind('<MouseWheel>', self.additional_wheel, add='+')
        return group
    def update_additional_label(self):
        # Flow layout: chips left to right, wrapping when the next one does not fit; chips are
        # moved, not rebuilt.
        for employee_id in [x for x in self.chips if x not in self.additional_ids]:
            self.chips.pop(employee_id).destroy()
        for employee_id in self.additional_ids:
            if employee_id not in self.chips:
                self.chips[employee_id] = self.make_chip(self.employee_name.get(employee_id, str(employee_id)), employee_id)
        self.additional_frame.update_idletasks()
        avail = px(330) - px(12) - px(4); gap = px(8); x = 0; row = 0
        for employee_id in self.additional_ids:
            chip = self.chips[employee_id]; w = chip.winfo_reqwidth(); h = chip.winfo_reqheight()
            if x and x + w > avail: row += 1; x = 0
            chip.place(x=x, y=row * self.chip_pitch + max(0, (self.chip_pitch - h) // 2)); x += w + gap
        self.additional_rows = (row + 1) if self.additional_ids else 0
        self.additional_frame.configure(width=avail, height=max(1, self.additional_rows * self.chip_pitch))
        self.after_idle(self.update_additional_scroll)
    def network_changed(self, who, when):
        network_banner(self, network_change_text(who, when, 'task'), self.reload_from_network, before=self.winfo_children()[0])
    def reload_from_network(self):
        task_id, parent, record, on_saved = self.task_id, self.parent_window, self.record_number, self.on_saved
        self.destroy()
        if self.a.db.task_row(task_id):
            TaskDialog(self.a, parent=parent, record_number=record, task_id=task_id, on_saved=on_saved)
    def delete_task(self):
        if self.task_id and messagebox.askyesno('Delete Task', 'Delete this task?', parent=self, default='no'):
            delete_task_logged(self.a.db, self.task_id)
            self.a.refresh_tasks(); self.destroy(); self.on_saved() if self.on_saved else None
    def save(self):
        try:
            responsible_id = self.employee_by_display.get(self.responsible.get())
            description = self.description.get('1.0', 'end-1c').strip()
            # typed in the chosen format, stored MM/DD/YYYY
            due = read_date(self.due.get(), 'Due Date') or ''
            if self.task_id:
                self.a.db.begin_write()
                if record_version(self.a.db, 'tasks', self.task_id) != self.loaded_version:
                    message = conflict_message(self.a.db, 'tasks', self.task_id, getattr(self, 'loaded_at', None))
                    self.a.db.release(); return messagebox.showerror(self.title(), message, parent=self)
                old = dict(self.a.db.task_row(self.task_id))
                self.a.db.update_task(self.task_id, description, due, responsible_id, self.additional_ids)
                changes = changed_fields(old, {'description': description, 'due_date': normalize_due_date(due), 'responsible_employee_id': responsible_id})
                # the other responsible people too, as for network edits
                more = self.a.db.task_row(self.task_id)['additional_names'] or ''
                if (old['additional_names'] or '') != more:
                    changes['additional responsible'] = [old['additional_names'] or '', more]
                if changes: log_change(self.a.db, HOST_USER, None, 'tasks', self.task_id, 'edit', changes)
            else:
                new_id = self.a.db.add_task(description, due, self.record_number, responsible_id, self.additional_ids)
                log_change(self.a.db, HOST_USER, None, 'tasks', new_id, 'new', {'description': description, 'due_date': due, 'record_number': self.record_number})
            self.a.refresh_tasks(); self.destroy(); self.on_saved() if self.on_saved else None
        except Exception as e: self.a.db.release(); messagebox.showerror(self.title(), str(e), parent=self)

# Home: headline, rights line and the task column (open or completed tasks).
SEARCH_PAGE_ROWS = 100; HOME_PAGE_TASKS = 10  # Sample Search rows / Home tasks per page
class PageBar(tk.Frame):
    # Pages of a list. Looks like the network pages: text links above the list,
    # "« First  ‹ Previous  Page 2 of 15 (101-200 of 1,500)  Next ›  Last »"; First / Previous are not shown on the
    # first page, Next / Last not on the last. compact (Home's narrow task column): "‹ Prev", "Page 2 of 20 (197 tasks)".
    # set_total() fits the page to the total and returns the first row's offset; go() changes page and calls on_change.
    bars = weakref.WeakSet()
    def __init__(self, parent, per_page, on_change, noun, bg=None, compact=False):
        bg = bg or PAGE; super().__init__(parent, bg=bg); self.per_page = per_page; self.on_change = on_change
        self.compact = compact; self.noun = noun; self.page = 1; self.pages = 1; self.total = 0
        size = 10 if compact else 11; self.links = {}
        texts = (('first', '« First'), ('prev', '‹ Prev' if compact else '‹ Previous'), ('info', ''), ('next', 'Next ›'), ('last', 'Last »'))
        for column, (key, text) in enumerate(texts):
            link = key != 'info'
            label = tk.Label(self, text=text, bg=bg, font=(INPUT_FONT, size, 'underline') if link else (INPUT_FONT, size), cursor='hand2' if link else '')
            label.grid(row=0, column=column, padx=(0, px(10) if compact else px(16)), sticky='w')
            if link:
                label.bind('<Button-1>', lambda e, k=key: self.go({'first': 1, 'prev': self.page - 1, 'next': self.page + 1, 'last': self.pages} [k]))
            self.links[key] = label
        PageBar.bars.add(self); self.colors()
    def colors(self):
        # link color as on the network pages (after a theme change too); the page text in the theme's text color
        try:
            link = '#8dc9ff' if PAGE == '#171b21' else '#1f6fb2'
            for key, label in self.links.items():
                label.configure(fg=TEXT if key == 'info' else link, bg=self.cget('bg'))
        except tk.TclError: pass
    def go(self, page):
        page = max(1, min(int(page), self.pages))
        if page != self.page: self.page = page; self.on_change()
    def first(self): self.page = 1
    def set_total(self, total):
        self.total = total = max(0, int(total)); self.pages = max(1, -(-total // self.per_page))
        self.page = max(1, min(self.page, self.pages))
        first = (self.page - 1) * self.per_page + 1 if total else 0
        last = min(total, self.page * self.per_page)
        info = (f'Page {self.page} of {self.pages} ({total:,} {self.noun})' if self.compact else
            f'Page {self.page} of {self.pages} ({first:,}-{last:,} of {total:,})')
        self.links['info'].configure(text=info)
        for key, shown_ in (('first', self.page > 1), ('prev', self.page > 1), ('next', self.page < self.pages), ('last', self.page < self.pages)):
            if shown_: self.links[key].grid()
            else: self.links[key].grid_remove()
        self.colors()
        return (self.page - 1) * self.per_page
class HomePage(tk.Frame):
    def __init__(self, p, a):
        super().__init__(p, bg=PAGE); self.a = a
        # Centered headline; position_headline moves it left only if it would reach the task column.
        self.title_label = tk.Label(self, text=APP_NAME, bg=PAGE, fg=TITLE_FG, font=a.home_font)
        self.title_label.place(relx=.5, rely=.34, anchor='center')
        self.subtitle_label = tk.Label(self, text='Use the navigation buttons to enter, search,\nedit, and review records.', bg=PAGE, fg=TEXT, font=a.subtitle_font, justify='center')
        self.subtitle_label.place(relx=.5, rely=.34, y=px(80), anchor='n')
        # Edit Tabs at the top left, like Edit Page on other tabs.
        self.names_button = ttk.Button(self, text='Edit Tabs', style='Small.TButton', command=lambda: NameEditorDialog(a, a, 'tab'))
        self.names_button.place(x=px(24), y=px(18), anchor='nw')
        page_button(self.names_button, 'home.edit_tabs')
        # Rights line bottom left; Commercial license reminders at the top (empty while valid).
        self.license_banner = tk.Label(self, text='', bg=PAGE, fg=TITLE_FG, font=(INPUT_FONT, 11, 'bold'), justify='center', wraplength=px(620))
        # Placed by position_headline between Edit Tabs and the task column.
        self.license_banner_shown = bool(network)
        self.rights_label = tk.Label(self, text=RIGHTS_STATEMENT, bg=PAGE, fg=TEXT, font=(INPUT_FONT, 10), justify='left', anchor='w', wraplength=px(640))
        self.rights_label.place(x=px(24), rely=1.0, y=-px(14), anchor='sw')
        self.right = tk.Frame(self, bg=PAGE, width=px(350))
        self.right.pack(side='right', fill='y', padx=(0, px(3)), pady=px(18))
        self.right.pack_propagate(False)
        head = tk.Frame(self.right, bg=PAGE); head.pack(fill='x', pady=(0, px(8)))
        page_button(ttk.Button(head, text='Add Task', style='Small.TButton', command=lambda: TaskDialog(a, parent=self.winfo_toplevel())), 'home.add_task').pack(side='right')
        self.show_done = False
        self.done_button = ttk.Button(head, text='Show Completed', style='Small.TButton', command=self.toggle_done)
        self.done_button.pack(side='left'); page_button(self.done_button, 'home.show_completed')
        # 10 tasks a page; the page bar shows only when there are more
        self.task_pager = PageBar(self.right, HOME_PAGE_TASKS, self.task_page_changed, 'tasks', compact=True)
        self.task_area = tk.Frame(self.right, bg=PAGE); self.task_area.pack(fill='both', expand=True)
        self.canvas = tk.Canvas(self.task_area, bg=PAGE, highlightthickness=0, bd=0)
        self.scroll = ModernScrollbar(self.task_area, self.canvas.yview, width=12, track_color=PAGE)
        self.canvas.configure(yscrollcommand=self.scroll.set); self.items = tk.Frame(self.canvas, bg=PAGE)
        self.window = self.canvas.create_window((0, 0), window=self.items, anchor='nw')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.items.bind('<Configure>', self.update_scroll); self.canvas.bind('<Configure>', self.resize_items)
        self.canvas.bind('<MouseWheel>', self.wheel, add='+')
        self.items.bind('<MouseWheel>', self.wheel, add='+')
        self.bind('<Configure>', lambda e: self.after_idle(self.position_headline), add='+')
        self.right.bind('<Configure>', lambda e: self.after_idle(self.position_headline), add='+')
        self.refresh()
    def position_headline(self, event=None):
        try:
            width = self.winfo_width()
            column_left = self.right.winfo_x() if self.right.winfo_ismapped() else width; gap = px(24)
            # Title centered at 34% of the height, the instructions under it.
            below_title = self.title_label.winfo_reqheight() // 2 + px(16)
            # in a narrow window the instructions and the rights line wrap in the space beside the tasks
            room = max(px(140), column_left - 2 * gap)
            self.subtitle_label.configure(wraplength=room)
            self.rights_label.configure(wraplength=min(px(640), room))
            for label, y, anchor in ((self.title_label, 0, 'center'), (self.subtitle_label, below_title, 'n')):
                half = label.winfo_reqwidth() // 2; center = min(width // 2, column_left - gap - half)
                label.place(x=max(half, center), rely=.34, y=y, anchor=anchor, relx=0)
            if self.license_banner_shown:
                # The license reminder: centered in the space right of Edit Tabs, wrapped to fit that space.
                left = self.names_button.winfo_x() + self.names_button.winfo_reqwidth() + gap
                room = max(px(160), column_left - gap - left)
                self.license_banner.configure(wraplength=min(px(620), room))
                self.license_banner.place(x=left + room // 2, y=px(20), anchor='n', relx=0)
        except Exception: pass
    def resize_items(self, event):
        self.canvas.itemconfigure(self.window, width=event.width); self.update_scroll()
    def update_scroll(self, event=None):
        if not self.canvas.winfo_exists(): return
        self.canvas.update_idletasks(); bbox = self.canvas.bbox('all')
        self.canvas.configure(scrollregion=bbox)
        content_height = (bbox[3] - bbox[1]) if bbox else 0; viewport = max(1, self.canvas.winfo_height())
        overflow = content_height > viewport + 2
        if overflow:
            if not self.scroll.winfo_manager(): self.scroll.pack(side='right', fill='y', before=self.canvas)
            self.scroll.configure(cursor='hand2'); self.scroll.draw()
        else:
            if self.scroll.winfo_manager(): self.scroll.pack_forget()
            self.canvas.yview_moveto(0)
    def wheel(self, event):
        first, last = self.canvas.yview()
        if first <= 0 and last >= .999999: return None
        self.canvas.yview_scroll(-3 if event.delta > 0 else 3, 'units'); return 'break'
    def refresh(self):
        if not hasattr(self, 'items'): return
        for child in self.items.winfo_children(): child.destroy()
        self.right.configure(width=zoom_px(self, 350))
        # Open tasks, or after Show Completed only completed ones.
        rows = self.a.db.task_rows(status='done') if self.show_done else self.a.db.task_rows()
        start = self.task_pager.set_total(len(rows))
        if self.show_done:
            tk.Label(self.items, text=f'Completed ({len(rows)})', bg=PAGE, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'bold'), anchor='w').pack(fill='x', pady=(0, px(6)))
        for row in rows[start:start+HOME_PAGE_TASKS]: self.add_card(row)
        if self.task_pager.pages > 1:
            if not self.task_pager.winfo_manager():
                # above the tasks
                self.task_pager.pack(fill='x', pady=(0, px(6)), before=self.task_area)
        elif self.task_pager.winfo_manager(): self.task_pager.pack_forget()
        self.after_idle(self.update_scroll); self.after_idle(self.position_headline)
    def theme_colors(self): return (CARD, TEXT, EDGE)
    def toggle_done(self):
        self.show_done = not self.show_done
        self.done_button.configure(text='Show Open Tasks' if self.show_done else 'Show Completed')
        self.task_pager.first(); self.canvas.yview_moveto(0); self.refresh()
    def task_page_changed(self): self.canvas.yview_moveto(0); self.refresh()
    def mark_done(self, task_id):
        # Same conflict check and history entry as Task Details.
        current = self.a.db.task_row(task_id)
        if current is None or current['completed_at']:
            self.a.refresh_tasks()
            return messagebox.showinfo('Task', 'This task was already completed or removed.', parent=self.winfo_toplevel())
        self.a.db.complete_task(task_id)
        log_change(self.a.db, HOST_USER, None, 'tasks', task_id, 'completed', {}); self.a.refresh_tasks()
    def reopen(self, task_id):
        self.a.db.reopen_task(task_id)
        log_change(self.a.db, HOST_USER, None, 'tasks', task_id, 'reopened', {}); self.a.refresh_tasks()
    def add_card(self, row):
        # Card: border + 3 px accent line (salmon when overdue). Done tasks are muted with Reopen.
        bg, fg, border = self.theme_colors(); done = bool(row['completed_at']); overdue = task_is_overdue(row)
        muted = fg
        card = tk.Frame(self.items, bg=bg, highlightbackground=border, highlightthickness=1, cursor='hand2')
        card.pack(fill='x', pady=(0, px(8)))
        accent = tk.Frame(card, bg=SALMON if overdue else bg, height=zoom_px(self, 3)); accent.pack(fill='x')
        body = tk.Frame(card, bg=bg, padx=px(12), pady=px(9), cursor='hand2'); body.pack(fill='x')
        record = str(row['record_number'] or '').strip()
        # Record number labelled with its short report name.
        if record:
            tk.Label(body, text=f"{RL('record.record_number')} {record}", bg=bg, fg=muted, font=(INPUT_FONT, zoom_size(self, 11), 'bold'), anchor='w').pack(fill='x')
        text = ' '.join(str(row['description'] or '').split())
        preview = text if len(text) <= 125 else text[:122].rstrip() + '...'
        label = tk.Label(body, text=preview, bg=bg, fg=muted, font=(INPUT_FONT, zoom_size(self, 12)), wraplength=zoom_px(self, 290), justify='left', anchor='w', cursor='hand2')
        label.pack(fill='x', pady=(px(2), px(5)))
        # "Overdue" is written out too, so it does not rely on color.
        people = tk.Frame(body, bg=bg); people.pack(fill='x')
        if overdue:
            tk.Label(people, text='Overdue', bg=bg, fg=TITLE_FG, font=(INPUT_FONT, zoom_size(self, 10), 'bold'), anchor='e').pack(side='right', padx=(px(8), 0))
        tk.Label(people, text='Responsible: ' + task_responsible_text(row), bg=bg, fg=muted, font=(INPUT_FONT, zoom_size(self, 10)), anchor='w').pack(side='left', fill='x', expand=True)
        due = show_date(row['due_date'])
        tk.Label(body, text='Created: ' + display_task_time(row['created_at']) + ('   Due: ' + due if due else ''), bg=bg, fg=muted, font=(INPUT_FONT, zoom_size(self, 10)), anchor='w').pack(fill='x')
        if done:
            tk.Label(body, text='Completed: ' + display_task_time(row['completed_at']), bg=bg, fg=muted, font=(INPUT_FONT, zoom_size(self, 10)), anchor='w').pack(fill='x')
        # Buttons share the card width equally.
        bar = tk.Frame(body, bg=bg); bar.pack(fill='x', pady=(px(6), 0)); task_id = row['task_id']
        if done: buttons = [('Reopen', lambda t=task_id: self.reopen(t))]
        else:
            buttons = [('Edit', lambda t=task_id: TaskDialog(self.a, parent=self.winfo_toplevel(), task_id=t)), ('Done', lambda t=task_id: self.mark_done(t))]
        buttons.append(('Delete', lambda t=task_id: self.delete(t)))
        bar.grid_columnconfigure(tuple(range(len(buttons))), weight=1, uniform='home_task_actions')
        for column, (text, command) in enumerate(buttons):
            ttk.Button(bar, text=text, style='Small.TButton', command=command).grid(row=0, column=column, sticky='ew', padx=(0 if column == 0 else px(8), 0))
        for widget in (card, body, label):
            widget.bind('<Button-1>', lambda e, r=row: self.expand(r))
            widget.bind('<MouseWheel>', self.wheel, add='+')
    def expand(self, row): TaskDetailWindow(self.a, self.winfo_toplevel(), row)
    def delete(self, task_id):
        if messagebox.askyesno('Delete Task', 'Delete this task?', parent=self, default='no'):
            delete_task_logged(self.a.db, task_id); self.a.refresh_tasks()

# Read-only task view with Edit / Done / Reopen.
class TaskDetailWindow(tk.Toplevel):
    def __init__(self, a, parent, row):
        super().__init__(parent); self.withdraw(); self.a = a; self.row = row
        record = str(row['record_number'] or '').strip()
        self.title('Task Details - ' + record if record else 'Task Details'); self.configure(bg=CARD)
        self.transient(parent)
        self.body = body = tk.Frame(self, bg=CARD, padx=px(26), pady=px(22))
        body.pack(fill='both', expand=True)
        # Packed bottom-up so only the description shrinks when the window gets smaller.
        done = bool(row['completed_at'])
        buttons = ([('Reopen', self.reopen)] if done else [('Edit', self.edit), ('Done', self.mark_done)]) + [('Delete', self.delete_task), ('Close', self.destroy)]
        bar = tk.Frame(body, bg=CARD); bar.pack(side='bottom', fill='x')
        bar.grid_columnconfigure(tuple(range(len(buttons))), weight=1, uniform='task_detail_actions')
        for column, (text, command) in enumerate(buttons):
            ttk.Button(bar, text=text, style='Action.TButton', command=command).grid(row=0, column=column, sticky='ew', padx=(0 if column == 0 else px(8), 0))
        meta = 'Created: ' + display_task_time(row['created_at']) + (('   Due: ' + show_date(row['due_date'])) if row['due_date'] else '') + (('   Completed: ' + display_task_time(row['completed_at'])) if row['completed_at'] else '')
        self.meta_label = tk.Label(body, text=meta, bg=CARD, fg=TEXT, font=(INPUT_FONT, 11), anchor='w', justify='left', wraplength=px(560))
        self.meta_label.pack(side='bottom', fill='x', pady=(px(8), px(10)))
        people = tk.Frame(body, bg=CARD); people.pack(side='bottom', fill='x', pady=(px(8), px(2)))
        self.overdue_label = None
        if task_is_overdue(row):
            self.overdue_label = tk.Label(people, text='Overdue', bg=CARD, fg=TITLE_FG, font=(INPUT_FONT, 11, 'bold'), anchor='e')
            self.overdue_label.pack(side='right', anchor='n', padx=(px(8), 0))
        self.people_label = tk.Label(people, text='Responsible: ' + task_responsible_text(row), bg=CARD, fg=TEXT, font=(INPUT_FONT, 11), anchor='w', justify='left', wraplength=px(560))
        self.people_label.pack(side='left', fill='x', expand=True)
        if record:
            tk.Label(body, text=f"{RL('record.record_number')} {record}", bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').pack(side='top', fill='x', pady=(0, px(10)))
        # Read-only, wrapped description with a scrollbar when needed.
        desc = tk.Frame(body, bg=CARD); desc.pack(side='top', fill='both', expand=True)
        self.desc_text = tk.Text(desc, bg=CARD, fg=TEXT, font=a.field_font, relief='flat', bd=0, highlightthickness=0, wrap='word', width=40, height=6, padx=0, pady=0, cursor='arrow', takefocus=0)
        self.desc_scroll = ModernScrollbar(desc, self.desc_text.yview, width=12, track_color=CARD)
        self.desc_text.configure(yscrollcommand=self.desc_scroll_set)
        self.desc_scroll.pack(side='right', fill='y', padx=(px(8), 0))
        self.desc_text.pack(side='left', fill='both', expand=True)
        self.desc_text.card_text = True; self.desc_text.insert('1.0', row['description'] or '')
        self.desc_text.configure(state='disabled')
        self.desc_text.bind('<MouseWheel>', self.desc_wheel)
        self.desc_scroll.bind('<MouseWheel>', self.desc_wheel)
        body.bind('<Configure>', self.rewrap, add='+')
        # At least 620 x 360 (scaled); minimum fits the buttons plus two description lines.
        self.update_idletasks(); line = tkfont.Font(font=a.field_font).metrics('linespace')
        pad_w = 2 * px(26)
        min_w = max(bar.winfo_reqwidth() + pad_w, px(360))
        min_h = self.winfo_reqheight() - self.desc_text.winfo_reqheight() + 2 * line
        w, h = px_size(self, 620, 360)
        self.minsize(min(min_w, screen_w(self) - 40), min(min_h, screen_h(self) - 80))
        self.geometry(f'{max(w,min_w)}x{max(h,min_h)}')
        a.center_window(self, parent=parent); a.finish_child_window(self)
    def network_changed(self, who, when):
        network_banner(self.body, network_change_text(who, when, 'task', view_only=True), self.reload_from_network, before=self.body.winfo_children()[0])
    def reload_from_network(self):
        row = self.a.db.task_row(self.row['task_id']); parent = self.master; self.destroy()
        if row is not None: TaskDetailWindow(self.a, parent, row)
    def mark_done(self):
        current = self.a.db.task_row(self.row['task_id'])
        if current is None or current['completed_at']:
            self.a.refresh_tasks(); self.destroy()
            return messagebox.showinfo('Task', 'This task was already completed or removed.', parent=self.a)
        self.a.db.complete_task(self.row['task_id'])
        log_change(self.a.db, HOST_USER, None, 'tasks', self.row['task_id'], 'completed', {})
        self.a.refresh_tasks(); self.destroy()
    def reopen(self):
        self.a.db.reopen_task(self.row['task_id'])
        log_change(self.a.db, HOST_USER, None, 'tasks', self.row['task_id'], 'reopened', {})
        self.a.refresh_tasks(); self.destroy()
    def desc_scroll_set(self, first, last):
        # Thumb only when the text overflows; the scrollbar keeps its space so text does not re-wrap.
        self.desc_scroll.set(first, last)
        if float(first) <= 0 and float(last) >= 0.999999: self.desc_scroll.delete('all')
    def desc_wheel(self, event):
        first, last = self.desc_text.yview()
        if first <= 0 and last >= .999999: return 'break'
        self.desc_text.yview_scroll(-2 if event.delta > 0 else 2, 'units'); return 'break'
    def rewrap(self, event=None):
        # Wrap the responsible and date lines to the window width.
        width = max(50, (event.width if event else self.body.winfo_width()) - 2 * px(26))
        self.meta_label.configure(wraplength=width)
        self.people_label.configure(wraplength=max(50, width - (self.overdue_label.winfo_reqwidth() + px(8) if self.overdue_label else 0)))
    def delete_task(self):
        if messagebox.askyesno('Delete Task', 'Delete this task?', parent=self, default='no'):
            delete_task_logged(self.a.db, self.row['task_id']); self.a.refresh_tasks(); self.destroy()
    def edit(self): self.destroy(); TaskDialog(self.a, parent=self.master, task_id=self.row['task_id'])

def display_task_time(value):
    try: return date_time_text(datetime.fromisoformat(str(value)))
    except Exception: return str(value or '')

# New organization or contact form.
class EntityForm(ScrollPage):
    def __init__(self, p, a, kind, on_saved=None, close_command=None):
        # on_saved: in its own window for one new entry (NewEntityWindow), otherwise the tab
        self.on_saved = on_saved
        tab = 'tab.organization' if kind == 'organizations' else 'tab.contact'
        group = 'organization' if kind == 'organizations' else 'contact'
        super().__init__(p, L(tab)); name_text(self.title_label, tab); self.a = a; self.kind = kind
        self.v = {}
        if on_saved is None:
            page_button(ttk.Button(self.card, text='Edit Page', style='Small.TButton', command=lambda: NameEditorDialog(a, self.winfo_toplevel(), group)), f'{group}.edit_page').place(relx=0.0, y=0, anchor='nw')
        keys = (['name', 'contact_first_name', 'contact_last_name'] if kind == 'organizations' else ['name', 'first_name', 'last_name']) + ['address', 'city', 'state_province', 'postal_code', 'email', 'mobile_phone', 'fixed_phone', 'fax', 'notes']
        for i, k in enumerate(keys, 1):
            label = self.label(group + '.' + k, i)
            if k == 'notes':
                w = LocalScrollText(self.card, self.a.input_font, height=5, width=60)
                w.grid(row=i, column=1, sticky='nsew', pady=px(5)); self.v[k] = w
            else:
                v = tk.StringVar(); self.v[k] = v
                w = ttk.Entry(self.card, textvariable=v, width=60)
                w.grid(row=i, column=1, sticky='ew', pady=px(5))
            hide_row(group + '.' + k, label, w)
        r = len(keys) + 1; bar = tk.Frame(self.card, bg=CARD)
        bar.grid(row=r, column=0, columnspan=3, pady=px(20))
        ttk.Button(bar, text='Save' if on_saved else 'Save and New', style='Action.TButton', command=self.save).pack(side='left', padx=px(18))
        ttk.Button(bar, text='Cancel' if on_saved else 'Close', style='Action.TButton', command=close_command or (lambda: a.show('home'))).pack(side='left', padx=px(18))
    def label(self, field_id, r):
        w = name_text(tk.Label(self.card, bg=CARD, fg=TEXT, font=self.a.field_font, anchor='e'), field_id)
        w.grid(row=r, column=0, sticky='e', padx=(0, px(20)), pady=px(5)); return w
    def save(self):
        try:
            data = {k: (v.get('1.0', 'end-1c').strip() if isinstance(v, LocalScrollText) else v.get().strip()) or None for k, v in self.v.items()}
            data = entity_from_form(self.kind, data)  # a name is required, said in words
            new_id = self.a.db.insert(self.kind, data)
            log_change(self.a.db, HOST_USER, None, self.kind, new_id, 'new', {k: v for k, v in data.items() if v})
            if self.on_saved: return self.on_saved(new_id)
            for v in self.v.values(): v.delete('1.0', 'end') if isinstance(v, LocalScrollText) else v.set('')
            self.card.focus_set(); self.a.refresh_deferred(self.kind)
        except Exception as e: messagebox.showerror('Save', str(e), parent=self.winfo_toplevel())
def entity_name_parts(kind, text):
    # A typed name as the fields of a new entry. A person ("Maria Lopez" or "Lopez, Maria") gets first and last name when
    # the page has First Name rows; anything else (and every organization) goes in the name row.
    text = ' '.join(str(text).split())
    if kind == 'contacts' and L('contact.first_name').casefold() == 'first name' and not any(ch.isdigit() for ch in text):
        last, comma, first = text.partition(',')
        if comma and last.strip() and first.strip():
            return {'first_name': first.strip(), 'last_name': last.strip()}
        words = text.split(' ')
        if not comma and len(words) > 1: return {'first_name': ' '.join(words[:-1]), 'last_name': words[-1]}
    return {'name': text}
class NewEntityWindow(tk.Toplevel):
    # A new organization or contact typed in Sample Entry: the form with the name filled in. new_id: the saved one, or None.
    @classmethod
    def ask(cls, a, parent, kind, name):
        win = cls(a, parent, kind, name); parent.wait_window(win); return win.new_id
    def __init__(self, a, parent, kind, name):
        super().__init__(parent); self.withdraw(); self.a = a; self.new_id = None
        self.title(f'New {L("tab.organization" if kind == "organizations" else "tab.contact")}')
        self.configure(bg=PAGE); self.transient(parent)
        self.form = EntityForm(self, a, kind, on_saved=self.saved, close_command=self.destroy)
        self.form.pack(fill='both', expand=True)
        for k, value in entity_name_parts(kind, name).items(): self.form.v[k].set(value)
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        a.apply_widget_fonts(self); width, height = child_size(a, 1000, 780)
        a.center_window(self, parent=parent, width=width, height=height); a.finish_child_window(self)
        self.grab_set(); self.focus_force()
    def saved(self, new_id): self.new_id = new_id; self.destroy()

# Employees tab: add, rename and archive employees.
class EmployeeForm(ScrollPage):
    def __init__(self, p, a):
        super().__init__(p, L('tab.employee')); name_text(self.title_label, 'tab.employee'); self.a = a
        self.v = tk.StringVar()
        tk.Label(self.card, text='Employee Name', bg=CARD, fg=TEXT, font=a.field_font).grid(row=1, column=0, sticky='e', padx=(0, px(20)), pady=px(6))
        controls = tk.Frame(self.card, bg=CARD)
        controls.grid(row=1, column=1, columnspan=2, sticky='ew', pady=px(6))
        controls.grid_columnconfigure(0, weight=1)
        self.entry = ttk.Entry(controls, textvariable=self.v)
        self.entry.grid(row=0, column=0, sticky='ew', padx=(0, px(12)))
        ttk.Button(controls, text='Save and New', style='Action.TButton', command=self.save).grid(row=0, column=1, sticky='ew', padx=(0, px(12)))
        ttk.Button(controls, text='Close', style='Action.TButton', command=lambda: a.show('home')).grid(row=0, column=2, sticky='ew')
        # no "Employees" title above the list
        area = tk.Frame(self.card, bg=CARD)
        area.grid(row=3, column=0, columnspan=3, sticky='nsew', pady=(px(18), 0))
        self.card.grid_rowconfigure(3, weight=1)
        cols = ('employee_id', 'employee_name', 'status')
        self.tree = ttk.Treeview(area, columns=cols, show='headings', selectmode='browse', height=13)
        for key, label, width in (('employee_id', 'Employee ID', 110), ('employee_name', 'Employee Name', 410), ('status', 'Status', 125)):
            self.tree.heading(key, text=label, anchor='w')
            self.tree.column(key, width=px(width), anchor='w', stretch=(key == 'employee_name'))
        self.scroll = ModernScrollbar(area, self.tree.yview, width=12, track_color=CARD)
        self.tree.configure(yscrollcommand=self.scroll.set)
        self.scroll.pack(side='right', fill='y'); self.tree.pack(side='left', fill='both', expand=True)
        self.tree.bind('<Double-1>', lambda e: self.toggle_selected())
        bar = tk.Frame(self.card, bg=CARD)
        bar.grid(row=4, column=0, columnspan=3, sticky='ew', pady=(px(10), 0))
        page_button(ttk.Button(bar, text='Archive / Unarchive Selected', style='Action.TButton', command=self.toggle_selected), 'employee.archive').pack(side='left', padx=(0, px(10)))
        page_button(ttk.Button(bar, text='Delete Employee', style='Action.TButton', command=self.delete_selected), 'employee.delete').pack(side='left')
        self.count = tk.Label(bar, bg=CARD, fg=TEXT, font=a.field_font); self.count.pack(side='right')
        self.refresh()
    def save(self):
        name = self.v.get().strip()
        if not name: return messagebox.showerror('Employee', 'Employee Name is required.')
        if self.a.db.q('SELECT 1 FROM employees WHERE employee_name=?', (name,)):
            return messagebox.showerror('Employee', f'An employee named {name} already exists.')
        try:
            self.a.db.add_employee(name)
            self.v.set(''); self.a.refresh_deferred('employees'); self.entry.focus_set()
        except Exception as e: messagebox.showerror('Employee', str(e))
    def refresh(self):
        if not hasattr(self, 'tree'): return
        selected = self.tree.selection(); selected_id = selected[0] if selected else None
        self.tree.delete(*self.tree.get_children()); rows = self.a.db.employee_rows()
        for r in rows:
            iid = str(r['employee_id'])
            self.tree.insert('', 'end', iid=iid, values=(r['employee_id'], r['employee_name'], 'Active' if r['active'] else 'Archived'), tags=('active' if r['active'] else 'archived',))
        self.tree.tag_configure('active', foreground=INPUT_FG)
        self.tree.tag_configure('archived', foreground='#9a4a4a')
        if selected_id and self.tree.exists(selected_id):
            self.tree.selection_set(selected_id); self.tree.focus(selected_id); self.tree.see(selected_id)
        self.count.configure(text=f'{len(rows):,} Employees')
    def delete_selected(self):
        selected = self.tree.selection()
        if not selected: return messagebox.showinfo('Employee', 'Select an employee first.')
        employee_id = int(selected[0])
        row = next((r for r in self.a.db.employee_rows() if int(r['employee_id']) == employee_id), None)
        if row is None: return
        name = str(row['employee_name'])
        if not messagebox.askyesno('Delete Employee', f'Delete {name}?\n\n{record_noun()}s assigned to this employee will be changed to Unassigned. The employee will also be removed from tasks.', parent=self, default='no'):
            return
        accounts = self.a.db.network_names(employee_id)
        record_count, task_count = self.a.db.delete_employee(employee_id); self.end_network_sessions(accounts)
        self.a.refresh_all()
        messagebox.showinfo('Delete Employee', f'{name} was deleted.\n{record_count} {record_noun().lower()}(s) changed to Unassigned.\n{task_count} task(s) changed to Unassigned.', parent=self)
    def toggle_selected(self):
        selected = self.tree.selection()
        if not selected: return messagebox.showinfo('Employee', 'Select an employee first.')
        employee_id = int(selected[0])
        row = next((r for r in self.a.db.employee_rows() if int(r['employee_id']) == employee_id), None)
        if row is None: return
        self.a.db.set_employee_active(employee_id, not bool(row['active']))
        if row['active']: self.end_network_sessions(self.a.db.network_names(employee_id))
        self.a.refresh_deferred('employees')
    def end_network_sessions(self, usernames):
        # An archived or deleted employee is logged out of the network pages and cannot log in again.
        server = getattr(self.a, 'network_server', None)
        for name in usernames if server else ():
            server.end_user_sessions(name)
            LOG.info('Network user %s logged out: the employee was archived or deleted', name)

# Sample Entry form, also used for Sample Edit (with task cards and Add Task).
class SaveStopped(Exception): pass  # the person answered No to a question during Save (say_not_saved)
class RecordForm(ScrollPage):
    def __init__(self, p, a, edit=False, close_command=None, popup=False):
        self.close_command = close_command; self.popup = popup
        self.lookup_rows = {'organization': [], 'contact': []}
        self.lookup_before = {}  # the last clinic / owner chosen, back when a new name is not added
        # Log Edit ...
        super().__init__(p, f'{record_noun()} Edit' if edit else L('tab.record_entry')); self.a = a
        self.edit = edit
        if not edit: name_text(self.title_label, 'tab.record_entry')
        self.names_button = None
        self.v = {}; self.w = {}; self.key = None; self.organization_id = None; self.contact_id = None; r = 1
        if not edit:
            self.header_button = ttk.Button(self.card, text='Open New Window', style='Small.TButton', command=lambda: RecordEntryWindow(a))
            self.header_button.place(relx=1.0, y=0, anchor='ne')
            page_button(self.header_button, 'record.open_window')
            if not popup:
                self.names_button = ttk.Button(self.card, text='Edit Page', style='Small.TButton', command=lambda: NameEditorDialog(a, self.winfo_toplevel(), 'record'))
                # Choices for the list rows (see Editable lists).
                self.lists_button = ttk.Button(self.card, text='Edit Lists', style='Small.TButton', command=lambda: ListEditorDialog(a, self.winfo_toplevel(), on_breeds=self.refresh_subcategories))
                page_button(self.names_button, 'record.edit_page', self.place_header_buttons)
                page_button(self.lists_button, 'record.edit_lists', self.place_header_buttons)
                self.place_header_buttons()
        else:
            self.add_task_button = self.header_button = ttk.Button(self.card, text='Add Task', style='Small.TButton', command=self.add_record_task)
            self.add_task_button.place(relx=1.0, y=0, anchor='ne')
            page_button(self.add_task_button, 'record_edit.add_task')
            # Task cards sit between the title and Add Task, only when the record has tasks.
            self.task_area = tk.Frame(self.card, bg=CARD, width=px(258), height=px(66))
            self.task_area.pack_propagate(False); self.task_area_visible = False
            self.card.bind('<Configure>', self.layout_task_area, add='+')
        for lab, k, vals in [('Accession No.', 'record_number', None), ('Reported Date', 'completed_date', None), ('Received Date', 'received_date', None), ('Responsible', 'responsible', []), ('Status', 'status', STATUS), ('Test Type', 'record_type', [])]:
            self.field(lab, k, r, vals); r += 1
            if k == 'record_type': r = self.make_more_types(r)  # more Test Types under it
        for row, k in ((2, 'completed_date'), (3, 'received_date')):
            calendar = ttk.Button(self.card, text='Calendar', style='Small.TButton', command=lambda k=k: DatePicker(self, lambda x: self.v[k].set(x)))
            calendar.grid(row=row, column=2, padx=(px(14), 0), pady=px(3)); hide_row('record.' + k, calendar)
            page_button(calendar, 'record.calendar', refresh_row_visibility)  # one tick box for both
        for kind in ('organization', 'contact'): self.lookup(L('record.' + kind), kind, r); r += 1
        # the rows in STYLE_FIELDS are a dropdown, a box with a scroll bar (1-3 rows) or one line, as set in
        # Edit Page (restyle() rebuilds them after Edit Page is saved)
        self.style_slots = {}
        for k in ('subject_name', 'category', 'subcategory', 'field_01', 'field_02', 'field_03', 'field_04', 'field_05', 'field_06', 'field_07',
            'field_08', 'field_09', 'field_10', 'notes'):
            if 'record.' + k in STYLE_FIELDS: self.style_slots[k] = r; self.styled(k, r)
            else:
                self.field(DISPLAY_DEFAULTS['record.'+k][0], k, r, list_choices('record.category') if k == 'category' else [])
            r += 1
        bar = tk.Frame(self.card, bg=CARD); bar.grid(row=r, column=0, columnspan=3, pady=px(20))
        if edit:
            ttk.Button(bar, text='Save Changes', style='Action.TButton', command=self.save_edit).pack(side='left', padx=px(15))
            page_button(ttk.Button(bar, text=f'Delete {record_noun()}', style='Action.TButton', command=self.delete), 'record_edit.delete').pack(side='left', padx=px(15))
            ttk.Button(bar, text='Close', style='Action.TButton', command=self.close_form).pack(side='left', padx=px(15))
        else:
            ttk.Button(bar, text='Save and New', style='Action.TButton', command=self.save_new).pack(side='left', padx=px(18))
            ttk.Button(bar, text='Close', style='Action.TButton', command=self.close_form).pack(side='left', padx=px(18))
        self.bind_text_traversal(); self.bind('<Destroy>', self.cleanup_pending_jobs, add='+'); self.reset()
        self.refresh_lists(); RecordForm.instances.add(self)
    def place_header_buttons(self):
        # Edit Page and Edit Lists at the top left; Edit Lists takes Edit Page's place when that is hidden.
        names, lists = self.names_button, self.lists_button
        try:
            names.place_forget(); lists.place_forget()
            if not button_hidden(names): names.place(relx=0.0, y=0, anchor='nw')
            if not button_hidden(lists):
                if button_hidden(names): lists.place(in_=self.card, relx=0.0, x=0, rely=0, y=0, anchor='nw')
                else: lists.place(in_=names, relx=1.0, x=px(10), rely=0, y=0, anchor='nw')
        except tk.TclError: pass
    # ---- several Test Types: the Test Type box, then one box (with Remove) per added Test Type, made with
    # Add Test Type beside the first box; at most MAX_TEST_TYPES ----
    def make_more_types(self, r):
        self.more_types = []
        self.add_type_button = name_text(ttk.Button(self.card, style='Small.TButton', command=self.choose_test_type), 'record.record_type', 'Add {}')
        self.add_type_button.grid(row=r - 1, column=2, padx=(px(14), 0), pady=px(3))
        self.more_types_frame = tk.Frame(self.card, bg=CARD)
        self.more_types_frame.grid(row=r, column=1, sticky='ew')
        hide_row('record.record_type', self.add_type_button, self.more_types_frame)
        page_button(self.add_type_button, 'record.add_type', relayout=refresh_row_visibility)
        return r + 1
    def choose_test_type(self):
        # Add Test Type opens a window to choose one (only Test Types the sample does not have yet); an
        # empty first Test Type box is filled, otherwise it is listed under it with a Remove button. No empty rows.
        TT = L('record.record_type'); parent = self.winfo_toplevel()
        try: have = self.test_types()
        except ValueError: have = []
        if len(have) >= MAX_TEST_TYPES:
            return messagebox.showinfo(TT, f'A {record_noun().lower()} can have at most {MAX_TEST_TYPES} {TT}s.', parent=parent)
        picked = pick_test_type(self.a, parent, have, f'{TT} to add:')
        if not picked: return
        if not self.get('record_type'): self.set('record_type', picked)
        else: self.add_type_box(picked)
        self.note_type_analytes(picked)
    def add_type_box(self, value):
        # One more Test Type, shown (not typed: Remove and Add Test Type change it)
        if not str(value or '').strip(): return
        holder = tk.Frame(self.more_types_frame, bg=CARD); holder.pack(fill='x', pady=(0, px(5)))
        var = tk.StringVar(value=value)
        box = ttk.Entry(holder, textvariable=var, state='readonly', font=self.a.input_font)
        box.pack(side='left', fill='x', expand=True)
        ttk.Button(holder, text='Remove', style='Small.TButton', command=lambda: self.remove_type_box(holder)).pack(side='left', padx=(px(8), 0))
        self.more_types.append((holder, var, box)); self.a.apply_widget_fonts(holder)
    def remove_type_box(self, holder):
        self.more_types = [x for x in self.more_types if x[0] is not holder]
        try: holder.destroy()
        except tk.TclError: pass
        self.shrink_type_frame()
    def clear_type_boxes(self):
        for holder, _, _ in getattr(self, 'more_types', []):
            try: holder.destroy()
            except tk.TclError: pass
        self.more_types = []; self.shrink_type_frame()
    def shrink_type_frame(self):
        # a frame keeps its size when its last box is taken away (an empty gap under the Test Type):
        # back to (almost) nothing when no added Test Type is left
        frame = self.__dict__.get('more_types_frame')
        if frame is None or self.more_types: return
        try: frame.configure(width=1, height=1)
        except tk.TclError: pass
    def test_types(self):
        # The form's Test Types in order (blank boxes and repeats left out); ValueError past the limit.
        return check_test_types([self.get('record_type')] + [var.get() for _, var, _ in getattr(self, 'more_types', [])])
    def styled(self, k, r):
        # one Edit Page row in its chosen style
        field_id = 'record.' + k; dropdown, rows = field_style(field_id)
        caption = DISPLAY_DEFAULTS[field_id][0]
        if dropdown: self.field(caption, k, r, list_choices(field_id))
        elif rows:
            self.text(caption, k, r, rows); self.v[k].bind('<Tab>', self.focus_next)
            self.v[k].bind('<Shift-Tab>', self.focus_previous)
        else: self.field(caption, k, r, None)
        self.style_now = getattr(self, 'style_now', {}); self.style_now[k] = (dropdown, rows)
        # the row's own widgets (also when the row is hidden, so restyle() can replace them)
        self.style_widgets = getattr(self, 'style_widgets', {})
        self.style_widgets[k] = [self.row_label, self.w[k] if k in self.w else self.v[k]]
    def restyle(self):
        # after Edit Page: rows whose style changed are built again; what was typed stays
        # the old widgets are found through style_widgets (a hidden row is not in grid_slaves); the new ones take the old ones' place in the Tab order and get the zoomed font
        rebuilt = False
        if self.edit: self.title_label.configure(text=f'{record_noun()} Edit')
        for k, r in getattr(self, 'style_slots', {}).items():
            if self.style_now.get(k) == field_style('record.' + k): continue
            value = self.get(k); old = [w for w in self.style_widgets.get(k, []) if w.winfo_exists()]
            self.w.pop(k, None); self.v.pop(k, None)
            self.styled(k, r); anchor = old[-1] if old else None
            for widget in self.style_widgets[k]:
                if anchor is not None: widget.lift(aboveThis=anchor)
                anchor = widget
            for widget in old: widget.destroy()
            self.set(k, value); rebuilt = True
        if rebuilt: self.a.apply_widget_fonts(self.card)
        self.apply_lists()
    instances = weakref.WeakSet()  # open Sample Entry/Edit forms, for Edit Lists
    def apply_lists(self):
        # Apply edited lists; typed values stay.
        for k in record_list_rows():
            w = self.w.get(k)
            if w is not None:
                w.configure(values=self.a.db.listed_record_types() if k == 'record_type' else list_choices('record.' + k))
    def lab(self, t, r, field_id=None):
        w = tk.Label(self.card, text=t, bg=CARD, fg=TEXT, font=self.a.field_font, anchor='e')
        w.grid(row=r, column=0, sticky='e', padx=(0, px(20)), pady=px(5))
        if field_id in DISPLAY_DEFAULTS: name_text(w, field_id)
        self.row_label = w; return w
    def field(self, t, k, r, vals):
        self.lab(t, r, 'record.' + k); v = tk.StringVar(); self.v[k] = v
        if vals is None: w = ttk.Entry(self.card, textvariable=v, width=60)
        else:
            w = ttk.Combobox(self.card, textvariable=v, values=vals, width=57, state='normal')
            if k != 'subcategory': w.bind('<KeyRelease>', lambda e, w=w: self.prefix(w))
            else:
                w.bind('<KeyRelease>', self.schedule_subcategory_lookup)
                w.bind('<Return>', self.commit_subcategory); w.bind('<Tab>', self.commit_subcategory)
                w.bind('<Control-Key-1>', self.start_custom_subcategory)
                w.bind('<Escape>', self.cancel_custom_subcategory)
        w.grid(row=r, column=1, sticky='ew', pady=px(5)); self.w[k] = w
        # ask to add a new value (when that list asks); Test Type: analytes note
        if k in record_list_rows():
            for sequence in ('<<ComboboxSelected>>', '<Return>'):
                w.bind(sequence, lambda e, k=k: self.commit_list_value(k), add='+')
            w.bind('<FocusOut>', lambda e, k=k, w=w: self.after(40, lambda: self.left_list_row(k, w)), add='+')
        if k == 'responsible':
            for sequence in ('<<ComboboxSelected>>', '<Return>'):
                w.bind(sequence, lambda e: self.commit_responsible(), add='+')
            w.bind('<FocusOut>', lambda e, w=w: self.after(40, lambda: self.left_list_row('responsible', w)), add='+')
        hide_row('record.' + k, self.row_label, w)
        # No Edit button on the Breed row: Edit Lists opens the Breed List.
        if isinstance(w, ttk.Combobox): self.configure_combobox(w)
    def text(self, t, k, r, h):
        self.lab(t, r, 'record.' + k); w = LocalScrollText(self.card, self.a.input_font, height=h, width=60)
        w.grid(row=r, column=1, sticky='nsew', pady=px(5)); self.v[k] = w
        hide_row('record.' + k, self.row_label, w)
    def lookup(self, t, k, r):
        self.lab(t, r, 'record.' + k); v = tk.StringVar(); self.v[k] = v
        w = ttk.Combobox(self.card, textvariable=v, width=57, state='normal')
        w.grid(row=r, column=1, sticky='ew', pady=px(5))
        w.bind('<KeyRelease>', lambda e, k=k, w=w: self.schedule_lookup(k, w, e))
        w.bind('<<ComboboxSelected>>', lambda e, k=k, w=w: self.lookup_selected(k, w))
        w.bind('<Return>', lambda e, k=k, w=w: self.commit_lookup(k, w, e))
        w.bind('<Tab>', lambda e, k=k, w=w: self.commit_lookup(k, w, e)); self.w[k] = w
        w.bind('<FocusOut>', lambda e, k=k, w=w: self.after(40, lambda: self.left_list_row(k, w)), add='+')
        self.configure_combobox(w)
        page_button(ttk.Button(self.card, text='Find', style='Small.TButton', command=lambda k=k: self.find(k)), 'record.find').grid(row=r, column=2, padx=(px(14), 0), pady=px(3))
    def configure_combobox(self, w):
        w.bind('<MouseWheel>', self.combo_page_wheel, add='+')
        w.bind('<FocusIn>', lambda e: self.clear_combo_highlights(e.widget), add='+')
        w.bind('<FocusOut>', lambda e: self.after_idle(lambda widget=e.widget: self.clear_combo_selection(widget)), add='+')
        w.bind('<<ComboboxSelected>>', lambda e: self.after_idle(lambda widget=e.widget: self.clear_combo_selection(widget)), add='+')
    def combo_page_wheel(self, event): self.a.mousewheel_page(event); return 'break'
    def clear_combo_selection(self, w):
        try: w.selection_clear()
        except Exception: pass
    def clear_combo_highlights(self, current=None):
        for widget in self.w.values():
            if isinstance(widget, ttk.Combobox) and widget is not current: self.clear_combo_selection(widget)
    def cleanup_pending_jobs(self, event=None):
        if event is not None and event.widget is not self: return
        for job in list(getattr(self, 'lookup_jobs', {}).values()):
            try: self.after_cancel(job)
            except Exception: pass
        getattr(self, 'lookup_jobs', {}).clear()
        for name in ('subcategory_lookup_job',):
            job = getattr(self, name, None)
            if job:
                try: self.after_cancel(job)
                except Exception: pass
                setattr(self, name, None)
    def cancel_lookup_job(self, k):
        if not hasattr(self, 'lookup_jobs'): return
        old = self.lookup_jobs.pop(k, None)
        if old:
            try: self.after_cancel(old)
            except Exception: pass
    def lookup_selected(self, k, w):
        self.cancel_lookup_job(k); self.after_idle(lambda k=k, w=w: self.capture_lookup_selection(k, w))
    def normalized_lookup_text(self, value): return ' '.join(str(value or '').split()).casefold()
    def capture_lookup_selection(self, k, w):
        if not w.winfo_exists(): return
        text = w.get().strip(); index = w.current(); rows = self.lookup_rows.get(k, [])
        row = rows[index] if 0 <= index < len(rows) else None
        if row is None:
            exact = [r for r in rows if self.normalized_lookup_text(self.disp(r)) == self.normalized_lookup_text(text)]
            if len(exact) == 1: row = exact[0]
        if row is not None:
            setattr(self, k + '_id', int(row[0])); canonical = self.disp(row)
            setattr(self, k + '_selected_text', canonical); w.set(canonical); self.lookup_before[k] = row
        self.clear_combo_highlights(w)
    def add_record_task(self):
        record = self.get('record_number').strip() or self.key
        if not record:
            return messagebox.showinfo('Add Task', f'Save the {record_noun().lower()} before adding a task.')
        TaskDialog(self.a, parent=self.winfo_toplevel(), record_number=record, on_saved=self.refresh_tasks)
    def open_record_task(self, task_id):
        row = self.a.db.task_row(task_id)
        if row is not None: TaskDetailWindow(self.a, self.winfo_toplevel(), row)
    def bind_task_open(self, widget, task_id):
        widget.bind('<Button-1>', lambda event, tid=task_id: (self.open_record_task(tid), 'break')[1], add='+')
    def task_area_gap(self, card_width=None):
        # Gap between the title text and Add Task, from the card width (positions aren't updated yet
        # mid-resize).
        gap = px(10); pad = int(self.card.cget('padx'))
        inner = (card_width or self.card.winfo_width()) - 2 * pad
        title_w = tkfont.Font(font=self.title_label.cget('font')).measure(self.title_label.cget('text'))
        return inner // 2 + title_w // 2 + gap, inner - self.add_task_button.winfo_reqwidth() - gap
    def header_min_card_width(self):
        # Narrowest card that fits the title and the top-right button (follows zoom).
        title_w = tkfont.Font(font=self.title_label.cget('font')).measure(self.title_label.cget('text'))
        # (the task cards go under the title in a narrow window)
        side = max(self.header_button.winfo_reqwidth(), self.names_button.winfo_reqwidth() if self.names_button else 0)
        return 2 * (title_w // 2 + px(10) + side) + 2 * int(self.card.cget('padx'))
    def task_area_height(self):
        # Cards end as far above the first box as the boxes are apart.
        return max(px(30), self.title_label.winfo_reqheight() + px(18) + px(5) - 2 * px(5))
    def rescaled(self, ratio):
        self._title_gap = self.task_render_size = None
        if self.edit: self.refresh_tasks()
        self.update_scrollbar()
    def title_gap(self, gap):
        # the space between the title and the first row (more while the task cards stand there)
        if gap != self.__dict__.get('_title_gap', px(18)):
            self._title_gap = gap; self.title_label.grid_configure(pady=(0, gap))
    def layout_task_area(self, event=None):
        card_width = event.width if event is not None and event.widget is self.card else None
        if not getattr(self, 'task_area_visible', False):
            if self.task_area.winfo_manager(): self.task_area.place_forget()
            self.title_gap(px(18)); return
        left, right = self.task_area_gap(card_width); width = right - left; height = self.task_area_height()
        y = 0; gap = px(18)
        if width < zoom_px(self, 200):
            # No room between the title and Add Task: under them, as wide as the form
            left = 0; width = (card_width or self.card.winfo_width()) - 2 * int(self.card.cget('padx'))
            y = max(self.title_label.winfo_reqheight(), self.add_task_button.winfo_reqheight()) + px(8)
            gap = height + px(26)
            if width < px(120): return
        self.title_gap(gap); self.task_area.place(x=left, y=y, width=width, height=height, anchor='nw')
        self.task_area.lift()
        if getattr(self, 'task_render_size', None) != (width, height): self.render_task_cards(width, height)
    def refresh_tasks(self):
        if not self.edit or not hasattr(self, 'task_area'): return
        record = self.get('record_number').strip() or self.key
        rows = self.a.db.task_rows(record) if record else []
        self.task_cache = list(rows[:3]); self.task_area_visible = bool(rows); self.task_render_size = None
        for child in self.task_area.winfo_children(): child.destroy()
        self.layout_task_area()
    def task_card_fonts(self, count, height):
        # Largest fonts at which two description lines and the bottom line fit the card.
        desc, meta = (9, 8) if count == 1 else (8, 7); desc = zoom_size(self, desc)
        meta = zoom_size(self, meta)
        while True:
            need = 2 * tkfont.Font(font=(INPUT_FONT, desc, 'bold')).metrics('linespace') + tkfont.Font(font=(INPUT_FONT, meta)).metrics('linespace') + 2 * px(3) + 2
            if need <= height or desc <= 6: return desc, meta
            desc -= 1; meta = max(6, meta - 1)
    def fit_text(self, font, text, max_width):
        # Shorten text with '...' to fit max_width pixels.
        if font.measure(text) <= max_width: return text
        while text and font.measure(text + '...') > max_width: text = text[:-1]
        return text.rstrip() + '...' if text else ''
    def render_task_cards(self, width, height):
        for child in self.task_area.winfo_children(): child.destroy()
        self.task_render_size = (width, height); visible = self.task_cache; count = len(visible)
        if not count: return
        spacing = px(2); col_w = max(1, (width - spacing * (count - 1)) // count)
        font_size, meta_size = self.task_card_fonts(count, height)
        desc_font = tkfont.Font(font=(INPUT_FONT, font_size, 'bold'))
        meta_font = tkfont.Font(font=(INPUT_FONT, meta_size)); inner = max(10, col_w - 2 * px(4) - 2 - 4)
        self.task_area.grid_rowconfigure(0, weight=1)
        for column in range(3):
            self.task_area.grid_columnconfigure(column, weight=1 if column < count else 0, uniform='record_tasks' if column < count else '', minsize=0)
        for column, row in enumerate(visible):
            bg = TAB
            item = tk.Frame(self.task_area, bg=bg, padx=px(4), pady=px(3), highlightbackground=EDGE, highlightthickness=1, cursor='hand2')
            item.grid(row=0, column=column, sticky='nsew', padx=(0 if column == 0 else spacing, 0))
            text = ' '.join(str(row['description'] or '').split())
            # About two lines of description; the label wraps it.
            preview = self.fit_text(desc_font, text, 2 * inner - desc_font.measure('mmmm'))
            lab = tk.Label(item, text=preview, bg=bg, fg=TEXT, font=desc_font, wraplength=inner, justify='left', anchor='nw', height=2, cursor='hand2', padx=0, pady=0)
            lab.pack(fill='x')
            # Due date always on the right; names fill the space to its left when a short name fits.
            due = show_date(row['due_date']); due_text = ('Due: ' + due) if due else ''
            room = inner - (meta_font.measure(due_text) + px(8) if due_text else 0)
            names = task_responsible_text(row)
            people = self.fit_text(meta_font, names, room) if (room >= meta_font.measure('Employee...') or not due_text) else ''
            meta = tk.Frame(item, bg=bg, cursor='hand2'); meta.pack(side='bottom', fill='x')
            people_label = tk.Label(meta, text=people, bg=bg, fg=TEXT, font=meta_font, anchor='w', cursor='hand2', padx=0, pady=0)
            people_label.pack(side='left', fill='x', expand=True)
            due_label = tk.Label(meta, text=due_text, bg=bg, fg=TEXT, font=meta_font, anchor='e', cursor='hand2', padx=0, pady=0)
            due_label.pack(side='right')
            lab.pack_forget(); lab.pack(side='top', fill='x')
            for widget in (item, lab, meta, people_label, due_label):
                self.bind_task_open(widget, row['task_id'])
    def close_form(self):
        if self.close_command: self.close_command()
        else: self.a.show('record_search' if self.edit else 'home')
    def bind_text_traversal(self):
        # the rows with a scroll bar bind Tab themselves (styled)
        pass
    def focus_next(self, event): event.widget.tk_focusNext().focus_set(); return 'break'
    def focus_previous(self, event): event.widget.tk_focusPrev().focus_set(); return 'break'
    def prefix(self, w):
        typed = w.get(); hits = [x for x in w['values'] if str(x).lower().startswith(typed.lower())]
        if hits and typed: w.set(hits[0]); w.icursor(len(typed)); w.selection_range(len(typed), 'end')
    def rows(self, k, q=''):
        like = '%' + q.lower() + '%'
        if k == 'organization':
            return self.a.db.q("SELECT organization_id,name,trim(COALESCE(contact_first_name,'')||' '||COALESCE(contact_last_name,'')),COALESCE(city,'') FROM organizations WHERE lower(COALESCE(name,'')||' '||COALESCE(contact_first_name,'')||' '||COALESCE(contact_last_name,'')||' '||COALESCE(city,'')) LIKE ? ORDER BY natural_key(name),natural_key(contact_last_name),natural_key(contact_first_name),city,organization_id", (like,))
        return self.a.db.q("SELECT contact_id,COALESCE(NULLIF(trim(name),''),NULLIF(trim(COALESCE(last_name,'')||CASE WHEN trim(COALESCE(last_name,''))<>'' AND trim(COALESCE(first_name,''))<>'' THEN ', ' ELSE '' END||COALESCE(first_name,'')),''),'') shown,COALESCE(address,''),COALESCE(city,'') FROM contacts WHERE lower(COALESCE(name,'')||' '||COALESCE(first_name,'')||' '||COALESCE(last_name,'')||' '||COALESCE(address,'')||' '||COALESCE(city,'')) LIKE ? ORDER BY natural_key(shown),address,city,contact_id", (like,))
    def disp(self, r): return lookup_display(r)
    def lookup_names(self, r):
        # what can be typed for this clinic / owner: the whole line, its name, and "Lopez, Maria" also as "Maria Lopez"
        last, comma, first = str(r[1] or '').partition(',')
        return {self.normalized_lookup_text(x) for x in (self.disp(r), r[1], f'{first} {last}' if comma else r[1])}
    def schedule_lookup(self, k, w, event=None):
        if event and event.keysym in ('Return', 'Tab', 'Escape', 'Up', 'Down', 'Left', 'Right', 'Home', 'End', 'Prior', 'Next'):
            return
        if self.normalized_lookup_text(w.get()) != self.normalized_lookup_text(getattr(self, k + '_selected_text', '')):
            setattr(self, k + '_id', None)
        self.cancel_lookup_job(k)
        if not hasattr(self, 'lookup_jobs'): self.lookup_jobs = {}
        self.lookup_jobs[k] = self.after(700, lambda k=k, w=w: self.run_delayed_lookup(k, w))
    def run_delayed_lookup(self, k, w):
        if hasattr(self, 'lookup_jobs'): self.lookup_jobs.pop(k, None)
        if not w.winfo_exists(): return
        self.lookup_type(k, w)
    def lookup_type(self, k, w):
        typed = w.get(); rows = list(self.rows(k, typed)); self.lookup_rows[k] = rows
        w['values'] = [self.disp(r) for r in rows]
        exact = [r for r in rows if self.normalized_lookup_text(self.disp(r)) == self.normalized_lookup_text(typed)]
        if len(exact) == 1:
            setattr(self, k + '_id', int(exact[0][0]))
            setattr(self, k + '_selected_text', self.disp(exact[0]))
        else: setattr(self, k + '_id', None)
        if typed and rows: self.post_dropdown(w)
    def commit_lookup(self, k, w, event=None):
        self.cancel_lookup_job(k); text = w.get().strip(); existing = getattr(self, k + '_id', None)
        confirmed = getattr(self, k + '_selected_text', '')
        table = 'organizations' if k == 'organization' else 'contacts'
        pk = 'organization_id' if k == 'organization' else 'contact_id'; selected = None; row = None
        if text and existing is not None and self.normalized_lookup_text(text) == self.normalized_lookup_text(confirmed) and self.a.db.q(f'SELECT 1 FROM {table} WHERE {pk}=?', (existing,)):
            selected = existing
        else:
            index = w.current(); posted = list(self.lookup_rows.get(k, []))
            if 0 <= index < len(posted) and self.normalized_lookup_text(self.disp(posted[index])) == self.normalized_lookup_text(text):
                row = posted[index]; selected = int(row[0])
            else:
                all_rows = list(self.rows(k, '')) if text else []
                exact = [r for r in all_rows if self.normalized_lookup_text(text) in self.lookup_names(r)]
                if existing is not None and any(int(r[0]) == int(existing) for r in exact):
                    row = next(r for r in exact if int(r[0]) == int(existing)); selected = int(row[0])
                elif len(exact) == 1: row = exact[0]; selected = int(row[0])
        setattr(self, k + '_id', selected)
        if row is not None: w.set(self.disp(row))
        if selected is not None: setattr(self, k + '_selected_text', w.get().strip())
        elif not text: setattr(self, k + '_selected_text', ''); self.lookup_before.pop(k, None)
        if row is not None: self.lookup_before[k] = row
        self.after_idle(lambda: self.clear_combo_selection(w))
        if event and event.type == tk.EventType.KeyPress:
            event.widget.tk_focusNext().focus_set(); return 'break'
    def post_dropdown(self, w):
        try: w.tk.call('ttk::combobox::Post', str(w))
        except Exception:
            try: w.event_generate('<Down>')
            except Exception: pass
    def start_custom_subcategory(self, event=None):
        old = getattr(self, 'subcategory_lookup_job', None)
        if old:
            try: self.after_cancel(old)
            except Exception: pass
        self.subcategory_lookup_job = None; self.custom_subcategory_mode = True; w = self.w['subcategory']
        try: w.tk.call('ttk::combobox::Unpost', str(w))
        except Exception: pass
        w['values'] = (); self.v['subcategory'].set(''); w.focus_set(); w.icursor('end')
        return 'break'
    def cancel_custom_subcategory(self, event=None):
        if getattr(self, 'custom_subcategory_mode', False):
            self.custom_subcategory_mode = False; self.refresh_subcategories(); return 'break'
    def schedule_subcategory_lookup(self, event=None):
        if getattr(self, 'custom_subcategory_mode', False): return
        if event and event.keysym in ('Return', 'Tab', 'Escape', 'Up', 'Down', 'Left', 'Right', 'Home', 'End', 'Prior', 'Next'):
            return
        old = getattr(self, 'subcategory_lookup_job', None)
        if old:
            try: self.after_cancel(old)
            except Exception: pass
        self.subcategory_lookup_job = self.after(700, self.run_subcategory_lookup)
    def run_subcategory_lookup(self):
        self.subcategory_lookup_job = None
        if getattr(self, 'custom_subcategory_mode', False): return
        w = self.w.get('subcategory')
        if not w or not w.winfo_exists(): return
        typed = self.v['subcategory'].get(); values = self.a.db.subcategory_values()
        matches = [x for x in values if typed.casefold() in x.casefold()]; w['values'] = matches or values
        if typed and matches: self.post_dropdown(w)
    def ask_add_subcategory(self, name, field_id='record.subcategory'):
        answer = {'value': False}; top = tk.Toplevel(self); top.title(f"Add {L(field_id)}")
        top.transient(self)
        top.grab_set(); top.configure(bg=CARD)
        # the field's own display name (default Breed), as everywhere else.
        tk.Label(top, text=f'Add "{name}" to the {L(field_id)} dropdown?', bg=CARD, fg=TEXT, font=self.a.field_font, padx=px(24), pady=px(18)).pack()
        row = tk.Frame(top, bg=CARD); row.pack(pady=(0, px(18)))
        def done(value): answer['value'] = value; top.destroy()
        ttk.Button(row, text='Yes', style='Action.TButton', command=lambda: done(True)).pack(side='left', padx=px(10))
        ttk.Button(row, text='No', style='Action.TButton', command=lambda: done(False)).pack(side='left', padx=px(10))
        top.protocol('WM_DELETE_WINDOW', lambda: done(False)); top.withdraw(); top.update_idletasks()
        self.a.center_window(top, parent=self.winfo_toplevel()); self.a.finish_child_window(top); top.lift()
        top.focus_force(); self.wait_window(top); return answer['value']
    def commit_subcategory(self, event=None):
        old = getattr(self, 'subcategory_lookup_job', None)
        if old:
            try: self.after_cancel(old)
            except Exception: pass
        self.subcategory_lookup_job = None
        if not hasattr(self, 'rejected_subcategories'): self.rejected_subcategories = set()
        name = self.v['subcategory'].get().strip()
        known = {x.casefold() for x in self.a.db.subcategory_values()}
        # off by default: a new name stays on this record only
        asks = 'record.subcategory' in self.a.db.ask_add_lists()
        if asks and name and name.casefold() not in known and name.casefold() not in self.rejected_subcategories:
            if self.ask_add_subcategory(name):
                self.a.db.add_subcategory(name); self.refresh_subcategories(); self.v['subcategory'].set(name)
            else: self.rejected_subcategories.add(name.casefold())
        self.custom_subcategory_mode = False; self.refresh_subcategories()
        if event is not None and event.keysym in ('Return', 'Tab'):
            event.widget.tk_focusNext().focus_set(); return 'break'
    def refresh_subcategories(self): self.w['subcategory']['values'] = self.a.db.subcategory_values()
    def left_list_row(self, k, w):
        # Focus left the row: check the value, unless it only moved into the row's own dropdown list.
        try:
            if not self.winfo_exists(): return
            now = str(self.tk.call('focus') or '')
        except tk.TclError: return
        # '': another program is in front now, the person is not done here yet
        if not now or now.startswith(str(w)): return
        if k not in ('responsible', 'organization', 'contact'): return self.commit_list_value(k)
        # asked when the person goes on to another box of this form; not for a button (Find, Close); Save asks itself
        if not now.startswith(str(self)) or str(self.tk.call('winfo', 'class', now)) not in ('TEntry', 'TCombobox', 'Text', 'Entry'):
            return
        if k == 'responsible': self.commit_responsible()
        else: self.commit_lookup(k, w); self.ask_new_entity(k)
    def commit_responsible(self):
        # A name typed in Responsible: an employee of that name is chosen, another one can be added to the Employee list.
        # False: No was answered (the choice from before is back). Anything unclear is left for Save to explain.
        if getattr(self, 'asking_list', False): return True
        text = ' '.join(self.get('responsible').split())
        before = self.__dict__.get('responsible_before') or 'Unassigned'
        if not text or re.fullmatch(r'\d+\s*\|.*', text):
            self.responsible_before = text or before; return True
        def choose(row):
            self.set('responsible', f'{row[0]} | {row[1]}'); self.responsible_before = self.get('responsible')
            return True
        if text.casefold() == 'unassigned':
            self.set('responsible', 'Unassigned'); self.responsible_before = 'Unassigned'; return True
        rows = self.a.db.employee_rows()
        same = [e for e in rows if ' '.join(e['employee_name'].split()).casefold() == text.casefold() or str(e['employee_id']) == text]
        same.sort(key=lambda e: not e['active'])
        if same and same[0]['active']: return choose(same[0])
        self.asking_list = True; parent = self.winfo_toplevel(); title = L('tab.employee')
        try:
            if same:
                name = same[0]['employee_name']
                if messagebox.askyesno(title, f'{name} is archived. Make {name} active again?', parent=parent):
                    self.a.db.set_employee_active(same[0]['employee_id'], True)
                    self.a.refresh_deferred('employees'); return choose(same[0])
            elif messagebox.askyesno(title, f'{text} is not on the {title} list. Add {text}?', parent=parent):
                new_id = self.a.db.add_employee(text)
                LOG.info('Employee %s added from the record form', new_id)
                self.a.refresh_deferred('employees'); return choose((new_id, text))
            self.set('responsible', before); return False
        except sqlite3.Error as e: messagebox.showerror(title, str(e), parent=parent); return False
        finally: self.asking_list = False
    def say_not_saved(self):
        messagebox.showinfo(record_noun(), 'Not saved yet. The box shows your earlier choice again. Choose a name, then click Save again.', parent=self.winfo_toplevel())
    def ask_new_entity(self, k):
        # A clinic or owner typed here that is not on file: ask, then the new form with the name filled in. False: No, or
        # the form was cancelled (the choice from before is back). Several of that name: left for Save to explain.
        text = ' '.join(self.get(k).split())
        if getattr(self, 'asking_list', False) or not text or getattr(self, k + '_id', None) is not None:
            return True
        if any(text.casefold() in self.lookup_names(r) for r in self.rows(k, '')): return True
        self.asking_list = True; parent = self.winfo_toplevel(); name = L('tab.' + k); kind = k + 's'
        try:
            new_id = None
            if messagebox.askyesno(name, f'{text} is not on the {name} list. Add {text}?', parent=parent):
                new_id = NewEntityWindow.ask(self.a, parent, kind, text)
            row = next((r for r in self.rows(k, '') if new_id is not None and int(r[0]) == int(new_id)), None)
            if row is not None:
                self.a.refresh_deferred(kind); self.choose(k, row); self.lookup_before[k] = row; return True
            row = self.lookup_before.get(k)
            if row is not None: self.choose(k, row)
            else: self.set(k, ''); setattr(self, k + '_selected_text', '')
            return False
        finally: self.asking_list = False
    def commit_list_value(self, k):
        # A value typed in a list row (Species, Sex, Paid, Payment Method, Test Type): if that list asks
        # (Edit Lists), "Add ... to the dropdown?". For Test Type, a note when the type has no analytes yet.
        if getattr(self, 'asking_list', False): return
        try:
            if not self.winfo_exists(): return
            value = ' '.join(self.v[k].get().split())
        except tk.TclError: return
        # a long text in a row set to Dropdown is not offered for its list (list items are short)
        if not value or len(value) > LIST_ITEM_MAX: return
        field_id = 'record.' + k; self.asking_list = True
        try:
            if field_id in self.a.db.ask_add_lists():
                rejected = self.__dict__.setdefault('rejected_list_values', set())
                known = {x.casefold() for x in list_choices(field_id)}
                if value.casefold() not in known and (field_id, value.casefold()) not in rejected:
                    if self.ask_add_subcategory(value, field_id):
                        try:
                            self.a.db.add_list_value(field_id, value)
                            LOG.info('List %s: added %s from the record form', field_id, value)
                        except (ValueError, sqlite3.Error) as e:
                            messagebox.showerror('Edit Lists', str(e), parent=self.winfo_toplevel())
                        self.a.apply_lists(); self.v[k].set(value)
                    else: rejected.add((field_id, value.casefold()))
            # only for a Test Type on the list (a typed one that is not there yet has no Analyte list)
            if k == 'record_type' and not unlisted_test_types([value]): self.note_type_analytes(value)
        finally: self.asking_list = False
    def confirm_test_types(self, types, old):
        # A Test Type typed here that is not on the Test Type list: with Ask to add on, "Add it to the
        # list and save?" (No: not saved); with it off, not saved. Saving it only on the sample left it out of Edit Lists
        # but in Edit Analyte List.
        unknown = unlisted_test_types(types, old)
        if not unknown: return True
        TT = L('record.record_type'); parent = self.winfo_toplevel()
        names = ', '.join(f'"{x}"' for x in unknown); one = len(unknown) == 1
        if 'record.record_type' not in self.a.db.ask_add_lists():
            messagebox.showerror(TT, unlisted_type_message(unknown), parent=parent); return False
        if not messagebox.askyesno(TT, f'{names} {"is" if one else "are"} not on the {TT} list yet. Add {"it" if one else "them"} to the {TT} list and save?',
            parent=parent):
            messagebox.showinfo(TT, f'Not saved. Choose a {TT} from the dropdown, or click Save again and answer Yes to add {names}.', parent=parent)
            return False
        try:
            for value in unknown: self.a.db.add_list_value('record.record_type', value)
        except (ValueError, sqlite3.Error) as e:
            messagebox.showerror('Edit Lists', str(e), parent=parent); return False
        LOG.info('List record.record_type: added %s from Sample Entry', ', '.join(unknown))
        self.a.apply_lists(); return True
    def note_type_analytes(self, value):
        # Once per Test Type per form: a Test Type without analytes points to Edit Analyte List.
        # only when the Test Type has no rows for any species (no species chosen yet found only the rows
        # for all species before); rows only for other species: says which
        shown = self.__dict__.setdefault('type_notes_shown', set())
        species = (self.get('category') or '').strip()
        if value.casefold() in shown or type_analytes(self.a.db, value, species): return
        others = type_species(self.a.db, value)
        if others and (not species or species.casefold() in {x.casefold() for x in others}): return
        shown.add(value.casefold())
        top = tk.Toplevel(self); top.withdraw(); top.title(L('record.record_type'))
        top.transient(self.winfo_toplevel()); top.configure(bg=CARD)
        A = L('details.col1')  # the renamable name (Analyte, Item ...)
        text = (f'{value} has no {A} rows yet. Add them in {L("tab.details")} > Edit {A} List: then every record with this '
            f'{L("record.record_type")} gets one {L("tab.details")} row per {A}.')
        if others:
            text = (f'{value} has {A} rows only for {", ".join(others)}, not for {species}. Add rows for {species} (or for all '
                f'{L("record.category")}) in {L("tab.details")} > Edit {A} List, or choose another {L("record.record_type")}.')
        tk.Label(top, text=text, bg=CARD, fg=TEXT, font=self.a.field_font,
            justify='left', wraplength=px(440), padx=px(24), pady=px(18)).pack()
        row = tk.Frame(top, bg=CARD); row.pack(pady=(0, px(18)))
        def open_list():
            top.destroy(); AnalyteListDialog(self.a, self.winfo_toplevel(), test_type=value)
        ttk.Button(row, text=f'Open Edit {A} List', style='Action.TButton', command=open_list).pack(side='left', padx=px(10))
        ttk.Button(row, text='OK', style='Action.TButton', command=top.destroy).pack(side='left', padx=px(10))
        top.bind('<Escape>', lambda e: top.destroy()); top.update_idletasks()
        self.a.center_window(top, parent=self.winfo_toplevel()); self.a.finish_child_window(top)
        top.grab_set(); top.focus_force()
    def add_analyte_rows(self, n, only=None):
        # After a save: the Test Type's analytes as Results rows; a note if some did not fit.
        try: added, left = add_type_rows(self.a.db, n, only=only)
        except sqlite3.Error:
            LOG.exception('Adding analyte rows failed'); return
        if left:
            rows = self.a.db.detail_layout()[0]
            messagebox.showinfo(L('record.record_type'), f'{added} {L("details.col1")} row{"s were" if added != 1 else " was"} added; {left} more did not fit in the '
                f'{rows} {L("tab.details")} rows (change the number of rows in {L("tab.details")} > Edit Page).', parent=self.winfo_toplevel())
    def find(self, k): Finder(self, k, self.rows(k), lambda r: self.choose(k, r))
    def choose(self, k, r):
        self.cancel_lookup_job(k); self.v[k].set(self.disp(r)); setattr(self, k + '_id', int(r[0]))
        setattr(self, k + '_selected_text', self.v[k].get().strip()); self.lookup_before[k] = r
    def get(self, k):
        x = self.v[k]
        return x.get('1.0', 'end-1c').strip() if isinstance(x, (tk.Text, LocalScrollText)) else x.get().strip()
    def set(self, k, v):
        x = self.v[k]
        if isinstance(x, (tk.Text, LocalScrollText)): x.delete('1.0', 'end'); x.insert('1.0', v or '')
        else: x.set('' if v is None else str(v))
    def default_responsible(self):
        # Lowest active employee ID, else Unassigned.
        e = self.a.db.q('SELECT employee_id,employee_name FROM employees WHERE active=1 ORDER BY employee_id LIMIT 1')
        return f"{e[0][0]} | {e[0][1]}" if e else 'Unassigned'
    def network_changed(self, who, when, new_key):
        network_banner(self.inner, network_change_text(who, when, 'record', new_key if new_key != self.key else None), lambda k=new_key: self.reload_from_network(k), before=self.card)
    def reload_from_network(self, key):
        clear_network_banner(self.inner)
        if self.a.db.q('SELECT 1 FROM records WHERE record_number=?', (key,)): self.load(key)
        else: messagebox.showinfo('Reload', 'That record no longer exists.', parent=self.winfo_toplevel())
    def reset(self):
        clear_network_banner(self.inner)
        for k in self.v: self.set(k, '')
        self.key = None; self.organization_id = None; self.contact_id = None
        self.organization_selected_text = ''; self.contact_selected_text = ''; self.lookup_before = {}
        self.rejected_subcategories = set(); self.custom_subcategory_mode = False
        self.clear_type_boxes()
        self.set('record_number', self.a.db.next_record_number())
        self.set('received_date', day_text(date.today()))
        self.set('responsible', self.default_responsible()); self.responsible_before = self.get('responsible')
        self.set('status', 'In Progress')
        self.w['record_number'].configure(state='normal')
    def refresh_lookup_values(self, k):
        rows = list(self.rows(k, '')); self.lookup_rows[k] = rows
        self.w[k]['values'] = [self.disp(r) for r in rows]
    def refresh_lists(self):
        self.w['record_type']['values'] = self.a.db.listed_record_types()  # the list only
        self.w['responsible']['values'] = [f'{r[0]} | {r[1]}' for r in self.a.db.q('SELECT employee_id,employee_name FROM employees WHERE active=1 ORDER BY natural_key(employee_name),employee_id')] + ['Unassigned']
        self.refresh_subcategories(); self.refresh_lookup_values('organization')
        self.refresh_lookup_values('contact')
    def data(self):
        self.commit_lookup('organization', self.w['organization'])
        self.commit_lookup('contact', self.w['contact']); self.commit_subcategory()
        # new names are asked about before the rest is checked; No: nothing is saved, the choice from before is shown
        if not (self.commit_responsible() and self.ask_new_entity('organization') and self.ask_new_entity('contact')):
            raise SaveStopped
        if self.get('organization') and self.organization_id is None:
            raise ValueError(f"Select the {L('record.organization')} from the dropdown list or use Find.")
        if self.get('contact') and self.contact_id is None:
            raise ValueError(f"Select the {L('record.contact')} from the dropdown list or use Find.")
        # shown names
        dates = {k: read_date(self.get(k), L('record.' + k)) for k in ('completed_date', 'received_date')}
        # the boxes can be typed in: numbers, Responsible and Status are checked here (they gave Python
        # errors, or saved a Status that is not on the list)
        num = lambda k: parse_number(self.get(k), L('record.' + k)); resp = self.get('responsible')
        if not resp: raise ValueError('Responsible employee is required.')
        resp = str(resp or '').strip(); loaded = getattr(self, 'loaded_row', None) or {}
        if resp == 'Unassigned': responsible_id = None
        else:
            m = re.fullmatch(r'(\d+)\s*\|.*', resp)
            who = self.a.db.q('SELECT employee_id,active FROM employees WHERE employee_id=?', (int(m.group(1)),)) if m else []
            if not who or (not who[0]['active'] and who[0]['employee_id'] != loaded.get('responsible_employee_id')):
                raise ValueError('Choose the responsible employee from the list.')
            responsible_id = who[0]['employee_id']
        status = self.get('status').strip().lower()
        if status not in STATUS_VALUES and status != str(loaded.get('status') or '').strip().lower():
            raise ValueError(f"Choose a {L('record.status')} from the list.")
        # an older status that is not on the list stays exactly as stored
        if status not in STATUS_VALUES: status = loaded.get('status')
        return {'record_type': self.get('record_type').strip() or None, 'completed_date': dates['completed_date'], 'received_date': dates['received_date'], 'responsible_employee_id': responsible_id, 'status': status, 'organization_id': self.organization_id, 'contact_id': self.contact_id, 'field_05': self.get('field_05') or None, 'subject_name': self.get('subject_name') or None, 'category': self.get('category') or None, 'subcategory': self.get('subcategory') or None, 'field_01': self.get('field_01') or None, 'field_02': num('field_02'), 'field_03': num('field_03'), 'field_04': self.get('field_04') or None, 'field_06': self.get('field_06') or None, 'field_07': self.get('field_07') or None, 'field_08': self.get('field_08') or None, 'field_09': self.get('field_09') or None, 'field_10': self.get('field_10') or None, 'notes': self.get('notes') or None}
    def save_new(self):
        try:
            n = self.get('record_number').strip()
            if not n: raise ValueError(number_required_text(self.a.db))
            if self.a.db.q('SELECT 1 FROM records WHERE record_number=?', (n,)):
                raise ValueError(f"{L('record.record_number')} {n} already exists.")
            check_record_number(self.a.db, n)
            d = self.data(); d['record_number'] = n; types = self.test_types()
            if not self.confirm_test_types(types, ()): return False
            # a Received Date out of order with the series, or in the future: ask first
            problem = received_order_problem(self.a.db, n, d['received_date'])
            if problem and not messagebox.askyesno(record_noun(), f'{problem}\n\nSave anyway?', default='no', parent=self.winfo_toplevel()):
                return False
            try:
                with self.a.db.c:
                    keys = list(d)
                    self.a.db.c.execute(f"INSERT INTO records({','.join(keys)}) VALUES({','.join('?' for _ in keys)})", [d[x] for x in keys])
                    if types != clean_test_types([d.get('record_type')]):
                        set_record_test_types(self.a.db, n, types)
            except sqlite3.IntegrityError:
                # made on another computer a moment ago
                raise ValueError(f"{L('record.record_number')} {n} already exists.") from None
            log_change(self.a.db, HOST_USER, None, 'records', n, 'new', {**{k: v for k, v in d.items() if v not in (None, '')}, **({'record_type': types_text(types)} if types else {})})
            self.add_analyte_rows(n)  # the Test Type's analytes
            self.a.refresh_deferred('records')
            self.reset(); return True
        except SaveStopped: self.say_not_saved(); return False
        except Exception as e:
            messagebox.showerror(record_noun(), str(e), parent=self.winfo_toplevel()); return False
    def load(self, n):
        r = self.a.db.q('SELECT * FROM records WHERE record_number=?', (n,))[0]; self.reset(); self.key = n
        self.loaded_at = opened_now(); self.loaded_version = record_version(self.a.db, 'records', n)
        self.loaded_row = dict(r); self.set('record_number', n)
        self.w['record_number'].configure(state='normal')
        for k in ['record_type', 'completed_date', 'received_date', 'status', 'field_05', 'subject_name', 'category', 'subcategory', 'field_01', 'field_02', 'field_03', 'field_04', 'field_06', 'field_07', 'field_08', 'field_09', 'field_10', 'notes']:
            self.set(k, show_date(r[k]) if k in ('completed_date', 'received_date') else (str(r[k]).title() if k == 'status' and r[k] else r[k]))
        e = self.a.db.q('SELECT employee_id,employee_name FROM employees WHERE employee_id=?', (r['responsible_employee_id'],)) if r['responsible_employee_id'] else []
        self.set('responsible', f"{e[0][0]} | {e[0][1]}" if e else 'Unassigned')
        self.responsible_before = self.get('responsible')
        self.loaded_types = record_test_types(self.a.db, n)  # the other Test Types under the first
        for test_type in self.loaded_types[1:]: self.add_type_box(test_type)
        self.organization_id = r['organization_id']; self.contact_id = r['contact_id']
        if self.organization_id:
            x = self.a.db.q("SELECT organization_id,name,trim(COALESCE(contact_first_name,'')||' '||COALESCE(contact_last_name,'')),COALESCE(city,'') FROM organizations WHERE organization_id=?", (self.organization_id,))
            if x: self.choose('organization', x[0])
        if self.contact_id:
            x = self.a.db.q("SELECT contact_id,COALESCE(NULLIF(trim(name),''),NULLIF(trim(COALESCE(last_name,'')||CASE WHEN trim(COALESCE(last_name,''))<>'' AND trim(COALESCE(first_name,''))<>'' THEN ', ' ELSE '' END||COALESCE(first_name,'')),''),''),COALESCE(address,''),COALESCE(city,'') FROM contacts WHERE contact_id=?", (self.contact_id,))
            if x: self.choose('contact', x[0])
        self.refresh_tasks()
    def save_edit(self):
        try:
            new_number = self.get('record_number').strip(); data = self.data(); types = self.test_types()
            # saved with the record when they changed
            old_types = record_test_types(self.a.db, self.key)
            if not self.confirm_test_types(types, old_types): return
            # a changed Received Date or number out of order with the series: ask before saving
            loaded = getattr(self, 'loaded_row', {}) or {}
            if new_number != self.key or data['received_date'] != loaded.get('received_date'):
                problem = received_order_problem(self.a.db, new_number, data['received_date'], self.key)
                if problem and not messagebox.askyesno('Edit', f'{problem}\n\nSave anyway?', default='no', parent=self.winfo_toplevel()):
                    return
            # Refuse if the record changed since this form opened.
            self.a.db.begin_write()
            if record_version(self.a.db, 'records', self.key) != getattr(self, 'loaded_version', None):
                message = conflict_message(self.a.db, 'records', self.key, getattr(self, 'loaded_at', None))
                self.a.db.release()
                return messagebox.showerror('Edit', message, parent=self.winfo_toplevel())
            self.a.db.save_record_edit(self.key, new_number, data, types if types != old_types else None)
            changes = changed_fields(getattr(self, 'loaded_row', {}), data)
            if types != old_types: changes['record_type'] = [types_text(old_types), types_text(types)]
            if new_number != self.key: changes['record_number'] = [self.key, new_number]
            if changes: log_change(self.a.db, HOST_USER, None, 'records', new_number, 'edit', changes)
            # a new Test Type's analytes
            # a changed species: every Test Type; otherwise only the Test Types added
            if 'category' in changes: self.add_analyte_rows(new_number)
            elif types != old_types and new_test_types(old_types, types):
                self.add_analyte_rows(new_number, new_test_types(old_types, types))
            if new_number != self.key: self.a.record_moved(self.key, new_number)
            self.key = new_number; self.a.refresh_all(); self.close_form()
        except SaveStopped: self.say_not_saved()
        except Exception as e:
            self.a.db.release(); messagebox.showerror('Edit', str(e), parent=self.winfo_toplevel())
    def delete(self):
        if not messagebox.askyesno('Confirm', f'Delete this {record_noun().lower()}, all of its {L("tab.details")} and all of its tasks?', default='no', parent=self.winfo_toplevel()):
            return
        self.a.db.x('DELETE FROM records WHERE record_number=?', (self.key,))
        log_change(self.a.db, HOST_USER, None, 'records', self.key, 'delete', {})
        self.a.record_moved(self.key, None); self.a.refresh_all()
        if self.popup and self.close_command: self.close_command()
        else: self.a.show('record_search')

# Breed List window: add, rename and remove breeds.
class SubcategoryManagerWindow(tk.Toplevel):
    def __init__(self, a, on_change=None):
        super().__init__(a); self.withdraw(); self.a = a; self.on_change = on_change
        self.title(f'{L("record.subcategory")} List')
        self.minsize(*px_size(self, 520, 360))
        self.configure(bg=PAGE)
        header = tk.Frame(self, bg=CARD, padx=px(12), pady=px(10))
        header.pack(fill='x', padx=px(18), pady=(px(16), px(8)))
        tk.Label(header, text=f'{L("record.subcategory")} List', bg=CARD, fg=TITLE_FG, font=a.heading_font).pack(side='left', padx=(0, px(14)))
        ttk.Button(header, text='Edit', style='Small.TButton', width=15, command=self.edit_selected).pack(side='left', padx=px(3))
        ttk.Button(header, text='Delete', style='Small.TButton', width=15, command=self.delete_selected).pack(side='left', padx=px(3))
        area = tk.Frame(self, bg=PAGE); area.pack(fill='both', expand=True, padx=px(18), pady=(0, px(8)))
        self.tree = ttk.Treeview(area, columns=('subcategory',), show='headings', selectmode='browse')
        self.tree.heading('subcategory', text=L('record.subcategory'), anchor='w')
        self.tree.column('subcategory', width=px(560), anchor='w', stretch=True)
        self.scroll = ModernScrollbar(area, self.tree.yview, width=12)
        self.tree.configure(yscrollcommand=self.scroll.set)
        self.scroll.pack(side='right', fill='y'); self.tree.pack(side='left', fill='both', expand=True)
        self.tree.bind('<Double-1>', lambda e: self.edit_selected())
        bottom = tk.Frame(self, bg=PAGE, padx=px(18), pady=px(8)); bottom.pack(fill='x')
        ttk.Button(bottom, text='Close', style='Action.TButton', command=self.destroy).pack(side='left')
        self.count = tk.Label(bottom, bg=PAGE, fg=TEXT, font=a.field_font); self.count.pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.refresh(); self.update_idletasks()
        width, height = child_size(a, 720, 680)
        a.center_window(self, parent=a, width=width, height=height); a.finish_child_window(self)
        self.tree.focus_set()
    def selected_name(self):
        selected = self.tree.selection()
        return str(self.tree.item(selected[0], 'values')[0]) if selected else None
    def refresh(self, select_name=None):
        self.tree.delete(*self.tree.get_children()); values = self.a.db.subcategory_values()
        for index, name in enumerate(values):
            iid = f'breed_{index}'; self.tree.insert('', 'end', iid=iid, values=(name,))
            if select_name and name.casefold() == select_name.casefold():
                self.tree.selection_set(iid); self.tree.focus(iid); self.tree.see(iid)
        self.count.config(text=f'{len(values):,} breeds')
        if self.on_change: self.on_change()
        for window in list(getattr(self.a, 'record_entry_windows', set())):
            try:
                if window.winfo_exists(): window.form.refresh_subcategories()
            except Exception: pass
        try: self.a.pages['record_entry'].refresh_subcategories(); self.a.record_edit.refresh_subcategories()
        except Exception: pass
    def require_selection(self):
        name = self.selected_name()
        if not name:
            messagebox.showinfo(f'{L("record.subcategory")} List', f'Select a {L("record.subcategory")} first.', parent=self)
            return None
        return name
    def edit_selected(self):
        old_name = self.require_selection()
        if not old_name: return
        SubcategoryNameEditDialog(self, old_name, lambda new_name: self.finish_edit(old_name, new_name))
    def finish_edit(self, old_name, new_name):
        try: self.a.db.rename_subcategory(old_name, new_name); self.refresh(new_name)
        except Exception as e: messagebox.showerror(f'{L("record.subcategory")} List', str(e), parent=self)
    def delete_selected(self):
        name = self.require_selection()
        if not name: return
        if not messagebox.askyesno('Confirm', f'Delete "{name}" from the {L("record.subcategory")} dropdown list?', parent=self, default='no'):
            return
        try: self.a.db.delete_subcategory(name); self.refresh()
        except Exception as e: messagebox.showerror(f'{L("record.subcategory")} List', str(e), parent=self)

# Rename one breed.
class SubcategoryNameEditDialog(tk.Toplevel):
    def __init__(self, parent, current_name, save_command):
        super().__init__(parent); self.withdraw(); self.parent_window = parent; self.a = parent.a
        self.save_command = save_command; self.title(f'Edit {L("record.subcategory")}')
        self.resizable(False, False)
        self.transient(parent); self.configure(bg=CARD)
        body = tk.Frame(self, bg=CARD, padx=px(26), pady=px(22)); body.pack(fill='both', expand=True)
        tk.Label(body, text=f'Edit {L("record.subcategory")}', bg=CARD, fg=TITLE_FG, font=self.a.heading_font, anchor='w').grid(row=0, column=0, columnspan=2, sticky='ew', pady=(0, px(12)))
        tk.Label(body, text=f'{L("record.subcategory")} Name', bg=CARD, fg=TEXT, font=self.a.field_font).grid(row=1, column=0, sticky='e', padx=(0, px(12)))
        self.value = tk.StringVar(value=current_name)
        self.entry = ttk.Entry(body, textvariable=self.value, width=42, font=self.a.input_font)
        self.entry.grid(row=1, column=1, sticky='ew'); bar = tk.Frame(body, bg=CARD)
        bar.grid(row=2, column=0, columnspan=2, pady=(px(18), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.entry.bind('<Return>', lambda e: self.save()); self.protocol('WM_DELETE_WINDOW', self.destroy)
        self.update_idletasks(); self.a.center_window(self, parent=parent); self.a.finish_child_window(self)
        self.grab_set(); self.entry.focus_set(); self.entry.selection_range(0, 'end')
    def save(self):
        name = self.value.get().strip()
        if not name:
            return messagebox.showerror(self.title(), f'{L("record.subcategory")} Name is required.', parent=self)
        self.save_command(name); self.destroy()

# Find window for picking an organization or contact from a filtered list.
class Finder(tk.Toplevel):
    def __init__(self, p, k, rows, pick):
        super().__init__(p); self.withdraw(); self.a = p.a; self.kind = k; self.rows_all = list(rows)
        self.pickfn = pick; self.query = tk.StringVar(); self.title(f'Find {L("tab." + k)}')
        self.minsize(*px_size(self, 480, 360))
        self.configure(bg=PAGE)
        header = tk.Frame(self, bg=CARD, padx=px(14), pady=px(12))
        header.pack(fill='x', padx=px(14), pady=(px(14), px(8)))
        # The search box and buttons go on in a second row in a narrow window
        flow = FlowRow(header); flow.pack(fill='x')
        flow.add(name_text(tk.Label(flow, bg=CARD, fg=TITLE_FG, font=self.a.heading_font), 'record.organization' if k == 'organization' else 'record.contact', '{} Search'))
        self.entry = ttk.Entry(flow, textvariable=self.query, width=28, font=self.a.input_font)
        self.entry.bind('<Return>', lambda e: self.search())
        flow.add(self.entry, ttk.Button(flow, text='Search', style='Small.TButton', width=15, command=self.search))
        flow.add(ttk.Button(flow, text='Clear Search', style='Small.TButton', width=15, command=self.clear))
        area = tk.Frame(self, bg=PAGE); area.pack(fill='both', expand=True, padx=px(14), pady=(0, px(8)))
        self.t = ttk.Treeview(area, columns=('id', 'name', 'details', 'city'), show='headings', selectmode='browse')
        for c, w in (('id', 80), ('name', 300), ('details', 300), ('city', 180)):
            self.t.heading(c, text=c.title(), anchor='w')
            self.t.column(c, width=px(w), anchor='w', stretch=True)
        self.scroll = ModernScrollbar(area, self.t.yview, width=12)
        self.t.configure(yscrollcommand=self.scroll.set); self.scroll.pack(side='right', fill='y')
        self.t.pack(side='left', fill='both', expand=True)
        side_scroll(self.t, area)
        self.t.bind('<Configure>', lambda e: schedule_fit(self, self.t, self.a), add='+')
        self.t.bind('<Double-1>', lambda e: self.pick())
        buttons = tk.Frame(self, bg=PAGE); buttons.pack(fill='x', padx=px(14), pady=(0, px(14)))
        ttk.Button(buttons, text='Select', style='Action.TButton', command=self.pick).pack(side='left')
        ttk.Button(buttons, text=f'New {L("tab." + k)}', style='Action.TButton', command=self.new).pack(side='left', padx=(px(10), 0))
        ttk.Button(buttons, text='Close', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(10))
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.populate(self.rows_all); self.update_idletasks()
        width, height = child_size(self.a, 980, 620)
        self.a.center_window(self, parent=p.winfo_toplevel(), width=width, height=height)
        self.a.finish_child_window(self)
        self.entry.focus_set()
    def populate(self, rows):
        self.t.delete(*self.t.get_children())
        for r in rows: self.t.insert('', 'end', iid=str(r[0]), values=tuple(r))
        schedule_fit(self, self.t, self.a)
    def search(self):
        q = self.query.get().strip().casefold()
        self.populate(self.rows_all if not q else [r for r in self.rows_all if q in ' '.join(str(x or '') for x in r).casefold()])
    def clear(self): self.query.set(''); self.populate(self.rows_all); self.entry.focus_set()
    def new(self):
        # a new clinic / owner, with what is in the search box as its name; the saved one is chosen
        form = self.master; new_id = NewEntityWindow.ask(self.a, self, self.kind + 's', self.query.get())
        row = next((r for r in form.rows(self.kind) if new_id is not None and int(r[0]) == int(new_id)), None)
        if row is None: return
        self.a.refresh_deferred(self.kind + 's'); self.pickfn(row); self.destroy()
    def pick(self):
        selected = self.t.selection()
        if selected: self.pickfn(self.t.item(selected[0], 'values')); self.destroy()

# Search tabs (records, organizations, contacts): filters, list, open/edit/merge/delete.
class SearchPage(tk.Frame):
    def __init__(self, p, a, kind):
        super().__init__(p, bg=PAGE); self.a = a; self.kind = kind; self.search_query = ''
        # Sample Search fills it
        self.entity_filter_kind = None; self.entity_filter_id = None; self.date_keys = []
        self.type_var = tk.StringVar(value=all_types_text())
        self.status_var = tk.StringVar(value='All Status')
        self.date_field = tk.StringVar(value=L('record.received_date')); self.v = tk.StringVar()
        self.date_from = tk.StringVar(); self.date_to = tk.StringVar()
        # the title, search box, filters and buttons flow onto more rows in a narrow window (FlowRow)
        def strip(pady, after):
            holder = tk.Frame(self, bg=CARD, padx=px(12), pady=pady)
            holder.pack(fill='x', padx=px(18), pady=after)
            row = FlowRow(holder); row.pack(fill='x'); return row
        header = strip(px(10), (px(16), px(8)))
        header.add(name_text(tk.Label(header, bg=CARD, fg=TITLE_FG, font=a.heading_font), {'records': 'tab.record_search', 'organizations': 'tab.organization_search', 'contacts': 'tab.contact_search'} [kind]))
        self.search_entry = ttk.Entry(header, textvariable=self.v, width=17, style='CompactSearch.TEntry')
        self.search_entry.bind('<Return>', lambda e: self.execute_search())
        header.add(self.search_entry, ttk.Button(header, text='Search', style='Small.TButton', width=15, command=self.execute_search))
        header.add(ttk.Button(header, text='Clear Search', style='Small.TButton', width=15, command=self.clear_search))
        self.flows = [header]
        if kind == 'records':
            filters = self.filters = strip(px(8), (0, px(8))); self.flows.append(filters)
            # each filter with the rows it needs: a hidden Test Type removes its filter, hidden dates
            # leave the Date list (both hidden: no Date / From / To). Laid out in this order by apply_hidden.
            self.filter_items = []
            def add(needs, *widgets):
                self.filter_items.extend((needs, w) for w in widgets)
                filters.add(*widgets, visible=lambda: not needs or any(shown(f) for f in needs))
            field = lambda text='': tk.Label(filters, text=text, bg=CARD, fg=TEXT, font=a.field_font)
            dates = ('record.received_date', 'record.completed_date')
            self.type_box = cb = ttk.Combobox(filters, textvariable=self.type_var, values=[all_types_text()] + a.db.record_types(), state='readonly', style='CompactSearch.TCombobox', width=16)
            status = ttk.Combobox(filters, textvariable=self.status_var, values=['All Status'] + STATUS, state='readonly', style='CompactSearch.TCombobox', width=10)
            self.date_keys = ['received_date', 'completed_date']
            datecb = self.date_box = ttk.Combobox(filters, textvariable=self.date_field, values=[L('record.received_date'), L('record.completed_date')], state='readonly', style='CompactSearch.TCombobox', width=12)
            for box in (cb, status, datecb):
                box.bind('<<ComboboxSelected>>', lambda e: self.execute_search())
                box.bind('<MouseWheel>', self.search_filter_wheel)
            add(('record.record_type',), name_text(field(), 'record.record_type'), cb)
            add((), name_text(field(), 'record.status'), status)
            add(dates, field('Date'), datecb)
            # a calendar button beside From and To, as on the network pages
            for label, var in (('From', self.date_from), ('To', self.date_to)):
                add(dates, field(label), ttk.Entry(filters, textvariable=var, width=10, style='CompactSearch.TEntry'),
                    page_button(ttk.Button(filters, image=calendar_icon(self), style='Small.TButton', width=0, command=lambda v=var: self.pick_date(v)), 'record_search.calendar', self.apply_hidden))
            actions = strip(px(8), (0, px(10)))
            actions.add(ttk.Button(actions, text='Edit', style='Small.TButton', width=15, command=self.edit_button))
            actions.add(page_button(name_text(ttk.Button(actions, style='Small.TButton', command=self.open_details_tab), 'tab.details', '{} Tab'), 'record_search.results_tab', actions.layout))
            # follows the Results tab name
            actions.add(page_button(name_text(ttk.Button(actions, style='Small.TButton', command=self.open_details_window), 'tab.details', 'Open {} Window'), 'record_search.open_window', actions.layout))
        else:
            actions = strip(px(8), (0, px(10)))
            actions.add(ttk.Button(actions, text='Edit', style='Small.TButton', width=15, command=self.edit_button))
            actions.add(page_button(ttk.Button(actions, text='Merge Selected', style='Small.TButton', width=15, command=self.merge_selected), f'{kind[:-1]}_search.merge', actions.layout))
            actions.add(page_button(name_text(ttk.Button(actions, style='Small.TButton', command=self.open_entity_records), 'tab.record_search'), f'{kind[:-1]}_search.samples', actions.layout))
        self.flows.append(actions)
        # Sort Order at the right of the button row; the choice is remembered in the database
        keys = RECORD_SORTS if kind == 'records' else ENTITY_SORTS
        stored = a.app_setting(f'sort_{kind}', keys[0]); self.sort_key = stored if stored in keys else keys[0]
        self.sort_var = tk.StringVar()
        self.sort_box = ttk.Combobox(actions, textvariable=self.sort_var, state='readonly', style='CompactSearch.TCombobox', width=24)
        actions.add(tk.Label(actions, text='Sort Order', bg=CARD, fg=TEXT, font=a.field_font), self.sort_box, right=True)
        self.sort_box.bind('<<ComboboxSelected>>', self.sort_changed)
        self.sort_box.bind('<MouseWheel>', self.search_filter_wheel)
        self.show_sort_choices()
        # Sample Search: 100 records a page (as on the network pages); the newest first
        # every search page (Sample, Clinic, Owner), above the list as on the network pages
        self.pager = PageBar(self, SEARCH_PAGE_ROWS, self.refresh, kind)
        self.pager.pack(fill='x', padx=px(18), pady=(0, px(6)))
        self.list_box = tk.Frame(self, bg=PAGE)
        self.list_box.pack(fill='both', expand=True, padx=px(18), pady=(0, px(18)))
        # Sample Search also selects several rows (Shift / Ctrl + click) for Ctrl+C
        self.t = ttk.Treeview(self.list_box, show='headings', selectmode='extended')
        self.list_scroll = ModernScrollbar(self.list_box, self.t.yview, width=12)
        self.t.configure(yscrollcommand=self.list_scroll.set)
        self.list_scroll.pack(side='right', fill='y'); self.t.pack(side='left', fill='both', expand=True)
        # over the empty list
        self.empty_label = tk.Label(self.t, bg=INPUT_BG, fg=INPUT_FG, font=a.field_font, justify='center')
        self.empty_label.on_list = True
        self.t.bind('<Double-1>', lambda e: self.edit()); self.configure_cols(); self.apply_hidden()
        # copy the selected rows for a spreadsheet
        for sequence in ('<Control-c>', '<Control-C>'):
            self.t.bind(sequence, lambda e: (self.copy_selected(), 'break')[1])
        for sequence in ('<Control-a>', '<Control-A>'):
            self.t.bind(sequence, lambda e: (self.t.selection_set(self.t.get_children()), 'break')[1])
        side_scroll(self.t, self.list_box)
        self.t.bind('<Configure>', lambda e: self.fit_columns(), add='+'); register_fit_owner(self)
        self.refresh()
    # columns of hidden rows, and (Sample Search) their filters
    COLUMN_FIELDS = {'type': 'record.record_type', 'received': 'record.received_date', 'responsible': 'record.responsible'}
    def column_field(self, c):
        if self.kind == 'records': return self.COLUMN_FIELDS.get(c)
        k = {'address': 'address', 'city': 'city', 'state': 'state_province'}.get(c)
        return k and ('organization.' if self.kind == 'organizations' else 'contact.') + k
    def apply_hidden(self):
        cols = list(self.t['columns'])
        self.t['displaycolumns'] = [c for c in cols if not self.column_field(c) or shown(self.column_field(c))]
        if self.kind != 'records': return
        self.filters.layout()  # Page Setup
        if not shown('record.record_type'): self.type_var.set(all_types_text())
        current = self.date_keys[self.date_box.current()] if self.date_keys and self.date_box.current() >= 0 else None
        self.date_keys = [k for k in ('received_date', 'completed_date') if shown('record.' + k)]
        self.date_box['values'] = [L('record.' + k) for k in self.date_keys]
        if self.date_keys:
            self.date_box.current(self.date_keys.index(current) if current in self.date_keys else 0)
        else: self.date_field.set(''); self.date_from.set(''); self.date_to.set('')
    def reset_date_field(self):
        if self.date_keys: self.date_box.current(0)
        else: self.date_field.set('')
    def search_filter_wheel(self, event): self.a.mousewheel_page(event); return 'break'
    def sort_keys(self): return RECORD_SORTS if self.kind == 'records' else ENTITY_SORTS
    def show_sort_choices(self):
        # the names follow Edit Page (Received Date, Accession No., City)
        labels = sort_labels(self.kind); self.sort_box['values'] = [labels[k] for k in self.sort_keys()]
        self.sort_var.set(labels[self.sort_key])
    def sort_changed(self, event=None):
        index = self.sort_box.current()
        if not 0 <= index < len(self.sort_keys()): return
        self.sort_key = self.sort_keys()[index]; self.sort_box.selection_clear()
        try: self.a.set_app_setting(f'sort_{self.kind}', self.sort_key)
        except sqlite3.Error: LOG.exception('Could not save the Sort Order')
        LOG.info('%s Sort Order: %s', self.kind, self.sort_key)
        if self.pager: self.pager.first()
        self.refresh()
    def pick_date(self, var):
        # From / To calendar: the date picked goes in the box and the search runs
        DatePicker(self, lambda x: (var.set(x), self.execute_search()))
    def execute_search(self):
        self.search_query = self.v.get().strip()
        if self.pager: self.pager.first()
        for label, value in [('Date from', self.date_from.get().strip()), ('Date to', self.date_to.get().strip())]:
            if self.kind == 'records' and value:
                try: read_date(value, label)
                except ValueError as e:
                    return messagebox.showerror(L('tab.record_search'), str(e))
        self.refresh()
    def clear_search(self):
        self.v.set(''); self.search_query = ''; self.entity_filter_kind = None; self.entity_filter_id = None
        if self.pager: self.pager.first()
        self.date_from.set(''); self.date_to.set(''); self.type_var.set(all_types_text())
        self.status_var.set('All Status'); self.reset_date_field(); self.refresh()
        self.search_entry.focus_set()
    def configure_cols(self):
        # samples: Accession No., Received Date, Status, Test Type, Pet Name, Clinic, Owner, Responsible
        cols = ('record', 'received', 'status', 'type', 'pet', 'organization', 'contact', 'responsible') if self.kind == 'records' else ('id', 'name', 'first', 'last', 'address', 'city', 'state')
        self.t['columns'] = cols
        widths = {'record': 125, 'type': 150, 'received': 105, 'pet': 130, 'status': 95, 'organization': 210, 'contact': 190, 'responsible': 130, 'id': 75, 'name': 220, 'first': 125, 'last': 125, 'address': 220, 'city': 135, 'state': 90}
        group = 'organization.' if self.kind == 'organizations' else 'contact.'
        fields = {'record': 'record.record_number', 'type': 'record.record_type', 'received': 'record.received_date', 'pet': 'record.subject_name', 'status': 'record.status', 'organization': 'record.organization', 'contact': 'record.contact', 'responsible': 'record.responsible'} if self.kind == 'records' else {'name': group + 'name', 'first': group + ('contact_first_name' if self.kind == 'organizations' else 'first_name'), 'last': group + ('contact_last_name' if self.kind == 'organizations' else 'last_name'), 'address': group + 'address', 'city': group + 'city', 'state': group + 'state_province'}
        for c in cols:
            if c in fields: name_heading(self.t, c, fields[c])
            else: self.t.heading(c, text='ID' if c == 'id' else c.title(), anchor='w')
            self.t.column(c, width=px(widths.get(c, 140)), anchor='w', stretch=True)
    def refresh_keep(self):
        # Refresh after a network change, keeping the selection and scroll position.
        selected = self.t.selection(); y = self.t.yview()[0]
        self.refresh()
        keep = [i for i in selected if self.t.exists(i)]
        if keep: self.t.selection_set(keep)
        self.t.yview_moveto(y)
    def layout_rows(self):
        # after zoom or new names (the widgets' sizes changed)
        for flow in self.flows: flow.layout()
    def refresh(self):
        self.t.delete(*self.t.get_children()); typed = self.search_query; q = '%' + typed.lower() + '%'
        if hasattr(self, 'sort_box'): self.show_sort_choices()
        sort_key = getattr(self, 'sort_key', 'received' if self.kind == 'records' else 'name')
        if self.kind == 'records':
            types = self.a.db.record_types(); self.type_box['values'] = [all_types_text()] + types
            record_type = self.type_var.get()
            if record_type not in types or not shown('record.record_type'):
                record_type = ''; self.type_var.set(all_types_text())
            status_display = self.status_var.get()
            status = status_display.lower() if status_display != 'All Status' else 'All Status'
            date_from = self.date_from.get().strip(); date_to = self.date_to.get().strip()
            # typed in the chosen date format; compared as stored (MM/DD/YYYY)
            try: date_from = read_date(date_from) or ''
            except ValueError: pass
            try: date_to = read_date(date_to) or ''
            except ValueError: pass
            index = self.date_box.current()  # the Date list holds only the dates that are shown
            date_column = 's.' + (self.date_keys[index] if self.date_keys and 0 <= index < len(self.date_keys) else 'received_date')
            if not self.date_keys: date_from = date_to = ''
            # Reads 1/2/2026 and 01/02/2026 alike (date_key_sql: same as us_date(), faster).
            date_expr = date_key_sql(date_column)
            entity_clause = ' AND s.organization_id=?' if self.entity_filter_kind == 'organizations' else (' AND s.contact_id=?' if self.entity_filter_kind == 'contacts' else '')
            sql = f"""SELECT s.record_number,s.received_date,s.status,{test_types_sql('s')},s.subject_name,c.name clinic_name,COALESCE(NULLIF(trim(o.name),''),NULLIF(trim(COALESCE(o.last_name,'')||CASE WHEN trim(COALESCE(o.last_name,''))<>'' AND trim(COALESCE(o.first_name,''))<>'' THEN ', ' ELSE '' END||COALESCE(o.first_name,'')),''),'') owner_name,e.employee_name responsible
   FROM records s LEFT JOIN organizations c ON c.organization_id=s.organization_id LEFT JOIN contacts o ON o.contact_id=s.contact_id LEFT JOIN employees e ON e.employee_id=s.responsible_employee_id
   WHERE lower(COALESCE(s.record_number,'')||' '||COALESCE(c.name,'')||' '||COALESCE(c.contact_first_name,'')||' '||COALESCE(c.contact_last_name,'')||' '||COALESCE(c.notes,'')||' '||COALESCE(o.name,'')||' '||COALESCE(o.first_name,'')||' '||COALESCE(o.last_name,'')||' '||COALESCE(o.notes,'')||' '||COALESCE(s.subject_name,'')||' '||COALESCE(s.notes,'')) LIKE ?
   AND (?='' OR {test_type_match_sql('s')}) AND (?='All Status' OR s.status=?)
   AND (?='' OR {date_expr}>=us_date(?))
   AND (?='' OR {date_expr}<=us_date(?))
   {entity_clause}
   ORDER BY {record_order_sql('s', sort_key)}"""
            params = [q, record_type, record_type, record_type, status, status, date_from, date_from, date_to, date_to]
            if entity_clause: params.append(self.entity_filter_id)
            # one page of 100
            total = self.a.db.q(f'SELECT COUNT(*) FROM ({sql})', tuple(params))[0][0]
            offset = self.pager.set_total(total)
            rows = self.a.db.q(sql + ' LIMIT ? OFFSET ?', tuple(params) + (SEARCH_PAGE_ROWS, offset))
        elif self.kind == 'organizations':
            sql = "SELECT organization_id,name,COALESCE(contact_first_name,''),COALESCE(contact_last_name,''),COALESCE(address,''),COALESCE(city,''),COALESCE(state_province,'') FROM organizations WHERE lower(COALESCE(name,'')||' '||COALESCE(contact_first_name,'')||' '||COALESCE(contact_last_name,'')||' '||COALESCE(email,'')||' '||COALESCE(address,'')||' '||COALESCE(city,'')||' '||COALESCE(state_province,'')||' '||COALESCE(postal_code,'')||' '||COALESCE(mobile_phone,'')||' '||COALESCE(fixed_phone,'')||' '||COALESCE(fax,'')||' '||COALESCE(notes,'')) LIKE ? ORDER BY " + entity_order_sql('organizations', sort_key)
        else:
            # shown and sorted as Last, First
            sql = "SELECT contact_id,COALESCE(NULLIF(trim(name),''),NULLIF(trim(COALESCE(last_name,'')||CASE WHEN trim(COALESCE(last_name,''))<>'' AND trim(COALESCE(first_name,''))<>'' THEN ', ' ELSE '' END||COALESCE(first_name,'')),''),'') shown,COALESCE(first_name,''),COALESCE(last_name,''),COALESCE(address,''),COALESCE(city,''),COALESCE(state_province,'') FROM contacts WHERE lower(COALESCE(name,'')||' '||COALESCE(first_name,'')||' '||COALESCE(last_name,'')||' '||COALESCE(email,'')||' '||COALESCE(address,'')||' '||COALESCE(city,'')||' '||COALESCE(state_province,'')||' '||COALESCE(postal_code,'')||' '||COALESCE(mobile_phone,'')||' '||COALESCE(fixed_phone,'')||' '||COALESCE(fax,'')||' '||COALESCE(notes,'')) LIKE ? ORDER BY " + entity_order_sql('contacts', sort_key)
        if self.kind != 'records':
            # Clinic and Owner Search: 100 a page too
            total = self.a.db.q(f'SELECT COUNT(*) FROM ({sql})', (q,))[0][0]
            offset = self.pager.set_total(total)
            rows = self.a.db.q(sql + ' LIMIT ? OFFSET ?', (q, SEARCH_PAGE_ROWS, offset))
        status_names = {value.casefold(): label for value, label in zip(STATUS_VALUES, STATUS)}
        for r in rows:
            values = list(r)
            if self.kind == 'records':
                values[1] = show_date(values[1]); status = str(values[2] or '').strip()
                values[2] = status_names.get(status.casefold(), status.title())
            self.t.insert('', 'end', iid=str(r[0]), values=tuple(values))
        self.show_empty(not rows); self.fit_columns()
    def show_empty(self, empty):
        # an empty list says why: nothing on file yet, or nothing found
        if not empty: return self.empty_label.place_forget()
        nouns = plural(self.noun())
        tab = L({'records': 'tab.record_entry', 'organizations': 'tab.organization', 'contacts': 'tab.contact'} [self.kind])
        some = self.a.db.q(f'SELECT 1 FROM {self.kind} LIMIT 1')
        self.empty_label.configure(text=f'No {nouns} found.' if some else f'No {nouns} yet. Add one in the {tab} tab.')
        self.empty_label.place(relx=0.5, rely=0.4, anchor='center')
    def fit_columns(self): schedule_fit(self, self.t, self.a)
    def selected(self):
        # the row clicked last when several are selected (Sample Search too)
        x = self.t.selection(); focus = self.t.focus()
        return (focus if focus in x else x[0]) if x else None
    def copy_selected(self):
        # Ctrl+C: the selected rows in list order, the columns shown, as cells for a spreadsheet (tabs
        # between
        # columns, one line per row). Nothing is deleted.
        chosen = set(self.t.selection()); picked = [i for i in self.t.get_children() if i in chosen]
        if not picked: return
        cols = list(self.t['columns']); shown_cols = list(self.t['displaycolumns'])
        if not shown_cols or shown_cols == ['#all']: shown_cols = cols
        where = [cols.index(c) for c in shown_cols if c in cols]
        lines = []
        for i in picked:
            values = list(self.t.item(i, 'values'))
            lines.append('\t'.join(spreadsheet_text(values[k]) if k < len(values) else '' for k in where))
        self.clipboard_clear(); self.clipboard_append('\n'.join(lines)); self.update_idletasks()
        LOG.info('%s: %s row(s) copied', self.kind, len(lines))
    def noun(self):
        return {'records': record_noun(), 'organizations': L('tab.organization'), 'contacts': L('tab.contact')} [self.kind].lower()
    def edit_button(self):
        if not self.selected():
            return messagebox.showinfo('Edit', f'Select {with_article(self.noun())} first.', parent=self)
        self.edit()
    def edit(self):
        # also a double-click, which says nothing beside the rows
        selected = self.selected()
        if not selected: return
        if self.kind == 'records': RecordEditWindow(self.a, selected)
        else: EntityEdit(self.a, self.kind, int(selected))
    def merge_selected(self):
        ids = [int(x) for x in self.t.selection()]
        if len(ids) < 2:
            return messagebox.showinfo('Merge Records', 'Select at least two records, then click Merge Selected.')
        EntityMergeWindow(self.a, self.kind, ids)
    def open_entity_records(self):
        selected = self.selected()
        if not selected: return messagebox.showinfo(L('tab.record_search'), 'Highlight a record first.')
        entity_id = int(selected); values = self.t.item(selected, 'values')
        label = str(values[1] if len(values) > 1 else selected)
        page = self.a.pages['record_search']; page.entity_filter_kind = self.kind
        page.entity_filter_id = entity_id; page.search_query = ''; page.v.set(label)
        page.type_var.set(all_types_text()); page.status_var.set('All Status'); page.date_from.set('')
        page.date_to.set(''); page.reset_date_field(); page.pager.first(); page.refresh()
        self.a.show('record_search')
    def selected_record_number(self):
        selected = self.selected()
        if not selected:
            messagebox.showinfo(L('tab.details'), f'Select {a_record()} first.')
            return None
        values = self.t.item(selected, 'values')
        return str(values[0] if values else selected).strip()
    def open_details_tab(self):
        record_number = self.selected_record_number()
        if not record_number: return
        try:
            self.a.details_page.open(record_number); self.a.show('details')
        except Exception as e:
            messagebox.showerror(L('tab.details'), f'Unable to open {L("tab.details")} for {record_number}:\n{e}')
    def open_details_window(self):
        record_number = self.selected_record_number()
        if not record_number: return
        try: DetailsWindow(self.a, record_number)
        except Exception as e:
            messagebox.showerror(L('tab.details'), f'Unable to open the {L("tab.details")} window for {record_number}:\n{e}')

# Merge duplicate organizations or contacts into one, moving their records.
class EntityMergeWindow(tk.Toplevel):
    def __init__(self, a, kind, ids):
        super().__init__(a); self.a = a; self.kind = kind; self.ids = ids
        self.pk = 'organization_id' if kind == 'organizations' else 'contact_id'; self.fk = self.pk
        self.title(f"Merge {L('record.organization' if kind == 'organizations' else 'record.contact')} Records")
        self.minsize(*px_size(self, 520, 360)); self.configure(bg=PAGE)
        self.rows = {int(r[self.pk]): dict(r) for r in a.db.q(f"SELECT * FROM {kind} WHERE {self.pk} IN ({','.join('?' for _ in ids)})", ids)}
        self.winner = tk.IntVar(value=max(ids))
        top = tk.Frame(self, bg=CARD, padx=px(12), pady=px(12)); top.pack(fill='x')
        ttk.Button(top, text='Merge', style='Action.TButton', command=self.merge).pack(side='right', anchor='n', padx=px(6))
        ttk.Button(top, text='Cancel', style='Action.TButton', command=self.close_window).pack(side='right', anchor='n')
        # The texts wrap in a narrow window
        note = tk.Label(top, text=f'Select the winner. All linked {record_noun().lower()}s move to the winner. Blank winner fields are filled and alternate loser values are added to Notes.', bg=CARD, fg=TEXT, font=a.field_font,
            anchor='w', justify='left', wraplength=px(760))
        note.pack(side='left', fill='x', expand=True)
        note.bind('<Configure>', lambda e: note.configure(wraplength=max(px(160), e.width - px(6))) if int(float(str(note.cget('wraplength')))) != max(px(160), e.width - px(6)) else None)
        area = tk.Frame(self, bg=PAGE); area.pack(fill='both', expand=True, padx=px(12), pady=px(12))
        self.merge_canvas = tk.Canvas(area, bg=PAGE, highlightthickness=0, bd=0)
        self.merge_scroll = ModernScrollbar(area, self.merge_canvas.yview, width=12)
        self.merge_canvas.configure(yscrollcommand=self.merge_scroll.set)
        self.merge_body = tk.Frame(self.merge_canvas, bg=PAGE)
        self.merge_window = self.merge_canvas.create_window((0, 0), window=self.merge_body, anchor='nw')
        self.merge_canvas.pack(side='left', fill='both', expand=True)
        self.merge_scroll.pack(side='right', fill='y')
        self.merge_body.bind('<Configure>', lambda e: self.merge_canvas.configure(scrollregion=self.merge_canvas.bbox('all')))
        self.merge_canvas.bind('<Configure>', self.fit_merge)
        self.summaries = []
        self.merge_canvas.bind('<MouseWheel>', self.merge_mousewheel, add='+')
        self.merge_body.bind('<MouseWheel>', self.merge_mousewheel, add='+')
        for i, rid in enumerate(ids):
            row = self.rows[rid]
            box = tk.Frame(self.merge_body, bg=CARD, padx=px(9), pady=px(8), highlightbackground=EDGE, highlightthickness=1)
            box.grid(row=i, column=0, sticky='ew', pady=px(4))
            self.merge_body.grid_columnconfigure(0, weight=1)
            ttk.Radiobutton(box, text=f'Winner ID {rid}', variable=self.winner, value=rid).grid(row=0, column=0, sticky='w')
            summary = ' | '.join(str(row.get(k) or '') for k in ((['name', 'contact_first_name', 'contact_last_name'] if kind == 'organizations' else ['name', 'first_name', 'last_name']) + ['email', 'address', 'city', 'fixed_phone', 'mobile_phone']))
            summary_label = tk.Label(box, text=summary, bg=CARD, fg=TEXT, font=a.field_font, anchor='w', wraplength=px(1000), justify='left')
            summary_label.grid(row=0, column=1, sticky='w', padx=px(12)); self.summaries.append(summary_label)
        self.protocol('WM_DELETE_WINDOW', self.close_window); self.withdraw(); self.update_idletasks()
        width, height = child_size(a, 1250, 720)
        a.center_window(self, parent=a, width=width, height=height); a.finish_child_window(self)
    def fit_merge(self, event):
        self.merge_canvas.itemconfigure(self.merge_window, width=event.width)
        for label in self.summaries:
            label.configure(wraplength=max(px(160), event.width - max(0, label.winfo_x()) - px(40)))
    def merge_mousewheel(self, event):
        if not self.winfo_exists() or not self.merge_canvas.winfo_exists(): return
        widget = self.winfo_containing(event.x_root, event.y_root)
        current = widget; inside = False
        while current is not None:
            if current is self or current is self.merge_canvas or current is self.merge_body:
                inside = True; break
            current = getattr(current, 'master', None)
        if not inside: return None
        first, last = self.merge_canvas.yview()
        if first <= 0.0 and last >= 0.999999: return
        self.merge_canvas.yview_scroll(-3 if event.delta > 0 else 3, 'units'); return 'break'
    def close_window(self):
        self.destroy()
    def open_edit_windows(self):
        # Open edit windows for these records (they could save old values over the merge).
        return [w for w in self.a.winfo_children() if isinstance(w, EntityEdit) and w.winfo_exists() and w.kind == self.kind and int(w.key) in self.ids]
    def merge(self):
        # Messages use parent=self so they show above this window.
        winner = self.winner.get(); losers = [x for x in self.ids if x != winner]
        if not losers: return
        editing = self.open_edit_windows()
        if editing:
            editing[0].lift()
            return messagebox.showwarning('Merge', f'Close the Edit Record window for ID {", ".join(str(w.key) for w in editing)} before merging.', parent=self)
        if not messagebox.askyesno('Confirm Merge', f'Merge {len(losers)} record(s) into winner ID {winner}? One database backup will be created first.', default='no', parent=self):
            return
        # Re-read: records may have changed since this window opened.
        current = {int(r[self.pk]): dict(r) for r in self.a.db.q(f"SELECT * FROM {self.kind} WHERE {self.pk} IN ({','.join('?' for _ in self.ids)})", self.ids)}
        missing = [x for x in self.ids if x not in current]
        if missing:
            return messagebox.showerror('Merge', f'Record ID {", ".join(map(str,missing))} was merged or deleted after this window opened. Nothing was changed; close it and select again.', parent=self)
        self.rows = current
        backup = DBFILE.with_name('ariadne_key_before_merge.sqlite3')
        temporary = DBFILE.with_name('ariadne_key_before_merge.tmp.sqlite3')
        try:
            self.a.db.checkpoint()
            if temporary.exists(): temporary.unlink()
            target = sqlite3.connect(temporary)
            try: self.a.db.c.backup(target)
            finally: target.close()
            verify = sqlite3.connect(temporary)
            try:
                if verify.execute('PRAGMA quick_check').fetchone()[0] != 'ok':
                    raise RuntimeError('The pre-merge backup failed its integrity check.')
            finally: verify.close()
            os.replace(temporary, backup)
        except Exception as e:
            try:
                if temporary.exists(): temporary.unlink()
            except Exception: pass
            return messagebox.showerror('Merge Failed', 'No database records were changed. Backup creation failed:\n' + str(e), parent=self)
        w = dict(self.rows[winner])
        notes = [w.get('notes') or '', f'Merged records on {datetime.now().isoformat(timespec="seconds")}; winner ID {winner}.']
        reassigned = 0; fields = [k for k in w if k not in (self.pk, 'notes')]
        before_records = tuple(self.a.db.c.execute("SELECT COUNT(*),COUNT(record_type) FROM records").fetchone())
        before_details = self.a.db.c.execute('SELECT COUNT(*) FROM record_details').fetchone()[0]
        try:
            with self.a.db.c:
                for loser_id in losers:
                    loser = self.rows[loser_id]; changes = []
                    for field in fields:
                        lv = loser.get(field); wv = w.get(field)
                        if lv in (None, ''): continue
                        if wv in (None, ''):
                            self.a.db.c.execute(f'UPDATE {self.kind} SET {field}=? WHERE {self.pk}=?', (lv, winner))
                            w[field] = lv; changes.append(f'Filled blank {field} from loser {loser_id}: {lv}')
                        elif str(wv).strip().casefold() != str(lv).strip().casefold():
                            changes.append(f'Alternate {field} from loser {loser_id}: {lv}')
                    # Keep the merged record's notes in the winner's notes.
                    loser_notes = str(loser.get('notes') or '').strip()
                    if loser_notes and loser_notes.casefold() != str(w.get('notes') or '').strip().casefold():
                        changes.append(f'Notes from loser {loser_id}: {loser_notes}')
                    count = self.a.db.c.execute(f'UPDATE records SET {self.fk}=? WHERE {self.fk}=?', (winner, loser_id)).rowcount
                    reassigned += count; notes.extend(changes)
                    self.a.db.c.execute('INSERT INTO record_merge_audit(merged_at,entity_type,winner_id,loser_id,records_reassigned,before_json,after_json,notes_added) VALUES(?,?,?,?,?,?,?,?)', (datetime.now().isoformat(), self.kind, winner, loser_id, count, json.dumps(loser, default=str), json.dumps(w, default=str), '\n'.join(changes)))
                    self.a.db.c.execute(f'DELETE FROM {self.kind} WHERE {self.pk}=?', (loser_id,))
                self.a.db.c.execute(f'UPDATE {self.kind} SET notes=? WHERE {self.pk}=?', ('\n'.join(x for x in notes if x), winner))
                after_records = tuple(self.a.db.c.execute("SELECT COUNT(*),COUNT(record_type) FROM records").fetchone())
                after_details = self.a.db.c.execute('SELECT COUNT(*) FROM record_details').fetchone()[0]
                if before_records != after_records:
                    raise RuntimeError('Merge validation blocked a change to the records or their types.')
                if before_details != after_details:
                    raise RuntimeError('Merge validation blocked a change to the details rows.')
                if self.a.db.c.execute('PRAGMA foreign_key_check').fetchone():
                    raise RuntimeError('Merge validation detected a foreign-key problem.')
        except Exception as e:
            return messagebox.showerror('Merge Failed', 'The merge transaction was rolled back. The backup remains available.\n' + str(e), parent=self)
        LOG.info('Merged %s %s into ID %s (%s sample links moved)', self.kind, ', '.join(map(str, losers)), winner, reassigned)
        # Sample Search showing a merged-away record now shows the winner's samples.
        search = self.a.pages['record_search']
        kind = 'organizations' if self.kind == 'organizations' else 'contacts'
        if search.entity_filter_kind == kind and search.entity_filter_id in losers:
            search.entity_filter_id = winner
            label = w.get('name') if self.kind == 'organizations' else (w.get('name') or ', '.join(x for x in (w.get('last_name'), w.get('first_name')) if x))
            search.v.set(str(label or winner))
        self.a.refresh_all()
        messagebox.showinfo('Merge Complete', f'Merged into ID {winner}. {reassigned} {record_noun().lower()} link(s) reassigned.\nCreated database backup: {backup.name}', parent=self)
        self.close_window()

# Edit window for one organization or contact.
class EntityEdit(tk.Toplevel):
    def __init__(self, a, kind, key):
        super().__init__(a); self.withdraw(); self.a = a; self.kind = kind; self.key = key
        self.configure(bg=PAGE); self.title('Edit Record')
        keys = (['name', 'contact_first_name', 'contact_last_name'] if kind == 'organizations' else ['name', 'first_name', 'last_name']) + ['address', 'city', 'state_province', 'postal_code', 'email', 'mobile_phone', 'fixed_phone', 'fax', 'notes']
        self.pk = 'organization_id' if kind == 'organizations' else 'contact_id'
        r = a.db.q(f'SELECT * FROM {kind} WHERE {self.pk}=?', (key,))[0]; self.v = {}
        # Fields scroll; Save / Delete / Close stay visible (fits 1366 x 768).
        outer = tk.Frame(self, bg=CARD, padx=px(24), pady=px(20))
        outer.pack(fill='both', expand=True, padx=px(20), pady=px(20))
        self.bar_area = tk.Frame(outer, bg=CARD); self.bar_area.pack(side='bottom', fill='x')
        area = tk.Frame(outer, bg=CARD); area.pack(side='top', fill='both', expand=True)
        self.fields_canvas = tk.Canvas(area, bg=CARD, highlightthickness=0, bd=0)
        self.fields_scroll = ModernScrollbar(area, self.fields_canvas.yview, width=12, track_color=CARD)
        self.fields_canvas.configure(yscrollcommand=self.fields_scroll_set)
        self.fields_canvas.pack(side='left', fill='both', expand=True)
        b = tk.Frame(self.fields_canvas, bg=CARD); self.fields = b
        self.fields_window = self.fields_canvas.create_window((0, 0), window=b, anchor='nw')
        b.bind('<Configure>', lambda e: self.fields_canvas.configure(scrollregion=self.fields_canvas.bbox('all')))
        self.fields_canvas.bind('<Configure>', lambda e: self.fields_canvas.itemconfigure(self.fields_window, width=e.width))
        b.grid_columnconfigure(0, minsize=px(180)); b.grid_columnconfigure(1, weight=1)
        # for the edit-conflict check in save()
        self.loaded_version = record_version(a.db, kind, key); self.loaded_at = opened_now()
        self.entries = []
        for i, k in enumerate(keys):
            field_id = ('organization.' if kind == 'organizations' else 'contact.') + k
            label = name_text(tk.Label(b, bg=CARD, fg=TEXT, font=a.field_font), field_id)
            label.grid(row=i, column=0, sticky='ne' if k == 'notes' else 'e', padx=(0, px(12)), pady=px(4))
            if k == 'notes':
                w = LocalScrollText(b, a.input_font, height=5, width=55)
                w.grid(row=i, column=1, sticky='ew', pady=px(4)); w.insert('1.0', r[k] or ''); self.v[k] = w
                hide_row(field_id, label, w)  # hidden rows keep their saved values
            else:
                v = tk.StringVar(value=r[k] or ''); self.v[k] = v
                entry = ttk.Entry(b, textvariable=v, width=55, font=a.input_font)
                entry.grid(row=i, column=1, sticky='ew', pady=px(4))
                entry.bind('<FocusOut>', self.clear_entry_selection, add='+')
                entry.bind('<Tab>', self.tab_from_entry, add='+')
                entry.bind('<Shift-Tab>', self.shift_tab_from_entry, add='+'); self.entries.append(entry)
                hide_row(field_id, label, entry)
        bar = tk.Frame(self.bar_area, bg=CARD); bar.pack(pady=(px(18), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(12))
        ttk.Button(bar, text='Delete', style='Action.TButton', command=self.delete).pack(side='left', padx=px(12))
        ttk.Button(bar, text='Close', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(12))
        self.protocol('WM_DELETE_WINDOW', self.destroy); a.apply_widget_fonts(self); self.update_idletasks()
        # As tall as the fields need, never taller than the screen.
        chrome = outer.winfo_reqheight() - area.winfo_reqheight() + px(40) + px(50)
        self.fields_canvas.configure(width=b.winfo_reqwidth(), height=max(px(160), min(b.winfo_reqheight(), screen_h(self) - chrome)))
        for child in b.winfo_children():
            if isinstance(child, LocalScrollText):
                child.text.bind('<FocusIn>', lambda e, c=child: self.show_field(c), add='+')
            else: child.bind('<FocusIn>', lambda e: self.show_field(e.widget), add='+')
        self.minsize(px(460), px(320))  # the boxes get shorter
        a.center_window(self, parent=a); a.finish_child_window(self)
    def fields_scroll_set(self, first, last):
        self.fields_scroll.set(first, last)
        if float(first) <= 0 and float(last) >= 0.999999: self.fields_scroll.pack_forget()
        elif not self.fields_scroll.winfo_ismapped():
            self.fields_scroll.pack(side='right', fill='y', padx=(px(8), 0))
    def fields_wheel(self, event):
        first, last = self.fields_canvas.yview()
        if first <= 0 and last >= 0.999999: return 'break'
        self.fields_canvas.yview_scroll(-3 if event.delta > 0 else 3, 'units'); return 'break'
    def show_field(self, widget):
        # Tab into a hidden field scrolls it into view.
        try:
            top = widget.winfo_rooty() - self.fields.winfo_rooty(); bottom = top + widget.winfo_height()
            total = max(1, self.fields.winfo_height())
            first, last = self.fields_canvas.yview(); view_top, view_bottom = first * total, last * total
            if top < view_top: self.fields_canvas.yview_moveto(max(0, top - px(8)) / total)
            elif bottom > view_bottom:
                self.fields_canvas.yview_moveto(max(0, bottom - (view_bottom - view_top) + px(8)) / total)
        except tk.TclError: pass
    def clear_entry_selection(self, event):
        entry = event.widget
        try: entry.selection_clear(); entry.icursor('end')
        except Exception: pass
    def tab_from_entry(self, event):
        self.clear_entry_selection(event); event.widget.tk_focusNext().focus_set(); return 'break'
    def shift_tab_from_entry(self, event):
        self.clear_entry_selection(event); event.widget.tk_focusPrev().focus_set(); return 'break'
    def network_changed(self, who, when):
        network_banner(self, network_change_text(who, when, L('tab.organization' if self.kind == 'organizations' else 'tab.contact').lower()), self.reload_from_network, before=self.winfo_children()[0])
    def reload_from_network(self):
        clear_network_banner(self)
        rows = self.a.db.q(f'SELECT * FROM {self.kind} WHERE {self.pk}=?', (self.key,))
        if not rows: return messagebox.showinfo('Reload', 'This record no longer exists.', parent=self)
        for k, v in self.v.items():
            if isinstance(v, LocalScrollText): v.delete('1.0', 'end'); v.insert('1.0', rows[0][k] or '')
            else: v.set(rows[0][k] or '')
        self.loaded_at = opened_now(); self.loaded_version = record_version(self.a.db, self.kind, self.key)
    def save(self):
        data = {k: (v.get('1.0', 'end-1c').strip() if isinstance(v, LocalScrollText) else v.get().strip()) or None for k, v in self.v.items()}
        self.a.db.begin_write()
        try:
            rows = self.a.db.q(f'SELECT * FROM {self.kind} WHERE {self.pk}=?', (self.key,))
            # Changed since this window opened: refuse rather than overwrite.
            if rows and record_version(self.a.db, self.kind, self.key) != getattr(self, 'loaded_version', None):
                message = conflict_message(self.a.db, self.kind, self.key, getattr(self, 'loaded_at', None))
                self.a.db.release(); return messagebox.showerror('Save', message, parent=self)
            # as on the network pages
            if rows:
                data = entity_from_form(self.kind, data, rows[0])
            saved = self.a.db.update(self.kind, self.pk, self.key, data)
        except Exception as e: self.a.db.release(); return messagebox.showerror('Save', str(e), parent=self)
        # Merged or deleted meanwhile: say so instead of seeming to save.
        if not saved:
            return messagebox.showerror('Save', f'Record ID {self.key} was merged or deleted after this window opened. Your changes were not saved.', parent=self)
        changes = changed_fields(dict(rows[0]), data)
        if changes: log_change(self.a.db, HOST_USER, None, self.kind, self.key, 'edit', changes)
        self.a.refresh_all(); self.destroy()
    def delete(self):
        if self.kind in ('organizations', 'contacts'):
            column = 'organization_id' if self.kind == 'organizations' else 'contact_id'
            used = self.a.db.q(f'SELECT COUNT(*) FROM records WHERE {column}=?', (self.key,))[0][0]
            if used:
                noun = L('tab.organization' if self.kind == 'organizations' else 'tab.contact').lower()
                search = L('tab.organization_search' if self.kind == 'organizations' else 'tab.contact_search')
                return messagebox.showerror('Delete', f'This {noun} cannot be deleted because {used} sample{"s" if used!=1 else ""} use{"" if used!=1 else "s"} it.\n\nTo combine it with another {noun}, use Merge in {search}.', parent=self)
        if messagebox.askyesno('Confirm', 'Delete this record?', default='no', parent=self):
            try:
                self.a.db.x(f'DELETE FROM {self.kind} WHERE {self.pk}=?', (self.key,))
                log_change(self.a.db, HOST_USER, None, self.kind, self.key, 'delete', {})
                self.a.refresh_all(); self.destroy()
            except Exception as e: messagebox.showerror('Delete', str(e), parent=self)

# Pick a record to open on the Results tab.
class DetailsRecordFinder(tk.Toplevel):
    def __init__(self, details_page, rows):
        super().__init__(details_page.a); self.withdraw(); self.details_page = details_page
        self.title(f'Select {record_noun()}'); self.minsize(*px_size(self, 480, 360)); self.configure(bg=PAGE)
        tk.Label(self, text=f'Select {record_noun()}', bg=PAGE, fg=TITLE_FG, font=details_page.a.heading_font).pack(anchor='w', padx=px(16), pady=(px(14), px(8)))
        area = tk.Frame(self, bg=PAGE); area.pack(fill='both', expand=True, padx=px(16), pady=(0, px(8)))
        cols = ('record', 'received', 'pet', 'organization', 'contact')
        self.t = ttk.Treeview(area, columns=cols, show='headings', selectmode='browse')
        for c, field_id, width in [('record', 'record.record_number', 130), ('received', 'record.received_date', 110), ('pet', 'record.subject_name', 170), ('organization', 'record.organization', 280), ('contact', 'record.contact', 230)]:
            name_heading(self.t, c, field_id); self.t.column(c, width=px(width), anchor='w', stretch=True)
        self.scroll = ModernScrollbar(area, self.t.yview, width=12)
        self.t.configure(yscrollcommand=self.scroll.set); self.scroll.pack(side='right', fill='y')
        self.t.pack(side='left', fill='both', expand=True)
        if not shown('record.received_date'):
            self.t['displaycolumns'] = [c for c in cols if c != 'received']
        for r in rows: self.t.insert('', 'end', iid=str(r[0]), values=tuple(r))
        side_scroll(self.t, area)
        self.t.bind('<Configure>', lambda e: schedule_fit(self, self.t, details_page.a), add='+')
        self.t.bind('<Double-1>', lambda e: self.choose())
        bar = tk.Frame(self, bg=PAGE); bar.pack(fill='x', padx=px(16), pady=(0, px(14)))
        ttk.Button(bar, text=f'Open {L("tab.details")}', style='Action.TButton', command=self.choose).pack(side='left')
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(10))
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.update_idletasks()
        width, height = child_size(details_page.a, 1050, 620)
        details_page.a.center_window(self, parent=details_page.a, width=width, height=height)
        details_page.a.finish_child_window(self)
        self.t.focus_set()
    def choose(self):
        selected = self.t.selection()
        if selected: self.details_page.open(selected[0]); self.destroy()

# ---- Reports ----
# Shared by the Results tab and the network pages; they only read the database.
# Everything a report needs for record n (names joined in).
# the report heading's lines, set in Edit Report
REPORT_HEADING_DEFAULTS = {'title': REPORT_TITLE, 'subtitle': REPORT_SUBTITLE, 'contact': REPORT_CONTACT}
REPORT_HEADING_LABELS = {'title': 'Laboratory Name', 'subtitle': 'Title', 'contact': 'Contact Information'}
REPORT_HEADING_MAX = 120
# Contact Information takes a whole address, phone numbers and e-mail on several lines
REPORT_CONTACT_MAX = 300; REPORT_CONTACT_LINES = 6
def clean_heading(key, value):
    # Spaces tidied; Contact Information keeps its line breaks (empty lines left out).
    value = str(value or '')
    if key != 'contact': return ' '.join(value.split())
    return '\n'.join(x for x in (' '.join(line.split()) for line in value.splitlines()) if x)
def limit_entry(entry, maximum):
    # a one-line box that takes at most this many characters: a key past the end does nothing, and a
    # paste is cut to what still fits. Line breaks in pasted text become spaces.
    check = entry.register(lambda after: len(after) <= maximum or len(after) < len(entry.get()))
    entry.configure(validate='key', validatecommand=(check, '%P'))
    def paste(event=None):
        try: text = ' '.join(entry.clipboard_get().split())
        except tk.TclError: return 'break'
        if entry.selection_present(): entry.delete('sel.first', 'sel.last')
        entry.insert('insert', text[:max(0, maximum - len(entry.get()))])
        return 'break'
    entry.bind('<<Paste>>', paste); return entry
def fit_text(text, before, after, maximum, lines):
    # The part of text that still fits between before and after: at most `maximum` characters and `lines` lines in all.
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    if lines is not None:
        room = max(0, lines - 1 - (before + after).count('\n')); parts = text.split('\n')
        if len(parts) - 1 > room: text = '\n'.join(parts[:room+1])
    return text[:max(0, maximum - len(before) - len(after))]
def limit_text(widget, maximum, lines, cut=None):
    # the same for a box of several lines (typing, Enter, paste). lines None: any number of lines, and a
    # paste keeps its empty ones. cut(number): called when the end of a paste did not fit.
    def fitting(text):
        chosen = widget.tag_ranges('sel')
        start, end = (chosen[0], chosen[1]) if chosen else ('insert', 'insert')
        return fit_text(text, widget.get('1.0', start), widget.get(end, 'end-1c'), maximum, lines)
    def paste(event=None):
        try: whole = widget.clipboard_get().replace('\r\n', '\n').replace('\r', '\n')
        except tk.TclError: return 'break'
        if lines is not None: whole = re.sub(r'\s*\n\s*', '\n', whole).strip('\n')  # (no empty lines)
        text = fitting(whole)
        if text:
            widget.edit_separator()
            if widget.tag_ranges('sel'): widget.delete('sel.first', 'sel.last')
            widget.insert('insert', text); widget.edit_separator(); widget.see('insert')
        if cut and len(text) < len(whole): cut(len(whole) - len(text))
        return 'break'
    def key(event):
        # a letter or Enter that no longer fits does nothing (Ctrl shortcuts, arrows and Backspace work as usual;
        # AltGr letters arrive as Ctrl + Alt)
        shortcut = event.state & 0x4 and not event.state & 0x20000
        text = '\n' if event.keysym in ('Return', 'KP_Enter') else event.char if event.char and event.char.isprintable() and not shortcut else ''
        if text and not fitting(text): return 'break'
    widget.bind('<<Paste>>', paste); widget.bind('<Key>', key); return widget
REPORT_TEMPLATES_MAX = 50; REPORT_TEXT_MAX = 20000  # saved texts; characters after the results
# line spacing of the text after the results, as Word names it
REPORT_SPACINGS = {'single': 'Single', '1.5': '1.5 Lines', 'double': 'Double'}; REPORT_STYLE_RANGES_MAX = 2000
def clean_report_style(style, length):
    # {'spacing', 'bold': [[start, end], ...], 'underline': [...]} with sorted, merged ranges inside
    # 0..length; None when there is nothing to keep (single spacing, no bold, no underline).
    style = style if isinstance(style, dict) else {}
    out = {'spacing': style.get('spacing') if style.get('spacing') in REPORT_SPACINGS else 'single'}
    for key in ('bold', 'underline'):
        pairs = []
        for pair in style.get(key) or []:
            try: a, b = max(0, int(pair[0])), min(int(length), int(pair[1]))
            except (TypeError, ValueError, IndexError): continue
            if a < b: pairs.append([a, b])
        merged = []
        for a, b in sorted(pairs):
            if merged and a <= merged[-1][1]: merged[-1][1] = max(merged[-1][1], b)
            else: merged.append([a, b])
        if merged: out[key] = merged[:REPORT_STYLE_RANGES_MAX]
    return out if (out['spacing'] != 'single' or 'bold' in out or 'underline' in out) else None
def report_style_text(style):
    # Change History: the formatting in words
    if not style: return 'none'
    parts = [REPORT_SPACINGS[style.get('spacing', 'single')]]
    for key, word in (('bold', 'bold'), ('underline', 'underlined')):
        n = len(style.get(key) or [])
        if n: parts.append(f'{word} in {n} place{"s" if n != 1 else ""}')
    return ', '.join(parts)
LOGO_FILE_MAX = 5 * 1024 * 1024; LOGO_PIXELS_MAX = 40_000_000; LOGO_STORED = (1200, 600)
def logo_pixels(png):
    # (width, height) of a stored PNG logo, or None.
    import struct
    if not png or png[:8] != b'\x89PNG\r\n\x1a\n': return None
    return struct.unpack('>II', png[16:24])
def prepare_logo(path):
    # A PNG or JPG chosen for the report: checked (size, real image type, pixel count), then saved
    # again as a plain PNG of at most 1200 x 600 pixels (no hidden data from the original file is kept).
    import io
    from PIL import Image
    path = Path(path)
    if path.stat().st_size > LOGO_FILE_MAX:
        raise ValueError('The picture is larger than 5 MB. Choose a smaller PNG or JPG file.')
    Image.MAX_IMAGE_PIXELS = LOGO_PIXELS_MAX
    try:
        with Image.open(path, formats=['PNG', 'JPEG']) as img:
            if img.width * img.height > LOGO_PIXELS_MAX:
                raise ValueError('The picture has too many pixels. Choose a smaller PNG or JPG file.')
            img.load(); img = img.convert('RGBA') if img.mode in ('RGBA', 'LA', 'P') else img.convert('RGB')
    except (Image.DecompressionBombError, Image.UnidentifiedImageError, OSError, SyntaxError):
        raise ValueError('That file is not a PNG or JPG picture Ariadne Key can use.') from None
    img.thumbnail(LOGO_STORED)
    out = io.BytesIO(); img.save(out, format='PNG', optimize=True); return out.getvalue()
def report_file_stem(n):
    # Record number made safe for a file name (Windows forbids / \\ : * ? " < > |).
    return re.sub(r'[^A-Za-z0-9._-]', '_', str(n or ''))[:60] or 'record'
def report_record(db, n):
    row = db.q("""SELECT s.*,c.name organization_name,c.contact_first_name,c.contact_last_name,
   COALESCE(NULLIF(trim(o.name),''),NULLIF(trim(COALESCE(o.last_name,'')||CASE WHEN trim(COALESCE(o.last_name,''))<>'' AND trim(COALESCE(o.first_name,''))<>'' THEN ', ' ELSE '' END||COALESCE(o.first_name,'')),''),'') contact_display,
   o.first_name contact_given_name,o.last_name contact_family_name
   FROM records s LEFT JOIN organizations c ON c.organization_id=s.organization_id LEFT JOIN contacts o ON o.contact_id=s.contact_id
   WHERE s.record_number=?""", (n,))[0]
    owner = (str(row['contact_family_name'] or '').strip() + ', ' + str(row['contact_given_name'] or '').strip()).strip(', ')
    if not owner: owner = str(row['contact_display'] or '')
    return {'record_number': row['record_number'], 'status': row['status'] or '', 'description': row['field_05'] or row['notes'] or '',
        'field_05': row['field_05'] or '', 'notes': row['notes'] or '',  # each its own report row
        'field_04': row['field_04'] or '', 'contact': owner, 'contact_first_name': row['contact_first_name'] or '',
        'contact_last_name': row['contact_last_name'] or '', 'organization_label': row['organization_name'] or '',
        'doctor': row['organization_name'] or '', 'organization': row['organization_name'] or '',
        'organization_name': row['organization_name'] or '', 'field_03': row['field_03'] or '',
        'field_02': row['field_02'] or '', 'subject_name': row['subject_name'] or '',
        'category_original': row['category'] or '', 'category_normalized': row['category'] or '',
        'subcategory': row['subcategory'] or '', 'field_01': row['field_01'] or '', 'record_date': show_date(row['received_date']),
        'raw_json': '{}'}
def report_rows(db, n):
    # Saved rows with text, within the current rows and columns.
    rows, cols = db.detail_layout(); saved = db.detail_rows(n)
    return [saved[i][:cols] for i in range(1, rows + 1) if i in saved and any(saved[i][:cols])]
def report_parts(db, n):
    reported = db.q('SELECT completed_date FROM records WHERE record_number=?', (n,))[0][0] or ''
    titles = [RL(f'details.col{i}') for i in range(1, db.detail_layout()[1] + 1)]
    labels = {k: RL('record.' + k) for k in REPORT_FIELDS}
    record = report_record(db, n)
    # the clinic's doctor, this record's text after the results, the report logo
    record['doctor'] = ' '.join(x for x in (str(record.get('contact_first_name') or '').strip(), str(record.get('contact_last_name') or '').strip()) if x)
    record['report_text'] = db.report_text(n); record['logo_png'] = db.report_logo()
    record['letterhead'] = db.report_letterhead()  # set in Edit Report
    record['report_style'] = db.report_style(n)  # bold, underline, line spacing
    # rows hidden with Edit Page
    record['hidden'] = sorted(k for k in REPORT_FIELDS if not shown('record.' + k))
    return record, report_rows(db, n), titles, show_date(reported), labels
def create_report_docx(db, n, target):
    generate_report_docx(target, *report_parts(db, n))
def create_report_pdf(db, n, target):
    # Made by Ariadne Key itself (ReportLab), laid out like the Word report; no Microsoft Word needed.
    # Written to a temporary file first, so a failed report never leaves half a PDF under the chosen name.
    target = Path(target); temp = target.with_name(target.name + '.part')
    try:
        generate_report_pdf(temp, *report_parts(db, n)); os.replace(temp, target)
    finally:
        try: temp.unlink(missing_ok=True)
        except OSError: pass
    return target

class DetailsPage(tk.Frame):
    # Results grid: rows x columns of text per record (Edit Page sets size and column names).
    def __init__(self, p, a, close_command=None):
        super().__init__(p, bg=PAGE); self.a = a; self.n = None; self.close_command = close_command
        self.focus_column = 1
        h = tk.Frame(self, bg=CARD, padx=px(12), pady=px(12)); h.pack(fill='x', padx=px(18), pady=px(16))
        h.grid_columnconfigure(9, weight=1)
        top = tk.Frame(h, bg=CARD); top.grid(row=0, column=0, columnspan=10, sticky='ew', pady=(0, px(9)))
        self.lab = tk.Label(top, text=L('tab.details'), bg=CARD, fg=TITLE_FG, font=self.a.heading_font, anchor='w')
        self.lab.pack(side='left', fill='x', expand=True)
        self.record_var = tk.StringVar()
        # Edit Page moved to the button row below, left of Paste From Spreadsheet, with Edit Report.
        tk.Label(h, text=L('tab.record_search'), bg=CARD, fg=TEXT, font=self.a.field_font).grid(row=1, column=0, sticky='w', padx=(0, px(7)))
        self.search_entry = ttk.Entry(h, textvariable=self.record_var, width=17, style='CompactSearch.TEntry')
        self.search_entry.grid(row=1, column=1, sticky='w', padx=(0, px(6)))
        self.search_entry.bind('<Return>', lambda e: self.search_record())
        ttk.Button(h, text='Search', style='Small.TButton', command=self.search_record).grid(row=1, column=2, padx=px(3))
        ttk.Button(h, text='Clear Search', style='Small.TButton', command=self.clear_search).grid(row=1, column=3, padx=(px(3), px(18)))
        actions = tk.Frame(h, bg=CARD)
        actions.grid(row=2, column=0, columnspan=10, sticky='ew', pady=(px(10), 0))
        actions.grid_columnconfigure(9, weight=1)
        # Each button can be hidden with Settings > Page Setup. Add Test Type (another Test Type for this sample, with its analytes) and Delete Rows
        ordered = [('Edit Page', lambda: NameEditorDialog(self.a, self._popup_parent(), 'details'), 'edit_page'), ('Edit Report', self.edit_report, 'edit_report'),
            (None, self.edit_tests, 'edit_analytes'), (None, self.add_test_type, 'add_type'), ('Paste Spreadsheet', self.paste, 'paste'),
            (None, self.copy_details, 'copy'), ('Generate Docx Report', self.generate_word_report, 'docx'), ('Generate PDF Report', self.generate_pdf_report, 'pdf'),
            (None, self.clear, 'clear'), ('Delete Rows', self.delete_rows, 'delete_rows'), ('Open New Window', self.open_details_window, 'open_window'),
            ('Save and Close', self.save_close, 'save_close')]
        self.actions = actions; self.action_buttons = []; self._action_rows = None
        for text, command, key in ordered:
            b = ttk.Button(actions, text=text or '', style='Small.TButton', command=command)
            # these follow the renamable names: Edit Analyte List / Edit Item List, Copy Results / Copy Items ...
            if text is None:
                name_text(b, *{'edit_analytes': ('details.col1', 'Edit {} List'), 'add_type': ('record.record_type', 'Add {}'),
                        'copy': ('tab.details', 'Copy {}'), 'clear': ('tab.details', 'Clear {}')} [key])
            self.action_buttons.append(b); page_button(b, 'details.' + key, self.layout_actions)
        # Buttons wrap to extra rows when the window is narrow.
        h.bind('<Configure>', lambda e: self.after_idle(self.layout_actions), add='+')
        actions.bind('<Configure>', lambda e: self.after_idle(self.layout_actions), add='+')
        self.layout_actions()
        area = tk.Frame(self, bg=PAGE); area.pack(fill='both', expand=True, padx=px(18), pady=(0, px(18)))
        self.columns = tuple(f'c{i}' for i in range(1, DETAIL_COLUMNS_MAX + 1))
        # several rows can be selected (Shift / Ctrl + click): Delete removes them (asks first), Ctrl+C
        # copies them
        self.t = ttk.Treeview(area, columns=self.columns, show='headings', selectmode='extended')
        for c, width in zip(self.columns, (200, 260, 140, 200, 240, 180, 180, 180)):
            self.t.column(c, width=px(width), anchor='w', stretch=True)
        self.apply_titles()
        self.scroll = ModernScrollbar(area, self.t.yview, width=12)
        self.t.configure(yscrollcommand=self.scroll.set); self.scroll.pack(side='right', fill='y')
        self.t.pack(side='left', fill='both', expand=True)
        side_scroll(self.t, area)
        self.t.bind('<Configure>', lambda e: self.fit_columns(), add='+'); register_fit_owner(self)
        self.t.bind('<Double-1>', self.edit_cell); self.t.bind('<Button-1>', self.remember_column, add='+')
        self.t.bind('<Delete>', lambda e: (self.delete_rows(), 'break')[1])
        for sequence in ('<Control-c>', '<Control-C>'):
            self.t.bind(sequence, lambda e: (self.copy_selected(), 'break')[1])
        for sequence in ('<Control-a>', '<Control-A>'):
            self.t.bind(sequence, lambda e: (self.t.selection_set(self.t.get_children()), 'break')[1])
    def rescaled(self, ratio): self._action_rows = None; self.layout_actions(); self.fit_columns()
    def layout_actions(self):
        # The buttons go left to right with the same gap, starting a new row only when the next one does
        # not fit (placed, so rows no longer share column widths: no gaps, nothing past the window's edge).
        try:
            if not self.actions.winfo_exists(): return
            avail = self.actions.winfo_width()
            if avail <= px(50):
                holder = self.actions.master; avail = holder.winfo_width() - 2 * int(holder.cget('padx'))
            if avail <= px(50): avail = 10**6
            gap = px(6); rows = [[]]; used = 0
            for button in self.action_buttons:
                if button_hidden(button): button.place_forget()  # Page Setup
            for index, button in enumerate(self.action_buttons):
                if button_hidden(button): continue
                width = button.winfo_reqwidth()
                if rows[-1] and used + width > avail: rows.append([]); used = 0
                rows[-1].append(index); used += width + gap
            layout = (tuple(tuple(r) for r in rows), tuple(b.winfo_reqwidth() for b in self.action_buttons), HIDDEN_BUTTONS)
            if layout == self._action_rows: return
            self._action_rows = layout
            height = max((b.winfo_reqheight() for b in self.action_buttons), default=0); y = 0
            for r, indexes in enumerate(layout[0]):
                x = 0
                for index in indexes:
                    button = self.action_buttons[index]; button.place(x=x, y=y)
                    x += button.winfo_reqwidth() + gap
                y += height + gap
            self.actions.configure(height=max(1, y - gap))
        except tk.TclError: pass
    def update_title(self):
        if not self.n: self.lab['text'] = L('tab.details'); return
        # all its Test Types
        record_type = self.record_type if shown('record.record_type') else ''
        title = (f'{record_type} ' if record_type else '') + f"{L('tab.details')}: {self.n}" + (f' {self.subject_name}' if self.subject_name else '')
        self.lab['text'] = title
        top = self.winfo_toplevel()
        if isinstance(top, tk.Toplevel): top.title(title)
    def fit_columns(self): schedule_fit(self, self.t, self.a)
    def layout(self): return self.a.db.detail_layout()
    def apply_titles(self):
        # Show only the current columns, headed by their screen names.
        cols = self.layout()[1]; self.t['displaycolumns'] = self.columns[:cols]
        for i, c in enumerate(self.columns, start=1): self.t.heading(c, text=L(f'details.col{i}'), anchor='w')
    def search_rows(self, text):
        like = '%' + text.lower() + '%'
        return self.a.db.q("""SELECT s.record_number,COALESCE(s.received_date,''),COALESCE(s.subject_name,''),trim(COALESCE(c.name,'')||CASE WHEN COALESCE(c.contact_first_name,'')||COALESCE(c.contact_last_name,'')<>'' THEN ' - '||trim(COALESCE(c.contact_first_name,'')||' '||COALESCE(c.contact_last_name,'')) ELSE '' END),trim(COALESCE(o.name,'')||CASE WHEN COALESCE(o.first_name,'')||COALESCE(o.last_name,'')<>'' THEN ' '||trim(COALESCE(o.first_name,'')||' '||COALESCE(o.last_name,'')) ELSE '' END) FROM records s LEFT JOIN organizations c ON c.organization_id=s.organization_id LEFT JOIN contacts o ON o.contact_id=s.contact_id WHERE lower(COALESCE(s.record_number,'')||' '||COALESCE(s.subject_name,'')||' '||COALESCE(s.notes,'')||' '||COALESCE(c.name,'')||' '||COALESCE(c.contact_first_name,'')||' '||COALESCE(c.contact_last_name,'')||' '||COALESCE(o.name,'')||' '||COALESCE(o.first_name,'')||' '||COALESCE(o.last_name,'')) LIKE ? ORDER BY """ + record_order_sql('s') + """ LIMIT 300""", (like,))
    def search_record(self):
        text = self.record_var.get().strip()
        if not text:
            return messagebox.showinfo(L('tab.details'), f"Enter {L('record.record_number')}, {L('record.subject_name')}, {L('record.contact')} or {L('record.organization')}, then click Search.")
        exact = self.a.db.q('SELECT record_number FROM records WHERE upper(record_number)=upper(?)', (text,))
        if exact: return self.open(exact[0][0])
        rows = self.search_rows(text)
        if not rows:
            return messagebox.showinfo(L('tab.details'), f'No matching {record_noun().lower()}s were found.')
        if len(rows) == 1: return self.open(rows[0][0])
        DetailsRecordFinder(self, rows)
    def clear_search(self):
        self.n = None; self.record_var.set(''); self.lab['text'] = L('tab.details')
        self.t.delete(*self.t.get_children()); self.search_entry.focus_set()
    def refresh_keep(self, n=None):
        # After a network change: same record (or its new number), keeping selection and scroll.
        selected = self.t.selection(); y = self.t.yview()[0]
        self.open(n or self.n)
        keep = [i for i in selected if self.t.exists(i)]
        if keep: self.t.selection_set(keep); self.t.focus(keep[0])
        self.t.yview_moveto(y)
    def open(self, n):
        rows = self.a.db.q("SELECT COALESCE(record_type,''),COALESCE(subject_name,'') AS subject_name FROM records WHERE record_number=?", (n,))
        if not rows:
            return messagebox.showerror(L('tab.details'), f"{L('record.record_number')} was not found.")
        self.test_types = record_test_types(self.a.db, n)  # one or more
        self.record_type = types_text(self.test_types); self.subject_name = str(rows[0][1] or '').strip()
        self.n = n; self.record_var.set(n); self.update_title(); self.category = record_category(self.a.db, n)
        self.test_type = self.test_types[0] if self.test_types else ''
        self.refresh()
    def rows(self):
        # [(row_no, [col1..colN]), ...] for every row of the layout.
        if not self.n: return []
        saved = self.a.db.detail_rows(self.n); rows, cols = self.layout()
        return [(i, saved.get(i, [''] * DETAIL_COLUMNS_MAX)[:cols]) for i in range(1, rows + 1)]
    def refresh(self):
        self.apply_titles(); self.t.delete(*self.t.get_children()); self.loaded_at = opened_now()
        self.loaded_version = record_version(self.a.db, 'details', self.n) if self.n else None
        for row_no, values in self.rows(): self.t.insert('', 'end', iid=str(row_no), values=tuple(values))
        self.fit_columns()
    def open_details_window(self):
        if not self.n: return messagebox.showinfo(L('tab.details'), f'Open {a_record()} first.')
        DetailsWindow(self.a, self.n)
    def save_close(self):
        if self.close_command: self.close_command()
        else: self.clear_search(); self.a.show('record_search')
    def copy_details(self):
        # Filled rows as tab-separated text for Excel or Word. only the columns ticked under Copy in
        # Results > Edit Page (every column until chosen), left to right.
        if not self.n: return messagebox.showinfo(L('tab.details'), f'Open {a_record()} first.')
        chosen = self.a.db.detail_column_choice('copy')
        if not chosen:
            return messagebox.showinfo(f'Copy {L("tab.details")}', f'No columns are chosen for Copy {L("tab.details")}. Choose them in {L("tab.details")} > Edit Page.', parent=self._popup_parent())
        picked = [[spreadsheet_text(values[c-1]) if c - 1 < len(values) else '' for c in chosen] for row_no, values in self.rows()]
        filled = [v for v in picked if any(v)]
        if not filled:
            return messagebox.showinfo(L('tab.details'), 'There is nothing to copy.', parent=self._popup_parent())
        self.clipboard_clear(); self.clipboard_append('\n'.join('\t'.join(v) for v in filled))
        self.update_idletasks()
        self._center_notice(f'Copy {L("tab.details")}', f'{len(filled)} row{"s" if len(filled)!=1 else ""} copied.')
    def copy_selected(self):
        # Ctrl+C: the selected rows (Shift / Ctrl + click), in their order, as cells for a spreadsheet (tabs
        # between columns, one line per row), so they paste into the same rows and columns.
        chosen = set(self.t.selection()); picked = [i for i in self.t.get_children() if i in chosen]
        if not picked: return
        cols = self.layout()[1]
        lines = ['\t'.join(spreadsheet_text(v) for v in list(self.t.item(i, 'values'))[:cols]) for i in picked]
        self.clipboard_clear(); self.clipboard_append('\n'.join(lines)); self.update_idletasks()
    def delete_rows(self):
        # Delete Rows / the Delete key: the selected rows are removed after asking; the rows below move up.
        if not self.n:
            return messagebox.showinfo(L('tab.details'), f'Open {a_record()} first.', parent=self._popup_parent())
        picked = sorted(int(i) for i in self.t.selection())
        if not picked:
            return messagebox.showinfo('Delete Rows', 'Select the rows to delete first (Shift + click or Ctrl + click selects more than one).', parent=self._popup_parent())
        what = f'row {picked[0]}' if len(picked) == 1 else f'these {len(picked)} rows'
        if not messagebox.askyesno('Delete Rows', f'Delete {what} from the {L("tab.details")} of {self.n}? The rows below move up. This cannot be undone.',
            default='no', parent=self._popup_parent()):
            return
        try: self.a.db.begin_write()
        except sqlite3.OperationalError:
            return messagebox.showerror('Delete Rows', 'The database is busy (someone may be saving on the network). Try again.', parent=self._popup_parent())
        try:
            if record_version(self.a.db, 'details', self.n) != getattr(self, 'loaded_version', None):
                message = conflict_message(self.a.db, 'details', self.n, getattr(self, 'loaded_at', None))
                self.a.db.release(); messagebox.showerror('Delete Rows', message, parent=self._popup_parent())
                return self.refresh()
            saved = self.a.db.detail_rows(self.n); gone = set(picked)
            kept = {r - sum(1 for g in picked if g < r): values for r, values in saved.items() if r not in gone}
            names = ','.join(f'col{i}' for i in range(1, DETAIL_COLUMNS_MAX + 1))
            marks = ','.join('?' * DETAIL_COLUMNS_MAX)
            self.a.db.c.execute('DELETE FROM record_details WHERE record_number=?', (self.n,))
            self.a.db.c.executemany(f'INSERT INTO record_details(record_number,row_no,{names}) VALUES(?,?,{marks})',
                [(self.n, r, *(list(v) + [''] * DETAIL_COLUMNS_MAX)[:DETAIL_COLUMNS_MAX]) for r, v in sorted(kept.items())])
            cols = self.layout()[1]
            log_change(self.a.db, HOST_USER, None, 'details', self.n, 'edit', {f'row {r} deleted': [' | '.join(x for x in saved.get(r, [])[:cols] if x), ''] for r in picked})
        except Exception as e:
            self.a.db.release(); LOG.exception('Deleting details rows failed')
            return messagebox.showerror('Delete Rows', str(e), parent=self._popup_parent())
        LOG.info('%s: %s details row(s) deleted', self.n, len(picked)); self.refresh()
        first = str(min(picked[0], self.layout()[0]))
        if self.t.exists(first): self.t.focus(first); self.t.see(first)
    def add_test_type(self):
        # Add Test Type: another Test Type for this sample; its analytes not on the sample yet are added as
        # empty rows (asks first when they do not all fit in the rows left). Nothing typed changes.
        if not self.n:
            return messagebox.showinfo(L('tab.details'), f'Open {a_record()} first.', parent=self._popup_parent())
        name = L('record.record_type'); types = record_test_types(self.a.db, self.n)
        if len(types) >= MAX_TEST_TYPES:
            return messagebox.showinfo(f'Add {name}', f'{a_record().capitalize()} can have at most {MAX_TEST_TYPES} {name}s.', parent=self._popup_parent())
        picked = pick_test_type(self.a, self._popup_parent(), types, f'{name} to add to {self.n}:')
        if not picked: return
        need, free = type_rows_needed(self.a.db, self.n, picked)
        if need > free:
            rows = self.layout()[0]
            if not messagebox.askyesno(f'Add {name}', f'{picked} has {need} {L("details.col1")} rows that are not on this {record_noun().lower()} yet, but only {free} empty rows are left '
                f'({rows} rows, set in {L("tab.details")} > Edit Page). Add {picked} anyway? The rows that do not fit are not added.', default='no', parent=self._popup_parent()):
                return
        try:
            self.a.db.begin_write(); now = record_test_types(self.a.db, self.n)
            new = set_record_test_types(self.a.db, self.n, now + [picked])
            added, left = add_type_rows(self.a.db, self.n, commit=False, only=[picked])
            log_change(self.a.db, HOST_USER, None, 'records', self.n, 'edit', {'record_type': [types_text(now), types_text(new)]})
        except (ValueError, sqlite3.Error) as e:
            self.a.db.release()
            return messagebox.showerror(f'Add {name}', str(e), parent=self._popup_parent())
        LOG.info('%s: %s %s added (%s rows, %s did not fit)', self.n, name, picked, added, left)
        self.a.refresh_deferred('records'); self.open(self.n)
        note = f'{picked} added: {added} {L("details.col1")} row{"s" if added != 1 else ""} added.' + (f' {left} did not fit.' if left else '')
        self._center_notice(f'Add {name}', note)
    def _popup_parent(self):
        top = self.winfo_toplevel()
        return top if isinstance(top, tk.Toplevel) else self.a
    def _center_notice(self, title, text):
        return messagebox.showinfo(title, text, parent=self._popup_parent())
    def _confirm_clear_values(self, targets=(RESULT_COLUMN,)):
        names = [L(f'details.col{c}') for c in targets]
        listed = names[0] if len(names) == 1 else ', '.join(names[:-1]) + ' and ' + names[-1]
        return messagebox.askyesno('Confirm', f'Clear the {listed} column{"s" if len(names) != 1 else ""} for this {record_noun().lower()}? The other columns are kept.', parent=self._popup_parent(), default='no')
    def heading_is_ready(self, title):
        # Before a report: True to make it. The heading still has a placeholder text: ask; Yes opens Edit Report instead.
        left = [text for k, text in self.a.db.report_letterhead().items() if text == REPORT_HEADING_DEFAULTS[k]]
        if not left: return True
        if not messagebox.askyesno(title, f'The report heading still says "{left[0]}". Open Edit Report to enter your own?\n\nNo makes the report as it is.', parent=self._popup_parent()):
            return True
        self.edit_report(); return False
    def generate_word_report(self):
        if not self.n: return messagebox.showinfo('Docx Report', f'Open {a_record()} first.')
        if not self.heading_is_ready('Docx Report'): return
        target = filedialog.asksaveasfilename(parent=self.a, title='Save Docx Report', initialdir=str(downloads_directory()), defaultextension='.docx', initialfile=f'{report_file_stem(self.n)}_Report.docx', filetypes=[('Docx Document', '*.docx')])
        if not target: return
        try:
            self._create_report_docx(target)
            self._center_notice('Docx Report', f'Docx report created:\n{target}')
        except Exception as e: messagebox.showerror('Docx Report', str(e), parent=self.a)
    def _create_report_docx(self, target): create_report_docx(self.a.db, self.n, target)
    def generate_pdf_report(self):
        if not self.n: return messagebox.showinfo('PDF Report', f'Open {a_record()} first.')
        if not self.heading_is_ready('PDF Report'): return
        target = filedialog.asksaveasfilename(parent=self.a, title='Save PDF Report', initialdir=str(downloads_directory()), defaultextension='.pdf', initialfile=f'{report_file_stem(self.n)}_Report.pdf', filetypes=[('PDF Document', '*.pdf')])
        if not target: return
        try:
            create_report_pdf(self.a.db, self.n, target)
            self._center_notice('PDF Report', f'PDF report created:\n{target}')
        except Exception as e: messagebox.showerror('PDF Report', str(e), parent=self.a)
    def clear(self):
        if not self.n: return self._center_notice(L('tab.details'), f'Open {a_record()} first.')
        # Only the Result column is cleared; test names, units, ranges and remarks stay.
        # the columns it clears are chosen in Results > Edit Page (default Result)
        targets = self.a.db.detail_column_choice('clear')
        if not targets:
            return messagebox.showerror(f'Clear {L("tab.details")}', f'No columns are chosen for Clear {L("tab.details")}. Choose them in {L("tab.details")} > Edit Page.', parent=self._popup_parent())
        if not self._confirm_clear_values(targets): return
        saved = self.a.db.detail_rows(self.n)
        cells = {(r, c): '' for r, values in saved.items() for c in targets if len(values) >= c and (values[c-1] or '').strip()}
        if cells:
            changes = {f'row {r} {L(f"details.col{c}")}': [saved[r][c-1], ''] for r, c in sorted(cells)}
            self.a.db.save_detail_cells(self.n, cells)
            log_change(self.a.db, HOST_USER, None, 'details', self.n, 'edit', changes)
        self.refresh()
    def remember_column(self, event):
        column = self.t.identify_column(event.x)
        if column.startswith('#') and column[1:].isdecimal() and 1 <= int(column[1:]) <= self.layout()[1]:
            self.focus_column = int(column[1:])
    def paste(self):
        # Paste into the Result column only, from the selected row down (row 1 when none is selected).
        # Paste From Spreadsheet: only cells from one spreadsheet column (one short value per row); several
        # columns, sentences and paragraphs are refused with a message (spreadsheet_column).
        if not self.n: return messagebox.showinfo(L('tab.details'), f'Open {a_record()} first.')
        try: text = self.clipboard_get()
        except Exception:
            return messagebox.showerror('Paste Spreadsheet', 'The clipboard does not contain text.', parent=self._popup_parent())
        # the columns it fills are chosen in Results > Edit Page (left to right; default Result)
        max_rows, max_cols = self.layout(); targets = self.a.db.detail_column_choice('paste')
        if not targets:
            return messagebox.showerror('Paste Spreadsheet', f'No columns are chosen for Paste Spreadsheet. Choose them in {L("tab.details")} > Edit Page.', parent=self._popup_parent())
        try: lines = spreadsheet_cells(text, [L(f'details.col{c}') for c in targets])
        except ValueError as e:
            return messagebox.showerror('Paste Spreadsheet', str(e), parent=self._popup_parent())
        selection = self.t.selection(); start_row = int(selection[0]) if selection else 1
        cells = {}; skipped_rows = 0
        for offset, values in enumerate(lines):
            row_no = start_row + offset
            if row_no > max_rows: skipped_rows += 1; continue
            for col, value in zip(targets, values): cells[(row_no, col)] = value
        # Refuse if any of these cells changed since shown.
        self.a.db.begin_write()
        saved = self.a.db.detail_rows(self.n)
        shown = {(int(i), c): self.t.set(i, f'#{c}') for i in self.t.get_children() for c in range(1, max_cols + 1)}
        now = lambda r, c: (saved.get(r, [''] * DETAIL_COLUMNS_MAX)[c-1] or '').strip()
        if any(now(r, c) != str(shown.get((r, c), '')).strip() for r, c in cells):
            message = conflict_message(self.a.db, 'details', self.n, getattr(self, 'loaded_at', None))
            self.a.db.release()
            messagebox.showerror('Paste Spreadsheet', message, parent=self._popup_parent())
            return self.refresh()
        try:
            if not cells: self.a.db.release()
            cells = results_follow_up(self.a.db, self.n, saved, cells)  # automatic Remarks
            self.a.db.save_detail_cells(self.n, cells)
            changes = {f'row {r} {L(f"details.col{c}")}': [now(r, c), str(v).strip()] for (r, c), v in sorted(cells.items()) if now(r, c) != str(v).strip()}
            if changes: log_change(self.a.db, HOST_USER, None, 'details', self.n, 'edit', changes)
            self.refresh()
        except Exception as e:
            self.a.db.release()
            return messagebox.showerror('Paste Spreadsheet', str(e), parent=self._popup_parent())
        notes = []
        if skipped_rows:
            notes.append(f'{skipped_rows} row{"s" if skipped_rows!=1 else ""} past row {max_rows} were not pasted.')
        if notes: self._center_notice('Paste Spreadsheet', ' '.join(notes))
    def edit_report(self):
        ReportEditDialog(self.a, self._popup_parent(), self.n, on_save=self.refresh)
    def edit_tests(self):
        AnalyteListDialog(self.a, self._popup_parent(), test_type=getattr(self, 'test_type', '') or None)
    def cell_choices(self, column):
        # Choices offered in a cell: the Analyte list in column 1 (for the record's Test Type and
        # species), the Remark choices in column 5.
        if column == TEST_COLUMN:
            return test_names(self.a.db, getattr(self, 'category', ''), getattr(self, 'test_types', None) or getattr(self, 'test_type', ''))
        if column == REMARK_COLUMN: return record_remark_choices(self.a.db, self.n)  # per Test Type
        return []
    def edit_cell(self, event):
        # Double-click to edit; Enter or click away saves, Escape cancels.
        row = self.t.identify_row(event.y); col = self.t.identify_column(event.x)
        if not row or not col[1:].isdecimal() or not 1 <= int(col[1:]) <= self.layout()[1]: return
        column = int(col[1:]); original = self.t.set(row, col); x, y, w, h = self.t.bbox(row, col)
        # Test and Remark cells offer their list; anything can still be typed.
        choices = self.cell_choices(column)
        entry = ttk.Combobox(self.t, values=choices, height=min(15, max(1, len(choices)))) if choices else ttk.Entry(self.t)
        entry.place(x=x, y=y, width=w, height=h)
        entry.insert(0, self.t.set(row, col)); entry.select_range(0, 'end'); entry.focus_set()
        done = {'v': False}
        def cancel(event=None):
            if done['v']: return 'break'
            done['v'] = True; entry.destroy(); return 'break'
        def save(event=None):
            if done['v']: return
            done['v'] = True
            # the window may be closing: keep the typed value, but never touch widgets that are gone
            try: value = entry.get(); entry.destroy()
            except tk.TclError: return
            # Refuse if this cell changed since shown.
            try: self.a.db.begin_write()
            except sqlite3.OperationalError as e:
                LOG.warning('Details cell not saved, database busy: %s', e)
                return messagebox.showerror(L('tab.details'), 'The change could not be saved because the database is busy (someone may be saving on the network). Try again.', parent=self._popup_parent())
            now = self.a.db.detail_rows(self.n).get(int(row), [''] * DETAIL_COLUMNS_MAX)[column-1] or ''
            if now.strip() != str(original).strip() and now.strip() != value.strip():
                message = conflict_message(self.a.db, 'details', self.n, getattr(self, 'loaded_at', None))
                self.a.db.release()
                messagebox.showerror('Result', message, parent=self._popup_parent()); return self.refresh()
            try:
                saved = self.a.db.detail_rows(self.n)
                cells = results_follow_up(self.a.db, self.n, saved, {(int(row), column): value})
                before = lambda r, c: (saved.get(r, [''] * DETAIL_COLUMNS_MAX)[c-1] or '').strip()
                changes = {f'row {r} {L(f"details.col{c}")}': [before(r, c), v] for (r, c), v in sorted(cells.items()) if before(r, c) != v}
                if changes:
                    self.a.db.save_detail_cells(self.n, cells)
                    log_change(self.a.db, HOST_USER, None, 'details', self.n, 'edit', changes)
                else: self.a.db.release()
            except Exception as e:
                self.a.db.release()
                return messagebox.showerror('Result', str(e), parent=self._popup_parent())
            try: self.refresh(); self.t.selection_set(row); self.t.see(row)
            except tk.TclError: pass  # saved; the window was closed meanwhile
        entry.bind('<Return>', save); entry.bind('<KP_Enter>', save); entry.bind('<Escape>', cancel)
        if choices:
            # Opening the list moves the focus into it; save only when the focus really leaves the cell.
            def focus_left(event=None):
                def check():
                    try:
                        if not entry.winfo_exists(): return
                        path = str(self.tk.call('focus'))
                    except tk.TclError: return  # the window was closed
                    if not done['v'] and not path.startswith(str(entry)): save()
                self.after(60, check)
            entry.bind('<FocusOut>', focus_left); entry.bind('<<ComboboxSelected>>', save)
        else: entry.bind('<FocusOut>', save)

class ReportEditDialog(tk.Toplevel):
    # Results > Edit Report: this record's text after the results (with saved texts to insert) and
    # the logo for all reports (PNG or JPG; none is fine).
    def __init__(self, a, parent, n, on_save=None):
        super().__init__(parent); self.withdraw(); self.a = a; self.n = n; self.on_save = on_save
        self.title('Edit Report'); self.configure(bg=CARD); self.transient(parent)
        # the window scrolls when it does not fit (the report heading is edited here too)
        body = scroll_body(self, px(22), px(18))
        small = (INPUT_FONT, zoom_size(self, 10))
        heading = f'Text After the {L("tab.details")}' + (f': {n}' if n else '')
        tk.Label(body, text=heading, bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').grid(row=0, column=0, columnspan=4, sticky='w')
        tk.Label(body, text=(f'Printed under the {L("tab.details")} table of this {record_noun().lower()}\'s Docx and PDF reports.' if n else
                # The box and Insert work without a sample too
                f'No {record_noun().lower()} is open: write, insert and save text templates here. To add text to a report, open a {record_noun().lower()} in {L("tab.details")} first.'), bg=CARD, fg=TEXT, font=small, anchor='w').grid(row=1, column=0, columnspan=4, sticky='w', pady=(0, px(6)))
        # Bold, Underline (Ctrl+B, Ctrl+U) and Line Spacing above the text box
        fmt = tk.Frame(body, bg=CARD)
        fmt.grid(row=2, column=0, columnspan=4, sticky='w', pady=(px(6), px(4)))
        ttk.Button(fmt, text='Bold', style='Small.TButton', command=lambda: self.toggle('bold')).pack(side='left')
        ttk.Button(fmt, text='Underline', style='Small.TButton', command=lambda: self.toggle('underline')).pack(side='left', padx=(px(6), 0))
        tk.Label(fmt, text='Line Spacing', bg=CARD, fg=TEXT, font=a.field_font).pack(side='left', padx=(px(18), px(8)))
        self.spacing = tk.StringVar(value=REPORT_SPACINGS['single'])
        self.spacing_box = ttk.Combobox(fmt, textvariable=self.spacing, values=list(REPORT_SPACINGS.values()), state='readonly', width=10, font=a.input_font)
        self.spacing_box.pack(side='left')
        self.spacing_box.bind('<<ComboboxSelected>>', lambda e: self.show_spacing())
        holder = tk.Frame(body, bg=CARD); holder.grid(row=3, column=0, columnspan=4, sticky='nsew')
        # explicit colors and the program's own scrollbar, so the window keeps its theme
        self.text = tk.Text(holder, width=72, height=9, wrap='word', font=a.input_font, undo=True, bg=INPUT_BG, fg=INPUT_FG, insertbackground=INPUT_FG,
            selectbackground=ACTION, selectforeground='#102030', relief='flat', bd=0, highlightthickness=1, highlightbackground=EDGE, highlightcolor=ACTION, padx=px(6), pady=px(4))
        # The characters used, right under the box
        self.count_label = tk.Label(holder, text='', bg=CARD, fg=TEXT, font=small, anchor='e')
        self.count_label.pack(side='bottom', fill='x')
        bar = ModernScrollbar(holder, self.text.yview, width=12)
        self.text.configure(yscrollcommand=bar.set)
        bar.pack(side='right', fill='y'); self.text.pack(side='left', fill='both', expand=True)
        limit_text(self.text, REPORT_TEXT_MAX, None, self.cut_short)
        self.text.bind('<<Modified>>', self.text_changed)
        base = tkfont.Font(font=self.text.cget('font')).actual()
        self.bold_font = tkfont.Font(family=base['family'], size=base['size'], weight='bold')
        self.text.tag_configure('bold', font=self.bold_font)
        self.text.tag_configure('underline', underline=True)
        for key, tag in (('b', 'bold'), ('u', 'underline')):
            for seq in (f'<Control-{key}>', f'<Control-{key.upper()}>'):
                self.text.bind(seq, lambda e, t=tag: (self.toggle(t), 'break')[1])
        self.loaded = a.db.report_text(n) if n else ''
        self.loaded_style = a.db.report_style(n) if n else None
        self.text.insert('1.0', self.loaded); self.apply_style(self.loaded_style, 0)
        self.spacing.set(REPORT_SPACINGS[(self.loaded_style or {}).get('spacing', 'single')])
        self.show_spacing()
        # one grid, so the two boxes line up on the left
        saved = tk.Frame(body, bg=CARD)
        saved.grid(row=4, column=0, columnspan=4, sticky='w', pady=(px(8), 0))
        # text templates per Test Type: the list shows those of this record's Test Types, then those for
        # All Test Types; a new one is saved for the Test Type chosen in "For"
        TT = L('record.record_type'); self.all_types = all_types_text()
        self.record_types = record_test_types(a.db, n) if n else []
        tk.Label(saved, text='Saved Texts', bg=CARD, fg=TEXT, font=a.field_font).grid(row=0, column=0, sticky='w', padx=(0, px(10)), pady=(0, px(6)))
        self.choice = tk.StringVar()
        self.choices = ttk.Combobox(saved, textvariable=self.choice, state='readonly', width=30, font=a.input_font)
        self.choices.grid(row=0, column=1, sticky='ew', pady=(0, px(6)))
        buttons = tk.Frame(saved, bg=CARD); buttons.grid(row=0, column=2, sticky='w', pady=(0, px(6)))
        for text, command in (('Insert', self.insert_saved), ('Clear Text', self.clear_text), ('Delete Template', self.delete_saved)):
            ttk.Button(buttons, text=text, style='Small.TButton', command=command).pack(side='left', padx=(px(6), 0))
        tk.Label(saved, text='Template Title', bg=CARD, fg=TEXT, font=a.field_font).grid(row=1, column=0, sticky='w', padx=(0, px(10)))
        self.new_name = tk.StringVar()
        ttk.Entry(saved, textvariable=self.new_name, width=30, font=a.input_font).grid(row=1, column=1, sticky='ew')
        ttk.Button(saved, text='Save Text Template', style='Small.TButton', command=self.save_as_saved).grid(row=1, column=2, sticky='w', padx=(px(6), 0))
        tk.Label(saved, text='For', bg=CARD, fg=TEXT, font=a.field_font).grid(row=2, column=0, sticky='w', padx=(0, px(10)), pady=(px(6), 0))
        types = list(self.record_types) + [t for t in a.db.listed_record_types() if _type_key(t) not in {_type_key(x) for x in self.record_types}]
        self.for_var = tk.StringVar(value=self.record_types[0] if self.record_types else self.all_types)
        self.for_box = ttk.Combobox(saved, textvariable=self.for_var, values=[self.all_types] + types, state='readonly', width=30, font=a.input_font)
        self.for_box.grid(row=2, column=1, sticky='ew', pady=(px(6), 0))
        # the user's wording
        tk.Label(saved, text=f'Maximum {REPORT_TEMPLATES_MAX} text templates per {TT.lower()}. Each template can be up to {REPORT_TEXT_MAX:,} characters.',
            bg=CARD, fg=TEXT, font=small, anchor='w', justify='left', wraplength=px(560)).grid(row=3, column=0, columnspan=3, sticky='w', pady=(px(4), 0))
        self.refresh_saved()
        # the heading at the top of every report: laboratory name, title, contact information
        tk.Label(body, text='Report Heading (All Reports)', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').grid(row=9, column=0, columnspan=4, sticky='w', pady=(px(16), 0))
        heading_box = tk.Frame(body, bg=CARD)
        heading_box.grid(row=10, column=0, columnspan=4, sticky='w', pady=(px(4), 0))
        self.heading_vars = {}; letterhead = a.db.report_letterhead()
        for i, key in enumerate(REPORT_HEADING_DEFAULTS):
            tk.Label(heading_box, text=REPORT_HEADING_LABELS[key], bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=i, column=0, sticky='nw' if key == 'contact' else 'w', padx=(0, px(10)), pady=(0, px(4)))
            if key == 'contact':
                # several lines: address, phone numbers, e-mail
                box = self.contact_box = tk.Text(heading_box, width=46, height=REPORT_CONTACT_LINES, wrap='word', font=a.input_font, undo=True, bg=INPUT_BG, fg=INPUT_FG, insertbackground=INPUT_FG,
                    selectbackground=ACTION, selectforeground='#102030', relief='flat', bd=0, highlightthickness=1, highlightbackground=EDGE, highlightcolor=ACTION, padx=px(6), pady=px(4))
                box.insert('1.0', letterhead[key]); box.edit_reset()
                box.grid(row=i, column=1, sticky='ew', pady=(0, px(4)))
                limit_text(box, REPORT_CONTACT_MAX, REPORT_CONTACT_LINES); continue
            var = self.heading_vars[key] = tk.StringVar(value=letterhead[key])
            limit_entry(ttk.Entry(heading_box, textvariable=var, width=46, font=a.input_font), REPORT_HEADING_MAX).grid(row=i, column=1, sticky='ew', pady=(0, px(4)))
        row = tk.Frame(heading_box, bg=CARD); row.grid(row=3, column=1, sticky='w', pady=(px(2), 0))
        ttk.Button(row, text='Save Heading', style='Small.TButton', command=self.save_heading).pack(side='left')
        ttk.Button(row, text='Restore Defaults', style='Small.TButton', command=self.heading_defaults).pack(side='left', padx=(px(6), 0))
        tk.Label(body, text=(f'Printed at the top of every page of every report (beside the logo). A long name or title is printed smaller or on more rows; '
                f'a box left empty prints nothing. Laboratory Name and Title: up to {REPORT_HEADING_MAX} characters each. Contact Information: up to {REPORT_CONTACT_MAX} characters '
                f'on {REPORT_CONTACT_LINES} lines, for example the address, phone and e-mail each on its own line.'), bg=CARD, fg=TEXT, font=small, anchor='w', justify='left',
            wraplength=px(560)).grid(row=11, column=0, columnspan=4, sticky='w')
        tk.Label(body, text='Logo (All Reports)', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').grid(row=5, column=0, columnspan=4, sticky='w', pady=(px(16), 0))
        logo = tk.Frame(body, bg=CARD); logo.grid(row=6, column=0, columnspan=4, sticky='w', pady=(px(4), 0))
        self.logo_text = tk.Label(logo, text='', bg=CARD, fg=TEXT, font=a.field_font, anchor='w')
        self.logo_text.pack(side='left', padx=(0, px(10)))
        ttk.Button(logo, text='Choose File', style='Small.TButton', command=self.choose_logo).pack(side='left')
        ttk.Button(logo, text='Remove Logo', style='Small.TButton', command=self.remove_logo).pack(side='left', padx=(px(6), 0))
        tk.Label(body, text='Shown at the top left of every report, image resized to fit. Report logo is optional.', bg=CARD, fg=TEXT, font=small, anchor='w').grid(row=7, column=0, columnspan=4, sticky='w')
        self.show_logo()
        bar = tk.Frame(body, bg=CARD); bar.grid(row=12, column=0, columnspan=4, pady=(px(16), 0))
        if n:
            ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel' if n else 'Close', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        self.bind('<FocusIn>', lambda e: self.keep_theme() if e.widget is self else None, add='+')
        # as tall as the main window
        open_scroll_window(a, self, parent=parent, wanted_height=main_window_height(a, self))
        a.finish_child_window(self); self.grab_set(); self.text.focus_set()
    def save_heading(self):
        # saved at once for all reports (like the logo), with a Change History entry
        old = self.a.db.report_letterhead(); values = {k: v.get() for k, v in self.heading_vars.items()}
        values['contact'] = self.contact_box.get('1.0', 'end-1c')
        try: new = self.a.db.save_report_letterhead(values)
        except ValueError as e: return self.told(messagebox.showerror('Edit Report', str(e), parent=self))
        self.show_heading(new)
        changes = {f'Report heading: {REPORT_HEADING_LABELS[k]}': [old[k], new[k]] for k in new if old[k] != new[k]}
        if changes: log_change(self.a.db, HOST_USER, None, 'setting', 'report heading', 'edit', changes)
        self.told(messagebox.showinfo('Edit Report', 'The report heading is saved. Every report made from now on uses it.', parent=self))
    def heading_defaults(self):
        # the starting texts in the boxes (Save Heading saves them)
        self.show_heading(REPORT_HEADING_DEFAULTS)
    def show_heading(self, values):
        for k, v in self.heading_vars.items(): v.set(values[k])
        self.contact_box.delete('1.0', 'end'); self.contact_box.insert('1.0', values['contact'])
    def keep_theme(self):
        # the title bar keeps the program's theme after a message or file window
        self.a.schedule_titlebar(self)
    def told(self, result):
        # after a message: the theme again, and the message's answer
        self.keep_theme(); return result
    def current(self): return self.text.get('1.0', 'end-1c')
    def text_changed(self, event=None):
        # Tk reports a change once until its mark is taken off again
        if event is not None and not self.text.edit_modified(): return
        self.show_count(); self.text.edit_modified(False)
    def show_count(self):
        used = len(self.current())
        self.count_label.configure(text=f'{used:,} of {REPORT_TEXT_MAX:,} characters', fg=TITLE_FG if used >= REPORT_TEXT_MAX else TEXT)
    def cut_short(self, left_out):
        self.told(messagebox.showwarning('Edit Report', f'The box holds {REPORT_TEXT_MAX:,} characters. The last {left_out:,} characters of the pasted text were left out.', parent=self))
    # -- formatting: tags 'bold' and 'underline' in the box; positions are characters from the start
    def chars_before(self, index):
        n = self.text.count('1.0', index, 'chars')
        if not n: return 0
        return int(n[0]) if isinstance(n, (tuple, list)) else int(n)
    def at(self, offset): return f'1.0 + {int(offset)} chars'
    def apply_style(self, style, start):
        for key in ('bold', 'underline'):
            for a, b in (style or {}).get(key) or []:
                self.text.tag_add(key, self.at(start + a), self.at(start + b))
    def style_now(self):
        # the box's formatting for the text as saved (leading and trailing empty lines left out)
        text = self.current(); lead = len(text) - len(text.lstrip('\n')); length = len(text.strip('\n'))
        style = {'spacing': next((k for k, v in REPORT_SPACINGS.items() if v == self.spacing.get()), 'single')}
        for key in ('bold', 'underline'):
            marks = self.text.tag_ranges(key)
            style[key] = [[self.chars_before(marks[i]) - lead, self.chars_before(marks[i+1]) - lead] for i in range(0, len(marks), 2)]
        return clean_report_style(style, length)
    def toggle(self, tag):
        # Bold / Underline on the selected text; again on text that already has it takes it off
        sel = self.text.tag_ranges('sel')
        if not sel:
            name = 'Bold' if tag == 'bold' else 'Underline'
            return self.told(messagebox.showinfo('Edit Report', f'Select the text first, then click {name}.', parent=self))
        a, b = self.chars_before(sel[0]), self.chars_before(sel[1]); marks = self.text.tag_ranges(tag)
        covered = any(self.chars_before(marks[i]) <= a and self.chars_before(marks[i+1]) >= b for i in range(0, len(marks), 2))
        (self.text.tag_remove if covered else self.text.tag_add)(tag, sel[0], sel[1])
        self.text.edit_separator(); self.text.focus_set()
    def show_spacing(self):
        # the box shows the chosen spacing (the extra space above each line, as Word does)
        factor = {'Single': 1.0, '1.5 Lines': 1.5, 'Double': 2.0}.get(self.spacing.get(), 1.0)
        extra = int(round(tkfont.Font(font=self.text.cget('font')).metrics('linespace') * (factor - 1)))
        self.text.configure(spacing1=extra, spacing2=extra)
        self.spacing_box.selection_clear(); self.keep_theme()
    def clear_text(self):
        self.text.delete('1.0', 'end'); self.text.focus_set()
    def refresh_saved(self):
        # label shown -> (Test Type ('' = All Test Types), title, text, formatting); with no record open, every
        # Test Type's templates
        db = self.a.db; self.entries = {}
        groups = list(self.__dict__.get('record_types') or []) if self.n else db.report_template_types()
        for test_type in groups + ['']:
            styles = db.report_template_styles(test_type)
            for name, text in db.report_templates(test_type):
                label = f'{name} ({test_type})' if test_type else name
                while label in self.entries: label += ' '
                self.entries[label] = (test_type, name, text, styles.get(name))
        self.saved = [(label, e[2]) for label, e in self.entries.items()]; names = list(self.entries)
        self.saved_styles = {label: e[3] for label, e in self.entries.items() if e[3]}
        self.choices['values'] = names
        if self.choice.get() not in names: self.choice.set(names[0] if names else '')
    def for_type(self):
        value = self.__dict__.get('for_var'); value = value.get() if value is not None else ''
        return '' if not value or value == self.__dict__.get('all_types') else value
    def insert_saved(self):
        # Insert adds the chosen template where the cursor is, keeping the text already there.
        text = dict(self.saved).get(self.choice.get())
        if text is None: return self.told(messagebox.showinfo('Edit Report', 'Make a selection', parent=self))
        room = REPORT_TEXT_MAX - len(self.current())
        if len(text) > room:
            return self.told(messagebox.showerror('Edit Report', f'This text template has {len(text):,} characters, but the box has room for only {max(0, room):,} more. '
                    'Nothing was inserted.', parent=self))
        # with its bold and underline; its line spacing too when the box was empty
        style = self.saved_styles.get(self.choice.get()); empty = not self.current().strip()
        start = self.chars_before('insert'); self.text.insert('insert', text, ())
        self.apply_style(style, start)
        if empty and style:
            self.spacing.set(REPORT_SPACINGS[style.get('spacing', 'single')]); self.show_spacing()
        self.text.see('insert'); self.text.focus_set()
    def save_as_saved(self):
        name = self.new_name.get().strip(); text = self.current().strip('\n')
        if not name:
            return self.told(messagebox.showerror('Edit Report', 'Type a Template Title first.', parent=self))
        if not text.strip():
            return self.told(messagebox.showerror('Edit Report', 'Type the text to save first.', parent=self))
        if len(text) > REPORT_TEXT_MAX:
            return messagebox.showerror('Edit Report', f'The text is longer than {REPORT_TEXT_MAX:,} characters.', parent=self)
        test_type = self.for_type(); where = test_type or self.__dict__.get('all_types') or all_types_text()
        items = [(k, v) for k, v in self.a.db.report_templates(test_type) if k.casefold() != name.casefold()]
        if len(items) >= REPORT_TEMPLATES_MAX:
            return self.told(messagebox.showerror('Edit Report', f'There can be at most {REPORT_TEMPLATES_MAX} text templates for {where}. Delete one first.', parent=self))
        items.append((name, text)); items.sort(key=lambda x: x[0].casefold())
        styles = {k: v for k, v in self.a.db.report_template_styles(test_type).items() if k.casefold() != name.casefold()}
        if self.style_now(): styles[name] = self.style_now()  # the template keeps its formatting
        self.a.db.save_report_templates(items, styles, test_type); self.new_name.set(''); self.refresh_saved()
        label = next((k for k, e in self.entries.items() if e[0] == test_type and e[1] == name), name)
        self.choice.set(label)
        log_change(self.a.db, HOST_USER, None, 'setting', 'report texts', 'edit', {f'Text template "{name}" ({where})': ['', text]})
    def delete_saved(self):
        label = self.choice.get(); entry = self.__dict__.get('entries', {}).get(label)
        if not label or not entry:
            return self.told(messagebox.showinfo('Edit Report', 'Make a selection', parent=self))
        test_type, name = entry[0], entry[1]
        where = test_type or self.__dict__.get('all_types') or all_types_text()
        if not self.told(messagebox.askyesno('Edit Report', f'Delete the text template "{name}" ({where})? Reports that already use it keep their text.', parent=self, default='no')):
            return
        old = dict(self.a.db.report_templates(test_type)).get(name, '')
        self.a.db.save_report_templates([(k, v) for k, v in self.a.db.report_templates(test_type) if k != name], self.a.db.report_template_styles(test_type), test_type)
        self.refresh_saved()
        log_change(self.a.db, HOST_USER, None, 'setting', 'report texts', 'edit', {f'Text template "{name}" ({where})': [old, '']})
    def show_logo(self):
        png = self.a.db.report_logo(); size = logo_pixels(png)
        self.logo_text['text'] = f'Logo: {size[0]} x {size[1]} pixels' if size else 'Logo: none'
    def choose_logo(self):
        path = filedialog.askopenfilename(parent=self, title='Choose a Logo', filetypes=[('PNG or JPG picture', '*.png *.jpg *.jpeg')])
        self.keep_theme()
        if not path: return
        try: png = prepare_logo(path)
        except (ValueError, OSError) as e:
            return self.told(messagebox.showerror('Edit Report', str(e), parent=self))
        self.a.db.save_report_logo(png); self.show_logo()
        log_change(self.a.db, HOST_USER, None, 'setting', 'report logo', 'edit', {'Logo': ['', f'{Path(path).name} ({len(png)} bytes)']})
    def remove_logo(self):
        if not self.a.db.report_logo(): return
        if not self.told(messagebox.askyesno('Edit Report', 'Remove the logo from all reports?', parent=self, default='no')):
            return
        self.a.db.save_report_logo(None); self.show_logo()
        log_change(self.a.db, HOST_USER, None, 'setting', 'report logo', 'edit', {'Logo': ['logo', '']})
    def save(self):
        text = self.current().strip('\n')
        if len(text) > REPORT_TEXT_MAX:
            return messagebox.showerror('Edit Report', f'The text is longer than {REPORT_TEXT_MAX:,} characters.', parent=self)
        if not self.a.db.q('SELECT 1 FROM records WHERE record_number=?', (self.n,)):
            return messagebox.showerror('Edit Report', 'This record no longer exists.', parent=self)
        now, now_style = self.a.db.report_text(self.n), self.a.db.report_style(self.n)
        if now != self.loaded or now_style != self.loaded_style:
            self.told(messagebox.showerror('Edit Report', 'This text was changed somewhere else since this window opened. The new text is shown; make your change again.', parent=self))
            self.loaded, self.loaded_style = now, now_style; self.text.delete('1.0', 'end')
            self.text.insert('1.0', now)
            self.apply_style(now_style, 0)
            self.spacing.set(REPORT_SPACINGS[(now_style or {}).get('spacing', 'single')]); self.show_spacing()
            return
        style = self.style_now() if text else None
        if text != self.loaded or style != self.loaded_style:
            self.a.db.save_report_text(self.n, text, style); changes = {}
            if text != self.loaded: changes['Text after the results'] = [self.loaded, text]
            if style != self.loaded_style:
                changes['Text formatting'] = [report_style_text(self.loaded_style), report_style_text(style)]
            log_change(self.a.db, HOST_USER, None, 'record', self.n, 'edit', changes)
        if self.on_save: self.on_save()
        self.destroy()


class AnalyteListDialog(tk.Toplevel):
    # Results > Edit Analyte List: analytes with their Test Type (whose records get
    # them as Results rows, in list order), units and reference range (for all species or one); the Remark
    # choices; automatic Remarks with the word for below / within / above the range. Saved together; saved
    # results never change.
    def __init__(self, a, parent, test_type=None):
        # Edit Item List ...
        super().__init__(parent); self.withdraw(); self.a = a
        name_window_title(self, 'details.col1', 'Edit {} List')
        self.configure(bg=CARD); self.transient(parent); self.resizable(True, True)
        self.tests = a.db.test_list()
        # Remark choices, automatic Remarks and words: the database's (All Test Types) and, for a Test
        # Type that has its own, that Test Type's. The section follows Show.
        self.default_setup = {'choices': a.db.remark_choices(), 'auto': a.db.auto_remarks(), 'words': a.db.auto_remark_words()}
        self.type_setups = {k: dict(v, choices=list(v['choices']), words=dict(v['words'])) for k, v in a.db.type_remark_setups().items()}
        self.scope = ''; self.remarks = list(self.default_setup['choices'])
        self.words = dict(self.default_setup['words'])
        self.auto = tk.BooleanVar(value=self.default_setup['auto'])
        self.saved = (list(self.tests), self.snapshot())
        # Every analyte belongs to a Test Type: a row saved without one is marked and offered in every record, but added
        # to none, until it is given a Test Type. "Add Test Type" in the Test Type box opens Edit Lists at the Test Type list.
        self.all_label = f'All {L("record.category")}'
        self.any_label = f'(needs a {L("record.record_type")})'
        self.all_types = all_types_text()
        self.new_type = f'Add {L("record.record_type")}'
        self.empty_word = '(leave empty)'
        # an empty critical word: the Below / Above range word is used
        self.empty_words = {'critical_low': f'(as {AUTO_WORD_LABELS["low"]})', 'critical_high': f'(as {AUTO_WORD_LABELS["high"]})'}
        small = (INPUT_FONT, zoom_size(self, 10)); A = L('details.col1')
        # the whole window scrolls (it opens as tall as the main window); less space between the parts
        body = scroll_body(self, px(20), px(10))
        body.grid_columnconfigure(0, weight=1); body.grid_rowconfigure(3, weight=1)
        tk.Label(body, text=f'{A} List', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').grid(row=0, column=0, sticky='w')
        TT = L('record.record_type')
        tk.Label(body, text=(f'Each {A} is connected to a {TT} and has its own {L("details.col3")} and {L("details.col4")}. To add a {TT}, choose '
                f'{self.new_type} in the {TT} dropdown. Changing the {A} List does not change previously saved results.'),
            bg=CARD, fg=TEXT, font=small, anchor='w', justify='left', wraplength=px(820)).grid(row=1, column=0, sticky='ew', pady=(0, px(4)))
        show = tk.Frame(body, bg=CARD); show.grid(row=2, column=0, sticky='w', pady=(0, px(4)))
        tk.Label(show, text='Show', bg=CARD, fg=TEXT, font=a.field_font).pack(side='left', padx=(0, px(8)))
        self.show_var = tk.StringVar(value=self.all_types)
        self.show_box = ttk.Combobox(show, textvariable=self.show_var, state='readonly', width=24, font=a.input_font)
        self.show_box.pack(side='left')
        self.show_box.bind('<<ComboboxSelected>>', lambda e: self.show_tests())
        area = tk.Frame(body, bg=CARD); area.grid(row=3, column=0, sticky='nsew')
        # Critical Range: a Result outside it gets the Below / Above critical word
        cols = ('test', 'type', 'category', 'units', 'range', 'critical')
        # at least 4 rows
        self.t = ttk.Treeview(area, columns=cols, show='headings', height=7, selectmode='browse')
        for c, title, width in zip(cols, (A, L('record.record_type'), L('record.category'), L('details.col3'), L('details.col4'), 'Critical Range'), (190, 150, 110, 90, 140, 140)):
            self.t.heading(c, text=title, anchor='w')
            self.t.column(c, width=px(width), anchor='w', stretch=True)
        self.scroll = ModernScrollbar(area, self.t.yview, width=12)
        self.t.configure(yscrollcommand=self.scroll.set); self.scroll.pack(side='right', fill='y')
        self.t.pack(side='left', fill='both', expand=True)
        self.t.bind('<<TreeviewSelect>>', self.picked)
        fields = tk.Frame(body, bg=CARD); fields.grid(row=4, column=0, sticky='w', pady=(px(6), 0))
        self.name_var, self.type_var, self.category_var, self.units_var, self.range_var, self.critical_var = (tk.StringVar() for _ in range(6))
        self.type_var.set(test_type or ''); self.category_var.set(self.all_label)
        for i, (label, var, width) in enumerate(((A, self.name_var, 20), (L('record.record_type'), self.type_var, 16), (L('record.category'), self.category_var, 12),
                (L('details.col3'), self.units_var, 9), (L('details.col4'), self.range_var, 14), ('Critical Range', self.critical_var, 14))):
            tk.Label(fields, text=label, bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=0, column=i, sticky='w', padx=(0, px(8)))
            if var is self.category_var:
                # chosen from the list only (a typed species that is not on the Species list matched no sample)
                box = ttk.Combobox(fields, textvariable=var, values=[self.all_label] + list_choices('record.category'), state='readonly', width=width,
                    font=a.input_font)
            elif var is self.type_var:
                box = self.type_box = ttk.Combobox(fields, textvariable=var, values=[self.new_type] + a.db.listed_record_types(), state='readonly', width=width, font=a.input_font)
                box.bind('<<ComboboxSelected>>', self.type_chosen)
            else: box = ttk.Entry(fields, textvariable=var, width=width, font=a.input_font)
            box.grid(row=1, column=i, sticky='w', padx=(0, px(8)))
            if i == 0: self.name_entry = box
        for var in (self.range_var, self.name_var, self.critical_var):
            var.trace_add('write', lambda *x: self.explain())
        # how to write the two ranges
        # "Ranges are written e.g. 10 - 100, >= 5 or <= 500, or as words (Negative)."
        tk.Label(fields, text=('Ranges are written e.g. 10 - 100, >= 5 or <= 500, or as words (Negative). One Critical Range holds both critical '
                'limits: 5 - 500 makes a Result below 5 Critical Low and above 500 Critical High. Its limits must be at or outside the '
                + L('details.col4') + '. Leave it empty for no critical limits.'),
            bg=CARD, fg=TEXT, font=small, anchor='w', justify='left', wraplength=px(820)).grid(row=2, column=0, columnspan=6, sticky='w', pady=(px(4), 0))
        buttons = tk.Frame(body, bg=CARD); buttons.grid(row=5, column=0, sticky='w', pady=(px(6), 0))
        for text, command in (('Add', self.add), ('Update Selected', self.update_selected), ('Remove', self.remove), ('Move Up', lambda: self.move(-1)), ('Move Down', lambda: self.move(1))):
            ttk.Button(buttons, text=text, style='Small.TButton', command=command).pack(side='left', padx=(0, px(6)))
        self.count = tk.Label(buttons, text='', bg=CARD, fg=TEXT, font=small)
        self.count.pack(side='left', padx=(px(10), 0))
        # the Remark section is for the Test Type chosen in Show (or All Test Types)
        head = tk.Frame(body, bg=CARD); head.grid(row=6, column=0, sticky='ew', pady=(px(8), 0))
        top = tk.Frame(head, bg=CARD); top.pack(side='top', fill='x')
        self.remark_heading = tk.Label(top, text='', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w')
        self.remark_heading.pack(side='left')
        self.own_var = tk.BooleanVar(value=False)
        self.own_box = ttk.Checkbutton(top, variable=self.own_var, command=self.own_toggled, text='')
        self.scope_note = tk.Label(head, text='', bg=CARD, fg=TEXT, font=small, anchor='w', justify='left', wraplength=px(820))
        self.scope_note.pack(side='top', fill='x')
        remark = tk.Frame(body, bg=CARD); remark.grid(row=7, column=0, sticky='w', pady=(px(2), 0))
        self.box = tk.Listbox(remark, height=5, width=24, activestyle='none', exportselection=False, font=a.input_font, bg=INPUT_BG, fg=INPUT_FG,
            selectbackground=ACTION, selectforeground='#102030', highlightthickness=1, highlightbackground=EDGE, highlightcolor=ACTION, relief='flat', bd=0)
        self.box.pack(side='left'); self.box.bind('<<ListboxSelect>>', self.remark_picked)
        side = tk.Frame(remark, bg=CARD); side.pack(side='left', fill='y', padx=(px(12), 0))
        self.remark_var = tk.StringVar()
        self.remark_entry = ttk.Entry(side, textvariable=self.remark_var, width=20, font=a.input_font)
        self.remark_entry.grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, px(6)))
        self.remark_entry.bind('<Return>', lambda e: (self.remark_add(), 'break')[1])
        self.remark_widgets = [self.box, self.remark_entry]
        for i, (text, command) in enumerate((('Add', self.remark_add), ('Remove', self.remark_remove), ('Restore Defaults', self.remark_defaults), ('Move Up', lambda: self.remark_move(-1)), ('Move Down', lambda: self.remark_move(1)))):
            button = ttk.Button(side, text=text, style='Small.TButton', command=command)
            button.grid(row=1 + i // 3, column=i % 3, sticky='ew', padx=(0, px(6)), pady=(0, px(4)))
            self.remark_widgets.append(button)
        # "Fill Remark automatically with:", the three words in the row below
        self.auto_box = ttk.Checkbutton(body, variable=self.auto, command=self.explain, text=f'Fill {L("details.col5")} automatically with:')
        self.auto_box.grid(row=8, column=0, sticky='w', pady=(px(6), 0))
        self.remark_widgets.append(self.auto_box)
        words = tk.Frame(body, bg=CARD); words.grid(row=9, column=0, sticky='w', pady=(px(2), 0))
        self.word_vars = {}; self.word_boxes = []
        for i, k in enumerate(AUTO_WORD_KEYS):
            # Below / Within / Above range on the first row, Other word (word ranges) under Below range;
            # Below / Above critical next to it
            row, i = divmod(i, 3)
            tk.Label(words, text=AUTO_WORD_LABELS[k], bg=CARD, fg=TEXT, font=a.field_font).grid(row=row, column=2 * i, sticky='w', padx=(0 if i == 0 else px(16), px(6)), pady=(px(6) if row else 0, 0))
            var = tk.StringVar(value=self.words.get(k) or self.empty_for(k)); self.word_vars[k] = var
            box = ttk.Combobox(words, textvariable=var, state='readonly', width=14, font=a.input_font)
            box.grid(row=row, column=2 * i + 1, sticky='w', pady=(px(6) if row else 0, 0))
            box.bind('<<ComboboxSelected>>', lambda e: self.explain()); self.word_boxes.append((k, box))
            self.remark_widgets.append(box)
        self.example = tk.Label(body, text='', bg=CARD, fg=TEXT, font=small, anchor='w', justify='left', wraplength=px(820))
        self.example.grid(row=10, column=0, sticky='ew', pady=(px(4), 0))
        bar = tk.Frame(body, bg=CARD); bar.grid(row=12, column=0, pady=(px(10), 0))
        for text, command in (('Save', self.save), ('Cancel', self.close)):
            ttk.Button(bar, text=text, style='Action.TButton', command=command).pack(side='left', padx=px(8))
        if test_type: self.show_var.set(test_type)
        self.show_tests(); self.scope_changed(store=False)
        self.protocol('WM_DELETE_WINDOW', self.close); self.bind('<Escape>', lambda e: self.close())
        # as tall as the main window (the content scrolls)
        self.update_idletasks()
        open_scroll_window(a, self, parent=parent, wanted_height=main_window_height(a, self))
        a.finish_child_window(self)
        self.grab_set(); self.name_entry.focus_set()
    # -- analytes
    def label_type(self, value): return value or self.any_label
    def type_chosen(self, event=None):
        # "New Test Type...": Edit Lists opens at the Test Type list; a Test Type added there is chosen here.
        if self.type_var.get() != self.new_type: self.last_type = self.type_var.get(); return
        before = {t.casefold() for t in self.a.db.listed_record_types()}
        self.grab_release()
        try:
            win = ListEditorDialog(self.a, self, start='record.record_type'); self.wait_window(win)
        finally:
            if self.winfo_exists(): self.grab_set()
        types = self.a.db.listed_record_types(); added = [t for t in types if t.casefold() not in before]
        self.type_box['values'] = [self.new_type] + types  # Add Test Type at the top
        self.type_var.set(added[0] if added else getattr(self, 'last_type', ''))
        self.show_tests()
    def show_tests(self, select=None):
        # the Test Type list and the Test Types of the Analyte rows (not Test Types only typed on samples)
        types = sorted({t[1] for t in self.tests if t[1]} | set(self.a.db.listed_record_types()), key=str.casefold)
        self.show_box['values'] = [self.all_types] + types
        want = self.show_var.get()
        if want not in self.show_box['values']: self.show_var.set(want := self.all_types)
        self.t.delete(*self.t.get_children()); shown = 0
        for i, (name, test_type, category, units, reference_range, critical_range) in enumerate(self.tests):
            if want != self.all_types and (test_type or '').casefold() != want.casefold(): continue
            self.t.insert('', 'end', iid=str(i), values=(name, self.label_type(test_type), category or self.all_label, units, reference_range, critical_range))
            shown += 1
            if select is not None and i == select:
                self.t.selection_set(str(i)); self.t.focus(str(i)); self.t.see(str(i))
        total = len(self.tests)
        self.count['text'] = f'{total:,} row{"s" if total != 1 else ""}' + (f' ({shown:,} shown)' if shown != total else '')
        # the Remark section follows Show
        if 'remark_heading' in self.__dict__ and _type_key(self.scope_name()) != self.scope:
            self.scope_changed()
    def selected(self):
        picked = self.t.selection(); return int(picked[0]) if picked else None
    def picked(self, event=None):
        i = self.selected()
        if i is None: return
        name, test_type, category, units, reference_range, critical_range = self.tests[i]
        self.name_var.set(name); self.type_var.set(self.label_type(test_type))
        self.category_var.set(category or self.all_label)
        self.units_var.set(units); self.range_var.set(reference_range); self.critical_var.set(critical_range)
        self.explain()
    def typed(self):
        name = ' '.join(self.name_var.get().split()); test_type = ' '.join(self.type_var.get().split())
        category = ' '.join(self.category_var.get().split())
        if test_type.casefold() in (self.any_label.casefold(), self.new_type.casefold()): test_type = ''
        if category.casefold() == self.all_label.casefold(): category = ''
        item = (name, test_type, category, ' '.join(self.units_var.get().split()), ' '.join(self.range_var.get().split()), ' '.join(self.critical_var.get().split()))
        if not name:
            messagebox.showinfo(self.title(), f'Type the {L("details.col1")} first.', parent=self)
            return None
        if not test_type:
            messagebox.showinfo(self.title(), f'Choose the {L("record.record_type")} of this {L("details.col1")} (or {self.new_type} to add one).', parent=self)
            return None
        try: item = self.a.db.check_test_list([item])[0]
        except ValueError as e: messagebox.showerror(self.title(), str(e), parent=self); return None
        return item
    def key(self, t): return (t[0].casefold(), t[1].casefold(), t[2].casefold())
    def where(self, item): return f'{item[0]} ({self.label_type(item[1])}, {item[2] or self.all_label})'
    def find(self, item, skip=None):
        return next((i for i, t in enumerate(self.tests) if i != skip and self.key(t) == self.key(item)), None)
    def add(self):
        item = self.typed()
        if item is None: return
        if self.find(item) is not None:
            return messagebox.showinfo(self.title(), f'{self.where(item)} is already in the list. Select it and click Update Selected to change it.', parent=self)
        if len(self.tests) >= TEST_LIST_MAX:
            return messagebox.showerror(self.title(), f'The {L("details.col1")} list can have at most {TEST_LIST_MAX:,} rows.', parent=self)
        # after the last row of the same Test Type (so a Test Type's analytes stay together), else at the end
        same = [i for i, t in enumerate(self.tests) if t[1].casefold() == item[1].casefold()]
        at = same[-1] + 1 if same else len(self.tests)
        self.tests.insert(at, item); self.show_tests(at)
    def update_selected(self):
        i = self.selected()
        if i is None:
            return messagebox.showinfo(self.title(), 'Make a selection in the list first.', parent=self)
        item = self.typed()
        if item is None: return
        if self.find(item, skip=i) is not None:
            return messagebox.showinfo(self.title(), f'{self.where(item)} is already in the list.', parent=self)
        self.tests[i] = item; self.show_tests(i)
    def remove(self):
        i = self.selected()
        if i is None:
            return messagebox.showinfo(self.title(), 'Make a selection in the list first.', parent=self)
        del self.tests[i]; self.show_tests()
        rows = self.t.get_children()
        if rows:
            j = min(rows, key=lambda x: abs(int(x) - i)); self.t.selection_set(j); self.t.see(j)
    def move(self, step):
        # up or down past the next row shown (with Show set to a Test Type, within that Test Type)
        i = self.selected(); rows = [int(x) for x in self.t.get_children()]
        if i is None or i not in rows: return
        k = rows.index(i) + step
        if not 0 <= k < len(rows): return
        j = rows[k]; item = self.tests.pop(i); self.tests.insert(j, item); self.show_tests(j)
    # -- automatic Remarks: the words and what they do for the analyte shown
    def empty_for(self, k): return self.empty_words.get(k, self.empty_word)
    def word(self, k):
        value = self.word_vars[k].get(); return '' if value == self.empty_for(k) else value
    def explain(self):
        if not hasattr(self, 'example'): return
        for k, box in self.word_boxes: box['values'] = [self.empty_for(k)] + self.remarks
        for k, var in self.word_vars.items():
            if var.get() != self.empty_for(k) and var.get().casefold() not in {x.casefold() for x in self.remarks}:
                var.set(self.empty_for(k))
        if not self.auto.get():
            # Remarks
            self.example['text'] = f'Automatic {L("details.col5")}s are off.'; return
        name = ' '.join(self.name_var.get().split()); text = ' '.join(self.range_var.get().split())
        critical = ' '.join(self.critical_var.get().split()) if hasattr(self, 'critical_var') else ''
        words = self.current_words()
        kinds = {key: kind for kind, key in AUTO_KIND_KEYS.items()}
        def shown(k):
            word = auto_word(words, kinds[k]); return f'"{word}"' if word else 'left empty'
        if not text:
            # short; a selected analyte with a range shows what its Remark would be
            self.example['text'] = f'Automatic {L("details.col5")}s are on.'
            return
        limits = parse_reference_range(text); who = f'{name}: ' if name else ''
        if limits is None:
            expected = expected_words(text)
            if expected is None:
                self.example['text'] = f'{who}"{text}" is not a number range or a few words, so the {L("details.col5")} is not filled in automatically.'
                return
            # a word range such as Negative
            self.example['text'] = (f'{who}{text} - a {L("details.col2")} of {text}: {shown("normal")}; '
                f'any other {L("details.col2")} (such as Positive): {shown("abnormal")}.')
            return
        low, high, low_in, high_in = limits; fmt = number_text
        parts = []
        # the Critical Range, when it can be used
        problem = critical_problem(text, critical)
        crit = parse_reference_range(critical) if critical and not problem else None
        if crit is not None and crit[0] is not None:
            parts.append(f'below {fmt(crit[0])}{"" if crit[2] else " (or equal)"}: {shown("critical_low")}')
        if low is not None: parts.append(f'below {fmt(low)}{"" if low_in else " (or equal)"}: {shown("low")}')
        if low is not None and high is not None: parts.append(f'{fmt(low)} to {fmt(high)}: {shown("normal")}')
        elif high is not None: parts.append(f'up to {fmt(high)}: {shown("normal")}')
        else: parts.append(f'from {fmt(low)}: {shown("normal")}')
        if high is not None:
            parts.append(f'above {fmt(high)}{"" if high_in else " (or equal)"}: {shown("high")}')
        if crit is not None and crit[1] is not None:
            parts.append(f'above {fmt(crit[1])}{"" if crit[3] else " (or equal)"}: {shown("critical_high")}')
        note = f' Critical Range "{critical}" cannot be used: {problem}.' if problem else ''
        self.example['text'] = f'{who}{text} - ' + '; '.join(parts) + '.' + note
    def current_words(self): return {k: self.word(k) for k in AUTO_WORD_KEYS}
    # -- Remark choices per Test Type
    def scope_name(self):
        want = self.show_var.get(); return '' if want == self.all_types else want
    def store_scope(self):
        # the section's choices, automatic on / off and words into the setup it shows
        setup = {'choices': list(self.remarks), 'auto': self.auto.get(), 'words': self.current_words()}
        # (a Test Type without its own shows, and changes, the choices of All Test Types)
        if self.scope in self.type_setups: self.type_setups[self.scope].update(setup)
        else: self.default_setup = setup
    def scope_changed(self, store=True):
        if store: self.store_scope()
        name = self.scope_name(); self.scope = _type_key(name); own = self.scope in self.type_setups
        setup = self.type_setups[self.scope] if own else self.default_setup
        self.remarks = list(setup['choices']); self.auto.set(setup['auto'])
        for k in AUTO_WORD_KEYS: self.word_vars[k].set(setup['words'].get(k) or self.empty_for(k))
        C = L('details.col5'); TT = L('record.record_type')
        self.remark_heading.configure(text=f'{C} Choices' + (f' for {name}' if own else f' ({self.all_types})'))
        if name:
            self.own_var.set(own); self.own_box.configure(text=f'Custom {C}s')
            if not self.own_box.winfo_manager(): self.own_box.pack(side='left', padx=(px(14), 0))
            self.scope_note.configure(text=(f'{name} has Custom {C}s: these {C} Choices and Automatic {C}s are its own.' if own else
                    f'{name} is currently using the {C} choices for {self.all_types}. Check Custom {C}s for {name} to have its own {C} Choices '
                    f'and Automatic {C}s.'))
        else:
            if self.own_box.winfo_manager(): self.own_box.pack_forget()
            self.scope_note.configure(text=f'Used by every {TT} without Custom {C}s. Choose a {TT} in Show to give it Custom {C}s.')
        self.show_remarks()
    def own_toggled(self):
        name = self.scope_name()
        if not name: return
        if self.own_var.get():
            # what is shown (the choices of All Test Types, with any change made) is kept there first, then copied
            self.store_scope()
            self.type_setups[self.scope] = {'name': name, 'choices': list(self.default_setup['choices']), 'auto': self.default_setup['auto'],
                'words': dict(self.default_setup['words'])}
        # its own choices are dropped (not copied to All Test Types)
        else:
            self.type_setups.pop(self.scope, None)
        self.scope_changed(store=False)
    def snapshot(self):
        default = self.__dict__.get('default_setup', {})
        return (json.dumps(default, sort_keys=True), json.dumps(self.__dict__.get('type_setups', {}), sort_keys=True))
    # -- remark choices
    def show_remarks(self, select=None):
        self.box.delete(0, 'end')
        for value in self.remarks: self.box.insert('end', value)
        if select is not None and 0 <= select < self.box.size():
            self.box.selection_set(select); self.box.see(select)
        self.explain()
    def remark_selected(self):
        picked = self.box.curselection(); return int(picked[0]) if picked else None
    def remark_picked(self, event=None):
        i = self.remark_selected()
        if i is not None: self.remark_var.set(self.remarks[i])
    def remark_add(self):
        value = ' '.join(self.remark_var.get().split())
        if not value:
            return messagebox.showinfo(self.title(), 'Type the item in the box first.', parent=self)
        if len(value) > LIST_ITEM_MAX:
            return messagebox.showerror(self.title(), f'An item can be at most {LIST_ITEM_MAX} characters.', parent=self)
        if value.casefold() in {x.casefold() for x in self.remarks}:
            return messagebox.showinfo(self.title(), f'"{value}" is already in the list.', parent=self)
        if len(self.remarks) >= REMARK_CHOICES_MAX:
            return messagebox.showerror(self.title(), f'The list can have at most {REMARK_CHOICES_MAX} items.', parent=self)
        i = self.remark_selected(); at = len(self.remarks) if i is None else i + 1
        self.remarks.insert(at, value); self.remark_var.set(''); self.show_remarks(at)
    def remark_remove(self):
        i = self.remark_selected()
        if i is None:
            return messagebox.showinfo(self.title(), 'Make a selection to remove in the list first.', parent=self)
        if len(self.remarks) <= 1:
            return messagebox.showinfo(self.title(), 'The list needs at least one item.', parent=self)
        del self.remarks[i]; self.remark_var.set(''); self.show_remarks(min(i, len(self.remarks) - 1))
    def remark_move(self, step):
        i = self.remark_selected()
        if i is None or not 0 <= i + step < len(self.remarks): return
        self.remarks[i], self.remarks[i+step] = self.remarks[i+step], self.remarks[i]
        self.show_remarks(i + step)
    def remark_defaults(self):
        # the choices and words of the template this database uses (Inventory Log: At PAR, Over PAR ...)
        remarks, words = template_remarks(self.a.db.setup_template())
        self.remarks = list(remarks); self.remark_var.set('')
        for k in AUTO_WORD_KEYS:
            if self.word_vars[k].get() == self.empty_for(k):
                self.word_vars[k].set(words.get(k) or self.empty_for(k))
        self.show_remarks()
    # -- save
    def changed(self):
        self.store_scope(); return (self.tests, self.snapshot()) != (self.saved[0], self.saved[1])
    def save(self):
        self.store_scope(); before_default = json.loads(self.saved[1][0])
        before_types = json.loads(self.saved[1][1])
        default = self.default_setup; words = default['words']
        types = {v['name']: (v['choices'], v['auto'], v['words']) for v in self.type_setups.values()}
        try:
            tests, remarks = self.a.db.save_test_settings(self.tests, default['choices'], default['auto'], words, types)
        except ValueError as e: return messagebox.showerror(self.title(), str(e), parent=self)
        except sqlite3.Error as e:
            LOG.exception('Saving the Analyte list failed')
            return messagebox.showerror(self.title(), f'The {L("details.col1")} list could not be saved:\n{e}', parent=self)
        before = {self.key(t): t for t in self.saved[0]}; after = {self.key(t): t for t in tests}
        changes = {}
        for key in sorted(set(before) | set(after)):
            old, new = before.get(key), after.get(key)
            if old != new:
                changes[f'{L("details.col1")} {self.where(new or old)}'] = ['' if old is None else ' | '.join(x for x in old[3:] if x), '' if new is None else ' | '.join(x for x in new[3:] if x)]
        if [self.key(t) for t in tests] != [self.key(t) for t in self.saved[0]] and set(before) == set(after):
            changes['Analyte order'] = ['', 'changed']
        def describe(setup):
            if not setup: return ''
            return f'{", ".join(setup["choices"])} | automatic {"on" if setup["auto"] else "off"} | ' + ' / '.join(setup['words'].get(k, '') for k in AUTO_WORD_KEYS)
        if describe(before_default) != describe(default):
            changes[f'{L("details.col5")} choices ({self.all_types})'] = [describe(before_default), describe(default)]
        after_types = {k: v for k, v in self.type_setups.items()}
        for key in sorted(set(before_types) | set(after_types)):
            old, new = before_types.get(key), after_types.get(key)
            if describe(old) != describe(new):
                changes[f'{L("details.col5")} choices for {(new or old)["name"]}'] = [describe(old) or 'uses ' + self.all_types, describe(new) or 'uses ' + self.all_types]
        if changes:
            log_change(self.a.db, HOST_USER, None, 'setting', 'analyte list', 'edit', changes)
            LOG.info('Analyte list saved: %s rows, %s remark choices, %s Test Types with their own', len(tests), len(remarks), len(types))
        self.destroy()
    def close(self):
        if self.changed() and not messagebox.askyesno(self.title(), 'Close without saving the changes?', parent=self, default='no'):
            return
        self.destroy()

class NameEditorDialog(tk.Toplevel):
    # Edit Tabs (Home) and Edit Page (other tabs). Each row shows its Field ID; Sample Entry rows and Results
    # columns also have a report name. The Results editor also sets the grid size.
    PAGE_TAB = {'organization': 'tab.organization', 'contact': 'tab.contact', 'record': 'tab.record_entry', 'details': 'tab.details'}
    # Renamed tab -> its search tab and Sample Entry row, offered for renaming too.
    RELATED = {'tab.organization': ('tab.organization_search', 'record.organization'), 'tab.contact': ('tab.contact_search', 'record.contact')}
    def __init__(self, a, parent, group):
        super().__init__(parent); self.withdraw(); self.a = a; self.group = group; self.extra_names = {}
        self.page_tab = self.PAGE_TAB.get(group); self.reports = group in ('record', 'details')
        heading = 'Edit Tabs' if group == 'tab' else f'Edit {L(self.page_tab)} Page'
        self.title('Edit Tabs' if group == 'tab' else 'Edit Page'); self.configure(bg=CARD)
        self.transient(parent)
        # Every editable Field ID with its variables (kept when the column count changes).
        self.all_ids = ([self.page_tab] if self.page_tab else []) + [f for f in DISPLAY_DEFAULTS if f.split('.', 1)[0] == group]
        self.vars = {}
        for field_id in self.all_ids:
            report = tk.StringVar(value=RL(field_id)) if self.reports and DISPLAY_DEFAULTS[field_id][1] is not None else None
            self.vars[field_id] = (tk.StringVar(value=L(field_id)), report)
        # Hide tick boxes for the rows that may be hidden (Clinic, Owner and Sample Entry pages)
        self.hides = group in ('organization', 'contact', 'record')
        self.hide_vars = {f: tk.BooleanVar(value=not shown(f)) for f in self.all_ids if f in HIDEABLE} if self.hides else {}
        # Sample Entry rows: Dropdown, Scroll Bar and its height (1-3 rows)
        self.styles = group == 'record'
        self.style_vars = {}
        if self.styles:
            for f in STYLE_FIELDS:
                dropdown, rows = field_style(f)
                self.style_vars[f] = (tk.BooleanVar(value=dropdown), tk.BooleanVar(value=rows > 0), tk.StringVar(value=str(rows or 2)))
        body = tk.Frame(self, bg=CARD, padx=px(26), pady=px(20)); body.pack(fill='both', expand=True)
        tk.Label(body, text=heading, bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').pack(fill='x')
        tk.Label(body, text=self.note(), bg=CARD, fg=TEXT, font=a.input_font, anchor='w', justify='left', wraplength=px(660)).pack(fill='x', pady=(px(4), px(12)))
        if group == 'details':
            rows, cols = a.db.detail_layout(); self.row_count = tk.StringVar(value=str(rows))
            self.col_count = tk.StringVar(value=str(cols))
            layout = tk.Frame(body, bg=CARD); layout.pack(fill='x', pady=(0, px(12)))
            tk.Label(layout, text='Rows per record', bg=CARD, fg=TEXT, font=a.input_font).pack(side='left')
            ttk.Spinbox(layout, from_=1, to=DETAIL_ROWS_MAX, textvariable=self.row_count, width=6, font=a.input_font).pack(side='left', padx=(px(8), px(24)))
            tk.Label(layout, text='Columns', bg=CARD, fg=TEXT, font=a.input_font).pack(side='left')
            ttk.Spinbox(layout, from_=1, to=DETAIL_COLUMNS_MAX, textvariable=self.col_count, width=4, font=a.input_font, command=self.rebuild_rows).pack(side='left', padx=(px(8), 0))
            self.col_count.trace_add('write', lambda *args: self.after_idle(self.rebuild_rows))
            tk.Label(layout, text=f'(rows 1-{DETAIL_ROWS_MAX}, columns 1-{DETAIL_COLUMNS_MAX})', bg=CARD, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'italic')).pack(side='left', padx=(px(14), 0))
            # which columns Paste From Spreadsheet fills and Clear Results empties
            # and which columns Copy Results copies (every column until chosen)
            chosen = {k: set(a.db.detail_column_choice(k)) for k in ('paste', 'clear', 'copy')}
            copy_all = a.db.c.execute("SELECT 1 FROM app_settings WHERE setting_key='details_copy_columns' AND setting_value='*'").fetchone() is not None
            self.column_ticks = {k: {c: tk.BooleanVar(value=c in chosen[k] or (k == 'copy' and copy_all)) for c in range(1, DETAIL_COLUMNS_MAX + 1)}
                for k in ('paste', 'clear', 'copy')}
            tk.Label(body, text=f'Paste: the columns Paste Spreadsheet fills, left to right. Clear: the columns Clear {L("tab.details")} empties. '
                f'Copy: the columns Copy {L("tab.details")} copies.',
                bg=CARD, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'italic'), anchor='w', justify='left', wraplength=px(660)).pack(fill='x', pady=(0, px(8)))
        # The buttons are packed first (at the bottom) so more columns can never push them out of the
        # window; the rows get the space that is left and scroll when they do not fit.
        bar = tk.Frame(body, bg=CARD); bar.pack(side='bottom', pady=(px(14), 0))
        # Load Template: every page's names at once (asks first, then closes this window)
        for text, command in (('Save', self.save), ('Restore Defaults', self.defaults), ('Load Template', self.load_template), ('Cancel', self.destroy)):
            ttk.Button(bar, text=text, style='Action.TButton', command=command).pack(side='left', padx=px(8))
        area = tk.Frame(body, bg=CARD); area.pack(fill='both', expand=True)
        self.canvas = tk.Canvas(area, bg=CARD, highlightthickness=0, bd=0)
        self.scroll = ModernScrollbar(area, self.canvas.yview, width=12)
        # a horizontal scroll bar when the columns are wider than the screen (Sample Entry has 7 columns)
        # themed
        self.xscroll = ModernScrollbar(area, self.canvas.xview, track_color=CARD, orient='horizontal')
        self.canvas.configure(yscrollcommand=self.scroll.set, xscrollcommand=self.xscroll.set)
        self.rows = tk.Frame(self.canvas, bg=CARD)
        self.canvas.create_window((0, 0), window=self.rows, anchor='nw')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.canvas.bind('<Configure>', lambda e: self.update_scrollbar(), add='+')
        self.canvas.bind('<MouseWheel>', self.wheel); self.rows.bind('<MouseWheel>', self.wheel)
        self._shown = None; self.rebuild_rows()
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.update_idletasks()
        # Smaller too: the texts wrap, the rows scroll
        self.minsize(min(self.winfo_reqwidth(), px(620)), min(self.winfo_reqheight(), px(460)))
        self.notes = [w for w in body.winfo_children() if w.winfo_class() == 'Label' and int(float(str(w.cget('wraplength') or 0)))]
        body.bind('<Configure>', self.wrap_notes, add='+')
        a.center_window(self, parent=parent); a.finish_child_window(self); self.grab_set()
    def wrap_notes(self, event):
        wrap = max(px(200), min(px(660), event.width - 2 * px(26)))
        for label in self.notes:
            if int(float(str(label.cget('wraplength')))) != wrap: label.configure(wraplength=wrap)
    def note(self):
        if self.group == 'tab': return 'Rename displayed tabs.'
        if self.group in ('organization', 'contact'):
            search = 'tab.organization_search' if self.group == 'organization' else 'tab.contact_search'
            return (f'Rename displayed tab and page rows. The names are also used on the {L(search)} page and in the Edit Record window. '
                + self.hide_note())
        if self.group == 'record':
            return (f'Rename displayed tab and page rows. The names are also used on the {L("tab.record_search")} page and in the {record_noun()} Edit and {L(self.page_tab)} windows. '
                '"Name on Reports" is printed on the Docx and PDF reports; rows marked "Not on Reports" are not printed. ' + self.hide_note()
                + ' Dropdown: the row offers a list (edit it in Edit Lists; other values can still be typed). Scroll Bar: a box of 1 to 3 rows that scrolls.')
        return ('Rename displayed tab and page columns, and set how many rows and columns for every record. '
            '"Name on Reports" is the column heading in the table of the Docx and PDF reports; the reports show the same columns, in the same order, with only the rows that are filled in. '
            'Rows or columns that are filled in for any record cannot be removed until they are cleared. '
            f'Paste, Clear and Copy choose the columns Paste Spreadsheet fills, Clear {L("tab.details")} empties and Copy {L("tab.details")} copies.')
    def hide_note(self):
        return ('Tick Hide for a row you do not use: it is hidden on this page, in the edit window, on reports, in the search results and on the network pages. '
            'Values already saved are kept and come back when the row is shown again. Rows without a Hide box are always shown.')
    def visible_ids(self):
        if self.group != 'details': return self.all_ids
        try: cols = max(1, min(DETAIL_COLUMNS_MAX, int(self.col_count.get())))
        except (ValueError, tk.TclError):
            cols = len([f for f in self._shown or [] if f.startswith('details.')]) or DETAIL_COLUMNS
        return [self.page_tab] + [f'details.col{i}' for i in range(1, cols + 1)]
    def rebuild_rows(self):
        ids = self.visible_ids()
        if ids == self._shown: return
        self._shown = ids
        for child in self.rows.winfo_children(): child.destroy()
        small = (INPUT_FONT, zoom_size(self, 12), 'bold'); code = (CODE_FONT, zoom_size(self, 11))
        ticks = getattr(self, 'column_ticks', None)
        for c, text in enumerate(['Field ID', 'Name on Screen'] + (['Name on Reports'] if self.reports else []) + (['Hide'] if self.hides else []) + (['Paste', 'Clear', 'Copy'] if ticks else [])
            + (['Dropdown', 'Scroll Bar', 'Rows'] if self.styles else [])):
            tk.Label(self.rows, text=text, bg=CARD, fg=TITLE_FG, font=small, anchor='w').grid(row=0, column=c, sticky='w', padx=(0, px(14)), pady=(0, px(6)))
        hide_column = 3 if self.reports else 2
        for r, field_id in enumerate(ids, start=1):
            screen, report = self.vars[field_id]
            tk.Label(self.rows, text=field_id, bg=CARD, fg=TEXT, font=code, anchor='w').grid(row=r, column=0, sticky='w', padx=(0, px(14)), pady=px(3))
            ttk.Entry(self.rows, textvariable=screen, font=self.a.input_font, width=26).grid(row=r, column=1, sticky='ew', padx=(0, px(14)), pady=px(3))
            if self.reports:
                if report is None:
                    tk.Label(self.rows, text='Not on Reports', bg=CARD, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'italic'), anchor='w').grid(row=r, column=2, sticky='w', pady=px(3))
                else:
                    ttk.Entry(self.rows, textvariable=report, font=self.a.input_font, width=20).grid(row=r, column=2, sticky='ew', padx=(0, px(14)), pady=px(3))
            if self.hides and field_id in self.hide_vars:
                ttk.Checkbutton(self.rows, variable=self.hide_vars[field_id], text='Hide').grid(row=r, column=hide_column, sticky='w', pady=px(3))
            elif self.hides and not field_id.startswith('tab.'):
                tk.Label(self.rows, text='Always shown', bg=CARD, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'italic'), anchor='w').grid(row=r, column=hide_column, sticky='w', pady=px(3))
            if ticks and field_id.startswith('details.col'):
                col = int(field_id[len('details.col'):]); first = hide_column + (1 if self.hides else 0)
                ttk.Checkbutton(self.rows, variable=ticks['paste'][col]).grid(row=r, column=first, pady=px(3))
                ttk.Checkbutton(self.rows, variable=ticks['clear'][col]).grid(row=r, column=first + 1, pady=px(3))
                ttk.Checkbutton(self.rows, variable=ticks['copy'][col]).grid(row=r, column=first + 2, pady=px(3))
            if self.styles and field_id in self.style_vars: self.style_row(field_id, r, hide_column + 1)
        # All rows if they fit the screen, otherwise scroll.
        self.update_idletasks(); wanted = self.rows.winfo_reqheight()
        room = max(px(200), screen_h(self) - px(380))
        self.canvas.configure(width=min(self.rows.winfo_reqwidth(), screen_w(self) - px(140)), height=min(wanted, room), scrollregion=(0, 0, self.rows.winfo_reqwidth(), wanted))
        # the window opens at most 90% of the main window's starting height (the rows scroll)
        self.update_idletasks(); over = self.winfo_reqheight() - round(default_app_height(self.a) * 0.9)
        if over > 0: self.canvas.configure(height=max(px(120), min(wanted, room) - over))
        # The mouse wheel scrolls the rows wherever the pointer is over them.
        for widget in self.rows.winfo_children(): widget.bind('<MouseWheel>', self.wheel)
        self.update_idletasks(); self.update_scrollbar()
    def rescaled(self, ratio):
        self.canvas.configure(scrollregion=(0, 0, self.rows.winfo_reqwidth(), self.rows.winfo_reqheight()))
        self.update_scrollbar()
    def style_row(self, field_id, r, first):
        # Dropdown / Scroll Bar (not both) and the scroll bar's height; the number rows have no scroll bar
        dropdown, scroll, rows = self.style_vars[field_id]
        spin = ttk.Spinbox(self.rows, from_=1, to=STYLE_ROWS_MAX, textvariable=rows, width=3, font=self.a.input_font, state='readonly')
        def sync(changed):
            if changed == 'dropdown' and dropdown.get(): scroll.set(False)
            if changed == 'scroll' and scroll.get(): dropdown.set(False)
            spin.configure(state='readonly' if scroll.get() else 'disabled')
        ttk.Checkbutton(self.rows, variable=dropdown, command=lambda: sync('dropdown')).grid(row=r, column=first, pady=px(3))
        if field_id in NUMBER_FIELDS:
            tk.Label(self.rows, text='Number', bg=CARD, fg=TEXT, font=(INPUT_FONT, zoom_size(self, 11), 'italic')).grid(row=r, column=first + 1, columnspan=2, sticky='w', pady=px(3))
            return
        ttk.Checkbutton(self.rows, variable=scroll, command=lambda: sync('scroll')).grid(row=r, column=first + 1, pady=px(3))
        spin.grid(row=r, column=first + 2, sticky='w', pady=px(3)); sync(None)
    def chosen_styles(self):
        out = {}
        for f, (dropdown, scroll, rows) in self.style_vars.items():
            try: height = int(rows.get())
            except (ValueError, tk.TclError): height = 2
            out[f] = clean_field_style(f, dropdown.get(), height if scroll.get() and not dropdown.get() else 0)
        return out
    def update_scrollbar(self):
        # Scrollbar only while the rows are taller than the space they really got (window size included).
        try:
            wanted = self.rows.winfo_reqheight(); shown = self.canvas.winfo_height()
            xs = self.__dict__.get('xscroll')
            if xs is not None:
                wide = self.rows.winfo_reqwidth() > self.canvas.winfo_width() + 2
                if wide and not xs.winfo_manager(): xs.pack(side='bottom', fill='x', before=self.canvas)
                elif not wide and xs.winfo_manager(): xs.pack_forget(); self.canvas.xview_moveto(0)
            if wanted > shown + 2:
                if not self.scroll.winfo_manager():
                    self.scroll.pack(side='right', fill='y', padx=(px(6), 0), before=self.canvas)
            else:
                if self.scroll.winfo_manager(): self.scroll.pack_forget()
                self.canvas.yview_moveto(0)
        except tk.TclError: pass
    def wheel(self, event):
        first, last = self.canvas.yview()
        if first <= 0 and last >= .999999: return 'break'
        self.canvas.yview_scroll(-3 if event.delta > 0 else 3, 'units'); return 'break'
    def load_template(self):
        if self.a.load_template(self): self.destroy()
    def defaults(self):
        # the names, hidden rows and Results columns of the template this database uses (Animal Testing for
        # databases made before templates)
        key = self.a.db.setup_template() if hasattr(self.a, 'db') else ''
        key = key if key in TEMPLATES else 'animal'; names = template_names(key); template = TEMPLATES[key]
        for field_id, (screen, report) in self.vars.items():
            screen.set(names[field_id][0])
            if report is not None: report.set(names[field_id][1])
        # every row shown
        for field_id, var in self.hide_vars.items():
            var.set(field_id in template['hidden'])
        for f, (dropdown, scroll, rows) in self.__dict__.get('style_vars', {}).items():
            on, height = STYLE_DEFAULTS.get(f, (False, 0)); dropdown.set(on); scroll.set(height > 0)
            rows.set(str(height or 2))
        if self.__dict__.get('styles'): self._shown = None; self.rebuild_rows()
        if self.group == 'details':
            self.row_count.set(str(DETAIL_ROWS)); self.col_count.set(str(template['columns']))
            for k in ('paste', 'clear', 'copy'):
                for c, var in self.column_ticks[k].items(): var.set(c == RESULT_COLUMN)  # Copy too
    @staticmethod
    def style_text(style):
        dropdown, rows = style
        return 'Dropdown' if dropdown else (f'Scroll Bar, {rows} row{"s" if rows != 1 else ""}' if rows else 'One line')
    def check_related_names(self):
        # False = Cancel (keep editing). Otherwise offers to rename the matching search tab.
        for field_id, (search_id, row_id) in self.RELATED.items():
            if field_id not in self.vars: continue
            old, new = L(field_id), ' '.join(self.vars[field_id][0].get().split())
            if not new or new.casefold() == old.casefold(): continue
            search_var = self.vars[search_id][0] if search_id in self.vars else None
            search = ' '.join((search_var.get() if search_var else L(search_id)).split())
            if new.casefold() in search.casefold(): continue
            pattern = re.compile(re.escape(old), re.IGNORECASE)
            suggestion = pattern.sub(new, search, count=1) if pattern.search(search) else f'{new} Search'
            entry_tab = (self.vars['tab.record_entry'][0].get().strip() if 'tab.record_entry' in self.vars else '') or L('tab.record_entry')
            row_note = '' if new.casefold() in L(row_id).casefold() else f'\n\nThe {entry_tab} row "{L(row_id)}" also keeps its name. To change it, use Edit Page on the {entry_tab} tab.'
            answer = messagebox.askyesnocancel(self.title(), f'Also rename the search tab "{search}" to "{suggestion}"?\n\nYes: rename both.  No: keep "{search}".  Cancel: keep editing.' + row_note, parent=self)
            if answer is None: return False
            if answer:
                if search_var: search_var.set(suggestion)
                else: self.extra_names[search_id] = (suggestion, None)
        return True
    def save(self):
        layout = None
        if self.group == 'details':
            try: layout = (int(self.row_count.get()), int(self.col_count.get()))
            except ValueError:
                return messagebox.showerror(self.title(), 'Rows and columns must be whole numbers.', parent=self)
            try: self.a.db.check_detail_layout(*layout)
            except ValueError as e: return messagebox.showerror(self.title(), str(e), parent=self)
            column_choice = {k: [c for c, var in self.column_ticks[k].items() if var.get() and c <= layout[1]] for k in ('paste', 'clear', 'copy')}
            for k, button in (('paste', 'Paste Spreadsheet'), ('clear', f'Clear {L("tab.details")}'), ('copy', f'Copy {L("tab.details")}')):
                if not column_choice[k]:
                    return messagebox.showerror(self.title(), f'Tick at least one column for {button} (Paste / Clear / Copy).', parent=self)
            # every column ticked under Copy: kept as "every column", so columns added later are copied too
            if all(self.column_ticks['copy'][c].get() for c in range(1, layout[1] + 1)):
                column_choice['copy'] = '*'
        self.extra_names = {}
        if not self.check_related_names(): return
        names = {field_id: (screen.get(), report.get() if report is not None else None) for field_id, (screen, report) in self.vars.items()}
        names.update(self.extra_names)
        # hidden rows of this page; the other pages' hidden rows are kept
        hidden = None; was = HIDDEN
        if self.hides:
            hidden = (was - set(self.hide_vars)) | {f for f, var in self.hide_vars.items() if var.get()}
        try:
            styles = self.chosen_styles() if self.styles else None
            self.a.db.save_display_names(names, hidden)
            if styles is not None:
                before = {f: field_style(f) for f in STYLE_FIELDS}; self.a.db.save_field_styles(styles)
                changed = {f: [self.style_text(before[f]), self.style_text(styles[f])] for f in STYLE_FIELDS if before[f] != styles[f]}
                if changed:
                    log_change(self.a.db, HOST_USER, None, 'setting', 'row styles', 'edit', {f'{L(f)} ({f})': v for f, v in changed.items()})
            if layout:
                self.a.db.set_detail_layout(*layout)
                for k, columns in column_choice.items(): self.a.db.set_detail_column_choice(k, columns)
        except ValueError as e: return messagebox.showerror(self.title(), str(e), parent=self)
        except sqlite3.Error as e:
            LOG.exception('Saving page settings failed')
            return messagebox.showerror(self.title(), f'The changes could not be saved:\n{e}', parent=self)
        LOG.info('Display names changed (%s)%s', self.group, f'; results layout {layout[0]} rows x {layout[1]} columns' if layout else '')
        if hidden is not None and hidden != was:
            LOG.info('Hidden rows changed: now hidden %s; shown again %s', ', '.join(sorted(hidden - was)) or 'none', ', '.join(sorted(was - hidden)) or 'none')
        self.destroy(); self.a.apply_display_names()

def list_type_changes(db, lists, saved, renamed):
    # Test Types renamed or removed in Edit Lists that the Analyte list (or per-Test-Type settings) still use:
    # ([(old, new, uses)], [(removed, uses)]).
    TT = 'record.record_type'; now = {x.casefold() for x in lists.get(TT, [])}
    moves = [(old, new) for old, new in renamed.items() if old != new and new.casefold() in now and old.casefold() not in now]
    moved = {old.casefold() for old, _ in moves}
    removed = [x for x in saved.get(TT, []) if x.casefold() not in now and x.casefold() not in moved]
    return [(o, n, db.test_type_use(o)) for o, n in moves if db.test_type_use(o)], [(x, db.test_type_use(x)) for x in removed if db.test_type_use(x)]
class ListEditorDialog(tk.Toplevel):
    # Sample Entry > Edit Lists: add, rename, remove, reorder choices; Restore Defaults; saved together.
    def __init__(self, a, parent, on_breeds=None, start=None):
        super().__init__(parent); self.withdraw(); self.a = a; self.title('Edit Lists')
        self.on_breeds = on_breeds
        self.configure(bg=CARD); self.transient(parent)
        # Species, the rows set to Dropdown in Edit Page, Test Type
        self.lists = {f: list_choices(f) for f in list_fields()}
        # the Breed list is in the List dropdown too (after Species); it opens in its own window
        self.fields = list(list_fields()); self.fields.insert(1, BREED_LIST)
        # the Test Type list comes first, as in the text
        self.fields.sort(key=lambda f: f != 'record.record_type')
        self.saved = {f: list(v) for f, v in self.lists.items()}
        self.current = start if start in self.fields else self.fields[0]
        # lists that ask to add new values
        self.ask = set(a.db.ask_add_lists()); self.saved_ask = set(self.ask)
        self.renamed = {}  # Test Types renamed here: {original: new}
        body = scroll_body(self, px(26), px(20))  # can be made smaller
        tk.Label(body, text='Edit Lists', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').pack(fill='x')
        TT, A = L('record.record_type'), L('details.col1')
        for text, bold in ((f'To add a new {TT}:', True), (f'Choose {TT} under List, type its name in the textbox, click Add, then Save.', False),
            (f'Then add its {plural(A)}:', True), (f'Go to the {L("tab.details")} tab and click Edit {A} List.', False),
            (f'The other lists work the same way. They are the dropdown choices in {L("tab.record_entry")}. Changing a list does not change '
                f'{plural(record_noun().lower())} you already saved.', None)):
            tk.Label(body, text=text, bg=CARD, fg=TEXT, font=(INPUT_FONT, a.font_size, 'bold') if bold else a.input_font, anchor='w', justify='left', wraplength=px(620)).pack(fill='x', pady=(px(8) if bold is not False else 0, px(12) if bold is None else 0))
        top = tk.Frame(body, bg=CARD); top.pack(fill='x', pady=(0, px(10)))
        tk.Label(top, text='List', bg=CARD, fg=TEXT, font=a.input_font).pack(side='left')
        self.which = tk.StringVar(value=self.caption(self.current))
        self.picker = ttk.Combobox(top, textvariable=self.which, values=[self.caption(f) for f in self.fields], state='readonly', width=34, font=a.input_font)
        self.picker.pack(side='left', padx=(px(10), 0))
        self.picker.bind('<<ComboboxSelected>>', self.choose_list)
        # "Add ... to the dropdown?" for a new value typed in Sample Entry: per list, off by default
        middle = tk.Frame(body, bg=CARD); middle.pack(fill='both', expand=True)
        self.box = tk.Listbox(middle, height=10, width=34, activestyle='none', exportselection=False, font=a.input_font, bg=INPUT_BG, fg=INPUT_FG,
            selectbackground=ACTION, selectforeground='#102030', highlightthickness=1, highlightbackground=EDGE, highlightcolor=ACTION, relief='flat', bd=0)
        self.box.pack(side='left', fill='both', expand=True); self.box.bind('<<ListboxSelect>>', self.picked)
        side = tk.Frame(middle, bg=CARD); side.pack(side='left', fill='y', padx=(px(14), 0))
        self.entry_text = tk.StringVar()
        self.entry = ttk.Entry(side, textvariable=self.entry_text, width=24, font=a.input_font)
        self.entry.pack(fill='x', pady=(0, px(8)))
        self.entry.bind('<Return>', lambda e: (self.add(), 'break')[1])
        self.side_buttons = []
        for text, command in (('Add', self.add), ('Rename', self.rename), ('Remove', self.remove), ('Move Up', lambda: self.move(-1)), ('Move Down', lambda: self.move(1))):
            button = ttk.Button(side, text=text, style='Small.TButton', command=command)
            button.pack(fill='x', pady=px(3)); self.side_buttons.append(button)
        # the Breed list has its own window (search, custom breeds); opened when the Breed list is chosen
        self.breed_button = ttk.Button(side, text=f'Open {L("record.subcategory")} List', style='Small.TButton', command=self.open_breeds)
        self.ask_this = tk.BooleanVar(value=self.current in self.ask)
        self.ask_box = ttk.Checkbutton(body, variable=self.ask_this, text='', command=lambda: self.set_ask(self.current, self.ask_this.get()))
        self.ask_box.pack(anchor='w', pady=(px(8), 0))
        # the Breed "Ask to add" tick box is this one, shown when the Breed list is chosen
        bar = tk.Frame(body, bg=CARD); bar.pack(pady=(px(16), 0))
        for text, command in (('Save', self.save), ('Restore Defaults', self.defaults), ('Cancel', self.close)):
            ttk.Button(bar, text=text, style='Action.TButton', command=command).pack(side='left', padx=px(8))
        self.show_list(); self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close())
        open_scroll_window(a, self, parent=parent); a.finish_child_window(self)
        self.grab_set(); self.entry.focus_set()
    def open_breeds(self):
        # The Breed List window takes over while open, then Edit Lists again.
        self.grab_release()
        win = SubcategoryManagerWindow(self.a, on_change=self.on_breeds)
        try:
            win.transient(self); win.grab_set(); self.wait_window(win)
        finally:
            if self.winfo_exists(): self.grab_set(); self.show_list()
    @staticmethod
    def caption(field_id): return f'{L(field_id)} ({field_id})'
    def choose_list(self, event=None):
        wanted = self.which.get()
        self.current = next((f for f in self.__dict__.get('fields') or list_fields() if self.caption(f) == wanted), self.current)
        self.show_list()
    def set_ask(self, field_id, on):
        if on: self.ask.add(field_id)
        else: self.ask.discard(field_id)
    def show_list(self, select=None):
        breeds = self.current == BREED_LIST
        if hasattr(self, 'ask_this'):
            self.ask_this.set(self.current in self.ask)
            self.ask_box.configure(text=f'Ask to add new {L(self.current)} typed in {L("tab.record_entry")}')
        # the Breed list is shown here; it is changed in its own window (Open Breed List)
        for button in self.__dict__.get('side_buttons', []):
            button.configure(state='disabled' if breeds else 'normal')
        if 'breed_button' in self.__dict__:
            if breeds and not self.breed_button.winfo_manager():
                self.breed_button.pack(fill='x', pady=(px(12), px(3)))
            elif not breeds and self.breed_button.winfo_manager(): self.breed_button.pack_forget()
        self.box.delete(0, 'end')
        for value in (self.a.db.subcategory_values() if breeds else self.lists[self.current]):
            self.box.insert('end', value)
        if select is not None and 0 <= select < self.box.size():
            self.box.selection_clear(0, 'end'); self.box.selection_set(select); self.box.see(select)
    def selected(self):
        picked = self.box.curselection(); return int(picked[0]) if picked else None
    def picked(self, event=None):
        i = self.selected()
        if i is not None and self.current != BREED_LIST: self.entry_text.set(self.lists[self.current][i])
    def typed(self):
        value = ' '.join(self.entry_text.get().split())
        if not value:
            messagebox.showinfo('Edit Lists', 'Type the item in the box first.', parent=self); return None
        if len(value) > LIST_ITEM_MAX:
            messagebox.showerror('Edit Lists', f'An item can be at most {LIST_ITEM_MAX} characters.', parent=self)
            return None
        return value
    def add(self):
        if self.current == BREED_LIST: return self.open_breeds()
        value = self.typed(); items = self.lists[self.current]
        if value is None: return
        if value.casefold() in {x.casefold() for x in items}:
            return messagebox.showinfo('Edit Lists', f'"{value}" is already in the list.', parent=self)
        if len(items) >= LIST_MAX_ITEMS:
            return messagebox.showerror('Edit Lists', f'A list can have at most {LIST_MAX_ITEMS} items.', parent=self)
        i = self.selected(); at = len(items) if i is None else i + 1; items.insert(at, value)
        self.entry_text.set(''); self.show_list(at)
    def rename(self):
        if self.current == BREED_LIST: return self.open_breeds()
        i = self.selected(); items = self.lists[self.current]
        if i is None:
            return messagebox.showinfo('Edit Lists', 'Make a selection to rename in the list first.', parent=self)
        value = self.typed()
        if value is None: return
        if value.casefold() in {x.casefold() for j, x in enumerate(items) if j != i}:
            return messagebox.showinfo('Edit Lists', f'"{value}" is already in the list.', parent=self)
        if self.current == 'record.record_type':
            # remembered so Save can rename it in Edit Analyte List too
            old = items[i]; first = next((k for k, v in self.renamed.items() if v == old), old)
            self.renamed[first] = value
        items[i] = value; self.show_list(i)
    def remove(self):
        if self.current == BREED_LIST: return self.open_breeds()
        i = self.selected(); items = self.lists[self.current]
        if i is None:
            return messagebox.showinfo('Edit Lists', 'Make a selection to remove in the list first.', parent=self)
        if len(items) <= 1 and not empty_ok(self.current):
            return messagebox.showinfo('Edit Lists', 'A list needs at least one item.', parent=self)
        del items[i]; self.entry_text.set(''); self.show_list(min(i, len(items) - 1))
    def move(self, step):
        if self.current == BREED_LIST: return
        i = self.selected(); items = self.lists[self.current]
        if i is None or not 0 <= i + step < len(items): return
        items[i], items[i+step] = items[i+step], items[i]; self.show_list(i + step)
    def defaults(self):
        if self.current == BREED_LIST: return  # the Breed list keeps its own window
        self.lists[self.current] = list_defaults(self.current); self.entry_text.set(''); self.show_list()
    def changed(self): return self.lists != self.saved or self.ask != self.saved_ask
    def save(self):
        TT = L('record.record_type'); A = L('details.col1')
        renamed, removed = list_type_changes(self.a.db, self.lists, self.saved, self.__dict__.get('renamed') or {})
        if removed:
            names = ', '.join(f'{x} ({rows} {A} row{"s" if rows != 1 else ""})' for x, rows in removed)
            if not messagebox.askyesno('Edit Lists', f'Remove {names} from the {TT} list? It can then no longer be chosen for a {record_noun().lower()}; '
                f'its {A} rows stay in Edit {A} List and saved records keep it.', parent=self, default='no'):
                return
        carry = []
        for old, new, rows in renamed:
            if messagebox.askyesno('Edit Lists', f'Rename {old} to {new} in Edit {A} List too ({rows} {A} row{"s" if rows != 1 else ""}, with its '
                f'{L("details.col5")} choices and text templates)? Saved records keep {old}.', parent=self):
                carry.append((old, new))
        try: self.a.db.save_lists(self.lists, ask=self.ask)
        except ValueError as e: return messagebox.showerror('Edit Lists', str(e), parent=self)
        except sqlite3.Error as e:
            LOG.exception('Saving the lists failed')
            return messagebox.showerror('Edit Lists', f'The lists could not be saved:\n{e}', parent=self)
        for field_id in self.lists:
            if self.lists[field_id] != self.saved.get(field_id):
                LOG.info('List %s changed: %s -> %s', field_id, self.saved[field_id], self.lists[field_id])
        if self.ask != self.saved_ask:
            LOG.info('Lists that ask to add new values: %s', ', '.join(sorted(self.ask)) or 'none')
        for old, new in carry:
            try:
                rows = self.a.db.rename_test_type(old, new)
                log_change(self.a.db, HOST_USER, None, 'setting', 'analyte list', 'edit', {f'{TT} renamed': [old, f'{new} ({rows} {A} rows)']})
            except (ValueError, sqlite3.Error) as e:
                messagebox.showerror('Edit Lists', f'{old} could not be renamed in Edit {A} List: {e}', parent=self)
        self.destroy(); self.a.apply_lists()
    def close(self):
        if self.changed() and not messagebox.askyesno('Edit Lists', 'Close without saving the changes?', parent=self, default='no'):
            return
        self.destroy()

# Results grid in its own window.
class DetailsWindow(tk.Toplevel):
    def __init__(self, a, record_number):
        super().__init__(a); self.withdraw(); self.a = a; self.title(f"{L('tab.details')} - {record_number}")
        self.minsize(*px_size(self, 640, 420))
        self.configure(bg=PAGE); self.details_page = DetailsPage(self, a, close_command=self.close_window)
        self.details_page.pack(fill='both', expand=True); self.protocol('WM_DELETE_WINDOW', self.close_window)
        a.details_windows.add(self); a.apply_widget_fonts(self); self.details_page.open(record_number)
        width, height = child_size(a, 1050, 760)
        self.a.center_window(self, parent=a, width=width, height=height); self.a.finish_child_window(self)
    def close_window(self):
        self.a.details_windows.discard(self)
        try: self.destroy()
        except tk.TclError: pass

# Shared sizing for the Sample Entry and Sample Edit windows.
class RecordFormWindowMixin:
    def least_size(self):
        # 640 (scaled, more when zoomed in) as the main window, and what the title needs beside the buttons
        need = max(zoom_px(self, APP_LEAST), self.form.header_min_card_width() + self.form.sb.winfo_reqwidth() + px(4))
        return min(need, screen_w(self) - 40), px_size(self, 640, 420)[1]
    def rescaled(self, ratio): self.fit_min_width()
    def fit_min_width(self):
        # Re-run after zoom.
        try:
            self.update_idletasks(); need, high = self.least_size(); self.minsize(need, high)
            if self.state() == 'normal' and self.winfo_width() < need:
                self.geometry(f'{need}x{self.winfo_height()}')
        except Exception: pass
    def open_form_window(self):
        # Not larger than the main window (it opened at its full size over a small one)
        self.update_idletasks(); need, high = self.least_size(); self.minsize(need, high)
        width, height = child_size(self.a, 1120, 860)
        self.a.center_window(self, parent=self.a, width=max(need, width), height=max(high, height))
        self.a.finish_child_window(self)
# Sample Entry in its own window.
class RecordEntryWindow(RecordFormWindowMixin, tk.Toplevel):
    def __init__(self, a):
        super().__init__(a); self.a = a; name_window_title(self, 'tab.record_entry')
        self.configure(bg=PAGE); self.withdraw()
        self.form = RecordForm(self, a, close_command=self.close_window, popup=True)
        self.form.pack(fill='both', expand=True); self.protocol('WM_DELETE_WINDOW', self.close_window)
        a.record_entry_windows.add(self); a.apply_widget_fonts(self); self.open_form_window()
    def close_window(self):
        self.a.record_entry_windows.discard(self); self.destroy()
# Sample Edit in its own window.
class RecordEditWindow(RecordFormWindowMixin, tk.Toplevel):
    def __init__(self, a, record_number):
        # Edit Log - ... with the Inventory Log names
        super().__init__(a); self.a = a; self.title(f'Edit {record_noun()} - {record_number}')
        self.configure(bg=PAGE); self.withdraw()
        self.form = RecordForm(self, a, edit=True, close_command=self.close_window, popup=True)
        self.form.pack(fill='both', expand=True); self.protocol('WM_DELETE_WINDOW', self.close_window)
        a.record_entry_windows.add(self); a.apply_widget_fonts(self); self.form.load(record_number)
        self.open_form_window()
    def close_window(self):
        self.a.record_entry_windows.discard(self); self.destroy()


# Settings tab: window, appearance, backups, program files; network rows in the Commercial Edition.
class SettingsPage(ScrollPage):
    def __init__(self, p, a):
        super().__init__(p, 'Settings'); self.a = a; self.buttons = {}
        self.card.grid_columnconfigure(0, minsize=px(130))
        # as wide as the buttons ask for, narrower when the window is
        self.card.grid_columnconfigure(1, minsize=px(150), weight=1, uniform='settings_buttons')
        self.card.grid_columnconfigure(2, minsize=px(150), weight=1, uniform='settings_buttons')
        self.canvas.bind('<Configure>', self.rewrap, add='+')
        tk.Label(self.card, text='Window', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=1, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        self.choice(1, 1, 'Windowed', a.windowed, 'window', 'windowed')
        self.choice(1, 2, 'Windowed Fullscreen', a.maximized, 'window', 'fullscreen')
        tk.Label(self.card, text='Appearance', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=2, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        self.choice(2, 1, 'Dark Mode', lambda: a.apply_theme('dark'), 'theme', 'dark')
        self.choice(2, 2, 'Light Mode', lambda: a.apply_theme('light'), 'theme', 'light')
        row = 3
        if network:
            # Commercial: network access rows.
            def label(r, text):
                tk.Label(self.card, text=text, bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=r, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
            label(3, 'Server'); self.choice(3, 1, 'On', a.start_server, 'server', 'on')
            self.choice(3, 2, 'Off', a.stop_server, 'server', 'off')
            self.server_status = tk.Label(self.card, text='Server Offline', bg=CARD, fg=TEXT, font=a.field_font, anchor='w', justify='left')
            self.server_status.grid(row=4, column=1, columnspan=2, sticky='w', padx=px(8), pady=(0, px(8)))
            label(5, 'Server Options')
            # no shutdown / devices / port text here (they are in that window); Change History beside it
            self.action(5, 1, 'Shutdown Time / Devices', lambda: ServerOptionsDialog(a))
            self.action(5, 2, 'Change History', lambda: ChangeHistoryWindow(a))
            label(6, 'Network Users'); self.action(6, 1, 'Manage Users', lambda: NetworkUsersDialog(a))
            label(7, 'Network Certificate'); self.action(7, 1, 'Client Certificate', a.show_certificate)
            label(8, 'License'); self.action(8, 1, 'Enter License Code', a.load_license)
            self.license_label = tk.Label(self.card, text='', bg=CARD, fg=TEXT, font=a.field_font, anchor='w', justify='left', wraplength=px(330))
            self.license_label.grid(row=8, column=2, sticky='w', padx=px(8))
            self.license_message = tk.Label(self.card, text='', bg=CARD, fg=TITLE_FG, font=(INPUT_FONT, 11, 'bold'), anchor='w', justify='left', wraplength=px(620))
            self.license_message.grid(row=9, column=1, columnspan=2, sticky='w', padx=px(8))
            row = 10
        tk.Label(self.card, text='Database Backups', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=row, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        # Create Backup is in the Backup Options window
        self.action(row, 1, 'Backup Options', lambda: BackupOptionsDialog(a))
        self.backup_status = tk.Label(self.card, text='', bg=CARD, fg=TEXT, font=a.field_font, anchor='w', justify='left', wraplength=px(560))
        self.backup_status.grid(row=row + 1, column=1, columnspan=2, sticky='w', padx=px(8), pady=(0, px(8)))
        self.backup_status.grid_remove()  # shown only when an automatic backup failed
        # no Program Files row: the check runs by itself after start, and Check_Program_Files.bat
        # runs it without the program.
        # Date and Time: the date and time formats everything is shown and typed in.
        tk.Label(self.card, text='Date and Time', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=row + 2, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        self.action(row + 2, 1, 'Date / Time Format', lambda: DateTimeFormatDialog(a))
        # Page Setup: hide or show buttons on the tabs
        tk.Label(self.card, text='Page Setup', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=row + 3, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        self.action(row + 3, 1, 'Page Setup', lambda: PageSetupDialog(a))
        # License Terms: read them again (accepted on first start)
        tk.Label(self.card, text='License Terms', bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=row + 4, column=0, sticky='w', padx=(0, px(22)), pady=px(10))
        self.action(row + 4, 1, 'View License Terms', lambda: TermsWindow.view(a))
        # same gaps as the rows above (Minimize To System Tray had extra space above it)
        self.action(row + 5, 1, 'Minimize To System Tray', a.minimize_tray)
        self.action(row + 6, 1, 'Close Program', a.close_program)
        self.rights_label = tk.Label(self.card, text=RIGHTS_STATEMENT, bg=CARD, fg=TEXT, font=(INPUT_FONT, 10), justify='left', anchor='w', wraplength=px(620))
        self.rights_label.grid(row=row + 7, column=0, columnspan=3, sticky='w', pady=(px(28), px(4)))
        self.refresh_selection()
    def rewrap(self, event=None):
        # the long texts wrap within the card of a narrow window
        try:
            avail = (event.width if event else self.canvas.winfo_width()) - 2 * px(42)
            beside = avail - px(190)
            for name, most, room in (('rights_label', 620, avail), ('license_message', 620, beside), ('backup_status', 560, beside), ('license_label', 330, beside // 2 - px(16))):
                label = getattr(self, name, None)
                if label is not None: label.configure(wraplength=max(px(120), min(px(most), room)))
        except tk.TclError: pass
    def status(self, text):
        if hasattr(self, 'server_status'): self.server_status.configure(text=text)
    def action(self, row, column, text, command, pady=None):
        # Same size as the Window / Appearance / Server choices.
        holder = tk.Frame(self.card, bg=CARD, width=px(238), height=px(48))
        holder.grid(row=row, column=column, padx=px(6), pady=px(4) if pady is None else pady, sticky='ew')
        holder.pack_propagate(False)
        ttk.Button(holder, text=text, style='Settings.TButton', command=command).pack(fill='both', expand=True)
    def choice(self, row, column, text, command, key, value):
        holder = tk.Frame(self.card, bg=TAB, width=px(238), height=px(48), highlightbackground=EDGE, highlightthickness=1)
        holder.grid(row=row, column=column, padx=px(6), pady=px(4), sticky='ew'); holder.grid_propagate(False)
        accent = tk.Frame(holder, bg=TAB, height=px(3)); accent.pack(fill='x')
        button = tk.Button(holder, text=text, command=command, bg=TAB, fg=TEXT, activebackground=BLUE, activeforeground=TEXT, bd=0, font=(INPUT_FONT, 12, 'bold'))
        button.pack(fill='both', expand=True)
        self.buttons.setdefault(key, {})[value] = (holder, accent, button)
        button.bind('<Enter>', lambda e, k=key, v=value: self.hover(k, v, True))
        button.bind('<Leave>', lambda e, k=key, v=value: self.hover(k, v, False))
    def selected_values(self):
        return {'window': getattr(self.a, 'window_mode', 'windowed'), 'theme': self.a.theme_mode, 'server': 'on' if getattr(self.a, 'network_server', None) else 'off'}
    def hover(self, key, value, on):
        # Hover color like the tabs; the selected choice gets a lighter blue.
        try:
            holder, accent, button = self.buttons[key][value]
            selected = self.selected_values().get(key) == value; light = self.a.theme_mode == 'light'
            if on:
                color = ('#c9d9ea' if light else '#2f4b6c') if selected else ('#f3f6f9' if light else '#3b434e')
            else: color = BLUE if selected else TAB
            button.configure(bg=color, activebackground=color)
        except Exception: pass
    def refresh_selection(self):
        selected = self.selected_values()
        for key, choices in self.buttons.items():
            for value, (holder, accent, button) in choices.items():
                active = selected.get(key) == value; holder.configure(bg=TAB, highlightbackground=EDGE)
                accent.configure(bg=SALMON if active else TAB)
                button.configure(bg=BLUE if active else TAB, fg=TEXT, activebackground=BLUE, activeforeground=TEXT)
INACTIVE_ACCOUNT_TEXT = 'This account belongs to an inactive employee.'
USERNAME_RE = re.compile(r'[A-Za-z0-9][A-Za-z0-9._-]{1,31}')
class NetworkUsersDialog(tk.Toplevel):
    # Commercial: Settings > Network Users. Own username/password (PBKDF2 hash) and view or edit rights.
    # Users are made inactive, not deleted, so Change History keeps their names.
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Network Users'); self.configure(bg=CARD)
        self.transient(a)
        body = scroll_body(self, px(18), px(16))  # can be made smaller
        tk.Label(body, text='People who can log in to the network pages. Edit rights allow changing records; view-only users can only look.', bg=CARD, fg=TEXT, font=a.field_font, justify='left', wraplength=px(640)).pack(anchor='w', pady=(0, px(10)))
        # no Name column (the browser shows the linked employee's name); headings line up with the text
        cols = ('username', 'employee', 'rights', 'status', 'last')
        self.t = ttk.Treeview(body, columns=cols, show='headings', height=10, selectmode='browse')
        for c, t, w in zip(cols, ('Username', L('tab.employee'), 'Rights', 'Status', 'Last Login'), (150, 220, 100, 90, 170)):
            self.t.heading(c, text=t, anchor='w'); self.t.column(c, width=px(w), anchor='w')
        self.t.pack(fill='both', expand=True); self.t.bind('<Double-1>', lambda e: self.edit())
        bar = tk.Frame(body, bg=CARD); bar.pack(fill='x', pady=(px(12), 0))
        for text, cmd in (('Add User', self.add), ('Edit User', self.edit), ('Reset Password', self.reset_password), ('Turn Inactive / Active', self.toggle), ('Close', self.destroy)):
            ttk.Button(bar, text=text, style='Small.TButton', command=cmd).pack(side='left', padx=(0, px(8)))
        self.bind('<Escape>', lambda e: self.destroy()); self.refresh()
        open_scroll_window(a, self, parent=a); a.finish_child_window(self); self.grab_set()
    def refresh(self):
        self.t.delete(*self.t.get_children())
        for r in self.a.db.q('SELECT u.user_id,u.username,u.display_name,u.can_edit,u.active,u.last_login,e.employee_name,e.active AS works FROM network_users u LEFT JOIN employees e ON e.employee_id=u.employee_id ORDER BY u.active DESC,u.username COLLATE NOCASE'):
            last = display_task_time(r['last_login']) if r['last_login'] else 'Never'
            self.t.insert('', 'end', iid=str(r['user_id']), values=(r['username'], (r['employee_name'] + ('' if r['works'] else ' (inactive)')) if r['employee_name'] else '(choose an employee)', 'Edit' if r['can_edit'] else 'View only', 'Active' if r['active'] else 'Inactive', last))
    def selected(self):
        sel = self.t.selection()
        if not sel: messagebox.showinfo('Network Users', 'Select a user first.', parent=self); return None
        return self.a.db.q('SELECT * FROM network_users WHERE user_id=?', (int(sel[0]),))[0]
    def end_sessions(self, username):
        if getattr(self.a, 'network_server', None): self.a.network_server.end_user_sessions(username)
    def add(self):
        # every network user is an employee: an active one without a network account is needed
        free = self.a.db.q('SELECT 1 FROM employees e WHERE e.active=1 AND NOT EXISTS (SELECT 1 FROM network_users u WHERE u.employee_id=e.employee_id)')
        # none left (a new database has no employees at all): the person's name is asked here
        added = None
        if not free:
            added = self.add_employee()
            if not added: return
        UserDialog(self, None, employee=added)
    def add_employee(self):
        # the employee's number, or None
        name = NameDialog.ask(self.a, self, f'Add {L("tab.employee")}', 'Each network user is an employee. Type the name of the person to add:')
        if not name: return None
        same = [e for e in self.a.db.employee_rows() if ' '.join(e['employee_name'].split()).casefold() == name.casefold()]
        if any(e['active'] for e in same):
            messagebox.showinfo('Network Users', f'{name} already has a network account.', parent=self)
            return None
        if same:
            if not messagebox.askyesno('Network Users', f'{name} is archived. Make {name} active again?', parent=self):
                return None
            number = same[0]['employee_id']; self.a.db.set_employee_active(number, True)
        else: number = self.a.db.add_employee(name); LOG.info('Employee %s added from Network Users', number)
        self.a.refresh_deferred('employees'); return number
    def edit(self):
        r = self.selected()
        if r: UserDialog(self, r)
    def reset_password(self):
        r = self.selected()
        if r: UserDialog(self, r, password_only=True)
    def toggle(self):
        r = self.selected()
        if not r: return
        active = 0 if r['active'] else 1
        with self.a.db.c:
            self.a.db.c.execute('UPDATE network_users SET active=? WHERE user_id=?', (active, r['user_id']))
        if not active: self.end_sessions(r['username'])
        LOG.info('Network user %s made %s', r['username'], 'active' if active else 'inactive'); self.refresh()
# Add / edit a network user, or reset a password.
class UserDialog(tk.Toplevel):
    def __init__(self, owner, row, password_only=False, employee=None):
        # employee: the one just added for this new user
        super().__init__(owner); self.withdraw(); self.owner = owner; self.a = owner.a; self.row = row
        self.password_only = password_only
        self.title('Reset Password' if password_only else ('Edit User' if row else 'Add User'))
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(owner); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        a = self.a
        self.username = tk.StringVar(value=row['username'] if row else '')
        self.can_edit = tk.BooleanVar(value=bool(row['can_edit']) if row else False)
        self.first = tk.StringVar(); self.second = tk.StringVar(); r = 0
        def entry(label, var, show=None, state='normal'):
            nonlocal r
            tk.Label(body, text=label, bg=CARD, fg=TEXT, font=a.field_font).grid(row=r, column=0, sticky='e', padx=(0, px(10)), pady=px(4))
            w = ttk.Entry(body, textvariable=var, width=30, font=a.input_font, show=show, state=state)
            w.grid(row=r, column=1, sticky='ew', pady=px(4)); r += 1; return w
        first = entry('Username', self.username, state='disabled' if row else 'normal')
        if not password_only:
            # the Employee this user is: on the network pages New Record and Add Task start with
            # them as Responsible. Active employees, plus the linked one if inactive. required, and
            # the network pages show this employee's name.
            linked = row['employee_id'] if row and 'employee_id' in row.keys() else None
            people = a.db.q('SELECT employee_id,employee_name,active FROM employees WHERE active=1 OR employee_id=? ORDER BY natural_key(employee_name),employee_id', (linked or -1,))
            self.employee_ids = [p['employee_id'] for p in people]
            # one network account per employee: an employee linked to another user is marked with that user
            taken = self.linked_users()
            labels = [p['employee_name'] + ('' if p['active'] else ' (inactive)')
                + (f" (linked to {taken[p['employee_id']]})" if p['employee_id'] in taken else '') for p in people]
            chosen = linked or employee
            self.employee = tk.StringVar(value=labels[self.employee_ids.index(chosen)] if chosen in self.employee_ids else '')
            self.employee_labels = labels
            tk.Label(body, text=L('tab.employee'), bg=CARD, fg=TEXT, font=a.field_font).grid(row=r, column=0, sticky='e', padx=(0, px(10)), pady=px(4))
            # the account of an inactive employee stays theirs: its Employee cannot be changed
            self.locked = bool(linked) and any(p['employee_id'] == linked and not p['active'] for p in people)
            ttk.Combobox(body, textvariable=self.employee, values=labels, state='disabled' if self.locked else 'readonly', width=28, font=a.input_font).grid(row=r, column=1, sticky='ew', pady=px(4))
            r += 1
            note = ('This account belongs to an inactive employee' if self.locked
                else 'The network pages show this name, and new records and tasks start with this person as Responsible.')
            tk.Label(body, text=note, bg=CARD, fg=TEXT, font=(INPUT_FONT, 10)).grid(row=r, column=1, sticky='w')
            r += 1
            ttk.Checkbutton(body, text='Can edit records (otherwise view only)', variable=self.can_edit).grid(row=r, column=1, sticky='w', pady=px(6))
            r += 1
        if password_only or not row:
            # Show / Hide beside each password box, so the person can check what they typed.
            for label, var in (('Password', self.first), ('Confirm Password', self.second)):
                box = entry(label, var, '\u2022')
                show = ttk.Button(body, text='Show', style='Small.TButton', width=6)
                show.configure(command=lambda box=box, show=show: self.toggle_shown(box, show))
                show.grid(row=r - 1, column=2, sticky='w', padx=(px(8), 0), pady=px(4))
            tk.Label(body, text=f'At least {network.PASSWORD_MIN} characters. Give it to the person privately.', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10)).grid(row=r, column=1, sticky='w')
            r += 1
        bar = tk.Frame(body, bg=CARD); bar.grid(row=r, column=0, columnspan=2, pady=(px(14), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        open_scroll_window(a, self, parent=owner); a.finish_child_window(self); self.grab_set()
        (first if not row else self).focus_set()
    @staticmethod
    def toggle_shown(box, button):
        # Show the typed password as text, or hide it again behind dots.
        hidden = box.cget('show') != ''
        box.configure(show='' if hidden else '\u2022'); button.configure(text='Hide' if hidden else 'Show')
    def linked_users(self):
        # {employee_id: username} for employees linked to a network user other than this one.
        me = self.row['user_id'] if self.row else -1
        return {r['employee_id']: r['username'] for r in self.a.db.q(
                'SELECT employee_id,username FROM network_users WHERE employee_id IS NOT NULL AND user_id<>? ORDER BY user_id', (me,))}
    def inactive_owner(self):
        # The employee_id this account is linked to if that employee is inactive (the link is then fixed), else None.
        if not self.row: return None
        r = self.a.db.q('SELECT u.employee_id FROM network_users u JOIN employees e ON e.employee_id=u.employee_id WHERE u.user_id=? AND e.active=0', (self.row['user_id'],))
        return r[0]['employee_id'] if r else None
    def chosen_employee(self):
        # The linked Employee's id, or None when none is chosen.
        try: return self.employee_ids[self.employee_labels.index(self.employee.get())]
        except (AttributeError, ValueError): return None
    def save(self):
        username = self.username.get().strip()
        if not self.row:
            if not USERNAME_RE.fullmatch(username):
                return messagebox.showerror(self.title(), 'Usernames are 2-32 characters: letters, digits, dot, dash or underscore, starting with a letter or digit.', parent=self)
            if self.a.db.q('SELECT 1 FROM network_users WHERE username=?', (username,)):
                return messagebox.showerror(self.title(), 'That username already exists.', parent=self)
        if self.password_only or not self.row:
            problem = network.password_problem(self.first.get())
            if problem: return messagebox.showerror(self.title(), problem, parent=self)
            if self.first.get() != self.second.get():
                return messagebox.showerror(self.title(), 'The two passwords are different.', parent=self)
            hashed = network.hash_password(self.first.get())
        if not self.password_only:
            # an employee can have only one network account
            employee = self.chosen_employee(); other = self.linked_users().get(employee)
            if self.row and self.inactive_owner() not in (None, employee):
                return messagebox.showerror(self.title(), INACTIVE_ACCOUNT_TEXT, parent=self)
            if employee is None:
                return messagebox.showerror(self.title(), f'Choose the {L("tab.employee").lower()} this network user is.', parent=self)
            if employee is not None and other:
                who = self.a.db.q('SELECT employee_name FROM employees WHERE employee_id=?', (employee,))
                who = who[0]['employee_name'] if who else f'Employee {employee}'
                return messagebox.showerror(self.title(), f"{who} is already linked to {other}.", parent=self)
        try:
            with self.a.db.c:
                if not self.row:
                    self.a.db.c.execute('INSERT INTO network_users(username,display_name,password_hash,can_edit,active,created_at,employee_id) VALUES(?,?,?,?,1,?,?)', (username, None, hashed, int(self.can_edit.get()), datetime.now().isoformat(timespec='seconds'), self.chosen_employee()))
                elif self.password_only:
                    self.a.db.c.execute('UPDATE network_users SET password_hash=? WHERE user_id=?', (hashed, self.row['user_id']))
                else:
                    self.a.db.c.execute('UPDATE network_users SET can_edit=?,employee_id=? WHERE user_id=?', (int(self.can_edit.get()), self.chosen_employee(), self.row['user_id']))
        except sqlite3.IntegrityError as e:
            # a database rule caught it (changed meanwhile): nothing saved
            if 'inactive employee' in str(e):
                return messagebox.showerror(self.title(), INACTIVE_ACCOUNT_TEXT, parent=self)
            return messagebox.showerror(self.title(), 'That employee was just linked to another network user. An employee can have only one network account. Nothing was saved.', parent=self)
        if not self.password_only:
            self.a.db.add_network_user_rule()
        if self.row: self.owner.end_sessions(self.row['username'])  # rights or password changed: log in again
        LOG.info('Network user %s %s', username, 'added' if not self.row else ('password reset' if self.password_only else 'changed'))
        self.owner.refresh(); self.destroy()
def network_banner(holder, text, reload, before=None):
    # Garnet "changed from the network" bar with Reload, at the top of an open form.
    clear_network_banner(holder)
    bar = tk.Frame(holder, bg=ICON_GARNET, padx=px(12), pady=px(8)); holder._network_banner = bar
    tk.Label(bar, text=text, bg=ICON_GARNET, fg='#ffffff', font=(INPUT_FONT, 12), anchor='w', justify='left', wraplength=px(560)).pack(side='left', fill='x', expand=True)
    ttk.Button(bar, text='Reload', style='Small.TButton', command=reload).pack(side='right', padx=(px(10), 0))
    bar.pack(side='top', fill='x', padx=px(12), pady=(px(10), 0), **({'before': before} if before is not None else {}))
    return bar
def clear_network_banner(holder):
    bar = getattr(holder, '_network_banner', None)
    if bar is not None:
        try: bar.destroy()
        except tk.TclError: pass
    holder._network_banner = None
def network_change_text(who, when, noun, renamed=None, view_only=False):
    try: when = clock_text(datetime.fromisoformat(when))
    except (TypeError, ValueError): when = ''
    return (f'{who} changed this {noun} from the network' + (f' at {when}' if when else '') + (f" (new {L('record.record_number')}: {renamed})" if renamed else '') +
        ('. Click Reload to see it.' if view_only else '. Click Reload to see it. Unsaved changes here will be lost; Save is refused until you reload.'))

class ChangeHistoryWindow(tk.Toplevel):
    # Commercial: Settings > Change History. Double-click a line for old and new values.
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Change History')
        self.configure(bg=CARD); self.transient(a)
        body = tk.Frame(self, bg=CARD, padx=px(16), pady=px(14)); body.pack(fill='both', expand=True)
        top = tk.Frame(body, bg=CARD); top.pack(fill='x')
        # Can be made smaller: the search goes on in a second row, the list has a scroll bar across
        flow = FlowRow(top); flow.pack(fill='x')
        flow.add(tk.Label(flow, text='Search (record, user or device):', bg=CARD, fg=TEXT, font=a.field_font))
        self.q = tk.StringVar(); e = ttk.Entry(flow, textvariable=self.q, width=30, font=a.input_font)
        e.bind('<Return>', lambda ev: self.refresh())
        flow.add(e, ttk.Button(flow, text='Search', style='Small.TButton', command=self.refresh))
        cols = ('when', 'who', 'device', 'record', 'action', 'changes')
        ttk.Button(body, text='Close', style='Small.TButton', command=self.destroy).pack(side='bottom', anchor='e', pady=(px(10), 0))
        area = tk.Frame(body, bg=CARD); area.pack(fill='both', expand=True, pady=(px(10), 0))
        self.t = ttk.Treeview(area, columns=cols, show='headings', height=18, selectmode='browse')
        for c, t, w in zip(cols, ('When', 'Who', 'Device', 'Record', 'Action', 'Changes'), (150, 140, 110, 170, 80, 360)):
            self.t.heading(c, text=t, anchor='w')
            self.t.column(c, width=px(w), minwidth=px(min(w, 140)), anchor='w')
        self.scroll = ModernScrollbar(area, self.t.yview, width=12, track_color=CARD)
        self.t.configure(yscrollcommand=self.scroll.set)
        self.scroll.pack(side='right', fill='y'); self.t.pack(side='left', fill='both', expand=True)
        side_scroll(self.t, area)
        self.t.bind('<Configure>', lambda e: self.t.show_side_scroll(e.width < px(750)), add='+')
        self.t.bind('<Double-1>', self.show)
        self.rows = {}; self.bind('<Escape>', lambda e: self.destroy()); self.refresh()
        self.minsize(*px_size(self, 480, 360)); self.update_idletasks()
        width, height = child_size(a, self.winfo_reqwidth() / UI_SCALE, self.winfo_reqheight() / UI_SCALE)
        a.center_window(self, parent=a, width=width, height=height); a.finish_child_window(self)
    def refresh(self):
        like = '%' + self.q.get().strip().lower() + '%'
        rows = self.a.db.q("SELECT * FROM change_log WHERE lower(item_key||' '||user_name||' '||COALESCE(device,'')) LIKE ? ORDER BY change_id DESC LIMIT 1000", (like,))
        self.t.delete(*self.t.get_children()); self.rows = {}
        names = {'records': L('record.record_number'), 'details': L('tab.details'), 'tasks': 'Task', 'organizations': L('tab.organization'), 'contacts': L('tab.contact'), 'subcategories': L('record.subcategory')}
        for r in rows:
            try: details = json.loads(r['details'] or '{}')
            except ValueError: details = {}
            summary = '; '.join(f'{k}: {v[0] if v[0] not in (None,"") else "(blank)"} -> {v[1] if v[1] not in (None,"") else "(blank)"}' if isinstance(v, list) else f'{k}: {v}' for k, v in details.items())
            self.rows[str(r['change_id'])] = (r, details)
            self.t.insert('', 'end', iid=str(r['change_id']), values=(display_task_time(r['changed_at']), r['user_name'], r['device'] or '', f"{names.get(r['item_type'],r['item_type'])} {r['item_key']}", r['action'], summary[:300]))
    def show(self, event=None):
        sel = self.t.selection()
        if not sel: return
        r, details = self.rows[sel[0]]
        lines = [f"{display_task_time(r['changed_at'])} - {r['user_name']}" + (f" ({r['device']})" if r['device'] else ''), f"{r['item_type']} {r['item_key']}: {r['action']}", '']
        def side(value):
            # a long text is shortened, so before and after are both seen
            text = '(blank)' if value in (None, '') else str(value)
            return text if len(text) <= 1500 else f'{text[:1500]} ... ({len(text):,} characters)'
        for k, v in details.items():
            lines.append(f'{k}:\n   before: {side(v[0])}\n   after:  {side(v[1])}' if isinstance(v, list) else f'{k}: {v}')
        messagebox.showinfo('Change', ('\n'.join(lines))[:12000], parent=self)
class LicenseDialog(tk.Toplevel):
    # Commercial: Settings > License > Enter License Code (AK1-...), or load a license file. Renewals too.
    def __init__(self, a, note=''):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Enter License Code')
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(a); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        if note:
            tk.Label(body, text=note, bg=CARD, fg=TEXT, font=a.field_font, justify='left', wraplength=px(560)).pack(anchor='w', pady=(0, px(10)))
        tk.Label(body, text='Paste the license code from Alabaster & Thread Software (it starts with AK1-).', bg=CARD, fg=TEXT, font=a.field_font, justify='left').pack(anchor='w')
        self.text = tk.Text(body, width=58, height=5, wrap='char', font=(CODE_FONT, 11), bg=INPUT_BG, fg=INPUT_FG, insertbackground=INPUT_FG, relief='flat', padx=px(8), pady=px(6))
        self.text.pack(fill='x', pady=(px(10), px(4)))
        if a.clock_note():
            tk.Label(body, text=a.clock_note(), bg=CARD, fg=TITLE_FG, font=a.input_font, justify='left', wraplength=px(560)).pack(anchor='w', pady=(px(4), 0))
        self.text.focus_set()
        bar = tk.Frame(body, bg=CARD); bar.pack(fill='x', pady=(px(12), 0))
        ttk.Button(bar, text='OK', style='Action.TButton', command=self.ok).pack(side='left', padx=(0, px(8)))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Load License File Instead', style='Small.TButton', command=self.from_file).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        open_scroll_window(a, self, parent=a); a.finish_child_window(self); self.grab_set()
    def ok(self):
        pasted = self.text.get('1.0', 'end').strip()
        if not pasted: return messagebox.showinfo('License', 'Paste the license code first.', parent=self)
        code = network.extract_code(pasted)  # just the code, even if words around it were copied
        reset = self.a.reset_license_date(network.license_from_code(code, date.today()))
        info = network.license_from_code(code, self.a.license_today())
        if info.status in ('missing', 'invalid'):
            return messagebox.showerror('License', info.message, parent=self)
        data = (json.dumps({'license_code': code}, indent=2) + '\n').encode('utf-8')
        if self.a.install_license(info, lambda tmp: tmp.write_bytes(data), self, reset): self.destroy()
    def from_file(self):
        source = filedialog.askopenfilename(parent=self, title='Load License File', filetypes=[('Ariadne Key License', '*.json'), ('All files', '*.*')])
        if not source: return
        reset = self.a.reset_license_date(network.read_license(source, date.today()))
        info = network.read_license(source, self.a.license_today())
        if info.status in ('missing', 'invalid'):
            return messagebox.showerror('License', info.message, parent=self)
        if self.a.install_license(info, lambda tmp: shutil.copyfile(source, tmp), self, reset): self.destroy()
class TermsWindow(tk.Toplevel):
    # The license terms: TERMS_NOTICE, then the edition's license. ask(): first start, I Accept (enabled once
    # the box is ticked) / Decline; closing the window is Decline. view(): Settings > View License Terms, Close.
    def __init__(self, a, accept):
        super().__init__(a); self.withdraw(); self.accepted = False
        # the program's colors, not plain white
        # the Home page's background (as around the Ariadne Key title); the license text box in the
        # card color
        self.title(f'{APP_NAME} - License Terms'); self.configure(bg=PAGE)
        heading = f'Please read the {APP_NAME} license terms ({EDITION} Edition).' if accept else f'{APP_NAME} license terms ({EDITION} Edition)'
        # opens wide enough for the whole heading ; on a narrow screen it wraps instead
        sw, sh = screen_w(a), screen_h(a)
        w = min(sw - 40, max(px(780), a.heading_font.measure(heading) + px(90))); h = min(sh - 80, px(660))
        if accept: self.geometry(f'{w}x{h}+{screen_x(a) + (sw - w) // 2}+{screen_y(a) + (sh - h) // 2}')
        else:
            watch_size(self, MONITOR[1] if MONITOR else None); a.follow_monitor(self)
            a.center_window(self, parent=a, width=w, height=h)
        self.minsize(min(w, px(480)), min(h, px(360)))
        body = tk.Frame(self, bg=PAGE, padx=px(18), pady=px(14))
        body.pack(fill='both', expand=True, padx=px(10), pady=px(10))
        tk.Label(body, text=heading, bg=PAGE, fg=TITLE_FG, font=a.heading_font, anchor='w', justify='left', wraplength=w - px(70)).pack(fill='x', pady=(0, px(8)))
        tk.Label(body, text=TERMS_NOTICE, bg=PAGE, fg=TEXT, font=a.input_font, anchor='w', justify='left',
            wraplength=w - px(80), padx=px(12), pady=px(10), highlightthickness=1, highlightbackground=SALMON).pack(fill='x', pady=(0, px(10)))
        bar = tk.Frame(body, bg=PAGE); bar.pack(side='bottom', fill='x', pady=(px(12), 0))
        box = tk.Frame(body, bg=CARD, highlightthickness=1, highlightbackground=EDGE)
        box.pack(fill='both', expand=True)
        # the program's own scroll bar (Windows draws tk.Scrollbar gray whatever its colors)
        text = tk.Text(box, wrap='word', bg=CARD, fg=TEXT, font=a.input_font, relief='flat', padx=px(12), pady=px(10),
            cursor='arrow', highlightthickness=0, selectbackground=BLUE)
        scroll = ModernScrollbar(box, text.yview, track_color=CARD); scroll.pack(side='right', fill='y')
        text.configure(yscrollcommand=scroll.set)
        text.card_text = False; text.pack(side='left', fill='both', expand=True)
        text.tag_configure('heading', font=(INPUT_FONT, 13, 'bold'), foreground=TITLE_FG)
        text.tag_configure('quote', lmargin1=px(24), lmargin2=px(24))
        for line, tag in license_lines(license_text()): text.insert('end', line + '\n', tag)
        text.configure(state='disabled')
        button = lambda text_, command, **k: tk.Button(bar, text=text_, command=command, bg=ACTION, fg='#102030', activebackground='#b7ddff',
            activeforeground='#102030', disabledforeground='#5a7c99', relief='flat', bd=0, padx=px(16), pady=px(6), font=(INPUT_FONT, 12, 'bold'), cursor='hand2', **k)
        if accept:
            self.agree = tk.BooleanVar(value=False)
            tk.Checkbutton(bar, text='I have read and accept the license terms', variable=self.agree, bg=PAGE, fg=TEXT, selectcolor=PAGE,
                activebackground=PAGE, activeforeground=TEXT, font=a.input_font, command=self.ticked, anchor='w').pack(side='left')
            button('Decline', self.decline).pack(side='right', padx=(px(10), 0))
            self.accept_button = button('I Accept', self.accept, state='disabled')
            self.accept_button.pack(side='right')
            self.protocol('WM_DELETE_WINDOW', self.decline)
        else:
            button('Close', self.destroy).pack(side='right')
            self.bind('<Escape>', lambda e: self.destroy())
        self.deiconify(); self.lift(); self.focus_force()
        try:  # dark title bar in the dark theme, as the other windows
            a.apply_titlebar(self); self.after(40, lambda: a.safe_dark_titlebar(self))
        except Exception: pass
    def ticked(self): self.accept_button.configure(state='normal' if self.agree.get() else 'disabled')
    def accept(self):
        if self.agree.get(): self.accepted = True; self.destroy()
    def decline(self): self.accepted = False; self.destroy()
    @classmethod
    def ask(cls, a):
        window = cls(a, True)
        try:
            window.attributes('-topmost', True)
            window.after(500, lambda: window.attributes('-topmost', False))
        except tk.TclError: pass
        window.grab_set(); a.wait_window(window); return window.accepted
    @classmethod
    def view(cls, a):
        window = cls(a, False); window.transient(a); return window
def license_lines(text):
    # The license file's Markdown shown as plain lines: "# " / "## " headings bold, "> " quotes indented, ** and ***
    # marks removed, [words](#anchor) links shown as their words. The text itself (and its fingerprint) is unchanged.
    for line in text.split('\n'):
        tag = ''
        if line.startswith('#'): line = line.lstrip('#').strip(); tag = 'heading'
        elif line.startswith('> '): line = line[2:]; tag = 'quote'
        line = re.sub(r'\[([^\]]+)\]\(#[^)]*\)', r'\1', line).replace('***', '').replace('**', '')
        yield line, tag
class TemplateWindow(tk.Toplevel):
    # Pick a display-name template: on first start (Continue; closing = Animal Testing) or from Edit Page >
    # Load Template (Load / Cancel). ask() returns the template key or None.
    def __init__(self, a, first, parent=None):
        super().__init__(parent or a); self.withdraw(); self.choice = None; self.first = first
        self.title(f'{APP_NAME} - ' + ('Choose a Template' if first else 'Load Template'))
        # on first start (after the license terms) the Home page's background; Load Template keeps the
        # card color
        bg = PAGE if first else CARD
        self.configure(bg=bg)
        body = tk.Frame(self, bg=bg, padx=px(24), pady=px(18)); body.pack(fill='both', expand=True)
        tk.Label(body, text='Choose a Template' if first else 'Load a template', bg=bg, fg=TITLE_FG, font=a.heading_font, anchor='w').pack(fill='x')
        tk.Label(body, text=('The template sets the names of the tabs, rows, columns, the number of visible rows, and the starting lists.'
                if first else 'Pick the template to load.'),
            bg=bg, fg=TEXT, font=a.input_font, anchor='w', justify='left', wraplength=px(560)).pack(fill='x', pady=(px(4), px(10)))
        self.var = tk.StringVar(value=(a.db.setup_template() if not first and hasattr(a, 'db') else '') or 'animal')
        for key, template in TEMPLATES.items():
            row = tk.Frame(body, bg=bg); row.pack(fill='x', pady=px(4))
            tk.Radiobutton(row, text=template['title'], variable=self.var, value=key, bg=bg, fg=TEXT, selectcolor=bg, activebackground=bg,
                activeforeground=TEXT, font=a.field_font, anchor='w').pack(fill='x')
            tk.Label(row, text=template['note'], bg=bg, fg=TEXT, font=a.input_font, anchor='w', justify='left', wraplength=px(540)).pack(fill='x', padx=(px(28), 0))
        # all names can be changed later
        tk.Label(body, text=('All display names and hidden rows can be changed later with the Edit Tabs and Edit Page buttons. '
                'Another template can be loaded with Edit Tabs > Load Template.'),
            bg=bg, fg=TEXT, font=(INPUT_FONT, zoom_size(a, 11), 'italic'), anchor='w', justify='left', wraplength=px(560)).pack(fill='x', pady=(px(12), 0))
        bar = tk.Frame(body, bg=bg); bar.pack(pady=(px(16), 0))
        ttk.Button(bar, text='Continue' if first else 'Load', style='Action.TButton', command=self.ok).pack(side='left', padx=px(8))
        if not first:
            ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.protocol('WM_DELETE_WINDOW', self.destroy); self.bind('<Escape>', lambda e: self.destroy())
        self.update_idletasks()
        if first:
            w, h = self.winfo_reqwidth(), self.winfo_reqheight()
            self.geometry(f'+{screen_x(a) + max(0, (screen_w(a) - w) // 2)}+{screen_y(a) + max(0, (screen_h(a) - h) // 2)}')
            self.deiconify(); self.lift(); self.focus_force()
            try:  # dark title bar in the dark theme
                a.apply_titlebar(self); self.after(40, lambda: a.safe_dark_titlebar(self))
            except Exception: pass
        else:
            self.transient(parent); a.center_window(self, parent=parent); a.finish_child_window(self)
    def ok(self): self.choice = self.var.get(); self.destroy()
    @classmethod
    def ask(cls, a, first, parent=None):
        window = cls(a, first, parent)
        if first:
            try:
                window.attributes('-topmost', True)
                window.after(500, lambda: window.attributes('-topmost', False))
            except tk.TclError: pass
        window.grab_set(); a.wait_window(window)
        return window.choice if window.choice in TEMPLATES else None
class DateTimeFormatDialog(tk.Toplevel):
    # Settings > Date / Time Format: one of the common date formats and 12- or 24-hour time. Changes only
    # how dates and times are shown and typed; saved dates stay as they are (stored as MM/DD/YYYY).
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Date / Time Format')
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(a); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        today = datetime.now().replace(hour=13, minute=30)
        self.date_choices = {f'{name}   ({day_text(today, name)})': name for name in DATE_FORMATS}
        self.time_choices = {f'{name}   ({example})': name for name, example in TIME_FORMATS.items()}
        pick = lambda choices, value: next(k for k, v in choices.items() if v == value)
        tk.Label(body, text='Date Format', bg=CARD, fg=TEXT, font=a.field_font).grid(row=0, column=0, sticky='e', padx=(0, px(10)), pady=px(6))
        self.date_var = tk.StringVar(value=pick(self.date_choices, DATE_STYLE['date']))
        box = ttk.Combobox(body, textvariable=self.date_var, values=list(self.date_choices), state='readonly', width=30, font=a.input_font)
        box.grid(row=0, column=1, sticky='w', pady=px(6))
        self.where = tk.Label(body, text='', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10), anchor='w')
        self.where.grid(row=1, column=1, sticky='w')
        box.bind('<<ComboboxSelected>>', lambda e: self.show_where()); self.show_where()
        tk.Label(body, text='Time Format', bg=CARD, fg=TEXT, font=a.field_font).grid(row=2, column=0, sticky='e', padx=(0, px(10)), pady=(px(14), px(6)))
        self.time_var = tk.StringVar(value=pick(self.time_choices, DATE_STYLE['time']))
        ttk.Combobox(body, textvariable=self.time_var, values=list(self.time_choices), state='readonly', width=30, font=a.input_font).grid(row=2, column=1, sticky='w', pady=(px(14), px(6)))
        tk.Label(body, text='Dates are shown, typed and printed on reports in this format. Saved dates are not changed.',
            bg=CARD, fg=TEXT, font=(INPUT_FONT, 10), anchor='w', justify='left', wraplength=px(420)).grid(row=3, column=0, columnspan=2, sticky='w', pady=(px(12), 0))
        bar = tk.Frame(body, bg=CARD); bar.grid(row=4, column=0, columnspan=2, pady=(px(16), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        open_scroll_window(a, self, parent=a); a.finish_child_window(self); self.grab_set()
    def show_where(self):
        self.where.configure(text='Used in: ' + DATE_FORMAT_NOTES.get(self.date_choices.get(self.date_var.get()), ''))
    def save(self):
        date_format = self.date_choices.get(self.date_var.get(), DATE_STYLE['date'])
        time_format = self.time_choices.get(self.time_var.get(), DATE_STYLE['time'])
        self.a.change_date_style(date_format, time_format); self.destroy()
class ServerOptionsDialog(tk.Toplevel):
    # Commercial: shutdown time (default Never; called closing time in the code), devices at once and the
    # port the network pages use.
    @staticmethod
    def times():
        # shown as 1:30 PM or 13:30 (Settings > Date / Time Format); stored as HH:MM
        return {clock_text(datetime(2000, 1, 1, h, m)): f'{h:02d}:{m:02d}' for h in range(24) for m in (0, 15, 30, 45)}
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Server Options')
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(a); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        tk.Label(body, text='Shutdown Time', bg=CARD, fg=TEXT, font=a.field_font).grid(row=0, column=0, sticky='e', padx=(0, px(10)), pady=px(6))
        self.closing = tk.StringVar(value=a.closing_label())
        ttk.Combobox(body, textvariable=self.closing, values=['Never'] + list(self.times()), state='readonly', width=12, font=a.input_font).grid(row=0, column=1, sticky='w', pady=px(6))
        tk.Label(body, text='The server turns itself off at this time each day.', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10)).grid(row=1, column=1, sticky='w')
        tk.Label(body, text='Devices', bg=CARD, fg=TEXT, font=a.field_font).grid(row=2, column=0, sticky='e', padx=(0, px(10)), pady=(px(14), px(6)))
        self.licensed = a.license_info().devices or 1
        self.devices = tk.StringVar(value=str(a.max_devices()))
        ttk.Spinbox(body, from_=1, to=self.licensed, textvariable=self.devices, width=6, font=a.input_font).grid(row=2, column=1, sticky='w', pady=(px(14), px(6)))
        tk.Label(body, text=f'Computers that can be logged in at the same time (tabs on one computer count once). Licensed: {self.licensed}.', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10)).grid(row=3, column=1, sticky='w')
        tk.Label(body, text='Port', bg=CARD, fg=TEXT, font=a.field_font).grid(row=4, column=0, sticky='e', padx=(0, px(10)), pady=(px(14), px(6)))
        self.port = tk.StringVar(value=str(a.server_port()))
        ttk.Combobox(body, textvariable=self.port, values=[str(p) for p in network.PORT_SUGGESTIONS], width=8, font=a.input_font).grid(row=4, column=1, sticky='w', pady=(px(14), px(6)))
        tk.Label(body, text=f'The spare port the network pages use (default {network.PORT}). Choose another only if {network.PORT} is used by another program.', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10)).grid(row=5, column=1, sticky='w')
        bar = tk.Frame(body, bg=CARD); bar.grid(row=6, column=0, columnspan=2, pady=(px(16), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        open_scroll_window(a, self, parent=a); a.finish_child_window(self); self.grab_set()
    def save(self):
        try: devices = int(self.devices.get())
        except ValueError: devices = 0
        if not 1 <= devices <= self.licensed:
            return messagebox.showerror('Server Options', f'Devices must be a number from 1 to {self.licensed} (the number in your license).', parent=self)
        text = self.port.get().strip()
        port = int(text) if text.isdecimal() else 0
        if not network.PORT_MIN <= port <= network.PORT_MAX:
            return messagebox.showerror('Server Options', f'Port must be a whole number from {network.PORT_MIN} to {network.PORT_MAX} ({network.PORT} is the usual choice).', parent=self)
        old_port = self.a.server_port()
        closing = self.closing.get()
        value = '' if closing == 'Never' else self.times().get(closing, '')
        self.a.set_app_setting('network_closing_time', value)
        self.a.set_app_setting('network_max_devices', str(devices))
        self.a.set_app_setting('network_port', str(port))
        self.a.schedule_closing()
        LOG.info('Server options: shutdown time %s, devices %s, port %s', self.a.closing_label(), devices, port)
        if port != old_port and self.a.network_server:
            # The running server keeps its port until it is turned off and on again.
            if messagebox.askyesno('Server Options', f'Server options saved.\n\nRestart the server now on port {port}? Users must log in again.', parent=self):
                self.destroy(); self.a.stop_server(); self.a.start_server(); return
            messagebox.showinfo('Server Options', f'The server keeps port {old_port} until it is turned off and on again.', parent=self)
        else: messagebox.showinfo('Server Options', 'Server options saved.', parent=self)
        self.a.update_server_status(); self.destroy()
class ChoiceDialog(tk.Toplevel):
    # A small themed window with one dropdown: OK returns the choice, Cancel / Escape None.
    @classmethod
    def ask(cls, a, parent, title, prompt, choices):
        win = cls(a, parent, title, prompt, choices); parent.wait_window(win); return win.result
    def __init__(self, a, parent, title, prompt, choices):
        super().__init__(parent); self.withdraw(); self.result = None; self.title(title)
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(parent); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        tk.Label(body, text=prompt, bg=CARD, fg=TEXT, font=a.field_font, anchor='w').pack(anchor='w')
        self.var = tk.StringVar(value=choices[0] if choices else '')
        self.box = ttk.Combobox(body, textvariable=self.var, values=list(choices), state='readonly', width=max(20, min(48, max((len(c) for c in choices), default=10) + 2)), font=a.input_font)
        self.box.pack(anchor='w', pady=(px(8), 0))
        bar = tk.Frame(body, bg=CARD); bar.pack(pady=(px(16), 0))
        ttk.Button(bar, text='OK', style='Action.TButton', command=self.ok).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Return>', lambda e: self.ok()); self.bind('<Escape>', lambda e: self.destroy())
        self.update_idletasks(); open_scroll_window(a, self, parent=parent); a.finish_child_window(self)
        self.grab_set(); self.box.focus_set()
    def ok(self):
        self.result = self.var.get() or None; self.destroy()
class NameDialog(tk.Toplevel):
    # A small themed window for one name: OK returns it, Cancel / Escape None.
    @classmethod
    def ask(cls, a, parent, title, prompt):
        win = cls(a, parent, title, prompt); parent.wait_window(win); return win.result
    def __init__(self, a, parent, title, prompt):
        super().__init__(parent); self.withdraw(); self.result = None; self.title(title)
        self.configure(bg=CARD); self.transient(parent); self.resizable(True, True)
        body = scroll_body(self, px(22), px(18))
        tk.Label(body, text=prompt, bg=CARD, fg=TEXT, font=a.field_font, anchor='w', justify='left', wraplength=px(480)).pack(anchor='w')
        self.var = tk.StringVar()
        self.entry = ttk.Entry(body, textvariable=self.var, width=40, font=a.input_font)
        self.entry.pack(fill='x', pady=(px(8), 0))
        bar = tk.Frame(body, bg=CARD); bar.pack(pady=(px(16), 0))
        ttk.Button(bar, text='OK', style='Action.TButton', command=self.ok).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Return>', lambda e: self.ok()); self.bind('<Escape>', lambda e: self.destroy())
        self.update_idletasks(); open_scroll_window(a, self, parent=parent); a.finish_child_window(self)
        self.grab_set(); self.entry.focus_set()
    def ok(self): self.result = ' '.join(self.var.get().split()) or None; self.destroy()
def pick_test_type(a, parent, have, prompt):
    # Add Test Type: one the record does not have yet, or None. "New Test Type..." (and a list with nothing left to choose)
    # opens Edit Lists at the Test Type list; the one added there is taken.
    TT = L('record.record_type'); new = f'New {TT}...'; same = lambda t: ' '.join(str(t).split()).casefold()
    taken = {same(t) for t in have}
    choices = [t for t in a.db.listed_record_types() if same(t) not in taken]
    picked = ChoiceDialog.ask(a, parent, f'Add {TT}', prompt, choices + [new]) if choices else new
    if picked != new: return picked
    before = {same(t) for t in a.db.listed_record_types()}
    parent.wait_window(ListEditorDialog(a, parent, start='record.record_type'))
    added = [t for t in a.db.listed_record_types() if same(t) not in before | taken]
    return ChoiceDialog.ask(a, parent, f'Add {TT}', prompt, added) if len(added) > 1 else added[0] if added else None
class PageSetupDialog(tk.Toplevel):
    # Settings > Page Setup: a Hide tick box for each button that can be hidden, grouped by tab (two
    # columns). Saved in the database; Show All ticks nothing (every button shown again). the list scrolls
    # and the window can be resized; Save / Show All / Cancel always stay at the bottom.
    COLUMN_BREAK = 6  # groups in the left column
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Page Setup')
        self.configure(bg=CARD); self.transient(a); self.resizable(True, True)
        body = tk.Frame(self, bg=CARD, padx=px(22), pady=px(16)); body.pack(fill='both', expand=True)
        bar = tk.Frame(body, bg=CARD); bar.pack(side='bottom', pady=(px(12), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Show All', style='Action.TButton', command=self.show_all).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        tk.Label(body, text='Page Setup', bg=CARD, fg=TITLE_FG, font=a.heading_font, anchor='w').pack(fill='x')
        intro = tk.Label(body, text='Tick Hide for the buttons this database does not use. Nothing is deleted: untick them, or click Show All, '
            'to bring them back. Save, Search, Close and the Settings buttons are always shown.', bg=CARD, fg=TEXT, font=(INPUT_FONT, 10),
            justify='left', anchor='w', wraplength=px(720))
        intro.pack(fill='x', pady=(px(4), px(8)))
        intro.bind('<Configure>', lambda e: intro.configure(wraplength=max(px(200), e.width - px(4))))
        # Plain Titles: no colored titles anywhere (Home title, tab headings, windows, notices, warnings)
        self.plain = tk.BooleanVar(value=PLAIN_TITLES)
        ttk.Checkbutton(body, variable=self.plain, text='Plain Titles: show titles, notices and warnings in the normal text color').pack(anchor='w', pady=(0, px(8)))
        area = ScrollArea(body); area.pack(fill='both', expand=True); self._scroll_areas = [area]
        self.vars = {}; columns = [tk.Frame(area.body, bg=CARD), tk.Frame(area.body, bg=CARD)]
        for c, frame in enumerate(columns):
            frame.grid(row=0, column=c, sticky='nw', padx=(0, px(34)) if c == 0 else (0, px(14)))
        rows = [0, 0]
        for g, (title, items) in enumerate(PAGE_BUTTON_GROUPS):
            c = 0 if g < self.COLUMN_BREAK else 1; frame = columns[c]
            tk.Label(frame, text=page_group_title(title), bg=CARD, fg=TEXT, font=(INPUT_FONT, 12, 'bold'), anchor='w').grid(row=rows[c], column=0, columnspan=2, sticky='w', pady=(px(8) if rows[c] else 0, px(2)))
            rows[c] += 1
            for key, label in items:
                var = tk.BooleanVar(value=key in HIDDEN_BUTTONS); self.vars[key] = var
                tk.Label(frame, text=page_button_label(label), bg=CARD, fg=TEXT, font=a.field_font, anchor='w').grid(row=rows[c], column=0, sticky='w', padx=(px(14), px(16)))
                ttk.Checkbutton(frame, variable=var, text='Hide').grid(row=rows[c], column=1, sticky='w', pady=px(1))
                rows[c] += 1
        self.bind('<Escape>', lambda e: self.destroy())
        # opens at about 80% of the main window's starting height (the list scrolls); 90%
        open_scroll_window(a, self, max_height=round(default_app_height(a) * 0.9))
        a.finish_child_window(self); self.grab_set()
    def show_all(self):
        for var in self.vars.values(): var.set(False)
    def save(self):
        global HIDDEN_BUTTONS
        wanted = {k for k, v in self.vars.items() if v.get()}; before = HIDDEN_BUTTONS
        plain = bool(self.plain.get()); plain_before = PLAIN_TITLES
        try:
            HIDDEN_BUTTONS = self.a.db.save_hidden_buttons(wanted)
            if plain != plain_before: self.a.db.save_plain_titles(plain)
        except sqlite3.Error as e:
            LOG.exception('Saving Page Setup failed')
            return messagebox.showerror('Page Setup', f'Page Setup could not be saved:\n{e}', parent=self)
        if HIDDEN_BUTTONS != before:
            names = {k: page_button_label(label) for _, items in PAGE_BUTTON_GROUPS for k, label in items}
            group = {k: page_group_title(title) for title, items in PAGE_BUTTON_GROUPS for k, _ in items}
            show = lambda keys: ', '.join(f'{group[k]}: {names[k]}' for k in sorted(keys, key=list(names).index)) or 'none'
            log_change(self.a.db, HOST_USER, None, 'setting', 'page setup', 'edit', {'Hidden buttons': [show(before), show(HIDDEN_BUTTONS)]})
            LOG.info('Page Setup: %s button(s) hidden', len(HIDDEN_BUTTONS))
        if plain != plain_before:
            log_change(self.a.db, HOST_USER, None, 'setting', 'page setup', 'edit', {'Plain Titles': ['Yes' if plain_before else 'No', 'Yes' if plain else 'No']})
            LOG.info('Page Setup: Plain Titles %s', 'on' if plain else 'off')
        apply_page_buttons(); self.destroy()
        if plain != plain_before:  # every open page and window in the new title color
            set_plain_titles(plain); self.a.apply_theme(self.a.theme_mode, persist=False)
class BackupOptionsDialog(tk.Toplevel):
    # Settings > Database Backups > Backup Options: how often automatic backups are made and how many are kept.
    def __init__(self, a):
        super().__init__(a); self.withdraw(); self.a = a; self.title('Backup Options')
        # resizable; the content scrolls when smaller
        self.configure(bg=CARD); self.transient(a); self.resizable(True, True)
        interval, kept = backup_settings(a.db.c)
        body = scroll_body(self, px(22), px(18))
        note = lambda r, text: tk.Label(body, text=text, bg=CARD, fg=TEXT, font=(INPUT_FONT, 10), justify='left', anchor='w', wraplength=px(430)).grid(row=r, column=1, sticky='w')
        tk.Label(body, text='Automatic Backup', bg=CARD, fg=TEXT, font=a.field_font).grid(row=0, column=0, sticky='e', padx=(0, px(10)), pady=px(6))
        self.labels = {v[0]: k for k, v in BACKUP_INTERVALS.items()}
        self.interval = tk.StringVar(value=BACKUP_INTERVALS[interval][0])
        # only slightly wider than the longest choice, "Every 12 hours"
        ttk.Combobox(body, textvariable=self.interval, values=list(self.labels), state='readonly', width=max(len(x) for x in self.labels) + 1, font=a.input_font).grid(row=0, column=1, sticky='w', pady=px(6))
        note(1, 'Backup is created when Ariadne Key is first opened each day or at set time intervals when the program is run '
            'continuously. A new backup will not be created if no database changes were made. Never: no automatic backups.')
        tk.Label(body, text='Backups Reserved', bg=CARD, fg=TEXT, font=a.field_font).grid(row=2, column=0, sticky='e', padx=(0, px(10)), pady=(px(14), px(6)))
        self.kept = tk.StringVar(value=str(kept))
        # as wide as "100"; typing allows only whole numbers up to 100
        allowed = self.register(lambda text: text == '' or (text.isdecimal() and len(text) <= 3 and int(text) <= BACKUPS_KEPT_MAX))
        ttk.Spinbox(body, from_=1, to=BACKUPS_KEPT_MAX, textvariable=self.kept, width=len(str(BACKUPS_KEPT_MAX)) + 1, font=a.input_font,
            validate='key', validatecommand=(allowed, '%P')).grid(row=2, column=1, sticky='w', pady=(px(14), px(6)))
        portable = Path(a.db.path).resolve().parent.name
        note(3, f'Backups saved to {portable}\\{BACKUP_DIR_NAME} folder.')
        files = backup_files(a.db.path)
        last = f'Last backup: {date_time_text(backup_time(files[-1]))}' if files else 'No backup yet.'
        # Create Backup beside the last backup
        line = tk.Frame(body, bg=CARD); line.grid(row=4, column=1, sticky='w', pady=(px(12), 0))
        self.last = tk.Label(line, text=last, bg=CARD, fg=TEXT, font=a.field_font, anchor='w')
        self.last.pack(side='left')
        ttk.Button(line, text='Create Backup', style='Action.TButton', command=self.create_backup).pack(side='left', padx=(px(14), 0))
        if a.backup_problem:
            tk.Label(body, text=a.backup_problem, bg=CARD, fg=TITLE_FG, font=(INPUT_FONT, 10), justify='left', anchor='w', wraplength=px(430)).grid(row=5, column=1, sticky='w')
        bar = tk.Frame(body, bg=CARD); bar.grid(row=6, column=0, columnspan=2, pady=(px(16), 0))
        ttk.Button(bar, text='Save', style='Action.TButton', command=self.save).pack(side='left', padx=px(8))
        ttk.Button(bar, text='Cancel', style='Action.TButton', command=self.destroy).pack(side='left', padx=px(8))
        self.bind('<Escape>', lambda e: self.destroy()); self.update_idletasks()
        open_scroll_window(a, self, parent=a); a.finish_child_window(self); self.grab_set()
    def create_backup(self):
        if self.a.backup_now(parent=self):
            files = backup_files(self.a.db.path)
            if files: self.last.configure(text=f'Last backup: {date_time_text(backup_time(files[-1]))}')
    def save(self):
        text = self.kept.get().strip()
        kept = int(text) if text.isdecimal() else 0
        if not 1 <= kept <= BACKUPS_KEPT_MAX:
            return messagebox.showerror('Backup Options', f'Backups Reserved must be a whole number from 1 to {BACKUPS_KEPT_MAX}.', parent=self)
        interval = self.labels.get(self.interval.get(), BACKUP_INTERVAL_DEFAULT)
        extra = len(backup_files(self.a.db.path)) - kept
        if extra > 0 and not messagebox.askyesno('Backup Options', f'{extra} older backup{"s" if extra != 1 else ""} will be removed now, '
            f'keeping the {kept} newest. Continue?', default='no', parent=self):
            return
        try:
            with self.a.db.c:  # both settings in one save (Noncommercial has no network settings helpers)
                for key, value in (('backup_interval', interval), ('backups_kept', str(kept))):
                    self.a.db.c.execute('INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES(?,?)', (key, value))
        except sqlite3.Error as e:
            LOG.exception('Backup options could not be saved')
            return messagebox.showerror('Backup Options', f'The backup options could not be saved: {e}', parent=self)
        if extra > 0:
            with BACKUP_LOCK: prune_backups(self.a.db.path, kept)
        LOG.info('Backup options: %s, %s reserved', BACKUP_INTERVALS[interval][0], kept)
        self.a.refresh_backup_status()
        messagebox.showinfo('Backup Options', 'Backup options saved.', parent=self)
        self.destroy()
class WindowsTray:
    # Tray icon through the Windows API (ctypes), no extra library. Runs on its own thread with a hidden
    # window; it never touches Tk: clicks go through a queue. Left click restores, right click opens a menu.
    CALLBACK = 0x0400 + 20  # WM_USER+20: mouse activity on the icon
    CMD_RESTORE = 1; CMD_EXIT = 2
    _wndproc = None; _class_name = 'AlabasterAndThreadAriadneKeyTray'; _windows = {}
    def __init__(self, icon_path, tooltip, events):
        self.icon_path = str(icon_path); self.tooltip = tooltip[:127]; self.events = events; self.hwnd = None
        self.hicon = None
        self.ready = threading.Event(); self.error = None; self.thread = None
    @classmethod
    def api(cls):
        if hasattr(cls, 'user32'): return
        from ctypes import wintypes
        user32 = ctypes.WinDLL('user32', use_last_error=True)
        shell32 = ctypes.WinDLL('shell32', use_last_error=True)
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        LRESULT = ctypes.c_ssize_t
        cls.WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
        class WNDCLASSW(ctypes.Structure):
            _fields_ = [('style', wintypes.UINT), ('lpfnWndProc', cls.WNDPROC), ('cbClsExtra', ctypes.c_int), ('cbWndExtra', ctypes.c_int), ('hInstance', wintypes.HINSTANCE), ('hIcon', wintypes.HICON), ('hCursor', wintypes.HANDLE), ('hbrBackground', wintypes.HBRUSH), ('lpszMenuName', wintypes.LPCWSTR), ('lpszClassName', wintypes.LPCWSTR)]
        class GUID(ctypes.Structure):
            _fields_ = [('Data1', wintypes.DWORD), ('Data2', wintypes.WORD), ('Data3', wintypes.WORD), ('Data4', ctypes.c_ubyte * 8)]
        class NOTIFYICONDATAW(ctypes.Structure):
            _fields_ = [('cbSize', wintypes.DWORD), ('hWnd', wintypes.HWND), ('uID', wintypes.UINT), ('uFlags', wintypes.UINT), ('uCallbackMessage', wintypes.UINT), ('hIcon', wintypes.HICON), ('szTip', wintypes.WCHAR * 128), ('dwState', wintypes.DWORD), ('dwStateMask', wintypes.DWORD), ('szInfo', wintypes.WCHAR * 256), ('uVersion', wintypes.UINT), ('szInfoTitle', wintypes.WCHAR * 64), ('dwInfoFlags', wintypes.DWORD), ('guidItem', GUID), ('hBalloonIcon', wintypes.HICON)]
        cls.WNDCLASSW = WNDCLASSW; cls.NOTIFYICONDATAW = NOTIFYICONDATAW
        sig = [(user32.DefWindowProcW, LRESULT, [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]), (user32.RegisterClassW, wintypes.ATOM, [ctypes.POINTER(WNDCLASSW)]), (user32.CreateWindowExW, wintypes.HWND, [wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID]), (user32.DestroyWindow, wintypes.BOOL, [wintypes.HWND]), (user32.GetMessageW, wintypes.BOOL, [ctypes.POINTER(wintypes.MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]), (user32.TranslateMessage, wintypes.BOOL, [ctypes.POINTER(wintypes.MSG)]), (user32.DispatchMessageW, LRESULT, [ctypes.POINTER(wintypes.MSG)]), (user32.PostMessageW, wintypes.BOOL, [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]), (user32.PostQuitMessage, None, [ctypes.c_int]), (user32.RegisterWindowMessageW, wintypes.UINT, [wintypes.LPCWSTR]), (user32.LoadImageW, wintypes.HANDLE, [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]), (user32.LoadIconW, wintypes.HICON, [wintypes.HINSTANCE, wintypes.LPVOID]), (user32.DestroyIcon, wintypes.BOOL, [wintypes.HICON]), (user32.GetSystemMetrics, ctypes.c_int, [ctypes.c_int]), (user32.CreatePopupMenu, wintypes.HMENU, []), (user32.AppendMenuW, wintypes.BOOL, [wintypes.HMENU, wintypes.UINT, ctypes.c_size_t, wintypes.LPCWSTR]), (user32.SetMenuDefaultItem, wintypes.BOOL, [wintypes.HMENU, wintypes.UINT, wintypes.UINT]), (user32.TrackPopupMenu, wintypes.BOOL, [wintypes.HMENU, wintypes.UINT, ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.HWND, wintypes.LPVOID]), (user32.DestroyMenu, wintypes.BOOL, [wintypes.HMENU]), (user32.GetCursorPos, wintypes.BOOL, [ctypes.POINTER(wintypes.POINT)]), (user32.SetForegroundWindow, wintypes.BOOL, [wintypes.HWND]), (shell32.Shell_NotifyIconW, wintypes.BOOL, [wintypes.DWORD, ctypes.POINTER(NOTIFYICONDATAW)]), (kernel32.GetModuleHandleW, wintypes.HMODULE, [wintypes.LPCWSTR])]
        for fn, res, args in sig: fn.restype = res; fn.argtypes = args
        cls.user32, cls.shell32, cls.kernel32, cls.wintypes = user32, shell32, kernel32, wintypes
        if cls._wndproc is None:
            # One window procedure, kept referenced so Windows never calls freed code.
            def wndproc(hwnd, msg, wparam, lparam):
                tray = cls._windows.get(hwnd)
                if tray is not None:
                    try:
                        handled = tray.on_message(msg, wparam, lparam)
                        if handled is not None: return handled
                    except Exception: LOG.exception('System tray message failed')
                return user32.DefWindowProcW(hwnd, msg, wparam, lparam)
            cls._wndproc = cls.WNDPROC(wndproc)
            wc = WNDCLASSW(); wc.lpfnWndProc = cls._wndproc; wc.hInstance = kernel32.GetModuleHandleW(None)
            wc.lpszClassName = cls._class_name
            if not user32.RegisterClassW(ctypes.byref(wc)) and ctypes.get_last_error() != 1410:
                raise OSError(f'Could not register the system tray window (Windows error {ctypes.get_last_error()}).')
    def start(self, timeout=5):
        if os.name != 'nt': raise OSError('The system tray is only available on Windows.')
        type(self).api()
        self.thread = threading.Thread(target=self.run, name='SystemTray', daemon=True); self.thread.start()
        if not self.ready.wait(timeout):
            self.error = self.error or 'The system tray icon did not start in time.'
        if self.error: self.stop(); raise OSError(self.error)
    def notify_data(self):
        data = self.NOTIFYICONDATAW(); data.cbSize = ctypes.sizeof(self.NOTIFYICONDATAW)
        data.hWnd = self.hwnd; data.uID = 1
        # NIF_MESSAGE | NIF_ICON | NIF_TIP
        data.uFlags = 0x1 | 0x2 | 0x4; data.uCallbackMessage = self.CALLBACK; data.hIcon = self.hicon
        data.szTip = self.tooltip
        return data
    # NIM_ADD
    def add_icon(self):
        return bool(self.shell32.Shell_NotifyIconW(0, ctypes.byref(self.notify_data())))
    def load_icon(self):
        # SM_CXSMICON: tray icon size
        u = self.user32; size = u.GetSystemMetrics(49) or 16
        hicon = u.LoadImageW(None, self.icon_path, 1, size, size, 0x10)  # IMAGE_ICON, LR_LOADFROMFILE
        if hicon: return hicon, True
        LOG.warning('Tray icon file could not be loaded (%s); using the standard Windows icon', self.icon_path)
        return u.LoadIconW(None, ctypes.c_void_p(32512)), False  # IDI_APPLICATION
    def run(self):
        u = self.user32; own_icon = False
        try:
            self.taskbar_created = u.RegisterWindowMessageW('TaskbarCreated')
            self.hwnd = u.CreateWindowExW(0, self._class_name, 'Ariadne Key Tray', 0, 0, 0, 0, 0, None, None, self.kernel32.GetModuleHandleW(None), None)
            if not self.hwnd:
                raise OSError(f'Could not create the system tray window (Windows error {ctypes.get_last_error()}).')
            self._windows[self.hwnd] = self
            self.hicon, own_icon = self.load_icon()
            if not self.add_icon():
                raise OSError(f'Windows did not accept the system tray icon (Windows error {ctypes.get_last_error()}).')
        except Exception as e:
            self.error = str(e); LOG.exception('System tray icon could not start')
            if self.hwnd: self._windows.pop(self.hwnd, None); u.DestroyWindow(self.hwnd); self.hwnd = None
            if own_icon and self.hicon: u.DestroyIcon(self.hicon)
            self.ready.set(); return
        self.ready.set(); msg = self.wintypes.MSG()
        while u.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            u.TranslateMessage(ctypes.byref(msg)); u.DispatchMessageW(ctypes.byref(msg))
        self._windows.pop(self.hwnd, None)
        if own_icon and self.hicon: u.DestroyIcon(self.hicon)
        self.hicon = None; self.hwnd = None
    def on_message(self, msg, wparam, lparam):
        if msg == self.CALLBACK:
            event = lparam & 0xFFFF
            if event in (0x0202, 0x0203): self.events.put('restore')  # WM_LBUTTONUP, WM_LBUTTONDBLCLK
            elif event in (0x0205, 0x007B): self.show_menu()  # WM_RBUTTONUP, WM_CONTEXTMENU
            return 0
        if msg == self.taskbar_created: self.add_icon(); return 0  # Explorer restarted: add the icon again
        if msg == 0x0010:  # WM_CLOSE, posted by stop()
            self.shell32.Shell_NotifyIconW(2, ctypes.byref(self.notify_data()))  # NIM_DELETE
            self.user32.DestroyWindow(self.hwnd); return 0
        if msg == 0x0002: self.user32.PostQuitMessage(0); return 0  # WM_DESTROY
        return None
    def show_menu(self):
        u = self.user32; menu = u.CreatePopupMenu(); cmd = 0
        if not menu: return
        try:
            # MF_STRING, MF_SEPARATOR
            u.AppendMenuW(menu, 0, self.CMD_RESTORE, 'Restore'); u.AppendMenuW(menu, 0x800, 0, None)
            u.AppendMenuW(menu, 0, self.CMD_EXIT, 'Exit')
            u.SetMenuDefaultItem(menu, self.CMD_RESTORE, 0)
            pt = self.wintypes.POINT(); u.GetCursorPos(ctypes.byref(pt))
            # The menu must belong to the foreground window, or it will not close on an outside click.
            u.SetForegroundWindow(self.hwnd)
            # TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY
            cmd = u.TrackPopupMenu(menu, 0x0100 | 0x0002 | 0x0080, pt.x, pt.y, 0, self.hwnd, None)
            u.PostMessageW(self.hwnd, 0, 0, 0)  # WM_NULL, so the menu closes properly next time
        finally: u.DestroyMenu(menu)
        if cmd == self.CMD_RESTORE: self.events.put('restore')
        elif cmd == self.CMD_EXIT: self.events.put('exit')
    def stop(self):
        # Safe to call twice; the tray thread removes its own icon.
        if self.hwnd:
            try: self.user32.PostMessageW(self.hwnd, 0x0010, 0, 0)
            except Exception: LOG.exception('Could not close the system tray icon')
        if self.thread is not None and self.thread is not threading.current_thread(): self.thread.join(2)

# ---- Program file check ----
# The builder lists every program file with its SHA-256 (Ariadne_Key_Support). One scan, used by the
# background check after start (speaks only for missing/changed files); Check_Program_Files.bat does the same.
# No false alarms: contents not dates, listed files only, busy files retried then "could not be checked".
# Guards against damage and removed files, not a determined attacker.
PROGRAM_FOLDER_NAME = 'Ariadne_Key_Internal'
PROGRAM_FILES_LIST_NAME = 'Ariadne_Key_Program_Files.sha256.txt'
PROGRAM_FILES_NOT_LISTED = {'read_me_first.txt'}
PROGRAM_CHECK_SHOWN = 10
def program_files_list(app_dir=None):
    return Path(app_dir or APP_DIR) / SUPPORT_DIR_NAME / PROGRAM_FILES_LIST_NAME
def read_program_files_list(path):
    # Lines "<sha256>  <path>"; absolute or .. paths are refused, so the list stays inside the folder.
    rows = {}; bad = 0
    for line in Path(path).read_text(encoding='utf-8').splitlines():
        if not line.strip() or line.startswith('#'): continue
        m = re.fullmatch(r'([0-9a-fA-F]{64})  (\S.*?)\s*', line)
        rel = PureWindowsPath(m.group(2).replace('/', '\\')) if m else None
        if rel is None or rel.is_absolute() or rel.drive or rel.root or '..' in rel.parts or not rel.parts:
            bad += 1; continue
        rows[str(rel)] = m.group(1).lower()
    return rows, bad
def file_sha256(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''): h.update(chunk)
    return h.hexdigest()
# Hash every listed file; extra files in Ariadne_Key_Internal are reported separately.
def check_program_files(app_dir=None, retry_wait=0.5):
    app_dir = Path(app_dir or APP_DIR); listing = program_files_list(app_dir)
    result = {'app_dir': str(app_dir), 'list': str(listing), 'list_found': listing.is_file(), 'total': 0, 'missing': [], 'changed': [], 'unreadable': [], 'extra': [], 'bad_lines': 0, 'error': None}
    if not result['list_found']: return result
    try: rows, result['bad_lines'] = read_program_files_list(listing)
    except (OSError, UnicodeDecodeError) as e:
        result['error'] = f'The list of program files could not be read: {e}'; return result
    result['total'] = len(rows); listed = set()
    for rel, want in rows.items():
        path = app_dir.joinpath(*PureWindowsPath(rel).parts); listed.add(os.path.normcase(str(path)))
        if not path.is_file(): result['missing'].append(str(path)); continue
        got = None
        for attempt in (1, 2):
            try: got = file_sha256(path); break
            except OSError:
                if attempt == 1: time.sleep(retry_wait)
        if got is None: result['unreadable'].append(str(path))
        elif got != want: result['changed'].append(str(path))
    internal = app_dir / PROGRAM_FOLDER_NAME
    if internal.is_dir():
        for base, dirs, files in os.walk(internal):
            for name in files:
                path = Path(base) / name
                if os.path.normcase(str(path)) in listed or (path.parent == internal and name.casefold() in PROGRAM_FILES_NOT_LISTED):
                    continue
                result['extra'].append(str(path))
    return result
def build_bat_name(): return f"Build_Ariadne_Key_Portable_v{VERSION.replace('.','_')}.bat"
def program_files_repair_text():
    # shorter
    return ('How to repair:\n'
        '1. If your antivirus removed a file, restore it (Windows Security > Virus & threat protection > Protection history > Restore).\n'
        f'2. Otherwise close {APP_NAME} and put the program files back; your data is kept. Ready-made program: extract its zip again into this folder and choose Replace. '
        f'Built from source: run {build_bat_name()} again from the Setup folder.\n'
        'Do not delete the portable folder: it holds your data.')
def program_files_report(result, shown=PROGRAM_CHECK_SHOWN):
    # (problem, message, full text for Copy List); problem only for missing or changed files.
    def block(title, paths, limit):
        if not paths: return ''
        lines = paths if limit is None else paths[:limit]
        more = '' if limit is None or len(paths) <= limit else f'\n  ...and {len(paths)-limit} more (the full list is in {SUPPORT_DIR_NAME}\\{LOGFILE.name})'
        return f'\n\n{title} ({len(paths)}):\n' + '\n'.join('  ' + p for p in lines) + more
    if result.get('error'): return False, result['error'], result['error']
    if not result.get('list_found'):
        text = (f'The program files cannot be checked: the list of program files is missing:\n{result["list"]}\n\n'
            + (f'Extract the program zip of this version again into this folder, or run {build_bat_name()} again if you built it. Your data is kept.' if getattr(sys, 'frozen', False)
                else 'This copy runs from the source code; the list is made only by the builder.'))
        return False, text, text
    problem = bool(result['missing'] or result['changed'])
    if problem:
        head = (f'Some program files are missing or changed, so {APP_NAME} may not work correctly. '
            'Damage, an incomplete copy or an antivirus program can cause this.')
    else: head = f"All {result['total']} program files match this build."
    def body(limit):
        text = head + block('Missing', result['missing'], limit) + block('Changed', result['changed'], limit)
        if result['unreadable']:
            text += block('Could not be checked (in use; try again later)', result['unreadable'], limit)
        if result['extra']:
            text += block(f'Extra files in {PROGRAM_FOLDER_NAME} (not part of this build; they do not affect the program)', result['extra'], limit)
        if result['bad_lines']: text += f"\n\n{result['bad_lines']} line(s) of the list could not be read."
        if problem: text += '\n\n' + program_files_repair_text()
        return text
    return problem, body(shown), body(None)
def validate_app_resources():
    # Bundled icon for the window, taskbar and tray.
    required = ['Ariadne_Key_v1_0.ico']
    return [str(resource_path(name)) for name in required if not resource_path(name).is_file()]

class AppSettings:
    # Settings kept in the database (app_settings), the date / time format and the license terms acceptance.
    # Both editions need these: App takes them directly (Noncommercial) or through NetworkControls (Commercial).
    def choose_first_template(self):
        # new database: Animal Testing, Inventory Log or Match Field ID (closing the window keeps Animal Testing)
        key = TemplateWindow.ask(self, first=True) or 'animal'
        try:
            self.db.apply_template(key)
            LOG.info('Display-name template on first start: %s', TEMPLATES[key]['title'])
        except Exception: LOG.exception('Could not apply the %s template', key)
    def load_template(self, parent):
        # Edit Page > Load Template: replaces every display name, hidden rows and lists (asks first)
        key = TemplateWindow.ask(self, first=False, parent=parent)
        if not key: return False
        title = TEMPLATES[key]['title']
        if not messagebox.askyesno('Load Template', f'Load the {title} template?\n\nNames, lists, the {L("details.col5")} choices and the {L("tab.details")} layout are replaced; records are not changed.', parent=parent):
            return False
        try: note = self.db.apply_template(key)
        except (ValueError, sqlite3.Error) as e:
            LOG.exception('Loading the %s template failed', key)
            messagebox.showerror('Load Template', f'The template could not be loaded:\n{e}', parent=parent)
            return False
        LOG.info('Display-name template loaded: %s', title)
        self.apply_display_names(); self.apply_lists()
        for form in list(RecordForm.instances):
            try:
                if form.winfo_exists(): form.refresh_lists()
            except Exception: pass
        messagebox.showinfo('Load Template', f'The {title} template is loaded.' + (f'\n\n{note}' if note else ''), parent=self)
        return True
    def save_terms(self):
        try:
            self.set_app_setting('license_terms', terms_record())
            LOG.info('License terms accepted (%s Edition, %s)', EDITION, terms_fingerprint())
        except Exception: LOG.exception('Could not save the license terms acceptance')
    def app_setting(self, key, default=''):
        row = self.db.c.execute('SELECT setting_value FROM app_settings WHERE setting_key=?', (key,)).fetchone()
        return row[0] if row else default
    def set_app_setting(self, key, value):
        with self.db.c:
            self.db.c.execute('INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES(?,?)', (key, str(value)))
    def load_date_style(self):
        # Settings > Date / Time Format (app_settings date_format, time_format)
        try:
            set_date_style(self.app_setting('date_format', 'MM/DD/YYYY'), self.app_setting('time_format', '12-hour'))
        except Exception: LOG.exception('Could not read the date format')
        if network: network.day_text = day_text
    def change_date_style(self, date_format, time_format):
        old = DATE_STYLE['date']
        if (date_format, time_format) == (old, DATE_STYLE['time']): return
        self.set_app_setting('date_format', date_format); self.set_app_setting('time_format', time_format)
        set_date_style(date_format, time_format)
        LOG.info('Date format %s, time format %s', date_format, time_format)
        if network: network.day_text = day_text
        # Dates already typed in open forms and search boxes are rewritten in the new format.
        def convert(get, put):
            try:
                stored = read_date(get(), date_format=old)
                if stored: put(show_date(stored))
            except ValueError: pass
        for form in list(RecordForm.instances):
            try:
                if form.winfo_exists():
                    for k in ('completed_date', 'received_date'):
                        if k in form.v: convert(lambda: form.get(k), lambda x: form.set(k, x))
            except Exception: LOG.exception('Could not update the dates of an open form')
        page = self.pages.get('record_search')
        for var in (getattr(page, 'date_from', None), getattr(page, 'date_to', None)):
            if var is not None: convert(var.get, var.set)
        self.refresh_tasks(); self.refresh_deferred('records')
        for details in [self.details_page] + [w.details_page for w in list(self.details_windows) if w.winfo_exists()]:
            try:
                if details.n: details.refresh()
            except Exception: pass
        try:
            if self.network_server: self.update_server_status()
        except Exception: pass
class NetworkControls(AppSettings):
    # Commercial only: server, password, options, certificate. The Noncommercial App leaves this class out.
    network_server = None; _closing_job = None; closes_at = None; _changes_job = None; network_changes = None
    # ---- Live refresh ----
    # Each network save reports the record it changed; every 2 s the screens showing it refresh, keeping search,
    # selection and scroll. An open edit window gets a Reload bar instead, so typing is never lost.
    def poll_network_changes(self, again=True):
        self._changes_job = None; changes = []
        try:
            while self.network_changes is not None: changes.append(self.network_changes.get_nowait())
        except queue.Empty: pass
        if changes:
            try: self.apply_network_changes(changes)
            except Exception: LOG.exception('Screen refresh after network changes failed')
        if again and self.network_server: self._changes_job = self.after(2000, self.poll_network_changes)
    def all_windows(self, cls):
        found = []; todo = list(self.winfo_children())
        while todo:
            w = todo.pop()
            try:
                if isinstance(w, cls) and w.winfo_exists(): found.append(w)
                todo.extend(w.winfo_children())
            except tk.TclError: pass
        return found
    # Refresh the screens that show records changed from the network.
    def apply_network_changes(self, changes):
        kinds = {c[0] for c in changes}
        if kinds & {'tasks', 'records'}:
            home = self.pages['home']; y = home.canvas.yview()[0] if hasattr(home, 'canvas') else 0
            self.refresh_tasks()
            if y: self.after(60, lambda: home.canvas.yview_moveto(y))
        for kind, page in (('records', 'record_search'), ('organizations', 'organization_search'), ('contacts', 'contact_search')):
            if kind in kinds: self.pages[page].refresh_keep()
        if kinds & {'organizations', 'contacts'}:
            for form in [self.pages['record_entry'], self.record_edit] + [w.form for w in list(self.record_entry_windows) if w.winfo_exists()]:
                try: form.refresh_lists()
                except Exception: pass
        retry = []
        for change in changes:
            kind, key, old, who, when = change
            if kind in ('details', 'records'):
                for view in [self.details_page] + [w.details_page for w in list(self.details_windows) if w.winfo_exists()]:
                    if not view.n or view.n not in (key, old): continue
                    # a cell is being edited: try again in 2 s
                    if view.t.winfo_children():
                        retry.append(change); continue
                    if self.db.q('SELECT 1 FROM records WHERE record_number=?', (key,)):
                        view.refresh_keep(key)
            if kind == 'records':
                for form in [self.record_edit] + [w.form for w in list(self.record_entry_windows) if w.winfo_exists()]:
                    if getattr(form, 'edit', False) and form.key in (key, old):
                        form.network_changed(who, when, key)
            if kind in ('organizations', 'contacts'):
                for w in self.all_windows(EntityEdit):
                    if w.kind == kind and str(w.key) == key: w.network_changed(who, when)
            if kind == 'tasks':
                for w in self.all_windows(TaskDialog):
                    if w.task_id and str(w.task_id) == key: w.network_changed(who, when)
                for w in self.all_windows(TaskDetailWindow):
                    if str(w.row['task_id']) == key: w.network_changed(who, when)
        for change in retry: self.network_changes.put(change)
    # ---- Network server (Settings > Server) ----
    # ---- License ----
    def license_today(self):
        # Latest date seen is remembered, so setting the clock back does not extend a license.
        today = date.today()
        try: seen = datetime.strptime(self.app_setting('license_last_seen', ''), '%Y-%m-%d').date()
        except ValueError: seen = None
        if seen and seen > today: return seen
        if seen != today:
            try: self.set_app_setting('license_last_seen', today.isoformat())
            except Exception: LOG.exception('Could not save the license date')
        return today
    def license_info(self):
        info = network.read_license(LICENSE_DIR / network.LICENSE_FILE_NAME, self.license_today())
        self.note_newest_license(info)
        return info
    def license_clock_ahead(self):
        # The remembered date when it is ahead of this computer's clock (the clock was once set too far
        # ahead), else None. Licenses are checked against that date until a newer license resets it.
        try: seen = datetime.strptime(self.app_setting('license_last_seen', ''), '%Y-%m-%d').date()
        except ValueError: return None
        return seen if seen > date.today() else None
    def newest_license(self):
        # (issue day 'YYYY-MM-DD', [license IDs of that day]) of the newest license ever installed.
        day, _, ids = self.app_setting('license_newest', '').partition('|')
        return day, [x for x in ids.split(',') if x]
    def note_newest_license(self, info):
        # Remembered in the database, so deleting the license file and entering an old code resets nothing.
        if info.status in ('missing', 'invalid') or not info.issued: return
        day, ids = self.newest_license(); new = info.issued.isoformat()
        if new > day: value = f'{new}|{info.license_id}'
        elif new == day and info.license_id not in ids: value = f'{day}|{",".join(ids + [info.license_id])}'
        else: return
        try: self.set_app_setting('license_newest', value)
        except Exception: LOG.exception('Could not remember the newest license')
    def license_is_newer(self, info):
        # Issued after the newest license installed so far (or the same day with a different ID).
        if not info.issued: return False
        day, ids = self.newest_license()
        if not day: return True
        new = info.issued.isoformat()
        return new > day or (new == day and info.license_id not in ids)
    def reset_license_date(self, info):
        # info: a license checked against this computer's clock. A newer license resets the remembered date to
        # today, never earlier than the day that license was made. Returns True when it reset the date.
        ahead = self.license_clock_ahead()
        if not ahead or info.status in ('missing', 'invalid') or not self.license_is_newer(info): return False
        new = max(date.today(), info.issued)
        try: self.set_app_setting('license_last_seen', new.isoformat())
        except Exception:
            LOG.exception('Could not reset the license date'); return False
        LOG.warning('License date reset from %s to %s by a newer license (%s)', ahead, new, info.license_id)
        return True
    def clock_note(self):
        # Shown with the license messages while the remembered date is ahead of the clock.
        ahead = self.license_clock_ahead()
        if not ahead: return ''
        return (f"This computer's clock was once set to {day_text(ahead)}, so the license is checked against that date. "
            'If the clock is now right, ask Alabaster & Thread Software for a new license code (Settings > License).')
    def load_license(self): LicenseDialog(self)
    def install_license(self, info, write, parent, reset=False):
        # Saved as Ariadne_Key_Support\License\Ariadne_Key_License.json.
        target = LICENSE_DIR / network.LICENSE_FILE_NAME
        try:
            LICENSE_DIR.mkdir(parents=True, exist_ok=True); tmp = target.with_name(target.name + '.tmp')
            write(tmp); os.replace(tmp, target)
        except OSError as e:
            messagebox.showerror('License', f'The license could not be saved:\n{e}', parent=parent)
            return False
        LOG.info('License installed: %s, %s devices, valid until %s (ID %s)', info.licensee, info.devices, info.expires, info.license_id)
        self.note_newest_license(info)
        self.refresh_license_display()
        if self.network_server: self.network_server.tools.statement = rights_statement(info.licensee)
        note = f'\n\n{info.message}' if info.message else ''
        if reset:
            note += ("\n\nThis computer's clock had been set ahead earlier; the license date was reset to today.")
        messagebox.showinfo('License', f'License installed.\n\n{info.summary()}{note}', parent=parent)
        return True
    def refresh_license_display(self):
        info = self.license_info()
        # every license notice in salmon, or plain
        color = TITLE_FG
        statement = rights_statement(info.licensee if info.status not in ('missing', 'invalid') else None)
        message = ' '.join(x for x in (info.message, self.clock_note()) if x)
        try:
            home = self.pages['home']; home.license_banner.configure(text=message, fg=color)
            # re-fit the new text
            if hasattr(home, 'position_headline'):
                home.after_idle(home.position_headline)
            home.rights_label.configure(text=statement)
            self.settings.license_label.configure(text=info.summary() if info.payload else 'No license installed')
            self.settings.license_message.configure(text=message, fg=color)
            self.settings.rights_label.configure(text=statement)
        except (AttributeError, KeyError, tk.TclError): pass
        return info
    def license_tick(self):
        # Hourly, so banners stay current if the program stays open for days.
        try: self.refresh_license_display()
        except Exception: LOG.exception('License check failed')
        self.after(3600000, self.license_tick)
    def max_devices(self):
        # Server Options setting, never more than the license allows.
        licensed = self.license_info().devices
        try:
            wanted = int(self.app_setting('network_max_devices', str(licensed or network.DEFAULT_MAX_DEVICES)))
        except ValueError: wanted = licensed or network.DEFAULT_MAX_DEVICES
        return max(1, min(wanted, licensed or network.DEFAULT_MAX_DEVICES, network.MAX_DEVICES_LIMIT))
    def server_port(self):
        # Server Options > Port; the default (8443) when unset or not a valid spare port.
        try: port = int(self.app_setting('network_port', str(network.PORT)))
        except ValueError: return network.PORT
        return port if network.PORT_MIN <= port <= network.PORT_MAX else network.PORT
    def closing_time(self):
        value = self.app_setting('network_closing_time', '')
        try: return datetime.strptime(value, '%H:%M').time() if value else None
        except ValueError: return None
    def closing_label(self):
        t = self.closing_time(); return clock_text(t) if t else 'Never'
    def network_tools(self):
        # What the network module may use. Settings are read when needed (short read-only connections).
        path = self.db.path
        def setting(key, default=''):
            db = ReadOnlyDB(path)
            try:
                row = db.c.execute('SELECT setting_value FROM app_settings WHERE setting_key=?', (key,)).fetchone()
                return row[0] if row else default
            finally: db.close()
        # Checked at each login (server threads, so short read-only connections).
        license_path = LICENSE_DIR / network.LICENSE_FILE_NAME
        def license_day():
            # Read at each login, so a reset (or a server left on for days) applies at once.
            try: seen = datetime.strptime(setting('license_last_seen', ''), '%Y-%m-%d').date()
            except ValueError: seen = None
            return max(date.today(), seen) if seen else date.today()
        def devices():
            info = network.read_license(license_path, license_day())
            licensed = info.devices if info.allows_network else 0
            if not licensed: return 0
            try: wanted = int(setting('network_max_devices', str(licensed)))
            except ValueError: wanted = licensed
            return max(1, min(wanted, licensed, network.MAX_DEVICES_LIMIT))
        from types import SimpleNamespace
        return SimpleNamespace(open_db=lambda: ReadOnlyDB(path), record_noun=record_noun, a_record=a_record, plain_titles=lambda: setting('plain_titles') == '1', L=L, number_text=number_text, display_date=show_date, status_names={v: n for v, n in zip(STATUS_VALUES, STATUS)},
            task_is_overdue=task_is_overdue, task_responsible=task_responsible_text, task_time=display_task_time, create_report_docx=create_report_docx,
            create_report_pdf=create_report_pdf, max_devices=devices, open_write_db=lambda: NetworkWriteDB(path), record_version=record_version, log_change=log_change,
            changed_fields=changed_fields, conflict_message=conflict_message, record_from_form=record_from_form, check_record_number=check_record_number, entity_from_form=entity_from_form, entity_fields=ENTITY_FIELDS,
            status_values=STATUS_VALUES, status_labels=STATUS, choices=list_choices, list_item_max=LIST_ITEM_MAX, text_fields=RECORD_TEXT_FIELDS, field_style=field_style, style_fields=STYLE_FIELDS, number_fields=NUMBER_FIELDS, normalize_due_date=normalize_due_date, statement=rights_statement(self.license_info().licensee or None),
            temp_dir=SUPPORT_DIR / 'Temp', record_display=record_display, opened_now=opened_now, results_follow_up=results_follow_up, test_names=test_names, record_category=record_category, record_test_type=record_test_type, add_type_rows=add_type_rows, shown=shown, last_change=last_change, version=VERSION, date_key=date_key_sql, record_order=record_order_sql, record_test_types=record_test_types, set_record_test_types=set_record_test_types,
            clean_test_types=clean_test_types, test_types_from_form=test_types_from_form, types_text=types_text, test_types_sql=test_types_sql, test_type_match_sql=test_type_match_sql,
            type_rows_needed=type_rows_needed, max_test_types=MAX_TEST_TYPES, record_remark_choices=record_remark_choices, unlisted_test_types=unlisted_test_types, unlisted_type_message=unlisted_type_message, new_test_types=new_test_types, entity_order=entity_order_sql, record_sorts=RECORD_SORTS, entity_sorts=ENTITY_SORTS, sort_labels=sort_labels, received_order_problem=received_order_problem,
            notify=lambda *change: self.network_changes.put(change) if self.network_changes is not None else None)
    def certificate_ready(self):
        # Before the first certificate: a new portable folder without the old HTTPS folder would make one the clients do not trust.
        if network.Certificates(HTTPS_DIR).exists(): return True
        return messagebox.askokcancel('Network Certificate', 'No network certificate found.\n\nIf Ariadne Key was used before from another portable folder, click Cancel and copy that folder\'s Ariadne_Key_Support\\HTTPS folder into this portable folder\'s Ariadne_Key_Support folder.\n\nClick OK to make a new certificate.', icon='warning', default='cancel', parent=self)
    # Settings > Server On: certificate, password and license checks, then start serving.
    def start_server(self):
        if self.network_server: return self.settings.refresh_selection()
        info = self.license_info()
        if not info.allows_network:
            self.settings.refresh_selection(); self.refresh_license_display()
            if info.status == 'missing':
                return LicenseDialog(self, 'The server needs an Ariadne Key Commercial License. After entering it, click On again.')
            return messagebox.showinfo('Server', info.message, parent=self)
        if not self.db.q('SELECT 1 FROM network_users u JOIN employees e ON e.employee_id=u.employee_id WHERE u.active=1 AND e.active=1'):
            self.settings.refresh_selection()
            return messagebox.showinfo('Server', 'Add at least one network user first (Settings > Network Users > Manage Users).', parent=self)
        if not self.certificate_ready(): return self.settings.refresh_selection()
        # Another server on this network means two separate databases: ask first.
        try: others = network.find_servers()
        except Exception: LOG.exception('Looking for other Ariadne Key servers failed'); others = []
        if others:
            listed = '\n'.join(f"- {o['name'] or 'Unknown computer'} at {o['address']}:{o['port']}" + (f" (Ariadne Key {o['version']})" if o['version'] else '') for o in others[:10])
            LOG.warning('Another Ariadne Key server is on: %s', ', '.join(f"{o['address']}:{o['port']}" for o in others))
            if not messagebox.askyesno('Another Ariadne Key Server', f'Another Ariadne Key server is already on in this network:\n\n{listed}\n\n'
                'Each server has its own database, so records saved on one are not on the other. '
                'Usually only one computer runs the server.\n\nTurn this server on anyway?', parent=self, default='no'):
                return self.settings.refresh_selection()
        if getattr(self, 'network_changes', None) is None: self.network_changes = queue.Queue()
        try:
            port = self.server_port()
            # report files left by a crash
            for old in (SUPPORT_DIR / 'Temp').glob('AriadneKey_web_*'):
                shutil.rmtree(old, ignore_errors=True)
            server = network.NetworkServer(self.network_tools(), network.Certificates(HTTPS_DIR), port=port)
            server.start(); self.network_server = server
        except OSError as e:
            LOG.exception('Network server could not start'); self.settings.refresh_selection()
            if getattr(e, 'winerror', None) == 10048 or getattr(e, 'errno', None) in (48, 98, 10048):
                return messagebox.showerror('Server', f'Port {port} is already in use, so the server could not start.\n\n'
                    'Turn off the server in the other copy of Ariadne Key, or choose another port in Settings > Server Options.', parent=self)
            return messagebox.showerror('Server', f'The server could not start. Port {port} may be in use by another program.\n\n{e}', parent=self)
        except Exception as e:
            LOG.exception('Network server could not start'); self.settings.refresh_selection()
            return messagebox.showerror('Server', f'The server could not start.\n\n{e}', parent=self)
        self.schedule_closing(); self.update_server_status(); self.settings.refresh_selection()
        self._changes_job = self.after(2000, self.poll_network_changes)
    # Settings > Server Off (or closing time).
    def stop_server(self, reason=None):
        server, self.network_server = self.network_server, None
        if self._closing_job:
            try: self.after_cancel(self._closing_job)
            except Exception: pass
            self._closing_job = None
        if self._changes_job:
            try: self.after_cancel(self._changes_job)
            except Exception: pass
            self._changes_job = None
        if server:
            try: server.stop()
            except Exception: LOG.exception('Network server did not stop cleanly')
        try:
            # show anything saved just before the server stopped
            if not getattr(self, 'closing', False):
                self.poll_network_changes(again=False)
        except Exception: LOG.exception('Screen refresh after network changes failed')
        if reason == 'closing':
            LOG.info('Network server turned off at shutdown time (%s)', self.closing_label())
        self.update_server_status(reason); self.settings.refresh_selection()
    def update_server_status(self, reason=None):
        if not hasattr(self, 'settings'): return
        if self.network_server:
            closes = f'\nTurns off at {clock_text(self.closes_at)}' if self.closes_at else ''
            self.settings.status(f'Server Online: {self.network_server.url()}{closes}')
        else:
            self.settings.status({'closing': 'Server Offline - turned off at shutdown time', 'license': 'Server Offline - license expired'}.get(reason, 'Server Offline'))
    def schedule_closing(self):
        # Next closing time (none for Never), checked every 30 s.
        if self._closing_job:
            try: self.after_cancel(self._closing_job)
            except Exception: pass
            self._closing_job = None
        t = self.closing_time(); now = datetime.now()
        if t and self.network_server:
            closes = datetime.combine(now.date(), t)
            if closes <= now: closes += timedelta(days=1)
            self.closes_at = closes
        else: self.closes_at = None
        if self.network_server: self._closing_job = self.after(30000, self.check_closing_time)
        self.update_server_status()
    def check_closing_time(self):
        self._closing_job = None
        if not self.network_server: return
        if self.closes_at and datetime.now() >= self.closes_at: return self.stop_server('closing')
        info = self.license_info()
        if not info.allows_network:
            LOG.warning('Network server turned off: %s', info.message); self.stop_server('license')
            self.refresh_license_display()
            return messagebox.showwarning('Server', f'The network server was turned off.\n\n{info.message}', parent=self)
        try:
            if self.network_server.refresh_names(): self.update_server_status()
        except Exception: LOG.exception('Checking the network address failed')
        self._closing_job = self.after(30000, self.check_closing_time)
    def show_certificate(self):
        # The certificate client computers install once; opens its folder.
        if not self.certificate_ready(): return
        try: tool = network.Certificates(HTTPS_DIR); _, root = tool.root(); f = tool.fingerprints(root)
        except Exception as e:
            LOG.exception('Network certificate could not be prepared')
            return messagebox.showerror('Client Certificate', str(e), parent=self)
        # Explains that this only shows the existing certificate (it does not make one).
        address = self.network_server.url() if self.network_server else ''
        # shorter: the .cer steps for computers that block .bat files are in the folder's text file
        text = ('This is the server\'s network certificate: other computers use it to check they reached this server privately. '
            'It is made once; a new one is built only if the folder Ariadne_Key_Support\\HTTPS is missing.\n\n'
            f'Name: {f["name"]}\nValid until: {day_text(f["expires"])}\nThumbprint: {f["sha1"]}\n'
            + (f'Server address: {address}\n' if address else '') +
            '\nTo set up another computer (once per Windows user):\n'
            '1. Copy the Copy_To_Client_Computers folder to it.\n'
            '2. Double-click Install_Ariadne_Key_Certificate.bat and click Yes (blocked? see the text file in that folder).\n'
            '3. Check the thumbprint matches the one above.\n'
            '4. Reopen the browser and open the server address.\n\n'
            'Never copy the Private folder: it holds the server\'s secret key.\n\n'
            'Open the folder now?')
        if messagebox.askyesno('Client Certificate', text, parent=self):
            try: os.startfile(str(tool.client))
            except OSError as e: messagebox.showerror('Client Certificate', str(e), parent=self)
class LookStyle:
    # The program's styles for a look other than the first: every name with the look's prefix.
    def __init__(self, app): self.styles = ttk.Style(app)
    def theme_use(self, name): pass  # set for the whole program already
    def lookup(self, style, option): return self.styles.lookup(style, option)
    def element_create(self, *what): self.styles.element_create(*what)
    def configure(self, style, **options):
        names = ('TEntry', 'TSpinbox', 'TCombobox', 'TButton', 'TRadiobutton', 'TCheckbutton', 'Treeview') if style == '.' else (style,)
        for name in names: self.styles.configure(STYLE_PREFIX + name, **options)
    def map(self, style, **options): self.styles.map(STYLE_PREFIX + style, **options)
    def layout(self, style, spec): self.styles.layout(STYLE_PREFIX + style, spec)
# Main window: pages, theme, zoom, names, tray, and (Commercial) the network server.
class App(*([NetworkControls] if network else [AppSettings]), tk.Tk):
    def __init__(self):
        super().__init__(); self.withdraw(); global UI_SCALE, MONITOR
        # Size for the monitor the program opened on, not only the main display.
        MONITOR = windows_monitor()
        if MONITOR:
            # a work area smaller than 1366 x 720 (1280 x 720 screens) is drawn smaller to fit
            self.fit_scale = screen_fit(MONITOR[0][2], MONITOR[0][3], MONITOR[1])
            self.tk.call('tk', 'scaling', MONITOR[1] / 72.0 * self.fit_scale)
            LOG.info('Opened on a monitor at %s%% scaling (%sx%s work area)%s', round(MONITOR[1] / 96 * 100), MONITOR[0][2], MONITOR[0][3],
                f', drawn at {round(self.fit_scale * 100)}% to fit' if self.fit_scale < 1 else '')
        else: self.fit_scale = 1.0
        # from the monitor itself: Tk gives its scaling back rounded (250.2% for 250%), which would look like another monitor
        UI_SCALE = monitor_scale(MONITOR)[0] if MONITOR else detect_ui_scale(self)
        self.start_dpi = MONITOR[1] if MONITOR else None
        font_spelling(UI_SCALE)  # the scaling the program starts at keeps the plain name
        self.dpi_notice_shown = False; self._dpi_check_job = None; self.drawn_monitor = MONITOR
        self.title(f'{APP_NAME} v{VERSION} - {EDITION} Edition')
        self.resource_errors = validate_app_resources()
        try:
            if os.name == 'nt':
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('AlabasterAndThread.AriadneKey.1.0')
            icon = resource_path('Ariadne_Key_v1_0.ico')
            if icon.exists(): self.iconbitmap(default=str(icon))
        except Exception: pass
        # 87.5% of the screen, so the search tables' columns have room
        sw, sh = screen_w(self), screen_h(self); ww = app_width(sw, sh, 0.875)
        wh = min(sh - 70, max(px(720), round(sh * 0.88)))
        self.geometry(f'{ww}x{wh}+{screen_x(self)+(sw-ww)//2}+{screen_y(self)+(sh-wh)//2}')
        self.minsize(min(px(APP_LEAST), sw - 40), min(px(720), sh - 70)); self.start_width = ww
        self.configure(bg=BG, highlightbackground=EDGE, highlightcolor=EDGE, highlightthickness=2)
        self.font_size = 14; self.input_font = tkfont.Font(self, family='Calibri', size=14)
        self.field_font = tkfont.Font(self, family='Calibri', size=14)
        self.heading_font = tkfont.Font(self, family='Calibri', size=20, weight='bold')
        self.home_font = tkfont.Font(self, family='Calibri', size=30, weight='bold')
        self.subtitle_font = tkfont.Font(self, family='Calibri', size=17)
        problem = database_problem(DBFILE)
        if problem: self.stop_at_start(problem)
        # License terms first: nothing is opened or made until they are accepted; Decline ends the program.
        database_new = not Path(DBFILE).is_file()  # a new database asks for a display-name template
        terms_new = not terms_accepted()
        # the License Terms window in the theme
        set_plain_titles(peek_plain_titles())  # Page Setup > Plain Titles
        self.theme_mode = peek_theme(); self.set_palette(self.theme_mode)
        if terms_new and not TermsWindow.ask(self):
            LOG.info('License terms declined: closing'); self.destroy(); raise SystemExit(0)
        try: self.db = DB()
        except DatabaseProblem as e: self.stop_at_start(str(e))
        except (sqlite3.Error, OSError) as e:
            LOG.exception('The database could not be opened')
            self.stop_at_start(f'{Path(DBFILE).name} could not be opened: {e}\n\nAnother program may be using it, or the folder may be read-only. '
                f'Details are in {SUPPORT_DIR_NAME}\\{LOGFILE.name}.')
        if terms_new: self.save_terms()
        set_plain_titles(self.db.plain_titles())  # Page Setup > Plain Titles
        self.theme_mode = self.load_theme(); self.set_palette(self.theme_mode); self.window_mode = 'windowed'
        self.load_date_style()
        self.validate_ui_fonts(); self.tray_icon = None; self.tray_was_zoomed = False
        self.record_entry_windows = set(); self.details_windows = set(); self._refresh_job = None
        self.style(); self.install_themed_messageboxes()
        if database_new: self.choose_first_template()  # before the pages read the names
        self.load_display_names()  # names, hidden rows and lists before the pages are built
        self.nav = tk.Frame(self, bg=BLUE, height=px(66), bd=0, highlightthickness=0); self.nav.pack(fill='x')
        self.content = tk.Frame(self, bg=EDGE, bd=0, highlightthickness=0)
        self.content.pack(fill='both', expand=True, padx=px(2), pady=(0, px(2))); self.pages = {}
        self.buttons = {}; self.make_pages()
        if network:
            self.update_server_status(); self.refresh_license_display()
            self.after(3600000, self.license_tick)
        self.protocol('WM_DELETE_WINDOW', self.close_program)
        # every dropdown in the program: no highlighted text after a choice from its list (Sample
        # Entry clears its own)
        self.bind_class('TCombobox', '<<ComboboxSelected>>', clear_combo_choice, add='+')
        self.bind_all('<Control-MouseWheel>', self.zoom)
        self.bind_all('<MouseWheel>', self.mousewheel_page, add='+')
        self.bind_all('<Button-2>', self.reset_zoom); self.show('home'); self.refresh_all()
        self.apply_zoom_fonts(); self.after_idle(self.apply_widget_fonts); self.update_idletasks()
        self.apply_theme(self.theme_mode, False); self.update_min_width(); self.deiconify()
        self.bind('<Configure>', self.check_monitor_change, add='+'); redraw_after_resize(self)
        watch_size(self, self.start_dpi)
        self.schedule_titlebar(self)
        self.after_idle(self.ensure_initial_theme_saved); self.after(1500, self.check_cloud_folder)
        self.after(3500, self.auto_check_program_files)
        self.refresh_backup_status(); self._backup_job = self.after(60000, self.backup_tick)
    def stop_at_start(self, text):
        # The database cannot be used: say why and end the program.
        LOG.error('Closing: %s', ' '.join(text.split()))
        messagebox.showerror(APP_NAME, text); self.destroy(); raise SystemExit(1)
    def backup_now(self, parent=None):
        # from Settings > Backup Options > Create Backup; True when made
        parent = parent or self
        try:
            interval, kept = backup_settings(self.db.c)
            fingerprint = self.database_fingerprint()
            target = create_backup(self.db.c, self.db.path, 'manual', kept)
            self.backup_fingerprint = fingerprint; self.backup_problem = ''; self.refresh_backup_status()
            how = BACKUP_INTERVALS[interval][1]
            stored = f'{kept} most recent backups stored' if kept > 1 else 'only the most recent backup stored'
            auto = 'Automatic backups are off (Never)' if interval == 'never' else f'Automatic backup saved {how}'
            messagebox.showinfo('Backup', f'Backup Saved:\n{target.name}\n\n{auto}, {stored} in {target.parent}', parent=parent)
            return True
        except Exception as e:
            LOG.exception('Manual backup failed')
            messagebox.showerror('Backup', f'The backup failed: {e}', parent=parent); return False
    # ---- Automatic backups while the program is open ----
    _backup_job = None; _backup_thread = None; backup_last_attempt = None; backup_fingerprint = None
    backup_problem = ''
    def database_fingerprint(self):
        # Changes by other connections (network edits) move data_version; the program's own saves move total_changes.
        try: return (self.db.c.execute('PRAGMA data_version').fetchone()[0], self.db.c.total_changes)
        except Exception: return None
    def backup_tick(self):
        # Once a minute: start an automatic backup when Backup Options say one is due.
        self._backup_job = None
        if getattr(self, 'closing', False): return
        try: self.start_timed_backup(); self.refresh_backup_status()
        except Exception: LOG.exception('Automatic backup check failed')
        self._backup_job = self.after(60000, self.backup_tick)
    def start_timed_backup(self, now=None):
        if self._backup_thread is not None and self._backup_thread.is_alive(): return None
        interval, kept = backup_settings(self.db.c); path = self.db.path
        if not backup_due(interval, [backup_time(x) for x in backup_files(path)], now, self.backup_last_attempt):
            return None
        self.backup_last_attempt = now or datetime.now()
        fingerprint = self.database_fingerprint()
        if fingerprint is not None and fingerprint == self.backup_fingerprint:
            LOG.info('Automatic backup skipped (%s): nothing changed since the last backup', interval)
            return None
        result = {}
        def work():
            # Its own read-only connection, so the window keeps working during the copy.
            try:
                source = sqlite3.connect(Path(path).resolve().as_uri() + '?mode=ro', uri=True, timeout=10)
                try:
                    source.execute('PRAGMA busy_timeout=10000')
                    result['target'] = create_backup(source, path, interval, kept, skip_if_same=True)
                finally: source.close()
            except Exception as e:
                result['error'] = e; LOG.exception('Automatic backup failed')
        thread = threading.Thread(target=work, name='AriadneKeyBackup', daemon=True)
        self._backup_thread = thread; thread.start()
        self.after(200, lambda: self.finish_timed_backup(thread, result, fingerprint))
        return thread
    def finish_timed_backup(self, thread, result, fingerprint):
        if thread.is_alive():
            if not getattr(self, 'closing', False):
                self.after(200, lambda: self.finish_timed_backup(thread, result, fingerprint))
            return
        if 'error' in result:
            self.backup_problem = f"The last automatic backup failed ({clock_text(datetime.now())}). Details are in the activity log."
        else: self.backup_problem = ''; self.backup_fingerprint = fingerprint
        try: self.refresh_backup_status()
        except Exception: pass
    def refresh_backup_status(self):
        # Settings shows nothing about backups (Backup Options has it all), except a failed automatic
        # backup, in salmon, until the next backup succeeds.
        label = getattr(getattr(self, 'settings', None), 'backup_status', None)
        if label is None: return
        try:
            text = self.backup_problem or ''
            if label.cget('text') != text: label.configure(text=text, fg=TITLE_FG)
            if text and not label.winfo_manager(): label.grid()
            elif not text and label.winfo_manager(): label.grid_remove()
        except (tk.TclError, sqlite3.Error, OSError): pass
    def auto_check_program_files(self):
        # Built program only (running from source has no list).
        if getattr(sys, 'frozen', False): self.check_program_files_later(False)
    def check_program_files_later(self, show=False):
        # Hashing runs in a background thread; the result is shown on this thread.
        if getattr(self, '_program_check', None) is not None:
            self._program_check_show = self._program_check_show or show; return
        holder = {'result': None}; self._program_check = holder; self._program_check_show = show
        def work():
            try: holder['result'] = check_program_files()
            except Exception as e:
                LOG.exception('Program file check failed')
                holder['result'] = {'error': f'The program files could not be checked: {e}'}
        threading.Thread(target=work, name='ProgramFileCheck', daemon=True).start()
        self.after(200, self._program_check_poll)
    def _program_check_poll(self):
        holder = getattr(self, '_program_check', None)
        if holder is None: return
        if holder['result'] is None: self.after(200, self._program_check_poll); return
        self._program_check = None; self.report_program_files(holder['result'], self._program_check_show)
    def report_program_files(self, result, show):
        problem, message, full = program_files_report(result)
        if result.get('error'): LOG.warning('Program file check: %s', result['error'])
        elif not result.get('list_found'):
            LOG.info('Program file check: no list of program files (%s)', result.get('list'))
        elif problem: LOG.warning('Program file check found problems:\n%s', full)
        else: LOG.info('Program file check: all %s program files match this build%s', result['total'],
            ''.join(f'; {len(result[k])} {k}' for k in ('unreadable', 'extra') if result[k]))
        if result.get('unreadable'):
            LOG.warning('Program file check: could not be checked (in use): %s', '; '.join(result['unreadable']))
        if not (show or problem): return
        title = 'Program Files'
        if problem: messagebox.showwarning(title, message, parent=self, copy_text=full)
        else: messagebox.showinfo(title, message, parent=self, copy_text=full if full != message else None)
    def check_cloud_folder(self):
        # Warn at every start while the portable folder is inside OneDrive.
        root = cloud_sync_folder()
        if root is None: return
        LOG.warning('The portable folder is inside OneDrive (%s): %s', root, APP_DIR)
        messagebox.showwarning('Folder in OneDrive', f'{APP_NAME} is running from a OneDrive folder:\n{APP_DIR}\n\n'
            'OneDrive uploads the database and backups to the internet and can interfere while the database is open.\n\n'
            f'Close {APP_NAME} and move the portable folder outside OneDrive, for example to a new folder in C:\\Users\\<you>.\n\n'
            "If OneDrive doesn't back up this folder, ignore this message.", parent=self)
    def fit_record_windows(self):
        for window in list(self.record_entry_windows):
            try:
                if window.winfo_exists(): window.fit_min_width()
            except Exception: pass
    def check_monitor_change(self, event=None):
        if event is not None and event.widget is not self: return
        if self.start_dpi is None: return
        if self._dpi_check_job:
            try: self.after_cancel(self._dpi_check_job)
            except Exception: pass
        self._dpi_check_job = self.after(600, self._check_monitor_now)
    def _check_monitor_now(self):
        self._dpi_check_job = None
        try: current = windows_monitor(hwnd=int(self.wm_frame(), 16))
        except Exception: current = None
        # windows opened from now on are placed on the monitor the program is on
        if current:
            global MONITOR
            MONITOR = current
        # also a monitor of another size at the same scaling that is drawn at another size (1280 x 720 next
        # to 1080p)
        if current and LOOKS: self._monitor = current
        moved = current and (current[1] != self.start_dpi or screen_fit(current[0][2], current[0][3], current[1]) != self.__dict__.get('fit_scale', 1.0))
        if not moved:
            keep_size(self); return
        # Everything is drawn again at the new monitor's scaling, once the window is let go and no small window
        # waits for an answer
        if self.busy_now(): self._dpi_check_job = self.after(700, self._check_monitor_now); return
        LOG.info('Window moved to a monitor at %s%% scaling (was %s%%)', round(current[1] / 96 * 100), round(self.start_dpi / 96 * 100))
        try: self.rescale(current)
        except Exception:
            LOG.exception('The window could not be drawn again for this monitor')
            if self.dpi_notice_shown: return
            self.dpi_notice_shown = True
            messagebox.showinfo('Display Scaling', f'To resize to fit this monitor, close {APP_NAME} and open it again here.', parent=self)
    def busy_now(self):
        # the window is being dragged, is minimized, or a window that must be answered first is open
        try:
            if self.state() not in ('normal', 'zoomed'): return True
            if mouse_down(): return True
            return bool(self.tk.call('grab', 'current'))
        except Exception: return False
    def rescale(self, current):
        # The main window at another display scaling: the measures and fonts change, the tabs are made again with what was typed,
        # searched and open in them. The other windows keep their scaling until they are moved themselves (rescale_window).
        if not LOOKS: start_looks(self)
        before = look_of(self).scale; chosen = self.__dict__.get('_size_here')
        name = self.current if self.current != 'record_edit' else 'record_search'; kept = self.tab_contents()
        look = look_for(self, current); was = self.drawn_monitor[0] if self.drawn_monitor else current[0]
        self.drawn_monitor = current
        self._look = look; self._monitor = current; self._drawn_dpi = current[1]; use_window(self)
        self.start_dpi = current[1]; self.fit_scale = screen_fit(current[0][2], current[0][3], current[1])
        side, bar = window_frame(self); area = current[0]
        if self.state() == 'normal':
            # the same share of the screen as before
            self.minsize(1, 1)
            w, h = self.__dict__.get('_size_here') or (self.winfo_width(), self.winfo_height())
            w = min(round(w * area[2] / was[2]), area[2] - 2 * side)
            h = min(round(h * area[3] / was[3]), area[3] - bar - side)
            x = max(area[0], min(self.winfo_x(), area[0] + area[2] - w - 2 * side))
            y = max(area[1], min(self.winfo_y(), area[1] + area[3] - h - bar - side))
            self.geometry(f'{w}x{h}+{x}+{y}'); self.start_width = w; self._size_here = (w, h)
            self.after(300, lambda: self.hold_size(self, w, h))
        for window in self.winfo_children():
            # windows that act on a tab made again
            if isinstance(window, DetailsRecordFinder): window.destroy()
            elif isinstance(window, SubcategoryManagerWindow): window.on_change = None
        self.update_idletasks(); self.cancel_jobs_of(self.pages.values())
        for page in self.pages.values(): page.destroy()
        for button in self.buttons.values(): button.destroy()
        self.pages = {}; self.buttons = {}; self._tab_layout = None; self.nav.unbind('<Configure>')
        self.after(80, self.refit_trees); self.nav.configure(height=px(66))
        self.content.pack_configure(padx=px(2), pady=(0, px(2)))
        self.make_pages()
        if network: self.update_server_status(); self.refresh_license_display()
        self.refresh_all(); self.refresh_backup_status(); self.show_tab_contents(kept); self.show(name)
        self.apply_widget_fonts(); self.update_idletasks(); self.apply_theme(self.theme_mode, False)
        self.update_min_width(); self.fit_record_windows(); self.finalize_page_layout(self.pages[name])
        for wait in (250, 900): self.after(wait, lambda: (redraw_window(self), self.apply_titlebar(self)))
        LOG.info('Drawn again at %s%% (was %s%%): %sx%s to %sx%s', round(UI_SCALE * 100), round(before * 100), *(chosen or ('?', '?')), *(self.__dict__.get('_size_here') or ('?', '?')))
    def cancel_jobs_of(self, widgets):
        # Timers waiting for widgets about to go (they would call a command that no longer exists).
        names = set(); todo = list(widgets)
        while todo:
            w = todo.pop(); todo.extend(w.winfo_children())
            names.update(w.__dict__.get('_tclCommands') or ())
        for job in self.tk.splitlist(self.tk.call('after', 'info')):
            try:
                script = self.tk.splitlist(self.tk.call('after', 'info', job))[0]
                if self.tk.splitlist(script)[0] in names: self.tk.call('after', 'cancel', job)
            except (tk.TclError, IndexError): pass
    def follow_monitor(self, window):
        # A window dragged to a monitor with another scaling is drawn at that scaling once it is let go.
        def moved(event):
            if event.widget is window: later(400)
        def later(wait):
            job = window.__dict__.get('_monitor_job')
            if job:
                try: window.after_cancel(job)
                except tk.TclError: pass
            window._monitor_job = window.after(wait, look)
        def look():
            window._monitor_job = None
            if not window.winfo_exists() or not window.winfo_viewable() or self.__dict__.get('rescale_failed'):
                return
            if mouse_down(): return later(300)
            current = windows_monitor(hwnd=int(window.wm_frame(), 16))
            if not current: return
            if abs(monitor_scale(current)[0] - (look_of(window).scale if LOOKS else UI_SCALE)) < 0.01:
                window._monitor = current; keep_size(window)
                return
            # a window that cannot settle keeps the size it has
            now = time.monotonic()
            drawn = [t for t in window.__dict__.get('_drawn_again', []) if now - t < 6]
            if len(drawn) >= 4:
                return LOG.warning('Window "%s" not drawn again: too often in a few seconds', window.title())
            window._drawn_again = drawn + [now]
            try: self.rescale_window(window, current)
            except Exception:
                # not tried again: the windows stay usable at the size they have
                self.rescale_failed = True; LOG.exception('A window could not be drawn again for its monitor')
        window.bind('<Configure>', moved, add='+')
    def hold_size(self, window, w, h):
        # Once after a window was drawn again: if Windows changed its size after that, the size it should have.
        try:
            least = window.minsize(); now = (window.winfo_width(), window.winfo_height())
            if window.state() != 'normal' or mouse_down() or least[0] > w or least[1] > h or max(abs(now[0] - w), abs(now[1] - h)) <= 2:
                return
            window.geometry(f'{w}x{h}'); window._size_here = (w, h)
            LOG.info('Window size set again: %sx%s to %sx%s', *now, w, h)
        except tk.TclError: pass
    def rescale_window(self, window, current):
        if not LOOKS: start_looks(self)
        old, new = look_of(window), look_for(self, current); change = Rescaler(old, new)
        side, bar = window_frame(self); area = current[0]; ratio = change.ratio
        was = window.__dict__.get('_monitor')
        before = window.__dict__.get('_size_here') or (window.winfo_width(), window.winfo_height())
        least = window.minsize()
        window._look = new; window._drawn_dpi = current[1]
        # a window made for its content grows with the scaling; the large ones keep their share of the screen, as the main
        # window does (with the scaling alone they filled a 4K monitor at 225%)
        across, down = ratio, ratio
        if was and isinstance(window, (RecordEntryWindow, RecordEditWindow, DetailsWindow, Finder, DetailsRecordFinder, SubcategoryManagerWindow, EntityMergeWindow, ChangeHistoryWindow)):
            across, down = area[2] / was[0][2], area[3] / was[0][3]
        window._monitor = current
        with drawn_for(window):
            window.minsize(1, 1); parts = change.window(self, window)
            w = min(max(round(before[0] * across), round(least[0] * ratio)), area[2] - 2 * side)
            h = min(max(round(before[1] * down), round(least[1] * ratio)), area[3] - bar - side)
            if window.state() == 'normal':
                x = max(area[0], min(window.winfo_x(), area[0] + area[2] - w - 2 * side))
                y = max(area[1], min(window.winfo_y(), area[1] + area[3] - h - bar - side))
                window.geometry(f'{w}x{h}+{x}+{y}')
            window._size_here = (w, h); window.after(300, lambda: self.hold_size(window, w, h))
            window.minsize(min(round(least[0] * ratio), w), min(round(least[1] * ratio), h))
            window.update_idletasks()
            for part in reversed(parts):
                # what a widget worked out itself from the scaling
                again = getattr(part, 'rescaled', None)
                if again is None: continue
                try: again(ratio)
                except Exception: LOG.exception('A part of a window was not laid out again: %s', part)
        for wait in (60, 300):
            window.after(wait, lambda: (self.safe_dark_titlebar(window), redraw_window(window)))
        LOG.info('Window "%s" drawn again at %s%% (was %s%%): %sx%s to %sx%s, work area %sx%s', window.title(), round(new.scale * 100), round(old.scale * 100), *before, w, h, area[2], area[3])
    SEARCH_KEPT = ('v', 'type_var', 'status_var', 'date_field', 'date_from', 'date_to')
    def tab_contents(self):
        # What is typed, searched and open in the tabs, for rescale().
        kept = {}; value = lambda v: v.get('1.0', 'end-1c') if isinstance(v, LocalScrollText) else v.get()
        for key in ('organization', 'contact', 'record_entry'):
            kept[key] = {k: value(v) for k, v in self.pages[key].v.items()}
        form = self.pages['record_entry']
        kept['types'] = [var.get() for _, var, _ in getattr(form, 'more_types', [])]
        kept['form'] = {k: getattr(form, k, None) for k in ('organization_id', 'contact_id', 'organization_selected_text', 'contact_selected_text', 'rejected_subcategories')}
        kept['employee'] = self.pages['employee'].v.get()
        for key in ('record_search', 'organization_search', 'contact_search'):
            page = self.pages[key]
            kept[key] = ([getattr(page, k).get() for k in self.SEARCH_KEPT], page.search_query, page.entity_filter_kind, page.entity_filter_id, page.pager.page)
        kept['details'] = (self.details_page.n, self.details_page.record_var.get())
        kept['done'] = self.pages['home'].show_done
        return kept
    def show_tab_contents(self, kept):
        for key in ('organization', 'contact', 'record_entry'):
            for k, text in kept[key].items():
                v = self.pages[key].v.get(k)
                if v is None: continue
                if isinstance(v, LocalScrollText): v.delete('1.0', 'end'); v.insert('1.0', text)
                else: v.set(text)
        form = self.pages['record_entry']
        for test_type in kept['types']: form.add_type_box(test_type)
        for k, v in kept['form'].items():
            if v is not None or k.endswith('_id'): setattr(form, k, v)
        self.pages['employee'].v.set(kept['employee'])
        for key in ('record_search', 'organization_search', 'contact_search'):
            page = self.pages[key]
            texts, page.search_query, page.entity_filter_kind, page.entity_filter_id, number = kept[key]
            for k, text in zip(self.SEARCH_KEPT, texts): getattr(page, k).set(text)
            page.refresh()
            if number > 1: page.pager.go(number)
        n, text = kept['details']
        if n and self.db.q('SELECT 1 FROM records WHERE record_number=?', (n,)): self.details_page.open(n)
        else: self.details_page.record_var.set(text)
        if kept['done']: self.pages['home'].toggle_done()
    def report_callback_exception(self, kind, value, tb):
        LOG.error('Error in window action', exc_info=(kind, value, tb))
        try:
            messagebox.showerror(f'{APP_NAME} Error', f'{value}\n\nDetails were written to {SUPPORT_DIR_NAME}\\{LOGFILE.name}.')
        except Exception: pass
    _tab_layout = None
    def layout_tabs(self):
        # Tabs fill the whole width, extra space shared in proportion. In a window too narrow for one
        # row they
        # take two or more rows, about equally full (the window could not be made narrower than the tabs).
        try:
            buttons = list(self.buttons.values()); avail = self.nav.winfo_width()
            # not shown yet
            if avail <= px(50):
                avail = self.__dict__.get('start_width') or self.winfo_width()
            widths = [b.winfo_reqwidth() for b in buttons]; high = max(b.winfo_reqheight() for b in buttons)
            if (avail, widths, high) == self._tab_layout: return
            self._tab_layout = (avail, widths, high); rows = tab_rows(widths, avail)
            for r, row in enumerate(rows):
                total = sum(widths[i] for i in row) or 1; done = 0
                for i in row:
                    x = avail * done // total; done += widths[i]
                    buttons[i].place(x=x, y=r * high, width=avail * done // total - x, height=high)
            self.nav.configure(height=max(1, len(rows) * high))
        except (tk.TclError, ValueError): pass
    def stretch_tabs(self):
        # Re-run after zoom and new names.
        self.update_idletasks(); self.layout_tabs()
    def least_width(self):
        # The narrowest the window can be made: 640 (scaled, more when zoomed in), and the widest tab.
        return min(screen_w(self) - 40, max([zoom_px(self, APP_LEAST)] + [b.winfo_reqwidth() for b in self.buttons.values()]))
    def update_min_width(self):
        try:
            self.stretch_tabs(); sh = screen_h(self); need = self.least_width()
            self.minsize(need, min(px(720), sh - 70))
            if self.state() == 'normal' and 1 < self.winfo_width() < need:
                self.geometry(f'{need}x{self.winfo_height()}')
            for key in ('record_search', 'organization_search', 'contact_search'):
                self.pages[key].layout_rows()
        except Exception: LOG.exception('The narrowest window width could not be set')
    def tree_row_height(self):
        # Row height from the font so text fits at any scaling.
        try: line = tkfont.Font(self, family=INPUT_FONT, size=self.font_size).metrics('linespace')
        except Exception: line = 0
        if UI_SCALE == 1.0: return self.font_size + 17
        return max(px(self.font_size + 17), line + px(8))
    def ensure_initial_theme_saved(self):
        if getattr(self.db, 'is_new_database', False):
            try:
                self.db.x("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('ui_theme','dark')")
            except Exception: pass
    # Replace tkinter messagebox functions with the program's themed window.
    def install_themed_messageboxes(self):
        if getattr(self, '_themed_messageboxes_installed', False): return
        self._themed_messageboxes_installed = True
        def parent_for(kwargs):
            parent = kwargs.get('parent')
            try:
                if parent and parent.winfo_exists(): return parent
            except Exception: pass
            try:
                focused = self.focus_get()
                if focused: return focused.winfo_toplevel()
            except Exception: pass
            return self
        def dialog(kind, title, message, **kwargs):
            parent = parent_for(kwargs); answer = {'value': False}; win = tk.Toplevel(parent); win.withdraw()
            win.title(str(title)); win.resizable(False, False); win.transient(parent); win.configure(bg=CARD)
            # icon='warning' on a question: warning color
            # warnings salmon, not yellow; light-mode salmon in Light Mode
            colors = {'error': SALMON, 'warning': SALMON, 'info': ACTION, 'question': ACTION}
            accent = colors.get(kwargs.get('icon') if kwargs.get('icon') in ('error', 'warning') else kind, ACTION)
            if PLAIN_TITLES: accent = TITLE_FG  # Plain Titles
            body = tk.Frame(win, bg=CARD, padx=px(26), pady=px(22)); body.pack(fill='both', expand=True)
            tk.Label(body, text=str(title), bg=CARD, fg=accent, font=self.heading_font, anchor='w').pack(fill='x', pady=(0, px(12)))
            message = str(message)
            if len(message) < 700 and message.count('\n') < 14:
                tk.Label(body, text=message, bg=CARD, fg=TEXT, font=self.input_font, justify='left', wraplength=px(620), anchor='w').pack(fill='x')
            else:
                # Long messages scroll inside a normal-size box, so buttons stay visible.
                area = tk.Frame(body, bg=CARD); area.pack(fill='both', expand=True)
                text = tk.Text(area, bg=CARD, fg=TEXT, font=self.input_font, relief='flat', bd=0, highlightthickness=0, wrap='word', width=1, height=1, padx=0, pady=0, cursor='arrow', takefocus=0)
                bar = ModernScrollbar(area, text.yview, width=12, track_color=CARD)
                def scroll_set(first, last):
                    bar.set(first, last)
                    # no thumb when it all fits
                    if float(first) <= 0 and float(last) >= 0.999999:
                        bar.delete('all')
                def wheel(event):
                    first, last = text.yview()
                    if first <= 0 and last >= .999999: return 'break'
                    text.yview_scroll(-2 if event.delta > 0 else 2, 'units'); return 'break'
                text.configure(yscrollcommand=scroll_set); bar.pack(side='right', fill='y', padx=(px(8), 0))
                text.pack(side='left', fill='both', expand=True)
                text.card_text = True; text.insert('1.0', message); text.configure(state='disabled')
                text.bind('<MouseWheel>', wheel); bar.bind('<MouseWheel>', wheel)
                line = tkfont.Font(font=self.input_font).metrics('linespace')
                area.configure(width=px(620), height=min(16 * line, max(8 * line, screen_h(win) - px(320))))
                area.pack_propagate(False)
            buttons = tk.Frame(win, bg=CARD); buttons.pack(pady=(0, px(20)))
            def done(value): answer['value'] = value; win.destroy()
            # Every question kind uses this window. The default button is outlined and focused: Enter picks it,
            # Esc or closing the window cancels.
            choices = {'question': (('Yes', True), ('No', False)), 'okcancel': (('OK', True), ('Cancel', False)), 'yesnocancel': (('Yes', True), ('No', False), ('Cancel', None))}.get(kind, (('OK', True),))
            cancel = {'question': False, 'okcancel': False, 'yesnocancel': None}.get(kind, True)
            wanted = str(kwargs.get('default') or choices[0][0]).casefold(); made = []
            copy_text = kwargs.get('copy_text')
            for label, value in choices:
                ring = tk.Frame(buttons, bg=TEXT if label.casefold() == wanted else CARD, padx=px(2), pady=px(2))
                ring.pack(side='left', padx=px(6))
                button = ttk.Button(ring, text=label, style='Action.TButton', command=lambda v=value: done(v))
                button.pack(); made.append((label.casefold(), button))
            if copy_text:
                # Copy List copies the full text; the window stays open.
                def copy(button=None):
                    try:
                        win.clipboard_clear(); win.clipboard_append(str(copy_text))
                        copy_button.configure(text='Copied')
                    except Exception: LOG.exception('Could not copy to the clipboard')
                ring = tk.Frame(buttons, bg=CARD, padx=px(2), pady=px(2)); ring.pack(side='left', padx=px(6))
                copy_button = ttk.Button(ring, text='Copy List', style='Action.TButton', command=copy)
                copy_button.pack()
            focus = next((b for label, b in made if label == wanted), made[0][1])
            win.protocol('WM_DELETE_WINDOW', lambda: done(cancel))
            win.bind('<Return>', lambda e: (e.widget if e.widget in [b for _, b in made] else focus).invoke() or 'break')
            win.bind('<Escape>', lambda e: done(cancel))
            win.update_idletasks(); self.center_window(win, parent=parent); self.finish_child_window(win)
            win.grab_set(); win.focus_force(); focus.focus_set(); win.wait_window(); return answer['value']
        messagebox.showerror = lambda title, message, **kwargs: (LOG.error('Error shown to user: %s - %s', title, message), dialog('error', title, message, **kwargs))[1]
        messagebox.showwarning = lambda title, message, **kwargs: dialog('warning', title, message, **kwargs)
        messagebox.showinfo = lambda title, message, **kwargs: dialog('info', title, message, **kwargs)
        messagebox.askyesno = lambda title, message, **kwargs: dialog('question', title, message, **kwargs)
        # Replace the standard question boxes too.
        messagebox.askokcancel = lambda title, message, **kwargs: dialog('okcancel', title, message, **kwargs)
        messagebox.askyesnocancel = lambda title, message, **kwargs: dialog('yesnocancel', title, message, **kwargs)
        messagebox.askquestion = lambda title, message, **kwargs: 'yes' if dialog('question', title, message, **kwargs) else 'no'
        messagebox.askretrycancel = lambda title, message, **kwargs: dialog('okcancel', title, message, **kwargs)
    def validate_ui_fonts(self):
        required = (self.input_font, self.field_font, self.heading_font, self.home_font, self.subtitle_font)
        if any(not isinstance(f, tkfont.Font) for f in required):
            raise RuntimeError(f'{APP_NAME} font initialization failed')
    def load_theme(self):
        try:

            if getattr(self.db, 'is_new_database', False): return 'dark'
            row = self.db.c.execute("SELECT setting_value FROM app_settings WHERE setting_key='ui_theme'").fetchone()
            value = str(row[0] if row else '').strip().casefold()
            return value if value in ('dark', 'light') else 'dark'
        except Exception: return 'dark'
    def save_theme(self):
        try:
            self.db.x("INSERT OR REPLACE INTO app_settings(setting_key,setting_value) VALUES('ui_theme',?)", (self.theme_mode,))
        except Exception: pass
    def set_palette(self, mode):
        global BG, PAGE, CARD, TAB, EDGE, BLUE, ACTION, TEXT, INPUT_BG, INPUT_FG, HEADING_BG, HEADING_FG, SALMON, TITLE_RED, TITLE_FG
        TITLE_RED = ICON_GARNET if mode == 'light' else ICON_GARNET_LIT
        if mode == 'light':
            BG = '#eef2f6'; PAGE = '#f5f7fa'; CARD = '#ffffff'; TAB = '#e7edf3'; EDGE = '#c6d0db'
            BLUE = '#dce6f0'; ACTION = '#73b9e8'; TEXT = '#17212b'; INPUT_BG = '#ffffff'; INPUT_FG = '#111111'
            HEADING_BG = '#d7dee7'; HEADING_FG = '#17212b'; SALMON = '#CC6D6D'
        else:
            BG = '#20242b'; PAGE = '#171b21'; CARD = '#232932'; TAB = '#2b313a'; EDGE = '#39414b'
            BLUE = '#243B55'; ACTION = '#8dc9ff'; TEXT = '#ffffff'; INPUT_BG = '#ffffff'; INPUT_FG = '#111111'
            HEADING_BG = '#343b45'; HEADING_FG = '#ffffff'; SALMON = '#ff8888'
        TITLE_FG = title_shade(TEXT) if PLAIN_TITLES else SALMON  # Plain Titles
    # Light / Dark colors for every page and open window.
    def apply_theme(self, mode, persist=True):
        self.theme_mode = 'light' if mode == 'light' else 'dark'; self.set_palette(self.theme_mode)
        self.style_looks()
        def recolor(w):
            try:
                cls = w.winfo_class()
                if cls in ('Tk', 'Toplevel'): w.configure(bg=BG)
                elif cls in ('Frame', 'Labelframe'):
                    if isinstance(w, LocalScrollText):
                        w.configure(bg=INPUT_BG, highlightbackground=self.input_border_color, highlightcolor=self.input_border_color)
                    else:
                        old = str(w.cget('bg')).lower()
                        if old != ICON_GARNET:
                            w.configure(bg=CARD if old in ('#232932', '#ffffff') or isinstance(w, NavButton) else PAGE)
                # the network "changed" bar keeps its colors
                elif cls == 'Label' and str(w.cget('bg')).lower() == ICON_GARNET:
                    pass
                # over an empty list
                elif cls == 'Label' and getattr(w, 'on_list', False):
                    w.configure(bg=INPUT_BG, fg=INPUT_FG)
                elif cls == 'Label':
                    oldfg = str(w.cget('fg')).lower()
                    fg = (TITLE_FG if oldfg in TITLE_COLORS
                        else TITLE_RED if oldfg in (ICON_GARNET, ICON_GARNET_LIT) else TEXT)
                    w.configure(bg=w.master.cget('bg') if 'bg' in w.master.keys() else PAGE, fg=fg)
                elif cls == 'Button':
                    w.configure(bg=TAB, fg=TEXT, activebackground=BLUE, activeforeground=TEXT)
                elif cls == 'Text' and getattr(w, 'card_text', False):
                    w.configure(bg=CARD, fg=TEXT, insertbackground=TEXT)
                elif cls == 'Text': w.configure(bg=INPUT_BG, fg=INPUT_FG, insertbackground=INPUT_FG)
                elif cls == 'Canvas':
                    w.configure(bg=INPUT_BG if isinstance(w.master, LocalScrollText) else (w.master.cget('bg') if 'bg' in w.master.keys() else PAGE))
            except Exception: pass
            for child in w.winfo_children(): recolor(child)
        recolor(self)
        for bar in list(PageBar.bars): bar.colors()  # page links keep their link color
        try:
            self.configure(bg=BG, highlightbackground=EDGE, highlightcolor=EDGE); self.nav.configure(bg=BLUE)
            self.content.configure(bg=EDGE)
            for name, button in self.buttons.items(): button.active(name == getattr(self, 'current', None))
            self.settings.refresh_selection(); self.settings.light.configure(bg=CARD)
        except Exception: pass
        for win in [self] + [w for w in self.winfo_children() if isinstance(w, tk.Toplevel)]:
            self.apply_titlebar(win)
        self.refresh_tasks()
        if persist: self.save_theme()
    def style_looks(self):
        # the styles again, for every scaling in use (theme, zoom)
        if not LOOKS: return self.style()
        window = LOOK_NOW[1]
        for look in list(LOOKS.values()): look.use(); self.style(); look.hold()
        use_window(window)
    def style(self):
        s = LookStyle(self) if STYLE_PREFIX else ttk.Style(self)
        s.theme_use('clam')
        # the theme's own arrow sizes, for 100% and less
        arrows = self.__dict__.setdefault('arrow_sizes', {k: s.lookup(k, 'arrowsize') or size for k, size in (('TSpinbox', 10), ('TCombobox', 14))})
        spin, drop = (px(14), px(15)) if UI_SCALE > 1 else (arrows['TSpinbox'], arrows['TCombobox'])
        s.configure('.', font=(INPUT_FONT, self.font_size))
        s.configure('TEntry', fieldbackground=INPUT_BG, foreground=INPUT_FG, insertcolor=INPUT_FG, padding=px(7), borderwidth=0, font=(INPUT_FONT, self.font_size))
        s.map('TEntry', fieldbackground=[('!disabled', INPUT_BG)], foreground=[('!disabled', INPUT_FG)])
        self.input_border_color = (s.lookup('TEntry', 'bordercolor') or s.lookup('TEntry', 'lightcolor') or s.lookup('TEntry', 'darkcolor') or EDGE)
        if not STYLE_PREFIX: self.option_add('*TCombobox*Listbox.font', (INPUT_FONT, self.font_size))
        self.option_add('*TCombobox*Listbox.background', INPUT_BG)
        self.option_add('*TCombobox*Listbox.foreground', INPUT_FG)
        self.option_add('*TCombobox*Listbox.selectBackground', ACTION)
        self.option_add('*TCombobox*Listbox.selectForeground', '#102030')
        s.configure('TSpinbox', arrowsize=spin)
        s.configure('TCombobox', arrowsize=drop, fieldbackground=INPUT_BG, background=ACTION, foreground=INPUT_FG, arrowcolor='#102030', padding=px(7), borderwidth=0, font=(INPUT_FONT, self.font_size))
        s.map('TCombobox', fieldbackground=[('readonly', INPUT_BG), ('disabled', '#e8e8e8')], background=[('readonly', ACTION), ('active', '#b7ddff'), ('pressed', '#72b7f0')], foreground=[('readonly', INPUT_FG)], selectbackground=[('readonly', INPUT_BG)], selectforeground=[('readonly', INPUT_FG)])
        s.configure('SearchFilter.TCombobox', arrowsize=drop, fieldbackground=INPUT_BG, background=ACTION, foreground=INPUT_FG, arrowcolor='#102030', padding=px(7), borderwidth=0, font=(INPUT_FONT, self.font_size))
        s.configure('CompactSearch.TEntry', fieldbackground=INPUT_BG, foreground=INPUT_FG, insertcolor=INPUT_FG, padding=(px(7), px(3)), borderwidth=0, font=(INPUT_FONT, self.font_size))
        s.map('CompactSearch.TEntry', fieldbackground=[('!disabled', INPUT_BG)], foreground=[('!disabled', INPUT_FG)])
        s.configure('CompactSearch.TCombobox', arrowsize=drop, fieldbackground=INPUT_BG, background=ACTION, foreground=INPUT_FG, arrowcolor='#102030', padding=(px(7), px(3)), borderwidth=0, font=(INPUT_FONT, self.font_size))
        s.map('CompactSearch.TCombobox', fieldbackground=[('readonly', INPUT_BG)], background=[('readonly', ACTION), ('active', '#b7ddff'), ('pressed', '#72b7f0')], foreground=[('readonly', INPUT_FG)], selectbackground=[('readonly', INPUT_BG)], selectforeground=[('readonly', INPUT_FG)])
        s.map('SearchFilter.TCombobox', fieldbackground=[('readonly', INPUT_BG)], background=[('readonly', ACTION), ('active', '#b7ddff'), ('pressed', '#72b7f0')], foreground=[('readonly', INPUT_FG)], selectbackground=[('readonly', INPUT_BG)], selectforeground=[('readonly', INPUT_FG)])
        s.configure('Settings.TButton', background='#8DC9FF', foreground='#102030', borderwidth=0, relief='flat', padding=0, font=(INPUT_FONT, 12, 'bold'))
        s.map('Settings.TButton', background=[('pressed', '#72B7F0'), ('active', '#B7DDFF'), ('!disabled', '#8DC9FF')], foreground=[('!disabled', '#102030')], relief=[('pressed', 'flat')])
        s.configure('Action.TButton', background='#8DC9FF', foreground='#102030', borderwidth=0, relief='flat', padding=(px(16), px(9)), font=(INPUT_FONT, self.font_size, 'bold'))
        s.map('Action.TButton', background=[('disabled', '#8DC9FF'), ('pressed', '#72B7F0'), ('active', '#B7DDFF'), ('focus', '#8DC9FF'), ('!disabled', '#8DC9FF')], foreground=[('disabled', '#102030'), ('!disabled', '#102030')], relief=[('pressed', 'flat')])
        s.configure('Small.TButton', background='#8DC9FF', foreground='#102030', borderwidth=0, relief='flat', padding=(px(7), px(4)), font=(INPUT_FONT, max(10, self.font_size - 1)))
        s.map('Small.TButton', background=[('disabled', '#8DC9FF'), ('pressed', '#72B7F0'), ('active', '#B7DDFF'), ('focus', '#8DC9FF'), ('!disabled', '#8DC9FF')], foreground=[('disabled', '#102030'), ('!disabled', '#102030')])
        # tick boxes show a checkmark instead of clam's x (images drawn from tick_box_pixels).
        try:
            # drawn once for each display scaling; style() runs again on every theme change
            kinds = self.__dict__.setdefault('tick_images', {})
            if UI_SCALE not in kinds:
                size = px(18); images = []
                for checked in (False, True):
                    image = tk.PhotoImage(master=self, width=size, height=size)
                    image.put(' '.join('{' + ' '.join(row) + '}' for row in tick_box_pixels(size, checked)))
                    images.append(image)
                name = 'AK.Checkbutton.indicator' if not kinds else f'AK{len(kinds) + 1}.Checkbutton.indicator'
                s.element_create(name, 'image', images[0], ('selected', images[1]))
                kinds[UI_SCALE] = (name, images)  # keep a reference, or Tk drops the pictures
            tick = kinds[UI_SCALE][0]
            s.layout('TCheckbutton', [('Checkbutton.padding', {'sticky': 'nswe', 'children': [
                                (tick, {'side': 'left', 'sticky': ''}),
                                ('Checkbutton.focus', {'side': 'left', 'sticky': 'w', 'children': [('Checkbutton.label', {'sticky': 'nswe'})]})]})])
            s.configure('TCheckbutton', background=CARD, foreground=TEXT, padding=px(2))
            s.map('TCheckbutton', background=[('active', CARD)], foreground=[('active', TEXT)])
        except tk.TclError: LOG.exception('Tick box style')
        s.configure('Treeview', background=INPUT_BG, fieldbackground=INPUT_BG, foreground=INPUT_FG, rowheight=self.tree_row_height(), borderwidth=0)
        s.configure('Treeview.Heading', background=HEADING_BG, foreground=HEADING_FG, relief='flat', font=(INPUT_FONT, self.font_size, 'bold'))
        s.map('Treeview.Heading', background=[('active', HEADING_BG)])
    def make_pages(self):
        self.pages['home'] = HomePage(self.content, self)
        self.pages['organization'] = EntityForm(self.content, self, 'organizations')
        self.pages['contact'] = EntityForm(self.content, self, 'contacts')
        self.pages['employee'] = EmployeeForm(self.content, self)
        self.pages['record_entry'] = RecordForm(self.content, self)
        self.record_edit = RecordForm(self.content, self, True); self.pages['record_edit'] = self.record_edit
        self.pages['record_search'] = SearchPage(self.content, self, 'records')
        self.pages['organization_search'] = SearchPage(self.content, self, 'organizations')
        self.pages['contact_search'] = SearchPage(self.content, self, 'contacts')
        self.details_page = DetailsPage(self.content, self); self.pages['details'] = self.details_page
        self.settings = SettingsPage(self.content, self); self.pages['settings'] = self.settings
        # Page keys never change; tab text is the display name.
        page_tab = {page: field_id for field_id, (page, caption) in TAB_PAGES.items()}
        for name in ['home', 'organization', 'contact', 'record_entry', 'record_search', 'organization_search', 'contact_search', 'details', 'employee', 'settings']:
            b = NavButton(self.nav, L(page_tab[name]) if name in page_tab else 'Settings', lambda n=name: self.show(n), self.font_size)
            self.buttons[name] = b
            if name in page_tab: name_text(b.button, page_tab[name])
        self.nav.bind('<Configure>', lambda e: self.after_idle(self.layout_tabs), add='+')
    def show(self, name):
        if getattr(self, 'current', None) == 'record_edit' and name != 'record_edit': self.record_edit.reset()
        for p in self.pages.values(): p.pack_forget()
        page = self.pages[name]; page.pack(fill='both', expand=True, padx=0, pady=0)
        for n, b in self.buttons.items(): b.active(n == name)
        self.current = name; self.update_idletasks(); self.finalize_page_layout(page)
    def finalize_page_layout(self, page):
        try:
            if not page.winfo_exists() or not page.winfo_ismapped() or not isinstance(page, ScrollPage):
                return
            width = max(1, page.canvas.winfo_width()); page.canvas.itemconfigure(page.win, width=width)
            page.canvas.configure(scrollregion=page.canvas.bbox('all')); page.canvas.xview_moveto(0)
            page.sb.draw()
        except (tk.TclError, RuntimeError): pass
    def refresh_tasks(self):
        try: self.pages['home'].refresh()
        except Exception: pass
        try: self.record_edit.refresh_tasks()
        except Exception: pass
        for window in list(self.record_entry_windows):
            try:
                if window.winfo_exists() and getattr(window.form, 'edit', False): window.form.refresh_tasks()
            except Exception: pass
    def load_display_names(self):
        # NAMES and LISTS are replaced in one step each, so network threads never see a half-loaded table.
        global NAMES, LISTS, HIDDEN, HIDDEN_BUTTONS, FIELD_STYLES
        try: FIELD_STYLES = self.db.field_styles()  # Dropdown / Scroll Bar rows
        except Exception: LOG.exception('Could not read the row styles'); FIELD_STYLES = {}
        try: HIDDEN_BUTTONS = self.db.hidden_buttons()  # Page Setup
        except Exception: LOG.exception('Could not read the hidden buttons'); HIDDEN_BUTTONS = frozenset()
        try: NAMES = {k: v for k, v in self.db.display_names().items() if k in DISPLAY_DEFAULTS}
        except Exception: LOG.exception('Could not read display names'); NAMES = {}
        try: HIDDEN = self.db.hidden_fields()
        except Exception: LOG.exception('Could not read the hidden rows'); HIDDEN = frozenset()
        try: LISTS = {k: v for k, v in self.db.saved_lists().items() if k in ALL_LIST_FIELDS and v}
        except Exception: LOG.exception('Could not read the edited lists'); LISTS = {}
    def apply_lists(self):
        # Open forms offer the new choices at once.
        self.load_display_names()
        for form in list(RecordForm.instances):
            try:
                if form.winfo_exists(): form.apply_lists()
            except Exception: LOG.exception('Could not update a form after Edit Lists')
    def apply_display_names(self):
        # Reload names and update every page, window, tab and width.
        self.load_display_names(); refresh_name_bindings(); refresh_row_visibility(); self.refresh_tasks()
        apply_page_buttons()  # Page Setup (a restored backup or another template may differ)
        for form in list(RecordForm.instances):  # Dropdown / Scroll Bar rows
            try:
                if form.winfo_exists(): form.restyle()
            except Exception: LOG.exception('Could not rebuild a form after Edit Page')
        self.after(80, self.refit_trees)
        for page in [self.details_page] + [w.details_page for w in list(self.details_windows) if w.winfo_exists()]:
            try:
                page.update_title(); page._action_rows = None; page.layout_actions()
                if page.n: page.refresh()
                else: page.apply_titles()
            except Exception: pass
        for key in ('record_search', 'organization_search', 'contact_search'):
            # date names, hidden columns and filters
            try: self.pages[key].apply_hidden(); self.pages[key].refresh()
            except Exception: LOG.exception('Updating the %s page failed', key)
        try: self.update_min_width(); self.fit_record_windows()
        except Exception: pass
        try: self.finalize_page_layout(self.pages[self.current])
        except Exception: pass
    def refresh_all(self):
        self.refresh_tasks(); self.pages['record_entry'].refresh_lists(); self.record_edit.refresh_lists()
        self.pages['record_search'].refresh(); self.pages['organization_search'].refresh()
        self.pages['contact_search'].refresh(); self.pages['employee'].refresh()
        [w.form.refresh_lists() for w in list(self.record_entry_windows) if w.winfo_exists()]
    def record_moved(self, old, new):
        # A record renamed or deleted here: the Results tab and windows showing it follow to the new
        # number,
        # or are emptied / closed (typing in one gave a database error).
        views = [self.details_page] + [w.details_page for w in list(self.details_windows) if w.winfo_exists()]
        for view in views:
            if view.n != old: continue
            if new: view.open(new)
            elif view.close_command: view.close_command()
            else: view.clear_search()
    # Refresh pages once things settle (many changes arrive together).
    _refresh_scopes = frozenset()
    def refresh_deferred(self, scope='all'):
        # the lists asked for since the last refresh add up
        self._refresh_scopes = self._refresh_scopes | {scope}
        if self._refresh_job is not None:
            try: self.after_cancel(self._refresh_job)
            except Exception: pass
            self._refresh_job = None
        def run():
            self._refresh_job = None; scopes, self._refresh_scopes = self._refresh_scopes, frozenset()
            wanted = lambda *names: 'all' in scopes or bool(scopes & set(names))
            if wanted('records'): self.pages['record_search'].refresh()
            if wanted('organizations'): self.pages['organization_search'].refresh()
            if wanted('contacts'): self.pages['contact_search'].refresh()
            if wanted('employees'): self.pages['employee'].refresh()
            if wanted('organizations', 'contacts', 'employees'):
                self.pages['record_entry'].refresh_lists(); self.record_edit.refresh_lists()
                [w.form.refresh_lists() for w in list(self.record_entry_windows) if w.winfo_exists()]
        self._refresh_job = self.after_idle(run)
    def window_place(self, window, parent=None, width=None, height=None):
        # (width, height, x, y): in the middle of the parent window, title bar included, whole on its monitor
        window.update_idletasks(); parent = parent or self
        width = width or max(window.winfo_reqwidth(), window.winfo_width())
        height = height or max(window.winfo_reqheight(), window.winfo_height())
        frame = window_frame(self); owner = None
        try:
            parent = parent.winfo_toplevel()
            if parent.winfo_viewable():
                side, bar = frame
                owner = (parent.winfo_rootx() - side, parent.winfo_rooty() - bar, parent.winfo_width() + 2 * side, parent.winfo_height() + bar + side)
        except (tk.TclError, AttributeError): parent = self
        return place_window(width, height, owner, monitor_area(parent), frame)
    def center_window(self, window, parent=None, width=None, height=None):
        # the size it gets (at most the monitor's)
        width, height, x, y = self.window_place(window, parent, width, height)
        window.geometry(f'{width}x{height}+{x}+{y}')
        window._opens_at = (width, height); return width, height
    def zoom(self, e):
        self.font_size = max(10, min(34, self.font_size + (3 if e.delta > 0 else -3)))
        self.apply_zoom_fonts(); self.style_looks(); [b.scale(self.font_size) for b in self.buttons.values()]
        self.after_idle(self.apply_widget_fonts); self.after_idle(self.refresh_tasks)
        self.after_idle(self.update_min_width); self.after_idle(self.fit_record_windows); return 'break'
    def reset_zoom(self, e=None):
        self.font_size = 14; self.apply_zoom_fonts(); self.style_looks()
        [b.scale(self.font_size) for b in self.buttons.values()]; self.after_idle(self.apply_widget_fonts)
        self.after_idle(self.refresh_tasks); self.after_idle(self.update_min_width)
        self.after_idle(self.fit_record_windows); return 'break'
    def apply_widget_fonts(self, root=None):
        # Configured directly: on Windows ttk style fonts do not reach existing Entry/Combobox widgets.
        def walk(widget):
            font = look_of(own_window(widget) or self).fonts['input_font'] if LOOKS else self.input_font
            for child in widget.winfo_children():
                try:
                    if isinstance(child, (ttk.Entry, ttk.Combobox)):
                        child.configure(font=font)
                        # Make themed widgets recalculate their height.
                        child.event_generate('<Configure>')
                    elif isinstance(child, tk.Text):
                        child.configure(font=font)
                except Exception: pass
                walk(child)
        walk(root or self)
        if not LOOKS: self.option_add('*TCombobox*Listbox.font', self.input_font)
    def refit_trees(self):
        alive = []
        for owner in FIT_OWNERS:
            try:
                if owner.winfo_exists(): owner.fit_columns(); alive.append(owner)
            except tk.TclError: pass
        FIT_OWNERS[:] = alive
    def apply_zoom_fonts(self):
        self.after(80, self.refit_trees)
        window = LOOK_NOW[1]
        for look in list(LOOKS.values()) or [None]:
            if look is not None: look.use()
            self.input_font.configure(size=self.font_size)
            self.field_font.configure(size=self.font_size)
            self.heading_font.configure(size=self.font_size + 6)
            self.home_font.configure(size=self.font_size + 16)
            self.subtitle_font.configure(size=self.font_size + 3)
        if LOOKS: use_window(window)
        self.apply_widget_fonts()
    def mousewheel_page(self, event):
        # Ctrl+wheel is only for zoom.
        if event.state & 0x0004: return 'break'
        widget = start = self.winfo_containing(event.x_root, event.y_root)
        while widget is not None:
            if isinstance(widget, ScrollArea): return widget.wheel(event, start)  # resizable windows
            if isinstance(widget, LocalScrollText) and isinstance(widget.winfo_toplevel(), EntityEdit):
                return None
            if isinstance(widget, EntityEdit): return widget.fields_wheel(event)
            if isinstance(widget, EntityMergeWindow): return widget.merge_mousewheel(event)
            if isinstance(widget, NameEditorDialog): return widget.wheel(event)
            if isinstance(widget, HomePage): return widget.wheel(event)
            if isinstance(widget, ScrollPage):
                first, last = widget.canvas.yview()
                if first <= 0.0 and last >= 0.999999: return None
                step = -1 if event.delta > 0 else 1
                widget.canvas.yview_scroll(step * 3, 'units')
                return 'break'
            widget = getattr(widget, 'master', None)
    def windowed(self):
        self.state('normal'); sw, sh = screen_w(self), screen_h(self)
        self.geometry(f'{app_width(sw, sh, 0.78125)}x{default_app_height(self)}')
        self.window_mode = 'windowed'; self.settings.refresh_selection()
    def maximized(self):
        self.state('zoomed'); self.window_mode = 'fullscreen'; self.settings.refresh_selection()
    def minimize_tray(self):
        if self.tray_icon is not None: return
        try:
            icon_path = resource_path('Ariadne_Key_v1_0.ico')
            if not icon_path.is_file(): raise FileNotFoundError(f'Program icon is missing: {icon_path}')
            self.tray_events = queue.Queue()
            tray = WindowsTray(icon_path, f'{APP_NAME} v{VERSION}', self.tray_events); tray.start()
        except Exception as e: messagebox.showerror('System Tray', str(e)); return
        self.tray_icon = tray; self.tray_was_zoomed = (self.state() == 'zoomed'); self.withdraw()
        self.after(150, self.poll_tray)
    def poll_tray(self):
        # Tray clicks arrive through a queue; only this thread uses Tk.
        if self.tray_icon is None: return
        events = []
        try:
            while True: events.append(self.tray_events.get_nowait())
        except queue.Empty: pass
        if 'exit' in events: self.close_program(); return
        thread = self.tray_icon.thread
        if 'restore' in events or thread is None or not thread.is_alive():
            self.stop_tray(); self.restore_from_tray(); return
        self.after(150, self.poll_tray)
    def stop_tray(self):
        tray, self.tray_icon = self.tray_icon, None
        if tray is not None: tray.stop()
    def restore_from_tray(self):
        self.deiconify(); self.lift(); self.focus_force()
        if self.tray_was_zoomed: self.after(30, lambda: self.state('zoomed'))
        self.after_idle(lambda: self.safe_dark_titlebar(self))
    # Closes child windows, the tray and the server, then checkpoints and closes the database.
    def close_program(self):
        self.closing = True
        if self._refresh_job is not None:
            try: self.after_cancel(self._refresh_job)
            except Exception: pass
            self._refresh_job = None
        for window in list(getattr(self, 'details_windows', set())) + list(getattr(self, 'record_entry_windows', set())):
            try: window.destroy()
            except Exception: pass
        self.details_windows.clear(); self.record_entry_windows.clear()
        try: self.stop_tray()
        except Exception: pass
        if getattr(self, 'network_server', None):
            try: self.stop_server()
            except Exception: LOG.exception('Network server did not stop cleanly')
        if self._backup_job is not None:  # automatic backups
            try: self.after_cancel(self._backup_job)
            except Exception: pass
            self._backup_job = None
        if self._backup_thread is not None and self._backup_thread.is_alive():
            # a backup being made is finished first (an unfinished copy is removed next time)
            self._backup_thread.join(30)
        try: self.db.checkpoint(); self.db.c.close()
        except Exception: pass
        self.destroy()
    def finish_child_window(self, window):
        try:
            redraw_after_resize(window); watch_size(window, MONITOR[1] if MONITOR else None)
            self.follow_monitor(window)
            self.apply_titlebar(window)
            window.deiconify(); window.lift()
            window.after_idle(lambda w=window: self.safe_dark_titlebar(w))
            window.after(40, lambda w=window: self.safe_dark_titlebar(w))
            window.after(120, lambda w=window: self.safe_dark_titlebar(w))
        except Exception: pass
    def apply_titlebar(self, window):
        if os.name != 'nt' or not window.winfo_exists(): return
        try:
            window.update_idletasks(); hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
            value = ctypes.c_int(1 if self.theme_mode == 'dark' else 0)
            for attr in (20, 19):
                try:
                    ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(value), ctypes.sizeof(value))
                except Exception: pass
            title_bar_icon(hwnd)
        except Exception: pass
    def apply_dark_titlebar(self, window): self.apply_titlebar(window)
    def safe_dark_titlebar(self, window):
        try:
            if window and window.winfo_exists(): self.apply_titlebar(window)
        except (tk.TclError, RuntimeError): pass
    def schedule_titlebar(self, window):
        try: window.after_idle(lambda w=window: self.safe_dark_titlebar(w))
        except Exception: pass
    def schedule_dark_titlebar(self, window): self.schedule_titlebar(window)
def enable_windows_dpi_awareness():
    if os.name != 'nt': return
    try: ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try: ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try: ctypes.windll.user32.SetProcessDPIAware()
            except Exception: pass
if __name__ == '__main__': setup_error_log(); enable_windows_dpi_awareness(); App().mainloop()
