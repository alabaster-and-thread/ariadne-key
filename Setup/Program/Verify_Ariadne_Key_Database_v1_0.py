# Alabaster & Thread Software
# Ariadne Key: read-only database check (integrity, foreign keys, counts, non-MM/DD/YYYY dates).
# Exit code 0 when everything passed, 1 otherwise.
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
from pathlib import Path
import argparse, json, sqlite3
def scalar(c, sql): return c.execute(sql).fetchone()[0]
def default_database():
    # This script is in Ariadne_Key_Support; the database is one level up.
    here = Path(__file__).resolve().parent
    for folder in (here.parent, here):
        if (folder / 'ariadne_key.sqlite3').is_file(): return folder / 'ariadne_key.sqlite3'
    return here.parent / 'ariadne_key.sqlite3'
def main():
    ap = argparse.ArgumentParser(); ap.add_argument('database', nargs='?', default=str(default_database()))
    a = ap.parse_args(); p = Path(a.database).resolve()
    if not p.is_file(): print(f'Database not found: {p}'); raise SystemExit(1)
    # as_uri() encodes spaces, # and ? so read-only open works in any folder.
    c = sqlite3.connect(p.as_uri() + '?mode=ro', uri=True, timeout=10)
    try:
        tables = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        out = {'database': str(p), 'quick_check': scalar(c, 'PRAGMA quick_check'), 'foreign_key_problems': [tuple(r) for r in c.execute('PRAGMA foreign_key_check')]}
        for table in ('records', 'organizations', 'contacts', 'employees', 'record_details', 'tasks'):
            if table in tables: out[table] = scalar(c, f'SELECT COUNT(*) FROM {table}')
        if 'records' in tables:
            odd = [r[0] for r in c.execute('SELECT record_number FROM records WHERE COALESCE(received_date,\'\')<>\'\' AND received_date NOT GLOB \'[0-9][0-9]/[0-9][0-9]/[0-9][0-9][0-9][0-9]\'')]
            out['received_dates_not_MM_DD_YYYY'] = odd[:50]
        out['passed'] = out['quick_check'] == 'ok' and not out['foreign_key_problems']
        print(json.dumps(out, indent=2)); raise SystemExit(0 if out['passed'] else 1)
    except sqlite3.DatabaseError as e:
        print(f'{p.name} could not be read as a database: {e}'); raise SystemExit(1)
    finally: c.close()
if __name__ == '__main__': main()
