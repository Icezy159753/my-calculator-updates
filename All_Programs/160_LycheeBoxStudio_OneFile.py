r"""Lychee Box Studio: the whole program, and its tests, in ONE Python file.

    python LycheeBoxStudio_OneFile.py              start the program (asks to pip-install missing packages)
    python LycheeBoxStudio_OneFile.py --install    install / update the required packages
    python LycheeBoxStudio_OneFile.py --check      load every section of the program and report
    python LycheeBoxStudio_OneFile.py --test       run the tests in this file (Lychee is not needed)
    python LycheeBoxStudio_OneFile.py --test test_rules test_queue -v      only these, every test named
    python LycheeBoxStudio_OneFile.py --build-exe  run the tests, then build dist\LycheeBoxStudio.exe

HOW THIS FILE IS ORGANISED
    1. This loader (up to "END OF LOADER").
    2. The program, one section per module, in this order:
           app_info, errors, rules, clipboard, posted_input, background, single_instance,
           setting_file, run_report, work_queue, lychee_ui, ui_kit, log_view, item_model,
           workbench, numeric_view, queue_view, main
    3. The tests: test_data (the .xlsx files the tests read, as base64), then one section per
       test module:
           test_clipboard, test_copy_watch, test_fill_again, test_item_model, test_kept_queue,
           test_lookups, test_notify, test_numeric, test_numeric_model, test_one_window,
           test_open_item, test_paste_quiet, test_queue, test_real_keyboard, test_result_text,
           test_rules, test_run_modes, test_run_or_queue, test_run_reading, test_run_report,
           test_setting_file, test_sizes, test_theme, test_work_meanwhile

    A section starts with a line of the form  "# ====== MODULE: <name> ======"  and is one
    module: what a file <name>.py would hold. Up to 1.23.8 the program was such files; since
    1.23.9 this file is its only source.

    The loader runs every section as its own module (its own globals), exactly like separate
    .py files: `import rules`, `from lychee_ui import Lychee` … keep working, names never
    clash, and a section is only compiled when something imports it (starting the program
    never compiles the tests). Tracebacks show the real line numbers of this file.

DEVELOPING IN THIS FILE
    - Edit a section like a normal module. Do not remove or reword the section header lines.
    - A new module: add a header line and the code below it, before "END OF MODULES". A
      section whose name starts with test_ is a test module and is run by --test.
    - The version number is VERSION in the app_info section.
    - Run --test after a change, --build-exe for a new exe. The exe carries this file as data
      and loads its sections the same way.
    - The tests never touch Lychee. A run against a real Lychee project is the user's to do.

NEEDS
    Windows, Lyche-Epoch, Python 3.10 or newer with: PyQt6, pywinauto==0.6.9, pywin32, comtypes.
    For --build-exe also: pyinstaller.
"""
import importlib as _importlib
import importlib.abc as _abc
import importlib.util as _util
import os as _os
import re as _re
import subprocess as _subprocess
import sys as _sys
from pathlib import Path as _Path

FROZEN = getattr(_sys, 'frozen', False)  # running as the exe built with --build-exe
SINGLE_FILE = _Path(__file__).resolve()
if FROZEN and not SINGLE_FILE.exists():  # the exe carries this file as data (see --build-exe)
    SINGLE_FILE = _Path(getattr(_sys, '_MEIPASS', '.')) / SINGLE_FILE.name
TITLE = 'Lychee Box Studio'
PACKAGES = {'PyQt6': 'PyQt6>=6.6,<7', 'pywinauto': 'pywinauto==0.6.9', 'win32api': 'pywin32>=306',
            'comtypes': 'comtypes>=1.4,<2'}
BUILD_PACKAGE = 'pyinstaller>=6.10,<7'

_HEADER = _re.compile(r'^# ====== MODULE: ([A-Za-z_]\w*) ======$', _re.M)
_END_OF_MODULES = '\n# ====== END OF MODULES ======\n'
_sections = {}


def sections():
    """{module name: (source, its first line number in this file)}, in the file's order."""
    if not _sections:
        text = SINGLE_FILE.read_text(encoding='utf-8')
        end = text.index(_END_OF_MODULES)
        headers = list(_HEADER.finditer(text, 0, end))
        for index, header in enumerate(headers):
            start = header.end() + 1
            stop = headers[index + 1].start() if index + 1 < len(headers) else end + 1
            _sections[header.group(1)] = (text[start:stop], text.count('\n', 0, start) + 1)
    return _sections


def is_test(name):
    return name.startswith('test_')


def program_sources():
    """{module name: source} of the program's own sections (the tests left out)."""
    return {name: source for name, (source, _) in sections().items() if not is_test(name)}


class _SectionImporter(_abc.MetaPathFinder, _abc.Loader):
    """Serves `import <section name>` from this file; a section runs as an ordinary module.
    It is asked first, so a rules.py lying beside this file is never the one imported."""
    def find_spec(self, fullname, path=None, target=None):
        if fullname in sections():
            return _util.spec_from_loader(fullname, self, origin=str(SINGLE_FILE))
        return None

    def create_module(self, spec):
        return None

    def exec_module(self, module):
        source, line = sections()[module.__name__]
        module.__file__ = str(SINGLE_FILE)
        # Blank lines in front: the code's line numbers are the ones of this file.
        exec(compile('\n' * (line - 1) + source, str(SINGLE_FILE), 'exec', dont_inherit=True),
             module.__dict__)


def _missing(packages=PACKAGES):
    return [package for module, package in packages.items() if _util.find_spec(module) is None]


def _ask(text, question=False):
    print(text)
    try:
        import ctypes
        flags = 0x24 if question else 0x40  # YESNO|QUESTION or INFORMATION
        return ctypes.windll.user32.MessageBoxW(None, text, TITLE, flags) in (1, 6)
    except Exception:
        return not question


def _pip(packages):
    command = [_sys.executable, '-m', 'pip', 'install', *packages]
    print('>', ' '.join(command))
    console = _sys.stdout is None or 'pythonw' in _sys.executable.lower()
    return _subprocess.call(command, creationflags=_subprocess.CREATE_NEW_CONSOLE if console else 0)


def _ensure_packages():
    missing = _missing()
    if not missing:
        return
    if not _ask(f'{TITLE} ต้องใช้แพ็กเกจ: ' + ', '.join(missing)
                + '\n\nติดตั้งตอนนี้เลยไหม (pip install)?', True):
        raise SystemExit(1)
    if _pip(missing) != 0 or _missing():
        _ask('ติดตั้งไม่สำเร็จ ลองรันเอง:\n' + _sys.executable + ' -m pip install ' + ' '.join(missing))
        raise SystemExit(1)


def _quiet():
    import warnings
    warnings.simplefilter('ignore')  # pywinauto says which COM threading mode it took


def _check():
    """Import every section of the program (no window is opened) and report."""
    _quiet()
    names = list(program_sources())
    for name in names:
        module = _importlib.import_module(name)
        print(f'  ok  {name} ({len(vars(module))} names)')
    tests = sum(is_test(name) for name in sections()) - 1
    print(f'{len(names)} sections OK · {TITLE} {_importlib.import_module("app_info").VERSION}'
          f' · {tests} test modules (run them with --test)')
    return 0


def _run_tests(args):
    """Run the test sections: all of them, or the ones named. -v names every test."""
    import unittest
    _quiet()
    names = sorted(name for name in sections() if is_test(name) and name != 'test_data')
    chosen = [arg for arg in args if not arg.startswith('-')]
    unknown = [name for name in chosen if name not in names]
    if unknown:
        raise SystemExit('ไม่มีชุดทดสอบชื่อ ' + ', '.join(unknown) + '\nที่มี: ' + ', '.join(names))
    suite = unittest.TestSuite()
    for name in chosen or names:
        suite.addTests(unittest.defaultTestLoader.loadTestsFromModule(_importlib.import_module(name)))
    runner = unittest.TextTestRunner(verbosity=2 if '-v' in args else 1, warnings='ignore')
    return 0 if runner.run(suite).wasSuccessful() else 1


def _hidden_imports():
    """Every module the program's sections import. PyInstaller cannot see them: the
    sections are read from this file as text when the exe runs."""
    import ast
    found = set()
    for source in program_sources().values():
        for node in ast.walk(ast.parse(source)):
            if isinstance(node, ast.Import):
                found.update(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom) and node.module and not node.level:
                found.add(node.module)
                for alias in node.names:  # `from xml.etree import ElementTree`: a module too
                    try:
                        if _util.find_spec(f'{node.module}.{alias.name}') is not None:
                            found.add(f'{node.module}.{alias.name}')
                    except (ImportError, AttributeError, ValueError):
                        pass
    return sorted(found - set(sections()))


def _render_icon(path):
    from PyQt6.QtGui import QGuiApplication

    from ui_kit import logo_icon
    app = QGuiApplication(_sys.argv[:1])
    path.parent.mkdir(parents=True, exist_ok=True)
    if not logo_icon().pixmap(256, 256).save(str(path), 'ICO'):
        raise SystemExit(f'บันทึกไอคอน {path} ไม่สำเร็จ')
    del app


def _build_exe():
    """dist\\LycheeBoxStudio.exe. This file goes inside as data: the loader reads its
    sections from there. The tests run first, and nothing is built when one fails."""
    if _util.find_spec('PyInstaller') is None:
        raise SystemExit('ต้องติดตั้ง PyInstaller ก่อน:  ' + _sys.executable
                         + f' -m pip install "{BUILD_PACKAGE}"')
    print('==> Run tests', flush=True)
    if _subprocess.call([_sys.executable, str(SINGLE_FILE), '--test']) != 0:
        raise SystemExit('ชุดทดสอบไม่ผ่าน จึงไม่ได้สร้าง exe')
    print('==> Generate UIA bindings', flush=True)
    _quiet()
    _importlib.import_module('pywinauto')  # writes comtypes.gen, which the exe must carry
    here = SINGLE_FILE.parent
    work = here / 'build'
    print('==> Render icon', flush=True)
    _render_icon(work / 'app.ico')
    command = [_sys.executable, '-m', 'PyInstaller', '--noconfirm', '--clean', '--log-level', 'WARN',
               '--onefile', '--windowed', '--noupx', '--name', 'LycheeBoxStudio',
               '--icon', str(work / 'app.ico'), '--add-data', f'{SINGLE_FILE}{_os.pathsep}.',
               '--collect-submodules', 'comtypes.gen', '--hidden-import', 'comtypes.stream',
               '--exclude-module', 'tkinter', '--distpath', str(here / 'dist'),
               '--workpath', str(work), '--specpath', str(work)]
    for module in _hidden_imports():
        command += ['--hidden-import', module]
    # The sections come from this file alone: a rules.py lying beside it is not packed. Nor
    # is unittest, which only the tests use.
    for module in [*sections(), 'unittest']:
        command += ['--exclude-module', module]
    command.append(str(SINGLE_FILE))
    print('==> Package exe', flush=True)
    code = _subprocess.call(command)
    exe = here / 'dist' / 'LycheeBoxStudio.exe'
    if code == 0 and exe.exists():
        print(f'Built {exe} ({exe.stat().st_size / 2 ** 20:.1f} MB)')
    return code


def _main():
    _sys.modules.setdefault('onefile', _sys.modules[__name__])  # sections reach the loader by this name
    _sys.meta_path.insert(0, _SectionImporter())
    args = _sys.argv[1:]
    if FROZEN or not args:
        if not FROZEN:
            _ensure_packages()
        return _importlib.import_module('main').main()
    if args[0] == '--install':
        return _pip(['--upgrade', *PACKAGES.values()])
    if args[0] == '--check':
        return _check()
    if args[0] == '--test':
        return _run_tests(args[1:])
    if args[0] == '--build-exe':
        return _build_exe()
    print(__doc__)
    return 2


if __name__ == '__main__':
    raise SystemExit(_main())
raise ImportError('LycheeBoxStudio_OneFile.py is a program: run it, do not import it')
# ============================== END OF LOADER ==============================
# Everything below is loaded section by section by the loader above (never run top to bottom).

# ====== MODULE: app_info ======
APP_NAME = 'Lychee Box Studio'
APP_ID = 'LycheeBoxStudio'
VERSION = '1.23.9'

# ====== MODULE: errors ======
class WorkflowError(RuntimeError):
    """Lychee showed something the workflow did not expect; stop safely."""


class Cancelled(WorkflowError):
    """The user asked the workflow to stop."""


class UnsupportedItem(ValueError):
    """The item cannot get a Box (wrong scale, unexpected weights, ...)."""

# ====== MODULE: rules ======
"""Pure rules for reading Lychee tables and building Box definitions."""
import re
from collections import Counter
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation

from errors import UnsupportedItem

ID_RE = re.compile(r'[A-Za-z][A-Za-z0-9_]*')
ITEM_TYPES = frozenset({
    'SA', 'LOOP(SA)', 'MA', 'LOOP(MA)', 'NUMERIC', 'TEXT', 'OPEN-ENDED',
    'LOOP(TEXT)', 'LOOP(NUMERIC)',
})
BOX_TYPES = frozenset({'SA', 'LOOP(SA)'})
NUMERIC_TYPES = frozenset({'NUMERIC', 'LOOP(NUMERIC)'})
KIND_LABELS = {'SA': 'SA', 'LOOP(SA)': 'Loop SA', 'NUMERIC': 'Numeric',
               'LOOP(NUMERIC)': 'Loop Numeric'}
SCALES = (5, 7, 10)
CODED_SUFFIX = '_C'  # S1 -> S1_C: the item Categorize makes from a Numeric item
KEY_PREFIX = 'key'   # KEY1 …: respondent keys, typed Numeric by Lychee but not questions
CODED_LIMIT = 300    # more answered values than this are not turned into codes


@dataclass(frozen=True)
class Item:
    id: str
    kind: str
    label: str
    row: int
    column: int

    @property
    def target(self) -> str:
        return f'{self.id}BOX'

    @property
    def kind_label(self) -> str:
        return KIND_LABELS.get(self.kind, self.kind)

    @property
    def coded(self) -> str:
        """The id of the coded item made from a Numeric item."""
        return f'{self.id}{CODED_SUFFIX}'


@dataclass(frozen=True)
class Mode:
    """What a run does to one item (the scale chosen for it in the item list).

    `weights`: 'code' keeps the old rule (Weight = score code; blanks are filled, an item
    whose Weight differs is skipped); 'asc' 1..n, 'desc' n..1 and 'mid' -k..+k are the Just
    right weights, written over whatever is there. `box`: also build the xxBOX item.
    `low_good`: Top Box is the low codes. `short` is the note beside the name in the menu.
    """
    key: str
    name: str
    short: str
    detail: str
    weights: str = 'code'
    box: bool = True
    low_good: bool = False


MODES = {mode.key: mode for mode in (
    Mode('high', 'มากดี', 'Box · TB สูง', 'Box · TB = คะแนนสูง เช่น 5, 4|5 · Weight = รหัส'),
    Mode('low', 'น้อยดี', 'Box · TB ต่ำ', 'Box · TB = คะแนนต่ำ เช่น 1, 1|2 · Weight = รหัส',
         low_good=True),
    Mode('jr_high', 'JR มากดี', '1 2 3 4 5', 'ใส่ Weight 1 2 3 4 5 อย่างเดียว', 'asc', False),
    Mode('jr_low', 'JR น้อยดี', '5 4 3 2 1', 'ใส่ Weight 5 4 3 2 1 อย่างเดียว', 'desc', False, True),
    Mode('jr_mid', 'JR -2…+2', '-2 -1 0 1 2', 'ใส่ Weight -2 -1 0 1 2 อย่างเดียว', 'mid', False),
    Mode('jr_high_box', 'JR มากดี+T2B', '1 2 3 4 5', 'Weight 1 2 3 4 5 + Box (TB = คะแนนสูง)', 'asc'),
    Mode('jr_low_box', 'JR น้อยดี+T2B', '5 4 3 2 1', 'Weight 5 4 3 2 1 + Box (TB = คะแนนต่ำ)',
         'desc', True, True),
    Mode('jr_mid_box', 'JR -2…+2+T2B', '-2 -1 0 1 2', 'Weight -2 -1 0 1 2 + Box (T2B = 4|5)', 'mid'),
)}
DEFAULT_MODE = 'high'


def _scale_text(text):
    """A scale as it may be typed in a file: spaces, letter case and the kind of dots or
    dash make no difference ('JR -2…+2' is also 'jr -2...+2')."""
    text = re.sub(r'\s+', '', str(text)).casefold()
    return re.sub(r'\.{2,}|…', '..', text).replace('−', '-').replace('–', '-')


SCALE_KEYS = {_scale_text(text): mode.key for mode in MODES.values() for text in (mode.key, mode.name)}


def scale_key(text):
    """The key in MODES of a scale given by its name or its key; None when it is neither."""
    return SCALE_KEYS.get(_scale_text(text))


def mode_weights(weights: str, scale: int) -> tuple[int, ...]:
    """The Weight of codes 1..scale for a mode's `weights` rule."""
    if weights in ('code', 'asc'):
        return tuple(range(1, scale + 1))
    if weights == 'desc':
        return tuple(range(scale, 0, -1))
    if scale % 2 == 0:
        raise UnsupportedItem(f'สเกล {scale} คะแนนไม่มีจุดกึ่งกลาง จึงใส่ Weight แบบ -2…+2 ไม่ได้')
    return tuple(range(-(scale // 2), scale // 2 + 1))


@dataclass(frozen=True)
class WeightPlan:
    scale: int
    valid: tuple[int, ...]
    first_row: int
    needs_fill: bool
    target: tuple[int, ...] = ()   # the Weight to write for codes 1..scale
    previous: tuple[str, ...] = ()  # the Weight cells as they were


def cell(row, index) -> str:
    return row[index].strip() if index < len(row) else ''


def box_size(scale: int) -> int:
    return 2 if scale == 5 else 3


def boxes(scale: int, low_good: bool = False) -> list[tuple[str, tuple[int, ...]]]:
    """Box names and codes, in the order of their rows in Categorize: the Top Boxes (TB,
    T2B, T3B), then the Bottom ones (BB, B2B, B3B). Top Box is the good end (high codes, or
    low codes if `low_good`)."""
    if scale not in SCALES:
        raise ValueError(f'รองรับเฉพาะสเกล 5, 7 และ 10 คะแนน (พบ {scale})')
    count = box_size(scale)

    def low(n):
        return tuple(range(1, n + 1))

    def high(n):
        return tuple(range(scale - n + 1, scale + 1))

    bad, good = (high, low) if low_good else (low, high)
    bottom = [('BB' if n == 1 else f'B{n}B', bad(n)) for n in range(1, count + 1)]
    top = [('TB' if n == 1 else f'T{n}B', good(n)) for n in range(1, count + 1)]
    return top + bottom


def parse_catalog(rows, kinds=BOX_TYPES):
    """Return ({id.casefold(): Item} for the item types in `kinds` (SA / Loop SA unless
    said otherwise), {every item id casefolded})."""
    items = {}
    all_ids = set()
    for row_index, row in enumerate(rows):
        for col in range(1, len(row)):
            item_id = row[col - 1].strip()
            kind = row[col].strip().replace(' ', '').upper()
            if kind not in ITEM_TYPES or not ID_RE.fullmatch(item_id):
                continue
            all_ids.add(item_id.casefold())
            if kind in kinds:
                items[item_id.casefold()] = Item(item_id, kind, cell(row, col + 1),
                                                 row_index, col - 1)
    return items, all_ids


def numeric_catalog(rows):
    """Item Definition > Item List: ({id.casefold(): the Numeric / Loop Numeric items to
    offer for coding}, {every item id casefolded}). Key items (KEY1 …) are left out: they
    are not listed and their answers are never read."""
    items, all_ids = parse_catalog(rows, NUMERIC_TYPES)
    return {key: item for key, item in items.items()
            if not key.startswith(KEY_PREFIX)}, all_ids


@dataclass(frozen=True)
class CodeRange:
    first: str   # 'code label' of the first scale code
    last: str    # 'code label' of the last scale code
    count: int   # number of scale (Valid) codes, or of all codes when none is marked Valid
    detail: str  # every code, one per line, for a tooltip


def code_range(category_rows) -> CodeRange:
    """First and last answer code of an Edit Item category table ([(grid_row, cells), ...]).

    The Valid rows are the scale, so the range is taken from them; NA rows such as
    'Don't know' come after the scale and are left out of the range (but kept in `detail`).
    """
    rows = [row for _, row in category_rows]
    valid = [r for r in rows if cell(r, 3).upper() == 'VALID'] or rows

    def text(row):
        return ' '.join(f'{cell(row, 0)} {cell(row, 1)}'.split())

    detail = '\n'.join(text(r) + ('' if cell(r, 3).upper() == 'VALID' else f'  ({cell(r, 3)})')
                       for r in rows)
    return CodeRange(text(valid[0]), text(valid[-1]), len(valid), detail)


def parse_category_list(rows):
    """Item Definition > Category Detail List copied as one table.

    Returns (SA / Loop SA items in project order, every item id casefolded,
    {item id casefold: CodeRange}). Loop children ('B2(1)') are not items of their own,
    and an xxBOX item made by an earlier run is not offered as an item to box again.
    """
    found, all_ids = [], set()
    for row in rows:
        item_id = cell(row, 0)
        if cell(row, 2).casefold() != 'item' or not ID_RE.fullmatch(item_id):
            continue
        all_ids.add(item_id.casefold())
        kind = cell(row, 1).replace(' ', '').upper()
        if kind in BOX_TYPES:
            head, _, rest = cell(row, 4).partition(' ')
            label = rest if head.casefold() == item_id.casefold() and rest else cell(row, 4)
            found.append((item_id, kind, label))
    items = [Item(item_id, kind, label, index, 0)
             for index, (item_id, kind, label) in enumerate(
                 (i for i in found if not (i[0].casefold().endswith('box')
                                           and i[0][:-3].casefold() in all_ids)))]
    return items, all_ids, category_details(rows)


def category_details(rows) -> dict:
    """Item Definition > Category Detail List copied as one table: {item id casefold: CodeRange}.

    Columns: Item ID, Item Type, Item/Category, code, label, ..., [7] category type
    (blank for Valid, 'NA'). Items without coded categories (e.g. Numeric, Text) are left out.
    """
    grouped = {}
    for row in rows:
        if cell(row, 2).casefold() == 'category' and cell(row, 3):
            grouped.setdefault(cell(row, 0).casefold(), []).append(
                (0, [cell(row, 3), cell(row, 4), '', cell(row, 7) or 'VALID']))
    return {item_id: code_range(categories) for item_id, categories in grouped.items()}


def _same_number(text: str, number: int) -> bool:
    try:
        return float(text) == number
    except ValueError:
        return False


def plan_weights(category_rows, weights: str = 'code') -> WeightPlan:
    """Check an Edit Item category table given as [(grid_row, cells), ...] and say which
    Weight to write (see Mode.weights). 'code' never changes a Weight that is there."""
    rows = [row for _, row in category_rows]
    valid = [int(cell(r, 0)) for r in rows if cell(r, 3).upper() == 'VALID']
    scale = len(valid)
    if scale not in SCALES or valid != list(range(1, scale + 1)):
        raise UnsupportedItem(f'รหัสคะแนน Valid ไม่ใช่ 1–5, 1–7 หรือ 1–10 ({valid})')
    target = mode_weights(weights, scale)
    for r in rows:
        weight = cell(r, 2)
        if not weight:
            continue
        if cell(r, 3).upper() != 'VALID':
            raise UnsupportedItem('มี Weight เดิมซึ่งต่างจากคะแนนหรือมี Weight ที่ NA'
                                  if weights == 'code' else 'มี Weight ที่แถว NA')
        if weights == 'code' and not _same_number(weight, int(cell(r, 0))):
            raise UnsupportedItem('มี Weight เดิมซึ่งต่างจากคะแนนหรือมี Weight ที่ NA')
    score_rows = [index for index, r in category_rows if cell(r, 3).upper() == 'VALID']
    first = category_rows[0][0]
    if score_rows != list(range(first, first + scale)):
        raise UnsupportedItem('แถวคะแนน Valid ไม่ได้อยู่ติดกันที่ต้นตาราง')
    previous = tuple(cell(r, 2) for r in rows[:scale])
    needs_fill = not all(_same_number(old, new) for old, new in zip(previous, target))
    return WeightPlan(scale, tuple(valid), score_rows[0], needs_fill, target, previous)


def _condition_re(item_id):
    return re.compile(re.escape(item_id) + r'(\s*=\s*)(\d+(?:(\s*\|\s*)\d+)*)', re.I)


def visible_condition(item_id: str, value: str) -> tuple[int, ...]:
    found = _condition_re(item_id).fullmatch(value.strip())
    if found:
        return tuple(int(code) for code in found[2].split('|'))
    return ()


def derive_condition(item_id: str, template: str, codes) -> str:
    """Write `codes` in the same style as a condition TOPBOX produced."""
    found = _condition_re(item_id).fullmatch(template.strip())
    if not found:
        raise ValueError(f'อ่านรูปแบบเงื่อนไข {template!r} ไม่ได้')
    head = template.strip()[:found.start(1)]
    separator = found[3] or '|'
    return head + found[1] + separator.join(map(str, codes))


def box_conditions(item_id: str, scale: int, known: dict, low_good: bool = False) -> list[str]:
    """Conditions for every Box of `scale`, reusing TOPBOX text where it exists.

    `known` maps code tuples to the condition text Lychee wrote in Categorize.
    Missing ones (e.g. 1|2 on a 7-point scale) follow the style of TOPBOX's own.
    """
    templates = [text for codes, text in known.items() if len(codes) > 1]
    if not templates:
        raise ValueError('ไม่พบเงื่อนไขหลายคะแนนจาก TOPBOX')
    result = []
    for _, codes in boxes(scale, low_good):
        text = known.get(codes) or derive_condition(item_id, templates[0], codes)
        if visible_condition(item_id, text) != codes:
            raise ValueError(f'เงื่อนไข {text!r} ไม่ตรงกับ {codes}')
        result.append(text)
    return result


@dataclass(frozen=True)
class Answers:
    """The values respondents gave to a Numeric item, read from Raw Data."""
    values: tuple[str, ...]  # distinct values, ascending, written as plain numbers
    counts: tuple[int, ...]  # respondents per value (a Loop item: answers, in all its sub items)
    blank: int = 0           # cells without an answer (a Loop item: respondents without any)
    subs: int = 0            # a Loop item: the sub items the answers were counted over

    @property
    def answered(self) -> int:
        return sum(self.counts)

    @property
    def span(self) -> str:
        if not self.values:
            return ''
        return self.values[0] if len(self.values) == 1 else f'{self.values[0]}–{self.values[-1]}'


def plain_number(text: str) -> str:
    """'25.0' -> '25', '1.50' -> '1.5'. ValueError when `text` is not a plain number."""
    try:
        number = Decimal(text.strip())
    except InvalidOperation:
        raise ValueError(text) from None
    if not number.is_finite():
        raise ValueError(text)
    if number == number.to_integral_value():
        return str(int(number))
    return format(number.normalize(), 'f')


def raw_column(rows, item_id: str):
    """The cells under the heading `item_id` in a Raw Data grid copied with its heading row
    (item ids, or labels that start with the id); None when no column is headed so. Raw
    Data adds each displayed item at the right, so the last such column is the newest."""
    if not rows:
        return None
    key = item_id.casefold()
    hits = [index for index, head in enumerate(rows[0])
            if head.casefold().split(maxsplit=1)[:1] == [key]]
    if not hits:
        return None
    return [cell(row, hits[-1]) for row in rows[1:]]


def answered_values(item_id: str, cells) -> Answers:
    """Count the answers in one Raw Data column (`cells`: its cells top to bottom, without
    the heading; None: the column was not found). Blanks are respondents without an
    answer. Any other text means the column is not numbers."""
    if cells is None:
        raise UnsupportedItem(f'ไม่พบคอลัมน์ {item_id} ใน Raw Data')
    cells = [value.strip() for value in cells]
    counts, blank = Counter(), 0
    for value in cells:
        if not value:
            blank += 1
            continue
        try:
            counts[plain_number(value)] += 1
        except ValueError:
            raise UnsupportedItem(f'Raw Data มีค่าที่ไม่ใช่ตัวเลข ({value[:30]!r})') from None
    values = tuple(sorted(counts, key=Decimal))
    return Answers(values, tuple(counts[value] for value in values), blank)


def raw_columns(rows, item_id: str):
    """The columns of `item_id` in a Raw Data grid copied with its heading row, each as its
    cells top to bottom: its one column, or for a Loop item one per sub item (Raw Data heads
    them 'P1_1(1)', 'P1_1(2)' …: seen live, 71 of them for one Display of P1_1). None when
    the grid has no column of the item."""
    own = raw_column(rows, item_id)
    if own is not None:
        return [own]
    if not rows:
        return None
    sub = re.compile(re.escape(item_id) + r'\((\d+)\)', re.I)
    hits = {}
    for index, head in enumerate(rows[0]):
        found = sub.fullmatch(head.split(maxsplit=1)[0]) if head.strip() else None
        if found:
            hits[int(found[1])] = index  # displayed twice: the newest is at the right
    if not hits:
        return None
    return [[cell(row, index) for row in rows[1:]] for _, index in sorted(hits.items())]


def answered_in(item_id: str, columns) -> Answers:
    """Count the answers of an item over its Raw Data `columns` (raw_columns). A Loop item
    has one list of Codes for all its sub items, so their answers are counted together:
    every value answered in any sub item becomes a Code."""
    if columns is None:
        raise UnsupportedItem(f'ไม่พบคอลัมน์ {item_id} ใน Raw Data')
    if len(columns) == 1:
        return answered_values(item_id, columns[0])
    counts = Counter()
    for cells in columns:
        found = answered_values(item_id, cells)
        counts.update(dict(zip(found.values, found.counts)))
    people = max(len(cells) for cells in columns)
    silent = sum(1 for row in range(people)
                 if not any(row < len(cells) and cells[row].strip() for cells in columns))
    values = tuple(sorted(counts, key=Decimal))
    return Answers(values, tuple(counts[value] for value in values), silent, len(columns))


def unit_text(text: str) -> str:
    """The Type the user typed (ปี, บาท, คน), on one line with single spaces."""
    return ' '.join(str(text or '').split())


def coded_rows(item_id: str, answers: Answers, unit: str, limit: int = CODED_LIMIT):
    """[(category label, condition)] of the coded item: one row per answered value, in
    ascending order, e.g. ('25 ปี', 'S1=25'). Lychee numbers the rows 1, 2, 3 … itself."""
    unit = unit_text(unit)
    if not unit:
        raise UnsupportedItem('ยังไม่ได้ใส่ Type')
    if not answers.values:
        raise UnsupportedItem('ไม่มีคำตอบที่เป็นตัวเลขใน Raw Data')
    if len(answers.values) > limit:
        raise UnsupportedItem(f'มีค่าที่ตอบ {len(answers.values)} ค่า เกิน {limit} ค่าที่โปรแกรมแตก Code ให้')
    return [(f'{value} {unit}', f'{item_id}={value}') for value in answers.values]

# ====== MODULE: clipboard ======
"""Windows clipboard helpers, including a best-effort save/restore of all formats."""
import ctypes
import struct
import time

import win32clipboard
import win32con
import win32process

from errors import WorkflowError

CF_HDROP = 15
CF_LOCALE = 16
# Handle-based or owner-managed formats cannot be copied as bytes.
SKIP_FORMATS = {
    win32con.CF_BITMAP, win32con.CF_METAFILEPICT, win32con.CF_PALETTE,
    win32con.CF_ENHMETAFILE, 0x0080, 0x0082, 0x0083, 0x008E,
}
# Windows synthesizes these from CF_UNICODETEXT.
SYNTHESIZED_TEXT = {win32con.CF_TEXT, win32con.CF_OEMTEXT, CF_LOCALE}
# OLE bookkeeping formats point at the source application's live object.
OLE_FORMATS = {
    'DataObject', 'Ole Private Data', 'Object Descriptor', 'Link Source Descriptor',
    'Embed Source', 'Link Source', 'Embedded Object', 'OwnerLink', 'ObjectLink', 'Native',
}
MAX_FORMAT_BYTES = 64 * 1024 * 1024
# What a grid of Lychee copied is read only after the clipboard has been left alone for this
# long. Lychee (WPF) puts its copy on the clipboard in two steps, and tries the second one
# again every 100 ms when the clipboard is busy; a program that opens the clipboard between
# the two and asks for the text holds it open until Lychee gives up, and Lychee then shows
# "OpenClipboard Failed (CLIPBRD_E_CANT_OPEN)" in a SpreadsheetGear box. Measured with a WPF
# copy standing in for Lychee, beside the remote-desktop programs that watch the clipboard:
# reading every 20 ms failed 40 of 140 copies, reading after .05 s of quiet 1 of 80, after
# .15 s of quiet 0 of 200.
COPY_QUIET = .15


def clipboard_sequence():
    """A number that changes whenever the clipboard's content does. Asking for it does not
    open the clipboard."""
    return ctypes.windll.user32.GetClipboardSequenceNumber()


def clipboard_open():
    """Whether a program has the clipboard open right now. Does not open it."""
    return bool(ctypes.windll.user32.GetOpenClipboardWindow())


def clipboard_owner_pid():
    """The process that put the present content on the clipboard, by the window that owns
    the clipboard; None when no window owns it (a program that put it there without one, as
    this program does, or one that has closed). Does not open the clipboard."""
    owner = ctypes.windll.user32.GetClipboardOwner()
    if not owner:
        return None
    try:
        return win32process.GetWindowThreadProcessId(owner)[1] or None
    except Exception:  # the window has just gone
        return None


# The clipboard is the user's, and in BG mode they go on using it while a run borrows it.
# The sequence number after the program's own last use tells whose content is there now:
# still that number, the program's (a value it pasted, a grid it had Lychee copy); another
# number, something the user has copied since.
_own = [None]


def note_own_clipboard():
    """What is on the clipboard now is the program's own doing."""
    _own[0] = clipboard_sequence()


def forget_own_clipboard():
    _own[0] = None


def clipboard_is_own():
    return _own[0] is not None and clipboard_sequence() == _own[0]


class CopyWatch:
    """Tells when what another program is copying may be read, without touching the
    clipboard before that: made before the copy is asked for; ready() once the content has
    changed and then nobody has changed or opened it for `quiet` seconds."""

    def __init__(self, quiet=COPY_QUIET, clock=None):
        self.quiet, self.clock = quiet, clock or time.monotonic
        self.start = self.seen = clipboard_sequence()
        self.since = None

    def ready(self):
        now = clipboard_sequence()
        if now == self.start:
            return False
        if now != self.seen or clipboard_open():
            self.seen, self.since = now, self.clock()
            return False
        return self.clock() - self.since >= self.quiet

    def again(self):
        """What was copied was of no use: wait for the next change."""
        self.start = self.seen


# What the program puts on the clipboard is pasted into a grid of Lychee only after the
# programs that watch the clipboard have had their look at it. A real run in BG stopped at
# the 9th of 10 items with "OpenClipboard Failed (CLIPBRD_E_CANT_OPEN)" in a SpreadsheetGear
# box: the grid's paste, sent right after the text was put there, found the clipboard busy.
# Measured on that machine (30 texts put, nothing of Lychee touched): a remote-desktop
# program opened the clipboard .7 to 24 ms after the text was put, and the clipboard history
# of Windows about 205 ms after; each held it for under 1 ms that time. Which of them held
# it in that run, and for how long, is not known.
PASTE_SETTLE = .3


class PasteWatch:
    """Tells when what the program has just put on the clipboard may be pasted by another
    program: made right after putting it there; ready() once `settle` seconds have passed
    and nobody has had the clipboard open for `quiet` seconds. Never opens the clipboard.
    A program that opens it without a window is not seen (GetOpenClipboardWindow)."""

    def __init__(self, settle=PASTE_SETTLE, quiet=COPY_QUIET, clock=None):
        self.settle, self.quiet, self.clock = settle, quiet, clock or time.monotonic
        self.mine = clipboard_sequence()
        self.put = self.free = self.clock()

    def replaced(self):
        """Another program has put something else on the clipboard since."""
        return clipboard_sequence() != self.mine

    def ready(self):
        now = self.clock()
        if clipboard_open():
            self.free = now
            return False
        return now - self.put >= self.settle and now - self.free >= self.quiet


def open_clipboard():
    for _ in range(40):
        try:
            win32clipboard.OpenClipboard()
            return
        except Exception:
            time.sleep(.025)
    raise WorkflowError('เปิด Clipboard ไม่ได้ กรุณาปิดโปรแกรมที่ล็อก Clipboard')


def clipboard_text(value=None):
    """The text on the clipboard; or put `value` there (noted as the program's own)."""
    open_clipboard()
    try:
        if value is not None:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(value, win32con.CF_UNICODETEXT)
        elif win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
            return win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()
    if value is not None:
        note_own_clipboard()
    return None


def _formats():
    found = []
    fmt = 0
    while True:
        fmt = win32clipboard.EnumClipboardFormats(fmt)
        if not fmt:
            return found
        found.append(fmt)


def _keep(fmt, has_unicode):
    if fmt in SKIP_FORMATS or 0x0200 <= fmt <= 0x03FF:
        return False
    if has_unicode and fmt in SYNTHESIZED_TEXT:
        return False
    if fmt >= 0xC000:
        try:
            return win32clipboard.GetClipboardFormatName(fmt) not in OLE_FORMATS
        except Exception:
            return False
    return True


def snapshot_clipboard():
    """Copy every clipboard format that can be stored as data."""
    open_clipboard()
    try:
        formats = _formats()
        has_unicode = win32con.CF_UNICODETEXT in formats
        saved = []
        for fmt in formats:
            if not _keep(fmt, has_unicode):
                continue
            try:
                data = win32clipboard.GetClipboardData(fmt)
            except Exception:
                continue
            if isinstance(data, (bytes, bytearray)) and len(data) > MAX_FORMAT_BYTES:
                continue
            saved.append((fmt, data))
        return saved
    finally:
        win32clipboard.CloseClipboard()


def _drop_files(paths):
    header = struct.pack('<IiiII', 20, 0, 0, 0, 1)  # DROPFILES, wide names
    return header + ('\0'.join(paths) + '\0\0').encode('utf-16-le')


def restore_clipboard(saved):
    open_clipboard()
    try:
        win32clipboard.EmptyClipboard()
        for fmt, data in saved:
            if fmt == CF_HDROP and isinstance(data, (tuple, list)):
                data = _drop_files(data)
            try:
                win32clipboard.SetClipboardData(fmt, data)
            except Exception:
                continue
    finally:
        win32clipboard.CloseClipboard()


def give_back_clipboard(saved):
    """The end of a run: put back what the user had on the clipboard before it (`saved`, of
    snapshot_clipboard), but only while the clipboard still holds the program's own content.
    What the user has copied since the program last used the clipboard is theirs and stays.
    True when `saved` was put back."""
    if saved is None or not clipboard_is_own():
        return False
    restore_clipboard(saved)
    return True

# ====== MODULE: posted_input ======
"""Keys for a window of Lyche-Epoch that is not in front (BG mode).

Lychee's grids are read and written with keys and the clipboard. Real keys go to the
foreground window, so Lychee had to hold the foreground and the user could not touch the
machine during a run. Here the keys are posted to Lychee's window instead:

* this thread shares Lychee's input queue for the moment (AttachThreadInput), makes the
  window the active and focused one of THAT queue only (the system foreground window is
  not changed), and sets the modifier keys in that queue's key state;
* WM_KEYDOWN / WM_KEYUP are posted to the window, one key at a time, and after each one
  Lychee's UI thread is waited for until it has worked through it (_worked_through): a key
  is never worked on with the modifier keys of another;
* the modifier keys are let go and the queue is left as it was.

The real keyboard and the foreground window stay with the user. Tried on a live project
(nothing saved): a grid was copied and a Categorize window was filled in this way while
another window stayed in front the whole time.

The window must carry WS_EX_NOACTIVATE, as every window of Lychee does during a BG run
(background.Hidden; Lychee.post makes sure). Tried with windows of this program's tests:
made active for its keys, a window without that style came to the front (not every time),
one with it never did.

A window that a dialog has disabled gets no keys (the real keyboard could not reach it
either): `Blocked`.

The real keyboard and the posted keys (1.23.5). Windows keeps a key state for every input
queue, and writes the real keyboard's news into it: a key that went down on the real
keyboard is set in the queue's key state at the next GetKeyState of a thread on that queue,
whatever SetKeyboardState had put there. Tried with a window of the tests: with the real
Shift held down, every one of 300 posted Down keys was worked on as Shift+Down. A person
typing in another program (a capital letter, Ctrl+C, Alt+Tab) would have moved Lychee's
selection that way. So, for every key:

* nothing is posted while Shift, Ctrl, Alt or a Windows key is down on the real keyboard
  (wait_real_keys_up);
* the real keyboard's news is taken in first and the key state is set after it (take),
  right before the key is posted;
* when the key has been worked on, the key state is looked at again (kept): a real key
  that went down in between shows there. The rest of the command is not sent and
  `Disturbed` says so: the caller sends the command again, or writes its window again.
"""
import ctypes
import re
import time
from ctypes import wintypes

# A library object of this module's own: the argument types set here are not shared with
# the other users of user32 in the process (pywinauto, background.py).
user32 = ctypes.WinDLL('user32', use_last_error=True)
kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
LRESULT = ctypes.c_ssize_t
user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD
user32.IsWindow.argtypes = user32.IsWindowEnabled.argtypes = [wintypes.HWND]
user32.GetFocus.restype = wintypes.HWND
user32.SetFocus.argtypes = user32.SetActiveWindow.argtypes = [wintypes.HWND]
user32.SetFocus.restype = user32.SetActiveWindow.restype = wintypes.HWND
user32.GetKeyboardState.argtypes = user32.SetKeyboardState.argtypes = [ctypes.POINTER(ctypes.c_ubyte)]
user32.GetKeyState.argtypes = user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
user32.GetKeyState.restype = user32.GetAsyncKeyState.restype = ctypes.c_short
user32.MapVirtualKeyW.argtypes = [wintypes.UINT, wintypes.UINT]
user32.MapVirtualKeyW.restype = wintypes.UINT
user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.SendMessageTimeoutW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
                                       wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
user32.SendMessageTimeoutW.restype = LRESULT
kernel32.GetCurrentThreadId.restype = wintypes.DWORD

WM_NULL, WM_KEYDOWN, WM_KEYUP = 0x0000, 0x0100, 0x0101
MODIFIERS = {'^': (0x11, 0xA2), '+': (0x10, 0xA0)}  # Ctrl, Shift: (the key, its left twin)
NAMED = {'HOME': 0x24, 'END': 0x23, 'LEFT': 0x25, 'UP': 0x26, 'RIGHT': 0x27, 'DOWN': 0x28,
         'ENTER': 0x0D, 'TAB': 0x09, 'ESC': 0x1B, 'DELETE': 0x2E}
EXTENDED = {0x23, 0x24, 0x25, 0x26, 0x27, 0x28, 0x2E}  # keys of the block beside the letters
TOKEN = re.compile(r'([\^+]*)(?:\{([A-Z]+)(?: (\d+))?\}|([A-Za-z0-9]))')
PAUSE = .002       # the least time a key is given before Lychee's UI thread is asked
BETWEEN = .0005    # seconds between two questions to Lychee's UI thread (_worked_through)
SPARE = 2          # questions more than there are posted messages
ANSWER = 250       # ms one wait for Lychee's UI thread lasts
PATIENCE = 30      # seconds Lychee's UI thread may stay busy with one key
# The keys that change what another key means, as the real keyboard holds them, and every
# entry of the key state table that stands for one of them (the key and its two twins).
REAL = (('ปุ่ม Shift', 0x10), ('ปุ่ม Ctrl', 0x11), ('ปุ่ม Alt', 0x12),
        ('ปุ่ม Windows', 0x5B), ('ปุ่ม Windows', 0x5C))
BUTTONS = (('ปุ่มซ้ายของเมาส์', 0x01), ('ปุ่มขวาของเมาส์', 0x02), ('ปุ่มกลางของเมาส์', 0x04))
WATCHED = (0x10, 0xA0, 0xA1, 0x11, 0xA2, 0xA3, 0x12, 0xA4, 0xA5, 0x5B, 0x5C)
NAMES = {**{key: name for name, key in (*REAL, *BUTTONS)},
         0xA0: 'ปุ่ม Shift', 0xA1: 'ปุ่ม Shift', 0xA2: 'ปุ่ม Ctrl', 0xA3: 'ปุ่ม Ctrl',
         0xA4: 'ปุ่ม Alt', 0xA5: 'ปุ่ม Alt'}
HOLD_NOTE = 1.5    # seconds a real key is held before the caller is told of the wait
HOLD_PATIENCE = 90  # seconds a real key may be held before the run gives up


class Blocked(OSError):
    """The window takes no keys now: it has gone, a dialog over it has it disabled, or
    Lychee does not answer."""


class Disturbed(OSError):
    """A key of the real keyboard went down while a posted key (or click) was on its way:
    Lychee may have worked on it with that key held. Nothing more of the command was sent.
    `done`: the keys of the command that were worked on before it, undisturbed."""

    def __init__(self, message, done=0):
        super().__init__(message)
        self.done = done


def parse(command):
    """The part of pywinauto's send_keys text this program uses -> [(modifiers, vk, count)].
    '^{HOME}+{DOWN 4}^c': Ctrl+Home, Shift+Down four times, Ctrl+C. Alt is not here: a
    window is closed by asking it to (Lychee.close), not with Alt+F4."""
    steps, at = [], 0
    for found in TOKEN.finditer(command):
        if found.start() != at:
            break
        at = found.end()
        modifiers, name, count, letter = found.groups()
        if name and name not in NAMED:
            raise ValueError(f'no key {{{name}}} in {command!r}')
        steps.append((modifiers, NAMED[name] if name else ord(letter.upper()), int(count or 1)))
    if at != len(command) or not steps:
        raise ValueError(f'cannot read {command!r} at {at}')
    return steps


def key_message(vk, down):
    """(message, wParam, lParam) of one posted key."""
    lparam = 1 | (user32.MapVirtualKeyW(vk, 0) << 16) | ((1 << 24) if vk in EXTENDED else 0)
    if not down:
        lparam |= 0xC0000000  # was down, is going up
    return (WM_KEYDOWN if down else WM_KEYUP), vk, lparam


def without_modifiers(state, more=()):
    """A copy of a key state table with Shift, Ctrl, Alt and the Windows keys up (and the
    keys of `more`)."""
    clear = (ctypes.c_ubyte * 256)(*state)
    for key in (*WATCHED, *more):
        clear[key] &= 0x7F
    return clear


def with_modifiers(clear, modifiers):
    held = (ctypes.c_ubyte * 256)(*clear)
    for char in modifiers:
        for key in MODIFIERS[char]:
            held[key] |= 0x80
    return held


def real_keys(keys=REAL):
    """The names of the `keys` that are down on the real keyboard (or mouse) now."""
    return list(dict.fromkeys(name for name, vk in keys if user32.GetAsyncKeyState(vk) & 0x8000))


def wait_real_keys_up(check=None, held=None, keys=REAL):
    """Wait while one of `keys` is down on the real keyboard: a posted key would be worked
    on with it. `held(names)` is called once when the wait gets long. A key held for
    HOLD_PATIENCE seconds is `Blocked` (a key that is stuck, or a remote session that left
    it down: pressing it once lets it go)."""
    began = None
    while True:
        down = real_keys(keys)
        if not down:
            return
        now = time.monotonic()
        began = began or now
        if held is not None and now - began >= HOLD_NOTE:
            held(down)
            held = None
        if now - began >= HOLD_PATIENCE:
            raise Blocked(f'{", ".join(down)}ถูกกดค้างเกิน {HOLD_PATIENCE} วินาที โปรแกรมจึงส่งปุ่มให้ Lychee '
                          'ไม่ได้ · กดแล้วปล่อยปุ่มนั้นหนึ่งครั้ง แล้วรันใหม่')
        if check is not None:
            check()
        time.sleep(.005)


def take(modifiers='', more=()):
    """Set the key state of the queue this thread shares now: Shift, Ctrl, Alt and the
    Windows keys up (and `more`), the `modifiers` down. Returns the table that was set.

    The real keyboard's news is taken in first: GetKeyState, asked here, writes the keys
    that went down on the real keyboard into the queue's key state now, so that it does not
    happen at Lychee's own GetKeyState a moment later, over what is set here."""
    for key in (*WATCHED, *more):
        user32.GetKeyState(key)
    state = (ctypes.c_ubyte * 256)()
    user32.GetKeyboardState(state)
    wanted = with_modifiers(without_modifiers(state, more), modifiers)
    user32.SetKeyboardState(wanted)
    return wanted


def kept(wanted, more=()):
    """Is the key state of the shared queue still what take() set, for the keys watched?
    The names of the keys that are not ([]: all as set)."""
    state = (ctypes.c_ubyte * 256)()
    user32.GetKeyboardState(state)
    return list(dict.fromkeys(NAMES[key] for key in (*WATCHED, *more)
                              if (state[key] ^ wanted[key]) & 0x80))


def disturbed_by(names):
    """The message of a Disturbed for the real keys `names`."""
    return f'{", ".join(names)}ถูกกดตรงกับจังหวะที่ปุ่มของโปรแกรมกำลังไปถึง Lychee'


def _post(hwnd, vk, down):
    if not user32.PostMessageW(hwnd, *key_message(vk, down)):
        raise Blocked('หน้าต่างปิดไปแล้ว')


def _answered(hwnd, check=None):
    """One question to Lychee's UI thread (WM_NULL, sent), waited for until it answers. The
    thread answers when it next looks for messages: after the one it is working on now."""
    result, end = ctypes.c_size_t(), time.monotonic() + PATIENCE
    while not user32.SendMessageTimeoutW(hwnd, WM_NULL, 0, 0, 0, ANSWER, ctypes.byref(result)):
        if not user32.IsWindow(hwnd):
            raise Blocked('หน้าต่างปิดไปแล้ว')
        if check is not None:
            check()
        if time.monotonic() >= end:
            raise Blocked(f'Lychee ไม่ตอบสนองเกิน {PATIENCE} วินาที')
        time.sleep(.01)  # an answer that failed at once is not asked for in a tight loop


def _worked_through(hwnd, posted, check=None):
    """Wait until Lychee's UI thread has worked through `posted` messages posted to it.

    Windows gives no way to ask another thread whether its posted messages are done, and
    one answer (_answered) only says that the message the thread was working on is done:
    the thread answers a sent message BEFORE it takes the next posted one. So the thread is
    asked once per posted message, with a moment between the questions in which it takes
    that next message, and SPARE times more. Found with a window that takes 30 ms a key
    (tests): one question a key let the keys pile up, and the last ones were worked on
    after Shift had been let go."""
    for _ in range(posted + SPARE):
        _answered(hwnd, check)
        time.sleep(BETWEEN)


def send(hwnd, command, pause=PAUSE, check=None, held=None):
    """Post the keys of `command` to the top-level window `hwnd` of Lychee. `pause`: seconds
    each key is given (PAUSE at least). `check()` is called before every key and may raise to
    stop; the modifier keys are let go and the queue is given back whatever happens.
    `held(names)`: called when a key of the real keyboard is held and the keys wait for it.
    `Disturbed`: a real key went down while a key was on its way (see the top of the file)."""
    steps = parse(command)
    pause = max(pause or 0, PAUSE)
    if not user32.IsWindow(hwnd):
        raise Blocked('หน้าต่างปิดไปแล้ว')
    if not user32.IsWindowEnabled(hwnd):
        raise Blocked('มีหน้าต่างหรือข้อความของ Lychee เปิดทับอยู่')
    me, theirs = kernel32.GetCurrentThreadId(), user32.GetWindowThreadProcessId(hwnd, None)
    if not theirs or not user32.AttachThreadInput(me, theirs, True):
        raise Blocked('ใช้คิวปุ่มของ Lychee ร่วมไม่ได้ (ถ้าเปิด Lychee แบบ Run as administrator '
                      'ให้เปิดแบบปกติ หรือใช้โหมด Preview)')
    done = 0
    try:
        if user32.GetFocus() != hwnd:
            user32.SetActiveWindow(hwnd)  # active and focused in Lychee's own queue only
            user32.SetFocus(hwnd)
        try:
            for modifiers, vk, count in steps:
                pressed, first = [], True
                try:
                    for _ in range(count):
                        if check is not None:
                            check()
                        if not user32.IsWindowEnabled(hwnd):
                            raise Blocked('มีหน้าต่างหรือข้อความของ Lychee เปิดทับอยู่')
                        wait_real_keys_up(check, held)
                        wanted = take(modifiers)
                        if first:
                            for char in modifiers:
                                _post(hwnd, MODIFIERS[char][0], True)
                                pressed.append(char)
                        _post(hwnd, vk, True)
                        _post(hwnd, vk, False)
                        time.sleep(pause)
                        # Every key is done before the next one goes, and before the
                        # modifier keys are let go: none is worked on in another key state.
                        _worked_through(hwnd, 2 + (len(pressed) if first else 0), check)
                        first = False
                        changed = kept(wanted)
                        if changed:
                            raise Disturbed(disturbed_by(changed), done)
                        done += 1
                finally:
                    for char in reversed(pressed):
                        user32.PostMessageW(hwnd, *key_message(MODIFIERS[char][0], False))
                    # Whatever happened (a stop in the middle too), the keys that did go are
                    # worked on with these modifiers: only then is the key state changed
                    # (below, or for the next key).
                    try:
                        _worked_through(hwnd, 2 + 2 * len(pressed))
                    except Blocked:
                        pass
        finally:
            take()
    finally:
        user32.AttachThreadInput(me, theirs, False)

# ====== MODULE: background ======
"""Keep Lyche-Epoch out of sight while Box Studio reads it (same approach as AutoLychee).

* Every Lychee window gets WS_EX_NOACTIVATE so it does not take the foreground, and
  new windows are moved off-screen (PARK, PARK) as soon as they appear. Lychee's
  WPF windows reject WS_EX_LAYERED and DWM cloaking is refused for another process's
  windows, so windows are moved, not faded.
* Moving takes Lychee's UI thread a frame or two, so a new window is first given an empty
  window region while it is still hidden ("veiled"): when it is shown nothing is drawn,
  and the region is put back once the window is off-screen.
* A focus guard gives the foreground back to the user's window whenever Lychee takes it.
* Everything is put back afterwards. Windows this module changed carry a window
  property, so `recover()` can also undo a run that was killed half way.

Nothing here changes Lychee's project data; only window position and the
NOACTIVATE / TOOLWINDOW extended styles, temporarily.
"""
import ctypes
import threading
import time
from ctypes import wintypes

import win32gui
import win32process

import posted_input

GWL_EXSTYLE = -20
WS_CHILD = 0x40000000
NO_ACTIVATE = 0x08000000
TOOL_WINDOW = 0x00000080
# Not -20000: Windows and other programs (e.g. UltraViewer's chat window) hide their own
# windows there, and one lying over Lychee's grid swallows the background clicks (live).
PARK = -26880
PARKED_BELOW = -15000
SWP_FLAGS = 0x0001 | 0x0004 | 0x0010  # NOSIZE | NOZORDER | NOACTIVATE
MARK = 'LycheeBoxStudio.Background'
ORIGIN = 'LycheeBoxStudio.Origin'
VEIL = 'LycheeBoxStudio.Veil'

_user32 = ctypes.windll.user32
_user32.SetPropW.argtypes = [wintypes.HWND, wintypes.LPCWSTR, wintypes.HANDLE]
_user32.GetPropW.argtypes = [wintypes.HWND, wintypes.LPCWSTR]
_user32.GetPropW.restype = wintypes.HANDLE
_user32.RemovePropW.argtypes = [wintypes.HWND, wintypes.LPCWSTR]
_user32.RemovePropW.restype = wintypes.HANDLE
_user32.SetWindowRgn.argtypes = [wintypes.HWND, wintypes.HANDLE, wintypes.BOOL]
_user32.GetWindowRgn.argtypes = [wintypes.HWND, wintypes.HANDLE]
_gdi32 = ctypes.windll.gdi32
_gdi32.CreateRectRgn.restype = wintypes.HANDLE
_gdi32.DeleteObject.argtypes = [wintypes.HANDLE]


class _FLASHWINFO(ctypes.Structure):
    _fields_ = [('cbSize', wintypes.UINT), ('hwnd', wintypes.HWND), ('dwFlags', wintypes.DWORD),
                ('uCount', wintypes.UINT), ('dwTimeout', wintypes.DWORD)]


def _owner_pid(hwnd):
    try:
        return win32process.GetWindowThreadProcessId(hwnd)[1]
    except win32gui.error:
        return None


def _top_windows(pid):
    found = []

    def collect(hwnd, _):
        if _owner_pid(hwnd) == pid and not win32gui.GetWindowLong(hwnd, -16) & WS_CHILD:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(collect, None)
    return found


def _pack(x, y):
    return ((y & 0xFFFF) << 16) | (x & 0xFFFF)


def _unpack(value):
    x, y = value & 0xFFFF, (value >> 16) & 0xFFFF
    return (x - 0x10000 if x & 0x8000 else x), (y - 0x10000 if y & 0x8000 else y)


def mark(hwnd, extra=0):
    """Add WS_EX_NOACTIVATE (+ `extra`) and remember the original style; returns it."""
    try:
        style = win32gui.GetWindowLong(hwnd, GWL_EXSTYLE)
        if not _user32.GetPropW(hwnd, MARK):
            # Stored +1 so a style of 0 still reads back as "marked".
            _user32.SetPropW(hwnd, MARK, style + 1)
        wanted = style | NO_ACTIVATE | extra
        if wanted != style:
            win32gui.SetWindowLong(hwnd, GWL_EXSTYLE, wanted)
        return style
    except win32gui.error:
        return None


def unmark(hwnd):
    """Put back the extended style saved by `mark`, and the position saved by `park`."""
    try:
        if not win32gui.IsWindow(hwnd):
            return
        saved = _user32.GetPropW(hwnd, MARK)
        if saved:
            style = int(saved) - 1
            if win32gui.GetWindowLong(hwnd, GWL_EXSTYLE) != style:
                win32gui.SetWindowLong(hwnd, GWL_EXSTYLE, style)
            _user32.RemovePropW(hwnd, MARK)
        origin = _user32.GetPropW(hwnd, ORIGIN)
        if origin:
            if win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW:
                win32gui.SetWindowPos(hwnd, 0, *_unpack(int(origin) - 1), 0, 0, SWP_FLAGS)
            _user32.RemovePropW(hwnd, ORIGIN)
    except win32gui.error:
        pass


def veil(hwnd):
    """Give a window an empty region, so nothing of it is drawn even while it is on screen.
    Only windows without a region of their own (Lychee's have none). True when veiled."""
    try:
        if _user32.GetPropW(hwnd, VEIL):
            return True
        probe = _gdi32.CreateRectRgn(0, 0, 0, 0)
        try:
            if _user32.GetWindowRgn(hwnd, probe) != 0:  # 0 = ERROR: no region of its own
                return False
        finally:
            _gdi32.DeleteObject(probe)
        _user32.SetPropW(hwnd, VEIL, 1)
        empty = _gdi32.CreateRectRgn(0, 0, 0, 0)
        if not _user32.SetWindowRgn(hwnd, empty, False):  # the system owns the region on success
            _gdi32.DeleteObject(empty)
            _user32.RemovePropW(hwnd, VEIL)
            return False
        return True
    except (win32gui.error, OSError):
        return False


def unveil(hwnd):
    """Put back the (absent) region of a window `veil` emptied."""
    try:
        if win32gui.IsWindow(hwnd) and _user32.GetPropW(hwnd, VEIL):
            _user32.RemovePropW(hwnd, VEIL)
            _user32.SetWindowRgn(hwnd, None, True)
    except (win32gui.error, OSError):
        pass


def park(hwnd):
    """Move a window off-screen, remembering where it was. False when already parked."""
    try:
        left, top = win32gui.GetWindowRect(hwnd)[:2]
        if left <= PARKED_BELOW:
            return False
        if not _user32.GetPropW(hwnd, ORIGIN):
            _user32.SetPropW(hwnd, ORIGIN, _pack(left, top) + 1)
        win32gui.SetWindowPos(hwnd, 0, PARK, PARK, 0, 0, SWP_FLAGS)
        for target in (hwnd, win32gui.GetWindow(hwnd, 4) or 0):  # GW_OWNER
            if target:
                info = _FLASHWINFO(ctypes.sizeof(_FLASHWINFO), target, 0, 0, 0)
                _user32.FlashWindowEx(ctypes.byref(info))  # FLASHW_STOP: no blinking taskbar
        return True
    except win32gui.error:
        return False


def unpark(hwnd):
    """Bring a parked window back to where it was, before Lychee closes it (so Lychee
    never remembers an off-screen position)."""
    try:
        origin = _user32.GetPropW(hwnd, ORIGIN)
        if origin and win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW:
            win32gui.SetWindowPos(hwnd, 0, *_unpack(int(origin) - 1), 0, 0, SWP_FLAGS)
    except win32gui.error:
        pass


def centre(hwnd, near=0):
    """Move `hwnd` to the middle of the work area of the monitor showing `near`."""
    import win32api
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    try:
        monitor = win32api.MonitorFromWindow(near, 2) if near else win32api.MonitorFromPoint((0, 0), 1)
        x0, y0, x1, y1 = win32api.GetMonitorInfo(monitor)['Work']
    except Exception:
        x0, y0, x1, y1 = 0, 0, 1280, 720
    x = x0 + max(0, (x1 - x0 - (right - left)) // 2)
    y = y0 + max(0, (y1 - y0 - (bottom - top)) // 2)
    win32gui.SetWindowPos(hwnd, 0, x, y, 0, 0, SWP_FLAGS)


def recover(pid):
    """Undo everything a killed run may have left on Lychee's windows. Idempotent."""
    restored = []
    for hwnd in _top_windows(pid):
        if _user32.GetPropW(hwnd, VEIL):
            unveil(hwnd)
        if _user32.GetPropW(hwnd, MARK) or _user32.GetPropW(hwnd, ORIGIN):
            unmark(hwnd)
            restored.append(hwnd)
        elif win32gui.IsWindowVisible(hwnd) and not win32gui.IsIconic(hwnd) \
                and win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW:
            win32gui.SetWindowPos(hwnd, 0, 120, 120, 0, 0, SWP_FLAGS)
            restored.append(hwnd)
    return restored


def _disable_transitions(hwnd, disabled):
    value = ctypes.c_int(1 if disabled else 0)
    try:
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 3, ctypes.byref(value), 4)
    except Exception:
        pass


def post_click(hwnd, point, check=None, held=None):
    """Click screen `point` inside Lychee's window `hwnd` without the real mouse (as AutoLychee's
    queue_click): share Lychee's input queue, give the window mouse capture, post move/down/up.
    WPF drops posted mouse messages unless the cursor is over the window or it holds capture.

    A click is read with the keys that are down, as a key is (posted_input): Shift+click
    lengthens the selection, Ctrl+click adds to it, and WPF reads the mouse buttons from the
    same key state. So the click waits while a Shift, Ctrl, Alt or Windows key or a mouse
    button is held on the real keyboard or mouse (`held`, `check` as in posted_input.send),
    the key state is set right before it, and posted_input.Disturbed says that one of them
    went down while the click was on its way."""
    buttons = tuple(key for _, key in posted_input.BUTTONS)
    x, y = win32gui.ScreenToClient(hwnd, point)
    lparam = ((y & 0xFFFF) << 16) | (x & 0xFFFF)
    kernel32 = ctypes.windll.kernel32
    me, theirs = kernel32.GetCurrentThreadId(), win32process.GetWindowThreadProcessId(hwnd)[0]
    # WPF hit-tests posted clicks: another off-screen window over this spot would take them,
    # so Lychee's window goes to the top of the z-order first (it stays off-screen).
    _user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010)  # NOSIZE|NOMOVE|NOACTIVATE
    attached = _user32.AttachThreadInput(me, theirs, True)
    try:
        if attached:
            posted_input.wait_real_keys_up(check, held, posted_input.REAL + posted_input.BUTTONS)
        # A window that a message box has disabled takes no real click; a posted one would
        # still reach its grid, in the middle of what the box is about. (A real run ended
        # with a SpreadsheetGear box over Categorize: the keys after it were refused, the
        # click before them had no such check.)
        if not _user32.IsWindowEnabled(hwnd):
            raise posted_input.Blocked('มีหน้าต่างหรือข้อความของ Lychee เปิดทับอยู่')
        _user32.SetCapture(hwnd)
        if not attached or _user32.GetCapture() != hwnd:
            raise OSError('ส่งคลิกให้หน้าต่าง Lychee ไม่ได้ (ถ้าเปิด Lychee แบบ Run as administrator '
                          'ให้เปิดแบบปกติ หรือใช้โหมด Preview)')
        wanted = posted_input.take(more=buttons)
        for message, wparam in ((0x0200, 0), (0x0201, 1), (0x0202, 0)):  # MOVE, LBUTTONDOWN, LBUTTONUP
            win32gui.PostMessage(hwnd, message, wparam, lparam)
            time.sleep(.05)
        changed = posted_input.kept(wanted, buttons)
        if changed:
            raise posted_input.Disturbed(posted_input.disturbed_by(changed))
    finally:
        _user32.ReleaseCapture()
        if attached:
            _user32.AttachThreadInput(me, theirs, False)


def give_foreground(hwnd):
    """SetForegroundWindow with the foreground thread's input borrowed (AttachThreadInput)."""
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    foreground = user32.GetForegroundWindow()
    if not hwnd or foreground == hwnd or not win32gui.IsWindow(hwnd):
        return
    current = kernel32.GetCurrentThreadId()
    threads = {user32.GetWindowThreadProcessId(foreground, None),
               user32.GetWindowThreadProcessId(hwnd, None)} - {current, 0}
    attached = [t for t in threads if user32.AttachThreadInput(current, t, True)]
    try:
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
    finally:
        for t in attached:
            user32.AttachThreadInput(current, t, False)


class Hidden:
    """Context manager: Lychee (process `pid`, project window `main`) stays out of sight.

    `user_window` is the window the user had in front when this began (Box Studio). The
    focus guard follows the user from there: `user_window` is always the window of another
    program that was in front last, and that is the one the foreground goes back to when
    Lychee takes it. The user can work in any program meanwhile.
    The project window is moved off-screen when it is in the normal state; a maximised one
    is minimised until the end (it would fill the screen behind the user's windows); a
    minimised one stays as it is.
    `guard=False` lets the off-screen Lychee hold the foreground (how runs worked while the
    grids were typed into with real keys; kept for trials).
    `veil=True` also keeps new windows from being drawn before they are parked. It is used
    for connecting (read-only, measured live); a Box + Mean run leaves Lychee's windows
    drawn as they are, as in every version that ran well.
    """

    def __init__(self, pid, main, user_window=None, guard=True, veil=False):
        self.pid, self.main, self.user_window = pid, main, user_window
        self._home = user_window  # where the foreground goes when the last window has gone
        self.guard = guard
        self.veil = veil
        self._placement = None  # a maximised project window minimised for the run
        self.parked = 0
        self.returns = 0
        self.log = []  # (title, ms from shown to parked) per park, for diagnostics
        self._existing = set()  # windows that were there before: styled, never moved (bar the main)
        self._styled = set()
        self._busy = set()
        self._stop = threading.Event()
        self._threads = []

    def __enter__(self):
        for hwnd in _top_windows(self.pid):
            try:
                visible = win32gui.IsWindowVisible(hwnd)
            except win32gui.error:
                continue
            if visible:
                mark(hwnd)
                self._existing.add(hwnd)
            else:
                # Lychee keeps some windows hidden and shows them again (Item List): treat
                # them as new, so they are parked the moment they are shown.
                mark(hwnd, TOOL_WINDOW)
                if self.veil:
                    veil(hwnd)
                self._styled.add(hwnd)
        placement = win32gui.GetWindowPlacement(self.main)
        if not win32gui.IsIconic(self.main) and placement[1] == 1:
            _disable_transitions(self.main, True)
            park(self.main)
        elif placement[1] == 3:
            # Maximised: it would stay on the screen behind the user's windows, and a dialog
            # of Lychee that gets activated would raise it over them. Minimise it (no
            # activation) until done.
            _disable_transitions(self.main, True)
            self._placement = placement
            win32gui.ShowWindow(self.main, 7)  # SW_SHOWMINNOACTIVE
        workers = [(self._watch, 'lychee-hide')]
        if self.guard:
            workers.append((self._guard, 'lychee-focus'))
        for target, name in workers:
            thread = threading.Thread(target=target, name=name, daemon=True)
            thread.start()
            self._threads.append(thread)
        return self

    def __exit__(self, *_):
        self._stop.set()
        for thread in self._threads:
            thread.join(2)
        deadline = time.monotonic() + 2
        while self._busy and time.monotonic() < deadline:
            time.sleep(.01)
        for hwnd in _top_windows(self.pid):
            unveil(hwnd)
            unmark(hwnd)
        if self._placement is not None and win32gui.IsWindow(self.main):
            try:
                win32gui.SetWindowPlacement(self.main, self._placement)
            except win32gui.error:
                pass
        _disable_transitions(self.main, False)
        # A window Lychee opened centred on an off-screen owner has no position to go back
        # to (e.g. the Update Data result): put it in the middle of the project window's screen.
        for hwnd in _top_windows(self.pid):
            try:
                if win32gui.IsWindowVisible(hwnd) and not win32gui.IsIconic(hwnd) \
                        and win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW:
                    centre(hwnd, self.main)
            except win32gui.error:
                pass
        # The user is left where they are. Only when Lychee is the one in front (it took the
        # foreground as its windows came back) does the user's window get it again.
        if _owner_pid(_user32.GetForegroundWindow()) == self.pid:
            self._return_foreground()

    def _return_foreground(self):
        """Give the foreground to the window the user was in last (or the one they began
        in, when that has gone). True when there was one to give it to."""
        for hwnd in (self.user_window, self._home):
            if hwnd and win32gui.IsWindow(hwnd) and _owner_pid(hwnd) != self.pid:
                give_foreground(hwnd)
                return True
        return False

    def _threads_of_lychee(self):
        threads = set()
        for hwnd in _top_windows(self.pid):
            try:
                threads.add(win32process.GetWindowThreadProcessId(hwnd)[0])
            except win32gui.error:
                pass
        return threads

    def _watch(self):
        # Poll Lychee's own UI thread windows every few ms (WinEvents arrive ~100 ms late).
        threads, refreshed = self._threads_of_lychee(), time.monotonic()

        def check(hwnd, _):
            # Lychee hides and re-shows some windows (Item List) instead of creating new
            # ones, so any new window that is visible on screen is parked, every time.
            if hwnd in self._busy:
                return True
            try:
                if (hwnd in self._existing or hwnd in self._styled) \
                        and not _user32.GetPropW(hwnd, MARK):
                    # The handle of a closed window was reused for a new one: treat it as new.
                    self._existing.discard(hwnd)
                    self._styled.discard(hwnd)
                if hwnd in self._existing:
                    return True
                if win32gui.GetWindowLong(hwnd, -16) & WS_CHILD:
                    return True
                visible = win32gui.IsWindowVisible(hwnd)
                if hwnd in self._styled and (not visible
                                             or win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW):
                    if visible and _user32.GetPropW(hwnd, VEIL):
                        # A hidden window veiled on entry that Lychee showed again where it
                        # was left off-screen: it never passes through _hide, so unveil here.
                        threading.Thread(target=unveil, args=(hwnd,), daemon=True).start()
                    return True
                self._busy.add(hwnd)
                # SetWindowPos waits for Lychee's UI thread: do it on a helper thread.
                threading.Thread(target=self._hide, args=(hwnd,), daemon=True).start()
            except win32gui.error:
                pass
            return True

        while not self._stop.is_set():
            if time.monotonic() - refreshed > 1:
                threads, refreshed = self._threads_of_lychee(), time.monotonic()
            for thread in threads:
                try:
                    win32gui.EnumThreadWindows(thread, check, None)
                except win32gui.error:
                    pass
            self._stop.wait(.003)

    def _hide(self, hwnd):
        try:
            if self.veil and not win32gui.IsWindowVisible(hwnd):
                # First, before the style change, which waits for Lychee's UI thread: nothing
                # is drawn in the frames before the window is parked.
                veil(hwnd)
            if hwnd not in self._styled:
                mark(hwnd, TOOL_WINDOW)  # before it is shown, so it never asks for the foreground
                self._styled.add(hwnd)
            # Not shown yet: keep watching so it is parked the moment it becomes visible.
            deadline = time.monotonic() + 30
            while not win32gui.IsWindowVisible(hwnd):
                if self._stop.is_set() or not win32gui.IsWindow(hwnd) or time.monotonic() > deadline:
                    return
                time.sleep(.002)
            shown = time.monotonic()
            if park(hwnd):
                self.parked += 1
                self.log.append((win32gui.GetWindowText(hwnd)[:20], round((time.monotonic() - shown) * 1000)))
            if win32gui.GetWindowRect(hwnd)[0] <= PARKED_BELOW:
                unveil(hwnd)  # off-screen now: drawn normally again (WPF hit-tests need it)
        except win32gui.error:
            pass
        finally:
            self._busy.discard(hwnd)

    def _guard(self):
        while not self._stop.is_set():
            try:
                self.look(_user32.GetForegroundWindow())
            except Exception:
                pass
            self._stop.wait(.005)

    def look(self, foreground):
        """One look of the focus guard at the foreground window: another program's window
        is where the user is now (remembered); a window of Lychee gives the foreground back
        to it."""
        if not foreground:
            return
        if _owner_pid(foreground) != self.pid:
            self.user_window = foreground
        elif self._return_foreground():
            self.returns += 1

# ====== MODULE: single_instance ======
"""One window of the program at a time. The queue is kept in the program's settings: two
programs would share it, the one that changed it last would overwrite the other, and both
could run the same queue in Lychee. A second start shows the program that is open and ends.
No screen is needed here."""
import ctypes
import os
from ctypes import wintypes

import win32con
import win32gui
import win32process

ERROR_ALREADY_EXISTS = 183
NO_MUTEX = -1  # Windows gave no mutex at all: the program runs, better two windows than none

_kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
_kernel32.CreateMutexW.restype = wintypes.HANDLE
_kernel32.CreateMutexW.argtypes = (wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR)
_kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
_user32 = ctypes.WinDLL('user32', use_last_error=True)
_user32.GetLastActivePopup.restype = wintypes.HWND
_user32.GetLastActivePopup.argtypes = (wintypes.HWND,)


def claim(name):
    """The program's place as the only one of this Windows session. -> a handle (Windows
    gives the place back when the program ends, however it ends), or None when another
    program has the place."""
    ctypes.set_last_error(0)
    handle = _kernel32.CreateMutexW(None, False, name)
    if not handle:
        return NO_MUTEX
    if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
        _kernel32.CloseHandle(handle)
        return None
    return handle


def release(handle):
    if handle not in (None, NO_MUTEX):
        _kernel32.CloseHandle(handle)


def windows(prefix):
    """The windows on show of another program of this kind: Qt windows of other processes
    whose title starts with `prefix` (the screens of the program; its message boxes have
    other titles)."""
    own, found = os.getpid(), []

    def see(hwnd, _):
        try:
            if (win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd).startswith(prefix)
                    and win32gui.GetClassName(hwnd).startswith('Qt')
                    and win32process.GetWindowThreadProcessId(hwnd)[1] != own):
                found.append(hwnd)
        except win32gui.error:
            pass  # the window went away while it was looked at
        return True

    win32gui.EnumWindows(see, None)
    return found


def show_other(prefix):
    """Bring the program that is open to the front (its message box, when one waits for an
    answer). When Windows does not allow that, its taskbar button blinks instead.
    -> False when no window of it was found."""
    for hwnd in windows(prefix):
        try:
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(_user32.GetLastActivePopup(hwnd) or hwnd)
        except win32gui.error:
            try:
                win32gui.FlashWindowEx(hwnd, win32con.FLASHW_ALL | win32con.FLASHW_TIMERNOFG, 0, 0)
            except win32gui.error:
                pass
        return True
    return False

# ====== MODULE: setting_file ======
"""The choices of a screen as an Excel file, so they can be kept, edited in Excel, sent to
another computer and loaded again: which items are ticked, and the Type of each (Numeric
screen) or the scale of each (T2B screen). Written and read with the standard library: an
.xlsx is a zip of XML parts. No screen is needed here."""
import re
import zipfile
from xml.etree import ElementTree
from xml.sax.saxutils import escape

SHEET = 'Numeric'
HEAD_ID, HEAD_LABEL, HEAD_TICK, HEAD_TYPE = 'Item ID', 'ชื่อข้อ', 'เลือก', 'Type'
HEADINGS = (HEAD_ID, HEAD_LABEL, HEAD_TICK, HEAD_TYPE)
YES = 'Y'
TICKS = {'y', 'yes', '1', 'true', 'x', 't', '✓', '✔', 'ใช่', 'เลือก'}
SCALE_SHEET = 'T2B'
HEAD_SCALE = 'สเกล'
SCALE_HEADINGS = (HEAD_ID, HEAD_LABEL, HEAD_TICK, HEAD_SCALE)
SCALE_NOTES = ('วิธีใช้',
               f'แผ่น {SCALE_SHEET}: หนึ่งแถวต่อหนึ่งข้อ SA / Loop SA · อย่าเปลี่ยนชื่อหัวคอลัมน์',
               f'คอลัมน์ “{HEAD_TICK}”: ใส่ {YES} ที่ข้อที่จะรัน เว้นว่างถ้าไม่เลือก',
               f'คอลัมน์ “{HEAD_SCALE}”: เลือกจากรายการในช่อง · เว้นว่าง = ใช้สเกลที่ตั้งไว้ในโปรแกรม',
               'โหลดกลับที่หน้า ทำ T2B โค้ด › โหลด Setting (เชื่อมต่อ Lychee ก่อน)')
NOTES = ('วิธีใช้',
         f'แผ่น {SHEET}: หนึ่งแถวต่อหนึ่งข้อ Numeric · อย่าเปลี่ยนชื่อหัวคอลัมน์',
         f'คอลัมน์ “{HEAD_TICK}”: ใส่ {YES} ที่ข้อที่จะแตก Code เว้นว่างถ้าไม่เลือก',
         f'คอลัมน์ “{HEAD_TYPE}”: หน่วยที่ต่อท้ายค่า เช่น ปี, บาท, คน (ชื่อ Code จะเป็น “25 ปี”)',
         'โหลดกลับที่หน้า แตก Code ข้อ Numeric › โหลด Setting (เชื่อมต่อ Lychee ก่อน)')
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
UNSAFE = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]')  # not allowed in XML 1.0


class SettingError(ValueError):
    """The file cannot be used as a Setting file; the message says why (shown to the user)."""


# ----- writing --------------------------------------------------------------

def _cell(ref, text, style=0):
    text = UNSAFE.sub('', str(text))
    if not text:
        return f'<c r="{ref}" s="{style}"/>'
    return (f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">'
            f'{escape(text)}</t></is></c>')


def _sheet(rows, widths, frozen=False, bold_first=True, extra=''):
    body = []
    for number, row in enumerate(rows, 1):
        cells = ''.join(_cell(f'{chr(65 + column)}{number}', value,
                              1 if bold_first and number == 1 else 2 if column == 0 else 0)
                        for column, value in enumerate(row))
        body.append(f'<row r="{number}">{cells}</row>')
    columns = ''.join(f'<col min="{n}" max="{n}" width="{width}" customWidth="1"/>'
                      for n, width in enumerate(widths, 1))
    view = ('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
            'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' if frozen else '')
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN}">'
            f'{view}<cols>{columns}</cols><sheetData>{"".join(body)}</sheetData>{extra}</worksheet>')


def _choices(names, last):
    """A list to choose from in the cells D2..D`last`, the fourth column of the table."""
    listed = escape('"' + ','.join(names) + '"')
    return ('<dataValidations count="1"><dataValidation type="list" allowBlank="1" '
            f'showErrorMessage="1" errorTitle="{HEAD_SCALE}" error="เลือกจากรายการในช่อง หรือเว้นว่าง" '
            f'sqref="D2:D{last}"><formula1>{listed}</formula1></dataValidation></dataValidations>')


def write_settings(path, rows, project=''):
    """`rows`: [(item id, label, ticked, Type)] in list order. The ids are written as text
    (style 2), so Excel never turns an id such as 007 or 1E5 into a number."""
    _write(path, SHEET, [HEADINGS] + [(item_id, label, YES if ticked else '', unit or '')
                                      for item_id, label, ticked, unit in rows], NOTES, project)


def write_scales(path, rows, scales, project=''):
    """`rows`: [(item id, label, ticked, scale name)] in list order; `scales`: [(name, what it
    does)] of every scale there is: the list to choose from in the สเกล column, explained
    on the second sheet."""
    table = [SCALE_HEADINGS] + [(item_id, label, YES if ticked else '', scale or '')
                                for item_id, label, ticked, scale in rows]
    notes = SCALE_NOTES[:-1] + tuple(f'      {name} = {detail}' for name, detail in scales) + SCALE_NOTES[-1:]
    _write(path, SCALE_SHEET, table, notes, project,
           _choices([name for name, _ in scales], len(table) + 500))


def _write(path, sheet, table, notes, project, extra=''):
    notes = [(line,) for line in notes] + [('',), (f'โปรเจกต์: {project}',) if project else ('',)]
    write_book(path, (sheet, table, (16, 60, 9, 18)), ('วิธีใช้', notes, (100,)), extra)


def write_book(path, first, second, extra=''):
    """An .xlsx of two sheets, each given as (name, rows, column widths). The first row of
    each is bold; the first sheet keeps it in view, and `extra` (XML) is added to it."""
    (sheet, table, widths), (other, notes, other_widths) = first, second
    parts = {
        '[Content_Types].xml': (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="{PACKAGE}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.styles+xml"/></Types>'),
        '_rels/.rels': (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>'),
        'xl/workbook.xml': (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{MAIN}" '
            f'xmlns:r="{REL}"><sheets><sheet name="{sheet}" sheetId="1" r:id="rId1"/>'
            f'<sheet name="{other}" sheetId="2" r:id="rId2"/></sheets></workbook>'),
        'xl/_rels/workbook.xml.rels': (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PACKAGE}/relationships">'
            f'<Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{REL}/worksheet" Target="worksheets/sheet2.xml"/>'
            f'<Relationship Id="rId3" Type="{REL}/styles" Target="styles.xml"/></Relationships>'),
        # cell styles: 0 plain, 1 bold on a tint (headings), 2 text format (ids)
        'xl/styles.xml': (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="{MAIN}">'
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="3"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFE6F4F1"/></patternFill></fill></fills>'
            '<borders count="1"><border/></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="49" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" '
            'applyNumberFormat="1"/>'
            '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
            '</styleSheet>'),
        'xl/worksheets/sheet1.xml': _sheet(table, widths, frozen=True, extra=extra),
        'xl/worksheets/sheet2.xml': _sheet(notes, other_widths),
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as book:
        for name, content in parts.items():
            book.writestr(name, content.encode('utf-8'))


# ----- reading --------------------------------------------------------------

def _tag(name):
    return f'{{{MAIN}}}{name}'


def _text(node):
    """The text of a string item: plain <t>, or the runs of rich text (phonetic runs left out)."""
    parts = []
    for child in (node if node is not None else ()):
        if child.tag == _tag('t'):
            parts.append(child.text or '')
        elif child.tag == _tag('r'):
            parts.extend(t.text or '' for t in child.findall(_tag('t')))
    return ''.join(parts)


def _column(ref):
    """'C7' -> 2 (zero based)."""
    number = 0
    for letter in ref:
        if not letter.isalpha():
            break
        number = number * 26 + ord(letter.upper()) - 64
    return number - 1


def _plain(value):
    """A cell value as text: 25.0 -> '25' (Excel stores every number as a float)."""
    value = str(value).strip()
    return re.sub(r'\.0+$', '', value) if re.fullmatch(r'-?\d+\.0+', value) else value


def _grid(path, wanted):
    """The cells of the sheet named `wanted` (else the first sheet) as rows of text."""
    try:
        with zipfile.ZipFile(path) as book:
            names = set(book.namelist())
            workbook = ElementTree.fromstring(book.read('xl/workbook.xml'))
            targets = {}
            if 'xl/_rels/workbook.xml.rels' in names:
                rels = ElementTree.fromstring(book.read('xl/_rels/workbook.xml.rels'))
                targets = {rel.get('Id'): rel.get('Target') for rel in rels}
            sheets = [(sheet.get('name', ''), targets.get(sheet.get(f'{{{REL}}}id'), ''))
                      for sheet in workbook.iter(_tag('sheet'))]
            if not sheets:
                raise SettingError('ไฟล์นี้ไม่มีแผ่นงาน')
            name, target = next((s for s in sheets if s[0].strip().casefold() == wanted.casefold()), sheets[0])
            target = target.lstrip('/')
            part = target if target.startswith('xl/') else f'xl/{target}'
            if part not in names:
                raise SettingError(f'อ่านแผ่นงาน “{name}” ในไฟล์ไม่ได้')
            shared = []
            if 'xl/sharedStrings.xml' in names:
                shared = [_text(item) for item in
                          ElementTree.fromstring(book.read('xl/sharedStrings.xml')).iter(_tag('si'))]
            sheet = ElementTree.fromstring(book.read(part))
    except SettingError:
        raise
    except (zipfile.BadZipFile, KeyError, ElementTree.ParseError, OSError) as exc:
        if isinstance(exc, PermissionError):
            raise SettingError('เปิดไฟล์ไม่ได้ (ไฟล์อาจเปิดค้างอยู่ในโปรแกรมอื่น)') from exc
        if isinstance(exc, FileNotFoundError):
            raise SettingError('ไม่พบไฟล์') from exc
        raise SettingError('ไฟล์นี้ไม่ใช่ไฟล์ Excel (.xlsx) ที่อ่านได้') from exc
    rows = []
    for row in sheet.iter(_tag('row')):
        cells = {}
        for position, cell in enumerate(row.iter(_tag('c'))):
            column = _column(cell.get('r')) if cell.get('r') else position
            kind, value = cell.get('t', 'n'), cell.find(_tag('v'))
            if kind == 'inlineStr':
                text = _text(cell.find(_tag('is')))
            elif value is None or value.text is None:
                text = ''
            elif kind == 's':
                index = int(value.text)
                text = shared[index] if 0 <= index < len(shared) else ''
            elif kind == 'b':
                text = 'TRUE' if value.text.strip() == '1' else 'FALSE'
            else:
                text = _plain(value.text)
            if column >= 0:
                cells[column] = text.strip()
        rows.append([cells.get(column, '') for column in range(max(cells) + 1)] if cells else [])
    return rows


def read_settings(path):
    """-> [(item id, ticked, Type)] in file order, one per item id (the last row of an id
    wins). The table is found by its heading row: the columns may be in any order, with
    other columns between, and rows above the headings are ignored."""
    return _read(path, SHEET, HEAD_TYPE, 'Numeric', HEAD_SCALE, 'T2B')


def read_scales(path):
    """-> [(item id, ticked, scale as written)] of a Setting file of the T2B screen, found
    and read like read_settings()."""
    return _read(path, SCALE_SHEET, HEAD_SCALE, 'T2B', HEAD_TYPE, 'Numeric')


def _read(path, sheet, head_value, screen, other_value, other_screen):
    rows = _grid(path, sheet)
    wanted = {heading.casefold(): heading
              for heading in (HEAD_ID, HEAD_TICK, head_value, other_value)}
    for start, row in enumerate(rows):
        found = {}
        for column, value in enumerate(row):
            heading = wanted.get(value.casefold())
            if heading and heading not in found:
                found[heading] = column
        if HEAD_ID in found:
            break
    else:
        raise SettingError(f'ไม่พบหัวคอลัมน์ “{HEAD_ID}” ในไฟล์ · ไฟล์นี้ไม่ใช่ไฟล์ Setting ของหน้า {screen}')
    if head_value not in found and other_value in found:  # the file of the other screen
        raise SettingError(f'ไฟล์นี้เป็นไฟล์ Setting ของหน้า {other_screen} (มีคอลัมน์ “{other_value}”) '
                           f'· ใช้กับหน้า {screen} ไม่ได้')
    if HEAD_TICK not in found and head_value not in found:
        raise SettingError(f'ไม่พบหัวคอลัมน์ “{HEAD_TICK}” หรือ “{head_value}” ในไฟล์')

    def value(row, heading):
        column = found.get(heading)
        return row[column] if column is not None and column < len(row) else ''

    settings = {}
    for row in rows[start + 1:]:
        item_id = value(row, HEAD_ID)
        if not item_id:
            continue
        settings.pop(item_id.casefold(), None)  # keep the place of the last row of the id
        settings[item_id.casefold()] = (item_id, value(row, HEAD_TICK).casefold() in TICKS,
                                        value(row, head_value))
    return list(settings.values())

# ====== MODULE: run_report ======
"""What a run did, as an Excel file: one row per item (what was made, what was skipped and
why) and a sheet with the run's figures: when, how long, in which mode, and the warnings.
The file is written when the user asks for it and where the user says; the program keeps
no file of its own. No screen is needed here."""
import re
from dataclasses import dataclass, field
from datetime import datetime

from app_info import APP_NAME, VERSION
from setting_file import write_book

SHEET, SUMMARY = 'ผลการรัน', 'สรุป'
HEADINGS = ('Item ID', 'ชื่อข้อ', 'งาน', 'ผล', 'รายละเอียด')
SUMMARY_HEADINGS = ('รายการ', 'ค่า')
ENDED_WELL = 'เสร็จ'


@dataclass
class RunReport:
    work: str          # the screen: ทำ T2B โค้ด, แตก Code ข้อ Numeric, คิวงาน
    project: str
    started: datetime
    duration: str      # as the screen says it: 2:48 นาที
    mode: str          # BG · เร็ว
    ending: str        # ENDED_WELL, or why the run stopped
    rows: list         # [(item id, label, work, result, detail)], in the order of the screen
    warnings: list = field(default_factory=list)  # [(time, text)] logged while it ran

    def counts(self):
        """{result: number of items}, in the order the results first appear."""
        found = {}
        for *_, result, _ in self.rows:
            found[result] = found.get(result, 0) + 1
        return found

    def summary(self):
        """The second sheet, as rows of (name, value)."""
        rows = [SUMMARY_HEADINGS,
                ('โปรแกรม', f'{APP_NAME} {VERSION}'),
                ('งาน', self.work),
                ('โปรเจกต์', self.project),
                ('เริ่มรัน', f'{self.started:%Y-%m-%d %H:%M:%S}'),
                ('ใช้เวลา', self.duration),
                ('โหมด', self.mode),
                ('จบแบบ', self.ending),
                ('จำนวนข้อ', len(self.rows))]
        rows += list(self.counts().items())
        rows.append(('คำเตือนระหว่างรัน', f'{len(self.warnings)} รายการ'))
        rows += [(f'คำเตือน {stamp}', text) for stamp, text in self.warnings]
        return rows

    def file_name(self):
        """A name for the file (no extension), safe for Windows."""
        name = f'รายงาน {self.work} - {self.project} {self.started:%Y%m%d-%H%M}'
        return re.sub(r'\s+', ' ', re.sub(r'[\\/:*?"<>|]+', ' ', name)).strip()


def write_report(path, report):
    write_book(path, (SHEET, [HEADINGS, *report.rows], (16, 52, 10, 16, 64)),
               (SUMMARY, report.summary(), (22, 110)))

# ====== MODULE: work_queue ======
"""The work queue: items chosen on the T2B and the Numeric screen, run together later with
one Update Data. It is shared by every screen, and kept in the program's settings: closing
the program, or losing it in the middle of a run, loses neither the work that waits nor the
fact that Lychee still needs its Update Data."""
import json
import time
from dataclasses import asdict, dataclass

from PyQt6.QtCore import QObject, pyqtSignal

from rules import CODED_SUFFIX, DEFAULT_MODE, MODES, Answers

T2B, NUMERIC = 't2b', 'numeric'
KIND_TEXT = {T2B: 'T2B', NUMERIC: 'Numeric'}
# wait: not run yet · saved: made and saved in Lychee, Update Data still to run ·
# ok: finished · skip: Lychee or the rules said no (see the note)
STATE_TEXT = {'wait': 'รอรัน', 'saved': 'รอ Update Data', 'ok': 'สำเร็จ', 'skip': 'ข้าม'}
STORE_KEY = 'queue'  # in the program's settings: the queue as JSON
FIELDS = ('kind', 'item_id', 'choice', 'label', 'state', 'note')


@dataclass
class Entry:
    kind: str        # T2B or NUMERIC
    item_id: str
    choice: str      # T2B: key in rules.MODES · Numeric: the Type (ปี, บาท …)
    label: str = ''  # the item's label, for the list
    state: str = 'wait'
    note: str = ''   # what happened to it

    @property
    def key(self):
        return self.kind, self.item_id.casefold()

    @property
    def plan(self):
        """What the run will do with the item, as shown in the queue."""
        if self.kind == T2B:
            mode = MODES.get(self.choice, MODES[DEFAULT_MODE])
            return f'{mode.name} · {mode.short}'
        return f'สร้าง {self.item_id}{CODED_SUFFIX} · Type “{self.choice}”'

    @property
    def detail(self):
        """The plan in full, for the tooltip."""
        if self.kind == T2B:
            mode = MODES.get(self.choice, MODES[DEFAULT_MODE])
            return f'{mode.name} · {mode.detail}'
        return (f'อ่านค่าที่มีคนตอบของ {self.item_id} แล้วสร้าง {self.item_id}{CODED_SUFFIX} '
                f'หนึ่ง Code ต่อหนึ่งค่า ชื่อ Code เช่น “25 {self.choice}”')


class WorkQueue(QObject):
    changed = pyqtSignal()

    def __init__(self, parent=None, store=None):
        """`store`: the program's settings (QSettings, or what has its value / setValue /
        remove / sync). With one, the queue the last session left is taken back and every
        change is kept at once; without one the queue lives as long as the program."""
        super().__init__(parent)
        self.project = ''       # the Lychee window title the entries belong to
        self.project_name = ''
        self.entries = []
        self.store = store
        self.restored = None    # (number of entries, when they were kept) taken back at the start
        if store is not None:
            self.load(store.value(STORE_KEY, ''))
            self.changed.connect(self.keep)

    # ----- kept between sessions ------------------------------------------

    def dump(self):
        """The queue as text for load()."""
        return json.dumps({'project': self.project, 'project_name': self.project_name,
                           'kept': time.strftime('%Y-%m-%d %H:%M'),
                           'entries': [asdict(entry) for entry in self.entries]}, ensure_ascii=False)

    def load(self, text):
        """Take the queue that dump() wrote. What cannot be used is left out and nothing is
        raised: a queue kept by another version, or a damaged one, must never stop the
        program from starting. -> the number of entries taken."""
        try:
            data = json.loads(text) if isinstance(text, str) and text else None
        except ValueError:
            data = None
        if not isinstance(data, dict) or not isinstance(data.get('project'), str) or not data['project']:
            return 0
        rows = data.get('entries')
        entries, seen = [], set()
        for row in rows if isinstance(rows, list) else ():
            entry = self._entry(row)
            if entry is not None and entry.key not in seen:
                seen.add(entry.key)
                entries.append(entry)
        if not entries:
            return 0
        name, kept = data.get('project_name'), data.get('kept')
        self.project, self.project_name = data['project'], name if isinstance(name, str) else ''
        self.entries = entries
        self.restored = (len(entries), kept if isinstance(kept, str) else '')
        return len(entries)

    @staticmethod
    def _entry(row):
        """An Entry from what dump() wrote of it, or None when it cannot be one."""
        if not isinstance(row, dict) or not all(isinstance(row.get(name), str) for name in FIELDS):
            return None
        entry = Entry(*(row[name] for name in FIELDS))
        if entry.kind not in KIND_TEXT or entry.state not in STATE_TEXT or not entry.item_id.strip():
            return None
        if entry.kind == T2B and entry.choice not in MODES:
            return None  # a scale this version does not have: running it would be a guess
        return entry

    def keep(self):
        """Every change goes to the settings at once: a run may end without a goodbye."""
        if self.entries:
            self.store.setValue(STORE_KEY, self.dump())
        else:
            self.store.remove(STORE_KEY)
        self.store.sync()

    # ----- the entries -----------------------------------------------------

    def __len__(self):
        return len(self.entries)

    def other_project(self, project):
        """Does the queue hold work of another project than `project`?"""
        return bool(self.entries) and project != self.project

    def add(self, kind, project, project_name, rows):
        """`rows`: [(item id, choice, label)]. An item already queued for the same kind gets
        the new choice and waits again. -> (new entries, entries replaced)."""
        if self.other_project(project):
            raise ValueError('the queue holds another project')
        self.project, self.project_name = project, project_name
        where = {entry.key: index for index, entry in enumerate(self.entries)}
        added = replaced = 0
        for item_id, choice, label in rows:
            entry = Entry(kind, item_id, choice, label)
            if entry.key in where:
                self.entries[where[entry.key]] = entry
                replaced += 1
            else:
                where[entry.key] = len(self.entries)
                self.entries.append(entry)
                added += 1
        if added or replaced:
            self.changed.emit()
        return added, replaced

    def waiting(self, kind=None):
        return [entry for entry in self.entries
                if entry.state == 'wait' and kind in (None, entry.kind)]

    @property
    def needs_update(self):
        """Items are saved in Lychee but its Update Data has not run."""
        return any(entry.state == 'saved' for entry in self.entries)

    def boxes(self):
        """The T2B work still to do, as Lychee.run_queue wants it, or None."""
        entries = self.waiting(T2B)
        if not entries:
            return None
        return [entry.item_id for entry in entries], {entry.item_id: entry.choice for entry in entries}

    def coded(self):
        """The Numeric work still to do: [(item id, Type)], or None."""
        return [(entry.item_id, entry.choice) for entry in self.waiting(NUMERIC)] or None

    def remove(self, entries):
        keep = [entry for entry in self.entries if not any(entry is gone for gone in entries)]
        if len(keep) != len(self.entries):
            self.entries = keep
            self._emptied()
            self.changed.emit()

    def clear(self, finished_only=False):
        keep = [entry for entry in self.entries if finished_only and entry.state in ('wait', 'saved')]
        if len(keep) != len(self.entries):
            self.entries = keep
            self._emptied()
            self.changed.emit()

    def _emptied(self):
        if not self.entries:
            self.project = self.project_name = ''

    def stage(self, kind, finished, skipped, extra=()):
        """A part of the queue is saved in Lychee (Update Data not run yet). `finished`: the
        new item ids (S1BOX, S1_C); `skipped`: [(item id, why)]; `extra`: T2B: [(item id,
        text)] of the items that only got a Weight · Numeric: {item id: Answers}."""
        by_id = {entry.item_id.casefold(): entry for entry in self.entries
                 if entry.kind == kind and entry.state == 'wait'}

        def mark(item_id, state, note):
            entry = by_id.get(item_id.casefold())
            if entry is not None:
                entry.state, entry.note = state, note

        suffix = 'BOX' if kind == T2B else CODED_SUFFIX
        for target in finished:
            item_id = target[:-len(suffix)] if target.upper().endswith(suffix.upper()) else target
            note = f'สร้าง {target} แล้ว'
            if kind == NUMERIC and isinstance(extra, dict) and isinstance(extra.get(item_id), Answers):
                note += f' · {len(extra[item_id].values)} Code'
            mark(item_id, 'saved', note)
        if kind == T2B:
            for item_id, text in extra:  # Weight only: saved in Item Definition, no Update Data
                mark(item_id, 'ok', text)
        for item_id, reason in skipped:
            mark(item_id, 'skip', reason)
        self.changed.emit()

    def updated(self):
        """Update Data ran: what was saved is finished."""
        for entry in self.entries:
            if entry.state == 'saved':
                entry.state = 'ok'
        self.changed.emit()

    def counts(self):
        """{state: number of entries}, with every state present."""
        found = dict.fromkeys(STATE_TEXT, 0)
        for entry in self.entries:
            found[entry.state] += 1
        return found

# ====== MODULE: lychee_ui ======
"""Drive the visible Lyche-Epoch Windows interface."""
import csv
import io
import re
import threading
import time
from contextlib import contextmanager
from dataclasses import dataclass

import pywintypes
import win32api
import win32con
import win32gui
import win32process
from pywinauto import keyboard, mouse
from pywinauto.controls.uiawrapper import UIAWrapper
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo

import background
import posted_input
from clipboard import (COPY_QUIET, PASTE_SETTLE, CopyWatch, PasteWatch, clipboard_owner_pid,
                       clipboard_sequence, clipboard_text, note_own_clipboard)
from errors import Cancelled, UnsupportedItem, WorkflowError
from rules import (DEFAULT_MODE, MODES, Item, answered_in, box_conditions,
                   box_size, boxes, category_details, coded_rows, numeric_catalog, parse_catalog,
                   parse_category_list, plan_weights, raw_columns, unit_text, visible_condition)
from rules import cell as spreadsheet_cell

MAIN_RE = re.compile(r'^Lyche-Epoch\s+<.+>$', re.I)
ITEM_DEF = r'^Item Definition\s*-\s*Lyche-Epoch'
PROCESS = r'^Data Processing\s*-\s*Lyche-Epoch'
RAW = r'^Raw Data\s*-\s*Lyche-Epoch'
CATEGORIZE = r'^Categorize$'
# A message of the grid component itself, not of Lychee: it refuses what was just done to a
# grid. Live it came once while 41 Codes were written (BG, in a queue; not read then), and
# once while P1_1_C was written: "OpenClipboard Failed (... CLIPBRD_E_CANT_OPEN)", the grid's
# own copy had found the clipboard busy (see copy()). It is read like Lychee's own messages.
GRID_MESSAGE = r'^SpreadsheetGear$'
LYCHEE_ERROR = r'^Error\s*-\s*Lyche-Epoch'  # 'Unknown Error Occurred.': Lychee closes after it
# A log line that starts with this is a warning: Lychee did something the run did not expect
# and the run went on by itself. The screen shows it as one (Lychee.warn, Workbench.task_log).
WARN_MARK = '⚠ '
UPDATE_WAIT = 'รอ Update Data จาก Lychee'  # the stage while Lychee runs Update Data
UPDATE_BEAT = 30  # seconds between the log lines that say this wait is still on
GRID_SETTLE = .6  # seconds a grid of Lychee is given after a paste, before the next key
GRID_WORK_LIMIT = 8  # and at most this much longer while Lychee is still working on it
DIALOGS = (r'^Information\s*-\s*Lyche', r'^Confirm\s*-\s*Lyche', r'^Error\s*-\s*Lyche', GRID_MESSAGE)
GRID_ITEMS = (160, 193, 800, 529)
GRID_EDIT = (81, 233, 510, 535)
GRID_PROCESS = (125, 170, 800, 528)
GRID_CATEGORIES = (126, 324, 630, 524)
GRID_RAW = (377, 206, 1000, 600)
TAB_EDIT = 'pnlEdit'      # tabs of the project window
TAB_RAW = 'pnlDataView'
TAB_ITEMS = 'tabPageItemList'
TAB_DETAILS = 'tabPageEditItemList'
TAB_CATEGORIES = 'tabPageEditCategoryList'
FIND = r'^Find and Replace$'
FIND_TRIES = 3
CATEGORY_LIMIT = 60
DEEP_AFTER = .8  # seconds a wait looks at top-level windows alone, see Lychee.pacer()
# BG: the user may copy something in another program while a grid of Lychee is being copied.
# What is then on the clipboard is not Lychee's, and the copy is asked for again this often.
COPY_RESENDS = 2
# A value to paste is put on the clipboard again this often when another program replaced it
# before the paste was sent, and the clipboard is waited for this many seconds to come to
# rest (PasteWatch); after that the paste is sent anyway, and what was written is read back.
PASTE_PUTS = 3
PASTE_PATIENCE = 2
# BG: a key of the real keyboard that goes down while a posted key or click is on its way
# is worked into it by Lychee (posted_input.Disturbed). What starts at a fixed place of a
# grid, or only copies, is sent again this many times at most.
KEY_TRIES = 6
# A window whose cells came back wrong, or whose keys were disturbed, is cancelled (nothing
# of it was confirmed) and written again: this many times in all.
WRITE_TRIES = 3


def table(text):
    return [list(row) for row in csv.reader(io.StringIO(text), delimiter='\t')]


class UnreadableTable(WorkflowError):
    """A grid of Lychee was copied, and what came is not a table (table_at)."""


class FillMismatch(WorkflowError):
    """What was read back from a window is not what was written there (edit_box,
    fill_coded, write_weights). Nothing of that window has been confirmed: its OK was not
    pressed. Who opened the window cancels it and writes it again (WRITE_TRIES)."""


class KeysDisturbed(FillMismatch):
    """BG: a key of the real keyboard went down while a posted key or click was on its way
    to Lychee, and it could not simply be sent again (a paste, a selection made from where
    the grid stood). What the window holds now is not known: it is written again."""


def repeatable(command):
    """Can the keys of `command` be sent again from the start when one of them was
    disturbed? Yes when they begin at a fixed place of the grid (Ctrl+Home), select all of
    it, or copy: sending them twice ends where sending them once does."""
    return command.startswith('^{HOME}') or command in ('^a', '^c')


def fill_fault(item_id, saved, answers, definitions, scale):
    """What is wrong with `saved`, the rows read back from Categorize after the Box rows
    were written (edit_box), told with what was read; None when they are as asked.
    `answers`: the labels of the original answer rows in order; `definitions`: (Box name,
    codes) as written."""
    def told(values):
        return '“' + ', '.join(value or '(ว่าง)' for value in values) + '”'

    names = [spreadsheet_cell(row, 1) for row in saved]
    wanted = [key for key, _ in definitions]
    if len(saved) != scale + len(definitions):
        return (f'จำนวนแถวของ BOTTOM/TOP Box ไม่ตรงกับที่กำหนด (อ่านได้ {len(saved)} แถว '
                f'ควรเป็น {scale + len(definitions)} แถว: {told(names)})')
    if names[:scale] != list(answers):
        return f'ลำดับคำตอบเดิมเปลี่ยนไป ระบบหยุดก่อนบันทึก (อ่านได้ {told(names[:scale])})'
    if names[scale:] != wanted:
        return (f'ลำดับชื่อ Box ที่กรอกไม่ตรง ระบบหยุดก่อนบันทึก (อ่านได้ {told(names[scale:])} '
                f'ควรเป็น {told(wanted)})')
    read = tuple(visible_condition(item_id, spreadsheet_cell(row, 4)) for row in saved)
    if read != (*((n,) for n in range(1, scale + 1)), *(codes for _, codes in definitions)):
        conditions = [spreadsheet_cell(row, 4) for row in saved[scale:]]
        return f'ช่วงคะแนน Box ที่กรอกไม่ตรง ระบบหยุดก่อนบันทึก (อ่านได้ {told(conditions)})'
    if any(spreadsheet_cell(row, 2).upper() == 'NA' for row in saved):
        return 'ยังมีแถว NA อยู่ใน Categorize'
    return None


def coded_fault(target, written, rows):
    """What is wrong with the rows read back from the Categorize of a Numeric item
    (fill_coded), with what was read at the first row that differs; None: they are the
    (label, condition) `rows` that were written. Blanks in a condition do not count."""
    def squeezed(text):
        return ''.join(text.split()).casefold()

    read = [(spreadsheet_cell(row, 1), spreadsheet_cell(row, 4)) for row in written]
    same = [got[0] == want[0] and squeezed(got[1]) == squeezed(want[1])
            for got, want in zip(read, rows)]
    if len(read) == len(rows) and all(same):
        return None
    said = f'ชื่อ Code หรือเงื่อนไขของ {target} ที่กรอกไม่ตรง ระบบหยุดก่อนบันทึก (อ่านได้ {len(read)} แถว'
    if len(read) != len(rows):
        said += f' ควรเป็น {len(rows)} แถว'
    if not all(same):
        at = same.index(False)
        said += (f' · แถว {at + 1} อ่านได้ “{read[at][0] or "(ว่าง)"}” เงื่อนไข “{read[at][1] or "(ว่าง)"}” '
                 f'ควรเป็น “{rows[at][0]}” เงื่อนไข “{rows[at][1]}”')
    return said + ')'


def as_label(text):
    """What a label of Lychee (a WPF Label) shows for `text`, and what UI Automation reads
    from it: the first single underscore marks the access key and is not shown, and a
    doubled underscore is shown once. Seen live: TOPBOX shows item QDA_3 as 'QDA3'.
    A text box shows the text as it is."""
    at = 0
    while at < len(text):
        at = text.find('_', at)
        if at < 0:
            break
        if at + 1 < len(text) and text[at + 1] != '_':
            text = text[:at] + text[at + 1:]
            break
        at += 2
    return text.replace('__', '_')


def label_names(shown, item_id):
    """Does the label text `shown` name the item `item_id`?"""
    shown = (shown or '').strip()
    return shown in (item_id, as_label(item_id))


@dataclass(frozen=True)
class Timing:
    """Pauses between UI actions; `standard` matches version 1.0.7."""
    name: str
    poll: float
    key_pause: float
    nav_pause: float
    after_key: float
    after_click: float
    after_point: float
    after_shortcut: float


TIMINGS = {
    'fast': Timing('fast', poll=.04, key_pause=.01, nav_pause=.002, after_key=.035,
                   after_click=.07, after_point=.035, after_shortcut=.07),
    'standard': Timing('standard', poll=.16, key_pause=.025, nav_pause=.025, after_key=.08,
                       after_click=.13, after_point=.07, after_shortcut=.15),
}


class Parts:
    """Controls of one Lychee window by AutomationId. Every search of a window takes
    0.15–0.2 s whatever its size, so the controls a step needs are found together in one
    search (Lychee.parts). One that was not there yet, or was there twice, is looked up the
    usual way when it is first used."""

    def __init__(self, lychee, window, found):
        self.lychee, self.window, self.found = lychee, window, found

    def __getitem__(self, aid):
        control = self.found.get(aid)
        if control is None:
            control = self.found[aid] = self.lychee.ctrl(self.window, aid)
        return control


def own_window_in_front():
    """Is the foreground window one of this program's own?"""
    try:
        front = win32gui.GetForegroundWindow()
        return bool(front) and win32process.GetWindowThreadProcessId(front)[1] == win32api.GetCurrentProcessId()
    except pywintypes.error:
        return False


class StopSignal(threading.Event):
    """Set by the Stop button, or by holding Esc while the workflow runs.

    `own_only` (set while Lychee is worked on off-screen, BG): the keyboard is the user's
    then, and an Esc pressed in another program is theirs too. Esc stops the run only while
    a window of this program is in front."""

    def __init__(self, in_front=own_window_in_front):
        super().__init__()
        self._watching = threading.Event()
        self._in_front = in_front
        self.own_only = False

    def escape_counts(self):
        return not self.own_only or self._in_front()

    def watch_escape(self):
        self._watching.set()
        win32api.GetAsyncKeyState(win32con.VK_ESCAPE)

        def loop():
            while self._watching.is_set() and not self.is_set():
                if win32api.GetAsyncKeyState(win32con.VK_ESCAPE) & 0x8000 and self.escape_counts():
                    self.set()
                    return
                time.sleep(.03)

        threading.Thread(target=loop, name='esc-watch', daemon=True).start()

    def unwatch(self):
        self._watching.clear()


class Lychee:
    def __init__(self, log=lambda _: None, timing=TIMINGS['fast'], stop=None):
        self.log = log
        self.t = timing
        self.stop = stop if stop is not None else threading.Event()
        self.uia = IUIA()
        self.main = None
        self.pid = None
        self.project = ''
        self.search = True  # look items up with Lychee's Find (off after it fails in a run)
        self._fixed = {}    # controls looked up once per window, see fixed()
        # True while Lychee is worked on in BG mode (offscreen()): its windows are off-screen,
        # so UIA calls them all "offscreen", and nothing takes the screen, the mouse or the
        # keyboard from the user: buttons go through UI Automation, grid clicks and keys are
        # posted to Lychee's window (background.post_click, posted_input).
        self.background = False
        self._last_click = (0.0, None)  # (time, point) of the last posted click in BG mode
        self._copy_warned = False       # the warning of copy() is given once a run
        self.disturbed = 0              # posted keys and clicks the real keyboard got into
        self._held_noted = False        # the line of keys_held() is given once a run

    # ----- pacing -------------------------------------------------------

    def warn(self, text):
        """A log line about something unexpected that the run got past by itself."""
        self.log(WARN_MARK + text)

    def check(self):
        if self.stop.is_set():
            raise Cancelled('หยุดตามคำสั่งผู้ใช้')

    def sleep(self, seconds):
        if seconds > 0 and self.stop.wait(seconds):
            self.check()

    def wait(self, description, fn, seconds=12, poll=None):
        if poll is None:
            poll = max(self.t.poll, min(.5, seconds / 400))
        end = time.monotonic() + seconds
        last = None
        while True:
            self.check()
            try:
                value = fn()
                if value:
                    return value
            except Cancelled:
                raise
            except Exception as exc:
                last = exc
            if time.monotonic() >= end:
                break
            self.sleep(poll)
        detail = f' ({last})' if last else ''
        raise WorkflowError(f'รอ {description} เกินเวลา{detail}{self.open_report()}')

    def open_report(self):
        """What Lychee is showing, for the message of a step that timed out: the titles of
        its open windows and the text of an open message box."""
        if not self.pid or self.main is None:
            return ''
        try:
            titles = self.top_windows()
            names = [title for handle, title in titles if handle != self.main.handle]
            box = self.dialog(None, titles)
            text = f' · ข้อความที่ค้าง: “{self.message_text(box)}”' if box is not None else ''
            return f' · Lychee เปิดอยู่: {", ".join(names) or "ไม่มีหน้าต่างย่อย"}{text}'
        except Exception:  # the report must never hide the timeout itself
            return ''

    # ----- windows ------------------------------------------------------

    def top_windows(self):
        """(handle, title) of visible top-level windows of the attached process."""
        found = []

        def collect(handle, _):
            if win32gui.IsWindowVisible(handle) and (
                    self.pid is None
                    or win32process.GetWindowThreadProcessId(handle)[1] == self.pid):
                title = win32gui.GetWindowText(handle)
                if title:
                    found.append((handle, title))
            return True

        win32gui.EnumWindows(collect, None)
        return found

    @staticmethod
    def wrap(handle_or_element):
        return UIAWrapper(UIAElementInfo(handle_or_element))

    def shown(self, control, area=None):
        """Is the control on show? Off-screen (BG mode) every control reports offscreen, so
        there a control counts as shown when it has a size and lies inside `area` (the
        rectangle of the window or list it belongs to)."""
        if not self.background:
            return control.is_visible()
        try:
            handle = control.handle
            if handle:
                return bool(win32gui.IsWindowVisible(handle))
            rect = control.rectangle()
            if rect.width() <= 0 or rect.height() <= 0:
                return False
            if area is None:
                return True
            return (rect.left < area.right and rect.right > area.left
                    and rect.top < area.bottom and rect.bottom > area.top)
        except Exception:
            return False

    def area(self, window):
        """The rectangle `shown` checks against in BG mode (none for a minimised window,
        whose controls keep their normal-state positions)."""
        if not self.background:
            return None
        handle = self.root(window.handle) if window.handle else 0
        if handle and win32gui.IsIconic(handle):
            return None
        return window.rectangle()

    def owned_windows(self, parent):
        return [(w, w.window_text()) for w in parent.descendants(control_type='Window')
                if self.shown(w)]

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        regex = re.compile(pattern, re.I)
        titles = self.top_windows() if titles is None else titles
        matches = [handle for handle, title in titles if regex.search(title)]
        if len(matches) == 1:
            return self.wrap(matches[0])
        if parent is not None and not matches:
            owned = self.owned_windows(parent) if owned is None else owned
            hits = [w for w, title in owned if regex.search(title)]
            if len(hits) == 1:
                return hits[0]
        return None

    def pacer(self):
        """For the polls of a wait on one of Lychee's windows or message boxes. They are
        top-level windows, found by their title at no cost, while the search inside the
        parent for an owned window takes 0.4 s on a big window (live: 25 % of the time of
        opening an item went there). So the polls look at the top-level windows alone and
        the search inside the parent stays as a fallback, now and then.
        -> a function saying whether this poll may search inside the parent."""
        allowed = [time.monotonic() + DEEP_AFTER]

        def deep():
            if time.monotonic() < allowed[0]:
                return False
            allowed[0] = time.monotonic() + DEEP_AFTER
            return True
        return deep

    def window(self, pattern, parent=None, seconds=12):
        deep = self.pacer()
        return self.wait(pattern, lambda: self.find_window(pattern, parent if deep() else None),
                         seconds)

    @staticmethod
    def gone(handle):
        return not (win32gui.IsWindow(handle) and win32gui.IsWindowVisible(handle))

    def wait_closed(self, description, window, pattern, parent=None, seconds=12):
        """Wait until `window` has gone: by its handle, which costs nothing (by its title,
        with the search inside `parent`, for a window without a handle)."""
        handle = getattr(window, 'handle', None)
        if handle:
            self.wait(description, lambda: self.gone(handle), seconds)
        else:
            self.wait(description, lambda: self.find_window(pattern, parent) is None, seconds)

    def dialog(self, parent, titles=None):
        titles = self.top_windows() if titles is None else titles
        owned = None
        for pattern in DIALOGS:
            regex = re.compile(pattern, re.I)
            if parent is not None and owned is None and not any(
                    regex.search(title) for _, title in titles):
                owned = self.owned_windows(parent)
            box = self.find_window(pattern, parent, titles, owned)
            if box is not None:
                return box
        return None

    def attach(self, expected=None):
        self.pid = None
        projects = [(h, t) for h, t in self.top_windows() if MAIN_RE.match(t)]
        if expected:
            projects = [(h, t) for h, t in projects if t == expected]
        if not projects:
            raise WorkflowError('ไม่พบหน้าต่างโปรเจกต์ Lyche-Epoch · เปิดโปรเจกต์ให้ขึ้นหน้าหลัก '
                                '(แท็บ Edit) แล้วกดเชื่อมต่ออีกครั้ง')
        if len(projects) > 1:
            names = ', '.join(t for _, t in projects)
            raise WorkflowError(f'พบโปรเจกต์ Lyche-Epoch เปิดอยู่ {len(projects)} โปรเจกต์ ({names}) '
                                '· ปิดให้เหลือโปรเจกต์ที่ต้องการเพียงหนึ่งโปรเจกต์ แล้วกดเชื่อมต่ออีกครั้ง')
        handle, self.project = projects[0]
        self.main = self.wrap(handle)
        self.pid = win32process.GetWindowThreadProcessId(handle)[1]
        # A connect that was killed half way may have left Lychee's windows off-screen.
        if background.recover(self.pid):
            self.warn('คืนตำแหน่งหน้าต่าง Lychee ที่ค้างจากการเชื่อมต่อครั้งก่อนแล้ว')
        return self.project

    # ----- controls -----------------------------------------------------

    def controls(self, window, **attrs):
        area = self.area(window)
        return [w for w in window.descendants(**attrs) if self.shown(w, area)]

    def by_id(self, window, aid, visible_only=True):
        """Descendants with this AutomationId, searched natively by UIA.

        `visible_only=False` for windows kept off-screen, which UIA reports as offscreen.
        """
        dll = self.uia.UIA_dll
        condition = self.uia.iuia.CreatePropertyCondition(dll.UIA_AutomationIdPropertyId, aid)
        found = window.element_info.element.FindAll(dll.TreeScope_Descendants, condition)
        result = []
        area = self.area(window) if visible_only else None
        for index in range(found.Length):
            control = self.wrap(found.GetElement(index))
            if not visible_only or self.shown(control, area):
                result.append(control)
        return result

    def by_ids(self, window, aids, visible_only=True):
        """by_id for several AutomationIds in ONE search: {aid: [controls]}."""
        dll, iuia = self.uia.UIA_dll, self.uia.iuia
        condition = None
        for aid in aids:
            one = iuia.CreatePropertyCondition(dll.UIA_AutomationIdPropertyId, aid)
            condition = one if condition is None else iuia.CreateOrCondition(condition, one)
        found = window.element_info.element.FindAll(dll.TreeScope_Descendants, condition)
        result = {aid: [] for aid in aids}
        area = self.area(window) if visible_only else None
        for index in range(found.Length):
            element = found.GetElement(index)
            aid = element.CurrentAutomationId
            if aid in result:
                control = self.wrap(element)
                if not visible_only or self.shown(control, area):
                    result[aid].append(control)
        return result

    def parts(self, window, *aids):
        """The controls `aids` of a window that has just opened, found in one search (see
        Parts). The window is searched once: what is not found now is found when used."""
        try:
            found = self.by_ids(window, aids)
        except Cancelled:
            raise
        except Exception:  # the one search is a saving, never a reason to stop
            found = {}
        return Parts(self, window, {aid: options[0] for aid, options in found.items()
                                    if len(options) == 1})

    def ctrl(self, window, aid=None, title=None, kind=None, seconds=5, visible_only=True):
        def match():
            if aid is not None:
                options = self.by_id(window, aid, visible_only)
                if title is not None:
                    options = [w for w in options if w.window_text() == title]
                if kind is not None:
                    options = [w for w in options if w.element_info.control_type == kind]
            else:
                attrs = {}
                if title is not None:
                    attrs['title'] = title
                if kind is not None:
                    attrs['control_type'] = kind
                options = (self.controls(window, **attrs) if visible_only
                           else window.descendants(**attrs))
            return options[0] if len(options) == 1 else None
        return self.wait(aid or title, match, seconds)

    def fixed(self, window, aid, visible_only=True):
        """`ctrl` for a control that lives as long as its window (a ribbon button, a tab):
        looked up once, as every search of a Lychee window takes about 0.2 s."""
        key = (window.handle, aid)
        control = self._fixed.get(key)
        if control is None:
            control = self._fixed[key] = self.ctrl(window, aid, visible_only=visible_only)
        return control

    # ----- focus and input ----------------------------------------------

    @staticmethod
    def root(handle):
        if not handle or not win32gui.IsWindow(handle):
            return 0
        try:
            return win32gui.GetAncestor(handle, win32con.GA_ROOT) or handle
        except pywintypes.error:
            return 0

    def try_activate(self, handle):
        try:
            win32gui.SetForegroundWindow(handle)
        except pywintypes.error:
            pass
        foreground = win32gui.GetForegroundWindow()
        if self.root(foreground) == handle:
            return
        current = win32api.GetCurrentThreadId()
        foreign_thread_ids = set()
        for candidate in (foreground, handle):
            if self.root(candidate):
                try:
                    foreign_thread_ids.add(win32process.GetWindowThreadProcessId(candidate)[0])
                except pywintypes.error:
                    continue
        attached = []
        try:
            for thread_id in foreign_thread_ids - {0, current}:
                try:
                    win32process.AttachThreadInput(current, thread_id, True)
                    attached.append(thread_id)
                except pywintypes.error:
                    continue
            win32gui.BringWindowToTop(handle)
            win32gui.SetForegroundWindow(handle)
        except pywintypes.error:
            pass
        finally:
            for thread_id in reversed(attached):
                try:
                    win32process.AttachThreadInput(current, thread_id, False)
                except pywintypes.error:
                    pass

    def foreground(self, window):
        self.check()
        handle = self.root(window.handle)
        if not handle:
            raise WorkflowError('หน้าต่าง Lychee ที่เลือกปิดหรือเปลี่ยนไป กรุณากดเชื่อมต่อใหม่')
        if self.background:
            return  # BG: clicks and keys are posted to the window; the screen stays the user's
        if self.root(win32gui.GetForegroundWindow()) == handle:
            return
        if win32gui.IsIconic(handle):
            win32gui.ShowWindow(handle, win32con.SW_RESTORE)
        for _ in range(4):
            self.try_activate(handle)
            for _ in range(6):
                if self.root(win32gui.GetForegroundWindow()) == handle:
                    return
                self.sleep(.05)
        raise WorkflowError('นำหน้าต่าง Lychee ขึ้นด้านหน้าไม่สำเร็จ กรุณาเปิดโปรเจกต์ในแท็บ Edit แล้วกดเชื่อมต่อใหม่')

    def click(self, window, aid=None, title=None, kind=None, control=None):
        if control is None:
            control = self.ctrl(window, aid, title, kind)
        if not control.is_enabled():
            # A window takes a moment to wake up after the dialog over it has closed.
            try:
                self.wait(f'ปุ่ม {aid or title}', control.is_enabled, 2)
            except Cancelled:
                raise
            except WorkflowError:
                raise WorkflowError(f'ปุ่ม {aid or title} ใช้งานไม่ได้ในหน้าปัจจุบัน') from None
        if self.background:
            # UI Automation needs no focus; a minimised project window stays minimised.
            self.check()
            if not self.press(control):
                raise WorkflowError(f'กดปุ่ม {aid or title} เบื้องหลังไม่ได้ · ลองใช้โหมด Preview')
        else:
            self.foreground(window)
            if not self.press(control):
                control.click_input()
        self.sleep(self.t.after_click)

    @staticmethod
    def press(control):
        """Activate a control through UI Automation instead of the mouse.

        Lychee's WPF buttons can ignore synthetic mouse clicks, e.g. while a
        remote-desktop session such as AnyDesk is connected. WPF runs an
        Invoke asynchronously, so a button that opens a modal message box
        does not block here. Returns False when the control has no suitable
        pattern, so the caller can fall back to a mouse click.
        """
        kind = control.element_info.control_type
        try:
            if kind == 'CheckBox':
                control.toggle()
            elif kind == 'RadioButton':
                control.select()
            else:
                control.invoke()
        except Exception:  # pattern not supported by this control
            return False
        return True

    def point(self, window, anchor):
        self.foreground(window)
        if win32gui.GetWindowPlacement(window.handle)[1] == win32con.SW_SHOWMAXIMIZED:
            win32gui.ShowWindow(window.handle, win32con.SW_RESTORE)
            self.sleep(.2)
        x, y, width, height = anchor
        rect = window.rectangle()
        if rect.width() < width * .72 or rect.height() < height * .72:
            raise WorkflowError('ขนาดหน้าต่าง Lychee เล็กกว่าที่รองรับ')
        dest = (rect.left + round(x * rect.width() / width),
                rect.top + round(y * rect.height() / height))
        self.click_at(window, dest)

    def click_at(self, window, dest):
        self.check()
        window_root = self.root(window.handle)
        if self.background:
            if not window_root:
                raise WorkflowError('หน้าต่าง Lychee ที่จะคลิกปิดไปแล้ว')
            # WPF counts clicks itself: a second posted click on the same spot within the
            # double-click time is a double-click, which opens the grid cell for editing
            # (live: Box conditions were typed into a label cell). Wait it out.
            gap = win32gui.GetDoubleClickTime() / 1000 + .08
            for attempt in range(KEY_TRIES):
                last_time, last_point = self._last_click
                near = (last_point and abs(last_point[0] - dest[0]) <= 8
                        and abs(last_point[1] - dest[1]) <= 8)
                if near and time.monotonic() - last_time < gap:
                    self.sleep(gap - (time.monotonic() - last_time))
                try:
                    background.post_click(window_root, dest, self.check, self.keys_held)
                    self._last_click = (time.monotonic(), dest)
                    break
                except posted_input.Disturbed as exc:
                    # A click picks its cell whatever was picked before: it is made again
                    # (after the double-click time, as it is on the same spot).
                    self._last_click = (time.monotonic(), dest)
                    self.key_disturbed(exc, attempt)
                except posted_input.Blocked as exc:
                    raise WorkflowError(f'ส่งคลิกให้หน้าต่าง Lychee เบื้องหลังไม่ได้: {exc}'
                                        f'{self.open_report()}') from exc
                except OSError as exc:
                    raise WorkflowError(str(exc)) from exc
            self.sleep(self.t.after_point)
            return
        hit_root = self.root(win32gui.WindowFromPoint(dest))
        if not window_root or hit_root != window_root:
            raise WorkflowError('ตาราง Lychee ถูกหน้าต่างอื่นบัง หรือหน้าต่างไม่ตรงกับขั้นตอน')
        mouse.click(coords=dest)
        self.sleep(self.t.after_point)

    def post(self, window, command, pause):
        """BG: the keys of `command` posted to a window of Lychee (posted_input). Lychee is
        not in front and the real keyboard is not used."""
        handle = self.root(window.handle)
        # The window is made active inside Lychee for its keys, and one without
        # WS_EX_NOACTIVATE can come to the front then (seen with a window of the tests).
        # background.Hidden has styled it long before; this makes sure of it.
        background.mark(handle)
        for attempt in range(KEY_TRIES):
            try:
                posted_input.send(handle, command, pause, self.check, self.keys_held)
                return
            except posted_input.Disturbed as exc:
                self.key_disturbed(exc, attempt, repeatable(command))
            except posted_input.Blocked as exc:
                raise WorkflowError(f'ส่งปุ่มให้หน้าต่าง Lychee เบื้องหลังไม่ได้: {exc}'
                                    f'{self.open_report()}') from exc

    def key_disturbed(self, fault, attempt, again=True):
        """BG: the real keyboard got into a posted key or click (posted_input.Disturbed,
        try number `attempt`). `again`: what was sent may be sent again, and the caller
        does so; when it may not, or was tried KEY_TRIES times: KeysDisturbed."""
        self.disturbed += 1
        if self.disturbed == 1:
            self.log('มีการกดคีย์บอร์ดหรือเมาส์จริงตรงกับจังหวะที่โปรแกรมส่งปุ่มให้ Lychee · '
                     'โปรแกรมส่งซ้ำหรือกรอกใหม่เอง ไม่ต้องทำอะไร')
        if not again or attempt >= KEY_TRIES - 1:
            raise KeysDisturbed(f'{fault} · สิ่งที่อยู่ในหน้าต่างนี้ของ Lychee อาจไม่ตรงกับที่โปรแกรมกรอก '
                                'ระบบหยุดก่อนบันทึก') from fault

    def keys_held(self, names):
        """BG: a Shift, Ctrl, Alt or Windows key (or a mouse button, for a click) is held
        down on the real keyboard, and the keys for Lychee wait until it is let go."""
        if not self._held_noted:
            self._held_noted = True
            self.log(f'รอให้ปล่อย{", ".join(names)} · โปรแกรมไม่ส่งปุ่มให้ Lychee ระหว่างที่ปุ่มนี้ถูกกดค้าง '
                     '(เพื่อไม่ให้ Lychee อ่านเป็นปุ่มผสม) แล้วทำต่อเองเมื่อปล่อย')

    def keys(self, window, command, pause=None):
        self.foreground(window)
        pause = self.t.key_pause if pause is None else pause
        if self.background:
            self.post(window, command, pause)
        else:
            keyboard.send_keys(command, pause=pause, with_spaces=True, vk_packet=False)
        self.sleep(self.t.after_key)

    def clipboard_shortcut(self, window, key, settle=True):
        self.foreground(window)
        if self.background:
            self.post(window, f'^{key.lower()}', self.t.key_pause)
        else:
            win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
            try:
                win32api.keybd_event(ord(key), 0, 0, 0)
                win32api.keybd_event(ord(key), 0, win32con.KEYEVENTF_KEYUP, 0)
            finally:
                win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
        if settle:
            self.sleep(self.t.after_shortcut)

    copy_quiet = COPY_QUIET

    def copied_by_lychee(self):
        """Is what is on the clipboard Lychee's copy? Asked without opening the clipboard.
        True too when the clipboard has no owner to tell by."""
        owner = clipboard_owner_pid()
        return owner is None or owner == self.pid

    def copy(self, window, seconds=3):
        """Ctrl+C in a grid of Lychee, and the text it put on the clipboard. The clipboard
        is not opened while Lychee may still be working on it (CopyWatch): opening it every
        20 ms to look made Lychee's own copy fail now and then, with 'OpenClipboard Failed'
        in a SpreadsheetGear box (live: P1_1_C, the first try of a real run; and most likely
        the box of the trial that ended Lychee).

        BG: the keyboard is the user's, and they may copy something in another program at
        this very moment. What another program put on the clipboard is not read as the
        grid: the copy is asked for again (COPY_RESENDS times; after that it is read as it
        is, with a warning, rather than stopping a run on a guess)."""
        watch = CopyWatch(self.copy_quiet)
        self.clipboard_shortcut(window, 'C', settle=False)
        resent = [0]

        def copied():
            if not watch.ready():
                return None
            foreign = self.background and not self.copied_by_lychee()
            if foreign and resent[0] < COPY_RESENDS:
                resent[0] += 1
                watch.again()
                self.clipboard_shortcut(window, 'C', settle=False)
                return None
            if foreign and not self._copy_warned:
                self._copy_warned = True
                self.warn('Clipboard ถูกโปรแกรมอื่นใช้ระหว่างที่อ่านตารางของ Lychee · '
                          'ถ้าขั้นถัดไปแจ้งว่าอ่านตารางไม่ได้ ให้รันใหม่โดยงด Copy ระหว่างรัน')
            value = clipboard_text()
            if not value:
                watch.again()
            elif not foreign:
                note_own_clipboard()  # the program's doing: given back at the end of the run
            return value

        return self.wait('ข้อมูลที่คัดลอกจากตาราง Lychee', copied, seconds, poll=.02)

    paste_settle = PASTE_SETTLE

    def put_for_paste(self, value):
        """`value` on the clipboard, and the clipboard at rest, before a grid of Lychee is
        told to paste it. Returns the clipboard's sequence number with `value` on it.

        The programs that watch the clipboard open it when something new is put there, and
        a grid that pastes at that moment shows 'OpenClipboard Failed' in a SpreadsheetGear
        box (a real run in BG stopped so, see clipboard.PASTE_SETTLE). The clipboard is not
        opened by this program while it waits (PasteWatch). When another program put
        something else there meanwhile (the user copied), `value` is put again."""
        for _ in range(PASTE_PUTS):
            clipboard_text(value)
            watch = PasteWatch(self.paste_settle, self.copy_quiet)
            end = time.monotonic() + PASTE_PATIENCE
            while not (watch.ready() or watch.replaced() or time.monotonic() >= end):
                self.sleep(.01)
            if not watch.replaced():
                break
        return watch.mine

    def paste(self, window, value):
        """Ctrl+V of `value` in a grid of Lychee. BG: when the clipboard was changed by
        another program between putting `value` there and the paste, the grid may have got
        something else. What was written is read back before anything is confirmed
        (item_weights, edit_box, fill_coded), so this only says why that check may fail."""
        mine = self.put_for_paste(value)
        self.clipboard_shortcut(window, 'V')
        if self.background and clipboard_sequence() != mine and not self.copied_by_lychee():
            self.warn('Clipboard ถูกเปลี่ยนระหว่างที่โปรแกรมวางค่าลงตารางของ Lychee (มีการ Copy '
                      'จากโปรแกรมอื่น) · โปรแกรมจะอ่านค่าที่กรอกกลับมาตรวจก่อนบันทึกเสมอ '
                      '· ถ้าแจ้งว่าค่าไม่ตรง ให้รันข้อนั้นใหม่')

    @staticmethod
    def read(control):
        """The text in a control (a text box, or a label)."""
        try:
            return control.get_value().strip()
        except AttributeError:
            return control.window_text().strip()

    def value(self, window, aid):
        return self.read(self.ctrl(window, aid))

    def message_text(self, dialog):
        return ' '.join(w.window_text() for w in dialog.descendants(control_type='Text'))

    def no_open_message(self):
        """Stop when a Lychee message box is still open, e.g. the Update Data result that
        is left for the user to confirm: it blocks the project window."""
        box = self.dialog(self.main)
        if box is not None:
            raise WorkflowError(f'Lychee ยังเปิดข้อความค้างอยู่ ({self.message_text(box)}) · '
                                'กด OK ในหน้าต่าง Lychee ก่อน แล้วลองใหม่')

    def message(self, parent, expected, button='OK', seconds=15, waiting=None):
        """Wait for Lychee's message box, check its text and press `button` (None: leave it
        open for the user). `waiting` is called at every look while the box is not there.
        Returns the message box."""
        deep = self.pacer()

        def shown():
            if waiting is not None:
                waiting()
            return self.dialog(parent if deep() else None)

        box = self.wait(f'ข้อความ {expected}', shown, seconds)
        inside = box.descendants()  # one pass: what it says and its buttons
        content = ' '.join(w.window_text() for w in inside
                           if w.element_info.control_type == 'Text')
        if not re.search(expected, content, re.I):
            raise WorkflowError(f'Lychee แจ้ง: {content}')
        if button is not None:
            area = self.area(box)
            buttons = [w for w in inside if w.element_info.control_type == 'Button'
                       and w.window_text() == button and self.shown(w, area)]
            self.answer(box, button, buttons[0] if len(buttons) == 1 else None)
        return box

    def answer(self, box, button, control=None):
        """Press `button` of a message box and see the box off, so that the next wait for a
        message never meets this one on its way out."""
        handle = getattr(box, 'handle', None)
        self.click(box, title=button, kind='Button', control=control)
        if handle:
            try:
                self.wait('ปิดข้อความของ Lychee', lambda: self.gone(handle), 3)
            except Cancelled:
                raise
            except WorkflowError:  # still there: go on as before 1.14.1 did
                pass

    def close(self, window):
        """Close a window of Lychee as its X button does: Alt+F4, or in BG (where no real
        key is used) by asking the window to close."""
        if not window.handle or not win32gui.IsWindow(window.handle):
            return
        if self.background:
            self.check()
            if not win32gui.IsWindowEnabled(self.root(window.handle)):
                # A dialog is over it. Alt+F4 would have gone to that dialog, never to the
                # window under it: nothing is closed behind a message of Lychee.
                raise WorkflowError(f'ปิดหน้าต่าง {window.window_text()} ของ Lychee ไม่ได้ '
                                    f'เพราะมีหน้าต่างหรือข้อความเปิดทับอยู่{self.open_report()}')
            self.ask_to_close(window)
            self.sleep(self.t.after_key)
        else:
            self.keys(window, '%{F4}')

    @staticmethod
    def ask_to_close(window):
        """Ask a window to close, through UI Automation (WM_CLOSE when that is refused)."""
        try:
            window.iface_window.Close()
        except Exception:
            try:
                win32gui.PostMessage(window.handle, win32con.WM_CLOSE, 0, 0)
            except pywintypes.error:
                pass  # it has gone meanwhile

    def main_view(self, aid, title):
        self.click(self.main, aid)
        return self.window(title, self.main)

    # ----- grids --------------------------------------------------------

    def table_at(self, window, anchor):
        """The whole grid at `anchor` (Ctrl+Home, Ctrl+Shift+End, copy).

        The heading row of the Processing List is fixed: Ctrl+Home goes to the first row
        under it and the copy is the data rows alone. A list with ONE row is therefore one
        row of ten columns (seen live: the first TOPBOX row of a project; until 1.23.3 two
        rows were asked of every grid and the run stopped there). An empty list comes as
        the heading row and an empty row, because the last used cell is in the heading."""
        self.point(window, anchor)
        self.keys(window, '^{HOME}^+{END}')
        rows = table(self.copy(window))
        width = max(map(len, rows), default=0)
        if len(rows) < (1 if anchor == GRID_PROCESS else 2) or width < 3:
            first = next((value.strip() for row in rows for value in row if value.strip()), '')
            raise UnreadableTable('Lychee ไม่ได้ส่งตารางที่เลือกมาในรูปแบบที่อ่านได้ '
                                  f'(ได้ {len(rows)} แถว {width} คอลัมน์ ขึ้นต้นด้วย “{first[:40]}”)')
        return rows

    def cell(self, window, anchor, row, column, click=True):
        """Go to a cell of the grid at `anchor`. `click=False`: the grid has the keyboard
        already, move by keys alone."""
        if click:
            self.point(window, anchor)
        command = '^{HOME}'
        if row:
            command += f'{{DOWN {row}}}'
        if column:
            command += f'{{RIGHT {column}}}'
        self.keys(window, command, pause=self.t.nav_pause)

    def cell_text(self, window, anchor, row, column, settled=False):
        """Go to a cell and copy it. `settled`: the grid has the keyboard already (it was
        just read), so BG moves by keys alone: a posted click on the spot of the last one
        has to wait out the double-click time. When that copies nothing, the cell is
        clicked after all."""
        if settled and self.background:
            self.cell(window, anchor, row, column, click=False)
            try:
                return self.copy(window)
            except Cancelled:
                raise
            except WorkflowError:
                pass
        self.cell(window, anchor, row, column)
        return self.copy(window)

    def catalog(self, win):
        items, all_ids = parse_catalog(self.table_at(win, GRID_ITEMS))
        if not items:
            raise WorkflowError('อ่าน Item ID / Item Type จาก Item Definition ไม่สำเร็จ')
        return items, all_ids

    def categories(self, win, anchor=GRID_EDIT, count=4, click=True):
        """The category rows of a grid as (grid row, cells). `click` as in cell()."""
        if click:
            self.point(win, anchor)
        self.keys(win, f'^{{HOME}}+{{RIGHT {count - 1}}}+{{DOWN {CATEGORY_LIMIT - 1}}}',
                  pause=self.t.nav_pause)
        rows = table(self.copy(win))
        # Keep the grid row index even when the copied selection includes headers.
        result = [(index, row) for index, row in enumerate(rows)
                  if spreadsheet_cell(row, 0).isdigit() and spreadsheet_cell(row, 1)]
        if not result:
            raise WorkflowError('อ่านหมวดคำตอบของข้อที่เลือกไม่ได้')
        if len(result) >= CATEGORY_LIMIT:
            raise WorkflowError(f'หมวดคำตอบมีมากกว่า {CATEGORY_LIMIT - 1} แถว เกินกว่าที่โปรแกรมรองรับ')
        return result

    # ----- workflow steps -----------------------------------------------

    @contextmanager
    def offscreen(self, user, veil=False):
        """Lychee worked on in BG: its windows are kept off-screen (background.Hidden, which
        this yields) and nothing is taken from the user. Buttons go through UI Automation,
        grid clicks and keys are posted to Lychee's window, and a focus guard hands the
        foreground back to the window the user is in whenever Lychee takes it. `user`: the
        window that was in front when the work began. Esc counts only in this program's own
        window meanwhile (StopSignal.own_only)."""
        screen = background.Hidden(self.pid, self.main.handle, user_window=user or None,
                                   guard=True, veil=veil)
        self.background = True
        self.stop.own_only = True
        try:
            with screen:
                yield screen
        finally:
            self.background = False
            self.stop.own_only = False

    def give_back(self, handle):
        """Bring back the window that was in front before Lychee was used (Box Studio).

        Preview: Lychee's grids are worked with the real keyboard and the clipboard, so
        Lychee has to be in front meanwhile; this returns the screen to the user's window
        as soon as that is done. (BG never takes the screen: see offscreen().)
        """
        handle = self.root(handle)
        if not handle:
            return
        try:
            if self.pid and win32process.GetWindowThreadProcessId(handle)[1] == self.pid:
                return
            self.try_activate(handle)
        except pywintypes.error:
            pass

    # ----- background reading (connect) --------------------------------

    def open_quietly(self, window, aid, title, parent):
        """Press a button through UI Automation only (no mouse, keyboard or focus) and
        wait for the window it opens."""
        control = self.ctrl(window, aid, visible_only=False)
        if not control.is_enabled():
            raise WorkflowError(f'ปุ่ม {aid} ใช้งานไม่ได้ในหน้าปัจจุบัน')
        self.check()
        if not self.press(control):
            raise WorkflowError(f'กดปุ่ม {aid} ผ่าน UI Automation ไม่ได้')
        return self.window(title, parent)

    def close_quietly(self, window, parent):
        """Close a Lychee window without saving, through UI Automation (WM_CLOSE as fallback)."""
        handle = window.handle
        if not handle or not win32gui.IsWindow(handle):
            return
        self.ask_to_close(window)

        deep = self.pacer()

        def closed():
            if not win32gui.IsWindow(handle) or not win32gui.IsWindowVisible(handle):
                return True
            box = self.dialog(parent if deep() else None)
            if box is not None:
                text = self.message_text(box)
                if not re.search(r'will not be saved', text, re.I):
                    raise WorkflowError(f'Lychee แจ้งระหว่างปิดหน้าต่าง: {text}')
                self.press(self.ctrl(box, title='Yes', kind='Button', visible_only=False))
            return False

        self.wait(f'ปิดหน้าต่าง {window.window_text()}', closed, 10)

    def read_definition(self, expected, read, what):
        """`read(Item Definition window)` with Lychee kept off-screen (BG). Nothing is
        changed: the tab is switched back to Item List and Item Definition is closed without
        saving. The grids are read with keys posted to Lychee and the clipboard; the screen,
        the mouse and the keyboard stay with the user (offscreen())."""
        user = self.root(win32gui.GetForegroundWindow())
        self.attach(expected)
        if user and win32process.GetWindowThreadProcessId(user)[1] == self.pid:
            user = 0
        if self.find_window(ITEM_DEF) or self.find_window(PROCESS):
            raise WorkflowError('ปิด Item Definition หรือ Data Processing ที่เปิดค้าง แล้วลองใหม่')
        self.no_open_message()
        self.log(f'พบโปรเจกต์ Lychee · กำลังอ่าน {what} ของ Item Definition เบื้องหลัง')
        with self.offscreen(user, veil=True) as screen:
            win = self.main_view('btnEditItem4Editor', ITEM_DEF)
            try:
                result = read(win)
            finally:
                try:
                    self.show_tab(win, TAB_ITEMS)  # Lychee may reopen on the last tab
                except WorkflowError:
                    pass
                finally:
                    self.close(win)
                    self.wait('ปิด Item Definition', lambda: self.find_window(ITEM_DEF) is None)
        self.log(f'อ่านเบื้องหลังเสร็จ · ซ่อนหน้าต่าง Lychee {screen.parked} ครั้ง')
        return result

    def category_list(self, expected=None):
        """Item Definition > Category Detail List, read with Lychee kept off-screen (BG):
        (SA / Loop SA items, every item id casefolded, {item id casefold: CodeRange}).

        One table holds every item, its type, its label and its answer codes, so one copy
        replaces opening Data Processing and every Edit Item.
        """
        def read(win):
            self.show_tab(win, TAB_CATEGORIES)
            return self.category_rows(win)

        return parse_category_list(self.read_definition(expected, read, 'Category Detail List'))

    def scan(self, expected=None, found=None):
        """Connect: the SA / Loop SA items, the ids whose xxBOX already exists and every
        item's answer codes ({item id: CodeRange or reason}), all from one table.
        `found(project, items)` is called as soon as the items are known."""
        items, all_ids, codes = self.category_list(expected)
        if not items:
            raise WorkflowError('ไม่พบข้อ SA หรือ Loop SA ใน Item Definition')
        if found is not None:
            found(self.project, items)
        built = [item.id for item in items if item.target.casefold() in all_ids]
        return self.project, items, built, self.codes_for([item.id for item in items], codes)

    @staticmethod
    def codes_for(item_ids, codes):
        return {item_id: codes.get(item_id.casefold(),
                                   'ไม่พบหมวดคำตอบของข้อนี้ใน Category Detail List')
                for item_id in item_ids}

    def read_codes(self, item_ids, expected=None, found=lambda results: None,
                   progress=lambda percent, text: None):
        """Read the answer codes of `item_ids` again; `found({item id: CodeRange or reason})`."""
        progress(10, f'อ่านรหัสคะแนน {len(item_ids)} ข้อจาก Category Detail List')
        results = self.codes_for(item_ids, self.category_list(expected)[2])
        found(results)
        read = sum(1 for value in results.values() if not isinstance(value, str))
        progress(100, f'อ่านรหัสคะแนนครบ {read} ข้อ')
        return read

    def show_tab(self, window, aid, kind=None):
        tab = self.ctrl(window, aid, kind=kind, visible_only=False)
        self.check()
        if tab.is_selected():
            return
        try:
            tab.select()
        except Exception:  # SelectionItem pattern not offered: press it instead
            if not self.press(tab):
                raise WorkflowError(f'เปิดแท็บ {tab.window_text()} ของ Lychee ไม่ได้')
        self.wait(f'แท็บ {tab.window_text()}', tab.is_selected, 5)

    def category_rows(self, win):
        """The Category Detail List grid as copied rows; the grid may still be filling right
        after the tab is shown, so a short or unreadable copy is tried again."""
        reason = 'ตารางว่าง'
        for _ in range(3):
            try:
                rows = self.table_at(win, GRID_ITEMS)
            except WorkflowError as exc:
                reason = str(exc)
            else:
                if category_details(rows):
                    return rows
            self.sleep(.6)
        raise WorkflowError(f'อ่าน Category Detail List ของ Item Definition ไม่ได้ ({reason})')

    def item_weights(self, definition, item, weights='code'):
        """Check one item's scale in Edit Item and write its Weight when it is not the one
        the mode asks for (rules.Mode.weights). Returns (scale, changed, plan).

        When the Weight read back is not the one written, or the real keyboard got into a
        key (FillMismatch), Edit Item is cancelled and the item is done again, WRITE_TRIES
        times in all; then the item is left out (UnsupportedItem) and the run goes on.

        A message of the grid itself (GRID_MESSAGE, e.g. 'OpenClipboard Failed' when its
        paste found the clipboard busy): the box is closed, Edit Item cancelled and the
        item done again, once; a second message stops the run with nothing more sent."""
        tries, refused = 1, False
        while True:
            try:
                done = self.write_weights(definition, item, weights)
                break
            except Cancelled:
                raise
            except WorkflowError as fault:
                box = self.find_window(GRID_MESSAGE)
                if box is not None and refused:
                    raise WorkflowError(
                        f'ตารางของ Lychee แจ้งอีกครั้งระหว่างใส่ Weight ของ {item.id}: '
                        f'“{self.message_text(box)}” · ระบบหยุดโดยไม่ส่งปุ่มใดเข้าตารางอีก '
                        '· ปิดข้อความนั้นแล้วกด Cancel ที่หน้าต่าง Edit Item เอง') from fault
                if box is not None:
                    refused = True
                    self.close_grid_message(
                        fault, f'{item.id} · ตารางของ Lychee แจ้งระหว่างใส่ Weight',
                        'โปรแกรมยกเลิกการแก้ข้อนี้แล้วกรอกใหม่เอง ไม่ต้องทำอะไร')
                elif not isinstance(fault, FillMismatch):
                    raise
                left = self.find_window(r'^Edit Item$', definition)
                if left is not None:
                    self.dismiss_editor(left, definition, 'btnClose')
                if box is None:
                    if tries >= WRITE_TRIES:
                        raise UnsupportedItem(str(fault)) from fault
                    self.warn(f'{item.id} · {fault} · โปรแกรมกรอกข้อนี้ใหม่เอง ไม่ต้องทำอะไร')
                tries += 1
        if tries > 1:
            self.log(f'{item.id} · กรอกใหม่สำเร็จ')
        return done

    def write_weights(self, definition, item, weights):
        """item_weights, once. FillMismatch: the Weight read back is not the one written
        (Edit Item is cancelled already) or a key was disturbed (it may still be open)."""
        editor = self.open_item(definition, item)
        category_rows = self.categories(editor)
        try:
            plan = plan_weights(category_rows, weights)
        except UnsupportedItem:
            self.dismiss_editor(editor, definition, 'btnClose')
            raise
        if not plan.needs_fill:
            self.dismiss_editor(editor, definition, 'btnClose')
            return plan.scale, False, plan
        self.cell(editor, GRID_EDIT, plan.first_row, 2)
        self.paste(editor, '\r\n'.join(map(str, plan.target)))
        actual = [row for _, row in self.categories(editor)]

        def same(text, number):
            try:
                return float(text) == number
            except ValueError:
                return False

        if len(actual) != len(category_rows) or not all(
                same(spreadsheet_cell(r, 2), n) for r, n in zip(actual[:plan.scale], plan.target)):
            got = ' '.join(spreadsheet_cell(r, 2) or '–' for r in actual[:plan.scale])
            # Leave Lychee as it was: Cancel the edit. item_weights() writes it again, and
            # in the end leaves the item out, so the run goes on with the others instead
            # of stopping with Edit Item open.
            self.dismiss_editor(editor, definition, 'btnClose')
            raise FillMismatch(f'ใส่ Weight {" ".join(map(str, plan.target))} ไม่สำเร็จ '
                               f'(Lychee แสดง {got}) · ยกเลิกการแก้ข้อนี้แล้ว')
        self.dismiss_editor(editor, definition, 'btnOk')
        return plan.scale, True, plan

    def open_item(self, definition, item):
        """Select `item` in Item Definition and open its Edit Item window.

        Lychee's own Find jumps straight to the item (whole cell only: B1 never lands on
        B10). Walking down Item List row by row, as before 1.9.2, is kept for when Find
        cannot be driven or does not land on the item.
        """
        editor = self.find_item(definition, item) if self.search else None
        if editor is None:
            self.log(f'{item.id} · เลื่อนหาข้อในตาราง Item List')
            editor = self.walk_to_item(definition, item)
        return editor

    def find_item(self, definition, item):
        """Edit Item of `item`, reached with Find on Item Detail List; None when Find is not
        available or keeps landing on another item (a cell elsewhere with the same text)."""
        for _ in range(FIND_TRIES):
            if not self.find_next(definition, item.id):
                self.search = False  # do not wait for Find again in this run
                return None
            self.click(definition, 'ribbonButtonEdit',
                       control=self.fixed(definition, 'ribbonButtonEdit'))
            editor = self.window(r'^Edit Item$', definition)
            if self.value(editor, 'txtItemId') == item.id:
                return editor
            self.dismiss_editor(editor, definition, 'btnClose')
        return None

    def find_next(self, definition, text):
        """Press Find Next in Lychee's Find and Replace for a cell that is exactly `text`
        (Match entire cells only), on Item Detail List, then close the Find window so it
        covers nothing. Uses UI Automation only; Replace is never touched.
        Returns False when the Find window cannot be driven."""
        try:
            if not self.fixed(definition, TAB_DETAILS, visible_only=False).is_selected():
                self.show_tab(definition, TAB_DETAILS)
            self.press_find_next(self.open_finder(definition), text)
            self.wait('ปิดหน้าต่าง Find and Replace', lambda: self.find_window(FIND) is None, 3)
            return True
        except Cancelled:
            raise
        except Exception as exc:  # Find is a convenience: the row-by-row way still works
            self.warn(f'ใช้ Find ของ Lychee ไม่ได้ ({exc}) · จะเลื่อนหาข้อในตารางแทน')
            try:  # never leave the Find window over Lychee's grid
                finder = self.find_window(FIND)
                if finder is not None:
                    win32gui.PostMessage(finder.handle, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
            return False

    def open_finder(self, definition):
        """Lychee's Find and Replace window, opened from Item Definition.

        Lychee's Find button TYPES Ctrl+F with the real keyboard (seen live 2026-12-07: each
        press made a real Ctrl, F, as a program makes them). Real keys go to the window in
        front. In Preview that is Lychee. In BG it is the user's program: the Find window
        never opened (a real run of 1.23.3 walked to every item instead), and the user's
        program got a Ctrl+F. So in BG the button is never pressed: the grid is clicked
        (posted) and Ctrl+F is posted to Item Definition, which opened the window in the
        same look, Lychee not in front; Find Next and Edit then reached the item."""
        finder = self.find_window(FIND)
        if finder is not None:
            return finder
        if not self.background:
            self.click(definition, 'ribbonButtonFind',
                       control=self.fixed(definition, 'ribbonButtonFind'))
            return self.window(FIND, seconds=5)
        self.point(definition, GRID_ITEMS)
        for last in (False, True):
            try:
                self.keys(definition, '^f')
            except KeysDisturbed:
                pass  # the real keyboard got into it: look whether the window came, send again
            try:
                return self.window(FIND, seconds=5 if last else 2)
            except Cancelled:
                raise
            except WorkflowError:
                if last:
                    raise

    def press_find_next(self, finder, text):
        # Lychee makes the Find window anew every time, so its controls are read each time:
        # one search for the four of them (one pass over the window when that finds less).
        wanted = ('comboBoxFind', 'checkBoxEntireCells', 'buttonFindNext', 'buttonClose')
        try:
            parts = {aid: options[0] for aid, options
                     in self.by_ids(finder, wanted, visible_only=False).items() if len(options) == 1}
        except Cancelled:
            raise
        except Exception:
            parts = {}
        if len(parts) < len(wanted):
            parts = {c.element_info.automation_id: c for c in finder.descendants()}
        try:
            box = parts['comboBoxFind'].descendants(control_type='Edit')[0]
            whole, find_next, close = (parts[aid] for aid in (
                'checkBoxEntireCells', 'buttonFindNext', 'buttonClose'))
        except (KeyError, IndexError) as exc:
            raise WorkflowError(f'หน้าต่าง Find and Replace ไม่มีส่วน {exc}') from exc
        box.iface_value.SetValue(text)
        if not whole.get_toggle_state():
            whole.toggle()
        if box.get_value() != text or not whole.get_toggle_state():
            raise WorkflowError('ตั้งค่าหน้าต่าง Find and Replace ไม่สำเร็จ')
        self.check()
        find_next.invoke()
        close.invoke()

    def walk_to_item(self, definition, item):
        """Edit Item of `item`, reached by its row in Item List (Ctrl+Home, then down)."""
        self.show_tab(definition, TAB_ITEMS)
        self.cell(definition, GRID_ITEMS, item.row, item.column)
        # The grid works through the arrow keys one by one: a far row answers the copy late.
        if self.copy(definition, 3 + item.row * .04).strip() != item.id:
            raise WorkflowError(f'ตำแหน่งแถวของ {item.id} เปลี่ยนไป กรุณาเชื่อมต่อใหม่')
        self.click(definition, 'ribbonButtonEdit')
        editor = self.window(r'^Edit Item$', definition)
        if self.value(editor, 'txtItemId') != item.id:
            raise WorkflowError('หน้าต่าง Edit Item เปิดคนละข้อ')
        return editor

    def dismiss_editor(self, editor, definition, button):
        """Press OK/Cancel on Edit Item and wait until it is really gone.

        Lychee's Cancel button (btnClose) does not close Edit Item in every
        state, so when Cancel leaves it open the window is closed directly,
        the same as its X button.
        """
        handle = getattr(editor, 'handle', None)

        def gone():
            if handle:
                return self.gone(handle)
            return self.find_window(r'^Edit Item$', definition) is None

        self.click(editor, button)
        try:
            self.wait('ปิดหน้าต่าง Edit Item', gone, 1.5)
            return
        except Cancelled:
            raise
        except WorkflowError:
            if button == 'btnOk':
                box = self.dialog(definition)
                if box is not None:
                    raise WorkflowError(f'Lychee แจ้งหลังกด OK ใน Edit Item: {self.message_text(box)}')
                self.wait('ปิดหน้าต่าง Edit Item หลังกด OK', gone, 10)
                return
        self.close(editor)
        self.wait('ปิดหน้าต่าง Edit Item', gone, 5)

    def save_definition(self, definition):
        self.click(definition, 'ribbonButtonSave')
        deep = self.pacer()

        def save_response():
            titles = self.top_windows()
            inside = definition if deep() else None
            warning = self.find_window(r'^Errors and warnings$', inside, titles)
            if warning is not None:
                return ('warning', warning)
            result = self.dialog(inside, titles)
            return ('result', result) if result is not None else None

        state, warning = self.wait('ผลบันทึก Item Definition', save_response, 30)
        if state == 'warning':
            names = (control.window_text().strip() for control in warning.descendants())
            counts = {int(match[1]) for name in names
                      if (match := re.fullmatch(r'Errors?\s*\(\s*(\d+)\s*\)', name, re.I))}
            if counts != {0}:
                raise WorkflowError('Lychee ไม่แสดง Error (0) ในหน้าบันทึก Item Definition')
            self.click(warning, title='Ignore and save', kind='Button')
            self.message(definition, r'\bSaved\b', seconds=35)
            self.log('กด Ignore and save และ Lychee ยืนยัน Saved แล้ว')
            return
        self.message(definition, r'\bSaved\b', seconds=35)

    def select_source(self, top, item, button='btnSelect'):
        """Pick `item` in the Item List that `button` of `top` opens (TOPBOX: Select;
        Categorize: Select of the condition items) and confirm it."""
        self.log(f'{item.id} · กำลังเลือกข้อใน Item List')
        self.click(top, button)
        selector = self.window(r'^Item List$', top)
        part = self.parts(selector, 'txtKeyWord', 'btnSearch', 'txbID', 'btnSave')
        search = part['txtKeyWord']
        if self.background:
            search.iface_value.SetValue(item.id)
        else:
            self.foreground(selector)
            search.click_input()
            self.paste(selector, item.id)
        self.click(selector, 'btnSearch', control=part['btnSearch'])
        item_key = item.id.casefold()

        def found():
            # Looked up at every poll on purpose: the list is still being filled with what
            # the search found, and this search is the moment it is given for that.
            grid = self.ctrl(selector, 'treeListViewQ', seconds=1)
            # Exact names are matched natively by UIA; scan every label only as a fallback.
            exact = self.controls(grid, title=item.id, control_type='Text')
            matches = []
            if not exact:
                area = self.area(grid)
                for node in grid.descendants(control_type='Text'):
                    label = node.window_text().strip().casefold()
                    if label == item_key:
                        exact.append(node)
                    elif label and label.split(maxsplit=1)[0] == item_key:
                        matches.append(node)
                exact = [node for node in exact if self.shown(node, area)]
                matches = [node for node in matches if self.shown(node, area)]
            candidates = exact or matches
            return (grid, candidates[0]) if len(candidates) == 1 else None

        grid, result = self.wait(f'ผลค้นหา {item.id} ใน Item List', found, 5)
        self.foreground(selector)
        tree_bounds = grid.rectangle()
        label_bounds = result.rectangle()
        left = max(tree_bounds.left, label_bounds.left)
        right = min(tree_bounds.right, label_bounds.right)
        upper = max(tree_bounds.top, label_bounds.top)
        lower = min(tree_bounds.bottom, label_bounds.bottom)
        if left >= right or upper >= lower:
            raise WorkflowError(f'แถว {item.id} อยู่นอกพื้นที่ที่มองเห็นใน Item List')

        # The Loop SA label can extend past the visible tree into the details pane.
        y = (upper + lower) // 2
        center_x = (left + right) // 2
        self.click_at(selector, (min(left + 6, center_x), y))

        def selected():
            return self.read(part['txbID']).casefold() == item_key

        confirmation = f'Item List ยืนยันว่าเลือก {item.id}'
        try:
            self.wait(confirmation, selected, 1.5)
        except Cancelled:
            raise
        except WorkflowError:
            self.warn(f'{item.id} · คลิกแรกยังไม่เลือกแถวใน Item List · คลิกอีกครั้งที่กลางชื่อข้อ')
            self.foreground(selector)
            self.click_at(selector, (center_x, y))
            self.wait(confirmation, selected, 5)

        self.log(f'{item.id} · Lychee ยืนยัน Item ID แล้ว')
        self.click(selector, 'btnSave', control=part['btnSave'])
        return selector

    def number(self, top, ctl, n):
        def chosen():
            if (ctl.selected_text() or '').strip() != str(n):
                self.foreground(top)
                ctl.select(str(n))
            return (ctl.selected_text() or '').strip() == str(n)

        try:  # tried again for a moment: TOPBOX fills the lists once it has the item
            self.wait(f'ช่วงคะแนน {n} ใน TOPBOX', chosen, 3)
        except Cancelled:
            raise
        except WorkflowError as exc:
            raise WorkflowError(f'เลือกช่วงคะแนน {n} ใน TOPBOX ไม่สำเร็จ') from exc

    def set_range(self, top, scale, count, part):
        self.number(top, part['chkTopStart'], 1)
        self.number(top, part['chkTopEnd'], count)
        self.number(top, part['chkBottomEnd'], scale)
        self.number(top, part['chkBottomStart'], scale - count + 1)

    def create_box(self, processing, item, scale):
        self.click(processing, 'rbTopBox', control=self.fixed(processing, 'rbTopBox'))
        top = self.window(r'^TOPBOX$', processing)
        self.select_source(top, item)
        part = self.parts(top, 'lblItemId', 'chkTopStart', 'chkTopEnd', 'chkBottomEnd',
                          'chkBottomStart', 'chkOrgCategory', 'rdoUse', 'btnOK')
        seen = ['']

        def taken():
            seen[0] = part['lblItemId'].window_text()
            return label_names(seen[0], item.id)

        try:  # Item List hands the item over as it closes
            self.wait(f'TOPBOX รับ {item.id}', taken, 5)
        except Cancelled:
            raise
        except WorkflowError:
            shows = f'TOPBOX แสดง “{seen[0].strip()}”' if seen[0].strip() else 'TOPBOX ยังว่างอยู่'
            raise WorkflowError(f'TOPBOX ยังไม่ได้เลือก {item.id} ({shows})'
                                f'{self.open_report()}') from None
        self.set_range(top, scale, box_size(scale), part)
        if part['chkOrgCategory'].get_toggle_state() != 1:
            self.click(top, 'chkOrgCategory', control=part['chkOrgCategory'])
        self.click(top, 'rdoUse', control=part['rdoUse'])
        self.click(top, 'btnOK', control=part['btnOK'])
        self.message(processing, r'\bSaved\b')
        self.wait_closed('ปิดหน้าต่าง TOPBOX', top, r'^TOPBOX$', processing)

    def find_processing_row(self, processing, target):
        end = time.monotonic() + 4
        while True:
            rows = self.table_at(processing, GRID_PROCESS)
            matches = [(ri, ci) for ri, row in enumerate(rows) for ci, value in enumerate(row)
                       if value.strip().casefold() == target.casefold()]
            if matches or time.monotonic() >= end:
                break
            self.sleep(.2)  # a row that was just made may still be on its way into the list
        if len(matches) != 1:
            raise WorkflowError(f'พบแถวเป้าหมาย {target} จำนวน {len(matches)} แถว')
        if self.cell_text(processing, GRID_PROCESS, *matches[0], settled=True).strip() != target:
            raise WorkflowError(f'เลือกแถว {target} ใน Processing List ไม่สำเร็จ')

    def edit_box(self, processing, item, scale, *, low_good=False, resume=False):
        self.find_processing_row(processing, item.target)
        self.click(processing, 'rbEdit', control=self.fixed(processing, 'rbEdit'))
        editor = self.window(r'^Categorize$', processing)
        part = self.parts(editor, 'txtItemId', 'btnDelCat', 'btnUpCat', 'txtInsertCount',
                          'btnAddCat', 'btnOK')
        try:
            self.wait(f'Categorize ของ {item.target}',
                      lambda: self.read(part['txtItemId']) == item.target, 2)
        except Cancelled:
            raise
        except WorkflowError:
            raise WorkflowError(f'Categorize เปิดคนละข้อกับ {item.target}') from None
        # In BG the grid is clicked only where something else had the keyboard last (the
        # window has just opened, a button was pressed): see cell_text() and fill_coded().
        again = not self.background

        indexed = self.categories(editor, GRID_CATEGORIES, 6)
        orig = [row for _, row in indexed]
        has_na = spreadsheet_cell(orig[-1], 2).upper() == 'NA'
        definitions = boxes(scale, low_good)
        initial = orig[:-1] if has_na else orig
        original_scores = tuple((n,) for n in range(1, scale + 1))
        size = box_size(scale)
        expected_codes = (tuple(range(1, size + 1)), *original_scores,
                          tuple(range(scale - size + 1, scale + 1)))

        def codes(rows):
            return tuple(visible_condition(item.id, spreadsheet_cell(row, 4)) for row in rows)

        if codes(initial) != expected_codes:
            if resume:
                self.close(editor)
                self.wait_closed('ปิดหน้าต่าง Categorize', editor, r'^Categorize$', processing)
                return False
            raise WorkflowError(f'โครงสร้าง TOPBOX ที่ Lychee สร้างให้ {item.id} ต่างจากที่คาด')

        known = dict(zip(expected_codes, (spreadsheet_cell(row, 4) for row in initial)))
        try:
            conditions = box_conditions(item.id, scale, known, low_good)
        except ValueError as exc:
            raise WorkflowError(f'เงื่อนไขจาก TOPBOX ไม่ครบ ระบบหยุดก่อนบันทึก ({exc})') from exc

        first_row = indexed[0][0]
        if [index for index, _ in indexed] != list(range(first_row, first_row + len(orig))):
            raise WorkflowError('แถวหมวดคำตอบใน Categorize ไม่ต่อเนื่อง')

        if has_na:
            self.log(f'{item.id} · กำลังลบแถว NA ใน Categorize')
            na_row = indexed[-1][0]
            if (self.cell_text(editor, GRID_CATEGORIES, na_row, 0, settled=True).strip()
                    != orig[-1][0].strip()):
                raise WorkflowError('เลือก ID ของแถว NA ใน Categorize ไม่สำเร็จ')
            if (self.cell_text(editor, GRID_CATEGORIES, na_row, 1, settled=True).strip()
                    != orig[-1][1].strip()):
                raise WorkflowError('เลือกชื่อของแถว NA ใน Categorize ไม่สำเร็จ')
            self.click(editor, 'btnDelCat', control=part['btnDelCat'])
            self.message(editor, rf'Delete\s+ID\s*:\s*{re.escape(orig[-1][0])}\b', 'Yes')

        self.log(f'{item.id} · กำลังจัดลำดับคำตอบและเขียนกลุ่ม Box')
        # Select every original answer row and move the block up once, above Bottom Box.
        first_answer = self.cell_text(editor, GRID_CATEGORIES, first_row + 1, 4, settled=not has_na)
        if visible_condition(item.id, first_answer) != original_scores[0]:
            raise WorkflowError('เลือกแถวคำตอบเดิมที่จะย้ายไม่สำเร็จ')
        self.keys(editor, f'+{{DOWN {scale - 1}}}', pause=self.t.nav_pause)
        self.click(editor, 'btnUpCat', control=part['btnUpCat'])

        reordered = self.categories(editor, GRID_CATEGORIES, 6)
        bottom_row = reordered[scale][0] if len(reordered) == scale + 2 else None
        if bottom_row is None or codes([row for _, row in reordered]) != (
                *original_scores, expected_codes[0], expected_codes[-1]):
            raise WorkflowError('ลำดับหมวดคำตอบหลังย้าย Bottom Box ไม่ตรงกับที่กำหนด')

        self.cell(editor, GRID_CATEGORIES, bottom_row, 1)  # where the new rows go in
        part['txtInsertCount'].set_edit_text(str(len(definitions) - 2))
        self.click(editor, 'btnAddCat', control=part['btnAddCat'])
        self.cell(editor, GRID_CATEGORIES, bottom_row, 1)
        self.paste(editor, '\r\n'.join(name for name, _ in definitions))
        self.cell(editor, GRID_CATEGORIES, bottom_row, 4, again)
        self.paste(editor, '\r\n'.join(conditions))

        saved = [row for _, row in self.categories(editor, GRID_CATEGORIES, 6, again)]
        fault = fill_fault(item.id, saved, [spreadsheet_cell(r, 1) for r in initial[1:scale + 1]],
                           definitions, scale)
        if fault:
            raise FillMismatch(fault)

        self.click(editor, 'btnOK', control=part['btnOK'])
        self.message(processing, r'\bSaved\b')
        self.wait_closed('ปิดหน้าต่าง Categorize', editor, r'^Categorize$', processing)
        self.log(f'{item.target} · บันทึก Categorize แล้ว')
        return True

    def fill_box(self, processing, item, scale, *, low_good=False, resume=False):
        """edit_box, and again in a new Categorize window when the rows read back are not
        the rows written, or the real keyboard got into a key that could not be sent again
        (FillMismatch; seen in a real run in BG, the 8th of 10 items: the Box names read
        back were not the ones pasted). The window is cancelled, so nothing of it is kept,
        and TOPBOX's row is as it was. WRITE_TRIES windows in all.

        A message of the grid itself (GRID_MESSAGE; a real run in BG stopped at the 9th of
        10 items with 'OpenClipboard Failed' after the paste of the Box names): the box is
        closed, the window cancelled and written again, once. A second message stops the
        run with nothing more sent to the grid, as create_coded does."""
        windows, refused = 1, False
        while True:
            try:
                done = self.edit_box(processing, item, scale, low_good=low_good, resume=resume)
                break
            except Cancelled:
                raise
            except WorkflowError as exc:
                box = self.find_window(GRID_MESSAGE)
                if box is not None and refused:
                    raise WorkflowError(
                        f'ตารางของ Lychee แจ้งอีกครั้งระหว่างเขียนกลุ่ม Box ของ {item.id}: '
                        f'“{self.message_text(box)}” · ระบบหยุดโดยไม่ส่งปุ่มใดเข้าตารางอีก '
                        '· ปิดข้อความนั้นแล้วกด Cancel ที่หน้าต่าง Categorize เอง') from exc
                if box is not None:
                    refused = True
                    self.drop_grid_message(processing, item, exc, item.id, 'เขียนกลุ่ม Box')
                elif isinstance(exc, FillMismatch) and windows < WRITE_TRIES:
                    self.cancel_fill(processing, item, exc)
                else:
                    raise
                windows += 1
        if windows > 1:
            self.log(f'{item.target} · กรอกใหม่สำเร็จ')
        return done

    def cancel_fill(self, processing, item, fault, name=None):
        """Cancel the Categorize window that cannot be trusted (`fault`), and an Item List
        left over it, to write it again. With a message of Lychee open nothing is sent and
        `fault` stops the run. `name`: what the log calls the item (its id)."""
        editor = self.find_window(CATEGORIZE, processing)
        if (editor is None or self.dialog(processing) is not None
                or self.find_window(GRID_MESSAGE) is not None
                or self.find_window(LYCHEE_ERROR) is not None):
            raise fault
        self.warn(f'{name or item.id} · {fault} · โปรแกรมยกเลิกหน้าต่าง Categorize นี้ (ยังไม่ได้บันทึก) '
                  'แล้วกรอกใหม่เอง ไม่ต้องทำอะไร')
        chooser = self.find_window(r'^Item List$', processing)
        if chooser is not None:
            self.close_quietly(chooser, processing)
        self.close_quietly(editor, processing)
        self.wait('ปิดหน้าต่าง Categorize',
                  lambda: self.find_window(CATEGORIZE, processing) is None, 5)

    def update(self):
        """Run Update Data. Lychee's "Succeeded" message is left open: the user presses OK,
        so they see for themselves that the data was updated."""
        self.click(self.main, 'btnProcess4Editor')
        self.message(self.main, r'Run\s+process', 'OK')
        self.done_box = self.message(self.main, r'\bSucceeded\b', button=None, seconds=420,
                                     waiting=self.update_beat())

    def update_beat(self, clock=None):
        """-> what to call while Update Data is waited for: every UPDATE_BEAT seconds it logs
        that the wait is still on. Lychee shows nothing for a minute or more (78 s in the
        first real run of a Loop item), and a log that stood still looked like a hang."""
        clock = clock or time.monotonic
        started, told = clock(), [0]

        def beat():
            passed = int(clock() - started)
            if passed >= told[0] + UPDATE_BEAT:
                told[0] = passed - passed % UPDATE_BEAT
                self.log(f'ยังรอ Update Data อยู่ · ผ่านไป {passed // 60}:{passed % 60:02d} นาที '
                         '· Lychee กำลังทำงาน ไม่ต้องกดอะไร')

        return beat

    def run(self, selected_ids, expected, progress=lambda percent, text: None, modes=None,
            hidden=False):
        """Set the Weight and build the Boxes of `selected_ids`. `modes`: {item id: key in
        rules.MODES} says what each item gets (default: Weight = code, Box, Top = high codes).
        Returns (xxBOX items built, [(item id, why skipped)], [(item id, Weight-only result)]).

        `hidden` (BG mode): Lychee's windows stay off-screen while it works and come back
        where they were at the end. In both modes the Update Data result is brought to the
        front, still open, for the user to confirm with OK.
        """
        modes = {item_id.casefold(): MODES[key] for item_id, key in (modes or {}).items()}
        return self.shielded(expected, hidden,
                             lambda: self._run(selected_ids, expected, progress, modes))

    def shielded(self, expected, hidden, work):
        """`work()` in Preview, or with Lychee's windows kept off-screen when `hidden` (BG:
        offscreen(), the screen, the mouse and the keyboard stay with the user).
        Afterwards, Preview: the window the user had in front comes back. BG never took the
        screen, so the user is left in the window they are in. In both, Lychee's Update Data
        result (`self.done_box`), when open, is brought to the front for their OK."""
        user = self.root(win32gui.GetForegroundWindow())
        self.done_box = None
        try:
            if not hidden:
                return work()
            self.attach(expected)
            if user and win32process.GetWindowThreadProcessId(user)[1] == self.pid:
                user = 0
            self.log('ทำงานแบบ BG · ซ่อนหน้าต่าง Lychee ไว้นอกจอ · ใช้เมาส์และคีย์บอร์ดทำงานอื่นได้')
            screen = None
            try:
                with self.offscreen(user) as screen:
                    return work()
            finally:
                if screen is not None:
                    self.log(f'คืนตำแหน่งหน้าต่าง Lychee แล้ว (ซ่อนไว้ {screen.parked} ครั้ง'
                             + (f' · คืนหน้าจอให้ผู้ใช้ {screen.returns} ครั้ง)' if screen.returns else ')'))
        finally:
            box = self.done_box
            if box is not None and box.handle and win32gui.IsWindow(box.handle):
                background.give_foreground(box.handle)  # the user confirms with OK
            elif not hidden:
                self.give_back(user)

    def _run(self, selected_ids, expected, progress, modes):
        eligible, skipped, weighted = self.box_plan(selected_ids, expected, progress, modes)
        if not eligible:
            progress(100, 'ตั้ง Weight เสร็จ' if weighted else 'ไม่มีข้อที่ต้องสร้าง Box')
            return [], skipped, weighted
        progress(40, 'เปิด Data Processing')
        win = self.main_view('btnProcessSetting4Editor', PROCESS)
        finished = self.make_boxes(win, eligible, skipped, progress)
        if not finished:
            self.close(win)
            progress(100, 'ไม่มีข้อที่ต้องสร้าง Box')
            return [], skipped, weighted
        self.save_processing(win, progress)
        progress(94, UPDATE_WAIT)
        self.log('กำลังรอ Update Data จาก Lychee · อาจใช้เวลาหลายนาที ไม่ต้องกดอะไร')
        self.update()
        progress(100, 'Update Data สำเร็จ')
        return finished, skipped, weighted

    def box_plan(self, selected_ids, expected, progress, modes):
        """Item Definition: check the scale of every chosen item and set its Weight (saved
        there). -> ([(Item, scale, mode)] that get a Box, [(item id, why skipped)],
        [(item id, result)] of the modes that only set the Weight)."""
        if not self.background:  # BG attached before hiding (attach would undo the hiding)
            self.attach(expected)
        if self.find_window(ITEM_DEF) or self.find_window(PROCESS):
            raise WorkflowError('ปิด Item Definition หรือ Data Processing ที่เปิดค้างก่อนเริ่มรอบใหม่')
        self.no_open_message()
        progress(2, 'เปิด Item Definition')
        self.log('กำลังเปิด Item Definition เพื่อตรวจข้อที่เลือก')
        win = self.main_view('btnEditItem4Editor', ITEM_DEF)
        self.show_tab(win, TAB_ITEMS)  # the rows of Item List are what the catalog indexes
        current, all_ids = self.catalog(win)
        self.search = True
        self._fixed = {}
        eligible = []
        changes = False
        skipped = []
        weighted = []  # (item id, result) of the modes that only set the Weight
        total = len(selected_ids)
        for n, item_id in enumerate(selected_ids, 1):
            progress(5 + 30 * (n - 1) / total, f'ตรวจสเกลและ Weight · {item_id} ({n}/{total})')
            if item_id.casefold() not in current:
                raise WorkflowError(f'ไม่พบ {item_id} ในโปรเจกต์ที่เชื่อมต่อ')
            item = current[item_id.casefold()]
            mode = modes.get(item_id.casefold(), MODES[DEFAULT_MODE])
            if mode.box and item.target.casefold() in all_ids:
                skipped.append((item.id, f'{item.target} มีอยู่แล้วในโปรเจกต์ (สร้างไว้ก่อนหน้า)'))
                continue
            self.log(f'{item.id} · ตรวจสเกลและ Weight · {mode.name}')
            try:
                scale, changed, plan = self.item_weights(win, item, mode.weights)
            except UnsupportedItem as exc:
                skipped.append((item.id, str(exc)))
                continue
            changes = changes or changed
            wanted = ' '.join(map(str, plan.target))
            if changed:
                was = ' '.join(value or '–' for value in plan.previous)
                self.log(f'{item.id} · Weight เดิม {was} → ใส่ {wanted}')
            if mode.box:
                eligible.append((item, scale, mode))
            else:
                weighted.append((item.id, f'ตั้ง Weight {wanted} แล้ว' if changed
                                 else f'Weight เป็น {wanted} อยู่แล้ว'))
        try:
            self.show_tab(win, TAB_ITEMS)  # Find works on Item Detail List; leave as opened
        except WorkflowError:
            pass
        if changes:
            progress(36, 'บันทึก Weight ใน Item Definition')
            self.save_definition(win)
        self.close(win)
        self.wait('ปิด Item Definition', lambda: self.find_window(ITEM_DEF) is None)
        return eligible, skipped, weighted

    def make_boxes(self, win, eligible, skipped, progress, finished=None):
        """Make the Box of every box_plan item in the open Data Processing `win`, without
        saving it. -> the xxBOX ids made (added to `finished` as they are made); the items
        that were not are added to `skipped`."""
        existing = self.table_at(win, GRID_PROCESS)
        processing_rows = [{value.strip().casefold() for value in row} for row in existing]
        finished = [] if finished is None else finished
        for index, (item, scale, mode) in enumerate(eligible, 1):
            progress(42 + 48 * (index - 1) / len(eligible),
                     f'สร้าง Box · {item.id} ({index}/{len(eligible)})')
            low = mode.low_good
            target = item.target.casefold()
            matches = [row for row in processing_rows if target in row]
            if matches:
                title = f'Create TOPBOX({item.target})'.casefold()
                if len(matches) != 1 or title not in matches[0]:
                    skipped.append((item.id, f'{item.target} มีอยู่ใน Processing List แล้ว'))
                    continue
                self.log(f'{item.target} · พบ TOPBOX ที่มีอยู่ กำลังตรวจเพื่อรันต่อ')
                if not self.fill_box(win, item, scale, low_good=low, resume=True):
                    skipped.append((item.id, f'{item.target} มีการตั้งค่าใน Processing List แล้ว'))
                    continue
            else:
                direction = 'น้อยดี (TB = คะแนนต่ำ)' if low else 'มากดี (TB = คะแนนสูง)'
                self.log(f'{item.id} · ตั้ง Box สำหรับสเกล {scale} คะแนน · {mode.name} · {direction}')
                self.create_box(win, item, scale)
                self.fill_box(win, item, scale, low_good=low)
            finished.append(item.target)
        return finished

    def save_processing(self, win, progress):
        """Save the open Data Processing window and close it."""
        progress(91, 'บันทึก Data Processing')
        self.click(win, 'rbSave')
        self.message(win, r'\bSaved\b', seconds=30)
        self.close(win)
        self.wait('ปิด Data Processing', lambda: self.find_window(PROCESS) is None)

    # ----- Numeric items: answered values -> a coded item -----------------

    def numeric_catalog(self, win):
        """Item Definition > Item List: ({id.casefold(): Numeric / Loop Numeric Item, key
        items left out}, {every item id casefolded})."""
        self.show_tab(win, TAB_ITEMS)
        return numeric_catalog(self.table_at(win, GRID_ITEMS))

    def numeric_scan(self, expected=None, found=None):
        """Connect for the Numeric screen: (project, the Numeric / Loop Numeric items in
        project order, the ids whose xx_C item already exists). Read off-screen, nothing
        changed. `found(project, items)` is called as soon as the items are known."""
        items, all_ids = self.read_definition(expected, self.numeric_catalog, 'Item List')
        items = sorted(items.values(), key=lambda item: item.row)
        if found is not None:
            found(self.project, items)
        return self.project, items, [item.id for item in items if item.coded.casefold() in all_ids]

    def answers(self, item_ids, expected=None, progress=lambda percent, text: None, hidden=False):
        """Read only: {item id: rules.Answers, or why its answers could not be read}."""
        def work():
            self.begin(expected)
            return self.read_answers([Item(item_id, 'NUMERIC', '', 0, 0) for item_id in item_ids],
                                     progress)
        return self.shielded(expected, hidden, work)

    def begin(self, expected):
        if not self.background:  # BG attached before hiding (attach would undo the hiding)
            self.attach(expected)
        if self.find_window(ITEM_DEF) or self.find_window(PROCESS) or self.find_window(RAW):
            raise WorkflowError('ปิด Item Definition, Data Processing หรือ Raw Data ที่เปิดค้าง'
                                'ก่อนเริ่มรอบใหม่')
        self.no_open_message()
        self._fixed = {}

    def read_answers(self, items, progress=lambda percent, text: None, start=5, share=90):
        """The answers to each of `items`, from Raw data > View Raw Data (a viewer: nothing
        is changed). The window is opened once: every item is selected in its tree and one
        Display puts all their columns in the grid; Select All + Copy gives the grid with
        its heading row of item ids, so each column is taken by its heading. An item that
        could not be shown that way is shown on its own (a Display adds its column at the
        right). A Loop item is one row of the tree and one column per sub item ('P1_1(1)',
        'P1_1(2)' …); their answers are counted together. The window is closed and the Edit
        tab shown again afterwards."""
        results = {}
        self.log('กำลังเปิด View Raw Data เพื่ออ่านค่าที่ตอบ')
        self.show_tab(self.main, TAB_RAW, 'TabItem')
        raw = None
        try:
            self.click(self.main, 'btnBrowser')
            raw = self.window(RAW, self.main, 60)
            display = self.ctrl(raw, 'btnDisplay', seconds=30)
            rows, alone = self.show_together(
                raw, display, items, results,
                lambda part, text: progress(start + share * .8 * part, text))
            shown = [item for item in items if item.id not in results and item not in alone]
            for n, item in enumerate(alone, 1):
                progress(start + share * (.8 + .2 * (n - 1) / len(alone)),
                         f'อ่านค่าที่ตอบ · {item.id} ({n}/{len(alone)})')
                try:
                    rows = self.show_column(raw, display, item)
                    shown.append(item)
                except UnsupportedItem as exc:
                    results[item.id] = str(exc)
            if shown:
                rows = self.raw_pages(raw, rows)
            for item in shown:
                try:
                    found = results[item.id] = answered_in(item.id, raw_columns(rows, item.id))
                    self.log((f'{item.id} · Loop {found.subs} ข้อย่อย · ตอบ {found.answered} ครั้ง'
                              if found.subs else f'{item.id} · ตอบ {found.answered} คน')
                             + f' · {len(found.values)} ค่า' + (f' ({found.span})' if found.values else ''))
                except UnsupportedItem as exc:
                    results[item.id] = str(exc)
        finally:
            try:
                if raw is not None:
                    self.close_quietly(raw, self.main)
            finally:
                self.show_tab(self.main, TAB_EDIT, 'TabItem')
        for item in items:
            if isinstance(results[item.id], str):
                self.warn(f'{item.id} · อ่านค่าที่ตอบไม่ได้: {results[item.id]}')
        return {item.id: results[item.id] for item in items}

    def raw_node(self, raw, item):
        """The row of `item` in the item tree of Raw Data. Only the rows on show exist for
        UI Automation, so the tree's own search is used, then the tree is paged through."""
        tree = self.fixed(raw, 'treeListViewQ')
        key = item.id.casefold()

        def on_show():
            for node in tree.descendants(control_type='DataItem'):
                words = ' '.join(text.window_text() for text in
                                 node.descendants(control_type='Text')).split()
                if words and words[0].casefold() == key:
                    return node
            return None

        node = on_show()
        if node is None:
            try:
                self.fixed(raw, 'txtKeyWord').iface_value.SetValue(item.id)
                self.click(raw, 'btnSearch', control=self.fixed(raw, 'btnSearch'))
                node = self.wait(f'{item.id} ในรายการของ Raw Data', on_show, 3)
            except Cancelled:
                raise
            except Exception:
                node = None
        if node is None:
            try:
                scroll = tree.iface_scroll
                step = max(5.0, scroll.CurrentVerticalViewSize * .8)
                position = 0.0
                while node is None and position <= 100:
                    self.check()
                    scroll.SetScrollPercent(-1, min(position, 100.0))
                    self.sleep(.25)
                    node = on_show()
                    position += step
            except Cancelled:
                raise
            except Exception:
                node = None
        if node is None:
            raise UnsupportedItem(f'ไม่พบ {item.id} ในรายการข้อของ Raw Data')
        return node

    def show_together(self, raw, display, items, results, progress=lambda part, text: None):
        """Select every one of `items` in the tree of Raw Data (it takes several) and press
        Display once. -> (the grid with its heading row, the items whose column is not in
        it: they are left to be shown one at a time). An item that is not in the tree is
        noted in `results`. If the tree does not keep them all selected, which is noticed
        at the second item, every item is left to its own Display."""
        tree = self.fixed(raw, 'treeListViewQ')

        def kept(number):
            try:
                self.wait('ข้อที่เลือกใน Raw Data',
                          lambda: tree.iface_selection.GetCurrentSelection().Length == number, 1)
                return True
            except Cancelled:
                raise
            except Exception:
                return False

        chosen, alone = [], []
        for n, item in enumerate(items, 1):
            self.check()
            progress(.6 * (n - 1) / len(items), f'เลือกข้อใน Raw Data · {item.id} ({n}/{len(items)})')
            try:
                node = self.raw_node(raw, item)
            except UnsupportedItem as exc:
                results[item.id] = str(exc)
                continue
            try:
                if chosen:
                    self.add_selected(raw, tree, node)
                else:
                    node.iface_selection_item.Select()
                # Lychee takes a selection a moment later: the next one must not overtake it
                self.wait(f'เลือก {item.id} ใน Raw Data', node.is_selected, 3)
            except Cancelled:
                raise
            except Exception:
                alone.append(item)
                if len(alone) > 1 and len(chosen) < 2:  # no item can be added here
                    self.warn('Raw Data เลือกข้อเพิ่มไม่ได้ · อ่านทีละข้อแทน')
                    return [], [item for item in items if item.id not in results]
                continue
            chosen.append(item)
            if not kept(len(chosen)):  # the tree did not keep them all: one Display each
                self.warn(f'Raw Data ไม่เก็บข้อที่เลือกไว้พร้อมกัน (ถึง {item.id}) · อ่านทีละข้อแทน')
                return [], [item for item in items if item.id not in results]
        if len(chosen) < 2:
            return [], chosen + alone
        self.log(f'เลือก {len(chosen)} ข้อใน Raw Data แล้วกด Display ครั้งเดียว')
        progress(.6, f'แสดงค่าที่ตอบ {len(chosen)} ข้อ (Display ครั้งเดียว)')
        try:
            self.wait('ปุ่ม Display ใน Raw Data', display.is_enabled, 5)
        except Cancelled:
            raise
        except WorkflowError:
            return [], [item for item in items if item.id not in results]
        self.click(raw, 'btnDisplay', control=display)

        def shown():
            rows = self.raw_table(raw)
            return rows if all(raw_columns(rows, item.id) is not None for item in chosen) else None

        try:
            return self.wait(f'คอลัมน์ของ {len(chosen)} ข้อใน Raw Data', shown,
                             40 + 2 * len(chosen), poll=.3), alone
        except Cancelled:
            raise
        except WorkflowError:
            box = self.dialog(raw)
            if box is not None:  # a message box blocks Lychee: stop here
                raise WorkflowError(f'Lychee แจ้งใน Raw Data: {self.message_text(box)}') from None
            rows = self.raw_table(raw)
            return rows, [item for item in chosen if raw_columns(rows, item.id) is None] + alone

    def add_selected(self, raw, tree, node):
        """Add a row of the tree of Raw Data to its selection. Seen with Lychee: with its
        windows off-screen (BG) UI Automation adds the row; with Raw Data in front that
        makes the row the only selection, and a real Ctrl+click is what adds it."""
        if self.background:
            node.iface_selection_item.AddToSelection()
        else:
            self.ctrl_click(raw, tree, node)

    def ctrl_click(self, raw, tree, node):
        """A real Ctrl+click on a row of the tree of Raw Data. The rows UI Automation knows
        are not all on show, so the row is first scrolled into the part of the tree that
        is."""
        self.foreground(raw)
        area = tree.rectangle()

        def spot():
            box = node.rectangle()
            if (node.element_info.element.CurrentIsOffscreen or box.height() < 6
                    or box.top < area.top or box.bottom > area.bottom):
                return None
            left, right = max(box.left, area.left), min(box.right, area.right)
            return ((left + right) // 2 - box.left, box.height() // 2) if right - left >= 12 else None

        try:
            node.iface_scroll_item.ScrollIntoView()
            self.sleep(.2)
        except Cancelled:
            raise
        except Exception:
            pass
        where = spot()
        if where is None:
            scroll = tree.iface_scroll
            step = max(5.0, scroll.CurrentVerticalViewSize * .8)
            position = 0.0
            while where is None and position < 100 + step:
                self.check()
                scroll.SetScrollPercent(-1, min(position, 100.0))
                self.sleep(.25)
                where = spot()
                position += step
        if where is None:
            raise WorkflowError('แถวของข้อไม่อยู่ในส่วนที่มองเห็นของรายการ Raw Data')
        node.click_input(pressed='control', coords=where)

    def show_column(self, raw, display, item):
        """Select `item` in the tree of Raw Data and press Display; the grid (with its
        heading row) once the item's column is in it."""
        node = self.raw_node(raw, item)
        try:
            node.iface_selection_item.Select()
            self.wait(f'เลือก {item.id} ใน Raw Data',
                      lambda: node.is_selected() and display.is_enabled(), 5)
        except Cancelled:
            raise
        except Exception as exc:
            raise UnsupportedItem(f'เลือก {item.id} ใน Raw Data ไม่ได้ ({exc})') from exc
        self.click(raw, 'btnDisplay', control=display)

        def shown():
            rows = self.raw_table(raw)
            return rows if raw_columns(rows, item.id) is not None else None

        try:
            return self.wait(f'คอลัมน์ {item.id} ใน Raw Data', shown, 40, poll=.3)
        except Cancelled:
            raise
        except WorkflowError:
            box = self.dialog(raw)
            if box is not None:  # a message box blocks Lychee: stop here
                raise WorkflowError(f'Lychee แจ้งใน Raw Data: {self.message_text(box)}') from None
            raise UnsupportedItem(f'Raw Data ไม่แสดงคอลัมน์ของ {item.id}') from None

    def raw_table(self, raw):
        """The Raw Data grid with its heading row (Select All + Copy)."""
        self.point(raw, GRID_RAW)
        self.keys(raw, '^a')
        return table(self.copy(raw, 20))

    def raw_pages(self, raw, rows):
        """`rows` (page 1, with the heading row) and the rows of every further page: the
        grid shows 20,000 cases a page ('1/3' beside the tree)."""
        found = re.fullmatch(r'\s*(\d+)\s*/\s*(\d+)\s*', self.fixed(raw, 'lblPageIndex').window_text())
        pages = int(found[2]) if found else 1
        if pages < 2:
            return rows
        rows, previous = list(rows), rows
        for page in range(2, pages + 1):
            self.log(f'Raw Data หน้า {page}/{pages}')
            self.click(raw, 'linkNextPage', control=self.fixed(raw, 'linkNextPage'))

            def turned():
                # The respondent keys differ on every page, so a copy equal to the last
                # page's is the grid not yet redrawn.
                label = self.fixed(raw, 'lblPageIndex').window_text().split('/')[0].strip()
                table_now = self.raw_table(raw)
                return table_now if (label == str(page) and table_now[:1] == previous[:1]
                                     and table_now != previous) else None

            previous = self.wait(f'หน้า {page}/{pages} ของ Raw Data', turned, 60, poll=.3)
            rows += previous[1:]
        return rows

    def coded_grid(self, editor, click=True):
        """The category rows of Categorize as copied cells (the heading row left out).
        `click` as in cell()."""
        if click:
            self.point(editor, GRID_CATEGORIES)
        self.keys(editor, '^{HOME}^+{END}')
        return [row for row in table(self.copy(editor, 8)) if spreadsheet_cell(row, 0).isdigit()]

    def create_coded(self, processing, item, rows):
        """Data Processing > Categorize: a new item `item.coded` from the Numeric `item`, one
        category per (label, condition) of `rows`, Set Statistics = Yes. From a Loop(Numeric)
        item Lychee makes a Loop(SA) with the same sub items itself, and the conditions are
        written as for any other item ('P1_1=3': seen live in P1_1Z1, 71 sub items)."""
        # Written again in a new window: once after a message of the grid (never a second
        # time: the grid is then refusing what the program does), and WRITE_TRIES windows in
        # all when the cells read back wrong or the real keyboard got into a key
        # (FillMismatch) with no message of Lychee open.
        windows, refused = 1, False
        while True:
            try:
                editor = self.fill_coded(processing, item, rows)
                break
            except Cancelled:
                raise
            except WorkflowError as exc:
                box = self.find_window(GRID_MESSAGE)
                if box is not None and refused:
                    raise WorkflowError(
                        f'ตารางของ Lychee แจ้งอีกครั้งระหว่างเขียน Code ของ {item.coded}: '
                        f'“{self.message_text(box)}” · ระบบหยุดโดยไม่ส่งปุ่มใดเข้าตารางอีก '
                        '· ปิดข้อความนั้นแล้วกด Cancel ที่หน้าต่าง Categorize เอง') from exc
                if box is not None:
                    refused = True
                    self.drop_grid_message(processing, item, exc)
                elif isinstance(exc, FillMismatch) and windows < WRITE_TRIES:
                    self.cancel_fill(processing, item, exc, item.coded)
                else:
                    raise
                windows += 1
        if windows > 1:
            self.log(f'{item.coded} · เขียนใหม่สำเร็จ')
        self.click(editor, 'btnOK')
        self.message(processing, r'\bSaved\b')
        self.wait_closed('ปิดหน้าต่าง Categorize', editor, CATEGORIZE, processing)
        self.log(f'{item.coded} · บันทึก Categorize แล้ว')

    def close_grid_message(self, error, head, tail):
        """What was being written stopped with `error`. When the grid's own message box is
        why (GRID_MESSAGE): warn with `head`, what the box says and `tail`, and close it
        with its own button (pressed through UI Automation: no key goes to the grid).
        False: no such box. With Lychee's 'Error' box open as well nothing is touched:
        `error` stops the run (Lychee may close itself after that box)."""
        box = self.find_window(GRID_MESSAGE)
        if box is None:
            return False
        if self.find_window(LYCHEE_ERROR) is not None:
            raise error
        handle, text = box.handle, self.message_text(box)
        self.warn(f'{head}: “{text}” · {tail}')
        buttons = {button.window_text(): button for button in box.descendants(control_type='Button')}
        choice = next((buttons[name] for name in ('Cancel', 'No', 'OK') if name in buttons), None)
        if choice is None or not self.press(choice):
            raise WorkflowError(f'ปิดข้อความของตาราง Lychee ไม่ได้ (“{text}”) · {error}') from error
        self.wait('ปิดข้อความของตาราง Lychee', lambda: not win32gui.IsWindow(handle), 5)
        return True

    def drop_grid_message(self, processing, item, error, name=None, doing='เขียน Code'):
        """Filling Categorize stopped with `error`. When the grid's own message box is why
        (GRID_MESSAGE): log what it says, close it and cancel the Categorize window (nothing
        of it was confirmed), so that the item can be written again. False: no such box.
        `name`, `doing`: what the log calls the item and the work (the new item's Codes)."""
        if not self.close_grid_message(
                error, f'{name or item.coded} · ตารางของ Lychee แจ้งระหว่าง{doing}',
                'โปรแกรมยกเลิกหน้าต่าง Categorize นี้แล้วเขียนใหม่เอง ไม่ต้องทำอะไร'):
            return False
        for pattern in (r'^Item List$', CATEGORIZE):
            left = self.find_window(pattern, processing)
            if left is not None:
                self.close_quietly(left, processing)
        self.wait('ปิดหน้าต่าง Categorize', lambda: self.find_window(CATEGORIZE, processing) is None)
        return True

    grid_settle = GRID_SETTLE

    def grid_free(self, target):
        """No key may go to a grid of Lychee while a message box of the grid is open: the
        grid is in the middle of a command then, and the next paste ends Lychee ('Command
        Manager cannot execute until current execution is finished' in its own error log:
        seen live while P1_1_C was written, Lychee closed). Stop instead; create_coded()
        reads the box and closes it."""
        if self.find_window(LYCHEE_ERROR) is not None:
            raise WorkflowError(f'Lychee ขึ้นกล่อง Error ระหว่างเขียน Code ของ {target} · ระบบหยุด '
                                'และไม่ส่งปุ่มใดเข้า Lychee อีก (Lychee อาจปิดตัวเองหลังกล่องนี้)')
        if self.find_window(GRID_MESSAGE) is not None:
            raise WorkflowError(f'ตารางของ Lychee ขึ้นข้อความระหว่างเขียน Code ของ {target}')

    def cpu_time(self):
        """Seconds of processor time Lychee has used so far; None when that cannot be read."""
        try:
            handle = win32api.OpenProcess(0x1000, False, self.pid)  # query limited information
            try:
                times = win32process.GetProcessTimes(handle)
            finally:
                win32api.CloseHandle(handle)
            return (times['KernelTime'] + times['UserTime']) / 1e7
        except Exception:  # no process to ask (a test, or Lychee has gone): no such signal
            return None

    def grid_wait(self, target, seconds, working=False):
        """Wait `seconds` while watching for a message box of the grid (grid_free). `working`:
        then go on waiting while Lychee is still using the processor, GRID_WORK_LIMIT at
        most: a paste is run by the grid on its own time, and a key that reaches the grid
        before it has finished is what ended Lychee."""
        end = time.monotonic() + seconds
        while True:
            self.grid_free(target)
            if time.monotonic() >= end:
                break
            self.sleep(.05)
        if not working:
            return
        limit, quiet, last = time.monotonic() + GRID_WORK_LIMIT, 0, self.cpu_time()
        while last is not None and quiet < 2 and time.monotonic() < limit:
            self.sleep(.1)
            self.grid_free(target)
            now = self.cpu_time()
            if now is None:
                return
            quiet = quiet + 1 if now - last < .02 else 0  # under a fifth of one core
            last = now

    def grid_paste(self, window, value, target):
        """Paste into a grid of Lychee. Before: a moment for a message box that the last
        click or key raised to show. After: the grid's time to finish with the paste (longer
        for more rows, and for as long as Lychee is still working), before anything else is
        sent to it."""
        self.grid_wait(target, self.grid_settle / 3)
        self.paste(window, value)
        self.grid_wait(target, self.grid_settle * (1 + value.count('\n') / 60), working=True)

    def fill_coded(self, processing, item, rows):
        """Open Categorize for a new item and fill it in, without confirming: the condition
        item, the new id, one category per row, Set Statistics = Yes, Syntax Check. Returns
        the Categorize window. Lychee numbers the categories 1, 2, 3 … itself (the ID cell
        cannot be written). When the Syntax Check does not pass, the window is cancelled
        and UnsupportedItem says why."""
        target = item.coded
        self.click(processing, 'rbCategorize', control=self.fixed(processing, 'rbCategorize'))
        editor = self.window(CATEGORIZE, processing)
        selector = self.select_source(editor, item, 'btnAddCon')
        self.wait_closed('ปิดหน้าต่าง Item List', selector, r'^Item List$', editor, 8)
        part = self.parts(editor, 'txtItemId', 'txtInsertCount', 'btnAddCat', 'rdoUse',
                          'btnGrammarCheck')
        item_id = part['txtItemId']
        # Lychee fills in an id of its own (S1Z1) once it has the condition item.
        self.wait(f'Categorize รับ {item.id} เป็นข้อเงื่อนไข', lambda: self.read(item_id), 8)
        self.sleep(.15)  # let Lychee finish with the condition item before its id is replaced
        item_id.set_edit_text(target)
        if self.read(item_id) != target:
            raise WorkflowError(f'ตั้ง Item ID ของข้อใหม่เป็น {target} ไม่สำเร็จ')

        part['txtInsertCount'].set_edit_text(str(len(rows)))
        self.click(editor, 'btnAddCat', control=part['btnAddCat'])
        # BG clicks the grid once, while it is fresh, to give it the keyboard, and moves by
        # keys from then on. A BG click is a posted mouse-down and -up, and what the grid
        # makes of it depends on what is selected under it: with the pasted Codes selected
        # SpreadsheetGear refused it with a message (live: S1_C, 41 Codes, the run stopped).
        # Preview keeps its real clicks, which also bring the keyboard back to the grid.
        clicks = [True]

        def click():
            return clicks.pop() if clicks else not self.background

        made = self.wait('แถวหมวดที่ Insert ใน Categorize',
                         lambda: (grid if len(grid := self.coded_grid(editor, click())) >= len(rows)
                                  else None), 25)
        if [spreadsheet_cell(row, 0) for row in made] != [str(n) for n in range(1, len(rows) + 1)]:
            raise WorkflowError(f'Categorize มีแถวหมวด {len(made)} แถว ไม่ตรงกับ {len(rows)} ที่ต้องการ')
        self.log(f'{target} · กำลังเขียน {len(rows)} Code')
        self.grid_free(target)
        self.cell(editor, GRID_CATEGORIES, 1, 1, click())
        self.grid_paste(editor, '\r\n'.join(label for label, _ in rows), target)
        self.cell(editor, GRID_CATEGORIES, 1, 4, click())
        self.grid_paste(editor, '\r\n'.join(condition for _, condition in rows), target)

        written = self.coded_grid(editor, click())
        fault = coded_fault(target, written, rows)
        if fault:
            raise FillMismatch(fault)
        if self.read(item_id) != target:  # the keys went to the grid, not here
            raise FillMismatch(f'Item ID ของข้อใหม่เปลี่ยนจาก {target} เป็น “{self.read(item_id)}” '
                               'ระหว่างเขียน Code ระบบหยุดก่อนบันทึก')

        self.click(editor, 'rdoUse', control=part['rdoUse'])  # Set Statistics: Yes
        if not part['rdoUse'].is_selected():
            raise WorkflowError('เลือก Set Statistics = Yes ใน Categorize ไม่สำเร็จ')
        self.click(editor, 'btnGrammarCheck', control=part['btnGrammarCheck'])
        deep = self.pacer()
        box = self.wait('ผล Syntax Check', lambda: self.dialog(editor if deep() else None), 25)
        verdict = self.message_text(box)
        self.answer(box, 'OK')
        if not re.search(r'no syntax error', verdict, re.I):
            self.close_quietly(editor, processing)
            raise UnsupportedItem(f'Syntax Check ของ Lychee ไม่ผ่าน ({verdict}) · ยกเลิกข้อนี้แล้ว')
        return editor

    def numeric_run(self, plans, expected, progress=lambda percent, text: None, hidden=False):
        """Make the coded item of each Numeric item in `plans` [(item id, Type)]: read the
        answered values from Raw Data, then build xx_C in Data Processing > Categorize with
        one Code per value ('25 ปี', condition xx=25), Set Statistics = Yes, save and run
        Update Data. Returns (xx_C items built, [(item id, why skipped)],
        {item id: Answers or reason}). `hidden` as in run()."""
        return self.shielded(expected, hidden, lambda: self._numeric(plans, expected, progress))

    def _numeric(self, plans, expected, progress):
        planned, skipped, answers = self.numeric_plan(plans, expected, progress)
        finished = self.numeric_build(planned, skipped, progress) if planned else []
        if not finished:
            return [], skipped, answers
        progress(94, UPDATE_WAIT)
        self.log('กำลังรอ Update Data จาก Lychee · อาจใช้เวลาหลายนาที ไม่ต้องกดอะไร')
        self.update()
        progress(100, 'Update Data สำเร็จ')
        return finished, skipped, answers

    def numeric_plan(self, plans, expected, progress):
        """Read only: check the chosen items against Item Definition and read their answers
        from Raw Data. -> ([(Item, the Code rows to make)], [(item id, why skipped)],
        {item id: Answers or why they could not be read})."""
        self.begin(expected)
        progress(2, 'เปิด Item Definition')
        self.log('กำลังเปิด Item Definition เพื่อตรวจข้อที่เลือก')
        win = self.main_view('btnEditItem4Editor', ITEM_DEF)
        current, all_ids = self.numeric_catalog(win)
        self.close(win)
        self.wait('ปิด Item Definition', lambda: self.find_window(ITEM_DEF) is None)
        skipped, ready = [], []
        for item_id, unit in plans:
            item = current.get(item_id.casefold())
            if item is None:
                raise WorkflowError(f'ไม่พบ {item_id} เป็นข้อ Numeric ในโปรเจกต์ที่เชื่อมต่อ')
            if item.coded.casefold() in all_ids:
                skipped.append((item.id, f'{item.coded} มีอยู่แล้วในโปรเจกต์ (สร้างไว้ก่อนหน้า)'))
            elif not unit_text(unit):
                skipped.append((item.id, 'ยังไม่ได้ใส่ Type'))
            else:
                ready.append((item, unit))
        if not ready:
            progress(100, 'ไม่มีข้อที่ต้องสร้าง')
            return [], skipped, {}

        answers = self.read_answers([item for item, _ in ready], progress, 6, 30)
        planned = []
        for item, unit in ready:
            found = answers[item.id]
            try:
                if isinstance(found, str):
                    raise UnsupportedItem(found)
                planned.append((item, coded_rows(item.id, found, unit)))
            except UnsupportedItem as exc:
                skipped.append((item.id, str(exc)))
        if not planned:
            progress(100, 'ไม่มีข้อที่สร้างได้')
        return planned, skipped, answers

    def numeric_build(self, planned, skipped, progress):
        """Make the xx_C items numeric_plan prepared in Data Processing and save it. -> the
        ids made; the items that were not are added to `skipped`. Update Data is left to
        the caller."""
        progress(40, 'เปิด Data Processing')
        win = self.main_view('btnProcessSetting4Editor', PROCESS)
        finished = self.make_coded(win, planned, skipped, progress)
        if not finished:
            self.close(win)
            progress(100, 'ไม่มีข้อที่สร้างได้')
            return []
        self.check_listed(win, finished)
        self.save_processing(win, progress)
        return finished

    def make_coded(self, win, planned, skipped, progress, finished=None):
        """Make the xx_C item of every numeric_plan item in the open Data Processing `win`,
        without saving it. -> the ids made (added to `finished` as they are made); the
        items that were not are added to `skipped`."""
        listed = {value.strip().casefold() for row in self.table_at(win, GRID_PROCESS) for value in row}
        finished = [] if finished is None else finished
        for index, (item, rows) in enumerate(planned, 1):
            progress(42 + 46 * (index - 1) / len(planned),
                     f'สร้าง {item.coded} · {len(rows)} Code ({index}/{len(planned)})')
            if item.coded.casefold() in listed:
                skipped.append((item.id, f'{item.coded} มีอยู่ใน Processing List แล้ว'))
                continue
            self.log(f'{item.id} · สร้าง {item.coded} จาก {len(rows)} ค่าที่ตอบ '
                     f'({rows[0][0]} … {rows[-1][0]})')
            try:
                self.create_coded(win, item, rows)
            except UnsupportedItem as exc:
                skipped.append((item.id, str(exc)))
                continue
            finished.append(item.coded)
        return finished

    def check_listed(self, win, targets):
        """Nothing is kept until Save: check first that every new item is in the Processing
        List under its id."""
        listed = {value.strip().casefold() for row in self.table_at(win, GRID_PROCESS) for value in row}
        missing = [target for target in targets if target.casefold() not in listed]
        if missing:
            raise WorkflowError(f'ไม่พบ {", ".join(missing)} ใน Processing List หลังสร้าง · '
                                'ยังไม่ได้บันทึก Data Processing')

    # ----- the queue: both kinds of work, one Update Data ------------------

    def run_queue(self, boxes, coded, expected, progress=lambda percent, text: None,
                  hidden=False, staged=lambda kind, result: None, pending_update=False):
        """The queued work of both screens with ONE Data Processing window, saved once, and
        ONE Update Data at the end.
        `boxes`: (item ids, {item id: mode key}) for Weight + Box, or None.
        `coded`: [(item id, Type)] for the xx_C items, or None.
        Order: the answers of the Numeric items are read first, while the data is as the
        last Update Data left it; then the Weights (Item Definition); then Data Processing
        is opened once for the Boxes and the xx_C items and saved once; then Update Data.
        `staged(kind, result)` says what is settled in Lychee ('t2b': as run() returns,
        'numeric': as numeric_run() returns): the Weights and the items that are skipped as
        soon as they are known, the new items once Data Processing is saved. `pending_update`:
        an earlier queue saved items and stopped before its Update Data.
        -> True when Update Data ran."""
        return self.shielded(expected, hidden, lambda: self._queue(
            boxes, coded, expected, progress, staged, pending_update))

    def _queue(self, boxes, coded, expected, progress, staged, pending_update):
        self.begin(expected)
        parts = [name for name, wanted in (('plan', coded), ('weights', boxes), ('boxes', boxes),
                                           ('coded', coded)) if wanted]
        weight = {'plan': 25, 'weights': 15, 'boxes': 25, 'coded': 27}
        spans = {'plan': (0, 38), 'weights': (0, 38), 'boxes': (42, 90), 'coded': (42, 88)}
        total = sum(weight[name] for name in parts) or 1

        def part(name, label):  # the part's own percentages, placed in the queue's 0–88
            low = 88 * sum(weight[p] for p in parts[:parts.index(name)]) / total
            high = low + 88 * weight[name] / total
            first, last = spans[name]
            return lambda percent, text: progress(
                low + (high - low) * min(1, max(0, (percent - first) / (last - first))),
                f'{label} · {text}')

        saved = bool(pending_update)
        planned, skipped, answers = [], [], {}
        if coded:
            planned, skipped, answers = self.numeric_plan(coded, expected, part('plan', 'Numeric'))
            if not planned:
                staged('numeric', ([], skipped, answers))
        eligible = []
        if boxes:
            ids, modes = boxes
            eligible, refused, weighted = self.box_plan(
                ids, expected, part('weights', 'T2B'),
                {item_id.casefold(): MODES[key] for item_id, key in modes.items()})
            staged('t2b', ([], refused, weighted))  # the Weights are saved in Item Definition
        if eligible or planned:
            made_boxes, made_coded, no_box = [], [], []
            progress(88 * sum(weight[p] for p in parts if p in ('plan', 'weights')) / total,
                     'เปิด Data Processing (ครั้งเดียวสำหรับทั้งคิว)')
            win = self.main_view('btnProcessSetting4Editor', PROCESS)
            try:
                if eligible:
                    self.make_boxes(win, eligible, no_box, part('boxes', 'T2B'), made_boxes)
                if planned:
                    self.make_coded(win, planned, skipped, part('coded', 'Numeric'), made_coded)
                    if made_coded:
                        self.check_listed(win, made_coded)
                if made_boxes or made_coded:
                    self.save_processing(win, lambda percent, text: progress(90, text))
            except WorkflowError as exc:  # also the user's Stop
                made = made_boxes + made_coded
                if not made:
                    raise
                raise type(exc)(
                    f'{exc}\n\nData Processing ยังไม่ได้บันทึก: {", ".join(made)} ที่สร้างในรอบนี้'
                    'ยังไม่ถูกเก็บ · ปิด Data Processing โดยไม่บันทึกแล้วกด “รันทั้งหมด” อีกครั้ง '
                    '(หรือกด Save ใน Data Processing เองเพื่อเก็บข้อที่สร้างแล้ว)') from exc
            if not (made_boxes or made_coded):
                self.close(win)
                self.wait('ปิด Data Processing', lambda: self.find_window(PROCESS) is None)
            if eligible:
                staged('t2b', (made_boxes, no_box, []))
            if planned:
                staged('numeric', (made_coded, skipped, answers))
            saved = saved or bool(made_boxes or made_coded)
        if not saved:
            progress(100, 'ไม่มีข้อที่ต้อง Update Data')
            return False
        progress(94, UPDATE_WAIT)
        self.log('กำลังรอ Update Data จาก Lychee (ครั้งเดียวสำหรับทั้งคิว) · อาจใช้เวลาหลายนาที ไม่ต้องกดอะไร')
        self.update()
        progress(100, 'Update Data สำเร็จ')
        return True

# ====== MODULE: ui_kit ======
"""Visual building blocks: palette, style sheet, painted icons and badge delegate."""
import re

from PyQt6.QtCore import QPointF, QRectF, Qt
from PyQt6.QtGui import (QColor, QFontMetrics, QGuiApplication, QIcon, QLinearGradient,
                         QPainter, QPalette, QPen, QPixmap, QPolygonF)
from PyQt6.QtWidgets import QStyle, QStyledItemDelegate, QStyleOptionViewItem

# The colours follow Auto Lychee, the sister program (the Lyche-Epoch tone): a blue-grey work
# surface, navy text, blue table headings, a blue-to-purple main button, green for what is done.
PRIMARY = '#2a8de9'       # the blue of the headings, of the focus and of the gradient's start
PRIMARY_DARK = '#1b3fd0'  # the deep blue of titles and of what is chosen
ACCENT = '#6c3fc8'        # the purple the gradient ends in
QUEUE = '#1b3fd0'         # everything about the queue is deep blue; running now is the gradient
QUEUE_DARK = '#16309f'
GOOD = '#1f9a3e'
WARN = '#b26a00'
BAD = '#c62828'
INK = '#1e2a44'
MUTED = '#5f6f8a'
LINE = '#c9d6ea'
SOFT_LINE = '#e6edf7'
CANVAS = '#e9f0fa'
PANE = '#ffffff'
GRADIENT = 'qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #2a8de9, stop:1 #6c3fc8)'
GRADIENT_HOVER = 'qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #3b99ef, stop:1 #7a4fd4)'
GRADIENT_PRESSED = 'qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #1f7ad2, stop:1 #5b34b8)'

# A desktop look: a menu bar and tool bar on top, flat white panes on a blue-grey work
# surface, thin borders, small radii and resizable splitters between the panes.
STYLE = f'''
* {{ font-family: "Leelawadee UI", "Segoe UI"; font-size: 9.5pt; color: {INK}; }}
QMainWindow {{ background: {CANVAS}; }}
QWidget#Root, QWidget#Home {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #f7faff, stop:0.18 #e9f0fa, stop:1 #dfe8f5);
}}
QDialog, QMessageBox {{ background: #eef3fa; }}
QLabel {{ background: transparent; }}
QToolTip {{ background: {INK}; color: #ffffff; border: none; padding: 6px 8px; }}

QMenuBar {{ background: #ffffff; border-bottom: 1px solid {SOFT_LINE}; padding: 1px 4px; }}
QMenuBar::item {{ padding: 5px 10px; background: transparent; border-radius: 4px; }}
QMenuBar::item:selected {{ background: #e8f1fc; }}
QMenu {{ background: #ffffff; border: 1px solid {LINE}; padding: 4px; }}
QMenu::item {{ padding: 6px 28px 6px 14px; border-radius: 4px; }}
QMenu::item:selected {{ background: #e5efff; color: #193d86; }}
QMenu::item:disabled {{ color: #a9b4c6; }}
QMenu::separator {{ height: 1px; background: {SOFT_LINE}; margin: 4px 6px; }}

QFrame#Toolbar {{ background: #ffffff; border-bottom: 1px solid {LINE}; }}
QLabel#ToolbarTitle {{ font-size: 11pt; font-weight: 700; }}
QLabel#ToolbarVersion {{ color: {MUTED}; font-size: 8.5pt; }}
QFrame#ToolSep {{ background: {LINE}; min-width: 1px; max-width: 1px; margin: 6px 4px; }}
QToolButton {{
    background: transparent; border: 1px solid transparent; border-radius: 5px;
    padding: 5px 10px; font-weight: 600; color: #2d3f5f;
}}
QToolButton:hover {{ background: #e8f1fc; border-color: {LINE}; }}
QToolButton:pressed {{ background: #d9e4f3; }}
QToolButton:disabled {{ color: #8794ab; }}
QToolButton#RunTool {{ background: {GRADIENT}; color: #ffffff; border-color: transparent; padding: 5px 14px; }}
QToolButton#RunTool:hover {{ background: {GRADIENT_HOVER}; }}
QToolButton#RunTool:pressed {{ background: {GRADIENT_PRESSED}; }}
QToolButton#RunTool:disabled {{ background: #e6ecf5; color: #7f8da6; border-color: #d3dcea; }}
QToolButton#StopTool:enabled {{ color: {BAD}; }}
QToolButton#StopTool:enabled:hover {{ background: #fde4e4; border-color: #f5bcbc; }}
QLabel#Pill {{ border-radius: 11px; padding: 3px 12px; font-weight: 600; font-size: 9pt; }}
QLabel#Pill[state="idle"] {{ background: #e6edf7; color: #4a5a78; }}
QLabel#Pill[state="ok"] {{ background: #e2f5e7; color: {GOOD}; }}
QLabel#Pill[state="busy"] {{ background: #fff0d9; color: {WARN}; }}
QLabel#Pill[state="error"] {{ background: #fde4e4; color: {BAD}; }}

QFrame#Pane {{ background: {PANE}; border: 1px solid {LINE}; border-radius: 6px; }}
QFrame#PaneHeader {{ background: #f4f7fc; border: none; border-bottom: 1px solid {SOFT_LINE};
    border-top-left-radius: 6px; border-top-right-radius: 6px; }}
QLabel#PaneTitle {{ font-weight: 700; font-size: 10pt; color: {PRIMARY_DARK}; }}
QLabel#PaneInfo {{ color: {MUTED}; font-size: 9pt; }}
QLabel#SectionLabel {{ color: #4a5a78; font-weight: 600; }}
QLabel#Muted {{ color: #4a5a78; font-size: 9pt; }}
QLabel#BigNumber {{ font-size: 24pt; font-weight: 700; color: {PRIMARY_DARK}; }}
QLabel#EmptyTitle {{ font-size: 12pt; font-weight: 700; color: #2d3f5f; }}

QFrame#Activity {{ background: #f1f6ff; border: none; border-bottom: 1px solid {SOFT_LINE}; }}
QFrame#Activity[state="busy"] {{ background: #fff7ea; }}
QFrame#Activity[state="error"] {{ background: #fdeeee; }}
QFrame#Activity[state="done"] {{ background: #e4f6e9; }}
QFrame#Activity[state="done"] QLabel#ActivityText {{ color: #157a30; }}
QLabel#ActivityIcon {{ font-size: 15pt; font-weight: 700; color: {GOOD}; min-width: 26px; }}
QFrame#Activity[state="busy"] QLabel#ActivityIcon {{ color: {WARN}; }}
QFrame#Activity[state="error"] QLabel#ActivityIcon {{ color: {BAD}; }}
QLabel#ActivityText {{ font-size: 11pt; font-weight: 700; color: {INK}; }}
QLabel#ActivityMeta {{ color: #4a5a78; font-size: 9pt; font-family: "Segoe UI", "Leelawadee UI"; }}

QPushButton {{
    background: #e6edf7; color: #2d3f5f; border: 1px solid #e6edf7; border-radius: 5px;
    padding: 5px 12px; font-weight: 600;
}}
QPushButton:hover {{ background: #d9e4f3; border-color: #d9e4f3; }}
QPushButton:pressed {{ background: #cbd9ee; border-color: #cbd9ee; }}
QPushButton:default {{ border-color: {PRIMARY}; }}
QPushButton:disabled {{ color: #8794ab; background: #eef2f8; border-color: #e0e7f1; }}
QPushButton#Link {{ background: transparent; border: none; color: #1a5fd0; padding: 2px 6px; }}
QPushButton#Link:hover {{ background: #e8f1fc; }}
QPushButton#Link:disabled {{ color: #8794ab; background: transparent; border: none; }}
QPushButton#Primary {{ background: {GRADIENT}; color: #ffffff; border-color: transparent; padding: 5px 16px; }}
QPushButton#Primary:hover {{ background: {GRADIENT_HOVER}; }}
QPushButton#Primary:pressed {{ background: {GRADIENT_PRESSED}; }}
QPushButton#Primary:disabled {{ background: #e6ecf5; color: #7f8da6; border-color: #d3dcea; }}
QListWidget {{ background: #ffffff; border: 1px solid {LINE}; border-radius: 5px; outline: 0; }}
QListWidget::item {{ padding: 5px 6px; border-bottom: 1px solid #edf2f9; }}
QListWidget::item:hover {{ background: #f1f6ff; }}
QListWidget::item:selected {{ background: #dbe9fb; color: {INK}; }}
QPushButton#Chip {{
    background: #ffffff; border: 1px solid {LINE}; border-radius: 12px; padding: 3px 12px;
    color: #4a5a78; font-weight: 600;
}}
QPushButton#Chip:hover {{ background: #ffffff; border-color: #9fb8dc; }}
QPushButton#Chip:checked {{ background: #e1eefc; border-color: {PRIMARY}; color: {PRIMARY_DARK}; }}
QPushButton#Segment {{
    background: #e6edf7; border: 1px solid {LINE}; padding: 5px 10px; color: {MUTED};
    border-radius: 0px;
}}
QPushButton#Segment[side="left"] {{ border-top-left-radius: 5px; border-bottom-left-radius: 5px; }}
QPushButton#Segment[side="right"] {{
    border-top-right-radius: 5px; border-bottom-right-radius: 5px; border-left: none;
}}
QPushButton#Segment:checked {{ background: {PRIMARY_DARK}; border-color: {PRIMARY_DARK}; color: #ffffff; }}
QPushButton#Segment[side="right"]:checked {{
    background: {ACCENT}; border-color: {ACCENT}; border-left: 1px solid {ACCENT};
}}

QLineEdit, QComboBox {{
    background: #ffffff; border: 1px solid #c3d0e4; border-radius: 5px; padding: 5px 8px;
    selection-background-color: #cfe3fb; selection-color: {INK};
}}
QLineEdit:hover, QComboBox:hover {{ border: 1px solid #9fb8dc; }}
QLineEdit:focus, QComboBox:focus {{ border: 1px solid {PRIMARY}; }}
QLineEdit:disabled {{ color: #8b97ab; background: #f3f6fb; }}
QComboBox::drop-down {{ border: none; width: 18px; }}

QTableView, QTreeWidget {{
    background: #ffffff; border: none; gridline-color: {SOFT_LINE};
    alternate-background-color: #f7faff; selection-background-color: #dbe9fb;
    selection-color: {INK}; outline: 0;
}}
QTableView::item {{ border-bottom: 1px solid {SOFT_LINE}; padding-left: 6px; }}
QTableView::item:hover {{ background: #f1f6ff; }}
QTreeWidget::item {{ border-bottom: 1px solid #edf2f9; padding: 3px 2px; }}
QHeaderView {{ background: {PRIMARY}; border: none; }}
QHeaderView::section {{
    background: {PRIMARY}; color: #ffffff; font-weight: 700; border: none;
    border-right: 1px solid #4ea1ee; padding: 6px 6px;
}}
QTableCornerButton::section {{ background: {PRIMARY}; border: none; }}

QComboBox QAbstractItemView {{
    background: #ffffff; border: 1px solid {LINE}; padding: 4px; outline: 0;
    selection-background-color: #e5efff; selection-color: #193d86;
}}
QComboBox QAbstractItemView::item {{ min-height: 26px; padding: 0 8px; }}

QLabel#SelectedInfo {{
    background: #e1eefc; color: #1f6fd1; border: 1px solid #b9d5f6;
    border-radius: 11px; padding: 2px 10px; font-weight: 600;
}}
QLabel#ToolbarLabel {{ color: #4a5a78; font-size: 8.8pt; font-weight: 600; padding: 0 3px 0 6px; }}
QPushButton#Segment:disabled {{ color: #8794ab; background: #eef2f8; border-color: #dbe3ee; }}
QPushButton#Segment:checked:disabled {{ color: #ffffff; background: #8ea0c9; border-color: #8ea0c9; }}
QPushButton#Segment[side="right"]:checked:disabled {{ background: #a995d3; border-color: #a995d3; }}
QPushButton#More {{ background: transparent; border: none; color: #1a5fd0; padding: 2px 6px; font-size: 9pt; }}
QPushButton#More:hover {{ background: #e8f1fc; }}

QMenu#ScaleMenu {{
    background: #ffffff; border: 1px solid {LINE}; border-radius: 10px; padding: 6px;
}}
QMenu#ScaleMenu::item {{
    padding: 6px 12px 6px 6px; margin: 1px 0; border-radius: 7px; font-size: 9.5pt;
}}
QMenu#ScaleMenu::item:selected {{ background: #edf5ff; color: {INK}; }}
QMenu#ScaleMenu::icon {{ padding-left: 6px; }}
QMenu#ScaleMenu::separator {{ height: 1px; background: {SOFT_LINE}; margin: 5px 8px; }}
QLabel#MenuHeader {{
    color: {MUTED}; font-size: 8.5pt; font-weight: 600; padding: 3px 8px 4px 8px;
}}
QLabel#HomeTitle {{ font-size: 17pt; font-weight: 700; color: {PRIMARY_DARK}; }}
QPushButton#HomeCard {{
    background: #ffffff; border: 1px solid {LINE}; border-radius: 10px; text-align: left;
}}
QPushButton#HomeCard:hover {{ border-color: {PRIMARY}; background: #f7faff; }}
QPushButton#HomeCard:pressed {{ background: #e5efff; }}
QPushButton#HomeCard:focus {{ border-color: {PRIMARY}; }}
QLabel#HomeNumber {{
    background: #e1eefc; color: {PRIMARY_DARK}; border-radius: 19px; font-size: 14pt;
    font-weight: 700; min-width: 38px; max-width: 38px; min-height: 38px; max-height: 38px;
}}
QLabel#HomeCardTitle {{ font-size: 12pt; font-weight: 700; color: {INK}; }}
QToolButton#QueueAdd {{ background: {QUEUE}; color: #ffffff; border-color: {QUEUE}; padding: 5px 14px; }}
QToolButton#QueueAdd:hover {{ background: {QUEUE_DARK}; border-color: {QUEUE_DARK}; }}
QToolButton#QueueAdd:disabled {{ background: #e6ecf5; color: #7f8da6; border-color: #d3dcea; }}
QToolButton#QueueTool {{ background: #e5efff; color: {QUEUE}; border-color: #a9c1f2; padding: 5px 12px; }}
QToolButton#QueueTool:hover {{ background: #d6e4ff; border-color: {QUEUE}; }}
QToolButton#QueueTool:disabled {{ background: #f3f6fb; color: #8794ab; border-color: #dbe3ee; }}
QFrame#Stat {{ background: #ffffff; border: 1px solid {LINE}; border-radius: 8px; }}
QLabel#StatNumber {{ font-size: 15pt; font-weight: 700; color: {INK}; }}
QLabel#StatNumber[tone="ok"] {{ color: {GOOD}; }}
QLabel#StatNumber[tone="skip"] {{ color: {WARN}; }}
QLabel#StatNumber[tone="saved"] {{ color: #8a6a00; }}
QLabel#StatNumber[tone="wait"] {{ color: {PRIMARY_DARK}; }}
QLabel#StatLabel {{ color: {MUTED}; font-size: 8.5pt; }}
QLabel#ScaleTip {{
    background: #edf5ff; color: #193d86; border: 1px solid #c9dcf5;
    border-radius: 8px; padding: 5px 10px; font-size: 9pt;
}}

QProgressBar {{ background: #dbe4f1; border: none; border-radius: 3px; max-height: 6px; min-height: 6px; }}
QProgressBar::chunk {{ background: {GRADIENT}; border-radius: 3px; }}

QScrollBar:vertical {{ background: transparent; width: 11px; margin: 1px; }}
QScrollBar::handle:vertical {{ background: #c3d0e4; border-radius: 4px; min-height: 30px; }}
QScrollBar::handle:vertical:hover {{ background: #9fb8dc; }}
QScrollBar:horizontal {{ background: transparent; height: 11px; margin: 1px; }}
QScrollBar::handle:horizontal {{ background: #c3d0e4; border-radius: 4px; min-width: 30px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

QSplitter::handle {{ background: transparent; }}
QSplitter::handle:hover {{ background: #c3d0e4; }}
QStatusBar {{ background: #f4f7fc; border-top: 1px solid {LINE}; color: {MUTED}; font-size: 9pt; }}
QStatusBar::item {{ border: none; }}
QLabel#StatusCell {{ color: {MUTED}; padding: 0 10px; border-left: 1px solid {LINE}; }}
'''

# The sizes of the มุมมอง > ขนาดตัวอักษรและแถว menu: name, factor for the font sizes, factor
# for the paddings and the row heights. 'large' is the size every version before 1.17 had;
# it was too big on a laptop screen, where an item list of 100 rows showed 8 of them.
SIZES = {'small': ('เล็ก', .84, .7), 'medium': ('กลาง', .92, .82), 'large': ('ใหญ่', 1.0, 1.0)}
DEFAULT_SIZE = 'medium'
_size = DEFAULT_SIZE


def set_size(key):
    """Choose the size by its key in SIZES (anything else is the default). -> the key in use."""
    global _size
    _size = key if key in SIZES else DEFAULT_SIZE
    return _size


def current_size():
    return _size


def space(pixels):
    """A row height or a gap of the 'large' size, in the size in use."""
    return max(1, round(pixels * SIZES[_size][2])) if pixels else 0


def style(key=None):
    """STYLE in the size in use (or the size `key`): the font sizes and the paddings follow it."""
    _, font, room = SIZES[key or _size]

    def padding(match):
        return re.sub(r'(\d+)px', lambda m: f'{max(1, round(int(m.group(1)) * room)) if int(m.group(1)) else 0}px',
                      match.group(0))

    text = re.sub(r'font-size: ([\d.]+)pt', lambda m: f'font-size: {round(float(m.group(1)) * font, 1):g}pt', STYLE)
    text = re.sub(r'padding[\w-]*:[^;]*;', padding, text)
    # A pill is drawn round only while its radius is no more than half its height, and the
    # smaller padding makes it lower: the radii of the pills (10-13 px) follow.
    return re.sub(r'border-radius: (1[0-3])px', lambda m: f'border-radius: {round(int(m.group(1)) * room)}px', text)


BADGES = {
    'SA': ('#e1eefc', '#1f6fd1'),
    'Loop SA': ('#ece5fb', '#5b34b8'),
    'Numeric': ('#e1eefc', '#1f6fd1'),
    'Loop Numeric': ('#ece5fb', '#5b34b8'),
    'wait': ('#eef2f8', '#5f6f8a'),
    'queue': ('#e5efff', '#1b3fd0'),
    'saved': ('#fff4cc', '#8a6a00'),
    'T2B': ('#e1eefc', '#1f6fd1'),
    'ok': ('#e2f5e7', '#1f9a3e'),
    'skip': ('#fff0d9', '#b26a00'),
    'done': ('#e6edf7', '#4a5a78'),
    'high': ('#e2f5e7', '#1f9a3e'),
    'low': ('#ffe8d4', '#9a4a16'),
    # Just right modes: the +Box variant shares its colour with the Weight-only one
    'jr_high': ('#e5efff', '#193d86'),
    'jr_low': ('#fce7f3', '#9d174d'),
    'jr_mid': ('#fff4cc', '#8a6a00'),
    'jr_high_box': ('#e5efff', '#193d86'),
    'jr_low_box': ('#fce7f3', '#9d174d'),
    'jr_mid_box': ('#fff4cc', '#8a6a00'),
    # log levels
    'info': ('#eef2f8', '#4a5a78'),
    'step': ('#e1eefc', '#1f6fd1'),
    'warn': ('#fff0d9', '#b26a00'),
    'error': ('#fde4e4', '#c62828'),
    'muted': ('#f3f6fb', '#5f6f8a'),
}


def apply_palette(app):
    palette = app.palette()
    for role, color in (
            (QPalette.ColorRole.Window, CANVAS), (QPalette.ColorRole.Base, '#ffffff'),
            (QPalette.ColorRole.AlternateBase, '#f7faff'), (QPalette.ColorRole.Text, INK),
            (QPalette.ColorRole.WindowText, INK), (QPalette.ColorRole.Button, '#ffffff'),
            (QPalette.ColorRole.ButtonText, INK), (QPalette.ColorRole.Highlight, PRIMARY),
            (QPalette.ColorRole.HighlightedText, '#ffffff'),
            (QPalette.ColorRole.PlaceholderText, '#8b97ab'),
            (QPalette.ColorRole.ToolTipBase, INK), (QPalette.ColorRole.ToolTipText, '#ffffff')):
        palette.setColor(role, QColor(color))
    app.setPalette(palette)


def _ratio():
    screen = QGuiApplication.primaryScreen()
    return screen.devicePixelRatio() if screen else 1.0


def _canvas(size, ratio):
    pixmap = QPixmap(round(size * ratio), round(size * ratio))
    pixmap.setDevicePixelRatio(ratio)
    pixmap.fill(Qt.GlobalColor.transparent)
    return pixmap


def logo_pixmap(size=44, ratio=None):
    """Rounded blue-to-purple tile with three rising bars: a Top-Box scale."""
    ratio = _ratio() if ratio is None else ratio
    pixmap = _canvas(size, ratio)
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    gradient = QLinearGradient(0, 0, size, size)
    gradient.setColorAt(0, QColor(PRIMARY))
    gradient.setColorAt(1, QColor(ACCENT))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(gradient)
    p.drawRoundedRect(QRectF(0, 0, size, size), size * .24, size * .24)
    bar, gap, base, left = size * .15, size * .085, size * .76, size * .215
    for index, height in enumerate((.22, .36, .52)):
        p.setBrush(QColor(255, 255, 255, 140 if index < 2 else 255))
        x = left + index * (bar + gap)
        p.drawRoundedRect(QRectF(x, base - size * height, bar, size * height), size * .04, size * .04)
    p.end()
    return pixmap


def logo_icon():
    icon = QIcon()
    for size in (16, 24, 32, 48, 64, 128, 256):
        icon.addPixmap(logo_pixmap(size, 1.0))
    return icon


def search_icon(size=16):
    pixmap = _canvas(size, _ratio())
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    pen = QPen(QColor('#8b97ab'), size * .12)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    p.setPen(pen)
    p.drawEllipse(QRectF(size * .14, size * .14, size * .52, size * .52))
    p.drawLine(QPointF(size * .6, size * .6), QPointF(size * .86, size * .86))
    p.end()
    return QIcon(pixmap)


def tool_icon(kind, color='#2d3f5f', size=18):
    """Small line icons for the tool bar: connect (circular arrow), run (play), stop (square),
    folder, copy, home (house), clear (cross), add (plus) and queue (a list with an arrow)."""
    icon = QIcon()
    for tint, mode in ((color, QIcon.Mode.Normal), ('#a9b4c6', QIcon.Mode.Disabled)):
        pixmap = _canvas(size, _ratio())
        p = QPainter(pixmap)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor(tint), size * .11)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        s = size
        if kind == 'connect':
            p.drawArc(QRectF(s * .18, s * .18, s * .64, s * .64), 60 * 16, 290 * 16)
            p.setBrush(QColor(tint))
            p.drawPolygon(QPolygonF([QPointF(s * .62, s * .08), QPointF(s * .86, s * .26),
                                     QPointF(s * .58, s * .36)]))
        elif kind == 'run':
            p.setBrush(QColor(tint))
            p.drawPolygon(QPolygonF([QPointF(s * .3, s * .18), QPointF(s * .82, s * .5),
                                     QPointF(s * .3, s * .82)]))
        elif kind == 'stop':
            p.setBrush(QColor(tint))
            p.drawRoundedRect(QRectF(s * .24, s * .24, s * .52, s * .52), s * .08, s * .08)
        elif kind == 'folder':
            p.drawRoundedRect(QRectF(s * .12, s * .28, s * .76, s * .52), s * .06, s * .06)
            p.drawLine(QPointF(s * .14, s * .28), QPointF(s * .22, s * .18))
            p.drawLine(QPointF(s * .22, s * .18), QPointF(s * .42, s * .18))
        elif kind == 'copy':
            p.drawRoundedRect(QRectF(s * .3, s * .3, s * .5, s * .52), s * .06, s * .06)
            p.drawPolyline(QPolygonF([QPointF(s * .2, s * .66), QPointF(s * .2, s * .18),
                                      QPointF(s * .6, s * .18)]))
        elif kind == 'home':
            p.drawPolyline(QPolygonF([QPointF(s * .12, s * .5), QPointF(s * .5, s * .16),
                                      QPointF(s * .88, s * .5)]))
            p.drawPolyline(QPolygonF([QPointF(s * .24, s * .46), QPointF(s * .24, s * .84),
                                      QPointF(s * .76, s * .84), QPointF(s * .76, s * .46)]))
        elif kind == 'clear':
            p.drawLine(QPointF(s * .26, s * .26), QPointF(s * .74, s * .74))
            p.drawLine(QPointF(s * .74, s * .26), QPointF(s * .26, s * .74))
        elif kind == 'add':
            p.drawLine(QPointF(s * .5, s * .2), QPointF(s * .5, s * .8))
            p.drawLine(QPointF(s * .2, s * .5), QPointF(s * .8, s * .5))
        elif kind == 'queue':  # a list, and an arrow: go to it
            for y in (.24, .5, .76):
                p.drawLine(QPointF(s * .1, s * y), QPointF(s * .44, s * y))
            p.drawLine(QPointF(s * .58, s * .5), QPointF(s * .92, s * .5))
            p.drawPolyline(QPolygonF([QPointF(s * .76, s * .32), QPointF(s * .94, s * .5),
                                      QPointF(s * .76, s * .68)]))
        p.end()
        icon.addPixmap(pixmap, mode)
    return icon


STATE_COLOR = {'idle': MUTED, 'ok': GOOD, 'busy': WARN, 'error': BAD}


def status_glyph(state, step=0, size=28):
    """The activity banner's icon: a turning arc while busy, else a tick, '!' or a dot."""
    pixmap = _canvas(size, _ratio())
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    color = QColor(STATE_COLOR.get(state, MUTED))
    s = size
    ring = QRectF(s * .12, s * .12, s * .76, s * .76)
    if state == 'busy':
        track = QPen(QColor(color.red(), color.green(), color.blue(), 50), s * .12)
        p.setPen(track)
        p.drawEllipse(ring)
        pen = QPen(color, s * .12)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        p.setPen(pen)
        p.drawArc(ring, int(-step * 30 * 16), 100 * 16)
    else:
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(color)
        p.drawEllipse(ring)
        pen = QPen(QColor('#ffffff'), s * .1)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        if state == 'ok':
            p.drawPolyline(QPolygonF([QPointF(s * .32, s * .52), QPointF(s * .45, s * .64),
                                      QPointF(s * .69, s * .38)]))
        elif state == 'error':
            p.drawLine(QPointF(s * .5, s * .3), QPointF(s * .5, s * .54))
            p.drawPoint(QPointF(s * .5, s * .68))
        else:
            p.setBrush(QColor('#ffffff'))
            p.drawEllipse(QPointF(s * .5, s * .5), s * .07, s * .07)
    p.end()
    return pixmap


def scale_icon(key, current=False, size=20):
    """Radio-style dot in the scale's badge colour: filled with a ring when it is the current
    choice, hollow otherwise."""
    background, foreground = BADGES[key]
    pixmap = _canvas(size, _ratio())
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    s = size
    ring = QRectF(s * .14, s * .14, s * .72, s * .72)
    p.setPen(QPen(QColor(foreground), s * .09))
    p.setBrush(QColor(background))
    p.drawEllipse(ring)
    if current:
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(foreground))
        p.drawEllipse(QPointF(s * .5, s * .5), s * .17, s * .17)
    p.end()
    return QIcon(pixmap)


class BadgeDelegate(QStyledItemDelegate):
    """Draw a cell's text as a rounded pill coloured by its UserRole key."""

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        text = opt.text
        opt.text = ''
        style = opt.widget.style() if opt.widget else None
        if style:
            style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, opt.widget)
        if not text:
            return
        key = index.data(Qt.ItemDataRole.UserRole) or text
        background, foreground = BADGES.get(key, ('#eef2f8', '#4a5a78'))
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = opt.font
        font.setPointSizeF(max(7.5, font.pointSizeF() - 1))
        font.setBold(True)
        painter.setFont(font)
        metrics = QFontMetrics(font)
        width = min(metrics.horizontalAdvance(text) + 18, opt.rect.width() - 12)
        height = metrics.height() + 6
        rect = QRectF(opt.rect.left() + 8, opt.rect.center().y() - height / 2 + 1, width, height)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(background))
        painter.drawRoundedRect(rect, height / 2, height / 2)
        painter.setPen(QColor(foreground))
        label = metrics.elidedText(text, Qt.TextElideMode.ElideRight, int(width - 14))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, label)
        painter.restore()

# ====== MODULE: log_view ======
"""The work log pane: one row per event (time, type, detail), newest at the bottom."""
from PyQt6.QtCore import QSize, Qt, QTimer
from PyQt6.QtGui import QColor, QTextLayout, QTextOption
from PyQt6.QtWidgets import (QAbstractItemView, QHeaderView, QStyledItemDelegate,
                             QStyleOptionViewItem, QTreeWidget, QTreeWidgetItem)

from ui_kit import BadgeDelegate

LEVEL_TEXT = {'info': 'ข้อมูล', 'step': 'ขั้นตอน', 'ok': 'สำเร็จ', 'warn': 'คำเตือน',
              'error': 'ผิดพลาด', 'muted': 'ระบบ'}
LEVEL_COLOR = {'info': '#2d3f5f', 'step': '#1b3fd0', 'ok': '#1f9a3e', 'warn': '#b26a00',
               'error': '#c62828', 'muted': '#5f6f8a'}
# Filter key -> levels shown.
FILTERS = {
    'all': None,
    'steps': {'step', 'ok', 'warn', 'error'},
    'problems': {'warn', 'error'},
}
# A warning and an error are tinted across the row: in a real run the one line that said
# Lychee's grid had refused something looked like every line around it. (red, green, blue,
# alpha), laid over the row once it is drawn: the style sheet draws the rows itself and
# takes no background from the item.
ROW_TINT = {'warn': (255, 170, 0, 40), 'error': (220, 40, 40, 34)}
LIMIT = 3000
EXACT = Qt.ItemDataRole.UserRole + 1  # the row's time as it is copied


def text_height(text, font, width):
    """Height of text wrapped like the item view wraps it (at spaces, else anywhere)."""
    layout = QTextLayout(text, font)
    option = QTextOption()
    option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
    layout.setTextOption(option)
    height = 0.0
    layout.beginLayout()
    while True:
        line = layout.createLine()
        if not line.isValid():
            break
        line.setLineWidth(width)
        height += line.height()
    layout.endLayout()
    return height


class WrapDelegate(QStyledItemDelegate):
    """Detail column: rows grow to show the whole text instead of cutting it with '...'."""

    def sizeHint(self, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        width = max(60, self.parent().header().sectionSize(index.column()) - 16)
        return QSize(width, int(text_height(opt.text, opt.font, width)) + 12)


class LogView(QTreeWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName('LogView')
        self.setColumnCount(3)
        self.setHeaderLabels(['เวลา', 'ประเภท', 'รายละเอียด'])
        self.setRootIsDecorated(False)
        self.setUniformRowHeights(False)
        self.setWordWrap(True)
        self.setAlternatingRowColors(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setTextElideMode(Qt.TextElideMode.ElideNone)
        header = self.header()
        header.setStretchLastSection(True)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(0, 78)
        header.resizeSection(1, 92)
        self.setItemDelegateForColumn(1, BadgeDelegate(self))
        self.setItemDelegateForColumn(2, WrapDelegate(self))
        self.filter = 'all'
        # Keep showing the newest row unless the user scrolled up to read older ones.
        self.follow = True
        bar = self.verticalScrollBar()
        bar.actionTriggered.connect(lambda _: QTimer.singleShot(0, self._user_scrolled))
        bar.rangeChanged.connect(lambda *_: self.follow and self.scrollToBottom())

    def _user_scrolled(self):
        bar = self.verticalScrollBar()
        self.follow = bar.value() >= bar.maximum() - 4

    def add(self, stamp, level, text, exact=''):
        """`exact`: the time as a copy of the log has it (to the millisecond). No log file
        is written, so the copy is what a slow step is found in."""
        item = QTreeWidgetItem([stamp, LEVEL_TEXT.get(level, level), text])
        item.setData(1, Qt.ItemDataRole.UserRole, level)
        item.setData(0, Qt.ItemDataRole.UserRole, level)
        item.setData(0, EXACT, exact or stamp)
        item.setForeground(0, Qt.GlobalColor.gray)
        item.setForeground(2, _brush(LEVEL_COLOR.get(level, '#2d3f5f')))
        if level in ('step', 'ok', 'warn', 'error'):
            font = item.font(2)
            font.setBold(True)
            item.setFont(2, font)
        item.setToolTip(2, text)
        self.addTopLevelItem(item)
        allowed = FILTERS[self.filter]
        item.setHidden(allowed is not None and level not in allowed)
        while self.topLevelItemCount() > LIMIT:
            self.takeTopLevelItem(0)
        if self.follow:  # row heights settle after layout, so scroll again once that is done
            self.scrollToBottom()
            QTimer.singleShot(0, self.scrollToBottom)

    def drawRow(self, painter, option, index):
        super().drawRow(painter, option, index)
        tint = ROW_TINT.get(index.sibling(index.row(), 0).data(Qt.ItemDataRole.UserRole))
        if tint:
            painter.fillRect(option.rect, QColor(*tint))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # Long rows wrap to the detail column's width; work their heights out again.
        self.scheduleDelayedItemsLayout()

    def showEvent(self, event):
        super().showEvent(event)
        if self.follow:
            QTimer.singleShot(0, self.scrollToBottom)

    def set_filter(self, key):
        self.filter = key
        self.follow = True
        allowed = FILTERS[key]
        for index in range(self.topLevelItemCount()):
            item = self.topLevelItem(index)
            item.setHidden(allowed is not None and item.data(0, Qt.ItemDataRole.UserRole) not in allowed)
        self.scrollToBottom()

    def toPlainText(self):
        return '\n'.join(_line(self.topLevelItem(index)) for index in range(self.topLevelItemCount()))

    def selected_text(self):
        items = sorted(self.selectedItems(), key=self.indexOfTopLevelItem)
        return '\n'.join(_line(item) for item in items)


def _line(item):
    return f'{item.data(0, EXACT)}  [{item.text(1)}]  {item.text(2)}'


def _brush(color):
    from PyQt6.QtGui import QBrush, QColor
    return QBrush(QColor(color))

# ====== MODULE: item_model ======
"""Item table model and the fast search/filter proxy used by the main window."""
import re

from PyQt6.QtCore import QAbstractTableModel, QModelIndex, QSortFilterProxyModel, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont

from rules import DEFAULT_MODE, MODES, scale_key

COL_CHECK, COL_ID, COL_KIND, COL_DIRECTION, COL_LABEL, COL_FIRST, COL_LAST, COL_STATUS = range(8)
HEADERS = ('', 'Item ID', 'ประเภท', 'สเกล (คลิกขวา)', 'ชื่อข้อ', 'รหัสแรก', 'รหัสสุดท้าย', 'ผลล่าสุด')
NOT_READ = 'อ่านไม่ได้'
MUTED = QColor('#8b97ab')
STATUS_TEXT = {'ok': 'สำเร็จ', 'skip': 'ข้าม', 'done': 'มี BOX แล้ว', 'queue': 'อยู่ในคิว'}
DIRECTION_TEXT = {key: f'{mode.name} ▾' for key, mode in MODES.items()}
DIRECTION_TIP = {key: f'{mode.name} · {mode.detail} · คลิกขวาเพื่อเลือกสเกล'
                 for key, mode in MODES.items()}
CHECKED = Qt.CheckState.Checked
UNCHECKED = Qt.CheckState.Unchecked


class ItemModel(QAbstractTableModel):
    checksChanged = pyqtSignal()
    directionsChanged = pyqtSignal()
    ticked = pyqtSignal(int)  # the user ticked this one row (not a tick given to many rows)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.items = []
        self.checked = []
        self.keys = []
        self.status = {}
        self.modes = {}  # item id -> key in rules.MODES, when it is not the default
        self.codes = {}  # item id -> CodeRange, or the reason it could not be read
        self._bold = None

    def set_items(self, items, modes=None):
        """`modes`: {item id: mode key} remembered for the project."""
        self.beginResetModel()
        self.items = list(items)
        self.checked = [False] * len(self.items)
        self.keys = [f'{i.id} {i.kind_label} {i.label}'.casefold() for i in self.items]
        self.status = {}
        self.codes = {}
        known = {item.id for item in self.items}
        self.modes = {item_id: key for item_id, key in (modes or {}).items()
                      if item_id in known and key in MODES and key != DEFAULT_MODE}
        self.endResetModel()
        self.checksChanged.emit()

    def direction(self, row):
        return self.modes.get(self.items[row].id, DEFAULT_MODE)

    def set_direction(self, rows, direction):
        rows = [row for row in rows if self.direction(row) != direction]
        if not rows:
            return
        for row in rows:
            if direction == DEFAULT_MODE:
                self.modes.pop(self.items[row].id, None)
            else:
                self.modes[self.items[row].id] = direction
        self.dataChanged.emit(self.index(min(rows), COL_DIRECTION),
                              self.index(max(rows), COL_DIRECTION))
        self.directionsChanged.emit()

    def checked_rows(self):
        return [row for row, checked in enumerate(self.checked) if checked]

    def answers(self, row):
        """What the item can be answered with, to compare items by: every code with its
        label and kind (Valid / NA), in order. None while the codes are not read."""
        codes = self.codes.get(self.items[row].id)
        if codes is None or isinstance(codes, str):
            return None
        return tuple(' '.join(line.casefold().split()) for line in codes.detail.splitlines())

    def alike(self, row):
        """The rows of the other items with the same answers as this row: the same codes
        with the same labels, in the same order."""
        wanted = self.answers(row)
        if not wanted:
            return []
        return [other for other in range(len(self.items))
                if other != row and self.answers(other) == wanted]

    def selected_modes(self):
        """{item id: mode key} of the ticked items, in list order."""
        return {item_id: self.modes.get(item_id, DEFAULT_MODE) for item_id in self.selected_ids()}

    def settings(self):
        """[(item id, label, ticked, scale name)] of every item: what a Setting file keeps."""
        return [(item.id, item.label, self.checked[row], MODES[self.direction(row)].name)
                for row, item in enumerate(self.items)]

    def restore(self, settings):
        """Apply [(item id, ticked, scale as written)] of a Setting file. Only the items it
        names are touched: each gets the tick of the file, and its scale when the file has
        one that is known (a blank or unknown scale leaves the scale that is here).
        -> (ids ticked, ids given a scale, ids that are not in the list, 'id (scale)' of the
        scales that are not known)."""
        rows = {item.id.casefold(): row for row, item in enumerate(self.items)}
        ticked, scaled, missing, unknown = [], [], [], []
        on, off, by_mode = [], [], {}
        for item_id, tick, scale in settings:
            row = rows.get(item_id.casefold())
            if row is None:
                missing.append(item_id)
                continue
            name = self.items[row].id
            if scale.strip():
                key = scale_key(scale)
                if key is None:
                    unknown.append(f'{name} ({scale.strip()})')
                else:
                    by_mode.setdefault(key, []).append(row)
                    scaled.append(name)
            (on if tick else off).append(row)
            if tick:
                ticked.append(name)
        for key, mode_rows in by_mode.items():
            self.set_direction(mode_rows, key)
        self.set_checked(off, False)
        self.set_checked(on, True)
        return ticked, scaled, missing, unknown

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.items)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(HEADERS)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal:
            if role == Qt.ItemDataRole.DisplayRole:
                return HEADERS[section]
            if role == Qt.ItemDataRole.ToolTipRole and section == COL_DIRECTION:
                return 'คลิกขวาที่ข้อ หรือคลิกป้ายสเกล เพื่อเลือกมากดี / น้อยดี / Just right'
        return None

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        item = self.items[index.row()]
        col = index.column()
        status = self.status.get(item.id)
        if role == Qt.ItemDataRole.DisplayRole:
            if col == COL_ID:
                return item.id
            if col == COL_KIND:
                return item.kind_label
            if col == COL_DIRECTION:
                return DIRECTION_TEXT[self.direction(index.row())]
            if col == COL_LABEL:  # the Item ID column already shows the id the label starts with
                head, _, rest = item.label.partition(' ')
                return rest if head.casefold() == item.id.casefold() and rest else item.label
            if col in (COL_FIRST, COL_LAST):
                codes = self.codes.get(item.id)
                if isinstance(codes, str):
                    return NOT_READ
                if codes is not None:
                    return codes.first if col == COL_FIRST else codes.last
            if col == COL_STATUS and status:
                return STATUS_TEXT.get(status[0], status[0])
        elif role == Qt.ItemDataRole.CheckStateRole and col == COL_CHECK:
            return CHECKED if self.checked[index.row()] else UNCHECKED
        elif role == Qt.ItemDataRole.ToolTipRole:
            if col in (COL_ID, COL_LABEL):
                return f'{item.id} · {item.label}' if item.label else item.id
            if col == COL_DIRECTION:
                return DIRECTION_TIP[self.direction(index.row())]
            if col in (COL_FIRST, COL_LAST):
                codes = self.codes.get(item.id)
                if isinstance(codes, str):
                    return f'{NOT_READ}: {codes}'
                if codes is not None:
                    return f'{item.id} · {codes.count} รหัส\n{codes.detail}'
            if col == COL_STATUS and status:
                return status[1]
        elif role == Qt.ItemDataRole.ForegroundRole and col in (COL_FIRST, COL_LAST):
            if isinstance(self.codes.get(item.id), str):
                return MUTED
        elif role == Qt.ItemDataRole.UserRole:
            if col == COL_KIND:
                return item.kind_label
            if col == COL_DIRECTION:
                return self.direction(index.row())
            if col == COL_STATUS and status:
                return status[0]
        elif role == Qt.ItemDataRole.FontRole and col == COL_ID:
            if self._bold is None:
                self._bold = QFont()
                self._bold.setBold(True)
            return self._bold
        return None

    def flags(self, index):
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.column() == COL_CHECK:
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if role == Qt.ItemDataRole.CheckStateRole and index.column() == COL_CHECK:
            self.tick(index.row(), value in (CHECKED, CHECKED.value))
            return True
        return False

    def tick(self, row, checked):
        """One row ticked or unticked by the user, by a click or the space bar."""
        was = self.checked[row]
        self.set_checked([row], checked)
        if checked and not was:
            self.ticked.emit(row)

    def set_checked(self, rows, checked):
        rows = [row for row in rows if self.checked[row] != checked]
        if not rows:
            return
        for row in rows:
            self.checked[row] = checked
        self.dataChanged.emit(self.index(min(rows), COL_CHECK), self.index(max(rows), COL_CHECK),
                              [Qt.ItemDataRole.CheckStateRole])
        self.checksChanged.emit()

    def toggle(self, row):
        self.tick(row, not self.checked[row])

    def selected_ids(self):
        return [item.id for item, checked in zip(self.items, self.checked) if checked]

    def set_codes(self, results):
        """{item id: CodeRange or reason text}; ids not in the list are ignored."""
        known = {item.id for item in self.items}
        self.codes.update({k: v for k, v in results.items() if k in known})
        if self.items:
            self.dataChanged.emit(self.index(0, COL_FIRST), self.index(len(self.items) - 1, COL_LAST))

    def set_status(self, results):
        self.status.update(results)
        if self.items:
            self.dataChanged.emit(self.index(0, COL_STATUS),
                                  self.index(len(self.items) - 1, COL_STATUS))


class ItemFilter(QSortFilterProxyModel):
    """Comma separates alternatives; spaces inside one alternative must all match."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.groups = []
        self.kind = 'all'

    def set_query(self, text):
        groups = []
        for part in re.split(r'[,;\n]+', text.casefold()):
            terms = part.split()
            if terms:
                groups.append(terms)
        if groups != self.groups:
            self.groups = groups
            self.refresh()

    def set_kind(self, kind):
        if kind != self.kind:
            self.kind = kind
            self.refresh()

    def refresh(self):
        self.invalidateFilter()

    def filterAcceptsRow(self, row, parent):
        model = self.sourceModel()
        item = model.items[row]
        if self.kind == 'sa' and item.kind != 'SA':
            return False
        if self.kind == 'loop' and item.kind != 'LOOP(SA)':
            return False
        if self.kind == 'checked' and not model.checked[row]:
            return False
        if not self.groups:
            return True
        key = model.keys[row]
        return any(all(term in key for term in terms) for terms in self.groups)

# ====== MODULE: workbench ======
"""The window both screens share: tool bar, work log, status bar and the Lychee job."""
import os
import traceback
import winsound
from datetime import datetime

# Let pywinauto initialize COM before the Qt event loop starts.
import comtypes
from PyQt6.QtCore import (QElapsedTimer, QSettings, QSize, QStandardPaths, Qt, QThread, QTimer,
                          pyqtSignal)
from PyQt6.QtGui import (QAction, QCloseEvent, QFontMetrics, QGuiApplication,
                         QKeySequence, QShortcut)
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFileDialog, QFrame, QHBoxLayout, QLabel, QMainWindow, QMenu,
    QMessageBox, QProgressBar, QPushButton, QSizePolicy, QSplitter, QToolButton, QVBoxLayout,
    QWidget,
)

from app_info import APP_ID, APP_NAME, VERSION
from clipboard import forget_own_clipboard, give_back_clipboard, snapshot_clipboard
from errors import Cancelled
from log_view import LogView
from lychee_ui import TIMINGS, UPDATE_WAIT, WARN_MARK, Lychee, StopSignal
from run_report import ENDED_WELL, RunReport, write_report
from ui_kit import (BAD, PRIMARY_DARK, QUEUE, SIZES, current_size, logo_icon, logo_pixmap, set_size,
                    space, status_glyph, style, tool_icon)
from work_queue import KIND_TEXT, STATE_TEXT

SPEED_HINTS = {
    'fast': 'ลดเวลารอระหว่างแต่ละคำสั่ง เหมาะกับเครื่องที่ Lychee ตอบสนองเร็ว',
    'standard': 'จังหวะเดียวกับเวอร์ชัน 1.0.7 ใช้เมื่อโหมดเร็วหยุดกลางทางบ่อย',
}
VIEW_HINTS = {
    'preview': 'แสดง Lychee ตามปกติ เห็นทุกขั้นตอนที่โปรแกรมทำ',
    'bg': 'ซ่อนหน้าต่าง Lychee ไว้นอกจอระหว่างรัน · ใช้เมาส์และคีย์บอร์ดทำงานอื่นได้ '
          'เพราะโปรแกรมส่งปุ่มเข้าหน้าต่าง Lychee โดยตรง · เลี่ยง Copy/Paste ระหว่างรัน '
          '(Clipboard ใช้ร่วมกับโปรแกรม)',
}
# What the job strip says under the name of a job, by how Lychee is shown meanwhile.
BG_NOTE = ('ใช้เมาส์และคีย์บอร์ดทำงานอื่นได้ (เลี่ยง Copy/Paste) '
           '· หยุด: ปุ่มหยุด หรือกด Esc ค้างขณะหน้าต่างนี้อยู่ด้านหน้า')
VIEW_NOTES = {
    True: f'BG: Lychee อยู่นอกจอ · {BG_NOTE}',
    False: 'Preview: Lychee ทำงานให้เห็น · ปล่อยเมาส์และคีย์บอร์ดไว้ · กด Esc ค้างเพื่อหยุด',
}
VIEW_END = 'ทั้งสองแบบ: เมื่อ Update Data เสร็จ Lychee จะแสดงข้อความไว้ให้กด OK เอง'
# The sound of Windows for the end of a job: a run that finished, a job that met a problem.
SOUNDS = {'done': winsound.MB_ICONASTERISK, 'error': winsound.MB_ICONHAND}
# The program writes no log file. What a problem left behind (the traceback) is kept until
# the program closes and goes with a copy of the log.
TRACE_HEAD = '--- รายละเอียดทางเทคนิคของปัญหาล่าสุด ---'
TRACE_NOTE = 'ถ้าจะแจ้งปัญหานี้ กด “คัดลอกบันทึกทั้งหมด” แล้วส่งข้อความที่ได้ (มีรายละเอียดทางเทคนิคติดไปด้วย)'
COPY_LOG = 'คัดลอกบันทึก'
COPIED = 'คัดลอกแล้ว ✓'
COPY_HINT = ('ถ้าจะแจ้งปัญหานี้ กด “คัดลอกบันทึก” แล้ววางส่งได้เลย · โปรแกรมไม่เก็บไฟล์ Log ไว้ในเครื่อง '
             'บันทึกจะหายเมื่อปิดโปรแกรม')
REPORT_TEXT = 'บันทึกรายงาน Excel…'
REPORT_TIP = ('บันทึกผลของรอบที่เพิ่งรันเป็นไฟล์ Excel: ข้อที่สร้าง ข้อที่ข้ามและเหตุผล เวลาที่ใช้ '
              'และคำเตือน · โปรแกรมเขียนไฟล์เมื่อกดปุ่มนี้เท่านั้น')


class Job(QThread):
    """One piece of work with Lychee on its own thread. `work(lychee, job)` does it and
    reports through the job's signals; the clipboard is put back afterwards."""
    message = pyqtSignal(str)
    progress = pyqtSignal(int, str)
    found = pyqtSignal(str, object)     # project, items
    scanned = pyqtSignal(object)        # ids whose new item already exists
    coded = pyqtSignal(object)          # {item id: CodeRange or reason}
    answered = pyqtSignal(object)       # {item id: Answers or reason}
    completed = pyqtSignal(object, object, object)
    staged = pyqtSignal(str, object)    # a part of the queue is saved: kind, its result
    failed = pyqtSignal(str, str)
    cancelled = pyqtSignal(str)

    def __init__(self, timing, work):
        super().__init__()
        self.timing = timing
        self.work = work
        self.stop = StopSignal()

    def report(self, percent, text):
        self.progress.emit(int(percent), text)

    def run(self):
        comtypes.CoInitialize()
        saved = None
        self.stop.watch_escape()
        try:
            forget_own_clipboard()
            saved = snapshot_clipboard()
            self.work(Lychee(self.message.emit, self.timing, self.stop), self)
        except Cancelled as exc:
            self.cancelled.emit(str(exc))
        except Exception as exc:
            self.failed.emit(str(exc), traceback.format_exc())
        finally:
            self.stop.unwatch()
            try:
                # Not when the user has copied something meanwhile (BG): that stays theirs.
                give_back_clipboard(saved)
            except Exception:
                pass
            comtypes.CoUninitialize()


def pane(title, info=None):
    """A desktop-style pane: white panel with a title strip. Returns (frame, header row, body)."""
    frame = QFrame(objectName='Pane')
    outer = QVBoxLayout(frame)
    outer.setContentsMargins(0, 0, 0, 0)
    outer.setSpacing(0)
    header = QFrame(objectName='PaneHeader')
    head = QHBoxLayout(header)
    head.setContentsMargins(12, 7, 8, 7)
    head.setSpacing(6)
    head.addWidget(QLabel(title, objectName='PaneTitle'))
    if info is not None:
        head.addWidget(info)
    head.addStretch()
    outer.addWidget(header)
    body = QWidget()
    outer.addWidget(body, 1)
    return frame, head, body


# What the banner says under the stage while Lychee runs Update Data, and what is left for
# the user when it is done: Lychee's own message is left open for them.
UPDATE_NOTE = ('Lychee กำลัง Update Data ทั้งโปรเจกต์ · อาจใช้เวลาหลายนาที · ไม่ต้องกดอะไร '
               'โปรแกรมรอให้จนเสร็จ')
PRESS_OK = 'เหลือกด OK ที่กล่อง Update Data ใน Lychee'
PRESS_OK_STEP = 'ขั้นสุดท้าย (ทำเอง): กด OK ที่กล่อง “Update Data สำเร็จ” ใน Lychee เพื่อปิด'


class HintBlock(QWidget):
    """Under a table: the one thing to do, in a band, and the longer explanation behind
    'รายละเอียด' (closed until asked for; the choice is kept). Two blocks of small grey text
    under every table were more than anyone read."""

    def __init__(self, tip, more):
        super().__init__()
        box = QVBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(4)
        row = QHBoxLayout()
        row.setSpacing(6)
        band = QLabel(tip, objectName='ScaleTip', wordWrap=True)
        band.setTextFormat(Qt.TextFormat.RichText)
        row.addWidget(band, 1)
        self.button = QPushButton(objectName='More')
        self.button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.button.setToolTip(more)
        self.button.clicked.connect(lambda: self.show_more(not self.more.isVisibleTo(self)))
        row.addWidget(self.button, 0, Qt.AlignmentFlag.AlignVCenter)
        box.addLayout(row)
        self.more = QLabel(more, objectName='Muted', wordWrap=True)
        box.addWidget(self.more)
        self.show_more(QSettings(APP_ID, APP_ID).value('hint_details', False, type=bool), keep=False)

    def show_more(self, on, keep=True):
        self.more.setVisible(on)
        self.button.setText('ซ่อนรายละเอียด ▴' if on else 'รายละเอียด ▾')
        if keep:
            QSettings(APP_ID, APP_ID).setValue('hint_details', bool(on))


QUEUE_ADD_TEXT = 'เพิ่มเข้าคิว'    # the button that keeps the chosen items for later
QUEUE_OPEN_TEXT = 'ไปหน้าคิว'    # the button that shows the queue screen


def tool_button(text, icon, tip, slot, name=None):
    button = QToolButton(objectName=name) if name else QToolButton()
    button.setText(text)
    button.setIcon(icon)
    button.setIconSize(QSize(16, 16))
    button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
    button.setToolTip(tip)
    button.setCursor(Qt.CursorShape.PointingHandCursor)
    button.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)  # never cut the text
    button.clicked.connect(slot)
    return button


def separator():
    return QFrame(objectName='ToolSep')


def problem_box(parent, message, copy):
    """The box of a problem that stopped a job (not shown yet). Its second button calls
    `copy` (the log goes to the clipboard) and leaves the box open: no log file is written,
    so the log on the screen is all the evidence there is, and the moment the problem is
    read is the moment to take it."""
    box = QMessageBox(QMessageBox.Icon.Warning, 'ตรวจสอบหน้าจอ Lychee', message,
                      QMessageBox.StandardButton.Ok, parent)
    box.setInformativeText(COPY_HINT)
    button = box.addButton(COPY_LOG, QMessageBox.ButtonRole.ActionRole)
    try:
        button.clicked.disconnect()  # a button of a message box closes it: this one does not
    except TypeError:
        pass

    def copied():
        copy()
        button.setText(COPIED)

    button.clicked.connect(copied)
    box.setDefaultButton(QMessageBox.StandardButton.Ok)
    box.setEscapeButton(QMessageBox.StandardButton.Ok)
    return box


def confirm_leaving_queue(parent, queue):
    """The queue is kept when the program closes, so nothing is asked for work that only
    waits. Items that are saved in Lychee without its Update Data are worth a word: the
    data in Lychee is not up to date until someone runs it."""
    if queue is None or not queue.needs_update:
        return True
    answer = QMessageBox.question(
        parent, APP_NAME,
        'มีข้อที่สร้างและบันทึกใน Lychee แล้วแต่ยังไม่ได้ Update Data\n'
        'คิวจะถูกเก็บไว้: เปิดโปรแกรมครั้งหน้าแล้วกด “Update Data” ที่หน้าคิวงานได้ '
        'หรือกด Update Data ใน Lychee เอง\n\nปิดโปรแกรมหรือไม่')
    return answer == QMessageBox.StandardButton.Yes


class Workbench(QMainWindow):
    """Tool bar, item pane, work log and status bar, and the life of a Job. A screen says
    what its items are and what its run does: see the hooks at the end of the class."""
    SUBTITLE = ''          # after the program name in the title bar
    WORK_NAME = ''         # the screen's work as a report names it; the SUBTITLE when empty
    RUN_TEXT = 'รัน'
    RUN_TIP = ''
    SEARCHABLE = False     # the screen has a search box (self.search) and focus_search()
    QUEUE_KIND = None      # work_queue.T2B / NUMERIC on a screen whose items can be queued
    QUEUE_SCREEN = False   # the queue screen itself
    ROW_HEIGHT = 46        # of the screen's table (self.table) in the 'large' size: two lines

    def __init__(self, home=None, queue=None, go=None):
        super().__init__()
        self.home = home    # called to go back to the start menu; None when there is none
        self.queue = queue  # the WorkQueue every screen shares; None when there is none
        self.go = go        # go('queue' / 't2b' / 'numeric') shows that screen
        self.queue_shadow = {}  # item id -> the status an 'in the queue' mark covers
        self.project = ''
        self.project_name = ''
        self.task = None
        self.settings = QSettings(APP_ID, APP_ID)
        self.speed = self.settings.value('speed', 'fast')
        if self.speed not in TIMINGS:
            self.speed = 'fast'
        self.view = 'bg'  # every start is BG; Preview is chosen per session when wanted
        self.trace = ''         # the traceback of the last problem; goes with a copy of the log
        self.report = None      # RunReport of the last run that ended on this screen
        self.run_started = datetime.now()
        self.run_notes = []     # (time, text) of the warnings logged while the job ran
        self.elapsed = QElapsedTimer()
        self.clock = QTimer(self, interval=500, timeout=self.tick)
        self.spin = QTimer(self, interval=150, timeout=self.spin_icon)
        self.spin_step = 0
        self.last_stage = ''
        self.run_detail = ''    # the banner's second line of the job that is running
        self.run_warnings = 0   # warnings logged while it ran
        self.prepare()

        self.setWindowTitle(' · '.join(filter(None, (f'{APP_NAME} {VERSION}', self.SUBTITLE))))
        self.setWindowIcon(logo_icon())
        screen = QGuiApplication.primaryScreen().availableGeometry()
        self.resize(min(1320, screen.width() - 40), min(880, screen.height() - 40))
        self.setMinimumHeight(620)  # the minimum width follows the tool bar, so it is never cut
        self.build_ui()
        self.restore_layout()
        self.set_busy(False)

        self.set_state('idle', 'ยังไม่ได้เชื่อมต่อ')
        self.set_activity('idle', 'รอเชื่อมต่อ Lychee',
                          'เปิดโปรเจกต์ใน Lyche-Epoch แล้วกด “เชื่อมต่อ Lychee” (F5)')
        self.log(f'{self.windowTitle()} พร้อมใช้งาน', 'step')
        self.update_selection()
        self.update_counts()
        if self.queue is not None:
            self.queue.changed.connect(self.queue_changed)
            self.queue_changed()

    def build_ui(self):
        self.build_menu()
        root = QWidget(objectName='Root')
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addWidget(self.build_toolbar())

        work = QWidget()
        area = QVBoxLayout(work)
        area.setContentsMargins(10, 10, 10, 8)
        area.setSpacing(0)

        # Two full-height panes side by side: the item list and the work log. The run settings
        # live in the tool bar, so nothing else takes space from them.
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.setChildrenCollapsible(False)
        self.splitter.setHandleWidth(10)
        self.splitter.addWidget(self.build_items_pane())
        self.splitter.addWidget(self.build_log_pane())
        # Two thirds for the items: with 8 to 5 the item names were cut to a few words.
        self.splitter.setStretchFactor(0, 2)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setSizes([860, 430])
        area.addWidget(self.splitter, 1)
        layout.addWidget(work, 1)

        self.build_status_bar()
        if self.SEARCHABLE:
            QShortcut(QKeySequence('Ctrl+F'), self, activated=self.focus_search)
        self.fit_toolbar()

    def fit_toolbar(self):
        """The names beside the two switches of the tool bar are shown when the bar still
        fits the screen with them (a window cannot be narrower than its tool bar)."""
        for caption in self.captions:
            caption.setVisible(True)
        room = QGuiApplication.primaryScreen().availableGeometry().width() - 24
        if self.toolbar.minimumSizeHint().width() > room:
            for caption in self.captions:
                caption.setVisible(False)

    def build_menu(self):
        bar = self.menuBar()
        file_menu = bar.addMenu('ไฟล์')
        self.home_action = None
        if self.home is not None:
            self.home_action = file_menu.addAction('กลับเมนูเริ่มต้น', self.go_home)
            file_menu.addSeparator()
        own = self.file_actions()
        for action in own:
            file_menu.addAction(action)
        if own:
            file_menu.addSeparator()
        self.report_action = file_menu.addAction('บันทึกรายงานผลการรันเป็น Excel…', self.save_report)
        self.report_action.setEnabled(False)
        file_menu.addAction('คัดลอกบันทึกทั้งหมด', self.copy_log)
        file_menu.addSeparator()
        file_menu.addAction('ออกจากโปรแกรม', self.close)

        work_menu = bar.addMenu('การทำงาน')
        self.connect_action = QAction('เชื่อมต่อ Lychee', self, shortcut=QKeySequence('F5'),
                                      triggered=self.scan)
        self.run_action = QAction(self.RUN_TEXT, self, shortcut=QKeySequence('Ctrl+R'),
                                  triggered=self.press_run)
        self.stop_action = QAction('หยุดการทำงาน (หรือกด Esc ค้าง)', self, triggered=self.request_stop)
        self.queue_action = self.queue_open_action = None
        if self.queue is not None and self.QUEUE_KIND:
            self.queue_action = QAction('เพิ่มข้อที่เลือกเข้าคิว (ยังไม่รัน)', self,
                                        shortcut=QKeySequence('Ctrl+E'), triggered=self.enqueue)
        if self.queue is not None and self.go is not None and not self.QUEUE_SCREEN:
            self.queue_open_action = QAction('ไปหน้าคิว (รันทั้งหมดที่นั่น)', self,
                                             shortcut=QKeySequence('F6'), triggered=self.open_queue)
        for action in (self.connect_action, self.run_action, self.queue_action, self.stop_action,
                       *self.extra_actions(), self.queue_open_action):
            if action is not None:
                work_menu.addAction(action)
        work_menu.addSeparator()
        self.speed_menu = work_menu.addMenu('ความเร็ว')
        self.view_menu = work_menu.addMenu('การแสดง Lychee ระหว่างรัน')
        self.sound_action = QAction('เสียงแจ้งเตือนเมื่อรันเสร็จหรือพบปัญหา', self, checkable=True)
        self.sound_action.setChecked(self.sound_on())
        self.sound_action.toggled.connect(lambda on: self.settings.setValue('alert_sound', bool(on)))
        work_menu.addAction(self.sound_action)
        # every screen has this menu and they share the choice: shown as it is now
        work_menu.aboutToShow.connect(lambda: self.sound_action.setChecked(self.sound_on()))

        view_menu = bar.addMenu('มุมมอง')
        if self.SEARCHABLE:
            view_menu.addAction('ค้นหาข้อ', QKeySequence('Ctrl+F'), self.focus_search)
        view_menu.addAction('ล้างบันทึกบนหน้าจอ', self.clear_log)
        view_menu.addSeparator()
        size_menu = view_menu.addMenu('ขนาดตัวอักษรและแถว')
        self.size_actions = {}
        for key, (name, *_) in SIZES.items():
            action = size_menu.addAction(name)
            action.setCheckable(True)
            action.triggered.connect(lambda _, key=key: self.choose_size(key))
            self.size_actions[key] = action
        size_menu.aboutToShow.connect(self.show_size)  # every screen has this menu: as it is now
        view_menu.addAction('คืนค่าการจัดวางหน้าต่าง', self.reset_layout)

        help_menu = bar.addMenu('ช่วยเหลือ')
        help_menu.addAction(f'เกี่ยวกับ {APP_NAME}', self.show_about)

    def build_toolbar(self):
        bar = self.toolbar = QFrame(objectName='Toolbar')
        self.captions = []
        row = QHBoxLayout(bar)
        row.setContentsMargins(12, 7, 12, 7)
        row.setSpacing(6)
        logo = QLabel()
        logo.setPixmap(logo_pixmap(28))
        logo.setToolTip(f'{APP_NAME} {VERSION}')
        row.addWidget(logo)
        row.addSpacing(4)
        self.home_button = None
        if self.home is not None:
            self.home_button = tool_button('เมนู', tool_icon('home'),
                                           'กลับไปเลือกงาน: ทำ T2B โค้ด, แตก Code ข้อ Numeric หรือ คิวงาน',
                                           self.go_home)
            row.addWidget(self.home_button)
            row.addWidget(separator())
        self.connect_button = tool_button('เชื่อมต่อ Lychee', tool_icon('connect', PRIMARY_DARK),
                                          'อ่านรายการข้อจากโปรเจกต์ที่เปิดอยู่ (F5)', self.scan)
        row.addWidget(self.connect_button)
        self.run_button = tool_button(self.RUN_TEXT, tool_icon('run', '#ffffff'), self.RUN_TIP,
                                      self.press_run, 'RunTool')
        row.addWidget(self.run_button)
        self.stop_button = tool_button('หยุด', tool_icon('stop', BAD),
                                       'หยุดก่อนคำสั่งถัดไป (หรือกด Esc ค้างไว้ · โหมด BG: กดขณะหน้าต่างนี้อยู่ด้านหน้า)',
                                       self.request_stop, 'StopTool')
        row.addWidget(self.stop_button)
        # The queue has a group of its own, in its own colour and away from Run: the two
        # were side by side, only Run stood out, and Run was pressed where the queue was meant.
        self.queue_button = self.queue_open = None
        if self.queue_action is not None or self.queue_open_action is not None:
            row.addWidget(separator())
        if self.queue_action is not None:
            self.queue_button = tool_button(
                QUEUE_ADD_TEXT, tool_icon('add', '#ffffff'),
                'เก็บข้อที่เลือกไว้ในคิว ยังไม่รัน และยังไม่มีอะไรเกิดขึ้นใน Lychee · ไปเลือกงานอื่นต่อได้ '
                'แล้วรันทั้งหมดที่หน้าคิว โดย Update Data ครั้งเดียวตอนจบ (Ctrl+E)',
                self.enqueue, 'QueueAdd')
            row.addWidget(self.queue_button)
        if self.queue_open_action is not None:
            self.queue_open = tool_button(QUEUE_OPEN_TEXT, tool_icon('queue', QUEUE),
                                          'ไปหน้าคิว: ดูงานที่รอ รันทั้งหมด และดูสรุปผล (F6)',
                                          self.open_queue, 'QueueTool')
            row.addWidget(self.queue_open)
        row.addStretch()

        def segmented(label, caption, prop, options, current, tips, slot, menu):
            # Two switches that look alike need their names; fit_toolbar() hides the names
            # when the bar would not fit the screen with them (the tooltip and the status
            # bar still say what the choice is).
            name = QLabel(caption, objectName='ToolbarLabel')
            name.setToolTip(label)
            self.captions.append(name)
            row.addWidget(name)
            group = QButtonGroup(self)
            box = QHBoxLayout()
            box.setSpacing(0)
            for index, (key, text) in enumerate(options):
                button = QPushButton(text, objectName='Segment', checkable=True)
                button.setMinimumHeight(28)
                button.setProperty(prop, key)
                button.setProperty('side', 'left' if index == 0 else 'right')  # not 'pos': that is the widget's place
                button.setCursor(Qt.CursorShape.PointingHandCursor)
                button.setChecked(key == current)
                button.setToolTip(f'{label}: {tips[key]}')
                group.addButton(button)
                box.addWidget(button)
                action = menu.addAction(text)
                action.setCheckable(True)
                action.setChecked(key == current)
                action.triggered.connect(lambda _, b=button: (b.setChecked(True), slot(b)))
                button.setProperty('action', action)
            group.buttonClicked.connect(slot)
            row.addLayout(box)
            return group

        self.speed_group = segmented('ความเร็ว', 'ความเร็ว', 'speed', (('fast', 'เร็ว'), ('standard', 'มาตรฐาน')),
                                     self.speed, SPEED_HINTS, self.set_speed, self.speed_menu)
        row.addSpacing(6)
        self.view_group = segmented('แสดง Lychee', 'Lychee', 'view', (('preview', 'Preview'), ('bg', 'BG')),
                                    self.view, {k: f'{t}\n{VIEW_END}' for k, t in VIEW_HINTS.items()},
                                    self.set_view, self.view_menu)
        row.addSpacing(6)
        row.addWidget(separator())
        self.pill = QLabel(objectName='Pill')
        row.addWidget(self.pill)
        return bar

    def build_log_pane(self):
        frame = QFrame(objectName='Pane')
        outer = QVBoxLayout(frame)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # What the program is doing right now: big, on top of the log.
        self.activity = QFrame(objectName='Activity')
        banner = QVBoxLayout(self.activity)
        banner.setContentsMargins(16, 12, 16, 12)
        banner.setSpacing(8)
        row = QHBoxLayout()
        row.setSpacing(12)
        self.activity_icon = QLabel(objectName='ActivityIcon', alignment=Qt.AlignmentFlag.AlignCenter)
        row.addWidget(self.activity_icon, 0, Qt.AlignmentFlag.AlignTop)
        texts = QVBoxLayout()
        texts.setSpacing(2)
        self.stage = QLabel(objectName='ActivityText')
        self.stage.setWordWrap(True)
        texts.addWidget(self.stage)
        self.activity_detail = QLabel(objectName='Muted')
        self.activity_detail.setWordWrap(True)
        texts.addWidget(self.activity_detail)
        self.report_button = QPushButton(REPORT_TEXT, objectName='Link')
        self.report_button.setToolTip(REPORT_TIP)
        self.report_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.report_button.clicked.connect(self.save_report)
        self.report_button.hide()  # shown once a run has ended
        # under the texts: beside the figures it took the width the banner's title needs
        texts.addWidget(self.report_button, 0, Qt.AlignmentFlag.AlignLeft)
        row.addLayout(texts, 1)
        figures = QVBoxLayout()
        figures.setSpacing(2)
        self.percent_label = QLabel(objectName='ActivityMeta', alignment=Qt.AlignmentFlag.AlignRight)
        self.elapsed_label = QLabel(objectName='ActivityMeta', alignment=Qt.AlignmentFlag.AlignRight)
        figures.addWidget(self.percent_label)
        figures.addWidget(self.elapsed_label)
        figures.addStretch()
        row.addLayout(figures)
        banner.addLayout(row)
        self.bar = QProgressBar(textVisible=False)
        self.bar.setRange(0, 100)
        banner.addWidget(self.bar)
        outer.addWidget(self.activity)

        header = QFrame(objectName='PaneHeader')
        header.setStyleSheet('QFrame#PaneHeader { border-radius: 0px; }')
        head = QHBoxLayout(header)
        head.setContentsMargins(12, 5, 8, 5)
        head.setSpacing(6)
        head.addWidget(QLabel('บันทึกการทำงาน', objectName='PaneTitle'))
        self.log_count = QLabel(objectName='PaneInfo')
        head.addWidget(self.log_count)
        head.addStretch()
        self.log_filter = QComboBox()
        self.log_filter.setToolTip('เลือกประเภทบันทึกที่แสดง')
        for key, text in (('all', 'ทุกรายการ'), ('steps', 'ขั้นตอนและผล'),
                          ('problems', 'คำเตือน / ผิดพลาด')):
            self.log_filter.addItem(text, key)
        self.log_filter.currentIndexChanged.connect(
            lambda _: self.log_view.set_filter(self.log_filter.currentData()))
        head.addWidget(self.log_filter)
        for tip, icon, slot in (('คัดลอกบันทึกทั้งหมด', 'copy', self.copy_log),
                                ('ล้างบันทึกบนหน้าจอ', 'clear', self.clear_log)):
            button = tool_button('', tool_icon(icon), tip, slot)
            button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            head.addWidget(button)
        outer.addWidget(header)

        self.log_view = LogView()
        self.log_view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.log_view.customContextMenuRequested.connect(self.log_menu)
        outer.addWidget(self.log_view, 1)
        return frame

    def build_status_bar(self):
        status = self.statusBar()
        status.setSizeGripEnabled(True)
        status.showMessage('โหมด BG: ระหว่างรันใช้เมาส์และคีย์บอร์ดทำงานอื่นได้ (เลี่ยง Copy/Paste) '
                           '· โหมด Preview: ปล่อยเมาส์และคีย์บอร์ดไว้ · หยุดด้วยปุ่มหยุดหรือ Esc')
        self.status_mode = QLabel(objectName='StatusCell')
        self.status_project = QLabel(objectName='StatusCell')
        status.addPermanentWidget(self.status_mode)
        status.addPermanentWidget(self.status_project)
        self.update_mode_hint()

    def task_log(self, text):
        """A line from the job: one that Lychee.warn() wrote is shown as a warning."""
        if text.startswith(WARN_MARK):
            self.log(text[len(WARN_MARK):], 'warn')
        else:
            self.log(text)

    def log(self, text, level='info'):
        now = datetime.now()
        stamp = f'{now:%H:%M:%S}'
        if level == 'warn' and self.task is not None:
            self.run_warnings += 1
            self.run_notes.append((stamp, text))
        # The screen shows the second; a copy of the log has the millisecond.
        self.log_view.add(stamp, level, text, f'{stamp}.{now.microsecond // 1000:03d}')
        self.log_count.setText(f'{self.log_view.topLevelItemCount()} รายการ')

    def log_menu(self, point):
        menu = QMenu(self.log_view)
        selected = menu.addAction('คัดลอกแถวที่เลือก')
        selected.setEnabled(bool(self.log_view.selectedItems()))
        everything = menu.addAction('คัดลอกทั้งหมด')
        chosen = menu.exec(self.log_view.viewport().mapToGlobal(point))
        if chosen is selected:
            QGuiApplication.clipboard().setText(self.log_view.selected_text())
        elif chosen is everything:
            self.copy_log()

    def set_state(self, state, text):
        # Long project names are cut short in the tool bar; the full text is in the tooltip.
        self.pill.setText(QFontMetrics(self.pill.font()).elidedText(
            f'●  {text}', Qt.TextElideMode.ElideRight, 150))
        self.pill.setToolTip(text)
        self.pill.setProperty('state', state)
        self.pill.style().unpolish(self.pill)
        self.pill.style().polish(self.pill)
        self.status_project.setText(self.project_name or 'ยังไม่ได้เชื่อมต่อโปรเจกต์')

    def set_activity(self, state, text, detail=''):
        """The banner above the log: what the program is doing now."""
        self.activity.setProperty('state', state)
        self.activity.style().unpolish(self.activity)
        self.activity.style().polish(self.activity)
        for label in self.activity.findChildren(QLabel):
            label.style().unpolish(label)
            label.style().polish(label)
        if state == 'busy':
            if not self.spin.isActive():
                self.spin.start()
        else:
            self.spin.stop()
            self.activity_icon.setPixmap(status_glyph('ok' if state == 'done' else state))
        self.stage.setText(text)
        self.activity_detail.setText(detail)
        self.activity_detail.setVisible(bool(detail))

    def run_time(self):
        seconds = self.elapsed.elapsed() // 1000 if self.elapsed.isValid() else 0
        return f'{seconds // 60}:{seconds % 60:02d} นาที'

    def warning_note(self):
        return (f'มีคำเตือน {self.run_warnings} รายการระหว่างรัน (โปรแกรมทำต่อเองแล้ว)'
                if self.run_warnings else '')

    def log_finished(self, text, press_ok=True):
        """The last lines of a run that ended well: what was made, how long it took, whether
        there were warnings, and the one step that is left for the user."""
        self.log(' · '.join(filter(None, (f'เสร็จทั้งหมด · {text}', f'ใช้เวลา {self.run_time()}',
                                          self.warning_note()))), 'ok')
        if press_ok:
            self.log(PRESS_OK_STEP, 'step')

    def show_finished(self, title, detail=''):
        """The banner of a run that ended well: green, and it says what is left to do."""
        self.set_activity('done', title, ' · '.join(filter(None, (detail, self.warning_note()))))

    # ----- the report of a run ---------------------------------------------

    def mode_text(self):
        return (f'{"BG" if self.view == "bg" else "Preview"} · '
                f'{"เร็ว" if self.speed == "fast" else "มาตรฐาน"}')

    def keep_report(self, rows, ending=ENDED_WELL):
        """The run that just ended, kept for “บันทึกรายงาน Excel”. `rows`: [(item id, label,
        work, result, detail)]. Nothing is written until the user asks for the file."""
        self.report = RunReport(self.WORK_NAME or self.SUBTITLE, self.project_name, self.run_started,
                                self.run_time(), self.mode_text(), ending, list(rows),
                                list(self.run_notes))
        self.show_report_controls()

    def report_rows(self, status):
        """keep_report() rows from {item id: (state, text)} of a screen with an item list,
        in the order of that list."""
        labels = {item.id: item.label for item in self.model.items}
        place = {item_id: number for number, item_id in enumerate(labels)}
        return [(item_id, labels.get(item_id, ''), KIND_TEXT[self.QUEUE_KIND], STATE_TEXT[state], text)
                for item_id, (state, text) in sorted(status.items(),
                                                      key=lambda pair: place.get(pair[0], len(place)))]

    def drop_report(self):
        """A new run starts: the report of the one before is no longer what the screen shows."""
        self.report = None
        self.show_report_controls()

    def show_report_controls(self):
        ready = self.report is not None and self.task is None
        self.report_action.setEnabled(ready)
        self.report_button.setVisible(self.report is not None)
        self.report_button.setEnabled(ready)

    def save_report(self):
        """The report of the last run, as an Excel file the user names."""
        if self.report is None or self.task is not None:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, 'บันทึกรายงานผลการรัน',
            os.path.join(self.setting_folder(), f'{self.report.file_name()}.xlsx'), 'Excel (*.xlsx)')
        if path:
            self.export_report(path if path.lower().endswith('.xlsx') else f'{path}.xlsx')

    def export_report(self, path):
        try:
            write_report(path, self.report)
        except OSError as exc:
            self.log(f'บันทึกรายงานไม่ได้ · {path} · {exc.strerror or exc}', 'warn')
            QMessageBox.warning(self, 'บันทึกรายงานไม่ได้',
                                f'เขียนไฟล์นี้ไม่ได้\n{path}\n\nถ้าไฟล์เปิดอยู่ใน Excel ให้ปิดก่อนแล้วลองใหม่'
                                f'\n({exc.strerror or exc})')
            return False
        self.settings.setValue('setting_folder', os.path.dirname(path))
        self.log(f'บันทึกรายงานผลการรัน {len(self.report.rows)} ข้อ ลงไฟล์ {path}', 'ok')
        return True

    def spin_icon(self):
        self.spin_step = (self.spin_step + 1) % 12
        self.activity_icon.setPixmap(status_glyph('busy', self.spin_step))

    def empty_page(self, title, detail):
        """The page shown in place of the item table while there is nothing to list."""
        empty = QWidget()
        box = QVBoxLayout(empty)
        box.addStretch()
        icon = QLabel(alignment=Qt.AlignmentFlag.AlignCenter)
        icon.setPixmap(logo_pixmap(56))
        box.addWidget(icon)
        box.addSpacing(8)
        self.empty_title = QLabel(objectName='EmptyTitle', alignment=Qt.AlignmentFlag.AlignCenter)
        box.addWidget(self.empty_title)
        self.empty_detail = QLabel(objectName='Muted', alignment=Qt.AlignmentFlag.AlignCenter,
                                   wordWrap=True)
        box.addWidget(self.empty_detail)
        box.addStretch()
        self.show_empty(title, detail)
        return empty

    def show_empty(self, title, detail):
        self.empty_title.setText(title)
        self.empty_detail.setText(detail)
        if hasattr(self, 'stack'):
            self.stack.setCurrentIndex(0)

    def connected_text(self):
        return f'เชื่อมต่อแล้ว · {self.project_name}'

    def timing(self):
        return TIMINGS[self.speed]

    def set_speed(self, button):
        self.speed = button.property('speed')
        self.settings.setValue('speed', self.speed)
        self.update_mode_hint()

    def set_view(self, button):
        self.view = button.property('view')
        self.update_mode_hint()

    def update_mode_hint(self):
        for group in (getattr(self, 'speed_group', None), getattr(self, 'view_group', None)):
            for button in group.buttons() if group else ():
                button.property('action').setChecked(button.isChecked())
        if hasattr(self, 'status_mode'):
            self.status_mode.setText(
                f'{"BG: ซ่อน Lychee ระหว่างรัน" if self.view == "bg" else "Preview: แสดง Lychee"} · '
                f'{"เร็ว" if self.speed == "fast" else "มาตรฐาน"}')

    def tick(self):
        if self.elapsed.isValid():
            seconds = self.elapsed.elapsed() // 1000
            self.elapsed_label.setText(f'เวลา {seconds // 60:02d}:{seconds % 60:02d}')

    def log_text(self):
        """The whole log as text, with what the last problem left behind."""
        text = self.log_view.toPlainText()
        return f'{text}\n\n{TRACE_HEAD}\n{self.trace.rstrip()}' if self.trace.strip() else text

    def copy_log(self):
        QGuiApplication.clipboard().setText(self.log_text())
        self.statusBar().showMessage('คัดลอกบันทึกการทำงานแล้ว', 3000)

    def clear_log(self):
        self.log_view.clear()
        self.log_count.setText('')
        self.trace = ''

    def show_about(self):
        QMessageBox.about(
            self, f'เกี่ยวกับ {APP_NAME}',
            f'<b>{APP_NAME}</b> เวอร์ชัน {VERSION}<br>'
            'สร้าง Box และตั้ง Mean (T2B) และแตก Code ข้อ Numeric ใน Lyche-Epoch อัตโนมัติ '
            'รันทีละงานหรือเพิ่มเข้าคิวแล้วรันรวมกันก็ได้<br><br>'
            'กดปุ่มของ Lychee ผ่าน UI Automation · เลือกได้ว่าจะแสดง Lychee (Preview) '
            'หรือทำงานเบื้องหลัง (BG)')

    def start(self, task, stage, detail=''):
        self.task = task
        self.run_detail, self.run_warnings = detail, 0
        self.run_started, self.run_notes = datetime.now(), []
        task.message.connect(self.task_log)
        task.progress.connect(self.show_progress)
        # Before the screen's own slots: those may open a message box, and the user is to
        # hear of the end of the job before the box waits for an answer.
        task.completed.connect(self.job_done)
        task.failed.connect(self.job_failed)
        task.cancelled.connect(self.job_stopped)
        self.wire(task)
        task.failed.connect(self.show_error)
        task.cancelled.connect(self.show_cancelled)
        task.finished.connect(self.idle)
        self.set_busy(True)
        self.last_stage = ''
        self.set_activity('busy', stage, detail)
        self.bar.setRange(0, 0)
        self.percent_label.setText('')
        self.elapsed.start()
        self.tick()
        self.clock.start()
        task.start()

    def set_busy(self, busy):
        controls = (self.connect_button, self.connect_action, self.home_button, self.home_action,
                    self.queue_open, self.queue_open_action, *self.work_controls(),
                    *self.speed_group.buttons(), *self.view_group.buttons(),
                    self.speed_menu, self.view_menu)
        for control in controls:
            if control is not None:
                control.setEnabled(not busy)
        if busy:
            self.run_button.setEnabled(False)
            self.run_action.setEnabled(False)
            self.set_can_queue(False)
        self.stop_button.setEnabled(busy)
        self.stop_action.setEnabled(busy)
        self.stop_button.setText('หยุด')
        self.show_report_controls()

    def idle(self):
        self.task.deleteLater()
        self.task = None
        self.clock.stop()
        self.tick()
        if self.bar.maximum() == 0:
            self.bar.setRange(0, 100)
            self.bar.setValue(0)
        if self.spin.isActive():  # connect / code reading finished: ready to work
            self.show_ready()
        self.set_busy(False)
        self.update_selection()

    def show_size(self):
        for key, action in self.size_actions.items():
            action.setChecked(key == current_size())

    def choose_size(self, key):
        """Every window takes the size at once, and it is kept for the next start."""
        self.settings.setValue('ui_size', set_size(key))
        QApplication.instance().setStyleSheet(style())
        for window in QApplication.topLevelWidgets():
            if hasattr(window, 'rescale'):
                window.rescale()

    def rescale(self):
        """The size changed: what the style sheet does not reach follows it."""
        table = getattr(self, 'table', None)
        if table is not None:
            table.verticalHeader().setDefaultSectionSize(space(self.ROW_HEIGHT))
        self.log_view.scheduleDelayedItemsLayout()  # its rows are as tall as their text
        self.fit_toolbar()

    def job_done(self, *_):
        self.notify('done')

    def job_failed(self, *_):
        self.notify('error')

    def job_stopped(self, *_):
        self.notify('stopped')

    def sound_on(self):
        return self.settings.value('alert_sound', True, type=bool)

    def notify(self, kind):
        """A job ended: a run finished ('done'), a job met a problem ('error') or the user
        stopped it ('stopped'). A run takes minutes and Lychee is in front for most of it,
        so the taskbar button blinks until this window is looked at (nothing happens when
        it is in front already), and a finished run and a problem make the sound Windows
        has for them, unless the sounds are turned off in the menu."""
        QApplication.alert(self, 0)
        if kind in SOUNDS and self.sound_on():
            try:
                winsound.MessageBeep(SOUNDS[kind])
            except RuntimeError:
                pass  # no sound device: the taskbar button still blinks

    def setting_folder(self):
        """Where the file dialogs of a Setting file start: the folder used last, else Documents."""
        folder = self.settings.value('setting_folder', '') or ''
        if os.path.isdir(folder):
            return folder
        return QStandardPaths.writableLocation(QStandardPaths.StandardLocation.DocumentsLocation)

    def request_stop(self):
        if self.task is not None and not self.task.stop.is_set():
            self.task.stop.set()
            self.stop_button.setEnabled(False)
            self.stop_action.setEnabled(False)
            self.stop_button.setText('กำลังหยุด…')
            self.log('ส่งคำสั่งหยุดแล้ว โปรแกรมจะหยุดก่อนคำสั่งถัดไป', 'warn')

    def show_progress(self, percent, text):
        # Update Data gives no sign of life for a minute or more: the bar moves by itself
        # meanwhile and the banner says that this is Lychee working, not a hang.
        waiting = text == UPDATE_WAIT
        self.bar.setRange(0, 0 if waiting else 100)
        if not waiting:
            self.bar.setValue(percent)
        self.stage.setText(text)
        detail = UPDATE_NOTE if waiting else self.run_detail
        self.activity_detail.setText(detail)
        self.activity_detail.setVisible(bool(detail))
        self.percent_label.setText('' if waiting else f'{percent}%')
        if text != self.last_stage:  # every new stage also goes to the log
            self.last_stage = text
            self.log(text, 'step')

    def show_error(self, message, details):
        self.trace = details or ''
        self.log(f'หยุด · {message}', 'error')
        if self.trace.strip():
            self.log(TRACE_NOTE, 'muted')
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.set_activity('error', 'หยุดเพราะพบปัญหา', message)
        if not self.project:
            self.set_state('error', 'เชื่อมต่อไม่สำเร็จ')
            self.show_empty('เชื่อมต่อ Lychee ไม่สำเร็จ', message)
        else:
            self.set_state('error', 'หยุดกลางทาง · ตรวจหน้าจอ Lychee')
        problem_box(self, message, self.copy_log).exec()

    def show_cancelled(self, message):
        self.log(f'{message} · ตรวจหน้าต่าง Lychee ที่อาจเปิดค้างก่อนเริ่มใหม่', 'warn')
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.set_activity('idle', 'หยุดตามคำสั่งแล้ว', 'ตรวจหน้าต่าง Lychee ที่อาจเปิดค้างก่อนเริ่มรอบใหม่')
        if self.project:
            self.set_state('ok', self.connected_text())
        else:
            self.set_state('idle', 'ยังไม่ได้เชื่อมต่อ')
            self.show_empty('หยุดการเชื่อมต่อแล้ว', 'กด “เชื่อมต่อ Lychee” เมื่อพร้อม')
        QMessageBox.information(
            self, 'หยุดแล้ว',
            'โปรแกรมหยุดตามคำสั่งแล้ว\nหากมีหน้าต่าง Lychee เปิดค้าง ให้ตรวจและปิดก่อนเริ่มรอบใหม่')

    def restore_layout(self):
        geometry = self.settings.value('geometry')
        if geometry is not None:
            self.restoreGeometry(geometry)
        state = self.settings.value('layout6/split')
        if state is not None:
            self.splitter.restoreState(state)

    def reset_layout(self):
        width = self.splitter.width()
        self.splitter.setSizes([width * 2 // 3, width // 3])

    def closeEvent(self, event: QCloseEvent):
        if self.task is not None:
            QMessageBox.information(
                self, APP_NAME, 'โปรแกรมกำลังทำงานกับ Lychee\nกด “หยุด” หรือ Esc แล้วรอให้หยุดก่อนปิดโปรแกรม')
            event.ignore()
            return
        if not confirm_leaving_queue(self, self.queue):
            event.ignore()
            return
        self.leave()
        event.accept()

    def leave(self):
        """Another screen takes over (this one is hidden), or the program closes."""
        self.settings.setValue('geometry', self.saveGeometry())
        self.settings.setValue('layout6/split', self.splitter.saveState())

    def entered(self):
        """The screen is on show again."""

    def go_home(self):
        if self.task is None and self.home is not None:
            self.home()

    # ----- the queue ----------------------------------------------------

    def set_can_queue(self, possible):
        for control in (self.queue_button, self.queue_action):
            if control is not None:
                control.setEnabled(bool(possible))

    def press_run(self):
        """The Run button and Ctrl+R. A press of Run is often meant for the queue, and Run
        starts on Lychee at once: on a screen whose items can be queued it asks which, every
        time, before anything is done in Lychee. The queue screen runs without a question."""
        choice = 'run'
        if (self.task is None and self.queue is not None and self.queue_button is not None
                and self.queue_button.isEnabled()):
            choice = self.ask_run_or_queue(len(self.queue.waiting()))
        if choice == 'run':
            self.start_run()
        elif choice == 'queue':
            self.enqueue()

    def ask_run_or_queue(self, waiting):
        """'queue', 'run' or '' (neither). Adding to the queue is the answer of the Enter key."""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle('รันเดี๋ยวนี้ หรือเพิ่มเข้าคิว')
        box.setText(  # one text with its own line breaks: the box is as wide as its lines
            (f'คิวมีงานรอรันอยู่ {waiting} ข้อ · ' if waiting else '')
            + 'ข้อที่เลือกไว้ตอนนี้ จะเพิ่มเข้าคิว หรือรันเดี๋ยวนี้\n\n'
            f'{QUEUE_ADD_TEXT} = เก็บไว้รันรวมกันที่หน้าคิว ยังไม่มีอะไรเกิดขึ้นใน Lychee\n'
            'รันเดี๋ยวนี้ = ทำเฉพาะข้อที่เลือกทันที แล้ว Update Data เลย'
            + (' (งานในคิวยังอยู่)' if waiting else ''))
        add = box.addButton(QUEUE_ADD_TEXT, QMessageBox.ButtonRole.AcceptRole)
        now = box.addButton('รันเดี๋ยวนี้', QMessageBox.ButtonRole.DestructiveRole)
        box.addButton('ยกเลิก', QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(add)
        box.exec()
        return 'queue' if box.clickedButton() is add else 'run' if box.clickedButton() is now else ''

    def open_queue(self):
        if self.task is None and self.go is not None:
            self.go('queue')

    def enqueue(self):
        """Put the chosen items in the queue instead of running them now."""
        if self.queue is None or self.task is not None or not self.project:
            return
        rows = self.queue_rows()
        if not rows:
            return
        if self.queue.other_project(self.project):
            answer = QMessageBox.question(
                self, 'คิวเป็นของโปรเจกต์อื่น',
                f'คิวมีงานของโปรเจกต์ {self.queue.project_name} อยู่ {len(self.queue)} ข้อ\n\n'
                f'ล้างคิวเดิม แล้วเพิ่มข้อของ {self.project_name} แทนหรือไม่')
            if answer != QMessageBox.StandardButton.Yes:
                return
            self.queue.clear()
        added, replaced = self.queue.add(self.QUEUE_KIND, self.project, self.project_name, rows)
        self.queued()
        waiting = len(self.queue.waiting())
        text = (f'เพิ่มเข้าคิว {added} ข้อ' + (f' · แก้ข้อที่อยู่ในคิวแล้ว {replaced} ข้อ' if replaced else '')
                + f' · คิวรอรัน {waiting} ข้อ')
        self.log(f'{text}: {", ".join(row[0] for row in rows)}', 'ok')
        self.set_activity('ok', text, f'ยังไม่มีอะไรเกิดขึ้นใน Lychee · เลือกข้อเพิ่มได้อีก หรือกด '
                                      f'“{QUEUE_OPEN_TEXT}” (F6) เพื่อรันทั้งหมด')
        self.statusBar().showMessage(f'{text} · กด “{QUEUE_OPEN_TEXT}” (F6) เพื่อรันทั้งหมด', 8000)

    def queue_changed(self):
        if self.queue_open is not None:
            waiting = len(self.queue.waiting())
            # Short, and no count on the button beside it: the bar must fit a 1366 px screen.
            self.queue_open.setText(f'{QUEUE_OPEN_TEXT} · {waiting} ข้อ' if waiting
                                    else QUEUE_OPEN_TEXT)
            self.queue_open.setToolTip(
                (f'คิวมีงานรอรัน {waiting} ข้อ · ' if waiting else '')
                + f'{QUEUE_OPEN_TEXT}: ดูงานที่รอ รันทั้งหมด และดูสรุปผล (F6)')
        self.sync_queue()

    def sync_queue(self):
        """Show in the item list which items are in the queue, and what became of them."""
        model = getattr(self, 'model', None)
        if self.queue is None or not self.QUEUE_KIND or model is None:
            return
        for item_id in [key for key, status in model.status.items() if status[0] == 'queue']:
            del model.status[item_id]
            if item_id in self.queue_shadow:
                model.status[item_id] = self.queue_shadow.pop(item_id)
        self.queue_shadow.clear()
        fresh = {}
        if self.project and self.queue.project == self.project:
            for entry in self.queue.entries:
                if entry.kind != self.QUEUE_KIND:
                    continue
                if entry.state in ('wait', 'saved'):
                    if entry.item_id in model.status:
                        self.queue_shadow[entry.item_id] = model.status[entry.item_id]
                    fresh[entry.item_id] = ('queue', f'อยู่ในคิว · {STATE_TEXT[entry.state]}'
                                            + (f' · {entry.note}' if entry.note else ''))
                else:
                    fresh[entry.item_id] = (entry.state, entry.note)
        model.set_status(fresh)

    # ----- what a screen provides ---------------------------------------

    def queue_rows(self):
        """[(item id, choice, label)] of the chosen items for the queue; nothing when they
        are not ready (the screen says why)."""
        return []

    def queued(self):
        """The chosen items went into the queue: untick them."""

    def prepare(self):
        """Make the models and timers the screen needs, before the widgets are built."""

    def build_items_pane(self):
        """The left pane (a QFrame). It must set self.stack, built with empty_page()."""
        raise NotImplementedError

    def extra_actions(self):
        """More actions for the การทำงาน menu, after Connect / Run / Stop."""
        return ()

    def file_actions(self):
        """The screen's own actions for the ไฟล์ menu."""
        return ()

    def work_controls(self):
        """The screen's own controls that are switched off while a job runs."""
        return ()

    def wire(self, task):
        """Connect the job's result signals (found, scanned, completed …) to the screen."""

    def update_selection(self):
        """Refresh the run button and what depends on the chosen items."""

    def update_counts(self):
        pass

    def show_ready(self):
        """The banner after connecting or reading: ready to work."""

    def scan(self):
        raise NotImplementedError

    def start_run(self):
        raise NotImplementedError

# ====== MODULE: numeric_view ======
"""Screen 2, แตก Code ข้อ Numeric: a Type per item, then one Code per answered value."""
import json
import os
import re

from PyQt6.QtCore import QAbstractTableModel, QModelIndex, Qt, pyqtSignal
from PyQt6.QtGui import QAction, QColor, QFont, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QAbstractItemView, QFileDialog, QFrame, QHBoxLayout, QHeaderView, QLabel, QMenu, QMessageBox,
    QPushButton, QStackedWidget, QTableView, QVBoxLayout,
)

from rules import CODED_LIMIT, CODED_SUFFIX, Answers, unit_text
from setting_file import SettingError, read_settings, write_settings
from ui_kit import BadgeDelegate, space
from work_queue import NUMERIC
from workbench import BG_NOTE, PRESS_OK, VIEW_NOTES, HintBlock, Job, Workbench, pane

COL_CHECK, COL_ID, COL_KIND, COL_LABEL, COL_UNIT, COL_VALUES, COL_STATUS = range(7)
HEADERS = ('', 'Item ID', 'ประเภท', 'ชื่อข้อ', 'Type (พิมพ์ที่นี่)', 'ค่าที่ตอบ', 'ผลล่าสุด')
CHECKED = Qt.CheckState.Checked
UNCHECKED = Qt.CheckState.Unchecked
UNITS = ('ปี', 'บาท', 'คน', 'ครั้ง')  # offered in the right-click menu; any text can be typed
UNIT_PROJECTS = 30  # the Types are remembered for this many recent projects
UNIT_HINT = 'คลิกเพื่อใส่ Type'
NOT_READ = 'อ่านไม่ได้'
MUTED = QColor('#8b97ab')
STATUS_TEXT = {'ok': 'สำเร็จ', 'skip': 'ข้าม', 'done': f'มี {CODED_SUFFIX} แล้ว',
               'wait': 'ยังไม่รองรับ', 'queue': 'อยู่ในคิว'}
TOOLTIP_VALUES = 40


class NumericModel(QAbstractTableModel):
    checksChanged = pyqtSignal()
    unitsChanged = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.items = []
        self.checked = []  # the user's ticks, one per item
        self.units = {}    # item id -> Type, for the items that have one
        self.answers = {}  # item id -> rules.Answers, or the reason they could not be read
        self.status = {}   # item id -> (kind, text)
        self._bold = None

    def set_items(self, items, units=None):
        """`units`: {item id: Type} remembered for the project."""
        self.beginResetModel()
        self.items = list(items)
        self.checked = [False] * len(self.items)
        known = {item.id for item in self.items}
        self.units = {item_id: unit_text(unit) for item_id, unit in (units or {}).items()
                      if item_id in known and unit_text(unit)}
        self.answers = {}
        self.status = {}
        self.endResetModel()
        self.unitsChanged.emit()
        self.checksChanged.emit()

    def usable(self, row):
        """Can this item be coded now? Its xx_C does not exist yet."""
        item = self.items[row]
        return self.status.get(item.id, ('',))[0] != 'done'

    def readable_ids(self):
        return [item.id for item in self.items]

    def chosen(self):
        """The ids of the ticked items, in list order: the ones a run codes."""
        return [item.id for row, item in enumerate(self.items)
                if self.checked[row] and self.usable(row)]

    def plans(self):
        """[(item id, Type)] of the ticked items; the Type is '' while none is typed."""
        return [(item_id, self.units.get(item_id, '')) for item_id in self.chosen()]

    def set_checked(self, rows, checked):
        rows = [row for row in rows if self.checked[row] != checked
                and (self.usable(row) or not checked)]
        if not rows:
            return
        for row in rows:
            self.checked[row] = checked
        self.dataChanged.emit(self.index(min(rows), COL_CHECK), self.index(max(rows), COL_CHECK),
                              [Qt.ItemDataRole.CheckStateRole])
        self.checksChanged.emit()

    def toggle(self, row):
        self.set_checked([row], not self.checked[row])

    def set_unit(self, rows, text):
        text = unit_text(text)
        rows = [row for row in rows if self.usable(row)
                and self.units.get(self.items[row].id, '') != text]
        if not rows:
            return
        for row in rows:
            if text:
                self.units[self.items[row].id] = text
            else:
                self.units.pop(self.items[row].id, None)
        self.dataChanged.emit(self.index(min(rows), COL_UNIT), self.index(max(rows), COL_VALUES))
        self.unitsChanged.emit()

    def settings(self):
        """[(item id, label, ticked, Type)] of every item: what a Setting file keeps."""
        return [(item.id, item.label, self.checked[row], self.units.get(item.id, ''))
                for row, item in enumerate(self.items)]

    def restore(self, settings):
        """Apply [(item id, ticked, Type)] of a Setting file. Only the items it names are
        touched: each gets the tick of the file, and its Type when the file has one (a
        blank Type leaves the Type that is here). -> (ids ticked, ids given a Type, ids
        that are not in the list, ids that cannot be chosen: xx_C exists)."""
        rows = {item.id.casefold(): row for row, item in enumerate(self.items)}
        ticked, typed, missing, blocked = [], [], [], []
        on, off, by_unit = [], [], {}
        for item_id, tick, unit in settings:
            row, unit = rows.get(item_id.casefold()), unit_text(unit)
            if row is None:
                missing.append(item_id)
                continue
            name = self.items[row].id
            if not self.usable(row):
                if tick or unit:
                    blocked.append(name)
                continue
            if unit:
                by_unit.setdefault(unit, []).append(row)
                typed.append(name)
            (on if tick else off).append(row)
            if tick:
                ticked.append(name)
        for unit, unit_rows in by_unit.items():
            self.set_unit(unit_rows, unit)
        self.set_checked(off, False)
        self.set_checked(on, True)
        return ticked, typed, missing, blocked

    def set_answers(self, results):
        known = {item.id for item in self.items}
        self.answers.update({k: v for k, v in results.items() if k in known})
        self._changed(COL_VALUES)

    def set_status(self, results):
        self.status.update(results)
        for row in range(len(self.items)):  # an item whose xx_C exists cannot be chosen
            self.checked[row] = self.checked[row] and self.usable(row)
        if self.items:
            self.dataChanged.emit(self.index(0, COL_CHECK), self.index(len(self.items) - 1, COL_STATUS))
        self.checksChanged.emit()

    def _changed(self, column):
        if self.items:
            self.dataChanged.emit(self.index(0, column), self.index(len(self.items) - 1, column))

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.items)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(HEADERS)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal:
            if role == Qt.ItemDataRole.DisplayRole:
                return HEADERS[section]
            if role == Qt.ItemDataRole.ToolTipRole and section == COL_UNIT:
                return 'หน่วยของข้อ เช่น ปี, บาท, คน · ชื่อ Code จะเป็น “25 ปี”'
        return None

    def values_text(self, item_id):
        found = self.answers.get(item_id)
        if found is None:
            return ''
        if isinstance(found, str):
            return NOT_READ
        if not found.values:
            return 'ไม่มีคำตอบ'
        return f'{len(found.values)} ค่า · {found.span}'

    def values_tip(self, item_id):
        found = self.answers.get(item_id)
        if isinstance(found, str):
            return f'{NOT_READ}: {found}'
        if not isinstance(found, Answers):
            return 'กด “อ่านค่าที่ตอบ” เพื่อดูว่ามีค่าอะไรบ้าง (ตอนรัน โปรแกรมอ่านใหม่ให้เองเสมอ)'
        unit = self.units.get(item_id, '')
        lines = [(f'{item_id} · Loop {found.subs} ข้อย่อย นับรวมกัน · ตอบ {found.answered} ครั้ง'
                  if found.subs else f'{item_id} · ตอบ {found.answered} คน')
                 + f' · {len(found.values)} ค่า' + (f' · ไม่ตอบ {found.blank} คน' if found.blank else '')]
        if len(found.values) > CODED_LIMIT:
            lines.append(f'เกิน {CODED_LIMIT} ค่า: โปรแกรมจะไม่แตก Code ข้อนี้')
        shown = list(zip(found.values, found.counts))[:TOOLTIP_VALUES]
        per = 'ครั้ง' if found.subs else 'คน'
        lines += [f'{" ".join(filter(None, (value, unit)))} · {count} {per}' for value, count in shown]
        if len(found.values) > TOOLTIP_VALUES:
            lines.append(f'… และอีก {len(found.values) - TOOLTIP_VALUES} ค่า')
        return '\n'.join(lines)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row, col = index.row(), index.column()
        item = self.items[row]
        status = self.status.get(item.id)
        unit = self.units.get(item.id, '')
        if role == Qt.ItemDataRole.DisplayRole:
            if col == COL_ID:
                return item.id
            if col == COL_KIND:
                return item.kind_label
            if col == COL_LABEL:  # the Item ID column already shows the id the label starts with
                head, _, rest = item.label.partition(' ')
                return rest if head.casefold() == item.id.casefold() and rest else item.label
            if col == COL_UNIT:
                return unit or (UNIT_HINT if self.usable(row) else '–')
            if col == COL_VALUES:
                return self.values_text(item.id)
            if col == COL_STATUS and status:
                return STATUS_TEXT.get(status[0], status[0])
        elif role == Qt.ItemDataRole.CheckStateRole and col == COL_CHECK:
            if self.usable(row):
                return CHECKED if self.checked[row] else UNCHECKED
        elif role == Qt.ItemDataRole.EditRole and col == COL_UNIT:
            return unit
        elif role == Qt.ItemDataRole.ToolTipRole:
            if col in (COL_ID, COL_LABEL):
                return f'{item.id} · {item.label}' if item.label else item.id
            if col == COL_UNIT:
                if not self.usable(row):
                    return status[1] if status else ''
                return (f'ชื่อ Code จะเป็น “25 {unit}” · ข้อใหม่ชื่อ {item.coded}' if unit else
                        'พิมพ์ Type เช่น ปี, บาท, คน (คลิกขวาเพื่อเลือก) · ต้องใส่ให้ข้อที่ติ๊กเลือกก่อนรัน')
            if col == COL_VALUES:
                return self.values_tip(item.id)
            if col == COL_STATUS and status:
                return status[1]
        elif role == Qt.ItemDataRole.ForegroundRole:
            if (col == COL_UNIT and not unit) or (
                    col == COL_VALUES and not isinstance(self.answers.get(item.id), Answers)):
                return MUTED
        elif role == Qt.ItemDataRole.UserRole:
            if col == COL_KIND:
                return item.kind_label
            if col == COL_STATUS and status:
                return status[0]
        elif role == Qt.ItemDataRole.FontRole and col in (COL_ID, COL_UNIT):
            if col == COL_UNIT and not unit:
                return None
            if self._bold is None:
                self._bold = QFont()
                self._bold.setBold(True)
            return self._bold
        return None

    def flags(self, index):
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.column() == COL_UNIT and self.usable(index.row()):
            flags |= Qt.ItemFlag.ItemIsEditable
        if index.column() == COL_CHECK and self.usable(index.row()):
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if role == Qt.ItemDataRole.CheckStateRole and index.column() == COL_CHECK:
            self.set_checked([index.row()], value in (CHECKED, CHECKED.value))
            return True
        if role == Qt.ItemDataRole.EditRole and index.column() == COL_UNIT:
            self.set_unit([index.row()], value)
            return True
        return False


def result_summary(skipped, limit=8):
    """The message of a run that made nothing: why each item was skipped."""
    text = 'ไม่มีข้อที่สร้างได้'
    if skipped:
        lines = [f'• {item_id}: {reason}' for item_id, reason in skipped[:limit]]
        if len(skipped) > limit:
            lines.append(f'• และอีก {len(skipped) - limit} ข้อ ดูในคอลัมน์ “ผลล่าสุด”')
        text += f'\n\nข้าม {len(skipped)} ข้อ\n' + '\n'.join(lines)
        if any('มีอยู่แล้ว' in reason for _, reason in skipped):
            text += (f'\n\nข้อที่มี {CODED_SUFFIX} อยู่แล้วคือข้อที่สร้างเสร็จจากรอบก่อน '
                     f'ถ้าต้องการสร้างใหม่ ให้ลบข้อ {CODED_SUFFIX} เดิมใน Lychee แล้วกดเชื่อมต่ออีกครั้ง')
    return text


class NumericStudio(Workbench):
    SUBTITLE = 'แตก Code ข้อ Numeric'
    RUN_TEXT = f'สร้างข้อ {CODED_SUFFIX}'
    RUN_TIP = (f'รันเดี๋ยวนี้: อ่านค่าที่ตอบของข้อที่ติ๊กเลือก แล้วสร้างข้อ xx{CODED_SUFFIX} ใน '
               'Data Processing ทันที (Ctrl+R) · ถ้าจะรวมหลายงานไว้รันทีเดียว กด “เพิ่มเข้าคิว” แทน')
    QUEUE_KIND = NUMERIC

    def prepare(self):
        self.model = NumericModel(self)

    def build_ui(self):
        super().build_ui()
        self.model.unitsChanged.connect(self.units_changed)
        self.model.checksChanged.connect(self.update_selection)

    def extra_actions(self):
        self.read_action = QAction('อ่านค่าที่ตอบของข้อที่เลือก', self, triggered=self.read_answers)
        return (self.read_action,)

    def file_actions(self):
        self.save_setting_action = QAction('บันทึก Setting เป็น Excel…', self,
                                           shortcut=QKeySequence('Ctrl+S'), triggered=self.save_setting)
        self.load_setting_action = QAction('โหลด Setting จาก Excel…', self,
                                           shortcut=QKeySequence('Ctrl+O'), triggered=self.load_setting)
        return (self.save_setting_action, self.load_setting_action)

    def work_controls(self):
        return (self.read_button, self.read_action, self.table, self.select_all,
                self.clear_selection, *self.setting_controls())

    def setting_controls(self):
        return (self.save_setting_button, self.save_setting_action,
                self.load_setting_button, self.load_setting_action)

    def wire(self, task):
        task.found.connect(self.load_items)
        task.scanned.connect(self.mark_built)
        task.answered.connect(self.show_answers)
        task.completed.connect(self.show_result)

    # ----- layout -------------------------------------------------------

    def build_items_pane(self):
        self.count_label = QLabel(objectName='PaneInfo')
        frame, head, body = pane('รายการข้อ Numeric', self.count_label)
        self.read_button = QPushButton('อ่านค่าที่ตอบ', objectName='Link')
        self.read_button.setToolTip('อ่านจาก Raw Data ว่าข้อที่ติ๊กเลือกมีคนตอบค่าอะไรบ้าง (อ่านอย่างเดียว '
                                    'ไม่แก้อะไรใน Lychee) · ตอนรัน โปรแกรมอ่านใหม่ให้เองเสมอ')
        self.read_button.clicked.connect(self.read_answers)
        head.addWidget(self.read_button)
        self.save_setting_button = QPushButton('บันทึก Setting', objectName='Link')
        self.save_setting_button.setToolTip('บันทึกข้อที่ติ๊กและ Type ของทุกข้อเป็นไฟล์ Excel (Ctrl+S) '
                                            '· เปิดแก้ใน Excel ได้ แล้วโหลดกลับมาใช้')
        self.save_setting_button.clicked.connect(self.save_setting)
        head.addWidget(self.save_setting_button)
        self.load_setting_button = QPushButton('โหลด Setting', objectName='Link')
        self.load_setting_button.setToolTip('โหลดไฟล์ Excel ที่บันทึกไว้ (Ctrl+O): ติ๊กข้อและใส่ Type '
                                            'ตามไฟล์ พร้อมรันต่อ · ต้องเชื่อมต่อ Lychee ก่อน')
        self.load_setting_button.clicked.connect(self.load_setting)
        head.addWidget(self.load_setting_button)

        v = QVBoxLayout(body)
        v.setContentsMargins(12, 10, 12, 10)
        v.setSpacing(8)
        choose = QHBoxLayout()
        choose.setSpacing(6)
        choose.addWidget(QLabel('ติ๊กช่องหน้าข้อเพื่อเลือกข้อที่จะแตก Code', objectName='SectionLabel'))
        choose.addStretch()
        self.selected_info = QLabel(objectName='SelectedInfo')
        choose.addWidget(self.selected_info)
        choose.addSpacing(4)
        self.select_all = QPushButton('เลือกทั้งหมด')
        self.select_all.clicked.connect(lambda: self.mark_all(True))
        choose.addWidget(self.select_all)
        self.clear_selection = QPushButton('ล้างที่เลือก')
        self.clear_selection.clicked.connect(lambda: self.mark_all(False))
        choose.addWidget(self.clear_selection)
        v.addLayout(choose)
        self.stack = QStackedWidget()
        self.stack.addWidget(self.empty_page(
            'ยังไม่ได้อ่านรายการข้อ',
            'เปิดโปรเจกต์ใน Lyche-Epoch (ภาษาอังกฤษ แท็บ Edit) แล้วกด “เชื่อมต่อ Lychee” '
            '· หน้านี้แสดงเฉพาะข้อ Numeric (ไม่รวมข้อ KEY)'))

        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(space(self.ROW_HEIGHT))
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setWordWrap(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked
                                   | QAbstractItemView.EditTrigger.EditKeyPressed
                                   | QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        header = self.table.horizontalHeader()
        header.setHighlightSections(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        for col, size in ((COL_CHECK, 36), (COL_ID, 92), (COL_KIND, 108), (COL_UNIT, 140),
                          (COL_VALUES, 132), (COL_STATUS, 100)):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Fixed)
            header.resizeSection(col, size)
        header.setSectionResizeMode(COL_LABEL, QHeaderView.ResizeMode.Stretch)
        header.setMinimumSectionSize(36)
        badges = BadgeDelegate(self.table)
        for col in (COL_KIND, COL_STATUS):
            self.table.setItemDelegateForColumn(col, badges)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.unit_menu)
        self.table.clicked.connect(self.unit_clicked)  # one click on a Type cell edits it
        space_bar = QShortcut(QKeySequence(Qt.Key.Key_Space), self.table,
                             activated=self.toggle_current)
        space_bar.setContext(Qt.ShortcutContext.WidgetShortcut)
        self.stack.addWidget(self.table)
        table_frame = QFrame(objectName='Pane')  # thin border around the grid
        inner = QVBoxLayout(table_frame)
        inner.setContentsMargins(1, 1, 1, 1)
        inner.addWidget(self.stack)
        v.addWidget(table_frame, 1)
        v.addWidget(HintBlock(
            '<b>ติ๊กเลือกข้อ แล้วพิมพ์ Type</b> ในคอลัมน์ Type เช่น ปี, บาท, คน '
            '(คลิกขวาเพื่อเลือกจากรายการ) · โปรแกรมทำเฉพาะข้อที่ติ๊ก',
            f'โปรแกรมอ่านค่าที่มีคนตอบจาก Raw Data แล้วสร้างข้อใหม่ชื่อ xx{CODED_SUFFIX} '
            'ใน Data Processing › Categorize: หนึ่ง Code ต่อหนึ่งค่าที่ตอบ ชื่อ Code เช่น '
            '“25 ปี” (เงื่อนไข S1=25) · Set Statistics = Yes · จบด้วย Update Data '
            '· รหัสของ Code เรียง 1, 2, 3 … ตามที่ Lychee กำหนดให้'))
        return frame

    # ----- items --------------------------------------------------------

    def update_counts(self):
        total = self.model.rowCount()
        if not total:
            self.count_label.setText('ยังไม่มีข้อมูล')
            return
        typed = len(self.model.units)
        self.count_label.setText(f'ทั้งหมด {total} ข้อ' + (f' · ใส่ Type แล้ว {typed} ข้อ' if typed else ''))

    def update_selection(self):
        plans = self.model.plans()
        idle = self.task is None
        self.selected_info.setText(f'เลือกแล้ว {len(plans)} ข้อ')
        self.selected_info.setVisible(bool(plans))
        self.selected_info.setToolTip(', '.join(
            f'{item_id} ({unit})' if unit else f'{item_id} (ยังไม่ใส่ Type)'
            for item_id, unit in plans))
        self.run_button.setText(f'{self.RUN_TEXT} · {len(plans)} ข้อ' if plans else self.RUN_TEXT)
        can_run = bool(plans and self.project and idle)
        for control in (self.run_button, self.run_action, self.read_button, self.read_action):
            control.setEnabled(can_run)  # both work on the ticked items
        self.set_can_queue(can_run)
        can_choose = bool(self.model.readable_ids()) and idle
        self.select_all.setEnabled(can_choose)
        self.clear_selection.setEnabled(can_choose and bool(plans))
        for control in self.setting_controls():
            control.setEnabled(can_choose)
        self.update_counts()

    def toggle_current(self):
        index = self.table.currentIndex()
        if index.isValid():
            self.model.toggle(index.row())

    def mark_all(self, checked):
        self.model.set_checked(range(self.model.rowCount()), checked)

    def unit_clicked(self, index):
        if index.column() == COL_UNIT and self.model.flags(index) & Qt.ItemFlag.ItemIsEditable:
            self.table.edit(index)

    def unit_menu(self, point):
        """Right-click on a row: pick a common Type, or clear it."""
        index = self.table.indexAt(point)
        if not index.isValid() or not self.model.usable(index.row()):
            return
        item = self.model.items[index.row()]
        menu = QMenu(self.table)
        title = menu.addAction(f'Type ของ {item.id}')
        title.setEnabled(False)
        for unit in UNITS:
            action = menu.addAction(unit)
            action.setData(unit)
            action.setCheckable(True)
            action.setChecked(self.model.units.get(item.id) == unit)
        menu.addSeparator()
        typed = menu.addAction('พิมพ์เอง…')
        clear = menu.addAction('ล้าง Type (ไม่ทำข้อนี้)')
        clear.setEnabled(item.id in self.model.units)
        chosen = menu.exec(self.table.viewport().mapToGlobal(point))
        if chosen is typed:
            self.table.edit(self.model.index(index.row(), COL_UNIT))
        elif chosen is clear:
            self.model.set_unit([index.row()], '')
        elif chosen is not None and chosen.data():
            self.model.set_unit([index.row()], chosen.data())

    def saved_units(self):
        """{project: {item id: Type}} remembered from earlier sessions."""
        try:
            saved = json.loads(self.settings.value('numeric_units', '{}') or '{}')
        except (TypeError, ValueError):
            return {}
        return {project: units for project, units in saved.items()
                if isinstance(units, dict)} if isinstance(saved, dict) else {}

    def units_changed(self):
        self.update_selection()
        if not self.project:
            return
        saved = self.saved_units()
        saved.pop(self.project, None)  # re-inserted last: the most recent project
        if self.model.units:
            saved[self.project] = dict(self.model.units)
        for old in list(saved)[:-UNIT_PROJECTS]:
            del saved[old]
        self.settings.setValue('numeric_units', json.dumps(saved, ensure_ascii=False))

    # ----- the Setting file ----------------------------------------------

    def save_setting(self):
        """The ticks and Types of every item, as an Excel file the user names."""
        if self.task is not None or not self.model.items:
            return
        name = re.sub(r'[\\/:*?"<>|]+', ' ', f'Numeric Setting - {self.project_name}').strip()
        path, _ = QFileDialog.getSaveFileName(self, 'บันทึก Setting ของหน้า Numeric',
                                              os.path.join(self.setting_folder(), f'{name}.xlsx'),
                                              'Excel (*.xlsx)')
        if path:
            self.write_setting(path if path.lower().endswith('.xlsx') else f'{path}.xlsx')

    def write_setting(self, path):
        rows = self.model.settings()
        try:
            write_settings(path, rows, self.project_name)
        except OSError as exc:
            self.log(f'บันทึก Setting ไม่ได้ · {path} · {exc.strerror or exc}', 'warn')
            QMessageBox.warning(self, 'บันทึก Setting ไม่ได้',
                                f'เขียนไฟล์นี้ไม่ได้\n{path}\n\nถ้าไฟล์เปิดอยู่ใน Excel ให้ปิดก่อนแล้วลองใหม่'
                                f'\n({exc.strerror or exc})')
            return False
        self.settings.setValue('setting_folder', os.path.dirname(path))
        ticked = sum(1 for _, _, tick, _ in rows if tick)
        typed = sum(1 for *_, unit in rows if unit)
        self.log(f'บันทึก Setting {len(rows)} ข้อ (เลือก {ticked} ข้อ · ใส่ Type {typed} ข้อ) '
                 f'ลงไฟล์ {path}', 'ok')
        return True

    def load_setting(self):
        """Tick the items and fill in the Types as an Excel Setting file says."""
        if self.task is not None or not self.model.items:
            return
        path, _ = QFileDialog.getOpenFileName(self, 'โหลด Setting ของหน้า Numeric',
                                              self.setting_folder(), 'Excel (*.xlsx)')
        if path:
            self.read_setting(path)

    def read_setting(self, path):
        try:
            settings = read_settings(path)
        except SettingError as exc:
            self.log(f'โหลด Setting ไม่ได้ · {path} · {exc}', 'warn')
            QMessageBox.warning(self, 'โหลด Setting ไม่ได้', f'{exc}\n\n{path}')
            return False
        self.settings.setValue('setting_folder', os.path.dirname(path))
        ticked, typed, missing, blocked = self.model.restore(settings)
        self.log(f'โหลด Setting จาก {os.path.basename(path)} · เลือก {len(ticked)} ข้อ'
                 + (f': {", ".join(ticked)}' if ticked else '') + f' · ใส่ Type {len(typed)} ข้อ', 'ok')
        notes = []
        if missing:
            notes.append(f'ไม่พบในรายการข้อ Numeric ของโปรเจกต์นี้ {len(missing)} ข้อ: {", ".join(missing)}')
        if blocked:
            notes.append(f'เลือกไม่ได้ {len(blocked)} ข้อ (มีข้อ {CODED_SUFFIX} แล้ว): '
                         f'{", ".join(blocked)}')
        if not settings:
            notes.append('ไฟล์นี้ไม่มีแถวข้อมูลใต้หัวคอลัมน์')
        for note in notes:
            self.log(f'โหลด Setting · {note}', 'warn')
        if notes:
            QMessageBox.information(self, 'โหลด Setting',
                                    f'เลือก {len(ticked)} ข้อ · ใส่ Type {len(typed)} ข้อ\n\n'
                                    + '\n'.join(f'• {note}' for note in notes))
        if ticked:
            self.table.scrollTo(self.model.index(
                next(row for row, item in enumerate(self.model.items) if item.id == ticked[0]), COL_ID))
        return True

    # ----- jobs ---------------------------------------------------------

    def view_detail(self, hidden):
        return VIEW_NOTES[hidden]

    def scan(self):
        if self.task is not None:
            return
        self.project = ''
        self.project_name = ''
        self.model.set_items([])
        self.show_empty('กำลังอ่านรายการข้อ…',
                        'อ่านจาก Lychee เบื้องหลัง · หน้าต่าง Lychee จะถูกซ่อนไว้นอกจอชั่วคราว '
                        'แล้วคืนตำแหน่งเดิมเมื่ออ่านเสร็จ ใช้เวลาไม่กี่วินาที')
        self.set_state('busy', 'กำลังเชื่อมต่อ…')
        self.log('เริ่มเชื่อมต่อ Lychee', 'step')

        def work(lychee, job):
            _, _, built = lychee.numeric_scan(found=job.found.emit)
            job.scanned.emit(built)

        self.start(Job(self.timing(), work), 'กำลังอ่านรายการข้อ Numeric จาก Lychee (เบื้องหลัง)',
                   'Lychee ถูกซ่อนไว้นอกจอชั่วคราว อ่าน Item List ของ Item Definition '
                   f'· {BG_NOTE}')

    def load_items(self, project, items):
        self.project = project
        self.project_name = project.partition('<')[2].rstrip('>') or project
        self.model.set_items(items, self.saved_units().get(project, {}))
        loops = sum(1 for item in items if item.kind != 'NUMERIC')
        if items:
            self.stack.setCurrentIndex(1)
            self.log(f'พบข้อ Numeric {len(items)} ข้อ จาก {self.project_name} (ไม่รวมข้อ KEY): '
                     f'{", ".join(item.id for item in items)}', 'ok')
        else:
            self.show_empty('ไม่พบข้อ Numeric', 'โปรเจกต์นี้ไม่มีข้อประเภท Numeric หรือ Loop(Numeric) '
                            '(ไม่นับข้อ KEY)')
            self.log(f'ไม่พบข้อ Numeric ใน {self.project_name}', 'warn')
        if loops:
            self.log(f'เป็น Loop(Numeric) {loops} ข้อ · ค่าที่ตอบนับรวมทุกข้อย่อย และข้อ {CODED_SUFFIX} '
                     'ที่ได้เป็น Loop(SA) ที่มีข้อย่อยเท่าเดิม')

    def mark_built(self, built):
        self.model.set_status({item_id: ('done', f'{item_id}{CODED_SUFFIX} มีอยู่ในโปรเจกต์แล้ว · '
                                         f'ถ้าต้องการสร้างใหม่ ให้ลบข้อ {CODED_SUFFIX} เดิมใน Lychee ก่อน')
                               for item_id in built})
        self.set_state('ok', self.connected_text())
        if built:
            self.log(f'มีข้อ {CODED_SUFFIX} อยู่แล้ว {len(built)} ข้อ: {", ".join(built)} '
                     '· ข้อเหล่านี้จะถูกข้ามเมื่อรัน', 'muted')
        self.sync_queue()

    def read_answers(self):
        ids = self.model.chosen()
        if not self.project or not ids or self.task is not None:
            return
        project, hidden = self.project, self.view == 'bg'
        self.log(f'อ่านค่าที่ตอบจาก Raw Data · {len(ids)} ข้อ: {", ".join(ids)}', 'step')
        self.set_state('busy', 'กำลังอ่านค่าที่ตอบ')
        self.start(Job(self.timing(), lambda lychee, job: job.answered.emit(
                       lychee.answers(ids, project, job.report, hidden))),
                   'กำลังอ่านค่าที่ตอบจาก Raw Data', self.view_detail(hidden))

    def show_answers(self, results):
        """{item id: Answers or the reason they could not be read}."""
        self.model.set_answers(results)
        unread = [item_id for item_id, found in results.items() if isinstance(found, str)]
        if results:
            self.log(f'อ่านค่าที่ตอบได้ {len(results) - len(unread)} จาก {len(results)} ข้อ',
                     'warn' if unread else 'ok')

    def ready_plans(self):
        """[(item id, Type)] of the ticked items, or nothing (and a message) while one of
        them has no Type."""
        plans = self.model.plans()
        untyped = [item_id for item_id, unit in plans if not unit]
        if untyped:
            QMessageBox.information(
                self, 'ยังไม่ได้ใส่ Type',
                f'ข้อที่เลือกยังไม่ได้ใส่ Type {len(untyped)} ข้อ: {", ".join(untyped)}\n\n'
                'พิมพ์ Type (เช่น ปี, บาท, คน) ในคอลัมน์ Type ของข้อเหล่านี้ หรือเอาติ๊กออก แล้วลองอีกครั้ง')
            return []
        return plans

    def queue_rows(self):
        labels = {item.id: item.label for item in self.model.items}
        return [(item_id, unit, labels.get(item_id, '')) for item_id, unit in self.ready_plans()]

    def queued(self):
        self.mark_all(False)

    def start_run(self):
        if not self.project or not self.model.plans() or self.task is not None:
            return
        plans = self.ready_plans()
        if not plans:
            return
        project, hidden = self.project, self.view == 'bg'
        self.log(f'เริ่มสร้างข้อ {CODED_SUFFIX} · {len(plans)} ข้อ: '
                 + ', '.join(f'{item_id} ({unit})' for item_id, unit in plans), 'step')
        self.set_state('busy', 'กำลังทำงานกับ Lychee')
        self.log('การแสดงผล: BG · ซ่อน Lychee ระหว่างรัน' if hidden
                 else 'การแสดงผล: Preview · แสดง Lychee ตามปกติ', 'muted')

        def work(lychee, job):
            finished, skipped, answers = lychee.numeric_run(plans, project, job.report, hidden)
            job.answered.emit(answers)
            job.completed.emit(finished, skipped, ())

        self.drop_report()
        self.start(Job(self.timing(), work), 'เตรียมเริ่มรัน', self.view_detail(hidden))

    def show_ready(self):
        if not self.project:
            self.set_activity('idle', self.stage.text())
            return
        self.set_state('ok', self.connected_text())
        total = self.model.rowCount()
        if total:
            self.set_activity('ok', f'พร้อมทำงาน · ติ๊กเลือกข้อ ใส่ Type แล้วกด “{self.RUN_TEXT}” หรือ “เพิ่มเข้าคิว”',
                              f'โปรเจกต์ {self.project_name} · ข้อ Numeric {total} ข้อ'
                              f' · เลือกแล้ว {len(self.model.plans())} ข้อ')
        else:
            self.set_activity('ok', 'โปรเจกต์นี้ไม่มีข้อ Numeric', f'โปรเจกต์ {self.project_name}')
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.percent_label.setText('')

    def show_result(self, finished, skipped, _=()):
        """`finished`: the xx_C items built; `skipped`: (item id, reason)."""
        status = {}
        for target in finished:
            item_id = target[:-len(CODED_SUFFIX)]
            found = self.model.answers.get(item_id)
            codes = f' · {len(found.values)} Code' if isinstance(found, Answers) else ''
            status[item_id] = ('ok', f'สร้าง {target} แล้ว{codes}')
        for item_id, reason in skipped:
            status[item_id] = ('skip', reason)
            self.log(f'ข้าม {item_id} · {reason}', 'warn')
        self.model.set_status(status)
        self.keep_report(self.report_rows(status))
        self.bar.setRange(0, 100)
        self.set_state('ok', self.connected_text())
        if finished:
            # Lychee's own "Succeeded" message is left open in front for the user's OK; a
            # message box here would cover it, so the result goes to the log and the table.
            skip_note = f'ข้าม {len(skipped)} ข้อ' if skipped else ''
            self.bar.setValue(100)
            self.log_finished(' · '.join(filter(None, (
                f'Update Data สำเร็จ · สร้าง {len(finished)} ข้อ: {", ".join(finished)}', skip_note))))
            self.show_finished(f'เสร็จแล้ว · สร้าง {len(finished)} ข้อ · {PRESS_OK}',
                               ' · '.join(filter(None, (", ".join(finished), skip_note))))
            return
        self.log('ไม่มีข้อที่สร้างได้', 'warn')
        self.bar.setValue(0)
        self.set_activity('ok', 'ไม่มีข้อที่สร้างได้',
                          f'ข้าม {len(skipped)} ข้อ · ดูเหตุผลในคอลัมน์ “ผลล่าสุด”' if skipped else '')
        QMessageBox.information(self, 'ผลการรัน Lychee', result_summary(list(skipped)))

# ====== MODULE: queue_view ======
"""Screen 3, คิวงาน: what was queued on the other screens, run together with one Update
Data, and what became of every item."""
from PyQt6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PyQt6.QtGui import QFont, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QAbstractItemView, QFrame, QHBoxLayout, QHeaderView, QLabel, QMessageBox, QPushButton,
    QStackedWidget, QTableView, QVBoxLayout,
)

from rules import CODED_SUFFIX
from ui_kit import BadgeDelegate, space
from work_queue import KIND_TEXT, NUMERIC, STATE_TEXT, T2B
from workbench import PRESS_OK, VIEW_NOTES, HintBlock, Job, Workbench, pane

COL_KIND, COL_ID, COL_LABEL, COL_PLAN, COL_STATE, COL_NOTE = range(6)
HEADERS = ('งาน', 'Item ID', 'ชื่อข้อ', 'สิ่งที่จะทำ', 'สถานะ', 'ผล')
STATS = (('wait', 'รอรัน'), ('saved', 'รอ Update Data'), ('ok', 'สำเร็จ'), ('skip', 'ข้าม'))
ORDER_NOTE = ('ลำดับตอนรัน: อ่านค่าที่ตอบของข้อ Numeric → ตั้ง Weight (T2B) → เปิด Data Processing '
              f'ครั้งเดียว สร้าง Box และข้อ {CODED_SUFFIX} แล้วบันทึกครั้งเดียว → Update Data ครั้งเดียวตอนจบ')


class QueueModel(QAbstractTableModel):
    """The entries of the WorkQueue, one row each, in the order they were added."""

    def __init__(self, queue, parent=None):
        super().__init__(parent)
        self.queue = queue
        self._bold = None

    def refresh(self):
        self.beginResetModel()
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.queue.entries)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(HEADERS)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.DisplayRole:
            return HEADERS[section]
        return None

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        entry = self.queue.entries[index.row()]
        col = index.column()
        if role == Qt.ItemDataRole.DisplayRole:
            if col == COL_LABEL:  # the Item ID column already shows the id the label starts with
                head, _, rest = entry.label.partition(' ')
                return rest if head.casefold() == entry.item_id.casefold() and rest else entry.label
            return {COL_KIND: KIND_TEXT[entry.kind], COL_ID: entry.item_id, COL_PLAN: entry.plan,
                    COL_STATE: STATE_TEXT[entry.state], COL_NOTE: entry.note}[col]
        if role == Qt.ItemDataRole.ToolTipRole:
            if col == COL_NOTE:
                return entry.note or None
            if col == COL_PLAN:
                return entry.detail
            return f'{entry.item_id} · {entry.label}' if entry.label else entry.item_id
        if role == Qt.ItemDataRole.UserRole:
            if col == COL_KIND:
                return KIND_TEXT[entry.kind]
            if col == COL_STATE:
                return entry.state
        if role == Qt.ItemDataRole.FontRole and col == COL_ID:
            if self._bold is None:
                self._bold = QFont()
                self._bold.setBold(True)
            return self._bold
        return None


def result_text(queue):
    """One line on what the queue's finished entries are."""
    parts = []
    for kind in (T2B, NUMERIC):
        done = sum(1 for entry in queue.entries if entry.kind == kind and entry.state in ('ok', 'saved'))
        if done:
            parts.append(f'{KIND_TEXT[kind]} สำเร็จ {done} ข้อ')
    counts = queue.counts()
    if counts['skip']:
        parts.append(f'ข้าม {counts["skip"]} ข้อ')
    if counts['wait']:
        parts.append(f'ยังรอรัน {counts["wait"]} ข้อ')
    return ' · '.join(parts)


class QueueStudio(Workbench):
    SUBTITLE = 'คิวงาน'
    RUN_TEXT = 'รันทั้งหมด'
    RUN_TIP = 'รันทุกข้อที่รออยู่ในคิว แล้ว Update Data ครั้งเดียวตอนจบ (Ctrl+R)'
    QUEUE_SCREEN = True
    ROW_HEIGHT = 40

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        if self.queue.restored:
            count, kept = self.queue.restored
            self.log(' · '.join(filter(None, (
                f'คิวจากการใช้งานครั้งก่อนยังอยู่ · {count} ข้อ', f'โปรเจกต์ {self.queue.project_name}',
                f'เก็บไว้เมื่อ {kept}' if kept else ''))), 'step')
            self.log('เปิดโปรเจกต์เดียวกันนี้ใน Lychee ก่อนกดรัน · แถวที่ไม่ต้องการแล้วเอาออกได้ (Delete)',
                     'muted')

    def prepare(self):
        self.model = QueueModel(self.queue, self)

    def build_ui(self):
        super().build_ui()
        # The queue knows its project from the screens that filled it: nothing to connect.
        self.connect_button.hide()
        self.connect_action.setVisible(False)

    def work_controls(self):
        return (self.table, self.remove_button, self.clear_done, self.clear_all,
                self.add_t2b, self.add_numeric)

    def wire(self, task):
        task.staged.connect(self.part_saved)
        task.completed.connect(self.show_result)

    # ----- layout -------------------------------------------------------

    def build_items_pane(self):
        self.count_label = QLabel(objectName='PaneInfo')
        frame, head, body = pane('คิวงาน', self.count_label)
        self.add_t2b = QPushButton('+ เพิ่มข้อ T2B', objectName='Link')
        self.add_t2b.setToolTip('ไปหน้า ทำ T2B โค้ด เพื่อเลือกข้อแล้วกด “เพิ่มเข้าคิว”')
        self.add_t2b.clicked.connect(lambda: self.go and self.go('t2b'))
        head.addWidget(self.add_t2b)
        self.add_numeric = QPushButton('+ เพิ่มข้อ Numeric', objectName='Link')
        self.add_numeric.setToolTip('ไปหน้า แตก Code ข้อ Numeric เพื่อเลือกข้อแล้วกด “เพิ่มเข้าคิว”')
        self.add_numeric.clicked.connect(lambda: self.go and self.go('numeric'))
        head.addWidget(self.add_numeric)

        v = QVBoxLayout(body)
        v.setContentsMargins(12, 10, 12, 10)
        v.setSpacing(8)
        stats = QHBoxLayout()
        stats.setSpacing(8)
        self.stat = {}
        for key, text in STATS:
            card = QFrame(objectName='Stat')
            box = QVBoxLayout(card)
            box.setContentsMargins(12, 6, 12, 6)
            box.setSpacing(0)
            number = QLabel('0', objectName='StatNumber')
            number.setProperty('tone', key)
            box.addWidget(number)
            box.addWidget(QLabel(text, objectName='StatLabel'))
            self.stat[key] = number
            stats.addWidget(card, 1)
        v.addLayout(stats)

        actions = QHBoxLayout()
        actions.setSpacing(6)
        self.project_label = QLabel(objectName='SectionLabel')
        actions.addWidget(self.project_label)
        actions.addStretch()
        self.remove_button = QPushButton('เอาออกจากคิว')
        self.remove_button.setToolTip('เอาแถวที่เลือกออกจากคิว (Delete) · ไม่แก้อะไรใน Lychee')
        self.remove_button.clicked.connect(self.remove_selected)
        actions.addWidget(self.remove_button)
        self.clear_done = QPushButton('ล้างที่เสร็จแล้ว')
        self.clear_done.setToolTip('เอาข้อที่สำเร็จและข้อที่ถูกข้ามออกจากรายการ')
        self.clear_done.clicked.connect(lambda: self.queue.clear(finished_only=True))
        actions.addWidget(self.clear_done)
        self.clear_all = QPushButton('ล้างคิว')
        self.clear_all.clicked.connect(self.clear_queue)
        actions.addWidget(self.clear_all)
        v.addLayout(actions)

        self.stack = QStackedWidget()
        self.stack.addWidget(self.empty_page(
            'คิวว่าง',
            'ไปที่หน้า ทำ T2B โค้ด หรือ แตก Code ข้อ Numeric เลือกข้อแล้วกด “เพิ่มเข้าคิว” (Ctrl+E) '
            'แล้วกลับมาหน้านี้เพื่อรันทั้งหมด'))
        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(space(self.ROW_HEIGHT))
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setWordWrap(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        header = self.table.horizontalHeader()
        header.setHighlightSections(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        for col, size in ((COL_KIND, 84), (COL_ID, 92), (COL_STATE, 122)):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Fixed)
            header.resizeSection(col, size)
        for col in (COL_LABEL, COL_PLAN, COL_NOTE):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Stretch)
        header.setMinimumSectionSize(36)
        badges = BadgeDelegate(self.table)
        for col in (COL_KIND, COL_STATE):
            self.table.setItemDelegateForColumn(col, badges)
        self.table.selectionModel().selectionChanged.connect(lambda *_: self.update_selection())
        delete = QShortcut(QKeySequence(Qt.Key.Key_Delete), self.table, activated=self.remove_selected)
        delete.setContext(Qt.ShortcutContext.WidgetShortcut)
        self.stack.addWidget(self.table)
        table_frame = QFrame(objectName='Pane')  # thin border around the grid
        inner = QVBoxLayout(table_frame)
        inner.setContentsMargins(1, 1, 1, 1)
        inner.addWidget(self.stack)
        v.addWidget(table_frame, 1)
        v.addWidget(HintBlock(
            '<b>รันทั้งหมด</b> ทำทุกข้อที่รออยู่ แล้ว Update Data ครั้งเดียวตอนจบ',
            f'{ORDER_NOTE} · คิวถูกเก็บไว้แม้ปิดโปรแกรม เปิดครั้งหน้ายังอยู่ · ถ้าหยุดกลางทาง ข้อที่ขึ้น '
            '“รอ Update Data” คือข้อที่สร้างและบันทึกใน Lychee แล้ว กด “รันทั้งหมด” อีกครั้งเพื่อทำต่อ'))
        return frame

    # ----- the queue ----------------------------------------------------

    def queue_changed(self):
        super().queue_changed()
        self.model.refresh()
        self.project, self.project_name = self.queue.project, self.queue.project_name
        self.stack.setCurrentIndex(1 if len(self.queue) else 0)
        self.update_selection()
        if self.task is None:
            self.show_ready()

    def entered(self):
        self.model.refresh()
        self.update_selection()

    def selected_entries(self):
        rows = sorted({index.row() for index in self.table.selectionModel().selectedRows()})
        return [self.queue.entries[row] for row in rows if row < len(self.queue.entries)]

    def update_selection(self):
        counts = self.queue.counts()
        idle = self.task is None
        for key, label in self.stat.items():
            label.setText(str(counts[key]))
        total = len(self.queue)
        kinds = [f'{KIND_TEXT[kind]} {n} ข้อ' for kind in (T2B, NUMERIC)
                 if (n := sum(1 for entry in self.queue.entries if entry.kind == kind))]
        self.count_label.setText(' · '.join([f'ทั้งหมด {total} ข้อ', *kinds]) if total else 'ยังไม่มีงานในคิว')
        self.project_label.setText(f'โปรเจกต์ {self.queue.project_name}' if total else '')
        waiting, pending = counts['wait'], self.queue.needs_update
        self.run_button.setText(f'{self.RUN_TEXT} · {waiting} ข้อ' if waiting
                                else 'Update Data' if pending else self.RUN_TEXT)
        can_run = bool(idle and (waiting or pending))
        self.run_button.setEnabled(can_run)
        self.run_action.setEnabled(can_run)
        self.remove_button.setEnabled(idle and bool(self.selected_entries()))
        self.clear_done.setEnabled(idle and bool(counts['ok'] or counts['skip']))
        self.clear_all.setEnabled(idle and bool(total))

    def lose_saved(self, entries):
        """Leaving out entries that are saved but not updated forgets that Lychee still
        needs its Update Data: ask first."""
        if not any(entry.state == 'saved' for entry in entries):
            return True
        answer = QMessageBox.question(
            self, 'ยังไม่ได้ Update Data',
            'มีข้อที่สร้างและบันทึกใน Lychee แล้วแต่ยังไม่ได้ Update Data\n'
            'ถ้าเอาออกจากคิว ต้องกด Update Data ใน Lychee เอง\n\nเอาออกหรือไม่')
        return answer == QMessageBox.StandardButton.Yes

    def remove_selected(self):
        entries = self.selected_entries()
        if self.task is None and entries and self.lose_saved(entries):
            self.queue.remove(entries)

    def clear_queue(self):
        if self.task is None and self.lose_saved(self.queue.entries):
            self.queue.clear()

    # ----- jobs ---------------------------------------------------------

    def scan(self):
        pass

    def start_run(self):
        boxes, coded, pending = self.queue.boxes(), self.queue.coded(), self.queue.needs_update
        if self.task is not None or not (boxes or coded or pending):
            return
        project, hidden = self.queue.project, self.view == 'bg'
        if boxes:
            self.log(f'คิว · T2B {len(boxes[0])} ข้อ: {", ".join(boxes[0])}', 'step')
        if coded:
            self.log(f'คิว · Numeric {len(coded)} ข้อ: '
                     + ', '.join(f'{item_id} ({unit})' for item_id, unit in coded), 'step')
        if pending and not (boxes or coded):
            self.log('คิว · Update Data ให้ข้อที่บันทึกไว้แล้ว', 'step')
        self.log(ORDER_NOTE, 'muted')
        self.set_state('busy', 'กำลังทำงานกับ Lychee')
        self.log('การแสดงผล: BG · ซ่อน Lychee ระหว่างรัน' if hidden
                 else 'การแสดงผล: Preview · แสดง Lychee ตามปกติ', 'muted')
        detail = VIEW_NOTES[hidden]

        def work(lychee, job):
            updated = lychee.run_queue(boxes, coded, project, job.report, hidden,
                                       staged=job.staged.emit, pending_update=pending)
            job.completed.emit(updated, None, None)

        self.drop_report()
        self.start(Job(self.timing(), work), 'เตรียมเริ่มรันคิว', detail)

    def part_saved(self, kind, result):
        """A part of the queue is saved in Lychee; Update Data comes at the end."""
        finished, skipped, extra = result
        self.queue.stage(kind, finished, skipped, extra)
        name = KIND_TEXT[kind]
        if finished:
            self.log(f'{name} · สร้างและบันทึกแล้ว {len(finished)} ข้อ: {", ".join(finished)} '
                     '· รอ Update Data ท้ายคิว', 'ok')
        if kind == T2B:
            for item_id, text in extra:
                self.log(f'{name} · {item_id} · {text}', 'ok')
        for item_id, reason in skipped:
            self.log(f'{name} · ข้าม {item_id} · {reason}', 'warn')

    def show_result(self, updated, *_):
        if updated:
            self.queue.updated()
        self.keep_report(self.queue_rows())
        summary = result_text(self.queue) or 'ไม่มีข้อที่ทำได้'
        self.bar.setRange(0, 100)
        self.set_state('ok', f'คิว · {self.project_name}')
        if updated:
            # Lychee's own "Succeeded" message is left open in front for the user's OK; a
            # message box here would cover it, so the result goes to the log and the table.
            self.bar.setValue(100)
            self.log_finished(f'Update Data สำเร็จ (ครั้งเดียวสำหรับทั้งคิว) · {summary}')
            self.show_finished(f'รันคิวเสร็จ · {PRESS_OK}', summary)
            return
        self.bar.setValue(100)
        self.log_finished(f'รันคิวเสร็จ · ไม่มีข้อที่ต้อง Update Data · {summary}', press_ok=False)
        self.show_finished('รันคิวเสร็จ · ไม่มีข้อที่ต้อง Update Data', summary)
        skipped = [(entry.item_id, entry.note) for entry in self.queue.entries if entry.state == 'skip']
        lines = [f'• {item_id}: {reason}' for item_id, reason in skipped[:8]]
        if len(skipped) > 8:
            lines.append(f'• และอีก {len(skipped) - 8} ข้อ ดูในคอลัมน์ “ผล”')
        QMessageBox.information(self, 'ผลการรันคิว',
                                summary + ('\n\nข้อที่ข้าม\n' + '\n'.join(lines) if lines else '')
                                + '\n\nไม่มีการสร้างข้อใหม่ จึงไม่มี Update Data')

    def show_ready(self):
        counts = self.queue.counts()
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.percent_label.setText('')
        if not len(self.queue):
            self.set_state('idle', 'คิวว่าง')
            self.set_activity('idle', 'คิวว่าง · ยังไม่มีงาน',
                              'เลือกข้อที่หน้า ทำ T2B โค้ด หรือ แตก Code ข้อ Numeric แล้วกด “เพิ่มเข้าคิว”')
            return
        self.set_state('ok', f'คิว · {self.project_name}')
        if counts['wait']:
            self.set_activity('ok', f'พร้อมรัน · รออยู่ในคิว {counts["wait"]} ข้อ',
                              f'โปรเจกต์ {self.project_name} · กด “{self.RUN_TEXT}” '
                              '· Update Data ครั้งเดียวตอนจบ')
        elif self.queue.needs_update:
            self.set_activity('idle', 'มีข้อที่บันทึกแล้วแต่ยังไม่ได้ Update Data',
                              'กด “Update Data” เพื่อให้ Lychee อัปเดตข้อที่สร้างไว้')
        else:
            self.set_activity('ok', 'คิวนี้รันเสร็จแล้ว', result_text(self.queue))

    def unfinished_note(self):
        if not self.queue.needs_update:
            return ''
        return ('\n\nข้อที่ขึ้น “รอ Update Data” สร้างและบันทึกใน Lychee แล้ว แต่ยังไม่ได้ Update Data '
                '· แก้ปัญหาแล้วกด “รันทั้งหมด” อีกครั้ง หรือกด Update Data ใน Lychee เอง')

    def queue_rows(self):
        """The queue as it stands, as rows for keep_report(): a run that stopped half way
        has a report too, and it says how far each item came."""
        return [(entry.item_id, entry.label, KIND_TEXT[entry.kind], STATE_TEXT[entry.state], entry.note)
                for entry in self.queue.entries]

    def show_error(self, message, details):
        self.keep_report(self.queue_rows(), f'หยุดเพราะพบปัญหา: {message}')
        super().show_error(message + self.unfinished_note(), details)

    def show_cancelled(self, message):
        self.keep_report(self.queue_rows(), 'หยุดตามคำสั่ง')
        note = self.unfinished_note()
        if note:
            self.log(note.strip(), 'warn')
        super().show_cancelled(message)

# ====== MODULE: main ======
"""Lychee Box Studio: the start menu and screen 1 (ทำ T2B โค้ด)."""
import ctypes
import json
import os
import re
import sys

from PyQt6.QtCore import QEvent, QObject, QSettings, QSize, Qt, QTimer
from PyQt6.QtGui import QAction, QGuiApplication, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QComboBox, QDialog, QFileDialog, QFrame, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu, QMessageBox, QPushButton,
    QSizePolicy, QStackedWidget, QTableView, QVBoxLayout, QWidget, QWidgetAction,
)

from app_info import APP_ID, APP_NAME, VERSION
from item_model import (COL_CHECK, COL_DIRECTION, COL_FIRST, COL_ID, COL_KIND, COL_LABEL,
                        COL_LAST, COL_STATUS, STATUS_TEXT,
                        ItemFilter, ItemModel)
from numeric_view import NumericStudio
from queue_view import QueueStudio
from rules import DEFAULT_MODE, MODES, CodeRange
from setting_file import SettingError, read_scales, write_scales
from single_instance import claim, show_other
from ui_kit import (DEFAULT_SIZE, BadgeDelegate, apply_palette, logo_icon, logo_pixmap, scale_icon,
                    search_icon, set_size, space, style)
from work_queue import T2B, WorkQueue
from workbench import (BG_NOTE, PRESS_OK, VIEW_NOTES, HintBlock, Job, Workbench, confirm_leaving_queue,
                       pane)

CODE_PROJECTS = 30  # answer codes are remembered for this many recent projects
LISTED = 12         # ids named in a message; the log names them all


def listed(ids, limit=LISTED):
    """'Q1, Q2, … และอีก n ข้อ': a list of ids short enough for a message box."""
    return ', '.join(ids[:limit]) + (f' และอีก {len(ids) - limit} ข้อ' if len(ids) > limit else '')
ALREADY_OPEN = ('โปรแกรมนี้เปิดอยู่แล้ว เปิดได้ทีละหน้าต่าง\n'
                'ดูที่แถบงานของ Windows แล้วคลิกโปรแกรมที่เปิดอยู่')
QUEUE_HINT = 'เลือกข้อจากงาน 1 หรือ 2 แล้วกด “เพิ่มเข้าคิว” · รันรวมกัน Update Data ครั้งเดียว'


class AlikeDialog(QDialog):
    """The items whose answers are the same as the item just ticked, to tick with it, and the
    scale for all of them (the ticked item's own to begin with). Each item can be left out;
    one that has its BOX or is in the queue starts unticked."""

    def __init__(self, parent, item, codes, mode, offered):
        """`offered`: [(row, item, note)]; an item with a note is offered unticked."""
        super().__init__(parent)
        self.setWindowTitle('ข้อที่คำตอบเหมือนกัน')
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 14)
        layout.setSpacing(8)
        layout.addWidget(QLabel(f'พบอีก {len(offered)} ข้อที่ code และ label ของคำตอบเหมือน {item.id}',
                                objectName='EmptyTitle'))
        more = len(codes.detail.splitlines()) - codes.count  # the codes after the scale, such as NA
        layout.addWidget(QLabel(f'คำตอบ {codes.count} รหัส: {codes.first} … {codes.last}'
                                + (f' · และรหัสอื่นอีก {more} รหัส' if more > 0 else ''),
                                objectName='Muted', wordWrap=True))
        scale = QHBoxLayout()
        scale.setSpacing(8)
        scale.addWidget(QLabel(f'สเกลของ {item.id} และข้อด้านล่าง', objectName='SectionLabel'))
        self.scale = QComboBox()
        for index, choice in enumerate(MODES.values()):
            self.scale.addItem(scale_icon(choice.key, True), f'{choice.name}   ·   {choice.short}', choice.key)
            self.scale.setItemData(index, choice.detail, Qt.ItemDataRole.ToolTipRole)
        self.scale.setCurrentIndex(self.scale.findData(mode.key))
        self.scale.setMinimumWidth(260)
        scale.addWidget(self.scale)
        scale.addStretch()
        layout.addLayout(scale)
        layout.addWidget(QLabel('กด Apply เพื่อติ๊กข้อด้านล่างด้วย และตั้งสเกลที่เลือกให้ทุกข้อ · '
                                'เอาติ๊กออกได้ถ้าไม่ต้องการข้อไหน', objectName='Muted', wordWrap=True))
        self.list = QListWidget()
        self.list.setAlternatingRowColors(False)
        for row, other, note in offered:
            text = '   ·   '.join(part for part in (other.id, other.kind_label, other.label, note) if part)
            entry = QListWidgetItem(text)
            entry.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
            entry.setCheckState(Qt.CheckState.Unchecked if note else Qt.CheckState.Checked)
            entry.setData(Qt.ItemDataRole.UserRole, row)
            entry.setToolTip(text)
            self.list.addItem(entry)
        self.list.itemChanged.connect(self.count)
        layout.addWidget(self.list, 1)
        buttons = QHBoxLayout()
        buttons.setSpacing(6)
        for text, state in (('เลือกทั้งหมด', Qt.CheckState.Checked), ('ไม่เลือกเลย', Qt.CheckState.Unchecked)):
            link = QPushButton(text, objectName='Link')
            link.setAutoDefault(False)
            link.clicked.connect(lambda _, state=state: self.mark(state))
            buttons.addWidget(link)
        buttons.addStretch()
        skip = QPushButton('ไม่ต้อง')
        skip.setAutoDefault(False)
        skip.clicked.connect(self.reject)
        buttons.addWidget(skip)
        self.apply = QPushButton(objectName='Primary')
        self.apply.setDefault(True)
        self.apply.clicked.connect(self.accept)
        buttons.addWidget(self.apply)
        layout.addLayout(buttons)
        self.count()
        self.resize(600, min(580, 280 + 34 * len(offered)))

    def mode(self):
        """The key in MODES of the scale chosen."""
        return self.scale.currentData()

    def mark(self, state):
        for index in range(self.list.count()):
            self.list.item(index).setCheckState(state)

    def chosen(self):
        """The rows (of the item model) left ticked."""
        return [self.list.item(index).data(Qt.ItemDataRole.UserRole) for index in range(self.list.count())
                if self.list.item(index).checkState() == Qt.CheckState.Checked]

    def count(self, *_):
        chosen = len(self.chosen())
        self.apply.setText(f'Apply · {chosen} ข้อ' if chosen else 'Apply')
        self.apply.setEnabled(bool(chosen))


def weight_summary(weighted, skipped, limit=8):
    """The finished message of a run that only set Weights (no Box, no Update Data).
    `weighted`: [(item id, what was done)], `skipped`: [(item id, reason)]."""
    def listed(rows):
        lines = [f'• {item_id}: {text}' for item_id, text in rows[:limit]]
        if len(rows) > limit:
            lines.append(f'• และอีก {len(rows) - limit} ข้อ ดูในคอลัมน์ “ผลล่าสุด”')
        return '\n'.join(lines)

    written = sum(1 for _, text in weighted if 'อยู่แล้ว' not in text)
    saved = (f'บันทึก Weight ใน Item Definition แล้ว {written} ข้อ' if written
             else 'Weight ตรงกับที่เลือกอยู่แล้ว จึงไม่มีอะไรต้องบันทึก')
    detail = f'ตั้ง Weight เสร็จ {len(weighted)} ข้อ · {saved}\n\n{listed(list(weighted))}'
    if skipped:
        detail += f'\n\nข้าม {len(skipped)} ข้อ\n{listed(list(skipped))}'
    return detail + '\n\nโหมดนี้ใส่ Weight อย่างเดียว ไม่สร้าง Box และไม่มี Update Data'


class LabelFirst(QObject):
    """Of the room that the label column and the columns `others` share in `table`, the label
    takes half and the others the rest in equal parts; kept so whenever the table is resized."""

    def __init__(self, table, label, others):
        super().__init__(table)
        self.table, self.label, self.others = table, label, tuple(others)
        table.viewport().installEventFilter(self)

    def eventFilter(self, watched, event):
        if event.type() == QEvent.Type.Resize:
            self.share()
        return False

    def share(self):
        header = self.table.horizontalHeader()
        shared = (self.label, *self.others)
        room = self.table.viewport().width() - sum(
            header.sectionSize(col) for col in range(header.count())
            if col not in shared and not header.isSectionHidden(col))
        each = max(60, room // (2 * len(self.others)))
        for col in self.others:
            header.resizeSection(col, each)


class Studio(Workbench):
    """Screen 1, ทำ T2B โค้ด: Box + Mean for the SA / Loop SA items."""
    RUN_TEXT = 'รัน Box + Mean'
    RUN_TIP = ('รันเดี๋ยวนี้: สร้าง Box และตั้ง Mean ให้ข้อที่เลือกทันที แล้ว Update Data (Ctrl+R) · '
               'ถ้าจะรวมหลายงานไว้รันทีเดียว กด “เพิ่มเข้าคิว” แทน')
    SEARCHABLE = True
    QUEUE_KIND = T2B
    WORK_NAME = 'ทำ T2B โค้ด'

    def prepare(self):
        self.search_timer = QTimer(self, singleShot=True, interval=60, timeout=self.apply_search)
        self.model = ItemModel(self)
        self.proxy = ItemFilter(self)
        self.proxy.setSourceModel(self.model)
        self.alike_asked = set()  # the sets of answers already offered since the ticks were cleared

    def build_ui(self):
        super().build_ui()
        self.model.checksChanged.connect(self.update_selection)
        self.model.directionsChanged.connect(self.directions_changed)
        self.model.ticked.connect(self.offer_alike)

    def extra_actions(self):
        self.codes_action = QAction('อ่านรหัสคะแนนใหม่ทุกข้อ', self, triggered=self.reread_codes)
        self.alike_action = QAction('เสนอข้อที่คำตอบเหมือนกันเมื่อติ๊กข้อ', self, checkable=True)
        self.alike_action.setChecked(self.settings.value('offer_alike', True, type=bool))
        self.alike_action.toggled.connect(lambda on: self.settings.setValue('offer_alike', bool(on)))
        return (self.codes_action, self.alike_action)

    def file_actions(self):
        self.save_setting_action = QAction('บันทึก Setting เป็น Excel…', self,
                                           shortcut=QKeySequence('Ctrl+S'), triggered=self.save_setting)
        self.load_setting_action = QAction('โหลด Setting จาก Excel…', self,
                                           shortcut=QKeySequence('Ctrl+O'), triggered=self.load_setting)
        return (self.save_setting_action, self.load_setting_action)

    def work_controls(self):
        return (self.codes_button, self.codes_action, self.search, self.table,
                self.select_visible, self.clear_selection, *self.filter_group.buttons(),
                *self.setting_controls())

    def setting_controls(self):
        return (self.save_setting_button, self.save_setting_action,
                self.load_setting_button, self.load_setting_action)

    def wire(self, task):
        task.found.connect(self.load_items)
        task.scanned.connect(self.mark_built)
        task.coded.connect(self.code_read)
        task.completed.connect(self.show_result)

    def focus_search(self):
        self.search.setFocus()
        self.search.selectAll()

    def build_items_pane(self):
        self.count_label = QLabel(objectName='PaneInfo')
        frame, head, body = pane('รายการข้อ SA และ Loop SA', self.count_label)
        self.search = QLineEdit()
        self.search.setPlaceholderText('ค้นหา Item ID หรือชื่อข้อ · หลายข้อคั่นด้วย ,')
        self.search.setClearButtonEnabled(True)
        self.search.addAction(search_icon(), QLineEdit.ActionPosition.LeadingPosition)
        self.search.setMinimumWidth(240)
        self.search.setMaximumWidth(420)
        self.search.setToolTip('Ctrl+F · ตัวอย่าง: Q5, Q7 brand')
        self.search.textChanged.connect(lambda _: self.search_timer.start())
        self.search.returnPressed.connect(self.apply_search)
        head.addWidget(self.search, 1)
        self.codes_button = QPushButton('อ่านรหัสใหม่', objectName='Link')
        self.codes_button.setToolTip('อ่านรหัสแรกและรหัสสุดท้ายของทุกข้อจาก Lychee ใหม่ '
                                     '(ใช้เมื่อแก้หมวดคำตอบใน Lychee หลังเชื่อมต่อ)')
        self.codes_button.clicked.connect(self.reread_codes)
        head.addWidget(self.codes_button)
        self.save_setting_button = QPushButton('บันทึก Setting', objectName='Link')
        self.save_setting_button.setToolTip('บันทึกข้อที่ติ๊กและสเกลของทุกข้อเป็นไฟล์ Excel (Ctrl+S) '
                                            '· เปิดแก้ใน Excel ได้ ส่งให้เครื่องอื่นได้ แล้วโหลดกลับมาใช้')
        self.save_setting_button.clicked.connect(self.save_setting)
        head.addWidget(self.save_setting_button)
        self.load_setting_button = QPushButton('โหลด Setting', objectName='Link')
        self.load_setting_button.setToolTip('โหลดไฟล์ Excel ที่บันทึกไว้ (Ctrl+O): ติ๊กข้อและตั้งสเกล'
                                            'ตามไฟล์ พร้อมรันต่อ · ต้องเชื่อมต่อ Lychee ก่อน')
        self.load_setting_button.clicked.connect(self.load_setting)
        head.addWidget(self.load_setting_button)

        v = QVBoxLayout(body)
        v.setContentsMargins(12, 10, 12, 10)
        v.setSpacing(8)
        filters = QHBoxLayout()
        filters.setSpacing(6)
        filters.addWidget(QLabel('แสดง', objectName='SectionLabel'))
        self.filter_group = QButtonGroup(self)
        for key, text in (('all', 'ทั้งหมด'), ('sa', 'SA'), ('loop', 'Loop SA'), ('checked', 'ที่เลือก')):
            button = QPushButton(text, objectName='Chip', checkable=True)
            button.setProperty('kind', key)
            button.setCursor(Qt.CursorShape.PointingHandCursor)
            button.setChecked(key == 'all')
            self.filter_group.addButton(button)
            filters.addWidget(button)
        self.filter_group.buttonClicked.connect(self.change_kind)
        filters.addStretch()
        self.selected_info = QLabel(objectName='SelectedInfo')
        filters.addWidget(self.selected_info)
        filters.addSpacing(4)
        self.select_visible = QPushButton('เลือกทั้งหมดที่แสดง')
        self.select_visible.clicked.connect(lambda: self.mark_visible(True))
        filters.addWidget(self.select_visible)
        self.clear_selection = QPushButton('ล้างที่เลือก')
        self.clear_selection.clicked.connect(lambda: self.mark_visible(False))
        filters.addWidget(self.clear_selection)
        v.addLayout(filters)

        self.stack = QStackedWidget()
        self.stack.addWidget(self.empty_page(
            'ยังไม่ได้อ่านรายการข้อ',
            'เปิดโปรเจกต์ใน Lyche-Epoch (ภาษาอังกฤษ แท็บ Edit) แล้วกด “เชื่อมต่อ Lychee”'))

        self.table = QTableView()
        self.table.setModel(self.proxy)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(space(self.ROW_HEIGHT))
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setWordWrap(True)  # labels and codes use two lines
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        header = self.table.horizontalHeader()
        header.setHighlightSections(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        for col, size in ((COL_CHECK, 36), (COL_ID, 92), (COL_KIND, 76), (COL_DIRECTION, 126),
                          (COL_STATUS, 88)):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Fixed)
            header.resizeSection(col, size)
        # The label and the two code columns share what is left, so nothing is squeezed out
        # on a small screen and there is no sideways scrolling; text wraps to two lines. The
        # label takes half of it (LabelFirst): in three equal parts the names were cut short.
        header.setSectionResizeMode(COL_LABEL, QHeaderView.ResizeMode.Stretch)
        for col in (COL_FIRST, COL_LAST):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.Fixed)
        header.setMinimumSectionSize(36)
        self.columns = LabelFirst(self.table, COL_LABEL, (COL_FIRST, COL_LAST))
        badges = BadgeDelegate(self.table)
        for col in (COL_KIND, COL_DIRECTION, COL_STATUS):
            self.table.setItemDelegateForColumn(col, badges)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.scale_menu)
        self.table.clicked.connect(self.scale_clicked)  # the ▾ on the scale also opens it
        space_bar = QShortcut(QKeySequence(Qt.Key.Key_Space), self.table,
                             activated=self.toggle_current)
        space_bar.setContext(Qt.ShortcutContext.WidgetShortcut)
        self.stack.addWidget(self.table)
        table_frame = QFrame(objectName='Pane')  # thin border around the grid
        inner = QVBoxLayout(table_frame)
        inner.setContentsMargins(1, 1, 1, 1)
        inner.addWidget(self.stack)
        v.addWidget(table_frame, 1)
        v.addWidget(HintBlock(
            '<b>ติ๊กเลือกข้อ</b> แล้ว <b>คลิกขวาที่ข้อ</b> (หรือคลิกป้ายในคอลัมน์สเกล) เพื่อเลือกสเกล: '
            'มากดี / น้อยดี หรือ Just right (JR)',
            'มากดี / น้อยดี สร้าง Box และใช้ Weight = รหัส · '
            'JR ใส่ Weight 1…5, 5…1 หรือ -2…+2 และสร้าง Box ด้วยเมื่อเลือกแบบ +T2B · '
            'รหัสแรก/สุดท้ายนับเฉพาะรหัส Valid (ชี้ค้างที่ช่องเพื่อดูทุกรหัส)'))
        return frame

    def apply_search(self):
        self.search_timer.stop()
        self.proxy.set_query(self.search.text())
        self.update_counts()

    def change_kind(self, button):
        self.proxy.set_kind(button.property('kind'))
        self.update_counts()

    def update_counts(self):
        total = self.model.rowCount()
        shown = self.proxy.rowCount()
        if not total:
            self.count_label.setText('ยังไม่มีข้อมูล')
        elif shown == total:
            self.count_label.setText(f'ทั้งหมด {total} ข้อ')
        else:
            self.count_label.setText(f'แสดง {shown} จาก {total} ข้อ')

    def scale_clicked(self, index):
        if index.column() == COL_DIRECTION:
            self.scale_menu(self.table.visualRect(index).center())

    def scale_menu(self, point):
        """Right-click on a row: choose the scale (มากดี / น้อยดี / a Just right mode) for that
        item, or for every ticked item when the row is one of several ticked ones."""
        index = self.table.indexAt(point)
        if not index.isValid():
            index = self.table.currentIndex()
            if not index.isValid():
                return
            point = self.table.visualRect(index).center()
        self.table.setCurrentIndex(index)
        row = self.proxy.mapToSource(index).row()
        item_id = self.model.items[row].id
        ticked = self.model.checked_rows()
        def styled(menu):
            menu.setObjectName('ScaleMenu')
            menu.setToolTipsVisible(True)
            menu.setWindowFlags(menu.windowFlags() | Qt.WindowType.FramelessWindowHint
                                | Qt.WindowType.NoDropShadowWindowHint)
            menu.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
            return menu

        def header(menu, text):
            action = QWidgetAction(menu)
            action.setDefaultWidget(QLabel(text, objectName='MenuHeader'))
            action.setEnabled(False)
            menu.addAction(action)

        def options(menu, rows, current):
            groups = (
                (None, [m for m in MODES.values() if m.weights == 'code']),
                ('Just right · ใส่ Weight อย่างเดียว',
                 [m for m in MODES.values() if m.weights != 'code' and not m.box]),
                ('Just right · Weight + สร้าง Box',
                 [m for m in MODES.values() if m.weights != 'code' and m.box]),
            )
            for title, modes in groups:
                if title:
                    menu.addSeparator()
                    header(menu, title)
                for mode in modes:
                    action = menu.addAction(scale_icon(mode.key, mode.key == current),
                                            f'{mode.name}\t{mode.short}')
                    action.setToolTip(mode.detail)
                    action.setData((rows, mode.key))

        menu = styled(QMenu(self.table))
        header(menu, f'สเกลของ {item_id}')
        options(menu, [row], self.model.direction(row))
        alike = [other for other in self.model.alike(row) if not self.model.checked[other]]
        same = None
        if alike:  # the offer made when the item is ticked, here whenever it is wanted
            menu.addSeparator()
            same = menu.addAction(f'เลือกข้อที่คำตอบเหมือน {item_id} ด้วย ({len(alike)} ข้อ)…')
        if row in ticked and len(ticked) > 1:
            menu.addSeparator()
            every = styled(menu.addMenu(f'ตั้งให้ทุกข้อที่เลือก ({len(ticked)} ข้อ)'))
            header(every, f'ทุกข้อที่เลือก ({len(ticked)} ข้อ)')
            directions = {self.model.direction(r) for r in ticked}
            options(every, ticked, directions.pop() if len(directions) == 1 else None)
        chosen = menu.exec(self.table.viewport().mapToGlobal(point))
        if chosen is not None and chosen is same:
            self.ask_alike(row, asked=True)
        elif chosen is not None and chosen.data():
            rows, key = chosen.data()
            self.model.set_direction(rows, key)

    # ----- items with the same answers ----------------------------------

    def offer_alike(self, row):
        """The user ticked one item. When other items have the same answer codes and labels
        (read when the program connected: nothing is asked of Lychee here), they are offered
        to be ticked with it. A set of answers is offered once, until the ticks are cleared."""
        if self.task is not None or not self.alike_action.isChecked():
            return
        answers = self.model.answers(row)
        if answers is None or answers in self.alike_asked:
            return
        if any(not self.model.checked[other] for other in self.model.alike(row)):
            self.alike_asked.add(answers)
            QTimer.singleShot(0, lambda: self.ask_alike(row))  # once the click is done with

    def ask_alike(self, row, asked=False):
        """Show the items whose answers are the same as `row`'s and are not ticked, and the
        scale to give them: Apply ticks the ones left ticked in the list and sets the scale
        chosen there on them and on `row`.
        `asked`: the user asked for it in the right-click menu, so `row` is ticked too."""
        if self.task is not None or row >= len(self.model.items):
            return
        if not asked and not self.model.checked[row]:
            return  # unticked again before the question came up
        others = [other for other in self.model.alike(row) if not self.model.checked[other]]
        if not others:
            return
        item, mode = self.model.items[row], MODES[self.model.direction(row)]

        def note(other):  # why an item is offered unticked
            kind = (self.model.status.get(self.model.items[other].id) or ('',))[0]
            return STATUS_TEXT[kind] if kind in ('done', 'queue') else ''

        dialog = AlikeDialog(self, item, self.model.codes[item.id], mode,
                             [(other, self.model.items[other], note(other)) for other in others])
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        rows = dialog.chosen()
        if not rows:
            return
        mode = MODES[dialog.mode()]
        self.model.set_direction(rows + [row], mode.key)
        self.model.set_checked(rows + [row], True)
        self.log(f'Apply จาก {item.id}: เลือกอีก {len(rows)} ข้อที่คำตอบเหมือนกัน · สเกลของทุกข้อ {mode.name}: '
                 + ', '.join(self.model.items[r].id for r in rows), 'ok')

    def directions_changed(self):
        self.update_selection()
        if self.project:
            saved = self.saved_directions()
            saved.pop(self.project, None)
            if self.model.modes:
                saved[self.project] = dict(self.model.modes)
            self.settings.setValue('modes', json.dumps(saved, ensure_ascii=False))
            self.settings.remove('low_good')  # the older list, now part of 'modes'

    def saved_directions(self):
        """{project: {item id: mode key}}. Versions before 1.9 kept {project: [น้อยดี ids]}."""
        def load(key):
            try:
                saved = json.loads(self.settings.value(key, '{}') or '{}')
            except (TypeError, ValueError):
                return {}
            return saved if isinstance(saved, dict) else {}

        modes = {project: {item_id: 'low' for item_id in ids}
                 for project, ids in load('low_good').items() if isinstance(ids, list)}
        modes.update({project: found for project, found in load('modes').items()
                      if isinstance(found, dict)})
        return modes

    # ----- the Setting file ----------------------------------------------

    def save_setting(self):
        """The ticks and scales of every item, as an Excel file the user names."""
        if self.task is not None or not self.model.items:
            return
        name = re.sub(r'[\\/:*?"<>|]+', ' ', f'T2B Setting - {self.project_name}').strip()
        path, _ = QFileDialog.getSaveFileName(self, 'บันทึก Setting ของหน้า T2B',
                                              os.path.join(self.setting_folder(), f'{name}.xlsx'),
                                              'Excel (*.xlsx)')
        if path:
            self.write_setting(path if path.lower().endswith('.xlsx') else f'{path}.xlsx')

    def write_setting(self, path):
        rows = self.model.settings()
        try:
            write_scales(path, rows, [(mode.name, mode.detail) for mode in MODES.values()],
                         self.project_name)
        except OSError as exc:
            self.log(f'บันทึก Setting ไม่ได้ · {path} · {exc.strerror or exc}', 'warn')
            QMessageBox.warning(self, 'บันทึก Setting ไม่ได้',
                                f'เขียนไฟล์นี้ไม่ได้\n{path}\n\nถ้าไฟล์เปิดอยู่ใน Excel ให้ปิดก่อนแล้วลองใหม่'
                                f'\n({exc.strerror or exc})')
            return False
        self.settings.setValue('setting_folder', os.path.dirname(path))
        usual = MODES[DEFAULT_MODE].name
        ticked = sum(1 for _, _, tick, _ in rows if tick)
        other = sum(1 for *_, scale in rows if scale != usual)
        self.log(f'บันทึก Setting {len(rows)} ข้อ (เลือก {ticked} ข้อ · สเกลอื่นที่ไม่ใช่{usual} {other} ข้อ) '
                 f'ลงไฟล์ {path}', 'ok')
        return True

    def load_setting(self):
        """Tick the items and set their scales as an Excel Setting file says."""
        if self.task is not None or not self.model.items:
            return
        path, _ = QFileDialog.getOpenFileName(self, 'โหลด Setting ของหน้า T2B',
                                              self.setting_folder(), 'Excel (*.xlsx)')
        if path:
            self.read_setting(path)

    def read_setting(self, path):
        try:
            settings = read_scales(path)
        except SettingError as exc:
            self.log(f'โหลด Setting ไม่ได้ · {path} · {exc}', 'warn')
            QMessageBox.warning(self, 'โหลด Setting ไม่ได้', f'{exc}\n\n{path}')
            return False
        self.settings.setValue('setting_folder', os.path.dirname(path))
        ticked, scaled, missing, unknown = self.model.restore(settings)
        self.log(f'โหลด Setting จาก {os.path.basename(path)} · เลือก {len(ticked)} ข้อ'
                 + (f': {", ".join(ticked)}' if ticked else '') + f' · ตั้งสเกลตามไฟล์ {len(scaled)} ข้อ',
                 'ok')
        notes = []  # (for the log: every id, for the message box: the first few)
        if missing:
            head = f'ไม่พบในรายการข้อ SA / Loop SA ของโปรเจกต์นี้ {len(missing)} ข้อ: '
            notes.append((head + ', '.join(missing), head + listed(missing)))
        if unknown:
            head = f'ไม่รู้จักสเกลในไฟล์ {len(unknown)} ข้อ (ใช้สเกลเดิมของข้อนั้น): '
            notes.append((head + ', '.join(unknown), head + listed(unknown)))
        if not settings:
            notes.append(('ไฟล์นี้ไม่มีแถวข้อมูลใต้หัวคอลัมน์',) * 2)
        for full, _ in notes:
            self.log(f'โหลด Setting · {full}', 'warn')
        if notes:
            QMessageBox.information(self, 'โหลด Setting',
                                    f'เลือก {len(ticked)} ข้อ · ตั้งสเกลตามไฟล์ {len(scaled)} ข้อ\n\n'
                                    + '\n'.join(f'• {short}' for _, short in notes))
        if ticked:
            row = next(row for row, item in enumerate(self.model.items) if item.id == ticked[0])
            shown = self.proxy.mapFromSource(self.model.index(row, COL_ID))
            if shown.isValid():  # not hidden by the search box or a filter
                self.table.scrollTo(shown)
        return True

    def toggle_current(self):
        index = self.table.currentIndex()
        if index.isValid():
            self.model.toggle(self.proxy.mapToSource(index).row())

    def mark_visible(self, checked):
        if checked:
            rows = [self.proxy.mapToSource(self.proxy.index(r, 0)).row()
                    for r in range(self.proxy.rowCount())]
        else:
            rows = range(self.model.rowCount())
        self.model.set_checked(rows, checked)

    def update_selection(self):
        ids = self.model.selected_ids()
        self.selected_info.setText(f'เลือกแล้ว {len(ids)} ข้อ')
        self.selected_info.setVisible(bool(ids))
        self.selected_info.setToolTip(', '.join(
            f'{item_id} ({MODES[key].name})' if key != DEFAULT_MODE else item_id
            for item_id, key in self.model.selected_modes().items()))
        self.run_button.setText(f'รัน Box + Mean · {len(ids)} ข้อ' if ids else 'รัน Box + Mean')
        if not ids:
            self.alike_asked.clear()  # nothing is ticked: the offers start again
        can_run = bool(ids and self.project and self.task is None)
        self.run_button.setEnabled(can_run)
        self.run_action.setEnabled(can_run)
        self.set_can_queue(can_run)
        idle_with_items = bool(self.model.items) and self.task is None
        self.codes_button.setEnabled(idle_with_items and bool(self.project))
        self.codes_action.setEnabled(idle_with_items and bool(self.project))
        self.select_visible.setEnabled(idle_with_items)
        self.clear_selection.setEnabled(idle_with_items and bool(ids))
        for control in self.setting_controls():
            control.setEnabled(idle_with_items)
        if self.proxy.kind == 'checked':
            self.proxy.refresh()
            self.update_counts()

    def queue_rows(self):
        labels = {item.id: item.label for item in self.model.items}
        return [(item_id, key, labels.get(item_id, ''))
                for item_id, key in self.model.selected_modes().items()]

    def queued(self):
        self.model.set_checked(range(self.model.rowCount()), False)

    def scan(self):
        if self.task is not None:
            return
        self.project = ''
        self.project_name = ''
        self.model.set_items([])
        self.update_counts()
        self.show_empty('กำลังอ่านรายการข้อ…',
                        'อ่านจาก Lychee เบื้องหลัง · หน้าต่าง Lychee จะถูกซ่อนไว้นอกจอชั่วคราว '
                        'แล้วคืนตำแหน่งเดิมเมื่ออ่านเสร็จ ใช้เวลาไม่กี่วินาที')
        self.set_state('busy', 'กำลังเชื่อมต่อ…')
        self.log('เริ่มเชื่อมต่อ Lychee', 'step')
        def work(lychee, job):
            _, _, built, codes = lychee.scan(found=job.found.emit)
            job.scanned.emit(built)
            job.coded.emit(codes)

        self.start(Job(self.timing(), work), 'กำลังอ่านรายการข้อจาก Lychee (เบื้องหลัง)',
                   'Lychee ถูกซ่อนไว้นอกจอชั่วคราว อ่านรายการข้อ สถานะ BOX และรหัสคะแนนพร้อมกัน '
                   f'· {BG_NOTE}')

    def reread_codes(self):
        if not self.project or not self.model.items or self.task is not None:
            return
        ids = [item.id for item in self.model.items]
        self.log(f'อ่านรหัสคะแนนใหม่ทุกข้อ · {len(ids)} ข้อ', 'step')
        self.set_state('busy', 'กำลังอ่านรหัสคะแนน')
        project = self.project
        self.start(Job(self.timing(), lambda lychee, job: lychee.read_codes(
                       ids, project, job.coded.emit, job.report)),
                   'กำลังอ่านรหัสคะแนนจาก Lychee',
                   f'Lychee อยู่นอกจอ · {BG_NOTE}')

    def saved_codes(self):
        """{project: {item id: [first, last, count, detail]}} remembered from earlier reads."""
        try:
            saved = json.loads(self.settings.value('codes', '{}') or '{}')
        except (TypeError, ValueError):
            return {}
        return saved if isinstance(saved, dict) else {}

    def code_read(self, results):
        """{item id: CodeRange or the reason it could not be read}, all items at once."""
        self.model.set_codes(results)
        for item_id, codes in results.items():
            if isinstance(codes, str):
                self.log(f'{item_id} · อ่านรหัสคะแนนไม่ได้: {codes}', 'warn')
        read = {item_id: [c.first, c.last, c.count, c.detail]
                for item_id, c in results.items() if isinstance(c, CodeRange)}
        self.log(f'อ่านรหัสแรกและรหัสสุดท้ายได้ {len(read)} จาก {len(results)} ข้อ',
                 'ok' if len(read) == len(results) else 'warn')
        saved = self.saved_codes()
        project = saved.pop(self.project, {})  # re-inserted last: the most recent project
        project.update(read)
        saved[self.project] = project
        for old in list(saved)[:-CODE_PROJECTS]:
            del saved[old]
        self.settings.setValue('codes', json.dumps(saved, ensure_ascii=False))

    def start_run(self):
        selected = self.model.selected_ids()
        if not self.project or not selected or self.task is not None:
            return
        modes = self.model.selected_modes()
        self.log(f'เริ่มรัน Box + Mean · {len(selected)} ข้อ: {", ".join(selected)}', 'step')
        for key, mode in MODES.items():
            ids = [item_id for item_id, chosen in modes.items() if chosen == key]
            if ids and key != DEFAULT_MODE:
                self.log(f'{mode.name} ({mode.detail}): {", ".join(ids)}', 'muted')
        self.set_state('busy', 'กำลังทำงานกับ Lychee')
        hidden = self.view == 'bg'
        self.log('การแสดงผล: BG · ซ่อน Lychee ระหว่างรัน' if hidden
                 else 'การแสดงผล: Preview · แสดง Lychee ตามปกติ', 'muted')
        detail = VIEW_NOTES[hidden]
        project = self.project

        def work(lychee, job):
            job.completed.emit(*lychee.run(selected, project, job.report, modes=modes,
                                           hidden=hidden))

        self.drop_report()
        self.start(Job(self.timing(), work), 'เตรียมเริ่มรัน', detail)

    def show_ready(self):
        if not self.project:
            self.set_activity('idle', self.stage.text())
            return
        self.set_state('ok', self.connected_text())
        built = sum(1 for kind, _ in self.model.status.values() if kind == 'done')
        unread = [item.id for item in self.model.items
                  if not isinstance(self.model.codes.get(item.id), CodeRange)]
        self.set_activity('ok', 'พร้อมทำงาน · เลือกข้อ แล้วกด “รัน Box + Mean” หรือ “เพิ่มเข้าคิว”',
                          f'โปรเจกต์ {self.project_name} · {self.model.rowCount()} ข้อ'
                          + (f' · มี BOX แล้ว {built} ข้อ' if built else '')
                          + (f' · ยังไม่มีรหัสคะแนน {len(unread)} ข้อ (กด “อ่านรหัสใหม่”)' if unread else ''))
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.percent_label.setText('')

    def load_items(self, project, items):
        """The items are shown as soon as they are read; the BOX check follows (mark_built)."""
        self.project = project
        self.project_name = project.partition('<')[2].rstrip('>') or project
        self.model.set_items(items, self.saved_directions().get(project, {}))
        self.alike_asked.clear()
        cached = self.saved_codes().get(project, {})
        self.model.set_codes({item_id: CodeRange(*value) for item_id, value in cached.items()
                              if isinstance(value, list) and len(value) == 4})
        self.apply_search()
        if items:
            self.stack.setCurrentIndex(1)
        else:
            self.show_empty('ไม่พบข้อ SA หรือ Loop SA', 'ตรวจโปรเจกต์ใน Lychee แล้วกดเชื่อมต่ออีกครั้ง')
        self.stage.setText('กำลังตรวจข้อที่มี BOX อยู่แล้ว…')
        self.log(f'อ่านข้อ SA และ Loop SA ได้ {len(items)} ข้อ จาก {self.project_name} · '
                 'ระบบตรวจสเกลเมื่อเริ่มรัน', 'ok')

    def mark_built(self, built):
        self.model.set_status({item_id: ('done', f'{item_id}BOX มีอยู่ในโปรเจกต์แล้ว · '
                                         'ถ้าต้องการสร้างใหม่ ให้ลบ BOX เดิมใน Lychee ก่อน')
                               for item_id in built})
        self.set_state('ok', self.connected_text())
        if built:
            self.log(f'มี BOX อยู่แล้ว {len(built)} ข้อ: {", ".join(built)} · ข้อเหล่านี้จะถูกข้ามเมื่อรัน',
                     'muted')
        self.sync_queue()

    def show_result(self, finished, skipped, weighted=()):
        """`finished`: xxBOX items built; `weighted`: (item id, what was done) for the items
        whose mode only sets the Weight; `skipped`: (item id, reason)."""
        status = {}
        for target in finished:
            item_id = target[:-3] if target.upper().endswith('BOX') else target
            status[item_id] = ('ok', f'สร้าง {target} แล้ว')
        for item_id, text in weighted:
            status[item_id] = ('ok', text)
            self.log(f'{item_id} · {text}', 'ok')
        for item_id, reason in skipped:
            status[item_id] = ('skip', reason)
            self.log(f'ข้าม {item_id} · {reason}', 'warn')
        self.model.set_status(status)
        self.keep_report(self.report_rows(status))
        self.bar.setRange(0, 100)
        self.set_state('ok', self.connected_text())
        weight_note = f'ตั้ง Weight {len(weighted)} ข้อ' if weighted else ''
        skip_note = f'ข้าม {len(skipped)} ข้อ' if skipped else ''
        if finished:
            # Lychee's own "Succeeded" message is left open in front for the user's OK; a
            # message box here would cover it, so the result goes to the log and the table.
            self.bar.setValue(100)
            self.log_finished(' · '.join(filter(None, (
                f'Update Data สำเร็จ · สร้าง {len(finished)} ข้อ: {", ".join(finished)}',
                weight_note, skip_note))))
            self.show_finished(f'เสร็จแล้ว · สร้าง {len(finished)} ข้อ · {PRESS_OK}',
                               ' · '.join(filter(None, (", ".join(finished), weight_note, skip_note))))
            return
        if weighted:
            # Weight-only modes end at Item Definition: no Box, so no Update Data to confirm.
            self.bar.setValue(100)
            self.log_finished(' · '.join(filter(None, (f'ตั้ง Weight {len(weighted)} ข้อ', skip_note))),
                              press_ok=False)
            self.show_finished(f'เสร็จแล้ว · ตั้ง Weight {len(weighted)} ข้อ',
                               ' · '.join(filter(None, (
                                   ', '.join(item_id for item_id, _ in weighted), skip_note,
                                   'ดูเหตุผลที่ข้ามในคอลัมน์ “ผลล่าสุด”' if skipped else ''))))
            # Lychee shows nothing at the end of these modes, so the result is said here.
            QMessageBox.information(self, 'ตั้ง Weight เสร็จแล้ว', weight_summary(weighted, skipped))
            return
        message = 'ไม่มีข้อที่ต้องสร้างใหม่'
        self.log(message, 'warn')
        self.bar.setValue(0)
        self.set_activity('ok', message, f'ข้าม {len(skipped)} ข้อ · ดูเหตุผลในคอลัมน์ “ผลล่าสุด”'
                          if skipped else '')
        detail = message
        if skipped:
            lines = [f'• {item_id}: {reason}' for item_id, reason in skipped[:8]]
            if len(skipped) > 8:
                lines.append(f'• และอีก {len(skipped) - 8} ข้อ ดูในคอลัมน์ “ผลล่าสุด”')
            detail += f'\n\nข้าม {len(skipped)} ข้อ\n' + '\n'.join(lines)
            if any('มีอยู่แล้ว' in reason for _, reason in skipped):
                detail += ('\n\nข้อที่มี BOX อยู่แล้วคือข้อที่สร้างเสร็จจากรอบก่อน '
                           'ถ้าต้องการสร้างใหม่ ให้ลบ BOX เดิมใน Lychee แล้วกดเชื่อมต่ออีกครั้ง')
        QMessageBox.information(self, 'ผลการรัน Lychee', detail)


class Home(QWidget):
    """The start menu: choose the work, then its screen opens. The screens are made once and
    kept (their items, ticks and connection stay while another screen is on show); the work
    queue is shared by all of them. A screen's เมนู button comes back here."""
    SCREENS = {'t2b': Studio, 'numeric': NumericStudio, 'queue': QueueStudio}

    def __init__(self):
        super().__init__()
        self.work = None    # the screen on show
        self.screens = {}   # key -> the screen, once it has been opened
        # Kept in the program's settings: the queue of the last session is back at the start.
        self.queue = WorkQueue(self, store=QSettings(APP_ID, APP_ID))
        self.setWindowTitle(f'{APP_NAME} {VERSION}')
        self.setObjectName('Home')  # the style sheet paints its background
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setWindowIcon(logo_icon())
        outer = QVBoxLayout(self)
        outer.setContentsMargins(34, 28, 34, 24)
        outer.setSpacing(10)
        logo = QLabel(alignment=Qt.AlignmentFlag.AlignCenter)
        logo.setPixmap(logo_pixmap(56))
        outer.addWidget(logo)
        outer.addWidget(QLabel(APP_NAME, objectName='HomeTitle',
                               alignment=Qt.AlignmentFlag.AlignCenter))
        outer.addWidget(QLabel('เลือกงานที่จะทำ', objectName='Muted',
                               alignment=Qt.AlignmentFlag.AlignCenter))
        outer.addSpacing(8)
        self.details, self.cards = {}, []
        for number, title, detail, key in (
                ('1', 'ทำ T2B โค้ด', 'สร้าง Box และตั้ง Mean ให้ข้อ SA / Loop SA', 't2b'),
                ('2', 'แตก Code ข้อ Numeric',
                 'ใส่ Type (ปี, บาท, คน) แล้วสร้างข้อใหม่จากค่าที่มีคนตอบ', 'numeric'),
                ('3', 'คิวงาน', QUEUE_HINT, 'queue')):
            outer.addWidget(self.card(number, title, detail, key))
        outer.addSpacing(6)
        outer.addWidget(QLabel(f'เวอร์ชัน {VERSION} · กด 1, 2 หรือ 3 เพื่อเลือก', objectName='Muted',
                               alignment=Qt.AlignmentFlag.AlignCenter))
        self.show_queue()
        self.setFixedSize(self.sizeHint().expandedTo(QSize(520, 0)))
        self.queue.changed.connect(self.show_queue)

    def card(self, number, title, detail, key):
        button = QPushButton(objectName='HomeCard')
        button.setCursor(Qt.CursorShape.PointingHandCursor)
        button.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        row = QHBoxLayout(button)
        row.setContentsMargins(18, 14, 18, 14)
        row.setSpacing(16)
        row.addWidget(QLabel(number, objectName='HomeNumber', alignment=Qt.AlignmentFlag.AlignCenter))
        texts = QVBoxLayout()
        texts.setSpacing(2)
        texts.addWidget(QLabel(title, objectName='HomeCardTitle'))
        self.details[key] = QLabel(detail, objectName='Muted', wordWrap=True)
        texts.addWidget(self.details[key])
        row.addLayout(texts, 1)
        for label in button.findChildren(QLabel):  # clicks go to the card
            label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        button.setMinimumHeight(row.sizeHint().height())
        self.cards.append(button)
        button.clicked.connect(lambda: self.open(key))
        QShortcut(QKeySequence(number), self, activated=button.click)
        return button

    def rescale(self):
        """The size of the text changed (มุมมอง > ขนาดตัวอักษรและแถว): the window fits it again."""
        for button in self.cards:  # as tall as its texts need at the width it has
            row = button.layout()
            button.setMinimumHeight(row.totalHeightForWidth(button.width()) if row.hasHeightForWidth()
                                    else row.sizeHint().height())
        self.setMinimumSize(0, 0)
        self.setMaximumSize(16777215, 16777215)
        self.layout().invalidate()
        self.setFixedSize(self.sizeHint().expandedTo(QSize(520, 0)))

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self.rescale)  # the size may have been changed while it was hidden

    def show_queue(self):
        counts = self.queue.counts()
        parts = [f'{text} {counts[key]} ข้อ' for key, text in (('wait', 'รอรัน'), ('saved', 'รอ Update Data'))
                 if counts[key]]
        self.details['queue'].setText(
            ' · '.join([*parts, f'โปรเจกต์ {self.queue.project_name}']) if parts else QUEUE_HINT)

    def open(self, key):
        """Show the screen `key`, in place of the start menu or of the screen on show."""
        previous = self.work
        if previous is not None and previous.task is not None:
            return  # it is working with Lychee and stays
        target = self.screens.get(key)
        if target is None:
            target = self.screens[key] = self.SCREENS[key](home=self.back, queue=self.queue,
                                                          go=self.open)
        if target is previous:
            return
        small = QGuiApplication.primaryScreen().availableGeometry().height() < 900
        if previous is not None:  # the next screen takes the window's place and size
            previous.leave()
            target.restoreGeometry(previous.saveGeometry())
            target.show()
            previous.hide()
        elif target.settings.value('geometry') is None and small:
            target.showMaximized()  # first start on a laptop-size screen: use all of it
        else:
            geometry = target.settings.value('geometry')
            if geometry is not None:
                target.restoreGeometry(geometry)  # where the last screen was left
            target.show()
        self.work = target
        target.entered()
        self.hide()

    def back(self):
        screen = self.work
        if screen is not None and screen.task is not None:
            return  # the screen is still working and stays
        self.show()  # first, so the program always has a window on show
        if screen is not None:
            screen.leave()
            screen.hide()
        self.work = None
        self.raise_()
        self.activateWindow()

    def closeEvent(self, event):
        if confirm_leaving_queue(self, self.queue):
            event.accept()
        else:
            event.ignore()


def main():
    # One window at a time: two would share the kept queue and could both run it in Lychee.
    if claim(f'Local\\{APP_ID}.one-window') is None:
        if not show_other(f'{APP_NAME} '):
            ctypes.windll.user32.MessageBoxW(None, ALREADY_OPEN, APP_NAME, 0x40)
        return 0
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(f'{APP_ID}.{VERSION}')
    except (AttributeError, OSError):
        pass
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(VERSION)
    app.setStyle('Fusion')
    apply_palette(app)
    set_size(QSettings(APP_ID, APP_ID).value('ui_size', DEFAULT_SIZE))
    app.setStyleSheet(style())
    home = Home()
    home.show()
    return app.exec()


if __name__ == '__main__':
    raise SystemExit(main())

# ============================== THE TESTS ==============================
# Run with --test. The program never imports these sections.

# ====== MODULE: test_data ======
"""The .xlsx files the tests read (both were saved by Excel itself), kept here as base64
and written to a temporary folder for the tests that read them; the folder is removed when
the tests end."""
import atexit
import base64
import os
import shutil
import tempfile

FILES = {
    'setting_from_excel.xlsx': (
        'UEsDBBQAAAAIAAAAIQASGN7dUgEAABgFAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbMVUS08CMRC+m/gfNr2S3QIHYwwLBx9H'
        'JRF/QN3Osg3dtukMCP/e2YLGGIQQSLxss53v1cd0NFm3NltBRONdKQZFX2TgKq+Nm5fibfaU34oMSTmtrHdQig2gmIyvr0az'
        'TQDMmO2wFA1RuJMSqwZahYUP4LhS+9gq4t84l0FVCzUHOez3b2TlHYGjnDoNMR49QK2WlrLHNU9vk0SwKLL7LbDzKoUKwZpK'
        'EdflyulfLvnOoWBmwmBjAvYYIOReh67yt8GO98JbE42GbKoiPauWUXJt5YePi3fvF8VhkT0pfV2bCrSvli1TCgwRlMYGgFpb'
        'pLFolXG94/4JjDINgwsH+dY/Mcfwn3IQ3zvYfs/fiiRzxBBpYwEvffxJ9JhzoyLoV4rcoRcP8FP7UA7mT6MPyJ0c4fQQX63a'
        'sfPAQhDJHF75tyNLn71q6F4BDXqPt0zv2vgTUEsDBBQAAAAIAAAAIQC1VTAj6wAAAEwCAAALAAAAX3JlbHMvLnJlbHOtks1q'
        'wzAMgO+DvYPRvVHawRijTi9j0NsY2QNotvJDEsvYbpe+/bzD2AJd6WFHy9KnT0Lb3TyN6sgh9uI0rIsSFDsjtnethrf6efUA'
        'KiZylkZxrOHEEXbV7c32lUdKuSh2vY8qU1zU0KXkHxGj6XiiWIhnl38aCROl/AwtejIDtYybsrzH8JsB1YKp9lZD2Ns7UPXJ'
        '8zVsaZre8JOYw8QunWmBPCd2lu3Kh1wfUp+nUTWFlpMGK+YlhyOS90VGA5432lxv9Pe0OHEiS4nQSODLPl8Zl4TW/7miZcaP'
        'zTzih4ThXWT4dsHFDVSfUEsDBBQAAAAIAAAAIQD9acO0zwIAAHoGAAAPAAAAeGwvd29ya2Jvb2sueG1srVRLbtswEN0X6B0E'
        '7h2JsiPZQuzAsWPUQBsEbT4bAQVN0RYRSVRJKnYQZNVVe4LeoBdoAec2PkqHsuVPnEWaVrApDYd682bmjY6OZ2li3TKpuMja'
        'CB84yGIZFRHPJm10eTGoNZGlNMkikoiMtdEdU+i48/bN0VTIm5EQNxYAZKqNYq3zwLYVjVlK1IHIWQaesZAp0WDKia1yyUik'
        'YsZ0mtiu43h2SniGlgiBfAmGGI85ZX1Bi5RlegkiWUI00Fcxz1WFltKXwKVE3hR5jYo0B4gRT7i+K0GRldJgOMmEJKME0p7h'
        'Q2sm4efBHzuwuFUkcO2FSjmVQomxPgDoFem9/LFjY7xTgtl+DV6G1IAi3HLTww2U90osb43lbcCw889o2NnAua9EO1yjuahz'
        'NOYJu1pK1yJ5fkZS06kEWQlR+jTimkVt5IMppmxnQxb5ScETMNwWdn1kd9ZyPpdWxMakSPQFEKvgYTI8r+UempMgjG6imcyI'
        'Zj2RadDhf9Jcid2LBaRufWRfCi6ZKqUHHlgJDchInRMdW4VM2qgXhJcK+IVRToEEk2E3z/tEk/C9oCQJL1iahzQhRcRCFWLP'
        'b7puy3ExxqGikmga5yQKVSy0CrfETPaz+As5E2pqZK8TWT4/LRjkI4OqledaWvA87L+Htn0it9BEkEq0mvEhdKn5+b6H/YHf'
        'OunWcGvQrTUGXb/Wcnt+rdnv1eunTafZqDsPyAxoQAUpdLzqnMFso4b/jOsDmVUe7AQFjzbx753VVXtmqa4Hk6nRzBVnU7WR'
        'kDGt2TXPIjFtoxp2IZu7XXNaWtc80jFo0PHr6713jE9iYAxd8szASNcwe8KovyQzgKtcdhjZW5TK7lR3KysH5AzKKjmFz7rZ'
        'NOXFMBGBCSKHETYQ28cX85+L+a/F/Mdi/nvx+HUx/754/Lb1srv1slvGr4KCBimMk7mZg07prIrU+QNQSwMEFAAAAAgAAAAh'
        'AEqppmHwAAAARwMAABoAAAB4bC9fcmVscy93b3JrYm9vay54bWwucmVsc72STUvEMBCG74L/Iczdpq0fiGy6FxH2qusPCM20'
        'KdsmITN+9N8bKrpbWIqH4im8E+aZh2E228+hF+8YqfNOQZHlINDV3nSuVfC6f7q6B0GsndG9d6hgRIJtdXmxecZec2oi2wUS'
        'ieJIgWUOD1JSbXHQlPmALv00Pg6aU4ytDLo+6BZlmed3Mp4yoJoxxc4oiDtzDWI/BvwL2zdNV+Ojr98GdHxmhOTUiwmoY4us'
        'YIrfxSJLMJDnHco1HT58PJBF5KPHb4nk9JRLMsU/yyxu5nZNGbI6onnhmI6PjkKz8pLMzaoyPPZ4ajHln/Fydv7VF1BLAwQU'
        'AAAACAAAACEAg/aE/MUCAAC5CAAAGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQxLnhtbJ2WW2/aMBTH3yftO1h+h9xpiYCqK6pW'
        'aZOqdZdn4zhgNYkj29w27bvv2Lk0JKytiCByfM75n9+xTwyzm0OeoR2Tiotijr2xixErqEh4sZ7jH9/vR9cYKU2KhGSiYHN8'
        'ZArfLD5+mO2FfFYbxjQChULN8UbrMnYcRTcsJ2osSlaAJRUyJxoe5dpRpWQksUF55viuO3FywgtcKcTyPRoiTTllS0G3OSt0'
        'JSJZRjTwqw0vVaOW0/fI5UQ+b8sRFXkJEiuecX20ohjlNH5YF0KSVQZ1H7yQUHSQ8PHhGzRp7PwgU86pFEqkegzKNfOw/Kkz'
        'dQhtlYb1v0vGC2EBdtxs4IuUf6FW1Gr5L2LBhWKTVswsl4y3PJnjP259jeDrjZpRdWuuv3gxSzjssAlGkqVzfOvFywl2FjOb'
        '4Cdne9UZI01WTyxjVDPI4WFk2nMlxLMxPsCUC4olKRg6PpWwydZHi/ILS/UdyzLQh4IJ1XzHHolp9JXQWuTGbl8ADVOpFL9Z'
        'YRlsKsNW9p3B6rRY3XGDe2/b71GihKVkm+lvYv+Z8fXGMIVjP4KlMj0VJ8clUxSaHODNNAhTkSl7RzkvbAk5OVTl8kRvYAR9'
        'S7cKWH7VE3VYFeDXAX4bMHFfDQjqgKANmL7qH9b+4RtETlWJXY8l0WQxk2KPpC1FwZLCceLFIGIX5b8rAolNzK0JqjZ0jhXM'
        '7hbuzNmZLLXHp6GHd+pxN/TwTz2WQ4+g9XAAv63Bv6QG36r7HfWwV0PXFvXouzZv2gPvGifnkYNLkIMB8lUPOejYrnvIXVuf'
        'OHibOLyEOBwQe/1OCbvGfpOEZ5lPuKJLuKIhV6/77qJzXbuMuv3qnieanBK9TjLpCvaznRj9Xjan8zKXZM2+ErnmhUIZHIom'
        'yRVGsjrl7BjOXjuCCqrDs3nawG8Ik+YJuiAVQjcP5tho/3Qs/gFQSwMEFAAAAAgAAAAhAMn/X7EeAgAAawYAABgAAAB4bC93'
        'b3Jrc2hlZXRzL3NoZWV0Mi54bWydld2LozAQwN8P7n8IeW+j9mtX1KVQltuHg+O4j+c0Rg01RpL0i+P+95vE1i1rD4pidCZx'
        'fjPJzGDycpI1OnBthGpSHE4DjHjDVC6aMsU/f7xOnjAyljY5rVXDU3zmBr9knz8lR6V3puLcIiA0JsWVtW1MiGEVl9RMVcsb'
        'WCmUltSCqktiWs1p7o1kTaIgWBJJRYM7QqwfYaiiEIxvFNtL3tgOonlNLcRvKtGaK02yR3CS6t2+nTAlW0BsRS3s2UMxkix+'
        'Kxul6baGfZ/COWXopOGOYMyubvz8wJMUTCujCjsF8iXm4fafyTOhrCcN9/8QJpzDARyES+A7KhrJWvSs6B02Gwlb9jB3XDre'
        'izzFf4LLNYERTjop7NT++ouzJBeQYWeMNC9SvA7j9QqTLPEOfgl+NDcycuW4VWrnlDdwE7hPyeDbV5/7bxrlvKD72n5Xxy9c'
        'lJWF2p9PowXE6RIa5+cNNwwqDEhuGmBM1cY/kRSuVaBC6Mm/jyK3FUgBNA/bG6vk78uMD6Iz9O431NIs0eqItLc0LXWtE8Yg'
        '+xj+GwB4djZrZ+RNYcHA7CELZwk5ODcwgNzjozH4yOOjW/z8Pn42Bj8b4hf38fMx+PkQv7yPX4zBL4b41X38cgx+ecGTD7DV'
        'GNhqGOvTh1jJTUm2tORfqS5FY1DNC08DhO5aw8tWtV4C11tlocivWgVdz7XTIL2FUvaquI30v4nsH1BLAwQUAAAACAAAACEA'
        'wRcQvpIGAADGIAAAEwAAAHhsL3RoZW1lL3RoZW1lMS54bWztWc1v2zYUvw/Y/yDo7kq2JX8EdQpbtvuVNEHjduiRlmmLMSUa'
        'JJXEKAoM7WmXAQO6YZcBu+0wDCuwAit22R8ToMXW/RF7kr9Em2qTNi06LA5gk9TvPf743uPji3j12klIjSPMBWFRwyxesU0D'
        'Rz4bkGjUMO/1uoWaaQiJogGiLMINc4qFeW3788+uoi0Z4BAbIB+JLdQwAyknW5YlfBhG4gqb4AieDRkPkYQuH1kDjo5Bb0it'
        'km1XrBCRyDQiFILaveGQ+NjoJSrN7YXyDoWvSIpkwKf8wE9nzEqk2MG4mPyIqfAoN44QbZgwz4Ad9/CJNA2KhIQHDdNOP6a1'
        'fdVaClGZI5uR66afudxcYDAupXJ81F8KOo7rVJpL/aWZ/k1cp9qpdCpLfSkA+T6stKjRWS15zhybAc2aGt3tartcVPAZ/eUN'
        'fNNN/hR8eYV3NvDdrreyYQY0a7obeLdVb7VV/e4KX9nAV+1m26kq+BQUUBKNN9C2Wyl7i9UuIUNGb2jhddfpVktz+AplZaJr'
        'Jh/JvFgL0SHjXQCkzkWSRIacTvAQ+YDzECV9TowdMgog8CYoYgKG7ZLdtcvwnfw5aSv1KNrCKCM9G/LFxlDCxxA+JxPZMG+B'
        'VjMDefnixenj56ePfz998uT08a/zuTflbqBolJV7/dM3//zwpfH3bz++fvqtHi+y+Fe/fPXqjz/fpF4qtL579ur5s5fff/3X'
        'z0818CZH/Sy8R0IsjDv42LjLQligZgLc5+eT6AWIKBIoAKQG2JGBArwzRVSHa2HVhPc5ZAod8Hp8qHA9CHgsiQZ4OwgV4C5j'
        'tMW4djm3k7myy4mjkX5yHmdxdxE60s3trTm4E08g5IlOpRdgheY+BW+jEY6wNJJnbIyxRuwBIYpdd4nPmWBDaTwgRgsRrUl6'
        'pC/1QjdICH6Z6giCqxXb7N43Wozq1LfxkYqEbYGoTiWmihmvo1iiUMsYhTSL3EEy0JE8mHJfMbiQ4OkRpszoDLAQOpk9PlXo'
        '3oYMo3f7Lp2GKpJLMtYhdxBjWWSbjb0AhRMtZxIFWexNMYYQRcY+k1oSTN0hSR/8gKJcd98nWJ5vW9+DDKQPkORJzHVbAjN1'
        'P07pEGGd8iYPleza5EQbHa14pIT2DsYUHaMBxsa9mzo8mzA96VsBZJUbWGebW0iN1aQfYQFlUlLXaBxLhBKyB3jEcvjsTtcS'
        'zxRFIeJ5mu+M1ZDpwCmnTaV71B8rqZTwZNPqSeyJEJ1J636AlLBK+kIfr1MenXePgczhO8jgc8tAYj+zbXqIYn3A9BAUGLp0'
        'CyKxXiTZTqlYrJUbqpt25QZrrd4JSfTW4met7HE/TtnzwQqeiy918lLKeoGTh/sPljVtFEf7GE6Sy6rmsqr5P1Y1eXv5spa5'
        'rGUua5mPVsusyhcr+5Yn1RLmvvIZEkoP5JTiHZEWPgL2/qALg2knFVq+YZoE0JxPp+BGHKVtgzP5BZHBQYAmME0xnWEk5qpH'
        'wpgwAaWTmas7Lb3icJcNZqPF4uKlJggguRqH0msxDoWanI1Wqqu3d0v1aW8ksgTcVOnZSWQmU0mUNSSq5bORKNoXxaKuYVEr'
        'vomFlfEKHE4GSt6Hu86MEYQbhPQg8dNMfuHdC/d0njHVZZc0y6s7F+ZphUQm3FQSmTAM4PBYH75gX9freleXtDSqtQ/ha2sz'
        'N9BI7RnHsOfKLqjx0aRhDuGfJmiGE9AnkkyF6ChqmL6cG/pdMsuEC9lGIpjB0kez9YdEYm5QEkKsZ91AoxW3Yqlqf7rk6van'
        'Zzlr3cl4OMS+zBlZdeHZTIn26XuCkw6LgfRBMDg2+jTmdxEYyq0WEwMOiJBLaw4IzwT3yopr6Wq+FZXLltUWRXQSoPmJkk3m'
        'M3jaXtLJrCNlur4qS2fC/qh7Eafu24XWkmbOAVLNzWIf7pDPsCrrWbnaXFev2W8+Jd7/QMhQq+mplfXU8s6OCywIMtNVcuxW'
        'yvXme54G61FrZerKtLdxq836hxD5bahWYyrF7OXYCZTf3uI+cpYJ0tFFdjmRRsxJw3xou03HK7lewa65nYJTduxCzW2WC03X'
        'LRc7btFut0qPwCgyCIvubO4u/LNPp/NL+3R84+I+XJTaV3wWWiytg61UOL24L5byL+4NApZ5WCl16+V6q1Kol5vdgtNu1Qp1'
        'r9IqtCtetd1te26t3n1kGkcp2GmWPafSqRUqRc8rOBU7oV+rF6pOqdR0qs1ax2k+mtsaVr74XZg35bX9L1BLAwQUAAAACAAA'
        'ACEAz/JXssUCAABpBwAADQAAAHhsL3N0eWxlcy54bWylVd9vmzAQfp+0/8HyOzUQYEkEVMsPpEpbNamZtFcDhlg1NjKmI5v2'
        'v8+GJBC167rsJfad7/vuuzvshLddxcATkQ0VPILOjQ0B4ZnIKS8j+HWXWHMIGoV5jpngJIIH0sDb+P27sFEHRh72hCigKXgT'
        'wb1S9RKhJtuTCjc3oiZcnxRCVlhpU5aoqSXBeWNAFUOubQeowpTDgWFZZW8hqbB8bGsrE1WNFU0po+rQc0FQZcu7kguJU6al'
        'do6HM9A5gXRBJ09Jeu+zPBXNpGhEoW40LxJFQTPyXO4CLRDORibNfB2T4yPbvai9k1cyeUiSJ2rGB+OwEFw1IBMtVxF0Nbcp'
        'dvnIxXeemCM94WNUHDY/wBNm2uNAFIccV2Sw15jRVFLjREPk8Juif8H0S6OxlLGzohkcHHGoR6eI5Ik2wHG/O9R6aFx/ZQNN'
        'H/eX6FLig+P6bwc0gtHcqCjXggkJZJlGMEm2QeIlfU1oAj2T9osuJhUy11flVI7p5eCKQ0YKpeGSlnuzKlEjc6iUHl0c5hSX'
        'gmNmEpwQx42mzQhjD+Y6fSsuuLsC8LZKKnWXR1BfTNPS01YLOm4HmsEw/FO2gXtCO7uKFnTFmf8C7S1GuDPC3T/AAa5rdrhv'
        'q5TIpL/SPaz3mu9zYmkmY72W8A16X0546tK5QX27Llp/9gLzkUfw3oDZhDhtKVOUv9B2zZl3Y8f7U2VepMssmiMnBW6Z2p0P'
        'IzjuP5OctpV7jvpCn4Q6Ro37T+Z7cwKTg3TqU6P6FbSSRvDndvVhsdkmrjW3V3PLmxHfWvirjeV769Vmkyxs117/mryL//Eq'
        '9k+ZnpXjLRumo+Sx2KP4h9EXwYkxyO/7p2VPtS/cwP7oO7aVzGzH8gI8t+bBzLcS33E3gbfa+ok/0e5f+XrayHFG8f5S0Yow'
        'ysml/N3Uq4ekzVeKQKdJoPE/Mv4NUEsDBBQAAAAIAAAAIQA7+JLtogIAAO8FAAAUAAAAeGwvc2hhcmVkU3RyaW5ncy54bWx9'
        'VEFPE0EUvpv4H17mQDQRdsFQBdrlADHBGBMDJuW4aUfYpLtbu1NjbwWb0BJuCliKh9Y0GAyJEpVZj/6SCb/EN2+2UHbRZA+z'
        '37x57/ve+2byi2/9CrzhtcgLgwKbnrIZ8KAUlr1go8Berj2ZfMwgEm5QdithwAuswSO26Ny9k48iAXg2iApsU4jqvGVFpU3u'
        'u9FUWOUB7rwKa74r8Le2YUXVGnfL0Sbnwq9YM7ads3zXCxiUwnogCmxmlkE98F7X+VICPGROPvKcvHBWBPdhZTlvCSdvacjA'
        'Su4qeaHitpJnSm6ruIOLTFDcVHKo43TQVnp7rVHlaaxYLNp2Gly9rX5PyZ+ZwOls3JaSn5WUSr5X8pzW35Q8IuSMkAGtMd13'
        'Jdv0SQrA3y5MVMSCqTWxIRZgwvWrC8BI2L6Kd5Tss3TJ9TRg24+ytJDHV6pxquQhpqdWbiv5i1rZpfRm8YEWJ0T0i5IxgQMV'
        '76WTvpjLlsFjP5T8SAXe6aHFneyUsEXHVL8Lz+s+r3mleSB6XeKDGzsUdED59kdTvxkwMsEoBfy5AAobUMA59axHfjBiB3R8'
        '3EamIViiRb9D+u3rsKzYW4PgsnmcMt1l8xOK0dpPsQysw412E+MxpK3doaXu41FYCsscKN/JaBgniRgt+IBAFNbSBBD/v93/'
        'yVjfA0PTtFRXMOO+4nXV88Okpt5tGS6G4W4yQGPWB0AWxrhDvWzpnXvjzU60JYJpMtrNXc1nZjbJgqTuZ92yTTSH2pj6chk5'
        'R2NkjYiOoXazlxmTXDZ/w3hKWOVC4OuHbI2qa3f0r9oAzxr42Ol0W6PN7u1Ee/qi6URt4orn9+bhaW7OzuWAu1HDx1e1AZOw'
        '7Ao3naCRHWDS0szFm848Wabn16iFD7bzF1BLAQItABQAAAAIAAAAIQASGN7dUgEAABgFAAATAAAAAAAAAAAAAACAAQAAAABb'
        'Q29udGVudF9UeXBlc10ueG1sUEsBAi0AFAAAAAgAAAAhALVVMCPrAAAATAIAAAsAAAAAAAAAAAAAAIABgwEAAF9yZWxzLy5y'
        'ZWxzUEsBAi0AFAAAAAgAAAAhAP1pw7TPAgAAegYAAA8AAAAAAAAAAAAAAIABlwIAAHhsL3dvcmtib29rLnhtbFBLAQItABQA'
        'AAAIAAAAIQBKqaZh8AAAAEcDAAAaAAAAAAAAAAAAAACAAZMFAAB4bC9fcmVscy93b3JrYm9vay54bWwucmVsc1BLAQItABQA'
        'AAAIAAAAIQCD9oT8xQIAALkIAAAYAAAAAAAAAAAAAACAAbsGAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWxQSwECLQAUAAAA'
        'CAAAACEAyf9fsR4CAABrBgAAGAAAAAAAAAAAAAAAgAG2CQAAeGwvd29ya3NoZWV0cy9zaGVldDIueG1sUEsBAi0AFAAAAAgA'
        'AAAhAMEXEL6SBgAAxiAAABMAAAAAAAAAAAAAAIABCgwAAHhsL3RoZW1lL3RoZW1lMS54bWxQSwECLQAUAAAACAAAACEAz/JX'
        'ssUCAABpBwAADQAAAAAAAAAAAAAAgAHNEgAAeGwvc3R5bGVzLnhtbFBLAQItABQAAAAIAAAAIQA7+JLtogIAAO8FAAAUAAAA'
        'AAAAAAAAAACAAb0VAAB4bC9zaGFyZWRTdHJpbmdzLnhtbFBLBQYAAAAACQAJAEkCAACRGAAAAAA='),
    't2b_setting_from_excel.xlsx': (
        'UEsDBBQAAAAIAOhIhV2t3jtwKwEAACoEAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbMVTy05CMRDdm/gPTbeEFlgYY7iw8LFU'
        'E/EDajuX29BXOgPC31sKGmNQYiRx00k755VpO56uvWMryGhjaPhQDDiDoKOxYd7w59ld/5IzJBWMcjFAwzeAfDo5PxvPNgmQ'
        'FXbAhndE6UpK1B14hSImCKXTxuwVlW2ey6T0Qs1BjgaDC6ljIAjUp60Gn4xvoFVLR+x2XY53STI45Ox6B9x6NVyl5KxWVPpy'
        'FcwXl/7eQRRmxWBnE/YKgMuDDtvO9wZ73kMZTbYG2KPKdK98Qcm1k68xL15iXIifRQ6kjG1rNZiol75QBKYMymAHQN6JWoVX'
        'NvSO+1cwylqGJw7yof/LHKN/ykHl3cFu/fsoqswRQ6SNAzz19VfRY86dymCeKJcfevIAn7Xfc8j60ydvUEsDBBQAAAAIAOhI'
        'hV00bwOtswAAACkBAAALAAAAX3JlbHMvLnJlbHONz7EOgjAQBuDdxHdobpeCgzGGwmJMWA0+QC0HNECvaavC29tRjIPj5f77'
        '/lxeztPInui8JiMgS1JgaBQ12nQCbvVldwTmgzSNHMmggAU9lMV2k19xlCEe+V5bz6JivIA+BHvi3KseJ+kTsmjipiU3yRBH'
        '13Er1SA75Ps0PXD3aUCxMlnVCHBVkwGrF4v/2NS2WuGZ1GNCE35UfCWiLF2HQcA88he54U40JBEFXuR89WDxBlBLAwQUAAAA'
        'CADoSIVdUjk00E4CAAAwBQAADwAAAHhsL3dvcmtib29rLnhtbKWU3U7bMBTH7yftHSLfh9imTSFqioC2WqUxIa2Dy8kkbmOR'
        'xJHt0CDE1a62J9gb7AU2qbxNHmXHadOPwQViVuv0+Ni/8z/nOO2fVFnq3HGlhcxDRA4wcngeyVjk8xB9mY7dI+Row/KYpTLn'
        'IbrnGp0M3r/rL6S6vZHy1gFArkOUGFMEnqejhGdMH8iC5+CZSZUxA6aae7pQnMU64dxkqUcx9r2MiRytCIF6DUPOZiLiQxmV'
        'Gc/NCqJ4ygzI14kodEvLotfgMqZuy8KNZFYA4kakwtw3UORkUTCZ51KxmxTSrkjXqRR8fPgSDBNtI4HrWahMREpqOTMHgF6L'
        'fpY/wR4heyWontfgdaQOFOFO2B5uUf4bWf6G5W9hBP83jeAtjr6R1t3QKBr0ZyLlV6ur67Ci+MQy26kUOSnTZhQLw+MQ9cCU'
        'C763oMrirBQpGPSY0B7yBpvrfKmcmM9YmZopCGvx8Gb4/jHt2p2VCloRl0Y58Hsy/AgBP7M7CA9JxuvbOQH+0deHw7MRIXg0'
        'djvn3a7b8U877hH1h+55h/hkdH46xnT0iOzVCiLJSpOsY1pmiDq9F1wXrGo9BAeliLfxH/B6uC9M7Xi0edhsrwRf6G3y1nSq'
        'a5HHchEil1DI5n7fXDTWtYhNAtXDvcPN2gcu5gkoJoT4ttWKWmX/KBquxIxhNNOeIm9HUtP09unkTWun9Az+jOyCLS2BPgY2'
        'gJrExB7f3Vovf9XL3/XyZ738Uz99q5c/6qfvO4fpzmHaxG4DRiyN4BLYh92IG2dboMFfUEsDBBQAAAAIAOhIhV1KqaZh8AAA'
        'AEcDAAAaAAAAeGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHO9kk1LxDAQhu+C/yHM3aatH4hsuhcR9qrrDwjNtCnbJiEzfvTf'
        'Gyq6W1iKh+IpvBPmmYdhNtvPoRfvGKnzTkGR5SDQ1d50rlXwun+6ugdBrJ3RvXeoYESCbXV5sXnGXnNqItsFEoniSIFlDg9S'
        'Um1x0JT5gC79ND4OmlOMrQy6PugWZZnndzKeMqCaMcXOKIg7cw1iPwb8C9s3TVfjo6/fBnR8ZoTk1IsJqGOLrGCK38UiSzCQ'
        '5x3KNR0+fDyQReSjx2+J5PSUSzLFP8ssbuZ2TRmyOqJ54ZiOj45Cs/KSzM2qMjz2eGox5Z/xcnb+1RdQSwMEFAAAAAgA6EiF'
        'XebSHw9gBAAAug8AABgAAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWydl9+v2jYUx98n7X+I8tpxg5PwIwioys2qdVqlqr3r'
        'nk1iILpJnNkGLp0mddpDuz3vZY/b1FXa1JdK07j/TbS/ZMcOcIMDXBQEyPH3nOOP7RP/6D+8SWJjQRiPaDow0UXTNEga0DBK'
        'pwPz66vHja5pcIHTEMc0JQNzRbj5cPjpJ/0lZdd8RogwIELKB+ZMiKxnWTyYkQTzC5qRFJQJZQkW8MimFs8YwaFySmLLbjbb'
        'VoKj1Cwi9Ng5MehkEgXEp8E8IakogjASYwH8fBZlfBstCc4Jl2B2Pc8aAU0yCDGO4kisVFDTSILek2lKGR7H0O8b5OLAuGHw'
        'teHnbJtR9ZWWkihglNOJuIDIG+Zq9z3Ls3Cwi1Tt/1lhkAsDsIjkBN6FsmvGau1i2XfBnJrB2rtgcrhYbx6FA/O75ubTgB9q'
        'bEvF3/bzvTnshxHMsHQ2GJkMzEeo5yPXtIZ91cLLiCx5qWwIPH5BYhIIAo0g05D5Oab0WopPoKoJITOcEmP1IoNZVjaCZl+R'
        'ibgkcQwNQI9xIKIFeYZlpo+pEDSRunoDBFRNGH1FUsWgmpJwmW4MqrXDKpe3uI9V/j1jRkgmeB6L53T5BYmmM8nkXtgtGCuZ'
        'VL1w5RMeQJYDvKyGwAGNufo3kihVXUjwTdHdKBQzKEHiBnMOLN9sKjZuhYO9cbB3Du3mSQdn4+DsHLyT9u7G3r0j6h5ysIqe'
        'qPHwscDDPqNLg6mucBhSWE9QD4KoQTk6ItCw9HkknYoJHZgcahfDZt9ayFY2FqOqBdq3uKxa2PsWftXC2VlYgL/rg12nD7aK'
        'bpeiu1ofylpLYytrncNUTh0qp0LV1aickuZpY1rW3LaGvCceYXbrMLsVZqSng1sW9Uwoizr0nqN9GLpVB7pVhXY06FZZ1JLD'
        'L4tu9zBYuw5YuwqmJd+oXRb1EWvfn5mdOlydKldH4+qURS1vLzsnZrmstZqHobt1oLsVaFtPzW5Z1FLTL4vIOwzm1QHzqmDa'
        '8jfyyqKWm753/yyjZq2lvVkl0xdGaXOn6kvjnnqMrd62g6psbZ1tb0fp6GzoDLZa2wmq7ie2vnSjPdXT2c7YU1CtTQVVdxWn'
        'smGXtwdHfw/21GNs2uZxD1N5ZXf1jQzUA2cGH53cDqzS6SaE/5c4jsLiomIEdJ6qM6guGWKVwXkyjjgcO3Ec0+Uoxul1cTCa'
        '0eXnjFH2lHCOp0RVEllxFQl5ScnXf+W3r/P1D/n63UaBSlnzLl//m68/KOltvv6oCn+owu+q/FE+3v6Yr3/N1z/nt2+V8Rsj'
        'X/+t7JSzDPQ+v/1JGb1XRuD2BsC+VUd03+75LXTsrG+fOOvLK9k8xmgIXfhti/dLvv7nM9mWbPGDAlVVXz43dCtVdciwYf/3'
        '+s8H9gGfB1f26LDfVtn4ykezb+0Q+9b+jFUquLxoTMlTzKYRTHUMlwKZbLCpsOKUr8pw91AleFuKy8P2aQaXKMLkE4zkhFKx'
        'fZDH5t2te/g/UEsDBBQAAAAIAOhIhV1yRjZkaQIAAHAJAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDIueG1snZbbitswEIbv'
        'C30Ho/vEluOcTJIlEJbuRaGUbnutyHIsYllGUk6UvntHymHDyoEgEyUzsueb0eGXM3s5ijraM6W5bOYI9xMUsYbKgjebOXr/'
        '9dqboEgb0hSklg2boxPT6GXx9cvsINVWV4yZCAiNnqPKmDaPY00rJojuy5Y1cKeUShADrtrEulWMFC5I1HGaJKNYEN6gMyFX'
        'zzBkWXLKVpLuBGvMGaJYTQzUryve6itN0Gdwgqjtru1RKVpArHnNzclBUSRo/rZppCLrGsZ9xBmh0VHBJ4U2uKZx/V4mwamS'
        'WpamD+RLzf7wp/E0JvRG8sf/FAZnMAF7bhfwA5UGsoY3VvoBGwTCRjeYnS6V73gxR3+Ty9WDhntnC5/d2/UPLWYFhxW2wZFi'
        '5Rwtcb7EQxQvZi7Db84O+s6O7H5cS7m1zhvkSeyjsffsq1v8HyoqWEl2tfkpD98Y31QGNn/WT4dQqF3RvDitmKawxYBkuwFG'
        'Za3ddyS41QpsEXJ0vwdemAqsBNRDd9pI8efS44o4B7r0K2LIYqbkIVIuUrfEagfnYLsaHhYAmW3M0ga5ULihoXe/GKSzeG/T'
        'QAPyDZ+G4FOHT+/xg278IAQ/8PFZNz4LwWc+ftiNH4bghz5+1I0fheBHPn7cjR+H4Mc+ftKNn4TgJz5+2o2fhuCnHj5LuvE4'
        'CdJV4ifADxKECRf7CR4oFwdJF/vazR5oFweJF/vqzR6oFwfJF1/1G3/GBckV+3rNPh8H8d2x3JIN+07Uhjc6qlnpcCAadX49'
        'ONvI1llAXksDB/3Vq+DVx5T1YJJKKc3VsUO5/Vda/AdQSwMEFAAAAAgA6EiFXcEXEL6SBgAAxiAAABMAAAB4bC90aGVtZS90'
        'aGVtZTEueG1s7VnNb9s2FL8P2P8g6O5KtiV/BHUKW7b7lTRB43bokZZpizElGiSVxCgKDO1plwEDumGXAbvtMAwrsAIrdtkf'
        'E6DF1v0Re5K/RJtqkzYtOiwOYJPU7z3++N7j44t49dpJSI0jzAVhUcMsXrFNA0c+G5Bo1DDv9bqFmmkIiaIBoizCDXOKhXlt'
        '+/PPrqItGeAQGyAfiS3UMAMpJ1uWJXwYRuIKm+AIng0ZD5GELh9ZA46OQW9IrZJtV6wQkcg0IhSC2r3hkPjY6CUqze2F8g6F'
        'r0iKZMCn/MBPZ8xKpNjBuJj8iKnwKDeOEG2YMM+AHffwiTQNioSEBw3TTj+mtX3VWgpRmSObkeumn7ncXGAwLqVyfNRfCjqO'
        '61SaS/2lmf5NXKfaqXQqS30pAPk+rLSo0Vktec4cmwHNmhrd7Wq7XFTwGf3lDXzTTf4UfHmFdzbw3a63smEGNGu6G3i3VW+1'
        'Vf3uCl/ZwFftZtupKvgUFFASjTfQtlspe4vVLiFDRm9o4XXX6VZLc/gKZWWiayYfybxYC9Eh410ApM5FkkSGnE7wEPmA8xAl'
        'fU6MHTIKIPAmKGIChu2S3bXL8J38OWkr9SjawigjPRvyxcZQwscQPicT2TBvgVYzA3n54sXp4+enj38/ffLk9PGv87k35W6g'
        'aJSVe/3TN//88KXx928/vn76rR4vsvhXv3z16o8/36ReKrS+e/bq+bOX33/9189PNfAmR/0svEdCLIw7+Ni4y0JYoGYC3Ofn'
        'k+gFiCgSKACkBtiRgQK8M0VUh2th1YT3OWQKHfB6fKhwPQh4LIkGeDsIFeAuY7TFuHY5t5O5ssuJo5F+ch5ncXcROtLN7a05'
        'uBNPIOSJTqUXYIXmPgVvoxGOsDSSZ2yMsUbsASGKXXeJz5lgQ2k8IEYLEa1JeqQv9UI3SAh+meoIgqsV2+zeN1qM6tS38ZGK'
        'hG2BqE4lpooZr6NYolDLGIU0i9xBMtCRPJhyXzG4kODpEabM6AywEDqZPT5V6N6GDKN3+y6dhiqSSzLWIXcQY1lkm429AIUT'
        'LWcSBVnsTTGGEEXGPpNaEkzdIUkf/ICiXHffJ1ieb1vfgwykD5DkScx1WwIzdT9O6RBhnfImD5Xs2uREGx2teKSE9g7GFB2j'
        'AcbGvZs6PJswPelbAWSVG1hnm1tIjdWkH2EBZVJS12gcS4QSsgd4xHL47E7XEs8URSHieZrvjNWQ6cApp02le9QfK6mU8GTT'
        '6knsiRCdSet+gJSwSvpCH69THp13j4HM4TvI4HPLQGI/s216iGJ9wPQQFBi6dAsisV4k2U6pWKyVG6qbduUGa63eCUn01uJn'
        'rexxP07Z88EKnosvdfJSynqBk4f7D5Y1bRRH+xhOksuq5rKq+T9WNXl7+bKWuaxlLmuZj1bLrMoXK/uWJ9US5r7yGRJKD+SU'
        '4h2RFj4C9v6gC4NpJxVavmGaBNCcT6fgRhylbYMz+QWRwUGAJjBNMZ1hJOaqR8KYMAGlk5mrOy294nCXDWajxeLipSYIILka'
        'h9JrMQ6FmpyNVqqrt3dL9WlvJLIE3FTp2UlkJlNJlDUkquWzkSjaF8WirmFRK76JhZXxChxOBkreh7vOjBGEG4T0IPHTTH7h'
        '3Qv3dJ4x1WWXNMurOxfmaYVEJtxUEpkwDODwWB++YF/X63pXl7Q0qrUP4WtrMzfQSO0Zx7Dnyi6o8dGkYQ7hnyZohhPQJ5JM'
        'hegoapi+nBv6XTLLhAvZRiKYwdJHs/WHRGJuUBJCrGfdQKMVt2Kpan+65Or2p2c5a93JeDjEvswZWXXh2UyJ9ul7gpMOi4H0'
        'QTA4Nvo05ncRGMqtFhMDDoiQS2sOCM8E98qKa+lqvhWVy5bVFkV0EqD5iZJN5jN42l7SyawjZbq+Kktnwv6oexGn7tuF1pJm'
        'zgFSzc1iH+6Qz7Aq61m52lxXr9lvPiXe/0DIUKvpqZX11PLOjgssCDLTVXLsVsr15nueButRa2XqyrS3cavN+ocQ+W2oVmMq'
        'xezl2AmU397iPnKWCdLRRXY5kUbMScN8aLtNxyu5XsGuuZ2CU3bsQs1tlgtN1y0XO27RbrdKj8AoMgiL7mzuLvyzT6fzS/t0'
        'fOPiPlyU2ld8FlosrYOtVDi9uC+W8i/uDQKWeVgpdevleqtSqJeb3YLTbtUKda/SKrQrXrXdbXturd59ZBpHKdhplj2n0qkV'
        'KkXPKzgVO6FfqxeqTqnUdKrNWsdpPprbGla++F2YN+W1/S9QSwMEFAAAAAgA6EiFXc/yV7LFAgAAaQcAAA0AAAB4bC9zdHls'
        'ZXMueG1spVXfb5swEH6ftP/B8js1EGBJBFTLD6RKWzWpmbRXA4ZYNTYypiOb9r/PhiQQteu67CX2ne/77rs77IS3XcXAE5EN'
        'FTyCzo0NAeGZyCkvI/h1l1hzCBqFeY6Z4CSCB9LA2/j9u7BRB0Ye9oQooCl4E8G9UvUSoSbbkwo3N6ImXJ8UQlZYaVOWqKkl'
        'wXljQBVDrm0HqMKUw4FhWWVvIamwfGxrKxNVjRVNKaPq0HNBUGXLu5ILiVOmpXaOhzPQOYF0QSdPSXrvszwVzaRoRKFuNC8S'
        'RUEz8lzuAi0QzkYmzXwdk+Mj272ovZNXMnlIkidqxgfjsBBcNSATLVcRdDW3KXb5yMV3npgjPeFjVBw2P8ATZtrjQBSHHFdk'
        'sNeY0VRS40RD5PCbon/B9EujsZSxs6IZHBxxqEeniOSJNsBxvzvUemhcf2UDTR/3l+hS4oPj+m8HNILR3Kgo14IJCWSZRjBJ'
        'tkHiJX1NaAI9k/aLLiYVMtdX5VSO6eXgikNGCqXhkpZ7sypRI3OolB5dHOYUl4JjZhKcEMeNps0IYw/mOn0rLri7AvC2Sip1'
        'l0dQX0zT0tNWCzpuB5rBMPxTtoF7Qju7ihZ0xZn/Au0tRrgzwt0/wAGua3a4b6uUyKS/0j2s95rvc2JpJmO9lvANel9OeOrS'
        'uUF9uy5af/YC85FH8N6A2YQ4bSlTlL/Qds2Zd2PH+1NlXqTLLJojJwVumdqdDyM47j+TnLaVe476Qp+EOkaN+0/me3MCk4N0'
        '6lOj+hW0kkbw53b1YbHZJq41t1dzy5sR31r4q43le+vVZpMsbNde/5q8i//xKvZPmZ6V4y0bpqPksdij+IfRF8GJMcjv+6dl'
        'T7Uv3MD+6Du2lcxsx/ICPLfmwcy3Et9xN4G32vqJP9HuX/l62shxRvH+UtGKMMrJpfzd1KuHpM1XikCnSaDxPzL+DVBLAwQU'
        'AAAACADoSIVdxRXQyX8DAACYCwAAFAAAAHhsL3NoYXJlZFN0cmluZ3MueG1srVZfS9tQFH8f7Dsc8uSobZponZY2suoGisOh'
        'HcOnEWpmO2zSJVEUfKhO8A8+qls391CLE5SBq3Ome9wnufhJdu9JYpPcqMgseUjO/Z2//Z1zbm54qToPi5ppVQw9L0iptACa'
        'XjJmK/pcXnhdfJEcFMCyVX1WnTd0LS8sa5YwrDx+lLMsG6iubuWFsm3XsqJolcpaVbVSRk3T6ck7w6yqNv0050SrZmrqrFXW'
        'NLs6L8rp9IBYVSu6ACVjQbfzQmZIgAW98mFBG/EEkqDkrIqSs5UxW6vC2GhOtJWcyESumDjbxLkknU3i/CDOGuls0RcO1KkT'
        '54jhGGiVt3GCiFUKip4VJF4CBZNWAkzVpuUBDjDD228Sp432d4lzwRmUeUnYBQ/o4yVhFQ5AnIZbHOIc3hBHPy8JG+UBGV4S'
        'VuEBA7wkrMIBxqcgKV/VvyfkRFEucOpPeUnYIA8Y5CVhFR4wxEvCKjxASseIIuSJgcQwLkq5GAjPESnCIh5CnGPi/CLOZ8oG'
        '0vnIeqmzxTcP5e0BdlgDaP2zQJxTxibnNwo3ELCPtvb8RgwD/L6E6WcgwoRh1Njb30vw6MhQbWzBr9inFyg5RBvB9qZWf6Kf'
        'dfw8ws8mMnuHzy0GBFf1g8gwuKp/oxmx5OkQ2IQZGtMnP4I1v2OuJfQ5I04LbTYATR0jqIEvmAdLeB+FNKd15pvK75pANwUb'
        'GE1epCFDGJE7Wlr4cojvbfbJcsICetXbwIrfEDLk4ZoBQaeB3PdYcOx0A9NCI66Pzhr+cy1kghtKM5IiWxJZq6aW6PKgW8DS'
        'zEVNUAB/kflIQykYSyzYYoGFxWpzhqYb+JwQp8Mixhi3PWJmeqF/JcOU3miVubKNii2fMif3iiY6KO8KyGX9eTggqRekFfkh'
        'AqLjj69Ql7GeeQlk6IN+yISbiv1ZdVcL8zm+r+OYYnC+M9RvH/UvPahvb+bHOUzKkJQgjUk/bLqhOrN1Q91zFU4gH3pupeeT'
        '/y102Hm3xLc696h4T+eB7dr1GKyx7xPPaZ9F7Ss4Ak5xXuz6g4PS/EtgfJz6KbbdEXvOlgmg4jrKd+nA+wNBSzCt2bi6erzW'
        '6q6C5vWygYlleuPUgLn1Dhvx8bkjqo4zcxX1d7Iw+vzl5NtXU5Pjz0eKUa3lmJvI3feo9yatXSqVSvAreYi7JPhc9XjXPRbp'
        'zVr5B1BLAQIUABQAAAAIAOhIhV2t3jtwKwEAACoEAAATAAAAAAAAAAAAAACAAQAAAABbQ29udGVudF9UeXBlc10ueG1sUEsB'
        'AhQAFAAAAAgA6EiFXTRvA62zAAAAKQEAAAsAAAAAAAAAAAAAAIABXAEAAF9yZWxzLy5yZWxzUEsBAhQAFAAAAAgA6EiFXVI5'
        'NNBOAgAAMAUAAA8AAAAAAAAAAAAAAIABOAIAAHhsL3dvcmtib29rLnhtbFBLAQIUABQAAAAIAOhIhV1KqaZh8AAAAEcDAAAa'
        'AAAAAAAAAAAAAACAAbMEAAB4bC9fcmVscy93b3JrYm9vay54bWwucmVsc1BLAQIUABQAAAAIAOhIhV3m0h8PYAQAALoPAAAY'
        'AAAAAAAAAAAAAACAAdsFAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWxQSwECFAAUAAAACADoSIVdckY2ZGkCAABwCQAAGAAA'
        'AAAAAAAAAAAAgAFxCgAAeGwvd29ya3NoZWV0cy9zaGVldDIueG1sUEsBAhQAFAAAAAgA6EiFXcEXEL6SBgAAxiAAABMAAAAA'
        'AAAAAAAAAIABEA0AAHhsL3RoZW1lL3RoZW1lMS54bWxQSwECFAAUAAAACADoSIVdz/JXssUCAABpBwAADQAAAAAAAAAAAAAA'
        'gAHTEwAAeGwvc3R5bGVzLnhtbFBLAQIUABQAAAAIAOhIhV3FFdDJfwMAAJgLAAAUAAAAAAAAAAAAAACAAcMWAAB4bC9zaGFy'
        'ZWRTdHJpbmdzLnhtbFBLBQYAAAAACQAJAEkCAAB0GgAAAAA='),
}
_made = []


def folder():
    """-> a folder whose data\\ holds FILES."""
    if not _made:
        _made.append(tempfile.mkdtemp(prefix='lychee_box_tests_'))
        atexit.register(shutil.rmtree, _made[0], ignore_errors=True)
        os.mkdir(os.path.join(_made[0], 'data'))
        for name, text in FILES.items():
            with open(os.path.join(_made[0], 'data', name), 'wb') as out:
                out.write(base64.b64decode(text))
    return _made[0]

# ====== MODULE: test_clipboard ======
import os
import sys
import tempfile
import unittest

import win32clipboard
import win32con

from clipboard import clipboard_text, open_clipboard, restore_clipboard, snapshot_clipboard


@unittest.skipUnless(sys.platform == 'win32', 'Windows clipboard')
class ClipboardTest(unittest.TestCase):
    def setUp(self):
        self.original = snapshot_clipboard()

    def tearDown(self):
        restore_clipboard(self.original)

    def test_text_and_html_round_trip(self):
        html_format = win32clipboard.RegisterClipboardFormat('HTML Format')
        open_clipboard()
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText('สวัสดี Lychee', win32con.CF_UNICODETEXT)
            win32clipboard.SetClipboardData(html_format, b'<b>x</b>')
        finally:
            win32clipboard.CloseClipboard()
        saved = snapshot_clipboard()
        clipboard_text('overwritten')
        restore_clipboard(saved)
        self.assertEqual(clipboard_text(), 'สวัสดี Lychee')
        open_clipboard()
        try:
            self.assertEqual(win32clipboard.GetClipboardData(html_format), b'<b>x</b>')
        finally:
            win32clipboard.CloseClipboard()

    def test_file_list_round_trip(self):
        with tempfile.NamedTemporaryFile(delete=False) as handle:
            path = handle.name
        try:
            restore_clipboard([(win32con.CF_HDROP, (path,))])
            saved = snapshot_clipboard()
            clipboard_text('overwritten')
            restore_clipboard(saved)
            open_clipboard()
            try:
                self.assertEqual(win32clipboard.GetClipboardData(win32con.CF_HDROP), (path,))
            finally:
                win32clipboard.CloseClipboard()
        finally:
            os.unlink(path)

    def test_empty_clipboard_stays_empty(self):
        restore_clipboard([])
        saved = snapshot_clipboard()
        clipboard_text('marker')
        restore_clipboard(saved)
        self.assertIsNone(clipboard_text())


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_copy_watch ======
"""What a grid of Lychee copied is read without opening the clipboard while Lychee may still
be working on it. Seen live: 'OpenClipboard Failed (CLIPBRD_E_CANT_OPEN)' in a SpreadsheetGear
box while P1_1_C was written; with a WPF copy standing in for Lychee, reading the clipboard
every 20 ms failed 40 of 140 copies and waiting for it to be left alone none of 200."""
import unittest
import warnings
from unittest import mock

import clipboard
from clipboard import COPY_QUIET, CopyWatch

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import Lychee

from errors import WorkflowError  # noqa: E402


class Board:
    """The clipboard as CopyWatch sees it: a sequence number, open or not, and a clock."""

    def __init__(self):
        self.sequence, self.open, self.now = 100, False, 50.0

    def patched(self):
        return mock.patch.multiple(clipboard, clipboard_sequence=lambda: self.sequence,
                                   clipboard_open=lambda: self.open)

    def watch(self, quiet=COPY_QUIET):
        return CopyWatch(quiet, clock=lambda: self.now)


class CopyWatchTests(unittest.TestCase):
    def setUp(self):
        self.board = Board()
        patched = self.board.patched()
        patched.start()
        self.addCleanup(patched.stop)

    def test_nothing_is_ready_before_the_clipboard_changes(self):
        board = self.board
        watch = board.watch()
        board.now += 10
        self.assertFalse(watch.ready())

    def test_ready_once_the_change_has_been_left_alone(self):
        board = self.board
        watch = board.watch()
        board.sequence += 3            # Lychee put its copy on the clipboard
        self.assertFalse(watch.ready())  # just now: not yet
        board.now += COPY_QUIET - .01
        self.assertFalse(watch.ready())
        board.now += .02
        self.assertTrue(watch.ready())

    def test_another_change_or_an_open_clipboard_starts_the_quiet_time_again(self):
        board = self.board
        watch = board.watch()
        board.sequence += 3
        watch.ready()
        board.now += COPY_QUIET - .01
        board.sequence += 2            # the second step of Lychee's copy
        self.assertFalse(watch.ready())
        board.now += COPY_QUIET - .01
        board.open = True              # a program that watches the clipboard is reading it
        self.assertFalse(watch.ready())
        board.open = False
        board.now += COPY_QUIET - .01
        self.assertFalse(watch.ready())
        board.now += .02
        self.assertTrue(watch.ready())

    def test_again_waits_for_the_next_change(self):
        board = self.board
        watch = board.watch()
        board.sequence += 1
        watch.ready()
        board.now += 1
        self.assertTrue(watch.ready())
        watch.again()
        board.now += 1
        self.assertFalse(watch.ready())
        board.sequence += 1
        watch.ready()
        board.now += 1
        self.assertTrue(watch.ready())

    def test_the_quiet_time_is_longer_than_one_retry_of_lychee(self):
        self.assertGreater(COPY_QUIET, .1)  # WPF tries its clipboard step again every 100 ms


class CopyLychee(Lychee):
    """copy() with the keys left out: `script` is what the clipboard does at each poll."""

    copy_quiet = .15

    def __init__(self, board, script):
        super().__init__()
        self.board, self.script, self.sent = board, list(script), []

    def clipboard_shortcut(self, window, key, settle=True):
        self.sent.append(key)

    def sleep(self, seconds):
        self.board.now += seconds
        if self.script:
            self.script.pop(0)(self.board)


def changed(board):
    board.sequence += 1


def idle(board):
    pass


class CopyTests(unittest.TestCase):
    def run_copy(self, script, text, seconds=3):
        board, reads = Board(), []

        def read(value=None):
            self.assertIsNone(value, 'copy() must not write to the clipboard')
            reads.append((round(board.now, 3), board.sequence))
            return text(board) if callable(text) else text

        lychee = CopyLychee(board, script)
        with board.patched(), mock.patch.object(lychee_ui, 'clipboard_text', read), \
                mock.patch.object(clipboard.time, 'monotonic', lambda: board.now), \
                mock.patch.object(lychee_ui.time, 'monotonic', lambda: board.now):
            try:
                return lychee.copy('grid', seconds), reads, lychee
            except WorkflowError as exc:
                return exc, reads, lychee

    def test_the_clipboard_is_read_once_and_only_after_it_was_left_alone(self):
        value, reads, lychee = self.run_copy([changed, changed] + [idle] * 40, 'A\tB\r\n')
        self.assertEqual(value, 'A\tB\r\n')
        self.assertEqual(lychee.sent, ['C'])
        self.assertEqual(len(reads), 1)
        self.assertGreaterEqual(reads[0][0], 50.0 + .04 + CopyLychee.copy_quiet - 1e-6)

    def test_nothing_copied_is_a_timeout_without_one_look_at_the_clipboard(self):
        value, reads, _ = self.run_copy([idle] * 200, 'old text', seconds=1)
        self.assertIsInstance(value, WorkflowError)
        self.assertEqual(reads, [])

    def test_an_empty_copy_is_not_read_again_and_again(self):
        value, reads, _ = self.run_copy([changed] + [idle] * 200, '', seconds=1)
        self.assertIsInstance(value, WorkflowError)
        self.assertEqual(len(reads), 1)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_fill_again ======
"""The rows of Categorize are read back before its OK. Seen in a real run in BG (the 8th of
10 items): the Box names read back were not the ones pasted, and the run stopped without
saying what had been read. Now the message tells it, and the window is cancelled and
written once more before the run gives up."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import FillMismatch, Lychee, fill_fault

from errors import WorkflowError  # noqa: E402
from rules import Item, boxes  # noqa: E402

ANSWERS = ['ไม่ชอบเลย', 'ไม่ค่อยชอบ', 'เฉย ๆ', 'ค่อนข้างชอบ', 'ชอบมาก']


def rows(names=('TB', 'T2B', 'BB', 'B2B'),
         conditions=('QDA_3 = 5', 'QDA_3 = 4|5', 'QDA_3 = 1', 'QDA_3 = 1|2'), answers=ANSWERS):
    """Categorize as it is read back for item QDA_3 (scale 5): the columns as they were
    read live, the Box rows in the order they are written since 1.23.8 (Top before Bottom;
    that order has not been read back from Lychee yet)."""
    table = [[str(n), label, 'Valid', '', f'QDA_3 = {n}', ''] for n, label in enumerate(answers, 1)]
    table += [[str(len(answers) + n), name, 'Valid', '', condition, '']
              for n, (name, condition) in enumerate(zip(names, conditions), 1)]
    return table


class FaultTest(unittest.TestCase):
    def fault(self, saved):
        return fill_fault('QDA_3', saved, ANSWERS, boxes(5), 5)

    def test_the_rows_as_written_have_no_fault(self):
        self.assertIsNone(self.fault(rows()))

    def test_wrong_box_names_are_told_with_what_was_read(self):
        fault = self.fault(rows(names=('', '', 'Bottom 2 Box', 'Top 2 Box')))
        self.assertIn('ลำดับชื่อ Box ที่กรอกไม่ตรง ระบบหยุดก่อนบันทึก', fault)
        self.assertIn('อ่านได้ “(ว่าง), (ว่าง), Bottom 2 Box, Top 2 Box”', fault)
        self.assertIn('ควรเป็น “TB, T2B, BB, B2B”', fault)

    def test_the_bottom_boxes_first_are_a_fault(self):  # the order before 1.23.8
        fault = self.fault(rows(names=('BB', 'B2B', 'TB', 'T2B'),
                                conditions=('QDA_3 = 1', 'QDA_3 = 1|2', 'QDA_3 = 5', 'QDA_3 = 4|5')))
        self.assertIn('ลำดับชื่อ Box ที่กรอกไม่ตรง', fault)
        self.assertIn('อ่านได้ “BB, B2B, TB, T2B” ควรเป็น “TB, T2B, BB, B2B”', fault)

    def test_wrong_conditions_are_told_with_what_was_read(self):
        fault = self.fault(rows(conditions=('QDA_3 = 5', 'QDA_3 = 5', 'QDA_3 = 1', 'QDA_3 = 1|2')))
        self.assertIn('ช่วงคะแนน Box ที่กรอกไม่ตรง', fault)
        self.assertIn('“QDA_3 = 5, QDA_3 = 5, QDA_3 = 1, QDA_3 = 1|2”', fault)

    def test_a_wrong_number_of_rows_is_told_with_the_rows(self):
        fault = self.fault(rows(names=('TB', 'BB'), conditions=('QDA_3 = 5', 'QDA_3 = 1')))
        self.assertIn('อ่านได้ 7 แถว ควรเป็น 9 แถว', fault)
        self.assertIn('TB, BB”', fault)

    def test_answer_rows_out_of_order_are_a_fault(self):
        fault = self.fault(rows(answers=ANSWERS[1:] + ANSWERS[:1]))
        self.assertIn('ลำดับคำตอบเดิมเปลี่ยนไป', fault)

    def test_a_row_still_marked_na_is_a_fault(self):
        saved = rows()
        saved[2][2] = 'NA'
        self.assertEqual(self.fault(saved), 'ยังมีแถว NA อยู่ใน Categorize')


class Again(Lychee):
    """Lychee whose edit_box does what `outcomes` say, one after the other."""

    def __init__(self, outcomes, message=None, editor='Categorize'):
        super().__init__()
        self.outcomes, self.message_open, self.editor = list(outcomes), message, editor
        self.said, self.closed, self.calls = [], [], 0
        self.log = lambda text: self.said.append(text)
        self.warn = lambda text: self.said.append('WARN ' + text)

    def edit_box(self, processing, item, scale, *, low_good=False, resume=False):
        self.calls += 1
        outcome = self.outcomes.pop(0)
        if isinstance(outcome, Exception):
            raise outcome
        return outcome

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        if pattern == lychee_ui.CATEGORIZE:
            return self.editor
        return None

    def dialog(self, parent, titles=None):
        return self.message_open

    def close_quietly(self, window, parent):
        self.closed.append(window)
        self.editor = None

    def wait(self, description, fn, seconds=12, poll=None):
        value = fn()
        if not value:
            raise WorkflowError(description)
        return value


ITEM = Item('QDB_5', 'SA', '', 0, 0)


class AgainTest(unittest.TestCase):
    def test_rows_that_came_back_wrong_are_cancelled_and_written_once_more(self):
        lychee = Again([FillMismatch('ชื่อ Box ไม่ตรง (อ่านได้ “x”)'), True])
        self.assertTrue(lychee.fill_box('Data Processing', ITEM, 5))
        self.assertEqual((lychee.calls, lychee.closed), (2, ['Categorize']))
        self.assertIn('WARN QDB_5 · ชื่อ Box ไม่ตรง (อ่านได้ “x”)', lychee.said[0])
        self.assertIn('กรอกใหม่เอง', lychee.said[0])
        self.assertEqual(lychee.said[1], 'QDB_5BOX · กรอกใหม่สำเร็จ')

    def test_a_first_time_right_is_not_touched(self):
        lychee = Again([True])
        self.assertTrue(lychee.fill_box('Data Processing', ITEM, 5))
        self.assertEqual((lychee.calls, lychee.closed, lychee.said), (1, [], []))

    def test_the_last_mismatch_stops_the_run_with_what_was_read(self):
        lychee = Again([FillMismatch('first'), FillMismatch('second'), FillMismatch('third (อ่านได้ “y”)')])
        real_edit = lychee.edit_box

        def edit_box(*args, **kwargs):
            lychee.editor = 'Categorize'  # every try opens a window of its own
            return real_edit(*args, **kwargs)

        lychee.edit_box = edit_box
        with self.assertRaises(FillMismatch) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertEqual((str(stopped.exception), lychee.calls, lychee.closed),
                         ('third (อ่านได้ “y”)', 3, ['Categorize', 'Categorize']))

    def test_any_other_stop_is_not_tried_again(self):
        lychee = Again([WorkflowError('โครงสร้าง TOPBOX ต่างจากที่คาด'), True])
        with self.assertRaises(WorkflowError):
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertEqual((lychee.calls, lychee.closed), (1, []))

    def test_nothing_is_closed_or_written_with_a_message_of_lychee_open(self):
        lychee = Again([FillMismatch('first'), True], message='a SpreadsheetGear box')
        with self.assertRaises(FillMismatch) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertEqual((str(stopped.exception), lychee.calls, lychee.closed), ('first', 1, []))

    def test_without_a_categorize_window_the_first_fault_stops_the_run(self):
        lychee = Again([FillMismatch('first'), True], editor=None)
        with self.assertRaises(FillMismatch):
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertEqual(lychee.calls, 1)

    def test_a_row_found_done_on_resume_is_passed_on(self):
        lychee = Again([False])
        self.assertFalse(lychee.fill_box('Data Processing', ITEM, 5, resume=True))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_item_model ======
import os
import unittest

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from PyQt6.QtCore import Qt  # noqa: E402
from PyQt6.QtWidgets import QApplication  # noqa: E402

from item_model import (COL_CHECK, COL_DIRECTION, COL_FIRST, COL_LAST, COL_STATUS,  # noqa: E402
                        ItemFilter, ItemModel)
from rules import CodeRange, Item  # noqa: E402

ITEMS = [
    Item('Q1', 'SA', 'Overall satisfaction', 1, 0),
    Item('Q2', 'LOOP(SA)', 'Brand rating', 2, 0),
    Item('Q10', 'SA', 'Brand recommendation', 3, 0),
]


class ItemModelTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.model = ItemModel()
        self.model.set_items(ITEMS)
        self.proxy = ItemFilter()
        self.proxy.setSourceModel(self.model)

    def visible(self):
        return [self.proxy.index(r, 1).data() for r in range(self.proxy.rowCount())]

    def test_search_terms(self):
        self.proxy.set_query('brand')
        self.assertEqual(self.visible(), ['Q2', 'Q10'])
        self.proxy.set_query('brand loop')
        self.assertEqual(self.visible(), ['Q2'])
        self.proxy.set_query('q1, q2')
        self.assertEqual(self.visible(), ['Q1', 'Q2', 'Q10'])
        self.proxy.set_query('')
        self.assertEqual(len(self.visible()), 3)

    def test_kind_and_checked_filters(self):
        self.proxy.set_kind('loop')
        self.assertEqual(self.visible(), ['Q2'])
        self.proxy.set_kind('checked')
        self.assertEqual(self.visible(), [])
        self.model.set_checked([2], True)
        self.proxy.refresh()
        self.assertEqual(self.visible(), ['Q10'])

    def test_checking_keeps_catalog_order(self):
        self.model.setData(self.model.index(2, COL_CHECK), Qt.CheckState.Checked.value,
                           Qt.ItemDataRole.CheckStateRole)
        self.model.toggle(0)
        self.assertEqual(self.model.selected_ids(), ['Q1', 'Q10'])
        self.model.toggle(0)
        self.assertEqual(self.model.selected_ids(), ['Q10'])

    def test_status_column(self):
        self.model.set_status({'Q1': ('ok', 'สร้าง Q1BOX แล้ว'), 'Q2': ('skip', 'สเกลไม่รองรับ')})
        self.assertEqual(self.model.index(0, COL_STATUS).data(), 'สำเร็จ')
        self.assertEqual(self.model.index(1, COL_STATUS).data(Qt.ItemDataRole.ToolTipRole),
                         'สเกลไม่รองรับ')

    def test_scale_direction(self):
        self.assertEqual(self.model.index(0, COL_DIRECTION).data(), 'มากดี ▾')
        self.model.set_direction([0], 'low')
        self.assertEqual(self.model.index(0, COL_DIRECTION).data(), 'น้อยดี ▾')
        self.assertEqual(self.model.index(0, COL_DIRECTION).data(Qt.ItemDataRole.UserRole), 'low')
        self.model.set_checked([0, 2], True)
        self.assertEqual(self.model.selected_modes(), {'Q1': 'low', 'Q10': 'high'})
        self.model.set_direction(self.model.checked_rows(), 'jr_mid_box')
        self.assertEqual(self.model.selected_modes(), {'Q1': 'jr_mid_box', 'Q10': 'jr_mid_box'})
        self.assertEqual(self.model.index(2, COL_DIRECTION).data(), 'JR -2…+2+T2B ▾')
        self.model.set_direction([0], 'high')
        self.assertEqual(self.model.modes, {'Q10': 'jr_mid_box'})

    def test_the_setting_file_keeps_ticks_and_scales(self):
        self.model.set_direction([1], 'jr_mid')
        self.model.set_checked([0, 1], True)
        self.assertEqual(self.model.settings(), [
            ('Q1', 'Overall satisfaction', True, 'มากดี'), ('Q2', 'Brand rating', True, 'JR -2…+2'),
            ('Q10', 'Brand recommendation', False, 'มากดี')])

    def test_a_setting_file_is_applied_to_the_items_it_names(self):
        self.model.set_direction([2], 'low')
        self.model.set_checked([0, 1], True)
        changes = []
        self.model.directionsChanged.connect(lambda: changes.append('scale'))
        found = self.model.restore([
            ('q1', False, ''),                # unticked; a blank scale leaves the scale
            ('Q10', True, 'jr -2...+2+t2b'),  # typed with three dots and small letters
            ('Q77', True, 'น้อยดี'),            # not an item of this project
            ('Q2', True, 'ดีมาก')])            # no such scale: ticked, scale kept
        self.assertEqual(found, (['Q10', 'Q2'], ['Q10'], ['Q77'], ['Q2 (ดีมาก)']))
        self.assertEqual(self.model.selected_modes(), {'Q2': 'high', 'Q10': 'jr_mid_box'})
        self.assertEqual(changes, ['scale'])
        # a file made by settings() puts everything back
        kept = [(item_id, tick, scale) for item_id, _, tick, scale in self.model.settings()]
        self.model.set_items(ITEMS)
        self.model.restore(kept)
        self.assertEqual(self.model.selected_modes(), {'Q2': 'high', 'Q10': 'jr_mid_box'})

    def test_items_with_the_same_answers_are_found(self):
        def codes(*lines):
            return CodeRange(lines[0], lines[-1], len(lines), '\n'.join(lines))
        self.model.set_codes({'Q1': codes('1 ไม่ชอบ', '2 ชอบ', "99 Don't know  (NA)"),
                              'Q2': codes('1  ไม่ชอบ', '2 ชอบ', "99 DON'T KNOW  (NA)"),
                              'Q10': codes('1 ไม่ชอบ', '2 ชอบ')})
        self.assertEqual((self.model.alike(0), self.model.alike(1)), ([1], [0]))  # spaces, letter case
        self.assertEqual(self.model.alike(2), [])  # the same scale without the NA code is another set
        self.model.set_codes({'Q2': codes('1 ไม่ชอบ', '2 ชอบมาก', "99 Don't know  (NA)")})
        self.assertEqual(self.model.alike(0), [])  # one label differs
        self.model.set_codes({'Q2': 'อ่านไม่ได้'})
        self.assertEqual((self.model.answers(1), self.model.alike(1)), (None, []))

    def test_only_a_tick_by_the_user_on_one_row_is_announced(self):
        ticked = []
        self.model.ticked.connect(ticked.append)
        self.model.setData(self.model.index(2, COL_CHECK), Qt.CheckState.Checked.value,
                           Qt.ItemDataRole.CheckStateRole)   # a click on the box
        self.model.toggle(0)                                 # the space bar
        self.model.toggle(0)                                 # unticked: nothing to offer
        self.model.setData(self.model.index(2, COL_CHECK), Qt.CheckState.Checked.value,
                           Qt.ItemDataRole.CheckStateRole)   # ticked already
        self.model.set_checked([0, 1], True)                 # "select all", a Setting file, Apply
        self.assertEqual(ticked, [2, 0])

    def test_saved_direction_ignores_unknown_ids_and_modes(self):
        self.model.set_items(ITEMS, {'Q2': 'jr_low', 'Q99': 'low', 'Q1': 'gone', 'Q10': 'high'})
        self.assertEqual(self.model.modes, {'Q2': 'jr_low'})
        self.assertEqual(self.model.index(1, COL_DIRECTION).data(), 'JR น้อยดี ▾')

    def test_existing_box_status(self):
        self.model.set_status({'Q1': ('done', 'Q1BOX มีอยู่ในโปรเจกต์แล้ว')})
        self.assertEqual(self.model.index(0, COL_STATUS).data(), 'มี BOX แล้ว')
        self.assertEqual(self.model.index(0, COL_STATUS).data(Qt.ItemDataRole.UserRole), 'done')

    def test_codes(self):
        self.model.set_codes({'Q1': CodeRange('1 Poor', '5 Excellent', 5, '1 Poor\n5 Excellent'),
                              'Q2': 'อ่านหมวดคำตอบไม่ได้', 'ZZ': 'unknown item'})
        self.assertEqual(self.model.index(0, COL_FIRST).data(), '1 Poor')
        self.assertEqual(self.model.index(0, COL_LAST).data(), '5 Excellent')
        self.assertIn('5 รหัส', self.model.index(0, COL_LAST).data(Qt.ItemDataRole.ToolTipRole))
        self.assertEqual(self.model.index(1, COL_FIRST).data(), 'อ่านไม่ได้')
        self.assertIsNone(self.model.index(2, COL_FIRST).data())
        self.assertNotIn('ZZ', self.model.codes)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_kept_queue ======
"""The queue is kept between sessions: closing the program, or losing it in the middle of a
run, loses neither the work that waits nor the fact that Lychee still needs its Update Data."""
import json
import os
import tempfile
import unittest
from unittest import mock

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from PyQt6.QtCore import QSettings  # noqa: E402
from PyQt6.QtWidgets import QMessageBox  # noqa: E402

import workbench  # noqa: E402
from rules import Answers  # noqa: E402
from work_queue import NUMERIC, STORE_KEY, T2B, WorkQueue  # noqa: E402
from workbench import confirm_leaving_queue  # noqa: E402

PROJECT = 'Lyche-Epoch <x:Demo>'


class Store:
    """The program's settings, as far as the queue uses them."""

    def __init__(self, **values):
        self.values, self.synced = dict(values), 0

    def value(self, key, default=None):
        return self.values.get(key, default)

    def setValue(self, key, value):
        self.values[key] = value

    def remove(self, key):
        self.values.pop(key, None)

    def sync(self):
        self.synced += 1


def filled(store):
    queue = WorkQueue(store=store)
    queue.add(T2B, PROJECT, 'Demo', [('Q1', 'high', 'Q1 ความพอใจ'), ('Q2', 'jr_mid', 'Q2 ความหวาน')])
    queue.add(NUMERIC, PROJECT, 'Demo', [('S1', 'ปี', 'S1 อายุ'), ('007', 'บาท', '')])
    return queue


def entries(queue):
    return [(e.kind, e.item_id, e.choice, e.label, e.state, e.note) for e in queue.entries]


class KeptQueueTest(unittest.TestCase):
    def test_the_next_session_has_the_queue_of_the_last(self):
        store = Store()
        first = filled(store)
        self.assertEqual(store.synced, 2)  # every change is kept at once, not at the end
        again = WorkQueue(store=store)
        self.assertEqual((again.project, again.project_name), (PROJECT, 'Demo'))
        self.assertEqual(entries(again), entries(first))
        self.assertEqual(again.boxes(), (['Q1', 'Q2'], {'Q1': 'high', 'Q2': 'jr_mid'}))
        self.assertEqual(again.coded(), [('S1', 'ปี'), ('007', 'บาท')])  # the id is still text
        count, kept = again.restored
        self.assertEqual(count, 4)
        self.assertRegex(kept, r'^\d{4}-\d\d-\d\d \d\d:\d\d$')
        self.assertIsNone(first.restored)  # that queue was made in its own session

    def test_a_program_lost_in_a_run_still_knows_what_lychee_needs(self):
        store = Store()
        queue = filled(store)
        queue.stage(NUMERIC, ['S1_C'], [('007', 'ไม่มีคนตอบ')], {'S1': Answers(('25', '30'), (4, 6))})
        queue.stage(T2B, ['Q1BOX'], [], [])
        # no goodbye: the program is gone before Update Data and before closeEvent
        again = WorkQueue(store=store)
        self.assertTrue(again.needs_update)
        self.assertEqual({e.item_id: (e.state, e.note) for e in again.entries},
                         {'Q1': ('saved', 'สร้าง Q1BOX แล้ว'), 'Q2': ('wait', ''),
                          'S1': ('saved', 'สร้าง S1_C แล้ว · 2 Code'), '007': ('skip', 'ไม่มีคนตอบ')})
        again.updated()
        self.assertFalse(WorkQueue(store=store).needs_update)

    def test_an_empty_queue_leaves_nothing_behind(self):
        store = Store()
        queue = filled(store)
        self.assertIn(STORE_KEY, store.values)
        queue.clear()
        self.assertNotIn(STORE_KEY, store.values)
        again = WorkQueue(store=store)
        self.assertEqual((len(again), again.project, again.restored), (0, '', None))

    def test_a_queue_without_settings_lives_as_long_as_the_program(self):
        queue = WorkQueue()
        queue.add(T2B, PROJECT, 'Demo', [('Q1', 'high', 'Q1')])  # nothing to keep it in: no error
        self.assertEqual(len(queue), 1)

    def test_what_cannot_be_used_is_left_out_and_never_stops_the_start(self):
        for text in (None, '', 'not json', '[]', '{"project": 5, "entries": []}',
                     '{"project": "", "entries": [{}]}', '{"project": "P"}',
                     '{"project": "P", "entries": "x"}', b'bytes', 12):
            queue = WorkQueue(store=Store(**{STORE_KEY: text}))
            self.assertEqual((len(queue), queue.project, queue.restored), (0, '', None), text)

        def row(**changed):
            return {'kind': T2B, 'item_id': 'Q1', 'choice': 'high', 'label': 'Q1', 'state': 'wait',
                    'note': '', **changed}

        rows = [row(), row(item_id='Q2', kind='other'), row(item_id='Q3', state='lost'),
                row(item_id='Q4', choice='a scale of another version'), row(item_id='  '),
                row(item_id='q1', choice='low'),            # the same item twice: the first stays
                row(item_id='Q5', note=None), 'text', None,
                {'kind': T2B, 'item_id': 'Q6'},             # fields missing
                row(kind=NUMERIC, item_id='S1', choice='ปี', state='saved', note='สร้าง S1_C แล้ว')]
        text = json.dumps({'project': PROJECT, 'project_name': None, 'entries': rows})
        queue = WorkQueue(store=Store(**{STORE_KEY: text}))
        self.assertEqual([(e.item_id, e.choice, e.state) for e in queue.entries],
                         [('Q1', 'high', 'wait'), ('S1', 'ปี', 'saved')])
        self.assertEqual((queue.project, queue.project_name, queue.restored), (PROJECT, '', (2, '')))

    def test_the_real_settings_keep_thai_text(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'settings.ini')
            first = filled(QSettings(path, QSettings.Format.IniFormat))
            again = WorkQueue(store=QSettings(path, QSettings.Format.IniFormat))
            self.assertEqual(entries(again), entries(first))
            self.assertEqual(again.project_name, 'Demo')


class ClosingTest(unittest.TestCase):
    def asked(self, queue, answer=QMessageBox.StandardButton.Yes):
        with mock.patch.object(workbench.QMessageBox, 'question', return_value=answer) as question:
            leaving = confirm_leaving_queue(None, queue)
        return leaving, [call.args[2] for call in question.call_args_list]

    def test_work_that_waits_is_kept_so_closing_asks_nothing(self):
        self.assertEqual(self.asked(None), (True, []))
        self.assertEqual(self.asked(WorkQueue()), (True, []))
        self.assertEqual(self.asked(filled(Store())), (True, []))

    def test_closing_before_update_data_is_asked_and_says_the_queue_stays(self):
        queue = filled(Store())
        queue.stage(T2B, ['Q1BOX'], [], [])
        leaving, texts = self.asked(queue)
        self.assertTrue(leaving)
        self.assertEqual(len(texts), 1)
        for part in ('ยังไม่ได้ Update Data', 'คิวจะถูกเก็บไว้', 'ปิดโปรแกรมหรือไม่'):
            self.assertIn(part, texts[0])
        self.assertNotIn('หายไป', texts[0])
        self.assertEqual(self.asked(queue, QMessageBox.StandardButton.No)[0], False)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_lookups ======
"""Fewer searches of Lychee's windows: every search costs 0.15–0.4 s, so the controls of a
window are found together, a wait looks at the top-level windows first, a window is seen
off by its handle, and BG does not click a grid that has the keyboard already."""
import unittest
import warnings
from unittest import mock

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import DEEP_AFTER, GRID_PROCESS, Lychee, Parts

from errors import WorkflowError  # noqa: E402


class Info:
    def __init__(self, kind):
        self.control_type = kind


class Piece:
    """A control of a message box."""

    def __init__(self, kind, text):
        self.element_info, self.text = Info(kind), text

    def window_text(self):
        return self.text

    def is_enabled(self):
        return True


class Window:
    def __init__(self, handle=0, pieces=()):
        self.handle, self.pieces = handle, list(pieces)

    def descendants(self, **kwargs):
        return self.pieces


class Quiet(Lychee):
    """Lychee that never sleeps and writes down what it is asked to find and to do."""

    def __init__(self, background=False):
        super().__init__()
        self.background = background
        self.searches, self.asked, self.moves, self.pressed = [], [], [], []

    def sleep(self, seconds):
        pass

    def ctrl(self, window, aid=None, title=None, kind=None, seconds=5, visible_only=True):
        self.searches.append(aid)
        return f'{aid} found alone'

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        self.asked.append(parent)
        return None

    def point(self, window, anchor):
        self.moves.append('click')

    def keys(self, window, command, pause=None):
        self.moves.append(command)

    def click(self, window, aid=None, title=None, kind=None, control=None):
        self.pressed.append((aid or title, control))

    def shown(self, control, area=None):
        return True

    def area(self, window):
        return None


class PartsTest(unittest.TestCase):
    def test_what_one_search_found_is_not_searched_again(self):
        lychee = Quiet()
        lychee.by_ids = lambda window, aids, visible_only=True: {
            'btnOK': ['the OK button'], 'rdoUse': [], 'lblItemId': ['one', 'two']}
        part = lychee.parts('TOPBOX', 'btnOK', 'rdoUse', 'lblItemId')
        self.assertEqual(part['btnOK'], 'the OK button')
        self.assertEqual(lychee.searches, [])
        # Not there yet, or there twice: looked up the usual way, once.
        self.assertEqual([part['rdoUse'], part['rdoUse'], part['lblItemId']],
                         ['rdoUse found alone', 'rdoUse found alone', 'lblItemId found alone'])
        self.assertEqual(lychee.searches, ['rdoUse', 'lblItemId'])

    def test_a_search_that_fails_leaves_every_control_to_its_own_search(self):
        lychee = Quiet()
        part = lychee.parts('a window that cannot be searched', 'btnOK')
        self.assertIsInstance(part, Parts)
        self.assertEqual(part['btnOK'], 'btnOK found alone')


class WaitingTest(unittest.TestCase):
    def test_a_wait_looks_inside_the_parent_only_now_and_then(self):
        lychee = Quiet()
        clock = [100.0]
        with mock.patch.object(lychee_ui.time, 'monotonic', lambda: clock[0]):
            deep = lychee.pacer()
            first = [deep(), deep()]
            clock[0] += DEEP_AFTER
            later = [deep(), deep()]
            clock[0] += DEEP_AFTER
            self.assertEqual((first, later, deep()), ([False, False], [True, False], True))

    def test_the_first_polls_for_a_window_never_search_the_parent(self):
        lychee = Quiet()
        with self.assertRaises(WorkflowError):
            lychee.window(r'^TOPBOX$', 'Data Processing', seconds=0)
        self.assertEqual(lychee.asked, [None])

    def test_a_window_is_seen_off_by_its_handle(self):
        lychee = Quiet()
        alive = [True, True, False]
        with mock.patch.object(lychee_ui.win32gui, 'IsWindow', lambda handle: alive.pop(0)), \
                mock.patch.object(lychee_ui.win32gui, 'IsWindowVisible', lambda handle: True):
            lychee.wait_closed('ปิด TOPBOX', Window(handle=77), r'^TOPBOX$', 'Data Processing')
        self.assertEqual((alive, lychee.asked), ([], []))

    def test_a_window_without_a_handle_is_seen_off_by_its_title(self):
        lychee = Quiet()
        lychee.wait_closed('ปิด TOPBOX', 'TOPBOX', r'^TOPBOX$', 'Data Processing')
        self.assertEqual(lychee.asked, ['Data Processing'])


class MessageTest(unittest.TestCase):
    def box(self):
        return Window(pieces=[Piece('Button', 'Close'), Piece('Text', 'Saved.'),
                              Piece('Button', 'OK')])

    def test_the_text_and_the_button_come_from_one_pass_over_the_box(self):
        lychee, box = Quiet(), self.box()
        lychee.dialog = lambda parent, titles=None: box
        self.assertIs(lychee.message('Data Processing', r'\bSaved\b'), box)
        self.assertEqual(lychee.pressed, [('OK', box.pieces[2])])
        self.assertEqual(lychee.searches, [])

    def test_another_message_stops_the_run_and_nothing_is_pressed(self):
        lychee, box = Quiet(), self.box()
        lychee.dialog = lambda parent, titles=None: box
        with self.assertRaises(WorkflowError) as told:
            lychee.message('Data Processing', r'Run\s+process')
        self.assertIn('Saved.', str(told.exception))
        self.assertEqual(lychee.pressed, [])

    def test_a_box_left_for_the_user_is_not_answered(self):
        lychee, box = Quiet(), self.box()
        lychee.dialog = lambda parent, titles=None: box
        lychee.message('main', r'\bSaved\b', button=None)
        self.assertEqual(lychee.pressed, [])


class GridTest(unittest.TestCase):
    def test_background_reads_a_cell_of_a_grid_it_just_read_without_a_click(self):
        lychee = Quiet(background=True)
        lychee.copy = lambda window, seconds=3: 'B2BOX'
        self.assertEqual(lychee.cell_text('win', GRID_PROCESS, 3, 1, settled=True), 'B2BOX')
        self.assertEqual(lychee.moves, ['^{HOME}{DOWN 3}{RIGHT 1}'])

    def test_background_clicks_after_all_when_the_keys_copied_nothing(self):
        lychee = Quiet(background=True)
        copies = [WorkflowError('รอ ข้อมูลที่คัดลอกจากตาราง Lychee เกินเวลา'), 'B2BOX']

        def copy(window, seconds=3):
            result = copies.pop(0)
            if isinstance(result, Exception):
                raise result
            return result
        lychee.copy = copy
        self.assertEqual(lychee.cell_text('win', GRID_PROCESS, 3, 1, settled=True), 'B2BOX')
        self.assertEqual(lychee.moves, ['^{HOME}{DOWN 3}{RIGHT 1}', 'click', '^{HOME}{DOWN 3}{RIGHT 1}'])

    def test_on_screen_and_after_a_button_the_cell_is_clicked(self):
        for background, settled in ((False, True), (True, False)):
            lychee = Quiet(background)
            lychee.copy = lambda window, seconds=3: 'x'
            lychee.cell_text('win', GRID_PROCESS, 0, 0, settled=settled)
            self.assertEqual(lychee.moves, ['click', '^{HOME}'])

    def test_a_row_that_was_just_made_is_waited_for_in_the_processing_list(self):
        lychee = Quiet(background=True)
        head = [['No', 'Item ID', 'Process'], ['1', 'Q1BOX', 'Create TOPBOX(Q1BOX)']]
        tables = [head, head + [['2', 'B2BOX', 'Create TOPBOX(B2BOX)']]]
        lychee.table_at = lambda window, anchor: tables.pop(0)
        lychee.copy = lambda window, seconds=3: ' B2BOX\r\n'
        lychee.find_processing_row('Data Processing', 'B2BOX')
        self.assertEqual((tables, lychee.moves), ([], ['^{HOME}{DOWN 2}{RIGHT 1}']))

    def test_a_row_that_is_there_twice_or_never_comes_stops_the_run(self):
        lychee = Quiet()
        twice = [['1', 'B2BOX', ''], ['2', 'B2BOX', '']]
        lychee.table_at = lambda window, anchor: twice
        with self.assertRaises(WorkflowError):
            lychee.find_processing_row('Data Processing', 'B2BOX')
        clock = [0.0]

        def table_at(window, anchor):
            clock[0] += 3
            return [['1', 'Q1BOX', '']]
        lychee.table_at = table_at
        with mock.patch.object(lychee_ui.time, 'monotonic', lambda: clock[0]):
            with self.assertRaises(WorkflowError) as told:
                lychee.find_processing_row('Data Processing', 'B2BOX')
        self.assertIn('0 แถว', str(told.exception))



class Label(Piece):
    def __init__(self, text):
        super().__init__('Text', text)

    def get_toggle_state(self):
        return 1


class AtTopbox(Quiet):
    """create_box up to its OK, with a TOPBOX whose Item ID label reads `label`."""

    def __init__(self, label):
        super().__init__(background=True)
        self.label, self.steps = Label(label), []

    def window(self, pattern, parent=None, seconds=12):
        return 'TOPBOX'

    def fixed(self, window, aid, visible_only=True):
        return aid

    def select_source(self, top, item, button='btnSelect'):
        self.steps.append(f'chosen {item.id}')

    def by_ids(self, window, aids, visible_only=True):
        return {aid: [self.label] for aid in aids}

    def wait(self, description, fn, seconds=12, poll=None):
        value = fn()
        if not value:
            raise WorkflowError(description)
        return value

    def set_range(self, top, scale, count, part):
        self.steps.append(f'ranges of {scale}')

    def message(self, *args, **kwargs):
        self.steps.append('saved')

    def wait_closed(self, *args, **kwargs):
        self.steps.append('closed')

    def open_report(self):
        return ''


class TopboxLabelTest(unittest.TestCase):
    """Seen live 2026-12-07: TOPBOX had taken item QDA_3 and its label read 'QDA3' (a WPF
    Label does not show the underscore of its access key), so the run stopped there."""

    def test_a_label_does_not_show_the_first_single_underscore(self):
        for text, shown in (('QDA_3', 'QDA3'), ('Q1', 'Q1'), ('DINK_8_3_CHECK', 'DINK8_3_CHECK'),
                            ('A__B', 'A_B'), ('A__B_C', 'A_BC'), ('A_B__C', 'AB_C'),
                            ('END_', 'END_'), ('_X', 'X'), ('', '')):
            self.assertEqual(lychee_ui.as_label(text), shown, text)

    def test_the_label_names_the_item_as_typed_or_as_a_label_shows_it(self):
        self.assertTrue(lychee_ui.label_names('QDA3', 'QDA_3'))
        self.assertTrue(lychee_ui.label_names(' QDA_3 ', 'QDA_3'))
        self.assertTrue(lychee_ui.label_names('Q1', 'Q1'))
        self.assertFalse(lychee_ui.label_names('QDA4', 'QDA_3'))
        self.assertFalse(lychee_ui.label_names('', 'QDA_3'))
        self.assertFalse(lychee_ui.label_names(None, 'QDA_3'))

    def test_topbox_goes_on_with_an_item_whose_id_has_an_underscore(self):
        item = lychee_ui.Item('QDA_3', 'SA', '', 0, 0)
        lychee = AtTopbox('QDA3')
        lychee.create_box('Data Processing', item, 5)
        self.assertEqual(lychee.steps, ['chosen QDA_3', 'ranges of 5', 'saved', 'closed'])
        self.assertEqual([name for name, _ in lychee.pressed], ['rbTopBox', 'rdoUse', 'btnOK'])

    def test_another_item_in_topbox_stops_the_run_and_says_what_topbox_shows(self):
        item = lychee_ui.Item('QDA_3', 'SA', '', 0, 0)
        lychee = AtTopbox('QDA_4')
        with self.assertRaises(WorkflowError) as stopped:
            lychee.create_box('Data Processing', item, 5)
        self.assertIn('TOPBOX ยังไม่ได้เลือก QDA_3 (TOPBOX แสดง “QDA_4”)', str(stopped.exception))
        self.assertEqual([name for name, _ in lychee.pressed], ['rbTopBox'])

    def test_an_empty_topbox_stops_the_run(self):
        lychee = AtTopbox('')
        with self.assertRaises(WorkflowError) as stopped:
            lychee.create_box('Data Processing', lychee_ui.Item('Q1', 'SA', '', 0, 0), 5)
        self.assertIn('TOPBOX ยังว่างอยู่', str(stopped.exception))


class OneRowListTest(unittest.TestCase):
    """Seen live 2026-12-07: the heading row of the Processing List is fixed, so the copy of
    the whole list is its data rows alone. The first row of a project came as ONE row of ten
    columns, and the run stopped at "not a table" (two rows were asked of every grid)."""

    ROW = 'O\t\tECD0001\tCreate TOPBOX(QDA_3BOX)\tNew Item\tQDA_3BOX\tQDA_3\t\t\t\r\n'
    EMPTY = ('Run\tError\tCode\tTitle\tType\tTarget Item\tCondition Item\tCopied from\t'
             'Last Saved by\tLast Time/Date\r\n\t\t\t\t\t\t\t\t\t\r\n')

    def lychee(self, *copies):
        lychee = Quiet(background=True)
        copies = list(copies)
        lychee.copy = lambda window, seconds=3: copies.pop(0)
        return lychee

    def test_a_processing_list_of_one_row_is_a_table(self):
        rows = self.lychee(self.ROW).table_at('Data Processing', GRID_PROCESS)
        self.assertEqual((len(rows), len(rows[0]), rows[0][5]), (1, 10, 'QDA_3BOX'))

    def test_an_empty_processing_list_comes_as_its_heading_and_an_empty_row(self):
        rows = self.lychee(self.EMPTY).table_at('Data Processing', GRID_PROCESS)
        self.assertEqual((len(rows), rows[0][0]), (2, 'Run'))

    def test_the_only_row_of_the_list_is_found_and_gone_to(self):
        lychee = self.lychee(self.ROW, 'QDA_3BOX\r\n')
        lychee.find_processing_row('Data Processing', 'QDA_3BOX')
        self.assertEqual(lychee.moves, ['click', '^{HOME}^+{END}', '^{HOME}{RIGHT 5}'])

    def test_one_cell_is_still_not_the_processing_list(self):
        with self.assertRaises(lychee_ui.UnreadableTable) as told:
            self.lychee('Processing List\r\n').table_at('Data Processing', GRID_PROCESS)
        self.assertIn('1 แถว 1 คอลัมน์', str(told.exception))
        self.assertIn('“Processing List”', str(told.exception))
        self.assertIsInstance(told.exception, WorkflowError)

    def test_the_other_grids_still_have_a_heading_row_and_more(self):
        with self.assertRaises(lychee_ui.UnreadableTable) as told:
            self.lychee(self.ROW).table_at('Item Definition', lychee_ui.GRID_ITEMS)
        self.assertIn('1 แถว 10 คอลัมน์', str(told.exception))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_notify ======
"""The end of a job is announced: the taskbar button blinks, and a finished run and a problem
make a sound, unless the sounds are turned off."""
import os
import unittest
from unittest import mock

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

import workbench  # noqa: E402
from workbench import SOUNDS, Workbench  # noqa: E402


class Screen:
    notify, job_done, job_failed, job_stopped = (Workbench.notify, Workbench.job_done,
                                                 Workbench.job_failed, Workbench.job_stopped)

    def __init__(self, sound=True):
        self.sound = sound

    def sound_on(self):
        return self.sound


class NotifyTest(unittest.TestCase):
    def told(self, end, sound=True, beep=None):
        """What ending a job with the slot `end` did: (windows that blink, sounds made)."""
        screen = Screen(sound)
        with mock.patch.object(workbench.QApplication, 'alert') as alert, \
                mock.patch.object(workbench.winsound, 'MessageBeep', side_effect=beep) as sounds:
            getattr(screen, end)('the arguments', 'of the signal')
        self.assertEqual(alert.call_args_list, [mock.call(screen, 0)])
        return [call.args[0] for call in sounds.call_args_list]

    def test_a_finished_run_and_a_problem_have_their_sounds(self):
        self.assertEqual(self.told('job_done'), [SOUNDS['done']])
        self.assertEqual(self.told('job_failed'), [SOUNDS['error']])
        self.assertNotEqual(SOUNDS['done'], SOUNDS['error'])

    def test_a_stop_by_the_user_only_blinks(self):
        self.assertEqual(self.told('job_stopped'), [])

    def test_sounds_turned_off_leave_the_blinking(self):
        self.assertEqual(self.told('job_done', sound=False), [])
        self.assertEqual(self.told('job_failed', sound=False), [])

    def test_a_computer_without_sound_does_not_stop_the_screen(self):
        self.assertEqual(self.told('job_done', beep=RuntimeError('no device')), [SOUNDS['done']])


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_numeric ======
"""Numeric items: answered values, the Codes made from them and the run's choices."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from lychee_ui import GRID_MESSAGE, LYCHEE_ERROR, WARN_MARK, WRITE_TRIES, Lychee

from errors import UnsupportedItem, WorkflowError  # noqa: E402
from rules import (CODED_LIMIT, NUMERIC_TYPES, Answers, Item, answered_in, answered_values,  # noqa: E402
                   coded_rows, numeric_catalog, parse_catalog, raw_column, raw_columns, unit_text)

ITEM_LIST = [
    ['', '', '', '', '', 'Item ID', 'Item Type', 'Item Label'],
    ['', '', '', '', '', 'KEY1', 'Numeric', 'KEY1 key'],
    ['', '', '', '', '', 'XXX00', 'Numeric', 'XXX00 SID'],
    ['', '', '', '', '', 'S0', 'SA', 'S0 เพศ'],
    ['', '', '', '', '', 'S1', 'Numeric', 'S1 อายุ'],
    ['', '', '', '', '', 'Q9', 'Loop(Numeric)', 'Q9 จำนวนครั้ง'],
    ['', '', '', '', '', 'S1_C', 'SA', '*S1 อายุ'],
]


class AnsweredValuesTest(unittest.TestCase):
    def test_distinct_values_in_number_order_with_counts(self):
        found = answered_values('S1', ['25', '18', '', '25', '100', ' 9 ', ''])
        self.assertEqual(found, Answers(('9', '18', '25', '100'), (1, 1, 2, 1), 2))
        self.assertEqual((found.answered, found.span), (5, '9–100'))

    def test_numbers_are_written_plainly(self):
        found = answered_values('Q7', ['25.0', '25', '1.50', '-3', '0'])
        self.assertEqual(found.values, ('-3', '0', '1.5', '25'))
        self.assertEqual(found.counts, (1, 1, 1, 2))

    def test_the_column_is_taken_by_its_heading(self):
        grid = [['KEY', 'S1', 'KEY1'], ['1', '56', '100000002'], ['2', '', '100000003'], ['3', '39']]
        self.assertEqual(raw_column(grid, 's1'), ['56', '', '39'])
        self.assertEqual(raw_column(grid, 'KEY1'), ['100000002', '100000003', ''])
        self.assertIsNone(raw_column(grid, 'S10'))
        self.assertIsNone(raw_column([], 'S1'))
        # label headings start with the id; a column shown twice: the newest is at the right
        self.assertEqual(raw_column([['KEY', 'S1 อายุ', 'S1'], ['1', '5', '6']], 'S1'), ['6'])
        self.assertEqual(answered_values('S1', raw_column(grid, 'S1')), Answers(('39', '56'), (1, 1), 1))

    def test_text_in_the_column_or_no_column_is_refused(self):
        with self.assertRaises(UnsupportedItem):
            answered_values('S1', ['30', 'ไม่ทราบ'])
        with self.assertRaises(UnsupportedItem):
            answered_values('S1', None)

    def test_no_answers(self):
        found = answered_values('S1', ['', ''])
        self.assertEqual((found.values, found.blank, found.span), ((), 2, ''))


class CodedRowsTest(unittest.TestCase):
    def test_the_sub_items_of_a_loop_are_columns_of_their_own(self):
        """As Raw Data showed P1_1 live: one Display, one column per sub item."""
        grid = [['KEY', 'S1', 'P1_1(1)', 'P1_1(2)', 'P1_1(10)', 'P1_10(1)', 'P1_1Z1(1)'],
                ['1', '30', '', '3', '', '9', '8'],
                ['2', '31', '2', '3', '', '9', '8'],
                ['3', '32', '', '', '', '9', '8'],
                ['4', '33', '1.0', '', '12', '9', '8']]
        self.assertEqual(raw_columns(grid, 'p1_1'), [['', '2', '', '1.0'], ['3', '3', '', ''], ['', '', '', '12']])
        self.assertEqual(raw_columns(grid, 'S1'), [['30', '31', '32', '33']])
        self.assertIsNone(raw_columns(grid, 'P1'))
        self.assertIsNone(raw_columns([], 'P1_1'))
        found = answered_in('P1_1', raw_columns(grid, 'P1_1'))
        self.assertEqual(found, Answers(('1', '2', '3', '12'), (1, 1, 2, 1), 1, 3))
        self.assertEqual((found.answered, found.span, found.subs), (5, '1–12', 3))
        self.assertEqual(coded_rows('P1_1', found, 'ขวด')[-1], ('12 ขวด', 'P1_1=12'))
        # headed by labels that start with the id: still its columns; the newest of a repeat
        labelled = [['KEY', 'Q9(1) ยี่ห้อ ก', 'Q9(2) ยี่ห้อ ข', 'Q9(1) ยี่ห้อ ก'], ['1', '5', '6', '7']]
        self.assertEqual(raw_columns(labelled, 'Q9'), [['7'], ['6']])
        self.assertEqual(answered_in('S1', raw_columns(grid, 'S1')).subs, 0)
        with self.assertRaises(UnsupportedItem):
            answered_in('P1_1', None)
        with self.assertRaises(UnsupportedItem):
            answered_in('Q9', [['1', 'x'], ['2', '']])

    def test_one_code_per_answered_value(self):
        rows = coded_rows('S1', Answers(('18', '25', '40'), (1, 2, 1)), ' ปี ')
        self.assertEqual(rows, [('18 ปี', 'S1=18'), ('25 ปี', 'S1=25'), ('40 ปี', 'S1=40')])

    def test_needs_a_type_and_answers_within_the_limit(self):
        some = Answers(('1',), (1,))
        many = Answers(tuple(map(str, range(CODED_LIMIT + 1))), (1,) * (CODED_LIMIT + 1))
        for answers, unit in ((some, '  '), (Answers((), ()), 'ปี'), (many, 'บาท')):
            with self.assertRaises(UnsupportedItem):
                coded_rows('S1', answers, unit)
        self.assertEqual(len(coded_rows('S1', Answers(many.values[:-1], many.counts[:-1]), 'บาท')),
                         CODED_LIMIT)

    def test_type_is_kept_on_one_line(self):
        self.assertEqual(unit_text(' บาท\tต่อ\nเดือน '), 'บาท ต่อ เดือน')


class NumericCatalogTest(unittest.TestCase):
    def test_only_numeric_items_with_every_id(self):
        items, all_ids = parse_catalog(ITEM_LIST, NUMERIC_TYPES)
        self.assertEqual([(i.id, i.kind, i.row) for i in items.values()],
                         [('KEY1', 'NUMERIC', 1), ('XXX00', 'NUMERIC', 2), ('S1', 'NUMERIC', 4),
                          ('Q9', 'LOOP(NUMERIC)', 5)])
        self.assertEqual(items['s1'].coded, 'S1_C')
        self.assertEqual(items['q9'].kind_label, 'Loop Numeric')
        self.assertIn('s1_c', all_ids)

    def test_key_items_are_not_offered(self):
        items, all_ids = numeric_catalog(ITEM_LIST)
        self.assertEqual([item.id for item in items.values()], ['XXX00', 'S1', 'Q9'])
        self.assertIn('key1', all_ids)  # still an id of the project
        rows = [['Key2', 'Numeric', 'x'], ['keyA', 'Loop(Numeric)', 'x'], ['MONKEY', 'Numeric', 'x']]
        self.assertEqual(list(numeric_catalog(rows)[0]), ['monkey'])

    def test_the_t2b_catalog_is_unchanged(self):
        items, _ = parse_catalog(ITEM_LIST)
        self.assertEqual(sorted(items), ['s0', 's1_c'])


ANSWERS = {'Q3': Answers(tuple(map(str, range(1, 1001))), (1,) * 1000),
           'Q7': Answers(('5', '10'), (4, 6)), 'Q8': Answers(('1.5',), (2,)),
           'Q9': Answers(('1', '2', '3'), (5, 2, 1), 4, 3),  # a Loop item: three sub items
           'Q5': 'ไม่พบ Q5 ในรายการข้อของ Raw Data'}


class Node:
    """A row of the tree of Raw Data: selecting it is recorded on the tree."""

    def __init__(self, tree, name):
        self.tree, self.name = tree, name
        self.iface_selection_item = self

    def Select(self):
        self.tree.picked[:] = [self.name]

    def AddToSelection(self):
        if self.name in self.tree.refuses:
            raise RuntimeError('not selectable')
        if self.tree.single:
            self.tree.picked.clear()
        if self.name not in self.tree.deaf:
            self.tree.picked.append(self.name)

    def is_selected(self):
        return self.name in self.tree.picked


class Tree:
    def __init__(self, single=False, refuses=(), deaf=()):
        self.picked, self.single, self.refuses, self.deaf = [], single, set(refuses), set(deaf)
        self.iface_selection = self
        self.Length = 0

    def GetCurrentSelection(self):
        self.Length = len(self.picked)
        return self


class RawLychee(Lychee):
    """Lychee whose Raw Data window is a Tree and a grid of the columns displayed."""

    def __init__(self, tree, absent=(), hidden=()):
        super().__init__(lambda text: self.lines.append(text))
        self.lines, self.tree, self.displays, self.columns = [], tree, 0, []
        self.background, self.clicked = True, []
        self.absent, self.hidden = set(absent), set(hidden)

    def fixed(self, window, aid):
        return self.tree

    def raw_node(self, raw, item):
        if item.id in self.absent:
            raise UnsupportedItem(f'ไม่พบ {item.id} ในรายการข้อของ Raw Data')
        return Node(self.tree, item.id)

    def click(self, window, aid=None, **how):
        self.displays += 1
        self.columns += [name for name in self.tree.picked if name not in self.hidden]

    def ctrl_click(self, raw, tree, node):
        self.clicked.append(node.name)
        tree.picked.append(node.name)

    def raw_table(self, raw):
        return [['KEY', *self.columns], ['1', *('5' for _ in self.columns)]]

    def wait(self, description, fn, seconds=12, poll=None):
        value = fn()
        if not value:
            raise WorkflowError(description)
        return value

    def dialog(self, window):
        return None


class Display:
    is_enabled = staticmethod(lambda: True)


def items_of(*names):
    return [Item(name, 'NUMERIC', name, row, 5) for row, name in enumerate(names)]


class OneDisplayTest(unittest.TestCase):
    def test_every_item_is_selected_and_shown_with_one_display(self):
        lychee, results = RawLychee(Tree()), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q3', 'Q7'), results)
        self.assertEqual((lychee.displays, alone, results), (1, [], {}))
        self.assertEqual(rows[0], ['KEY', 'S1', 'Q3', 'Q7'])

    def test_on_screen_the_other_items_are_added_with_a_ctrl_click(self):
        lychee, results = RawLychee(Tree(single=True)), {}  # AddToSelection would replace
        lychee.background = False
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q3', 'Q7'), results)
        self.assertEqual((lychee.clicked, lychee.displays, alone), (['Q3', 'Q7'], 1, []))
        self.assertEqual(rows[0], ['KEY', 'S1', 'Q3', 'Q7'])

    def test_an_item_that_is_not_in_the_tree_is_noted(self):
        lychee, results = RawLychee(Tree(), absent=['Q3']), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q3', 'Q7'), results)
        self.assertEqual((lychee.displays, alone, rows[0]), (1, [], ['KEY', 'S1', 'Q7']))
        self.assertIn('ไม่พบ Q3', results['Q3'])

    def test_a_tree_that_keeps_one_selection_leaves_every_item_to_its_own_display(self):
        lychee, results = RawLychee(Tree(single=True)), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q3'), results)
        self.assertEqual((lychee.displays, rows, [item.id for item in alone]), (0, [], ['S1', 'Q3']))
        self.assertIn('อ่านทีละข้อแทน', lychee.lines[-1])

    def test_items_that_did_not_join_or_did_not_show_are_left_for_later(self):
        lychee, results = RawLychee(Tree(refuses=['Q3'], deaf=['Q4']), hidden=['Q7']), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q7', 'Q3', 'Q4', 'Q8'), results)
        self.assertEqual((lychee.displays, rows[0]), (1, ['KEY', 'S1', 'Q8']))
        self.assertEqual([item.id for item in alone], ['Q7', 'Q3', 'Q4'])

    def test_when_no_item_can_be_added_the_rest_are_not_tried(self):
        lychee, results = RawLychee(Tree(refuses=['Q3'], deaf=['Q4'])), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1', 'Q3', 'Q4', 'Q7'), results)
        self.assertEqual((lychee.displays, rows, [item.id for item in alone]),
                         (0, [], ['S1', 'Q3', 'Q4', 'Q7']))
        self.assertIn('อ่านทีละข้อแทน', lychee.lines[-1])

    def test_one_item_goes_the_single_way(self):
        lychee, results = RawLychee(Tree()), {}
        rows, alone = lychee.show_together('raw', Display, items_of('S1'), results)
        self.assertEqual((lychee.displays, rows, [item.id for item in alone]), (0, [], ['S1']))


class FakeLychee(Lychee):
    """Lychee with every window action recorded instead of done."""

    def __init__(self, listed=()):
        super().__init__(lambda text: self.lines.append(text))
        self.lines, self.calls, self.made, self.read = [], [], [], []
        self.listed = set(listed)

    def begin(self, expected):
        pass

    def main_view(self, aid, title):
        self.calls.append(aid)
        return aid

    def numeric_catalog(self, win):
        ids = ('Q3', 'S1', 'Q5', 'Q7', 'Q8')
        items = {key.casefold(): Item(key, 'NUMERIC', key, row, 5) for row, key in enumerate(ids)}
        items['q9'] = Item('Q9', 'LOOP(NUMERIC)', 'Q9', 9, 5)
        return items, set(items) | {'s1_c'}

    def close(self, window):
        self.calls.append(f'close {window}')

    def wait(self, description, fn, seconds=12, poll=None):
        return True

    def read_answers(self, items, progress=lambda percent, text: None, start=5, share=90):
        self.read = [item.id for item in items]
        return {item.id: ANSWERS[item.id] for item in items}

    def table_at(self, window, anchor):
        return [['Processing List', '', ''], *([name, 'Categorize', ''] for name in sorted(self.listed))]

    def create_coded(self, processing, item, rows):
        if item.id == 'Q8':
            raise UnsupportedItem('Syntax Check ของ Lychee ไม่ผ่าน')
        self.made.append((item.coded, rows))
        self.listed.add(item.coded)

    def click(self, *args, **kwargs):
        self.calls.append(args[1])

    def message(self, *args, **kwargs):
        pass

    def update(self):
        self.calls.append('update data')


class NumericRunTest(unittest.TestCase):
    def test_codes_the_items_that_can_be_and_says_why_not_the_others(self):
        lychee = FakeLychee()
        finished, skipped, answers = lychee._numeric(
            [('Q3', 'คน'), ('S1', 'ปี'), ('Q5', 'ปี'), ('Q7', 'บาท'), ('Q8', 'ครั้ง'), ('Q9', 'ครั้ง')],
            None, lambda percent, text: None)
        self.assertEqual(finished, ['Q7_C', 'Q9_C'])
        self.assertEqual(lychee.made, [
            ('Q7_C', [('5 บาท', 'Q7=5'), ('10 บาท', 'Q7=10')]),
            # the Loop item: conditions as for any item, Lychee keeps the sub items itself
            ('Q9_C', [('1 ครั้ง', 'Q9=1'), ('2 ครั้ง', 'Q9=2'), ('3 ครั้ง', 'Q9=3')])])
        self.assertEqual(lychee.read, ['Q3', 'Q5', 'Q7', 'Q8', 'Q9'])  # not S1 (has S1_C)
        reasons = dict(skipped)
        self.assertEqual(list(reasons), ['S1', 'Q3', 'Q5', 'Q8'])
        self.assertIn('S1_C มีอยู่แล้ว', reasons['S1'])
        self.assertIn('1000 ค่า', reasons['Q3'])
        self.assertEqual(reasons['Q5'], ANSWERS['Q5'])
        self.assertIn('Syntax Check', reasons['Q8'])
        self.assertEqual(lychee.calls, ['btnEditItem4Editor', 'close btnEditItem4Editor',
                                        'btnProcessSetting4Editor', 'rbSave',
                                        'close btnProcessSetting4Editor', 'update data'])
        self.assertIs(answers['Q7'], ANSWERS['Q7'])

    def test_nothing_to_make_never_saves_or_updates(self):
        lychee = FakeLychee()
        finished, skipped, _ = lychee._numeric([('S1', 'ปี'), ('Q9', ''), ('Q7', ' ')], None,
                                               lambda percent, text: None)
        self.assertEqual((finished, [item_id for item_id, _ in skipped]), ([], ['S1', 'Q9', 'Q7']))
        self.assertEqual(lychee.calls, ['btnEditItem4Editor', 'close btnEditItem4Editor'])
        self.assertEqual(lychee.read, [])

    def test_an_item_already_in_the_processing_list_is_left_alone(self):
        lychee = FakeLychee(listed={'Q7_C'})
        finished, skipped, _ = lychee._numeric([('Q7', 'บาท')], None, lambda percent, text: None)
        self.assertEqual(finished, [])
        self.assertIn('Processing List', skipped[0][1])
        self.assertNotIn('rbSave', lychee.calls)

    def test_stops_before_saving_when_the_new_item_is_not_listed(self):
        lychee = FakeLychee()
        lychee.create_coded = lambda processing, item, rows: None  # Lychee kept another id
        with self.assertRaises(WorkflowError):
            lychee._numeric([('Q7', 'บาท')], None, lambda percent, text: None)
        self.assertNotIn('rbSave', lychee.calls)

    def test_an_unknown_item_stops_the_run(self):
        with self.assertRaises(WorkflowError):
            FakeLychee()._numeric([('ZZ', 'ปี')], None, lambda percent, text: None)


class Control:
    def __init__(self, value=''):
        self.value, self.selected = value, False

    def set_edit_text(self, text):
        self.value = text

    def get_value(self):
        return self.value

    def is_selected(self):
        return self.selected


class Box:
    """A message box: what it says and its buttons."""
    handle = 0

    def __init__(self, text, lychee=None):
        self.text, self.lychee = text, lychee

    def descendants(self, control_type=None):
        return [Button('OK', self)]


class Button:
    def __init__(self, name, box):
        self.name, self.box = name, box

    def window_text(self):
        return self.name

    def press(self):
        self.box.lychee.grid_box = None
        self.box.lychee.calls.append(f'{self.name} of the grid message')


HEADING = ['ID', 'Category Label', 'Type', '', 'Categorization Condition', 'Condition']


class GridLychee(Lychee):
    """Lychee with a Categorize window made of lists: the grid takes clicks, keys, pastes
    and copies as the real one does. `refuses`: how many times a paste makes the grid show
    its own message box instead (the copy that follows then gets nothing)."""

    grid_settle = 0  # the wait after a paste is Lychee's time, not the test's

    def __init__(self, background, refuses=0, wrong=False):
        super().__init__(lambda text: self.lines.append(text))
        self.error_box = None
        self.lines, self.calls, self.moves, self.searches = [], [], [], []
        self.background, self.refuses, self.wrong = background, refuses, wrong
        self.grid_box = self.verdict = None
        self.opened = 0

    def window(self, pattern, parent=None, seconds=12):
        self.opened += 1
        self.controls = {name: Control() for name in ('txtItemId', 'txtInsertCount', 'rdoUse')}
        self.grid, self.at, self.is_open = [], (0, 0), True
        return f'Categorize {self.opened}'

    def select_source(self, top, item, button='btnSelect'):
        self.controls['txtItemId'].value = item.id + 'Z1'  # Lychee's own id

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        if pattern == GRID_MESSAGE:
            return self.grid_box
        if pattern == LYCHEE_ERROR:
            return self.error_box
        return f'Categorize {self.opened}' if pattern == r'^Categorize$' and self.is_open else None

    def ctrl(self, window, aid=None, title=None, kind=None, seconds=5, visible_only=True):
        self.searches.append(aid)
        return self.controls.setdefault(aid, Control())

    def fixed(self, window, aid, visible_only=True):
        return Control()

    def value(self, window, aid):
        return self.controls[aid].value

    def click(self, window, aid=None, title=None, kind=None, control=None):
        self.calls.append(aid or title)
        if aid == 'btnAddCat':
            self.grid = [[str(n), '', 'Valid', '', '', ''] for n in range(1, int(self.value(window, 'txtInsertCount')) + 1)]
        elif aid == 'rdoUse':
            self.controls['rdoUse'].selected = True
        elif aid == 'btnGrammarCheck':
            self.verdict = Box('There is no syntax error.')
        elif title == 'OK':
            self.verdict = None
        elif aid == 'btnOK':
            self.is_open = False

    def dialog(self, parent, titles=None):
        return self.verdict

    def message_text(self, dialog):
        return dialog.text

    def message(self, *args, **kwargs):
        pass

    def point(self, window, anchor):
        self.moves.append('click')

    def keys(self, window, command, pause=None):
        self.moves.append(command)
        self.at = (command.count('{DOWN 1}'), int(command.split('{RIGHT ')[1][0]) if '{RIGHT' in command else 0)

    def paste(self, window, value):
        self.moves.append('paste')
        if self.refuses:
            self.refuses -= 1
            self.grid_box = Box('The grid refuses this.', self)
            return
        row, column = self.at
        for offset, text in enumerate(value.split('\r\n')):
            self.grid[row - 1 + offset][column] = 'something else' if self.wrong else text

    def copy(self, window, seconds=3):
        if self.grid_box is not None:
            raise WorkflowError('รอ ข้อมูลที่คัดลอกจากตาราง Lychee เกินเวลา')
        return '\r\n'.join('\t'.join(row) for row in [HEADING, *self.grid])

    @staticmethod
    def press(control):
        control.press()
        return True

    def close_quietly(self, window, parent):
        self.calls.append(f'cancel {window}')
        self.is_open = False


S1 = Item('S1', 'NUMERIC', 'S1 อายุ', 4, 5)
CODES = [(f'{n} ปี', f'S1={n}') for n in range(20, 61)]


class WritingCodesTest(unittest.TestCase):
    def test_background_clicks_the_grid_once_and_then_moves_by_keys(self):
        lychee = GridLychee(background=True)
        editor = lychee.fill_coded('processing', S1, CODES)
        self.assertEqual(editor, 'Categorize 1')
        self.assertEqual(lychee.moves.count('click'), 1)
        self.assertEqual(lychee.moves[0], 'click')
        self.assertEqual([(row[0], row[1], row[4]) for row in lychee.grid],
                         [(str(n - 19), f'{n} ปี', f'S1={n}') for n in range(20, 61)])
        self.assertEqual(lychee.value(editor, 'txtItemId'), 'S1_C')
        self.assertEqual(lychee.calls, ['rbCategorize', 'btnAddCat', 'rdoUse', 'btnGrammarCheck', 'OK'])

    def test_preview_clicks_the_grid_before_every_move(self):
        lychee = GridLychee(background=False)
        lychee.fill_coded('processing', S1, CODES)
        self.assertEqual(lychee.moves.count('click'), 4)  # rows made, labels, conditions, check
        self.assertEqual(lychee.grid[-1][:2] + lychee.grid[-1][4:5], ['41', '60 ปี', 'S1=60'])

    def test_a_message_of_the_grid_cancels_the_window_and_the_item_is_written_again(self):
        for background in (True, False):
            lychee = GridLychee(background, refuses=1)
            lychee.create_coded('processing', S1, CODES)
            self.assertEqual(lychee.opened, 2)
            self.assertEqual(lychee.calls, [
                'rbCategorize', 'btnAddCat', 'OK of the grid message', 'cancel Categorize 1',
                'rbCategorize', 'btnAddCat', 'rdoUse', 'btnGrammarCheck', 'OK', 'btnOK'])
            self.assertEqual(lychee.grid[0][:2], ['1', '20 ปี'])
            said = [line for line in lychee.lines if 'The grid refuses this.' in line]
            self.assertEqual(len(said), 1)
            self.assertIn('S1_C', said[0])

    def test_a_second_message_of_the_grid_stops_before_anything_is_confirmed(self):
        lychee = GridLychee(background=True, refuses=3)
        with self.assertRaises(WorkflowError) as stopped:
            lychee.create_coded('processing', S1, CODES)
        self.assertEqual(lychee.opened, 2)
        self.assertNotIn('btnOK', lychee.calls)
        self.assertIn('The grid refuses this.', str(stopped.exception))  # what the box says

    def test_nothing_is_sent_to_the_grid_once_its_message_is_up(self):
        """Seen live (P1_1_C): a paste after the grid's message box came up ended Lychee."""
        for background in (True, False):
            lychee = GridLychee(background, refuses=1)
            with self.assertRaises(WorkflowError):
                lychee.fill_coded('processing', S1, CODES)
            self.assertEqual(lychee.moves.count('paste'), 1)
            self.assertEqual(lychee.moves[-1], 'paste')  # no click, key or copy after it

    def test_nothing_is_sent_to_the_grid_under_an_error_box_of_lychee(self):
        lychee = GridLychee(background=False)
        lychee.error_box = Box('Unknown Error Occurred.')
        with self.assertRaises(WorkflowError) as stopped:
            lychee.fill_coded('processing', S1, CODES)
        self.assertNotIn('paste', lychee.moves)
        self.assertIn('Error', str(stopped.exception))

    def test_the_wait_after_a_paste_lasts_while_lychee_is_working(self):
        lychee = GridLychee(background=False)
        used = iter([0, .5, 1.0, 1.4, 1.4, 1.4, 1.4, 1.4])  # processor seconds, read by read
        asked = []
        lychee.cpu_time = lambda: asked.append(1) or next(used)
        lychee.sleep = lambda seconds: None
        lychee.grid_wait('S1_C', 0, working=True)
        self.assertEqual(len(asked), 6)  # until two reads in a row showed no work
        asked.clear()
        lychee.grid_wait('S1_C', 0)       # not after a paste: no such wait
        self.assertEqual(asked, [])
        lychee.grid_box = Box('The grid refuses this.', lychee)
        with self.assertRaises(WorkflowError):
            lychee.grid_wait('S1_C', 0, working=True)

    def test_a_loop_item_is_written_like_any_other(self):
        lychee = GridLychee(background=False)
        loop = Item('P1_1', 'LOOP(NUMERIC)', '', 9, 5)
        lychee.fill_coded('processing', loop, [('1 ขวด', 'P1_1=1'), ('2 ขวด', 'P1_1=2')])
        self.assertEqual([(row[1], row[4]) for row in lychee.grid], [('1 ขวด', 'P1_1=1'), ('2 ขวด', 'P1_1=2')])
        self.assertEqual(lychee.value('Categorize 1', 'txtItemId'), 'P1_1_C')

    def test_cells_that_read_back_wrong_are_written_again_in_a_new_window(self):
        """Until 1.23.4 the run stopped here. Nothing of the window was confirmed, so it is
        cancelled and written again, as the Box of a scale item is (fill_box)."""
        lychee = GridLychee(background=True, wrong=True)
        real_window = lychee.window

        def window(pattern, parent=None, seconds=12):
            lychee.wrong = lychee.opened == 0  # only the first window takes the paste wrong
            return real_window(pattern, parent, seconds)

        lychee.window = window
        lychee.create_coded('processing', S1, CODES)
        self.assertEqual(lychee.opened, 2)
        self.assertEqual(lychee.calls, [
            'rbCategorize', 'btnAddCat', 'cancel Categorize 1',
            'rbCategorize', 'btnAddCat', 'rdoUse', 'btnGrammarCheck', 'OK', 'btnOK'])
        warned = [line for line in lychee.lines if line.startswith(WARN_MARK)]
        self.assertEqual(len(warned), 1)
        self.assertIn('S1_C', warned[0])
        self.assertIn('แถว 1 อ่านได้ “something else”', warned[0])  # what was read is told
        self.assertIn('S1_C · เขียนใหม่สำเร็จ', lychee.lines)

    def test_cells_that_keep_reading_back_wrong_stop_before_anything_is_confirmed(self):
        lychee = GridLychee(background=True, wrong=True)
        with self.assertRaises(WorkflowError) as stopped:
            lychee.create_coded('processing', S1, CODES)
        self.assertEqual(lychee.opened, WRITE_TRIES)
        self.assertNotIn('btnOK', lychee.calls)
        self.assertIn('อ่านได้ “something else”', str(stopped.exception))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_numeric_model ======
"""The Numeric screen's table: ticks, Types and what a run gets."""
import os
import unittest
import warnings

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from PyQt6.QtCore import Qt  # noqa: E402
from PyQt6.QtWidgets import QApplication  # noqa: E402

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from numeric_view import COL_CHECK, COL_UNIT, NumericModel

from rules import Item  # noqa: E402

ITEMS = [Item('S1', 'NUMERIC', 'S1 อายุ', 0, 5), Item('Q7', 'NUMERIC', 'Q7 รายได้', 1, 5),
         Item('Q9', 'LOOP(NUMERIC)', 'Q9 ครั้ง', 2, 5), Item('Q8', 'NUMERIC', 'Q8 คน', 3, 5)]
CHECK = Qt.ItemDataRole.CheckStateRole


def model(units=None):
    table = NumericModel()
    table.set_items(ITEMS, units)
    return table


class NumericModelTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_nothing_is_chosen_until_the_user_ticks(self):
        table = model({'S1': 'ปี', 'Q7': 'บาท'})
        self.assertEqual(table.plans(), [])  # a remembered Type alone does not choose the item
        table.setData(table.index(1, COL_CHECK), Qt.CheckState.Checked, CHECK)
        table.toggle(3)
        self.assertEqual(table.plans(), [('Q7', 'บาท'), ('Q8', '')])
        table.setData(table.index(3, COL_UNIT), ' คน ')
        self.assertEqual(table.plans(), [('Q7', 'บาท'), ('Q8', 'คน')])
        table.toggle(1)
        self.assertEqual(table.chosen(), ['Q8'])

    def test_select_all_takes_only_the_items_that_can_be_coded(self):
        table = model()
        table.set_status({'Q7': ('done', 'Q7_C มีอยู่แล้ว')})
        table.set_checked(range(4), True)
        self.assertEqual(table.chosen(), ['S1', 'Q9', 'Q8'])  # the loop too, not the one with Q7_C
        self.assertIsNone(table.data(table.index(1, COL_CHECK), CHECK))
        self.assertFalse(table.flags(table.index(1, COL_CHECK)) & Qt.ItemFlag.ItemIsUserCheckable)
        table.set_checked(range(4), False)
        self.assertEqual(table.chosen(), [])

    def test_an_item_whose_coded_item_appears_is_unticked(self):
        table = model()
        table.set_checked([0, 1], True)
        fired = []
        table.checksChanged.connect(lambda: fired.append(1))
        table.set_status({'S1': ('done', 'S1_C มีอยู่แล้ว'), 'Q7': ('ok', 'สร้าง Q7_C แล้ว')})
        self.assertEqual(table.chosen(), ['Q7'])
        self.assertTrue(fired)

    def test_the_settings_are_every_item_with_its_tick_and_type(self):
        table = model({'S1': 'ปี'})
        table.set_checked([0, 3], True)
        self.assertEqual(table.settings(), [('S1', 'S1 อายุ', True, 'ปี'), ('Q7', 'Q7 รายได้', False, ''),
                                            ('Q9', 'Q9 ครั้ง', False, ''), ('Q8', 'Q8 คน', True, '')])

    def test_a_setting_file_ticks_the_items_and_fills_in_the_types(self):
        table = model({'Q8': 'คน'})
        table.set_checked([1], True)  # Q7 is ticked here and not in the file
        ticked, typed, missing, blocked = table.restore(
            [('s1', True, ' ปี '), ('Q8', False, ''), ('ZZ', True, 'บาท')])
        self.assertEqual((ticked, typed, missing, blocked), (['S1'], ['S1'], ['ZZ'], []))
        self.assertEqual(table.plans(), [('S1', 'ปี'), ('Q7', '')])  # items not in the file stay
        self.assertEqual(table.units, {'Q8': 'คน', 'S1': 'ปี'})      # a blank Type keeps the Type
        self.assertEqual(table.restore([('S1', False, 'บาท')]), ([], ['S1'], [], []))
        self.assertEqual((table.chosen(), table.units['S1']), (['Q7'], 'บาท'))

    def test_a_setting_file_cannot_choose_what_cannot_be_coded(self):
        table = model()
        table.set_status({'Q7': ('done', 'Q7_C มีอยู่แล้ว')})
        ticked, typed, missing, blocked = table.restore(
            [('Q7', True, 'บาท'), ('Q9', True, 'ครั้ง'), ('Q8', True, 'คน'), ('S1', False, '')])
        self.assertEqual((ticked, typed, missing, blocked), (['Q9', 'Q8'], ['Q9', 'Q8'], [], ['Q7']))
        self.assertEqual(table.plans(), [('Q9', 'ครั้ง'), ('Q8', 'คน')])
        self.assertNotIn('Q7', table.units)

    def test_what_is_saved_is_what_comes_back(self):
        import os
        import tempfile

        from setting_file import read_settings, write_settings
        table = model({'S1': 'ปี', 'Q7': 'บาท'})
        table.set_checked([0, 3], True)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'setting.xlsx')
            write_settings(path, table.settings(), 'Demo')
            fresh = model()
            fresh.restore(read_settings(path))
        self.assertEqual(fresh.plans(), table.plans())
        self.assertEqual(fresh.units, table.units)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_one_window ======
"""One window of the program at a time, and a problem box that hands over the log: with no
log file and a queue that is kept, a second window and a lost log are the two ways left to
lose work."""
import os
import unittest
from unittest import mock

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from PyQt6.QtWidgets import QApplication, QMessageBox, QPushButton  # noqa: E402

import single_instance  # noqa: E402
from single_instance import claim, release, show_other, windows  # noqa: E402
from workbench import COPIED, COPY_LOG, problem_box  # noqa: E402

NAME = f'Local\\LycheeBoxStudio.test.{os.getpid()}'
PREFIX = 'Lychee Box Studio '
OWN = os.getpid()
# handle -> (visible, title, class, process)
DESK = {1: (True, 'Lychee Box Studio 1.22.0 · คิวงาน', 'Qt691QWindowIcon', 7001),
        2: (False, 'Lychee Box Studio 1.22.0', 'Qt691QWindowIcon', 7001),           # the hidden start menu
        3: (True, 'Lychee Box Studio', 'Qt691QWindowIcon', 7001),                   # a question box
        4: (True, 'Lychee Box Studio 1.22.0 - Explorer', 'CabinetWClass', 7002),    # a folder of that name
        5: (True, 'Lychee Box Studio 1.22.0', 'Qt691QWindowIcon', OWN),             # this program itself
        6: (True, 'ตรวจสอบหน้าจอ Lychee', 'Qt691QWindowIcon', 7001)}


def desk(windows_there=DESK, iconic=(), refuse=False):
    """The Windows calls single_instance makes, over a made-up desktop; -> (patches, calls)."""
    calls = []

    def each(see, _):
        for hwnd in windows_there:
            see(hwnd, None)

    def front(hwnd):
        if refuse:
            raise single_instance.win32gui.error(0, 'SetForegroundWindow', 'Access is denied.')
        calls.append(('front', hwnd))

    gui = mock.Mock()
    gui.error = single_instance.win32gui.error
    gui.EnumWindows = each
    gui.IsWindowVisible = lambda hwnd: windows_there[hwnd][0]
    gui.GetWindowText = lambda hwnd: windows_there[hwnd][1]
    gui.GetClassName = lambda hwnd: windows_there[hwnd][2]
    gui.IsIconic = lambda hwnd: hwnd in iconic
    gui.ShowWindow = lambda hwnd, how: calls.append(('show', hwnd, how))
    gui.SetForegroundWindow = front
    gui.FlashWindowEx = lambda hwnd, *_: calls.append(('flash', hwnd))
    process = mock.Mock()
    process.GetWindowThreadProcessId = lambda hwnd: (1, windows_there[hwnd][3])
    return (mock.patch.object(single_instance, 'win32gui', gui),
            mock.patch.object(single_instance, 'win32process', process)), calls


class OneWindowTest(unittest.TestCase):
    def test_the_second_start_does_not_get_the_place_and_an_ended_program_gives_it_back(self):
        first = claim(NAME)
        self.addCleanup(release, first)
        self.assertTrue(first)
        self.assertIsNone(claim(NAME))
        self.assertIsNone(claim(NAME))  # being refused does not take the place either
        release(first)
        again = claim(NAME)
        self.addCleanup(release, again)
        self.assertTrue(again)
        self.assertTrue(claim(NAME + '.other'))  # another name is another place

    def test_only_a_screen_of_another_program_of_this_kind_is_found(self):
        (gui, process), _ = desk()
        with gui, process:
            self.assertEqual(windows(PREFIX), [1])

    def test_the_open_program_comes_to_the_front_with_the_box_that_waits_in_it(self):
        (gui, process), calls = desk(iconic={1})
        with gui, process, mock.patch.object(single_instance._user32, 'GetLastActivePopup',
                                             return_value=6):
            self.assertTrue(show_other(PREFIX))
        self.assertEqual(calls, [('show', 1, single_instance.win32con.SW_RESTORE), ('front', 6)])

    def test_a_front_that_windows_refuses_blinks_and_no_window_says_so(self):
        (gui, process), calls = desk(refuse=True)
        with gui, process, mock.patch.object(single_instance._user32, 'GetLastActivePopup',
                                             return_value=None):
            self.assertTrue(show_other(PREFIX))
        self.assertEqual(calls, [('flash', 1)])
        (gui, process), calls = desk({5: DESK[5]})
        with gui, process:
            self.assertFalse(show_other(PREFIX))  # main() then says that the program is open
        self.assertEqual(calls, [])


class ProblemBoxTest(unittest.TestCase):
    def test_the_box_copies_the_log_and_stays_open_until_ok(self):
        app = QApplication.instance() or QApplication([])
        copies = []
        box = problem_box(None, 'ไม่พบหน้าต่าง Data Processing', lambda: copies.append('log'))
        self.assertEqual(box.text(), 'ไม่พบหน้าต่าง Data Processing')
        self.assertIn('ไม่เก็บไฟล์ Log', box.informativeText())
        box.show()
        buttons = {button.text(): button for button in box.findChildren(QPushButton)}
        self.assertIn(COPY_LOG, buttons)
        copy = buttons[COPY_LOG]
        copy.click()
        app.processEvents()
        self.assertEqual(copies, ['log'])
        self.assertTrue(box.isVisible())  # the message can still be read
        self.assertEqual(copy.text(), COPIED)
        copy.click()
        self.assertEqual(copies, ['log', 'log'])
        self.assertTrue(box.isVisible())
        self.assertIs(box.defaultButton(), box.button(QMessageBox.StandardButton.Ok))  # Enter closes
        self.assertIs(box.escapeButton(), box.button(QMessageBox.StandardButton.Ok))
        box.button(QMessageBox.StandardButton.Ok).click()
        app.processEvents()
        self.assertFalse(box.isVisible())


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_open_item ======
"""How an item is reached in Item Definition: Lychee's Find first, row by row as fallback."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from lychee_ui import FIND, FIND_TRIES, GRID_ITEMS, KeysDisturbed, Lychee

from errors import WorkflowError  # noqa: E402
from rules import Item  # noqa: E402

ITEM = Item('B1', 'SA', 'B1 label', 41, 5)


class FakeLychee(Lychee):
    """Item Definition stand-in: `lands` lists the item each Find Next selects (None: Find
    cannot be driven); the grid row walked to holds `at_row`."""

    def __init__(self, lands, at_row='B1'):
        super().__init__(lambda text: self.lines.append(text))
        self.lines, self.calls = [], []
        self.lands, self.at_row, self.selected = list(lands), at_row, ''

    def find_next(self, definition, text):
        self.calls.append(f'find {text}')
        landed = self.lands.pop(0) if self.lands else None
        if landed is None:
            return False
        self.selected = landed
        return True

    def show_tab(self, window, aid):
        self.calls.append(aid)

    def cell(self, window, anchor, row, column):
        self.calls.append(f'walk {row},{column}')
        self.selected = self.at_row

    def copy(self, window, seconds=3):
        return self.selected + '\r\n'

    def fixed(self, window, aid, visible_only=True):
        return aid

    def click(self, window, aid=None, title=None, kind=None, control=None):
        self.calls.append(aid)

    def window(self, pattern, parent=None, seconds=12):
        return f'editor:{self.selected}'

    def value(self, window, aid):
        return window.split(':', 1)[1]

    def dismiss_editor(self, editor, definition, button):
        self.calls.append(f'{button} {editor}')


class OpenItemTest(unittest.TestCase):
    def test_find_opens_the_exact_item(self):
        lychee = FakeLychee(['B1'])
        self.assertEqual(lychee.open_item('def', ITEM), 'editor:B1')
        self.assertEqual(lychee.calls, ['find B1', 'ribbonButtonEdit'])

    def test_a_longer_id_is_never_accepted(self):
        # Find lands on B10 and B11 before B1: each is cancelled, only B1 is kept.
        lychee = FakeLychee(['B10', 'B11', 'B1'])
        self.assertEqual(lychee.open_item('def', ITEM), 'editor:B1')
        self.assertEqual([c for c in lychee.calls if c.startswith('btnClose')],
                         ['btnClose editor:B10', 'btnClose editor:B11'])

    def test_walks_when_find_keeps_landing_elsewhere(self):
        lychee = FakeLychee(['B10'] * FIND_TRIES)
        self.assertEqual(lychee.open_item('def', ITEM), 'editor:B1')
        self.assertEqual(lychee.calls.count('find B1'), FIND_TRIES)
        self.assertIn('walk 41,5', lychee.calls)
        self.assertIn('tabPageItemList', lychee.calls)
        self.assertTrue(lychee.search)  # Find itself works: try it for the next item

    def test_find_that_cannot_be_driven_is_not_tried_again(self):
        lychee = FakeLychee([None, 'B1'])
        self.assertEqual(lychee.open_item('def', ITEM), 'editor:B1')
        self.assertFalse(lychee.search)
        self.assertEqual(lychee.open_item('def', ITEM), 'editor:B1')
        self.assertEqual(lychee.calls.count('find B1'), 1)
        self.assertEqual(lychee.calls.count('walk 41,5'), 2)

    def test_walk_stops_when_the_row_holds_another_item(self):
        lychee = FakeLychee([None], at_row='B10')
        with self.assertRaises(WorkflowError):
            lychee.open_item('def', ITEM)
        self.assertNotIn('ribbonButtonEdit', lychee.calls)


class Finder(Lychee):
    """Item Definition whose Find and Replace window comes after `after` Ctrl+F keys (or
    presses of the Find button); `disturbed`: that many Ctrl+F keys meet the real keyboard."""

    def __init__(self, background, after=1, disturbed=0, is_open=False):
        super().__init__(lambda text: self.lines.append(text))
        self.background, self.after, self.disturbed_keys = background, after, disturbed
        self.lines, self.calls, self.asked, self.is_open = [], [], 0, is_open

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        return 'Find and Replace' if pattern == FIND and self.is_open else None

    def ask(self):
        self.asked += 1
        self.is_open = self.asked >= self.after

    def fixed(self, window, aid, visible_only=True):
        return aid

    def click(self, window, aid=None, title=None, kind=None, control=None):
        self.calls.append(aid)
        self.ask()

    def point(self, window, anchor):
        self.calls.append(('click the grid', anchor))

    def keys(self, window, command, pause=None):
        self.calls.append(command)
        if self.disturbed_keys:
            self.disturbed_keys -= 1
            raise KeysDisturbed('ปุ่ม Shiftถูกกด')
        self.ask()

    def window(self, pattern, parent=None, seconds=12):
        found = self.find_window(pattern)
        if found is None:
            raise WorkflowError(f'รอ {pattern} เกินเวลา')
        return found

    def show_tab(self, window, aid, kind=None):
        pass

    def press_find_next(self, finder, text):
        self.calls.append(f'find next {text}')
        self.is_open = False

    def wait(self, description, fn, seconds=12, poll=None):
        return fn()


class FindWindowTest(unittest.TestCase):
    """Seen live 2026-12-07: Lychee's Find button types Ctrl+F with the real keyboard. In BG
    that key went to the user's program and the Find window never opened; Ctrl+F posted to
    Item Definition, after a posted click on its grid, opened it."""

    def test_bg_never_presses_the_button_that_types_with_the_real_keyboard(self):
        lychee = Finder(background=True)
        self.assertEqual(lychee.open_finder('def'), 'Find and Replace')
        self.assertEqual(lychee.calls, [('click the grid', GRID_ITEMS), '^f'])

    def test_preview_presses_the_button_as_before(self):
        lychee = Finder(background=False)
        self.assertEqual(lychee.open_finder('def'), 'Find and Replace')
        self.assertEqual(lychee.calls, ['ribbonButtonFind'])

    def test_a_find_window_that_is_open_is_used_as_it_is(self):
        for background in (True, False):
            lychee = Finder(background, is_open=True)
            self.assertEqual(lychee.open_finder('def'), 'Find and Replace')
            self.assertEqual(lychee.calls, [])

    def test_bg_sends_ctrl_f_once_more_when_the_window_does_not_come(self):
        for lychee in (Finder(background=True, after=2), Finder(background=True, disturbed=1)):
            self.assertEqual(lychee.open_finder('def'), 'Find and Replace')
            self.assertEqual(lychee.calls, [('click the grid', GRID_ITEMS), '^f', '^f'])

    def test_bg_without_a_find_window_walks_to_the_item_and_says_so(self):
        lychee = Finder(background=True, after=9)
        lychee.fixed = lambda window, aid, visible_only=True: Tab()
        self.assertFalse(lychee.find_next('def', 'B1'))
        self.assertEqual(lychee.calls.count('^f'), 2)
        self.assertNotIn('ribbonButtonFind', lychee.calls)
        self.assertIn('จะเลื่อนหาข้อในตารางแทน', lychee.lines[0])

    def test_bg_finds_the_item_through_the_posted_ctrl_f(self):
        lychee = Finder(background=True)
        lychee.fixed = lambda window, aid, visible_only=True: Tab()
        self.assertTrue(lychee.find_next('def', 'B1'))
        self.assertEqual(lychee.calls, [('click the grid', GRID_ITEMS), '^f', 'find next B1'])
        self.assertEqual(lychee.lines, [])


class Tab:
    @staticmethod
    def is_selected():
        return True


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_paste_quiet ======
"""A grid of Lychee is told to paste only when the clipboard has come to rest, and a message
of the grid itself no longer ends a run. Seen in a real run in BG (the 9th of 10 items):
right after the Box names were put on the clipboard and Ctrl+V was sent, the grid showed
'OpenClipboard Failed (CLIPBRD_E_CANT_OPEN)' in a SpreadsheetGear box, and the run stopped
with that box, Categorize and Data Processing left open. Measured on that machine: a
remote-desktop program opens the clipboard within 25 ms of a change, the clipboard history
of Windows about 205 ms after it."""
import unittest
import warnings
from unittest import mock

import clipboard
from clipboard import COPY_QUIET, PASTE_SETTLE, PasteWatch

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import (GRID_MESSAGE, LYCHEE_ERROR, PASTE_PATIENCE, PASTE_PUTS, WARN_MARK,
                           FillMismatch, Lychee)

from errors import UnsupportedItem, WorkflowError  # noqa: E402
from rules import Item  # noqa: E402

ITEM = Item('QDB_7', 'SA', '', 0, 0)
FAILED = 'OpenClipboard Failed (Exception from HRESULT: 0x800401D0 (CLIPBRD_E_CANT_OPEN))'


class Board:
    """The clipboard as the program sees it without opening it, and a clock."""

    def __init__(self):
        self.sequence, self.open, self.owner, self.now = 100, False, None, 50.0

    def patched(self):
        return mock.patch.multiple(clipboard, clipboard_sequence=lambda: self.sequence,
                                   clipboard_open=lambda: self.open)


class PasteWatchTests(unittest.TestCase):
    def setUp(self):
        self.board = Board()
        patched = self.board.patched()
        patched.start()
        self.addCleanup(patched.stop)
        self.watch = PasteWatch(clock=lambda: self.board.now)

    def test_nothing_is_pasted_before_the_watchers_have_had_their_time(self):
        self.board.now += PASTE_SETTLE - .01
        self.assertFalse(self.watch.ready())
        self.board.now += .02
        self.assertTrue(self.watch.ready())

    def test_an_open_clipboard_is_waited_for_and_then_left_alone_a_moment(self):
        self.board.now += PASTE_SETTLE
        self.board.open = True
        self.assertFalse(self.watch.ready())
        self.board.now += 1.0              # held for a second, as long as it takes
        self.assertFalse(self.watch.ready())
        self.board.open = False
        self.board.now += COPY_QUIET - .01
        self.assertFalse(self.watch.ready())
        self.board.now += .02
        self.assertTrue(self.watch.ready())

    def test_what_another_program_put_there_is_told(self):
        self.assertFalse(self.watch.replaced())
        self.board.sequence += 1
        self.assertTrue(self.watch.replaced())


class PutLychee(Lychee):
    """paste() with the keys left out: `script` is what happens to the clipboard at each
    poll of the wait; `sent` is when Ctrl+V went."""

    def __init__(self, board, script=()):
        super().__init__()
        self.board, self.script, self.puts, self.sent, self.warnings = board, list(script), [], [], []
        self.background, self.pid = True, 4242

    def clipboard_shortcut(self, window, key, settle=True):
        self.sent.append((key, round(self.board.now - 50.0, 3)))

    def warn(self, text):
        self.warnings.append(text)

    def sleep(self, seconds):
        self.board.now += seconds
        if self.script:
            self.script.pop(0)(self.board)


def user_copies(board):
    board.sequence += 1
    board.owner = 777


def opened(board):
    board.open = True


def let_go(board):
    board.open = False


def idle(board):
    pass


class PasteTests(unittest.TestCase):
    def paste(self, script=()):
        board = Board()
        lychee = PutLychee(board, script)

        def put(value):
            lychee.puts.append(value)
            board.sequence += 2
            board.owner = None

        with board.patched(), \
                mock.patch.object(lychee_ui, 'clipboard_text', put), \
                mock.patch.object(lychee_ui, 'clipboard_owner_pid', lambda: board.owner), \
                mock.patch.object(lychee_ui, 'clipboard_sequence', lambda: board.sequence), \
                mock.patch.object(clipboard.time, 'monotonic', lambda: board.now), \
                mock.patch.object(lychee_ui.time, 'monotonic', lambda: board.now):
            lychee.paste('grid', 'BB\r\nB2B')
        return lychee

    def test_ctrl_v_goes_only_after_the_clipboard_has_rested(self):
        lychee = self.paste()
        self.assertEqual(lychee.puts, ['BB\r\nB2B'])
        (key, after), = lychee.sent
        self.assertEqual(key, 'V')
        self.assertGreaterEqual(after, PASTE_SETTLE)
        self.assertLess(after, PASTE_SETTLE + .05)
        self.assertEqual(lychee.warnings, [])

    def test_a_program_holding_the_clipboard_is_waited_for(self):
        # Opened 20 ms after the text was put, let go a second later: the paste of the real
        # run would have met it.
        lychee = self.paste([idle, opened] + [idle] * 100 + [let_go])
        (_, after), = lychee.sent
        self.assertGreaterEqual(after, 1.03 + COPY_QUIET - 1e-6)
        self.assertEqual(lychee.puts, ['BB\r\nB2B'])

    def test_a_clipboard_that_never_rests_does_not_hold_the_run_for_ever(self):
        lychee = self.paste([opened])
        (_, after), = lychee.sent
        self.assertGreaterEqual(after, PASTE_PATIENCE)
        self.assertLess(after, PASTE_PATIENCE + .05)

    def test_what_the_user_copied_before_the_paste_is_replaced_by_the_value_again(self):
        lychee = self.paste([idle] * 5 + [user_copies])
        self.assertEqual(lychee.puts, ['BB\r\nB2B'] * 2)
        self.assertEqual(len(lychee.sent), 1)
        self.assertEqual(lychee.warnings, [])   # the grid got the value: nothing to tell

    def test_a_clipboard_replaced_every_time_is_pasted_after_all_and_told(self):
        lychee = self.paste([user_copies] * PASTE_PUTS)
        self.assertEqual(len(lychee.puts), PASTE_PUTS)
        self.assertEqual(len(lychee.sent), 1)
        self.assertEqual(len(lychee.warnings), 1)
        self.assertIn('Clipboard', lychee.warnings[0])


class Button:
    def __init__(self, name, box):
        self.name, self.box = name, box

    def window_text(self):
        return self.name

    def press(self):
        self.box.lychee.pressed.append(self.name)
        self.box.lychee.grid_box = None


class Box:
    """The grid's own message box."""
    handle = 0

    def __init__(self, lychee, text=FAILED, buttons=('OK',)):
        self.lychee, self.text, self.names = lychee, text, buttons

    def descendants(self, control_type=None):
        return [Button(name, self) for name in self.names]


class Refused(Lychee):
    """Lychee whose edit_box / write_weights does what `outcomes` say. 'box': the grid shows
    its message box and the step stops as it did in the real run."""

    def __init__(self, outcomes):
        super().__init__(lambda text: self.lines.append(text))
        self.outcomes, self.lines, self.pressed, self.closed = list(outcomes), [], [], []
        self.grid_box = self.error_box = self.editor = None
        self.calls = 0

    def step(self, window):
        self.calls += 1
        self.editor = window
        outcome = self.outcomes.pop(0)
        if outcome == 'box':
            self.grid_box = Box(self)
            raise WorkflowError('ส่งปุ่มให้หน้าต่าง Lychee เบื้องหลังไม่ได้: มีหน้าต่างหรือข้อความของ Lychee เปิดทับอยู่')
        if isinstance(outcome, Exception):
            raise outcome
        self.editor = None
        return outcome

    def edit_box(self, processing, item, scale, *, low_good=False, resume=False):
        return self.step('Categorize')

    def write_weights(self, definition, item, weights):
        return self.step('Edit Item')

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        if pattern == GRID_MESSAGE:
            return self.grid_box
        if pattern == LYCHEE_ERROR:
            return self.error_box
        return self.editor if self.editor and pattern == f'^{self.editor}$' else None

    def dialog(self, parent, titles=None):
        return self.grid_box

    def message_text(self, dialog):
        return dialog.text

    @staticmethod
    def press(control):
        control.press()
        return True

    def close_quietly(self, window, parent):
        self.closed.append(window)
        self.editor = None

    def dismiss_editor(self, editor, definition, button):
        self.closed.append((editor, button))
        self.editor = None

    def wait(self, description, fn, seconds=12, poll=None):
        value = fn()
        if not value:
            raise WorkflowError(description)
        return value


class BoxAfterGridMessageTests(unittest.TestCase):
    def test_the_box_of_the_real_run_is_closed_and_the_item_written_again(self):
        lychee = Refused(['box', True])
        self.assertTrue(lychee.fill_box('Data Processing', ITEM, 5))
        self.assertEqual((lychee.calls, lychee.pressed, lychee.closed), (2, ['OK'], ['Categorize']))
        self.assertTrue(lychee.lines[0].startswith(WARN_MARK + 'QDB_7 · ตารางของ Lychee แจ้งระหว่างเขียนกลุ่ม Box'))
        self.assertIn(FAILED, lychee.lines[0])
        self.assertIn('เขียนใหม่เอง', lychee.lines[0])
        self.assertEqual(lychee.lines[-1], 'QDB_7BOX · กรอกใหม่สำเร็จ')

    def test_a_second_message_stops_the_run_and_nothing_more_is_pressed(self):
        lychee = Refused(['box', 'box', True])
        with self.assertRaises(WorkflowError) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertIn('แจ้งอีกครั้งระหว่างเขียนกลุ่ม Box ของ QDB_7', str(stopped.exception))
        self.assertIn(FAILED, str(stopped.exception))
        self.assertEqual((lychee.calls, lychee.pressed, lychee.closed), (2, ['OK'], ['Categorize']))
        self.assertIsNotNone(lychee.grid_box)   # the second box is left for the user to see

    def test_with_lychees_error_box_open_nothing_is_touched(self):
        lychee = Refused(['box', True])
        lychee.error_box = 'Error - Lyche-Epoch'
        with self.assertRaises(WorkflowError) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertIn('ส่งปุ่มให้หน้าต่าง Lychee เบื้องหลังไม่ได้', str(stopped.exception))
        self.assertEqual((lychee.calls, lychee.pressed, lychee.closed), (1, [], []))

    def test_a_message_and_then_rows_that_read_back_wrong_are_both_written_again(self):
        lychee = Refused(['box', FillMismatch('ชื่อ Box ไม่ตรง'), True])
        self.assertTrue(lychee.fill_box('Data Processing', ITEM, 5))
        self.assertEqual((lychee.calls, lychee.closed), (3, ['Categorize', 'Categorize']))

    def test_a_box_that_cannot_be_closed_stops_the_run(self):
        lychee = Refused(['box', True])
        lychee.press = lambda control: False
        with self.assertRaises(WorkflowError) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertIn('ปิดข้อความของตาราง Lychee ไม่ได้', str(stopped.exception))
        self.assertEqual(lychee.closed, [])


class WeightAfterGridMessageTests(unittest.TestCase):
    def test_the_box_is_closed_edit_item_cancelled_and_the_weight_written_again(self):
        lychee = Refused(['box', (5, True, 'plan')])
        self.assertEqual(lychee.item_weights('Item Definition', ITEM), (5, True, 'plan'))
        self.assertEqual((lychee.pressed, lychee.closed), (['OK'], [('Edit Item', 'btnClose')]))
        self.assertTrue(lychee.lines[0].startswith(WARN_MARK + 'QDB_7 · ตารางของ Lychee แจ้งระหว่างใส่ Weight'))
        self.assertIn(FAILED, lychee.lines[0])
        self.assertEqual(lychee.lines[-1], 'QDB_7 · กรอกใหม่สำเร็จ')

    def test_a_second_message_stops_the_run(self):
        lychee = Refused(['box', 'box'])
        with self.assertRaises(WorkflowError) as stopped:
            lychee.item_weights('Item Definition', ITEM)
        self.assertNotIsInstance(stopped.exception, FillMismatch)
        self.assertIn('แจ้งอีกครั้งระหว่างใส่ Weight ของ QDB_7', str(stopped.exception))
        self.assertEqual(lychee.pressed, ['OK'])

    def test_with_lychees_error_box_open_nothing_is_touched(self):
        lychee = Refused(['box', (5, True, 'plan')])
        lychee.error_box = 'Error - Lyche-Epoch'
        with self.assertRaises(WorkflowError):
            lychee.item_weights('Item Definition', ITEM)
        self.assertEqual((lychee.pressed, lychee.closed), ([], []))

    def test_any_other_stop_is_not_tried_again(self):
        lychee = Refused([WorkflowError('หา Edit Item ไม่พบ'), (5, True, 'plan')])
        with self.assertRaises(WorkflowError):
            lychee.item_weights('Item Definition', ITEM)
        self.assertEqual(lychee.calls, 1)

    def test_an_item_that_cannot_get_a_box_is_still_left_out(self):
        lychee = Refused([UnsupportedItem('สเกลไม่ใช่ 5 7 หรือ 10')])
        with self.assertRaises(UnsupportedItem):
            lychee.item_weights('Item Definition', ITEM)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_queue ======
"""The work queue, and the run that does everything queued with one Update Data."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from lychee_ui import Lychee

from errors import Cancelled, WorkflowError  # noqa: E402
from rules import MODES, Answers  # noqa: E402
from work_queue import NUMERIC, T2B, WorkQueue  # noqa: E402

PROJECT = 'Lyche-Epoch <x:Demo>'


def filled():
    queue = WorkQueue()
    queue.add(T2B, PROJECT, 'Demo', [('Q1', 'high', 'Q1 ความพอใจ'), ('Q2', 'jr_mid', 'Q2 ความหวาน')])
    queue.add(NUMERIC, PROJECT, 'Demo', [('S1', 'ปี', 'S1 อายุ'), ('Q7', 'บาท', 'Q7 รายได้')])
    return queue


class WorkQueueTest(unittest.TestCase):
    def test_both_screens_add_to_one_queue(self):
        queue, changes = WorkQueue(), []
        queue.changed.connect(lambda: changes.append(len(queue)))
        self.assertEqual(queue.add(T2B, PROJECT, 'Demo', [('Q1', 'high', 'Q1')]), (1, 0))
        self.assertEqual(queue.add(NUMERIC, PROJECT, 'Demo', [('S1', 'ปี', 'S1')]), (1, 0))
        self.assertEqual((queue.project_name, changes), ('Demo', [1, 2]))
        self.assertEqual(queue.boxes(), (['Q1'], {'Q1': 'high'}))
        self.assertEqual(queue.coded(), [('S1', 'ปี')])
        self.assertIn('S1_C', queue.entries[1].plan)
        self.assertIn(MODES['high'].name, queue.entries[0].plan)

    def test_an_item_queued_again_takes_the_new_choice_and_keeps_its_place(self):
        queue = filled()
        queue.stage(T2B, [], [('Q1', 'สเกลไม่ใช่ 5 คะแนน')])
        self.assertEqual(queue.add(T2B, PROJECT, 'Demo', [('q1', 'low', 'Q1'), ('Q3', 'high', 'Q3')]),
                         (1, 1))
        self.assertEqual([(e.item_id, e.choice, e.state) for e in queue.entries if e.kind == T2B],
                         [('q1', 'low', 'wait'), ('Q2', 'jr_mid', 'wait'), ('Q3', 'high', 'wait')])

    def test_another_project_is_refused_until_the_queue_is_cleared(self):
        queue = filled()
        self.assertTrue(queue.other_project('Lyche-Epoch <x:Other>'))
        with self.assertRaises(ValueError):
            queue.add(T2B, 'Lyche-Epoch <x:Other>', 'Other', [('A1', 'high', '')])
        queue.clear()
        self.assertEqual((queue.project, len(queue)), ('', 0))
        self.assertFalse(queue.other_project('Lyche-Epoch <x:Other>'))

    def test_saved_parts_wait_for_update_data(self):
        queue = filled()
        queue.stage(T2B, ['Q1BOX'], [], [('Q2', 'ตั้ง Weight -2 -1 0 1 2 แล้ว')])
        self.assertEqual([(e.item_id, e.state) for e in queue.entries],
                         [('Q1', 'saved'), ('Q2', 'ok'), ('S1', 'wait'), ('Q7', 'wait')])
        self.assertTrue(queue.needs_update)
        self.assertEqual((queue.boxes(), queue.coded()), (None, [('S1', 'ปี'), ('Q7', 'บาท')]))
        queue.stage(NUMERIC, ['S1_C'], [('Q7', 'ไม่มีคำตอบ')], {'S1': Answers(('20', '21'), (3, 4))})
        self.assertEqual(queue.entries[2].note, 'สร้าง S1_C แล้ว · 2 Code')
        self.assertEqual(queue.counts(), {'wait': 0, 'saved': 2, 'ok': 1, 'skip': 1})
        queue.updated()
        self.assertFalse(queue.needs_update)
        self.assertEqual(queue.counts(), {'wait': 0, 'saved': 0, 'ok': 3, 'skip': 1})

    def test_clearing_what_is_finished_keeps_what_still_has_to_happen(self):
        queue = filled()
        queue.stage(T2B, ['Q1BOX'], [('Q2', 'ข้าม')])
        queue.clear(finished_only=True)
        self.assertEqual([(e.item_id, e.state) for e in queue.entries],
                         [('Q1', 'saved'), ('S1', 'wait'), ('Q7', 'wait')])
        queue.remove([queue.entries[1]])
        self.assertEqual([e.item_id for e in queue.entries], ['Q1', 'Q7'])
        self.assertEqual(queue.project, PROJECT)


class QueueLychee(Lychee):
    """Lychee with the steps of a queue run recorded instead of done. `boxes` / `coded`:
    what Data Processing makes; `planned`: the Numeric items with answers; `fail`: the
    step that stops ('boxes', 'coded' or 'save')."""

    def __init__(self, boxes=('Q1BOX',), planned=('S1',), coded=('S1_C',), fail=None,
                 eligible=('Q1', 'Q2')):
        super().__init__(lambda text: self.lines.append(text))
        self.lines, self.calls = [], []
        self.made_boxes, self.planned, self.made_coded = list(boxes), list(planned), list(coded)
        self.fail, self.eligible = fail, list(eligible)

    def shielded(self, expected, hidden, work):
        return work()

    def begin(self, expected):
        self.calls.append('begin')

    def wait(self, description, fn, seconds=12, poll=None):
        return True

    def main_view(self, aid, title):
        self.calls.append('open data processing')
        return 'processing'

    def close(self, window):
        self.calls.append(f'close {window}')

    def numeric_plan(self, plans, expected, progress):
        self.calls.append(f'read answers {[item_id for item_id, _ in plans]}')
        return self.planned, [('Q7', 'ไม่มีคำตอบ')], {'S1': 'answers'}

    def box_plan(self, selected_ids, expected, progress, modes):
        self.calls.append(f'weights {selected_ids} modes={sorted(modes)}')
        return self.eligible, [('Q3', 'สเกล 7 คะแนน')], [('Q4', 'ตั้ง Weight 1 2 3 4 5 แล้ว')]

    def make_boxes(self, win, eligible, skipped, progress, finished=None):
        self.calls.append(f'boxes {eligible}')
        finished.extend(self.made_boxes)
        if self.fail == 'boxes':
            raise WorkflowError('Lychee แจ้งข้อความที่ไม่คาดคิด')
        skipped.append(('Q2', 'ข้าม'))
        return finished

    def make_coded(self, win, planned, skipped, progress, finished=None):
        self.calls.append(f'coded {planned}')
        if self.fail == 'coded':
            raise WorkflowError('Syntax Check ค้าง')
        finished.extend(self.made_coded)
        return finished

    def check_listed(self, win, targets):
        self.calls.append(f'listed {targets}')

    def save_processing(self, win, progress):
        if self.fail == 'save':
            raise WorkflowError('Lychee ไม่ตอบ Saved')
        self.calls.append('save data processing')

    def update(self):
        self.calls.append('update data')


def run(lychee, boxes=(['Q1', 'Q2'], {'Q1': 'high', 'Q2': 'low'}), coded=(('S1', 'ปี'), ('Q7', 'บาท')),
        pending=False):
    staged, shown = [], []
    updated = lychee._queue(boxes, list(coded) if coded else None, PROJECT,
                            lambda percent, text: shown.append((round(percent), text)),
                            lambda kind, result: staged.append((kind, result)), pending)
    return updated, staged, shown


class QueueRunTest(unittest.TestCase):
    def test_one_data_processing_window_one_save_and_one_update_data(self):
        lychee = QueueLychee()
        updated, staged, shown = run(lychee)
        self.assertTrue(updated)
        self.assertEqual(lychee.calls, [
            'begin', "read answers ['S1', 'Q7']", "weights ['Q1', 'Q2'] modes=['q1', 'q2']",
            'open data processing', "boxes ['Q1', 'Q2']", "coded ['S1']", "listed ['S1_C']",
            'save data processing', 'update data'])
        self.assertEqual(staged, [
            ('t2b', ([], [('Q3', 'สเกล 7 คะแนน')], [('Q4', 'ตั้ง Weight 1 2 3 4 5 แล้ว')])),
            ('t2b', (['Q1BOX'], [('Q2', 'ข้าม')], [])),
            ('numeric', (['S1_C'], [('Q7', 'ไม่มีคำตอบ')], {'S1': 'answers'}))])
        self.assertEqual(shown[-1], (100, 'Update Data สำเร็จ'))
        self.assertEqual([percent for percent, _ in shown], sorted(percent for percent, _ in shown))

    def test_nothing_made_closes_without_saving_and_never_updates(self):
        lychee = QueueLychee(boxes=(), coded=())
        updated, staged, shown = run(lychee)
        self.assertFalse(updated)
        self.assertEqual(lychee.calls[-1], 'close processing')
        self.assertNotIn('save data processing', lychee.calls)
        self.assertNotIn('update data', lychee.calls)
        self.assertEqual([(kind, result[0]) for kind, result in staged],
                         [('t2b', []), ('t2b', []), ('numeric', [])])
        self.assertEqual(shown[-1][0], 100)

    def test_nothing_to_make_never_opens_data_processing(self):
        lychee = QueueLychee(planned=(), eligible=())
        updated, staged, _ = run(lychee)
        self.assertFalse(updated)
        self.assertNotIn('open data processing', lychee.calls)
        self.assertEqual([kind for kind, _ in staged], ['numeric', 't2b'])  # skipped, Weights

    def test_one_kind_alone(self):
        lychee = QueueLychee()
        updated, staged, _ = run(lychee, coded=None)
        self.assertEqual((updated, [kind for kind, _ in staged]), (True, ['t2b', 't2b']))
        self.assertEqual(lychee.calls[-3:], ["boxes ['Q1', 'Q2']", 'save data processing', 'update data'])
        lychee = QueueLychee()
        updated, staged, _ = run(lychee, boxes=None)
        self.assertEqual((updated, lychee.calls[1:]), (True, [
            "read answers ['S1', 'Q7']", 'open data processing', "coded ['S1']", "listed ['S1_C']",
            'save data processing', 'update data']))

    def test_an_update_left_over_from_a_stopped_queue_is_run(self):
        lychee = QueueLychee()
        updated, staged, _ = run(lychee, boxes=None, coded=None, pending=True)
        self.assertEqual((updated, staged, lychee.calls), (True, [], ['begin', 'update data']))

    def test_a_stop_after_boxes_were_made_says_they_are_not_saved(self):
        for fail in ('coded', 'save'):
            lychee = QueueLychee(fail=fail)
            staged = []
            with self.assertRaises(WorkflowError) as stopped:
                lychee._queue((['Q1', 'Q2'], {'Q1': 'high', 'Q2': 'low'}), [('S1', 'ปี')], PROJECT,
                              lambda percent, text: None,
                              lambda kind, result: staged.append((kind, result)), False)
            self.assertIn('Q1BOX', str(stopped.exception))
            self.assertIn('ยังไม่ได้บันทึก', str(stopped.exception))
            self.assertNotIn('update data', lychee.calls)
            # Only what Item Definition settled is reported: nothing of Data Processing is kept.
            self.assertEqual([(kind, result[0]) for kind, result in staged], [('t2b', [])])

    def test_a_stop_before_anything_was_made_is_passed_on_as_it_is(self):
        lychee = QueueLychee(boxes=(), fail='boxes')
        with self.assertRaises(WorkflowError) as stopped:
            run(lychee)
        self.assertEqual(str(stopped.exception), 'Lychee แจ้งข้อความที่ไม่คาดคิด')
        self.assertFalse(any(call.startswith('coded') for call in lychee.calls))

    def test_the_users_stop_stays_a_stop(self):
        lychee = QueueLychee()

        def stopped(win, planned, skipped, progress, finished=None):
            raise Cancelled('หยุดตามคำสั่งผู้ใช้')

        lychee.make_coded = stopped
        with self.assertRaises(Cancelled) as told:
            run(lychee)
        self.assertIn('Q1BOX', str(told.exception))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_real_keyboard ======
"""BG and a person at the real keyboard (1.23.5).

Windows writes the real keyboard's news into the key state of every input queue: a key that
went down on the real keyboard is set in the queue's key state at the next GetKeyState of a
thread on it, over what SetKeyboardState had put there. Tried with a hidden window of a
trial script (never Lychee), the keys posted as the program posts them: with the real Shift
held, each of 300 posted Down keys was worked on as Shift+Down; with Shift or Ctrl tapped
ten times a second, 1 to 7 of 300 posted keys got the wrong modifier and nothing said so.
With the sender of this version, in the same trial: none wrong without being told.

No real key is made here: what the real keyboard would do is put in by hand.
"""
import ctypes
import threading
import time
import unittest
import warnings
from unittest import mock

import win32con
import win32gui

import background
import posted_input
from posted_input import Blocked, Disturbed

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import (KEY_TRIES, WRITE_TRIES, FillMismatch, KeysDisturbed, Lychee, TIMINGS,
                           coded_fault, repeatable)

from errors import Cancelled, UnsupportedItem, WorkflowError  # noqa: E402
from rules import Item  # noqa: E402

SHIFT, CTRL, ALT, DOWN = 0x10, 0x11, 0x12, 0x28


class Receiver(threading.Thread):
    """A hidden window of this test on a thread of its own: it writes down the keys and the
    mouse messages it gets."""

    def __init__(self):
        super().__init__(daemon=True)
        self.hwnd, self.keys, self.mouse, self.ready = 0, [], [], threading.Event()

    def run(self):
        def handle(hwnd, message, wparam, lparam):
            if message in (win32con.WM_KEYDOWN, win32con.WM_KEYUP):
                self.keys.append(('down' if message == win32con.WM_KEYDOWN else 'up', wparam))
                return 0
            if message in (win32con.WM_MOUSEMOVE, win32con.WM_LBUTTONDOWN, win32con.WM_LBUTTONUP):
                self.mouse.append(message)
                return 0
            if message == win32con.WM_DESTROY:
                win32gui.PostQuitMessage(0)
                return 0
            return win32gui.DefWindowProc(hwnd, message, wparam, lparam)

        window_class = win32gui.WNDCLASS()
        window_class.lpszClassName = f'BoxStudioRealKeyboard{id(self)}'
        window_class.lpfnWndProc = handle
        atom = win32gui.RegisterClass(window_class)
        self.hwnd = win32gui.CreateWindowEx(background.NO_ACTIVATE, atom, 'real keyboard', win32con.WS_POPUP,
                                            0, 0, 10, 10, 0, 0, 0, None)
        self.ready.set()
        win32gui.PumpMessages()
        win32gui.UnregisterClass(atom, None)

    def presses(self):
        return [key for way, key in self.keys if way == 'down' and key not in (CTRL, SHIFT)]

    def close(self):
        if win32gui.IsWindow(self.hwnd):
            win32gui.PostMessage(self.hwnd, win32con.WM_CLOSE, 0, 0)
        self.join(3)


class KeyStateTests(unittest.TestCase):
    def test_every_key_that_changes_another_is_cleared(self):
        state = (ctypes.c_ubyte * 256)()
        for key in (SHIFT, 0xA0, 0xA1, CTRL, 0xA2, 0xA3, ALT, 0xA4, 0xA5, 0x5B, 0x5C, ord('A'), 0x01):
            state[key] = 0x81
        clear = posted_input.without_modifiers(state)
        self.assertEqual([clear[key] for key in posted_input.WATCHED], [1] * len(posted_input.WATCHED))
        self.assertEqual((clear[ord('A')], clear[0x01]), (0x81, 0x81))  # not theirs to change
        self.assertEqual(posted_input.without_modifiers(state, (0x01,))[0x01], 1)

    def test_the_key_state_is_set_and_a_change_is_seen(self):
        # On this thread's own queue: what take() sets is what kept() finds, until a key
        # of the watched ones is changed behind it.
        held = (ctypes.c_ubyte * 256)()
        held[SHIFT] = held[ALT] = 0x80
        posted_input.user32.SetKeyboardState(held)
        wanted = posted_input.take('^')
        self.assertTrue(wanted[CTRL] & 0x80 and wanted[0xA2] & 0x80)
        self.assertFalse(wanted[SHIFT] & 0x80 or wanted[ALT] & 0x80)
        self.assertEqual(posted_input.kept(wanted), [])
        changed = (ctypes.c_ubyte * 256)(*wanted)
        changed[SHIFT] |= 0x80
        changed[0x01] |= 0x80
        posted_input.user32.SetKeyboardState(changed)
        self.assertEqual(posted_input.kept(wanted), ['ปุ่ม Shift'])
        self.assertEqual(posted_input.kept(wanted, (0x01,)), ['ปุ่ม Shift', 'ปุ่มซ้ายของเมาส์'])
        posted_input.take()
        self.assertEqual(posted_input.kept(posted_input.take()), [])

    def test_a_key_held_on_the_real_keyboard_is_waited_for(self):
        answers = iter([['ปุ่ม Shift']] * 3 + [[]])
        told = []
        with mock.patch.object(posted_input, 'real_keys', lambda keys=None: next(answers)), \
                mock.patch.object(posted_input, 'HOLD_NOTE', 0):
            posted_input.wait_real_keys_up(held=told.append)
        self.assertEqual(told, [['ปุ่ม Shift']])  # said once, however long it lasts

    def test_a_key_that_is_never_let_go_stops_with_what_to_do(self):
        with mock.patch.object(posted_input, 'real_keys', lambda keys=None: ['ปุ่ม Alt']), \
                mock.patch.object(posted_input, 'HOLD_PATIENCE', .03):
            with self.assertRaises(Blocked) as stopped:
                posted_input.wait_real_keys_up()
        self.assertIn('ปุ่ม Alt', str(stopped.exception))
        self.assertIn('กดแล้วปล่อยปุ่มนั้นหนึ่งครั้ง', str(stopped.exception))

    def test_the_stop_signal_ends_the_wait(self):
        def check():
            raise Cancelled('stop')

        with mock.patch.object(posted_input, 'real_keys', lambda keys=None: ['ปุ่ม Ctrl']):
            with self.assertRaises(Cancelled):
                posted_input.wait_real_keys_up(check)


class DisturbedKeysTests(unittest.TestCase):
    def setUp(self):
        self.window = Receiver()
        self.window.start()
        self.assertTrue(self.window.ready.wait(5))
        self.addCleanup(self.window.close)
        patched = mock.patch.object(posted_input, 'real_keys', lambda keys=None: [])
        patched.start()  # whoever is at this machine's keyboard is not part of the test
        self.addCleanup(patched.stop)

    def test_the_key_state_is_set_before_every_key_not_once_a_command(self):
        taken = []
        real = posted_input.take
        with mock.patch.object(posted_input, 'take', lambda *args: taken.append(args) or real(*args)):
            posted_input.send(self.window.hwnd, '+{DOWN 5}^c')
        self.assertEqual(taken, [('+',)] * 5 + [('^',), ()])
        self.assertEqual(self.window.presses(), [DOWN] * 5 + [ord('C')])

    def test_a_real_key_that_got_into_a_key_stops_the_command_there(self):
        answers = iter([[], [], ['ปุ่ม Shift']])
        with mock.patch.object(posted_input, 'kept', lambda wanted, more=(): next(answers)):
            with self.assertRaises(Disturbed) as stopped:
                posted_input.send(self.window.hwnd, '^{HOME}{DOWN 9}{RIGHT 2}')
        self.assertEqual(stopped.exception.done, 2)  # Ctrl+Home and one Down were right
        self.assertIn('ปุ่ม Shift', str(stopped.exception))
        self.assertEqual(self.window.presses(), [0x24, DOWN, DOWN])  # nothing after the third
        # The modifier keys are not left down for what comes next.
        posted_input.send(self.window.hwnd, '{DOWN}')
        self.assertEqual(self.window.keys[-2:], [('down', DOWN), ('up', DOWN)])

    def test_a_held_key_makes_the_command_wait_and_then_it_goes(self):
        answers = iter([['ปุ่ม Ctrl'], ['ปุ่ม Ctrl'], []])
        told = []
        with mock.patch.object(posted_input, 'real_keys', lambda keys=None: next(answers, [])), \
                mock.patch.object(posted_input, 'HOLD_NOTE', 0):
            posted_input.send(self.window.hwnd, '{DOWN 2}', held=told.append)
        self.assertEqual(told, [['ปุ่ม Ctrl']])
        self.assertEqual(self.window.presses(), [DOWN, DOWN])

    def test_a_click_arrives_and_gives_the_mouse_back(self):
        background.post_click(self.window.hwnd, win32gui.ClientToScreen(self.window.hwnd, (3, 4)))
        time.sleep(.05)
        self.assertEqual(self.window.mouse, [win32con.WM_MOUSEMOVE, win32con.WM_LBUTTONDOWN,
                                             win32con.WM_LBUTTONUP])

    def test_a_window_that_a_message_box_has_disabled_gets_no_click(self):
        # A real run ended with a SpreadsheetGear box over Categorize: the keys after it
        # were refused, the click before them had no such check.
        win32gui.EnableWindow(self.window.hwnd, False)
        self.addCleanup(win32gui.EnableWindow, self.window.hwnd, True)
        with self.assertRaises(posted_input.Blocked):
            background.post_click(self.window.hwnd, win32gui.ClientToScreen(self.window.hwnd, (3, 4)))
        time.sleep(.05)
        win32gui.PumpWaitingMessages()
        self.assertEqual(self.window.mouse, [])

    def test_a_click_waits_for_the_mouse_buttons_too(self):
        asked = []
        with mock.patch.object(posted_input, 'wait_real_keys_up',
                               lambda check, held, keys: asked.append(keys)):
            background.post_click(self.window.hwnd, (0, 0))
        self.assertEqual(asked, [posted_input.REAL + posted_input.BUTTONS])

    def test_a_real_key_or_button_that_got_into_a_click_is_told(self):
        with mock.patch.object(posted_input, 'kept', lambda wanted, more=(): ['ปุ่มซ้ายของเมาส์']):
            with self.assertRaises(Disturbed) as stopped:
                background.post_click(self.window.hwnd, (0, 0))
        self.assertIn('ปุ่มซ้ายของเมาส์', str(stopped.exception))


class Window:
    handle = 77

    def window_text(self):
        return 'Categorize'


class Driven(Lychee):
    """Lychee in BG whose posted keys and clicks go as `outcomes` say: an exception is
    raised, anything else passes. The waits are written down, not waited."""

    def __init__(self, outcomes=()):
        super().__init__(lambda text: self.lines.append(text), timing=TIMINGS['fast'])
        self.background, self.lines, self.sent, self.slept = True, [], [], []
        self.outcomes = list(outcomes)

    def go(self, what):
        self.sent.append(what)
        outcome = self.outcomes.pop(0) if self.outcomes else None
        if isinstance(outcome, Exception):
            raise outcome

    def sleep(self, seconds):
        self.slept.append(seconds)

    def open_report(self):
        return ''

    @staticmethod
    def root(handle):
        return handle


def disturbed(name='ปุ่ม Shift'):
    return Disturbed(posted_input.disturbed_by([name]))


class SentAgainTests(unittest.TestCase):
    def setUp(self):
        self.lychee = Driven()
        for patched in (
                mock.patch.object(background, 'mark', lambda handle: None),
                mock.patch.object(posted_input, 'send',
                                  lambda hwnd, command, pause, check, held=None: self.lychee.go(command)),
                mock.patch.object(background, 'post_click',
                                  lambda hwnd, dest, check=None, held=None: self.lychee.go(dest))):
            patched.start()
            self.addCleanup(patched.stop)

    def test_what_may_be_sent_twice(self):
        for command in ('^{HOME}', '^{HOME}{DOWN 7}{RIGHT 4}', '^{HOME}^+{END}',
                        '^{HOME}+{RIGHT 3}+{DOWN 59}', '^a', '^c'):
            self.assertTrue(repeatable(command), command)
        for command in ('^v', '+{DOWN 4}', '{DOWN}', '{ENTER}'):
            self.assertFalse(repeatable(command), command)

    def test_keys_that_start_at_a_fixed_place_are_sent_again(self):
        self.lychee.outcomes = [disturbed(), disturbed('ปุ่ม Ctrl'), None]
        self.lychee.keys(Window(), '^{HOME}{DOWN 3}')
        self.assertEqual(self.lychee.sent, ['^{HOME}{DOWN 3}'] * 3)
        self.assertEqual(self.lychee.disturbed, 2)
        said = [line for line in self.lychee.lines if 'คีย์บอร์ดหรือเมาส์จริง' in line]
        self.assertEqual(len(said), 1)  # told once a run, and not as a warning
        self.assertFalse(said[0].startswith(lychee_ui.WARN_MARK))

    def test_a_copy_is_sent_again(self):
        self.lychee.outcomes = [disturbed(), None]
        self.lychee.clipboard_shortcut(Window(), 'C')
        self.assertEqual(self.lychee.sent, ['^c', '^c'])

    def test_a_paste_is_never_sent_twice(self):
        self.lychee.outcomes = [disturbed()]
        with self.assertRaises(KeysDisturbed) as stopped:
            self.lychee.clipboard_shortcut(Window(), 'V')
        self.assertEqual(self.lychee.sent, ['^v'])
        self.assertIsInstance(stopped.exception, FillMismatch)  # its window is written again
        self.assertIn('ปุ่ม Shift', str(stopped.exception))

    def test_a_selection_made_from_where_the_grid_stood_is_not_sent_twice(self):
        self.lychee.outcomes = [disturbed()]
        with self.assertRaises(KeysDisturbed):
            self.lychee.keys(Window(), '+{DOWN 4}')
        self.assertEqual(self.lychee.sent, ['+{DOWN 4}'])

    def test_sending_again_has_an_end(self):
        self.lychee.outcomes = [disturbed() for _ in range(KEY_TRIES + 3)]
        with self.assertRaises(KeysDisturbed):
            self.lychee.keys(Window(), '^{HOME}')
        self.assertEqual(len(self.lychee.sent), KEY_TRIES)

    def test_a_key_held_too_long_stops_the_step(self):
        self.lychee.outcomes = [Blocked('ปุ่ม Altถูกกดค้างเกิน 90 วินาที')]
        with self.assertRaises(WorkflowError) as stopped:
            self.lychee.keys(Window(), '^{HOME}')
        self.assertNotIsInstance(stopped.exception, FillMismatch)
        self.assertIn('ปุ่ม Alt', str(stopped.exception))

    def test_a_click_is_made_again_after_the_double_click_time(self):
        self.lychee.outcomes = [disturbed('ปุ่มซ้ายของเมาส์'), None]
        with mock.patch.object(lychee_ui.win32gui, 'GetDoubleClickTime', lambda: 500):
            self.lychee.click_at(Window(), (40, 50))
        self.assertEqual(self.lychee.sent, [(40, 50), (40, 50)])
        # The second click is on the spot of the first: sooner, WPF reads a double-click.
        self.assertTrue(any(.4 < seconds <= .58 for seconds in self.lychee.slept), self.lychee.slept)

    def test_a_click_that_is_disturbed_every_time_stops(self):
        self.lychee.outcomes = [disturbed() for _ in range(KEY_TRIES)]
        with mock.patch.object(lychee_ui.win32gui, 'GetDoubleClickTime', lambda: 500):
            with self.assertRaises(KeysDisturbed):
                self.lychee.click_at(Window(), (40, 50))
        self.assertEqual(len(self.lychee.sent), KEY_TRIES)

    def test_the_wait_for_a_held_key_is_said_once(self):
        self.lychee.keys_held(['ปุ่ม Shift'])
        self.lychee.keys_held(['ปุ่ม Ctrl'])
        self.assertEqual(len(self.lychee.lines), 1)
        self.assertIn('รอให้ปล่อยปุ่ม Shift', self.lychee.lines[0])


ITEM = Item('QDB_5', 'SA', '', 0, 0)


class Boxes(Lychee):
    """Lychee whose edit_box does what `outcomes` say, one window after the other."""

    def __init__(self, outcomes):
        super().__init__(lambda text: self.lines.append(text))
        self.outcomes, self.lines, self.closed, self.editor = list(outcomes), [], [], None

    def edit_box(self, processing, item, scale, *, low_good=False, resume=False):
        self.editor = f'Categorize {len(self.closed) + 1}'
        outcome = self.outcomes.pop(0)
        if isinstance(outcome, Exception):
            raise outcome
        return outcome

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        return self.editor if pattern == lychee_ui.CATEGORIZE else None

    def dialog(self, parent, titles=None):
        return None

    def close_quietly(self, window, parent):
        self.closed.append(window)
        self.editor = None

    def wait(self, description, fn, seconds=12, poll=None):
        return fn()


class WrittenAgainTests(unittest.TestCase):
    def test_a_box_whose_keys_were_disturbed_is_written_in_a_new_window(self):
        fault = KeysDisturbed('ปุ่ม Shiftถูกกดตรงกับจังหวะ')
        lychee = Boxes([fault, KeysDisturbed('อีกครั้ง'), True])
        self.assertTrue(lychee.fill_box('Data Processing', ITEM, 5))
        self.assertEqual(lychee.closed, ['Categorize 1', 'Categorize 2'])
        self.assertIn('ปุ่ม Shift', lychee.lines[0])
        self.assertEqual(lychee.lines[-1], 'QDB_5BOX · กรอกใหม่สำเร็จ')

    def test_writing_a_box_again_has_an_end(self):
        lychee = Boxes([FillMismatch(f'ครั้งที่ {n}') for n in range(1, WRITE_TRIES + 2)])
        with self.assertRaises(FillMismatch) as stopped:
            lychee.fill_box('Data Processing', ITEM, 5)
        self.assertEqual(str(stopped.exception), f'ครั้งที่ {WRITE_TRIES}')
        self.assertEqual(len(lychee.closed), WRITE_TRIES - 1)  # the last window is left to be seen


class Weights(Lychee):
    """Lychee whose write_weights does what `outcomes` say; `left`: an Edit Item window is
    still open after a fault."""

    def __init__(self, outcomes, left=None):
        super().__init__(lambda text: self.lines.append(text))
        self.outcomes, self.left, self.lines, self.cancelled = list(outcomes), left, [], []

    def write_weights(self, definition, item, weights):
        outcome = self.outcomes.pop(0)
        if isinstance(outcome, Exception):
            raise outcome
        return outcome

    def find_window(self, pattern, parent=None, titles=None, owned=None):
        return self.left if pattern == r'^Edit Item$' else None

    def dismiss_editor(self, editor, definition, button):
        self.cancelled.append((editor, button))
        self.left = None


class WeightAgainTests(unittest.TestCase):
    def test_a_weight_that_came_back_wrong_is_written_again(self):
        lychee = Weights([FillMismatch('ใส่ Weight 1 2 3 4 5 ไม่สำเร็จ (Lychee แสดง 1 2 – – –)'), (5, True, 'plan')])
        self.assertEqual(lychee.item_weights('Item Definition', ITEM), (5, True, 'plan'))
        self.assertTrue(lychee.lines[0].startswith(lychee_ui.WARN_MARK + 'QDB_5 · ใส่ Weight'))
        self.assertIn('Lychee แสดง 1 2 – – –', lychee.lines[0])
        self.assertEqual(lychee.lines[1], 'QDB_5 · กรอกใหม่สำเร็จ')

    def test_an_edit_item_left_open_by_disturbed_keys_is_cancelled_first(self):
        lychee = Weights([KeysDisturbed('ปุ่ม Ctrlถูกกด'), (5, True, 'plan')], left='Edit Item')
        lychee.item_weights('Item Definition', ITEM)
        self.assertEqual(lychee.cancelled, [('Edit Item', 'btnClose')])

    def test_an_item_whose_weight_never_holds_is_left_out_and_the_run_goes_on(self):
        lychee = Weights([FillMismatch(f'ครั้งที่ {n}') for n in range(1, WRITE_TRIES + 1)])
        with self.assertRaises(UnsupportedItem) as left_out:
            lychee.item_weights('Item Definition', ITEM)
        self.assertEqual(str(left_out.exception), f'ครั้งที่ {WRITE_TRIES}')
        self.assertNotIsInstance(left_out.exception, FillMismatch)

    def test_a_weight_that_is_right_the_first_time_says_nothing(self):
        lychee = Weights([(5, False, 'plan')])
        lychee.item_weights('Item Definition', ITEM)
        self.assertEqual(lychee.lines, [])


class CodedFaultTests(unittest.TestCase):
    ROWS = [('20 ปี', 'S1=20'), ('21 ปี', 'S1=21')]

    @staticmethod
    def grid(*pairs):
        return [[str(n), label, 'Valid', '', condition, ''] for n, (label, condition) in enumerate(pairs, 1)]

    def test_the_rows_as_written_have_no_fault(self):
        self.assertIsNone(coded_fault('S1_C', self.grid(*self.ROWS), self.ROWS))
        self.assertIsNone(coded_fault('S1_C', self.grid(('20 ปี', 'S1 = 20'), ('21 ปี', 's1=21')), self.ROWS))

    def test_a_wrong_cell_is_told_with_what_was_read(self):
        fault = coded_fault('S1_C', self.grid(('20 ปี', 'S1=20'), ('v', '')), self.ROWS)
        self.assertIn('ชื่อ Code หรือเงื่อนไขของ S1_C ที่กรอกไม่ตรง ระบบหยุดก่อนบันทึก', fault)
        self.assertIn('แถว 2 อ่านได้ “v” เงื่อนไข “(ว่าง)” ควรเป็น “21 ปี” เงื่อนไข “S1=21”', fault)

    def test_a_wrong_number_of_rows_is_told(self):
        fault = coded_fault('S1_C', self.grid(self.ROWS[0]), self.ROWS)
        self.assertIn('อ่านได้ 1 แถว ควรเป็น 2 แถว', fault)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_result_text ======
"""The finished message of a run that only set Weights."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from main import weight_summary


class WeightSummaryTest(unittest.TestCase):
    def test_says_what_was_written_and_what_was_skipped(self):
        text = weight_summary([('J1', 'ตั้ง Weight -2 -1 0 1 2 แล้ว'),
                               ('J2', 'Weight เป็น 1 2 3 4 5 อยู่แล้ว')],
                              [('J3', 'มี Weight ที่แถว NA')])
        self.assertIn('ตั้ง Weight เสร็จ 2 ข้อ', text)
        self.assertIn('บันทึก Weight ใน Item Definition แล้ว 1 ข้อ', text)
        self.assertIn('• J1: ตั้ง Weight -2 -1 0 1 2 แล้ว', text)
        self.assertIn('ข้าม 1 ข้อ\n• J3: มี Weight ที่แถว NA', text)

    def test_nothing_written_is_not_called_saved(self):
        text = weight_summary([('J2', 'Weight เป็น 1 2 3 4 5 อยู่แล้ว')], [])
        self.assertIn('ไม่มีอะไรต้องบันทึก', text)
        self.assertNotIn('ข้าม', text)

    def test_long_lists_are_cut(self):
        rows = [(f'Q{n}', 'ตั้ง Weight 1 2 3 4 5 แล้ว') for n in range(1, 13)]
        text = weight_summary(rows, [])
        self.assertIn('• Q8:', text)
        self.assertNotIn('• Q9:', text)
        self.assertIn('และอีก 4 ข้อ', text)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_rules ======
import unittest

from errors import UnsupportedItem
from rules import (MODES, Item, box_conditions, boxes, category_details, code_range,
                   derive_condition, mode_weights, parse_catalog, parse_category_list, plan_weights,
                   scale_key, visible_condition)


def categories(*rows, start=1):
    return [(start + index, list(row)) for index, row in enumerate(rows)]


def scale_rows(scale, weights=None, na=True):
    weights = weights or [''] * scale
    rows = [[str(n), f'Label {n}', weights[n - 1], 'Valid'] for n in range(1, scale + 1)]
    if na:
        rows.append(['99', 'Not answered', '', 'NA'])
    return rows


class BoxesTest(unittest.TestCase):
    # The Top Boxes come before the Bottom ones: the order their rows are written in.
    def test_five_point(self):
        self.assertEqual(boxes(5), [('TB', (5,)), ('T2B', (4, 5)), ('BB', (1,)), ('B2B', (1, 2))])

    def test_ten_point(self):
        self.assertEqual(boxes(10), [
            ('TB', (10,)), ('T2B', (9, 10)), ('T3B', (8, 9, 10)),
            ('BB', (1,)), ('B2B', (1, 2)), ('B3B', (1, 2, 3))])

    def test_seven_point(self):
        self.assertEqual([name for name, _ in boxes(7)], ['TB', 'T2B', 'T3B', 'BB', 'B2B', 'B3B'])

    def test_unsupported_scale(self):
        with self.assertRaises(ValueError):
            boxes(6)

    def test_low_is_good_swaps_top_and_bottom(self):
        self.assertEqual(boxes(5, low_good=True),
                         [('TB', (1,)), ('T2B', (1, 2)), ('BB', (5,)), ('B2B', (4, 5))])
        self.assertEqual(boxes(7, low_good=True), [
            ('TB', (1,)), ('T2B', (1, 2)), ('T3B', (1, 2, 3)),
            ('BB', (7,)), ('B2B', (6, 7)), ('B3B', (5, 6, 7))])


class CatalogTest(unittest.TestCase):
    def test_reads_sa_and_loop_and_keeps_every_id(self):
        rows = [
            ['Item ID', 'Item Type', 'Label'],
            ['Q1', 'SA', 'Satisfaction'],
            ['Q2', 'MA', 'Brands used'],
            ['Q3', 'LOOP (SA)', 'Rating by brand'],
            ['Q1BOX', 'SA', 'Top box'],
            ['9bad', 'SA', 'Not an id'],
        ]
        items, all_ids = parse_catalog(rows)
        self.assertEqual(sorted(items), ['q1', 'q1box', 'q3'])
        self.assertEqual(items['q3'], Item('Q3', 'LOOP(SA)', 'Rating by brand', 3, 0))
        self.assertEqual(items['q3'].kind_label, 'Loop SA')
        self.assertIn('q2', all_ids)
        self.assertNotIn('9bad', all_ids)


class CategoryListTest(unittest.TestCase):
    ROWS = [
        ['S1', 'Numeric', 'Item', '', 'S1 Age', '', '', ''],
        ['S1', 'Numeric', 'Category', '', 'NA', '', '', 'NA'],
        ['S2', 'SA', 'Item', '', 'S2 Gender', '', '', ''],
        ['S2', 'SA', 'Category', '1', 'Female', '', '', ''],
        ['S2', 'SA', 'Category', '2', 'Male', '', '', ''],
        ['B2', 'Loop(SA)', 'Item', '', 'B2 Satisfaction', '', '', '', '128', 'ACD0047'],
        ['B2', 'Loop(SA)', 'Category', '1', 'Low', '', '', '', '13', 'ACD0047'],
        ['B2(1)', 'SA', 'Item', '', 'Easy Money', '', '', ''],
        ['B6', 'SA', 'Item', '', 'Brand effect', '', '', ''],
        ['S2BOX', 'SA', 'Item', '', 'S2BOX', '', '', ''],
    ]

    def test_items_ids_and_codes(self):
        items, all_ids, codes = parse_category_list(self.ROWS)
        self.assertEqual([(i.id, i.kind, i.label) for i in items],
                         [('S2', 'SA', 'Gender'), ('B2', 'LOOP(SA)', 'Satisfaction'),
                          ('B6', 'SA', 'Brand effect')])
        self.assertEqual(all_ids, {'s1', 's2', 'b2', 'b6', 's2box'})
        self.assertEqual(codes['s2'].last, '2 Male')
        self.assertEqual(items[1].target, 'B2BOX')


class WeightTest(unittest.TestCase):
    def test_needs_fill(self):
        plan = plan_weights(categories(*scale_rows(7)))
        self.assertEqual((plan.scale, plan.valid, plan.first_row, plan.needs_fill),
                         (7, tuple(range(1, 8)), 1, True))

    def test_already_filled(self):
        plan = plan_weights(categories(*scale_rows(5, ['1', '2', '3', '4', '5.0'])))
        self.assertFalse(plan.needs_fill)

    def test_wrong_weight(self):
        with self.assertRaises(UnsupportedItem):
            plan_weights(categories(*scale_rows(5, ['1', '2', '9', '', ''])))

    def test_weight_on_na(self):
        rows = scale_rows(5)
        rows[-1][2] = '0'
        with self.assertRaises(UnsupportedItem):
            plan_weights(categories(*rows))

    def test_unsupported_scale(self):
        with self.assertRaises(UnsupportedItem):
            plan_weights(categories(*scale_rows(6)))

    def test_just_right_weights(self):
        self.assertEqual(mode_weights('asc', 5), (1, 2, 3, 4, 5))
        self.assertEqual(mode_weights('desc', 5), (5, 4, 3, 2, 1))
        self.assertEqual(mode_weights('mid', 5), (-2, -1, 0, 1, 2))
        self.assertEqual(mode_weights('mid', 7), (-3, -2, -1, 0, 1, 2, 3))
        with self.assertRaises(UnsupportedItem):
            mode_weights('mid', 10)

    def test_just_right_overwrites_other_weights(self):
        rows = categories(*scale_rows(5, ['1', '2', '3', '4', '5']))
        plan = plan_weights(rows, 'mid')
        self.assertTrue(plan.needs_fill)
        self.assertEqual(plan.target, (-2, -1, 0, 1, 2))
        self.assertEqual(plan.previous, ('1', '2', '3', '4', '5'))
        self.assertFalse(plan_weights(rows, 'asc').needs_fill)
        self.assertTrue(plan_weights(rows, 'desc').needs_fill)

    def test_just_right_already_set(self):
        rows = categories(*scale_rows(5, ['-2', '-1', '0', '1', '2.0']))
        self.assertFalse(plan_weights(rows, 'mid').needs_fill)
        with self.assertRaises(UnsupportedItem):  # the plain modes never change a Weight
            plan_weights(rows)

    def test_just_right_leaves_na_weight_alone(self):
        rows = scale_rows(5)
        rows[-1][2] = '0'
        with self.assertRaises(UnsupportedItem):
            plan_weights(categories(*rows), 'desc')

    def test_modes(self):
        self.assertEqual([m.key for m in MODES.values() if not m.box], ['jr_high', 'jr_low', 'jr_mid'])
        self.assertTrue(MODES['jr_low_box'].low_good and MODES['low'].low_good)
        self.assertFalse(MODES['jr_mid_box'].low_good)  # T2B = 4|5
        self.assertEqual(dict(boxes(5, MODES['jr_mid_box'].low_good))['T2B'], (4, 5))

    def test_scores_must_start_the_table(self):
        rows = [['0', 'Intro', '', 'NA'], *scale_rows(5, na=False)]
        with self.assertRaises(UnsupportedItem):
            plan_weights(categories(*rows))


class CodeRangeTest(unittest.TestCase):
    def test_range_skips_na(self):
        found = code_range(categories(*scale_rows(5)))
        self.assertEqual((found.first, found.last, found.count), ('1 Label 1', '5 Label 5', 5))
        self.assertIn('99 Not answered  (NA)', found.detail)

    def test_without_valid_rows_uses_all(self):
        found = code_range(categories(['1', 'Yes', '', ''], ['2', 'No', '', '']))
        self.assertEqual((found.first, found.last, found.count), ('1 Yes', '2 No', 2))

    def test_category_detail_list(self):
        rows = [
            ['Item ID', 'Item Type', 'Kind', 'Code', 'Label', '', '', 'Type'],
            ['S1', 'Numeric', 'Item', '', 'S1 Age', '', '', ''],
            ['S1', 'Numeric', 'Category', '', 'NA', '', '', 'NA'],
            ['B2', 'Loop(SA)', 'Item', '', 'B2 Satisfaction', '', '', '', '128', 'ACD0047'],
            ['B2', 'Loop(SA)', 'Category', '1', 'Not at all', '', '', '', '13', 'ACD0047'],
            ['B2', 'Loop(SA)', 'Category', '2', 'Somewhat', '', '', '', '10', 'ACD0047'],
            ['B2', 'Loop(SA)', 'Category', '3', 'Very', '', '', '', '4', 'ACD0047'],
            ['B2', 'Loop(SA)', 'Category', '4', 'NA', 'NA', '', 'NA', '2', 'ACD0047'],
        ]
        found = category_details(rows)
        self.assertEqual(set(found), {'b2'})
        self.assertEqual((found['b2'].first, found['b2'].last, found['b2'].count),
                         ('1 Not at all', '3 Very', 3))
        self.assertIn('4 NA  (NA)', found['b2'].detail)


class ConditionTest(unittest.TestCase):
    def test_visible_condition(self):
        self.assertEqual(visible_condition('Q1', 'Q1=1|2|3'), (1, 2, 3))
        self.assertEqual(visible_condition('Q1', ' q1 = 4 | 5 '), (4, 5))
        self.assertEqual(visible_condition('Q1', 'Q10=1'), ())
        self.assertEqual(visible_condition('Q1', 'Q1=1 AND Q2=1'), ())

    def test_derive_keeps_style(self):
        self.assertEqual(derive_condition('Q1', 'Q1=1|2|3', (1, 2)), 'Q1=1|2')
        self.assertEqual(derive_condition('Q1', 'Q1 = 5 | 6 | 7', (6, 7)), 'Q1 = 6 | 7')
        self.assertEqual(derive_condition('Q1', 'Q1=7', (6, 7)), 'Q1=6|7')

    def test_box_conditions_seven_point(self):
        known = {(1, 2, 3): 'Q7=1|2|3', (5, 6, 7): 'Q7=5|6|7',
                 **{(n,): f'Q7={n}' for n in range(1, 8)}}
        self.assertEqual(box_conditions('Q7', 7, known), [
            'Q7=7', 'Q7=6|7', 'Q7=5|6|7', 'Q7=1', 'Q7=1|2', 'Q7=1|2|3'])

    def test_box_conditions_five_point_uses_topbox_text(self):
        known = {(1, 2): 'Q5=1|2', (4, 5): 'Q5=4|5', **{(n,): f'Q5={n}' for n in range(1, 6)}}
        self.assertEqual(box_conditions('Q5', 5, known),
                         ['Q5=5', 'Q5=4|5', 'Q5=1', 'Q5=1|2'])

    def test_box_conditions_low_is_good(self):
        known = {(1, 2, 3): 'Q7=1|2|3', (5, 6, 7): 'Q7=5|6|7',
                 **{(n,): f'Q7={n}' for n in range(1, 8)}}
        self.assertEqual(box_conditions('Q7', 7, known, low_good=True), [
            'Q7=1', 'Q7=1|2', 'Q7=1|2|3', 'Q7=7', 'Q7=6|7', 'Q7=5|6|7'])

    def test_a_scale_is_known_by_its_name_or_key_however_it_is_typed(self):
        for mode in MODES.values():
            self.assertEqual((scale_key(mode.name), scale_key(mode.key)), (mode.key, mode.key))
        self.assertEqual(scale_key('  jr -2...+2 '), 'jr_mid')
        self.assertEqual(scale_key('JR −2…+2 + T2B'), 'jr_mid_box')  # a real minus sign, spaces
        self.assertEqual(scale_key('JR มากดี + t2b'), 'jr_high_box')
        self.assertIsNone(scale_key('ดีมาก'))
        self.assertIsNone(scale_key(''))

    def test_box_conditions_need_a_template(self):
        with self.assertRaises(ValueError):
            box_conditions('Q5', 5, {(1,): 'Q5=1'})


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_run_modes ======
"""The run's choices per scale mode, with Lychee's windows replaced by a stand-in."""
import unittest
import warnings

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from lychee_ui import Lychee

from errors import UnsupportedItem  # noqa: E402
from rules import Item, plan_weights  # noqa: E402

WEIGHTS = {'q1': ['', '', '', '', ''], 'q2': ['1', '2', '3', '4', '5'], 'q3': ['1', '2', '3', '4', '5'],
           'q4': ['-2', '-1', '0', '1', '2'], 'q5': ['', '', '', '', '']}


class FakeLychee(Lychee):
    """Lychee with every window action recorded instead of done."""

    def __init__(self):
        super().__init__(lambda text: self.lines.append(text))
        self.lines, self.calls, self.boxes = [], [], []

    def attach(self, expected=None):
        pass

    def find_window(self, *args, **kwargs):
        return None

    def no_open_message(self):
        pass

    def show_tab(self, window, aid):
        pass

    def main_view(self, aid, title):
        self.calls.append(aid)
        return aid

    def catalog(self, win):
        items = {key: Item(key.upper(), 'SA', key, index, 0) for index, key in enumerate(WEIGHTS)}
        return items, set(items) | {'q5box'}

    def item_weights(self, definition, item, weights='code'):
        rows = [(n, [str(n), f'L{n}', WEIGHTS[item.id.casefold()][n - 1], 'Valid']) for n in range(1, 6)]
        plan = plan_weights(rows, weights)
        return plan.scale, plan.needs_fill, plan

    def save_definition(self, definition):
        self.calls.append('save definition')

    def close(self, window):
        self.calls.append(f'close {window}')

    def wait(self, description, fn, seconds=12, poll=None):
        return True

    def table_at(self, window, anchor):
        return [['Processing List'], ['x']]

    def create_box(self, processing, item, scale):
        self.boxes.append(('create', item.id, scale))

    def edit_box(self, processing, item, scale, *, low_good=False, resume=False):
        self.boxes.append(('edit', item.id, low_good))
        return True

    def click(self, *args, **kwargs):
        pass

    def message(self, *args, **kwargs):
        pass

    def update(self):
        self.calls.append('update data')


def run(selected, modes):
    lychee = FakeLychee()
    return lychee, lychee.run(selected, None, modes=modes)


class RunModesTest(unittest.TestCase):
    def test_weight_only_modes_never_open_data_processing(self):
        lychee, (finished, skipped, weighted) = run(
            ['Q1', 'Q2', 'Q3'], {'Q1': 'jr_mid', 'Q2': 'jr_low', 'Q3': 'jr_high'})
        self.assertEqual((finished, skipped), ([], []))
        self.assertEqual(weighted, [('Q1', 'ตั้ง Weight -2 -1 0 1 2 แล้ว'),
                                    ('Q2', 'ตั้ง Weight 5 4 3 2 1 แล้ว'),
                                    ('Q3', 'Weight เป็น 1 2 3 4 5 อยู่แล้ว')])
        self.assertEqual(lychee.calls, ['btnEditItem4Editor', 'save definition',
                                        'close btnEditItem4Editor'])
        self.assertEqual(lychee.boxes, [])
        self.assertTrue(any('Q2 · Weight เดิม 1 2 3 4 5 → ใส่ 5 4 3 2 1' in line for line in lychee.lines))

    def test_box_modes_pick_the_top_side(self):
        lychee, (finished, skipped, weighted) = run(
            ['Q1', 'Q2', 'Q3', 'Q4'],
            {'Q1': 'jr_low_box', 'Q2': 'jr_mid_box', 'Q3': 'low', 'Q4': 'jr_mid'})
        self.assertEqual(finished, ['Q1BOX', 'Q2BOX', 'Q3BOX'])
        self.assertEqual(weighted, [('Q4', 'Weight เป็น -2 -1 0 1 2 อยู่แล้ว')])
        self.assertEqual([call for call in lychee.boxes if call[0] == 'edit'],
                         [('edit', 'Q1', True), ('edit', 'Q2', False), ('edit', 'Q3', True)])
        self.assertIn('update data', lychee.calls)

    def test_plain_mode_still_skips_other_weights_and_existing_box(self):
        lychee, (finished, skipped, weighted) = run(['Q4', 'Q5'], {})
        self.assertEqual(finished, [])
        self.assertEqual([item_id for item_id, _ in skipped], ['Q4', 'Q5'])
        self.assertIn('มีอยู่แล้ว', skipped[1][1])
        self.assertNotIn('save definition', lychee.calls)

    def test_weight_only_mode_ignores_an_existing_box(self):
        _, (finished, skipped, weighted) = run(['Q5'], {'Q5': 'jr_high'})
        self.assertEqual((finished, skipped), ([], []))
        self.assertEqual(weighted, [('Q5', 'ตั้ง Weight 1 2 3 4 5 แล้ว')])

    def test_even_scale_has_no_middle(self):
        rows = [(n, [str(n), 'L', '', 'Valid']) for n in range(1, 11)]
        with self.assertRaises(UnsupportedItem):
            plan_weights(rows, 'mid')


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_run_or_queue ======
"""Run was pressed where the queue was meant: on a screen whose items can be queued, Run asks
"add to the queue or run now" every time, before anything is done in Lychee."""
import os
import unittest

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from workbench import QUEUE_ADD_TEXT, QUEUE_OPEN_TEXT, Workbench  # noqa: E402


class Button:
    def __init__(self, enabled):
        self.enabled = enabled

    def isEnabled(self):
        return self.enabled


class Queue:
    def __init__(self, waiting):
        self.count = waiting

    def waiting(self):
        return ['an item'] * self.count


class Screen:
    """What press_run needs of a screen, with the answer of the user given beforehand."""
    press_run = Workbench.press_run
    task = None

    def __init__(self, waiting, answer='', chosen=True, queue_button=True):
        self.queue = Queue(waiting)
        self.queue_button = Button(chosen) if queue_button else None
        self.answer, self.asked, self.done = answer, [], []

    def ask_run_or_queue(self, waiting):
        self.asked.append(waiting)
        return self.answer

    def start_run(self):
        self.done.append('run')

    def enqueue(self):
        self.done.append('queue')


class RunOrQueueTest(unittest.TestCase):
    def pressed(self, *args, **kwargs):
        screen = Screen(*args, **kwargs)
        screen.press_run()
        return screen.asked, screen.done

    def test_run_asks_every_time_even_with_an_empty_queue(self):
        self.assertEqual(self.pressed(0, 'queue'), ([0], ['queue']))
        self.assertEqual(self.pressed(0, 'run'), ([0], ['run']))
        self.assertEqual(self.pressed(3, 'queue'), ([3], ['queue']))
        self.assertEqual(self.pressed(3, 'run'), ([3], ['run']))

    def test_neither_answer_does_nothing(self):
        self.assertEqual(self.pressed(0, ''), ([0], []))
        self.assertEqual(self.pressed(3, ''), ([3], []))

    def test_the_queue_screen_and_a_screen_with_nothing_chosen_never_ask(self):
        self.assertEqual(self.pressed(3, queue_button=False), ([], ['run']))  # รันทั้งหมด
        self.assertEqual(self.pressed(3, chosen=False), ([], ['run']))  # start_run finds nothing

    def test_the_two_buttons_say_what_they_do(self):
        self.assertEqual((QUEUE_ADD_TEXT, QUEUE_OPEN_TEXT), ('เพิ่มเข้าคิว', 'ไปหน้าคิว'))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_run_reading ======
"""A run must be readable while it goes: the first real run of a Loop item ended well, and its
user still had to ask whether it was stuck. A warning looks like one, the wait for Update Data
says that it is a wait, and the end says what was made and what is left to do."""
import os
import unittest
import warnings

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    from lychee_ui import UPDATE_BEAT, UPDATE_WAIT, WARN_MARK, Lychee

from workbench import PRESS_OK_STEP, UPDATE_NOTE, Workbench  # noqa: E402


class Recorder:
    """A label or a progress bar that keeps what it was told."""

    def __init__(self):
        self.text, self.visible, self.range, self.value = '', True, None, None

    def setText(self, text):
        self.text = text

    def setVisible(self, on):
        self.visible = on

    def setRange(self, low, high):
        self.range = (low, high)

    def setValue(self, value):
        self.value = value


class Screen:
    """The parts of a Workbench that a job talks to, without a window."""
    task_log, warning_note, log_finished, show_finished, show_progress = (
        Workbench.task_log, Workbench.warning_note, Workbench.log_finished,
        Workbench.show_finished, Workbench.show_progress)

    def __init__(self):
        self.lines, self.banner = [], None
        self.task, self.run_warnings, self.run_detail, self.last_stage = object(), 0, '2 ข้อ · BG', ''
        self.bar, self.stage, self.activity_detail, self.percent_label = (Recorder() for _ in range(4))

    def log(self, text, level='info'):
        if level == 'warn' and self.task is not None:  # as Workbench.log counts them
            self.run_warnings += 1
        self.lines.append((level, text))

    def run_time(self):
        return '2:48 นาที'

    def set_activity(self, state, text, detail=''):
        self.banner = (state, text, detail)


class WarningTest(unittest.TestCase):
    def test_a_warning_of_the_job_is_shown_as_one(self):
        screen = Screen()
        lychee = Lychee(screen.task_log)
        lychee.log('P1_1 · กำลังเลือกข้อใน Item List')
        lychee.warn('P1_1_C · ตารางของ Lychee แจ้งระหว่างเขียน Code')
        self.assertEqual(screen.lines, [('info', 'P1_1 · กำลังเลือกข้อใน Item List'),
                                        ('warn', 'P1_1_C · ตารางของ Lychee แจ้งระหว่างเขียน Code')])
        self.assertEqual(screen.run_warnings, 1)
        self.assertTrue(WARN_MARK.strip())  # a mark that cannot be seen would be no mark

    def test_the_end_counts_the_warnings_and_names_the_step_that_is_left(self):
        screen = Screen()
        screen.task_log(WARN_MARK + 'ตารางของ Lychee แจ้ง')
        screen.log_finished('Update Data สำเร็จ · สร้าง 1 ข้อ: P1_1_C')
        level, text = screen.lines[-2]
        self.assertEqual(level, 'ok')
        for part in ('เสร็จทั้งหมด', 'P1_1_C', 'ใช้เวลา 2:48 นาที', 'คำเตือน 1 รายการ'):
            self.assertIn(part, text)
        self.assertEqual(screen.lines[-1], ('step', PRESS_OK_STEP))
        screen.show_finished('เสร็จแล้ว · สร้าง 1 ข้อ', 'P1_1_C')
        state, title, detail = screen.banner
        self.assertEqual((state, title), ('done', 'เสร็จแล้ว · สร้าง 1 ข้อ'))
        self.assertIn('คำเตือน 1 รายการ', detail)

    def test_a_clean_end_says_nothing_of_warnings_and_weights_leave_no_step(self):
        screen = Screen()
        screen.log_finished('ตั้ง Weight 3 ข้อ', press_ok=False)
        self.assertEqual(len(screen.lines), 1)
        self.assertNotIn('คำเตือน', screen.lines[0][1])
        screen.show_finished('เสร็จแล้ว', 'B1, B2, B3')
        self.assertEqual(screen.banner, ('done', 'เสร็จแล้ว', 'B1, B2, B3'))


class UpdateWaitTest(unittest.TestCase):
    def test_the_wait_for_update_data_is_shown_as_a_wait(self):
        screen = Screen()
        screen.show_progress(60, 'สร้าง P1_1_C · 10 Code (1/1)')
        self.assertEqual((screen.bar.range, screen.bar.value, screen.percent_label.text), ((0, 100), 60, '60%'))
        self.assertEqual(screen.activity_detail.text, '2 ข้อ · BG')
        screen.show_progress(94, UPDATE_WAIT)
        self.assertEqual(screen.bar.range, (0, 0))          # the bar moves by itself
        self.assertEqual(screen.percent_label.text, '')     # 94% that stands still says "stuck"
        self.assertEqual(screen.activity_detail.text, UPDATE_NOTE)
        self.assertIn('ไม่ต้องกดอะไร', UPDATE_NOTE)
        screen.show_progress(100, 'Update Data สำเร็จ')
        self.assertEqual((screen.bar.range, screen.bar.value), ((0, 100), 100))
        self.assertEqual(screen.activity_detail.text, '2 ข้อ · BG')
        self.assertEqual([text for level, text in screen.lines if level == 'step'],
                         ['สร้าง P1_1_C · 10 Code (1/1)', UPDATE_WAIT, 'Update Data สำเร็จ'])

    def test_the_log_says_now_and_then_that_the_wait_is_still_on(self):
        lines, now = [], [1000.0]
        beat = Lychee(lines.append).update_beat(clock=lambda: now[0])
        for passed in (0, 5, UPDATE_BEAT - 1):
            now[0] = 1000.0 + passed
            beat()
        self.assertEqual(lines, [])
        for passed in (UPDATE_BEAT, UPDATE_BEAT + 1, UPDATE_BEAT + 20, 2 * UPDATE_BEAT + 18, 2 * UPDATE_BEAT + 25):
            now[0] = 1000.0 + passed
            beat()
        self.assertEqual(len(lines), 2)                     # one line a period, however often asked
        self.assertIn('ผ่านไป 0:30 นาที', lines[0])
        self.assertIn('ผ่านไป 1:18 นาที', lines[1])
        self.assertFalse(lines[0].startswith(WARN_MARK))    # waiting is not a warning


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_run_report ======
"""The report of a run is an Excel file the user asks for, and the program writes no file of
its own: no log file. What a log file was for (the time to the millisecond, the traceback of
a problem) goes with a copy of the log instead."""
import os
import tempfile
import unittest
from datetime import datetime
from types import SimpleNamespace
from unittest import mock

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

from PyQt6.QtWidgets import QApplication  # noqa: E402

import workbench  # noqa: E402
from app_info import APP_NAME, VERSION  # noqa: E402
from log_view import LogView  # noqa: E402
from rules import Item  # noqa: E402
from run_report import ENDED_WELL, HEADINGS, SHEET, SUMMARY, RunReport, write_report  # noqa: E402
from setting_file import _grid  # noqa: E402
from work_queue import T2B  # noqa: E402
from workbench import TRACE_HEAD, Workbench  # noqa: E402

STARTED = datetime(2026, 12, 5, 13, 1, 22)
ROWS = [('B1', 'B1 ความชอบ <โดยรวม> & "รส"', 'T2B', 'สำเร็จ', 'สร้าง B1BOX แล้ว'),
        ('007', '', 'Numeric', 'สำเร็จ', 'สร้าง 007_C แล้ว · 10 Code'),
        ('B3', 'B3 ความหวาน', 'T2B', 'ข้าม', 'สเกลไม่ใช่ 5 คะแนน')]
WARNINGS = [('13:01:40', 'B1BOX · ตารางของ Lychee แจ้งระหว่างเขียน Code')]


def report(rows=ROWS, ending=ENDED_WELL, project='J1: Demo/2026'):
    return RunReport('คิวงาน', project, STARTED, '2:48 นาที', 'BG · เร็ว', ending, list(rows), list(WARNINGS))


class ReportFileTest(unittest.TestCase):
    def test_the_file_says_what_was_made_what_was_skipped_and_how_long_it_took(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'report.xlsx')
            write_report(path, report())
            table = _grid(path, SHEET)
            summary = dict((row + ['', ''])[:2] for row in _grid(path, SUMMARY))
        self.assertEqual(table[0], list(HEADINGS))
        self.assertEqual([tuple((row + [''] * 5)[:5]) for row in table[1:]], ROWS)  # 007 is still text
        for name, value in (('โปรแกรม', f'{APP_NAME} {VERSION}'), ('งาน', 'คิวงาน'),
                            ('โปรเจกต์', 'J1: Demo/2026'), ('เริ่มรัน', '2026-12-05 13:01:22'),
                            ('ใช้เวลา', '2:48 นาที'), ('โหมด', 'BG · เร็ว'), ('จบแบบ', ENDED_WELL),
                            ('จำนวนข้อ', '3'), ('สำเร็จ', '2'), ('ข้าม', '1'),
                            ('คำเตือนระหว่างรัน', '1 รายการ'), ('คำเตือน 13:01:40', WARNINGS[0][1])):
            self.assertEqual(summary.get(name), value, name)

    def test_a_run_that_stopped_says_so_and_a_name_is_safe_for_windows(self):
        stopped = report(ending='หยุดเพราะพบปัญหา: ไม่พบหน้าต่าง Data Processing')
        self.assertIn(('จบแบบ', 'หยุดเพราะพบปัญหา: ไม่พบหน้าต่าง Data Processing'), stopped.summary())
        name = stopped.file_name()
        self.assertEqual(name, 'รายงาน คิวงาน - J1 Demo 2026 20261205-1301')
        self.assertNotRegex(name, r'[\\/:*?"<>|]')
        self.assertEqual(report(rows=[]).counts(), {})


class Control:
    def __init__(self):
        self.enabled, self.visible = None, None

    def setEnabled(self, on):
        self.enabled = on

    def setVisible(self, on):
        self.visible = on


class Screen:
    """The parts of a Workbench that the report uses, without a window."""
    keep_report, report_rows, drop_report, show_report_controls, export_report, mode_text, log_text = (
        Workbench.keep_report, Workbench.report_rows, Workbench.drop_report,
        Workbench.show_report_controls, Workbench.export_report, Workbench.mode_text, Workbench.log_text)
    WORK_NAME, SUBTITLE, QUEUE_KIND = 'ทำ T2B โค้ด', '', T2B

    def __init__(self):
        self.report, self.task, self.project_name, self.view, self.speed = None, None, 'Demo', 'bg', 'standard'
        self.run_started, self.run_notes, self.trace = STARTED, list(WARNINGS), ''
        self.model = SimpleNamespace(items=[Item('B1', 'SA', 'B1 ความชอบ', 1, 0), Item('B2', 'SA', 'B2', 2, 0),
                                            Item('B3', 'SA', 'B3 ความหวาน', 3, 0)])
        self.report_action, self.report_button = Control(), Control()
        self.lines, self.kept = [], {}
        self.settings = SimpleNamespace(setValue=self.kept.__setitem__)
        self.log_view = SimpleNamespace(toPlainText=lambda: '13:01:22.431  [ผิดพลาด]  หยุด · ไม่พบหน้าต่าง')

    def run_time(self):
        return '2:48 นาที'

    def log(self, text, level='info'):
        self.lines.append((level, text))


class ScreenReportTest(unittest.TestCase):
    def test_a_finished_run_leaves_a_report_in_the_order_of_the_item_list(self):
        screen = Screen()
        screen.task = object()  # the result arrives while the job is still ending
        screen.keep_report(screen.report_rows({'B3': ('skip', 'สเกลไม่ใช่ 5 คะแนน'),
                                               'B1': ('ok', 'สร้าง B1BOX แล้ว')}))
        self.assertEqual(screen.report.rows, [('B1', 'B1 ความชอบ', 'T2B', 'สำเร็จ', 'สร้าง B1BOX แล้ว'),
                                              ('B3', 'B3 ความหวาน', 'T2B', 'ข้าม', 'สเกลไม่ใช่ 5 คะแนน')])
        self.assertEqual((screen.report.work, screen.report.project, screen.report.mode, screen.report.ending,
                          screen.report.duration, screen.report.warnings),
                         ('ทำ T2B โค้ด', 'Demo', 'BG · มาตรฐาน', ENDED_WELL, '2:48 นาที', WARNINGS))
        self.assertEqual((screen.report_button.visible, screen.report_button.enabled,
                          screen.report_action.enabled), (True, False, False))
        screen.task = None
        screen.show_report_controls()
        self.assertEqual((screen.report_button.enabled, screen.report_action.enabled), (True, True))
        screen.drop_report()  # the next run starts
        self.assertEqual((screen.report, screen.report_button.visible, screen.report_action.enabled),
                         (None, False, False))

    def test_the_file_is_written_where_the_user_says_and_a_locked_file_is_explained(self):
        screen = Screen()
        screen.keep_report(ROWS)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'report.xlsx')
            self.assertTrue(screen.export_report(path))
            self.assertEqual(os.listdir(folder), ['report.xlsx'])  # that file and no other
            self.assertEqual(len(_grid(path, SHEET)), 1 + len(ROWS))
            self.assertEqual(screen.kept, {'setting_folder': folder})
            self.assertEqual(screen.lines[-1][0], 'ok')
            self.assertIn(path, screen.lines[-1][1])
            with mock.patch.object(workbench, 'write_report', side_effect=PermissionError(13, 'Permission denied')), \
                    mock.patch.object(workbench.QMessageBox, 'warning') as box:
                self.assertFalse(screen.export_report(path))
            self.assertEqual(screen.lines[-1][0], 'warn')
            self.assertIn('ปิดก่อนแล้วลองใหม่', box.call_args.args[2])


class NoLogFileTest(unittest.TestCase):
    def test_no_module_writes_a_log_file(self):
        import onefile  # the loader of this file: the program's modules are its sections
        self.assertNotIn('logbook', onefile.program_sources())
        for name, text in onefile.program_sources().items():
            for word in ('logbook', 'LogBook', 'open_logs'):
                self.assertNotIn(word, text, name)

    def test_a_copy_of_the_log_has_the_millisecond_and_the_last_traceback(self):
        app = QApplication.instance() or QApplication([])
        view = LogView()
        view.add('13:01:22', 'step', 'สร้าง B1BOX (1/2)', '13:01:22.431')
        view.add('13:01:23', 'info', 'no exact time given')
        self.assertEqual(view.topLevelItem(0).text(0), '13:01:22')  # the screen stays short
        self.assertEqual(view.toPlainText().split('\n'),
                         ['13:01:22.431  [ขั้นตอน]  สร้าง B1BOX (1/2)', '13:01:23  [ข้อมูล]  no exact time given'])
        view.topLevelItem(0).setSelected(True)
        self.assertTrue(view.selected_text().startswith('13:01:22.431'))
        del view, app

        screen = Screen()
        self.assertEqual(screen.log_text(), '13:01:22.431  [ผิดพลาด]  หยุด · ไม่พบหน้าต่าง')
        screen.trace = 'Traceback (most recent call last):\n  File "lychee_ui.py"\nWorkflowError: ไม่พบหน้าต่าง\n'
        text = screen.log_text()
        self.assertTrue(text.startswith('13:01:22.431'))
        self.assertIn(TRACE_HEAD, text)
        self.assertTrue(text.endswith('WorkflowError: ไม่พบหน้าต่าง'))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_setting_file ======
"""The Setting files of the Numeric and T2B screens: .xlsx written and read without Excel."""
import os
import tempfile
import unittest
import zipfile

from setting_file import (HEADINGS, SCALE_HEADINGS, SettingError, read_scales, read_settings,
                          write_scales, write_settings)

HERE = __import__('test_data').folder()  # the .xlsx files read below are in the test_data section
ROWS = [('XXX00', 'SID', False, 'ปี'), ('S1', 'อายุ <ปี> & "เต็ม"', True, 'ปี'),
        ('007', 'รหัสขึ้นต้นด้วยศูนย์', True, ''), ('Q9', '', False, '')]
SHEET = ('<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/'
         'spreadsheetml/2006/main"><sheetData>{}</sheetData></worksheet>')
BOOK = ('<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
RELS = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships"><Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>'
        '</Relationships>')


class SettingFileTest(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.folder.name, 'setting.xlsx')

    def tearDown(self):
        self.folder.cleanup()

    def book(self, table):
        """An .xlsx with one sheet of inline strings: `table` is rows of cell texts."""
        rows = ''.join(
            f'<row r="{r}">' + ''.join(f'<c r="{chr(65 + c)}{r}" t="inlineStr"><is><t>{text}</t></is></c>'
                                       for c, text in enumerate(row) if text) + '</row>'
            for r, row in enumerate(table, 1))
        with zipfile.ZipFile(self.path, 'w') as book:
            book.writestr('xl/workbook.xml', BOOK)
            book.writestr('xl/_rels/workbook.xml.rels', RELS)
            book.writestr('xl/worksheets/sheet1.xml', SHEET.format(rows))
        return self.path

    def test_what_is_written_is_read_back(self):
        write_settings(self.path, ROWS, 'J1 Demo')
        self.assertEqual(read_settings(self.path),
                         [('XXX00', False, 'ปี'), ('S1', True, 'ปี'), ('007', True, ''), ('Q9', False, '')])
        with zipfile.ZipFile(self.path) as book:
            sheet = book.read('xl/worksheets/sheet1.xml').decode('utf-8')
        self.assertIn('อายุ &lt;ปี&gt; &amp; "เต็ม"', sheet)
        for heading in HEADINGS:
            self.assertIn(f'>{heading}<', sheet)

    def test_a_file_changed_and_saved_by_excel_is_read(self):
        # Excel opened the file above, typed y / 1 as ticks, a Type and a new row, and saved it:
        # shared strings, numbers and its own styles.
        found = read_settings(os.path.join(HERE, 'data', 'setting_from_excel.xlsx'))
        self.assertEqual(found, [('XXX00', True, 'ปี'), ('S1', True, 'ปี'), ('007', True, ''),
                                 ('Q9', True, 'บาท'), ('Q10', False, 'คน')])

    def test_the_table_is_found_by_its_headings(self):
        path = self.book([['รายการของฉัน'], [],
                          ['Type', 'หมายเหตุ', 'item id', 'เลือก'],
                          ['บาท', 'x', 'Q7', 'ใช่'], ['', '', '', 'Y'], ['คน', '', 'Q8', ''],
                          ['ครั้ง', '', 'q7', 'x']])
        self.assertEqual(read_settings(path), [('Q8', False, 'คน'), ('q7', True, 'ครั้ง')])

    def test_one_of_the_two_columns_is_enough(self):
        self.assertEqual(read_settings(self.book([['Item ID', 'Type'], ['S1', 'ปี']])),
                         [('S1', False, 'ปี')])
        self.assertEqual(read_settings(self.book([['Item ID', 'เลือก'], ['S1', 'y'], ['Q7', 'no']])),
                         [('S1', True, ''), ('Q7', False, '')])

    def test_a_file_that_is_not_a_setting_file_says_why(self):
        with self.assertRaises(SettingError) as told:
            read_settings(self.book([['Question', 'Unit'], ['S1', 'ปี']]))
        self.assertIn('Item ID', str(told.exception))
        with self.assertRaises(SettingError) as told:
            read_settings(self.book([['Item ID', 'Label'], ['S1', 'อายุ']]))
        self.assertIn('Type', str(told.exception))
        with open(self.path, 'w', encoding='utf-8') as plain:
            plain.write('Item ID,Type\nS1,ปี\n')
        with self.assertRaises(SettingError) as told:
            read_settings(self.path)
        self.assertIn('.xlsx', str(told.exception))
        with self.assertRaises(SettingError):
            read_settings(os.path.join(self.folder.name, 'missing.xlsx'))

    # ----- the T2B screen: a scale in place of a Type -------------------

    SCALES = [('มากดี', 'Box · TB สูง'), ('JR -2…+2', 'Weight -2…+2'), ('JR น้อยดี+T2B', 'Weight & Box <ต่ำ>')]
    SCALE_ROWS = [('Q1', 'ความพอใจ <รวม>', True, 'มากดี'), ('007', 'รสหวาน', False, 'JR -2…+2'),
                  ('Q9', '', True, 'JR น้อยดี+T2B')]

    def test_scales_are_written_and_read_back(self):
        write_scales(self.path, self.SCALE_ROWS, self.SCALES, 'J1 Demo')
        self.assertEqual(read_scales(self.path), [('Q1', True, 'มากดี'), ('007', False, 'JR -2…+2'),
                                                  ('Q9', True, 'JR น้อยดี+T2B')])
        with zipfile.ZipFile(self.path) as book:
            sheet = book.read('xl/worksheets/sheet1.xml').decode('utf-8')
            notes = book.read('xl/worksheets/sheet2.xml').decode('utf-8')
            workbook = book.read('xl/workbook.xml').decode('utf-8')
        for heading in SCALE_HEADINGS:
            self.assertIn(f'>{heading}<', sheet)
        self.assertIn('<sheet name="T2B"', workbook)
        # the scale column offers the scales to choose from, down past the last row
        self.assertIn('<formula1>"มากดี,JR -2…+2,JR น้อยดี+T2B"</formula1>', sheet)
        self.assertIn('sqref="D2:D504"', sheet)
        self.assertLess(sheet.index('</sheetData>'), sheet.index('<dataValidations'))
        self.assertIn('JR น้อยดี+T2B = Weight &amp; Box &lt;ต่ำ&gt;', notes)

    def test_a_scale_file_changed_and_saved_by_excel_is_read(self):
        # Excel opened a file of 12 items, chose a scale from the list in the cell, typed one by
        # hand ('jr -2...+2') and one that is no scale, added a row and saved it.
        found = read_scales(os.path.join(HERE, 'data', 't2b_setting_from_excel.xlsx'))
        self.assertEqual(found[:7], [
            ('B1', False, 'มากดี'), ('B2', True, 'JR น้อยดี'), ('B3', True, 'น้อยดี'),
            ('B4', False, 'jr -2...+2'), ('B5', False, 'มากดี'), ('B6', True, 'ดีมาก'),
            ('B7', False, 'JR -2…+2+T2B')])
        self.assertEqual((len(found), found[-1]), (13, ('B99', True, 'น้อยดี')))

    def test_a_setting_file_of_the_other_screen_says_so(self):
        write_settings(self.path, ROWS, 'J1 Demo')
        with self.assertRaises(SettingError) as told:
            read_scales(self.path)
        self.assertIn('หน้า Numeric', str(told.exception))
        write_scales(self.path, self.SCALE_ROWS, self.SCALES)
        with self.assertRaises(SettingError) as told:
            read_settings(self.path)
        self.assertIn('หน้า T2B', str(told.exception))

    def test_a_scale_file_needs_its_headings_too(self):
        self.assertEqual(read_scales(self.book([['สเกล', 'item id'], ['น้อยดี', 'Q1'], ['', 'Q2']])),
                         [('Q1', False, 'น้อยดี'), ('Q2', False, '')])
        self.assertEqual(read_scales(self.book([['Item ID', 'เลือก'], ['Q1', 'y']])), [('Q1', True, '')])
        with self.assertRaises(SettingError) as told:
            read_scales(self.book([['Item ID', 'Label'], ['Q1', 'x']]))
        self.assertIn('สเกล', str(told.exception))


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_sizes ======
"""The sizes of the look (มุมมอง > ขนาดตัวอักษรและแถว): the style sheet and the row heights."""
import re
import unittest

import ui_kit


def fonts(text):
    return [float(size) for size in re.findall(r'font-size: ([\d.]+)pt', text)]


def paddings(text):
    return [int(px) for rule in re.findall(r'padding[\w-]*:[^;]*;', text) for px in re.findall(r'(\d+)px', rule)]


class SizeTest(unittest.TestCase):
    def setUp(self):
        self.kept = ui_kit.current_size()

    def tearDown(self):
        ui_kit.set_size(self.kept)

    def test_large_is_the_look_of_the_versions_before(self):
        self.assertEqual(ui_kit.style('large'), ui_kit.STYLE)
        ui_kit.set_size('large')
        self.assertEqual(ui_kit.space(46), 46)

    def test_the_default_is_smaller_than_large(self):
        self.assertEqual(ui_kit.DEFAULT_SIZE, 'medium')
        self.assertIn(ui_kit.DEFAULT_SIZE, ui_kit.SIZES)

    def test_an_unknown_size_is_the_default(self):
        for key in ('huge', '', None, 3):
            self.assertEqual(ui_kit.set_size(key), ui_kit.DEFAULT_SIZE)
        self.assertEqual(ui_kit.current_size(), ui_kit.DEFAULT_SIZE)
        self.assertEqual(ui_kit.set_size('small'), 'small')

    def test_fonts_and_paddings_follow_the_size(self):
        large = ui_kit.STYLE
        for key in ('medium', 'small'):
            text = ui_kit.style(key)
            _, font, room = ui_kit.SIZES[key]
            self.assertEqual(len(fonts(text)), len(fonts(large)))
            for was, now in zip(fonts(large), fonts(text)):
                self.assertAlmostEqual(now, was * font, delta=.06)
                self.assertLess(now, was)
            self.assertEqual(len(paddings(text)), len(paddings(large)))
            for was, now in zip(paddings(large), paddings(text)):
                self.assertLessEqual(now, was)
                self.assertEqual(now, max(1, round(was * room)) if was else 0)

    def test_small_is_smaller_than_medium(self):
        self.assertLess(sum(fonts(ui_kit.style('small'))), sum(fonts(ui_kit.style('medium'))))
        self.assertLess(sum(paddings(ui_kit.style('small'))), sum(paddings(ui_kit.style('medium'))))

    def test_only_sizes_change(self):
        """Colours, borders and names stay: with the numbers taken out, the sheets are the same."""
        def bare(text):
            return re.sub(r'[\d.]+(pt|px)', '', text)

        for key in ui_kit.SIZES:
            self.assertEqual(bare(ui_kit.style(key)), bare(ui_kit.STYLE))

    def test_style_without_a_key_is_the_size_in_use(self):
        ui_kit.set_size('small')
        self.assertEqual(ui_kit.style(), ui_kit.style('small'))

    def test_space_follows_the_size_and_never_vanishes(self):
        ui_kit.set_size('medium')
        self.assertEqual(ui_kit.space(46), 38)
        self.assertEqual(ui_kit.space(40), 33)
        ui_kit.set_size('small')
        self.assertEqual(ui_kit.space(46), 32)
        self.assertEqual(ui_kit.space(1), 1)
        self.assertEqual(ui_kit.space(0), 0)


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_theme ======
"""The colours of the look: what the style sheet must keep to for Qt to honour it."""
import re
import unittest

import ui_kit

HEX = re.compile(r'#[0-9a-f]{6}$')


class ThemeTest(unittest.TestCase):
    def test_no_rule_selects_by_a_property_qt_owns(self):
        """A rule on [pos=...] never matched: 'pos' is the widget's place, and setProperty with
        a text is ignored. The segment buttons name their side with 'side'."""
        self.assertNotIn('[pos=', ui_kit.STYLE)
        self.assertIn('QPushButton#Segment[side="right"]:checked', ui_kit.STYLE)

    def test_every_colour_is_a_whole_hex_colour(self):
        for name in ('PRIMARY', 'PRIMARY_DARK', 'ACCENT', 'QUEUE', 'QUEUE_DARK', 'GOOD', 'WARN', 'BAD',
                     'INK', 'MUTED', 'LINE', 'SOFT_LINE', 'CANVAS', 'PANE'):
            self.assertRegex(getattr(ui_kit, name), HEX, name)
        for key, pair in ui_kit.BADGES.items():
            for colour in pair:
                self.assertRegex(colour, HEX, key)
        colours = re.findall(r'(?<=[\s:])#\w+', ui_kit.STYLE)  # after a space: not the #Name of a rule
        self.assertGreater(len(colours), 100)
        for colour in colours:
            self.assertRegex(colour, HEX)

    def test_run_and_the_queue_do_not_look_the_same(self):
        """Run is the gradient, the queue's button one plain colour: they must not be mistaken."""
        def rule(name):
            return re.search(r'QToolButton#%s \{([^}]*)\}' % name, ui_kit.STYLE).group(1)

        self.assertIn('qlineargradient', rule('RunTool'))
        self.assertNotIn('qlineargradient', rule('QueueAdd'))
        self.assertIn(ui_kit.QUEUE, rule('QueueAdd'))

    def test_state_colours_are_named_for_every_state(self):
        self.assertEqual(set(ui_kit.STATE_COLOR), {'idle', 'ok', 'busy', 'error'})


if __name__ == '__main__':
    unittest.main()

# ====== MODULE: test_work_meanwhile ======
"""BG leaves the screen, the mouse and the keyboard to the user (1.23.0): the keys for
Lychee's grids are posted to its window instead of typed with the real keyboard, the focus
guard follows the user from window to window, Esc is theirs in other programs, and what
they copy during a run is not taken for a grid nor thrown away at the end.

The posted keys are tried here on a real window of this test (never on Lychee)."""
import ctypes
import threading
import time
import unittest
import warnings
from unittest import mock

import win32api
import win32con
import win32gui

import background
import clipboard
import posted_input
from posted_input import Blocked

with warnings.catch_warnings():
    warnings.simplefilter('ignore')
    import lychee_ui
    from lychee_ui import Lychee, StopSignal, TIMINGS

from errors import Cancelled, WorkflowError  # noqa: E402

CTRL, SHIFT = win32con.VK_CONTROL, win32con.VK_SHIFT
HOME, END, DOWN, RIGHT = 0x24, 0x23, 0x28, 0x27


class ParseTests(unittest.TestCase):
    def test_the_commands_the_program_sends(self):
        self.assertEqual(posted_input.parse('^{HOME}^+{END}'), [('^', HOME, 1), ('^+', END, 1)])
        self.assertEqual(posted_input.parse('^{HOME}{DOWN 1}{RIGHT 4}'),
                         [('^', HOME, 1), ('', DOWN, 1), ('', RIGHT, 4)])
        self.assertEqual(posted_input.parse('^{HOME}+{RIGHT 5}+{DOWN 59}'),
                         [('^', HOME, 1), ('+', RIGHT, 5), ('+', DOWN, 59)])
        self.assertEqual(posted_input.parse('+{DOWN 4}'), [('+', DOWN, 4)])
        for letter in 'acv':
            self.assertEqual(posted_input.parse(f'^{letter}'), [('^', ord(letter.upper()), 1)])

    def test_every_key_command_in_lychee_ui_can_be_posted(self):
        # Lychee.cell(): Ctrl+Home alone, with rows, with columns.
        for command in ('^{HOME}', '^{HOME}{DOWN 300}', '^{HOME}{RIGHT 2}', '^a'):
            self.assertTrue(posted_input.parse(command))

    def test_what_cannot_be_posted_is_refused_before_anything_is_sent(self):
        for bad in ('', '^', '{NOPE}', 'a b', '%{F4}', '{DOWN x}', 'hello world'):
            with self.assertRaises(ValueError, msg=bad):
                posted_input.parse(bad)

    def test_a_key_message(self):
        message, vk, lparam = posted_input.key_message(DOWN, True)
        self.assertEqual((message, vk), (posted_input.WM_KEYDOWN, DOWN))
        self.assertEqual(lparam & 0xFFFF, 1)                 # one press
        self.assertTrue(lparam & (1 << 24))                  # an arrow key: extended
        self.assertFalse(lparam & 0xC0000000)
        message, vk, lparam = posted_input.key_message(ord('C'), False)
        self.assertEqual(message, posted_input.WM_KEYUP)
        self.assertFalse(lparam & (1 << 24))
        self.assertEqual(lparam & 0xC0000000, 0xC0000000)    # was down, goes up

    def test_the_key_state_tables(self):
        state = (ctypes.c_ubyte * 256)()
        state[CTRL] = state[0xA2] = state[SHIFT] = 0x80
        state[ord('A')] = 0x80
        clear = posted_input.without_modifiers(state)
        self.assertEqual([clear[CTRL], clear[0xA2], clear[SHIFT], clear[ord('A')]], [0, 0, 0, 0x80])
        held = posted_input.with_modifiers(clear, '^+')
        self.assertTrue(all(held[key] & 0x80 for key in (CTRL, 0xA2, SHIFT, 0xA0)))
        self.assertEqual(clear[CTRL], 0)  # the clear table is not changed by it


class Receiver(threading.Thread):
    """A window of this test on a thread of its own, as Lychee's is on Lychee's: it writes
    down every key it gets and whether Ctrl and Shift were down for it."""

    def __init__(self, ex_style=0):
        super().__init__(daemon=True)
        self.hwnd, self.got, self.ready, self.slow = 0, [], threading.Event(), 0.0
        self.ex_style = ex_style

    def run(self):
        def handle(hwnd, message, wparam, lparam):
            if message in (win32con.WM_KEYDOWN, win32con.WM_KEYUP):
                time.sleep(self.slow)
                self.got.append(('down' if message == win32con.WM_KEYDOWN else 'up', wparam,
                                 win32api.GetKeyState(CTRL) < 0, win32api.GetKeyState(SHIFT) < 0))
                return 0
            if message == win32con.WM_DESTROY:
                win32gui.PostQuitMessage(0)
                return 0
            return win32gui.DefWindowProc(hwnd, message, wparam, lparam)

        window_class = win32gui.WNDCLASS()
        window_class.lpszClassName = f'BoxStudioPostedKeys{id(self)}'
        window_class.lpfnWndProc = handle
        atom = win32gui.RegisterClass(window_class)
        # Never shown: nothing of the test is seen on the screen.
        self.hwnd = win32gui.CreateWindowEx(self.ex_style, atom, 'posted keys', win32con.WS_POPUP,
                                            0, 0, 10, 10, 0, 0, 0, None)
        self.ready.set()
        win32gui.PumpMessages()
        win32gui.UnregisterClass(atom, None)

    def presses(self):
        return [(key, ctrl, shift) for way, key, ctrl, shift in self.got
                if way == 'down' and key not in (CTRL, SHIFT)]

    def close(self):
        if win32gui.IsWindow(self.hwnd):
            win32gui.PostMessage(self.hwnd, win32con.WM_CLOSE, 0, 0)
        self.join(3)


class PostedKeysTests(unittest.TestCase):
    def setUp(self):
        # Styled as background.Hidden styles every window of Lychee for a BG run. Tried
        # with windows like this one: made active for its keys, a window without
        # WS_EX_NOACTIVATE came to the front (not every time), one with it never did.
        self.window = Receiver(background.NO_ACTIVATE)
        self.window.start()
        self.assertTrue(self.window.ready.wait(5))
        self.addCleanup(self.window.close)

    def test_the_keys_arrive_in_order_with_their_modifiers(self):
        posted_input.send(self.window.hwnd, '^{HOME}+{DOWN 3}{RIGHT 2}^c')
        self.assertEqual(self.window.presses(), [
            (HOME, True, False),
            (DOWN, False, True), (DOWN, False, True), (DOWN, False, True),
            (RIGHT, False, False), (RIGHT, False, False),
            (ord('C'), True, False)])

    def test_the_window_that_gets_the_keys_does_not_come_to_the_front(self):
        front = win32gui.GetForegroundWindow()
        if not front:
            self.skipTest('no window is in front on this desktop')
        for _ in range(3):
            posted_input.send(self.window.hwnd, '^a')
            self.assertNotEqual(win32gui.GetForegroundWindow(), self.window.hwnd)
        self.assertEqual(len(self.window.presses()), 3)

    def test_ctrl_and_shift_together(self):
        posted_input.send(self.window.hwnd, '^{HOME}^+{END}')
        self.assertEqual(self.window.presses(), [(HOME, True, False), (END, True, True)])

    def test_every_key_goes_down_and_up_and_the_modifiers_are_let_go(self):
        posted_input.send(self.window.hwnd, '^a')
        self.assertEqual([(way, key) for way, key, _, _ in self.window.got],
                         [('down', CTRL), ('down', ord('A')), ('up', ord('A')), ('up', CTRL)])
        posted_input.send(self.window.hwnd, '{DOWN}')
        self.assertEqual(self.window.presses()[-1], (DOWN, False, False))  # Ctrl is not left down

    def test_a_slow_window_still_gets_every_key_with_its_modifier(self):
        # Each key takes the window far longer than the pause between keys: the keys must
        # not pile up and be worked on after Shift has been let go (they were, at first).
        self.window.slow = .03
        posted_input.send(self.window.hwnd, '+{DOWN 6}{RIGHT}^+{END}{LEFT}', pause=.001)
        self.assertEqual(self.window.presses(), [(DOWN, False, True)] * 6 + [
            (RIGHT, False, False), (END, True, True), (0x25, False, False)])

    def test_a_stop_in_the_middle_lets_the_modifiers_go(self):
        calls = []

        def check():
            calls.append(1)
            if len(calls) == 3:
                raise Cancelled('stop')

        with self.assertRaises(Cancelled):
            posted_input.send(self.window.hwnd, '+{DOWN 9}', check=check)
        self.assertEqual(len(self.window.presses()), 2)
        posted_input.send(self.window.hwnd, '{RIGHT}')
        self.assertEqual(self.window.presses()[-1], (RIGHT, False, False))  # Shift is not left down

    def test_a_window_under_a_dialog_gets_no_key(self):
        win32gui.EnableWindow(self.window.hwnd, False)  # as a window with a message box over it
        with self.assertRaises(Blocked):
            posted_input.send(self.window.hwnd, '^v')
        self.assertEqual(self.window.got, [])

    def test_a_window_that_has_gone_is_blocked_too(self):
        hwnd = self.window.hwnd
        self.window.close()
        with self.assertRaises(Blocked):
            posted_input.send(hwnd, '^c')

    def test_a_command_that_cannot_be_read_sends_nothing(self):
        with self.assertRaises(ValueError):
            posted_input.send(self.window.hwnd, '^{HOME}%{F4}')
        self.assertEqual(self.window.got, [])


class Window:
    def __init__(self, handle=77):
        self.handle = handle

    def window_text(self):
        return 'Categorize'


class Driven(Lychee):
    """Lychee with its waits left out; it writes down what would bring Lychee to the front."""

    def __init__(self, background_mode):
        super().__init__(timing=TIMINGS['fast'])
        self.background, self.pid, self.activated = background_mode, 4242, []

    def sleep(self, seconds):
        pass

    def try_activate(self, handle):
        self.activated.append(handle)

    def open_report(self):
        return ' · Lychee เปิดอยู่: Confirm'

    @staticmethod
    def root(handle):
        return handle


class BackgroundInputTests(unittest.TestCase):
    def setUp(self):
        self.posted, self.typed, self.real = [], [], []
        self.marked = []
        for patched in (
                mock.patch.object(background, 'mark', self.marked.append),
                mock.patch.object(posted_input, 'send',
                                  lambda hwnd, command, pause, check, held=None: self.posted.append((hwnd, command))),
                mock.patch.object(lychee_ui.keyboard, 'send_keys',
                                  lambda command, **kwargs: self.typed.append(command)),
                mock.patch.object(lychee_ui.win32api, 'keybd_event',
                                  lambda key, *rest: self.real.append(key)),
                mock.patch.object(lychee_ui.win32gui, 'GetForegroundWindow', lambda: 1),
                mock.patch.object(lychee_ui.win32gui, 'IsIconic', lambda handle: False)):
            patched.start()
            self.addCleanup(patched.stop)

    def test_bg_posts_its_keys_and_never_takes_the_foreground(self):
        lychee = Driven(True)
        lychee.keys(Window(), '^{HOME}^+{END}')
        lychee.clipboard_shortcut(Window(), 'C')
        lychee.clipboard_shortcut(Window(), 'V')
        self.assertEqual(self.posted, [(77, '^{HOME}^+{END}'), (77, '^c'), (77, '^v')])
        self.assertEqual((self.typed, self.real, lychee.activated), ([], [], []))
        # The window is kept from coming to the front before it is made active for its keys.
        self.assertEqual(self.marked, [77, 77, 77])

    def test_preview_types_with_the_real_keyboard_as_before(self):
        lychee = Driven(False)
        with mock.patch.object(Driven, 'try_activate',
                               lambda self, handle: self.activated.append(handle) or setattr(
                                   lychee_ui.win32gui, 'GetForegroundWindow', lambda: handle)):
            lychee.keys(Window(), '^{HOME}')
            lychee.clipboard_shortcut(Window(), 'C')
        self.assertEqual(self.posted, [])
        self.assertEqual(self.typed, ['^{HOME}'])
        self.assertEqual(self.real, [CTRL, ord('C'), ord('C'), CTRL])
        self.assertEqual(lychee.activated, [77])  # Lychee was brought to the front once

    def test_a_blocked_window_stops_the_step_and_says_what_lychee_shows(self):
        def refuse(hwnd, command, pause, check, held=None):
            raise Blocked('มีหน้าต่างหรือข้อความของ Lychee เปิดทับอยู่')

        with mock.patch.object(posted_input, 'send', refuse):
            with self.assertRaises(WorkflowError) as caught:
                Driven(True).keys(Window(), '^a')
        self.assertIn('เปิดทับอยู่', str(caught.exception))
        self.assertIn('Confirm', str(caught.exception))

    def test_the_stop_signal_reaches_the_posted_keys(self):
        seen = []
        with mock.patch.object(posted_input, 'send',
                               lambda hwnd, command, pause, check, held=None: seen.append(check)):
            lychee = Driven(True)
            lychee.keys(Window(), '^a')
        lychee.stop.set()
        with self.assertRaises(Cancelled):
            seen[0]()

    def test_bg_closes_a_window_by_asking_it_and_preview_with_alt_f4(self):
        asked = []
        with mock.patch.object(lychee_ui.win32gui, 'IsWindow', lambda handle: True), \
                mock.patch.object(lychee_ui.win32gui, 'IsWindowEnabled', lambda handle: True), \
                mock.patch.object(Lychee, 'ask_to_close', staticmethod(asked.append)), \
                mock.patch.object(Driven, 'try_activate',
                                  lambda self, handle: setattr(lychee_ui.win32gui, 'GetForegroundWindow',
                                                               lambda: handle)):
            window = Window()
            Driven(True).close(window)
            self.assertEqual((asked, self.typed, self.posted), ([window], [], []))
            Driven(False).close(window)
            self.assertEqual((asked, self.typed), ([window], ['%{F4}']))

    def test_bg_does_not_close_a_window_behind_a_message_of_lychee(self):
        asked = []
        with mock.patch.object(lychee_ui.win32gui, 'IsWindow', lambda handle: True), \
                mock.patch.object(lychee_ui.win32gui, 'IsWindowEnabled', lambda handle: False), \
                mock.patch.object(Lychee, 'ask_to_close', staticmethod(asked.append)):
            with self.assertRaises(WorkflowError):
                Driven(True).close(Window())
        self.assertEqual(asked, [])


class FakeScreen:
    made = []

    def __init__(self, pid, main, user_window=None, guard=True, veil=False):
        self.args = dict(pid=pid, main=main, user_window=user_window, guard=guard, veil=veil)
        self.parked = self.returns = 0
        self.inside = False
        FakeScreen.made.append(self)

    def __enter__(self):
        self.inside = True
        return self

    def __exit__(self, *_):
        self.inside = False


class Main:
    handle = 500


class OffscreenTests(unittest.TestCase):
    def setUp(self):
        FakeScreen.made = []
        patched = mock.patch.object(background, 'Hidden', FakeScreen)
        patched.start()
        self.addCleanup(patched.stop)

    def lychee(self):
        lychee = Driven(False)
        lychee.stop, lychee.main = StopSignal(in_front=lambda: False), Main()
        return lychee

    def test_offscreen_guards_the_users_window_and_gives_esc_to_the_user(self):
        lychee = self.lychee()
        with lychee.offscreen(900, veil=True) as screen:
            self.assertTrue(lychee.background and lychee.stop.own_only and screen.inside)
            self.assertEqual(screen.args, dict(pid=4242, main=500, user_window=900, guard=True, veil=True))
        self.assertFalse(lychee.background or lychee.stop.own_only or screen.inside)

    def test_offscreen_is_undone_after_a_failure(self):
        lychee = self.lychee()
        with self.assertRaises(WorkflowError):
            with lychee.offscreen(0):
                raise WorkflowError('x')
        self.assertFalse(lychee.background or lychee.stop.own_only)
        self.assertIsNone(FakeScreen.made[0].args['user_window'])

    def shielded(self, hidden, done_box=None):
        lychee, given = self.lychee(), []
        lychee.attach = lambda expected: None
        lychee.give_back = lambda handle: given.append(('user', handle))

        def work():
            lychee.done_box = done_box
            return lychee.background

        with mock.patch.object(lychee_ui.win32gui, 'GetForegroundWindow', lambda: 900), \
                mock.patch.object(lychee_ui.win32gui, 'IsWindow', lambda handle: True), \
                mock.patch.object(lychee_ui.win32process, 'GetWindowThreadProcessId', lambda h: (1, 7)), \
                mock.patch.object(background, 'give_foreground', lambda handle: given.append(('box', handle))):
            return lychee.shielded('project', hidden, work), given

    def test_a_bg_run_leaves_the_user_where_they_are_at_the_end(self):
        self.assertEqual(self.shielded(True), (True, []))

    def test_a_preview_run_brings_the_users_window_back(self):
        self.assertEqual(self.shielded(False), (False, [('user', 900)]))

    def test_the_update_data_result_comes_to_the_front_in_both(self):
        box = Window(31)
        self.assertEqual(self.shielded(True, box)[1], [('box', 31)])
        self.assertEqual(self.shielded(False, box)[1], [('box', 31)])


class EscapeTests(unittest.TestCase):
    def test_esc_counts_anywhere_until_lychee_works_offscreen(self):
        front = [False]
        stop = StopSignal(in_front=lambda: front[0])
        self.assertTrue(stop.escape_counts())      # Preview: Lychee is in front, Esc is the program's
        stop.own_only = True                       # BG: the keyboard is the user's
        self.assertFalse(stop.escape_counts())     # Esc in another program is theirs
        front[0] = True
        self.assertTrue(stop.escape_counts())      # Esc in this program's window stops the run


class GuardTests(unittest.TestCase):
    """The focus guard: pids by window handle below."""
    PIDS = {10: 1, 11: 1, 20: 2, 21: 3, 30: 9, 31: 9}  # 9 is Lychee

    def setUp(self):
        self.given, self.alive = [], set(self.PIDS)
        for patched in (
                mock.patch.object(background, '_owner_pid', lambda hwnd: self.PIDS.get(hwnd)),
                mock.patch.object(background, 'give_foreground', self.given.append),
                mock.patch.object(background.win32gui, 'IsWindow', lambda hwnd: hwnd in self.alive)):
            patched.start()
            self.addCleanup(patched.stop)

    def test_lychee_in_front_gives_the_foreground_back(self):
        screen = background.Hidden(9, 30, user_window=10)
        screen.look(30)
        self.assertEqual((self.given, screen.returns), ([10], 1))

    def test_the_guard_follows_the_user_to_another_program(self):
        screen = background.Hidden(9, 30, user_window=10)
        screen.look(20)      # the user went to another program
        screen.look(21)      # and on to a third
        self.assertEqual((self.given, screen.returns), ([], 0))  # nobody is pulled back
        screen.look(31)      # a dialog of Lychee took the foreground
        self.assertEqual(self.given, [21])                        # back to where the user was last

    def test_a_window_that_has_gone_falls_back_to_where_the_user_began(self):
        screen = background.Hidden(9, 30, user_window=10)
        screen.look(20)
        self.alive.discard(20)
        screen.look(30)
        self.assertEqual(self.given, [10])

    def test_nothing_in_front_and_no_window_to_go_to_do_nothing(self):
        screen = background.Hidden(9, 30)
        screen.look(0)
        screen.look(30)
        self.assertEqual((self.given, screen.returns), ([], 0))

    def test_the_end_gives_the_foreground_back_only_when_lychee_has_it(self):
        for front, expected in ((20, []), (31, [20])):
            self.given.clear()
            screen = background.Hidden(9, 30, user_window=20)
            with mock.patch.object(background, '_top_windows', lambda pid: []), \
                    mock.patch.object(background, '_disable_transitions', lambda hwnd, on: None), \
                    mock.patch.object(background._user32, 'GetForegroundWindow', lambda: front):
                screen.__exit__(None, None, None)
            self.assertEqual(self.given, expected, front)


class Board:
    """The clipboard as the program sees it without opening it."""

    def __init__(self):
        self.sequence, self.open, self.owner, self.now = 100, False, None, 50.0

    def patched(self):
        return mock.patch.multiple(clipboard, clipboard_sequence=lambda: self.sequence,
                                   clipboard_open=lambda: self.open)


class CopyLychee(Lychee):
    """copy() with the keys left out: `script` is what happens to the clipboard at each poll,
    and a posted Ctrl+C (`on_copy`) is Lychee copying."""

    copy_quiet = .15

    def __init__(self, board, script, on_copy):
        super().__init__()
        self.board, self.script, self.sent, self.on_copy = board, list(script), [], on_copy
        self.background, self.pid, self.warnings = True, 4242, []

    def clipboard_shortcut(self, window, key, settle=True):
        self.sent.append(key)
        self.on_copy(self.board, len(self.sent))

    def warn(self, text):
        self.warnings.append(text)

    def sleep(self, seconds):
        self.board.now += seconds
        if self.script:
            self.script.pop(0)(self.board)


def lychee_copies(board, nth=1):
    board.sequence += 2
    board.owner = 4242


def user_copies(board, nth=1):
    board.sequence += 1
    board.owner = 777


def idle(board):
    pass


class SharedClipboardTests(unittest.TestCase):
    def run_copy(self, script, on_copy=lychee_copies, background_mode=True):
        board, reads, noted = Board(), [], []
        lychee = CopyLychee(board, script, on_copy)
        lychee.background = background_mode
        with board.patched(), \
                mock.patch.object(lychee_ui, 'clipboard_text', lambda: reads.append(board.owner) or 'A\tB'), \
                mock.patch.object(lychee_ui, 'clipboard_owner_pid', lambda: board.owner), \
                mock.patch.object(lychee_ui, 'note_own_clipboard', lambda: noted.append(board.sequence)), \
                mock.patch.object(clipboard.time, 'monotonic', lambda: board.now), \
                mock.patch.object(lychee_ui.time, 'monotonic', lambda: board.now):
            value = lychee.copy('grid', 5)
        return value, reads, noted, lychee

    def test_lychees_copy_is_read_and_noted_as_the_programs_own(self):
        value, reads, noted, lychee = self.run_copy([idle] * 40)
        self.assertEqual((value, reads, lychee.sent, lychee.warnings), ('A\tB', [4242], ['C'], []))
        self.assertEqual(noted, [102])

    def test_what_the_user_copied_meanwhile_is_not_read_as_the_grid(self):
        # The user's copy lands right after Lychee's: the clipboard holds theirs.
        value, reads, noted, lychee = self.run_copy([user_copies] + [idle] * 60)
        self.assertEqual(value, 'A\tB')
        self.assertEqual(reads, [4242])            # the clipboard was opened for Lychee's copy only
        self.assertEqual(lychee.sent, ['C', 'C'])  # the copy was asked for once more
        self.assertEqual(lychee.warnings, [])

    def test_a_clipboard_without_an_owner_is_read_as_before(self):
        def copies(board, nth=1):
            board.sequence += 2
            board.owner = None

        value, reads, _, lychee = self.run_copy([idle] * 40, copies)
        self.assertEqual((value, reads, lychee.sent), ('A\tB', [None], ['C']))

    def test_a_clipboard_that_never_looks_like_lychees_is_read_after_all_with_one_warning(self):
        # Should the owner test be wrong on some machine, a run is slower, never stuck.
        value, reads, noted, lychee = self.run_copy([idle] * 200, user_copies)
        self.assertEqual(value, 'A\tB')
        self.assertEqual(lychee.sent, ['C'] * (1 + lychee_ui.COPY_RESENDS))
        self.assertEqual(len(lychee.warnings), 1)
        self.assertEqual(noted, [])                # not given back as the program's own
        lychee.script = [idle] * 200
        with lychee.board.patched(), \
                mock.patch.object(lychee_ui, 'clipboard_text', lambda: 'A\tB'), \
                mock.patch.object(lychee_ui, 'clipboard_owner_pid', lambda: 777), \
                mock.patch.object(clipboard.time, 'monotonic', lambda: lychee.board.now), \
                mock.patch.object(lychee_ui.time, 'monotonic', lambda: lychee.board.now):
            lychee.copy('grid', 5)
        self.assertEqual(len(lychee.warnings), 1)  # said once a run

    def test_preview_does_not_ask_who_copied(self):
        value, reads, _, lychee = self.run_copy([idle] * 40, user_copies, background_mode=False)
        self.assertEqual((value, lychee.sent), ('A\tB', ['C']))

    def paste(self, during):
        board = Board()
        lychee = CopyLychee(board, [], lambda b, nth: during(b))
        with board.patched(), \
                mock.patch.object(lychee_ui, 'clipboard_text', lambda value: setattr(board, 'sequence', 200)), \
                mock.patch.object(lychee_ui, 'clipboard_owner_pid', lambda: board.owner), \
                mock.patch.object(lychee_ui, 'clipboard_sequence', lambda: board.sequence), \
                mock.patch.object(clipboard.time, 'monotonic', lambda: board.now), \
                mock.patch.object(lychee_ui.time, 'monotonic', lambda: board.now):
            lychee.paste('grid', '1\r\n2')
        return lychee

    def test_a_paste_nobody_disturbed_says_nothing(self):
        lychee = self.paste(idle)
        self.assertEqual((lychee.sent, lychee.warnings), (['V'], []))

    def test_a_clipboard_that_lychee_itself_touched_during_the_paste_says_nothing(self):
        lychee = self.paste(lychee_copies)
        self.assertEqual(lychee.warnings, [])

    def test_a_copy_by_the_user_during_a_paste_is_reported(self):
        lychee = self.paste(user_copies)
        self.assertEqual(len(lychee.warnings), 1)
        self.assertIn('Clipboard', lychee.warnings[0])


class GiveBackTests(unittest.TestCase):
    def setUp(self):
        self.sequence, self.restored = [100], []
        for patched in (
                mock.patch.object(clipboard, 'clipboard_sequence', lambda: self.sequence[0]),
                mock.patch.object(clipboard, 'restore_clipboard', self.restored.append)):
            patched.start()
            self.addCleanup(patched.stop)
        clipboard.forget_own_clipboard()
        self.addCleanup(clipboard.forget_own_clipboard)

    def test_a_run_that_never_used_the_clipboard_leaves_it_alone(self):
        self.assertFalse(clipboard.give_back_clipboard(['saved']))
        self.assertEqual(self.restored, [])

    def test_the_programs_own_content_is_replaced_by_what_the_user_had(self):
        self.sequence[0] = 140
        clipboard.note_own_clipboard()
        self.assertTrue(clipboard.give_back_clipboard(['saved']))
        self.assertEqual(self.restored, [['saved']])

    def test_what_the_user_copied_during_the_run_stays(self):
        self.sequence[0] = 140
        clipboard.note_own_clipboard()
        self.sequence[0] = 141                     # the user copied something after that
        self.assertFalse(clipboard.give_back_clipboard(['saved']))
        self.assertEqual(self.restored, [])

    def test_no_snapshot_means_nothing_to_give_back(self):
        clipboard.note_own_clipboard()
        self.assertFalse(clipboard.give_back_clipboard(None))

    def test_a_new_run_forgets_the_last_one(self):
        clipboard.note_own_clipboard()
        clipboard.forget_own_clipboard()
        self.assertFalse(clipboard.clipboard_is_own())


if __name__ == '__main__':
    unittest.main()

# ====== END OF MODULES ======
