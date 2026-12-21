# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
import pyreadstat
import pandas as pd
import re # <<< เพิ่ม: import re สำหรับการเรียงลำดับ

# ==============================================================================
#  ส่วนที่ 1: โค้ดสำหรับฟังก์ชันเรียงลำดับตัวแปร
# ==============================================================================

def natural_sort_key(s):
    """
    แยกสตริงออกเป็นส่วนของตัวอักษรและตัวเลข แล้วแปลงเป็นคีย์ที่เสถียร
    """
    parts = re.split(r'(\d+)', s)
    key = []
    for part in parts:
        if not part: continue
        if part.isdigit():
            key.append((1, int(part)))
        else:
            key.append((0, part.lower()))
    return key

LOOP_VAR_RE = re.compile(r'^[Ii]_(\d+)_(.+)$')                  # I_1_q1_1_O2
LOOP_OPTION_RE = re.compile(r'_(O\d+|oth\d*)$', re.IGNORECASE)   # _O1 (ตัวเลือก MA), _oth (ระบุอื่นๆ)
LOOP_ATTR_RE = re.compile(r'_([A-Za-z]{1,3})\d+$')               # _l1, _r1 (Loop Attribute)
OTH_RE = re.compile(r'_oth\d*$', re.IGNORECASE)                  # q1_1_oth
SPEC_VAR_RE = re.compile(r'(^|_)S_\d+_\d+$|^Q_\d+_S_', re.IGNORECASE)  # S_180_5, q22_1_S_91_11, Q_100_S_q31_1_1 (ช่องระบุของระบบ)
NUM_LOOP_RE = re.compile(r'^(.*\d.*?)_(\d+)([A-Za-z]{0,3})$')     # q1_1a_207 -> (q1_1a, 207), q19a_3b -> (q19a, 3, ข้อย่อย b)
MID_LOOP_RE = re.compile(r'^(.*\d.*?)_(\d+)_(\d+)$')               # q31_2_4 -> (q31, Loop 2, ข้อย่อย 4)
HASH_LOOP_RE = re.compile(r'^(.+?)#(\d+)(\$.*)?$')               # C1#3$2 -> (C1, 3)
GRID_ROW_RE = re.compile(r'^T_(\d+)_(\d+)$', re.IGNORECASE)      # T_213_5 (แถวที่ 5 ของตาราง 213)
GRID_OTH_RE = re.compile(r'_oth_T_\d+_\d+$', re.IGNORECASE)      # e3_spf_oth_T_213_5 (ช่องระบุของแถวในตาราง)

def loop_question_base(rest):
    """
    หาชื่อข้อของตัวแปร I_ Loop:
      p6_l3 -> p6_l (Attribute l1..ln คือข้อเดียวกัน), p6_l3_O1 -> p6_l
      q1_1_O2 -> q1_1, na1_oth -> na1
      p6_2 / p6_3 / b1_10 / Q_195 -> คงเดิม (เลขล้วนถือเป็นคนละข้อ)
    """
    base = LOOP_OPTION_RE.sub('', rest) or rest
    m = LOOP_ATTR_RE.search(base)
    if m and m.start() > 0:
        base = base[:m.start()] + '_' + m.group(1)
    return base

def normalize_label(text):
    """ตัดข้อความในวงเล็บ (มักเป็นชื่อแบรนด์/ชื่อ Loop) ตัวเลข และเครื่องหมายออก เหลือตัวโจทย์ไว้เทียบกัน"""
    text = re.sub(r'\([^)]*\)|\[[^\]]*\]|\{[^}]*\}', '', str(text or ''))
    return re.sub(r'[\W\d_]+', '', text).lower()

def classify_var(var):
    """
    คืน
      ('member', family, loop, signature) = ตัวแปรของข้อ Loop
      ('attach',)                         = ตัวแปร _oth / S_<n>_<n> ที่ติดมากับข้อ (ย้ายไปท้ายข้อ)
      None                                = ตัวแปรทั่วไป
    - I_<loop>_...  : ดูจากชื่ออย่างเดียว (ชัดเจนอยู่แล้ว)
    - T_<ข้อ>_<แถว> : แถวของตาราง ดูจากชื่ออย่างเดียว (Label แต่ละแถวเป็นชื่อแบรนด์ ไม่ซ้ำกัน)
      ช่องระบุ ..._oth_T_<ข้อ>_<แถว> ถูกย้ายไปท้ายตาราง
    - รูปแบบอื่น เช่น q1_1a_207_O1, q26f_1_O3, q5_2_r1, C1#2$5, q19a_3b : signature = (ข้อย่อย, โจทย์, Value Labels)
      ใช้ตรวจใน sort_loop_order ว่าทุกตัวในข้อเหมือนกันหมดจริงๆ
    """
    name = str(var['name'])
    m = LOOP_VAR_RE.match(name)
    if m:
        return ('member', ('I', loop_question_base(m.group(2)).lower()), int(m.group(1)), None)
    m = GRID_ROW_RE.match(name)
    if m:
        return ('member', ('T', m.group(1)), m.group(2), None)
    if SPEC_VAR_RE.search(name) or GRID_OTH_RE.search(name) or OTH_RE.search(name):
        return ('attach',)
    m = HASH_LOOP_RE.match(name)
    if not m:
        base = LOOP_OPTION_RE.sub('', name)
        attr = LOOP_ATTR_RE.search(base)
        if attr and attr.start() > 0:
            base = base[:attr.start()]
        m = NUM_LOOP_RE.match(base)
    if not m:
        return None
    stem, loop = m.group(1), m.group(2)
    sub = (m.group(3) or '').lower() if m.re is NUM_LOOP_RE else ''
    return ('member', ('N', stem.lower()), loop, (sub,) + label_signature(var))

def label_signature(var):
    values = tuple(sorted((str(k), str(v)) for k, v in (var.get('values') or {}).items()))
    return (normalize_label(var.get('label')), values)

def classify_mid_loop(var):
    """
    ทางเลือกสำรองเมื่อเลขท้ายไม่ใช่ Loop: q31_<Loop>_<ข้อย่อย>
    เช่น q31_1_1..q31_1_4 (คนที่ 1), q31_2_1..q31_2_4 (คนที่ 2) -> ข้อ q31, Loop = เลขกลาง
    """
    m = MID_LOOP_RE.match(LOOP_OPTION_RE.sub('', str(var['name'])))
    if not m:
        return None
    return ('member', ('N', m.group(1).lower()), m.group(2), (m.group(3),) + label_signature(var))

def accepted_families(infos):
    """
    เป็นข้อ Loop ได้เมื่อ: มีมากกว่า 1 Loop และ (ถ้าไม่ใช่ I_ / T_) โจทย์ + Value Labels ต้องเหมือนกันทุก Loop
    (เทียบแยกตามข้อย่อย เช่น q19a_1a = ชื่อ, q19a_1b = อายุ)
    """
    loops_per_family, signatures = {}, {}
    for info in infos:
        if info and info[0] == 'member':
            loops_per_family.setdefault(info[1], set()).add(info[2])
            signatures.setdefault(info[1], set()).add(info[3])
    return {f for f, loops in loops_per_family.items()
            if len(loops) > 1 and (f[0] in ('I', 'T') or
                                   len(signatures[f]) == len({sig[0] for sig in signatures[f]}))}

def sort_loop_order(variables):
    """
    variables: list ของ dict ที่มี 'name', 'label', 'values'
    คืน (ลำดับ index ใหม่, จำนวนข้อ Loop ที่พบ, รายการข้อที่ลำดับเปลี่ยน)
    รายการข้อ: dict ของแต่ละข้อ {'question', 'start', 'end' (ตำแหน่งใหม่ รวม _oth/S_ ท้ายข้อ),
                'n_loops', 'n_members', 'n_tail', 'first', 'last'}

    ตัวแปรที่ติดกันเป็นบล็อก (ตัวแปร Loop + _oth/S_) จะถูกจัดเป็น:
      ข้อ A: Loop 1 (ข้อย่อยตามลำดับเดิม) -> Loop 2 -> ... -> _oth/S_ ทั้งหมดของข้อ
      ข้อ B: ...
    ตัวแปรทั่วไปอยู่ที่เดิมและเป็นตัวคั่นบล็อก (ไม่ย้ายอะไรข้ามมัน)
    """
    infos = [classify_var(v) for v in variables]
    loop_families = accepted_families(infos)
    # ตัวที่ใช้เลขท้ายเป็น Loop ไม่ได้ ลองใช้เลขกลางแทน (q31_<Loop>_<ข้อย่อย>)
    infos = [classify_mid_loop(v) or info
             if info and info[0] == 'member' and info[1] not in loop_families else info
             for v, info in zip(variables, infos)]
    loop_families = accepted_families(infos)
    infos = [None if info and info[0] == 'member' and info[1] not in loop_families else info
             for info in infos]

    # ข้อที่ไม่ใช่ I_ (รวมตาราง T_) ต้องอยู่ในบล็อกเดียวครบทุกตัว ถ้าถูกตัวแปรอื่นคั่นแยกเป็นหลายช่วง -> ไม่แตะข้อนั้น
    while True:
        block_of, block_id = {}, 0
        for info in infos:
            if not info:
                block_id += 1
            elif info[0] == 'member' and info[1][0] != 'I':
                block_of.setdefault(info[1], set()).add(block_id)
        split = {f for f, blocks in block_of.items() if len(blocks) > 1}
        if not split:
            break
        infos = [None if info and info[0] == 'member' and info[1] in split else info
                 for info in infos]
    loop_families -= {f for f in loop_families if f[0] != 'I' and f not in block_of}

    result, block = [], []
    changed = []

    def flush():
        groups, tails, lead = {}, {}, []
        ranks = {}
        current = None   # ข้อ Loop ของตัวล่าสุด
        for idx in block:
            info = infos[idx]
            if info[0] == 'member':
                family, loop = info[1], info[2]
                rank = ranks.setdefault(family, {})
                rank.setdefault(loop, len(rank))
                loop_key = loop if family[0] == 'I' else rank[loop]
                groups.setdefault(family, []).append((loop_key, idx))
                current = family
            elif current is None:
                lead.append(idx)
            else:
                # _oth / S_ ทุกตัวไปท้ายข้อ เพื่อให้ Loop 1..n ติดกันไม่มีอะไรคั่น
                tails.setdefault(current, []).append(idx)
        result.extend(lead)
        for family, items in groups.items():
            start = len(result)
            result.extend(idx for _, idx in sorted(items))
            tail = tails.get(family, [])
            result.extend(tail)
            segment = result[start:]
            if segment != list(range(start, len(result))):
                changed.append({
                    'question': family_display(family),
                    'start': start, 'end': len(result) - 1,
                    'n_loops': len(ranks[family]), 'n_members': len(items), 'n_tail': len(tail),
                    'first': variables[segment[0]]['name'], 'last': variables[segment[-1]]['name'],
                })
        block.clear()

    for i, info in enumerate(infos):
        if info:
            block.append(i)
        else:
            flush()
            result.append(i)
    flush()
    return result, len(loop_families), changed


def family_display(family):
    kind, key = family
    if kind == 'I':
        return f"I_n_{key}"
    if kind == 'T':
        return f"T_{key}_n"
    return key


def compute_auto_trim(names, start_var, end_var, head_anchor="Date", keep_vars=("Status",)):
    """
    คืน index ของตัวแปรที่ต้องตัด:
    - หัว: ตั้งแต่ head_anchor (ถ้าไม่พบ เริ่มจากตัวแรก) จนถึงก่อน start_var โดยเว้น keep_vars ไว้
    - ท้าย: ทุกตัวแปรหลัง end_var
    """
    start_idx = names.index(start_var)
    end_idx = names.index(end_var)
    if start_idx > end_idx:
        raise ValueError(f"ตัวแปรเริ่มต้น '{start_var}' อยู่หลังตัวแปรสุดท้าย '{end_var}'")
    lower = [n.lower() for n in names]
    head_from = lower.index(head_anchor.lower()) if head_anchor.lower() in lower else 0
    keep = {k.lower() for k in keep_vars}
    head = [i for i in range(head_from, start_idx) if lower[i] not in keep]
    tail = list(range(end_idx + 1, len(names)))
    return head, tail

# ==============================================================================
#  ส่วนที่ 2: หน้าต่าง Popup (อยู่กลางโปรแกรมเสมอ)
# ==============================================================================

def center_window(win, parent=None, width=None, height=None):
    """
    วางหน้าต่างไว้กลาง parent (ถ้าไม่ระบุ parent = กลางจอ)
    ถ้าไม่ระบุขนาด จะใช้ขนาดตามเนื้อหา และหน้าต่างยังปรับขนาดตามเนื้อหาได้
    """
    win.update_idletasks()
    w = width or win.winfo_reqwidth()
    h = height or win.winfo_reqheight()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    if parent is None:
        x, y = (sw - w) // 2, (sh - h) // 2
    else:
        top = parent.winfo_toplevel()
        # geometry() วางที่มุมกรอบหน้าต่าง แต่ rootx/rooty คือมุมพื้นที่เนื้อหา -> หักขอบ + แถบชื่อออก
        border_x = top.winfo_rootx() - top.winfo_x()
        border_y = top.winfo_rooty() - top.winfo_y()
        x = top.winfo_rootx() + (top.winfo_width() - w) // 2 - border_x
        y = top.winfo_rooty() + (top.winfo_height() - h) // 2 - border_y
    x = min(max(x, 0), max(sw - w, 0))
    y = min(max(y, 0), max(sh - h - 40, 0))
    size = f"{w}x{h}" if width or height else ""
    win.geometry(f"{size}+{x}+{y}")

POPUP_ICONS = {
    'info':     ('i', '#2563eb'),
    'warning':  ('!', '#f59e0b'),
    'error':    ('✕', '#dc2626'),
    'question': ('?', '#2563eb'),
}

def popup(kind, title, message, parent=None, ask=False):
    """
    ใช้แทน messagebox ของ Windows (ซึ่งไม่ขึ้นกลางโปรแกรม)
    ask=True -> ปุ่ม ใช่ / ไม่ใช่ คืนค่า True เมื่อกด ใช่
    """
    parent = parent or tk._default_root
    dlg = tk.Toplevel(parent)
    dlg.withdraw()
    dlg.title(title)
    dlg.configure(background='white')
    dlg.transient(parent.winfo_toplevel())
    dlg.resizable(False, False)

    body = tk.Frame(dlg, background='white', padx=20, pady=16)
    body.pack(fill=tk.BOTH, expand=True)
    symbol, color = POPUP_ICONS[kind]
    icon = tk.Canvas(body, width=40, height=40, background='white', highlightthickness=0)
    icon.create_oval(2, 2, 38, 38, fill=color, outline=color)
    icon.create_text(20, 20, text=symbol, fill='white', font=("Segoe UI", 15, "bold"))
    icon.pack(side=tk.LEFT, anchor='n', padx=(0, 14))
    tk.Label(body, text=message, background='white', font=("Segoe UI", 10),
             justify='left', anchor='w', wraplength=480).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    result = {'value': False}
    def close(value):
        result['value'] = value
        dlg.destroy()

    btns = tk.Frame(dlg, background='#f3f4f6', padx=12, pady=10)
    btns.pack(fill=tk.X)
    if ask:
        ttk.Button(btns, text="ไม่ใช่", command=lambda: close(False), style='Secondary.TButton',
                   width=9, cursor='hand2').pack(side=tk.RIGHT, padx=(6, 0))
        ok = ttk.Button(btns, text="ใช่", command=lambda: close(True), style='Green.TButton',
                        width=9, cursor='hand2')
    else:
        ok = ttk.Button(btns, text="ตกลง", command=lambda: close(True), style='Green.TButton',
                        width=9, cursor='hand2')
    ok.pack(side=tk.RIGHT)
    dlg.bind("<Return>", lambda e: close(True))
    dlg.bind("<Escape>", lambda e: close(False))
    dlg.protocol("WM_DELETE_WINDOW", lambda: close(False))

    center_window(dlg, parent)
    dlg.deiconify()
    dlg.grab_set()
    ok.focus_set()
    parent.wait_window(dlg)
    return result['value']

def popup_info(title, message, parent=None):
    popup('info', title, message, parent)

def popup_warning(title, message, parent=None):
    popup('warning', title, message, parent)

def popup_error(title, message, parent=None):
    popup('error', title, message, parent)

def popup_yesno(title, message, parent=None):
    return popup('question', title, message, parent, ask=True)

# ==============================================================================
#  ส่วนที่ 3: คลาสโปรแกรมหลัก SpssVariableEditor
# ==============================================================================

class SpssVariableEditor:
    def __init__(self, root):
        self.root = root
        self.root.title("Get Syntax from SPSS Variables V2")
        self.root.withdraw()   # ซ่อนไว้ก่อน จัดกลางจอเสร็จแล้วค่อยแสดง (ไม่ให้เด้งจากมุมจอ)
        self.root.configure(background='white')

        self.df = None
        self.meta = None
        self.variables_data = [] 
        self.original_filepath = None
        self.sort_highlight = {}   # ชื่อตัวแปร -> tag สีไฮไลท์ของข้อที่ถูก Sort
        self.sort_report_win = None

        # --- การตั้งค่า Style ---
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("White.TFrame", background="white")
        style.configure("TLabel", background="white", font=("Segoe UI", 9))
        style.configure("TRadiobutton", background="white", font=("Segoe UI", 10))

        # --- ปุ่มแบบ Flat: (ปกติ, hover, กด, สีตัวอักษร) ---
        BUTTON_COLORS = {
            'Green.TButton':     ('#16a34a', '#15803d', '#166534', 'white'),
            'Blue.TButton':      ('#2563eb', '#1d4ed8', '#1e40af', 'white'),
            'Red.TButton':       ('#dc2626', '#b91c1c', '#991b1b', 'white'),
            'Orange.TButton':    ('#f97316', '#ea580c', '#c2410c', 'white'),
            'Secondary.TButton': ('#e5e7eb', '#d1d5db', '#9ca3af', '#1f2937'),
        }
        DISABLED_BG, DISABLED_FG = '#e9ecef', '#9ca3af'
        for name, (bg, hover, pressed, fg) in BUTTON_COLORS.items():
            style.configure(name, foreground=fg, background=bg,
                            bordercolor=bg, lightcolor=bg, darkcolor=bg,
                            focuscolor=bg, focusthickness=0, borderwidth=0, relief='flat',
                            font=('Segoe UI', 10, 'bold'), padding=(14, 7))
            state_bg = [('disabled', DISABLED_BG), ('pressed', pressed), ('active', hover)]
            style.map(name,
                      background=state_bg, bordercolor=state_bg,
                      lightcolor=state_bg, darkcolor=state_bg, focuscolor=state_bg,
                      foreground=[('disabled', DISABLED_FG)],
                      relief=[('pressed', 'flat'), ('!pressed', 'flat')])
        style.configure('Blue.TButton', padding=(6, 5), font=('Segoe UI', 11, 'bold'))
        style.configure("White.Vertical.TScrollbar", troughcolor='white', background='lightgrey', bordercolor='white')
        style.configure("White.Horizontal.TScrollbar", troughcolor='white', background='lightgrey', bordercolor='white')
        
        GRID_LINE_COLOR = "#DCDCDC"; HEADER_BG = "#EFEFEF"; ODD_ROW_BG = "#F0F8FF"
        EVEN_ROW_BG = "#FFFFFF"; SELECT_BG = "#0078D7"; SELECT_FG = "white"
        style.configure("Treeview.Heading", background=HEADER_BG, foreground="black", relief="flat", font=("Segoe UI", 10, "bold"))
        style.map("Treeview.Heading", relief=[('active','groove'),('pressed','sunken')])
        style.map('Treeview', background=[('selected', SELECT_BG)], foreground=[('selected', SELECT_FG)])
        style.configure("Treeview", rowheight=25, background=GRID_LINE_COLOR, fieldbackground=GRID_LINE_COLOR, font=("Segoe UI", 9))
        
        # --- สร้างส่วนของ UI ---
        control_frame = ttk.Frame(self.root, padding="10", style="White.TFrame")
        control_frame.pack(fill=tk.X)

        self.load_button = ttk.Button(control_frame, text="📂  โหลดไฟล์ SPSS", command=self.load_file, style='Green.TButton', cursor='hand2')
        self.load_button.pack(side=tk.LEFT, padx=5)
        
        # <<< จุดที่แก้ไข: ลบ Combobox สำหรับเลือก Encoding ออก >>>
        # encoding_label = ttk.Label(control_frame, text="Encoding:")
        # encoding_label.pack(side=tk.LEFT, padx=(10, 2))
        # self.encoding_combo = ttk.Combobox(control_frame, values=['cp874', 'tis-620', 'utf-8'], width=10, state="readonly")
        # self.encoding_combo.set('cp874'); self.encoding_combo.pack(side=tk.LEFT, padx=2)

        # --- กรอบสำหรับปุ่มจัดการตัวแปร ---
        manipulation_frame = ttk.Frame(control_frame, style="White.TFrame")
        manipulation_frame.pack(side=tk.LEFT, padx=(15, 2))

        self.move_up_button = ttk.Button(manipulation_frame, text="▲", command=self.move_up, state=tk.DISABLED, style='Blue.TButton', width=3, cursor='hand2')
        self.move_up_button.pack(side=tk.LEFT, padx=2)
        self.move_down_button = ttk.Button(manipulation_frame, text="▼", command=self.move_down, state=tk.DISABLED, style='Blue.TButton', width=3, cursor='hand2')
        self.move_down_button.pack(side=tk.LEFT, padx=2)

        self.sort_button = ttk.Button(manipulation_frame, text="⇅  Sort loop", command=self.sort_variables, state=tk.DISABLED, style='Orange.TButton', cursor='hand2')
        self.sort_button.pack(side=tk.LEFT, padx=(10,2))

        self.save_button = ttk.Button(control_frame, text="💾  สร้าง Syntax...", command=self.save_syntax_file, state=tk.DISABLED, style='Red.TButton', cursor='hand2')
        self.save_button.pack(side=tk.RIGHT, padx=5)
        
        instruction_label = ttk.Label(control_frame, text="เลือกแถวแล้วกด 'Delete' เพื่อลบ / ดับเบิลคลิกเพื่อดู Values")
        instruction_label.pack(side=tk.LEFT, padx=20)

        # --- สร้างตารางแสดงผล (Treeview) ---
        tree_frame = ttk.Frame(self.root, padding="10", style="White.TFrame")
        tree_frame.pack(fill=tk.BOTH, expand=True)
        columns = ("#", "Name", "Type", "Label", "Values")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("#", text="ลำดับ"); self.tree.heading("Name", text="Name", anchor='w'); self.tree.heading("Type", text="Type"); self.tree.heading("Label", text="Label", anchor='w'); self.tree.heading("Values", text="Values", anchor='w')
        self.tree.column("#", width=50, anchor=tk.CENTER, stretch=False); self.tree.column("Name", width=150, anchor='w', stretch=True); self.tree.column("Type", width=80, anchor=tk.CENTER, stretch=False); self.tree.column("Label", width=300, anchor='w', stretch=True); self.tree.column("Values", width=300, anchor='w', stretch=True)
        self.tree.tag_configure('oddrow', background=ODD_ROW_BG); self.tree.tag_configure('evenrow', background=EVEN_ROW_BG)
        # ไฮไลท์ข้อที่ถูก Sort: สลับ 2 สีระหว่างข้อที่ติดกัน, แถว _oth / S_ ท้ายข้อใช้สีเข้มกว่า
        self.tree.tag_configure('sortA', background='#FFF4C2'); self.tree.tag_configure('sortA_tail', background='#FFE380')
        self.tree.tag_configure('sortB', background='#DDF4DD'); self.tree.tag_configure('sortB_tail', background='#B5E6B5')
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview, style="White.Vertical.TScrollbar")
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview, style="White.Horizontal.TScrollbar")
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y); hsb.pack(side=tk.BOTTOM, fill=tk.X); self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree.bind("<Delete>", self.delete_selected); self.tree.bind("<<TreeviewSelect>>", self.on_selection_change); self.tree.bind("<Double-1>", self.show_value_labels)

        center_window(self.root, width=950, height=600)
        self.root.deiconify()

    # <<< จุดที่แก้ไข: ปรับปรุงฟังก์ชัน load_file ทั้งหมด >>>
    def load_file(self):
        file_path = filedialog.askopenfilename(
            title="เลือกไฟล์ SPSS",
            filetypes=(("SPSS Data File", "*.sav"), ("All files", "*.*"))
        )
        if not file_path:
            return

        self.original_filepath = file_path
        
        # รายการ Encoding ที่จะใช้ทดลองเปิดไฟล์ (เรียงจากที่พบบ่อยสำหรับภาษาไทย)
        encodings_to_try = ['cp874', 'tis-620', 'utf-8']
        
        df_loaded = None
        meta_loaded = None
        successful_encoding = None

        # วนลูปเพื่อทดลองเปิดไฟล์ด้วย Encoding แต่ละตัว
        for encoding in encodings_to_try:
            try:
                # พยายามอ่านไฟล์ด้วย encoding ปัจจุบัน
                df_loaded, meta_loaded = pyreadstat.read_sav(
                    self.original_filepath,
                    encoding=encoding,
                    apply_value_formats=False,
                    dates_as_pandas_datetime=True
                )
                # ถ้าสำเร็จ ให้เก็บชื่อ encoding ไว้ แล้วออกจาก loop
                successful_encoding = encoding
                print(f"File loaded successfully with encoding: {successful_encoding}")
                break
            except Exception as e:
                # ถ้าไม่สำเร็จ ให้ข้ามไปลองตัวถัดไป (อาจจะ print error ไว้ดูใน console)
                print(f"Failed to load with encoding '{encoding}': {e}")
                continue
        
        # ตรวจสอบว่าโหลดไฟล์สำเร็จหรือไม่
        if successful_encoding:
            # ถ้าสำเร็จ, ดำเนินการต่อเหมือนเดิม
            self.df = df_loaded
            self.meta = meta_loaded
            
            self.variables_data.clear()
            self.clear_sort_highlight()
            for i, name in enumerate(self.meta.column_names):
                display_type = "Numeric"
                if 'datetime' in str(self.df[name].dtype.name).lower():
                    display_type = "Date"
                elif hasattr(self.meta, 'readstat_variable_types') and self.meta.readstat_variable_types.get(name, '').upper().startswith('A'):
                    display_type = "String"
                
                self.variables_data.append({
                    'name': name,
                    'display_type': display_type,
                    'label': self.meta.column_labels[i] if self.meta.column_labels else "",
                    'values': self.meta.variable_value_labels.get(name, {})
                })
                
            self.populate_treeview()
            self.save_button['state'] = tk.NORMAL
            self.sort_button['state'] = tk.NORMAL
            self.ask_trim_option(successful_encoding)
        else:
            # ถ้าลองทุกตัวแล้วยังไม่สำเร็จ ให้แสดงข้อความแจ้งเตือน
            popup_error(
                "เกิดข้อผิดพลาด",
                f"ไม่สามารถอ่านไฟล์ SPSS ได้\n"
                f"ได้ทดลองใช้ Encoding ต่อไปนี้แล้ว แต่ไม่สำเร็จ:\n"
                f"{', '.join(encodings_to_try)}\n\n"
                "กรุณาตรวจสอบไฟล์ หรือลองหา Encoding ที่ถูกต้อง"
            )

    def ask_trim_option(self, encoding):
        names = [v['name'] for v in self.variables_data]

        dlg = tk.Toplevel(self.root)
        dlg.withdraw()
        dlg.title("ตัดตัวแปรหัว-ท้าย")
        dlg.configure(background='white')
        dlg.transient(self.root)
        dlg.resizable(False, False)

        frm = ttk.Frame(dlg, padding=15, style="White.TFrame")
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frm,
            text=f"โหลดไฟล์ {os.path.basename(self.original_filepath)} แล้ว "
                 f"({len(names)} ตัวแปร, Encoding: {encoding})\n\nต้องการตัดตัวแปรหัว-ท้ายอย่างไร?",
            font=("Segoe UI", 10)
        ).grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 8))

        mode = tk.StringVar(value="auto")
        input_frame = ttk.Frame(frm, padding=(20, 5, 0, 5), style="White.TFrame")

        def toggle():
            if mode.get() == "auto":
                input_frame.grid()
                start_combo.focus_set()
            else:
                input_frame.grid_remove()

        ttk.Radiobutton(frm, text="1. ตัดอัตโนมัติ (หัว-ท้าย)", variable=mode, value="auto",
                        command=toggle).grid(row=1, column=0, columnspan=2, sticky='w')
        input_frame.grid(row=2, column=0, columnspan=2, sticky='w')
        ttk.Radiobutton(frm, text="2. เลือกตัดเอง", variable=mode, value="manual",
                        command=toggle).grid(row=3, column=0, columnspan=2, sticky='w', pady=(4, 0))

        ttk.Label(input_frame, text="ตัวแปรเริ่มต้น:").grid(row=0, column=0, sticky='w', pady=3)
        start_combo = ttk.Combobox(input_frame, values=names, width=30)
        start_combo.grid(row=0, column=1, sticky='w', padx=5, pady=3)
        ttk.Label(input_frame, text="ตัวแปรสุดท้าย:").grid(row=1, column=0, sticky='w', pady=3)
        end_combo = ttk.Combobox(input_frame, values=names, width=30)
        end_combo.grid(row=1, column=1, sticky='w', padx=5, pady=3)
        if names:
            end_combo.set(names[-1])
        ttk.Label(
            input_frame,
            text="* ตัดตั้งแต่ Date จนถึงก่อนตัวแปรเริ่มต้น (เว้น Status ไว้)\n"
                 "* ตัดทุกตัวแปรที่อยู่หลังตัวแปรสุดท้าย",
            foreground="#666666"
        ).grid(row=2, column=0, columnspan=2, sticky='w', pady=(5, 0))

        def resolve(text):
            text = text.strip()
            if text in names:
                return text
            matches = [n for n in names if n.lower() == text.lower()]
            return matches[0] if matches else None

        def preview(label, idxs):
            shown = [names[i] for i in idxs[:15]]
            more = f" ... (+{len(idxs) - 15})" if len(idxs) > 15 else ""
            return f"{label} {len(idxs)} ตัว: " + (", ".join(shown) + more if idxs else "-")

        def on_ok():
            if mode.get() == "manual":
                dlg.destroy()
                return
            start_var = resolve(start_combo.get())
            end_var = resolve(end_combo.get())
            if not start_var or not end_var:
                popup_warning("คำเตือน", "ไม่พบชื่อตัวแปรเริ่มต้นหรือตัวแปรสุดท้ายที่กรอก", parent=dlg)
                return
            try:
                head, tail = compute_auto_trim(names, start_var, end_var)
            except ValueError as e:
                popup_warning("คำเตือน", str(e), parent=dlg)
                return
            if not head and not tail:
                popup_info("แจ้งเตือน", "ไม่มีตัวแปรที่ต้องตัด", parent=dlg)
                dlg.destroy()
                return
            msg = (f"{preview('ตัดหัว', head)}\n\n{preview('ตัดท้าย', tail)}\n\n"
                   f"รวมตัดทั้งหมด {len(head) + len(tail)} ตัวแปร ยืนยันหรือไม่?")
            if not popup_yesno("ยืนยันการตัดตัวแปร", msg, parent=dlg):
                return
            remove = set(head) | set(tail)
            self.variables_data = [v for i, v in enumerate(self.variables_data) if i not in remove]
            self.populate_treeview()
            dlg.destroy()
            popup_info("สำเร็จ", f"ตัดตัวแปร {len(remove)} ตัวแล้ว เหลือ {len(self.variables_data)} ตัวแปร")

        btn_frame = ttk.Frame(frm, style="White.TFrame")
        btn_frame.grid(row=4, column=0, columnspan=2, pady=(12, 0))
        ttk.Button(btn_frame, text="ตกลง", command=on_ok, style='Green.TButton', width=10, cursor='hand2').pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="ยกเลิก", command=dlg.destroy, style='Secondary.TButton', width=10, cursor='hand2').pack(side=tk.LEFT, padx=5)

        dlg.bind("<Return>", lambda e: on_ok())
        dlg.bind("<Escape>", lambda e: dlg.destroy())

        center_window(dlg, self.root)
        dlg.deiconify()
        dlg.grab_set()
        start_combo.focus_set()
        self.root.wait_window(dlg)

    def sort_variables(self):
        if not self.variables_data:
            popup_warning("คำเตือน", "ยังไม่มีข้อมูลตัวแปรให้เรียงลำดับ")
            return

        order, n_loops, changed = sort_loop_order(self.variables_data)
        if order == list(range(len(order))):
            popup_info("แจ้งเตือน", f"พบข้อ Loop / ตาราง {n_loops} ข้อ\nลำดับตัวแปรถูกต้องอยู่แล้ว ไม่มีอะไรต้องเรียง")
            return

        self.variables_data = [self.variables_data[i] for i in order]
        self.sort_highlight = {}
        for k, item in enumerate(changed):
            color = 'sortA' if k % 2 == 0 else 'sortB'
            tail_from = item['end'] - item['n_tail'] + 1
            for pos in range(item['start'], item['end'] + 1):
                tag = color + '_tail' if pos >= tail_from else color
                self.sort_highlight[self.variables_data[pos]['name']] = tag
        self.populate_treeview()
        self.show_sort_report(changed, n_loops)

    def clear_sort_highlight(self):
        self.sort_highlight = {}
        if self.sort_report_win is not None and self.sort_report_win.winfo_exists():
            self.sort_report_win.destroy()
        self.sort_report_win = None

    def show_sort_report(self, changed, n_loops):
        """หน้าต่างสรุปข้อที่ถูก Sort คลิกแถวเพื่อเลื่อนตารางหลักไปที่ข้อนั้น"""
        if self.sort_report_win is not None and self.sort_report_win.winfo_exists():
            self.sort_report_win.destroy()
        win = tk.Toplevel(self.root)
        self.sort_report_win = win
        win.title("ข้อที่ถูก Sort")
        win.configure(background='white')
        win.transient(self.root)
        win.withdraw()

        n_tail = sum(item['n_tail'] for item in changed)
        ttk.Label(
            win, style="TLabel", font=("Segoe UI", 10),
            text=f"พบข้อ Loop / ตาราง {n_loops} ข้อ  •  จัดเรียงใหม่ {len(changed)} ข้อ  •  "
                 f"ย้าย _oth / S_ ไปท้ายข้อ {n_tail} ตัว\n"
                 "คลิกที่ข้อเพื่อเลื่อนไปดูในตาราง (แถวสีเข้ม = _oth / S_ ที่ย้ายไปท้ายข้อ)"
        ).pack(anchor='w', padx=10, pady=(10, 5))

        frame = ttk.Frame(win, padding=(10, 0, 10, 0), style="White.TFrame")
        frame.pack(fill=tk.BOTH, expand=True)
        cols = ("ข้อ", "ลำดับ", "Loop", "ตัวแปร", "_oth/S_", "ช่วงตัวแปร")
        report = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse")
        widths = (110, 90, 50, 60, 60, 330)
        for col, w in zip(cols, widths):
            report.heading(col, text=col, anchor='w' if col in ("ข้อ", "ช่วงตัวแปร") else 'center')
            report.column(col, width=w, anchor='w' if col in ("ข้อ", "ช่วงตัวแปร") else tk.CENTER,
                          stretch=(col == "ช่วงตัวแปร"))
        report.tag_configure('sortA', background='#FFF4C2'); report.tag_configure('sortB', background='#DDF4DD')
        for k, item in enumerate(changed):
            report.insert("", tk.END, iid=k, tags=('sortA' if k % 2 == 0 else 'sortB',), values=(
                item['question'], f"{item['start'] + 1}–{item['end'] + 1}", item['n_loops'],
                item['n_members'], item['n_tail'] or "-", f"{item['first']}  …  {item['last']}"))
        sb = ttk.Scrollbar(frame, orient="vertical", command=report.yview, style="White.Vertical.TScrollbar")
        report.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y); report.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def jump(event=None):
            sel = report.selection()
            if not sel:
                return
            item = changed[int(sel[0])]
            rows = [str(i) for i in range(item['start'], item['end'] + 1)]
            self.tree.selection_set(rows)
            self.tree.see(rows[-1])
            self.tree.see(rows[0])
            self.tree.focus(rows[0])

        report.bind("<<TreeviewSelect>>", jump)

        btns = ttk.Frame(win, padding=10, style="White.TFrame")
        btns.pack(fill=tk.X)
        def clear():
            self.clear_sort_highlight()
            self.populate_treeview()
        ttk.Button(btns, text="ล้างไฮไลท์", command=clear, style='Secondary.TButton', cursor='hand2').pack(side=tk.LEFT)
        ttk.Button(btns, text="ปิด", command=win.destroy, style='Secondary.TButton', cursor='hand2').pack(side=tk.RIGHT)
        win.bind("<Escape>", lambda e: win.destroy())
        center_window(win, self.root, 760, 420)
        win.deiconify()

    def populate_treeview(self):
        selection = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for i, var_info in enumerate(self.variables_data):
            tag = self.sort_highlight.get(var_info['name']) or ('oddrow' if (i + 1) % 2 != 0 else 'evenrow')
            values_str = str(var_info['values']) if var_info['values'] else "None"
            if len(values_str) > 100: values_str = values_str[:100] + "..."
            self.tree.insert("", tk.END, iid=i, values=(i + 1, var_info['name'], var_info['display_type'], var_info['label'], values_str), tags=(tag,))
        if selection:
            try: self.tree.selection_set(selection)
            except tk.TclError: pass
        self.on_selection_change()

    def show_value_labels(self, event):
        selected_item = self.tree.focus()
        if not selected_item: return
        index = int(selected_item)
        var_info = self.variables_data[index]
        
        popup = tk.Toplevel(self.root); popup.title(f"Value Labels for: {var_info['name']}")
        popup.withdraw(); popup.transient(self.root)
        popup.configure(background='white')
        text_frame = ttk.Frame(popup, padding="10", style="White.TFrame")
        text_frame.pack(expand=True, fill=tk.BOTH)
        text_widget = tk.Text(text_frame, wrap=tk.WORD, font=("Segoe UI", 10), background='white', borderwidth=0, relief='flat')
        text_widget.pack(expand=True, fill=tk.BOTH, side=tk.LEFT)
        text_scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=text_widget.yview, style="White.Vertical.TScrollbar")
        text_scrollbar.pack(fill=tk.Y, side=tk.RIGHT); text_widget.config(yscrollcommand=text_scrollbar.set)
        formatted_text = f"Variable: {var_info['name']}\n" + "=" * 30 + "\n\n"
        if not var_info['values']: formatted_text += "No defined value labels."
        else:
            for key, value in var_info['values'].items(): formatted_text += f"{float(key):g} : {value}\n"
        text_widget.insert(tk.END, formatted_text); text_widget.config(state=tk.DISABLED)
        button_frame = ttk.Frame(popup, padding=(0, 0, 0, 10), style="White.TFrame")
        button_frame.pack(fill=tk.X); close_button = ttk.Button(button_frame, text="Close", command=popup.destroy, style='Secondary.TButton', cursor='hand2'); close_button.pack()
        center_window(popup, self.root, 400, 300); popup.deiconify(); popup.grab_set()
        self.root.wait_window(popup)

    def delete_selected(self, event=None):
        selected_items = self.tree.selection()
        if not selected_items: popup_warning("คำเตือน", "กรุณาเลือกแถวที่ต้องการลบก่อน"); return
        indices_to_delete = sorted([int(item) for item in selected_items], reverse=True)
        for index in indices_to_delete: del self.variables_data[index]
        self.populate_treeview(); self.tree.selection_set()
        popup_info("สำเร็จ", f"ลบตัวแปรจำนวน {len(selected_items)} รายการแล้ว")

    def move_up(self):
        selected_items = self.tree.selection();
        if not selected_items: return
        indices = sorted([int(item) for item in selected_items])
        if indices[0] == 0: return
        for i in indices: self.variables_data.insert(i - 1, self.variables_data.pop(i))
        self.populate_treeview()
        new_selection_ids = [str(i - 1) for i in indices]
        self.tree.selection_set(new_selection_ids); self.tree.focus(new_selection_ids[0]); self.tree.see(new_selection_ids[0])

    def move_down(self):
        selected_items = self.tree.selection();
        if not selected_items: return
        indices = sorted([int(item) for item in selected_items], reverse=True)
        if indices[0] == len(self.variables_data) - 1: return
        for i in indices: self.variables_data.insert(i + 1, self.variables_data.pop(i))
        self.populate_treeview()
        new_selection_ids = [str(i + 1) for i in sorted([int(item) for item in selected_items])]
        self.tree.selection_set(new_selection_ids); self.tree.focus(new_selection_ids[0]); self.tree.see(new_selection_ids[0])

    def on_selection_change(self, event=None):
        if self.tree.selection(): self.move_up_button['state'] = tk.NORMAL; self.move_down_button['state'] = tk.NORMAL
        else: self.move_up_button['state'] = tk.DISABLED; self.move_down_button['state'] = tk.DISABLED

    def save_syntax_file(self):
        if not self.original_filepath: popup_error("ข้อผิดพลาด", "ยังไม่มีข้อมูลให้บันทึก"); return
        base_name = os.path.basename(self.original_filepath)
        default_syntax_name = os.path.splitext(base_name)[0] + "_Final.sps"
        syntax_path = filedialog.asksaveasfilename(title="บันทึกไฟล์ Syntax เป็น", initialfile=default_syntax_name, defaultextension=".sps", filetypes=(("SPSS Syntax File", "*.sps"), ("All files", "*.*")))
        if not syntax_path: return
        try:
            original_file_path_spss = self.original_filepath.replace('\\', '/')
            dir_name = os.path.dirname(original_file_path_spss); file_name, file_ext = os.path.splitext(os.path.basename(original_file_path_spss))
            final_sav_path_spss = f"{dir_name}/{file_name}_Final{file_ext}"
            keep_vars = "\n".join([var['name'] for var in self.variables_data])
            syntax_content = f"""* Generated by SpssVariableEditor.
GET FILE='{original_file_path_spss}'.
ADD FILES /FILE=* /KEEP={keep_vars}.
EXECUTE.
SAVE OUTFILE='{final_sav_path_spss}'
/COMPRESSED.
EXECUTE.
""".strip()
            with open(syntax_path, 'w', encoding='utf-8') as f: f.write(syntax_content)
            popup_info("สำเร็จ", f"บันทึกไฟล์ Syntax ที่:\n{syntax_path}\nเรียบร้อยแล้ว\n\nคำสั่งใน Syntax จะทำการเรียงลำดับและลบตัวแปรตามที่แสดงในโปรแกรม")
        except Exception as e: popup_error("เกิดข้อผิดพลาด", f"ไม่สามารถสร้างไฟล์ Syntax ได้:\n{e}")

# (ส่วนที่เหลือของโค้ดเหมือนเดิม)
def run_this_app(working_dir=None):
    print(f"--- SPssVariableEditor: Starting app ---")
    try:
        root = tk.Tk()
        app = SpssVariableEditor(root)
        root.mainloop()
        print(f"--- SPssVariableEditor: mainloop finished. ---")
    except Exception as e:
        print(f"SPssVariableEditor_ERROR: An error occurred during execution: {e}")
        import sys
        if 'root' not in locals() or not root.winfo_exists():
            root_temp = tk.Tk()
            root_temp.withdraw()
            messagebox.showerror("Application Error", f"An unexpected error occurred:\n{e}", parent=root_temp)
            root_temp.destroy()
        else:
            messagebox.showerror("Application Error", f"An unexpected error occurred:\n{e}", parent=root)
        sys.exit(f"Error running app: {e}")

if __name__ == "__main__":
    print("--- Running SpssVariableEditor.py directly for testing ---")
    run_this_app()
    print("--- Finished direct execution of SpssVariableEditor.py ---")