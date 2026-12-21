# -*- coding: utf-8 -*-
"""
Учёт — две ведомости (KIT + Связь).
Все 15 UI-улучшений + адаптивное окно.
"""
import sys
import os


def _find_libs():
    """Ищем папку libs/ рядом со скриптом или внутри PyInstaller-сборки."""
    candidates = []
    if '__file__' in globals():
        candidates.append(
            os.path.join(os.path.dirname(os.path.abspath(__file__)), 'libs'))
    if hasattr(sys, 'frozen') and hasattr(sys, '_MEIPASS'):
        candidates.append(os.path.join(sys._MEIPASS, 'libs'))
    candidates.append(os.path.join(os.getcwd(), 'libs'))
    for c in candidates:
        if os.path.isdir(c):
            return c
    return None


_LIBS = _find_libs()
if _LIBS and _LIBS not in sys.path:
    sys.path.insert(0, _LIBS)
# ------------------------------------------------------

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import tkinter.font as tkfont
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import json
import shutil
from datetime import datetime

# ================= ОПЦИОНАЛЬНЫЕ ЗАВИСИМОСТИ =================
try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

try:
    import matplotlib
    matplotlib.use('TkAgg')
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MPL = True
except ImportError:
    HAS_MPL = False

try:
    import ttkbootstrap as tb
    HAS_TTB = True
except ImportError:
    HAS_TTB = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False


# ================= СХЕМЫ =================
SCHEMAS = {
    'kit': {
        'name': 'KIT',
        'title': 'Ведомость KIT',
        'default_file': 'assets.xlsx',
        'columns': [
            ('num', '№', 55, 'center', None),
            ('kit', 'KIT №', 130, 'center', None),
            ('activation_date', 'Дата активации', 120, 'center', None),
            ('v', 'V', 60, 'center', None),
            ('tariff', 'Тариф', 140, 'w', 'tariffs'),
            ('location', 'Месторасположение', 180, 'w', 'locations'),
            ('status', 'Статус', 120, 'center', 'statuses'),
            ('responsible', 'Ответственный', 180, 'w', 'responsible'),
            ('note', 'Примечание', 220, 'w', None),
        ],
        'required': ['kit', 'location', 'status', 'responsible'],
        'dictionaries': {
            'tariffs': [],
            'locations': [],
            'statuses': ['Активен', 'Заблокирован', 'Расторгнут'],
            'responsible': [],
        },
        'filters': [
            ('tariff', 'Тариф'),
            ('location', 'Место'),
            ('status', 'Статус'),
            ('responsible', 'Ответств.'),
        ],
        'kpi': [
            ('Всего', lambda d: len(d)),
            ('Активен', lambda d: sum(1 for a in d if a.get('status') == 'Активен')),
            ('Заблокирован', lambda d: sum(1 for a in d if a.get('status') == 'Заблокирован')),
            ('Расторгнут', lambda d: sum(1 for a in d if a.get('status') == 'Расторгнут')),
        ],
    },
    'comms': {
        'name': 'Связь',
        'title': 'Ведомость связи',
        'default_file': 'comms_assets.xlsx',
        'columns': [
            ('num', '№', 55, 'center', None),
            ('rybka', 'рыбка', 120, 'w', 'rybki'),
            ('cherepakha', 'черепаха', 120, 'w', 'cherepakhi'),
            ('mac', 'MAC', 140, 'center', None),
            ('imei', 'IMEI', 150, 'center', None),
            ('rank', 'в/зв', 120, 'w', 'ranks'),
            ('fio', 'ФИО', 200, 'w', None),
            ('callsign', 'Позывной', 120, 'center', 'callsigns'),
            ('position', 'Должность', 180, 'w', 'positions'),
            ('note', 'примечание', 220, 'w', None),
        ],
        'required': ['fio'],
        'dictionaries': {
            'rybki': [],
            'cherepakhi': [],
            'ranks': [],
            'callsigns': [],
            'positions': [],
        },
        'filters': [
            ('rank', 'в/зв'),
            ('position', 'Должн.'),
            ('callsign', 'Позывн.'),
            ('rybka', 'Рыбка'),
        ],
        'kpi': [
            ('Всего', lambda d: len(d)),
            ('в/зв', lambda d: len({a.get('rank') for a in d if a.get('rank')})),
            ('Позывных', lambda d: len({a.get('callsign') for a in d if a.get('callsign')})),
            ('Должностей', lambda d: len({a.get('position') for a in d if a.get('position')})),
        ],
    },
}


# ================= ROOT =================
def create_root():
    if HAS_DND:
        try:
            return TkinterDnD.Tk()
        except Exception:
            pass
    return tk.Tk()


# ================= ТОСТЫ =================
class ToastManager:
    def __init__(self, root):
        self.root = root
        self.toasts = []

    def show(self, message, kind='info', duration=2500):
        color = {
            'info': '#2196F3', 'success': '#4CAF50',
            'warning': '#FF9800', 'error': '#F44336',
        }.get(kind, '#2196F3')
        try:
            toast = tk.Toplevel(self.root)
            toast.overrideredirect(True)
            toast.attributes('-topmost', True)
            frame = tk.Frame(toast, bg=color, padx=16, pady=10)
            frame.pack()
            tk.Label(frame, text=message, bg=color, fg='white',
                     font=('Segoe UI', 10)).pack()
            toast.update_idletasks()
            w = max(toast.winfo_reqwidth(), 220)
            h = toast.winfo_reqheight()
            x = self.root.winfo_rootx() + self.root.winfo_width() - w - 20
            y = self.root.winfo_rooty() + self.root.winfo_height() - h - 20
            y -= len(self.toasts) * (h + 10)
            toast.geometry(f"{w}x{h}+{x}+{y}")
            self.toasts.append(toast)

            def close():
                try:
                    if toast in self.toasts:
                        self.toasts.remove(toast)
                    toast.destroy()
                except Exception:
                    pass

            toast.after(duration, close)
            toast.bind('<Button-1>', lambda e: close())
        except Exception:
            pass


# ================= ПУСТОЕ СОСТОЯНИЕ =================
class EmptyState:
    def __init__(self, parent):
        self.parent = parent
        self.frame = None
        self.dark_mode = False

    def show(self, text=None):
        if self.frame:
            self.frame.destroy()
        bg = '#3c3c3c' if self.dark_mode else 'white'
        fg = '#888' if not self.dark_mode else '#aaa'
        text = text or ("Пока пусто\n\n"
                        "Нажмите «+» чтобы добавить запись\n"
                        "или «Открыть» чтобы загрузить файл")
        self.frame = tk.Frame(self.parent, bg=bg)
        tk.Label(self.frame, text=text, font=('Segoe UI', 12),
                 bg=bg, fg=fg, justify=tk.CENTER).pack(padx=20, pady=20)
        self.frame.place(relx=0.5, rely=0.5, anchor='center')

    def hide(self):
        if self.frame:
            self.frame.destroy()
            self.frame = None


# ================= ЧИПЫ ФИЛЬТРОВ =================
class FilterChips(tk.Frame):
    def __init__(self, parent, filter_defs, get_values_fn, on_change, dark_mode=False):
        super().__init__(parent)
        self.filter_defs = filter_defs
        self.get_values_fn = get_values_fn
        self.on_change = on_change
        self.active = {}
        self.dark_mode = dark_mode
        self._render()

    def _render(self):
        for w in self.winfo_children():
            w.destroy()
        bg = '#2b2b2b' if self.dark_mode else 'white'
        fg = '#e0e0e0' if self.dark_mode else '#333'
        chip_bg = '#1e3a5f' if self.dark_mode else '#E3F2FD'
        chip_fg = '#ffffff' if self.dark_mode else '#0d47a1'
        self.configure(bg=bg)

        labels = dict(self.filter_defs)
        for field, value in self.active.items():
            chip = tk.Frame(self, bg=chip_bg, relief=tk.FLAT, bd=1)
            chip.pack(side=tk.LEFT, padx=2, pady=2)
            tk.Label(chip, text=f"{labels.get(field, field)}: {value}",
                     bg=chip_bg, fg=chip_fg, font=('Segoe UI', 9)
                     ).pack(side=tk.LEFT, padx=(6, 2), pady=2)
            x = tk.Label(chip, text="×", bg=chip_bg, fg=chip_fg,
                         font=('Segoe UI', 11, 'bold'), cursor='hand2')
            x.pack(side=tk.LEFT, padx=(0, 4))
            x.bind('<Button-1>', lambda e, f=field: self._remove(f))

        add = tk.Button(self, text="+ Фильтр", bg=bg, fg=fg,
                        relief=tk.FLAT, cursor='hand2',
                        font=('Segoe UI', 9),
                        activebackground=chip_bg, command=self._open_add)
        add.pack(side=tk.LEFT, padx=4, pady=2)

    def _open_add(self):
        menu = tk.Menu(self, tearoff=0)
        any_added = False
        for field, label in self.filter_defs:
            if field in self.active:
                continue
            values = self.get_values_fn(field)
            if not values:
                menu.add_command(label=f"{label} (нет данных)",
                                 state=tk.DISABLED)
                any_added = True
                continue
            submenu = tk.Menu(menu, tearoff=0)
            for v in values:
                submenu.add_command(
                    label=v,
                    command=lambda f=field, val=v: self._add(f, val))
            menu.add_cascade(label=label, menu=submenu)
            any_added = True
        if not any_added:
            menu.add_command(label="Нет доступных фильтров",
                             state=tk.DISABLED)
        try:
            menu.tk_popup(self.winfo_pointerx(), self.winfo_pointery())
        finally:
            menu.grab_release()

    def _add(self, field, value):
        self.active[field] = value
        self._render()
        self.on_change()

    def _remove(self, field):
        self.active.pop(field, None)
        self._render()
        self.on_change()

    def clear(self):
        self.active.clear()
        self._render()
        self.on_change()

    def get(self):
        return dict(self.active)


# ================= KPI КАРТОЧКИ =================
class KPICards(tk.Frame):
    COLORS = ['#2196F3', '#4CAF50', '#FF9800', '#F44336', '#9C27B0']

    def __init__(self, parent, kpi_specs):
        super().__init__(parent)
        self.kpi_specs = kpi_specs
        self.value_labels = {}
        self._build()

    def _build(self):
        for w in self.winfo_children():
            w.destroy()
        self.value_labels.clear()
        for i, spec in enumerate(self.kpi_specs):
            label = spec[0]
            color = self.COLORS[i % len(self.COLORS)]
            card = tk.Frame(self, bg=color)
            card.pack(side=tk.LEFT, padx=4, pady=4, expand=True, fill=tk.X)
            tk.Label(card, text=label, bg=color, fg='white',
                     font=('Segoe UI', 9)).pack(pady=(6, 0), padx=12)
            val = tk.Label(card, text='0', bg=color, fg='white',
                           font=('Segoe UI', 18, 'bold'))
            val.pack(pady=(0, 6), padx=12)
            self.value_labels[label] = val

    def update_values(self, data):
        for spec in self.kpi_specs:
            label, func = spec[0], spec[1]
            try:
                value = func(data)
            except Exception:
                value = '?'
            if label in self.value_labels:
                self.value_labels[label].config(text=str(value))


# ================= БОКОВАЯ ПАНЕЛЬ РЕДАКТОРА =================
class SideEditor(tk.Frame):
    def __init__(self, parent, schema, dictionaries, item, is_new,
                 on_save, on_cancel, dark_mode=False):
        self.dark_mode = dark_mode
        bg = '#2b2b2b' if dark_mode else '#f9f9f9'
        fg = '#e0e0e0' if dark_mode else '#000'
        super().__init__(parent, bg=bg, relief=tk.SOLID, bd=1)
        self.schema = schema
        self.dictionaries = dictionaries
        self.item = item or {}
        self.is_new = is_new
        self.on_save = on_save
        self.on_cancel = on_cancel
        self.entries = {}
        self.bg = bg
        self.fg = fg
        self._build()

    def _build(self):
        title = 'Новая запись' if self.is_new else 'Редактирование'
        tk.Label(self, text=title, font=('Segoe UI', 12, 'bold'),
                 bg=self.bg, fg=self.fg).pack(pady=(10, 6), padx=12, anchor='w')
        tk.Frame(self, bg='#555' if self.dark_mode else '#ddd', height=1
                 ).pack(fill=tk.X)

        form = tk.Frame(self, bg=self.bg)
        form.pack(fill=tk.BOTH, expand=True, padx=12, pady=8)

        required = set(self.schema['required'])
        fields = [c for c in self.schema['columns'] if c[0] != 'num']

        for i, (key, header, _, _, dict_key) in enumerate(fields):
            req = key in required
            tk.Label(form, text=header + (' *' if req else ''),
                     bg=self.bg, fg=self.fg, font=('Segoe UI', 9),
                     anchor='w').grid(row=i * 2, column=0, sticky='ew',
                                      pady=(6, 0))
            val = self.item.get(key)
            default = '' if val is None else str(val)
            var = tk.StringVar(value=default)
            if dict_key and self.dictionaries.get(dict_key):
                w = ttk.Combobox(form, textvariable=var,
                                 values=self.dictionaries[dict_key],
                                 font=('Segoe UI', 10))
            else:
                w = tk.Entry(form, textvariable=var, font=('Segoe UI', 10),
                             bg='#1e1e1e' if self.dark_mode else 'white',
                             fg=self.fg, insertbackground=self.fg)
            w.grid(row=i * 2 + 1, column=0, sticky='ew', pady=(0, 4))
            self.entries[key] = var
        form.grid_columnconfigure(0, weight=1)

        btns = tk.Frame(self, bg=self.bg)
        btns.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(btns, text='Сохранить (Enter)',
                   command=self._save).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text='Отмена (Esc)',
                   command=self.on_cancel).pack(side=tk.LEFT, padx=2)

        self.bind('<Return>', lambda e: self._save())
        self.bind('<Escape>', lambda e: self.on_cancel())
        self.after(50, self._focus_first)

    def _focus_first(self):
        def walk(w):
            for child in w.winfo_children():
                if isinstance(child, (tk.Entry, ttk.Combobox)):
                    child.focus_set()
                    return True
                if walk(child):
                    return True
            return False
        walk(self)

    def _save(self):
        for key in self.schema['required']:
            if not self.entries[key].get().strip():
                messagebox.showwarning(
                    "Внимание",
                    "Заполните обязательные поля (*)", parent=self)
                return
        result = {'num': 0}
        for key, _, _, _, _ in self.schema['columns']:
            if key == 'num':
                continue
            result[key] = self.entries[key].get().strip()
        self.on_save(result)


# ================= МАСТЕР ИМПОРТА =================
class ImportWizard(tk.Toplevel):
    def __init__(self, parent, file_headers, schema, preview_rows):
        super().__init__(parent)
        self.title('Импорт: соответствие столбцов')
        self.geometry('780x580')
        self.grab_set()
        self.file_headers = file_headers
        self.schema = schema
        self.result = None
        self.vars = {}
        self._build(preview_rows)

    def _build(self, preview_rows):
        tk.Label(self,
            text='Заголовки файла отличаются от ожидаемых.\n'
                 'Укажите, какой столбец файла соответствует каждому полю.',
            font=('Segoe UI', 10), justify=tk.LEFT
            ).pack(pady=8, padx=12, anchor='w')

        if preview_rows:
            prev = tk.Frame(self, relief=tk.SOLID, bd=1)
            prev.pack(fill=tk.X, padx=12, pady=(0, 6))
            txt = 'Первые строки файла:\n'
            for i, row in enumerate(preview_rows[:2]):
                cells = [str(x)[:18] if x is not None else '' for x in row[:10]]
                txt += f"  Строка {i+1}: " + ' | '.join(cells) + "\n"
            tk.Label(prev, text=txt, font=('Consolas', 8),
                     justify=tk.LEFT).pack(padx=6, pady=4, anchor='w')

        canvas = tk.Canvas(self, highlightthickness=0)
        canvas.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
        vsb = ttk.Scrollbar(self, orient='vertical', command=canvas.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.configure(yscrollcommand=vsb.set)
        inner = tk.Frame(canvas)
        canvas.create_window((0, 0), window=inner, anchor='nw')

        for i, (key, header, _, _, _) in enumerate(self.schema['columns']):
            tk.Label(inner, text=header, font=('Segoe UI', 10, 'bold')
                     ).grid(row=i, column=0, sticky='w', padx=8, pady=4)
            var = tk.StringVar(value='')
            for fh in self.file_headers:
                if fh.lower() == header.lower():
                    var.set(fh)
                    break
            self.vars[key] = var
            ttk.Combobox(inner, textvariable=var, width=44,
                         values=['(не использовать)'] + self.file_headers,
                         state='readonly').grid(
                row=i, column=1, sticky='w', padx=8, pady=4)
        inner.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox('all'))

        btns = tk.Frame(self)
        btns.pack(pady=10)
        ttk.Button(btns, text='Импортировать',
                   command=self._ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text='Отмена',
                   command=self._cancel).pack(side=tk.LEFT, padx=4)

    def _ok(self):
        mapping = {}
        for key, var in self.vars.items():
            v = var.get()
            mapping[key] = None if v == '(не использовать)' else v
        self.result = mapping
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


# ================= ВКЛАДКА =================
class TabView(tk.Frame):
    def __init__(self, parent, app, schema_key):
        super().__init__(parent)
        self.app = app
        self.schema_key = schema_key
        self.schema = SCHEMAS[schema_key]

        self.assets = []
        self.current_file = None
        self.sort_field = None
        self.sort_reverse = False
        self.dictionaries = {}
        self.tree_items = {}
        self.hidden_cols = set()
        self.editor = None
        self.editing_asset = None
        self._editing_new = False
        self._placeholder = 'Поиск по всем полям…'
        self._placeholder_active = True
        self.search_var = tk.StringVar(value=self._placeholder)

        self._field_dict_map = {c[0]: c[4] for c in self.schema['columns']
                                if c[4]}

        self._load_dictionaries()
        self._build_ui()
        self._apply_hidden_cols()
        self._apply_saved_column_widths()
        self._setup_dnd()
        self._load_initial()

    # ---------- справочники ----------
    def _dict_path(self):
        return os.path.join(self.app.app_dir, f'dict_{self.schema_key}.json')

    def _load_dictionaries(self):
        defaults = {k: list(v) for k, v in self.schema['dictionaries'].items()}
        try:
            with open(self._dict_path(), 'r', encoding='utf-8') as f:
                d = json.load(f)
            for k, v in defaults.items():
                d.setdefault(k, v)
            self.dictionaries = d
        except Exception:
            self.dictionaries = defaults
            self._save_dictionaries()

    def _save_dictionaries(self):
        try:
            with open(self._dict_path(), 'w', encoding='utf-8') as f:
                json.dump(self.dictionaries, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _update_dict_from_assets(self):
        for a in self.assets:
            for field, dict_key in self._field_dict_map.items():
                val = str(a.get(field, '')).strip()
                if val and val not in self.dictionaries[dict_key]:
                    self.dictionaries[dict_key].append(val)
        self._save_dictionaries()

    # ---------- UI ----------
    def _build_ui(self):
        bg = '#f0f0f0'

        top = tk.Frame(self, bg=bg)
        top.pack(fill=tk.X, padx=10, pady=(6, 2))
        tk.Label(top, text=self.schema['title'],
                 font=('Segoe UI', 13, 'bold'),
                 bg=bg).pack(side=tk.LEFT)
        btns = tk.Frame(top, bg=bg)
        btns.pack(side=tk.RIGHT)
        for text, cmd, color in [
            ("📂 Открыть", self.open_file, '#607D8B'),
            ("💾 Сохранить", self.save_file, '#009688'),
            ("＋", self.add_asset, '#4CAF50'),
            ("✏", self.edit_asset, '#FF9800'),
            ("✕", self.delete_asset, '#F44336'),
            ("Массово", self.mass_edit, '#795548'),
        ]:
            tk.Button(btns, text=text, command=cmd, bg=color, fg='white',
                      relief=tk.FLAT, padx=10, pady=5,
                      cursor='hand2').pack(side=tk.LEFT, padx=2)

        self.kpi_cards = KPICards(self, self.schema['kpi'])
        self.kpi_cards.pack(fill=tk.X, padx=10, pady=(2, 4))

        flt = tk.Frame(self, bg='white', relief=tk.RAISED, bd=1)
        flt.pack(fill=tk.X, padx=10, pady=4)
        inner = tk.Frame(flt, bg='white')
        inner.pack(fill=tk.X, padx=8, pady=6)

        tk.Label(inner, text="🔍", bg='white').pack(side=tk.LEFT)
        e = tk.Entry(inner, textvariable=self.search_var, width=24,
                     font=('Segoe UI', 10), fg='gray')
        e.pack(side=tk.LEFT, padx=4)
        e.bind('<FocusIn>', self._on_search_focus_in)
        e.bind('<FocusOut>', self._on_search_focus_out)
        e.bind('<KeyRelease>', self._on_search_key)
        self.search_entry = e

        self.filter_chips = FilterChips(
            inner, self.schema['filters'],
            get_values_fn=lambda f: sorted(
                {str(a.get(f, '')) for a in self.assets if a.get(f)}),
            on_change=self.refresh,
            dark_mode=False)
        self.filter_chips.pack(side=tk.LEFT, padx=6)

        self.table_frame = tk.Frame(self, bg='white', relief=tk.SOLID, bd=1)
        self.table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        cols = [c[0] for c in self.schema['columns']]
        self.tree = ttk.Treeview(self.table_frame, columns=cols,
                                 show='headings', selectmode='extended')
        for key, header, width, anchor, _ in self.schema['columns']:
            self.tree.heading(key, text=header,
                              command=lambda cc=key: self.sort_by(cc))
            self.tree.column(key, width=width, anchor=anchor,
                             stretch=(key in ('note', 'fio')))

        self.tree.tag_configure('odd', background='#f5f5f5')
        self.tree.tag_configure('even', background='white')

        vs = ttk.Scrollbar(self.table_frame, orient='vertical',
                           command=self.tree.yview)
        hs = ttk.Scrollbar(self.table_frame, orient='horizontal',
                           command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vs.grid(row=0, column=1, sticky='ns')
        hs.grid(row=1, column=0, sticky='ew')
        self.table_frame.grid_rowconfigure(0, weight=1)
        self.table_frame.grid_columnconfigure(0, weight=1)

        self.tree.bind('<Double-Button-1>', self.on_double_click)
        self.tree.bind('<Button-3>', self.on_tree_right_click)

        self.empty_state = EmptyState(self.table_frame)

        bottom = tk.Frame(self, bg=bg)
        bottom.pack(fill=tk.X, padx=10, pady=(0, 6))
        self.file_label = tk.Label(bottom, text='', font=('Segoe UI', 9),
                                    bg=bg, fg='#555', anchor='w')
        self.file_label.pack(side=tk.LEFT)
        self.totals_label = tk.Label(bottom, text='',
                                      font=('Segoe UI', 9, 'bold'),
                                      bg=bg, fg='#1a237e')
        self.totals_label.pack(side=tk.RIGHT, padx=10)
        self.progress = ttk.Progressbar(bottom, mode='determinate',
                                        length=180)

    # ---------- DND ----------
    def _setup_dnd(self):
        if not HAS_DND:
            return
        try:
            self.tree.drop_target_register(DND_FILES)
            self.tree.dnd_bind('<<Drop>>', self._on_drop)
        except Exception:
            pass

    def _on_drop(self, event):
        try:
            paths = self.app.root.tk.splitlist(event.data)
            for p in paths:
                if p.lower().endswith(('.xlsx', '.xls')):
                    self.load_file(p)
                    break
        except Exception:
            pass

    # ---------- поиск ----------
    def _on_search_focus_in(self, e):
        if self._placeholder_active:
            self.search_var.set('')
            self.search_entry.config(fg='black')
            self._placeholder_active = False

    def _on_search_focus_out(self, e):
        if not self.search_var.get().strip():
            self.search_var.set(self._placeholder)
            self.search_entry.config(fg='gray')
            self._placeholder_active = True

    def _on_search_key(self, e):
        if self._placeholder_active:
            return
        self.refresh()

    def _get_search(self):
        if self._placeholder_active:
            return ''
        val = self.search_var.get().strip()
        if val == self._placeholder:
            return ''
        return val.lower()

    # ---------- файлы ----------
    def create_empty_file(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = self.schema['name']
        for col, (_, header, width, _, _) in enumerate(
                self.schema['columns'], 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='2196F3',
                                    end_color='2196F3', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.column_dimensions[get_column_letter(col)].width = width / 7.0
        wb.save(path)

    def _load_initial(self):
        saved = self.app.get_setting(f'last_file_{self.schema_key}')
        if saved and os.path.exists(saved):
            self.load_file(saved, silent=True)
            return
        default = os.path.join(self.app.app_dir, self.schema['default_file'])
        if not os.path.exists(default):
            self.create_empty_file(default)
        self.load_file(default, silent=True)

    def open_file(self):
        path = filedialog.askopenfilename(
            title=f"Открыть — {self.schema['name']}",
            initialdir=self.app.app_dir,
            filetypes=[("Excel", "*.xlsx *.xls"),
                       ("Современный Excel", "*.xlsx"),
                       ("Старый Excel", "*.xls"),
                       ("Все файлы", "*.*")])
        if not path:
            return
        self.load_file(path)

    def load_file(self, path, sheet_name=None, silent=False):
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == '.xls':
                self._load_xls(path, sheet_name, silent=silent)
            else:
                wb = openpyxl.load_workbook(path, data_only=True)
                if sheet_name is None and len(wb.sheetnames) > 1 and not silent:
                    sheet_name = self._ask_sheet(wb.sheetnames)
                    if sheet_name is None:
                        return
                ws = wb[sheet_name] if sheet_name else wb.active
                self._load_flat(ws, silent=silent)
            self.current_file = path
            self.app.set_setting(f'last_file_{self.schema_key}', path)
            self.app.save_settings()
            self.app.log_action('LOAD_FILE',
                                f"{self.schema_key}: {path}")
            self._update_dict_from_assets()
            self.refresh()
            self.app.toast(f"Загружено: {os.path.basename(path)}", 'success')
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка",
                                     f"Не удалось открыть: {e}")

    def _ask_sheet(self, names):
        if not names:
            return None
        if len(names) == 1:
            return names[0]
        dlg = tk.Toplevel(self.app.root)
        dlg.title("Выбор листа")
        dlg.geometry("340x180")
        dlg.grab_set()
        tk.Label(dlg, text="В файле несколько листов.\nВыберите нужный:",
                 font=('Segoe UI', 10)).pack(pady=10)
        var = tk.StringVar(value=names[0])
        ttk.Combobox(dlg, textvariable=var, values=names,
                     state='readonly', width=35).pack(pady=5)
        result = {'ok': False, 'value': None}

        def ok():
            result['ok'] = True
            result['value'] = var.get()
            dlg.destroy()

        ttk.Button(dlg, text="Открыть", command=ok).pack(pady=10)
        dlg.bind('<Return>', lambda e: ok())
        self.app.root.wait_window(dlg)
        return result['value'] if result['ok'] else None

    def _load_xls(self, path, sheet_name=None, silent=False):
        if not HAS_XLRD:
            if not silent:
                messagebox.showerror("Ошибка",
                    "Для .xls установите: pip install xlrd==2.0.1")
            return
        book = xlrd.open_workbook(path)
        names = book.sheet_names()
        if sheet_name is None:
            if len(names) > 1 and not silent:
                sheet_name = self._ask_sheet(names)
                if sheet_name is None:
                    return
            else:
                sheet_name = names[0]
        sheet = book.sheet_by_name(sheet_name)
        self.assets = []
        total = max(1, sheet.nrows - 1)
        for r in range(1, sheet.nrows):
            row = [sheet.cell_value(r, c) for c in range(sheet.ncols)]
            a = self._row_to_asset(row)
            if a:
                self.assets.append(a)
            if r % 50 == 0:
                self._progress(r, total)
                self.app.root.update_idletasks()
        self._hide_progress()
        self._auto_number()

    def _load_flat(self, ws, silent=False):
        self.assets = []
        total = max(1, (ws.max_row or 1) - 1)
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True),
                     None)
        file_headers = []
        if first:
            file_headers = [str(h).strip() if h is not None else ''
                            for h in first]
        expected_headers = [c[1] for c in self.schema['columns']]

        need_wizard = (file_headers != expected_headers
                       and not silent
                       and any(file_headers))

        if need_wizard:
            preview = []
            for row in ws.iter_rows(min_row=2, max_row=3, values_only=True):
                preview.append(list(row))
            self._show_progress(0, total)
            wiz = ImportWizard(self.app.root, file_headers,
                               self.schema, preview)
            self.app.root.wait_window(wiz)
            self._hide_progress()
            if wiz.result is None:
                return
            self._load_with_mapping(ws, wiz.result)
        else:
            self._show_progress(0, total)
            for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True),
                                    start=1):
                if not row:
                    continue
                a = self._row_to_asset(row)
                if a:
                    self.assets.append(a)
                if i % 100 == 0:
                    self._progress(i, total)
                    self.app.root.update_idletasks()
            self._hide_progress()

        self._auto_number()

    def _load_with_mapping(self, ws, mapping):
        header_to_idx = {}
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True),
                     None)
        if not first:
            return
        for i, h in enumerate(first):
            if h is not None:
                header_to_idx[str(h).strip()] = i

        total = max(1, (ws.max_row or 1) - 1)
        self._show_progress(0, total)
        for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True),
                                start=1):
            if not row:
                continue
            item = {'num': 0}
            for key, _, _, _, _ in self.schema['columns']:
                if key == 'num':
                    continue
                fh = mapping.get(key)
                if not fh:
                    item[key] = ''
                    continue
                idx = header_to_idx.get(fh)
                if idx is None or idx >= len(row):
                    item[key] = ''
                    continue
                v = row[idx]
                if v is None:
                    item[key] = ''
                elif hasattr(v, 'strftime'):
                    item[key] = v.strftime('%d.%m.%Y')
                else:
                    item[key] = str(v).strip()
            if any(str(item.get(c[0], '')) for c in self.schema['columns']
                   if c[0] != 'num'):
                try:
                    item['num'] = int(float(item.get('num') or 0))
                except (TypeError, ValueError):
                    item['num'] = 0
                self.assets.append(item)
            if i % 100 == 0:
                self._progress(i, total)
                self.app.root.update_idletasks()
        self._hide_progress()

    def _show_progress(self, value, maximum):
        self.progress['maximum'] = maximum
        self.progress['value'] = value
        if not self.progress.winfo_ismapped():
            self.progress.pack(side=tk.RIGHT, padx=10)
        self.app.root.update_idletasks()

    def _progress(self, value, maximum):
        self.progress['maximum'] = maximum
        self.progress['value'] = value

    def _hide_progress(self):
        self.progress.pack_forget()

    def _auto_number(self):
        max_num = max((a.get('num', 0) or 0 for a in self.assets), default=0)
        for a in self.assets:
            if not a.get('num'):
                max_num += 1
                a['num'] = max_num

    def _row_to_asset(self, row):
        def s(i):
            if i < len(row) and row[i] is not None:
                v = row[i]
                if hasattr(v, 'strftime'):
                    return v.strftime('%d.%m.%Y')
                return str(v).strip()
            return ''

        def n(i):
            if i < len(row) and row[i] not in (None, ''):
                try:
                    return int(float(row[i]))
                except (TypeError, ValueError):
                    pass
            return 0

        if not any(s(i) != '' for i in range(len(self.schema['columns']))):
            return None
        result = {}
        for idx, (key, _, _, _, _) in enumerate(self.schema['columns']):
            if key == 'num':
                result['num'] = n(idx)
            else:
                result[key] = s(idx)
        return result

    def save_file(self, silent=False):
        if not self.current_file:
            return self.save_file_as()
        if self.current_file.lower().endswith('.xls'):
            if not silent:
                messagebox.showwarning("Внимание",
                    "Формат .xls не поддерживает запись.\n"
                    "Нажмите «Сохранить как».")
            return
        try:
            self._create_backup()
            self._save_flat(self.current_file)
            self._save_column_widths()
            self._save_hidden_cols()
            self.app.log_action('SAVE',
                                f"{self.schema_key}: {self.current_file}")
            if not silent:
                self.app.toast("Сохранено ✓", 'success')
        except PermissionError:
            if not silent:
                messagebox.showwarning("Внимание",
                    "Файл занят (возможно, открыт в Excel).\n"
                    "Закройте Excel и повторите.")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка",
                                     f"Не удалось сохранить: {e}")

    def save_file_as(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialdir=self.app.app_dir,
            filetypes=[("Excel 2007+", "*.xlsx"), ("Все файлы", "*.*")])
        if not path:
            return
        self.current_file = path
        self.app.set_setting(f'last_file_{self.schema_key}', path)
        self.app.save_settings()
        self.save_file()

    def _save_flat(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = self.schema['name']
        for col, (_, header, width, _, _) in enumerate(
                self.schema['columns'], 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='2196F3',
                                    end_color='2196F3', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.column_dimensions[get_column_letter(col)].width = width / 7.0
        for r, a in enumerate(self.assets, 2):
            for idx, (key, _, _, _, _) in enumerate(
                    self.schema['columns'], 1):
                ws.cell(row=r, column=idx, value=a.get(key, ''))
        ws.freeze_panes = 'A2'
        wb.save(path)

    def _create_backup(self):
        if not self.current_file or not os.path.exists(self.current_file):
            return
        ts = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        base = os.path.splitext(os.path.basename(self.current_file))[0]
        name = f"{base}_{ts}.xlsx"
        try:
            shutil.copy2(self.current_file,
                         os.path.join(self.app.backup_dir, name))
            backups = sorted(f for f in os.listdir(self.app.backup_dir)
                             if f.endswith('.xlsx'))
            while len(backups) > 30:
                os.remove(os.path.join(self.app.backup_dir, backups.pop(0)))
        except Exception as e:
            print(f"Backup failed: {e}")

    def restore_backup(self):
        if not self.current_file:
            self.app.toast("Сначала откройте файл", 'warning')
            return
        base = os.path.splitext(os.path.basename(self.current_file))[0]
        prefix = base + '_'
        backups = sorted(
            (f for f in os.listdir(self.app.backup_dir)
             if f.endswith('.xlsx') and f.startswith(prefix)), reverse=True)
        if not backups:
            self.app.toast("Резервных копий нет", 'info')
            return
        dlg = tk.Toplevel(self.app.root)
        dlg.title(f"Восстановить — {self.schema['name']}")
        dlg.geometry("500x400")
        dlg.grab_set()
        tk.Label(dlg, text="Выберите копию:",
                 font=('Segoe UI', 11)).pack(pady=8)
        lb = tk.Listbox(dlg, width=70, height=15)
        lb.pack(padx=10, pady=5, fill=tk.BOTH, expand=True)
        for b in backups:
            lb.insert('end', b)

        def do_restore():
            sel = lb.curselection()
            if not sel:
                return
            src = os.path.join(self.app.backup_dir, lb.get(sel[0]))
            if messagebox.askyesno("Подтверждение",
                                   f"Восстановить из {lb.get(sel[0])}?"):
                shutil.copy2(src, self.current_file)
                self.load_file(self.current_file)
                dlg.destroy()
                self.app.toast("Восстановлено", 'success')

        ttk.Button(dlg, text="Восстановить",
                   command=do_restore).pack(pady=10)

    # ---------- ширины / скрытие столбцов ----------
    def _save_column_widths(self):
        widths = {}
        for c in self.schema['columns']:
            try:
                widths[c[0]] = int(self.tree.column(c[0], 'width'))
            except Exception:
                pass
        self.app.set_setting(f'col_widths_{self.schema_key}', widths)
        self.app.save_settings()

    def _apply_saved_column_widths(self):
        saved = self.app.get_setting(f'col_widths_{self.schema_key}', {})
        if not saved:
            return
        for key, w in saved.items():
            try:
                self.tree.column(key, width=int(w))
            except Exception:
                pass

    def _save_hidden_cols(self):
        self.app.set_setting(f'hidden_cols_{self.schema_key}',
                             sorted(self.hidden_cols))
        self.app.save_settings()

    def _apply_hidden_cols(self):
        saved = self.app.get_setting(f'hidden_cols_{self.schema_key}', [])
        self.hidden_cols = set(saved)
        self._apply_display_columns()

    def _apply_display_columns(self):
        visible = [c[0] for c in self.schema['columns']
                   if c[0] not in self.hidden_cols]
        try:
            self.tree.configure(displaycolumns=visible)
        except Exception:
            pass

    def _hide_column(self, col_key):
        self.hidden_cols.add(col_key)
        self._apply_display_columns()
        self._save_hidden_cols()

    def _show_all_columns(self):
        self.hidden_cols.clear()
        self._apply_display_columns()
        self._save_hidden_cols()

    def _autofit_column(self, col_key):
        try:
            font = tkfont.Font(family='Segoe UI', size=9)
            header = next((c[1] for c in self.schema['columns']
                           if c[0] == col_key), '')
            max_w = max(60, font.measure(header) + 30)
            for item in self.tree.get_children():
                val = str(self.tree.set(item, col_key))
                w = font.measure(val) + 20
                if w > max_w:
                    max_w = w
            self.tree.column(col_key, width=min(max_w, 500))
            self._save_column_widths()
        except Exception:
            pass

    # ---------- фильтры / сортировка ----------
    def reset_filters(self):
        self.search_var.set(self._placeholder)
        self.search_entry.config(fg='gray')
        self._placeholder_active = True
        self.filter_chips.clear()

    def focus_search(self):
        self.search_entry.focus_set()

    def filtered(self):
        search = self._get_search()
        checks = self.filter_chips.get()
        out = []
        for a in self.assets:
            ok = True
            for f, v in checks.items():
                if str(a.get(f, '')) != v:
                    ok = False
                    break
            if not ok:
                continue
            if search:
                hay = ' '.join(str(a.get(c[0], ''))
                               for c in self.schema['columns']).lower()
                if search not in hay:
                    continue
            out.append(a)
        if self.sort_field:
            out.sort(key=lambda x: self._sort_key(x, self.sort_field),
                     reverse=self.sort_reverse)
        return out

    def _sort_key(self, a, f):
        if f == 'num':
            try:
                return int(a.get('num') or 0)
            except (TypeError, ValueError):
                return 0
        return str(a.get(f, '')).lower()

    def sort_by(self, field):
        if self.sort_field == field:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_field = field
            self.sort_reverse = False
        self._update_headings()
        self.refresh()

    def _update_headings(self):
        for key, header, _, _, _ in self.schema['columns']:
            arrow = ''
            if self.sort_field == key:
                arrow = ' ▼' if self.sort_reverse else ' ▲'
            self.tree.heading(key, text=header + arrow)

    def refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        self.tree_items.clear()
        data = self.filtered()
        for idx, a in enumerate(data):
            tag = 'odd' if idx % 2 else 'even'
            iid = self.tree.insert(
                '', 'end',
                values=tuple(a.get(c[0], '') for c in self.schema['columns']),
                tags=(tag,))
            self.tree_items[iid] = a

        self.kpi_cards.update_values(data)
        self.totals_label.config(text=f"Записей: {len(data)}")
        self.file_label.config(text=self.current_file or '')

        if not data:
            self.empty_state.dark_mode = self.app.dark_mode
            self.empty_state.show()
        else:
            self.empty_state.hide()

    # ---------- CRUD ----------
    def on_double_click(self, event):
        iid = self.tree.identify_row(event.y)
        if iid in self.tree_items:
            self.edit_asset(self.tree_items[iid])

    def on_tree_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == 'heading':
            col = self.tree.identify_column(event.x)
            if col.startswith('#'):
                idx = int(col[1:]) - 1
                if 0 <= idx < len(self.schema['columns']):
                    self._show_heading_menu(
                        self.schema['columns'][idx][0],
                        event.x_root, event.y_root)
        elif region == 'cell':
            iid = self.tree.identify_row(event.y)
            if iid in self.tree_items:
                self.tree.selection_set(iid)
                self._show_row_menu(self.tree_items[iid],
                                    event.x_root, event.y_root)

    def _show_heading_menu(self, col_key, x, y):
        m = tk.Menu(self.app.root, tearoff=0)
        m.add_command(label="Автоширина",
                      command=lambda: self._autofit_column(col_key))
        m.add_command(label="Скрыть столбец",
                      command=lambda: self._hide_column(col_key))
        m.add_separator()
        m.add_command(label="Показать все столбцы",
                      command=self._show_all_columns)
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()

    def _show_row_menu(self, asset, x, y):
        m = tk.Menu(self.app.root, tearoff=0)
        m.add_command(label="Редактировать",
                      command=lambda: self.edit_asset(asset))
        m.add_command(label="Дублировать",
                      command=lambda: self.duplicate_asset(asset))
        m.add_separator()
        m.add_command(label="Удалить",
                      command=lambda: self.delete_asset(asset))
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()

    def add_asset(self):
        self._hide_editor()
        self._editing_new = True
        self.editing_asset = None
        self._show_editor({}, is_new=True)

    def _last_values(self):
        if not self.assets:
            return {}
        last = self.assets[-1]
        return {k: last.get(k, '') for k in self._field_dict_map}

    def duplicate_asset(self, asset):
        new = dict(asset)
        new['num'] = 0
        if 'kit' in new:
            new['kit'] = ''
        if 'note' in new:
            new['note'] = (str(new['note']) + ' (копия)').strip()
        self._hide_editor()
        self._editing_new = True
        self.editing_asset = None
        self._show_editor(new, is_new=True)

    def edit_asset(self, asset=None):
        if asset is None:
            iid = self.tree.focus()
            asset = self.tree_items.get(iid)
        if not asset:
            self.app.toast("Выберите запись", 'warning')
            return
        self._hide_editor()
        self._editing_new = False
        self.editing_asset = asset
        self._show_editor(asset, is_new=False)

    def _show_editor(self, item, is_new):
        self.editor = SideEditor(
            self, self.schema, self.dictionaries, item, is_new,
            on_save=self._save_from_editor,
            on_cancel=self._hide_editor,
            dark_mode=self.app.dark_mode)
        self.editor.pack(side=tk.RIGHT, fill=tk.Y, padx=(6, 0), pady=4)
        self.editor.configure(width=360)
        self.editor.pack_propagate(False)

    def _hide_editor(self):
        if self.editor:
            try:
                self.editor.destroy()
            except Exception:
                pass
            self.editor = None
        self.editing_asset = None
        self._editing_new = False

    def _save_from_editor(self, data):
        if self._editing_new:
            data['num'] = max(
                [a.get('num', 0) or 0 for a in self.assets] + [0]) + 1
            self.assets.append(data)
            self.app.log_action('ADD', self.schema_key)
            self.app.toast("Добавлено", 'success')
        else:
            if self.editing_asset in self.assets:
                idx = self.assets.index(self.editing_asset)
                data['num'] = self.editing_asset.get('num', 0)
                self.assets[idx] = data
                self.app.log_action('EDIT', self.schema_key)
                self.app.toast("Изменено", 'success')
        self._hide_editor()
        self.save_file(silent=True)
        self.refresh()

    def delete_asset(self, asset=None):
        if asset is None:
            iid = self.tree.focus()
            asset = self.tree_items.get(iid)
        if not asset:
            self.app.toast("Выберите запись", 'warning')
            return
        label = asset.get('kit') or asset.get('fio') or asset.get('num')
        if messagebox.askyesno("Подтверждение",
                               f"Удалить запись «{label}»?"):
            self.assets.remove(asset)
            self.save_file(silent=True)
            self.app.log_action('DELETE', self.schema_key)
            self.app.toast("Удалено", 'success')
            self.refresh()

    def mass_edit(self):
        selected = [self.tree_items[i] for i in self.tree.selection()
                    if i in self.tree_items]
        if not selected:
            self.app.toast("Выберите строки", 'warning')
            return
        field_labels = {c[1]: c[0] for c in self.schema['columns']
                        if c[0] != 'num'}
        if not field_labels:
            return
        dlg = tk.Toplevel(self.app.root)
        dlg.title("Массовое изменение")
        dlg.geometry("440x260")
        dlg.grab_set()
        tk.Label(dlg, text=f"Выбрано записей: {len(selected)}",
                 font=('Segoe UI', 11, 'bold')).pack(pady=8)
        tk.Label(dlg, text="Что изменить:", font=('Segoe UI', 10)
                 ).pack(anchor='w', padx=20)
        field_var = tk.StringVar(value=list(field_labels.keys())[0])
        ttk.Combobox(dlg, textvariable=field_var, state='readonly',
                     width=30, values=list(field_labels.keys())
                     ).pack(padx=20, pady=4)
        tk.Label(dlg, text="Новое значение:", font=('Segoe UI', 10)
                 ).pack(anchor='w', padx=20, pady=(8, 0))
        value_var = tk.StringVar()
        tk.Entry(dlg, textvariable=value_var, width=40,
                 font=('Segoe UI', 10)).pack(padx=20, pady=4)

        def do():
            if not value_var.get().strip():
                messagebox.showwarning("Внимание", "Введите значение")
                return
            en_field = field_labels.get(field_var.get())
            if not en_field:
                return
            new_val = value_var.get().strip()
            for a in selected:
                a[en_field] = new_val
            self.save_file(silent=True)
            self.app.log_action('MASS_EDIT', self.schema_key)
            self.refresh()
            dlg.destroy()
            self.app.toast(f"Изменено записей: {len(selected)}", 'success')

        ttk.Button(dlg, text="Применить", command=do).pack(pady=12)

    # ---------- справочники ----------
    def show_dictionaries(self):
        dlg = tk.Toplevel(self.app.root)
        dlg.title(f"Справочники — {self.schema['name']}")
        dlg.geometry("520x520")
        dlg.grab_set()
        nb = ttk.Notebook(dlg)
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        labels = {c[4]: c[1] for c in self.schema['columns'] if c[4]}

        for dict_key in self.dictionaries:
            label = labels.get(dict_key, dict_key)
            frame = tk.Frame(nb)
            nb.add(frame, text=label)
            lb = tk.Listbox(frame)
            lb.pack(fill=tk.BOTH, expand=True, side=tk.LEFT, padx=5, pady=5)
            for v in self.dictionaries[dict_key]:
                lb.insert('end', v)
            btns = tk.Frame(frame)
            btns.pack(side=tk.RIGHT, fill=tk.Y, padx=5, pady=5)

            def add_item(k=dict_key, l=lb):
                v = simpledialog.askstring("Добавить", "Значение:")
                if v and v not in self.dictionaries[k]:
                    self.dictionaries[k].append(v)
                    l.insert('end', v)
                    self._save_dictionaries()

            def del_item(k=dict_key, l=lb):
                sel = l.curselection()
                if not sel:
                    return
                v = l.get(sel[0])
                l.delete(sel[0])
                self.dictionaries[k].remove(v)
                self._save_dictionaries()

            ttk.Button(btns, text="＋",
                       command=add_item).pack(pady=2, fill=tk.X)
            ttk.Button(btns, text="✕",
                       command=del_item).pack(pady=2, fill=tk.X)

    # ---------- отчёты ----------
    def report_summary(self):
        data = self.filtered()
        lines = [
            self.schema['title'],
            f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}",
            f"Всего записей: {len(data)}", "",
        ]
        for col in self.schema['columns']:
            if col[4]:
                groups = {}
                for a in data:
                    k = str(a.get(col[0], '')) or '—'
                    groups[k] = groups.get(k, 0) + 1
                lines.append(f"--- {col[1]} ---")
                for k in sorted(groups):
                    lines.append(f"  {k}: {groups[k]}")
                lines.append("")
        dlg = tk.Toplevel(self.app.root)
        dlg.title(f"Сводный отчёт — {self.schema['name']}")
        dlg.geometry("820x620")
        dlg.grab_set()
        txt = tk.Text(dlg, font=('Consolas', 9), wrap=tk.NONE)
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        txt.insert(tk.END, "\n".join(lines))
        txt.config(state=tk.DISABLED)

        def save_txt():
            p = filedialog.asksaveasfilename(
                defaultextension=".txt", initialdir=self.app.reports_dir,
                initialfile=f"report_{self.schema_key}.txt")
            if p:
                with open(p, 'w', encoding='utf-8') as f:
                    f.write(txt.get('1.0', tk.END))

        ttk.Button(dlg, text="💾 Сохранить",
                   command=save_txt).pack(pady=5)

    def show_charts(self):
        if not HAS_MPL:
            self.app.toast("Установите matplotlib", 'warning')
            return
        data = self.filtered()
        dlg = tk.Toplevel(self.app.root)
        dlg.title(f"Диаграммы — {self.schema['name']}")
        dlg.geometry("900x700")
        dlg.grab_set()
        fig, axes = plt.subplots(2, 2, figsize=(10, 8))
        dict_cols = [c for c in self.schema['columns'] if c[4]]
        for ax, col in zip(axes.flat, dict_cols[:4]):
            groups = {}
            for a in data:
                k = str(a.get(col[0], '')) or '—'
                groups[k] = groups.get(k, 0) + 1
            if groups:
                top = dict(sorted(groups.items(), key=lambda x: -x[1])[:8])
                ax.barh(list(top.keys()), list(top.values()))
            ax.set_title(col[1])
            ax.tick_params(axis='y', labelsize=7)
        plt.tight_layout()
        canvas = FigureCanvasTkAgg(fig, master=dlg)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        plt.close(fig)

    # ---------- тема ----------
    def rebuild_themed_widgets(self):
        self.filter_chips.dark_mode = self.app.dark_mode
        self.filter_chips._render()
        if self.editor:
            item = self.editor.item
            is_new = self.editor.is_new
            self._hide_editor()
            self._show_editor(item, is_new=is_new)
        self.empty_state.dark_mode = self.app.dark_mode
        if self.tree_items:
            self.empty_state.hide()
        else:
            self.empty_state.show()


# ================= ГЛАВНОЕ ПРИЛОЖЕНИЕ =================
class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Учёт — две ведомости")

        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        self.app_dir = os.path.join(desktop, 'Учёт')
        self.backup_dir = os.path.join(self.app_dir, 'Резервные копии')
        self.reports_dir = os.path.join(self.app_dir, 'Отчёты')
        for d in (self.app_dir, self.backup_dir, self.reports_dir):
            os.makedirs(d, exist_ok=True)

        self.settings_path = os.path.join(self.app_dir, 'settings.json')
        self.journal_path = os.path.join(self.app_dir, 'journal.log')
        self.settings = {}
        self.dark_mode = False
        self.autosave_minutes = 5
        self.tabs = {}
        self._bootstrap_style = None

        self.load_settings()

        if HAS_TTB:
            try:
                self._bootstrap_style = tb.Style(
                    theme='darkly' if self.dark_mode else 'flatly')
            except Exception:
                self._bootstrap_style = None

        self.toasts = ToastManager(root)
        self.setup_ui()
        self._fit_window()
        self.apply_theme()

        self.schedule_autosave()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------- настройки ----------
    def load_settings(self):
        try:
            with open(self.settings_path, 'r', encoding='utf-8') as f:
                self.settings = json.load(f)
        except Exception:
            self.settings = {}
        self.dark_mode = self.settings.get('dark_mode', False)
        self.autosave_minutes = self.settings.get('autosave_minutes', 5)

    def get_setting(self, key, default=None):
        return self.settings.get(key, default)

    def set_setting(self, key, value):
        self.settings[key] = value

    def save_settings(self):
        self.settings['dark_mode'] = self.dark_mode
        self.settings['autosave_minutes'] = self.autosave_minutes
        try:
            with open(self.settings_path, 'w', encoding='utf-8') as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def log_action(self, action, details=''):
        try:
            with open(self.journal_path, 'a', encoding='utf-8') as f:
                ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                f.write(f"[{ts}] {action}: {details}\n")
        except Exception:
            pass

    def toast(self, message, kind='info'):
        self.toasts.show(message, kind=kind)

    # ---------- активная вкладка ----------
    def _active_tab(self):
        try:
            cur = self.notebook.select()
            if not cur:
                return None
            w = self.nametowidget(cur)
            if isinstance(w, TabView):
                return w
        except Exception:
            pass
        return None

    def _call(self, method_name, *args):
        tab = self._active_tab()
        if tab and hasattr(tab, method_name):
            getattr(tab, method_name)(*args)

    # ---------- адаптивность ----------
    def _fit_window(self):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        margin_w = 80 if sw > 1200 else 40
        margin_h = 100 if sh > 800 else 60
        w = min(1500, sw - margin_w)
        h = min(820, sh - margin_h)
        w = max(w, 900)
        h = max(h, 600)
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(900, 600)

    # ---------- UI ----------
    def setup_ui(self):
        menubar = tk.Menu(self.root)
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Открыть… (в текущей вкладке)",
                           command=lambda: self._call('open_file'),
                           accelerator="Ctrl+O")
        m_file.add_command(label="Сохранить",
                           command=lambda: self._call('save_file'),
                           accelerator="Ctrl+S")
        m_file.add_command(label="Сохранить как…",
                           command=lambda: self._call('save_file_as'),
                           accelerator="Ctrl+Shift+S")
        m_file.add_separator()
        m_file.add_command(label="Восстановить из копии",
                           command=lambda: self._call('restore_backup'))
        m_file.add_separator()
        m_file.add_command(label="Выход", command=self.on_close)
        menubar.add_cascade(label="Файл", menu=m_file)

        m_edit = tk.Menu(menubar, tearoff=0)
        m_edit.add_command(label="Добавить",
                           command=lambda: self._call('add_asset'),
                           accelerator="Ctrl+N")
        m_edit.add_command(label="Изменить",
                           command=lambda: self._call('edit_asset'),
                           accelerator="Ctrl+E")
        m_edit.add_command(label="Удалить",
                           command=lambda: self._call('delete_asset'),
                           accelerator="Del")
        m_edit.add_separator()
        m_edit.add_command(label="Массовое изменение",
                           command=lambda: self._call('mass_edit'))
        m_edit.add_separator()
        m_edit.add_command(label="Справочники",
                           command=lambda: self._call('show_dictionaries'))
        menubar.add_cascade(label="Правка", menu=m_edit)

        m_rep = tk.Menu(menubar, tearoff=0)
        m_rep.add_command(label="Сводный отчёт",
                           command=lambda: self._call('report_summary'))
        m_rep.add_command(label="Диаграммы",
                           command=lambda: self._call('show_charts'))
        menubar.add_cascade(label="Отчёты", menu=m_rep)

        m_view = tk.Menu(menubar, tearoff=0)
        m_view.add_command(label="Переключить тему",
                           command=self.toggle_theme)
        m_view.add_command(label="Сбросить фильтры",
                           command=lambda: self._call('reset_filters'))
        menubar.add_cascade(label="Вид", menu=m_view)

        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="Горячие клавиши",
                           command=self.show_help)
        m_help.add_command(label="О программе",
                           command=lambda: messagebox.showinfo(
                               "О программе", "Учёт — две ведомости"))
        menubar.add_cascade(label="Справка", menu=m_help)
        self.root.config(menu=menubar)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        for schema_key in SCHEMAS:
            tab = TabView(self.notebook, self, schema_key)
            self.tabs[schema_key] = tab
            self.notebook.add(tab, text=f"  {SCHEMAS[schema_key]['name']}  ")

        self.root.bind('<Control-o>', lambda e: self._call('open_file'))
        self.root.bind('<Control-s>', lambda e: self._call('save_file'))
        self.root.bind('<Control-S>', lambda e: self._call('save_file_as'))
        self.root.bind('<Control-n>', lambda e: self._call('add_asset'))
        self.root.bind('<Control-e>', lambda e: self._call('edit_asset'))
        self.root.bind('<Delete>',    lambda e: self._call('delete_asset'))
        self.root.bind('<Control-f>', lambda e: self._call('focus_search'))
        self.root.bind('<F5>',        lambda e: self._call('refresh'))

    def apply_theme(self):
        if self._bootstrap_style:
            try:
                self._bootstrap_style.theme_use(
                    'darkly' if self.dark_mode else 'flatly')
            except Exception:
                pass

        bg = '#2b2b2b' if self.dark_mode else '#f0f0f0'
        panel = '#3c3c3c' if self.dark_mode else '#ffffff'
        fg = '#e0e0e0' if self.dark_mode else '#000'

        self.root.configure(bg=bg)

        def apply_bg(widget, color):
            try:
                if isinstance(widget, (tk.Frame, tk.Canvas)):
                    if not hasattr(widget, '_custom_color'):
                        widget.configure(bg=color)
            except Exception:
                pass
            for c in widget.winfo_children():
                apply_bg(c, color)

        apply_bg(self.root, bg)

        try:
            style = ttk.Style()
            style.configure('Treeview', rowheight=28,
                            font=('Segoe UI', 9),
                            background=panel, foreground=fg,
                            fieldbackground=panel)
            style.configure('Treeview.Heading',
                            font=('Segoe UI', 9, 'bold'))
        except Exception:
            pass

        for tab in self.tabs.values():
            tab.rebuild_themed_widgets()

    def toggle_theme(self):
        self.dark_mode = not self.dark_mode
        self.apply_theme()
        self.save_settings()
        self.toast("Тема изменена", 'info')

    def show_help(self):
        messagebox.showinfo("Горячие клавиши",
            "Ctrl+O — открыть\n"
            "Ctrl+S — сохранить\n"
            "Ctrl+Shift+S — сохранить как\n"
            "Ctrl+N — добавить\n"
            "Ctrl+E — редактировать\n"
            "Delete — удалить\n"
            "Ctrl+F — поиск\n"
            "F5 — обновить\n"
            "Enter — сохранить в редакторе\n"
            "Esc — отмена в редакторе\n"
            "Двойной клик — редактировать\n"
            "Правый клик по строке — меню\n"
            "Правый клик по заголовку — автоширина/скрыть")

    # ---------- автосохранение ----------
    def schedule_autosave(self):
        ms = max(1, self.autosave_minutes) * 60 * 1000
        self.root.after(ms, self.do_autosave)

    def do_autosave(self):
        for tab in self.tabs.values():
            if tab.current_file and not tab.current_file.lower().endswith('.xls'):
                try:
                    tab.save_file(silent=True)
                except Exception:
                    pass
        self.schedule_autosave()

    def on_close(self):
        for tab in self.tabs.values():
            try:
                tab._save_column_widths()
                tab._save_hidden_cols()
            except Exception:
                pass
        self.save_settings()
        if messagebox.askyesno("Выход", "Сохранить изменения перед выходом?"):
            for tab in self.tabs.values():
                try:
                    tab.save_file(silent=True)
                except Exception:
                    pass
        self.root.destroy()


def main():
    root = create_root()
    MainApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
