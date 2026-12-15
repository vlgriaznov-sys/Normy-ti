# ==============================================================================
# БЛОК 1 (из 26): Импорты, парсинг формул и базовые диапазоны DN
# ==============================================================================
import ast
import copy
import math
import operator
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk

_SAFE_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.USub: operator.neg,
    ast.UAdd: operator.pos,
}


def eval_cell_formula(raw_text):
    s = str(raw_text).strip()
    if not s:
        return ''
    if not s.startswith('='):
        val = parse_strict_positive(s)
        if val is None:
            return ''
        return str(int(val)) if val.is_integer() else str(val).replace('.', ',')
    expr = s[1:].strip().replace(',', '.')
    if not expr:
        return ''
    try:
        node = ast.parse(expr, mode='eval').body

        def _eval(n):
            if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
                return float(n.value)
            if isinstance(n, ast.UnaryOp) and type(n.op) in _SAFE_OPS:
                return _SAFE_OPS[type(n.op)](_eval(n.operand))
            if isinstance(n, ast.BinOp) and type(n.op) in _SAFE_OPS:
                return _SAFE_OPS[type(n.op)](_eval(n.left), _eval(n.right))
            raise ValueError('Unsupported expression')

        res = _eval(node)
        if math.isnan(res) or math.isinf(res) or res < 0:
            return ''
        if res.is_integer():
            return str(int(res))
        return f'{res:.6f}'.rstrip('0').rstrip('.').replace('.', ',')
    except Exception:
        return ''


def parse_strict_positive(val_str):
    s = str(val_str).strip()
    if not s:
        return None
    if s.startswith('='):
        s = eval_cell_formula(s)
    s = s.replace(' ', '').replace(',', '.')
    try:
        v = float(s)
        if math.isnan(v) or math.isinf(v) or v < 0:
            return None
        return v
    except ValueError:
        return None


DN_RANGES_BASE = [
    {
        'label': 'DN <= 50',
        'dn_min': 0, 'dn_max': 50, 'inc_min': True, 'workers': 2,
        'dns_list': 'DN10, DN15, DN20, DN25, DN32, DN40, DN50',
        'ods_list': '18; 21,3; 25; 26,8; 32; 33,5; 42,3; 45; 48; 57 мм',
    },
    {
        'label': '50 < DN <= 100',
        'dn_min': 50, 'dn_max': 100, 'inc_min': False, 'workers': 2,
        'dns_list': 'DN65, DN80, DN100',
        'ods_list': '76; 89; 102; 108; 114 мм',
    },
    {
        'label': '100 < DN <= 200',
        'dn_min': 100, 'dn_max': 200, 'inc_min': False, 'workers': 2,
        'dns_list': 'DN125, DN150, DN200',
        'ods_list': '133; 159; 219 мм',
    },
    {
        'label': '200 < DN <= 350',
        'dn_min': 200, 'dn_max': 350, 'inc_min': False, 'workers': 2,
        'dns_list': 'DN250, DN300, DN350',
        'ods_list': '273; 325; 377 мм',
    },
    {
        'label': '350 < DN <= 500',
        'dn_min': 350, 'dn_max': 500, 'inc_min': False, 'workers': 2,
        'dns_list': 'DN400, DN450, DN500',
        'ods_list': '426; 478; 530 мм',
    },
    {
        'label': '500 < DN <= 800',
        'dn_min': 500, 'dn_max': 800, 'inc_min': False, 'workers': 3,
        'dns_list': 'DN600, DN700, DN800',
        'ods_list': '630; 720; 820 мм',
    },
    {
        'label': '800 < DN <= 1200',
        'dn_min': 800, 'dn_max': 1200, 'inc_min': False, 'workers': 3,
        'dns_list': 'DN900, DN1000, DN1200',
        'ods_list': '920; 1020; 1220 мм',
    },
    {
        'label': '1200 < DN',
        'dn_min': 1200, 'dn_max': math.inf, 'inc_min': False, 'workers': 4,
        'dns_list': 'DN1400, DN1600 и выше',
        'ods_list': '1420; 1620 мм и более',
    },
]
# --- Конец Блока 1 (из 26) ---
# ==============================================================================
# БЛОК 2 (из 26): Конфигурация разделов, диаметров и габаритов ФС/ЗРА
# ==============================================================================
SECTION_DEFAULTS = {
    'minvata_straight': {
        'title': 'Минвата: Прямые участки',
        'short_name': 'минвата — прямые участки',
        'excel_sheet': 'Минвата Прямые участки',
        'mode': 'straight',
        'is_minvata': True,
        'base_norm': '0,35',
        'k_inc': '1,2',
        'has_fabrication': False,
        'fab_default': '0,25',
    },
    'cover_straight': {
        'title': 'Покровный слой: Прямые участки',
        'short_name': 'покровный слой — прямые участки',
        'excel_sheet': 'Покровный слой Прямые',
        'mode': 'straight',
        'is_minvata': False,
        'base_norm': '0,45',
        'k_inc': '1,2',
        'has_fabrication': True,
        'fab_default': '0,25',
    },
    'minvata_fittings': {
        'title': 'Минвата: Фитинги',
        'short_name': 'минвата — фитинги',
        'excel_sheet': 'Минвата Фитинги',
        'mode': 'fittings',
        'is_minvata': True,
        'base_norm': '0,3',
        'k_inc': '1,5',
        'has_fabrication': False,
        'fab_default': '0,25',
    },
    'cover_fittings': {
        'title': 'Покровный слой: Фитинги',
        'short_name': 'покровный слой — фитинги',
        'excel_sheet': 'Покровный слой Фитинги',
        'mode': 'fittings',
        'is_minvata': False,
        'base_norm': '0,4',
        'k_inc': '1,5',
        'has_fabrication': True,
        'fab_default': '0,25',
    },
    'minvata_valves': {
        'title': 'Минвата: ЗРА и ФС',
        'short_name': 'минвата — ЗРА и ФС',
        'excel_sheet': 'Минвата ЗРА и ФС',
        'mode': 'valves',
        'is_minvata': True,
        'base_norm': '0,45',
        'k_inc': '1,5',
        'has_fabrication': False,
        'fab_default': '0,25',
    },
    'cover_valves': {
        'title': 'Покровный слой: ЗРА и ФС',
        'short_name': 'покровный слой — ЗРА и ФС',
        'excel_sheet': 'Покровный слой ЗРА и ФС',
        'mode': 'valves',
        'is_minvata': False,
        'base_norm': '0,6',
        'k_inc': '1,5',
        'has_fabrication': True,
        'fab_default': '0,25',
    },
}

DN_TO_OD_MAP = {
    'DN10': ['18'], 'DN15': ['21,3'], 'DN20': ['26,8', '25'],
    'DN25': ['33,5', '32'], 'DN32': ['42,3'], 'DN40': ['48', '45'],
    'DN50': ['57'], 'DN65': ['76'], 'DN80': ['89'],
    'DN100': ['108', '114', '102'], 'DN125': ['133'], 'DN150': ['159'],
    'DN200': ['219'], 'DN250': ['273'], 'DN300': ['325'],
    'DN350': ['377'], 'DN400': ['426'], 'DN450': ['478'],
    'DN500': ['530'], 'DN600': ['630'], 'DN700': ['720'],
    'DN800': ['820'], 'DN900': ['920'], 'DN1000': ['1020'],
    'DN1200': ['1220'], 'DN1400': ['1420'], 'DN1600': ['1620'],
}

VALVE_FLANGE_AVG_MAP = {
    'DN10': (90.0, 0.12), 'DN15': (95.0, 0.13), 'DN20': (105.0, 0.15),
    'DN25': (115.0, 0.16), 'DN32': (140.0, 0.18), 'DN40': (150.0, 0.20),
    'DN50': (165.0, 0.23), 'DN65': (185.0, 0.27), 'DN80': (200.0, 0.29),
    'DN100': (220.0, 0.33), 'DN125': (250.0, 0.35), 'DN150': (285.0, 0.38),
    'DN200': (340.0, 0.42), 'DN250': (405.0, 0.46), 'DN300': (460.0, 0.50),
    'DN350': (520.0, 0.55), 'DN400': (580.0, 0.60), 'DN450': (640.0, 0.65),
    'DN500': (715.0, 0.70), 'DN600': (840.0, 0.80), 'DN700': (995.0, 0.90),
    'DN800': (1140.0, 1.00), 'DN900': (1250.0, 1.10), 'DN1000': (1360.0, 1.20),
    'DN1200': (1575.0, 1.40), 'DN1400': (1795.0, 1.60), 'DN1600': (2025.0, 1.80),
}


def get_elbow_length_m(dn_code):
    s = str(dn_code).strip().upper()
    if not s.startswith('DN'):
        return 0.0
    try:
        dn_mm = float(s.replace('DN', ''))
    except ValueError:
        return 0.0
    return ((math.pi * 1.5 * dn_mm) / 2.0) / 1000.0


def get_valve_avg_od_str(dn_code):
    pair = VALVE_FLANGE_AVG_MAP.get(str(dn_code).strip().upper())
    if not pair:
        return ''
    d_val = float(pair[0])
    return str(int(d_val)) if d_val.is_integer() else str(d_val).replace('.', ',')


def get_valve_avg_len_m(dn_code):
    pair = VALVE_FLANGE_AVG_MAP.get(str(dn_code).strip().upper())
    return float(pair[1]) if pair else 0.0


def calc_minvata_layers(th_mm, layers_on=True, step_mm=100.0):
    if not layers_on or th_mm <= 0 or step_mm <= 0:
        return 1
    return max(1, int(math.ceil((th_mm - 1e-9) / step_mm)))


def make_default_section_state(sec_key):
    cfg = SECTION_DEFAULTS[sec_key]
    return {
        'rows': [['', '', '', '', '1,0', '', ''] for _ in range(8)],
        'coef_on': False, 'coef': '1,15',
        'height_on': False, 'coef_height': '1,15',
        'cramped_on': False, 'coef_cramped': '1,2',
        'fab_on': False, 'fab_norm': cfg['fab_default'],
        'layers_on': True, 'layer_step_mm': '100',
        'bulk_th': '', 'bulk_len': '',
        'base_norm': cfg['base_norm'], 'k_inc': cfg['k_inc'],
        'workers_list': list((2, 2, 2, 2, 2, 3, 3, 4)),
        'manual_norms_1w': [None] * 8,
    }


def make_default_summary_state():
    return {
        'rows': [['', '', '', '1,0', ''] for _ in range(8)],
        'pct_straight': '70',
        'pct_fittings': '20',
        'pct_valves': '10',
        'mat_minvata': True,
        'mat_cover': True,
        'unit_mode': 'mp',
        'coef_on': False, 'coef': '1,15',
        'height_on': False, 'coef_height': '1,15',
        'cramped_on': False, 'coef_cramped': '1,2',
        'fab_on': False, 'fab_norm': '0,25',
        'bulk_th': '',
    }


def build_section_ranges(sec_key):
    st = APP_STATE[sec_key]
    cfg = SECTION_DEFAULTS[sec_key]
    b_norm = parse_strict_positive(st.get('base_norm', cfg['base_norm'])) or float(cfg['base_norm'].replace(',', '.'))
    k_inc = parse_strict_positive(st.get('k_inc', cfg['k_inc'])) or float(cfg['k_inc'].replace(',', '.'))
    w_list = st.get('workers_list') or list((2, 2, 2, 2, 2, 3, 3, 4))
    m_list = st.get('manual_norms_1w') or [None] * 8

    res_ranges = copy.deepcopy(DN_RANGES_BASE)
    for idx, r in enumerate(res_ranges):
        r['workers'] = int(w_list[idx]) if idx < len(w_list) else r['workers']
        m_val = m_list[idx] if idx < len(m_list) else None
        if m_val is not None and float(m_val) > 0:
            r['manual_norm_1w'] = float(m_val)
            r['norm_1w'] = float(m_val)
        else:
            r['manual_norm_1w'] = None
            r['norm_1w'] = b_norm * (k_inc ** idx)
        r['norm_team'] = r['norm_1w'] * r['workers']
    return res_ranges


APP_STATE = {sk: make_default_section_state(sk) for sk in SECTION_DEFAULTS}
APP_STATE['summary_mix'] = make_default_summary_state()
# --- Конец Блока 2 (из 26) ---
# ==============================================================================
# БЛОК 3 (из 26): Справочники послойной разбивки PIR, Пеностекла и Минваты
# ==============================================================================
LAYERS_PIR_CINI = [
    (20, 1, '20', '', ''), (25, 1, '25', '', ''), (30, 1, '30', '', ''),
    (35, 1, '35', '', ''), (40, 1, '40', '', ''), (45, 1, '45', '', ''),
    (50, 1, '50', '', ''), (55, 1, '55', '', ''), (60, 1, '60', '', ''),
    (65, 1, '65', '', ''), (70, 1, '70', '', ''), (75, 1, '75', '', ''),
    (80, 1, '80', '', ''), (85, 2, '40', '45', ''), (90, 2, '50', '40', ''),
    (95, 2, '50', '45', ''), (100, 2, '60', '40', ''), (105, 2, '65', '40', ''),
    (110, 2, '60', '50', ''), (115, 2, '65', '50', ''), (120, 3, '30', '40', '50'),
    (125, 3, '30', '45', '50'), (130, 3, '40', '40', '50'), (135, 3, '40', '45', '50'),
    (140, 3, '40', '50', '50'), (145, 3, '40', '55', '50'), (150, 3, '40', '60', '50'),
    (155, 3, '40', '65', '50'), (160, 3, '50', '60', '50'), (165, 3, '50', '65', '50'),
    (170, 3, '50', '60', '60'), (175, 3, '50', '65', '60'), (180, 3, '50', '70', '60'),
    (185, 3, '50', '75', '60'), (190, 3, '50', '80', '60'), (195, 3, '60', '75', '60'),
    (200, 3, '60', '70', '70'), (205, 3, '60', '75', '70'), (210, 3, '60', '80', '70'),
    (215, 3, '60', '85', '70'), (220, 3, '60', '90', '70'), (225, 3, '60', '95', '70'),
    (230, 3, '70', '80', '80'), (235, 3, '70', '85', '80'), (240, 3, '70', '90', '80'),
    (245, 3, '70', '95', '80'), (250, 3, '70', '100', '80'),
]

LAYERS_CG_CINI = [
    (20, 1, '20', '', ''), (25, 1, '25', '', ''), (30, 1, '30', '', ''),
    (35, 1, '35', '', ''), (40, 1, '40', '', ''), (45, 1, '45', '', ''),
    (50, 1, '50', '', ''), (55, 1, '55', '', ''), (60, 1, '60', '', ''),
    (65, 1, '65', '', ''), (70, 1, '70', '', ''), (75, 1, '75', '', ''),
    (80, 1, '80', '', ''), (90, 2, '40', '50', ''), (100, 2, '50', '50', ''),
    (110, 2, '50', '60', ''), (120, 2, '60', '60', ''), (130, 2, '60', '70', ''),
    (140, 2, '70', '70', ''), (150, 2, '70', '80', ''), (160, 2, '80', '80', ''),
    (170, 2, '80', '90', ''), (180, 2, '90', '90', ''), (190, 2, '90', '100', ''),
    (200, 2, '100', '100', ''), (210, 3, '70', '70', '70'), (220, 3, '70', '70', '80'),
    (230, 3, '70', '80', '80'), (240, 3, '80', '80', '80'), (250, 3, '80', '80', '90'),
]

LAYERS_MINVATA = [
    (20, 1, '20', '', '', ''), (30, 1, '30', '', '', ''), (40, 1, '40', '', '', ''),
    (50, 1, '50', '', '', ''), (60, 1, '60', '', '', ''), (70, 1, '70', '', '', ''),
    (80, 1, '80', '', '', ''), (90, 1, '90', '', '', ''), (100, 1, '100', '', '', ''),
    (110, 2, '60', '50', '', ''), (120, 2, '60', '60', '', ''), (130, 2, '70', '60', '', ''),
    (140, 2, '70', '70', '', ''), (150, 2, '80', '70', '', ''), (160, 2, '80', '80', '', ''),
    (170, 2, '90', '80', '', ''), (180, 2, '90', '90', '', ''), (190, 2, '100', '90', '', ''),
    (200, 2, '100', '100', '', ''), (210, 3, '70', '70', '70', ''), (220, 3, '80', '70', '70', ''),
    (230, 3, '80', '80', '70', ''), (240, 3, '80', '80', '80', ''), (250, 3, '90', '80', '80', ''),
    (260, 3, '90', '90', '80', ''), (270, 3, '90', '90', '90', ''), (280, 3, '100', '90', '90', ''),
    (290, 3, '100', '100', '90', ''), (300, 3, '100', '100', '100', ''),
    (310, 4, '80', '80', '80', '70'), (320, 4, '80', '80', '80', '80'),
]
# --- Конец Блока 3 (из 26) ---
# ==============================================================================
# БЛОК 4 (из 26): Справочник кодов и конструкций тепловой изоляции
# ==============================================================================
INSULATION_CODES_DATA = [
    ('W', 'Изоляция от теплопотерь', 'Минеральная вата', '—', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('WI', 'Изоляция от теплопотерь (спец. исполнение)', 'Минеральная вата', '—', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('WE', 'Изоляция от теплопотерь с электрообогревом', 'Минеральная вата', 'Фольга', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('WEI', 'Изоляция от теплопотерь с электрообогревом (спец.)', 'Минеральная вата', 'Фольга', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('WEP', 'Изоляция от теплопотерь с электрообогревом (панель / оборуд.)', 'Минеральная вата', 'Фольга', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('WEW', 'Изоляция от теплопотерь с электрообогревом (обогрев стенки)', 'Минеральная вата', 'Фольга', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('HO', 'Изоляция горячего масла', 'Минеральная вата', '—', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('HOE', 'Изоляция горячего масла с электрообогревом', 'Минеральная вата', 'Фольга', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'hot'),
    ('P', 'Ограждение для защиты персонала (воздушный зазор)', 'Без утеплителя (каркас)', '—', 'Требуются', '—', '—', '—', 'Перфолист / сетка (Алюм. / Оцинк. / Нерж.)', 'safety'),
    ('PP', 'Защита персонала (теплоизоляционная)', 'Минеральная вата', '—', 'Требуются', '—', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'safety'),
    ('WS', 'Изоляция от теплопотерь со звукоизоляцией', 'Минеральная вата', '—', 'Требуются', 'Требуется (войлок / демпфер)', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'acoustic'),
    ('WSE', 'Изоляция от теплопотерь со звукоизоляцией и электрообогревом', 'Минеральная вата', 'Фольга', 'Требуются', 'Требуется (войлок / демпфер)', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'acoustic'),
    ('WSEI', 'Изоляция от теплопотерь со звукоизоляцией и электрообогревом (спец.)', 'Минеральная вата', 'Фольга', 'Требуются', 'Требуется (войлок / демпфер)', 'При T < 13,5 °C', 'При T < 13,5 °C (кол-во слоёв ПСХТ зависит от данных РД)', 'Металл (Алюминий / Оцинк. / Нерж.)', 'acoustic'),
    ('S', 'Звукоизоляция', 'Минеральная вата', '—', 'Требуются', 'Требуется (войлок / демпфер)', '—', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'acoustic'),
    ('C', 'Изоляция от холодопотерь / предотвращение конденсации', 'PIR / Пеностекло', '—', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CEP', 'Изоляция от холодопотерь / конденсации с электрообогревом', 'PIR / Пеностекло', 'Фольга', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CS', 'Изоляция от холодопотерь / конденсации со звукоизоляцией', 'PIR / Пеностекло', '—', '—', 'Требуется (войлок / демпфер)', 'Требуется (+ доп. снаружи)', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CSE', 'Изоляция от холодопотерь со звукоизоляцией и электрообогревом', 'PIR / Пеностекло', 'Фольга', '—', 'Требуется (войлок / демпфер)', 'Требуется (+ доп. снаружи)', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CW', 'Изоляция от теплопотерь и холодопотерь (переменный режим)', 'PIR / Пеностекло', '—', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CWE', 'Изоляция переменного режима с электрообогревом', 'PIR / Пеностекло', 'Фольга', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('CWEW', 'Изоляция переменного режима с электрообогревом (обогрев стенки)', 'PIR / Пеностекло', 'Фольга', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
    ('WUE', 'Изоляция от теплопотерь с электрообогревом под землёй', 'PIR / Пеностекло', 'Фольга', '—', '—', 'Требуется', '—', 'Металл (Алюминий / Оцинк. / Нерж.)', 'cold'),
]
# --- Конец Блока 4 (из 26) ---
# ==============================================================================
# БЛОК 5 (из 30): Общие элементы дизайна, валидация полей и сетка таблиц
# ==============================================================================
def fmt_ru(val, dec=2):
    return f'{val:.{dec}f}'.replace('.', ',')


def fmt_trunc2(val):
    s = f'{val:.6f}'
    int_part, dec_part = s.split('.')
    return f'{int_part},{dec_part[:2]}'


def fmt_exact_copy(val):
    s = f'{val:.15f}'.rstrip('0').rstrip('.')
    return s.replace('.', ',')


def init_modern_table_style():
    st = ttk.Style()
    st.configure(
        'Modern.Treeview',
        font=('Segoe UI', 9),
        rowheight=25,
        background='#FFFFFF',
        fieldbackground='#FFFFFF',
        foreground='#0F172A',
        borderwidth=0,
    )
    st.map(
        'Modern.Treeview',
        background=[('selected', '#DBEAFE')],
        foreground=[('selected', '#0F172A')],
    )
    st.configure(
        'Modern.Treeview.Heading',
        font=('Segoe UI', 8, 'bold'),
        background='#E6ECF3',
        foreground='#1E293B',
        bordercolor='#CBD5E1',
        lightcolor='#CBD5E1',
        darkcolor='#CBD5E1',
        relief='solid',
        borderwidth=1,
        padding=(3, 4),
    )
    st.map('Modern.Treeview.Heading', background=[('active', '#DCE4EE')])


def make_modern_btn(parent_w, text, cmd, bg_col, hover_col, fg_col='#FFFFFF', padx=9, pady=4, width=None):
    kw = {'width': width} if width is not None else {}
    btn = tk.Button(
        parent_w,
        text=text,
        command=cmd,
        bg=bg_col,
        fg=fg_col,
        activebackground=hover_col,
        activeforeground=fg_col,
        font=('Segoe UI', 8, 'bold'),
        relief='flat',
        bd=0,
        padx=padx,
        pady=pady,
        cursor='hand2',
        **kw,
    )
    btn.bind('<Enter>', lambda e: btn.config(bg=hover_col))
    btn.bind('<Leave>', lambda e: btn.config(bg=bg_col))
    return btn


def attach_numeric_guard(entry_w):
    allowed_chars = set('0123456789.,=+-*/() ')

    def _on_key(e):
        if e.keysym in ('BackSpace', 'Delete', 'Left', 'Right', 'Home', 'End', 'Tab', 'Return', 'Escape'):
            return None
        if (e.state & 0x4) != 0:
            return None
        if e.char and e.char not in allowed_chars:
            return 'break'
        return None

    entry_w.bind('<KeyPress>', _on_key, add='+')


def bind_excel_coef_entry(entry_w, on_change_cb=None, default_fallback='1,0', allow_zero=False):
    attach_numeric_guard(entry_w)
    entry_w._raw_formula = entry_w.get().strip() or default_fallback
    entry_w._editing_formula = False

    def _is_valid(v):
        if v is None:
            return False
        return (v >= 0) if allow_zero else (v > 0)

    def _display_evaluated():
        raw_t = str(getattr(entry_w, '_raw_formula', '')).strip()
        if raw_t.startswith('='):
            disp_t = eval_cell_formula(raw_t)
        else:
            v = parse_strict_positive(raw_t)
            disp_t = (str(int(v)) if v.is_integer() else str(v).replace('.', ',')) if _is_valid(v) else default_fallback
            entry_w._raw_formula = disp_t
        entry_w.delete(0, tk.END)
        entry_w.insert(0, disp_t or default_fallback)

    def _on_focus_in(e=None):
        entry_w._editing_formula = True
        raw_t = str(getattr(entry_w, '_raw_formula', '')).strip()
        entry_w.delete(0, tk.END)
        entry_w.insert(0, raw_t)
        entry_w.select_range(0, tk.END)

    def _commit_and_show_val(e=None):
        if getattr(entry_w, '_editing_formula', False):
            cand = entry_w.get().strip()
            entry_w._raw_formula = cand if cand else default_fallback
            entry_w._editing_formula = False
        _display_evaluated()
        if on_change_cb:
            on_change_cb()

    def _on_return(e=None):
        _commit_and_show_val()
        try:
            entry_w.master.focus_set()
        except Exception:
            pass
        return 'break'

    def _set_raw(val_str):
        entry_w._raw_formula = str(val_str).strip() or default_fallback
        entry_w._editing_formula = False
        _display_evaluated()

    def _get_raw():
        if getattr(entry_w, '_editing_formula', False):
            return entry_w.get().strip() or default_fallback
        return str(getattr(entry_w, '_raw_formula', '')).strip() or default_fallback

    entry_w.set_excel_raw = _set_raw
    entry_w.get_excel_raw = _get_raw
    _display_evaluated()

    entry_w.bind('<FocusIn>', _on_focus_in, add='+')
    entry_w.bind('<Return>', _on_return, add='+')
    entry_w.bind('<FocusOut>', _commit_and_show_val, add='+')


def attach_dashed_grid(tree, get_visible_cols_fn, row_h=25):
    grid_lines = []
    try:
        pinfo = tree.pack_info()
        orig_fill = pinfo.get('fill', 'both')
    except Exception:
        orig_fill = 'both'

    tree.pack_forget()
    sb_cv = tk.Canvas(tree.master, width=8, bg='#F8FAFC', highlightthickness=0, bd=0, cursor='hand2')
    tree.pack(side='left', fill=orig_fill, expand=True)
    sb_state = {'dragging': False, 'start_y': 0, 'start_top': 0.0, 'hover': False}

    def clear_grid():
        for ln in grid_lines:
            try:
                ln.destroy()
            except Exception:
                pass
        grid_lines.clear()

    def redraw(event=None):
        if not tree.winfo_exists():
            return
        clear_grid()
        w, h = tree.winfo_width(), tree.winfo_height()
        if w <= 4 or h <= 4:
            return
        header_h = 26
        children = tree.get_children()
        if children:
            try:
                first_bbox = tree.bbox(children[0])
                if isinstance(first_bbox, (tuple, list)) and len(first_bbox) >= 2:
                    header_h = int(first_bbox[1])
            except Exception:
                header_h = 26

        y = header_h + row_h
        while y < h - 1:
            cv = tk.Canvas(tree, height=1, width=w, bg='#FFFFFF', highlightthickness=0, bd=0)
            cv.create_line(0, 0, w, 0, fill='#CBD5E1', dash=(3, 3))
            cv.place(x=0, y=y, width=w, height=1)
            grid_lines.append(cv)
            y += row_h

        vis_cols = get_visible_cols_fn()
        x_acc = 0
        for col_name in vis_cols[:-1]:
            x_acc += int(tree.column(col_name, 'width'))
            if 1 < x_acc < w - 1:
                ch = max(1, h - header_h)
                cv = tk.Canvas(tree, width=1, height=ch, bg='#FFFFFF', highlightthickness=0, bd=0)
                cv.create_line(0, 0, 0, ch, fill='#CBD5E1', dash=(3, 3))
                cv.place(x=x_acc, y=header_h, width=1, height=ch)
                grid_lines.append(cv)

    def schedule_redraw(event=None):
        if tree.winfo_exists():
            tree.after_idle(redraw)

    def draw_sb(*args):
        if not tree.winfo_exists() or not sb_cv.winfo_exists():
            return
        first, last = tree.yview()
        sb_cv.delete('all')
        if first <= 0.0 and last >= 1.0:
            if sb_cv.winfo_ismapped():
                sb_cv.pack_forget()
                schedule_redraw()
            return
        if not sb_cv.winfo_ismapped():
            sb_cv.pack(side='right', fill='y', padx=(1, 1), pady=1)
            schedule_redraw()
        h = max(1, sb_cv.winfo_height())
        y1 = int(first * h)
        y2 = max(y1 + 26, int(last * h))
        if y2 > h:
            y1 = max(0, h - 26)
            y2 = h
        thumb_col = '#64748B' if (sb_state['hover'] or sb_state['dragging']) else '#94A3B8'
        sb_cv.create_rectangle(1, y1 + 1, 7, y2 - 1, fill=thumb_col, outline='')
        schedule_redraw()

    sb_cv.bind('<Button-1>', lambda e: (sb_state.update({'dragging': True, 'start_y': e.y, 'start_top': tree.yview()[0]}), draw_sb()))
    sb_cv.bind('<B1-Motion>', lambda e: tree.yview_moveto(max(0.0, min(1.0, sb_state['start_top'] + (e.y - sb_state['start_y']) / float(max(1, sb_cv.winfo_height()))))) if sb_state['dragging'] else None)
    sb_cv.bind('<ButtonRelease-1>', lambda e: (sb_state.update({'dragging': False}), draw_sb()))
    sb_cv.bind('<Configure>', draw_sb)
    tree.configure(yscrollcommand=draw_sb)

    tree.bind('<Map>', lambda e: (tree.after(30, redraw), tree.after(150, draw_sb)), add='+')
    tree.bind('<Configure>', lambda e: (schedule_redraw(), draw_sb()), add='+')
    tree.bind('<ButtonRelease-1>', schedule_redraw, add='+')
    tree.bind('<MouseWheel>', lambda e: (tree.yview_scroll(int(-1 * (e.delta / 120)), 'units'), schedule_redraw(), 'break')[2], add='+')
    tree.after(40, redraw)
    return redraw
# --- Конец Блока 5 (из 30) ---
# ==============================================================================
# БЛОК 6 (из 26): Стартовая страница и справочник диапазонов DN
# ==============================================================================
def build_welcome_view(parent, on_navigate=None):
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=22, pady=18)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    hero = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=16, pady=14)
    hero.pack(fill='x', pady=(0, 14))

    tk.Label(hero, text='Назначение программы', font=('Segoe UI', 12, 'bold'), fg='#1E3A8A', bg='#EFF6FF', anchor='w').pack(fill='x', pady=(0, 4))
    lbl_desc = tk.Label(
        hero,
        text=(
            'Приложение предназначено для автоматизированного расчёта нормативных трудозатрат (чел.-ч.) '
            'по видам теплоизоляционных работ. Справочник автоматически определяет диапазон диаметров по DN, '
            'подставляет наружный диаметр трубопровода, пересчитывает удельные трудозатраты на м.п., м² и м³ '
            'и формирует готовые таблицы для переноса в Excel.'
        ),
        font=('Segoe UI', 9), fg='#1E293B', bg='#EFF6FF', justify='left', anchor='w', wraplength=780,
    )
    lbl_desc.pack(fill='x')
    hero.bind('<Configure>', lambda e: lbl_desc.config(wraplength=max(320, e.width - 36)))

    cards_info = [
        (
            '1. Прямые участки, Фитинги и ЗРА/ФС (Минвата и Покровный слой)',
            '• Исходные нормы, базовая ставка, послойность минваты и состав звена настраиваются прямо в шапке каждого раздела.\n'
            '• В разделах «Покровный слой» предусмотрен учёт трудозатрат на изготовление элементов (по умолчанию 0,25 чел.-ч./м²).',
        ),
        (
            '2. Вспомогательный справочник и защита от ошибок',
            '• Выбор диаметра DN из выпадающего списка исключает опечатки и попадание мимо диапазонов.\n'
            '• В разделе «Вспомогательный» приведены коды изоляции с 3D-разрезами, каталог материалов, конструктивные узлы, длины отводов и послойные таблицы.',
        ),
    ]

    for hdr_txt, body_txt in cards_info:
        sec = tk.Frame(card, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=14, pady=10)
        sec.pack(fill='x', pady=(0, 10))
        tk.Label(sec, text=hdr_txt, font=('Segoe UI', 10, 'bold'), fg='#0F172A', bg='#FFFFFF', anchor='w').pack(fill='x', pady=(0, 3))
        lbl_b = tk.Label(sec, text=body_txt, font=('Segoe UI', 9), fg='#334155', bg='#FFFFFF', justify='left', anchor='w', wraplength=780)
        lbl_b.pack(fill='x')
        sec.bind('<Configure>', lambda e, l=lbl_b: l.config(wraplength=max(320, e.width - 32)))


def build_reference_view(parent):
    init_modern_table_style()
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=16, pady=12)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    info_box = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=12, pady=8)
    info_box.pack(fill='x', pady=(0, 10))
    tk.Label(
        info_box,
        text='Справочник разбития условных проходов (DN) и наружных диаметров (Ø нар.) по расчётным диапазонам:',
        font=('Segoe UI', 9, 'bold'), fg='#1E40AF', bg='#EFF6FF', anchor='w',
    ).pack(fill='x')

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(fill='x')

    cols = ('idx', 'range_dn', 'dns_list', 'ods_list')
    tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=len(DN_RANGES_BASE))
    tv.heading('idx', text='№')
    tv.heading('range_dn', text='Диапазон DN')
    tv.heading('dns_list', text='Входящие условные проходы (DN)')
    tv.heading('ods_list', text='Соответствующие наружные диаметры стальных труб (Ø нар.)')

    tv.column('idx', width=45, anchor='center')
    tv.column('range_dn', width=160, anchor='center')
    tv.column('dns_list', width=290, anchor='w')
    tv.column('ods_list', width=340, anchor='w')

    for i, r in enumerate(DN_RANGES_BASE, start=1):
        tv.insert('', tk.END, values=(str(i), r['label'], r['dns_list'], r['ods_list']))

    tv.pack(fill='x')
    attach_dashed_grid(tv, lambda: cols, row_h=25)
# --- Конец Блока 6 (из 26) ---
# ==============================================================================
# БЛОК 7 (из 26): Справочники «Длины отводов» и «Средние размеры ФС/ЗРА»
# ==============================================================================
def build_elbow_lengths_view(parent):
    init_modern_table_style()
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=16, pady=12)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    info_box = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=12, pady=8)
    info_box.pack(fill='x', pady=(0, 8))

    tk.Label(info_box, text='Методика определения расчётной длины отвода:', font=('Segoe UI', 9, 'bold'), fg='#1E3A8A', bg='#EFF6FF', anchor='w').pack(fill='x', pady=(0, 2))
    tk.Label(
        info_box,
        text=(
            '• Длина принята для крутоизогнутого отвода 90° по осевой линии с радиусом кривизны R = 1,5 · DN.\n'
            '• Формула расчёта длины дуги (четверть окружности):  L = (π · R) / 2 = (3,1416 · 1,5 · DN) / 2.'
        ),
        font=('Segoe UI', 9), fg='#1E293B', bg='#EFF6FF', justify='left', anchor='w',
    ).pack(fill='x')

    def _get_range_label_for_dn(dn_num):
        for r in DN_RANGES_BASE:
            cond = (r['dn_min'] <= dn_num <= r['dn_max']) if r['inc_min'] else (r['dn_min'] < dn_num <= r['dn_max'])
            if cond:
                return r['label']
        return ''

    exact_len_m_by_iid = {}
    export_rows = []

    def copy_all_elbows():
        lines = ['Диапазон DN\tDN\tØ нар., мм\tРадиус R (1,5·DN), мм\tРасчёт длины (L = π·R / 2)\tДлина отвода, м']
        for row_t in export_rows:
            lines.append('\t'.join(row_t))
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Таблица расчёта длин отводов скопирована в буфер для Excel.')

    top_act = tk.Frame(card, bg='#F5F8FC')
    top_act.pack(fill='x', pady=(0, 6))
    make_modern_btn(top_act, '📋 Копировать всю таблицу (Excel)', copy_all_elbows, '#334155', '#1E293B', padx=10).pack(side='right')

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(fill='both', expand=True)

    cols = ('idx', 'range_lbl', 'dn', 'od_mm', 'rad_mm', 'calc_formula', 'len_m', 'copy_btn')
    tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=16)
    for c_id, h_txt, w_px, anc in [
        ('idx', '№', 40, 'center'), ('range_lbl', 'Диапазон DN', 130, 'center'),
        ('dn', 'DN', 75, 'center'), ('od_mm', 'Ø нар., мм', 110, 'center'),
        ('rad_mm', 'Радиус R = 1,5·DN, мм', 145, 'center'),
        ('calc_formula', 'Расчёт длины (L = π · R / 2)', 265, 'w'),
        ('len_m', 'Длина отвода, м', 115, 'center'), ('copy_btn', 'Коп.', 45, 'center'),
    ]:
        tv.heading(c_id, text=h_txt)
        tv.column(c_id, width=w_px, anchor=anc)

    for i, (dn_code, od_list) in enumerate(DN_TO_OD_MAP.items(), start=1):
        dn_num = float(dn_code.replace('DN', ''))
        rng_lbl = _get_range_label_for_dn(dn_num)
        od_str = '; '.join(od_list)
        r_mm = 1.5 * dn_num
        len_mm = (math.pi * r_mm) / 2.0
        len_m = len_mm / 1000.0
        r_mm_s = str(int(r_mm)) if r_mm.is_integer() else fmt_ru(r_mm, 1)
        calc_s = f'3,1416 × {r_mm_s} / 2 = {fmt_ru(len_mm, 1)} мм'
        len_m_s = fmt_ru(len_m, 3)

        nid = tv.insert('', tk.END, values=(str(i), rng_lbl, dn_code, od_str, r_mm_s, calc_s, len_m_s, '📋'))
        exact_len_m_by_iid[nid] = len_m
        export_rows.append((rng_lbl, dn_code, od_str, r_mm_s, calc_s, fmt_exact_copy(len_m)))

    def on_elbow_click(event):
        if tv.identify('region', event.x, event.y) != 'cell':
            return
        iid = tv.identify_row(event.y)
        c_idx = int(tv.identify_column(event.x).replace('#', '')) - 1
        if c_idx == 7 and iid in exact_len_m_by_iid:
            val_s = fmt_exact_copy(exact_len_m_by_iid[iid])
            parent.clipboard_clear()
            parent.clipboard_append(val_s)
            messagebox.showinfo('Скопировано', f'Длина отвода ({val_s} м) скопирована в буфер для Excel.')

    tv.bind('<Button-1>', on_elbow_click)
    tv.pack(fill='both', expand=True)
    attach_dashed_grid(tv, lambda: cols, row_h=25)


def build_valve_flange_avg_view(parent):
    init_modern_table_style()
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=16, pady=12)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    info_box = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=12, pady=8)
    info_box.pack(fill='x', pady=(0, 8))

    tk.Label(info_box, text='Средние расчётные габариты узлов ФС/ЗРА (фланцевые соединения и арматура):', font=('Segoe UI', 9, 'bold'), fg='#1E3A8A', bg='#EFF6FF', anchor='w').pack(fill='x', pady=(0, 2))
    tk.Label(
        info_box,
        text=(
            '• Приведены значения наружного диаметра фланцев (PN16, ГОСТ 33259) и строительных длин ЗРА (ГОСТ 3706).\n'
            '• Данные размеры используются для перевода трудозатрат с 1 шт. (ФС/ЗРА) на 1 м² поверхности и 1 м³ изоляции.'
        ),
        font=('Segoe UI', 9), fg='#1E293B', bg='#EFF6FF', justify='left', anchor='w',
    ).pack(fill='x')

    def _get_range_label_for_dn(dn_num):
        for r in DN_RANGES_BASE:
            cond = (r['dn_min'] <= dn_num <= r['dn_max']) if r['inc_min'] else (r['dn_min'] < dn_num <= r['dn_max'])
            if cond:
                return r['label']
        return ''

    export_rows = []

    def copy_all_vf():
        lines = ['Диапазон DN\tDN\tØ трубы, мм\tФС/ЗРА: Ø нар. фланца, мм\tФС/ЗРА: строительная длина, м']
        for row_t in export_rows:
            lines.append('\t'.join(row_t))
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Таблица размеров ФС/ЗРА скопирована в буфер для Excel.')

    top_act = tk.Frame(card, bg='#F5F8FC')
    top_act.pack(fill='x', pady=(0, 6))
    make_modern_btn(top_act, '📋 Копировать всю таблицу (Excel)', copy_all_vf, '#334155', '#1E293B', padx=10).pack(side='right')

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(fill='both', expand=True)

    cols = ('idx', 'range_lbl', 'dn', 'pipe_od', 'avg_d', 'avg_l')
    tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=16)
    for c_id, h_txt, w_px in [
        ('idx', '№', 45), ('range_lbl', 'Диапазон DN', 140), ('dn', 'DN', 80),
        ('pipe_od', 'Ø трубы, мм', 115), ('avg_d', 'ФС/ЗРА: Ø нар., мм', 190), ('avg_l', 'ФС/ЗРА: длина, м', 180),
    ]:
        tv.heading(c_id, text=h_txt)
        tv.column(c_id, width=w_px, anchor='center')

    for i, (dn_code, (avg_d, avg_l)) in enumerate(VALVE_FLANGE_AVG_MAP.items(), start=1):
        dn_num = float(dn_code.replace('DN', ''))
        rng_lbl = _get_range_label_for_dn(dn_num)
        pipe_od_s = '; '.join(DN_TO_OD_MAP.get(dn_code, ['—']))
        avg_d_s = str(int(avg_d)) if float(avg_d).is_integer() else fmt_ru(avg_d, 1)
        avg_l_s = fmt_ru(avg_l, 2)
        tv.insert('', tk.END, values=(str(i), rng_lbl, dn_code, pipe_od_s, avg_d_s, avg_l_s))
        export_rows.append((rng_lbl, dn_code, pipe_od_s, avg_d_s, avg_l_s))

    tv.pack(fill='both', expand=True)
    attach_dashed_grid(tv, lambda: cols, row_h=25)
# --- Конец Блока 7 (из 26) ---
# ==============================================================================
# БЛОК 8 (из 26): Вспомогательные справочники послойной разбивки материалов
# ==============================================================================
def build_layers_breakdown_view(parent, mat_kind='pir'):
    init_modern_table_style()
    cfg_map = {
        'pir': {
            'title': 'Послойная разбивка теплоизоляции из PIR (стандарт CINI):',
            'desc': (
                '• Приведено распределение толщин изоляции по слоям для сегментов/скорлуп из пенополиизоцианурата (PIR).\n'
                '• При толщине до 80 мм включительно монтаж выполняется в 1 слой, от 85 до 115 мм — в 2 слоя, от 120 до 250 мм — в 3 слоя.'
            ),
            'rows': LAYERS_PIR_CINI,
            'has_4th': False,
        },
        'cg': {
            'title': 'Послойная разбивка теплоизоляции из пеностекла Cellular Glass (стандарт CINI):',
            'desc': (
                '• Приведено распределение толщин по слоям для изделий из ячеистого стекла (Cellular Glass / CG).\n'
                '• До 80 мм — 1 слой; 90–200 мм — 2 слоя; от 210 до 250 мм — 3 слоя.'
            ),
            'rows': LAYERS_CG_CINI,
            'has_4th': False,
        },
        'minvata': {
            'title': 'Послойная разбивка теплоизоляции из минеральной ваты:',
            'desc': (
                '• Приведено стандартное сочетание толщин матов/цилиндров по слоям от 20 до 320 мм (с шагом 10 мм).\n'
                '• До 100 мм — 1 слой; 110–200 мм — 2 слоя; 210–300 мм — 3 слоя; 310–320 мм — 4 слоя.'
            ),
            'rows': LAYERS_MINVATA,
            'has_4th': True,
        },
    }
    cfg = cfg_map[mat_kind]
    has_4th = cfg['has_4th']

    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=16, pady=12)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    info_box = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=12, pady=8)
    info_box.pack(fill='x', pady=(0, 8))
    tk.Label(info_box, text=cfg['title'], font=('Segoe UI', 9, 'bold'), fg='#1E3A8A', bg='#EFF6FF', anchor='w').pack(fill='x', pady=(0, 2))
    tk.Label(info_box, text=cfg['desc'], font=('Segoe UI', 9), fg='#1E293B', bg='#EFF6FF', justify='left', anchor='w').pack(fill='x')

    export_lines = []

    def copy_all_layers():
        hdr = ['Общая толщина, мм', 'Кол-во слоёв', '1-й слой, мм', '2-й слой, мм', '3-й слой, мм']
        if has_4th:
            hdr.append('4-й слой, мм')
        lines = ['\t'.join(hdr)] + ['\t'.join(r) for r in export_lines]
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Таблица послойной разбивки скопирована в буфер для Excel.')

    top_act = tk.Frame(card, bg='#F5F8FC')
    top_act.pack(fill='x', pady=(0, 6))
    make_modern_btn(top_act, '📋 Копировать всю таблицу (Excel)', copy_all_layers, '#334155', '#1E293B', padx=10).pack(side='right')

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(fill='both', expand=True)

    if has_4th:
        cols = ('idx', 'th_tot', 'cnt', 'l1', 'l2', 'l3', 'l4')
        headings = [
            ('idx', '№', 48), ('th_tot', 'Общая толщина, мм', 155), ('cnt', 'Кол-во слоёв', 115),
            ('l1', '1-й слой, мм', 120), ('l2', '2-й слой, мм', 120),
            ('l3', '3-й слой, мм', 120), ('l4', '4-й слой, мм', 120),
        ]
    else:
        cols = ('idx', 'th_tot', 'cnt', 'l1', 'l2', 'l3')
        headings = [
            ('idx', '№', 48), ('th_tot', 'Общая толщина, мм', 165), ('cnt', 'Кол-во слоёв', 125),
            ('l1', '1-й слой, мм', 135), ('l2', '2-й слой, мм', 135), ('l3', '3-й слой, мм', 135),
        ]

    tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=16)
    for c_id, h_txt, w_px in headings:
        tv.heading(c_id, text=h_txt)
        tv.column(c_id, width=w_px, anchor='center')

    for i, item in enumerate(cfg['rows'], start=1):
        if has_4th:
            th_v, cnt_v, s1, s2, s3, s4 = item
            d1, d2, d3, d4 = (s1 or '—'), (s2 or '—'), (s3 or '—'), (s4 or '—')
            tv.insert('', tk.END, values=(str(i), str(th_v), str(cnt_v), d1, d2, d3, d4))
            export_lines.append((str(th_v), str(cnt_v), s1, s2, s3, s4))
        else:
            th_v, cnt_v, s1, s2, s3 = item
            d1, d2, d3 = (s1 or '—'), (s2 or '—'), (s3 or '—')
            tv.insert('', tk.END, values=(str(i), str(th_v), str(cnt_v), d1, d2, d3))
            export_lines.append((str(th_v), str(cnt_v), s1, s2, s3))

    tv.pack(fill='both', expand=True)
    attach_dashed_grid(tv, lambda: cols, row_h=25)
# --- Конец Блока 8 (из 26) ---
# ==============================================================================
# БЛОК 9 (из 26): Коды изоляции — примечания, копирование и каркас пирога
# ==============================================================================
def build_insulation_codes_view(parent):
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=14, pady=8)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    notes_drawer = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1)
    notes_drawer.pack(fill='x', pady=(0, 5))

    notes_hdr = tk.Frame(notes_drawer, bg='#EFF6FF', padx=8, pady=4)
    notes_hdr.pack(fill='x')
    tk.Label(
        notes_hdr, text='📌 Примечания к таблице кодов тепловой изоляции',
        font=('Segoe UI', 8, 'bold'), fg='#1E3A8A', bg='#EFF6FF',
    ).pack(side='left')

    notes_body = tk.Frame(notes_drawer, bg='#EFF6FF', padx=10, pady=6)
    lbl_notes = tk.Label(
        notes_body,
        text=(
            '1. Выбор основного изоляционного материала (Минеральная вата, PIR или Пеностекло), толщины и послойности выполняется согласно рабочей документации (РД) и температурному режиму трубопровода/оборудования.\n'
            '2. Тип металлической наружной облицовки (алюминиевый лист, оцинкованная или нержавеющая сталь) и необходимость установки пароизоляционного и предохранительного слоёв определяются проектом.'
        ),
        font=('Segoe UI', 8), fg='#1E293B', bg='#EFF6FF', justify='left', anchor='w', wraplength=900,
    )
    lbl_notes.pack(fill='x')
    notes_body.bind('<Configure>', lambda e: lbl_notes.config(wraplength=max(320, e.width - 24)))

    notes_state = {'open': False}

    def toggle_notes():
        notes_state['open'] = not notes_state['open']
        if notes_state['open']:
            btn_notes_tog.config(text='▴ Скрыть примечания')
            notes_body.pack(fill='x')
        else:
            btn_notes_tog.config(text='▾ Показать примечания')
            notes_body.pack_forget()

    btn_notes_tog = make_modern_btn(notes_hdr, '▾ Показать примечания', toggle_notes, '#DBEAFE', '#BFDBFE', fg_col='#1E3A8A', padx=8, pady=2)
    btn_notes_tog.pack(side='right')

    top_bar = tk.Frame(card, bg='#F5F8FC')
    top_bar.pack(fill='x', pady=(0, 5))

    tk.Label(
        top_bar, text='💡 Нажмите на любую строку в таблице, чтобы увидеть конструкцию пирога внизу:',
        font=('Segoe UI', 8, 'bold'), fg='#475569', bg='#F5F8FC',
    ).pack(side='left')

    def copy_codes_excel():
        hdr = [
            'Код изоляции', 'Назначение изоляции', 'Основной материал', 'Отражающий слой',
            'Опорные конструкции', 'Звукоизоляция', 'Пароизоляция', 'Предохранительный слой',
            'Наружная облицовка',
        ]
        lines = ['\t'.join(hdr)]
        for item in INSULATION_CODES_DATA:
            lines.append('\t'.join(item[:9]))
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Таблица кодов изоляции скопирована в буфер для Excel.')

    make_modern_btn(top_bar, '📋 Копировать всю таблицу (Excel)', copy_codes_excel, '#334155', '#1E293B', padx=10).pack(side='right')

    pie_drawer = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    pie_drawer.pack(side='bottom', fill='x', pady=(5, 0))

    pie_hdr = tk.Frame(pie_drawer, bg='#F1F5F9', padx=10, pady=4)
    pie_hdr.pack(fill='x')
    lbl_pie_title = tk.Label(
        pie_hdr, text='Конструкция пирога: [W]',
        font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F1F5F9',
    )
    lbl_pie_title.pack(side='left')

    pie_body = tk.Frame(pie_drawer, bg='#FFFFFF', height=195)
    pie_body.pack(fill='x')
    pie_body.pack_propagate(False)

    pie_cv = tk.Canvas(pie_body, bg='#FFFFFF', highlightthickness=0, bd=0)
    pie_cv.pack(fill='both', expand=True, padx=8, pady=4)

    pie_open = {'open': True}

    def toggle_pie():
        pie_open['open'] = not pie_open['open']
        if pie_open['open']:
            btn_pie_tog.config(text='▴ Скрыть схему')
            pie_body.pack(fill='x')
        else:
            btn_pie_tog.config(text='▾ Показать схему')
            pie_body.pack_forget()

    btn_pie_tog = make_modern_btn(pie_hdr, '▴ Скрыть схему', toggle_pie, '#E2E8F0', '#CBD5E1', fg_col='#1E293B', padx=8, pady=2)
    btn_pie_tog.pack(side='right')
# --- Конец Блока 9 (из 26) ---
# ==============================================================================
# БЛОК 10 (из 26): Отрисовка поперечного и продольного разрезов пирога
# ==============================================================================
    def _hex_to_rgb(hx):
        hx = hx.lstrip('#')
        return tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4))

    def _blend_hex(c1, c2, t):
        r1, g1, b1 = _hex_to_rgb(c1)
        r2, g2, b2 = _hex_to_rgb(c2)
        return f'#{int(r1 + (r2 - r1) * t):02x}{int(g1 + (g2 - g1) * t):02x}{int(b1 + (b2 - b1) * t):02x}'

    def _draw_horiz_3d_seg(cv, x1, x2, cy, r, fill_c, hi_c, sh_c, out_c, end_c):
        for i in range(14):
            u0, u1 = -1.0 + 2.0 * (i / 14.0), -1.0 + 2.0 * ((i + 1) / 14.0)
            um = 0.5 * (u0 + u1)
            if um < -0.35:
                col_s = _blend_hex(fill_c, hi_c, (um + 1.0) / 0.65)
            elif um < 0.25:
                col_s = _blend_hex(hi_c, fill_c, (um + 0.35) / 0.60)
            else:
                col_s = _blend_hex(fill_c, sh_c, (um - 0.25) / 0.75)
            cv.create_rectangle(x1, cy + r * u0, x2, cy + r * u1, fill=col_s, outline='')
        cv.create_line(x1, cy - r, x2, cy - r, fill=out_c, width=1.2)
        cv.create_line(x1, cy + r, x2, cy + r, fill=out_c, width=1.2)
        cv.create_line(x1, cy - r, x1, cy + r, fill=out_c, width=1.2)
        rx = max(5, int(r * 0.32))
        cv.create_oval(x2 - rx, cy - r, x2 + rx, cy + r, fill=end_c, outline=out_c, width=1.3)

    def draw_pie_diagram(item):
        pie_cv.delete('all')
        w_cv = max(920, pie_cv.winfo_width())
        h_cv = max(195, pie_cv.winfo_height())

        code, purpose, mat_main, refl, supp, sound, vapor, prot, cladding, tag = item
        lbl_pie_title.config(text=f'Конструкция пирога: [{code}] — {purpose}')

        layers = []
        has_foil = (refl != '—')
        has_sound = (sound != '—')
        has_vapor = (vapor != '—')
        has_prot = (prot != '—')
        has_supp = (supp != '—')
        is_air_guard = ('Без утеплителя' in mat_main)

        if has_foil:
            layers.append(('1. Отражающий слой: Фольга (+ кабель обогрева)', '#F59E0B', '#FEF3C7', '#B45309', '#78350F', '#FDE68A', 6))
        if is_air_guard:
            layers.append(('1. Воздушный зазор (на опорных кольцах / каркасе)', '#E2E8F0', '#FFFFFF', '#CBD5E1', '#64748B', '#F8FAFC', 16))
        elif 'PIR' in mat_main:
            layers.append((f'{len(layers) + 1}. Основной слой: PIR / Пеностекло', '#38BDF8', '#BAE6FD', '#0284C7', '#075985', '#7DD3FC', 20))
        else:
            layers.append((f'{len(layers) + 1}. Основной слой: Минеральная вата', '#FBBF24', '#FEF08A', '#D97706', '#92400E', '#FDE68A', 20))
        if has_vapor:
            v_txt = 'Пароизоляционный барьер (обязательно)' if vapor == 'Требуется' else 'Пароизоляция (при T < 13,5 °C)'
            layers.append((f'{len(layers) + 1}. {v_txt}', '#0284C7', '#7DD3FC', '#0369A1', '#0C4A6E', '#38BDF8', 6))
        if has_prot:
            layers.append((f'{len(layers) + 1}. Предохранительный слой: ПСХТ (при T < 13,5 °C)', '#A78BFA', '#EDE9FE', '#7C3AED', '#4C1D95', '#DDD6FE', 6))
        if has_sound:
            layers.append((f'{len(layers) + 1}. Звукоизоляция: Войлок / демпфер', '#22C55E', '#BBF7D0', '#15803D', '#14532D', '#86EFAC', 7))
        layers.append((f'{len(layers) + 1}. Наружная облицовка: Металлический кожух', '#94A3B8', '#F1F5F9', '#475569', '#1E293B', '#CBD5E1', 6))

        cx, cy, r_pipe = 98, h_cv // 2 + 10, 18
        pie_cv.create_text(cx, 12, text='Поперечный разрез', font=('Segoe UI', 8, 'bold'), fill='#1E3A8A')

        radii = []
        r_cur = r_pipe
        for name_l, fill_c, hi_c, sh_c, out_c, end_c, thick_p in layers:
            r_cur += thick_p
            radii.append((r_cur, name_l, fill_c, hi_c, sh_c, out_c, end_c))

        r_max = radii[-1][0]
        pie_cv.create_oval(cx - r_max + 4, cy + r_max - 4, cx + r_max + 6, cy + r_max + 5, fill='#CBD5E1', outline='')
        for r_ring, _, fill_c, hi_c, sh_c, out_c, end_c in reversed(radii):
            pie_cv.create_oval(cx - r_ring, cy - r_ring, cx + r_ring, cy + r_ring, fill=fill_c, outline=out_c, width=1.3)
            pie_cv.create_arc(cx - r_ring + 2, cy - r_ring + 2, cx + r_ring - 2, cy + r_ring - 2, start=40, extent=100, style='arc', outline=hi_c, width=2)

        pie_cv.create_oval(cx - r_pipe, cy - r_pipe, cx + r_pipe, cy + r_pipe, fill='#475569', outline='#1E293B', width=1.8)
        pie_cv.create_oval(cx - 11, cy - 11, cx + 11, cy + 11, fill='#F8FAFC', outline='#334155', width=1.1)
        pie_cv.create_text(cx, cy, text='DN', font=('Segoe UI', 7, 'bold'), fill='#0F172A')
        if has_foil:
            pie_cv.create_oval(cx + r_pipe - 2, cy - 4, cx + r_pipe + 4, cy + 4, fill='#EF4444', outline='#7F1D1D', width=1.1)

        x_start, x_end_max = 198, 520
        pie_cv.create_text((x_start + x_end_max) // 2, 12, text='Продольный разрез', font=('Segoe UI', 8, 'bold'), fill='#1E3A8A')
        pie_cv.create_rectangle(x_start + 6, cy + r_max + 2, x_end_max - 10, cy + r_max + 8, fill='#CBD5E1', outline='')

        n_lay = len(radii)
        step_x = min(44, max(26, (x_end_max - x_start - 95) // max(1, n_lay)))
        for idx_rev in range(n_lay - 1, -1, -1):
            r_ring, _, fill_c, hi_c, sh_c, out_c, end_c = radii[idx_rev]
            seg_x2 = x_start + 52 + (n_lay - 1 - idx_rev) * step_x
            _draw_horiz_3d_seg(pie_cv, x_start, seg_x2, cy, r_ring, fill_c, hi_c, sh_c, out_c, end_c)
            lbl_x_num = seg_x2 - step_x // 2 if idx_rev < n_lay - 1 else x_start + 26
            pie_cv.create_text(lbl_x_num, cy - r_ring - 7, text=str(idx_rev + 1), font=('Segoe UI', 7, 'bold'), fill=out_c)

        _draw_horiz_3d_seg(pie_cv, x_start, x_end_max, cy, r_pipe, '#475569', '#94A3B8', '#1E293B', '#0F172A', '#64748B')
        rx_p = max(5, int(r_pipe * 0.32))
        pie_cv.create_oval(x_end_max - rx_p + 2, cy - 11, x_end_max + rx_p - 2, cy + 11, fill='#E2E8F0', outline='#1E293B', width=1)
        if has_foil:
            pie_cv.create_line(x_start + 2, cy - r_pipe - 1, x_end_max - 8, cy - r_pipe - 1, fill='#DC2626', width=3)
            pie_cv.create_line(x_start + 2, cy - r_pipe - 2, x_end_max - 8, cy - r_pipe - 2, fill='#FCA5A5', width=1)

        leg_x = 548
        step_y = min(22, max(17, (h_cv - 16) // (len(layers) + 1)))
        start_y = max(14, (h_cv - step_y * (len(layers) + 1)) // 2 + 6)
        pie_cv.create_rectangle(leg_x, start_y - 5, leg_x + 14, start_y + 5, fill='#475569', outline='#0F172A')
        pipe_note = '0. Стальная труба + греющий кабель (красная жила)' if has_foil else '0. Изолируемый трубопровод (стальная труба)'
        pie_cv.create_text(leg_x + 22, start_y, text=pipe_note, anchor='w', font=('Segoe UI', 8, 'bold'), fill='#334155')

        for idx_l, (r_ring, name_l, fill_c, hi_c, sh_c, out_c, end_c) in enumerate(radii, start=1):
            ly = start_y + idx_l * step_y
            pie_cv.create_rectangle(leg_x, ly - 5, leg_x + 14, ly + 5, fill=fill_c, outline=out_c, width=1.4)
            pie_cv.create_line(leg_x + 1, ly - 3, leg_x + 13, ly - 3, fill=hi_c, width=1.5)
            pie_cv.create_text(leg_x + 22, ly, text=name_l, anchor='w', font=('Segoe UI', 8, 'bold'), fill='#0F172A')

        supp_x = max(898, w_cv - 220)
        if supp_x + 210 <= w_cv:
            pie_cv.create_rectangle(supp_x, 14, w_cv - 8, h_cv - 12, fill='#F8FAFC', outline='#CBD5E1', width=1)
            pie_cv.create_text(supp_x + 10, 26, text='Опорные конструкции:', anchor='w', font=('Segoe UI', 8, 'bold'), fill='#1E3A8A')
            supp_desc = '• Требуются опорные кольца\n  (свыше DN250, шаг 950 мм)\n  или опорные скобы (≤80 мм).' if has_supp else '• Не требуются (жёсткий\n  утеплитель PIR / Пеностекло\n  держит нагрузку сам).'
            pie_cv.create_text(supp_x + 10, 44, text=supp_desc, anchor='nw', font=('Segoe UI', 8), fill='#334155')
# --- Конец Блока 10 (из 26) ---
# ==============================================================================
# БЛОК 11 (из 30): Таблица кодов изоляции и привязка клика к схеме пирога
# ==============================================================================
    tbl_outer = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tbl_outer.pack(fill='both', expand=True)

    col_specs = [
        ('Код', 52, 'center'),
        ('Назначение изоляции', 210, 'w'),
        ('Основной материал', 115, 'center'),
        ('Отражающий слой', 90, 'center'),
        ('Опорные констр.', 95, 'center'),
        ('Звукоизоляция', 145, 'w'),
        ('Пароизоляция', 110, 'center'),
        ('Предохранительный слой', 180, 'w'),
        ('Наружная облицовка', 155, 'w'),
    ]
    total_w_weight = sum(s[1] for s in col_specs)

    hdr_row_wrap = tk.Frame(tbl_outer, bg='#E6ECF3')
    hdr_row_wrap.pack(fill='x')
    hdr_frame = tk.Frame(hdr_row_wrap, bg='#E6ECF3', height=34)
    hdr_frame.pack(side='left', fill='x', expand=True)
    hdr_frame.pack_propagate(False)
    hdr_sb_spacer = tk.Frame(hdr_row_wrap, bg='#E6ECF3', width=16)
    hdr_sb_spacer.pack(side='right', fill='y')

    hdr_boxes = []
    hdr_labels = []
    for c_idx, (h_txt, w_px, _) in enumerate(col_specs):
        cell_h = tk.Frame(hdr_frame, bg='#E6ECF3', highlightbackground='#CBD5E1', highlightthickness=1, width=w_px)
        cell_h.pack(side='left', fill='y')
        cell_h.pack_propagate(False)
        lbl_h = tk.Label(
            cell_h, text=h_txt, font=('Segoe UI', 8, 'bold'),
            fg='#1E293B', bg='#E6ECF3', justify='center', wraplength=max(30, w_px - 8),
        )
        lbl_h.pack(fill='both', expand=True, padx=3, pady=3)
        hdr_boxes.append(cell_h)
        hdr_labels.append(lbl_h)

    body_wrap = tk.Frame(tbl_outer, bg='#FFFFFF')
    body_wrap.pack(fill='both', expand=True)

    cv = tk.Canvas(body_wrap, bg='#FFFFFF', highlightthickness=0, bd=0)
    sb = ttk.Scrollbar(body_wrap, orient='vertical', command=cv.yview)
    cv.configure(yscrollcommand=sb.set)
    sb.pack(side='right', fill='y')
    cv.pack(side='left', fill='both', expand=True)

    inner_tbl = tk.Frame(cv, bg='#FFFFFF')
    win_id = cv.create_window((0, 0), window=inner_tbl, anchor='nw')

    tag_styles = {
        'cold': ('#E0F2FE', '#0C4A6E'),
        'hot': ('#FEF3C7', '#78350F'),
        'acoustic': ('#DCFCE7', '#14532D'),
        'safety': ('#F1F5F9', '#1E293B'),
    }

    row_frames = []
    row_cell_boxes = []
    row_cell_labels = []
    selected_idx = {'idx': 0}

    def select_code_row(idx):
        prev_i = selected_idx['idx']
        if 0 <= prev_i < len(row_cell_boxes):
            for cb in row_cell_boxes[prev_i]:
                cb.config(highlightbackground='#CBD5E1', highlightthickness=1)
        selected_idx['idx'] = idx
        if 0 <= idx < len(row_cell_boxes):
            for cb in row_cell_boxes[idx]:
                cb.config(highlightbackground='#2563EB', highlightthickness=2)
            draw_pie_diagram(INSULATION_CODES_DATA[idx])

    for r_idx, item in enumerate(INSULATION_CODES_DATA):
        bg_c, fg_c = tag_styles.get(item[9], ('#FFFFFF', '#0F172A'))
        rf = tk.Frame(inner_tbl, bg=bg_c, cursor='hand2')
        rf.pack(fill='x')
        boxes_in_row = []
        labels_in_row = []
        for c_idx, (_, w_px, anc) in enumerate(col_specs):
            c_box = tk.Frame(rf, bg=bg_c, highlightbackground='#CBD5E1', highlightthickness=1, width=w_px, cursor='hand2')
            c_box.pack(side='left', fill='y')
            c_box.pack_propagate(False)
            fnt_c = ('Segoe UI', 8, 'bold') if c_idx == 0 else ('Segoe UI', 8)
            lbl_c = tk.Label(
                c_box, text=item[c_idx], font=fnt_c, fg=fg_c, bg=bg_c,
                anchor=anc, justify='center' if anc == 'center' else 'left',
                wraplength=max(30, w_px - 10), cursor='hand2',
            )
            lbl_c.pack(fill='both', expand=True, padx=4, pady=4)
            for w_click in (c_box, lbl_c):
                w_click.bind('<Button-1>', lambda e, ri=r_idx: select_code_row(ri))
            boxes_in_row.append(c_box)
            labels_in_row.append(lbl_c)
        row_frames.append(rf)
        row_cell_boxes.append(boxes_in_row)
        row_cell_labels.append(labels_in_row)

    def _sync_all_widths(avail_w):
        if avail_w <= 60:
            return
        cv.itemconfig(win_id, width=avail_w)
        sb_w = max(14, sb.winfo_width())
        hdr_sb_spacer.config(width=sb_w)

        widths = []
        used = 0
        for i, (_, w_px, _) in enumerate(col_specs):
            if i == len(col_specs) - 1:
                cw = max(45, avail_w - used)
            else:
                cw = max(40, int(round(avail_w * (w_px / float(total_w_weight)))))
                used += cw
            widths.append(cw)

        for ci, cw in enumerate(widths):
            hdr_boxes[ci].config(width=cw)
            hdr_labels[ci].config(wraplength=max(28, cw - 8))

        for rf, b_list, l_list in zip(row_frames, row_cell_boxes, row_cell_labels):
            max_h = 26
            for ci, cw in enumerate(widths):
                b_list[ci].config(width=cw)
                l_list[ci].config(wraplength=max(28, cw - 10))
                req_h = l_list[ci].winfo_reqheight() + 8
                if req_h > max_h:
                    max_h = req_h
            rf.config(height=max_h)
            rf.pack_propagate(False)

        inner_tbl.update_idletasks()
        cv.configure(scrollregion=cv.bbox('all'))

    def _on_codes_wheel(e):
        if cv.winfo_exists():
            cv.yview_scroll(int(-1 * (e.delta / 120)), 'units')

    cv.bind('<Configure>', lambda e: _sync_all_widths(e.width))
    pie_cv.bind('<Configure>', lambda e: draw_pie_diagram(INSULATION_CODES_DATA[selected_idx['idx']]))
    tbl_outer.bind('<Enter>', lambda e: cv.bind_all('<MouseWheel>', _on_codes_wheel))
    tbl_outer.bind('<Leave>', lambda e: cv.unbind_all('<MouseWheel>'))
    cv.bind('<Destroy>', lambda e: cv.unbind_all('<MouseWheel>'))

    pie_cv.after(60, lambda: select_code_row(0))
# --- Конец Блока 11 (из 30) ---
# ==============================================================================
# БЛОК 12А (из 30): Данные справочника «Каталог материалов» (позиции 1–6)
# ==============================================================================
MATERIALS_CATALOG_DATA = [
    {
        'id': 'mw_cyl',
        'name': '1. Цилиндры минераловатные (скорлупы)',
        'tag': 'Теплоизоляция трубопроводов',
        'temp': 'от -180 °C до +650 °C',
        'unit': 'м.п. / м³',
        'photos': [
            ('Цилиндры минераловатные', 'Цилиндры.jpg'),
        ],
        'desc': (
            'Назначение: тепловая изоляция прямых участков трубопроводов (преимущественно до DN300–400) '
            'для снижения теплопотерь, защиты персонала и предотвращения замерзания.\n\n'
            'Особенности: жёсткие формованные полуцилиндры и сегменты из базальтовой ваты с продольным '
            'тепловым замком (могут выпускаться кашированными алюминиевой фольгой). Обеспечивают высокую '
            'скорость монтажа, точную геометрию и плотное прилегание в 1–2 слоя с разбежкой швов.'
        ),
    },
    {
        'id': 'mw_mat',
        'name': '2. Маты минераловатные (прошивные и ламельные)',
        'tag': 'Теплоизоляция крупных DN и аппаратов',
        'temp': 'от -180 °C до +700 °C',
        'unit': 'м² / м³',
        'photos': [
            ('Маты минераловатные', 'Маты минераловатные.jpg'),
        ],
        'desc': (
            'Назначение: тепло- и звукоизоляция трубопроводов средних и больших диаметров, отводов, '
            'резервуаров, ёмкостей, котлов и технологического оборудования сложной формы.\n\n'
            'Особенности: гибкие рулонные изделия, прошитые стеклонитью или стальной проволокой '
            '(часто на металлической сетке или фольгированной обкладке). Монтируются с разбежкой швов '
            'и фиксацией бандажами или на приварных штырях.'
        ),
    },
    {
        'id': 'supp_struct',
        'name': '3. Опорные конструкции (кольца, скобы, штыри)',
        'tag': 'Несущие и разгрузочные элементы',
        'temp': 'Углеродистая / нержавеющая сталь',
        'unit': 'шт. / компл.',
        'photos': [
            ('Опорные кольца', 'Опорные кольца.jpg'),
            ('Разгружающие кольца', 'опорные кольца разгружающие.png'),
            ('Стяжной бандаж', 'опорные кольца стяжной бандаж.png'),
            ('П-образные скобы', 'п-образные скобы.png'),
            ('Приварные штыри', 'штыри.png'),
        ],
        'desc': (
            'Назначение: восприятие собственного веса утеплителя и металлического кожуха, предотвращение '
            'провисания и сползания теплоизоляции, а также фиксация матов на плоских и криволинейных стенках.\n\n'
            'Состав узлов:\n'
            '• Опорные и разгружающие кольца (со стяжным бандажом) — устанавливаются на трубах свыше DN250 '
            '(шаг 950 мм на горизонтальных и 3–4 м на вертикальных участках).\n'
            '• П-образные опорные скобы — применяются на трубах от Ø108 мм при толщине изоляции ≤80 мм.\n'
            '• Штыри (приварные / самоклеящиеся с шайбами) — для крепления матов на аппаратах, резервуарах и плоских поверхностях.'
        ),
    },
    {
        'id': 'metal_clad',
        'name': '4. Покровный слой (металлические кожухи)',
        'tag': 'Наружная защитная оболочка',
        'temp': 'Все температурные режимы',
        'unit': 'м² (листы / готовые картины)',
        'photos': [
            ('Кожухи покровного слоя', 'кожухи.jpg'),
        ],
        'desc': (
            'Назначение: защита теплоизоляционного слоя от атмосферных осадков, ветровой нагрузки, '
            'ультрафиолета, агрессивных сред и механических повреждений.\n\n'
            'Особенности: вальцованные обечайки (картины), отводы и короба из листового металла толщиной '
            '0,5–1,0 мм (алюминий, оцинкованная или нержавеющая сталь) с прокаткой зигов жёсткости и '
            'установкой с нахлёстом 30–50 мм по стоку воды.'
        ),
    },
    {
        'id': 'fiberglass',
        'name': '5. Стеклопластик (рулонный / формованный)',
        'tag': 'Неметаллический покровный слой',
        'temp': 'от -40 °C до +150 °C',
        'unit': 'м² (рулоны)',
        'photos': [
            ('Стеклопластик рулонный', 'Стеклопластик.jpg'),
        ],
        'desc': (
            'Назначение: защитно-покровный слой теплоизоляции трубопроводов и оборудования, '
            'расположенных преимущественно внутри помещений, тоннелей и проходных каналов.\n\n'
            'Особенности: гибкий водонепроницаемый и трудногорючий рулонный материал на основе стеклоткани '
            'и полимерных связующих (марки РСТ и аналоги). Не подвержен коррозии, легко кроится и крепится '
            'бандажной лентой или саморезами.'
        ),
    },
    {
        'id': 'aerogel',
        'name': '6. Аэрогель (гибкие теплоизоляционные маты)',
        'tag': 'Сверхтонкая высокоэффективная изоляция',
        'temp': 'от -200 °C до +650 °C',
        'unit': 'м² / м³',
        'photos': [
            ('Аэрогель в рулонах', 'Аэрогель.jpg'),
        ],
        'desc': (
            'Назначение: тепло- и криогенная изоляция трубопроводов и оборудования в условиях острой '
            'стеснённости, на сложных фасонных узлах и при повышенных требованиях к минимальной толщине изоляции.\n\n'
            'Особенности: нанопористый гидрофобный материал на основе диоксида кремния (толщина рулона 5–10 мм) '
            'с рекордно низкой теплопроводностью (в 2–3 раза ниже минваты), позволяющий существенно уменьшить '
            'наружные габариты изолированного трубопровода.'
        ),
    },
]
# --- Конец Блока 12А (из 30) ---
# ==============================================================================
# БЛОК 12Б (из 30): Данные справочника «Каталог материалов» (позиции 7–12)
# ==============================================================================
MATERIALS_CATALOG_DATA.extend([
    {
        'id': 'damper',
        'name': '7. Демпферный / звукоизоляционный слой',
        'tag': 'Акустическая и виброзащита',
        'temp': 'от -60 °C до +250 °C',
        'unit': 'м²',
        'photos': [
            ('Демпферный материал', 'Демпфер.jpg'),
        ],
        'desc': (
            'Назначение: снижение структурного и аэродинамического шума от трубопроводов с высокой скоростью '
            'потока среды (коды изоляции WS, WSE, S, CS, CSE), а также компенсация температурных деформаций.\n\n'
            'Особенности: упругий войлочный, вспененный или эластичный полимерный мат/мембрана, устанавливаемый '
            'между основным слоем утеплителя и металлическим кожухом для развязки вибраций и гашения звуковых волн.'
        ),
    },
    {
        'id': 'vapor',
        'name': '8. Пароизоляция (барьерный слой)',
        'tag': 'Защита от конденсата и влаги',
        'temp': 'от -60 °C до +100 °C',
        'unit': 'м² / м.п. (лента)',
        'photos': [
            ('Пароизоляционный слой', 'пароизоляция.jpg'),
        ],
        'desc': (
            'Назначение: предотвращение диффузии водяного пара из окружающего воздуха в толщу утеплителя, '
            'образования конденсата и обмерзания на холодных и криогенных трубопроводах (коды C, CS, CW).\n\n'
            'Особенности: многослойная паронепроницаемая фольгированная плёнка / мембрана или мастичное покрытие '
            'с обязательной герметичной проклейкой всех продольных, кольцевых швов и примыканий алюминиевой лентой.'
        ),
    },
    {
        'id': 'pir',
        'name': '9. PIR (пенополиизоцианурат)',
        'tag': 'Холодная и криогенная изоляция',
        'temp': 'от -180 °C до +120 °C',
        'unit': 'м.п. / м³',
        'photos': [
            ('Сегменты и скорлупы PIR', 'pir.jpg'),
        ],
        'desc': (
            'Назначение: теплоизоляция трубопроводов и аппаратов с отрицательными и переменными температурами '
            '(холодоснабжение, сжиженные газы, технологические линии кодов C, CW).\n\n'
            'Особенности: жёсткие формованные скорлупы и сегменты с закрытой ячеистой структурой (>95% закрытых пор), '
            'низкой теплопроводностью и минимальным водопоглощением. Монтируются со смещением швов и пароизоляцией.'
        ),
    },
    {
        'id': 'foam_glass',
        'name': '10. Пеностекло (Cellular Glass)',
        'tag': 'Криогенная, подземная и негорючая изоляция',
        'temp': 'от -260 °C до +430 °C',
        'unit': 'м.п. / м³',
        'photos': [
            ('Изделия из пеностекла', 'пеностекло.jpg'),
        ],
        'desc': (
            'Назначение: теплоизоляция криогенных линий, подземных трубопроводов (код WUE), объектов с высокими '
            'требованиями по пожарной безопасности (НГ) и повышенной механической нагрузкой.\n\n'
            'Особенности: абсолютно паро- и водонепроницаемый ячеистый материал из вспененного стекла. '
            'Не горит, не деформируется под нагрузкой, не впитывает влагу и углеводороды.'
        ),
    },
    {
        'id': 'foil',
        'name': '11. Фольга алюминиевая (отражающий слой)',
        'tag': 'Теплораспределение при электрообогреве',
        'temp': 'до +500 °C',
        'unit': 'м² (рулоны / лента)',
        'photos': [
            ('Фольга (отражающий слой)', 'Фольга (отражающий слой).png'),
        ],
        'desc': (
            'Назначение: равномерное распределение тепла от греющего кабеля по поверхности трубы/оборудования '
            'и предотвращение локального перегрева утеплителя на линиях с электрообогревом (коды WE, WEI, HOE, CEP, CWE).\n\n'
            'Особенности: техническая алюминиевая фольга (обычно толщиной 50–100 мкм) или самоклеящаяся алюминиевая лента, '
            'укладываемая поверх греющего кабеля перед монтажом основного слоя теплоизоляции.'
        ),
    },
    {
        'id': 'fasteners',
        'name': '12. Крепёжные элементы (замки-защёлки, пряжки)',
        'tag': 'Фиксация кожухов и бандажей',
        'temp': 'Оцинкованная / нержавеющая сталь',
        'unit': 'шт. / компл.',
        'photos': [
            ('Замок-защёлка (лягушка)', 'замок защелка.png'),
            ('Пряжки бандажные', 'пряжки бандажные.png'),
        ],
        'desc': (
            'Назначение: надёжная стяжка и фиксация металлических кожухов, бандажных лент и съёмных коробов '
            'на фланцевых соединениях и запорной арматуре (ФС и ЗРА).\n\n'
            'Состав элементов:\n'
            '• Замки-защёлки («лягушки») — обеспечивают быстрое многократное открывание и закрывание съёмных коробов '
            'ФС/ЗРА при техническом обслуживании и ревизии.\n'
            '• Пряжки бандажные — применяются для натяжения и замковой фиксации стальной/алюминиевой бандажной ленты.'
        ),
    },
])
# --- Конец Блока 12Б (из 30) ---
# ==============================================================================
# БЛОК 13 (из 30): Поиск и отрисовка фото для «Каталога материалов»
# ==============================================================================
def _find_catalog_photo_path(filename):
    if not filename:
        return None
    meipass_dir = getattr(sys, '_MEIPASS', None)
    base_dir = os.path.dirname(os.path.abspath(__file__)) if '__file__' in globals() else os.getcwd()
    search_dirs = [d for d in (
        os.path.join(meipass_dir, 'Каталог материалов фото') if meipass_dir else None,
        r'D:\17200\Работа\2. ПТУ\0. Нормативы для расчёта\В этом файле корректируем\Программа\Каталог материалов фото',
        os.path.join(base_dir, 'Каталог материалов фото'),
    ) if d]

    stem, _ = os.path.splitext(filename)
    for folder in search_dirs:
        if not os.path.isdir(folder):
            continue
        exact_path = os.path.join(folder, filename)
        if os.path.exists(exact_path):
            return exact_path
        for ext in ('.jpg', '.jpeg', '.png', '.webp', '.bmp'):
            alt_path = os.path.join(folder, stem + ext)
            if os.path.exists(alt_path):
                return alt_path
    return None


def _render_catalog_photo(cv, photo_entry, img_holder):
    cv.delete('all')
    w = max(360, cv.winfo_width())
    h = max(210, cv.winfo_height())
    caption, filename = photo_entry

    img_path = _find_catalog_photo_path(filename)
    if img_path:
        try:
            pil_im = Image.open(img_path)
            max_w = max(120, w - 20)
            max_h = max(120, h - 20)
            ratio = min(max_w / float(pil_im.width), max_h / float(pil_im.height))
            new_w = max(1, int(pil_im.width * ratio))
            new_h = max(1, int(pil_im.height * ratio))
            pil_resized = pil_im.resize((new_w, new_h), Image.Resampling.LANCZOS)
            tk_im = ImageTk.PhotoImage(pil_resized)
            img_holder['tk_img'] = tk_im
            cv.create_image(w // 2, h // 2, image=tk_im, anchor='center')
            return True, os.path.basename(img_path)
        except Exception:
            pass

    img_holder['tk_img'] = None
    cv.create_rectangle(24, 24, w - 24, h - 24, fill='#F1F5F9', outline='#CBD5E1', dash=(4, 4), width=1.5)
    cv.create_text(
        w // 2, h // 2 - 10,
        text=f'Изображение «{caption}»',
        font=('Segoe UI', 10, 'bold'), fill='#475569',
    )
    cv.create_text(
        w // 2, h // 2 + 14,
        text=f'Ожидаемый файл: Каталог материалов фото\\{filename}',
        font=('Segoe UI', 8), fill='#64748B',
    )
    return False, filename
# --- Конец Блока 13 (из 30) ---
# ==============================================================================
# БЛОК 14 (из 30): Окно справочника «Каталог материалов и комплектующих»
# ==============================================================================
def build_materials_catalog_view(parent):
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=14, pady=10)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    info_box = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=12, pady=7)
    info_box.pack(fill='x', pady=(0, 8))
    tk.Label(
        info_box,
        text='Каталог основных теплоизоляционных, покровных, опорных и крепёжных материалов (выберите позицию слева):',
        font=('Segoe UI', 9, 'bold'), fg='#1E3A8A', bg='#EFF6FF', anchor='w',
    ).pack(fill='x')

    body = tk.Frame(card, bg='#F5F8FC')
    body.pack(fill='both', expand=True)

    # --- Левая панель со списком (жёстко прижата к верху, без пустых отступов) ---
    left_list = tk.Frame(body, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1, width=345)
    left_list.pack(side='left', fill='y', padx=(0, 10))
    left_list.pack_propagate(False)

    # --- Правая карточка с фото, переключателем ракурсов и описанием ---
    right_detail = tk.Frame(body, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1, padx=14, pady=10)
    right_detail.pack(side='left', fill='both', expand=True)

    lbl_m_title = tk.Label(right_detail, text='', font=('Segoe UI', 12, 'bold'), fg='#0F172A', bg='#FFFFFF', anchor='w')
    lbl_m_title.pack(fill='x', pady=(0, 6))

    badges_row = tk.Frame(right_detail, bg='#FFFFFF')
    badges_row.pack(fill='x', pady=(0, 6))
    lbl_badge_tag = tk.Label(badges_row, text='', font=('Segoe UI', 8, 'bold'), bg='#DBEAFE', fg='#1E40AF', padx=8, pady=3)
    lbl_badge_tag.pack(side='left', padx=(0, 6))
    lbl_badge_temp = tk.Label(badges_row, text='', font=('Segoe UI', 8, 'bold'), bg='#FEF3C7', fg='#92400E', padx=8, pady=3)
    lbl_badge_temp.pack(side='left', padx=(0, 6))
    lbl_badge_unit = tk.Label(badges_row, text='', font=('Segoe UI', 8, 'bold'), bg='#DCFCE7', fg='#166534', padx=8, pady=3)
    lbl_badge_unit.pack(side='left')

    # Панель переключения фото (показывается, когда у позиции 2 и более фото)
    gallery_bar = tk.Frame(right_detail, bg='#F1F5F9', highlightbackground='#CBD5E1', highlightthickness=1, padx=6, pady=4)
    gallery_btns_box = tk.Frame(gallery_bar, bg='#F1F5F9')
    gallery_btns_box.pack(side='left', fill='x', expand=True)

    cv_wrap = tk.Frame(right_detail, bg='#F8FAFC', highlightbackground='#E2E8F0', highlightthickness=1, height=370)
    cv_wrap.pack(fill='x', pady=(0, 6))
    cv_wrap.pack_propagate(False)
    mat_cv = tk.Canvas(cv_wrap, bg='#F8FAFC', highlightthickness=0, bd=0)
    mat_cv.pack(fill='both', expand=True)

    lbl_photo_cap = tk.Label(right_detail, text='', font=('Segoe UI', 8, 'bold'), fg='#475569', bg='#FFFFFF', anchor='center')
    lbl_photo_cap.pack(fill='x', pady=(0, 6))

    desc_box = tk.Frame(right_detail, bg='#F8FAFC', highlightbackground='#E2E8F0', highlightthickness=1, padx=12, pady=10)
    desc_box.pack(fill='both', expand=True)
    tk.Label(desc_box, text='Назначение и особенности применения:', font=('Segoe UI', 9, 'bold'), fg='#1E3A8A', bg='#F8FAFC', anchor='w').pack(fill='x', pady=(0, 4))
    lbl_m_desc = tk.Label(desc_box, text='', font=('Segoe UI', 9), fg='#1E293B', bg='#F8FAFC', justify='left', anchor='nw', wraplength=540)
    lbl_m_desc.pack(fill='both', expand=True)
    desc_box.bind('<Configure>', lambda e: lbl_m_desc.config(wraplength=max(260, e.width - 28)))

    sel_state = {'idx': 0, 'photo_idx': 0, 'tk_img': None}
    item_widgets = []

    def redraw_current_photo():
        item = MATERIALS_CATALOG_DATA[sel_state['idx']]
        photos = item['photos']
        p_idx = max(0, min(sel_state['photo_idx'], len(photos) - 1))
        sel_state['photo_idx'] = p_idx
        cap_txt, _ = photos[p_idx]
        ok, fname = _render_catalog_photo(mat_cv, photos[p_idx], sel_state)
        if len(photos) > 1:
            lbl_photo_cap.config(text=f'Фото {p_idx + 1} из {len(photos)}: {cap_txt}' + ('' if ok else f' (нет файла {fname})'))
        else:
            lbl_photo_cap.config(text=cap_txt if ok else f'{cap_txt} — не найден файл {fname}')

    def select_photo_tab(p_idx):
        sel_state['photo_idx'] = p_idx
        item = MATERIALS_CATALOG_DATA[sel_state['idx']]
        photos = item['photos']
        for w in gallery_btns_box.winfo_children():
            w.destroy()
        if len(photos) > 1:
            gallery_bar.pack(before=cv_wrap, fill='x', pady=(0, 5))
            make_modern_btn(
                gallery_btns_box, '◀',
                lambda: select_photo_tab((sel_state['photo_idx'] - 1) % len(photos)),
                '#E2E8F0', '#CBD5E1', fg_col='#0F172A', padx=7, pady=2,
            ).pack(side='left', padx=(0, 4))
            for i_p, (cap_p, _) in enumerate(photos):
                is_act = (i_p == p_idx)
                b_p = tk.Button(
                    gallery_btns_box, text=cap_p,
                    command=lambda k=i_p: select_photo_tab(k),
                    font=('Segoe UI', 8, 'bold'), relief='flat', bd=0, padx=7, pady=2, cursor='hand2',
                    bg='#1D4ED8' if is_act else '#FFFFFF',
                    fg='#FFFFFF' if is_act else '#1E293B',
                )
                b_p.pack(side='left', padx=2)
            make_modern_btn(
                gallery_btns_box, '▶',
                lambda: select_photo_tab((sel_state['photo_idx'] + 1) % len(photos)),
                '#E2E8F0', '#CBD5E1', fg_col='#0F172A', padx=7, pady=2,
            ).pack(side='right', padx=(4, 0))
        else:
            gallery_bar.pack_forget()
        redraw_current_photo()

    def select_mat(idx):
        prev_i = sel_state['idx']
        if 0 <= prev_i < len(item_widgets):
            r_w, l_w = item_widgets[prev_i]
            r_w.config(bg='#FFFFFF')
            l_w.config(bg='#FFFFFF', fg='#1E293B')
        sel_state['idx'] = idx
        sel_state['photo_idx'] = 0
        r_w, l_w = item_widgets[idx]
        r_w.config(bg='#DCEAFE')
        l_w.config(bg='#DCEAFE', fg='#1E3A8A')

        item = MATERIALS_CATALOG_DATA[idx]
        lbl_m_title.config(text=item['name'])
        lbl_badge_tag.config(text=f"Группа: {item['tag']}")
        lbl_badge_temp.config(text=f"Температура: {item['temp']}")
        lbl_badge_unit.config(text=f"Ед. изм.: {item['unit']}")
        lbl_m_desc.config(text=item['desc'])
        select_photo_tab(0)

    for i, item in enumerate(MATERIALS_CATALOG_DATA):
        row_f = tk.Frame(left_list, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, cursor='hand2')
        row_f.pack(side='top', fill='x', padx=6, pady=(6 if i == 0 else 2, 1))
        lbl_f = tk.Label(row_f, text=item['name'], font=('Segoe UI', 8, 'bold'), fg='#1E293B', bg='#FFFFFF', anchor='w', padx=9, pady=5, cursor='hand2', wraplength=310, justify='left')
        lbl_f.pack(fill='x')
        for w_c in (row_f, lbl_f):
            w_c.bind('<Button-1>', lambda e, idx_m=i: select_mat(idx_m))
        item_widgets.append((row_f, lbl_f))

    mat_cv.bind('<Configure>', lambda e: redraw_current_photo())
    mat_cv.after(60, lambda: select_mat(0))
# --- Конец Блока 14 (из 30) ---
# ==============================================================================
# БЛОК 15 (из 28): Конструктивные узлы — 3D-схемы Отвода и Фланцевого короба
# ==============================================================================
def _draw_node_elbow_3d(cv, w, h):
    cx, cy = w // 2 - 40, h // 2 + 25
    r_arc = 115
    pipe_half = 34
    seg_colors = [('#94A3B8', '#CBD5E1'), ('#CBD5E1', '#F1F5F9'), ('#94A3B8', '#CBD5E1'), ('#CBD5E1', '#F1F5F9')]

    for s_idx in range(4):
        a0 = 90 + s_idx * 22.5
        a1 = a0 + 22.5
        pts_outer = []
        pts_inner = []
        for k in range(7):
            ang = math.radians(a0 + (a1 - a0) * (k / 6.0))
            pts_outer.extend([cx + (r_arc + pipe_half) * math.cos(ang), cy - (r_arc + pipe_half) * math.sin(ang)])
        for k in range(6, -1, -1):
            ang = math.radians(a0 + (a1 - a0) * (k / 6.0))
            pts_inner.extend([cx + (r_arc - pipe_half) * math.cos(ang), cy - (r_arc - pipe_half) * math.sin(ang)])
        cv.create_polygon(pts_outer + pts_inner, fill=seg_colors[s_idx][0], outline='#1E293B', width=1.6)
        ang_seam = math.radians(a1)
        x_in = cx + (r_arc - pipe_half) * math.cos(ang_seam)
        y_in = cy - (r_arc - pipe_half) * math.sin(ang_seam)
        x_out = cx + (r_arc + pipe_half) * math.cos(ang_seam)
        y_out = cy - (r_arc + pipe_half) * math.sin(ang_seam)
        cv.create_line(x_in, y_in, x_out, y_out, fill='#0F172A', width=2.5)

    cv.create_rectangle(cx - r_arc - pipe_half, cy, cx - r_arc + pipe_half, cy + 28, fill='#FBBF24', outline='#92400E', width=1.5)
    cv.create_rectangle(cx - r_arc - 18, cy + 28, cx - r_arc + 18, cy + 52, fill='#475569', outline='#0F172A', width=1.5)

    lx = cx + 65
    cv.create_text(lx, 36, text='Узел 1. Изоляция крутоизогнутого отвода 90°:', anchor='w', font=('Segoe UI', 9, 'bold'), fill='#1E3A8A')
    notes = [
        '1. Теплоизоляционный слой: сегменты цилиндров (с «заусовкой»)\n   или обертывание матами (длина дуги L = π · 1,5·DN / 2).',
        '2. Покровный слой: 4–6 металлических лепестков («рыбья чешуя»)\n   с нахлёстом 30–50 мм по стоку воды и прокаткой зигов.',
        '3. Крепление: бандажные ленты с пряжками и саморезы по швам.',
    ]
    for idx_n, txt_n in enumerate(notes):
        cv.create_text(lx, 62 + idx_n * 46, text=txt_n, anchor='nw', font=('Segoe UI', 8), fill='#1E293B')


def _draw_node_flange_3d(cv, w, h):
    cx, cy = w // 2 - 120, h // 2 + 12
    cv.create_rectangle(cx - 140, cy - 22, cx + 140, cy + 22, fill='#475569', outline='#0F172A', width=1.5)
    cv.create_rectangle(cx - 135, cy - 42, cx - 68, cy + 42, fill='#94A3B8', outline='#1E293B', width=1.5)
    cv.create_rectangle(cx + 68, cy - 42, cx + 135, cy + 42, fill='#94A3B8', outline='#1E293B', width=1.5)
    cv.create_rectangle(cx - 14, cy - 44, cx - 3, cy + 44, fill='#334155', outline='#0F172A', width=1.3)
    cv.create_rectangle(cx + 3, cy - 44, cx + 14, cy + 44, fill='#334155', outline='#0F172A', width=1.3)
    cv.create_rectangle(cx - 56, cy - 68, cx + 56, cy + 68, fill='#E2E8F0', outline='#1E293B', width=2)
    cv.create_rectangle(cx - 50, cy - 62, cx + 50, cy - 48, fill='#FBBF24', outline='#B45309', width=1)
    cv.create_rectangle(cx - 50, cy + 48, cx + 50, cy + 62, fill='#FBBF24', outline='#B45309', width=1)
    for zx in (cx - 28, cx + 28):
        cv.create_rectangle(zx - 6, cy - 8, zx + 6, cy + 8, fill='#F97316', outline='#9A3412', width=1.2)

    lx = cx + 165
    cv.create_text(lx, 36, text='Узел 2. Съёмный короб фланцевого соединения (ФС):', anchor='w', font=('Segoe UI', 9, 'bold'), fill='#1E3A8A')
    notes = [
        '1. Короб выполняется съёмным на замках-лягушках для доступа\n   к болтовым соединениям фланцев при ревизии.',
        '2. Между торцами изоляции трубы и коробом оставляется зазор\n   для выемки шпилек без демонтажа основной изоляции.',
        '3. Внутри короба закладывается утеплитель той же толщины,\n   что и на основном трубопроводе (с обшивкой изнутри).',
    ]
    for idx_n, txt_n in enumerate(notes):
        cv.create_text(lx, 62 + idx_n * 46, text=txt_n, anchor='nw', font=('Segoe UI', 8), fill='#1E293B')
# --- Конец Блока 15 (из 28) ---
# ==============================================================================
# БЛОК 16 (из 28): Конструктивные узлы — ЗРА, опорное кольцо и окно раздела
# ==============================================================================
def _draw_node_valve_3d(cv, w, h):
    cx, cy = w // 2 - 120, h // 2 + 22
    cv.create_rectangle(cx - 140, cy - 20, cx + 140, cy + 20, fill='#475569', outline='#0F172A', width=1.5)
    cv.create_rectangle(cx - 135, cy - 38, cx - 76, cy + 38, fill='#94A3B8', outline='#1E293B', width=1.5)
    cv.create_rectangle(cx + 76, cy - 38, cx + 135, cy + 38, fill='#94A3B8', outline='#1E293B', width=1.5)

    cv.create_rectangle(cx - 66, cy - 64, cx + 66, cy + 64, fill='#CBD5E1', outline='#1E293B', width=2)
    cv.create_rectangle(cx - 58, cy - 56, cx + 58, cy - 42, fill='#FBBF24', outline='#B45309', width=1)
    cv.create_rectangle(cx - 12, cy - 92, cx + 12, cy - 64, fill='#64748B', outline='#0F172A', width=1.5)
    cv.create_line(cx - 32, cy - 92, cx + 32, cy - 92, fill='#DC2626', width=4)
    for zx in (cx - 35, cx + 35):
        cv.create_rectangle(zx - 6, cy - 7, zx + 6, cy + 7, fill='#F97316', outline='#9A3412', width=1.2)

    lx = cx + 165
    cv.create_text(lx, 36, text='Узел 3. Изоляция запорной арматуры (ЗРА):', anchor='w', font=('Segoe UI', 9, 'bold'), fill='#1E3A8A')
    notes = [
        '1. Корпус арматуры и ответные фланцы закрываются разборным\n   металлическим коробом или съёмным термочехлом.',
        '2. В верхней крышке короба выполняется герметизированный\n   вырез под бугель / шток задвижки (штурвал остаётся снаружи).',
        '3. Габариты в расчётах приняты по строительным длинам ГОСТ 3706\n   и наружному диаметру фланцев PN16 по ГОСТ 33259.',
    ]
    for idx_n, txt_n in enumerate(notes):
        cv.create_text(lx, 62 + idx_n * 46, text=txt_n, anchor='nw', font=('Segoe UI', 8), fill='#1E293B')


def _draw_node_vertical_3d(cv, w, h):
    cx, cy = w // 2 - 120, h // 2 + 8
    cv.create_rectangle(cx - 22, cy - 95, cx + 22, cy + 95, fill='#475569', outline='#0F172A', width=1.6)
    cv.create_rectangle(cx - 56, cy - 90, cx + 56, cy + 90, fill='#FBBF24', outline='#92400E', width=1.4)
    cv.create_rectangle(cx - 64, cy - 90, cx + 64, cy - 6, fill='#94A3B8', outline='#1E293B', width=1.5)
    cv.create_rectangle(cx - 64, cy + 6, cx + 64, cy + 90, fill='#94A3B8', outline='#1E293B', width=1.5)
    cv.create_rectangle(cx - 58, cy - 5, cx + 58, cy + 5, fill='#1E293B', outline='#0F172A', width=1.5)

    lx = cx + 115
    cv.create_text(lx, 36, text='Узел 4. Вертикальный участок (опорное кольцо):', anchor='w', font=('Segoe UI', 9, 'bold'), fill='#1E3A8A')
    notes = [
        '1. На вертикальных трубопроводах устанавливаются опорные кольца\n   с шагом 3–4 м, воспринимающие вес утеплителя и кожуха.',
        '2. Кожухи монтируются снизу вверх с нахлёстом верхнего звена\n   на нижнее (по стоку атмосферных осадков).',
        '3. В зоне опорного кольца устраивается разгрузочный / температурный\n   шов с перекрытием нахлёстом не менее 50 мм.',
    ]
    for idx_n, txt_n in enumerate(notes):
        cv.create_text(lx, 62 + idx_n * 46, text=txt_n, anchor='nw', font=('Segoe UI', 8), fill='#1E293B')


def build_assembly_nodes_view(parent):
    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=14, pady=10)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    tabs_bar = tk.Frame(card, bg='#F5F8FC')
    tabs_bar.pack(fill='x', pady=(0, 8))

    nodes_list = [
        ('elbow', '1. Отвод 90° («рыбья чешуя»)', _draw_node_elbow_3d),
        ('flange', '2. Фланцевое соединение (короб)', _draw_node_flange_3d),
        ('valve', '3. Запорная арматура (ЗРА)', _draw_node_valve_3d),
        ('vertical', '4. Вертикальный участок (опорное кольцо)', _draw_node_vertical_3d),
    ]

    active_node = {'idx': 0}
    tab_btns = []

    cv_box = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    cv_box.pack(fill='both', expand=True)
    node_cv = tk.Canvas(cv_box, bg='#FFFFFF', highlightthickness=0, bd=0)
    node_cv.pack(fill='both', expand=True, padx=10, pady=10)

    def redraw_node(event=None):
        w_c = max(760, node_cv.winfo_width())
        h_c = max(260, node_cv.winfo_height())
        node_cv.delete('all')
        nodes_list[active_node['idx']][2](node_cv, w_c, h_c)

    def switch_node(idx):
        active_node['idx'] = idx
        for i, btn_w in enumerate(tab_btns):
            if i == idx:
                btn_w.config(bg='#1D4ED8', fg='#FFFFFF')
            else:
                btn_w.config(bg='#E2E8F0', fg='#1E293B')
        redraw_node()

    for i, (_, title_n, _) in enumerate(nodes_list):
        b = tk.Button(
            tabs_bar, text=title_n, command=lambda idx_n=i: switch_node(idx_n),
            font=('Segoe UI', 9, 'bold'), relief='flat', bd=0, padx=12, pady=6, cursor='hand2',
            bg='#1D4ED8' if i == 0 else '#E2E8F0',
            fg='#FFFFFF' if i == 0 else '#1E293B',
        )
        b.pack(side='left', padx=(0, 6))
        tab_btns.append(b)

    node_cv.bind('<Configure>', redraw_node)
    node_cv.after(60, redraw_node)
# --- Конец Блока 16 (из 28) ---
# ==============================================================================
# БЛОК 17 (из 30): Сводный раздел «ИТОГО» — расчёт средневзвешенных норм
# ==============================================================================
def compute_weighted_norms_dict(dn_s, od_mm, th_mm, rc_eff, pct_s, pct_f, pct_v, c_base, c_h, c_cr, fab_base_m2):
    rng_ms = match_dn_range_for_section(dn_s, build_section_ranges('minvata_straight'))
    if rng_ms is None:
        return None

    rng_cs = match_dn_range_for_section(dn_s, build_section_ranges('cover_straight'))
    rng_mf = match_dn_range_for_section(dn_s, build_section_ranges('minvata_fittings'))
    rng_cf = match_dn_range_for_section(dn_s, build_section_ranges('cover_fittings'))
    rng_mv = match_dn_range_for_section(dn_s, build_section_ranges('minvata_valves'))
    rng_cv = match_dn_range_for_section(dn_s, build_section_ranges('cover_valves'))

    def _layers_for(sk):
        st_k = APP_STATE.get(sk, {})
        l_on = bool(st_k.get('layers_on', True))
        l_st = parse_strict_positive(st_k.get('layer_step_mm', '100')) or 100.0
        return calc_minvata_layers(th_mm, l_on, l_st)

    lay_ms = _layers_for('minvata_straight')
    lay_mf = _layers_for('minvata_fittings')
    lay_mv = _layers_for('minvata_valves')

    g_mult = c_base * c_h * c_cr
    d_m, th_m = od_mm / 1000.0, th_mm / 1000.0

    a_str = (math.pi * (d_m + 2 * th_m)) if od_mm > 0 else 0.0
    v_str = (math.pi * (d_m + th_m) * th_m) if (od_mm > 0 and th_mm > 0) else 0.0

    l_fit = get_elbow_length_m(dn_s)
    a_fit = a_str * l_fit
    v_fit = v_str * l_fit

    vf_pair = VALVE_FLANGE_AVG_MAP.get(str(dn_s).strip().upper(), (od_mm, 0.25))
    d_v_m = float(vf_pair[0]) / 1000.0
    l_v_m = float(vf_pair[1])
    a_val = math.pi * (d_v_m + 2 * th_m) * l_v_m
    v_val = (math.pi * (d_v_m + th_m) * th_m * l_v_m) if th_mm > 0 else 0.0

    fab_eff = fab_base_m2 * c_base * rc_eff

    def _weighted_unit_norm(items):
        num_sum = 0.0
        w_sum = 0.0
        for u_norm, geom_val, weight in items:
            if geom_val > 0 and weight > 0:
                num_sum += (u_norm / geom_val) * weight
                w_sum += weight
        return (num_sum / w_sum) if w_sum > 0 else 0.0

    m_str_u = rng_ms['norm_team'] * lay_ms * g_mult * rc_eff
    m_fit_u = rng_mf['norm_team'] * lay_mf * g_mult * rc_eff
    m_val_u = rng_mv['norm_team'] * lay_mv * g_mult * rc_eff

    m_m2 = _weighted_unit_norm([(m_str_u, a_str, pct_s), (m_fit_u, a_fit, pct_f), (m_val_u, a_val, pct_v)])
    m_m3 = _weighted_unit_norm([(m_str_u, v_str, pct_s), (m_fit_u, v_fit, pct_f), (m_val_u, v_val, pct_v)])
    m_mp = m_m2 * a_str

    c_str_u = rng_cs['norm_team'] * g_mult * rc_eff + fab_eff * a_str
    c_fit_u = rng_cf['norm_team'] * g_mult * rc_eff + fab_eff * a_fit
    c_val_u = rng_cv['norm_team'] * g_mult * rc_eff + fab_eff * a_val

    c_m2 = _weighted_unit_norm([(c_str_u, a_str, pct_s), (c_fit_u, a_fit, pct_f), (c_val_u, a_val, pct_v)])
    c_m3 = _weighted_unit_norm([(c_str_u, v_str, pct_s), (c_fit_u, v_fit, pct_f), (c_val_u, v_val, pct_v)])
    c_mp = c_m2 * a_str

    return {
        'minvata': (m_mp, m_m2, m_m3),
        'cover': (c_mp, c_m2, c_m3),
        'total': (m_mp + c_mp, m_m2 + c_m2, m_m3 + c_m3),
    }


def build_summary_mix_calculator(parent):
    init_modern_table_style()
    state_obj = APP_STATE['summary_mix']

    var_mat_m = tk.BooleanVar(value=bool(state_obj.get('mat_minvata', True)))
    var_mat_c = tk.BooleanVar(value=bool(state_obj.get('mat_cover', True)))
    var_unit = tk.StringVar(value=str(state_obj.get('unit_mode', 'mp')))

    var_coef = tk.BooleanVar(value=bool(state_obj.get('coef_on', False)))
    var_height = tk.BooleanVar(value=bool(state_obj.get('height_on', False)))
    var_cramped = tk.BooleanVar(value=bool(state_obj.get('cramped_on', False)))
    var_fab = tk.BooleanVar(value=bool(state_obj.get('fab_on', False)))

    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=12, pady=8)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    pct_drawer = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1, padx=10, pady=5)
    pct_drawer.pack(side='top', fill='x', pady=(0, 5))

    tk.Label(pct_drawer, text='📊 Соотношение работ (%):   Прямые участки:', font=('Segoe UI', 8, 'bold'), fg='#1E3A8A', bg='#EFF6FF').pack(side='left', padx=(0, 3))
    w_ps = tk.Frame(pct_drawer, bg='#FFFFFF', highlightbackground='#93C5FD', highlightthickness=1, padx=2, pady=1)
    w_ps.pack(side='left', padx=(0, 10))
    ent_pct_s = tk.Entry(w_ps, width=5, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
    ent_pct_s.insert(0, state_obj.get('pct_straight', '70'))
    ent_pct_s.pack()

    tk.Label(pct_drawer, text='Фитинги:', font=('Segoe UI', 8, 'bold'), fg='#1E3A8A', bg='#EFF6FF').pack(side='left', padx=(0, 3))
    w_pf = tk.Frame(pct_drawer, bg='#FFFFFF', highlightbackground='#93C5FD', highlightthickness=1, padx=2, pady=1)
    w_pf.pack(side='left', padx=(0, 10))
    ent_pct_f = tk.Entry(w_pf, width=5, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
    ent_pct_f.insert(0, state_obj.get('pct_fittings', '20'))
    ent_pct_f.pack()

    tk.Label(pct_drawer, text='ЗРА и ФС:', font=('Segoe UI', 8, 'bold'), fg='#1E3A8A', bg='#EFF6FF').pack(side='left', padx=(0, 3))
    w_pv = tk.Frame(pct_drawer, bg='#FFFFFF', highlightbackground='#93C5FD', highlightthickness=1, padx=2, pady=1)
    w_pv.pack(side='left', padx=(0, 10))
    ent_pct_v = tk.Entry(w_pv, width=5, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
    ent_pct_v.insert(0, state_obj.get('pct_valves', '10'))
    ent_pct_v.pack()

    lbl_pct_sum = tk.Label(pct_drawer, text='Сумма: 100% ✓', font=('Segoe UI', 8, 'bold'), fg='#065F46', bg='#EFF6FF')
    lbl_pct_sum.pack(side='left', padx=(4, 0))

    filter_shadow = tk.Frame(card, bg='#DCE4EE')
    filter_shadow.pack(side='top', fill='x', pady=(0, 5))
    filter_card = tk.Frame(filter_shadow, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=10, pady=5)
    filter_card.pack(fill='x', padx=(0, 1), pady=(0, 2))
    filter_bar = tk.Frame(filter_card, bg='#FFFFFF')
    filter_bar.pack(fill='x')

    top_bar = tk.Frame(card, bg='#F5F8FC')
    top_bar.pack(side='top', fill='x', pady=(0, 5))

    coef_shadow = tk.Frame(card, bg='#DCE4EE')
    coef_shadow.pack(side='top', fill='x', pady=(0, 5))
    coef_card = tk.Frame(coef_shadow, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=10, pady=5)
    coef_card.pack(fill='x', padx=(0, 1), pady=(0, 2))
    coef_bar = tk.Frame(coef_card, bg='#FFFFFF')
    coef_bar.pack(fill='x')

    bulk_shadow = tk.Frame(card, bg='#DCE4EE')
    bulk_shadow.pack(side='top', fill='x', pady=(0, 5))
    bulk_card = tk.Frame(bulk_shadow, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=10, pady=5)
    bulk_card.pack(fill='x', padx=(0, 1), pady=(0, 2))
    bulk_bar = tk.Frame(bulk_card, bg='#FFFFFF')
    bulk_bar.pack(fill='x')

    col_btn_bar = tk.Frame(card, bg='#F5F8FC')
    col_btn_bar.pack(side='top', fill='x', pady=(0, 4))

    grand_box = tk.Frame(card, bg='#ECFDF5', highlightbackground='#A7F3D0', highlightthickness=1, padx=12, pady=5)
    grand_box.pack(side='bottom', fill='x')
    lbl_grand = tk.Label(grand_box, text='', font=('Segoe UI', 9, 'bold'), fg='#065F46', bg='#ECFDF5', anchor='e')
    lbl_grand.pack(fill='x')

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(side='top', fill='both', expand=True, pady=(0, 5))

    table_holder = {'tv': None, 'cols': (), 'copy_map': {}, 'comm_idx': 4}
# --- Конец Блока 17 (из 30) ---
# ==============================================================================
# БЛОК 18 (из 28): Сводный раздел «ИТОГО» — динамическая таблица и расчёт
# ==============================================================================
    undo_stack = []
    exact_by_row = {}
    rows_store = []

    def norm_row5(r_list):
        lst = list(r_list)
        if len(lst) >= 7:
            return [lst[0], lst[1], lst[2], lst[5], lst[6]]
        return (lst + ['', '', '', '1,0', ''])[:5]

    for r_init in state_obj.get('rows', [['', '', '', '1,0', ''] for _ in range(8)]):
        rows_store.append(norm_row5(r_init))

    def push_undo():
        snap = [tuple(r) for r in rows_store]
        if not undo_stack or undo_stack[-1] != snap:
            undo_stack.append(snap)
            if len(undo_stack) > 30:
                undo_stack.pop(0)

    def _raw_e(ent_w):
        return ent_w.get_excel_raw() if hasattr(ent_w, 'get_excel_raw') else ent_w.get().strip()

    def get_params():
        ps = parse_strict_positive(_raw_e(ent_pct_s)) or 0.0
        pf = parse_strict_positive(_raw_e(ent_pct_f)) or 0.0
        pv = parse_strict_positive(_raw_e(ent_pct_v)) or 0.0
        p_sum = ps + pf + pv
        if abs(p_sum - 100.0) < 0.01:
            lbl_pct_sum.config(text='Сумма: 100% ✓', fg='#065F46')
        else:
            lbl_pct_sum.config(text=f'Сумма: {fmt_ru(p_sum, 1).rstrip("0").rstrip(",")}% (должно быть 100%)', fg='#B91C1C')

        cb = (parse_strict_positive(_raw_e(entry_coef)) or 1.0) if var_coef.get() else 1.0
        ch = (parse_strict_positive(_raw_e(entry_coef_height)) or 1.0) if var_height.get() else 1.0
        cc = (parse_strict_positive(_raw_e(entry_coef_cramped)) or 1.0) if var_cramped.get() else 1.0
        fb = (parse_strict_positive(_raw_e(entry_fab)) or 0.0) if var_fab.get() else 0.0
        return ps / 100.0, pf / 100.0, pv / 100.0, cb, ch, cc, fb

    def save_state():
        state_obj['rows'] = [list(r) for r in rows_store]
        state_obj['pct_straight'] = _raw_e(ent_pct_s) or '70'
        state_obj['pct_fittings'] = _raw_e(ent_pct_f) or '20'
        state_obj['pct_valves'] = _raw_e(ent_pct_v) or '10'
        state_obj['mat_minvata'] = bool(var_mat_m.get())
        state_obj['mat_cover'] = bool(var_mat_c.get())
        state_obj['unit_mode'] = str(var_unit.get())
        state_obj['coef_on'] = bool(var_coef.get())
        state_obj['coef'] = _raw_e(entry_coef) or '1,15'
        state_obj['height_on'] = bool(var_height.get())
        state_obj['coef_height'] = _raw_e(entry_coef_height) or '1,15'
        state_obj['cramped_on'] = bool(var_cramped.get())
        state_obj['coef_cramped'] = _raw_e(entry_coef_cramped) or '1,2'
        state_obj['fab_on'] = bool(var_fab.get())
        state_obj['fab_norm'] = _raw_e(entry_fab) or '0,25'

    def ensure_trailing_row():
        if not rows_store or rows_store[-1][0].strip() != '':
            rows_store.append(['', '', '', '1,0', ''])

    def rebuild_and_recalc(event=None):
        ensure_trailing_row()
        use_m = bool(var_mat_m.get())
        use_c = bool(var_mat_c.get())
        if not use_m and not use_c:
            var_mat_m.set(True)
            use_m = True

        u_mode = var_unit.get()
        u_idx = {'mp': 0, 'm2': 1, 'm3': 2}.get(u_mode, 0)
        u_lbl_short = {'mp': 'чел.-ч/м.п.', 'm2': 'чел.-ч/м²', 'm3': 'чел.-ч/м³'}[u_mode]

        headers = [
            ('dn', 'DN', 64),
            ('d_out', 'Ø нар., мм', 76),
            ('thick', 'Толщ., мм', 74),
            ('row_coef', 'Коэф. поз.', 72),
        ]
        copy_map = {}

        if use_m:
            copy_map[len(headers) + 1] = ('minvata', f'Минвата ({u_lbl_short})')
            headers.append(('n_minvata', f'Минвата ({u_lbl_short})', 145))
            headers.append(('cp_m', 'Коп.', 48))

        if use_c:
            copy_map[len(headers) + 1] = ('cover', f'Покровный слой ({u_lbl_short})')
            headers.append(('n_cover', f'Покровный слой ({u_lbl_short})', 165))
            headers.append(('cp_c', 'Коп.', 48))

        if use_m and use_c:
            copy_map[len(headers) + 1] = ('total', f'Средняя норма ({u_lbl_short})')
            headers.append(('n_total', f'Средняя норма ({u_lbl_short})', 165))
            headers.append(('cp_t', 'Коп.', 48))

        comm_idx = len(headers)
        headers.append(('comment', 'Комментарий', 160))

        for w in tv_wrap.winfo_children():
            w.destroy()

        cols = tuple(h[0] for h in headers)
        tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=10)
        tv.tag_configure('err_row', background='#FEE2E2', foreground='#B91C1C')
        for c_id, h_txt, w_px in headers:
            tv.heading(c_id, text=h_txt)
            tv.column(c_id, width=w_px, anchor='w' if c_id == 'comment' else 'center')
        tv.pack(fill='both', expand=True)
        redraw_grid = attach_dashed_grid(tv, lambda: cols, row_h=25)

        table_holder['tv'] = tv
        table_holder['cols'] = cols
        table_holder['copy_map'] = copy_map
        table_holder['comm_idx'] = comm_idx
        exact_by_row.clear()

        pct_s, pct_f, pct_v, c_base, c_h, c_cr, fab_b = get_params()
        g_mult = c_base * c_h * c_cr

        for r_idx, r_data in enumerate(rows_store):
            dn_s, od_s, th_s, rcoef_s, comm_s = r_data
            if not dn_s.strip():
                tv.insert('', tk.END, iid=str(r_idx), values=tuple([''] * (len(cols) - 1) + [comm_s]))
                continue

            rc_val = parse_strict_positive(rcoef_s)
            rc_eff = rc_val if (rc_val is not None and rc_val > 0) else 1.0
            rc_disp = str(int(rc_eff)) if rc_eff.is_integer() else str(rc_eff).replace('.', ',')

            od_mm = parse_strict_positive(od_s) or 0.0
            th_mm = parse_strict_positive(th_s) or 0.0

            norms_d = compute_weighted_norms_dict(dn_s, od_mm, th_mm, rc_eff, pct_s, pct_f, pct_v, c_base, c_h, c_cr, fab_b)
            if norms_d is None:
                err_vals = [dn_s, od_s, th_s, rc_disp]
                if use_m:
                    err_vals.extend(['ОШИБКА DN', ''])
                if use_c:
                    err_vals.extend(['ОШИБКА DN', ''])
                if use_m and use_c:
                    err_vals.extend(['ОШИБКА DN', ''])
                err_vals.append(comm_s)
                tv.insert('', tk.END, iid=str(r_idx), values=tuple(err_vals), tags=('err_row',))
                continue

            exact_by_row[str(r_idx)] = norms_d
            row_vals = [dn_s.strip(), od_s.strip(), th_s.strip(), rc_disp]

            if use_m:
                v_m = norms_d['minvata'][u_idx]
                row_vals.extend([fmt_trunc2(v_m) if v_m > 0 else '—', '📋' if v_m > 0 else ''])
            if use_c:
                v_c = norms_d['cover'][u_idx]
                row_vals.extend([fmt_trunc2(v_c) if v_c > 0 else '—', '📋' if v_c > 0 else ''])
            if use_m and use_c:
                v_t = norms_d['total'][u_idx]
                row_vals.extend([fmt_trunc2(v_t) if v_t > 0 else '—', '📋' if v_t > 0 else ''])

            row_vals.append(comm_s)
            tv.insert('', tk.END, iid=str(r_idx), values=tuple(row_vals))

        tv.bind('<Button-1>', on_tv_click)
        mats_txt = ' + '.join([x for x, flag in (('Минвата', use_m), ('Покровный слой', use_c)) if flag])
        lbl_grand.config(
            text=f'ПАРАМЕТРЫ СВОДНОГО РАСЧЁТА:   Материалы: {mats_txt}   |   Ед. изм.: {u_lbl_short}   |   Общ. коэф.: {fmt_ru(g_mult, 3)}'
        )
        save_state()
        tv.after_idle(redraw_grid)
# --- Конец Блока 18 (из 28) ---
# ==============================================================================
# БЛОК 19 (из 28): Сводный раздел «ИТОГО» — редактирование ячеек таблицы
# ==============================================================================
    editor_holder = {'widget': None}
    dn_choices = list(DN_TO_OD_MAP.keys())

    def close_editor(save=True):
        ed = editor_holder['widget']
        if ed is None or not ed.winfo_exists():
            editor_holder['widget'] = None
            return
        r_idx = getattr(ed, '_r_idx', None)
        c_idx = getattr(ed, '_c_idx', None)
        raw_new = ed.get().strip()
        ed.destroy()
        editor_holder['widget'] = None

        if save and r_idx is not None and 0 <= r_idx < len(rows_store):
            raw_r = list(rows_store[r_idx])
            comm_idx = table_holder['comm_idx']
            if c_idx == 0 and raw_new in DN_TO_OD_MAP and raw_r[0] != raw_new:
                push_undo()
                raw_r[0] = raw_new
                raw_r[1] = DN_TO_OD_MAP[raw_new][0]
                rows_store[r_idx] = raw_r
                rebuild_and_recalc()
            elif c_idx == 1 and raw_new in DN_TO_OD_MAP.get(raw_r[0], []) and raw_r[1] != raw_new:
                push_undo()
                raw_r[1] = raw_new
                rows_store[r_idx] = raw_r
                rebuild_and_recalc()
            elif c_idx in (2, 3):
                clean_val = eval_cell_formula(raw_new)
                if c_idx == 3:
                    v_rc = parse_strict_positive(clean_val)
                    clean_val = (str(int(v_rc)) if v_rc.is_integer() else str(v_rc).replace('.', ',')) if (v_rc is not None and v_rc > 0) else '1,0'
                if raw_r[c_idx] != clean_val:
                    push_undo()
                    raw_r[c_idx] = clean_val
                    rows_store[r_idx] = raw_r
                    rebuild_and_recalc()
            elif c_idx == comm_idx and raw_r[4] != raw_new:
                push_undo()
                raw_r[4] = raw_new
                rows_store[r_idx] = raw_r
                rebuild_and_recalc()

    def open_editor(iid, c_idx):
        tv = table_holder['tv']
        cols = table_holder['cols']
        comm_idx = table_holder['comm_idx']
        editable_cols = (0, 1, 2, 3, comm_idx)
        if tv is None or c_idx not in editable_cols:
            return
        close_editor(True)
        r_idx = int(iid)
        raw_r = rows_store[r_idx]
        if c_idx != 0 and not raw_r[0].strip():
            open_editor(iid, 0)
            return

        tv.see(iid)
        tv.update_idletasks()
        bbox = tv.bbox(iid, cols[c_idx])
        if not bbox:
            return
        x, y, w, h = bbox
        cur_val = raw_r[4] if c_idx == comm_idx else raw_r[c_idx]
        use_combo = c_idx in (0, 1)

        if c_idx == 0:
            ed = ttk.Combobox(tv, values=dn_choices, font=('Segoe UI', 9), justify='center', state='readonly')
        elif c_idx == 1:
            ed = ttk.Combobox(tv, values=DN_TO_OD_MAP.get(raw_r[0], []), font=('Segoe UI', 9), justify='center', state='readonly')
        else:
            ed = tk.Entry(tv, font=('Segoe UI', 9), justify='left' if c_idx == comm_idx else 'center', bd=0, highlightbackground='#3B82F6', highlightthickness=1)
            if c_idx != comm_idx:
                attach_numeric_guard(ed)

        ed._r_idx = r_idx
        ed._c_idx = c_idx
        ed.place(x=x + 1, y=y + 1, width=max(1, w - 2), height=max(1, h - 2))
        if use_combo:
            if cur_val:
                ed.set(cur_val)
        else:
            ed.insert(0, cur_val)
            ed.select_range(0, tk.END)
        ed.focus_set()
        editor_holder['widget'] = ed

        if use_combo:
            ed.bind('<<ComboboxSelected>>', lambda e: close_editor(True))
        ed.bind('<Return>', lambda e: (close_editor(True), 'break')[1])
        ed.bind('<Escape>', lambda e: close_editor(False))
        ed.bind('<FocusOut>', lambda e: close_editor(True) if not use_combo else None)

    def on_tv_click(event):
        tv = table_holder['tv']
        if tv is None or tv.identify('region', event.x, event.y) != 'cell':
            close_editor(True)
            return
        iid = tv.identify_row(event.y)
        c_idx = int(tv.identify_column(event.x).replace('#', '')) - 1
        if not iid:
            close_editor(True)
            return

        copy_map = table_holder['copy_map']
        comm_idx = table_holder['comm_idx']
        if c_idx in copy_map and iid in exact_by_row:
            close_editor(True)
            mat_key, mat_title = copy_map[c_idx]
            u_idx = {'mp': 0, 'm2': 1, 'm3': 2}.get(var_unit.get(), 0)
            val_num = exact_by_row[iid][mat_key][u_idx]
            if val_num > 0:
                val_s = fmt_exact_copy(val_num)
                parent.clipboard_clear()
                parent.clipboard_append(val_s)
                messagebox.showinfo('Скопировано', f'{mat_title}: {val_s} скопировано в буфер для Excel.')
        elif c_idx in (0, 1, 2, 3, comm_idx):
            open_editor(iid, c_idx)
        else:
            close_editor(True)

    def on_outside_click(event):
        tv = table_holder['tv']
        ed = editor_holder['widget']
        if tv is None or not tv.winfo_exists() or ed is None or not ed.winfo_exists():
            return
        wc = event.widget
        if wc == ed or str(wc).startswith(str(ed)) or 'Combobox.popdown' in str(wc) or wc == tv:
            return
        close_editor(True)
# --- Конец Блока 19 (из 28) ---
# ==============================================================================
# БЛОК 20А (из 30): Сводный раздел «ИТОГО» — фильтры, % и функции кнопок
# ==============================================================================
    tk.Label(filter_bar, text='МАТЕРИАЛЫ:', font=('Segoe UI', 8, 'bold'), fg='#334155', bg='#FFFFFF').pack(side='left', padx=(0, 6))
    tk.Checkbutton(
        filter_bar, text='Минвата', variable=var_mat_m, command=rebuild_and_recalc,
        font=('Segoe UI', 8, 'bold'), fg='#1E40AF', bg='#DBEAFE', selectcolor='#FFFFFF',
        relief='flat', bd=0, padx=8, pady=2, cursor='hand2',
    ).pack(side='left', padx=(0, 6))
    tk.Checkbutton(
        filter_bar, text='Покровный слой', variable=var_mat_c, command=rebuild_and_recalc,
        font=('Segoe UI', 8, 'bold'), fg='#166534', bg='#DCFCE7', selectcolor='#FFFFFF',
        relief='flat', bd=0, padx=8, pady=2, cursor='hand2',
    ).pack(side='left', padx=(0, 18))

    tk.Label(filter_bar, text='ЕДИНИЦА ИЗМЕРЕНИЯ НОРМЫ:', font=('Segoe UI', 8, 'bold'), fg='#334155', bg='#FFFFFF').pack(side='left', padx=(0, 6))
    for u_val, u_txt in (('mp', 'чел.-ч / м.п.'), ('m2', 'чел.-ч / м²'), ('m3', 'чел.-ч / м³')):
        tk.Radiobutton(
            filter_bar, text=u_txt, variable=var_unit, value=u_val, command=rebuild_and_recalc,
            font=('Segoe UI', 8, 'bold'), fg='#0F172A', bg='#F1F5F9', selectcolor='#FFFFFF',
            relief='flat', bd=0, padx=8, pady=2, cursor='hand2',
        ).pack(side='left', padx=(0, 6))

    for ent_p, def_p in ((ent_pct_s, '70'), (ent_pct_f, '20'), (ent_pct_v, '10')):
        bind_excel_coef_entry(ent_p, rebuild_and_recalc, def_p, allow_zero=True)

    def undo_action(event=None):
        if not undo_stack:
            return
        prev = undo_stack.pop()
        rows_store.clear()
        for r_t in prev:
            rows_store.append(list(r_t))
        rebuild_and_recalc()

    def add_all_dn():
        close_editor(True)
        push_undo()
        rows_store[:] = [r for r in rows_store if r[0].strip() != '']
        cur_th = eval_cell_formula(entry_bulk_th.get()).strip()
        for dn_k, od_list in DN_TO_OD_MAP.items():
            rows_store.append([dn_k, od_list[0], cur_th, '1,0', ''])
        rebuild_and_recalc()

    def apply_bulk_th(val_str):
        close_editor(True)
        v_eval = eval_cell_formula(val_str).strip()
        if not v_eval:
            return
        push_undo()
        for r in rows_store:
            if r[0].strip():
                r[2] = v_eval
        rebuild_and_recalc()

    def delete_selected():
        tv = table_holder['tv']
        if tv is None:
            return
        sel = sorted([int(i) for i in tv.selection()], reverse=True)
        if not sel:
            return
        close_editor(False)
        push_undo()
        for idx in sel:
            if 0 <= idx < len(rows_store):
                rows_store.pop(idx)
        rebuild_and_recalc()

    def copy_details():
        tv = table_holder['tv']
        if tv is None:
            return
        close_editor(True)
        lines = []
        for iid in tv.get_children():
            r_idx = int(iid)
            if not rows_store[r_idx][0].strip() or iid not in exact_by_row:
                continue
            vals = list(tv.item(iid)['values'])
            u_idx = {'mp': 0, 'm2': 1, 'm3': 2}.get(var_unit.get(), 0)
            nd = exact_by_row[iid]
            out_r = [str(vals[0]), str(vals[1]), str(vals[2]), str(vals[3])]
            if var_mat_m.get():
                out_r.append(fmt_exact_copy(nd['minvata'][u_idx]))
            if var_mat_c.get():
                out_r.append(fmt_exact_copy(nd['cover'][u_idx]))
            if var_mat_m.get() and var_mat_c.get():
                out_r.append(fmt_exact_copy(nd['total'][u_idx]))
            out_r.append(str(vals[-1]))
            lines.append('\t'.join(out_r))
        if not lines:
            messagebox.showinfo('Пусто', 'Таблица пуста.')
            return
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Сводная таблица норм скопирована в буфер для Excel.')
# --- Конец Блока 20А (из 30) ---
# ==============================================================================
# БЛОК 20Б (из 30): Сводный раздел «ИТОГО» — коэффициенты, заполнение и запуск
# ==============================================================================
    def _clear_all():
        close_editor(False)
        push_undo()
        rows_store.clear()
        ent_pct_s.set_excel_raw('70')
        ent_pct_f.set_excel_raw('20')
        ent_pct_v.set_excel_raw('10')
        var_mat_m.set(True)
        var_mat_c.set(True)
        var_unit.set('mp')
        var_coef.set(False)
        var_height.set(False)
        var_cramped.set(False)
        var_fab.set(False)
        entry_coef.set_excel_raw('1,15')
        entry_coef_height.set_excel_raw('1,15')
        entry_coef_cramped.set_excel_raw('1,2')
        entry_fab.set_excel_raw('0,25')
        entry_bulk_th.delete(0, tk.END)
        rebuild_and_recalc()

    make_modern_btn(top_bar, '+ Строка', lambda: (close_editor(True), push_undo(), rows_store.append(['', '', '', '1,0', '']), rebuild_and_recalc()), '#2563EB', '#1D4ED8').pack(side='left', padx=(0, 4))
    make_modern_btn(top_bar, '+ Все DN', add_all_dn, '#0284C7', '#0369A1').pack(side='left', padx=4)
    make_modern_btn(top_bar, '↩ Назад', undo_action, '#6366F1', '#4F46E5').pack(side='left', padx=4)
    make_modern_btn(top_bar, '🗑 Удалить строку', delete_selected, '#F1F5F9', '#E2E8F0', fg_col='#334155').pack(side='left', padx=4)
    make_modern_btn(top_bar, 'Очистить всё', _clear_all, '#FEE2E2', '#FECACA', fg_col='#B91C1C').pack(side='right')

    tk.Checkbutton(coef_bar, text='Общий коэф. к норме:', variable=var_coef, command=rebuild_and_recalc, font=('Segoe UI', 8, 'bold'), fg='#B45309', bg='#FEF3C7', selectcolor='#FFFFFF', relief='flat', bd=0, padx=6, pady=2, cursor='hand2').pack(side='left', padx=(0, 3))
    w_c = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_c.pack(side='left', padx=(0, 8))
    entry_coef = tk.Entry(w_c, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef.insert(0, state_obj.get('coef', '1,15'))
    entry_coef.pack()
    bind_excel_coef_entry(entry_coef, rebuild_and_recalc, '1,15')

    tk.Checkbutton(coef_bar, text='Коэф. высоты:', variable=var_height, command=rebuild_and_recalc, font=('Segoe UI', 8, 'bold'), fg='#1D4ED8', bg='#EFF6FF', selectcolor='#FFFFFF', relief='flat', bd=0, padx=6, pady=2, cursor='hand2').pack(side='left', padx=(0, 3))
    w_ch = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_ch.pack(side='left', padx=(0, 8))
    entry_coef_height = tk.Entry(w_ch, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef_height.insert(0, state_obj.get('coef_height', '1,15'))
    entry_coef_height.pack()
    bind_excel_coef_entry(entry_coef_height, rebuild_and_recalc, '1,15')

    tk.Checkbutton(coef_bar, text='Коэф. стеснённости:', variable=var_cramped, command=rebuild_and_recalc, font=('Segoe UI', 8, 'bold'), fg='#0F766E', bg='#CCFBF1', selectcolor='#FFFFFF', relief='flat', bd=0, padx=6, pady=2, cursor='hand2').pack(side='left', padx=(0, 3))
    w_cc = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_cc.pack(side='left', padx=(0, 8))
    entry_coef_cramped = tk.Entry(w_cc, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef_cramped.insert(0, state_obj.get('coef_cramped', '1,2'))
    entry_coef_cramped.pack()
    bind_excel_coef_entry(entry_coef_cramped, rebuild_and_recalc, '1,2')

    tk.Checkbutton(coef_bar, text='Изготовление покр. (ч/м²):', variable=var_fab, command=rebuild_and_recalc, font=('Segoe UI', 8, 'bold'), fg='#6D28D9', bg='#EDE9FE', selectcolor='#FFFFFF', relief='flat', bd=0, padx=6, pady=2, cursor='hand2').pack(side='left', padx=(0, 3))
    w_fab = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_fab.pack(side='left')
    entry_fab = tk.Entry(w_fab, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_fab.insert(0, state_obj.get('fab_norm', '0,25'))
    entry_fab.pack()
    bind_excel_coef_entry(entry_fab, rebuild_and_recalc, '0,25', allow_zero=True)

    tk.Label(bulk_bar, text='МАССОВОЕ ЗАПОЛНЕНИЕ:   Толщина, мм:', font=('Segoe UI', 8, 'bold'), fg='#334155', bg='#FFFFFF').pack(side='left', padx=(0, 4))
    w_th = tk.Frame(bulk_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_th.pack(side='left', padx=(0, 3))
    entry_bulk_th = tk.Entry(w_th, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_bulk_th.insert(0, state_obj.get('bulk_th', ''))
    entry_bulk_th.pack()
    attach_numeric_guard(entry_bulk_th)
    entry_bulk_th.bind('<Return>', lambda e: (state_obj.update({'bulk_th': entry_bulk_th.get().strip()}), apply_bulk_th(entry_bulk_th.get()), 'break')[2])
    make_modern_btn(bulk_bar, 'Заполнить толщину', lambda: (state_obj.update({'bulk_th': entry_bulk_th.get().strip()}), apply_bulk_th(entry_bulk_th.get())), '#0284C7', '#0369A1', padx=8, pady=2).pack(side='left', padx=(0, 2))
    make_modern_btn(bulk_bar, '✕', lambda: (entry_bulk_th.delete(0, tk.END), state_obj.update({'bulk_th': ''}), [r.__setitem__(2, '') for r in rows_store], rebuild_and_recalc()), '#FEE2E2', '#FECACA', fg_col='#B91C1C', padx=5, pady=2).pack(side='left')

    make_modern_btn(col_btn_bar, '📋 Копировать подробную (Excel)', copy_details, '#334155', '#1E293B', padx=10).pack(side='right')

    top_win = parent.winfo_toplevel()
    top_win.bind('<Control-z>', undo_action)
    top_win.bind('<Button-1>', on_outside_click)

    rebuild_and_recalc()
# --- Конец Блока 20Б (из 30) ---
# ==============================================================================
# БЛОК 21 (из 30): Калькулятор раздела — верхняя плашка исходных норм
# ==============================================================================
def match_dn_range_for_section(dn_code, ranges_list):
    s = str(dn_code).strip().upper()
    if not s.startswith('DN'):
        return None
    try:
        dn_val = float(s.replace('DN', ''))
    except ValueError:
        return None
    for r in ranges_list:
        cond = (r['dn_min'] <= dn_val <= r['dn_max']) if r['inc_min'] else (r['dn_min'] < dn_val <= r['dn_max'])
        if cond:
            return r
    return None


def build_section_calculator(parent, sec_key='minvata_straight'):
    init_modern_table_style()
    state_obj = APP_STATE[sec_key]
    sec_cfg = SECTION_DEFAULTS[sec_key]
    sec_mode = sec_cfg.get('mode', 'straight')
    is_minvata = bool(sec_cfg.get('is_minvata', False))
    is_piece = sec_mode in ('fittings', 'valves')
    is_valve = (sec_mode == 'valves')
    has_fab = bool(sec_cfg.get('has_fabrication', False))
    unit_short = 'шт.' if is_piece else 'м.п.'

    sec_ranges = build_section_ranges(sec_key)

    var_layers = tk.BooleanVar(value=bool(state_obj.get('layers_on', True)))
    var_coef = tk.BooleanVar(value=bool(state_obj.get('coef_on', False)))
    var_height = tk.BooleanVar(value=bool(state_obj.get('height_on', False)))
    var_cramped = tk.BooleanVar(value=bool(state_obj.get('cramped_on', False)))
    var_fab = tk.BooleanVar(value=bool(state_obj.get('fab_on', False)))

    card = tk.Frame(parent, bg='#F5F8FC', highlightbackground='#DDE5EF', highlightthickness=1, bd=0, padx=12, pady=8)
    card.pack(fill='both', expand=True, padx=10, pady=(2, 8))

    ref_drawer = tk.Frame(card, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1)
    ref_drawer.pack(side='top', fill='x', pady=(0, 6))

    ref_hdr = tk.Frame(ref_drawer, bg='#EFF6FF', padx=8, pady=4)
    ref_hdr.pack(fill='x')
    tk.Label(
        ref_hdr,
        text=f"📘 Исходные нормы ({sec_cfg['short_name']}):  База (1-й диап.), ч/{unit_short}:",
        font=('Segoe UI', 8, 'bold'), fg='#1E40AF', bg='#EFF6FF',
    ).pack(side='left', padx=(0, 4))

    w_bn = tk.Frame(ref_hdr, bg='#FFFFFF', highlightbackground='#93C5FD', highlightthickness=1, padx=2, pady=1)
    w_bn.pack(side='left', padx=(0, 8))
    entry_base_norm = tk.Entry(w_bn, width=6, font=('Segoe UI', 8, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
    entry_base_norm.insert(0, state_obj.get('base_norm', sec_cfg['base_norm']))
    entry_base_norm.pack()

    tk.Label(ref_hdr, text='Коэф. увел.:', font=('Segoe UI', 8, 'bold'), fg='#1E40AF', bg='#EFF6FF').pack(side='left', padx=(0, 4))
    w_ki = tk.Frame(ref_hdr, bg='#FFFFFF', highlightbackground='#93C5FD', highlightthickness=1, padx=2, pady=1)
    w_ki.pack(side='left', padx=(0, 8))
    entry_k_inc = tk.Entry(w_ki, width=5, font=('Segoe UI', 8, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
    entry_k_inc.insert(0, state_obj.get('k_inc', sec_cfg['k_inc']))
    entry_k_inc.pack()

    entry_layer_step = None
    if is_minvata:
        tk.Checkbutton(
            ref_hdr, text='Послойность (шаг 1 слоя, мм):', variable=var_layers,
            command=lambda: recalc_all(),
            font=('Segoe UI', 8, 'bold'), fg='#854D0E', bg='#FEF9C3', selectcolor='#FFFFFF',
            relief='flat', bd=0, padx=5, pady=1, cursor='hand2',
        ).pack(side='left', padx=(0, 3))
        w_ls = tk.Frame(ref_hdr, bg='#FFFFFF', highlightbackground='#FACC15', highlightthickness=1, padx=2, pady=1)
        w_ls.pack(side='left', padx=(0, 8))
        entry_layer_step = tk.Entry(w_ls, width=5, font=('Segoe UI', 8, 'bold'), fg='#0F172A', bg='#FFFFFF', relief='flat', bd=0, justify='center')
        entry_layer_step.insert(0, state_obj.get('layer_step_mm', '100'))
        entry_layer_step.pack()

    ref_body = tk.Frame(ref_drawer, bg='#EFF6FF', padx=8, pady=4)
    ref_tbl_wrap = tk.Frame(ref_body, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    ref_tbl_wrap.pack(side='left')

    ref_cols = ('r_dn', 'r_wrk', 'r_n1', 'r_nt')
    tv_ref_top = ttk.Treeview(ref_tbl_wrap, style='Modern.Treeview', columns=ref_cols, show='headings', height=len(sec_ranges))
    tv_ref_top.heading('r_dn', text='Диапазон DN')
    tv_ref_top.heading('r_wrk', text='Кол-во чел. ✎')
    tv_ref_top.heading('r_n1', text=f'Норма на 1 чел., ч/{unit_short} ✎')
    tv_ref_top.heading('r_nt', text=f'Норма на звено (1 слой), чел.-ч./{unit_short}')
    for c_id, w_p in zip(ref_cols, (140, 110, 175, 225)):
        tv_ref_top.column(c_id, width=w_p, anchor='center', stretch=False)

    ref_row_ids = []
    for r_item in sec_ranges:
        man_mark = '*' if r_item.get('manual_norm_1w') is not None else ''
        rid = tv_ref_top.insert('', tk.END, values=(
            r_item['label'], str(r_item['workers']),
            f"{fmt_ru(r_item['norm_1w'], 4)}{man_mark}", fmt_ru(r_item['norm_team'], 4),
        ))
        ref_row_ids.append(rid)
    tv_ref_top.pack(side='left')
    redraw_ref_top_grid = attach_dashed_grid(tv_ref_top, lambda: ref_cols, row_h=25)
# --- Конец Блока 21 (из 30) ---
# ==============================================================================
# БЛОК 22 (из 30): Калькулятор раздела — редактирование исходных норм
# ==============================================================================
    def refresh_ref_table_and_recalc(clear_man=False):
        b_def = float(sec_cfg['base_norm'].replace(',', '.'))
        k_def = float(sec_cfg['k_inc'].replace(',', '.'))
        bn_v = parse_strict_positive(entry_base_norm.get())
        ki_v = parse_strict_positive(entry_k_inc.get())
        b_eff = bn_v if (bn_v is not None and bn_v > 0) else b_def
        k_eff = ki_v if (ki_v is not None and ki_v > 0) else k_def

        for idx, r_item in enumerate(sec_ranges):
            if clear_man:
                r_item['manual_norm_1w'] = None
            if r_item.get('manual_norm_1w') is not None and r_item['manual_norm_1w'] > 0:
                r_item['norm_1w'] = float(r_item['manual_norm_1w'])
            else:
                r_item['norm_1w'] = b_eff * (k_eff ** idx)
            r_item['norm_team'] = r_item['norm_1w'] * r_item['workers']

        state_obj['base_norm'] = fmt_ru(b_eff, 4).rstrip('0').rstrip(',')
        state_obj['k_inc'] = fmt_ru(k_eff, 4).rstrip('0').rstrip(',')
        state_obj['workers_list'] = [r['workers'] for r in sec_ranges]
        state_obj['manual_norms_1w'] = [r.get('manual_norm_1w') for r in sec_ranges]

        for rid, r_item in zip(ref_row_ids, sec_ranges):
            man_mark = '*' if r_item.get('manual_norm_1w') is not None else ''
            tv_ref_top.item(rid, values=(
                r_item['label'], str(r_item['workers']),
                f"{fmt_ru(r_item['norm_1w'], 4)}{man_mark}", fmt_ru(r_item['norm_team'], 4),
            ))
        tv_ref_top.after_idle(redraw_ref_top_grid)
        recalc_all()

    bind_excel_coef_entry(entry_base_norm, lambda: refresh_ref_table_and_recalc(clear_man=True), sec_cfg['base_norm'])
    bind_excel_coef_entry(entry_k_inc, lambda: refresh_ref_table_and_recalc(clear_man=True), sec_cfg['k_inc'])
    if entry_layer_step is not None:
        bind_excel_coef_entry(entry_layer_step, lambda: recalc_all(), '100')

    ref_ed_holder = {'w': None}

    def on_ref_click(event):
        if ref_ed_holder['w'] is not None:
            try:
                ref_ed_holder['w'].destroy()
            except Exception:
                pass
            ref_ed_holder['w'] = None

        if tv_ref_top.identify('region', event.x, event.y) != 'cell':
            return
        rid = tv_ref_top.identify_row(event.y)
        col_i = int(tv_ref_top.identify_column(event.x).replace('#', '')) - 1
        if rid not in ref_row_ids:
            return
        r_idx = ref_row_ids.index(rid)

        if col_i not in (1, 2):
            return

        bbox = tv_ref_top.bbox(rid, ref_cols[col_i])
        if not bbox:
            return
        x, y, w, h = bbox
        ed = tk.Entry(tv_ref_top, font=('Segoe UI', 9, 'bold'), justify='center', bd=0, highlightbackground='#2563EB', highlightthickness=1)
        ed.place(x=x + 1, y=y + 1, width=max(1, w - 2), height=max(1, h - 2))
        if col_i == 1:
            ed.insert(0, str(sec_ranges[r_idx]['workers']))
        else:
            ed.insert(0, fmt_ru(sec_ranges[r_idx]['norm_1w'], 4).rstrip('0').rstrip(','))
        ed.select_range(0, tk.END)
        ed.focus_set()
        attach_numeric_guard(ed)
        ref_ed_holder['w'] = ed

        def save_ref_edit(e=None):
            if not ed.winfo_exists():
                return
            raw_txt = ed.get().strip()
            val = parse_strict_positive(raw_txt)
            ed.destroy()
            ref_ed_holder['w'] = None
            if col_i == 1 and val is not None and val > 0:
                sec_ranges[r_idx]['workers'] = max(1, int(round(val)))
                refresh_ref_table_and_recalc(clear_man=False)
            elif col_i == 2:
                if raw_txt == '':
                    sec_ranges[r_idx]['manual_norm_1w'] = None
                elif val is not None and val > 0:
                    sec_ranges[r_idx]['manual_norm_1w'] = float(val)
                    if r_idx == 0:
                        entry_base_norm.set_excel_raw(str(val).replace('.', ','))
                refresh_ref_table_and_recalc(clear_man=False)

        ed.bind('<Return>', save_ref_edit)
        ed.bind('<FocusOut>', save_ref_edit)
        ed.bind('<Escape>', lambda e: ed.destroy())

    tv_ref_top.bind('<Button-1>', on_ref_click)

    ref_open = {'open': False}

    def toggle_ref_top():
        ref_open['open'] = not ref_open['open']
        if ref_open['open']:
            btn_ref_tog.config(text='▴ Скрыть таблицу норм')
            ref_body.pack(fill='x')
            tv_ref_top.after(30, redraw_ref_top_grid)
        else:
            btn_ref_tog.config(text='▾ Показать таблицу норм')
            ref_body.pack_forget()
        tv.after(30, redraw_tv_grid)

    btn_ref_tog = make_modern_btn(ref_hdr, '▾ Показать таблицу норм', toggle_ref_top, '#DBEAFE', '#BFDBFE', fg_col='#1E3A8A', padx=8, pady=2)
    btn_ref_tog.pack(side='right')
# --- Конец Блока 22 (из 30) ---
# ==============================================================================
# БЛОК 23 (из 30): Калькулятор раздела — каркас рабочей таблицы и столбцы
# ==============================================================================
    top_bar = tk.Frame(card, bg='#F5F8FC')
    top_bar.pack(side='top', fill='x', pady=(0, 5))

    coef_shadow = tk.Frame(card, bg='#DCE4EE')
    coef_shadow.pack(side='top', fill='x', pady=(0, 5))
    coef_card = tk.Frame(coef_shadow, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=10, pady=5)
    coef_card.pack(fill='x', padx=(0, 1), pady=(0, 2))
    coef_bar = tk.Frame(coef_card, bg='#FFFFFF')
    coef_bar.pack(fill='x')

    bulk_shadow = tk.Frame(card, bg='#DCE4EE')
    bulk_shadow.pack(side='top', fill='x', pady=(0, 5))
    bulk_card = tk.Frame(bulk_shadow, bg='#FFFFFF', highlightbackground='#E2E8F0', highlightthickness=1, padx=10, pady=5)
    bulk_card.pack(fill='x', padx=(0, 1), pady=(0, 2))
    bulk_bar = tk.Frame(bulk_card, bg='#FFFFFF')
    bulk_bar.pack(fill='x')

    col_btn_bar = tk.Frame(card, bg='#F5F8FC')
    col_btn_bar.pack(side='top', fill='x', pady=(0, 4))

    grand_box = tk.Frame(card, bg='#ECFDF5', highlightbackground='#A7F3D0', highlightthickness=1, padx=12, pady=5)
    grand_box.pack(side='bottom', fill='x')
    lbl_grand = tk.Label(grand_box, text='', font=('Segoe UI', 9, 'bold'), fg='#065F46', bg='#ECFDF5', anchor='e')
    lbl_grand.pack(fill='x')

    sum_drawer = tk.Frame(card, bg='#F5F8FC')
    sum_drawer.pack(side='bottom', fill='x', pady=(0, 5))
    s_bar = tk.Frame(sum_drawer, bg='#E2E8F0', padx=8, pady=3)
    s_bar.pack(fill='x')

    sum_wrap = tk.Frame(sum_drawer, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1, height=125)
    sum_wrap.pack_propagate(False)
    sum_cols = ('range_lbl', 'sum_qty', 'sum_area', 'sum_vol', 'sum_hrs')
    tv_sum = ttk.Treeview(sum_wrap, style='Modern.Treeview', columns=sum_cols, show='headings', height=4)
    tv_sum.heading('range_lbl', text='Диапазон DN')
    tv_sum.heading('sum_qty', text='Кол-во, шт.' if is_piece else 'Длина, м.п.')
    tv_sum.heading('sum_area', text='Площадь, м²')
    tv_sum.heading('sum_vol', text='Объём, м³')
    tv_sum.heading('sum_hrs', text='Итого чел.-ч.')
    for c_n, w_p in zip(sum_cols, (220, 115, 115, 115, 135)):
        tv_sum.column(c_n, width=w_p, anchor='w' if c_n == 'range_lbl' else 'center')
    tv_sum.pack(fill='both', expand=True)
    redraw_sum_grid = attach_dashed_grid(tv_sum, lambda: sum_cols, row_h=25)

    tv_wrap = tk.Frame(card, bg='#FFFFFF', highlightbackground='#CBD5E1', highlightthickness=1)
    tv_wrap.pack(side='top', fill='both', expand=True, pady=(0, 5))

    od_hdr = 'Ø ср., мм' if is_valve else 'Ø нар., мм'
    qty_hdr = 'Кол-во, шт.' if is_piece else 'Длина, м.п.'
    norm_u_hdr = 'Чел.-ч/шт.' if is_piece else 'Чел.-ч/м.п.'
    copy_u_hdr = 'Коп. шт.' if is_piece else 'Коп. м.п.'

    if is_minvata:
        headers = [
            ('dn', 'DN', 56), ('d_out', od_hdr, 60), ('thick', 'Толщ., мм', 58),
            ('layers', 'Слои', 44), ('length', qty_hdr, 66), ('row_coef', 'Коэф. поз.', 60),
            ('n_mp', norm_u_hdr, 70), ('copy_mp', copy_u_hdr, 50),
            ('n_m2', 'Чел.-ч/м²', 66), ('copy_m2', 'Коп. м²', 46),
            ('n_m3', 'Чел.-ч/м³', 66), ('copy_m3', 'Коп. м³', 46),
            ('area', 'Площадь, м²', 68), ('vol', 'Объём, м³', 64),
            ('hours', 'Итого чел.-ч.', 78), ('comment', 'Комментарий', 105),
        ]
    elif has_fab:
        headers = [
            ('dn', 'DN', 56), ('d_out', od_hdr, 60), ('thick', 'Толщ., мм', 58),
            ('length', qty_hdr, 66), ('row_coef', 'Коэф. поз.', 60), ('fab_m2', 'Изгот. ч/м² ✎', 78),
            ('n_mp', norm_u_hdr, 70), ('copy_mp', copy_u_hdr, 50),
            ('n_m2', 'Чел.-ч/м²', 66), ('copy_m2', 'Коп. м²', 46),
            ('n_m3', 'Чел.-ч/м³', 66), ('copy_m3', 'Коп. м³', 46),
            ('area', 'Площадь, м²', 68), ('vol', 'Объём, м³', 64),
            ('hours', 'Итого чел.-ч.', 78), ('comment', 'Комментарий', 105),
        ]
    else:
        headers = [
            ('dn', 'DN', 58), ('d_out', od_hdr, 62), ('thick', 'Толщ., мм', 60),
            ('length', qty_hdr, 68), ('row_coef', 'Коэф. поз.', 62),
            ('n_mp', norm_u_hdr, 72), ('copy_mp', copy_u_hdr, 52),
            ('n_m2', 'Чел.-ч/м²', 68), ('copy_m2', 'Коп. м²', 48),
            ('n_m3', 'Чел.-ч/м³', 68), ('copy_m3', 'Коп. м³', 48),
            ('area', 'Площадь, м²', 70), ('vol', 'Объём, м³', 66),
            ('hours', 'Итого чел.-ч.', 80), ('comment', 'Комментарий', 115),
        ]

    cols = tuple(h[0] for h in headers)
    tv = ttk.Treeview(tv_wrap, style='Modern.Treeview', columns=cols, show='headings', height=8)
    tv.tag_configure('err_row', background='#FEE2E2', foreground='#B91C1C')

    for c_id, h_txt, w_px in headers:
        tv.heading(c_id, text=h_txt)
        tv.column(c_id, width=w_px, anchor='w' if c_id == 'comment' else 'center')
    tv.pack(fill='both', expand=True)
    redraw_tv_grid = attach_dashed_grid(tv, lambda: cols, row_h=25)
# --- Конец Блока 23 (из 30) ---
# ==============================================================================
# БЛОК 24 (из 30): Калькулятор раздела — хранилище строк, отмена и сохранение
# ==============================================================================
    undo_stack = []
    exact_by_row = {}
    raw_by_row = {}

    def empty_display_tuple():
        return tuple('' for _ in cols)

    def normalize_raw_row(r_list):
        lst = list(r_list)
        if len(lst) == 6:
            return [lst[0], lst[1], lst[2], lst[3], lst[4], '', lst[5]]
        return (lst + ['', '', '', '', '1,0', '', ''])[:7]

    def get_raw_row(iid):
        return normalize_raw_row(raw_by_row.get(iid, ['', '', '', '', '1,0', '', '']))

    def push_undo():
        snap = [tuple(get_raw_row(i)) for i in tv.get_children()]
        if not undo_stack or undo_stack[-1] != snap:
            undo_stack.append(snap)
            if len(undo_stack) > 30:
                undo_stack.pop(0)

    def undo_action(event=None):
        if not undo_stack:
            return
        prev = undo_stack.pop()
        raw_by_row.clear()
        for i in tv.get_children():
            tv.delete(i)
        for r_t in prev:
            nid = tv.insert('', tk.END, values=empty_display_tuple())
            raw_by_row[nid] = normalize_raw_row(r_t)
        recalc_all()

    def _raw_e(ent_w):
        return ent_w.get_excel_raw() if hasattr(ent_w, 'get_excel_raw') else ent_w.get().strip()

    def get_multipliers_breakdown():
        c_base = 1.0
        if var_coef.get():
            vb = parse_strict_positive(_raw_e(entry_coef))
            c_base = vb if (vb is not None and vb > 0) else 1.0

        c_h = 1.0
        if var_height.get():
            vh = parse_strict_positive(_raw_e(entry_coef_height))
            c_h = vh if (vh is not None and vh > 0) else 1.0

        c_cr = 1.0
        if var_cramped.get():
            vc = parse_strict_positive(_raw_e(entry_coef_cramped))
            c_cr = vc if (vc is not None and vc > 0) else 1.0

        return c_base, c_h, c_cr

    def get_base_fab_rate_m2():
        if not has_fab or not var_fab.get():
            return 0.0
        vf = parse_strict_positive(_raw_e(entry_fab))
        return vf if (vf is not None and vf >= 0) else 0.0

    def get_layer_step_val():
        if not is_minvata or entry_layer_step is None:
            return 100.0
        vs = parse_strict_positive(_raw_e(entry_layer_step))
        return vs if (vs is not None and vs > 0) else 100.0

    def save_state():
        state_obj['rows'] = [list(get_raw_row(i)) for i in tv.get_children()]
        state_obj['coef_on'] = bool(var_coef.get())
        state_obj['coef'] = _raw_e(entry_coef) or '1,15'
        state_obj['height_on'] = bool(var_height.get())
        state_obj['coef_height'] = _raw_e(entry_coef_height) or '1,15'
        state_obj['cramped_on'] = bool(var_cramped.get())
        state_obj['coef_cramped'] = _raw_e(entry_coef_cramped) or '1,2'
        if is_minvata:
            state_obj['layers_on'] = bool(var_layers.get())
            state_obj['layer_step_mm'] = (_raw_e(entry_layer_step) if entry_layer_step else '100') or '100'
        if has_fab:
            state_obj['fab_on'] = bool(var_fab.get())
            state_obj['fab_norm'] = _raw_e(entry_fab) or sec_cfg['fab_default']

    def ensure_trailing_row():
        ch = list(tv.get_children())
        if not ch or any(x.strip() != '' for x in (get_raw_row(ch[-1])[0], get_raw_row(ch[-1])[3])):
            nid = tv.insert('', tk.END, values=empty_display_tuple())
            raw_by_row[nid] = ['', '', '', '', '1,0', '', '']
# --- Конец Блока 24 (из 30) ---
# ==============================================================================
# БЛОК 25 (из 30): Калькулятор раздела — пересчёт строк и итогов по диапазонам
# ==============================================================================
    def recalc_all(event=None):
        for r in tv_sum.get_children():
            tv_sum.delete(r)
        exact_by_row.clear()

        c_base, c_h, c_cr = get_multipliers_breakdown()
        g_mult = c_base * c_h * c_cr
        fab_base_m2 = get_base_fab_rate_m2()
        l_on = bool(var_layers.get()) if is_minvata else False
        l_step = get_layer_step_val()
        sum_map = {}
        tot_q = tot_a = tot_v = tot_h = tot_fab_h = 0.0

        for iid in tv.get_children():
            dn_s, od_s, th_s, qty_s, rcoef_s, man_fab_s, comm_s = get_raw_row(iid)
            if not dn_s.strip():
                tv.item(iid, values=tuple([''] * (len(cols) - 1) + [comm_s]), tags=())
                continue

            rc_val = parse_strict_positive(rcoef_s)
            rc_eff = rc_val if (rc_val is not None and rc_val > 0) else 1.0
            rc_disp = str(int(rc_eff)) if rc_eff.is_integer() else str(rc_eff).replace('.', ',')

            rng = match_dn_range_for_section(dn_s, sec_ranges)
            if rng is None:
                if is_minvata:
                    tv.item(iid, values=(dn_s, od_s, th_s, '—', qty_s, rc_disp, 'ОШИБКА DN', '', '—', '', '—', '', '—', '—', '—', comm_s), tags=('err_row',))
                elif has_fab:
                    tv.item(iid, values=(dn_s, od_s, th_s, qty_s, rc_disp, '—', 'ОШИБКА DN', '', '—', '', '—', '', '—', '—', '—', comm_s), tags=('err_row',))
                else:
                    tv.item(iid, values=(dn_s, od_s, th_s, qty_s, rc_disp, 'ОШИБКА DN', '', '—', '', '—', '', '—', '—', '—', comm_s), tags=('err_row',))
                continue

            od_mm = parse_strict_positive(od_s) or 0.0
            th_mm = parse_strict_positive(th_s) or 0.0
            qty_val = parse_strict_positive(qty_s) or 0.0
            layers_cnt = calc_minvata_layers(th_mm, l_on, l_step) if is_minvata else 1

            d_m, th_m = od_mm / 1000.0, th_mm / 1000.0
            if sec_mode == 'fittings':
                unit_len_m = get_elbow_length_m(dn_s)
            elif sec_mode == 'valves':
                unit_len_m = get_valve_avg_len_m(dn_s)
            else:
                unit_len_m = 1.0

            area_1u = (math.pi * (d_m + 2 * th_m) * unit_len_m) if od_mm > 0 else 0.0
            vol_1u = (math.pi * (d_m + th_m) * th_m * unit_len_m) if (od_mm > 0 and th_mm > 0) else 0.0

            l_unit_install = rng['norm_team'] * layers_cnt * (g_mult * rc_eff)

            fab_eff_m2 = 0.0
            fab_disp = ''
            if has_fab:
                man_f_val = parse_strict_positive(man_fab_s) if man_fab_s.strip() != '' else None
                if man_f_val is not None:
                    fab_eff_m2 = man_f_val
                    fab_disp = f"{fmt_ru(fab_eff_m2, 3).rstrip('0').rstrip(',')}*"
                else:
                    fab_eff_m2 = fab_base_m2 * c_base * rc_eff
                    fab_disp = fmt_ru(fab_eff_m2, 3).rstrip('0').rstrip(',') if fab_eff_m2 > 0 else '0'

            l_unit_fab = fab_eff_m2 * area_1u
            l_unit = l_unit_install + l_unit_fab

            l_m2 = (l_unit / area_1u) if area_1u > 0 else 0.0
            l_m3 = (l_unit / vol_1u) if vol_1u > 0 else 0.0

            area_tot, vol_tot, hrs_tot = area_1u * qty_val, vol_1u * qty_val, l_unit * qty_val
            fab_hrs_tot = l_unit_fab * qty_val
            exact_by_row[iid] = (l_unit, l_m2, l_m3, area_tot, vol_tot, hrs_tot, fab_eff_m2)

            copy_m2_icon = '📋' if l_m2 > 0 else ''
            copy_m3_icon = '📋' if l_m3 > 0 else ''

            if is_minvata:
                tv.item(iid, values=(
                    dn_s.strip(), od_s.strip(), th_s.strip(), str(layers_cnt), qty_s.strip(), rc_disp,
                    fmt_trunc2(l_unit), '📋',
                    fmt_trunc2(l_m2) if l_m2 > 0 else '—', copy_m2_icon,
                    fmt_trunc2(l_m3) if l_m3 > 0 else '—', copy_m3_icon,
                    fmt_ru(area_tot, 2) if qty_val > 0 else '',
                    fmt_ru(vol_tot, 3) if qty_val > 0 else '',
                    fmt_ru(hrs_tot, 2) if qty_val > 0 else '',
                    comm_s,
                ), tags=())
            elif has_fab:
                tv.item(iid, values=(
                    dn_s.strip(), od_s.strip(), th_s.strip(), qty_s.strip(), rc_disp, fab_disp,
                    fmt_trunc2(l_unit), '📋',
                    fmt_trunc2(l_m2) if l_m2 > 0 else '—', copy_m2_icon,
                    fmt_trunc2(l_m3) if l_m3 > 0 else '—', copy_m3_icon,
                    fmt_ru(area_tot, 2) if qty_val > 0 else '',
                    fmt_ru(vol_tot, 3) if qty_val > 0 else '',
                    fmt_ru(hrs_tot, 2) if qty_val > 0 else '',
                    comm_s,
                ), tags=())
            else:
                tv.item(iid, values=(
                    dn_s.strip(), od_s.strip(), th_s.strip(), qty_s.strip(), rc_disp,
                    fmt_trunc2(l_unit), '📋',
                    fmt_trunc2(l_m2) if l_m2 > 0 else '—', copy_m2_icon,
                    fmt_trunc2(l_m3) if l_m3 > 0 else '—', copy_m3_icon,
                    fmt_ru(area_tot, 2) if qty_val > 0 else '',
                    fmt_ru(vol_tot, 3) if qty_val > 0 else '',
                    fmt_ru(hrs_tot, 2) if qty_val > 0 else '',
                    comm_s,
                ), tags=())

            if qty_val > 0:
                tot_q += qty_val
                tot_a += area_tot
                tot_v += vol_tot
                tot_h += hrs_tot
                tot_fab_h += fab_hrs_tot
                lbl_r = rng['label']
                if lbl_r not in sum_map:
                    sum_map[lbl_r] = [0.0, 0.0, 0.0, 0.0]
                sq, sa, sv, sh = sum_map[lbl_r]
                sum_map[lbl_r] = [sq + qty_val, sa + area_tot, sv + vol_tot, sh + hrs_tot]

        for r_obj in sec_ranges:
            lbl_r = r_obj['label']
            if lbl_r in sum_map:
                sq, sa, sv, sh = sum_map[lbl_r]
                q_str = (str(int(sq)) if sq.is_integer() else fmt_ru(sq, 2)) if is_piece else fmt_ru(sq, 2)
                tv_sum.insert('', tk.END, values=(lbl_r, q_str, fmt_ru(sa, 2), fmt_ru(sv, 3), fmt_ru(sh, 2)))

        fab_info = f' (в т.ч. изгот. {fmt_ru(tot_fab_h, 2)} чел.-ч.)' if (has_fab and tot_fab_h > 0) else ''
        if is_piece:
            q_tot_s = str(int(tot_q)) if tot_q.is_integer() else fmt_ru(tot_q, 2)
            lbl_grand.config(
                text=f'ОБЩИЙ ИТОГ (общ. коэф. {fmt_ru(g_mult, 3)}):   Кол-во: {q_tot_s} шт.   |   Площадь: {fmt_ru(tot_a, 2)} м²   |   Объём: {fmt_ru(tot_v, 3)} м³   |   Трудозатраты: {fmt_ru(tot_h, 2)} чел.-ч.{fab_info}'
            )
        else:
            lbl_grand.config(
                text=f'ОБЩИЙ ИТОГ (общ. коэф. {fmt_ru(g_mult, 3)}):   Длина: {fmt_ru(tot_q, 2)} м.п.   |   Площадь: {fmt_ru(tot_a, 2)} м²   |   Объём: {fmt_ru(tot_v, 3)} м³   |   Трудозатраты: {fmt_ru(tot_h, 2)} чел.-ч.{fab_info}'
            )
        ensure_trailing_row()
        save_state()
        tv.after_idle(redraw_tv_grid)
        tv_sum.after_idle(redraw_sum_grid)
# --- Конец Блока 25 (из 30) ---
# ==============================================================================
# БЛОК 26 (из 30): Калькулятор раздела — строгий ввод и навигация по ячейкам
# ==============================================================================
    editor_holder = {'widget': None}
    if is_minvata:
        editable_cols = (0, 1, 2, 4, 5, 15)
        col_to_raw = {0: 0, 1: 1, 2: 2, 4: 3, 5: 4, 15: 6}
        copy_mp_col_idx = 7
        copy_m2_col_idx = 9
        copy_m3_col_idx = 11
    elif has_fab:
        editable_cols = (0, 1, 2, 3, 4, 5, 15)
        col_to_raw = {0: 0, 1: 1, 2: 2, 3: 3, 4: 4, 5: 5, 15: 6}
        copy_mp_col_idx = 7
        copy_m2_col_idx = 9
        copy_m3_col_idx = 11
    else:
        editable_cols = (0, 1, 2, 3, 4, 14)
        col_to_raw = {0: 0, 1: 1, 2: 2, 3: 3, 4: 4, 14: 6}
        copy_mp_col_idx = 6
        copy_m2_col_idx = 8
        copy_m3_col_idx = 10

    dn_choices = list(DN_TO_OD_MAP.keys())

    def close_editor(save=True):
        ed = editor_holder['widget']
        if ed is None or not ed.winfo_exists():
            editor_holder['widget'] = None
            return
        iid = getattr(ed, '_iid', None)
        c_idx = getattr(ed, '_c_idx', None)
        raw_new = ed.get().strip()
        ed.destroy()
        editor_holder['widget'] = None

        if save and iid and iid in tv.get_children():
            raw_r = get_raw_row(iid)
            r_idx = col_to_raw[c_idx]

            if c_idx == 0:
                if raw_new not in DN_TO_OD_MAP:
                    return
                if raw_r[0] != raw_new:
                    push_undo()
                    raw_r[0] = raw_new
                    raw_r[1] = get_valve_avg_od_str(raw_new) if is_valve else DN_TO_OD_MAP[raw_new][0]
                    raw_by_row[iid] = raw_r
                    recalc_all()
                return

            if c_idx == 1:
                if is_valve:
                    clean_od = eval_cell_formula(raw_new) if raw_new != '' else get_valve_avg_od_str(raw_r[0])
                    if raw_r[1] != clean_od:
                        push_undo()
                        raw_r[1] = clean_od
                        raw_by_row[iid] = raw_r
                        recalc_all()
                    return
                dn_cur = raw_r[0]
                allowed_ods = DN_TO_OD_MAP.get(dn_cur, [])
                if allowed_ods and raw_new not in allowed_ods:
                    return
                if raw_r[1] != raw_new:
                    push_undo()
                    raw_r[1] = raw_new
                    raw_by_row[iid] = raw_r
                    recalc_all()
                return

            if has_fab and not is_minvata and c_idx == 5:
                clean_fab = eval_cell_formula(raw_new) if raw_new != '' else ''
                if raw_r[5] != clean_fab:
                    push_undo()
                    raw_r[5] = clean_fab
                    raw_by_row[iid] = raw_r
                    recalc_all()
                return

            if r_idx in (2, 3, 4):
                clean_val = eval_cell_formula(raw_new)
                if r_idx == 4:
                    v_rc = parse_strict_positive(clean_val)
                    clean_val = (str(int(v_rc)) if v_rc.is_integer() else str(v_rc).replace('.', ',')) if (v_rc is not None and v_rc > 0) else '1,0'
                if raw_r[r_idx] != clean_val:
                    push_undo()
                    raw_r[r_idx] = clean_val
                    raw_by_row[iid] = raw_r
                    recalc_all()
                return

            if raw_r[r_idx] != raw_new:
                push_undo()
                raw_r[r_idx] = raw_new
                raw_by_row[iid] = raw_r
                recalc_all()

    def open_editor(iid, c_idx):
        if c_idx not in editable_cols:
            return
        close_editor(True)
        raw_r = get_raw_row(iid)

        if c_idx != 0 and not raw_r[0].strip():
            open_editor(iid, 0)
            return

        tv.see(iid)
        tv.update_idletasks()
        bbox = tv.bbox(iid, cols[c_idx])
        if not bbox:
            return
        x, y, w, h = bbox

        cur_val = raw_r[col_to_raw[c_idx]]
        is_comm_col = (c_idx == editable_cols[-1])

        if c_idx == 0:
            ed = ttk.Combobox(tv, values=dn_choices, font=('Segoe UI', 9), justify='center', state='readonly')
        elif c_idx == 1 and not is_valve:
            od_opts = DN_TO_OD_MAP.get(raw_r[0], [])
            ed = ttk.Combobox(tv, values=od_opts, font=('Segoe UI', 9), justify='center', state='readonly')
        else:
            ed = tk.Entry(tv, font=('Segoe UI', 9), justify='left' if is_comm_col else 'center', bd=0, highlightbackground='#3B82F6', highlightthickness=1)
            if not is_comm_col:
                attach_numeric_guard(ed)

        ed._iid = iid
        ed._c_idx = c_idx
        ed.place(x=x + 1, y=y + 1, width=max(1, w - 2), height=max(1, h - 2))
        if c_idx == 0 or (c_idx == 1 and not is_valve):
            if cur_val:
                ed.set(cur_val)
        else:
            ed.insert(0, cur_val)
            ed.select_range(0, tk.END)
        ed.focus_set()
        editor_holder['widget'] = ed

        def move_cell(direction):
            close_editor(True)
            ch = list(tv.get_children())
            if iid not in ch:
                return
            r_i = ch.index(iid)
            if direction == 'down' and r_i + 1 < len(ch):
                open_editor(ch[r_i + 1], c_idx)
            elif direction == 'up' and r_i > 0:
                open_editor(ch[r_i - 1], c_idx)
            elif direction == 'right':
                pos = editable_cols.index(c_idx)
                next_pos = pos + 1
                if next_pos == 1 and (is_valve or len(DN_TO_OD_MAP.get(get_raw_row(iid)[0], [])) <= 1):
                    next_pos = 2
                if next_pos < len(editable_cols):
                    open_editor(iid, editable_cols[next_pos])
                elif r_i + 1 < len(ch):
                    open_editor(ch[r_i + 1], editable_cols[0])

        if c_idx == 0 or (c_idx == 1 and not is_valve):
            ed.bind('<<ComboboxSelected>>', lambda e: move_cell('right'))
        ed.bind('<Return>', lambda e: (move_cell('down'), 'break')[1])
        ed.bind('<Tab>', lambda e: (move_cell('right'), 'break')[1])
        ed.bind('<Down>', lambda e: (move_cell('down'), 'break')[1])
        ed.bind('<Up>', lambda e: (move_cell('up'), 'break')[1])
        ed.bind('<Escape>', lambda e: close_editor(False))
        ed.bind('<FocusOut>', lambda e: close_editor(True) if not (c_idx == 0 or (c_idx == 1 and not is_valve)) else None)

    def on_tv_click(event):
        if tv.identify('region', event.x, event.y) != 'cell':
            close_editor(True)
            return
        iid = tv.identify_row(event.y)
        c_idx = int(tv.identify_column(event.x).replace('#', '')) - 1
        if not iid:
            close_editor(True)
            return
        if c_idx == copy_mp_col_idx and iid in exact_by_row:
            close_editor(True)
            val_s = fmt_exact_copy(exact_by_row[iid][0])
            parent.clipboard_clear()
            parent.clipboard_append(val_s)
            u_txt = '1 шт.' if is_piece else '1 м.п.'
            messagebox.showinfo('Скопировано', f'Норма на {u_txt} ({val_s} чел.-ч.) скопирована в буфер для Excel.')
        elif c_idx == copy_m2_col_idx and iid in exact_by_row and exact_by_row[iid][1] > 0:
            close_editor(True)
            val_s = fmt_exact_copy(exact_by_row[iid][1])
            parent.clipboard_clear()
            parent.clipboard_append(val_s)
            messagebox.showinfo('Скопировано', f'Норма на 1 м² ({val_s} чел.-ч.) скопирована в буфер для Excel.')
        elif c_idx == copy_m3_col_idx and iid in exact_by_row and exact_by_row[iid][2] > 0:
            close_editor(True)
            val_s = fmt_exact_copy(exact_by_row[iid][2])
            parent.clipboard_clear()
            parent.clipboard_append(val_s)
            messagebox.showinfo('Скопировано', f'Норма на 1 м³ ({val_s} чел.-ч.) скопирована в буфер для Excel.')
        elif c_idx in editable_cols:
            open_editor(iid, c_idx)
        else:
            close_editor(True)

    def on_global_outside_click(event):
        if not tv.winfo_exists():
            return
        ed = editor_holder['widget']
        if ed is None or not ed.winfo_exists():
            return
        w_clicked = event.widget
        if w_clicked == ed or str(w_clicked).startswith(str(ed)) or 'Combobox.popdown' in str(w_clicked):
            return
        if w_clicked == tv:
            return
        close_editor(True)
        try:
            if isinstance(w_clicked, (tk.Entry, ttk.Entry, ttk.Combobox)):
                w_clicked.focus_set()
            else:
                card.focus_set()
        except Exception:
            pass
# --- Конец Блока 26 (из 30) ---
# ==============================================================================
# БЛОК 27А (из 30): Калькулятор раздела — функции массового заполнения и копирования
# ==============================================================================
    def add_all_dn():
        close_editor(True)
        push_undo()
        for i in list(tv.get_children()):
            if not get_raw_row(i)[0].strip():
                raw_by_row.pop(i, None)
                tv.delete(i)
        cur_th = eval_cell_formula(entry_bulk_th.get()).strip()
        for dn_k, od_list in DN_TO_OD_MAP.items():
            nid = tv.insert('', tk.END, values=empty_display_tuple())
            od_default = get_valve_avg_od_str(dn_k) if is_valve else od_list[0]
            raw_by_row[nid] = [dn_k, od_default, cur_th, '', '1,0', '', '']
        recalc_all()

    def apply_bulk(r_idx, val_str):
        close_editor(True)
        v_eval = eval_cell_formula(val_str).strip()
        if not v_eval:
            return
        push_undo()
        for i in tv.get_children():
            rr = get_raw_row(i)
            if rr[0].strip():
                rr[r_idx] = v_eval
                raw_by_row[i] = rr
        recalc_all()

    def clear_bulk_col(r_idx, entry_w, state_k):
        close_editor(False)
        entry_w.delete(0, tk.END)
        state_obj[state_k] = ''
        push_undo()
        for i in tv.get_children():
            rr = get_raw_row(i)
            rr[r_idx] = ''
            raw_by_row[i] = rr
        recalc_all()

    def copy_details():
        close_editor(True)
        lines = []
        for iid in tv.get_children():
            rr = get_raw_row(iid)
            if not rr[0].strip() or iid not in exact_by_row:
                continue
            vals = list(tv.item(iid)['values'])
            l_mp, l_m2, l_m3, a_t, v_t, h_t, fab_m2_v = exact_by_row[iid]
            if is_minvata:
                lines.append('\t'.join([
                    str(vals[0]), str(vals[1]), str(vals[2]), str(vals[3]), str(vals[4]), str(vals[5]),
                    fmt_exact_copy(l_mp), fmt_exact_copy(l_m2), fmt_exact_copy(l_m3),
                    fmt_exact_copy(a_t), fmt_exact_copy(v_t), fmt_exact_copy(h_t), str(vals[15]),
                ]))
            elif has_fab:
                lines.append('\t'.join([
                    str(vals[0]), str(vals[1]), str(vals[2]), str(vals[3]), str(vals[4]),
                    fmt_exact_copy(fab_m2_v),
                    fmt_exact_copy(l_mp), fmt_exact_copy(l_m2), fmt_exact_copy(l_m3),
                    fmt_exact_copy(a_t), fmt_exact_copy(v_t), fmt_exact_copy(h_t), str(vals[15]),
                ]))
            else:
                lines.append('\t'.join([
                    str(vals[0]), str(vals[1]), str(vals[2]), str(vals[3]), str(vals[4]),
                    fmt_exact_copy(l_mp), fmt_exact_copy(l_m2), fmt_exact_copy(l_m3),
                    fmt_exact_copy(a_t), fmt_exact_copy(v_t), fmt_exact_copy(h_t), str(vals[14]),
                ]))
        if not lines:
            messagebox.showinfo('Пусто', 'Таблица пуста.')
            return
        parent.clipboard_clear()
        parent.clipboard_append('\n'.join(lines))
        messagebox.showinfo('Скопировано', 'Подробная таблица скопирована в буфер для Excel.')

    def _clear_all():
        close_editor(False)
        push_undo()
        raw_by_row.clear()
        for i in tv.get_children():
            tv.delete(i)
        var_coef.set(False)
        var_height.set(False)
        var_cramped.set(False)
        entry_coef.set_excel_raw('1,15')
        entry_coef_height.set_excel_raw('1,15')
        entry_coef_cramped.set_excel_raw('1,2')
        if has_fab:
            var_fab.set(False)
            entry_fab.set_excel_raw(sec_cfg['fab_default'])
        entry_bulk_th.delete(0, tk.END)
        entry_bulk_len.delete(0, tk.END)
        state_obj['bulk_th'] = ''
        state_obj['bulk_len'] = ''
        recalc_all()

    make_modern_btn(top_bar, '+ Строка', lambda: (close_editor(True), push_undo(), raw_by_row.update({tv.insert('', tk.END, values=empty_display_tuple()): ['', '', '', '', '1,0', '', '']}), recalc_all()), '#2563EB', '#1D4ED8').pack(side='left', padx=(0, 4))
    make_modern_btn(top_bar, '+ Все DN', add_all_dn, '#0284C7', '#0369A1').pack(side='left', padx=4)
    make_modern_btn(top_bar, '↩ Назад', undo_action, '#6366F1', '#4F46E5').pack(side='left', padx=4)
    make_modern_btn(top_bar, '🗑 Удалить строку', lambda: (close_editor(False), push_undo(), [tv.delete(i) for i in tv.selection()], recalc_all()), '#F1F5F9', '#E2E8F0', fg_col='#334155').pack(side='left', padx=4)
    make_modern_btn(top_bar, 'Очистить всё', _clear_all, '#FEE2E2', '#FECACA', fg_col='#B91C1C').pack(side='right')
# --- Конец Блока 27А (из 30) ---
# ==============================================================================
# БЛОК 27Б (из 30): Калькулятор раздела — коэффициенты, заполнение и запуск
# ==============================================================================
    chk_c = tk.Checkbutton(
        coef_bar, text='Общий коэф. к норме:', variable=var_coef, command=recalc_all,
        font=('Segoe UI', 8, 'bold'), fg='#B45309', bg='#FEF3C7', selectcolor='#FFFFFF',
        relief='flat', bd=0, padx=6, pady=2, cursor='hand2',
    )
    chk_c.pack(side='left', padx=(0, 3))
    w_c = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_c.pack(side='left', padx=(0, 10))
    entry_coef = tk.Entry(w_c, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef.insert(0, state_obj.get('coef', '1,15'))
    entry_coef.pack()
    bind_excel_coef_entry(entry_coef, recalc_all, '1,15')

    chk_h = tk.Checkbutton(
        coef_bar, text='Коэф. высоты:', variable=var_height, command=recalc_all,
        font=('Segoe UI', 8, 'bold'), fg='#1D4ED8', bg='#EFF6FF', selectcolor='#FFFFFF',
        relief='flat', bd=0, padx=6, pady=2, cursor='hand2',
    )
    chk_h.pack(side='left', padx=(0, 3))
    w_ch = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_ch.pack(side='left', padx=(0, 10))
    entry_coef_height = tk.Entry(w_ch, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef_height.insert(0, state_obj.get('coef_height', '1,15'))
    entry_coef_height.pack()
    bind_excel_coef_entry(entry_coef_height, recalc_all, '1,15')

    chk_cr = tk.Checkbutton(
        coef_bar, text='Коэф. стеснённости:', variable=var_cramped, command=recalc_all,
        font=('Segoe UI', 8, 'bold'), fg='#0F766E', bg='#CCFBF1', selectcolor='#FFFFFF',
        relief='flat', bd=0, padx=6, pady=2, cursor='hand2',
    )
    chk_cr.pack(side='left', padx=(0, 3))
    w_cc = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_cc.pack(side='left', padx=(0, 10))
    entry_coef_cramped = tk.Entry(w_cc, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_coef_cramped.insert(0, state_obj.get('coef_cramped', '1,2'))
    entry_coef_cramped.pack()
    bind_excel_coef_entry(entry_coef_cramped, recalc_all, '1,2')

    if has_fab:
        chk_fab = tk.Checkbutton(
            coef_bar, text='Изготовление (чел.-ч/м²):', variable=var_fab, command=recalc_all,
            font=('Segoe UI', 8, 'bold'), fg='#6D28D9', bg='#EDE9FE', selectcolor='#FFFFFF',
            relief='flat', bd=0, padx=6, pady=2, cursor='hand2',
        )
        chk_fab.pack(side='left', padx=(0, 3))
        w_fab = tk.Frame(coef_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
        w_fab.pack(side='left')
        entry_fab = tk.Entry(w_fab, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
        entry_fab.insert(0, state_obj.get('fab_norm', sec_cfg['fab_default']))
        entry_fab.pack()
        bind_excel_coef_entry(entry_fab, recalc_all, sec_cfg['fab_default'])

    tk.Label(bulk_bar, text='МАССОВОЕ ЗАПОЛНЕНИЕ:   Толщина, мм:', font=('Segoe UI', 8, 'bold'), fg='#334155', bg='#FFFFFF').pack(side='left', padx=(0, 4))
    w_th = tk.Frame(bulk_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_th.pack(side='left', padx=(0, 3))
    entry_bulk_th = tk.Entry(w_th, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_bulk_th.insert(0, state_obj.get('bulk_th', ''))
    entry_bulk_th.pack()
    attach_numeric_guard(entry_bulk_th)

    def _on_apply_bulk_th(e=None):
        state_obj.update({'bulk_th': entry_bulk_th.get().strip()})
        apply_bulk(2, entry_bulk_th.get())
        return 'break'

    entry_bulk_th.bind('<Return>', _on_apply_bulk_th)
    make_modern_btn(bulk_bar, 'Заполнить толщину', _on_apply_bulk_th, '#0284C7', '#0369A1', padx=7, pady=2).pack(side='left', padx=(0, 2))
    make_modern_btn(bulk_bar, '✕', lambda: clear_bulk_col(2, entry_bulk_th, 'bulk_th'), '#FEE2E2', '#FECACA', fg_col='#B91C1C', padx=5, pady=2).pack(side='left', padx=(0, 14))

    bulk_q_lbl = 'Кол-во, шт.:' if is_piece else 'Длина, м.п.:'
    bulk_q_btn = 'Заполнить кол-во' if is_piece else 'Заполнить длину'

    tk.Label(bulk_bar, text=bulk_q_lbl, font=('Segoe UI', 8, 'bold'), fg='#334155', bg='#FFFFFF').pack(side='left', padx=(0, 4))
    w_ln = tk.Frame(bulk_bar, bg='#F8FAFC', highlightbackground='#CBD5E1', highlightthickness=1, padx=2, pady=1)
    w_ln.pack(side='left', padx=(0, 3))
    entry_bulk_len = tk.Entry(w_ln, width=6, font=('Segoe UI', 9, 'bold'), fg='#0F172A', bg='#F8FAFC', relief='flat', bd=0, justify='center')
    entry_bulk_len.insert(0, state_obj.get('bulk_len', ''))
    entry_bulk_len.pack()
    attach_numeric_guard(entry_bulk_len)

    def _on_apply_bulk_len(e=None):
        state_obj.update({'bulk_len': entry_bulk_len.get().strip()})
        apply_bulk(3, entry_bulk_len.get())
        return 'break'

    entry_bulk_len.bind('<Return>', _on_apply_bulk_len)
    make_modern_btn(bulk_bar, bulk_q_btn, _on_apply_bulk_len, '#0891B2', '#0E7490', padx=7, pady=2).pack(side='left', padx=(0, 2))
    make_modern_btn(bulk_bar, '✕', lambda: clear_bulk_col(3, entry_bulk_len, 'bulk_len'), '#FEE2E2', '#FECACA', fg_col='#B91C1C', padx=5, pady=2).pack(side='left')

    make_modern_btn(col_btn_bar, '📋 Копировать подробную (Excel)', copy_details, '#334155', '#1E293B', padx=10).pack(side='right')

    sum_open = {'open': False}

    def toggle_sum():
        sum_open['open'] = not sum_open['open']
        if sum_open['open']:
            btn_tog.config(text='▴ Скрыть итоги по диапазонам')
            sum_wrap.pack(fill='x', pady=(4, 0))
            tv_sum.after(40, redraw_sum_grid)
        else:
            btn_tog.config(text='▾ Показать итоги по диапазонам')
            sum_wrap.pack_forget()
        tv.after(40, redraw_tv_grid)

    btn_tog = make_modern_btn(s_bar, '▾ Показать итоги по диапазонам', toggle_sum, '#CBD5E1', '#94A3B8', fg_col='#0F172A', padx=10, pady=2)
    btn_tog.pack(side='left')

    tv.bind('<Button-1>', on_tv_click)
    top_win = parent.winfo_toplevel()
    top_win.bind('<Control-z>', undo_action)
    top_win.bind('<Button-1>', on_global_outside_click)

    for r_v in state_obj.get('rows', [['', '', '', '', '1,0', '', ''] for _ in range(8)]):
        nid = tv.insert('', tk.END, values=empty_display_tuple())
        raw_by_row[nid] = normalize_raw_row(r_v)
    recalc_all()
# --- Конец Блока 27Б (из 30) ---
# ==============================================================================
# БЛОК 28 (из 30): Экспорт и импорт всего проекта в Excel (.xlsx)
# ==============================================================================
def export_full_project_to_excel(parent_win):
    try:
        import json
        import openpyxl
    except ImportError:
        messagebox.showerror('Требуется openpyxl', 'Установите библиотеку openpyxl: pip install openpyxl')
        return

    file_path = filedialog.asksaveasfilename(
        parent=parent_win,
        title='Сохранить расчёты проекта в Excel',
        defaultextension='.xlsx',
        initialfile='Расчет_трудозатрат_Теплоизоляция.xlsx',
        filetypes=[('Книга Excel (*.xlsx)', '*.xlsx')],
    )
    if not file_path:
        return

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = 'ИТОГО (Сводная)'

    sm = APP_STATE.get('summary_mix', make_default_summary_state())
    use_m = bool(sm.get('mat_minvata', True))
    use_c = bool(sm.get('mat_cover', True))
    u_mode = str(sm.get('unit_mode', 'mp'))
    u_idx = {'mp': 0, 'm2': 1, 'm3': 2}.get(u_mode, 0)
    u_lbl = {'mp': 'чел.-ч/м.п.', 'm2': 'чел.-ч/м²', 'm3': 'чел.-ч/м³'}[u_mode]

    hdr_sum = ['Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', 'Коэф. поз.']
    if use_m:
        hdr_sum.append(f'Минвата ({u_lbl})')
    if use_c:
        hdr_sum.append(f'Покровный слой ({u_lbl})')
    if use_m and use_c:
        hdr_sum.append(f'Средняя норма ({u_lbl})')
    hdr_sum.append('Комментарий')
    ws_sum.append(hdr_sum)

    ps = (parse_strict_positive(sm.get('pct_straight', '70')) or 0.0) / 100.0
    pf = (parse_strict_positive(sm.get('pct_fittings', '20')) or 0.0) / 100.0
    pv = (parse_strict_positive(sm.get('pct_valves', '10')) or 0.0) / 100.0
    cb_s = (parse_strict_positive(sm.get('coef', '1,15')) or 1.0) if sm.get('coef_on') else 1.0
    ch_s = (parse_strict_positive(sm.get('coef_height', '1,15')) or 1.0) if sm.get('height_on') else 1.0
    cc_s = (parse_strict_positive(sm.get('coef_cramped', '1,2')) or 1.0) if sm.get('cramped_on') else 1.0
    fb_s = (parse_strict_positive(sm.get('fab_norm', '0,25')) or 0.0) if sm.get('fab_on') else 0.0

    for r in sm.get('rows', []):
        lst = list(r)
        if len(lst) >= 7:
            dn_s, od_s, th_s, rc_s, comm_s = lst[0], lst[1], lst[2], lst[5], lst[6]
        else:
            dn_s, od_s, th_s, rc_s, comm_s = (lst + ['', '', '', '1,0', ''])[:5]
        if not str(dn_s).strip():
            continue
        od_mm = parse_strict_positive(od_s) or 0.0
        th_mm = parse_strict_positive(th_s) or 0.0
        rc_e = parse_strict_positive(rc_s) or 1.0
        nd = compute_weighted_norms_dict(dn_s, od_mm, th_mm, rc_e, ps, pf, pv, cb_s, ch_s, cc_s, fb_s)
        if nd is not None:
            row_out = [dn_s, od_mm, th_mm, rc_e]
            if use_m:
                row_out.append(nd['minvata'][u_idx])
            if use_c:
                row_out.append(nd['cover'][u_idx])
            if use_m and use_c:
                row_out.append(nd['total'][u_idx])
            row_out.append(comm_s)
            ws_sum.append(row_out)

    for sec_key, sec_cfg in SECTION_DEFAULTS.items():
        ws = wb.create_sheet(title=sec_cfg['excel_sheet'])
        sec_mode = sec_cfg.get('mode', 'straight')
        is_minv = bool(sec_cfg.get('is_minvata', False))
        is_piece = sec_mode in ('fittings', 'valves')
        has_fab = bool(sec_cfg.get('has_fabrication', False))

        qty_col = 'Кол-во, шт.' if is_piece else 'Длина, м.п.'
        norm_col = 'Чел.-ч / шт.' if is_piece else 'Чел.-ч / м.п.'

        if is_minv:
            ws.append([
                'Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', 'Слои', qty_col, 'Коэф. поз.',
                norm_col, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий',
            ])
        elif has_fab:
            ws.append([
                'Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', qty_col, 'Коэф. поз.', 'Изгот. чел.-ч/м²',
                norm_col, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий',
            ])
        else:
            ws.append([
                'Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', qty_col, 'Коэф. поз.',
                norm_col, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий',
            ])

        st = APP_STATE[sec_key]
        sec_ranges = build_section_ranges(sec_key)
        l_on = bool(st.get('layers_on', True)) if is_minv else False
        l_step = parse_strict_positive(st.get('layer_step_mm', '100')) or 100.0
        c_base = (parse_strict_positive(st.get('coef', '1,15')) or 1.0) if st.get('coef_on') else 1.0
        c_h = (parse_strict_positive(st.get('coef_height', '1,15')) or 1.0) if st.get('height_on') else 1.0
        c_cr = (parse_strict_positive(st.get('coef_cramped', '1,2')) or 1.0) if st.get('cramped_on') else 1.0
        g_mult = c_base * c_h * c_cr
        fab_base_m2 = (parse_strict_positive(st.get('fab_norm', sec_cfg['fab_default'])) or 0.0) if (has_fab and st.get('fab_on')) else 0.0

        for r in st.get('rows', []):
            lst = list(r)
            if len(lst) == 6:
                dn_s, od_s, th_s, qty_s, rcoef_s, comm_s = lst
                man_fab_s = ''
            else:
                dn_s, od_s, th_s, qty_s, rcoef_s, man_fab_s, comm_s = (lst + ['', '', '', '', '1,0', '', ''])[:7]

            rng = match_dn_range_for_section(dn_s, sec_ranges)
            if rng is None:
                continue
            od_mm = parse_strict_positive(od_s) or 0.0
            th_mm = parse_strict_positive(th_s) or 0.0
            qty_val = parse_strict_positive(qty_s) or 0.0
            rc_eff = parse_strict_positive(rcoef_s) or 1.0
            layers_c = calc_minvata_layers(th_mm, l_on, l_step) if is_minv else 1
            d_m, th_m = od_mm / 1000.0, th_mm / 1000.0

            if sec_mode == 'fittings':
                u_len = get_elbow_length_m(dn_s)
            elif sec_mode == 'valves':
                u_len = get_valve_avg_len_m(dn_s)
            else:
                u_len = 1.0

            a1 = (math.pi * (d_m + 2 * th_m) * u_len) if od_mm > 0 else 0.0
            v1 = (math.pi * (d_m + th_m) * th_m * u_len) if (od_mm > 0 and th_mm > 0) else 0.0

            man_f_val = parse_strict_positive(man_fab_s) if str(man_fab_s).strip() != '' else None
            fab_eff_m2 = man_f_val if (has_fab and man_f_val is not None) else (fab_base_m2 * c_base * rc_eff)
            l_u = (rng['norm_team'] * layers_c * g_mult * rc_eff) + (fab_eff_m2 * a1 if has_fab else 0.0)
            l_m2 = (l_u / a1) if a1 > 0 else 0.0
            l_m3 = (l_u / v1) if v1 > 0 else 0.0

            if is_minv:
                ws.append([dn_s, od_mm, th_mm, layers_c, qty_val, rc_eff, l_u, l_m2, l_m3, a1 * qty_val, v1 * qty_val, l_u * qty_val, comm_s])
            elif has_fab:
                ws.append([dn_s, od_mm, th_mm, qty_val, rc_eff, fab_eff_m2, l_u, l_m2, l_m3, a1 * qty_val, v1 * qty_val, l_u * qty_val, comm_s])
            else:
                ws.append([dn_s, od_mm, th_mm, qty_val, rc_eff, l_u, l_m2, l_m3, a1 * qty_val, v1 * qty_val, l_u * qty_val, comm_s])

    ws_meta = wb.create_sheet(title='_ТИ_данные')
    ws_meta.sheet_state = 'hidden'
    ws_meta['A1'] = json.dumps(APP_STATE, ensure_ascii=False)
    wb.save(file_path)
    messagebox.showinfo('Выгрузка завершена', f'Проект сохранён в файл:\n{file_path}')


def import_project_from_excel(parent_win, refresh_cb):
    try:
        import json
        import openpyxl
    except ImportError:
        messagebox.showerror('Требуется openpyxl', 'Установите библиотеку openpyxl: pip install openpyxl')
        return

    file_path = filedialog.askopenfilename(
        parent=parent_win,
        title='Выберите файл проекта Excel (.xlsx)',
        filetypes=[('Книга Excel (*.xlsx)', '*.xlsx')],
    )
    if not file_path:
        return
    wb = openpyxl.load_workbook(file_path, data_only=True)
    if '_ТИ_данные' in wb.sheetnames and wb['_ТИ_данные']['A1'].value:
        APP_STATE.update(json.loads(wb['_ТИ_данные']['A1'].value))
        refresh_cb()
        messagebox.showinfo('Загружено', 'Данные проекта успешно загружены из Excel!')
# --- Конец Блока 28 (из 30) ---
# ==============================================================================
# БЛОК 29А (из 30): Главное окно, левая панель и функции оглавления
# ==============================================================================
prev_win = globals().get('root')
if prev_win is not None:
    try:
        prev_win.destroy()
    except Exception:
        pass

BG_MAIN, BG_CARD, BORDER_SOFT = '#E6ECF3', '#F5F8FC', '#DDE5EF'
ACCENT_BLUE, ACCENT_ORANGE, TEXT_DARK = '#1D4ED8', '#F97316', '#0F172A'

root = tk.Tk()
root.title('Справочник трудозатрат — Теплоизоляция')
root.geometry('1360x800')
try:
    root.state('zoomed')
except Exception:
    pass
root.configure(bg=BG_MAIN)
root.lift()
root.attributes('-topmost', True)
root.after_idle(root.attributes, '-topmost', False)

init_modern_table_style()

paned = tk.PanedWindow(root, orient='horizontal', bg=BG_MAIN, sashwidth=6, sashrelief='flat', bd=0)
paned.pack(fill='both', expand=True, padx=10, pady=10)

left_panel = tk.Frame(paned, bg=BG_CARD, highlightbackground=BORDER_SOFT, highlightthickness=1, bd=0)
paned.add(left_panel, minsize=360, width=410)

right_panel = tk.Frame(paned, bg=BG_MAIN)
paned.add(right_panel, minsize=650)

toc_state = {'visible': True, 'saved_width': 410}
cat_controllers = []
expand_state = {'open': True}
nav_btns = {}
active_holder = {'current': None}


def toggle_toc(e=None):
    if toc_state['visible']:
        toc_state['saved_width'] = max(360, left_panel.winfo_width())
        paned.forget(left_panel)
        toc_state['visible'] = False
        btn_show_toc.pack(side='left', padx=(0, 8))
    else:
        btn_show_toc.pack_forget()
        paned.add(left_panel, before=right_panel, minsize=360, width=toc_state['saved_width'])
        toc_state['visible'] = True


def toggle_expand_all():
    expand_state['open'] = not expand_state['open']
    for fn in cat_controllers:
        fn(expand_state['open'])
    btn_exp.config(text='▴ Свернуть' if expand_state['open'] else '▾ Раскрыть')


def reset_all():
    if messagebox.askyesno('Сброс', 'Очистить все введённые данные в проекте?'):
        for sk in SECTION_DEFAULTS:
            APP_STATE[sk] = make_default_section_state(sk)
        APP_STATE['summary_mix'] = make_default_summary_state()
        select_section(active_holder['current'] or 'О программе / Назначение')


toc_hdr = tk.Frame(left_panel, bg=BG_CARD, padx=10, pady=9)
toc_hdr.pack(fill='x')
tk.Label(toc_hdr, text='Оглавление', font=('Segoe UI', 12, 'bold'), fg=TEXT_DARK, bg=BG_CARD).pack(side='left')
make_modern_btn(toc_hdr, '◀ Скрыть', toggle_toc, '#E2E8F0', '#CBD5E1', fg_col='#1E293B', padx=6, pady=3).pack(side='right', padx=(3, 0))
btn_exp = make_modern_btn(toc_hdr, '▴ Свернуть', toggle_expand_all, '#EFF6FF', '#DBEAFE', fg_col='#1D4ED8', padx=6, pady=3)
btn_exp.pack(side='right', padx=(3, 0))
make_modern_btn(toc_hdr, 'Сброс', reset_all, '#FEE2E2', '#FECACA', fg_col='#B91C1C', padx=6, pady=3).pack(side='right', padx=(3, 0))
tk.Frame(left_panel, height=2, bg='#FDBA74').pack(fill='x', padx=10)

toc_inner = tk.Frame(left_panel, bg=BG_CARD, padx=10, pady=8)
toc_inner.pack(fill='both', expand=True)
# --- Конец Блока 29А (из 30) ---
# ==============================================================================
# БЛОК 29Б (из 30): Шапка с логотипом, иконки и переключение разделов
# ==============================================================================
header_card = tk.Frame(right_panel, bg=BG_CARD, highlightbackground=BORDER_SOFT, highlightthickness=1, bd=0, padx=14, pady=9)
header_card.pack(fill='x', padx=8, pady=(0, 10))

btn_show_toc = make_modern_btn(header_card, '☰ Оглавление', toggle_toc, '#EFF6FF', '#DBEAFE', fg_col='#1D4ED8', padx=10, pady=6)

logo_box = tk.Frame(header_card, bg='white', padx=10, pady=5)
logo_box.pack(side='left')

meipass_dir = getattr(sys, '_MEIPASS', None)
base_dir = os.path.dirname(os.path.abspath(__file__)) if '__file__' in globals() else os.getcwd()
logo_paths = [p for p in (
    os.path.join(meipass_dir, 'logo.png') if meipass_dir else None,
    r'D:\17200\Работа\2. ПТУ\0. Нормативы для расчёта\В этом файле корректируем\Программа\logo.png',
    os.path.join(base_dir, 'logo.png'),
) if p]
logo_loaded = False
for p in logo_paths:
    if os.path.exists(p):
        try:
            pil_img = Image.open(p)
            target_h = 48
            ratio = target_h / float(pil_img.height)
            pil_img = pil_img.resize((int(pil_img.width * ratio), target_h), Image.Resampling.LANCZOS)
            tk_logo = ImageTk.PhotoImage(pil_img)
            lbl_logo = tk.Label(logo_box, image=tk_logo, bg='white')
            lbl_logo.image = tk_logo
            lbl_logo.pack()
            logo_loaded = True
            break
        except Exception:
            pass

if not logo_loaded:
    tk.Label(logo_box, text='ВЕЛЕССТРОЙ', font=('Arial', 16, 'bold'), fg='#1b4f8c', bg='white').pack(anchor='w')
    tk.Label(logo_box, text='   МОНТАЖ   ', font=('Arial', 7, 'bold'), fg='white', bg=ACCENT_ORANGE).pack(fill='x')

tk.Frame(header_card, width=1, bg='#DCE3EC').pack(side='left', fill='y', padx=(14, 14), pady=4)

export_box = tk.Frame(header_card, bg=BG_CARD)
export_box.pack(side='right', padx=(10, 0))
btn_imp = make_modern_btn(export_box, '📂 Загрузить проект\nиз Excel', lambda: import_project_from_excel(root, lambda: select_section(active_holder['current'])), '#0284C7', '#0369A1', padx=10, pady=5)
btn_imp.config(justify='center')
btn_imp.pack(side='left', padx=(0, 6))
btn_exp_xl = make_modern_btn(export_box, '📥 Выгрузить проект\nв Excel', lambda: export_full_project_to_excel(root), '#15803D', '#166534', padx=10, pady=5)
btn_exp_xl.config(justify='center')
btn_exp_xl.pack(side='left')

banner_box = tk.Frame(header_card, bg='#EDF2F8', bd=0, padx=14, pady=10)
banner_box.pack(side='right', fill='x', expand=True)
tk.Label(
    banner_box,
    text='Справочник нормативных трудозатрат на теплоизоляционные работы',
    font=('Segoe UI', 14, 'bold'), fg='#1b4f8c', bg='#EDF2F8', justify='center',
).pack(fill='x', expand=True)

title_row = tk.Frame(right_panel, bg=BG_MAIN)
title_row.pack(fill='x', padx=12, pady=(0, 4))
tk.Frame(title_row, width=4, height=20, bg=ACCENT_ORANGE).pack(side='left', padx=(0, 8))
lbl_sec_title = tk.Label(title_row, text='О программе / Назначение', font=('Segoe UI', 13, 'bold'), fg=TEXT_DARK, bg=BG_MAIN, anchor='w')
lbl_sec_title.pack(side='left', fill='x')

content_area = tk.Frame(right_panel, bg=BG_MAIN)
content_area.pack(fill='both', expand=True)


def draw_toc_icon(parent_w, kind, bg_col):
    cv = tk.Canvas(parent_w, width=22, height=22, bg=bg_col, highlightthickness=0, bd=0)
    if kind == 'info':
        cv.create_oval(3, 3, 19, 19, fill='#2563EB', outline='#1D4ED8', width=1)
        cv.create_text(11, 11, text='i', fill='white', font=('Segoe UI', 10, 'bold'))
    elif kind == 'summary':
        cv.create_oval(2, 2, 20, 20, fill='#D97706', outline='#B45309', width=1)
        cv.create_rectangle(7, 12, 9, 16, fill='white', outline='')
        cv.create_rectangle(10, 9, 12, 16, fill='white', outline='')
        cv.create_rectangle(13, 6, 15, 16, fill='white', outline='')
    elif kind == 'pipe':
        cv.create_rectangle(2, 7, 20, 15, fill='#3B82F6', outline='#1D4ED8', width=1)
        cv.create_line(2, 11, 20, 11, fill='#DBEAFE', width=1)
    elif kind == 'elbow':
        cv.create_arc(4, 4, 24, 24, start=90, extent=90, style='arc', outline='#16A34A', width=6)
        cv.create_arc(4, 4, 24, 24, start=90, extent=90, style='arc', outline='#BBF7D0', width=1)
    elif kind == 'valve':
        cv.create_polygon(3, 6, 11, 11, 3, 16, fill='#7C3AED', outline='#5B21B6')
        cv.create_polygon(19, 6, 11, 11, 19, 16, fill='#7C3AED', outline='#5B21B6')
        cv.create_line(11, 11, 11, 4, fill='#5B21B6', width=2)
        cv.create_line(6, 4, 16, 4, fill='#5B21B6', width=2)
    elif kind == 'book':
        cv.create_rectangle(4, 3, 18, 19, fill='#EA580C', outline='#C2410C', width=1)
        cv.create_line(7, 7, 15, 7, fill='white', width=1)
        cv.create_line(7, 11, 15, 11, fill='white', width=1)
        cv.create_line(7, 15, 13, 15, fill='white', width=1)
    return cv


def select_section(title):
    root.unbind('<Control-z>')
    root.unbind('<Button-1>')

    prev = active_holder['current']
    if prev and prev in nav_btns:
        d = nav_btns[prev]
        d['row'].config(bg=d['bg_def'], highlightbackground=d['brd_def'])
        d['ind'].config(bg=d['ind_def'])
        d['lbl'].config(bg=d['bg_def'], fg=d['fg_def'])
        if d['icon']:
            d['icon'].config(bg=d['bg_def'])

    active_holder['current'] = title
    if title in nav_btns:
        d = nav_btns[title]
        d['row'].config(bg='#DCEAFE', highlightbackground='#3B82F6')
        d['ind'].config(bg=ACCENT_ORANGE)
        d['lbl'].config(bg='#DCEAFE', fg='#1E3A8A')
        if d['icon']:
            d['icon'].config(bg='#DCEAFE')

    lbl_sec_title.config(text=title)
    for w in content_area.winfo_children():
        w.destroy()

    if title == 'О программе / Назначение':
        build_welcome_view(content_area, select_section)
    elif title == 'ИТОГО: Сводная норма':
        build_summary_mix_calculator(content_area)
    elif title == 'Минвата: Прямые участки':
        build_section_calculator(content_area, 'minvata_straight')
    elif title == 'Покровный слой: Прямые участки':
        build_section_calculator(content_area, 'cover_straight')
    elif title == 'Минвата: Фитинги':
        build_section_calculator(content_area, 'minvata_fittings')
    elif title == 'Покровный слой: Фитинги':
        build_section_calculator(content_area, 'cover_fittings')
    elif title == 'Минвата: ЗРА и ФС':
        build_section_calculator(content_area, 'minvata_valves')
    elif title == 'Покровный слой: ЗРА и ФС':
        build_section_calculator(content_area, 'cover_valves')
    elif title == 'Коды изоляции (типы)':
        build_insulation_codes_view(content_area)
    elif title == 'Каталог материалов':
        build_materials_catalog_view(content_area)
    elif title == 'Конструктивные узлы':
        build_assembly_nodes_view(content_area)
    elif title == 'Диапазоны диаметров (DN)':
        build_reference_view(content_area)
    elif title == 'Длины отводов':
        build_elbow_lengths_view(content_area)
    elif title == 'Средние размеры ФС/ЗРА':
        build_valve_flange_avg_view(content_area)
    elif title == 'Слои: PIR (CINI)':
        build_layers_breakdown_view(content_area, 'pir')
    elif title == 'Слои: Пеностекло CG (CINI)':
        build_layers_breakdown_view(content_area, 'cg')
    elif title == 'Слои: Минвата':
        build_layers_breakdown_view(content_area, 'minvata')
# --- Конец Блока 29Б (из 30) ---
# ==============================================================================
# БЛОК 30 (из 30): Наполнение левого оглавления и запуск главного цикла
# ==============================================================================
def add_nav_item(parent_box, title, icon_kind=None, style_mode='normal'):
    if style_mode == 'summary':
        bg_def, brd_def, ind_def, fg_def = '#FFFBEB', '#F59E0B', '#F59E0B', '#92400E'
        fnt = ('Segoe UI', 10, 'bold')
        py_out, py_in = (5, 4), 8
    elif style_mode == 'info':
        bg_def, brd_def, ind_def, fg_def = '#EDF2F8', '#CBD5E1', '#94A3B8', TEXT_DARK
        fnt = ('Segoe UI', 10, 'bold')
        py_out, py_in = (3, 2), 7
    else:
        bg_def, brd_def, ind_def, fg_def = '#FFFFFF', '#E2E8F0', '#FFFFFF', '#1E293B'
        fnt = ('Segoe UI', 9, 'bold')
        py_out, py_in = (2, 2), 6

    row = tk.Frame(parent_box, bg=bg_def, highlightbackground=brd_def, highlightthickness=1, cursor='hand2')
    row.pack(fill='x', pady=py_out)
    ind = tk.Frame(row, width=4, bg=ind_def)
    ind.pack(side='left', fill='y')

    ic = None
    if icon_kind:
        ic = draw_toc_icon(row, icon_kind, bg_def)
        ic.pack(side='left', padx=(8, 4), pady=py_in - 2)
        disp_text = title
        pad_x_lbl = 4
    else:
        disp_text = f'•  {title}'
        pad_x_lbl = 10

    lbl = tk.Label(row, text=disp_text, font=fnt, fg=fg_def, bg=bg_def, anchor='w', padx=pad_x_lbl, pady=py_in, cursor='hand2')
    lbl.pack(side='left', fill='x', expand=True)

    nav_btns[title] = {
        'row': row, 'ind': ind, 'lbl': lbl, 'icon': ic,
        'bg_def': bg_def, 'brd_def': brd_def, 'ind_def': ind_def, 'fg_def': fg_def,
    }

    def on_enter(e):
        if active_holder['current'] != title:
            row.config(bg='#F1F5F9')
            lbl.config(bg='#F1F5F9')
            if ic:
                ic.config(bg='#F1F5F9')

    def on_leave(e):
        if active_holder['current'] != title:
            row.config(bg=bg_def)
            lbl.config(bg=bg_def)
            if ic:
                ic.config(bg=bg_def)

    widgets = [row, ind, lbl] + ([ic] if ic else [])
    for w in widgets:
        w.bind('<Button-1>', lambda e, t=title: select_section(t))
        w.bind('<Enter>', on_enter)
        w.bind('<Leave>', on_leave)


def add_main_category(title, icon_kind, bg_badge, fg_badge, line_col):
    wrap = tk.Frame(toc_inner, bg=BG_CARD)
    wrap.pack(fill='x', pady=(8, 2))
    hdr = tk.Frame(wrap, bg=bg_badge, highlightbackground=line_col, highlightthickness=1, padx=8, pady=6, cursor='hand2')
    hdr.pack(fill='x')
    arr = tk.Label(hdr, text='▾', font=('Segoe UI', 10, 'bold'), fg=fg_badge, bg=bg_badge, width=2)
    arr.pack(side='left')
    ic = draw_toc_icon(hdr, icon_kind, bg_badge)
    ic.pack(side='left', padx=(0, 6))
    lbl = tk.Label(hdr, text=title, font=('Segoe UI', 9, 'bold'), fg=fg_badge, bg=bg_badge, anchor='w')
    lbl.pack(side='left', fill='x', expand=True)

    body = tk.Frame(wrap, bg=BG_CARD)
    body.pack(fill='x', padx=(10, 0), pady=(4, 2))
    tk.Frame(body, width=2, bg=line_col).pack(side='left', fill='y', padx=(0, 8))
    inner = tk.Frame(body, bg=BG_CARD)
    inner.pack(side='left', fill='x', expand=True)

    st = {'open': True}

    def set_open(val):
        st['open'] = bool(val)
        if st['open']:
            arr.config(text='▾')
            body.pack(fill='x', padx=(10, 0), pady=(4, 2))
        else:
            arr.config(text='▸')
            body.pack_forget()

    cat_controllers.append(set_open)

    for w in (hdr, arr, ic, lbl):
        w.bind('<Button-1>', lambda e: set_open(not st['open']))
    return inner


add_nav_item(toc_inner, 'О программе / Назначение', icon_kind='info', style_mode='info')
add_nav_item(toc_inner, 'ИТОГО: Сводная норма', icon_kind='summary', style_mode='summary')

cat_straight = add_main_category('ПРЯМЫЕ УЧАСТКИ', 'pipe', '#EFF6FF', '#1E40AF', '#93C5FD')
add_nav_item(cat_straight, 'Минвата: Прямые участки')
add_nav_item(cat_straight, 'Покровный слой: Прямые участки')

cat_fittings = add_main_category('ФИТИНГИ', 'elbow', '#F0FDF4', '#166534', '#86EFAC')
add_nav_item(cat_fittings, 'Минвата: Фитинги')
add_nav_item(cat_fittings, 'Покровный слой: Фитинги')

cat_valves = add_main_category('ЗРА И ФЛАНЦЕВЫЕ СОЕДИНЕНИЯ', 'valve', '#F5F3FF', '#5B21B6', '#C4B5FD')
add_nav_item(cat_valves, 'Минвата: ЗРА и ФС')
add_nav_item(cat_valves, 'Покровный слой: ЗРА и ФС')

cat_aux = add_main_category('ВСПОМОГАТЕЛЬНЫЙ', 'book', '#FFF7ED', '#C2410C', '#FDBA74')
add_nav_item(cat_aux, 'Коды изоляции (типы)')
add_nav_item(cat_aux, 'Каталог материалов')
add_nav_item(cat_aux, 'Конструктивные узлы')
add_nav_item(cat_aux, 'Диапазоны диаметров (DN)')
add_nav_item(cat_aux, 'Длины отводов')
add_nav_item(cat_aux, 'Средние размеры ФС/ЗРА')
add_nav_item(cat_aux, 'Слои: PIR (CINI)')
add_nav_item(cat_aux, 'Слои: Пеностекло CG (CINI)')
add_nav_item(cat_aux, 'Слои: Минвата')

select_section('О программе / Назначение')
root.mainloop()
# --- Конец Блока 30 (из 30) ---
