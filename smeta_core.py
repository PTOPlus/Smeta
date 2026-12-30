# -*- coding: utf-8 -*-
"""
smeta_core.py
Бизнес-логика приложения "Сметчик PRO", не зависящая от tkinter.
"""
import math
import pandas as pd
from xlsxwriter.utility import xl_rowcol_to_cell as RC

COLS = ['Работа', 'Ед_изм_раб', 'Материал', 'Ед_изм',
        'Расход_1', 'Цена_мат_1', 'Цена_раб_1',
        'Расход_2', 'Цена_мат_2', 'Цена_раб_2']
META_COLS = COLS + ['Округл_вверх']
LEGACY_COLS = ['Работа', 'Ед_изм_раб', 'Материал', 'Ед_изм', 'Расход', 'Цена_мат', 'Цена_раб']
CALC_HEADERS = ("№", "Наименование", "Ед. изм.",
                "Норма В1", "Объём В1", "Цена В1", "Стоимость В1",
                "Норма В2", "Объём В2", "Цена В2", "Стоимость В2")
EMPTY_TOKENS = ("", "-", "0", "nan", "none", "NaN")

# Префиксы для маркировки типов строк в смете
WORK_PREFIX = "Работа: "
MATERIAL_PREFIX = "    > "  # 4 пробела + ">"
TOTAL_PREFIX = "ИТОГО ПО УЗЛУ: "
SECTION_PREFIX = "РАЗДЕЛ: "


# --------------------------------------------------------------------------
# Базовые помощники
# --------------------------------------------------------------------------
def to_float(val, default=0.0):
    """Надёжно парсит число из любого типа, поддерживает запятую как десятичный разделитель.
    
    Преобразует значение в float, обрабатывая None, NaN, пустые строки и специальные
    токены ('-', '0', 'nan', 'none'). Заменяет запятую на точку для поддержки
    русской локали.
    
    Args:
        val: значение для преобразования (str, int, float, None).
        default (float): значение по умолчанию при некорректном вводе.
        
    Returns:
        float: преобразованное значение или default при ошибке.
    """
    if val is None:
        return default
    if isinstance(val, (int, float)):
        if isinstance(val, float) and math.isnan(val):
            return default
        return float(val)
    # ✅ ИСПРАВЛЕНО: убран лишний пробел перед \xa0
    s = str(val).strip().replace('\xa0', '').replace(' ', '').replace(',', '.')
    if s == "" or s.lower() in ("nan", "none", "-"):
        return default
    try:
        return float(s)
    except ValueError:
        return default

def apply_price_koeff(price_1, price_2, koeff):
    """Подставляет цену В1 из цены В2 по коэффициенту, если В1 не задана.

    Правило автоподстановки: если цена В1 пустая или равна нулю, а цена В2
    задана (больше нуля), то цена В1 вычисляется как В2 * koeff. Во всех
    остальных случаях цена В1 возвращается без изменений.

    Args:
        price_1: текущая цена варианта 1 (число или строка).
        price_2: цена варианта 2 (число или строка).
        koeff: коэффициент автоподстановки цены В1 от В2 из настроек.

    Returns:
        float: итоговая цена В1, округлённая до 2 знаков.
    """
    p1 = to_float(price_1)
    p2 = to_float(price_2)
    if p1 <= 0 and p2 > 0:
        return round(p2 * to_float(koeff, 1.0), 2)
    return p1

def clamp_koeff(value, default=1.0):
    """Ограничивает коэффициент цены В1 от В2 диапазоном из констант.

    Значение из настроек (settings.json) может быть любым числом или даже
    нечисловым — нулевой/отрицательный коэффициент ломает автоподстановку
    цены В1. Нечисловое и неконечное (NaN/±inf) значение заменяется default:
    min(KOEFF_MAX, nan) возвращает KOEFF_MAX (сравнение с NaN ложно), поэтому
    без проверки isfinite битый settings.json утраивал бы цены.

    Args:
        value: коэффициент из настроек (число или строка).
        default (float): значение по умолчанию при некорректном вводе.

    Returns:
        float: коэффициент в допустимом диапазоне либо default.
    """
    from constants import KOEFF_MIN, KOEFF_MAX
    try:
        v = float(value)
    except (TypeError, ValueError):
        return default
    if not math.isfinite(v):
        return default
    return max(KOEFF_MIN, min(KOEFF_MAX, v))

def is_section(name) -> bool:
    """Проверяет, является ли строка разделом сметы.
    
    Args:
        name: название строки для проверки.
        
    Returns:
        bool: True если строка начинается с префикса 'РАЗДЕЛ: '.
    """
    return str(name).strip().startswith(SECTION_PREFIX)

def is_work(name) -> bool:
    """Проверяет, является ли строка работой в смете.
    
    Args:
        name: название строки для проверки.
        
    Returns:
        bool: True если строка начинается с префикса 'Работа:'.
    """
    return str(name).strip().startswith("Работа:")

def is_total(name) -> bool:
    """Проверяет, является ли строка итоговой (ИТОГО ПО УЗЛУ).
    
    Args:
        name: название строки для проверки.
        
    Returns:
        bool: True если строка начинается с префикса 'ИТОГО ПО УЗЛУ: '.
    """
    return str(name).strip().startswith(TOTAL_PREFIX)

def is_material(name) -> bool:
    """Проверяет, является ли строка материалом в смете.
    
    Args:
        name: название строки для проверки.
        
    Returns:
        bool: True если строка начинается с символа '>'.
    """
    return str(name).strip().startswith(">")

def clean_name(name) -> str:
    """Убирает служебные префиксы ('Работа:', '>', пробелы) из имени.
    
    Args:
        name: название с префиксом.
        
    Returns:
        str: очищенное название без префиксов и лишних пробелов.
    """
    s = str(name).strip()
    if s.startswith(WORK_PREFIX):
        s = s[len(WORK_PREFIX):]
    elif s.startswith(">"):
        s = s[1:]
    return s.strip()

# --------------------------------------------------------------------------
# Работа с базой (DataFrame)
# --------------------------------------------------------------------------
def migrate_legacy_df(df):
    """Мигрирует DataFrame из старого формата в новый с двумя вариантами цен.
    
    Если в DataFrame есть только legacy-колонки (LEGACY_COLS), создаёт новые
    колонки '_1' и '_2', копируя значения из legacy-колонок. Если формат уже новый,
    дополняет отсутствующие колонки значениями по умолчанию.
    
    Args:
        df (pd.DataFrame): DataFrame для миграции.
        
    Returns:
        pd.DataFrame: DataFrame с колонками COLS (двухвариантный формат).
    """
    has_legacy = all(c in df.columns for c in LEGACY_COLS)
    has_new = all(c in df.columns for c in COLS)

    if has_new:
        for c in COLS:
            if c not in df.columns:
                df[c] = 0.0 if c.startswith(('Расход', 'Цена')) else "-"
        return df[COLS].copy()

    if has_legacy:
        out = df.copy()
        out['Расход_1'] = out['Расход']
        out['Цена_мат_1'] = out['Цена_мат']
        out['Цена_раб_1'] = out['Цена_раб']
        out['Расход_2'] = out['Расход']
        out['Цена_мат_2'] = out['Цена_мат']
        out['Цена_раб_2'] = out['Цена_раб']
        return out[COLS].copy()

    for c in COLS:
        if c not in df.columns:
            df[c] = 0.0 if c.startswith(('Расход', 'Цена')) else "-"
    return df[COLS].copy()

def build_work_block(work_name, vol, db, next_num, db_manager=None):
    """Строит блок строк сметы для одной работы: строка работы + материалы + строка ИТОГО.
    
    Испольует либо нормализованную БД (через db_manager), либо legacy DataFrame.
    Рассчитывает стоимости материалов и работы с учётом объёма и норм расхода.
    
    Args:
        work_name (str): название работы из справочника.
        vol (float): объём работы.
        db (pd.DataFrame): DataFrame с данными справочника (legacy-формат).
        next_num (int): следующий номер строки.
        db_manager (DatabaseManager, optional): менеджер БД для работы с SQLite.
        
    Returns:
        list или None: список кортежей строк (работа, материалы, итог),
            или None если работа не найдена в базе.
    """
    if db_manager is None and db is None:
        return None

    if db_manager is not None:
        work_data = db_manager.get_work_with_materials(work_name)
        if work_data is None:
            return None
        
        work = work_data['work']
        materials = work_data['materials']
        
        unit_w = str(work['unit'])
        price_w1 = to_float(work['price_1'])
        price_w2 = to_float(work['price_2'])
        vol = to_float(vol)
        
        work_cost1 = round(vol * price_w1, 2)
        work_cost2 = round(vol * price_w2, 2)
        
        rows = [(next_num, f"{WORK_PREFIX}{work_name}", unit_w, "-", vol, price_w1, work_cost1,
                 "-", vol, price_w2, work_cost2)]
        
        mat_total1 = 0.0
        mat_total2 = 0.0
        for mat in materials:
            mat_name = str(mat['name']).strip()
            if mat_name.lower() in EMPTY_TOKENS:
                continue
            
            rashod1 = to_float(mat['consumption_1'])
            price_m1 = to_float(mat['price_1'])
            rashod2 = to_float(mat['consumption_2'])
            price_m2 = to_float(mat['price_2'])
            round_up = bool(mat.get('round_up', False))
            
            qty1 = rashod1 * vol
            qty2 = rashod2 * vol
            if round_up:
                qty1 = math.ceil(qty1)
                qty2 = math.ceil(qty2)
            else:
                qty1 = round(qty1, 3)
                qty2 = round(qty2, 3)
            cost1 = round(qty1 * price_m1, 2)
            cost2 = round(qty2 * price_m2, 2)
            
            mat_total1 += cost1
            mat_total2 += cost2
            
            rows.append(("", f"{MATERIAL_PREFIX}{mat_name}", str(mat['unit']), 
                        rashod1, qty1, price_m1, cost1,
                        rashod2, qty2, price_m2, cost2, round_up))
        
        combined1 = round(work_cost1 + mat_total1, 2)
        combined2 = round(work_cost2 + mat_total2, 2)
        rows.append(("", f"{TOTAL_PREFIX}{work_name}", "", "", "", "Сумма:", combined1,
                     "", "", "Сумма:", combined2))
        return rows
    else:
        # Старый метод с DataFrame
        items = db[db['Работа'].astype(str).str.strip() == str(work_name).strip()]
        if items.empty:
            return None
        first = items.iloc[0]
        unit_w = str(first['Ед_изм_раб'])
        price_w1 = to_float(first['Цена_раб_1'])
        price_w2 = to_float(first['Цена_раб_2'])
        vol = to_float(vol)
        
        work_cost1 = round(vol * price_w1, 2)
        work_cost2 = round(vol * price_w2, 2)
        
        rows = [(next_num, f"{WORK_PREFIX}{work_name}", unit_w, "-", vol, price_w1, work_cost1,
                 "-", vol, price_w2, work_cost2)]
        
        mat_total1 = 0.0
        mat_total2 = 0.0
        for _, r in items.iterrows():
            mat_name = str(r['Материал']).strip()
            if mat_name.lower() in EMPTY_TOKENS:
                continue
            rashod1 = to_float(r['Расход_1'])
            price_m1 = to_float(r['Цена_мат_1'])
            rashod2 = to_float(r['Расход_2'])
            price_m2 = to_float(r['Цена_мат_2'])
            # round_up: если DataFrame содержит колонку 'round_up' (META_COLS),
            # используем её; иначе False (legacy-формат не содержит этого флага)
            round_up = False
            if 'round_up' in r.index:
                round_up = bool(r['round_up'])
            qty1 = rashod1 * vol
            qty2 = rashod2 * vol
            if round_up:
                qty1 = math.ceil(qty1)
                qty2 = math.ceil(qty2)
            else:
                qty1 = round(qty1, 3)
                qty2 = round(qty2, 3)
            cost1 = round(qty1 * price_m1, 2)
            cost2 = round(qty2 * price_m2, 2)
            mat_total1 += cost1
            mat_total2 += cost2
            rows.append(("", f"{MATERIAL_PREFIX}{mat_name}", str(r['Ед_изм']), rashod1, qty1, price_m1, cost1,
                         rashod2, qty2, price_m2, cost2, round_up))
        
        combined1 = round(work_cost1 + mat_total1, 2)
        combined2 = round(work_cost2 + mat_total2, 2)
        rows.append(("", f"{TOTAL_PREFIX}{work_name}", "", "", "", "Сумма:", combined1,
                     "", "", "Сумма:", combined2))
        return rows

def rebuild_smeta(rows):
    """Полная пересборка сметы — единая точка пересчёта всех значений.
    
    Проходит по всем строкам сметы и:
    - Пересчитывает объёмы материалов как Норма × Объём работы
    - Пересчитывает стоимости как Объём × Цена
    - Формирует строки ИТОГО ПО УЗЛУ после каждого блока работы
    - Сохраняет разделы без изменений
    
    Важно: объёмы материалов никогда не вводятся пользователем вручную —
    они всегда вычисляются как произведение нормы расхода на объём работы.
    Это исправляет баг, при котором изменение объёма работы не пересчитывало
    объёмы материалов, оставляя устаревшие значения.
    
    Args:
        rows (list): список кортежей строк сметы (без строки ИТОГО).
        
    Returns:
        list: полностью пересчитанный список строк сметы с итогами.
    """
    cleaned = [r for r in rows if not is_total(str(r[1]))]
    out = []
    next_num = 1
    work_vol = 1.0
    node_work_name = None
    node_work_cost1 = node_work_cost2 = 0.0
    node_mat_cost1 = node_mat_cost2 = 0.0

    def flush_node():
        """Закрывает текущий узел: пишет «ИТОГО ПО УЗЛУ» и обнуляет накопители."""
        nonlocal node_work_name, node_work_cost1, node_work_cost2, node_mat_cost1, node_mat_cost2
        if node_work_name is not None:
            out.append(("", f"{TOTAL_PREFIX}{node_work_name}", "", "", "", "Сумма:",
                        round(node_work_cost1 + node_mat_cost1, 2),
                        "", "", "Сумма:", round(node_work_cost2 + node_mat_cost2, 2)))
        node_work_name = None
        node_work_cost1 = node_work_cost2 = node_mat_cost1 = node_mat_cost2 = 0.0

    for raw in cleaned:
        vals = list(raw)
        name = str(vals[1]).strip()

        if is_section(name):
            flush_node()
            # Сброс объёма: материал, оказавшийся после раздела без работы,
            # не должен наследовать объём последней работы предыдущего раздела.
            work_vol = 1.0
            out.append(tuple(vals))
            continue

        row_is_work = is_work(name)

        # Короткие строки (например, загруженные из Excel со старой или
        # урезанной структурой) дополняем пустыми значениями до полного
        # набора колонок: ниже читаются vals[8] и vals[10], и без этого
        # одна такая строка роняла всю пересборку сметы с IndexError.
        if (row_is_work or is_material(name)) and len(vals) < 11:
            vals = vals + [""] * (11 - len(vals))

        if row_is_work:
            flush_node()
            user_vol = to_float(vals[4], 0.0)
            work_vol = user_vol if user_vol > 0 else 1.0

            price1 = to_float(vals[5])
            price2 = to_float(vals[9])
            vals[0] = next_num
            next_num += 1
            vals[4] = work_vol
            vals[8] = work_vol
            vals[6] = round(work_vol * price1, 2)
            vals[10] = round(work_vol * price2, 2)
            node_work_name = name.replace(WORK_PREFIX, "").strip()
            node_work_cost1, node_work_cost2 = vals[6], vals[10]
            out.append(tuple(vals))
            continue

        if is_material(name):
            # Объём материала — всегда производная величина (Норма × Объём работы).
            # Колонки "Объём" (индексы 4 и 8) НЕ входят в список редактируемых
            # для строки материала (см. _editable_cols_for в app.py — там только
            # {1, 3, 5, 7, 9}), то есть пользователь никогда не вводит их вручную.
            # Старый код вместо этого проверял "если текущее значение > 0 — не
            # трогать", из-за чего при изменении Объёма РАБОТЫ материалы не
            # пересчитывались и оставались с прежним (уже устаревшим) объёмом.
            # Проверено тестом: Работа 10->50, Материал с нормой 2 должен дать
            # 100, а не оставаться на 20.
            norm1 = to_float(vals[3])
            norm2 = to_float(vals[7])
            # Флаг берётся через _meta_flag: строка "0" (например, из JSON-
            # черновика или Excel) не должна превращаться в True.
            round_up = _meta_flag(vals[11]) if len(vals) > 11 else False

            qty1 = norm1 * work_vol
            qty2 = norm2 * work_vol
            if round_up:
                qty1 = math.ceil(qty1)
                qty2 = math.ceil(qty2)
            else:
                qty1 = round(qty1, 3)
                qty2 = round(qty2, 3)
            vals[4] = qty1
            vals[8] = qty2

            price1 = to_float(vals[5])
            price2 = to_float(vals[9])
            vals[0] = ""
            vals[6] = round(qty1 * price1, 2)
            vals[10] = round(qty2 * price2, 2)
            node_mat_cost1 += vals[6]
            node_mat_cost2 += vals[10]
            out.append(tuple(vals))
            continue

        out.append(tuple(vals))

    flush_node()
    return out

def resync_smeta_with_db(rows, db=None, db_manager=None):
    """Пересобирает смету по актуальным данным справочника (в т.ч. по связям).

    В отличие от rebuild_smeta, которая пересчитывает только производные
    величины (объёмы, стоимости, итоги) из значений, уже хранящихся в строках
    сметы, эта функция заново берёт из справочника сами исходные данные:
    цены и единицу измерения работы, состав материалов работы, нормы расхода
    и флаг округления. Поэтому добавленные, удалённые и изменённые в
    справочнике связи попадают в смету.

    Порядок обхода: каждая строка работы вместе со следующими за ней
    строками материалов считается одним блоком. Блок заменяется результатом
    build_work_block с сохранением объёма работы. Если работа в справочнике
    не найдена (например, строка загружена из Excel), блок остаётся как есть.
    Разделы и прочие строки (дополнительные расходы) не изменяются.

    Args:
        rows (list): список кортежей строк сметы.
        db (pd.DataFrame, optional): legacy-справочник в формате COLS.
        db_manager (DatabaseManager, optional): менеджер SQLite-базы.

    Returns:
        list: список строк сметы, синхронизированный со справочником и
            пересчитанный через rebuild_smeta (нумерация и итоги обновлены).
    """
    cleaned = [r for r in rows if not is_total(str(r[1]))]
    out = []
    i = 0
    total = len(cleaned)

    while i < total:
        raw = cleaned[i]
        name = str(raw[1]).strip()

        if not is_work(name):
            out.append(tuple(raw))
            i += 1
            continue

        # Собираем строки материалов, принадлежащие этой работе.
        j = i + 1
        while j < total and is_material(str(cleaned[j][1]).strip()):
            j += 1

        work_name = clean_name(name)
        vol = to_float(raw[4], 0.0)
        if vol <= 0:
            vol = 1.0

        block = build_work_block(work_name, vol, db, 1, db_manager)
        if block is None:
            # Работы нет в справочнике — оставляем строки без изменений.
            out.extend(tuple(r) for r in cleaned[i:j])
        else:
            out.extend(block)
        i = j

    return rebuild_smeta(out)

def compute_grand_totals(rows):
    """Вычисляет общие итоги сметы — сумму всех строк 'ИТОГО ПО УЗЛУ'.
    
    Args:
        rows (list): список кортежей строк сметы.
        
    Returns:
        tuple: (итого_в1, итого_в2) — общая сумма варианта 1 и варианта 2.
    """
    t1 = t2 = 0.0
    for vals in rows:
        name = str(vals[1]).strip()
        if is_total(name):
            t1 += to_float(vals[6])
            t2 += to_float(vals[10])
    return round(t1, 2), round(t2, 2)

# --------------------------------------------------------------------------
# Импорт ранее выгруженной сметы
# --------------------------------------------------------------------------
def parse_exported_sheet(sheet_values):
    """Разбирает ранее экспортированный лист 'Смета' из Excel.
    
    Извлекает название сметы, последовательность работ, а также значения
    дополнительных расходов: накладные, подъёмные механизмы, вывоз мусора,
    бетононасос.
    
    Args:
        sheet_values: двумерный список значений ячеек листа Excel.
        
    Returns:
        dict: словарь с ключами:
            - title (str): название сметы.
            - overhead (tuple): (В1, В2) накладные расходы.
            - lifting (tuple): (В1, В2) подъёмные механизмы.
            - lifting_trash (tuple): (В1, В2) вывоз мусора.
            - betonopump (tuple): (В1, В2) бетононасос.
            - sequence (list): список кортежей ('section', name) или 
                ('work', name, vol).
    """
    import math
    
    title = ""
    overhead = (0.0, 0.0)
    lifting = (0.0, 0.0)
    lifting_trash = (0.0, 0.0)
    betonopump = (0.0, 0.0)
    sequence = []

    if sheet_values:
        for row in sheet_values[:6]:
            for cell in row:
                if cell and isinstance(cell, str): 
                    s = str(cell).strip() 
                    if len(s) > 5 or ("Смета" in s or "смета" in s or "Коммерческое" in s): 
                        title = s 
                        break 
            if title: 
                break

    def _safe_str(val):
        """Значение ячейки в строку: None и NaN дают пустую строку."""
        if val is None:
            return ""
        if isinstance(val, float) and math.isnan(val):
            return ""
        return str(val).strip()

    # Ищем шапку таблицы ("№ п/п") — парсим только строки после неё.
    # Строки до шапки (название сметы, заголовки вариантов) не должны
    # попадать в sequence как разделы или работы.
    header_idx = None
    for i, row in enumerate(sheet_values):
        if row and "№ п/п" in _safe_str(row[0]):
            header_idx = i
            break
    if header_idx is not None:
        parse_rows = sheet_values[header_idx + 1:]
    else:
        parse_rows = sheet_values  # старый формат без явной шапки — парсим всё

    for row_idx, row in enumerate(parse_rows): 
        if not row:
            continue

        col0 = row[0] if len(row) > 0 else None
        col1 = row[1] if len(row) > 1 else None
        
        str0 = _safe_str(col0)
        str1 = _safe_str(col1)
        
        if "№ п/п" in str0:
            continue
        if "Наименование" in str1 and "Ед. изм" in str(row[2] if len(row) > 2 else ""):
            continue
        if str0.isdigit() and str1.isdigit() and int(str0) < 10 and int(str1) < 10:
            continue
            
        if str1.startswith(SECTION_PREFIX.rstrip()) or (str0 and not str0.replace('.', '').isdigit() and not str1):
            if str0 and len(str0) > 5 and not str0.replace('.', '').isdigit():
                sequence.append(('section', str0.replace(SECTION_PREFIX, "").strip()))
                continue
        
        # Раздел: колонка B пустая, в A — название (с префиксом или без) 
        if not str1 and str0 and not str0.replace('.', '').isdigit() and len(str0) > 0:
            name = str0.strip() 
            if name.startswith(SECTION_PREFIX): 
                name = name[len(SECTION_PREFIX):].strip() 
            if name: 
                # не пустой после снятия префикса 
                sequence.append(('section', name)) 
                continue
        
        if not str1:
            continue
            
        name = str1
        if not name:
            continue

        if name.startswith("в т.ч.") or name.startswith("- материалы") or name.startswith("- работы"):
            continue
        if name.startswith("ИТОГО") or name.startswith("Итого"):
            continue
        if name == "Смета" or "на выполнение" in name:
            continue

        is_numbered = False
        if str0 and str0.replace('.', '').isdigit():
            is_numbered = True

        # Эвристики доп. расходов применяем ТОЛЬКО к сводным строкам без
        # номера: обычная работа «Накладные расходы на доставку» (с номером
        # в col A) должна оставаться работой, а не перехватываться как
        # накладные расходы.
        if not is_numbered and ("Накладные" in name or "транспортные" in name):
            try:
                val1 = to_float(row[6]) if len(row) > 6 else 0.0
                val2 = to_float(row[10]) if len(row) > 10 else 0.0
                overhead = (val1, val2)
            except (ValueError, TypeError, IndexError):
                pass
            continue
        
        if not is_numbered and ("Подъёмные" in name or "Подъемные" in name or "грузопод" in name.lower()):
            try:
                val1 = to_float(row[6]) if len(row) > 6 else 0.0
                val2 = to_float(row[10]) if len(row) > 10 else 0.0
                lifting = (val1, val2)
            except (ValueError, TypeError, IndexError):
                pass
            continue
            
        if not is_numbered and "вывоз" in name.lower() and "мусор" in name.lower():
            try:
                val1 = to_float(row[6]) if len(row) > 6 else 0.0
                val2 = to_float(row[10]) if len(row) > 10 else 0.0
                lifting_trash = (val1, val2)
            except (ValueError, TypeError, IndexError):
                pass
            continue

        if not is_numbered and "бетононасос" in name.lower():
            try:
                val1 = to_float(row[6]) if len(row) > 6 else 0.0
                val2 = to_float(row[10]) if len(row) > 10 else 0.0
                betonopump = (val1, val2)
            except (ValueError, TypeError, IndexError):
                pass
            continue

        if is_numbered:
            try:
                vol = to_float(row[4]) if len(row) > 4 else 0.0
            except (ValueError, TypeError, IndexError):
                vol = 0.0
            sequence.append(('work', name, vol))
        elif not str0:
            # Строка без номера в col A: если нет данных в col C (ед. изм.),
            # это раздел (например, после редактирования файла в Excel).
            col2 = _safe_str(row[2]) if len(row) > 2 else ""
            if not col2:
                sequence.append(('section', name))

    return {
        'title': title,
        'overhead': overhead,
        'lifting': lifting,
        'lifting_trash': lifting_trash,
        'betonopump': betonopump,
        'sequence': sequence,
    }

def _meta_flag(val) -> bool:
    """Интерпретирует значение ячейки флага округления (1/0, 'Да'/'Нет') как bool.

    Args:
        val: значение ячейки (int, float, str или None).

    Returns:
        bool: True, если значение означает «округлять вверх».
    """
    if isinstance(val, str):
        return val.strip().lower() in ("1", "да", "yes", "true", "x", "+", "округл")
    return to_float(val) >= 1.0

def parse_meta_sheet(sheet_values):
    """Разбирает служебный лист 'Meta' ранее экспортированной сметы.

    Лист пишется в «парном» формате: одна строка = работа + один её материал
    с нормами расхода и ценами. Работа без материалов задаётся строкой, где
    в колонке 'Материал' стоит '-'. Функция возвращает плоский список связей,
    из которого восстанавливается справочник (работы, материалы, нормы).

    Колонки определяются по строке-шапке; при отсутствии заголовка берётся
    стандартный порядок META_COLS (обратная совместимость со старыми файлами,
    где колонки 'Округл_вверх' нет вовсе).

    Args:
        sheet_values: двумерный список значений ячеек листа 'Meta'.

    Returns:
        list[dict]: записи со ключами 'work', 'work_unit', 'work_price_1',
            'work_price_2', 'material', 'mat_unit', 'mat_price_1',
            'mat_price_2', 'consumption_1', 'consumption_2', 'round_up'.
            Пустой список, если лист не распознан.
    """
    if not sheet_values:
        return []

    def cell_text(val):
        """Значение ячейки листа в строку: None и NaN дают пустую строку."""
        if val is None:
            return ""
        if isinstance(val, float) and math.isnan(val):
            return ""
        return str(val).strip()

    # Строка-шапка ищется по колонке 'Работа'.
    header_idx = None
    col_map = {}
    for i, row in enumerate(sheet_values[:10]):
        if not row:
            continue
        cells = [cell_text(c) for c in row]
        if "Работа" in cells:
            header_idx = i
            for c_idx, name in enumerate(cells):
                if name and name not in col_map:
                    col_map[name] = c_idx
            break
    if header_idx is None:
        return []

    def get(row, name):
        """Значение колонки ``name`` в строке ``row`` (индекс — по col_map или META_COLS)."""
        idx = col_map.get(name)
        if idx is None:
            idx = META_COLS.index(name) if name in META_COLS else None
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    records = []
    seen = set()
    for row in sheet_values[header_idx + 1:]:
        if not row:
            continue
        work_name = cell_text(get(row, 'Работа'))
        if not work_name or work_name.lower() in EMPTY_TOKENS:
            continue
        mat_name = cell_text(get(row, 'Материал'))
        if mat_name.lower() in EMPTY_TOKENS:
            mat_name = ""
        key = (work_name, mat_name)
        if key in seen:
            continue
        seen.add(key)
        records.append({
            'work': work_name,
            'work_unit': cell_text(get(row, 'Ед_изм_раб')),
            'work_price_1': to_float(get(row, 'Цена_раб_1')),
            'work_price_2': to_float(get(row, 'Цена_раб_2')),
            'material': mat_name,
            'mat_unit': cell_text(get(row, 'Ед_изм')),
            'mat_price_1': to_float(get(row, 'Цена_мат_1')),
            'mat_price_2': to_float(get(row, 'Цена_мат_2')),
            'consumption_1': to_float(get(row, 'Расход_1')),
            'consumption_2': to_float(get(row, 'Расход_2')),
            'round_up': _meta_flag(get(row, 'Округл_вверх')),
        })
    return records

# --------------------------------------------------------------------------
# Экспорт в Excel
# --------------------------------------------------------------------------
def export_smeta_to_excel(rows, output_path, title="", meta_rows=None,
                          overhead1=0.0, overhead2=0.0, lift1=0.0, lift2=0.0,
                          trash1=0.0, trash2=0.0, betonopump1=0.0, betonopump2=0.0):
    """Выгружает смету в Excel-файл с формулами и форматированием.
    
    Создаёт XLSX-файл с листом 'Смета', содержащим структурированные данные
    с автоформулами для расчёта стоимостей. При наличии meta_rows создаёт
    дополнительный лист 'Meta' с метаданными для восстановления справочника.
    
    Структура экспорта:
        - Заголовок сметы
        - Шапка с колонками для двух вариантов цен
        - Блоки работ: строка работы → в т.ч. работы/материалы → список материалов
        - Итоги: работы, материалы, накладные, подъёмные механизмы, 
          вывоз мусора, бетононасос
        - Общая сумма с расчётом экономии и соотношения В1/В2
    
    Args:
        rows (list): список кортежей строк сметы.
        output_path (str): путь к создаваемому XLSX-файлу.
        title (str): название сметы. По умолчанию "Смета".
        meta_rows (list, optional): список метаданных для листа Meta.
            Каждая строка — список из 10 или 11 значений в формате META_COLS.
        overhead1 (float): накладные расходы вариант 1.
        overhead2 (float): накладные расходы вариант 2.
        lift1 (float): подъёмные механизмы вариант 1.
        lift2 (float): подъёмные механизмы вариант 2.
        trash1 (float): вывоз мусора вариант 1.
        trash2 (float): вывоз мусора вариант 2.
        betonopump1 (float): бетононасос вариант 1.
        betonopump2 (float): бетононасос вариант 2.
        
    Returns:
        str: полный путь к созданному файлу.
    """
    import xlsxwriter
    wb = xlsxwriter.Workbook(output_path)
    ws = wb.add_worksheet("Смета")

    f_title = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True, 'font_name': 'Arial'})
    f_variant = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#BDD7EE', 'align': 'center', 'font_name': 'Arial', 'font_size': 11})
    f_header = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#D9E1F2', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True, 'font_name': 'Arial', 'font_size': 11})
    f_section = wb.add_format({'bold': True, 'bg_color': '#E1BEE7', 'border': 1, 'align': 'left', 'valign': 'vcenter', 'font_name': 'Arial', 'font_size': 11})
    f_item_txt = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#FFF2CC', 'text_wrap': True, 'font_name': 'Arial', 'font_size': 10})
    f_item_ctr = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#FFF2CC', 'align': 'center', 'font_name': 'Arial', 'font_size': 10})
    f_item_num = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#FFF2CC', 'num_format': '#,##0.00', 'align': 'right', 'font_name': 'Arial', 'font_size': 10})
    f_break_txt = wb.add_format({'italic': True, 'border': 1, 'align': 'right', 'font_name': 'Arial', 'font_size': 10})
    f_break_num = wb.add_format({'italic': True, 'border': 1, 'num_format': '#,##0.00', 'align': 'right', 'font_name': 'Arial', 'font_size': 10})
    f_mat_txt = wb.add_format({'border': 1, 'indent': 1, 'text_wrap': True, 'font_name': 'Arial', 'font_size': 10})
    f_mat_num = wb.add_format({'border': 1, 'num_format': '#,##0.00', 'align': 'right', 'font_name': 'Arial', 'font_size': 10})
    f_blank = wb.add_format({'border': 1, 'font_name': 'Arial', 'font_size': 10})
    f_sub_lbl = wb.add_format({'bold': True, 'border': 1, 'align': 'left', 'font_name': 'Arial', 'font_size': 11})
    f_sub_num = wb.add_format({'bold': True, 'border': 1, 'num_format': '#,##0.00', 'align': 'right', 'font_name': 'Arial', 'font_size': 11})
    f_total_lbl = wb.add_format({'bold': True, 'border': 1, 'align': 'left', 'font_size': 12, 'font_name': 'Arial'})
    f_total_num = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#FFCC00', 'num_format': '#,##0.00', 'align': 'right', 'font_name': 'Arial', 'font_size': 12})
    f_ratio = wb.add_format({'border': 1, 'num_format': '0.000', 'align': 'right', 'font_name': 'Arial', 'font_size': 10})

    ws.merge_range(0, 0, 0, 10, title or "Смета", f_title)
    ws.merge_range(1, 3, 1, 6, "ЦЕНА — ВАРИАНТ 1", f_variant)
    ws.merge_range(1, 7, 1, 10, "ЦЕНА — ВАРИАНТ 2", f_variant)

    headers = ["№ п/п", "Наименование работ и затрат", "Ед. изм.",
               "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб.",
               "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб."]
    for c, h in enumerate(headers):
        ws.write(2, c, h, f_header)

    ws.set_column(0, 0, 6)
    ws.set_column(1, 1, 52)
    ws.set_column(2, 2, 9)
    ws.set_column(3, 3, 11)
    ws.set_column(4, 4, 11)
    ws.set_column(5, 5, 13)
    ws.set_column(6, 6, 16)
    ws.set_column(7, 7, 11)
    ws.set_column(8, 8, 11)
    ws.set_column(9, 9, 13)
    ws.set_column(10, 10, 16)
    ws.freeze_panes(3, 2)
 
    excel_row = 3
    i = 0
    n = len(rows)

    workonly_total1_refs, workonly_total2_refs = [], []
    matonly_total1_refs, matonly_total2_refs = [], []
    # Параллельные списки значений (не адресов) для кэширования в формулах.
    # xlsxwriter не считает формулы — при импорте через openpyxl(data_only=True)
    # без value формула читается как 0.
    workonly_vals1, workonly_vals2 = [], []
    matonly_vals1, matonly_vals2 = [], []
    seen_work1, seen_work2 = {}, {}
    seen_mat1, seen_mat2 = {}, {}

    def price_cell(seen_dict, key, row_idx, col_idx, value, fmt):
        """Пишет цену: первое вхождение — значением, повтор — ссылкой на него."""
        if key not in seen_dict:
            seen_dict[key] = (row_idx, col_idx)
            ws.write(row_idx, col_idx, value, fmt)
        else:
            ref_row, ref_col = seen_dict[key]
            ws.write_formula(row_idx, col_idx, f"={RC(ref_row, ref_col)}", fmt, value)

    while i < n:
        vals = rows[i]
        name = str(vals[1]).strip()

        if name.startswith(SECTION_PREFIX):
            section_title = name.replace(SECTION_PREFIX, "").strip()
            ws.merge_range(excel_row, 0, excel_row, 10, section_title, f_section)
            excel_row += 1
            i += 1
            continue

        if name.startswith(WORK_PREFIX):
            work_name = name.replace(WORK_PREFIX, "").strip()
            unit_w = str(vals[2])
            try:
                work_num = int(vals[0])
            except (TypeError, ValueError):
                work_num = ""
            vol = to_float(vals[4])
            price_w1 = to_float(vals[5])
            price_w2 = to_float(vals[9])

            j = i + 1
            mats = []
            while j < n and str(rows[j][1]).strip().startswith(">"):
                mats.append(rows[j])
                j += 1

            row_top = excel_row
            row_workonly = excel_row + 1
            row_matonly = excel_row + 2
            row_mat_start = excel_row + 3
            row_mat_end = row_mat_start + len(mats) - 1

            # Заранее вычисляем стоимости материалов, чтобы передать их
            # кэшированными значениями в формулы Excel (см. ниже value=...):
            # xlsxwriter сам формулы не считает, а импорт читает файл через
            # openpyxl(data_only=True). Без value импорт получил бы нули.
            work_cost1 = round(vol * price_w1, 2)
            work_cost2 = round(vol * price_w2, 2)
            mat_total1 = 0.0
            mat_total2 = 0.0
            for mvals in mats:
                _norm1 = to_float(mvals[3])
                _norm2 = to_float(mvals[7])
                _ru = bool(len(mvals) > 11 and mvals[11])
                _q1 = _norm1 * vol
                _q2 = _norm2 * vol
                if _ru:
                    _q1 = math.ceil(_q1)
                    _q2 = math.ceil(_q2)
                else:
                    _q1 = round(_q1, 3)
                    _q2 = round(_q2, 3)
                mat_total1 += round(_q1 * to_float(mvals[5]), 2)
                mat_total2 += round(_q2 * to_float(mvals[9]), 2)
            mat_total1 = round(mat_total1, 2)
            mat_total2 = round(mat_total2, 2)


            ws.write(row_top, 0, work_num, f_item_ctr)
            ws.write(row_top, 1, work_name, f_item_txt)
            ws.write(row_top, 2, unit_w, f_item_ctr)
            ws.write_blank(row_top, 3, None, f_item_txt)
            ws.write(row_top, 4, vol, f_item_num)
            ws.write(row_top, 5, price_w1, f_item_num)
            ws.write_formula(row_top, 6, f"={RC(row_workonly, 6)}+{RC(row_matonly, 6)}", f_item_num, round(work_cost1 + mat_total1, 2))
            ws.write_blank(row_top, 7, None, f_item_txt)
            ws.write(row_top, 8, vol, f_item_num)
            ws.write(row_top, 9, price_w2, f_item_num)
            ws.write_formula(row_top, 10, f"={RC(row_workonly, 10)}+{RC(row_matonly, 10)}", f_item_num, round(work_cost2 + mat_total2, 2))

            ws.write_blank(row_workonly, 0, None, f_blank)
            ws.write(row_workonly, 1, "в т.ч.: - работы:", f_break_txt)
            ws.write_blank(row_workonly, 2, None, f_blank)
            ws.write_blank(row_workonly, 3, None, f_blank)
            ws.write_blank(row_workonly, 4, None, f_blank)  
            price_cell(seen_work1, work_name, row_workonly, 5, price_w1, f_break_num)
            ws.write_formula(row_workonly, 6, f"={RC(row_top, 4)}*{RC(row_workonly, 5)}", f_break_num, work_cost1)
            ws.write_blank(row_workonly, 7, None, f_blank)
            ws.write_blank(row_workonly, 8, None, f_blank)
            price_cell(seen_work2, work_name, row_workonly, 9, price_w2, f_break_num)
            ws.write_formula(row_workonly, 10, f"={RC(row_top, 8)}*{RC(row_workonly, 9)}", f_break_num, work_cost2)
            workonly_total1_refs.append(RC(row_workonly, 6))
            workonly_total2_refs.append(RC(row_workonly, 10))
            workonly_vals1.append(work_cost1)
            workonly_vals2.append(work_cost2)

            ws.write_blank(row_matonly, 0, None, f_blank)
            ws.write(row_matonly, 1, "- материалы:", f_break_txt)
            for c in (2, 3, 4, 5, 7, 8, 9):
                ws.write_blank(row_matonly, c, None, f_blank)
            if mats:
                ws.write_formula(row_matonly, 6, f"=SUM({RC(row_mat_start, 6)}:{RC(row_mat_end, 6)})", f_break_num, mat_total1)
                ws.write_formula(row_matonly, 10, f"=SUM({RC(row_mat_start, 10)}:{RC(row_mat_end, 10)})", f_break_num, mat_total2)
            else:
                ws.write(row_matonly, 6, 0, f_break_num)
                ws.write(row_matonly, 10, 0, f_break_num)
            matonly_total1_refs.append(RC(row_matonly, 6))
            matonly_total2_refs.append(RC(row_matonly, 10))
            matonly_vals1.append(mat_total1)
            matonly_vals2.append(mat_total2)

            for k, mvals in enumerate(mats):
                r = row_mat_start + k
                mat_name = clean_name(str(mvals[1]))
                unit_m = str(mvals[2])
                norm1 = to_float(mvals[3])
                norm2 = to_float(mvals[7])
                # Строка "0" не должна включать округление (см. rebuild_smeta).
                round_up = _meta_flag(mvals[11]) if len(mvals) > 11 else False

                # Значения для кэша формул (см. комментарий выше). Объём и
                # стоимость материала считаются так же, как в Excel-формуле.
                price_m1 = to_float(mvals[5])
                price_m2 = to_float(mvals[9])
                qty1 = norm1 * vol
                qty2 = norm2 * vol
                if round_up:
                    qty1 = math.ceil(qty1)
                    qty2 = math.ceil(qty2)
                else:
                    qty1 = round(qty1, 3)
                    qty2 = round(qty2, 3)
                cost1 = round(qty1 * price_m1, 2)
                cost2 = round(qty2 * price_m2, 2)

                ws.write_blank(r, 0, None, f_blank)
                ws.write(r, 1, mat_name, f_mat_txt)
                ws.write(r, 2, unit_m, f_mat_txt)
                ws.write(r, 3, norm1, f_mat_num)
                if round_up:
                    ws.write_formula(r, 4, f"=ROUNDUP({RC(r, 3)}*{RC(row_top, 4)},0)", f_mat_num, qty1)
                else:
                    ws.write_formula(r, 4, f"={RC(r, 3)}*{RC(row_top, 4)}", f_mat_num, qty1)
                price_cell(seen_mat1, mat_name, r, 5, price_m1, f_mat_num)
                ws.write_formula(r, 6, f"={RC(r, 4)}*{RC(r, 5)}", f_mat_num, cost1)
                ws.write(r, 7, norm2, f_mat_num)
                if round_up:
                    ws.write_formula(r, 8, f"=ROUNDUP({RC(r, 7)}*{RC(row_top, 8)},0)", f_mat_num, qty2)
                else:
                    ws.write_formula(r, 8, f"={RC(r, 7)}*{RC(row_top, 8)}", f_mat_num, qty2)
                price_cell(seen_mat2, mat_name, r, 9, price_m2, f_mat_num)
                ws.write_formula(r, 10, f"={RC(r, 8)}*{RC(r, 9)}", f_mat_num, cost2)

            excel_row = row_mat_end + 1
            i = j
        else:
            i += 1

    if meta_rows:
        # Строки могут быть в старом 10-колоночном формате (COLS) —
        # дополняем их флагом округления до META_COLS.
        padded = [list(r) + [0] * (len(META_COLS) - len(r)) for r in meta_rows]
        meta_df = pd.DataFrame(padded, columns=META_COLS).drop_duplicates().reset_index(drop=True)
        if not meta_df.empty:
            ws_meta = wb.add_worksheet("Meta")
            for c, h in enumerate(META_COLS):
                ws_meta.write(0, c, h)
            for r_idx, row in enumerate(meta_df.itertuples(index=False), start=1):
                for c_idx, val in enumerate(row):
                    ws_meta.write(r_idx, c_idx, val)

    row_gap = excel_row + 1
    row_total = row_gap + 1
    row_works = row_total + 1
    row_mats = row_total + 2
    row_overhead = row_total + 3
    row_lifting = row_total + 4
    row_trash = row_total + 5
    row_betonopump = row_total + 6

    works_f1 = "+".join(workonly_total1_refs) if workonly_total1_refs else "0"
    works_f2 = "+".join(workonly_total2_refs) if workonly_total2_refs else "0"
    mats_f1 = "+".join(matonly_total1_refs) if matonly_total1_refs else "0"
    mats_f2 = "+".join(matonly_total2_refs) if matonly_total2_refs else "0"

    # Итоговые суммы вариантов — для кэшированных значений формул сводных
    # строк и ИТОГО (см. комментарий в блоке работ).
    sum_works1 = round(sum(workonly_vals1), 2)
    sum_works2 = round(sum(workonly_vals2), 2)
    sum_mats1 = round(sum(matonly_vals1), 2)
    sum_mats2 = round(sum(matonly_vals2), 2)

    def _ratio(a, b):
        """Кэшированное значение соотношения В2/В1: 0 при нулевом знаменателе."""
        return 0 if a == 0 else round(b / a, 3)

    ws.write(row_works, 1, "в т.ч.: - работы:", f_sub_lbl)
    ws.write_formula(row_works, 6, f"={works_f1}", f_sub_num, sum_works1)
    ws.write_formula(row_works, 10, f"={works_f2}", f_sub_num, sum_works2)
    ws.write_formula(row_works, 9, f"=IF({RC(row_works,6)}=0,0,{RC(row_works,10)}/{RC(row_works,6)})", f_ratio, _ratio(sum_works1, sum_works2))

    ws.write(row_mats, 1, "- материалы:", f_sub_lbl)
    ws.write_formula(row_mats, 6, f"={mats_f1}", f_sub_num, sum_mats1)
    ws.write_formula(row_mats, 10, f"={mats_f2}", f_sub_num, sum_mats2)
    ws.write_formula(row_mats, 9, f"=IF({RC(row_mats,6)}=0,0,{RC(row_mats,10)}/{RC(row_mats,6)})", f_ratio, _ratio(sum_mats1, sum_mats2))

    ws.write(row_overhead, 1, "Накладные и транспортные расходы", f_sub_lbl)
    ws.write(row_overhead, 6, overhead1, f_sub_num)
    ws.write(row_overhead, 10, overhead2, f_sub_num)
    ws.write_formula(row_overhead, 9, f"=IF({RC(row_overhead,6)}=0,0,{RC(row_overhead,10)}/{RC(row_overhead,6)})", f_ratio, _ratio(overhead1, overhead2))

    ws.write(row_lifting, 1, "Подъёмные механизмы", f_sub_lbl)
    ws.write(row_lifting, 6, lift1, f_sub_num)
    ws.write(row_lifting, 10, lift2, f_sub_num)
    ws.write_formula(row_lifting, 9, f"=IF({RC(row_lifting,6)}=0,0,{RC(row_lifting,10)}/{RC(row_lifting,6)})", f_ratio, _ratio(lift1, lift2))

    ws.write(row_trash, 1, "Вывоз мусора", f_sub_lbl)
    ws.write(row_trash, 6, trash1, f_sub_num)
    ws.write(row_trash, 10, trash2, f_sub_num)
    ws.write_formula(row_trash, 9, f"=IF({RC(row_trash,6)}=0,0,{RC(row_trash,10)}/{RC(row_trash,6)})", f_ratio, _ratio(trash1, trash2))

    ws.write(row_betonopump, 1, "Бетононасос", f_sub_lbl)
    ws.write(row_betonopump, 6, betonopump1, f_sub_num)
    ws.write(row_betonopump, 10, betonopump2, f_sub_num)
    ws.write_formula(row_betonopump, 9, f"=IF({RC(row_betonopump,6)}=0,0,{RC(row_betonopump,10)}/{RC(row_betonopump,6)})", f_ratio, _ratio(betonopump1, betonopump2))

    ws.write(row_total, 1, "ИТОГО:", f_total_lbl)
    total_f1 = f"={RC(row_works,6)}+{RC(row_mats,6)}+{RC(row_overhead,6)}+{RC(row_lifting,6)}+{RC(row_trash,6)}+{RC(row_betonopump,6)}"
    total_f2 = f"={RC(row_works,10)}+{RC(row_mats,10)}+{RC(row_overhead,10)}+{RC(row_lifting,10)}+{RC(row_trash,10)}+{RC(row_betonopump,10)}"
    total1 = round(sum_works1 + sum_mats1 + overhead1 + lift1 + trash1 + betonopump1, 2)
    total2 = round(sum_works2 + sum_mats2 + overhead2 + lift2 + trash2 + betonopump2, 2)
    ws.write_formula(row_total, 6, total_f1, f_total_num, total1)
    ws.write_formula(row_total, 10, total_f2, f_total_num, total2)
    ws.write_formula(row_total, 8, f"={RC(row_total,6)}-{RC(row_total,10)}", f_total_num, round(total1 - total2, 2))
    ws.write_formula(row_total, 9, f"=IF({RC(row_total,6)}=0,0,{RC(row_total,10)}/{RC(row_total,6)})", f_ratio, _ratio(total1, total2))

    wb.close()
    return output_path