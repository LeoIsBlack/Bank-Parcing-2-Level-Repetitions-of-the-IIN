import pandas as pd
import os
import sys
import re
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
OUTPUT_PREFIX = "ИДЕАЛ_"
 

MAP_DATE = [
    'дата', 'date', 'дата операции', 'дата и время транзакции операции', 
    'tr_date', 'post_date', 'күні', 'күні / дата', 'дата проводки'
]
MAP_DETAILS = [
    'детали', 'details', 'назначение платежа', 'trans_details', 
    'назначение', 'төлем мақсаты', 'төлем мақсаты / назначение платежа'
]
MAP_CREDIT = [
    'кредит', 'credit', 'сумма кредит', 'кред. оборот', 
    'кредит в валюте счета', 'cr_amt', 'кредит айналымы', 
    'кредитовый оборот', 'кредит айналымы / кредитовый оборот'
]
MAP_DEBIT = [
    'дебет', 'debit', 'сумма дебет', 'деб. оборот', 
    'дебет в валюте счета', 'dr_amt', 'дебет айналымы', 
    'дебетовый оборот', 'дебет айналымы / дебетовый оборот'
]
MAP_CURR = [
    'валюта', 'currency', 'tcurr', 'валюта операции', 
    'валютасы', 'валютасы /валюта'
]

MAP_CORR_ACC = [
    'счет-корреспондент', 'корресп. есепшоты', 'счет корресп.', 
    'корресп. счет', 'corr_acc', 'account_no', 'iban', 'счет-корреспондент / корресп. есепшоты'
]
MAP_BIN_COL = [
    'иин/бин', 'бин', 'иин', 'bin', 'iin', 'tax_id', 'иин/бин контрагента',
    'bin/iin'
]
MAP_KNP_COL = [
    'кнп', 'knp', 'код назначения', 'тмк', 'тмк / кнп'
]

def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')

def clean_money(val):
    if pd.isna(val): return 0.0
    s = str(val).strip()
    s = s.replace('\xa0', '').replace(' ', '').replace(',', '.')
    s = re.sub(r'[^\d\.\-]', '', s)
    try:
        return abs(float(s)) if s else 0.0
    except:
        return 0.0

def clean_knp_value(val):
    if pd.isna(val): return ""
    s = str(val).strip()
    if s.endswith('.0'):
        s = s[:-2]
    if s.isdigit():
        return s
    return s

def extract_iban_from_text(text):
    if not isinstance(text, str): return ""
    match = re.search(r'KZ[A-Z0-9]{18}', text)
    return match.group(0) if match else ""

def extract_bin_from_text(text):
    if not isinstance(text, str): return ""
    match = re.search(r'(?<!\d)(\d{12})(?!\d)', text)
    return match.group(1) if match else ""

def set_ideal_column_widths(ws):
    max_col = ws.max_column
    
    # Новая стандартная карта:
    # A: №
    # B: Банк (20)
    # C: Дата (18)
    # D: Сумма 1 (25)
    # E: Сумма 2 / Валюта ...
    
    ws.column_dimensions['A'].width = 8    # №
    ws.column_dimensions['B'].width = 20   # Банк
    ws.column_dimensions['C'].width = 18   # Дата
    ws.column_dimensions['D'].width = 25   # Сумма 1

    # Логика для переменных колонок
    # Если лист "Поступление ЕНПФ", у него своя структура
    if ws.title == "Поступление ЕНПФ":
        # ['№', 'Банк', 'ИИН', 'ФИО', 'Сумма', 'Валюта', 'Кол-во', 'Детали']
        ws.column_dimensions['C'].width = 15 # ИИН
        ws.column_dimensions['D'].width = 35 # ФИО
        ws.column_dimensions['E'].width = 20 # Сумма
        ws.column_dimensions['H'].width = 60 # Детали
        return

    if ws.title == "Лист1":
        # ['№', 'Банк', 'Дата', 'Кредит', 'Дебет', 'Валюта', 'Счет контрагента', 'БИН/ИИН', 'Детали']
        ws.column_dimensions['D'].width = 20 # Сумма кредит (4)
        ws.column_dimensions['E'].width = 20 # Сумма дебет (5)
        ws.column_dimensions['G'].width = 25 # Счет контрагента (7)
        ws.column_dimensions['H'].width = 22 # БИН/ИИН
        ws.column_dimensions['I'].width = 350 # Детали
        return

    if ws.title == "Повторы ИИН":
        # ['Дата', 'ИИН', 'ФИО', 'Кредит', 'Кол-во К', 'Детали К', 'Дебет', 'Кол-во Д', 'Детали Д', 'Разница', 'Кол-во всего', 'Банк']
        ws.column_dimensions['B'].width = 15 # ИИН
        ws.column_dimensions['C'].width = 35 # ФИО
        ws.column_dimensions['D'].width = 20 # Кредит
        ws.column_dimensions['F'].width = 50 # Детали К
        ws.column_dimensions['G'].width = 20 # Дебет
        ws.column_dimensions['I'].width = 50 # Детали Д
        return

    # Для стандартных листов (Приход, Расход и т.д.)
    # [№, Банк, Дата, Сумма, Валюта, (Сумма2), ...]
    # Последняя колонка - Детали
    last_char = get_column_letter(max_col)
    ws.column_dimensions[last_char].width = 350
    ws.column_dimensions[get_column_letter(max_col-1)].width = 20 # Предпоследняя (Банк или БИН)
    
    # Специфические настройки, если нужно
    if max_col >= 6:
        ws.column_dimensions['E'].width = 12 # Валюта обычно здесь, если сдвинута

def apply_style_and_filter(ws, header_row_idx, last_row_idx):
    header_font = Font(bold=True)
    normal_font = Font(bold=False) 
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                         top=Side(style='thin'), bottom=Side(style='thin'))
    grey_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    max_col = ws.max_column

    money_cols = set()
    for col_idx in range(1, max_col + 1): 
        cell = ws.cell(row=header_row_idx, column=col_idx)
        cell.font = header_font
        cell.fill = grey_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Проверяем, похоже ли это на колонку с деньгами
        h_val = str(cell.value).lower() if cell.value else ""
        if any(k in h_val for k in ['сумма', 'кредит', 'дебет', 'разница']):
            money_cols.add(col_idx)

    for row in range(header_row_idx + 1, last_row_idx + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = normal_font 
            cell.border = thin_border
            
            # Применяем формат чисел, если это колонка с деньгами
            if col in money_cols:
                cell.number_format = '#,##0.00'
            
            if col == 2: 
                cell.alignment = Alignment(horizontal='center')
            elif col == max_col: 
                cell.alignment = Alignment(horizontal='left', wrap_text=True)
            elif (max_col == 8 and (col == 6 or col == 7)) or (max_col == 7 and (col == 5 or col == 6)):
                 cell.alignment = Alignment(horizontal='center')
            else:
                cell.alignment = Alignment(horizontal='center')

    last_col_letter = get_column_letter(max_col)
    if last_row_idx >= header_row_idx:
        ws.auto_filter.ref = f"A{header_row_idx}:{last_col_letter}{last_row_idx}"

    set_ideal_column_widths(ws)

def add_total_row(ws, row_idx, sum_credit=None, sum_debit=None, credit_col=None, debit_col=None):
    label_cell = ws.cell(row=row_idx, column=2)
    label_cell.value = "ИТОГО ВСЕГО:"
    label_cell.font = Font(bold=True)
    label_cell.alignment = Alignment(horizontal='right')
    label_cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    number_fmt = '#,##0.00'

    if sum_credit is not None and credit_col is not None:
        c_cell = ws.cell(row=row_idx, column=credit_col)
        c_cell.value = sum_credit
        c_cell.font = Font(bold=True)
        c_cell.number_format = number_fmt
        c_cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    if sum_debit is not None and debit_col is not None:
        d_cell = ws.cell(row=row_idx, column=debit_col)
        d_cell.value = sum_debit
        d_cell.font = Font(bold=True)
        d_cell.number_format = number_fmt
        d_cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

def find_col_name(columns, keywords):
    cols_lower = [str(c).strip().lower() for c in columns]
    for k in keywords:
        for i, col in enumerate(cols_lower):
            if k in col: return columns[i]
    return None

def safe_get_col(df, keywords):
    for col in df.columns:
        # Normalize column name: lowercase, replace newline with space, remove double spaces
        c_low = str(col).lower().replace('\n', ' ').replace('  ', ' ').strip()
        if any(k in c_low for k in keywords):
            return df[col]
    return None

def extract_bin_robust(text):
    if not isinstance(text, str): return ""
    # Priority: Labeled IIN/BIN
    match = re.search(r'(?:ИИН|БИН|IIN|BIN|РНН)\W*?(\d{12})', text, re.IGNORECASE)
    if match: return match.group(1)
    # Fallback: First valid 12 digits
    match_raw = re.search(r'(?<!\d)(\d{12})(?!\d)', text)
    if match_raw: return match_raw.group(1)
    return ""

def load_and_normalize(filepath):
    print(f"   -> Читаю: {filepath}")
    ext = filepath.split('.')[-1].lower()
    df = None
    header_lines = []
    
    try:
        if ext == 'csv':
            encoding = 'cp1251'
            try:
                with open(filepath, 'r', encoding = 'utf-8' ) as f: f.read()
                encoding = 'utf8'
            except: pass
            with open(filepath , 'r' , encoding=encoding,errors = 'replace') as f:
                lines = f.readlines()

            table_start_idx = 0
            for i, line in enumerate(lines[:50]):
                if 'CONTRACT_NUMBER' in line: 
                    table_start_idx = i
                    break
                l_low = line.lower()
                if any(x in l_low for x in MAP_DATE) and (any(x in l_low for x in MAP_DEBIT) or any(x in l_low for x in MAP_CREDIT)):
                    table_start_idx = i
                    break
            header_lines = [l.strip().replace(';', ' ') for l in lines[:table_start_idx] if l.strip()]
            try:
                df = pd.read_csv(filepath, sep=';', header=table_start_idx, encoding=encoding, on_bad_lines='skip')
                if len(df.columns) < 2: df = pd.read_csv(filepath, sep=',', header=table_start_idx, encoding=encoding)
            except:
                df = pd.read_csv(filepath, sep=None, engine='python', header=table_start_idx, encoding=encoding)

        elif ext in ['html', 'htm']:
            dfs = pd.read_html(filepath, encoding='utf-8')
            for d in dfs:
                c_str = " ".join([str(c).lower() for c in d.columns])
                if any(x in c_str for x in MAP_DATE):
                    df = d
                    break
        elif ext in ['xls', 'xlsx']:
            is_likely_html = False
            try:
                with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                    start_content = f.read(4096).lower()
                    if '<html' in start_content or '<table' in start_content or '<?xml' in start_content:
                        is_likely_html = True
            except: pass

            df_raw = None
            
            def try_read_html(fp):
                for enc in ['utf-8', 'cp1251']:
                    try:
                        dfs = pd.read_html(fp, encoding=enc)
                        if dfs: 
                           print(f"   (Прочитан как HTML: {enc})")
                           return max(dfs, key=len)
                    except: continue
                return None

            if is_likely_html:
                df_raw = try_read_html(filepath)
                if df_raw is None:
                     print("   (Не удалось прочитать как HTML, пробую как Excel...)")
                     try: df_raw = pd.read_excel(filepath, header=None)
                     except: pass
            else:
                try:
                    df_raw = pd.read_excel(filepath, header=None)
                except Exception as e_xls:
                    print(f"   (Ошибка Excel: {e_xls}. Пробую HTML...)")
                    df_raw = try_read_html(filepath)
            
            if df_raw is None:
                 raise ValueError("Не удалось прочитать файл ни как Excel, ни как HTML.")

            header_idx = 0
            found_header = False
            
            # 1. Строгий поиск: Дата И (Дебет ИЛИ Кредит ИЛИ Сумма) -> Лучше всего для таблиц
            for i in range(min(100, len(df_raw))):
                row_str = " ".join([str(x).lower() for x in df_raw.iloc[i].values])
                
                has_date = any(k in row_str for k in MAP_DATE)
                has_money = any(k in row_str for k in MAP_DEBIT + MAP_CREDIT + ['сумма', 'sum', 'amount'])
                
                if has_date and has_money:
                    header_idx = i
                    found_header = True
                    break
            
            # 2. Мягкий поиск: Только Дата (если строгий не сработал), но пропускаем известные метаданные
            if not found_header:
                 print("   (Строгий поиск заголовков не дал результата, пробую мягкий поиск...)")
                 for i in range(min(100, len(df_raw))):
                    row_str = " ".join([str(x).lower() for x in df_raw.iloc[i].values])
                    
                    # Избегаем захвата метаданных вроде "Date of last operation" в качестве заголовка
                    if 'последн' in row_str and 'операци' in row_str: continue
                    if 'выписка за период' in row_str: continue
                    
                    if any(k in row_str for k in MAP_DATE):
                        header_idx = i
                        break
            
            for i in range(header_idx):
                parts = [str(x) for x in df_raw.iloc[i].values if pd.notna(x)]
                if parts: header_lines.append("   ".join(parts))
            df_raw.columns = df_raw.iloc[header_idx]
            df = df_raw.iloc[header_idx+1:].reset_index(drop=True)

    except Exception as e:
        print(f"Ошибка чтения: {e}")
        return None, None

    if df is None or df.empty: return None, None

    if df is None or df.empty: return None, None

    # DEBUG: Печать первых строк если нужно
    # print("   [DEBUG] Top 5 columns:", df.columns.tolist())
    # print("   [DEBUG] Top 5 rows values:", df.head(5).values.tolist())

    # Нормализация имен колонок в наборе для детектирования
    cols_set = set([str(c).lower().strip().replace('\n', ' ').replace('  ', ' ') for c in df.columns])
    
    # Если колонки выглядят сломанными (все nan или числа), пробуем сканировать первые строки, чтобы найти лучший заголовок
    # Это чинит случаи, когда сканер MAP_DATE прошел, но выбрал плохую строку или сбойнул.
    if len(cols_set) == 1 and 'nan' in cols_set:
         print("   (Предупреждение: Заголовки Nan, пытаюсь найти строку заголовков в данных...)")
         # Повторное сканирование внутри dataframe
         new_header_idx = -1
         for i in range(min(20, len(df))):
             row_vals = [str(x).lower() for x in df.iloc[i].values]
             if any(k in row_vals for k in MAP_DATE) and any(k in row_vals for k in ['сумма', 'дебет', 'кредит', 'amount']):
                 new_header_idx = i
                 break
         
         if new_header_idx != -1:
             print(f"   -> Нашел новые заголовки на строке {new_header_idx} внутри данных")
             df.columns = df.iloc[new_header_idx]
             df = df.iloc[new_header_idx+1:].reset_index(drop=True)
             cols_set = set([str(c).lower().strip().replace('\n', ' ').replace('  ', ' ') for c in df.columns])

    ideal = pd.DataFrame()
    
    bank_name = "НЕ ОПРЕДЕЛЕН"
    
    # 1. FREEDOM BANK
    if 'обороты по дебету' in cols_set and 'банк корреспондента' in cols_set and 'описание' in cols_set:
        bank_name = "FREEDOM BANK"
        print(f"   -> Определен банк: {bank_name}")
        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата операции']), dayfirst=True, errors='coerce').dt.date
        ideal['Сумма дебет'] = safe_get_col(df, ['обороты по дебету']).apply(clean_money)
        ideal['Сумма кредит'] = safe_get_col(df, ['обороты по кредиту']).apply(clean_money)
        ideal['Валюта'] = safe_get_col(df, ['код валюты'])
        ideal['Детали'] = safe_get_col(df, ['описание']).astype(str)
        
        bin_corr = safe_get_col(df, ['иин/бин корреспондента'])
        ideal['БИН/ИИН'] = bin_corr.fillna("").astype(str) if bin_corr is not None else ""
        
        corr_name = safe_get_col(df, ['фио/наименование корреспондента'])
        if corr_name is not None: ideal['Детали'] = ideal['Детали'] + " | " + corr_name.fillna("").astype(str)
        
        ideal['Мой счет'] = safe_get_col(df, ['номер счета клиента', 'номер счета']).fillna("").astype(str)
        ideal['Счет контрагента'] = safe_get_col(df, ['номер счета корреспондента']).fillna("").astype(str)
        ideal['Банк контрагента'] = safe_get_col(df, ['bank corresp.', 'банк корреспондента']).fillna("").astype(str)
        ideal['__KNP_RAW'] = ""

    # 2. HALYK BANK
    # Заголовки пользователя: №, Дата Операции, Сумма кредит, Сумма Дебет, Валюта, Детали
    elif ('сумма кредит' in cols_set and 'сумма дебет' in cols_set and 'детали' in cols_set):
        bank_name = "HALYK BANK"
        print(f"   -> Определен банк: {bank_name}")
        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата операции']), dayfirst=True, errors='coerce').dt.date
        ideal['Сумма кредит'] = safe_get_col(df, ['сумма кредит']).apply(clean_money)
        ideal['Сумма дебет'] = safe_get_col(df, ['сумма дебет']).apply(clean_money)
        ideal['Валюта'] = safe_get_col(df, ['валюта'])
        ideal['Детали'] = safe_get_col(df, ['детали']).astype(str)
        ideal['БИН/ИИН'] = ideal['Детали'].apply(extract_bin_from_text)
        ideal['Счет контрагента'] = ideal['Детали'].apply(extract_iban_from_text)
        ideal['Мой счет'] = ""
        ideal['Банк контрагента'] = ""
        ideal['__KNP_RAW'] = ""

    # 3. KASPI BANK
    elif 'наименование бенефициара (отправителя денег)' in cols_set or 'бик банка бенефициара (отправителя денег)' in cols_set:
        bank_name = "KASPI BANK"
        print(f"   -> Определен банк: {bank_name}")
        
        # Проверка подзаголовков (Дебет/Кредит обычно под Оборотами)
        if not df.empty:
            first_row_vals = [str(x).lower().strip() for x in df.iloc[0].values]
            if 'дебет' in first_row_vals and 'кредит' in first_row_vals:
                new_cols = list(df.columns)
                for i, val in enumerate(first_row_vals):
                    if val == 'дебет': new_cols[i] = 'Дебет'
                    elif val == 'кредит': new_cols[i] = 'Кредит'
                df.columns = new_cols
                df = df.iloc[1:].reset_index(drop=True)

        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата операции']), dayfirst=True, errors='coerce').dt.date
        ideal['Детали'] = safe_get_col(df, ['назначение платежа']).astype(str)
        deb = safe_get_col(df, ['дебет'])
        if deb is not None: ideal['Сумма дебет'] = deb.apply(clean_money)
        else: ideal['Сумма дебет'] = 0.0
        cred = safe_get_col(df, ['кредит'])
        if cred is not None: ideal['Сумма кредит'] = cred.apply(clean_money)
        else: ideal['Сумма кредит'] = 0.0
        ideal['Валюта'] = 'KZT'
        ben_name = safe_get_col(df, ['наименование бенефициара', 'наименование бенефициара (отправителя денег)'])
        if ben_name is not None: ideal['Детали'] = ideal['Детали'] + " | " + ben_name.fillna("").astype(str)
        ideal['Счет контрагента'] = safe_get_col(df, ['иик бенефициара', 'иик бенефициара (отправителя денег)']).fillna("").astype(str)
        ideal['Банк контрагента'] = safe_get_col(df, ['бик банка бенефициара', 'бик банка бенефициара (отправителя денег)']).fillna("").astype(str)
        bin_col = safe_get_col(df, ['иин/бин'])
        ideal['БИН/ИИН'] = bin_col.fillna("").astype(str) if bin_col is not None else ""
        if ideal['БИН/ИИН'].replace("", pd.NA).isna().all(): ideal['БИН/ИИН'] = ideal['Детали'].apply(extract_bin_from_text)
        ideal['Мой счет'] = ""
        ideal['__KNP_RAW'] = ""

    # 4. BANK CENTER CREDIT (BCC)
    # 4. BANK CENTER CREDIT (BCC)
    elif 'наименование/фио' in cols_set and 'иин/бин контрагента' in cols_set:
        bank_name = "BCC (Банк ЦентрКредит)"
        print(f"   -> Определен банк: {bank_name}")
        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата']), dayfirst=True, errors='coerce').dt.date
        ideal['Валюта'] = safe_get_col(df, ['валюта'])
        
        ideal['Детали'] = safe_get_col(df, ['назначение платежа']).astype(str)
        contr_name = safe_get_col(df, ['наименование контрагента'])
        if contr_name is not None:
             ideal['Детали'] = ideal['Детали'] + " | " + contr_name.fillna("").astype(str)

        ideal['Сумма дебет'] = safe_get_col(df, ['дебетовый оборот']).apply(clean_money)
        ideal['Сумма кредит'] = safe_get_col(df, ['кредитовый оборот']).apply(clean_money)
        
        ideal['Счет контрагента'] = safe_get_col(df, ['счет-корреспондент']).fillna("").astype(str)
        ideal['Банк контрагента'] = safe_get_col(df, ['наименование банка корреспондента']).fillna("").astype(str)
        
        # Важно: Сопоставить ИИН контрагента в главную колонку БИН/ИИН для анализа
        ideal['БИН/ИИН'] = safe_get_col(df, ['иин/бин контрагента']).fillna("").astype(str)
        ideal['Мой счет'] = safe_get_col(df, ['номер счета']).fillna("").astype(str)
        
        knp = safe_get_col(df, ['кнп'])
        if knp is not None:
             ideal['__KNP_RAW'] = knp.apply(clean_knp_value)
             ideal['Детали'] = ideal['Детали'] + " | КНП: " + ideal['__KNP_RAW']
        else: ideal['__KNP_RAW'] = ""

    # 5. EURASIAN BANK
    elif 'номер документа клиента' in cols_set and 'дата проводки' in cols_set and 'вид операции' in cols_set:
        bank_name = "EURASIAN BANK"
        print(f"   -> Определен банк: {bank_name}")
        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата проводки']), dayfirst=True, errors='coerce').dt.date
        
        col_deb = safe_get_col(df, ['дебет'])
        ideal['Сумма дебет'] = col_deb.apply(clean_money) if col_deb is not None else 0.0

        col_cred = safe_get_col(df, ['кредит'])
        ideal['Сумма кредит'] = col_cred.apply(clean_money) if col_cred is not None else 0.0

        col_det = safe_get_col(df, ['назначение платежа'])
        ideal['Детали'] = col_det.astype(str) if col_det is not None else ""
        
        ideal['Валюта'] = 'KZT'
        
        col_corr_acc = safe_get_col(df, ['иик бенефициара'])
        ideal['Счет контрагента'] = col_corr_acc.fillna("").astype(str) if col_corr_acc is not None else ""
        
        col_corr_bank = safe_get_col(df, ['наименование банка бенефициара', 'банк бенефициара', 'бик банка'])
        ideal['Банк контрагента'] = col_corr_bank.fillna("").astype(str) if col_corr_bank is not None else ""
        
        col_bin = safe_get_col(df, ['иин/бин бенефициара'])
        ideal['БИН/ИИН'] = col_bin.fillna("").astype(str) if col_bin is not None else ""
        
        ben_name = safe_get_col(df, ['наименование бенефициара'])
        if ben_name is not None: ideal['Детали'] = ideal['Детали'] + " | " + ben_name.fillna("").astype(str)
        ideal['Мой счет'] = ""
        ideal['__KNP_RAW'] = ""

    # 6. BEREKE BANK
    elif 'обороты в валюте счета' in cols_set or any('обороты в валюте' in c for c in cols_set):
        bank_name = "BEREKE BANK"
        print(f"   -> Определен банк: {bank_name}")
        
        # Проверка подзаголовков (часто в Bereke: "Turnover" объединенная ячейка над "Debit"/"Credit")
        if not df.empty and ('дебет' not in cols_set or 'кредит' not in cols_set):
            r0 = [str(x).lower().strip() for x in df.iloc[0].values]
            if 'дебет' in r0 and 'кредит' in r0:
                print("   -> Обнаружены подзаголовки (Дебет/Кредит), применяю...")
                df.columns = df.iloc[0]
                df = df.iloc[1:].reset_index(drop=True)
                cols_set = set([str(c).lower().strip() for c in df.columns])

        date_col = safe_get_col(df, ['дата транзакции', 'дата'])
        ideal['Дата операции'] = pd.to_datetime(date_col, dayfirst=True, errors='coerce').dt.date
        
        if 'дебет' in cols_set: ideal['Сумма дебет'] = safe_get_col(df, ['дебет']).apply(clean_money)
        else: ideal['Сумма дебет'] = 0.0
        
        if 'кредит' in cols_set: ideal['Сумма кредит'] = safe_get_col(df, ['кредит']).apply(clean_money)
        else: ideal['Сумма кредит'] = 0.0
        
        ideal['Детали'] = safe_get_col(df, ['назначение платежа']).astype(str)
        ideal['Валюта'] = 'KZT'
        
        # Сложная колонка: "Счет, наименование БИН/ИИН"
        complex_col = safe_get_col(df, ['счет, наименование бин/иин'])
        if complex_col is not None:
             complex_col = complex_col.fillna("").astype(str)
             ideal['Счет контрагента'] = complex_col.apply(extract_iban_from_text)
             ideal['БИН/ИИН'] = complex_col.apply(extract_bin_robust)
             # Добавляем сложную инфо в Детали
             ideal['Детали'] = ideal['Детали'] + " | " + complex_col
        else:
             ideal['БИН/ИИН'] = ideal['Детали'].apply(extract_bin_from_text)
             ideal['Счет контрагента'] = ideal['Детали'].apply(extract_iban_from_text)

        ideal['Мой счет'] = ""
        ideal['Банк контрагента'] = safe_get_col(df, ['банка']).fillna("").astype(str)
        ideal['__KNP_RAW'] = safe_get_col(df, ['коды екнп']).fillna("").astype(str) if safe_get_col(df, ['коды екнп']) is not None else ""

    # 7. ALATAU CITY BANK
    # 7. ALATAU CITY BANK
    elif 'референс' in cols_set and 'банк корресп.' in cols_set and 'счет корресп.' in cols_set:
        bank_name = "ALATAU CITY BANK"
        print(f"   -> Определен банк: {bank_name}")
        ideal['Дата операции'] = pd.to_datetime(safe_get_col(df, ['дата']), dayfirst=True, errors='coerce').dt.date
        ideal['Сумма дебет'] = safe_get_col(df, ['дебет']).apply(clean_money)
        ideal['Сумма кредит'] = safe_get_col(df, ['кредит']).apply(clean_money)
        ideal['Детали'] = safe_get_col(df, ['назначение платежа']).astype(str)
        ideal['Валюта'] = 'KZT'
        ideal['Банк контрагента'] = safe_get_col(df, ['банк корресп.']).fillna("").astype(str)
        
        # Обработка смешанной колонки "Account", которая содержит Счет + Имя + ИИН
        raw_corr_account = safe_get_col(df, ['счет корресп.']).fillna("").astype(str)
        ideal['Счет контрагента'] = raw_corr_account.apply(extract_iban_from_text)
        
        # Добавляем эту богатую инфо в Детали, чтобы Имя/ИИН можно было найти там тоже
        ideal['Детали'] = ideal['Детали'] + " | " + raw_corr_account
        
        # Извлечение ИИН
        im_bin_col = safe_get_col(df, ['бин/иин', 'иин/бин'])
        if im_bin_col is not None and not im_bin_col.isna().all():
             ideal['БИН/ИИН'] = im_bin_col.fillna("").astype(str)
        else:
             # Пробуем извлечь из смешанной колонки Account сперва (высокая точность)
             ideal['БИН/ИИН'] = raw_corr_account.apply(extract_bin_robust)
             
             # Fallback (запасной вариант) в детали, если все еще пусто
             mask_empty = (ideal['БИН/ИИН'] == "") | (ideal['БИН/ИИН'].isna())
             if mask_empty.any():
                 ideal.loc[mask_empty, 'БИН/ИИН'] = ideal.loc[mask_empty, 'Детали'].apply(extract_bin_robust)

        my_account_col = safe_get_col(df, ['счет'])
        if my_account_col is not None:
            ideal['Мой счет'] = my_account_col.fillna("").astype(str)
        else:
            ideal['Мой счет'] = ""
        ideal['__KNP_RAW'] = ""

    else:
        # УНИВЕРСАЛЬНЫЙ РЕЖИМ
        print("   -> Режим: УНИВЕРСАЛЬНЫЙ (Попытка чтения неизвестного формата)")
        print(f"   -> Вижу колонки: {list(cols_set)}")
        date_col = safe_get_col(df, ['дата операции', 'дата', 'date'])
        if date_col is None: return None, None
        ideal['Дата операции'] = pd.to_datetime(date_col, dayfirst=True, errors='coerce').dt.date
        
        deb = safe_get_col(df, ['дебет', 'сумма дебет', 'debit'])
        cred = safe_get_col(df, ['кредит', 'сумма кредит', 'credit'])
        
        if deb is not None: ideal['Сумма дебет'] = deb.apply(clean_money)
        else: ideal['Сумма дебет'] = 0.0
        
        if cred is not None: ideal['Сумма кредит'] = cred.apply(clean_money)
        else: ideal['Сумма кредит'] = 0.0
        
        details = safe_get_col(df, ['назначение платежа', 'детали', 'описание'])
        ideal['Детали'] = details.astype(str) if details is not None else ""
        
        ideal['Валюта'] = 'KZT'
        ideal['БИН/ИИН'] = ideal['Детали'].apply(extract_bin_from_text)
        ideal['Счет контрагента'] = ideal['Детали'].apply(extract_iban_from_text)
        ideal['Мой счет'] = ""
        ideal['Банк контрагента'] = ""
        ideal['__KNP_RAW'] = ""

    ideal['Банк'] = bank_name
    
    # Колонки, включая Банк, перед Деталями
    std_cols = ['Банк', 'Дата операции', 'Сумма кредит', 'Сумма дебет', 'Валюта', 
                'Счет контрагента', 'БИН/ИИН', 'Банк контрагента', 'Мой счет', 'Детали', '__KNP_RAW']
    
    for c in std_cols:
        if c not in ideal.columns: ideal[c] = ""
        
    ideal = ideal.dropna(subset=['Дата операции'])
    
    # Возврат нормализованного DF (заголовки не важны для слияния)
    return ideal[std_cols], []

def save_ideal(df, header_lines, filename):
    base_name = os.path.splitext(filename)[0]
    ts = datetime.now().strftime('%H%M')
    output_filename = f"{OUTPUT_PREFIX}{base_name}_{ts}.xlsx"
    
    df_for_logic = df.copy()
    if '__KNP_RAW' in df.columns:
        df = df.drop(columns=['__KNP_RAW'])
    
    df_inc = df[df['Сумма кредит'] > 0].copy().drop(columns=['Сумма дебет'])
    df_exp = df[df['Сумма дебет'] != 0].copy().drop(columns=['Сумма кредит'])
    
    mask_return = df['Детали'].astype(str).str.contains('возврат', case=False, na=False)
    df_return = df[mask_return].copy()
    
    df_rest = df[~mask_return].copy() 

    df_com = df_rest[df_rest['Детали'].astype(str).str.contains('комиссия', case=False, na=False)].copy()
    df_zp = df_rest[df_rest['Детали'].astype(str).str.contains(r'зп|заработная плата|аванс', case=False, regex=True, na=False)].copy()
    df_osms = df_rest[df_rest['Детали'].astype(str).str.contains('оплата оосмс', case=False, na=False)].copy()

    pattern_012 = r'(?<!№\s)(?<!№)(?<!\d)012(?!\d)|социальные отчисления'
    df_012 = df_rest[df_rest['Детали'].astype(str).str.contains(pattern_012, case=False, regex=True, na=False)].copy()



    with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
        
        # --- ЛИСТ 1 ---
        # Пользователь хочет "Банк" после "№"
        cols_list1 = ['№', 'Банк', 'Дата операции', 'Сумма кредит', 'Сумма дебет', 'Валюта', 'Счет контрагента', 'БИН/ИИН', 'Детали']
        # Убеждаемся, что они существуют
        for c in cols_list1:
             if c not in df.columns: df[c] = ""
        
        df_list1 = df[cols_list1].copy()

        start_row = len(header_lines) + 3
        df_list1.to_excel(writer, sheet_name='Лист1', index=False, startrow=start_row)
        ws = writer.sheets['Лист1']
        ws.cell(1, 1, "УНИВЕРСАЛЬНАЯ ВЫПИСКА").font = Font(bold=True, size=14)
        for i, line in enumerate(header_lines):
            ws.cell(i+2, 1, line).font = Font(bold=True)
        
        last_row = start_row + 1 + len(df)
        apply_style_and_filter(ws, start_row + 1, last_row)
        add_total_row(ws, last_row + 1, 
                      sum_credit=df['Сумма кредит'].sum(),
                      sum_debit=df['Сумма дебет'].sum(),
                      credit_col=4, debit_col=5)

        # --- ПРИХОД ---
        df_inc.to_excel(writer, sheet_name='Приход', index=False)
        ws_inc = writer.sheets['Приход']
        last_row_inc = 1 + len(df_inc)
        apply_style_and_filter(ws_inc, 1, last_row_inc)
        add_total_row(ws_inc, last_row_inc + 1, sum_credit=df_inc['Сумма кредит'].sum(), credit_col=4)

        # --- РАСХОД ---
        df_exp.to_excel(writer, sheet_name='Расход', index=False)
        ws_exp = writer.sheets['Расход']
        last_row_exp = 1 + len(df_exp)
        apply_style_and_filter(ws_exp, 1, last_row_exp)
        add_total_row(ws_exp, last_row_exp + 1, sum_debit=df_exp['Сумма дебет'].sum(), debit_col=5)

        # --- ВОЗВРАТ ---
        if not df_return.empty:
            df_return.to_excel(writer, sheet_name='Возврат', index=False)
            ws_ret = writer.sheets['Возврат']
            last_row_ret = 1 + len(df_return)
            apply_style_and_filter(ws_ret, 1, last_row_ret)
            add_total_row(ws_ret, last_row_ret + 1, 
                          sum_credit=df_return['Сумма кредит'].sum(),
                          sum_debit=df_return['Сумма дебет'].sum(),
                          credit_col=4, debit_col=5)

        # --- КОМИССИЯ ---
        if not df_com.empty:
            df_com.to_excel(writer, sheet_name='Комиссия', index=False)
            ws_c = writer.sheets['Комиссия']
            last_row_c = 1 + len(df_com)
            apply_style_and_filter(ws_c, 1, last_row_c)
            add_total_row(ws_c, last_row_c + 1, 
                          sum_credit=df_com['Сумма кредит'].sum(),
                          sum_debit=df_com['Сумма дебет'].sum(),
                          credit_col=4, debit_col=5)

        # --- ЗАРПЛАТА ---
        if not df_zp.empty:
            df_zp.to_excel(writer, sheet_name='Зарплата', index=False)
            ws_zp = writer.sheets['Зарплата']
            last_row_zp = 1 + len(df_zp)
            apply_style_and_filter(ws_zp, 1, last_row_zp)
            add_total_row(ws_zp, last_row_zp + 1, 
                          sum_credit=df_zp['Сумма кредит'].sum(),
                          sum_debit=df_zp['Сумма дебет'].sum(),
                          credit_col=4, debit_col=5)

        # --- ОПЛАТА ООСМС ---
        if not df_osms.empty:
            df_osms.to_excel(writer, sheet_name='Оплата ООСМС', index=False)
            ws_osms = writer.sheets['Оплата ООСМС']
            last_row_osms = 1 + len(df_osms)
            apply_style_and_filter(ws_osms, 1, last_row_osms)
            add_total_row(ws_osms, last_row_osms + 1, 
                          sum_credit=df_osms['Сумма кредит'].sum(),
                          sum_debit=df_osms['Сумма дебет'].sum(),
                          credit_col=4, debit_col=5)

        # --- 012 ---
        if not df_012.empty:
            df_012.to_excel(writer, sheet_name='012', index=False)
            ws_012 = writer.sheets['012']
            last_row_012 = 1 + len(df_012)
            apply_style_and_filter(ws_012, 1, last_row_012)
            add_total_row(ws_012, last_row_012 + 1, 
                          sum_credit=df_012['Сумма кредит'].sum(),
                          sum_debit=df_012['Сумма дебет'].sum(),
                          credit_col=4, debit_col=5)



        # Помощник для извлечения ИИН
        def get_iin_from_row(r):
            # Приоритет 1: Ищем 12 цифр в Деталях (Физ. лицо)
            det = str(r['Детали'])
            match = re.search(r'(?<!\d)(\d{12})(?!\d)', det)
            if match: return match.group(1)
            
            # Приоритет 2: Используем колонку (Организация/Банк)
            val = str(r['БИН/ИИН']).strip()
            if re.match(r'^\d{12}$', val): return val
            return None

        # --- ПОСТУПЛЕНИЕ ЕНПФ ---
        KEYWORDS_INCOME = ['единые пенсионные выплаты', 'стоматологические услуги', 'пенсионные выплаты', 'отбасы банк']
        pat_inc = '|'.join(KEYWORDS_INCOME)
        
        # Фильтр для пенсионных поступлений
        mask_enpf = df['Детали'].astype(str).str.contains(pat_inc, case=False, regex=True, na=False) & (df['Сумма кредит'] > 0)
        df_enpf_raw = df[mask_enpf].copy()
        
        print(f"   (ЕНПФ: Найдено предварительно {len(df_enpf_raw)} строк)")

        if not df_enpf_raw.empty:
            # Важное исправление: Перезаписываем БИН/ИИН индивидуальным ИИН из деталей для правильной группировки
            def smart_extract_iin(row):
                 found = get_iin_from_row(row)
                 return found if found else row['БИН/ИИН']
            
            df_enpf_raw['БИН/ИИН'] = df_enpf_raw.apply(smart_extract_iin, axis=1)

            enpf_data = {}
            for idx, row in df_enpf_raw.iterrows():
                iin = str(row['БИН/ИИН']).strip()
                if not iin: continue
                
                if iin not in enpf_data:
                    enpf_data[iin] = {'fio': '', 'amount': 0.0, 'count': 0, 'curr': row['Валюта'], 'details': set(), 'banks': set()}
                
                enpf_data[iin]['amount'] += float(row['Сумма кредит'])
                enpf_data[iin]['count'] += 1
                enpf_data[iin]['details'].add(str(row['Детали']))
                
                # Банка может не быть в строке, если слияние прошло неверно, но он должен быть
                if 'Банк' in row: enpf_data[iin]['banks'].add(str(row['Банк']))
                
                if not enpf_data[iin]['fio']:
                     match_fio = re.search(r'(?<!\d)\d{12}(?!\d)\s+([A-Za-zА-Яа-яЁёӘәІіҢңҒғҮүҰұҚқӨөҺһ\-\s\.]+)', str(row['Детали']))
                     if match_fio:
                         enpf_data[iin]['fio'] = match_fio.group(1).strip()
            
            enpf_rows = []
            for iin, d in enpf_data.items():
                det_str = " || ".join(sorted(d['details']))
                bank_str = " || ".join(sorted(d['banks']))
                enpf_rows.append({
                    'Банк': bank_str,
                    'ИИН': iin,
                    'ФИО': d['fio'],
                    'Сумма поступлений': d['amount'],
                    'Валюта': d['curr'],
                    'кол-во операции': d['count'],
                    'Детали': det_str
                })
            
            df_enpf = pd.DataFrame(enpf_rows)
            if not df_enpf.empty:
                df_enpf = df_enpf.sort_values(by='Сумма поступлений', ascending=False)
                df_enpf.insert(0, '№', range(1, len(df_enpf)+1))
                
                df_enpf.to_excel(writer, sheet_name='Поступление ЕНПФ', index=False)
                ws_enpf = writer.sheets['Поступление ЕНПФ']
                last_row_enpf = 1 + len(df_enpf)
                apply_style_and_filter(ws_enpf, 1, last_row_enpf)
                
                ws_enpf.column_dimensions['A'].width = 5
                ws_enpf.column_dimensions['B'].width = 20 # Bank
                ws_enpf.column_dimensions['C'].width = 15 # IIN
                ws_enpf.column_dimensions['D'].width = 35 # FIO
                ws_enpf.column_dimensions['E'].width = 20 # Sum
                ws_enpf.column_dimensions['H'].width = 60 # Details
                
                for r in range(2, last_row_enpf + 1):
                    ws_enpf.cell(r, 5).number_format = '#,##0.00'
                    ws_enpf.cell(r, 8).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

                add_total_row(ws_enpf, last_row_enpf + 1, sum_credit=df_enpf['Сумма поступлений'].sum(), credit_col=5)

        # --- ПОВТОРЫ ИИН (АНАЛИЗ СХЕМ) ---
        KEYWORDS_OUTCOME = ['прочие безвозмездные переводы', 'благотворительность', 'дары', 'проданные лотерейные билеты', 
                            'наследование', 'платежи за профессиональные', 'научные и технические услуги', 
                            'возврат средств', '859', 'без ндс']
        pat_out = '|'.join(KEYWORDS_OUTCOME)
        
        KEYWORDS_EXCLUDE_INCOME = ['сторнирование', 'возврат', 'комиссия', 'ведение счета', 'плата за обслуживание']

        scheme_data = {}

        for idx, row in df.iterrows():
            details = str(row['Детали']).lower()
            c_val = row['Сумма кредит'] if pd.notnull(row['Сумма кредит']) else 0
            d_val = row['Сумма дебет'] if pd.notnull(row['Сумма дебет']) else 0
            
            # Проверка KNP 423 - ИСКЛЮЧАЕМ ПОГАШЕНИЕ ДОЛГОСРОЧНЫХ ЗАЙМОВ
            is_423 = False
            if '__KNP_RAW' in row and str(row['__KNP_RAW']) == '423':
                is_423 = True
            elif re.search(r'(?<!\d)423(?!\d)', details):
                is_423 = True
            
            # Пропускаем транзакции с КНП 423
            if is_423:
                continue
            
            # Исключаем операции по вкладам (прием и выплата)
            if 'прием вклада' in details or 'выплата вклада' in details:
                continue
            
            # Проверка KNP 841
            is_841 = False
            if '__KNP_RAW' in row and str(row['__KNP_RAW']) == '841':
                is_841 = True
            elif re.search(r'(?<!\d)841(?!\d)', details):
                is_841 = True

            # Проверка ключевых слов + KNP 841 (Исключаем технические возвраты/комиссии из Дохода)
            is_inc_candidate = (c_val > 0) and (re.search(pat_inc, details, re.IGNORECASE) or is_841)
            is_technical = any(ex in details for ex in KEYWORDS_EXCLUDE_INCOME)
            is_inc = is_inc_candidate and not is_technical
            
            # Расслабленный Расход: Любой дебет для идентифицированного ИИН интересен
            is_out = (d_val != 0)

            if not is_inc and not is_out:
                continue

            iin = get_iin_from_row(row)
            if not iin: continue

            if iin not in scheme_data:
                scheme_data[iin] = {
                    'dates': [], 'credit': 0.0, 'debit': 0.0, 
                    'det_k': [], 'det_d': [], 'fio': "",
                    'count': 0, 'count_k': 0, 'count_d': 0, 'banks': set()
                }
            
            # Update data
            scheme_data[iin]['count'] += 1
            if row['Дата операции']:
                scheme_data[iin]['dates'].append(row['Дата операции'])
            
            if 'Банк' in row and row['Банк']:
                scheme_data[iin]['banks'].add(str(row['Банк']))

            # Извлечение ФИО (обычно только из Дохода, но пытаемся найти лучшее соответствие в строке)
            if is_inc and not scheme_data[iin]['fio']:
                 match_fio = re.search(r'(?<!\d)\d{12}(?!\d)\s+([A-Za-zА-Яа-яЁёӘәІіҢңҒғҮүҰұҚқӨөҺһ\-\s\.]+)', str(row['Детали']))
                 if match_fio:
                     scheme_data[iin]['fio'] = match_fio.group(1).strip()

            if is_inc:
                scheme_data[iin]['credit'] += float(c_val)
                scheme_data[iin]['det_k'].append(str(row['Детали']))
                scheme_data[iin]['count_k'] += 1
            
            if is_out:
                scheme_data[iin]['debit'] += abs(float(d_val)) 
                scheme_data[iin]['det_d'].append(str(row['Детали']))
                scheme_data[iin]['count_d'] += 1

        print(f"   (Анализ схем: собрано {len(scheme_data)} уникальных ИИН)")

        # Преобразование в список для DataFrame
        final_rows = []
        
        for iin, data in scheme_data.items():
            # Запрос пользователя: Пропускать если Кредит <= 0 ИЛИ Дебет == 0
            # Нам нужны оба (Доход и Расход), чтобы обнаружить "схему".
            if data['credit'] <= 0 or data['debit'] == 0:
                continue
               
            diff = data['credit'] - data['debit']
            date_display = max(data['dates']) if data['dates'] else None
            
            # Полные детали объединены - ВСЕ операции, включая дубликаты
            det_k_str = " || ".join(data['det_k'])
            det_d_str = " || ".join(data['det_d'])

            final_rows.append({
                'Дата': date_display,
                'ИИН': iin,
                'ФИО': data['fio'],
                'Кредит': data['credit'],
                'Кол-во К': data['count_k'],
                'Детали К': det_k_str,
                'Дебет': data['debit'], 
                'Кол-во Д': data['count_d'],
                'Детали Д': det_d_str,
                'Разница': diff,
                'Кол-во всего': data['count'],
                'Банк': " || ".join(sorted(data['banks']))
            })
            
        df_scheme = pd.DataFrame(final_rows)
        
        if not df_scheme.empty:
            df_scheme = df_scheme.sort_values(by='Дата', ascending=False)
            df_scheme.insert(0, '№', range(1, len(df_scheme) + 1))
            
            cols = ['№', 'Дата', 'ИИН', 'ФИО', 'Кредит', 'Кол-во К', 'Детали К', 'Дебет', 'Кол-во Д', 'Детали Д', 'Разница', 'Кол-во всего', 'Банк']
            df_scheme = df_scheme[cols]
        else:
            df_scheme = pd.DataFrame(columns=['№', 'Дата', 'ИИН', 'ФИО', 'Кредит', 'Кол-во К', 'Детали К', 'Дебет', 'Кол-во Д', 'Детали Д', 'Разница', 'Кол-во всего', 'Банк'])

        df_scheme.to_excel(writer, sheet_name='Повторы ИИН', index=False)
        ws_sch = writer.sheets['Повторы ИИН']
        
        last_row_sch = 1 + len(df_scheme)
        apply_style_and_filter(ws_sch, 1, last_row_sch)
        
        # ['№', 'Дата', 'ИИН', 'ФИО', 'Кредит', 'Кол-во К', 'Детали К', 'Дебет', 'Кол-во Д', 'Детали Д', 'Разница', 'Кол-во всего', 'Банк']
        #   A     B      C      D       E          F          G          H          I          J          K             L             M
        #   1     2      3      4       5          6          7          8          9         10         11            12            13
        
        ws_sch.column_dimensions['A'].width = 5   # №
        ws_sch.column_dimensions['B'].width = 12  # Дата
        ws_sch.column_dimensions['C'].width = 15  # ИИН
        ws_sch.column_dimensions['D'].width = 35  # ФИО
        ws_sch.column_dimensions['E'].width = 20  # Кредит
        ws_sch.column_dimensions['F'].width = 10  # Кол-во К
        ws_sch.column_dimensions['G'].width = 60  # Детали К
        ws_sch.column_dimensions['H'].width = 20  # Дебет
        ws_sch.column_dimensions['I'].width = 10  # Кол-во Д
        ws_sch.column_dimensions['J'].width = 60  # Детали Д
        ws_sch.column_dimensions['K'].width = 15  # Разница
        ws_sch.column_dimensions['L'].width = 10  # Кол-во Всего
        ws_sch.column_dimensions['M'].width = 25  # Банк

        # Форматирование и переносы
        for r_idx in range(2, last_row_sch + 1):
             # Выравнивание деталей влево и перенос (G и J)
             ws_sch.cell(r_idx, 7).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
             ws_sch.cell(r_idx, 10).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
             
             # Формат чисел: Кредит(E), Дебет(H), Разница(K)
             ws_sch.cell(r_idx, 5).number_format = '#,##0.00'
             ws_sch.cell(r_idx, 8).number_format = '#,##0.00'
             ws_sch.cell(r_idx, 11).number_format = '#,##0.00'

        add_total_row(ws_sch, last_row_sch + 1, 
                      sum_credit=df_scheme['Кредит'].sum(),
                      sum_debit=df_scheme['Дебет'].sum(),
                      credit_col=5, debit_col=8)
        
        # Добавляем итоги для Разницы и Количества вручную
        row_tot = last_row_sch + 1
        
        # Разница (Кол 11 / K)
        sum_diff = df_scheme['Разница'].sum()
        c_diff = ws_sch.cell(row=row_tot, column=11)
        c_diff.value = sum_diff
        c_diff.font = Font(bold=True)
        c_diff.number_format = '#,##0.00'
        c_diff.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

        # Итоговое количество (Кол 12 / L)
        sum_cnt = df_scheme['Кол-во всего'].sum()
        c_cnt = ws_sch.cell(row=row_tot, column=12)
        c_cnt.value = sum_cnt
        c_cnt.font = Font(bold=True)
        c_cnt.alignment = Alignment(horizontal='center')
        c_cnt.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))



    print(f"ГОТОВО: {output_filename}")

def main():
    clear_screen()
    script_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(script_dir)
    print("КОМБАЙН: ОБЪЕДИНЕНИЕ ВЫПИСОК (С ОПРЕДЕЛЕНИЕМ БАНКА)\n")
    
    files = [f for f in os.listdir('.') if f.lower().endswith(('.csv', '.html', '.htm', '.xls', '.xlsx')) 
             and not f.startswith(OUTPUT_PREFIX) and not f.startswith('~$') and not f.endswith('.py')]
    
    if not files:
        print("Файлы не найдены.")
        return

    all_dfs = []
    for f in files:
        df, _ = load_and_normalize(f)
        if df is not None and not df.empty:
            all_dfs.append(df)
    
    if all_dfs:
        full_df = pd.concat(all_dfs, ignore_index=True)
        # Re-number
        if '№' in full_df.columns:
            full_df = full_df.drop(columns=['№'])
        full_df.insert(0, '№', range(1, len(full_df) + 1))
        
        print(f"\nВсего строк после объединения: {len(full_df)}")
        save_ideal(full_df, [], "ОБЩАЯ_ВЫПИСКА_ALL.xlsx")
    else:
        print("Не удалось прочитать ни одного файла.")

    input("\nНажми Enter...")

if __name__ == "__main__":
    main()

