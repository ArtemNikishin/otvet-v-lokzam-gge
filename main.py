# --- Версия скрипта: 2.4 ---
import pandas as pd
import shutil
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

def find_header_row(file_path, sheet_name, max_rows_to_scan=20):
    """Находит индекс первой строки в Excel файле, где все ячейки заполнены."""
    try:
        df_scan = pd.read_excel(file_path, sheet_name=sheet_name, header=None, nrows=max_rows_to_scan)
        for index, row in df_scan.iterrows():
            if row.notna().all():
                print(f"Автоматически определена строка #{index + 1} как заголовок в файле '{os.path.basename(file_path)}'.")
                return index
    except Exception as e:
        print(f"ПРЕДУПРЕЖДЕНИЕ: Не удалось просканировать '{os.path.basename(file_path)}' для поиска заголовка: {e}")
    print("ПРЕДУПРЕЖДЕНИЕ: Не удалось найти строку заголовка. Используется строка #6 по умолчанию.")
    return 5

def process_remarks_excel_files_v2_4():
    """
    Основная функция для обработки файлов Excel с замечаниями.
    Версия 2.4: Исправлена ошибка 'not enough values to unpack' при установке
                 фильтра. Реализован более надежный метод определения диапазона.
    """
    print("--- Запуск скрипта v2.4 ---")
    
    # --- 1. Настройка имен ---
    local_file = 'Локальные замечания.xlsx'
    local_sheet_name = 'Локальные замечания'
    local_header_row = 0
    
    reestr_file = 'Реестр замечаний ГГЭ.xlsx' 
    reestr_sheet_name = 'Реестр замечаний ГГЭ'

    if not os.path.exists(local_file) or not os.path.exists(reestr_file):
        print(f"ОШИБКА: Не удалось найти '{local_file}' или '{reestr_file}'.")
        return

    try:
        shutil.copy(local_file, 'Локальные замечания_backup.xlsx')
        shutil.copy(reestr_file, 'Реестр замечаний ГГЭ_backup.xlsx')
        print("Резервные копии файлов успешно созданы.")
    except Exception as e:
        print(f"ПРЕДУПРЕЖДЕНИЕ: Не удалось создать резервные копии: {e}")
        return

    # --- 2. Чтение данных ---
    reestr_header_row = find_header_row(reestr_file, reestr_sheet_name)
    try:
        df_local = pd.read_excel(local_file, sheet_name=local_sheet_name, header=local_header_row, dtype=str).fillna('')
        df_reestr = pd.read_excel(reestr_file, sheet_name=reestr_sheet_name, header=reestr_header_row, dtype=str).fillna('')
        print("Основные данные из файлов Excel успешно прочитаны.")
    except Exception as e:
        print(f"ОШИБКА при чтении данных: {e}")
        return

    # --- 3. Подготовка и проверка столбцов ---
    df_local.columns = df_local.columns.str.strip()
    df_reestr.columns = df_reestr.columns.str.strip()
    
    local_remark_col = 'Вывод о несоответствии'
    reestr_remark_col = 'Содержание замечаний государственного эксперта'
    local_answer_col = 'Ответ на замечание'

    if local_remark_col not in df_local.columns or reestr_remark_col not in df_reestr.columns:
        print(f"ОШИБКА: Один из ключевых столбцов не найден.")
        return

    # --- 4. Логика обработки ---
    answers_list = []
    matched_reestr_indices = set()
    script_status_col = 'Статус обработки скриптом'
    df_reestr[script_status_col] = 'не найдено в ГГЭ'
    answer_cols_reestr = [col for col in df_reestr.columns if col.strip().startswith('Ответ на')]

    print(f"Начинается обработка {len(df_local)} замечаний...")
    for index, local_row in df_local.iterrows():
        local_remark = str(local_row[local_remark_col]).strip()
        if not local_remark:
            answers_list.append('')
            continue
        mask = df_reestr[reestr_remark_col].str.contains(local_remark, na=False, case=False, regex=False)
        matched_rows = df_reestr[mask]
        if not matched_rows.empty:
            matched_reestr_indices.update(matched_rows.index)
            answers_from_duplicates = []
            for matched_index in matched_rows.index:
                latest_answer = "ответ отсутствует"
                for col in reversed(answer_cols_reestr):
                    answer_value = df_reestr.loc[matched_index, col]
                    if pd.notna(answer_value) and str(answer_value).strip():
                        latest_answer = answer_value
                        break
                status = 'ответ отсутствует' if latest_answer == "ответ отсутствует" else 'найдено в ГГЭ'
                df_reestr.loc[matched_index, script_status_col] = status
                if latest_answer != "ответ отсутствует":
                    answers_from_duplicates.append(latest_answer)
            if not answers_from_duplicates:
                final_answer = "ответ отсутствует"
            elif len(answers_from_duplicates) == 1:
                final_answer = answers_from_duplicates[0]
            else:
                final_answer = "\n".join([f"{i+1}) {ans}" for i, ans in enumerate(answers_from_duplicates)])
            answers_list.append(final_answer)
        else:
            answers_list.append("не найдено в ГГЭ")
    print("Обработка данных завершена. Начинается запись в файлы...")

    # --- 5. ТОЧЕЧНАЯ ЗАПИСЬ В ФАЙЛЫ ---
    try:
        # --- Запись в "Локальные замечания.xlsx" ---
        wb_local = load_workbook(local_file)
        ws_local = wb_local[local_sheet_name]
        header_row_values = [c.value for c in ws_local[local_header_row + 1]]
        answer_col_idx = header_row_values.index(local_answer_col) + 1
        for i, answer in enumerate(answers_list):
            ws_local.cell(row=i + local_header_row + 2, column=answer_col_idx).value = answer
        wb_local.save(local_file)
        print(f"Изменения успешно сохранены в исходный файл '{local_file}'")

        # --- Запись в "Реестр замечаний ГГЭ.xlsx" ---
        wb_reestr = load_workbook(reestr_file)
        ws_reestr = wb_reestr[reestr_sheet_name]
        header_cells = ws_reestr[reestr_header_row + 1]
        header_values = [c.value for c in header_cells]
        if script_status_col in header_values:
            status_col_idx = header_values.index(script_status_col) + 1
        else:
            status_col_idx = len(header_values) + 1
        
        header_cell = ws_reestr.cell(row=reestr_header_row + 1, column=status_col_idx)
        header_cell.value = script_status_col
        header_cell.font = Font(bold=True)
        header_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        fill_found = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        fill_not_found = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        fill_no_answer = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
        
        for i, status in enumerate(df_reestr[script_status_col]):
            cell = ws_reestr.cell(row=i + reestr_header_row + 2, column=status_col_idx)
            cell.value = status
            cell.alignment = alignment
        
        col_letter = get_column_letter(status_col_idx)
        formatting_range = f"{col_letter}{reestr_header_row + 2}:{col_letter}{ws_reestr.max_row}"

        ws_reestr.conditional_formatting.add(formatting_range,
            CellIsRule(operator='equal', formula=[f'"{ "найдено в ГГЭ" }"'], fill=fill_found))
        ws_reestr.conditional_formatting.add(formatting_range,
            CellIsRule(operator='equal', formula=[f'"{ "не найдено в ГГЭ" }"'], fill=fill_not_found))
        ws_reestr.conditional_formatting.add(formatting_range,
            CellIsRule(operator='equal', formula=[f'"{ "ответ отсутствует" }"'], fill=fill_no_answer))

        # ИСПРАВЛЕНИЕ: Надежный способ установки диапазона фильтра
        min_col_letter = get_column_letter(ws_reestr.min_column)
        max_col_letter = get_column_letter(ws_reestr.max_column)
        filter_range = f"{min_col_letter}{reestr_header_row + 1}:{max_col_letter}{ws_reestr.max_row}"
        ws_reestr.auto_filter.ref = filter_range
            
        wb_reestr.save(reestr_file)
        print(f"Изменения успешно сохранены в исходный файл '{reestr_file}'")

    except Exception as e:
        print(f"ОШИБКА при сохранении файлов Excel: {e}")
        print("Возможно, один из файлов открыт в другой программе. Закройте его и попробуйте снова.")

    # --- 6. Статистика ---
    total_local_remarks = len(df_local)
    matched_in_reestr_count = len(matched_reestr_indices)
    unmatched_in_reestr_count = len(df_reestr) - matched_in_reestr_count

    print("\n--- Расширенная статистика обработки ---")
    print(f"Всего замечаний в файле '{local_file}': {total_local_remarks}")
    print(f"Найдено соответствующих замечаний в '{reestr_file}': {matched_in_reestr_count}")
    print(f"Осталось необработанных замечаний в '{reestr_file}': {unmatched_in_reestr_count}")
    print("----------------------------------------\n")

# Запуск основной функции
process_remarks_excel_files_v2_4()


