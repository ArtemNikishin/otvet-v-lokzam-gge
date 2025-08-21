# --- Версия скрипта: 4.3 ---
import pandas as pd
import shutil
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
from thefuzz import process, fuzz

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

def process_remarks_excel_files_v4_3():
    """
    Основная функция для обработки файлов Excel с замечаниями.
    Версия 4.3: Исправлено использование устаревшего метода fillna(method='ffill')
                 в соответствии с DeprecationWarning.
    """
    print("--- Запуск скрипта v4.3 ---")
    
    # --- 1. Настройки ---
    SIMILARITY_THRESHOLD = 90
    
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
        # ИЗМЕНЕНИЕ: Заменяем устаревший метод на новый .ffill()
        df_reestr = pd.read_excel(reestr_file, sheet_name=reestr_sheet_name, header=reestr_header_row, dtype=str).ffill()
        print("Основные данные из файлов Excel успешно прочитаны.")
    except Exception as e:
        print(f"ОШИБКА при чтении данных: {e}")
        return

    # --- 3. Подготовка ---
    df_local.columns = df_local.columns.str.strip()
    df_reestr.columns = df_reestr.columns.str.strip()
    
    local_remark_col = 'Вывод о несоответствии'
    reestr_remark_col = 'Содержание замечаний государственного эксперта'
    local_answer_col = 'Ответ на замечание'

    if local_remark_col not in df_local.columns or reestr_remark_col not in df_reestr.columns:
        print(f"ОШИБКА: Один из ключевых столбцов не найден.")
        return

    # --- 4. Логика обработки с НЕЧЁТКИМ ПОИСКОМ ---
    answers_list = []
    local_status_list = []
    matched_reestr_indices = set()
    script_status_col = 'Статус обработки реестра скриптом'
    df_reestr[script_status_col] = 'замечание не найдено в ГГЭ'
    answer_cols_reestr = [col for col in df_reestr.columns if col.strip().startswith('Ответ на')]

    reestr_choices = df_reestr[reestr_remark_col].dropna().unique().tolist()
    if not reestr_choices:
        print("ОШИБКА: Столбец с замечаниями в реестре пуст.")
        return

    print(f"Начинается обработка {len(df_local)} замечаний (режим нечёткого поиска)...")
    for index, local_row in df_local.iterrows():
        local_remark = str(local_row[local_remark_col]).strip()
        if not local_remark:
            answers_list.append('')
            local_status_list.append('')
            continue
        
        matches = process.extractBests(local_remark, reestr_choices, score_cutoff=SIMILARITY_THRESHOLD, limit=None, scorer=fuzz.partial_ratio)

        if matches:
            matched_texts = {match[0] for match in matches}
            matched_indices = df_reestr.index[df_reestr[reestr_remark_col].isin(matched_texts)].tolist()
            matched_rows = df_reestr.loc[matched_indices]

            matched_reestr_indices.update(matched_indices)
            answers_from_duplicates = []
            for matched_index in matched_rows.index:
                latest_answer = "ответ отсутствует"
                for col in reversed(answer_cols_reestr):
                    answer_value = df_reestr.loc[matched_index, col]
                    if pd.notna(answer_value) and str(answer_value).strip():
                        latest_answer = answer_value
                        break
                
                status_reestr = "замечание найдено в ГГЭ, ответ записан" if latest_answer != "ответ отсутствует" else "замечание найдено в ГГЭ, ответ не найден в реестре"
                df_reestr.loc[matched_index, script_status_col] = status_reestr
                if latest_answer != "ответ отсутствует":
                    answers_from_duplicates.append(latest_answer)
            
            unique_answers = sorted(list(set(answers_from_duplicates)), key=answers_from_duplicates.index)

            if not unique_answers:
                answers_list.append('')
                local_status_list.append("замечание найдено в реестре, ответ не найден")
            else:
                final_answer = "\n".join([f"{i+1}) {ans}" for i, ans in enumerate(unique_answers)]) if len(unique_answers) > 1 else unique_answers[0]
                answers_list.append(final_answer)
                local_status_list.append("замечание найдено в реестре, ответ записан")
        else:
            answers_list.append('')
            local_status_list.append("замечание не найдено в реестре")

    print("Обработка данных завершена. Начинается запись в файлы...")

    # --- 5. ТОЧЕЧНАЯ ЗАПИСЬ В ФАЙЛЫ ---
    try:
        # --- Запись в "Локальные замечания.xlsx" ---
        wb_local = load_workbook(local_file)
        ws_local = wb_local[local_sheet_name]
        
        header_row_values = [c.value for c in ws_local[local_header_row + 1]]
        answer_col_idx = header_row_values.index(local_answer_col) + 1
        alignment_top = Alignment(vertical='top', wrap_text=True)
        for i, answer in enumerate(answers_list):
            cell = ws_local.cell(row=i + local_header_row + 2, column=answer_col_idx)
            cell.value = answer
            cell.alignment = alignment_top
        
        local_status_col_name = "Статус обработки ГГЭ скриптом"
        if local_status_col_name in header_row_values:
            local_status_col_idx = header_row_values.index(local_status_col_name) + 1
        else:
            local_status_col_idx = ws_local.max_column + 1
        
        header_cell_local = ws_local.cell(row=local_header_row + 1, column=local_status_col_idx)
        header_cell_local.value = local_status_col_name
        header_cell_local.font = Font(bold=True)
        header_cell_local.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        local_status_col_letter = get_column_letter(local_status_col_idx)
        ws_local.column_dimensions[local_status_col_letter].width = 14

        alignment_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        fill_found_local = PatternFill(start_color="99FF99", end_color="99FF99", fill_type="solid")
        fill_not_found_local = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
        fill_no_answer_local = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")

        for i, status in enumerate(local_status_list):
            row_idx = i + local_header_row + 2
            cell = ws_local.cell(row=row_idx, column=local_status_col_idx)
            cell.value = status
            cell.alignment = alignment_center
            if ws_local.row_dimensions[row_idx].height:
                 ws_local.row_dimensions[row_idx].height = None
        
        local_formatting_range = f"{local_status_col_letter}{local_header_row + 2}:{local_status_col_letter}{ws_local.max_row}"
        ws_local.conditional_formatting.add(local_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание найдено в реестре, ответ записан" }"'], fill=fill_found_local))
        ws_local.conditional_formatting.add(local_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание не найдено в реестре" }"'], fill=fill_not_found_local))
        ws_local.conditional_formatting.add(local_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание найдено в реестре, ответ не найден" }"'], fill=fill_no_answer_local))
        
        ws_local.auto_filter.ref = ws_local.dimensions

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
        
        header_cell_reestr = ws_reestr.cell(row=reestr_header_row + 1, column=status_col_idx)
        header_cell_reestr.value = script_status_col
        header_cell_reestr.font = Font(bold=True)
        header_cell_reestr.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        reestr_status_col_letter = get_column_letter(status_col_idx)
        ws_reestr.column_dimensions[reestr_status_col_letter].width = 14
        
        fill_found_reestr = PatternFill(start_color="99FF99", end_color="99FF99", fill_type="solid")
        fill_not_found_reestr = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
        fill_no_answer_reestr = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
        
        for i, status in enumerate(df_reestr[script_status_col]):
            row_idx = i + reestr_header_row + 2
            cell = ws_reestr.cell(row=row_idx, column=status_col_idx)
            cell.value = status
            cell.alignment = alignment_center
            if ws_reestr.row_dimensions[row_idx].height:
                 ws_reestr.row_dimensions[row_idx].height = None

        reestr_formatting_range = f"{reestr_status_col_letter}{reestr_header_row + 2}:{reestr_status_col_letter}{ws_reestr.max_row}"
        ws_reestr.conditional_formatting.add(reestr_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание найдено в ГГЭ, ответ записан" }"'], fill=fill_found_reestr))
        ws_reestr.conditional_formatting.add(reestr_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание не найдено в ГГЭ" }"'], fill=fill_not_found_reestr))
        ws_reestr.conditional_formatting.add(reestr_formatting_range, CellIsRule(operator='equal', formula=[f'"{ "замечание найдено в ГГЭ, ответ не найден в реестре" }"'], fill=fill_no_answer_reestr))
        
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
process_remarks_excel_files_v4_3()


