import xlrd
import xlwt
from xlutils.copy import copy
import os
import re

def sum_columns(folder_path, output_file, sheet_name='Форма'):
    # Проверяем существование папки
    if not os.path.exists(folder_path):
        print(f"Ошибка: Папка {folder_path} не найдена.")
        return

    # Получаем список всех .xls файлов в папке, исключая выходной файл
    input_files = [
        os.path.join(folder_path, f) for f in os.listdir(folder_path)
        if f.endswith(('.xls', '.xlsx')) and f != os.path.basename(output_file)
    ]

    if not input_files:
        print(f"Ошибка: В папке {folder_path} не найдено входных .xls или .xlsx файлов.")
        return

    # Инициализируем суммы для ячеек в диапазонах E9:E33, F9:F33, K9:K33, L9:L33, M9:M33, N9:N33, R9:W33
    sum_dict = {}
    # E9:E33
    for row in range(9, 34):
        sum_dict[f'E{row}'] = 0
    # F9:F33, K9:K33, L9:L33, M9:M33, N9:N33
    for col in ['F', 'K', 'L', 'M', 'N']:
        for row in range(9, 34):
            sum_dict[f'{col}{row}'] = 0
    # R9:W33
    for col in range(ord('R'), ord('W') + 1):
        for row in range(9, 34):
            sum_dict[f'{chr(col)}{row}'] = 0

    # Логируем обработанные файлы
    print("Обработка файлов:")
    for file in input_files:
        try:
            wb_in = xlrd.open_workbook(file, formatting_info=True)
            print(f"\nФайл: {file}")
            print(f"Доступные листы: {wb_in.sheet_names()}")
            # Проверяем все листы
            for sheet in wb_in.sheet_names():
                ws_in = wb_in.sheet_by_name(sheet)
                print(f"\nОбработка листа: {sheet}")
                print(f"Размер листа: {ws_in.nrows} строк, {ws_in.ncols} столбцов")
                print(f"Объединенные ячейки: {ws_in.merged_cells}")
                # Выводим первые 50 строк и столбцов A–Z
                print(f"Первые 50 строк и столбцов A–Z:")
                for row in range(min(50, ws_in.nrows)):
                    row_values = []
                    for col in range(min(26, ws_in.ncols)):
                        try:
                            cell_value = ws_in.cell_value(row, col)
                            cell_type = ws_in.cell_type(row, col)
                            row_values.append(f"{chr(col + ord('A'))}{row + 1}: {cell_value} (Тип: {cell_type})")
                        except IndexError:
                            row_values.append(f"{chr(col + ord('A'))}{row + 1}: вне диапазона")
                    print(f"Строка {row + 1}: {', '.join(row_values)}")

                # Суммируем только для листа "Форма"
                if sheet == sheet_name:
                    for cell in sum_dict:
                        col_letter = ''.join(filter(str.isalpha, cell))
                        row_num = int(''.join(filter(str.isdigit, cell)))
                        col_idx = ord(col_letter) - ord('A')
                        row_idx = row_num - 1
                        try:
                            cell_type = ws_in.cell_type(row_idx, col_idx)
                            value = ws_in.cell_value(row_idx, col_idx)
                            print(f"Ячейка {cell}: Значение={value}, Тип ячейки={cell_type}, Python тип={type(value)}")
                            # Проверяем объединенные ячейки
                            for crange in ws_in.merged_cells:
                                rlo, rhi, clo, chi = crange
                                if row_idx >= rlo and row_idx < rhi and col_idx >= clo and col_idx < chi:
                                    value = ws_in.cell_value(rlo, clo)
                                    cell_type = ws_in.cell_type(rlo, clo)
                                    print(f"Ячейка {cell} в объединенной области, значение взято из {chr(clo + ord('A'))}{rlo + 1}: {value}")
                                    break
                            # Обрабатываем значение
                            if cell_type == 2 and isinstance(value, (int, float)) and value is not None:
                                sum_dict[cell] += value
                            elif cell_type == 1 and isinstance(value, str):
                                cleaned_value = value.strip().replace(',', '.')
                                if cleaned_value and re.match(r'^-?\d*\.?\d+$', cleaned_value):
                                    try:
                                        num_value = float(cleaned_value)
                                        sum_dict[cell] += num_value
                                        print(f"Ячейка {cell}: Строка '{value}' преобразована в число {num_value}")
                                    except ValueError:
                                        print(f"Предупреждение: Значение в {file}, ячейка {cell} ('{value}') не числовое, учтено как 0.")
                                else:
                                    print(f"Предупреждение: Значение в {file}, ячейка {cell} ('{value}') не числовое или пустое, учтено как 0.")
                            else:
                                print(f"Предупреждение: Значение в {file}, ячейка {cell} ({value}) не числовое, учтено как 0.")
                            # Логируем соседние ячейки для E, F, K, L, M, N, V, W
                            if col_letter in ['E', 'F', 'K', 'L', 'M', 'N', 'V', 'W']:
                                for extra_row in range(7, 36):
                                    try:
                                        extra_value = ws_in.cell_value(extra_row - 1, col_idx)
                                        extra_type = ws_in.cell_type(extra_row - 1, col_idx)
                                        print(f"Соседняя ячейка {col_letter}{extra_row}: Значение={extra_value}, Тип ячейки={extra_type}")
                                    except IndexError:
                                        print(f"Соседняя ячейка {col_letter}{extra_row} вне диапазона, пропущена.")
                                for extra_col in ['D', 'G', 'J', 'O', 'U', 'X', 'Y']:
                                    extra_col_idx = ord(extra_col) - ord('A')
                                    try:
                                        extra_value = ws_in.cell_value(row_idx, extra_col_idx)
                                        extra_type = ws_in.cell_type(row_idx, extra_col_idx)
                                        print(f"Соседняя ячейка {extra_col}{row_num}: Значение={extra_value}, Тип ячейки={extra_type}")
                                    except IndexError:
                                        print(f"Соседняя ячейка {extra_col}{row_num} вне диапазона, пропущена.")
                        except IndexError:
                            print(f"Ошибка: Ячейка {cell} вне диапазона в файле {file}, лист {sheet}, пропущена.")
        except Exception as e:
            print(f"Ошибка при обработке файла {file}: {e}")

    # Выводим итоговые суммы
    print("\nИтоговые суммы:")
    for cell in sorted(sum_dict.keys()):
        print(f"Ячейка {cell}: {sum_dict[cell]}")

    # Сохраняем результат
    output_path = os.path.join(folder_path, os.path.basename(output_file))
    if os.path.exists(output_path):
        print(f"Предупреждение: Файл {output_path} уже существует, будет перезаписан.")

    try:
        template_path = os.path.join(folder_path, "!СВОД Таблица 1_3.xls")
        if os.path.exists(template_path):
            wb_orig = xlrd.open_workbook(template_path, formatting_info=True)
            wb_out = copy(wb_orig)
            sheet_names = wb_orig.sheet_names()
            if sheet_name in sheet_names:
                ws_out = wb_out.get_sheet(sheet_names.index(sheet_name))
            else:
                ws_out = wb_out.add_sheet(sheet_name)
                print(f"Предупреждение: Лист '{sheet_name}' не найден в шаблоне, создан новый лист.")
        else:
            wb_out = xlwt.Workbook()
            ws_out = wb_out.add_sheet(sheet_name)
            print(f"Предупреждение: Шаблон {template_path} не найден, создается новый файл с листом '{sheet_name}'.")

        for cell, total in sum_dict.items():
            col_letter = ''.join(filter(str.isalpha, cell))
            row_num = int(''.join(filter(str.isdigit, cell)))
            col_idx = ord(col_letter) - ord('A')
            row_idx = row_num - 1
            ws_out.write(row_idx, col_idx, total)

        wb_out.save(output_path)
        print(f"Результаты успешно сохранены в {output_path}")
    except Exception as e:
        print(f"Ошибка при создании или сохранении файла {output_path}: {e}")

if __name__ == "__main__":
    folder_path = r"C:\Users\Msi\OneDrive\Рабочий стол\project_table\!!Почтовые расходы"
    output_file = "СВОД_Результат.xls"
    sheet_name = "Форма"
    sum_columns(folder_path, output_file, sheet_name)