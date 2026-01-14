import tkinter as tk
from tkinter import ttk, messagebox
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Alignment
import os
import shutil
from datetime import datetime
import re


class ExcelService:
    def __init__(self, app):
        self.app = app

    def column_to_index(self, column_letter):
        """Конвертация буквы колонки в индекс"""
        column_letter = column_letter.upper()
        result = 0
        for char in column_letter:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result

    def format_multiline_text(self, text):
        """
        Упрощенное форматирование многострочного текста
        Преобразует "0 - открыто 1 - закрыто" в:
        0 - открыто
        1 - закрыто
        """
        if not text or not isinstance(text, str):
            return text

        # Убираем лишние пробелы
        text = ' '.join(text.split())

        # Паттерн для поиска записей типа "цифра - текст"
        pattern = r'(\d+\s*-\s*[^\d]+)'

        # Находим все совпадения
        matches = re.findall(pattern, text)

        if matches:
            # Очищаем каждую запись от лишних пробелов и объединяем через перенос строки
            formatted_lines = []
            for match in matches:
                # Убираем лишние пробелы вокруг тире
                line = re.sub(r'\s*-\s*', ' - ', match.strip())
                formatted_lines.append(line)

            # Объединяем все строки через перенос строки
            return '\n'.join(formatted_lines)

        # Если не нашли паттерн, пытаемся разбить по другим разделителям
        if re.search(r'\d+\s*-', text):
            # Пытаемся вставить переносы строк перед каждой цифрой (кроме первой)
            result = re.sub(r'(?<!\n)(?=\d+\s*-)', '\n', text)
            result = result.lstrip('\n')
            result = re.sub(r'\n+', '\n', result)
            return result

        return text

    def auto_detect_block(self, block_type):
        """Автоматическое определение начальной строки блока"""
        if block_type == 'input':
            search_texts = ['Объекты "Дискретный вход"', 'Дискретный вход']
            setting_var = self.app.advanced_tab.tm_start_row
            block_name = 'Дискретный вход'
        elif block_type == 'output':
            search_texts = ['Объекты "Дискретный выход"', 'Дискретный выход']
            setting_var = self.app.advanced_tab.tm_output_start_row
            block_name = 'Дискретный выход'
        elif block_type == 'analog_input':  # Новый блок
            search_texts = ['Объекты "Аналоговый вход"', 'Аналоговый вход']
            setting_var = self.app.advanced_tab.tm_analog_start_row
            block_name = 'Аналоговый вход'
        else:
            return

        if not self.app.tm_file.get():
            messagebox.showwarning("Предупреждение", "Сначала выберите файл ТМ")
            return

        try:
            wb = load_workbook(self.app.tm_file.get(), data_only=True)

            # Определение листа
            sheet_name = self.app.main_tab.tm_sheet_entry.get()
            ws = wb[sheet_name] if sheet_name else wb.active

            found_row = None

            # Поиск по всем ячейкам (первые 200 строк для скорости)
            for row in ws.iter_rows(min_row=1, max_row=200):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell_value = str(cell.value).strip()

                        # Проверяем каждый текст для поиска
                        for search_text in search_texts:
                            if search_text in cell_value:
                                found_row = cell.row
                                break

                        if found_row:
                            break
                if found_row:
                    break

            if found_row:
                # Ищем начало данных (пропускаем возможные пустые строки)
                data_start_row = found_row + 1

                # Определяем колонку с именами в зависимости от блока
                if block_type == 'input':
                    name_col = self.column_to_index(self.app.advanced_tab.tm_name_col.get())
                else:
                    name_col = self.column_to_index(self.app.advanced_tab.tm_output_name_col.get())

                # Пропускаем пустые строки до первой строки с данными
                for i in range(data_start_row, data_start_row + 10):
                    cell_value = ws.cell(row=i, column=name_col).value
                    if cell_value and str(cell_value).strip():
                        data_start_row = i
                        break

                # Устанавливаем начальную строку
                setting_var.delete(0, 'end')
                setting_var.insert(0, str(data_start_row))

                self.log_message(f"Найден заголовок блока '{block_name}' в строке: {found_row}")
                self.log_message(f"Установлена начальная строка данных: {data_start_row}")

                messagebox.showinfo("Автоопределение",
                                    f"Найден блок: '{block_name}'\n"
                                    f"Строка заголовка: {found_row}\n"
                                    f"Начальная строка данных: {data_start_row}")
            else:
                messagebox.showinfo("Автоопределение",
                                    f"Блок '{block_name}' не найден.\n"
                                    f"Проверьте правильность файла или установите строку вручную.")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось определить начальную строку: {str(e)}")

    def silent_auto_detect(self, block_type):
        """Тихая автоопределение блока (без всплывающих окон)"""
        if block_type == 'input':
            search_texts = ['Объекты "Дискретный вход"', 'Дискретный вход']
            setting_var = self.app.advanced_tab.tm_start_row
        elif block_type == 'output':
            search_texts = ['Объекты "Дискретный выход"', 'Дискретный выход']
            setting_var = self.app.advanced_tab.tm_output_start_row
        elif block_type == 'analog_input':  # Новый блок
            search_texts = ['Объекты "Аналоговый вход"', 'Аналоговый вход']
            setting_var = self.app.advanced_tab.tm_analog_start_row
        else:
            return

        if not self.app.tm_file.get():
            return

        try:
            wb = load_workbook(self.app.tm_file.get(), data_only=True)
            sheet_name = self.app.main_tab.tm_sheet_entry.get()
            ws = wb[sheet_name] if sheet_name else wb.active

            found_row = None

            for row in ws.iter_rows(min_row=1, max_row=200):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell_value = str(cell.value).strip()
                        for search_text in search_texts:
                            if search_text in cell_value:
                                found_row = cell.row
                                break
                        if found_row:
                            break
                if found_row:
                    break

            if found_row:
                # Находим первую строку с данными
                data_start_row = found_row + 1
                if block_type == 'input':
                    name_col = self.column_to_index(self.app.advanced_tab.tm_name_col.get())
                else:
                    name_col = self.column_to_index(self.app.advanced_tab.tm_output_name_col.get())

                for i in range(data_start_row, data_start_row + 10):
                    cell_value = ws.cell(row=i, column=name_col).value
                    if cell_value and str(cell_value).strip():
                        data_start_row = i
                        break

                setting_var.delete(0, 'end')
                setting_var.insert(0, str(data_start_row))

        except Exception:
            pass  # Тихий сбой

    def find_block_start_row(self, ws, search_text, max_rows=200):
        """Поиск строки с указанным текстом"""
        for row in ws.iter_rows(min_row=1, max_row=max_rows):
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    if search_text in str(cell.value):
                        return cell.row
        return None

    def read_block_data(self, ws, start_row, name_col, value_col, address_col):
        """
        Чтение данных из блока
        Возвращает список словарей с данными
        """
        data = []
        current_row = start_row

        while True:
            name = ws.cell(row=current_row, column=name_col).value

            # Критерий остановки: пустое имя или достигли конца таблицы
            if name is None or (isinstance(name, str) and name.strip() == ""):
                break

            value = ws.cell(row=current_row, column=value_col).value
            address = ws.cell(row=current_row, column=address_col).value

            data.append({
                'row': current_row,
                'name': str(name).strip(),
                'value': value,
                'address': address,
                'formatted_value': self.format_multiline_text(str(value) if value else ""),
                'formatted_address': self.format_multiline_text(str(address) if address else "")
            })

            current_row += 1

        return data

    def determine_position_type(self, value_str):
        """Определение типа позиционности по значению"""
        if not value_str:
            return "однопозиционный"

        # Ищем цифру 2 в любом месте значения
        if '2' in str(value_str):
            return "двухпозиционный"
        return "однопозиционный"

    def match_inputs_outputs(self, inputs, outputs):
        """
        Сопоставление входов и выходов по именам
        Возвращает словарь с результатами сопоставления
        """
        # Создаем словари для быстрого поиска
        input_dict = {item['name']: item for item in inputs}
        output_dict = {item['name']: item for item in outputs}

        # Находим пересечения и различия
        all_names = set(input_dict.keys()) | set(output_dict.keys())

        matches = []  # Совпадающие пары
        input_only = []  # Только входы
        output_only = []  # Только выходы

        for name in all_names:
            input_item = input_dict.get(name)
            output_item = output_dict.get(name)

            if input_item and output_item:
                matches.append({
                    'input': input_item,
                    'output': output_item
                })
            elif input_item:
                input_only.append(input_item)
            elif output_item:
                output_only.append(output_item)

        return {
            'matches': matches,
            'input_only': input_only,
            'output_only': output_only
        }

    def preview_data(self):
        """Предпросмотр данных с окном и скроллбаром"""
        if not self.app.tm_file.get():
            messagebox.showwarning("Предупреждение", "Сначала выберите файл ТМ")
            return

        try:
            # Загрузка файла
            wb = load_workbook(self.app.tm_file.get(), data_only=True)

            # Определение листа
            sheet_name = self.app.main_tab.tm_sheet_entry.get()
            ws = wb[sheet_name] if sheet_name else wb.active

            # Получаем настройки
            input_settings = self.app.advanced_tab.get_input_settings()

            # Получение начальной строки
            start_row = input_settings['start_row']

            # Собираем данные для предпросмотра
            preview_lines = []

            # Добавляем заголовок
            preview_lines.append("ПРЕДПРОСМОТР ДАННЫХ ТМ (Дискретный вход)")
            preview_lines.append("=" * 50)

            # Покажем строку заголовка (если она есть)
            header_row = start_row - 1
            if header_row > 0:
                for col in range(1, 10):
                    cell_value = ws.cell(row=header_row, column=col).value
                    if cell_value and isinstance(cell_value, str):
                        if 'Дискретный вход' in cell_value:
                            preview_lines.append(f"Заголовок (строка {header_row}): {cell_value}")
                            preview_lines.append("")
                            break

            # Покажем первые 20 строк данных
            tm_name_col = self.column_to_index(input_settings['name_col'])
            tm_value_col = self.column_to_index(input_settings['value_col'])
            tm_address_col = self.column_to_index(input_settings['address_col'])

            for i in range(start_row, start_row + 20):
                name = ws.cell(row=i, column=tm_name_col).value
                if name is None:
                    break

                value = ws.cell(row=i, column=tm_value_col).value
                address = ws.cell(row=i, column=tm_address_col).value

                # Форматируем значение для предпросмотра
                formatted_value = self.format_multiline_text(str(value) if value else "")

                preview_lines.append(f"Строка {i}:")
                preview_lines.append(f"  Имя: {name}")
                preview_lines.append(f"  Значение: {formatted_value}")
                preview_lines.append(f"  Адрес: {address}")
                preview_lines.append("-" * 40)

            # Создаем окно предпросмотра с скроллбаром
            preview_window = tk.Toplevel(self.app.root)
            preview_window.title("Предпросмотр данных ТМ")
            preview_window.geometry("800x600")

            # Создаем фрейм для текста и скроллбара
            frame = ttk.Frame(preview_window)
            frame.pack(fill='both', expand=True, padx=10, pady=10)

            # Создаем текстовое поле с скроллбаром
            text_widget = tk.Text(frame, wrap='word', font=('Consolas', 10))
            scrollbar = ttk.Scrollbar(frame, orient='vertical', command=text_widget.yview)
            text_widget.configure(yscrollcommand=scrollbar.set)

            # Размещаем виджеты
            text_widget.pack(side='left', fill='both', expand=True)
            scrollbar.pack(side='right', fill='y')

            # Вставляем текст
            preview_text = "\n".join(preview_lines)
            text_widget.insert('1.0', preview_text)
            text_widget.config(state='disabled')  # Делаем только для чтения

            # Кнопка закрытия
            ttk.Button(preview_window, text="Закрыть",
                       command=preview_window.destroy).pack(pady=10)

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать данные: {str(e)}")

    def log_message(self, message):
        """Добавление сообщения в лог"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.app.advanced_tab.log_area.insert('end', f"[{timestamp}] {message}\n")
        self.app.advanced_tab.log_area.see('end')
        self.app.update_status(message)

    def process_analog_inputs(self, tm_ws, sk_wb):
        """Обработка аналоговых входов - простой перенос данных"""
        try:
            # Получаем настройки
            analog_settings = self.app.advanced_tab.get_analog_settings()

            # Определяем колонки
            name_col = self.column_to_index(analog_settings['name_col'])
            address_col = self.column_to_index(analog_settings['address_col'])

            # Читаем данные аналоговых входов
            current_row = analog_settings['start_row']
            analog_data = []

            while True:
                name = tm_ws.cell(row=current_row, column=name_col).value

                # Критерий остановки: пустое имя
                if name is None or (isinstance(name, str) and name.strip() == ""):
                    break

                address = tm_ws.cell(row=current_row, column=address_col).value

                analog_data.append({
                    'row': current_row,
                    'name': str(name).strip() if name else "",
                    'address': address
                })

                current_row += 1

            if not analog_data:
                self.log_message("Данные аналоговых входов не найдены")
                return

            self.log_message(f"Найдено записей аналогового входа: {len(analog_data)}")

            # Пытаемся получить лист "ТИ IEC104"
            try:
                sk_ws = sk_wb["ТИ IEC104"]
            except KeyError:
                # Если листа нет, создаем его
                self.log_message("Лист 'ТИ IEC104' не найден, создаем...")
                sk_ws = sk_wb.create_sheet("ТИ IEC104")

            # Записываем данные на лист
            sk_start_row = 3  # Постоянная начальная строка

            for i, item in enumerate(analog_data):
                sk_row = sk_start_row + i

                # Колонка A: адрес
                sk_ws.cell(row=sk_row, column=1).value = item['address']
                sk_ws.cell(row=sk_row, column=1).alignment = Alignment(
                    vertical='center',
                    horizontal='center'
                )

                # Колонка B: наименование
                sk_ws.cell(row=sk_row, column=2).value = item['name']
                sk_ws.cell(row=sk_row, column=2).alignment = Alignment(
                    vertical='center',
                    horizontal='center'
                )

            self.log_message(f"Записано аналоговых входов на лист 'ТИ IEC104': {len(analog_data)}")

        except Exception as e:
            self.log_message(f"Ошибка при обработке аналоговых входов: {str(e)}")

    def execute_transfer(self):
        """Выполнение переноса данных"""
        # Проверка и выбор места сохранения файла СК
        if not self.app.file_service.ensure_sk_file_selected():
            self.app.advanced_tab.log_message("Операция отменена: не выбрано место сохранения файла СК")
            return

        # Проверка файлов
        if not self.app.file_service.validate_files():
            return

        # Получаем настройки опций
        options = self.app.advanced_tab.get_options()

        # Отключение кнопки и запуск прогресса
        self.app.main_tab.set_button_state('disabled')
        self.app.main_tab.start_progress()
        self.app.advanced_tab.clear_log()

        try:
            self.log_message("=" * 50)
            self.log_message("НАЧАЛО ПЕРЕНОСА ДАННЫХ")
            self.log_message("=" * 50)

            # Загрузка файла ТМ
            self.log_message("Загрузка файла ТМ...")
            tm_wb = load_workbook(self.app.tm_file.get(), data_only=True)

            # Создание файла СК из шаблона
            self.log_message("Создание файла СК из шаблона...")
            template_path = self.app.file_service.get_template_path()
            sk_wb = load_workbook(template_path)

            # Определение листа ТМ
            sheet_name = self.app.main_tab.tm_sheet_label.cget("text")
            tm_ws = tm_wb[sheet_name] if sheet_name and sheet_name != "Не выбран" else tm_wb.active

            # Получаем все настройки
            input_settings = self.app.advanced_tab.get_input_settings()

            # === ЭТАП 1: Обработка дискретных входов ===
            self.log_message("\n" + "=" * 30)
            self.log_message("ЭТАП 1: Обработка дискретных входов")
            self.log_message("=" * 30)

            # Определяем, на какой лист СК записывать дискретные данные
            main_sk_sheet_name = "Данные"
            if main_sk_sheet_name in sk_wb.sheetnames:
                sk_ws = sk_wb[main_sk_sheet_name]
                self.log_message(f"Используем лист для дискретных данных: {main_sk_sheet_name}")
            else:
                # Берем первый лист
                sk_ws = sk_wb.active
                self.log_message(f"Лист 'Данные' не найден, используем активный лист: {sk_ws.title}")

            # Проверяем наличие блока "Дискретный вход" в ТМ
            input_start_row = input_settings['start_row']
            input_header_found = False

            # Ищем заголовок "Дискретный вход" в строке перед начальными данными
            if input_start_row > 1:
                for col in range(1, 10):  # Проверяем первые 10 колонок
                    cell_value = tm_ws.cell(row=input_start_row - 1, column=col).value
                    if cell_value and isinstance(cell_value, str) and 'Дискретный вход' in cell_value:
                        input_header_found = True
                        break

            if not input_header_found:
                self.log_message("ПРЕДУПРЕЖДЕНИЕ: Заголовок блока 'Дискретный вход' не найден!")
                self.log_message("Проверьте начальную строку в настройках.")

            # Чтение данных входа
            tm_name_col = self.column_to_index(input_settings['name_col'])
            tm_value_col = self.column_to_index(input_settings['value_col'])
            tm_address_col = self.column_to_index(input_settings['address_col'])

            inputs_data = self.read_block_data(
                tm_ws,
                input_settings['start_row'],
                tm_name_col,
                tm_value_col,
                tm_address_col
            )

            self.log_message(f"Найдено записей входа: {len(inputs_data)}")

            if len(inputs_data) == 0:
                self.log_message("ВНИМАНИЕ: Данные дискретных входов не найдены!")
            else:
                # Фиксированные настройки колонок СК
                sk_address_col = self.column_to_index('A')  # Адрес
                sk_name_col = self.column_to_index('C')  # Имя
                sk_value_col = self.column_to_index('D')  # Значение
                sk_du_col = self.column_to_index('L')  # Признак ДУ (бывшее "совпадение")

                # Начальная строка в СК
                sk_start_row = 3

                # Перенос данных входа в СК
                sk_row = sk_start_row
                for input_item in inputs_data:
                    try:
                        # Запись основных данных входа
                        sk_ws.cell(row=sk_row, column=sk_address_col).value = input_item['address']
                        sk_ws.cell(row=sk_row, column=sk_name_col).value = input_item['name']

                        # Записываем отформатированное значение
                        value_cell = sk_ws.cell(row=sk_row, column=sk_value_col)
                        value_cell.value = input_item['formatted_value']
                        value_cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')

                        # Устанавливаем выравнивание для других ячеек
                        sk_ws.cell(row=sk_row, column=sk_address_col).alignment = Alignment(vertical='center',
                                                                                            horizontal='center')
                        sk_ws.cell(row=sk_row, column=sk_name_col).alignment = Alignment(vertical='center',
                                                                                         horizontal='center')

                        # Настраиваем высоту строки для лучшего отображения
                        if input_item['formatted_value'] and '\n' in input_item['formatted_value']:
                            line_count = input_item['formatted_value'].count('\n') + 1
                            sk_ws.row_dimensions[sk_row].height = min(100, line_count * 20)

                        # Устанавливаем признак ДУ по умолчанию "нет"
                        sk_ws.cell(row=sk_row, column=sk_du_col).value = "нет"
                        sk_ws.cell(row=sk_row, column=sk_du_col).alignment = Alignment(vertical='center',
                                                                                       horizontal='center')

                        sk_row += 1

                    except Exception as e:
                        if options['skip_errors']:
                            self.log_message(f"Ошибка в строке {input_item['row']}: {str(e)} - строка пропущена")
                        else:
                            raise

                self.log_message(f"Перенесено записей входа: {len(inputs_data)}")

                # === ЭТАП 2: Обработка дискретных выходов (если включено) ===
                if options['process_outputs']:
                    self.log_message("\n" + "=" * 30)
                    self.log_message("ЭТАП 2: Обработка дискретных выходов")
                    self.log_message("=" * 30)

                    # Получаем настройки выхода
                    output_settings = self.app.advanced_tab.get_output_settings()

                    # Проверяем наличие блока "Дискретный выход" в ТМ
                    output_start_row = output_settings['start_row']
                    output_header_found = False

                    if output_start_row > 1:
                        for col in range(1, 10):
                            cell_value = tm_ws.cell(row=output_start_row - 1, column=col).value
                            if cell_value and isinstance(cell_value, str) and 'Дискретный выход' in cell_value:
                                output_header_found = True
                                break

                    if not output_header_found:
                        self.log_message("Заголовок блока 'Дискретный выход' не найден. Этап пропущен.")
                        outputs_data = []
                    else:
                        # Чтение данных выхода
                        tm_output_name_col = self.column_to_index(output_settings['name_col'])
                        tm_output_value_col = self.column_to_index(output_settings['value_col'])
                        tm_output_address_col = self.column_to_index(output_settings['address_col'])

                        outputs_data = self.read_block_data(
                            tm_ws,
                            output_settings['start_row'],
                            tm_output_name_col,
                            tm_output_value_col,
                            tm_output_address_col
                        )

                        self.log_message(f"Найдено записей выхода: {len(outputs_data)}")

                        if len(outputs_data) == 0:
                            self.log_message("ВНИМАНИЕ: Данные дискретного выхода не найдены!")

                    # Обработка выходов только если они есть
                    if outputs_data and len(outputs_data) > 0:
                        # Колонки СК для выходов
                        sk_output_name_col = self.column_to_index('M')  # Имя выхода
                        sk_output_address_col = self.column_to_index('O')  # Адрес выхода
                        sk_position_type_col = self.column_to_index('Q')  # Тип позиционности
                        sk_output_value_col = self.column_to_index('R')  # Значение выхода

                        # Сопоставление входов и выходов
                        matching_result = self.match_inputs_outputs(inputs_data, outputs_data)

                        # === ЭТАП 2А: Заполнение совпадающих записей ===
                        self.log_message(f"\nНайдено совпадений: {len(matching_result['matches'])}")

                        # Создаем словарь входов для быстрого поиска по имени в СК
                        input_name_to_sk_row = {}
                        current_sk_row = sk_start_row

                        for i, input_item in enumerate(inputs_data):
                            input_name_to_sk_row[input_item['name']] = current_sk_row + i

                        # Обрабатываем совпадающие записи
                        for match in matching_result['matches']:
                            input_item = match['input']
                            output_item = match['output']

                            sk_row_for_input = input_name_to_sk_row.get(input_item['name'])

                            if sk_row_for_input:
                                try:
                                    # Устанавливаем признак ДУ = "да"
                                    sk_ws.cell(row=sk_row_for_input, column=sk_du_col).value = "да"
                                    sk_ws.cell(row=sk_row_for_input, column=sk_du_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Записываем имя выхода
                                    sk_ws.cell(row=sk_row_for_input, column=sk_output_name_col).value = output_item[
                                        'name']
                                    sk_ws.cell(row=sk_row_for_input, column=sk_output_name_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Записываем адрес выхода (сохранение типа числа)
                                    address_value = output_item['address']

                                    # Пробуем преобразовать в число, если это возможно
                                    try:
                                        # Если это число (целое или с плавающей точкой)
                                        if isinstance(address_value, (int, float)):
                                            # Оставляем как число
                                            pass
                                        elif isinstance(address_value, str):
                                            # Убираем пробелы
                                            clean_value = address_value.strip()
                                            # Если строка содержит только цифры и одну точку
                                            if clean_value.replace('.', '', 1).isdigit():
                                                if '.' in clean_value:
                                                    address_value = float(clean_value)
                                                else:
                                                    address_value = int(clean_value)
                                    except (ValueError, TypeError):
                                        # Если не удалось преобразовать, оставляем как есть
                                        pass

                                    address_cell = sk_ws.cell(row=sk_row_for_input, column=sk_output_address_col)
                                    address_cell.value = address_value

                                    # Форматируем если это строка с многострочным содержимым
                                    if isinstance(address_value, str) and '\n' in address_value:
                                        address_cell.alignment = Alignment(
                                            wrap_text=True,
                                            vertical='center',
                                            horizontal='center'
                                        )
                                    else:
                                        address_cell.alignment = Alignment(
                                            vertical='center',
                                            horizontal='center'
                                        )

                                    # Определяем тип позиционности
                                    position_type = self.determine_position_type(output_item['value'])
                                    sk_ws.cell(row=sk_row_for_input, column=sk_position_type_col).value = position_type
                                    sk_ws.cell(row=sk_row_for_input, column=sk_position_type_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Записываем значение выхода (с форматированием)
                                    value_cell = sk_ws.cell(row=sk_row_for_input, column=sk_output_value_col)
                                    value_cell.value = output_item['formatted_value']
                                    value_cell.alignment = Alignment(
                                        wrap_text=True,
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Обновляем высоту строки если нужно
                                    current_height = sk_ws.row_dimensions[sk_row_for_input].height or 15
                                    lines_in_cell = max(
                                        output_item['formatted_value'].count('\n') + 1 if output_item[
                                            'formatted_value'] else 1,
                                        output_item['formatted_address'].count('\n') + 1 if output_item[
                                            'formatted_address'] else 1
                                    )
                                    new_height = max(current_height, min(100, lines_in_cell * 20))
                                    sk_ws.row_dimensions[sk_row_for_input].height = new_height

                                except Exception as e:
                                    self.log_message(f"Ошибка при обработке совпадения {input_item['name']}: {str(e)}")

                        # === ЭТАП 2Б: Добавление несопоставленных выходов ===
                        unmatched_outputs = matching_result['output_only']
                        self.log_message(f"\nНесопоставленных выходов: {len(unmatched_outputs)}")

                        if unmatched_outputs:
                            # Начинаем с текущей строки в СК
                            current_sk_row = sk_start_row + len(inputs_data)

                            for output_item in unmatched_outputs:
                                try:
                                    # Записываем данные выхода в соответствующие колонки СК
                                    # Имя выхода в колонку M
                                    sk_ws.cell(row=current_sk_row, column=sk_output_name_col).value = output_item[
                                        'name']
                                    sk_ws.cell(row=current_sk_row, column=sk_output_name_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Адрес выхода в колонку O (сохранение типа числа)
                                    address_value = output_item['address']

                                    # Пробуем преобразовать в число
                                    try:
                                        if isinstance(address_value, (int, float)):
                                            pass
                                        elif isinstance(address_value, str):
                                            clean_value = address_value.strip()
                                            if clean_value.replace('.', '', 1).isdigit():
                                                if '.' in clean_value:
                                                    address_value = float(clean_value)
                                                else:
                                                    address_value = int(clean_value)
                                    except (ValueError, TypeError):
                                        pass

                                    address_cell = sk_ws.cell(row=current_sk_row, column=sk_output_address_col)
                                    address_cell.value = address_value

                                    if isinstance(address_value, str) and '\n' in address_value:
                                        address_cell.alignment = Alignment(
                                            wrap_text=True,
                                            vertical='center',
                                            horizontal='center'
                                        )
                                    else:
                                        address_cell.alignment = Alignment(
                                            vertical='center',
                                            horizontal='center'
                                        )

                                    # Значение выхода в колонку R
                                    value_cell = sk_ws.cell(row=current_sk_row, column=sk_output_value_col)
                                    value_cell.value = output_item['formatted_value']
                                    value_cell.alignment = Alignment(
                                        wrap_text=True,
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Устанавливаем признак ДУ = "да"
                                    sk_ws.cell(row=current_sk_row, column=sk_du_col).value = "да"
                                    sk_ws.cell(row=current_sk_row, column=sk_du_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Определяем тип позиционности
                                    position_type = self.determine_position_type(output_item['value'])
                                    sk_ws.cell(row=current_sk_row, column=sk_position_type_col).value = position_type
                                    sk_ws.cell(row=current_sk_row, column=sk_position_type_col).alignment = Alignment(
                                        vertical='center',
                                        horizontal='center'
                                    )

                                    # Настраиваем высоту строки
                                    lines_in_cell = max(
                                        output_item['formatted_value'].count('\n') + 1 if output_item[
                                            'formatted_value'] else 1,
                                        output_item['formatted_address'].count('\n') + 1 if output_item[
                                            'formatted_address'] else 1
                                    )
                                    sk_ws.row_dimensions[current_sk_row].height = min(100, lines_in_cell * 20)

                                    self.log_message(f"Добавлен несопоставленный выход: {output_item['name']}")
                                    current_sk_row += 1

                                except Exception as e:
                                    self.log_message(f"Ошибка при добавлении выхода {output_item['name']}: {str(e)}")

            # === ЭТАП 3: Обработка аналоговых входов ===
            self.log_message("\n" + "=" * 30)
            self.log_message("ЭТАП 3: Обработка аналоговых входов")
            self.log_message("=" * 30)

            # Получаем настройки аналоговых входов
            analog_settings = self.app.advanced_tab.get_analog_settings()

            # Проверяем наличие блока "Аналоговый вход" в ТМ
            analog_start_row = analog_settings['start_row']
            analog_header_found = False

            if analog_start_row > 1:
                for col in range(1, 10):
                    cell_value = tm_ws.cell(row=analog_start_row - 1, column=col).value
                    if cell_value and isinstance(cell_value, str) and 'Аналоговый вход' in cell_value:
                        analog_header_found = True
                        break

            if not analog_header_found:
                self.log_message("Заголовок блока 'Аналоговый вход' не найден. Этап пропущен.")
            else:
                # Определяем колонки
                analog_name_col = self.column_to_index(analog_settings['name_col'])
                analog_address_col = self.column_to_index(analog_settings['address_col'])

                # Читаем данные аналоговых входов
                current_row = analog_settings['start_row']
                analog_data = []

                while True:
                    name = tm_ws.cell(row=current_row, column=analog_name_col).value

                    # Критерий остановки: пустое имя
                    if name is None or (isinstance(name, str) and name.strip() == ""):
                        break

                    address = tm_ws.cell(row=current_row, column=analog_address_col).value

                    analog_data.append({
                        'row': current_row,
                        'name': str(name).strip() if name else "",
                        'address': address
                    })

                    current_row += 1

                if not analog_data:
                    self.log_message("Данные аналоговых входов не найдены")
                else:
                    self.log_message(f"Найдено записей аналогового входа: {len(analog_data)}")

                    # Пытаемся получить лист "ТИ IEC104"
                    try:
                        sk_analog_ws = sk_wb["ТИ IEC104"]
                    except KeyError:
                        # Если листа нет, создаем его
                        self.log_message("Лист 'ТИ IEC104' не найден, создаем...")
                        sk_analog_ws = sk_wb.create_sheet("ТИ IEC104")

                    # Записываем данные на лист
                    sk_start_row = 3  # Постоянная начальная строка

                    for i, item in enumerate(analog_data):
                        sk_row = sk_start_row + i

                        # Колонка A: адрес
                        sk_analog_ws.cell(row=sk_row, column=1).value = item['address']
                        sk_analog_ws.cell(row=sk_row, column=1).alignment = Alignment(
                            vertical='center',
                            horizontal='center'
                        )

                        # Колонка B: наименование
                        sk_analog_ws.cell(row=sk_row, column=2).value = item['name']
                        sk_analog_ws.cell(row=sk_row, column=2).alignment = Alignment(
                            vertical='center',
                            horizontal='center'
                        )

                    self.log_message(f"Записано аналоговых входов на лист 'ТИ IEC104': {len(analog_data)}")

            # Сохранение файла
            self.log_message(f"\nСохранение файла СК: {os.path.basename(self.app.sk_file.get())}")
            sk_wb.save(self.app.sk_file.get())

            # Формирование сводки
            self.log_message("=" * 50)
            self.log_message("ПЕРЕНОС ЗАВЕРШЕН УСПЕШНО!")

            if inputs_data:
                self.log_message(f"Дискретных входов: {len(inputs_data)}")

                if options['process_outputs'] and outputs_data and len(outputs_data) > 0:
                    matching_result = self.match_inputs_outputs(inputs_data, outputs_data)
                    self.log_message(f"Дискретных выходов: {len(outputs_data)}")
                    self.log_message(f"Совпадений: {len(matching_result['matches'])}")
                    self.log_message(f"Только входы: {len(matching_result['input_only'])}")
                    self.log_message(f"Только выходы: {len(matching_result['output_only'])}")
                else:
                    self.log_message("Дискретные выходы не обработаны (блок не найден или опция отключена)")

            if analog_header_found and analog_data:
                self.log_message(f"Аналоговых входов: {len(analog_data)}")
            elif not analog_header_found:
                self.log_message("Аналоговые входы: блок не найден (этап пропущен)")

            self.log_message("=" * 50)

            # Показ сводки
            if options['show_summary']:
                summary_text = f"Перенос данных выполнен успешно!"

                if inputs_data:
                    summary_text += f"\n\nДискретных входов: {len(inputs_data)}"

                    if options['process_outputs'] and outputs_data and len(outputs_data) > 0:
                        matching_result = self.match_inputs_outputs(inputs_data, outputs_data)
                        summary_text += f"\nДискретных выходов: {len(outputs_data)}"
                        summary_text += f"\nПризнак ДУ = 'да': {len(matching_result['matches'])}"
                        summary_text += f"\nПризнак ДУ = 'нет': {len(matching_result['input_only'])}"
                        summary_text += f"\nДобавлено выходов без входа: {len(matching_result['output_only'])}"
                    else:
                        summary_text += f"\nПризнак ДУ для всех записей: 'нет'"

                if analog_header_found and analog_data:
                    summary_text += f"\nАналоговых входов: {len(analog_data)}"

                summary_text += f"\n\nФайл сохранен: {os.path.basename(self.app.sk_file.get())}"

                messagebox.showinfo("Перенос завершен", summary_text)

        except Exception as e:
            self.log_message(f"\nКРИТИЧЕСКАЯ ОШИБКА: {str(e)}")
            messagebox.showerror("Ошибка", f"Произошла критическая ошибка:\n{str(e)}")

        finally:
            # Включение кнопки и остановка прогресса
            self.app.main_tab.set_button_state('normal')
            self.app.main_tab.stop_progress()
            self.app.update_status("Готово")