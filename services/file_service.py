from tkinter import filedialog, messagebox
import os
from openpyxl import load_workbook


class FileService:
    def __init__(self, app):
        self.app = app

    def browse_tm(self):
        """Выбор файла ТМ"""
        filename = filedialog.askopenfilename(
            title="Выберите файл ТМ",
            filetypes=[("Excel files", "*.xlsx *.xls *.xlsm"),
                       ("All files", "*.*")]
        )
        if filename:
            self.app.tm_file.set(filename)
            self.app.advanced_tab.log_message(f"Выбран файл ТМ: {os.path.basename(filename)}")

            # Автоматическое определение листа
            self.auto_detect_tm_sheet()

            # Автоматическое определение блоков (вход и выход)
            self.auto_detect_blocks_on_load()

            # Показать статус под полем файла
            self.show_file_status(filename)

    def browse_sk(self):
        """Выбор файла СК"""
        filename = filedialog.askopenfilename(
            title="Выберите файл СК",
            filetypes=[("Excel files", "*.xlsx *.xls *.xlsm"),
                       ("All files", "*.*")]
        )
        if filename:
            self.app.sk_file.set(filename)
            self.app.advanced_tab.log_message(f"Выбран файл СК: {os.path.basename(filename)}")

            # Автоматическое определение листа СК
            self.auto_detect_sk_sheet()

            # Загрузка списка листов СК
            self.load_sk_sheets()

            # Показать статус под полем файла
            self.app.status_bar.config(text=f"Файл СК загружен: {os.path.basename(filename)}")

    def load_sk_sheets(self):
        """Загрузка списка листов из файла СК"""
        if not self.app.sk_file.get():
            messagebox.showwarning("Предупреждение", "Сначала выберите файл СК!")
            return

        try:
            wb = load_workbook(self.app.sk_file.get(), read_only=True)
            sheet_names = wb.sheetnames

            if not sheet_names:
                messagebox.showwarning("Предупреждение", "Файл СК не содержит листов!")
                return

            # Обновляем выпадающий список
            self.app.main_tab.update_sk_sheets_list(sheet_names)

            self.app.advanced_tab.log_message(f"Загружено листов СК: {len(sheet_names)}")
            self.app.status_bar.config(text=f"Загружено {len(sheet_names)} листов из файла СК")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить листы из файла СК: {str(e)}")
            self.app.advanced_tab.log_message(f"Ошибка загрузки листов СК: {str(e)}")

    def show_file_status(self, filename):
        """Показать статус загрузки файла ТМ без всплывающих окон"""
        try:
            wb = load_workbook(self.app.tm_file.get(), read_only=True, data_only=True)
            sheet_name = self.app.main_tab.tm_sheet_entry.get()
            ws = wb[sheet_name] if sheet_name else wb.active

            # Поиск блоков без всплывающих окон
            input_found = False
            output_found = False
            analog_found = False  # Новый флаг
            input_row = 5  # Значение по умолчанию
            output_row = 5  # Значение по умолчанию
            analog_row = 5  # Значение по умолчанию для аналогового входа

            # Ищем вход
            for row in ws.iter_rows(min_row=1, max_row=100):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell_value = str(cell.value)
                        if 'Дискретный вход' in cell_value:
                            input_row = cell.row + 1
                            self.app.advanced_tab.tm_start_row.delete(0, 'end')
                            self.app.advanced_tab.tm_start_row.insert(0, str(input_row))
                            input_found = True
                            break
                if input_found:
                    break

            # Ищем выход
            for row in ws.iter_rows(min_row=(input_row if input_found else 1), max_row=200):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell_value = str(cell.value)
                        if 'Дискретный выход' in cell_value:
                            output_row = cell.row + 1
                            self.app.advanced_tab.tm_output_start_row.delete(0, 'end')
                            self.app.advanced_tab.tm_output_start_row.insert(0, str(output_row))
                            output_found = True
                            break
                if output_found:
                    break

            # Ищем аналоговый вход (после дискретного выхода или с начала)
            search_start = output_row if output_found else (input_row if input_found else 1)
            for row in ws.iter_rows(min_row=search_start, max_row=300):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell_value = str(cell.value)
                        if 'Аналоговый вход' in cell_value:
                            analog_row = cell.row + 1
                            self.app.advanced_tab.tm_analog_start_row.delete(0, 'end')
                            self.app.advanced_tab.tm_analog_start_row.insert(0, str(analog_row))
                            analog_found = True
                            break
                if analog_found:
                    break

            # Формируем статусное сообщение
            status_parts = []
            if input_found:
                status_parts.append(f"Дискр.вход: строка {input_row}")
            if output_found:
                status_parts.append(f"Дискр.выход: строка {output_row}")
            if analog_found:
                status_parts.append(f"Аналог.вход: строка {analog_row}")

            if status_parts:
                status = f"Файл ТМ: {os.path.basename(filename)} | {' | '.join(status_parts)}"
            else:
                status = f"Файл ТМ: {os.path.basename(filename)} | Блоки не найдены"

            self.app.status_bar.config(text=status)

        except Exception as e:
            self.app.status_bar.config(text=f"Ошибка загрузки: {str(e)}")

    def auto_detect_tm_sheet(self):
        """Автоматическое определение листа ТМ при загрузке файла"""
        try:
            wb = load_workbook(self.app.tm_file.get(), read_only=True)
            sheet = wb.active.title
            self.app.main_tab.tm_sheet_entry.delete(0, 'end')
            self.app.main_tab.tm_sheet_entry.insert(0, sheet)
        except Exception:
            pass  # Тихий сбой

    def auto_detect_sk_sheet(self):
        """Автоматическое определение листа СК при загрузке файла"""
        try:
            wb = load_workbook(self.app.sk_file.get(), read_only=True)
            sheet = wb.active.title
            self.app.main_tab.set_sheet_name('sk', sheet)
        except Exception:
            pass  # Тихий сбой

    def auto_detect_blocks_on_load(self):
        """Автоматическое определение блоков при загрузке файла ТМ (тихое)"""
        try:
            # Тихий поиск блоков - без всплывающих окон
            if hasattr(self.app.excel_service, 'silent_auto_detect'):
                self.app.excel_service.silent_auto_detect('input')
                self.app.excel_service.silent_auto_detect('output')
                self.app.excel_service.silent_auto_detect('analog_input')  # Новый блок
        except Exception:
            pass  # Тихий сбой

    def validate_files(self):
        """Проверка существования файлов"""
        if not self.app.tm_file.get() or not self.app.sk_file.get():
            messagebox.showerror("Ошибка", "Выберите оба файла!")
            return False

        if not os.path.exists(self.app.tm_file.get()):
            messagebox.showerror("Ошибка", f"Файл ТМ не найден!\n{self.app.tm_file.get()}")
            return False

        if not os.path.exists(self.app.sk_file.get()):
            messagebox.showerror("Ошибка", f"Файл СК не найден!\n{self.app.sk_file.get()}")
            return False

        # Проверка, что выбран лист СК
        if not self.app.main_tab.sk_sheet_combobox.get():
            messagebox.showerror("Ошибка", "Выберите лист в файле СК!")
            return False

        return True