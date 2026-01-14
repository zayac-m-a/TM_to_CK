from tkinter import filedialog, messagebox
import os
from openpyxl import load_workbook
import shutil
from datetime import datetime


class FileService:
    def __init__(self, app):
        self.app = app
        # Путь к шаблону СК в папке с проектом
        self.template_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'СК_шаблон.xlsx')

        # Проверяем существование шаблона
        if not os.path.exists(self.template_path):
            messagebox.showerror("Ошибка", f"Шаблонный файл СК не найден!\n{self.template_path}\n"
                                           f"Поместите файл 'СК_шаблон.xlsx' в папку с программой.")

    def browse_tm(self):
        """Выбор файла ТМ"""
        filename = filedialog.askopenfilename(
            title="Выберите файл ТМ",
            filetypes=[("Excel files", "*.xlsx *.xls *.xlsm"),
                       ("All files", "*.*")]
        )
        if filename:
            self.app.tm_file.set(filename)
            self.app.main_tab.update_tm_file_label(filename)
            self.app.advanced_tab.log_message(f"Выбран файл ТМ: {os.path.basename(filename)}")

            # Автоматическое определение листа ТМ
            self.auto_detect_tm_sheet()

            # Автоматическое определение блоков
            self.auto_detect_blocks_on_load()

            # Показать статус под полем файла
            self.show_file_status(filename)

    def browse_sk(self):
        """Выбор места сохранения файла СК"""
        # Предлагаем имя файла по умолчанию на основе текущей даты
        default_name = f"СК_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        filename = filedialog.asksaveasfilename(
            title="Сохранить файл СК как",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel files", "*.xlsx"),
                       ("All files", "*.*")]
        )

        if filename:
            # Если пользователь не указал расширение, добавляем .xlsx
            if not filename.lower().endswith('.xlsx'):
                filename += '.xlsx'

            self.app.sk_file.set(filename)
            self.app.main_tab.update_sk_file_label(filename)
            self.app.advanced_tab.log_message(f"Файл СК будет сохранен как: {os.path.basename(filename)}")
            return True
        return False

    def show_file_status(self, filename):
        """Показать статус загрузки файла ТМ без всплывающих окон"""
        try:
            wb = load_workbook(self.app.tm_file.get(), read_only=True, data_only=True)

            # Определение листа
            sheet_name = self.app.main_tab.tm_sheet_label.cget("text")
            ws = wb[sheet_name] if sheet_name and sheet_name != "Не выбран" else wb.active

            # Поиск блоков без всплывающих окон
            input_found = False
            output_found = False
            analog_found = False
            input_row = 5
            output_row = 5
            analog_row = 5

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

            # Ищем аналоговый вход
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
            self.app.main_tab.update_tm_sheet(sheet)
        except Exception:
            pass  # Тихий сбой

    def auto_detect_blocks_on_load(self):
        """Автоматическое определение блоков при загрузке файла ТМ (тихое)"""
        try:
            if hasattr(self.app.excel_service, 'silent_auto_detect'):
                self.app.excel_service.silent_auto_detect('input')
                self.app.excel_service.silent_auto_detect('output')
                self.app.excel_service.silent_auto_detect('analog_input')
        except Exception:
            pass  # Тихий сбой

    def validate_files(self):
        """Проверка файлов перед выполнением переноса"""
        # Проверка файла ТМ
        if not self.app.tm_file.get():
            messagebox.showerror("Ошибка", "Выберите файл ТМ!")
            return False

        if not os.path.exists(self.app.tm_file.get()):
            messagebox.showerror("Ошибка", f"Файл ТМ не найден!\n{self.app.tm_file.get()}")
            return False

        # Проверка места сохранения СК
        if not self.app.sk_file.get():
            messagebox.showerror("Ошибка", "Выберите место сохранения файла СК!")
            return False

        # Проверяем существование шаблона
        if not os.path.exists(self.template_path):
            messagebox.showerror("Ошибка", f"Шаблонный файл СК не найден!\n{self.template_path}")
            return False

        return True

    def get_template_path(self):
        """Получение пути к шаблону"""
        return self.template_path

    def ensure_sk_file_selected(self):
        """Убедиться, что выбрано место сохранения файла СК"""
        if not self.app.sk_file.get():
            return self.browse_sk()
        return True