import tkinter as tk
from tkinter import ttk, scrolledtext


class AdvancedTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.setup_ui()

    def setup_ui(self):
        # Настройки для блока Дискретный вход
        input_frame = ttk.LabelFrame(self, text="Блок: Дискретный вход", padding=10)
        input_frame.pack(fill='x', padx=10, pady=5)

        # Начальная строка для входа
        tm_start_row_frame = ttk.Frame(input_frame)
        tm_start_row_frame.pack(anchor='w', pady=5)

        ttk.Label(tm_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_start_row = ttk.Spinbox(tm_start_row_frame, from_=1, to=1000, width=8)
        self.tm_start_row.insert(0, '5')
        self.tm_start_row.pack(side='left')

        # Настройки для блока Дискретный выход
        output_frame = ttk.LabelFrame(self, text="Блок: Дискретный выход", padding=10)
        output_frame.pack(fill='x', padx=10, pady=5)

        # Начальная строка для выхода
        output_start_row_frame = ttk.Frame(output_frame)
        output_start_row_frame.pack(anchor='w', pady=5)

        ttk.Label(output_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_output_start_row = ttk.Spinbox(output_start_row_frame, from_=1, to=1000, width=8)
        self.tm_output_start_row.insert(0, '5')
        self.tm_output_start_row.pack(side='left')

        # Настройки для блока Аналоговый вход
        analog_frame = ttk.LabelFrame(self, text="Блок: Аналоговый вход", padding=10)
        analog_frame.pack(fill='x', padx=10, pady=5)

        # Начальная строка для аналогового входа
        analog_start_row_frame = ttk.Frame(analog_frame)
        analog_start_row_frame.pack(anchor='w', pady=5)

        ttk.Label(analog_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_analog_start_row = ttk.Spinbox(analog_start_row_frame, from_=1, to=1000, width=8)
        self.tm_analog_start_row.insert(0, '5')
        self.tm_analog_start_row.pack(side='left')

        # Дополнительные опции
        options_frame = ttk.LabelFrame(self, text="Дополнительные опции", padding=10)
        options_frame.pack(fill='x', padx=10, pady=10)

        self.create_backup = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame,
                        text="Создать резервную копию перед переносом",
                        variable=self.create_backup).pack(anchor='w', pady=2)

        self.skip_errors = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame,
                        text="Пропускать строки с ошибками",
                        variable=self.skip_errors).pack(anchor='w', pady=2)

        self.show_summary = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame,
                        text="Показывать сводку после выполнения",
                        variable=self.show_summary).pack(anchor='w', pady=2)

        self.process_outputs = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame,
                        text="Обрабатывать дискретные выходы",
                        variable=self.process_outputs).pack(anchor='w', pady=2)

        # Лог
        log_frame = ttk.LabelFrame(self, text="Лог выполнения", padding=10)
        log_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))

        self.log_area = scrolledtext.ScrolledText(log_frame,
                                                  height=10,
                                                  font=('Consolas', 9))
        self.log_area.pack(fill='both', expand=True)

    def get_input_settings(self):
        """Получение настроек блока Дискретный вход"""
        return {
            'name_col': 'B',
            'value_col': 'C',
            'address_col': 'G',
            'start_row': int(self.tm_start_row.get())
        }

    def get_output_settings(self):
        """Получение настроек блока Дискретный выход"""
        return {
            'name_col': 'B',
            'value_col': 'C',
            'address_col': 'G',
            'start_row': int(self.tm_output_start_row.get())
        }

    def get_analog_settings(self):
        """Получение настроек блока Аналоговый вход"""
        return {
            'name_col': 'B',
            'address_col': 'G',
            'start_row': int(self.tm_analog_start_row.get())
        }

    def get_options(self):
        """Получение дополнительных опций"""
        return {
            'create_backup': self.create_backup.get(),
            'skip_errors': self.skip_errors.get(),
            'show_summary': self.show_summary.get(),
            'process_outputs': self.process_outputs.get()
        }

    def log_message(self, message):
        """Добавление сообщения в лог"""
        from datetime import datetime
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_area.insert('end', f"[{timestamp}] {message}\n")
        self.log_area.see('end')

    def clear_log(self):
        """Очистка лога"""
        self.log_area.delete('1.0', 'end')