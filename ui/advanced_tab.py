import tkinter as tk
from tkinter import ttk, scrolledtext


class AdvancedTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.setup_ui()

    def setup_ui(self):
        # Настройки колонок для блока Дискретный вход
        input_frame = ttk.LabelFrame(self, text="Настройки блока: Дискретный вход", padding=10)
        input_frame.pack(fill='x', padx=10, pady=5)

        # ТМ - Дискретный вход
        ttk.Label(input_frame, text="Колонка имен (B):").grid(row=0, column=0, sticky='w', pady=2)
        self.tm_name_col = ttk.Entry(input_frame, width=5)
        self.tm_name_col.insert(0, 'B')
        self.tm_name_col.grid(row=0, column=1, sticky='w', padx=5)

        ttk.Label(input_frame, text="Колонка значений (C):").grid(row=1, column=0, sticky='w', pady=2)
        self.tm_value_col = ttk.Entry(input_frame, width=5)
        self.tm_value_col.insert(0, 'C')
        self.tm_value_col.grid(row=1, column=1, sticky='w', padx=5)

        ttk.Label(input_frame, text="Колонка адресов (G):").grid(row=2, column=0, sticky='w', pady=2)
        self.tm_address_col = ttk.Entry(input_frame, width=5)
        self.tm_address_col.insert(0, 'G')
        self.tm_address_col.grid(row=2, column=1, sticky='w', padx=5)

        # Начальная строка для входа
        tm_start_row_frame = ttk.Frame(input_frame)
        tm_start_row_frame.grid(row=3, column=0, columnspan=2, sticky='w', pady=5)

        ttk.Label(tm_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_start_row = ttk.Spinbox(tm_start_row_frame, from_=1, to=1000, width=8)
        self.tm_start_row.insert(0, '5')
        self.tm_start_row.pack(side='left', padx=(0, 5))
        ttk.Button(tm_start_row_frame,
                   text="Автоопределить",
                   command=lambda: self.app.excel_service.auto_detect_block('input'),
                   width=15).pack(side='left')

        # Настройки колонок для блока Дискретный выход
        output_frame = ttk.LabelFrame(self, text="Настройки блока: Дискретный выход", padding=10)
        output_frame.pack(fill='x', padx=10, pady=10)

        # ТМ - Дискретный выход
        ttk.Label(output_frame, text="Колонка имен (B):").grid(row=0, column=0, sticky='w', pady=2)
        self.tm_output_name_col = ttk.Entry(output_frame, width=5)
        self.tm_output_name_col.insert(0, 'B')
        self.tm_output_name_col.grid(row=0, column=1, sticky='w', padx=5)

        ttk.Label(output_frame, text="Колонка значений (C):").grid(row=1, column=0, sticky='w', pady=2)
        self.tm_output_value_col = ttk.Entry(output_frame, width=5)
        self.tm_output_value_col.insert(0, 'C')
        self.tm_output_value_col.grid(row=1, column=1, sticky='w', padx=5)

        ttk.Label(output_frame, text="Колонка адресов (G):").grid(row=2, column=0, sticky='w', pady=2)
        self.tm_output_address_col = ttk.Entry(output_frame, width=5)
        self.tm_output_address_col.insert(0, 'G')
        self.tm_output_address_col.grid(row=2, column=1, sticky='w', padx=5)

        # Начальная строка для выхода
        output_start_row_frame = ttk.Frame(output_frame)
        output_start_row_frame.grid(row=3, column=0, columnspan=2, sticky='w', pady=5)

        ttk.Label(output_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_output_start_row = ttk.Spinbox(output_start_row_frame, from_=1, to=1000, width=8)
        self.tm_output_start_row.insert(0, '5')
        self.tm_output_start_row.pack(side='left', padx=(0, 5))
        ttk.Button(output_start_row_frame,
                   text="Автоопределить",
                   command=lambda: self.app.excel_service.auto_detect_block('output'),
                   width=15).pack(side='left')

        # Настройки колонок для блока Аналоговый вход
        analog_frame = ttk.LabelFrame(self, text="Настройки блока: Аналоговый вход", padding=10)
        analog_frame.pack(fill='x', padx=10, pady=10)

        # ТМ - Аналоговый вход
        ttk.Label(analog_frame, text="Колонка имен (B):").grid(row=0, column=0, sticky='w', pady=2)
        self.tm_analog_name_col = ttk.Entry(analog_frame, width=5)
        self.tm_analog_name_col.insert(0, 'B')
        self.tm_analog_name_col.grid(row=0, column=1, sticky='w', padx=5)

        ttk.Label(analog_frame, text="Колонка адресов (G):").grid(row=1, column=0, sticky='w', pady=2)
        self.tm_analog_address_col = ttk.Entry(analog_frame, width=5)
        self.tm_analog_address_col.insert(0, 'G')
        self.tm_analog_address_col.grid(row=1, column=1, sticky='w', padx=5)

        # Начальная строка для аналогового входа
        analog_start_row_frame = ttk.Frame(analog_frame)
        analog_start_row_frame.grid(row=2, column=0, columnspan=2, sticky='w', pady=5)

        ttk.Label(analog_start_row_frame, text="Начальная строка:").pack(side='left', padx=(0, 5))
        self.tm_analog_start_row = ttk.Spinbox(analog_start_row_frame, from_=1, to=1000, width=8)
        self.tm_analog_start_row.insert(0, '5')
        self.tm_analog_start_row.pack(side='left', padx=(0, 5))
        ttk.Button(analog_start_row_frame,
                   text="Автоопределить",
                   command=lambda: self.app.excel_service.auto_detect_block('analog_input'),
                   width=15).pack(side='left')

        # СК - Колонки для сопоставления
        sk_frame = ttk.LabelFrame(self, text="Колонки файла СК", padding=10)
        sk_frame.pack(fill='x', padx=10, pady=10)

        # Создаем сетку для колонок СК
        # Адрес входа
        ttk.Label(sk_frame, text="Адрес входа (A):").grid(row=0, column=0, sticky='w', pady=2)
        self.sk_address_col = ttk.Entry(sk_frame, width=5)
        self.sk_address_col.insert(0, 'A')
        self.sk_address_col.grid(row=0, column=1, sticky='w', padx=5)

        # Имя входа
        ttk.Label(sk_frame, text="Наименование ТС (C):").grid(row=1, column=0, sticky='w', pady=2)
        self.sk_name_col = ttk.Entry(sk_frame, width=5)
        self.sk_name_col.insert(0, 'C')
        self.sk_name_col.grid(row=1, column=1, sticky='w', padx=5)

        # Значение входа
        ttk.Label(sk_frame, text="Набр значений (D):").grid(row=2, column=0, sticky='w', pady=2)
        self.sk_value_col = ttk.Entry(sk_frame, width=5)
        self.sk_value_col.insert(0, 'D')
        self.sk_value_col.grid(row=2, column=1, sticky='w', padx=5)

        # Сопоставление
        ttk.Label(sk_frame, text="Признак ДУ (L):").grid(row=0, column=2, sticky='w', padx=(20, 0), pady=2)
        self.sk_match_col = ttk.Entry(sk_frame, width=5)
        self.sk_match_col.insert(0, 'L')
        self.sk_match_col.grid(row=0, column=3, sticky='w', padx=5)

        # Имя выхода
        ttk.Label(sk_frame, text="Наименование ДУ (M):").grid(row=1, column=2, sticky='w', padx=(20, 0), pady=2)
        self.sk_output_name_col = ttk.Entry(sk_frame, width=5)
        self.sk_output_name_col.insert(0, 'M')
        self.sk_output_name_col.grid(row=1, column=3, sticky='w', padx=5)

        # Адрес выхода
        ttk.Label(sk_frame, text="Адрес ДУ (O):").grid(row=2, column=2, sticky='w', padx=(20, 0), pady=2)
        self.sk_output_address_col = ttk.Entry(sk_frame, width=5)
        self.sk_output_address_col.insert(0, 'O')
        self.sk_output_address_col.grid(row=2, column=3, sticky='w', padx=5)

        # Тип позиционности
        ttk.Label(sk_frame, text="Позиционность ДУ (Q):").grid(row=0, column=4, sticky='w', padx=(20, 0), pady=2)
        self.sk_position_type_col = ttk.Entry(sk_frame, width=5)
        self.sk_position_type_col.insert(0, 'Q')
        self.sk_position_type_col.grid(row=0, column=5, sticky='w', padx=5)

        # Значение выхода
        ttk.Label(sk_frame, text="Набор значений ТУ (R):").grid(row=1, column=4, sticky='w', padx=(20, 0), pady=2)
        self.sk_output_value_col = ttk.Entry(sk_frame, width=5)
        self.sk_output_value_col.insert(0, 'R')
        self.sk_output_value_col.grid(row=1, column=5, sticky='w', padx=5)

        # Начальная строка СК
        ttk.Label(sk_frame, text="СК - Начальная строка:").grid(row=3, column=0, sticky='w', pady=5)
        self.sk_start_row = ttk.Spinbox(sk_frame, from_=1, to=1000, width=8)
        self.sk_start_row.insert(0, '3')
        self.sk_start_row.grid(row=3, column=1, sticky='w', padx=5, pady=5)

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
            'name_col': self.tm_name_col.get(),
            'value_col': self.tm_value_col.get(),
            'address_col': self.tm_address_col.get(),
            'start_row': int(self.tm_start_row.get())
        }

    def get_output_settings(self):
        """Получение настроек блока Дискретный выход"""
        return {
            'name_col': self.tm_output_name_col.get(),
            'value_col': self.tm_output_value_col.get(),
            'address_col': self.tm_output_address_col.get(),
            'start_row': int(self.tm_output_start_row.get())
        }

    def get_analog_settings(self):
        """Получение настроек блока Аналоговый вход"""
        return {
            'name_col': self.tm_analog_name_col.get(),
            'address_col': self.tm_analog_address_col.get(),
            'start_row': int(self.tm_analog_start_row.get())
        }

    def get_sk_settings(self):
        """Получение настроек файла СК"""
        return {
            'address_col': self.sk_address_col.get(),
            'name_col': self.sk_name_col.get(),
            'value_col': self.sk_value_col.get(),
            'match_col': self.sk_match_col.get(),
            'output_name_col': self.sk_output_name_col.get(),
            'output_address_col': self.sk_output_address_col.get(),
            'position_type_col': self.sk_position_type_col.get(),
            'output_value_col': self.sk_output_value_col.get(),
            'start_row': int(self.sk_start_row.get())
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