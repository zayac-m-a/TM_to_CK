import tkinter as tk
from tkinter import ttk


class MainTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.setup_ui()

    def setup_ui(self):
        # Настраиваем стиль для выпадающего списка
        style = ttk.Style()
        style.theme_use('vista')
        style.configure('Custom.TCombobox',
                        fieldbackground='white',
                        background='white',
                        selectbackground='white',
                        selectforeground='white')

        # Фрейм для файлов
        file_frame = ttk.LabelFrame(self, text="Файлы", padding=10)
        file_frame.pack(fill='x', padx=10, pady=5)

        # Файл ТМ
        ttk.Label(file_frame, text="Файл ТМ (источник):").grid(row=0, column=0, sticky='w', pady=5)

        tm_frame = ttk.Frame(file_frame)
        tm_frame.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(0, 10))

        self.tm_file_entry = ttk.Entry(tm_frame, textvariable=self.app.tm_file, width=50)
        self.tm_file_entry.pack(side='left', fill='x', expand=True, padx=(0, 5))
        ttk.Button(tm_frame, text="Обзор...", command=self.app.file_service.browse_tm).pack(side='right')

        # Файл СК
        ttk.Label(file_frame, text="Файл СК (приемник):").grid(row=2, column=0, sticky='w', pady=5)

        sk_frame = ttk.Frame(file_frame)
        sk_frame.grid(row=3, column=0, columnspan=2, sticky='ew')

        self.sk_file_entry = ttk.Entry(sk_frame, textvariable=self.app.sk_file, width=50)
        self.sk_file_entry.pack(side='left', fill='x', expand=True, padx=(0, 5))
        ttk.Button(sk_frame, text="Обзор...", command=self.app.file_service.browse_sk).pack(side='right')

        # Кнопка предпросмотра
        ttk.Button(file_frame,
                   text="Предпросмотр данных ТМ",
                   command=self.app.excel_service.preview_data).grid(row=4, column=0, pady=15, sticky='w')

        # Фрейм для настроек листов
        sheet_frame = ttk.LabelFrame(self, text="Настройки листов", padding=10)
        sheet_frame.pack(fill='x', padx=10, pady=5)

        # Лист ТМ
        ttk.Label(sheet_frame, text="Лист ТМ:").grid(row=0, column=0, sticky='w', pady=5)
        self.tm_sheet_entry = ttk.Entry(sheet_frame, width=23)
        self.tm_sheet_entry.grid(row=0, column=1, sticky='w', padx=5)

        # Кнопка автоопределения для ТМ
        tm_button_frame = ttk.Frame(sheet_frame)
        tm_button_frame.grid(row=0, column=2, sticky='w', padx=5)
        self.tm_auto_button = ttk.Button(tm_button_frame,
                                         text="Автоопределение",
                                         command=lambda: self.app.excel_service.auto_detect_block('input'),
                                         width=20)
        self.tm_auto_button.pack()

        # Лист СК
        ttk.Label(sheet_frame, text="Лист СК:").grid(row=1, column=0, sticky='w', pady=5)

        # Выпадающий список для выбора листа СК с белым фоном
        self.sk_sheet_combobox = ttk.Combobox(sheet_frame,
                                              #width=22,  # Увеличили ширину для лучшего отображения
                                              state="readonly",
                                              style='Custom.TCombobox')
        self.sk_sheet_combobox.grid(row=1, column=1, sticky='w', padx=5)

        # Кнопка обновления листов для СК
        sk_button_frame = ttk.Frame(sheet_frame)
        sk_button_frame.grid(row=1, column=2, sticky='w', padx=5)
        self.sk_refresh_button = ttk.Button(sk_button_frame,
                                            text="Обновить листы",
                                            command=self.app.file_service.load_sk_sheets,
                                            width=20)
        self.sk_refresh_button.pack()

        # Кнопка выполнения
        action_frame = ttk.Frame(self)
        action_frame.pack(fill='x', padx=10, pady=20)

        self.transfer_btn = ttk.Button(action_frame,
                                       text="ВЫПОЛНИТЬ ПЕРЕНОС",
                                       command=self.app.excel_service.execute_transfer,
                                       style='Accent.TButton')
        self.transfer_btn.pack()

        # Прогресс бар
        self.progress_bar = ttk.Progressbar(self, mode='indeterminate')
        self.progress_bar.pack(fill='x', padx=10, pady=(0, 10))

    def get_sheet_names(self):
        """Получение имен листов"""
        return {
            'tm': self.tm_sheet_entry.get(),
            'sk': self.sk_sheet_combobox.get()  # Теперь используем combobox
        }

    def set_sheet_name(self, sheet_type, name):
        """Установка имени листа"""
        if sheet_type == 'tm':
            self.tm_sheet_entry.delete(0, tk.END)
            self.tm_sheet_entry.insert(0, name)
        else:
            # Устанавливаем значение в выпадающий список
            self.sk_sheet_combobox.set(name)

    def set_button_state(self, state):
        """Установка состояния кнопки"""
        self.transfer_btn.config(state=state)

    def start_progress(self):
        """Запуск прогресс бара"""
        self.progress_bar.start()

    def stop_progress(self):
        """Остановка прогресс бара"""
        self.progress_bar.stop()

    def update_sk_sheets_list(self, sheet_names):
        """Обновление списка листов в выпадающем списке СК"""
        self.sk_sheet_combobox['values'] = sheet_names
        if sheet_names:
            self.sk_sheet_combobox.current(0)  # Выбираем первый лист по умолчанию