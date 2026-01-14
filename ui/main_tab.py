import tkinter as tk
from tkinter import ttk


class MainTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.setup_ui()

    def setup_ui(self):
        # Фрейм для файлов
        file_frame = ttk.LabelFrame(self, text="Файлы", padding=10)
        file_frame.pack(fill='x', padx=10, pady=5)

        # Файл ТМ
        ttk.Label(file_frame, text="Файл ТМ (источник):").grid(row=0, column=0, sticky='w', pady=5)

        tm_frame = ttk.Frame(file_frame)
        tm_frame.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(0, 10))

        # Поле только для чтения, чтобы показать выбранный файл ТМ
        self.tm_file_label = ttk.Label(tm_frame, text="Не выбран", width=50, relief="sunken", padding=2)
        self.tm_file_label.pack(side='left', fill='x', expand=True, padx=(0, 5))
        ttk.Button(tm_frame, text="Обзор...", command=self.app.file_service.browse_tm).pack(side='right')

        # Файл СК (результат)
        ttk.Label(file_frame, text="Файл СК (результат):").grid(row=2, column=0, sticky='w', pady=5)

        sk_frame = ttk.Frame(file_frame)
        sk_frame.grid(row=3, column=0, columnspan=2, sticky='ew')

        # Поле только для чтения, чтобы показать выбранный файл СК
        self.sk_file_label = ttk.Label(sk_frame, text="Не выбран", width=50, relief="sunken", padding=2)
        self.sk_file_label.pack(side='left', fill='x', expand=True, padx=(0, 5))
        ttk.Button(sk_frame, text="Сохранить как...", command=self.app.file_service.browse_sk).pack(side='right')

        # Фрейм для настроек листов
        sheet_frame = ttk.LabelFrame(self, text="Настройки листов", padding=10)
        sheet_frame.pack(fill='x', padx=10, pady=5)

        # Лист ТМ (только для информации)
        ttk.Label(sheet_frame, text="Лист ТМ:").grid(row=0, column=0, sticky='w', pady=5)
        self.tm_sheet_label = ttk.Label(sheet_frame, text="Не выбран", width=20)
        self.tm_sheet_label.grid(row=0, column=1, sticky='w', padx=5)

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

    def update_tm_file_label(self, filename):
        """Обновление отображаемого имени файла ТМ"""
        import os
        self.tm_file_label.config(text=os.path.basename(filename))

    def update_sk_file_label(self, filename):
        """Обновление отображаемого имени файла СК"""
        import os
        self.sk_file_label.config(text=os.path.basename(filename))

    def update_tm_sheet(self, sheet_name):
        """Обновление отображаемого имени листа ТМ"""
        self.tm_sheet_label.config(text=sheet_name)

    def set_button_state(self, state):
        """Установка состояния кнопки"""
        self.transfer_btn.config(state=state)

    def start_progress(self):
        """Запуск прогресс бара"""
        self.progress_bar.start()

    def stop_progress(self):
        """Остановка прогресс бара"""
        self.progress_bar.stop()
        self.progress_bar.stop()