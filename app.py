import tkinter as tk
from tkinter import ttk
from ui.main_tab import MainTab
from ui.advanced_tab import AdvancedTab
from services.excel_service import ExcelService
from services.file_service import FileService


class AdvancedExcelTransferApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Advanced Excel Data Transfer")
        self.root.geometry("700x900")

        # Переменные
        self.tm_file = tk.StringVar()
        self.sk_file = tk.StringVar()

        # Инициализация сервисов
        self.file_service = FileService(self)
        self.excel_service = ExcelService(self)

        # Настройка интерфейса
        self.setup_ui()

    def setup_ui(self):
        """Настройка пользовательского интерфейса"""
        # Создаем Notebook (вкладки)
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=5, pady=5)

        # Вкладка 1: Основные настройки
        self.main_tab = MainTab(notebook, self)
        notebook.add(self.main_tab, text="Основные")

        # Вкладка 2: Расширенные настройки
        self.advanced_tab = AdvancedTab(notebook, self)
        notebook.add(self.advanced_tab, text="Расширенные")

        # Панель статуса
        self.status_bar = tk.Label(self.root,
                                   text="Готово к работе",
                                   bd=1,
                                   relief=tk.SUNKEN,
                                   anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def update_status(self, message):
        """Обновление статусной строки"""
        self.status_bar.config(text=message)