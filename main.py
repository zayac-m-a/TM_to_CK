import tkinter as tk
from tkinter import ttk
from app import AdvancedExcelTransferApp


def main():
    root = tk.Tk()

    # Настройка стиля - применяем тему до создания приложения
    style = ttk.Style()
    style.theme_use('vista')

    # Создаем стиль для акцентной кнопки
    style.configure('Accent.TButton',
                    font=('Arial', 10, 'bold'),
                    padding=10)

    # Создаем стиль для выпадающего списка с белым фоном
    style.configure('Custom.TCombobox',
                    fieldbackground='white',
                    background='white',
                    selectbackground='#0078d7',
                    selectforeground='white')

    # Создаем стиль для остальных кнопок
    style.configure('TButton', padding=5)

    app = AdvancedExcelTransferApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()