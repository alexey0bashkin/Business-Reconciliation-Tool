import tkinter as tk
from tkinter import ttk, messagebox
import sys
import os
from tkinterdnd2 import TkinterDnD, DND_FILES
import os



# Импортируем функции построения вкладок
from module.tab_analysis_bank_and_cod import build_tab as build_analysis_tab
from module.tab_analysis_banktranz_and_cod import build_tab as build_module2_tab
#from module.tab_module3 import build_tab as build_module3_tab

class SimpleApp(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()

        self.title("Бизнес-помощник для анализа данных")
        self.icon_path = None
        if self.icon_path:
            self.iconbitmap(self.icon_path)

        self.width, self.height = 800, 600
        self.fullscreen = False

        self.minsize(800, 600)
        self.maxsize(self.winfo_screenwidth(), self.winfo_screenheight())
        self.geometry(f"{self.width}x{self.height}")
        self.after(0, lambda: self.center_window(self.width, self.height))

        # Фон окна
        self.configure(background="#e6e6e6")

        # Стилизация ttk
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TNotebook.Tab", padding=[12, 8], font=("Segoe UI", 11, "bold"))
        style.map("TNotebook.Tab",
                  background=[("selected", "#4a90e2")],
                  foreground=[("selected", "white")])
        style.configure("TFrame", background="white")
        style.configure("TLabel", background="white", font=("Segoe UI", 10))
        style.configure("TButton", font=("Segoe UI", 10))
        
        # Настройка равномерного распределения вкладок
        style.configure("TNotebook", tabposition="n")
        style.configure("TNotebook.Tab", width=50, anchor="center")  # Устанавливаем равную ширину вкладок и центрируем текст

        # Создаём Notebook (вкладки)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True)

        # Словарь вкладок
        self.tabs = {}

        from module.tab_analysis_bank_and_cod import ReconciliationApp as AnalysisApp

        # --- Вкладка 1 ---
        tab1 = ttk.Frame(self.notebook)  # создаём фрейм вкладки
        tab1_app = AnalysisApp(tab1)  # создаём ReconciliationApp внутри этого фрейма
        tab1_app.pack(fill=tk.BOTH, expand=True)  # заполняем пространство вкладки

        self.notebook.add(tab1, text="БАНК и ЦОД")
        self.tabs["БАНК и ЦОД"] = tab1_app

        # Вкладка 2
        tab2 = ttk.Frame(self.notebook)
        build_module2_tab(tab2)
        self.notebook.add(tab2, text="БТ и ЦОД")
        self.tabs["БТ и ЦОД"] = tab2

        # Вкладка 3
       # tab3 = ttk.Frame(self.notebook)
       # build_module3_tab(tab3)
       # self.notebook.add(tab3, text="Модуль 3")
        #self.tabs["Модуль 3"] = tab3

        # Отступы внутри вкладок
        for tab in self.tabs.values():
            if hasattr(tab, 'configure'):
                tab.configure(padding=10)

        # Меню
        self.create_menu()

        # Обработка закрытия
        self.protocol("WM_DELETE_WINDOW", self.on_closing)



    def center_window(self, width, height):
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")

    def create_menu(self):
        menubar = tk.Menu(self)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Перезапустить", command=self.restart_app)
        file_menu.add_separator()
        file_menu.add_command(label="Выход", command=self.on_closing)
        menubar.add_cascade(label="Файл", menu=file_menu)

        view_menu = tk.Menu(menubar, tearoff=0)
        view_menu.add_command(label="Полноэкранный режим", command=self.toggle_fullscreen)
        view_menu.add_command(label="Восстановить размер", command=self.restore_window)
        menubar.add_cascade(label="Вид", menu=view_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="О программе", command=self.show_about)
        menubar.add_cascade(label="Справка", menu=help_menu)

        self.config(menu=menubar)

    def toggle_fullscreen(self):
        self.fullscreen = not self.fullscreen
        self.attributes("-fullscreen", self.fullscreen)

    def restore_window(self):
        if self.fullscreen:
            self.fullscreen = False
            self.attributes("-fullscreen", False)
        self.geometry(f"{self.width}x{self.height}")
        self.after(0, lambda: self.center_window(self.width, self.height))

    def restart_app(self):
        python = sys.executable
        os.execl(python, python, *sys.argv)

    def on_closing(self):
        self.destroy()

    def show_about(self):
        messagebox.showinfo(
            "О программе",
            "Бизнес-Помощник для анализа данных\n\n"
            "Версия: 1.0 (2025)\n"
            "© 2025 Все права защищены\n\n"
            "Благодаря интеллектуальному анализу данных, "
            "наша программа помогает:\n"
            "• Быстро выявлять ключевые финансовые расхождения\n"
            "• Автоматизировать ежедневные отчёты\n"
            "• Сохранять время и минимизировать ошибки\n\n"
            "Сделано с заботой для Вас ❤\n"
        )


if __name__ == "__main__":

    app = SimpleApp()
    app.mainloop()