from tkinter import ttk

class ComparisonFrame(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent)
        ttk.Label(parent, text="Третий модуль", font=("Segoe UI", 14)).pack(pady=20)


def build_tab(parent):
    frame = ComparisonFrame(parent)
    #frame.pack(fill=tk.BOTH, expand=True)
    return frame