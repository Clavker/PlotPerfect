"""Панель менеджера листов (вкладка в главном окне)."""

import tkinter as tk
from tkinter import ttk

from .controller import LayoutManagerController


class LayoutManagerWindow(tk.Frame):
    """Панель менеджера листов (вкладка в главном окне)."""

    def __init__(self, master):
        super().__init__(master)
        self.controller = None
        self.notifier = None
        self._create_widgets()
        self.controller = LayoutManagerController(self)

    def _create_widgets(self):
        # Панель с кнопкой обновления
        control_frame = ttk.Frame(self)
        control_frame.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)
        ttk.Button(control_frame, text="Обновить",
                    command=self.refresh).pack(side=tk.LEFT)

        # Таблица со списком листов
        self.tree = ttk.Treeview(self, columns=("num", "name"), show="headings")
        self.tree.heading("num", text="№")
        self.tree.heading("name", text="Название")
        self.tree.column("num", width=50, anchor="center")
        self.tree.column("name", width=300)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Двойной щелчок по строке - переключение на лист
        self.tree.bind("<Double-1>", self.on_double_click)

    def refresh(self):
        """Обновить список листов через контроллер."""
        if self.controller is not None:
            self.controller.refresh()

    def show_notification(self, message, duration=3000):
        """Передать уведомление в главное окно."""
        notifier = getattr(self, 'notifier', None)
        if notifier is not None:
            notifier.show_notification(message, duration)

    def on_double_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            values = self.tree.item(item, "values")
            if values:
                name = values[1]
                if self.controller is not None:
                    self.controller.switch_to_layout(name)
