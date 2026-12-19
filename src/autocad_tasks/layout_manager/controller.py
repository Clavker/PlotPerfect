"""Контроллер окна менеджера листов."""

from tkinter import messagebox

from .autocad_service import LayoutManagerService


class LayoutManagerController:
    """Связывает окно менеджера с сервисом и обновляет таблицу."""

    def __init__(self, window):
        self.window = window
        self.tree = window.tree
        self.service = None
        window.controller = self
        self.refresh()

    def refresh(self):
        """Обновить список листов из AutoCAD."""
        try:
            if self.service is None:
                self.service = LayoutManagerService()
            if self.service.helper is None:
                self.service.connect()
                if self.service.helper is None:
                    raise RuntimeError(
                        "Не удалось подключиться к AutoCAD (возможно, не открыт чертёж)")
            layouts, active = self.service.get_layouts()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось получить список листов: {e}")
            return

        # Очищаем таблицу
        self.tree.delete(*self.tree.get_children())

        for i, name in enumerate(layouts, 1):
            self.tree.insert("", "end", iid=name, values=(i, name))

        # Выделяем активный лист, если он есть в списке
        if active and active in layouts:
            self.tree.selection_set(active)

    def switch_to_layout(self, name):
        """Переключить AutoCAD на указанный лист."""
        try:
            if self.service is None:
                self.service = LayoutManagerService()
            if self.service.helper is None:
                self.service.connect()
                if self.service.helper is None:
                    raise RuntimeError(
                        "Не удалось подключиться к AutoCAD (возможно, не открыт чертёж)")
            self.service.set_active_layout(name)
            self.window.show_notification(f"Лист '{name}' выбран")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось переключить лист: {e}")
