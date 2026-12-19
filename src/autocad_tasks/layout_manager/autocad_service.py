"""Сервис для получения списка Layout и переключения активного листа.

Использует существующее подключение к AutoCAD (AutoCADHelper).
Список листов берётся из коллекции Layouts ActiveX-документа.
Переключение активного листа выполняется через вспомогательный
LISP-файл (layout_manager.lsp).
"""

import os

from autocad_tasks.utils.autocad_utils import AutoCADHelper, get_base_path


class LayoutManagerService:
    """Инкапсулирует подключение к AutoCAD и операции с Layout."""

    def __init__(self, base_path=None):
        self.base_path = base_path if base_path is not None else get_base_path()
        self.lisp_path = os.path.join(self.base_path, "layout_manager.lsp")
        self.helper = None

    def connect(self):
        """Пытаемся подключиться к AutoCAD.

        Если на момент вызова ещё нет активного документа, не падаем:
        self.helper останется None, и пользователь сможет нажать
        «Обновить» позже, когда документ появится.
        """
        if self.helper is None:
            try:
                self.helper = AutoCADHelper()
            except Exception:
                self.helper = None
        return self.helper is not None

    def disconnect(self):
        if self.helper is not None:
            try:
                self.helper.acad = None
            except Exception:
                pass
            self.helper = None

    def _send_lisp_command(self, command):
        if self.helper is None or not self.helper.acad:
            raise RuntimeError("AutoCAD не подключен")
        lisp_path_fixed = self.lisp_path.replace('\\', '/')
        cmd = f'(load "{lisp_path_fixed}")\n{command}\n'
        self.helper.acad.ActiveDocument.SendCommand(cmd)

    def _iter_layout_items(self, layouts_coll):
        """Итерация по коллекции Layouts с fallback на индексацию."""
        try:
            for layout in layouts_coll:
                yield layout
        except Exception:
            count = layouts_coll.Count
            for i in range(count):
                yield layouts_coll(i)

    def get_layouts(self):
        """Получить список листов (без Model) и имя активного листа.

        Использует коллекцию Layouts ActiveX-документа, чтобы не
        зависеть от LISP-скрипта.
        """
        if self.helper is None:
            raise RuntimeError("AutoCAD не подключен")
        if not self.helper.acad:
            raise RuntimeError("AutoCAD не подключен")
        try:
            doc = self.helper.acad.ActiveDocument
            layouts_coll = doc.Layouts
            layouts = []
            for layout in self._iter_layout_items(layouts_coll):
                name = layout.Name
                if name != "Model":
                    layouts.append(name)
            active = None
            try:
                active_layout = doc.ActiveLayout
                if active_layout is not None:
                    active = active_layout.Name
            except Exception:
                active = None
            return layouts, active
        except Exception as e:
            raise RuntimeError(f"Ошибка получения списка листов: {e}")

    def set_active_layout(self, name):
        """Переключить активный лист на заданный."""
        if self.helper is None:
            raise RuntimeError("AutoCAD не подключен")
        self._send_lisp_command(f'(c:SETACTIVELAYOUT "{name}")')
