"""AutoCAD helper utilities - LISP with result file"""

import time
import pythoncom
import os
import sys
from typing import List, Tuple, Callable
import comtypes.client
import winreg  # Добавим для чтения реестра


def get_base_path():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        # autocad_utils.py лежит в src/autocad_tasks/utils/, нужно подняться на 3 уровня
        path = os.path.abspath(__file__)
        path = os.path.dirname(path)  # utils
        path = os.path.dirname(path)  # autocad_tasks
        path = os.path.dirname(path)  # src
        path = os.path.dirname(path)  # корень проекта (RunPlot)
        return path


def get_available_autocad_progid():
    """Получить список всех зарегистрированных ProgID для AutoCAD из реестра."""
    available = []
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "") as key:
            i = 0
            while True:
                try:
                    name = winreg.EnumKey(key, i)
                    if name.startswith("AutoCAD.Application"):
                        available.append(name)
                    i += 1
                except OSError:
                    break
    except Exception as e:
        print(f"⚠️ Не удалось прочитать реестр: {e}")
    return available


class AutoCADHelper:
    def __init__(self):
        pythoncom.CoInitialize()
        self.base_path = get_base_path()

        print("🔍 Поиск доступных версий AutoCAD в реестре...")
        available_progid = get_available_autocad_progid()
        if available_progid:
            print(f"✅ Найдены зарегистрированные ProgID: {available_progid}")
        else:
            print("❌ В реестре не найдено ни одного ProgID AutoCAD!")
            print("   Возможно, AutoCAD не установлен или повреждён.")

        # Формируем список ProgID для подключения:
        # Сначала те, что найдены в реестре (в обратном порядке - от новых к старым),
        # затем универсальный fallback
        progids_to_try = []
        for progid in sorted(available_progid, reverse=True):
            if progid not in progids_to_try:
                progids_to_try.append(progid)

        # Добавляем универсальный ProgID в конец
        if "AutoCAD.Application" not in progids_to_try:
            progids_to_try.append("AutoCAD.Application")

        print(
            f"🚀 Попытка подключения. Список ProgID для проверки: {progids_to_try}")

        connected = False
        last_error = None

        for progid in progids_to_try:
            try:
                print(f"  → Пробуем ProgID: {progid} ...")
                self.acad = comtypes.client.GetActiveObject(progid)

                # Проверяем, что объект действительно живой
                _ = self.acad.Name
                _ = self.acad.Visible

                self.acad.Visible = True
                time.sleep(0.5)

                # Проверяем, открыт ли чертёж
                try:
                    doc_name = self.acad.ActiveDocument.Name
                    print(
                        f"  ✓ Успешно подключено к AutoCAD (ProgID: {progid})")
                    print(f"  ✓ Открыт чертёж: {doc_name}")
                except Exception:
                    print(f"  ⚠️ Подключено, но НЕ ОТКРЫТ ЧЕРТЁЖ!")
                    print(
                        f"  ⚠️ Пожалуйста, откройте любой чертёж в AutoCAD и повторите попытку.")
                    raise ConnectionError(
                        "В AutoCAD не открыт чертёж. Откройте чертёж и повторите.")

                connected = True
                break
            except Exception as e:
                last_error = e
                print(f"  ✗ Не удалось с {progid}: {e}")
                continue

        if not connected:
            error_msg = (
                f"\n\n❌ НЕ УДАЛОСЬ ПОДКЛЮЧИТЬСЯ К AUTOCAD!\n\n"
                f"Последняя ошибка: {last_error}\n\n"
                f"Возможные причины:\n"
                f"1. AutoCAD не запущен или не открыт чертёж\n"
                f"2. РАЗНЫЕ ПРАВА UAC: AutoCAD и PyCharm запущены с разными правами\n"
                f"   → РЕШЕНИЕ: запустите ОБА (и AutoCAD, и PyCharm) либо БЕЗ прав админа,\n"
                f"              либо ОБА с правами админа\n"
                f"3. В реестре не найден подходящий ProgID\n"
                f"4. AutoCAD завис или находится в состоянии загрузки\n"
            )
            raise ConnectionError(error_msg)

    def run_lisp_script(self, lisp_filename: str, command: str,
                        log_callback: Callable = None) -> Tuple[
        bool, List[str], List[str], str]:
        success_layouts = []
        error_layouts = []
        report_text = ""

        try:
            lisp_path = os.path.join(self.base_path, lisp_filename)
            results_file = os.path.join(os.environ.get('TEMP', 'C:\\Temp'),
                                        "acad_results.txt")

            if os.path.exists(results_file):
                try:
                    os.remove(results_file)
                except:
                    pass

            if not os.path.exists(lisp_path):
                if log_callback:
                    log_callback(f"  ❌ LISP файл не найден: {lisp_path}")
                return False, [], [], ""

            if log_callback:
                log_callback(f"  🚀 Запуск LISP скрипта {lisp_filename}...")

            lisp_path_fixed = lisp_path.replace('\\', '/')
            cmd = f'(load "{lisp_path_fixed}")\n{command}\n'
            self.acad.ActiveDocument.SendCommand(cmd)

            time.sleep(15)

            if os.path.exists(results_file):
                encodings = ['cp1251', 'utf-8', 'cp866', 'latin-1']
                for encoding in encodings:
                    try:
                        with open(results_file, 'r', encoding=encoding) as f:
                            report_text = f.read()
                        break
                    except:
                        continue

                if not report_text:
                    with open(results_file, 'rb') as f:
                        raw = f.read()
                        report_text = raw.decode('cp1251', errors='replace')

                if "УСПЕШНЫЕ ЛИСТЫ" in report_text or "Успешные листы" in report_text:
                    in_success = False
                    in_errors = False

                    for line in report_text.split('\n'):
                        line = line.strip()
                        if "УСПЕШНЫЕ ЛИСТЫ" in line or "Успешные листы" in line:
                            in_success = True
                            in_errors = False
                        elif "ЛИСТЫ С ОШИБКАМИ" in line or "Ошибки" in line:
                            in_success = False
                            in_errors = True
                        elif line.startswith('•') or line.startswith('-'):
                            item = line.replace('•', '').replace('-',
                                                                 '').strip()
                            if item and item != "Model" and "---" not in item:
                                if in_success:
                                    success_layouts.append(item)
                                elif in_errors:
                                    error_layouts.append(item)

                if log_callback:
                    if success_layouts:
                        log_callback(
                            f"  📊 Найдено успешных листов: {len(success_layouts)}")
                    if error_layouts:
                        log_callback(
                            f"  ⚠️ Найдено листов с ошибками: {len(error_layouts)}")

            if not report_text and log_callback:
                log_callback(
                    f"  ✅ Команда выполнена (подробности в AutoCAD, F2)")

            return True, success_layouts, error_layouts, report_text

        except Exception as e:
            if log_callback:
                log_callback(f"  ❌ Ошибка: {e}")
            return False, [], [], ""

    def __del__(self):
        try:
            pythoncom.CoUninitialize()
        except:
            pass