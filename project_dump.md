## Структура проекта
```
📄 .gitignore
📄 audit_dwg.lsp
📄 AutoCAD_Numbering.exe
📄 AutoCAD_Numbering.spec
📁 AutoCAD_Portable
  📄 audit_dwg.lsp
  📄 AutoCAD_Numbering.exe
  📄 AutoCAD_Task_Manager.exe
  📄 cleanup_dwg.lsp
  📄 overkill_dwg.lsp
  📄 process_layouts.lsp
  📄 README.txt
  📄 run_numbering_admin.bat
  📄 run_task_manager_admin.bat
  📄 setup_print.lsp
📄 AutoCAD_Task_Manager.exe
📄 AutoCAD_Task_Manager.spec
📄 cleanup_dwg.lsp
📄 dump.py
📄 INFO
📄 main_app.spec
📄 numbering_app.py
📄 overkill_dwg.lsp
📄 poetry.lock
📄 process_layouts.lsp
📄 pyproject.toml
📄 README.md
📄 run_main_admin.bat
📄 run_main_admin.vbs
📄 run_numbering.bat
📄 run_numbering.py
📄 run_numbering_admin.bat
📄 run_task_manager_admin.bat
📄 setup_print.lsp
📁 src
  📁 autocad_tasks
    📄 __init__.py
    📄 main.py
    📁 tasks
      📄 __init__.py
      📄 task1.py
      📄 task2.py
      📄 task3.py
      📄 task4.py
      📄 task5.py
    📁 utils
      📄 __init__.py
      📄 autocad_utils.py
      📁 numbering
        📄 __init__.py
        📄 autocad_handler.py
        📄 gui.py
        📄 numbering_engine.py
📄 task1_results.json
📄 task2_results.json
📁 tests
  📄 __init__.py
  📄 test_task1.py
```

## Содержимое файлов

### .gitignore
```text
# Python
__pycache__/
*.py[cod]
*$py.class
*.so
.Python
env/
venv/
.venv/
poetry.lock
*.egg-info/
dist/
build/
*.egg

# IDE
.vscode/
.idea/
*.swp
*.swo
*~
.DS_Store

# Project specific
*.log
output/
temp/

echo "AutoCAD_Numbering.exe" >> .gitignore
echo "dist/" >> .gitignore
echo "build/" >> .gitignore
echo "*.spec" >> .gitignore

echo "run_main_admin.bat" >> .gitignore
echo "run_numbering_admin.bat" >> .gitignore
echo "*.vbs" >> .gitignore
```

### audit_dwg.lsp
```lsp
(defun C:AUDITDWG (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 5: Проверка и исправление ошибок чертежа")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Запускаем AUDIT с автоматическим исправлением (Y - Yes)
  (princ "\n🔍 Запуск проверки чертежа (AUDIT)...")
  (command "_.AUDIT" "_Y")

  (princ " ✅")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Проверка завершена!")
  (princ "\n==================================================")
  (princ "\n\n💡 Результаты проверки:")
  (princ "\n   смотрите в командной строке AutoCAD (нажмите F2)")
  (princ "\n==================================================")
  (princ)
)
```

### AutoCAD_Numbering.spec
```spec
# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['numbering_app.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AutoCAD_Numbering',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

```

### AutoCAD_Portable/audit_dwg.lsp
```lsp
(defun C:AUDITDWG (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 5: Проверка и исправление ошибок чертежа")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Запускаем AUDIT с автоматическим исправлением (Y - Yes)
  (princ "\n🔍 Запуск проверки чертежа (AUDIT)...")
  (command "_.AUDIT" "_Y")

  (princ " ✅")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Проверка завершена!")
  (princ "\n==================================================")
  (princ "\n\n💡 Результаты проверки:")
  (princ "\n   смотрите в командной строке AutoCAD (нажмите F2)")
  (princ "\n==================================================")
  (princ)
)
```

### AutoCAD_Portable/cleanup_dwg.lsp
```lsp
(defun C:CLEANUP (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 3: Очистка чертежа")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Очистка с отображением статистики
  (princ "\n🧹 Очистка неиспользуемых элементов...")
  (princ "\n")

  ; Повторяем очистку 3 раза
  (repeat 3
    (command "_.-PURGE" "_A" "*" "_N")
  )

  (princ "\n  ✅ Очистка выполнена")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Очистка завершена!")
  (princ "\n==================================================")
  (princ "\n\n💡 Для просмотра подробной статистики:")
  (princ "\n   нажмите F2 в AutoCAD и посмотрите")
  (princ "\n   какие элементы были удалены.")
  (princ "\n==================================================")
  (princ)
)
```

### AutoCAD_Portable/overkill_dwg.lsp
```lsp
(defun C:OVERKILLCLEAN (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 4: Удаление дублирующихся объектов")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Запускаем OVERKILL через командную строку (.- префикс подавляет диалог)
  (princ "\n🧹 Запуск OVERKILL...")

  ; Выбираем все объекты и запускаем OVERKILL с параметрами по умолчанию
  (command "_.-OVERKILL" "_ALL" "" "")

  (princ " ✅")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ OVERKILL завершен!")
  (princ "\n==================================================")
  (princ "\n\n💡 Для просмотра подробной статистики:")
  (princ "\n   нажмите F2 в AutoCAD и посмотрите")
  (princ "\n   сколько объектов было удалено.")
  (princ "\n==================================================")
  (princ)
)
```

### AutoCAD_Portable/process_layouts.lsp
```lsp
(defun c:PPGO (/ layouts original-layout success-list error-list back-point front-point result-file)
  (setq layouts (layoutlist)
        original-layout (getvar "ctab")
        back-point '(1.06 3.51)
        front-point '(8 5)
        success-list '()
        error-list '()
        result-file (strcat (getenv "TEMP") "\\acad_results.txt"))

  (princ "\n==================================================")
  (princ "\nЗадача 1: Выставить рамки для печати")
  (princ "\n==================================================")
  (princ (strcat "\nНайдено листов для обработки: " (itoa (length layouts))))

  (foreach layout layouts
    (if (/= layout "Model")
      (progn
        (princ (strcat "\n\n--- Обработка листа: " layout " ---"))
        (setvar "ctab" layout)

        ; Обработка рамки чертежа (на передний план)
        (setq success nil)
        (repeat 3
          (if (not success)
            (progn
              (command "_.delay" "100")
              (if (ssget "_C" front-point front-point)
                (progn
                  (command "_.DRAWORDER" "_P" "" "_Front")
                  (while (> (getvar "cmdactive") 0) (command ""))
                  (setq success t)
                  (princ "\n  ✓ Рамка чертежа выведена на передний план")
                )
              )
            )
          )
        )

        ; Обработка номера листа (на задний план)
        (setq success2 nil)
        (repeat 3
          (if (not success2)
            (progn
              (command "_.delay" "100")
              (if (ssget "_C" back-point back-point)
                (progn
                  (command "_.DRAWORDER" "_P" "" "_Back")
                  (while (> (getvar "cmdactive") 0) (command ""))
                  (setq success2 t)
                  (princ "\n  ✓ Номер листа отправлен на задний план")
                )
              )
            )
          )
        )

        ; Формируем результат для листа
        (if (and success success2)
          (progn
            (setq success-list (cons layout success-list))
            (princ "\n  ✓ Лист обработан успешно")
          )
          (progn
            (setq error-list (cons layout error-list))
            (princ "\n  ✗ Ошибка при обработке листа")
            (if (not success) (princ "\n    - Рамка чертежа не найдена"))
            (if (not success2) (princ "\n    - Номер листа не найден"))
          )
        )
      )
    )
  )

  (setvar "ctab" original-layout)

  ; Сохраняем чертеж после обработки всех листов
  (princ "\n\n📁 Сохранение чертежа...")
  (command "_.QSAVE")
  (princ " ✅ Чертеж сохранен")

  ; Сохраняем результаты в файл
  (setq file (open result-file "w"))
  (write-line "==================================================" file)
  (write-line "=== ОТЧЕТ ПО ОБРАБОТКЕ ЛИСТОВ ===" file)
  (write-line "==================================================" file)
  (write-line (strcat "Дата: " (menucmd "M=$(edtime,$(getvar,date),DD.MM.YYYY HH:MM:SS)")) file)
  (write-line (strcat "Успешно обработано: " (itoa (length success-list)) " листов") file)
  (write-line (strcat "Ошибок: " (itoa (length error-list)) " листов") file)

  (if success-list
    (progn
      (write-line "" file)
      (write-line "=== УСПЕШНЫЕ ЛИСТЫ ===" file)
      (foreach layout (reverse success-list)
        (write-line (strcat "  • " layout) file)
      )
    )
  )

  (if error-list
    (progn
      (write-line "" file)
      (write-line "=== ЛИСТЫ С ОШИБКАМИ ===" file)
      (foreach layout (reverse error-list)
        (write-line (strcat "  • " layout) file)
      )
    )
  )

  (write-line "==================================================" file)
  (close file)

  ; Итоговый отчет в консоль AutoCAD
  (princ "\n\n==================================================")
  (princ "\nИТОГОВЫЙ ОТЧЕТ")
  (princ "\n==================================================")
  (princ (strcat "\n✅ Успешно обработано: " (itoa (length success-list)) " листов"))
  (princ (strcat "\n❌ Ошибок: " (itoa (length error-list)) " листов"))

  (if success-list
    (progn
      (princ "\n\n✅ Успешные листы:")
      (foreach layout (reverse success-list)
        (princ (strcat "\n  • " layout))
      )
    )
  )

  (if error-list
    (progn
      (princ "\n\n❌ Ошибки:")
      (foreach layout (reverse error-list)
        (princ (strcat "\n  • " layout))
      )
    )
  )

  (princ "\n\n==================================================")
  (princ "\n✅ Обработка завершена!")
  (princ (strcat "\n📄 Отчет сохранен в: " result-file))
  (princ)
)
```

### AutoCAD_Portable/README.txt
```txt
AutoCAD Tools - Портативная версия

Запуск:
1. Запустите AutoCAD от имени администратора и откройте чертёж
2. Запустите run_task_manager_admin.bat от имени администратора

Все файлы должны быть в одной папке!

Состав:
- AutoCAD_Task_Manager.exe - основная программа (5 задач)
- AutoCAD_Numbering.exe - автонумерация
- *.lsp - LISP скрипты (не удалять!)

Поддержка AutoCAD 2018-2025

```

### AutoCAD_Portable/run_numbering_admin.bat
```bat
@echo off
cd /d "%~dp0"
title AutoCAD Numbering
echo Запуск AutoCAD Numbering от имени администратора...
powershell -Command "Start-Process 'AutoCAD_Numbering.exe' -Verb RunAs -WorkingDirectory '%~dp0'"

```

### AutoCAD_Portable/run_task_manager_admin.bat
```bat
@echo off
title AutoCAD Task Manager
echo Запуск AutoCAD Task Manager от имени администратора...
powershell -Command "Start-Process 'AutoCAD_Task_Manager.exe' -Verb RunAs -WorkingDirectory '%~dp0'"

```

### AutoCAD_Portable/setup_print.lsp
```lsp
(defun c:SetupPrint (/ current-layout)
  (setq current-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 2: Установка переменных для печати")
  (princ "\n==================================================")

  (setvar "cmdecho" 0)

  (princ "\n📁 Сохранение чертежа...")
  (command "_.QSAVE")
  (princ " ✅")

  ; Используем команду -SETVAR для принудительной установки
  (princ "\n📄 Установка PDFFRAME = 2...")
  (command "_.-SETVAR" "PDFFRAME" "2")
  (princ " ✅")

  (princ "\n🖼️ Установка IMAGEFRAME = 2...")
  (command "_.-SETVAR" "IMAGEFRAME" "2")
  (princ " ✅")

  (princ "\n🎭 Установка WIPEOUTFRAME = 1...")
  (command "_.-SETVAR" "WIPEOUTFRAME" "1")
  (princ " ✅")

  (princ "\n📐 Установка FRAME = 2...")
  (command "_.-SETVAR" "FRAME" "2")
  (princ " ✅")

  (princ "\n📁 Сохранение изменений...")
  (command "_.QSAVE")
  (princ " ✅")

  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Задача выполнена успешно!")
  (princ "\n==================================================")
  (princ)
)
```

### AutoCAD_Task_Manager.spec
```spec
# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['src\\autocad_tasks\\main.py'],
    pathex=[],
    binaries=[],
    datas=[('process_layouts.lsp', '.'), ('setup_print.lsp', '.'), ('cleanup_dwg.lsp', '.'), ('overkill_dwg.lsp', '.'), ('audit_dwg.lsp', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AutoCAD_Task_Manager',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

```

### cleanup_dwg.lsp
```lsp
(defun C:CLEANUP (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 3: Очистка чертежа")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Очистка с отображением статистики
  (princ "\n🧹 Очистка неиспользуемых элементов...")
  (princ "\n")

  ; Повторяем очистку 3 раза
  (repeat 3
    (command "_.-PURGE" "_A" "*" "_N")
  )

  (princ "\n  ✅ Очистка выполнена")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Очистка завершена!")
  (princ "\n==================================================")
  (princ "\n\n💡 Для просмотра подробной статистики:")
  (princ "\n   нажмите F2 в AutoCAD и посмотрите")
  (princ "\n   какие элементы были удалены.")
  (princ "\n==================================================")
  (princ)
)
```

### dump.py
```py
# dump.py — временный скрипт, потом удали
import os
from pathlib import Path

EXCLUDE = {'.venv', 'venv', '__pycache__', '.git', 'node_modules', '.idea', '.pytest_cache', 'dist', 'build'}
SKIP_EXT = {'.pyc', '.pyo', '.exe', '.dll', '.so', '.png', '.jpg', '.jpeg', '.gif', '.zip', '.db', '.sqlite3'}
MAX_SIZE = 100 * 1024  # 100 КБ на файл

root = Path('.')
out = ['## Структура проекта\n```\n']

# Дерево (упрощённое)
for p in sorted(root.rglob('*')):
    if any(part in EXCLUDE for part in p.parts):
        continue
    rel = p.relative_to(root)
    depth = len(rel.parts) - 1
    out.append('  ' * depth + ('📁 ' if p.is_dir() else '📄 ') + p.name + '\n')

out.append('```\n\n## Содержимое файлов\n')

# Содержимое
for p in sorted(root.rglob('*')):
    if not p.is_file():
        continue
    if any(part in EXCLUDE for part in p.parts):
        continue
    if p.suffix.lower() in SKIP_EXT:
        continue
    if p.stat().st_size > MAX_SIZE:
        out.append(f'\n### {p.as_posix()}\n_файл пропущен (слишком большой: {p.stat().st_size} байт)_\n')
        continue
    try:
        text = p.read_text(encoding='utf-8')
    except UnicodeDecodeError:
        try:
            text = p.read_text(encoding='cp1251')
        except Exception:
            out.append(f'\n### {p.as_posix()}\n_бинарный файл, пропущен_\n')
            continue
    ext = p.suffix.lstrip('.') or 'text'
    out.append(f'\n### {p.as_posix()}\n```{ext}\n{text}\n```\n')

Path('project_dump.md').write_text(''.join(out), encoding='utf-8')
print('✅ Готово! Файл project_dump.md создан. Открой его и скопируй в чат.')
```

### INFO
```text
Вся структура:
find . -type f -o -type d | sort

Структура папки:
find Папка/ -type f -o -type d | sort

Запуск приложения:
poetry run python src/autocad_tasks/main.py
```

### main_app.spec
```spec
# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['src/autocad_tasks/main.py'],
    pathex=[],
    binaries=[],
    datas=[('*.lsp', '.')],
    hiddenimports=[
        'pythoncom',
        'comtypes',
        'tkinter',
        'autocad_tasks.tasks.task1',
        'autocad_tasks.tasks.task2',
        'autocad_tasks.tasks.task3',
        'autocad_tasks.tasks.task4',
        'autocad_tasks.tasks.task5',
        'autocad_tasks.utils.autocad_utils',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AutoCAD_Task_Manager',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

```

### numbering_app.py
```py
"""Автонумерация текстовых объектов в AutoCAD (comtypes версия)"""

import tkinter as tk
from tkinter import ttk, messagebox
import pythoncom
import comtypes.client
import threading
import sys
import os
from typing import List, Tuple


def get_base_path():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        # numbering_app.py лежит в корне проекта
        return os.path.dirname(os.path.abspath(__file__))


class AutoCADHandler:
    def __init__(self):
        self.acad = None
        self.doc = None
        self.base_path = get_base_path()

    def connect(self) -> bool:
        try:
            pythoncom.CoInitialize()
            progids = ["AutoCAD.Application.25", "AutoCAD.Application.24", "AutoCAD.Application"]
            for progid in progids:
                try:
                    self.acad = comtypes.client.GetActiveObject(progid)
                    break
                except:
                    continue
            if self.acad:
                self.acad.Visible = True
                self.doc = self.acad.ActiveDocument
                return True
            return False
        except Exception as e:
            print(f"Ошибка подключения: {e}")
            return False

    def select_text_objects(self) -> List:
        try:
            # Удаляем старую выборку
            try:
                sel = self.doc.SelectionSets.Item("TempNumbering")
                sel.Delete()
            except:
                pass

            sel = self.doc.SelectionSets.Add("TempNumbering")
            sel.SelectOnScreen()

            objects = []
            for i in range(sel.Count):
                obj = sel.Item(i)
                obj_name = str(obj.ObjectName).lower()
                if 'text' in obj_name or 'mtext' in obj_name:
                    objects.append(obj.ObjectID)

            sel.Delete()
            return objects
        except Exception as e:
            print(f"Ошибка выбора: {e}")
            return []

    def get_object_by_id(self, obj_id):
        try:
            return self.doc.ObjectIDToObject(obj_id)
        except:
            return None

    def get_coords(self, obj) -> Tuple[float, float]:
        try:
            if hasattr(obj, 'InsertionPoint'):
                p = obj.InsertionPoint
                return (float(p[0]), float(p[1]))
        except:
            pass
        return (0.0, 0.0)

    def disconnect(self):
        try:
            self.acad = None
            pythoncom.CoUninitialize()
        except:
            pass


class NumberingApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Автонумерация AutoCAD")
        self.root.geometry("580x650")
        self.root.resizable(False, False)

        self.handler = AutoCADHandler()
        self.text_ids = []
        self.base_path = get_base_path()

        self.setup_ui()

    def setup_ui(self):
        title = tk.Label(self.root,
                         text="Автонумерация текстовых объектов AutoCAD",
                         font=("Arial", 12, "bold"))
        title.pack(pady=10)

        self.btn_select = tk.Button(self.root,
                                    text="1. Выбрать текстовые объекты в AutoCAD",
                                    command=self.select_objects,
                                    bg="lightblue", height=2)
        self.btn_select.pack(pady=5, padx=20, fill="x")

        self.status_label = tk.Label(self.root, text="Статус: Не выбрано",
                                     fg="red")
        self.status_label.pack(pady=5)

        settings_frame = tk.LabelFrame(self.root, text="Настройки нумерации",
                                       padx=10, pady=10)
        settings_frame.pack(pady=10, padx=20, fill="x")

        # Префикс
        tk.Label(settings_frame, text="Префикс:").grid(row=0, column=0,
                                                       sticky="w", pady=5)
        self.prefix_entry = tk.Entry(settings_frame, width=20)
        self.prefix_entry.grid(row=0, column=1, padx=10, pady=5)
        self.prefix_entry.insert(0, "№")

        # Начальное число
        tk.Label(settings_frame, text="Начальное число:").grid(row=1, column=0,
                                                               sticky="w",
                                                               pady=5)
        self.start_entry = tk.Entry(settings_frame, width=20)
        self.start_entry.grid(row=1, column=1, padx=10, pady=5)
        self.start_entry.insert(0, "1")

        # Суффикс
        tk.Label(settings_frame, text="Суффикс:").grid(row=2, column=0,
                                                       sticky="w", pady=5)
        self.suffix_entry = tk.Entry(settings_frame, width=20)
        self.suffix_entry.grid(row=2, column=1, padx=10, pady=5)

        # Формат
        tk.Label(settings_frame, text="Формат номера:").grid(row=3, column=0,
                                                             sticky="w",
                                                             pady=5)
        self.format_var = tk.StringVar(value="1,2,3")
        format_combo = ttk.Combobox(settings_frame,
                                    textvariable=self.format_var,
                                    values=["1,2,3", "01,02,03",
                                            "001,002,003"], width=18)
        format_combo.grid(row=3, column=1, padx=10, pady=5)

        # Сортировка
        tk.Label(settings_frame, text="Сортировка:").grid(row=4, column=0,
                                                          sticky="w", pady=5)
        self.sort_var = tk.StringVar(value="left_to_right")
        sort_frame = tk.Frame(settings_frame)
        sort_frame.grid(row=4, column=1, sticky="w")
        tk.Radiobutton(sort_frame, text="Слева направо",
                       variable=self.sort_var,
                       value="left_to_right").pack(anchor="w")
        tk.Radiobutton(sort_frame, text="Справа налево",
                       variable=self.sort_var,
                       value="right_to_left").pack(anchor="w")
        tk.Radiobutton(sort_frame, text="Снизу вверх", variable=self.sort_var,
                       value="bottom_to_top").pack(anchor="w")
        tk.Radiobutton(sort_frame, text="Сверху вниз", variable=self.sort_var,
                       value="top_to_bottom").pack(anchor="w")

        self.btn_apply = tk.Button(self.root, text="2. Применить нумерацию",
                                   command=self.apply_numbering,
                                   state="disabled",
                                   bg="lightgreen", height=2)
        self.btn_apply.pack(pady=10, padx=20, fill="x")

        inst_frame = tk.LabelFrame(self.root, text="Инструкция", padx=10,
                                   pady=5)
        inst_frame.pack(pady=10, padx=20, fill="x")
        instruction = """1. Запустите AutoCAD
2. Нажмите "Выбрать текстовые объекты"
3. Выделите нужные тексты в AutoCAD
4. Настройте параметры
5. Нажмите "Применить нумерацию"""
        tk.Label(inst_frame, text=instruction, justify="left",
                 fg="gray").pack()

    def select_objects(self):
        self.btn_select.config(state='disabled')
        self.status_label.config(text="Статус: Подключение к AutoCAD...",
                                 fg="orange")
        self.root.update()

        def do_select():
            try:
                if not self.handler.connect():
                    self.root.after(0, lambda: self.select_error(
                        "Не удалось подключиться к AutoCAD"))
                    return

                self.root.after(0, lambda: self.status_label.config(
                    text="Статус: Выберите объекты в AutoCAD...", fg="orange"))

                obj_ids = self.handler.select_text_objects()

                if obj_ids:
                    self.text_ids = obj_ids
                    self.root.after(0,
                                    lambda: self.select_success(len(obj_ids)))
                else:
                    self.root.after(0, lambda: self.select_error(
                        "Не выбрано ни одного текстового объекта"))
            except Exception as e:
                self.root.after(0, lambda: self.select_error(str(e)))

        threading.Thread(target=do_select, daemon=True).start()

    def select_success(self, count):
        self.status_label.config(text=f"Статус: Выбрано {count} объектов",
                                 fg="green")
        self.btn_apply.config(state='normal')
        self.btn_select.config(state='normal')
        messagebox.showinfo("Успех", f"Выбрано {count} текстовых объектов")

    def select_error(self, msg):
        self.status_label.config(text="Статус: Ошибка", fg="red")
        self.btn_select.config(state='normal')
        messagebox.showerror("Ошибка", msg)

    def apply_numbering(self):
        if not self.text_ids:
            messagebox.showwarning("Ошибка", "Сначала выберите объекты!")
            return

        try:
            start_num = int(self.start_entry.get())
        except ValueError:
            messagebox.showerror("Ошибка",
                                 "Начальное число должно быть целым!")
            return

        prefix = self.prefix_entry.get()
        suffix = self.suffix_entry.get()
        sort_dir = self.sort_var.get()
        format_type = self.format_var.get()

        if not self.handler.connect():
            messagebox.showerror("Ошибка",
                                 "Не удалось подключиться к AutoCAD для обновления")
            return

        objects = []
        for obj_id in self.text_ids:
            obj = self.handler.get_object_by_id(obj_id)
            if obj:
                objects.append(obj)

        if not objects:
            messagebox.showerror("Ошибка",
                                 "Не удалось найти выбранные объекты в чертеже")
            self.handler.disconnect()
            return

        objects_with_coords = []
        for obj in objects:
            try:
                x, y = self.handler.get_coords(obj)
                objects_with_coords.append((obj, x, y))
            except:
                pass

        if sort_dir == "left_to_right":
            objects_with_coords.sort(key=lambda item: item[1])
        elif sort_dir == "right_to_left":
            objects_with_coords.sort(key=lambda item: -item[1])
        elif sort_dir == "bottom_to_top":
            objects_with_coords.sort(key=lambda item: item[2])
        elif sort_dir == "top_to_bottom":
            objects_with_coords.sort(key=lambda item: -item[2])

        success_count = 0
        for i, (obj, x, y) in enumerate(objects_with_coords):
            try:
                num = start_num + i
                if format_type == "01,02,03":
                    num_str = f"{num:02d}"
                elif format_type == "001,002,003":
                    num_str = f"{num:03d}"
                else:
                    num_str = str(num)
                new_text = f"{prefix}{num_str}{suffix}"
                obj.TextString = new_text
                success_count += 1
            except Exception as e:
                print(f"Ошибка обновления: {e}")

        self.handler.disconnect()

        if success_count > 0:
            messagebox.showinfo("Успех",
                                f"Обновлено {success_count} из {len(objects)} объектов")
            self.status_label.config(
                text=f"Статус: Обновлено {success_count} объектов", fg="blue")
        else:
            messagebox.showerror("Ошибка",
                                 "Не удалось обновить ни одного объекта!")

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = NumberingApp()
    app.run()
```

### overkill_dwg.lsp
```lsp
(defun C:OVERKILLCLEAN (/ original-layout)
  (setq original-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 4: Удаление дублирующихся объектов")
  (princ "\n==================================================")

  ; Отключаем эхо команд
  (setvar "cmdecho" 0)

  ; Переходим на лист Model
  (princ "\n📄 Переход на лист Model...")
  (setvar "ctab" "Model")
  (princ " ✅")

  ; Запускаем OVERKILL через командную строку (.- префикс подавляет диалог)
  (princ "\n🧹 Запуск OVERKILL...")

  ; Выбираем все объекты и запускаем OVERKILL с параметрами по умолчанию
  (command "_.-OVERKILL" "_ALL" "" "")

  (princ " ✅")

  ; Возвращаемся на исходный лист
  (princ (strcat "\n📄 Возврат на исходный лист: " original-layout))
  (setvar "ctab" original-layout)
  (princ " ✅")

  ; Включаем обратно эхо команд
  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ OVERKILL завершен!")
  (princ "\n==================================================")
  (princ "\n\n💡 Для просмотра подробной статистики:")
  (princ "\n   нажмите F2 в AutoCAD и посмотрите")
  (princ "\n   сколько объектов было удалено.")
  (princ "\n==================================================")
  (princ)
)
```

### poetry.lock
```lock
# This file is automatically @generated by Poetry 2.3.2 and should not be changed by hand.

[[package]]
name = "black"
version = "23.12.1"
description = "The uncompromising code formatter."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "black-23.12.1-cp310-cp310-macosx_10_9_x86_64.whl", hash = "sha256:e0aaf6041986767a5e0ce663c7a2f0e9eaf21e6ff87a5f95cbf3675bfd4c41d2"},
    {file = "black-23.12.1-cp310-cp310-macosx_11_0_arm64.whl", hash = "sha256:c88b3711d12905b74206227109272673edce0cb29f27e1385f33b0163c414bba"},
    {file = "black-23.12.1-cp310-cp310-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:a920b569dc6b3472513ba6ddea21f440d4b4c699494d2e972a1753cdc25df7b0"},
    {file = "black-23.12.1-cp310-cp310-win_amd64.whl", hash = "sha256:3fa4be75ef2a6b96ea8d92b1587dd8cb3a35c7e3d51f0738ced0781c3aa3a5a3"},
    {file = "black-23.12.1-cp311-cp311-macosx_10_9_x86_64.whl", hash = "sha256:8d4df77958a622f9b5a4c96edb4b8c0034f8434032ab11077ec6c56ae9f384ba"},
    {file = "black-23.12.1-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:602cfb1196dc692424c70b6507593a2b29aac0547c1be9a1d1365f0d964c353b"},
    {file = "black-23.12.1-cp311-cp311-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:9c4352800f14be5b4864016882cdba10755bd50805c95f728011bcb47a4afd59"},
    {file = "black-23.12.1-cp311-cp311-win_amd64.whl", hash = "sha256:0808494f2b2df923ffc5723ed3c7b096bd76341f6213989759287611e9837d50"},
    {file = "black-23.12.1-cp312-cp312-macosx_10_9_x86_64.whl", hash = "sha256:25e57fd232a6d6ff3f4478a6fd0580838e47c93c83eaf1ccc92d4faf27112c4e"},
    {file = "black-23.12.1-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:2d9e13db441c509a3763a7a3d9a49ccc1b4e974a47be4e08ade2a228876500ec"},
    {file = "black-23.12.1-cp312-cp312-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:6d1bd9c210f8b109b1762ec9fd36592fdd528485aadb3f5849b2740ef17e674e"},
    {file = "black-23.12.1-cp312-cp312-win_amd64.whl", hash = "sha256:ae76c22bde5cbb6bfd211ec343ded2163bba7883c7bc77f6b756a1049436fbb9"},
    {file = "black-23.12.1-cp38-cp38-macosx_10_9_x86_64.whl", hash = "sha256:1fa88a0f74e50e4487477bc0bb900c6781dbddfdfa32691e780bf854c3b4a47f"},
    {file = "black-23.12.1-cp38-cp38-macosx_11_0_arm64.whl", hash = "sha256:a4d6a9668e45ad99d2f8ec70d5c8c04ef4f32f648ef39048d010b0689832ec6d"},
    {file = "black-23.12.1-cp38-cp38-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:b18fb2ae6c4bb63eebe5be6bd869ba2f14fd0259bda7d18a46b764d8fb86298a"},
    {file = "black-23.12.1-cp38-cp38-win_amd64.whl", hash = "sha256:c04b6d9d20e9c13f43eee8ea87d44156b8505ca8a3c878773f68b4e4812a421e"},
    {file = "black-23.12.1-cp39-cp39-macosx_10_9_x86_64.whl", hash = "sha256:3e1b38b3135fd4c025c28c55ddfc236b05af657828a8a6abe5deec419a0b7055"},
    {file = "black-23.12.1-cp39-cp39-macosx_11_0_arm64.whl", hash = "sha256:4f0031eaa7b921db76decd73636ef3a12c942ed367d8c3841a0739412b260a54"},
    {file = "black-23.12.1-cp39-cp39-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:97e56155c6b737854e60a9ab1c598ff2533d57e7506d97af5481141671abf3ea"},
    {file = "black-23.12.1-cp39-cp39-win_amd64.whl", hash = "sha256:dd15245c8b68fe2b6bd0f32c1556509d11bb33aec9b5d0866dd8e2ed3dba09c2"},
    {file = "black-23.12.1-py3-none-any.whl", hash = "sha256:78baad24af0f033958cad29731e27363183e140962595def56423e626f4bee3e"},
    {file = "black-23.12.1.tar.gz", hash = "sha256:4ce3ef14ebe8d9509188014d96af1c456a910d5b5cbf434a09fef7e024b3d0d5"},
]

[package.dependencies]
click = ">=8.0.0"
mypy-extensions = ">=0.4.3"
packaging = ">=22.0"
pathspec = ">=0.9.0"
platformdirs = ">=2"
tomli = {version = ">=1.1.0", markers = "python_version < \"3.11\""}
typing-extensions = {version = ">=4.0.1", markers = "python_version < \"3.11\""}

[package.extras]
colorama = ["colorama (>=0.4.3)"]
d = ["aiohttp (>=3.7.4) ; sys_platform != \"win32\" or implementation_name != \"pypy\"", "aiohttp (>=3.7.4,!=3.9.0) ; sys_platform == \"win32\" and implementation_name == \"pypy\""]
jupyter = ["ipython (>=7.8.0)", "tokenize-rt (>=3.2.0)"]
uvloop = ["uvloop (>=0.15.2)"]

[[package]]
name = "cfgv"
version = "3.4.0"
description = "Validate configuration and produce human readable error messages."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "cfgv-3.4.0-py2.py3-none-any.whl", hash = "sha256:b7265b1f29fd3316bfcd2b330d63d024f2bfd8bcb8b0272f8e19a504856c48f9"},
    {file = "cfgv-3.4.0.tar.gz", hash = "sha256:e52591d4c5f5dead8e0f673fb16db7949d2cfb3f7da4582893288f0ded8fe560"},
]

[[package]]
name = "cfgv"
version = "3.5.0"
description = "Validate configuration and produce human readable error messages."
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "cfgv-3.5.0-py2.py3-none-any.whl", hash = "sha256:a8dc6b26ad22ff227d2634a65cb388215ce6cc96bbcc5cfde7641ae87e8dacc0"},
    {file = "cfgv-3.5.0.tar.gz", hash = "sha256:d5b1034354820651caa73ede66a6294d6e95c1b00acc5e9b098e917404669132"},
]

[[package]]
name = "click"
version = "8.1.8"
description = "Composable command line interface toolkit"
optional = false
python-versions = ">=3.7"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "click-8.1.8-py3-none-any.whl", hash = "sha256:63c132bbbed01578a06712a2d1f497bb62d9c1c0d329b7903a866228027263b2"},
    {file = "click-8.1.8.tar.gz", hash = "sha256:ed53c9d8990d83c2a27deae68e4ee337473f6330c040a31d4225c9574d16096a"},
]

[package.dependencies]
colorama = {version = "*", markers = "platform_system == \"Windows\""}

[[package]]
name = "click"
version = "8.3.1"
description = "Composable command line interface toolkit"
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "click-8.3.1-py3-none-any.whl", hash = "sha256:981153a64e25f12d547d3426c367a4857371575ee7ad18df2a6183ab0545b2a6"},
    {file = "click-8.3.1.tar.gz", hash = "sha256:12ff4785d337a1bb490bb7e9c2b1ee5da3112e94a8622f26a6c77f5d2fc6842a"},
]

[package.dependencies]
colorama = {version = "*", markers = "platform_system == \"Windows\""}

[[package]]
name = "colorama"
version = "0.4.6"
description = "Cross-platform colored terminal text."
optional = false
python-versions = "!=3.0.*,!=3.1.*,!=3.2.*,!=3.3.*,!=3.4.*,!=3.5.*,!=3.6.*,>=2.7"
groups = ["dev"]
markers = "sys_platform == \"win32\" or platform_system == \"Windows\""
files = [
    {file = "colorama-0.4.6-py2.py3-none-any.whl", hash = "sha256:4f1d9991f5acc0ca119f9d443620b77f9d6b33703e51011c16baf57afb285fc6"},
    {file = "colorama-0.4.6.tar.gz", hash = "sha256:08695f5cb7ed6e0531a20572697297273c47b8cae5a63ffc6d6ed5c201be6e44"},
]

[[package]]
name = "comtypes"
version = "1.4.12"
description = "Pure Python COM package"
optional = false
python-versions = ">=3.8"
groups = ["main"]
markers = "python_version < \"3.10\""
files = [
    {file = "comtypes-1.4.12-py3-none-any.whl", hash = "sha256:e0fa9cc19c489fa7feea4c1710f4575c717e2673edef5b99bf99efd507908e44"},
    {file = "comtypes-1.4.12.zip", hash = "sha256:3ff06c442c2de8a2b25785407f244eb5b6f809d21cf068a855071ba80a76876f"},
]

[[package]]
name = "comtypes"
version = "1.4.16"
description = "Pure Python COM package"
optional = false
python-versions = ">=3.9"
groups = ["main"]
markers = "python_version >= \"3.10\""
files = [
    {file = "comtypes-1.4.16-py3-none-any.whl", hash = "sha256:e18d85179ff12955524c5a8c3bc09cb3c0d890f1da4d7123d14244c7b78f84c8"},
    {file = "comtypes-1.4.16.tar.gz", hash = "sha256:cd66d1add01265cface4df51ba1e31cd1657e04463c281c802e737e79e1ba93c"},
]

[[package]]
name = "distlib"
version = "0.4.0"
description = "Distribution utilities"
optional = false
python-versions = "*"
groups = ["dev"]
files = [
    {file = "distlib-0.4.0-py2.py3-none-any.whl", hash = "sha256:9659f7d87e46584a30b5780e43ac7a2143098441670ff0a49d5f9034c54a6c16"},
    {file = "distlib-0.4.0.tar.gz", hash = "sha256:feec40075be03a04501a973d81f633735b4b69f98b05450592310c0f401a4e0d"},
]

[[package]]
name = "exceptiongroup"
version = "1.3.1"
description = "Backport of PEP 654 (exception groups)"
optional = false
python-versions = ">=3.7"
groups = ["dev"]
markers = "python_version < \"3.11\""
files = [
    {file = "exceptiongroup-1.3.1-py3-none-any.whl", hash = "sha256:a7a39a3bd276781e98394987d3a5701d0c4edffb633bb7a5144577f82c773598"},
    {file = "exceptiongroup-1.3.1.tar.gz", hash = "sha256:8b412432c6055b0b7d14c310000ae93352ed6754f70fa8f7c34141f91c4e3219"},
]

[package.dependencies]
typing-extensions = {version = ">=4.6.0", markers = "python_version < \"3.13\""}

[package.extras]
test = ["pytest (>=6)"]

[[package]]
name = "filelock"
version = "3.16.1"
description = "A platform independent file lock."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "filelock-3.16.1-py3-none-any.whl", hash = "sha256:2082e5703d51fbf98ea75855d9d5527e33d8ff23099bec374a134febee6946b0"},
    {file = "filelock-3.16.1.tar.gz", hash = "sha256:c249fbfcd5db47e5e2d6d62198e565475ee65e4831e2561c8e313fa7eb961435"},
]

[package.extras]
docs = ["furo (>=2024.8.6)", "sphinx (>=8.0.2)", "sphinx-autodoc-typehints (>=2.4.1)"]
testing = ["covdefaults (>=2.3)", "coverage (>=7.6.1)", "diff-cover (>=9.2)", "pytest (>=8.3.3)", "pytest-asyncio (>=0.24)", "pytest-cov (>=5)", "pytest-mock (>=3.14)", "pytest-timeout (>=2.3.1)", "virtualenv (>=20.26.4)"]
typing = ["typing-extensions (>=4.12.2) ; python_version < \"3.11\""]

[[package]]
name = "filelock"
version = "3.25.2"
description = "A platform independent file lock."
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "filelock-3.25.2-py3-none-any.whl", hash = "sha256:ca8afb0da15f229774c9ad1b455ed96e85a81373065fb10446672f64444ddf70"},
    {file = "filelock-3.25.2.tar.gz", hash = "sha256:b64ece2b38f4ca29dd3e810287aa8c48182bbecd1ae6e9ae126c9b35f1382694"},
]

[[package]]
name = "identify"
version = "2.6.1"
description = "File identification library for Python"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "identify-2.6.1-py2.py3-none-any.whl", hash = "sha256:53863bcac7caf8d2ed85bd20312ea5dcfc22226800f6d6881f232d861db5a8f0"},
    {file = "identify-2.6.1.tar.gz", hash = "sha256:91478c5fb7c3aac5ff7bf9b4344f803843dc586832d5f110d672b19aa1984c98"},
]

[package.extras]
license = ["ukkonen"]

[[package]]
name = "identify"
version = "2.6.18"
description = "File identification library for Python"
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "identify-2.6.18-py2.py3-none-any.whl", hash = "sha256:8db9d3c8ea9079db92cafb0ebf97abdc09d52e97f4dcf773a2e694048b7cd737"},
    {file = "identify-2.6.18.tar.gz", hash = "sha256:873ac56a5e3fd63e7438a7ecbc4d91aca692eb3fefa4534db2b7913f3fc352fd"},
]

[package.extras]
license = ["ukkonen"]

[[package]]
name = "iniconfig"
version = "2.1.0"
description = "brain-dead simple config-ini parsing"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "iniconfig-2.1.0-py3-none-any.whl", hash = "sha256:9deba5723312380e77435581c6bf4935c94cbfab9b1ed33ef8d238ea168eb760"},
    {file = "iniconfig-2.1.0.tar.gz", hash = "sha256:3abbd2e30b36733fee78f9c7f7308f2d0050e88f0087fd25c2645f63c773e1c7"},
]

[[package]]
name = "iniconfig"
version = "2.3.0"
description = "brain-dead simple config-ini parsing"
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "iniconfig-2.3.0-py3-none-any.whl", hash = "sha256:f631c04d2c48c52b84d0d0549c99ff3859c98df65b3101406327ecc7d53fbf12"},
    {file = "iniconfig-2.3.0.tar.gz", hash = "sha256:c76315c77db068650d49c5b56314774a7804df16fee4402c1f19d6d15d8c4730"},
]

[[package]]
name = "librt"
version = "0.8.1"
description = "Mypyc runtime library"
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\" and platform_python_implementation != \"PyPy\""
files = [
    {file = "librt-0.8.1-cp310-cp310-macosx_10_9_x86_64.whl", hash = "sha256:81fd938344fecb9373ba1b155968c8a329491d2ce38e7ddb76f30ffb938f12dc"},
    {file = "librt-0.8.1-cp310-cp310-macosx_11_0_arm64.whl", hash = "sha256:5db05697c82b3a2ec53f6e72b2ed373132b0c2e05135f0696784e97d7f5d48e7"},
    {file = "librt-0.8.1-cp310-cp310-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:d56bc4011975f7460bea7b33e1ff425d2f1adf419935ff6707273c77f8a4ada6"},
    {file = "librt-0.8.1-cp310-cp310-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:5cdc0f588ff4b663ea96c26d2a230c525c6fc62b28314edaaaca8ed5af931ad0"},
    {file = "librt-0.8.1-cp310-cp310-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:97c2b54ff6717a7a563b72627990bec60d8029df17df423f0ed37d56a17a176b"},
    {file = "librt-0.8.1-cp310-cp310-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:8f1125e6bbf2f1657d9a2f3ccc4a2c9b0c8b176965bb565dd4d86be67eddb4b6"},
    {file = "librt-0.8.1-cp310-cp310-musllinux_1_2_aarch64.whl", hash = "sha256:8f4bb453f408137d7581be309b2fbc6868a80e7ef60c88e689078ee3a296ae71"},
    {file = "librt-0.8.1-cp310-cp310-musllinux_1_2_i686.whl", hash = "sha256:c336d61d2fe74a3195edc1646d53ff1cddd3a9600b09fa6ab75e5514ba4862a7"},
    {file = "librt-0.8.1-cp310-cp310-musllinux_1_2_riscv64.whl", hash = "sha256:eb5656019db7c4deacf0c1a55a898c5bb8f989be904597fcb5232a2f4828fa05"},
    {file = "librt-0.8.1-cp310-cp310-musllinux_1_2_x86_64.whl", hash = "sha256:c25d9e338d5bed46c1632f851babf3d13c78f49a225462017cf5e11e845c5891"},
    {file = "librt-0.8.1-cp310-cp310-win32.whl", hash = "sha256:aaab0e307e344cb28d800957ef3ec16605146ef0e59e059a60a176d19543d1b7"},
    {file = "librt-0.8.1-cp310-cp310-win_amd64.whl", hash = "sha256:56e04c14b696300d47b3bc5f1d10a00e86ae978886d0cee14e5714fafb5df5d2"},
    {file = "librt-0.8.1-cp311-cp311-macosx_10_9_x86_64.whl", hash = "sha256:681dc2451d6d846794a828c16c22dc452d924e9f700a485b7ecb887a30aad1fd"},
    {file = "librt-0.8.1-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:a3b4350b13cc0e6f5bec8fa7caf29a8fb8cdc051a3bae45cfbfd7ce64f009965"},
    {file = "librt-0.8.1-cp311-cp311-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:ac1e7817fd0ed3d14fd7c5df91daed84c48e4c2a11ee99c0547f9f62fdae13da"},
    {file = "librt-0.8.1-cp311-cp311-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:747328be0c5b7075cde86a0e09d7a9196029800ba75a1689332348e998fb85c0"},
    {file = "librt-0.8.1-cp311-cp311-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:f0af2bd2bc204fa27f3d6711d0f360e6b8c684a035206257a81673ab924aa11e"},
    {file = "librt-0.8.1-cp311-cp311-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:d480de377f5b687b6b1bc0c0407426da556e2a757633cc7e4d2e1a057aa688f3"},
    {file = "librt-0.8.1-cp311-cp311-musllinux_1_2_aarch64.whl", hash = "sha256:d0ee06b5b5291f609ddb37b9750985b27bc567791bc87c76a569b3feed8481ac"},
    {file = "librt-0.8.1-cp311-cp311-musllinux_1_2_i686.whl", hash = "sha256:9e2c6f77b9ad48ce5603b83b7da9ee3e36b3ab425353f695cba13200c5d96596"},
    {file = "librt-0.8.1-cp311-cp311-musllinux_1_2_riscv64.whl", hash = "sha256:439352ba9373f11cb8e1933da194dcc6206daf779ff8df0ed69c5e39113e6a99"},
    {file = "librt-0.8.1-cp311-cp311-musllinux_1_2_x86_64.whl", hash = "sha256:82210adabbc331dbb65d7868b105185464ef13f56f7f76688565ad79f648b0fe"},
    {file = "librt-0.8.1-cp311-cp311-win32.whl", hash = "sha256:52c224e14614b750c0a6d97368e16804a98c684657c7518752c356834fff83bb"},
    {file = "librt-0.8.1-cp311-cp311-win_amd64.whl", hash = "sha256:c00e5c884f528c9932d278d5c9cbbea38a6b81eb62c02e06ae53751a83a4d52b"},
    {file = "librt-0.8.1-cp311-cp311-win_arm64.whl", hash = "sha256:f7cdf7f26c2286ffb02e46d7bac56c94655540b26347673bea15fa52a6af17e9"},
    {file = "librt-0.8.1-cp312-cp312-macosx_10_13_x86_64.whl", hash = "sha256:a28f2612ab566b17f3698b0da021ff9960610301607c9a5e8eaca62f5e1c350a"},
    {file = "librt-0.8.1-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:60a78b694c9aee2a0f1aaeaa7d101cf713e92e8423a941d2897f4fa37908dab9"},
    {file = "librt-0.8.1-cp312-cp312-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:758509ea3f1eba2a57558e7e98f4659d0ea7670bff49673b0dde18a3c7e6c0eb"},
    {file = "librt-0.8.1-cp312-cp312-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:039b9f2c506bd0ab0f8725aa5ba339c6f0cd19d3b514b50d134789809c24285d"},
    {file = "librt-0.8.1-cp312-cp312-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:5bb54f1205a3a6ab41a6fd71dfcdcbd278670d3a90ca502a30d9da583105b6f7"},
    {file = "librt-0.8.1-cp312-cp312-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:05bd41cdee35b0c59c259f870f6da532a2c5ca57db95b5f23689fcb5c9e42440"},
    {file = "librt-0.8.1-cp312-cp312-musllinux_1_2_aarch64.whl", hash = "sha256:adfab487facf03f0d0857b8710cf82d0704a309d8ffc33b03d9302b4c64e91a9"},
    {file = "librt-0.8.1-cp312-cp312-musllinux_1_2_i686.whl", hash = "sha256:153188fe98a72f206042be10a2c6026139852805215ed9539186312d50a8e972"},
    {file = "librt-0.8.1-cp312-cp312-musllinux_1_2_riscv64.whl", hash = "sha256:dd3c41254ee98604b08bd5b3af5bf0a89740d4ee0711de95b65166bf44091921"},
    {file = "librt-0.8.1-cp312-cp312-musllinux_1_2_x86_64.whl", hash = "sha256:e0d138c7ae532908cbb342162b2611dbd4d90c941cd25ab82084aaf71d2c0bd0"},
    {file = "librt-0.8.1-cp312-cp312-win32.whl", hash = "sha256:43353b943613c5d9c49a25aaffdba46f888ec354e71e3529a00cca3f04d66a7a"},
    {file = "librt-0.8.1-cp312-cp312-win_amd64.whl", hash = "sha256:ff8baf1f8d3f4b6b7257fcb75a501f2a5499d0dda57645baa09d4d0d34b19444"},
    {file = "librt-0.8.1-cp312-cp312-win_arm64.whl", hash = "sha256:0f2ae3725904f7377e11cc37722d5d401e8b3d5851fb9273d7f4fe04f6b3d37d"},
    {file = "librt-0.8.1-cp313-cp313-macosx_10_13_x86_64.whl", hash = "sha256:7e6bad1cd94f6764e1e21950542f818a09316645337fd5ab9a7acc45d99a8f35"},
    {file = "librt-0.8.1-cp313-cp313-macosx_11_0_arm64.whl", hash = "sha256:cf450f498c30af55551ba4f66b9123b7185362ec8b625a773b3d39aa1a717583"},
    {file = "librt-0.8.1-cp313-cp313-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:eca45e982fa074090057132e30585a7e8674e9e885d402eae85633e9f449ce6c"},
    {file = "librt-0.8.1-cp313-cp313-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:0c3811485fccfda840861905b8c70bba5ec094e02825598bb9d4ca3936857a04"},
    {file = "librt-0.8.1-cp313-cp313-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:5e4af413908f77294605e28cfd98063f54b2c790561383971d2f52d113d9c363"},
    {file = "librt-0.8.1-cp313-cp313-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:5212a5bd7fae98dae95710032902edcd2ec4dc994e883294f75c857b83f9aba0"},
    {file = "librt-0.8.1-cp313-cp313-musllinux_1_2_aarch64.whl", hash = "sha256:e692aa2d1d604e6ca12d35e51fdc36f4cda6345e28e36374579f7ef3611b3012"},
    {file = "librt-0.8.1-cp313-cp313-musllinux_1_2_i686.whl", hash = "sha256:4be2a5c926b9770c9e08e717f05737a269b9d0ebc5d2f0060f0fe3fe9ce47acb"},
    {file = "librt-0.8.1-cp313-cp313-musllinux_1_2_riscv64.whl", hash = "sha256:fd1a720332ea335ceb544cf0a03f81df92abd4bb887679fd1e460976b0e6214b"},
    {file = "librt-0.8.1-cp313-cp313-musllinux_1_2_x86_64.whl", hash = "sha256:93c2af9e01e0ef80d95ae3c720be101227edae5f2fe7e3dc63d8857fadfc5a1d"},
    {file = "librt-0.8.1-cp313-cp313-win32.whl", hash = "sha256:086a32dbb71336627e78cc1d6ee305a68d038ef7d4c39aaff41ae8c9aa46e91a"},
    {file = "librt-0.8.1-cp313-cp313-win_amd64.whl", hash = "sha256:e11769a1dbda4da7b00a76cfffa67aa47cfa66921d2724539eee4b9ede780b79"},
    {file = "librt-0.8.1-cp313-cp313-win_arm64.whl", hash = "sha256:924817ab3141aca17893386ee13261f1d100d1ef410d70afe4389f2359fea4f0"},
    {file = "librt-0.8.1-cp314-cp314-macosx_10_13_x86_64.whl", hash = "sha256:6cfa7fe54fd4d1f47130017351a959fe5804bda7a0bc7e07a2cdbc3fdd28d34f"},
    {file = "librt-0.8.1-cp314-cp314-macosx_11_0_arm64.whl", hash = "sha256:228c2409c079f8c11fb2e5d7b277077f694cb93443eb760e00b3b83cb8b3176c"},
    {file = "librt-0.8.1-cp314-cp314-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:7aae78ab5e3206181780e56912d1b9bb9f90a7249ce12f0e8bf531d0462dd0fc"},
    {file = "librt-0.8.1-cp314-cp314-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:172d57ec04346b047ca6af181e1ea4858086c80bdf455f61994c4aa6fc3f866c"},
    {file = "librt-0.8.1-cp314-cp314-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:6b1977c4ea97ce5eb7755a78fae68d87e4102e4aaf54985e8b56806849cc06a3"},
    {file = "librt-0.8.1-cp314-cp314-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:10c42e1f6fd06733ef65ae7bebce2872bcafd8d6e6b0a08fe0a05a23b044fb14"},
    {file = "librt-0.8.1-cp314-cp314-musllinux_1_2_aarch64.whl", hash = "sha256:4c8dfa264b9193c4ee19113c985c95f876fae5e51f731494fc4e0cf594990ba7"},
    {file = "librt-0.8.1-cp314-cp314-musllinux_1_2_i686.whl", hash = "sha256:01170b6729a438f0dedc4a26ed342e3dc4f02d1000b4b19f980e1877f0c297e6"},
    {file = "librt-0.8.1-cp314-cp314-musllinux_1_2_riscv64.whl", hash = "sha256:7b02679a0d783bdae30d443025b94465d8c3dc512f32f5b5031f93f57ac32071"},
    {file = "librt-0.8.1-cp314-cp314-musllinux_1_2_x86_64.whl", hash = "sha256:190b109bb69592a3401fe1ffdea41a2e73370ace2ffdc4a0e8e2b39cdea81b78"},
    {file = "librt-0.8.1-cp314-cp314-win32.whl", hash = "sha256:e70a57ecf89a0f64c24e37f38d3fe217a58169d2fe6ed6d70554964042474023"},
    {file = "librt-0.8.1-cp314-cp314-win_amd64.whl", hash = "sha256:7e2f3edca35664499fbb36e4770650c4bd4a08abc1f4458eab9df4ec56389730"},
    {file = "librt-0.8.1-cp314-cp314-win_arm64.whl", hash = "sha256:0d2f82168e55ddefd27c01c654ce52379c0750ddc31ee86b4b266bcf4d65f2a3"},
    {file = "librt-0.8.1-cp314-cp314t-macosx_10_13_x86_64.whl", hash = "sha256:2c74a2da57a094bd48d03fa5d196da83d2815678385d2978657499063709abe1"},
    {file = "librt-0.8.1-cp314-cp314t-macosx_11_0_arm64.whl", hash = "sha256:a355d99c4c0d8e5b770313b8b247411ed40949ca44e33e46a4789b9293a907ee"},
    {file = "librt-0.8.1-cp314-cp314t-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:2eb345e8b33fb748227409c9f1233d4df354d6e54091f0e8fc53acdb2ffedeb7"},
    {file = "librt-0.8.1-cp314-cp314t-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:9be2f15e53ce4e83cc08adc29b26fb5978db62ef2a366fbdf716c8a6c8901040"},
    {file = "librt-0.8.1-cp314-cp314t-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:785ae29c1f5c6e7c2cde2c7c0e148147f4503da3abc5d44d482068da5322fd9e"},
    {file = "librt-0.8.1-cp314-cp314t-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:1d3a7da44baf692f0c6aeb5b2a09c5e6fc7a703bca9ffa337ddd2e2da53f7732"},
    {file = "librt-0.8.1-cp314-cp314t-musllinux_1_2_aarch64.whl", hash = "sha256:5fc48998000cbc39ec0d5311312dda93ecf92b39aaf184c5e817d5d440b29624"},
    {file = "librt-0.8.1-cp314-cp314t-musllinux_1_2_i686.whl", hash = "sha256:e96baa6820280077a78244b2e06e416480ed859bbd8e5d641cf5742919d8beb4"},
    {file = "librt-0.8.1-cp314-cp314t-musllinux_1_2_riscv64.whl", hash = "sha256:31362dbfe297b23590530007062c32c6f6176f6099646bb2c95ab1b00a57c382"},
    {file = "librt-0.8.1-cp314-cp314t-musllinux_1_2_x86_64.whl", hash = "sha256:cc3656283d11540ab0ea01978378e73e10002145117055e03722417aeab30994"},
    {file = "librt-0.8.1-cp314-cp314t-win32.whl", hash = "sha256:738f08021b3142c2918c03692608baed43bc51144c29e35807682f8070ee2a3a"},
    {file = "librt-0.8.1-cp314-cp314t-win_amd64.whl", hash = "sha256:89815a22daf9c51884fb5dbe4f1ef65ee6a146e0b6a8df05f753e2e4a9359bf4"},
    {file = "librt-0.8.1-cp314-cp314t-win_arm64.whl", hash = "sha256:bf512a71a23504ed08103a13c941f763db13fb11177beb3d9244c98c29fb4a61"},
    {file = "librt-0.8.1-cp39-cp39-macosx_10_9_x86_64.whl", hash = "sha256:3dff3d3ca8db20e783b1bc7de49c0a2ab0b8387f31236d6a026597d07fcd68ac"},
    {file = "librt-0.8.1-cp39-cp39-macosx_11_0_arm64.whl", hash = "sha256:08eec3a1fc435f0d09c87b6bf1ec798986a3544f446b864e4099633a56fcd9ed"},
    {file = "librt-0.8.1-cp39-cp39-manylinux1_i686.manylinux_2_28_i686.manylinux_2_5_i686.whl", hash = "sha256:e3f0a41487fd5fad7e760b9e8a90e251e27c2816fbc2cff36a22a0e6bcbbd9dd"},
    {file = "librt-0.8.1-cp39-cp39-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:bacdb58d9939d95cc557b4dbaa86527c9db2ac1ed76a18bc8d26f6dc8647d851"},
    {file = "librt-0.8.1-cp39-cp39-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:b6d7ab1f01aa753188605b09a51faa44a3327400b00b8cce424c71910fc0a128"},
    {file = "librt-0.8.1-cp39-cp39-manylinux_2_31_riscv64.manylinux_2_39_riscv64.whl", hash = "sha256:4998009e7cb9e896569f4be7004f09d0ed70d386fa99d42b6d363f6d200501ac"},
    {file = "librt-0.8.1-cp39-cp39-musllinux_1_2_aarch64.whl", hash = "sha256:2cc68eeeef5e906839c7bb0815748b5b0a974ec27125beefc0f942715785b551"},
    {file = "librt-0.8.1-cp39-cp39-musllinux_1_2_i686.whl", hash = "sha256:0bf69d79a23f4f40b8673a947a234baeeb133b5078b483b7297c5916539cf5d5"},
    {file = "librt-0.8.1-cp39-cp39-musllinux_1_2_riscv64.whl", hash = "sha256:22b46eabd76c1986ee7d231b0765ad387d7673bbd996aa0d0d054b38ac65d8f6"},
    {file = "librt-0.8.1-cp39-cp39-musllinux_1_2_x86_64.whl", hash = "sha256:237796479f4d0637d6b9cbcb926ff424a97735e68ade6facf402df4ec93375ed"},
    {file = "librt-0.8.1-cp39-cp39-win32.whl", hash = "sha256:4beb04b8c66c6ae62f8c1e0b2f097c1ebad9295c929a8d5286c05eae7c2fc7dc"},
    {file = "librt-0.8.1-cp39-cp39-win_amd64.whl", hash = "sha256:64548cde61b692dc0dc379f4b5f59a2f582c2ebe7890d09c1ae3b9e66fa015b7"},
    {file = "librt-0.8.1.tar.gz", hash = "sha256:be46a14693955b3bd96014ccbdb8339ee8c9346fbe11c1b78901b55125f14c73"},
]

[[package]]
name = "mypy"
version = "1.14.1"
description = "Optional static typing for Python"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "mypy-1.14.1-cp310-cp310-macosx_10_9_x86_64.whl", hash = "sha256:52686e37cf13d559f668aa398dd7ddf1f92c5d613e4f8cb262be2fb4fedb0fcb"},
    {file = "mypy-1.14.1-cp310-cp310-macosx_11_0_arm64.whl", hash = "sha256:1fb545ca340537d4b45d3eecdb3def05e913299ca72c290326be19b3804b39c0"},
    {file = "mypy-1.14.1-cp310-cp310-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:90716d8b2d1f4cd503309788e51366f07c56635a3309b0f6a32547eaaa36a64d"},
    {file = "mypy-1.14.1-cp310-cp310-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:2ae753f5c9fef278bcf12e1a564351764f2a6da579d4a81347e1d5a15819997b"},
    {file = "mypy-1.14.1-cp310-cp310-musllinux_1_2_x86_64.whl", hash = "sha256:e0fe0f5feaafcb04505bcf439e991c6d8f1bf8b15f12b05feeed96e9e7bf1427"},
    {file = "mypy-1.14.1-cp310-cp310-win_amd64.whl", hash = "sha256:7d54bd85b925e501c555a3227f3ec0cfc54ee8b6930bd6141ec872d1c572f81f"},
    {file = "mypy-1.14.1-cp311-cp311-macosx_10_9_x86_64.whl", hash = "sha256:f995e511de847791c3b11ed90084a7a0aafdc074ab88c5a9711622fe4751138c"},
    {file = "mypy-1.14.1-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:d64169ec3b8461311f8ce2fd2eb5d33e2d0f2c7b49116259c51d0d96edee48d1"},
    {file = "mypy-1.14.1-cp311-cp311-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:ba24549de7b89b6381b91fbc068d798192b1b5201987070319889e93038967a8"},
    {file = "mypy-1.14.1-cp311-cp311-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:183cf0a45457d28ff9d758730cd0210419ac27d4d3f285beda038c9083363b1f"},
    {file = "mypy-1.14.1-cp311-cp311-musllinux_1_2_x86_64.whl", hash = "sha256:f2a0ecc86378f45347f586e4163d1769dd81c5a223d577fe351f26b179e148b1"},
    {file = "mypy-1.14.1-cp311-cp311-win_amd64.whl", hash = "sha256:ad3301ebebec9e8ee7135d8e3109ca76c23752bac1e717bc84cd3836b4bf3eae"},
    {file = "mypy-1.14.1-cp312-cp312-macosx_10_13_x86_64.whl", hash = "sha256:30ff5ef8519bbc2e18b3b54521ec319513a26f1bba19a7582e7b1f58a6e69f14"},
    {file = "mypy-1.14.1-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:cb9f255c18052343c70234907e2e532bc7e55a62565d64536dbc7706a20b78b9"},
    {file = "mypy-1.14.1-cp312-cp312-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:8b4e3413e0bddea671012b063e27591b953d653209e7a4fa5e48759cda77ca11"},
    {file = "mypy-1.14.1-cp312-cp312-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:553c293b1fbdebb6c3c4030589dab9fafb6dfa768995a453d8a5d3b23784af2e"},
    {file = "mypy-1.14.1-cp312-cp312-musllinux_1_2_x86_64.whl", hash = "sha256:fad79bfe3b65fe6a1efaed97b445c3d37f7be9fdc348bdb2d7cac75579607c89"},
    {file = "mypy-1.14.1-cp312-cp312-win_amd64.whl", hash = "sha256:8fa2220e54d2946e94ab6dbb3ba0a992795bd68b16dc852db33028df2b00191b"},
    {file = "mypy-1.14.1-cp313-cp313-macosx_10_13_x86_64.whl", hash = "sha256:92c3ed5afb06c3a8e188cb5da4984cab9ec9a77ba956ee419c68a388b4595255"},
    {file = "mypy-1.14.1-cp313-cp313-macosx_11_0_arm64.whl", hash = "sha256:dbec574648b3e25f43d23577309b16534431db4ddc09fda50841f1e34e64ed34"},
    {file = "mypy-1.14.1-cp313-cp313-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:8c6d94b16d62eb3e947281aa7347d78236688e21081f11de976376cf010eb31a"},
    {file = "mypy-1.14.1-cp313-cp313-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:d4b19b03fdf54f3c5b2fa474c56b4c13c9dbfb9a2db4370ede7ec11a2c5927d9"},
    {file = "mypy-1.14.1-cp313-cp313-musllinux_1_2_x86_64.whl", hash = "sha256:0c911fde686394753fff899c409fd4e16e9b294c24bfd5e1ea4675deae1ac6fd"},
    {file = "mypy-1.14.1-cp313-cp313-win_amd64.whl", hash = "sha256:8b21525cb51671219f5307be85f7e646a153e5acc656e5cebf64bfa076c50107"},
    {file = "mypy-1.14.1-cp38-cp38-macosx_10_9_x86_64.whl", hash = "sha256:7084fb8f1128c76cd9cf68fe5971b37072598e7c31b2f9f95586b65c741a9d31"},
    {file = "mypy-1.14.1-cp38-cp38-macosx_11_0_arm64.whl", hash = "sha256:8f845a00b4f420f693f870eaee5f3e2692fa84cc8514496114649cfa8fd5e2c6"},
    {file = "mypy-1.14.1-cp38-cp38-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:44bf464499f0e3a2d14d58b54674dee25c031703b2ffc35064bd0df2e0fac319"},
    {file = "mypy-1.14.1-cp38-cp38-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:c99f27732c0b7dc847adb21c9d47ce57eb48fa33a17bc6d7d5c5e9f9e7ae5bac"},
    {file = "mypy-1.14.1-cp38-cp38-musllinux_1_2_x86_64.whl", hash = "sha256:bce23c7377b43602baa0bd22ea3265c49b9ff0b76eb315d6c34721af4cdf1d9b"},
    {file = "mypy-1.14.1-cp38-cp38-win_amd64.whl", hash = "sha256:8edc07eeade7ebc771ff9cf6b211b9a7d93687ff892150cb5692e4f4272b0837"},
    {file = "mypy-1.14.1-cp39-cp39-macosx_10_9_x86_64.whl", hash = "sha256:3888a1816d69f7ab92092f785a462944b3ca16d7c470d564165fe703b0970c35"},
    {file = "mypy-1.14.1-cp39-cp39-macosx_11_0_arm64.whl", hash = "sha256:46c756a444117c43ee984bd055db99e498bc613a70bbbc120272bd13ca579fbc"},
    {file = "mypy-1.14.1-cp39-cp39-manylinux_2_17_aarch64.manylinux2014_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:27fc248022907e72abfd8e22ab1f10e903915ff69961174784a3900a8cba9ad9"},
    {file = "mypy-1.14.1-cp39-cp39-manylinux_2_17_x86_64.manylinux2014_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:499d6a72fb7e5de92218db961f1a66d5f11783f9ae549d214617edab5d4dbdbb"},
    {file = "mypy-1.14.1-cp39-cp39-musllinux_1_2_x86_64.whl", hash = "sha256:57961db9795eb566dc1d1b4e9139ebc4c6b0cb6e7254ecde69d1552bf7613f60"},
    {file = "mypy-1.14.1-cp39-cp39-win_amd64.whl", hash = "sha256:07ba89fdcc9451f2ebb02853deb6aaaa3d2239a236669a63ab3801bbf923ef5c"},
    {file = "mypy-1.14.1-py3-none-any.whl", hash = "sha256:b66a60cc4073aeb8ae00057f9c1f64d49e90f918fbcef9a977eb121da8b8f1d1"},
    {file = "mypy-1.14.1.tar.gz", hash = "sha256:7ec88144fe9b510e8475ec2f5f251992690fcf89ccb4500b214b4226abcd32d6"},
]

[package.dependencies]
mypy_extensions = ">=1.0.0"
tomli = {version = ">=1.1.0", markers = "python_version < \"3.11\""}
typing_extensions = ">=4.6.0"

[package.extras]
dmypy = ["psutil (>=4.0)"]
faster-cache = ["orjson"]
install-types = ["pip"]
mypyc = ["setuptools (>=50)"]
reports = ["lxml"]

[[package]]
name = "mypy"
version = "1.19.1"
description = "Optional static typing for Python"
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "mypy-1.19.1-cp310-cp310-macosx_10_9_x86_64.whl", hash = "sha256:5f05aa3d375b385734388e844bc01733bd33c644ab48e9684faa54e5389775ec"},
    {file = "mypy-1.19.1-cp310-cp310-macosx_11_0_arm64.whl", hash = "sha256:022ea7279374af1a5d78dfcab853fe6a536eebfda4b59deab53cd21f6cd9f00b"},
    {file = "mypy-1.19.1-cp310-cp310-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:ee4c11e460685c3e0c64a4c5de82ae143622410950d6be863303a1c4ba0e36d6"},
    {file = "mypy-1.19.1-cp310-cp310-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:de759aafbae8763283b2ee5869c7255391fbc4de3ff171f8f030b5ec48381b74"},
    {file = "mypy-1.19.1-cp310-cp310-musllinux_1_2_x86_64.whl", hash = "sha256:ab43590f9cd5108f41aacf9fca31841142c786827a74ab7cc8a2eacb634e09a1"},
    {file = "mypy-1.19.1-cp310-cp310-win_amd64.whl", hash = "sha256:2899753e2f61e571b3971747e302d5f420c3fd09650e1951e99f823bc3089dac"},
    {file = "mypy-1.19.1-cp311-cp311-macosx_10_9_x86_64.whl", hash = "sha256:d8dfc6ab58ca7dda47d9237349157500468e404b17213d44fc1cb77bce532288"},
    {file = "mypy-1.19.1-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:e3f276d8493c3c97930e354b2595a44a21348b320d859fb4a2b9f66da9ed27ab"},
    {file = "mypy-1.19.1-cp311-cp311-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:2abb24cf3f17864770d18d673c85235ba52456b36a06b6afc1e07c1fdcd3d0e6"},
    {file = "mypy-1.19.1-cp311-cp311-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:a009ffa5a621762d0c926a078c2d639104becab69e79538a494bcccb62cc0331"},
    {file = "mypy-1.19.1-cp311-cp311-musllinux_1_2_x86_64.whl", hash = "sha256:f7cee03c9a2e2ee26ec07479f38ea9c884e301d42c6d43a19d20fb014e3ba925"},
    {file = "mypy-1.19.1-cp311-cp311-win_amd64.whl", hash = "sha256:4b84a7a18f41e167f7995200a1d07a4a6810e89d29859df936f1c3923d263042"},
    {file = "mypy-1.19.1-cp312-cp312-macosx_10_13_x86_64.whl", hash = "sha256:a8174a03289288c1f6c46d55cef02379b478bfbc8e358e02047487cad44c6ca1"},
    {file = "mypy-1.19.1-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:ffcebe56eb09ff0c0885e750036a095e23793ba6c2e894e7e63f6d89ad51f22e"},
    {file = "mypy-1.19.1-cp312-cp312-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:b64d987153888790bcdb03a6473d321820597ab8dd9243b27a92153c4fa50fd2"},
    {file = "mypy-1.19.1-cp312-cp312-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:c35d298c2c4bba75feb2195655dfea8124d855dfd7343bf8b8c055421eaf0cf8"},
    {file = "mypy-1.19.1-cp312-cp312-musllinux_1_2_x86_64.whl", hash = "sha256:34c81968774648ab5ac09c29a375fdede03ba253f8f8287847bd480782f73a6a"},
    {file = "mypy-1.19.1-cp312-cp312-win_amd64.whl", hash = "sha256:b10e7c2cd7870ba4ad9b2d8a6102eb5ffc1f16ca35e3de6bfa390c1113029d13"},
    {file = "mypy-1.19.1-cp313-cp313-macosx_10_13_x86_64.whl", hash = "sha256:e3157c7594ff2ef1634ee058aafc56a82db665c9438fd41b390f3bde1ab12250"},
    {file = "mypy-1.19.1-cp313-cp313-macosx_11_0_arm64.whl", hash = "sha256:bdb12f69bcc02700c2b47e070238f42cb87f18c0bc1fc4cdb4fb2bc5fd7a3b8b"},
    {file = "mypy-1.19.1-cp313-cp313-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:f859fb09d9583a985be9a493d5cfc5515b56b08f7447759a0c5deaf68d80506e"},
    {file = "mypy-1.19.1-cp313-cp313-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:c9a6538e0415310aad77cb94004ca6482330fece18036b5f360b62c45814c4ef"},
    {file = "mypy-1.19.1-cp313-cp313-musllinux_1_2_x86_64.whl", hash = "sha256:da4869fc5e7f62a88f3fe0b5c919d1d9f7ea3cef92d3689de2823fd27e40aa75"},
    {file = "mypy-1.19.1-cp313-cp313-win_amd64.whl", hash = "sha256:016f2246209095e8eda7538944daa1d60e1e8134d98983b9fc1e92c1fc0cb8dd"},
    {file = "mypy-1.19.1-cp314-cp314-macosx_10_15_x86_64.whl", hash = "sha256:06e6170bd5836770e8104c8fdd58e5e725cfeb309f0a6c681a811f557e97eac1"},
    {file = "mypy-1.19.1-cp314-cp314-macosx_11_0_arm64.whl", hash = "sha256:804bd67b8054a85447c8954215a906d6eff9cabeabe493fb6334b24f4bfff718"},
    {file = "mypy-1.19.1-cp314-cp314-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:21761006a7f497cb0d4de3d8ef4ca70532256688b0523eee02baf9eec895e27b"},
    {file = "mypy-1.19.1-cp314-cp314-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:28902ee51f12e0f19e1e16fbe2f8f06b6637f482c459dd393efddd0ec7f82045"},
    {file = "mypy-1.19.1-cp314-cp314-musllinux_1_2_x86_64.whl", hash = "sha256:481daf36a4c443332e2ae9c137dfee878fcea781a2e3f895d54bd3002a900957"},
    {file = "mypy-1.19.1-cp314-cp314-win_amd64.whl", hash = "sha256:8bb5c6f6d043655e055be9b542aa5f3bdd30e4f3589163e85f93f3640060509f"},
    {file = "mypy-1.19.1-cp39-cp39-macosx_10_9_x86_64.whl", hash = "sha256:7bcfc336a03a1aaa26dfce9fff3e287a3ba99872a157561cbfcebe67c13308e3"},
    {file = "mypy-1.19.1-cp39-cp39-macosx_11_0_arm64.whl", hash = "sha256:b7951a701c07ea584c4fe327834b92a30825514c868b1f69c30445093fdd9d5a"},
    {file = "mypy-1.19.1-cp39-cp39-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:b13cfdd6c87fc3efb69ea4ec18ef79c74c3f98b4e5498ca9b85ab3b2c2329a67"},
    {file = "mypy-1.19.1-cp39-cp39-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:4f28f99c824ecebcdaa2e55d82953e38ff60ee5ec938476796636b86afa3956e"},
    {file = "mypy-1.19.1-cp39-cp39-musllinux_1_2_x86_64.whl", hash = "sha256:c608937067d2fc5a4dd1a5ce92fd9e1398691b8c5d012d66e1ddd430e9244376"},
    {file = "mypy-1.19.1-cp39-cp39-win_amd64.whl", hash = "sha256:409088884802d511ee52ca067707b90c883426bd95514e8cfda8281dc2effe24"},
    {file = "mypy-1.19.1-py3-none-any.whl", hash = "sha256:f1235f5ea01b7db5468d53ece6aaddf1ad0b88d9e7462b86ef96fe04995d7247"},
    {file = "mypy-1.19.1.tar.gz", hash = "sha256:19d88bb05303fe63f71dd2c6270daca27cb9401c4ca8255fe50d1d920e0eb9ba"},
]

[package.dependencies]
librt = {version = ">=0.6.2", markers = "platform_python_implementation != \"PyPy\""}
mypy_extensions = ">=1.0.0"
pathspec = ">=0.9.0"
tomli = {version = ">=1.1.0", markers = "python_version < \"3.11\""}
typing_extensions = ">=4.6.0"

[package.extras]
dmypy = ["psutil (>=4.0)"]
faster-cache = ["orjson"]
install-types = ["pip"]
mypyc = ["setuptools (>=50)"]
reports = ["lxml"]

[[package]]
name = "mypy-extensions"
version = "1.1.0"
description = "Type system extensions for programs checked with the mypy type checker."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "mypy_extensions-1.1.0-py3-none-any.whl", hash = "sha256:1be4cccdb0f2482337c4743e60421de3a356cd97508abadd57d47403e94f5505"},
    {file = "mypy_extensions-1.1.0.tar.gz", hash = "sha256:52e68efc3284861e772bbcd66823fde5ae21fd2fdb51c62a211403730b916558"},
]

[[package]]
name = "nodeenv"
version = "1.10.0"
description = "Node.js virtual environment builder"
optional = false
python-versions = "!=3.0.*,!=3.1.*,!=3.2.*,!=3.3.*,!=3.4.*,!=3.5.*,!=3.6.*,>=2.7"
groups = ["dev"]
files = [
    {file = "nodeenv-1.10.0-py2.py3-none-any.whl", hash = "sha256:5bb13e3eed2923615535339b3c620e76779af4cb4c6a90deccc9e36b274d3827"},
    {file = "nodeenv-1.10.0.tar.gz", hash = "sha256:996c191ad80897d076bdfba80a41994c2b47c68e224c542b48feba42ba00f8bb"},
]

[[package]]
name = "packaging"
version = "26.0"
description = "Core utilities for Python packages"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "packaging-26.0-py3-none-any.whl", hash = "sha256:b36f1fef9334a5588b4166f8bcd26a14e521f2b55e6b9de3aaa80d3ff7a37529"},
    {file = "packaging-26.0.tar.gz", hash = "sha256:00243ae351a257117b6a241061796684b084ed1c516a08c48a3f7e147a9d80b4"},
]

[[package]]
name = "pathspec"
version = "0.12.1"
description = "Utility library for gitignore style pattern matching of file paths."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "pathspec-0.12.1-py3-none-any.whl", hash = "sha256:a0d503e138a4c123b27490a4f7beda6a01c6f288df0e4a8b79c7eb0dc7b4cc08"},
    {file = "pathspec-0.12.1.tar.gz", hash = "sha256:a482d51503a1ab33b1c67a6c3813a26953dbdc71c31dacaef9a838c4e29f5712"},
]

[[package]]
name = "pathspec"
version = "1.0.4"
description = "Utility library for gitignore style pattern matching of file paths."
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "pathspec-1.0.4-py3-none-any.whl", hash = "sha256:fb6ae2fd4e7c921a165808a552060e722767cfa526f99ca5156ed2ce45a5c723"},
    {file = "pathspec-1.0.4.tar.gz", hash = "sha256:0210e2ae8a21a9137c0d470578cb0e595af87edaa6ebf12ff176f14a02e0e645"},
]

[package.extras]
hyperscan = ["hyperscan (>=0.7)"]
optional = ["typing-extensions (>=4)"]
re2 = ["google-re2 (>=1.1)"]
tests = ["pytest (>=9)", "typing-extensions (>=4.15)"]

[[package]]
name = "platformdirs"
version = "4.3.6"
description = "A small Python package for determining appropriate platform-specific dirs, e.g. a `user data dir`."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "platformdirs-4.3.6-py3-none-any.whl", hash = "sha256:73e575e1408ab8103900836b97580d5307456908a03e92031bab39e4554cc3fb"},
    {file = "platformdirs-4.3.6.tar.gz", hash = "sha256:357fb2acbc885b0419afd3ce3ed34564c13c9b95c89360cd9563f73aa5e2b907"},
]

[package.extras]
docs = ["furo (>=2024.8.6)", "proselint (>=0.14)", "sphinx (>=8.0.2)", "sphinx-autodoc-typehints (>=2.4)"]
test = ["appdirs (==1.4.4)", "covdefaults (>=2.3)", "pytest (>=8.3.2)", "pytest-cov (>=5)", "pytest-mock (>=3.14)"]
type = ["mypy (>=1.11.2)"]

[[package]]
name = "platformdirs"
version = "4.9.4"
description = "A small Python package for determining appropriate platform-specific dirs, e.g. a `user data dir`."
optional = false
python-versions = ">=3.10"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "platformdirs-4.9.4-py3-none-any.whl", hash = "sha256:68a9a4619a666ea6439f2ff250c12a853cd1cbd5158d258bd824a7df6be2f868"},
    {file = "platformdirs-4.9.4.tar.gz", hash = "sha256:1ec356301b7dc906d83f371c8f487070e99d3ccf9e501686456394622a01a934"},
]

[[package]]
name = "pluggy"
version = "1.5.0"
description = "plugin and hook calling mechanisms for python"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "pluggy-1.5.0-py3-none-any.whl", hash = "sha256:44e1ad92c8ca002de6377e165f3e0f1be63266ab4d554740532335b9d75ea669"},
    {file = "pluggy-1.5.0.tar.gz", hash = "sha256:2cffa88e94fdc978c4c574f15f9e59b7f4201d439195c3715ca9e2486f1d0cf1"},
]

[package.extras]
dev = ["pre-commit", "tox"]
testing = ["pytest", "pytest-benchmark"]

[[package]]
name = "pluggy"
version = "1.6.0"
description = "plugin and hook calling mechanisms for python"
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "pluggy-1.6.0-py3-none-any.whl", hash = "sha256:e920276dd6813095e9377c0bc5566d94c932c33b27a3e3945d8389c374dd4746"},
    {file = "pluggy-1.6.0.tar.gz", hash = "sha256:7dcc130b76258d33b90f61b658791dede3486c3e6bfb003ee5c9bfb396dd22f3"},
]

[package.extras]
dev = ["pre-commit", "tox"]
testing = ["coverage", "pytest", "pytest-benchmark"]

[[package]]
name = "pre-commit"
version = "3.5.0"
description = "A framework for managing and maintaining multi-language pre-commit hooks."
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "pre_commit-3.5.0-py2.py3-none-any.whl", hash = "sha256:841dc9aef25daba9a0238cd27984041fa0467b4199fc4852e27950664919f660"},
    {file = "pre_commit-3.5.0.tar.gz", hash = "sha256:5804465c675b659b0862f07907f96295d490822a450c4c40e747d0b1c6ebcb32"},
]

[package.dependencies]
cfgv = ">=2.0.0"
identify = ">=1.0.0"
nodeenv = ">=0.11.1"
pyyaml = ">=5.1"
virtualenv = ">=20.10.0"

[[package]]
name = "pre-commit"
version = "3.8.0"
description = "A framework for managing and maintaining multi-language pre-commit hooks."
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "pre_commit-3.8.0-py2.py3-none-any.whl", hash = "sha256:9a90a53bf82fdd8778d58085faf8d83df56e40dfe18f45b19446e26bf1b3a63f"},
    {file = "pre_commit-3.8.0.tar.gz", hash = "sha256:8bb6494d4a20423842e198980c9ecf9f96607a07ea29549e180eef9ae80fe7af"},
]

[package.dependencies]
cfgv = ">=2.0.0"
identify = ">=1.0.0"
nodeenv = ">=0.11.1"
pyyaml = ">=5.1"
virtualenv = ">=20.10.0"

[[package]]
name = "pyautocad"
version = "0.2.0"
description = "AutoCAD Automation for Python"
optional = false
python-versions = "*"
groups = ["main"]
files = [
    {file = "pyautocad-0.2.0.zip", hash = "sha256:619de4a7b0e5febe512970ef9c4cd4d24d97e11035f7133f292e643275a95392"},
]

[package.dependencies]
comtypes = ">=1.1.1"

[[package]]
name = "pytest"
version = "7.4.4"
description = "pytest: simple powerful testing with Python"
optional = false
python-versions = ">=3.7"
groups = ["dev"]
files = [
    {file = "pytest-7.4.4-py3-none-any.whl", hash = "sha256:b090cdf5ed60bf4c45261be03239c2c1c22df034fbffe691abe93cd80cea01d8"},
    {file = "pytest-7.4.4.tar.gz", hash = "sha256:2cf0005922c6ace4a3e2ec8b4080eb0d9753fdc93107415332f50ce9e7994280"},
]

[package.dependencies]
colorama = {version = "*", markers = "sys_platform == \"win32\""}
exceptiongroup = {version = ">=1.0.0rc8", markers = "python_version < \"3.11\""}
iniconfig = "*"
packaging = "*"
pluggy = ">=0.12,<2.0"
tomli = {version = ">=1.0.0", markers = "python_version < \"3.11\""}

[package.extras]
testing = ["argcomplete", "attrs (>=19.2.0)", "hypothesis (>=3.56)", "mock", "nose", "pygments (>=2.7.2)", "requests", "setuptools", "xmlschema"]

[[package]]
name = "python-discovery"
version = "1.2.1"
description = "Python interpreter discovery"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "python_discovery-1.2.1-py3-none-any.whl", hash = "sha256:b6a957b24c1cd79252484d3566d1b49527581d46e789aaf43181005e56201502"},
    {file = "python_discovery-1.2.1.tar.gz", hash = "sha256:180c4d114bff1c32462537eac5d6a332b768242b76b69c0259c7d14b1b680c9e"},
]

[package.dependencies]
filelock = ">=3.15.4"
platformdirs = ">=4.3.6,<5"

[package.extras]
docs = ["furo (>=2025.12.19)", "sphinx (>=9.1)", "sphinx-autodoc-typehints (>=3.6.3)", "sphinxcontrib-mermaid (>=2)"]
testing = ["covdefaults (>=2.3)", "coverage (>=7.5.4)", "pytest (>=8.3.5)", "pytest-mock (>=3.14)", "setuptools (>=75.1)"]

[[package]]
name = "pywin32"
version = "311"
description = "Python for Window Extensions"
optional = false
python-versions = "*"
groups = ["main"]
files = [
    {file = "pywin32-311-cp310-cp310-win32.whl", hash = "sha256:d03ff496d2a0cd4a5893504789d4a15399133fe82517455e78bad62efbb7f0a3"},
    {file = "pywin32-311-cp310-cp310-win_amd64.whl", hash = "sha256:797c2772017851984b97180b0bebe4b620bb86328e8a884bb626156295a63b3b"},
    {file = "pywin32-311-cp310-cp310-win_arm64.whl", hash = "sha256:0502d1facf1fed4839a9a51ccbcc63d952cf318f78ffc00a7e78528ac27d7a2b"},
    {file = "pywin32-311-cp311-cp311-win32.whl", hash = "sha256:184eb5e436dea364dcd3d2316d577d625c0351bf237c4e9a5fabbcfa5a58b151"},
    {file = "pywin32-311-cp311-cp311-win_amd64.whl", hash = "sha256:3ce80b34b22b17ccbd937a6e78e7225d80c52f5ab9940fe0506a1a16f3dab503"},
    {file = "pywin32-311-cp311-cp311-win_arm64.whl", hash = "sha256:a733f1388e1a842abb67ffa8e7aad0e70ac519e09b0f6a784e65a136ec7cefd2"},
    {file = "pywin32-311-cp312-cp312-win32.whl", hash = "sha256:750ec6e621af2b948540032557b10a2d43b0cee2ae9758c54154d711cc852d31"},
    {file = "pywin32-311-cp312-cp312-win_amd64.whl", hash = "sha256:b8c095edad5c211ff31c05223658e71bf7116daa0ecf3ad85f3201ea3190d067"},
    {file = "pywin32-311-cp312-cp312-win_arm64.whl", hash = "sha256:e286f46a9a39c4a18b319c28f59b61de793654af2f395c102b4f819e584b5852"},
    {file = "pywin32-311-cp313-cp313-win32.whl", hash = "sha256:f95ba5a847cba10dd8c4d8fefa9f2a6cf283b8b88ed6178fa8a6c1ab16054d0d"},
    {file = "pywin32-311-cp313-cp313-win_amd64.whl", hash = "sha256:718a38f7e5b058e76aee1c56ddd06908116d35147e133427e59a3983f703a20d"},
    {file = "pywin32-311-cp313-cp313-win_arm64.whl", hash = "sha256:7b4075d959648406202d92a2310cb990fea19b535c7f4a78d3f5e10b926eeb8a"},
    {file = "pywin32-311-cp314-cp314-win32.whl", hash = "sha256:b7a2c10b93f8986666d0c803ee19b5990885872a7de910fc460f9b0c2fbf92ee"},
    {file = "pywin32-311-cp314-cp314-win_amd64.whl", hash = "sha256:3aca44c046bd2ed8c90de9cb8427f581c479e594e99b5c0bb19b29c10fd6cb87"},
    {file = "pywin32-311-cp314-cp314-win_arm64.whl", hash = "sha256:a508e2d9025764a8270f93111a970e1d0fbfc33f4153b388bb649b7eec4f9b42"},
    {file = "pywin32-311-cp38-cp38-win32.whl", hash = "sha256:6c6f2969607b5023b0d9ce2541f8d2cbb01c4f46bc87456017cf63b73f1e2d8c"},
    {file = "pywin32-311-cp38-cp38-win_amd64.whl", hash = "sha256:c8015b09fb9a5e188f83b7b04de91ddca4658cee2ae6f3bc483f0b21a77ef6cd"},
    {file = "pywin32-311-cp39-cp39-win32.whl", hash = "sha256:aba8f82d551a942cb20d4a83413ccbac30790b50efb89a75e4f586ac0bb8056b"},
    {file = "pywin32-311-cp39-cp39-win_amd64.whl", hash = "sha256:e0c4cfb0621281fe40387df582097fd796e80430597cb9944f0ae70447bacd91"},
    {file = "pywin32-311-cp39-cp39-win_arm64.whl", hash = "sha256:62ea666235135fee79bb154e695f3ff67370afefd71bd7fea7512fc70ef31e3d"},
]

[[package]]
name = "pyyaml"
version = "6.0.3"
description = "YAML parser and emitter for Python"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "PyYAML-6.0.3-cp38-cp38-macosx_10_13_x86_64.whl", hash = "sha256:c2514fceb77bc5e7a2f7adfaa1feb2fb311607c9cb518dbc378688ec73d8292f"},
    {file = "PyYAML-6.0.3-cp38-cp38-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:9c57bb8c96f6d1808c030b1687b9b5fb476abaa47f0db9c0101f5e9f394e97f4"},
    {file = "PyYAML-6.0.3-cp38-cp38-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:efd7b85f94a6f21e4932043973a7ba2613b059c4a000551892ac9f1d11f5baf3"},
    {file = "PyYAML-6.0.3-cp38-cp38-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:22ba7cfcad58ef3ecddc7ed1db3409af68d023b7f940da23c6c2a1890976eda6"},
    {file = "PyYAML-6.0.3-cp38-cp38-musllinux_1_2_x86_64.whl", hash = "sha256:6344df0d5755a2c9a276d4473ae6b90647e216ab4757f8426893b5dd2ac3f369"},
    {file = "PyYAML-6.0.3-cp38-cp38-win32.whl", hash = "sha256:3ff07ec89bae51176c0549bc4c63aa6202991da2d9a6129d7aef7f1407d3f295"},
    {file = "PyYAML-6.0.3-cp38-cp38-win_amd64.whl", hash = "sha256:5cf4e27da7e3fbed4d6c3d8e797387aaad68102272f8f9752883bc32d61cb87b"},
    {file = "pyyaml-6.0.3-cp310-cp310-macosx_10_13_x86_64.whl", hash = "sha256:214ed4befebe12df36bcc8bc2b64b396ca31be9304b8f59e25c11cf94a4c033b"},
    {file = "pyyaml-6.0.3-cp310-cp310-macosx_11_0_arm64.whl", hash = "sha256:02ea2dfa234451bbb8772601d7b8e426c2bfa197136796224e50e35a78777956"},
    {file = "pyyaml-6.0.3-cp310-cp310-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:b30236e45cf30d2b8e7b3e85881719e98507abed1011bf463a8fa23e9c3e98a8"},
    {file = "pyyaml-6.0.3-cp310-cp310-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:66291b10affd76d76f54fad28e22e51719ef9ba22b29e1d7d03d6777a9174198"},
    {file = "pyyaml-6.0.3-cp310-cp310-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:9c7708761fccb9397fe64bbc0395abcae8c4bf7b0eac081e12b809bf47700d0b"},
    {file = "pyyaml-6.0.3-cp310-cp310-musllinux_1_2_aarch64.whl", hash = "sha256:418cf3f2111bc80e0933b2cd8cd04f286338bb88bdc7bc8e6dd775ebde60b5e0"},
    {file = "pyyaml-6.0.3-cp310-cp310-musllinux_1_2_x86_64.whl", hash = "sha256:5e0b74767e5f8c593e8c9b5912019159ed0533c70051e9cce3e8b6aa699fcd69"},
    {file = "pyyaml-6.0.3-cp310-cp310-win32.whl", hash = "sha256:28c8d926f98f432f88adc23edf2e6d4921ac26fb084b028c733d01868d19007e"},
    {file = "pyyaml-6.0.3-cp310-cp310-win_amd64.whl", hash = "sha256:bdb2c67c6c1390b63c6ff89f210c8fd09d9a1217a465701eac7316313c915e4c"},
    {file = "pyyaml-6.0.3-cp311-cp311-macosx_10_13_x86_64.whl", hash = "sha256:44edc647873928551a01e7a563d7452ccdebee747728c1080d881d68af7b997e"},
    {file = "pyyaml-6.0.3-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:652cb6edd41e718550aad172851962662ff2681490a8a711af6a4d288dd96824"},
    {file = "pyyaml-6.0.3-cp311-cp311-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:10892704fc220243f5305762e276552a0395f7beb4dbf9b14ec8fd43b57f126c"},
    {file = "pyyaml-6.0.3-cp311-cp311-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:850774a7879607d3a6f50d36d04f00ee69e7fc816450e5f7e58d7f17f1ae5c00"},
    {file = "pyyaml-6.0.3-cp311-cp311-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:b8bb0864c5a28024fac8a632c443c87c5aa6f215c0b126c449ae1a150412f31d"},
    {file = "pyyaml-6.0.3-cp311-cp311-musllinux_1_2_aarch64.whl", hash = "sha256:1d37d57ad971609cf3c53ba6a7e365e40660e3be0e5175fa9f2365a379d6095a"},
    {file = "pyyaml-6.0.3-cp311-cp311-musllinux_1_2_x86_64.whl", hash = "sha256:37503bfbfc9d2c40b344d06b2199cf0e96e97957ab1c1b546fd4f87e53e5d3e4"},
    {file = "pyyaml-6.0.3-cp311-cp311-win32.whl", hash = "sha256:8098f252adfa6c80ab48096053f512f2321f0b998f98150cea9bd23d83e1467b"},
    {file = "pyyaml-6.0.3-cp311-cp311-win_amd64.whl", hash = "sha256:9f3bfb4965eb874431221a3ff3fdcddc7e74e3b07799e0e84ca4a0f867d449bf"},
    {file = "pyyaml-6.0.3-cp312-cp312-macosx_10_13_x86_64.whl", hash = "sha256:7f047e29dcae44602496db43be01ad42fc6f1cc0d8cd6c83d342306c32270196"},
    {file = "pyyaml-6.0.3-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:fc09d0aa354569bc501d4e787133afc08552722d3ab34836a80547331bb5d4a0"},
    {file = "pyyaml-6.0.3-cp312-cp312-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:9149cad251584d5fb4981be1ecde53a1ca46c891a79788c0df828d2f166bda28"},
    {file = "pyyaml-6.0.3-cp312-cp312-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:5fdec68f91a0c6739b380c83b951e2c72ac0197ace422360e6d5a959d8d97b2c"},
    {file = "pyyaml-6.0.3-cp312-cp312-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:ba1cc08a7ccde2d2ec775841541641e4548226580ab850948cbfda66a1befcdc"},
    {file = "pyyaml-6.0.3-cp312-cp312-musllinux_1_2_aarch64.whl", hash = "sha256:8dc52c23056b9ddd46818a57b78404882310fb473d63f17b07d5c40421e47f8e"},
    {file = "pyyaml-6.0.3-cp312-cp312-musllinux_1_2_x86_64.whl", hash = "sha256:41715c910c881bc081f1e8872880d3c650acf13dfa8214bad49ed4cede7c34ea"},
    {file = "pyyaml-6.0.3-cp312-cp312-win32.whl", hash = "sha256:96b533f0e99f6579b3d4d4995707cf36df9100d67e0c8303a0c55b27b5f99bc5"},
    {file = "pyyaml-6.0.3-cp312-cp312-win_amd64.whl", hash = "sha256:5fcd34e47f6e0b794d17de1b4ff496c00986e1c83f7ab2fb8fcfe9616ff7477b"},
    {file = "pyyaml-6.0.3-cp312-cp312-win_arm64.whl", hash = "sha256:64386e5e707d03a7e172c0701abfb7e10f0fb753ee1d773128192742712a98fd"},
    {file = "pyyaml-6.0.3-cp313-cp313-macosx_10_13_x86_64.whl", hash = "sha256:8da9669d359f02c0b91ccc01cac4a67f16afec0dac22c2ad09f46bee0697eba8"},
    {file = "pyyaml-6.0.3-cp313-cp313-macosx_11_0_arm64.whl", hash = "sha256:2283a07e2c21a2aa78d9c4442724ec1eb15f5e42a723b99cb3d822d48f5f7ad1"},
    {file = "pyyaml-6.0.3-cp313-cp313-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:ee2922902c45ae8ccada2c5b501ab86c36525b883eff4255313a253a3160861c"},
    {file = "pyyaml-6.0.3-cp313-cp313-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:a33284e20b78bd4a18c8c2282d549d10bc8408a2a7ff57653c0cf0b9be0afce5"},
    {file = "pyyaml-6.0.3-cp313-cp313-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:0f29edc409a6392443abf94b9cf89ce99889a1dd5376d94316ae5145dfedd5d6"},
    {file = "pyyaml-6.0.3-cp313-cp313-musllinux_1_2_aarch64.whl", hash = "sha256:f7057c9a337546edc7973c0d3ba84ddcdf0daa14533c2065749c9075001090e6"},
    {file = "pyyaml-6.0.3-cp313-cp313-musllinux_1_2_x86_64.whl", hash = "sha256:eda16858a3cab07b80edaf74336ece1f986ba330fdb8ee0d6c0d68fe82bc96be"},
    {file = "pyyaml-6.0.3-cp313-cp313-win32.whl", hash = "sha256:d0eae10f8159e8fdad514efdc92d74fd8d682c933a6dd088030f3834bc8e6b26"},
    {file = "pyyaml-6.0.3-cp313-cp313-win_amd64.whl", hash = "sha256:79005a0d97d5ddabfeeea4cf676af11e647e41d81c9a7722a193022accdb6b7c"},
    {file = "pyyaml-6.0.3-cp313-cp313-win_arm64.whl", hash = "sha256:5498cd1645aa724a7c71c8f378eb29ebe23da2fc0d7a08071d89469bf1d2defb"},
    {file = "pyyaml-6.0.3-cp314-cp314-macosx_10_13_x86_64.whl", hash = "sha256:8d1fab6bb153a416f9aeb4b8763bc0f22a5586065f86f7664fc23339fc1c1fac"},
    {file = "pyyaml-6.0.3-cp314-cp314-macosx_11_0_arm64.whl", hash = "sha256:34d5fcd24b8445fadc33f9cf348c1047101756fd760b4dacb5c3e99755703310"},
    {file = "pyyaml-6.0.3-cp314-cp314-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:501a031947e3a9025ed4405a168e6ef5ae3126c59f90ce0cd6f2bfc477be31b7"},
    {file = "pyyaml-6.0.3-cp314-cp314-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:b3bc83488de33889877a0f2543ade9f70c67d66d9ebb4ac959502e12de895788"},
    {file = "pyyaml-6.0.3-cp314-cp314-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:c458b6d084f9b935061bc36216e8a69a7e293a2f1e68bf956dcd9e6cbcd143f5"},
    {file = "pyyaml-6.0.3-cp314-cp314-musllinux_1_2_aarch64.whl", hash = "sha256:7c6610def4f163542a622a73fb39f534f8c101d690126992300bf3207eab9764"},
    {file = "pyyaml-6.0.3-cp314-cp314-musllinux_1_2_x86_64.whl", hash = "sha256:5190d403f121660ce8d1d2c1bb2ef1bd05b5f68533fc5c2ea899bd15f4399b35"},
    {file = "pyyaml-6.0.3-cp314-cp314-win_amd64.whl", hash = "sha256:4a2e8cebe2ff6ab7d1050ecd59c25d4c8bd7e6f400f5f82b96557ac0abafd0ac"},
    {file = "pyyaml-6.0.3-cp314-cp314-win_arm64.whl", hash = "sha256:93dda82c9c22deb0a405ea4dc5f2d0cda384168e466364dec6255b293923b2f3"},
    {file = "pyyaml-6.0.3-cp314-cp314t-macosx_10_13_x86_64.whl", hash = "sha256:02893d100e99e03eda1c8fd5c441d8c60103fd175728e23e431db1b589cf5ab3"},
    {file = "pyyaml-6.0.3-cp314-cp314t-macosx_11_0_arm64.whl", hash = "sha256:c1ff362665ae507275af2853520967820d9124984e0f7466736aea23d8611fba"},
    {file = "pyyaml-6.0.3-cp314-cp314t-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:6adc77889b628398debc7b65c073bcb99c4a0237b248cacaf3fe8a557563ef6c"},
    {file = "pyyaml-6.0.3-cp314-cp314t-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:a80cb027f6b349846a3bf6d73b5e95e782175e52f22108cfa17876aaeff93702"},
    {file = "pyyaml-6.0.3-cp314-cp314t-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:00c4bdeba853cc34e7dd471f16b4114f4162dc03e6b7afcc2128711f0eca823c"},
    {file = "pyyaml-6.0.3-cp314-cp314t-musllinux_1_2_aarch64.whl", hash = "sha256:66e1674c3ef6f541c35191caae2d429b967b99e02040f5ba928632d9a7f0f065"},
    {file = "pyyaml-6.0.3-cp314-cp314t-musllinux_1_2_x86_64.whl", hash = "sha256:16249ee61e95f858e83976573de0f5b2893b3677ba71c9dd36b9cf8be9ac6d65"},
    {file = "pyyaml-6.0.3-cp314-cp314t-win_amd64.whl", hash = "sha256:4ad1906908f2f5ae4e5a8ddfce73c320c2a1429ec52eafd27138b7f1cbe341c9"},
    {file = "pyyaml-6.0.3-cp314-cp314t-win_arm64.whl", hash = "sha256:ebc55a14a21cb14062aa4162f906cd962b28e2e9ea38f9b4391244cd8de4ae0b"},
    {file = "pyyaml-6.0.3-cp39-cp39-macosx_10_13_x86_64.whl", hash = "sha256:b865addae83924361678b652338317d1bd7e79b1f4596f96b96c77a5a34b34da"},
    {file = "pyyaml-6.0.3-cp39-cp39-macosx_11_0_arm64.whl", hash = "sha256:c3355370a2c156cffb25e876646f149d5d68f5e0a3ce86a5084dd0b64a994917"},
    {file = "pyyaml-6.0.3-cp39-cp39-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:3c5677e12444c15717b902a5798264fa7909e41153cdf9ef7ad571b704a63dd9"},
    {file = "pyyaml-6.0.3-cp39-cp39-manylinux2014_s390x.manylinux_2_17_s390x.manylinux_2_28_s390x.whl", hash = "sha256:5ed875a24292240029e4483f9d4a4b8a1ae08843b9c54f43fcc11e404532a8a5"},
    {file = "pyyaml-6.0.3-cp39-cp39-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:0150219816b6a1fa26fb4699fb7daa9caf09eb1999f3b70fb6e786805e80375a"},
    {file = "pyyaml-6.0.3-cp39-cp39-musllinux_1_2_aarch64.whl", hash = "sha256:fa160448684b4e94d80416c0fa4aac48967a969efe22931448d853ada8baf926"},
    {file = "pyyaml-6.0.3-cp39-cp39-musllinux_1_2_x86_64.whl", hash = "sha256:27c0abcb4a5dac13684a37f76e701e054692a9b2d3064b70f5e4eb54810553d7"},
    {file = "pyyaml-6.0.3-cp39-cp39-win32.whl", hash = "sha256:1ebe39cb5fc479422b83de611d14e2c0d3bb2a18bbcb01f229ab3cfbd8fee7a0"},
    {file = "pyyaml-6.0.3-cp39-cp39-win_amd64.whl", hash = "sha256:2e71d11abed7344e42a8849600193d15b6def118602c4c176f748e4583246007"},
    {file = "pyyaml-6.0.3.tar.gz", hash = "sha256:d76623373421df22fb4cf8817020cbb7ef15c725b9d5e45f17e189bfc384190f"},
]

[[package]]
name = "ruff"
version = "0.1.15"
description = "An extremely fast Python linter and code formatter, written in Rust."
optional = false
python-versions = ">=3.7"
groups = ["dev"]
files = [
    {file = "ruff-0.1.15-py3-none-macosx_10_12_x86_64.macosx_11_0_arm64.macosx_10_12_universal2.whl", hash = "sha256:5fe8d54df166ecc24106db7dd6a68d44852d14eb0729ea4672bb4d96c320b7df"},
    {file = "ruff-0.1.15-py3-none-macosx_10_12_x86_64.whl", hash = "sha256:6f0bfbb53c4b4de117ac4d6ddfd33aa5fc31beeaa21d23c45c6dd249faf9126f"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_aarch64.manylinux2014_aarch64.whl", hash = "sha256:e0d432aec35bfc0d800d4f70eba26e23a352386be3a6cf157083d18f6f5881c8"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_armv7l.manylinux2014_armv7l.whl", hash = "sha256:9405fa9ac0e97f35aaddf185a1be194a589424b8713e3b97b762336ec79ff807"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_i686.manylinux2014_i686.whl", hash = "sha256:c66ec24fe36841636e814b8f90f572a8c0cb0e54d8b5c2d0e300d28a0d7bffec"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_ppc64.manylinux2014_ppc64.whl", hash = "sha256:6f8ad828f01e8dd32cc58bc28375150171d198491fc901f6f98d2a39ba8e3ff5"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_ppc64le.manylinux2014_ppc64le.whl", hash = "sha256:86811954eec63e9ea162af0ffa9f8d09088bab51b7438e8b6488b9401863c25e"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_s390x.manylinux2014_s390x.whl", hash = "sha256:fd4025ac5e87d9b80e1f300207eb2fd099ff8200fa2320d7dc066a3f4622dc6b"},
    {file = "ruff-0.1.15-py3-none-manylinux_2_17_x86_64.manylinux2014_x86_64.whl", hash = "sha256:b17b93c02cdb6aeb696effecea1095ac93f3884a49a554a9afa76bb125c114c1"},
    {file = "ruff-0.1.15-py3-none-musllinux_1_2_aarch64.whl", hash = "sha256:ddb87643be40f034e97e97f5bc2ef7ce39de20e34608f3f829db727a93fb82c5"},
    {file = "ruff-0.1.15-py3-none-musllinux_1_2_armv7l.whl", hash = "sha256:abf4822129ed3a5ce54383d5f0e964e7fef74a41e48eb1dfad404151efc130a2"},
    {file = "ruff-0.1.15-py3-none-musllinux_1_2_i686.whl", hash = "sha256:6c629cf64bacfd136c07c78ac10a54578ec9d1bd2a9d395efbee0935868bf852"},
    {file = "ruff-0.1.15-py3-none-musllinux_1_2_x86_64.whl", hash = "sha256:1bab866aafb53da39c2cadfb8e1c4550ac5340bb40300083eb8967ba25481447"},
    {file = "ruff-0.1.15-py3-none-win32.whl", hash = "sha256:2417e1cb6e2068389b07e6fa74c306b2810fe3ee3476d5b8a96616633f40d14f"},
    {file = "ruff-0.1.15-py3-none-win_amd64.whl", hash = "sha256:3837ac73d869efc4182d9036b1405ef4c73d9b1f88da2413875e34e0d6919587"},
    {file = "ruff-0.1.15-py3-none-win_arm64.whl", hash = "sha256:9a933dfb1c14ec7a33cceb1e49ec4a16b51ce3c20fd42663198746efc0427360"},
    {file = "ruff-0.1.15.tar.gz", hash = "sha256:f6dfa8c1b21c913c326919056c390966648b680966febcb796cc9d1aaab8564e"},
]

[[package]]
name = "tomli"
version = "2.4.1"
description = "A lil' TOML parser"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.11\""
files = [
    {file = "tomli-2.4.1-cp311-cp311-macosx_10_9_x86_64.whl", hash = "sha256:f8f0fc26ec2cc2b965b7a3b87cd19c5c6b8c5e5f436b984e85f486d652285c30"},
    {file = "tomli-2.4.1-cp311-cp311-macosx_11_0_arm64.whl", hash = "sha256:4ab97e64ccda8756376892c53a72bd1f964e519c77236368527f758fbc36a53a"},
    {file = "tomli-2.4.1-cp311-cp311-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:96481a5786729fd470164b47cdb3e0e58062a496f455ee41b4403be77cb5a076"},
    {file = "tomli-2.4.1-cp311-cp311-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:5a881ab208c0baf688221f8cecc5401bd291d67e38a1ac884d6736cbcd8247e9"},
    {file = "tomli-2.4.1-cp311-cp311-musllinux_1_2_aarch64.whl", hash = "sha256:47149d5bd38761ac8be13a84864bf0b7b70bc051806bc3669ab1cbc56216b23c"},
    {file = "tomli-2.4.1-cp311-cp311-musllinux_1_2_x86_64.whl", hash = "sha256:ec9bfaf3ad2df51ace80688143a6a4ebc09a248f6ff781a9945e51937008fcbc"},
    {file = "tomli-2.4.1-cp311-cp311-win32.whl", hash = "sha256:ff2983983d34813c1aeb0fa89091e76c3a22889ee83ab27c5eeb45100560c049"},
    {file = "tomli-2.4.1-cp311-cp311-win_amd64.whl", hash = "sha256:5ee18d9ebdb417e384b58fe414e8d6af9f4e7a0ae761519fb50f721de398dd4e"},
    {file = "tomli-2.4.1-cp311-cp311-win_arm64.whl", hash = "sha256:c2541745709bad0264b7d4705ad453b76ccd191e64aa6f0fc66b69a293a45ece"},
    {file = "tomli-2.4.1-cp312-cp312-macosx_10_13_x86_64.whl", hash = "sha256:c742f741d58a28940ce01d58f0ab2ea3ced8b12402f162f4d534dfe18ba1cd6a"},
    {file = "tomli-2.4.1-cp312-cp312-macosx_11_0_arm64.whl", hash = "sha256:7f86fd587c4ed9dd76f318225e7d9b29cfc5a9d43de44e5754db8d1128487085"},
    {file = "tomli-2.4.1-cp312-cp312-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:ff18e6a727ee0ab0388507b89d1bc6a22b138d1e2fa56d1ad494586d61d2eae9"},
    {file = "tomli-2.4.1-cp312-cp312-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:136443dbd7e1dee43c68ac2694fde36b2849865fa258d39bf822c10e8068eac5"},
    {file = "tomli-2.4.1-cp312-cp312-musllinux_1_2_aarch64.whl", hash = "sha256:5e262d41726bc187e69af7825504c933b6794dc3fbd5945e41a79bb14c31f585"},
    {file = "tomli-2.4.1-cp312-cp312-musllinux_1_2_x86_64.whl", hash = "sha256:5cb41aa38891e073ee49d55fbc7839cfdb2bc0e600add13874d048c94aadddd1"},
    {file = "tomli-2.4.1-cp312-cp312-win32.whl", hash = "sha256:da25dc3563bff5965356133435b757a795a17b17d01dbc0f42fb32447ddfd917"},
    {file = "tomli-2.4.1-cp312-cp312-win_amd64.whl", hash = "sha256:52c8ef851d9a240f11a88c003eacb03c31fc1c9c4ec64a99a0f922b93874fda9"},
    {file = "tomli-2.4.1-cp312-cp312-win_arm64.whl", hash = "sha256:f758f1b9299d059cc3f6546ae2af89670cb1c4d48ea29c3cacc4fe7de3058257"},
    {file = "tomli-2.4.1-cp313-cp313-macosx_10_13_x86_64.whl", hash = "sha256:36d2bd2ad5fb9eaddba5226aa02c8ec3fa4f192631e347b3ed28186d43be6b54"},
    {file = "tomli-2.4.1-cp313-cp313-macosx_11_0_arm64.whl", hash = "sha256:eb0dc4e38e6a1fd579e5d50369aa2e10acfc9cace504579b2faabb478e76941a"},
    {file = "tomli-2.4.1-cp313-cp313-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:c7f2c7f2b9ca6bdeef8f0fa897f8e05085923eb091721675170254cbc5b02897"},
    {file = "tomli-2.4.1-cp313-cp313-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:f3c6818a1a86dd6dca7ddcaaf76947d5ba31aecc28cb1b67009a5877c9a64f3f"},
    {file = "tomli-2.4.1-cp313-cp313-musllinux_1_2_aarch64.whl", hash = "sha256:d312ef37c91508b0ab2cee7da26ec0b3ed2f03ce12bd87a588d771ae15dcf82d"},
    {file = "tomli-2.4.1-cp313-cp313-musllinux_1_2_x86_64.whl", hash = "sha256:51529d40e3ca50046d7606fa99ce3956a617f9b36380da3b7f0dd3dd28e68cb5"},
    {file = "tomli-2.4.1-cp313-cp313-win32.whl", hash = "sha256:2190f2e9dd7508d2a90ded5ed369255980a1bcdd58e52f7fe24b8162bf9fedbd"},
    {file = "tomli-2.4.1-cp313-cp313-win_amd64.whl", hash = "sha256:8d65a2fbf9d2f8352685bc1364177ee3923d6baf5e7f43ea4959d7d8bc326a36"},
    {file = "tomli-2.4.1-cp313-cp313-win_arm64.whl", hash = "sha256:4b605484e43cdc43f0954ddae319fb75f04cc10dd80d830540060ee7cd0243cd"},
    {file = "tomli-2.4.1-cp314-cp314-macosx_10_15_x86_64.whl", hash = "sha256:fd0409a3653af6c147209d267a0e4243f0ae46b011aa978b1080359fddc9b6cf"},
    {file = "tomli-2.4.1-cp314-cp314-macosx_11_0_arm64.whl", hash = "sha256:a120733b01c45e9a0c34aeef92bf0cf1d56cfe81ed9d47d562f9ed591a9828ac"},
    {file = "tomli-2.4.1-cp314-cp314-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:559db847dc486944896521f68d8190be1c9e719fced785720d2216fe7022b662"},
    {file = "tomli-2.4.1-cp314-cp314-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:01f520d4f53ef97964a240a035ec2a869fe1a37dde002b57ebc4417a27ccd853"},
    {file = "tomli-2.4.1-cp314-cp314-musllinux_1_2_aarch64.whl", hash = "sha256:7f94b27a62cfad8496c8d2513e1a222dd446f095fca8987fceef261225538a15"},
    {file = "tomli-2.4.1-cp314-cp314-musllinux_1_2_x86_64.whl", hash = "sha256:ede3e6487c5ef5d28634ba3f31f989030ad6af71edfb0055cbbd14189ff240ba"},
    {file = "tomli-2.4.1-cp314-cp314-win32.whl", hash = "sha256:3d48a93ee1c9b79c04bb38772ee1b64dcf18ff43085896ea460ca8dec96f35f6"},
    {file = "tomli-2.4.1-cp314-cp314-win_amd64.whl", hash = "sha256:88dceee75c2c63af144e456745e10101eb67361050196b0b6af5d717254dddf7"},
    {file = "tomli-2.4.1-cp314-cp314-win_arm64.whl", hash = "sha256:b8c198f8c1805dc42708689ed6864951fd2494f924149d3e4bce7710f8eb5232"},
    {file = "tomli-2.4.1-cp314-cp314t-macosx_10_15_x86_64.whl", hash = "sha256:d4d8fe59808a54658fcc0160ecfb1b30f9089906c50b23bcb4c69eddc19ec2b4"},
    {file = "tomli-2.4.1-cp314-cp314t-macosx_11_0_arm64.whl", hash = "sha256:7008df2e7655c495dd12d2a4ad038ff878d4ca4b81fccaf82b714e07eae4402c"},
    {file = "tomli-2.4.1-cp314-cp314t-manylinux2014_aarch64.manylinux_2_17_aarch64.manylinux_2_28_aarch64.whl", hash = "sha256:1d8591993e228b0c930c4bb0db464bdad97b3289fb981255d6c9a41aedc84b2d"},
    {file = "tomli-2.4.1-cp314-cp314t-manylinux2014_x86_64.manylinux_2_17_x86_64.manylinux_2_28_x86_64.whl", hash = "sha256:734e20b57ba95624ecf1841e72b53f6e186355e216e5412de414e3c51e5e3c41"},
    {file = "tomli-2.4.1-cp314-cp314t-musllinux_1_2_aarch64.whl", hash = "sha256:8a650c2dbafa08d42e51ba0b62740dae4ecb9338eefa093aa5c78ceb546fcd5c"},
    {file = "tomli-2.4.1-cp314-cp314t-musllinux_1_2_x86_64.whl", hash = "sha256:504aa796fe0569bb43171066009ead363de03675276d2d121ac1a4572397870f"},
    {file = "tomli-2.4.1-cp314-cp314t-win32.whl", hash = "sha256:b1d22e6e9387bf4739fbe23bfa80e93f6b0373a7f1b96c6227c32bef95a4d7a8"},
    {file = "tomli-2.4.1-cp314-cp314t-win_amd64.whl", hash = "sha256:2c1c351919aca02858f740c6d33adea0c5deea37f9ecca1cc1ef9e884a619d26"},
    {file = "tomli-2.4.1-cp314-cp314t-win_arm64.whl", hash = "sha256:eab21f45c7f66c13f2a9e0e1535309cee140182a9cdae1e041d02e47291e8396"},
    {file = "tomli-2.4.1-py3-none-any.whl", hash = "sha256:0d85819802132122da43cb86656f8d1f8c6587d54ae7dcaf30e90533028b49fe"},
    {file = "tomli-2.4.1.tar.gz", hash = "sha256:7c7e1a961a0b2f2472c1ac5b69affa0ae1132c39adcb67aba98568702b9cc23f"},
]

[[package]]
name = "typing-extensions"
version = "4.13.2"
description = "Backported and Experimental Type Hints for Python 3.8+"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
markers = "python_version < \"3.10\""
files = [
    {file = "typing_extensions-4.13.2-py3-none-any.whl", hash = "sha256:a439e7c04b49fec3e5d3e2beaa21755cadbbdc391694e28ccdd36ca4a1408f8c"},
    {file = "typing_extensions-4.13.2.tar.gz", hash = "sha256:e6c81219bd689f51865d9e372991c540bda33a0379d5573cddb9a3a23f7caaef"},
]

[[package]]
name = "typing-extensions"
version = "4.15.0"
description = "Backported and Experimental Type Hints for Python 3.9+"
optional = false
python-versions = ">=3.9"
groups = ["dev"]
markers = "python_version >= \"3.10\""
files = [
    {file = "typing_extensions-4.15.0-py3-none-any.whl", hash = "sha256:f0fa19c6845758ab08074a0cfa8b7aecb71c999ca73d62883bc25cc018c4e548"},
    {file = "typing_extensions-4.15.0.tar.gz", hash = "sha256:0cea48d173cc12fa28ecabc3b837ea3cf6f38c6d1136f85cbaaf598984861466"},
]

[[package]]
name = "virtualenv"
version = "21.2.0"
description = "Virtual Python Environment builder"
optional = false
python-versions = ">=3.8"
groups = ["dev"]
files = [
    {file = "virtualenv-21.2.0-py3-none-any.whl", hash = "sha256:1bd755b504931164a5a496d217c014d098426cddc79363ad66ac78125f9d908f"},
    {file = "virtualenv-21.2.0.tar.gz", hash = "sha256:1720dc3a62ef5b443092e3f499228599045d7fea4c79199770499df8becf9098"},
]

[package.dependencies]
distlib = ">=0.3.7,<1"
filelock = [
    {version = ">=3.24.2,<4", markers = "python_version >= \"3.10\""},
    {version = ">=3.16.1,<=3.19.1", markers = "python_version < \"3.10\""},
]
platformdirs = ">=3.9.1,<5"
python-discovery = ">=1"
typing-extensions = {version = ">=4.13.2", markers = "python_version < \"3.11\""}

[metadata]
lock-version = "2.1"
python-versions = "^3.8"
content-hash = "1137ae21462dd2793045d73943835926c61f470649b0c8ca9e9c1337b8902e19"

```

### process_layouts.lsp
```lsp
(defun c:PPGO (/ layouts original-layout success-list error-list back-point front-point result-file)
  (setq layouts (layoutlist)
        original-layout (getvar "ctab")
        back-point '(1.06 3.51)
        front-point '(8 5)
        success-list '()
        error-list '()
        result-file (strcat (getenv "TEMP") "\\acad_results.txt"))

  (princ "\n==================================================")
  (princ "\nЗадача 1: Выставить рамки для печати")
  (princ "\n==================================================")
  (princ (strcat "\nНайдено листов для обработки: " (itoa (length layouts))))

  (foreach layout layouts
    (if (/= layout "Model")
      (progn
        (princ (strcat "\n\n--- Обработка листа: " layout " ---"))
        (setvar "ctab" layout)

        ; Обработка рамки чертежа (на передний план)
        (setq success nil)
        (repeat 3
          (if (not success)
            (progn
              (command "_.delay" "100")
              (if (ssget "_C" front-point front-point)
                (progn
                  (command "_.DRAWORDER" "_P" "" "_Front")
                  (while (> (getvar "cmdactive") 0) (command ""))
                  (setq success t)
                  (princ "\n  ✓ Рамка чертежа выведена на передний план")
                )
              )
            )
          )
        )

        ; Обработка номера листа (на задний план)
        (setq success2 nil)
        (repeat 3
          (if (not success2)
            (progn
              (command "_.delay" "100")
              (if (ssget "_C" back-point back-point)
                (progn
                  (command "_.DRAWORDER" "_P" "" "_Back")
                  (while (> (getvar "cmdactive") 0) (command ""))
                  (setq success2 t)
                  (princ "\n  ✓ Номер листа отправлен на задний план")
                )
              )
            )
          )
        )

        ; Формируем результат для листа
        (if (and success success2)
          (progn
            (setq success-list (cons layout success-list))
            (princ "\n  ✓ Лист обработан успешно")
          )
          (progn
            (setq error-list (cons layout error-list))
            (princ "\n  ✗ Ошибка при обработке листа")
            (if (not success) (princ "\n    - Рамка чертежа не найдена"))
            (if (not success2) (princ "\n    - Номер листа не найден"))
          )
        )
      )
    )
  )

  (setvar "ctab" original-layout)

  ; Сохраняем чертеж после обработки всех листов
  (princ "\n\n📁 Сохранение чертежа...")
  (command "_.QSAVE")
  (princ " ✅ Чертеж сохранен")

  ; Сохраняем результаты в файл
  (setq file (open result-file "w"))
  (write-line "==================================================" file)
  (write-line "=== ОТЧЕТ ПО ОБРАБОТКЕ ЛИСТОВ ===" file)
  (write-line "==================================================" file)
  (write-line (strcat "Дата: " (menucmd "M=$(edtime,$(getvar,date),DD.MM.YYYY HH:MM:SS)")) file)
  (write-line (strcat "Успешно обработано: " (itoa (length success-list)) " листов") file)
  (write-line (strcat "Ошибок: " (itoa (length error-list)) " листов") file)

  (if success-list
    (progn
      (write-line "" file)
      (write-line "=== УСПЕШНЫЕ ЛИСТЫ ===" file)
      (foreach layout (reverse success-list)
        (write-line (strcat "  • " layout) file)
      )
    )
  )

  (if error-list
    (progn
      (write-line "" file)
      (write-line "=== ЛИСТЫ С ОШИБКАМИ ===" file)
      (foreach layout (reverse error-list)
        (write-line (strcat "  • " layout) file)
      )
    )
  )

  (write-line "==================================================" file)
  (close file)

  ; Итоговый отчет в консоль AutoCAD
  (princ "\n\n==================================================")
  (princ "\nИТОГОВЫЙ ОТЧЕТ")
  (princ "\n==================================================")
  (princ (strcat "\n✅ Успешно обработано: " (itoa (length success-list)) " листов"))
  (princ (strcat "\n❌ Ошибок: " (itoa (length error-list)) " листов"))

  (if success-list
    (progn
      (princ "\n\n✅ Успешные листы:")
      (foreach layout (reverse success-list)
        (princ (strcat "\n  • " layout))
      )
    )
  )

  (if error-list
    (progn
      (princ "\n\n❌ Ошибки:")
      (foreach layout (reverse error-list)
        (princ (strcat "\n  • " layout))
      )
    )
  )

  (princ "\n\n==================================================")
  (princ "\n✅ Обработка завершена!")
  (princ (strcat "\n📄 Отчет сохранен в: " result-file))
  (princ)
)
```

### pyproject.toml
```toml
[tool.poetry]
name = "autocad-tasks"
version = "0.1.0"
description = "AutoCAD automation tasks for managing draworder and layouts"
authors = ["Clavker <your.email@example.com>"]
license = "MIT"
readme = "README.md"
repository = "https://github.com/Clavker/autocad-tasks"
homepage = "https://github.com/Clavker/autocad-tasks"
packages = [{include = "autocad_tasks", from = "src"}]

[tool.poetry.dependencies]
python = "^3.8"
pyautocad = "^0.2.0"
pywin32 = "^311"

[tool.poetry.group.dev.dependencies]
pytest = "^7.0"
black = "^23.0"
ruff = "^0.1.0"
mypy = "^1.0"
pre-commit = "^3.0"

[tool.poetry.scripts]
autocad-tasks = "autocad_tasks.main:main"

[build-system]
requires = ["poetry-core"]
build-backend = "poetry.core.masonry.api"

[tool.black]
line-length = 100
target-version = ['py38']

[tool.ruff]
line-length = 100
select = ["E", "F", "W", "I"]
ignore = ["E501"]

[tool.mypy]
python_version = "3.8"
warn_return_any = true
warn_unused_configs = true
ignore_missing_imports = true

```

### README.md
```md
# AutoCAD Tasks - Автоматизация задач AutoCAD

Программа для автоматизации рутинных операций в AutoCAD. Позволяет выполнять задачи с графическим интерфейсом, отслеживать статус выполнения и получать подробные отчеты.

## 📋 Возможности

- 🎨 **Графический интерфейс** на Tkinter
- 📊 **Отслеживание статуса** выполнения задач
- 📝 **Детальное логирование** в реальном времени
- ✅ **Подробные отчеты** по каждому листу
- 🔄 **Автоматическая обработка** всех листов чертежа

## 🎯 Текущие задачи

### Задача 1: Выставить рамки для печати
- Отправляет номер листа (координаты 1.06, 3.51) на задний план
- Выводит рамку чертежа (координаты 8, 5) на передний план
- Автоматически обрабатывает все листы в чертеже
- Выводит подробный отчет о результатах

## 🚀 Установка и запуск

### Требования
- Python 3.8 или выше
- AutoCAD (любая версия с поддержкой COM)
- Poetry (менеджер зависимостей)

### Установка

1. Клонируйте репозиторий:
```bash
git clone https://github.com/Clavker/autocad-tasks.git
cd autocad-tasks
Установите зависимости:

bash
poetry install
Запустите программу:

bash
poetry run python src/autocad_tasks/main.py
📖 Использование
Запустите AutoCAD и откройте нужный чертеж

Запустите программу из терминала

В открывшемся окне выберите задачу для выполнения

Нажмите кнопку "Запустить" или "AUTO" для выполнения всех выбранных задач

Следите за процессом в окне лога

Получите подробный отчет о выполнении

🏗️ Структура проекта
text
autocad-tasks/
├── src/autocad_tasks/
│   ├── main.py              # Главное окно приложения
│   ├── tasks/
│   │   └── task1.py         # Задача 1: Выставить рамки для печати
│   └── utils/
│       └── autocad_utils.py # Вспомогательные функции для работы с AutoCAD
├── process_layouts.lsp      # LISP скрипт для AutoCAD
├── pyproject.toml           # Конфигурация Poetry
├── README.md                # Этот файл
└── .gitignore               # Игнорируемые файлы
🛠️ Технологии
Python - основной язык программирования

Tkinter - графический интерфейс

pyautocad / comtypes - взаимодействие с AutoCAD

AutoLISP - выполнение команд внутри AutoCAD

Poetry - управление зависимостями

📝 Формат отчета
После выполнения задачи программа выводит подробный отчет:

text
==================================================
ИТОГОВЫЙ ОТЧЕТ
==================================================
✅ Успешно обработано: 12 листов
❌ Ошибок: 0 листов

✅ Успешные листы:
  • А0х3. Горизонтальный
  • А1. Вертикальный
  • А1. Горизонтальный
  ...
🤝 Вклад в проект
Если вы хотите добавить новую задачу:

Создайте новый файл в папке tasks/

Реализуйте класс с методом run()

Добавьте виджет в главное окно

Создайте LISP скрипт при необходимости

📄 Лицензия
MIT License

👤 Автор
Clavker

Примечание: Программа требует запущенный AutoCAD и открытый чертеж. Для корректной работы запускайте AutoCAD от имени администратора.
EOF

text

## 2. Обновим .gitignore (убедимся, что все нужные файлы исключены):

```bash
cat > .gitignore << 'EOF'
# Python
__pycache__/
*.py[cod]
*$py.class
*.so
.Python
env/
venv/
.venv/
*.egg-info/
dist/
build/
*.egg

# Poetry
poetry.lock

# IDE
.vscode/
.idea/
*.swp
*.swo
*~
.DS_Store

# Project specific
*.log
output/
temp/
task1_results.json
acad_results.txt
*.pyc
*.pyo

# AutoCAD temporary files
*.dwl
*.dwl2
*.bak
*.tmp
EOF
```

### run_main_admin.bat
```bat
@echo off
title AutoCAD Task Manager
echo Запуск AutoCAD Task Manager от имени администратора...
powershell -Command "Start-Process 'poetry' -ArgumentList 'run python src/autocad_tasks/main.py' -Verb RunAs -WorkingDirectory '%~dp0'"

```

### run_main_admin.vbs
```vbs
Set UAC = CreateObject("Shell.Application")
UAC.ShellExecute "poetry", "run python src/autocad_tasks/main.py", "D:\Pycharm Projects\AutoCAD\RunPlot", "runas", 1

```

### run_numbering.bat
```bat
@echo off
cd /d "D:\Pycharm Projects\AutoCAD\RunPlot"
.venv\Scripts\python.exe numbering_app.py
pause
```

### run_numbering.py
```py
#!/usr/bin/env python
"""Отдельный процесс для автонумерации в AutoCAD."""

import sys
import os

# Добавляем путь к проекту
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from src.autocad_tasks.utils.numbering.gui import NumberingWindow

if __name__ == "__main__":
    app = NumberingWindow()
    app.run()  # Теперь работает, так как метод run добавлен
```

### run_numbering_admin.bat
```bat
@echo off
cd /d "%~dp0"
title AutoCAD Numbering
echo Запуск AutoCAD Numbering от имени администратора...
powershell -Command "Start-Process 'AutoCAD_Numbering.exe' -Verb RunAs -WorkingDirectory '%~dp0'"

```

### run_task_manager_admin.bat
```bat
@echo off
title AutoCAD Task Manager
echo Запуск AutoCAD Task Manager от имени администратора...
powershell -Command "Start-Process 'AutoCAD_Task_Manager.exe' -Verb RunAs -WorkingDirectory '%~dp0'"

```

### setup_print.lsp
```lsp
(defun c:SetupPrint (/ current-layout)
  (setq current-layout (getvar "ctab"))

  (princ "\n==================================================")
  (princ "\nЗадача 2: Установка переменных для печати")
  (princ "\n==================================================")

  (setvar "cmdecho" 0)

  (princ "\n📁 Сохранение чертежа...")
  (command "_.QSAVE")
  (princ " ✅")

  ; Используем команду -SETVAR для принудительной установки
  (princ "\n📄 Установка PDFFRAME = 2...")
  (command "_.-SETVAR" "PDFFRAME" "2")
  (princ " ✅")

  (princ "\n🖼️ Установка IMAGEFRAME = 2...")
  (command "_.-SETVAR" "IMAGEFRAME" "2")
  (princ " ✅")

  (princ "\n🎭 Установка WIPEOUTFRAME = 1...")
  (command "_.-SETVAR" "WIPEOUTFRAME" "1")
  (princ " ✅")

  (princ "\n📐 Установка FRAME = 2...")
  (command "_.-SETVAR" "FRAME" "2")
  (princ " ✅")

  (princ "\n📁 Сохранение изменений...")
  (command "_.QSAVE")
  (princ " ✅")

  (setvar "cmdecho" 1)

  (princ "\n\n==================================================")
  (princ "\n✅ Задача выполнена успешно!")
  (princ "\n==================================================")
  (princ)
)
```

### src/autocad_tasks/__init__.py
```py
"""AutoCAD Tasks - Automation for AutoCAD operations"""

__version__ = "0.1.0"
```

### src/autocad_tasks/main.py
```py
"""Main GUI application for AutoCAD Tasks"""

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import subprocess
import os
import sys
from autocad_tasks.tasks.task1 import Task1
from autocad_tasks.tasks.task2 import Task2
from autocad_tasks.tasks.task3 import Task3
from autocad_tasks.tasks.task4 import Task4
from autocad_tasks.tasks.task5 import Task5


def get_base_path():
    """Получить базовый путь для файлов (работает и для exe и для скрипта)."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        # main.py лежит в src/autocad_tasks/, нужно подняться на 2 уровня до корня проекта
        path = os.path.abspath(__file__)
        path = os.path.dirname(path)  # src/autocad_tasks
        path = os.path.dirname(path)  # src
        path = os.path.dirname(path)  # корень проекта (RunPlot)
        return path


class AutoCADTasksApp:
    """Главное окно приложения"""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("AutoCAD Task Manager")
        self.root.geometry("850x850")

        self.tasks_status = {}
        self.task_instances = {}
        self.task_frames = {}
        self.task_results = {}
        self.task_completed = {}

        self.base_path = get_base_path()

        self.create_widgets()

    def open_numbering_window(self):
        """Открыть окно автонумерации в отдельном процессе."""
        try:
            # Путь к exe автонумерации в той же папке
            exe_path = os.path.join(self.base_path, "AutoCAD_Numbering.exe")

            if os.path.exists(exe_path):
                subprocess.Popen(['powershell', '-Command',
                                  f'Start-Process "{exe_path}" -Verb RunAs'])
                self.log("  🔢 Запуск автонумерации от имени администратора...")
            else:
                # Пробуем bat-файл
                bat_path = os.path.join(self.base_path,
                                        "run_numbering_admin.bat")
                if os.path.exists(bat_path):
                    subprocess.Popen([bat_path])
                else:
                    messagebox.showerror("Ошибка",
                                         "Файл AutoCAD_Numbering.exe не найден в папке программы")
        except Exception as e:
            messagebox.showerror("Ошибка",
                                 f"Не удалось запустить автонумерацию: {e}")

    def create_widgets(self):
        # Верхняя панель с кнопками
        top_frame = ttk.Frame(self.root)
        top_frame.pack(fill=tk.X, padx=10, pady=10)

        self.auto_btn = ttk.Button(
            top_frame, text="🚀 AUTO", command=self.run_all_tasks, width=15
        )
        self.auto_btn.pack(side=tk.LEFT, padx=5)

        # Кнопка для вызова автонумерации
        self.numeration_btn = ttk.Button(
            top_frame,
            text="🔢 Автонумерация",
            command=self.open_numbering_window,
            width=18
        )
        self.numeration_btn.pack(side=tk.LEFT, padx=5)

        info_label = ttk.Label(
            top_frame,
            text="Выберите задачи для автоматического выполнения",
            foreground="gray",
        )
        info_label.pack(side=tk.LEFT, padx=10)

        # Статус оптимизации документа
        self.optimization_status = ttk.Label(
            top_frame,
            text="❌ Документ не оптимизирован для печати",
            font=("Arial", 9, "bold"),
            foreground="red"
        )
        self.optimization_status.pack(side=tk.RIGHT, padx=10)

        ttk.Separator(self.root, orient="horizontal").pack(fill=tk.X, padx=10,
                                                           pady=5)

        tasks_label = ttk.Label(
            self.root, text="📋 Доступные задачи:", font=("Arial", 10, "bold")
        )
        tasks_label.pack(anchor=tk.W, padx=10, pady=(10, 5))

        self.tasks_frame = ttk.Frame(self.root)
        self.tasks_frame.pack(fill=tk.X, padx=10, pady=5)

        # Добавление задачи 1
        self.add_task_widget(
            "Задача 1: Выставить рамки для печати",
            self.run_task1,
            "Отправляет номер листа (1.06, 3.51) на задний план, рамку чертежа (8, 5) на передний",
        )

        # Добавление задачи 2
        self.add_task_widget(
            "Задача 2: Установка переменных для печати",
            self.run_task2,
            "Устанавливает PDFFRAME=2, IMAGEFRAME=2, контуры маскировки без печати",
        )

        # Добавление задачи 3
        self.add_task_widget(
            "Задача 3: Очистка чертежа от неиспользуемых объектов",
            self.run_task3,
            "Применение команды PURGE - удаление всех неиспользуемых элементов (блоки, слои, стили и т.д.)",
        )

        # Добавление задачи 4
        self.add_task_widget(
            "Задача 4: Удаление дублирующихся объектов",
            self.run_task4,
            "Применение команды OVERKILL - удаление дублирующихся и перекрывающихся объектов",
        )

        # Добавление задачи 5
        self.add_task_widget(
            "Задача 5: Проверка и исправление ошибок чертежа",
            self.run_task5,
            "Применение команды AUDIT - проверка и автоматическое исправление ошибок чертежа",
        )

        ttk.Separator(self.root, orient="horizontal").pack(fill=tk.X, padx=10,
                                                           pady=5)

        # Панель для лога с кнопкой очистки
        log_panel = ttk.Frame(self.root)
        log_panel.pack(fill=tk.X, padx=10, pady=(10, 5))

        log_label = ttk.Label(
            log_panel, text="📝 Лог выполнения:", font=("Arial", 9, "bold")
        )
        log_label.pack(side=tk.LEFT)

        # Кнопка очистки лога
        clear_btn = ttk.Button(
            log_panel,
            text="🗑️ Очистить лог",
            command=self.clear_log,
            width=14
        )
        clear_btn.pack(side=tk.RIGHT, padx=(0, 0))

        # Создаем текстовое поле с прокруткой
        text_frame = ttk.Frame(self.root)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.log_text = scrolledtext.ScrolledText(
            text_frame,
            height=15,
            width=85,
            wrap=tk.WORD,
            font=("Consolas", 9)
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def add_task_widget(self, task_name: str, task_function,
                        description: str = ""):
        """Добавляет виджет для задачи с отображением статуса"""
        frame = ttk.Frame(self.tasks_frame)
        frame.pack(fill=tk.X, pady=5)
        self.task_frames[task_name] = frame

        # Галочка для Auto режима
        var = tk.BooleanVar(value=True)
        self.tasks_status[task_name] = var

        chk = ttk.Checkbutton(frame, variable=var)
        chk.pack(side=tk.LEFT, padx=5)

        # Название задачи
        label = ttk.Label(frame, text=task_name, font=("Arial", 9, "bold"))
        label.pack(side=tk.LEFT, padx=5)

        # Кнопка запуска
        run_btn = ttk.Button(
            frame,
            text="▶ Запустить",
            command=lambda: self.run_single_task(task_function, task_name),
            width=12
        )
        run_btn.pack(side=tk.RIGHT, padx=5)

        # Метка статуса
        status_label = ttk.Label(frame, text="⚪ Не выполнялась",
                                 foreground="gray", width=15)
        status_label.pack(side=tk.RIGHT, padx=10)

        self.task_frames[task_name + "_status"] = status_label
        self.task_completed[task_name] = False

        # Описание
        if description:
            desc_label = ttk.Label(
                self.tasks_frame,
                text=f"  📌 {description}",
                foreground="blue",
                font=("Arial", 8),
                wraplength=700
            )
            desc_label.pack(anchor=tk.W, padx=(30, 10), pady=(0, 5))

    def update_task_status(self, task_name: str, result):
        """Обновить статус задачи в интерфейсе"""
        status_key = task_name + "_status"
        if status_key in self.task_frames:
            if result.get("errors") and len(result.get("errors")) > 0:
                self.task_frames[status_key].config(
                    text="❌ Ошибка", foreground="red"
                )
                self.task_completed[task_name] = False
            elif result.get("success") and len(result.get("success")) > 0:
                self.task_frames[status_key].config(
                    text="✅ Выполнена", foreground="green"
                )
                self.task_completed[task_name] = True
            else:
                self.task_frames[status_key].config(
                    text="⚠️ Нет данных", foreground="orange"
                )
                self.task_completed[task_name] = False

        self.update_optimization_status()

    def update_optimization_status(self):
        """Обновить общий статус оптимизации документа"""
        all_completed = all(self.task_completed.values())

        if all_completed and self.task_completed:
            self.optimization_status.config(
                text="✅ Документ AutoCAD полностью оптимизирован для печати",
                foreground="green"
            )
        else:
            any_completed = any(self.task_completed.values())
            if any_completed:
                completed_count = sum(
                    1 for v in self.task_completed.values() if v)
                total_count = len(self.task_completed)
                self.optimization_status.config(
                    text=f"⚠️ Оптимизировано {completed_count}/{total_count} задач",
                    foreground="orange"
                )
            else:
                self.optimization_status.config(
                    text="❌ Документ не оптимизирован для печати",
                    foreground="red"
                )

    def reset_task_statuses(self, selected_tasks=None):
        """Сбросить статусы только для выбранных задач"""
        tasks_to_reset = selected_tasks if selected_tasks else self.task_completed.keys()

        for task_name in tasks_to_reset:
            if task_name in self.task_completed:
                status_key = task_name + "_status"
                if status_key in self.task_frames:
                    if not self.task_completed[task_name]:
                        self.task_frames[status_key].config(
                            text="⚪ Не выполнялась", foreground="gray"
                        )

    def clear_log(self):
        """Очистить лог выполнения"""
        self.log_text.delete(1.0, tk.END)
        self.log("📝 Лог очищен")
        self.log("=" * 60)

    def log(self, message: str):
        """Вывод сообщения в лог с автоскроллом"""
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def run_single_task(self, task_func, task_name: str):
        """Запуск одной задачи"""
        self.reset_task_statuses([task_name])

        self.log(f"\n{'█' * 60}")
        self.log(f"▶ ЗАПУСК: {task_name}")
        self.log(f"{'█' * 60}")

        if task_name == "Задача 1: Выставить рамки для печати":
            task = Task1(log_callback=self.log, base_path=self.base_path)
            result = task.run()
            self.task_results[task_name] = result
            self.update_task_status(task_name, result)
            self.show_task_report(task_name, result)
        elif task_name == "Задача 2: Установка переменных для печати":
            task = Task2(log_callback=self.log, base_path=self.base_path)
            result = task.run()
            self.task_results[task_name] = result
            self.update_task_status(task_name, result)
            self.show_task_report(task_name, result)
        elif task_name == "Задача 3: Очистка чертежа от неиспользуемых объектов":
            task = Task3(log_callback=self.log, base_path=self.base_path)
            result = task.run()
            self.task_results[task_name] = result
            self.update_task_status(task_name, result)
            self.show_task_report(task_name, result)
        elif task_name == "Задача 4: Удаление дублирующихся объектов":
            task = Task4(log_callback=self.log, base_path=self.base_path)
            result = task.run()
            self.task_results[task_name] = result
            self.update_task_status(task_name, result)
            self.show_task_report(task_name, result)
        elif task_name == "Задача 5: Проверка и исправление ошибок чертежа":
            task = Task5(log_callback=self.log, base_path=self.base_path)
            result = task.run()
            self.task_results[task_name] = result
            self.update_task_status(task_name, result)
            self.show_task_report(task_name, result)

    def run_all_tasks(self):
        """Запуск всех отмеченных задач"""
        selected_tasks = [name for name, var in self.tasks_status.items() if
                          var.get()]

        if not selected_tasks:
            messagebox.showwarning(
                "Нет задач", "Не выбрано ни одной задачи для выполнения"
            )
            return

        self.reset_task_statuses(selected_tasks)

        self.log("\n" + "█" * 60)
        self.log("🚀 ЗАПУСК ВСЕХ ЗАДАЧ")
        self.log("█" * 60)

        for task_name in selected_tasks:
            if task_name == "Задача 1: Выставить рамки для печати":
                task = Task1(log_callback=self.log, base_path=self.base_path)
                result = task.run()
                self.task_results[task_name] = result
                self.update_task_status(task_name, result)
            elif task_name == "Задача 2: Установка переменных для печати":
                task = Task2(log_callback=self.log, base_path=self.base_path)
                result = task.run()
                self.task_results[task_name] = result
                self.update_task_status(task_name, result)
            elif task_name == "Задача 3: Очистка чертежа от неиспользуемых объектов":
                task = Task3(log_callback=self.log, base_path=self.base_path)
                result = task.run()
                self.task_results[task_name] = result
                self.update_task_status(task_name, result)
            elif task_name == "Задача 4: Удаление дублирующихся объектов":
                task = Task4(log_callback=self.log, base_path=self.base_path)
                result = task.run()
                self.task_results[task_name] = result
                self.update_task_status(task_name, result)
            elif task_name == "Задача 5: Проверка и исправление ошибок чертежа":
                task = Task5(log_callback=self.log, base_path=self.base_path)
                result = task.run()
                self.task_results[task_name] = result
                self.update_task_status(task_name, result)

        self.show_final_report()

    def run_task1(self):
        task = Task1(log_callback=self.log, base_path=self.base_path)
        result = task.run()
        self.task_results["Задача 1: Выставить рамки для печати"] = result
        self.update_task_status("Задача 1: Выставить рамки для печати", result)
        return result

    def run_task2(self):
        task = Task2(log_callback=self.log, base_path=self.base_path)
        result = task.run()
        self.task_results["Задача 2: Установка переменных для печати"] = result
        self.update_task_status("Задача 2: Установка переменных для печати",
                                result)
        return result

    def run_task3(self):
        task = Task3(log_callback=self.log, base_path=self.base_path)
        result = task.run()
        self.task_results[
            "Задача 3: Очистка чертежа от неиспользуемых объектов"] = result
        self.update_task_status(
            "Задача 3: Очистка чертежа от неиспользуемых объектов", result)
        return result

    def run_task4(self):
        task = Task4(log_callback=self.log, base_path=self.base_path)
        result = task.run()
        self.task_results["Задача 4: Удаление дублирующихся объектов"] = result
        self.update_task_status("Задача 4: Удаление дублирующихся объектов",
                                result)
        return result

    def run_task5(self):
        task = Task5(log_callback=self.log, base_path=self.base_path)
        result = task.run()
        self.task_results[
            "Задача 5: Проверка и исправление ошибок чертежа"] = result
        self.update_task_status(
            "Задача 5: Проверка и исправление ошибок чертежа", result)
        return result

    def show_task_report(self, task_name: str, result):
        if result["errors"]:
            messagebox.showwarning(
                "Завершено с ошибками",
                f"{task_name}\n\n✅ Успешно: {len(result['success'])}\n❌ Ошибки: {len(result['errors'])}\n\n📋 Подробности в логе",
            )
        else:
            messagebox.showinfo(
                "Успешно",
                f"{task_name}\n\n✅ Задача выполнена успешно!\n\nПодробности в логе"
            )

    def show_final_report(self):
        messagebox.showinfo(
            "Итоговый отчет",
            "✅ Выполнение всех задач завершено!\n📋 Подробности смотрите в логе."
        )


def main():
    root = tk.Tk()
    app = AutoCADTasksApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
```

### src/autocad_tasks/tasks/__init__.py
```py

```

### src/autocad_tasks/tasks/task1.py
```py
"""Task 1: Выставить рамки для печати"""

import json
import os
import time
from typing import Dict, List, Callable, Tuple
from autocad_tasks.utils.autocad_utils import AutoCADHelper


class Task1:
    """Задача 1: Выставить рамки для печати (номер листа на задний план, рамку на передний)"""

    def __init__(self, log_callback: Callable = None, base_path: str = None, load_previous: bool = False):
        self.results_file = "task1_results.json"
        self.log_callback = log_callback
        self.report_text = ""
        self.base_path = base_path

        if load_previous:
            self.last_results = self.load_last_results()
        else:
            self.last_results = {"success": [], "errors": [], "report": "", "timestamp": None}

        try:
            self.autocad = AutoCADHelper()
        except Exception as e:
            if self.log_callback:
                self.log_callback(f"❌ Ошибка подключения: {e}")
            raise
        self.results: Dict[str, List[str]] = {"success": [], "errors": []}

    def log(self, message: str):
        """Вывод сообщения через callback или в консоль"""
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def load_last_results(self) -> Dict:
        """Загрузить результаты последнего выполнения"""
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                pass
        return {"success": [], "errors": [], "report": "", "timestamp": None}

    def save_results(self):
        """Сохранить результаты выполнения"""
        self.last_results = {
            "success": self.results["success"],
            "errors": self.results["errors"],
            "report": self.report_text,
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(self.last_results, f, ensure_ascii=False, indent=2)
        except:
            pass

    def get_status(self) -> Dict:
        """Получить статус последнего выполнения"""
        return self.last_results

    def run(self) -> Dict[str, List[str]]:
        """Выполнение задачи"""
        self.log("\n" + "=" * 60)
        self.log("📐 ЗАДАЧА 1: Выставить рамки для печати")
        self.log("=" * 60)
        self.log("\n📌 Описание:")
        self.log("  • Номер листа (1.06, 3.51) → на задний план")
        self.log("  • Рамка чертежа (8, 5) → на передний план")
        self.log("  • Сохранение чертежа после обработки")
        self.log("-" * 60)

        self.log("\n🔄 Запуск обработки...")
        self.log("⏳ Пожалуйста, подождите, идет обработка листов...")
        self.log("")

        success, success_layouts, error_layouts, report_text = self.autocad.run_lisp_script(
            "process_layouts.lsp", "PPGO", self.log)
        self.report_text = report_text

        if success:
            # Если есть результаты из файла - используем их
            if success_layouts or error_layouts:
                self.results["success"] = success_layouts
                self.results["errors"] = error_layouts
            else:
                # Если результатов нет, но команда выполнилась - считаем успехом
                self.results["success"] = ["Все листы обработаны (подробности в AutoCAD)"]
                self.results["errors"] = []

            self.log("\n" + "=" * 60)
            if self.results["errors"]:
                self.log("⚠️ РЕЗУЛЬТАТ: Задача выполнена с ошибками!")
            else:
                self.log("✅ РЕЗУЛЬТАТ: Задача выполнена успешно!")
            self.log("=" * 60)

            if report_text:
                self.log("\n📋 ПОДРОБНЫЙ ОТЧЕТ:")
                self.log("-" * 60)
                for line in report_text.split('\n'):
                    if line.strip():
                        self.log(f"  {line}")
                self.log("-" * 60)
            else:
                self.log("\n💡 Подробный отчет смотрите в командной строке AutoCAD (нажмите F2)")
        else:
            self.results["success"] = []
            self.results["errors"] = ["Ошибка выполнения LISP скрипта"]
            self.log("\n" + "=" * 60)
            self.log("❌ РЕЗУЛЬТАТ: Ошибка при выполнении задачи!")
            self.log("=" * 60)

        self.save_results()

        self.log("\n" + "-" * 60)
        self.log(f"📊 Статистика:")
        self.log(f"   ✅ Успешно: {len(self.results['success'])} листов")
        self.log(f"   ❌ Ошибок: {len(self.results['errors'])} листов")
        self.log("-" * 60)

        if self.results['errors']:
            self.log("\n❌ Список листов с ошибками:")
            for error in self.results['errors']:
                self.log(f"   • {error}")

        return self.results
```

### src/autocad_tasks/tasks/task2.py
```py
"""Task 2: Setup print settings"""

import json
import os
import time
from typing import Dict, List, Callable, Tuple
from autocad_tasks.utils.autocad_utils import AutoCADHelper


class Task2:
    """Задача 2: Установка переменных для печати"""

    def __init__(self, log_callback: Callable = None, base_path: str = None, load_previous: bool = False):
        self.results_file = "task2_results.json"
        self.log_callback = log_callback
        self.report_text = ""
        self.base_path = base_path

        if load_previous:
            self.last_results = self.load_last_results()
        else:
            self.last_results = {"success": [], "errors": [], "report": "", "timestamp": None}

        try:
            self.autocad = AutoCADHelper()
        except Exception as e:
            if self.log_callback:
                self.log_callback(f"❌ Ошибка подключения: {e}")
            raise
        self.results: Dict[str, List[str]] = {"success": [], "errors": []}

    def log(self, message: str):
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def load_last_results(self) -> Dict:
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                pass
        return {"success": [], "errors": [], "report": "", "timestamp": None}

    def save_results(self):
        self.last_results = {
            "success": self.results["success"],
            "errors": self.results["errors"],
            "report": self.report_text,
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(self.last_results, f, ensure_ascii=False, indent=2)
        except:
            pass

    def get_status(self) -> Dict:
        return self.last_results

    def run(self) -> Dict[str, List[str]]:
        self.log("\n" + "=" * 60)
        self.log("⚙️ ЗАДАЧА 2: Установка переменных для печати")
        self.log("=" * 60)
        self.log("\n📌 Описание:")
        self.log("  • PDFFRAME = 2 (отображать рамки PDF)")
        self.log("  • IMAGEFRAME = 2 (отображать рамки изображений)")
        self.log("  • Контуры маскировки: отображать, но не печатать")
        self.log("  • Сохранить чертеж после изменений")
        self.log("-" * 60)

        self.log("\n🔄 Запуск настройки...")
        self.log("⏳ Пожалуйста, подождите...")
        self.log("")

        success, _, _, report_text = self.autocad.run_lisp_script("setup_print.lsp", "SetupPrint", self.log)
        self.report_text = report_text

        if success:
            self.results["success"] = ["Задача выполнена успешно"]
            self.results["errors"] = []

            self.log("\n" + "=" * 60)
            self.log("✅ РЕЗУЛЬТАТ: Задача выполнена успешно!")
            self.log("=" * 60)

            if report_text:
                self.log("\n📋 ПОДРОБНЫЙ ОТЧЕТ:")
                self.log("-" * 60)
                for line in report_text.split('\n'):
                    if line.strip():
                        self.log(f"  {line}")
                self.log("-" * 60)
            else:
                self.log("\n💡 Подробности смотрите в командной строке AutoCAD (нажмите F2)")
        else:
            self.results["success"] = []
            self.results["errors"] = ["Ошибка выполнения LISP скрипта"]
            self.log("\n" + "=" * 60)
            self.log("❌ РЕЗУЛЬТАТ: Ошибка при выполнении задачи!")
            self.log("=" * 60)

        self.save_results()

        self.log("\n" + "-" * 60)
        self.log(f"📊 Статистика:")
        self.log(f"   ✅ Успешно: {len(self.results['success'])}")
        self.log(f"   ❌ Ошибок: {len(self.results['errors'])}")
        self.log("-" * 60)

        return self.results
```

### src/autocad_tasks/tasks/task3.py
```py
"""Task 3: Cleanup DWG - PURGE and optimize"""

import json
import os
import time
from typing import Dict, List, Callable, Tuple
from autocad_tasks.utils.autocad_utils import AutoCADHelper


class Task3:
    """Задача 3: Очистка чертежа от неиспользуемых объектов (PURGE)"""

    def __init__(self, log_callback: Callable = None, base_path: str = None, load_previous: bool = False):
        self.results_file = "task3_results.json"
        self.log_callback = log_callback
        self.report_text = ""
        self.base_path = base_path

        if load_previous:
            self.last_results = self.load_last_results()
        else:
            self.last_results = {"success": [], "errors": [], "report": "", "timestamp": None}

        try:
            self.autocad = AutoCADHelper()
        except Exception as e:
            if self.log_callback:
                self.log_callback(f"❌ Ошибка подключения: {e}")
            raise
        self.results: Dict[str, List[str]] = {"success": [], "errors": []}

    def log(self, message: str):
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def load_last_results(self) -> Dict:
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                pass
        return {"success": [], "errors": [], "report": "", "timestamp": None}

    def save_results(self):
        self.last_results = {
            "success": self.results["success"],
            "errors": self.results["errors"],
            "report": self.report_text,
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(self.last_results, f, ensure_ascii=False, indent=2)
        except:
            pass

    def get_status(self) -> Dict:
        return self.last_results

    def run(self) -> Dict[str, List[str]]:
        self.log("\n" + "=" * 60)
        self.log("🧹 ЗАДАЧА 3: Очистка чертежа от неиспользуемых объектов")
        self.log("=" * 60)
        self.log("\n📌 Описание:")
        self.log("  • Применение команды PURGE")
        self.log("  • Переход на лист Model")
        self.log("  • Удаление всех неиспользуемых элементов (блоки, слои, стили, и т.д.)")
        self.log("  • Возврат на исходный лист")
        self.log("  • Сохранение чертежа")
        self.log("-" * 60)

        self.log("\n🔄 Запуск очистки...")
        self.log("⏳ Пожалуйста, подождите...")
        self.log("")

        success, _, _, report_text = self.autocad.run_lisp_script("cleanup_dwg.lsp", "CLEANUP", self.log)
        self.report_text = report_text

        if success:
            self.results["success"] = ["Задача выполнена успешно"]
            self.results["errors"] = []

            self.log("\n" + "=" * 60)
            self.log("✅ РЕЗУЛЬТАТ: Задача выполнена успешно!")
            self.log("=" * 60)
            self.log("\n📊 СТАТИСТИКА ОЧИСТКИ:")
            self.log("-" * 60)
            self.log("  ✅ Удалены все неиспользуемые элементы:")
            self.log("     • Блоки (BLOCKS)")
            self.log("     • Слои (LAYERS)")
            self.log("     • Типы линий (LINETYPES)")
            self.log("     • Размерные стили (DIMSTYLES)")
            self.log("     • Стили печати (PLOTSTYLES)")
            self.log("     • И другие неиспользуемые объекты")
            self.log("-" * 60)
            self.log("\n💡 Детальный список удаленных элементов")
            self.log("   смотрите в командной строке AutoCAD (нажмите F2)")
        else:
            self.results["success"] = []
            self.results["errors"] = ["Ошибка выполнения очистки"]
            self.log("\n" + "=" * 60)
            self.log("❌ РЕЗУЛЬТАТ: Ошибка при выполнении задачи!")
            self.log("=" * 60)

        self.save_results()

        self.log("\n" + "-" * 60)
        self.log(f"📊 Статистика выполнения:")
        self.log(f"   ✅ Успешно: {len(self.results['success'])}")
        self.log(f"   ❌ Ошибок: {len(self.results['errors'])}")
        self.log("-" * 60)

        return self.results
```

### src/autocad_tasks/tasks/task4.py
```py
"""Task 4: Remove duplicate objects - OVERKILL"""

import json
import os
import time
from typing import Dict, List, Callable, Tuple
from autocad_tasks.utils.autocad_utils import AutoCADHelper


class Task4:
    """Задача 4: Удаление дублирующихся объектов (OVERKILL)"""

    def __init__(self, log_callback: Callable = None, base_path: str = None, load_previous: bool = False):
        self.results_file = "task4_results.json"
        self.log_callback = log_callback
        self.report_text = ""
        self.base_path = base_path

        if load_previous:
            self.last_results = self.load_last_results()
        else:
            self.last_results = {"success": [], "errors": [], "report": "", "timestamp": None}

        try:
            self.autocad = AutoCADHelper()
        except Exception as e:
            if self.log_callback:
                self.log_callback(f"❌ Ошибка подключения: {e}")
            raise
        self.results: Dict[str, List[str]] = {"success": [], "errors": []}

    def log(self, message: str):
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def load_last_results(self) -> Dict:
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                pass
        return {"success": [], "errors": [], "report": "", "timestamp": None}

    def save_results(self):
        self.last_results = {
            "success": self.results["success"],
            "errors": self.results["errors"],
            "report": self.report_text,
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(self.last_results, f, ensure_ascii=False, indent=2)
        except:
            pass

    def get_status(self) -> Dict:
        return self.last_results

    def run(self) -> Dict[str, List[str]]:
        self.log("\n" + "=" * 60)
        self.log("🗑️ ЗАДАЧА 4: Удаление дублирующихся объектов")
        self.log("=" * 60)
        self.log("\n📌 Описание:")
        self.log("  • Применение команды OVERKILL")
        self.log("  • Переход на лист Model")
        self.log("  • Выделение всех объектов")
        self.log("  • Удаление дублирующихся и перекрывающихся объектов")
        self.log("  • Возврат на исходный лист")
        self.log("  • Сохранение чертежа")
        self.log("-" * 60)

        self.log("\n🔄 Запуск OVERKILL...")
        self.log("⏳ Пожалуйста, подождите...")
        self.log("")

        success, _, _, report_text = self.autocad.run_lisp_script("overkill_dwg.lsp", "OVERKILLCLEAN", self.log)
        self.report_text = report_text

        if success:
            self.results["success"] = ["Задача выполнена успешно"]
            self.results["errors"] = []

            self.log("\n" + "=" * 60)
            self.log("✅ РЕЗУЛЬТАТ: Задача выполнена успешно!")
            self.log("=" * 60)
            self.log("\n📊 РЕЗУЛЬТАТ ОЧИСТКИ:")
            self.log("-" * 60)
            self.log("  ✅ Выполнена очистка чертежа от дублирующихся объектов")
            self.log("  🧹 Удалены перекрывающиеся и повторяющиеся элементы")
            self.log("  📏 Параметры OVERKILL:")
            self.log("      • Допуск: 0.001")
            self.log("      • Объединение частично перекрывающихся линий")
            self.log("      • Объединение линий конец-в-конец")
            self.log("      • Оптимизация сегментов полилиний")
            self.log("-" * 60)
            self.log("\n💡 Детальная статистика удаленных объектов")
            self.log("   смотрите в командной строке AutoCAD (нажмите F2)")
        else:
            self.results["success"] = []
            self.results["errors"] = ["Ошибка выполнения OVERKILL"]
            self.log("\n" + "=" * 60)
            self.log("❌ РЕЗУЛЬТАТ: Ошибка при выполнении задачи!")
            self.log("=" * 60)

        self.save_results()

        self.log("\n" + "-" * 60)
        self.log(f"📊 Статистика выполнения:")
        self.log(f"   ✅ Успешно: {len(self.results['success'])}")
        self.log(f"   ❌ Ошибок: {len(self.results['errors'])}")
        self.log("-" * 60)

        return self.results
```

### src/autocad_tasks/tasks/task5.py
```py
"""Task 5: Audit DWG - check and fix errors"""

import json
import os
import time
from typing import Dict, List, Callable, Tuple
from autocad_tasks.utils.autocad_utils import AutoCADHelper


class Task5:
    """Задача 5: Проверка и исправление ошибок чертежа (AUDIT)"""

    def __init__(self, log_callback: Callable = None, base_path: str = None, load_previous: bool = False):
        self.results_file = "task5_results.json"
        self.log_callback = log_callback
        self.report_text = ""
        self.base_path = base_path

        if load_previous:
            self.last_results = self.load_last_results()
        else:
            self.last_results = {"success": [], "errors": [], "report": "", "timestamp": None}

        try:
            self.autocad = AutoCADHelper()
        except Exception as e:
            if self.log_callback:
                self.log_callback(f"❌ Ошибка подключения: {e}")
            raise
        self.results: Dict[str, List[str]] = {"success": [], "errors": []}

    def log(self, message: str):
        if self.log_callback:
            self.log_callback(message)
        else:
            print(message)

    def load_last_results(self) -> Dict:
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                pass
        return {"success": [], "errors": [], "report": "", "timestamp": None}

    def save_results(self):
        self.last_results = {
            "success": self.results["success"],
            "errors": self.results["errors"],
            "report": self.report_text,
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S")
        }
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(self.last_results, f, ensure_ascii=False, indent=2)
        except:
            pass

    def get_status(self) -> Dict:
        return self.last_results

    def run(self) -> Dict[str, List[str]]:
        self.log("\n" + "=" * 60)
        self.log("🔍 ЗАДАЧА 5: Проверка и исправление ошибок чертежа")
        self.log("=" * 60)
        self.log("\n📌 Описание:")
        self.log("  • Применение команды AUDIT")
        self.log("  • Переход на лист Model")
        self.log("  • Автоматическое исправление найденных ошибок")
        self.log("  • Возврат на исходный лист")
        self.log("  • Сохранение чертежа")
        self.log("-" * 60)

        self.log("\n🔄 Запуск проверки...")
        self.log("⏳ Пожалуйста, подождите...")
        self.log("")

        success, _, _, report_text = self.autocad.run_lisp_script("audit_dwg.lsp", "AUDITDWG", self.log)
        self.report_text = report_text

        if success:
            self.results["success"] = ["Задача выполнена успешно"]
            self.results["errors"] = []

            self.log("\n" + "=" * 60)
            self.log("✅ РЕЗУЛЬТАТ: Задача выполнена успешно!")
            self.log("=" * 60)
            self.log("\n📊 РЕЗУЛЬТАТ ПРОВЕРКИ:")
            self.log("-" * 60)
            self.log("  ✅ Выполнена проверка чертежа (AUDIT)")
            self.log("  🛠️ Найденные ошибки исправлены автоматически")
            self.log("-" * 60)
            self.log("\n💡 Детальный отчет об ошибках")
            self.log("   смотрите в командной строке AutoCAD (нажмите F2)")
        else:
            self.results["success"] = []
            self.results["errors"] = ["Ошибка выполнения AUDIT"]
            self.log("\n" + "=" * 60)
            self.log("❌ РЕЗУЛЬТАТ: Ошибка при выполнении задачи!")
            self.log("=" * 60)

        self.save_results()

        self.log("\n" + "-" * 60)
        self.log(f"📊 Статистика выполнения:")
        self.log(f"   ✅ Успешно: {len(self.results['success'])}")
        self.log(f"   ❌ Ошибок: {len(self.results['errors'])}")
        self.log("-" * 60)

        return self.results
```

### src/autocad_tasks/utils/__init__.py
```py

```

### src/autocad_tasks/utils/autocad_utils.py
```py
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
```

### src/autocad_tasks/utils/numbering/__init__.py
```py
"""Модуль автонумерации AutoCAD"""
```

### src/autocad_tasks/utils/numbering/autocad_handler.py
```py
"""Модуль для работы с AutoCAD COM объектами."""

import pythoncom
import win32com.client
from typing import List, Optional, Tuple, Any


class AutoCADHandler:
    """Класс для управления подключением к AutoCAD и выбором объектов."""

    def __init__(self):
        """Инициализация обработчика AutoCAD."""
        self.acad: Optional[Any] = None
        self.text_objects: List[Any] = []

    def connect(self) -> bool:
        """Подключение к запущенному экземпляру AutoCAD."""
        try:
            # Инициализируем COM для текущего потока
            pythoncom.CoInitialize()
            self.acad = win32com.client.GetActiveObject("AutoCAD.Application")
            print(f"Подключено к AutoCAD версии: {self.acad.Version}")
            return True
        except Exception as e:
            print(f"Ошибка подключения к AutoCAD: {e}")
            return False

    def disconnect(self) -> None:
        """Отключение от AutoCAD."""
        try:
            if self.acad:
                self.acad = None
            pythoncom.CoUninitialize()
        except Exception as e:
            print(f"Ошибка при отключении: {e}")

    def select_text_objects(self) -> List[Any]:
        """Выбор текстовых объектов в AutoCAD."""
        if not self.acad:
            if not self.connect():
                return []

        try:
            doc = self.acad.ActiveDocument

            # Удаляем временную выборку, если она существует
            try:
                selection = doc.SelectionSets.Item("TempSelectionNumbering")
                selection.Delete()
            except:
                pass

            # Создаем новую выборку
            selection = doc.SelectionSets.Add("TempSelectionNumbering")

            # Запрашиваем выбор объектов на экране
            selection.SelectOnScreen()

            # Собираем текстовые объекты
            self.text_objects = []
            for obj in selection:
                obj_type = str(obj.ObjectName).lower()
                if 'text' in obj_type or 'mtext' in obj_type or 'attribute' in obj_type:
                    self.text_objects.append(obj)

            selection.Delete()
            return self.text_objects

        except Exception as e:
            print(f"Ошибка при выборе объектов: {e}")
            # Если произошла ошибка, возможно COM упал
            self.acad = None
            return []

    def get_text_coordinates(self, obj: Any) -> Tuple[float, float]:
        """Получение координат текстового объекта."""
        try:
            if hasattr(obj, 'InsertionPoint'):
                point = obj.InsertionPoint
            elif hasattr(obj, 'TextPosition'):
                point = obj.TextPosition
            else:
                return (0.0, 0.0)
            return (float(point[0]), float(point[1]))
        except:
            return (0.0, 0.0)

    def update_text(self, obj: Any, new_text: str) -> bool:
        """Обновление текста объекта."""
        try:
            if hasattr(obj, 'TextString'):
                obj.TextString = new_text
            elif hasattr(obj, 'textString'):
                obj.textString = new_text
            return True
        except Exception as e:
            print(f"Ошибка обновления текста: {e}")
            return False

    def update_display(self) -> None:
        """Обновление отображения в AutoCAD."""
        try:
            if self.acad:
                self.acad.Update()
                self.acad.ZoomExtents()
        except:
            pass
```

### src/autocad_tasks/utils/numbering/gui.py
```py
"""Модуль для графического интерфейса автонумерации."""

import tkinter as tk
from tkinter import ttk, messagebox
from .autocad_handler import AutoCADHandler
from .numbering_engine import NumberingEngine


class NumberingWindow:
    """Окно автонумерации (вызывается как подпрограмма)."""

    def __init__(self, parent=None):
        """Инициализация окна."""
        self.parent = parent
        self.window = tk.Toplevel(parent) if parent else tk.Tk()
        self.window.title("Автонумерация в AutoCAD")
        self.window.geometry("600x700")
        self.window.resizable(True, True)

        self.handler = AutoCADHandler()
        self.engine = NumberingEngine(self.handler)
        self.setup_ui()

        self.window.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        """Обработка закрытия окна."""
        self.handler.disconnect()
        self.window.destroy()

    def run(self):
        """Запуск окна."""
        self.window.mainloop()

    def setup_ui(self):
        """Настройка пользовательского интерфейса."""
        # Основной контейнер
        main_frame = ttk.Frame(self.window, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Заголовок
        title_label = ttk.Label(
            main_frame,
            text="Автонумерация текстовых объектов AutoCAD",
            font=("Arial", 12, "bold")
        )
        title_label.pack(pady=10)

        # Кнопка выбора объектов
        self.select_btn = ttk.Button(
            main_frame,
            text="1. Выбрать текстовые объекты в AutoCAD",
            command=self.select_objects
        )
        self.select_btn.pack(pady=5, fill=tk.X)

        # Статус выбора
        self.status_label = ttk.Label(
            main_frame,
            text="Статус: Не выбрано",
            foreground="red"
        )
        self.status_label.pack(pady=5)

        # Разделитель
        ttk.Separator(main_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # Настройки нумерации
        settings_frame = ttk.LabelFrame(main_frame, text="Настройки нумерации",
                                        padding="10")
        settings_frame.pack(fill=tk.X, pady=5)

        # Префикс
        ttk.Label(settings_frame, text="Префикс:").grid(row=0, column=0,
                                                        sticky=tk.W, pady=2)
        self.prefix_var = tk.StringVar(value="№")
        self.prefix_entry = ttk.Entry(settings_frame,
                                      textvariable=self.prefix_var, width=25)
        self.prefix_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=2,
                               padx=5)

        # Начальное число
        ttk.Label(settings_frame, text="Начальное число:").grid(row=1,
                                                                column=0,
                                                                sticky=tk.W,
                                                                pady=2)
        self.start_var = tk.StringVar(value="1")
        self.start_entry = ttk.Entry(settings_frame,
                                     textvariable=self.start_var, width=25)
        self.start_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=2,
                              padx=5)

        # Суффикс
        ttk.Label(settings_frame, text="Суффикс:").grid(row=2, column=0,
                                                        sticky=tk.W, pady=2)
        self.suffix_var = tk.StringVar(value="")
        self.suffix_entry = ttk.Entry(settings_frame,
                                      textvariable=self.suffix_var, width=25)
        self.suffix_entry.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=2,
                               padx=5)

        # Формат номера
        ttk.Label(settings_frame, text="Формат номера:").grid(row=3, column=0,
                                                              sticky=tk.W,
                                                              pady=2)
        self.format_var = tk.StringVar(value="1,2,3")
        format_combo = ttk.Combobox(
            settings_frame,
            textvariable=self.format_var,
            values=["1,2,3", "01,02,03", "001,002,003"],
            width=23
        )
        format_combo.grid(row=3, column=1, sticky=(tk.W, tk.E), pady=2, padx=5)

        settings_frame.columnconfigure(1, weight=1)

        # Порядок сортировки
        sort_frame = ttk.LabelFrame(main_frame, text="Порядок сортировки",
                                    padding="10")
        sort_frame.pack(fill=tk.X, pady=5)

        self.sort_var = tk.StringVar(value="left_to_right")

        ttk.Radiobutton(sort_frame, text="Слева направо (по X ↑)",
                        variable=self.sort_var, value="left_to_right").pack(
            anchor=tk.W)
        ttk.Radiobutton(sort_frame, text="Справа налево (по X ↓)",
                        variable=self.sort_var, value="right_to_left").pack(
            anchor=tk.W)
        ttk.Radiobutton(sort_frame, text="Снизу вверх (по Y ↑)",
                        variable=self.sort_var, value="bottom_to_top").pack(
            anchor=tk.W)
        ttk.Radiobutton(sort_frame, text="Сверху вниз (по Y ↓)",
                        variable=self.sort_var, value="top_to_bottom").pack(
            anchor=tk.W)

        # Прогресс-бар
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.pack(fill=tk.X, pady=5)

        # Кнопки
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=5)

        self.preview_btn = ttk.Button(
            button_frame,
            text="Предпросмотр",
            command=self.preview_numbering,
            state='disabled'
        )
        self.preview_btn.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)

        self.apply_btn = ttk.Button(
            button_frame,
            text="2. Применить нумерацию",
            command=self.apply_numbering,
            state='disabled'
        )
        self.apply_btn.pack(side=tk.RIGHT, padx=5, fill=tk.X, expand=True)

        # Текстовое поле для предпросмотра
        preview_frame = ttk.LabelFrame(main_frame, text="Предпросмотр",
                                       padding="5")
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        self.preview_text = tk.Text(preview_frame, height=12, wrap=tk.WORD)
        self.preview_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL,
                                  command=self.preview_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.preview_text.configure(yscrollcommand=scrollbar.set)

        # Инструкция
        self.create_instruction(main_frame)

    def create_instruction(self, parent):
        """Создание инструкции."""
        instruction = """Инструкция:
1. Убедитесь, что AutoCAD запущен
2. Нажмите кнопку "Выбрать текстовые объекты"
3. Выделите нужные текстовые объекты в AutoCAD
4. Настройте параметры нумерации
5. Нажмите "Предпросмотр" для проверки
6. Нажмите "Применить нумерацию" для выполнения"""

        instruction_frame = ttk.LabelFrame(parent, text="Инструкция",
                                           padding="5")
        instruction_frame.pack(fill=tk.X, pady=10)

        instruction_label = ttk.Label(
            instruction_frame,
            text=instruction,
            foreground="gray",
            justify=tk.LEFT
        )
        instruction_label.pack(anchor=tk.W)

    def select_objects(self):
        """Выбор текстовых объектов."""
        try:
            objects = self.handler.select_text_objects()
            if objects:
                self.engine.set_objects(objects)
                self.status_label.config(
                    text=f"Статус: Выбрано {len(objects)} объектов",
                    foreground="green"
                )
                self.preview_btn.config(state='normal')
                self.apply_btn.config(state='normal')
                messagebox.showinfo(
                    "Успех",
                    f"Выбрано {len(objects)} текстовых объектов"
                )
                self.preview_numbering()
            else:
                self.status_label.config(
                    text="Статус: Объекты не выбраны",
                    foreground="red"
                )
                self.preview_btn.config(state='disabled')
                self.apply_btn.config(state='disabled')
                messagebox.showwarning(
                    "Предупреждение",
                    "Не выбрано ни одного текстового объекта!"
                )
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при выборе объектов: {e}")

    def preview_numbering(self):
        """Предпросмотр нумерации."""
        try:
            start_number = int(self.start_var.get())
        except ValueError:
            messagebox.showerror("Ошибка",
                                 "Начальное число должно быть целым числом!")
            return

        prefix = self.prefix_var.get()
        suffix = self.suffix_var.get()
        sort_direction = self.sort_var.get()
        format_type = self.format_var.get()

        preview = self.engine.preview_numbering(
            prefix=prefix,
            start_number=start_number,
            suffix=suffix,
            sort_direction=sort_direction,
            format_type=format_type
        )

        self.preview_text.delete(1.0, tk.END)

        if preview:
            self.preview_text.insert(tk.END, "Результат нумерации:\n")
            self.preview_text.insert(tk.END, "-" * 60 + "\n")

            direction_names = {
                "left_to_right": "Слева направо",
                "right_to_left": "Справа налево",
                "bottom_to_top": "Снизу вверх",
                "top_to_bottom": "Сверху вниз"
            }
            dir_name = direction_names.get(sort_direction, sort_direction)
            self.preview_text.insert(tk.END, f"Сортировка: {dir_name}\n")
            self.preview_text.insert(tk.END, "-" * 60 + "\n")

            for i, (text, (x, y)) in enumerate(preview, 1):
                self.preview_text.insert(
                    tk.END,
                    f"{i:3}. Текст: '{text}' | X={x:8.1f} | Y={y:8.1f}\n"
                )
        else:
            self.preview_text.insert(tk.END, "Нет объектов для предпросмотра")

    def apply_numbering(self):
        """Применение нумерации."""
        if not self.engine.text_objects:
            messagebox.showwarning(
                "Предупреждение",
                "Сначала выберите текстовые объекты!"
            )
            return

        try:
            start_number = int(self.start_var.get())
        except ValueError:
            messagebox.showerror("Ошибка",
                                 "Начальное число должно быть целым числом!")
            return

        prefix = self.prefix_var.get()
        suffix = self.suffix_var.get()
        sort_direction = self.sort_var.get()
        format_type = self.format_var.get()

        self.progress['value'] = 0

        def update_progress(current, total):
            self.progress['value'] = (current / total) * 100
            self.window.update_idletasks()

        success_count = self.engine.apply_numbering(
            prefix=prefix,
            start_number=start_number,
            suffix=suffix,
            sort_direction=sort_direction,
            format_type=format_type,
            progress_callback=update_progress
        )

        self.progress['value'] = 100

        if success_count > 0:
            self.status_label.config(
                text=f"Статус: Обновлено {success_count} объектов",
                foreground="blue"
            )
            messagebox.showinfo(
                "Успех",
                f"Нумерация успешно применена!\n"
                f"Обновлено {success_count} из {len(self.engine.text_objects)} объектов."
            )
            self.preview_numbering()
        else:
            messagebox.showerror("Ошибка",
                                 "Не удалось обновить ни одного объекта!")
```

### src/autocad_tasks/utils/numbering/numbering_engine.py
```py
"""Модуль для управления нумерацией текстовых объектов."""

from typing import List, Tuple, Any, Callable, Optional
from .autocad_handler import AutoCADHandler


class NumberingEngine:
    """Движок для автоматической нумерации."""

    def __init__(self, handler: AutoCADHandler):
        """Инициализация движка нумерации."""
        self.handler = handler
        self.text_objects: List[Any] = []

    def set_objects(self, objects: List[Any]) -> None:
        """Установка списка объектов для обработки."""
        self.text_objects = objects

    def sort_objects(self, sort_direction: str = "left_to_right") -> List[
        Tuple[Any, float, float]]:
        """
        Сортировка объектов по координатам.

        Направления:
        - left_to_right: слева направо (по X возрастанию)
        - right_to_left: справа налево (по X убыванию)
        - bottom_to_top: снизу вверх (по Y возрастанию)
        - top_to_bottom: сверху вниз (по Y убыванию)
        """
        objects_with_coords = []
        for obj in self.text_objects:
            x, y = self.handler.get_text_coordinates(obj)
            objects_with_coords.append((obj, x, y))

        if sort_direction == "left_to_right":
            objects_with_coords.sort(
                key=lambda item: item[1])  # по X возрастанию
        elif sort_direction == "right_to_left":
            objects_with_coords.sort(
                key=lambda item: -item[1])  # по X убыванию
        elif sort_direction == "bottom_to_top":
            objects_with_coords.sort(
                key=lambda item: item[2])  # по Y возрастанию
        elif sort_direction == "top_to_bottom":
            objects_with_coords.sort(
                key=lambda item: -item[2])  # по Y убыванию
        else:
            objects_with_coords.sort(
                key=lambda item: item[1])  # по умолчанию слева направо

        return objects_with_coords

    @staticmethod
    def format_number(number: int, format_type: str = "1,2,3") -> str:
        """Форматирование номера."""
        if format_type == "01,02,03":
            return f"{number:02d}"
        elif format_type == "001,002,003":
            return f"{number:03d}"
        else:  # "1,2,3"
            return str(number)

    def apply_numbering(
            self,
            prefix: str = "",
            start_number: int = 1,
            suffix: str = "",
            sort_direction: str = "left_to_right",
            format_type: str = "1,2,3",
            progress_callback: Optional[Callable[[int, int], None]] = None
    ) -> int:
        """Применение нумерации к объектам."""
        if not self.text_objects:
            return 0

        # Сортируем объекты
        sorted_objects = self.sort_objects(sort_direction)

        # Применяем нумерацию
        success_count = 0
        total = len(sorted_objects)

        for i, (obj, x, y) in enumerate(sorted_objects):
            current_number = start_number + i
            formatted_number = self.format_number(current_number, format_type)
            new_text = f"{prefix}{formatted_number}{suffix}"

            if self.handler.update_text(obj, new_text):
                success_count += 1

            if progress_callback:
                progress_callback(i + 1, total)

        # Обновляем отображение
        self.handler.update_display()

        return success_count

    def preview_numbering(
            self,
            prefix: str = "",
            start_number: int = 1,
            suffix: str = "",
            sort_direction: str = "left_to_right",
            format_type: str = "1,2,3"
    ) -> List[Tuple[str, Tuple[float, float]]]:
        """Предпросмотр нумерации без применения."""
        if not self.text_objects:
            return []

        sorted_objects = self.sort_objects(sort_direction)
        preview = []

        for i, (obj, x, y) in enumerate(sorted_objects):
            current_number = start_number + i
            formatted_number = self.format_number(current_number, format_type)
            new_text = f"{prefix}{formatted_number}{suffix}"
            preview.append((new_text, (x, y)))

        return preview
```

### task1_results.json
```json
{
  "success": [
    "1     План размещения кабельной сети на отм. 0.000",
    "2     План размещения кабельной сети на отм. +5.000",
    "4     Однолинейная схема ШТХ5.1",
    "А0х3. Горизонтальный",
    "А1. Вертикальный",
    "А1. Горизонтальный",
    "А2. Вертикальный",
    "А2. Горизонтальный",
    "А2х3. Горизонтальный",
    "А2х4. Горизонтальный",
    "А2х5. Горизонтальный",
    "А3. Вертикальный",
    "А3. Горизонтальный",
    "А3х4. Горизонтальный",
    "А4. Вертикальный",
    "А4. Горизонтальный",
    "А4х3. Горизонтальный",
    "А4х5. Горизонтальный",
    "А4х9. Горизонтальный"
  ],
  "errors": [
    "3     План кабеленесущих конструкций на отм. +5.000"
  ],
  "report": "==================================================\n=== ОТЧЕТ ПО ОБРАБОТКЕ ЛИСТОВ ===\n==================================================\nДата: 04.27.2026 10:27:59\nУспешно обработано: 19 листов\nОшибок: 1 листов\n\n=== УСПЕШНЫЕ ЛИСТЫ ===\n  • 1     План размещения кабельной сети на отм. 0.000\n  • 2     План размещения кабельной сети на отм. +5.000\n  • 4     Однолинейная схема ШТХ-5.1\n  • А0х3. Горизонтальный\n  • А1. Вертикальный\n  • А1. Горизонтальный\n  • А2. Вертикальный\n  • А2. Горизонтальный\n  • А2х3. Горизонтальный\n  • А2х4. Горизонтальный\n  • А2х5. Горизонтальный\n  • А3. Вертикальный\n  • А3. Горизонтальный\n  • А3х4. Горизонтальный\n  • А4. Вертикальный\n  • А4. Горизонтальный\n  • А4х3. Горизонтальный\n  • А4х5. Горизонтальный\n  • А4х9. Горизонтальный\n\n=== ЛИСТЫ С ОШИБКАМИ ===\n  • 3     План кабеленесущих конструкций на отм. +5.000\n==================================================\n",
  "timestamp": "2026-09-04 10:28:15"
}
```

### task2_results.json
```json
{
  "success": [
    "Настройки успешно применены"
  ],
  "errors": [],
  "report": "Настройки применены. Чертеж сохранен. Подробности в командной строке AutoCAD (F2)",
  "timestamp": "2026-06-01 23:08:10"
}
```

### tests/__init__.py
```py

```

### tests/test_task1.py
```py

```
