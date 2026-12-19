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