#!/usr/bin/env python
"""
Скрипт для компіляції Python додатка в EXE файл за допомогою PyInstaller
"""

import os
import sys
import subprocess
import shutil
from pathlib import Path

def build_exe():
    """Будує EXE файл з PyInstaller"""
    
    # Дата часу для версії
    from datetime import datetime
    build_time = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    project_dir = Path(__file__).parent
    output_dir = project_dir / "dist"
    build_dir = project_dir / "build"
    
    # Параметри для PyInstaller
    pyinstaller_args = [
        "pyinstaller",
        "--name", "RecordsManager",  # Назва програми
        "--onefile",  # Один файл EXE
        "--windowed",  # Без консолі
    ]
    
    # Додавати icon якщо існує
    icon_path = project_dir / "icon.ico"
    if icon_path.exists():
        pyinstaller_args.extend(["--icon", str(icon_path)])
    
    # Додавати дані
    pyinstaller_args.extend([
        "--add-data", f"{project_dir / 'version.txt'};.",  # Включи файл версії
        "--add-data", f"{project_dir / 'template.docx'};.",  # Включи шаблон
        "--hidden-import=tkinter",  # Приховані імпорти
        "--hidden-import=sqlite3",
        "--hidden-import=docx",
        "--clean",  # Очистити попередні збірки
        "--distpath", str(output_dir),
        "--workpath", str(build_dir),
        "--specpath", str(project_dir),
        str(project_dir / "main.py"),
    ])
    
    print("=" * 60)
    print("КОМПІЛЯЦІЯ PYTHON ДОДАТКА В EXE")
    print("=" * 60)
    print(f"Папка проекту: {project_dir}")
    print(f"Папка виходу: {output_dir}")
    print(f"Команда: {' '.join(pyinstaller_args)}")
    print("=" * 60)
    
    # Запустити PyInstaller
    try:
        result = subprocess.run(pyinstaller_args, check=True)
        print("\n[OK] Компіляція успішна!")
        
        # Копіювати додаткові файли
        exe_path = output_dir / "RecordsManager.exe"
        if exe_path.exists():
            print(f"\n[OK] EXE файл створено: {exe_path}")
            
            # Копіювати version.txt
            version_src = project_dir / "version.txt"
            version_dst = output_dir / "version.txt"
            if version_src.exists():
                shutil.copy(version_src, version_dst)
                print(f"[OK] Файл версії скопійовано")
            
            # Копіювати шаблон
            template_src = project_dir / "template.docx"
            template_dst = output_dir / "template.docx"
            if template_src.exists():
                shutil.copy(template_src, template_dst)
                print(f"[OK] Шаблон скопійовано")
            
            print(f"\n[OK] Готово! EXE файл розташований в: {exe_path}")
        else:
            print(f"\n[ERROR] Помилка: EXE файл не знайдено!")
            return False
            
    except subprocess.CalledProcessError as e:
        print(f"\n[ERROR] Помилка при компіляції: {e}")
        return False
    except Exception as e:
        print(f"\n[ERROR] Невідома помилка: {e}")
        return False
    
    return True

def create_installer():
    """Створює інсталятор (опціонально)"""
    print("\n" + "=" * 60)
    print("ІНСТРУКЦІЇ ДЛЯ РОЗПОВСЮДЖЕННЯ")
    print("=" * 60)
    print("""
1. EXE файл знаходиться в папці 'dist/'
2. Для розповсюдження:
   - Скопіюйте файл RecordsManager.exe
   - Поширюйте користувачам
   
3. Для оновлень:
   - Збільшіть версію у файлі version.txt
   - Перекомпілюйте додаток
   - Завантажте новий EXE на сервер
   
4. Редактування update_checker.py:
   - Замініть YOUR_USERNAME та YOUR_REPO на ваші GitHub реквізити
   - Це дозволить автоматичну перевірку оновлень
""")

if __name__ == "__main__":
    success = build_exe()
    if success:
        create_installer()
        sys.exit(0)
    else:
        sys.exit(1)




