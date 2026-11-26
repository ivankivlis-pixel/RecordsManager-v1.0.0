import os
import sys
import json
import urllib.request
import urllib.error
from pathlib import Path
from tkinter import messagebox

class UpdateChecker:
    """Клас для перевірки та встановлення оновлень"""
    
    def __init__(self, app_dir=None):
        self.app_dir = app_dir or os.path.dirname(sys.executable if getattr(sys, 'frozen', False) else os.path.abspath(__file__))
        self.version_file = os.path.join(self.app_dir, 'version.txt')
        self.update_url = "https://raw.githubusercontent.com/ivankivlis-pixel/RecordsManager-v1.0.0/main/version.txt"
        self.current_version = self.load_version()
    
    def load_version(self):
        """Завантажує поточну версію з файлу"""
        try:
            if os.path.exists(self.version_file):
                with open(self.version_file, 'r', encoding='utf-8') as f:
                    return f.read().strip()
        except Exception as e:
            print(f"Помилка при завантаженні версії: {e}")
        return "1.0.0"
    
    def check_for_updates(self):
        """Перевіряє наявність оновлень на сервері"""
        try:
            with urllib.request.urlopen(self.update_url, timeout=5) as response:
                remote_version = response.read().decode('utf-8').strip()
                return remote_version, self.compare_versions(self.current_version, remote_version)
        except (urllib.error.URLError, urllib.error.HTTPError, Exception) as e:
            print(f"Помилка при перевірці оновлень: {e}")
            return None, False
    
    @staticmethod
    def compare_versions(current, remote):
        """Порівнює версії (True якщо є оновлення)"""
        try:
            current_parts = [int(x) for x in current.split('.')]
            remote_parts = [int(x) for x in remote.split('.')]
            
            # Вирівнюємо довжину масивів
            while len(current_parts) < len(remote_parts):
                current_parts.append(0)
            while len(remote_parts) < len(current_parts):
                remote_parts.append(0)
            
            return remote_parts > current_parts
        except Exception as e:
            print(f"Помилка при порівнянні версій: {e}")
            return False
    
    def save_version(self, version):
        """Зберігає нову версію в файл"""
        try:
            with open(self.version_file, 'w', encoding='utf-8') as f:
                f.write(version)
            self.current_version = version
            return True
        except Exception as e:
            print(f"Помилка при збереженні версії: {e}")
            return False

# Функція для інтеграції в головний додаток
def check_updates_on_startup(root):
    """Перевіряє оновлення при запуску додатка"""
    try:
        checker = UpdateChecker()
        remote_version, has_update = checker.check_for_updates()
        
        if has_update and remote_version:
            result = messagebox.askyesno(
                "Оновлення доступне",
                f"Доступна нова версія {remote_version}\n"
                f"Поточна версія: {checker.current_version}\n\n"
                f"Завантажити оновлення?"
            )
            if result:
                messagebox.showinfo(
                    "Оновлення",
                    "Будь ласка, завантажте нову версію з:\n"
                    "https://github.com/ivankivlis-pixel/RecordsManager-v1.0.0/releases"
                )
    except Exception as e:
        print(f"Помилка при перевірці оновлень: {e}")
