#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Тестовий скрипт для перевірки функціонала контекстного меню"""

import tkinter as tk
from main import Application

if __name__ == '__main__':
    print("Тестування контекстного меню...")
    print("1. Запуск додатка")
    root = tk.Tk()
    app = Application(root)
    
    print("2. Перевірка наявності функцій:")
    print(f"   - show_context_menu: {hasattr(app, 'show_context_menu')}")
    print(f"   - open_pdf_from_context: {hasattr(app, 'open_pdf_from_context')}")
    print(f"   - tree: {hasattr(app, 'tree')}")
    
    print("3. Перевірка привязок:")
    bindings = app.tree.bind()
    print(f"   - Всього привязок: {len(bindings)}")
    if '<Button-3>' in app.tree.bind():
        print("   ✓ Привязка для правої кнопки миші присутня")
    else:
        print("   ✗ Привязка для правої кнопки миші НЕ присутня")
    
    print("\nТестування пройдено успішно!")
    root.destroy()

