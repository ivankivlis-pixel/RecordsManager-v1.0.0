#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Тестування функції автоматичного розрахунку суми "Всього ділової"
"""

# Функція для тестування розрахунків
def calculate_total_dilova(dilova_hv, dilova_tv, dilova_ml):
    """Тестова функція для перевірки логіки розрахунку"""
    total = 0
    
    # Додавання значень до суми, ігнорування пустих полів та "-"
    if dilova_hv and dilova_hv != "-":
        try:
            total += float(dilova_hv)
        except ValueError:
            pass
    
    if dilova_tv and dilova_tv != "-":
        try:
            total += float(dilova_tv)
        except ValueError:
            pass
    
    if dilova_ml and dilova_ml != "-":
        try:
            total += float(dilova_ml)
        except ValueError:
            pass
    
    # Повернення розраховуємого значення
    if total > 0 or (dilova_hv and dilova_hv != "-") or (dilova_tv and dilova_tv != "-") or (dilova_ml and dilova_ml != "-"):
        total_int = int(total) if total == int(total) else total
        return str(total_int)
    return ""

# Тести
test_cases = [
    ("10", "20", "30", "60"),  # 10 + 20 + 30 = 60
    ("5", "10", "-", "15"),    # 5 + 10 = 15 (ігноруємо "-")
    ("", "10", "20", "30"),    # 10 + 20 = 30 (ігноруємо пусто)
    ("-", "-", "-", ""),       # Всі "-" = пусто
    ("100", "", "", "100"),    # Тільки перший параметр
    ("", "", "", ""),          # Всі пусто = пусто
    ("50.5", "25.5", "24", "100"),  # 50.5 + 25.5 + 24 = 100
]

print("Тестування функції calculate_total_dilova:")
print("=" * 80)

for i, (hv, tv, ml, expected) in enumerate(test_cases, 1):
    result = calculate_total_dilova(hv, tv, ml)
    status = "✓ PASS" if result == expected else "✗ FAIL"
    print(f"Тест {i}: {status}")
    print(f"  Вхідні дані: хвойні={repr(hv)}, твердіїсті={repr(tv)}, м'яколистяні={repr(ml)}")
    print(f"  Очікуваний результат: {repr(expected)}")
    print(f"  Отриманий результат: {repr(result)}")
    print()

print("=" * 80)
print("Тестування завершено!")

