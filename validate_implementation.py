#!/usr/bin/env python3
"""
Валідація структури код - перевірка що всі bindings встановлені
"""

import re

def check_bindings_in_code():
    """Перевіряє наявність всіх необхідних bindings у main.py"""
    
    print("\n" + "="*70)
    print("ВАЛІДАЦІЯ BINDINGS У MAIN.PY")
    print("="*70 + "\n")
    
    with open('main.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Перевіряємо наявність bindings для дров'яної
    drova_bindings = [
        ('dilova_hv_entry.bind.*calculate_total_dilova', 'dilova_hv_entry -> calculate_total_dilova'),
        ('dilova_tv_entry.bind.*calculate_total_dilova', 'dilova_tv_entry -> calculate_total_dilova'),
        ('dilova_ml_entry.bind.*calculate_total_dilova', 'dilova_ml_entry -> calculate_total_dilova'),
        ('drova_hv_entry.bind.*calculate_total_drova', 'drova_hv_entry -> calculate_total_drova'),
        ('drova_tv_entry.bind.*calculate_total_drova', 'drova_tv_entry -> calculate_total_drova'),
        ('drova_ml_entry.bind.*calculate_total_drova', 'drova_ml_entry -> calculate_total_drova'),
    ]
    
    # Перевіряємо наявність bindings для хмизу
    hmyz_bindings = [
        ('hmyz_hv_entry.bind.*calculate_total_hmyz', 'hmyz_hv_entry -> calculate_total_hmyz'),
        ('hmyz_tv_entry.bind.*calculate_total_hmyz', 'hmyz_tv_entry -> calculate_total_hmyz'),
        ('hmyz_ml_entry.bind.*calculate_total_hmyz', 'hmyz_ml_entry -> calculate_total_hmyz'),
    ]
    
    # Перевіряємо наявність bindings для ліквіду
    likvid_bindings = [
        ('razom_dilova_entry.bind.*calculate_razom_likvid', 'razom_dilova_entry -> calculate_razom_likvid'),
        ('razom_drova_entry.bind.*calculate_razom_likvid', 'razom_drova_entry -> calculate_razom_likvid'),
    ]
    
    # Перевіряємо наявність методів
    method_checks = [
        ('def calculate_total_drova', 'calculate_total_drova method'),
        ('def calculate_total_hmyz', 'calculate_total_hmyz method'),
        ('def calculate_razom_likvid', 'calculate_razom_likvid method'),
    ]
    
    all_checks = drova_bindings + hmyz_bindings + likvid_bindings
    
    print("ПЕРЕВІРКА BINDINGS ПОЛІВ")
    print("-"*70)
    
    passed = 0
    failed = 0
    
    for pattern, description in all_checks:
        if re.search(pattern, content, re.DOTALL):
            print(f"✓ {description}")
            passed += 1
        else:
            print(f"❌ {description}")
            failed += 1
    
    print("\n" + "-"*70)
    print("ПЕРЕВІРКА МЕТОДІВ")
    print("-"*70)
    
    for pattern, description in method_checks:
        if pattern in content:
            print(f"✓ {description}")
            passed += 1
        else:
            print(f"❌ {description}")
            failed += 1
    
    # Перевірка каскадних викликів
    print("\n" + "-"*70)
    print("ПЕРЕВІРКА КАСКАДНИХ ВИКЛИКІВ")
    print("-"*70)
    
    cascade_checks = [
        ('def calculate_total_dilova.*calculate_razom_likvid', 
         'calculate_total_dilova викликає calculate_razom_likvid'),
        ('def calculate_total_drova.*calculate_razom_likvid',
         'calculate_total_drova викликає calculate_razom_likvid'),
    ]
    
    for pattern, description in cascade_checks:
        if re.search(pattern, content, re.DOTALL):
            print(f"✓ {description}")
            passed += 1
        else:
            print(f"❌ {description}")
            failed += 1
    
    # Перевірка оновлення on_record_select
    print("\n" + "-"*70)
    print("ПЕРЕВІРКА RECORD SELECTION LOGIC")
    print("-"*70)
    
    record_checks = [
        ('calculate_total_dilova()', 'calculate_total_dilova in on_record_select'),
        ('calculate_total_drova()', 'calculate_total_drova in on_record_select'),
        ('calculate_total_hmyz()', 'calculate_total_hmyz in on_record_select'),
        ('calculate_razom_likvid()', 'calculate_razom_likvid in on_record_select'),
    ]
    
    # Шукаємо в контексті on_record_select
    match = re.search(r'def on_record_select.*?(?=\n    def |\Z)', content, re.DOTALL)
    if match:
        on_record_select_code = match.group(0)
        
        for check, description in record_checks:
            if check in on_record_select_code:
                print(f"✓ {description}")
                passed += 1
            else:
                print(f"❌ {description}")
                failed += 1
    else:
        print("❌ on_record_select method not found")
        failed += 4
    
    # Результати
    print("\n" + "="*70)
    print(f"РЕЗУЛЬТАТИ: {passed} пройдено, {failed} невдало")
    print("="*70)
    
    return failed == 0

def check_method_implementations():
    """Перевіряє коректність реалізації методів"""
    
    print("\n" + "="*70)
    print("ВАЛІДАЦІЯ РЕАЛІЗАЦІЇ МЕТОДІВ")
    print("="*70 + "\n")
    
    with open('main.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    methods_to_check = [
        ('calculate_total_drova', 'drova_hv', 'drova_tv', 'drova_ml', 'razom_drova'),
        ('calculate_total_hmyz', 'hmyz_hv', 'hmyz_tv', 'hmyz_ml', 'razom_hmyz'),
        ('calculate_razom_likvid', 'razom_dilova', 'razom_drova', 'razom_likvid'),
    ]
    
    all_ok = True
    
    for method_data in methods_to_check:
        method_name = method_data[0]
        required_fields = method_data[1:]
        
        # Знаходимо метод
        pattern = rf'def {method_name}.*?(?=\n    def |\Z)'
        match = re.search(pattern, content, re.DOTALL)
        
        if not match:
            print(f"❌ Метод {method_name} не знайдено")
            all_ok = False
            continue
        
        method_code = match.group(0)
        
        print(f"\n✓ Метод {method_name} знайдено")
        
        missing = []
        for field in required_fields:
            if field in method_code:
                print(f"  ✓ Використовує: {field}")
            else:
                print(f"  ❌ Не використовує: {field}")
                missing.append(field)
                all_ok = False
        
        # Перевірка обробки помилок
        if 'try:' in method_code and 'except' in method_code:
            print(f"  ✓ Включена обробка помилок")
        else:
            print(f"  ❌ Відсутня обробка помилок")
            all_ok = False
        
        # Перевірка обробки "-"
        if '!= "-"' in method_code:
            print(f"  ✓ Обробляє символ '-'")
        else:
            print(f"  ❌ Не обробляє символ '-'")
            all_ok = False
    
    print("\n" + "="*70)
    if all_ok:
        print("✓ ВСІ МЕТОДИ КОРЕКТНО РЕАЛІЗОВАНІ")
    else:
        print("❌ ДЕЯКІ МЕТОДИ РЕАЛІЗОВАНІ НЕПРАВИЛЬНО")
    print("="*70 + "\n")
    
    return all_ok

if __name__ == '__main__':
    bindings_ok = check_bindings_in_code()
    methods_ok = check_method_implementations()
    
    print("\n" + "="*70)
    print("ОСТАТОЧНИЙ РЕЗУЛЬТАТ")
    print("="*70)
    
    if bindings_ok and methods_ok:
        print("✓ ВСІ ВАЛІДАЦІЇ ПРОЙДЕНІ УСПІШНО")
        print("\nДодаток готовий до використання!")
    else:
        print("❌ ДЕЯКІ ВАЛІДАЦІЇ НЕ ПРОЙШЛИ")
        print("\nПотрібно виправити помилки перед розгортанням")
    
    print("="*70 + "\n")

