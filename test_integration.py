#!/usr/bin/env python3
"""
Інтеграційний тест для перевірки автоматичних розрахунків у реальному додатку
"""

import sqlite3
import os
from datetime import datetime

# Налаштування та тестування
def test_database_integration():
    """Тестування збереження розрахованих значень у базі даних"""
    
    print("\n" + "="*60)
    print("ІНТЕГРАЦІЙНИЙ ТЕСТ: БАЗА ДАНИХ")
    print("="*60 + "\n")
    
    # Підключення до бази даних
    db_path = 'records.db'
    
    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # Перевірка існування таблиці
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='records'")
        if not cursor.fetchone():
            print("❌ Таблиця records не знайдена")
            return False
        
        print("✓ Таблиця records існує")
        
        # Перевірка наявності необхідних колонок
        required_columns = [
            'razom_dilova', 'razom_drova', 'razom_hmyz', 'razom_likvid',
            'dilova_hv', 'dilova_tv', 'dilova_ml',
            'drova_hv', 'drova_tv', 'drova_ml',
            'hmyz_hv', 'hmyz_tv', 'hmyz_ml'
        ]
        
        cursor.execute("PRAGMA table_info(records)")
        existing_columns = {row[1] for row in cursor.fetchall()}
        
        all_present = True
        for column in required_columns:
            if column in existing_columns:
                print(f"✓ Колонка '{column}' існує")
            else:
                print(f"❌ Колонка '{column}' НЕ знайдена")
                all_present = False
        
        if not all_present:
            return False
        
        # Тестування запису та читання
        print("\n" + "-"*60)
        print("Тестування запису/читання розрахованих значень")
        print("-"*60 + "\n")
        
        # Вставка тестового запису
        test_data = (
            'Тестове лісництво',  # lisnyctvo
            '1',  # kvartal
            '5',  # vydil
            100,  # ploshcha
            'Хвойне',  # gospodarstvo
            '',  # sklad
            '',  # vik
            '',  # povnota
            '',  # lisorubny
            '',  # data_lisorub
            '',  # vyd_korystuv
            '',  # sposib_rubki
            '',  # rik_rubki
            '',  # rozrad_vysot
            100,  # kilkist_derev
            0.5,  # objem_hlysta
            50,  # dilova_hv
            30,  # dilova_tv
            20,  # dilova_ml
            15,  # drova_hv
            25,  # drova_tv
            25,  # drova_ml
            5,  # hmyz_hv
            10,  # hmyz_tv
            10,  # hmyz_ml
            100,  # razom_dilova (50+30+20)
            65,  # razom_drova (15+25+25)
            25,  # razom_hmyz (5+10+10)
            165,  # razom_likvid (100+65)
            '',  # template_path
            '',  # zagotivelnyk
            '',  # nomer_dogovoru
            '',  # data_dogovoru
            None  # attached_pdf
        )
        
        cursor.execute('''
            INSERT INTO records (
                lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, sklad, vik, povnota,
                lisorubny, data_lisorub, vyd_korystuv, sposib_rubki, rik_rubki, rozrad_vysot,
                kilkist_derev, objem_hlysta, dilova_hv, dilova_tv, dilova_ml,
                drova_hv, drova_tv, drova_ml, hmyz_hv, hmyz_tv, hmyz_ml,
                razom_dilova, razom_drova, razom_hmyz, razom_likvid,
                template_path, zagotivelnyk, nomer_dogovoru, data_dogovoru, attached_pdf
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', test_data)
        
        conn.commit()
        record_id = cursor.lastrowid
        print(f"✓ Тестовий запис додано (ID: {record_id})")
        
        # Читання запису
        cursor.execute('SELECT * FROM records WHERE id = ?', (record_id,))
        record = cursor.fetchone()
        
        if not record:
            print(f"❌ Не вдалося прочитати запис {record_id}")
            conn.close()
            return False
        
        print("✓ Тестовий запис прочитано")
        
        # Перевірка значень
        print("\n" + "-"*60)
        print("Перевірка збережених розрахованих значень")
        print("-"*60 + "\n")
        
        # Індекси колонок (0-based)
        col_dilova_hv = 17
        col_dilova_tv = 20
        col_dilova_ml = 23
        col_drova_hv = 18
        col_drova_tv = 21
        col_drova_ml = 24
        col_hmyz_hv = 19
        col_hmyz_tv = 22
        col_hmyz_ml = 25
        col_razom_dilova = 26
        col_razom_drova = 27
        col_razom_hmyz = 28
        col_razom_likvid = 29
        
        # Перевірка
        checks = [
            (record[col_dilova_hv], 50, "Ділової хвойних"),
            (record[col_dilova_tv], 30, "Ділової твердих"),
            (record[col_dilova_ml], 20, "Ділової м'яких"),
            (record[col_drova_hv], 15, "Дров'яної хвойних"),
            (record[col_drova_tv], 25, "Дров'яної твердих"),
            (record[col_drova_ml], 25, "Дров'яної м'яких"),
            (record[col_hmyz_hv], 5, "Хмизу хвойних"),
            (record[col_hmyz_tv], 10, "Хмизу твердих"),
            (record[col_hmyz_ml], 10, "Хмизу м'яких"),
            (record[col_razom_dilova], 100, "Всього ділової"),
            (record[col_razom_drova], 65, "Всього дров'яної"),
            (record[col_razom_hmyz], 25, "Всього хмизу"),
            (record[col_razom_likvid], 165, "Разом ліквід"),
        ]
        
        all_correct = True
        for value, expected, field_name in checks:
            if value == expected:
                print(f"✓ {field_name}: {value} (правильно)")
            else:
                print(f"❌ {field_name}: {value} (очікувалось {expected})")
                all_correct = False
        
        # Видалення тестового запису
        cursor.execute('DELETE FROM records WHERE id = ?', (record_id,))
        conn.commit()
        print(f"\n✓ Тестовий запис видалено")
        
        conn.close()
        
        return all_correct
        
    except sqlite3.Error as e:
        print(f"❌ Помилка бази даних: {e}")
        return False
    except Exception as e:
        print(f"❌ Непередбачена помилка: {e}")
        return False

def main():
    """Основна функція для запуску тестів"""
    
    print("\n" + "="*60)
    print("КОМПЛЕКСНЕ ТЕСТУВАННЯ АВТОМАТИЧНИХ РОЗРАХУНКІВ")
    print("="*60)
    
    # Перевірка існування БД
    if not os.path.exists('records.db'):
        print("\n⚠️  Файл records.db не знайдено")
        print("   Програма буде тестована при першому запуску додатка")
        return
    
    # Запуск інтеграційного тесту
    result = test_database_integration()
    
    print("\n" + "="*60)
    if result:
        print("✓ ВСІ ТЕСТИ ПРОЙДЕНІ УСПІШНО")
    else:
        print("❌ ДЕЯКІ ТЕСТИ НЕ ПРОЙШЛИ")
    print("="*60 + "\n")

if __name__ == '__main__':
    main()

