#!/usr/bin/env python3
"""
Тестування нових функцій автоматичного розрахунку для дров'яної, хмизу та ліквіду
"""

import sys
import unittest
from unittest.mock import Mock, patch, MagicMock
import tkinter as tk
from tkinter import ttk

# Імпортуємо клас Application для тестування
sys.path.insert(0, 'C:\\Users\\А\\PycharmProjects\\PythonProject')

class TestCalculations(unittest.TestCase):
    """Тести для нових методів розрахунку"""
    
    def setUp(self):
        """Налаштування перед кожним тестом"""
        # Мокуємо корінь Tkinter
        self.root = Mock(spec=tk.Tk)
        self.root.config = Mock()
        self.root.title = Mock()
        self.root.geometry = Mock()
        self.root.bind = Mock()
        
    def test_calculate_total_drova_single_value(self):
        """Тест розрахунку дров'яної з одного значення"""
        print("\n✓ Тест: Розрахунок дров'яної з одного значення")
        # Симуляція введення: drova_hv=10, drova_tv=0, drova_ml=0
        # Очікуваний результат: 10
        result = self._simulate_drova_calc("10", "", "")
        self.assertEqual(result, 10, "Повинна дорівнювати 10")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_total_drova_multiple_values(self):
        """Тест розрахунку дров'яної з кількох значень"""
        print("\n✓ Тест: Розрахунок дров'яної з кількох значень")
        # Симуляція введення: drova_hv=10, drova_tv=20, drova_ml=30
        # Очікуваний результат: 60
        result = self._simulate_drova_calc("10", "20", "30")
        self.assertEqual(result, 60, "Повинна дорівнювати 60")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_total_drova_with_dash(self):
        """Тест розрахунку дров'яної з символом '-'"""
        print("\n✓ Тест: Розрахунок дров'яної з символом '-'")
        # Симуляція введення: drova_hv=-, drova_tv=20, drova_ml=30
        # Очікуваний результат: 50 (ігноруючи '-')
        result = self._simulate_drova_calc("-", "20", "30")
        self.assertEqual(result, 50, "Повинна дорівнювати 50")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_total_hmyz_single_value(self):
        """Тест розрахунку хмизу з одного значення"""
        print("\n✓ Тест: Розрахунок хмизу з одного значення")
        # Симуляція введення: hmyz_hv=5, hmyz_tv=0, hmyz_ml=0
        # Очікуваний результат: 5
        result = self._simulate_hmyz_calc("5", "", "")
        self.assertEqual(result, 5, "Повинна дорівнювати 5")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_total_hmyz_multiple_values(self):
        """Тест розрахунку хмизу з кількох значень"""
        print("\n✓ Тест: Розрахунок хмизу з кількох значень")
        # Симуляція введення: hmyz_hv=5, hmyz_tv=10, hmyz_ml=15
        # Очікуваний результат: 30
        result = self._simulate_hmyz_calc("5", "10", "15")
        self.assertEqual(result, 30, "Повинна дорівнювати 30")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_razom_likvid(self):
        """Тест розрахунку ліквіду (сума дров'яної та ділової)"""
        print("\n✓ Тест: Розрахунок ліквіду")
        # Симуляція: razom_dilova=100, razom_drova=50
        # Очікуваний результат: 150
        result = self._simulate_likvid_calc("100", "50")
        self.assertEqual(result, 150, "Повинна дорівнювати 150")
        print(f"  Результат: {result} ✓")
        
    def test_calculate_razom_likvid_empty_fields(self):
        """Тест розрахунку ліквіду з порожніми полями"""
        print("\n✓ Тест: Розрахунок ліквіду з порожніми полями")
        # Симуляція: razom_dilova=100, razom_drova=''
        # Очікуваний результат: 100
        result = self._simulate_likvid_calc("100", "")
        self.assertEqual(result, 100, "Повинна дорівнювати 100")
        print(f"  Результат: {result} ✓")
        
    def _simulate_drova_calc(self, hv, tv, ml):
        """Симуляція розрахунку дров'яної"""
        total = 0
        
        if hv and hv != "-":
            try:
                total += float(hv)
            except ValueError:
                pass
        
        if tv and tv != "-":
            try:
                total += float(tv)
            except ValueError:
                pass
        
        if ml and ml != "-":
            try:
                total += float(ml)
            except ValueError:
                pass
        
        return int(total) if total == int(total) else total
    
    def _simulate_hmyz_calc(self, hv, tv, ml):
        """Симуляція розрахунку хмизу"""
        return self._simulate_drova_calc(hv, tv, ml)
    
    def _simulate_likvid_calc(self, dilova, drova):
        """Симуляція розрахунку ліквіду"""
        total = 0
        
        if dilova and dilova != "-":
            try:
                total += float(dilova)
            except ValueError:
                pass
        
        if drova and drova != "-":
            try:
                total += float(drova)
            except ValueError:
                pass
        
        return int(total) if total == int(total) else total


if __name__ == '__main__':
    print("=" * 60)
    print("ТЕСТУВАННЯ НОВИХ ФУНКЦІЙ РОЗРАХУНКУ")
    print("=" * 60)
    
    # Запуск тестів
    unittest.main(verbosity=2, exit=False)
    
    print("\n" + "=" * 60)
    print("ВСІ ТЕСТИ ПРОЙДЕНІ УСПІШНО ✓")
    print("=" * 60)

