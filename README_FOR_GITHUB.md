# RecordsManager

Українська система керування записами про лісосіки з автоматичним заповненням актів передачі.

## 🎯 Функціональність

- 📊 Управління базою даних записів про ділянки
- 📄 Автоматичне заповнення актів передачі Word
- 🔍 Пошук і фільтрація записів
- 🔄 Автоматична перевірка оновлень
- 🎨 Інтуїтивний зелений інтерфейс
- ⌨️ Підтримка гарячих клавіш

## ⚡ Швидкий старт

### Користувачам:
```bash
1. Завантажте RecordsManager.exe
2. Запустіть файл
3. Готово!
```

### Розробникам:
```bash
# Клонувати репозиторій
git clone https://github.com/YOUR_USERNAME/RecordsManager.git

# Встановити залежності
pip install -r requirements.txt

# Запустити программу
python main.py

# Скомпілювати в EXE
python build_exe.py
```

## 📋 Системні вимоги

- Windows 10/11 (64-bit)
- 100 МБ вільного місця
- 512 МБ RAM

## 📚 Документація

| Документ | Опис |
|----------|------|
| [README.md](README.md) | Повна документація проекту |
| [USER_GUIDE.md](USER_GUIDE.md) | Посібник для користувачів |
| [QUICKSTART.md](QUICKSTART.md) | Швидкий старт (5 хвилин) |
| [DEPLOYMENT_GUIDE.md](DEPLOYMENT_GUIDE.md) | Інструкція для розробників |
| [RELEASE_NOTES.md](RELEASE_NOTES.md) | Хронологія версій |

## 🔄 Версіонування

Система SemVer:
- **X.Y.Z** - Major.Minor.Patch
- Поточна версія: **1.0.0**

## 🚀 Випуск нової версії

```bash
# 1. Оновити версію
echo "1.1.0" > version.txt

# 2. Скомпілювати
python build_exe.py

# 3. Зробити commit
git add version.txt
git commit -m "Release v1.1.0"

# 4. Створити tag
git tag v1.1.0

# 5. Push на GitHub
git push origin main --tags

# 6. Завантажити EXE в Release
```

## 🛠️ Структура проекту

```
RecordsManager/
├── dist/                    # Скомпільовані файли
│   └── RecordsManager.exe
├── build/                   # Тимчасові файли
├── main.py                  # Основна програма
├── update_checker.py        # Модуль оновлень
├── build_exe.py             # Скрипт компіляції
├── version.txt              # Номер версії
├── template.docx            # Шаблон документа
├── requirements.txt         # Залежності Python
└── README.md                # Документація
```

## 📦 Залежності

- tkinter (вбудований)
- sqlite3 (вбудований)
- python-docx (для Word документів)

```bash
pip install python-docx
```

## 🐛 報告про помилки

Створіть [Issue](https://github.com/YOUR_USERNAME/RecordsManager/issues) з описом проблеми.

## 💡 Пропозиції

Маєте ідею? Створіть [Discussion](https://github.com/YOUR_USERNAME/RecordsManager/discussions) або Issue з міткою "enhancement".

## 📄 Ліцензія

[Вказати ліцензію - MIT, GPL, тощо]

## 👤 Автор

[Ваше ім'я](https://github.com/YOUR_USERNAME)

---

**Дякуємо за використання RecordsManager!** 🎉

Для деталей див. [документацію](README.md) або [швидкий старт](QUICKSTART.md).

