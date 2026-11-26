# Інструкція для розповсюдження та оновлення

## 📦 Що було скомпільовано

✅ **RecordsManager.exe** - готовий до розповсюдження файл (17.37 МБ)

### Розташування:
```
PythonProject/
└── dist/
    ├── RecordsManager.exe (ГОТОВО)
    ├── version.txt
    └── template.docx
```

## 🚀 Розповсюдження

### Способи розповсюдження:

#### 1️⃣ GitHub Releases (рекомендується)
```bash
1. Перейти на https://github.com/ivankivlis-pixel/RecordsManager-v1.0.0
2. Перейти на вкладку "Releases"
3. Натиснути "Create a new release"
4. Версія: v1.0.0
5. Назва: RecordsManager v1.0.0 Release
6. Завантажити файли:
   - RecordsManager.exe
   - version.txt
   - template.docx
   - README.md
   - USER_GUIDE.md
7. Опублікувати
```

#### 2️⃣ Пряме розповсюдження
- Відправте файл `RecordsManager.exe` користувачам
- Додайте посилання на документацію

#### 3️⃣ Хмарне зберігалище
- Google Drive, Dropbox, OneDrive
- Утримуйте посилання на актуальній версії

## 🔄 Система оновлення

### Як працює перевірка оновлень:

1. При запуску програма читає локальну версію з `version.txt`
2. Перевіряє GitHub на наявність нової версії
3. Якщо знайдено нову - пропонує завантажити

### Налаштування оновлень:

Отворіть файл `update_checker.py` та замініть:
```python
self.update_url = "https://raw.githubusercontent.com/ivankivlis-pixel/RecordsManager-v1.0.0/main/version.txt"
```

На ваше справжнє посилання GitHub.

## 📋 Файли для новой версії (v1.0.1 приклад)

### Крок 1: Оновити версію
```
version.txt:
1.0.0  →  1.0.1
```

### Крок 2: Скомпілювати нову версію
```bash
python build_exe.py
```

### Крок 3: Залити на GitHub
```bash
git add version.txt
git commit -m "Bump version to 1.0.1"
git push origin main
```

### Крок 4: Створити Release
```
GitHub → Releases → Create a new release
Tag: v1.0.1
Release name: RecordsManager v1.0.1
Завантажити новий RecordsManager.exe
```

## 🎯 Версіонування

### Система SemVer (X.Y.Z):
- **X** - Major (великі зміни, несумісні оновлення)
- **Y** - Minor (нові можливості, зворотно сумісні)
- **Z** - Patch (виправлення помилок)

### Приклад:
```
1.0.0 → 1.0.1 (виправлення помилки)
1.0.0 → 1.1.0 (нова можливість)
1.0.0 → 2.0.0 (велика зміна)
```

## 📝 Процес випуску нової версії

### 1. Розробка
```bash
git checkout -b develop
# Ведіть розробку в develop гілці
```

### 2. Тестування
```bash
python main.py
# Протестуйте всі можливості
```

### 3. Підготовка до випуску
```bash
# Оновіть version.txt
echo "1.1.0" > version.txt

# Оновіть RELEASE_NOTES.md
# Додайте опис нових можливостей

# Додайте в git
git add version.txt RELEASE_NOTES.md
git commit -m "Prepare release v1.1.0"
```

### 4. Компіляція
```bash
python build_exe.py
# Результат в dist/RecordsManager.exe
```

### 5. Завантаження на GitHub
```bash
git checkout main
git merge develop
git tag v1.1.0
git push origin main --tags
```

### 6. Створення Release на GitHub
- Відвідайте GitHub Releases
- Создайте новий Release з тегом v1.1.0
- Завантажте RecordsManager.exe
- Добавьте опис з RELEASE_NOTES.md

## 🔐 Безпека

### Контрольні суми для верифікації (SHA256):
```bash
# Генерація контрольної суми
certutil -hashfile RecordsManager.exe SHA256

# Приклад:
# SHA256: A1B2C3D4E5F6G7H8I9J0K1L2M3N4O5P6Q7R8S9T0
```

Опублікуйте контрольну суму на сайті для верифікації!

## 📊 Моніторинг оновлень

### Інформація про використання
Додайте ці рядки в `main.py` для анонімної статистики (опціонально):

```python
# Відправляє тільки версію та ОС
import platform
data = {"version": app.current_version, "os": platform.system()}
# Надішліть на ваш сервер
```

## 🎁 Функції для майбутніх версій

### Версія 1.1.0:
- [ ] Експорт у CSV
- [ ] Експорт у Excel
- [ ] Розширена статистика

### Версія 1.2.0:
- [ ] Синхронізація з хмарою
- [ ] Мультикористувацька версія
- [ ] Веб-інтерфейс

### Версія 2.0.0:
- [ ] Мобільне додаток
- [ ] API для інших додатків
- [ ] Плагіни

## 📞 Підтримка користувачів

### Шаблон для відповіді на Issues:
```markdown
Спасибо за звіт! Ми це дослідимо.

Для швидшого вирішення поділіться:
1. Версія програми
2. ОС і версія Windows
3. Кроки для відтворення
4. Скриншоти помилок

Більше інформації: https://github.com/ivankivlis-pixel/RecordsManager-v1.0.0/wiki
```

---

## Чек-лист для випуску:

- [ ] Версія оновлена в `version.txt`
- [ ] Дані відповідають `RELEASE_NOTES.md`
- [ ] Програма протестована
- [ ] EXE скомпільовано (`python build_exe.py`)
- [ ] GitHub tag створено (v1.X.X)
- [ ] Release завантажено на GitHub
- [ ] Документація актуальна
- [ ] Користувачі повідомлені

---

**Готово до розповсюдження!** 🎉

RecordsManager.exe розташований в папці `dist/` і готовий до поширення.
