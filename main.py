import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import threading
import queue
# from datetime import datetime
from docx import Document
import os
import tempfile
import subprocess
import sys
from pathlib import Path
from update_checker import check_updates_on_startup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from ai_agent import (
    DEFAULT_MODEL,
    build_records_context,
    generate_report,
    search_database,
)
# from datetime import datetime

class Application:
    CONTRACT_FILTER_FIELDS = (
        ("ID", "id"),
        ("Лісництво", "lisnyctvo"),
        ("Заготівельник", "zagotivelnyk"),
        ("Номер договору", "nomer_dogovoru"),
        ("Дата договору", "data_dogovoru"),
        ("Спосіб рубки", "sposib_rubki"),
        ("Квартал", "kvartal"),
        ("Виділ", "vydil"),
        ("Площа", "ploshcha"),
        ("Всього ліквіду", "razom_likvid"),
    )

    def __init__(self, root):
        self.root = root
        self.root.title("Лісозаготівля")
        self.root.geometry("1400x760")
        self.root.config(bg="lightgreen")

        self.attached_pdf_data = None  # Для зберігання бінарних даних PDF

        # Ініціалізація бази даних
        self.init_database()

        # Створення елементів інтерфейсу
        self.create_widgets()

        # Завантаження даних для відображення
        self.load_data()

    def get_application_dir(self):
        """Повертає папку, поруч із EXE або вихідним скриптом."""
        if getattr(sys, "frozen", False):
            return Path(sys.executable).resolve().parent
        return Path(__file__).resolve().parent

    def get_database_path(self, filename="records.db"):
        """Повертає абсолютний шлях до БД програми."""
        application_db = self.get_application_dir() / filename
        if application_db.exists():
            return application_db

        working_db = Path.cwd() / filename
        if working_db.exists():
            return working_db

        return application_db

    def reconnect_database(self):
        """Повторно відкриває основну БД за абсолютним шляхом."""
        database_path = self.get_database_path()
        self.conn = sqlite3.connect(str(database_path))
        self.cursor = self.conn.cursor()
        return database_path

    def init_database(self):
        """Ініціалізація бази даних SQLite"""
        try:
            # Підключення до бази даних (створиться автоматично, якщо не існує)
            self.conn = sqlite3.connect(str(self.get_database_path()))
            self.cursor = self.conn.cursor()

            # Створення таблиці, якщо вона не існує
            self.cursor.execute('''
                                CREATE TABLE IF NOT EXISTS records
                                (
                                    id
                                    INTEGER
                                    PRIMARY
                                    KEY
                                    AUTOINCREMENT,
                                    lisnyctvo
                                    TEXT
                                    NOT
                                    NULL,
                                    kvartal
                                    TEXT,
                                    vydil
                                    TEXT,
                                    ploshcha
                                    INTEGER,
                                    gospodarstvo
                                    TEXT,
                                    sklad
                                    TEXT,
                                    vik
                                    TEXT,
                                    povnota
                                    TEXT,
                                    lisorubny
                                    TEXT,
                                    data_lisorub
                                    INTEGER,
                                    vyd_korystuv
                                    TEXT,
                                    sposib_rubki
                                    TEXT,
                                    rik_rubki
                                    TEXT,
                                    rozrad_vysot
                                    TEXT,
                                    kilkist_derev
                                    INTEGER,
                                    objem_hlysta
                                    INTEGER,
                                    dilova_hv
                                    INTEGER,
                                    drova_hv
                                    INTEGER,
                                    hmyz_hv
                                    INTEGER,
                                    dilova_tv
                                    INTEGER,
                                    drova_tv
                                    INTEGER,
                                    hmyz_tv
                                    INTEGER,
                                    dilova_ml
                                    INTEGER,
                                    drova_ml
                                    INTEGER,
                                    hmyz_ml
                                    INTEGER,
                                    razom_dilova
                                    INTEGER,
                                    razom_drova
                                    INTEGER,
                                    razom_hmyz
                                    INTEGER,
                                    razom_likvid
                                    INTEGER,
                                    lisnychyj
                                    TEXT,
                                    vykonavec
                                    TEXT,
                                    'notes'
                                    'TEXT',
                                    'created_date'
                                    'TEXT',
                                    template_path
                                    TEXT,
                                    zagotivelnyk
                                    TEXT,
                                    nomer_dogovoru
                                    TEXT,
                                    data_dogovoru
                                    TEXT,
                                    attached_pdf
                                    BLOB
                                )
                                ''')
            self.ensure_records_columns({
                "zagotivelnyk": "TEXT",
                "nomer_dogovoru": "TEXT",
                "data_dogovoru": "TEXT",
                "attached_pdf": "BLOB",
            })
            
            # Створення таблиці akty_zagotivli
            self.cursor.execute('''
                                CREATE TABLE IF NOT EXISTS akty_zagotivli
                                (
                                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                                    record_id INTEGER NOT NULL,
                                    vykonavec TEXT,
                                    lisnyctvo TEXT,
                                    kvartal TEXT,
                                    vydil TEXT,
                                    rubka TEXT,
                                    lisorubny TEXT,
                                    data_lk TEXT,
                                    dogovir TEXT,
                                    data_dog TEXT,
                                    objem REAL,
                                    suma_bez_pdv REAL,
                                    pdv REAL,
                                    suma_z_pdv REAL,
                                    FOREIGN KEY (record_id) REFERENCES records (id)
                                )
                                ''')
            # Створення таблиці kontragenty
            self.cursor.execute('''
                                CREATE TABLE IF NOT EXISTS kontragenty
                                (
                                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                                    nazva TEXT,
                                    kerivnyk TEXT,
                                    imja_kerivnyka TEXT,
                                    edrpou TEXT,
                                    adres TEXT
                                )
                                ''')
            
            self.conn.commit()
        except sqlite3.Error as e:
            messagebox.showerror("Помилка БД", f"Не вдалося створити базу даних: {e}")

    def ensure_records_columns(self, required_columns):
        """Додає відсутні колонки у таблицю records для сумісності зі старою БД."""
        self.cursor.execute("PRAGMA table_info(records)")
        existing_columns = {row[1] for row in self.cursor.fetchall()}

        for column_name, column_type in required_columns.items():
            if column_name not in existing_columns:
                self.cursor.execute(f"ALTER TABLE records ADD COLUMN {column_name} {column_type}")

    def load_contractor_agreements_for_autocomplete(self):
        """Завантажує заготівельників і номери договорів для підказок."""
        try:
            self.cursor.execute("PRAGMA table_info(dogovory_kontragentiv)")
            schema = self.cursor.fetchall()
            column_names = {column[1].lower(): column[1] for column in schema}
            contractor_column = column_names.get("vykonavec")
            contract_column = column_names.get("nomer_dogovoru")
            date_column = column_names.get("data")
            if not contractor_column or not contract_column or not date_column:
                raise sqlite3.OperationalError(
                    "Таблиця dogovory_kontragentiv має містити поля "
                    "vykonavec, nomer_dogovoru і data"
                )

            quoted_contractor = '"' + contractor_column.replace('"', '""') + '"'
            quoted_contract = '"' + contract_column.replace('"', '""') + '"'
            quoted_date = '"' + date_column.replace('"', '""') + '"'
            self.cursor.execute(
                f"SELECT {quoted_contractor}, {quoted_contract}, {quoted_date} "
                f"FROM dogovory_kontragentiv"
            )
            agreements = self.cursor.fetchall()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося завантажити заготівельників і договори: {error}",
                parent=self.root
            )
            return {}, {}

        contracts_by_contractor = {}
        contract_dates = {}
        for contractor, contract_number, contract_date in agreements:
            if contractor is None or not str(contractor).strip():
                continue
            contractor = str(contractor).strip()
            contracts = contracts_by_contractor.setdefault(contractor, [])
            normalized_number = (
                str(contract_number).strip()
                if contract_number is not None else ""
            )
            normalized_date = (
                str(contract_date).strip()
                if contract_date is not None else ""
            )
            if normalized_number and normalized_date:
                contract_dates.setdefault(
                    (contractor.casefold(), normalized_number.casefold()),
                    normalized_date
                )
            if (
                normalized_number
                and normalized_number not in contracts
            ):
                contracts.append(normalized_number)
        return contracts_by_contractor, contract_dates

    def refresh_contractor_agreement_autocomplete(self):
        (
            self.contracts_by_contractor,
            self.contract_dates_by_contractor_and_number
        ) = self.load_contractor_agreements_for_autocomplete()
        self.contractor_names = list(self.contracts_by_contractor)
        self.contract_numbers_by_contractor = {
            contractor.casefold(): numbers
            for contractor, numbers in self.contracts_by_contractor.items()
        }

    def bind_autocomplete(self, entry, values_provider, on_change=None):
        """Показує підказки для Entry без обмеження введення списком."""
        popup = tk.Toplevel(entry)
        popup.withdraw()
        popup.overrideredirect(True)
        listbox = tk.Listbox(popup, height=8, exportselection=False)
        listbox.pack(fill=tk.BOTH, expand=True)
        matches = []

        def hide_popup():
            popup.withdraw()

        def choose_match(index):
            if 0 <= index < len(matches):
                entry.delete(0, tk.END)
                entry.insert(0, matches[index])
                hide_popup()
                if on_change:
                    on_change(matches[index])
                entry.focus_set()

        def on_listbox_click(event):
            index = listbox.nearest(event.y)
            choose_match(index)
            return "break"

        listbox.bind("<Button-1>", on_listbox_click)
        listbox.bind(
            "<Return>",
            lambda _event: choose_match(listbox.curselection()[0])
            if listbox.curselection() else "break"
        )

        def on_key_release(event):
            if event.keysym in {"Return", "Escape", "Up", "Down"}:
                return

            query = entry.get().strip().casefold()
            if on_change:
                on_change(entry.get().strip())
            matches[:] = [
                value for value in values_provider()
                if query and query in value.casefold()
            ]
            if not matches:
                hide_popup()
                return

            listbox.delete(0, tk.END)
            for value in matches:
                listbox.insert(tk.END, value)
            popup.update_idletasks()
            row_height = max(1, listbox.winfo_reqheight() // 8)
            height = min(len(matches), 8) * row_height
            popup.geometry(
                f"{entry.winfo_width()}x{height}+"
                f"{entry.winfo_rootx()}+"
                f"{entry.winfo_rooty() + entry.winfo_height()}"
            )
            popup.deiconify()
            popup.lift()

        def on_key_press(event):
            if event.keysym == "Escape":
                hide_popup()
            elif event.keysym == "Down" and matches:
                listbox.selection_clear(0, tk.END)
                listbox.selection_set(0)
                listbox.activate(0)
                listbox.focus_set()
                return "break"

        def on_focus_out(_event):
            entry.after_idle(
                lambda: hide_popup()
                if entry.focus_get() is not listbox else None
            )

        entry.bind("<KeyRelease>", on_key_release)
        entry.bind("<KeyPress>", on_key_press)
        entry.bind("<FocusOut>", on_focus_out)
        listbox.bind("<FocusOut>", lambda _event: hide_popup())

    def create_widgets(self):
        """Створення графічного інтерфейсу"""
        main_menu = tk.Menu(self.root)

        zagot_menu = tk.Menu(main_menu, tearoff=0)
        brig_menu = tk.Menu(main_menu, tearoff=0)
        zagot_menu.add_command(label="Оновити список", command=self.open_update_list_window)
        zagot_menu.add_separator()
        zagot_menu.add_command(label="Експорт в Excel", command=self.open_export_window)
        zagot_menu.add_command(label="Переглянути акт передачі", command=self.view_transfer_act)
        
        # Підменю Акти заготівлі
        akty_menu = tk.Menu(zagot_menu, tearoff=0)
        akty_menu.add_command(label="Переглянути акти", command=self.open_akty_zagotivli_window)
        akty_menu.add_command(label="Додати акт", command=self.open_add_akty_window)
        zagot_menu.add_cascade(label="Акти заготівлі", menu=akty_menu)
        
        main_menu.add_cascade(label="Лісосіки", menu=zagot_menu)
        main_menu.add_cascade(label="Заготівельники", menu=brig_menu)
        reports_menu = tk.Menu(main_menu, tearoff=0)
        reports_menu.add_command(
            label="AI-звіт за базою records",
            command=self.open_ai_report_window
        )
        reports_menu.add_command(
            label="AI-пошук по всіх таблицях",
            command=self.open_ai_database_search_window
        )
        main_menu.add_cascade(label="AI-звіти", menu=reports_menu)
        brig_menu.add_command(label="Передані лісосіки", command=self.open_contracts_window)
        brig_menu.add_command(
            label="Перелік заготівельників",
            command=self.open_contractors_list_window
        )
        brig_menu.add_command(
            label="Договори контрагентів",
            command=self.open_contractor_agreements_window
        )
        
        # Меню "Налаштування"
        settings_menu = tk.Menu(main_menu, tearoff=0)
        main_menu.add_cascade(label="Налаштування", menu=settings_menu)
        settings_menu.add_command(label="Резервне копіювання", command=self.backup_database)
        settings_menu.add_command(label="Відновлення", command=self.restore_database)
        
        self.root.config(menu=main_menu)
        
        # Основний контейнер
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # === Секція введення даних ===
        input_frame = ttk.LabelFrame(main_frame, text="Введення даних", padding="10")
        input_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        # Поля введення
        ttk.Label(input_frame, text="Лісництво:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.lisnyctvo_entry = ttk.Combobox(
            input_frame,
            width=20,
            state="readonly",
            values=[
                "Білоберезьке",
                "Жеревське",
                "Леонівське",
                "Макарівське",
                "Обуховицьке",
                "Оранське",
                "Розважівське",
                "Феневицьке",
                "Зеленополянське",
                "Радинське",
            ],
        )
        self.lisnyctvo_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=2, padx=5)

        ttk.Label(input_frame, text="Квартал:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.kvartal_entry = ttk.Entry(input_frame, width=20)
        self.kvartal_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=2, padx=5)

        ttk.Label(input_frame, text="Виділ:").grid(row=2, column=0, sticky=tk.W, pady=2)
        self.vydil_entry = ttk.Entry(input_frame, width=20)
        self.vydil_entry.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=2, padx=5)

        ttk.Label(input_frame, text="Площа:").grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ploshcha_entry = ttk.Entry(input_frame, width=20)
        (self.ploshcha_entry.grid(row=3, column=1, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Господарство:").grid(row=4, column=0, sticky=tk.W, pady=2)
        self.gospodarstvo_entry = ttk.Combobox(
            input_frame,
            width=20,
            values=["Хвойне", "Твердолистяне", "М'яколистяне"],)
        (self.gospodarstvo_entry.grid(row=4, column=1, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Склад:").grid(row=5, column=0, sticky=tk.W, pady=2)
        self.sklad_entry = ttk.Entry(input_frame, width=20)
        (self.sklad_entry.grid(row=5, column=1, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Повнота:").grid(row=6, column=0, sticky=tk.W, pady=2)
        self.povnota_entry = ttk.Entry(input_frame, width=20)
        (self.povnota_entry.grid(row=6, column=1, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Вік:").grid(row=7, column=0, sticky=tk.W, pady=2)
        self.vik_entry = ttk.Entry(input_frame, width=20)
        (self.vik_entry.grid(row=7, column=1, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Лісорубний квиток №:").grid(row=0, column=3, sticky=tk.W, pady=2)
        self.lisorubny_entry = ttk.Entry(input_frame, width=25)
        (self.lisorubny_entry.grid(row=0, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Дата л/к:").grid(row=1, column=3, sticky=tk.W, pady=2)
        self.data_lisorub_entry = ttk.Entry(input_frame, width=20)
        (self.data_lisorub_entry.grid(row=1, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Вид користування:").grid(row=2, column=3, sticky=tk.W, pady=2)
        self.vyd_korystuv_entry = ttk.Combobox(
            input_frame,
            width=20,
            values=["Головне", "Проміжне"],)
        (self.vyd_korystuv_entry.grid(row=2, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Спосіб рубки:").grid(row=3, column=3, sticky=tk.W, pady=2)
        self.sposib_rubki_entry = ttk.Combobox(
            input_frame,
            width=20,
            values=["Суцільний (суцільнолісосічна рубка головного користування)", "Суцільний (суцільна санітарна рубка)", "Вибірковий (Прохідна рубка)", "Вибірковий (Вибіркова санітарна рубка)", "Вибірковий (Прорідження)", "Вибірковий (Прочищення)", "Вибірковий (Освітлення)"])
        (self.sposib_rubki_entry.grid(row=3, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Рік рубки:").grid(row=4, column=3, sticky=tk.W, pady=2)
        self.rik_rubki_entry = ttk.Entry(input_frame, width=20)
        (self.rik_rubki_entry.grid(row=4, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Розряд висот:").grid(row=5, column=3, sticky=tk.W, pady=2)
        self.rozrad_vysot_entry = ttk.Entry(input_frame, width=20)
        (self.rozrad_vysot_entry.grid(row=5, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Кількість дерев:").grid(row=6, column=3, sticky=tk.W, pady=2)
        self.kilkist_derev_entry = ttk.Entry(input_frame, width=20)
        (self.kilkist_derev_entry.grid(row=6, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Середній об'єм хлиста:").grid(row=7, column=3, sticky=tk.W, pady=2)
        self.objem_hlysta_entry = ttk.Entry(input_frame, width=20)
        (self.objem_hlysta_entry.grid(row=7, column=4, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Ділової хвойних:").grid(row=0, column=5, sticky=tk.W, pady=2)
        self.dilova_hv_entry = ttk.Entry(input_frame, width=20)
        (self.dilova_hv_entry.grid(row=0, column=6, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.dilova_hv_entry.bind("<KeyRelease>", self.calculate_total_dilova)

        ttk.Label(input_frame, text="Дров'яної хвойних:").grid(row=0, column=7, sticky=tk.W, pady=2)
        self.drova_hv_entry = ttk.Entry(input_frame, width=20)
        (self.drova_hv_entry.grid(row=0, column=8, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.drova_hv_entry.bind("<KeyRelease>", self.calculate_total_drova)

        ttk.Label(input_frame, text="Хмизу хвойних:").grid(row=0, column=9, sticky=tk.W, pady=2)
        self.hmyz_hv_entry = ttk.Entry(input_frame, width=20)
        (self.hmyz_hv_entry.grid(row=0, column=10, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.hmyz_hv_entry.bind("<KeyRelease>", self.calculate_total_hmyz)

        ttk.Label(input_frame, text="Ділової тверд-них:").grid(row=1, column=5, sticky=tk.W, pady=2)
        self.dilova_tv_entry = ttk.Entry(input_frame, width=20)
        (self.dilova_tv_entry.grid(row=1, column=6, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.dilova_tv_entry.bind("<KeyRelease>", self.calculate_total_dilova)

        ttk.Label(input_frame, text="Дров'яної тверд-них:").grid(row=1, column=7, sticky=tk.W, pady=2)
        self.drova_tv_entry = ttk.Entry(input_frame, width=20)
        (self.drova_tv_entry.grid(row=1, column=8, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.drova_tv_entry.bind("<KeyRelease>", self.calculate_total_drova)

        ttk.Label(input_frame, text="Хмизу тверд-них:").grid(row=1, column=9, sticky=tk.W, pady=2)
        self.hmyz_tv_entry = ttk.Entry(input_frame, width=20)
        (self.hmyz_tv_entry.grid(row=1, column=10, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.hmyz_tv_entry.bind("<KeyRelease>", self.calculate_total_hmyz)

        ttk.Label(input_frame, text="Ділової мяко-них:").grid(row=2, column=5, sticky=tk.W, pady=2)
        self.dilova_ml_entry = ttk.Entry(input_frame, width=20)
        (self.dilova_ml_entry.grid(row=2, column=6, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.dilova_ml_entry.bind("<KeyRelease>", self.calculate_total_dilova)

        ttk.Label(input_frame, text="Дров'яної мяко-них:").grid(row=2, column=7, sticky=tk.W, pady=2)
        self.drova_ml_entry = ttk.Entry(input_frame, width=20)
        (self.drova_ml_entry.grid(row=2, column=8, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.drova_ml_entry.bind("<KeyRelease>", self.calculate_total_drova)

        ttk.Label(input_frame, text="Хмизу м'яко-них:").grid(row=2, column=9, sticky=tk.W, pady=2)
        self.hmyz_ml_entry = ttk.Entry(input_frame, width=20)
        (self.hmyz_ml_entry.grid(row=2, column=10, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.hmyz_ml_entry.bind("<KeyRelease>", self.calculate_total_hmyz)

        ttk.Label(input_frame, text="Всього ділової :").grid(row=3, column=5, sticky=tk.W, pady=2)
        self.razom_dilova_entry = ttk.Entry(input_frame, width=20)
        (self.razom_dilova_entry.grid(row=3, column=6, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.razom_dilova_entry.bind("<KeyRelease>", self.calculate_razom_likvid)

        ttk.Label(input_frame, text="Всього дров'яної:").grid(row=3, column=7, sticky=tk.W, pady=2)
        self.razom_drova_entry = ttk.Entry(input_frame, width=20)
        (self.razom_drova_entry.grid(row=3, column=8, sticky=(tk.W, tk.E), pady=2, padx=5))
        self.razom_drova_entry.bind("<KeyRelease>", self.calculate_razom_likvid)

        ttk.Label(input_frame, text="Всього хмизу:").grid(row=3, column=9, sticky=tk.W, pady=2)
        self.razom_hmyz_entry = ttk.Entry(input_frame, width=20)
        (self.razom_hmyz_entry.grid(row=3, column=10, sticky=(tk.W, tk.E), pady=2, padx=5))

        ttk.Label(input_frame, text="Разом ліквід:").grid(row=5, column=9, sticky=tk.W, pady=2)
        self.razom_likvid_entry = ttk.Entry(input_frame, width=20)
        (self.razom_likvid_entry.grid(row=5, column=10, sticky=(tk.W, tk.E), pady=2, padx=5))

        self.refresh_contractor_agreement_autocomplete()

        ttk.Label(input_frame, text="Заготівельник:").grid(row=5, column=5, sticky=tk.W, pady=2)
        self.zagotivelnyk_entry = ttk.Entry(input_frame, width=20)
        self.zagotivelnyk_entry.grid(row=5, column=6, sticky=(tk.W, tk.E), pady=2, padx=5)

        ttk.Label(input_frame, text="Номер договору:").grid(row=6, column=5, sticky=tk.W, pady=2)
        self.nomer_dogovoru_entry = ttk.Entry(input_frame, width=20)
        self.nomer_dogovoru_entry.grid(row=6, column=6, sticky=(tk.W, tk.E), pady=2, padx=5)
        self.previous_contractor = ""

        def contractor_changed(contractor):
            if contractor != self.previous_contractor:
                self.nomer_dogovoru_entry.delete(0, tk.END)
                self.data_dogovoru_entry.delete(0, tk.END)
                self.previous_contractor = contractor

        self.bind_autocomplete(
            self.zagotivelnyk_entry,
            lambda: self.contractor_names,
            on_change=contractor_changed
        )

        ttk.Label(input_frame, text="Дата договору:").grid(row=7, column=5, sticky=tk.W, pady=2)
        self.data_dogovoru_entry = ttk.Entry(input_frame, width=20)
        self.data_dogovoru_entry.grid(row=7, column=6, sticky=(tk.W, tk.E), pady=2, padx=5)

        def contract_number_changed(contract_number):
            key = (
                self.zagotivelnyk_entry.get().strip().casefold(),
                contract_number.strip().casefold()
            )
            contract_date = self.contract_dates_by_contractor_and_number.get(
                key, ""
            )
            self.data_dogovoru_entry.delete(0, tk.END)
            if contract_date:
                self.data_dogovoru_entry.insert(0, contract_date)

        self.bind_autocomplete(
            self.nomer_dogovoru_entry,
            lambda: self.contract_numbers_by_contractor.get(
                self.zagotivelnyk_entry.get().strip().casefold(), []
            ),
            on_change=contract_number_changed
        )

        ttk.Label(input_frame, text="АКТ передачі:").grid(row=8, column=5, sticky=tk.W, pady=2)
        self.attached_pdf_entry = ttk.Entry(input_frame, width=20)
        self.attached_pdf_entry.grid(row=8, column=6, sticky=(tk.W, tk.E), pady=2, padx=5)
        tk.Button(input_frame, text="Скан. док.", command=self.attach_pdf, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').grid(row=8, column=7, pady=2)

        # === Секція шаблону ===
        template_frame = ttk.LabelFrame(main_frame, text="Шаблон документа", padding="10")
        template_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        ttk.Label(template_frame, text="Шлях до шаблону:").grid(row=0, column=0, sticky=tk.W)
        self.template_path_var = tk.StringVar()
        ttk.Entry(template_frame, textvariable=self.template_path_var, width=40).grid(row=0, column=1, padx=5)
        tk.Button(template_frame, text="Огляд", command=self.browse_template, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').grid(row=0, column=2)

        # === Кнопки керування ===
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=2, column=0, columnspan=2, pady=10)

        tk.Button(button_frame, text="Додати ділянку", command=self.add_record, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Зберегти зміни", command=self.edit_record, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Очистити форму", command=self.clear_form, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Видалити вибране", command=self.delete_record, bg='red', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Заповнити акт передачі", command=self.create_document, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=5)

        # === Таблиця записів ===
        tree_frame = ttk.LabelFrame(main_frame, text="Список ділянок", padding="10")
        tree_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)

        # Панель пошуку
        search_frame = ttk.Frame(tree_frame)
        search_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 8))
        ttk.Label(search_frame, text="Пошук:").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=40)
        self.search_entry.pack(side=tk.LEFT, padx=5)
        self.search_entry.bind("<KeyRelease>", self.on_search_change)
        tk.Button(search_frame, text="Скинути", command=self.reset_search, bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT)

        # Створення Treeview
        self.tree = ttk.Treeview(tree_frame, columns=('ID', 'Лісництво', 'Квартал', 'Виділ', 'Площа', 'Господарство', 'Склад', 'Повнота', 'Вік', 'Лісорубний', 'Дата', 'Вид корист','Спосіб рубки', 'Рік рубки', 'Розряд висот', 'Кількість дерев', 'Обєм хл','Діл хв', 'Др хв', 'Хмиз хв', 'Діл тв', 'Др тв', 'Хмиз тв', 'Діл мл', 'Др мл', 'Хмиз мл', 'Всього діл', 'Всього др','Всього хмиз', 'Разом ліквід'), show='headings',
                                 height=8)

        # Налаштування колонок
        self.tree.heading('ID', text='ID')
        self.tree.heading('Лісництво', text='Лісництво')
        self.tree.heading('Квартал', text='Квартал')
        self.tree.heading('Виділ', text='Виділ')
        self.tree.heading('Площа', text='Площа')
        self.tree.heading('Господарство', text= 'Господарство')
        self.tree.heading('Склад', text= 'Склад')
        self.tree.heading('Повнота', text= 'Повнота')
        self.tree.heading('Вік', text= 'Вік')
        self.tree.heading('Лісорубний', text= 'Лісорубний')
        self.tree.heading('Дата', text='Дата')
        self.tree.heading('Вид корист', text='Вид корист')
        self.tree.heading('Спосіб рубки', text='Спосіб рубки')
        self.tree.heading('Рік рубки', text='Рік рубки')
        self.tree.heading('Розряд висот', text='Розряд висот')
        self.tree.heading('Кількість дерев', text='Кількість дерев')
        self.tree.heading('Обєм хл', text='Обєм хл')
        self.tree.heading('Діл хв', text='Діл хв')
        self.tree.heading('Др хв', text='Др хв')
        self.tree.heading('Хмиз хв', text='Хмиз хв')
        self.tree.heading('Діл тв', text='Діл тв')
        self.tree.heading('Др тв', text='Др тв')
        self.tree.heading('Хмиз тв', text='Хмиз тв')
        self.tree.heading('Діл мл', text='Діл мл')
        self.tree.heading('Др мл', text='Др мл')
        self.tree.heading('Хмиз мл', text='Хмиз мл')
        self.tree.heading('Всього діл', text='Всього діл')
        self.tree.heading('Всього др', text='Всього др')
        self.tree.heading('Всього хмиз', text='Всього хмиз')
        self.tree.heading('Разом ліквід', text='Разом ліквід')

        self.tree.column('ID', width=10)
        self.tree.column('Лісництво', width=40)
        self.tree.column('Квартал', width=10)
        self.tree.column('Виділ', width=10)
        self.tree.column('Площа', width=10)
        self.tree.column('Господарство', width= 10)
        self.tree.column('Склад', width=10)
        self.tree.column('Повнота', width=10)
        self.tree.column('Вік', width=10)
        self.tree.column('Лісорубний', width=20)
        self.tree.column('Дата', width=10)
        self.tree.column('Вид корист', width=10)
        self.tree.column('Спосіб рубки', width=20)
        self.tree.column('Рік рубки', width=10)
        self.tree.column('Розряд висот', width=10)
        self.tree.column('Кількість дерев', width=10)
        self.tree.column('Обєм хл', width=10)
        self.tree.column('Діл хв', width=10)
        self.tree.column('Др хв', width=10)
        self.tree.column('Хмиз хв', width=10)
        self.tree.column('Діл тв', width=10)
        self.tree.column('Др тв', width=10)
        self.tree.column('Хмиз тв', width=10)
        self.tree.column('Діл мл', width=10)
        self.tree.column('Др мл', width=10)
        self.tree.column('Хмиз мл', width=10)
        self.tree.column('Всього діл', width=10)
        self.tree.column('Всього др', width=10)
        self.tree.column('Всього хмиз', width=10)
        self.tree.column('Разом ліквід', width=10)

        # Додавання скролу
        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        self.tree.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar.grid(row=1, column=1, sticky=(tk.N, tk.S))
        h_scrollbar.grid(row=2, column=0, sticky=(tk.W, tk.E))

        # Налаштування тегів для виділення рядків з PDF
        self.tree.tag_configure('has_pdf', background='lightgreen')

        # Прив'язка події вибору запису
        self.tree.bind('<<TreeviewSelect>>', self.on_record_select)

        # Прив'язка gebeurtenися правої кнопки миші для контекстного меню
        self.tree.bind('<Button-3>', self.show_context_menu)

        # Налаштування розтягування
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(1, weight=1)
        self.setup_clipboard_shortcuts()

    def setup_clipboard_shortcuts(self):
        """Гарячі клавіші copy/paste/cut/select-all для полів введення."""
        self.root.bind_all("<Control-c>", self.copy_from_focused_widget, add="+")
        self.root.bind_all("<Control-C>", self.copy_from_focused_widget, add="+")
        self.root.bind_all("<Control-v>", self.paste_to_focused_widget)
        self.root.bind_all("<Control-V>", self.paste_to_focused_widget)
        self.root.bind_all("<Control-x>", self.cut_from_focused_widget, add="+")
        self.root.bind_all("<Control-X>", self.cut_from_focused_widget, add="+")
        self.root.bind_all("<Control-a>", self.select_all_in_focused_widget, add="+")
        self.root.bind_all("<Control-A>", self.select_all_in_focused_widget, add="+")
        self.root.bind_all("<Control-Insert>", self.copy_from_focused_widget, add="+")
        self.root.bind_all("<Shift-Insert>", self.paste_to_focused_widget)

    def get_focused_text_widget(self):
        """Повертає активний віджет введення тексту або None."""
        widget = self.root.focus_get()
        if widget is None:
            return None

        widget_class = widget.winfo_class()
        if widget_class in {"Entry", "TEntry", "TCombobox", "Text"}:
            return widget
        return None

    def copy_from_focused_widget(self, event=None):
        widget = self.get_focused_text_widget()
        if widget is None:
            return

        try:
            if widget.winfo_class() == "Text":
                selected_text = widget.get("sel.first", "sel.last")
            else:
                selected_text = widget.selection_get()
        except tk.TclError:
            return "break"

        self.root.clipboard_clear()
        self.root.clipboard_append(selected_text)
        return "break"

    def paste_to_focused_widget(self, event=None):
        widget = self.get_focused_text_widget()
        if widget is None:
            return

        try:
            paste_text = self.root.clipboard_get()
        except tk.TclError:
            return "break"

        widget_class = widget.winfo_class()
        if widget_class in {"Entry", "TEntry", "TCombobox"}:
            try:
                if widget.cget("state") == "readonly":
                    return "break"
            except tk.TclError:
                pass

            try:
                widget.delete("sel.first", "sel.last")
            except tk.TclError:
                pass

            widget.insert(tk.INSERT, paste_text)
            return "break"

        if widget_class == "Text":
            widget.insert(tk.INSERT, paste_text)
            return "break"

    def cut_from_focused_widget(self, event=None):
        widget = self.get_focused_text_widget()
        if widget is None:
            return

        try:
            if widget.winfo_class() == "Text":
                selected_text = widget.get("sel.first", "sel.last")
            else:
                if widget.cget("state") == "readonly":
                    return "break"
                selected_text = widget.selection_get()
        except tk.TclError:
            return "break"

        self.root.clipboard_clear()
        self.root.clipboard_append(selected_text)
        widget.delete("sel.first", "sel.last")
        return "break"

    def select_all_in_focused_widget(self, event=None):
        widget = self.get_focused_text_widget()
        if widget is None:
            return

        widget_class = widget.winfo_class()
        if widget_class in {"Entry", "TEntry", "TCombobox"}:
            widget.selection_range(0, tk.END)
            widget.icursor(tk.END)
            return "break"

        if widget_class == "Text":
            widget.tag_add("sel", "1.0", tk.END)
            return "break"

    def browse_template(self):
        """Вибір файлу шаблону"""
        filename = filedialog.askopenfilename(
            title="Виберіть файл шаблону",
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")]
        )
        if filename:
            self.template_path_var.set(filename)

    def attach_pdf(self):
        """Прикріплення PDF файлу"""
        filename = filedialog.askopenfilename(
            title="Виберіть PDF файл",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        if filename:
            try:
                with open(filename, 'rb') as f:
                    self.attached_pdf_data = f.read()
                self.attached_pdf_entry.delete(0, tk.END)
                self.attached_pdf_entry.insert(0, os.path.basename(filename))
            except Exception as e:
                messagebox.showerror("Помилка", f"Не вдалося завантажити PDF: {e}")

    def calculate_total_dilova(self, event=None):
        """Автоматичне обчислення суми 'Всього ділової' з трьох полів"""
        try:
            # Отримання значень з трьох полів
            dilova_hv = self.dilova_hv_entry.get().strip()
            dilova_tv = self.dilova_tv_entry.get().strip()
            dilova_ml = self.dilova_ml_entry.get().strip()
            
            # Ініціалізація суми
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
            
            # Очищення поля суми
            self.razom_dilova_entry.delete(0, tk.END)
            
            # Встановлення розраховуємого значення (тільки якщо є хоча б одне значення)
            if total > 0 or (dilova_hv and dilova_hv != "-") or (dilova_tv and dilova_tv != "-") or (dilova_ml and dilova_ml != "-"):
                # Перевірка чи хоча б одне значення не є "-"
                total_int = int(total) if total == int(total) else total
                self.razom_dilova_entry.insert(0, str(total_int))
            
            # Оновлення "Разом ліквід" при зміні "Всього ділової"
            self.calculate_razom_likvid()
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося обчислити суму: {e}")

    def calculate_total_drova(self, event=None):
        """Автоматичне обчислення суми 'Всього дров'яної' з трьох полів"""
        try:
            # Отримання значень з трьох полів
            drova_hv = self.drova_hv_entry.get().strip()
            drova_tv = self.drova_tv_entry.get().strip()
            drova_ml = self.drova_ml_entry.get().strip()
            
            # Ініціалізація суми
            total = 0
            
            # Додавання значень до суми, ігнорування пустих полів та "-"
            if drova_hv and drova_hv != "-":
                try:
                    total += float(drova_hv)
                except ValueError:
                    pass
            
            if drova_tv and drova_tv != "-":
                try:
                    total += float(drova_tv)
                except ValueError:
                    pass
            
            if drova_ml and drova_ml != "-":
                try:
                    total += float(drova_ml)
                except ValueError:
                    pass
            
            # Очищення поля суми
            self.razom_drova_entry.delete(0, tk.END)
            
            # Встановлення розраховуємого значення (тільки якщо є хоча б одне значення)
            if total > 0 or (drova_hv and drova_hv != "-") or (drova_tv and drova_tv != "-") or (drova_ml and drova_ml != "-"):
                total_int = int(total) if total == int(total) else total
                self.razom_drova_entry.insert(0, str(total_int))
            
            # Оновлення "Разом ліквід" при зміні "Всього дров'яної"
            self.calculate_razom_likvid()
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося обчислити суму: {e}")

    def calculate_total_hmyz(self, event=None):
        """Автоматичне обчислення суми 'Всього хмизу' з трьох полів"""
        try:
            # Отримання значень з трьох полів
            hmyz_hv = self.hmyz_hv_entry.get().strip()
            hmyz_tv = self.hmyz_tv_entry.get().strip()
            hmyz_ml = self.hmyz_ml_entry.get().strip()
            
            # Ініціалізація суми
            total = 0
            
            # Додавання значень до суми, ігнорування пустих полів та "-"
            if hmyz_hv and hmyz_hv != "-":
                try:
                    total += float(hmyz_hv)
                except ValueError:
                    pass
            
            if hmyz_tv and hmyz_tv != "-":
                try:
                    total += float(hmyz_tv)
                except ValueError:
                    pass
            
            if hmyz_ml and hmyz_ml != "-":
                try:
                    total += float(hmyz_ml)
                except ValueError:
                    pass
            
            # Очищення поля суми
            self.razom_hmyz_entry.delete(0, tk.END)
            
            # Встановлення розраховуємого значення (тільки якщо є хоча б одне значення)
            if total > 0 or (hmyz_hv and hmyz_hv != "-") or (hmyz_tv and hmyz_tv != "-") or (hmyz_ml and hmyz_ml != "-"):
                total_int = int(total) if total == int(total) else total
                self.razom_hmyz_entry.insert(0, str(total_int))
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося обчислити суму: {e}")

    def calculate_razom_likvid(self, event=None):
        """Автоматичне обчислення суми 'Разом ліквід' з 'Всього ділової' та 'Всього дров'яної'"""
        try:
            # Отримання значень з двох полів
            razom_dilova = self.razom_dilova_entry.get().strip()
            razom_drova = self.razom_drova_entry.get().strip()
            
            # Ініціалізація суми
            total = 0
            
            # Додавання значень до суми, ігнорування пустих полів та "-"
            if razom_dilova and razom_dilova != "-":
                try:
                    total += float(razom_dilova)
                except ValueError:
                    pass
            
            if razom_drova and razom_drova != "-":
                try:
                    total += float(razom_drova)
                except ValueError:
                    pass
            
            # Очищення поля суми
            self.razom_likvid_entry.delete(0, tk.END)
            
            # Встановлення розраховуємого значення (тільки якщо є хоча б одне значення)
            if total > 0 or (razom_dilova and razom_dilova != "-") or (razom_drova and razom_drova != "-"):
                total_int = int(total) if total == int(total) else total
                self.razom_likvid_entry.insert(0, str(total_int))
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося обчислити суму: {e}")


    def show_context_menu(self, event):
        """Показування контекстного меню при натисканні правої кнопки миші"""
        # Виділення рядка під курсором
        item = self.tree.identify('item', event.x, event.y)
        if item:
            self.tree.selection_set(item)
            
            # Отримання ID запису
            item_values = self.tree.item(item)['values']
            record_id = item_values[0]
            
            # Перевірка чи є прикріплений PDF
            try:
                self.cursor.execute('SELECT attached_pdf FROM records WHERE id = ?', (record_id,))
                result = self.cursor.fetchone()
                has_pdf = result and result[0] is not None
                
                # Створення контекстного меню
                context_menu = tk.Menu(self.root, tearoff=0, bg="lightgreen")
                
                if has_pdf:
                    context_menu.add_command(label="Переглянути акт", command=lambda: self.open_pdf_from_context(record_id))
                    context_menu.add_separator()
                else:
                    context_menu.add_command(label="Переглянути акт", state=tk.DISABLED)
                    context_menu.add_separator()
                
                # Створення підменю Сортиментна
                sortyment_menu = tk.Menu(context_menu, tearoff=0, bg="lightgreen")
                sortyment_menu.add_command(label="Переглянути план сортиментів", command=lambda: self.open_sortyment_window(record_id))
                context_menu.add_cascade(label="Сортиментна", menu=sortyment_menu)
                context_menu.add_separator()
                
                #context_menu.add_command(label="Відмінити", command=context_menu.quit)
                
                # Показування меню
                context_menu.post(event.x_root, event.y_root)
            except sqlite3.Error as e:
                messagebox.showerror("Помилка", f"Помилка при доступі до бази даних: {e}")

    def open_pdf_from_context(self, record_id):
        """Відкриття PDF файлу з бази даних"""
        try:
            self.cursor.execute('SELECT attached_pdf FROM records WHERE id = ?', (record_id,))
            result = self.cursor.fetchone()
            
            if result and result[0] is not None:
                pdf_data = result[0]
                
                # Створення тимчасового файлу для відкриття PDF
                with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
                    tmp_file.write(pdf_data)
                    tmp_path = tmp_file.name
                
                # Відкриття PDF у программі за замовчуванням
                if sys.platform == 'win32':
                    os.startfile(tmp_path)
                elif sys.platform == 'darwin':
                    subprocess.Popen(['open', tmp_path])
                else:
                    subprocess.Popen(['xdg-open', tmp_path])
            else:
                messagebox.showwarning("Попередження", "До цього запису не прикріплено PDF файл")
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося відкрити PDF: {e}")

    def add_record(self):
        """Додавання нового запису до бази даних"""
        # Отримання даних з форми
        lisnyctvo = self.lisnyctvo_entry.get().strip()
        kvartal = self.kvartal_entry.get().strip()
        vydil = self.vydil_entry.get().strip()
        ploshcha = self.ploshcha_entry.get().strip()
        gospodarstvo = self.gospodarstvo_entry.get().strip()
        sklad = self.sklad_entry.get().strip()
        povnota=self.povnota_entry.get().strip()
        vik=self.vik_entry.get().strip()
        lisorubny=self.lisorubny_entry.get().strip()
        data_lisorub=self.data_lisorub_entry.get().strip()
        vyd_korystuv=self.vyd_korystuv_entry.get().strip()
        sposib_rubki =self.sposib_rubki_entry.get().strip()
        rik_rubki=self.rik_rubki_entry.get().strip()
        rozrad_vysot=self.rozrad_vysot_entry.get().strip()
        kilkist_derev=self.kilkist_derev_entry.get().strip()
        objem_hlysta=self.objem_hlysta_entry.get().strip()
        dilova_hv=self.dilova_hv_entry.get().strip()
        drova_hv=self.drova_hv_entry.get().strip()
        hmyz_hv=self.hmyz_hv_entry.get().strip()
        dilova_tv=self.dilova_tv_entry.get().strip()
        drova_tv=self.drova_tv_entry.get().strip()
        hmyz_tv=self.hmyz_tv_entry.get().strip()
        dilova_ml=self.dilova_ml_entry.get().strip()
        drova_ml=self.drova_ml_entry.get().strip()
        hmyz_ml=self.hmyz_ml_entry.get().strip()
        razom_dilova=self.razom_dilova_entry.get().strip()
        razom_drova=self.razom_drova_entry.get().strip()
        razom_hmyz=self.razom_hmyz_entry.get().strip()
        razom_likvid=self.razom_likvid_entry.get().strip()
        zagotivelnyk = self.zagotivelnyk_entry.get().strip()
        nomer_dogovoru = self.nomer_dogovoru_entry.get().strip()
        data_dogovoru = self.data_dogovoru_entry.get().strip()
        template_path = self.template_path_var.get().strip()
        attached_pdf = self.attached_pdf_data

        # Перевірка обов'язкових полів
        if not lisnyctvo:
            messagebox.showwarning("Попередження", "Будь ласка, введіть назву лісництва")
            return

        # Додавання до бази даних
        try:
            #created_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.cursor.execute('''
                                INSERT INTO records (lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo,vik, sklad,povnota, lisorubny, data_lisorub,vyd_korystuv,sposib_rubki, rik_rubki,rozrad_vysot,kilkist_derev,objem_hlysta,dilova_hv,drova_hv, hmyz_hv,dilova_tv,drova_tv,hmyz_tv, dilova_ml, drova_ml, hmyz_ml,razom_dilova, razom_drova, razom_hmyz, razom_likvid, template_path, zagotivelnyk, nomer_dogovoru, data_dogovoru, attached_pdf)
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                ''', (lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo,vik, sklad,povnota, lisorubny, data_lisorub, vyd_korystuv, sposib_rubki, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv, dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid, template_path, zagotivelnyk, nomer_dogovoru, data_dogovoru, attached_pdf))
            self.conn.commit()

            messagebox.showinfo("Успіх", "Запис успішно додано до бази даних")
            self.clear_form()
            self.load_data()
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося додати запис: {e}")

    def load_data(self, search_text=""):
        """Завантаження даних з бази даних у таблицю"""
        # Очищення таблиці
        for item in self.tree.get_children():
            self.tree.delete(item)

        # Завантаження даних
        try:
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid, attached_pdf
                    FROM records
                    '''
            params = ()
            search_text = (search_text or "").strip()

            if search_text:
                like_pattern = f"%{search_text}%"
                query += '''
                        WHERE lisnyctvo LIKE ?
                           OR kvartal LIKE ?
                           OR vydil LIKE ?
                           OR CAST(ploshcha AS TEXT) LIKE ?
                           OR gospodarstvo LIKE ?
                           OR lisorubny LIKE ?
                           OR data_lisorub LIKE ?
                           OR vyd_korystuv LIKE ?
                           OR sposib_rubki LIKE ?
                           OR rik_rubki LIKE ?
                        '''
                params = tuple(like_pattern for _ in range(10))

            query += ' ORDER BY id DESC'
            self.cursor.execute(query, params)
            rows = self.cursor.fetchall()

            for row in rows:
                if row[-1] is not None:
                    self.tree.insert('', tk.END, values=row[:-1], tags=('has_pdf',))
                else:
                    self.tree.insert('', tk.END, values=row[:-1])
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося завантажити дані: {e}")

    def on_search_change(self, event=None):
        """Фільтрація таблиці при введенні пошукового запиту."""
        self.load_data(self.search_var.get())

    def reset_search(self):
        """Очищення пошуку і завантаження всіх записів."""
        self.search_var.set("")
        self.load_data()

    def clear_form(self):
        """Очищення форми введення"""
        self.lisnyctvo_entry.set("")
        self.kvartal_entry.delete(0, tk.END)
        self.vydil_entry.delete(0, tk.END)
        self.ploshcha_entry.delete(0, tk.END)
        self.gospodarstvo_entry.delete(0, tk.END)
        self.vyd_korystuv_entry.delete(0,tk.END)
        self.sposib_rubki_entry.delete(0, tk.END)
        self.sklad_entry.delete(0,tk.END)
        self.povnota_entry.delete(0, tk.END)
        self.vik_entry.delete(0, tk.END)
        self.lisorubny_entry.delete(0, tk.END)
        self.data_lisorub_entry.delete(0, tk.END)
        self.rik_rubki_entry.delete(0, tk.END)
        self.rozrad_vysot_entry.delete(0, tk.END)
        self.kilkist_derev_entry.delete(0, tk.END)
        self.objem_hlysta_entry.delete(0, tk.END)
        self.dilova_hv_entry.delete(0, tk.END)
        self.drova_hv_entry.delete(0, tk.END)
        self.hmyz_hv_entry.delete(0, tk.END)
        self.dilova_tv_entry.delete(0,tk.END)
        self.drova_tv_entry.delete(0, tk.END)
        self.hmyz_tv_entry.delete(0,tk.END)
        self.dilova_ml_entry.delete(0, tk.END)
        self.drova_ml_entry.delete(0, tk.END)
        self.hmyz_ml_entry.delete(0, tk.END)
        self.razom_dilova_entry.delete(0, tk.END)
        self.razom_drova_entry.delete(0, tk.END)
        self.razom_hmyz_entry.delete(0, tk.END)
        self.razom_likvid_entry.delete(0, tk.END)
        self.zagotivelnyk_entry.delete(0, tk.END)
        self.nomer_dogovoru_entry.delete(0, tk.END)
        self.data_dogovoru_entry.delete(0, tk.END)
       # self.notes_text.delete('1.0', tk.END)
        self.template_path_var.set("")
        self.attached_pdf_entry.delete(0, tk.END)
        self.attached_pdf_data = None

    def on_record_select(self, event):
        """Обробка вибору запису в таблиці"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            record_id = item['values'][0]

            # Завантаження повних даних запису
            try:
                self.cursor.execute('SELECT * FROM records WHERE id = ?', (record_id,))
                record = self.cursor.fetchone()

                if record:
                    # Заповнення форми даними запису
                    self.clear_form()
                    self.lisnyctvo_entry.set(record[1] or "")
                    self.kvartal_entry.insert(0, record[2] or "")
                    self.vydil_entry.insert(0, record[3] or "")
                    self.ploshcha_entry.insert(0, record[4] or "")
                    self.gospodarstvo_entry.insert(0, record[5] or "")
                    self.sklad_entry.insert(0, record[6] or "")
                    self.vik_entry.insert(0, record[7] or "")
                    self.povnota_entry.insert(0, record[8] or "")
                    self.lisorubny_entry.insert(0, record[9] or "")
                    self.data_lisorub_entry.insert(0, record[10] or "")
                    self.vyd_korystuv_entry.insert(0, record[11] or "")
                    self.sposib_rubki_entry.insert(0, record[12] or "")
                    self.rik_rubki_entry.insert(0, record[13] or "")
                    self.rozrad_vysot_entry.insert(0, record[14] or "")
                    self.kilkist_derev_entry.insert(0, record[15] or "")
                    self.objem_hlysta_entry.insert(0, record[16] or "")
                    self.dilova_hv_entry.insert(0, record[17] or "")
                    self.drova_hv_entry.insert(0, record[18] or "")
                    self.hmyz_hv_entry.insert(0, record[19] or "")
                    self.dilova_tv_entry.insert(0, record[20] or "")
                    self.drova_tv_entry.insert(0, record[21] or "")
                    self.hmyz_tv_entry.insert(0, record[22] or "")
                    self.dilova_ml_entry.insert(0, record[23] or "")
                    self.drova_ml_entry.insert(0, record[24] or "")
                    self.hmyz_ml_entry.insert(0, record[25] or "")
                    self.razom_dilova_entry.insert(0, record[26] or "")
                    self.razom_drova_entry.insert(0, record[27] or "")
                    self.razom_hmyz_entry.insert(0, record[28] or "")
                    self.razom_likvid_entry.insert(0, record[29] or  "")
                    self.template_path_var.set(record[34] or "")
                    self.zagotivelnyk_entry.insert(0, record[35] or "")
                    self.nomer_dogovoru_entry.insert(0, record[36] or "")
                    self.data_dogovoru_entry.insert(0, record[37] or "")
                    self.attached_pdf_data = record[38]
                    if self.attached_pdf_data:
                        self.attached_pdf_entry.insert(0, "АКТ підписаний")
                    else:
                        self.attached_pdf_entry.insert(0, "")
                    # Автоматичне обчислення сум при завантаженні запису
                    self.calculate_total_dilova()
                    self.calculate_total_drova()
                    self.calculate_total_hmyz()
                    self.calculate_razom_likvid()
            except sqlite3.Error as e:
                messagebox.showerror("Помилка", f"Не вдалося завантажити запис: {e}")

    def delete_record(self):
        """Видалення вибраного запису"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Попередження", "Будь ласка, виберіть запис для видалення")
            return

        # Підтвердження видалення
        if messagebox.askyesno("Підтвердження", "Ви впевнені, що хочете видалити цей запис?"):
            item = self.tree.item(selection[0])
            record_id = item['values'][0]

            try:
                self.cursor.execute('DELETE FROM records WHERE id = ?', (record_id,))
                self.conn.commit()

                messagebox.showinfo("Успіх", "Запис успішно видалено")
                self.load_data()
                self.clear_form()
            except sqlite3.Error as e:
                messagebox.showerror("Помилка", f"Не вдалося видалити запис: {e}")

    def edit_record(self):
        """Редагування вибраного запису в базі даних"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Попередження", "Будь ласка, виберіть запис для редагування")
            return

        item = self.tree.item(selection[0])
        record_id = item['values'][0]

        lisnyctvo = self.lisnyctvo_entry.get().strip()
        kvartal = self.kvartal_entry.get().strip()
        vydil = self.vydil_entry.get().strip()
        ploshcha = self.ploshcha_entry.get().strip()
        gospodarstvo = self.gospodarstvo_entry.get().strip()
        sklad = self.sklad_entry.get().strip()
        povnota = self.povnota_entry.get().strip()
        vik = self.vik_entry.get().strip()
        lisorubny = self.lisorubny_entry.get().strip()
        data_lisorub = self.data_lisorub_entry.get().strip()
        vyd_korystuv = self.vyd_korystuv_entry.get().strip()
        sposib_rubki = self.sposib_rubki_entry.get().strip()
        rik_rubki = self.rik_rubki_entry.get().strip()
        rozrad_vysot = self.rozrad_vysot_entry.get().strip()
        kilkist_derev = self.kilkist_derev_entry.get().strip()
        objem_hlysta = self.objem_hlysta_entry.get().strip()
        dilova_hv = self.dilova_hv_entry.get().strip()
        drova_hv = self.drova_hv_entry.get().strip()
        hmyz_hv = self.hmyz_hv_entry.get().strip()
        dilova_tv = self.dilova_tv_entry.get().strip()
        drova_tv = self.drova_tv_entry.get().strip()
        hmyz_tv = self.hmyz_tv_entry.get().strip()
        dilova_ml = self.dilova_ml_entry.get().strip()
        drova_ml = self.drova_ml_entry.get().strip()
        hmyz_ml = self.hmyz_ml_entry.get().strip()
        razom_dilova = self.razom_dilova_entry.get().strip()
        razom_drova = self.razom_drova_entry.get().strip()
        razom_hmyz = self.razom_hmyz_entry.get().strip()
        razom_likvid = self.razom_likvid_entry.get().strip()
        template_path = self.template_path_var.get().strip()
        zagotivelnyk = self.zagotivelnyk_entry.get().strip()
        nomer_dogovoru = self.nomer_dogovoru_entry.get().strip()
        data_dogovoru = self.data_dogovoru_entry.get().strip()
        attached_pdf = self.attached_pdf_data

        if not lisnyctvo:
            messagebox.showwarning("Попередження", "Будь ласка, введіть назву лісництва")
            return

        try:
            self.cursor.execute('''
                                UPDATE records
                                SET lisnyctvo = ?,
                                    kvartal = ?,
                                    vydil = ?,
                                    ploshcha = ?,
                                    gospodarstvo = ?,
                                    vik = ?,
                                    sklad = ?,
                                    povnota = ?,
                                    lisorubny = ?,
                                    data_lisorub = ?,
                                    vyd_korystuv = ?,
                                    sposib_rubki = ?,
                                    rik_rubki = ?,
                                    rozrad_vysot = ?,
                                    kilkist_derev = ?,
                                    objem_hlysta = ?,
                                    dilova_hv = ?,
                                    drova_hv = ?,
                                    hmyz_hv = ?,
                                    dilova_tv = ?,
                                    drova_tv = ?,
                                    hmyz_tv = ?,
                                    dilova_ml = ?,
                                    drova_ml = ?,
                                    hmyz_ml = ?,
                                    razom_dilova = ?,
                                    razom_drova = ?,
                                    razom_hmyz = ?,
                                    razom_likvid = ?,
                                    template_path = ?,
                                    zagotivelnyk = ?,
                                    nomer_dogovoru = ?,
                                    data_dogovoru = ?,
                                    attached_pdf = ?
                                WHERE id = ?
                                ''', (lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vik, sklad, povnota, lisorubny,
                                      data_lisorub, vyd_korystuv, sposib_rubki, rik_rubki, rozrad_vysot, kilkist_derev,
                                      objem_hlysta, dilova_hv, drova_hv, hmyz_hv, dilova_tv, drova_tv, hmyz_tv,
                                      dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz,
                                      razom_likvid, template_path, zagotivelnyk, nomer_dogovoru, data_dogovoru, attached_pdf, record_id))
            self.conn.commit()

            messagebox.showinfo("Успіх", "Запис успішно оновлено")
            self.load_data(self.search_var.get())
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося оновити запис: {e}")

    def create_document(self):
        """Створення документа Word на основі шаблону"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Попередження", "Будь ласка, виберіть ділянку зі списку для заповнення акту передачі")
            return

        item = self.tree.item(selection[0])
        record_id = item['values'][0]

        # Отримання повних даних запису
        try:
            self.cursor.execute('SELECT * FROM records WHERE id = ?', (record_id,))
            record = self.cursor.fetchone()

            if not record:
                messagebox.showerror("Помилка", "Запис не знайдено")
                return

            # Визначення робочого шляху до шаблону
            template_path = (record[34] or "").strip()
            if not template_path:
                template_path = self.template_path_var.get().strip()

            if not template_path or not os.path.exists(template_path):
                local_template = os.path.join(os.getcwd(), "template.docx")
                if os.path.exists(local_template):
                    template_path = local_template

            # Якщо шаблон не знайдено, запропонувати обрати файл вручну
            if not template_path or not os.path.exists(template_path):
                selected_template = filedialog.askopenfilename(
                    title="Виберіть файл шаблону",
                    filetypes=[("Word documents", "*.docx"), ("All files", "*.*")]
                )
                if not selected_template:
                    messagebox.showwarning("Попередження", "Шаблон документа не вказано або файл не існує")
                    return
                template_path = selected_template
                self.template_path_var.set(template_path)
                self.cursor.execute('UPDATE records SET template_path = ? WHERE id = ?', (template_path, record_id))
                self.conn.commit()

            # Вибір місця збереження документа
            output_path = filedialog.asksaveasfilename(
                title="Зберегти документ як",
                defaultextension=".docx",
                filetypes=[("Word documents", "*.docx")]
            )

            if output_path:
                # Завантаження шаблону
                doc = Document(template_path)

                # Заміна полів у документі
                # Поля в шаблоні мають бути у форматі {{назва_поля}}
                placeholders = {
                    '{{lisnyctvo}}': str(record[1]) if record[1] is not None else '',
                    '{{kvartal}}': str(record[2]) if record[2] is not None else '',
                    '{{vydil}}': str(record[3]) if record[3] is not None else '',
                    '{{ploshcha}}': str(record[4]) if record[4] is not None else '',
                    '{{gospodarstvo}}': str(record[5]) if record[5] is not None else '',
                    '{{sklad}}': str(record[6]) if record[6] is not None else '',
                    '{{vik}}': str(record[7]) if record[7] is not None else '',
                    '{{povnota}}': str(record[8]) if record[8] is not None else '',
                    '{{lisorubny}}': str(record[9]) if record[9] is not None else '',
                    '{{data_lisorub}}': str(record[10]) if record[10] is not None else '',
                    '{{vyd_korystuv}}': str(record[11]) if record[11] is not None else '',
                    '{{sposib_rubki}}': str(record[12]) if record[12] is not None else '',
                    '{{rik_rubki}}': str(record[13]) if record[13] is not None else '',
                    '{{rozrad_vysot}}': str(record[14]) if record[14] is not None else '',
                    '{{kilkist_derev}}': str(record[15]) if record[15] is not None else '',
                    '{{objem_hlysta}}': str(record[16]) if record[16] is not None else '',
                    '{{dilova_hv}}': str(record[17]) if record[17] is not None else '',
                    '{{drova_hv}}': str(record[18]) if record[18] is not None else '',
                    '{{hmyz_hv}}': str(record[19]) if record[19] is not None else '',
                    '{{dilova_tv}}': str(record[20]) if record[20] is not None else '',
                    '{{drova_tv}}': str(record[21]) if record[21] is not None else '',
                    '{{hmyz_tv}}': str(record[22]) if record[22] is not None else '',
                    '{{dilova_ml}}': str(record[23]) if record[23] is not None else '',
                    '{{drova_ml}}': str(record[24]) if record[24] is not None else '',
                    '{{hmyz_ml}}': str(record[25]) if record[25] is not None else '',
                    '{{razom_dilova}}': str(record[26]) if record[26] is not None else '',
                    '{{razom_drova}}': str(record[27]) if record[27] is not None else '',
                    '{{razom_hmyz}}': str(record[28]) if record[28] is not None else '',
                    '{{razom_likvid}}': str(record[29]) if record[29] is not None else '',

                }

                # Заміна в параграфах
                for paragraph in doc.paragraphs:
                    for placeholder, value in placeholders.items():
                        if placeholder in paragraph.text:
                            paragraph.text = paragraph.text.replace(placeholder, value)

                # Заміна в таблицях
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for paragraph in cell.paragraphs:
                                for placeholder, value in placeholders.items():
                                    if placeholder in paragraph.text:
                                        paragraph.text = paragraph.text.replace(placeholder, value)

                # Збереження документа
                doc.save(output_path)
                messagebox.showinfo("Успіх", f"Документ успішно створено:\n{output_path}")
                self.open_document(output_path)

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося створити документ: {e}")

    def open_document(self, file_path):
        """Відкриває документ у програмі за замовчуванням."""
        if not file_path or not os.path.exists(file_path):
            return

        try:
            os.startfile(file_path)
        except Exception as e:
            messagebox.showwarning("Попередження", f"Документ збережено, але не вдалося відкрити файл:\n{e}")

    def export_to_excel(self):
        """Експорт даних з таблиці в Excel файл"""
        # Отримати дані з таблиці (враховуючи фільтр пошуку)
        search_text = self.search_var.get().strip()
        
        if not search_text:
            # Якщо немає пошуку, експортуємо всі дані
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid
                    FROM records
                    ORDER BY lisnyctvo DESC
                    '''
            params = ()
        else:
            # Експортуємо відфільтровані дані
            like_pattern = f"%{search_text}%"
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid
                    FROM records
                    WHERE lisnyctvo LIKE ?
                       OR kvartal LIKE ?
                       OR vydil LIKE ?
                       OR CAST(ploshcha AS TEXT) LIKE ?
                       OR gospodarstvo LIKE ?
                       OR lisorubny LIKE ?
                       OR data_lisorub LIKE ?
                       OR vyd_korystuv LIKE ?
                       OR sposib_rubki LIKE ?
                       OR rik_rubki LIKE ?
                    ORDER BY lisnyctvo DESC
                    '''
            params = tuple(like_pattern for _ in range(10))

        try:
            self.cursor.execute(query, params)
            rows = self.cursor.fetchall()

            if not rows:
                messagebox.showwarning("Попередження", "Нема даних для експорту!")
                return

            # Вибір місця збереження файлу
            output_path = filedialog.asksaveasfilename(
                title="Експорт в Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )

            if not output_path:
                return

            # Створення Excel Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "Лісосіки"

            # Налаштування заголовків
            headers = [
                "ID", "Лісництво", "Квартал", "Виділ", "Площа", "Господарство", 
                "Вид користування", "Спосіб рубки", "Вік", "Склад", "Повнота",
                "Лісорубний квиток", "Дата л/к", "Рік рубки", "Розряд висот", 
                "Кількість дерев", "Обсяг хлиста", "Ділова хв", "Дров'яна хв", 
                "Хмиз хв", "Ділова тв", "Дров'яна тв", "Хмиз тв", "Ділова мл", 
                "Дров'яна мл", "Хмиз мл", "Всього ділова", "Всього дров'яна", 
                "Всього хмиз", "Разом ліквід"
            ]

            # Додавання заголовків
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.value = header
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="008000", end_color="008000", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # Додавання даних
            for row_num, row_data in enumerate(rows, 2):
                for col_num, value in enumerate(row_data, 1):
                    cell = ws.cell(row=row_num, column=col_num)
                    cell.value = value
                    cell.alignment = Alignment(horizontal="left", vertical="center")

            # Налаштування ширини колонок
            ws.column_dimensions['A'].width = 8   # ID
            for col_num in range(2, len(headers) + 1):
                ws.column_dimensions[ws.cell(row=1, column=col_num).column_letter].width = 14

            # Збереження файлу
            wb.save(output_path)
            
            messagebox.showinfo(
                "Успіх", 
                f"Дані успішно експортовано в Excel!\n\n"
                f"Файл: {output_path}\n"
                f"Рядків експортовано: {len(rows)}"
            )

            # Запропонувати відкрити файл
            if messagebox.askyesno("Відкрити файл", "Відкрити Excel файл?"):
                os.startfile(output_path)

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося експортувати дані:\n{e}")

    def open_update_list_window(self):
        """Відкриває нове вікно з списком ділянок"""
        list_window = tk.Toplevel(self.root)
        list_window.title("Список ділянок")
        list_window.geometry("1400x600")
        list_window.config(bg="lightgreen")

        # Панель пошуку
        search_frame = ttk.Frame(list_window)
        search_frame.pack(fill=tk.X, padx=10, pady=5)
        ttk.Label(search_frame, text="Пошук:").pack(side=tk.LEFT)
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var, width=40)
        search_entry.pack(side=tk.LEFT, padx=5)
        tk.Button(search_frame, text="Скинути", command=lambda: self.reset_list_search(search_var, tree), bg='green', fg='white').pack(side=tk.LEFT)

        # Таблиця
        tree_frame = ttk.Frame(list_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tree = ttk.Treeview(tree_frame, columns=('ID', 'Лісництво', 'Квартал', 'Виділ', 'Площа', 'Господарство', 'Склад', 'Повнота', 'Вік', 'Лісорубний', 'Дата', 'Вид корист','Спосіб рубки', 'Рік рубки', 'Розряд висот', 'Кількість дерев', 'Обєм хл','Діл хв', 'Др хв', 'Хмиз хв', 'Діл тв', 'Др тв', 'Хмиз тв', 'Діл мл', 'Др мл', 'Хмиз мл', 'Всього діл', 'Всього др','Всього хмиз', 'Разом ліквід'), show='headings', height=15)

        # Налаштування тегів для виділення рядків з PDF
        tree.tag_configure('has_pdf', background='lightgreen')

        # Налаштування колонок (скопіювати з основної)
        tree.heading('ID', text='ID')
        tree.heading('Лісництво', text='Лісництво')
        tree.heading('Квартал', text='Квартал')
        tree.heading('Виділ', text='Виділ')
        tree.heading('Площа', text='Площа')
        tree.heading('Господарство', text= 'Господарство')
        tree.heading('Склад', text= 'Склад')
        tree.heading('Повнота', text= 'Повнота')
        tree.heading('Вік', text= 'Вік')
        tree.heading('Лісорубний', text= 'Лісорубний')
        tree.heading('Дата', text='Дата')
        tree.heading('Вид корист', text='Вид корист')
        tree.heading('Спосіб рубки', text='Спосіб рубки')
        tree.heading('Рік рубки', text='Рік рубки')
        tree.heading('Розряд висот', text='Розряд висот')
        tree.heading('Кількість дерев', text='Кількість дерев')
        tree.heading('Обєм хл', text='Обєм хл')
        tree.heading('Діл хв', text='Діл хв')
        tree.heading('Др хв', text='Др хв')
        tree.heading('Хмиз хв', text='Хмиз хв')
        tree.heading('Діл тв', text='Діл тв')
        tree.heading('Др тв', text='Др тв')
        tree.heading('Хмиз тв', text='Хмиз тв')
        tree.heading('Діл мл', text='Діл мл')
        tree.heading('Др мл', text='Др мл')
        tree.heading('Хмиз мл', text='Хмиз мл')
        tree.heading('Всього діл', text='Всього діл')
        tree.heading('Всього др', text='Всього др')
        tree.heading('Всього хмиз', text='Всього хмиз')
        tree.heading('Разом ліквід', text='Разом ліквід')

        tree.column('ID', width=10)
        tree.column('Лісництво', width=40)
        tree.column('Квартал', width=10)
        tree.column('Виділ', width=10)
        tree.column('Площа', width=10)
        tree.column('Господарство', width= 10)
        tree.column('Склад', width=10)
        tree.column('Повнота', width=10)
        tree.column('Вік', width=10)
        tree.column('Лісорубний', width=20)
        tree.column('Дата', width=10)
        tree.column('Вид корист', width=10)
        tree.column('Спосіб рубки', width=20)
        tree.column('Рік рубки', width=10)
        tree.column('Розряд висот', width=10)
        tree.column('Кількість дерев', width=10)
        tree.column('Обєм хл', width=10)
        tree.column('Діл хв', width=10)
        tree.column('Др хв', width=10)
        tree.column('Хмиз хв', width=10)
        tree.column('Діл тв', width=10)
        tree.column('Др тв', width=10)
        tree.column('Хмиз тв', width=10)
        tree.column('Діл мл', width=10)
        tree.column('Др мл', width=10)
        tree.column('Хмиз мл', width=10)
        tree.column('Всього діл', width=10)
        tree.column('Всього др', width=10)
        tree.column('Всього хмиз', width=10)
        tree.column('Разом ліквід', width=10)

        # Скрол
        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        tree.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar.grid(row=1, column=1, sticky=(tk.N, tk.S))
        h_scrollbar.grid(row=2, column=0, sticky=(tk.W, tk.E))

        # Завантаження даних
        self.load_data_for_window(tree, search_var.get())

        # Прив'язка пошуку
        search_entry.bind("<KeyRelease>", lambda e: self.load_data_for_window(tree, search_var.get()))

    def load_data_for_window(self, tree, search_text=""):
        """Завантаження даних для вікна списку"""
        for item in tree.get_children():
            tree.delete(item)

        try:
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid, attached_pdf
                    FROM records
                    '''
            params = ()
            search_text = (search_text or "").strip()

            if search_text:
                like_pattern = f"%{search_text}%"
                query += '''
                        WHERE lisnyctvo LIKE ?
                           OR kvartal LIKE ?
                           OR vydil LIKE ?
                           OR CAST(ploshcha AS TEXT) LIKE ?
                           OR gospodarstvo LIKE ?
                           OR lisorubny LIKE ?
                           OR data_lisorub LIKE ?
                           OR vyd_korystuv LIKE ?
                           OR sposib_rubki LIKE ?
                           OR rik_rubki LIKE ?
                        '''
                params = tuple(like_pattern for _ in range(10))

            query += ' ORDER BY lisnyctvo DESC'
            self.cursor.execute(query, params)
            rows = self.cursor.fetchall()

            for row in rows:
                if row[-1] is not None:
                    tree.insert('', tk.END, values=row[:-1], tags=('has_pdf',))
                else:
                    tree.insert('', tk.END, values=row[:-1])
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося завантажити дані: {e}")

    def reset_list_search(self, search_var, tree):
        """Очищення пошуку в вікні списку"""
        search_var.set("")
        self.load_data_for_window(tree)

    def open_export_window(self):
        """Відкриває нове вікно для експорту в Excel"""
        export_window = tk.Toplevel(self.root)
        export_window.title("Експорт в Excel")
        export_window.geometry("400x200")
        export_window.config(bg="lightgreen")

        ttk.Label(export_window, text="Експорт даних з таблиці в Excel файл", font=("Arial", 12)).pack(pady=20)

        # Отримати дані з таблиці (враховуючи фільтр пошуку)
        search_text = self.search_var.get().strip()

        tk.Button(export_window, text="Експортувати", command=lambda: self.perform_export(search_text, export_window), bg='green', fg='white').pack(pady=10)

    def perform_export(self, search_text, window):
        """Виконує експорт"""
        if not search_text:
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid
                    FROM records
                    ORDER BY lisnyctvo DESC
                    '''
            params = ()
        else:
            like_pattern = f"%{search_text}%"
            query = '''
                    SELECT id, lisnyctvo, kvartal, vydil, ploshcha, gospodarstvo, vyd_korystuv, sposib_rubki, vik, sklad, povnota,
                           lisorubny, data_lisorub, rik_rubki, rozrad_vysot, kilkist_derev, objem_hlysta, dilova_hv, drova_hv, hmyz_hv,
                           dilova_tv, drova_tv, hmyz_tv, dilova_ml, drova_ml, hmyz_ml, razom_dilova, razom_drova, razom_hmyz, razom_likvid
                    FROM records
                    WHERE lisnyctvo LIKE ?
                       OR kvartal LIKE ?
                       OR vydil LIKE ?
                       OR CAST(ploshcha AS TEXT) LIKE ?
                       OR gospodarstvo LIKE ?
                       OR lisorubny LIKE ?
                       OR data_lisorub LIKE ?
                       OR vyd_korystuv LIKE ?
                       OR sposib_rubki LIKE ?
                       OR rik_rubki LIKE ?
                    ORDER BY lisnyctvo DESC
                    '''
            params = tuple(like_pattern for _ in range(10))

        try:
            self.cursor.execute(query, params)
            rows = self.cursor.fetchall()

            if not rows:
                messagebox.showwarning("Попередження", "Немає даних для експорту!")
                return

            output_path = filedialog.asksaveasfilename(
                title="Експорт в Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )

            if not output_path:
                return

            wb = Workbook()
            ws = wb.active
            ws.title = "Лісосіки"

            headers = [
                "ID", "Лісництво", "Квартал", "Виділ", "Площа", "Господарство", 
                "Вид користування", "Спосіб рубки", "Вік", "Склад", "Повнота",
                "Лісорубний квиток", "Дата л/к", "Рік рубки", "Розряд висот", 
                "Кількість дерев", "Обсяг хлиста", "Ділова хв", "Дров'яна хв", 
                "Хмиз хв", "Ділова тв", "Дров'яна тв", "Хмиз тв", "Ділова мл", 
                "Дров'яна мл", "Хмиз мл", "Всього ділова", "Всього дров'яна", 
                "Всього хмиз", "Разом ліквід"
            ]

            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.value = header
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="008000", end_color="008000", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for row_num, row_data in enumerate(rows, 2):
                for col_num, value in enumerate(row_data, 1):
                    cell = ws.cell(row=row_num, column=col_num)
                    cell.value = value
                    cell.alignment = Alignment(horizontal="left", vertical="center")

            ws.column_dimensions['A'].width = 8
            for col_num in range(2, len(headers) + 1):
                ws.column_dimensions[ws.cell(row=1, column=col_num).column_letter].width = 14

            wb.save(output_path)
            
            messagebox.showinfo(
                "Успіх", 
                f"Дані успішно експортовано в Excel!\n\n"
                f"Файл: {output_path}\n"
                f"Рядків експортовано: {len(rows)}"
            )

            if messagebox.askyesno("Відкрити файл", "Відкрити Excel файл?"):
                os.startfile(output_path)

            window.destroy()

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося експортувати дані:\n{e}")

    def _get_contracts_filter(self, filters=None):
        query = "WHERE zagotivelnyk IS NOT NULL AND nomer_dogovoru IS NOT NULL"
        params = []
        for _, column in self.CONTRACT_FILTER_FIELDS:
            value = (filters or {}).get(column, "").strip()
            if value:
                query += f" AND CAST({column} AS TEXT) LIKE ?"
                params.append(f"%{value}%")
        return query, params

    def _get_contracts_rows(self, filters=None):
        filter_sql, params = self._get_contracts_filter(filters)
        query = f'''
            SELECT id, lisnyctvo, zagotivelnyk, nomer_dogovoru, data_dogovoru,
                   sposib_rubki, kvartal, vydil, ploshcha, razom_likvid
            FROM records
            {filter_sql}
        '''
        query += " ORDER BY lisnyctvo DESC"
        self.cursor.execute(query, params)
        return self.cursor.fetchall()

    def download_signed_contract_acts(self, filters=None, parent=None):
        """Зберігає підписані акти передачі відфільтрованих договорів у вибрану папку."""
        try:
            filter_sql, params = self._get_contracts_filter(filters)
            self.cursor.execute(f'''
                SELECT id, lisnyctvo, nomer_dogovoru, attached_pdf
                FROM records
                {filter_sql} AND attached_pdf IS NOT NULL
                ORDER BY lisnyctvo DESC
            ''', params)
            rows = self.cursor.fetchall()
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося отримати підписані акти: {e}", parent=parent)
            return

        if not rows:
            messagebox.showinfo(
                "Інформація",
                "У відфільтрованих договорах немає прикріплених підписаних актів.",
                parent=parent
            )
            return

        output_dir = filedialog.askdirectory(
            title="Виберіть папку для збереження підписаних актів",
            parent=parent
        )
        if not output_dir:
            return

        failed_files = []
        saved_count = 0
        for record_id, forestry, contract_number, pdf_data in rows:
            filename = f"{contract_number}_{forestry}_ID{record_id}.pdf"
            filename = "".join(
                "_" if character in '<>:"/\\|?*' or ord(character) < 32 else character
                for character in filename
            ).strip(" .")
            if not filename:
                filename = f"act_ID{record_id}.pdf"
            elif not filename.lower().endswith(".pdf"):
                filename += ".pdf"

            try:
                with open(os.path.join(output_dir, filename), "wb") as pdf_file:
                    pdf_file.write(pdf_data)
                saved_count += 1
            except OSError as e:
                failed_files.append(f"{filename}: {e}")

        if failed_files:
            messagebox.showerror(
                "Помилка",
                f"Збережено актів: {saved_count} із {len(rows)}.\n\n"
                "Не вдалося зберегти:\n" + "\n".join(failed_files),
                parent=parent
            )
        else:
            messagebox.showinfo(
                "Успіх",
                f"Збережено підписаних актів: {saved_count}\nПапка: {output_dir}",
                parent=parent
            )

    def open_contractors_list_window(self):
        """Відкриває вікно з переліком заготівельників."""
        contractors_window = tk.Toplevel(self.root)
        contractors_window.title("Перелік заготівельників")
        contractors_window.geometry("900x500")
        contractors_window.config(bg="lightgreen")

        contractors_menu = tk.Menu(contractors_window)
        contractors_window.config(menu=contractors_menu)
        contractors_menu.add_command(
            label="Додати контрагента",
            command=self.open_add_contractor_window
        )

        table_frame = ttk.Frame(contractors_window)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        tree = ttk.Treeview(table_frame, show="headings")
        vertical_scrollbar = ttk.Scrollbar(
            table_frame, orient=tk.VERTICAL, command=tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )
        tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        column_labels = {
            "id": "ID",
            "nazva": "Назва",
            "kerivnyk": "Керівник",
            "imja_kerivnyka": "Ім'я керівника",
            "edrpou": "ЄДРПОУ",
            "adres": "Адреса",
        }

        try:
            self.cursor.execute("PRAGMA table_info(kontragenty)")
            columns = self.cursor.fetchall()
            if not columns:
                raise sqlite3.OperationalError(
                    "Таблицю kontragenty не знайдено в records.db"
                )

            column_names = [column[1] for column in columns]
            tree["columns"] = column_names
            for column_name in column_names:
                tree.heading(
                    column_name,
                    text=column_labels.get(column_name, column_name)
                )
                tree.column(column_name, width=160, minwidth=80, anchor=tk.W)

            quoted_columns = ", ".join(
                '"' + column_name.replace('"', '""') + '"'
                for column_name in column_names
            )
            self.cursor.execute(
                f"SELECT {quoted_columns} FROM kontragenty ORDER BY id"
            )
            for row in self.cursor.fetchall():
                tree.insert("", tk.END, values=[
                    "" if value is None else value for value in row
                ])
        except sqlite3.Error as error:
            contractors_window.destroy()
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося завантажити перелік заготівельників: {error}",
                parent=self.root
            )

    def open_add_contractor_window(self):
        """Відкриває форму для додавання контрагента."""
        column_labels = {
            "nazva": "Назва",
            "kerivnyk": "Керівник",
            "kerivnyk_posada": "Посада керівника",
            "imja_kerivnyka": "Ім'я керівника",
            "edrpou": "ЄДРПОУ",
            "adres": "Адреса",
        }

        try:
            self.cursor.execute("PRAGMA table_info(kontragenty)")
            columns = [
                column[1] for column in self.cursor.fetchall()
                if column[1].lower() != "id"
            ]
            if not columns:
                raise sqlite3.OperationalError(
                    "Таблицю kontragenty не знайдено або вона не має полів для запису"
                )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося підготувати форму контрагента: {error}",
                parent=self.root
            )
            return

        add_window = tk.Toplevel(self.root)
        add_window.title("Додати контрагента")
        add_window.geometry("520x400")
        add_window.config(bg="lightgreen")
        add_window.transient(self.root)

        form_frame = ttk.Frame(add_window, padding=20)
        form_frame.pack(fill=tk.BOTH, expand=True)
        entries = {}

        for row, column_name in enumerate(columns):
            label = column_labels.get(column_name, column_name)
            ttk.Label(form_frame, text=f"{label}:").grid(
                row=row, column=0, sticky=tk.W, pady=5
            )
            entry = ttk.Entry(form_frame, width=40)
            entry.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)
            entries[column_name] = entry

        form_frame.columnconfigure(1, weight=1)

        def save_contractor():
            values = {
                column_name: entry.get().strip()
                for column_name, entry in entries.items()
            }
            if "nazva" in values and not values["nazva"]:
                messagebox.showwarning(
                    "Перевірте дані",
                    "Вкажіть назву контрагента.",
                    parent=add_window
                )
                entries["nazva"].focus_set()
                return

            quoted_columns = ", ".join(
                '"' + column_name.replace('"', '""') + '"'
                for column_name in columns
            )
            placeholders = ", ".join("?" for _ in columns)
            try:
                self.cursor.execute(
                    f"INSERT INTO kontragenty ({quoted_columns}) "
                    f"VALUES ({placeholders})",
                    [values[column_name] or None for column_name in columns]
                )
                self.conn.commit()
            except sqlite3.Error as error:
                self.conn.rollback()
                messagebox.showerror(
                    "Помилка БД",
                    f"Не вдалося додати контрагента: {error}",
                    parent=add_window
                )
                return

            messagebox.showinfo(
                "Успіх",
                "Контрагента успішно додано до бази даних.",
                parent=add_window
            )
            add_window.destroy()

        buttons_frame = ttk.Frame(form_frame)
        buttons_frame.grid(
            row=len(columns), column=0, columnspan=2, pady=(15, 0)
        )
        ttk.Button(
            buttons_frame, text="Зберегти", command=save_contractor
        ).pack(side=tk.LEFT, padx=5)
        ttk.Button(
            buttons_frame, text="Скасувати", command=add_window.destroy
        ).pack(side=tk.LEFT, padx=5)
        if "nazva" in entries:
            entries["nazva"].focus_set()

    def open_contractor_agreements_window(self):
        """Відкриває таблицю договорів контрагентів."""
        try:
            self.cursor.execute("PRAGMA table_info(dogovory_kontragentiv)")
            columns = self.cursor.fetchall()
            if not columns:
                raise sqlite3.OperationalError(
                    "Таблицю dogovory_kontragentiv не знайдено в records.db"
                )
            column_names = [column[1] for column in columns]
            quoted_columns = ", ".join(
                '"' + name.replace('"', '""') + '"' for name in column_names
            )
            order_by = "id" if "id" in column_names else column_names[0]
            self.cursor.execute(
                f"SELECT {quoted_columns} FROM dogovory_kontragentiv "
                f'ORDER BY "{order_by.replace(chr(34), chr(34) * 2)}"'
            )
            rows = self.cursor.fetchall()
        except sqlite3.Error as error:
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося завантажити договори контрагентів: {error}",
                parent=self.root
            )
            return

        column_labels = {
            "id": "ID",
            "edrpou": "ЄДРПОУ",
            "vykonavec": "Виконавець",
            "nomer_dogovoru": "Номер договору",
            "data": "Дата договору",
            "predmet_dogovoru": "Предмет договору",
            "suma_dogovoru": "Сума договору",
            "plan_RGK_SRS": "План РГК/СРС",
            "plan_RFiOL": "План РФіОЛ",
            "plan_molodnjaki": "План молодняки",
            "plan_razom": "План разом",
        }

        agreements_window = tk.Toplevel(self.root)
        agreements_window.title("Договори контрагентів")
        agreements_window.geometry("1100x550")
        agreements_window.config(bg="lightgreen")

        agreements_menu = tk.Menu(agreements_window)
        agreements_window.config(menu=agreements_menu)
        agreements_menu.add_command(
            label="Додати новий договір",
            command=lambda: self.open_add_contractor_agreement_window(
                agreements_window, column_labels
            )
        )

        table_frame = ttk.Frame(agreements_window)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tree = ttk.Treeview(table_frame, columns=column_names, show="headings")
        for column_name in column_names:
            tree.heading(
                column_name,
                text=column_labels.get(column_name, column_name)
            )
            tree.column(column_name, width=145, minwidth=80, anchor=tk.W)

        vertical_scrollbar = ttk.Scrollbar(
            table_frame, orient=tk.VERTICAL, command=tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )
        tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        for row in rows:
            tree.insert(
                "", tk.END,
                values=["" if value is None else value for value in row]
            )

    def open_add_contractor_agreement_window(self, parent, column_labels):
        """Відкриває форму для додавання договору контрагента."""
        try:
            self.cursor.execute("PRAGMA table_info(dogovory_kontragentiv)")
            schema = self.cursor.fetchall()
            if not schema:
                raise sqlite3.OperationalError(
                    "Таблицю dogovory_kontragentiv не знайдено в records.db"
                )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося підготувати форму договору: {error}",
                parent=parent
            )
            return

        fields = [
            column for column in schema
            if column[1].lower() != "id"
            and not (column[5] and "INT" in column[2].upper())
        ]
        if not fields:
            messagebox.showerror(
                "Помилка БД",
                "У таблиці немає полів для введення договору.",
                parent=parent
            )
            return

        contractor_names_by_edrpou = None
        try:
            self.cursor.execute(
                "SELECT edrpou, nazva FROM kontragenty ORDER BY id"
            )
            contractor_names_by_edrpou = {}
            for edrpou, name in self.cursor.fetchall():
                if edrpou is not None and name:
                    contractor_names_by_edrpou.setdefault(
                        str(edrpou).strip(), str(name).strip()
                    )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Помилка БД",
                f"Не вдалося завантажити контрагентів для автозаповнення: {error}",
                parent=parent
            )

        add_window = tk.Toplevel(parent)
        add_window.title("Додати новий договір")
        add_window.geometry("700x600")
        add_window.config(bg="lightgreen")
        add_window.transient(parent)

        form_frame = ttk.Frame(add_window, padding=20)
        form_frame.pack(fill=tk.BOTH, expand=True)
        entries = {}
        edrpou_variable = None

        for row, column in enumerate(fields):
            column_name = column[1]
            label = column_labels.get(column_name, column_name)
            ttk.Label(form_frame, text=f"{label}:").grid(
                row=row, column=0, sticky=tk.W, pady=4
            )
            entry_variable = (
                tk.StringVar()
                if column_name.lower() == "edrpou"
                else None
            )
            if entry_variable is not None:
                edrpou_variable = entry_variable
            entry = ttk.Entry(
                form_frame, width=45, textvariable=entry_variable
            )
            entry.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=4, padx=10)
            entries[column_name] = entry

        form_frame.columnconfigure(1, weight=1)

        edrpou_entry = next(
            (entry for name, entry in entries.items() if name.lower() == "edrpou"),
            None
        )
        vykonavec_entry = next(
            (entry for name, entry in entries.items() if name.lower() == "vykonavec"),
            None
        )
        if (
            edrpou_entry is not None
            and vykonavec_entry is not None
            and edrpou_variable is not None
            and contractor_names_by_edrpou is not None
        ):
            def fill_contractor_name(*_):
                edrpou = edrpou_variable.get().strip()
                vykonavec_entry.delete(0, tk.END)
                if edrpou:
                    vykonavec_entry.insert(
                        0, contractor_names_by_edrpou.get(edrpou, "")
                    )

            edrpou_variable.trace_add("write", fill_contractor_name)

        def save_agreement():
            values = {
                column_name: entry.get().strip()
                for column_name, entry in entries.items()
            }
            missing_required = [
                column_labels.get(column[1], column[1])
                for column in fields
                if column[3] and not values[column[1]]
            ]
            if missing_required:
                messagebox.showwarning(
                    "Перевірте дані",
                    "Заповніть обов'язкові поля:\n"
                    + "\n".join(missing_required),
                    parent=add_window
                )
                return

            quoted_columns = ", ".join(
                '"' + column[1].replace('"', '""') + '"' for column in fields
            )
            placeholders = ", ".join("?" for _ in fields)
            try:
                self.cursor.execute(
                    f"INSERT INTO dogovory_kontragentiv ({quoted_columns}) "
                    f"VALUES ({placeholders})",
                    [values[column[1]] or None for column in fields]
                )
                self.conn.commit()
            except sqlite3.Error as error:
                self.conn.rollback()
                messagebox.showerror(
                    "Помилка БД",
                    f"Не вдалося додати договір контрагента: {error}",
                    parent=add_window
                )
                return

            self.refresh_contractor_agreement_autocomplete()
            messagebox.showinfo(
                "Успіх",
                "Договір контрагента успішно додано.",
                parent=add_window
            )
            add_window.destroy()
            parent.destroy()
            self.open_contractor_agreements_window()

        buttons_frame = ttk.Frame(form_frame)
        buttons_frame.grid(
            row=len(fields), column=0, columnspan=2, pady=(15, 0)
        )
        ttk.Button(
            buttons_frame, text="Зберегти", command=save_agreement
        ).pack(side=tk.LEFT, padx=5)
        ttk.Button(
            buttons_frame, text="Скасувати", command=add_window.destroy
        ).pack(side=tk.LEFT, padx=5)

    def open_contracts_window(self):
        """Відкриває нове вікно з договорами"""
        contracts_window = tk.Toplevel(self.root)
        contracts_window.title("Передані лісосіки")
        contracts_window.geometry("1200x600")
        contracts_window.config(bg="lightgreen")

        # Меню для вікна
        contracts_menu = tk.Menu(contracts_window)
        contracts_window.config(menu=contracts_menu)
        contracts_menu.add_command(label="Друкувати список", command=lambda: self.print_contracts_list())
        contracts_menu.add_command(label="Експорт в Excel", command=self.export_contracts_list)
        acts_menu = tk.Menu(contracts_menu, tearoff=0)
        acts_menu.add_command(
            label="Завантажити підписані",
            command=lambda: self.download_signed_contract_acts(
                get_filters(), parent=contracts_window
            )
        )
        contracts_menu.add_cascade(label="Акти передачі", menu=acts_menu)

        filter_frame = ttk.Frame(contracts_window)
        filter_frame.pack(fill=tk.X, padx=10, pady=(10, 0))
        filter_vars = {}
        for index, (label, column) in enumerate(self.CONTRACT_FILTER_FIELDS):
            row, col = divmod(index, 5)
            field_frame = ttk.Frame(filter_frame)
            field_frame.grid(row=row, column=col, sticky=tk.EW, padx=3, pady=2)
            ttk.Label(field_frame, text=label).pack(anchor=tk.W)
            filter_var = tk.StringVar()
            filter_vars[column] = filter_var
            ttk.Entry(field_frame, textvariable=filter_var, width=18).pack(fill=tk.X)
        for col in range(5):
            filter_frame.columnconfigure(col, weight=1)

        ttk.Button(
            filter_frame,
            text="Очистити",
            command=lambda: [var.set("") for var in filter_vars.values()]
        ).grid(row=2, column=4, sticky=tk.E, padx=3, pady=3)

        # Таблиця договорів
        tree_frame = ttk.Frame(contracts_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tree = ttk.Treeview(tree_frame, columns=('ID', 'Лісництво', 'Заготівельник', 'Номер договору', 'Дата договору','Спосіб рубки', 'Квартал', 'Виділ', 'Площа', 'Всього ліквіду'), show='headings', height=15)

        tree.heading('ID', text='ID')
        tree.heading('Лісництво', text='Лісництво')
        tree.heading('Заготівельник', text='Заготівельник')
        tree.heading('Номер договору', text='Номер договору')
        tree.heading('Дата договору', text='Дата договору')
        tree.heading('Спосіб рубки', text='Спосіб рубки')
        tree.heading('Квартал', text='Квартал')
        tree.heading('Виділ', text='Виділ')
        tree.heading('Площа', text='Площа')
        tree.heading('Всього ліквіду', text='Всього ліквіду')

        tree.column('ID', width=10)
        tree.column('Лісництво', width=40)
        tree.column('Заготівельник', width=30)
        tree.column('Номер договору', width=20)
        tree.column('Дата договору', width=15)
        tree.column('Спосіб рубки', width=20)
        tree.column('Квартал', width=10)
        tree.column('Виділ', width=10)
        tree.column('Площа', width=10)
        tree.column('Всього ліквіду', width=15)

        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=v_scrollbar.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        def get_filters():
            return {column: var.get().strip() for column, var in filter_vars.items()}

        def load_contracts(*_):
            for item in tree.get_children():
                tree.delete(item)

            try:
                rows = self._get_contracts_rows(get_filters())

                total_likvid = 0
                for row in rows:
                    tree.insert('', tk.END, values=row)
                    if row[9] and row[9] != '-':
                        try:
                            total_likvid += float(row[9])
                        except ValueError:
                            pass

                tree.insert('', tk.END, values=('', '', '', '', '', '', '', '', 'Всього', total_likvid))
            except sqlite3.Error as e:
                messagebox.showerror("Помилка", f"Не вдалося завантажити договори: {e}")

        for filter_var in filter_vars.values():
            filter_var.trace_add("write", load_contracts)
        contracts_menu.entryconfig(
            1,
            command=lambda: self.export_contracts_list(get_filters())
        )
        load_contracts()

    def print_contracts_list(self):
        """Друкує список договорів у Word документ"""
        try:
            self.cursor.execute('''
                SELECT id, lisnyctvo, zagotivelnyk, nomer_dogovoru, data_dogovoru, sposib_rubki, kvartal, vydil, ploshcha, razom_likvid
                FROM records
                WHERE zagotivelnyk IS NOT NULL AND nomer_dogovoru IS NOT NULL
                ORDER BY lisnyctvo DESC
            ''')
            rows = self.cursor.fetchall()

            if not rows:
                messagebox.showwarning("Попередження", "Немає договорів для друку!")
                return

            # Вибір місця збереження документа
            output_path = filedialog.asksaveasfilename(
                title="Зберегти список договорів як",
                defaultextension=".docx",
                filetypes=[("Word documents", "*.docx")]
            )

            if not output_path:
                return

            # Створення документа
            doc = Document()
            doc.add_heading('Список договорів', 0)

            # Створення таблиці
            table = doc.add_table(rows=1, cols=10)
            hdr_cells = table.rows[0].cells
            headers = ['ID', 'Лісництво', 'Заготівельник', 'Номер договору', 'Дата договору', 'Спосіб рубки', 'Квартал', 'Виділ', 'Площа', 'Всього ліквіду']
            for i, header in enumerate(headers):
                hdr_cells[i].text = header

            total_likvid = 0
            for row in rows:
                row_cells = table.add_row().cells
                for i, value in enumerate(row):
                    row_cells[i].text = str(value) if value is not None else ''
                if row[9] and row[9] != '-':
                    try:
                        total_likvid += float(row[9])
                    except (TypeError, ValueError):
                        pass

            # Додати рядок Всього
            total_row = table.add_row().cells
            total_row[8].text = 'Всього'
            total_row[9].text = str(total_likvid)

            # Збереження документа
            doc.save(output_path)
            messagebox.showinfo("Успіх", f"Список договорів збережено:\n{output_path}")
            self.open_document(output_path)

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося створити документ: {e}")

    def export_contracts_list(self, filters=None):
        """Експортує список договорів у файл Excel"""
        try:
            rows = self._get_contracts_rows(filters)

            if not rows:
                messagebox.showwarning("Попередження", "Немає договорів для експорту!")
                return

            output_path = filedialog.asksaveasfilename(
                title="Експорт списку договорів в Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )
            if not output_path:
                return

            headers = [
                'ID', 'Лісництво', 'Заготівельник', 'Номер договору',
                'Дата договору', 'Спосіб рубки', 'Квартал', 'Виділ',
                'Площа', 'Всього ліквіду'
            ]
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Договори"
            worksheet.append(headers)

            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="008000", end_color="008000", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")

            total_likvid = 0
            for row in rows:
                worksheet.append(row)
                likvid = row[9]
                if likvid is not None and likvid != '-':
                    try:
                        total_likvid += float(likvid)
                    except (TypeError, ValueError):
                        pass

            worksheet.append(['', '', '', '', '', '', '', '', 'Всього', total_likvid])
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = f"A1:J{len(rows) + 1}"

            for column in worksheet.columns:
                column_letter = column[0].column_letter
                max_length = max(len(str(cell.value or '')) for cell in column)
                worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 30)
            worksheet.column_dimensions['A'].width = 8

            workbook.save(output_path)
            messagebox.showinfo(
                "Успіх",
                f"Список договорів експортовано в Excel!\n\n"
                f"Файл: {output_path}\n"
                f"Договорів експортовано: {len(rows)}"
            )

            if messagebox.askyesno("Відкрити файл", "Відкрити Excel файл?"):
                os.startfile(output_path)
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося експортувати договори в Excel:\n{e}")

    def view_transfer_act(self):
        """Перегляд акту передачі"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Попередження", "Будь ласка, виберіть ділянку для перегляду акту передачі")
            return

        item = self.tree.item(selection[0])
        record_id = item['values'][0]

        # Отримання даних запису
        try:
            self.cursor.execute('SELECT * FROM records WHERE id = ?', (record_id,))
            record = self.cursor.fetchone()

            if not record:
                messagebox.showerror("Помилка", "Запис не знайдено")
                return

            # Визначення шляху до PDF файлу
            pdf_data = record[38]
            if pdf_data:
                # Тимчасове збереження PDF файлу
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_pdf:
                    temp_pdf.write(pdf_data)
                    temp_pdf_path = temp_pdf.name

                # Відкриття PDF файлу
                os.startfile(temp_pdf_path)
            else:
                messagebox.showinfo("Інформація", "Акт передачі не прикріплено до цього запису")
        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося відкрити акт передачі: {e}")

    def open_sortyment_window(self, record_id):
        """Відкриває вікно з сортиментами для вибраної ділянки"""
        sortyment_window = tk.Toplevel(self.root)
        sortyment_window.title("Сортиментна")
        sortyment_window.geometry("1200x600")
        sortyment_window.config(bg="lightgreen")

        # Заголовок
        ttk.Label(sortyment_window, text="Сортиментна інформація для ділянки", font=("Arial", 14)).pack(pady=10)

        # Таблиця сортиментів
        tree_frame = ttk.Frame(sortyment_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tree = ttk.Treeview(tree_frame, columns=('ID', 'Лісництво', 'Вид рубки', 'Квартал', 'Виділ', 'Площа', 'Ліквід', 'ЛМ круглі', 'Дрова', 'Порода', 'Клас A', 'Клас B', 'Клас C', 'Клас D', 'ПВ дрова', 'НП дрова'), show='headings', height=15)

        tree.heading('ID', text='ID')
        tree.heading('Лісництво', text='Лісництво')
        tree.heading('Вид рубки', text='Вид рубки')
        tree.heading('Квартал', text='Квартал')
        tree.heading('Виділ', text='Виділ')
        tree.heading('Площа', text='Площа')
        tree.heading('Ліквід', text='Ліквід')
        tree.heading('ЛМ круглі', text='ЛМ круглі')
        tree.heading('Дрова', text='Дрова')
        tree.heading('Порода', text='Порода')
        tree.heading('Клас A', text='Клас A')
        tree.heading('Клас B', text='Клас B')
        tree.heading('Клас C', text='Клас C')
        tree.heading('Клас D', text='Клас D')
        tree.heading('ПВ дрова', text='ПВ дрова')
        tree.heading('НП дрова', text='НП дрова')

        tree.column('ID', width=10)
        tree.column('Лісництво', width=100)
        tree.column('Вид рубки', width=100)
        tree.column('Квартал', width=50)
        tree.column('Виділ', width=50)
        tree.column('Площа', width=50)
        tree.column('Ліквід', width=50)
        tree.column('ЛМ круглі', width=50)
        tree.column('Дрова', width=50)
        tree.column('Порода', width=50)
        tree.column('Клас A', width=50)
        tree.column('Клас B', width=50)
        tree.column('Клас C', width=50)
        tree.column('Клас D', width=50)
        tree.column('ПВ дрова', width=50)
        tree.column('НП дрова', width=50)

        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

        # Завантаження даних сортиментів
        try:
            self.cursor.execute('''
                SELECT id, lisnyctvo, vyd_rubki, kvartal, vydil, pl, likvid, lm_krugli, drova, poroda, A_clas, B_clas, C_clas, D_clas, pv_drova, np_drova
                FROM sortymentni_lisosik
                WHERE id_lisosiky = ?
                ORDER BY id
            ''', (record_id,))
            rows = self.cursor.fetchall()

            for row in rows:
                tree.insert('', tk.END, values=row)
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося завантажити сортиментну інформацію: {e}")

    def open_akty_zagotivli_window(self):
        """Відкриває вікно з актами заготівлі"""
        akty_window = tk.Toplevel(self.root)
        akty_window.title("Акти виконаних робіт")
        akty_window.geometry("1400x700")
        akty_window.config(bg="lightgreen")

        # Заголовок
        ttk.Label(akty_window, text="Акти виконаних робіт", font=("Arial", 16)).pack(pady=10)

        # Таблиця актів
        tree_frame = ttk.Frame(akty_window)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        tree = ttk.Treeview(tree_frame, columns=('ID', 'Виконавець', 'Лісництво', 'Квартал', 'Виділ', 'Рубка', 'Лісорубний', 'Дата л/к', 'Договір', 'Дата дог', 'Об\'єм', 'Сума без ПДВ', 'ПДВ', 'Сума з ПДВ', 'Номер акту', 'Дата акту', 'Місяць заготівлі'), show='headings', height=15)

        tree.heading('ID', text='ID')
        tree.heading('Виконавець', text='Виконавець')
        tree.heading('Лісництво', text='Лісництво')
        tree.heading('Квартал', text='Квартал')
        tree.heading('Виділ', text='Виділ')
        tree.heading('Рубка', text='Рубка')
        tree.heading('Лісорубний', text='Лісорубний')
        tree.heading('Дата л/к', text='Дата л/к')
        tree.heading('Договір', text='Договір')
        tree.heading('Дата дог', text='Дата дог')
        tree.heading('Об\'єм', text='Об\'єм')
        tree.heading('Сума без ПДВ', text='Сума без ПДВ')
        tree.heading('ПДВ', text='ПДВ')
        tree.heading('Сума з ПДВ', text='Сума з ПДВ')
        tree.heading('Номер акту', text='Номер акту')
        tree.heading('Дата акту', text='Дата акту')
        tree.heading('Місяць заготівлі', text='Місяць заготівлі')

        tree.column('ID', width=10)
        tree.column('Виконавець', width=100)
        tree.column('Лісництво', width=80)
        tree.column('Квартал', width=50)
        tree.column('Виділ', width=50)
        tree.column('Рубка', width=80)
        tree.column('Лісорубний', width=80)
        tree.column('Дата л/к', width=70)
        tree.column('Договір', width=80)
        tree.column('Дата дог', width=70)
        tree.column('Об\'єм', width=60)
        tree.column('Сума без ПДВ', width=80)
        tree.column('ПДВ', width=60)
        tree.column('Сума з ПДВ', width=80)
        tree.column('Номер акту', width=90)
        tree.column('Дата акту', width=80)
        tree.column('Місяць заготівлі', width=110)

        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

        # Завантаження даних актів
        try:
            self.cursor.execute('''
                SELECT id, vykonavec, lisnyctvo, kvartal, vydil, rubka, lisorubny, data_lk, dogovir, data_dog, objem, suma_bez_pdv, pdv, suma_z_pdv, nomer_aktu, data_aktu, misiac_zagot
                FROM akty_zagotivli
                ORDER BY id DESC
            ''')
            rows = self.cursor.fetchall()

            for row in rows:
                tree.insert('', tk.END, values=row)
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося завантажити акти: {e}")

        # Меню
        menubar = tk.Menu(akty_window)
        akty_window.config(menu=menubar)

        # Меню "Додати Акт"
        add_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Додати Акт", menu=add_menu)
        add_menu.add_command(label="Додати акт заготівлі", command=self.open_add_akty_window)

        # Підменю "Звіти"
        reports_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Звіти", menu=reports_menu)
        reports_menu.add_command(label="Виконання договорів", command=self.open_execution_report_window)

        # Контекстне меню для рядків таблиці
        context_menu = tk.Menu(akty_window, tearoff=0)
        context_menu.add_command(label="Додати сканований", command=lambda: self.add_scanned_document(tree, akty_window))
        context_menu.add_command(label="Переглянути сканований", command=lambda: self.view_scanned_document(tree, akty_window))

        # Функція для виклику контекстного меню
        def show_context_menu(event):
            item = tree.selection()
            if item:
                try:
                    context_menu.tk_popup(event.x_root, event.y_root)
                finally:
                    context_menu.grab_release()

        # Прив'язуємо праву кнопку миші до функції контекстного меню
        tree.bind("<Button-3>", show_context_menu)

    def open_add_akty_window(self):
        """Відкриває вікно для додавання нового акту заготівлі"""
        add_window = tk.Toplevel(self.root)
        add_window.title("Додати акт заготівлі")
        add_window.geometry("1000x600")
        add_window.config(bg="lightgreen")

        # Заголовок
        ttk.Label(add_window, text="Додати акт виконаних робіт", font=("Arial", 16)).pack(pady=10)

        # Форма введення
        form_frame = ttk.Frame(add_window)
        form_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Поля введення
        ttk.Label(form_frame, text="Виконавець:").grid(row=0, column=0, sticky=tk.W, pady=5)
        vykonavec_entry = ttk.Combobox(form_frame, width=30, values=["ПП ФОРЕСТ СЕРВІС ПЛЮС", "ПП ЕНЕРГОБУДІВНИК", "ТОВ ФОРЕСТПРОДАКШН", "ФОП МАНУЇЛОВ Ю.М."])
        vykonavec_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Лісництво:").grid(row=1, column=0, sticky=tk.W, pady=5)
        lisnyctvo_entry = ttk.Combobox(form_frame, width=30, state="readonly", values=[
            "Білоберезьке", "Жеревське", "Леонівське", "Макарівське", "Обуховицьке", 
            "Оранське", "Розважівське", "Феневицьке", "Зеленополянське", "Радинське"
        ])
        lisnyctvo_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Квартал:").grid(row=2, column=0, sticky=tk.W, pady=5)
        kvartal_entry = ttk.Entry(form_frame, width=30)
        kvartal_entry.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Виділ:").grid(row=3, column=0, sticky=tk.W, pady=5)
        vydil_entry = ttk.Entry(form_frame, width=30)
        vydil_entry.grid(row=3, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Рубка:").grid(row=4, column=0, sticky=tk.W, pady=5)
        rubka_entry = ttk.Combobox(form_frame, width=30, values=[
            "Головне", "Проміжне"
        ])
        rubka_entry.grid(row=4, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Лісорубний:").grid(row=5, column=0, sticky=tk.W, pady=5)
        lisorubny_entry = ttk.Entry(form_frame, width=30)
        lisorubny_entry.grid(row=5, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Дата л/к:").grid(row=6, column=0, sticky=tk.W, pady=5)
        data_lk_entry = ttk.Entry(form_frame, width=30)
        data_lk_entry.grid(row=6, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Договір:").grid(row=0, column=2, sticky=tk.W, pady=5)
        dogovir_entry = ttk.Entry(form_frame, width=30)
        dogovir_entry.grid(row=0, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Дата дог:").grid(row=1, column=2, sticky=tk.W, pady=5)
        data_dog_entry = ttk.Entry(form_frame, width=30)
        data_dog_entry.grid(row=1, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Об'єм:").grid(row=2, column=2, sticky=tk.W, pady=5)
        objem_entry = ttk.Entry(form_frame, width=30)
        objem_entry.grid(row=2, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Сума без ПДВ:").grid(row=3, column=2, sticky=tk.W, pady=5)
        suma_bez_pdv_entry = ttk.Entry(form_frame, width=30)
        suma_bez_pdv_entry.grid(row=3, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="ПДВ:").grid(row=4, column=2, sticky=tk.W, pady=5)
        pdv_entry = ttk.Entry(form_frame, width=30)
        pdv_entry.grid(row=4, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Сума з ПДВ:").grid(row=5, column=2, sticky=tk.W, pady=5)
        suma_z_pdv_entry = ttk.Entry(form_frame, width=30)
        suma_z_pdv_entry.grid(row=5, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        # Функція для автоматичного обчислення ПДВ та суми з ПДВ
        def calculate_pdv_and_total(event=None):
            try:
                suma_bez_pdv = suma_bez_pdv_entry.get().strip()
                
                if not suma_bez_pdv:
                    pdv_entry.delete(0, tk.END)
                    suma_z_pdv_entry.delete(0, tk.END)
                    return
                
                # Обчислюємо ПДВ як 20% від суми без ПДВ
                suma_bez_pdv_float = float(suma_bez_pdv)
                pdv_value = suma_bez_pdv_float * 0.2
                suma_z_pdv_value = suma_bez_pdv_float + pdv_value
                
                # Очищуємо поля ПДВ та Сума з ПДВ
                pdv_entry.delete(0, tk.END)
                suma_z_pdv_entry.delete(0, tk.END)
                
                # Вставляємо розраховані значення (округляємо до 2 знаків після коми)
                pdv_entry.insert(0, f"{pdv_value:.2f}")
                suma_z_pdv_entry.insert(0, f"{suma_z_pdv_value:.2f}")
                
            except ValueError:
                # Якщо введено не число, очищуємо поля ПДВ та Сума з ПДВ
                pdv_entry.delete(0, tk.END)
                suma_z_pdv_entry.delete(0, tk.END)

        # Прив'язуємо функцію до поля "Сума без ПДВ"
        suma_bez_pdv_entry.bind("<KeyRelease>", calculate_pdv_and_total)

        ttk.Label(form_frame, text="Номер акту:").grid(row=6, column=2, sticky=tk.W, pady=5)
        nomer_aktu_entry = ttk.Entry(form_frame, width=30)
        nomer_aktu_entry.grid(row=6, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Дата акту:").grid(row=7, column=2, sticky=tk.W, pady=5)
        data_aktu_entry = ttk.Entry(form_frame, width=30)
        data_aktu_entry.grid(row=7, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        ttk.Label(form_frame, text="Місяць заготівлі:").grid(row=8, column=2, sticky=tk.W, pady=5)
        misiac_zagot_entry = ttk.Entry(form_frame, width=30)
        misiac_zagot_entry.grid(row=8, column=3, sticky=(tk.W, tk.E), pady=5, padx=10)

        # Вибір ділянки
        ttk.Label(form_frame, text="Ділянка (ID):").grid(row=6, column=0, sticky=tk.W, pady=5)
        record_id_entry = ttk.Entry(form_frame, width=30)
        record_id_entry.grid(row=6, column=1, sticky=(tk.W, tk.E), pady=5, padx=10)

        # Функція для синхронізації при введенні ID ділянки
        def on_record_id_change(event=None):
            record_id = record_id_entry.get().strip()
            if record_id:
                self.sync_akty_fields_from_record_id(
                    record_id, vykonavec_entry, lisnyctvo_entry, kvartal_entry, vydil_entry,
                    rubka_entry, lisorubny_entry, dogovir_entry, data_dog_entry
                )

        # Прив'язуємо синхронізацію до клавіші Enter та втраті фокусу
        record_id_entry.bind("<Return>", on_record_id_change)
        record_id_entry.bind("<FocusOut>", on_record_id_change)

        # Кнопки
        button_frame = ttk.Frame(add_window)
        button_frame.pack(fill=tk.X, padx=20, pady=10)

        tk.Button(button_frame, text="Додати акт", command=lambda: self.add_akty_record(
            vykonavec_entry.get(), lisnyctvo_entry.get(), kvartal_entry.get(), vydil_entry.get(),
            rubka_entry.get(), lisorubny_entry.get(), data_lk_entry.get(), dogovir_entry.get(),
            data_dog_entry.get(), objem_entry.get(), suma_bez_pdv_entry.get(), pdv_entry.get(),
            suma_z_pdv_entry.get(), nomer_aktu_entry.get(), data_aktu_entry.get(), misiac_zagot_entry.get(),
            record_id_entry.get(), add_window
        ), bg='green', fg='white', activebackground='#00cc00', activeforeground='white').pack(side=tk.LEFT, padx=10)

        tk.Button(button_frame, text="Очистити", command=lambda: self.clear_akty_form(
            vykonavec_entry, lisnyctvo_entry, kvartal_entry, vydil_entry, rubka_entry,
            lisorubny_entry, data_lk_entry, dogovir_entry, data_dog_entry, objem_entry,
            suma_bez_pdv_entry, pdv_entry, suma_z_pdv_entry, nomer_aktu_entry, data_aktu_entry,
            misiac_zagot_entry, record_id_entry
        ), bg='orange', fg='white', activebackground='#ffcc00', activeforeground='black').pack(side=tk.LEFT, padx=10)

        tk.Button(button_frame, text="Закрити", command=add_window.destroy, bg='red', fg='white').pack(side=tk.RIGHT, padx=10)

    def add_akty_record(self, vykonavec, lisnyctvo, kvartal, vydil, rubka, lisorubny, data_lk, dogovir, data_dog, objem, suma_bez_pdv, pdv, suma_z_pdv, nomer_aktu, data_aktu, misiac_zagot, record_id, window):
        """Додавання нового акту до бази даних"""
        # Перевірка обов'язкових полів
        if not vykonavec or not lisnyctvo:
            messagebox.showwarning("Попередження", "Будь ласка, заповніть обов'язкові поля: Виконавець та Лісництво")
            return

        try:
            self.cursor.execute('''
                INSERT INTO akty_zagotivli (record_id, vykonavec, lisnyctvo, kvartal, vydil, rubka, lisorubny, data_lk, dogovir, data_dog, objem, suma_bez_pdv, pdv, suma_z_pdv, nomer_aktu, data_aktu, misiac_zagot)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (record_id or None, vykonavec, lisnyctvo, kvartal, vydil, rubka, lisorubny, data_lk, dogovir, data_dog, objem, suma_bez_pdv, pdv, suma_z_pdv, nomer_aktu, data_aktu, misiac_zagot))
            self.conn.commit()

            messagebox.showinfo("Успіх", "Акт успішно додано до бази даних")
            window.destroy()
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося додати акт: {e}")

    def open_ai_database_search_window(self):
        """Відкриває AI-пошук у всіх таблицях локальної бази даних."""
        search_window = tk.Toplevel(self.root)
        search_window.title("AI-пошук по всіх таблицях бази даних")
        search_window.geometry("1100x700")
        search_window.minsize(750, 500)

        ttk.Label(
            search_window,
            text=(
                "Опишіть, які дані знайти (наприклад: покажи лісосіки "
                "лісництва Жеревське з площею понад 1 га та пов'язані акти):"
            ),
            wraplength=1060,
        ).pack(anchor=tk.W, padx=10, pady=(10, 4))
        request_entry = ttk.Entry(search_window)
        request_entry.pack(fill=tk.X, padx=10)

        model_frame = ttk.Frame(search_window)
        model_frame.pack(fill=tk.X, padx=10, pady=8)
        ttk.Label(model_frame, text="Модель Ollama:").pack(side=tk.LEFT)
        model_entry = ttk.Entry(model_frame)
        model_entry.insert(0, DEFAULT_MODEL)
        model_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)

        status_label = ttk.Label(
            search_window,
            text="Пошук охоплює всі таблиці; до локальної моделі передається лише схема."
        )
        status_label.pack(anchor=tk.W, padx=10, pady=4)

        result_frame = ttk.Frame(search_window)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        tree = ttk.Treeview(result_frame, show="headings")
        vertical_scrollbar = ttk.Scrollbar(
            result_frame, orient=tk.VERTICAL, command=tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            result_frame, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )
        tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
        result_frame.grid_rowconfigure(0, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)

        sql_frame = ttk.LabelFrame(search_window, text="SQL-запит")
        sql_frame.pack(fill=tk.X, padx=10, pady=(0, 6))
        sql_text = tk.Text(sql_frame, height=3, wrap=tk.WORD, state=tk.DISABLED)
        sql_text.pack(fill=tk.X, padx=5, pady=5)

        button_frame = ttk.Frame(search_window)
        button_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
        result_queue = queue.Queue()

        def display_result(result):
            search_button.config(state=tk.NORMAL)
            if not result[0]:
                status_label.config(text="Не вдалося виконати пошук.")
                messagebox.showerror(
                    "Помилка AI-пошуку", result[1], parent=search_window
                )
                return

            data = result[1]
            column_ids = ["column_{}".format(index) for index in range(len(data["columns"]))]
            tree.delete(*tree.get_children())
            tree.configure(columns=column_ids)
            for column_id, heading in zip(column_ids, data["columns"]):
                tree.heading(column_id, text=heading)
                tree.column(column_id, width=160, minwidth=80, stretch=True)
            for row in data["rows"]:
                tree.insert("", tk.END, values=row)

            if data["has_more"]:
                status_label.config(
                    text="Показано перші {} рядків; знайдено більше.".format(
                        len(data["rows"])
                    )
                )
            else:
                status_label.config(
                    text="Знайдено рядків: {}".format(len(data["rows"]))
                )
            sql_text.config(state=tk.NORMAL)
            sql_text.delete("1.0", tk.END)
            sql_text.insert("1.0", data["sql"])
            sql_text.config(state=tk.DISABLED)

        def check_result_queue():
            if not search_window.winfo_exists():
                return
            try:
                result = result_queue.get_nowait()
            except queue.Empty:
                search_window.after(100, check_result_queue)
            else:
                display_result(result)

        def search():
            query = request_entry.get().strip()
            model = model_entry.get().strip()
            if not query or len(query) > 2000 or not model:
                messagebox.showwarning(
                    "Перевірте запит",
                    "Введіть запит до 2000 символів і назву встановленої моделі.",
                    parent=search_window
                )
                return
            try:
                database_path = self.conn.execute(
                    "PRAGMA database_list"
                ).fetchone()[2]
                if not database_path:
                    raise ValueError("Не вдалося визначити шлях до бази даних.")
            except (sqlite3.Error, ValueError) as error:
                messagebox.showerror(
                    "Помилка бази даних", str(error), parent=search_window
                )
                return

            search_button.config(state=tk.DISABLED)
            status_label.config(text="Модель аналізує схему та шукає дані…")

            def run_search():
                try:
                    result_queue.put(
                        (True, search_database(database_path, query, model))
                    )
                except Exception as error:
                    result_queue.put((False, str(error)))

            threading.Thread(target=run_search, daemon=True).start()
            search_window.after(100, check_result_queue)

        search_button = ttk.Button(
            button_frame, text="Знайти дані", command=search
        )
        search_button.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            button_frame, text="Закрити", command=search_window.destroy
        ).pack(side=tk.RIGHT)
        request_entry.bind("<Return>", lambda _event: search())

    def open_ai_report_window(self):
        """Відкриває вікно генерації звітів локальною мовною моделлю."""
        report_window = tk.Toplevel(self.root)
        report_window.title("AI-звіти за базою records")
        report_window.geometry("900x700")
        report_window.minsize(700, 500)

        ttk.Label(
            report_window,
            text="Запит до звіту (наприклад: підсумуй обсяги ліквіду за лісництвами):"
        ).pack(anchor=tk.W, padx=10, pady=(10, 4))
        request_text = tk.Text(report_window, height=4, wrap=tk.WORD)
        request_text.pack(fill=tk.X, padx=10)

        model_frame = ttk.Frame(report_window)
        model_frame.pack(fill=tk.X, padx=10, pady=8)
        ttk.Label(model_frame, text="Модель Ollama:").pack(side=tk.LEFT)
        model_entry = ttk.Entry(model_frame)
        model_entry.insert(0, DEFAULT_MODEL)
        model_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)

        status_label = ttk.Label(
            report_window,
            text="Дані обробляються локально через Ollama на цьому комп'ютері."
        )
        status_label.pack(anchor=tk.W, padx=10, pady=4)
        output_text = tk.Text(report_window, wrap=tk.WORD, state=tk.DISABLED)
        output_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)

        button_frame = ttk.Frame(report_window)
        button_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
        result_queue = queue.Queue()

        def display_report(success, result):
            generate_button.config(state=tk.NORMAL)
            if success:
                status_label.config(text="Звіт сформовано локально.")
            else:
                status_label.config(text="Не вдалося сформувати звіт.")
            output_text.config(state=tk.NORMAL)
            output_text.delete("1.0", tk.END)
            output_text.insert("1.0", result)
            output_text.config(state=tk.DISABLED)

        def check_result_queue():
            if not report_window.winfo_exists():
                return
            try:
                success, result = result_queue.get_nowait()
            except queue.Empty:
                report_window.after(100, check_result_queue)
            else:
                display_report(success, result)

        def generate():
            query = request_text.get("1.0", tk.END).strip()
            model = model_entry.get().strip()
            if not query or len(query) > 2000 or not model:
                messagebox.showwarning(
                    "Перевірте запит",
                    "Введіть запит до 2000 символів і назву встановленої моделі.",
                    parent=report_window
                )
                return
            try:
                records_context = build_records_context(self.conn)
            except (sqlite3.Error, ValueError) as error:
                status_label.config(text="Не вдалося підготувати дані.")
                messagebox.showerror(
                    "Помилка AI-звіту", str(error), parent=report_window
                )
                return

            generate_button.config(state=tk.DISABLED)
            status_label.config(text="Формується звіт локально. Це може тривати кілька хвилин…")

            def run_model():
                try:
                    result_queue.put(
                        (True, generate_report(query, records_context, model))
                    )
                except Exception as error:
                    result_queue.put((False, str(error)))

            threading.Thread(target=run_model, daemon=True).start()
            report_window.after(100, check_result_queue)

        def save_report():
            report = output_text.get("1.0", tk.END).strip()
            if not report:
                messagebox.showinfo(
                    "Зберегти звіт",
                    "Спочатку сформуйте звіт.",
                    parent=report_window
                )
                return
            output_path = filedialog.asksaveasfilename(
                title="Зберегти AI-звіт",
                defaultextension=".docx",
                filetypes=[("Документ Word", "*.docx"), ("Текстовий файл", "*.txt")],
                parent=report_window
            )
            if not output_path:
                return
            try:
                if output_path.lower().endswith(".txt"):
                    with open(output_path, "w", encoding="utf-8") as output_file:
                        output_file.write(report)
                else:
                    document = Document()
                    document.add_heading("AI-звіт за базою records", 0)
                    for paragraph in report.splitlines():
                        document.add_paragraph(paragraph)
                    document.save(output_path)
            except (OSError, ValueError) as error:
                messagebox.showerror(
                    "Помилка збереження",
                    f"Не вдалося зберегти звіт: {error}",
                    parent=report_window
                )
                return
            messagebox.showinfo(
                "Звіт збережено",
                f"Звіт збережено у файл:\n{output_path}",
                parent=report_window
            )

        generate_button = ttk.Button(
            button_frame, text="Сформувати звіт", command=generate
        )
        generate_button.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            button_frame, text="Зберегти звіт", command=save_report
        ).pack(side=tk.LEFT, padx=6)
        ttk.Button(
            button_frame, text="Закрити", command=report_window.destroy
        ).pack(side=tk.RIGHT)

    def open_execution_report_window(self):
        """Відкриває форму звіту про виконання договорів"""
        report_window = tk.Toplevel(self.root)
        report_window.title("Виконання договорів")
        report_window.geometry("700x500")
        report_window.config(bg="lightgreen")

        # Заголовок
        ttk.Label(report_window, text="Виконання договорів", font=("Arial", 16)).pack(pady=20)

        # Основний фрейм для полів
        main_frame = ttk.Frame(report_window)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Поле для вибору номера договору
        ttk.Label(main_frame, text="Номер договору:").grid(row=0, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список договорів з БД
        try:
            self.cursor.execute("SELECT DISTINCT dogovir FROM akty_zagotivli WHERE dogovir IS NOT NULL AND dogovir != '' ORDER BY dogovir")
            contracts = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            contracts = []
        
        contract_combo = ttk.Combobox(main_frame, width=30, values=contracts, state="readonly")
        contract_combo.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Поле для вибору виконавця
        ttk.Label(main_frame, text="Виконавець:").grid(row=1, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список виконавців з БД
        try:
            self.cursor.execute("SELECT DISTINCT vykonavec FROM akty_zagotivli WHERE vykonavec IS NOT NULL AND vykonavec != '' ORDER BY vykonavec")
            executors = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            executors = []
        
        executor_combo = ttk.Combobox(main_frame, width=30, values=executors, state="readonly")
        executor_combo.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Поле для вибору лісництва
        ttk.Label(main_frame, text="Лісництво:").grid(row=2, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список лісництв з БД
        try:
            self.cursor.execute("SELECT DISTINCT lisnyctvo FROM akty_zagotivli WHERE lisnyctvo IS NOT NULL AND lisnyctvo != '' ORDER BY lisnyctvo")
            forestries = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            forestries = []
        
        forestry_combo = ttk.Combobox(main_frame, width=30, values=forestries, state="readonly")
        forestry_combo.grid(row=2, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Поле для вибору лісорубного квитка
        ttk.Label(main_frame, text="Лісорубний:").grid(row=3, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список лісорубних квитків з БД
        try:
            self.cursor.execute("SELECT DISTINCT lisorubny FROM akty_zagotivli WHERE lisorubny IS NOT NULL AND lisorubny != '' ORDER BY lisorubny")
            lisorubny_list = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            lisorubny_list = []
        
        lisorubny_combo = ttk.Combobox(main_frame, width=30, values=lisorubny_list, state="readonly")
        lisorubny_combo.grid(row=3, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Поле для вибору рубки
        ttk.Label(main_frame, text="Рубки:").grid(row=4, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список рубок з БД
        try:
            self.cursor.execute("SELECT DISTINCT rubka FROM akty_zagotivli WHERE rubka IS NOT NULL AND rubka != '' ORDER BY rubka")
            rubka_list = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            rubka_list = []
        
        rubka_combo = ttk.Combobox(main_frame, width=30, values=rubka_list, state="readonly")
        rubka_combo.grid(row=4, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Поле для вибору місяця заготівлі
        ttk.Label(main_frame, text="Місяць:").grid(row=5, column=0, sticky=tk.W, pady=10)
        
        # Отримуємо список місяців з БД
        try:
            self.cursor.execute("SELECT DISTINCT misiac_zagot FROM akty_zagotivli WHERE misiac_zagot IS NOT NULL AND misiac_zagot != '' ORDER BY misiac_zagot")
            months = [row[0] for row in self.cursor.fetchall()]
        except sqlite3.Error:
            months = []
        
        month_combo = ttk.Combobox(main_frame, width=30, values=months, state="readonly")
        month_combo.grid(row=5, column=1, sticky=(tk.W, tk.E), padx=10, pady=10)

        # Кнопки
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=6, column=0, columnspan=2, pady=20)

        ttk.Button(button_frame, text="Переглянути", 
                  command=lambda: self.show_execution_report(
                      contract_combo.get(), 
                      executor_combo.get(),
                      forestry_combo.get(),
                      lisorubny_combo.get(),
                      rubka_combo.get(),
                      month_combo.get(),
                      report_window
                  )).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Закрити", command=report_window.destroy).pack(side=tk.LEFT, padx=5)


    def show_execution_report(self, contract, executor, forestry, lisorubny, rubka, month, parent_window):
        """Показує звіт про виконання договорів за вибраними критеріями"""
        try:
            # Будуємо SQL запит
            query = "SELECT * FROM akty_zagotivli WHERE 1=1"
            params = []

            if contract:
                query += " AND dogovir = ?"
                params.append(contract)
            
            if executor:
                query += " AND vykonavec = ?"
                params.append(executor)
            
            if forestry:
                query += " AND lisnyctvo = ?"
                params.append(forestry)
            
            if lisorubny:
                query += " AND lisorubny = ?"
                params.append(lisorubny)
            
            if rubka:
                query += " AND rubka = ?"
                params.append(rubka)
            
            if month:
                query += " AND misiac_zagot = ?"
                params.append(month)

            query += " ORDER BY id DESC"

            self.cursor.execute(query, params)
            rows = self.cursor.fetchall()

            if not rows:
                messagebox.showinfo("Результат", "Дані за вибраними критеріями не знайдені")
                return

            # Створюємо нове вікно з результатами
            result_window = tk.Toplevel(parent_window)
            result_window.title("Результати звіту")
            result_window.geometry("1400x700")
            result_window.config(bg="lightgreen")

            # Меню для вікна
            result_menu = tk.Menu(result_window)
            result_window.config(menu=result_menu)
            
            # Меню "Друк"
            print_menu = tk.Menu(result_menu, tearoff=0)
            result_menu.add_cascade(label="Друк", menu=print_menu)
            print_menu.add_command(label="Друкувати звіт", command=lambda: self.print_execution_report(rows, result_window))
            
            # Меню "Експорт"
            export_menu = tk.Menu(result_menu, tearoff=0)
            result_menu.add_cascade(label="Експорт", menu=export_menu)
            export_menu.add_command(label="Експортувати в Excel", command=lambda: self.export_execution_report_to_excel(rows))

            # Таблиця з результатами
            tree_frame = ttk.Frame(result_window)
            tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

            tree = ttk.Treeview(tree_frame, columns=('ID', 'Виконавець', 'Лісництво', 'Квартал', 'Виділ', 'Договір', 'Лісорубний', 'Об\'єм', 'Сума з ПДВ'), show='headings', height=20)

            tree.heading('ID', text='ID')
            tree.heading('Виконавець', text='Виконавець')
            tree.heading('Лісництво', text='Лісництво')
            tree.heading('Квартал', text='Квартал')
            tree.heading('Виділ', text='Виділ')
            tree.heading('Договір', text='Договір')
            tree.heading('Лісорубний', text='Лісорубний')
            tree.heading('Об\'єм', text='Об\'єм')
            tree.heading('Сума з ПДВ', text='Сума з ПДВ')

            tree.column('ID', width=30)
            tree.column('Виконавець', width=120)
            tree.column('Лісництво', width=100)
            tree.column('Квартал', width=70)
            tree.column('Виділ', width=50)
            tree.column('Договір', width=80)
            tree.column('Лісорубний', width=100)
            tree.column('Об\'єм', width=80)
            tree.column('Сума з ПДВ', width=100)

            v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
            h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=tree.xview)
            tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
            tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

            # Додаємо дані до таблиці та обраховуємо суми
            total_objem = 0
            total_suma = 0
            
            for row in rows:
                tree.insert('', tk.END, values=(row[0], row[2], row[3], row[4], row[5], row[9], row[7], row[11], row[14]))
                
                # Додаємо до сум
                try:
                    objem = float(row[11]) if row[11] else 0
                    suma = float(row[14]) if row[14] else 0
                    total_objem += objem
                    total_suma += suma
                except (ValueError, TypeError):
                    pass
            
            # Додаємо рядок "Всього"
            tree.insert('', tk.END, values=('', '', '', '', '', 'Всього', '', f'{total_objem:.2f}', f'{total_suma:.2f}'))

        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Не вдалося завантажити звіт: {e}")

    def print_execution_report(self, rows, parent_window):
        """Друкує звіт про виконання договорів у Word"""
        try:
            output_path = filedialog.asksaveasfilename(
                title="Зберегти звіт як",
                defaultextension=".docx",
                filetypes=[("Word documents", "*.docx"), ("All files", "*.*")],
                parent=parent_window
            )

            if not output_path:
                return

            # Створюємо документ
            doc = Document()
            doc.add_heading('Звіт про виконання договорів', 0)

            # Створюємо таблицю
            table = doc.add_table(rows=1, cols=9)
            hdr_cells = table.rows[0].cells
            headers = ['ID', 'Виконавець', 'Лісництво', 'Квартал', 'Виділ', 'Договір', 'Лісорубний', 'Об\'єм', 'Сума з ПДВ']
            
            for i, header in enumerate(headers):
                hdr_cells[i].text = header

            total_objem = 0
            total_suma = 0

            for row in rows:
                row_cells = table.add_row().cells
                row_cells[0].text = str(row[0]) if row[0] is not None else ''
                row_cells[1].text = str(row[2]) if row[2] is not None else ''
                row_cells[2].text = str(row[3]) if row[3] is not None else ''
                row_cells[3].text = str(row[4]) if row[4] is not None else ''
                row_cells[4].text = str(row[5]) if row[5] is not None else ''
                row_cells[5].text = str(row[9]) if row[9] is not None else ''
                row_cells[6].text = str(row[7]) if row[7] is not None else ''
                row_cells[7].text = str(row[11]) if row[11] is not None else ''
                row_cells[8].text = str(row[14]) if row[14] is not None else ''
                
                try:
                    objem = float(row[11]) if row[11] else 0
                    suma = float(row[14]) if row[14] else 0
                    total_objem += objem
                    total_suma += suma
                except (ValueError, TypeError):
                    pass

            # Додаємо рядок "Всього"
            total_row = table.add_row().cells
            total_row[5].text = 'Всього'
            total_row[7].text = f'{total_objem:.2f}'
            total_row[8].text = f'{total_suma:.2f}'

            # Збереження документа
            doc.save(output_path)
            messagebox.showinfo("Успіх", f"Звіт успішно збережено:\n{output_path}")
            
            # Пропозиція відкрити файл
            if messagebox.askyesno("Відкрити файл", "Відкрити документ?"):
                os.startfile(output_path)

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося створити звіт: {e}")

    def export_execution_report_to_excel(self, rows):
        """Експортує звіт про виконання договорів в Excel"""
        try:
            output_path = filedialog.asksaveasfilename(
                title="Експортувати в Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )

            if not output_path:
                return

            # Створюємо Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "Звіт"

            # Налаштування заголовків
            headers = ['ID', 'Виконавець', 'Лісництво', 'Квартал', 'Виділ', 'Договір', 'Лісорубний', 'Об\'єм', 'Сума з ПДВ']
            
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.value = header
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="008000", end_color="008000", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # Додаємо дані
            total_objem = 0
            total_suma = 0
            
            for row_num, row in enumerate(rows, 2):
                ws.cell(row=row_num, column=1).value = row[0]
                ws.cell(row=row_num, column=2).value = row[2]
                ws.cell(row=row_num, column=3).value = row[3]
                ws.cell(row=row_num, column=4).value = row[4]
                ws.cell(row=row_num, column=5).value = row[5]
                ws.cell(row=row_num, column=6).value = row[9]
                ws.cell(row=row_num, column=7).value = row[7]
                ws.cell(row=row_num, column=8).value = row[11]
                ws.cell(row=row_num, column=9).value = row[14]
                
                try:
                    objem = float(row[11]) if row[11] else 0
                    suma = float(row[14]) if row[14] else 0
                    total_objem += objem
                    total_suma += suma
                except (ValueError, TypeError):
                    pass

            # Додаємо рядок "Всього"
            total_row = len(rows) + 2
            ws.cell(row=total_row, column=6).value = 'Всього'
            ws.cell(row=total_row, column=8).value = total_objem
            ws.cell(row=total_row, column=9).value = total_suma

            # Налаштування ширини колонок
            ws.column_dimensions['A'].width = 8
            for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']:
                ws.column_dimensions[col].width = 14

            # Збереження файлу
            wb.save(output_path)
            
            messagebox.showinfo(
                "Успіх", 
                f"Звіт успішно експортовано в Excel!\n\n"
                f"Файл: {output_path}"
            )

            # Запропонувати відкрити файл
            if messagebox.askyesno("Відкрити файл", "Відкрити Excel файл?"):
                os.startfile(output_path)

        except Exception as e:
            messagebox.showerror("Помилка", f"Не вдалося експортувати дані: {e}")


    def sync_akty_fields_from_record_id(self, record_id, vykonavec_entry, lisnyctvo_entry, kvartal_entry, vydil_entry, rubka_entry, lisorubny_entry, dogovir_entry, data_dog_entry):
        """Синхронізує поля форми на основі вибраного ID ділянки"""
        if not record_id:
            return
        
        try:
            # Перетворюємо ID в ціле число
            record_id_int = int(record_id)
            
            # Запит даних з таблиці records по ID
            self.cursor.execute('''
                SELECT id, lisnyctvo, kvartal, vydil, vyd_korystuv, lisorubny, nomer_dogovoru, data_dogovoru, zagotivelnyk
                FROM records
                WHERE id = ?
            ''', (record_id_int,))
            result = self.cursor.fetchone()
            
            if not result:
                messagebox.showwarning("Увага", f"Ділянку з ID {record_id} не знайдено")
                return
            
            # Розпаковуємо результат
            id_val, lisnyctvo, kvartal, vydil, vyd_korystuv, lisorubny, nomer_dogovoru, data_dogovoru, zagotivelnyk = result
            
            # Автоматично заповнюємо поля
            vykonavec_entry.set(zagotivelnyk if zagotivelnyk else "")
            lisnyctvo_entry.set(lisnyctvo if lisnyctvo else "")
            kvartal_entry.delete(0, tk.END)
            kvartal_entry.insert(0, kvartal if kvartal else "")
            vydil_entry.delete(0, tk.END)
            vydil_entry.insert(0, vydil if vydil else "")
            rubka_entry.set(vyd_korystuv if vyd_korystuv else "")
            lisorubny_entry.delete(0, tk.END)
            lisorubny_entry.insert(0, lisorubny if lisorubny else "")
            dogovir_entry.delete(0, tk.END)
            dogovir_entry.insert(0, nomer_dogovoru if nomer_dogovoru else "")
            data_dog_entry.delete(0, tk.END)
            data_dog_entry.insert(0, data_dogovoru if data_dogovoru else "")
            
        except ValueError:
            messagebox.showwarning("Увага", "ID ділянки повинен бути числом")
        except sqlite3.Error as e:
            messagebox.showerror("Помилка", f"Помилка при завантаженні даних: {e}")

    def backup_database(self):
        """Резервне копіювання бази даних"""
        try:
            # Дата для назви резервної копії
            from datetime import datetime
            backup_date = datetime.now().strftime("%Y%m%d_%H%M%S")
            
            # Діалог для вибору місця збереження
            backup_path = filedialog.asksaveasfilename(
                title="Зберегти резервну копію як",
                defaultextension=".zip",
                filetypes=[("ZIP архіви", "*.zip"), ("Всі файли", "*.*")],
                initialfile=f"RecordsManager_backup_{backup_date}.zip"
            )
            
            if not backup_path:
                return
            
            # Список файлів БД для резервного копіювання
            db_files = [
                'records.db',
                'records1.db',
                'records2.db',
                'documents.db',
                'database.db'
            ]
            
            # Створюємо ZIP архів з файлами БД
            import zipfile
            with zipfile.ZipFile(backup_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                records_path = Path(self.conn.execute(
                    "PRAGMA database_list"
                ).fetchone()[2]).resolve()

                with tempfile.NamedTemporaryFile(
                    suffix=".db", prefix="records_backup_", delete=False
                ) as snapshot:
                    snapshot_path = Path(snapshot.name)

                try:
                    source = sqlite3.connect(str(records_path))
                    destination = sqlite3.connect(str(snapshot_path))
                    source.backup(destination)
                    destination.close()
                    source.close()
                    zipf.write(snapshot_path, arcname="records.db")
                finally:
                    snapshot_path.unlink(missing_ok=True)

                application_dir = self.get_application_dir()
                for db_file in db_files:
                    if db_file == "records.db":
                        continue
                    db_path = application_dir / db_file
                    if db_path.exists() and db_path.is_file():
                        zipf.write(db_path, arcname=db_file)
            
            messagebox.showinfo(
                "Успіх",
                f"Резервна копія успішно створена!\n\n"
                f"Файл: {backup_path}"
            )
            
        except Exception as e:
            # Спробуємо повторно підключитися навіть при помилці
            try:
                self.reconnect_database()
            except:
                pass
            messagebox.showerror("Помилка", f"Не вдалося створити резервну копію: {e}")

    def restore_database(self):
        """Відновлення бази даних з резервної копії"""
        try:
            # Діалог для вибору файлу резервної копії
            backup_path = filedialog.askopenfilename(
                title="Виберіть файл резервної копії",
                filetypes=[("ZIP архіви", "*.zip"), ("Всі файли", "*.*")]
            )
            
            if not backup_path:
                return
            
            # Підтвердження операції
            result = messagebox.askyesno(
                "Підтвердження",
                "Увага! Це замінить поточну базу даних.\n"
                "Ви впевнені, що хочете продовжити?\n\n"
                f"Файл: {backup_path}"
            )
            
            if not result:
                return
            
            # Закриваємо поточне з'єднання з БД
            self.conn.close()
            
            try:
                # Список файлів БД
                db_files = [
                    'records.db',
                    'records1.db',
                    'records2.db',
                    'documents.db',
                    'database.db'
                ]
                
                # Витягуємо файли з архіву
                import zipfile
                application_dir = self.get_application_dir()
                
                with zipfile.ZipFile(backup_path, 'r') as zipf:
                    # Витягуємо всі файли з архіву
                    for member in zipf.namelist():
                        if member in db_files:
                            # Витягуємо в поточну папку проекту
                            zipf.extract(member, application_dir)
                
                # Повторно підключаємся до БД
                self.reconnect_database()
                
                # Перезавантажуємо дані в таблиці
                self.load_data()
                self.clear_form()
                
                messagebox.showinfo(
                    "Успіх",
                    "База даних успішно відновлена!\n\n"
                    "Дані перезавантажені."
                )
                
            except Exception as restore_error:
                # Спробуємо повторно підключитися
                try:
                    self.reconnect_database()
                except:
                    pass
                raise restore_error
                
        except Exception as e:
            # Спробуємо повторно підключитися навіть при помилці
            try:
                self.reconnect_database()
            except:
                pass
            messagebox.showerror("Помилка", f"Не вдалося відновити базу даних: {e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = Application(root)
    
    # Перевірити оновлення при запуску
    root.after(1000, lambda: check_updates_on_startup(root))
    
    root.mainloop()
