#!/usr/bin/env python3
"""
Загрузчик данных медицинских осмотров из Excel в PostgreSQL.
Кроссплатформенное приложение с GUI.
"""

import re
import json
import os
import sys
import logging
from datetime import datetime, date, time, timedelta
from typing import Optional
import uuid

try:
    import customtkinter as ctk
    import tkinter as tk
    from tkinter import filedialog, messagebox
except ImportError:
    print("Установите зависимости: pip install -r requirements.txt")
    sys.exit(1)

try:
    import openpyxl
except ImportError:
    print("Установите зависимости: pip install -r requirements.txt")
    sys.exit(1)

try:
    import psycopg2
    from psycopg2 import sql
except ImportError:
    print("Установите зависимости: pip install -r requirements.txt")
    sys.exit(1)


DEFAULT_CONFIG = {
    "host": "localhost",
    "port": "5432",
    "database": "",
    "schema": "pusk_gpn",
    "username": ""
}

CONFIG_FILE = "pusk_gpn_loader_config.json"


FIELD_MAPPING = {
    "№ п/п": None,
    "Номер осмотра": "mex_id",
    "Дата и время осмотра": "mex_dttm",
    "Тип осмотра": "mex_type",
    "Место осмотра": "mex_location",
    "Табельный номер": "patient_number",
    "ФИО осматриваемого": "patient",
    "Наименование организации осматриваемого": "client",
    "Структурное подразделение осматриваемого": "patient_division",
    "Должность осматриваемого": "patient_position",
    "Пол": "patient_gender",
    "Дата рождения": "patient_birthdate",
    "Жалобы": "complaints",
    "Результаты визуального осмотра": "mex_visual_result",
    "Артериальное давление, мм.рт.ст": ("sys", "dias"),
    "Пульс, уд.мин.": "pulse",
    "Общая термометрия, °C": "temperature",
    "Алкоголь в выдыхаемом воздухе, мг.л.": "alco",
    "Заключение (Н или Д)*": "mex_result",
    "Комментарий": "mex_comment",
    "ФИО медицинского работника": "doctor",
    "Подпись медицинского работника": "doctor_sign",
    "Подпись осматриваемого": "patient_sign"
}

FIELD_MAPPING_ALT = {
    "№ п/п": None,
    "Номер осмотра": "mex_id",
    "Дата и время осмотра": "mex_dttm",
    "Тип осмотра": "mex_type",
    "Место осмотра": "mex_location",
    "Табельный номер": "patient_number",
    "ФИО осматриваемого": "patient",
    "Наименование организации осматриваемого": "client",
    "Структурное подразделение осматриваемого": "patient_division",
    "Должность осматриваемого": "patient_position",
    "Пол": "patient_gender",
    "Дата рождения": "patient_birthdate",
    "Жалобы": "complaints",
    "Результаты визуального осмотра": "mex_visual_result",
    "Артериальное давление, мм.рт.ст": ("sys", "dias"),
    "Пульс, уд.мин.": "pulse",
    "Общая термометрия, °C": "temperature",
    "Алкоголь в выдыхаемом воздухе, мг.л.": "alco",
    "Заключение (Н или Д)*": "mex_result",
    "Комментарий": "mex_comment",
    "ФИО медицинского работника": "doctor",
    "Подпись медицинского работника": "doctor_sign",
    "Подпись осматриваемого": "patient_sign"
}

ALL_MAPPINGS = [FIELD_MAPPING, FIELD_MAPPING_ALT]

REQUIRED_FIELDS = [
    "mex_id", "mex_dttm", "patient", "patient_number", "mex_result", "doctor"]


def setup_logging(log_widget):
    class TextHandler(logging.Handler):
        def __init__(self, text_widget):
            super().__init__()
            self.text_widget = text_widget

        def emit(self, record):
            msg = self.format(record)
            def append():
                self.text_widget.insert(tk.END, msg + "\n")
                self.text_widget.see(tk.END)
            try:
                self.text_widget.after(0, append)
            except Exception:
                pass

    logger = logging.getLogger("pusk_gpn_loader")
    logger.setLevel(logging.DEBUG)
    handler = TextHandler(log_widget)
    handler.setFormatter(logging.Formatter("[%(asctime)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"))
    logger.addHandler(handler)
    return logger


def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                config = json.load(f)
            config = {**DEFAULT_CONFIG, **config}
        except Exception:
            config = DEFAULT_CONFIG.copy()
    else:
        config = DEFAULT_CONFIG.copy()
    return config


def save_config(config_data):
    save_data = {
        "host": config_data.get("host", ""),
        "port": config_data.get("port", ""),
        "database": config_data.get("database", ""),
        "schema": config_data.get("schema", ""),
        "username": config_data.get("username", "")
    }
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(save_data, f, indent=4, ensure_ascii=False)


def parse_mex_datetime(s):
    if not s or not isinstance(s, str):
        return None

    s = str(s).strip()
    match = re.match(r'(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2})\s+UTC([+-])(\d{2}):?(\d{2})?', s)
    if not match:
        return None

    day, month, year, hour, minute, sign, tz_h, tz_m = match.groups()
    tz_offset = int(tz_h) * 60 + (int(tz_m) if tz_m else 0)
    if sign == "-":
        tz_offset = -tz_offset

    dt = datetime(int(year), int(month), int(day), int(hour), int(minute), 0)
    dt_corrected = dt - timedelta(minutes=tz_offset)
    return dt_corrected


def parse_birthdate(s):
    if not s or not isinstance(s, str):
        return None

    s = str(s).strip()
    try:
        dt = datetime.strptime(s, "%d.%m.%Y")
        return dt.date()
    except ValueError:
        return None


def parse_blood_pressure(s):
    if not s or not isinstance(s, str):
        return None, None

    s = str(s).strip()
    match = re.match(r'(\d+)\s*/\s*(\d+)', s)
    if match:
        return float(match.group(1)), float(match.group(2))
    return None, None


def parse_uuid(s):
    if not s or not isinstance(s, str):
        return None

    s = str(s).strip()
    try:
        uuid_obj = uuid.UUID(s)
        return str(uuid_obj)
    except ValueError:
        return None


def normalize_header(h):
    """Нормализация заголовка для маппинга."""
    if not h:
        return ""
    h = str(h).strip().lower()
    h = re.sub(r'\s+', ' ', h)
    return h


def build_header_mapping(headers, mappings):
    """Построение маппинга: {excel_header: (db_field, index)}."""
    headers_norm = {normalize_header(h): idx for idx, h in enumerate(headers) if h}

    for mapping in mappings:
        header_map = {}
        for excel_col, db_field in mapping.items():
            col_norm = normalize_header(excel_col)
            if col_norm in headers_norm:
                header_map[excel_col] = (db_field, headers_norm[col_norm])
        if len(header_map) >= 5:
            return header_map
    return {}


def parse_float(s):
    if s is None or s == "":
        return None
    try:
        return float(s)
    except (ValueError, TypeError):
        return None


class LoaderApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.logger = None
        self.config = load_config()

        self.title("Загрузчик ПРМО ГПН")
        self.geometry("750x680")
        self.minsize(700, 600)

        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.create_widgets()
        self.load_config_to_ui()

    def create_widgets(self):
        row = 0

        ctk.CTkLabel(self, text="Параметры подключения к БД:", font=("Arial", 14, "bold")).grid(
            row=row, column=0, columnspan=2, padx=20, pady=(15, 10), sticky="w"
        )
        row += 1

        labels = ["Хост:", "Порт:", "База данных:", "Схема:", "Пользователь:", "Пароль:"]
        keys = ["host", "port", "database", "schema", "username", "password"]

        self.entries = {}
        for i, (label_text, key) in enumerate(zip(labels, keys)):
            ctk.CTkLabel(self, text=label_text).grid(
                row=row + i, column=0, padx=20, pady=8, sticky="e"
            )

            if key == "password":
                entry = ctk.CTkEntry(self, show="*", width=300)
            elif key == "port":
                entry = ctk.CTkEntry(self, width=80, placeholder_text="5432")
            else:
                entry = ctk.CTkEntry(self, width=300)

            entry.grid(row=row + i, column=1, padx=20, pady=8, sticky="w")
            self.entries[key] = entry

        row += len(labels)

        ctk.CTkLabel(self, text="").grid(row=row, column=0, pady=5)
        row += 1

        ctk.CTkLabel(self, text="Загрузка данных:", font=("Arial", 14, "bold")).grid(
            row=row, column=0, columnspan=2, padx=20, pady=(10, 10), sticky="w"
        )
        row += 1

        file_frame = ctk.CTkFrame(self, fg_color="transparent")
        file_frame.grid(row=row, column=0, columnspan=2, padx=20, pady=10, sticky="ew")
        file_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(file_frame, text="Файл:").grid(row=0, column=0, sticky="e")
        self.entry_file = ctk.CTkEntry(file_frame)
        self.entry_file.grid(row=0, column=1, padx=10, sticky="ew")

        ctk.CTkButton(file_frame, text="Выбрать файл", command=self.select_file, width=120).grid(
            row=0, column=2, sticky="e"
        )
        row += 1

        self.btn_load = ctk.CTkButton(
            self, text="Загрузить данные", command=self.start_load, width=200, height=40,
            font=("Arial", 12, "bold")
        )
        self.btn_load.grid(row=row, column=0, columnspan=2, padx=20, pady=15)
        row += 1

        ctk.CTkLabel(self, text="Журнал загрузки:", font=("Arial", 14, "bold")).grid(
            row=row, column=0, columnspan=2, padx=20, pady=(15, 5), sticky="w"
        )
        row += 1

        self.log_text = ctk.CTkTextbox(self, font=("Courier", 13))
        self.log_text.grid(row=row, column=0, columnspan=2, padx=20, pady=10, sticky="nsew")
        self.grid_rowconfigure(row, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        self.logger = setup_logging(self.log_text)

    def load_config_to_ui(self):
        for key, entry in self.entries.items():
            if key in self.config and self.config[key]:
                entry.insert(0, self.config[key])

    def select_file(self):
        filename = filedialog.askopenfilename(
            title="Выберите файл Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.entry_file.delete(0, tk.END)
            self.entry_file.insert(0, filename)

    def get_db_params(self):
        return {
            "host": self.entries["host"].get().strip(),
            "port": self.entries["port"].get().strip(),
            "database": self.entries["database"].get().strip(),
            "user": self.entries["username"].get().strip(),
            "password": self.entries["password"].get().strip(),
            "schema": self.config.get("schema", "pusk_gpn")
        }

    def start_load(self):
        file_path = self.entry_file.get().strip()

        if not file_path:
            messagebox.showerror("Ошибка", "Выберите файл для загрузки")
            return

        if not os.path.exists(file_path):
            messagebox.showerror("Ошибка", "Файл не найден")
            return

        self.btn_load.configure(state="disabled")
        self.logger.info("=" * 50)
        self.logger.info("Начало загрузки данных")
        self.logger.info(f"Файл: {file_path}")

        try:
            db_params = self.get_db_params()
            self.logger.info(f"Подключение к БД: {db_params['host']}:{db_params['port']}/{db_params['database']}")

            self.load_data(file_path, db_params)

            messagebox.showinfo("Успех", "Загрузка данных завершена")

            config_data = {k: v for k, v in db_params.items() if k != "password"}
            save_config(config_data)
            self.logger.info("Конфигурация сохранена")

        except Exception as e:
            self.logger.error(f"Ошибка загрузки: {e}")
            messagebox.showerror("Ошибка", str(e))

        finally:
            self.btn_load.configure(state="normal")
            self.logger.info("Загрузка завершена")
            self.logger.info("=" * 50)

    def load_data(self, file_path, db_params):
        self.logger.info("Чтение файла Excel...")

        wb = openpyxl.load_workbook(file_path, read_only=True)
        ws = wb.active

        row1 = [cell.value for cell in ws[1]]
        row2 = [cell.value for cell in ws[2]]
        headers = row2 if any(h for h in row2) else row1

        self.logger.info(f"Заголовки в файле: {headers[:5]}...")

        header_map = build_header_mapping(headers, ALL_MAPPINGS)
        self.logger.info(f"Найдено нужных колонок: {len(header_map)}")

        missing_fields = []
        for field in REQUIRED_FIELDS:
            found = False
            for mapping in ALL_MAPPINGS:
                for excel_col, db_field in mapping.items():
                    if db_field == field:
                        if excel_col in header_map:
                            found = True
                            break
                if found:
                    break
            if not found:
                missing_fields.append(field)

        if missing_fields:
            self.logger.warning(f"Отсутствуют обязательные колонки: {missing_fields}")
            raise ValueError(f"Отсутствуют обязательные колонки: {missing_fields}")

        rows = list(ws.iter_rows(min_row=2, values_only=True))
        wb.close()

        total_rows = len(rows)
        if total_rows == 0:
            raise ValueError("Нет данных для загрузки (пустой файл)")

        self.logger.info(f"Найдено строк данных: {total_rows}")

        data_rows = [row for row in rows if any(row)]
        if len(data_rows) == 0:
            raise ValueError("Нет данных для загрузки (только пустые строки)")

        validated_rows = []
        for i, row in enumerate(data_rows, start=2):
            try:
                record = self.validate_row(row, header_map)
                if record:
                    validated_rows.append(record)
            except Exception as e:
                self.logger.warning(f"Строка {i}: пропущена - {e}")

        self.logger.info(f"Валидных записей: {len(validated_rows)}")

        if not validated_rows:
            raise ValueError("Нет валидных записей для загрузки")

        conn = None
        try:
            self.logger.info("Подключение к PostgreSQL...")
            conn = psycopg2.connect(
                host=db_params["host"],
                port=db_params["port"],
                dbname=db_params["database"],
                user=db_params["user"],
                password=db_params["password"]
            )
            conn.autocommit = False
            cursor = conn.cursor()

            schema = db_params["schema"]
            table_name = f"{schema}.medical_examinations_data"

            cursor.execute(sql.SQL("SELECT 1 FROM {}.medical_examinations_data LIMIT 1").format(
                sql.Identifier(schema)
            ))

            inserted = 0
            skipped = 0

            for idx, record in enumerate(validated_rows):
                try:
                    non_null_cols = []
                    non_null_vals = []
                    for k, v in record.items():
                        if v is not None and k:
                            non_null_cols.append(k)
                            non_null_vals.append(v)
                    
                    if not non_null_cols:
                        skipped += 1
                        self.logger.debug(f"Строка {idx}: все NULL")
                        continue
                    
                    placeholders = ", ".join(["%s"] * len(non_null_cols))
                    cols_str = ", ".join(non_null_cols)
                    query = f"INSERT INTO {table_name} ({cols_str}) VALUES ({placeholders}) ON CONFLICT DO NOTHING"

                    cursor.execute(query, non_null_vals)
                    conn.commit()
                    if cursor.rowcount > 0:
                        inserted += 1
                    else:
                        skipped += 1
                        self.logger.debug(f"Пропущена (конфликт): {record.get('patient', '?')}")

                except Exception as e:
                    conn.rollback()
                    self.logger.warning(f"Ошибка вставки: {e}")
                    skipped += 1

            self.logger.info(f"Вставлено записей: {inserted}")
            self.logger.info(f"Пропущено (конфликт/ошибка): {skipped}")

        except Exception as e:
            if conn:
                conn.rollback()
            raise

        finally:
            if conn:
                cursor.close()
                conn.close()
                self.logger.info("Соединение с БД закрыто")

    def validate_row(self, row, header_map):
        record = {}

        for excel_col, mapping_info in header_map.items():
            if mapping_info is None:
                continue

            db_field, col_idx = mapping_info
            if db_field is None:
                continue

            value = row[col_idx] if col_idx < len(row) else None

            if isinstance(db_field, tuple) and db_field[0] == "sys":
                bp_value = str(value) if value else ""
                sys_val, dias_val = parse_blood_pressure(bp_value)
                record["sys"] = sys_val
                record["dias"] = dias_val
                continue

            if db_field == "mex_id":
                value = parse_uuid(value)
            elif db_field == "mex_dttm":
                value = parse_mex_datetime(value)
                if value:
                    record["mex_dt"] = value.date()
                    record["mex_tm"] = value.time()
            elif db_field == "patient_birthdate":
                value = parse_birthdate(value)
            elif db_field in ("sys", "dias", "pulse", "alco", "temperature"):
                value = parse_float(value)
            else:
                value = str(value) if value is not None else None

            if value is not None:
                record[db_field] = value

        for field in REQUIRED_FIELDS:
            if field not in record or record.get(field) is None:
                return None

        return record


def main():
    app = LoaderApp()
    app.mainloop()


if __name__ == "__main__":
    main()