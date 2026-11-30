
#Читает 6 CSV-выгрузок, приводит записи к общему формату и кладёт в SQLite.


import io
import json
import re
import sqlite3
import sys
import time
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd


# 1. Соответствие полей: общее поле -> колонка в выгрузке.
#    Это единственное место в коде, где оно описано.
#    Та же информация оформлена в таблице field_mapping.xlsx.
#    Если у выгрузки нет какой-то колонки, общее поле просто не указано
#    (в базе там будет NULL).

# Список общих полей: единый набор колонок, к которому приводятся все выгрузки.
COMMON_FIELDS = [
    "global_id_norm", "fo2_id", "deal_no_norm", "amount", "currency",
    "trade_date", "maturity_date", "report_date", "review_date",
    "valuation_date", "cashflow_date", "leg", "counterparty_inn"
]

# Для каждой выгрузки: буква системы, колонка с локальным ID
# и словарь «общее поле -> название колонки в этой выгрузке».
SOURCES = {
    "FO1": {"system": "A", "local_id": "fo1_deal_id", "fields": {
        "global_id_norm": "global_id", "fo2_id": "fo2_ref_id",
        "deal_no_norm": "deal_no", "amount": "amount", "currency": "currency",
        "trade_date": "trade_date", "maturity_date": "maturity_date",
        "review_date": "review_date", "counterparty_inn": "counterparty_inn"}},
    "FO2": {"system": "C", "local_id": "fo2_deal_id", "fields": {
        "global_id_norm": "global_id", "fo2_id": "fo2_deal_id",
        "deal_no_norm": "deal_no", "amount": "amount",
        "trade_date": "trade_date", "maturity_date": "maturity_date",
        "leg": "leg", "counterparty_inn": "counterparty_inn"}},
    "BO1": {"system": "B", "local_id": "bo1_deal_id", "fields": {
        "global_id_norm": "global_id", "fo2_id": "fo2_deal_id",
        "deal_no_norm": "deal_no", "amount": "amount", "currency": "currency",
        "trade_date": "trade_date", "maturity_date": "maturity_date",
        "report_date": "report_date", "leg": "leg",
        "counterparty_inn": "counterparty_inn"}},
    "BO1_portfolio": {"system": "B", "local_id": "bo1_deal_id", "fields": {
        "currency": "currency", "report_date": "report_date",
        "valuation_date": "valuation_date"}},
    "BO2": {"system": "D", "local_id": "bo2_deal_id", "fields": {
        "global_id_norm": "global_id", "fo2_id": "fo2_deal_id",
        "deal_no_norm": "deal_no", "amount": "volume_amount",
        "currency": "currency", "trade_date": "trade_date",
        "maturity_date": "maturity_date", "report_date": "report_date",
        "leg": "leg", "counterparty_inn": "counterparty_inn"}},
    "BO2_cashflows": {"system": "D", "local_id": "bo2_deal_id", "fields": {
        "global_id_norm": "global_id", "fo2_id": "fo2_deal_id",
        "deal_no_norm": "deal_no", "amount": "amount", "currency": "currency",
        "cashflow_date": "cashflow_date", "leg": "leg"}},
}


# 2. Нормализаторы. Правило: пустое значение -> None (это не ошибка),
#    непустое, но не распознанное -> ValueError (попадёт в load_issues).

def clean(value):
    """Убирает \\r и пробелы по краям; пустая строка -> None.
    Вызывается для каждого значения перед нормализацией."""
    value = str(value).replace("\r", "").strip()
    return value or None


def norm_global_id(raw):
    """Приводит Global ID к виду GID-xxxxxxxx (8 hex-символов, нижний регистр).
    Принимает GID-..., gid:... и просто 8 символов. Остальное - ошибка."""
    # GID-8eb51edf, gid:8eb51edf, 8EB51EDF -> GID-8eb51edf
    m = re.fullmatch(r"(?:gid[-:])?([0-9a-f]{8})", raw, re.IGNORECASE)
    if not m:  # например "3,69E+08" - Excel испортил ID
        raise ValueError(raw)
    return "GID-" + m.group(1).lower()


def norm_fo2_id(raw):
    """Проверяет ID сделки FO2: должен быть вида f2_xxxxxxxx.
    Заглушки (f2_missing_...) и ID без «_» считаются нераспознанными."""
    raw = raw.lower()
    if not re.fullmatch(r"f2_[0-9a-f]{8}", raw):  # f2_missing_..., f25454edea6
        raise ValueError(raw)
    return raw


def norm_deal_no(raw):
    """Приводит номер сделки к виду D + цифры: убирает дефис и пробелы,
    делает заглавными. Ведущие нули сохраняются (номер - это строка)."""
    # D-001090, d001090 -> D001090
    value = re.sub(r"[-\s]", "", raw).upper()
    if not re.fullmatch(r"D\d+", value):
        raise ValueError(raw)
    return value


def norm_amount(raw):
    """Превращает сумму в Decimal с двумя знаками: запятая -> точка.
    Decimal нужен для денег, чтобы не было ошибок округления как у float."""
    # "25877391,98" -> Decimal("25877391.98")
    try:
        return Decimal(raw.replace(" ", "").replace(",", ".")).quantize(Decimal("0.01"))
    except InvalidOperation:
        raise ValueError(raw)


def norm_date(raw):
    """Проверяет дату формата ГГГГ-ММ-ДД и возвращает её строкой.
    Если дата битая, strptime сам вызовет ValueError."""
    return datetime.strptime(raw, "%Y-%m-%d").date().isoformat()


def norm_currency(raw):
    """Код валюты: ровно 3 буквы, приводится к заглавным (rub -> RUB)."""
    if not re.fullmatch(r"[A-Za-z]{3}", raw):
        raise ValueError(raw)
    return raw.upper()


def norm_leg(raw):
    """Часть сделки: только BUY или SELL (регистр не важен)."""
    if raw.upper() not in ("BUY", "SELL"):
        raise ValueError(raw)
    return raw.upper()


def norm_inn(raw):
    """ИНН контрагента: 10-12 цифр. Остаётся строкой, чтобы не потерять
    ведущие нули."""
    if not re.fullmatch(r"\d{10,12}", raw):
        raise ValueError(raw)
    return raw  # текстом, чтобы не потерять ведущие нули


# Какая функция нормализует какое общее поле.
NORMALIZERS = {
    "global_id_norm": norm_global_id, "fo2_id": norm_fo2_id,
    "deal_no_norm": norm_deal_no, "amount": norm_amount,
    "currency": norm_currency, "leg": norm_leg, "counterparty_inn": norm_inn,
    "trade_date": norm_date, "maturity_date": norm_date, "report_date": norm_date,
    "review_date": norm_date, "valuation_date": norm_date, "cashflow_date": norm_date,
}



# 3. Чтение и преобразование

def read_csv(path):
    """Читает один CSV в таблицу pandas, все значения как текст.
    В выгрузках строки заканчиваются на \\r\\r\\n, поэтому \\r выбрасываем заранее.
    Всё читаем как текст: pandas не должен сам решать, что такое число
    (иначе потеряются ведущие нули, а пустое станет NaN)."""
    text = Path(path).read_text(encoding="utf-8-sig").replace("\r", "")
    df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    return df


def convert_row(cfg, row):
    """Одна строка выгрузки -> (запись в общем формате, список проблем).
    Берёт из строки нужные колонки по SOURCES, нормализует каждое значение.
    Что не удалось распознать, попадает в список проблем, а в записи остаётся None."""
    fields, issues = cfg["fields"], []
    rec = {name: None for name in COMMON_FIELDS}
    for name, column in fields.items():
        raw = clean(row.get(column, ""))
        if raw is None:
            continue
        try:
            rec[name] = NORMALIZERS[name](raw)
        except ValueError:
            issues.append((name, raw))
    # global_id заполнен, но не распознан -> raw_id_corrupted
    # (пустой ID не считается битым, это просто «нет данных»)
    rec["raw_id_corrupted"] = any(field == "global_id_norm" for field, _ in issues)
    return rec, issues


# Схема базы. DROP в начале: каждый запуск пересоздаёт базу с нуля.
# source_rows - исходные строки как есть; records - то же в общем формате;
# load_issues - что не удалось привести к формату. Индексы ускоряют поиск по ID.
SCHEMA = """
DROP TABLE IF EXISTS load_issues; DROP TABLE IF EXISTS records; DROP TABLE IF EXISTS source_rows;
CREATE TABLE source_rows (
    row_id INTEGER PRIMARY KEY, system TEXT, source_file TEXT, row_number INTEGER,
    local_id TEXT, original_global_id TEXT, raw_json TEXT);
CREATE TABLE records (
    row_id INTEGER PRIMARY KEY REFERENCES source_rows(row_id),
    system TEXT, local_id TEXT, global_id_norm TEXT, fo2_id TEXT, deal_no_norm TEXT,
    amount TEXT, currency TEXT, trade_date TEXT, maturity_date TEXT, report_date TEXT,
    review_date TEXT, valuation_date TEXT, cashflow_date TEXT, leg TEXT,
    counterparty_inn TEXT, raw_id_corrupted INTEGER);
CREATE TABLE load_issues (
    row_id INTEGER REFERENCES source_rows(row_id), source_file TEXT, field TEXT, raw_value TEXT);
CREATE INDEX idx_rec_gid ON records(global_id_norm);
CREATE INDEX idx_rec_fo2 ON records(fo2_id);
"""


def load_all(data_dir, db_path):
    """Главная функция: загружает все выгрузки в SQLite. Возвращает статистику.
    Для каждой строки пишет три вещи: оригинал (source_rows), нормализованную
    запись (records) и найденные проблемы (load_issues)."""
    con = sqlite3.connect(db_path)
    con.executescript(SCHEMA)
    row_id, stats = 0, {}
    for name, cfg in SOURCES.items():
        df = read_csv(Path(data_dir) / f"{name}.csv")
        n_issues = 0
        for i, row in enumerate(df.to_dict("records"), start=2):  # строка 1 - заголовок
            row_id += 1
            rec, issues = convert_row(cfg, row)
            raw_gid = clean(row.get("global_id", ""))
            con.execute("INSERT INTO source_rows VALUES (?,?,?,?,?,?,?)",
                        (row_id, cfg["system"], name, i, clean(row[cfg["local_id"]]),
                         raw_gid, json.dumps(row, ensure_ascii=False)))
            con.execute(
                "INSERT INTO records VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (row_id, cfg["system"], clean(row[cfg["local_id"]]), rec["global_id_norm"],
                 rec["fo2_id"], rec["deal_no_norm"],
                 None if rec["amount"] is None else str(rec["amount"]),  # Decimal хранится текстом
                 rec["currency"], rec["trade_date"], rec["maturity_date"],
                 rec["report_date"], rec["review_date"], rec["valuation_date"],
                 rec["cashflow_date"], rec["leg"], rec["counterparty_inn"],
                 int(rec["raw_id_corrupted"])))
            for field, raw in issues:
                con.execute("INSERT INTO load_issues VALUES (?,?,?,?)", (row_id, name, field, raw))
            n_issues += len(issues)
        stats[name] = {"rows": len(df), "issues": n_issues}
    con.commit()
    con.close()
    return stats


# Запуск из командной строки: загрузка + печать статистики и времени.
if __name__ == "__main__":
    data_dir = sys.argv[1] if len(sys.argv) > 1 else "data"
    db_path = sys.argv[2] if len(sys.argv) > 2 else "global_id.db"
    t0 = time.time()
    stats = load_all(data_dir, db_path)
    for name, s in stats.items():
        print(f"{name:15} строк: {s['rows']:5}  проблем нормализации: {s['issues']}")
    print(f"Готово за {time.time() - t0:.1f} с -> {db_path}")
