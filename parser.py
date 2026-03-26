import pandas as pd
import pdfplumber
import base64
import json
import os
from dotenv import load_dotenv

load_dotenv()


# ─────────────────────────────────────────
# 1. KASPI GOLD — PDF
# Колонки: Дата | Сумма | Операция | Детали
# ─────────────────────────────────────────

def parse_kaspi_gold(file_path):
    rows = []
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if not table:
                continue
            for row in table:
                if not row or not row[0]:
                    continue
                date = str(row[0]).strip()
                if not date or date == "Дата":
                    continue
                amount_raw = str(row[1]).replace(" ", "").replace(",", ".").replace("₸", "").replace("+", "").strip()
                operation = str(row[2]).strip() if row[2] else ""
                details = str(row[3]).strip() if row[3] else ""
                try:
                    amount = float(amount_raw)
                except:
                    continue
                rows.append({
                    "date":      date,
                    "amount":    abs(amount),
                    "type":      operation,
                    "name":      details,
                    "direction": "Приход" if amount > 0 else "Расход",
                    "source":    "Kaspi Gold",
                })
    return rows


# ─────────────────────────────────────────
# 2. KASPI PAY — Excel (Юр. счёт UMMA)
# Заголовки на строке 11 (индекс 11)
# Колонки: Дата операции | Дебет | Кредит |
#          Наименование бенефициара / отправителя | Назначение платежа
# ─────────────────────────────────────────

def parse_kaspi_pay(file_path):
    df = pd.read_excel(file_path, header=11, skiprows=[12])
    df = df.dropna(how="all")
    rows = []
    for _, row in df.iterrows():
        date = str(row.get("Дата операции", "")).strip()
        if not date or date == "nan" or "Дата" in date:
            continue
        debet = row.get("Дебет", 0)
        kredit = row.get("Кредит", 0)
        name = str(row.get("Наименование бенефициара / отправителя денег", "")).strip()
        comment = str(row.get("Назначение платежа", "")).strip()
        try:
            debet = float(str(debet).replace(" ", "")) if str(debet) != "nan" else 0
        except:
            debet = 0
        try:
            kredit = float(str(kredit).replace(" ", "")) if str(kredit) != "nan" else 0
        except:
            kredit = 0
        if debet == 0 and kredit == 0:
            continue
        amount = debet if debet > 0 else kredit
        direction = "Приход" if debet > 0 else "Расход"
        rows.append({
            "date":      date,
            "amount":    amount,
            "type":      direction,
            "name":      name,
            "direction": direction,
            "comment":   comment,
            "source":    "Kaspi Pay",
        })
    return rows


# ─────────────────────────────────────────
# 3. ХАЛЫК — Excel (Выписка по терминалам / QR)
# Заголовки на строке 5 (индекс 5)
# Колонки: Дата зачисления | Торговое наименование |
#          Тип операции | Сумма транзакции | Наименование платежа
# ─────────────────────────────────────────

def parse_halyk(file_path):
    df = pd.read_excel(file_path, header=5)
    df = df.dropna(how="all")
    rows = []
    for _, row in df.iterrows():
        date = str(row.get("Дата\nзачисления", "")).strip()
        if not date or date == "nan" or "ИТОГО" in str(row.values):
            continue
        name = str(row.get("Торговое наименование", "")).strip()
        op_type = str(row.get("Тип операции", "")).strip()
        payment_name = str(row.get("Наименование платежа", "")).strip()
        try:
            amount = float(str(row.get("Сумма транзакции", 0)).replace(" ", "").replace(",", "."))
        except:
            continue
        if amount == 0:
            continue
        rows.append({
            "date":      date,
            "amount":    abs(amount),
            "type":      op_type,
            "name":      name if name and name != "nan" else payment_name,
            "direction": "Приход" if op_type == "Оплата" else "Расход",
            "source":    "Халык",
        })
    return rows


# ─────────────────────────────────────────
# 4. ФРИДОМ — скриншот (OCR через GPT-4 Vision)
# ─────────────────────────────────────────

def parse_freedom_photo(file_path):
    from openai import OpenAI
    client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))

    with open(file_path, "rb") as f:
        image_data = base64.b64encode(f.read()).decode("utf-8")

    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "text",
                    "text": (
                        "Это скриншот выписки Freedom банк. "
                        "Извлеки все операции и верни ТОЛЬКО JSON массив без пояснений:\n"
                        "[{\"date\": \"14.03.2026\", \"amount\": \"6843\", "
                        "\"name\": \"Ozon\", \"direction\": \"Расход\"}]"
                    )
                },
                {
                    "type": "image_url",
                    "image_url": {"url": f"data:image/jpeg;base64,{image_data}"}
                }
            ]
        }],
        max_tokens=2000,
    )

    text = response.choices[0].message.content.strip()
    text = text.replace("```json", "").replace("```", "").strip()
    rows = json.loads(text)
    for r in rows:
        r["source"] = "Фридом"
        r["type"] = r.get("direction", "Расход")
    return rows


# ─────────────────────────────────────────
# ОПРЕДЕЛИТЬ ТИП ФАЙЛА И РАСПАРСИТЬ
# ─────────────────────────────────────────

def detect_and_parse(file_path, file_name):
    name = file_name.lower()
    ext = os.path.splitext(file_name)[1].lower()

    if ext == ".pdf":
        return parse_kaspi_gold(file_path)

    elif ext in (".xlsx", ".xls"):
        if "kz687" in name or "kaspi" in name or "выписка_по_счету" in name:
            return parse_kaspi_pay(file_path)
        elif "халык" in name or "halyk" in name or "терминал" in name or "hsbk" in name:
            return parse_halyk(file_path)
        else:
            # Спросить пользователя
            return None

    elif ext in (".jpg", ".jpeg", ".png"):
        return parse_freedom_photo(file_path)

    return []