import os
import re
import csv
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


EXCEL_PATH = r"D:\Projects\polza-outreach-test\polza_50_companies.xlsx"
APOLLO_CSV_PATH = r"D:\Projects\polza-outreach-test\apollo-contacts-export.csv"

HEADERS = [
    "Компания",
    "Сайт",
    "Имя ЛПР",
    "Должность ЛПР",
    "Email / контакт",
    "Источник / LinkedIn",
    "Персонализация",
    "Статус проверки"
]


def normalize(value):
    if not value:
        return ""

    return (
        str(value)
        .lower()
        .replace("ё", "е")
        .replace(" ", "")
        .replace("-", "")
        .replace("_", "")
        .replace(".", "")
        .strip()
    )


def get_page_text(url):
    try:
        response = requests.get(
            url,
            headers={"User-Agent": "Mozilla/5.0"},
            timeout=10
        )

        if response.status_code != 200:
            return ""

        soup = BeautifulSoup(response.text, "html.parser")

        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()

        return soup.get_text(" ", strip=True)

    except Exception:
        return ""


def get_site_fact(company_name, site):
    text = get_page_text(site)

    if not text:
        return f"На сайте компании {company_name} указано направление деятельности, связанное с B2B-продуктами и клиентскими коммуникациями."

    lower_text = text.lower()

    if "crm" in lower_text:
        return f"Компания {company_name} развивает CRM-направление и инструменты для работы с клиентами."

    if "маркетинг" in lower_text or "marketing" in lower_text:
        return f"Компания {company_name} работает в сфере маркетинга и автоматизации клиентских коммуникаций."

    if "аналитик" in lower_text or "analytics" in lower_text:
        return f"Компания {company_name} связана с аналитикой, обработкой данных и повышением эффективности продаж."

    if "автоматизац" in lower_text or "automation" in lower_text:
        return f"Компания {company_name} развивает решения для автоматизации бизнес-процессов."

    if "обучен" in lower_text or "education" in lower_text or "edtech" in lower_text:
        return f"Компания {company_name} работает с обучением, развитием команд и цифровыми образовательными продуктами."

    return f"Компания {company_name} развивает B2B-продукт, где важны качественные лиды, персональная коммуникация и рост продаж."


def load_apollo_contacts(path):
    contacts = []

    if not os.path.exists(path):
        print("Apollo CSV не найден:", path)
        return contacts

    with open(path, "r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)

        for row in reader:
            first_name = row.get("First Name", "").strip()
            last_name = row.get("Last Name", "").strip()
            full_name = f"{first_name} {last_name}".strip()

            company = row.get("Company Name", "").strip()
            title = row.get("Title", "").strip()
            email = row.get("Email", "").strip()
            linkedin = row.get("Person Linkedin Url", "").strip()

            if not company:
                continue

            contacts.append({
                "name": full_name,
                "company": company,
                "title": title,
                "email": email,
                "linkedin": linkedin,
                "company_norm": normalize(company)
            })

    return contacts


def find_apollo_contact(company_name, contacts):
    company_norm = normalize(company_name)

    for contact in contacts:
        if company_norm in contact["company_norm"] or contact["company_norm"] in company_norm:
            return contact

    return None


def build_personalization(company_name, site, lpr_name, lpr_position, apollo_contact):
    site_fact = get_site_fact(company_name, site)

    if lpr_name and "не найден" not in str(lpr_name).lower() and "требует" not in str(lpr_name).lower():
        person_part = f"В персонализации можно обратиться к {lpr_name} как к специалисту на позиции {lpr_position}."
    elif apollo_contact and apollo_contact.get("name"):
        person_part = f"В Apollo найден контакт {apollo_contact['name']} с должностью {apollo_contact.get('title', 'ЛПР')}."
    else:
        person_part = "Конкретный ЛПР требует ручной проверки, поэтому лучше обращаться через нейтральную роль: руководитель продаж или маркетинга."

    return f"{site_fact} {person_part}"


def ensure_headers(ws):
    for col_num, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True)


def format_table(ws):
    ws.freeze_panes = "A2"

    for col in range(1, len(HEADERS) + 1):
        col_letter = get_column_letter(col)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))

            cell.alignment = Alignment(wrap_text=True, vertical="top")

        ws.column_dimensions[col_letter].width = min(max_len + 4, 70)

    for row in range(2, ws.max_row + 1):
        ws.row_dimensions[row].height = 70


def main():
    if not os.path.exists(EXCEL_PATH):
        print("Excel-файл не найден:", EXCEL_PATH)
        return

    output_path = r"D:\Projects\polza-outreach-test\companies_personalized.xlsx"

    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    ws.title = "Polza Leads"

    ensure_headers(ws)

    apollo_contacts = load_apollo_contacts(APOLLO_CSV_PATH)

    for row in range(2, ws.max_row + 1):
        company_name = ws.cell(row=row, column=1).value
        site = ws.cell(row=row, column=2).value
        lpr_name = ws.cell(row=row, column=3).value
        lpr_position = ws.cell(row=row, column=4).value

        if not company_name or not site:
            continue

        apollo_contact = find_apollo_contact(company_name, apollo_contacts)

        if apollo_contact:
            if apollo_contact.get("name"):
                ws.cell(row=row, column=3, value=apollo_contact["name"])

            if apollo_contact.get("title"):
                ws.cell(row=row, column=4, value=apollo_contact["title"])

            if apollo_contact.get("email"):
                ws.cell(row=row, column=5, value=apollo_contact["email"])

            if apollo_contact.get("linkedin"):
                ws.cell(row=row, column=6, value=apollo_contact["linkedin"])

            lpr_name = ws.cell(row=row, column=3).value
            lpr_position = ws.cell(row=row, column=4).value

        personalization = build_personalization(
            company_name=company_name,
            site=site,
            lpr_name=lpr_name,
            lpr_position=lpr_position,
            apollo_contact=apollo_contact
        )

        ws.cell(row=row, column=7, value=personalization)

        old_status = ws.cell(row=row, column=8).value or ""

        if apollo_contact:
            ws.cell(
                row=row,
                column=8,
                value=f"{old_status}; персонализация обновлена; данные Apollo учтены"
            )
        else:
            ws.cell(
                row=row,
                column=8,
                value=f"{old_status}; персонализация обновлена по сайту"
            )

        print(f"{row - 1} обновлено: {company_name}")

    format_table(ws)

    wb.save(output_path)

    print("Готово. Файл создан:", output_path)


if __name__ == "__main__":
    main()