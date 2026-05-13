import re
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter 
from openpyxl import load_workbook 
import csv
import os

companies = [
    ("amoCRM", "https://www.amocrm.ru", "CRM для продаж и автоматизации B2B-коммуникаций."),
    ("Calltouch", "https://www.calltouch.ru", "Развивают продукты для сквозной аналитики и маркетинга."),
    ("Roistat", "https://roistat.com/ru", "Работают с performance-маркетингом и аналитикой для бизнеса."),
    ("Контур", "https://kontur.ru", "Один из крупнейших SaaS-поставщиков для бизнеса в РФ."),
    ("Skillbox Business", "https://skillbox.ru/business", "Продвигают корпоративное онлайн-обучение."),
    ("Mango Office", "https://www.mango-office.ru", "Развивают решения для телефонии и продаж."),
    ("UIS", "https://uiscom.ru", "Работают с аналитикой звонков и маркетинга."),
    ("Битрикс24", "https://www.bitrix24.ru", "Активно развивают B2B-экосистему для компаний."),
    ("Envybox", "https://envybox.io", "Продвигают сервисы увеличения конверсии."),
    ("YCLIENTS", "https://www.yclients.com", "Развивают SaaS для автоматизации бизнеса."),
    ("Mindbox", "https://mindbox.ru", "Работают с CRM-маркетингом и автоматизацией."),
    ("Carrot quest", "https://www.carrotquest.io", "Используют продуктовый маркетинг и outbound."),
    ("Jivo", "https://www.jivo.ru", "Развивают платформу клиентских коммуникаций."),
    ("RetailCRM", "https://www.retailcrm.ru", "Продают CRM для e-commerce и retail."),
    ("AmoPoint", "https://amopoint.ru", "Интеграторы и партнеры amoCRM."),
    ("1PS", "https://1ps.ru", "Digital-агентство с B2B-направлением."),
    ("Demis Group", "https://demis.ru", "Крупное digital-агентство для бизнеса."),
    ("Completo", "https://www.completo.ru", "Работают с комплексным B2B-маркетингом."),
    ("Kokoc Group", "https://kokoc.com", "Развивают performance и digital-направления."),
    ("Ingate", "https://ingate.ru", "Активно публикуют кейсы по digital-продвижению."),
    ("Sape", "https://sape.ru", "Продвигают SEO и digital-инструменты."),
    ("eLama", "https://elama.ru", "Развивают сервисы для интернет-рекламы."),
    ("TargetHunter", "https://targethunter.ru", "Работают с автоматизацией маркетинга."),
    ("Albato", "https://albato.ru", "Развивают no-code интеграции для бизнеса."),
    ("PlanFix", "https://planfix.ru", "Сервис управления бизнес-процессами."),
    ("Мегаплан", "https://megaplan.ru", "CRM и управление задачами для B2B."),
    ("TravelLine", "https://travelline.ru", "B2B SaaS для гостиничного бизнеса."),
    ("Alytics", "https://alytics.ru", "Автоматизация контекстной рекламы."),
    ("Cybermarketing", "https://cybermarketing.ru", "Обучение и digital-маркетинг."),
    ("Unisender", "https://www.unisender.com/ru", "Email-маркетинг и коммуникации."),
    ("SendPulse", "https://sendpulse.com/ru", "Развивают омниканальный маркетинг."),
    ("LPgenerator", "https://lpgenerator.ru", "Платформа создания landing page."),
    ("Marquiz", "https://www.marquiz.ru", "Квиз-маркетинг для лидогенерации."),
    ("Tilda", "https://tilda.cc/ru", "Популярная платформа для сайтов."),
    ("AdvCake", "https://advcake.com", "Партнерский маркетинг для e-commerce."),
    ("Click.ru", "https://click.ru", "Автоматизация интернет-рекламы."),
    ("CoMagic", "https://www.comagic.ru", "Сервисы аналитики и коллтрекинга."),
    ("Naumen", "https://www.naumen.ru", "Корпоративные IT-решения для бизнеса."),
    ("SimpleOne", "https://simpleone.ru", "Enterprise service management."),
    ("SberCRM", "https://sbercrm.com", "CRM-продукт для бизнеса."),
    ("iSpring", "https://www.ispring.ru", "EdTech и корпоративное обучение."),
    ("TalentTech", "https://talenttech.ru", "HR Tech решения для компаний."),
    ("Huntflow", "https://huntflow.ru", "Автоматизация рекрутинга."),
    ("Skillaz", "https://skillaz.ru", "HR automation SaaS."),
    ("RocketData", "https://rocketdata.io", "Локальный маркетинг и геосервисы."),
    ("2ГИС Бизнес", "https://business.2gis.ru", "Продвижение компаний на картах."),
    ("Vitamin.tools", "https://vitamin.tools", "Инструменты для digital-команд."),
    ("Callibri", "https://callibri.ru", "Маркетинговая аналитика и коллтрекинг."),
    ("LeadHit", "https://leadhit.io", "Email-маркетинг для e-commerce."),
    ("CDP Sendsay", "https://sendsay.ru", "CDP и email automation.")
]

EMAIL_RE = r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+"

CONTACT_PATHS = [
    "",
    "/contacts",
    "/contact",
    "/kontakty",
    "/about",
    "/ru/contacts",
    "/company/contacts"
]


def get_page_text(url):
    try:
        response = requests.get(
            url,
            headers={"User-Agent": "Mozilla/5.0"},
            timeout=10
        )
        if response.status_code != 200:
            return ""
        return response.text
    except Exception:
        return ""


def find_emails(site):
    found = set()

    bad_extensions = [
        ".png",
        ".jpg",
        ".jpeg",
        ".webp",
        ".svg",
        ".gif",
        ".css",
        ".js",
        ".ico"
    ]

    bad_words = [
        "example",
        "test",
        "localhost",
        "@2x",
        "image",
        "img",
        "icon"
    ]

    for path in CONTACT_PATHS:
        url = site.rstrip("/") + path
        html = get_page_text(url)

        if not html:
            continue

        emails = re.findall(EMAIL_RE, html)

        for email in emails:
            email = email.strip().lower()

            # мусор
            if any(word in email for word in bad_words):
                continue

            # файлы вместо email
            if any(email.endswith(ext) for ext in bad_extensions):
                continue

            # должен содержать точку после @
            if "." not in email.split("@")[-1]:
                continue

            # слишком короткие
            if len(email) < 6:
                continue

            # фильтр нормальных email
            if re.match(
                r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$",
                email
            ):
                found.add(email)

    if found:
        return ", ".join(sorted(found)), "Email найден на сайте"

    return (
        "Email не найден, использовать форму обратной связи",
        "Email требует ручной проверки"
    )

def find_lpr(site):
    """
    Пытается найти ЛПР на открытых страницах сайта.
    Это НЕ гарантирует точный результат, поэтому ставим статус ручной проверки.
    """
    keywords = [
        "генеральный директор",
        "директор",
        "основатель",
        "founder",
        "ceo",
        "co-founder",
        "команда",
        "руководитель",
        "head of sales",
        "head of marketing",
        "commercial director"
    ]

    pages = [
        "",
        "/about",
        "/company",
        "/team",
        "/ru/about",
        "/about/team",
        "/company/team",
        "/contacts",
        "/contact"
    ]

    for path_part in pages:
        url = site.rstrip("/") + path_part
        html = get_page_text(url)

        if not html:
            continue

        soup = BeautifulSoup(html, "html.parser")
        text = soup.get_text(" ", strip=True)
        lower_text = text.lower()

        if any(keyword in lower_text for keyword in keywords):
            return (
                "Найдено упоминание руководства на сайте",
                "CEO / Founder / Head of Sales / Marketing Director",
                url,
                "ЛПР требует ручной проверки"
            )

    return (
        "ЛПР не найден в открытых источниках",
        "CEO / Head of Sales / Marketing Director",
        site,
        "ЛПР требует ручной проверки"
    )

APOLLO_CSV_PATH = r"D:\Projects\polza-outreach-test\apollo-contacts-export.csv"

GOOD_TITLES = [
    "ceo",
    "chief executive officer",
    "founder",
    "co-founder",
    "head of sales",
    "sales director",
    "commercial director",
    "marketing director",
    "head of marketing",
    "growth lead",
    "business development director"
]


def normalize_text(value):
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
    )


def normalize_domain(url):
    if not url:
        return ""

    url = str(url).lower()
    url = url.replace("https://", "")
    url = url.replace("http://", "")
    url = url.replace("www.", "")
    return url.split("/")[0]


def is_good_lpr(title):
    title = str(title).lower()

    return any(good_title in title for good_title in GOOD_TITLES)


def load_apollo_contacts(csv_path):
    contacts = []

    if not os.path.exists(csv_path):
        print("Apollo CSV не найден:", csv_path)
        return contacts

    with open(csv_path, "r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)

        for row in reader:
            first_name = row.get("First Name", "").strip()
            last_name = row.get("Last Name", "").strip()
            full_name = f"{first_name} {last_name}".strip()

            title = row.get("Title", "").strip()
            company = row.get("Company Name", "").strip()
            email = row.get("Email", "").strip()
            email_status = row.get("Email Status", "").strip()
            linkedin = row.get("Person Linkedin Url", "").strip()
            website = row.get("Website", "").strip()

            if not full_name:
                continue

            if not company:
                continue

            if not is_good_lpr(title):
                continue

            contacts.append({
                "name": full_name,
                "title": title,
                "company": company,
                "email": email,
                "email_status": email_status,
                "linkedin": linkedin,
                "website": website,
                "company_norm": normalize_text(company),
                "domain_norm": normalize_domain(website)
            })

    return contacts


def find_apollo_lpr(company_name, company_site, apollo_contacts):
    company_norm = normalize_text(company_name)
    site_domain = normalize_domain(company_site)

    candidates = []

    for contact in apollo_contacts:
        contact_company = contact["company_norm"]
        contact_domain = contact["domain_norm"]

        company_match = (
            company_norm in contact_company
            or contact_company in company_norm
        )

        domain_match = (
            site_domain
            and contact_domain
            and site_domain == contact_domain
        )

        if company_match or domain_match:
            candidates.append(contact)

    if not candidates:
        return None

    def score(contact):
        value = 0
        title = contact["title"].lower()

        if contact["email"] and contact["email_status"].lower() == "verified":
            value += 50

        if "ceo" in title or "chief executive officer" in title:
            value += 40

        if "founder" in title:
            value += 35

        if "head of sales" in title or "sales director" in title:
            value += 30

        if "marketing director" in title or "head of marketing" in title:
            value += 25

        if "growth lead" in title:
            value += 20

        if contact["linkedin"]:
            value += 10

        return value

    candidates.sort(key=score, reverse=True)
    return candidates[0]

path = r"D:\Projects\polza-outreach-test\polza_50_companies.xlsx"

# Открываем существующий файл
wb = load_workbook(path)
ws = wb.active
ws.title = "Polza Leads"

# Полностью очищаем лист, чтобы таблица не съезжала
ws.delete_rows(1, ws.max_row)

headers = [
    "Компания",
    "Сайт",
    "Имя ЛПР",
    "Должность ЛПР",
    "Email / контакт",
    "Источник / LinkedIn",
    "Персонализация",
    "Статус проверки"
]

# Записываем заголовки заново
for idx, h in enumerate(headers, start=1):
    cell = ws.cell(row=1, column=idx, value=h)
    cell.font = Font(bold=True)

apollo_contacts = load_apollo_contacts(APOLLO_CSV_PATH)

# Заполняем таблицу заново
for row_num, (name, site, pers) in enumerate(companies, start=2):
    parsed_email, email_status = find_emails(site)
    apollo_lpr = find_apollo_lpr(name, site, apollo_contacts)

    if apollo_lpr:
        lpr_name = apollo_lpr["name"]
        lpr_position = apollo_lpr["title"]

        if apollo_lpr["email"]:
            email = apollo_lpr["email"]
            email_status = f"Apollo: {apollo_lpr['email_status']}"
        else:
            email = parsed_email

        lpr_source = apollo_lpr["linkedin"] or apollo_lpr["website"] or site
        final_status = "ЛПР найден через Apollo; " + email_status

    else:
        email = parsed_email
        lpr_name, lpr_position, lpr_source, lpr_status = find_lpr(site)
        final_status = f"{email_status}; {lpr_status}"

    ws.cell(row=row_num, column=1, value=name)
    ws.cell(row=row_num, column=2, value=site)
    ws.cell(row=row_num, column=3, value=lpr_name)
    ws.cell(row=row_num, column=4, value=lpr_position)
    ws.cell(row=row_num, column=5, value=email)
    ws.cell(row=row_num, column=6, value=lpr_source)
    ws.cell(row=row_num, column=7, value=pers)
    ws.cell(row=row_num, column=8, value=final_status)

    print(f"{row_num - 1}/50 обновлено: {name}")

# Автоширина колонок
for col in range(1, 9):
    max_len = 0
    col_letter = get_column_letter(col)

    for cell in ws[col_letter]:
        if cell.value:
            max_len = max(max_len, len(str(cell.value)))

    ws.column_dimensions[col_letter].width = min(max_len + 5, 65)

# Фиксируем верхнюю строку
ws.freeze_panes = "A2"

# Сохраняем файл
wb.save(path)

print("Файл обновлён:", path)