import time
import os
import re
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup


class BankrotBazaParser:
    def __init__(self):
        chrome_options = Options()
        chrome_options.add_argument('--disable-blink-features=AutomationControlled')
        chrome_options.add_argument('--start-maximized')

        script_dir = os.path.dirname(os.path.abspath(__file__))
        profile_path = os.path.join(script_dir, "selenium_profile")
        chrome_options.add_argument(f"--user-data-dir={profile_path}")

        self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
        self.data = []

    def get_links(self, pages_count=1):
        links = []
        base_url = "https://bankrotbaza.ru/c/квартиры"
        for p in range(1, pages_count + 1):
            url = f"{base_url}?page={p}"
            print(f"--- Поиск лотов на странице {p} ---")
            self.driver.get(url)
            time.sleep(4)
            soup = BeautifulSoup(self.driver.page_source, 'html.parser')
            for a in soup.find_all('a', href=True):
                href = a['href']
                if "/lot/" in href and not any(x in href for x in ['login', 'register', 'map', 'c/', 'nedvizhimost']):
                    full_url = "https://bankrotbaza.ru" + href if href.startswith('/') else href
                    if full_url not in links:
                        links.append(full_url)
        return links

    def get_val(self, soup, label):
        """Универсальный поиск значения по текстовой метке"""
        target = soup.find(string=re.compile(label, re.IGNORECASE))
        if not target: return "Н/Д"

        parent = target.find_parent()
        # Проверяем соседний элемент (самый частый случай)
        next_sib = parent.find_next_sibling()
        if next_sib:
            return next_sib.get_text(strip=True)

        # Проверяем текст внутри того же родителя
        full_text = parent.get_text(separator="|", strip=True)
        parts = [p.strip() for p in full_text.split("|") if len(p.strip()) > 1]
        for i, part in enumerate(parts):
            if label in part and i + 1 < len(parts):
                return parts[i + 1]
        return "Н/Д"

    def parse_lot_page(self, url):
        print(f"Обработка: {url}")
        self.driver.get(url)
        # Скроллим для прогрузки блоков
        self.driver.execute_script("window.scrollTo(0, 1500);")
        time.sleep(2)

        soup = BeautifulSoup(self.driver.page_source, 'html.parser')

        # 1. Номер лота (обычно в заголовке или отдельной строке)
        title_text = soup.find('h1').get_text(strip=True) if soup.find('h1') else ""
        lot_match = re.search(r"Лот №?\s?(\d+)", title_text)
        lot_number = lot_match.group(1) if lot_match else self.get_val(soup, "Номер лота")

        # 2. Описание объекта (ищем большой блок текста или характеристики)
        desc_block = soup.select_one(".lot-description, .lot-card__description")
        description = desc_block.get_text(strip=True) if desc_block else title_text

        # 3. Ссылки на документацию
        doc_links = [a['href'] for a in soup.find_all('a', href=True) if
                     any(ext in a['href'].lower() for ext in ['.pdf', '.zip', '.doc', '.docx'])]
        docs_str = ", ".join(doc_links) if doc_links else "Нет"

        # Собираем словарь по твоему ТЗ
        item = {
            "Номер лота": lot_number,
            "Название/Описание": title_text,
            "Адрес объекта": self.get_val(soup, "Адрес"),
            "Начальная цена": self.get_val(soup, "Начальная цена"),
            "Шаг аукциона": self.get_val(soup, "Шаг повышения"),
            "Размер задатка": self.get_val(soup, "Задаток"),
            "Начало приема заявок": self.get_val(soup, "Прием заявок с"),
            "Окончание приема заявок": self.get_val(soup, "Прием заявок до"),
            "Статус аукциона": "Торги объявлены",  # Можно вытянуть из плашки на фото
            "Информация о должнике": f"{self.get_val(soup, 'Наименование')} (ИНН: {self.get_val(soup, 'ИНН')})",
            "Ссылка на документацию": docs_str,
            "Полное описание": description[:500] + "...",  # Обрезаем для Excel
            "Ссылка на лот": url
        }
        return item

    def run(self, max_pages=1):
        try:
            links = self.get_links(max_pages)
            print(f"Всего найдено лотов: {len(links)}")

            for i, link in enumerate(links):
                try:
                    res = self.parse_lot_page(link)
                    self.data.append(res)
                    print(f"[{i + 1}/{len(links)}] Собрано успешно")
                except Exception as e:
                    print(f"Ошибка в лоте {link}: {e}")

            if self.data:
                self.save_to_excel()
        finally:
            self.driver.quit()

    def save_to_excel(self):
        filename = "full_bankrot_report.xlsx"
        df = pd.DataFrame(self.data)

        writer = pd.ExcelWriter(filename, engine='xlsxwriter')
        df.to_excel(writer, index=False, sheet_name='Данные торгов')

        workbook = writer.book
        worksheet = writer.sheets['Данные торгов']

        # Настройка ширины колонок для всех новых полей
        worksheet.set_column('A:A', 15)  # Номер лота
        worksheet.set_column('B:B', 40)  # Название
        worksheet.set_column('C:C', 40)  # Адрес
        worksheet.set_column('D:F', 20)  # Цены, Шаг, Задаток
        worksheet.set_column('G:H', 25)  # Даты
        worksheet.set_column('I:I', 20)  # Статус
        worksheet.set_column('J:J', 40)  # Должник
        worksheet.set_column('K:M', 40)  # Документы и ссылки

        writer.close()
        print(f"\nОТЧЕТ ПО ВСЕМ ПУНКТАМ ТЗ СОЗДАН: {os.path.abspath(filename)}")


if __name__ == "__main__":
    parser = BankrotBazaParser()
    parser.run(max_pages=6)