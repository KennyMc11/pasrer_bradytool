import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
from urllib.parse import urlparse, urljoin
import re

# --- НАСТРОЙКИ ---
BASE_URL = "https://bradytool.ru"
START_URL = "https://bradytool.ru/printerny"
HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
}
# --- КОНЕЦ НАСТРОЕК ---

def get_soup(url):
    """Получает HTML-страницу и возвращает объект BeautifulSoup."""
    try:
        response = requests.get(url, headers=HEADERS, timeout=10)
        response.raise_for_status()  # Проверка на ошибки HTTP
        # Явно указываем кодировку, так как сайт может быть в UTF-8
        response.encoding = 'utf-8'
        return BeautifulSoup(response.text, 'html.parser')
    except requests.exceptions.RequestException as e:
        print(f"Ошибка при загрузке {url}: {e}")
        return None

def extract_sku(text):
    """
    Извлекает артикул из текста.
    Ищет паттерны типа: brd133254, gws12345, m21-375-595 и т.д.
    Возвращает первый найденный артикул или None.
    """
    if not text:
        return None
    
    # Паттерн для поиска артикулов:
    # - Начинается с букв (от 2 до 6 символов)
    # - Затем цифры, дефисы или буквы
    # Общая длина артикула обычно от 5 до 20 символов
    sku_pattern = r'[a-zA-Z]{2,6}[-]?[a-zA-Z0-9\-]{3,15}'
    
    # Ищем все совпадения
    matches = re.findall(sku_pattern, text)
    
    if matches:
        # Берем первое совпадение, так как артикул обычно идет в начале
        sku = matches[0]
        # Убираем возможные пробелы в начале/конце
        sku = sku.strip()
        # Если артикул слишком короткий, возможно это не артикул
        if len(sku) >= 4:
            return sku
    
    # Альтернативный паттерн: ищем последовательности с цифрами и дефисами, начинающиеся с букв
    alt_pattern = r'\b[a-zA-Z]{2,}[-][0-9]{2,}[-][0-9]{2,}\b'
    alt_matches = re.findall(alt_pattern, text)
    if alt_matches:
        return alt_matches[0]
    
    return None

def parse_product_card(product_soup, category_name):
    """
    Извлекает данные из карточки товара.
    Возвращает словарь с данными для строки Excel.
    """
    # 1. Ссылка на товар
    link_tag = product_soup.find('a')
    product_url = urljoin(BASE_URL, link_tag['href']) if link_tag and link_tag.has_attr('href') else None

    # 2. Название товара
    name_tag = product_soup.find('h4', class_='product-name')
    product_name_h4 = name_tag.text.strip() if name_tag else None

    # Полное название из alt картинки (часто содержит больше информации)
    img_tag = product_soup.find('img')
    img_alt = img_tag['alt'] if img_tag and img_tag.has_attr('alt') else None

    # Используем более длинное название
    final_product_name = img_alt if img_alt and len(img_alt) > len(product_name_h4) else product_name_h4

    # 3. Изображение
    image_url = None
    if img_tag and img_tag.has_attr('src'):
        image_url = urljoin(BASE_URL, img_tag['src'])

    # 4. Цена
    price_tag = product_soup.find('p', class_='price')
    price_text = price_tag.text.strip() if price_tag else None

    # 5. Артикул / Модель (улучшенное извлечение)
    # Пробуем найти артикул в разных местах
    sku = None
    
    # Сначала ищем в полном названии из alt
    if img_alt:
        sku = extract_sku(img_alt)
    
    # Если не нашли, ищем в названии из h4
    if not sku and product_name_h4:
        sku = extract_sku(product_name_h4)
    
    # Если все еще не нашли, ищем в URL (часто содержит артикул)
    if not sku and product_url:
        # Извлекаем последнюю часть URL
        url_parts = product_url.rstrip('/').split('/')
        if url_parts:
            last_part = url_parts[-1]
            # Проверяем, похоже ли это на артикул
            if re.match(r'^[a-zA-Z0-9\-]+$', last_part) and len(last_part) >= 4:
                sku = last_part

    # 6. Описание
    description_tag = product_soup.find('p', class_='description')
    description = description_tag.text.strip() if description_tag else None

    # 7. Раздел (категория)
    # Передается как аргумент функции

    return {
        'Ссылка': product_url,
        'Раздел': category_name,
        'Товар': final_product_name,
        'Артикул (SKU)': sku,
        'Изображение': image_url,
        'Цена': price_text,
        'Описание': description,
    }

def get_total_pages(soup):
    """Определяет общее количество страниц в разделе."""
    pagination_block = soup.find('div', class_='pagination-block')
    if pagination_block:
        # Ищем последнюю ссылку с номером страницы
        links = pagination_block.find_all('a')
        page_numbers = []
        for link in links:
            try:
                # Пытаемся преобразовать текст ссылки в число
                page_numbers.append(int(link.text))
            except ValueError:
                pass
        if page_numbers:
            return max(page_numbers)
    return 1 # Если пагинации нет, значит страница одна

def parse_category(url):
    """Парсит все товары из категории, обходя страницы пагинации."""
    all_products_data = []
    current_page_url = url
    page_num = 1

    # Получаем название раздела
    soup = get_soup(current_page_url)
    if not soup:
        return []

    category_title_tag = soup.find('h2', class_='heading-title')
    category_name = category_title_tag.text.strip() if category_title_tag else "Неизвестный раздел"

    total_pages = get_total_pages(soup)
    print(f"Найден раздел: '{category_name}'. Всего страниц: {total_pages}")

    while current_page_url and page_num <= total_pages:
        print(f"Парсинг страницы {page_num} из {total_pages}: {current_page_url}")
        soup = get_soup(current_page_url)
        if not soup:
            break

        # Находим все карточки товаров
        product_cards = soup.find_all('div', class_='product-card')

        if not product_cards:
            print(f"На странице {page_num} не найдено карточек товаров. Возможно, структура изменилась.")
            break

        print(f"Найдено товаров на странице: {len(product_cards)}")

        for card in product_cards:
            product_data = parse_product_card(card, category_name)
            all_products_data.append(product_data)

        # Переход на следующую страницу
        page_num += 1
        # Формируем URL для следующей страницы
        if page_num <= total_pages:
            # Пример: https://bradytool.ru/printerny/page-2
            if page_num == 2:
                current_page_url = f"{url}/page-2"
            else:
                # Обрезаем старый номер страницы, если он был, и подставляем новый
                base_url_for_pages = url.rstrip('/')
                current_page_url = f"{base_url_for_pages}/page-{page_num}"
        else:
            current_page_url = None

        # Небольшая задержка, чтобы не нагружать сервер
        time.sleep(0.5)

    return all_products_data

def save_to_excel(data, filename='bradytool_products.xlsx'):
    """Сохраняет список словарей в Excel файл."""
    if not data:
        print("Нет данных для сохранения.")
        return

    df = pd.DataFrame(data)
    # Переупорядочим колонки для удобства
    column_order = ['Ссылка', 'Раздел', 'Товар', 'Артикул (SKU)', 'Цена', 'Изображение', 'Описание']
    # Проверяем, что все колонки существуют
    existing_columns = [col for col in column_order if col in df.columns]
    df = df[existing_columns]

    try:
        df.to_excel(filename, index=False, engine='openpyxl')
        print(f"Данные успешно сохранены в файл: {filename}")
        
        # Выводим несколько примеров артикулов для проверки
        print("\nПримеры собранных артикулов:")
        sample_skus = df['Артикул (SKU)'].dropna().head(10).tolist()
        for i, sku in enumerate(sample_skus, 1):
            print(f"  {i}. {sku}")
            
    except Exception as e:
        print(f"Ошибка при сохранении в Excel: {e}")
        # Если openpyxl не установлен, пробуем сохранить в CSV как запасной вариант
        csv_filename = filename.replace('.xlsx', '.csv')
        df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
        print(f"Данные сохранены в CSV файл: {csv_filename}")

if __name__ == "__main__":
    print("Начинаем парсинг сайта bradytool.ru")
    print("=" * 50)
    
    # Запускаем парсинг с указанной страницы
    products = parse_category(START_URL)

    if products:
        print(f"\n{'=' * 50}")
        print(f"Всего собрано товаров: {len(products)}")
        
        # Сохраняем в Excel
        save_to_excel(products, 'brady_printery.xlsx')
        
        # Дополнительная статистика
        skus_found = sum(1 for p in products if p.get('Артикул (SKU)'))
        print(f"Найдено артикулов: {skus_found} из {len(products)}")
    else:
        print("Не удалось собрать данные.")

    print("\nРабота программы завершена.")