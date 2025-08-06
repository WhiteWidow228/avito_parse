import requests
from bs4 import BeautifulSoup
import time
import json
import os

headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
}

base_url = 'https://www.avito.ru'
search_url = 'https://www.avito.ru/simferopol/kvartiry/sdam/na_dlitelnyy_srok/2-komnatnye-ASgBAgICA0SSA8gQ8AeQUswIkFk?cd=1&context=H4sIAAAAAAAA_wEjANz_YToxOntzOjg6ImZyb21QYWdlIjtzOjc6ImNhdGFsb2ciO312FITcIwAAAA&f=ASgBAgECA0SSA8gQ8AeQUswIkFkBRcaaDBV7ImZyb20iOjAsInRvIjoyNTAwMH0'

# Файл, где будем хранить уже обработанные ссылки
HISTORY_FILE = 'seen_links.json'

# Загрузка уже известных ссылок
def load_seen_links():
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, 'r') as f:
            return set(json.load(f))
    return set()

# Сохраняем новые ссылки в файл
def save_seen_links(links):
    with open(HISTORY_FILE, 'w') as f:
        json.dump(list(links), f)

# Получение всех ссылок со страницы
def parse_links(url):
    try:
        response = requests.get(url, headers=headers)
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return []

    if response.status_code == 429:
        print("Ошибка 429: Слишком много запросов. Пауза на 60 секунд...")
        time.sleep(60)
        return []
    elif response.status_code != 200:
        print(f"Ошибка: {response.status_code}")
        return []

    soup = BeautifulSoup(response.text, 'html.parser')
    links = []

    for item in soup.find_all('a', attrs={'itemprop': 'url'}):
        href = item.get('href')
        if href and href.startswith("/simferopol/kvartiry"):
            full_url = base_url + href
            links.append(full_url)

    return links

# Основной цикл
def main_loop():
    seen_links = load_seen_links()
    print(f"Загружено уже известных ссылок: {len(seen_links)}")

    while True:
        print(f"\n[+] Проверка новых объявлений...")

        new_links_found = False

        for page in range(1, 3):  # первые 2 страницы, можно больше
            paged_url = f"{search_url}&p={page}"
            links = parse_links(paged_url)

            for link in links:
                if link not in seen_links:
                    print(f"[NEW] {link}")
                    seen_links.add(link)
                    new_links_found = True

            time.sleep(3)  # пауза между страницами

        if new_links_found:
            save_seen_links(seen_links)
            print("[✔] Новые ссылки сохранены.")

        print("[⏳] Ждём 5 минут до следующей проверки...")
        time.sleep(300)  # 5 минут

if __name__ == "__main__":
    main_loop()
