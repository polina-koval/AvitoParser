import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
import os
from datetime import datetime
import traceback
import random
import sys


def setup_logging():
    """Настраиваем путь для лог-файла"""
    try:
        desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop')
        if not os.path.exists(desktop_path):
            desktop_path = os.getcwd()

        log_filename = f"avito_parser_errors_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.txt"
        log_path = os.path.join(desktop_path, log_filename)

        os.makedirs(os.path.dirname(log_path), exist_ok=True)

        with open(log_path, 'w', encoding='utf-8') as f:
            f.write(f"Запуск парсера: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Рабочая директория: {os.getcwd()}\n")
            f.write(f"Python версия: {sys.version}\n")
            f.write("=" * 50 + "\n")

        print(f"Лог-файл создан: {log_path}")
        return log_path

    except Exception as e:
        try:
            log_filename = f"avito_parser_errors_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.txt"
            with open(log_filename, 'w', encoding='utf-8') as f:
                f.write(f"Аварийный лог: {e}\n")
            print(f"Лог-файл создан в текущей директории: {log_filename}")
            return log_filename
        except Exception as e2:
            print(f"Не удалось создать лог-файл: {e2}")
            return None


def get_excel_file_path():
    """Возвращаем путь к Excel файлу с проверкой доступности рабочего стола"""
    try:
        desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop')
        if not os.path.exists(desktop_path):
            desktop_path = os.getcwd()

        excel_filename = f"avito_parsed_ads_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
        excel_path = os.path.join(desktop_path, excel_filename)
        print(f"Excel будет сохранен: {excel_path}")
        return excel_path
    except Exception as e:
        excel_filename = f"avito_parsed_ads_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
        print(f"Excel будет сохранен в текущей директории: {excel_filename}")
        return excel_filename


def load_existing_ads(excel_path):
    """Загружаем уже просмотренные объявления из Excel файла"""
    if not os.path.exists(excel_path):
        print("базы данных нет, создаём Excel")
        return set()

    try:
        df = pd.read_excel(excel_path)
        existing_links = set(df['Ссылка'].dropna().astype(str))
        print(f"Загружено {len(existing_links)} существующих объявлений")
        return existing_links
    except Exception as e:
        print(f"Ошибка при загрузке существующих объявлений: {e}")
        return set()


def save_ads_to_csv(ads_list, csv_path, existing_links):
    """Сохраняем объявления в альт вариант(CSV)"""
    if not ads_list:
        print("Нет новых объявлений для сохранения")
        return existing_links

    try:
        new_ads_df = pd.DataFrame(ads_list)

        column_names = {
            'Title': 'Название',
            'Link': 'Ссылка',
            'Price': 'Цена',
            'Area': 'Площадь',
            'Floor': 'Этаж',
            'Address': 'Адрес',
            'Date': 'Дата размещения'
        }
        new_ads_df = new_ads_df.rename(columns=column_names)

        new_ads_df['Время парсинга'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

        if os.path.exists(csv_path):
            try:
                existing_df = pd.read_csv(csv_path, encoding='utf-8-sig')
                combined_df = pd.concat([existing_df, new_ads_df]).drop_duplicates(subset=['Ссылка'], keep='first')
            except Exception as e:
                print(f"Ошибка при чтении существующего CSV, создаем новый: {e}")
                combined_df = new_ads_df
        else:
            combined_df = new_ads_df

        combined_df.to_csv(csv_path, index=False, encoding='utf-8-sig')

        updated_links = set(combined_df['Ссылка'].astype(str))
        new_count = len(new_ads_df)

        print(f"Сохранено в CSV: {new_count} новых объявлений, всего: {len(combined_df)}")
        return updated_links

    except Exception as e:
        print(f"Ошибка при сохранении в CSV: {e}")
        return existing_links


def save_ads_to_excel(ads_list, excel_path, existing_links):
    """Сохраняем объявления в Excel"""
    try:
        import openpyxl
        return save_ads_to_excel_with_openpyxl(ads_list, excel_path, existing_links)
    except ImportError:
        print("Библиотека openpyxl не установлена, используем CSV")
        csv_path = excel_path.replace('.xlsx', '.csv')
        return save_ads_to_csv(ads_list, csv_path, existing_links)


def save_ads_to_excel_with_openpyxl(ads_list, excel_path, existing_links):
    """Сохраняем объявления в Excel с использованием openpyxl"""
    if not ads_list:
        print("Нет новых объявлений для сохранения")
        return existing_links

    try:
        new_ads_df = pd.DataFrame(ads_list)

        column_names = {
            'Title': 'Название',
            'Link': 'Ссылка',
            'Price': 'Цена',
            'Area': 'Площадь',
            'Floor': 'Этаж',
            'Address': 'Адрес',
            'Date': 'Дата размещения'
        }
        new_ads_df = new_ads_df.rename(columns=column_names)

        new_ads_df['Время парсинга'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

        if os.path.exists(excel_path):
            try:
                existing_df = pd.read_excel(excel_path)
                combined_df = pd.concat([existing_df, new_ads_df]).drop_duplicates(subset=['Ссылка'], keep='first')
            except Exception as e:
                print(f"Ошибка при чтении существующего файла, создаем новый: {e}")
                combined_df = new_ads_df
        else:
            combined_df = new_ads_df

        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            combined_df.to_excel(writer, sheet_name='Объявления', index=False)

            workbook = writer.book
            worksheet = writer.sheets['Объявления']

            column_widths = {
                'A': 50, 'B': 60, 'C': 15, 'D': 10,
                'E': 10, 'F': 30, 'G': 20, 'H': 20
            }

            for col, width in column_widths.items():
                worksheet.column_dimensions[col].width = width

        updated_links = set(combined_df['Ссылка'].astype(str))
        new_count = len(new_ads_df)

        print(f"Сохранено в Excel: {new_count} новых объявлений, всего: {len(combined_df)}")
        return updated_links

    except Exception as e:
        print(f"Ошибка при сохранении в Excel: {e}")
        csv_path = excel_path.replace('.xlsx', '.csv')
        print(f"Пробуем сохранить в CSV: {csv_path}")
        return save_ads_to_csv(ads_list, csv_path, existing_links)


def log_error(error_message, log_path, include_traceback=True):
    """Записываем ошибку в лог-файл"""
    if log_path is None:
        print(f"Лог-файл недоступен. Ошибка: {error_message}")
        return

    try:
        with open(log_path, 'a', encoding='utf-8') as f:
            f.write(f"\n{'=' * 50}\n")
            f.write(f"Время ошибки: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Ошибка: {error_message}\n")
            if include_traceback:
                f.write(f"Traceback:\n{traceback.format_exc()}")
            f.write(f"{'=' * 50}\n")
        print(f"Ошибка записана в файл: {log_path}")
    except Exception as e:
        print(f"Критическая ошибка при записи в лог-файл: {e}")


def check_dependencies():
    """Проверяем установлены ли все необходимые библиотеки"""
    required_libraries = ['requests', 'beautifulsoup4', 'pandas']
    missing_libraries = []

    for lib in required_libraries:
        try:
            if lib == 'beautifulsoup4':
                __import__('bs4')
            else:
                __import__(lib)
        except ImportError:
            missing_libraries.append(lib)

    try:
        __import__('openpyxl')
    except ImportError:
        print("Библиотека openpyxl не установлена, будет использован CSV")

    return missing_libraries


def install_dependencies(missing_libs, log_path):
    """Устанавливаем отсутствующие библиотеки"""
    for lib in missing_libs:
        try:
            print(f"Установка библиотеки {lib}...")
            import subprocess
            subprocess.check_call([sys.executable, "-m", "pip", "install", lib])
            print(f"Библиотека {lib} успешно установлена")
        except Exception as e:
            error_msg = f"Не удалось установить библиотеку {lib}: {e}"
            print(error_msg)
            log_error(error_msg, log_path)


def get_random_headers():
    """Генерируем случайные заголовки для обхода блокировок"""
    user_agents = [
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/92.0.4515.107 Safari/537.36',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/93.0.4577.63 Safari/537.36',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/94.0.4606.61 Safari/537.36',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:89.0) Gecko/20100101 Firefox/89.0',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:90.0) Gecko/20100101 Firefox/90.0',
        'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
        'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/14.1.1 Safari/605.1.15'
    ]

    return {
        'User-Agent': random.choice(user_agents),
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        'Accept-Language': 'ru-RU,ru;q=0.8,en-US;q=0.5,en;q=0.3',
        'Accept-Encoding': 'gzip, deflate, br',
        'Connection': 'keep-alive',
        'Upgrade-Insecure-Requests': '1',
        'Referer': 'https://www.avito.ru/',
    }


def make_request_with_retry(url, log_path, max_retries=5):
    """Выполняем запрос с повторными попытками и случайными задержками"""
    for attempt in range(max_retries):
        try:
            headers = get_random_headers()

            # Увеличиваем задержки для большего количества запросов
            delay = random.uniform(3, 8)
            print(f"Задержка {delay:.2f} секунд перед запросом...")
            time.sleep(delay)

            response = requests.get(url, headers=headers, timeout=20)

            if response.status_code == 429:
                wait_time = 30 * (attempt + 1)
                print(f"Получен код 429. Ожидаем {wait_time} секунд...")
                time.sleep(wait_time)
                continue

            response.raise_for_status()
            return response

        except requests.exceptions.RequestException as e:
            error_msg = f"Попытка {attempt + 1}/{max_retries} не удалась: {e}"
            print(error_msg)
            log_error(error_msg, log_path)

            if attempt < max_retries - 1:
                wait_time = 15 * (attempt + 1)
                print(f"Ожидаем {wait_time} секунд перед следующей попыткой...")
                time.sleep(wait_time)

    return None


def parse_ad_item(item):
    """Парсим данные из одного блока с объявлением."""
    try:
        title_elem = item.find('a', {'data-marker': 'item-title'})
        title = title_elem.text.strip() if title_elem else 'N/A'
        link = 'https://www.avito.ru' + title_elem.get('href') if title_elem else 'N/A'

        price_elem = item.find('span', {'data-marker': 'item-price'})
        price = price_elem.text.strip().replace('₽', '').replace('\xa0', '').strip() if price_elem else 'N/A'

        meta_elem = item.find('div', class_=re.compile('iva-item-text'))
        meta_text = meta_elem.text.strip() if meta_elem else ''

        area_match = re.search(r'(\d+,?\d*)\s*м²', meta_text)
        area = area_match.group(1) if area_match else 'N/A'

        floor_match = re.search(r'(\d+)/(\d+)\s*эт', meta_text)
        floor = floor_match.group(0) if floor_match else 'N/A'

        address_parts = meta_text.split(',')
        address = address_parts[-1].strip() if address_parts else 'N/A'

        date_elem = item.find('div', class_=re.compile('iva-item-dateInfo'))
        date = date_elem.text.strip() if date_elem else 'N/A'

        return {
            'Title': title,
            'Link': link,
            'Price': price,
            'Area': area,
            'Floor': floor,
            'Address': address,
            'Date': date
        }

    except Exception as e:
        raise Exception(f"Ошибка парсинга объявления: {e}")


def parse_avito():
    """Основная функция парсинга"""
    log_path = setup_logging()
    file_path = get_excel_file_path()

    try:
        print("Проверка зависимостей...")
        missing_libs = check_dependencies()
        if missing_libs:
            print(f"Отсутствуют библиотеки: {missing_libs}")
            log_error(f"Отсутствуют библиотеки: {missing_libs}", log_path, include_traceback=False)
            print("Пытаемся установить...")
            install_dependencies(missing_libs, log_path)
            missing_libs = check_dependencies()
            if missing_libs:
                error_msg = f"Не удалось установить библиотеки: {missing_libs}"
                print(error_msg)
                log_error(error_msg, log_path, include_traceback=False)
                return

        existing_links = load_existing_ads(file_path)

        # Кол-вокатегорий и страниц
        base_urls = [
            # Квартиры долгосрочная аренда
            "https://www.avito.ru/nizhniy_novgorod/kvartiry/sdam/na_dlitelnyy_srok-ASgBAgICAkSSA8gQ8AeQUg?f=ASgBAQECAkkSyA8QyA8UoA4UwA4UAFmWBNgZFoJZ2okWmIEZFoJZ2okWmIEWsIEZFoJZ2okW&user=1",

            # Дома долгосрочная аренда
            "https://www.avito.ru/nizhniy_novgorod/doma_dachi_kottedzhi/sdam/na_dlitelnyy_srok-ASgBAgICAkSSA8gQ8AeQUg?f=ASgBAQECAkkSyA8QyA8UoA4UwA4UAFmWBNgZFoJZ2okWmIEZFoJZ2okWmIEZFoJZ2okW&user=1",

            # Квартирные студии
            "https://www.avito.ru/nizhniy_novgorod/kvartiry/sdam/studiya-ASgBAgICAkSSA8gQ8AeQUg?f=ASgBAQECAkkSyA8QyA8UoA4UwA4UAFmWBNgZFoJZ2okWmIEZFoJZ2okWmIEWsIEZFoJZ2okW&user=1"
        ]

        all_new_ads = []
        total_parsed = 0

        for category_num, base_url in enumerate(base_urls, 1):
            print(f"\n{'=' * 60}")
            print(f"Парсинг категории {category_num}/{len(base_urls)}")
            print(f"{'=' * 60}")

            page = 1
            max_pages = 50
            category_ads = 0

            while page <= max_pages:
                url = f"{base_url}&p={page}"
                print(f"Категория {category_num}, страница {page}: {url}")

                response = make_request_with_retry(url, log_path)

                if response is None:
                    print(f"Не удалось получить данные для страницы {page}, переходим к следующей категории")
                    break

                soup = BeautifulSoup(response.text, 'html.parser')
                ad_items = soup.find_all('div', {'data-marker': 'item'})

                if not ad_items:
                    print(f"На странице {page} объявлений не найдено, завершаем категорию")
                    break

                print(f"Найдено {len(ad_items)} объявлений на странице {page}")

                page_new_ads = 0
                for item in ad_items:
                    try:
                        ad_data = parse_ad_item(item)
                        if ad_data and ad_data['Link'] != 'N/A':
                            if ad_data['Link'] not in existing_links:
                                try:
                                    area_value = float(ad_data['Area'].replace(',', '.'))
                                    if area_value >= 70:
                                        all_new_ads.append(ad_data)
                                        page_new_ads += 1
                                        category_ads += 1
                                        total_parsed += 1
                                        print(
                                            f"✓ [{total_parsed}] НОВОЕ: {ad_data['Title'][:40]}... (площадь: {ad_data['Area']} м²)")
                                    else:
                                        print(f"✗ Пропущено (малая площадь): {ad_data['Area']} м²")
                                except (ValueError, TypeError):
                                    all_new_ads.append(ad_data)
                                    page_new_ads += 1
                                    category_ads += 1
                                    total_parsed += 1
                            else:
                                print(f"○ Уже просмотрено: {ad_data['Title'][:40]}...")
                    except Exception as e:
                        error_msg = f"Ошибка при парсинге объявления: {e}"
                        print(error_msg)
                        log_error(error_msg, log_path)

                print(f"На странице {page} найдено {page_new_ads} новых объявлений")

                next_button = soup.find('a', {'data-marker': 'pagination-next'})
                if not next_button or page_new_ads == 0:
                    print("Достигнута последняя страница категории")
                    break

                page += 1

                # Задержка между страницами для стабильности
                time.sleep(random.uniform(2, 4))

            print(f"В категории {category_num} найдено {category_ads} новых объявлений")

        # Сохраняем результаты
        if all_new_ads:
            existing_links = save_ads_to_excel(all_new_ads, file_path, existing_links)
            success_message = f"Парсинг завершен! Обработано {total_parsed} объявлений, добавлено {len(all_new_ads)} новых. Всего в базе: {len(existing_links)}"
            print(f"\n{'=' * 60}")
            print(success_message)
            print(f"{'=' * 60}")
            log_error(success_message, log_path, include_traceback=False)

            if file_path.endswith('.xlsx'):
                print(f"Данные сохранены в Excel файл: {file_path}")
            else:
                csv_path = file_path.replace('.xlsx', '.csv')
                print(f"Данные сохранены в CSV файл: {csv_path}")
        else:
            message = f"Новых объявлений не найдено. Обработано {total_parsed} объявлений."
            print(message)
            log_error(message, log_path, include_traceback=False)

    except Exception as e:
        error_msg = f"Критическая ошибка в parse_avito: {e}"
        print(error_msg)
        log_error(error_msg, log_path)


def main():
    """Главная функция с глобальной обработкой исключений"""
    try:
        print("=" * 60)
        print("           ЗАПУСК AVITO ПАРСЕРА")
        print("=" * 60)
        print("Парсер будет обрабатывать до 50 страниц в 4 категориях")
        print("Ожидаемое количество объявлений: 200")
        print("Для остановки нажмите Ctrl+C")
        print("=" * 60)

        parse_avito()

        print("\nПрограмма завершена. Нажмите Enter чтобы выйти...")
        input()

    except KeyboardInterrupt:
        print("\nПрограмма прервана пользователем")
        log_path = setup_logging()
        log_error("Программа прервана пользователем (Ctrl+C)", log_path, include_traceback=False)
        print("Нажмите Enter чтобы выйти...")
        input()
    except Exception as e:
        print(f"КРИТИЧЕСКАЯ ОШИБКА: {e}")
        log_path = setup_logging()
        if log_path:
            log_error(f"Критическая ошибка в main: {e}", log_path)
        else:
            print("Не удалось создать лог-файл для записи ошибки!")
        print("Нажмите Enter чтобы выйти...")
        input()


if __name__ == "__main__":
    main()