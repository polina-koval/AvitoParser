import os
import sys
import subprocess
import time

def main():
    try:
        print("Запуск Avito Parser...")
        print("Текущая директория:", os.getcwd())
        
        # Проверка существование BATа
        bat_file = "avito_parser_project/run_parser.bat"
        
        if not os.path.exists(bat_file):
            print(f"Ошибка: Файл {bat_file} не найден!")
            print("Создаем необходимые файлы...")
            create_required_files()
        
        # Запуск BATа
        print(f"Запуск {bat_file}...")
        result = subprocess.run([bat_file], shell=True, capture_output=False, text=True)
        
        if result.returncode != 0:
            print(f"Программа завершилась с кодом: {result.returncode}")
        
    except Exception as e:
        print(f"Произошла ошибка: {e}")
        print("Нажмите Enter для выхода...")
        input()
    
    print("Завершение работы...")
    time.sleep(2)

def create_required_files():
    """Создает необходимые файлы если они отсутствуют"""
    # Создание requirements.txt если его нет(тупо по приколу)
    if not os.path.exists("avito_parser_project/requirements.txt"):
        with open("avito_parser_project/requirements.txt", "w", encoding="utf-8") as f:
            f.write("""requests>=2.31.0
beautifulsoup4>=4.12.0
pandas>=2.0.0
openpyxl>=3.1.0
fake-useragent>=1.4.0
""")
        print("Создан requirements.txt")
    
    # Создание AvitoParser2.0.py если его нет(тупо по приколу)
    if not os.path.exists("avito_parser_project/AvitoParser2.0.py"):
        print("Внимание: Файл AvitoParser2.0.py не найден!")
        print("Убедитесь, что все файлы находятся в одной папке.")

if __name__ == "__main__":
    main()