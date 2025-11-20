import os
import PyInstaller.__main__

def build_exe():
    # Создаем папку для сборки
    if not os.path.exists('dist'):
        os.makedirs('dist')
    
    # Параметры для PyInstaller
    params = [
        'main_launcher.py',
        '--onefile',
        '--name=AvitoParser',
        '--add-data=run_parser.bat;.',
        '--add-data=requirements.txt;.',
        '--add-data=AvitoParser2.0.py;.',
        '--icon=avito.ico',  # опционально, если есть иконка
        '--noconsole'  # убрать консоль (или оставить для отладки)
    ]
    
    print("Сборка EXE файла...")
    PyInstaller.__main__.run(params)
    print("Сборка завершена! EXE файл в папке 'dist'")

if __name__ == "__main__":
    build_exe()