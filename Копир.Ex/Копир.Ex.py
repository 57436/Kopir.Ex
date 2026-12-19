# -*- coding: cp1251 -*-
import os
from pathlib import Path
from openpyxl import load_workbook
import subprocess

# Изменение цвета окна консоли
os.system('color 1F')  # 1 - синий фон, F - белые буквы

def create_folder_on_desktop(folder_name="Копирка"):
    """Создает указанную папку на рабочем столе, если её нет"""
    # Получаем путь к рабочему столу текущего пользователя
    desktop_path = Path.home() / "Desktop"
    folder_path = desktop_path / folder_name
    
    if not folder_path.exists():
        folder_path.mkdir()
        print(f"Папка {folder_name} создана на рабочем столе.")
    else:
        print(f"Папка {folder_name} уже существует.")
        
    return folder_path


def process_excel_files_in_folder(folder_path):
    """Обрабатывает файлы .xlsx в указанной папке, удаляя формулы и сохраняя новые версии."""
    excel_files = list(folder_path.glob("*.xlsx"))
    
    if len(excel_files) > 0:
        answer = input("\nВы уверены, что хотите обработать файлы? (Да/нет): ").strip().lower()
        if answer != 'да':
            print("Операция отменена. Ничего не изменится.")
            return
        
        for file in excel_files:
            try:
                new_filename = f"{file.stem}_копирка.xlsx"
                new_filepath = folder_path / new_filename
            
                # Обработка документа
                workbook = load_workbook(file, data_only=True)
                workbook.save(new_filepath)
                print(f"Сохранён файл '{new_filename}'")
            except Exception as e:
                print(f"Ошибка обработки файла '{file.name}': {e}")
    else:
        print("Нет файлов .xlsx для обработки.")


def show_folder_in_explorer(folder_path):
    """Открывает заданную папку в окне проводника Windows"""
    subprocess.Popen(['explorer', str(folder_path)])


if __name__ == "__main__":
    # Создаем папку Копирка на рабочем столе
    folder_path = create_folder_on_desktop()
    
    # Открываем папку в проводнике Windows
    show_folder_in_explorer(folder_path)
    
    # Ожидаем подтверждение пользователя
    confirm_answer = input("\nПодтвердите начало обработки файлов (Да/нет): ").strip().lower()
    if confirm_answer == 'да':
        # Запускаем процесс обработки файлов
        process_excel_files_in_folder(folder_path)
    else:
        print("Операция отменена. Вы можете продолжить позже.")