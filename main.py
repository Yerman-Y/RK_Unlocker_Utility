import configparser
import sys
import os
import shutil
from dataclasses import fields
from pathlib import Path
import tkinter as tk
from tkinter import messagebox
import win32file
import win32api
from dbf import Table, DbfError, READ_WRITE
import uuid

# Константы
CONFIG_FILE = 'settings.ini'
BUFFER_SIZE = 65536  # Размер буфера для копирования: 64 KB
VERSION = "1.1.0"

# --- Вспомогательные функции ---

def create_root():
    """Инициализирует и скрывает главное окно Tkinter для messagebox."""
    root = tk.Tk()
    root.withdraw()
    return root


def load_settings():
    """Считывает настройки из settings.ini."""
    config = configparser.ConfigParser()

    # 1. Проверяем существование файла (Графическая ошибка)
    if not Path(CONFIG_FILE).exists():
        messagebox.showerror("Ошибка запуска",
                             f"Файл настроек '{CONFIG_FILE}' не найден. Программа не может запуститься.")
        sys.exit(1)

    # 2. Читаем файл
    try:
        config.read(CONFIG_FILE, encoding='utf-8')
    except configparser.Error as e:
        messagebox.showerror("Ошибка чтения", f"Ошибка при чтении файла '{CONFIG_FILE}': {e}")
        sys.exit(1)

    # 3. Извлекаем и возвращаем параметры (Графическая ошибка)
    try:
        settings = {
            'rk_source_base_path': config.get('PATHS', 'RK_SOURCE_BASE_PATH'),
            'output_path': config.get('PATHS', 'OUTPUT_PATH'),
            # Читаем список файлов
            'files_to_copy': [f.strip() for f in config.get('FILES', 'FILES_TO_COPY').split(',')]
        }
        return settings
    except (configparser.NoSectionError, configparser.NoOptionError) as e:
        messagebox.showerror("Ошибка настроек",
                             f"Ошибка в структуре '{CONFIG_FILE}'. Не найден параметр: {e}. Проверьте правильность.")
        sys.exit(1)


def find_latest_data_folder(base_path: str) -> Path:
    """
    Сканирует базовый путь R-Keeper и находит папку с самой свежей датой.
    """
    base_path_obj = Path(base_path)

    if not base_path_obj.is_dir():
        messagebox.showerror("Ошибка пути", f"Базовый путь R-Keeper не найден: {base_path}. Проверьте settings.ini.")
        sys.exit(1)

    latest_folder_name = None
    for item in base_path_obj.iterdir():
        if item.is_dir() and item.name.isdigit():
            if latest_folder_name is None or item.name > latest_folder_name:
                latest_folder_name = item.name

    if latest_folder_name:
        return base_path_obj / latest_folder_name
    else:
        messagebox.showwarning("Внимание", f"В папке '{base_path}' не найдено папок с данными (формат YYYYMMDD).")
        sys.exit(1)


def copy_unlocked_file(source_path: Path, destination_path: Path):
    """
    Выполняет "теневое" копирование файла, обходя блокировки.
    """
    try:
        source_handle = win32file.CreateFile(
            str(source_path),
            win32file.GENERIC_READ,
            win32file.FILE_SHARE_READ,  # Флаг, разрешающий чтение, даже если файл занят
            None,
            win32file.OPEN_EXISTING,
            0,
            None
        )
    except Exception as e:
        # В этом месте выводим ошибку только в консоль для отладки
        print(f"  !!!ОШИБКА API: Не удалось открыть {source_path.name}. {e}")
        return False

    try:
        with open(destination_path, 'wb') as dest_file:
            while True:
                _, data = win32file.ReadFile(source_handle, BUFFER_SIZE)
                if not data:
                    break
                dest_file.write(data)

        # Убираем console print, т.к. пользователь видит messagebox
        # print(f"  Скопирован файл: {source_path.name}")
        return True

    except Exception as e:
        print(f"  !!!ОШИБКА КОПИРОВАНИЯ: Не удалось скопировать {source_path.name}. {e}")
        return False
    finally:
        win32file.CloseHandle(source_handle)


def remove_file_attributes(file_path: Path):
    """
    Удаляет атрибуты ReadOnly, Hidden и System.
    """
    try:
        attrs = win32api.GetFileAttributes(str(file_path))
        attrs_to_remove = (
                win32file.FILE_ATTRIBUTE_READONLY |
                win32file.FILE_ATTRIBUTE_HIDDEN |
                win32file.FILE_ATTRIBUTE_SYSTEM
        )
        new_attrs = attrs & ~attrs_to_remove
        win32api.SetFileAttributes(str(file_path), new_attrs)
        # Убираем console print
        # print(f"  Атрибуты с файла {file_path.name} очищены.")
    except Exception as e:
        print(f"  !!!ОШИБКА АТРИБУТОВ: Не удалось очистить атрибуты {file_path.name}. {e}")

def convert_dbf_encoding(input_file_path: Path, output_file_path: Path, source_encoding="cp866", target_encoding="cp1251"):

    # print(f"  Начало перекодировки {input_file_path.name}: {source_encoding} -> {target_encoding}")
    try:
        # 1. Открываем исходный файл в кодировке OEM(CP866)
        table = Table(
            filename=str(input_file_path),
            codepage=source_encoding,
        )
        table.open()

        fields_structure = None
        fields_structure = getattr(table, 'fields_defs', None)
        if fields_structure is None:
            fields_structure = getattr(table, 'fields', None)
        if fields_structure is None and hasattr(table, 'structure'):
            fields_structure = table.structure()
        if fields_structure is None:
            raise Exception("Не удалось получить структуру полей (feilds/field_defs/structure) из файла DBF. Версия библиотеки dbf несовместима с форматом файла.")

        #2. Создаем новый DBF-файл для записи в кодировке ANSI(CP1251)
        new_table = Table(
            str(output_file_path),
            fields_structure,
            codepage=target_encoding,
        )

        try:
            new_table.open(mode=READ_WRITE)
        except TypeError:
            new_table.open(READ_WRITE)

        # 3. Переносим записи, выполняя автоматическую перекодировку
        for record in table:
            new_table.append(record)

        #4. Закрываем и сохраняем
        new_table.close()
        table.close()
        # print(f" Перекодировка {input_file_path.name} успешно завершена.")
        return True

    except DbfError as e:
        print(f" !!! Ошибка DBF при перекодировке {input_file_path.name}: {e}")
        return False
    except Exception as e:
        print(f" !!! Непредвиденная ошибка перекодировки {input_file_path.name}: '{type(e).__name__}', Сообщение: {e}")
        return False

def run_connector():
    # Создаем и скрываем Tkinter root
    root = create_root()

    try:
        # 2. Загрузка настроек
        app_settings = load_settings()

        # 3. Поиск актуальной папки
        latest_folder_path = find_latest_data_folder(app_settings['rk_source_base_path'])
        print(f"DEBUG: Исходная папка R-Keeper: {latest_folder_path}")

        # 4. Готовим целевую папку
        output_path_obj = Path(app_settings['output_path'])
        output_path_obj.mkdir(parents=True, exist_ok=True)

        # Создаем временную папку внутри целевой, чтобы избежать проблем с правами
        temp_dir = output_path_obj / 'temp_dbf'
        temp_dir.mkdir(exist_ok=True)

        # 5. Копирование и очистка атрибутов
        files_to_copy = app_settings['files_to_copy']
        copied_count = 0

        # Сканируем папку один раз и создаем карту для поиска без учета регистра
        files_in_source_folder = [f.name for f in latest_folder_path.iterdir() if f.is_file()]
        actual_files_map = {name.lower(): latest_folder_path / name for name in files_in_source_folder}

        print(f"DEBUG: Всего файлов в папке R-Keeper: {len(actual_files_map)}")

        for filename_target in files_to_copy:
            # Имя файла, которое мы ищем (в нижнем регистре)
            target_lower = filename_target.lower()
            print(f"\nDEBUG: *** Обработка: {filename_target} ***")

            # 1. Ищем файл в нашей карте, игнорируя регистр
            if target_lower not in actual_files_map:
                print(f"DEBUG: Файл {filename_target} не найден в источнике. Пропуск.")
                continue  # Файл не найден, пропускаем

            # 2. Файл найден. Получаем его реальный путь (source_file) и задаем целевой путь
            source_file = actual_files_map[target_lower]
            destination_file = output_path_obj / filename_target  # Целевое имя файла всегда должно быть как в settings.ini

            # 2.1 Создаем уникальное имя для временного файла
            temp_filename = f"{uuid.uuid4()}_{filename_target}"
            temp_file = temp_dir / temp_filename

            #2.2 Копируем заблокированный файл в temp (обход блокировки)
            if copy_unlocked_file(source_file, temp_file):
                print("DEBUG: 1. Копирование в TEMP успешно.")

                #2.3 Конвертируем кодировку из temp-файла (OEM) в конечный файл (ANSI)
                if convert_dbf_encoding(temp_file, destination_file, 'cp866', 'cp1251'):
                    remove_file_attributes(destination_file)
                    copied_count += 1
                    print("DEBUG: 2. Перекодировка и очистка атрибутов УСПЕШНА.")
                else:
                    print("DEBUG: 2. ПЕРЕКОДИРОВКА НЕ УДАЛАСЬ (Смотри ошибки выше).")

                #2.4 Удаляем временный файл
                try:
                    os.remove(temp_file)
                except Exception as e:
                    print(f" !!! Ошибка: Не удалось удалить временный файл {temp_file.name}. {e}")
            else:
                print(f"DEBUG: 1. КОПИРОВАНИЕ в TEMP НЕ УДАЛОСЬ (Блокировка или API ошибка).")

        #2.5 Удаляем временную папку после завершения работы
        try:
            shutil.rmtree(temp_dir)
        except Exception as e:
            print(f" !!! Ошибка: Не удалось удалить временную папку {temp_dir.name}. {e}")

        # 6. Успешное завершение: показываем сообщение об успехе
        if copied_count == len(files_to_copy) and copied_count > 0:
            messagebox.showinfo(
                f"Успех! (v{VERSION})",
                f"Копирование завершено успешно!\n"
                f"Скопировано {copied_count} файлов.\n"
                f"Файлы находятся здесь:\n{output_path_obj}"
            )
        elif copied_count > 0:
            messagebox.showwarning(
                "Успех с предупреждением",
                f"Копирование завершено, но скопировано {copied_count} из {len(files_to_copy)} файлов.\n"
                f"Проверьте, есть ли все необходимые файлы в папке R-Keeper."
            )
        else:
            messagebox.showwarning("Внимание",
                                   "Не удалось скопировать ни один файл. Проверьте настройки и наличие файлов в папке R-Keeper.")

    except Exception as e:
        # Критические ошибки уже отловлены в load_settings/find_latest_data_folder
        # Этот блок для непредвиденных ошибок, которые могут возникнуть
        # Во избежание двойных сообщений, оставим здесь только destroy
        pass
    finally:
        root.destroy()


if __name__ == "__main__":
    run_connector()