"""
Скрипт для обработки списков экспертов для ДЭ
"""
import string
import re
import datetime

import numpy as np
import pandas as pd
import openpyxl
import time
import os
from difflib import SequenceMatcher
from tkinter import messagebox
from athena_supprot_functions import write_df_aligment_to_excel,del_sheet,write_df_aligment_number_header_to_excel


def find_row_with_familiya(path, sheet_name=None, word='Фамилия', col=1):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active

    for r_idx, row in enumerate(ws.iter_rows(min_col=col, max_col=col, values_only=True), start=1):
        v = row[0]
        if v is not None and word.lower() in str(v).lower():
            wb.close()
            return r_idx

    wb.close()
    return None

def process_number(val):
    if pd.isna(val):
        return val  # Пустые ячейки пропускаем (если их надо ловить как ошибку, обрабатывайте отдельно)

    # 1. Оставляем только цифры
    digits = ''.join(filter(str.isdigit, str(val)))

    # 2. Проверяем длину
    # В РФ номера могут начинаться с 8 или +7 (11 цифр), либо с 9 (10 цифр)
    if len(digits) == 11:
        # Если начинается с 8 или 7, отрезаем первую цифру, оставляя 10
        if digits[0] in ('7', '8'):
            digits = digits[1:]
        else:
            return None  # Ошибка: 11 цифр, но первая не 7 и не 8

    else:
        return None  # Ошибка: не хватает цифр (или их слишком много)

    # 3. Форматируем
    return f"+7 ({digits[0:3]}) {digits[3:6]}-{digits[6:8]}-{digits[8:10]}"


def process_snils(val):
    if pd.isna(val):
        return val  # Пустые ячейки пропускаем (если их надо ловить как ошибку, обрабатывайте отдельно)

    # 1. Оставляем только цифры
    digits = ''.join(filter(str.isdigit, str(val)))

    # 2. Проверяем длину должно быть 11 цифр
    #
    if len(digits) == 11:
        return f"{digits[0:3]}-{digits[3:6]}-{digits[6:9]} {digits[9:11]}"

    else:
        return None  # Ошибка: 11 цифр

def process_inn(val):
    if pd.isna(val):
        return None  # Пустые ячейки пропускаем (если их надо ловить как ошибку, обрабатывайте отдельно)

    # 1. Оставляем только цифры
    digits = ''.join(filter(str.isdigit, str(val)))

    if len(digits) == 10 or len(digits) == 12:
        return digits

    else:
        return None  # Ошибка: не 10 и не 12 цифр


def process_kpp(row:pd.Series):
    inn = row.iloc[0]
    kpp = row.iloc[1]

    # 1. Если ИНН пустой или NaN — ничего не делаем
    if pd.isna(inn):
        return None

    # 2. Приводим ИНН к строке и убираем возможный ".0" (если он был float)
    inn = str(inn).strip()
    if inn.endswith('.0'):
        inn = inn[:-2]

    if len(inn) == 10:
        if pd.isna(kpp):
            return kpp  # Пустые ячейки пропускаем (если их надо ловить как ошибку, обрабатывайте отдельно)

        # 1. Оставляем только цифры
        digits = ''.join(filter(str.isdigit, str(kpp)))
        if len(digits) == 9:

            return digits

        else:
            return None  # Ошибка: не 9 цифр
    elif len(inn) == 12:
        return 'У ИП и самозанятых нет КПП'
    else:
        return None


def create_doc_convert_date(cell):
    """
    Функция для конвертации даты при создании документов
    :param cell:
    :return:
    """
    try:
        string_date = datetime.datetime.strftime(cell, '%d.%m.%Y')
        return string_date
    except ValueError:
        return None
    except TypeError:
        return None


def is_adult(birth_date, age=18):
    today = datetime.date.today()
    years = today.year - birth_date.year
    if (today.month, today.day) < (birth_date.month, birth_date.day):
        years -= 1
    return years >= 18




def convert_to_date(value):
    """
    Функция для конвертации строки в текст
    :param value: значение для конвертации
    :return:
    """
    try:
        date_value = datetime.datetime.strptime(value, '%Y-%m-%d %H:%M:%S')

        if not is_adult(date_value.date(),age=18):
            return None
        return date_value

    except ValueError:
        result = re.search(r'^\d{2}\.\d{2}\.\d{4}$', value)
        if result:
            try:
                temp_date = datetime.datetime.strptime(result.group(0), '%d.%m.%Y')
                if not is_adult(temp_date.date(),age=18):
                    return None
                return temp_date
            except ValueError:
                # для случаев вида 45.09.2007
                return None
        else:
            lst_dig = re.findall(r'\d', value)
            if len(lst_dig) != 8:
                return None
            # делаем строку
            temp_date = f'{lst_dig[0]}{lst_dig[1]}.{lst_dig[2]}{lst_dig[3]}.{lst_dig[4]}{lst_dig[5]}{lst_dig[6]}{lst_dig[7]}'
            try:
                temp_date = datetime.datetime.strptime(temp_date, '%d.%m.%Y')
                if not is_adult(temp_date.date(),age=18):
                    return None
                return temp_date
            except ValueError:
                # для случаев вида 45.09.2007
                return None

    except:
        return None


def normalize_gender(value):
    if pd.isna(value):
        return None

    val_str = str(value).strip().lower()

    if val_str.startswith('м'):
        return 'Мужской'
    elif val_str.startswith('ж'):
        return 'Женский'

    return None  # Если не начинается ни на М, ни на Ж, возвращаем None


def standardize_regions(df, region_col, lst_reg, name_file, error_df, row_num):
    """
    Приводит названия регионов к эталонному списку lst_reg.
    Если совпадение не найдено — ставит None и пишет ошибку в error_df.
    """

    # 1. Подготавливаем эталонный словарь
    # Ключ: очищенная строка (нижний регистр, без лишних символов)
    # Значение: оригинальное название из списка
    clean_dict = {}
    for reg in lst_reg:
        key = re.sub(r'[^а-яёa-z0-9]', '', str(reg).lower())
        clean_dict[key] = reg

    # 2. Функция умного поиска для одной ячейки
    def find_match(val):
        if pd.isna(val):
            return None

        val_str = str(val).strip()
        if not val_str:
            return None

        # 1. Предварительная нормализация "сырых" значений
        val_lower = val_str.lower()

        # Заменяем "город" на "г", "обл" на "область", "р-ка" на "республика" и т.д.
        val_lower = val_lower.replace('город ', 'г. ')
        val_lower = val_lower.replace(' г.', 'г.')  # убирает пробел перед г.
        val_lower = val_lower.replace('гор.', 'г.')
        val_lower = val_lower.replace('обл.', 'область')
        val_lower = val_lower.replace('обл', 'область')
        val_lower = val_lower.replace('р-ка', 'республика')
        val_lower = val_lower.replace('респ.', 'республика')

        # 2. Очистка от мусора
        val_clean = re.sub(r'[^а-яёa-z0-9]', '', val_lower)

        # Попытка 1: Прямое совпадение
        if val_clean in clean_dict:
            return clean_dict[val_clean]

        # Попытка 2: Поиск по вхождению
        matches = []
        for key, original_val in clean_dict.items():
            # Проверка, что это не пустая строка
            if val_clean and key:
                if val_clean in key or key in val_clean:
                    matches.append((len(key), original_val))

        if matches:
            matches.sort(reverse=True)
            return matches[0][1]

        # Попытка 3: Нечеткий поиск (опечатки)
        best_match = None
        best_score = 0.0
        for key, original_val in clean_dict.items():
            score = SequenceMatcher(None, val_clean, key).ratio()
            if score > best_score:
                best_score = score
                best_match = original_val

        if best_score >= 0.80:
            return best_match

        return None

    # 3. Сохраняем оригинал для проверки ошибок и применяем функцию
    original_values = df[region_col].copy()
    df[region_col] = df[region_col].apply(find_match)

    # 4. Ищем ошибки (где было значение, но стало None)
    mask_errors = df[region_col].isna() & original_values.notna()

    # 5. Записываем ошибки в датафрейм
    for idx in df.index[mask_errors]:
        bad_value = original_values.loc[idx]
        if row_num == 1:
            error_msg = f'Строка {idx+2}: не удалось найти подходящий регион для "{bad_value}"'
        else:
            error_msg = f'Строка {idx + row_num + 1}: не удалось найти подходящий регион для "{bad_value}"'

        temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
        error_df = pd.concat([error_df, temp_error_df], ignore_index=True)

    return df, error_df

def cap_after_hyphen(x):
    if not isinstance(x, str):
        return x
    return '-'.join(part.capitalize() for part in x.split('-'))


def check_mixing(value: str):
    """
    Проверяет одно слово на смешение алфавитов.
    Возвращает строку с описанием ошибки или None, если смешения нет.
    """
    if not isinstance(value, str):
        return None

    russian_letters = re.findall(r'[а-яА-ЯёЁ]', value)
    english_letters = re.findall(r'[a-zA-Z]', value)

    if russian_letters and english_letters:
        if len(russian_letters) > len(english_letters):
            return f'в слове "{value}" найдены английские буквы: {", ".join(english_letters)}'
        elif len(russian_letters) < len(english_letters):
            return f'в слове "{value}" найдены русские буквы: {", ".join(russian_letters)}'
        else:
            return f'в слове "{value}" найдены русские буквы: {", ".join(russian_letters)} и английские буквы: {", ".join(english_letters)}'
    return None


def find_mixing_alphabets(cell):
    """
    Проверяет текст на смешение алфавитов.
    Возвращает строку-описание ошибки или None, если всё в порядке / не строка.
    """
    if not isinstance(cell, str):
        return None

    lst_word = re.split(r'\W', cell)
    lst_result = [res for res in (check_mixing(w) for w in lst_word if w) if res]

    if lst_result:
        return f'в тексте "{cell}" найдено смешение русского и английского: {"; ".join(lst_result)}'
    return None

def check_duplicates_in_columns(
    df: pd.DataFrame,
    columns: list[str],
    name_file: str,
    error_df: pd.DataFrame,
    row_num: int = 1,
    count_error: int = 0,
) -> tuple[pd.DataFrame, int]:
    """
    Проверяет указанные колонки на дубликаты значений.

    :param df: датафрейм с данными
    :param columns: список колонок для проверки (например, ['СНИЛС', 'Email', 'Телефон'])
    :param name_file: имя файла для записи в error_df
    :param error_df: общий датафрейм ошибок
    :param row_num: сдвиг для определения номера строки в Excel (как у вас в других проверках)
    :param count_error: текущий счетчик ошибок
    :return: обновлённые (error_df, count_error)
    """
    def normalize_value(col_name: str, val) -> str | None:
        """Приводит значение к каноническому виду для корректного сравнения."""


        s = str(val).strip()
        if not s:
            return None

        # На всякий случай — общая нормализация
        return re.sub(r'\s+', ' ', s).lower()

    for col in columns:
        if col not in df.columns:
            continue  # колонки нет — пропускаем

        # 1. Нормализуем значения
        normalized = df[col].apply(lambda v: normalize_value(col, v))

        # 2. Находим группы дубликатов (игнорируя пустые)
        mask_not_na = normalized.notna()
        valid = normalized[mask_not_na]

        duplicated_values = valid[valid.duplicated(keep=False)]

        # 3. Группируем по нормализованному значению → список исходных индексов
        if duplicated_values.empty:
            continue

        groups = duplicated_values.groupby(duplicated_values).groups  # {norm_value: Index([...])}

        for norm_val, idx_list in groups.items():
            # Excel-номера строк (1-based, с учётом row_num)
            if row_num == 1:
                excel_rows = sorted([idx + 2 for idx in idx_list])
            else:
                excel_rows = sorted([idx + row_num + 1 for idx in idx_list])
            rows_str = ', '.join(map(str, excel_rows))
            original_values = df.loc[idx_list, col].astype(str).tolist()
            orig_str = original_values[0]

            error_msg = (
                f'Строки {rows_str}: дубликат в колонке "{col}" — '
                f'значение "{orig_str}" встречается {len(idx_list)} раз(а)'
            )

            temp_error_df = pd.DataFrame(
                columns=['Файл', 'Ошибка'],
                data=[[name_file, error_msg]]
            )
            error_df = pd.concat([error_df, temp_error_df], ignore_index=True)
            count_error += 1

    return error_df, count_error









def processing_svod_expert_da(data_folder:str,end_folder:str):
    try:
        t = time.localtime()
        current_date = datetime.datetime.now().date()  # Получаем текущую дату
        current_date = time.strftime('%d_%m', t)
        current_time = time.strftime('%H_%M_%S', t)

        check_cols = ['Фамилия', 'Имя',
                      'Отчество (обязательно при наличии)',
                      'СНИЛС', 'Дата рождения',
                      'Пол','Регион проживания','Наименование места работы','ИНН','КПП','Email','Телефон'
                      ]

        main_cols = ['Название файла']
        main_cols.extend(check_cols)
        main_df = pd.DataFrame(columns=main_cols)

        error_df = pd.DataFrame(columns=['Файл', 'Ошибка'])

        for file in os.listdir(data_folder):
            if not file.startswith('~$') and file.endswith('.xlsx'):
                print(file)
                name_file = file.split('.xlsx')[0]
                # Находим строку, где находится значение Фамилия
                row_num = find_row_with_familiya(f'{data_folder}/{file}', word='Фамилия', col=1)
                if row_num is None:
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'],
                                                 data=[[file, f'Первая колонка должна называться Фамилия']])
                    error_df = pd.concat([error_df, temp_error_df])
                    continue

                if row_num == 1:
                    temp_df = pd.read_excel(f'{data_folder}/{file}', dtype=str)
                else:
                    temp_df = pd.read_excel(f'{data_folder}/{file}', dtype=str, skiprows=row_num - 1)

                # Делаем заглавными
                temp_df.columns = [str(c)[:1].upper() + str(c)[1:] for c in temp_df.columns]
                temp_df.columns = [str(col).strip() for col in temp_df.columns]  # очищаем от пробелов
                temp_df.rename(columns={'Отчество': 'Отчество (обязательно при наличии)'}, inplace=True)

                # Проверяем наличие колонок
                diff_cols = set(check_cols).difference(set(temp_df.columns))
                if len(diff_cols) != 0:
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'],
                                                 data=[[file, f'Не найдена колонка {diff_cols}']])
                    error_df = pd.concat([error_df, temp_error_df])
                    continue

                temp_df = temp_df[check_cols]
                temp_df.dropna(inplace=True, how='all')
                if len(temp_df) == 0:
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, f'Пустой файл']])
                    error_df = pd.concat([error_df, temp_error_df])
                    continue

                cols_to_clean = ['Фамилия', 'Имя', 'Наименование места работы', 'Регион проживания', 'Email', 'Телефон','СНИЛС','Дата рождения',
                                 'Пол','ИНН']

                text_cols = ['Фамилия', 'Имя', 'Отчество (обязательно при наличии)', 'Наименование места работы', 'Регион проживания']

                # Только для этих колонок, только для строковых ячеек
                for col in cols_to_clean:
                    if col not in temp_df.columns:
                        continue
                    temp_df[col] = (
                        temp_df[col]
                        .astype('string')  # pd.NA вместо NaN, не 'nan'
                        .str.replace(r'[\s\u200b\ufeff\xa0]+', ' ', regex=True)  # сжать пробелы до одного
                        .str.strip()  # срезать края
                    )
                for col in text_cols:
                    if col not in temp_df.columns:
                        continue
                    temp_df[col] = (
                        temp_df[col]
                        .astype('string')  # pd.NA вместо NaN, не 'nan'
                        .str.strip()  # срезать края
                    )

                # Очищаем от пробельных символов в начале и конце

                if 'Email' in temp_df.columns:
                    temp_df['Email'] = (
                        temp_df['Email']
                        .astype('string')
                        .str.replace(r'\s+', '', regex=True)  # удалить ВСЕ пробелы внутри email
                        .str.strip()
                    )

                # 1. Ищем все незаполненные ячейки в указанных колонках
                # Заменяем пробелы на пустоту только для проверки, чтобы не мутировать сам temp_df
                # .isna() ловит NaN/None, а .str.strip() == '' ловит пустые строки и пробелы
                empty_mask = temp_df[cols_to_clean].isna() | \
                             temp_df[cols_to_clean].astype(str).apply(lambda x: x.str.strip() == '')

                count_error = 0  # счетчик ошибок
                # 2. Проходимся по найденным проблемным ячейкам
                for row_idx, col_name in zip(*empty_mask.values.nonzero()):
                    actual_col_name = cols_to_clean[col_name]

                    # Получаем номер строки как в Excel (учитывая, что индексы в pandas начинаются с 0,
                    # а +2 нужен, если в Excel есть строка-заголовок)
                    if row_num == 1:
                        excel_row = row_idx + 2
                    else:
                        excel_row = row_idx + row_num + 1

                    # Формируем сообщение об ошибке
                    error_msg = f'Незаполненная ячейка в строке {excel_row} (колонка "{actual_col_name}")'
                    count_error += 1

                    # 3. Добавляем в общий DataFrame ошибок (используя ваш стиль)
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)

                if count_error != 0:
                    continue

                # Делаем ФИО с заглавной буквы
                temp_df[['Фамилия','Имя','Отчество (обязательно при наличии)']] = temp_df[['Фамилия','Имя','Отчество (обязательно при наличии)']].apply(lambda col: col.map(cap_after_hyphen))

                # Обрабатываем снилс
                processed_snils = temp_df['СНИЛС'].apply(process_snils)

                mask_errors = processed_snils.isna() & temp_df['СНИЛС'].notna()

                for idx in temp_df.index[mask_errors]:
                    bad_value = temp_df.loc[idx, 'СНИЛС']
                    digits_count = len(''.join(filter(str.isdigit, str(bad_value))))

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректный СНИЛС "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректный СНИЛС "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)

                temp_df['СНИЛС'] = temp_df['СНИЛС'].apply(process_snils)

                # Проверяем и конвертируем даты рождения
                processed_data = temp_df['Дата рождения'].apply(convert_to_date)

                mask_errors = processed_data.isna() & temp_df['Дата рождения'].notna()

                for idx in temp_df.index[mask_errors]:

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректная дата рождения,29 или 30 февраля в невисокосный год, возраст меньше 18 лет. Требуемый формат это ДД.ММ.ГГГГ например 12.05.1983'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректная дата рождения,29 или 30 февраля в невисокосный год, возраст меньше 18 лет. Требуемый формат это ДД.ММ.ГГГГ например 12.05.1983'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


                temp_df['Дата рождения'] = temp_df['Дата рождения'].apply(convert_to_date)
                temp_df['Дата рождения'] = temp_df['Дата рождения'].apply(create_doc_convert_date)

                # проверяем Пол
                processed_sex = temp_df['Пол'].apply(normalize_gender)

                mask_errors = processed_sex.isna() & temp_df['Пол'].notna()
                for idx in temp_df.index[mask_errors]:

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректное значение в колонке Пол. Допустимые значение Мужской, Женский (или их  варианты начинающиеся на М(м) и Ж(ж)'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректное значение в колонке Пол. Допустимые значение Мужской, Женский (или их  варианты начинающиеся на М(м) и Ж(ж)'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


                temp_df['Пол'] = temp_df['Пол'].apply(normalize_gender)


                # Обрабатываем колонку Регион проживания
                lst_reg = ['Республика Адыгея (Адыгея)', 'Республика Башкортостан', 'Республика Бурятия',
                           'Республика Алтай', 'Республика Дагестан', 'Республика Ингушетия',
                           'Кабардино-Балкарская Республика', 'Республика Калмыкия', 'Карачаево-Черкесская Республика',
                           'Республика Карелия', 'Республика Коми', 'Республика Марий Эл',
                           'Республика Мордовия', 'Республика Саха (Якутия)', 'Республика Северная Осетия - Алания',

                           'Республика Татарстан (Татарстан)', 'Республика Тыва', 'Удмуртская Республика',
                           'Республика Хакасия', 'Чеченская Республика', 'Чувашская Республика - Чувашия',
                           'Алтайский край', 'Краснодарский край', 'Красноярский край',
                           'Приморский край', 'Ставропольский край', 'Хабаровский край',
                           'Амурская область', 'Архангельская область', 'Астраханская область',

                           'Белгородская область', 'Брянская область', 'Владимирская область',
                           'Волгоградская область', 'Вологодская область', 'Воронежская область',
                           'Ивановская область', 'Иркутская область', 'Калининградская область',
                           'Калужская область', 'Камчатский край', 'Кемеровская область - Кузбасс',
                           'Кировская область', 'Костромская область', 'Курганская область',

                           'Курская область', 'Ленинградская область', 'Липецкая область',
                           'Магаданская область', 'Московская область', 'Мурманская область',
                           'Нижегородская область', 'Новгородская область', 'Новосибирская область',
                           'Омская область', 'Оренбургская область', 'Орловская область',
                           'Пензенская область', 'Пермский край', 'Псковская область',

                           'Ростовская область', 'Рязанская область', 'Самарская область',
                           'Саратовская область', 'Сахалинская область', 'Свердловская область',
                           'Смоленская область', 'Тамбовская область', 'Тверская область',
                           'Томская область', 'Тульская область', 'Тюменская область',
                           'Ульяновская область', 'Челябинская область', 'Забайкальский край',

                           'Ярославская область', 'г. Москва', 'г. Санкт-Петербург',
                           'Еврейская автономная область', 'Ненецкий автономный округ',
                           'Ханты-Мансийский автономный округ - Югра',
                           'Чукотский автономный округ', 'Ямало-Ненецкий автономный округ', 'Запорожская область',
                           'Республика Крым', 'г. Севастополь', 'Донецкая Народная Республика',
                           'Луганская Народная Республика', 'Херсонская область',
                           'Иные территории, включая город и космодром Байконур',
                           ]

                temp_df, error_df = standardize_regions(df=temp_df,
                    region_col='Регион проживания',
                    lst_reg=lst_reg,
                    name_file=name_file,
                    error_df=error_df,
                    row_num=row_num
                )

                # обрабатываем ИНН

                processed_inn = temp_df['ИНН'].apply(process_inn)

                mask_errors = processed_inn.isna() & temp_df['ИНН'].notna()

                for idx in temp_df.index[mask_errors]:
                    bad_value = temp_df.loc[idx, 'ИНН']
                    digits_count = len(''.join(filter(str.isdigit, str(bad_value))))

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректный ИНН "{bad_value}" (найдено {digits_count} цифр, должно быть 10 или 12 цифр'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректный ИНН "{bad_value}" (найдено {digits_count} цифр, должно быть 10 или 12 цифр'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


                temp_df['ИНН'] = temp_df['ИНН'].apply(process_inn)

                # обрабатываем КПП

                processed_kpp = temp_df[['ИНН','КПП']].apply(process_kpp,axis=1)

                mask_errors = processed_kpp.isna() & temp_df['КПП'].notna()

                for idx in temp_df.index[mask_errors]:
                    bad_value = temp_df.loc[idx, 'КПП']
                    digits_count = len(''.join(filter(str.isdigit, str(bad_value))))

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректный КПП "{bad_value}" (найдено {digits_count} цифр, должно быть 9 цифр для юрлица. В случае ИП или самозанятого самостоятельно удалите значение'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректный КПП "{bad_value}" (найдено {digits_count} цифр, должно быть 9 цифр для юрлица. В случае ИП или самозанятого самостоятельно удалите значение'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


                temp_df['КПП'] = temp_df[['ИНН','КПП']].apply(process_kpp,axis=1)



                # Обрабатываем почту
                is_valid_email = temp_df['Email'].astype('string').str.strip().str.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', na=False)
                mask_errors = ~is_valid_email & temp_df['Email'].notna()

                for idx in temp_df.index[mask_errors]:

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректный email'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректный email'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)


                # Проверяем колонки на смешение русских и английских букв
                for col_name in ['Фамилия', 'Имя', 'Отчество (обязательно при наличии)', 'Наименование места работы','Email']:
                    series = temp_df[col_name]
                    errors_series = series.apply(find_mixing_alphabets)
                    mask_errors = errors_series.notna()
                    for idx in temp_df.index[mask_errors]:
                        if row_num == 1:
                            excel_row = idx + 2
                        else:
                            excel_row = idx + row_num + 1
                        error_msg = f'Строка {excel_row} (колонка "{col_name}"): {errors_series.loc[idx]}'
                        temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                        error_df = pd.concat([error_df, temp_error_df], ignore_index=True)
                        count_error += 1



                # Приводим телефон к формату
                processed_series = temp_df['Телефон'].apply(process_number)

                mask_errors = processed_series.isna() & temp_df['Телефон'].notna()

                for idx in temp_df.index[mask_errors]:
                    bad_value = temp_df.loc[idx, 'Телефон']
                    digits_count = len(''.join(filter(str.isdigit, str(bad_value))))

                    # Формируем ошибку в вашем стиле
                    if row_num == 1:
                        error_msg = f'Строка {idx + 2}: некорректный телефон "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр и начинаться на 7 или 8)'
                    else:
                        error_msg = f'Строка {idx + row_num + 1}: некорректный телефон "{bad_value}" (найдено {digits_count} цифр, должно быть 11 цифр и начинаться на 7 или 8)'
                    count_error += 1
                    temp_error_df = pd.DataFrame(columns=['Файл', 'Ошибка'], data=[[name_file, error_msg]])
                    error_df = pd.concat([error_df, temp_error_df], ignore_index=True)



                temp_df['Телефон'] = temp_df['Телефон'].apply(process_number)

                # Проверяем файл на дубликаты
                error_df, count_error = check_duplicates_in_columns(
                    df=temp_df,
                    columns=['СНИЛС', 'Email', 'Телефон'],
                    name_file=name_file,
                    error_df=error_df,
                    row_num=row_num,
                    count_error=count_error,
                )

                if count_error != 0:
                    continue

                temp_df.insert(0, 'Название файла', name_file)


                main_df = pd.concat([main_df, temp_df])

        svod_main_df = pd.pivot_table(main_df, index='Название файла',
                                      values='Фамилия',
                                      aggfunc='count',
                                      margins_name='Итого', margins=True)

        svod_main_df.columns = ['Количество']

        svod_main_df = svod_main_df.reset_index()

        main_df = main_df.astype(object).where(pd.notna(main_df), None)

        svod__wb = write_df_aligment_to_excel(
            {'Общий список': main_df, 'Свод по количеству': svod_main_df
             }, write_index=False)
        svod__wb = del_sheet(svod__wb, ['Sheet', 'Sheet1', 'Для подсчета'])
        svod__wb.save(f'{end_folder}/Свод Эксперты_{current_time}.xlsx')

        # Находим дубликаты в колонках СНИЛС и Email
        dupl_df_snils = main_df[main_df.duplicated(subset=['СНИЛС'],keep=False)]
        dupl_df_snils = dupl_df_snils.sort_values(by='СНИЛС')
        dupl_df_email = main_df[main_df.duplicated(subset=['Email'],keep=False)]
        dupl_df_email = dupl_df_email.sort_values(by='Email')
        dupl_df_phone = main_df[main_df.duplicated(subset=['Телефон'],keep=False)]
        dupl_df_phone = dupl_df_phone.sort_values(by='Телефон')

        dupl_wb = write_df_aligment_to_excel({'Email':dupl_df_email,'СНИЛС':dupl_df_snils,'Телефон':dupl_df_phone},write_index=False)
        dupl_wb = del_sheet(dupl_wb,['Sheet', 'Sheet1', 'Для подсчета'])
        dupl_wb.save(f'{end_folder}/Дубликаты в своде Э_{current_time}.xlsx')


        svod_error_wb = write_df_aligment_to_excel(
            {'Ошибки': error_df
             }, write_index=False)
        svod_error_wb = del_sheet(svod_error_wb, ['Sheet', 'Sheet1', 'Для подсчета'])
        svod_error_wb.save(f'{end_folder}/Ошибки_{current_time}.xlsx')

        path_svod = f'{end_folder}/По отдельности'
        if not os.path.exists(path_svod):
            os.makedirs(path_svod)

        lst_org = main_df['Название файла'].unique()

        for org in lst_org:
            temp_otd_df = main_df[main_df['Название файла'] == org]

            temp_otd_df = temp_otd_df.drop(columns=['Название файла'])

            svod_temp_wb = write_df_aligment_number_header_to_excel(
                {'Лист1': temp_otd_df}, write_index=False,header=2)
            svod_temp_wb = del_sheet(svod_temp_wb, ['Sheet', 'Sheet1', 'Для подсчета'])
            svod_temp_wb.save(f'{path_svod}/И_{org}.xlsx')

        print(error_df)

    except PermissionError as e:
        messagebox.showerror('Афина',
                             f'Закройте файлы созданные программой')
    except FileNotFoundError as e:
        messagebox.showerror('Афина',
                             f'Не удалось создать файл с названием {e}\n'
                             f'Выберите более короткий путь к конечной папке')
    else:
        messagebox.showinfo('Афина', 'Данные успешно обработаны!')




















if __name__ == '__main__':
    main_data_folder= 'data/Эксперты ДЭ'
    main_end_folder = 'data/Результат ДЭ'

    processing_svod_expert_da(main_data_folder, main_end_folder)