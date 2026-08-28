import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkcalendar import DateEntry
import pandas as pd
from datetime import datetime, timedelta
import chardet
import threading
import logging
import re
from openpyxl import Workbook
import numpy as np
from tkinterdnd2 import DND_FILES, TkinterDnD
import math


# 1️⃣ Загрузка данных
class DataLoader:
    @staticmethod
    def load_file(file_path: str) -> pd.DataFrame:
        """Загрузка CSV/XLSX с автоопределением кодировки"""
        try:
            ext = os.path.splitext(file_path)[1].lower()
            if ext in ['.csv', '.txt']:
                with open(file_path, 'rb') as f:
                    rawdata = f.read(10000)
                    encoding = chardet.detect(rawdata)['encoding']
                df = pd.read_csv(
                    file_path,
                    delimiter=';',
                    encoding=encoding,
                    skipinitialspace=True,
                    quotechar='"',
                    dtype={'Код авторизации': str}  # Важно: читаем как строку!
                )

            elif ext in ['.xlsx', '.xls']:
                df = pd.read_excel(file_path)
            else:
                raise ValueError(f"Неподдерживаемый формат файла: {file_path}")
            return df
        except Exception as e:
            raise ValueError(f"Ошибка загрузки файла {file_path}: {str(e)}")


class DataCleaner:

    @staticmethod
    def unify_datetime(df: pd.DataFrame, date_col: str, time_col: str | None = None) -> pd.Series:

        if time_col and time_col in df.columns:
            return pd.to_datetime(
                df[date_col].astype(str).str.strip() + " " + df[time_col].astype(str).str.strip(),
                dayfirst=True, errors="coerce"
            )
        return pd.to_datetime(df[date_col], dayfirst=True, errors="coerce")

    @staticmethod
    def process_bank(df: pd.DataFrame, process_date: str) -> tuple[pd.DataFrame, pd.DataFrame]:
        df.columns = df.columns.str.replace('\ufeff', '').str.strip()

        required_cols = {
            'Дата и время транзакции': 'Дата операции',  # <-- новый вариант
            'Дата операции': 'Дата операции',
            'Время операции': 'Время операции',
            'Номер карты': 'Номер карты',
            'PAN маскированный': 'Номер карты',
            'Сумма операции (руб)': 'Сумма операции',
            'Сумма': 'Сумма операции',
            'Код авторизации': 'Код авторизации',
            'RRN': 'RRN'
        }

        df = df.rename(columns=required_cols, errors='ignore').copy()

        # если есть отдельное время — склеиваем, иначе парсим одну колонку
        time_col = 'Время операции' if 'Время операции' in df.columns else None
        df['Дата операции'] = DataCleaner.unify_datetime(df, 'Дата операции', time_col)

        start_date = datetime.strptime(process_date, '%d.%m.%Y')
        start_time = start_date.replace(hour=5, minute=0, second=0)
        end_time = (start_date + timedelta(days=1)).replace(hour=4, minute=59, second=59)

        mask = (df['Дата операции'] >= start_time) & (df['Дата операции'] <= end_time)
        filtered = df[mask].copy()
        excluded = df[~mask].copy()

        filtered['Сумма операции'] = (
            filtered['Сумма операции']
            .astype(str).str.replace(',', '.')
            .replace('[^0-9.-]', '', regex=True)
            .replace('', '0').astype(float)
        )
        filtered['Последние 4 цифры'] = (
            filtered['Номер карты'].astype(str).str.replace(r'\D', '', regex=True).str[-4:].replace('', pd.NA)
        )
        filtered['КА_norm'] = filtered['Код авторизации']

        return filtered, excluded

    @staticmethod
    def process_cod(df: pd.DataFrame, process_date: str, file_type) -> tuple[pd.DataFrame, pd.DataFrame]:
        df.columns = df.columns.str.replace('\ufeff', '').str.strip()

        # Обязательные колонки
        required_cols = {
            'Дата и время транзакции': 'Дата операции',
            'Маскированный PAN': 'Номер карты',
            'Стоимость товара': 'Сумма операции',
            'Код авторизации': 'Код авторизации',
            'ARN\RRN': 'RRN'
        }

        # Необязательные колонки
        optional_cols = {
            'Срыв записи': 'Срыв записи'
        }

        # Проверяем только обязательные колонки
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            raise ValueError(f"Отсутствуют обязательные колонки: {', '.join(missing_cols)}")

        # Переименовываем обязательные колонки
        df = df.rename(columns=required_cols, errors='ignore').copy()

        # Переименовываем необязательные колонки (если они есть)
        df = df.rename(columns=optional_cols, errors='ignore').copy()

        # ЦОД всегда в одной колонке, но на всякий случай через ту же функцию
        df['Дата операции'] = DataCleaner.unify_datetime(df, 'Дата операции')

        start_date = datetime.strptime(process_date, '%d.%m.%Y')
        start_time = start_date.replace(hour=5, minute=0, second=0)
        end_time = (start_date + timedelta(days=1)).replace(hour=4, minute=59, second=59)

        mask = (df['Дата операции'] >= start_time) & (df['Дата операции'] <= end_time)
        filtered = df[mask].copy()

        filtered['Сумма операции'] = (
            filtered['Сумма операции']
            .astype(str).str.replace(',', '.')
            .replace('[^0-9.-]', '', regex=True)
            .replace('', '0').astype(float)
        )
        filtered['Последние 4 цифры'] = (
            filtered['Номер карты'].astype(str).str.replace(r'\D', '', regex=True).str[-4:].replace('', pd.NA)
        )
        filtered['КА_norm'] = filtered['Код авторизации']

        # Выделяем строки с срывом записи (НО НЕ УДАЛЯЕМ ИЗ ОСНОВНОГО DF)
        if 'Срыв записи' in filtered.columns:
            # Приводим к строке и проверяем на "Да" в любом регистре
            recording_failures = filtered[
                filtered['Срыв записи'].astype(str).str.strip().str.lower() == 'да'
                ].copy()
        else:
            recording_failures = pd.DataFrame()

        missing_ka = filtered[filtered['КА_norm'].isna()].copy()

        # Возвращаем три DataFrame: основной (ВКЛЮЧАЯ срывы записи), срывы записи, отсутствующие КА
        return filtered, recording_failures, missing_ka


# 3️⃣ Сверка
class ReconciliationEngine:
    EPS = 0.01
    USER_CANCEL_WINDOW_SEC = 600

    def normalize(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
        """Нормализация КА, номера карты и создание составных ключей"""

        def normalize_ka(val) -> str:
            if pd.isna(val):
                return ""
            s = str(val).strip().replace(",", ".")  # 3,01E+05 → 3.01E+05

            # Проверяем, содержит ли строка экспоненциальную форму (E или e)
            has_exponent = 'E' in s.upper() or 'E+' in s.upper() or 'E-' in s.upper()

            try:
                f = float(s)
                if math.isinf(f) or math.isnan(f):
                    return s  # оставляем как есть

                # Если число в экспоненциальной форме, округляем до трёх значащих цифр
                if has_exponent:
                    # Округление до трёх значащих цифр
                    if f == 0:
                        normalized_value = "0"
                    else:
                        # Определяем порядок числа
                        magnitude = math.floor(math.log10(abs(f)))
                        # Округляем до трёх значащих цифр
                        rounded = round(f / (10 ** (magnitude - 2))) * (10 ** (magnitude - 2))
                        normalized_value = str(int(round(rounded)))
                else:
                    # Для обычных чисел просто преобразуем в целое
                    normalized_value = str(int(round(f)))

                return normalized_value.zfill(6)  # Дополняем до 6 цифр

            except (ValueError, OverflowError):
                pass

            # Если не удалось преобразовать в число, но это строка из цифр - тоже дополняем
            if s.replace(".", "").replace("E", "").replace("e", "").replace("+", "").replace("-", "").isdigit():
                try:
                    # Пытаемся извлечь числовую часть и нормализовать
                    numeric_part = re.findall(r'\d+', s)[0]  # берем первую последовательность цифр
                    return numeric_part.zfill(6)  # Дополняем до 6 цифр
                except (IndexError, ValueError):
                    pass

            return s  # оставляем как есть (буквы+цифры или другие символы)

        # Создаем составной ключ для точного сопоставления
        for df_name, df in [('bank_df', bank_df), ('cod_df', cod_df)]:
            df['КА_norm'] = df['Код авторизации'].apply(normalize_ka)

            if 'Номер карты' in df.columns:
                df['Последние 4 цифры'] = (
                    df['Номер карты'].astype(str).str.replace(r'\D', '', regex=True).str[-4:]
                )

            df['Последние 4 цифры'] = df['Последние 4 цифры'].astype(str).str.strip()

            # Старый ключ (для обратной совместимости)
            df['Key'] = df['КА_norm'].fillna('') + '_' + df['Последние 4 цифры'].fillna('')

            # Новый составной ключ для точного сопоставления
            if 'RRN' in df.columns and 'POS-терминал' in df.columns:
                df['Composite_Key'] = (
                        df['RRN'].astype(str).str.strip() + '_' +
                        df['POS-терминал'].astype(str).str.strip()
                )

            # Добавим дополнительную проверку на случай других вариантов названия
            elif 'RRN' in df.columns and 'Номер банковского терминала' in df.columns:
                df['Composite_Key'] = (
                        df['RRN'].astype(str).str.strip() + '_' +
                        df['Номер банковского терминала'].astype(str).str.strip()
                )

        return bank_df, cod_df

    @staticmethod
    def cleanup(dfs: list[pd.DataFrame], cols: list[str]):
        """Удаление временных колонок"""
        for d in dfs:
            for c in cols:
                if c in d.columns:
                    d.drop(columns=[c], inplace=True)

    @staticmethod
    def get_discrepancies(bank_df: pd.DataFrame, cod_df: pd.DataFrame, remaining_df: pd.DataFrame) -> pd.DataFrame:
        """Подсчёт расхождений по суммам между банком и ЦОД"""
        bank_sum = remaining_df.groupby('Последние 4 цифры')['Сумма операции'].sum()
        cod_sum = cod_df.groupby('Последние 4 цифры')['Сумма операции'].sum()
        sums = pd.concat([bank_sum, cod_sum], axis=1, keys=['sum_bank', 'sum_cod']).fillna(0)
        sums['diff'] = sums['sum_bank'] - sums['sum_cod']
        discrepant_cards = sums.index[sums['diff'].abs() > ReconciliationEngine.EPS]
        return remaining_df[remaining_df['Последние 4 цифры'].isin(discrepant_cards)].copy()

    @staticmethod
    def detect_user_cancels(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> pd.DataFrame:
        """Отмена пользователем: отрицательная сумма в банке и нет соответствующей положительной транзакции в ЦОД"""
        if bank_df.empty:
            return pd.DataFrame()

        bank_df, cod_df = ReconciliationEngine.normalize(bank_df.copy(), cod_df.copy())

        pos_keys = set(bank_df.loc[bank_df['Сумма операции'] > 0, 'Key'])
        mask_uc = (bank_df['КА_norm'].notna()) & (bank_df['Сумма операции'] < 0) & (
            ~bank_df['Key'].isin(cod_df['Key'])
        )

        final_uc = bank_df[mask_uc & (~bank_df['Key'].isin(pos_keys))].copy()

        return final_uc

    @staticmethod
    def remove_autocancels_with_discrepancies(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:

        if bank_df.empty:
            return bank_df.copy(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

        # 1️⃣ Нормализация и округление
        bank_df, cod_df = ReconciliationEngine.normalize(bank_df.copy(), cod_df.copy())
        bank_df['Сумма_round'] = bank_df['Сумма операции'].round(2)
        cod_df['Сумма_round'] = cod_df['Сумма операции'].round(2)

        group_cols = ['КА_norm', 'Последние 4 цифры']
        cancel_idx = pd.Index([])
        original_cod_idx = pd.Index([])

        # --- A. Поиск через колонку "Тип операции" ---
        if 'Тип операции' in bank_df.columns:
            mask_cancel = bank_df['Тип операции'].astype(str).str.lower().str.strip() == 'отмена'
            cancels = bank_df[mask_cancel].copy()

            if not cancels.empty:
                # Берём только те, которые есть в ЦОД
                cancels_in_cod = pd.merge(
                    cancels,
                    cod_df[group_cols + ['Сумма_round']],
                    on=group_cols + ['Сумма_round'],
                    how='inner'
                )
                cancel_idx = cancel_idx.union(cancels_in_cod.index)

                # Находим соответствующие продажи для этих отмен
                for _, row in cancels_in_cod.iterrows():
                    sales = bank_df[
                        (bank_df['Последние 4 цифры'] == row['Последние 4 цифры']) &
                        (bank_df['КА_norm'] == row['КА_norm']) &
                        (np.abs(bank_df['Сумма_round']) == abs(row['Сумма_round'])) &
                        (~mask_cancel)
                        ]
                    cancel_idx = cancel_idx.union(sales.index)

        # --- B. Поиск по суммам (если нет колонки "Тип операции") ---
        if cancel_idx.empty:
            # Суммы банка и ЦОД по ключу
            bank_sum = bank_df.groupby(group_cols)['Сумма_round'].sum().reset_index()
            cod_sum = cod_df.groupby(group_cols)['Сумма_round'].sum().reset_index().rename(
                columns={'Сумма_round': 'cod_sum'})

            # Группы банка с суммой ~0
            bank_sum['is_zero'] = np.isclose(bank_sum['Сумма_round'], 0, atol=ReconciliationEngine.EPS)

            merged = bank_sum.merge(cod_sum, on=group_cols, how='left').fillna(0)

            # Положительная часть банка
            pos_sum = (
                bank_df[bank_df['Сумма_round'] > 0]
                .groupby(group_cols)['Сумма_round'].sum()
                .reset_index()
                .rename(columns={'Сумма_round': 'pos_sum'})
            )
            merged = merged.merge(pos_sum, on=group_cols, how='left').fillna(0)

            # Валидные автоотмены: сумма банка ~0 и положительная часть ~ сумма в ЦОД
            merged['valid'] = merged['is_zero'] & np.isclose(merged['pos_sum'], merged['cod_sum'],
                                                             atol=ReconciliationEngine.EPS)
            valid_keys = merged.loc[merged['valid'], group_cols]

            mask_autocancel = bank_df.set_index(group_cols).index.isin(valid_keys.set_index(group_cols).index)
            cancel_idx = cancel_idx.union(bank_df[mask_autocancel].index)

        # --- Поиск оригинальных записей в ЦОД для найденных автоотмен ---
        if not cancel_idx.empty:
            # Получаем ключи автоотмен
            autocancel_keys = bank_df.loc[cancel_idx, group_cols].drop_duplicates()

            # Ищем соответствующие записи в ЦОД
            for _, key_row in autocancel_keys.iterrows():
                matching_cod = cod_df[
                    (cod_df['КА_norm'] == key_row['КА_norm']) &
                    (cod_df['Последние 4 цифры'] == key_row['Последние 4 цифры'])
                    ]
                original_cod_idx = original_cod_idx.union(matching_cod.index)

        # --- Формирование выходов ---
        autocancel_df = bank_df.loc[cancel_idx].copy() if not cancel_idx.empty else pd.DataFrame(
            columns=bank_df.columns)

        # Оригинальные записи из ЦОД
        original_cod_df = cod_df.loc[original_cod_idx].copy() if not original_cod_idx.empty else pd.DataFrame(
            columns=cod_df.columns)

        remaining_df = bank_df.drop(cancel_idx, errors='ignore') if not cancel_idx.empty else bank_df.copy()
        bank_discrepancies = ReconciliationEngine.get_discrepancies(bank_df, cod_df, remaining_df)

        ReconciliationEngine.cleanup([autocancel_df, remaining_df, bank_discrepancies, original_cod_df],
                                     ['Сумма_round'])

        return remaining_df, autocancel_df, bank_discrepancies, original_cod_df

    @staticmethod
    def find_simple_cancels(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
        """
        Простая отмена:
          1. Пары Продажа+Отмена в банке, которых нет в ЦОД
          2. Явные строки с Тип операции = 'Отмена' (и их продажи, если есть)
        """
        if bank_df.empty:
            return bank_df.copy(), pd.DataFrame(), pd.DataFrame()

        bank_df, cod_df = ReconciliationEngine.normalize(bank_df.copy(), cod_df.copy())

        bank_df['__abs'] = bank_df['Сумма операции'].abs().round(2)
        bank_df['__sign'] = (bank_df['Сумма операции'] >= 0).astype(int)

        cancel_idx = pd.Index([])

        # --- 1. Поиск по колонке "Тип операции" ---
        if 'Тип операции' in bank_df.columns:
            mask_cancel = bank_df['Тип операции'].astype(str).str.lower().str.strip() == 'отмена'
            cancels = bank_df[mask_cancel].copy()

            if not cancels.empty:
                # Для каждой отмены ищем продажу (та же карта, сумма, КА)
                merged = pd.merge(
                    cancels[['Последние 4 цифры', 'Код авторизации', '__abs']],
                    bank_df[['Последние 4 цифры', 'Код авторизации', '__abs']],
                    on=['Последние 4 цифры', 'Код авторизации', '__abs'],
                    how='left',
                    suffixes=('_cancel', '_all')
                )
                # Индексы найденных отмен
                cancel_idx = cancel_idx.union(cancels.index)
                # Индексы соответствующих продаж
                for _, row in cancels.iterrows():
                    same = bank_df[
                        (bank_df['Последние 4 цифры'] == row['Последние 4 цифры']) &
                        (bank_df['Код авторизации'] == row['Код авторизации']) &
                        (bank_df['__abs'] == row['__abs']) &
                        (~mask_cancel)  # именно продажа
                        ]
                    cancel_idx = cancel_idx.union(same.index)

        # --- 2. Поиск по парам +/- (как раньше) ---
        pos = bank_df[bank_df['__sign'] == 1][['Последние 4 цифры', 'Код авторизации', '__abs']].copy()
        neg = bank_df[bank_df['__sign'] == 0][['Последние 4 цифры', 'Код авторизации', '__abs']].copy()
        pos['orig_index'] = pos.index
        neg['orig_index'] = neg.index
        pos['pair_id'] = pos.groupby(['Последние 4 цифры', 'Код авторизации', '__abs']).cumcount()
        neg['pair_id'] = neg.groupby(['Последние 4 цифры', 'Код авторизации', '__abs']).cumcount()

        pairs = pd.merge(pos, neg, on=['Последние 4 цифры', 'Код авторизации', '__abs', 'pair_id'],
                         suffixes=('_pos', '_neg'))

        cod_pos = cod_df[cod_df['Сумма операции'] > 0].copy()
        cod_pos['Сумма операции'] = cod_pos['Сумма операции'].round(2)
        cod_pos['key'] = cod_pos['Последние 4 цифры'] + '|' + cod_pos['Код авторизации'] + '|' + cod_pos[
            'Сумма операции'].astype(str)

        pairs['key'] = pairs['Последние 4 цифры'] + '|' + pairs['Код авторизации'] + '|' + pairs['__abs'].astype(str)
        cancel_pairs = pairs[~pairs['key'].isin(cod_pos['key'])]

        if not cancel_pairs.empty:
            cancel_idx = cancel_idx.union(cancel_pairs['orig_index_pos']).union(cancel_pairs['orig_index_neg'])

        # --- 3. Формирование выходов ---
        cancel_df = bank_df.loc[cancel_idx].copy() if not cancel_idx.empty else pd.DataFrame(columns=bank_df.columns)

        remaining_df = bank_df.drop(cancel_idx, errors='ignore') if not cancel_idx.empty else bank_df.copy()
        bank_discrepancies = ReconciliationEngine.get_discrepancies(bank_df, cod_df, remaining_df)

        ReconciliationEngine.cleanup([cancel_df, remaining_df, bank_discrepancies], ['__abs', '__sign', 'pair_id'])
        return remaining_df, cancel_df, bank_discrepancies

    @staticmethod
    def bank_only_discrepancies(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> pd.DataFrame:
        """
        Транзакции, которые есть в банке, но отсутствуют в ЦОД/БТ.
        Находит расхождения по сумме для одинаковых комбинаций (код авторизации + последние 4 цифры карты).
        """
        if bank_df.empty:
            return pd.DataFrame(columns=bank_df.columns.tolist() + ['Тип расхождения', 'Сумма в ЦОД'])

        # Нормализация
        bank_df, cod_df = ReconciliationEngine.normalize(bank_df.copy(), cod_df.copy())

        # Исключаем простые отмены и автоотмены
        remaining_df, _, _, _ = ReconciliationEngine.remove_autocancels_with_discrepancies(bank_df, cod_df)
        remaining_df, _, _ = ReconciliationEngine.find_simple_cancels(remaining_df, cod_df)

        if remaining_df.empty:
            return pd.DataFrame(columns=bank_df.columns.tolist() + ['Тип расхождения', 'Сумма в ЦОД'])

        # Агрегируем суммы по комбинации: код авторизации + последние 4 цифры карты
        bank_agg = remaining_df.groupby(['КА_norm', 'Последние 4 цифры'])['Сумма операции'].sum().reset_index()
        cod_agg = cod_df.groupby(['КА_norm', 'Последние 4 цифры'])['Сумма операции'].sum().reset_index()

        # Объединяем для сравнения сумм
        merged = bank_agg.merge(
            cod_agg,
            on=['КА_norm', 'Последние 4 цифры'],
            how='left',
            suffixes=('_bank', '_cod')
        ).fillna(0)

        # Находим расхождения по сумме
        merged['diff'] = abs(merged['Сумма операции_bank'] - merged['Сумма операции_cod'])
        discrepancies = merged[merged['diff'] > ReconciliationEngine.EPS]

        # Инициализируем пустой DataFrame на случай если discrepancies пустой
        only_in_bank = pd.DataFrame(columns=remaining_df.columns.tolist() + ['Тип расхождения', 'Сумма в ЦОД'])

        # Получаем оригинальные строки из банка для расхождений
        if not discrepancies.empty:
            # Создаем составной ключ для поиска в исходных данных
            discrepancies['composite_key'] = discrepancies['КА_norm'] + '_' + discrepancies['Последние 4 цифры']
            remaining_df['composite_key'] = remaining_df['КА_norm'] + '_' + remaining_df['Последние 4 цифры']

            mask = remaining_df['composite_key'].isin(discrepancies['composite_key'])
            only_in_bank = remaining_df[mask].copy()
            only_in_bank['Тип расхождения'] = 'Расхождение по сумме'

            # Создаем маппинг для сумм ЦОД
            cod_sum_map = cod_agg.set_index(['КА_norm', 'Последние 4 цифры'])['Сумма операции']
            only_in_bank['Сумма в ЦОД'] = only_in_bank.set_index(['КА_norm', 'Последние 4 цифры']).index.map(
                lambda x: cod_sum_map.get(x, 0)
            ).values

            # Удаляем временный ключ
            only_in_bank = only_in_bank.drop('composite_key', axis=1)

        return only_in_bank

    @staticmethod
    def cod_only_discrepancies(bank_df: pd.DataFrame, cod_df: pd.DataFrame) -> pd.DataFrame:
        """
        Транзакции есть в ЦОД/БТ, но нет в банке или есть расхождение по сумме.
        Находит расхождения по сумме для одинаковых комбинаций (код авторизации + последние 4 цифры карты).
        """
        if cod_df.empty:
            return pd.DataFrame(columns=cod_df.columns.tolist() + ['Тип расхождения', 'Сумма в банке'])

        bank_df, cod_df = ReconciliationEngine.normalize(bank_df.copy(), cod_df.copy())

        # Сначала находим автоотмены, чтобы их исключить
        _, _, _, original_cod_df = ReconciliationEngine.remove_autocancels_with_discrepancies(bank_df, cod_df)

        # Получаем ключи автоотмен из ЦОД (по комбинации код авторизации + последние 4 цифры)
        if not original_cod_df.empty:
            autocancel_cod_keys = set(zip(original_cod_df['КА_norm'], original_cod_df['Последние 4 цифры']))
        else:
            autocancel_cod_keys = set()

        # Агрегируем суммы по комбинации: код авторизации + последние 4 цифры карты
        bank_agg = bank_df.groupby(['КА_norm', 'Последние 4 цифры'])['Сумма операции'].sum().reset_index()
        cod_agg = cod_df.groupby(['КА_norm', 'Последние 4 цифры'])['Сумма операции'].sum().reset_index()

        # Объединяем для сравнения сумм (left join с ЦОД)
        merged = cod_agg.merge(
            bank_agg,
            on=['КА_norm', 'Последние 4 цифры'],
            how='left',
            suffixes=('_cod', '_bank')
        ).fillna(0)

        # Находим расхождения по сумме
        merged['diff'] = abs(merged['Сумма операции_cod'] - merged['Сумма операции_bank'])
        discrepancies = merged[merged['diff'] > ReconciliationEngine.EPS]

        # Инициализируем пустой DataFrame на случай если discrepancies пустой
        only_in_cod = pd.DataFrame(columns=cod_df.columns.tolist() + ['Тип расхождения', 'Сумма в банке'])

        # Получаем оригинальные строки из ЦОД для расхождений
        if not discrepancies.empty:
            # Создаем составной ключ для поиска в исходных данных
            discrepancies['composite_key'] = discrepancies['КА_norm'] + '_' + discrepancies['Последние 4 цифры']
            cod_df['composite_key'] = cod_df['КА_norm'] + '_' + cod_df['Последние 4 цифры']

            mask = cod_df['composite_key'].isin(discrepancies['composite_key'])
            only_in_cod = cod_df[mask].copy()

            # ИСКЛЮЧАЕМ строки, которые являются автоотменами
            only_in_cod_keys = set(zip(only_in_cod['КА_norm'], only_in_cod['Последние 4 цифры']))
            autocancel_mask = only_in_cod_keys.intersection(autocancel_cod_keys)

            if autocancel_mask:
                only_in_cod = only_in_cod[
                    ~only_in_cod.set_index(['КА_norm', 'Последние 4 цифры']).index.isin(autocancel_mask)
                ]

            only_in_cod['Тип расхождения'] = 'Расхождение по сумме'

            # Создаем маппинг для сумм банка
            bank_sum_map = bank_agg.set_index(['КА_norm', 'Последние 4 цифры'])['Сумма операции']
            only_in_cod['Сумма в банке'] = only_in_cod.set_index(['КА_norm', 'Последние 4 цифры']).index.map(
                lambda x: bank_sum_map.get(x, 0)
            ).values

            # Удаляем временный ключ
            only_in_cod = only_in_cod.drop('composite_key', axis=1)

        return only_in_cod


# 4️⃣ Генерация отчета
class ReportGenerator:
    @staticmethod
    def save_report(file_path: str, sheets: dict):
        # Фильтруем пустые DataFrame
        sheets = {name: df for name, df in sheets.items() if not df.empty}

        # Если нет листов для сохранения, создаём пустой видимый лист
        if not sheets:
            wb = Workbook()
            ws = wb.active
            ws.title = "Пустой лист"
            ws.sheet_state = 'visible'
            wb.save(file_path)
            print(f"Отчет сохранен (пустой лист): {file_path}")
            return

        # Сохраняем непустые листы через pandas
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            for name, df in sheets.items():
                clean_name = re.sub(r'[:\\/*?\[\]]', '_', name)
                df.to_excel(writer, sheet_name=clean_name, index=False)
        print(f"Отчет сохранен: {file_path}")


# 5️⃣ GUI
class ReconciliationApp(ttk.Frame):
    """Главное окно приложения"""

    def __init__(self, parent):
        super().__init__(parent)
        self.bank_file = None
        self.cod_file = None
        self.process_date = None

        self._setup_ui()
        self._configure_styles()

        # --- Логгер ---
        logging.basicConfig(
            filename=f'log_{datetime.now().strftime("%d.%m.%Y")}.txt',
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger('ReconciliationApp')

        self.log("Приложение готово к работе.")
        self.log("1. Выберите дату обработки.")
        self.log("2. Укажите файлы банка и ЦОД (формат CSV (разделитель — запятая) (*.csv)).")
        self.log("3. Отметьте параметры и нажмите 'Запустить сверку'.")
        self.log("4. После завершения нажмите 'Открыть папку с отчетами', чтобы сразу перейти к результатам.")

    def _setup_ui(self):
        """Создание интерфейса"""
        self.configure(style="TFrame")

        # --- Верхний контейнер ---
        top_frame = ttk.Frame(self)
        top_frame.pack(side=tk.TOP, fill=tk.X, padx=20, pady=(10, 5))

        # --- Заголовок ---
        header = ttk.Label(top_frame, text="СВЕРКА БАНК и ЦОД", style="Header.TLabel")
        header.pack(pady=(5, 10))

        # --- Фрейм выбора файлов и даты ---
        frame_files = ttk.Frame(top_frame, padding=10)
        frame_files.pack(fill=tk.X)

        ttk.Label(frame_files, text="Дата обработки:").grid(row=0, column=0, sticky="w", pady=0)
        self.date_entry = DateEntry(
            frame_files,
            date_pattern='dd.mm.yyyy',
            locale='ru_RU',
            width=38
        )
        self.date_entry.set_date(datetime.today())
        self.date_entry.grid(row=0, column=1, sticky="w", padx=0, pady=5)
        # --- Логирование изменения даты ---
        self.date_entry.bind("<<DateEntrySelected>>", lambda e: self.log(
            f"Выбрана дата обработки: {self.date_entry.get()}"
        ))

        # --- Кнопка выбора файла банка ---
        self.btn_bank = ttk.Button(
            frame_files,
            text="Выбрать файл БАНКА",
            command=self.select_bank
        )
        self.btn_bank.grid(row=1, column=0, sticky="ew", padx=(0, 10), pady=5)
        self.bank_label = ttk.Label(
            frame_files,
            text="Файл банка не выбран (перетащите сюда)",
            anchor="w",
            relief="solid",
            borderwidth=1
        )
        self.bank_label.grid(row=1, column=1, sticky="ew", pady=5)

        # --- Кнопка выбора файла ЦОД ---
        self.btn_cod = ttk.Button(
            frame_files,
            text="Выбрать файл ЦОД",
            command=self.select_cod
        )
        self.btn_cod.grid(row=2, column=0, sticky="ew", padx=(0, 10), pady=5)
        self.cod_label = ttk.Label(
            frame_files,
            text="Файл ЦОД не выбран (перетащите сюда)",
            anchor="w",
            relief="solid",
            borderwidth=1
        )
        self.cod_label.grid(row=2, column=1, sticky="ew", pady=5)

        frame_files.columnconfigure(1, weight=1)

        # --- Чекбоксы ---
        self.check_vars = {
            'Автоотмена': tk.BooleanVar(value=True),
            'Есть в банке, нет в ЦОД': tk.BooleanVar(value=True),
            'Есть в ЦОД, нет в банке': tk.BooleanVar(value=True),
            'ЦОД без КА': tk.BooleanVar(value=True),
            'Срыв записи': tk.BooleanVar(value=True)
        }

        def log_checkbox(name, var):
            self.log(f"Параметр '{name}' выбран: {var.get()}")

        # Вешаем trace на все чекбоксы
        for name, var in self.check_vars.items():
            var.trace_add("write", lambda *_, n=name, v=var: log_checkbox(n, v))

        frame_checks = ttk.LabelFrame(top_frame, text="Выберите параметры сверки:", padding=0)
        frame_checks.pack(fill='x', expand=True, padx=10, pady=5)

        # Задаем количество колонок
        num_cols = 3

        # Настройка веса колонок для равномерного растяжения
        for i in range(num_cols):
            frame_checks.columnconfigure(i, weight=1)

        row, col = 0, 0
        for name, var in self.check_vars.items():
            cb = ttk.Checkbutton(frame_checks, text=name, variable=var)
            cb.grid(row=row, column=col, sticky='ew', padx=0, pady=0)  # растягиваем по ширине
            col += 1
            if col >= num_cols:
                col = 0
                row += 1

        # --- Кнопки ---
        frame_buttons = ttk.Frame(top_frame, padding=10)
        frame_buttons.pack(fill=tk.X, pady=(0, 0))

        # Ширина кнопок в символах
        btn_width = 25

        self.run_button = ttk.Button(
            frame_buttons,
            text="Запустить сверку",
            command=self.run_reconciliation,
            width=btn_width
        )
        self.run_button.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 5), ipadx=0, ipady=5)

        self.open_folder_button = ttk.Button(
            frame_buttons,
            text="Открыть папку с отчетами",
            command=self.open_report_folder,
            width=btn_width
        )
        self.open_folder_button.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(5, 0), ipadx=0, ipady=5)

        # --- Прогресс ---
        self.progress_label = ttk.Label(top_frame, text="")
        self.progress_label.pack(fill="x", padx=10, pady=(0, 0))  # растягивается по ширине

        self.progressbar = ttk.Progressbar(top_frame, orient=tk.HORIZONTAL, mode='determinate')
        self.progressbar.pack(fill="x", padx=10, pady=(0, 0))  # тянется по ширине

        # --- Лог (теперь растягивается) ---
        log_frame = ttk.Frame(self, padding=2, relief="sunken")
        log_frame.pack(side=tk.BOTTOM, fill=tk.BOTH, expand=True, padx=30, pady=(0, 0))

        self.log_text = tk.Text(
            log_frame,
            width=90,
            height=18,
            font=("Consolas", 10),
            state=tk.DISABLED,
            wrap=tk.WORD
        )
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def _configure_styles(self):
        """Стили интерфейса"""
        style = ttk.Style(self)
        style.theme_use('clam')
        style.configure("TButton", font=("Segoe UI", 11))
        style.configure("TLabel", font=("Segoe UI", 10))
        style.configure("Header.TLabel", font=("Segoe UI", 16, "bold"))

    def on_drop_bank(self, event):
        """Обработка перетаскивания файла банка"""
        file_path = event.data.strip('{}')
        self.bank_file = file_path
        self.bank_label.config(text=os.path.basename(file_path))
        self.log(f"Файл банка добавлен через Drag&Drop: {file_path}")

    def on_drop_cod(self, event):
        """Обработка перетаскивания файла ЦОД"""
        file_path = event.data.strip('{}')
        self.cod_file = file_path
        self.cod_label.config(text=os.path.basename(file_path))
        self.log(f"Файл ЦОД добавлен через Drag&Drop: {file_path}")

    # ===== Методы =====
    def log(self, msg: str, level='info'):
        now = datetime.now().strftime("%H:%M:%S")
        log_msg = f"[{now}] {msg}"
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, log_msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.update_idletasks()

        if level == 'info':
            self.logger.info(msg)
        elif level == 'error':
            self.logger.error(msg)

    def select_bank(self):
        """Выбор файла банка"""
        path = filedialog.askopenfilename(
            title="Выберите файл банка",
            filetypes=[("Excel/CSV files", "*.xlsx *.xls *.csv *.txt"), ("Все файлы", "*.*")]
        )
        if path:
            self.bank_file = path
            self.bank_label.config(text=os.path.basename(path))
            self.log(f"Выбран файл банка: {path}")

    def select_cod(self):
        """Выбор файла ЦОД"""
        path = filedialog.askopenfilename(
            title="Выберите файл ЦОД",
            filetypes=[("Excel/CSV files", "*.xlsx *.xls *.csv *.txt"), ("Все файлы", "*.*")]
        )
        if path:
            self.cod_file = path
            self.cod_label.config(text=os.path.basename(path))
            self.log(f"Выбран файл ЦОД: {path}")

    def open_report_folder(self):
        if self.bank_file:
            os.startfile(os.path.dirname(self.bank_file))

    def run_reconciliation(self):
        # Блокируем кнопку перед запуском
        self.run_button.config(state=tk.DISABLED)
        threading.Thread(target=self._reconciliation_thread, daemon=True).start()

    def _reconciliation_thread(self):
        total_steps = 6
        step = 0
        self.log("Начинаем сверку...")
        try:
            # --- Проверяем, что файлы выбраны ---
            if not self.bank_file:
                raise ValueError("Не выбран файл банка")
            if not self.cod_file:
                raise ValueError("Не выбран файл ЦОД")

            # --- Загрузка файлов ---
            bank_df = DataLoader.load_file(self.bank_file)
            self.log(f"Загружен файл банка: {len(bank_df)} строк")
            cod_df = DataLoader.load_file(self.cod_file)
            self.log(f"Загружен файл ЦОД: {len(cod_df)} строк")
            step += 1
            self.update_progress(step, total_steps)

            # --- Обработка банка ---
            bank_df, bank_excluded = DataCleaner.process_bank(bank_df, self.date_entry.get())
            self.log(f"Обработан банк: {len(bank_df)} строк, исключено {len(bank_excluded)}")

            # --- Обработка ЦОД ---
            cod_df, recording_failures, cod_missing_ka = DataCleaner.process_cod(cod_df, self.date_entry.get(), "ЦОД")
            self.log(f"Обработан ЦОД: {len(cod_df)} строк, без КА: {len(cod_missing_ka)}")

            step += 1
            self.update_progress(step, total_steps)

            # --- Создание отчёта по выбранным чекбоксам ---
            sheets = {}

            # Собираем все расхождения для проверки срывов записи
            discrepancy_keys = set()

            # ОБРАБОТКА РАСХОЖДЕНИЙ И СОБИРАЕМ КЛЮЧИ
            if self.check_vars['Есть в банке, нет в ЦОД'].get():
                bank_only = ReconciliationEngine.bank_only_discrepancies(bank_df, cod_df)
                self.log(f"Есть в банке, нет в ЦОД: {len(bank_only)}")
                sheets['Есть в банке, нет в ЦОД'] = bank_only if not bank_only.empty else pd.DataFrame()
                # Собираем ключи расхождений
                if not bank_only.empty and 'Composite_Key' in bank_only.columns:
                    discrepancy_keys.update(bank_only['Composite_Key'].dropna())

            if self.check_vars['Есть в ЦОД, нет в банке'].get():
                cod_only = ReconciliationEngine.cod_only_discrepancies(bank_df, cod_df)
                self.log(f"Есть в ЦОД, нет в банке: {len(cod_only)}")
                sheets['Есть в ЦОД, нет в банке'] = cod_only if not cod_only.empty else pd.DataFrame()
                # Собираем ключи расхождений
                if not cod_only.empty and 'Composite_Key' in cod_only.columns:
                    discrepancy_keys.update(cod_only['Composite_Key'].dropna())

            # ТЕПЕРЬ ДОБАВЛЯЕМ ТОЛЬКО ТЕ СРЫВЫ ЗАПИСИ, КОТОРЫЕ ЕСТЬ В РАСХОЖДЕНИЯХ
            if self.check_vars['Срыв записи'].get() and not recording_failures.empty:
                # Создаем Composite_Key для строк с срывом записи (аналогично тому как в ReconciliationEngine)
                recording_failures_with_key = recording_failures.copy()
                recording_failures_with_key['Composite_Key'] = (
                        recording_failures_with_key['RRN'].astype(str).str.strip() + '_' +
                        recording_failures_with_key['Номер банковского терминала'].astype(str).str.strip()
                )

                # Фильтруем - оставляем только те срывы записи, которые есть в расхождениях
                relevant_recording_failures = recording_failures_with_key[
                    recording_failures_with_key['Composite_Key'].isin(discrepancy_keys)
                ]

                # Убираем временный столбец перед сохранением
                if 'Composite_Key' in relevant_recording_failures.columns:
                    relevant_recording_failures = relevant_recording_failures.drop('Composite_Key', axis=1)

                sheets['Срыв записи'] = relevant_recording_failures
                self.log(f"Срыв записи (только в расхождениях): {len(relevant_recording_failures)} строк")

            # ДОБАВЛЯЕМ ИСКЛЮЧЕННЫЕ СТРОКИ В ОСНОВНОЙ ОТЧЕТ
            if not bank_excluded.empty:
                sheets['Банк вне даты'] = bank_excluded
                self.log(f"Банк вне даты: {len(bank_excluded)} строк")

            if not cod_missing_ka.empty:
                sheets['ЦОД вне даты / без КА'] = cod_missing_ka
                self.log(f"ЦОД вне даты / без КА: {len(cod_missing_ka)} строк")

            if self.check_vars['Автоотмена'].get():
                _, autocancel_df, _, original_cod_df = ReconciliationEngine.remove_autocancels_with_discrepancies(
                    bank_df, cod_df)
                self.log(f"Автоотмен: {len(autocancel_df)}")
                self.log(f"Оригиналов из ЦОД: {len(original_cod_df)}")
                sheets['Автоотмена из Банка'] = autocancel_df if not autocancel_df.empty else pd.DataFrame()
                if not original_cod_df.empty:
                    sheets['Автоотмена из ЦОД'] = original_cod_df

            if self.check_vars['ЦОД без КА'].get():
                self.log(f"ЦОД без КА: {len(cod_missing_ka)}")
                sheets['ЦОД без КА'] = cod_missing_ka if not cod_missing_ka.empty else pd.DataFrame()

            # --- Сохраняем итоговый отчет ---
            out_file = os.path.join(
                os.path.dirname(self.bank_file),
                f"report_Банк_и_ЦОД_{self.date_entry.get().replace('.', '_')}.xlsx"
            )
            step += 1
            self.update_progress(step, total_steps)

            ReportGenerator.save_report(out_file, sheets)
            self.log(f"Отчет сохранен: {out_file}")
            messagebox.showinfo("Готово", f"Сверка завершена.\nОтчет: {out_file}")
            step += 1
            self.update_progress(step, total_steps)

        except Exception as e:
            self.log(f"Ошибка: {e}", level="error")
            messagebox.showerror("Ошибка", str(e))
        finally:
            self.run_button.config(state=tk.NORMAL)
            self.progressbar.stop()
            self.log("Сверка завершена.")
            step += 1
            self.update_progress(step, total_steps)

    def update_progress(self, step, total_steps):
        """Обновление прогресса с расчётом оставшегося времени"""
        if not hasattr(self, "_start_time"):
            self._start_time = datetime.now()

        progress = int(step / total_steps * 100)
        self.progressbar["value"] = progress

        elapsed = (datetime.now() - self._start_time).total_seconds()
        avg_per_step = elapsed / step if step > 0 else 0
        remaining = int(avg_per_step * (total_steps - step))

        self.progress_label.config(
            text=f"Прогресс: {progress}% — осталось ~{remaining} сек"
        )
        self.update_idletasks()


def main():
    """Точка входа в приложение"""
    root = TkinterDnD.Tk()
    root.title("СВЕРКА БАНК и ЦОД")
    root.geometry("900x700")

    app = ReconciliationApp(root)
    app.pack(fill=tk.BOTH, expand=True)

    root.mainloop()


def build_tab(parent):
    """Создание вкладки приложения"""
    frame = ReconciliationApp(parent)
    frame.pack(fill=tk.BOTH, expand=True)
    return frame


if __name__ == "__main__":
    root = TkinterDnD.Tk()  # ОБЯЗАТЕЛЬНО TkinterDnD
    root.title("Сверка БАНК и ЦОД")
    root.geometry("900x700")

    app = ReconciliationApp(root)
    app.pack(fill=tk.BOTH, expand=True)

    root.mainloop()
