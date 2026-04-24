import pandas as pd
import numpy as np
import asyncio
import time
import os
import glob
from typing import List
import openpyxl
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading


class MedicalDeviceAnalyzer:
    """Класс для анализа данных медицинского оборудования из нескольких Excel файлов."""

    def __init__(self, file_names: List[str] = None, folder_path: str = None) -> None:
        """Инициализация анализатора

        Args:
            file_names: Список путей к Excel файлам
            folder_path: Путь к папке с Excel файлами
        """
        if file_names:
            self.file_names = file_names
        elif folder_path:
            self.file_names = glob.glob(f"{folder_path}/*.xlsx")
            self.file_names.extend(glob.glob(f"{folder_path}/*.xls"))
        else:
            self.file_names = []

        self.df = None
        self.today = pd.Timestamp.now().normalize()
        self.calibration_report = None
        self.pivot_table = None

        self.status_mapping = {
            # Запланировано к установке
            'planned_installation': 'planned_installation',
            'plan': 'planned_installation',
            'planned': 'planned_installation',
            'to_install': 'planned_installation',
            'scheduled_install': 'planned_installation',
            'запланировано': 'planned_installation',

            # Работает
            'operational': 'operational',
            'op': 'operational',
            'ok': 'operational',
            'working': 'operational',
            'работает': 'operational',

            # Запланировано обслуживание
            'maintenance_scheduled': 'maintenance_scheduled',
            'maint_sched': 'maintenance_scheduled',
            'maintenance': 'maintenance_scheduled',
            'maint': 'maintenance_scheduled',
            'scheduled': 'maintenance_scheduled',
            'service_scheduled': 'maintenance_scheduled',
            'обслуживание': 'maintenance_scheduled',

            # Неисправно
            'faulty': 'faulty',
            'broken': 'faulty',
            'error': 'faulty',
            'неисправно': 'faulty',
            'needs_repair': 'faulty'
        }

    def _load_single_file(self, file_path: str) -> pd.DataFrame:
        """Загрузка одного Excel файла (синхронно)"""
        try:
            df = pd.read_excel(file_path)
            df['source_file'] = os.path.basename(file_path)
            print(f"    Загружен: {os.path.basename(file_path)} ({len(df)} записей)")
            return df
        except Exception as e:
            print(f"    Ошибка при загрузке {file_path}: {e}")
            return pd.DataFrame()

    async def _load_single_file_async(self, file_path: str) -> pd.DataFrame:
        """Асинхронная загрузка одного Excel файла"""
        try:
            loop = asyncio.get_event_loop()
            # Исправлено: pd.read_excel обёрнут в lambda для run_in_executor
            df = await loop.run_in_executor(None, lambda: pd.read_excel(file_path))
            df['source_file'] = os.path.basename(file_path)
            print(f"    Загружен: {os.path.basename(file_path)} ({len(df)} записей)")
            return df
        except Exception as e:
            print(f"    Ошибка при загрузке {file_path}: {e}")
            return pd.DataFrame()

    async def save_to_csv_async(self, dataframe, filename: str) -> None:
        """Асинхронное сохранение DataFrame в CSV файл."""
        os.makedirs('results', exist_ok=True)
        filepath = os.path.join('results', filename)
        loop = asyncio.get_event_loop()
        # Исправлено: run_in_executor не принимает kwargs, вызов обёрнут в lambda
        await loop.run_in_executor(None, lambda: dataframe.to_csv(filepath, index=False, encoding='utf-8-sig'))
        print(f"  ✓ Сохранён: {filename}")

    def load_all_files_sync(self) -> None:
        """Синхронная последовательная загрузка всех Excel файлов"""
        if not self.file_names:
            print("Нет файлов для загрузки!")
            return

        print(f"\nСинхронная загрузка {len(self.file_names)} файлов (последовательно)")
        all_dfs = []

        for file_path in self.file_names:
            df = self._load_single_file(file_path)
            if not df.empty:
                all_dfs.append(df)

        if all_dfs:
            self.df = pd.concat(all_dfs, ignore_index=True)
            print(f"\n  ✓ Всего загружено {len(self.df)} записей из {len(all_dfs)} файлов")
        else:
            self.df = pd.DataFrame()
            print("  ✗ Не удалось загрузить ни одного файла")

    def load_all_files_threaded(self) -> None:
        """Многопоточная параллельная загрузка всех Excel файлов"""
        if not self.file_names:
            print("Нет файлов для загрузки!")
            return

        print(f"\n Многопоточная загрузка {len(self.file_names)} файлов (параллельно)")
        all_dfs = []

        # Используем ThreadPoolExecutor для параллельного чтения файлов
        with ThreadPoolExecutor(max_workers=min(8, len(self.file_names))) as executor:
            future_to_file = {executor.submit(self._load_single_file, fp): fp for fp in self.file_names}

            for future in as_completed(future_to_file):
                df = future.result()
                if not df.empty:
                    all_dfs.append(df)

        if all_dfs:
            self.df = pd.concat(all_dfs, ignore_index=True)
            print(f"\n   Всего загружено {len(self.df)} записей из {len(all_dfs)} файлов")
        else:
            self.df = pd.DataFrame()
            print("   Не удалось загрузить ни одного файла")

    async def load_all_files_async(self) -> None:
        """Асинхронная параллельная загрузка всех Excel файлов"""
        if not self.file_names:
            print("Нет файлов для загрузки!")
            return

        print(f"\nАсинхронная загрузка {len(self.file_names)} файлов (параллельно)")

        tasks = [self._load_single_file_async(file_path) for file_path in self.file_names]
        all_dfs = await asyncio.gather(*tasks)

        # Фильтруем пустые DataFrame
        all_dfs = [df for df in all_dfs if not df.empty]

        if all_dfs:
            self.df = pd.concat(all_dfs, ignore_index=True)
            print(f"\n   Всего загружено {len(self.df)} записей из {len(all_dfs)} файлов")
        else:
            self.df = pd.DataFrame()
            print("   Не удалось загрузить ни одного файла")

    def normalize_statuses(self) -> None:
        """Нормализация статусов оборудования."""
        if self.df is None or self.df.empty:
            return

        def map_status(status: str) -> str:
            status_lower = str(status).lower()
            if status_lower in self.status_mapping:
                return self.status_mapping[status_lower]
            return 'unknown'

        self.df['status_normalized'] = self.df['status'].apply(map_status)
        status_stats = self.df['status_normalized'].value_counts()
        print("\nРаспределение по статусам:")
        print(status_stats)

    def convert_dates(self) -> None:
        """Преобразование всех дат в единый формат."""
        if self.df is None or self.df.empty:
            return

        date_columns = ['install_date', 'warranty_until', 'last_calibration_date', 'last_service_date']
        for col in date_columns:
            if col in self.df.columns:
                self.df[col] = pd.to_datetime(self.df[col], errors='coerce', dayfirst=True, format='%d.%m.%Y')



    async def filter_by_warranty_async(self) -> dict:
        """Асинхронная фильтрация данных по гарантии и сохранение результатов."""
        if self.df is None or self.df.empty:
            return {'active_count': 0, 'expired_count': 0}

        self.df_warranty_active = self.df[self.df['warranty_until'] > self.today].copy()
        self.df_warranty_expired = self.df[self.df['warranty_until'] <= self.today].copy()

        await self.save_to_csv_async(self.df_warranty_active, '1_warranty_active.csv')
        await self.save_to_csv_async(self.df_warranty_expired, '2_warranty_expired.csv')

        return {
            'active_count': len(self.df_warranty_active),
            'expired_count': len(self.df_warranty_expired)
        }

    async def find_problematic_clinics_async(self, top_n: int = 10) -> dict:
        """Асинхронный поиск клиник с наибольшим количеством проблем."""
        if self.df is None or self.df.empty:
            return {'top_clinic': None, 'top_clinic_problems': 0, 'total_clinics': 0}

        df_with_issues = self.df[self.df['issues_reported_12mo'] > 0]

        if df_with_issues.empty:
            print("Нет данных о проблемах")
            return {'top_clinic': None, 'top_clinic_problems': 0, 'total_clinics': 0}

        clinic_stats = df_with_issues.groupby(['clinic_id', 'clinic_name', 'city']).agg({
            'issues_reported_12mo': ['sum', 'mean', 'max'],
            'failure_count_12mo': 'sum',
            'device_id': 'count',
            'uptime_pct': 'mean'
        }).round(2)

        clinic_stats.columns = [
            'всего_проблем', 'среднее_проблем', 'макс_проблем',
            'всего_отказов', 'кол_устройств', 'средний_uptime'
        ]
        clinic_stats = clinic_stats.sort_values('всего_проблем', ascending=False)
        clinic_stats['проблем_на_устройство'] = (clinic_stats['всего_проблем'] / clinic_stats['кол_устройств']).round(2)

        self.problematic_clinics = clinic_stats
        top_clinics = clinic_stats.head(top_n).reset_index()

        await self.save_to_csv_async(top_clinics, '3_top_problem_clinics.csv')
        await self.save_to_csv_async(clinic_stats.reset_index(), '4_all_clinics_stats.csv')

        top_clinic_name = clinic_stats.index[0][1] if len(clinic_stats) > 0 else None
        top_clinic_problems = clinic_stats.iloc[0]['всего_проблем'] if len(clinic_stats) > 0 else 0

        return {
            'top_clinic': top_clinic_name,
            'top_clinic_problems': top_clinic_problems,
            'total_clinics': len(clinic_stats)
        }

    async def analyze_calibration_async(self) -> dict:
        """Асинхронный анализ сроков калибровки и сохранение результатов."""
        if self.df is None or self.df.empty:
            return {'no_data': 0, 'valid': 0, 'needs_calibration': 0, 'critical': 0}

        invalid_calibration = (self.df['last_calibration_date'] < self.df['install_date']) & \
                              self.df['last_calibration_date'].notna() & \
                              self.df['install_date'].notna()

        self.df['calibration_date_corrected'] = self.df['last_calibration_date']
        self.df.loc[invalid_calibration, 'calibration_date_corrected'] = pd.NaT
        self.df['days_since_calibration'] = (self.today - self.df['calibration_date_corrected']).dt.days

        conditions = [
            self.df['calibration_date_corrected'].isna(),
            self.df['days_since_calibration'] <= 180,
            self.df['days_since_calibration'] <= 365,
            self.df['days_since_calibration'] > 365
        ]
        choices = [
            'Нет данных о калибровке',
            'Актуальная (менее 6 мес)',
            'Требуется калибровка (6-12 мес)',
            'Критически просрочена (>12 мес)'
        ]
        self.df['calibration_category'] = np.select(conditions, choices, default='Не определено')

        calibration_stats = self.df['calibration_category'].value_counts()
        calibration_pct = self.df['calibration_category'].value_counts(normalize=True) * 100
        calibration_report = pd.DataFrame({
            'Количество': calibration_stats,
            'Процент': calibration_pct.round(1)
        })

        self.calibration_report = calibration_report

        await self.save_to_csv_async(calibration_report.reset_index(), '5_calibration_statistics.csv')

        needs_calibration = self.df[self.df['calibration_category'].isin(
            ['Требуется калибровка (6-12 мес)', 'Критически просрочена (>12 мес)'])]
        if len(needs_calibration) > 0:
            await self.save_to_csv_async(needs_calibration, '6_devices_needing_calibration.csv')

        return {
            'no_data': int(calibration_stats.get('Нет данных о калибровке', 0)),
            'valid': int(calibration_stats.get('Актуальная (менее 6 мес)', 0)),
            'needs_calibration': int(calibration_stats.get('Требуется калибровка (6-12 мес)', 0)),
            'critical': int(calibration_stats.get('Критически просрочена (>12 мес)', 0))
        }

    async def create_pivot_table_async(self) -> dict:
        """Асинхронное создание сводной таблицы и сохранение результатов."""
        if self.df is None or self.df.empty:
            return {'total_rows': 0, 'unique_clinics': 0, 'unique_models': 0}

        pivot = pd.pivot_table(
            self.df,
            values=['issues_reported_12mo', 'failure_count_12mo', 'uptime_pct', 'device_id'],
            index=['clinic_name', 'city', 'model', 'status_normalized'],
            aggfunc={
                'issues_reported_12mo': ['sum', 'mean'],
                'failure_count_12mo': ['sum', 'mean'],
                'uptime_pct': ['mean', 'min'],
                'device_id': 'count'
            }
        ).round(2)

        pivot.columns = [
            'всего_проблем', 'среднее_проблем',
            'всего_отказов', 'среднее_отказов',
            'средний_uptime', 'мин_uptime',
            'всего_устройств'
        ]

        pivot = pivot[['всего_устройств', 'средний_uptime', 'мин_uptime',
                       'всего_отказов', 'среднее_отказов',
                       'всего_проблем', 'среднее_проблем']]
        pivot = pivot.sort_values('всего_проблем', ascending=False)

        self.pivot_table = pivot
        pivot_to_save = pivot.reset_index()
        await self.save_to_csv_async(pivot_to_save, '7_pivot_table.csv')

        return {
            'total_rows': len(pivot),
            'unique_clinics': pivot_to_save['clinic_name'].nunique(),
            'unique_models': pivot_to_save['model'].nunique()
        }

    async def run_all_async(self) -> dict:
        """Параллельный асинхронный запуск всех 4 задач."""
        print("\n Запуск асинхронных задач (параллельно)")
        results = await asyncio.gather(
            self.filter_by_warranty_async(),
            self.find_problematic_clinics_async(),
            self.analyze_calibration_async(),
            self.create_pivot_table_async()
        )
        return {
            'warranty': results[0],
            'problem_clinics': results[1],
            'calibration': results[2],
            'pivot': results[3]
        }

    def run_all_threaded(self) -> dict:
        """Параллельный запуск всех 4 задач в разных потоках."""
        print("\n Запуск задач в потоках (параллельно)")

        # Функция-обертка для запуска асинхронной задачи в отдельном потоке
        # Каждый поток создает свой собственный event loop
        def run_coro_in_thread(coro_func, *args, **kwargs):
            new_loop = asyncio.new_event_loop()
            asyncio.set_event_loop(new_loop)
            try:
                result = new_loop.run_until_complete(coro_func(*args, **kwargs))
                return result
            finally:
                new_loop.close()

        results = {}
        with ThreadPoolExecutor(max_workers=4) as executor:
            futures = {
                executor.submit(run_coro_in_thread, self.filter_by_warranty_async): 'warranty',
                executor.submit(run_coro_in_thread, self.find_problematic_clinics_async): 'problem_clinics',
                executor.submit(run_coro_in_thread, self.analyze_calibration_async): 'calibration',
                executor.submit(run_coro_in_thread, self.create_pivot_table_async): 'pivot'
            }

            for future in as_completed(futures):
                key = futures[future]
                try:
                    results[key] = future.result()
                except Exception as e:
                    print(f"Ошибка в потоке {key}: {e}")
                    results[key] = {}

        return results

    def save_report_sync(self, output_file='medical_devices_report.xlsx'):
        """Сохранение всех результатов в Excel файл (синхронный)."""
        with pd.ExcelWriter(output_file) as writer:
            self.df.to_excel(writer, sheet_name='Исходные_данные', index=False)

            if hasattr(self, 'df_warranty_active'):
                self.df_warranty_active.to_excel(writer, sheet_name='На_гарантии', index=False)
                self.df_warranty_expired.to_excel(writer, sheet_name='Гарантия_истекла', index=False)

            if hasattr(self, 'problematic_clinics'):
                self.problematic_clinics.to_excel(writer, sheet_name='Проблемные_клиники')

            if self.calibration_report is not None:
                self.calibration_report.to_excel(writer, sheet_name='Калибровка')

            if self.pivot_table is not None:
                self.pivot_table.to_excel(writer, sheet_name='Сводная_таблица')

        print(f"\n✓ Синхронный отчёт сохранён в '{output_file}'")


async def main():
    """Главная функция для сравнения асинхронного, многопоточного и синхронного выполнения."""

    print("АНАЛИЗ МЕДИЦИНСКИХ ДИАГНОСТИЧЕСКИХ УСТРОЙСТВ")


    # Укажите путь к папке с Excel файлами или список файлов
    FOLDER_PATH = "async_data"  # <-- ИЗМЕНИТЕ НА ВАШ ПУТЬ



    print(" АСИНХРОННОЕ выполнение (параллельная загрузка + параллельные задачи)")


    analyzer_async = MedicalDeviceAnalyzer(folder_path=FOLDER_PATH)

    start_async = time.time()

    # Асинхронная загрузка всех файлов (параллельно)
    await analyzer_async.load_all_files_async()

    if analyzer_async.df is not None and not analyzer_async.df.empty:
        # Нормализация и конвертация
        analyzer_async.normalize_statuses()
        analyzer_async.convert_dates()

        # Параллельный запуск всех 4 задач
        async_results = await analyzer_async.run_all_async()
    else:
        print("Нет данных для анализа!")
        return

    end_async = time.time()
    async_time = end_async - start_async

    print(f"\n Асинхронное выполнение завершено за {async_time:.2f} секунд")


    print(" МНОГОПОТОЧНОЕ выполнение (параллельная загрузка + задачи в потоках)")


    analyzer_threaded = MedicalDeviceAnalyzer(folder_path=FOLDER_PATH)

    start_threaded = time.time()

    # Многопоточная загрузка всех файлов (параллельно)
    analyzer_threaded.load_all_files_threaded()

    if analyzer_threaded.df is not None and not analyzer_threaded.df.empty:
        analyzer_threaded.normalize_statuses()
        analyzer_threaded.convert_dates()

        # Параллельный запуск задач в потоках
        threaded_results = analyzer_threaded.run_all_threaded()

        # Сохраняем отчет для многопоточного варианта (опционально)
        analyzer_threaded.save_report_sync('medical_devices_report_threaded.xlsx')
    else:
        print("Нет данных для анализа!")
        return

    end_threaded = time.time()
    threaded_time = end_threaded - start_threaded

    print(f"\n Многопоточное выполнение завершено за {threaded_time:.2f} секунд")


    print(" СИНХРОННОЕ выполнение (последовательная загрузка + последовательные задачи)")


    analyzer_sync = MedicalDeviceAnalyzer(folder_path=FOLDER_PATH)

    start_sync = time.time()

    # Синхронная загрузка всех файлов (последовательно)
    analyzer_sync.load_all_files_sync()

    if analyzer_sync.df is not None and not analyzer_sync.df.empty:
        analyzer_sync.normalize_statuses()
        analyzer_sync.convert_dates()

        # Исправлено: последовательный запуск через await внутри async main.
        warranty_result = await analyzer_sync.filter_by_warranty_async()
        problem_result = await analyzer_sync.find_problematic_clinics_async()
        calibration_result = await analyzer_sync.analyze_calibration_async()
        pivot_result = await analyzer_sync.create_pivot_table_async()

        sync_results = {
            'warranty': warranty_result,
            'problem_clinics': problem_result,
            'calibration': calibration_result,
            'pivot': pivot_result
        }

        # Сохраняем синхронный отчёт
        analyzer_sync.save_report_sync('medical_devices_report_sync.xlsx')
    else:
        print("Нет данных для анализа!")
        return

    end_sync = time.time()
    sync_time = end_sync - start_sync

    print(f"\n Синхронное выполнение завершено за {sync_time:.2f} секунд")


    print(" СРАВНЕНИЕ ПРОИЗВОДИТЕЛЬНОСТИ")

    print(f"  Асинхронно (параллельно):   {async_time:.2f} секунд")
    print(f"  Многопоточно (параллельно): {threaded_time:.2f} секунд")
    print(f"  Синхронно (последовательно): {sync_time:.2f} секунд")

    if async_time > 0:
        print(f"  Ускорение Async vs Sync:    {sync_time / async_time:.2f}x")
    if threaded_time > 0:
        print(f"  Ускорение Thread vs Sync:   {sync_time / threaded_time:.2f}x")


    print(" РЕЗУЛЬТАТЫ АНАЛИЗА (на примере Async)")
    

    warranty = async_results['warranty']
    print(f"\n1. ГАРАНТИЯ:")
    print(f"   - На активной гарантии: {warranty['active_count']} устройств")
    print(f"   - С истекшей гарантией: {warranty['expired_count']} устройств")

    problem = async_results['problem_clinics']
    print(f"\n2. ПРОБЛЕМНЫЕ КЛИНИКИ:")
    print(f"   - Клиника с макс. проблем: {problem['top_clinic']}")
    print(f"   - Количество проблем: {problem['top_clinic_problems']}")
    print(f"   - Всего клиник с проблемами: {problem['total_clinics']}")

    calibration = async_results['calibration']
    print(f"\n3. КАЛИБРОВКА:")
    print(f"   - Нет данных: {calibration['no_data']} устройств")
    print(f"   - Актуальная: {calibration['valid']} устройств")
    print(f"   - Требуется калибровка: {calibration['needs_calibration']} устройств")
    print(f"   - Критически просрочена: {calibration['critical']} устройств")

    pivot = async_results['pivot']
    print(f"\n4. СВОДНАЯ ТАБЛИЦА:")
    print(f"   - Уникальных клиник: {pivot['unique_clinics']}")
    print(f"   - Уникальных моделей: {pivot['unique_models']}")
    print(f"   - Всего записей в сводной: {pivot['total_rows']}")

    print("\n" + "═" * 70)
    print(" Результаты асинхронного анализа сохранены в папке 'results/'")
    print(" Синхронный отчёт сохранён в 'medical_devices_report_sync.xlsx'")
    print(" Многопоточный отчёт сохранён в 'medical_devices_report_threaded.xlsx'")
    print("═" * 70)


if __name__ == "__main__":
    asyncio.run(main())