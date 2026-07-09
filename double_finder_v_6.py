#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Double Finder v.2.0
Инструмент для выявления рисков перепутывания пациентов в стационаре

Автор: [Ваше имя]
Дата создания: 11.06.2026
Версия: 2.0

Описание:
    Скрипт анализирует Excel-выгрузку из медицинской информационной системы
    и находит группы пациентов, которые могут быть перепутаны из-за:
    - полного совпадения ФИО
    - совпадения фамилии и инициалов
    - полного совпадения фамилии
    - частичного совпадения фамилии (расстояние Левенштейна = 1)

История изменений:
    v.1.0 (10.06.2026) - первая версия: базовый поиск однофамильцев
    v.1.1 (10.06.2026) - добавлен учёт пересечения дат госпитализации
    v.1.2 (11.06.2026) - добавлен лист отчёта "По фамилиям"
    v.2.0 (11.06.2026) - добавлено исключение дублей (ФИО + дата рождения)
                       - добавлена колонка "Факт. отд. выбытия"
                       - улучшена документация
    v.4.0 (12.06.2026) - размер группы риска
                       - вывод размера группы риска в стобец отчета
    v.5.0 (12.06.2026) - расчет одновременных групп пациентов в статистике в терминале         
    v.6.0 (12.06.2026) - выбор файла для анализа 
Зависимости:
    - pandas >= 1.3.0
    - openpyxl >= 3.0.0
    - python-Levenshtein >= 0.12.0

Использование:
    python double_finder_v_2.py

Входные данные:
    data/patient_test.xlsx с колонками:
        - Фамилия, Имя, Отчество
        - Дата рождения
        - Дата поступления, Дата выписки
        - Отд. поступления, Факт. отд. выбытия
        - Номер ИБ

Выходные данные:
    reports/risk_report_YYYYMMDD_HHMMSS.xlsx с листами:
        - По отделениям (сводка по группам риска)
        - По стационару (общая сводка)
        - По фамилиям (каждый пациент в отдельной строке)
"""



import pandas as pd
import Levenshtein
from datetime import datetime
from pathlib import Path
import itertools
import sys
import glob
import tkinter as tk
from tkinter import filedialog

# ================== НАСТРОЙКИ ==================
DATA_FILE = Path("data/patient_test.xlsx")
REPORTS_DIR = Path("reports")
SHEET_NAME = "Результаты"

# Колонки в файле
COL_DATE_START = "Дата поступления"
COL_DATE_END = "Дата выписки"
COL_DEPARTMENT = "Отд. поступления"
COL_DEPARTMENT_DISCHARGE = "Факт. отд. выбытия"
COL_SURNAME = "Фамилия"
COL_NAME = "Имя"
COL_PATRONYMIC = "Отчество"
COL_PATIENT_ID = "Номер ИБ"
COL_BIRTH_DATE = "Дата рождения"  # НОВАЯ колонка для исключения дублей
# ===============================================

def get_period_days(df, col_date_start, col_date_end):
    """
    Рассчитывает длительность анализируемого периода в днях.
    Период: от самой ранней даты поступления до самой поздней даты выписки.
    """
    all_dates = pd.concat([df[col_date_start], df[col_date_end]])
    min_date = all_dates.min()
    max_date = all_dates.max()
    
    period_days = (max_date - min_date).days + 1
    return period_days, min_date, max_date

def select_data_file():
    """Открывает диалоговое окно выбора файла"""
    root = tk.Tk()
    root.withdraw()  # Скрываем главное окно
    
    file_path = filedialog.askopenfilename(
        title="Выберите файл с данными пациентов",
        filetypes=[
            ("Excel files", "*.xlsx *.xls"),
            ("All files", "*.*")
        ],
        initialdir=Path("data") if Path("data").exists() else "/"
    )
    
    root.destroy()
    
    if file_path:
        return Path(file_path)
    return None


def parse_date(date_val):
    """
    Преобразует дату из Excel в объект date.
    Корректно обрабатывает форматы DD.MM.YYYY и YYYY-MM-DD.
    """
    if pd.isna(date_val):
        return None
    if isinstance(date_val, datetime):
        return date_val.date()
    if isinstance(date_val, str):
        # Убираем лишние пробелы
        date_str = date_val.strip()
        
        # Формат DD.MM.YYYY (например, 26.03.2025)
        if '.' in date_str and len(date_str.split('.')) == 3:
            try:
                return datetime.strptime(date_str, "%d.%m.%Y").date()
            except ValueError:
                pass
        
        # Формат YYYY-MM-DD (например, 2025-03-26)
        if '-' in date_str and len(date_str.split('-')) == 3:
            try:
                return datetime.strptime(date_str, "%Y-%m-%d").date()
            except ValueError:
                pass
        
        # Формат DD-MM-YYYY
        if '-' in date_str and len(date_str.split('-')) == 3:
            try:
                return datetime.strptime(date_str, "%d-%m-%Y").date()
            except ValueError:
                pass
    
    # Последняя попытка через pandas
    try:
        result = pd.to_datetime(date_val)
        if result is not pd.NaT:
            return result.date()
    except:
        pass
    
    return None

def get_initials(name, patronymic):
    """Формирует инициалы: И.О. или И. если нет отчества"""
    init = ""
    if pd.notna(name) and str(name).strip():
        init += str(name).strip()[0] + "."
    if pd.notna(patronymic) and str(patronymic).strip():
        init += str(patronymic).strip()[0] + "."
    return init

def is_overlap(date1_start, date1_end, date2_start, date2_end):
    """Проверяет пересечение интервалов"""
    if None in (date1_start, date1_end, date2_start, date2_end):
        return False
    return max(date1_start, date2_start) <= min(date1_end, date2_end)

def get_overlap_period(dates_list):
    """Вычисляет общий период пересечения для группы"""
    if not dates_list:
        return (None, None, 0)
    
    start_overlap = max(start for start, _ in dates_list)
    end_overlap = min(end for _, end in dates_list)
    
    if start_overlap > end_overlap:
        return (None, None, 0)
    
    days_count = (end_overlap - start_overlap).days + 1
    return (start_overlap, end_overlap, days_count)

def levenshtein_similar(s1, s2):
    """Расстояние Левенштейна = 1, первая буква одинаковая"""
    if not s1 or not s2:
        return False
    if s1[0] != s2[0]:
        return False
    dist = Levenshtein.distance(s1.lower(), s2.lower())
    return dist == 1

def is_same_person(pat1, pat2):
    """
    Проверяет, является ли пара пациентов одним и тем же человеком.
    Условия: полное совпадение ФИО + полное совпадение даты рождения
    """
    fio_match = (pat1[COL_SURNAME] == pat2[COL_SURNAME] and
                 pat1[COL_NAME] == pat2[COL_NAME] and
                 pat1[COL_PATRONYMIC] == pat2[COL_PATRONYMIC])
    
    birth_match = (pat1.get(COL_BIRTH_DATE) == pat2.get(COL_BIRTH_DATE))
    
    return fio_match and birth_match

def classify_similarity(pat1, pat2):
    """Определяет тип схожести между двумя пациентами"""
    # 1. Полное совпадение ФИО
    if (pat1[COL_SURNAME] == pat2[COL_SURNAME] and
        pat1[COL_NAME] == pat2[COL_NAME] and
        pat1[COL_PATRONYMIC] == pat2[COL_PATRONYMIC]):
        return "full_fio"
    
    # 2. Фамилия + инициалы
    init1 = get_initials(pat1[COL_NAME], pat1[COL_PATRONYMIC])
    init2 = get_initials(pat2[COL_NAME], pat2[COL_PATRONYMIC])
    if (pat1[COL_SURNAME] == pat2[COL_SURNAME] and init1 == init2 and init1 != ""):
        return "surname_initials"
    
    # 3. Полное совпадение фамилии
    if pat1[COL_SURNAME] == pat2[COL_SURNAME]:
        return "surname"
    
    # 4. Частичное совпадение фамилии
    if levenshtein_similar(str(pat1[COL_SURNAME]), str(pat2[COL_SURNAME])):
        return "surname_partial"
    
    return None
def calculate_risk_statistics(total_matches, df, period_days, total_bed_days=None):
    """
    Рассчитывает расширенную статистику рисков.
    
    Параметры:
    - total_matches: словарь с группами риска
    - df: исходный DataFrame (для подсчёта госпитализаций)
    - period_days: длительность периода в днях
    - total_bed_days: общее количество койко-дней за период (опционально)
    """
    
    # Базовая статистика по группам
    total_groups = sum(len(groups) for groups in total_matches.values())
    total_patients_in_risk = sum(
        len(g["patients"]) 
        for groups in total_matches.values() 
        for g in groups
    )
    
    # Пациенто-дни в риске
    patient_days_in_risk = sum(
        g["overlap_days"] * len(g["patients"])
        for groups in total_matches.values()
        for g in groups
    )
    
    # Суммарное время пересечений (дни)
    total_overlap_days = sum(
        g["overlap_days"]
        for groups in total_matches.values()
        for g in groups
    )
    
    # Общее количество госпитализаций за период
    total_hospitalizations = df[COL_PATIENT_ID].nunique()
    
    # Расчёт метрик (теперь с period_days)
    stats = {}
    
    if total_groups > 0:
        stats["frequency_days"] = period_days / total_groups  # дней между событиями
        stats["frequency_per_month"] = total_groups / (period_days / 30.44)  # событий в месяц
        stats["avg_group_size"] = total_patients_in_risk / total_groups
        stats["avg_overlap_duration"] = total_overlap_days / total_groups
        stats["avg_patient_days_per_group"] = patient_days_in_risk / total_groups
        stats["daily_risk_population"] = patient_days_in_risk / period_days
        stats["risk_per_1000_hosp"] = (total_groups / total_hospitalizations) * 1000 if total_hospitalizations > 0 else 0
    else:
        stats["frequency_days"] = float('inf')
        stats["frequency_per_month"] = 0
        stats["avg_group_size"] = 0
        stats["avg_overlap_duration"] = 0
        stats["avg_patient_days_per_group"] = 0
        stats["daily_risk_population"] = 0
        stats["risk_per_1000_hosp"] = 0
    
    # Койко-дни (если переданы)
    if total_bed_days and total_bed_days > 0:
        stats["bed_days_share"] = (patient_days_in_risk / total_bed_days) * 100
    else:
        stats["bed_days_share"] = None
    
    # Статистика по типам риска
    by_type = {}
    for sim_type, groups in total_matches.items():
        type_name = {
            "full_fio": "Полное совпадение ФИО",
            "surname_initials": "Совпадение фамилии и инициалов",
            "surname": "Полное совпадение фамилии",
            "surname_partial": "Частичное совпадение фамилии"
        }[sim_type]
        
        by_type[type_name] = {
            "groups": len(groups),
            "patients": sum(len(g["patients"]) for g in groups),
            "patient_days": sum(g["overlap_days"] * len(g["patients"]) for g in groups)
        }
    
    return {
        "raw": {
            "total_groups": total_groups,
            "total_patients_in_risk": total_patients_in_risk,
            "total_overlap_days": total_overlap_days,
            "patient_days_in_risk": patient_days_in_risk,
            "total_hospitalizations": total_hospitalizations,
            "period_days": period_days
        },
        "metrics": stats,
        "by_type": by_type
    }


def print_risk_statistics(stats):
    """Выводит статистику в терминал"""
    print("\n" + "="*60)
    print("📊 РАСШИРЕННАЯ СТАТИСТИКА РИСКОВ")
    print("="*60)
    
    raw = stats["raw"]
    metrics = stats["metrics"]
    
    # ГЛАВНАЯ МЕТРИКА (ежедневная нагрузка)
    daily_risk_groups = raw["total_overlap_days"] / 365
    
    print(f"\n📌 ГЛАВНАЯ МЕТРИКА (ежедневная нагрузка):")
    print(f"   ★ Ежедневно активно групп риска: {daily_risk_groups:.2f}")
    print(f"   → Каждый день ~{int(daily_risk_groups)} ситуаций, когда пациентов можно перепутать")
    
    print(f"\n📌 ОБЩИЕ ПОКАЗАТЕЛИ:")
    print(f"   Всего групп риска: {raw['total_groups']}")
    print(f"   Всего пациентов в группах риска: {raw['total_patients_in_risk']} (с учётом повторений)")
    print(f"   Суммарное время пересечений: {raw['total_overlap_days']} дней")
    print(f"   Пациенто-дней в риске: {raw['patient_days_in_risk']}")
    print(f"   Всего госпитализаций за период: {raw['total_hospitalizations']}")
    
    print(f"\n📌 ДИНАМИКА И МАСШТАБ:")
    if raw['total_groups'] > 0:
        print(f"   Новая риск-ситуация возникает: 1 раз в {metrics['frequency_days']:.1f} дней")
        print(f"   Или: {metrics['frequency_per_month']:.1f} раз(а) в месяц")
        print(f"   Средняя длительность одного риска: {metrics['avg_overlap_duration']:.1f} дней")
        print(f"   Средний размер группы риска: {metrics['avg_group_size']:.1f} пациентов")
        print(f"   Ежедневно пациентов в зоне риска: {metrics['daily_risk_population']:.2f} человек")
        print(f"   Риск на 1000 госпитализаций: {metrics['risk_per_1000_hosp']:.1f}")
    else:
        print("   Рисков не найдено")
    
    if metrics["bed_days_share"] is not None:
        print(f"\n📌 ДОЛЯ ОТ КОЕЧНОГО ФОНДА:")
        print(f"   {metrics['bed_days_share']:.2f}% всех койко-дней")
    
    print(f"\n📌 РАСПРЕДЕЛЕНИЕ ПО ТИПАМ СХОЖЕСТИ:")
    for type_name, data in stats["by_type"].items():
        if data["groups"] > 0:
            print(f"   • {type_name}:")
            print(f"     - {data['groups']} групп, {data['patients']} пациентов")
            print(f"     - {data['patient_days']} пациенто-дней в риске")
    
    print("\n" + "="*60)
    
    # ИТОГОВАЯ СВОДКА (одна строка для быстрого понимания)
    print(f"\n💡 ИТОГ:")
    print(f"   • {daily_risk_groups:.2f} групп риска в день")
    print(f"   • {metrics['daily_risk_population']:.2f} пациентов под риском ежедневно")
    print(f"   • Новая ситуация каждые {metrics['frequency_days']:.1f} дней")
    print(f"   • Типичный риск длится {metrics['avg_overlap_duration']:.1f} дня")
    print("="*60)
def print_risk_statistics(stats):
    """Выводит статистику в терминал"""
    print("\n" + "="*60)
    print("📊 РАСШИРЕННАЯ СТАТИСТИКА РИСКОВ")
    print("="*60)
    
    raw = stats["raw"]
    metrics = stats["metrics"]
    period_days = raw["period_days"]
    
    # ГЛАВНАЯ МЕТРИКА (ежедневная нагрузка)
    daily_risk_groups = raw["total_overlap_days"] / period_days
    
    print(f"\n📌 ПЕРИОД АНАЛИЗА:")
    print(f"   Длительность: {period_days} дней ({period_days / 365:.1f} лет)")
    
    print(f"\n📌 ГЛАВНАЯ МЕТРИКА (ежедневная нагрузка):")
    print(f"   ★ Ежедневно активно групп риска: {daily_risk_groups:.2f}")
    print(f"   → Каждый день ~{int(daily_risk_groups)} ситуаций, когда пациентов можно перепутать")
    
    print(f"\n📌 ОБЩИЕ ПОКАЗАТЕЛИ:")
    print(f"   Всего групп риска: {raw['total_groups']}")
    print(f"   Всего пациентов в группах риска: {raw['total_patients_in_risk']} (с учётом повторений)")
    print(f"   Суммарное время пересечений: {raw['total_overlap_days']} дней")
    print(f"   Пациенто-дней в риске: {raw['patient_days_in_risk']}")
    print(f"   Всего госпитализаций за период: {raw['total_hospitalizations']}")
    
    print(f"\n📌 ДИНАМИКА И МАСШТАБ:")
    if raw['total_groups'] > 0:
        print(f"   Новая риск-ситуация возникает: 1 раз в {metrics['frequency_days']:.1f} дней")
        print(f"   Или: {metrics['frequency_per_month']:.1f} раз(а) в месяц")
        print(f"   Средняя длительность одного риска: {metrics['avg_overlap_duration']:.1f} дней")
        print(f"   Средний размер группы риска: {metrics['avg_group_size']:.1f} пациентов")
        print(f"   Ежедневно пациентов в зоне риска: {metrics['daily_risk_population']:.2f} человек")
        print(f"   Риск на 1000 госпитализаций: {metrics['risk_per_1000_hosp']:.1f}")
    else:
        print("   Рисков не найдено")
    
    if metrics["bed_days_share"] is not None:
        print(f"\n📌 ДОЛЯ ОТ КОЕЧНОГО ФОНДА:")
        print(f"   {metrics['bed_days_share']:.2f}% всех койко-дней")
    
    print(f"\n📌 РАСПРЕДЕЛЕНИЕ ПО ТИПАМ СХОЖЕСТИ:")
    for type_name, data in stats["by_type"].items():
        if data["groups"] > 0:
            print(f"   • {type_name}:")
            print(f"     - {data['groups']} групп, {data['patients']} пациентов")
            print(f"     - {data['patient_days']} пациенто-дней в риске")
    
    print("\n" + "="*60)
    
    # ИТОГОВАЯ СВОДКА
    print(f"\n💡 ИТОГ:")
    print(f"   • {daily_risk_groups:.2f} групп риска в день")
    print(f"   • {metrics['daily_risk_population']:.2f} пациентов под риском ежедневно")
    print(f"   • Новая ситуация каждые {metrics['frequency_days']:.1f} дней")
    print(f"   • Типичный риск длится {metrics['avg_overlap_duration']:.1f} дня")
    print("="*60)

def main():
    import os
    os.system('cls' if os.name == 'nt' else 'clear')
    
    print("="*60)
    print("🔍 DOUBLE FINDER - Анализ рисков перепутывания пациентов")
    print("="*60)
    
    REPORTS_DIR.mkdir(exist_ok=True)
    
    # Выбор файла для анализа
    selected_file = select_data_file()
    
    if not selected_file.exists():
        print(f"❌ Ошибка: файл {selected_file} не найден!")
        return
    
    # Используем выбранный файл
    global DATA_FILE
    DATA_FILE = selected_file
    
    print(f"📊 Анализирую файл: {DATA_FILE.name}")
    print(f"📁 Размер: {DATA_FILE.stat().st_size / 1024:.1f} КБ")
    print("-"*60)
    # Читаем даты как строки, чтобы Excel не перепутал месяц и день
    df = pd.read_excel(
        DATA_FILE, 
        sheet_name=SHEET_NAME,
        dtype={
            COL_DATE_START: str,
            COL_DATE_END: str,
            COL_BIRTH_DATE: str
        }
    )
    print(f"Загружено {len(df)} записей")
    
    # Подготавливаем данные (теперь parse_date получит строки, а не datetime)
    df[COL_DATE_START] = df[COL_DATE_START].apply(parse_date)
    df[COL_DATE_END] = df[COL_DATE_END].apply(parse_date)
    df[COL_BIRTH_DATE] = df[COL_BIRTH_DATE].apply(parse_date)
    
    df[COL_PATRONYMIC] = df[COL_PATRONYMIC].fillna("").astype(str)
    df[COL_NAME] = df[COL_NAME].fillna("").astype(str)
    df[COL_SURNAME] = df[COL_SURNAME].fillna("").astype(str)
    df[COL_DEPARTMENT_DISCHARGE] = df[COL_DEPARTMENT_DISCHARGE].fillna("").astype(str)
    
    # Удаляем строки без обязательных данных
    initial_len = len(df)
    df = df.dropna(subset=[COL_DATE_START, COL_DATE_END, COL_DEPARTMENT, COL_PATIENT_ID])
    df = df[df[COL_SURNAME] != ""]
    print(f"После очистки: {len(df)} записей (удалено {initial_len - len(df)})")
    
    departments = df[COL_DEPARTMENT].unique()
    print(f"Найдено отделений: {len(departments)}")
    
    department_results = {}
    
    for dept in departments:
        print(f"\nОбработка отделения: {dept}")
        dept_df = df[df[COL_DEPARTMENT] == dept].copy()
        
        dept_matches = {
            "full_fio": [],
            "surname_initials": [],
            "surname": [],
            "surname_partial": []
        }
        
        # Группируем по уникальному ID пациента
        patients_list = []
        for pid, group in dept_df.groupby(COL_PATIENT_ID):
            patient = group.iloc[0].to_dict()
            patients_list.append(patient)
        
        print(f"  Уникальных пациентов (по Номер ИБ): {len(patients_list)}")
        
        # Сравниваем пары
        group_counter = 0
        skipped_duplicates = 0
        
        for p1, p2 in itertools.combinations(patients_list, 2):
            # ИСКЛЮЧАЕМ: один и тот же человек (ФИО + дата рождения совпадают)
            if is_same_person(p1, p2):
                skipped_duplicates += 1
                continue
            
            # Проверяем пересечение по датам
            if not is_overlap(p1[COL_DATE_START], p1[COL_DATE_END],
                              p2[COL_DATE_START], p2[COL_DATE_END]):
                continue
            
            # Определяем тип схожести
            sim_type = classify_similarity(p1, p2)
            if sim_type is None:
                continue
            
            # Вычисляем период пересечения
            dates_list = [
                (p1[COL_DATE_START], p1[COL_DATE_END]),
                (p2[COL_DATE_START], p2[COL_DATE_END])
            ]
            overlap_start, overlap_end, overlap_days = get_overlap_period(dates_list)
            
            def make_patient_info(p, group_size):
                return {
                    "Фамилия": p[COL_SURNAME],
                    "Имя": p[COL_NAME],
                    "Отчество": p[COL_PATRONYMIC],
                    "ФИО_сокращенно": f"{p[COL_SURNAME]} {get_initials(p[COL_NAME], p[COL_PATRONYMIC])}",
                    "Номер ИБ": p[COL_PATIENT_ID],
                    "Дата рождения": p.get(COL_BIRTH_DATE),
                    "Дата поступления": p[COL_DATE_START],
                    "Дата выписки": p[COL_DATE_END],
                    "Отд. поступления": p[COL_DEPARTMENT],
                    "Факт. отд. выбытия": p[COL_DEPARTMENT_DISCHARGE],
                    "Размер группы": group_size  # НОВАЯ КОЛОНКА
    }
            
            group_counter += 1
            group_size = 2  # Для пары
            group_info = {
                "group_id": group_counter,
                "patients": [make_patient_info(p1, group_size), make_patient_info(p2, group_size)],
                "type": sim_type,
                "overlap_start": overlap_start,
                "overlap_end": overlap_end,
                "overlap_days": overlap_days
            }
            
            # Проверка на дублирование групп
            existing_groups = dept_matches[sim_type]
            is_duplicate = False
            for eg in existing_groups:
                existing_ids = sorted([p["Номер ИБ"] for p in eg["patients"]])
                new_ids = sorted([p["Номер ИБ"] for p in group_info["patients"]])
                if existing_ids == new_ids:
                    is_duplicate = True
                    break
            if not is_duplicate:
                dept_matches[sim_type].append(group_info)
        
        print(f"  Исключено дублей (один и тот же пациент): {skipped_duplicates}")
        for sim_type, groups in dept_matches.items():
            print(f"    {sim_type}: {len(groups)} групп")
        
        department_results[dept] = dept_matches
    
    # Формируем общий отчет
    total_matches = {
        "full_fio": [],
        "surname_initials": [],
        "surname": [],
        "surname_partial": []
    }
    
    for dept, dept_matches in department_results.items():
        for sim_type, groups in dept_matches.items():
            for group in groups:
                total_matches[sim_type].append({
                    "department": dept,
                    "group_id": group["group_id"],
                    "patients": group["patients"],
                    "type": group["type"],
                    "overlap_start": group["overlap_start"],
                    "overlap_end": group["overlap_end"],
                    "overlap_days": group["overlap_days"]
                })
    
    # Создаем Excel отчет
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_file = REPORTS_DIR / f"risk_report_{timestamp}.xlsx"
    
    type_names = {
        "full_fio": "Полное совпадение ФИО",
        "surname_initials": "Совпадение фамилии и инициалов",
        "surname": "Полное совпадение фамилии",
        "surname_partial": "Частичное совпадение фамилии"
    }
    
    with pd.ExcelWriter(report_file, engine='openpyxl') as writer:
        # Лист 1: По отделениям
        dept_rows = []
        for dept, dept_matches in department_results.items():
            for sim_type, groups in dept_matches.items():
                for group in groups:
                    patients_str = "; ".join([f"{p['ФИО_сокращенно']} (ИБ {p['Номер ИБ']})" for p in group["patients"]])
                    
                    if group["overlap_start"] and group["overlap_end"]:
                        overlap_str = f"{group['overlap_start']} - {group['overlap_end']} ({group['overlap_days']} дн.)"
                    else:
                        overlap_str = "Нет пересечения"
                    
                    dept_rows.append({
                        "Отделение": dept,
                        "Тип схожести": type_names[sim_type],
                        "Пациенты": patients_str,
                        "Кол-во в группе": len(group["patients"]),
                        "Период пересечения": overlap_str,
                        "Номер группы": group["group_id"]
                    })
        
        df_dept = pd.DataFrame(dept_rows)
        if not df_dept.empty:
            df_dept.to_excel(writer, sheet_name="По отделениям", index=False)
        else:
            pd.DataFrame({"Сообщение": ["Рисков не найдено"]}).to_excel(writer, sheet_name="По отделениям", index=False)
        
        # Лист 2: По стационару
        total_rows = []
        for sim_type, groups in total_matches.items():
            for group in groups:
                patients_str = "; ".join([f"{p['ФИО_сокращенно']} (ИБ {p['Номер ИБ']})" for p in group["patients"]])
                
                if group["overlap_start"] and group["overlap_end"]:
                    overlap_str = f"{group['overlap_start']} - {group['overlap_end']} ({group['overlap_days']} дн.)"
                else:
                    overlap_str = "Нет пересечения"
                
                total_rows.append({
                    "Отделение": group["department"],
                    "Тип схожести": type_names[sim_type],
                    "Пациенты": patients_str,
                    "Кол-во в группе": len(group["patients"]),
                    "Период пересечения": overlap_str,
                    "Номер группы": group["group_id"]
                })
        
        df_total = pd.DataFrame(total_rows)
        if not df_total.empty:
            df_total.to_excel(writer, sheet_name="По стационару", index=False)
        else:
            pd.DataFrame({"Сообщение": ["Рисков не найдено"]}).to_excel(writer, sheet_name="По стационару", index=False)
        
        # Лист 3: По фамилиям (каждый пациент в отдельной строке)
        surname_rows = []
        for sim_type, groups in total_matches.items():
            for group in groups:
                for patient in group["patients"]:
                    if group["overlap_start"] and group["overlap_end"]:
                        overlap_str = f"{group['overlap_start']} - {group['overlap_end']} ({group['overlap_days']} дн.)"
                    else:
                        overlap_str = "Нет пересечения"
                    
                    surname_rows.append({
                        "Номер группы": group["group_id"],
                        "Размер группы": patient["Размер группы"],  # НОВАЯ КОЛОНКА — поставил на 2-е место
                        "Тип схожести": type_names[sim_type],
                        "Отд. поступления": group["department"],
                        "Фамилия": patient["Фамилия"],
                        "Имя": patient["Имя"],
                        "Отчество": patient["Отчество"],
                        "ФИО (сокращенно)": patient["ФИО_сокращенно"],
                        "Номер ИБ": patient["Номер ИБ"],
                        "Дата рождения": patient.get("Дата рождения"),
                        "Дата поступления": patient["Дата поступления"],
                        "Дата выписки": patient["Дата выписки"],
                        "Факт. отд. выбытия": patient["Факт. отд. выбытия"],
                        "Период пересечения": overlap_str
                    })
        
        df_surname = pd.DataFrame(surname_rows)
        if not df_surname.empty:
            df_surname = df_surname.sort_values(["Номер группы", "Фамилия", "Номер ИБ"])
            df_surname.to_excel(writer, sheet_name="По фамилиям", index=False)
        else:
            pd.DataFrame({"Сообщение": ["Рисков не найдено"]}).to_excel(writer, sheet_name="По фамилиям", index=False)
    
    print(f"\n✅ Отчет сохранен: {report_file}")
    print(f"   - Лист 'По отделениям': сводка по группам риска")
    print(f"   - Лист 'По стационару': общая сводка")
    print(f"   - Лист 'По фамилиям': каждый пациент в отдельной строке")
    
    total_groups = sum(len(groups) for groups in total_matches.values())
    # === РАСЧЁТ СТАТИСТИКИ ===
    # Рассчитываем длительность периода
    period_days, min_date, max_date = get_period_days(df, COL_DATE_START, COL_DATE_END)
    print(f"📅 Период анализа: с {min_date} по {max_date} ({period_days} дней)")
    
    # Общее количество койко-дней в больнице (если есть колонка "Койко-дни")
    total_bed_days = None
    if "Койко-дни" in df.columns:
        total_bed_days = df["Койко-дни"].sum()
    
    stats = calculate_risk_statistics(total_matches, df, period_days, total_bed_days)
    
    # Выводим в терминал
    print_risk_statistics(stats)
    
    # Добавляем лист со статистикой в Excel
    with pd.ExcelWriter(report_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        # Лист 4: Статистика рисков
        stats_rows = []
        
        # Общие показатели
        stats_rows.append({"Показатель": "Всего групп риска", "Значение": stats["raw"]["total_groups"]})
        stats_rows.append({"Показатель": "Всего пациентов в группах риска", "Значение": stats["raw"]["total_patients_in_risk"]})
        stats_rows.append({"Показатель": "Суммарное время пересечений (дни)", "Значение": stats["raw"]["total_overlap_days"]})
        stats_rows.append({"Показатель": "Пациенто-дней в риске", "Значение": stats["raw"]["patient_days_in_risk"]})
        stats_rows.append({"Показатель": "Всего госпитализаций за период", "Значение": stats["raw"]["total_hospitalizations"]})
        stats_rows.append({"Показатель": "", "Значение": ""})
        
        # Частота
        if stats["raw"]["total_groups"] > 0:
            stats_rows.append({"Показатель": "Частота: новая риск-ситуация (дней между событиями)", "Значение": f"{stats['metrics']['frequency_days']:.1f}"})
            stats_rows.append({"Показатель": "Частота: событий в месяц", "Значение": f"{stats['metrics']['frequency_per_month']:.1f}"})
        else:
            stats_rows.append({"Показатель": "Частота", "Значение": "Нет рисков"})
        stats_rows.append({"Показатель": "", "Значение": ""})
        
        # Масштаб
        stats_rows.append({"Показатель": "Средний размер группы риска (пациентов)", "Значение": f"{stats['metrics']['avg_group_size']:.1f}"})
        stats_rows.append({"Показатель": "Средняя длительность риска (дней)", "Значение": f"{stats['metrics']['avg_overlap_duration']:.1f}"})
        stats_rows.append({"Показатель": "Средняя популяция риска (ежедневно)", "Значение": f"{stats['metrics']['daily_risk_population']:.2f}"})
        stats_rows.append({"Показатель": "Риск на 1000 госпитализаций", "Значение": f"{stats['metrics']['risk_per_1000_hosp']:.1f}"})
        if stats["metrics"]["bed_days_share"] is not None:
            stats_rows.append({"Показатель": "Доля от коечного фонда (%)", "Значение": f"{stats['metrics']['bed_days_share']:.2f}"})
        stats_rows.append({"Показатель": "", "Значение": ""})
        
        # Распределение по типам
        stats_rows.append({"Показатель": "РАСПРЕДЕЛЕНИЕ ПО ТИПАМ СХОЖЕСТИ", "Значение": ""})
        for type_name, data in stats["by_type"].items():
            stats_rows.append({"Показатель": f"  {type_name} - групп", "Значение": data["groups"]})
            stats_rows.append({"Показатель": f"  {type_name} - пациентов", "Значение": data["patients"]})
            stats_rows.append({"Показатель": f"  {type_name} - пациенто-дней", "Значение": data["patient_days"]})
        
        df_stats = pd.DataFrame(stats_rows)
        df_stats.to_excel(writer, sheet_name="Статистика рисков", index=False)
    
    print(f"\n✅ Отчет сохранен: {report_file}")
    print(f"   - Лист 'По отделениям': сводка по группам риска")
    print(f"   - Лист 'По стационару': общая сводка")
    print(f"   - Лист 'По фамилиям': каждый пациент в отдельной строке")
    print(f"   - Лист 'Статистика рисков': аналитические метрики")
    
    print(f"\n=== ИТОГО: {total_groups} групп риска ===")

if __name__ == "__main__":
    main()