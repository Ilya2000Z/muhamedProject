#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import LineChart, Reference, BarChart
from openpyxl.worksheet.datavalidation import DataValidation
import warnings
warnings.filterwarnings('ignore')

def create_excel_model():
    # Создаем новую книгу
    wb = Workbook()
    
    # Удаляем дефолтный лист
    wb.remove(wb.active)
    
    # Создаем листы
    daily_sheet = wb.create_sheet("Ежедневный калькулятор")
    weekly_sheet = wb.create_sheet("Еженедельный калькулятор")
    monthly_sheet = wb.create_sheet("Ежемесячный калькулятор")
    channels_sheet = wb.create_sheet("Анализ каналов")
    breakeven_sheet = wb.create_sheet("Точка безубыточности")
    forecast_sheet = wb.create_sheet("Прогнозирование")
    dashboard_sheet = wb.create_sheet("Дашборд")
    
    # Данные для ежедневного калькулятора
    daily_data = {
        'Метрика': [
            'Количество заявок',
            'Количество записей', 
            'Количество посещений',
            'Выручка за день',
            'Расходы на маркетинг',
            'Количество новых пациентов',
            'Количество повторных',
            'Конверсия заявка→запись',
            'Конверсия запись→посещение',
            'Средний чек',
            'CAC за день',
            'ARPU за день'
        ],
        'Значение': [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        'Комментарий': [
            'Из всех каналов',
            'Подтвержденные записи',
            'Фактические посещения',
            'Общая выручка',
            'Затраты на привлечение',
            'Первый визит',
            'Повторные визиты',
            'Записи / Заявки × 100%',
            'Посещения / Записи × 100%',
            'Выручка / Посещения',
            'Расходы на маркетинг / Новые пациенты',
            'Выручка / Всего пациентов'
        ],
        'Формула': [
            '',
            '',
            '',
            '',
            '',
            '',
            '',
            '=B3/B2*100',
            '=B4/B3*100',
            '=B5/B4',
            '=B6/B7',
            '=B5/(B7+B8)'
        ]
    }
    
    # Данные для еженедельного калькулятора
    weekly_data = {
        'Метрика': [
            'Общая выручка за неделю',
            'Расходы на маркетинг',
            'Новые пациенты',
            'Повторные обращения',
            'Общие расходы',
            'CAC за неделю',
            'ARPU за неделю',
            'Маржинальность',
            'Коэффициент повторных'
        ],
        'Значение': [0, 0, 0, 0, 0, 0, 0, 0, 0],
        'Комментарий': [
            'Сумма за 7 дней',
            'По каналам',
            'За неделю',
            'За неделю',
            'Все расходы',
            'Расходы на маркетинг / Новые пациенты',
            'Выручка / (Новые + Повторные)',
            '(Выручка - Расходы) / Выручка × 100%',
            'Повторные / (Новые + Повторные) × 100%'
        ],
        'Формула': [
            '',
            '',
            '',
            '',
            '',
            '=B2/B4',
            '=B2/(B4+B5)',
            '=(B2-B6)/B2*100',
            '=B5/(B4+B5)*100'
        ]
    }
    
    # Данные для ежемесячного калькулятора
    monthly_data = {
        'Метрика': [
            'Общая выручка',
            'Расходы на маркетинг',
            'Новые пациенты',
            'Повторные обращения',
            'Общие расходы',
            'Количество отзывов',
            'Удовлетворенность',
            'CAC за месяц',
            'ARPU за месяц',
            'Маржинальность',
            'Payback Period',
            'ROI маркетинга'
        ],
        'Значение': [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        'Комментарий': [
            'За месяц',
            'По каналам',
            'За месяц',
            'За месяц',
            'Все расходы',
            'Получено отзывов',
            'По опросам',
            'Расходы на маркетинг / Новые пациенты',
            'Выручка / (Новые + Повторные)',
            '(Выручка - Расходы) / Выручка × 100%',
            'CAC / (ARPU × Маржинальность)',
            '(Выручка - Расходы на маркетинг) / Расходы на маркетинг × 100%'
        ],
        'Формула': [
            '',
            '',
            '',
            '',
            '',
            '',
            '',
            '=B2/B4',
            '=B2/(B4+B5)',
            '=(B2-B6)/B2*100',
            '=B9/(B10*B11/100)',
            '=(B2-B3)/B3*100'
        ]
    }
    
    # Данные для анализа каналов
    channels_data = {
        'Канал': ['SEO', 'Контекстная реклама', 'Социальные сети', 'Рекомендации', 'Корпоративные', 'События'],
        'Расходы': [0, 0, 0, 0, 0, 0],
        'Новые пациенты': [0, 0, 0, 0, 0, 0],
        'CAC': [0, 0, 0, 0, 0, 0],
        'Конверсия': [0, 0, 0, 0, 0, 0],
        'ROI': [0, 0, 0, 0, 0, 0],
        'Эффективность': ['Средняя', 'Низкая', 'Высокая', 'Средняя', 'Высокая', 'Низкая'],
        'Рекомендация': ['Оптимизировать', 'Сократить', 'Увеличить бюджет', 'Развивать', 'Масштабировать', 'Пересмотреть']
    }
    
    # Данные для точки безубыточности
    breakeven_data = {
        'Статья расходов': [
            'Аренда',
            'Зарплата персонала',
            'Оборудование (амортизация)',
            'Лицензии',
            'ИТ-инфраструктура',
            'Прочие фиксированные',
            'ИТОГО фиксированных',
            'Переменные расходы (% от выручки)',
            'Маркетинг',
            'Материалы',
            'Коммунальные',
            'Обучение',
            'ИТОГО переменных',
            'Точка безубыточности (выручка)',
            'Количество пациентов',
            'Заполненность расписания'
        ],
        'Сумма': [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        'Комментарий': [
            'Помещение',
            'Врачи, медсестры, администраторы',
            'Медицинское оборудование',
            'Медицинские лицензии',
            'Системы, ПО',
            'Страхование, бухгалтерия',
            '=SUM(B2:B7)',
            '',
            '',
            '',
            '',
            '',
            '=SUM(B10:B13)',
            '=B8/(1-B14/100)',
            '=B15/Средний чек',
            '=B16/Максимальная загрузка'
        ]
    }
    
    # Заполняем листы данными
    def fill_sheet(sheet, data, title):
        sheet['A1'] = title
        sheet['A1'].font = Font(bold=True, size=14)
        sheet['A1'].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        sheet['A1'].font = Font(color="FFFFFF", bold=True)
        
        # Заголовки
        headers = list(data.keys())
        for col, header in enumerate(headers, 1):
            cell = sheet.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        
        # Данные
        for row_idx, row in enumerate(data[headers[0]], 4):
            for col_idx, header in enumerate(headers, 1):
                value = data[header][row_idx - 4] if row_idx - 4 < len(data[header]) else ''
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                
                # Применяем формулы
                if header == 'Формула' and value and value.startswith('='):
                    cell.value = value
        
        # Автоподбор ширины колонок
        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            sheet.column_dimensions[column_letter].width = adjusted_width
    
    # Заполняем листы
    fill_sheet(daily_sheet, daily_data, "Ежедневный калькулятор Unit-экономики")
    fill_sheet(weekly_sheet, weekly_data, "Еженедельный калькулятор Unit-экономики")
    fill_sheet(monthly_sheet, monthly_data, "Ежемесячный калькулятор Unit-экономики")
    
    # Анализ каналов
    channels_sheet['A1'] = "Анализ каналов привлечения"
    channels_sheet['A1'].font = Font(bold=True, size=14)
    channels_sheet['A1'].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    channels_sheet['A1'].font = Font(color="FFFFFF", bold=True)
    
    headers = list(channels_data.keys())
    for col, header in enumerate(headers, 1):
        cell = channels_sheet.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    
    for row_idx, row in enumerate(channels_data[headers[0]], 4):
        for col_idx, header in enumerate(headers, 1):
            value = channels_data[header][row_idx - 4]
            cell = channels_sheet.cell(row=row_idx, column=col_idx, value=value)
    
    # Точка безубыточности
    breakeven_sheet['A1'] = "Калькулятор точки безубыточности"
    breakeven_sheet['A1'].font = Font(bold=True, size=14)
    breakeven_sheet['A1'].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    breakeven_sheet['A1'].font = Font(color="FFFFFF", bold=True)
    
    headers = list(breakeven_data.keys())
    for col, header in enumerate(headers, 1):
        cell = breakeven_sheet.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    
    for row_idx, row in enumerate(breakeven_data[headers[0]], 4):
        for col_idx, header in enumerate(headers, 1):
            value = breakeven_data[header][row_idx - 4]
            cell = breakeven_sheet.cell(row=row_idx, column=col_idx, value=value)
    
    # Дашборд
    dashboard_sheet['A1'] = "Дашборд Unit-экономики"
    dashboard_sheet['A1'].font = Font(bold=True, size=16)
    dashboard_sheet['A1'].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    dashboard_sheet['A1'].font = Font(color="FFFFFF", bold=True)
    
    # Ключевые метрики
    dashboard_sheet['A3'] = "Ключевые метрики"
    dashboard_sheet['A3'].font = Font(bold=True, size=12)
    
    metrics = [
        ['CAC', '=Ежемесячный калькулятор!B9'],
        ['ARPU', '=Ежемесячный калькулятор!B10'],
        ['Маржинальность', '=Ежемесячный калькулятор!B11'],
        ['Payback Period', '=Ежемесячный калькулятор!B12'],
        ['ROI маркетинга', '=Ежемесячный калькулятор!B13']
    ]
    
    for i, (metric, formula) in enumerate(metrics, 4):
        dashboard_sheet[f'A{i}'] = metric
        dashboard_sheet[f'B{i}'] = formula
        dashboard_sheet[f'A{i}'].font = Font(bold=True)
    
    # Сохраняем файл
    filename = "Unit-экономика_клиника_мужского_здоровья.xlsx"
    wb.save(filename)
    print(f"Excel файл создан: {filename}")
    
    return filename

if __name__ == "__main__":
    create_excel_model()
