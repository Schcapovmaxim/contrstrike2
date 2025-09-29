import pandas as pd
from datetime import datetime, timedelta
import re
from dateutil import rrule


class WorkTimeCalculator:
    """Класс для расчета рабочего времени с учетом обеденного перерыва и сокращенных пятниц."""

    # Начало и конец рабочего дня
    START_MORNING = timedelta(hours=8, minutes=45)
    END_MORNING = timedelta(hours=13, minutes=0)
    START_AFTERNOON = timedelta(hours=14, minutes=0)
    END_AFTERNOON = timedelta(hours=18, minutes=0)
    END_AFTERNOON_FRIDAY = timedelta(hours=17, minutes=0)  # Ранний конец в пятницу

    # Длительность обеденного перерыва
    LUNCH_BREAK = timedelta(hours=1)

    def __init__(self):
        self.normative_hours = {
            0: self.calculate_normative_hours(0),  # Понедельник
            1: self.calculate_normative_hours(1),  # Вторник
            2: self.calculate_normative_hours(2),  # Среда
            3: self.calculate_normative_hours(3),  # Четверг
            4: self.calculate_normative_hours(4),  # Пятница
            5: timedelta(0),  # Суббота
            6: timedelta(0)  # Воскресенье
        }

    def calculate_normative_hours(self, weekday):
        """Вычисляет норматив рабочего времени для дня недели."""
        if weekday == 4:  # Пятница
            return (self.END_MORNING - self.START_MORNING) + \
                (self.END_AFTERNOON_FRIDAY - self.START_AFTERNOON)
        else:
            return (self.END_MORNING - self.START_MORNING) + \
                (self.END_AFTERNOON - self.START_AFTERNOON)


class Employee:
    """Класс для представления сотрудника и его проходов."""

    def __init__(self, name):
        self.name = name
        self.entries = []  # События входа
        self.exits = []  # События выхода
        self.work_days = set()  # Множество дней, когда сотрудник был на работе

    def add_event(self, time, event_type):
        """Добавляет событие входа или выхода."""
        if 'вход' in event_type.lower():
            self.entries.append(time)
            self.work_days.add(time.date())  # Добавляем день в множество рабочих дней
        elif 'вых' in event_type.lower():
            self.exits.append(time)
            self.work_days.add(time.date())  # Добавляем день в множество рабочих дней

    def calculate_work_time(self, calculator):
        """Вычисляет отработанное время за день с учетом обеденного перерыва."""
        total_work_time = timedelta(0)

        # Собираем все события в один список и сортируем по времени
        all_events = []
        for entry in self.entries:
            all_events.append(('вход', entry))
        for exit in self.exits:
            all_events.append(('выход', exit))

        # Сортируем события по времени
        all_events.sort(key=lambda x: x[1])

        # Обрабатываем события в хронологическом порядке
        current_start = None
        for event_type, event_time in all_events:
            if event_type == 'вход' and current_start is None:
                # Начало рабочего интервала
                current_start = event_time
            elif event_type == 'выход' and current_start is not None:
                # Конец рабочего интервала
                start = current_start
                end = event_time

                # Вычитаем обеденный перерыв, если он попадает в рабочий интервал
                lunch_start = datetime.combine(start.date(), datetime.min.time()).replace(hour=13, minute=0)
                lunch_end = datetime.combine(start.date(), datetime.min.time()).replace(hour=14, minute=0)

                if end <= lunch_start or start >= lunch_end:
                    # Интервал полностью вне обеда
                    work_time = end - start
                elif start < lunch_start and end > lunch_end:
                    # Интервал покрывает весь обед
                    work_time = (end - start) - (lunch_end - lunch_start)
                elif start < lunch_start and lunch_start < end <= lunch_end:
                    # Интервал заканчивается во время обеда
                    work_time = lunch_start - start
                elif lunch_start <= start < lunch_end and end > lunch_end:
                    # Интервал начинается во время обеда
                    work_time = end - lunch_end
                else:
                    # Интервал полностью внутри обеда
                    work_time = timedelta(0)

                total_work_time += work_time
                current_start = None  # Сбрасываем начало интервала

        return total_work_time


class TimeTracker:
    """Основной класс для обработки данных из Excel и расчета времени."""

    def __init__(self, file_path, start_date, end_date):
        self.file_path = file_path
        self.start_date = start_date
        self.end_date = end_date
        self.employees = {}
        self.calculator = WorkTimeCalculator()

    def is_anomalous_day(self, employee, date):
        """Проверяет, есть ли в указанный день аномалии в данных СКУД."""
        day_entries = [entry for entry in employee.entries if entry.date() == date]
        day_exits = [exit for exit in employee.exits if exit.date() == date]

        # Если нет событий - не аномалия
        if not day_entries and not day_exits:
            return False

        # Собираем все события дня в хронологическом порядке
        all_events = []
        for entry in day_entries:
            all_events.append(('вход', entry))
        for exit in day_exits:
            all_events.append(('выход', exit))

        all_events.sort(key=lambda x: x[1])

        # Проверяем аномалии
        current_state = None
        for event_type, event_time in all_events:
            if event_type == 'вход' and current_state == 'вход':
                return True  # Два входа подряд
            elif event_type == 'выход' and current_state == 'выход':
                return True  # Два выхода подряд
            elif event_type == 'выход' and current_state is None:
                return True  # Выход без предшествующего входа

            current_state = event_type

        # Проверяем, что последнее событие - выход
        if all_events and all_events[-1][0] == 'вход':
            return True  # Завершился входом без выхода

        return False
    def parse_datetime(self, date_str):
        """Парсит строку с датой и временем с учетом секунд после точки."""
        # Убираем лишние символы и пробелы
        cleaned_str = re.sub(r"[\'\u200e\u200f]", "", date_str).strip()

        # Заменяем множественные пробелы на один
        cleaned_str = re.sub(r'\s+', ' ', cleaned_str)

        # Разделяем строку на части
        parts = cleaned_str.split()

        if len(parts) < 2:
            print(f"Недостаточно частей в строке: {date_str}")
            return None

        # Извлекаем дату (первая часть)
        date_part = parts[0]

        # Обрабатываем время - объединяем все части времени
        time_parts = []
        for i in range(1, len(parts)):
            part = parts[i]
            # Если часть содержит ":" или ".", считаем ее частью времени
            if ':' in part or '.' in part:
                time_parts.append(part)
            else:
                # Если встретили не-временную часть (например, "Пт"), останавливаемся
                break

        # Объединяем части времени и убираем пробелы вокруг точки
        time_combined = ''.join(time_parts)

        # Заменяем пробел+точку на точку (исправляем "08:48 .05" → "08:48.05")
        time_combined = re.sub(r'\s+\.', '.', time_combined)

        # Если есть точка, обрабатываем как время с секундами
        if '.' in time_combined:
            time_parts_split = time_combined.split('.')
            time_main = time_parts_split[0]  # "08:48"
            time_seconds = time_parts_split[1][:2] if len(time_parts_split) > 1 else '00'  # Берем только первые 2 цифры

            # Формируем валидную строку времени
            time_str = f"{time_main}:{time_seconds}"
        else:
            # Если точки нет, используем как есть
            time_str = time_combined + ':00'  # Добавляем секунды по умолчанию

        # Собираем полную строку даты и времени
        datetime_str = f"{date_part} {time_str}"

        try:
            # Пробуем распарсить в разных форматах
            try:
                return datetime.strptime(datetime_str, "%Y-%m-%d %H:%M:%S")
            except ValueError:
                return datetime.strptime(datetime_str, "%Y-%m-%d %H:%M")
        except ValueError as e:
            print(f"Не удалось распарсить дату: {date_str}, ошибка: {e}")
            return None
    def load_data(self):
        """Загружает данные из Excel файла."""
        try:
            df = pd.read_excel(self.file_path)

            # Проверяем наличие нужных столбцов
            required_columns = ['ФИО', 'Место']
            for col in required_columns:
                if col not in df.columns:
                    print(f"Отсутствует необходимый столбец: {col}")
                    return

            # Обрабатываем каждую строку данных
            for index, row in df.iterrows():
                name = row['ФИО']
                if pd.isna(name):  # Пропускаем строки без имени
                    continue

                if name not in self.employees:
                    self.employees[name] = Employee(name)

                # Парсим дату и время из первого столбца
                first_column_value = str(row.iloc[0])
                event_time = self.parse_datetime(first_column_value)

                if event_time:
                    place = row['Место'] if 'Место' in row else ''
                    self.employees[name].add_event(event_time, place)
                else:
                    print(f"Не удалось распарсить дату в строке {index}: {first_column_value}")

            print(f"Загружено данных для {len(self.employees)} сотрудников")

        except Exception as e:
            print(f"Ошибка при загрузке данных: {e}")

    def get_all_work_days(self):
        """Возвращает все рабочие дни в указанном периоде (исключая выходные)."""
        work_days = []
        current_date = self.start_date

        while current_date <= self.end_date:
            # Пропускаем выходные (суббота=5, воскресенье=6)
            if current_date.weekday() < 5:
                work_days.append(current_date)
            current_date += timedelta(days=1)

        return work_days


    def calculate_overtime(self):
        """Рассчитывает переработки и недоработки для всех сотрудников."""
        results = []
        summary_results = []
        all_work_days = self.get_all_work_days()

        for employee_name, employee in self.employees.items():
            total_overtime = timedelta(0)
            total_undertime = timedelta(0)
            total_normative = timedelta(0)
            total_actual = timedelta(0)
            worked_days = 0
            missed_days = 0
            anomalous_days = 0

            # Для каждого рабочего дня в периоде
            for work_day in all_work_days:
                normative_time = self.calculator.normative_hours[work_day.weekday()]
                total_normative += normative_time

                if work_day.date() in employee.work_days:
                    worked_days += 1

                    # Проверяем аномалии в данных СКУД
                    is_anomalous = self.is_anomalous_day(employee, work_day.date())

                    if is_anomalous:
                        anomalous_days += 1
                        # АНОМАЛЬНЫЙ ДЕНЬ: считаем по нормативу
                        actual_time = normative_time
                        status = "Аномалия СКУД (учтен норматив)"
                        # Не добавляем ни в переработку, ни в недоработку
                    else:
                        # НОРМАЛЬНЫЙ ДЕНЬ: обычный расчет
                        day_employee = Employee(employee_name)

                        # Добавляем все события за этот день
                        for entry in employee.entries:
                            if entry.date() == work_day.date():
                                day_employee.add_event(entry, 'вход')
                        for exit in employee.exits:
                            if exit.date() == work_day.date():
                                day_employee.add_event(exit, 'выход')

                        # Вычисляем отработанное время
                        actual_time = day_employee.calculate_work_time(self.calculator)

                        # Сравниваем с нормативом
                        difference = actual_time - normative_time
                        if difference > timedelta(0):
                            status = f"Переработка: {difference}"
                            total_overtime += difference
                        elif difference < timedelta(0):
                            status = f"Недоработка: {abs(difference)}"
                            total_undertime += abs(difference)
                        else:
                            status = "Норма"

                    total_actual += actual_time
                else:
                    missed_days += 1
                    # Сотрудник не был на работе в этот день
                    actual_time = timedelta(0)
                    status = f"Не пришел (недоработка: {normative_time})"
                    total_undertime += normative_time

                results.append({
                    'Дата': work_day.date(),
                    'Сотрудник': employee_name,
                    'Отработано': str(actual_time),
                    'Норматив': str(normative_time),
                    'Статус': status,
                    'Аномалия': 'Да' if is_anomalous else 'Нет'
                })

            # Итоговый баланс
            total_balance = total_actual - total_normative

            # Форматируем баланс для отображения
            if total_balance < timedelta(0):
                balance_display = f"-{abs(total_balance)}"
            else:
                balance_display = str(total_balance)

            # Определяем общий статус
            if total_balance > timedelta(0):
                overall_status = "Переработка"
            elif total_balance < timedelta(0):
                overall_status = "Недоработка"
            else:
                overall_status = "Норма"

            summary_results.append({
                'Сотрудник': employee_name,
                'Отработано дней': worked_days,
                'Пропущено дней': missed_days,
                'Аномальных дней': anomalous_days,
                'Всего рабочих дней': len(all_work_days),
                'Общее отработанное время': str(total_actual),
                'Общее нормативное время': str(total_normative),
                'Суммарная переработка': str(total_overtime),
                'Суммарная недоработка': str(total_undertime),
                'Итоговый баланс': balance_display,
                'Статус': overall_status
            })

        return pd.DataFrame(results), pd.DataFrame(summary_results)


# Использование
if __name__ == "__main__":
    # Задаем период анализа
    start_date = datetime(2025, 2, 1)
    end_date = datetime(2025, 9, 1)

    # Исправляем путь к файлу
    tracker = TimeTracker(r'C:\Users\Haier\Desktop\skud.xlsx', start_date, end_date) #УКАЖИ СВОЙ ПУТЬ ДО ФАЙЛА

    tracker.load_data()
    detailed_results, summary_results = tracker.calculate_overtime()

    # Сохраняем результаты в файл с использованием openpyxl
    try:
        with pd.ExcelWriter('результаты_анализа.xlsx', engine='openpyxl') as writer:
            detailed_results.to_excel(writer, sheet_name='Детали по дням', index=False)
            summary_results.to_excel(writer, sheet_name='Общая статистика', index=False)
        print("Анализ завершен. Результаты сохранены в файл 'результаты_анализа.xlsx'")
    except Exception as e:
        print(f"Ошибка при сохранении в Excel: {e}")
        # Если не удалось сохранить в Excel, сохраним в CSV
        detailed_results.to_csv('результаты_анализа_детали.csv', index=False, encoding='utf-8-sig')
        summary_results.to_csv('результаты_анализа_общее.csv', index=False, encoding='utf-8-sig')
        print("Результаты сохранены в CSV файлы")

    # Выводим результаты в консоль
    print("\nДетальные результаты по дням:")
    print(detailed_results.to_string(index=False))

    print("\nОбщая статистика по сотрудникам:")
    print(summary_results.to_string(index=False))

    # Выводим краткую сводку
    print("\nКРАТКАЯ СВОДКА:")
    print("=" * 80)
    for _, row in summary_results.iterrows():
        balance_str = str(row['Итоговый баланс'])
        # Убираем лишние части из timedelta для лучшего отображения
        if 'd' in balance_str:
            d = balance_str[:(balance_str.index("d"))]
        else:
            d=0
        if "days" in balance_str:
            balance_str = balance_str.split(",")[1] if "," in balance_str else "0:00:00"
        print(f"{row['Сотрудник']}: {row['Статус']} ({d}{balance_str})")