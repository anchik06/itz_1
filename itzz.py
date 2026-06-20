import pandas as pd

#указываем пути к исходным файлам
file_autumn = 'Список 15вар - осень.xls'
file_spring = 'Список 15вар - весна.xls'
file_last_year = 'нагрузка- вар2-ТиСАПРМП-2023-2024.xlsx'
output_file = 'Сводный_файл_текущего_года.xlsx'
#читаем файлы осени и весны (для .xls используем xlrd)
df_autumn = pd.read_excel(file_autumn, engine='xlrd')
df_spring = pd.read_excel(file_spring, engine='xlrd')

#читаем файл прошлого года
df_last_year = pd.read_excel(file_last_year, sheet_name='Нагрузка', engine='openpyxl')

#задача 2
#добавляем столбец семестр в оба файла текущего года
df_autumn['семестр'] = 'осень'
df_spring['семестр'] = 'весна'

#добавляем пустые столбцы для будущей сводной информации
for col in ['осень', 'весна', 'всего', '830', 'ПР']:
    if col not in df_autumn.columns:
        df_autumn[col] = None
    if col not in df_spring.columns:
        df_spring[col] = None

#задаем итоговый порядок столбцов (как в общем файле)
target_columns = [
    'семестр', 'Дисциплина', 'Вид нагрузки', 'Группы', 'Нагрузка',
    'Поток', 'Количества часов по УП', 'Табельный №', 'ФИО', 'Должность',
    'Желаемая аудитория', 'Описание (пожелания по дням недели, времени, требования по техническому обеспечению аудитории)',
    'осень', 'весна', 'всего', '830', 'ПР'
]

#оставляем только нужные столбцы из обоих файлов
cols_to_use = [c for c in target_columns if c in df_autumn.columns]
df_autumn = df_autumn[cols_to_use]
df_spring = df_spring[cols_to_use]

#склеиваем осень и весну в один сводный файл
df_current = pd.concat([df_autumn, df_spring], ignore_index=True)

#удаляем строки дубли заголовков и пустые строки
df_current = df_current[df_current['Дисциплина'] != 'Дисциплина']
df_current = df_current.dropna(subset=['Дисциплина'])
df_current = df_current.dropna(how='all').reset_index(drop=True)

#сохраняем сводный файл текущего года
df_current.to_excel(output_file, index=False, engine='openpyxl')

print(f"сводный файл сохранен: '{output_file}'")
print(f"всего строк нагрузки: {len(df_current)}")

#задание 3
#читаем только что созданный сводный файл текущего года
df_current = pd.read_excel(output_file, engine='openpyxl')

#чистим файл прошлого года от дублей заголовков и пустых строк
df_last_year = df_last_year[df_last_year['Дисциплина'] != 'Дисциплина']
df_last_year = df_last_year.dropna(subset=['Дисциплина'])
df_last_year = df_last_year.dropna(how='all').reset_index(drop=True)

#функция нормализации строк для корректного сравнения
def normalize(val):
    if pd.isna(val):
        return ''
    return str(val).strip().lower()

#создаем ключи сопоставления для текущего года
df_current['ключ_сопоставления'] = (
    df_current['Дисциплина'].apply(normalize) + '||' +
    df_current['Вид нагрузки'].apply(normalize) + '||' +
    df_current['Группы'].apply(normalize)
)

#создаем ключи сопоставления для прошлого года
df_last_year['ключ_сопоставления'] = (
    df_last_year['Дисциплина'].apply(normalize) + '||' +
    df_last_year['Вид нагрузки'].apply(normalize) + '||' +
    df_last_year['Группы'].apply(normalize)
)

#строим словарь для быстрого поиска. ключ - список индексов строк прошлого года
#список нужен, т.к. одна строка может быть разделена между несколькими преподавателями
last_year_dict = {}
for idx, row in df_last_year.iterrows():
    key = row['ключ_сопоставления']
    if key not in last_year_dict:
        last_year_dict[key] = []
    last_year_dict[key].append(idx)

#добавляем колонки для результатов сопоставления
df_current['найдено_в_прошлом'] = False
df_current['индексы_прошлого'] = None

#проходим по каждой строке текущего года и ищем соответствие
matched_count = 0
for idx, row in df_current.iterrows():
    key = row['ключ_сопоставления']
    if key in last_year_dict:
        df_current.at[idx, 'найдено_в_прошлом'] = True
        df_current.at[idx, 'индексы_прошлого'] = last_year_dict[key]
        matched_count += 1

#удаляем временный столбец с ключом - он больше не нужен
df_current = df_current.drop(columns=['ключ_сопоставления'])
#сохраняем итоговый файл с результатами сопоставления
df_current.to_excel(output_file, index=False, engine='openpyxl')

#выводим статистику по задаче 3
print(f"найдено совпадений с прошлым годом: {matched_count}")
print(f"не найдено совпадений: {len(df_current) - matched_count}")
print(f"процент покрытия: {matched_count / len(df_current) * 100:.1f}%")
print(f"результат сохранен в: '{output_file}'")