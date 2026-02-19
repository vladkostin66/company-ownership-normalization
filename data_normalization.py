
import pandas as pd
import re
import os

file_name = [f for f in os.listdir() if (f.endswith('.xlsx') or f.endswith('.xls')) and 'report' in f.lower()][0]

# читаем Excel файл

df = pd.read_excel(file_name)
headers = df.columns[0].split(',')
df = df.iloc[:, 0].str.split(',', expand=True)
df.columns = headers
df.columns = df.columns.astype(str).str.strip()

# фильтруем пустые ИНН (учитываем NaN и пустые строки)
empty_inn = df[df['INN_company'].isna()]

# сохраняем результат в новый файл
empty_inn.to_csv('empty_inn_list.csv', index=False)

print("Записи с пустыми ИНН:")
print(empty_inn)

# --- ОЧИСТКА И НОРМАЛИЗАЦИЯ ДАННЫХ

# приводим ФИО к формату: Фамилия И.О.
def normalize_fio(fio_string):
    if pd.isna(fio_string) or str(fio_string).strip() == "":
        return None
    # избавляемся от лишних пробелов по краям
    fio_string = str(fio_string).strip()
    # убираем лишние точки, символы, запятые
    words = re.findall(r'[А-ЯЁа-яё]+', fio_string)

    if not words:
        return None

    # приводим ФИО к формату Фамилия И.О.
    if len(words) >= 3:
        # вариант: Иванов Иван Иванович -> Иванов И.И.
        surname = words[0].capitalize() # делает первую букву строки заглавной
        name_initial = words[1][0].upper() # переводит 2-ю строку в верхний регистр
        patronymic_initial = words[2][0].upper() # переводит 3-ю строку в верхний регистр
        return f"{surname} {name_initial}. {patronymic_initial}." # переводим строку под формат Фамилия. И.О.

    elif len(words) == 2:

        # вариант Иванов Иван(если нет отчества) -> Иванов И.
        surname = words[0].capitalize()
        name_initial = words[1][0].upper()
        return f"{surname} {name_initial}."

    elif len(words) == 1:
        surname = words[0].capitalize()
        return f"{surname}"
    return fio_string
# применяем нашу функцию
df["FIO_owner"] = df["FIO_owner"].apply(normalize_fio)


# приводим название компании в единый вид(без кавычек, пробелов)
def normalize_company(company_string):
    if pd.isna(company_string) or str(company_string).strip() == "":
        return None

    company_string = str(company_string).strip() # убираем пробелы по краям
    company_string = re.sub(r'[\"\'«»„“]', '', company_string) # убираем кавычки
    company_string = re.sub(r'\s+', ' ', company_string) # убираем двойные тройные пробелы и заменяем на один пробел

    return company_string
# применяем нашу функцию
df["Company_name"] = df["Company_name"].apply(normalize_company)

# приводим строки с ИНН в строковый тип данных
def normalize_inn(inn_string):
    # превращаем в число
    num = pd.to_numeric(inn_string, errors='coerce')

    if pd.isna(num):
        # просто вытягиваем все цифры, которые там есть
        inn_raw = "".join(re.findall(r'\d', str(inn_string)))
    else:
        #  Если это число — превращаем в строку (без .0)
        inn_raw = str(int(num))

    # 2. проверка на пустоту
    if not inn_raw or inn_raw.strip('0') == "":
        return None

    # 3. возвращаем ведущие нули (важно для Москвы и регионов)
    # Если цифр до 10 — дополняем до 10 (юр.лица), если больше — до 12 (ИП)
    if len(inn_raw) <= 10:
        return inn_raw.zfill(10)
    else:
        return inn_raw.zfill(12)

# применяем нашу функцию к колонке, чтобы почистить ее
df["INN_company"] = df["INN_company"].apply(normalize_inn)

# ищем пустые значения в очищенной колонке
empty_inn = df[df["INN_company"].isna()].copy()
# сохраняем результат
empty_inn.to_csv("empty_inn_list.csv", index=False)
print("Строки с пустыми ИНН после очистки:")
print(empty_inn)


def normalize_ownership(owner_string):
    # проверка на пустоту
    if pd.isna(owner_string) or str(owner_string).strip() == "":
        return 0.0

    # проверяем наличие знака %
    has_percent_symbol = "%" in str(owner_string)
    value = str(owner_string).replace("%", "").replace(",", ".").strip()

    # превращаем в число через
    num = pd.to_numeric(value, errors='coerce')

    # Если в ячейке был текст и pandas вернул NaN — отдаем 0.0
    if pd.isna(num):
        return 0.0

    if not has_percent_symbol and num <= 1.0:
        num = num * 100

    return round(float(num), 2)

# помещаем пустые значения в отдельный столбец перед их заменой на 0.0
df['Ownership_is_missing'] = df['Ownership'].isna() | (df['Ownership'].astype(str).str.strip() == "")
# применяем нашу функцию
df['Ownership'] = df['Ownership'].apply(normalize_ownership)
print("Строки с пустыми значениями в долях:")
print(df[df['Ownership_is_missing'] == True])

# приводим даты к единому формату: YYYY-MM-DD
df['Ownership_date'] = pd.to_datetime(df['Ownership_date'], dayfirst=True, errors='coerce')

# приводим даты в строку и в нужный формат
df['Ownership_date'] = df['Ownership_date'].dt.strftime('%Y-%m-%d')

print("Даты приведены к формату YYYY-MM-DD:")
print(df[['FIO_owner', 'Ownership_date']].head())

# сохраняем наш результат
df.to_csv('cleansed_data_stage_1.csv', index=False)
print("\nОбщий файл с очищенными данными сохранен: cleansed_data_stage_1.csv")


# ---- АНАЛИЗ ДАННЫХ ----

# группируем по ИНН и названию, считаем сумму долей
company_check = df.groupby(["INN_company", "Company_name"])["Ownership"].sum().reset_index()

# ищем компании, где суммарная доля владения > 100%
excessive_ownership = company_check[company_check["Ownership"] > 100.001]

if not excessive_ownership.empty:
    print("Найдены компании с суммарной долей владения > 100%")
    print(excessive_ownership)
else:
    print("Все чисто!")

# ищем компании, где менялись доли во времени

# если уникальных значений больше 1 — значит, в разные даты доля была разной
history_check = (df.dropna(subset=['FIO_owner']).groupby(['INN_company', 'Company_name', 'FIO_owner'])['Ownership']
                 .nunique().reset_index())

# фильтруем только те записи, где количество уникальных долей > 1
changed_shares = history_check[history_check['Ownership'] > 1]

if not changed_shares.empty:
    print("Найдены изменения долей во времени:")
    # оставляем только нужные колонки и убираем дубликаты для чистого списка
    report = changed_shares[['Company_name', 'FIO_owner']].drop_duplicates()
    print(report.to_string(index=False)) # выводим аккуратную табличку без индексов
else:
    print("Изменений долей не обнаружено.")

# ищем владельцев, участвующих более чем в одной компании

multi_owner_check = df.dropna(subset=['FIO_owner']).groupby("FIO_owner")["INN_company"].nunique().reset_index()

# оставляем только тех, у кого больше 1 компании
multi_owners = multi_owner_check[multi_owner_check['INN_company'] > 1]

if not multi_owners.empty:
    print("Найдены владельцы нескольких компаний:")
    print(multi_owners.to_string(index=False))

output_file = 'cleansed_data_final.xlsx'
df.to_excel(output_file, index=False)
import os
os.startfile(output_file)