import os
import re
import glob
import numpy as np
import pandas as pd

# 1. НАСТРОЙКА ПУТЕЙ
BASE_DIR = r"C:\Users\Daniil\Desktop\mag1\kursovaya_mag"
OUTPUT_EXCEL = os.path.join(BASE_DIR, "Сводная_база_ETL_чистая.xlsx")
OUTPUT_LOGINOM = os.path.join(BASE_DIR, "dataset_for_loginom.csv")

# Курс валюты для приведения тыс. EUR -> млн RUB
EUR_TO_RUB = 100.0

# 2. ТОЧНЫЙ ПОРЯДОК 10 ПОКАЗАТЕЛЕЙ В ОРИГИНАЛЬНОМ ДАМПЕ ЛИТВЫ (Блок 1: без НДС и акцизов)
LT_ORDERED_CODES = [
    "B_TO_E",          # 1. Промышленность (всего, разделы B-E)
    "B_TO_E_NOT_C19",  # 2. Промышленность без нефтепереработки
    "B_C_D",           # 3. Добыча, обработка и энергетика
    "B_C",             # 4. Добыча и обрабатывающие производства
    "B_C_NOT_C19",     # 5. Добыча и обработка без нефтепереработки
    "B",               # 6. Добыча полезных ископаемых
    "C",               # 7. Обрабатывающие производства
    "C_NOT_C19",     # 8. Обрабатывающие производства без нефтепереработки
    "D",               # 9. Обеспечение электрической энергией, газом и паром
    "E",               # 10. Водоснабжение; водоотведение и утилизация отходов
]

# 3. ЕДИНЫЙ СПРАВОЧНИК КЛАССИФИКАТОРА ОКВЭД 2 / NACE REV. 2
SECTOR_DICTIONARY = [
    # Базовые разделы (общие для РФ и Литвы)
    ("B", "Раздел", "Добыча полезных ископаемых", ["добыча полезных ископаемых"]),
    ("C", "Раздел", "Обрабатывающие производства", ["обрабатывающие производства"]),
    ("D", "Раздел", "Обеспечение электрической энергией, газом и паром", ["обеспечение электрической энергией"]),
    ("E", "Раздел", "Водоснабжение; водоотведение и утилизация отходов", ["водоснабжение"]),

    # Подотрасли ОКВЭД 2 (для регионов РФ)
    ("C10", "Подотрасль", "Производство пищевых продуктов", ["пищевых продуктов"]),
    ("C11", "Подотрасль", "Производство напитков", ["напитков"]),
    ("C13", "Подотрасль", "Производство текстильных изделий", ["текстильных изделий"]),
    ("C14", "Подотрасль", "Производство одежды", ["одежды"]),
    ("C15", "Подотрасль", "Производство кожи и изделий из кожи", ["кожи и изделий"]),
    ("C16", "Подотрасль", "Обработка древесины и производство изделий из дерева", ["обработка древесины"]),
    ("C17", "Подотрасль", "Производство бумаги и бумажных изделий", ["бумаги и бумажных"]),
    ("C18", "Подотрасль", "Деятельность полиграфическая и копирование носителей", ["полиграфическая"]),
    ("C20", "Подотрасль", "Производство химических веществ и химических продуктов", ["химических веществ"]),
    ("C21", "Подотрасль", "Производство лекарственных средств и материалов", ["лекарственных средств"]),
    ("C22", "Подотрасль", "Производство резиновых и пластмассовых изделий", ["резиновых и пластмассовых"]),
    ("C23", "Подотрасль", "Производство прочей неметаллической минеральной продукции", ["неметаллической минеральной"]),
    ("C24", "Подотрасль", "Производство металлургическое", ["металлургическое"]),
    ("C25", "Подотрасль", "Производство готовых металлических изделий", ["готовых металлических"]),
    ("C26", "Подотрасль", "Производство компьютеров, электронных и оптических изделий", ["компьютеров, электронных"]),
    ("C27", "Подотрасль", "Производство электрического оборудования", ["электрического оборудования"]),
    ("C28", "Подотрасль", "Производство машин и оборудования (не вкл. в др. группировки)", ["не включенных в другие группировки"]),
    ("C29", "Подотрасль", "Производство автотранспортных средств, прицепов и полуприцепов", ["автотранспортных средств"]),
    ("C30", "Подотрасль", "Производство прочих транспортных средств и оборудования", ["прочих транспортных средств"]),
    ("C31", "Подотрасль", "Производство мебели", ["мебели"]),
    ("C32", "Подотрасль", "Производство прочих готовых изделий", ["прочих готовых изделий"]),
    ("C33", "Подотрасль", "Ремонт и монтаж машин и оборудования", ["ремонт и монтаж"]),
    ("D35.1", "Подотрасль", "Производство, передача и распределение электроэнергии", ["передача и распределение электроэнергии"]),
    ("D35.3", "Подотрасль", "Производство, передача и распределение пара и горячей воды", ["передача и распределение пара"]),

    # Специфические агрегаты европейской статистики (Литва)
    ("B_TO_E", "Спец. агрегат Литвы", "Промышленность (всего, разделы B–E)", []),
    ("B_TO_E_NOT_C19", "Спец. агрегат Литвы", "Промышленность без нефтепереработки (без C19)", []),
    ("B_C_D", "Спец. агрегат Литвы", "Добыча, обработка и энергетика (разделы B–D)", []),
    ("B_C", "Спец. агрегат Литвы", "Добыча и обрабатывающие производства (разделы B–C)", []),
    ("B_C_NOT_C19", "Спец. агрегат Литвы", "Добыча и обработка без нефтепереработки (без C19)", []),
    ("C_NOT_C19", "Спец. агрегат Литвы", "Обрабатывающие производства без нефтепереработки (без C19)", []),
]

CODE_TO_INFO = {code: (lvl, name) for code, lvl, name, _ in SECTOR_DICTIONARY}


def extract_lithuania_clean(folder):
    """Парсинг чистого дампа Statistics Lithuania (lithuania.txt) без сдвига столбцов"""
    lt_path = os.path.join(folder, "lithuania.txt")
    if not os.path.exists(lt_path):
        raise FileNotFoundError("Создайте файл lithuania.txt в папке проекта и вставьте туда текст статистики Литвы!")

    print(f"[IDC] Парсинг чистого источника Литвы: {os.path.basename(lt_path)}")
    try:
        with open(lt_path, "r", encoding="utf-8") as f:
            lines = [line.strip() for line in f if line.strip()]
    except UnicodeDecodeError:
        with open(lt_path, "r", encoding="cp1251") as f:
            lines = [line.strip() for line in f if line.strip()]

    records = []
    current_period = None
    period_values = []

    for line in lines:
        # Ищем маркер месяца формата 2026M10
        if re.match(r"^\d{4}M\d{2}$", line):
            # Сохраняем предыдущий месяц (берём первые 10 значений — цены без НДС и акцизов)
            if current_period and len(period_values) >= 10:
                parts = current_period.split("M")
                year = int(parts[0])
                month = int(parts[1])
                for idx, code in enumerate(LT_ORDERED_CODES):
                    lvl, clean_name = CODE_TO_INFO[code]
                    val_mln_rub = round((period_values[idx] * EUR_TO_RUB) / 1000.0, 2)
                    records.append({
                        "Период": f"{year}-{str(month).zfill(2)}",
                        "Год": year,
                        "Месяц": month,
                        "Территория": "Литва",
                        "Код_сектора": code,
                        "Уровень": lvl,
                        "Сектор экономики": clean_name,
                        "Показатель": "Объём промышленного производства",
                        "Значение": val_mln_rub,
                        "Единица измерения": "млн руб.",
                        "Источник": "Департамент статистики Литвы"
                    })
            current_period = line
            period_values = []
        elif current_period and re.match(r"^[\d,]+$", line):
            # Убираем запятые-разделители тысяч (например, "2,805,025" -> 2805025.0)
            num_val = float(line.replace(",", ""))
            period_values.append(num_val)

    # Сохраняем последний месяц в файле (2023M11)
    if current_period and len(period_values) >= 10:
        parts = current_period.split("M")
        year = int(parts[0])
        month = int(parts[1])
        for idx, code in enumerate(LT_ORDERED_CODES):
            lvl, clean_name = CODE_TO_INFO[code]
            val_mln_rub = round((period_values[idx] * EUR_TO_RUB) / 1000.0, 2)
            records.append({
                "Период": f"{year}-{str(month).zfill(2)}",
                "Год": year,
                "Месяц": month,
                "Территория": "Литва",
                "Код_сектора": code,
                "Уровень": lvl,
                "Сектор экономики": clean_name,
                "Показатель": "Объём промышленного производства",
                "Значение": val_mln_rub,
                "Единица измерения": "млн руб.",
                "Источник": "Департамент статистики Литвы"
            })

    df = pd.DataFrame(records)
    df.sort_values(["Код_сектора", "Год", "Месяц"], inplace=True)
    # Цепной темп роста (текущий месяц к предыдущему в %)
    df["Темп_роста_%"] = (df.groupby("Код_сектора")["Значение"].pct_change() * 100 + 100).round(1)

    # Агрегация за Январь–сентябрь 2026 (9 месяцев) для сопоставления с РФ
    df_9m = df[(df["Год"] == 2026) & (df["Месяц"] <= 9)].copy()
    grouped_9m = df_9m.groupby(
        ["Территория", "Код_сектора", "Уровень", "Сектор экономики", "Показатель", "Единица измерения", "Источник"],
        as_index=False
    )["Значение"].sum()
    grouped_9m["Период"] = "Январь-сентябрь 2026"
    grouped_9m["Год"] = 2026
    grouped_9m["Месяц"] = 9
    grouped_9m["Темп_роста_%"] = np.nan

    cols_order = [
        "Период", "Год", "Месяц", "Территория", "Код_сектора", "Уровень",
        "Сектор экономики", "Показатель", "Значение", "Темп_роста_%", "Единица измерения", "Источник"
    ]
    return df[cols_order], grouped_9m[cols_order]


def extract_rf_from_txt(folder):
    """Автоматический парсинг текстовых файлов Калининграда и Смоленска"""
    txt_files = [
        f for f in sorted(glob.glob(os.path.join(folder, "*.txt")))
        if "lithuania" not in os.path.basename(f).lower()
    ]
    extracted_records = []

    STOP_PHRASES = [
        "объем отгруженных товаров", "и услуг по основным", "в действующих ценах",
        "январь-сентябрь", "млн", "рублей", "в % к", "январю", "2025", "2026",
        "из них:", "в том числе:", "смоленская область", "калининградская область"
    ]

    for txt_path in txt_files:
        fname = os.path.basename(txt_path).lower()
        if "kaliningrad" in fname:
            territory, source = "Калининградская область", "Калининградстат"
        elif "smolensk" in fname:
            territory, source = "Смоленская область", "Смоленскстат"
        else:
            continue

            print(f"[IDC] Парсинг текстового источника: {os.path.basename(txt_path)} ({territory})")
        try:
            with open(txt_path, "r", encoding="utf-8") as f:
                lines = f.readlines()
        except UnicodeDecodeError:
            with open(txt_path, "r", encoding="cp1251") as f:
                lines = f.readlines()

        text_buffer = ""
        for raw_line in lines:
            line = re.sub(r"\s+", " ", raw_line).strip()
            if not line:
                continue

            low = line.lower()
            if re.match(r"^\d+$", line) or any(sp in low for sp in STOP_PHRASES):
                text_buffer = ""
                continue

            match_two = re.search(
                r"^(.*?)\s+(\d+(?:\s\d{3})*[\.,]\d+)\s+(\d+[\.,]\d+|в\s*\d+[\.,]\d+\s*р\.?)$",
                line,
                re.IGNORECASE
            )
            match_one = re.search(r"^(.*?)\s+(\d+(?:\s\d{3})*[\.,]\d+)$", line)

            if match_two:
                label_part = match_two.group(1).strip()
                val_mln = float(match_two.group(2).replace(" ", "").replace(",", "."))
                gr_raw = match_two.group(3).lower().replace(" ", "").replace(",", ".")
                if "р" in gr_raw:
                    mult = float(re.sub(r"[^\d\.]", "", gr_raw).rstrip("."))
                    growth_val = round(mult * 100.0, 1)
                else:
                    growth_val = float(gr_raw)
                full_label = re.sub(r"\s+", " ", f"{text_buffer} {label_part}").strip().lower()
                text_buffer = ""
            elif match_one:
                label_part = match_one.group(1).strip()
                val_mln = float(match_one.group(2).replace(" ", "").replace(",", "."))
                full_label = re.sub(r"\s+", " ", f"{text_buffer} {label_part}").strip().lower()
                text_buffer = ""
                growth_val = np.nan
            else:
                text_buffer = re.sub(r"\s+", " ", f"{text_buffer} {line}").strip()
                continue

            for code, level, clean_name, keywords in SECTOR_DICTIONARY:
                if keywords and any(kw in full_label for kw in keywords):
                    extracted_records.append({
                        "Период": "Январь-сентябрь 2026",
                        "Год": 2026,
                        "Месяц": 9,
                        "Территория": territory,
                        "Код_сектора": code,
                        "Уровень": level,
                        "Сектор экономики": clean_name,
                        "Показатель": "Объём промышленного производства",
                        "Значение": val_mln,
                        "Темп_роста_%": growth_val,
                        "Единица измерения": "млн руб.",
                        "Источник": source
                    })
                    break

    df_rf = pd.DataFrame(extracted_records)
    if not df_rf.empty:
        df_rf.drop_duplicates(subset=["Территория", "Код_сектора"], keep="first", inplace=True)
    return df_rf


def build_comparative_matrix(lt_9m_df, rf_df):
    """Строит чистую сравнительную матрицу по 34 отраслям и агрегатам с выводами"""
    lt_map = dict(zip(lt_9m_df["Код_сектора"], lt_9m_df["Значение"]))
    kld_df = rf_df[rf_df["Территория"] == "Калининградская область"]
    smo_df = rf_df[rf_df["Территория"] == "Смоленская область"]

    kld_val_map = dict(zip(kld_df["Код_сектора"], kld_df["Значение"]))
    kld_gr_map = dict(zip(kld_df["Код_сектора"], kld_df["Темп_роста_%"]))
    smo_val_map = dict(zip(smo_df["Код_сектора"], smo_df["Значение"]))
    smo_gr_map = dict(zip(smo_df["Код_сектора"], smo_df["Темп_роста_%"]))

    matrix_rows = []
    for code, level, name, _ in SECTOR_DICTIONARY:
        lt_v = lt_map.get(code, np.nan)
        kld_v = kld_val_map.get(code, np.nan)
        smo_v = smo_val_map.get(code, np.nan)

        if pd.isna(lt_v) and pd.isna(kld_v) and pd.isna(smo_v):
            continue

        has_lt = pd.notna(lt_v) and lt_v > 0
        has_kld = pd.notna(kld_v) and kld_v > 0
        has_smo = pd.notna(smo_v) and smo_v > 0

        if has_lt and has_kld and has_smo:
            cov = "Общая для всех 3 субъектов (Литва + КЛД + СМО)"
        elif has_lt and not has_kld and not has_smo:
            cov = "Специфический агрегат только для Литвы"
        elif has_smo and not has_kld and not has_lt:
            cov = "Уникально для Смоленской области"
        elif has_kld and not has_smo and not has_lt:
            cov = "Уникально для Калининградской области"
        else:
            cov = "Только регионы РФ (КЛД + СМО)"

        matrix_rows.append({
            "Код_отрасли": code,
            "Уровень": level,
            "Охват_субъектов": cov,
            "Отрасль_или_подотрасль": name,
            "Литва_млн_руб": round(lt_v, 2) if pd.notna(lt_v) else None,
            "Калининград_млн_руб": round(kld_v, 2) if pd.notna(kld_v) else 0.0,
            "Калининград_темп_%": kld_gr_map.get(code, None),
            "Смоленск_млн_руб": round(smo_v, 2) if pd.notna(smo_v) else 0.0,
            "Смоленск_темп_%": smo_gr_map.get(code, None),
        })

    df_mat = pd.DataFrame(matrix_rows)

    tot_lt = df_mat[df_mat["Код_отрасли"].isin(["B", "C", "D", "E"])]["Литва_млн_руб"].sum()
    tot_kld = df_mat[df_mat["Код_отрасли"].isin(["B", "C", "D", "E"])]["Калининград_млн_руб"].sum()
    tot_smo = df_mat[df_mat["Код_отрасли"].isin(["B", "C", "D", "E"])]["Смоленск_млн_руб"].sum()

    df_mat["Доля_Литва_%"] = (df_mat["Литва_млн_руб"] / tot_lt * 100).round(2) if tot_lt > 0 else np.nan
    df_mat["Доля_КЛД_%"] = (df_mat["Калининград_млн_руб"] / tot_kld * 100).round(2) if tot_kld > 0 else np.nan
    df_mat["Доля_СМО_%"] = (df_mat["Смоленск_млн_руб"] / tot_smo * 100).round(2) if tot_smo > 0 else np.nan

    def generate_conclusion(r):
        cov = r["Охват_субъектов"]
        kld, smo, lt = r["Калининград_млн_руб"], r["Смоленск_млн_руб"], r["Литва_млн_руб"]
        if "только для Литвы" in cov:
            return f"Показатель рассчитывается только в статистике Литвы ({lt:,.1f} млн руб.); в РФ отдельно не выделяется."
        if "Уникально для Смоленской" in cov:
            return f"Развито в Смоленской обл. ({smo:,.1f} млн руб.); в Калининградской обл. и детализации Литвы отсутствует."
        if "Уникально для Калининградской" in cov:
            return f"Развито в Калининградской обл. ({kld:,.1f} млн руб.); в Смоленской обл. и детализации Литвы отсутствует."
        if "Общая для всех 3" in cov:
            return f"Базовый раздел: Литва — {lt:,.1f}, КЛД — {kld:,.1f}, СМО — {smo:,.1f} млн руб."
        if pd.notna(kld) and pd.notna(smo) and smo > 0 and kld > smo * 1.8:
            return f"Специализация Калининградской обл. (выше Смоленской в {kld / smo:.1f} раза)."
        if pd.notna(kld) and pd.notna(smo) and kld > 0 and smo > kld * 1.8:
            return f"Специализация Смоленской обл. (выше Калининградской в {smo / kld:.1f} раза)."
        return "Сопоставимый уровень развития в Смоленской и Калининградской областях."

    df_mat["Аналитический_вывод"] = df_mat.apply(generate_conclusion, axis=1)
    return df_mat


if __name__ == "__main__":
    print("=== ЗАПУСК ЧИСТОГО ETL-КОНВЕЙЕРА ===")
    lt_full_ru, lt_9m_ru = extract_lithuania_clean(BASE_DIR)
    rf_long_ru = extract_rf_from_txt(BASE_DIR)

    print(f"[STCF] Литва: {len(lt_full_ru)} полных записей (36 мес. x 10 кодов) / {len(lt_9m_ru)} за 9 мес.")
    print(f"[STCF] Регионы РФ: {len(rf_long_ru)} записей (КЛД: {len(rf_long_ru[rf_long_ru['Территория']=='Калининградская область'])}, СМО: {len(rf_long_ru[rf_long_ru['Территория']=='Смоленская область'])})")

    # Контрольная проверка суммы разделов B+C+D+E по Литве за 9 мес. 2026
    sum_be = lt_9m_ru[lt_9m_ru["Код_сектора"].isin(["B", "C", "D", "E"])]["Значение"].sum()
    tot_be = float(lt_9m_ru[lt_9m_ru["Код_сектора"] == "B_TO_E"]["Значение"].iloc[0])

    print(f"[STIN] Контрольная проверка Литвы (B+C+D+E vs B_TO_E): {sum_be:,.2f} == {tot_be:,.2f} млн руб.")

    full_dataset = pd.concat([lt_full_ru, rf_long_ru], ignore_index=True)
    period_9m_dataset = pd.concat([lt_9m_ru, rf_long_ru], ignore_index=True)
    analytical_matrix = build_comparative_matrix(lt_9m_ru, rf_long_ru)

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        analytical_matrix.to_excel(writer, sheet_name="Матрица_сравнения_отраслей", index=False)
        period_9m_dataset.to_excel(writer, sheet_name="Витрина_9мес_все_субъекты", index=False)
        full_dataset.to_excel(writer, sheet_name="Полная_база_данных", index=False)

    try:
        full_dataset.to_csv(OUTPUT_LOGINOM, index=False, encoding="utf-8-sig", sep=";")
        csv_msg = OUTPUT_LOGINOM
    except PermissionError:
        alt_csv = os.path.join(BASE_DIR, "dataset_for_loginom_clean.csv")
        full_dataset.to_csv(alt_csv, index=False, encoding="utf-8-sig", sep=";")
        csv_msg = alt_csv

    print(f"\n[ГОТОВО] Чистая книга Excel: {OUTPUT_EXCEL}")
    print(f"[ГОТОВО] Чистый датасет для Loginom: {csv_msg} ({len(full_dataset)} строк)")

