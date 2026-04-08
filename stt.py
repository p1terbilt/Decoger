import streamlit as st
import pandas as pd
import re
from io import BytesIO, StringIO

# ------------------------------------------------------------
# Стандартные имена столбцов (если в файле нет заголовков)
# ------------------------------------------------------------
DEFAULT_COLUMN_NAMES = [
    "MUK", "SRI", "MU", "GIR", "MK", "UD", "KV", "ADMR", "LESB", "REL",
    "FZ", "AKTM", "MKIM", "EKSP", "SKNR", "PL", "ZK", "ZKG", "UKAT", "SKP",
    "EKS", "POLL", "AUJL", "ERR", "LAIP", "UP1", "UP1P", "PTK1", "UP2", "PTK2",
    "UP3", "PTK3", "MR", "VMR", "BON", "MTIP", "DTG", "KMET", "KSK", "PKSK",
    "DP", "SUVL", "SVTB", "SVTL", "SUX", "NE2A", "AGR", "STUR", "USEK", "KAK",
    "AKL", "RENTA", "ARD1", "KF1", "MR1", "AMZ1", "H1", "D1", "PSP1", "KIL1",
    "SKAL1", "SPS1", "TUR1H1", "ARD2", "KF2", "MR2", "AMZ2", "H2", "D2", "PSP2",
    "KIL2", "SKAL2", "SPS2", "TUR1H2", "ARD3", "KF3", "MR3", "AMZ3", "H3", "D3",
    "PSP3", "KIL3", "SKAL3", "SPS3", "TUR1H3", "ARD4", "KF4", "MR4", "AMZ4", "H4",
    "D4", "PSP4", "KIL4", "SKAL4", "SPS4", "TUR1H4", "ARD5", "KF5", "MR5", "AMZ5",
    "H5", "D5", "PSP5", "KIL5", "SKAL5", "SPS5", "TUR1H5", "ARD6", "KF6", "MR6",
    "AMZ6", "H6", "D6", "PSP6", "KIL6", "SKAL6", "SPS6", "TUR1H6", "ARD7", "KF7",
    "MR7", "AMZ7", "H7", "D7", "PSP7", "KIL7", "SKAL7", "SPS7", "TUR1H7", "ARD8",
    "KF8", "MR8", "AMZ8", "H8", "D8", "PSP8", "KIL8", "SKAL8", "SPS8", "TUR1H8",
    "ARD9", "KF9", "MR9", "AMZ9", "H9", "D9", "PSP9", "KIL9", "SKAL9", "SPS9",
    "TUR1H9", "ARD10", "KF10", "MR10", "AMZ10", "H10", "D10", "PSP10", "KIL10",
    "SKAL10", "SPS10", "TUR1H10", "KOL31", "H31", "AMZ31", "KF131", "MR131",
    "KF231", "MR231", "KF331", "MR331", "OP31", "STG32", "MR132", "MR232", "MR332",
    "M1", "DM11", "DM12", "DM13", "DM14", "DM15", "DM16", "DM17", "DM18", "M2",
    "DM21", "DM22", "DM23", "DM24", "DM25", "DM26", "DM27", "DM28", "M3", "DM31",
    "DM32", "DM33", "DM34", "DM35", "DM36", "DM37", "DM38", "M4", "DM41", "DM42",
    "DM43", "DM44", "DM45", "DM46", "DM47", "DM48", "M5", "DM51", "DM52", "DM53",
    "DM54", "DM55", "DM56", "DM57", "DM58", "M6", "DM61", "DM62", "DM63", "DM64",
    "DM65", "DM66", "DM67", "DM68", "M7", "DM71", "DM72", "DM73", "DM74", "DM75",
    "DM76", "DM77", "DM78", "M8", "DM81", "DM82", "DM83", "DM84", "DM85", "DM86",
    "DM87", "DM88", "KL", "ZK_txt", "layer", "path"
]

# ------------------------------------------------------------
# Соответствия: мнемоника -> имя листа справочника
# (для декодирования семантических кодов)
# ------------------------------------------------------------
MNEMONIC_TO_SHEET = {
    "SRI": "constituentEntity",
    "MU": "forestry",
    "GIR": "districtForestries",
    "MK": "purposeForests",
    "SKP": "nameProtectedForests",
    "ZK": "landType",
    "MR": "treeNew",
    "VMR": "treeNew",
    "BON": "bonitet",
    "MTIP": "typeForest",
    "DTG": "typeForestConditions",
    "AGR": "ageGroup",
    "USEK": "farms",
    "PSP1": "marketabilityClass",
    "KIL1": "typeOrigin",
    "SUVL": "cuttingType",
    "ERR": "erosionType",
    "LAIP": "erosionDegree",
    "REL": "relief",
    "EKS": "slopeExposure",
    "POLL": "slopeSteepness",
    "UP1": "forestryActivities",
    "UP2": "forestryActivities",
    "UP3": "forestryActivities",
    "OP31": "Trustworthiness",
    "STG32": "DensityUndergrowth",
    "DM11": "SwampType",
    "DM12": "TypeVegetation",
    "DM13": "TypeHaymaking",
    "DM14": "ConditionHaymaking",
    "DM15": "treeNew",
    "DM16": "ForestResours",
    **{f"MR{i}": "treeNew" for i in range(1, 11)},
    **{f"PSP{i}": "marketabilityClass" for i in range(1, 11)},
    **{f"KIL{i}": "typeOrigin" for i in range(1, 11)},
}

# ------------------------------------------------------------
# Загрузка справочника (только семантические коды)
# ------------------------------------------------------------
def load_semantic_mapping(ref_file):
    xls = pd.ExcelFile(ref_file)
    mapping = {}
    for sheet in xls.sheet_names:
        if sheet.startswith("!") or sheet in ["CS", "coordinateSystem"]:
            continue
        df = pd.read_excel(xls, sheet, dtype=str)
        val_col = None
        for vcol in ["Значение", "наименование"]:
            if vcol in df.columns:
                val_col = vcol
                break
        if val_col is None:
            continue
        if "Код записи в Семантических данных" in df.columns:
            sub = df[["Код записи в Семантических данных", val_col]].dropna()
            sub["Код записи в Семантических данных"] = sub["Код записи в Семантических данных"].astype(str).str.strip()
            mapping[sheet] = dict(zip(sub["Код записи в Семантических данных"], sub[val_col]))
    return mapping

# ------------------------------------------------------------
# Декодирование столбца
# ------------------------------------------------------------
def decode_column(series, mapping):
    result = []
    for val in series:
        if pd.isna(val):
            result.append(val)
            continue
        key = str(val).strip()
        result.append(mapping.get(key, val))
    return pd.Series(result)

# ------------------------------------------------------------
# Автоматическое чтение любого файла (Excel или текстовый)
# ------------------------------------------------------------
def read_any_file(uploaded_file):
    filename = uploaded_file.name
    ext = filename.split('.')[-1].lower()
    content = uploaded_file.getvalue()
    
    # Пробуем как Excel
    if ext in ['xlsx', 'xls']:
        try:
            df = pd.read_excel(BytesIO(content), dtype=str)
            # Если получился один столбец и в строках есть табуляции/пробелы - перечитываем как текст
            if len(df.columns) == 1 and len(df) > 0:
                sample = str(df.iloc[0, 0])
                if '\t' in sample or '  ' in sample:
                    return read_as_text(content)
            return df
        except:
            return read_as_text(content)
    else:
        return read_as_text(content)

def read_as_text(content):
    text = content.decode('utf-8', errors='ignore')
    lines = text.splitlines()
    if not lines:
        return pd.DataFrame()
    first_line = lines[0]
    # Определяем разделитель
    delimiters = ['\t', ';', ',', ' ']
    best_delim = '\t'
    max_parts = 0
    for delim in delimiters:
        parts = first_line.split(delim)
        if len(parts) > max_parts:
            max_parts = len(parts)
            best_delim = delim
    # Читаем с автоопределением заголовков
    data_str = StringIO(text)
    df_temp = pd.read_csv(data_str, delimiter=best_delim, dtype=str, engine='python')
    # Проверяем, похожа ли первая строка на заголовки
    first_vals = df_temp.columns.tolist()
    # Если первая строка состоит из коротких кодов (до 10 символов) и не содержит пробелов – вероятно, это данные
    if all(isinstance(x, str) and (re.match(r'^-?\d+(\.\d+)?$', x) or len(x) <= 10) for x in first_vals):
        # Заголовков нет
        data_str.seek(0)
        df_raw = pd.read_csv(data_str, delimiter=best_delim, header=None, dtype=str, engine='python')
        # Присваиваем стандартные имена
        if len(df_raw.columns) <= len(DEFAULT_COLUMN_NAMES):
            df_raw.columns = DEFAULT_COLUMN_NAMES[:len(df_raw.columns)]
        else:
            cols = DEFAULT_COLUMN_NAMES + [f"X{i}" for i in range(len(DEFAULT_COLUMN_NAMES), len(df_raw.columns))]
            df_raw.columns = cols
        return df_raw
    else:
        return df_temp

# ------------------------------------------------------------
# Streamlit интерфейс
# ------------------------------------------------------------
st.set_page_config(page_title="Декодировщик лесных данных", layout="wide")
st.title("Декодировщик лесных данных")
st.markdown("Загрузите справочник и файл – программа сама найдёт и декодирует все известные столбцы.")

# 1. Загрузка справочника
st.header("1. Загрузите справочник (map.xlsx)")
ref_file = st.file_uploader("Выберите map.xlsx", type=["xlsx"])
if not ref_file:
    st.stop()

try:
    mapping_semantic = load_semantic_mapping(ref_file)
    st.success(f"Справочник загружен. Найдено {len(mapping_semantic)} справочников.")
    st.session_state["mapping_semantic"] = mapping_semantic
except Exception as e:
    st.error(f"Ошибка загрузки справочника: {e}")
    st.stop()

# 2. Загрузка данных
st.header("2. Загрузите файл с кодами")
data_file = st.file_uploader("Выберите файл (Excel)", type=["xlsx", "xls", "csv", "tsv", "txt"])
if not data_file:
    st.stop()

try:
    df = read_any_file(data_file)
    if df.empty:
        st.error("Не удалось прочитать файл. Проверьте формат.")
        st.stop()
    
    st.subheader("Исходные данные (первые 20 строк)")
    st.dataframe(df.head(20))
    st.caption(f"Всего строк в файле: {len(df)}")

    if st.button("Декодировать (семантические коды)"):
        result_df = df.copy()
        stats = []

        for col in result_df.columns:
            # Ищем, нужно ли декодировать этот столбец
            if col in MNEMONIC_TO_SHEET:
                sheet = MNEMONIC_TO_SHEET[col]
            elif col.upper() in MNEMONIC_TO_SHEET:
                sheet = MNEMONIC_TO_SHEET[col.upper()]
            else:
                stats.append({
                    "Столбец": col,
                    "Справочник": "—",
                    "Уникальных кодов": len(result_df[col].dropna().unique()),
                    "Распознано": 0,
                    "Не распознано": 0,
                    "Примеры": ""
                })
                continue

            sem_dict = st.session_state["mapping_semantic"].get(sheet, {})
            if not sem_dict:
                stats.append({
                    "Столбец": col,
                    "Справочник": f"{sheet} (нет данных)",
                    "Уникальных кодов": len(result_df[col].dropna().unique()),
                    "Распознано": 0,
                    "Не распознано": len(result_df[col].dropna().unique()),
                    "Примеры": "нет справочника"
                })
                continue

            unique_vals = result_df[col].dropna().astype(str).str.strip().unique()
            recognized = sum(1 for v in unique_vals if v in sem_dict)
            unrecognized = [v for v in unique_vals if v not in sem_dict]

            # Заменяем значения в столбце
            result_df[col] = decode_column(result_df[col], sem_dict)

            examples = ", ".join(unrecognized[:5])
            if len(unrecognized) > 5:
                examples += f" … и ещё {len(unrecognized)-5}"

            stats.append({
                "Столбец": col,
                "Справочник": sheet,
                "Уникальных кодов": len(unique_vals),
                "Распознано": recognized,
                "Не распознано": len(unrecognized),
                "Примеры": examples if unrecognized else "—"
            })

        st.subheader("Диагностика декодирования")
        st.dataframe(pd.DataFrame(stats))

        st.subheader("Результат (первые 20 строк)")
        st.dataframe(result_df.head(20))
        st.caption(f"Всего строк в результате: {len(result_df)} (полный файл)")

        # Сохраняем весь файл как Excel
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            result_df.to_excel(writer, sheet_name="data", index=False)
        output.seek(0)
        st.download_button(
            label="Скачать декодированный файл (Excel, все строки)",
            data=output,
            file_name="decoded_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
except Exception as e:
    st.error(f"Ошибка: {e}")