import pandas as pd
import numpy as np
import streamlit as st
import io

# Настройка страницы
st.set_page_config(
    page_title="📊 Анализ ассортимента",
    layout="wide"
)

st.title("Сводная таблица по категориям")

# 🔎 Функция загрузки данных (с возможностью загрузки пользователем)
@st.cache_data(ttl=600)
def load_data(uploaded_file=None):
    """
    Загружает данные либо из локального файла,
    либо из файла, который пользователь выбрал в браузере.
    """
    
    # Если пользователь загрузил файл напрямую в браузер
    if uploaded_file is not None:
        try:
            df = pd.read_excel(
                uploaded_file,
                sheet_name="Слияние1",  
                engine="openpyxl"      
            )
            
            st.success("Файл успешно загружен!")
        
        except Exception as e:
            st.error(f"Произошла ошибка при чтении файла:\n{e}")
            return None
    
    else:
        # Если файл не был загружен, используем стандартный пример
        file_path = "BI_2807.xlsx"
        
        try:
            df = pd.read_excel(file_path, sheet_name="Слияние1")
        
        except FileNotFoundError:
            st.warning("Локальный файл BI_2807.xlsx не найден.")
            st.info("Вы можете загрузить любой другой файл Excel ниже ↓")
            return None
    
    required_cols = [
        'Предмет', 
        'Артикул поставщика',
        'Размер',
        'Склад',
        'продажи шт',
        'продажи руб',
        'Валовая прибыль, руб'
    ]
    
    missing = [col for col in required_cols if col not in df.columns]
    if len(missing) > 0:
        st.error(f"❌ Не найдены обязательные колонки {missing}. Пожалуйста, проверьте структуру вашего файла.")
        return None

    str_columns = ['Предмет', 'Артикул поставщика', 'Размер', 'Склад']
    for col in str_columns:
        df[col] = df[col].astype(str).str.strip()

    numeric_columns = ['продажи шт', 'продажи руб', 'Валовая прибыль, руб']
    for col in numeric_columns:
        df[col] = pd.to_numeric(df[col])

    df.dropna(subset=['продажи шт'], inplace=True)

    return df


uploaded_file = st.sidebar.file_uploader(
    label="Загрузите файл Excel с данными",
    type=["xlsx"],
    help="Поддерживается только формат .xlsx."
)

data = load_data(uploaded_file)
if data is None:
    st.stop()

# ⚙️ Основная логика анализа
with st.spinner('Подготавливаю данные...'):
    # Группировка по предмету (категории)
    pivot = (
        data.groupby(['Предмет'])
        .agg({
            'продажи шт': 'sum',
            # Агрегируем суммы с округлением до 2х знаков
            'продажи руб': lambda x: round(x.sum(), 2),
            'Валовая прибыль, руб': lambda x: round(x.sum(), 2)
        })
        .reset_index()
    )

    # Расчёт маржи внутри самой категории
    pivot['Маржа, %'] = round((pivot['Валовая прибыль, руб'] / pivot['продажи руб']) * 100, 2)

    # Сортируем строго по Марже в убывающем порядке
    pivot.sort_values(by='Маржа, %', ascending=False, inplace=True)

# 🖼️ Выводим результаты
st.write("---")  
st.subheader("Сводная таблица по категориям:")

config = {
    'продажи руб': st.column_config.NumberColumn(format="%{value:,.2f} ₽"),
    'Валовая прибыль, руб': st.column_config.NumberColumn(format="%{value:,.2f} ₽"),
    'Маржа, %': st.column_config.ProgressColumn(format="%{value:.2f}%", min_value=0, max_value=100)
}

st.dataframe(pivot, use_container_width=True, hide_index=True, column_config=config)

# 💾 Экспорт результатов в Excel
with io.BytesIO() as buffer:
    pivot.to_excel(buffer, index=False)
    buffer.seek(0)
    st.download_button(
        label="Скачать сводную таблицу в Excel",
        data=buffer.read(),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        file_name=f"Сводная таблица категорий.xlsx"
    )