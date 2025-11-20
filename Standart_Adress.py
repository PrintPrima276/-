import streamlit as st
import io
import tempfile
import os
import time
from datetime import datetime
from dadata import Dadata
from docx import Document
import pandas as pd
import tabula

# ==================== НАСТРОЙКА ТЕМЫ ====================

def apply_theme(theme_choice):
    """Применяет выбранную тему"""
    if theme_choice == "🌙 Тёмная":
        st.markdown("""
        <style>
        .stApp {
            background-color: #0e1117;
            color: #fafafa;
        }
        .st-bw, .st-c0, .st-c1, .st-c2 {
            color: #fafafa !important;
        }
        .css-1d391kg, .css-1lcbmhc, .css-1outwn7 {
            background-color: #0e1117;
        }
        </style>
        """, unsafe_allow_html=True)
    elif theme_choice == "🔆 Светлая":
        st.markdown("""
        <style>
        .stApp {
            background-color: #ffffff;
            color: #000000;
        }
        .st-bw, .st-c0, .st-c1, .st-c2 {
            color: #000000 !important;
        }
        </style>
        """, unsafe_allow_html=True)
    else:  # Системная тема
        st.markdown("""
        <style>
        /* Оставляем системную тему по умолчанию */
        </style>
        """, unsafe_allow_html=True)

# ==================== КОНФИГУРАЦИЯ СТРАНИЦЫ ====================

st.set_page_config(
    page_title="Стандартизатор адресов",
    page_icon="🏠",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== БОКОВАЯ ПАНЕЛЬ ====================

with st.sidebar:
    st.title("⚙️ Настройки")
    
    # Выбор темы с сохранением в session_state
    if 'theme' not in st.session_state:
        st.session_state.theme = "🖥️ Системная"
    
    theme_choice = st.radio(
        "🎨 Цветовая тема:",
        ["🔆 Светлая", "🌙 Тёмная", "🖥️ Системная"],
        index=["🔆 Светлая", "🌙 Тёмная", "🖥️ Системная"].index(st.session_state.theme),
        help="Выберите preferred color scheme"
    )
    
    # Сохраняем выбор и применяем тему
    if theme_choice != st.session_state.theme:
        st.session_state.theme = theme_choice
        st.rerun()
    
    # Применяем текущую тему
    apply_theme(st.session_state.theme)
    
    st.markdown("---")
    
    # Информация о приложении
    st.subheader("ℹ️ О приложении")
    st.markdown("""
    **Стандартизатор адресов** 
    
    Преобразует разрозненные адресные данные в единый стандартный формат с использованием API Dadata.
    
    **Поддерживаемые форматы:**
    - 📊 Excel (.xlsx, .xls)
    - 📄 PDF (.pdf) 
    - 📝 Word (.docx)
    """)
    
    st.markdown("---")
    
    # Статус зависимостей
    st.subheader("🔧 Зависимости")
    try:
        import dadata
        st.success("✅ Dadata: Установлено")
    except:
        st.error("❌ Dadata: Не установлено")
    
    try:
        import tabula
        st.success("✅ Tabula: Установлено")
    except:
        st.error("❌ Tabula: Не установлено")
    
    try:
        import docx
        st.success("✅ Python-docx: Установлено")
    except:
        st.error("❌ Python-docx: Не установлено")

# ==================== ФУНКЦИИ ОБРАБОТКИ ФАЙЛОВ ====================

def safe_file_operation(file_path, max_retries=5, delay=0.1):
    """Безопасные операции с файлами с повторными попытками"""
    for attempt in range(max_retries):
        try:
            if os.path.exists(file_path):
                os.unlink(file_path)
            return True
        except PermissionError:
            if attempt < max_retries - 1:
                time.sleep(delay)
            else:
                return False
    return False

def read_excel_direct(uploaded_file):
    """Чтение Excel файла напрямую из памяти без сохранения на диск"""
    try:
        file_ext = os.path.splitext(uploaded_file.name)[1].lower()
        
        if file_ext == '.xlsx':
            # Читаем все листы напрямую из памяти
            excel_data = pd.read_excel(uploaded_file, sheet_name=None, engine='openpyxl')
        else:  # .xls
            excel_data = pd.read_excel(uploaded_file, sheet_name=None, engine='xlrd')
        
        dataframes = []
        for sheet_name, df in excel_data.items():
            # Очищаем DataFrame
            df = df.dropna(how='all').dropna(axis=1, how='all')
            df = df.fillna('')
            dataframes.append(df)
        
        return dataframes
        
    except Exception as e:
        st.error(f"❌ Ошибка чтения Excel: {e}")
        return []

def pdf_to_excel_simple(input_pdf_path, output_excel_path):
    """Конвертация PDF в Excel с помощью tabula"""
    try:
        # Читаем все таблицы из PDF
        dfs = tabula.read_pdf(input_pdf_path, pages='all', multiple_tables=True)
        
        if not dfs:
            st.error("❌ В PDF не найдено таблиц")
            return False
        
        # Сохраняем в Excel
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            for i, df in enumerate(dfs):
                sheet_name = f"Таблица_{i+1}"
                # Очищаем DataFrame
                df = df.dropna(how='all').dropna(axis=1, how='all')
                df = df.fillna('')
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        
        st.success(f"✅ PDF конвертирован: {len(dfs)} таблиц")
        return True
        
    except Exception as e:
        st.error(f"❌ Ошибка конвертации PDF: {e}")
        return False

def convert_docx_to_excel(docx_path, excel_path):
    """Конвертация DOCX в Excel"""
    try:
        doc = Document(docx_path)
        
        if not doc.tables:
            st.error("❌ В документе нет таблиц")
            return False
        
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            for i, table in enumerate(doc.tables):
                data = []
                for row in table.rows:
                    row_data = [cell.text.strip() for cell in row.cells]
                    # Пропускаем полностью пустые строки
                    if any(cell_text for cell_text in row_data):
                        data.append(row_data)
                
                if data:  # Если есть данные в таблице
                    df = pd.DataFrame(data)
                    sheet_name = f'Таблица_{i+1}'
                    if len(sheet_name) > 31:
                        sheet_name = sheet_name[:31]
                    df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
        
        st.success(f"✅ DOCX конвертирован")
        return True
        
    except Exception as e:
        st.error(f"❌ Ошибка конвертации DOCX: {e}")
        return False

def process_uploaded_file(uploaded_file):
    """Основная функция обработки загруженного файла"""
    try:
        file_ext = os.path.splitext(uploaded_file.name)[1].lower()
        
        # Для Excel файлов читаем напрямую из памяти
        if file_ext in ['.xlsx', '.xls']:
            return read_excel_direct(uploaded_file)
        
        # Для PDF и DOCX используем временные файлы
        else:
            # Создаем временный файл с уникальным именем
            with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as tmp_file:
                tmp_file.write(uploaded_file.getvalue())
                temp_path = tmp_file.name
            
            dataframes = []
            
            if file_ext == '.pdf':
                output_path = temp_path.replace('.pdf', '.xlsx')
                if pdf_to_excel_simple(temp_path, output_path):
                    # Читаем результат
                    if os.path.exists(output_path):
                        excel_file = pd.ExcelFile(output_path, engine='openpyxl')
                        for sheet_name in excel_file.sheet_names:
                            df = pd.read_excel(output_path, sheet_name=sheet_name)
                            df = df.dropna(how='all').dropna(axis=1, how='all')
                            df = df.fillna('')
                            dataframes.append(df)
                        # Удаляем временный Excel файл
                        safe_file_operation(output_path)
                    
            elif file_ext == '.docx':
                output_path = temp_path.replace('.docx', '.xlsx')
                if convert_docx_to_excel(temp_path, output_path):
                    # Читаем результат
                    if os.path.exists(output_path):
                        excel_file = pd.ExcelFile(output_path, engine='openpyxl')
                        for sheet_name in excel_file.sheet_names:
                            df = pd.read_excel(output_path, sheet_name=sheet_name)
                            df = df.dropna(how='all').dropna(axis=1, how='all')
                            df = df.fillna('')
                            dataframes.append(df)
                        # Удаляем временный Excel файл
                        safe_file_operation(output_path)
            
            # Удаляем временный исходный файл
            safe_file_operation(temp_path)
            
            return dataframes
        
    except Exception as e:
        st.error(f"❌ Ошибка обработки файла: {e}")
        return []

# ==================== ФУНКЦИИ СТАНДАРТИЗАЦИИ АДРЕСОВ ====================

def get_address_full(address, options):
    """Стандартизация адреса через Dadata"""
    try:
        # Токены Dadata
        token = ""#вставить токен после регистрации на портале
        secret = ""#вставить секретку после регистрации на портале
        dadata = Dadata(token, secret)

        result = dadata.clean('address', address)

        parts = []

        if options.get('include_index', False) and result.get('postal_code'):
            parts.append(result['postal_code'])

        if options.get('include_region', True) and result.get('region_with_type'):
            parts.append(result['region_with_type'])

        if options.get('include_district', True) and result.get('area_with_type'):
            parts.append(result['area_with_type'])

        if options.get('include_city', True) and result.get('city_with_type'):
            parts.append(result['city_with_type'])

        if options.get('include_settlement', True) and result.get('settlement_with_type'):
            parts.append(result['settlement_with_type'])

        if options.get('include_street', True) and result.get('street_with_type'):
            parts.append(result['street_with_type'])

        if options.get('include_house', True) and result.get('house'):
            house_part = f"{result.get('house_type', 'д')} {result['house']}"
            if result.get('block_type') and result.get('block'):
                house_part += f" {result['block_type']} {result['block']}"
            parts.append(house_part)

        if options.get('include_coords', False) and result.get('geo_lat'):
            parts.append(f"{result['geo_lat']}, {result['geo_lon']}")

        address_result = options.get('separator', ', ').join(parts)

        # Применяем регистр
        capitalization_option = options.get('capitalization', 'Как в оригинале')
        if capitalization_option == "Верхний регистр":
            address_result = address_result.upper()
        elif capitalization_option == "Нижний регистр":
            address_result = address_result.lower()

        return address_result
        
    except Exception as e:
        st.error(f"Ошибка стандартизации адреса '{address}': {e}")
        return f"ОШИБКА: {address}"

def check_required_columns(df):
    """Проверка наличия обязательных колонок"""
    required_columns = ['район', 'населенный пункт', 'улица', 'дом']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    # Проверяем альтернативные названия колонок
    if missing_columns:
        column_mapping = {
            'район': ['район', 'Район', 'РАЙОН', 'район'],
            'населенный пункт': ['населенный пункт', 'Населенный пункт', 'нас пункт', 'город', 'Город', 'населённый пункт'],
            'улица': ['улица', 'Улица', 'УЛИЦА', 'ул', 'Ул'],
            'дом': ['дом', 'Дом', 'ДОМ', 'номер дома', 'д', 'Д']
        }
        
        for missing_col in missing_columns[:]:
            for possible_name in column_mapping.get(missing_col, []):
                if possible_name in df.columns:
                    df[missing_col] = df[possible_name]
                    if missing_col in missing_columns:
                        missing_columns.remove(missing_col)
                    break
    
    return missing_columns

def process_addresses(df, **options):
    """Обработка адресов в DataFrame"""
    result_df = df.copy()

    # Проверяем обязательные колонки
    missing_columns = check_required_columns(result_df)
    if missing_columns:
        st.error(f"❌ Отсутствуют необходимые колонки: {missing_columns}")
        return result_df

    # Создаем прогресс-бар
    progress_bar = st.progress(0)
    status_text = st.empty()

    standardized_addresses = []
    total_rows = len(result_df)

    for index, row in result_df.iterrows():
        # Обновляем прогресс
        progress = (index + 1) / total_rows
        progress_bar.progress(progress)
        status_text.text(f"Обработка {index + 1} из {total_rows} адресов...")

        # Формируем адрес для обработки
        address = f"{row['район']}, {row['населенный пункт']}, {row['улица']}, {row['дом']}"
        
        # Стандартизируем адрес
        standardized_address = get_address_full(address, options)
        standardized_addresses.append(standardized_address)

    # Добавляем колонку с результатами
    result_df['standardized_address'] = standardized_addresses

    # Очищаем прогресс-бар
    progress_bar.empty()
    status_text.empty()

    return result_df

# ==================== ОСНОВНОЙ ИНТЕРФЕЙС ====================

# Секция загрузки файла
st.header("📥 Входные данные")
uploaded_file = st.file_uploader(
    "Выберите файл с адресами",
    type=['xlsx', 'xls', 'pdf', 'docx'],
    help="Поддерживаемые форматы: Excel, PDF, Word. Обязательные колонки: район, населенный пункт, улица, дом"
)

# Обработка загруженного файла
dataframes = []
if uploaded_file is not None:
    with st.spinner("Обрабатываю файл..."):
        dataframes = process_uploaded_file(uploaded_file)

# Настройки формата вывода
st.header("⚙️ Настройки формата вывода")

col1, col2 = st.columns(2)

with col1:
    st.subheader("Компоненты адреса")
    include_region = st.checkbox("Область", value=True)
    include_district = st.checkbox("Район", value=True)
    include_city = st.checkbox("Город", value=True)
    include_settlement = st.checkbox("Населенный пункт", value=True)
    include_street = st.checkbox("Улица", value=True)
    include_house = st.checkbox("Дом", value=True)
    include_index = st.checkbox("Почтовый индекс", value=False)
    include_coords = st.checkbox('Координаты', value=False)

with col2:
    st.subheader("Дополнительные настройки")
    separator = st.selectbox(
        "Разделитель компонентов адреса",
        options=[", ", "; ", " | ", " - ", " — "],
        index=0
    )
    capitalization = st.selectbox(
        "Регистр букв",
        options=["Как в оригинале", "Верхний регистр", "Нижний регистр"],
        index=0
    )

# Секция вывода данных
st.header("📤 Выходные данные")

if dataframes:
    # Предпросмотр данных
    st.subheader("Предпросмотр данных")
    for i, df in enumerate(dataframes):
        st.write(f"**Лист {i+1}:** {df.shape[0]} строк, {df.shape[1]} колонок")
        st.dataframe(df.head(3), use_container_width=True)
    
    # Проверяем наличие обязательных колонок в первом листе
    if dataframes:
        missing_columns = check_required_columns(dataframes[0])
        if missing_columns:
            st.error(f"❌ В файле отсутствуют обязательные колонки: {missing_columns}")
            st.info("""
            **Необходимые колонки:**
            - `район` 
            - `населенный пункт`
            - `улица`
            - `дом`
            
            *Примечание: поддерживаются различные варианты написания (Район, район, РАЙОН и т.д.)*
            """)
        else:
            # Кнопка обработки
            if st.button("🚀 Начать обработку адресов", type="primary", use_container_width=True):
                all_processed_dfs = []
                total_processed = 0
                total_success = 0
                
                for i, df in enumerate(dataframes):
                    st.write(f"**Обработка листа {i+1}...**")
                    
                    # Обрабатываем адреса
                    processed_df = process_addresses(
                        df,
                        include_region=include_region,
                        include_district=include_district,
                        include_city=include_city,
                        include_settlement=include_settlement,
                        include_street=include_street,
                        include_house=include_house,
                        include_index=include_index,
                        include_coords=include_coords,
                        separator=separator,
                        capitalization=capitalization,
                    )
                    
                    all_processed_dfs.append(processed_df)
                    total_processed += len(processed_df)
                    success_count = len(processed_df[processed_df['standardized_address'].str.startswith('ОШИБКА') == False])
                    total_success += success_count
                
                # Показываем результаты
                st.success(f"✅ Обработка завершена!")
                
                # Статистика
                st.subheader("📊 Статистика обработки")
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Всего адресов", total_processed)
                with col2:
                    st.metric("Успешно обработано", total_success)
                with col3:
                    success_rate = (total_success / total_processed * 100) if total_processed > 0 else 0
                    st.metric("Успешность", f"{success_rate:.1f}%")
                
                # Показываем обработанные данные
                st.subheader("Обработанные данные")
                for i, processed_df in enumerate(all_processed_dfs):
                    st.write(f"**Лист {i+1}:**")
                    st.dataframe(processed_df[['район', 'населенный пункт', 'улица', 'дом', 'standardized_address']].head(10), 
                               use_container_width=True)
                
                # Скачивание результатов
                st.subheader("💾 Скачать результат")
                
                # Создаем Excel файл в памяти
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    for i, processed_df in enumerate(all_processed_dfs):
                        sheet_name = f'Лист_{i+1}'
                        if len(sheet_name) > 31:
                            sheet_name = sheet_name[:31]
                        processed_df.to_excel(writer, sheet_name=sheet_name, index=False)
                
                output.seek(0)
                
                # Создаем имя файла
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"стандартизированные_адреса_{timestamp}.xlsx"
                
                # Кнопка скачивания
                st.download_button(
                    label="📥 Скачать Excel файл с результатами",
                    data=output,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

else:
    st.info("👆 Загрузите файл с адресами для начала работы")