
# import pandas as pd
# import os
# import glob

# def clean_currency(value):
#     if pd.isna(value):
#         return 0.0
#     val_str = str(value).strip()
#     if '.' in val_str and ',' in val_str:
#         val_str = val_str.replace('.', '').replace(',', '.')
#     elif ',' in val_str:
#         val_str = val_str.replace(',', '.')
#     try:
#         return float(val_str)
#     except:
#         return 0.0

# # 1. Cargar las tasas de cambio
# forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
# forex_df = pd.read_excel(forex_path, skiprows=6)
# forex_df.columns = forex_df.columns.str.strip()
# forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)

# # --- MAPEO DE GEOGRAFÍA (ESTRICTO SEGÚN TU LISTA) ---
# def get_geography(country):
#     country_upper = str(country).upper().strip()
    
#     mapping = {
#         'AMERICAS': [
#             'ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 
#             'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA',
#             'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 
#             'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES',
#             'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS', 'SURINAME'
#         ],
#         'EUROPE': [
#             'POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 
#             'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY',
#             'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 
#             'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS', 'LATVIA', 'SERBIA'
#         ],
#         'ASIA': [
#             'CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 
#             'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 
#             'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 
#             'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 
#             'MYANMAR', 'THAILAND', 'LAO PEOPLE S DEMOCRATIC REP'
#         ],
#         'AFRICA': [
#             'GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 
#             'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 
#             'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 
#             'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 
#             'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 
#             'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA', 'SEYCHELLES', 'TOGO'
#         ],
#         'OCEANIA': [
#             'SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 
#             'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'
#         ],
#         'MIDDLE EAST': [
#             'KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 
#             'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 
#             'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL', 'LYBYAN ARAB JAMAHIRIYA'
#         ]
#     }
    
#     for region, countries in mapping.items():
#         if country_upper in countries:
#             return region
#     return 'OTHER'

# # --- MENÚ INTERACTIVO ---
# print("\n" + "="*60)
# print("SISTEMA DE REPORTES REGIONAL FP&A - MARSH")
# print("="*60)
# print("1. Total transacciones por cliente y moneda (con USD)")
# print("2. Reporte Países Latinoamericanos")
# print("3. Conteo de registros por Cliente y Moneda")
# print("4. Reporte Cumplimiento Q4-2025 (Rusia, Cuba, China, Venezuela)")
# print("5. Reporte por Sección de Mercado y Geografía (Análisis Estratégico)")

# opcion = input("\nSeleccione una opción (1-5): ")

# # 2. Definición de rutas
# all_files = []
# if opcion == "4":
#     # El trimestre 4 incluye Octubre, Noviembre y Diciembre
#     meses_q4 = ['10 October', '11 November', '12 December']
#     path_base = 'Transactions/transacciones/2024'
#     for mes in meses_q4:
#         ruta_mes = os.path.join(path_base, mes, "**/*.*")
#         all_files.extend(glob.glob(ruta_mes, recursive=True))
# else:
#     # Para las demás opciones, revisamos toda la carpeta de transacciones
#     path_general = 'Transactions'
#     all_files = glob.glob(os.path.join(path_general, "**/*.*"), recursive=True)

# # 3. Procesamiento
# li = []
# for filename in all_files:
#     if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
#         continue
#     try:
#         if filename.endswith('.csv'):
#             df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
#         elif filename.endswith('.xlsx'):
#             df = pd.read_excel(filename, index_col=None, header=0)
#         else:
#             continue
#         df.columns = df.columns.str.strip()
#         if 'Transaction' in df.columns:
#             df['Transaction'] = df['Transaction'].apply(clean_currency)
#             li.append(df)
#     except Exception as e:
#         print(f"Error en {filename}: {e}")

# # 4. Generación de reportes
# if li:
#     main_df = pd.concat(li, axis=0, ignore_index=True)
#     final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
#     final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
    
#     # Nuevas Columnas: Sección de Mercado y Geografía
#     final_df['Market_Section'] = final_df['Client'].astype(str).str[0]
#     final_df['Geography'] = final_df['Country'].apply(get_geography)

#     if opcion == "5":
#         nombre_salida = 'Market_Section_and_Geography_Analysis.xlsx'
#         resumen_strat = final_df.groupby(['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country']).agg({
#             'Transaction': 'sum',
#             'Total_USD': 'sum'
#         }).reset_index()
        
#         column_order = ['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country', 'Transaction', 'Total_USD']
#         resumen_strat[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte estratégico generado: {nombre_salida}")

#     elif opcion == "1":
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({'Transaction': 'sum', 'Total_USD': 'sum'}).reset_index()[column_order].to_excel('Transactions_by_Client_USD.xlsx', index=False)
#         print("\n[ÉXITO] Reporte 1 generado.")

#     elif opcion == "2":
#         nombre_salida = 'LatAm_Leaders_Filter.xlsx'
#         paises_latam = ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'PARAGUAY', 'COSTA RICA', 'PANAMA', 'BOLIVIA', 'HONDURAS', 'NICARAGUA', 'EL SALVADOR', 'GUATEMALA', 'HAITI', 'DOMINICAN REPUBLIC']
#         df_latam = final_df[final_df['Country'].str.upper().isin(paises_latam)].copy()
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         df_latam[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte LatAm generado: {nombre_salida}")

#     elif opcion == "3":
#         nombre_salida = 'Transaction_Count_Report.xlsx'
#         resumen_conteo = final_df.groupby(['Client', 'Currency']).size().reset_index(name='Total_Number_of_Transactions')
#         resumen_conteo.to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte de conteo generado: {nombre_salida}")

#     elif opcion == "4":
#         nombre_salida = 'Compliance_Report_Q4_2025.xlsx'
#         # Nota: La lista estricta incluye RUSSIAN FEDERATION. 
#         # Filtramos por los países solicitados por Compliance
#         paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
#         df_compliance = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         df_compliance[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte de cumplimiento Q4 (Oct-Dec) generado: {nombre_salida}")

# else:
#     print("\n[ERROR] No se encontraron datos.")



# import pandas as pd
# import os
# import glob

# def clean_currency(value):
#     if pd.isna(value):
#         return 0.0
#     val_str = str(value).strip()
#     if '.' in val_str and ',' in val_str:
#         val_str = val_str.replace('.', '').replace(',', '.')
#     elif ',' in val_str:
#         val_str = val_str.replace(',', '.')
#     try:
#         return float(val_str)
#     except:
#         return 0.0

# # 1. Cargar las tasas de cambio
# forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
# forex_df = pd.read_excel(forex_path, skiprows=6)
# forex_df.columns = forex_df.columns.str.strip()
# forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)

# # --- MAPEO DE GEOGRAFÍA (ESTRICTO SEGÚN TU LISTA) ---
# def get_geography(country):
#     country_upper = str(country).upper().strip()
    
#     mapping = {
#         'AMERICAS': [
#             'ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 
#             'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA',
#             'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 
#             'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES',
#             'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS', 'SURINAME'
#         ],
#         'EUROPE': [
#             'POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 
#             'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY',
#             'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 
#             'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS', 'LATVIA', 'SERBIA'
#         ],
#         'ASIA': [
#             'CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 
#             'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 
#             'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 
#             'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 
#             'MYANMAR', 'THAILAND', 'LAO PEOPLE S DEMOCRATIC REP'
#         ],
#         'AFRICA': [
#             'GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 
#             'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 
#             'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 
#             'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 
#             'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 
#             'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA', 'SEYCHELLES', 'TOGO'
#         ],
#         'OCEANIA': [
#             'SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 
#             'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'
#         ],
#         'MIDDLE EAST': [
#             'KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 
#             'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 
#             'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL', 'LYBYAN ARAB JAMAHIRIYA'
#         ]
#     }
    
#     for region, countries in mapping.items():
#         if country_upper in countries:
#             return region
#     return 'OTHER'

# # --- MENÚ INTERACTIVO ---
# print("\n" + "="*60)
# print("SISTEMA DE REPORTES REGIONAL FP&A - MARSH")
# print("="*60)
# print("1. Total transacciones por cliente y moneda (con USD)")
# print("2. Reporte Países Latinoamericanos")
# print("3. Conteo de registros por Cliente y Moneda")
# print("4. Reporte Cumplimiento Q4-2025 (Rusia, Cuba, China, Venezuela)")
# print("5. Reporte por Sección de Mercado y Geografía (Análisis Estratégico)")

# opcion = input("\nSeleccione una opción (1-5): ")

# # 2. Definición de rutas
# all_files = []
# if opcion == "4":
#     # El trimestre 4 incluye Octubre, Noviembre y Diciembre
#     meses_q4 = ['10 October', '11 November', '12 December']
#     path_base = 'Transactions/transacciones/2024'
#     for mes in meses_q4:
#         ruta_mes = os.path.join(path_base, mes, "**/*.*")
#         all_files.extend(glob.glob(ruta_mes, recursive=True))
# else:
#     # Para las demás opciones, revisamos toda la carpeta de transacciones
#     path_general = 'Transactions'
#     all_files = glob.glob(os.path.join(path_general, "**/*.*"), recursive=True)

# # 3. Procesamiento
# li = []
# for filename in all_files:
#     if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
#         continue
#     try:
#         if filename.endswith('.csv'):
#             df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
#         elif filename.endswith('.xlsx'):
#             df = pd.read_excel(filename, index_col=None, header=0)
#         else:
#             continue
#         df.columns = df.columns.str.strip()
#         if 'Transaction' in df.columns:
#             df['Transaction'] = df['Transaction'].apply(clean_currency)
#             li.append(df)
#     except Exception as e:
#         print(f"Error en {filename}: {e}")

# # 4. Generación de reportes
# if li:
#     main_df = pd.concat(li, axis=0, ignore_index=True)
#     final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
#     final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
    
#     # Nuevas Columnas: Sección de Mercado y Geografía
#     final_df['Market_Section'] = final_df['Client'].astype(str).str[0]
#     final_df['Geography'] = final_df['Country'].apply(get_geography)

#     if opcion == "5":
#         nombre_salida = 'Market_Section_and_Geography_Analysis.xlsx'
#         resumen_strat = final_df.groupby(['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country']).agg({
#             'Transaction': 'sum',
#             'Total_USD': 'sum'
#         }).reset_index()
        
#         column_order = ['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country', 'Transaction', 'Total_USD']
#         resumen_strat[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte estratégico generado: {nombre_salida}")

#     elif opcion == "1":
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({'Transaction': 'sum', 'Total_USD': 'sum'}).reset_index()[column_order].to_excel('Transactions_by_Client_USD.xlsx', index=False)
#         print("\n[ÉXITO] Reporte 1 generado.")

#     elif opcion == "2":
#         nombre_salida = 'LatAm_Leaders_Filter.xlsx'
#         paises_latam = ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'PARAGUAY', 'COSTA RICA', 'PANAMA', 'BOLIVIA', 'HONDURAS', 'NICARAGUA', 'EL SALVADOR', 'GUATEMALA', 'HAITI', 'DOMINICAN REPUBLIC']
#         df_latam = final_df[final_df['Country'].str.upper().isin(paises_latam)].copy()
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         df_latam[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte LatAm generado: {nombre_salida}")

#     elif opcion == "3":
#         nombre_salida = 'Transaction_Count_Report.xlsx'
#         resumen_conteo = final_df.groupby(['Client', 'Currency']).size().reset_index(name='Total_Number_of_Transactions')
#         resumen_conteo.to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte de conteo generado: {nombre_salida}")

#     elif opcion == "4":
#         nombre_salida = 'Compliance_Report_Q4_2025.xlsx'
#         # Nota: La lista estricta incluye RUSSIAN FEDERATION. 
#         # Filtramos por los países solicitados por Compliance
#         paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
#         df_compliance = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
#         column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#         df_compliance[column_order].to_excel(nombre_salida, index=False)
#         print(f"\n[ÉXITO] Reporte de cumplimiento Q4 (Oct-Dec) generado: {nombre_salida}")

# else:
#     print("\n[ERROR] No se encontraron datos.")



import pandas as pd
import os
import glob
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime

def clean_currency(value):
    """Limpia valores de moneda y los convierte a float"""
    if pd.isna(value):
        return 0.0
    
    # Convertir a string y limpiar
    val_str = str(value).strip()
    
    # Remover espacios en blanco
    val_str = val_str.replace(' ', '')
    
    # Manejar casos especiales
    if val_str == '' or val_str.lower() in ['nan', 'none', 'null']:
        return 0.0
    
    # Si ya es un número válido
    try:
        return float(val_str)
    except:
        pass
    
    # Manejar formatos europeos (1.234,56) y americanos (1,234.56)
    if '.' in val_str and ',' in val_str:
        # Determinar cuál es el separador decimal
        last_dot = val_str.rfind('.')
        last_comma = val_str.rfind(',')
        
        if last_comma > last_dot:
            # Formato europeo: 1.234,56
            val_str = val_str.replace('.', '').replace(',', '.')
        else:
            # Formato americano: 1,234.56
            val_str = val_str.replace(',', '')
    elif ',' in val_str:
        # Solo comas - probablemente separador decimal europeo
        val_str = val_str.replace(',', '.')
    
    # Remover cualquier carácter no numérico excepto punto y signo negativo
    cleaned = ''
    has_dot = False
    for char in val_str:
        if char.isdigit():
            cleaned += char
        elif char == '.' and not has_dot:
            cleaned += char
            has_dot = True
        elif char == '-' and len(cleaned) == 0:
            cleaned += char
    
    try:
        return float(cleaned) if cleaned and cleaned != '-' else 0.0
    except:
        return 0.0

def get_geography(country):
    country_upper = str(country).upper().strip()
    
    mapping = {
        'AMERICAS': [
            'ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 
            'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA',
            'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 
            'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES',
            'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS', 'SURINAME'
        ],
        'EUROPE': [
            'POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 
            'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY',
            'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 
            'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS', 'LATVIA', 'SERBIA'
        ],
        'ASIA': [
            'CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 
            'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 
            'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 
            'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 
            'MYANMAR', 'THAILAND', 'LAO PEOPLE S DEMOCRATIC REP'
        ],
        'AFRICA': [
            'GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 
            'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 
            'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 
            'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 
            'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 
            'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA', 'SEYCHELLES', 'TOGO'
        ],
        'OCEANIA': [
            'SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 
            'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'
        ],
        'MIDDLE EAST': [
            'KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 
            'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 
            'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL', 'LYBYAN ARAB JAMAHIRIYA'
        ]
    }
    
    for region, countries in mapping.items():
        if country_upper in countries:
            return region
    return 'OTHER'

class MonthSelectorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Selector de Mes - Reporte FP&A")
        self.root.geometry("600x400")
        self.root.configure(bg='#f0f0f0')
        
        # Variables
        self.selected_months = []
        self.year_var = tk.StringVar(value="2024")
        
        # Estilo
        style = ttk.Style()
        style.theme_use('clam')
        
        # Header
        header = tk.Label(root, text="📊 Reporte Total Transacciones por Cliente", 
                         font=('Arial', 16, 'bold'), bg='#2c3e50', fg='white', pady=15)
        header.pack(fill='x')
        
        # Frame principal
        main_frame = tk.Frame(root, bg='#f0f0f0', padx=20, pady=20)
        main_frame.pack(fill='both', expand=True)
        
        # Selector de año
        year_frame = tk.Frame(main_frame, bg='#f0f0f0')
        year_frame.pack(pady=10)
        tk.Label(year_frame, text="Año:", font=('Arial', 11), bg='#f0f0f0').pack(side='left', padx=5)
        year_combo = ttk.Combobox(year_frame, textvariable=self.year_var, 
                                  values=['2023', '2024', '2025'], state='readonly', width=10)
        year_combo.pack(side='left')
        
        # Instrucciones
        tk.Label(main_frame, text="Selecciona los meses para el reporte:", 
                font=('Arial', 11), bg='#f0f0f0').pack(pady=(10, 5))
        
        # Frame para los meses
        months_frame = tk.Frame(main_frame, bg='white', relief='solid', borderwidth=1)
        months_frame.pack(pady=10, fill='both', expand=True)
        
        # Meses disponibles
        self.months = [
            ('01 January', 'Enero'), ('02 February', 'Febrero'), ('03 March', 'Marzo'),
            ('04 April', 'Abril'), ('05 May', 'Mayo'), ('06 June', 'Junio'),
            ('07 July', 'Julio'), ('08 August', 'Agosto'), ('09 September', 'Septiembre'),
            ('10 October', 'Octubre'), ('11 November', 'Noviembre'), ('12 December', 'Diciembre')
        ]
        
        self.checkbuttons = {}
        
        # Crear checkboxes en 3 columnas
        for i, (folder_name, display_name) in enumerate(self.months):
            row = i // 3
            col = i % 3
            
            var = tk.BooleanVar()
            cb = tk.Checkbutton(months_frame, text=display_name, variable=var,
                              font=('Arial', 10), bg='white', padx=10, pady=5)
            cb.grid(row=row, column=col, sticky='w', padx=15, pady=5)
            self.checkbuttons[folder_name] = var
        
        # Botones de selección rápida
        quick_frame = tk.Frame(main_frame, bg='#f0f0f0')
        quick_frame.pack(pady=10)
        
        tk.Button(quick_frame, text="✓ Seleccionar Todos", command=self.select_all,
                 bg='#3498db', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
        tk.Button(quick_frame, text="✗ Deseleccionar Todos", command=self.deselect_all,
                 bg='#95a5a6', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
        
        # Botón generar
        tk.Button(main_frame, text="🚀 Generar Reporte", command=self.generate_report,
                 bg='#27ae60', fg='white', font=('Arial', 12, 'bold'), 
                 padx=30, pady=10, relief='flat').pack(pady=20)
        
    def select_all(self):
        for var in self.checkbuttons.values():
            var.set(True)
    
    def deselect_all(self):
        for var in self.checkbuttons.values():
            var.set(False)
    
    def generate_report(self):
        # Obtener meses seleccionados
        selected = [month for month, var in self.checkbuttons.items() if var.get()]
        
        if not selected:
            messagebox.showwarning("Advertencia", "Por favor selecciona al menos un mes")
            return
        
        year = self.year_var.get()
        
        try:
            # Cargar tasas de cambio
            forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
            if not os.path.exists(forex_path):
                messagebox.showerror("Error", f"No se encontró el archivo: {forex_path}")
                return
            
            try:
                forex_df = pd.read_excel(forex_path, skiprows=6)
                forex_df.columns = forex_df.columns.str.strip()
                
                # Debug: Guardar valores originales antes de limpiar
                forex_df['ORIGINAL_RATE'] = forex_df['BUDGET RATE'].copy()
                
                # Limpiar BUDGET RATE con mejor manejo de errores
                forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)
                
                # Verificar que no hay valores 0 problemáticos
                if (forex_df['BUDGET RATE'] == 0).any():
                    problematic = forex_df[forex_df['BUDGET RATE'] == 0][['CURR CODE', 'ORIGINAL_RATE', 'BUDGET RATE']]
                    # Guardar para debug
                    problematic.to_excel('debug_forex_errors.xlsx', index=False)
                    
                    messagebox.showerror("Error en Tasas de Cambio", 
                        f"Encontré {len(problematic)} monedas con tasas inválidas.\n\n"
                        f"Se guardó el detalle en: debug_forex_errors.xlsx\n\n"
                        f"Por favor revisa y corrige el archivo:\n{forex_path}")
                    return
                
                # Eliminar columna de debug
                forex_df = forex_df.drop('ORIGINAL_RATE', axis=1)
                    
            except Exception as e:
                messagebox.showerror("Error al cargar tasas", 
                    f"No se pudo cargar el archivo de tasas de cambio:\n\n{str(e)}")
                return
            
            # Buscar archivos en los meses seleccionados
            all_files = []
            path_base = f'Transactions/transacciones/{year}'
            
            for mes in selected:
                ruta_mes = os.path.join(path_base, mes, "**/*.*")
                files = glob.glob(ruta_mes, recursive=True)
                all_files.extend(files)
            
            if not all_files:
                messagebox.showwarning("Advertencia", 
                    f"No se encontraron archivos en:\n{path_base}\nMeses: {', '.join(selected)}")
                return
            
            # Procesar archivos
            li = []
            archivos_procesados = 0
            archivos_crudos = 0
            
            for filename in all_files:
                if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
                    continue
                try:
                    if filename.endswith('.csv'):
                        df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
                    elif filename.endswith('.xlsx'):
                        df = pd.read_excel(filename, index_col=None, header=0)
                    else:
                        continue
                    
                    df.columns = df.columns.str.strip()
                    
                    # IMPORTANTE: Solo procesar archivos que NO tienen BUDGET RATE 
                    # (archivos crudos, no reportes ya procesados)
                    if 'BUDGET RATE' in df.columns or 'Total_USD' in df.columns:
                        archivos_procesados += 1
                        continue  # Saltar este archivo
                    
                    if 'Transaction' in df.columns:
                        df['Transaction'] = df['Transaction'].apply(clean_currency)
                        archivos_crudos += 1
                        li.append(df)
                except Exception as e:
                    print(f"Error en {filename}: {e}")
            
            if not li:
                messagebox.showwarning("Advertencia", 
                    f"No se encontraron archivos de transacciones CRUDOS.\n\n"
                    f"Archivos encontrados: {len(all_files)}\n"
                    f"Archivos ya procesados (ignorados): {archivos_procesados}\n"
                    f"Archivos crudos procesables: {archivos_crudos}\n\n"
                    f"Verifica que la carpeta contenga archivos originales de transacciones,\n"
                    f"no reportes previamente generados.")
                return
            
            # Generar reporte
            main_df = pd.concat(li, axis=0, ignore_index=True)
            final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
            final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
            
            # Guardar resultado
            column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
            output_filename = f'Transactions_by_Client_USD_{year}_{"_".join([m.split()[0] for m in selected])}.xlsx'
            
            final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({
                'Transaction': 'sum', 
                'Total_USD': 'sum'
            }).reset_index()[column_order].to_excel(output_filename, index=False)
            
            messagebox.showinfo("¡Éxito!", 
                f"✅ Reporte generado exitosamente:\n\n{output_filename}\n\n"
                f"Archivos procesados: {archivos_crudos}\n"
                f"Archivos ignorados (ya procesados): {archivos_procesados}\n"
                f"Total de registros: {len(final_df):,}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error:\n\n{str(e)}")

def run_console_mode():
    """Modo consola para opciones 2-5"""
    
    print("\n" + "="*60)
    print("SISTEMA DE REPORTES REGIONAL FP&A - MARSH")
    print("="*60)
    print("1. Total transacciones por cliente y moneda (con USD) - [GUI]")
    print("2. Reporte Países Latinoamericanos")
    print("3. Conteo de registros por Cliente y Moneda")
    print("4. Reporte Cumplimiento Q4-2025 (Rusia, Cuba, China, Venezuela)")
    print("5. Reporte por Sección de Mercado y Geografía (Análisis Estratégico)")
    
    opcion = input("\nSeleccione una opción (1-5): ")
    
    if opcion == "1":
        # Lanzar GUI
        root = tk.Tk()
        app = MonthSelectorGUI(root)
        root.mainloop()
        return
    
    # Para opciones 2-5, ejecutar código original
    forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
    forex_df = pd.read_excel(forex_path, skiprows=6)
    forex_df.columns = forex_df.columns.str.strip()
    forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)
    
    all_files = []
    if opcion == "4":
        meses_q4 = ['10 October', '11 November', '12 December']
        path_base = 'Transactions/transacciones/2024'
        for mes in meses_q4:
            ruta_mes = os.path.join(path_base, mes, "**/*.*")
            all_files.extend(glob.glob(ruta_mes, recursive=True))
    else:
        path_general = 'Transactions'
        all_files = glob.glob(os.path.join(path_general, "**/*.*"), recursive=True)
    
    li = []
    archivos_procesados = 0
    archivos_crudos = 0
    
    for filename in all_files:
        if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
            continue
        try:
            if filename.endswith('.csv'):
                df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
            elif filename.endswith('.xlsx'):
                df = pd.read_excel(filename, index_col=None, header=0)
            else:
                continue
            
            df.columns = df.columns.str.strip()
            
            # Solo procesar archivos crudos (sin BUDGET RATE o Total_USD)
            if 'BUDGET RATE' in df.columns or 'Total_USD' in df.columns:
                archivos_procesados += 1
                continue
            
            if 'Transaction' in df.columns:
                df['Transaction'] = df['Transaction'].apply(clean_currency)
                archivos_crudos += 1
                li.append(df)
        except Exception as e:
            print(f"Error en {filename}: {e}")
    
    print(f"\nArchivos analizados:")
    print(f"  - Archivos crudos procesados: {archivos_crudos}")
    print(f"  - Archivos ya procesados (ignorados): {archivos_procesados}")
    
    if li:
        main_df = pd.concat(li, axis=0, ignore_index=True)
        final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
        final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
        
        final_df['Market_Section'] = final_df['Client'].astype(str).str[0]
        final_df['Geography'] = final_df['Country'].apply(get_geography)
        
        if opcion == "5":
            nombre_salida = 'Market_Section_and_Geography_Analysis.xlsx'
            resumen_strat = final_df.groupby(['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country']).agg({
                'Transaction': 'sum',
                'Total_USD': 'sum'
            }).reset_index()
            
            column_order = ['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country', 'Transaction', 'Total_USD']
            resumen_strat[column_order].to_excel(nombre_salida, index=False)
            print(f"\n[ÉXITO] Reporte estratégico generado: {nombre_salida}")
        
        elif opcion == "2":
            nombre_salida = 'LatAm_Leaders_Filter.xlsx'
            paises_latam = ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'PARAGUAY', 'COSTA RICA', 'PANAMA', 'BOLIVIA', 'HONDURAS', 'NICARAGUA', 'EL SALVADOR', 'GUATEMALA', 'HAITI', 'DOMINICAN REPUBLIC']
            df_latam = final_df[final_df['Country'].str.upper().isin(paises_latam)].copy()
            column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
            df_latam[column_order].to_excel(nombre_salida, index=False)
            print(f"\n[ÉXITO] Reporte LatAm generado: {nombre_salida}")
        
        elif opcion == "3":
            nombre_salida = 'Transaction_Count_Report.xlsx'
            resumen_conteo = final_df.groupby(['Client', 'Currency']).size().reset_index(name='Total_Number_of_Transactions')
            resumen_conteo.to_excel(nombre_salida, index=False)
            print(f"\n[ÉXITO] Reporte de conteo generado: {nombre_salida}")
        
        elif opcion == "4":
            nombre_salida = 'Compliance_Report_Q4_2025.xlsx'
            paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
            df_compliance = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
            column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
            df_compliance[column_order].to_excel(nombre_salida, index=False)
            print(f"\n[ÉXITO] Reporte de cumplimiento Q4 (Oct-Dec) generado: {nombre_salida}")
    else:
        print("\n[ERROR] No se encontraron datos.")

if __name__ == "__main__":
    run_console_mode()
