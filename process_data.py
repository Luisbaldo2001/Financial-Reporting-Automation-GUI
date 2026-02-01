
import pandas as pd
import os
import glob

def clean_currency(value):
    if pd.isna(value):
        return 0.0
    val_str = str(value).strip()
    if '.' in val_str and ',' in val_str:
        val_str = val_str.replace('.', '').replace(',', '.')
    elif ',' in val_str:
        val_str = val_str.replace(',', '.')
    try:
        return float(val_str)
    except:
        return 0.0

# 1. Cargar las tasas de cambio
forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
forex_df = pd.read_excel(forex_path, skiprows=6)
forex_df.columns = forex_df.columns.str.strip()
forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)

# --- MAPEO DE GEOGRAFÍA (ESTRICTO SEGÚN TU LISTA) ---
def get_geography(country):
    country_upper = str(country).upper().strip()
    
    mapping = {
        'AMERICAS': [
            'ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 
            'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA',
            'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 
            'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES',
            'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS'
        ],
        'EUROPE': [
            'POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 
            'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY',
            'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 
            'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS'
        ],
        'ASIA': [
            'CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 
            'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 
            'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 
            'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 
            "LAO PEOPLE'S DEMOCRATIC REP"
        ],
        'AFRICA': [
            'GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 
            'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 
            'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 
            'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 
            'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 
            'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA'
        ],
        'OCEANIA': [
            'SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 
            'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'
        ],
        'MIDDLE EAST': [
            'KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 
            'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 
            'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL'
        ]
    }
    
    for region, countries in mapping.items():
        if country_upper in countries:
            return region
    return 'OTHER'

# --- MENÚ INTERACTIVO ---
print("\n" + "="*60)
print("SISTEMA DE REPORTES REGIONAL FP&A - MARSH")
print("="*60)
print("1. Total transacciones por cliente y moneda (con USD)")
print("2. Reporte Países Latinoamericanos")
print("3. Conteo de registros por Cliente y Moneda")
print("4. Reporte Cumplimiento Q4-2025 (Rusia, Cuba, China, Venezuela)")
print("5. Reporte por Sección de Mercado y Geografía (Análisis Estratégico)")

opcion = input("\nSeleccione una opción (1-5): ")

# 2. Definición de rutas
all_files = []
if opcion == "4":
    # El trimestre 4 incluye Octubre, Noviembre y Diciembre
    meses_q4 = ['10 October', '11 November', '12 December']
    path_base = 'Transactions/transacciones/2024'
    for mes in meses_q4:
        ruta_mes = os.path.join(path_base, mes, "**/*.*")
        all_files.extend(glob.glob(ruta_mes, recursive=True))
else:
    # Para las demás opciones, revisamos toda la carpeta de transacciones
    path_general = 'Transactions'
    all_files = glob.glob(os.path.join(path_general, "**/*.*"), recursive=True)

# 3. Procesamiento
li = []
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
        if 'Transaction' in df.columns:
            df['Transaction'] = df['Transaction'].apply(clean_currency)
            li.append(df)
    except Exception as e:
        print(f"Error en {filename}: {e}")

# 4. Generación de reportes
if li:
    main_df = pd.concat(li, axis=0, ignore_index=True)
    final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
    final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
    
    # Nuevas Columnas: Sección de Mercado y Geografía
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

    elif opcion == "1":
        column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
        final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({'Transaction': 'sum', 'Total_USD': 'sum'}).reset_index()[column_order].to_excel('Transactions_by_Client_USD.xlsx', index=False)
        print("\n[ÉXITO] Reporte 1 generado.")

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
        # Nota: La lista estricta incluye RUSSIAN FEDERATION. 
        # Filtramos por los países solicitados por Compliance
        paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
        df_compliance = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
        column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
        df_compliance[column_order].to_excel(nombre_salida, index=False)
        print(f"\n[ÉXITO] Reporte de cumplimiento Q4 (Oct-Dec) generado: {nombre_salida}")

else:
    print("\n[ERROR] No se encontraron datos.")