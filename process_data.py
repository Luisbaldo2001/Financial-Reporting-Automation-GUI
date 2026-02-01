import pandas as pd
import os
import glob

# Función para limpiar números rebeldes (comas y puntos mezclados)
def clean_currency(value):
    if pd.isna(value):
        return 0.0
    # Convertimos a string para manipularlo
    val_str = str(value).strip()
    # Si detectamos que hay puntos y comas (ej: 1.234,56)
    if '.' in val_str and ',' in val_str:
        val_str = val_str.replace('.', '') # Quitamos el punto de miles
        val_str = val_str.replace(',', '.') # Cambiamos coma por decimal
    # Si solo hay coma (ej: 22,50)
    elif ',' in val_str:
        val_str = val_str.replace(',', '.')
    
    try:
        return float(val_str)
    except:
        return 0.0

# 1. Cargar las tasas de cambio (Fila 7 según imagen)
forex_df = pd.read_excel('Transactions/Copia de 2023 Budget FX Rates.xlsx', skiprows=6)
forex_df.columns = forex_df.columns.str.strip()

# Limpiamos también la tasa de presupuesto por si tiene comas
forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)

# 2. Unificar archivos de transacciones
path = 'Transactions' 
all_files = glob.glob(os.path.join(path, "**/*.*"), recursive=True)

li = []
for filename in all_files:
    if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
        continue

    try:
        if filename.endswith('.csv'):
            df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
        elif filename.endswith('.xlsx'):
            df = pd.read_excel(filename, index_col=None, header=0)
        
        # Limpiamos nombres de columnas de este archivo
        df.columns = df.columns.str.strip()
        
        # Limpiamos la columna de montos inmediatamente
        if 'Transaction' in df.columns:
            df['Transaction'] = df['Transaction'].apply(clean_currency)
            li.append(df)
            
    except Exception as e:
        print(f"Error procesando {filename}: {e}")

if li:
    main_df = pd.concat(li, axis=0, ignore_index=True)

    # 3. Cruce de datos (Merge)
    final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')

    # 4. Cálculo final
    final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']

    # 5. Análisis de "Market Section"
    final_df['Market_Section'] = final_df['Client'].astype(str).str[0]

    # Guardar con el motor openpyxl para asegurar que el archivo sea válido
    final_df.to_excel('Consolidated_Financial_Analysis.xlsx', index=False, engine='openpyxl')
    
    print("-" * 30)
    print("¡PROCESO COMPLETADO!")
    print(f"Se consolidaron {len(li)} archivos.")
    print("Resultado: Consolidated_Financial_Analysis.xlsx")
    print("-" * 30)
else:
    print("No se encontraron archivos válidos en /Transactions")