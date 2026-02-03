

# import pandas as pd
# import os
# import glob
# import tkinter as tk
# from tkinter import ttk, messagebox
# from datetime import datetime

# def clean_currency(value):
#     """Limpia valores de moneda y los convierte a float"""
#     if pd.isna(value):
#         return 0.0
    
#     val_str = str(value).strip().replace(' ', '')
    
#     if val_str == '' or val_str.lower() in ['nan', 'none', 'null']:
#         return 0.0
    
#     try:
#         return float(val_str)
#     except:
#         pass
    
#     if '.' in val_str and ',' in val_str:
#         last_dot = val_str.rfind('.')
#         last_comma = val_str.rfind(',')
#         if last_comma > last_dot:
#             val_str = val_str.replace('.', '').replace(',', '.')
#         else:
#             val_str = val_str.replace(',', '')
#     elif ',' in val_str:
#         val_str = val_str.replace(',', '.')
    
#     cleaned = ''
#     has_dot = False
#     for char in val_str:
#         if char.isdigit():
#             cleaned += char
#         elif char == '.' and not has_dot:
#             cleaned += char
#             has_dot = True
#         elif char == '-' and len(cleaned) == 0:
#             cleaned += char
    
#     try:
#         return float(cleaned) if cleaned and cleaned != '-' else 0.0
#     except:
#         return 0.0

# def get_geography(country):
#     country_upper = str(country).upper().strip()
#     mapping = {
#         'AMERICAS': ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA', 'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES', 'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS', 'SURINAME'],
#         'EUROPE': ['POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY', 'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS', 'LATVIA', 'SERBIA'],
#         'ASIA': ['CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 'MYANMAR', 'THAILAND', 'LAO PEOPLE S DEMOCRATIC REP'],
#         'AFRICA': ['GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA', 'SEYCHELLES', 'TOGO'],
#         'OCEANIA': ['SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'],
#         'MIDDLE EAST': ['KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL', 'LYBYAN ARAB JAMAHIRIYA']
#     }
#     for region, countries in mapping.items():
#         if country_upper in countries:
#             return region
#     return 'OTHER'

# def save_with_format(df, filename, sheet_name, header_color='4472C4'):
#     """Guarda DataFrame con formato profesional"""
#     from openpyxl import Workbook
#     from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
#     from openpyxl.utils.dataframe import dataframe_to_rows
    
#     wb = Workbook()
#     ws = wb.active
#     ws.title = sheet_name
    
#     header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
#     header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type='solid')
#     header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
#     cell_alignment = Alignment(horizontal='left', vertical='center')
#     number_alignment = Alignment(horizontal='right', vertical='center')
#     border_style = Border(
#         left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'),
#         top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000')
#     )
#     alt_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    
#     num_cols = [i for i, col in enumerate(df.columns, 1) if 'RATE' in col.upper() or 'TRANSACTION' in col.upper() or 'USD' in col.upper() or 'NUMBER' in col.upper()]
    
#     for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
#         for c_idx, value in enumerate(row, 1):
#             cell = ws.cell(row=r_idx, column=c_idx, value=value)
#             cell.border = border_style
            
#             if r_idx == 1:
#                 cell.font = header_font
#                 cell.fill = header_fill
#                 cell.alignment = header_alignment
#             else:
#                 if c_idx in num_cols:
#                     cell.alignment = number_alignment
#                     if 'RATE' not in df.columns[c_idx-1].upper():
#                         cell.number_format = '#,##0.00'
#                 else:
#                     cell.alignment = cell_alignment
#                 if r_idx % 2 == 0:
#                     cell.fill = alt_fill
    
#     for col_idx in range(1, len(df.columns) + 1):
#         max_length = max(len(str(cell.value)) for cell in ws[chr(64 + col_idx)] if cell.value)
#         ws.column_dimensions[chr(64 + col_idx)].width = min(max_length + 2, 50)
    
#     ws.auto_filter.ref = ws.dimensions
#     ws.freeze_panes = 'A2'
#     wb.save(filename)


# def create_option1_pivots(output_filename, grouped_df_raw):
#     """
#     Crea 3 tablas dinámicas / hojas para la Opción 1.
#     grouped_df_raw = final_df agrupado con columnas: Client, Currency, BUDGET RATE, Country, Transaction, Total_USD
    
#     Pivot 1 (win32com): Suma Total_USD → Filas: Client + Country  (igual a la imagen)
#     Pivot 2 (win32com): Conteo de transacciones por Cliente → xlCount sobre Country
#     Pivot 3 (openpyxl): % del total por Cliente — dos columnas exactas, calculado en Python
#     """
#     import win32com.client as win32

#     abs_path = os.path.abspath(output_filename)

#     # ── abrir Excel invisible ──
#     excel = win32.Dispatch("Excel.Application")
#     excel.Visible = False
#     excel.DisplayAlerts = False
#     wb = excel.Workbooks.Open(abs_path)
#     ws_data = wb.Sheets("Transactions by Client")

#     # ── rango fuente ──
#     last_row = ws_data.UsedRange.Rows.Count
#     last_col = ws_data.UsedRange.Columns.Count
#     data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))

#     pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)

#     # ════════════════════════════════════════════════════════
#     # TABLA 1 — Suma de Total_USD por Cliente / País
#     # Estructura idéntica a la imagen: Client (padre) → Country (hijo)
#     # ════════════════════════════════════════════════════════
#     ws_p1 = wb.Sheets.Add()
#     ws_p1.Name = "P1_USD_Cliente_Pais"

#     pt1 = pivot_cache.CreatePivotTable(
#         TableDestination=ws_p1.Range("A3"),
#         TableName="PT_USD_ClientePais"
#     )

#     # Filas: Client (nivel superior) y Country (nivel inferior)
#     pt1.PivotFields("Client").Orientation  = 1   # xlRowField
#     pt1.PivotFields("Country").Orientation = 1   # xlRowField  → sub-fila automática

#     # Valor: suma de Total_USD
#     d1 = pt1.PivotFields("Total_USD")
#     d1.Orientation  = 4       # xlDataField
#     d1.Function     = -4157   # xlSum
#     d1.NumberFormat  = "#,##0.00"
#     d1.Name         = "Suma de Total_USD"

#     pt1.TableStyle2 = "PivotStyleMedium9"
#     pt1.PivotFields("Client").AutoSort(2, "Suma de Total_USD")   # desc por total

#     # Título
#     ws_p1.Range("A1").Value     = "1) Suma de Transferencias USD por Cliente (desglosado por País)"
#     ws_p1.Range("A1").Font.Size = 14
#     ws_p1.Range("A1").Font.Bold = True

#     # ════════════════════════════════════════════════════════
#     # TABLA 2 — Número total de transacciones por Cliente
#     # xlCount sobre "Country" → cuenta cada fila (= cada transacción agrupada)
#     # ════════════════════════════════════════════════════════
#     ws_p2 = wb.Sheets.Add()
#     ws_p2.Name = "P2_Conteo_Cliente"

#     pt2 = pivot_cache.CreatePivotTable(
#         TableDestination=ws_p2.Range("A3"),
#         TableName="PT_Conteo_Cliente"
#     )

#     pt2.PivotFields("Client").Orientation = 1   # xlRowField

#     d2 = pt2.PivotFields("Country")
#     d2.Orientation  = 4       # xlDataField
#     d2.Function     = -4112   # xlCount
#     d2.NumberFormat  = "#,##0"
#     d2.Name         = "Número de Transacciones"

#     pt2.TableStyle2 = "PivotStyleMedium9"
#     pt2.PivotFields("Client").AutoSort(2, "Número de Transacciones")

#     ws_p2.Range("A1").Value     = "2) Número Total de Transacciones por Cliente"
#     ws_p2.Range("A1").Font.Size = 14
#     ws_p2.Range("A1").Font.Bold = True

#     # ── guardar y cerrar Excel ──
#     wb.Save()
#     wb.Close()
#     excel.Quit()

#     # ════════════════════════════════════════════════════════
#     # TABLA 3 — % del Total por Cliente (dos columnas exactas)
#     # Se calcula en pandas y se escribe con openpyxl para evitar
#     # el bug de xlPercentOfTotal / #N/A.
#     # ════════════════════════════════════════════════════════
#     from openpyxl import load_workbook
#     from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, numbers

#     # --- datos: suma USD por cliente ---
#     pct_df = (
#         grouped_df_raw.groupby("Client")["Total_USD"]
#         .sum()
#         .reset_index()
#         .rename(columns={"Total_USD": "Total_USD"})
#         .sort_values("Total_USD", ascending=False)
#         .reset_index(drop=True)
#     )
#     total_global = pct_df["Total_USD"].sum()
#     pct_df["% del Total"] = pct_df["Total_USD"] / total_global   # valor 0-1

#     # --- styles ---
#     header_font   = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
#     header_fill   = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
#     header_align  = Alignment(horizontal="center", vertical="center")
#     left_align    = Alignment(horizontal="left",  vertical="center")
#     right_align   = Alignment(horizontal="right", vertical="center")
#     border        = Border(
#         left=Side(style="thin"), right=Side(style="thin"),
#         top =Side(style="thin"), bottom=Side(style="thin")
#     )
#     alt_fill      = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
#     total_font    = Font(name="Calibri", size=11, bold=True)
#     total_fill    = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")

#     # --- abrir workbook existente y agregar hoja ---
#     wb_openpyxl = load_workbook(output_filename)
#     ws = wb_openpyxl.create_sheet("P3_Pct_Cliente")

#     # título
#     ws.merge_cells("A1:B1")
#     ws["A1"].value     = "3) Participación (%) del Total USD por Cliente"
#     ws["A1"].font      = Font(name="Calibri", size=14, bold=True, color="2C3E50")
#     ws["A1"].alignment = Alignment(horizontal="center")

#     # encabezados en fila 3
#     headers = ["Cliente", "% del Total"]
#     for col_idx, h in enumerate(headers, 1):
#         cell = ws.cell(row=3, column=col_idx, value=h)
#         cell.font      = header_font
#         cell.fill      = header_fill
#         cell.alignment = header_align
#         cell.border    = border

#     # datos desde fila 4
#     for i, row in pct_df.iterrows():
#         row_idx = i + 4                                          # fila en Excel

#         # Cliente
#         c1 = ws.cell(row=row_idx, column=1, value=row["Client"])
#         c1.font      = Font(name="Calibri", size=11)
#         c1.alignment = left_align
#         c1.border    = border

#         # % del Total  (valor float 0-1 → formato porcentaje de Excel)
#         c2 = ws.cell(row=row_idx, column=2, value=row["% del Total"])
#         c2.number_format = "0.00%"
#         c2.font          = Font(name="Calibri", size=11)
#         c2.alignment     = right_align
#         c2.border        = border

#         # filas alternadas
#         if row_idx % 2 == 0:
#             c1.fill = alt_fill
#             c2.fill = alt_fill

#     # fila de total
#     total_row = len(pct_df) + 4
#     ct1 = ws.cell(row=total_row, column=1, value="TOTAL")
#     ct1.font      = total_font
#     ct1.fill      = total_fill
#     ct1.alignment = left_align
#     ct1.border    = border

#     ct2 = ws.cell(row=total_row, column=2, value=1.0)          # 100 %
#     ct2.number_format = "0.00%"
#     ct2.font          = total_font
#     ct2.fill          = total_fill
#     ct2.alignment     = right_align
#     ct2.border        = border

#     # anchos de columna
#     ws.column_dimensions["A"].width = 38
#     ws.column_dimensions["B"].width = 18

#     # congelar desde fila 4
#     ws.freeze_panes = "A4"

#     wb_openpyxl.save(output_filename)
#     print("   ✓ P3: % del Total por Cliente creada con openpyxl")


# class MainMenuGUI:
#     def __init__(self, root):
#         self.root = root
#         self.root.title("Sistema de Reportes FP&A - MARSH")
#         self.root.geometry("700x650")
#         self.root.configure(bg='#f0f0f0')
        
#         style = ttk.Style()
#         style.theme_use('clam')
        
#         header = tk.Label(root, text="📊 Sistema de Reportes Regional FP&A", 
#                          font=('Arial', 18, 'bold'), bg='#2c3e50', fg='white', pady=20)
#         header.pack(fill='x')
        
#         main_frame = tk.Frame(root, bg='#f0f0f0', padx=30, pady=30)
#         main_frame.pack(fill='both', expand=True)
        
#         tk.Label(main_frame, text="Selecciona el tipo de reporte:", 
#                 font=('Arial', 12, 'bold'), bg='#f0f0f0').pack(pady=(0, 20))
        
#         self.create_option_button(main_frame, "📈 Opción 1: Transacciones por Cliente y Moneda", 
#             "Reporte general con selección de meses específicos", "#4472C4", lambda: self.open_selector(1))
#         self.create_option_button(main_frame, "🌎 Opción 2: Países Latinoamericanos",
#             "Filtrado de transacciones para LatAm", "#4472C4", lambda: self.open_selector(2))
#         self.create_option_button(main_frame, "📊 Opción 3: Conteo de Transacciones",
#             "Resumen de conteo por cliente y moneda", "#4472C4", lambda: self.open_selector(3))
#         self.create_option_button(main_frame, "⚠️ Opción 4: Reporte de Cumplimiento Q4",
#             "Rusia, Cuba, China, Venezuela", "#C00000", lambda: self.open_selector(4))
#         self.create_option_button(main_frame, "🎯 Opción 5: Análisis por Mercado y Geografía",
#             "Reporte estratégico con Market Section", "#70AD47", lambda: self.open_selector(5))
        
#         footer = tk.Label(main_frame, text="Todos los reportes se generan con formato profesional • Selector de meses en todas las opciones",
#             font=('Arial', 9, 'italic'), bg='#f0f0f0', fg='#7f8c8d')
#         footer.pack(side='bottom', pady=10)
    
#     def create_option_button(self, parent, title, subtitle, color, command):
#         frame = tk.Frame(parent, bg='white', relief='solid', borderwidth=1)
#         frame.pack(fill='x', pady=8)
        
#         color_bar = tk.Frame(frame, bg=color, width=8)
#         color_bar.pack(side='left', fill='y')
        
#         content = tk.Frame(frame, bg='white')
#         content.pack(side='left', fill='both', expand=True, padx=15, pady=12)
        
#         tk.Label(content, text=title, font=('Arial', 11, 'bold'), bg='white', anchor='w').pack(anchor='w')
#         tk.Label(content, text=subtitle, font=('Arial', 9), bg='white', fg='#7f8c8d', anchor='w').pack(anchor='w')
        
#         btn_frame = tk.Frame(frame, bg='white')
#         btn_frame.pack(side='right', padx=10)
        
#         tk.Button(btn_frame, text="Generar →", command=command, bg=color, fg='white', 
#                  font=('Arial', 10, 'bold'), padx=20, pady=8, relief='flat', cursor='hand2').pack()
    
#     def open_selector(self, option):
#         MonthSelectorWindow(self.root, option)

# class MonthSelectorWindow:
#     def __init__(self, parent, option):
#         self.option = option
#         self.window = tk.Toplevel(parent)
        
#         titles = {
#             1: "📈 Transacciones por Cliente y Moneda",
#             2: "🌎 Países Latinoamericanos",
#             3: "📊 Conteo de Transacciones",
#             4: "⚠️ Reporte de Cumplimiento",
#             5: "🎯 Análisis por Mercado y Geografía"
#         }
        
#         self.window.title(f"Selector de Meses - Opción {option}")
#         self.window.geometry("600x500")
#         self.window.configure(bg='#f0f0f0')
#         self.year_var = tk.StringVar(value="2024")
        
#         header = tk.Label(self.window, text=titles[option], 
#                          font=('Arial', 16, 'bold'), bg='#2c3e50', fg='white', pady=15)
#         header.pack(fill='x')
        
#         main_frame = tk.Frame(self.window, bg='#f0f0f0', padx=20, pady=20)
#         main_frame.pack(fill='both', expand=True)
        
#         year_frame = tk.Frame(main_frame, bg='#f0f0f0')
#         year_frame.pack(pady=10)
#         tk.Label(year_frame, text="Año:", font=('Arial', 11), bg='#f0f0f0').pack(side='left', padx=5)
#         ttk.Combobox(year_frame, textvariable=self.year_var, values=['2023', '2024', '2025'], 
#                     state='readonly', width=10).pack(side='left')
        
#         tk.Label(main_frame, text="Selecciona los meses para el reporte:", 
#                 font=('Arial', 11), bg='#f0f0f0').pack(pady=(10, 5))
        
#         months_frame = tk.Frame(main_frame, bg='white', relief='solid', borderwidth=1)
#         months_frame.pack(pady=10, fill='both', expand=True)
        
#         self.months = [('01 January', 'Enero'), ('02 February', 'Febrero'), ('03 March', 'Marzo'),
#             ('04 April', 'Abril'), ('05 May', 'Mayo'), ('06 June', 'Junio'),
#             ('07 July', 'Julio'), ('08 August', 'Agosto'), ('09 September', 'Septiembre'),
#             ('10 October', 'Octubre'), ('11 November', 'Noviembre'), ('12 December', 'Diciembre')]
        
#         self.checkbuttons = {}
#         for i, (folder_name, display_name) in enumerate(self.months):
#             var = tk.BooleanVar()
#             cb = tk.Checkbutton(months_frame, text=display_name, variable=var,
#                               font=('Arial', 10), bg='white', padx=10, pady=5)
#             cb.grid(row=i//3, column=i%3, sticky='w', padx=15, pady=5)
#             self.checkbuttons[folder_name] = var
        
#         quick_frame = tk.Frame(main_frame, bg='#f0f0f0')
#         quick_frame.pack(pady=10)
#         tk.Button(quick_frame, text="✓ Seleccionar Todos", command=lambda: [v.set(True) for v in self.checkbuttons.values()],
#                  bg='#3498db', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
#         tk.Button(quick_frame, text="✗ Deseleccionar Todos", command=lambda: [v.set(False) for v in self.checkbuttons.values()],
#                  bg='#95a5a6', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
        
#         button_frame = tk.Frame(main_frame, bg='#f0f0f0')
#         button_frame.pack(pady=15)
#         tk.Button(button_frame, text="← Volver", command=self.window.destroy,
#                  bg='#95a5a6', fg='white', font=('Arial', 10), padx=20, pady=10, relief='flat').pack(side='left', padx=5)
#         tk.Button(button_frame, text="🚀 Generar Reporte", command=self.generate_report,
#                  bg='#27ae60', fg='white', font=('Arial', 12, 'bold'), padx=30, pady=10, relief='flat').pack(side='left', padx=5)
    
#     def generate_report(self):
#         selected = [month for month, var in self.checkbuttons.items() if var.get()]
#         if not selected:
#             messagebox.showwarning("Advertencia", "Por favor selecciona al menos un mes")
#             return
#         year = self.year_var.get()
#         parent = self.window.master
#         self.window.destroy()
#         parent.withdraw()
#         generate_report(parent, self.option, selected, year)

# def generate_report(parent, option, selected_months, year):
#     print("\n" + "="*60)
#     print("⏳ GENERANDO REPORTE - POR FAVOR ESPERE")
#     print("="*60)
    
#     progress_window = tk.Toplevel(parent)
#     progress_window.title("Procesando...")
#     progress_window.geometry("450x180")
#     progress_window.configure(bg='#f0f0f0')
#     progress_window.transient(parent)
#     progress_window.grab_set()
    
#     progress_window.update_idletasks()
#     x = (progress_window.winfo_screenwidth() // 2) - (450 // 2)
#     y = (progress_window.winfo_screenheight() // 2) - (180 // 2)
#     progress_window.geometry(f'450x180+{x}+{y}')
    
#     tk.Label(progress_window, text="⏳ Generando Reporte", 
#              font=('Arial', 16, 'bold'), bg='#f0f0f0', fg='#2c3e50').pack(pady=20)
    
#     status_label = tk.Label(progress_window, text="Iniciando proceso...", 
#                            font=('Arial', 11), bg='#f0f0f0', fg='#7f8c8d')
#     status_label.pack(pady=10)
    
#     progress_bar = ttk.Progressbar(progress_window, mode='indeterminate', length=350)
#     progress_bar.pack(pady=15)
#     progress_bar.start(10)
    
#     def do_work():
#         try:
#             print("📂 Cargando tasas de cambio...")
#             status_label.config(text="📂 Cargando tasas de cambio...")
#             progress_window.update()
#             forex_df = load_forex()
#             print("   ✓ Tasas cargadas correctamente\n")
            
#             print("🔍 Buscando archivos en los meses seleccionados...")
#             status_label.config(text="🔍 Buscando archivos en los meses seleccionados...")
#             progress_window.update()
#             all_files = get_files_for_months(selected_months, year)
            
#             if not all_files:
#                 progress_window.destroy()
#                 print("   ✗ No se encontraron archivos\n")
#                 print("="*60 + "\n")
#                 messagebox.showwarning("Advertencia", "No se encontraron archivos en los meses seleccionados")
#                 parent.deiconify()
#                 return
            
#             print(f"   ✓ {len(all_files)} archivos encontrados\n")
            
#             print(f"📊 Procesando {len(all_files)} archivos...")
#             status_label.config(text=f"📊 Procesando {len(all_files)} archivos encontrados...")
#             progress_window.update()
#             li, stats = process_files(all_files)
            
#             if not li:
#                 progress_window.destroy()
#                 print(f"   ✗ No se encontraron archivos crudos")
#                 print(f"   ⚠  Ignorados (ya procesados): {stats['procesados']}\n")
#                 print("="*60 + "\n")
#                 messagebox.showwarning("Advertencia", f"No se encontraron archivos crudos.\n\nArchivos ya procesados (ignorados): {stats['procesados']}")
#                 parent.deiconify()
#                 return
            
#             print(f"   ✓ Archivos procesados: {stats['crudos']}")
#             print(f"   ⏭  Archivos ignorados: {stats['procesados']}\n")
            
#             print("🔄 Combinando datos y calculando totales...")
#             status_label.config(text="🔄 Combinando datos y calculando totales...")
#             progress_window.update()
#             main_df = pd.concat(li, axis=0, ignore_index=True)
#             final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
#             final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
#             print(f"   ✓ Total registros: {len(final_df):,}\n")
            
#             print("✨ Aplicando formato profesional al Excel...")
#             status_label.config(text="✨ Aplicando formato profesional al Excel...")
#             progress_window.update()
            
#             if option == 1:
#                 column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#                 grouped_df = final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({
#                     'Transaction': 'sum', 'Total_USD': 'sum'
#                 }).reset_index()[column_order]
#                 output_filename = f'Transactions_by_Client_USD_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
#                 save_with_format(grouped_df, output_filename, "Transactions by Client")

#                 print("📊 Creando tablas dinámicas para Opción 1...")
#                 try:
#                     create_option1_pivots(output_filename, grouped_df)
#                     print("   ✓ P1: USD por Cliente / País")
#                     print("   ✓ P2: Conteo de transacciones por Cliente")
#                     print("   ✓ P3: % del Total por Cliente\n")
#                     msg = "Reporte de transacciones generado con 3 tablas dinámicas"
#                 except ImportError:
#                     print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
#                     msg = "Reporte de transacciones generado (sin tablas dinámicas - instala pywin32)"
#                 except Exception as e:
#                     print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
#                     msg = "Reporte de transacciones generado (error en tablas dinámicas)"
            
#             elif option == 2:
#                 paises_latam = ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'PARAGUAY', 'COSTA RICA', 'PANAMA', 'BOLIVIA', 'HONDURAS', 'NICARAGUA', 'EL SALVADOR', 'GUATEMALA', 'HAITI', 'DOMINICAN REPUBLIC']
#                 df_final = final_df[final_df['Country'].str.upper().isin(paises_latam)].copy()
#                 column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#                 output_filename = f'LatAm_Leaders_Filter_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
#                 save_with_format(df_final[column_order], output_filename, 'LatAm Leaders')
                
#                 # CREAR 3 TABLAS DINÁMICAS PARA OPCIÓN 2
#                 print("📊 Creando tablas dinámicas para análisis LatAm...")
#                 try:
#                     import win32com.client
                    
#                     abs_path = os.path.abspath(output_filename)
                    
#                     excel = win32com.client.Dispatch("Excel.Application")
#                     excel.Visible = False
#                     excel.DisplayAlerts = False
                    
#                     wb = excel.Workbooks.Open(abs_path)
#                     ws_data = wb.Sheets("LatAm Leaders")
                    
#                     last_row = ws_data.UsedRange.Rows.Count
#                     last_col = ws_data.UsedRange.Columns.Count
#                     data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    
#                     pivot_cache = wb.PivotCaches().Create(
#                         SourceType=1,
#                         SourceData=data_range
#                     )
                    
#                     # TABLA 1: Suma USD por País → desglosado por Cliente
#                     ws_p1 = wb.Sheets.Add()
#                     ws_p1.Name = "P1_USD_Pais_Cliente"
                    
#                     pt1 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p1.Range("A3"),
#                         TableName="PT_USD_PaisCliente"
#                     )
                    
#                     pt1.PivotFields("Country").Orientation = 1
#                     pt1.PivotFields("Client").Orientation = 1
                    
#                     df1 = pt1.PivotFields("Total_USD")
#                     df1.Orientation = 4
#                     df1.Function = -4157
#                     df1.NumberFormat = "#,##0.00"
#                     df1.Name = "Suma de Total_USD"
                    
#                     pt1.TableStyle2 = "PivotStyleMedium9"
#                     pt1.PivotFields("Country").AutoSort(2, "Suma de Total_USD")
                    
#                     ws_p1.Range("A1").Value = "1) Suma de Transferencias USD por País (desglosado por Cliente)"
#                     ws_p1.Range("A1").Font.Size = 14
#                     ws_p1.Range("A1").Font.Bold = True
                    
#                     # TABLA 2: Conteo de transacciones por País → desglosado por Cliente
#                     ws_p2 = wb.Sheets.Add()
#                     ws_p2.Name = "P2_Count_Pais_Cliente"
                    
#                     pt2 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p2.Range("A3"),
#                         TableName="PT_Count_PaisCliente"
#                     )
                    
#                     pt2.PivotFields("Country").Orientation = 1
#                     pt2.PivotFields("Client").Orientation = 1
                    
#                     df2 = pt2.PivotFields("Currency")
#                     df2.Orientation = 4
#                     df2.Function = -4112
#                     df2.NumberFormat = "#,##0"
#                     df2.Name = "Cuenta de Total_USD"
                    
#                     pt2.TableStyle2 = "PivotStyleMedium9"
#                     pt2.PivotFields("Country").AutoSort(2, "Cuenta de Total_USD")
                    
#                     ws_p2.Range("A1").Value = "2) Número Total de Transacciones por País (desglosado por Cliente)"
#                     ws_p2.Range("A1").Font.Size = 14
#                     ws_p2.Range("A1").Font.Bold = True
                    
#                     # TABLA 3: Suma USD por País (simple, sin desglose)
#                     ws_p3 = wb.Sheets.Add()
#                     ws_p3.Name = "P3_USD_por_Pais"
                    
#                     pt3 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p3.Range("A3"),
#                         TableName="PT_USD_Pais"
#                     )
                    
#                     pt3.PivotFields("Country").Orientation = 1
                    
#                     df3 = pt3.PivotFields("Total_USD")
#                     df3.Orientation = 4
#                     df3.Function = -4157
#                     df3.NumberFormat = "#,##0.00"
#                     df3.Name = "Suma de Total_USD"
                    
#                     pt3.TableStyle2 = "PivotStyleMedium9"
#                     pt3.PivotFields("Country").AutoSort(2, "Suma de Total_USD")
                    
#                     ws_p3.Range("A1").Value = "3) Suma de Transferencias USD por País"
#                     ws_p3.Range("A1").Font.Size = 14
#                     ws_p3.Range("A1").Font.Bold = True
                    
#                     wb.Save()
#                     wb.Close()
#                     excel.Quit()
                    
#                     print(f"   ✓ 3 Tablas dinámicas creadas exitosamente")
#                     print(f"   ✓ P1: USD por País (desglosado por Cliente)")
#                     print(f"   ✓ P2: Conteo de transacciones por País y Cliente")
#                     print(f"   ✓ P3: Total USD por País\n")
                    
#                     msg = "Reporte LatAm generado con 3 tablas dinámicas"
                    
#                 except ImportError:
#                     print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
#                     msg = "Reporte LatAm generado (sin tablas dinámicas - instala pywin32)"
#                 except Exception as e:
#                     print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
#                     msg = "Reporte LatAm generado (error en tablas dinámicas)"
            
#             elif option == 3:
#                 df_final = final_df.groupby(['Client', 'Currency']).size().reset_index(name='Total_Number_of_Transactions')
#                 output_filename = f'Transaction_Count_Report_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                
#                 save_with_format(df_final, output_filename, 'Transaction Count')
                
#                 print("📊 Creando tabla dinámica real de Excel...")
#                 try:
#                     import win32com.client
                    
#                     abs_path = os.path.abspath(output_filename)
                    
#                     excel = win32com.client.Dispatch("Excel.Application")
#                     excel.Visible = False
#                     excel.DisplayAlerts = False
                    
#                     wb = excel.Workbooks.Open(abs_path)
#                     ws_data = wb.Sheets("Transaction Count")
                    
#                     last_row = ws_data.UsedRange.Rows.Count
#                     last_col = ws_data.UsedRange.Columns.Count
#                     data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    
#                     pivot_cache = wb.PivotCaches().Create(
#                         SourceType=1,
#                         SourceData=data_range
#                     )
                    
#                     ws_pivot1 = wb.Sheets.Add()
#                     ws_pivot1.Name = "Pivot_Analysis"
                    
#                     pivot_table1 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_pivot1.Range("A3"),
#                         TableName="PivotTable_ClientSummary"
#                     )
                    
#                     pivot_table1.PivotFields("Client").Orientation = 1
                    
#                     data_field1 = pivot_table1.PivotFields("Total_Number_of_Transactions")
#                     data_field1.Orientation = 4
#                     data_field1.Function = -4157
#                     data_field1.NumberFormat = "#,##0"
#                     data_field1.Name = "Suma de Total_Number_of_Transactions"
                    
#                     pivot_table1.TableStyle2 = "PivotStyleMedium9"
#                     pivot_table1.PivotFields("Client").AutoSort(2, "Suma de Total_Number_of_Transactions")
                    
#                     ws_pivot1.Range("A1").Value = "Análisis: Total de Transacciones por Cliente"
#                     ws_pivot1.Range("A1").Font.Size = 14
#                     ws_pivot1.Range("A1").Font.Bold = True
                    
#                     ws_pivot2 = wb.Sheets.Add()
#                     ws_pivot2.Name = "Pivot_Currency_Summary"
                    
#                     pivot_table2 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_pivot2.Range("A3"),
#                         TableName="PivotTable_CurrencySummary"
#                     )
                    
#                     pivot_table2.PivotFields("Currency").Orientation = 1
                    
#                     data_field2 = pivot_table2.PivotFields("Total_Number_of_Transactions")
#                     data_field2.Orientation = 4
#                     data_field2.Function = -4157
#                     data_field2.NumberFormat = "#,##0"
#                     data_field2.Name = "Suma de Total_Number_of_Transactions"
                    
#                     pivot_table2.TableStyle2 = "PivotStyleMedium9"
#                     pivot_table2.PivotFields("Currency").AutoSort(2, "Suma de Total_Number_of_Transactions")
                    
#                     ws_pivot2.Range("A1").Value = "Resumen Total por Moneda"
#                     ws_pivot2.Range("A1").Font.Size = 14
#                     ws_pivot2.Range("A1").Font.Bold = True
                    
#                     wb.Save()
#                     wb.Close()
#                     excel.Quit()
                    
#                     print(f"   ✓ Tablas dinámicas creadas exitosamente")
#                     print(f"   ✓ Hoja 1: 'Pivot_Analysis' - Total por Cliente")
#                     print(f"   ✓ Hoja 2: 'Pivot_Currency_Summary' - Total por Moneda\n")
                    
#                     msg = "Reporte de conteo generado con tablas dinámicas"
                    
#                 except ImportError:
#                     print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
#                     msg = "Reporte de conteo generado (sin tablas dinámicas - instala pywin32)"
#                 except Exception as e:
#                     print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
#                     msg = "Reporte de conteo generado (error en tablas dinámicas)"
            
#             elif option == 4:
#                 paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
#                 df_final = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
#                 column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
#                 output_filename = f'Compliance_Report_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
#                 save_with_format(df_final[column_order], output_filename, 'Compliance Q4', 'C00000')
#                 msg = "Reporte de cumplimiento generado"
            
#             elif option == 5:
#                 final_df['Market_Section'] = final_df['Client'].astype(str).str[0]
#                 final_df['Geography'] = final_df['Country'].apply(get_geography)
#                 df_final = final_df.groupby(['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country']).agg({
#                     'Transaction': 'sum', 'Total_USD': 'sum'
#                 }).reset_index()
#                 column_order = ['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country', 'Transaction', 'Total_USD']
#                 output_filename = f'Market_Section_and_Geography_Analysis_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
#                 save_with_format(df_final[column_order], output_filename, 'Market Analysis', '70AD47')
                
#                 print("📊 Creando 5 tablas dinámicas para análisis estratégico...")
#                 try:
#                     import win32com.client
                    
#                     abs_path = os.path.abspath(output_filename)
                    
#                     excel = win32com.client.Dispatch("Excel.Application")
#                     excel.Visible = False
#                     excel.DisplayAlerts = False
                    
#                     wb = excel.Workbooks.Open(abs_path)
#                     ws_data = wb.Sheets("Market Analysis")
                    
#                     last_row = ws_data.UsedRange.Rows.Count
#                     last_col = ws_data.UsedRange.Columns.Count
#                     data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    
#                     pivot_cache = wb.PivotCaches().Create(
#                         SourceType=1,
#                         SourceData=data_range
#                     )
                    
#                     # TABLA 1
#                     ws_p1 = wb.Sheets.Add()
#                     ws_p1.Name = "P1_USD_por_Geografia"
                    
#                     pt1 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p1.Range("A3"),
#                         TableName="PT_USD_Geografia"
#                     )
                    
#                     pt1.PivotFields("Geography").Orientation = 1
#                     df1 = pt1.PivotFields("Total_USD")
#                     df1.Orientation = 4
#                     df1.Function = -4157
#                     df1.NumberFormat = "#,##0.00"
#                     df1.Name = "Suma de Total_USD"
                    
#                     pt1.TableStyle2 = "PivotStyleMedium9"
#                     pt1.PivotFields("Geography").AutoSort(2, "Suma de Total_USD")
                    
#                     ws_p1.Range("A1").Value = "1) Suma Total USD por Geografía"
#                     ws_p1.Range("A1").Font.Size = 14
#                     ws_p1.Range("A1").Font.Bold = True
                    
#                     # TABLA 2
#                     ws_p2 = wb.Sheets.Add()
#                     ws_p2.Name = "P2_Count_por_Geografia"
                    
#                     pt2 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p2.Range("A3"),
#                         TableName="PT_Count_Geografia"
#                     )
                    
#                     pt2.PivotFields("Geography").Orientation = 1
#                     df2 = pt2.PivotFields("Country")
#                     df2.Orientation = 4
#                     df2.Function = -4112
#                     df2.NumberFormat = "#,##0"
#                     df2.Name = "Cuenta de Country"
                    
#                     pt2.TableStyle2 = "PivotStyleMedium9"
#                     pt2.PivotFields("Geography").AutoSort(2, "Cuenta de Country")
                    
#                     ws_p2.Range("A1").Value = "2) Número de Transacciones por Geografía"
#                     ws_p2.Range("A1").Font.Size = 14
#                     ws_p2.Range("A1").Font.Bold = True
                    
#                     # TABLA 3
#                     ws_p3 = wb.Sheets.Add()
#                     ws_p3.Name = "P3_USD_MarketSection_Pct"
                    
#                     pt3 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p3.Range("A3"),
#                         TableName="PT_Market_Pct"
#                     )
                    
#                     pt3.PivotFields("Market_Section").Orientation = 1
                    
#                     df3 = pt3.PivotFields("Client")
#                     df3.Orientation  = 4
#                     df3.Function     = -4112
#                     df3.NumberFormat  = "#,##0"
#                     df3.Name         = "Cantidad de Registros"
                    
#                     pt3.TableStyle2 = "PivotStyleMedium9"
#                     pt3.PivotFields("Market_Section").AutoSort(2, "Cantidad de Registros")
                    
#                     ws_p3.Range("A1").Value = "3) Cantidad de Registros por Market Section"
#                     ws_p3.Range("A1").Font.Size = 14
#                     ws_p3.Range("A1").Font.Bold = True
                    
#                     # TABLA 4
#                     ws_p4 = wb.Sheets.Add()
#                     ws_p4.Name = "P4_Count_MarketSection"
                    
#                     pt4 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p4.Range("A3"),
#                         TableName="PT_Count_Market"
#                     )
                    
#                     pt4.PivotFields("Market_Section").Orientation = 1
#                     df4 = pt4.PivotFields("Total_USD")
#                     df4.Orientation = 4
#                     df4.Function = -4157
#                     df4.NumberFormat = "#,##0.00"
#                     df4.Name = "Suma de Total_USD"
                    
#                     pt4.TableStyle2 = "PivotStyleMedium9"
#                     pt4.PivotFields("Market_Section").AutoSort(2, "Suma de Total_USD")
                    
#                     ws_p4.Range("A1").Value = "4) Total Transacciones por Market Section"
#                     ws_p4.Range("A1").Font.Size = 14
#                     ws_p4.Range("A1").Font.Bold = True
                    
#                     # TABLA 5
#                     ws_p5 = wb.Sheets.Add()
#                     ws_p5.Name = "P5_USD_Geografia_Paises"
                    
#                     pt5 = pivot_cache.CreatePivotTable(
#                         TableDestination=ws_p5.Range("A3"),
#                         TableName="PT_Geografia_Paises"
#                     )
                    
#                     pt5.PivotFields("Geography").Orientation = 1
#                     pt5.PivotFields("Country").Orientation = 1
                    
#                     df5 = pt5.PivotFields("Total_USD")
#                     df5.Orientation = 4
#                     df5.Function = -4157
#                     df5.NumberFormat = "#,##0.00"
#                     df5.Name = "Suma de Total_USD"
                    
#                     pt5.TableStyle2 = "PivotStyleMedium9"
                    
#                     ws_p5.Range("A1").Value = "5) Total USD por Región (desglosado por países)"
#                     ws_p5.Range("A1").Font.Size = 14
#                     ws_p5.Range("A1").Font.Bold = True
                    
#                     wb.Save()
#                     wb.Close()
#                     excel.Quit()
                    
#                     print(f"   ✓ 5 Tablas dinámicas creadas exitosamente")
#                     print(f"   ✓ P1: USD por Geografía")
#                     print(f"   ✓ P2: Conteo por Geografía")
#                     print(f"   ✓ P3: Cantidad de Registros por Market Section")
#                     print(f"   ✓ P4: Transacciones por Market Section")
#                     print(f"   ✓ P5: USD por Región y Países\n")
                    
#                     msg = "Reporte estratégico generado con 5 tablas dinámicas"
                    
#                 except ImportError:
#                     print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
#                     msg = "Reporte estratégico generado (sin tablas dinámicas - instala pywin32)"
#                 except Exception as e:
#                     print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
#                     msg = "Reporte estratégico generado (error en tablas dinámicas)"
            
#             print("💾 Guardando archivo Excel...")
#             status_label.config(text="💾 Guardando archivo Excel...")
#             progress_window.update()
            
#             progress_window.destroy()
            
#             print("\n" + "="*60)
#             print(f"✅ {msg.upper()}")
#             print(f"📄 Archivo: {output_filename}")
#             print(f"📊 Archivos procesados: {stats['crudos']}")
#             print(f"📈 Total registros: {len(final_df):,}")
#             print("="*60 + "\n")
            
#             messagebox.showinfo("¡Éxito!", 
#                 f"✅ {msg}\n\n"
#                 f"📄 Archivo: {output_filename}\n"
#                 f"📊 Archivos procesados: {stats['crudos']}\n"
#                 f"📈 Total de registros: {len(final_df):,}")
        
#         except Exception as e:
#             progress_window.destroy()
#             print(f"\n❌ ERROR: {str(e)}\n")
#             messagebox.showerror("Error", f"Ocurrió un error:\n\n{str(e)}")
#         finally:
#             parent.deiconify()
    
#     progress_window.after(100, do_work)

# def load_forex():
#     forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
#     if not os.path.exists(forex_path):
#         raise FileNotFoundError(f"No se encontró: {forex_path}")
#     forex_df = pd.read_excel(forex_path, skiprows=6)
#     forex_df.columns = forex_df.columns.str.strip()
#     forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)
#     return forex_df

# def get_files_for_months(months, year):
#     all_files = []
#     for mes in months:
#         ruta = os.path.join(f'Transactions/transacciones/{year}', mes, "**/*.*")
#         all_files.extend(glob.glob(ruta, recursive=True))
#     return all_files

# def process_files(all_files):
#     li = []
#     procesados = 0
#     crudos = 0
    
#     for filename in all_files:
#         if "Copia de 2023 Budget FX Rates" in filename or "~$" in filename:
#             continue
#         try:
#             if filename.endswith('.csv'):
#                 df = pd.read_csv(filename, index_col=None, header=0, sep=None, engine='python')
#             elif filename.endswith('.xlsx'):
#                 df = pd.read_excel(filename, index_col=None, header=0)
#             else:
#                 continue
            
#             df.columns = df.columns.str.strip()
            
#             if 'BUDGET RATE' in df.columns or 'Total_USD' in df.columns:
#                 procesados += 1
#                 continue
            
#             if 'Transaction' in df.columns:
#                 df['Transaction'] = df['Transaction'].apply(clean_currency)
#                 crudos += 1
#                 li.append(df)
#         except:
#             pass
    
#     return li, {'procesados': procesados, 'crudos': crudos}

# if __name__ == "__main__":
#     root = tk.Tk()
#     app = MainMenuGUI(root)
#     root.mainloop()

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
    
    val_str = str(value).strip().replace(' ', '')
    
    if val_str == '' or val_str.lower() in ['nan', 'none', 'null']:
        return 0.0
    
    try:
        return float(val_str)
    except:
        pass
    
    if '.' in val_str and ',' in val_str:
        last_dot = val_str.rfind('.')
        last_comma = val_str.rfind(',')
        if last_comma > last_dot:
            val_str = val_str.replace('.', '').replace(',', '.')
        else:
            val_str = val_str.replace(',', '')
    elif ',' in val_str:
        val_str = val_str.replace(',', '.')
    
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
        'AMERICAS': ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'USA', 'CANADA', 'VENEZUELA', 'GUYANA', 'PANAMA', 'COSTA RICA', 'BERMUDA', 'DOMINICAN REPUBLIC', 'EL SALVADOR', 'GUATEMALA', 'HONDURAS', 'NICARAGUA', 'PARAGUAY', 'DOMINICA', 'TRINIDAD AND TOBAGO', 'JAMAICA', 'NETHERLANDS ANTILLES', 'BELIZE', 'ARUBA', 'HAITI', 'CAYMAN ISLANDS', 'BAHAMAS', 'BOLIVIA', 'BARBADOS', 'SURINAME'],
        'EUROPE': ['POLAND', 'RUSSIA', 'RUSSIAN FEDERATION', 'FRANCE', 'GERMANY', 'SPAIN', 'ITALY', 'UK', 'UNITED KINGDOM', 'CROATIA', 'NORWAY', 'ICELAND', 'SWITZERLAND', 'TURKEY', 'UKRAINE', 'ALBANIA', 'CZECH REPUBLIC', 'BELARUS', 'ROMANIA', 'HUNGARY', 'DENMARK', 'BULGARIA', 'SWEDEN', 'CYPRUS', 'LATVIA', 'SERBIA'],
        'ASIA': ['CHINA', 'TAIWAN, PROVINCE OF CHINA', 'TAIWAN', 'JAPAN', 'INDIA', 'AZERBAIJAN', 'HONG KONG', 'INDONESIA', 'KAZAKHSTAN', 'PAKISTAN', 'BANGLADESH', 'MACAU', 'NEPAL', 'SRI LANKA', 'KOREA, REPUBLIC OF', 'BRUNEI DARUSSALAM', 'MALDIVES', 'PHILIPPINES', 'VIET NAM', 'MALAYSIA', 'SINGAPORE', 'CAMBODIA', 'BHUTAN', 'MYANMAR', 'THAILAND', 'LAO PEOPLE S DEMOCRATIC REP'],
        'AFRICA': ['GHANA', 'TANZANIA, UNITED REPUBLIC OF', 'TANZANIA', 'MADAGASCAR', 'UGANDA', 'SOUTH AFRICA', 'DJIBOUTI', 'RWANDA', 'TUNISIA', 'GAMBIA', 'MOROCCO', 'MOZAMBIQUE', 'NIGERIA', 'SUDAN', 'GUINEA', 'SAO TOME AND PRINCIPE', 'EGYPT', 'LIBERIA', 'NAMIBIA', 'ALGERIA', 'MAURITIUS', 'ETHIOPIA', 'ZIMBABWE', 'CENTRAL AFRICAN REPUBLIC', 'SIERRA LEONE', 'BURUNDI', 'MALAWI', 'CAPE VERDE', 'SOMALIA', 'KENYA', 'ANGOLA', 'BOTSWANA', 'SWAZILAND', 'MAURITANIA', 'ZAMBIA', 'SEYCHELLES', 'TOGO'],
        'OCEANIA': ['SAMOA', 'FIJI', 'AUSTRALIA', 'NEW ZEALAND', 'VANUATU', 'FRENCH POLYNESIA', 'TONGA', 'PAPUA NEW GUINEA', 'SOLOMON ISLANDS'],
        'MIDDLE EAST': ['KUWAIT', 'SAUDI ARABIA', 'OMAN', 'UAE', 'UNITED ARAB EMIRATES', 'QATAR', 'IRAQ', 'JORDAN', 'YEMEN', 'SYRIAN ARAB REPUBLIC', 'LEBANON', 'IRAN (ISLAMIC REPUBLIC OF)', 'BAHRAIN', 'ISRAEL', 'LYBYAN ARAB JAMAHIRIYA']
    }
    for region, countries in mapping.items():
        if country_upper in countries:
            return region
    return 'OTHER'

def save_with_format(df, filename, sheet_name, header_color='4472C4'):
    """Guarda DataFrame con formato profesional"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils.dataframe import dataframe_to_rows
    
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    
    header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell_alignment = Alignment(horizontal='left', vertical='center')
    number_alignment = Alignment(horizontal='right', vertical='center')
    border_style = Border(
        left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000')
    )
    alt_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    
    num_cols = [i for i, col in enumerate(df.columns, 1) if 'RATE' in col.upper() or 'TRANSACTION' in col.upper() or 'USD' in col.upper() or 'NUMBER' in col.upper()]
    
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.border = border_style
            
            if r_idx == 1:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
            else:
                if c_idx in num_cols:
                    cell.alignment = number_alignment
                    if 'RATE' not in df.columns[c_idx-1].upper():
                        cell.number_format = '#,##0.00'
                else:
                    cell.alignment = cell_alignment
                if r_idx % 2 == 0:
                    cell.fill = alt_fill
    
    for col_idx in range(1, len(df.columns) + 1):
        max_length = max(len(str(cell.value)) for cell in ws[chr(64 + col_idx)] if cell.value)
        ws.column_dimensions[chr(64 + col_idx)].width = min(max_length + 2, 50)
    
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    wb.save(filename)


def create_option1_pivots(output_filename, grouped_df_raw):
    """Crea 3 tablas dinámicas para la Opción 1"""
    import win32com.client as win32

    abs_path = os.path.abspath(output_filename)
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Open(abs_path)
    ws_data = wb.Sheets("Transactions by Client")

    last_row = ws_data.UsedRange.Rows.Count
    last_col = ws_data.UsedRange.Columns.Count
    data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)

    # TABLA 1
    ws_p1 = wb.Sheets.Add()
    ws_p1.Name = "P1_USD_Cliente_Pais"
    pt1 = pivot_cache.CreatePivotTable(TableDestination=ws_p1.Range("A3"), TableName="PT_USD_ClientePais")
    pt1.PivotFields("Client").Orientation = 1
    pt1.PivotFields("Country").Orientation = 1
    d1 = pt1.PivotFields("Total_USD")
    d1.Orientation = 4
    d1.Function = -4157
    d1.NumberFormat = "#,##0.00"
    d1.Name = "Suma de Total_USD"
    pt1.TableStyle2 = "PivotStyleMedium9"
    pt1.PivotFields("Client").AutoSort(2, "Suma de Total_USD")
    ws_p1.Range("A1").Value = "1) Suma de Transferencias USD por Cliente (desglosado por País)"
    ws_p1.Range("A1").Font.Size = 14
    ws_p1.Range("A1").Font.Bold = True

    # TABLA 2
    ws_p2 = wb.Sheets.Add()
    ws_p2.Name = "P2_Conteo_Cliente"
    pt2 = pivot_cache.CreatePivotTable(TableDestination=ws_p2.Range("A3"), TableName="PT_Conteo_Cliente")
    pt2.PivotFields("Client").Orientation = 1
    d2 = pt2.PivotFields("Country")
    d2.Orientation = 4
    d2.Function = -4112
    d2.NumberFormat = "#,##0"
    d2.Name = "Número de Transacciones"
    pt2.TableStyle2 = "PivotStyleMedium9"
    pt2.PivotFields("Client").AutoSort(2, "Número de Transacciones")
    ws_p2.Range("A1").Value = "2) Número Total de Transacciones por Cliente"
    ws_p2.Range("A1").Font.Size = 14
    ws_p2.Range("A1").Font.Bold = True

    wb.Save()
    wb.Close()
    excel.Quit()

    # TABLA 3 con openpyxl
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    pct_df = grouped_df_raw.groupby("Client")["Total_USD"].sum().reset_index().sort_values("Total_USD", ascending=False).reset_index(drop=True)
    total_global = pct_df["Total_USD"].sum()
    pct_df["% del Total"] = pct_df["Total_USD"] / total_global

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")
    border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    alt_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    total_font = Font(name="Calibri", size=11, bold=True)
    total_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")

    wb_openpyxl = load_workbook(output_filename)
    ws = wb_openpyxl.create_sheet("P3_Pct_Cliente")
    ws.merge_cells("A1:B1")
    ws["A1"].value = "3) Participación (%) del Total USD por Cliente"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="2C3E50")
    ws["A1"].alignment = Alignment(horizontal="center")

    headers = ["Cliente", "% del Total"]
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border

    for i, row in pct_df.iterrows():
        row_idx = i + 4
        c1 = ws.cell(row=row_idx, column=1, value=row["Client"])
        c1.font = Font(name="Calibri", size=11)
        c1.alignment = left_align
        c1.border = border
        c2 = ws.cell(row=row_idx, column=2, value=row["% del Total"])
        c2.number_format = "0.00%"
        c2.font = Font(name="Calibri", size=11)
        c2.alignment = right_align
        c2.border = border
        if row_idx % 2 == 0:
            c1.fill = alt_fill
            c2.fill = alt_fill

    total_row = len(pct_df) + 4
    ct1 = ws.cell(row=total_row, column=1, value="TOTAL")
    ct1.font = total_font
    ct1.fill = total_fill
    ct1.alignment = left_align
    ct1.border = border
    ct2 = ws.cell(row=total_row, column=2, value=1.0)
    ct2.number_format = "0.00%"
    ct2.font = total_font
    ct2.fill = total_fill
    ct2.alignment = right_align
    ct2.border = border

    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 18
    ws.freeze_panes = "A4"
    wb_openpyxl.save(output_filename)
    print("   ✓ P3: % del Total por Cliente creada con openpyxl")


class MainMenuGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Reportes FP&A - MARSH")
        self.root.geometry("700x650")
        self.root.configure(bg='#f0f0f0')
        
        style = ttk.Style()
        style.theme_use('clam')
        
        header = tk.Label(root, text="📊 Sistema de Reportes Regional FP&A", 
                         font=('Arial', 18, 'bold'), bg='#2c3e50', fg='white', pady=20)
        header.pack(fill='x')
        
        main_frame = tk.Frame(root, bg='#f0f0f0', padx=30, pady=30)
        main_frame.pack(fill='both', expand=True)
        
        tk.Label(main_frame, text="Selecciona el tipo de reporte:", 
                font=('Arial', 12, 'bold'), bg='#f0f0f0').pack(pady=(0, 20))
        
        self.create_option_button(main_frame, "📈 Opción 1: Transacciones por Cliente y Moneda", 
            "Reporte general con selección de meses específicos", "#4472C4", lambda: self.open_selector(1))
        self.create_option_button(main_frame, "🌎 Opción 2: Países Latinoamericanos",
            "Filtrado de transacciones para LatAm", "#4472C4", lambda: self.open_selector(2))
        self.create_option_button(main_frame, "📊 Opción 3: Conteo de Transacciones",
            "Resumen de conteo por cliente y moneda", "#4472C4", lambda: self.open_selector(3))
        self.create_option_button(main_frame, "⚠️ Opción 4: Reporte de Cumplimiento Q4",
            "Rusia, Cuba, China, Venezuela", "#C00000", lambda: self.open_selector(4))
        self.create_option_button(main_frame, "🎯 Opción 5: Análisis por Mercado y Geografía",
            "Reporte estratégico con Market Section", "#70AD47", lambda: self.open_selector(5))
        
        footer = tk.Label(main_frame, text="Todos los reportes se generan con formato profesional • Selector de meses en todas las opciones",
            font=('Arial', 9, 'italic'), bg='#f0f0f0', fg='#7f8c8d')
        footer.pack(side='bottom', pady=10)
    
    def create_option_button(self, parent, title, subtitle, color, command):
        frame = tk.Frame(parent, bg='white', relief='solid', borderwidth=1)
        frame.pack(fill='x', pady=8)
        
        color_bar = tk.Frame(frame, bg=color, width=8)
        color_bar.pack(side='left', fill='y')
        
        content = tk.Frame(frame, bg='white')
        content.pack(side='left', fill='both', expand=True, padx=15, pady=12)
        
        tk.Label(content, text=title, font=('Arial', 11, 'bold'), bg='white', anchor='w').pack(anchor='w')
        tk.Label(content, text=subtitle, font=('Arial', 9), bg='white', fg='#7f8c8d', anchor='w').pack(anchor='w')
        
        btn_frame = tk.Frame(frame, bg='white')
        btn_frame.pack(side='right', padx=10)
        
        tk.Button(btn_frame, text="Generar →", command=command, bg=color, fg='white', 
                 font=('Arial', 10, 'bold'), padx=20, pady=8, relief='flat', cursor='hand2').pack()
    
    def open_selector(self, option):
        MonthSelectorWindow(self.root, option)

class MonthSelectorWindow:
    def __init__(self, parent, option):
        self.option = option
        self.window = tk.Toplevel(parent)
        
        titles = {
            1: "📈 Transacciones por Cliente y Moneda",
            2: "🌎 Países Latinoamericanos",
            3: "📊 Conteo de Transacciones",
            4: "⚠️ Reporte de Cumplimiento",
            5: "🎯 Análisis por Mercado y Geografía"
        }
        
        self.window.title(f"Selector de Meses - Opción {option}")
        self.window.geometry("600x500")
        self.window.configure(bg='#f0f0f0')
        self.year_var = tk.StringVar(value="2024")
        
        header = tk.Label(self.window, text=titles[option], 
                         font=('Arial', 16, 'bold'), bg='#2c3e50', fg='white', pady=15)
        header.pack(fill='x')
        
        main_frame = tk.Frame(self.window, bg='#f0f0f0', padx=20, pady=20)
        main_frame.pack(fill='both', expand=True)
        
        year_frame = tk.Frame(main_frame, bg='#f0f0f0')
        year_frame.pack(pady=10)
        tk.Label(year_frame, text="Año:", font=('Arial', 11), bg='#f0f0f0').pack(side='left', padx=5)
        ttk.Combobox(year_frame, textvariable=self.year_var, values=['2023', '2024', '2025'], 
                    state='readonly', width=10).pack(side='left')
        
        tk.Label(main_frame, text="Selecciona los meses para el reporte:", 
                font=('Arial', 11), bg='#f0f0f0').pack(pady=(10, 5))
        
        months_frame = tk.Frame(main_frame, bg='white', relief='solid', borderwidth=1)
        months_frame.pack(pady=10, fill='both', expand=True)
        
        self.months = [('01 January', 'Enero'), ('02 February', 'Febrero'), ('03 March', 'Marzo'),
            ('04 April', 'Abril'), ('05 May', 'Mayo'), ('06 June', 'Junio'),
            ('07 July', 'Julio'), ('08 August', 'Agosto'), ('09 September', 'Septiembre'),
            ('10 October', 'Octubre'), ('11 November', 'Noviembre'), ('12 December', 'Diciembre')]
        
        self.checkbuttons = {}
        for i, (folder_name, display_name) in enumerate(self.months):
            var = tk.BooleanVar()
            cb = tk.Checkbutton(months_frame, text=display_name, variable=var,
                              font=('Arial', 10), bg='white', padx=10, pady=5)
            cb.grid(row=i//3, column=i%3, sticky='w', padx=15, pady=5)
            self.checkbuttons[folder_name] = var
        
        quick_frame = tk.Frame(main_frame, bg='#f0f0f0')
        quick_frame.pack(pady=10)
        tk.Button(quick_frame, text="✓ Seleccionar Todos", command=lambda: [v.set(True) for v in self.checkbuttons.values()],
                 bg='#3498db', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
        tk.Button(quick_frame, text="✗ Deseleccionar Todos", command=lambda: [v.set(False) for v in self.checkbuttons.values()],
                 bg='#95a5a6', fg='white', padx=10, pady=5, relief='flat').pack(side='left', padx=5)
        
        button_frame = tk.Frame(main_frame, bg='#f0f0f0')
        button_frame.pack(pady=15)
        tk.Button(button_frame, text="← Volver", command=self.window.destroy,
                 bg='#95a5a6', fg='white', font=('Arial', 10), padx=20, pady=10, relief='flat').pack(side='left', padx=5)
        tk.Button(button_frame, text="🚀 Generar Reporte", command=self.generate_report,
                 bg='#27ae60', fg='white', font=('Arial', 12, 'bold'), padx=30, pady=10, relief='flat').pack(side='left', padx=5)
    
    def generate_report(self):
        selected = [month for month, var in self.checkbuttons.items() if var.get()]
        if not selected:
            messagebox.showwarning("Advertencia", "Por favor selecciona al menos un mes")
            return
        year = self.year_var.get()
        parent = self.window.master
        self.window.destroy()
        parent.withdraw()
        generate_report(parent, self.option, selected, year)

def generate_report(parent, option, selected_months, year):
    print("\n" + "="*60)
    print("⏳ GENERANDO REPORTE - POR FAVOR ESPERE")
    print("="*60)
    
    progress_window = tk.Toplevel(parent)
    progress_window.title("Procesando...")
    progress_window.geometry("450x180")
    progress_window.configure(bg='#f0f0f0')
    progress_window.transient(parent)
    progress_window.grab_set()
    
    progress_window.update_idletasks()
    x = (progress_window.winfo_screenwidth() // 2) - (450 // 2)
    y = (progress_window.winfo_screenheight() // 2) - (180 // 2)
    progress_window.geometry(f'450x180+{x}+{y}')
    
    tk.Label(progress_window, text="⏳ Generando Reporte", 
             font=('Arial', 16, 'bold'), bg='#f0f0f0', fg='#2c3e50').pack(pady=20)
    
    status_label = tk.Label(progress_window, text="Iniciando proceso...", 
                           font=('Arial', 11), bg='#f0f0f0', fg='#7f8c8d')
    status_label.pack(pady=10)
    
    progress_bar = ttk.Progressbar(progress_window, mode='indeterminate', length=350)
    progress_bar.pack(pady=15)
    progress_bar.start(10)
    
    def do_work():
        try:
            print("📂 Cargando tasas de cambio...")
            status_label.config(text="📂 Cargando tasas de cambio...")
            progress_window.update()
            forex_df = load_forex()
            print("   ✓ Tasas cargadas correctamente\n")
            
            print("🔍 Buscando archivos en los meses seleccionados...")
            status_label.config(text="🔍 Buscando archivos en los meses seleccionados...")
            progress_window.update()
            all_files = get_files_for_months(selected_months, year)
            
            if not all_files:
                progress_window.destroy()
                print("   ✗ No se encontraron archivos\n")
                print("="*60 + "\n")
                messagebox.showwarning("Advertencia", "No se encontraron archivos en los meses seleccionados")
                parent.deiconify()
                return
            
            print(f"   ✓ {len(all_files)} archivos encontrados\n")
            
            print(f"📊 Procesando {len(all_files)} archivos...")
            status_label.config(text=f"📊 Procesando {len(all_files)} archivos encontrados...")
            progress_window.update()
            li, stats = process_files(all_files)
            
            if not li:
                progress_window.destroy()
                print(f"   ✗ No se encontraron archivos crudos")
                print(f"   ⚠  Ignorados (ya procesados): {stats['procesados']}\n")
                print("="*60 + "\n")
                messagebox.showwarning("Advertencia", f"No se encontraron archivos crudos.\n\nArchivos ya procesados (ignorados): {stats['procesados']}")
                parent.deiconify()
                return
            
            print(f"   ✓ Archivos procesados: {stats['crudos']}")
            print(f"   ⏭  Archivos ignorados: {stats['procesados']}\n")
            
            print("🔄 Combinando datos y calculando totales...")
            status_label.config(text="🔄 Combinando datos y calculando totales...")
            progress_window.update()
            main_df = pd.concat(li, axis=0, ignore_index=True)
            final_df = main_df.merge(forex_df, left_on='Currency', right_on='CURR CODE')
            final_df['Total_USD'] = final_df['Transaction'] * final_df['BUDGET RATE']
            print(f"   ✓ Total registros: {len(final_df):,}\n")
            
            print("✨ Aplicando formato profesional al Excel...")
            status_label.config(text="✨ Aplicando formato profesional al Excel...")
            progress_window.update()
            
            if option == 1:
                column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
                grouped_df = final_df.groupby(['Client', 'Currency', 'BUDGET RATE', 'Country']).agg({
                    'Transaction': 'sum', 'Total_USD': 'sum'
                }).reset_index()[column_order]
                output_filename = f'Transactions_by_Client_USD_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                save_with_format(grouped_df, output_filename, "Transactions by Client")

                print("📊 Creando tablas dinámicas para Opción 1...")
                try:
                    create_option1_pivots(output_filename, grouped_df)
                    print("   ✓ P1: USD por Cliente / País")
                    print("   ✓ P2: Conteo de transacciones por Cliente")
                    print("   ✓ P3: % del Total por Cliente\n")
                    msg = "Reporte de transacciones generado con 3 tablas dinámicas"
                except ImportError:
                    print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
                    msg = "Reporte de transacciones generado (sin tablas dinámicas - instala pywin32)"
                except Exception as e:
                    print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
                    msg = "Reporte de transacciones generado (error en tablas dinámicas)"
            
            elif option == 2:
                paises_latam = ['ARGENTINA', 'BRAZIL', 'CHILE', 'COLOMBIA', 'MEXICO', 'PERU', 'URUGUAY', 'PARAGUAY', 'COSTA RICA', 'PANAMA', 'BOLIVIA', 'HONDURAS', 'NICARAGUA', 'EL SALVADOR', 'GUATEMALA', 'HAITI', 'DOMINICAN REPUBLIC']
                df_final = final_df[final_df['Country'].str.upper().isin(paises_latam)].copy()
                column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
                output_filename = f'LatAm_Leaders_Filter_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                save_with_format(df_final[column_order], output_filename, 'LatAm Leaders')
                
                print("📊 Creando tablas dinámicas para análisis LatAm...")
                try:
                    import win32com.client
                    
                    abs_path = os.path.abspath(output_filename)
                    excel = win32com.client.Dispatch("Excel.Application")
                    excel.Visible = False
                    excel.DisplayAlerts = False
                    wb = excel.Workbooks.Open(abs_path)
                    ws_data = wb.Sheets("LatAm Leaders")
                    
                    last_row = ws_data.UsedRange.Rows.Count
                    last_col = ws_data.UsedRange.Columns.Count
                    data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)
                    
                    # TABLA 1
                    ws_p1 = wb.Sheets.Add()
                    ws_p1.Name = "P1_USD_Pais_Cliente"
                    pt1 = pivot_cache.CreatePivotTable(TableDestination=ws_p1.Range("A3"), TableName="PT_USD_PaisCliente")
                    pt1.PivotFields("Country").Orientation = 1
                    pt1.PivotFields("Client").Orientation = 1
                    df1 = pt1.PivotFields("Total_USD")
                    df1.Orientation = 4
                    df1.Function = -4157
                    df1.NumberFormat = "#,##0.00"
                    df1.Name = "Suma de Total_USD"
                    pt1.TableStyle2 = "PivotStyleMedium9"
                    pt1.PivotFields("Country").AutoSort(2, "Suma de Total_USD")
                    ws_p1.Range("A1").Value = "1) Suma de Transferencias USD por País (desglosado por Cliente)"
                    ws_p1.Range("A1").Font.Size = 14
                    ws_p1.Range("A1").Font.Bold = True
                    
                    # TABLA 2
                    ws_p2 = wb.Sheets.Add()
                    ws_p2.Name = "P2_Count_Pais_Cliente"
                    pt2 = pivot_cache.CreatePivotTable(TableDestination=ws_p2.Range("A3"), TableName="PT_Count_PaisCliente")
                    pt2.PivotFields("Country").Orientation = 1
                    pt2.PivotFields("Client").Orientation = 1
                    df2 = pt2.PivotFields("Currency")
                    df2.Orientation = 4
                    df2.Function = -4112
                    df2.NumberFormat = "#,##0"
                    df2.Name = "Cuenta de Total_USD"
                    pt2.TableStyle2 = "PivotStyleMedium9"
                    pt2.PivotFields("Country").AutoSort(2, "Cuenta de Total_USD")
                    ws_p2.Range("A1").Value = "2) Número Total de Transacciones por País (desglosado por Cliente)"
                    ws_p2.Range("A1").Font.Size = 14
                    ws_p2.Range("A1").Font.Bold = True
                    
                    # TABLA 3
                    ws_p3 = wb.Sheets.Add()
                    ws_p3.Name = "P3_USD_por_Pais"
                    pt3 = pivot_cache.CreatePivotTable(TableDestination=ws_p3.Range("A3"), TableName="PT_USD_Pais")
                    pt3.PivotFields("Country").Orientation = 1
                    df3 = pt3.PivotFields("Total_USD")
                    df3.Orientation = 4
                    df3.Function = -4157
                    df3.NumberFormat = "#,##0.00"
                    df3.Name = "Suma de Total_USD"
                    pt3.TableStyle2 = "PivotStyleMedium9"
                    pt3.PivotFields("Country").AutoSort(2, "Suma de Total_USD")
                    ws_p3.Range("A1").Value = "3) Suma de Transferencias USD por País"
                    ws_p3.Range("A1").Font.Size = 14
                    ws_p3.Range("A1").Font.Bold = True
                    
                    wb.Save()
                    wb.Close()
                    excel.Quit()
                    
                    print(f"   ✓ 3 Tablas dinámicas creadas exitosamente")
                    print(f"   ✓ P1: USD por País (desglosado por Cliente)")
                    print(f"   ✓ P2: Conteo de transacciones por País y Cliente")
                    print(f"   ✓ P3: Total USD por País\n")
                    
                    msg = "Reporte LatAm generado con 3 tablas dinámicas"
                    
                except ImportError:
                    print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
                    msg = "Reporte LatAm generado (sin tablas dinámicas - instala pywin32)"
                except Exception as e:
                    print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
                    msg = "Reporte LatAm generado (error en tablas dinámicas)"
            
            elif option == 3:
                df_final = final_df.groupby(['Client', 'Currency']).size().reset_index(name='Total_Number_of_Transactions')
                output_filename = f'Transaction_Count_Report_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                save_with_format(df_final, output_filename, 'Transaction Count')
                
                print("📊 Creando tabla dinámica real de Excel...")
                try:
                    import win32com.client
                    
                    abs_path = os.path.abspath(output_filename)
                    excel = win32com.client.Dispatch("Excel.Application")
                    excel.Visible = False
                    excel.DisplayAlerts = False
                    wb = excel.Workbooks.Open(abs_path)
                    ws_data = wb.Sheets("Transaction Count")
                    
                    last_row = ws_data.UsedRange.Rows.Count
                    last_col = ws_data.UsedRange.Columns.Count
                    data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)
                    
                    ws_pivot1 = wb.Sheets.Add()
                    ws_pivot1.Name = "Pivot_Analysis"
                    pivot_table1 = pivot_cache.CreatePivotTable(TableDestination=ws_pivot1.Range("A3"), TableName="PivotTable_ClientSummary")
                    pivot_table1.PivotFields("Client").Orientation = 1
                    data_field1 = pivot_table1.PivotFields("Total_Number_of_Transactions")
                    data_field1.Orientation = 4
                    data_field1.Function = -4157
                    data_field1.NumberFormat = "#,##0"
                    data_field1.Name = "Suma de Total_Number_of_Transactions"
                    pivot_table1.TableStyle2 = "PivotStyleMedium9"
                    pivot_table1.PivotFields("Client").AutoSort(2, "Suma de Total_Number_of_Transactions")
                    ws_pivot1.Range("A1").Value = "Análisis: Total de Transacciones por Cliente"
                    ws_pivot1.Range("A1").Font.Size = 14
                    ws_pivot1.Range("A1").Font.Bold = True
                    
                    ws_pivot2 = wb.Sheets.Add()
                    ws_pivot2.Name = "Pivot_Currency_Summary"
                    pivot_table2 = pivot_cache.CreatePivotTable(TableDestination=ws_pivot2.Range("A3"), TableName="PivotTable_CurrencySummary")
                    pivot_table2.PivotFields("Currency").Orientation = 1
                    data_field2 = pivot_table2.PivotFields("Total_Number_of_Transactions")
                    data_field2.Orientation = 4
                    data_field2.Function = -4157
                    data_field2.NumberFormat = "#,##0"
                    data_field2.Name = "Suma de Total_Number_of_Transactions"
                    pivot_table2.TableStyle2 = "PivotStyleMedium9"
                    pivot_table2.PivotFields("Currency").AutoSort(2, "Suma de Total_Number_of_Transactions")
                    ws_pivot2.Range("A1").Value = "Resumen Total por Moneda"
                    ws_pivot2.Range("A1").Font.Size = 14
                    ws_pivot2.Range("A1").Font.Bold = True
                    
                    wb.Save()
                    wb.Close()
                    excel.Quit()
                    
                    print(f"   ✓ Tablas dinámicas creadas exitosamente")
                    print(f"   ✓ Hoja 1: 'Pivot_Analysis' - Total por Cliente")
                    print(f"   ✓ Hoja 2: 'Pivot_Currency_Summary' - Total por Moneda\n")
                    msg = "Reporte de conteo generado con tablas dinámicas"
                    
                except ImportError:
                    print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
                    msg = "Reporte de conteo generado (sin tablas dinámicas - instala pywin32)"
                except Exception as e:
                    print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
                    msg = "Reporte de conteo generado (error en tablas dinámicas)"
            
            elif option == 4:
                paises_criticos = ['RUSSIA', 'RUSSIAN FEDERATION', 'CUBA', 'CHINA', 'VENEZUELA']
                df_final = final_df[final_df['Country'].str.upper().isin(paises_criticos)].copy()
                column_order = ['Client', 'Currency', 'BUDGET RATE', 'Country', 'Transaction', 'Total_USD']
                output_filename = f'Compliance_Report_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                save_with_format(df_final[column_order], output_filename, 'Compliance Q4', 'C00000')
                
                # CREAR 3 TABLAS DINÁMICAS PARA OPCIÓN 4
                print("📊 Creando tablas dinámicas para análisis de cumplimiento...")
                try:
                    import win32com.client
                    
                    abs_path = os.path.abspath(output_filename)
                    excel = win32com.client.Dispatch("Excel.Application")
                    excel.Visible = False
                    excel.DisplayAlerts = False
                    wb = excel.Workbooks.Open(abs_path)
                    ws_data = wb.Sheets("Compliance Q4")
                    
                    last_row = ws_data.UsedRange.Rows.Count
                    last_col = ws_data.UsedRange.Columns.Count
                    data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)
                    
                    # TABLA 1: Suma USD por País → desglosado por Cliente
                    ws_p1 = wb.Sheets.Add()
                    ws_p1.Name = "P1_USD_Pais_Cliente"
                    pt1 = pivot_cache.CreatePivotTable(TableDestination=ws_p1.Range("A3"), TableName="PT_USD_PaisCliente")
                    pt1.PivotFields("Country").Orientation = 1
                    pt1.PivotFields("Client").Orientation = 1
                    df1 = pt1.PivotFields("Total_USD")
                    df1.Orientation = 4
                    df1.Function = -4157
                    df1.NumberFormat = "#,##0.00"
                    df1.Name = "Suma de Total_USD"
                    pt1.TableStyle2 = "PivotStyleMedium9"
                    pt1.PivotFields("Country").AutoSort(2, "Suma de Total_USD")
                    ws_p1.Range("A1").Value = "1) Suma de Transferencias USD por País (desglosado por Cliente)"
                    ws_p1.Range("A1").Font.Size = 14
                    ws_p1.Range("A1").Font.Bold = True
                    
                    # TABLA 2: Conteo de transacciones por País → desglosado por Cliente
                    ws_p2 = wb.Sheets.Add()
                    ws_p2.Name = "P2_Count_Pais_Cliente"
                    pt2 = pivot_cache.CreatePivotTable(TableDestination=ws_p2.Range("A3"), TableName="PT_Count_PaisCliente")
                    pt2.PivotFields("Country").Orientation = 1
                    pt2.PivotFields("Client").Orientation = 1
                    df2 = pt2.PivotFields("Currency")
                    df2.Orientation = 4
                    df2.Function = -4112
                    df2.NumberFormat = "#,##0"
                    df2.Name = "Cuenta de Total_USD"
                    pt2.TableStyle2 = "PivotStyleMedium9"
                    pt2.PivotFields("Country").AutoSort(2, "Cuenta de Total_USD")
                    ws_p2.Range("A1").Value = "2) Número Total de Transacciones por País (desglosado por Cliente)"
                    ws_p2.Range("A1").Font.Size = 14
                    ws_p2.Range("A1").Font.Bold = True
                    
                    # TABLA 3: Conteo por Country → desglosado por Currency
                    ws_p3 = wb.Sheets.Add()
                    ws_p3.Name = "P3_Count_Currency_Pais"
                    pt3 = pivot_cache.CreatePivotTable(TableDestination=ws_p3.Range("A3"), TableName="PT_Count_CurrencyPais")
                    pt3.PivotFields("Country").Orientation = 1
                    pt3.PivotFields("Currency").Orientation = 1
                    df3 = pt3.PivotFields("Client")
                    df3.Orientation = 4
                    df3.Function = -4112
                    df3.NumberFormat = "#,##0"
                    df3.Name = "Cuenta de Total_USD"
                    pt3.TableStyle2 = "PivotStyleMedium9"
                    pt3.PivotFields("Country").AutoSort(2, "Cuenta de Total_USD")
                    ws_p3.Range("A1").Value = "3) Número de Transferencias por Currency en cada País"
                    ws_p3.Range("A1").Font.Size = 14
                    ws_p3.Range("A1").Font.Bold = True
                    
                    wb.Save()
                    wb.Close()
                    excel.Quit()
                    
                    print(f"   ✓ 3 Tablas dinámicas creadas exitosamente")
                    print(f"   ✓ P1: USD por País (desglosado por Cliente)")
                    print(f"   ✓ P2: Conteo de transacciones por País y Cliente")
                    print(f"   ✓ P3: Conteo por Currency en cada País\n")
                    msg = "Reporte de cumplimiento generado con 3 tablas dinámicas"
                    
                except ImportError:
                    print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
                    msg = "Reporte de cumplimiento generado (sin tablas dinámicas - instala pywin32)"
                except Exception as e:
                    print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
                    msg = "Reporte de cumplimiento generado (error en tablas dinámicas)"
            
            elif option == 5:
                final_df['Market_Section'] = final_df['Client'].astype(str).str[0]
                final_df['Geography'] = final_df['Country'].apply(get_geography)
                df_final = final_df.groupby(['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country']).agg({
                    'Transaction': 'sum', 'Total_USD': 'sum'
                }).reset_index()
                column_order = ['Client', 'Market_Section', 'Currency', 'BUDGET RATE', 'Geography', 'Country', 'Transaction', 'Total_USD']
                output_filename = f'Market_Section_and_Geography_Analysis_{year}_{"_".join([m.split()[0] for m in selected_months])}.xlsx'
                save_with_format(df_final[column_order], output_filename, 'Market Analysis', '70AD47')
                
                print("📊 Creando 5 tablas dinámicas para análisis estratégico...")
                try:
                    import win32com.client
                    
                    abs_path = os.path.abspath(output_filename)
                    excel = win32com.client.Dispatch("Excel.Application")
                    excel.Visible = False
                    excel.DisplayAlerts = False
                    wb = excel.Workbooks.Open(abs_path)
                    ws_data = wb.Sheets("Market Analysis")
                    
                    last_row = ws_data.UsedRange.Rows.Count
                    last_col = ws_data.UsedRange.Columns.Count
                    data_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))
                    pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=data_range)
                    
                    ws_p1 = wb.Sheets.Add()
                    ws_p1.Name = "P1_USD_por_Geografia"
                    pt1 = pivot_cache.CreatePivotTable(TableDestination=ws_p1.Range("A3"), TableName="PT_USD_Geografia")
                    pt1.PivotFields("Geography").Orientation = 1
                    df1 = pt1.PivotFields("Total_USD")
                    df1.Orientation = 4
                    df1.Function = -4157
                    df1.NumberFormat = "#,##0.00"
                    df1.Name = "Suma de Total_USD"
                    pt1.TableStyle2 = "PivotStyleMedium9"
                    pt1.PivotFields("Geography").AutoSort(2, "Suma de Total_USD")
                    ws_p1.Range("A1").Value = "1) Suma Total USD por Geografía"
                    ws_p1.Range("A1").Font.Size = 14
                    ws_p1.Range("A1").Font.Bold = True
                    
                    ws_p2 = wb.Sheets.Add()
                    ws_p2.Name = "P2_Count_por_Geografia"
                    pt2 = pivot_cache.CreatePivotTable(TableDestination=ws_p2.Range("A3"), TableName="PT_Count_Geografia")
                    pt2.PivotFields("Geography").Orientation = 1
                    df2 = pt2.PivotFields("Country")
                    df2.Orientation = 4
                    df2.Function = -4112
                    df2.NumberFormat = "#,##0"
                    df2.Name = "Cuenta de Country"
                    pt2.TableStyle2 = "PivotStyleMedium9"
                    pt2.PivotFields("Geography").AutoSort(2, "Cuenta de Country")
                    ws_p2.Range("A1").Value = "2) Número de Transacciones por Geografía"
                    ws_p2.Range("A1").Font.Size = 14
                    ws_p2.Range("A1").Font.Bold = True
                    
                    ws_p3 = wb.Sheets.Add()
                    ws_p3.Name = "P3_USD_MarketSection_Pct"
                    pt3 = pivot_cache.CreatePivotTable(TableDestination=ws_p3.Range("A3"), TableName="PT_Market_Pct")
                    pt3.PivotFields("Market_Section").Orientation = 1
                    df3 = pt3.PivotFields("Client")
                    df3.Orientation = 4
                    df3.Function = -4112
                    df3.NumberFormat = "#,##0"
                    df3.Name = "Cantidad de Registros"
                    pt3.TableStyle2 = "PivotStyleMedium9"
                    pt3.PivotFields("Market_Section").AutoSort(2, "Cantidad de Registros")
                    ws_p3.Range("A1").Value = "3) Cantidad de Registros por Market Section"
                    ws_p3.Range("A1").Font.Size = 14
                    ws_p3.Range("A1").Font.Bold = True
                    
                    ws_p4 = wb.Sheets.Add()
                    ws_p4.Name = "P4_Count_MarketSection"
                    pt4 = pivot_cache.CreatePivotTable(TableDestination=ws_p4.Range("A3"), TableName="PT_Count_Market")
                    pt4.PivotFields("Market_Section").Orientation = 1
                    df4 = pt4.PivotFields("Total_USD")
                    df4.Orientation = 4
                    df4.Function = -4157
                    df4.NumberFormat = "#,##0.00"
                    df4.Name = "Suma de Total_USD"
                    pt4.TableStyle2 = "PivotStyleMedium9"
                    pt4.PivotFields("Market_Section").AutoSort(2, "Suma de Total_USD")
                    ws_p4.Range("A1").Value = "4) Total Transacciones por Market Section"
                    ws_p4.Range("A1").Font.Size = 14
                    ws_p4.Range("A1").Font.Bold = True
                    
                    ws_p5 = wb.Sheets.Add()
                    ws_p5.Name = "P5_USD_Geografia_Paises"
                    pt5 = pivot_cache.CreatePivotTable(TableDestination=ws_p5.Range("A3"), TableName="PT_Geografia_Paises")
                    pt5.PivotFields("Geography").Orientation = 1
                    pt5.PivotFields("Country").Orientation = 1
                    df5 = pt5.PivotFields("Total_USD")
                    df5.Orientation = 4
                    df5.Function = -4157
                    df5.NumberFormat = "#,##0.00"
                    df5.Name = "Suma de Total_USD"
                    pt5.TableStyle2 = "PivotStyleMedium9"
                    ws_p5.Range("A1").Value = "5) Total USD por Región (desglosado por países)"
                    ws_p5.Range("A1").Font.Size = 14
                    ws_p5.Range("A1").Font.Bold = True
                    
                    wb.Save()
                    wb.Close()
                    excel.Quit()
                    
                    print(f"   ✓ 5 Tablas dinámicas creadas exitosamente")
                    print(f"   ✓ P1: USD por Geografía")
                    print(f"   ✓ P2: Conteo por Geografía")
                    print(f"   ✓ P3: Cantidad de Registros por Market Section")
                    print(f"   ✓ P4: Transacciones por Market Section")
                    print(f"   ✓ P5: USD por Región y Países\n")
                    msg = "Reporte estratégico generado con 5 tablas dinámicas"
                    
                except ImportError:
                    print("   ⚠ win32com no disponible - generando sin tablas dinámicas")
                    msg = "Reporte estratégico generado (sin tablas dinámicas - instala pywin32)"
                except Exception as e:
                    print(f"   ⚠ Error al crear tablas dinámicas: {str(e)}")
                    msg = "Reporte estratégico generado (error en tablas dinámicas)"
            
            print("💾 Guardando archivo Excel...")
            status_label.config(text="💾 Guardando archivo Excel...")
            progress_window.update()
            
            progress_window.destroy()
            
            print("\n" + "="*60)
            print(f"✅ {msg.upper()}")
            print(f"📄 Archivo: {output_filename}")
            print(f"📊 Archivos procesados: {stats['crudos']}")
            print(f"📈 Total registros: {len(final_df):,}")
            print("="*60 + "\n")
            
            messagebox.showinfo("¡Éxito!", 
                f"✅ {msg}\n\n"
                f"📄 Archivo: {output_filename}\n"
                f"📊 Archivos procesados: {stats['crudos']}\n"
                f"📈 Total de registros: {len(final_df):,}")
        
        except Exception as e:
            progress_window.destroy()
            print(f"\n❌ ERROR: {str(e)}\n")
            messagebox.showerror("Error", f"Ocurrió un error:\n\n{str(e)}")
        finally:
            parent.deiconify()
    
    progress_window.after(100, do_work)

def load_forex():
    forex_path = 'Transactions/Copia de 2023 Budget FX Rates.xlsx'
    if not os.path.exists(forex_path):
        raise FileNotFoundError(f"No se encontró: {forex_path}")
    forex_df = pd.read_excel(forex_path, skiprows=6)
    forex_df.columns = forex_df.columns.str.strip()
    forex_df['BUDGET RATE'] = forex_df['BUDGET RATE'].apply(clean_currency)
    return forex_df

def get_files_for_months(months, year):
    all_files = []
    for mes in months:
        ruta = os.path.join(f'Transactions/transacciones/{year}', mes, "**/*.*")
        all_files.extend(glob.glob(ruta, recursive=True))
    return all_files

def process_files(all_files):
    li = []
    procesados = 0
    crudos = 0
    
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
            
            if 'BUDGET RATE' in df.columns or 'Total_USD' in df.columns:
                procesados += 1
                continue
            
            if 'Transaction' in df.columns:
                df['Transaction'] = df['Transaction'].apply(clean_currency)
                crudos += 1
                li.append(df)
        except:
            pass
    
    return li, {'procesados': procesados, 'crudos': crudos}

if __name__ == "__main__":
    root = tk.Tk()
    app = MainMenuGUI(root)
    root.mainloop()

