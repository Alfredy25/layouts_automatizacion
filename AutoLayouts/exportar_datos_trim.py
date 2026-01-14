import pandas as pd
import Limpieza_df_con_pandas as lp
import remplazar_valores as rv
from pathlib import Path
from openpyxl import load_workbook
from datetime import date
from openpyxl.styles import Border, Side
from openpyxl.styles import PatternFill
import xlwings as xw

def quitar_cp(partes, cp):
    return [parte for parte in partes if cp not in parte]


def extraer_datos(partes):

    partes = partes
    # Validar que partes sea lista
    if not isinstance(partes, list):
        partes = []

    partes = [str(p).strip() for p in partes if p not in (None, '')]

    estado = partes[-1] if len(partes) >= 1 else ''
    ciudad = partes[-2] if len(partes) >= 2 else ''
    colonia = partes[-3] if len(partes) >= 3 else ''
    calle = ', '.join(partes[:-3]) if len(partes) > 3 else ', '.join(partes)
    return pd.Series([calle, colonia, ciudad, estado])


def encontrar_celda(df):
    columna_encontrada = 0
    fila_encontrada = 0
    for i_fila, fila in df.iterrows():
        print(i_fila)
        valores_fila = fila.values
        print(valores_fila)
        for i_colum, valor in enumerate(valores_fila,1):
            valor_str = str(valor) if pd.notna(valor) else ""
            #print(valor_str)
            if "FECHA" in valor_str:
                 # columna_encontrada = i_colum
                 # fila_encontrada = i_fila + 1
                 # print(f"la columna es: {columna_encontrada} y fila {fila_encontrada}")
                 return valor_str


def trabajar_dfs_para_trim(df_combinado):
    df_combinado = lp.eliminar_coincidencias(df_combinado)
    df_combinado = lp.eliminar_NaN(df_combinado) # Elimina NA de la columna de 1
    # En los df la columna 1 es la 0
    df_combinado.columns.values[1] = 'TIPO DE ENVIO' #aqui elegimos la 2da columna
    df_combinado.columns.values[3] = 'PESO'
    df_combinado.columns.values[5] = 'DIRECCION'
    df_combinado.columns.values[6] = 'DESTINATARIO'
    df_combinado.columns.values[7] = 'NO. VOLANTE'
    df_combinado['C.P.'] = df_combinado.iloc[:,5].astype(str).str.extract(r'(\b\d{5}\b)')
    df_combinado['TIPO DE ENVIO'] = df_combinado['TIPO DE ENVIO'].str.strip().str.upper()
    df_combinado['DESTINATARIO'] = df_combinado['DESTINATARIO'].str.strip().str.upper()
    df_combinado['DIRECCION'] = df_combinado['DIRECCION'].str.strip().str.upper()
    df_combinado = rv.quitar_tildes_all_trim(df_combinado)
    df_combinado = rv.reemplazar_valores_direccion(df_combinado)
    df_combinado = rv.reemplazar_valores_nombre_trim(df_combinado)
    df_combinado = rv.reemplazos_tipo_envio_trim(df_combinado)
    df_combinado["DESTINATARIO"] = df_combinado["DESTINATARIO"].fillna("SIN-NOMBRE-SIN-CARGO-SIN-LUGAR")
    df_combinado["DIRECCION"] = df_combinado["DIRECCION"].fillna("SIN CALLE,SIN COLONIA,SIN CIUDAD,SIN ESTADO")
    df_combinado["C.P."] = df_combinado["C.P."].fillna("00000").astype(str)
    # Procesar columna DIRECCION
    df_combinado['fragmentos'] = df_combinado['DIRECCION'].str.split(',').apply(lambda x: [i.strip() for i in x])

    #Quitar el código postal de los fragmentos
    df_combinado['fragmentos_sin_cp'] = df_combinado.apply(lambda row: quitar_cp(row['fragmentos'],
                                                                                 row['C.P.']),
                                                                                axis=1)
    #Extraer CALLE, COLONIA, CIUDAD, ESTADO
    df_combinado[['CALLE', 'COLONIA', 'C.D', 'ESTADO']] = df_combinado['fragmentos_sin_cp'].apply(extraer_datos)

    # Eliminar columnas creadas anteriormente para poder obtener la calle colonia ciudad y estado
    df_combinado.drop(columns=['fragmentos', 'fragmentos_sin_cp'], inplace=True)
    df_combinado = lp.duplicar_filas_varios(df_combinado)

    print("trabajar_dfs_para_trim - Columnas finales :", df_combinado.columns)
    print('total limpieza:', df_combinado.shape)
    return df_combinado


def trabajar_archivos_para_trim(lista_archivos):
    dfs_coyoacan = []
    dfs_ajusco = []
    df_combinado_coyoacan = pd.DataFrame()
    df_combinado_ajusco = pd.DataFrame()
    df_para_trim = pd.DataFrame()

    for arch in lista_archivos:
        archivo_path = Path(arch)
        nombre_archivo = archivo_path.stem # Devuelve nombre de archivo sin extensión
        # Encontrar encabezado
        encabezado = lp.encontrar_encabezado(archivo_path)
        df = pd.read_excel(arch, header=encabezado)
        df["Archivo"] = nombre_archivo
        if "LayOut_Nacional" in nombre_archivo:
            dfs_ajusco.append(df)
        elif "NACIONAL" in nombre_archivo:
            dfs_coyoacan.append(df)

    if dfs_coyoacan:
        df_combinado_coyoacan = pd.concat(dfs_coyoacan, ignore_index=True)
        df_combinado_coyoacan = trabajar_dfs_para_trim(df_combinado_coyoacan)
        df_combinado_coyoacan["SEDE"] = "COYOACAN"

    if dfs_ajusco:
        df_combinado_ajusco = pd.concat(dfs_ajusco,ignore_index=True)
        df_combinado_ajusco = trabajar_dfs_para_trim(df_combinado_ajusco)
        df_combinado_ajusco["SEDE"] = "AJUSCO"

    if not df_combinado_coyoacan.empty or not df_combinado_ajusco.empty:
        df_para_trim = pd.concat([df_combinado_coyoacan,df_combinado_ajusco],ignore_index=True)
        return df_para_trim
    else:
        return df_para_trim

def obtener_nombre_hoja(fecha):
    meses = {
        "January": "ENERO", "February": "FEBRERO", "March": "MARZO",
        "April": "ABRIL", "May": "MAYO", "June": "JUNIO",
        "July": "JULIO", "August": "AGOSTO", "September": "SEPTIEMBRE",
        "October": "OCTUBRE", "November": "NOVIEMBRE", "December": "DICIEMBRE"
    }
    if isinstance(fecha,date):
        mes_en = fecha.strftime("%B")
        anio = fecha.strftime("%Y")
        return f"{meses[mes_en]} {anio}"

#archivos = glob.glob("C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ejercicio_concatenacion/*.xlsx")

def importar_archivos_Trim(archivos):
    print(f'total archivos:  {len(archivos)}')
    if archivos:
                       #AQUI ME QUEDE
        df_trimestre = trabajar_archivos_para_trim(archivos)
        df_trimestre.drop(columns=["DIRECCION","SE REQUIERE ACUSE DE RECIBO","OBSERVACIONES","Archivo","CALLE","COLONIA"],
                          inplace=True,
                          errors="ignore")
        #Eliminar columnas DIRECCION, SE REQUIERE ACUSE DE RECIBO, OBSERVACIONES, Archivo,CALLE, COLONIA

        for indice, colum in enumerate(df_trimestre.columns):
            print(f"columna: {indice},{colum}")
        fecha = date.today()
        nombre_hoja = obtener_nombre_hoja(fecha)
        print(f"nombre hoja en la que se exportan los datos: {nombre_hoja} ")
        valores_validos = [
            "AGUASCALIENTES", "B.C.S.", "BAJA CALIFORNIA", "CAMPECHE", "CDMX",
            "CHIAPAS", "CHIHUAHUA", "COAHUILA", "COLIMA", "DURANGO", "EDO. MEXICO",
            "GUANAJUATO", "GUERRERO", "HIDALGO", "JALISCO", "MICHOACAN", "MORELOS",
            "NAYARIT", "NUEVO LEON", "OAXACA", "PUEBLA", "QUERETARO", "QUINTANA ROO",
            "S.L.P.", "SINALOA", "SONORA", "TABASCO", "TAMAULIPAS", "TLAXCALA",
            "VERACRUZ", "YUCATAN", "ZACATECAS"
        ]

        archivo_df_destino = Path(Path.home(),"OneDrive/2022/1ER TRIMESTRE MENSAJERÍA NACIONAL.xlsm")

        wb = load_workbook(archivo_df_destino,
                            keep_vba=True)
        lista_hojas = wb.sheetnames
        lista_normalizada = [hoja.strip().upper() for hoja in lista_hojas]
        if nombre_hoja in lista_normalizada:
             hoja_actual = wb[nombre_hoja]
             ws = hoja_actual
             filas, colum = df_trimestre.shape
             print(f"Total de registros a exportar al archivo 1Er Trimestre: {filas}")
             encabezados = [cell.value for cell in ws[4]]
             ultima_fila = ws.max_row
             print("ultima fila: ",ultima_fila)
             borde = Border(
                 left=Side(style='thin'),
                 right=Side(style='thin'),
                 top=Side(style='thin'),
                 bottom=Side(style='thin')
             )
             for indx_fila, fila in enumerate(df_trimestre.to_dict(orient="records"),start=ultima_fila+1):
                for nombre_colum, valor in fila.items():
                    try:
                        if nombre_colum != "C.P.":
                            # Buscar el índice de columna según el nombre
                            indice_col = encabezados.index(nombre_colum) + 1
                            celda = ws.cell(row=indx_fila, column=indice_col, value=valor)
                            celda.border = borde
                            if nombre_colum == "ESTADO" and valor not in valores_validos:
                                celda.fill = PatternFill(start_color="FFFF00",end_color="FFFF00", fill_type="solid")  # amarillo
                    except ValueError:
                        # Si el nombre de la columna no existe en Excel, lo ignoramos
                        print(f'Columna "{nombre_colum}" no existe en Excel. Se omitió.')
             wb.save(archivo_df_destino)
             print("se guardo el archivo en el destino")
             return True
        else:
            print("No existe el nombre en la lista")
            wb.close()
            return False
    else:
        print(f"No hay archivos del dia de hoy {date.today().strftime('%d/%m/%Y')}")


def importar_archivos_Trim_xlwns(archivos):
    df_trimestre = trabajar_archivos_para_trim(archivos)

    # Eliminar columnas innecesarias
    df_trimestre.drop(
        columns=["DIRECCION", "SE REQUIERE ACUSE DE RECIBO", "OBSERVACIONES", "Archivo", "CALLE", "COLONIA"],
        inplace=True,
        errors="ignore"
    )

    # Mostrar columnas
    for indice, colum in enumerate(df_trimestre.columns):
        print(f"Columna: {indice}, {colum}")

    # Obtener nombre de hoja según la fecha
    fecha = date.today()
    nombre_hoja = obtener_nombre_hoja(fecha)
    print(f"Nombre hoja en la que se exportan los datos: {nombre_hoja}")

    # Ruta del archivo destino
    archivo_df_destino = Path(Path.home(), r"OneDrive - FGC\Archivos de Stefano Mendoza - Concentrado\CONCENTRADO ANUAL MENSAJERIA ASF 2026.xlsm")
    #archivo_df_destino = Path(Path.home(), "C:/Users/mensa/OneDrive/AHH_SIS_DOCUMENT´S/PAD/Carpeta prueba Macros/1ER TRIMESTRE MENSAJERÍA NACIONAL copy v2.xlsm")
    # Abrir Excel en segundo plano
    app = xw.App(visible=True)
    wb = app.books.open(str(archivo_df_destino))
    app.api.EnableEvents = False

    # Normalizar nombres de hoja
    lista_hojas = [hoja.name.strip().upper() for hoja in wb.sheets]
    print(lista_hojas)
    if nombre_hoja not in lista_hojas:
        print(f"No existe el nombre {nombre_hoja} en la lista de hojas del archivo anual\nvolver a intentar o validar si la hoja existe")
        wb.close()
        app.quit()
        return False

    # Acceder a la hoja
    hoja = wb.sheets[nombre_hoja]
    print(f"Total de registros a exportar al archivo 1Er Trimestre: {len(df_trimestre)}")

    # Leer encabezados desde fila 4
    header_row = 4
    header_range = hoja.range(f"A{header_row}").expand('right')
    encabezados = [h for h in header_range.value if h]
    print(f"Encabezados encontrados: {encabezados}")

    # Buscar última fila con datos en la columna A
    ultima_fila = hoja.range("AD" + str(hoja.cells.last_cell.row)).end("up").row
    print("Última fila de la tabla:", ultima_fila)

    # Insertar datos sin bordes ni colores
    for i, fila in enumerate(df_trimestre.to_dict(orient="records"), start=ultima_fila + 1):
        for nombre_colum, valor in fila.items():
            try:
                if nombre_colum != "C.P.":  # Se omite esta columna
                    idx_col = encabezados.index(nombre_colum) + 1

                    # Validar valor antes de asignar
                    if valor is None or (isinstance(valor, float) and pd.isna(valor)) or (
                            isinstance(valor, str) and valor.strip() == ""):
                        continue

                    hoja.cells(i, idx_col).value = valor
            except ValueError:
                print(f'Columna "{nombre_colum}" no existe en Excel. Se omitió.')

    app.api.EnableEvents = True
    wb.save()
    wb.close()
    app.quit()
    print(f" Se guardaron los datos en el archivo destino {archivo_df_destino}")
    return True



# ruta = Path(Path.home(),"OneDrive - FGC\\Archivos de Stefano Mendoza - AutoFilling\\LayoutsNacional\\2026\\AJUSCO\\LayOut_Nacional_12012026.xlsx")
# archivos = [ruta]
# if importar_archivos_Trim_xlwns(archivos):
#     print("importación exitosa")





# SOLO PARA PRUEBAS NO ACTIVAR
# archivos = ["C:/Users/mensa/OneDrive/LayoutsNacional/2025/AJUSCO/LayOut_Nacional_050825.xlsx"]
# if importar_archivos_Trim_xlwns(archivos):
#     print("se guardaron con exito")




# df = pd.DataFrame([
#     {
#         "DIRECCION": "Av. Universidad 3000",
#         "SE REQUIERE ACUSE DE RECIBO": "Sí",
#         "OBSERVACIONES": "Entrega urgente",
#         "Archivo": "archivo_001.pdf",
#         "CALLE": "Universidad",
#         "COLONIA": "Ciudad Universitaria",
#         "C.P.": "04510",
#         "UA REMITENTE": "DGSA",
#         "DESTINATARIO": "Juan Pérez",
#         "C.D": "CDMX",
#         "ESTADO": "Ciudad de México",
#         "NO. DE VOLANTE": "VCS-25-45500-00078",
#         "TIPO DE ENVIO": "SOBRE",
#         "CANTIDAD": 1,
#         "PESO": "0.5 kg",
#         "SEDE": "COYOACAN"
#     },
#     {
#         "DIRECCION": "Calz. de Tlalpan 1234",
#         "SE REQUIERE ACUSE DE RECIBO": "No",
#         "OBSERVACIONES": "Documentos internos",
#         "Archivo": "archivo_002.pdf",
#         "CALLE": "Tlalpan",
#         "COLONIA": "Portales",
#         "C.P.": "03300",
#         "UA REMITENTE": "DSC.1",
#         "DESTINATARIO": "María López",
#         "C.D": "CDMX",
#         "ESTADO": "Ciudad de México",
#         "NO. DE VOLANTE": "VCS-25-45500-00079",
#         "TIPO DE ENVIO": "SOBRE",
#         "CANTIDAD": 2,
#         "PESO": "1.2 kg",
#         "SEDE": "AJUSCO"
#     },
#     {
#         "DIRECCION": "Insurgentes Sur 987",
#         "SE REQUIERE ACUSE DE RECIBO": "Sí",
#         "OBSERVACIONES": "Confidencial",
#         "Archivo": "archivo_003.pdf",
#         "CALLE": "Insurgentes",
#         "COLONIA": "Del Valle",
#         "C.P.": "03100",
#         "UA REMITENTE": "DGSA",
#         "DESTINATARIO": "Carlos Ramírez",
#         "C.D": "CDMX",
#         "ESTADO": "Ciudad de México",
#         "NO. DE VOLANTE": "VCS-25-45500-00080",
#         "TIPO DE ENVIO": "SOBRE",
#         "CANTIDAD": 1,
#         "PESO": "0.8 kg",
#         "SEDE": "COYOACAN"
#     }
# ])


