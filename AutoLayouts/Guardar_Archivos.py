'''
Este script lo que hace es descargar los archivos adjuntos de un correo en especifico
y guardarlos en una ruta que se indica la cuál se contruye dinamicamente
'''
import pandas as pd
import Limpieza_df_con_pandas as lp
import exportar_datos_trim as edtrim
import remplazar_valores as rv
import win32com.client as win32
from pathlib import Path
from datetime import date
from openpyxl import load_workbook
import gc
import os
import datetime
import json
from openpyxl.worksheet.table import Table
from openpyxl.utils import range_boundaries
import xlwings as xw
import traceback

def guardar_arch_correo():
    outlook = None
    try:
        outlook = win32.Dispatch('Outlook.Application').GetNamespace('MAPI')

        # Recorremos todas las cuentas configuradas en Outlook
        for folder in outlook.Folders:
            print(folder.Name)
            if folder.Name == 'layouts@feuh.com.mx':
                print(f'Cuenta encontrada: {folder.Name}')
                inbox = folder.Folders['Inbox']
                break

        messages = inbox.Items
        messages.Sort("[ReceivedTime]",True) # Ordena del más reciente al más antiguo
        print(f'Total mensajes en inbox: {messages.Count}')

        fecha_hoy = date.today()
        # Aplicamos formato personalizado: día/mes/año
        fecha_formateada_hoy = fecha_hoy.strftime('%d/%m/%Y')
        #fecha_perso = date(2026,1,7).strftime('%d/%m/%Y') #Solo para pruebas
        # ACTIVAR PRODUCCION
        nombre_correo_coyoacan = f'Coyoacan - {fecha_formateada_hoy}' #nombre_correo_coyoacan = f'Coyoacan - {fecha_perso}' solo para pruebas
        nombre_correo_ajusco = f'Ajusco - {fecha_formateada_hoy}'
        # nombre_correo_coyoacan = f'Coyoacan - {fecha_perso}'  # nombre_correo_coyoacan = f'Coyoacan - {fecha_perso}' solo para pruebas
        # nombre_correo_ajusco = f'Ajusco - {fecha_perso}'
        print(nombre_correo_coyoacan)
        print(nombre_correo_ajusco)
        # print(nombre_correo)
        directorio_destino_coyoacan = Path(Path.home(),r"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\2026\COYOACAN")
        directorio_destino_ajusco = Path(Path.home(),r'OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\2026\AJUSCO')

        archivos_guardados = []

        for message in messages:
            # print(f'Asunto: {message.Subject}')
            if nombre_correo_coyoacan.lower() in message.Subject.lower():
                print(f'Encontrado correo con asunto: {message.Subject}')
                for attachment in message.Attachments:
                    print(f'Descargando archivo adjunto: {attachment.FileName}')
                    if 'Layout'.lower() in attachment.FileName.lower(): # Si el nombre del asunto contiene la palabra Layout no es valido
                        print('Archivo no valido')
                        continue
                    elif 'Nacional'.lower() in attachment.FileName.lower():
                        ruta_destino = Path(directorio_destino_coyoacan,attachment.FileName)
                        if not ruta_destino.exists():
                            attachment.SaveAsFile(ruta_destino)
                            print(f'El archivo se guardo en la ruta destino: {ruta_destino}')
                            archivos_guardados.append(ruta_destino)
                        else:
                            print('El archivo ya existe en la ruta especificada')
                    else:
                        print(f"El archivo es local: {attachment.FileName}")
            elif nombre_correo_ajusco.lower() in message.Subject.lower(): # comparación más flexible
                print(f'Encontrado correo con asunto: {message.Subject}')
                for attachment in message.Attachments:
                    print(f'Descargando archivo adjunto: {attachment.FileName}')
                    if 'LayOut_Nacional' in attachment.FileName:
                        ruta_destino = Path(directorio_destino_ajusco,attachment.FileName)
                        if not ruta_destino.exists():
                            attachment.SaveAsFile(ruta_destino)
                            print(f'el archivo se guardo en la ruta destino: {ruta_destino}')
                            archivos_guardados.append(ruta_destino)
                        else:
                            print('El archivo ya existe en la ruta especificada')
                    else:
                        print(f'el archivo es Local: {attachment.FileName}')

        return archivos_guardados
    finally:
        if outlook is not None:
            del outlook
            gc.collect()


def trabajar_archivos(lista_archivos):
    dfs_coyoacan = []
    dfs_ajusco = []
    no_coincidentes_ajusco = pd.DataFrame()
    no_coincidentes_coyoacan = pd.DataFrame()
    df_no_coincidentes = pd.DataFrame()

    #if archivos > 0:
    for arch in lista_archivos:
        archivo_path = Path(arch)
        nombre_archivo = archivo_path.stem
        # Encontrar encabezado
        encabezado = lp.encontrar_encabezado(archivo_path)
        df = pd.read_excel(arch, header=encabezado)
        df["Archivo"] = nombre_archivo
        if "LayOut_Nacional" in nombre_archivo:
            dfs_ajusco.append(df)
        elif "NACIONAL" in nombre_archivo:
            dfs_coyoacan.append(df)

    if dfs_coyoacan:
        print("Concatenando archivos coyoacan")
        df_combinado_coyoacan = pd.concat(dfs_coyoacan, ignore_index=True)
        df_combinado_coyoacan = trabajar_dfs(df_combinado_coyoacan)
        print("antes del cruce: ", df_combinado_coyoacan.shape)
        print("Guardando registros en la ruta coyoacan")
        ruta_coyoacan = Path(Path.home(),"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\\2026\Coyoacan_layouts_concat\Consolidado_Coyoacan.xlsx")
        df_consolidado_coyoacan = pd.read_excel(ruta_coyoacan,sheet_name="consolidado_Coyoacan",header=0)
        df_combinado = pd.concat([df_consolidado_coyoacan,df_combinado_coyoacan],ignore_index=True)
        lp.exportar_datos_coyoacan(df_combinado)
        print("Se guardaron los registros")
        df_destino = pd.read_excel(
            Path(Path.home(), "OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\Directorio_Nacional_2025.xlsx"),
            sheet_name='Directorio',
            header=1,
            usecols=[0])
        datos_filtrados = df_combinado_coyoacan['NOMBRES'].isin(df_destino['NOMBRES'])
        print("Coincidencias encontradas:", datos_filtrados.sum())
        no_coincidentes_coyoacan = df_combinado_coyoacan[~datos_filtrados].copy()
        print("después del cruce: ", no_coincidentes_coyoacan.shape)
    else:
        print("no hay archivos coyoacan")

    if dfs_ajusco:
        print("Concatenando archivos ajusco")
        df_combinado_ajusco = pd.concat(dfs_ajusco,ignore_index=True)
        df_combinado_ajusco = trabajar_dfs(df_combinado_ajusco)
        print("antes del cruce: ", df_combinado_ajusco.shape)
        print("Guardando registros en la ruta ajusco")
        ruta_ajusco = Path(Path.home(), "OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\\2026\Ajusco_layouts_concat\Consolidado_Layouts_Ajusco.xlsx")
        df_consolidado_ajusco = pd.read_excel(ruta_ajusco,sheet_name='consolidado_Ajusco',header=0)
        df_combinado = pd.concat([df_consolidado_ajusco,df_combinado_ajusco], ignore_index=True)
        lp.exportar_datos_ajusco(df_combinado)
        print("Se guardaron los registros")
        df_destino = pd.read_excel(
            Path(Path.home(),"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\Directorio_Nacional_2025.xlsx"),
            sheet_name='Directorio',
            header=1,
            usecols=[0])
        datos_filtrados = df_combinado_ajusco['NOMBRES'].isin(df_destino['NOMBRES'])
        print("Coincidencias encontradas:", datos_filtrados.sum())
        no_coincidentes_ajusco = df_combinado_ajusco[~datos_filtrados].copy()
        print("después del cruce: ", no_coincidentes_ajusco.shape)

    else:
        print("no hay archivos ajusco")



    if not no_coincidentes_ajusco.empty or not no_coincidentes_coyoacan.empty:
        df_no_coincidentes = pd.concat([no_coincidentes_coyoacan,no_coincidentes_ajusco],ignore_index=True)
        return df_no_coincidentes
    else:
        print("los datos ya estan en el directorio revisar si es correcto")
        return df_no_coincidentes



def quitar_cp(partes, cp):
    cp = str(cp).strip()
    return [p for p in partes if cp not in p]



def extraer_datos(partes):
    estado = partes[-1] if len(partes) >= 1 else ''
    ciudad = partes[-2] if len(partes) >= 2 else ''
    colonia = partes[-3] if len(partes) >= 3 else ''
    calle = ', '.join(partes[:-3]) if len(partes) > 3 else ', '.join(partes)
    return pd.Series([calle, colonia, ciudad, estado])



def trabajar_dfs(df_combinado):
    df_combinado = lp.eliminar_coincidencias(df_combinado)
    df_combinado = lp.eliminar_NaN(df_combinado)
    print("Columnas actuales:", df_combinado.columns)
    print("Cantidad de columnas:", len(df_combinado.columns))
    df_combinado.columns.values[5] = 'DIRECCION'
    df_combinado.columns.values[6] = 'NOMBRE'
    df_combinado.columns.values[7] = 'NO. VOLANTE'
    df_combinado['C.P.'] = df_combinado.iloc[:,5].astype(str).str.extract(r'(\b\d{5}\b)')
    df_combinado['NOMBRE'] = df_combinado['NOMBRE'].str.strip().str.upper()
    df_combinado['DIRECCION'] = df_combinado['DIRECCION'].str.strip().str.upper()
    df_combinado = rv.quitar_tildes_all(df_combinado)
    print("Se quitaron las tildes")
    df_combinado = rv.reemplazar_valores_direccion(df_combinado)
    print("Se reemplazan valores de la direccion")
    df_combinado = rv.reemplazar_valores_nombre(df_combinado)
    print("Se reemplazan valores de los nombres")
    df_combinado = lp.eliminar_varios(df_combinado)
    print("Se eliminan las filas que contienen varios")
    df_combinado["NOMBRE"] = df_combinado["NOMBRE"].fillna("SIN-NOMBRE-SIN-CARGO-SIN-LUGAR")
    df_combinado["DIRECCION"] = df_combinado["DIRECCION"].fillna("SIN CALLE, SIN COLONIA, SIN CIUDAD, SIN ESTADO")
    df_combinado["C.P."] = df_combinado["C.P."].fillna("00000").astype(str)
    print("se rellenan los fillna o valores NaN por datos para no esperar una excepcion")
    df_split = df_combinado["NOMBRE"].str.split("-", expand=True)
    # Asegurarse de tener al menos 3 columnas
    while df_split.shape[1] < 3:
        df_split[df_split.shape[1]] = None

    # Si hay más de 3 columnas, combinar el excedente en la última
    if df_split.shape[1] > 3:
        df_split[2] = df_split.iloc[:, 2:].apply(lambda row: ' - '.join(row.dropna()), axis=1)
        df_split = df_split.iloc[:, :3]

    # Limpiar espacios en blanco
    df_split = df_split.apply(lambda col: col.str.strip())

    # Asignar columnas nuevas
    df_combinado[["NOMBRES", "CARGO", "DONDE"]] = df_split
    print("Se generan tres columnas nuevas nombres, cargo, Donde")
    # Procesar columna DIRECCION
    df_combinado['fragmentos'] = df_combinado['DIRECCION'].str.split(',').apply(lambda x: [i.strip() for i in x])

    # Quitar el código postal de los fragmentos
    df_combinado['fragmentos_sin_cp'] = df_combinado.apply(lambda row: quitar_cp(row['fragmentos'],
                                                                                 row['C.P.']),
                                                           axis=1)
    # Extraer CALLE, COLONIA, CIUDAD, ESTADO
    df_combinado[['CALLE', 'COLONIA', 'CIUDAD', 'ESTADO']] = df_combinado['fragmentos_sin_cp'].apply(extraer_datos)
    print("Se generan cuatro columnas nuevas calle, colonia, ciudad, estado")
    # Eliminar columnas creadas anteriormente para poder obtener la calle colonia ciudad y estado
    df_combinado.drop(columns=['fragmentos', 'fragmentos_sin_cp'], inplace=True)
    print("Se eliminan columnas de apoyo")
    print("Columnas finales para directorio 2025:", df_combinado.columns)
    print('total limpieza:', df_combinado.shape)
    return df_combinado


# def importar_archivos_directorio(archivos):
#     print(f'total archivos:  {len(archivos)}')
#     df_exportar = trabajar_archivos(archivos)
#     if not df_exportar.empty:
#         df_exportar.drop(
#             columns=['UA REMITENTE', 'TIPO CORRESPONDENCIA', 'CANTIDAD', 'PESO KG', 'SE REQUIERE ACUSE DE RECIBO',
#                      'DIRECCION', 'NOMBRE', 'OBSERVACIONES', 'Archivo'],
#             inplace=True,
#             errors="ignore")
#         df_exportar["NUEVO"] = "SI"
#         filas, colum = df_exportar.shape
#         print(f"Total de registros a exportar: {filas}")
#         archivo_df_destino = Path(Path.home(),'OneDrive/2022/Directorio_Nacional_2025.xlsx')
#         wb = load_workbook(archivo_df_destino, data_only=False,keep_vba=True)
#         ws = wb['Directorio']
#         tabla: Table = ws.tables['Directorio']
#         orig_ref = tabla.ref  # "A1:D100"
#         min_col, min_row, max_col, max_row = range_boundaries(orig_ref)
#
#         #Modifica la referencia de la tabla
#         nueva = len(df_exportar)
#         nuevo_max_row = max_row + nueva
#
#         col_letra = ws.cell(row=1, column=max_col).column_letter
#         tabla.ref = f"{ws.cell(row=min_row, column=min_col).coordinate}:{col_letra}{nuevo_max_row}"
#
#         encabezados = [cell.value for cell in ws[2]] #lee la fila 2
#
#         # Insertamos fila por fila
#         for indice_fila, fila in enumerate(df_exportar.to_dict(orient="records"), start=max_row + 1):
#             # print(f'{indice},{fila}')
#             for nombre_columna, valor in fila.items():
#                 try:
#                     # Buscar el índice de columna según el nombre
#                     indice_col = encabezados.index(nombre_columna) + 1  # Excel empieza en 1
#                     ws.cell(row=indice_fila, column=indice_col, value=valor)
#                     #celda.border = borde
#                 except ValueError:
#                     # Si el nombre de la columna no existe en Excel, lo ignoramos
#                     print(f'Columna "{nombre_columna}" no existe en Excel. Se omitió.')
#
#         wb.save(archivo_df_destino)
#         print("Se importaron los datos al directorio")
#         return True
#     else:
#         print("Todos los datos coinciden no se agregan al archivo Directorio")


def importar_archivos_directorio_xlwings(archivos):
    """
    Inserta datos desde un DataFrame en una tabla estructurada de Excel usando xlwings.

    modos disponibles:
        "iterar"     → Inserta columna por columna por nombre.
    """

    print(f'Total archivos:  {len(archivos)}')
    df_exportar = trabajar_archivos(archivos)
    exito = False
    if df_exportar.empty:
        print("el df esta vacio")
        exito = False
    else:
        try:
            exito = False
            wb = None
            app = None
            print("df_exportar a el directorio: \n",df_exportar)
            df_exportar.drop(
                columns=['UA REMITENTE', 'TIPO CORRESPONDENCIA', 'CANTIDAD', 'PESO KG', 'SE REQUIERE ACUSE DE RECIBO',
                         'DIRECCION', 'NOMBRE', 'OBSERVACIONES', 'Archivo'],
                inplace=True,
                errors="ignore")
            df_exportar["NUEVO"] = "SI"

            # --- Abrir Excel en segundo plano ---
            app = xw.App(visible=False)

            # Cerrar Book1 vacío si lo hay
            if len(app.books) > 0 and app.books[0].name.lower() == "libro1":
                app.books[0].close()

            # Ruta del archivo
            archivo_df_destino = Path(Path.home(), r"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\Directorio_Nacional_2025.xlsx")
            wb = app.books.open(str(archivo_df_destino))
            hoja = wb.sheets["Directorio"]

            # Pausar pantalla y cálculo para optimizar
            app.screen_updating = False
            app.calculation = 'manual'

            # Obtener la tabla estructurada
            tabla = hoja.tables["Directorio"]

            # Leer encabezados directamente desde la fila 2
            header_row = 2
            header_range = hoja.range(f"A{header_row}").expand(
                'right')  # Expandir a la derecha hasta la última celda con datos
            header_values = header_range.value
            tabla_headers = [h for h in header_values if h]  # Filtrar valores no nulos
            print("encabezados tabla directorio")
            # --- Validación previa ---
            cols_faltantes = [col for col in tabla_headers if col not in df_exportar.columns]
            cols_sobrantes = [col for col in df_exportar.columns if col not in tabla_headers]

            print(f"Encabezados tabla destino: {tabla_headers}")
            print(f"Columnas faltantes en DF (se crearán vacías): {cols_faltantes}")
            print(f"Columnas extra en DF (se eliminarán): {cols_sobrantes}")

            # Obtener el rango de la tabla (cuerpo de datos)
            data_body_range = tabla.data_body_range
            if data_body_range is not None:
                last_row = data_body_range.row + data_body_range.rows.count - 1
            else:
                last_row = header_row  # Si la tabla está vacía, empezar justo debajo de los encabezados

            # --- Paso 2: Celda inicial ---
            start_cell = hoja.range(f"A{last_row+1}")

            # Insertar datos del DataFrame en las columnas correspondientes
            for idx, header in enumerate(tabla_headers, start=1):
                if header in df_exportar.columns:
                    # Escribir los valores de la columna correspondiente
                    hoja.range((start_cell.row, idx)).options(transpose=True).value = df_exportar[header].tolist()
            exito = True
        except Exception as e:
                print("⚠️ Ocurrió un error:")
                traceback.print_exc()
                exito = False

        finally:
            # Restaurar cálculo y pantalla
            if app is not None:
                try:
                    app.calculation = 'automatic'
                    app.screen_updating = True
                except:
                    pass

            # Guardar y cerrar
            if wb is not None:
                wb.save()
                wb.close()

            if app is not None:
                app.quit()
                print("✅ Limpieza realizada, proceso finalizado.")

    return exito


carpeta_estado = "C:\\ArchivosTemporales"
os.makedirs(carpeta_estado, exist_ok=True)

# 🗓️ Fecha actual en formato dd-mm-aaaa

hoy = datetime.datetime.now().strftime("%d-%m-%Y")
#fecha_perso = date(2026, 1, 7).strftime('%d-%m-%Y')
fecha_hoy = date.today().strftime('%d-%m-%Y')
archivo_estado = os.path.join(carpeta_estado, f"estado_{hoy}.json")

# 📦 Datos iniciales
estado_inicial = {
    "fecha": hoy,
    "descarga_completa": False,
    "archivos_descargados": [],              # todos los archivos descargados acumulados (Path string)
    "archivos_procesados_trimestre": [],     # solo de hoy, ya pasados al 1er trimestre
    "archivos_cruzados_directorio": [],      # ya cruzados con el directorio, cualquier fecha
}

# 🧾 Crear archivo solo si no existe
def crear_archivo_hoy_json():
    if not os.path.exists(archivo_estado):
        with open(archivo_estado, "w") as f:
            json.dump(estado_inicial, f, indent=4)
        print(f"🆕 Archivo creado: {archivo_estado}")
        return archivo_estado
    else:
        print(f"📂 Archivo ya existe: {archivo_estado}")

# 🔄 Cargar estado
def cargar_estado():
    with open(archivo_estado, "r") as f:
        return json.load(f)

# 💾 Guardar estado
def guardar_estado(estado):
    with open(archivo_estado, "w") as f:
        json.dump(estado, f, indent=4)
    print("💾 Estado guardado.")



def validar_origen_archivos_hoy(archivos_hoy):
    origenes = {
        "ajusco": False,
        "coyoacan": False
    }
    for archivo in archivos_hoy:
        nombre = os.path.basename(archivo).upper()
        if nombre.startswith("LAYOUT_NACIONAL_"):
            origenes["ajusco"] = True
        elif "NACIONAL" in nombre and not nombre.startswith("LAYOUT_NACIONAL_"):
            origenes["coyoacan"] = True
    return origenes



def normaliza_ruta(p):
    """Devuelve una representación string consistente para comparar rutas de forma segura."""
    return Path(p).resolve().as_posix().lower()


def flujo_completo():
    """
        Ejecuta el flujo completo de descarga, validación y procesamiento de archivos.
        Etapas:
        1. Descarga incremental
        2. Validación de archivos esperados (Ajusco y Coyoacán)
        3. Procesamiento en trimestre
        4. Cruce con directorio
        """

    crear_archivo_hoy_json()
    estado = cargar_estado()

    # 🔹 Si todas las etapas están completas, no ejecutar
    if estado["descarga_completa"] and \
       len(estado["archivos_procesados_trimestre"]) > 1 and \
       set(estado["archivos_descargados"]) == set(estado["archivos_cruzados_directorio"]):
        print(" Flujo ya completado para el día de hoy.")
        return

    # 1️⃣ DESCARGA INCREMENTAL
    # Si hay archivos nuevos los guarda en archivos nuevos
    archivos_nuevos = guardar_arch_correo()
    if archivos_nuevos:
        nombres_existentes = {os.path.basename(a) for a in estado["archivos_descargados"]}
        # Por cada archivo en los archivos nuevos
        for a in archivos_nuevos:
            # Si el archivo guardado no se encuentra en los archivos_descargados entonces que se agregue a la lista de archivos_descargados
            if os.path.basename(a) not in nombres_existentes:
                estado["archivos_descargados"].append(str(a))
        guardar_estado(estado)
    else:
        print("📭 No hay archivos nuevos en esta ejecución.")

    # VALIDAR DESCARGA COMPLETA
    archivos_hoy_acumulados = lp.encontrar_archivos_hoy(estado["archivos_descargados"],fecha_hoy)
    origenes_hoy = validar_origen_archivos_hoy(archivos_hoy_acumulados)
    if origenes_hoy["ajusco"] and origenes_hoy["coyoacan"]:
        estado["descarga_completa"] = True
        print(" Llegaron ambos archivos esperados.")
    else:
        print(f" Faltan archivos esperados. Ajusco: {origenes_hoy['ajusco']} | Coyoacán: {origenes_hoy['coyoacan']}")
    guardar_estado(estado)

    if archivos_nuevos:
        # Encuentra los
        archivos_hoy = lp.encontrar_archivos_hoy(archivos_nuevos,fecha_hoy)
        print(f"archivos encontrados: {len(archivos_hoy)}\n{archivos_hoy}\n")

        # Agrega a la lista solo los archivos que no están en la lista de los ya procesados o mandados al 1er Trimestres
        archivos_ajusco = [
            a for a in archivos_hoy
            if os.path.basename(a).upper().startswith("LAYOUT_NACIONAL_")
               and str(a) not in estado["archivos_procesados_trimestre"]  # Si ya se envio al archivo de Trimestre no se añade a la lista
        ]
        archivos_coyoacan = [
            a for a in archivos_hoy
            if "NACIONAL" in os.path.basename(a).upper()
               and not os.path.basename(a).upper().startswith("LAYOUT_NACIONAL_")
               and str(a) not in estado["archivos_procesados_trimestre"]
        ]

        # Procesar Ajusco primero
        if archivos_ajusco:
            print("📤 Procesando archivos de Ajusco en 1er trimestre...")
            if edtrim.importar_archivos_Trim_xlwns(archivos_ajusco):
                estado["archivos_procesados_trimestre"].extend([str(a) for a in archivos_ajusco])
                guardar_estado(estado)

        # Procesar Coyoacán solo si Ajusco ya fue procesado
        ajusco_ya_procesado = any(
            os.path.basename(a).upper().startswith("LAYOUT_NACIONAL_")
            for a in estado["archivos_procesados_trimestre"]
        )
        if archivos_coyoacan and ajusco_ya_procesado:
            print("📤 Procesando archivos de Coyoacán en 1er trimestre...")
            if edtrim.importar_archivos_Trim_xlwns(archivos_coyoacan):
                estado["archivos_procesados_trimestre"].extend([str(a) for a in archivos_coyoacan])
                guardar_estado(estado)
        elif archivos_coyoacan and not ajusco_ya_procesado:
            print("⏳ Esperando archivo de Ajusco antes de procesar Coyoacán.")

    # CRUCE CON DIRECTORIO (siempre con nuevos no cruzados)
        archivos_no_cruzados = [
            a for a in archivos_nuevos if str(a) not in estado["archivos_cruzados_directorio"]
        ]
        if archivos_no_cruzados:
            if importar_archivos_directorio_xlwings(archivos_no_cruzados):
                estado["archivos_cruzados_directorio"].extend([str(a) for a in archivos_no_cruzados])
                guardar_estado(estado)
        else:
            print("📂 No hay archivos nuevos para cruce de directorio.")
    if archivos_hoy_acumulados:
        archivos_no_cruzados = [
            a for a in archivos_hoy_acumulados
            if a not in estado["archivos_cruzados_directorio"]
        ]
        if archivos_no_cruzados:
            if importar_archivos_directorio_xlwings(archivos_no_cruzados):
                estado["archivos_cruzados_directorio"].extend([str(a) for a in archivos_no_cruzados])
                guardar_estado(estado)
        else:
            print("Todo ok los archivos cruzados y descargados coinciden")

    print("🎉 Iteración de flujo finalizada.")


if __name__ == "__main__":
    flujo_completo()
    input("\tpulsa dos veces enter para salir: ")









