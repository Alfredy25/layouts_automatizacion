import pandas as pd
import glob
from pathlib import Path
from Automatizacion_Directorio import Limpieza_df_con_pandas as lp, remplazar_valores as rv

ruta_coyoacan = "C:/Users/mensa/OneDrive/LayoutsNacional/2025/COYOACAN/NACIONAL*.xlsx"
ruta_ajusco = "C:/Users/mensa/OneDrive/LayoutsNacional/2025/AJUSCO/LayOut_*.xlsx"

def consolidar_archvios(ruta):
    #obtener una lista de todos los archivos de ventas
    archivos = glob.glob(ruta)
    # print(archivos)

    #Lista para almacenar los data_frames
    dfs = []
    for archivo in archivos:
        archivo_path = Path(archivo)
        #Extraer el mes del nombre del archivo
        nombre_archivo = archivo_path.stem
        #Encontrar encabezado
        encabezado = lp.encontrar_encabezado(archivo_path)
        #Leer archivo excel
        df = pd.read_excel(archivo,header=encabezado)
        df["Archivo"] = nombre_archivo
        dfs.append(df)

    # print(dfs)
    #Combinar data frames
    df_combinado = pd.concat(dfs,ignore_index=True)
    # print(df_combinado)
    print('total concatenado: ',df_combinado.shape)
    df_combinado = lp.eliminar_coincidencias(df_combinado)
    print('se eliminaron coincidencias(Nombre|Firma|Fecha|Total)')
    df_combinado = lp.eliminar_NaN(df_combinado)
    print('se eliminaron valores NaN')
    print('df deespués de eliminar NaN',df_combinado.shape)
    #print(df_combinado)
    df_combinado.columns.values[5] = 'DIRECCION'
    df_combinado.columns.values[6] = 'NOMBRE'
    print('se cambiaron los nombre de las columnas 5 y 6')
    print(df_combinado.columns)
    df_combinado['C.P.'] = df_combinado.iloc[:,5].astype(str).str.extract(r'(\b\d{5}\b)')
    print('Se agrego la columna de C.P.')
    df_combinado['NOMBRE'] = df_combinado['NOMBRE'].str.strip().str.upper()
    df_combinado['DIRECCION'] = df_combinado['DIRECCION'].str.strip().str.upper()
    print('Se pasan a mayusculas las columnas NOMBRE Y DIRECCION')
    #print(df_combinado.columns)
    df_combinado = rv.quitar_tildes_all(df_combinado)
    df_combinado = rv.reemplazar_valores_direccion(df_combinado)
    df_combinado = rv.reemplazar_valores_nombre(df_combinado)
    df_combinado = lp.eliminar_varios(df_combinado)
    #print(df_combinado.columns)
    df_split = df_combinado["NOMBRE"].str.split("-", expand=True)
    # Asegurarse de tener al menos 3 columnas
    while df_split.shape[1] < 3:
        df_split[df_split.shape[1]] = None

    # Si hay más de 3 columnas, combinar el excedente en la última
    if df_split.shape[1] > 3:
        df_split[2] = df_split.iloc[:, 2:].apply(lambda row: ' - '.join(row.dropna()), axis=1)
        df_split = df_split.iloc[:, :3]

    df_split = df_split.apply(lambda col: col.str.strip())
    df_combinado[["NOMBRES", "CARGO", "DONDE"]] = df_split
    df_combinado['C.P.'] = df_combinado['C.P.'].astype(str)
    df_combinado['fragmentos'] = df_combinado['DIRECCION'].str.split(',').apply(lambda x: [i.strip() for i in x])
    df_combinado['fragmentos_sin_cp'] = df_combinado.apply(lambda row: quitar_cp(row['fragmentos'], row['C.P.']), axis=1)
    df_combinado[['CALLE', 'COLONIA', 'CIUDAD', 'ESTADO']] = df_combinado['fragmentos_sin_cp'].apply(extraer_datos)
    df_combinado.drop(columns=['fragmentos','fragmentos_sin_cp'],inplace=True)

    print(df_combinado.columns)
    print('total limpieza:', df_combinado.shape)
    print('Guardando archivo')
    return df_combinado


def solo_varios(ruta):
    #obtener una lista de todos los archivos de ventas
    archivos = glob.glob(ruta)
    # print(archivos)

    #Lista para almacenar los data_frames
    dfs = []
    for archivo in archivos:
        archivo_path = Path(archivo)
        #Extraer el mes del nombre del archivo
        nombre_archivo = archivo_path.stem
        #Encontrar encabezado
        encabezado = lp.encontrar_encabezado(archivo_path)
        #Leer archivo excel
        df = pd.read_excel(archivo,header=encabezado)
        df["Archivo"] = nombre_archivo
        dfs.append(df)

    # print(dfs)
    #Combinar data frames
    df_combinado = pd.concat(dfs,ignore_index=True)
    # print(df_combinado)
    print('total concatenado: ',df_combinado.shape)
    df_combinado = lp.eliminar_coincidencias(df_combinado)
    print('se eliminaron coincidencias(Nombre|Firma|Fecha|Total)')
    df_combinado = lp.eliminar_NaN(df_combinado)
    print('se eliminaron valores NaN')
    print('df deespués de eliminar NaN',df_combinado.shape)
    df_combinado = lp.solo_varios(df_combinado)
    print('total limpieza:', df_combinado.shape)
    print('Guardando archivo')
    return df_combinado

def guardar_archivo_consolidado(df,archivo):
    if archivo == "Ajusco":
        lp.exportar_datos_ajusco(df)
    if archivo == "Coyoacan":
        lp.exportar_datos_coyoacan(df)

def quitar_cp(partes, cp):
    cp = str(cp).strip()
    return [p for p in partes if cp not in p]


def extraer_datos(partes):
    estado = partes[-1] if len(partes) >= 1 else ''
    ciudad = partes[-2] if len(partes) >= 2 else ''
    colonia = partes[-3] if len(partes) >= 3 else ''
    calle = ', '.join(partes[:-3]) if len(partes) > 3 else ', '.join(partes)
    return pd.Series([calle, colonia, ciudad, estado])

df = consolidar_archvios(ruta_ajusco)

guardar_archivo_consolidado(df,"Ajusco")







