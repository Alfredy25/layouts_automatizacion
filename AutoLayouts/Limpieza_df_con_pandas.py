import pandas as pd
import re
import glob
import openpyxl
from datetime import date, datetime
from pathlib import Path

def encontrar_encabezado(ruta_archivo):
    print("Leyendo archivo:", ruta_archivo)
    df = pd.read_excel(ruta_archivo,header=None)
    encabezado_idx = 0
    for i, fila in df.iterrows():
        if 'UA REMITENTE' in fila.values:
            encabezado_idx = i
            break
    return encabezado_idx


def eliminar_filas_vacias(ruta_archivo,encabezado_int):
    df = pd.read_excel(ruta_archivo,header=encabezado_int)
    df.dropna(how='all',inplace=True)
    return df


#Elimina las coincidencias de la columna 1 del df como Nombre,Firma,Fecha,Total
def eliminar_coincidencias(data_frame):
    df = data_frame[~data_frame.iloc[:, 0].astype(str).str.contains('Nombre|Firma|Fecha|Total', case=False,na = False)]
    return df


#Elimina las filas que contienen la palabra varios o diversos del dataframe
def eliminar_varios(data_frame):
    df = data_frame[~data_frame["DIRECCION"].str.contains('varios|diversos', case=False,na = False)]
    return df

def eliminar_varios_nombre(data_frame):
    df = data_frame[~data_frame["NOMBRE"].str.contains('varios|diversos', case=False,na = False)]
    return df

def solo_varios(data_frame):
    df = data_frame[data_frame["DIRECCION"].str.contains('varios|diversos', case=False,na = False)]
    return df


def eliminar_NaN(data_frame):
    df = data_frame.dropna(subset=[data_frame.columns[0]])
    return df


def extraer_cp(destino):
    cp = 0
    patron = r'\d{5}'
    validacion = re.search(patron,destino)
    if validacion:
        cp = validacion.group()
        return cp
    else:
        return cp


def data_frame_con_cp(df):
    df["CP"] = df.iloc[:,5].apply(extraer_cp)
    return df


def data_frame_con_cp2(df):
    df["CP"] = df.iloc[:,0].apply(extraer_cp)
    return df


def exportar_datos_ajusco(df):
    print('Exportando archivo procesado')
    df.to_excel(Path(Path.home(),r"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\2026\Ajusco_layouts_concat\Consolidado_Layouts_Ajusco.xlsx"),
             header=True,
             sheet_name='consolidado_Ajusco',
             index=False)
    print('Se guardo el archivo')


def exportar_datos_coyoacan(df):
    print('Exportando archivo procesado')
    df.to_excel(Path(Path.home(),r"OneDrive - FGC\Archivos de Stefano Mendoza - AutoFilling\LayoutsNacional\2026\Coyoacan_layouts_concat\Consolidado_Coyoacan.xlsx"),
             header=True,
             sheet_name='consolidado_Coyoacan',
             index=False)
    print('Se guardo el archivo')


def duplicar_filas_varios(df):
    df = df.copy()
    # Crear una nueva columna que indica cuántas veces repetir cada fila
    df['repetir'] = df.apply(
        lambda row: row['CANTIDAD'] if 'VARIOS' in str(row['DIRECCION']).upper() or 'DIVERSOS' in str(row['DIRECCION']).upper() or 'VARIOS' in str(row['DESTINATARIO']).upper() else 1,
        axis=1
    )
    # Repetir las filas
    df_exp = df.loc[df.index.repeat(df['repetir'])].reset_index(drop=True)

    # Si no quieres la columna auxiliar 'repetir', la puedes eliminar
    df_exp = df_exp.drop(columns='repetir')

    return df_exp


def normalizar_fecha(valor):
    """
    Devuelve dd-mm-yyyy para comparar con fecha_hoy.

    None solo si el valor es vacío (None o string en blanco). En texto se extrae
    la primera subcadena dd/mm/yyyy o dd-mm-yyyy, por ejemplo:
    FECHA 24/09/2026, FECHA 24-09-2026, fecha 24/09/2026, 24/09/2026, 24-09-2026.
    """
    if valor is None:
        return None

    if isinstance(valor, datetime):
        return valor.strftime("%d-%m-%Y")

    if isinstance(valor, date):
        return valor.strftime("%d-%m-%Y")

    if isinstance(valor, str):
        texto = valor.strip()
        if not texto:
            return None
        match = re.search(r'\d{1,2}[-/]\d{1,2}[-/]\d{4}', texto, flags=re.IGNORECASE)
        if match:
            fragmento = match.group(0).replace("/", "-")
            d, m, y = fragmento.split("-")
            return f"{int(d):02d}-{int(m):02d}-{y}"

    return None


def _buscar_fecha_en_cuadrante(hoja, fila_inicio=2, fila_fin=6, col_inicio=8, col_fin=10):
    """
    Primera fecha válida en filas 2-6 y columnas 8-10 (H-J), sin ampliar el rango.
    """
    for row in range(fila_inicio, fila_fin + 1):
        for col in range(col_inicio, col_fin + 1):
            fecha = normalizar_fecha(hoja.cell(row=row, column=col).value)
            if fecha:
                return fecha
    return None


def encontrar_archivos_hoy(lista_files, fecha_hoy):
    archivos_hoy = []
    fecha_hoy_norm = normalizar_fecha(fecha_hoy) or fecha_hoy

    for file in lista_files:
        libro = openpyxl.load_workbook(file, data_only=True)
        hoja = libro[libro.sheetnames[0]]

        fecha_encontrada = _buscar_fecha_en_cuadrante(hoja)

        if fecha_encontrada == fecha_hoy_norm:
            archivos_hoy.append(Path(file))

        libro.close()

    return archivos_hoy


#lista_archivos = glob.glob("C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ejercicio_concatenacion/*.xlsx")


lista_archivos = ["C:\\Users\\Alfredo\\OneDrive - FGC\\Archivos de Stefano Mendoza - AutoFilling\\LayoutsNacional\\2026\\AJUSCO\\LayOut_Nacional_09-10-2026.xlsx"]
# "C:\\Users\\Alfredo\\OneDrive - FGC\\Archivos de Stefano Mendoza - AutoFilling\\LayoutsNacional\\2026\\COYOACAN\\NACIONAL_15-05-26.xlsx"
fecha_hoy = date.today().strftime('%d-%m-%Y')

archivos_hoy = encontrar_archivos_hoy(lista_archivos, fecha_hoy)
print(archivos_hoy)