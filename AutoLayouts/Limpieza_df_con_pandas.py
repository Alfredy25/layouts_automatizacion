import pandas as pd
import re
import glob
import openpyxl
from datetime import date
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


def encontrar_archivos_hoy(lista_files,fecha_hoy):
    #lista_files = glob.glob("C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ejercicio_concatenacion/*.xlsx")
    fechas = []
    archivos_hoy = []
    fecha_hoy = fecha_hoy

    for file in lista_files:
        file_path = Path(file)
        #print(file_path)
        libro = openpyxl.load_workbook(file)
        lista_hojas = libro.sheetnames
        hoja1 = lista_hojas[0]
        pestana = libro[hoja1]
        fecha = ""
        for i in range(2,6):
            for i_col in range(8,10):
                celda = pestana.cell(row=i,column=i_col).value
                if celda is not None:
                    if "FECHA" in celda:
                        fecha = celda
                        fechas.append(fecha)
                        #print(fecha)
                        break
        if fecha_hoy in fecha:
            archivos_hoy.append(file_path)
        libro.close()
    return archivos_hoy

#lista_archivos = glob.glob("C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ejercicio_concatenacion/*.xlsx")

