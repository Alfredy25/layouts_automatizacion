import re

# Diccionario de reemplazos usando expresiones regulares
reemplazos_nombre = {
    r"\bMAESTRO\b": "MTRO.",
    r"\bMAESTRA\b": "MTRA.",
    r"\bPROFESORA\b": "PROFA.",
    r"\bPROFESOR\b": "PROF.",
    r"\bSENADOR\b": "SEN.",
    r"\bSENADORA\b": "SEN.",
    r"\bDOCTOR\b": "DR.",
    r"\bDOCTORA\b": "DRA.",
    r"\bTITULAR\b": "TIT.",
    r"\bADMINISTRADORA\b": "ADMIN.",
    r"\bADMINISTRADOR\b": "ADMIN.",
    r"\bORGANO INTERNO DE CONTROL\b": "O.I.C.",
    r"\bORGANO DE CONTROL INTERNO\b": "O.C.I.",
    r"\bDIRECTOR\b": "DIR.",
    r"\bDIRECTORA\b": "DIR.A",
    r"\bGENERAL\b": "GRAL.",
    r"\bUNIVERSIDAD\b": "UNI",
    r"\bAUTONOMA\b": "AUT.",
    r"\bSECRETARIO\b": "SEC.",
    r"\bSECRETARIA\b": "SECRET.A",
    r"\bLICENCIADO\b": "LIC.",
    r"\bLICENCIADA\b": "LIC.",
    r"\bCONT\b":"CONTADOR",
    r"\bCONTR.\b": "CONTADOR",
    r"\bCONTRA.\b": "CONTADORA",
    r"\bDIPUTADO\b": "DIP.",
    r"\bDIPUTADA\b": "DIP.",
    r"\bPRESIDENTE\b": "PDTE.",
    r"\bPRESIDENTA\b": "PDTA.",
    r"\bSAN LUIS POTOSI\b": "S.L.P.",
    r"\bBAJA CALIFORNIA SUR\b": "B.C.S.",
    r"\bAG.\b": "AGENTE",
    r"\bSUBDIRECTOR\b": "SUBDIR.",
    r"\bSUBDIRECTORA\b": "SUBDIR.A",
    r"\bDIREC.\b": "DIRECCION",
    r"\bDIRE.\b": "DIRECCION",
    r"\bDIRE\b": "DIRECCION",
}

reemplazos_direccion = {
    r"\bCIUDAD\b": "C.D.",
    r"\bAVENIDA\b": "AV.",
    r"\bBOULEVARD\b": "BLVD.",
    r"\bCARRETERA\b": "CARR.",
    r"\bCALLE\b": "C.",
    r"\bEDIFICIO\b": "EDIF.",
    r"\bSAN LUIS POTOSI\b": "S.L.P.",
    r"\bBAJA CALIFORNIA SUR\b": "B.C.S.",
    r"\bCALZADA\b":"CALZ.",
    r"\bCLZD\b":"CALZ.",
    r"\bCLAZD\b":"CALZ.",
    r"\bVERACRUZ DE IGNACIO DE LA LLAVE\b":"VERACRUZ",
    r"\bCOAHUILA DE ZARAGOZA\b":"COAHUILA",
    r"\bPUEBLA DE ZARAGOZA\b":"PUEBLA"
}


def quitar_tildes(texto):
    if isinstance(texto, str):
        return re.sub(r'[Á]', 'A',
               re.sub(r'[É]', 'E',
               re.sub(r'[Í]', 'I',
               re.sub(r'[Ó]', 'O',
               re.sub(r'[Ú]', 'U', texto)))))
    return texto


# Reemplazar títulos dentro de nombres completos
def reemplazar_valores_nombre(df):
    df['NOMBRE'] = df['NOMBRE'].replace(reemplazos_nombre, regex=True)
    return df

def reemplazar_valores_nombre_trim(df):
    df['DESTINATARIO'] = df['DESTINATARIO'].replace(reemplazos_nombre, regex=True)
    return df

def reemplazar_valores_direccion(df):
    df['DIRECCION'] = df['DIRECCION'].replace(reemplazos_direccion,regex=True)
    return df

def quitar_tildes_all(df):
    df["NOMBRE"] = df["NOMBRE"].apply(quitar_tildes)
    df["DIRECCION"] = df["DIRECCION"].apply(quitar_tildes)
    return df

def quitar_tildes_all_trim(df):
    df["DESTINATARIO"] = df["DESTINATARIO"].apply(quitar_tildes)
    df["DIRECCION"] = df["DIRECCION"].apply(quitar_tildes)
    return df


# def exportar_datos(df):
#     print('Exportando archivo procesado')
#     df.to_excel("C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ajusco_layouts_concat/df_filtrados.xlsx",
#                 sheet_name="filtrados",
#                 header=True,
#                 index=False)

def dividir_columnas(df,nombre_columna,delimitador):
    df[["NOMBRE","CARGO","DONDE"]] = df[f'{nombre_columna}'].str.split(f'{delimitador}', expand=True)
    return df





def reemplazos_tipo_envio_trim(df):
    reemplazos_tipo_envio = {
        "SOBRE CERRADO": "SOBRE",
        "PAQUETE CERRADO": "PAQUETE",
        "CAJA CERRADA": "CAJA"
    }
    df["TIPO DE ENVIO"] = df["TIPO DE ENVIO"].replace(reemplazos_tipo_envio)
    return df

# archivo = Path('C:/Users/mensa/OneDrive/LayoutsNacional/2025/Ajusco_layouts_concat/Consolidado_Layouts_Ajusco.xlsx')
# df_consolidado = pd.read_excel(archivo,header=0,usecols=[5,6,9])
# print(df_consolidado.columns)
# df_consolidado = lp.eliminar_varios(df_consolidado)
# df = quitar_tildes_all(df_consolidado)
# df = reemplazar_valores_nombre(df_consolidado)
# df = reemplazar_valores_direccion(df)
# exportar_datos(df)