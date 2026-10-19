"""Text cleanup wrappers used by the concentrado (trim) pipeline."""

from __future__ import annotations

import re

import pandas as pd

# Kept in sync with legacy ``remplazar_valores.py`` so behaviour does not drift
# during the migration. Prefer changing here once legacy is deprecated.
_NAME_REPLACEMENTS = {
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
    r"\bCONT\b": "CONTADOR",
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

_ADDRESS_REPLACEMENTS = {
    r"\bCIUDAD\b": "C.D.",
    r"\bAVENIDA\b": "AV.",
    r"\bBOULEVARD\b": "BLVD.",
    r"\bCARRETERA\b": "CARR.",
    r"\bCALLE\b": "C.",
    r"\bEDIFICIO\b": "EDIF.",
    r"\bSAN LUIS POTOSI\b": "S.L.P.",
    r"\bBAJA CALIFORNIA SUR\b": "B.C.S.",
    r"\bCALZADA\b": "CALZ.",
    r"\bCLZD\b": "CALZ.",
    r"\bCLAZD\b": "CALZ.",
    r"\bVERACRUZ DE IGNACIO DE LA LLAVE\b": "VERACRUZ",
    r"\bCOAHUILA DE ZARAGOZA\b": "COAHUILA",
    r"\bPUEBLA DE ZARAGOZA\b": "PUEBLA",
}

_SHIPMENT_TYPE_REPLACEMENTS = {
    "SOBRE CERRADO": "SOBRE",
    "PAQUETE CERRADO": "PAQUETE",
    "CAJA CERRADA": "CAJA",
}


def strip_accents(text: object) -> object:
    if not isinstance(text, str):
        return text

    return re.sub(r"[Á]", "A",
           re.sub(r"[É]", "E",
           re.sub(r"[Í]", "I",
           re.sub(r"[Ó]","O",
           re.sub(r"[Ú]", "U", text),
                ),
            ),
        ),
    )


def normalize_trim_text_columns(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Remove accents and apply name/address abbreviations for concentrado."""
    result = dataframe.copy()
    result["DESTINATARIO"] = result["DESTINATARIO"].apply(strip_accents)
    result["DIRECCION"] = result["DIRECCION"].apply(strip_accents)
    result["DESTINATARIO"] = result["DESTINATARIO"].replace(
        _NAME_REPLACEMENTS,
        regex=True,
    )
    result["DIRECCION"] = result["DIRECCION"].replace(
        _ADDRESS_REPLACEMENTS,
        regex=True,
    )
    result["TIPO DE ENVIO"] = result["TIPO DE ENVIO"].replace(
        _SHIPMENT_TYPE_REPLACEMENTS,
    )
    return result
