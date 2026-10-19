"""
Transform raw layout DataFrames into the shape expected by concentrado anual.

Migrated from legacy ``exportar_datos_trim.trabajar_dfs_para_trim`` /
``trabajar_archivos_para_trim`` without changing cleaning rules.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from AutoLayouts.v2.models.layout_origin import LayoutOrigin, detect_layout_origin
from AutoLayouts.v2.processors.header_finder import find_header_row
from AutoLayouts.v2.processors.text_normalization import normalize_trim_text_columns

_COLUMNS_TO_DROP_BEFORE_EXPORT = [
    "DIRECCION",
    "SE REQUIERE ACUSE DE RECIBO",
    "OBSERVACIONES",
    "Archivo",
    "CALLE",
    "COLONIA",
]


def build_concentrado_dataframe(file_paths: list[str | Path]) -> pd.DataFrame:
    """
    Read layout files, clean them, and return one DataFrame ready for Excel.

    Ajusco and Coyoacan rows are tagged with ``SEDE`` and concatenated.
    """
    ajusco_frames: list[pd.DataFrame] = []
    coyoacan_frames: list[pd.DataFrame] = []

    for file_path in file_paths:
        path = Path(file_path)
        header_row = find_header_row(path)
        dataframe = pd.read_excel(path, header=header_row)
        dataframe["Archivo"] = path.stem

        origin = detect_layout_origin(path)
        if origin is LayoutOrigin.AJUSCO:
            ajusco_frames.append(dataframe)
        elif origin is LayoutOrigin.COYOACAN:
            coyoacan_frames.append(dataframe)

    cleaned_parts: list[pd.DataFrame] = []

    if coyoacan_frames:
        combined = pd.concat(coyoacan_frames, ignore_index=True)
        combined = clean_layout_for_concentrado(combined)
        combined["SEDE"] = "COYOACAN"
        cleaned_parts.append(combined)

    if ajusco_frames:
        combined = pd.concat(ajusco_frames, ignore_index=True)
        combined = clean_layout_for_concentrado(combined)
        combined["SEDE"] = "AJUSCO"
        cleaned_parts.append(combined)

    if not cleaned_parts:
        return pd.DataFrame()

    result = pd.concat(cleaned_parts, ignore_index=True)
    result.drop(columns=_COLUMNS_TO_DROP_BEFORE_EXPORT, inplace=True, errors="ignore")
    return result


def clean_layout_for_concentrado(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Apply the full cleaning pipeline used before writing concentrado."""
    result = _drop_footer_and_empty_rows(dataframe)
    result = _rename_trim_columns(result)
    result["C.P."] = (                             # 5 digits
        result.iloc[:, 5].astype(str).str.extract(r"(\b\d{5}\b)")
    )
    result["TIPO DE ENVIO"] = result["TIPO DE ENVIO"].str.strip().str.upper()
    result["DESTINATARIO"] = result["DESTINATARIO"].str.strip().str.upper()
    result["DIRECCION"] = result["DIRECCION"].str.strip().str.upper()
    result = normalize_trim_text_columns(result)
    result["DESTINATARIO"] = result["DESTINATARIO"].fillna(
        "SIN-NOMBRE-SIN-CARGO-SIN-LUGAR"
    )
    result["DIRECCION"] = result["DIRECCION"].fillna(
        "SIN CALLE,SIN COLONIA,SIN CIUDAD,SIN ESTADO"
    )
    result["C.P."] = result["C.P."].fillna("00000").astype(str)
    result = _split_address_into_parts(result)
    result = _expand_varios_rows(result)

    print("clean_layout_for_concentrado - final columns:", result.columns.tolist())
    print("clean_layout_for_concentrado - shape:", result.shape)
    return result


def _drop_footer_and_empty_rows(dataframe: pd.DataFrame) -> pd.DataFrame:
    without_footers = dataframe[
        ~dataframe.iloc[:, 0]
        .astype(str)
        .str.contains("Nombre|Firma|Fecha|Total", case=False, na=False)
    ]
    return without_footers.dropna(subset=[without_footers.columns[0]])


def _rename_trim_columns(dataframe: pd.DataFrame) -> pd.DataFrame:
    result = dataframe.copy()
    result.columns.values[1] = "TIPO DE ENVIO"
    result.columns.values[3] = "PESO"
    result.columns.values[5] = "DIRECCION"
    result.columns.values[6] = "DESTINATARIO"
    result.columns.values[7] = "NO. VOLANTE"
    return result


def _split_address_into_parts(dataframe: pd.DataFrame) -> pd.DataFrame:
    result = dataframe.copy()
    result["fragmentos"] = result["DIRECCION"].str.split(",").apply(
        lambda parts: [part.strip() for part in parts]
    )
    result["fragmentos_sin_cp"] = result.apply(
        lambda row: _remove_postal_code(row["fragmentos"], row["C.P."]),
        axis=1,
    )
    result[["CALLE", "COLONIA", "C.D", "ESTADO"]] = result[
        "fragmentos_sin_cp"
    ].apply(_extract_address_parts)
    result.drop(columns=["fragmentos", "fragmentos_sin_cp"], inplace=True)
    return result


def _remove_postal_code(parts: list[str], postal_code: object) -> list[str]:
    postal_code_text = str(postal_code)
    return [part for part in parts if postal_code_text not in part]


def _extract_address_parts(parts: object) -> pd.Series:
    if not isinstance(parts, list):
        parts = []

    cleaned = [str(part).strip() for part in parts if part not in (None, "")]
    state = cleaned[-1] if len(cleaned) >= 1 else ""
    city = cleaned[-2] if len(cleaned) >= 2 else ""
    neighborhood = cleaned[-3] if len(cleaned) >= 3 else ""
    street = (
        ", ".join(cleaned[:-3]) if len(cleaned) > 3 else ", ".join(cleaned)
    )
    return pd.Series([street, neighborhood, city, state])


def _expand_varios_rows(dataframe: pd.DataFrame) -> pd.DataFrame:
    """
    Duplicate rows marked as VARIOS/DIVERSOS according to ``CANTIDAD``.

    One physical shipment with ``VARIOS`` often represents several envelopes;
    concentrado needs one row per unit.
    """
    result = dataframe.copy()
    result["repetir"] = result.apply(_repeat_count_for_row, axis=1)
    expanded = result.loc[result.index.repeat(result["repetir"])].reset_index(
        drop=True
    )
    return expanded.drop(columns="repetir")


def _repeat_count_for_row(row: pd.Series) -> int:
    address = str(row.get("DIRECCION", "")).upper()
    recipient = str(row.get("DESTINATARIO", "")).upper()
    has_varios = (
        "VARIOS" in address
        or "DIVERSOS" in address
        or "VARIOS" in recipient
    )
    if not has_varios:
        return 1

    quantity = row.get("CANTIDAD", 1)
    try:
        return int(quantity)
    except (TypeError, ValueError):
        return 1
