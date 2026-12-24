"""Utilities for joining Excel workbooks and exporting selected columns."""

from __future__ import annotations

import io
import json
from collections import Counter
from collections.abc import Mapping, Sequence
from typing import Any

import pandas as pd

CONFIG_VERSION = 3
JOIN_TYPES = ("inner", "outer")
MERGE_TYPES = ("left", "inner", "right", "outer")


def excel_sheet_names(content: bytes) -> list[str]:
    """Return worksheet names from an uploaded Excel workbook."""
    with pd.ExcelFile(io.BytesIO(content)) as workbook:
        return workbook.sheet_names


def read_excel_sheet(content: bytes, sheet_name: str) -> pd.DataFrame:
    """Read one worksheet from an uploaded Excel workbook."""
    return pd.read_excel(io.BytesIO(content), sheet_name=sheet_name)


def qualify_column(file_name: str, column_name: Any) -> str:
    """Make a workbook column name unique across files."""
    return f"{file_name} :: {column_name}"


def original_column_name(qualified_name: str) -> str:
    """Get the original header from a qualified column name."""
    return qualified_name.split(" :: ", maxsplit=1)[-1]


def suggested_export_names(columns: Sequence[str]) -> list[str]:
    """Suggest unique output headers while keeping unambiguous headers unchanged."""
    original_names = [original_column_name(column) for column in columns]
    counts = Counter(original_names)
    used: set[str] = set()
    suggestions: list[str] = []

    for column, original_name in zip(columns, original_names):
        if counts[original_name] > 1:
            file_name = column.split(" :: ", maxsplit=1)[0]
            candidate = f"{original_name} ({file_name})"
        else:
            candidate = original_name

        base_name = candidate
        suffix = 2
        while candidate.casefold() in used:
            candidate = f"{base_name} ({suffix})"
            suffix += 1
        used.add(candidate.casefold())
        suggestions.append(candidate)

    return suggestions


def merge_workbooks(
    frames: Mapping[str, pd.DataFrame],
    base_file: str,
    joins: Sequence[Mapping[str, str]],
) -> pd.DataFrame:
    """Join workbooks in order, preserving a unique name for every column."""
    if base_file not in frames:
        raise ValueError(f"Le fichier de base « {base_file} » est introuvable.")

    qualified = {
        file_name: frame.rename(
            columns={column: qualify_column(file_name, column) for column in frame.columns}
        )
        for file_name, frame in frames.items()
    }
    merged = qualified[base_file].copy()
    joined_files = {base_file}

    for join in joins:
        file_name = join.get("file", "")
        left_on = join.get("left_on", "")
        right_on = join.get("right_on", "")
        how = join.get("how", "")

        if file_name not in qualified or file_name in joined_files:
            raise ValueError(f"Le fichier à joindre « {file_name} » est invalide.")
        if how not in MERGE_TYPES:
            raise ValueError(f"Type de jointure invalide : « {how} ».")
        if left_on not in merged.columns:
            raise ValueError(f"La colonne de gauche « {left_on} » est introuvable.")
        if right_on not in qualified[file_name].columns:
            raise ValueError(f"La colonne de droite « {right_on} » est introuvable.")

        merged = merged.merge(
            qualified[file_name],
            how=how,
            left_on=left_on,
            right_on=right_on,
            sort=False,
        )
        joined_files.add(file_name)

    if joined_files != set(frames):
        missing = sorted(set(frames) - joined_files)
        raise ValueError(f"Certains fichiers n’ont pas été joints : {', '.join(missing)}.")

    return merged


def select_and_rename(
    frame: pd.DataFrame,
    selected_columns: Sequence[tuple[str, str]],
) -> pd.DataFrame:
    """Select source columns and assign their export headers."""
    if not selected_columns:
        raise ValueError("Sélectionnez au moins une colonne à exporter.")

    sources = [source for source, _ in selected_columns]
    names = [name.strip() for _, name in selected_columns]

    if any(source not in frame.columns for source in sources):
        raise ValueError("Une ou plusieurs colonnes sélectionnées ne sont plus disponibles.")
    if any(not name for name in names):
        raise ValueError("Le nom de chaque colonne exportée doit être renseigné.")
    if len({name.casefold() for name in names}) != len(names):
        raise ValueError("Les noms de colonnes exportées doivent être uniques.")

    result = frame.loc[:, sources].copy()
    result.columns = names
    return result


def csv_bytes(frame: pd.DataFrame) -> bytes:
    """Serialize a dataframe as a CSV that opens cleanly in spreadsheet apps."""
    return frame.to_csv(index=False).encode("utf-8-sig")


def make_configuration(
    base_file: str,
    sheets: Mapping[str, str],
    joins: Sequence[Mapping[str, str]],
    selected_columns: Sequence[tuple[str, str]],
) -> dict[str, Any]:
    """Build a JSON-serializable configuration for reuse."""
    return {
        "version": CONFIG_VERSION,
        "base_file": base_file,
        "sheets": dict(sheets),
        "joins": [dict(join) for join in joins],
        "columns": [
            {"source": source, "name": name}
            for source, name in selected_columns
        ],
    }


def configuration_json(configuration: Mapping[str, Any]) -> bytes:
    """Serialize a configuration as readable UTF-8 JSON."""
    return json.dumps(
        configuration,
        ensure_ascii=False,
        indent=2,
    ).encode("utf-8")


def parse_configuration(content: bytes) -> dict[str, Any]:
    """Parse and validate a configuration uploaded by the user."""
    try:
        configuration = json.loads(content.decode("utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("Le fichier de configuration n’est pas un JSON UTF-8 valide.") from error

    if not isinstance(configuration, dict):
        raise ValueError("La configuration doit être un objet JSON.")
    version = configuration.get("version")
    if version == 1:
        return _upgrade_legacy_configuration(configuration)
    if version == 2:
        return _upgrade_v2_configuration(configuration)
    if version != CONFIG_VERSION:
        raise ValueError(f"Version de configuration non prise en charge : {configuration.get('version')}.")

    return _validate_current_configuration(configuration)


def _validate_current_configuration(configuration: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(configuration.get("base_file"), str):
        raise ValueError("La configuration doit définir « base_file ».")
    if not _is_string_mapping(configuration.get("sheets")):
        raise ValueError("La configuration « sheets » doit associer les fichiers à leurs feuilles.")
    if not _is_list_of_mappings(configuration.get("joins")):
        raise ValueError("La configuration « joins » doit être une liste de jointures.")
    if any(join["how"] not in JOIN_TYPES for join in configuration["joins"]):
        raise ValueError("Chaque jointure doit être de type « inner » ou « outer ».")
    if not _is_list_of_column_mappings(configuration.get("columns")):
        raise ValueError("La configuration « columns » doit contenir les colonnes et leurs noms.")
    return configuration


def _upgrade_v2_configuration(configuration: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(configuration.get("base_file"), str):
        raise ValueError("La configuration doit définir « base_file ».")
    if not _is_string_mapping(configuration.get("sheets")):
        raise ValueError("La configuration « sheets » doit associer les fichiers à leurs feuilles.")
    if not _is_string_mapping(configuration.get("keys")):
        raise ValueError("La configuration « keys » doit associer chaque fichier à sa colonne de jointure.")
    if configuration.get("join_type") not in JOIN_TYPES:
        raise ValueError("Le type de jointure de la configuration doit être « inner » ou « outer ».")
    if not _is_list_of_column_mappings(configuration.get("columns")):
        raise ValueError("La configuration « columns » doit contenir les colonnes et leurs noms.")

    base_file = configuration["base_file"]
    base_key = configuration["keys"].get(base_file)
    if not isinstance(base_key, str):
        raise ValueError(f"La clé du fichier de référence « {base_file} » est absente.")

    joins = []
    for file_name in configuration["sheets"]:
        if file_name == base_file:
            continue
        right_key = configuration["keys"].get(file_name)
        if not isinstance(right_key, str):
            raise ValueError(f"La clé du fichier « {file_name} » est absente.")
        joins.append(
            {
                "file": file_name,
                "left_on": base_key,
                "right_on": right_key,
                "how": configuration["join_type"],
            }
        )

    return {
        "version": CONFIG_VERSION,
        "base_file": base_file,
        "sheets": configuration["sheets"],
        "joins": joins,
        "columns": configuration["columns"],
    }


def _upgrade_legacy_configuration(configuration: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(configuration.get("base_file"), str):
        raise ValueError("La configuration doit définir « base_file ».")
    if not _is_string_mapping(configuration.get("sheets")):
        raise ValueError("La configuration « sheets » doit associer les fichiers à leurs feuilles.")
    if not _is_list_of_mappings(configuration.get("joins")):
        raise ValueError("La configuration « joins » doit être une liste.")
    if not _is_list_of_column_mappings(configuration.get("columns")):
        raise ValueError("La configuration « columns » doit contenir les colonnes et leurs noms.")

    legacy_joins = configuration["joins"]
    converted_joins = []
    warning = None
    for join in legacy_joins:
        how = join["how"]
        if how not in JOIN_TYPES:
            how = "inner"
            warning = (
                "Une ancienne jointure gauche/droite a été convertie en jointure interne. "
                "Vérifiez les étapes de jointure avant l’export."
            )
        converted_joins.append({**join, "how": how})

    return {
        "version": CONFIG_VERSION,
        "base_file": configuration["base_file"],
        "sheets": configuration["sheets"],
        "joins": converted_joins,
        "columns": configuration["columns"],
        "migration_warning": warning,
    }


def _is_string_mapping(value: Any) -> bool:
    return isinstance(value, dict) and all(
        isinstance(key, str) and isinstance(item, str)
        for key, item in value.items()
    )


def _is_list_of_mappings(value: Any) -> bool:
    return isinstance(value, list) and all(
        isinstance(item, dict)
        and all(isinstance(item.get(key), str) for key in ("file", "left_on", "right_on", "how"))
        for item in value
    )


def _is_list_of_column_mappings(value: Any) -> bool:
    return isinstance(value, list) and all(
        isinstance(item, dict)
        and isinstance(item.get("source"), str)
        and isinstance(item.get("name"), str)
        for item in value
    )
