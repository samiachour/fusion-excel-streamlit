from __future__ import annotations

import zipfile

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from excel_merge import (
    JOIN_TYPES,
    configuration_json,
    csv_bytes,
    excel_sheet_names,
    make_configuration,
    merge_workbooks,
    original_column_name,
    parse_configuration,
    qualify_column,
    read_excel_sheet,
    select_and_rename,
    suggested_export_names,
)

st.set_page_config(page_title="Fusion de fichiers Excel", page_icon="📊", layout="wide")
st.title("Fusion de fichiers Excel")
st.caption(
    "Chargez vos classeurs, définissez les colonnes de chaque jointure successive, "
    "sélectionnez et renommez les colonnes, puis exportez un CSV."
)

with st.expander("À propos des configurations", expanded=False):
    st.write(
        "Une configuration JSON mémorise les feuilles, les colonnes et le type de chaque "
        "jointure successive, ainsi que les renommages. Réutilisez-la avec les mêmes noms de fichiers."
    )

uploads = st.file_uploader(
    "1. Charger les fichiers Excel (.xlsx ou .xlsm)",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True,
    key="workbook_uploads",
)

if not uploads:
    st.info("Chargez au moins deux fichiers Excel pour commencer.")
    st.stop()

file_names = [upload.name for upload in uploads]
if len(file_names) != len(set(file_names)):
    st.error("Les noms de fichiers doivent être uniques. Renommez les fichiers en double puis rechargez-les.")
    st.stop()
if len(uploads) < 2:
    st.info("Ajoutez un deuxième fichier Excel pour pouvoir effectuer une jointure.")
    st.stop()

config_upload = st.file_uploader(
    "Configuration existante (facultatif)",
    type=["json"],
    key="configuration_upload",
)
configuration = None
if config_upload is not None:
    try:
        configuration = parse_configuration(config_upload.getvalue())
    except ValueError as error:
        st.error(str(error))
        st.stop()
    st.success("Configuration chargée.")
    if configuration.get("migration_warning"):
        st.warning(configuration["migration_warning"])

file_bytes = {upload.name: upload.getvalue() for upload in uploads}
sheet_names: dict[str, list[str]] = {}
for file_name, content in file_bytes.items():
    try:
        sheet_names[file_name] = excel_sheet_names(content)
    except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
        st.error(f"Impossible de lire « {file_name} » : {error}")
        st.stop()

st.subheader("1. Choisir les feuilles et vérifier les fichiers")
frames: dict[str, pd.DataFrame] = {}
selected_sheets: dict[str, str] = {}

for index, (file_name, content) in enumerate(file_bytes.items(), start=1):
    available_sheets = sheet_names[file_name]
    if not available_sheets:
        st.error(f"Le fichier « {file_name} » ne contient aucune feuille.")
        st.stop()

    configured_sheet = (configuration or {}).get("sheets", {}).get(file_name)
    sheet_index = available_sheets.index(configured_sheet) if configured_sheet in available_sheets else 0
    sheet = st.selectbox(
        f"Feuille de « {file_name} »",
        options=available_sheets,
        index=sheet_index,
        key=f"sheet_{index}",
    )
    selected_sheets[file_name] = sheet
    try:
        frame = read_excel_sheet(content, sheet)
    except (ValueError, OSError, zipfile.BadZipFile, InvalidFileException) as error:
        st.error(f"Impossible de lire la feuille « {sheet} » du fichier « {file_name} » : {error}")
        st.stop()

    frames[file_name] = frame
    with st.expander(f"Aperçu — {file_name} ({len(frame):,} lignes)", expanded=index == 1):
        st.dataframe(frame.head(10), use_container_width=True)
        st.caption(f"{len(frame.columns)} colonne(s) · aperçu des 10 premières lignes")

st.subheader("2. Définir les jointures successives")
configured_base = (configuration or {}).get("base_file")
base_index = file_names.index(configured_base) if configured_base in file_names else 0
base_file = st.selectbox(
    "Fichier de référence",
    options=file_names,
    index=base_index,
    help="Les autres fichiers seront ajoutés un par un au résultat courant.",
)

qualified_frames = {
    name: frame.rename(
        columns={column: qualify_column(name, column) for column in frame.columns}
    )
    for name, frame in frames.items()
}
current_columns = list(qualified_frames[base_file].columns)
if not current_columns:
    st.error(f"Le fichier « {base_file} » ne contient aucune colonne avec un en-tête.")
    st.stop()
configured_joins = {
    join["file"]: join
    for join in (configuration or {}).get("joins", [])
}
join_specs: list[dict[str, str]] = []
configured_order = [
    join["file"]
    for join in (configuration or {}).get("joins", [])
    if join["file"] in file_names and join["file"] != base_file
]
join_file_order = configured_order + [
    name for name in file_names
    if name != base_file and name not in configured_order
]

for step, file_name in enumerate(
    join_file_order,
    start=1,
):
    right_options = list(qualified_frames[file_name].columns)
    if not right_options:
        st.error(f"Le fichier « {file_name} » ne contient aucune colonne avec un en-tête.")
        st.stop()

    configured = configured_joins.get(file_name, {})
    matching_left = next(
        (
            column for column in current_columns
            if any(
                original_column_name(column) == original_column_name(right_column)
                for right_column in right_options
            )
        ),
        current_columns[0],
    )
    left_default = configured.get("left_on")
    if left_default not in current_columns:
        left_default = matching_left
    matching_right = next(
        (
            column for column in right_options
            if original_column_name(column) == original_column_name(left_default)
        ),
        right_options[0],
    )
    right_default = configured.get("right_on")
    if right_default not in right_options:
        right_default = matching_right
    configured_how = configured.get("how", "inner")
    if configured_how not in JOIN_TYPES:
        configured_how = "inner"

    st.markdown(f"**Étape {step} : ajouter « {file_name} » au résultat**")
    left_col, right_col, how_col = st.columns([2, 2, 2])
    left_on = left_col.selectbox(
        "Colonne du résultat actuel",
        options=current_columns,
        index=current_columns.index(left_default),
        format_func=lambda column: (
            f"{column.split(' :: ', maxsplit=1)[0]} — {original_column_name(column)}"
        ),
        key=f"left_key_{step}_{file_name}",
    )
    right_on = right_col.selectbox(
        f"Colonne de « {file_name} »",
        options=right_options,
        index=right_options.index(right_default),
        format_func=original_column_name,
        key=f"right_key_{step}_{file_name}",
    )
    how = how_col.selectbox(
        "Type de jointure",
        options=JOIN_TYPES,
        index=JOIN_TYPES.index(configured_how),
        format_func=lambda value: {
            "inner": "Interne — clés communes",
            "outer": "Externe — toutes les clés",
        }[value],
        key=f"join_type_{step}_{file_name}",
    )
    join_specs.append(
        {"file": file_name, "left_on": left_on, "right_on": right_on, "how": how}
    )
    current_columns.extend(right_options)

try:
    merged_preview = merge_workbooks(frames, base_file, join_specs)
except ValueError as error:
    st.error(f"Vérifiez les clés de jointure : {error}")
    st.stop()

st.subheader("3. Résultat de la jointure")
st.caption(f"Résultat de la fusion : {len(merged_preview):,} ligne(s), {len(merged_preview.columns)} colonne(s).")
st.dataframe(merged_preview.head(10), use_container_width=True)

st.subheader("4. Sélectionner et renommer les colonnes")
st.caption("Cochez les colonnes à conserver et indiquez le nom souhaité dans le CSV.")
configured_columns = {
    column["source"]: column["name"]
    for column in (configuration or {}).get("columns", [])
}
suggested_names = suggested_export_names(list(merged_preview.columns))
column_editor = pd.DataFrame(
    {
        "Exporter": [
            source in configured_columns or configuration is None
            for source in merged_preview.columns
        ],
        "Colonne source": list(merged_preview.columns),
        "Nom dans le CSV": [
            configured_columns.get(source, suggested_name)
            for source, suggested_name in zip(merged_preview.columns, suggested_names)
        ],
    }
)
edited_columns = st.data_editor(
    column_editor,
    hide_index=True,
    use_container_width=True,
    num_rows="fixed",
    disabled=["Colonne source"],
    column_config={
        "Exporter": st.column_config.CheckboxColumn("Exporter"),
        "Colonne source": st.column_config.TextColumn("Colonne source"),
        "Nom dans le CSV": st.column_config.TextColumn("Nom dans le CSV"),
    },
    key="column_selection_editor",
)

selected_columns = [
    (row["Colonne source"], row["Nom dans le CSV"])
    for _, row in edited_columns.iterrows()
    if row["Exporter"]
]
try:
    export_frame = select_and_rename(merged_preview, selected_columns)
except ValueError as error:
    st.warning(str(error))
    st.stop()

st.subheader("5. Exporter le CSV")
st.dataframe(export_frame.head(10), use_container_width=True)
st.download_button(
    "Télécharger le fichier Jointure.csv",
    data=csv_bytes(export_frame),
    file_name="Jointure.csv",
    mime="text/csv",
    type="primary",
)

saved_configuration = make_configuration(
    base_file=base_file,
    sheets=selected_sheets,
    joins=join_specs,
    selected_columns=selected_columns,
)
st.download_button(
    "Télécharger la configuration JSON",
    data=configuration_json(saved_configuration),
    file_name="configuration_fusion.json",
    mime="application/json",
)
