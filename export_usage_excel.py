from __future__ import annotations

import os
import shutil
import sqlite3
import uuid
from pathlib import Path
from typing import Final

import pandas as pd


# =============================================================================
# CONFIGURATION
# =============================================================================
PROJECT_DIR: Final[Path] = Path(__file__).resolve().parent

USAGE_DB_PATH = Path(
    os.environ.get(
        "DASHBOARD_USAGE_DB",
        str(PROJECT_DIR / "data" / "dashboard_usage.sqlite3"),
    )
)

USAGE_EXCEL_PATH = Path(
    os.environ.get(
        "DASHBOARD_USAGE_EXCEL",
        str(PROJECT_DIR / "data" / "dashboard_usage_report.xlsx"),
    )
)

# Ce fichier joue deux rôles :
# 1. sauvegarde de la version précédente du rapport ;
# 2. source historique réintégrée à chaque nouvel export.
USAGE_EXCEL_BACKUP_PATH = Path(
    os.environ.get(
        "DASHBOARD_USAGE_EXCEL_BACKUP",
        str(
            PROJECT_DIR
            / "data"
            / "save"
            / "dashboard_usage_report.xlsx"
        ),
    )
)

RAW_DATA_SHEET_NAME: Final[str] = "Raw Data"

RAW_DATA_COLUMNS: Final[list[str]] = [
    "event_time_utc",
    "user_name",
    "machine_name",
    "dashboard_version",
    "selected_tab",
]

REPORT_SHEET_ORDER: Final[list[str]] = [
    "Global Summary",
    "Daily Usage",
    "Users",
    "Initial Tabs",
    RAW_DATA_SHEET_NAME,
]


# =============================================================================
# GENERIC HELPERS
# =============================================================================
def _same_path(first_path: Path, second_path: Path) -> bool:
    """
    Compare deux chemins sans exiger que les fichiers existent déjà.
    """
    return first_path.resolve() == second_path.resolve()


def _temporary_excel_path(target_path: Path) -> Path:
    """
    Génère un chemin temporaire dans le même dossier que la cible.

    Le fichier temporaire se trouve sur le même volume afin de permettre
    ensuite un remplacement atomique avec os.replace().
    """
    return target_path.with_name(
        f".{target_path.stem}_{uuid.uuid4().hex}.tmp"
        f"{target_path.suffix}"
    )


def _remove_file_safely(path: Path) -> None:
    if not path.exists():
        return

    try:
        path.unlink()
    except OSError:
        pass


def _clean_text_column(series: pd.Series) -> pd.Series:
    """
    Nettoie une colonne texte sans transformer les valeurs absentes en 'nan'.
    """
    return (
        series.astype("string")
        .str.replace("\xa0", " ", regex=False)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .replace(
            {
                "": pd.NA,
                "nan": pd.NA,
                "NaN": pd.NA,
                "None": pd.NA,
                "<NA>": pd.NA,
            }
        )
    )


# =============================================================================
# RAW DATA NORMALIZATION
# =============================================================================
def normalize_raw_data(dataframe: pd.DataFrame | None) -> pd.DataFrame:
    """
    Normalise les données brutes provenant de SQLite ou du rapport sauvegardé.

    Le format de sortie reste identique à celui du rapport existant :
    - event_time_utc
    - user_name
    - machine_name
    - dashboard_version
    - selected_tab
    """
    if dataframe is None or dataframe.empty:
        return pd.DataFrame(columns=RAW_DATA_COLUMNS)

    output = dataframe.copy()
    output.columns = [
        str(column).strip()
        for column in output.columns
    ]

    for column in RAW_DATA_COLUMNS:
        if column not in output.columns:
            output[column] = pd.NA

    output = output[RAW_DATA_COLUMNS].copy()

    output["event_time_utc"] = _clean_text_column(
        output["event_time_utc"]
    )

    for column in [
        "user_name",
        "machine_name",
        "dashboard_version",
        "selected_tab",
    ]:
        output[column] = _clean_text_column(output[column])

    # Une ligne sans date ou sans utilisateur ne peut pas être considérée
    # comme un lancement exploitable.
    output = output.dropna(
        subset=[
            "event_time_utc",
            "user_name",
        ]
    ).copy()

    # Date technique utilisée pour trier et valider les données.
    output["_event_datetime"] = pd.to_datetime(
        output["event_time_utc"],
        errors="coerce",
        utc=True,
    )

    output = output.dropna(
        subset=["_event_datetime"]
    ).copy()

    # Standardisation ISO UTC afin que la déduplication fonctionne également
    # entre les données SQLite et les données relues depuis Excel.
    output["event_time_utc"] = (
        output["_event_datetime"]
        .dt.strftime("%Y-%m-%dT%H:%M:%S%z")
        .str.replace(
            r"(\+0000)$",
            "+00:00",
            regex=True,
        )
    )

    output = (
        output.drop(columns=["_event_datetime"])
        .drop_duplicates(
            subset=RAW_DATA_COLUMNS,
            keep="first",
        )
        .sort_values(
            "event_time_utc",
            ascending=False,
            kind="stable",
        )
        .reset_index(drop=True)
    )

    return output


# =============================================================================
# SQLITE DATA
# =============================================================================
def load_sqlite_raw_data(
    db_path: Path,
) -> pd.DataFrame:
    """
    Charge les lancements présents dans SQLite.
    """
    if not db_path.exists():
        raise FileNotFoundError(
            f"Base SQLite introuvable : {db_path}"
        )

    with sqlite3.connect(
        str(db_path),
        timeout=30,
    ) as connection:
        connection.execute(
            "PRAGMA busy_timeout = 30000"
        )

        table_exists = connection.execute(
            """
            SELECT 1
            FROM sqlite_master
            WHERE
                type = 'table'
                AND name = 'dashboard_usage'
            LIMIT 1
            """
        ).fetchone()

        if table_exists is None:
            raise RuntimeError(
                "La table SQLite 'dashboard_usage' est introuvable."
            )

        raw_data = pd.read_sql_query(
            """
            SELECT
                event_time_utc,
                user_name,
                machine_name,
                dashboard_version,
                selected_tab
            FROM dashboard_usage
            WHERE event_type = 'dashboard_launch'
            ORDER BY event_time_utc DESC
            """,
            connection,
        )

    return normalize_raw_data(raw_data)


# =============================================================================
# BACKUP DATA
# =============================================================================
def load_backup_raw_data(
    backup_path: Path,
) -> pd.DataFrame:
    """
    Charge la feuille 'Raw Data' du rapport sauvegardé.

    Si aucune sauvegarde n'existe, un DataFrame vide est retourné.
    Une sauvegarde existante mais illisible déclenche une erreur afin d'éviter
    de régénérer silencieusement un rapport incomplet.
    """
    if not backup_path.exists():
        return pd.DataFrame(columns=RAW_DATA_COLUMNS)

    try:
        backup_raw_data = pd.read_excel(
            backup_path,
            sheet_name=RAW_DATA_SHEET_NAME,
            engine="openpyxl",
            dtype=object,
        )
    except ValueError as exc:
        raise ValueError(
            f"La feuille '{RAW_DATA_SHEET_NAME}' est absente du fichier "
            f"de sauvegarde : {backup_path}"
        ) from exc
    except PermissionError as exc:
        raise PermissionError(
            "Impossible de lire le rapport de sauvegarde. "
            f"Vérifiez qu'il n'est pas ouvert dans Excel : {backup_path}"
        ) from exc
    except Exception as exc:
        raise RuntimeError(
            f"Impossible de lire le rapport de sauvegarde : {backup_path}"
        ) from exc

    return normalize_raw_data(backup_raw_data)


def merge_raw_usage_data(
    sqlite_raw_data: pd.DataFrame,
    backup_raw_data: pd.DataFrame,
) -> pd.DataFrame:
    """
    Fusionne l'historique sauvegardé avec les données SQLite.

    Les doublons sont supprimés à partir de toutes les colonnes du format
    Raw Data. Cela permet de conserver les anciennes données même si la base
    SQLite est nettoyée, déplacée ou ne contient plus tout l'historique.
    """
    frames = [
        dataframe
        for dataframe in [
            backup_raw_data,
            sqlite_raw_data,
        ]
        if dataframe is not None and not dataframe.empty
    ]

    if not frames:
        return pd.DataFrame(columns=RAW_DATA_COLUMNS)

    combined = pd.concat(
        frames,
        ignore_index=True,
    )

    return normalize_raw_data(combined)


# =============================================================================
# REPORT SUMMARIES
# =============================================================================
def _prepare_summary_data(
    raw_data: pd.DataFrame,
) -> pd.DataFrame:
    """
    Ajoute les colonnes techniques nécessaires aux agrégations.
    """
    prepared = raw_data.copy()

    prepared["_event_datetime"] = pd.to_datetime(
        prepared["event_time_utc"],
        errors="coerce",
        utc=True,
    )

    prepared = prepared.dropna(
        subset=["_event_datetime"]
    ).copy()

    prepared["_usage_date"] = (
        prepared["_event_datetime"]
        .dt.strftime("%Y-%m-%d")
    )

    return prepared


def build_global_summary(
    raw_data: pd.DataFrame,
) -> pd.DataFrame:
    prepared = _prepare_summary_data(raw_data)

    if prepared.empty:
        return pd.DataFrame(
            [
                {
                    "total_launches": 0,
                    "unique_users": 0,
                    "unique_machines": 0,
                    "first_launch_utc": pd.NA,
                    "last_launch_utc": pd.NA,
                }
            ]
        )

    event_dates = prepared["_event_datetime"]

    return pd.DataFrame(
        [
            {
                "total_launches": int(len(prepared)),
                "unique_users": int(
                    prepared["user_name"].nunique(dropna=True)
                ),
                "unique_machines": int(
                    prepared["machine_name"].nunique(dropna=True)
                ),
                "first_launch_utc": event_dates.min().isoformat(),
                "last_launch_utc": event_dates.max().isoformat(),
            }
        ]
    )


def build_daily_summary(
    raw_data: pd.DataFrame,
) -> pd.DataFrame:
    prepared = _prepare_summary_data(raw_data)

    columns = [
        "usage_date",
        "launches",
        "unique_users",
        "unique_machines",
    ]

    if prepared.empty:
        return pd.DataFrame(columns=columns)

    daily_summary = (
        prepared.groupby(
            "_usage_date",
            dropna=False,
        )
        .agg(
            launches=("event_time_utc", "size"),
            unique_users=("user_name", "nunique"),
            unique_machines=("machine_name", "nunique"),
        )
        .reset_index()
        .rename(
            columns={
                "_usage_date": "usage_date",
            }
        )
        .sort_values(
            "usage_date",
            ascending=False,
            kind="stable",
        )
        .reset_index(drop=True)
    )

    daily_summary["launches"] = (
        daily_summary["launches"].astype(int)
    )
    daily_summary["unique_users"] = (
        daily_summary["unique_users"].astype(int)
    )
    daily_summary["unique_machines"] = (
        daily_summary["unique_machines"].astype(int)
    )

    return daily_summary[columns]


def build_user_summary(
    raw_data: pd.DataFrame,
) -> pd.DataFrame:
    prepared = _prepare_summary_data(raw_data)

    columns = [
        "user_name",
        "launches",
        "machines_used",
        "first_launch_utc",
        "last_launch_utc",
    ]

    if prepared.empty:
        return pd.DataFrame(columns=columns)

    user_summary = (
        prepared.groupby(
            "user_name",
            dropna=False,
        )
        .agg(
            launches=("event_time_utc", "size"),
            machines_used=("machine_name", "nunique"),
            first_launch_utc=("_event_datetime", "min"),
            last_launch_utc=("_event_datetime", "max"),
        )
        .reset_index()
    )

    user_summary["first_launch_utc"] = (
        user_summary["first_launch_utc"]
        .map(
            lambda value: (
                pd.Timestamp(value).isoformat()
                if pd.notna(value)
                else pd.NA
            )
        )
    )

    user_summary["last_launch_utc"] = (
        user_summary["last_launch_utc"]
        .map(
            lambda value: (
                pd.Timestamp(value).isoformat()
                if pd.notna(value)
                else pd.NA
            )
        )
    )

    user_summary = (
        user_summary.sort_values(
            ["launches", "user_name"],
            ascending=[False, True],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    user_summary["launches"] = (
        user_summary["launches"].astype(int)
    )
    user_summary["machines_used"] = (
        user_summary["machines_used"].astype(int)
    )

    return user_summary[columns]


def build_tab_summary(
    raw_data: pd.DataFrame,
) -> pd.DataFrame:
    prepared = _prepare_summary_data(raw_data)

    columns = [
        "selected_tab",
        "launches",
        "unique_users",
    ]

    if prepared.empty:
        return pd.DataFrame(columns=columns)

    # Conserve les lancements historiques pour lesquels l'onglet initial
    # n'était pas renseigné.
    prepared["selected_tab"] = (
        prepared["selected_tab"]
        .fillna("(Not recorded)")
    )

    tab_summary = (
        prepared.groupby(
            "selected_tab",
            dropna=False,
        )
        .agg(
            launches=("event_time_utc", "size"),
            unique_users=("user_name", "nunique"),
        )
        .reset_index()
        .sort_values(
            ["launches", "selected_tab"],
            ascending=[False, True],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    tab_summary["launches"] = (
        tab_summary["launches"].astype(int)
    )
    tab_summary["unique_users"] = (
        tab_summary["unique_users"].astype(int)
    )

    return tab_summary[columns]


def build_report_dataframes(
    raw_data: pd.DataFrame,
) -> dict[str, pd.DataFrame]:
    """
    Recalcule toutes les feuilles à partir des données fusionnées.
    """
    return {
        "Global Summary": build_global_summary(raw_data),
        "Daily Usage": build_daily_summary(raw_data),
        "Users": build_user_summary(raw_data),
        "Initial Tabs": build_tab_summary(raw_data),
        RAW_DATA_SHEET_NAME: raw_data[RAW_DATA_COLUMNS].copy(),
    }


# =============================================================================
# EXCEL OUTPUT
# =============================================================================
def _format_excel_workbook(
    writer: pd.ExcelWriter,
) -> None:
    """
    Applique une mise en forme homogène à toutes les feuilles.
    """
    for worksheet in writer.book.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for column_cells in worksheet.columns:
            max_length = max(
                (
                    len(str(cell.value))
                    if cell.value is not None
                    else 0
                )
                for cell in column_cells
            )

            column_letter = column_cells[0].column_letter

            worksheet.column_dimensions[
                column_letter
            ].width = min(
                max(max_length + 2, 12),
                45,
            )


def write_usage_workbook(
    dataframes: dict[str, pd.DataFrame],
    output_path: Path,
) -> None:
    """
    Écrit toutes les feuilles du rapport Excel.
    """
    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with pd.ExcelWriter(
        output_path,
        engine="openpyxl",
    ) as writer:
        for sheet_name in REPORT_SHEET_ORDER:
            dataframe = dataframes.get(
                sheet_name,
                pd.DataFrame(),
            )

            dataframe.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
            )

        _format_excel_workbook(writer)


# =============================================================================
# BACKUP
# =============================================================================
def backup_previous_report(
    source_path: Path,
    backup_path: Path,
) -> bool:
    """
    Copie le rapport principal existant dans data/save.

    Cette sauvegarde devient la source historique du prochain export.
    """
    if not source_path.exists():
        return False

    if _same_path(source_path, backup_path):
        raise ValueError(
            "Le chemin du rapport principal et celui de la sauvegarde "
            "doivent être différents."
        )

    backup_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_backup_path = _temporary_excel_path(
        backup_path
    )

    try:
        shutil.copy2(
            source_path,
            temporary_backup_path,
        )

        os.replace(
            temporary_backup_path,
            backup_path,
        )

    except PermissionError as exc:
        raise PermissionError(
            "Impossible de mettre à jour la sauvegarde Excel. "
            "Vérifiez que le fichier n'est pas ouvert : "
            f"{backup_path}"
        ) from exc

    finally:
        _remove_file_safely(
            temporary_backup_path
        )

    return True


# =============================================================================
# EXPORT
# =============================================================================
def export_usage_to_excel(
    db_path: Path = USAGE_DB_PATH,
    excel_path: Path = USAGE_EXCEL_PATH,
    backup_path: Path = USAGE_EXCEL_BACKUP_PATH,
) -> Path:
    """
    Régénère le rapport en intégrant systématiquement les données historiques
    présentes dans data/save/dashboard_usage_report.xlsx.

    Déroulement :
    1. lecture de SQLite ;
    2. lecture de la feuille Raw Data du fichier de sauvegarde ;
    3. fusion et déduplication des deux sources ;
    4. recalcul de toutes les feuilles de synthèse ;
    5. génération du nouveau rapport dans un fichier temporaire ;
    6. sauvegarde de l'ancien rapport principal ;
    7. publication atomique du nouveau rapport.
    """
    db_path = Path(db_path)
    excel_path = Path(excel_path)
    backup_path = Path(backup_path)

    if not db_path.exists():
        raise FileNotFoundError(
            f"Base SQLite introuvable : {db_path}"
        )

    if _same_path(excel_path, backup_path):
        raise ValueError(
            "Le rapport principal et sa sauvegarde ne peuvent pas "
            "utiliser le même chemin."
        )

    excel_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )
    backup_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    # Données actuellement présentes dans SQLite.
    sqlite_raw_data = load_sqlite_raw_data(
        db_path
    )

    # Historique présent dans la sauvegarde précédente.
    backup_raw_data = load_backup_raw_data(
        backup_path
    )

    # La sauvegarde est intégrée avant chaque nouvelle génération.
    merged_raw_data = merge_raw_usage_data(
        sqlite_raw_data=sqlite_raw_data,
        backup_raw_data=backup_raw_data,
    )

    report_dataframes = build_report_dataframes(
        merged_raw_data
    )

    temporary_excel_path = _temporary_excel_path(
        excel_path
    )

    try:
        # Génération complète avant modification des fichiers publiés.
        write_usage_workbook(
            report_dataframes,
            temporary_excel_path,
        )

        # L'ancien rapport principal devient la nouvelle sauvegarde.
        # Comme l'ancien rapport contient déjà l'historique fusionné,
        # cet historique sera de nouveau disponible au prochain export.
        backup_previous_report(
            source_path=excel_path,
            backup_path=backup_path,
        )

        try:
            os.replace(
                temporary_excel_path,
                excel_path,
            )
        except PermissionError as exc:
            raise PermissionError(
                "Impossible de remplacer le rapport Excel principal. "
                "Vérifiez que le fichier n'est pas ouvert : "
                f"{excel_path}"
            ) from exc

    finally:
        _remove_file_safely(
            temporary_excel_path
        )

    return excel_path


# =============================================================================
# ENTRY POINT
# =============================================================================
def main() -> None:
    backup_existed = USAGE_EXCEL_BACKUP_PATH.exists()

    try:
        backup_rows = len(
            load_backup_raw_data(
                USAGE_EXCEL_BACKUP_PATH
            )
        )

        output_path = export_usage_to_excel()

        final_rows = len(
            pd.read_excel(
                output_path,
                sheet_name=RAW_DATA_SHEET_NAME,
                engine="openpyxl",
            )
        )

    except Exception as exc:
        print(f"Export impossible : {exc}")
        raise SystemExit(1) from exc

    print(f"Export Excel créé : {output_path}")
    print(f"Lignes historiques intégrées : {backup_rows}")
    print(f"Nombre total de lancements exportés : {final_rows}")

    if backup_existed:
        print(
            "Sauvegarde précédente utilisée comme source historique : "
            f"{USAGE_EXCEL_BACKUP_PATH}"
        )
    else:
        print(
            "Aucune sauvegarde historique n'existait avant cet export."
        )


if __name__ == "__main__":
    main()
