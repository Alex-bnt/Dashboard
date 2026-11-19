from __future__ import annotations

import html
import io
import os
import re
import time
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
import urllib3
import xml.etree.ElementTree as ET

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

ISSUER_DATA_DIR = Path(
    os.environ.get(
        "ISSUER_DATA_DIR",
        str(PROJECT_DIR / "data" / "Issuer"),
    )
).resolve()

ESG_DATA_DIR = Path(
    os.environ.get(
        "ESG_DATA_DIR",
        str(PROJECT_DIR / "data" / "ESG"),
    )
).resolve()

ISSUER_API_URL = os.environ.get(
    "ISSUER_API_URL",
    "https://master-data.intramundi.com/hubref/api/legal-entities",
)

PTF_API_URL = os.environ.get(
    "PTF_API_URL",
    "https://master-data.intramundi.com/hubref/api/portfolio-inventories/v1",
)


def _api_auth() -> tuple[str, str] | None:
    """
    Retourne les identifiants Basic Auth saisis pour la session courante.

    Les identifiants ne sont ni écrits sur disque ni ajoutés aux variables
    d'environnement. Ils restent uniquement dans la session Streamlit.
    """
    username = _clean(
        st.session_state.get(
            "issuer_api_username",
            "",
        )
    )
    password = str(
        st.session_state.get(
            "issuer_api_password",
            "",
        )
        or ""
    )

    if not username or not password:
        return None

    return username, password


def _clean(value: Any) -> str:
    if value is None:
        return ""

    if isinstance(value, dict):
        for key in (
            "name",
            "value",
            "code",
            "label",
            "source",
            "text",
        ):
            if key in value and value[key] is not None:
                cleaned = _clean(value[key])
                if cleaned:
                    return cleaned
        return ""

    if isinstance(value, list):
        values = [_clean(item) for item in value]
        return ", ".join(item for item in values if item)

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = re.sub(
        r"\s+",
        " ",
        str(value).replace("\xa0", " ").strip(),
    )

    return "" if text.casefold() in {
        "nan",
        "none",
        "nat",
        "<na>",
    } else text


def _walk(value: Any):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from _walk(child)
    elif isinstance(value, list):
        for child in value:
            yield from _walk(child)


def _as_list(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, list):
        return [item for item in value if isinstance(item, dict)]

    if isinstance(value, dict):
        for key in (
            "position",
            "positions",
            "classif",
            "classifs",
            "id",
            "ids",
        ):
            nested = next(
                (
                    child
                    for child_key, child in value.items()
                    if re.sub(
                        r"[^a-z0-9]+",
                        "",
                        str(child_key).casefold(),
                    )
                    == key
                ),
                None,
            )

            if isinstance(nested, list):
                return [
                    item
                    for item in nested
                    if isinstance(item, dict)
                ]

            if isinstance(nested, dict):
                return [nested]

        return [value]

    return []


def _xml_to_value(element: ET.Element) -> Any:
    """Convert the namespace-qualified XML API response to nested values."""
    children = list(element)

    if not children:
        return _clean(element.text)

    values: dict[str, Any] = {}

    for child in children:
        key = str(child.tag).rsplit("}", 1)[-1]
        value = _xml_to_value(child)

        if key in values:
            if not isinstance(values[key], list):
                values[key] = [values[key]]
            values[key].append(value)
        else:
            values[key] = value

    return values


def _request_json(
    url: str,
    params: dict[str, Any],
    auth: tuple[str, str] | None = None,
    *,
    wait_for_positions: bool = False,
) -> Any:
    request_params = {
        key: value
        for key, value in params.items()
        if value is not None
    }
    read_timeout = int(
        os.environ.get(
            "ISSUER_API_READ_TIMEOUT",
            "180",
        )
    )
    attempts = max(
        1,
        int(
            os.environ.get(
                "PTF_API_POLL_ATTEMPTS",
                "5",
            )
        ) if wait_for_positions else 1,
    )
    delay_seconds = max(
        0.5,
        float(
            os.environ.get(
                "PTF_API_POLL_DELAY_SECONDS",
                "2",
            )
        ),
    )

    def parse_xml(content: bytes) -> dict[str, Any]:
        try:
            root = ET.fromstring(content)
        except ET.ParseError as exc:
            raise ValueError(
                "Issuer API returned invalid XML."
            ) from exc

        root_key = str(root.tag).rsplit("}", 1)[-1]
        return {root_key: _xml_to_value(root)}

    def contains_complete_issuer_position(value: Any) -> bool:
        if isinstance(value, dict):
            security = next(
                (
                    child
                    for current_key, child in value.items()
                    if re.sub(
                        r"[^a-z0-9]+",
                        "",
                        str(current_key).casefold(),
                    ) == "security"
                ),
                None,
            )

            securities = (
                security
                if isinstance(security, list)
                else [security]
            )

            for security_item in securities:
                if not isinstance(security_item, dict):
                    continue

                issuer = next(
                    (
                        child
                        for current_key, child in security_item.items()
                        if re.sub(
                            r"[^a-z0-9]+",
                            "",
                            str(current_key).casefold(),
                        ) == "issuer"
                    ),
                    None,
                )

                issuers = (
                    issuer
                    if isinstance(issuer, list)
                    else [issuer]
                )

                for issuer_item in issuers:
                    if not isinstance(issuer_item, dict):
                        continue

                    issuer_id = next(
                        (
                            child
                            for current_key, child in issuer_item.items()
                            if re.sub(
                                r"[^a-z0-9]+",
                                "",
                                str(current_key).casefold(),
                            ) == "id"
                        ),
                        None,
                    )

                    ids = (
                        issuer_id
                        if isinstance(issuer_id, list)
                        else [issuer_id]
                    )

                    if any(
                        isinstance(identifier, dict)
                        and _clean(
                            next(
                                (
                                    child
                                    for current_key, child
                                    in identifier.items()
                                    if re.sub(
                                        r"[^a-z0-9]+",
                                        "",
                                        str(current_key).casefold(),
                                    ) == "code"
                                ),
                                "",
                            )
                        )
                        for identifier in ids
                    ):
                        return True

            return any(
                contains_complete_issuer_position(child)
                for child in value.values()
            )

        if isinstance(value, list):
            return any(
                contains_complete_issuer_position(child)
                for child in value
            )

        return False

    last_payload: Any = None

    for attempt in range(attempts):
        response = requests.get(
            url,
            params=request_params,
            auth=auth or _api_auth(),
            headers={
                "Accept": "application/json, application/xml, text/xml",
                "User-Agent": "AlphaFixedIncomeDashboard/PTFEngagement",
                "Cache-Control": "no-cache",
            },
            verify=False,
            timeout=(10, read_timeout),
        )

        if response.status_code in {401, 403}:
            raise PermissionError("Authentication required")

        response.raise_for_status()

        response_content = response.content.lstrip(
            b"\xef\xbb\xbf \t\r\n"
        )
        content_type = response.headers.get(
            "Content-Type",
            "",
        ).casefold()

        if not response_content:
            payload: Any = {}
        elif "xml" in content_type or response_content.startswith(b"<"):
            payload = parse_xml(response_content)
        else:
            try:
                payload = response.json()
            except (requests.exceptions.JSONDecodeError, ValueError):
                payload = parse_xml(response_content)

        if not isinstance(payload, (dict, list)):
            raise ValueError("Issuer API returned an unsupported payload.")

        last_payload = payload

        if (
            not wait_for_positions
            or contains_complete_issuer_position(payload)
            or attempt >= attempts - 1
        ):
            return payload

        time.sleep(delay_seconds)

    return last_payload if last_payload is not None else {}


@st.cache_data(show_spinner=False, ttl=3600)
def load_issuer_catalog(
    path: str,
    mtime: float,
) -> pd.DataFrame:
    del mtime

    source = Path(path)
    last_error: Exception | None = None

    for encoding in ("utf-8-sig", "cp1252", "latin1"):
        try:
            raw = pd.read_csv(
                source,
                header=None,
                dtype=str,
                encoding=encoding,
                sep=None,
                engine="python",
                on_bad_lines="skip",
            )
            break
        except UnicodeDecodeError as exc:
            last_error = exc
    else:
        raise last_error or ValueError(
            "Unable to read issuer CSV."
        )

    if raw.shape[1] < 5:
        raise ValueError(
            "The issuer CSV must contain at least five columns."
        )

    output = pd.DataFrame(
        {
            "Issuer": raw.iloc[:, 0].map(_clean),
            "Issuer ID": raw.iloc[:, 4].map(_clean),
        }
    )

    output = output[
        (output["Issuer"] != "")
        & (output["Issuer ID"] != "")
    ]

    if (
        not output.empty
        and output.iloc[0]["Issuer"].casefold()
        in {"issuer", "issuer name", "name"}
    ):
        output = output.iloc[1:]

    return (
        output.drop_duplicates("Issuer ID")
        .sort_values(
            "Issuer",
            key=lambda values: values.str.casefold(),
        )
        .reset_index(drop=True)
    )


def _latest_file(
    directory: Path,
    extensions: set[str],
) -> Path | None:
    if not directory.exists():
        return None

    files = [
        path
        for path in directory.iterdir()
        if (
            path.is_file()
            and path.suffix.casefold() in extensions
            and not path.name.startswith("~$")
        )
    ]

    return (
        max(files, key=lambda path: path.stat().st_mtime)
        if files
        else None
    )


def _issuer_file() -> Path | None:
    return _latest_file(ISSUER_DATA_DIR, {".csv"})


@st.cache_data(show_spinner=False, ttl=900)
def fetch_issuer(
    issuer_id: str,
    cache_version: str = "xml-cursor-v7",
) -> dict[str, Any]:
    del cache_version

    clean_issuer_id = _clean(issuer_id)

    if not clean_issuer_id:
        raise ValueError("Issuer code is required.")

    payload = _request_json(
        ISSUER_API_URL,
        {
            "id.code": clean_issuer_id,
            "id.codScheme": "DECALOG_ISSR_COD",
            "bloc": "all",
        },
    )

    if isinstance(payload, list):
        return {"legalEntity": payload}

    return payload if isinstance(payload, dict) else {}


def _entity(payload: Any) -> dict[str, Any]:
    """Extract the legal entity from JSON/XML payloads and cursor envelopes."""
    def normalize_key(value: Any) -> str:
        return re.sub(
            r"[^a-z0-9]+",
            "",
            str(value).casefold(),
        )

    def is_entity(value: dict[str, Any]) -> bool:
        keys = {
            normalize_key(key)
            for key in value
        }
        return (
            "name" in keys
            and (
                "id" in keys
                or "moreids" in keys
                or "shortname" in keys
            )
        )

    def entity_score(value: dict[str, Any]) -> int:
        keys = {
            normalize_key(key)
            for key in value
        }
        return sum(
            key in keys
            for key in {
                "id",
                "name",
                "shortname",
                "moreids",
                "ratings",
                "sectors",
                "addresses",
                "financialinfos",
                "partyroles",
            }
        )

    candidates: list[dict[str, Any]] = []
    visited: set[int] = set()

    def collect(value: Any) -> None:
        if isinstance(value, list):
            for item in value:
                collect(item)
            return

        if not isinstance(value, dict):
            return

        value_id = id(value)
        if value_id in visited:
            return
        visited.add(value_id)

        if is_entity(value):
            candidates.append(value)

        for key, child in value.items():
            normalized_key = normalize_key(key)

            if normalized_key in {
                "legalentity",
                "entities",
            }:
                if isinstance(child, dict):
                    collect(child)
                elif isinstance(child, list):
                    for item in child:
                        collect(item)
            else:
                collect(child)

    collect(payload)

    if candidates:
        return max(
            candidates,
            key=entity_score,
        )

    return {}


def _nested_value(value: Any, *keys: str) -> Any:
    """Read nested API fields while tolerating repeated XML collections."""
    if not keys:
        return value

    wanted = re.sub(
        r"[^a-z0-9]+",
        "",
        str(keys[0]).casefold(),
    )

    if isinstance(value, dict):
        for current_key, current_value in value.items():
            normalized_key = re.sub(
                r"[^a-z0-9]+",
                "",
                str(current_key).casefold(),
            )

            if normalized_key == wanted:
                return _nested_value(
                    current_value,
                    *keys[1:],
                )

        values: list[Any] = []
        for child in value.values():
            nested = _nested_value(child, *keys)
            if nested is None or nested == "":
                continue
            if isinstance(nested, list):
                values.extend(nested)
            else:
                values.append(nested)

        return values or None

    if isinstance(value, list):
        values: list[Any] = []
        for item in value:
            nested = _nested_value(item, *keys)
            if nested is None or nested == "":
                continue
            if isinstance(nested, list):
                values.extend(nested)
            else:
                values.append(nested)
        return values or None

    return None


def _issuer_local_names(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "localNames", "localName")
    return pd.DataFrame([
        {
            "Language": _clean(item.get("lang")),
            "Name": _clean(item.get("name")),
        }
        for item in _as_list(values)
        if _clean(item.get("name"))
    ])


def _issuer_classifications(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "classifs", "classif")
    return pd.DataFrame([
        {
            "Type": _clean(item.get("type")),
            "Code": _clean(item.get("code")),
        }
        for item in _as_list(values)
    ])


def _issuer_financials(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "financialInfos", "financialInfo")
    return pd.DataFrame([
        {
            "Debt outstanding": pd.to_numeric(
                item.get("debtAmtOutstanding"), errors="coerce"
            ),
            "Issuer debt": pd.to_numeric(
                item.get("debtAmtOutstandingIssuer"), errors="coerce"
            ),
            "Issuer + subsidiaries debt": pd.to_numeric(
                item.get("debtAmtOutstandingIssuerAndSubs"), errors="coerce"
            ),
            "Currency": _clean(item.get("debtAmtOutstandingCcy")),
        }
        for item in _as_list(values)
    ])


def _issuer_contacts(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "moreContactInfos", "contactInfo")
    return pd.DataFrame([
        {"Website": _clean(item.get("website"))}
        for item in _as_list(values)
        if _clean(item.get("website"))
    ])


def _issuer_roles(entity: dict[str, Any]) -> pd.DataFrame:
    rows: list[dict[str, str]] = []
    party_roles = entity.get("partyRoles")

    if not isinstance(party_roles, dict):
        return pd.DataFrame()

    for role_name, role_value in party_roles.items():
        if not isinstance(role_value, dict):
            role_value = {"role": role_value}

        role_label = _clean(role_value.get("role")) or _clean(role_name)
        related_ids = _nested_value(
            role_value,
            "relations",
            "partyLink",
            "moreIds",
            "id",
        )
        related_id_rows = _as_list(related_ids)

        if related_id_rows:
            for related_id in related_id_rows:
                rows.append(
                    {
                        "Role": role_label,
                        "Related code": _clean(related_id.get("code")),
                        "Scheme": _clean(related_id.get("codScheme")),
                    }
                )
        else:
            rows.append(
                {
                    "Role": role_label,
                    "Related code": "",
                    "Scheme": "",
                }
            )

    return pd.DataFrame(
        rows,
        columns=["Role", "Related code", "Scheme"],
    )


def _issuer_parent(entity: dict[str, Any]) -> pd.DataFrame:
    parent = entity.get("ultimateParent")

    if not isinstance(parent, dict):
        return pd.DataFrame()

    return pd.DataFrame([
        {
            "Name": _clean(parent.get("name")),
            "Short name": _clean(parent.get("shortName")),
            "Code": _clean(_nested_value(parent, "id", "code")),
            "Scheme": _clean(_nested_value(parent, "id", "codScheme")),
            "Risk country": _clean(parent.get("riskCtry")),
            "Incorporation country": _clean(parent.get("incorporationCtry")),
            "Tax country": _clean(parent.get("taxCtry")),
        }
    ])


def _issuer_ids(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "moreIds", "id")

    rows = [
        {
            "Scheme": _clean(item.get("codScheme")),
            "Code": _clean(item.get("code")),
            "Source": _clean(item.get("source")),
            "Prefix": _clean(item.get("prefix")),
            "Suffix": _clean(item.get("suffix")),
        }
        for item in _as_list(values)
    ]

    return pd.DataFrame(
        rows,
        columns=["Scheme", "Code", "Source", "Prefix", "Suffix"],
    )


def _issuer_traceability(entity: dict[str, Any]) -> pd.DataFrame:
    return pd.DataFrame([
        {
            "As-at date": _clean(entity.get("asAtDate")),
            "Created": _clean(entity.get("creationDateTime")),
            "Updated": _clean(entity.get("updateDateTime")),
            "Status changed": _clean(entity.get("statusDateTime")),
            "Created by": _clean(entity.get("createdBy")),
            "Modified by": _clean(entity.get("modifiedBy")),
        }
    ])


def _issuer_ratings(entity: dict[str, Any]) -> pd.DataFrame:
    """Extract all rating observations, including XML-derived A+ values."""
    rating_nodes: list[dict[str, Any]] = []
    seen_nodes: set[int] = set()

    for node in _walk(entity):
        if not isinstance(node, dict):
            continue

        normalized_keys = {
            re.sub(r"[^a-z0-9]+", "", str(key).casefold())
            for key in node
        }

        if not normalized_keys.intersection(
            {
                "ratingvalue",
                "ratingclass",
                "ratingtype",
                "ratingsource",
                "sourceid",
            }
        ):
            continue

        if id(node) in seen_nodes:
            continue

        seen_nodes.add(id(node))
        rating_nodes.append(node)

    rows: list[dict[str, Any]] = []

    for item in rating_nodes:
        source_id = item.get("sourceId") or {}
        if not isinstance(source_id, dict):
            source_id = {}

        rows.append(
            {
                "Source": _clean(
                    item.get("ratingSource")
                    or source_id.get("source")
                ),
                "Source code": _clean(source_id.get("code")),
                "Name": _clean(item.get("name")),
                "Type": _clean(item.get("ratingType")),
                "Class": _clean(item.get("ratingClass")),
                "Rating": _clean(
                    item.get("ratingValue")
                    or item.get("value")
                ),
                "Outlook": _clean(item.get("outlook")),
                "Score": pd.to_numeric(
                    item.get("score"),
                    errors="coerce",
                ),
                "Status": _clean(item.get("status")),
                "Date": _clean(
                    item.get("ratingDate")
                    or item.get("date")
                ),
                "Created": _clean(item.get("creationDateTime")),
                "Updated": _clean(item.get("updateDateTime")),
                "Created by": _clean(item.get("createdBy")),
                "Modified by": _clean(item.get("modifiedBy")),
            }
        )

    return pd.DataFrame(
        rows,
        columns=[
            "Source",
            "Source code",
            "Name",
            "Type",
            "Class",
            "Rating",
            "Outlook",
            "Score",
            "Status",
            "Date",
            "Created",
            "Updated",
            "Created by",
            "Modified by",
        ],
    )


def _issuer_sectors(entity: dict[str, Any]) -> pd.DataFrame:
    values = _nested_value(entity, "sectors", "sector")

    rows = [
        {
            "Sector": _clean(item.get("name")),
            "Type": _clean(item.get("type")),
            "Code": _clean(item.get("code")),
            "Created": _clean(item.get("creationDateTime")),
            "Updated": _clean(item.get("updateDateTime")),
            "Created by": _clean(item.get("createdBy")),
            "Modified by": _clean(item.get("modifiedBy")),
        }
        for item in _as_list(values)
    ]

    return pd.DataFrame(
        rows,
        columns=[
            "Sector",
            "Type",
            "Code",
            "Created",
            "Updated",
            "Created by",
            "Modified by",
        ],
    )


def _country_flag_emoji(country: Any) -> str:
    code = _clean(country).upper()

    if len(code) != 2 or not code.isalpha():
        return ""

    return "".join(
        chr(127397 + ord(letter))
        for letter in code
    )


def _issuer_credit_rating(entity: dict[str, Any]) -> str:
    ratings = _issuer_ratings(entity)

    if ratings.empty or "Rating" not in ratings.columns:
        return "—"

    preferred_types = (
        "PFI_MEDIAN_ISSUER_LTF",
        "FITCH_ISSUER_LT",
        "SP_ISSUER_PFI_LT",
        "MOODYS_ISSUER_PFI_LT",
        "SP_ISSUER_LTL",
        "MOODYS_ISSUER_LTL",
    )

    for rating_type in preferred_types:
        matches = ratings[
            ratings["Type"].astype(str).str.upper().eq(rating_type)
        ]
        if not matches.empty:
            value = _clean(matches.iloc[-1].get("Rating"))
            if value and value.upper() != "NR":
                return value

    for value in ratings["Rating"]:
        value = _clean(value)
        if value and value.upper() != "NR":
            return value

    return "—"


def _show_kpis(values: list[tuple[str, Any]]) -> None:
    content = "<div class='ia-kpis'>"

    for label, value in values:
        content += (
            "<div class='ia-kpi'>"
            f"<span>{_clean(label)}</span>"
            f"<b>{_clean(value) or '—'}</b>"
            "</div>"
        )

    content += "</div>"
    st.markdown(content, unsafe_allow_html=True)


def _issuer_analysis() -> None:
    st.markdown(
        """
<div class="ia-hero">
  <div class="ia-title">Issuer Analysis</div>
  <div class="ia-sub">
    Master Data, identifiers, ratings, ESG, sectors, addresses, financials and relationships.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    source = _issuer_file()

    if source is None:
        st.warning(f"No issuer CSV found in {ISSUER_DATA_DIR}.")
        return

    catalog = load_issuer_catalog(str(source), source.stat().st_mtime)
    if catalog.empty:
        st.warning("The issuer catalogue is empty.")
        return

    labels = [
        f"{row['Issuer']} — {row['Issuer ID']}"
        for _, row in catalog.iterrows()
    ]

    selected = st.selectbox(
        "Search issuer",
        ["— Select an issuer —", *labels],
        key="issuer_analysis_selection",
    )

    if selected == "— Select an issuer —":
        st.info("Select an issuer to load its Master Data.")
        return

    issuer_id = selected.rsplit(" — ", 1)[-1].strip()

    with st.spinner("Retrieving issuer Master Data…"):
        try:
            raw_payload = fetch_issuer(issuer_id)
            entity = _entity(raw_payload)
        except PermissionError:
            st.error("The issuer API requires authentication.")
            return
        except Exception as exc:
            st.error(f"Unable to load issuer data: {exc}")
            return

    if not entity:
        st.warning(
            "The API returned no legalEntity data for the selected issuer."
        )
        return

    name = _clean(entity.get("name")) or selected.split(" — ", 1)[0]
    entity_type = entity.get("type") if isinstance(entity.get("type"), dict) else {}
    entity_subtype = entity.get("subtype") if isinstance(entity.get("subtype"), dict) else {}

    risk_country = _clean(entity.get("riskCtry"))
    risk_country_display = (
        f"{_country_flag_emoji(risk_country)} {risk_country}".strip()
        if risk_country
        else "—"
    )

    _show_kpis([
        ("Issuer ID", issuer_id),
        ("Legal name", name),
        ("Issuer type", entity_type.get("name")),
        ("Risk country", risk_country_display),
        ("Credit Rating", _issuer_credit_rating(entity)),
        ("Listed", entity.get("publiclyListed")),
        ("Monitored", entity.get("monitored")),
    ])

    overview_tab, credit_tab, esg_tab, climate_tab = st.tabs(
        ["Overview", "Credit & ratings", "ESG", "Climate"]
    )

    with overview_tab:
        left, right = st.columns([1.25, 1], gap="medium")

        with left:
            st.markdown("<div class='ia-section'>Identity and geography</div>", unsafe_allow_html=True)
            info = {
                "Legal name": entity.get("name"),
                "Short name": entity.get("shortName"),
                "Brand name": entity.get("brandName"),
                "Business name": entity.get("businessName"),
                "Previous legal name": entity.get("prevLegalName"),
                "Acronym": entity.get("acronym"),
                "Legal form": entity.get("legalForm"),
                "Legal form code": entity.get("legalFormCode"),
                "Entity type": entity_type.get("name"),
                "Entity type code": entity_type.get("code"),
                "Entity subtype": entity_subtype.get("name"),
                "Entity subtype code": entity_subtype.get("code"),
                "Risk country": entity.get("riskCtry"),
                "Incorporation country": entity.get("incorporationCtry"),
                "Tax country": entity.get("taxCtry"),
                "Registered country": entity.get("registeredCtry"),
                "Publicly listed": entity.get("publiclyListed"),
                "Ultimate entity": entity.get("ultimate"),
                "Monitored": entity.get("monitored"),
            }
            st.dataframe(
                pd.DataFrame(list(info.items()), columns=["Field", "Value"]),
                use_container_width=True,
                hide_index=True,
            )

        with right:
            st.markdown("<div class='ia-section'>Issuer identifiers</div>", unsafe_allow_html=True)
            identifiers = _issuer_ids(entity)
            if identifiers.empty:
                st.info("No alternative identifier was returned.")
            else:
                st.dataframe(identifiers, use_container_width=True, hide_index=True)

            st.markdown("<div class='ia-section'>Names and contact</div>", unsafe_allow_html=True)
            local_names = _issuer_local_names(entity)
            contacts = _issuer_contacts(entity)
            if not local_names.empty:
                st.dataframe(local_names, use_container_width=True, hide_index=True)
            if not contacts.empty:
                st.dataframe(contacts, use_container_width=True, hide_index=True)
            else:
                st.info("No website or contact information was returned.")

            st.markdown("<div class='ia-section'>Traceability</div>", unsafe_allow_html=True)
            st.dataframe(
                _issuer_traceability(entity),
                use_container_width=True,
                hide_index=True,
            )

    with credit_tab:
        ratings = _issuer_ratings(entity)
        credit_ratings = ratings[
            ~ratings["Source"].astype(str).str.upper().eq("ESG")
        ].copy() if not ratings.empty else pd.DataFrame()

        st.markdown("<div class='ia-section'>Credit ratings</div>", unsafe_allow_html=True)
        if credit_ratings.empty:
            st.info("No credit rating data was returned by the API.")
        else:
            credit_ratings["Rating date"] = pd.to_datetime(
                credit_ratings["Date"],
                errors="coerce",
            )
            latest_credit = (
                credit_ratings
                .sort_values("Rating date", kind="stable")
                .drop_duplicates("Source", keep="last")
            )
            st.dataframe(
                latest_credit[
                    ["Name", "Rating", "Outlook"]
                ],
                use_container_width=True,
                hide_index=True,
            )

        st.markdown("<div class='ia-section'>Sectors and classifications</div>", unsafe_allow_html=True)
        sectors = _issuer_sectors(entity)
        classifications = _issuer_classifications(entity)
        sector_column, classification_column = st.columns(2)
        with sector_column:
            if sectors.empty:
                st.info("No sector data was returned.")
            else:
                st.dataframe(sectors, use_container_width=True, hide_index=True)
        with classification_column:
            if classifications.empty:
                st.info("No classification data was returned.")
            else:
                st.dataframe(classifications, use_container_width=True, hide_index=True)

    with esg_tab:
        st.markdown(
            """
<div class="ia-esg-hero">
  <div class="ia-esg-kicker">ESG PROFILE</div>
  <div class="ia-esg-title">Sustainability signals at a glance</div>
  <div class="ia-esg-copy">Latest environmental, social and governance observations, grouped for quick reading.</div>
</div>
""",
            unsafe_allow_html=True,
        )

        esg_ratings = ratings[
            ratings.apply(
                lambda row: any(
                    token in " ".join(str(value) for value in row.tolist()).casefold()
                    for token in ("esg", "sustain", "environment", "social", "governance")
                ),
                axis=1,
            )
        ].copy() if not ratings.empty else pd.DataFrame()

        if esg_ratings.empty:
            st.info("No dedicated ESG rating rows were returned.")
        else:
            esg_ratings["Score"] = pd.to_numeric(
                esg_ratings["Score"],
                errors="coerce",
            )
            esg_ratings["Pillar"] = (
                esg_ratings["Name"].astype(str)
                .str.extract(r"^\s*([ESG])(?:\s|[-_:])", expand=False)
                .map({
                    "E": "Environment",
                    "S": "Social",
                    "G": "Governance",
                })
                .fillna("Other")
            )
            esg_ratings["_date"] = pd.to_datetime(
                esg_ratings["Date"],
                errors="coerce",
                dayfirst=True,
            )
            latest_esg = (
                esg_ratings.sort_values("_date", kind="stable")
                .drop_duplicates("Name", keep="last")
            )

            score_data = latest_esg.dropna(
                subset=["Score"]
            ).sort_values("Score", ascending=True, kind="stable")

            if not score_data.empty:
                score_data["Score label"] = score_data["Score"].map(
                    lambda value: f"{float(value):g}"
                )
                figure = px.bar(
                    score_data,
                    x="Score",
                    y="Name",
                    color="Pillar",
                    orientation="h",
                    text="Score label",
                    color_discrete_map={
                        "Environment": "#33C481",
                        "Social": "#38C2FF",
                        "Governance": "#A78BFA",
                        "Other": "#94A3B8",
                    },
                )
                figure.update_traces(
                    textposition="outside",
                    cliponaxis=False,
                    customdata=score_data[["Rating"]],
                    hovertemplate=(
                        "%{y}<br>Score: %{x}<br>"
                        "Rating: %{customdata[0]}<extra></extra>"
                    ),
                )
                figure.update_layout(
                    title="Latest ESG scores by pillar",
                    height=max(320, 110 + 38 * len(score_data)),
                    margin=dict(l=10, r=45, t=55, b=20),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#F4FAFF"),
                    legend=dict(orientation="h", y=-0.18),
                )
                figure.update_xaxes(gridcolor="rgba(255,255,255,0.10)")
                figure.update_yaxes(title="")
                st.plotly_chart(
                    figure,
                    use_container_width=True,
                    key="issuer_esg_scores_chart",
                )

            summary_left, summary_right = st.columns(2)
            with summary_left:
                st.metric("Latest observations", len(latest_esg))
            with summary_right:
                st.metric("Pillars covered", latest_esg["Pillar"].nunique())

            st.markdown(
                "<div class='ia-section'>Latest ESG observations</div>",
                unsafe_allow_html=True,
            )
            st.dataframe(
                latest_esg[
                    ["Pillar", "Name", "Rating", "Score", "Date", "Status"]
                ].sort_values(["Pillar", "Name"], kind="stable"),
                use_container_width=True,
                hide_index=True,
            )

        sectors = _issuer_sectors(entity)
        st.markdown("<div class='ia-section'>Sector classification</div>", unsafe_allow_html=True)
        if sectors.empty:
            st.info("No sector classification was returned.")
        else:
            st.dataframe(sectors, use_container_width=True, hide_index=True)

        financials = _issuer_financials(entity)
        st.markdown("<div class='ia-section'>Financial information</div>", unsafe_allow_html=True)
        if financials.empty:
            st.info("No financial information was returned.")
        else:
            st.dataframe(financials, use_container_width=True, hide_index=True)

    with climate_tab:
        st.markdown("<div class='ia-section'>Climate and transition indicators</div>", unsafe_allow_html=True)
        climate_ratings = ratings[
            ratings.apply(
                lambda row: any(
                    token in " ".join(str(value) for value in row.tolist()).casefold()
                    for token in ("climate", "emission", "carbon", "green", "environment")
                ),
                axis=1,
            )
        ] if not ratings.empty else pd.DataFrame()

        if climate_ratings.empty:
            st.info("No dedicated climate or transition rating was returned by the API.")
        else:
            st.dataframe(
                climate_ratings[
                    ["Name", "Rating", "Score", "Date", "Status"]
                ],
                use_container_width=True,
                hide_index=True,
            )

        climate_sectors = _issuer_sectors(entity)
        if not climate_sectors.empty:
            st.markdown("<div class='ia-section'>Climate-related sector positioning</div>", unsafe_allow_html=True)
            climate_sectors = climate_sectors[
                climate_sectors["Sector"].astype(str).str.contains(
                    "energy|environment|carbon|climate|utility|financial",
                    case=False,
                    na=False,
                )
            ]
            if climate_sectors.empty:
                st.info("No climate-related sector positioning was returned.")
            else:
                st.dataframe(
                    climate_sectors,
                    use_container_width=True,
                    hide_index=True,
                )

        st.markdown("<div class='ia-section'>Addresses and due diligence</div>", unsafe_allow_html=True)
        addresses = _nested_value(entity, "addresses", "address")
        address_df = pd.DataFrame([
            {
                "Type": _clean(item.get("type")),
                "Country": _clean(item.get("ctryName") or item.get("ctry")),
                "State": _clean(item.get("state")),
                "City": _clean(item.get("city")),
                "Address": _clean(item.get("address1")),
                "Postal code": _clean(item.get("zipCode")),
            }
            for item in _as_list(addresses)
        ])
        st.markdown("<div class='ia-section'>Addresses</div>", unsafe_allow_html=True)
        if address_df.empty:
            st.info("No address data was returned.")
        else:
            st.dataframe(address_df, use_container_width=True, hide_index=True)

        parent = _issuer_parent(entity)
        roles = _issuer_roles(entity)
        st.markdown("<div class='ia-section'>Relationships and due diligence</div>", unsafe_allow_html=True)
        relation_left, relation_right = st.columns(2)
        with relation_left:
            if parent.empty:
                st.info("No ultimate parent was returned.")
            else:
                st.dataframe(parent, use_container_width=True, hide_index=True)
        with relation_right:
            due_diligence = pd.DataFrame([
                {
                    "Regulated": entity.get("dueDil", {}).get("regulated") if isinstance(entity.get("dueDil"), dict) else None,
                    "Regulatory authority": _nested_value(entity, "dueDil", "regulatedAuthority", "name") or _nested_value(entity, "dueDil", "regulatedAuthority"),
                    "Regulated party status": _nested_value(entity, "dueDil", "regulatedPartyStatus"),
                    "Acquired by parent": entity.get("acquiredbyParent"),
                    "Created by": entity.get("createdBy"),
                    "Modified by": entity.get("modifiedBy"),
                    "Updated": entity.get("updateDateTime"),
                }
            ])
            st.dataframe(due_diligence, use_container_width=True, hide_index=True)

        if not roles.empty:
            st.markdown("<div class='ia-section'>Party roles</div>", unsafe_allow_html=True)
            st.dataframe(roles, use_container_width=True, hide_index=True)


def _load_esg(path: Path) -> pd.DataFrame:
    if path.suffix.casefold() == ".csv":
        return pd.read_csv(path, dtype=str)

    workbook = pd.ExcelFile(path, engine="openpyxl")
    frames = [
        pd.read_excel(
            path,
            sheet_name=sheet,
            engine="openpyxl",
            dtype=object,
        )
        for sheet in workbook.sheet_names
    ]

    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def _ptf_positions(payload: Any) -> pd.DataFrame:
    """Extract issuer-bearing positions from the portfolio XML envelope."""
    rows: list[dict[str, Any]] = []
    visited_positions: set[int] = set()
    total_position_count = 0
    issuer_position_count = 0
    portfolio_code = ""
    portfolio_name = ""
    inventory_date = ""

    def key(value: Any) -> str:
        return re.sub(r"[^a-z0-9]+", "", str(value).casefold())

    def get(mapping: Any, name: str) -> Any:
        if not isinstance(mapping, dict):
            return None
        wanted = key(name)
        for current_key, current_value in mapping.items():
            if key(current_key) == wanted:
                return current_value
        return None

    def as_items(value: Any, expected_key: str) -> list[dict[str, Any]]:
        if isinstance(value, list):
            return [item for item in value if isinstance(item, dict)]
        if isinstance(value, dict):
            nested = get(value, expected_key)
            if nested is not None:
                return as_items(nested, expected_key)
            return [value]
        return []

    def code_from(value: Any) -> str:
        if isinstance(value, dict):
            return _clean(get(value, "code"))
        if isinstance(value, list):
            for item in value:
                result = code_from(item)
                if result:
                    return result
        return _clean(value)

    def append_position(position: dict[str, Any]) -> None:
        nonlocal total_position_count, issuer_position_count

        if id(position) in visited_positions:
            return
        visited_positions.add(id(position))
        total_position_count += 1

        def find_all_nested(mapping: Any, target: str) -> list[Any]:
            values: list[Any] = []

            if isinstance(mapping, dict):
                for current_key, current_value in mapping.items():
                    if key(current_key) == key(target):
                        values.append(current_value)
                    values.extend(find_all_nested(current_value, target))

            elif isinstance(mapping, list):
                for child in mapping:
                    values.extend(find_all_nested(child, target))

            return values

        def first_dict_with_key(value: Any, target_key: str) -> dict[str, Any] | None:
            if isinstance(value, dict):
                for current_key, child in value.items():
                    if key(current_key) == key(target_key):
                        if isinstance(child, dict):
                            return child
                        if isinstance(child, list):
                            return next(
                                (
                                    item
                                    for item in child
                                    if isinstance(item, dict)
                                ),
                                None,
                            )
                    found = first_dict_with_key(child, target_key)
                    if found is not None:
                        return found
            elif isinstance(value, list):
                for child in value:
                    found = first_dict_with_key(child, target_key)
                    if found is not None:
                        return found
            return None

        security = first_dict_with_key(position, "security")

        if security is None:
            security = next(
                (
                    item
                    for item in _walk(position)
                    if isinstance(item, dict)
                    and (
                        get(item, "issuer") is not None
                        or get(item, "assetClass") is not None
                        or get(item, "assetType") is not None
                    )
                ),
                None,
            )

        if not isinstance(security, dict):
            security = {}

        issuer = get(security, "issuer")

        if isinstance(issuer, list):
            issuer = next(
                (
                    item
                    for item in issuer
                    if isinstance(item, dict)
                ),
                None,
            )

        if not isinstance(issuer, dict):
            issuer = {}

        issuer_id = ""
        issuer_scheme = ""
        issuer_identifier = get(issuer, "id")
        identifiers = (
            issuer_identifier
            if isinstance(issuer_identifier, list)
            else [issuer_identifier]
        )

        for identifier in identifiers:
            if not isinstance(identifier, dict):
                continue

            scheme = _clean(get(identifier, "codScheme")).upper()
            code = _clean(get(identifier, "code"))

            if scheme == "DECALOG_ISSR_COD" and code:
                issuer_id = code
                issuer_scheme = scheme
                break

        if not issuer_id:
            return

        issuer_position_count += 1

        market_value_values = find_all_nested(
            position,
            "marketValue",
        )
        market_value = next(
            (
                value
                for value in market_value_values
                for item in (
                    value
                    if isinstance(value, list)
                    else [value]
                )
                if isinstance(item, dict)
            ),
            {},
        )

        rga_code = ""
        for identifier in _as_list(
            get(security, "moreIds")
        ):
            if _clean(get(identifier, "codScheme")).upper() == "RGA":
                rga_code = _clean(get(identifier, "code"))
                if rga_code:
                    break

        classifications = as_items(
            next(
                iter(find_all_nested(security, "classifs")),
                None,
            ),
            "classif",
        )
        sector = (
            _clean(get(classifications[0], "name"))
            if classifications
            else ""
        )

        rows.append(
            {
                "Security": _clean(
                    get(security, "name")
                    or get(security, "shortName")
                ),
                "RGA": rga_code,
                "Issuer ID": issuer_id,
                "Issuer": _clean(get(issuer, "name")),
                "Weight": pd.to_numeric(get(position, "positionWeight"), errors="coerce"),
                "Country": _clean(
                    get(issuer, "incorporationCtry")
                    or get(security, "exposureCtry")
                ),
                "Sector": sector,
                "Market value": pd.to_numeric(
                    get(market_value, "netAmt"),
                    errors="coerce",
                ),
            }
        )

    def walk(value: Any) -> None:
        nonlocal portfolio_code, portfolio_name, inventory_date

        if isinstance(value, list):
            for item in value:
                walk(item)
            return

        if not isinstance(value, dict):
            return

        portfolio = get(value, "portfolio")
        if isinstance(portfolio, dict):
            portfolio_code = portfolio_code or code_from(get(portfolio, "id"))
            portfolio_name = portfolio_name or _clean(
                get(portfolio, "name")
                or get(portfolio, "shortName")
            )

        positions_container = get(value, "positions")
        if positions_container is not None:
            portfolio_code = portfolio_code or code_from(get(value, "id"))
            portfolio_name = portfolio_name or _clean(
                get(value, "name")
                or get(value, "portfolioName")
                or get(value, "fundName")
            )
            for position in as_items(positions_container, "position"):
                append_position(position)

        inventory_date = inventory_date or _clean(get(value, "inventoryDate"))

        if key(get(value, "type")) == "position" or isinstance(get(value, "security"), dict):
            append_position(value)

        for child in value.values():
            if isinstance(child, (dict, list)):
                walk(child)

    walk(payload)

    output = pd.DataFrame(
        rows,
        columns=["Security", "RGA", "Issuer ID", "Issuer", "Country", "Sector", "Weight", "Market value"],
    )

    if not output.empty:
        output["Weight"] = pd.to_numeric(output["Weight"], errors="coerce")
        output["Market value"] = pd.to_numeric(output["Market value"], errors="coerce")
        output = (
            output.groupby(
                ["Security", "RGA", "Issuer ID", "Issuer", "Country", "Sector"],
                dropna=False,
                as_index=False,
            )
            .agg({"Weight": "sum", "Market value": "sum"})
            .sort_values("Weight", ascending=False)
            .reset_index(drop=True)
        )

    output.attrs["ptf_total_positions"] = total_position_count
    output.attrs["ptf_issuer_positions"] = issuer_position_count
    output.attrs["ptf_portfolio_code"] = portfolio_code
    output.attrs["ptf_portfolio_name"] = portfolio_name
    output.attrs["ptf_inventory_date"] = inventory_date
    return output


def _ptf_loader_markup(
    title: str = "Retrieving portfolio inventory…",
    detail: str = "Waiting for the complete Master Data response.",
) -> str:
    return f"""
<style>
.ptf-loader-overlay {{ position:fixed !important; inset:0 !important; z-index:2147483647 !important; display:flex !important; align-items:center !important; justify-content:center !important; background:radial-gradient(circle at 50% 38%,rgba(0,160,227,.14),transparent 32%),linear-gradient(180deg,#0B1220,#111B2D) !important; }}
.ptf-loader-card {{ width:min(92vw,560px); padding:1.6rem 1.7rem 1.45rem; border:1px solid rgba(56,194,255,.48); border-radius:24px; background:linear-gradient(145deg,rgba(18,31,52,.98),rgba(7,14,28,.99)); box-shadow:0 30px 100px rgba(0,0,0,.60),0 0 38px rgba(0,160,227,.14),inset 0 1px 0 rgba(255,255,255,.07); text-align:center; }}
.ptf-loader-spinner {{ width:58px; height:58px; margin:0 auto 1rem; border:4px solid rgba(255,255,255,.10); border-top-color:#00A0E3; border-right-color:#39B2B6; border-radius:50%; box-shadow:0 0 22px rgba(0,160,227,.24); animation:ptfLoaderSpin .82s linear infinite; }}
.ptf-loader-title {{ color:#F4FAFF; font-size:1.08rem; font-weight:900; }}
.ptf-loader-detail {{ margin-top:.42rem; color:rgba(244,250,255,.64); font-size:.80rem; line-height:1.45; }}
.ptf-loader-track {{ height:6px; margin-top:1.15rem; overflow:hidden; border-radius:999px; background:rgba(255,255,255,.08); }}
.ptf-loader-value {{ width:38%; height:100%; border-radius:999px; background:linear-gradient(90deg,#004F9F,#00A0E3,#39B2B6); animation:ptfLoaderBar 1.15s ease-in-out infinite; }}
@keyframes ptfLoaderSpin {{ to {{ transform:rotate(360deg); }} }}
@keyframes ptfLoaderBar {{ 0% {{ transform:translateX(-140%); }} 100% {{ transform:translateX(330%); }} }}
</style>
<div class="ptf-loader-overlay"><div class="ptf-loader-card"><div class="ptf-loader-spinner"></div><div class="ptf-loader-title">{html.escape(title)}</div><div class="ptf-loader-detail">{html.escape(detail)}</div><div class="ptf-loader-track"><div class="ptf-loader-value"></div></div></div></div>
"""


def _ptf_engagement() -> None:
    st.markdown(
        """
<div class="ia-hero">
  <div class="ia-title">PTF Engagement</div>
  <div class="ia-sub">
    Portfolio issuer inventory crossed with the latest ESG engagement file.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    engagement_min_date: pd.Timestamp | None = None
    preview_esg_file = _latest_file(
        ESG_DATA_DIR,
        {".xlsx", ".xlsm", ".xls", ".csv"},
    )

    if preview_esg_file:
        try:
            preview_engagement_data = _load_esg(preview_esg_file)
            preview_normalized = {
                str(column).strip().casefold(): column
                for column in preview_engagement_data.columns
            }
            preview_date_column = next(
                (
                    value
                    for key, value in preview_normalized.items()
                    if "last engagement date" in key
                ),
                None,
            )

            if preview_date_column:
                preview_dates = pd.to_datetime(
                    preview_engagement_data[preview_date_column],
                    errors="coerce",
                    dayfirst=True,
                ).dropna()

                if not preview_dates.empty:
                    engagement_min_date = preview_dates.min().normalize()
        except Exception:
            engagement_min_date = None

    default_engagement_start = (
        pd.Timestamp.today().normalize()
        - pd.DateOffset(years=1)
    ).normalize()

    if engagement_min_date is not None:
        default_engagement_start = max(
            default_engagement_start,
            engagement_min_date,
        )

    with st.form("issuer_ptf_form"):
        ptf_code = st.text_input("PTF code", value="")
        inventory_date = st.date_input(
            "Inventory date",
            value=(
                pd.Timestamp.today().normalize()
                - pd.offsets.BMonthEnd(1)
            ).date(),
        )

        engagement_start_kwargs: dict[str, Any] = {
            "value": default_engagement_start.date(),
        }

        if engagement_min_date is not None:
            engagement_start_kwargs["min_value"] = engagement_min_date.date()

        engagement_start_date = st.date_input(
            "Engagement period start date",
            **engagement_start_kwargs,
        )
        engagement_end_date = st.date_input(
            "Engagement period end date",
            value=date.today(),
        )
        submitted = st.form_submit_button(
            "Load portfolio",
            type="primary",
            use_container_width=True,
        )

    if not submitted and not st.session_state.get(
        "_issuer_ptf_auth_pending",
        False,
    ):
        return

    pending_auth = st.session_state.pop(
        "_issuer_ptf_auth_pending",
        False,
    )

    if pending_auth:
        params = st.session_state.pop(
            "_issuer_ptf_pending_params",
            {},
        )

        st.error(
            "The portfolio inventory API requires authentication. "
            "Enter the Master Data API username and password in the "
            "sidebar, then click Load portfolio again. Credentials are "
            "used only for this Streamlit session and are not stored."
        )
        return
    else:
        params = {
            "id.code": ptf_code.strip(),
            "withClasses": "true",
            "withPockets": "true",
            "date": pd.Timestamp(inventory_date).strftime("%Y-%m-%d"),
        }

        if not params["id.code"]:
            st.warning("Enter a PTF code before loading the portfolio.")
            return

        loader = st.empty()
        loader.markdown(
            _ptf_loader_markup(
                title="Loading portfolio and engagement data…",
                detail="Retrieving the complete Master Data response.",
            ),
            unsafe_allow_html=True,
        )

        try:
            payload = _request_json(
                PTF_API_URL,
                params,
                wait_for_positions=True,
            )
        except PermissionError:
            loader.empty()
            st.error(
                "The portfolio inventory API rejected the unauthenticated "
                "request. Enter the Master Data API username and password "
                "in the sidebar, then click Load portfolio again. "
                "Credentials are used only for this Streamlit session "
                "and are not stored."
            )
            return
        except requests.exceptions.ReadTimeout:
            loader.empty()
            st.error(
                "The portfolio inventory API did not respond within the "
                "configured timeout. Verify the PTF code, inventory date "
                "and network access, or increase ISSUER_API_READ_TIMEOUT."
            )
            return
        except requests.exceptions.RequestException as exc:
            loader.empty()
            st.error(f"Unable to load portfolio API response: {exc}")
            return
        except Exception as exc:
            loader.empty()
            st.error(f"Unable to load portfolio: {exc}")
            return

    positions = _ptf_positions(payload)

    portfolio_name = _clean(
        positions.attrs.get("ptf_portfolio_name", "")
    ) or _clean(
        positions.attrs.get("ptf_portfolio_code", "")
    ) or _clean(
        params.get("id.code", "")
    )
    portfolio_date = _clean(
        positions.attrs.get("ptf_inventory_date", "")
    ) or pd.Timestamp(inventory_date).strftime("%Y-%m-%d")

    st.markdown(
        f"""
<div class="ia-fund-card">
  <div class="ia-fund-kicker">PORTFOLIO FUND</div>
  <div class="ia-fund-name">{html.escape(portfolio_name)}</div>
  <div class="ia-fund-meta">
    PTF: {html.escape(_clean(params.get("id.code", "")))}
    &nbsp;•&nbsp; Inventory date: {html.escape(portfolio_date)}
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    if positions.empty:
        total_positions = int(
            positions.attrs.get(
                "ptf_total_positions",
                0,
            )
        )
        issuer_positions = int(
            positions.attrs.get(
                "ptf_issuer_positions",
                0,
            )
        )
        returned_portfolio = _clean(
            positions.attrs.get(
                "ptf_portfolio_code",
                "",
            )
        )
        inventory_date_text = _clean(
            positions.attrs.get(
                "ptf_inventory_date",
                "",
            )
        )

        if total_positions:
            st.warning(
                "The portfolio inventory was returned, but no issuer-bearing "
                "positions could be extracted. "
                f"Positions received: {total_positions}. "
                f"Issuer positions extracted: {issuer_positions}."
            )
        else:
            st.warning(
                "The API response contains no extractable portfolio positions. "
                "Check the PTF code, inventory date, authentication and the "
                "raw API response format."
            )

        diagnostic_rows = [
            {
                "Requested PTF code": params.get("id.code", ""),
                "Returned portfolio code": returned_portfolio or "—",
                "Inventory date": inventory_date_text or "—",
                "Positions received": total_positions,
                "Issuer positions extracted": issuer_positions,
            }
        ]
        st.dataframe(
            pd.DataFrame(diagnostic_rows),
            use_container_width=True,
            hide_index=True,
        )
        return

    esg_file = _latest_file(
        ESG_DATA_DIR,
        {".xlsx", ".xlsm", ".xls", ".csv"},
    )
    engagement_data = pd.DataFrame()
    engagement_ids: set[str] = set()
    engagement_records = pd.DataFrame()
    issuer_column: str | None = None
    date_column: str | None = None
    milestone_column: str | None = None

    if esg_file:
        try:
            loader.markdown(
                _ptf_loader_markup(
                    title="Loading ESG engagement data…",
                    detail="Reading engagement dates, milestones and themes.",
                ),
                unsafe_allow_html=True,
            )
            engagement_data = _load_esg(esg_file)
            normalized = {
                str(column).strip().casefold(): column
                for column in engagement_data.columns
            }
            issuer_column = next(
                (
                    value
                    for key, value in normalized.items()
                    if "issuer id" in key or key == "issuerid"
                ),
                None,
            )
            date_column = next(
                (
                    value
                    for key, value in normalized.items()
                    if "last engagement date" in key
                ),
                None,
            )
            milestone_column = next(
                (
                    value
                    for key, value in normalized.items()
                    if "last milestone" in key
                ),
                None,
            )

            if issuer_column and date_column:
                dates = pd.to_datetime(
                    engagement_data[date_column],
                    errors="coerce",
                    dayfirst=True,
                )
                start_timestamp = pd.Timestamp(
                    engagement_start_date
                ).normalize()
                end_timestamp = pd.Timestamp(
                    engagement_end_date
                ).normalize()

                if start_timestamp > end_timestamp:
                    st.error(
                        "Engagement period start date must be earlier "
                        "than or equal to the end date."
                    )
                    return

                engagement_records = engagement_data.loc[
                    dates.notna()
                    & dates.between(
                        start_timestamp,
                        end_timestamp,
                        inclusive="both",
                    )
                ].copy()

                engagement_ids = set(
                    engagement_records[issuer_column].map(_clean)
                )
        except Exception as exc:
            st.warning(
                f"ESG engagement file could not be read: {exc}"
            )

    loader.empty()

    def normalize_identifier(value: Any) -> str:
        text = _clean(value).upper()
        if text.endswith(".0") and text[:-2].isdigit():
            text = text[:-2]
        return text

    positions["Issuer ID"] = positions["Issuer ID"].map(normalize_identifier)
    engagement_ids = {normalize_identifier(value) for value in engagement_ids if normalize_identifier(value)}
    positions["Engaged"] = positions["Issuer ID"].isin(engagement_ids)
    positions["Weight"] = pd.to_numeric(positions["Weight"], errors="coerce")
    total_weight = positions["Weight"].sum()
    engaged_weight = positions.loc[positions["Engaged"], "Weight"].sum()
    engaged_count = int(positions["Engaged"].sum())
    engagement_weight_pct = engaged_weight if abs(total_weight) <= 1.000001 else engaged_weight / total_weight

    issuer_summary = (
        positions.groupby(
            ["Issuer ID", "Issuer"],
            dropna=False,
            as_index=False,
        )
        .agg(
            Weight=("Weight", "sum"),
            Engaged=("Engaged", "max"),
        )
        .sort_values(
            ["Engaged", "Weight", "Issuer"],
            ascending=[False, False, True],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    milestone_by_issuer: dict[str, str] = {}
    if (
        not engagement_records.empty
        and issuer_column
        and milestone_column
    ):
        milestone_by_issuer = (
            engagement_records.assign(
                __issuer_id__=engagement_records[issuer_column].map(
                    normalize_identifier
                ),
                __milestone__=engagement_records[milestone_column].map(
                    _clean
                ),
            )
            .loc[lambda frame: frame["__milestone__"].ne("")]
            .groupby("__issuer_id__", sort=False)["__milestone__"]
            .last()
            .to_dict()
        )

    issuer_summary["Milestone"] = issuer_summary["Issuer ID"].map(
        lambda value: milestone_by_issuer.get(
            normalize_identifier(value),
            "",
        )
    )

    # Ajoute une colonne binaire par catégorie ESG dans l'export
    # Issuer Summary. Une valeur de 1 signifie qu'au moins un engagement
    # de l'émetteur porte sur cette catégorie pendant la période sélectionnée.
    engagement_theme_columns: list[tuple[str, str]] = []
    issuer_theme_values: dict[str, set[str]] = {}

    if not engagement_records.empty and issuer_column:
        normalized_engagement_columns = {
            str(column).strip().casefold(): column
            for column in engagement_records.columns
        }
        esg_category_column = normalized_engagement_columns.get(
            "esg category"
        )

        if esg_category_column is not None:
            category_values = (
                engagement_records[esg_category_column]
                .map(_clean)
                .loc[lambda series: series.ne("")]
                .drop_duplicates()
                .tolist()
            )
            engagement_theme_columns = [
                (category, category)
                for category in category_values
            ]

            engagement_with_ids = engagement_records.assign(
                __issuer_id__=engagement_records[issuer_column].map(
                    normalize_identifier
                ),
                __esg_category__=engagement_records[
                    esg_category_column
                ].map(_clean),
            )

            issuer_theme_values = {
                issuer_id: set(
                    category_values_for_issuer[
                        category_values_for_issuer.ne("")
                    ]
                )
                for issuer_id, category_values_for_issuer in (
                    engagement_with_ids
                    .groupby("__issuer_id__", sort=False)[
                        "__esg_category__"
                    ]
                )
            }

            for theme_header, theme_value in engagement_theme_columns:
                issuer_summary[theme_header] = issuer_summary[
                    "Issuer ID"
                ].map(
                    lambda value: int(
                        theme_value
                        in issuer_theme_values.get(
                            normalize_identifier(value),
                            set(),
                        )
                    )
                )

    total_weight = pd.to_numeric(
        issuer_summary["Weight"],
        errors="coerce",
    ).sum()
    engaged_weight = pd.to_numeric(
        issuer_summary.loc[issuer_summary["Engaged"], "Weight"],
        errors="coerce",
    ).sum()
    engaged_count = int(issuer_summary["Engaged"].sum())
    engagement_weight_pct = (
        engaged_weight
        if abs(total_weight) <= 1.000001
        else engaged_weight / total_weight
    )

    _show_kpis(
        [
            ("Issuers", len(issuer_summary)),
            ("Engaged issuers", engaged_count),
            (
                "Engaged weight",
                f"{engagement_weight_pct:.2%}"
                if pd.notna(engagement_weight_pct)
                else "—",
            ),
            (
                "Portfolio weight",
                f"{total_weight:.2%}"
                if pd.notna(total_weight)
                else "—",
            ),
        ]
    )

    issuer_view = issuer_summary.copy()
    issuer_view["Engagement"] = issuer_view.pop("Engaged").map(
        {True: "Engaged", False: "Not engaged"}
    )
    issuer_view["Weight"] = issuer_view["Weight"].map(
        lambda value: f"{value:.2%}" if pd.notna(value) else "—"
    )
    issuer_view = issuer_view[
        [
            "Engagement",
            "Issuer ID",
            "Issuer",
            "Weight",
            "Milestone",
            *[
                theme_header
                for theme_header, _ in engagement_theme_columns
            ],
        ]
    ]

    def style_engagement(row: pd.Series) -> list[str]:
        color = (
            "color:#33C481;font-weight:850;"
            if row.get("Engagement") == "Engaged"
            else "color:#FF6B6B;font-weight:850;"
        )
        return [color if column == "Engagement" else "" for column in row.index]

    st.markdown(
        "<div class='ia-section'>Issuer engagement summary</div>",
        unsafe_allow_html=True,
    )
    st.dataframe(
        issuer_view.style.apply(style_engagement, axis=1),
        use_container_width=True,
        hide_index=True,
    )

    security_view = positions.copy()
    security_view.insert(
        0,
        "Status",
        security_view.pop("Engaged").map(
            {True: "✓ Engaged", False: "✕ Not engaged"}
        ),
    )
    security_view["Weight"] = security_view["Weight"].map(
        lambda value: f"{value:.2%}" if pd.notna(value) else "—"
    )
    security_view = security_view[
        [
            "Status",
            "Security",
            "RGA",
            "Issuer ID",
            "Issuer",
            "Weight",
            "Country",
            "Sector",
            "Market value",
        ]
    ]

    view = security_view.copy()

    if engagement_data.empty:
        st.info("No engagement theme data available.")
        return

    normalized = {
        str(column).strip().casefold(): column
        for column in engagement_data.columns
    }
    theme_columns = [
        normalized[key]
        for key in (
            "esg category",
            "engagement topic",
            "engagement subtopic",
        )
        if key in normalized
    ]

    if not theme_columns:
        st.info(
            "No ESG Category / Engagement Topic / Engagement Subtopic "
            "columns available."
        )
        return

    engaged_ids = set(positions.loc[positions["Engaged"], "Issuer ID"])
    engagement_source = engagement_data.copy()
    engagement_source["__issuer_id__"] = engagement_source[issuer_column].map(normalize_identifier)
    engagement_source = engagement_source[engagement_source["__issuer_id__"].isin(engaged_ids)].copy()

    theme_name_map = {
        "esg category": "ESG Category",
        "engagement topic": "Engagement Topic",
        "engagement subtopic": "Engagement Subtopic",
    }
    theme_columns_by_name = {
        theme_name_map[key]: normalized[key]
        for key in theme_name_map
        if key in normalized
    }

    themes = pd.DataFrame({
        display_name: engagement_source[source_column].map(_clean)
        if source_column in engagement_source.columns
        else ""
        for display_name, source_column in theme_columns_by_name.items()
    })

    for required_column in [
        "ESG Category",
        "Engagement Topic",
        "Engagement Subtopic",
    ]:
        if required_column not in themes.columns:
            themes[required_column] = ""

    themes["__issuer_id__"] = engagement_source["__issuer_id__"].to_numpy()
    themes = themes[
        [
            "ESG Category",
            "Engagement Topic",
            "Engagement Subtopic",
            "__issuer_id__",
        ]
    ]
    themes = themes[
        themes[[
            "ESG Category",
            "Engagement Topic",
            "Engagement Subtopic",
        ]].ne("").any(axis=1)
    ].drop_duplicates()

    theme_summary = (
        themes.groupby(
            [
                "ESG Category",
                "Engagement Topic",
                "Engagement Subtopic",
            ],
            dropna=False,
        )["__issuer_id__"]
        .nunique()
        .reset_index(name="Engaged issuers")
    )

    st.markdown(
        """
<style>
.ia-theme-intro {
  margin: .35rem 0 .8rem;
  padding: 1rem 1.1rem;
  border: 1px solid rgba(56,194,255,.30);
  border-radius: 16px;
  background: linear-gradient(135deg, rgba(0,160,227,.14), rgba(57,178,182,.08));
  color: rgba(244,250,255,.76);
  font-size: .78rem;
  line-height: 1.45;
}
.ia-theme-intro strong { color: #A6F5E9; }
.ia-theme-count {
  color: #8AF0B8;
  font-weight: 850;
}
.ia-theme-subtopic {
  margin: .25rem 0 .35rem 1rem;
  padding: .45rem .7rem;
  border-left: 2px solid rgba(56,194,255,.34);
  color: rgba(244,250,255,.76);
  font-size: .78rem;
}
</style>
<div class='ia-section'>Engagement themes</div>
<div class='ia-theme-intro'>
  <strong>Engagement map</strong><br>
  ESG themes are shown first. Expand a theme to see its engagement topics,
  then expand a topic to see the related engagement subtopics.
</div>
""",
        unsafe_allow_html=True,
    )

    if theme_summary.empty:
        st.info(
            "No engagement themes matched the engaged issuers "
            "in this portfolio."
        )
    else:
        for category, category_data in themes.groupby(
            "ESG Category",
            sort=True,
            dropna=False,
        ):
            category_name = _clean(category) or "Unknown"
            category_count = category_data["__issuer_id__"].nunique()

            with st.expander(
                f"{category_name} — {category_count} engaged issuers",
                expanded=False,
            ):
                for topic, topic_data in category_data.groupby(
                    "Engagement Topic",
                    sort=True,
                    dropna=False,
                ):
                    topic_name = _clean(topic) or "Unknown"
                    topic_count = topic_data["__issuer_id__"].nunique()

                    with st.expander(
                        f"{topic_name} — {topic_count} engaged issuers",
                        expanded=False,
                    ):
                        subtopic_rows: list[dict[str, Any]] = []

                        for subtopic, subtopic_data in topic_data.groupby(
                            "Engagement Subtopic",
                            sort=True,
                            dropna=False,
                        ):
                            subtopic_name = _clean(subtopic)
                            if not subtopic_name:
                                continue

                            subtopic_rows.append(
                                {
                                    "Engagement Subtopic": subtopic_name,
                                    "Engaged issuers": subtopic_data[
                                        "__issuer_id__"
                                    ].nunique(),
                                }
                            )

                        if subtopic_rows:
                            st.dataframe(
                                pd.DataFrame(subtopic_rows),
                                use_container_width=True,
                                hide_index=True,
                            )
                        else:
                            st.info("No engagement subtopic available.")

    st.markdown(
        "<div class='ia-section'>Portfolio positions</div>",
        unsafe_allow_html=True,
    )
    st.dataframe(
        security_view,
        use_container_width=True,
        hide_index=True,
    )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        view_export = security_view.copy()
        issuer_view.to_excel(
            writer,
            sheet_name="Issuer Summary",
            index=False,
        )
        theme_summary.drop(
            columns=["__issuer_id__"],
            errors="ignore",
        ).to_excel(
            writer,
            sheet_name="Engagement Themes",
            index=False,
        )
        view_export.to_excel(
            writer,
            sheet_name="PTF Issuers",
            index=False,
        )

    st.download_button(
        "Download engagement summary (Excel)",
        data=buffer.getvalue(),
        file_name=f"ptf_engagement_{ptf_code}.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
    )


def render_issuer_analysis_tab() -> None:
    st.markdown(
        """
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {
  background:
    radial-gradient(circle at 12% 8%, rgba(0,160,227,.17), transparent 21%),
    radial-gradient(circle at 82% 12%, rgba(57,178,182,.10), transparent 22%),
    linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
  color: #F4FAFF !important;
}
.block-container { max-width: 1800px; padding-top: 1rem; padding-bottom: 2rem; }
section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  background: linear-gradient(180deg, rgba(10,16,28,.98), rgba(8,12,22,.96)) !important;
  border-right: 1px solid rgba(56,194,255,.18) !important;
}
section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
section[data-testid="stSidebar"] div[data-baseweb="input"],
section[data-testid="stSidebar"] div[data-baseweb="base-input"] {
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(56,194,255,.62) !important;
  border-radius: 12px !important;
}
section[data-testid="stSidebar"] input {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  background: transparent !important;
}
.ia-hero {
  width: min(100%, 1180px); margin: .2rem auto 1rem; padding: 1.45rem 1.5rem 1.2rem;
  text-align: center; border: 1px solid rgba(56,194,255,.34); border-radius: 26px;
  background: radial-gradient(circle at 20% 20%, rgba(0,160,227,.18), transparent 22%),
              linear-gradient(180deg, rgba(11,17,30,.90), rgba(7,13,25,.72));
  box-shadow: 0 24px 70px rgba(0,0,0,.42), inset 0 1px 0 rgba(255,255,255,.05);
}
.ia-title { color:#F4FAFF; font-size:clamp(2rem,5vw,4rem); font-weight:900; line-height:1; letter-spacing:-.05em; }
.ia-sub { color:rgba(244,250,255,.68); font-size:.92rem; margin-top:.5rem; }
.ia-section { margin: .85rem 0 .55rem; padding: .55rem .75rem; border-left:4px solid #00A0E3; border-radius:0 10px 10px 0; color:#DDF7FF; background:linear-gradient(90deg,rgba(0,160,227,.14),rgba(0,160,227,.02)); font-size:1rem; font-weight:900; }
.ia-esg-hero { margin: .35rem 0 1rem; padding: 1.15rem 1.25rem; border: 1px solid rgba(56,194,255,.30); border-radius: 18px; background: radial-gradient(circle at 8% 0%, rgba(51,196,129,.18), transparent 30%), linear-gradient(135deg, rgba(13,31,43,.96), rgba(10,18,32,.94)); box-shadow: 0 16px 38px rgba(0,0,0,.24); }
.ia-esg-kicker { color: #8AF0B8; font-size: .68rem; font-weight: 900; letter-spacing: .14em; }
.ia-esg-title { margin-top: .25rem; color: #F4FAFF; font-size: 1.35rem; font-weight: 900; letter-spacing: -.025em; }
.ia-esg-copy { margin-top: .32rem; color: rgba(244,250,255,.64); font-size: .78rem; line-height: 1.45; }
.ia-kpis { display:grid; grid-template-columns:repeat(6,minmax(0,1fr)); gap:.65rem; margin:.7rem 0 1rem; }
.ia-kpi { min-width:0; padding:.85rem .9rem; border:1px solid rgba(56,194,255,.34); border-radius:14px; background:linear-gradient(180deg,rgba(22,31,48,.86),rgba(12,18,31,.82)); box-shadow:0 12px 28px rgba(0,0,0,.22); }
.ia-kpi span { display:block; overflow:hidden; color:rgba(244,250,255,.60); font-size:.68rem; text-overflow:ellipsis; white-space:nowrap; }
.ia-kpi b { display:block; overflow:hidden; color:#F4FAFF; font-size:1rem; margin-top:.25rem; text-overflow:ellipsis; white-space:nowrap; }
div[data-testid="stDataFrame"] { border:1px solid rgba(56,194,255,.24); border-radius:14px; overflow:hidden; }
@media(max-width:1100px) { .ia-kpis { grid-template-columns:repeat(3,1fr); } }
@media(max-width:700px) { .ia-kpis { grid-template-columns:repeat(2,1fr); } }
</style>
""",
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.divider()
        st.subheader("Master Data API authentication")
        st.caption(
            "Required for protected Master Data endpoints. "
            "Credentials are used only for this Streamlit session and "
            "are never stored on disk."
        )
        st.text_input(
            "Username",
            key="issuer_api_username",
            autocomplete="username",
        )
        st.text_input(
            "Password",
            type="password",
            key="issuer_api_password",
            autocomplete="current-password",
        )

    _ptf_engagement()


if __name__ == "__main__":
    st.set_page_config(
        page_title="PTF Engagement",
        layout="wide",
    )
    render_issuer_analysis_tab()
