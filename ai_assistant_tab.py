# file: ai_assistant_tab.py
from __future__ import annotations

import ast
import base64
import ctypes
import getpass
import hashlib
import html
import json
import mimetypes
import os
import random
import re
import subprocess
import sys
import tempfile
import time
import uuid
import pandas as pd
from ctypes import wintypes
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Generator, Iterable, Sequence
from urllib.parse import unquote_to_bytes, urlparse

import requests
import streamlit as st
import streamlit.components.v1 as components
import urllib3
from requests.adapters import HTTPAdapter
from urllib3.exceptions import InsecureRequestWarning
from urllib3.util.retry import Retry
urllib3.disable_warnings(InsecureRequestWarning)


# =============================================================================
# CONFIGURATION
# =============================================================================

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

LOCAL_APP_DIR = (
    Path(
        os.environ.get(
            "LOCALAPPDATA",
            str(PROJECT_DIR / "data"),
        )
    )
    / "AlphaFixedIncomeDashboard"
)

AI_SETTINGS_FILE = (
    LOCAL_APP_DIR
    / "ai_assistant_settings.json"
)

AI_DEBUG_EVENTS_FILE = (
    LOCAL_APP_DIR
    / "logs"
    / "alto_agui_events.jsonl"
)
AI_CHAT_HISTORY_FILE = (
    LOCAL_APP_DIR
    / "ai_chat_history.json"
)

AI_MAX_LOCAL_CHAT_HISTORY = int(
    os.environ.get(
        "ALTO_MAX_LOCAL_CHAT_HISTORY",
        "100",
    )
)

STUDIO_AI_URL = os.environ.get(
    "STUDIO_AI_URL",
    "https://studio.intramundi.com/studio/ai/api",
).rstrip("/")

AI_WEB_BROWSING_ENABLED = (
    os.environ.get(
        "ALTO_WEB_BROWSING_ENABLED",
        "1",
    )
    == "1"
)

AI_TAVILY_USE_CASE_ID = os.environ.get(
    "ALTO_TAVILY_USE_CASE_ID",
    "5",
).strip()

AI_TAVILY_GATEWAY_URL = os.environ.get(
    "ALTO_TAVILY_GATEWAY_URL",
    "https://studio-llm-gateway.intramundi.com",
).rstrip("/")

AI_TAVILY_MODEL_NAME = os.environ.get(
    "ALTO_TAVILY_MODEL_NAME",
    "tavily-search",
).strip()

AI_TAVILY_MAX_RESULTS = int(
    os.environ.get(
        "ALTO_TAVILY_MAX_RESULTS",
        "6",
    )
)

AI_TAVILY_SEARCH_DEPTH = os.environ.get(
    "ALTO_TAVILY_SEARCH_DEPTH",
    "advanced",
).strip().lower()

AI_TAVILY_TIMEOUT = int(
    os.environ.get(
        "ALTO_TAVILY_TIMEOUT",
        "60",
    )
)

ALTO_TOKEN_ENV_NAME = "ALTO_STUDIO_TOKEN"

ALTO_CREDENTIAL_TARGET = os.environ.get(
    "ALTO_CREDENTIAL_TARGET",
    "AlphaFixedIncomeDashboard/ALTO_STUDIO_TOKEN",
)

AI_LOADER_FACTS_FILE = Path(
    os.environ.get(
        "AI_LOADER_FACTS_FILE",
        str(PROJECT_DIR / "data" / "AI" / "loader.txt"),
    )
).resolve()

AI_DEFAULT_OUTPUT_FOLDER = os.environ.get(
    "ALTO_LOCAL_OUTPUT_FOLDER",
    "",
).strip()

AI_DEFAULT_INPUT_FOLDER = os.environ.get(
    "ALTO_LOCAL_INPUT_FOLDER",
    "",
).strip()

AI_VERIFY_SSL = (
    os.environ.get(
        "ALTO_STUDIO_VERIFY_SSL",
        "0",
    )
    == "1"
)

AI_CONNECT_TIMEOUT = int(
    os.environ.get(
        "ALTO_STUDIO_CONNECT_TIMEOUT",
        "10",
    )
)

AI_READ_TIMEOUT = int(
    os.environ.get(
        "ALTO_STUDIO_READ_TIMEOUT",
        "600",
    )
)

AI_REMOTE_MODELS_CACHE_TTL_SECONDS = int(
    os.environ.get(
        "ALTO_REMOTE_MODELS_CACHE_TTL_SECONDS",
        str(30 * 60),
    )
)

AI_REMOTE_AGENTS_CACHE_TTL_SECONDS = int(
    os.environ.get(
        "ALTO_REMOTE_AGENTS_CACHE_TTL_SECONDS",
        str(30 * 60),
    )
)

AI_REMOTE_CONVERSATIONS_CACHE_TTL_SECONDS = int(
    os.environ.get(
        "ALTO_REMOTE_CONVERSATIONS_CACHE_TTL_SECONDS",
        "300",
    )
)

AI_LOCAL_CHAT_HISTORY_MAX_AGE_SECONDS = int(
    os.environ.get(
        "ALTO_LOCAL_CHAT_HISTORY_MAX_AGE_SECONDS",
        str(30 * 24 * 60 * 60),
    )
)

AI_FOLLOW_UP_RETRIES = int(
    os.environ.get(
        "ALTO_FOLLOW_UP_RETRIES",
        "2",
    )
)

AI_MAX_AGENT_PAGES = int(
    os.environ.get(
        "ALTO_STUDIO_MAX_AGENT_PAGES",
        "10",
    )
)

AI_MAX_MODEL_PAGES = int(
    os.environ.get(
        "ALTO_STUDIO_MAX_MODEL_PAGES",
        "10",
    )
)

AI_MAX_IMAGE_SIZE_MB = int(
    os.environ.get(
        "ALTO_STUDIO_MAX_IMAGE_SIZE_MB",
        "8",
    )
)

AI_MAX_TOTAL_IMAGES_SIZE_MB = int(
    os.environ.get(
        "ALTO_STUDIO_MAX_TOTAL_IMAGES_SIZE_MB",
        "20",
    )
)
AI_MAX_INPUT_TEXT_CHARACTERS = int(
    os.environ.get(
        "ALTO_MAX_INPUT_TEXT_CHARACTERS",
        "800000",
    )
)

AI_INPUT_CHUNK_CHARACTERS = int(
    os.environ.get(
        "ALTO_INPUT_CHUNK_CHARACTERS",
        "60000",
    )
)

AI_MAX_ARTIFACT_SIZE_MB = int(
    os.environ.get(
        "ALTO_STUDIO_MAX_ARTIFACT_SIZE_MB",
        "50",
    )
)

AI_LOCAL_PYTHON_TIMEOUT = int(
    os.environ.get(
        "ALTO_LOCAL_PYTHON_TIMEOUT",
        "600",
    )
)

AI_MAX_LOCAL_CODE_CANDIDATES = int(
    os.environ.get(
        "ALTO_MAX_LOCAL_CODE_CANDIDATES",
        "3",
    )
)

AI_MAX_LOCAL_ACTIONS = int(
    os.environ.get(
        "ALTO_MAX_LOCAL_ACTIONS",
        "30",
    )
)

AI_MAX_OUTPUT_CODE_CHARACTERS = int(
    os.environ.get(
        "ALTO_MAX_OUTPUT_CODE_CHARACTERS",
        "500000",
    )
)

AI_DEBUG_EVENTS_ENABLED = (
    os.environ.get(
        "ALTO_AGUI_DEBUG_EVENTS",
        "0",
    )
    == "1"
)

AI_DEFAULT_TEMPERATURE = float(
    os.environ.get(
        "ALTO_STUDIO_TEMPERATURE",
        "0",
    )
)

AI_DEFAULT_REASONING_EFFORT = os.environ.get(
    "ALTO_STUDIO_REASONING_EFFORT",
    "medium",
)

AI_DEFAULT_MODEL_NAME = os.environ.get(
    "ALTO_STUDIO_DEFAULT_MODEL",
    "gpt-5.6-luna",
).strip()

AI_USE_MEMORY = (
    os.environ.get(
        "ALTO_STUDIO_USE_MEMORY",
        "1",
    )
    == "1"
)

AI_DEFAULT_SYSTEM_PROMPT = os.environ.get(
    "ALTO_STUDIO_SYSTEM_PROMPT",
    (
        "You are an AI assistant integrated into the Alpha Fixed Income "
        "Dashboard. Provide concise, reliable and business-oriented answers. "
        "Never invent figures or data. Clearly state when information is "
        "missing or uncertain. "
        "When the user requests a PPTX, XLSX, DOCX, PDF, CSV, JSON, HTML, "
        "TXT or PNG document, generate the complete Python code required to "
        "create the document. Save generated files under "
        "/workspace/outputs/<filename>. The local dashboard may securely "
        "mirror validated document-generation code into the output folder "
        "selected by the user. When a local input folder is configured, use "
        "the dashboard read_input_file action and never call connector_file_ask "
        "or any knowledge-base connector for those local files. Never use a "
        "Windows path or local input-folder path as connector_id. After a "
        "successful local operation, return only a short confirmation and a "
        "few useful key points; do not include session intent summaries or "
        "lengthy workflow reports."
    ),
)

GENERAL_ASSISTANT_UID = "__alto_general_assistant__"

USER_CHAT_AVATAR = "👤"
ASSISTANT_CHAT_AVATAR = "🤖"

SUPPORTED_IMAGE_MIME_TYPES = {
    "image/png",
    "image/jpeg",
    "image/jpg",
    "image/webp",
    "image/gif",
}

SUPPORTED_IMAGE_EXTENSIONS = {
    "png",
    "jpg",
    "jpeg",
    "webp",
    "gif",
}

ARTIFACT_MIME_TYPES = {
    ".bas": "text/x-vba",
    ".css": "text/css",
    ".js": "text/javascript",
    ".jsx": "text/javascript",
    ".ts": "text/typescript",
    ".tsx": "text/typescript",
    ".yaml": "application/yaml",
    ".yml": "application/yaml",
    ".csv": "text/csv",
    ".docx": (
        "application/vnd.openxmlformats-officedocument."
        "wordprocessingml.document"
    ),
    ".html": "text/html",
    ".json": "application/json",
    ".md": "text/markdown",
    ".pdf": "application/pdf",
    ".xls": "application/vnd.ms-excel",
    ".xlsb": "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
    ".png": "image/png",
    ".pptx": (
        "application/vnd.openxmlformats-officedocument."
        "presentationml.presentation"
    ),
    ".py": "text/x-python",
    ".txt": "text/plain",
    ".xlsm": (
        "application/vnd.ms-excel.sheet.macroEnabled.12"
    ),
    ".xlsx": (
        "application/vnd.openxmlformats-officedocument."
        "spreadsheetml.sheet"
    ),
    ".zip": "application/zip",
}

GENERATED_DOCUMENT_EXTENSIONS = (
    set(ARTIFACT_MIME_TYPES)
    - {".py", ".bas", ".css", ".js", ".jsx", ".ts", ".tsx"}
)

GENERATED_SOURCE_EXTENSIONS = {
    ".bas",
    ".css",
    ".js",
    ".jsx",
    ".json",
    ".md",
    ".py",
    ".ts",
    ".tsx",
    ".txt",
    ".yaml",
    ".yml",
}

SUPPORTED_LOCAL_CODE_EXTENSIONS = {
    *GENERATED_SOURCE_EXTENSIONS,
    ".html",
}

ALLOWED_IMPORT_ROOTS = {
    "collections",
    "csv",
    "datetime",
    "decimal",
    "io",
    "docx",
    "functools",
    "itertools",
    "json",
    "math",
    "numpy",
    "openpyxl",
    "pandas",
    "pathlib",
    "PIL",
    "pptx",
    "random",
    "reportlab",
    "statistics",
    "typing",
}

FORBIDDEN_NAMES = {
    "__builtins__",
    "__import__",
    "breakpoint",
    "compile",
    "eval",
    "exec",
    "globals",
    "help",
    "input",
    "locals",
    "memoryview",
    "open",
    "quit",
    "setattr",
    "delattr",
    "getattr",
    "vars",
}

FORBIDDEN_ATTRIBUTE_NAMES = {
    "chmod",
    "connect",
    "download",
    "exec",
    "kill",
    "open",
    "popen",
    "rename",
    "request",
    "rmdir",
    "rmtree",
    "send",
    "socket",
    "spawn",
    "startfile",
    "system",
    "unlink",
    "urlopen",
}

READABLE_INPUT_EXTENSIONS = {
    # Text and source files
    ".bas",
    ".bat",
    ".parquet",
    ".csv",
    ".css",
    ".html",
    ".ini",
    ".js",
    ".json",
    ".log",
    ".md",
    ".py",
    ".sql",
    ".toml",
    ".tsv",
    ".txt",
    ".xml",
    ".yaml",
    ".yml",

    # Microsoft Office
    ".docx",
    ".pdf",
    ".pptx",
    ".xls",
    ".xlsb",
    ".xlsm",
    ".xlsx",
}


DEFAULT_LOADER_FACTS = [
    (
        "AI assistants can combine language models, tools and knowledge bases "
        "to perform complete business workflows."
    ),
    (
        "ALTO Studio permissions are individual: available agents, tools and "
        "knowledge bases depend on the authenticated user."
    ),
    (
        "Agent responses are streamed progressively while ALTO Studio processes "
        "the conversation."
    ),
    (
        "Generated document code is validated before it is executed locally."
    ),
    (
        "Temporary Python scripts are removed automatically after document "
        "generation."
    ),
]


# =============================================================================
# DATA MODELS
# =============================================================================

@dataclass(frozen=True)
class AltoAgent:
    uid: str
    name: str
    description: str
    model_id: int | None
    conversation_starters: tuple[str, ...]
    tool_ids: tuple[int, ...]
    mcp_tool_ids: tuple[int, ...]
    knowledge_base_ids: tuple[int, ...]
    tool_labels: tuple[tuple[int, str], ...]
    mcp_tool_labels: tuple[tuple[int, str], ...]
    knowledge_base_labels: tuple[tuple[int, str], ...]



@dataclass(frozen=True)
class AltoModel:
    id: int
    name: str
    model_type: str
    supports_reasoning: bool


@dataclass(frozen=True)
class ChatAttachment:
    name: str
    mime_type: str
    data: bytes

    @property
    def size(self) -> int:
        return len(self.data)

    @property
    def data_url(self) -> str:
        encoded = base64.b64encode(
            self.data
        ).decode("ascii")

        return (
            f"data:{self.mime_type};"
            f"base64,{encoded}"
        )


@dataclass(frozen=True)
class AgentArtifact:
    name: str
    mime_type: str
    data: bytes | None
    source: str
    error: str = ""
    saved_path: str = ""

    @property
    def downloadable(self) -> bool:
        return bool(self.data)


@dataclass(frozen=True)
class GeneratedCodeCandidate:
    code: str
    source: str
    tool_name: str = ""


# =============================================================================
# EXCEPTIONS
# =============================================================================

class AltoStudioError(RuntimeError):
    """ALTO Studio API error."""


class UnsafeGeneratedCodeError(RuntimeError):
    """Generated Python code did not pass local validation."""


# =============================================================================
# WINDOWS CREDENTIAL MANAGER
# =============================================================================

CRED_TYPE_GENERIC = 1
CRED_PERSIST_LOCAL_MACHINE = 2
ERROR_NOT_FOUND = 1168


class FILETIME(ctypes.Structure):
    _fields_ = [
        ("dwLowDateTime", wintypes.DWORD),
        ("dwHighDateTime", wintypes.DWORD),
    ]


class CREDENTIALW(ctypes.Structure):
    _fields_ = [
        ("Flags", wintypes.DWORD),
        ("Type", wintypes.DWORD),
        ("TargetName", wintypes.LPWSTR),
        ("Comment", wintypes.LPWSTR),
        ("LastWritten", FILETIME),
        ("CredentialBlobSize", wintypes.DWORD),
        (
            "CredentialBlob",
            ctypes.POINTER(ctypes.c_ubyte),
        ),
        ("Persist", wintypes.DWORD),
        ("AttributeCount", wintypes.DWORD),
        ("Attributes", ctypes.c_void_p),
        ("TargetAlias", wintypes.LPWSTR),
        ("UserName", wintypes.LPWSTR),
    ]


PCREDENTIALW = ctypes.POINTER(CREDENTIALW)


def _credential_manager_available() -> bool:
    return (
        os.name == "nt"
        and hasattr(ctypes, "WinDLL")
    )


def _advapi32() -> Any:
    if not _credential_manager_available():
        raise RuntimeError(
            "Windows Credential Manager is available only on Windows."
        )

    library = ctypes.WinDLL(
        "Advapi32.dll",
        use_last_error=True,
    )

    library.CredWriteW.argtypes = [
        ctypes.POINTER(CREDENTIALW),
        wintypes.DWORD,
    ]
    library.CredWriteW.restype = wintypes.BOOL

    library.CredReadW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.POINTER(PCREDENTIALW),
    ]
    library.CredReadW.restype = wintypes.BOOL

    library.CredDeleteW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
    ]
    library.CredDeleteW.restype = wintypes.BOOL

    library.CredFree.argtypes = [
        ctypes.c_void_p,
    ]
    library.CredFree.restype = None

    return library


def save_token_to_windows_credential_manager(
    token: str,
) -> None:
    clean_token = str(
        token or ""
    ).strip()

    if not clean_token:
        raise ValueError(
            "The ALTO Studio token is empty."
        )

    token_blob = clean_token.encode(
        "utf-16-le"
    )

    if len(token_blob) > 2560:
        raise ValueError(
            "The token is too large for Windows Credential Manager."
        )

    blob_buffer = ctypes.create_string_buffer(
        token_blob
    )

    credential = CREDENTIALW()
    credential.Flags = 0
    credential.Type = CRED_TYPE_GENERIC
    credential.TargetName = ALTO_CREDENTIAL_TARGET
    credential.Comment = (
        "ALTO Studio token for Alpha Fixed Income Dashboard"
    )
    credential.CredentialBlobSize = len(
        token_blob
    )
    credential.CredentialBlob = ctypes.cast(
        blob_buffer,
        ctypes.POINTER(ctypes.c_ubyte),
    )
    credential.Persist = (
        CRED_PERSIST_LOCAL_MACHINE
    )
    credential.AttributeCount = 0
    credential.Attributes = None
    credential.TargetAlias = None
    credential.UserName = getpass.getuser()

    library = _advapi32()

    if not library.CredWriteW(
        ctypes.byref(credential),
        0,
    ):
        raise ctypes.WinError(
            ctypes.get_last_error()
        )


def read_token_from_windows_credential_manager() -> str:
    if not _credential_manager_available():
        return ""

    library = _advapi32()
    credential_pointer = PCREDENTIALW()

    success = library.CredReadW(
        ALTO_CREDENTIAL_TARGET,
        CRED_TYPE_GENERIC,
        0,
        ctypes.byref(
            credential_pointer
        ),
    )

    if not success:
        error_code = ctypes.get_last_error()

        if error_code == ERROR_NOT_FOUND:
            return ""

        raise ctypes.WinError(
            error_code
        )

    try:
        credential = (
            credential_pointer.contents
        )

        if (
            not credential.CredentialBlob
            or credential.CredentialBlobSize <= 0
        ):
            return ""

        token_bytes = ctypes.string_at(
            credential.CredentialBlob,
            credential.CredentialBlobSize,
        )

        return token_bytes.decode(
            "utf-16-le",
            errors="strict",
        ).strip()

    finally:
        library.CredFree(
            credential_pointer
        )


def delete_token_from_windows_credential_manager() -> bool:
    if not _credential_manager_available():
        return False

    library = _advapi32()

    if library.CredDeleteW(
        ALTO_CREDENTIAL_TARGET,
        CRED_TYPE_GENERIC,
        0,
    ):
        return True

    error_code = ctypes.get_last_error()

    if error_code == ERROR_NOT_FOUND:
        return False

    raise ctypes.WinError(
        error_code
    )


def get_local_alto_token() -> tuple[str, str]:
    """
    Retourne le token disponible.

    Priorité :
    1. token temporairement conservé dans la session Streamlit ;
    2. variable d'environnement ;
    3. Windows Credential Manager.

    Le token de session est prioritaire afin de permettre à l'utilisateur
    de remplacer immédiatement un token expiré ou invalide, y compris
    lorsqu'un ancien token est encore défini dans l'environnement.
    """
    session_token = str(
        st.session_state.get(
            "_ai_token_override",
            "",
        )
        or ""
    ).strip()

    if session_token:
        return (
            session_token,
            "session",
        )

    environment_token = os.environ.get(
        ALTO_TOKEN_ENV_NAME,
        "",
    ).strip()

    if environment_token:
        return (
            environment_token,
            "environment",
        )

    try:
        local_token = (
            read_token_from_windows_credential_manager()
        )
    except Exception as exc:
        print(
            (
                "[ai-assistant] "
                f"Credential Manager read error: {exc}"
            ),
            file=sys.stderr,
        )
        local_token = ""

    if local_token:
        return (
            local_token,
            "windows_credential_manager",
        )

    return "", ""

# =============================================================================
# ALTO STUDIO CLIENT
# =============================================================================

def _extract_id_label_pairs(
    values: Any,
    *,
    default_label: str = "Tool",
) -> tuple[
    tuple[int, ...],
    tuple[tuple[int, str], ...],
]:
    """
    Extrait les IDs et libellés des tools, MCP tools ou knowledge bases.

    Formats acceptés :
    - 12
    - "12"
    - {"id": 12, "name": "Web Browsing"}
    - {"pk": 12, "display_name": "Web Browsing"}
    """
    ids: list[int] = []
    labels: list[tuple[int, str]] = []

    if not isinstance(values, list):
        return (), ()

    for item in values:
        item_id: int | None = None
        item_name = ""

        if isinstance(item, int):
            item_id = item

        elif isinstance(item, str):
            try:
                item_id = int(item)
            except ValueError:
                continue

        elif isinstance(item, dict):
            raw_id = (
                item.get("id")
                or item.get("pk")
                or item.get("tool_id")
                or item.get("knowledge_base_id")
            )

            try:
                item_id = int(raw_id)
            except (TypeError, ValueError):
                continue

            nested_knowledge_base = item.get("knowledge_base")
            if not isinstance(nested_knowledge_base, dict):
                nested_knowledge_base = {}

            item_name = str(
                item.get("name")
                or item.get("display_name")
                or item.get("label")
                or item.get("title")
                or item.get("slug")
                or item.get("knowledge_base_name")
                or item.get("knowledgeBaseName")
                or item.get("kb_name")
                or nested_knowledge_base.get("name")
                or nested_knowledge_base.get("display_name")
                or ""
            ).strip()

        if item_id is None or item_id in ids:
            continue

        if not item_name:
            item_name = f"{default_label} {item_id}"

        ids.append(item_id)
        labels.append(
            (
                item_id,
                item_name,
            )
        )

    return (
        tuple(ids),
        tuple(labels),
    )


class AltoStudioClient:
    def __init__(
        self,
        token: str,
        *,
        base_url: str = STUDIO_AI_URL,
        verify_ssl: bool = AI_VERIFY_SSL,
    ) -> None:
        clean_token = str(token or "").strip()

        if not clean_token:
            raise ValueError("Missing ALTO Studio token.")

        self.base_url = base_url.rstrip("/")

        retry = Retry(
            total=2,
            connect=2,
            read=0,
            backoff_factor=0.35,
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=frozenset(
                {"GET", "POST", "DELETE"}
            ),
            raise_on_status=False,
        )

        adapter = HTTPAdapter(
            max_retries=retry,
            pool_connections=16,
            pool_maxsize=16,
        )

        self.session = requests.Session()
        self.session.verify = verify_ssl
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

        self.session.headers.update(
            {
                "Authorization": f"Bearer {clean_token}",
                "Accept": "application/json",
                "User-Agent": (
                    "Alpha-Fixed-Income-Dashboard/AI-Assistant"
                ),
            }
        )

    @staticmethod
    def _extract_model_id(
        value: Any,
    ) -> int | None:
        if value is None:
            return None

        if isinstance(value, (int, float)):
            try:
                return int(value)
            except (TypeError, ValueError):
                return None

        if isinstance(value, dict):
            for key in (
                "id",
                "chat_model_id",
                "model_id",
                "pk",
            ):
                raw_value = value.get(key)

                if raw_value is None:
                    continue

                try:
                    return int(raw_value)
                except (TypeError, ValueError):
                    continue

        return None

    @staticmethod
    def _extract_model_name(
        payload: dict[str, Any],
    ) -> str:
        return str(
            payload.get("name")
            or payload.get("display_name")
            or payload.get("deployment_name")
            or payload.get("model_name")
            or payload.get("slug")
            or f"Model {payload.get('id', '')}"
        ).strip()

    @staticmethod
    def _model_supports_reasoning(
        payload: dict[str, Any],
    ) -> bool:
        explicit = payload.get("supports_reasoning")

        if isinstance(explicit, bool):
            return explicit

        model_description = " ".join(
            str(payload.get(key) or "")
            for key in (
                "name",
                "display_name",
                "deployment_name",
                "model_name",
                "model_type",
                "type",
            )
        ).casefold()

        return any(
            marker in model_description
            for marker in (
                "reasoning",
                "luna",
                "o1",
                "o3",
                "o4",
            )
        )

    def _raise_for_status(
        self,
        response: requests.Response,
    ) -> None:
        if response.status_code < 400:
            return

        try:
            payload = response.json()

            if isinstance(payload, dict):
                detail = (
                    payload.get("detail")
                    or payload.get("message")
                    or payload.get("error")
                    or str(payload)
                )
            else:
                detail = str(payload)

        except Exception:
            detail = response.text[:500].strip()

        raise AltoStudioError(
            f"ALTO Studio API error {response.status_code}: "
            f"{detail or 'Empty response'}"
        )

    def get_default_model(
        self,
    ) -> dict[str, Any]:
        response = self.session.get(
            f"{self.base_url}/conversation/models/default/",
            timeout=(AI_CONNECT_TIMEOUT, 30),
        )

        self._raise_for_status(response)
        payload = response.json()

        if not isinstance(payload, dict):
            raise AltoStudioError(
                "Invalid default model response."
            )

        return payload

    def list_models(
        self,
        default_model: dict[str, Any],
    ) -> list[AltoModel]:
        raw_models: list[dict[str, Any]] = [
            default_model
        ]

        next_url: str | None = (
            f"{self.base_url}/conversation/models/"
        )
        page_count = 0

        while (
            next_url
            and page_count < AI_MAX_MODEL_PAGES
        ):
            try:
                response = self.session.get(
                    next_url,
                    timeout=(AI_CONNECT_TIMEOUT, 30),
                )

                if response.status_code in {404, 405}:
                    break

                self._raise_for_status(response)
                payload = response.json()

            except Exception as exc:
                print(
                    f"[ai-assistant] Unable to list models: {exc}",
                    file=sys.stderr,
                )
                break

            if isinstance(payload, dict):
                page_models = payload.get(
                    "results",
                    payload.get("data", []),
                )

                next_value = payload.get("next")

                next_url = (
                    str(next_value)
                    if next_value
                    else None
                )

            elif isinstance(payload, list):
                page_models = payload
                next_url = None

            else:
                break

            if isinstance(page_models, list):
                raw_models.extend(
                    item
                    for item in page_models
                    if isinstance(item, dict)
                )

            page_count += 1

        models_by_id: dict[int, AltoModel] = {}

        for raw_model in raw_models:
            model_id = self._extract_model_id(
                raw_model
            )

            if model_id is None:
                continue

            models_by_id[model_id] = AltoModel(
                id=model_id,
                name=(
                    self._extract_model_name(raw_model)
                    or f"Model {model_id}"
                ),
                model_type=str(
                    raw_model.get("type")
                    or raw_model.get("model_type")
                    or ""
                ).strip(),
                supports_reasoning=(
                    self._model_supports_reasoning(
                        raw_model
                    )
                ),
            )

        return sorted(
            models_by_id.values(),
            key=lambda model: (
                model.name.casefold(),
                model.id,
            ),
        )

    def get_agent(
        self,
        agent_uid: str,
    ) -> dict[str, Any]:
        cache_key = f"_ai_agent_details_{agent_uid}"
        cached = st.session_state.get(cache_key)
        now = time.time()

        if (
            isinstance(cached, dict)
            and now - float(cached.get("timestamp", 0))
            <= AI_REMOTE_AGENTS_CACHE_TTL_SECONDS
            and isinstance(cached.get("payload"), dict)
        ):
            return cached["payload"]

        response = self.session.get(
            (
                f"{self.base_url}/studio-bots/"
                f"{agent_uid}/"
            ),
            timeout=(AI_CONNECT_TIMEOUT, 45),
        )

        self._raise_for_status(response)
        payload = response.json()

        if not isinstance(payload, dict):
            raise AltoStudioError(
                "Invalid agent details response."
            )

        st.session_state[cache_key] = {
            "timestamp": now,
            "payload": payload,
        }

        return payload

    def list_agents(
        self,
    ) -> list[AltoAgent]:
        agents: list[AltoAgent] = []

        next_url: str | None = (
            f"{self.base_url}/studio-bots/"
        )
        page_count = 0

        while (
            next_url
            and page_count < AI_MAX_AGENT_PAGES
        ):
            response = self.session.get(
                next_url,
                timeout=(AI_CONNECT_TIMEOUT, 45),
            )

            self._raise_for_status(response)
            payload = response.json()

            if isinstance(payload, dict):
                raw_agents = payload.get(
                    "results",
                    payload.get("data", []),
                )

                next_value = payload.get("next")

                next_url = (
                    str(next_value)
                    if next_value
                    else None
                )

            elif isinstance(payload, list):
                raw_agents = payload
                next_url = None

            else:
                raise AltoStudioError(
                    "Invalid agents response."
                )

            if not isinstance(raw_agents, list):
                raw_agents = []

            for item in raw_agents:
                if not isinstance(item, dict):
                    continue
                # Certaines versions de l'API retournent une liste
                # d'agents sans les détails des tools. Dans ce cas,
                # on charge l'objet agent complet.
                uid = str(
                    item.get("uid") or ""
                ).strip()

                agent_capabilities_are_incomplete = not any(
                    item.get(field)
                    for field in (
                        "tools",
                        "mcp_tools",
                        "knowledge_bases",
                    )
                )

                if uid and agent_capabilities_are_incomplete:

                    try:
                        detailed_agent = self.get_agent(
                            uid
                        )

                        item = {
                            **item,
                            **detailed_agent,
                        }

                    except Exception as exc:
                        print(
                            (
                                "[ai-assistant] Unable to load "
                                f"agent details for {uid}: {exc}"
                            ),
                            file=sys.stderr,
                        )

                uid = str(
                    item.get("uid") or ""
                ).strip()

                name = str(
                    item.get("name") or ""
                ).strip()

                if not uid or not name:
                    continue

                starters: list[str] = []

                for starter in (
                    item.get(
                        "conversation_starters",
                        [],
                    )
                    or []
                ):
                    if isinstance(starter, str):
                        starter_text = starter.strip()

                    elif isinstance(starter, dict):
                        starter_text = str(
                            starter.get("text")
                            or starter.get("content")
                            or starter.get("message")
                            or ""
                        ).strip()

                    else:
                        starter_text = ""

                    if starter_text:
                        starters.append(starter_text)

                tool_ids, tool_labels = (
                    _extract_id_label_pairs(
                        item.get("tools", []),
                        default_label="Tool",
                    )
                )

                mcp_tool_ids, mcp_tool_labels = (
                    _extract_id_label_pairs(
                        item.get("mcp_tools", []),
                        default_label="MCP Tool",
                    )
                )

                (
                    knowledge_base_ids,
                    knowledge_base_labels,
                ) = _extract_id_label_pairs(
                    item.get("knowledge_bases", []),
                    default_label="Knowledge Base",
                )

                agents.append(
                    AltoAgent(
                        uid=uid,
                        name=name,
                        tool_ids=tool_ids,
                        mcp_tool_ids=mcp_tool_ids,
                        knowledge_base_ids=knowledge_base_ids,
                        knowledge_base_labels=knowledge_base_labels,
                        tool_labels=tool_labels,
                        mcp_tool_labels=mcp_tool_labels,
                        description=str(
                            item.get("description")
                            or item.get(
                                "short_description"
                            )
                            or item.get(
                                "prompt_instructions"
                            )
                            or ""
                        ).strip(),
                        model_id=self._extract_model_id(
                            item.get(
                                "default_chat_model"
                            )
                        ),
                        conversation_starters=tuple(
                            starters[:6]
                        ),
                    )
                )

            page_count += 1

        return sorted(
            agents,
            key=lambda agent: agent.name.casefold(),
        )

    
    def web_search(
        self,
        query: str,
        *,
        topic: str = "general",
    ) -> dict[str, Any]:
        """
        Lance une recherche Tavily via le Studio LLM Gateway.

        Cette recherche ne dépend pas des tools associés aux agents.
        Elle utilise le même Bearer token Studio.
        """
        clean_query = str(query or "").strip()

        if not clean_query:
            raise ValueError(
                "The Web search query is empty."
            )

        if not AI_TAVILY_USE_CASE_ID:
            raise ValueError(
                "ALTO_TAVILY_USE_CASE_ID is not configured."
            )

        search_url = (
            f"{AI_TAVILY_GATEWAY_URL}"
            f"/usecase/{AI_TAVILY_USE_CASE_ID}"
            f"/providers/tavily/search/models/"
            f"{AI_TAVILY_MODEL_NAME}"
        )

        response = self.session.post(
            search_url,
            json={
                "query": clean_query,
                "max_results": AI_TAVILY_MAX_RESULTS,
                "search_depth": AI_TAVILY_SEARCH_DEPTH,
                "topic": topic,
                "include_answer": True,
                "include_raw_content": "markdown",
                "include_images": False,
            },
            headers={
                "Accept": "application/json",
                "Content-Type": "application/json",
            },
            timeout=(
                AI_CONNECT_TIMEOUT,
                AI_TAVILY_TIMEOUT,
            ),
        )

        self._raise_for_status(response)

        payload = response.json()

        if not isinstance(payload, dict):
            raise AltoStudioError(
                "Invalid Tavily Web Search response."
            )

        return payload

    def list_conversations(
        self,
        max_pages: int = 5,
    ) -> list[dict[str, Any]]:
        conversations: list[dict[str, Any]] = []

        next_url: str | None = (
            f"{self.base_url}/conversation/conversations/"
        )

        page_count = 0

        while next_url and page_count < max_pages:
            response = self.session.get(
                next_url,
                timeout=(AI_CONNECT_TIMEOUT, 45),
            )

            # L'historique distant reste optionnel.
            if response.status_code in {
                404,
                405,
            }:
                return []

            self._raise_for_status(response)
            payload = response.json()

            if isinstance(payload, dict):
                raw_conversations = payload.get(
                    "results",
                    payload.get("data", []),
                )

                next_value = payload.get("next")

                next_url = (
                    str(next_value)
                    if next_value
                    else None
                )

            elif isinstance(payload, list):
                raw_conversations = payload
                next_url = None

            else:
                return []

            if isinstance(raw_conversations, list):
                conversations.extend(
                    conversation
                    for conversation in raw_conversations
                    if isinstance(conversation, dict)
                    and conversation.get("id")
                )

            page_count += 1

        return conversations

    def create_conversation(
        self,
        *,
        name: str,
        agent_uid: str | None,
        selected_model_id: int,
        temperature: float,
        reasoning_effort: str,
        use_memory: bool,
        system_prompt: str,
    ) -> dict[str, Any]:
        config: dict[str, Any] = {
            "temperature": float(temperature),
            "use_memory": bool(use_memory),
            "tools": list(
                st.session_state.get(
                    "ai_selected_tool_ids",
                    [],
                )
            ),
            "mcp_tools": list(
                st.session_state.get(
                    "ai_selected_mcp_tool_ids",
                    [],
                )
            ),
            "knowledge_base_ids": list(
                st.session_state.get(
                    "ai_selected_kb_ids",
                    [],
                )
            ),
        }

        if reasoning_effort:
            config[
                "reasoning_effort"
            ] = reasoning_effort

        if system_prompt.strip():
            config["prompt"] = (
                system_prompt.strip()
            )

        payload: dict[str, Any] = {
            "name": name,
            "chat_model_id": int(
                selected_model_id
            ),
            "config": config,
        }

        if agent_uid:
            payload["studio_bot"] = agent_uid

        response = self.session.post(
            f"{self.base_url}/conversation/conversations/",
            json=payload,
            timeout=(AI_CONNECT_TIMEOUT, 45),
        )

        self._raise_for_status(response)
        conversation = response.json()

        if (
            not isinstance(conversation, dict)
            or not conversation.get("id")
        ):
            raise AltoStudioError(
                "Conversation ID is missing."
            )

        return conversation

    def stream_conversation(
        self,
        *,
        conversation_id: str,
        payload: dict[str, Any],
    ) -> Generator[dict[str, Any], None, None]:
        endpoint = (
            f"{self.base_url}/conversation/conversations/"
            f"{conversation_id}/conversation-v2/"
        )

        with self.session.post(
            endpoint,
            json=payload,
            stream=True,
            headers={
                "Accept": "text/event-stream",
                "Content-Type": "application/json",
            },
            timeout=(
                AI_CONNECT_TIMEOUT,
                AI_READ_TIMEOUT,
            ),
        ) as response:
            self._raise_for_status(response)

            for raw_line in response.iter_lines():
                if (
                    not raw_line
                    or raw_line.startswith(b":")
                    or not raw_line.startswith(b"data:")
                ):
                    continue

                raw_data = raw_line[
                    len(b"data:"):
                ].strip()

                if (
                    not raw_data
                    or raw_data == b"[DONE]"
                ):
                    continue

                try:
                    event = json.loads(
                        raw_data.decode("utf-8")
                    )
                except (
                    UnicodeDecodeError,
                    json.JSONDecodeError,
                ):
                    continue

                if isinstance(event, dict):
                    _log_agui_event(event)
                    yield event

# =============================================================================
# CHAT ATTACHMENTS
# =============================================================================

def _uploaded_file_to_attachment(
    uploaded_file: Any,
) -> ChatAttachment:
    name = str(
        getattr(
            uploaded_file,
            "name",
            "image",
        )
    ).strip()

    mime_type = str(
        getattr(
            uploaded_file,
            "type",
            "",
        )
        or mimetypes.guess_type(name)[0]
        or "application/octet-stream"
    ).lower()

    if mime_type not in SUPPORTED_IMAGE_MIME_TYPES:
        raise ValueError(
            f"Unsupported image format: {mime_type}"
        )

    if hasattr(uploaded_file, "getvalue"):
        data = uploaded_file.getvalue()
    else:
        data = uploaded_file.read()

    if not isinstance(data, bytes):
        data = bytes(data)

    if (
        len(data)
        > AI_MAX_IMAGE_SIZE_MB
        * 1024
        * 1024
    ):
        raise ValueError(
            f"{name} exceeds the "
            f"{AI_MAX_IMAGE_SIZE_MB} MB limit."
        )

    return ChatAttachment(
        name=name,
        mime_type=mime_type,
        data=data,
    )


def _extract_chat_input(
    chat_value: Any,
) -> tuple[str, list[ChatAttachment]]:
    """
    Extrait le texte et les fichiers retournés par st.chat_input().
    """
    if chat_value is None:
        return "", []

    if isinstance(chat_value, str):
        return chat_value.strip(), []

    if isinstance(chat_value, dict):
        text = str(
            chat_value.get("text")
            or chat_value.get("content")
            or ""
        ).strip()

        raw_files = (
            chat_value.get("files")
            or []
        )

    else:
        text = str(
            getattr(
                chat_value,
                "text",
                "",
            )
            or ""
        ).strip()

        raw_files = (
            getattr(
                chat_value,
                "files",
                None,
            )
            or []
        )

    attachments = [
        _uploaded_file_to_attachment(
            uploaded_file
        )
        for uploaded_file in raw_files
    ]

    total_size = sum(
        attachment.size
        for attachment in attachments
    )

    if (
        total_size
        > AI_MAX_TOTAL_IMAGES_SIZE_MB
        * 1024
        * 1024
    ):
        raise ValueError(
            "The total image size exceeds "
            f"{AI_MAX_TOTAL_IMAGES_SIZE_MB} MB."
        )

    return text, attachments


def _serialize_attachments(
    attachments: Sequence[
        ChatAttachment
    ],
) -> list[dict[str, Any]]:
    return [
        {
            "name": attachment.name,
            "mime_type": (
                attachment.mime_type
            ),
            "data": attachment.data,
        }
        for attachment in attachments
    ]


def _deserialize_attachments(
    attachments: Sequence[
        dict[str, Any]
    ],
) -> list[ChatAttachment]:
    output: list[ChatAttachment] = []

    for attachment in attachments:
        if not isinstance(
            attachment,
            dict,
        ):
            continue

        data = attachment.get("data")

        if not isinstance(data, bytes):
            continue

        output.append(
            ChatAttachment(
                name=str(
                    attachment.get("name")
                    or "image"
                ),
                mime_type=str(
                    attachment.get("mime_type")
                    or "application/octet-stream"
                ),
                data=data,
            )
        )

    return output

# =============================================================================
# LOCAL SETTINGS
# =============================================================================

def _read_ai_settings() -> dict[str, Any]:
    if not AI_SETTINGS_FILE.exists():
        return {}

    try:
        payload = json.loads(
            AI_SETTINGS_FILE.read_text(
                encoding="utf-8",
            )
        )

        return (
            payload
            if isinstance(payload, dict)
            else {}
        )

    except Exception:
        return {}


def _write_ai_settings(
    settings: dict[str, Any],
) -> None:
    AI_SETTINGS_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_path = (
        AI_SETTINGS_FILE.with_name(
            f".{AI_SETTINGS_FILE.name}."
            f"{uuid.uuid4().hex}.tmp"
        )
    )

    try:
        temporary_path.write_text(
            json.dumps(
                settings,
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

        os.replace(
            temporary_path,
            AI_SETTINGS_FILE,
        )

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass


def _saved_output_folder() -> str:
    settings = _read_ai_settings()

    return str(
        settings.get(
            "output_folder",
            AI_DEFAULT_OUTPUT_FOLDER,
        )
        or ""
    )

def _saved_input_folder() -> str:
    settings = _read_ai_settings()

    return str(
        settings.get(
            "input_folder",
            AI_DEFAULT_INPUT_FOLDER,
        )
        or ""
    )

def _saved_auto_prompt() -> str:
    settings = _read_ai_settings()

    return str(
        settings.get(
            "auto_prompt",
            "",
        )
        or ""
    )

def _save_auto_prompt_callback() -> None:
    auto_prompt = str(
        st.session_state.get(
            "ai_auto_prompt",
            "",
        )
        or ""
    ).strip()

    settings = _read_ai_settings()
    settings["auto_prompt"] = auto_prompt

    _write_ai_settings(
        settings
    )

    _reset_ai_conversation_after_settings_change()

def _save_input_folder_callback() -> None:
    raw_path = str(
        st.session_state.get(
            "ai_input_folder",
            "",
        )
        or ""
    ).strip().strip('"')

    settings = _read_ai_settings()
    settings["input_folder"] = raw_path

    _write_ai_settings(
        settings
    )

    _reset_ai_conversation()

def _input_folder() -> Path:
    raw_path = str(
        st.session_state.get(
            "ai_input_folder",
            "",
        )
        or ""
    ).strip().strip('"')

    if not raw_path:
        raise ValueError(
            "Specify an input folder in Advanced parameters."
        )

    path = Path(
        os.path.expandvars(
            os.path.expanduser(
                raw_path
            )
        )
    ).resolve()

    if not path.exists():
        raise FileNotFoundError(
            f"Input folder does not exist: {path}"
        )

    if not path.is_dir():
        raise NotADirectoryError(
            f"Input path is not a folder: {path}"
        )

    return path

def _save_output_folder_callback() -> None:
    raw_path = str(
        st.session_state.get(
            "ai_output_folder",
            "",
        )
        or ""
    ).strip().strip('"')

    settings = _read_ai_settings()
    settings["output_folder"] = raw_path

    _write_ai_settings(
        settings
    )

    _reset_ai_conversation()


def _output_folder() -> Path:
    raw_path = str(
        st.session_state.get(
            "ai_output_folder",
            "",
        )
        or ""
    ).strip().strip('"')

    if not raw_path:
        raise ValueError(
            "Specify an output folder in Advanced parameters."
        )

    expanded_path = os.path.expandvars(
        os.path.expanduser(
            raw_path
        )
    )

    output_folder = Path(
        expanded_path
    ).resolve()

    if not output_folder.exists():
        raise FileNotFoundError(
            f"Output folder does not exist: {output_folder}"
        )

    if not output_folder.is_dir():
        raise NotADirectoryError(
            f"Output path is not a folder: {output_folder}"
        )

    # Test a real write because some mapped-network folders can exist
    # while remaining read-only.
    test_path = (
        output_folder
        / f".alto_write_test_{uuid.uuid4().hex}.tmp"
    )

    try:
        test_path.write_bytes(b"test")
    finally:
        try:
            test_path.unlink(
                missing_ok=True,
            )
        except OSError:
            pass

    return output_folder

def _input_folder_manifest() -> list[str]:
    root = _input_folder()

    try:
        folder_mtime = root.stat().st_mtime_ns
    except OSError:
        folder_mtime = 0

    cached = st.session_state.get(
        "_ai_input_folder_manifest_cache"
    )

    if (
        isinstance(cached, dict)
        and cached.get("path") == str(root)
        and cached.get("mtime") == folder_mtime
        and isinstance(cached.get("files"), list)
    ):
        return list(cached["files"])

    files: list[str] = []

    for path in root.rglob("*"):
        if (
            path.is_file()
            and path.suffix.casefold()
            in READABLE_INPUT_EXTENSIONS
        ):
            files.append(
                str(
                    path.relative_to(root)
                )
            )

        if len(files) >= 200:
            break

    files = sorted(
        files,
        key=str.casefold,
    )

    st.session_state[
        "_ai_input_folder_manifest_cache"
    ] = {
        "path": str(root),
        "mtime": folder_mtime,
        "count": len(files),
        "files": files,
    }

    return files

def _resolve_input_file(
    relative_path: str,
) -> Path:
    root = _input_folder()
    target = (
        root
        / relative_path
    ).resolve()

    try:
        target.relative_to(root)
    except ValueError as exc:
        raise PermissionError(
            "Access outside the input folder is forbidden."
        ) from exc

    if not target.is_file():
        raise FileNotFoundError(
            relative_path
        )

    return target

def _extract_local_action(
    assistant_text: str,
) -> dict[str, Any] | None:
    """
    Détecte une action locale JSON retournée par l'assistant.

    Actions prises en charge :
    - read_input_file
    - write_output_file

    Le JSON peut être brut ou placé dans un bloc Markdown ```json.
    """
    text = str(
        assistant_text or ""
    ).strip()

    if not text:
        return None

    fenced_match = re.fullmatch(
        r"```(?:json)?\s*(.*?)\s*```",
        text,
        flags=re.IGNORECASE | re.DOTALL,
    )

    if fenced_match:
        text = fenced_match.group(1).strip()

    candidates = [text]

    # Certains modèles répètent exactement la même action JSON dans la
    # même réponse. On accepte le premier objet JSON complet et ignorons
    # le doublon résiduel afin de poursuivre le workflow local.
    try:
        decoded, _ = json.JSONDecoder().raw_decode(text)
        if isinstance(decoded, dict):
            candidates.insert(0, json.dumps(decoded))
    except json.JSONDecodeError:
        pass

    # Fallback lorsque le modèle ajoute une courte phrase autour du JSON.
    object_match = re.search(
        r"\{[\s\S]*\}",
        text,
    )

    if (
        object_match
        and object_match.group(0) != text
    ):
        candidates.append(
            object_match.group(0)
        )

    for candidate in candidates:
        try:
            payload = json.loads(
                candidate
            )
        except json.JSONDecodeError:
            continue

        if not isinstance(payload, dict):
            continue

        action = str(
            payload.get("action") or ""
        ).strip()

        if action in {
            "read_input_file",
            "write_output_file",
            "apply_python_replacements",
            "error",
        }:
            return payload

    return None

def _is_large_python_output_refusal(
    assistant_text: str,
) -> bool:
    """
    Détecte un refus textuel du modèle lié à la taille du fichier Python.

    Le modèle peut répondre en texte libre au lieu de retourner une action
    JSON {"action": "error", ...}. Dans ce cas, le workflow doit lui rappeler
    d'utiliser apply_python_replacements.
    """
    normalized_text = re.sub(
        r"\s+",
        " ",
        str(assistant_text or "").casefold(),
    ).strip()

    if not normalized_text:
        return False

    refusal_markers = (
        "unable to generate the complete modified source",
        "unable to generate the complete source",
        "unable to return the complete file",
        "complete modified source file",
        "current response context",
        "exceeds the response context",
        "exceeds the output capacity",
        "exceeds the generation capacity",
        "cannot return the complete file",
        "cannot generate the complete file",
        "file is too large",
        "source is too large",
        "fichier complet",
        "source complète",
        "capacité maximale de génération",
        "dépasse la capacité",
        "sortie tronquée",
        "write_output_file",
    )

    size_or_context_markers = (
        "capacity",
        "context",
        "too large",
        "complete",
        "complet",
        "taille",
        "capacité",
        "truncate",
        "tronqu",
        "output",
        "sortie",
        "response",
        "réponse",
    )

    explicit_refusal = any(
        marker in normalized_text
        for marker in refusal_markers
    )

    generic_refusal = (
        any(
            marker in normalized_text
            for marker in (
                "unable",
                "cannot",
                "impossible",
                "je ne peux pas",
                "aucun fichier",
                "no file",
            )
        )
        and any(
            marker in normalized_text
            for marker in size_or_context_markers
        )
    )

    return explicit_refusal or generic_refusal

def _read_docx_text(path: Path) -> str:
    try:
        from docx import Document
    except ImportError as exc:
        raise RuntimeError(
            "DOCX support requires python-docx."
        ) from exc

    from docx import Document

    document = Document(str(path))


    parts: list[str] = []

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()

        if text:
            parts.append(text)

    for table in document.tables:
        for row in table.rows:
            cells = [
                cell.text.strip()
                for cell in row.cells
            ]

            if any(cells):
                parts.append(
                    " | ".join(cells)
                )

    return "\n".join(parts)


def _read_pptx_text(path: Path) -> str:
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise RuntimeError(
            "PPTX support requires python-pptx."
        ) from exc

    from pptx import Presentation

    presentation = Presentation(str(path))


    parts: list[str] = []

    for slide_index, slide in enumerate(
        presentation.slides,
        start=1,
    ):
        slide_parts: list[str] = []

        for shape in slide.shapes:
            if not hasattr(shape, "text"):
                continue

            text = str(shape.text or "").strip()

            if text:
                slide_parts.append(text)

        if slide_parts:
            parts.append(
                (
                    f"[Slide {slide_index}]\n"
                    + "\n".join(slide_parts)
                )
            )

    return "\n\n".join(parts)

def _read_legacy_excel_text(
    path: Path,
    *,
    engine: str,
) -> str:
    """
    Lit un classeur Excel ancien ou binaire avec pandas.

    Engines :
    - .xls  -> xlrd
    - .xlsb -> pyxlsb

    La lecture est limitée à 5 000 lignes et 250 colonnes par feuille.
    """
    try:
        excel_file = pd.ExcelFile(
            path,
            engine=engine,
        )
    except ImportError as exc:
        package_name = (
            "xlrd"
            if engine == "xlrd"
            else "pyxlsb"
        )

        raise RuntimeError(
            (
                f"Reading {path.suffix} files requires "
                f"the '{package_name}' package."
            )
        ) from exc
    except Exception as exc:
        raise RuntimeError(
            f"Unable to open Excel file '{path.name}': {exc}"
        ) from exc

    parts: list[str] = []

    try:
        for sheet_name in excel_file.sheet_names:
            parts.append(
                f"[Sheet: {sheet_name}]"
            )

            try:
                dataframe = pd.read_excel(
                    excel_file,
                    sheet_name=sheet_name,
                    header=None,
                    dtype=object,
                    nrows=5000,
                )
            except Exception as exc:
                parts.append(
                    f"[Unable to read sheet: {exc}]"
                )
                continue

            if dataframe.empty:
                parts.append("[Empty sheet]")
                continue

            dataframe = dataframe.iloc[
                :5000,
                :250,
            ]

            for row in dataframe.itertuples(
                index=False,
                name=None,
            ):
                values: list[str] = []

                for value in row:
                    try:
                        is_missing = bool(
                            pd.isna(value)
                        )
                    except (TypeError, ValueError):
                        is_missing = False

                    values.append(
                        ""
                        if is_missing
                        else str(value).strip()
                    )

                if any(values):
                    parts.append(
                        " | ".join(values)
                    )

            if len(dataframe) >= 5000:
                parts.append(
                    "[Sheet truncated after 5000 rows]"
                )

            if dataframe.shape[1] >= 250:
                parts.append(
                    "[Sheet truncated after 250 columns]"
                )

    finally:
        excel_file.close()

    return "\n".join(parts)


def _read_excel_text(path: Path) -> str:
    from openpyxl import load_workbook

    workbook = load_workbook(
        path,
        read_only=True,
        data_only=True,
    )

    parts: list[str] = []

    try:
        for worksheet in workbook.worksheets:
            parts.append(
                f"[Sheet: {worksheet.title}]"
            )

            row_count = 0

            for row in worksheet.iter_rows(
                values_only=True,
            ):
                values = [
                    str(value).strip()
                    if value is not None
                    else ""
                    for value in row
                ]

                if any(values):
                    parts.append(
                        " | ".join(values)
                    )

                row_count += 1

                # Protection contre les classeurs extrêmement volumineux.
                if row_count >= 5000:
                    parts.append(
                        "[Sheet truncated after 5000 rows]"
                    )
                    break

    finally:
        workbook.close()

    return "\n".join(parts)


def _ensure_pdf_dependencies() -> str:
    """
    Rend les moteurs PDF disponibles dans un dossier applicatif local.

    Les dépendances sont installées à la demande, sans droits administrateur
    et sans modifier l'environnement Python global du dashboard.
    """
    dependency_folder = (
        LOCAL_APP_DIR
        / "python_packages"
    )

    dependency_folder.mkdir(
        parents=True,
        exist_ok=True,
    )

    dependency_folder_text = str(
        dependency_folder
    )

    if dependency_folder_text not in sys.path:
        sys.path.insert(
            0,
            dependency_folder_text,
        )

    available_modules = set()

    for module_name in (
        "pypdf",
        "pymupdf",
    ):
        try:
            __import__(module_name)
            available_modules.add(module_name)
        except ImportError:
            pass

    if "pypdf" in available_modules:
        return ""

    packages_to_install = ["pypdf"]

    if "pymupdf" not in available_modules:
        packages_to_install.append(
            "PyMuPDF"
        )

    try:
        completed = subprocess.run(
            [
                sys.executable,
                "-m",
                "pip",
                "install",
                "--disable-pip-version-check",
                "--no-input",
                "--target",
                dependency_folder_text,
                *packages_to_install,
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=180,
            check=False,
            shell=False,
        )
    except Exception as exc:
        return (
            "Automatic PDF dependency installation failed: "
            f"{type(exc).__name__}: {exc}"
        )

    if completed.returncode != 0:
        installation_error = (
            completed.stderr.strip()
            or completed.stdout.strip()
            or f"pip returned exit code {completed.returncode}."
        )

        return (
            "Automatic PDF dependency installation failed: "
            f"{installation_error[-1500:]}"
        )

    importlib_module = __import__(
        "importlib"
    )
    importlib_module.invalidate_caches()

    return ""


def _read_pdf_text(path: Path) -> str:
    """
    Extrait le texte d'un PDF avec plusieurs moteurs locaux.

    Les dépendances standard sont installées automatiquement dans le dossier
    applicatif local lorsqu'elles sont absentes. L'ordre de repli est :
    1. pypdf ;
    2. PyPDF2 ;
    3. PyMuPDF sous son nom moderne ``pymupdf`` ;
    4. OCR local si Pillow, pytesseract et Tesseract sont disponibles.
    """
    extraction_errors: list[str] = []

    dependency_error = (
        _ensure_pdf_dependencies()
    )

    if dependency_error:
        extraction_errors.append(
            dependency_error
        )

    for module_name in (
        "pypdf",
        "PyPDF2",
    ):
        try:
            module = __import__(
                module_name,
                fromlist=["PdfReader"],
            )
            reader_class = getattr(
                module,
                "PdfReader",
            )
            reader = reader_class(str(path))
            parts: list[str] = []

            for page_index, page in enumerate(
                reader.pages,
                start=1,
            ):
                page_text = str(
                    page.extract_text() or ""
                ).strip()

                if page_text:
                    parts.append(
                        f"[Page {page_index}]\n{page_text}"
                    )

            content = "\n\n".join(parts).strip()

            if content:
                return content

        except Exception as exc:
            extraction_errors.append(
                f"{module_name}: {type(exc).__name__}: {exc}"
            )

    try:
        fitz_module = __import__(
            "pymupdf",
            fromlist=["open", "Matrix"],
        )
        document = fitz_module.open(str(path))
        parts = []

        try:
            for page_index, page in enumerate(
                document,
                start=1,
            ):
                page_text = str(
                    page.get_text("text") or ""
                ).strip()

                if page_text:
                    parts.append(
                        f"[Page {page_index}]\n{page_text}"
                    )
        finally:
            document.close()

        content = "\n\n".join(parts).strip()

        if content:
            return content

    except Exception as exc:
        extraction_errors.append(
            f"PyMuPDF: {type(exc).__name__}: {exc}"
        )

    try:
        fitz_module = __import__(
            "pymupdf",
            fromlist=["open", "Matrix"],
        )
        pytesseract_module = __import__(
            "pytesseract",
            fromlist=["image_to_string"],
        )
        image_module = __import__(
            "PIL.Image",
            fromlist=["frombytes"],
        )

        document = fitz_module.open(str(path))
        parts = []

        try:
            for page_index, page in enumerate(
                document,
                start=1,
            ):
                pixmap = page.get_pixmap(
                    matrix=fitz_module.Matrix(2.0, 2.0),
                    alpha=False,
                )
                image = image_module.frombytes(
                    "RGB",
                    (pixmap.width, pixmap.height),
                    pixmap.samples,
                )
                page_text = str(
                    pytesseract_module.image_to_string(image)
                    or ""
                ).strip()

                if page_text:
                    parts.append(
                        f"[Page {page_index} — OCR]\n{page_text}"
                    )
        finally:
            document.close()

        content = "\n\n".join(parts).strip()

        if content:
            return content

    except Exception as exc:
        extraction_errors.append(
            f"OCR: {type(exc).__name__}: {exc}"
        )

    error_detail = "; ".join(
        extraction_errors[-4:]
    )

    raise RuntimeError(
        (
            "Unable to extract readable text from the PDF. "
            "The dashboard attempted to install pypdf and PyMuPDF "
            "automatically in its local application folder. Scanned PDFs "
            "additionally require Tesseract OCR to be installed on Windows."
            + (
                f" Extraction details: {error_detail}"
                if error_detail
                else ""
            )
        )
    )


def _read_parquet_text(path: Path) -> str:
    """
    Lit un fichier Parquet local et le convertit en texte exploitable
    par l'assistant.
    """
    try:
        dataframe = pd.read_parquet(path)
    except ImportError as exc:
        raise RuntimeError(
            "Reading Parquet files requires the 'pyarrow' or "
            "'fastparquet' package."
        ) from exc
    except Exception as exc:
        raise RuntimeError(
            f"Unable to open Parquet file '{path.name}': {exc}"
        ) from exc

    if dataframe.empty:
        return "[Empty Parquet table]"

    dataframe = dataframe.iloc[:5000, :250].copy()
    parts = [
        "[Parquet columns]",
        " | ".join(str(column) for column in dataframe.columns),
        "[Parquet data]",
    ]

    for row in dataframe.itertuples(index=False, name=None):
        values: list[str] = []

        for value in row:
            try:
                is_missing = bool(pd.isna(value))
            except (TypeError, ValueError):
                is_missing = False

            values.append(
                ""
                if is_missing
                else str(value).strip()
            )

        if any(values):
            parts.append(" | ".join(values))

    if len(dataframe) >= 5000:
        parts.append("[Parquet table truncated after 5000 rows]")

    if dataframe.shape[1] >= 250:
        parts.append("[Parquet table truncated after 250 columns]")

    return "\n".join(parts)


def _extract_input_file_text(
    path: Path,
) -> str:
    """
    Extrait tout le contenu textuel d'un fichier local.

    Le découpage pour l'API est réalisé ensuite par
    _read_input_file_chunk().
    """
    suffix = path.suffix.casefold()

    if suffix not in READABLE_INPUT_EXTENSIONS:
        raise ValueError(
            f"Unsupported input file format: {suffix or '(none)'}"
        )

    if suffix in {
        ".bas",
        ".bat",
        ".csv",
        ".css",
        ".html",
        ".ini",
        ".js",
        ".json",
        ".log",
        ".md",
        ".py",
        ".sql",
        ".toml",
        ".tsv",
        ".txt",
        ".xml",
        ".yaml",
        ".yml",
    }:
        try:
            content = path.read_text(
                encoding="utf-8-sig",
            )
        except UnicodeDecodeError:
            content = path.read_text(
                encoding="cp1252",
            )

    elif suffix == ".parquet":
        content = _read_parquet_text(path)

    elif suffix == ".docx":
        content = _read_docx_text(path)

    elif suffix == ".pptx":
        content = _read_pptx_text(path)

    elif suffix == ".xls":
        content = _read_legacy_excel_text(
            path,
            engine="xlrd",
        )

    elif suffix == ".xlsb":
        content = _read_legacy_excel_text(
            path,
            engine="pyxlsb",
        )

    elif suffix in {
        ".xlsx",
        ".xlsm",
    }:
        content = _read_excel_text(path)

    elif suffix == ".pdf":
        content = _read_pdf_text(path)

    else:
        raise ValueError(
            f"Unsupported input file format: {suffix}"
        )

    content = str(content or "").strip()

    if not content:
        raise ValueError(
            f"No readable content was found in: {path.name}"
        )

    return content


def _read_input_file_chunk(
    relative_path: str,
    *,
    offset: int = 0,
) -> tuple[
    Path,
    str,
    int,
    int | None,
    int,
]:
    """
    Lit une portion du fichier.

    Retour :
    - chemin ;
    - contenu du morceau ;
    - offset courant ;
    - prochain offset, ou None si lecture terminée ;
    - taille totale.
    """
    path = _resolve_input_file(
        relative_path
    )

    full_content = _extract_input_file_text(
        path
    )

    total_characters = len(full_content)
    safe_offset = max(0, int(offset))

    if safe_offset >= total_characters:
        raise ValueError(
            (
                "The requested offset is beyond the end of the file: "
                f"{safe_offset:,} >= {total_characters:,}."
            )
        )

    end_offset = min(
        safe_offset + AI_INPUT_CHUNK_CHARACTERS,
        total_characters,
    )

    chunk = full_content[
        safe_offset:end_offset
    ]

    next_offset = (
        end_offset
        if end_offset < total_characters
        else None
    )

    return (
        path,
        chunk,
        safe_offset,
        next_offset,
        total_characters,
    )


def _read_input_file_content(
    relative_path: str,
) -> tuple[Path, str]:
    """
    Wrapper conservé pour compatibilité.

    Les gros fichiers doivent utiliser _read_input_file_chunk().
    """
    (
        path,
        chunk,
        current_offset,
        next_offset,
        total_characters,
    ) = _read_input_file_chunk(
        relative_path,
        offset=0,
    )

    if next_offset is not None:
        chunk += (
            "\n\n"
            "[More content is available; this is not the complete file. "
            f"Current offset: {current_offset}. "
            f"Next offset: {next_offset}. "
            f"Total characters: {total_characters}.]"
        )

    return path, chunk

def _resolve_output_file(
    relative_path: str,
) -> Path:
    """
    Résout un fichier exclusivement dans l'Output folder.

    Les chemins absolus et les sorties en dehors du dossier configuré
    sont interdits.
    """
    raw_relative_path = str(
        relative_path or ""
    ).strip().replace("\\", "/")

    if not raw_relative_path:
        raise ValueError(
            "The output file path is empty."
        )

    if (
        Path(raw_relative_path).is_absolute()
        or re.match(
            r"^[a-zA-Z]:[\\/]",
            raw_relative_path,
        )
        or raw_relative_path.startswith("//")
    ):
        raise PermissionError(
            "The output path must be relative to the configured output folder."
        )

    root = _output_folder()
    target = (
        root / raw_relative_path
    ).resolve()

    try:
        target.relative_to(root)
    except ValueError as exc:
        raise PermissionError(
            "Writing outside the configured output folder is forbidden."
        ) from exc

    if target.suffix.casefold() not in SUPPORTED_LOCAL_CODE_EXTENSIONS:
        raise ValueError(
            "Code improvement output must use a supported source extension: "
            + ", ".join(sorted(SUPPORTED_LOCAL_CODE_EXTENSIONS))
        )

    return _next_available_output_path(
        target.parent,
        target.name,
    )


def _validate_python_source(
    source_code: str,
    filename: str,
) -> None:
    """
    Vérifie uniquement la syntaxe du code Python.

    Le code amélioré n'est jamais exécuté automatiquement.
    """
    try:
        ast.parse(
            source_code,
            filename=filename,
            mode="exec",
        )
    except SyntaxError as exc:
        raise ValueError(
            (
                "The generated Python source is invalid: "
                f"line {exc.lineno}, {exc.msg}"
            )
        ) from exc


def _validate_source_content(
    source_code: str,
    filename: str,
) -> None:
    """
    Valide un fichier Python ou VBA sans exécuter son contenu.
    """
    if Path(filename).suffix.casefold() == ".py":
        _validate_python_source(
            source_code,
            filename,
        )
        return

    if Path(filename).suffix.casefold() in SUPPORTED_LOCAL_CODE_EXTENSIONS:
        if not source_code.strip():
            raise ValueError(
                "The generated source is empty."
            )
        return

    raise ValueError(
        "Unsupported source extension."
    )


def _write_python_output_file(
    *,
    relative_path: str,
    content: str,
) -> AgentArtifact:
    """
    Écrit atomiquement un fichier Python dans l'Output folder.

    Le fichier source de l'Input folder n'est jamais modifié.
    """
    source_code = str(
        content or ""
    )

    if not source_code.strip():
        raise ValueError(
            "The generated Python source is empty."
        )

    if (
        len(source_code)
        > AI_MAX_OUTPUT_CODE_CHARACTERS
    ):
        raise ValueError(
            (
                "The generated Python source exceeds the "
                f"{AI_MAX_OUTPUT_CODE_CHARACTERS:,} character limit."
            )
        )

    target = _resolve_output_file(
        relative_path
    )

    _validate_source_content(
        source_code,
        target.name,
    )

    target.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_path = target.with_name(
        (
            f".{target.name}."
            f"{uuid.uuid4().hex}.tmp"
        )
    )

    try:
        temporary_path.write_text(
            source_code,
            encoding="utf-8",
        )

        os.replace(
            temporary_path,
            target,
        )

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass

    data = target.read_bytes()

    return AgentArtifact(
        name=target.name,
        mime_type=ARTIFACT_MIME_TYPES.get(
            target.suffix.casefold(),
            "text/x-python",
        ),
        data=(
            data
            if len(data)
            <= AI_MAX_ARTIFACT_SIZE_MB
            * 1024
            * 1024
            else None
        ),
        source="local-code-output",
        saved_path=str(target),
        error=(
            ""
            if len(data)
            <= AI_MAX_ARTIFACT_SIZE_MB
            * 1024
            * 1024
            else (
                "The file was saved locally but is too large "
                "for an in-memory download button."
            )
        ),
    )

def _read_python_source(
    path: Path,
) -> str:
    try:
        return path.read_text(
            encoding="utf-8-sig",
        )
    except UnicodeDecodeError:
        return path.read_text(
            encoding="cp1252",
        )


def _apply_python_replacements(
    *,
    input_relative_path: str,
    output_relative_path: str,
    replacements: Any,
    expected_source_sha256: str = "",
) -> AgentArtifact:
    """
    Copie un fichier Python depuis l'Input folder vers l'Output folder,
    puis applique des remplacements exacts.

    Le fichier source n'est jamais modifié.
    """
    input_path = _resolve_input_file(
        input_relative_path
    )

    if input_path.suffix.casefold() not in SUPPORTED_LOCAL_CODE_EXTENSIONS:
        raise ValueError(
            "apply_python_replacements only supports supported source files."
        )

    output_path = _resolve_output_file(
        output_relative_path
    )

    if not isinstance(replacements, list) or not replacements:
        raise ValueError(
            "At least one replacement is required."
        )

    source_code = _read_python_source(
        input_path
    )

    actual_source_sha256 = hashlib.sha256(
        source_code.encode("utf-8")
    ).hexdigest()

    clean_expected_hash = str(
        expected_source_sha256 or ""
    ).strip().casefold()

    if (
        clean_expected_hash
        and clean_expected_hash
        != actual_source_sha256.casefold()
    ):
        raise ValueError(
            (
                "The source file changed after it was read. "
                "Restart the review before applying modifications."
            )
        )

    updated_code = source_code

    for index, replacement in enumerate(
        replacements,
        start=1,
    ):
        if not isinstance(replacement, dict):
            raise ValueError(
                f"Replacement {index} is not an object."
            )

        old_text = replacement.get("old")
        new_text = replacement.get("new")

        if not isinstance(old_text, str) or not old_text:
            raise ValueError(
                f"Replacement {index} has no valid 'old' block."
            )

        if not isinstance(new_text, str):
            raise ValueError(
                f"Replacement {index} has no valid 'new' block."
            )

        expected_count = replacement.get(
            "expected_count",
            1,
        )

        try:
            expected_count = int(
                expected_count
            )
        except (TypeError, ValueError) as exc:
            raise ValueError(
                (
                    f"Replacement {index} has an invalid "
                    "expected_count."
                )
            ) from exc

        actual_count = updated_code.count(
            old_text
        )

        if actual_count != expected_count:
            raise ValueError(
                (
                    f"Replacement {index} expected "
                    f"{expected_count} exact match(es), "
                    f"but found {actual_count}."
                )
            )

        updated_code = updated_code.replace(
            old_text,
            new_text,
            expected_count,
        )

    if updated_code == source_code:
        raise ValueError(
            "The requested replacements did not modify the source."
        )

    _validate_source_content(
        updated_code,
        output_path.name,
    )

    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_path = output_path.with_name(
        (
            f".{output_path.name}."
            f"{uuid.uuid4().hex}.tmp"
        )
    )

    try:
        temporary_path.write_text(
            updated_code,
            encoding="utf-8",
        )

        os.replace(
            temporary_path,
            output_path,
        )

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass

    output_data = output_path.read_bytes()
    maximum_download_size = (
        AI_MAX_ARTIFACT_SIZE_MB
        * 1024
        * 1024
    )

    return AgentArtifact(
        name=output_path.name,
        mime_type=ARTIFACT_MIME_TYPES.get(
            output_path.suffix.casefold(),
            "text/x-python",
        ),
        data=(
            output_data
            if len(output_data) <= maximum_download_size
            else None
        ),
        source="local-python-replacements",
        saved_path=str(output_path),
        error=(
            ""
            if len(output_data) <= maximum_download_size
            else (
                "The file was saved locally but is too large "
                "for an in-memory download button."
            )
        ),
    )

# =============================================================================
# LOADER FACTS
# =============================================================================

@st.cache_data(
    show_spinner=False,
    ttl=60,
)
def load_ai_loader_facts(
    path_str: str,
    mtime: float,
) -> list[str]:
    del mtime

    path = Path(path_str)

    if not path.exists():
        return DEFAULT_LOADER_FACTS.copy()

    try:
        content = path.read_text(
            encoding="utf-8-sig",
        )
    except UnicodeDecodeError:
        content = path.read_text(
            encoding="cp1252",
        )
    except OSError:
        return DEFAULT_LOADER_FACTS.copy()

    facts: list[str] = []

    for raw_line in content.splitlines():
        line = raw_line.strip()

        if not line:
            continue

        line = re.sub(
            r"^\s*(?:[-*•]+|\d+[.)])\s*",
            "",
            line,
        ).strip()

        if line:
            facts.append(line)

    return (
        facts
        or DEFAULT_LOADER_FACTS.copy()
    )


def _next_loader_fact() -> str:
    facts = load_ai_loader_facts(
        str(AI_LOADER_FACTS_FILE),
        (
            AI_LOADER_FACTS_FILE.stat().st_mtime
            if AI_LOADER_FACTS_FILE.exists()
            else 0.0
        ),
    )

    previous_index = int(
        st.session_state.get(
            "_ai_loader_fact_index",
            -1,
        )
    )

    available_indexes = [
        index
        for index in range(
            len(facts)
        )
        if index != previous_index
    ]

    selected_index = random.choice(
        available_indexes
        or [0]
    )

    st.session_state[
        "_ai_loader_fact_index"
    ] = selected_index

    return facts[selected_index]


def _loader_markup(
    *,
    title: str,
    detail: str,
    fact: str,
    progress: int,
) -> str:
    safe_progress = max(
        0,
        min(
            int(progress),
            100,
        ),
    )

    return f"""
<style>
.ai-loader-overlay {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  padding: 1rem !important;
  background:
    radial-gradient(
      circle at 50% 38%,
      rgba(0,160,227,0.14),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      #080E19 0%,
      #111B2D 100%
    ) !important;
}}

.ai-loader-card {{
  width: min(92vw,580px);
  padding: 1.55rem 1.6rem 1.35rem;
  border: 1px solid rgba(56,194,255,.42);
  border-radius: 24px;
  background:
    linear-gradient(
      180deg,
      rgba(13,21,35,.99),
      rgba(7,13,25,.99)
    );
  box-shadow:
    0 30px 100px rgba(0,0,0,.58),
    0 0 34px rgba(0,160,227,.10);
}}

.ai-loader-orbit {{
  position: relative;
  width: 72px;
  height: 72px;
  margin: 0 auto 1rem;
}}

.ai-loader-core {{
  position: absolute;
  inset: 18px;
  border-radius: 50%;
  background:
    radial-gradient(
      circle at 35% 30%,
      #9BE4FF,
      #00A0E3 48%,
      #004F9F
    );
  box-shadow:
    0 0 18px rgba(0,160,227,.55);
  animation:
    aiCorePulse 1.5s ease-in-out infinite;
}}

.ai-loader-ring {{
  position: absolute;
  inset: 0;
  border: 2px solid rgba(56,194,255,.18);
  border-top-color: #38C2FF;
  border-right-color: #39B2B6;
  border-radius: 50%;
  animation:
    aiOrbitSpin 1.05s linear infinite;
}}

.ai-loader-title {{
  color: #F4FAFF;
  font-size: 1.08rem;
  font-weight: 900;
  text-align: center;
}}

.ai-loader-detail {{
  margin-top: .35rem;
  color: rgba(244,250,255,.62);
  font-size: .80rem;
  text-align: center;
}}

.ai-loader-fact {{
  margin-top: 1rem;
  padding: .75rem .9rem;
  border: 1px solid rgba(57,178,182,.22);
  border-radius: 13px;
  background: rgba(57,178,182,.07);
  color: rgba(221,247,255,.82);
  font-size: .76rem;
  line-height: 1.45;
  text-align: center;
}}

.ai-loader-track {{
  height: 6px;
  margin-top: 1rem;
  overflow: hidden;
  border-radius: 999px;
  background: rgba(255,255,255,.08);
}}

.ai-loader-value {{
  width: {safe_progress}%;
  height: 100%;
  border-radius: 999px;
  background:
    linear-gradient(
      90deg,
      #004F9F,
      #00A0E3,
      #39B2B6
    );
}}

@keyframes aiOrbitSpin {{
  from {{transform:rotate(0deg);}}
  to {{transform:rotate(360deg);}}
}}

@keyframes aiCorePulse {{
  0%,100% {{
    transform:scale(.92);
    opacity:.82;
  }}
  50% {{
    transform:scale(1.08);
    opacity:1;
  }}
}}
</style>
<div class="ai-loader-overlay"><div class="ai-loader-card"><div class="ai-loader-orbit"><div class="ai-loader-ring"></div><div class="ai-loader-core"></div></div><div class="ai-loader-title">{html.escape(title)}</div><div class="ai-loader-detail">{html.escape(detail)}</div><div class="ai-loader-fact"><strong>AI fact</strong><br>{html.escape(fact)}</div><div class="ai-loader-track"><div class="ai-loader-value"></div></div></div></div>
"""

def _update_loader(
    placeholder: Any | None,
    *,
    title: str,
    detail: str,
    progress: int,
    fact: str,
) -> None:
    """
    Met à jour le loader AI Assistant dans un placeholder Streamlit.
    """
    if placeholder is None:
        return

    placeholder.markdown(
        _loader_markup(
            title=title,
            detail=detail,
            fact=fact,
            progress=progress,
        ),
        unsafe_allow_html=True,
    )

# =============================================================================
# AG-UI EVENT LOG
# =============================================================================

def _sanitize_debug_value(
    value: Any,
    key: str = "",
) -> Any:
    normalized_key = key.casefold()

    if any(
        marker in normalized_key
        for marker in (
            "authorization",
            "base64",
            "blob",
            "token",
        )
    ):
        return "<redacted>"

    if isinstance(value, dict):
        return {
            str(child_key): _sanitize_debug_value(
                child_value,
                str(child_key),
            )
            for child_key, child_value in value.items()
        }

    if isinstance(value, list):
        return [
            _sanitize_debug_value(
                item,
                key,
            )
            for item in value
        ]

    if isinstance(
        value,
        str,
    ) and len(value) > 50000:
        return (
            value[:50000]
            + (
                "\n<truncated: "
                f"{len(value)} characters>"
            )
        )

    return value


def _log_agui_event(
    event: dict[str, Any],
) -> None:
    if not AI_DEBUG_EVENTS_ENABLED:
        return

    if event.get("type") not in {
        "TOOL_CALL_ARGS",
        "TOOL_CALL_RESULT",
        "ACTIVITY_SNAPSHOT",
        "CUSTOM",
        "RUN_FINISHED",
        "RUN_ERROR",
    }:
        return

    record = {
        "captured_at_utc": (
            datetime.now(
                timezone.utc
            ).isoformat(
                timespec="seconds"
            )
        ),
        "event": (
            _sanitize_debug_value(
                event
            )
        ),
    }

    try:
        AI_DEBUG_EVENTS_FILE.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        with AI_DEBUG_EVENTS_FILE.open(
            "a",
            encoding="utf-8",
        ) as log_file:
            log_file.write(
                json.dumps(
                    record,
                    ensure_ascii=False,
                    default=str,
                )
                + "\n"
            )

    except OSError as exc:
        print(
            (
                "[ai-assistant] "
                f"AG-UI log error: {exc}"
            ),
            file=sys.stderr,
        )


# =============================================================================
# GENERATED DOCUMENT CODE SECURITY
# =============================================================================

def _is_output_reference(
    value: str,
) -> bool:
    normalized = str(
        value
        or ""
    ).replace(
        "\\",
        "/",
    )

    if (
        (
            normalized.startswith(
                "/workspace/outputs/"
            )
            or normalized.startswith(
                "sandbox:/workspace/outputs/"
            )
        )
        and Path(normalized).suffix.casefold()
        in GENERATED_DOCUMENT_EXTENSIONS
    ):
        return True

    # Les agents peuvent parfois reprendre le chemin réseau local fourni
    # dans le contexte utilisateur au lieu d'utiliser /workspace/outputs.
    # Lorsqu'il s'agit clairement d'un fichier documentaire absolu,
    # il est traité comme une référence de sortie puis réécrit vers le
    # dossier de sortie configuré. Le nom de fichier reste validé par
    # _safe_output_name().
    suffix = Path(normalized).suffix.casefold()
    is_absolute_document_path = (
        bool(
            re.match(
                r"^[a-zA-Z]:/",
                normalized,
            )
        )
        or normalized.startswith("/")
        or normalized.startswith("//")
    )

    return (
        is_absolute_document_path
        and suffix in GENERATED_DOCUMENT_EXTENSIONS
    )


def _safe_output_name(
    value: str,
) -> str:
    normalized = str(
        value
        or ""
    ).replace(
        "\\",
        "/",
    )

    filename = Path(
        normalized
    ).name

    if not filename:
        raise UnsafeGeneratedCodeError(
            "The generated output filename is empty."
        )

    suffix = Path(
        filename
    ).suffix.casefold()

    if suffix not in GENERATED_DOCUMENT_EXTENSIONS:
        raise UnsafeGeneratedCodeError(
            (
                "The generated script uses an unsupported "
                f"output extension: {suffix or '(none)'}"
            )
        )

    safe_filename = re.sub(
        r"[^a-zA-Z0-9._ -]+",
        "_",
        filename,
    ).strip(" .")

    if not safe_filename:
        raise UnsafeGeneratedCodeError(
            "The generated output filename is invalid."
        )

    return safe_filename


def _next_available_output_path(
    output_folder: Path,
    filename: str,
) -> Path:
    """Return a non-conflicting output path using V2, V3, etc."""
    candidate = output_folder / filename

    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    version = 2

    while True:
        versioned = output_folder / f"{stem} V{version}{suffix}"
        if not versioned.exists():
            return versioned
        version += 1


class _OutputPathTransformer(
    ast.NodeTransformer
):
    def __init__(
        self,
        output_folder: Path,
    ) -> None:
        self.output_folder = (
            output_folder
        )
        self.output_paths: dict[str, Path] = {}

    def visit_Constant(
        self,
        node: ast.Constant,
    ) -> ast.AST:
        if (
            isinstance(
                node.value,
                str,
            )
            and _is_output_reference(
                node.value
            )
        ):
            filename = _safe_output_name(
                node.value
            )
            output_path = self.output_paths.get(filename)

            if output_path is None:
                output_path = _next_available_output_path(
                    self.output_folder,
                    filename,
                )
                self.output_paths[filename] = output_path

            return ast.copy_location(
                ast.Constant(
                    value=str(output_path)
                ),
                node,
            )

        return node


def _call_name(
    node: ast.AST,
) -> str:
    if isinstance(
        node,
        ast.Name,
    ):
        return node.id

    if isinstance(
        node,
        ast.Attribute,
    ):
        return node.attr

    return ""


def _validate_generated_document_ast(
    tree: ast.AST,
) -> None:
    output_reference_found = False

    for node in ast.walk(
        tree
    ):
        if isinstance(
            node,
            (
                ast.Import,
                ast.ImportFrom,
            ),
        ):
            aliases = (
                node.names
                if isinstance(
                    node,
                    ast.Import,
                )
                else [
                    ast.alias(
                        name=str(
                            node.module
                            or ""
                        )
                    )
                ]
            )

            for alias in aliases:
                root_name = (
                    str(alias.name)
                    .split(".", 1)[0]
                )

                if (
                    root_name
                    not in ALLOWED_IMPORT_ROOTS
                ):
                    raise UnsafeGeneratedCodeError(
                        (
                            "Generated code imports a forbidden "
                            f"module: {root_name}"
                        )
                    )

        if isinstance(
            node,
            ast.Name,
        ):
            if (
                node.id in FORBIDDEN_NAMES
                or node.id.startswith("__")
            ):
                raise UnsafeGeneratedCodeError(
                    (
                        "Generated code uses a forbidden "
                        f"name: {node.id}"
                    )
                )

        if isinstance(
            node,
            ast.Attribute,
        ):
            attribute_name = (
                node.attr.casefold()
            )

            if (
                attribute_name.startswith("__")
                or attribute_name
                in FORBIDDEN_ATTRIBUTE_NAMES
            ):
                raise UnsafeGeneratedCodeError(
                    (
                        "Generated code uses a forbidden "
                        f"attribute: {node.attr}"
                    )
                )

        if isinstance(
            node,
            ast.Call,
        ):
            called_name = (
                _call_name(
                    node.func
                )
            ).casefold()

            if (
                called_name
                in FORBIDDEN_NAMES
                or called_name
                in FORBIDDEN_ATTRIBUTE_NAMES
            ):
                raise UnsafeGeneratedCodeError(
                    (
                        "Generated code calls a forbidden "
                        f"function: {called_name}"
                    )
                )

        if (
            isinstance(
                node,
                ast.Constant,
            )
            and isinstance(
                node.value,
                str,
            )
        ):
            constant_value = (
                node.value
            )

            if _is_output_reference(
                constant_value
            ):
                output_reference_found = True

            # Forbid explicit absolute Windows/Unix paths except
            # the ALTO output path that will be rewritten.
            if (
                not _is_output_reference(
                    constant_value
                )
                and (
                    re.match(
                        r"^[a-zA-Z]:[\\/]",
                        constant_value,
                    )
                    or constant_value.startswith(
                        (
                            "/etc/",
                            "/home/",
                            "/root/",
                            "/tmp/",
                            "/var/",
                            "\\\\",
                        )
                    )
                )
            ):
                raise UnsafeGeneratedCodeError(
                    (
                        "Generated code contains a forbidden "
                        f"absolute path: {constant_value[:120]}"
                    )
                )

    if not output_reference_found:
        raise UnsafeGeneratedCodeError(
            (
                "The generated Python code does not save a document "
                "under /workspace/outputs/<filename>."
            )
        )


def _prepare_generated_document_code(
    code: str,
    output_folder: Path,
) -> str:
    try:
        tree = ast.parse(
            code,
            mode="exec",
        )
    except SyntaxError as exc:
        raise UnsafeGeneratedCodeError(
            f"Generated Python code is invalid: {exc}"
        ) from exc

    _validate_generated_document_ast(
        tree
    )

    transformed_tree = (
        _OutputPathTransformer(
            output_folder
        ).visit(tree)
    )

    ast.fix_missing_locations(
        transformed_tree
    )

    return ast.unparse(
        transformed_tree
    )


def _snapshot_output_folder(
    output_folder: Path,
) -> dict[str, tuple[int, int]]:
    snapshot: dict[
        str,
        tuple[int, int],
    ] = {}

    for item in output_folder.iterdir():
        try:
            if (
                item.is_file()
                and item.suffix.casefold()
                in GENERATED_DOCUMENT_EXTENSIONS
            ):
                stat = item.stat()

                snapshot[item.name] = (
                    stat.st_mtime_ns,
                    stat.st_size,
                )

        except OSError:
            continue

    return snapshot


def _remove_sensitive_environment(
    environment: dict[str, str],
) -> dict[str, str]:
    output = environment.copy()

    sensitive_markers = (
        "TOKEN",
        "SECRET",
        "PASSWORD",
        "API_KEY",
        "AUTHORIZATION",
        "COOKIE",
    )

    for key in list(
        output
    ):
        if any(
            marker in key.upper()
            for marker in sensitive_markers
        ):
            output.pop(
                key,
                None,
            )

    output["AI_OUTPUT_DIR"] = str(
        _output_folder()
    )

    return output


def _execute_document_code_candidate(
    candidate: GeneratedCodeCandidate,
) -> tuple[
    list[AgentArtifact],
    str,
]:
    output_folder = (
        _output_folder()
    )

    safe_code = (
        _prepare_generated_document_code(
            candidate.code,
            output_folder,
        )
    )

    before_snapshot = (
        _snapshot_output_folder(
            output_folder
        )
    )

    temporary_script_path: Path | None = None

    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            suffix=".py",
            prefix="alto_document_",
            encoding="utf-8",
            delete=False,
            dir=None,
        ) as temporary_script:
            temporary_script.write(
                safe_code
            )

            temporary_script_path = Path(
                temporary_script.name
            )

        environment = (
            _remove_sensitive_environment(
                os.environ.copy()
            )
        )

        completed = subprocess.run(
            [
                sys.executable,
                "-I",
                "-u",
                str(
                    temporary_script_path
                ),
            ],
            cwd=str(
                output_folder
            ),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=(
                AI_LOCAL_PYTHON_TIMEOUT
            ),
            check=False,
            shell=False,
            env=environment,
        )

    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(
            (
                "Document generation exceeded "
                f"{AI_LOCAL_PYTHON_TIMEOUT} seconds."
            )
        ) from exc

    finally:
        if (
            temporary_script_path
            is not None
            and temporary_script_path.exists()
        ):
            try:
                temporary_script_path.unlink()
            except OSError:
                pass

    if completed.returncode != 0:
        error_message = (
            completed.stderr[-6000:]
            or completed.stdout[-6000:]
            or (
                "The generated document script returned "
                f"exit code {completed.returncode}."
            )
        )

        raise RuntimeError(
            error_message
        )

    after_snapshot = (
        _snapshot_output_folder(
            output_folder
        )
    )

    changed_files = [
        filename
        for filename, signature
        in after_snapshot.items()
        if (
            before_snapshot.get(
                filename
            )
            != signature
        )
    ]

    artifacts: list[
        AgentArtifact
    ] = []

    for filename in changed_files:
        file_path = (
            output_folder
            / filename
        )

        try:
            data = file_path.read_bytes()

            if (
                len(data)
                > AI_MAX_ARTIFACT_SIZE_MB
                * 1024
                * 1024
            ):
                artifacts.append(
                    AgentArtifact(
                        name=file_path.name,
                        mime_type=(
                            ARTIFACT_MIME_TYPES.get(
                                file_path.suffix.casefold(),
                                "application/octet-stream",
                            )
                        ),
                        data=None,
                        source=str(
                            file_path
                        ),
                        error=(
                            "The file was saved locally but is too "
                            "large for an in-memory download button."
                        ),
                        saved_path=str(
                            file_path
                        ),
                    )
                )
                continue

            artifacts.append(
                AgentArtifact(
                    name=file_path.name,
                    mime_type=(
                        ARTIFACT_MIME_TYPES.get(
                            file_path.suffix.casefold(),
                            mimetypes.guess_type(
                                file_path.name
                            )[0]
                            or "application/octet-stream",
                        )
                    ),
                    data=data,
                    source=str(
                        file_path
                    ),
                    saved_path=str(
                        file_path
                    ),
                )
            )

        except OSError as exc:
            artifacts.append(
                AgentArtifact(
                    name=file_path.name,
                    mime_type=(
                        ARTIFACT_MIME_TYPES.get(
                            file_path.suffix.casefold(),
                            "application/octet-stream",
                        )
                    ),
                    data=None,
                    source=str(
                        file_path
                    ),
                    error=str(exc),
                    saved_path=str(
                        file_path
                    ),
                )
            )

    execution_summary = (
        completed.stdout[-6000:]
        .strip()
    )

    return (
        artifacts,
        execution_summary,
    )


# =============================================================================
# GENERATED CODE EXTRACTION
# =============================================================================

def _looks_like_document_code(
    code: str,
) -> bool:
    normalized = str(
        code
        or ""
    ).casefold()

    return (
        "/workspace/outputs/"
        in normalized
        and any(
            marker in normalized
            for marker in (
                "presentation(",
                "workbook(",
                "document(",
                "canvas(",
                ".save(",
                ".to_excel(",
                "reportlab",
            )
        )
    )


def _extract_code_from_value(
    value: Any,
    source: str,
    tool_name: str = "",
) -> list[GeneratedCodeCandidate]:
    candidates: list[
        GeneratedCodeCandidate
    ] = []

    if isinstance(
        value,
        dict,
    ):
        for key, child in value.items():
            key_normalized = str(
                key
            ).casefold()

            if (
                isinstance(
                    child,
                    str,
                )
                and key_normalized
                in {
                    "code",
                    "python",
                    "python_code",
                    "script",
                    "source",
                }
                and _looks_like_document_code(
                    child
                )
            ):
                candidates.append(
                    GeneratedCodeCandidate(
                        code=child,
                        source=source,
                        tool_name=(
                            tool_name
                        ),
                    )
                )

            candidates.extend(
                _extract_code_from_value(
                    child,
                    source,
                    tool_name,
                )
            )

    elif isinstance(
        value,
        list,
    ):
        for child in value:
            candidates.extend(
                _extract_code_from_value(
                    child,
                    source,
                    tool_name,
                )
            )

    elif isinstance(
        value,
        str,
    ):
        stripped = value.strip()

        if stripped.startswith(
            (
                "{",
                "[",
            )
        ):
            try:
                parsed = json.loads(
                    stripped
                )
            except json.JSONDecodeError:
                parsed = None

            if parsed is not None:
                candidates.extend(
                    _extract_code_from_value(
                        parsed,
                        source,
                        tool_name,
                    )
                )

        for match in re.finditer(
            (
                r"```(?:python|py)\s*"
                r"(.*?)"
                r"```"
            ),
            value,
            flags=(
                re.IGNORECASE
                | re.DOTALL
            ),
        ):
            code = match.group(1)

            if _looks_like_document_code(
                code
            ):
                candidates.append(
                    GeneratedCodeCandidate(
                        code=code,
                        source=source,
                        tool_name=tool_name,
                    )
                )

    return candidates


def _deduplicate_code_candidates(
    candidates: Sequence[
        GeneratedCodeCandidate
    ],
) -> list[GeneratedCodeCandidate]:
    output: list[
        GeneratedCodeCandidate
    ] = []

    seen_hashes: set[str] = set()

    for candidate in candidates:
        code_hash = hashlib.sha256(
            candidate.code.encode(
                "utf-8",
                errors="replace",
            )
        ).hexdigest()

        if code_hash in seen_hashes:
            continue

        seen_hashes.add(
            code_hash
        )

        output.append(
            candidate
        )

        if (
            len(output)
            >= AI_MAX_LOCAL_CODE_CANDIDATES
        ):
            break

    return output


def _extract_code_candidates_from_stream_event(
    event: dict[str, Any],
    *,
    tool_names_by_id: dict[str, str],
    tool_args_by_id: dict[str, str],
) -> list[GeneratedCodeCandidate]:
    candidates: list[
        GeneratedCodeCandidate
    ] = []

    event_type = str(
        event.get("type")
        or ""
    )

    tool_call_id = str(
        event.get("toolCallId")
        or ""
    )

    if event_type == "TOOL_CALL_START":
        tool_names_by_id[
            tool_call_id
        ] = str(
            event.get("toolCallName")
            or ""
        )

    elif event_type == "TOOL_CALL_ARGS":
        tool_args_by_id[
            tool_call_id
        ] = (
            tool_args_by_id.get(
                tool_call_id,
                "",
            )
            + str(
                event.get("delta")
                or ""
            )
        )

    elif event_type == "TOOL_CALL_END":
        accumulated_args = (
            tool_args_by_id.get(
                tool_call_id,
                "",
            )
        )

        tool_name = (
            tool_names_by_id.get(
                tool_call_id,
                "",
            )
        )

        if accumulated_args:
            candidates.extend(
                _extract_code_from_value(
                    accumulated_args,
                    source=(
                        "TOOL_CALL_ARGS"
                    ),
                    tool_name=tool_name,
                )
            )

    elif event_type in {
        "TOOL_CALL_RESULT",
        "ACTIVITY_SNAPSHOT",
        "CUSTOM",
    }:
        candidates.extend(
            _extract_code_from_value(
                event,
                source=event_type,
                tool_name=str(
                    event.get(
                        "toolCallName"
                    )
                    or ""
                ),
            )
        )

    return candidates


# =============================================================================
# REMOTE ARTIFACTS
# =============================================================================

def _artifact_mime_type(
    name: str,
) -> str:
    return ARTIFACT_MIME_TYPES.get(
        Path(name).suffix.casefold(),
        "application/octet-stream",
    )


def _walk_event(
    value: Any,
) -> Iterable[Any]:
    yield value

    if isinstance(
        value,
        dict,
    ):
        for child in value.values():
            yield from _walk_event(
                child
            )

    elif isinstance(
        value,
        list,
    ):
        for child in value:
            yield from _walk_event(
                child
            )


def _extract_remote_artifacts(
    event: dict[str, Any],
) -> list[AgentArtifact]:
    artifacts: list[
        AgentArtifact
    ] = []

    for value in _walk_event(
        event
    ):
        if not isinstance(
            value,
            dict,
        ):
            continue

        resource = value.get(
            "resource"
        )

        if not isinstance(
            resource,
            dict,
        ):
            continue

        uri = str(
            resource.get("uri")
            or ""
        ).strip()

        blob = resource.get(
            "blob"
        )

        if (
            not uri
            or not isinstance(
                blob,
                str,
            )
        ):
            continue

        try:
            data = base64.b64decode(
                re.sub(
                    r"\s+",
                    "",
                    blob,
                ),
                validate=True,
            )

        except Exception:
            continue

        filename = (
            Path(
                urlparse(
                    uri
                ).path
            ).name
            or "generated_file"
        )

        suffix = (
            Path(
                filename
            ).suffix.casefold()
        )

        if suffix not in ARTIFACT_MIME_TYPES:
            continue

        artifacts.append(
            AgentArtifact(
                name=filename,
                mime_type=str(
                    resource.get(
                        "mimeType"
                    )
                    or ARTIFACT_MIME_TYPES[
                        suffix
                    ]
                ),
                data=data,
                source=uri,
            )
        )

    return artifacts


def _deduplicate_artifacts(
    artifacts: Sequence[
        AgentArtifact
    ],
) -> list[AgentArtifact]:
    by_name: dict[
        str,
        AgentArtifact,
    ] = {}

    for artifact in artifacts:
        suffix = (
            Path(
                artifact.name
            ).suffix.casefold()
        )

        if suffix not in ARTIFACT_MIME_TYPES:
            continue

        key = (
            Path(
                artifact.name
            ).name.casefold()
        )

        current = by_name.get(
            key
        )

        if (
            current is None
            or (
                artifact.downloadable
                and not current.downloadable
            )
        ):
            by_name[
                key
            ] = artifact

    return list(
        by_name.values()
    )

# =============================================================================
# WEB BROWSING
# =============================================================================

def _web_search_topic(
    query: str,
) -> str:
    normalized_query = str(
        query or ""
    ).casefold()

    finance_markers = (
        "fund",
        "bond",
        "credit",
        "yield",
        "spread",
        "market",
        "finance",
        "investment",
        "amundi",
        "rate",
        "inflation",
        "equity",
        "currency",
        "fx",
        "portfolio",
    )

    if any(
        marker in normalized_query
        for marker in finance_markers
    ):
        return "finance"

    return "general"


def _format_web_search_context(
    payload: dict[str, Any],
) -> str:
    """
    Transforme une réponse Tavily en contexte compact pour le modèle.
    """
    answer = str(
        payload.get("answer") or ""
    ).strip()

    raw_results = payload.get(
        "results",
        [],
    )

    if not isinstance(raw_results, list):
        raw_results = []

    sections: list[str] = []

    if answer:
        sections.append(
            "WEB SEARCH SUMMARY:\n"
            + answer
        )

    source_sections: list[str] = []

    for index, result in enumerate(
        raw_results[:AI_TAVILY_MAX_RESULTS],
        start=1,
    ):
        if not isinstance(result, dict):
            continue

        title = str(
            result.get("title")
            or f"Source {index}"
        ).strip()

        url = str(
            result.get("url")
            or ""
        ).strip()

        content = str(
            result.get("content")
            or result.get("raw_content")
            or ""
        ).strip()

        # Évite d’envoyer un contexte excessivement long.
        if len(content) > 6000:
            content = (
                content[:6000]
                + "\n[Source content truncated]"
            )

        source_sections.append(
            "\n".join(
                [
                    f"[Source {index}] {title}",
                    f"URL: {url}" if url else "URL: unavailable",
                    content or "No extract available.",
                ]
            )
        )

    if source_sections:
        sections.append(
            "WEB SEARCH SOURCES:\n\n"
            + "\n\n".join(source_sections)
        )

    return "\n\n".join(sections).strip()


def _augment_prompt_with_web_search(
    *,
    client: AltoStudioClient,
    user_prompt: str,
) -> tuple[str, bool, str]:
    """
    Effectue une recherche Web puis ajoute les résultats au prompt.

    Retour :
    - prompt enrichi ;
    - recherche effectivement exécutée ;
    - message d’erreur éventuel.
    """
    if not bool(
        st.session_state.get(
            "ai_web_browsing_enabled",
            AI_WEB_BROWSING_ENABLED,
        )
    ):
        return user_prompt, False, ""

    clean_prompt = str(
        user_prompt or ""
    ).strip()

    if not clean_prompt:
        return user_prompt, False, ""

    try:
        search_payload = client.web_search(
            clean_prompt,
            topic=_web_search_topic(
                clean_prompt
            ),
        )

        web_context = _format_web_search_context(
            search_payload
        )

        if not web_context:
            return (
                user_prompt,
                False,
                "Web search returned no usable result.",
            )

        augmented_prompt = (
            f"{user_prompt}\n\n"
            "LIVE WEB BROWSING CONTEXT:\n"
            "The following information was retrieved from Tavily through "
            "the internal Studio LLM Gateway. Use it when relevant. "
            "Cite the URLs used in the answer and clearly distinguish "
            "Web information from prior knowledge.\n\n"
            f"{web_context}"
        )

        return augmented_prompt, True, ""

    except Exception as exc:
        error_message = (
            f"{type(exc).__name__}: {exc}"
        )

        print(
            (
                "[ai-assistant] "
                f"Web browsing error: {error_message}"
            ),
            file=sys.stderr,
        )

        # Le chat continue sans recherche Web.
        return user_prompt, False, error_message

# =============================================================================
# AG-UI PAYLOAD AND STREAM
# =============================================================================

def _message_content_for_api(
    text: str,
    attachments: Sequence[
        ChatAttachment
    ],
) -> str | list[dict[str, Any]]:
    if not attachments:
        return text

    content: list[
        dict[str, Any]
    ] = [
        {
            "type": "text",
            "text": (
                text
                or "Please analyse the attached image."
            ),
        }
    ]

    content.extend(
        {
            "type": "image",
            "source": {
                "type": "url",
                "value": (
                    attachment.data_url
                ),
            },
        }
        for attachment in attachments
    )

    return content


def _build_run_payload(
    *,
    conversation_id: str,
    model_id: int,
    user_text: str,
    attachments: Sequence[
        ChatAttachment
    ],
    agent_uid: str | None,
    temperature: float,
    reasoning_effort: str,
    use_memory: bool,
    system_prompt: str,
) -> dict[str, Any]:
    auto_prompt = str(
        st.session_state.get(
            "ai_auto_prompt",
            "",
        )
        or ""
    ).strip()

    if auto_prompt:
        user_text = (
            "AUTO-PROMPT — ALWAYS APPLY THESE RULES BEFORE ANSWERING "
            "THE USER:\n"
            f"{auto_prompt}\n\n"
            "USER MESSAGE:\n"
            f"{user_text}"
        )

    config: dict[str, Any] = {
        "model": int(model_id),
        "temperature": float(
            temperature
        ),
        "reasoning_effort": str(
            reasoning_effort
        ),
        "use_memory": bool(
            use_memory
        ),
        
        "tools": list(
            st.session_state.get(
                "ai_selected_tool_ids",
                [],
            )
        ),
        "mcp_tools": list(
            st.session_state.get(
                "ai_selected_mcp_tool_ids",
                [],
            )
        ),
        "knowledge_base_ids": list(
            st.session_state.get(
                "ai_selected_kb_ids",
                [],
            )
        ),

    }

    if agent_uid:
        config[
            "mentioned_agent_uid"
        ] = agent_uid

    elif system_prompt.strip():
        config["prompt"] = (
            system_prompt.strip()
        )

    return {
        "threadId": str(
            conversation_id
        ),
        "runId": str(
            uuid.uuid4()
        ),
        "state": {},
        "messages": [
            {
                "id": str(
                    uuid.uuid4()
                ),
                "role": "user",
                "content": (
                    _message_content_for_api(
                        user_text,
                        attachments,
                    )
                ),
            }
        ],
        "tools": [],
        "context": [],
        "forwardedProps": {
            "config": config,
        },
    }

def _looks_like_local_action_response(
    text: str,
) -> bool:
    """
    Détecte une réponse probablement destinée au moteur d'actions locales.

    La détection est volontairement tolérante pendant le streaming,
    lorsque le JSON n'est pas encore complet.
    """
    normalized = str(text or "").lstrip()

    if not normalized:
        return False

    action_markers = (
        '"action"',
        "read_input_file",
        "write_output_file",
        "apply_python_replacements",
    )

    return (
        normalized.startswith("{")
        and any(
            marker in normalized
            for marker in action_markers
        )
    )

def _looks_like_local_action_stream(
    text: str,
) -> bool:
    """
    Détecte une action locale JSON, même encore incomplète pendant le stream.
    """
    normalized_text = str(
        text or ""
    ).lstrip()

    if not normalized_text.startswith(
        ("{", "```json", "```")
    ):
        return False

    action_markers = (
        '"action"',
        "read_input_file",
        "write_output_file",
        "apply_python_replacements",
    )

    return any(
        marker in normalized_text
        for marker in action_markers
    )

def _stream_assistant_response(
    *,
    client: AltoStudioClient,
    conversation_id: str,
    payload: dict[str, Any],
) -> tuple[
    str,
    list[dict[str, Any]],
    list[AgentArtifact],
    list[GeneratedCodeCandidate],
]:
    assistant_text = ""

    tool_events: list[
        dict[str, Any]
    ] = []

    remote_artifacts: list[
        AgentArtifact
    ] = []

    code_candidates: list[
        GeneratedCodeCandidate
    ] = []

    tool_names_by_id: dict[
        str,
        str,
    ] = {}

    tool_args_by_id: dict[
        str,
        str,
    ] = {}

    with st.chat_message(
        "assistant",
        avatar=ASSISTANT_CHAT_AVATAR,
    ):
        st.markdown(
            (
                '<div class="ai-chat-author '
                'ai-chat-author-assistant">'
                "AI Bot"
                "</div>"
            ),
            unsafe_allow_html=True,
        )

        response_placeholder = st.empty()
        activity_placeholder = st.empty()

        local_action = _extract_local_action(
            assistant_text
        )

        if local_action is not None:
            response_placeholder.markdown(
                (
                    "<span class='ai-thinking'>"
                    "Processing local file action…"
                    "</span>"
                ),
                unsafe_allow_html=True,
            )

        elif assistant_text.strip():
            response_placeholder.markdown(
                assistant_text
            )

        else:
            response_placeholder.info(
                (
                    "The agent completed the run "
                    "without returning text."
                )
            )

        response_placeholder.markdown(
            (
                '<div class="ai-tool-thinking">'
                '<span class="ai-tool-spinner"></span>'
                '<span>Thinking</span>'
                '<span class="ai-thinking-dots">'
                '<span>.</span><span>.</span><span>.</span>'
                '</span>'
                '</div>'
            ),
            unsafe_allow_html=True,
        )

        try:
            for event in client.stream_conversation(
                conversation_id=conversation_id,
                payload=payload,
            ):
                event_type = str(
                    event.get("type") or ""
                )

                code_candidates.extend(
                    _extract_code_candidates_from_stream_event(
                        event,
                        tool_names_by_id=tool_names_by_id,
                        tool_args_by_id=tool_args_by_id,
                    )
                )

                if event_type in {
                    "TOOL_CALL_RESULT",
                    "ACTIVITY_SNAPSHOT",
                    "CUSTOM",
                }:
                    remote_artifacts.extend(
                        _extract_remote_artifacts(event)
                    )

                if event_type == "TEXT_MESSAGE_CONTENT":
                    assistant_text += str(
                        event.get("delta") or ""
                    )

                    if _looks_like_local_action_response(
                        assistant_text
                    ):
                        response_placeholder.markdown(
                            (
                                "<span class='ai-thinking'>"
                                "Processing local file changes…"
                                "</span>"
                            ),
                            unsafe_allow_html=True,
                        )
                    else:
                        if _looks_like_local_action_stream(
                            assistant_text
                        ):
                            response_placeholder.markdown(
                                (
                                    "<span class='ai-thinking'>"
                                    "Processing local file changes…"
                                    "</span>"
                                ),
                                unsafe_allow_html=True,
                            )
                        else:
                            response_placeholder.markdown(
                                assistant_text + " ▌"
                            )

                    st.session_state[
                        "_ai_scroll_requested"
                    ] = True

                elif event_type in {
                    "TOOL_CALL_START",
                    "TOOL_CALL_END",
                    "TOOL_CALL_RESULT",
                }:
                    tool_name = str(
                        event.get("toolCallName")
                        or tool_names_by_id.get(
                            str(
                                event.get("toolCallId")
                                or ""
                            ),
                            "ALTO tool",
                        )
                    )

                    tool_events.append(
                        {
                            "type": event_type,
                            "toolCallName": tool_name,
                        }
                    )

                    if st.session_state.get(
                        "ai_show_thinking_process",
                        True,
                    ):
                        activity_placeholder.markdown(
                            (
                                '<div class="ai-tool-thinking">'
                                '<span class="ai-tool-spinner"></span>'
                                f'<span>{html.escape(tool_name)}</span>'
                                '<span class="ai-thinking-dots">'
                                '<span>.</span><span>.</span><span>.</span>'
                                '</span>'
                                '</div>'
                            ),
                            unsafe_allow_html=True,
                        )
                    else:
                        activity_placeholder.empty()

                elif event_type == "RUN_ERROR":
                    raise AltoStudioError(
                        str(
                            event.get("message")
                            or "The ALTO Studio run failed."
                        )
                    )

                elif event_type == "RUN_FINISHED":
                    break

        finally:
            activity_placeholder.empty()

        local_action = _extract_local_action(
            assistant_text
        )

        if local_action is not None:
            response_placeholder.markdown(
                (
                    "<span class='ai-thinking'>"
                    "Local file action received. Applying changes…"
                    "</span>"
                ),
                unsafe_allow_html=True,
            )

        local_action = _extract_local_action(
            assistant_text
        )

        if local_action is not None:
            response_placeholder.markdown(
                (
                    "<span class='ai-thinking'>"
                    "Local file action received. Applying changes…"
                    "</span>"
                ),
                unsafe_allow_html=True,
            )

        elif assistant_text.strip():
            response_placeholder.markdown(
                assistant_text
            )

        else:
            response_placeholder.info(
                (
                    "The agent completed the run "
                    "without returning text."
                )
            )



    # Fallback: some agents include the generated code directly in
    # their final Markdown response rather than in TOOL_CALL_ARGS.
    code_candidates.extend(
        _extract_code_from_value(
            assistant_text,
            source="assistant-text",
        )
    )

    return (
        assistant_text,
        tool_events,
        _deduplicate_artifacts(
            remote_artifacts
        ),
        _deduplicate_code_candidates(
            code_candidates
        ),
    )

def _normalized_model_name(
    value: Any,
) -> str:
    """
    Normalise le nom du modèle pour tolérer les espaces,
    tirets, points et différences de casse.
    """
    return re.sub(
        r"[^a-z0-9]+",
        "",
        str(value or "").casefold(),
    )


def _preferred_model_id(
    models: Sequence[AltoModel],
    api_default_model: dict[str, Any],
) -> int:
    """
    Sélectionne GPT 5.6 Luna par défaut lorsqu'il est accessible.

    Ordre de priorité :
    1. correspondance exacte avec AI_DEFAULT_MODEL_NAME ;
    2. correspondance partielle ;
    3. modèle par défaut retourné par ALTO Studio ;
    4. premier modèle accessible.
    """
    if not models:
        raise AltoStudioError(
            "No accessible ALTO Studio model was returned."
        )

    preferred_name = _normalized_model_name(
        AI_DEFAULT_MODEL_NAME
    )

    for model in models:
        if (
            _normalized_model_name(model.name)
            == preferred_name
        ):
            return model.id

    for model in models:
        normalized_name = _normalized_model_name(
            model.name
        )

        if (
            preferred_name in normalized_name
            or normalized_name in preferred_name
        ):
            return model.id

    api_default_model_id = (
        AltoStudioClient._extract_model_id(
            api_default_model
        )
    )

    available_model_ids = {
        model.id
        for model in models
    }

    if (
        api_default_model_id is not None
        and api_default_model_id in available_model_ids
    ):
        return api_default_model_id

    return models[0].id

# =============================================================================
# LOCAL CHAT HISTORY
# =============================================================================

def _read_local_chat_history() -> list[dict[str, Any]]:
    if not AI_CHAT_HISTORY_FILE.exists():
        return []

    try:
        payload = json.loads(
            AI_CHAT_HISTORY_FILE.read_text(
                encoding="utf-8",
            )
        )
    except Exception as exc:
        print(
            f"[ai-assistant] Chat history read error: {exc}",
            file=sys.stderr,
        )
        return []

    if not isinstance(payload, list):
        return []

    now = datetime.now(timezone.utc)
    valid_history: list[dict[str, Any]] = []

    for item in payload:
        if not isinstance(item, dict) or not item.get("local_id"):
            continue

        updated_at = str(
            item.get("updated_at_utc")
            or item.get("created_at_utc")
            or ""
        )

        try:
            item_datetime = datetime.fromisoformat(
                updated_at.replace("Z", "+00:00")
            )
            if item_datetime.tzinfo is None:
                item_datetime = item_datetime.replace(
                    tzinfo=timezone.utc
                )
        except (TypeError, ValueError):
            item_datetime = now

        if (
            now - item_datetime
        ).total_seconds() <= AI_LOCAL_CHAT_HISTORY_MAX_AGE_SECONDS:
            valid_history.append(item)

    if len(valid_history) != len(payload):
        _write_local_chat_history(valid_history)

    return valid_history


def _write_local_chat_history(
    history: list[dict[str, Any]],
) -> None:
    AI_CHAT_HISTORY_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_path = (
        AI_CHAT_HISTORY_FILE.with_name(
            f".{AI_CHAT_HISTORY_FILE.name}."
            f"{uuid.uuid4().hex}.tmp"
        )
    )

    try:
        temporary_path.write_text(
            json.dumps(
                history[:AI_MAX_LOCAL_CHAT_HISTORY],
                ensure_ascii=False,
                indent=2,
                default=str,
            ),
            encoding="utf-8",
        )

        os.replace(
            temporary_path,
            AI_CHAT_HISTORY_FILE,
        )

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass


def _history_safe_messages(
    messages: Sequence[dict[str, Any]],
) -> list[dict[str, Any]]:
    """
    Prépare les messages pour JSON.

    Les données binaires des images et des fichiers ne sont pas enregistrées
    dans le fichier d'historique.
    """
    output: list[dict[str, Any]] = []

    for message in messages:
        if not isinstance(message, dict):
            continue

        safe_attachments: list[dict[str, Any]] = []

        for attachment in message.get(
            "attachments",
            [],
        ):
            if not isinstance(attachment, dict):
                continue

            safe_attachments.append(
                {
                    "name": str(
                        attachment.get("name")
                        or "attachment"
                    ),
                    "mime_type": str(
                        attachment.get("mime_type")
                        or ""
                    ),
                    "data": None,
                }
            )

        safe_artifacts: list[dict[str, Any]] = []

        for artifact in message.get(
            "artifacts",
            [],
        ):
            if not isinstance(artifact, dict):
                continue

            safe_artifacts.append(
                {
                    "name": str(
                        artifact.get("name")
                        or "file"
                    ),
                    "mime_type": str(
                        artifact.get("mime_type")
                        or "application/octet-stream"
                    ),
                    "data": None,
                    "source": str(
                        artifact.get("source")
                        or ""
                    ),
                    "error": str(
                        artifact.get("error")
                        or ""
                    ),
                    "saved_path": str(
                        artifact.get("saved_path")
                        or ""
                    ),
                }
            )

        output.append(
            {
                "role": str(
                    message.get("role")
                    or "assistant"
                ),
                "content": str(
                    message.get("content")
                    or ""
                ),
                "attachments": safe_attachments,
                "tool_events": list(
                    message.get("tool_events")
                    or []
                ),
                "artifacts": safe_artifacts,
            }
        )

    return output


def _chat_history_title(
    messages: Sequence[dict[str, Any]],
) -> str:
    for message in messages:
        if str(
            message.get("role") or ""
        ) != "user":
            continue

        content = re.sub(
            r"\s+",
            " ",
            str(
                message.get("content")
                or ""
            ),
        ).strip()

        if content:
            return (
                content[:70] + "…"
                if len(content) > 70
                else content
            )

    return "New conversation"


def _save_current_chat_history() -> None:
    messages = st.session_state.get(
        "ai_messages",
        [],
    )

    if not isinstance(messages, list) or not messages:
        return

    local_id = str(
        st.session_state.get(
            "ai_local_chat_id"
        )
        or uuid.uuid4()
    )

    st.session_state[
        "ai_local_chat_id"
    ] = local_id

    now = datetime.now(
        timezone.utc
    ).isoformat(
        timespec="seconds"
    )

    history = _read_local_chat_history()

    previous_record = next(
        (
            item
            for item in history
            if item.get("local_id") == local_id
        ),
        None,
    )

    record = {
        "local_id": local_id,
        "title": _chat_history_title(
            messages
        ),
        "created_at_utc": (
            previous_record.get(
                "created_at_utc",
                now,
            )
            if previous_record
            else now
        ),
        "updated_at_utc": now,
        "conversation_id": st.session_state.get(
            "ai_conversation_id"
        ),
        "agent_uid": st.session_state.get(
            "ai_selected_agent_uid"
        ),
        "model_id": st.session_state.get(
            "ai_selected_model_id"
        ),
        "messages": _history_safe_messages(
            messages
        ),
    }

    history = [
        item
        for item in history
        if item.get("local_id") != local_id
    ]

    history.insert(
        0,
        record,
    )

    _write_local_chat_history(
        history
    )


def _start_new_ai_conversation() -> None:
    _save_current_chat_history()

    st.session_state[
        "ai_messages"
    ] = []

    st.session_state[
        "ai_conversation_id"
    ] = None

    st.session_state[
        "ai_local_chat_id"
    ] = None

    st.session_state[
        "ai_pending_request"
    ] = None

    st.session_state[
        "ai_history_selection"
    ] = ""

    st.session_state[
        "_ai_scroll_requested"
    ] = False


def _load_selected_chat_callback() -> None:
    selected_id = str(
        st.session_state.get(
            "ai_history_selection",
            "",
        )
        or ""
    )

    if not selected_id:
        return

    history = _read_local_chat_history()

    record = next(
        (
            item
            for item in history
            if str(
                item.get("local_id")
            ) == selected_id
        ),
        None,
    )

    if record is None:
        return

    current_local_id = st.session_state.get(
        "ai_local_chat_id"
    )

    if (
        current_local_id
        and current_local_id != selected_id
    ):
        _save_current_chat_history()

    st.session_state[
        "ai_local_chat_id"
    ] = selected_id

    st.session_state[
        "ai_messages"
    ] = list(
        record.get("messages")
        or []
    )

    st.session_state[
        "ai_conversation_id"
    ] = record.get(
        "conversation_id"
    )

    st.session_state[
        "ai_pending_request"
    ] = None

    st.session_state[
        "_ai_history_agent_uid_pending"
    ] = record.get(
        "agent_uid"
    )

    st.session_state[
        "_ai_history_model_id_pending"
    ] = record.get(
        "model_id"
    )


def _delete_selected_chat_callback() -> None:
    selected_id = str(
        st.session_state.get(
            "ai_history_selection",
            "",
        )
        or ""
    )

    if not selected_id:
        return

    history = [
        item
        for item in _read_local_chat_history()
        if str(
            item.get("local_id")
        ) != selected_id
    ]

    _write_local_chat_history(
        history
    )

    if (
        st.session_state.get(
            "ai_local_chat_id"
        )
        == selected_id
    ):
        st.session_state[
            "ai_messages"
        ] = []

        st.session_state[
            "ai_conversation_id"
        ] = None

        st.session_state[
            "ai_local_chat_id"
        ] = None

    st.session_state[
        "ai_history_selection"
    ] = ""


def _delete_all_chats_callback() -> None:
    _write_local_chat_history([])

    st.session_state[
        "ai_messages"
    ] = []

    st.session_state[
        "ai_conversation_id"
    ] = None

    st.session_state[
        "ai_local_chat_id"
    ] = None

    st.session_state[
        "ai_history_selection"
    ] = ""

# =============================================================================
# SESSION STATE
# =============================================================================

def _initialize_ai_state() -> None:
    saved_output_folder = (
        _saved_output_folder()
    )
    saved_input_folder = (
    _saved_input_folder()
    )
    saved_auto_prompt = _saved_auto_prompt()

    defaults: dict[
        str,
        Any,
    ] = {
        "ai_messages": [],
        "ai_web_browsing_enabled": (
            AI_WEB_BROWSING_ENABLED
        ),
        "ai_last_web_search_used": False,
        "ai_last_web_search_error": "",
        "ai_conversation_id": None,
        "ai_show_token_guide": False,
        "ai_pending_request": None,
        "ai_pending_document_candidates": [],
        "ai_selected_tool_ids": [],
        "ai_selected_mcp_tool_ids": [],
        "ai_selected_kb_ids": [],
        "ai_show_thinking_process": True,
        "ai_remote_history_selection": "",
        "ai_selected_agent_uid": (
            GENERAL_ASSISTANT_UID
        ),
        "ai_selected_model_id": None,
        "ai_reasoning_effort": (
            AI_DEFAULT_REASONING_EFFORT
        ),
        "ai_use_memory": (
            AI_USE_MEMORY
        ),
        "ai_show_advanced_settings": False,
        "ai_show_connection_settings": False,
        "ai_auto_prompt": saved_auto_prompt,
        "ai_selected_tool_labels": [],
        "ai_selected_mcp_tool_labels": [],
        "ai_selected_kb_labels": [],
        "ai_output_folder": (
            saved_output_folder
        ),
        
        "ai_input_folder": saved_input_folder,
        "_ai_module_initialized": False,
        "_ai_scroll_requested": False,
        "ai_local_chat_id": None,
        "ai_history_search": "",
        "ai_history_selection": "",

    }

    for key, value in defaults.items():
        st.session_state.setdefault(
            key,
            value,
        )


def _reset_ai_conversation() -> None:
    _save_current_chat_history()

    st.session_state[
        "ai_messages"
    ] = []

    st.session_state[
        "ai_conversation_id"
    ] = None

    st.session_state[
        "ai_local_chat_id"
    ] = None

    st.session_state[
        "ai_pending_request"
    ] = None

    st.session_state[
        "ai_pending_document_candidates"
    ] = []

    st.session_state[
        "_ai_scroll_requested"
    ] = False

def _reset_ai_conversation_after_settings_change() -> None:
    """
    Conserve l'historique visible, mais crée un nouveau thread ALTO
    au prochain message afin d'appliquer les nouveaux paramètres.
    """
    _save_current_chat_history()

    st.session_state[
        "ai_conversation_id"
    ] = None

    st.session_state[
        "ai_pending_request"
    ] = None


def _toggle_advanced_settings() -> None:
    st.session_state[
        "ai_show_advanced_settings"
    ] = not st.session_state.get(
        "ai_show_advanced_settings",
        False,
    )


def _toggle_connection_settings() -> None:
    st.session_state[
        "ai_show_connection_settings"
    ] = not st.session_state.get(
        "ai_show_connection_settings",
        False,
    )


# =============================================================================
# AUTO SCROLL
# =============================================================================

def _render_auto_scroll_controller() -> None:
    """
    Installe un contrôleur de défilement dans le document parent.

    Le défilement automatique est annulé dès que l'utilisateur remonte
    manuellement avec la molette, le pavé tactile ou le doigt. Il ne peut
    être réactivé qu'en cliquant sur le bouton « Latest ».
    """
    components.html(
        """
<script>
(function () {
  try {
    const parentWindow = window.parent;
    const parentDocument = parentWindow.document;
    const state = parentWindow.__alphaAiScrollState || {};

    if (state.interval) {
      parentWindow.clearInterval(state.interval);
    }

    let frame = 0;
    state.autoScrollEnabled = true;
    state.userIsNearBottom = true;

    function getScrollTargets() {
      return [
        parentDocument.querySelector('[data-testid="stAppViewContainer"]'),
        parentDocument.querySelector('[data-testid="stMain"]'),
        parentDocument.querySelector('section.main'),
        parentDocument.scrollingElement,
        parentDocument.documentElement,
        parentDocument.body,
      ].filter(Boolean);
    }

    function isNearBottom(element) {
      return (
        element.scrollHeight - element.scrollTop - element.clientHeight
        <= 180
      );
    }

    function updateScrollPosition() {
      const targets = getScrollTargets();
      state.userIsNearBottom = targets.some(isNearBottom);
    }

    function cancelAutoScroll() {
      state.autoScrollEnabled = false;
      state.userIsNearBottom = false;
      if (frame) {
        parentWindow.cancelAnimationFrame(frame);
        frame = 0;
      }
    }

    function scrollToLatest(behavior) {
      const anchor = parentDocument.getElementById(
        "alpha-ai-chat-bottom-anchor"
      );

      if (anchor) {
        anchor.scrollIntoView({
          behavior: behavior || "auto",
          block: "end",
          inline: "nearest",
        });
      }

      getScrollTargets().forEach(function (element) {
        try {
          element.scrollTo({
            top: element.scrollHeight,
            behavior: behavior || "auto",
          });
        } catch (error) {
          element.scrollTop = element.scrollHeight;
        }
      });

      state.autoScrollEnabled = true;
      state.userIsNearBottom = true;
    }

    function scheduleScroll(behavior) {
      if (
        !state.autoScrollEnabled
        || (!state.userIsNearBottom && behavior !== "smooth")
      ) {
        return;
      }

      if (frame) {
        parentWindow.cancelAnimationFrame(frame);
      }

      frame = parentWindow.requestAnimationFrame(function () {
        frame = 0;
        scrollToLatest(behavior);
      });
    }

    getScrollTargets().forEach(function (element) {
      element.addEventListener(
        "scroll",
        updateScrollPosition,
        { passive: true }
      );
    });

    parentDocument.addEventListener(
      "wheel",
      function (event) {
        if (event.deltaY < 0) {
          cancelAutoScroll();
        }
      },
      { passive: true }
    );

    parentDocument.addEventListener(
      "touchmove",
      function (event) {
        if (event.touches.length && state.lastTouchY !== undefined) {
          if (event.touches[0].clientY > state.lastTouchY) {
            cancelAutoScroll();
          }
        }
        if (event.touches.length) {
          state.lastTouchY = event.touches[0].clientY;
        }
      },
      { passive: true }
    );

    parentDocument.addEventListener(
      "touchend",
      function () {
        state.lastTouchY = undefined;
      },
      { passive: true }
    );

    const observer = new MutationObserver(function () {
      scheduleScroll("auto");
    });

    observer.observe(parentDocument.body, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: ["style", "class"],
    });

    const resizeObserver = typeof ResizeObserver === "function"
      ? new ResizeObserver(function () {
          scheduleScroll("auto");
        })
      : null;

    if (resizeObserver) {
      resizeObserver.observe(parentDocument.body);
    }

    state.interval = parentWindow.setInterval(function () {
      if (
        state.autoScrollEnabled
        && parentDocument.getElementById("alpha-ai-chat-bottom-anchor")
      ) {
        scheduleScroll("auto");
      }
    }, 160);

    state.scrollToLatest = function () {
      scrollToLatest("smooth");
    };

    state.cancelAutoScroll = cancelAutoScroll;
    parentWindow.__alphaAiScrollState = state;
    parentWindow.__alphaAiScrollControllerInstalled = true;

    scheduleScroll("auto");
    parentWindow.setTimeout(function () {
      scheduleScroll("auto");
    }, 100);
    parentWindow.setTimeout(function () {
      scheduleScroll("auto");
    }, 300);

  } catch (error) {
    console.warn("AI auto-scroll unavailable:", error);
  }
})();
</script>
""",
        height=0,
        scrolling=False,
    )


def _render_chat_bottom_anchor() -> None:
    st.markdown(
        (
            '<div id="alpha-ai-chat-bottom-anchor" '
            'style="height:1px;scroll-margin-bottom:6rem;"></div>'
        ),
        unsafe_allow_html=True,
    )


def _render_scroll_to_bottom_button() -> None:
    components.html(
        """
<script>
(function () {
  try {
    const parentWindow = window.parent;
    const parentDocument = parentWindow.document;
    const buttonId = "alpha-ai-scroll-bottom-button";

    let button = parentDocument.getElementById(buttonId);

    function scrollToLatest() {
      const state = parentWindow.__alphaAiScrollState;

      if (state && typeof state.scrollToLatest === "function") {
        state.scrollToLatest();
        return;
      }

      const anchor = parentDocument.getElementById(
        "alpha-ai-chat-bottom-anchor"
      );

      if (anchor) {
        anchor.scrollIntoView({
          behavior: "smooth",
          block: "end",
          inline: "nearest",
        });
      }

      [
        parentDocument.querySelector('[data-testid="stAppViewContainer"]'),
        parentDocument.querySelector('[data-testid="stMain"]'),
        parentDocument.scrollingElement,
        parentDocument.documentElement,
        parentDocument.body,
      ].filter(Boolean).forEach(function (element) {
        try {
          element.scrollTo({
            top: element.scrollHeight,
            behavior: "smooth",
          });
        } catch (error) {
          element.scrollTop = element.scrollHeight;
        }
      });
    }

    if (!button) {
      button = parentDocument.createElement("button");
      button.id = buttonId;
      button.type = "button";
      button.textContent = "↓ Latest";
      button.title = "Go to the latest message";
      button.style.cssText = [
        "position:fixed",
        "right:1.1rem",
        "bottom:1.1rem",
        "z-index:2147483000",
        "padding:0.42rem 0.78rem",
        "border:2px solid rgba(97,213,248,0.90)",
        "border-radius:999px",
        "background:linear-gradient(135deg,rgba(0,160,227,0.94),rgba(0,79,159,0.94))",
        "color:#FFFFFF",
        "font-size:0.72rem",
        "font-weight:850",
        "cursor:pointer",
        "pointer-events:auto",
        "box-shadow:0 0 0 2px rgba(56,194,255,0.14),0 10px 26px rgba(0,0,0,0.34)",
      ].join(";");

      parentDocument.body.appendChild(button);
    }

    button.onclick = function (event) {
      event.preventDefault();
      event.stopPropagation();
      scrollToLatest();
    };
  } catch (error) {
    console.warn("AI bottom button unavailable:", error);
  }
})();
</script>
""",
        height=0,
        scrolling=False,
    )


# =============================================================================
# CSS
# =============================================================================

def apply_ai_assistant_css() -> None:
    st.markdown(
        """
<style>
html,
body,
[data-testid="stAppViewContainer"],
.stApp {
  background:
    radial-gradient(
      circle at 10% 5%,
      rgba(0,160,227,0.20),
      transparent 23%
    ),
    radial-gradient(
      circle at 86% 12%,
      rgba(57,178,182,0.12),
      transparent 21%
    ),
    linear-gradient(
      180deg,
      #080E19 0%,
      #111B2D 100%
    ) !important;
  color: #F4FAFF !important;
}

[data-testid="stHeader"] {
  background: transparent !important;
}

.block-container {
  max-width: 1480px !important;
  padding-top: 0.75rem !important;
  padding-bottom: 2rem !important;
}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(
      180deg,
      rgba(8,14,25,0.98),
      rgba(6,11,21,0.97)
    ) !important;
  border-right:
    1px solid rgba(56,194,255,0.16);
}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {
  color:
    rgba(244,250,255,0.92) !important;
}

.ai-hero {
  width: min(100%,1080px);
  margin: 0.1rem auto 0.75rem;
  padding: 1rem 1.2rem;
  text-align: center;
  border:
    1px solid rgba(56,194,255,0.30);
  border-radius: 24px;
  background:
    radial-gradient(
      circle at 15% 20%,
      rgba(0,160,227,0.20),
      transparent 24%
    ),
    radial-gradient(
      circle at 85% 20%,
      rgba(57,178,182,0.11),
      transparent 22%
    ),
    linear-gradient(
      180deg,
      rgba(11,17,30,0.90),
      rgba(7,13,25,0.74)
    );
  box-shadow:
    0 20px 58px rgba(0,0,0,0.38),
    inset 0 1px 0 rgba(255,255,255,0.05);
}

.ai-hero-title {
  color: #F4FAFF;
  font-size:
    clamp(1.65rem,3.8vw,2.85rem);
  font-weight: 900;
  line-height: 1;
  letter-spacing: -0.045em;
}

.ai-hero-subtitle {
  margin-top: 0.45rem;
  color:
    rgba(244,250,255,0.64);
  font-size: 0.80rem;
}

.ai-status-card {
  width: min(100%,1080px);
  margin: 0 auto 0.75rem;
  padding: 0.65rem 0.8rem;
  border:
    1px solid rgba(56,194,255,0.22);
  border-radius: 13px;
  background:
    linear-gradient(
      180deg,
      rgba(15,23,38,0.88),
      rgba(9,15,27,0.82)
    );
  color:
    rgba(244,250,255,0.80);
  font-size: 0.76rem;
}

.ai-output-folder {
  color: #8AE8DC;
  font-weight: 850;
}

.ai-welcome-card {
  width: min(100%,860px);
  margin: 0.8rem auto;
  padding: 1.15rem;
  text-align: center;
  border:
    1px dashed rgba(56,194,255,0.34);
  border-radius: 18px;
  background:
    rgba(255,255,255,0.025);
}

.ai-welcome-title {
  color: #DDF7FF;
  font-size: 0.96rem;
  font-weight: 900;
}

.ai-welcome-text {
  margin-top: 0.35rem;
  color:
    rgba(244,250,255,0.56);
  font-size: 0.76rem;
  line-height: 1.5;
}

div[data-testid="stChatMessage"],
div[data-testid="stChatInput"] {
  width: min(100%,1080px) !important;
  margin-left: auto !important;
  margin-right: auto !important;
}

div[data-testid="stChatMessage"] {
  padding: 0.8rem 0.95rem !important;
  border:
    1px solid rgba(56,194,255,0.16) !important;
  border-radius: 16px !important;
  background:
    linear-gradient(
      180deg,
      rgba(15,23,38,0.82),
      rgba(9,15,27,0.76)
    ) !important;
}

div[data-testid="stChatInput"] > div {
  border:
    1px solid rgba(56,194,255,0.62) !important;
  border-radius: 16px !important;
  background: #0E1422 !important;
}

div[data-testid="stChatInput"] textarea {
  color: #F4FAFF !important;
  -webkit-text-fill-color:
    #F4FAFF !important;
  caret-color: #61D5F8 !important;
}

section[data-testid="stSidebar"]
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
section[data-testid="stSidebar"]
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
section[data-testid="stSidebar"]
div[data-testid="stTextInput"] div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-testid="stTextInput"] div[data-baseweb="base-input"],
section[data-testid="stSidebar"]
div[data-baseweb="select"] > div,
section[data-testid="stSidebar"]
div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-baseweb="base-input"] {
  min-height: 46px !important;
  border:
    2px solid rgba(56,194,255,0.72) !important;
  border-radius: 12px !important;
  background: #0E1422 !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.10),
    0 8px 22px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]:focus-within div[data-baseweb="select"] > div,
section[data-testid="stSidebar"]
div[data-testid="stMultiSelect"]:focus-within div[data-baseweb="select"] > div,
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]:focus-within div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]:focus-within div[data-baseweb="base-input"] {
  border-color: #8AE8FF !important;
  box-shadow:
    0 0 0 3px rgba(56,194,255,0.14),
    0 10px 26px rgba(0,0,0,0.24) !important;
}

section[data-testid="stSidebar"]
div[data-baseweb="select"] *,
section[data-testid="stSidebar"]
input {
  color: #F4FAFF !important;
  -webkit-text-fill-color:
    #F4FAFF !important;
}

.stButton > button {
  color: #FFFFFF !important;
  -webkit-text-fill-color:
    #FFFFFF !important;
  border:
    1px solid rgba(56,194,255,0.62) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  font-weight: 850 !important;
}

.stButton > button:hover {
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #006AB8
    ) !important;
}

.ai-thinking {
  color: #9BE4FF;
  font-size: 0.80rem;
  font-weight: 750;
}

.ai-tool-thinking {
  display: inline-flex;
  align-items: center;
  gap: 0.42rem;
  margin-top: 0.35rem;
  color: #9BE4FF;
  font-size: 0.74rem;
  font-weight: 800;
}

.ai-tool-spinner {
  width: 15px;
  height: 15px;
  display: inline-block;
  flex: 0 0 auto;
  border: 2px solid rgba(255,255,255,0.16);
  border-top-color: #38C2FF;
  border-right-color: #39B2B6;
  border-radius: 50%;
  animation: aiToolSpin 0.78s linear infinite;
}

.ai-thinking-dots {
  display: inline-flex;
  min-width: 1.1rem;
  color: #61D5F8;
}

.ai-thinking-dots span {
  opacity: 0.25;
  animation: aiThinkingDot 1.15s infinite;
}

.ai-thinking-dots span:nth-child(2) {
  animation-delay: 0.18s;
}

.ai-thinking-dots span:nth-child(3) {
  animation-delay: 0.36s;
}

@keyframes aiToolSpin {
  to { transform: rotate(360deg); }
}

@keyframes aiThinkingDot {
  0%, 55%, 100% { opacity: 0.25; }
  25% { opacity: 1; }
}

.ai-chat-author {
  margin-bottom: 0.28rem;
  color: #DDF7FF;
  font-size: 0.72rem;
  font-weight: 900;
}

.ai-chat-author-assistant {
  display: inline-flex;
  align-items: center;
  gap: 0.35rem;
  color: #8AE8DC !important;
  -webkit-text-fill-color: #8AE8DC !important;
  text-shadow:
    0 0 12px rgba(57,178,182,0.30),
    0 0 20px rgba(0,160,227,0.18);
}

.ai-chat-author-assistant::before {
  content: "✦";
  color: #38C2FF;
  -webkit-text-fill-color: #38C2FF;
}

.ai-chat-author-user {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}

/* Réponse assistant : contour vert/bleu */
div[data-testid="stChatMessage"]:has(
  .ai-chat-author-assistant
) {
  border:
    1px solid rgba(74,225,205,0.68) !important;

  background:
    radial-gradient(
      circle at 0% 0%,
      rgba(57,178,182,0.13),
      transparent 34%
    ),
    linear-gradient(
      180deg,
      rgba(10,29,39,0.90),
      rgba(8,18,31,0.88)
    ) !important;

  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 12px 30px rgba(0,0,0,0.24),
    0 0 22px rgba(57,178,182,0.10),
    inset 3px 0 0 rgba(57,178,182,0.85),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

/* Message utilisateur : contour bleu plus discret */
div[data-testid="stChatMessage"]:has(
  .ai-chat-author-user
) {
  border:
    1px solid rgba(56,194,255,0.24) !important;

  box-shadow:
    inset 3px 0 0 rgba(0,160,227,0.42) !important;
}

.ai-generation-success {
  margin-top: 0.55rem;
  padding: 0.55rem 0.7rem;
  border:
    1px solid rgba(51,196,129,0.25);
  border-radius: 10px;
  background:
    rgba(51,196,129,0.08);
  color: #A6F5CE;
  font-size: 0.72rem;
  line-height: 1.4;
}
.st-key-ai_token_guide_button button {
  min-height: 36px !important;
  border: 1px solid rgba(57,178,182,0.46) !important;
  background: rgba(57,178,182,0.07) !important;
  color: #A6F5E9 !important;
  -webkit-text-fill-color: #A6F5E9 !important;
  box-shadow: none !important;
  font-size: 0.72rem !important;
  font-weight: 750 !important;
}

.st-key-ai_token_guide_button button:hover {
  border-color: #74E1D2 !important;
  background: rgba(57,178,182,0.14) !important;
}

.ai-token-guide {
  margin: 0.65rem 0 0.9rem;
  padding: 0.85rem 1rem;
  border: 1px solid rgba(57,178,182,0.24);
  border-radius: 13px;
  background: rgba(57,178,182,0.07);
  color: rgba(244,250,255,0.80);
  font-size: 0.76rem;
  line-height: 1.5;
}

.ai-token-guide a {
  color: #74E1D2;
  font-weight: 800;
}
.ai-hero-orb {
  width: 44px;
  height: 44px;
  margin: 0 auto 0.55rem;
  border-radius: 50%;
  background:
    radial-gradient(
      circle at 35% 28%,
      #DDF7FF,
      #38C2FF 25%,
      #00A0E3 56%,
      #004F9F 100%
    );
  box-shadow:
    0 0 18px rgba(56,194,255,0.65),
    0 0 44px rgba(0,160,227,0.24);
  animation: aiHeroPulse 2.4s ease-in-out infinite;
}

@keyframes aiHeroPulse {
  0%,
  100% {
    transform: scale(0.94);
  }

  50% {
    transform: scale(1.06);
  }
}

/* =========================================================================
   AI Assistant — complete sidebar override
   ========================================================================= */

html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"] {
  width: 390px !important;
  min-width: 390px !important;
  max-width: 390px !important;

  background:
    radial-gradient(
      circle at 15% 4%,
      rgba(0,160,227,0.15),
      transparent 24%
    ),
    linear-gradient(
      180deg,
      #07101D 0%,
      #0A1424 52%,
      #07101D 100%
    ) !important;

  border-right:
    1px solid rgba(56,194,255,0.30) !important;

  box-shadow:
    18px 0 48px rgba(0,0,0,0.28),
    inset -1px 0 0 rgba(255,255,255,0.035) !important;
}

html body section[data-testid="stSidebar"]
[data-testid="stSidebarContent"] {
  padding: 0.75rem 0.85rem 1.2rem !important;
}

html body section[data-testid="stSidebar"] h2,
html body section[data-testid="stSidebar"] h3 {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}

html body section[data-testid="stSidebar"] hr {
  margin: 0.8rem 0 !important;
  border-color: rgba(56,194,255,0.15) !important;
}

html body section[data-testid="stSidebar"]
div[data-testid="stTextInput"],
html body section[data-testid="stSidebar"]
div[data-testid="stSelectbox"],
html body section[data-testid="stSidebar"]
div[data-testid="stMultiSelect"] {
  margin-bottom: 0.55rem !important;
}

html body section[data-testid="stSidebar"]
div[data-baseweb="input"],
html body section[data-testid="stSidebar"]
div[data-baseweb="base-input"],
html body section[data-testid="stSidebar"]
div[data-baseweb="select"] > div {
  min-height: 44px !important;

  background:
    linear-gradient(
      180deg,
      rgba(15,27,45,0.98),
      rgba(9,18,32,0.98)
    ) !important;

  border:
    1px solid rgba(56,194,255,0.42) !important;

  border-radius: 11px !important;

  box-shadow:
    0 8px 22px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

html body section[data-testid="stSidebar"]
div[data-baseweb="input"]:focus-within,
html body section[data-testid="stSidebar"]
div[data-baseweb="base-input"]:focus-within,
html body section[data-testid="stSidebar"]
div[data-baseweb="select"]:focus-within > div {
  border-color: #61D5F8 !important;

  box-shadow:
    0 0 0 3px rgba(0,160,227,0.11),
    0 10px 26px rgba(0,0,0,0.24) !important;
}

html body section[data-testid="stSidebar"]
.stButton > button {
  min-height: 40px !important;

  border:
    1px solid rgba(56,194,255,0.48) !important;

  border-radius: 11px !important;

  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.84),
      rgba(0,79,159,0.82)
    ) !important;

  box-shadow:
    0 8px 20px rgba(0,0,0,0.20) !important;

  font-size: 0.76rem !important;
  font-weight: 850 !important;
}
/* =========================================================================
   AI sidebar — user-friendly layout
   ========================================================================= */

html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"] {
  width: 410px !important;
  min-width: 410px !important;
  max-width: 410px !important;
}

html body section[data-testid="stSidebar"]
[data-testid="stSidebarContent"] {
  padding: 0.8rem 0.9rem 1.5rem !important;
}

.ai-sidebar-brand {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  margin: 0.2rem 0 0.9rem;
  padding: 0.85rem;
  border: 1px solid rgba(56,194,255,0.28);
  border-radius: 16px;
  background:
    radial-gradient(
      circle at 0% 0%,
      rgba(0,160,227,0.15),
      transparent 40%
    ),
    linear-gradient(
      180deg,
      rgba(15,27,45,0.94),
      rgba(9,18,32,0.92)
    );
  box-shadow:
    0 10px 28px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.05);
}

.ai-sidebar-brand-icon {
  width: 42px;
  height: 42px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 auto;
  border: 1px solid rgba(56,194,255,0.48);
  border-radius: 13px;
  background: rgba(0,160,227,0.14);
  color: #61D5F8 !important;
  -webkit-text-fill-color: #61D5F8 !important;
  font-size: 1.15rem;
  box-shadow: 0 0 18px rgba(0,160,227,0.16);
}

.ai-sidebar-brand-title {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  font-size: 0.95rem;
  font-weight: 900;
}

.ai-sidebar-brand-subtitle {
  margin-top: 0.12rem;
  color: rgba(244,250,255,0.55) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.55) !important;
  font-size: 0.70rem;
}

html body section[data-testid="stSidebar"]
details[data-testid="stExpander"] {
  margin-bottom: 0.55rem !important;
  overflow: hidden !important;
  border: 1px solid rgba(56,194,255,0.20) !important;
  border-radius: 14px !important;
  background:
    linear-gradient(
      180deg,
      rgba(13,23,39,0.90),
      rgba(8,16,29,0.86)
    ) !important;
  box-shadow:
    0 8px 22px rgba(0,0,0,0.16),
    inset 0 1px 0 rgba(255,255,255,0.035) !important;
}

html body section[data-testid="stSidebar"]
details[data-testid="stExpander"] summary {
  min-height: 44px !important;
  padding: 0.65rem 0.8rem !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  background: rgba(0,160,227,0.055) !important;
  font-size: 0.78rem !important;
  font-weight: 850 !important;
}

html body section[data-testid="stSidebar"]
details[data-testid="stExpander"][open] summary {
  border-bottom: 1px solid rgba(56,194,255,0.14) !important;
  background: rgba(0,160,227,0.10) !important;
}

html body section[data-testid="stSidebar"]
details[data-testid="stExpander"] > div {
  padding: 0.65rem 0.75rem 0.8rem !important;
}

.ai-capability-ready {
  margin: 0.45rem 0 0.7rem;
  padding: 0.55rem 0.7rem;
  display: flex;
  align-items: center;
  gap: 0.5rem;
  border: 1px solid rgba(51,196,129,0.25);
  border-radius: 10px;
  background: rgba(51,196,129,0.08);
  color: #A6F5CE !important;
  -webkit-text-fill-color: #A6F5CE !important;
  font-size: 0.72rem;
  font-weight: 800;
}

.ai-capability-dot {
  width: 8px;
  height: 8px;
  flex: 0 0 auto;
  border-radius: 50%;
  background: #33C481;
  box-shadow: 0 0 10px rgba(51,196,129,0.58);
}

.ai-history-count {
  min-height: 40px;
  display: flex;
  align-items: center;
  justify-content: center;
  color: rgba(244,250,255,0.54) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.54) !important;
  font-size: 0.70rem;
  font-weight: 750;
}

</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# UI COMPONENTS
# =============================================================================

def _render_hero() -> None:
    st.markdown(
        """
<div class="ai-hero">
  <div class="ai-hero-orb" aria-hidden="true"></div>

  <div class="ai-hero-title">
    AI Assistant
  </div>

  <div class="ai-hero-subtitle">
    ALTO Studio agents with secure local document generation.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

def _toggle_token_guide() -> None:
    st.session_state[
        "ai_show_token_guide"
    ] = not st.session_state.get(
        "ai_show_token_guide",
        False,
    )

def _render_token_configuration() -> None:
    guide_column, _ = st.columns(
        [1, 2]
    )

    with guide_column:
        st.button(
            "How to retrieve my token",
            key="ai_token_guide_button",
            use_container_width=True,
            on_click=_toggle_token_guide,
        )

    if st.session_state.get(
        "ai_show_token_guide",
        False,
    ):
        st.markdown(
            """
<div class="ai-token-guide">
  <strong>How to retrieve your API token</strong>
  <ol>
    <li>Open ALTO Studio.</li>
    <li>Go to Settings → Profile.</li>
    <li>Scroll down to API token.</li>
    <li>Copy your personal token.</li>
    <li>Paste it below and save securely.</li>
  </ol>

  <a
    href="https://studio.intramundi.com/studio/settings/profile"
    target="_blank"
    rel="noopener noreferrer"
  >
    Open ALTO Studio profile
  </a>
</div>
""",
            unsafe_allow_html=True,
        )

    st.info(
        (
            "Enter your personal ALTO Studio token. "
            "It will be stored in Windows Credential Manager."
        )
    )

    with st.form(
        "ai_token_configuration_form",
        clear_on_submit=False,
    ):
        token_input = st.text_input(
            "Permanent ALTO Studio token",
            type="password",
            placeholder="Paste your personal API token",
        )

        submitted = st.form_submit_button(
            "Save securely and connect",
            type="primary",
            use_container_width=True,
        )

    # Aucun loader avant le clic.
    if not submitted:
        return

    clean_token = str(
        token_input or ""
    ).strip()

    if not clean_token:
        st.error(
            "Please enter your token."
        )
        return

    token_loader = st.empty()
    loader_fact = _next_loader_fact()

    _update_loader(
        token_loader,
        title="Connecting securely",
        detail=(
            "Validating your token and loading your "
            "ALTO Studio workspace…"
        ),
        progress=35,
        fact=loader_fact,
    )

    try:
        client = AltoStudioClient(
            clean_token
        )

        default_model = (
            client.get_default_model()
        )

        _update_loader(
            token_loader,
            title="Loading AI models",
            detail=(
                "Retrieving accessible models and agents…"
            ),
            progress=70,
            fact=loader_fact,
        )

        models = client.list_models(
            default_model
        )

        agents = client.list_agents()

        if not models:
            raise AltoStudioError(
                "No accessible ALTO Studio model was returned."
            )

        save_token_to_windows_credential_manager(
            clean_token
        )
        token_fingerprint = hashlib.sha256(
            clean_token.encode("utf-8")
        ).hexdigest()[:16]

        st.session_state[
            "_ai_token_override"
        ] = clean_token

        st.session_state[
            "_ai_token_fingerprint"
        ] = token_fingerprint

        st.session_state[
            "_ai_agents"
        ] = agents

        st.session_state[
            "_ai_models"
        ] = models

        st.session_state[
            "_ai_default_model"
        ] = default_model

        st.session_state[
            "ai_selected_model_id"
        ] = _preferred_model_id(
            models,
            default_model,
        )

        st.session_state[
            "_ai_module_initialized"
        ] = True

        _update_loader(
            token_loader,
            title="AI Assistant ready",
            detail=(
                f"{len(models)} model(s) and "
                f"{len(agents)} agent(s) available."
            ),
            progress=100,
            fact=loader_fact,
        )

    except Exception as exc:
        # Le loader doit toujours être supprimé en cas d'erreur.
        token_loader.empty()

        st.error(
            (
                "Unable to validate or save "
                "the ALTO Studio token."
            )
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return
    
    _reset_ai_conversation()

    time.sleep(0.20)
    token_loader.empty()

    # Rerun complet nécessaire après la première authentification.
    # Un fragment rerun ne reconstruit pas toujours correctement la sidebar
    # et le workspace après la disparition du formulaire de token.
    st.rerun()


def _available_capabilities(
    agents: Sequence[AltoAgent],
    selected_agent: AltoAgent | None,
) -> tuple[
    dict[int, str],
    dict[int, str],
    dict[int, str],
]:
    """
    Pour un agent Studio, seuls ses propres tools sont proposés.

    Pour ALTO General Assistant, on construit l'union des tools accessibles
    visibles dans les agents retournés par ALTO Studio.
    """
    tools: dict[int, str] = {}
    mcp_tools: dict[int, str] = {}
    knowledge_bases: dict[int, str] = {}

    source_agents = (
        [selected_agent]
        if selected_agent is not None
        else list(agents)
    )

    for agent in source_agents:
        if agent is None:
            continue

        for tool_id, tool_name in agent.tool_labels:
            tools.setdefault(
                int(tool_id),
                str(tool_name),
            )

        for tool_id, tool_name in agent.mcp_tool_labels:
            mcp_tools.setdefault(
                int(tool_id),
                str(tool_name),
            )

        for (
            knowledge_base_id,
            knowledge_base_name,
        ) in agent.knowledge_base_labels:
            knowledge_bases.setdefault(
                int(knowledge_base_id),
                str(knowledge_base_name),
            )

    return (
        dict(
            sorted(
                tools.items(),
                key=lambda item: item[1].casefold(),
            )
        ),
        dict(
            sorted(
                mcp_tools.items(),
                key=lambda item: item[1].casefold(),
            )
        ),
        dict(
            sorted(
                knowledge_bases.items(),
                key=lambda item: item[1].casefold(),
            )
        ),
    )

def _web_browsing_tool_ids(
    available_tools: dict[int, str],
    available_mcp_tools: dict[int, str],
) -> tuple[list[int], list[int]]:
    """
    Détecte les tools correspondant à la navigation ou recherche Web.

    Aucun ID n'est codé en dur : seuls les IDs réellement retournés
    par ALTO Studio sont utilisés.
    """
    markers = (
        "web browsing",
        "web browser",
        "web search",
        "internet search",
        "browse web",
        "browser",
        "browsing",
    )

    built_in_ids = [
        tool_id
        for tool_id, tool_name in available_tools.items()
        if any(
            marker in str(tool_name).casefold()
            for marker in markers
        )
    ]

    mcp_ids = [
        tool_id
        for tool_id, tool_name in available_mcp_tools.items()
        if any(
            marker in str(tool_name).casefold()
            for marker in markers
        )
    ]

    return built_in_ids, mcp_ids

def _synchronize_capability_state(
    *,
    selected_agent: AltoAgent | None,
    available_tools: dict[int, str],
    available_mcp_tools: dict[int, str],
    available_knowledge_bases: dict[int, str],
) -> None:
    capability_owner = (
        selected_agent.uid
        if selected_agent is not None
        else GENERAL_ASSISTANT_UID
    )

    owner_changed = (
        st.session_state.get(
            "_ai_capabilities_agent_uid"
        )
        != capability_owner
    )

    web_tool_ids, web_mcp_tool_ids = (
        _web_browsing_tool_ids(
            available_tools,
            available_mcp_tools,
        )
    )

    if owner_changed:
        st.session_state[
            "_ai_capabilities_agent_uid"
        ] = capability_owner

        if selected_agent is not None:
            selected_tool_ids = [
                tool_id
                for tool_id in selected_agent.tool_ids
                if tool_id in available_tools
            ]

            selected_mcp_tool_ids = [
                tool_id
                for tool_id in selected_agent.mcp_tool_ids
                if tool_id in available_mcp_tools
            ]

            selected_kb_ids = [
                knowledge_base_id
                for knowledge_base_id
                in selected_agent.knowledge_base_ids
                if knowledge_base_id
                in available_knowledge_bases
            ]

        else:
            selected_tool_ids = []
            selected_mcp_tool_ids = []
            selected_kb_ids = []

        # Web Browsing est activé automatiquement lorsqu'il est réellement
        # disponible pour l'agent ou le compte.
        st.session_state[
            "ai_selected_tool_ids"
        ] = list(
            dict.fromkeys(
                [
                    *selected_tool_ids,
                    *web_tool_ids,
                ]
            )
        )

        st.session_state[
            "ai_selected_mcp_tool_ids"
        ] = list(
            dict.fromkeys(
                [
                    *selected_mcp_tool_ids,
                    *web_mcp_tool_ids,
                ]
            )
        )

        st.session_state[
            "ai_selected_kb_ids"
        ] = selected_kb_ids

    # Supprime uniquement les IDs qui ne sont plus disponibles.
    st.session_state[
        "ai_selected_tool_ids"
    ] = [
        tool_id
        for tool_id in st.session_state.get(
            "ai_selected_tool_ids",
            [],
        )
        if tool_id in available_tools
    ]

    st.session_state[
        "ai_selected_mcp_tool_ids"
    ] = [
        tool_id
        for tool_id in st.session_state.get(
            "ai_selected_mcp_tool_ids",
            [],
        )
        if tool_id in available_mcp_tools
    ]

    st.session_state[
        "ai_selected_kb_ids"
    ] = [
        knowledge_base_id
        for knowledge_base_id in st.session_state.get(
            "ai_selected_kb_ids",
            [],
        )
        if knowledge_base_id
        in available_knowledge_bases
    ]

def _load_remote_conversation_callback() -> None:
    conversation_id = str(
        st.session_state.get(
            "ai_remote_history_selection",
            "",
        )
        or ""
    )

    if not conversation_id:
        return

    _save_current_chat_history()

    st.session_state[
        "ai_conversation_id"
    ] = conversation_id

    st.session_state[
        "ai_messages"
    ] = []

    st.session_state[
        "ai_local_chat_id"
    ] = None

    st.session_state[
        "ai_pending_request"
    ] = None

def _render_sidebar(
    *,
    agents: Sequence[AltoAgent],
    models: Sequence[AltoModel],
    token_source: str,
    remote_conversations: Sequence[
        dict[str, Any]
    ] = (),
) -> tuple[
    AltoAgent | None,
    AltoModel,
]:
    agents_by_uid = {
        agent.uid: agent
        for agent in agents
    }

    models_by_id = {
        model.id: model
        for model in models
    }

    if not models_by_id:
        raise AltoStudioError(
            "No accessible model is available."
        )

    agent_options = [
        GENERAL_ASSISTANT_UID,
        *agents_by_uid.keys(),
    ]

    current_agent_uid = st.session_state.get(
        "ai_selected_agent_uid",
        GENERAL_ASSISTANT_UID,
    )

    if current_agent_uid not in agent_options:
        st.session_state[
            "ai_selected_agent_uid"
        ] = GENERAL_ASSISTANT_UID

    current_model_id = st.session_state.get(
        "ai_selected_model_id"
    )

    if current_model_id not in models_by_id:
        st.session_state[
            "ai_selected_model_id"
        ] = next(
            iter(models_by_id)
        )

    def format_agent(
        agent_uid: str,
    ) -> str:
        if agent_uid == GENERAL_ASSISTANT_UID:
            return "ALTO General Assistant"

        return agents_by_uid[
            agent_uid
        ].name

    def format_model(
        model_id: int,
    ) -> str:
        return models_by_id[
            model_id
        ].name

    with st.sidebar:
        st.markdown(
            """
<div class="ai-sidebar-brand">
  <div class="ai-sidebar-brand-icon">✦</div>
  <div>
    <div class="ai-sidebar-brand-title">AI Assistant</div>
    <div class="ai-sidebar-brand-subtitle">
      ALTO Studio workspace
    </div>
  </div>
</div>
""",
            unsafe_allow_html=True,
        )

        # =====================================================================
        # NEW CONVERSATION
        # =====================================================================
        st.button(
            "＋ New conversation",
            key="ai_sidebar_new_conversation",
            type="primary",
            use_container_width=True,
            on_click=_start_new_ai_conversation,
        )

        # =====================================================================
        # HISTORY
        # =====================================================================
        with st.expander(
            "Conversation history",
            expanded=True,
        ):
            history_search = st.text_input(
                "Search",
                key="ai_history_search",
                placeholder="Search previous chats…",
                label_visibility="collapsed",
            )

            local_history = (
                _read_local_chat_history()
            )

            normalized_search = str(
                history_search or ""
            ).strip().casefold()

            if normalized_search:
                local_history = [
                    item
                    for item in local_history
                    if normalized_search
                    in (
                        str(
                            item.get("title")
                            or ""
                        ).casefold()
                        + " "
                        + " ".join(
                            str(
                                message.get("content")
                                or ""
                            ).casefold()
                            for message in item.get(
                                "messages",
                                [],
                            )
                            if isinstance(
                                message,
                                dict,
                            )
                        )
                    )
                ]

            history_by_id = {
                str(item["local_id"]): item
                for item in local_history
                if item.get("local_id")
            }

            history_options = [
                "",
                *history_by_id.keys(),
            ]

            if (
                st.session_state.get(
                    "ai_history_selection",
                    "",
                )
                not in history_options
            ):
                st.session_state[
                    "ai_history_selection"
                ] = ""

            def format_history(
                local_id: str,
            ) -> str:
                if not local_id:
                    return "Select a previous chat"

                record = history_by_id.get(
                    local_id,
                    {},
                )

                title = str(
                    record.get("title")
                    or "Conversation"
                )

                updated_at = str(
                    record.get(
                        "updated_at_utc"
                    )
                    or ""
                )

                try:
                    date_label = pd.Timestamp(
                        updated_at
                    ).strftime(
                        "%d/%m/%Y %H:%M"
                    )
                except Exception:
                    date_label = ""

                return (
                    f"{title} · {date_label}"
                    if date_label
                    else title
                )

            st.selectbox(
                "Local conversations",
                options=history_options,
                format_func=format_history,
                key="ai_history_selection",
                on_change=(
                    _load_selected_chat_callback
                ),
            )

            delete_column, all_column, count_column = (
                st.columns([1, 1, 1])
            )

            with delete_column:
                st.button(
                    "Delete selected",
                    key="ai_history_delete_chat",
                    use_container_width=True,
                    disabled=not bool(
                        st.session_state.get(
                            "ai_history_selection"
                        )
                    ),
                    on_click=(
                        _delete_selected_chat_callback
                    ),
                )

            with all_column:
                st.button(
                    "Delete all",
                    key="ai_history_delete_all_chats",
                    use_container_width=True,
                    disabled=not bool(local_history),
                    on_click=_delete_all_chats_callback,
                )

            with count_column:
                st.markdown(
                    (
                        '<div class="ai-history-count">'
                        f"{len(local_history)} chat(s)"
                        "</div>"
                    ),
                    unsafe_allow_html=True,
                )

            # Historique distant ALTO : seulement si disponible.
            remote_by_id = {
                str(conversation["id"]): conversation
                for conversation
                in remote_conversations
                if conversation.get("id")
            }

            if remote_by_id:
                remote_options = [
                    "",
                    *remote_by_id.keys(),
                ]

                if (
                    st.session_state.get(
                        "ai_remote_history_selection",
                        "",
                    )
                    not in remote_options
                ):
                    st.session_state[
                        "ai_remote_history_selection"
                    ] = ""

                def format_remote(
                    conversation_id: str,
                ) -> str:
                    if not conversation_id:
                        return "Select an ALTO Studio chat"

                    conversation = remote_by_id.get(
                        conversation_id,
                        {},
                    )

                    return str(
                        conversation.get("name")
                        or conversation.get("title")
                        or conversation_id
                    )

                st.selectbox(
                    "ALTO Studio conversations",
                    options=remote_options,
                    format_func=format_remote,
                    key=(
                        "ai_remote_history_selection"
                    ),
                    on_change=(
                        _load_remote_conversation_callback
                    ),
                    help=(
                        "Continue an existing ALTO Studio thread."
                    ),
                )

        # =====================================================================
        # ASSISTANT
        # =====================================================================
        with st.expander(
            "Assistant and model",
            expanded=True,
        ):
            pending_agent_uid = (
                st.session_state.pop(
                    "_ai_history_agent_uid_pending",
                    None,
                )
            )

            if (
                pending_agent_uid
                and pending_agent_uid
                in agent_options
            ):
                st.session_state[
                    "ai_selected_agent_uid"
                ] = pending_agent_uid

            selected_agent_uid = st.selectbox(
                "Assistant",
                options=agent_options,
                format_func=format_agent,
                key="ai_selected_agent_uid",
                on_change=_reset_ai_conversation,
            )

            selected_agent = (
                agents_by_uid.get(
                    selected_agent_uid
                )
            )

            if (
                selected_agent is not None
                and selected_agent.description
            ):
                st.caption(
                    selected_agent.description[:300]
                )

            pending_model_id = (
                st.session_state.pop(
                    "_ai_history_model_id_pending",
                    None,
                )
            )

            if (
                pending_model_id is not None
                and pending_model_id
                in models_by_id
            ):
                st.session_state[
                    "ai_selected_model_id"
                ] = pending_model_id

            selected_model_id = st.selectbox(
                "Model",
                options=list(
                    models_by_id
                ),
                format_func=format_model,
                key="ai_selected_model_id",
                on_change=(
                    _reset_ai_conversation_after_settings_change
                ),
            )

            selected_model = models_by_id[
                selected_model_id
            ]

            st.selectbox(
                "Reasoning effort",
                options=[
                    "low",
                    "medium",
                    "high",
                ],
                key="ai_reasoning_effort",
                disabled=(
                    not selected_model.supports_reasoning
                ),
                on_change=(
                    _reset_ai_conversation_after_settings_change
                ),
            )

            st.toggle(
                "Show thinking process",
                key="ai_show_thinking_process",
                help=(
                    "Show a short animated status while the assistant "
                    "is processing tools and its response."
                ),
            )

            st.toggle(
                "Use personal memory",
                key="ai_use_memory",
                on_change=(
                    _reset_ai_conversation_after_settings_change
                ),
            )

            st.text_area(
                "Auto-Prompt",
                key="ai_auto_prompt",
                placeholder=(
                    "Enter rules or instructions that should always "
                    "be applied before your messages."
                ),
                height=120,
                help=(
                    "This pre-prompt is saved locally and sent before "
                    "each message in the conversation."
                ),
                on_change=_save_auto_prompt_callback,
            )

        # =====================================================================
        # WEB BROWSING
        # =====================================================================
        with st.expander(
            "Web and knowledge",
            expanded=False,
        ):
            st.toggle(
                "Web browsing",
                key="ai_web_browsing_enabled",
                help=(
                    "Uses Tavily through the internal Studio "
                    "LLM Gateway. Enabled by default."
                ),
                on_change=(
                    _reset_ai_conversation_after_settings_change
                ),
            )

            if st.session_state.get(
                "ai_web_browsing_enabled",
                False,
            ):
                st.markdown(
                    """
<div class="ai-capability-ready">
  <span class="ai-capability-dot"></span>
  Web search enabled
</div>
""",
                    unsafe_allow_html=True,
                )

                last_search_error = str(
                    st.session_state.get(
                        "ai_last_web_search_error",
                        "",
                    )
                    or ""
                )

                if last_search_error:
                    st.warning(
                        (
                            "The latest Web search failed. "
                            f"{last_search_error}"
                        )
                    )

            (
                available_tools,
                available_mcp_tools,
                available_knowledge_bases,
            ) = _available_capabilities(
                agents,
                selected_agent,
            )

            _synchronize_capability_state(
                selected_agent=selected_agent,
                available_tools=available_tools,
                available_mcp_tools=(
                    available_mcp_tools
                ),
                available_knowledge_bases=(
                    available_knowledge_bases
                ),
            )

            # N'affiche les sélecteurs natifs ALTO que lorsqu'ils existent.
            if available_tools:
                tool_labels_by_id = {
                    str(tool_id): tool_name
                    for tool_id, tool_name in available_tools.items()
                }
                st.session_state["ai_selected_tool_labels"] = [
                    tool_labels_by_id[str(tool_id)]
                    for tool_id in st.session_state.get(
                        "ai_selected_tool_ids",
                        [],
                    )
                    if str(tool_id) in tool_labels_by_id
                ]
                selected_tool_labels = st.multiselect(
                    "ALTO built-in tools",
                    options=list(tool_labels_by_id.values()),
                    key="ai_selected_tool_labels",
                    on_change=(
                        _reset_ai_conversation_after_settings_change
                    ),
                )
                label_to_id = {
                    label: int(tool_id)
                    for tool_id, label in tool_labels_by_id.items()
                }
                st.session_state["ai_selected_tool_ids"] = [
                    label_to_id[label]
                    for label in selected_tool_labels
                    if label in label_to_id
                ]

            if available_mcp_tools:
                mcp_tool_labels_by_id = {
                    str(tool_id): tool_name
                    for tool_id, tool_name in available_mcp_tools.items()
                }
                st.session_state["ai_selected_mcp_tool_labels"] = [
                    mcp_tool_labels_by_id[str(tool_id)]
                    for tool_id in st.session_state.get(
                        "ai_selected_mcp_tool_ids",
                        [],
                    )
                    if str(tool_id) in mcp_tool_labels_by_id
                ]
                selected_mcp_tool_labels = st.multiselect(
                    "MCP tools",
                    options=list(mcp_tool_labels_by_id.values()),
                    key="ai_selected_mcp_tool_labels",
                    on_change=(
                        _reset_ai_conversation_after_settings_change
                    ),
                )
                label_to_id = {
                    label: int(tool_id)
                    for tool_id, label in mcp_tool_labels_by_id.items()
                }
                st.session_state["ai_selected_mcp_tool_ids"] = [
                    label_to_id[label]
                    for label in selected_mcp_tool_labels
                    if label in label_to_id
                ]

            if available_knowledge_bases:
                knowledge_base_labels_by_id = {
                    str(kb_id): knowledge_base_name
                    for kb_id, knowledge_base_name in available_knowledge_bases.items()
                }
                st.session_state["ai_selected_kb_labels"] = [
                    knowledge_base_labels_by_id[str(kb_id)]
                    for kb_id in st.session_state.get(
                        "ai_selected_kb_ids",
                        [],
                    )
                    if str(kb_id) in knowledge_base_labels_by_id
                ]
                selected_kb_labels = st.multiselect(
                    "Knowledge bases",
                    options=list(knowledge_base_labels_by_id.values()),
                    key="ai_selected_kb_labels",
                    on_change=(
                        _reset_ai_conversation_after_settings_change
                    ),
                )
                label_to_id = {
                    label: int(kb_id)
                    for kb_id, label in knowledge_base_labels_by_id.items()
                }
                st.session_state["ai_selected_kb_ids"] = [
                    label_to_id[label]
                    for label in selected_kb_labels
                    if label in label_to_id
                ]

        # =====================================================================
        # LOCAL FILES
        # =====================================================================
        with st.expander(
            "Local files",
            expanded=True,
        ):
            st.text_input(
                "Input folder",
                key="ai_input_folder",
                placeholder=(
                    r"C:\Users\YourName\Documents\AI Input"
                ),
                help=(
                    "Read-only folder available to the assistant."
                ),
                on_change=_save_input_folder_callback,
            )

            input_folder_text = str(
                st.session_state.get(
                    "ai_input_folder",
                    "",
                )
                or ""
            ).strip()

            if input_folder_text:
                try:
                    _input_folder()
                except Exception as exc:
                    st.error(str(exc))

            st.text_input(
                "Output folder",
                key="ai_output_folder",
                placeholder=(
                    r"C:\Users\YourName\Documents\AI Output"
                ),
                help=(
                    "Folder used for generated documents."
                ),
                on_change=_save_output_folder_callback,
            )

            output_folder_text = str(
                st.session_state.get(
                    "ai_output_folder",
                    "",
                )
                or ""
            ).strip()

            if output_folder_text:
                try:
                    _output_folder()
                except Exception as exc:
                    st.error(str(exc))

        # =====================================================================
        # CONNECTION
        # =====================================================================
        with st.expander(
            "Connection",
            expanded=False,
        ):
            source_label = (
                "Windows Credential Manager"
                if token_source
                == "windows_credential_manager"
                else "Environment variable"
            )

            st.caption(
                f"Token source: {source_label}"
            )

            if (
                token_source
                == "windows_credential_manager"
            ):
                if st.button(
                    "Remove local token",
                    key="ai_remove_local_token",
                    use_container_width=True,
                ):
                    try:
                        delete_token_from_windows_credential_manager()
                        st.session_state.pop(
                            "_ai_token_override",
                            None,
                        )

                    except Exception as exc:
                        st.error(
                            (
                                "Unable to remove token: "
                                f"{exc}"
                            )
                        )

                    else:
                        _start_new_ai_conversation()

                        for cache_key in (
                            "_ai_token_fingerprint",
                            "_ai_agents",
                            "_ai_models",
                            "_ai_default_model",
                            "_ai_remote_conversations",
                        ):
                            st.session_state.pop(
                                cache_key,
                                None,
                            )

                        st.rerun()

    return (
        selected_agent,
        selected_model,
    )


def _render_artifacts(
    artifacts: Sequence[
        AgentArtifact
        | dict[str, Any]
    ],
    *,
    key_prefix: str,
) -> None:
    normalized: list[
        AgentArtifact
    ] = []

    for artifact in artifacts:
        if isinstance(
            artifact,
            AgentArtifact,
        ):
            normalized.append(
                artifact
            )

        elif isinstance(
            artifact,
            dict,
        ):
            normalized.append(
                AgentArtifact(
                    name=str(
                        artifact.get(
                            "name"
                        )
                        or "file"
                    ),
                    mime_type=str(
                        artifact.get(
                            "mime_type"
                        )
                        or (
                            "application/"
                            "octet-stream"
                        )
                    ),
                    data=artifact.get(
                        "data"
                    ),
                    source=str(
                        artifact.get(
                            "source"
                        )
                        or ""
                    ),
                    error=str(
                        artifact.get(
                            "error"
                        )
                        or ""
                    ),
                    saved_path=str(
                        artifact.get(
                            "saved_path"
                        )
                        or ""
                    ),
                )
            )

    normalized = _deduplicate_artifacts(
        normalized
    )

    for index, artifact in enumerate(
        normalized
    ):
        if artifact.saved_path:
            st.markdown(
                (
                    '<div class="ai-generation-success">'
                    "Saved locally: "
                    f"<strong>{html.escape(artifact.saved_path)}</strong>"
                    "</div>"
                ),
                unsafe_allow_html=True,
            )

        if artifact.downloadable:
            st.download_button(
                (
                    "Download "
                    f"{artifact.name}"
                ),
                data=(
                    artifact.data
                    or b""
                ),
                file_name=artifact.name,
                mime=artifact.mime_type,
                key=(
                    f"{key_prefix}_artifact_"
                    f"{index}_"
                    f"{artifact.name}"
                ),
                use_container_width=False,
            )

        elif artifact.error:
            st.warning(
                (
                    f"{artifact.name}: "
                    f"{artifact.error}"
                ),
                icon="📎",
            )


def _render_pending_document_approval() -> bool:
    pending = st.session_state.get(
        "ai_pending_document_candidates",
        [],
    )

    if not isinstance(pending, list) or not pending:
        return False

    st.warning(
        "The agent generated document code. Review the request and "
        "approve execution before the temporary script is run."
    )

    if not st.button(
        "Approve and run document code",
        type="primary",
        key="ai_approve_document_code",
    ):
        return False

    try:
        candidates = [
            GeneratedCodeCandidate(
                code=str(item.get("code") or ""),
                source=str(item.get("source") or ""),
                tool_name=str(item.get("tool_name") or ""),
            )
            for item in pending
            if isinstance(item, dict)
        ]

        local_artifacts: list[AgentArtifact] = []
        execution_messages: list[str] = []

        for candidate in candidates:
            artifacts, execution_output = (
                _execute_document_code_candidate(candidate)
            )
            local_artifacts.extend(artifacts)
            if execution_output:
                execution_messages.append(execution_output)

        messages = st.session_state.get("ai_messages", [])
        if messages and local_artifacts:
            last_message = messages[-1]
            existing_artifacts = list(
                last_message.get("artifacts") or []
            )
            existing_artifacts.extend(
                {
                    "name": artifact.name,
                    "mime_type": artifact.mime_type,
                    "data": artifact.data,
                    "source": artifact.source,
                    "error": artifact.error,
                    "saved_path": artifact.saved_path,
                }
                for artifact in local_artifacts
            )
            last_message["artifacts"] = [
                {
                    "name": artifact.name,
                    "mime_type": artifact.mime_type,
                    "data": artifact.data,
                    "source": artifact.source,
                    "error": artifact.error,
                    "saved_path": artifact.saved_path,
                }
                for artifact in _deduplicate_artifacts(
                    [
                        AgentArtifact(
                            name=str(item.get("name") or "file"),
                            mime_type=str(item.get("mime_type") or "application/octet-stream"),
                            data=item.get("data"),
                            source=str(item.get("source") or ""),
                            error=str(item.get("error") or ""),
                            saved_path=str(item.get("saved_path") or ""),
                        )
                        for item in existing_artifacts
                        if isinstance(item, dict)
                    ]
                )
            ]

            if execution_messages:
                last_message["content"] = (
                    str(last_message.get("content") or "").rstrip()
                    + "\n\n"
                    + "\n\n".join(
                        f"> {message}"
                        for message in execution_messages
                    )
                ).strip()

        st.session_state[
            "ai_pending_document_candidates"
        ] = []
        _save_current_chat_history()
        return True

    except UnsafeGeneratedCodeError as exc:
        st.error(
            f"Document code validation failed: {exc}"
        )
        return False
    except Exception as exc:
        st.error(
            f"Local document generation failed: {type(exc).__name__}: {exc}"
        )
        return False


def _render_message_history() -> None:
    messages = st.session_state.get(
        "ai_messages",
        [],
    )

    if not messages:
        st.markdown(
            """
<div class="ai-welcome-card">
  <div class="ai-welcome-title">
    How can I help you?
  </div>
  <div class="ai-welcome-text">
    Ask a question, attach an image or request a document.
    Validated document-generation code can save the result directly
    into your configured output folder.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )

        return

    for message_index, message in enumerate(messages):
        role = str(
            message.get("role") or "assistant"
        )

        avatar = (
            USER_CHAT_AVATAR
            if role == "user"
            else ASSISTANT_CHAT_AVATAR
        )

        display_name = (
            getpass.getuser()
            if role == "user"
            else "AI Bot"
        )

        with st.chat_message(
            role,
            avatar=avatar,
        ):
            author_class = (
                "ai-chat-author-assistant"
                if role == "assistant"
                else "ai-chat-author-user"
            )

            st.markdown(
                (
                    '<div class="ai-chat-author '
                    f'{author_class}">'
                    f"{html.escape(display_name)}"
                    "</div>"
                ),
                unsafe_allow_html=True,
            )

            content = str(
                message.get("content") or ""
            )

            if content:
                st.markdown(content)

            for attachment in message.get(
                "attachments",
                [],
            ):
                data = attachment.get("data")

                if isinstance(data, bytes):
                    st.image(
                        data,
                        caption=str(
                            attachment.get("name")
                            or "image"
                        ),
                        width=220,
                    )

            _render_artifacts(
                message.get(
                    "artifacts",
                    [],
                ),
                key_prefix=f"history_{message_index}",
            )


# =============================================================================
# REQUEST PROCESSING
# =============================================================================

def _ensure_conversation(
    *,
    client: AltoStudioClient,
    selected_agent: AltoAgent | None,
    selected_model: AltoModel,
) -> str:
    conversation_id = (
        st.session_state.get(
            "ai_conversation_id"
        )
    )

    if conversation_id:
        return str(
            conversation_id
        )

    conversation = (
        client.create_conversation(
            name=(
                "Alpha Fixed Income Dashboard "
                "— AI Assistant"
            ),
            agent_uid=(
                selected_agent.uid
                if selected_agent
                is not None
                else None
            ),
            selected_model_id=(
                selected_model.id
            ),
            temperature=0.0,

            reasoning_effort=str(
                st.session_state[
                    "ai_reasoning_effort"
                ]
            ),
            use_memory=bool(
                st.session_state[
                    "ai_use_memory"
                ]
            ),
            system_prompt=(
                AI_DEFAULT_SYSTEM_PROMPT
                if selected_agent
                is None
                else ""
            ),
        )
    )

    conversation_id = str(
        conversation["id"]
    )

    st.session_state[
        "ai_conversation_id"
    ] = conversation_id

    return conversation_id

def _build_local_file_follow_up_prompt(
    *,
    original_user_prompt: str,
    input_path: Path,
    input_relative_path: str,
    input_content: str,
    chunk_offset: int,
    next_offset: int | None,
    total_characters: int,
    source_sha256: str = "",
) -> str:
    chunk_end = (
        next_offset
        if next_offset is not None
        else total_characters
    )

    final_chunk = next_offset is None
    safe_relative_path = (
        str(input_relative_path)
        .replace("\\", "/")
        .strip()
    )

    if final_chunk:
        continuation_instruction = (
            "This is the final chunk. The complete source has now been "
            "provided across the previous messages. Do not request this "
            "file again."
        )
    else:
        continuation_instruction = (
            "More content remains. Return exactly this JSON action and "
            "no other text:\n"
            "{\n"
            '  "action": "read_input_file",\n'
            f'  "path": {json.dumps(safe_relative_path)},\n'
            f'  "offset": {next_offset}\n'
            "}"
        )

    if input_path.suffix.casefold() in SUPPORTED_LOCAL_CODE_EXTENSIONS:
        if final_chunk:
            final_instruction = (
                "IMPORTANT WORKFLOW RULE:\n"
                "You must not regenerate or transmit the complete source file. "
                "The dashboard already owns the complete source locally.\n\n"
                "Your responsibility is only to return the smallest exact set of "
                "source replacements required by the original request. The dashboard "
                "will copy the entire original source, apply your replacements locally, "
                "validate the complete resulting Python source and save the complete "
                "modified file in the Output folder.\n\n"
                "Therefore apply_python_replacements DOES produce the complete modified "
                "output file for the user. It is not a partial-file result.\n\n"
                "Return exactly one JSON object and no Markdown:\n"
                "{\n"
                '  "action": "apply_python_replacements",\n'
                f'  "input_path": {json.dumps(safe_relative_path)},\n'
                f'  "output_path": {json.dumps(safe_relative_path)},\n'
                f'  "source_sha256": {json.dumps(source_sha256)},\n'
                '  "replacements": [\n'
                "    {\n"
                '      "old": "EXACT UNIQUE OLD SOURCE BLOCK",\n'
                '      "new": "COMPLETE CORRECTED SOURCE BLOCK",\n'
                '      "expected_count": 1\n'
                "    }\n"
                "  ]\n"
                "}\n\n"
                "Rules:\n"
                "- Modify only what is necessary for the original request.\n"
                "- Preserve every unmodified part of the source.\n"
                "- Copy each old block exactly from the supplied source.\n"
                "- Include enough surrounding source to make each old block unique.\n"
                "- Use multiple replacement objects when several sections must change.\n"
                "- Do not return write_output_file for this source.\n"
                "- Do not return the complete source.\n"
                "- Do not return an error because of source or output size.\n"
                "- Do not return a diff, Markdown, ellipses, placeholders or "
                "'rest unchanged'."
            )

        else:
            final_instruction = (
                "Do not produce the corrected file yet. Read all remaining "
                "chunks first. Keep track of the exact source blocks that "
                "must be modified."
            )
    else:
        final_instruction = (
            "After the final chunk, answer the original user request "
            "directly. Do not request the same completed file again."
        )

    return (
        "The dashboard completed the requested local file read.\n\n"
        f"ORIGINAL USER REQUEST:\n{original_user_prompt}\n\n"
        f"INPUT FILE:\n{safe_relative_path}\n\n"
        "CHUNK INFORMATION:\n"
        f"- Start offset: {chunk_offset:,}\n"
        f"- End offset: {chunk_end:,}\n"
        f"- Total characters: {total_characters:,}\n"
        f"- Final chunk: {'yes' if final_chunk else 'no'}\n\n"
        "FILE CONTENT CHUNK:\n"
        "----- BEGIN FILE CHUNK -----\n"
        f"{input_content}\n"
        "----- END FILE CHUNK -----\n\n"
        f"{continuation_instruction}\n\n"
        f"{final_instruction}"
    )

def _build_output_written_follow_up_prompt(
    artifact: AgentArtifact,
) -> str:
    return (
        "The dashboard completed the local file operation successfully.\n\n"
        f"Saved file: {artifact.name}\n"
        f"Saved path: {artifact.saved_path}\n\n"
        "Reply briefly with only:\n"
        "- confirmation and filename;\n"
        "- 2 to 4 useful key points about the changes or generated document;\n"
        "- one short validation or testing note if relevant.\n\n"
        "Do not include a session intent summary, workflow summary, planning "
        "labels, repeated source content, or another local action."
    )

def _run_follow_up_turn(
    *,
    client: AltoStudioClient,
    conversation_id: str,
    selected_agent: AltoAgent | None,
    selected_model: AltoModel,
    prompt: str,
) -> tuple[
    str,
    list[dict[str, Any]],
    list[AgentArtifact],
    list[GeneratedCodeCandidate],
]:
    payload = _build_run_payload(
        conversation_id=conversation_id,
        model_id=selected_model.id,
        user_text=prompt,
        attachments=[],
        agent_uid=(
            selected_agent.uid
            if selected_agent is not None
            else None
        ),
        temperature=0.0,
        reasoning_effort=str(
            st.session_state[
                "ai_reasoning_effort"
            ]
        ),
        use_memory=bool(
            st.session_state[
                "ai_use_memory"
            ]
        ),
        system_prompt=(
            AI_DEFAULT_SYSTEM_PROMPT
            if selected_agent is None
            else ""
        ),
    )

    last_error: Exception | None = None

    for attempt in range(AI_FOLLOW_UP_RETRIES + 1):
        try:
            return _stream_assistant_response(
                client=client,
                conversation_id=conversation_id,
                payload=payload,
            )
        except AltoStudioError as exc:
            last_error = exc
            if attempt >= AI_FOLLOW_UP_RETRIES:
                break
            time.sleep(0.8 * (attempt + 1))

    raise AltoStudioError(
        "ALTO Studio follow-up failed after retries. "
        "The local file was not modified. "
        f"Last error: {last_error}"
    ) from last_error

def _clean_assistant_final_text(text: str) -> str:
    """Keep final responses short and remove internal planning sections."""
    cleaned = str(text or "").strip()

    cleaned = re.sub(
        r"(?is)\n?\s*(?:session intent summary|intent summary|workflow summary)\s*:?\s*.*?(?=\n\s*(?:key points|changes|validation|testing|saved|output file)\b|\Z)",
        "",
        cleaned,
    ).strip()

    return cleaned


def _process_pending_request(
    *,
    client: AltoStudioClient,
    selected_agent: AltoAgent | None,
    selected_model: AltoModel,
) -> bool:
    pending_request = (
        st.session_state.get(
            "ai_pending_request"
        )
    )

    if not isinstance(
        pending_request,
        dict,
    ):
        return False

    clean_prompt = str(
        pending_request.get(
            "text"
        )
        or ""
    ).strip()

    original_user_prompt = clean_prompt

    local_code_markers = (
        ".py",
        ".bas",
        ".js",
        ".jsx",
        ".ts",
        ".tsx",
        ".css",
        ".json",
        ".html",
        "vba",
        "visual basic",
        "python",
        "input folder",
        "output folder",
        "modify the code",
        "correct the code",
        "refactor",
    )

    is_local_code_request = any(
        marker in clean_prompt.casefold()
        for marker in local_code_markers
    )

    if is_local_code_request:
        web_search_used = False
        web_search_error = ""
    else:
        (
            clean_prompt,
            web_search_used,
            web_search_error,
        ) = _augment_prompt_with_web_search(
            client=client,
            user_prompt=clean_prompt,
        )

    st.session_state[
        "ai_last_web_search_used"
    ] = web_search_used

    st.session_state[
        "ai_last_web_search_error"
    ] = web_search_error

    attachments = (
        _deserialize_attachments(
            pending_request.get(
                "attachments",
                [],
            )
        )
    )

    st.session_state[
        "ai_pending_request"
    ] = None

    conversation_id = (
        _ensure_conversation(
            client=client,
            selected_agent=(
                selected_agent
            ),
            selected_model=(
                selected_model
            ),
        )
    )

    output_folder_configured = bool(
        str(
            st.session_state.get(
                "ai_output_folder",
                "",
            )
            or ""
        ).strip()
    )

    if output_folder_configured:
        try:
            local_output_folder = (
                _output_folder()
            )

            clean_prompt = (
                f"{clean_prompt}\n\n"
                "LOCAL DOCUMENT EXPORT MODE:\n"
                "The dashboard has a local Python interpreter and will "
                "execute validated document-generation code automatically. "
                "Never claim that you cannot execute Python or access "
                "/workspace/outputs. Never merely provide instructions. "
                "If this request creates a PPTX, XLSX, DOCX, PDF, "
                "CSV, JSON, HTML, TXT or PNG file, return complete "
                "executable Python code in a fenced python block or in "
                "a tool result, and save the completed document under "
                "/workspace/outputs/<filename>. The dashboard will "
                "validate and execute it locally, then report the real "
                "saved path.\n"
                f"Local output folder: {local_output_folder}"
            )

        except Exception as exc:
            st.error(
                str(exc)
            )
            return True
    # -------------------------------------------------------------------------
    # Read-only input folder manifest
    # -------------------------------------------------------------------------
    input_folder_configured = bool(
        str(
            st.session_state.get(
                "ai_input_folder",
                "",
            )
            or ""
        ).strip()
    )

    if input_folder_configured:
        try:
            input_root = _input_folder()
            input_manifest = _input_folder_manifest()

            manifest_text = (
                "\n".join(
                    f"- {file_path}"
                    for file_path in input_manifest
                )
                if input_manifest
                else "- No supported file found"
            )

            clean_prompt = (
                f"{clean_prompt}\n\n"
                "LOCAL FILE WORKFLOW:\n"
                f"Read-only input root: {input_root}\n"
                "Available input files:\n"
                f"{manifest_text}\n\n"
                "You cannot access local files directly. "
                "The input folder is strictly read-only and must never "
                "be modified. The dashboard is the only component that reads "
                "the local folder. Do not call connector_file_ask, do not use "
                "any knowledge-base connector for these files, and never put "
                "the local folder path in connector_id.\n\n"
                "When you need the content of one file, return exactly "
                "this JSON action and no other text:\n"
                '{"action":"read_input_file",'
                '"path":"relative/path.ext"}\n\n' 
                "Supported files include text/source files, DOCX, PPTX, "
                "Excel XLS/XLSX/XLSM/XLSB and other listed formats.\n\n"
                "For source improvement requests involving Python, VBA, JavaScript, "
                "JSX, TypeScript, TSX, CSS, JSON, Markdown or text files, do not "
                "return the complete file when it is large. After reading the required "
                "source chunks, "
                "prefer exact targeted replacements using:\n"
                "{\n"
                '  "action": "apply_python_replacements",\n'
                '  "input_path": "relative/source.py or source.bas",\n'
                '  "output_path": "relative/output.py or output.bas",\n'
                '  "source_sha256": "SOURCE HASH PROVIDED AFTER READING",\n'
                '  "replacements": [\n'
                "    {\n"
                '      "old": "EXACT UNIQUE OLD SOURCE BLOCK",\n'
                '      "new": "COMPLETE CORRECTED SOURCE BLOCK",\n'
                '      "expected_count": 1\n'
                "    }\n"
                "  ]\n"
                "}\n\n"
                "Each old block must be copied exactly from the source and must "
                "identify one unique location. Never use ellipses, placeholders, "
                "diff syntax or 'rest unchanged'. Do not return an error only because "
                "the complete file is too large to regenerate.\n\n"
                "Never overwrite the Input folder. The dashboard copies the complete "
                "source locally, applies the replacements and saves the result only "
                "inside the configured Output folder. For .bas files, use the same "
                "apply_python_replacements action with exact VBA source blocks; the "
                "result is validated as non-empty text and saved with the .bas extension."
            )

        except Exception as exc:
            st.error(
                f"Unable to access the input folder: {exc}"
            )
            return True

    run_payload = (
        _build_run_payload(
            conversation_id=(
                conversation_id
            ),
            model_id=(
                selected_model.id
            ),
            user_text=clean_prompt,
            attachments=attachments,
            agent_uid=(
                selected_agent.uid
                if selected_agent
                is not None
                else None
            ),
            temperature=0.0,
            reasoning_effort=str(
                st.session_state[
                    "ai_reasoning_effort"
                ]
            ),
            use_memory=bool(
                st.session_state[
                    "ai_use_memory"
                ]
            ),
            system_prompt=(
                AI_DEFAULT_SYSTEM_PROMPT
                if selected_agent
                is None
                else ""
            ),
        )
    )

    (
        assistant_text,
        tool_events,
        remote_artifacts,
        code_candidates,
    ) = _stream_assistant_response(
        client=client,
        conversation_id=(
            conversation_id
        ),
        payload=run_payload,
    )
    local_artifacts: list[
        AgentArtifact
    ] = []

    local_action_count = 0

    read_offsets: dict[str, int] = {}
    completed_read_paths: set[str] = set()

    python_source_hashes: dict[str, str] = {}
    last_python_input_path = ""

    size_refusal_retry_count = 0
    maximum_size_refusal_retries = 2



    while (
        local_action_count
        < AI_MAX_LOCAL_ACTIONS
    ):
        local_action = _extract_local_action(
            assistant_text
        )

        if local_action is None:
            is_size_refusal = (
                bool(last_python_input_path)
                and _is_large_python_output_refusal(
                    assistant_text
                )
            )

            if (
                is_size_refusal
                and size_refusal_retry_count
                < maximum_size_refusal_retries
            ):
                size_refusal_retry_count += 1
                local_action_count += 1

                normalized_python_path = (
                    last_python_input_path
                    .replace("\\", "/")
                    .casefold()
                )

                source_sha256 = (
                    python_source_hashes.get(
                        normalized_python_path,
                        "",
                    )
                )

                retry_prompt = (
                    "Your previous response was not a valid local action. "
                    "You incorrectly assumed that the complete modified "
                    "Python source must be generated in the model response.\n\n"
                    "DO NOT generate or transmit the complete source file.\n\n"
                    "The dashboard already has the complete source locally. "
                    "It will copy that complete source, apply your targeted "
                    "replacements, validate the complete resulting file and "
                    "save the complete modified Python file in the Output "
                    "folder.\n\n"
                    "You only need to return the smallest exact set of "
                    "required source replacements.\n\n"
                    "Return exactly one JSON object and no Markdown, heading, "
                    "code fence, explanation or error:\n"
                    "{\n"
                    '  "action": "apply_python_replacements",\n'
                    f'  "input_path": '
                    f'{json.dumps(last_python_input_path)},\n'
                    f'  "output_path": '
                    f'{json.dumps(last_python_input_path)},\n'
                    f'  "source_sha256": '
                    f'{json.dumps(source_sha256)},\n'
                    '  "replacements": [\n'
                    "    {\n"
                    '      "old": "EXACT UNIQUE EXISTING SOURCE BLOCK",\n'
                    '      "new": "COMPLETE CORRECTED SOURCE BLOCK",\n'
                    '      "expected_count": 1\n'
                    "    }\n"
                    "  ]\n"
                    "}\n\n"
                    "The saved Output file will be complete even though your "
                    "response contains only replacements.\n\n"
                    "Rules:\n"
                    "- Modify only what the original request requires.\n"
                    "- Preserve every other part of the source unchanged.\n"
                    "- Copy every old block exactly from the source chunks.\n"
                    "- Include enough surrounding code to make old unique.\n"
                    "- Use multiple replacement objects if necessary.\n"
                    "- Do not use write_output_file for this large source.\n"
                    "- Do not return the complete source.\n"
                    "- Do not return a diff or unified patch.\n"
                    "- Do not return placeholders or ellipses.\n"
                    "- Do not return another size or context error."
                )

                (
                    assistant_text,
                    follow_up_tool_events,
                    follow_up_artifacts,
                    follow_up_code_candidates,
                ) = _run_follow_up_turn(
                    client=client,
                    conversation_id=conversation_id,
                    selected_agent=selected_agent,
                    selected_model=selected_model,
                    prompt=retry_prompt,
                )

                tool_events.extend(
                    follow_up_tool_events
                )

                remote_artifacts.extend(
                    follow_up_artifacts
                )

                code_candidates.extend(
                    follow_up_code_candidates
                )

                continue

            if is_size_refusal:
                assistant_text = (
                    "The assistant repeatedly refused to return targeted "
                    "replacements for the large Python source. No file was "
                    "written. Retry in a new conversation with a more "
                    "specific modification request."
                )

            break

        local_action_count += 1

        action_name = str(
            local_action.get("action")
            or ""
        ).strip()
        if action_name == "error":
            error_message = str(
                local_action.get(
                    "message"
                )
                or (
                    "The assistant could not complete "
                    "the local file operation."
                )
            ).strip()

            normalized_error = (
                error_message.casefold()
            )

            size_related_error = any(
                marker in normalized_error
                for marker in (
                    "capacity",
                    "capacité",
                    "too large",
                    "trop volumineux",
                    "taille",
                    "complete file",
                    "fichier complet",
                    "single action",
                    "une seule action",
                    "write_output_file",
                )
            )

            if (
                size_related_error
                and last_python_input_path
            ):
                normalized_python_path = (
                    last_python_input_path
                    .replace("\\", "/")
                    .casefold()
                )

                source_sha256 = (
                    python_source_hashes.get(
                        normalized_python_path,
                        "",
                    )
                )

                retry_prompt = (
                    "Your previous response incorrectly assumed that you must transmit "
                    "the complete modified Python file.\n\n"
                    "You do not need to transmit it. The dashboard will reconstruct the "
                    "complete output locally by copying the original source and applying "
                    "your exact replacements.\n\n"
                    "Return exactly one apply_python_replacements JSON object and no other "
                    "text:\n"
                    "{\n"
                    '  "action": "apply_python_replacements",\n'
                    f'  "input_path": '
                    f'{json.dumps(last_python_input_path)},\n'
                    f'  "output_path": '
                    f'{json.dumps(last_python_input_path)},\n'
                    f'  "source_sha256": '
                    f'{json.dumps(source_sha256)},\n'
                    '  "replacements": [\n'
                    "    {\n"
                    '      "old": "EXACT UNIQUE OLD SOURCE BLOCK",\n'
                    '      "new": "COMPLETE CORRECTED SOURCE BLOCK",\n'
                    '      "expected_count": 1\n'
                    "    }\n"
                    "  ]\n"
                    "}\n\n"
                    "Modify only the required sections. Preserve all other code. "
                    "Do not return the complete file, write_output_file, Markdown, "
                    "a diff, placeholders or another size-related error."
                )


                (
                    assistant_text,
                    follow_up_tool_events,
                    follow_up_artifacts,
                    follow_up_code_candidates,
                ) = _run_follow_up_turn(
                    client=client,
                    conversation_id=conversation_id,
                    selected_agent=selected_agent,
                    selected_model=selected_model,
                    prompt=retry_prompt,
                )

                tool_events.extend(
                    follow_up_tool_events
                )

                remote_artifacts.extend(
                    follow_up_artifacts
                )

                code_candidates.extend(
                    follow_up_code_candidates
                )

                continue

            assistant_text = error_message
            break

        if action_name == "read_input_file":
            requested_path = str(
                local_action.get("path")
                or ""
            ).strip()

            if not requested_path:
                assistant_text = (
                    "The local file action did not contain a valid path."
                )
                break

            normalized_path = (
                requested_path
                .replace("\\", "/")
                .casefold()
            )

            if normalized_path in completed_read_paths:
                assistant_text = (
                    "The complete input file was already read. "
                    "The repeated read action was stopped. Continue using "
                    "the source already supplied and return the required "
                    "final action or a concise answer."
                )
                break

                local_action_count += 1

                (
                    assistant_text,
                    follow_up_tool_events,
                    follow_up_artifacts,
                    follow_up_code_candidates,
                ) = _run_follow_up_turn(
                    client=client,
                    conversation_id=conversation_id,
                    selected_agent=selected_agent,
                    selected_model=selected_model,
                    prompt=(
                        "The complete input file was already read successfully. "
                        "Your repeated read_input_file action was ignored. "
                        "Do not request the file again under any circumstances. "
                        "Do not output read_input_file, do not repeat the same JSON, "
                        "and do not stop. Continue the original request using the "
                        "source content already provided. For a Python modification, "
                        "return exactly one apply_python_replacements JSON object "
                        "with exact old/new blocks. For a document-generation task, "
                        "return the complete executable document code. Do not return "
                        "Markdown, a diff, an explanation, or another read action."
                    ),
                )

                tool_events.extend(
                    follow_up_tool_events
                )
                remote_artifacts.extend(
                    follow_up_artifacts
                )
                code_candidates.extend(
                    follow_up_code_candidates
                )
                continue

            raw_offset = local_action.get(
                "offset"
            )

            if raw_offset is None:
                # Si l’agent redemande le fichier sans offset,
                # le dashboard poursuit automatiquement.
                requested_offset = read_offsets.get(
                    normalized_path,
                    0,
                )
            else:
                try:
                    requested_offset = max(
                        0,
                        int(raw_offset),
                    )
                except (TypeError, ValueError):
                    requested_offset = read_offsets.get(
                        normalized_path,
                        0,
                    )

            known_offset = read_offsets.get(
                normalized_path,
                0,
            )

            # Si l'agent répète un offset déjà traité, avancer automatiquement
            # vers le prochain morceau au lieu de relire indéfiniment le même.
            if (
                requested_offset < known_offset
                or (
                    requested_offset == known_offset
                    and normalized_path not in completed_read_paths
                    and known_offset > 0
                )
            ):
                requested_offset = known_offset

            try:
                (
                    input_path,
                    input_content,
                    current_offset,
                    next_offset,
                    total_characters,
                ) = _read_input_file_chunk(
                    requested_path,
                    offset=requested_offset,
                )
                source_sha256 = ""

                if input_path.suffix.casefold() in {".py", ".bas"}:
                    complete_python_source = (
                        _read_python_source(
                            input_path
                        )
                    )

                    source_sha256 = hashlib.sha256(
                        complete_python_source.encode(
                            "utf-8"
                        )
                    ).hexdigest()

                    python_source_hashes[
                        normalized_path
                    ] = source_sha256

                    last_python_input_path = (
                        requested_path
                    )

            except Exception as exc:
                assistant_text = (
                    "Unable to read the requested local file: "
                    f"{type(exc).__name__}: {exc}"
                )
                break

            if next_offset is None:
                completed_read_paths.add(
                    normalized_path
                )

                read_offsets.pop(
                    normalized_path,
                    None,
                )
            else:
                read_offsets[
                    normalized_path
                ] = next_offset

            (
                assistant_text,
                follow_up_tool_events,
                follow_up_artifacts,
                follow_up_code_candidates,
            ) = _run_follow_up_turn(
                client=client,
                conversation_id=conversation_id,
                selected_agent=selected_agent,
                selected_model=selected_model,
                prompt=_build_local_file_follow_up_prompt(
                    original_user_prompt=original_user_prompt,
                    input_path=input_path,
                    input_relative_path=requested_path,
                    input_content=input_content,
                    chunk_offset=current_offset,
                    next_offset=next_offset,
                    total_characters=total_characters,
                    source_sha256=source_sha256,
                ),
            )

            tool_events.extend(
                follow_up_tool_events
            )

            remote_artifacts.extend(
                follow_up_artifacts
            )

            code_candidates.extend(
                follow_up_code_candidates
            )

            continue
        if action_name == "apply_python_replacements":
            input_relative_path = str(
                local_action.get(
                    "input_path"
                )
                or last_python_input_path
                or ""
            ).strip()

            output_relative_path = str(
                local_action.get(
                    "output_path"
                )
                or input_relative_path
            ).strip()

            normalized_input_path = (
                input_relative_path
                .replace("\\", "/")
                .casefold()
            )

            expected_source_sha256 = str(
                local_action.get(
                    "source_sha256"
                )
                or python_source_hashes.get(
                    normalized_input_path,
                    "",
                )
                or ""
            ).strip()

            replacements = local_action.get(
                "replacements"
            )

            try:
                generated_code_artifact = (
                    _apply_python_replacements(
                        input_relative_path=(
                            input_relative_path
                        ),
                        output_relative_path=(
                            output_relative_path
                        ),
                        replacements=replacements,
                        expected_source_sha256=(
                            expected_source_sha256
                        ),
                    )
                )

            except Exception as exc:
                correction_prompt = (
                    "The dashboard rejected your "
                    "apply_python_replacements action.\n\n"
                    f"Validation error: "
                    f"{type(exc).__name__}: {exc}\n\n"
                    "Return exactly one corrected "
                    "apply_python_replacements JSON object. "
                    "Each old block must be copied exactly from the "
                    "previously supplied source and must identify a unique "
                    "location. Do not return the complete file. "
                    "Do not return Markdown or explanations."
                )

                (
                    assistant_text,
                    follow_up_tool_events,
                    follow_up_artifacts,
                    follow_up_code_candidates,
                ) = _run_follow_up_turn(
                    client=client,
                    conversation_id=conversation_id,
                    selected_agent=selected_agent,
                    selected_model=selected_model,
                    prompt=correction_prompt,
                )

                tool_events.extend(
                    follow_up_tool_events
                )

                remote_artifacts.extend(
                    follow_up_artifacts
                )

                code_candidates.extend(
                    follow_up_code_candidates
                )

                continue

            local_artifacts.append(
                generated_code_artifact
            )

            source_kind = (
                "VBA"
                if Path(input_relative_path).suffix.casefold() == ".bas"
                else "Python"
            )

            assistant_text = (
                f"The complete modified {source_kind} file was saved successfully.\n\n"
                f"Output file: `{generated_code_artifact.name}`\n\n"
                f"Saved to: `{generated_code_artifact.saved_path}`\n\n"
                "Only the requested source blocks were changed. Every other part of "
                "the original source was preserved unchanged. The complete resulting "
                f"{source_kind} file was validated before being saved. "
                "The original file in the Input folder was not modified."
            )

            break

        if action_name == "write_output_file":
            requested_output_path = str(
                local_action.get("path")
                or ""
            ).strip()

            requested_output_content = local_action.get(
                "content"
            )

            if not isinstance(
                requested_output_content,
                str,
            ):
                assistant_text = (
                    "The generated write action did not contain "
                    "valid Python or VBA source code."
                )
                break

            try:
                generated_code_artifact = (
                    _write_python_output_file(
                        relative_path=(
                            requested_output_path
                        ),
                        content=(
                            requested_output_content
                        ),
                    )
                )

            except Exception as exc:
                correction_prompt = (
                    "The dashboard rejected your write_output_file action.\n\n"
                    f"Validation error: {type(exc).__name__}: {exc}\n\n"
                    "If the file is small, correct the complete Python or VBA source and return "
                    "one new write_output_file JSON action. If the file is large, return "
                    "one apply_python_replacements action using exact old/new blocks. "
                    "Do not return explanations or Markdown."
                )

                (
                    assistant_text,
                    follow_up_tool_events,
                    follow_up_artifacts,
                    follow_up_code_candidates,
                ) = _run_follow_up_turn(
                    client=client,
                    conversation_id=conversation_id,
                    selected_agent=selected_agent,
                    selected_model=selected_model,
                    prompt=correction_prompt,
                )

                tool_events.extend(
                    follow_up_tool_events
                )

                remote_artifacts.extend(
                    follow_up_artifacts
                )

                code_candidates.extend(
                    follow_up_code_candidates
                )

                continue

            local_artifacts.append(
                generated_code_artifact
            )

            (
                assistant_text,
                follow_up_tool_events,
                follow_up_artifacts,
                follow_up_code_candidates,
            ) = _run_follow_up_turn(
                client=client,
                conversation_id=conversation_id,
                selected_agent=selected_agent,
                selected_model=selected_model,
                prompt=_build_output_written_follow_up_prompt(
                    generated_code_artifact
                ),
            )

            tool_events.extend(
                follow_up_tool_events
            )

            remote_artifacts.extend(
                follow_up_artifacts
            )

            code_candidates.extend(
                follow_up_code_candidates
            )

            break

    if local_action_count >= AI_MAX_LOCAL_ACTIONS:
        if _extract_local_action(
            assistant_text
        ) is not None:
            assistant_text = (
                "The local development workflow reached its safety limit. "
                "Please retry with a more specific request."
            )

    remote_artifacts = _deduplicate_artifacts(
        remote_artifacts
    )

    code_candidates = _deduplicate_code_candidates(
        code_candidates
    )

    generation_messages: list[
        str
    ] = []

    if (
        output_folder_configured
        and code_candidates
    ):
        executed_artifacts: list[AgentArtifact] = []

        for candidate in code_candidates:
            try:
                generated_artifacts, execution_output = (
                    _execute_document_code_candidate(candidate)
                )
                executed_artifacts.extend(generated_artifacts)

                if execution_output:
                    generation_messages.append(
                        execution_output
                    )

            except UnsafeGeneratedCodeError as exc:
                generation_messages.append(
                    (
                        "Document generation was rejected during validation: "
                        f"{exc}"
                    )
                )

            except Exception as exc:
                generation_messages.append(
                    (
                        "Local document generation failed: "
                        f"{type(exc).__name__}: {exc}"
                    )
                )

        local_artifacts.extend(executed_artifacts)
        st.session_state[
            "ai_pending_document_candidates"
        ] = []

        if executed_artifacts:
            saved_names = ", ".join(
                artifact.name
                for artifact in executed_artifacts
                if artifact.saved_path
            )
            assistant_text = (
                "Document generated successfully.\n\n"
                f"Saved file(s): {saved_names or 'see the artifact below.'}"
            )

    artifacts = (
        _deduplicate_artifacts(
            [
                *local_artifacts,
                *remote_artifacts,
            ]
        )
    )

    visible_generation_messages = [
        message
        for message in generation_messages
        if message.strip()
    ]

    if visible_generation_messages:
        assistant_text = (
            assistant_text
            + "\n\n"
            + "\n\n".join(
                f"> {message}"
                for message
                in visible_generation_messages
            )
        ).strip()

    st.session_state[
        "ai_messages"
    ].append(
        {
            "role": "assistant",
            "content": (
                _clean_assistant_final_text(
                    assistant_text
                )
                or (
                    "The assistant completed the request "
                    "without returning text."
                )
            ),
            "attachments": [],
            "tool_events": (
                tool_events
            ),
            "artifacts": [
                {
                    "name": artifact.name,
                    "mime_type": (
                        artifact.mime_type
                    ),
                    "data": artifact.data,
                    "source": (
                        artifact.source
                    ),
                    "error": artifact.error,
                    "saved_path": (
                        artifact.saved_path
                    ),
                }
                for artifact
                in artifacts
            ],
        }
    )
    _save_current_chat_history()

    st.session_state[
        "_ai_scroll_requested"
    ] = True

    return True


# =============================================================================
# STREAMLIT FRAGMENT
# =============================================================================

_streamlit_fragment = getattr(
    st,
    "fragment",
    None,
)


def _fragment_decorator(
    function,
):
    if callable(
        _streamlit_fragment
    ):
        return _streamlit_fragment(
            function
        )

    return function


def _fragment_rerun() -> None:
    try:
        st.rerun(
            scope="fragment"
        )
    except Exception:
        st.rerun()


# =============================================================================
# PUBLIC RENDERER
# =============================================================================

@_fragment_decorator
def _render_ai_assistant_workspace() -> None:
    _initialize_ai_state()

    first_module_render = not bool(
        st.session_state.get(
            "_ai_module_initialized",
            False,
        )
    )

    loader_placeholder = (
        st.empty()
        if first_module_render
        else None
    )

    loader_fact = (
        _next_loader_fact()
        if first_module_render
        else ""
    )

    if loader_placeholder is not None:
        _update_loader(
            loader_placeholder,
            title="Preparing AI Assistant",
            detail=(
                "Checking your secure ALTO Studio "
                "configuration…"
            ),
            progress=15,
            fact=loader_fact,
        )

    _render_auto_scroll_controller()
    _render_hero()

    token, token_source = (
        get_local_alto_token()
    )

    if not token:
        if loader_placeholder is not None:
            _update_loader(
                loader_placeholder,
                title="AI Assistant ready",
                detail=(
                    "No local token was found. "
                    "Opening secure configuration…"
                ),
                progress=100,
                fact=loader_fact,
            )

            time.sleep(0.25)
            loader_placeholder.empty()

        st.session_state[
            "_ai_module_initialized"
        ] = True

        _render_token_configuration()
        return

    try:
        client = AltoStudioClient(
            token
        )
        if loader_placeholder is not None:
            _update_loader(
                loader_placeholder,
                title="Connecting to ALTO Studio",
                detail=(
                    "Validating your token and loading "
                    "your AI workspace…"
                ),
                progress=40,
                fact=loader_fact,
            )

        token_fingerprint = (
            hashlib.sha256(
                token.encode(
                    "utf-8"
                )
            ).hexdigest()[:16]
        )

        cache_is_valid = (
            st.session_state.get(
                "_ai_token_fingerprint"
            )
            == token_fingerprint
            and isinstance(
                st.session_state.get(
                    "_ai_agents"
                ),
                list,
            )
            and isinstance(
                st.session_state.get(
                    "_ai_models"
                ),
                list,
            )
            and isinstance(
                st.session_state.get(
                    "_ai_default_model"
                ),
                dict,
            )
        )

        if cache_is_valid:
            agents = (
                st.session_state[
                    "_ai_agents"
                ]
            )

            models = (
                st.session_state[
                    "_ai_models"
                ]
            )
            default_model = st.session_state[
                "_ai_default_model"
            ]

        else:
            default_model = (
                client.get_default_model()
            )

            if loader_placeholder is not None:
                _update_loader(
                    loader_placeholder,
                    title="Loading AI models",
                    detail=(
                        "Looking for GPT 5.6 Luna and "
                        "retrieving your accessible agents…"
                    ),
                    progress=68,
                    fact=loader_fact,
                )

            models = client.list_models(
                default_model
            )

            agents = client.list_agents()

            st.session_state[
                "_ai_token_fingerprint"
            ] = token_fingerprint

            st.session_state[
                "_ai_agents"
            ] = agents

            st.session_state[
                "_ai_models"
            ] = models
            st.session_state[
                "_ai_default_model"
            ] = default_model

        if not models:
            raise AltoStudioError(
                "No accessible model was returned."
            )
        preferred_model_id = _preferred_model_id(
            models,
            default_model,
        )

        available_model_ids = {
            model.id
            for model in models
        }

        force_default_model = bool(
            st.session_state.pop(
                "_ai_force_default_model_on_entry",
                False,
            )
        )

        current_model_id = st.session_state.get(
            "ai_selected_model_id"
        )

        if (
            force_default_model
            or current_model_id not in available_model_ids
        ):
            st.session_state[
                "ai_selected_model_id"
            ] = preferred_model_id

        if loader_placeholder is not None:
            selected_default_model = next(
                (
                    model
                    for model in models
                    if model.id
                    == st.session_state[
                        "ai_selected_model_id"
                    ]
                ),
                models[0],
            )

            _update_loader(
                loader_placeholder,
                title="AI Assistant ready",
                detail=(
                    f"{len(agents)} agent(s) available · "
                    f"Default model: "
                    f"{selected_default_model.name}"
                ),
                progress=100,
                fact=loader_fact,
            )
    except Exception as exc:
        if loader_placeholder is not None:
            loader_placeholder.empty()

        st.session_state[
            "_ai_module_initialized"
        ] = True

        for cache_key in (
            "_ai_token_fingerprint",
            "_ai_agents",
            "_ai_models",
            "_ai_default_model",
            "_ai_remote_conversations",
        ):
            st.session_state.pop(
                cache_key,
                None,
            )

        st.error(
            (
                "Unable to connect to ALTO Studio. "
                f"{exc}"
            )
        )

        st.warning(
            (
                "Your saved token may be invalid or expired. "
                "Enter a new token below to replace it and reconnect."
            )
        )

        _render_token_configuration()
        return
    
    if loader_placeholder is not None:
        time.sleep(0.25)
        loader_placeholder.empty()

    st.session_state[
        "_ai_module_initialized"
    ] = True

    (
        selected_agent,
        selected_model,
    ) = _render_sidebar(
        agents=agents,
        models=models,
        token_source=token_source,
    )


    selected_agent_name = (
        selected_agent.name
        if selected_agent
        is not None
        else "ALTO General Assistant"
    )

    output_folder_label = (
        str(
            st.session_state.get(
                "ai_output_folder",
                "",
            )
            or ""
        ).strip()
        or "Not configured"
    )

    input_folder_label = (
        str(
            st.session_state.get(
                "ai_input_folder",
                "",
            )
            or ""
        ).strip()
        or "Not configured"
    )

    st.markdown(
        f"""
<div class="ai-status-card">
  Connected ·
  {html.escape(selected_agent_name)} ·
  <strong>{html.escape(selected_model.name)}</strong>
  <br>
  Input folder:
  <span class="ai-output-folder">
    {html.escape(input_folder_label)}
  </span>
  <br>
  Output folder:
  <span class="ai-output-folder">
    {html.escape(output_folder_label)}
  </span>
</div>
""",
        unsafe_allow_html=True,
    )

    _render_message_history()

    if _render_pending_document_approval():
        _fragment_rerun()
        return

    _render_chat_bottom_anchor()
    _render_scroll_to_bottom_button()

    try:
        request_processed = (
            _process_pending_request(
                client=client,
                selected_agent=(
                    selected_agent
                ),
                selected_model=(
                    selected_model
                ),
            )
        )

    except Exception as exc:
        st.session_state[
            "ai_pending_request"
        ] = None

        st.error(
            (
                "The ALTO Studio assistant could not "
                f"complete the request: {exc}"
            )
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(
                exc
            )

        return

    if request_processed:
        _fragment_rerun()
        return

    try:
        chat_value = st.chat_input(
            (
                "Ask ALTO Studio a question, attach an image "
                "or request a document…"
            ),
            key="ai_chat_input",
            accept_file="multiple",
            file_type=sorted(
                SUPPORTED_IMAGE_EXTENSIONS
            ),
        )

    except TypeError:
        chat_value = st.chat_input(
            (
                "Ask ALTO Studio a question "
                "or request a document…"
            ),
            key="ai_chat_input",
        )

    if chat_value is None:
        return

    try:
        (
            clean_prompt,
            attachments,
        ) = _extract_chat_input(
            chat_value
        )

    except Exception as exc:
        st.error(
            (
                "Unable to process the chat "
                f"attachment: {exc}"
            )
        )
        return

    if (
        not clean_prompt
        and not attachments
    ):
        return

    serialized_attachments = (
        _serialize_attachments(
            attachments
        )
    )

    st.session_state[
        "ai_messages"
    ].append(
        {
            "role": "user",
            "content": clean_prompt,
            "attachments": (
                serialized_attachments
            ),
            "tool_events": [],
            "artifacts": [],
        }
    )

    st.session_state[
        "ai_pending_request"
    ] = {
        "text": clean_prompt,
        "attachments": (
            serialized_attachments
        ),
    }
    _save_current_chat_history()

    st.session_state[
        "_ai_scroll_requested"
    ] = True

    _fragment_rerun()


def render_ai_assistant_tab() -> None:
    apply_ai_assistant_css()
    _initialize_ai_state()

    st.session_state.setdefault(
        "_ai_force_default_model_on_entry",
        True,
    )

    _render_ai_assistant_workspace()


# =============================================================================
# STANDALONE EXECUTION
# =============================================================================

if __name__ == "__main__":
    st.set_page_config(
        page_title=(
            "AI Assistant | Alpha Fixed Income"
        ),
        layout="wide",
        initial_sidebar_state="expanded",
    )

    render_ai_assistant_tab()
