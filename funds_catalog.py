# funds_catalog.py (version compacte, compatible avec app_streamlit.py)
from typing import Dict, Optional, Any, List
import re
import pandas as pd

class FundsCatalog:
    """Minimal catalogue: dict raw -> normalized dicts with keys isin,decalog,code_reporting."""
    def __init__(self, assets: Optional[Dict[str, Dict[str, Any]]] = None, extract_decalog_if_missing: bool = True):
        self._raw = dict(assets or {})
        self._extract = extract_decalog_if_missing
        self._build()

    def _extract_decalog_from_name(self, name: str) -> str:
        if not name:
            return ""
        # rapide et robuste : texte entre premières parenthèses
        if "(" in name and ")" in name:
            return name.partition("(")[2].partition(")")[0].strip()
        m = re.search(r"\(([^)]+)\)", name)
        return m.group(1).strip() if m else ""

    def _normalize_meta(self, name: str, meta: Optional[Dict[str, Any]]) -> Dict[str, str]:
        meta = meta if isinstance(meta, dict) else {}
        isin = (meta.get("isin") or "").strip()
        decalog = (meta.get("decalog") or meta.get("internal_code") or "").strip()
        if not decalog and self._extract:
            decalog = self._extract_decalog_from_name(name)
        code_reporting = (meta.get("code_reporting") or "").strip()
        return {"isin": isin, "decalog": decalog, "code_reporting": code_reporting}

    def _build(self):
        self._data: Dict[str, Dict[str, str]] = {n: self._normalize_meta(n, m) for n, m in self._raw.items()}

    # API utilisée par l'app
    def to_dataframe(self, order: Optional[List[str]] = None) -> pd.DataFrame:
        rows = []
        for name, meta in self._data.items():
            row = {"Nom": " ".join(str(name).split()), **meta}
            rows.append(row)
        df = pd.DataFrame(rows)
        df = df.rename(columns={"isin": "ISIN"})
        default = ["Nom", "ISIN", "decalog", "code_reporting"]
        cols = order if order else default
        cols = [c for c in cols if c in df.columns]
        return df[cols]

    def get(self, name: str) -> Optional[Dict[str, str]]:
        return self._data.get(name)

    def get_url_value(self, name: str, field: str = "ISIN") -> Optional[str]:
        fm = self.get(name)
        if not fm:
            return None
        f = field.lower()
        if f == "decalog":
            return fm.get("decalog") or None
        if f == "code_reporting":
            return fm.get("code_reporting") or None
        return fm.get("isin") or None

    def names(self) -> List[str]:
        return list(self._data.keys())

    def as_dict(self) -> Dict[str, Dict[str, str]]:
        return {n: dict(m) for n, m in self._data.items()}

    def add_or_update(self, name: str, isin: Optional[str] = None, decalog: Optional[str] = None, code_reporting: Optional[str] = None):
        base = dict(self._raw.get(name) or {})
        if isin is not None: base["isin"] = isin
        if decalog is not None: base["decalog"] = decalog
        if code_reporting is not None: base["code_reporting"] = code_reporting
        self._raw[name] = base
        self._data[name] = self._normalize_meta(name, base)

    def remove(self, name: str):
        self._raw.pop(name, None)
        self._data.pop(name, None)

    def reload_from(self, assets: Dict[str, Dict[str, Any]], extract_decalog_if_missing: Optional[bool] = None):
        self._raw = dict(assets or {})
        if extract_decalog_if_missing is not None:
            self._extract = extract_decalog_if_missing
        self._build()

# ------------------------------------------------------------
ASSETS = {
    "Amundi Impact Social Bond - I EUR (PF84051)": {"isin": "FR0013531241", "decalog": "PF84051", "code_reporting": "CL84053"},
    "ARI - Impact Green Bond - I (PF72114)": {"isin": "FR0013188729", "decalog": "PF72114", "code_reporting": "CL72115"},
    "AF EURO AGGREGATE BOND - I EUR (X20605)": {"isin": "LU0616240585", "decalog": "X20605", "code_reporting": "CL20606"},
    "AF EURO GOVERNMENT BOND RESPONSIBLE - I EUR (L13544)": {"isin": "LU0518422273", "decalog": "L13544", "code_reporting": "CL13546"},
    "AMUNDI S.F. - DIVERSIFIED SHORT-TERM BOND SELECT - I EUR (E190)": {"isin": "LU1706854400", "decalog": "E190", "code_reporting": "CL68249"},
    "AMUNDI CREDIT EURO - I (EU02)": {"isin": "FR0000446288", "decalog": "EU02", "code_reporting": "RP00999"},
    "AF EURO CORPORATE BOND SELECT - I EUR (GIFEC)": {"isin": "LU0119099496", "decalog": "GIFEC", "code_reporting": "RP00627"},
    "AMUNDI OBLIG EURO DURABLE - I (OB)": {"isin": "FR001400R9C1", "decalog": "OB", "code_reporting": ""},
    "AF IMPACT EURO CORPORATE SHORT TERM GREEN BOND - I EUR (PF35749)": {"isin": "LU0945150927", "decalog": "PF35749", "code_reporting": ""},
    "ARI IMPACT EURO CORPORATE GREEN BOND - I (PF115038)": {"isin": "FR001400SFO1", "decalog": "PF115038", "code_reporting": ""},
    "AMUNDI LCR COVERED BOND EUROPE - I (L2973)": {"isin": "FR0010538025", "decalog": "L2973", "code_reporting": ""},
    "Ircantec Green Bonds Amundi AM (PF62165)": {"isin": "FR0007014006", "decalog": "PF62165", "code_reporting": ""},
    "MM Global Green Bond Fund (PF78089)": {"isin": "", "decalog": "PF78089", "code_reporting": ""},
    "Zurich Global Green Bond Fund (PF208771)": {"isin": "IE000WPDQBU6", "decalog": "PF208771", "code_reporting": ""},
    "ARI - EURO CREDIT BIODIVERSITY (PF201779)": {"isin": "FR001400VTO6", "decalog": "PF201779", "code_reporting": ""},
    "ARI - EUROPEAN CREDIT (PF78272)": {"isin": "FR0010035162", "decalog": "PF78272", "code_reporting": ""},
    "PSPF GFI TOTAL RETURN (PF69405)": {"isin": "", "decalog": "PF69405", "code_reporting": ""}
}
DEFAULT_CATALOG = FundsCatalog(ASSETS)

if __name__ == "__main__":
    print(DEFAULT_CATALOG.to_dataframe().to_string(index=False))
