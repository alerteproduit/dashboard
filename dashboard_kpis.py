#!/usr/bin/env python3
# -*- coding: utf-8 -*-
#
# AlerteProduit Dashboard — KPIs
# macOS 13 build v3: PDF export via Headless Chrome/Edge/Brave (no WeasyPrint, no wkhtmltopdf).
# - Aucun bandeau dans le dashboard.
# - Bouton Export via JS (window.open) : pas d'auto-export au reload.
# - PDF = 3 sections (générale, enseignes, rappels) avec logo & entête/pied imprimables (numéro de page).
# - Récupération "rappels du jour" robuste (timeouts + verify=False + multiples fallbacks).
#
from flask import Flask, render_template_string, request, url_for, redirect, Response
from pathlib import Path
from datetime import datetime, date
from typing import Optional, List, Tuple
import pandas as pd
import os, io, sys, shutil, subprocess, tempfile, re

app = Flask(__name__)

@app.route("/")
def root_redirect():
    return redirect(url_for("kpis_overview"), code=302)

@app.route("/kpis")
def kpis_no_slash():
    return redirect(url_for("kpis_overview"), code=302)

@app.route("/kpis/")
def kpis_slash():
    return redirect(url_for("kpis_overview"), code=302)

@app.get("/health")
def health():
    return {"status": "ok"}, 200

def _excel_path() -> Path:
    env = (os.environ.get("AP_DATA_XLSX") or "").strip()
    if env:
        return Path(env)
    here = Path(__file__).parent
    candidates = [
        Path.home() / "Projects" / "alerteproduit_local" / "data" / "alerteproduit_data.xlsx",
        here / "data" / "alerteproduit_data.xlsx",
        here / "alerteproduit_data.xlsx",
        here.parent / "data" / "alerteproduit_data.xlsx",
        here.parent / "alerteproduit_local" / "data" / "alerteproduit_data.xlsx",
    ]
    for c in candidates:
        if c.exists():
            return c
    return Path.home() / "Projects" / "alerteproduit_local" / "data" / "alerteproduit_data.xlsx"

def _norm_sheet(s: str) -> str:
    import unicodedata, re
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^a-z0-9]+", "", s.lower())
    return s

def _expand_optional_candidates(candidates: List[str]) -> List[str]:
    out = []
    for c in candidates:
        out.append(c)
        out.append(f"{c} (optionnel)")
        out.append(f"{c}(optionnel)")
    return out

def _read_excel_sheet(candidates: List[str]) -> Optional[pd.DataFrame]:
    xlsx = _excel_path()
    if not xlsx.exists():
        return None
    try:
        all_sheets = pd.read_excel(xlsx, sheet_name=None, dtype=str, engine="openpyxl")
    except Exception:
        try:
            all_sheets = pd.read_excel(xlsx, sheet_name=None, dtype=str)
        except Exception:
            return None
    want = [_norm_sheet(c) for c in _expand_optional_candidates(candidates)]
    for name, df in all_sheets.items():
        if _norm_sheet(str(name)) in want:
            if df is not None:
                df.columns = [str(c).strip() for c in df.columns]
            return df
    return None

def _to_date(x):
    from datetime import datetime, date
    import pandas as pd
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    if isinstance(x, date) and not isinstance(x, datetime):
        return x
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(x)[:10], fmt).date()
        except Exception:
            pass
    try:
        d = pd.to_datetime(x, errors="coerce", dayfirst=True)
        return d.date() if pd.notna(d) else None
    except Exception:
        return None

def _parse_date_filter(s: str):
    from datetime import datetime
    s = (s or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None

def _to_int_safe(val, default=0):
    import pandas as pd
    try:
        return int(pd.to_numeric(val, errors="coerce"))
    except Exception:
        return default

def get_logs_dir():
    env = os.environ.get("AP_LOGS_DIR")
    here = Path(__file__).parent
    candidates = []
    if env:
        candidates.append(Path(env))
    candidates += [
        here / "web_flask" / "logs",
        here.parent / "alerteproduit_intelligent" / "web_flask" / "logs",
    ]
    for cand in candidates:
        try:
            if cand and cand.exists():
                return cand
        except Exception:
            pass
    return here / "web_flask" / "logs"

_LOG_DATE_CANDIDATES = [
    "__date__",
    "date",
    "jour",
    "day",
    "timestamp",
    "created_at",
    "sent_at",
    "clicked_at",
    "ts",
    "when",
    "horodatage",
    "dernier_fichier",
    "dernier",
    "last_file",
    "last_dt",
]

def _extract_date_from_filename(path: Path):
    name = path.name if isinstance(path, Path) else str(path or "")
    match = re.search(r"(20\d{2})[-_\.]?(0[1-9]|1[0-2])[-_\.]?(0[1-9]|[12]\d|3[01])", name)
    if not match:
        return None
    try:
        year, month, day = match.group(1), match.group(2), match.group(3)
        return date(int(year), int(month), int(day))
    except Exception:
        return None

def _normalize_log_df(df: Optional[pd.DataFrame], path: Path) -> Optional[pd.DataFrame]:
    if df is None or df.empty:
        return df
    df = df.copy()

    # Normaliser les dates et alimenter __date__
    date_series = None
    for col in df.columns:
        if str(col).strip().lower() in _LOG_DATE_CANDIDATES:
            parsed = df[col].apply(_to_date)
            if parsed.notna().any():
                date_series = parsed
                break
    if date_series is not None:
        df["__date__"] = date_series
    if "__date__" not in df.columns or df["__date__"].isna().all():
        fallback = _extract_date_from_filename(path)
        if fallback:
            df["__date__"] = pd.Series([fallback] * len(df))
        else:
            df["__date__"] = df["__date__"] if "__date__" in df.columns else pd.Series([None] * len(df))
    if "__date__" in df.columns:
        df["__date__"] = df["__date__"].apply(_to_date)

    # Assurer la présence d'un identifiant rappel/fiche si possible
    if "fiche_id" not in df.columns:
        for alt in ("rappel_id", "id_rappel", "rappel", "rappelid", "fiche"):
            if alt in df.columns:
                df["fiche_id"] = df[alt]
                break
    if "url" in df.columns:
        extracted = df["url"].astype(str).str.extract(r"/fiche-rappel/(\d+)")[0]
        if "fiche_id" in df.columns:
            df["fiche_id"] = df["fiche_id"].where(df["fiche_id"].notna(), extracted)
        else:
            df["fiche_id"] = extracted
    if "fiche_id" in df.columns:
        ser = df["fiche_id"].astype(str).str.strip()
        ser = ser.where(~ser.str.lower().isin(["", "nan", "none"]), pd.NA)
        digits = ser.str.extract(r"(\d+)")[0]
        df["fiche_id"] = digits.where(digits.notna(), ser)

    # Pour les alertes, normaliser l'identifiant client
    path_name = path.name.lower() if isinstance(path, Path) else str(path).lower()
    if any(key in path_name for key in ["alerte", "alertes", "alert"]):
        client_col = next(
            (
                c
                for c in df.columns
                if str(c).strip().lower()
                in [
                    "client_id",
                    "id_client",
                    "idclient",
                    "client",
                    "consommateur",
                    "telephone",
                    "tel",
                    "msisdn",
                ]
            ),
            None,
        )
        if client_col:
            df["__client_id__"] = df[client_col].astype(str).str.strip()

    # Garantir la colonne enseigne et éviter les valeurs vides
    if "enseigne" in df.columns:
        ens = df["enseigne"].where(df["enseigne"].notna(), "Non renseignée")
        ens = ens.astype(str).str.strip()
        ens = ens.where(~ens.str.lower().isin(["", "nan", "none", "non renseigné", "non renseignee"]), "Non renseignée")
        df["enseigne"] = ens
    elif "fichiers_recus" in path_name or "enseigne" in path_name:
        df["enseigne"] = "Non renseignée"

    return df

def _safe_read_csv(path):
    import pandas as pd
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            head = f.read(4096)
        delim = None
        cnt_sc = head.count(';'); cnt_cm = head.count(','); cnt_tb = head.count('\t')
        if max(cnt_sc, cnt_cm, cnt_tb) == 0: delim = None
        elif cnt_sc >= cnt_cm and cnt_sc >= cnt_tb: delim = ';'
        elif cnt_cm >= cnt_sc and cnt_cm >= cnt_tb: delim = ','
        else: delim = '\t'
        try:
            df = pd.read_csv(path, dtype=str, sep=delim, engine='python',
                             quotechar='"', escapechar='\\', on_bad_lines='skip')
        except Exception:
            df = None
        if df is None:
            try:
                df = pd.read_csv(path, dtype=str, sep=None, engine='python',
                                 quotechar='"', escapechar='\\', on_bad_lines='skip')
            except Exception:
                df = pd.read_csv(path, dtype=str, engine='python', on_bad_lines='skip')
        df.columns = [str(c).strip() for c in df.columns]
        df = _normalize_log_df(df, Path(path))
        return df
    except Exception:
        return None

CATEGORIES_RAPPELCONSO = [
    "Alimentation",
    "Automobiles et moyens de déplacement",
    "Bébés-Enfants (hors alimentaire)",
    "Hygiène-Beauté",
    "Vêtements, Mode, EPI",
    "Sports-loisirs",
    "Maison-Habitat",
    "Appareils électriques, Outils",
    "Équipements de communication",
    "Autres",
]
_cat_keywords = {
    "alimentation": "Alimentation",
    "alimentaire": "Alimentation",
    "auto": "Automobiles et moyens de déplacement",
    "automobile": "Automobiles et moyens de déplacement",
    "véhicule": "Automobiles et moyens de déplacement",
    "poussette": "Bébés-Enfants (hors alimentaire)",
    "bébé": "Bébés-Enfants (hors alimentaire)",
    "enfant": "Bébés-Enfants (hors alimentaire)",
    "hygiene": "Hygiène-Beauté",
    "hygiène": "Hygiène-Beauté",
    "beaute": "Hygiène-Beauté",
    "beauté": "Hygiène-Beauté",
    "cosmétique": "Hygiène-Beauté",
    "vetement": "Vêtements, Mode, EPI",
    "vêtement": "Vêtements, Mode, EPI",
    "textile": "Vêtements, Mode, EPI",
    "epi": "Vêtements, Mode, EPI",
    "sport": "Sports-loisirs",
    "loisir": "Sports-loisirs",
    "maison": "Maison-Habitat",
    "habitat": "Maison-Habitat",
    "bricolage": "Maison-Habitat",
    "electromenager": "Appareils électriques, Outils",
    "électroménager": "Appareils électriques, Outils",
    "outil": "Appareils électriques, Outils",
    "electrique": "Appareils électriques, Outils",
    "électrique": "Appareils électriques, Outils",
    "telephone": "Équipements de communication",
    "téléphone": "Équipements de communication",
    "communication": "Équipements de communication",
}
def _normalize_categorie(raw: str) -> str:
    if not raw:
        return ""
    s = str(raw).strip().lower()
    for off in CATEGORIES_RAPPELCONSO:
        if s == off.lower():
            return off
    for kw, tgt in _cat_keywords.items():
        if kw in s:
            return tgt
    return "Autres"

def _normalize_enseigne(s: str) -> str:
    if not s:
        return "Non renseignée"
    x = str(s).strip()
    x_low = x.lower()
    alias = {
        "carrefour market": "Carrefour",
        "carrefour contact": "Carrefour",
        "e.leclerc": "Leclerc",
        "leclerc": "Leclerc",
        "auchan supermarché": "Auchan",
        "auchan supermarche": "Auchan",
        "intermarche": "Intermarché",
        "u express": "Système U",
        "super u": "Système U",
        "hyper u": "Système U",
    }
    for k, v in alias.items():
        if k in x_low:
            return v
    return x.title()

_ENSEIGNE_TEMPLATE_DEFAULTS = [
    "Non renseignée",
    "Carrefour",
    "Leclerc",
    "Auchan",
    "Système U",
    "Intermarché",
]

def _enseignes_template(enseigne_values: Optional[List[str]] = None) -> pd.DataFrame:
    base = {
        _normalize_enseigne(val)
        for val in (enseigne_values or [])
        if isinstance(val, str) and val.strip()
    }
    if not base:
        base = set(_ENSEIGNE_TEMPLATE_DEFAULTS)
    data = [
        {
            "enseigne": name,
            "nb_rappels": 0,
            "nb_conso": 0,
            "nb_sms": 0,
            "nb_clics": 0,
            "fichiers_recus": 0,
            "nb_unsub": 0,
            "dernier_fichier": "",
        }
        for name in sorted(base)
    ]
    return pd.DataFrame(data, columns=[
        "enseigne",
        "nb_rappels",
        "nb_conso",
        "nb_sms",
        "nb_clics",
        "fichiers_recus",
        "nb_unsub",
        "dernier_fichier",
    ])

def _rappels_template() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "rappel_id": "",
                "enseignes": "",
                "nb_conso": 0,
                "nb_sms": 0,
                "nb_clics": 0,
                "nb_unsub": 0,
                "dernier": "",
                "nb_enseignes": 0,
                "categorie": "",
            }
        ],
        columns=[
            "rappel_id",
            "enseignes",
            "nb_conso",
            "nb_sms",
            "nb_clics",
            "nb_unsub",
            "dernier",
            "nb_enseignes",
            "categorie",
        ],
    )

def _df_overview(start, end, order):
    import pandas as pd
    df_excel = _read_excel_sheet(["Vue générale", "Vue generale", "Overview", "Daily"])
    if df_excel is not None and not df_excel.empty:
        col_map = {
            "Date": ["Date", "date", "Jour", "Day"],
            "Fichiers reçus": ["Fichiers reçus", "Fichiers recus", "Files received", "Files", "fichiers_recus"],
            "Rappels": ["Rappels", "rappels", "Recalls", "rappels_traitees"],
            "Clients": ["Clients", "clients", "Consommateurs", "clients_concernes"],
            "SMS": ["SMS", "sms", "sms_envoyes"],
            "Clics": ["Clics", "clics", "Clicks", "clicks"],
            "Désinscriptions": ["Désinscriptions","Desinscriptions","desinscriptions","unsub","nb_unsub"]
        }
        def find_col(options):
            for opt in options:
                for c in df_excel.columns:
                    if c.strip().lower() == opt.lower():
                        return c
            return None
        df = pd.DataFrame()
        for target, options in col_map.items():
            found = find_col(options)
            if found:
                df[target] = df_excel[found]
            else:
                df[target] = 0
        df = df.rename(columns={
            "Fichiers reçus": "fichiers_recus",
            "Rappels": "rappels_traitees",
            "Clients": "clients_concernes",
            "SMS": "sms_envoyes",
            "Clics": "clics",
            "Désinscriptions": "desinscriptions"
        })
    else:
        p = (get_logs_dir() / "overview_daily.csv")
        df = _safe_read_csv(p) if p.exists() else None
        if df is None or df.empty:
            df = pd.DataFrame(columns=["Date","fichiers_recus","rappels_traitees","clients_concernes","sms_envoyes","clics","desinscriptions"])
        for c in ["Date","fichiers_recus","rappels_traitees","clients_concernes","sms_envoyes","clics","desinscriptions"]:
            if c not in df.columns:
                df[c] = 0
    if df.empty or "Date" not in df.columns:
        return pd.DataFrame(columns=["Date","fichiers_recus","rappels_traitees","clients_concernes","sms_envoyes","clics","desinscriptions"])
    df["_date_obj"] = df["Date"].apply(_to_date)
    d_start = _parse_date_filter(start); d_end = _parse_date_filter(end)
    if d_start: df = df[df["_date_obj"] >= d_start]
    if d_end:   df = df[df["_date_obj"] <= d_end]
    ascending = (str(order or "").lower() == "asc")
    df = df.sort_values(by=["_date_obj"], ascending=ascending, kind="mergesort").reset_index(drop=True)
    df["Date"] = df["_date_obj"].apply(lambda d: d.strftime("%d/%m/%Y") if d else "")
    for c in ["fichiers_recus","rappels_traitees","clients_concernes","sms_envoyes","clics","desinscriptions"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
    return df.drop(columns=["_date_obj"])[["Date","fichiers_recus","rappels_traitees","clients_concernes","sms_envoyes","clics","desinscriptions"]]

def _df_enseignes(start="", end=""):
    import pandas as pd
    df_excel = _read_excel_sheet(["Enseignes", "enseignes"])
    if df_excel is not None and not df_excel.empty:
        col_map = {
            "enseigne": ["enseigne", "Enseigne", "retailer", "Retailer"],
            "nb_rappels": ["nb_rappels", "Rappels", "rappels"],
            "nb_conso": ["nb_conso", "Clients", "clients", "consommateurs"],
            "nb_sms": ["nb_sms", "SMS", "sms"],
            "nb_clics": ["nb_clics", "Clics", "clics"],
            "fichiers_recus": ["fichiers_recus", "Fichiers reçus", "Files", "files"],
            "dernier_fichier": ["dernier_fichier", "dernier fichier", "date", "last_file", "Date"],
            "nb_unsub": ["nb_unsub","unsub","desinscriptions","désinscriptions"]
        }
        def find_col(options):
            for opt in options:
                for c in df_excel.columns:
                    if c.strip().lower() == opt.lower():
                        return c
            return None
        df = pd.DataFrame()
        for target, options in col_map.items():
            found = find_col(options)
            if found:
                df[target] = df_excel[found]
            else:
                df[target] = "" if target in ["enseigne","dernier_fichier"] else 0
        if "dernier_fichier" in df.columns:
            df["_date_obj"] = df["dernier_fichier"].apply(_to_date)
            start_dt = _to_date(start) if start else None
            end_dt = _to_date(end) if end else None
            if start_dt: df = df[df["_date_obj"] >= start_dt]
            if end_dt:   df = df[df["_date_obj"] <= end_dt]
            df["dernier_fichier"] = df["_date_obj"].apply(lambda d: d.strftime("%d/%m/%Y") if d else "")
            df = df.drop(columns=["_date_obj"], errors="ignore")
        df["enseigne"] = df["enseigne"].apply(_normalize_enseigne)
        for col in ["nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub"]:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
        expected_cols = ["enseigne","nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub","dernier_fichier"]
        for col in expected_cols:
            if col not in df.columns:
                df[col] = 0 if col != "enseigne" and col != "dernier_fichier" else ""
        df = df[expected_cols]
        return df if not df.empty else _enseignes_template()
    p_e = (get_logs_dir() / "kpis_enseignes.csv")
    df_e = _safe_read_csv(p_e) if p_e.exists() else None
    if df_e is None or df_e.empty:
        df_e = pd.DataFrame(columns=["enseigne","nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub","dernier_fichier"])
    for col in ["enseigne","nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub"]:
        if col not in df_e.columns:
            df_e[col] = 0 if col != "enseigne" else ""
    if "dernier_fichier" in df_e.columns or "date" in df_e.columns:
        date_col = "dernier_fichier" if "dernier_fichier" in df_e.columns else "date"
        df_e["_date_obj"] = df_e[date_col].apply(_to_date)
        start_dt = _to_date(start) if start else None
        end_dt = _to_date(end) if end else None
        if start_dt: df_e = df_e[df_e["_date_obj"] >= start_dt]
        if end_dt:   df_e = df_e[df_e["_date_obj"] <= end_dt]
        df_e = df_e.drop(columns=["_date_obj"], errors="ignore")
    df_e["enseigne"] = df_e["enseigne"].apply(_normalize_enseigne)
    for col in ["nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub"]:
        df_e[col] = pd.to_numeric(df_e[col], errors="coerce").fillna(0).astype(int)
    expected_cols = ["enseigne","nb_rappels","nb_conso","nb_sms","nb_clics","fichiers_recus","nb_unsub","dernier_fichier"]
    for col in expected_cols:
        if col not in df_e.columns:
            df_e[col] = 0 if col not in ("enseigne","dernier_fichier") else ""
    df_e = df_e[expected_cols]
    return df_e if not df_e.empty else _enseignes_template()

def _df_rappels(start, end, enseigne_sel, categorie_sel, sort_r):
    import pandas as pd
    df_excel = _read_excel_sheet(["Rappels", "rappels"])
    if df_excel is not None and not df_excel.empty:
        cols = {c.lower().strip(): c for c in df_excel.columns}
        def pick(*names):
            for n in names:
                for lc, orig in cols.items():
                    if lc == n.lower():
                        return orig
            return None
        c_rid = pick("rappel_id", "id_rappel", "rappel", "id")
        c_ens = pick("enseignes", "enseigne", "retailer")
        c_cat = pick("categorie", "catégorie", "category", "secteur")
        c_date = pick("date", "dernier", "last_dt", "last_date")
        c_conso = pick("nb_conso", "clients", "consommateurs")
        c_sms = pick("nb_sms", "sms")
        c_clics = pick("nb_clics", "clics")
        c_unsub = pick("nb_unsub","unsub","desinscriptions","désinscriptions")
        if not c_rid:
            return pd.DataFrame(), CATEGORIES_RAPPELCONSO, ""
        df_work = df_excel.copy()
        df_work["__dt"] = df_work[c_date].apply(_to_date) if c_date else None
        def _col_str(df, colname):
            if not colname or colname not in df.columns:
                return ""
            s = df[colname]
            s = s.where(pd.notna(s), "")
            return s.astype(str).str.strip()
        df_rapp = pd.DataFrame({
            "rappel_id": df_work[c_rid].astype(str).str.strip(),
            "nb_conso": pd.to_numeric(df_work[c_conso], errors="coerce").fillna(0).astype(int) if c_conso else 0,
            "nb_sms": pd.to_numeric(df_work[c_sms], errors="coerce").fillna(0).astype(int) if c_sms else 0,
            "nb_clics": pd.to_numeric(df_work[c_clics], errors="coerce").fillna(0).astype(int) if c_clics else 0,
            "nb_unsub": pd.to_numeric(df_work[c_unsub], errors="coerce").fillna(0).astype(int) if c_unsub else 0,
            "last_dt": df_work["__dt"],
            "categorie": _col_str(df_work, c_cat),
            "enseignes": _col_str(df_work, c_ens),
            "nb_enseignes": 1
        })
        df_rapp["categorie"] = df_rapp["categorie"].apply(_normalize_categorie).where(df_rapp["categorie"] != "", "")
        if enseigne_sel and "enseignes" in df_rapp.columns:
            df_rapp = df_rapp[df_rapp["enseignes"].str.contains(enseigne_sel, case=False, na=False)]
        if categorie_sel and "categorie" in df_rapp.columns:
            df_rapp = df_rapp[df_rapp["categorie"].str.casefold() == categorie_sel.casefold()]
        d_start = _parse_date_filter(start); d_end = _parse_date_filter(end)
        if d_start: df_rapp = df_rapp[(df_rapp["last_dt"] >= d_start) | df_rapp["last_dt"].isna()]
        if d_end:   df_rapp = df_rapp[(df_rapp["last_dt"] <= d_end) | df_rapp["last_dt"].isna()]
        if sort_r in ("id_asc", "id_desc"):
            df_rapp["_rid_num"] = pd.to_numeric(df_rapp["rappel_id"], errors="coerce")
            asc = (sort_r == "id_asc")
            df_rapp = df_rapp.sort_values(by=["_rid_num", "rappel_id"], ascending=[asc, asc], na_position="last").drop(columns=["_rid_num"])
        elif sort_r == "date_asc":
            df_rapp = df_rapp.sort_values("last_dt", ascending=True, na_position="last")
        else:
            df_rapp = df_rapp.sort_values("last_dt", ascending=False, na_position="last")
        df_rapp["dernier"] = df_rapp["last_dt"].apply(lambda d: d.strftime("%d/%m/%Y") if d else "")
        categorie_opts = CATEGORIES_RAPPELCONSO
        result = df_rapp[["rappel_id","enseignes","nb_conso","nb_sms","nb_clics","nb_unsub","dernier","nb_enseignes","categorie"]].fillna("")
        if result.empty:
            return _rappels_template(), categorie_opts, (categorie_sel or "")
        return result, categorie_opts, (categorie_sel or "")
    # fallback CSV
    pr = (get_logs_dir() / "kpis_rappels.csv")
    if not pr.exists():
        return _rappels_template(), CATEGORIES_RAPPELCONSO, ""
    df_r = _safe_read_csv(pr)
    if df_r is None or df_r.empty:
        return _rappels_template(), CATEGORIES_RAPPELCONSO, ""
    for col in ["date","rappel_id","enseigne","nb_conso","nb_sms","nb_clics","nb_unsub","categorie"]:
        if col not in df_r.columns:
            df_r[col] = 0 if col in ["nb_conso","nb_sms","nb_clics","nb_unsub"] else ""
    df_r["_date_obj"] = df_r["date"].apply(_to_date)
    if "categorie" in df_r.columns:
        df_r["categorie"] = df_r["categorie"].where(pd.notna(df_r["categorie"]), "")
        df_r["categorie"] = df_r["categorie"].apply(_normalize_categorie).where(df_r["categorie"] != "", "")
    d_start = _parse_date_filter(start); d_end = _parse_date_filter(end)
    if d_start: df_r = df_r[df_r["_date_obj"] >= d_start]
    if d_end:   df_r = df_r[df_r["_date_obj"] <= d_end]
    if enseigne_sel: df_r = df_r[df_r["enseigne"].astype(str).str.casefold() == enseigne_sel.casefold()]
    if categorie_sel and "categorie" in df_r.columns:
        df_r = df_r[df_r["categorie"].astype(str).str.casefold() == categorie_sel.casefold()]
    for col in ["nb_conso","nb_sms","nb_clics","nb_unsub"]:
        df_r[col] = pd.to_numeric(df_r[col], errors="coerce").fillna(0).astype(int)
    if df_r.empty:
        return _rappels_template(), CATEGORIES_RAPPELCONSO, ""
    agg = (
        df_r.groupby("rappel_id", as_index=False)
        .agg(
            nb_conso=("nb_conso","sum"),
            nb_sms=("nb_sms","sum"),
            nb_clics=("nb_clics","sum"),
            nb_unsub=("nb_unsub","sum"),
            last_dt=("_date_obj","max"),
            nb_enseignes=("enseigne","nunique"),
            categorie=("categorie","max")
        )
    )
    ens_map = (
        df_r.groupby("rappel_id")["enseigne"].apply(lambda s: ", ".join(sorted(s.astype(str).str.strip().unique()))).reset_index().rename(columns={"enseigne":"enseignes"})
    )
    df_rapp = agg.merge(ens_map, on="rappel_id", how="left")
    if sort_r in ("id_asc", "id_desc"):
        df_rapp["_rid_num"] = pd.to_numeric(df_rapp["rappel_id"], errors="coerce")
        asc = (sort_r == "id_asc")
        df_rapp = df_rapp.sort_values(by=["_rid_num", "rappel_id"], ascending=[asc, asc], na_position="last").drop(columns=["_rid_num"])
    elif sort_r == "date_asc":
        df_rapp = df_rapp.sort_values("last_dt", ascending=True, na_position="last")
    else:
        df_rapp = df_rapp.sort_values("last_dt", ascending=False, na_position="last")
    df_rapp["dernier"] = df_rapp["last_dt"].apply(lambda d: d.strftime("%d/%m/%Y") if d else "")
    result = df_rapp[["rappel_id","enseignes","nb_conso","nb_sms","nb_clics","nb_unsub","dernier","nb_enseignes","categorie"]].fillna("")
    if result.empty:
        return _rappels_template(), CATEGORIES_RAPPELCONSO, (categorie_sel or "")
    return result, CATEGORIES_RAPPELCONSO, (categorie_sel or "")

def _tiles_from_excel():
    import pandas as pd
    from datetime import date
    df = _read_excel_sheet(["Vue générale", "Vue generale", "Overview", "Daily"])
    if df is None or df.empty:
        return None
    date_col = None
    for c in df.columns:
        if c.strip().lower() in ["date", "jour", "day"]:
            date_col = c
            break
    if not date_col:
        return None
    today = date.today()
    df["_date_parsed"] = df[date_col].apply(_to_date)
    today_rows = df[df["_date_parsed"] == today]
    if today_rows.empty:
        return {"fichiers_recus":0,"rappels_traitees":0,"clients_concernes":0,"sms_envoyes":0,"clics":0}
    last_row = today_rows.iloc[-1]
    def get_val(options):
        for opt in options:
            for c in df.columns:
                if c.strip().lower() == opt.lower():
                    return _to_int_safe(last_row[c], 0)
        return 0
    return {
        "fichiers_recus": get_val(["fichiers reçus", "fichiers recus", "files received", "files", "fichiers_recus"]),
        "rappels_traitees": get_val(["rappels", "recalls", "rappels_traitees"]),
        "clients_concernes": get_val(["clients", "consommateurs", "clients_concernes"]),
        "sms_envoyes": get_val(["sms", "sms_envoyes"]),
        "clics": get_val(["clics", "clicks"]),
    }

def _tiles_fallback():
    return {"fichiers_recus":0,"rappels_traitees":0,"clients_concernes":0,"sms_envoyes":0,"clics":0}

def _get_rappels_conso_today():
    try:
        import requests, io, pandas as pd
        from datetime import datetime, date
        today = date.today().strftime("%Y-%m-%d")
        count_csv = 0
        try:
            csv_url = "https://data.economie.gouv.fr/api/explore/v2.1/catalog/datasets/rappelconso0/exports/csv?lang=fr&timezone=Europe%2FBerlin&use_labels=true&delimiter=%3B"
            response = requests.get(csv_url, timeout=10, verify=False)
            if response.ok:
                df_csv = pd.read_csv(io.StringIO(response.text), sep=";", dtype=str)
                for col in ["Date de publication","date","Publication","Date"]:
                    if col in df_csv.columns:
                        df_csv[col] = pd.to_datetime(df_csv[col], errors="coerce")
                        count_csv = len(df_csv[df_csv[col].dt.strftime("%Y-%m-%d") == today])
                        break
        except Exception:
            count_csv = 0
        count_rss = 0
        try:
            rss_url = "https://rappel.conso.gouv.fr/rss"
            rss_response = requests.get(rss_url, timeout=10, verify=False)
            import xml.etree.ElementTree as ET
            root = ET.fromstring(rss_response.content)
            for item in root.findall(".//item"):
                pubdate = item.findtext("pubDate", "")
                try:
                    date_obj = datetime.strptime(pubdate, "%a, %d %b %Y %H:%M:%S %Z")
                    if date_obj.strftime("%Y-%m-%d") == today:
                        count_rss += 1
                except Exception:
                    pass
        except Exception:
            count_rss = 0
        return max(count_csv, count_rss)
    except Exception:
        return 0

def meta_site():
    from datetime import datetime
    now = datetime.now()
    return {
        "last_update": now.strftime("%d/%m/%Y"),
        "last_update_time": now.strftime("%H:%M"),
        "rappels_today": _get_rappels_conso_today(),
    }

def _find_chrome_like() -> str:
    import shutil, os
    candidates = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Google Chrome Beta.app/Contents/MacOS/Google Chrome Beta",
        "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        shutil.which("google-chrome"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("brave-browser"),
        shutil.which("microsoft-edge"),
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None

def _html_to_pdf_with_chrome(html: str):
    import tempfile, subprocess, os, sys
    chrome = _find_chrome_like()
    if not chrome:
        return None
    with tempfile.TemporaryDirectory() as tmpd:
        html_path = os.path.join(tmpd, "page.html")
        pdf_path = os.path.join(tmpd, "out.pdf")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(html)
        cmd = [
            chrome,
            "--headless=new",
            "--disable-gpu",
            "--no-sandbox",
            "--disable-dev-shm-usage",
            f"--print-to-pdf={pdf_path}",
            html_path
        ]
        try:
            subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            with open(pdf_path, "rb") as f:
                return f.read()
        except Exception as e:
            print(f"[Export PDF] Chrome headless error: {e}", file=sys.stderr)
            return None

def _render_html_dashboard(df, df_e, df_rapp, enseigne_opts, categorie_opts, ov, meta):
    return render_template_string(_HTML_TEMPLATE_DASH, 
        df=df, df_e=df_e, df_rapp=df_rapp, 
        enseigne_opts=enseigne_opts, categorie_opts=categorie_opts,
        ov=ov, meta=meta, request=request)

def _render_html_print(df, df_e, df_rapp, enseigne_opts, categorie_opts, ov, meta):
    return render_template_string(_HTML_TEMPLATE_PRINT, 
        df=df, df_e=df_e, df_rapp=df_rapp,
        enseigne_opts=enseigne_opts, categorie_opts=categorie_opts,
        ov=ov, meta=meta, request=request)

@app.get("/kpis/overview")
def kpis_overview():
    start = request.args.get('start', '')
    end   = request.args.get('end', '')
    order = request.args.get('order', 'desc')
    enseigne_sel  = (request.args.get("enseigne", "") or "").strip()
    categorie_sel = (request.args.get("categorie", "") or "").strip()
    sort_r        = (request.args.get("sort_r", "date_desc") or "date_desc").strip()

    df  = _df_overview(start, end, order)
    df_e = _df_enseignes(start, end)
    enseigne_opts = sorted([e for e in df_e["enseigne"].dropna().unique().tolist() if str(e).strip() != ""])
    if enseigne_sel:
        df_e = df_e[df_e["enseigne"].str.casefold() == enseigne_sel.casefold()]
    df_rapp, categorie_opts, categorie_sel = _df_rappels(start, end, enseigne_sel, categorie_sel, sort_r)

    ov = _tiles_from_excel() or _tiles_fallback()

    return _render_html_dashboard(df, df_e, df_rapp, enseigne_opts, categorie_opts, ov, meta_site())

@app.get("/kpis/export/pdf")
def export_pdf():
    start = request.args.get('start', '')
    end   = request.args.get('end', '')
    order = request.args.get('order', 'desc')
    enseigne_sel  = (request.args.get("enseigne", "") or "").strip()
    categorie_sel = (request.args.get("categorie", "") or "").strip()
    sort_r        = (request.args.get("sort_r", "date_desc") or "date_desc").strip()

    df  = _df_overview(start, end, order)
    df_e = _df_enseignes(start, end)
    enseigne_opts = sorted([e for e in df_e["enseigne"].dropna().unique().tolist() if str(e).strip() != ""])
    if enseigne_sel:
        df_e = df_e[df_e["enseigne"].str.casefold() == enseigne_sel.casefold()]
    df_rapp, categorie_opts, categorie_sel = _df_rappels(start, end, enseigne_sel, categorie_sel, sort_r)

    ov = _tiles_from_excel() or _tiles_fallback()
    meta = meta_site()

    printable_html = _render_html_print(df, df_e, df_rapp, enseigne_opts, categorie_opts, ov, meta)

    pdf_bytes = _html_to_pdf_with_chrome(printable_html)
    if not pdf_bytes:
        msg = """<!doctype html><meta charset='utf-8'>
        <title>AlerteProduit Dashboard</title>
        <link href='https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css' rel='stylesheet'>
        <div class='container py-4'>
          <div class='alert alert-warning'>
            <b>Export PDF indisponible</b> : Chrome/Edge/Brave non détecté.<br>
            Installe l'un de ces navigateurs puis relance l'export.
          </div>
          <a class='btn btn-secondary' href='{}' target='_self'>← Retour au dashboard</a>
        </div>""".format(url_for("kpis_overview"))
        return Response(msg, mimetype="text/html")

    filename = f"AP_Dashboard_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={
            "Content-Disposition": f"attachment; filename={filename}",
            "Content-Type": "application/pdf"
        }
    )

_HTML_BASE_CSS = """
:root { --ap-red:#e10600; --ap-blue:#0b2d69; --ap-blue-dark:#0a2647; }
body{background:#f6f7fb;padding:18px;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif}
.brandbar{display:flex;align-items:center;gap:10px;margin-bottom:10px}
.brand{font-weight:900;font-size:1.6rem;color:var(--ap-red)} .brand b{color:var(--ap-blue)}
.pillbar{background:#fff;border-radius:14px;box-shadow:0 6px 20px rgba(0,0,0,.06);
    padding:8px 12px;display:flex;align-items:center;gap:12px;flex-wrap:wrap;border:1px solid rgba(0,0,0,.05)}
.pillbar .meta{ margin-left:auto; white-space:nowrap; font-size:.85rem; }
.dot{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:8px;vertical-align:middle;box-shadow:0 0 0 2px #fff inset}
.dot-green{background:#16a34a}
.kpi-card{border:0;border-radius:18px;box-shadow:0 8px 24px rgba(0,0,0,.08);background:linear-gradient(135deg, #fff 0%, #f8f9fa 100%);height:100%;transition:transform .2s,box-shadow .2s}
.kpi-card:hover{transform:translateY(-2px);box-shadow:0 12px 32px rgba(0,0,0,.12)}
.kpi-title{font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:#6b7280;margin-bottom:6px;font-weight:600}
.kpi-value{font-size:28px;font-weight:800;color:var(--ap-blue-dark);line-height:1}
.section-title{color:var(--ap-blue);font-weight:800}
.card{border-radius:16px;box-shadow:0 10px 28px rgba(2,6,23,.06);border:0}
table.table-sm th,table.table-sm td{padding:.55rem .7rem; vertical-align: middle; }
.tabnums{ font-variant-numeric: tabular-nums; }
thead th{background:linear-gradient(135deg, var(--ap-blue) 0%, var(--ap-blue-dark) 100%);color:#fff !important;font-weight:600;border:0;text-shadow:0 1px 2px rgba(0,0,0,0.2)}
.table-striped tbody tr:nth-of-type(odd){background-color:rgba(11,45,105,.02)}
table thead th{color:#fff !important}
@media print { body{ background:#fff; } }
"""

_AP_LOGO_SVG = """<svg width="180" height="28" viewBox="0 0 300 46" xmlns="http://www.w3.org/2000/svg">
  <text x="0" y="22" font-family="Arial Black, Arial" font-size="22" fill="#e10600">Alerte</text>
  <text x="88" y="22" font-family="Arial Black, Arial" font-size="22" fill="#0b2d69">Produit</text>
</svg>"""

_HTML_TEMPLATE_DASH = """<!doctype html><html><head>
  <meta charset='utf-8'>
  <meta name='viewport' content='width=device-width, initial-scale=1'>
  <title>AlerteProduit Dashboard</title>
  <link href='https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css' rel='stylesheet'>
  <style>""" + _HTML_BASE_CSS + """
  .nav-tabs{border-bottom:2px solid #e5e7eb}
  .nav-tabs .nav-link{border:0;color:#6b7280;font-weight:600;padding:12px 24px;transition:all .2s;border-radius:8px 8px 0 0}
  .nav-tabs .nav-link:hover{color:var(--ap-blue);background:#f3f4f6}
  .nav-tabs .nav-link.active{color:var(--ap-red);background:#fff;border-bottom:3px solid var(--ap-red);margin-bottom:-2px}
  .tab-content{background:#fff;border-radius:0 0 16px 16px;box-shadow:0 10px 28px rgba(2,6,23,.06)}
  .btn-primary{background:var(--ap-red);border-color:var(--ap-red)}
  .btn-primary:hover{background:#c00500;border-color:#c00500}
  .btn-outline-secondary:hover{background:var(--ap-blue);border-color:var(--ap-blue);color:#fff}
  </style>
</head><body>

  <div class='brandbar'>
    <span class='brand brand-text'><span class='ap-red'>Alerte</span><span class='ap-blue' style='margin-left:4px;'>Produit</span><span class='ap-dash' style='margin-left:6px;font-weight:700;'>Dashboard</span></span>
    <div class="ms-auto">
      <a class='btn btn-sm btn-primary' id='btn-export' href='{{ url_for("export_pdf") }}' target='_blank' rel='noopener'>Exporter en PDF</a>
</div>
  </div>

  <div class='pillbar mb-3'>
    <span class='me-2'><span class='dot dot-green'></span><span>RAPPELCONSO</span></span>
    <span><span class='dot dot-green'></span><span>WATCHER INTELLIGENT</span></span>
    <span class='me-3'><strong style='color:var(--ap-red);font-size:1.1em'>{{ meta.rappels_today }}</strong> rappel{% if meta.rappels_today > 1 %}s{% endif %} conso du jour</span>
    <span class='meta text-muted'>
      Dernière mise à jour : {{ meta.last_update }} {{ meta.last_update_time }}
    </span>
  </div>

  <div class='row row-cols-2 row-cols-md-5 g-3 mb-3'>
    <div class='col'><div class='kpi-card p-3 h-100'><div class='kpi-title'>Fichiers reçus (jour)</div><div class='kpi-value'>{{ ov.fichiers_recus }}</div></div></div>
    <div class='col'><div class='kpi-card p-3 h-100'><div class='kpi-title'>Rappels traités (jour)</div><div class='kpi-value'>{{ ov.rappels_traitees }}</div></div></div>
    <div class='col'><div class='kpi-card p-3 h-100'><div class='kpi-title'>Clients concernés (jour)</div><div class='kpi-value'>{{ ov.clients_concernes }}</div></div></div>
    <div class='col'><div class='kpi-card p-3 h-100'><div class='kpi-title'>SMS envoyés (jour)</div><div class='kpi-value'>{{ ov.sms_envoyes }}</div></div></div>
    <div class='col'><div class='kpi-card p-3 h-100'><div class='kpi-title'>Clics (jour)</div><div class='kpi-value'>{{ ov.clics }}</div></div></div>
  </div>

  <ul class="nav nav-tabs mb-0" role="tablist">
    <li class="nav-item" role="presentation">
      <button class="nav-link active" data-bs-toggle="tab" data-bs-target="#tab-generale" type="button">Vue générale</button>
    </li>
    <li class="nav-item" role="presentation">
      <button class="nav-link" data-bs-toggle="tab" data-bs-target="#tab-enseigne" type="button">Vue par enseigne</button>
    </li>
    <li class="nav-item" role="presentation">
      <button class="nav-link" data-bs-toggle="tab" data-bs-target="#tab-rappels" type="button">Vue par rappel</button>
    </li>
  </ul>

  <div class="tab-content p-4">
    <div class="tab-pane fade show active" id="tab-generale">
      <div class='d-flex justify-content-between align-items-end flex-wrap mb-3'>
        <h4 class='section-title m-0'>Vue générale</h4>
        <form class='d-flex gap-2 align-items-end' method='get'>
          <input type='hidden' name='enseigne' value='{{ request.args.get("enseigne",\"") }}'>
          <input type='hidden' name='categorie' value='{{ request.args.get("categorie",\"") }}'>
          <input type='hidden' name='sort_r' value='{{ request.args.get("sort_r","date_desc") }}'>
          <div>
            <label class='form-label small mb-1 d-block'>Du</label>
            <input type='date' class='form-control form-control-sm' name='start' value='{{ request.args.get("start",\"") }}'>
          </div>
          <div>
            <label class='form-label small mb-1 d-block'>Au</label>
            <input type='date' class='form-control form-control-sm' name='end' value='{{ request.args.get("end",\"") }}'>
          </div>
          <div>
            <label class='form-label small mb-1 d-block'>Tri</label>
            <select class='form-select form-select-sm' name='order'>
              <option value='desc' {% if request.args.get("order","desc")=="desc" %}selected{% endif %}>Date ↓</option>
              <option value='asc'  {% if request.args.get("order")=="asc" %}selected{% endif %}>Date ↑</option>
            </select>
          </div>
          <button type='submit' class='btn btn-sm btn-primary'>Filtrer</button>
          <a class='btn btn-outline-secondary btn-sm' href='{{ url_for("kpis_overview") }}'>Réinitialiser</a>
        </form>
      </div>

      <div class='table-responsive'>
        <table class='table table-sm table-striped'>
          <thead><tr>
            <th>Date</th>
            <th class='tabnums'>Fichiers reçus</th>
            <th class='tabnums'>Rappels</th>
            <th class='tabnums'>Clients</th>
            <th class='tabnums'>SMS</th>
            <th class='tabnums'>Clics</th>
            <th class='tabnums'>Désinscriptions</th>
          </tr></thead>
          <tbody>
{% if df is not none and not df.empty %}
  {% for i,row in df.iterrows() %}
    <tr>
      <td>{{ row.Date }}</td>
      <td class='tabnums'>{{ (row.fichiers_recus or 0)|int }}</td>
      <td class='tabnums'>{{ (row.rappels_traitees or 0)|int }}</td>
      <td class='tabnums'>{{ (row.clients_concernes or 0)|int }}</td>
      <td class='tabnums'>{{ (row.sms_envoyes or 0)|int }}</td>
      <td class='tabnums'>{{ (row.clics or 0)|int }}</td>
      <td class='tabnums'>{{ (row.desinscriptions or 0)|int }}</td>
    </tr>
  {% endfor %}
{% else %}
  <tr><td colspan="7" class="text-muted">Aucune donnée pour cette période.</td></tr>
{% endif %}
          </tbody>
        </table>
      </div>
    </div>

    <div class="tab-pane fade" id="tab-enseigne">
      <h4 class="section-title mb-3">Vue par enseigne</h4>
      <form class="row g-2 align-items-end mb-3" method="get">
        <input type="hidden" name="start" value="{{ request.args.get('start','') }}">
        <input type="hidden" name="end"   value="{{ request.args.get('end','') }}">
        <input type="hidden" name="order" value="{{ request.args.get('order','desc') }}">
        <input type="hidden" name="categorie" value="{{ request.args.get('categorie','') }}">
        <input type="hidden" name="sort_r" value="{{ request.args.get('sort_r','date_desc') }}">
        <div class="col-auto">
          <label class="form-label small mb-1">Enseigne</label>
          <select class="form-select form-select-sm" name="enseigne">
            <option value="">Toutes</option>
            {% for e in enseigne_opts %}
              <option value="{{e}}" {% if request.args.get('enseigne','')==e %}selected{% endif %}>{{e}}</option>
            {% endfor %}
          </select>
        </div>
        <button type="submit" class="btn btn-sm btn-primary col-auto">Filtrer</button>
        <a class="btn btn-outline-secondary btn-sm col-auto" href="{{ url_for('kpis_overview') }}">Réinitialiser</a>
      </form>

      <div class="table-responsive">
        <table class="table table-sm table-striped">
          <thead>
            <tr>
              <th>Enseigne</th>
              <th class="tabnums">Fichiers reçus</th>
              <th class="tabnums">Rappels</th>
              <th class="tabnums">Clients</th>
              <th class="tabnums">SMS</th>
              <th class="tabnums">Clics</th>
              <th class="tabnums">Désinscriptions</th>
              <th>Dernier fichier</th>
            </tr>
          </thead>
          <tbody>
            {% if df_e is not none and not df_e.empty %}
              {% for i,row in df_e.iterrows() %}
                <tr>
                  <td>{{ row.enseigne }}</td>
                  <td class="tabnums">{{ (row.fichiers_recus or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_rappels   or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_conso     or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_sms       or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_clics     or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_unsub     or 0)|int }}</td>
                  <td>{{ row.get('dernier_fichier', '') }}</td>
                </tr>
              {% endfor %}
            {% else %}
              <tr><td colspan="8" class="text-muted">Aucune donnée par enseigne pour la période sélectionnée.</td></tr>
            {% endif %}
          </tbody>
        </table>
      </div>
    </div>

    <div class="tab-pane fade" id="tab-rappels">
      <h4 class="section-title mb-3">Vue par rappel</h4>
      <form class="row g-2 align-items-end mb-3" method="get">
        <input type="hidden" name="start"    value="{{ request.args.get('start','') }}">
        <input type="hidden" name="end"      value="{{ request.args.get('end','') }}">
        <input type="hidden" name="order"    value="{{ request.args.get('order','desc') }}">
        <input type="hidden" name="enseigne" value="{{ request.args.get('enseigne','') }}">
        <div class="col-auto">
          <label class="form-label small mb-1">Catégorie</label>
          <select class="form-select form-select-sm" name="categorie">
            <option value="">— Toutes —</option>
            {% for c in categorie_opts %}
              <option value="{{c}}" {% if request.args.get('categorie','')==c %}selected{% endif %}>{{c}}</option>
            {% endfor %}
          </select>
        </div>
        <div class="col-auto">
          <label class="form-label small mb-1">Trier par</label>
          <select class="form-select form-select-sm" name="sort_r">
            <option value="date_desc" {% if request.args.get('sort_r','date_desc')=='date_desc' %}selected{% endif %}>Dernier ↓</option>
            <option value="date_asc"  {% if request.args.get('sort_r')=='date_asc' %}selected{% endif %}>Dernier ↑</option>
            <option value="id_asc"    {% if request.args.get('sort_r')=='id_asc' %}selected{% endif %}>Rappel A→Z</option>
            <option value="id_desc"   {% if request.args.get('sort_r')=='id_desc' %}selected{% endif %}>Rappel Z→A</option>
          </select>
        </div>
        <button type="submit" class="btn btn-sm btn-primary col-auto">Filtrer</button>
        <a class="btn btn-outline-secondary btn-sm col-auto" href="{{ url_for('kpis_overview') }}">Réinitialiser</a>
      </form>

      <div class="table-responsive">
        <table class="table table-sm table-striped">
          <thead>
            <tr>
              <th>Rappel</th>
              <th>Catégorie</th>
              <th>Enseignes concernées</th>
              <th class="tabnums">Consommateurs</th>
              <th class="tabnums">SMS</th>
              <th class="tabnums">Clics</th>
              <th class="tabnums">Désinscriptions</th>
              <th>Dernier</th>
            </tr>
          </thead>
          <tbody>
            {% if df_rapp is not none and not df_rapp.empty %}
              {% for i,row in df_rapp.iterrows() %}
                <tr>
                  <td>{{ row.rappel_id }}</td>
                  <td>{{ row.categorie }}</td>
                  <td>{{ row.enseignes }} {% if row.nb_enseignes %}<span class="text-muted">({{ (row.nb_enseignes or 0)|int }})</span>{% endif %}</td>
                  <td class="tabnums">{{ (row.nb_conso or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_sms  or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_clics or 0)|int }}</td>
                  <td class="tabnums">{{ (row.nb_unsub or 0)|int }}</td>
                  <td>{{ row.dernier }}</td>
                </tr>
              {% endfor %}
            {% else %}
              <tr><td colspan="8" class="text-muted">Aucun rappel trouvé pour les filtres actifs.</td></tr>
            {% endif %}
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
  <script>
    document.getElementById('btn-export').addEventListener('click', function(){
      const params = new URLSearchParams(window.location.search);
      const url = new URL('{{ url_for("export_pdf") }}', window.location.origin);
      url.search = params.toString();
      window.open(url.toString(), '_blank', 'noopener');
    });
  </script>
</body></html>"""

_HTML_TEMPLATE_PRINT = """<!doctype html><html><head>
  <meta charset='utf-8'>
  <meta name='viewport' content='width=device-width, initial-scale=1'>
  <title>AlerteProduit Dashboard</title>
  <link href='https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css' rel='stylesheet'>
  <style>""" + _HTML_BASE_CSS + """
  body{ background:#fff; padding:24px; }
  @page { margin: 20mm; }
  header.print-header { position: fixed; top: -10mm; left: 0; right: 0; height: 10mm; }
  footer.print-footer { position: fixed; bottom: -10mm; left: 0; right: 0; height: 10mm; font-size: 11px; color:#6b7280; }
  footer.print-footer .pagenum:after { content: counter(page); }
  footer.print-footer .pagecount:after { content: counter(pages); }
  .header{ display:flex; align-items:center; gap:12px; margin-bottom:10px; }
  .filters{ font-size:.9rem; color:#374151; margin:16px 0 16px; }
  .page-break{ page-break-before: always; }
  h2{ color:var(--ap-blue); font-weight:800; margin:18px 0 12px; }
  .caption{ color:#6b7280; font-size:.9rem; }
  </style>
</head><body>
  <header class="print-header">
    <div style="display:flex;align-items:center;gap:12px;">
      """ + _AP_LOGO_SVG + """
      <div style="margin-left:auto;color:#6b7280;font-size:11px;">Généré le {{ meta.last_update }} {{ meta.last_update_time }}</div>
    </div>
  </header>
  <footer class="print-footer">
    <div style="display:flex;align-items:center;gap:12px;">
      <span>AlerteProduit — Export</span>
      <span style="margin-left:auto;">Page <span class="pagenum"></span>/<span class="pagecount"></span></span>
    </div>
  </footer>

  <div class="filters">
    <b>Périmètre :</b>
    {% set s = request.args.get('start','') %}{% set e = request.args.get('end','') %}
    {% if s or e %}Du {{ s or '—' }} au {{ e or '—' }} • {% endif %}
    {% set ens = request.args.get('enseigne','') %}{% set cat = request.args.get('categorie','') %}
    Enseigne : {{ ens or 'Toutes' }} • Catégorie : {{ cat or 'Toutes' }} • Tri rappels : {{ request.args.get('sort_r','date_desc') }}
  </div>

  <h2>Vue générale</h2>
  <div class='table-responsive'>
    <table class='table table-sm table-striped'>
      <thead><tr>
        <th>Date</th>
        <th class='tabnums'>Fichiers reçus</th>
        <th class='tabnums'>Rappels</th>
        <th class='tabnums'>Clients</th>
        <th class='tabnums'>SMS</th>
        <th class='tabnums'>Clics</th>
        <th class='tabnums'>Désinscriptions</th>
      </tr></thead>
      <tbody>
{% if df is not none and not df.empty %}
  {% for i,row in df.iterrows() %}
    <tr>
      <td>{{ row.Date }}</td>
      <td class='tabnums'>{{ (row.fichiers_recus or 0)|int }}</td>
      <td class='tabnums'>{{ (row.rappels_traitees or 0)|int }}</td>
      <td class='tabnums'>{{ (row.clients_concernes or 0)|int }}</td>
      <td class='tabnums'>{{ (row.sms_envoyes or 0)|int }}</td>
      <td class='tabnums'>{{ (row.clics or 0)|int }}</td>
      <td class='tabnums'>{{ (row.desinscriptions or 0)|int }}</td>
    </tr>
  {% endfor %}
{% else %}
  <tr><td colspan="7" class="text-muted">Aucune donnée pour cette période.</td></tr>
{% endif %}
      </tbody>
    </table>
  </div>

  <div class="page-break"></div>
  <h2>Vue par enseigne</h2>
  <div class="table-responsive">
    <table class="table table-sm table-striped">
      <thead>
        <tr>
          <th>Enseigne</th>
          <th class="tabnums">Fichiers reçus</th>
          <th class="tabnums">Rappels</th>
          <th class="tabnums">Clients</th>
          <th class="tabnums">SMS</th>
          <th class="tabnums">Clics</th>
          <th class="tabnums">Désinscriptions</th>
          <th>Dernier fichier</th>
        </tr>
      </thead>
      <tbody>
        {% if df_e is not none and not df_e.empty %}
          {% for i,row in df_e.iterrows() %}
            <tr>
              <td>{{ row.enseigne }}</td>
              <td class="tabnums">{{ (row.fichiers_recus or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_rappels   or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_conso     or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_sms       or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_clics     or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_unsub     or 0)|int }}</td>
              <td>{{ row.get('dernier_fichier', '') }}</td>
            </tr>
          {% endfor %}
        {% else %}
          <tr><td colspan="8" class="text-muted">Aucune donnée par enseigne pour la période sélectionnée.</td></tr>
        {% endif %}
      </tbody>
    </table>
  </div>

  <div class="page-break"></div>
  <h2>Vue par rappel</h2>
  <div class="caption">Tri : {{ request.args.get('sort_r','date_desc') }} — Catégorie : {{ request.args.get('categorie','') or 'Toutes' }}</div>
  <div class="table-responsive">
    <table class="table table-sm table-striped">
      <thead>
        <tr>
          <th>Rappel</th>
          <th>Catégorie</th>
          <th>Enseignes concernées</th>
          <th class="tabnums">Consommateurs</th>
          <th class="tabnums">SMS</th>
          <th class="tabnums">Clics</th>
          <th class="tabnums">Désinscriptions</th>
          <th>Dernier</th>
        </tr>
      </thead>
      <tbody>
        {% if df_rapp is not none and not df_rapp.empty %}
          {% for i,row in df_rapp.iterrows() %}
            <tr>
              <td>{{ row.rappel_id }}</td>
              <td>{{ row.categorie }}</td>
              <td>{{ row.enseignes }} {% if row.nb_enseignes %}<span class="text-muted">({{ (row.nb_enseignes or 0)|int }})</span>{% endif %}</td>
              <td class="tabnums">{{ (row.nb_conso or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_sms  or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_clics or 0)|int }}</td>
              <td class="tabnums">{{ (row.nb_unsub or 0)|int }}</td>
              <td>{{ row.dernier }}</td>
            </tr>
          {% endfor %}
        {% else %}
          <tr><td colspan="8" class="text-muted">Aucun rappel trouvé pour les filtres actifs.</td></tr>
        {% endif %}
      </tbody>
    </table>
  </div>

</body></html>"""

if __name__ == "__main__":
    excel_path = _excel_path()
    if excel_path.exists():
        print(f"✅ Fichier Excel détecté : {excel_path}")
    else:
        print(f"⚠️  Fichier Excel absent : {excel_path}")
        print("   Le dashboard utilisera les fichiers CSV de logs/")
    app.run(host="0.0.0.0", port=8083)


# ====== SAFE EXPORT SWITCH ======
import os as _os
AP_EXPORT_ENABLED = (_os.environ.get("AP_EXPORT_ENABLED", "0") == "1")

from flask import redirect as _redirect, url_for as _url_for, request as _request

@app.before_request
def _block_auto_export_when_disabled():
    # Si quelqu'un tombe sur /kpis/export/pdf et que l’export n’est pas activé,
    # on renvoie vers la vue /kpis/overview (plus d’export auto, plus de page blanche).
    if _request.path.startswith("/kpis/export/pdf") and not AP_EXPORT_ENABLED:
        return _redirect(_url_for("kpis_overview", __msg="export_off"))
# ====== END SAFE EXPORT SWITCH ======
