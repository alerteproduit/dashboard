#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Export snapshot Excel v2.5 — enrichit les catégories manquantes depuis l'API RappelConso

Feuilles écrites (exactes) :
  - Vue_generale : Date | Fichiers reçus | Rappels | Clients | SMS | Clics | Désinscriptions
  - Rappels      : Rappel | Catégorie | Enseignes concernées | Consommateurs | SMS | Clics | Désinscriptions | Dernier
  - Enseignes    : Enseigne | Fichiers reçus | Rappels | Clients | SMS | Clics | Désinscriptions | Dernier fichier
"""
from __future__ import annotations

import argparse
import shutil
from datetime import datetime
from pathlib import Path
import time

import pandas as pd

# -------------------------------
# Lecture / parsing utilitaires
# -------------------------------

DATE_CANDS = ["date","day","jour","timestamp","created_at","sent_at","clicked_at","ts","when","horodatage"]


def _read_csv(p: Path) -> pd.DataFrame:
    """Robuste lecture CSV (UTF-8, ;, latin1). Colonnes → minuscules/strip."""
    if not p.exists():
        return pd.DataFrame()
    for kwargs in ({}, {"sep":";"}, {"encoding":"latin1"}, {"sep":";", "encoding":"latin1"}):
        try:
            df = pd.read_csv(p, **kwargs)
            df.columns = [str(c).strip().lower() for c in df.columns]
            return df
        except Exception:
            continue
    return pd.DataFrame()


def _date_series(df: pd.DataFrame) -> pd.Series:
    """Trouve une colonne date dans DATE_CANDS et renvoie une série de dates (YYYY-MM-DD)."""
    if df.empty:
        return pd.Series([], dtype="string")
    for c in df.columns:
        if c in DATE_CANDS:
            try:
                ser = pd.to_datetime(df[c], errors="coerce", utc=True).dt.date.astype("string")
            except Exception:
                ser = pd.to_datetime(df[c], errors="coerce").dt.date.astype("string")
            return ser
    return pd.Series([None] * len(df), dtype="string")


def _fiche_id_from_url_series(s: pd.Series) -> pd.Series:
    """Extrait l'id de fiche depuis une URL rappel.conso (…/fiche-rappel/<ID>[...])."""
    return s.astype(str).str.extract(r'/fiche-rappel/(\d+)')[0]


# -------------------------------
# Enrichissement via API RappelConso
# -------------------------------

API_BASE = "https://data.economie.gouv.fr/api/explore/v2.1/catalog/datasets/rappelconso0/records"

def _lookup_category_batch(ids: list[str]) -> dict[str, dict]:
    """
    Pour une liste d'identifiants de fiche (ex. '20407'), récupère:
      - categorie_de_produit (catégorie)
      - titre_de_la_fiche (titre)
    Retourne un dict: { fiche_id: {"categorie": str|None, "titre": str|None} }
    """
    import requests
    out = {}
    # l'API limite les requêtes ; on boucle id par id (simple et robuste), avec timeout court
    for fid in ids:
        if not fid or pd.isna(fid):
            continue
        if fid in out:
            continue
        try:
            # where=identifiant_de_la_fiche="<fid>"
            params = {
                "limit": 1,
                "where": f'identifiant_de_la_fiche="{fid}"'
            }
            r = requests.get(API_BASE, params=params, timeout=8)
            if r.ok:
                data = r.json()
                recs = data.get("results") or data.get("records") or []
                if recs:
                    rec = recs[0]
                    # Les clés sont souvent en minuscules avec underscores
                    cat = None
                    titre = None
                    # On tente plusieurs variantes usuelles
                    for k in rec.keys():
                        lk = k.lower()
                        if "catégorie" in lk or "categorie" in lk:
                            # souvent "catégorie_de_produit" ou "categorie_de_produit"
                            if ("produit" in lk) or ("prod" in lk):
                                cat = rec.get(k)
                        if ("titre" in lk) and ("fiche" in lk):
                            titre = rec.get(k)
                    out[fid] = {"categorie": cat, "titre": titre}
                else:
                    out[fid] = {"categorie": None, "titre": None}
            else:
                out[fid] = {"categorie": None, "titre": None}
        except Exception:
            out[fid] = {"categorie": None, "titre": None}
        # mini-pauses pour éviter tout rate-limit agressif
        time.sleep(0.05)
    return out


# -------------------------------
# Construction des 3 feuilles
# -------------------------------

def _log_missing_sources(paths: list[Path]):
    """Affiche dans la console les sources attendues et leur état (présent/absent)."""
    for p in paths:
        state = "OK" if p.exists() else "ABSENT"
        print(f"  - {p}: {state}")


def build(project_root: Path):
    pr = project_root.resolve()
    logs = pr / "web_flask" / "logs"
    root_logs = pr / "logs"

    _log_missing_sources([
        logs / "fichiers_recus.csv",
        logs / "sms_sent_ledger.csv",
        logs / "clics_clients.csv",
        root_logs / "alertes_a_envoyer.csv",
        root_logs / "rappels.csv",
    ])

    fichiers = _read_csv(logs / "fichiers_recus.csv")
    sms      = _read_csv(logs / "sms_sent_ledger.csv")
    clics    = _read_csv(logs / "clics_clients.csv")
    alertes  = _read_csv(root_logs / "alertes_a_envoyer.csv")
    rapp     = _read_csv(root_logs / "rappels.csv")  # peut contenir produit/secteur/date/url/source

    # dates normalisées
    if not fichiers.empty: fichiers["__date__"] = _date_series(fichiers)
    if not sms.empty:      sms["__date__"]      = _date_series(sms)
    if not clics.empty:    clics["__date__"]    = _date_series(clics)
    if not alertes.empty:  alertes["__date__"]  = _date_series(alertes)

    # Normalisation fiche_id
    # sms
    if "fiche_id" in sms.columns:
        sms["fiche_id"] = sms["fiche_id"].astype(str)
    elif "url" in sms.columns:
        sms["fiche_id"] = _fiche_id_from_url_series(sms["url"])
    else:
        sms["fiche_id"] = None

    # clics
    if "fiche_id" not in clics.columns:
        if "url" in clics.columns:
            clics["fiche_id"] = _fiche_id_from_url_series(clics["url"])
        else:
            clics["fiche_id"] = None

    # alertes
    if not alertes.empty:
        cl = next((c for c in ("client_id","id_client","idclient","client") if c in alertes.columns), None)
        if cl:
            alertes["__client_id__"] = alertes[cl].astype(str)
        else:
            alertes["__client_id__"] = alertes.get("telephone", "").astype(str)
        if "fiche_id" in alertes.columns:
            alertes["fiche_id"] = alertes["fiche_id"].astype(str)
        elif "url" in alertes.columns:
            alertes["fiche_id"] = _fiche_id_from_url_series(alertes["url"])
        elif "rappel_idx" in alertes.columns:
            alertes["fiche_id"] = alertes["rappel_idx"].astype(str)
        else:
            alertes["fiche_id"] = None

    # -----------------------
    # Vue générale
    # -----------------------
    def per_date_count(df):
        if df.empty or "__date__" not in df.columns:
            return pd.Series(dtype=int)
        d = df.dropna(subset=["__date__"])
        if d.empty:
            return pd.Series(dtype=int)
        return d.groupby("__date__").size().astype(int)

    rows = []
    f_j = per_date_count(fichiers)
    s_j = per_date_count(sms)
    c_j = per_date_count(clics)

    # clients uniques par jour
    clients_j = pd.Series(dtype=int)
    if not alertes.empty and "__date__" in alertes.columns:
        a = alertes.dropna(subset=["__date__"])
        if not a.empty:
            clients_j = a.groupby("__date__")["__client_id__"].nunique().astype(int)
    if clients_j.empty and "telephone" in sms.columns:
        ss = sms.dropna(subset=["__date__"])
        if not ss.empty:
            clients_j = ss.groupby("__date__")["telephone"].nunique().astype(int)

    # nb de rappels traités par jour (union par fiche_id)
    parts = []
    if "fiche_id" in alertes.columns and not alertes.empty:
        a = alertes.dropna(subset=["__date__","fiche_id"])
        if not a.empty: parts.append(a.groupby("__date__")["fiche_id"].nunique())
    if "fiche_id" in sms.columns and not sms.empty:
        s = sms.dropna(subset=["__date__","fiche_id"])
        if not s.empty: parts.append(s.groupby("__date__")["fiche_id"].nunique())
    if "fiche_id" in clics.columns and not clics.empty:
        cc = clics.dropna(subset=["__date__","fiche_id"])
        if not cc.empty: parts.append(cc.groupby("__date__")["fiche_id"].nunique())
    rapp_j = pd.Series(dtype=int)
    if parts:
        union = pd.concat(parts, axis=1).fillna(0).astype(int)
        rapp_j = union.max(axis=1).astype(int)

    dates = sorted(set(f_j.index)|set(s_j.index)|set(c_j.index)|set(clients_j.index)|set(rapp_j.index))
    for d in dates:
        rows.append({
            "Date": d,
            "Fichiers reçus": int(f_j.get(d,0)),
            "Rappels": int(rapp_j.get(d,0)),
            "Clients": int(clients_j.get(d,0)),
            "SMS": int(s_j.get(d,0)),
            "Clics": int(c_j.get(d,0)),
            "Désinscriptions": 0
        })
    df_vg = pd.DataFrame(rows, columns=["Date","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions"])

    # -----------------------
    # Vue par rappel (Rappels)
    # -----------------------
    vpr = pd.DataFrame(columns=["Rappel","Catégorie","Enseignes concernées","Consommateurs","SMS","Clics","Désinscriptions","Dernier"])

    # agrégations (fiche_id, date)
    grp_clients = pd.DataFrame(columns=["fiche_id","__date__","Clients"])
    if not alertes.empty and "fiche_id" in alertes.columns and "__date__" in alertes.columns:
        a = alertes.dropna(subset=["fiche_id","__date__"])
        if not a.empty:
            grp_clients = a.groupby(["fiche_id","__date__"])["__client_id__"].nunique().reset_index(name="Clients")

    grp_sms = pd.DataFrame(columns=["fiche_id","__date__","SMS"])
    if not sms.empty and "fiche_id" in sms.columns and "__date__" in sms.columns:
        s = sms.dropna(subset=["fiche_id","__date__"])
        if not s.empty:
            grp_sms = s.groupby(["fiche_id","__date__"]).size().reset_index(name="SMS")

    grp_clics = pd.DataFrame(columns=["fiche_id","__date__","Clics"])
    if not clics.empty and "fiche_id" in clics.columns and "__date__" in clics.columns:
        cc = clics.dropna(subset=["fiche_id","__date__"])
        if not cc.empty:
            grp_clics = cc.groupby(["fiche_id","__date__"]).size().reset_index(name="Clics")

    v = None
    if not grp_clients.empty or not grp_sms.empty or not grp_clics.empty:
        v = pd.merge(grp_clients, grp_sms, on=["fiche_id","__date__"], how="outer")
        v = pd.merge(v, grp_clics, on=["fiche_id","__date__"], how="outer")
        v["Clients"] = pd.to_numeric(v["Clients"], errors="coerce").fillna(0).astype(int)
        v["SMS"]     = pd.to_numeric(v["SMS"], errors="coerce").fillna(v["Clients"]).astype(int)
        v["Clics"]   = pd.to_numeric(v["Clics"], errors="coerce").fillna(0).astype(int)
        v["Dernier"] = v["__date__"].astype(str)

        # --------------------
        # Enrichir libellé & catégorie
        # --------------------
        lib = v["fiche_id"].astype(str)
        cat = pd.Series([""]*len(v), dtype="string")

        # 1) Depuis logs/rappels.csv si dispo
        if not (rapp is None or rapp.empty):
            rr = rapp.copy()

            # fiche_id à partir d'URL si besoin
            if "fiche_id" not in rr.columns:
                if "identifiant de la fiche" in rr.columns:
                    rr["fiche_id"] = rr["identifiant de la fiche"].astype(str)
                elif "url" in rr.columns:
                    rr["fiche_id"] = _fiche_id_from_url_series(rr["url"])
                elif "lien vers la fiche rappel" in rr.columns:
                    rr["fiche_id"] = _fiche_id_from_url_series(rr["lien vers la fiche rappel"])
                else:
                    rr["fiche_id"] = None

            # produit / titre
            prod_col = None
            for c in rr.columns:
                cl = c.lower()
                if ("titre" in cl and "fiche" in cl) or ("produit" in cl and "nom" in cl) or cl == "produit":
                    prod_col = c
                    break
            if prod_col:
                v = v.merge(rr[["fiche_id", prod_col]].rename(columns={prod_col:"__prod__"}), on="fiche_id", how="left")
                lib = v["__prod__"].fillna(v["fiche_id"].astype(str)).astype("string")

            # catégorie: 'secteur' (si présent) ou 'catégorie de produit'
            cat_col = None
            for c in rr.columns:
                cl = c.lower()
                if cl == "secteur" or ("catégor" in cl) or ("categor" in cl):
                    cat_col = c
                    break
            if cat_col:
                v = v.merge(rr[["fiche_id", cat_col]].rename(columns={cat_col:"__cat__"}), on="fiche_id", how="left")
                cat = v["__cat__"].fillna("").astype("string")

        # 2) Si catégorie manquante → appel API par fiche_id
        missing_mask = (cat.isna()) | (cat.astype(str).str.strip() == "")
        missing_ids = sorted(set(v.loc[missing_mask, "fiche_id"].dropna().astype(str).tolist()))
        if missing_ids:
            try:
                api_map = _lookup_category_batch(missing_ids)
            except Exception:
                api_map = {}
            if api_map:
                # applique catégorie / titre si disponible
                fill_cat = []
                fill_tit = []
                for idx, row in v.iterrows():
                    fid = str(row.get("fiche_id", "") or "")
                    info = api_map.get(fid, {})
                    fill_cat.append(info.get("categorie"))
                    fill_tit.append(info.get("titre"))
                fill_cat = pd.Series(fill_cat, index=v.index, dtype="object")
                fill_tit = pd.Series(fill_tit, index=v.index, dtype="object")

                # ne remplacer que si vide
                cat = cat.mask(cat.astype(str).str.strip() == "", fill_cat).fillna(cat)
                lib = lib.mask(lib.astype(str).str.strip() == "", fill_tit).fillna(lib)

        # --------------------
        # Enseignes concernées (heuristique jour = même jour de dépôt fichier)
        # --------------------
        enseignes_map = {}
        if not fichiers.empty and "__date__" in fichiers.columns and "enseigne" in fichiers.columns:
            d = fichiers.dropna(subset=["__date__"])
            if not d.empty:
                d["__date__"] = d["__date__"].astype(str)
                for the_day, sub in d.groupby("__date__"):
                    ens_list = (
                        sub["enseigne"]
                        .astype(str)
                        .str.strip()
                    )
                    # on enlève les vides / "nan"
                    ens_list = [e for e in ens_list if e and e.lower() != "nan"]
                    enseignes_map[the_day] = sorted(set(ens_list))


        def pick_enseignes(day):
            return ", ".join(enseignes_map.get(str(day), []))

        vpr = pd.DataFrame({
            "Rappel": lib.astype(str),
            "Catégorie": cat.fillna("").astype(str),
            "Enseignes concernées": v["Dernier"].apply(pick_enseignes).astype("string"),
            "Consommateurs": v["Clients"].astype(int),
            "SMS": v["SMS"].astype(int),
            "Clics": v["Clics"].astype(int),
            "Désinscriptions": 0,
            "Dernier": v["Dernier"].astype(str),
        })

    # -----------------------
    # Vue par enseigne (Enseignes)
    # -----------------------
    vpe = pd.DataFrame(columns=["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"])
    if not fichiers.empty and "enseigne" in fichiers.columns:
        d = fichiers.dropna(subset=["__date__"])
        if not d.empty:
            last = d.groupby("enseigne")["__date__"].max().reset_index(name="Dernier fichier")
            cnt  = d.groupby("enseigne").size().reset_index(name="Fichiers reçus")
            vpe  = last.merge(cnt, on="enseigne", how="left")
            vpe["Rappels"]=0; vpe["Clients"]=0; vpe["SMS"]=0; vpe["Clics"]=0; vpe["Désinscriptions"]=0
            vpe.rename(columns={"enseigne":"Enseigne"}, inplace=True)
            vpe = vpe[["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"]]

    return df_vg, vpe, vpr


# -------------------------------
# Écriture Excel
# -------------------------------

def write_excel(df_vg: pd.DataFrame, vpe: pd.DataFrame, vpr: pd.DataFrame, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp   = out_dir / "_incoming" / "alerteproduit_data.tmp.xlsx"
    tmp.parent.mkdir(parents=True, exist_ok=True)
    final = out_dir / "alerteproduit_data.xlsx"

    with pd.ExcelWriter(tmp, engine="xlsxwriter") as w:
        df_vg.to_excel(w, index=False, sheet_name="Vue_generale")
        (vpe if not vpe.empty else pd.DataFrame(
            columns=["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"]
        )).to_excel(w, index=False, sheet_name="Enseignes")
        (vpr if not vpr.empty else pd.DataFrame(
            columns=["Rappel","Catégorie","Enseignes concernées","Consommateurs","SMS","Clics","Désinscriptions","Dernier"]
        )).to_excel(w, index=False, sheet_name="Rappels")
        for sheet in ["Vue_generale","Enseignes","Rappels"]:
            ws = w.sheets.get(sheet)
            if ws:
                try: ws.set_column(0, 20, 20)
                except Exception: pass

    arch = out_dir / "archive_snapshots"
    arch.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d")
    shutil.copyfile(tmp, arch / f"alerteproduit_data_{stamp}.xlsx")
    if final.exists(): final.unlink()
    tmp.rename(final)
    return final


# -------------------------------
# Main
# -------------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--project-root", required=False, default=None)
    ap.add_argument("--final-dir", required=False, default=None)
    args = ap.parse_args()

    project_root = Path(args.project_root).expanduser() if args.project_root else Path(__file__).resolve().parent
    out_dir      = Path(args.final_dir).expanduser() if args.final_dir else Path.home() / "Projects" / "alerteproduit_local" / "data"

    print("Sources attendues (présence des fichiers de workflow) :")
    vg, vpe, vpr = build(project_root)
    print(f"\nÉcriture de l'Excel vers : {out_dir}")
    final = write_excel(vg, vpe, vpr, out_dir)
    print(f"✅ Excel snapshot v2.5 écrit : {final}")


if __name__ == "__main__":
    main()
