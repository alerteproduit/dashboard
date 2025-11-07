
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Export snapshot Excel v2.3c — STRICT headers for the current dashboard
Feuilles écrites (exactes) :
  - Vue_generale : Date | Fichiers reçus | Rappels | Clients | SMS | Clics | Désinscriptions
  - Vue_par_rappel : Rappel | Catégorie | Enseignes concernées | Consommateurs | SMS | Clics | Désinscriptions | Dernier
  - Vue_par_enseigne : Enseigne | Fichiers reçus | Rappels | Clients | SMS | Clics | Désinscriptions | Dernier fichier
"""
from __future__ import annotations
import argparse, re, shutil
from datetime import datetime
from pathlib import Path
import pandas as pd

DATE_CANDS = ["date","day","jour","timestamp","created_at","sent_at","clicked_at","ts","when","horodatage"]

def _read_csv(p: Path) -> pd.DataFrame:
    if not p.exists(): return pd.DataFrame()
    for kwargs in ({}, {"sep":";"}, {"encoding":"latin1"}, {"sep":";", "encoding":"latin1"}):
        try:
            df = pd.read_csv(p, **kwargs)
            df.columns = [str(c).strip().lower() for c in df.columns]
            return df
        except Exception:
            continue
    return pd.DataFrame()

def _date_series(df: pd.DataFrame) -> pd.Series:
    if df.empty: return pd.Series([], dtype='string')
    for c in df.columns:
        if c in DATE_CANDS:
            try:
                return pd.to_datetime(df[c], errors="coerce", utc=True).dt.date.astype('string')
            except Exception:
                return pd.to_datetime(df[c], errors="coerce").dt.date.astype('string')
    return pd.Series([None]*len(df), dtype='string')

def _fiche_id_from_url(s: pd.Series) -> pd.Series:
    return s.astype(str).str.extract(r'/fiche-rappel/(\d+)')[0]

def build(project_root: Path):
    pr = project_root.resolve()
    logs = pr / "web_flask" / "logs"
    root_logs = pr / "logs"

    fichiers = _read_csv(logs / "fichiers_recus.csv")
    sms = _read_csv(logs / "sms_sent_ledger.csv")
    clics = _read_csv(logs / "clics_clients.csv")
    alertes = _read_csv(root_logs / "alertes_a_envoyer.csv")
    rapp = _read_csv(root_logs / "rappels.csv")

    if not fichiers.empty: fichiers["__date__"] = _date_series(fichiers)
    if not sms.empty: sms["__date__"] = _date_series(sms)
    if not clics.empty: clics["__date__"] = _date_series(clics)
    if not alertes.empty: alertes["__date__"] = _date_series(alertes)

    # sms: fiche_id
    if "fiche_id" in sms.columns:
        sms["fiche_id"] = sms["fiche_id"].astype(str)
    elif "url" in sms.columns:
        sms["fiche_id"] = _fiche_id_from_url(sms["url"])
    else:
        sms["fiche_id"] = None

    # clics: fiche_id
    if "fiche_id" not in clics.columns:
        if "url" in clics.columns:
            clics["fiche_id"] = _fiche_id_from_url(clics["url"])
        else:
            clics["fiche_id"] = None

    # alertes: client id + fiche id
    if not alertes.empty:
        cl = next((c for c in ("client_id","id_client","idclient","client") if c in alertes.columns), None)
        if cl:
            alertes["__client_id__"] = alertes[cl].astype(str)
        else:
            alertes["__client_id__"] = alertes.get("telephone","").astype(str)
        if "fiche_id" in alertes.columns:
            alertes["fiche_id"] = alertes["fiche_id"].astype(str)
        elif "url" in alertes.columns:
            alertes["fiche_id"] = _fiche_id_from_url(alertes["url"])
        elif "rappel_idx" in alertes.columns:
            alertes["fiche_id"] = alertes["rappel_idx"].astype(str)
        else:
            alertes["fiche_id"] = None

    # --- Vue_generale ---
    def per_date_count(df):
        if df.empty or "__date__" not in df.columns: return pd.Series(dtype=int)
        d = df.dropna(subset=["__date__"])
        if d.empty: return pd.Series(dtype=int)
        return d.groupby("__date__").size().astype(int)

    rows = []
    f_j = per_date_count(fichiers)
    s_j = per_date_count(sms)
    c_j = per_date_count(clics)

    clients_j = pd.Series(dtype=int)
    if not alertes.empty and "__date__" in alertes.columns:
        a = alertes.dropna(subset=["__date__"])
        if not a.empty:
            clients_j = a.groupby("__date__")["__client_id__"].nunique().astype(int)
    if clients_j.empty and "telephone" in sms.columns:
        ss = sms.dropna(subset=["__date__"])
        if not ss.empty:
            clients_j = ss.groupby("__date__")["telephone"].nunique().astype(int)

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

    # --- Vue_par_rappel (affichage strict) ---
    vpr = pd.DataFrame(columns=["Rappel","Catégorie","Enseignes concernées","Consommateurs","SMS","Clics","Désinscriptions","Dernier"])
    # build core (fiche_id,date → clients,SMS,clics)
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
    if not grp_clients.empty or not grp_sms.empty or not grp_clics.empty:
        v = pd.merge(grp_clients, grp_sms, on=["fiche_id","__date__"], how="outer")
        v = pd.merge(v, grp_clics, on=["fiche_id","__date__"], how="outer")
        v["Clients"] = v["Clients"].fillna(0).astype(int)
        v["SMS"] = v["SMS"].fillna(v["Clients"]).astype(int)
        v["Clics"] = v["Clics"].fillna(0).astype(int)
        v["Dernier"] = v["__date__"].astype(str)
        # enrichir nom/catégorie
        lib = v["fiche_id"].astype(str)
        cat = pd.Series([""]*len(v))
        if not rapp.empty:
            rr = rapp.copy()
            if "fiche_id" not in rr.columns:
                if "url" in rr.columns:
                    rr["fiche_id"] = rr["url"].astype(str).str.extract(r'/fiche-rappel/(\d+)')[0]
                elif "id" in rr.columns:
                    rr["fiche_id"] = rr["id"].astype(str)
            prod_col = next((c for c in rr.columns if c in ("produit","product","titre","title","libelle","libellé")), None)
            cat_col = next((c for c in rr.columns if c in ("categorie","catégorie","category")), None)
            if prod_col:
                v = v.merge(rr[["fiche_id",prod_col]].rename(columns={prod_col:"__prod__"}), on="fiche_id", how="left")
                lib = v["__prod__"].fillna(v["fiche_id"].astype(str))
            if cat_col:
                v = v.merge(rr[["fiche_id",cat_col]].rename(columns={cat_col:"__cat__"}), on="fiche_id", how="left")
                cat = v["__cat__"].fillna("")
        vpr = pd.DataFrame({
            "Rappel": lib.astype(str),
            "Catégorie": cat.astype(str),
            "Enseignes concernées": "",
            "Consommateurs": v["Clients"].astype(int),
            "SMS": v["SMS"].astype(int),
            "Clics": v["Clics"].astype(int),
            "Désinscriptions": 0,
            "Dernier": v["Dernier"].astype(str),
        })

    # --- Vue_par_enseigne (affichage strict) ---
    vpe = pd.DataFrame(columns=["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"])
    if not fichiers.empty and "enseigne" in fichiers.columns:
        d = fichiers.dropna(subset=["__date__"])
        if not d.empty:
            last = d.groupby("enseigne")["__date__"].max().reset_index(name="Dernier fichier")
            cnt = d.groupby("enseigne").size().reset_index(name="Fichiers reçus")
            vpe = last.merge(cnt, on="enseigne", how="left")
            vpe["Rappels"]=0; vpe["Clients"]=0; vpe["SMS"]=0; vpe["Clics"]=0; vpe["Désinscriptions"]=0
            vpe.rename(columns={"enseigne":"Enseigne"}, inplace=True)
            vpe = vpe[["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"]]

    return df_vg, vpe, vpr

def write_excel(df_vg, vpe, vpr, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp = out_dir / "_incoming" / "alerteproduit_data.tmp.xlsx"
    tmp.parent.mkdir(parents=True, exist_ok=True)
    final = out_dir / "alerteproduit_data.xlsx"
    with pd.ExcelWriter(tmp, engine="xlsxwriter") as w:
        df_vg.to_excel(w, index=False, sheet_name="Vue_generale")
        (vpe if not vpe.empty else pd.DataFrame(columns=["Enseigne","Fichiers reçus","Rappels","Clients","SMS","Clics","Désinscriptions","Dernier fichier"])).to_excel(w, index=False, sheet_name="Vue_par_enseigne")
        (vpr if not vpr.empty else pd.DataFrame(columns=["Rappel","Catégorie","Enseignes concernées","Consommateurs","SMS","Clics","Désinscriptions","Dernier"])).to_excel(w, index=False, sheet_name="Vue_par_rappel")
        for sheet in ["Vue_generale","Vue_par_enseigne","Vue_par_rappel"]:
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

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--project-root", required=False, default=None)
    ap.add_argument("--final-dir", required=False, default=None)
    args = ap.parse_args()

    project_root = Path(args.project_root).expanduser() if args.project_root else Path(__file__).resolve().parents[1]
    out_dir = Path(args.final_dir).expanduser() if args.final_dir else Path.home() / "Projects" / "alerteproduit_local" / "data"

    vg, vpe, vpr = build(project_root)
    final = write_excel(vg, vpe, vpr, out_dir)
    print(f"✅ Excel snapshot v2.3c écrit : {final}")

if __name__ == "__main__":
    main()
