#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Analýza prodejů Tenis4you (Wilson) — znovupoužitelný nástroj.

Vstupem jsou exporty Shoptetu "Statistiky produktů" (1 řádek = 1 produkt,
už agregované turnover/margins/count za zvolené období). Skript:
  1) načte období k porovnání + kontextový celý rok,
  2) přiřadí produkty do bucketů (kategorií) dle mapovani_kategorii.csv,
  3) spočítá kategorie × období, YoY, mix, příspěvek k růstu, top produkty,
  4) vyexportuje analyza_prodeju.xlsx (formátovaný) a dashboard.html (offline),
  5) na konci vypíše sanity-check log (kontrolní součty musí sedět).

Spuštění:  python3 analyza.py
Pro nový export jen vyměň soubory v CONFIG (nebo zachovej názvy) a spusť znovu.
"""

import json
import sys
import unicodedata
from datetime import datetime

import pandas as pd

# ─────────────────────────────────────────────────────────────────────────────
# KONFIGURACE — vše, co se mění, je tady nahoře
# ─────────────────────────────────────────────────────────────────────────────
CONFIG = {
    # Soubory. POZOR: období se NEodvozuje z názvu, ale z toho, co napíšeš do "labelů".
    # Porovnávají se dvě STEJNÁ okna (base vs aktualni), celý rok je jen kontext.
    "soubor_base":     "obdobi_2025_h1.csv",   # starší období (báze YoY)
    "soubor_aktualni": "obdobi_2026_h1.csv",   # novější období (stejné okno o rok později)
    "soubor_rok":      "rok_2025_cely.csv",    # celý rok 2025 = kontext (nepovinné, smí být None)
    "soubor_mapovani": "mapovani_kategorii.csv",

    # Popisky období do reportu a dashboardu
    "label_base":     "1.1.–16.6.2025",
    "label_aktualni": "1.1.–16.6.2026",
    "label_rok":      "celý rok 2025",
    "znacka":         "Wilson",

    # Názvy sloupců v exportu Statistik produktů (Shoptet). Uprav, pokud se liší.
    "sloupce": {
        "kod": "code", "nazev": "name", "znacka": "manufacturer",
        "kategorie": "defaultCategory", "cena": "price", "trzby": "turnover",
        "marze": "margins", "kusy": "count", "nakupni_cena": "purchasePrice",
    },

    # Brand Tenis4you
    "barva_primarni": "#ff6a00",
    "barva_akcent":   "#e8ff47",

    # Výstupy
    "out_xlsx": "analyza_prodeju.xlsx",
    "out_html": "dashboard.html",

    # Pořadí bucketů ve výstupech
    "poradi_bucketu": [
        "Tenisové rakety", "Padelové rakety", "Obuv", "Oblečení",
        "Výplety", "Omotávky", "Bagy a tašky (tenis)", "Padel bagy",
        "Ostatní / Nezařazeno",
    ],
}

# Modelové řady raket bez slova "rakety" v názvu kategorie (řeší se i přes mapování)
RADY_TENIS = {"clash v3", "pro staff", "rf x wilson", "burn", "wilson intrigue", "wilson optix"}
RADY_PADEL = {"wilson bela", "wilson defy"}

KODOVANI = ["utf-8-sig", "utf-8", "cp1250", "windows-1250", "latin-1"]


# ─────────────────────────────────────────────────────────────────────────────
# NAČÍTÁNÍ A ČIŠTĚNÍ
# ─────────────────────────────────────────────────────────────────────────────
def _odstran_diakritiku(s: str) -> str:
    """Pomocná: pro robustní porovnávání kategorií (klíčování mapování)."""
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c)).lower().strip()


def nacti_csv(cesta: str) -> pd.DataFrame:
    """Autodetekce kódování a oddělovače; čte .xlsx přímo."""
    if cesta.lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(cesta)
    posledni_chyba = None
    for enc in KODOVANI:
        for sep in [";", ","]:
            try:
                df = pd.read_csv(cesta, sep=sep, encoding=enc)
                # heuristika: validní, když je víc než 1 sloupec a je tam sloupec s kódem/názvem
                if df.shape[1] > 3:
                    return df
            except Exception as e:  # noqa: BLE001
                posledni_chyba = e
    raise RuntimeError(f"Nepodařilo se načíst {cesta}: {posledni_chyba}")


def _na_cislo(serie: pd.Series) -> pd.Series:
    """Český zápis čísel (čárka jako desetinná) → float."""
    return pd.to_numeric(serie.astype(str).str.replace("\xa0", "").str.replace(" ", "").str.replace(",", "."),
                         errors="coerce")


def priprav(df: pd.DataFrame) -> pd.DataFrame:
    """Přejmenuje sloupce dle CONFIG, převede čísla, ořeže prázdné řádky."""
    s = CONFIG["sloupce"]
    df = df.rename(columns={v: k for k, v in s.items()})
    for c in ["cena", "trzby", "marze", "kusy", "nakupni_cena"]:
        if c in df.columns:
            df[c] = _na_cislo(df[c])
    for c in ["kod", "nazev", "kategorie", "znacka"]:
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    # vyhoď řádky bez tržeb i kusů (prázdné)
    df = df[(df["trzby"].fillna(0) != 0) | (df["kusy"].fillna(0) != 0)].copy()
    return df


# ─────────────────────────────────────────────────────────────────────────────
# MAPOVÁNÍ NA BUCKETY
# ─────────────────────────────────────────────────────────────────────────────
def nacti_mapovani() -> dict:
    """Načte mapovani_kategorii.csv → {normalizovaná_kategorie: bucket}."""
    m = nacti_csv(CONFIG["soubor_mapovani"])
    m.columns = [c.strip().lower() for c in m.columns]
    lut = {}
    for _, r in m.iterrows():
        lut[_odstran_diakritiku(str(r["shoptet_kategorie"]))] = str(r["bucket"]).strip()
    return lut


def prirad_bucket(df: pd.DataFrame, lut: dict) -> pd.DataFrame:
    """Přiřadí každému řádku bucket podle kategorie; co nesedne → Ostatní."""
    def bucket(kat: str) -> str:
        key = _odstran_diakritiku(str(kat))
        if key in RADY_TENIS:
            return "Tenisové rakety"
        if key in RADY_PADEL:
            return "Padelové rakety"
        return lut.get(key, "Ostatní / Nezařazeno")
    df = df.copy()
    df["bucket"] = df["kategorie"].map(bucket)
    return df


# ─────────────────────────────────────────────────────────────────────────────
# VÝPOČTY
# ─────────────────────────────────────────────────────────────────────────────
def agreguj_bucket(df: pd.DataFrame) -> pd.DataFrame:
    """Souhrn za bucket: tržby, kusy, marže, prům. cena, marže %."""
    g = df.groupby("bucket").agg(
        trzby=("trzby", "sum"),
        kusy=("kusy", "sum"),
        marze=("marze", "sum"),
        produktu=("kod", "nunique"),
    )
    g["prum_cena"] = (g["trzby"] / g["kusy"]).round(0)
    g["marze_pct"] = (g["marze"] / g["trzby"] * 100).round(1)
    return g


def tabulka_porovnani(base: pd.DataFrame, akt: pd.DataFrame) -> pd.DataFrame:
    """Kategorie × období + YoY tržby/kusy + posun podílu (p.b.)."""
    gb, ga = agreguj_bucket(base), agreguj_bucket(akt)
    idx = CONFIG["poradi_bucketu"]
    out = pd.DataFrame(index=idx)
    out["trzby_base"] = gb["trzby"].reindex(idx).fillna(0)
    out["trzby_akt"] = ga["trzby"].reindex(idx).fillna(0)
    out["kusy_base"] = gb["kusy"].reindex(idx).fillna(0)
    out["kusy_akt"] = ga["kusy"].reindex(idx).fillna(0)
    out["marze_base"] = gb["marze"].reindex(idx).fillna(0)
    out["marze_akt"] = ga["marze"].reindex(idx).fillna(0)
    out["marze_pct_base"] = gb["marze_pct"].reindex(idx)
    out["marze_pct_akt"] = ga["marze_pct"].reindex(idx)
    out["prum_cena_base"] = gb["prum_cena"].reindex(idx)
    out["prum_cena_akt"] = ga["prum_cena"].reindex(idx)
    # YoY
    out["yoy_trzby"] = ((out["trzby_akt"] / out["trzby_base"] - 1) * 100).round(1)
    out["yoy_kusy"] = ((out["kusy_akt"] / out["kusy_base"] - 1) * 100).round(1)
    # podíl na obratu a posun mixu
    out["podil_base"] = (out["trzby_base"] / out["trzby_base"].sum() * 100).round(1)
    out["podil_akt"] = (out["trzby_akt"] / out["trzby_akt"].sum() * 100).round(1)
    out["posun_pb"] = (out["podil_akt"] - out["podil_base"]).round(1)
    # příspěvek k meziroční změně obratu (v Kč)
    out["prispevek_kc"] = (out["trzby_akt"] - out["trzby_base"]).round(0)
    return out.reset_index().rename(columns={"index": "bucket"})


def top_produkty(df: pd.DataFrame, n: int = 10) -> dict:
    """Top N produktů v každém bucketu podle tržeb i marže."""
    res = {}
    for b in CONFIG["poradi_bucketu"]:
        sub = df[df["bucket"] == b]
        if sub.empty:
            res[b] = {"trzby": [], "marze": []}
            continue
        agg = sub.groupby(["kod", "nazev"]).agg(trzby=("trzby", "sum"), marze=("marze", "sum"),
                                                kusy=("kusy", "sum")).reset_index()
        res[b] = {
            "trzby": agg.sort_values("trzby", ascending=False).head(n).to_dict("records"),
            "marze": agg.sort_values("marze", ascending=False).head(n).to_dict("records"),
        }
    return res


def sanity(df: pd.DataFrame, label: str) -> dict:
    """Sanity metriky: kontrolní součet, % bez marže/nákupky."""
    celkem = df["trzby"].sum()
    po_bucketech = df.groupby("bucket")["trzby"].sum().sum()
    bez_marze = df[df["marze"].isna() | (df.get("nakupni_cena", pd.Series(dtype=float)).isna())]["trzby"].sum()
    return {
        "label": label,
        "trzby_celkem": float(celkem),
        "trzby_po_bucketech": float(po_bucketech),
        "rozdil": float(celkem - po_bucketech),
        "kusy": float(df["kusy"].sum()),
        "marze": float(df["marze"].sum()),
        "pct_bez_marze": round(bez_marze / celkem * 100, 1) if celkem else 0,
        "pct_nenaparovano": round((df["bucket"] == "Ostatní / Nezařazeno").mean() * 100, 1),
    }


# ─────────────────────────────────────────────────────────────────────────────
# EXPORT DO EXCELU
# ─────────────────────────────────────────────────────────────────────────────
def export_xlsx(porovnani, df_base, df_akt, df_rok, top, mapovani_df, kpi, cesta):
    """Vícelistový .xlsx s českým formátováním a podmíněným formátováním YoY."""
    with pd.ExcelWriter(cesta, engine="xlsxwriter") as xl:
        wb = xl.book
        f_kc = wb.add_format({"num_format": "# ##0 \"Kč\"", "border": 1})
        f_kc_b = wb.add_format({"num_format": "# ##0 \"Kč\"", "bold": True, "border": 1})
        f_int = wb.add_format({"num_format": "# ##0", "border": 1})
        f_pct = wb.add_format({"num_format": "0.0 \"%\"", "border": 1})
        f_hdr = wb.add_format({"bold": True, "bg_color": CONFIG["barva_primarni"],
                               "font_color": "white", "border": 1, "text_wrap": True, "valign": "vcenter"})
        f_txt = wb.add_format({"border": 1})
        f_title = wb.add_format({"bold": True, "font_size": 16, "font_color": CONFIG["barva_primarni"]})
        zelena = wb.add_format({"font_color": "#0a7d29", "num_format": "+0.0 \"%\"", "border": 1})
        cervena = wb.add_format({"font_color": "#c00", "num_format": "+0.0 \"%\"", "border": 1})

        lb, la, lr = CONFIG["label_base"], CONFIG["label_aktualni"], CONFIG["label_rok"]

        # --- List Souhrn (KPI) ---
        ws = wb.add_worksheet("Souhrn")
        ws.set_column("A:A", 34); ws.set_column("B:D", 16)
        ws.write("A1", f"Tenis4you — analýza prodejů {CONFIG['znacka']}", f_title)
        ws.write("A2", f"Porovnání stejného okna: {lb} vs {la}  (kontext: {lr})")
        radky = [
            ("KPI", lb, la, "YoY"),
            ("Tržby (bez DPH)", kpi["trzby_base"], kpi["trzby_akt"], kpi["yoy_trzby"]),
            ("Marže (Kč)", kpi["marze_base"], kpi["marze_akt"], kpi["yoy_marze"]),
            ("Kusy", kpi["kusy_base"], kpi["kusy_akt"], kpi["yoy_kusy"]),
            ("Marže %", kpi["marze_pct_base"], kpi["marze_pct_akt"], None),
        ]
        r0 = 4
        for i, (a, b, c, d) in enumerate(radky):
            r = r0 + i
            if i == 0:
                for j, v in enumerate((a, b, c, d)):
                    ws.write(r, j, v, f_hdr)
                continue
            ws.write(r, 0, a, f_txt)
            fmt = f_pct if "%" in a else (f_kc if "Tržby" in a or "Marže (" in a else f_int)
            ws.write(r, 1, b, fmt); ws.write(r, 2, c, fmt)
            if d is None:
                ws.write(r, 3, "—", f_txt)
            else:
                ws.write(r, 3, d / 100, zelena if d >= 0 else cervena)
        # Celkové prodeje podle období (headline) — všechna období vedle sebe
        ro = r0 + 7
        ws.write(ro, 0, "CELKOVÉ TRŽBY PODLE OBDOBÍ", f_title); ro += 1
        ws.write(ro, 0, "Období", f_hdr); ws.write(ro, 1, "Tržby", f_hdr)
        ws.write(ro, 2, "Marže", f_hdr); ws.write(ro, 3, "Kusy", f_hdr); ro += 1
        obdobi_radky = []
        if kpi.get("rok_trzby"):
            obdobi_radky.append((f"{lr} (kontext)", kpi["rok_trzby"], kpi["rok_marze"], kpi["rok_kusy"]))
        obdobi_radky.append((lb, kpi["trzby_base"], kpi["marze_base"], kpi["kusy_base"]))
        obdobi_radky.append((la, kpi["trzby_akt"], kpi["marze_akt"], kpi["kusy_akt"]))
        for lbl, t, m, ku in obdobi_radky:
            ws.write(ro, 0, lbl, f_txt); ws.write(ro, 1, t, f_kc)
            ws.write(ro, 2, m, f_kc); ws.write(ro, 3, ku, f_int); ro += 1

        # --- List Kategorie x období ---
        sloupce = [
            ("bucket", "Kategorie", f_txt, 30),
            ("trzby_base", f"Tržby {lb}", f_kc, 15),
            ("trzby_akt", f"Tržby {la}", f_kc, 15),
            ("yoy_trzby", "YoY tržby", "yoy", 12),
            ("kusy_base", f"Kusy {lb}", f_int, 12),
            ("kusy_akt", f"Kusy {la}", f_int, 12),
            ("yoy_kusy", "YoY kusy", "yoy", 12),
            ("marze_akt", f"Marže {la}", f_kc, 14),
            ("marze_pct_akt", "Marže %", f_pct, 10),
            ("podil_base", f"Podíl {lb}", f_pct, 11),
            ("podil_akt", f"Podíl {la}", f_pct, 11),
            ("posun_pb", "Posun (p.b.)", "yoy", 12),
            ("prispevek_kc", "Příspěvek (Kč)", f_kc, 15),
        ]
        ws2 = wb.add_worksheet("Kategorie x rok")
        for j, (_, hdr, _, w) in enumerate(sloupce):
            ws2.write(0, j, hdr, f_hdr); ws2.set_column(j, j, w)
        for i, (_, row) in enumerate(porovnani.iterrows()):
            r = i + 1
            for j, (key, _, fmt, _) in enumerate(sloupce):
                v = row[key]
                if fmt == "yoy":
                    if pd.isna(v):
                        ws2.write(r, j, "—", f_txt)
                    else:
                        ws2.write(r, j, v / 100, zelena if v >= 0 else cervena)
                elif pd.isna(v):
                    ws2.write(r, j, "—", f_txt)
                else:
                    ws2.write(r, j, v, fmt)

        # --- List Měsíční vývoj → není (nejsou data); místo toho roční kontext ---
        ws3 = wb.add_worksheet("Mesicni vyvoj")
        ws3.set_column("A:A", 34); ws3.set_column("B:B", 18)
        ws3.write("A1", "Sezónnost po měsících NENÍ k dispozici", f_title)
        ws3.write("A2", "Export 'Statistiky produktů' neobsahuje datum objednávky.")
        ws3.write("A3", "Pro měsíční sezónnost je potřeba export objednávek na úrovni položek.")
        ws3.write("A5", f"Kontext — celý rok {CONFIG['znacka']} 2025, struktura bucketů:", f_hdr)
        if df_rok is not None:
            grok = agreguj_bucket(df_rok).reindex(CONFIG["poradi_bucketu"]).fillna(0)
            ws3.write(6, 0, "Kategorie", f_hdr); ws3.write(6, 1, "Tržby celý rok 2025", f_hdr)
            for i, (b, row) in enumerate(grok.iterrows()):
                ws3.write(7 + i, 0, b, f_txt); ws3.write(7 + i, 1, row["trzby"], f_kc)

        # --- List Top produkty ---
        ws4 = wb.add_worksheet("Top produkty")
        ws4.set_column("A:A", 30); ws4.set_column("B:B", 46); ws4.set_column("C:E", 13)
        r = 0
        for b in CONFIG["poradi_bucketu"]:
            ws4.write(r, 0, f"▌ {b} — TOP 10 dle tržeb ({la})", f_title); r += 1
            ws4.write(r, 0, "Kód", f_hdr); ws4.write(r, 1, "Název", f_hdr)
            ws4.write(r, 2, "Tržby", f_hdr); ws4.write(r, 3, "Marže", f_hdr); ws4.write(r, 4, "Kusy", f_hdr)
            r += 1
            for p in top[b]["trzby"]:
                ws4.write(r, 0, p["kod"], f_txt); ws4.write(r, 1, p["nazev"], f_txt)
                ws4.write(r, 2, p["trzby"], f_kc); ws4.write(r, 3, p["marze"], f_kc)
                ws4.write(r, 4, p["kusy"], f_int); r += 1
            r += 1

        # --- List Čistá data ---
        cols = ["kod", "nazev", "bucket", "kategorie", "kusy", "trzby", "marze", "nakupni_cena", "cena"]
        cd = df_akt[cols].copy()
        cd.to_excel(xl, sheet_name="Cista data", index=False, startrow=1)
        wcd = xl.sheets["Cista data"]
        wcd.write("A1", f"Vyčištěná data — období {la}", f_title)
        wcd.set_column("A:A", 14); wcd.set_column("B:B", 46); wcd.set_column("C:D", 22)
        for j, c in enumerate(cols):
            wcd.write(1, j, c, f_hdr)

        # --- List Mapování ---
        mapovani_df.to_excel(xl, sheet_name="Mapovani", index=False)
        wm = xl.sheets["Mapovani"]; wm.set_column("A:A", 32); wm.set_column("B:D", 18)


# ─────────────────────────────────────────────────────────────────────────────
# EXPORT OFFLINE DASHBOARDU (self-contained HTML, vanilla JS + SVG)
# ─────────────────────────────────────────────────────────────────────────────
def export_html(data: dict, cesta: str):
    """Vytvoří jeden offline HTML soubor s inline JSON daty a vanilla JS grafy."""
    payload = json.dumps(data, ensure_ascii=False)
    html = HTML_SABLONA.replace("/*__DATA__*/", payload) \
                        .replace("__PRIMARNI__", CONFIG["barva_primarni"]) \
                        .replace("__AKCENT__", CONFIG["barva_akcent"])
    with open(cesta, "w", encoding="utf-8") as fh:
        fh.write(html)


def priprav_data_dashboard(porovnani, kpi, top, df_rok):
    """Sestaví JSON strukturu pro dashboard."""
    kategorie = []
    for _, r in porovnani.iterrows():
        kategorie.append({
            "bucket": r["bucket"],
            "trzby_base": float(r["trzby_base"]), "trzby_akt": float(r["trzby_akt"]),
            "kusy_base": float(r["kusy_base"]), "kusy_akt": float(r["kusy_akt"]),
            "marze_base": float(r["marze_base"]), "marze_akt": float(r["marze_akt"]),
            "marze_pct_akt": None if pd.isna(r["marze_pct_akt"]) else float(r["marze_pct_akt"]),
            "yoy_trzby": None if pd.isna(r["yoy_trzby"]) else float(r["yoy_trzby"]),
            "yoy_kusy": None if pd.isna(r["yoy_kusy"]) else float(r["yoy_kusy"]),
            "podil_base": float(r["podil_base"]), "podil_akt": float(r["podil_akt"]),
            "posun_pb": float(r["posun_pb"]), "prispevek_kc": float(r["prispevek_kc"]),
        })
    rok = {}
    if df_rok is not None:
        grok = agreguj_bucket(df_rok).reindex(CONFIG["poradi_bucketu"]).fillna(0)
        rok = {b: float(v) for b, v in grok["trzby"].items()}

    # Celkové prodeje podle období (headline) — všechna dostupná období vedle sebe.
    obdobi = []
    if df_rok is not None:
        obdobi.append({"label": CONFIG["label_rok"], "trzby": kpi["rok_trzby"],
                       "marze": kpi["rok_marze"], "kusy": kpi["rok_kusy"], "kontext": True})
    obdobi.append({"label": CONFIG["label_base"], "trzby": kpi["trzby_base"],
                   "marze": kpi["marze_base"], "kusy": kpi["kusy_base"], "kontext": False})
    obdobi.append({"label": CONFIG["label_aktualni"], "trzby": kpi["trzby_akt"],
                   "marze": kpi["marze_akt"], "kusy": kpi["kusy_akt"], "kontext": False})

    return {
        "labels": {"base": CONFIG["label_base"], "akt": CONFIG["label_aktualni"],
                   "rok": CONFIG["label_rok"], "znacka": CONFIG["znacka"]},
        "barvy": {"primarni": CONFIG["barva_primarni"], "akcent": CONFIG["barva_akcent"]},
        "kpi": kpi,
        "obdobi": obdobi,
        "kategorie": kategorie,
        "rok": rok,
        "top": {b: top[b]["trzby"][:10] for b in top},
        "vygenerovano": datetime.now().strftime("%d.%m.%Y %H:%M"),
    }


# ─────────────────────────────────────────────────────────────────────────────
# HTML ŠABLONA (offline, vanilla JS + SVG) — data se vkládají do /*__DATA__*/
# ─────────────────────────────────────────────────────────────────────────────
HTML_SABLONA = r"""<!DOCTYPE html>
<html lang="cs">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Tenis4you — analýza prodejů Wilson</title>
<style>
  :root{
    --pri:__PRIMARNI__; --akc:__AKCENT__;
    --bg:#0f1115; --panel:#171a21; --panel2:#1e222b; --line:#2a2f3a;
    --txt:#f2f4f8; --muted:#9aa3b2; --green:#3fd07a; --red:#ff5d6c;
    --font:"DM Sans","DM Mono",system-ui,-apple-system,Segoe UI,Roboto,sans-serif;
  }
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--txt);font-family:var(--font);font-size:15px;line-height:1.45}
  .wrap{max-width:1180px;margin:0 auto;padding:28px 20px 60px}
  header.top{display:flex;align-items:center;gap:16px;flex-wrap:wrap;border-bottom:3px solid var(--pri);padding-bottom:16px;margin-bottom:8px}
  .logo{font-weight:800;font-size:26px;letter-spacing:-.5px}
  .logo .t4y{color:var(--pri)}
  .sub{color:var(--muted);font-size:14px}
  .badge{background:var(--pri);color:#111;font-weight:700;border-radius:999px;padding:3px 12px;font-size:13px}
  .note{background:var(--panel2);border-left:4px solid var(--akc);border-radius:8px;padding:12px 16px;margin:16px 0;color:#dfe4ee;font-size:13.5px}
  .note b{color:var(--akc)}
  h2{font-size:18px;margin:34px 0 6px;border-left:4px solid var(--pri);padding-left:10px}
  .hint{color:var(--muted);font-size:13px;margin:0 0 12px}
  .kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-top:18px}
  .kpi{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:16px}
  .kpi .lab{color:var(--muted);font-size:12.5px;text-transform:uppercase;letter-spacing:.5px}
  .kpi .val{font-size:26px;font-weight:800;margin-top:4px}
  .kpi .yoy{font-size:13.5px;font-weight:700;margin-top:6px}
  .kpi .cmp{color:var(--muted);font-size:12px;margin-top:2px}
  .up{color:var(--green)} .down{color:var(--red)}
  .controls{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:14px 0 4px}
  .seg{display:inline-flex;background:var(--panel2);border:1px solid var(--line);border-radius:10px;overflow:hidden}
  .seg button{background:none;border:none;color:var(--muted);padding:7px 14px;font:inherit;font-size:13.5px;cursor:pointer}
  .seg button.on{background:var(--pri);color:#111;font-weight:700}
  select{background:var(--panel2);color:var(--txt);border:1px solid var(--line);border-radius:10px;padding:7px 10px;font:inherit}
  .panel{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:18px;margin-top:12px}
  .grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
  svg{width:100%;height:auto;display:block;overflow:visible}
  .bar-lab{fill:var(--txt);font-size:12.5px}
  .bar-val{fill:var(--muted);font-size:11.5px}
  .ax{stroke:var(--line);stroke-width:1}
  table{width:100%;border-collapse:collapse;font-size:13px}
  th,td{text-align:left;padding:7px 9px;border-bottom:1px solid var(--line)}
  th{color:var(--muted);font-weight:600;text-transform:uppercase;font-size:11px;letter-spacing:.4px}
  td.num{text-align:right;font-variant-numeric:tabular-nums}
  .foot{color:var(--muted);font-size:12px;margin-top:30px;text-align:center}
  @media(max-width:820px){.kpis{grid-template-columns:repeat(2,1fr)}.grid2{grid-template-columns:1fr}}
  @media print{
    body{background:#fff;color:#111}
    .wrap{max-width:100%}
    .panel,.kpi{break-inside:avoid;border-color:#ccc;background:#fff}
    .controls{display:none}
    .note{background:#f6f6f6;color:#222}
    h2{color:#111}
    .bar-lab{fill:#111}.bar-val{fill:#555}
    .sub,.hint,.kpi .lab,.kpi .cmp,th{color:#555}
    .kpi .val{color:#111}
    @page{size:A4;margin:12mm}
  }
</style>
</head>
<body>
<div class="wrap">
  <header class="top">
    <div class="logo"><span class="t4y">Tenis4you</span> — prodeje <span id="hZnacka"></span></div>
    <span class="badge" id="hObdobi"></span>
    <div class="sub" style="margin-left:auto" id="hGen"></div>
  </header>

  <div class="note" id="dataNote"></div>

  <div class="kpis" id="kpis"></div>

  <h2>Celkové tržby podle období</h2>
  <p class="hint">Celkový prodej Wilson za každé období vedle sebe. Přepni metriku.</p>
  <div class="controls">
    <div class="seg" id="segObdMetrika">
      <button data-m="trzby" class="on">Tržby</button>
      <button data-m="marze">Marže</button>
      <button data-m="kusy">Kusy</button>
    </div>
  </div>
  <div class="panel"><svg id="chObdobi"></svg></div>

  <h2>Mix kategorií</h2>
  <p class="hint">Podíl kategorií na obratu. Přepni metriku a období.</p>
  <div class="controls">
    <div class="seg" id="segMetrika">
      <button data-m="trzby" class="on">Tržby</button>
      <button data-m="kusy">Kusy</button>
      <button data-m="marze">Marže</button>
    </div>
    <div class="seg" id="segObdobi">
      <button data-p="akt" class="on">novější</button>
      <button data-p="base">starší</button>
      <button data-p="rok">celý rok 2025</button>
    </div>
  </div>
  <div class="panel"><svg id="chMix"></svg></div>

  <h2>Meziroční srovnání (YoY) — stejné okno</h2>
  <p class="hint">Změna oproti loňsku po kategoriích. Zelená = růst, červená = pokles.</p>
  <div class="panel"><svg id="chYoy"></svg></div>

  <h2>Příspěvek k meziroční změně obratu</h2>
  <p class="hint">Kdo táhl celkovou změnu nahoru/dolů (v Kč). Bridge od starší k novější tržbě.</p>
  <div class="panel"><svg id="chBridge"></svg></div>

  <h2>Kvadrant růst × velikost</h2>
  <p class="hint">X = velikost (tržby novější období) · Y = YoY růst %. Vpravo nahoře = velké &amp; rostoucí.</p>
  <div class="panel"><svg id="chQuad"></svg></div>

  <h2>Top produkty v kategorii</h2>
  <div class="controls">
    <select id="selBucket"></select>
  </div>
  <div class="panel"><div id="topTbl"></div></div>

  <div class="foot" id="foot"></div>
</div>

<script>
const DATA = /*__DATA__*/;
const C = DATA.barvy;
const KAT = DATA.kategorie;
const fmtKc = v => Math.round(v).toLocaleString('cs-CZ')+' Kč';
const fmtInt = v => Math.round(v).toLocaleString('cs-CZ');
const fmtPct = v => (v==null?'—':(v>=0?'+':'')+v.toFixed(1)+' %');
const NS='http://www.w3.org/2000/svg';
function el(t,a={}){const e=document.createElementNS(NS,t);for(const k in a)e.setAttribute(k,a[k]);return e;}

// hlavička
document.getElementById('hZnacka').textContent=DATA.labels.znacka;
document.getElementById('hObdobi').textContent=DATA.labels.base+'  vs  '+DATA.labels.akt;
document.getElementById('hGen').textContent='vygenerováno '+DATA.vygenerovano;
document.getElementById('dataNote').innerHTML=
  '<b>Datový podklad:</b> agregovaný export „Statistiky produktů" (jen značka '+DATA.labels.znacka+'). '
  +'Porovnává se <b>stejné kalendářní okno</b> '+DATA.labels.base+' vs '+DATA.labels.akt
  +'. Ceny bez DPH. Měsíční sezónnost není v datech (chybí datum objednávky).';
document.getElementById('foot').textContent='Tenis4you · '+DATA.labels.znacka+' · zdroj: Shoptet Statistiky produktů · '+DATA.vygenerovano;

// KPI
function kpiCard(lab, val, yoy, cmp){
  const up=yoy>=0; const cls=up?'up':'down'; const arr=up?'▲':'▼';
  return `<div class="kpi"><div class="lab">${lab}</div><div class="val">${val}</div>`
    +(yoy==null?'':`<div class="yoy ${cls}">${arr} ${fmtPct(yoy)} YoY</div>`)
    +`<div class="cmp">${cmp}</div></div>`;
}
const k=DATA.kpi;
document.getElementById('kpis').innerHTML=
  kpiCard('Tržby (bez DPH)', fmtKc(k.trzby_akt), k.yoy_trzby, 'loni '+fmtKc(k.trzby_base))
 +kpiCard('Marže', fmtKc(k.marze_akt), k.yoy_marze, 'loni '+fmtKc(k.marze_base))
 +kpiCard('Prodané kusy', fmtInt(k.kusy_akt), k.yoy_kusy, 'loni '+fmtInt(k.kusy_base))
 +kpiCard('Marže %', k.marze_pct_akt.toFixed(1)+' %', null, 'loni '+k.marze_pct_base.toFixed(1)+' %');

// barvy kategorií
const PALETA=['#ff6a00','#e8ff47','#ff9d4d','#7bd3ff','#b388ff','#3fd07a','#ff5d6c','#ffd166','#8d99ae'];
const barvaKat={}; KAT.forEach((kk,i)=>barvaKat[kk.bucket]=PALETA[i%PALETA.length]);

// CELKOVÉ TRŽBY PODLE OBDOBÍ (headline)
let obdMetrika='trzby';
function kresliObdobi(){
  const svg=document.getElementById('chObdobi'); svg.innerHTML='';
  const rows=DATA.obdobi||[];
  const W=1100,colW=Math.min(220,(W-160)/Math.max(rows.length,1)),gap=40,padB=70,padT=30,H=380;
  svg.setAttribute('viewBox',`0 0 ${W} ${H}`);
  const vals=rows.map(r=>r[obdMetrika]||0);
  const max=Math.max(...vals,1), scale=(H-padB-padT)/max;
  svg.appendChild(el('line',{x1:50,y1:H-padB,x2:W-30,y2:H-padB,'class':'ax'}));
  let x=80;
  rows.forEach(r=>{
    const v=r[obdMetrika]||0, h=Math.max(2,v*scale), y=H-padB-h;
    const fill=r.kontext?'#7bd3ff':C.primarni;
    svg.appendChild(el('rect',{x:x,y:y,width:colW,height:h,rx:6,fill:fill,'fill-opacity':r.kontext?.55:1}));
    const lbl=obdMetrika==='kusy'?fmtInt(v):fmtKc(v);
    svg.appendChild(el('text',{x:x+colW/2,y:y-10,'text-anchor':'middle','class':'bar-lab',style:'font-weight:700'})).textContent=lbl;
    const l=svg.appendChild(el('text',{x:x+colW/2,y:H-padB+22,'text-anchor':'middle','class':'bar-lab'}));
    l.textContent=r.label+(r.kontext?' (kontext)':'');
    x+=colW+gap;
  });
}
document.querySelectorAll('#segObdMetrika button').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('#segObdMetrika button').forEach(x=>x.classList.remove('on'));
  b.classList.add('on'); obdMetrika=b.dataset.m; kresliObdobi();
});

// MIX
let metrika='trzby', obdobi='akt';
function hodnotaMix(kk){
  if(obdobi==='rok') return DATA.rok[kk.bucket]||0;
  const suf = obdobi==='akt'?'_akt':'_base';
  return kk[metrika+suf]||0;
}
function kresliMix(){
  const svg=document.getElementById('chMix'); svg.innerHTML='';
  const rows=KAT.map(kk=>({b:kk.bucket,v:hodnotaMix(kk)})).sort((a,b)=>b.v-a.v);
  const total=rows.reduce((s,r)=>s+r.v,0)||1;
  const W=1100,rowH=34,padL=190,padR=140,H=rows.length*rowH+20;
  svg.setAttribute('viewBox',`0 0 ${W} ${H}`);
  const max=Math.max(...rows.map(r=>r.v),1);
  const scale=(W-padL-padR)/max;
  rows.forEach((r,i)=>{
    const y=i*rowH+10;
    svg.appendChild(el('text',{x:padL-10,y:y+rowH/2+4,'text-anchor':'end','class':'bar-lab'})).textContent=r.b;
    svg.appendChild(el('rect',{x:padL,y:y+5,width:Math.max(2,r.v*scale),height:rowH-12,rx:5,fill:barvaKat[r.b]}));
    const t=svg.appendChild(el('text',{x:padL+r.v*scale+8,y:y+rowH/2+4,'class':'bar-val'}));
    const lbl = metrika==='kusy'?fmtInt(r.v):fmtKc(r.v);
    t.textContent=`${lbl}  (${(r.v/total*100).toFixed(1)} %)`;
  });
}
document.querySelectorAll('#segMetrika button').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('#segMetrika button').forEach(x=>x.classList.remove('on'));
  b.classList.add('on'); metrika=b.dataset.m; kresliMix();
});
document.querySelectorAll('#segObdobi button').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('#segObdobi button').forEach(x=>x.classList.remove('on'));
  b.classList.add('on'); obdobi=b.dataset.p; kresliMix();
});

// YoY
function kresliYoy(){
  const svg=document.getElementById('chYoy'); svg.innerHTML='';
  const rows=KAT.filter(kk=>kk.yoy_trzby!=null).sort((a,b)=>b.yoy_trzby-a.yoy_trzby);
  const W=1100,rowH=34,padL=190,mid=padL+(W-padL-60)/2,H=rows.length*rowH+20;
  svg.setAttribute('viewBox',`0 0 ${W} ${H}`);
  const max=Math.max(...rows.map(r=>Math.abs(r.yoy_trzby)),10);
  const half=(W-padL-90)/2, scale=half/max;
  svg.appendChild(el('line',{x1:mid,y1:6,x2:mid,y2:H-10,'class':'ax'}));
  rows.forEach((r,i)=>{
    const y=i*rowH+10, v=r.yoy_trzby, w=Math.abs(v)*scale;
    svg.appendChild(el('text',{x:padL-10,y:y+rowH/2+4,'text-anchor':'end','class':'bar-lab'})).textContent=r.bucket;
    const x = v>=0?mid:mid-w;
    svg.appendChild(el('rect',{x:x,y:y+5,width:Math.max(2,w),height:rowH-12,rx:5,fill:v>=0?'var(--green)':'var(--red)'}));
    const tx = v>=0?mid+w+8:mid-w-8;
    const t=svg.appendChild(el('text',{x:tx,y:y+rowH/2+4,'text-anchor':v>=0?'start':'end','class':'bar-val'}));
    t.textContent=fmtPct(v);
  });
}

// BRIDGE
function kresliBridge(){
  const svg=document.getElementById('chBridge'); svg.innerHTML='';
  const rows=KAT.map(kk=>({b:kk.bucket,v:kk.prispevek_kc})).filter(r=>Math.abs(r.v)>0)
              .sort((a,b)=>Math.abs(b.v)-Math.abs(a.v));
  const start=DATA.kpi.trzby_base, end=DATA.kpi.trzby_akt;
  const W=1100,colW=Math.min(110,(W-120)/(rows.length+2)),gap=14,H=420,padB=80,padT=20;
  svg.setAttribute('viewBox',`0 0 ${W} ${H}`);
  const allVals=[start,end]; let run=start; rows.forEach(r=>{run+=r.v;allVals.push(run);});
  const max=Math.max(...allVals,end),min=Math.min(...allVals,0);
  const scale=(H-padB-padT)/(max-min);
  const yOf=v=>H-padB-(v-min)*scale;
  let x=40, cumul=start;
  function sloupec(xx,base,val,fill,lab){
    const y0=yOf(base),y1=yOf(base+val);
    svg.appendChild(el('rect',{x:xx,y:Math.min(y0,y1),width:colW,height:Math.max(2,Math.abs(y1-y0)),rx:3,fill:fill}));
    const t=svg.appendChild(el('text',{x:xx+colW/2,y:Math.min(y0,y1)-6,'text-anchor':'middle','class':'bar-val'}));
    t.textContent=(val>=0?'+':'')+Math.round(val/1000)+'k';
    const l=svg.appendChild(el('text',{x:xx+colW/2,y:H-padB+16,'text-anchor':'end','class':'bar-val'}));
    l.setAttribute('transform',`rotate(-35 ${xx+colW/2} ${H-padB+16})`); l.textContent=lab;
  }
  sloupec(x,0,start,'#7bd3ff',DATA.labels.base); x+=colW+gap;
  rows.forEach(r=>{
    sloupec(x, cumul, r.v, r.v>=0?'var(--green)':'var(--red)', r.b);
    cumul+=r.v; x+=colW+gap;
  });
  sloupec(x,0,end,'var(--pri)',DATA.labels.akt);
}

// KVADRANT
function kresliQuad(){
  const svg=document.getElementById('chQuad'); svg.innerHTML='';
  const rows=KAT.filter(kk=>kk.yoy_trzby!=null && kk.trzby_akt>0);
  const W=1100,H=460,padL=60,padB=50,padT=20,padR=30;
  svg.setAttribute('viewBox',`0 0 ${W} ${H}`);
  const maxX=Math.max(...rows.map(r=>r.trzby_akt))*1.1;
  const maxY=Math.max(...rows.map(r=>r.yoy_trzby),10),minY=Math.min(...rows.map(r=>r.yoy_trzby),-10);
  const xOf=v=>padL+v/maxX*(W-padL-padR);
  const yOf=v=>padT+(maxY-v)/(maxY-minY)*(H-padT-padB);
  svg.appendChild(el('line',{x1:padL,y1:H-padB,x2:W-padR,y2:H-padB,'class':'ax'}));
  svg.appendChild(el('line',{x1:padL,y1:padT,x2:padL,y2:H-padB,'class':'ax'}));
  const y0=yOf(0);
  svg.appendChild(el('line',{x1:padL,y1:y0,x2:W-padR,y2:y0,stroke:'var(--muted)','stroke-dasharray':'4 4'}));
  svg.appendChild(el('text',{x:W-padR,y:y0-6,'text-anchor':'end','class':'bar-val'})).textContent='YoY 0 %';
  svg.appendChild(el('text',{x:W/2,y:H-12,'text-anchor':'middle','class':'bar-val'})).textContent='velikost → tržby '+DATA.labels.akt;
  rows.forEach(r=>{
    const cx=xOf(r.trzby_akt),cy=yOf(r.yoy_trzby);
    const rad=Math.max(6,Math.sqrt(r.trzby_akt)/30);
    svg.appendChild(el('circle',{cx:cx,cy:cy,r:rad,fill:barvaKat[r.bucket],'fill-opacity':.85,stroke:'#111'}));
    svg.appendChild(el('text',{x:cx,y:cy-rad-5,'text-anchor':'middle','class':'bar-lab'})).textContent=r.bucket;
    svg.appendChild(el('text',{x:cx,y:cy+4,'text-anchor':'middle','class':'bar-val',fill:'#111'})).textContent=fmtPct(r.yoy_trzby);
  });
}

// TOP produkty
const sel=document.getElementById('selBucket');
Object.keys(DATA.top).forEach(b=>{const o=document.createElement('option');o.value=b;o.textContent=b;sel.appendChild(o);});
function kresliTop(){
  const b=sel.value, rows=DATA.top[b]||[];
  let h='<table><thead><tr><th>#</th><th>Produkt</th><th>Kód</th><th class="num">Tržby</th><th class="num">Marže</th><th class="num">Kusy</th></tr></thead><tbody>';
  if(!rows.length) h+='<tr><td colspan="6" style="color:var(--muted)">Žádné produkty v této kategorii.</td></tr>';
  rows.forEach((p,i)=>{h+=`<tr><td>${i+1}</td><td>${p.nazev}</td><td style="color:var(--muted)">${p.kod}</td>`
    +`<td class="num">${fmtKc(p.trzby)}</td><td class="num">${fmtKc(p.marze)}</td><td class="num">${fmtInt(p.kusy)}</td></tr>`;});
  h+='</tbody></table>';
  document.getElementById('topTbl').innerHTML=h;
}
sel.onchange=kresliTop;

kresliObdobi(); kresliMix(); kresliYoy(); kresliBridge(); kresliQuad(); kresliTop();
</script>
</body>
</html>"""


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def kpi_blok(df_base, df_akt, df_rok):
    tb, ta = df_base["trzby"].sum(), df_akt["trzby"].sum()
    mb, ma = df_base["marze"].sum(), df_akt["marze"].sum()
    kb, ka = df_base["kusy"].sum(), df_akt["kusy"].sum()
    return {
        "trzby_base": float(tb), "trzby_akt": float(ta), "yoy_trzby": round((ta / tb - 1) * 100, 1),
        "marze_base": float(mb), "marze_akt": float(ma), "yoy_marze": round((ma / mb - 1) * 100, 1),
        "kusy_base": float(kb), "kusy_akt": float(ka), "yoy_kusy": round((ka / kb - 1) * 100, 1),
        "marze_pct_base": round(mb / tb * 100, 1), "marze_pct_akt": round(ma / ta * 100, 1),
        "rok_trzby": float(df_rok["trzby"].sum()) if df_rok is not None else 0,
        "rok_marze": float(df_rok["marze"].sum()) if df_rok is not None else 0,
        "rok_kusy": float(df_rok["kusy"].sum()) if df_rok is not None else 0,
    }


def main():
    print("=" * 70)
    print(f"  Tenis4you — analýza prodejů {CONFIG['znacka']}")
    print("=" * 70)

    lut = nacti_mapovani()
    df_base = prirad_bucket(priprav(nacti_csv(CONFIG["soubor_base"])), lut)
    df_akt = prirad_bucket(priprav(nacti_csv(CONFIG["soubor_aktualni"])), lut)
    df_rok = None
    if CONFIG["soubor_rok"]:
        df_rok = prirad_bucket(priprav(nacti_csv(CONFIG["soubor_rok"])), lut)

    porovnani = tabulka_porovnani(df_base, df_akt)
    kpi = kpi_blok(df_base, df_akt, df_rok)
    top = top_produkty(df_akt)
    mapovani_df = nacti_csv(CONFIG["soubor_mapovani"])

    export_xlsx(porovnani, df_base, df_akt, df_rok, top, mapovani_df, kpi, CONFIG["out_xlsx"])
    data = priprav_data_dashboard(porovnani, kpi, top, df_rok)
    export_html(data, CONFIG["out_html"])

    # ── Sanity-check log ──
    print("\n── SANITY CHECK ──")
    for df, lbl in [(df_base, CONFIG["label_base"]), (df_akt, CONFIG["label_aktualni"])]:
        s = sanity(df, lbl)
        ok = "OK" if abs(s["rozdil"]) < 1 else f"!!! ROZDÍL {s['rozdil']:.0f}"
        print(f"  [{lbl}] tržby {s['trzby_celkem']:,.0f} = po bucketech {s['trzby_po_bucketech']:,.0f}  [{ok}]"
              .replace(",", " "))
        print(f"            % bez známé marže: {s['pct_bez_marze']} %  |  % v 'Ostatní': {s['pct_nenaparovano']} %")
    print(f"\n  YoY tržby ({CONFIG['label_base']} → {CONFIG['label_aktualni']}): {kpi['yoy_trzby']:+.1f} %")
    print(f"  Výstupy: {CONFIG['out_xlsx']}  +  {CONFIG['out_html']}")
    print("=" * 70)


if __name__ == "__main__":
    sys.exit(main())
