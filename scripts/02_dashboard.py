"""
02_dashboard.py — Construction du classeur dashboard_maternite.xlsx (openpyxl)
==============================================================================

Entrée  : output/maternite_propre.csv (produit par 01_nettoyage.py)
Sortie  : dashboard_maternite.xlsx

Feuilles :
  Dashboard  : cartes KPI + 4 graphiques, mise en forme conditionnelle (seuils)
  Parametres : filtres (listes déroulantes) + table des seuils vert/orange/rouge
  Calculs    : uniquement des formules (COUNTIFS/SUMIFS/SUMPRODUCT/INDEX-MATCH)
               qui lisent le tableau structuré tbl_Donnees et les filtres
  Donnees    : données propres en tableau Excel structuré (tbl_Donnees)
  Notes      : définitions, numérateurs/dénominateurs, sources OMS / ODD

Les formules sont écrites avec les noms anglais (format de stockage d'Excel) :
Excel en français les affiche automatiquement NB.SI.ENS, SOMME.SI.ENS,
SOMMEPROD, INDEX/EQUIV, SIERREUR…

Usage : python scripts/02_dashboard.py
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.chart.title import Title
from openpyxl.chart.text import Text
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DFont, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

RACINE = Path(__file__).resolve().parents[1]
PROPRE = RACINE / "output" / "maternite_propre.csv"
SORTIE = RACINE / "dashboard_maternite.xlsx"

# --- Palette sobre (bleu ardoise + gris) et couleurs de statut accessibles ---
BLEU, BLEU_CLAIR, GRIS, GRIS_CLAIR, GRIS_TXT = "1F3B57", "DCE6F0", "595959", "F2F2F2", "7F7F7F"
SERIES = ["1F3B57", "5B8DB8", "B0B7BF", "C98B2B"]          # bleu foncé, bleu moyen, gris, ocre
STATUT = {  # (fond, texte) — contraste texte/fond > 4,5:1 ; le statut est AUSSI écrit en toutes lettres
    "Atteint": ("D5E8D4", "1E5631"),
    "Intermédiaire": ("FCE4C4", "7A4A00"),
    "Insuffisant": ("F6D0CF", "8B1A1A"),
}
ARIAL = "Arial"

T = "tbl_Donnees"
FILTRES = f"{T}[district],f_district,{T}[annee_cpn1],f_annee,{T}[tranche_age],f_age"


def col(c: str) -> str:
    return f"{T}[{c}]"


def nb(*crit: tuple[str, str]) -> str:
    """COUNTIFS filtré + critères supplémentaires [(colonne, critère_excel)]."""
    extra = "".join(f",{col(c)},{v}" for c, v in crit)
    return f"COUNTIFS({FILTRES}{extra})"


def font(**kw) -> Font:
    kw.setdefault("name", ARIAL)
    kw.setdefault("size", 10)
    return Font(**kw)


def fill(hex_: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_, end_color=hex_)


FIN = Side(style="thin", color="BFBFBF")
BORD = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)


# =============================================================================
# Indicateurs : code, libellé, unité/format, multiplicateur, sens, vert, rouge
#   sens « >= » : plus haut = mieux ; « <= » : plus bas = mieux ;
#   « intervalle » : vert si rouge <= valeur <= vert (césarienne 5–15 %).
# =============================================================================
INDIC = [
    # code, libellé carte, numérateur, dénominateur, mult, format, sens, vert, rouge, justification seuils
    ("CPN1T1", "CPN1 au 1er trimestre",
     nb(("cpn1_trimestre", '"1er trimestre"')), "N", 1, "0.0%", ">=", 0.80, 0.50,
     "OMS 2016 : 1er contact avant 12 SA. Pas de cible mondiale chiffrée, seuils programmatiques usuels (80 % et 50 %)."),
    ("CPN4", "CPN4+ (au moins 4 CPN)",
     nb(("cpn4_plus", '"oui"')), "N", 1, "0.0%", ">=", 0.90, 0.60,
     "Cible de couverture EWENE 2025 (OMS/UNICEF/UNFPA) : 90 % des femmes avec ≥ 4 CPN. Rouge < 60 %."),
    ("TPI3", "TPI3+ (≥ 3 doses SP)",
     nb(("tpi3_plus", '"oui"')), "N", 1, "0.0%", ">=", 0.80, 0.50,
     "OMS 2012/2022 : TPIp-SP ≥ 3 doses en zone de transmission ; cible de 80 % des plans paludisme (RBM/PNLP)."),
    ("ACCFS", "Accouchements en formation sanitaire",
     nb(("lieu_accouchement", '"Formation sanitaire"')), "N", 1, "0.0%", ">=", 0.90, 0.60,
     "Cible EWENE 2025 : 90 % de naissances assistées par du personnel qualifié (ODD 3.1.2). Rouge < 60 %."),
    ("CES", "Taux de césarienne",
     nb(("mode_accouchement", '"Césarienne"')), "N", 1, "0.0%", "intervalle", 0.15, 0.05,
     "OMS/UNFPA/UNICEF/AMDD 2009 : 5 à 15 %. Moins de 5 % : accès insuffisant (rouge). Plus de 15 % : surutilisation possible (orange)."),
    ("RMM", "Mortalité maternelle (/100 000 NV)",
     nb(("deces_maternel", '"oui"')), nb(("naissance_vivante", '"oui"')), 100000, "#,##0", "<=", 70, 140,
     "ODD 3.1 : < 70 pour 100 000 NV d'ici 2030 et aucun pays au-dessus de 140."),
    ("MORTI", "Taux de mortinatalité (‰ naissances)",
     nb(("mort_ne", '"oui"')), "N", 1000, '0.0" ‰"', "<=", 12, 24,
     "ENAP (OMS/UNICEF 2014) : ≤ 12 mort-nés pour 1 000 naissances d'ici 2030. Rouge au-dessus de 24."),
    ("FPN", "Faible poids de naissance (< 2 500 g)",
     nb(("faible_poids_naissance", '"oui"'), ("naissance_vivante", '"oui"')),
     f'{nb(("faible_poids_naissance", chr(34) + "oui" + chr(34)), ("naissance_vivante", chr(34) + "oui" + chr(34)))}'
     f'+{nb(("faible_poids_naissance", chr(34) + "non" + chr(34)), ("naissance_vivante", chr(34) + "oui" + chr(34)))}',
     1, "0.0%", "<=", 0.10, 0.15,
     "AMS 2012 : réduire de 30 % le faible poids de naissance d'ici 2025 (de 15 % à environ 10,5 %)."),
    ("CPON", "CPoN dans les 48 h",
     nb(("cpon_48h", '"oui"')), f'{nb(("cpon_48h", chr(34) + "oui" + chr(34)))}+{nb(("cpon_48h", chr(34) + "non" + chr(34)))}',
     1, "0.0%", ">=", 0.80, 0.50,
     "Cible EWENE 2025 : 80 % des mères et nouveau-nés avec soins postnatals dans les 2 jours. Rouge < 50 %."),
    ("PFPP", "PF post-partum (méthode adoptée)",
     f'N_PF-{nb(("pf_post_partum", chr(34) + "Aucune" + chr(34)))}', "N_PF", 1, "0.0%", ">=", 0.60, 0.30,
     "Pas de cible mondiale chiffrée (OMS 2013, PF du post-partum). Seuils indicatifs 60 % / 30 % à adapter au plan national."),
    ("NN7", "Mortalité néonatale précoce ≤ 7 j (‰ NV)",
     nb(("deces_neonatal_7j", '"oui"')), nb(("naissance_vivante", '"oui"')), 1000, '0.0" ‰"', "<=", 12, 24,
     "ODD 3.2 : mortalité néonatale (0 à 28 jours) de 12 pour 1 000 NV au plus d'ici 2030."),
]


def rich(size=900, bold=False, color=GRIS) -> RichText:
    cp = CharacterProperties(latin=DFont(typeface=ARIAL), sz=size, b=bold, solidFill=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def titre(txt: str) -> Title:
    cp = CharacterProperties(latin=DFont(typeface=ARIAL), sz=1050, b=True, solidFill=BLEU)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=txt)])
    t = Title(tx=Text(rich=RichText(p=[para])), overlay=False)
    return t


def styliser(ch, ytitle: str | None = None, pct=True):
    ch.roundedCorners = False
    ch.legend.overlay = False
    ch.legend.position = "b"
    ch.legend.txPr = rich()
    for ax in (ch.x_axis, ch.y_axis):
        ax.delete = False
        ax.txPr = rich()
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E3E3"))
    ch.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="BFBFBF"))
    ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    if pct:
        ch.y_axis.numFmt = "0%"
        ch.y_axis.number_format = "0%"
    if ytitle:
        ch.y_axis.title = ytitle
    ch.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))


def main() -> None:
    df = pd.read_csv(PROPRE, sep=";", encoding="utf-8-sig", dtype={"annee_cpn1": str})
    for c in ["date_cpn1", "date_accouchement"]:
        df[c] = pd.to_datetime(df[c])
    districts = sorted(df["district"].unique())
    annees = sorted(df["annee_cpn1"].unique())
    tranches = ["<18 ans", "18-24 ans", "25-34 ans", "35 ans et +"]
    complications = (df.loc[df["complication"] != "Aucune", "complication"]
                     .value_counts().index.tolist())

    wb = Workbook()
    wb._fonts[0] = font()  # police par défaut du classeur : Arial 10
    ws_d = wb.active
    ws_d.title = "Dashboard"
    ws_p = wb.create_sheet("Parametres")
    ws_c = wb.create_sheet("Calculs")
    ws_data = wb.create_sheet("Donnees")
    ws_n = wb.create_sheet("Notes")

    # ======================================================================
    # Donnees — tableau structuré
    # ======================================================================
    cols = list(df.columns)
    ws_data.append(cols)
    for row in df.itertuples(index=False):
        ws_data.append([None if (isinstance(v, float) and pd.isna(v)) or v is pd.NaT else
                        (v.to_pydatetime() if isinstance(v, pd.Timestamp) else v) for v in row])
    n = len(df) + 1
    tab = Table(displayName=T, ref=f"A1:{get_column_letter(len(cols))}{n}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws_data.add_table(tab)
    for j, c in enumerate(cols, 1):
        L = get_column_letter(j)
        ws_data.column_dimensions[L].width = max(10, min(28, len(c) + 3))
        if c.startswith("date_"):
            for r in range(2, n + 1):
                ws_data[f"{L}{r}"].number_format = "dd/mm/yyyy"
    for cell in ws_data[1]:
        cell.font = font(bold=True, color="FFFFFF")
    ws_data.freeze_panes = "B2"

    # ======================================================================
    # Parametres — filtres et seuils
    # ======================================================================
    p = ws_p
    p.column_dimensions["A"].width = 2
    p.column_dimensions["B"].width = 30
    p.column_dimensions["C"].width = 18
    for L, w in zip("DEFGHI", [3, 14, 12, 14, 3, 3]):
        p.column_dimensions[L].width = w
    p["B1"] = "Paramètres du tableau de bord"
    p["B1"].font = font(size=14, bold=True, color=BLEU)
    p["B2"] = "Choisissez une valeur dans les cellules jaunes (liste déroulante). « Tous » = pas de filtre."
    p["B2"].font = font(italic=True, color=GRIS_TXT)
    filtres = [("District", "Tous"), ("Année de cohorte (CPN1)", "Tous"), ("Tranche d'âge", "Tous")]
    listes = [["Tous"] + districts, ["Tous"] + annees, ["Tous"] + tranches]
    for i, ((lab, val), lst, L) in enumerate(zip(filtres, listes, "EFG")):
        r = 4 + i
        p[f"B{r}"] = lab
        p[f"B{r}"].font = font(bold=True)
        c = p[f"C{r}"]
        c.value = val
        c.fill = fill("FFF2CC")
        c.border = BORD
        c.font = font(bold=True, color=BLEU)
        c.alignment = Alignment(horizontal="center")
        p[f"{L}3"] = ["Districts", "Années", "Tranches"][i]
        p[f"{L}3"].font = font(bold=True, color=GRIS_TXT, size=9)
        for k, v in enumerate(lst):
            p[f"{L}{4 + k}"] = v
            p[f"{L}{4 + k}"].font = font(color=GRIS_TXT, size=9)
            p[f"{L}{4 + k}"].number_format = "@"
        dv = DataValidation(type="list", formula1=f"=${L}$4:${L}${3 + len(lst)}", allow_blank=False,
                            showErrorMessage=True, errorTitle="Valeur non valide",
                            error="Choisissez une valeur de la liste.")
        dv.add(c)
        p.add_data_validation(dv)
    p["C5"].number_format = "@"
    p["B8"] = "Analyse par cohorte : chaque femme est rattachée à l'année et au mois de sa CPN1."
    p["B8"].font = font(italic=True, size=9, color=GRIS_TXT)

    # Table des seuils
    r0 = 11
    p[f"B{r0 - 1}"] = "Seuils de la mise en forme conditionnelle (modifiables)"
    p[f"B{r0 - 1}"].font = font(size=12, bold=True, color=BLEU)
    hdr = ["Indicateur", "Code", "Sens", "Seuil vert", "Seuil rouge", "Justification / source"]
    for j, h in enumerate(hdr):
        c = p.cell(r0, 2 + j, h)
        c.font = font(bold=True, color="FFFFFF")
        c.fill = fill(BLEU)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    p.column_dimensions["C"].width = 18
    p.column_dimensions["G"].width = 95
    for i, ind in enumerate(INDIC):
        code, lab, _, _, mult, fmt, sens, vert, rouge, just = ind
        r = r0 + 1 + i
        vals = [lab, code, sens, vert, rouge, just]
        for j, v in enumerate(vals):
            c = p.cell(r, 2 + j, v)
            c.font = font(color="0000FF" if j in (3, 4) else "000000")
            c.border = BORD
            c.alignment = Alignment(vertical="center", wrap_text=(j == 5))
            if j in (3, 4):
                c.number_format = "0%" if mult == 1 else "0"
                c.fill = fill("FFF2CC")
        p.row_dimensions[r].height = 27
    p.cell(r0 + len(INDIC) + 2, 2,
           "Sens >= : vert si la valeur atteint le seuil vert, rouge sous le seuil rouge, orange entre les deux. "
           "Sens <= : l'inverse. Césarienne : vert entre 5 et 15 %, rouge en dessous, orange au-dessus.").font = font(italic=True, size=9, color=GRIS_TXT)
    SEUIL_PLAGE = f"Parametres!$C${r0 + 1}:$C${r0 + len(INDIC)}"

    def seuil(colL: str, code_cell: str) -> str:
        return (f"INDEX(Parametres!${colL}${r0 + 1}:${colL}${r0 + len(INDIC)},"
                f"MATCH({code_cell},{SEUIL_PLAGE},0))")

    # ======================================================================
    # Calculs — uniquement des formules
    # ======================================================================
    c = ws_c
    widths = {"A": 2, "B": 40, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 14, "I": 12, "J": 12}
    for L, w in widths.items():
        c.column_dimensions[L].width = w

    def h(cell, txt, size=12):
        c[cell] = txt
        c[cell].font = font(size=size, bold=True, color=BLEU)

    def entete(row, labels, start=2):
        for j, lab in enumerate(labels):
            x = c.cell(row, start + j, lab)
            x.font = font(bold=True, color="FFFFFF")
            x.fill = fill(BLEU)
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    h("B1", "Calculs", 14)
    c["B3"], c["B4"], c["B5"] = "Critère district", "Critère année", "Critère tranche d'âge"
    c["C3"] = '=IF(Parametres!$C$4="Tous","*",Parametres!$C$4)'
    c["C4"] = '=IF(Parametres!$C$5="Tous","*",TEXT(Parametres!$C$5,"0"))'
    c["C5"] = '=IF(Parametres!$C$6="Tous","*",Parametres!$C$6)'
    for nm, ref in [("f_district", "$C$3"), ("f_annee", "$C$4"), ("f_age", "$C$5")]:
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"Calculs!{ref}")
    c["D3"] = "« * » = joker (tous)"
    c["D3"].font = font(italic=True, size=9, color=GRIS_TXT)

    c["B7"] = "Effectif filtré (femmes suivies)"
    c["C7"] = f"={nb()}"
    c["B8"] = "Naissances vivantes"
    c["C8"] = f"={nb(('naissance_vivante', chr(34) + 'oui' + chr(34)))}"
    c["B9"] = "Femmes éligibles PF post-partum (hors décès maternel)"
    c["C9"] = f"=C7-{nb(('pf_post_partum', chr(34) + 'Sans objet' + chr(34)))}"
    c["B10"] = "Nombre moyen de CPN (SUMPRODUCT)"
    cond = (f'((f_district="*")+({col("district")}=f_district)>0)'
            f'*((f_annee="*")+({col("annee_cpn1")}=f_annee)>0)'
            f'*((f_age="*")+({col("tranche_age")}=f_age)>0)')
    c["C10"] = f"=IFERROR(SUMPRODUCT({cond}*{col('nombre_cpn')})/C7,\"\")"
    c["C10"].number_format = "0.0"
    for r in (7, 8, 9):
        c[f"C{r}"].number_format = "#,##0"
    wb.defined_names["N_PF"] = DefinedName("N_PF", attr_text="Calculs!$C$9")

    # --- Table des KPI --------------------------------------------------------
    h("B12", "1. Indicateurs clés (réagissent aux filtres)")
    entete(13, ["Indicateur", "Code", "Numérateur", "Dénominateur", "Valeur", "Seuil vert", "Seuil rouge", "Statut"])
    KPI_ROW = {}
    for i, ind in enumerate(INDIC):
        code, lab, num, den, mult, fmt, sens, vert, rouge, _ = ind
        r = 14 + i
        KPI_ROW[code] = r
        den_f = "C7" if den == "N" else ("C9" if den == "N_PF" else den)
        num_f = num.replace("N_PF", "C9")
        c[f"B{r}"] = lab
        c[f"C{r}"] = code
        c[f"D{r}"] = f"={num_f}"
        c[f"E{r}"] = f"={den_f}"
        c[f"F{r}"] = f'=IF(E{r}=0,"",D{r}/E{r}*{mult})'
        c[f"F{r}"].number_format = fmt
        c[f"G{r}"] = f"={seuil('E', f'C{r}')}"
        c[f"H{r}"] = f"={seuil('F', f'C{r}')}"
        for L in "GH":
            c[f"{L}{r}"].number_format = "0%" if mult == 1 else "0"
        s = f"{seuil('D', f'C{r}')}"
        c[f"I{r}"] = (f'=IF(F{r}="","",IF({s}=">=",IF(F{r}>=G{r},"Atteint",IF(F{r}<H{r},"Insuffisant","Intermédiaire")),'
                      f'IF({s}="<=",IF(F{r}<=G{r},"Atteint",IF(F{r}>H{r},"Insuffisant","Intermédiaire")),'
                      f'IF(F{r}<H{r},"Insuffisant",IF(F{r}<=G{r},"Atteint","Intermédiaire")))))')
        for L in "DE":
            c[f"{L}{r}"].number_format = "#,##0"
        for L in "BCDEFGHI":
            c[f"{L}{r}"].border = BORD
    c.column_dimensions["I"].width = 14
    last_kpi = 14 + len(INDIC) - 1

    # --- Évolution mensuelle -----------------------------------------------------
    rm = last_kpi + 3
    h(f"B{rm}", "2. CPN1 au 1er trimestre par mois (filtres district et âge)")
    entete(rm + 1, ["Mois"] + annees)
    mois = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]
    base_ma = f"{col('district')},f_district,{col('tranche_age')},f_age"
    for k, m in enumerate(mois):
        r = rm + 2 + k
        c[f"B{r}"] = m
        for j, a in enumerate(annees):
            L = get_column_letter(3 + j)
            crit = f'{base_ma},{col("annee_cpn1")},"{a}",{col("mois_cpn1")},{k + 1}'
            c[f"{L}{r}"] = (f'=IFERROR(COUNTIFS({crit},{col("cpn1_trimestre")},"1er trimestre")'
                            f'/COUNTIFS({crit}),0)')
            c[f"{L}{r}"].number_format = "0.0%"
    rm_end = rm + 13

    # --- Comparaison des districts ------------------------------------------------
    rd = rm_end + 3
    h(f"B{rd}", "3. Comparaison des districts (filtres année et âge ; district ignoré)")
    entete(rd + 1, ["District", "CPN4+", "Accouch. FS", "CPoN 48 h", "Effectif"])
    base_da = f"{col('annee_cpn1')},f_annee,{col('tranche_age')},f_age"
    for k, d in enumerate(districts):
        r = rd + 2 + k
        c[f"B{r}"] = d
        bd = f'{base_da},{col("district")},$B{r}'
        c[f"F{r}"] = f"=COUNTIFS({bd})"
        c[f"C{r}"] = f'=IFERROR(COUNTIFS({bd},{col("cpn4_plus")},"oui")/F{r},0)'
        c[f"D{r}"] = f'=IFERROR(COUNTIFS({bd},{col("lieu_accouchement")},"Formation sanitaire")/F{r},0)'
        c[f"E{r}"] = (f'=IFERROR(COUNTIFS({bd},{col("cpon_48h")},"oui")/'
                      f'(COUNTIFS({bd},{col("cpon_48h")},"oui")+COUNTIFS({bd},{col("cpon_48h")},"non")),0)')
        for L in "CDE":
            c[f"{L}{r}"].number_format = "0.0%"
        c[f"F{r}"].number_format = "#,##0"
    rd_end = rd + 1 + len(districts)
    rb = rd_end + 1
    c[f"B{rb}"] = "Meilleur district, accouchements en FS"
    c[f"C{rb}"] = f"=INDEX($B${rd + 2}:$B${rd_end},MATCH(MAX($D${rd + 2}:$D${rd_end}),$D${rd + 2}:$D${rd_end},0))"
    c[f"B{rb + 1}"] = "District le plus faible, accouchements en FS"
    c[f"C{rb + 1}"] = f"=INDEX($B${rd + 2}:$B${rd_end},MATCH(MIN($D${rd + 2}:$D${rd_end}),$D${rd + 2}:$D${rd_end},0))"
    BEST, WORST = f"Calculs!$C${rb}", f"Calculs!$C${rb + 1}"

    # --- Complications -------------------------------------------------------------
    rc = rb + 4
    h(f"B{rc}", "4. Complications obstétricales (tous filtres)")
    entete(rc + 1, ["Complication", "Nombre", "% des accouch.", "Décès mat."])
    for k, comp in enumerate(complications):
        r = rc + 2 + k
        c[f"B{r}"] = comp
        c[f"C{r}"] = f'={nb(("complication", f"$B{r}"))}'
        c[f"D{r}"] = f'=IF($C$7=0,0,C{r}/$C$7)'
        c[f"E{r}"] = f'={nb(("complication", f"$B{r}"), ("deces_maternel", chr(34) + "oui" + chr(34)))}'
        c[f"D{r}"].number_format = "0.0%"
    rc_end = rc + 1 + len(complications)

    # --- Lieu d'accouchement selon le nombre de CPN -------------------------------
    rl = rc_end + 3
    lieux = ["Formation sanitaire", "Domicile", "En route"]
    h(f"B{rl}", "5. Lieu d'accouchement selon le nombre de CPN (tous filtres)")
    entete(rl + 1, ["Nombre de CPN"] + lieux + ["Total", "% en FS", "Dist. moy. (km)"])
    groupes = [("1 CPN", "1"), ("2 CPN", "2"), ("3 CPN", "3"), ("4 CPN", "4"), ("5 CPN", "5"), ("6+ CPN", '">=6"')]
    for k, (lab, crit) in enumerate(groupes):
        r = rl + 2 + k
        c[f"B{r}"] = lab
        for j, li in enumerate(lieux):
            L = get_column_letter(3 + j)
            c[f"{L}{r}"] = f'={nb(("nombre_cpn", crit), ("lieu_accouchement", chr(34) + li + chr(34)))}'
        c[f"F{r}"] = f"=SUM(C{r}:E{r})"
        c[f"G{r}"] = f"=IF(F{r}=0,0,C{r}/F{r})"
        c[f"G{r}"].number_format = "0.0%"
        c[f"H{r}"] = (f'=IFERROR(SUMIFS({col("distance_fs_km")},{FILTERS_SUMIFS()},{col("nombre_cpn")},{crit})'
                      f'/{nb(("nombre_cpn", crit), ("distance_fs_km", chr(34) + "<>" + chr(34)))},"")')
        c[f"H{r}"].number_format = "0.0"
    rl_end = rl + 1 + len(groupes)

    # --- Lieu d'accouchement selon la distance --------------------------------------
    rk = rl_end + 3
    h(f"B{rk}", "6. Lieu d'accouchement et CPN selon la distance à la formation sanitaire (tous filtres)")
    entete(rk + 1, ["Distance", "Effectif", "% accouch. FS", "% CPN4+", "CPN moyen"])
    tranches_km = [("< 5 km", '">=0"', '"<5"'), ("5 à < 10 km", '">=5"', '"<10"'), ("≥ 10 km", '">=10"', '"<1000"')]
    for k, (lab, lo, hi) in enumerate(tranches_km):
        r = rk + 2 + k
        c[f"B{r}"] = lab
        dk = [("distance_fs_km", lo), ("distance_fs_km", hi)]
        c[f"C{r}"] = f"={nb(*dk)}"
        c[f"D{r}"] = f'=IF(C{r}=0,0,{nb(*dk, ("lieu_accouchement", chr(34) + "Formation sanitaire" + chr(34)))}/C{r})'
        c[f"E{r}"] = f'=IF(C{r}=0,0,{nb(*dk, ("cpn4_plus", chr(34) + "oui" + chr(34)))}/C{r})'
        c[f"F{r}"] = (f'=IF(C{r}=0,"",SUMIFS({col("nombre_cpn")},{FILTERS_SUMIFS()},'
                      f'{col("distance_fs_km")},{lo},{col("distance_fs_km")},{hi})/C{r})')
        for L in "DE":
            c[f"{L}{r}"].number_format = "0.0%"
        c[f"F{r}"].number_format = "0.0"
    rk_end = rk + 1 + len(tranches_km)
    c[f"B{rk_end + 2}"] = "Femmes sans distance renseignée exclues de la section 6."
    c[f"B{rk_end + 2}"].font = font(italic=True, size=9, color=GRIS_TXT)
    for row in c.iter_rows(min_row=3, max_row=rk_end, min_col=2, max_col=9):
        for x in row:
            if x.font.color is None or x.font.color.rgb in (None, "FF000000"):
                if not x.font.bold:
                    x.font = font()

    # ======================================================================
    # Dashboard
    # ======================================================================
    d = ws_d
    d.sheet_view.showGridLines = False
    card_w, gap_w = 6.3, 1.4
    ncol = 6 * 4 + 1
    d.column_dimensions["A"].width = 1.5
    for k in range(6):
        for j in range(3):
            d.column_dimensions[get_column_letter(2 + 4 * k + j)].width = card_w
        d.column_dimensions[get_column_letter(5 + 4 * k)].width = gap_w
    lastL = get_column_letter(ncol)
    d.merge_cells(f"B1:{lastL}1")
    d["B1"] = "Santé maternelle et néonatale : suivi des grossesses"
    d["B1"].font = font(size=16, bold=True, color="FFFFFF")
    d["B1"].fill = fill(BLEU)
    d["B1"].alignment = Alignment(vertical="center", indent=1)
    d.row_dimensions[1].height = 30
    d.merge_cells(f"B2:{lastL}2")
    d["B2"] = ('="District : "&Parametres!$C$4&"     Année : "&Parametres!$C$5'
               '&"     Âge : "&Parametres!$C$6&"     Effectif : "&TEXT(Calculs!$C$7,"# ##0")')
    d["B2"].font = font(size=9, color=GRIS)
    d["B2"].fill = fill(BLEU_CLAIR)
    d["B2"].alignment = Alignment(vertical="center", indent=1)
    d.row_dimensions[2].height = 18
    d.row_dimensions[3].height = 6

    cartes = [x[0] for x in INDIC] + ["EFF"]
    cible_txt = {}
    for ind in INDIC:
        code, _, _, _, mult, _, sens, *_ = ind
        r = KPI_ROW[code]
        f = '"0%"' if mult == 1 else '"0"'
        unit = "" if mult == 1 else (" /100 000" if mult == 100000 else " ‰")
        if sens == ">=":
            cible_txt[code] = f'="Cible ≥ "&TEXT(Calculs!$G${r},{f})&"{unit}"'
        elif sens == "<=":
            cible_txt[code] = f'="Cible ≤ "&TEXT(Calculs!$G${r},{f})&"{unit}"'
        else:
            cible_txt[code] = f'="Plage cible "&TEXT(Calculs!$H${r},{f})&" à "&TEXT(Calculs!$G${r},{f})'
    for idx, code in enumerate(cartes):
        blk, k = divmod(idx, 6)
        r = 4 + blk * 5
        L1, L3 = get_column_letter(2 + 4 * k), get_column_letter(4 + 4 * k)
        rng = lambda rr: f"{L1}{rr}:{L3}{rr}"  # noqa: E731
        for rr in range(r, r + 4):
            d.merge_cells(rng(rr))
            for jj in range(3):
                cell = d.cell(rr, 2 + 4 * k + jj)
                cell.fill = fill(GRIS_CLAIR)
        top = d[f"{L1}{r}"]
        val = d[f"{L1}{r + 1}"]
        stat = d[f"{L1}{r + 2}"]
        cib = d[f"{L1}{r + 3}"]
        if code == "EFF":
            top.value = "Femmes suivies"
            val.value = "=Calculs!$C$7"
            val.number_format = "#,##0"
            stat.value = '="Nb moyen de CPN : "&TEXT(Calculs!$C$10,"0.0")'
            cib.value = '="Naissances vivantes : "&TEXT(Calculs!$C$8,"# ##0")'
        else:
            r_k = KPI_ROW[code]
            ind = next(x for x in INDIC if x[0] == code)
            top.value = ind[1]
            val.value = f'=Calculs!$F${r_k}'
            val.number_format = ind[5]
            stat.value = f'=Calculs!$I${r_k}'
            cib.value = cible_txt[code]
            # Mise en forme conditionnelle : valeur + statut colorés selon le statut
            for nom, (bg, fg) in STATUT.items():
                rule = FormulaRule(formula=[f'Calculs!$I${r_k}="{nom}"'], fill=fill(bg),
                                   font=Font(name=ARIAL, color=fg, bold=True))
                d.conditional_formatting.add(f"{L1}{r + 1}:{L3}{r + 2}", rule)
        top.font = font(size=9, bold=True, color=GRIS)
        top.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        val.font = font(size=18, bold=True, color=BLEU)
        val.alignment = Alignment(horizontal="center", vertical="center")
        stat.font = font(size=9, bold=True, color=GRIS)
        stat.alignment = Alignment(horizontal="center", vertical="center")
        cib.font = font(size=8, color=GRIS_TXT)
        cib.alignment = Alignment(horizontal="center", vertical="center")
        d.row_dimensions[r].height = 28
        d.row_dimensions[r + 1].height = 30
        d.row_dimensions[r + 2].height = 15
        d.row_dimensions[r + 3].height = 14
        d.row_dimensions[r + 4].height = 6
    # Bandeau « faits saillants »
    rh = 14
    d.merge_cells(f"B{rh}:{lastL}{rh}")
    d[f"B{rh}"] = (f'="Accouchements en FS : meilleur district "&{BEST}&", plus faible "&{WORST}&"."'
                   )
    d[f"B{rh}"].font = font(size=9, italic=True, color=GRIS)
    d[f"B{rh}"].alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    d.row_dimensions[rh].height = 26

    # --- Graphiques -----------------------------------------------------------
    W, H = 12.0, 6.9  # cm (3 blocs de cartes ≈ 12,9 cm)

    lc = LineChart()
    lc.title = titre("CPN1 au 1er trimestre par mois")
    data = Reference(c, min_col=3, max_col=2 + len(annees), min_row=rm + 1, max_row=rm + 13)
    lc.add_data(data, titles_from_data=True)
    lc.set_categories(Reference(c, min_col=2, min_row=rm + 2, max_row=rm + 13))
    for s, colr in zip(lc.series, SERIES):
        s.graphicalProperties.line.solidFill = colr
        s.graphicalProperties.line.width = 28000
        s.smooth = False
        s.marker.symbol = "circle"
        s.marker.size = 5
        s.marker.graphicalProperties = GraphicalProperties(solidFill=colr, ln=LineProperties(solidFill=colr))
    lc.series[-1].graphicalProperties.line.dashStyle = "dash"  # 2e année en tirets (lisible sans couleur)
    styliser(lc)
    lc.y_axis.scaling.min = 0
    lc.width, lc.height = W, H
    d.add_chart(lc, "B16")

    bc = BarChart()
    bc.type = "col"
    bc.grouping = "clustered"
    bc.title = titre("Comparaison des districts")
    bc.add_data(Reference(c, min_col=3, max_col=5, min_row=rd + 1, max_row=rd_end), titles_from_data=True)
    bc.set_categories(Reference(c, min_col=2, min_row=rd + 2, max_row=rd_end))
    for s, colr in zip(bc.series, SERIES):
        s.graphicalProperties = GraphicalProperties(solidFill=colr, ln=LineProperties(noFill=True))
    bc.gapWidth = 60
    styliser(bc)
    bc.y_axis.scaling.min = 0
    bc.y_axis.scaling.max = 1
    bc.width, bc.height = W, H
    d.add_chart(bc, "N16")

    cc = BarChart()
    cc.type = "bar"
    cc.title = titre("Complications obstétricales (% des accouchements)")
    cc.add_data(Reference(c, min_col=4, min_row=rc + 1, max_row=rc_end), titles_from_data=True)
    cc.set_categories(Reference(c, min_col=2, min_row=rc + 2, max_row=rc_end))
    cc.series[0].graphicalProperties = GraphicalProperties(solidFill=SERIES[0], ln=LineProperties(noFill=True))
    cc.series[0].dLbls = DataLabelList()
    cc.series[0].dLbls.showVal = True
    cc.series[0].dLbls.numFmt = "0.0%"
    cc.series[0].dLbls.txPr = rich(800, bold=True, color="FFFFFF")
    cc.series[0].dLbls.dLblPos = "inEnd"  # étiquette dans la barre : jamais rognée
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(cc.series[0].dLbls, a, False)
    cc.gapWidth = 50
    styliser(cc)
    cc.legend = None
    cc.x_axis.scaling.orientation = "maxMin"  # plus fréquente en haut
    cc.y_axis.scaling.min = 0
    cc.width, cc.height = W, H
    d.add_chart(cc, "B31")

    sc = BarChart()
    sc.type = "col"
    sc.grouping = "percentStacked"
    sc.overlap = 100
    sc.title = titre("Lieu d'accouchement selon le nombre de CPN")
    sc.add_data(Reference(c, min_col=3, max_col=5, min_row=rl + 1, max_row=rl_end), titles_from_data=True)
    sc.set_categories(Reference(c, min_col=2, min_row=rl + 2, max_row=rl_end))
    for s, colr in zip(sc.series, [SERIES[0], SERIES[3], SERIES[2]]):
        s.graphicalProperties = GraphicalProperties(solidFill=colr, ln=LineProperties(solidFill="FFFFFF"))
    sc.gapWidth = 50
    styliser(sc)
    sc.width, sc.height = W, H
    d.add_chart(sc, "N31")

    rsrc = 46
    d.merge_cells(f"B{rsrc}:{lastL}{rsrc}")
    d[f"B{rsrc}"] = "Source : enquête KoboToolbox 2024-2025 (données fictives)."
    d[f"B{rsrc}"].font = font(size=8, italic=True, color=GRIS_TXT)

    # ======================================================================
    # Notes
    # ======================================================================
    nt = ws_n
    nt.sheet_view.showGridLines = False
    nt["B1"] = "Notes : définitions et sources des indicateurs"
    nt["B1"].font = font(size=14, bold=True, color=BLEU)
    for L, w in zip("ABCDEFG", [2, 30, 48, 36, 30, 28, 52]):
        nt.column_dimensions[L].width = w
    hdrs = ["Indicateur", "Définition", "Numérateur", "Dénominateur", "Seuils (vert / rouge)", "Source / référence"]
    NOTES = {
        "CPN1T1": ("Part des femmes enceintes dont la 1re consultation prénatale a eu lieu au 1er trimestre.",
                   "Femmes avec cpn1_trimestre = « 1er trimestre »", "Femmes suivies (cohorte filtrée)",
                   "OMS (2016), Recommandations sur les soins prénatals pour une expérience positive de la grossesse : 1er contact avant 12 SA."),
        "CPN4": ("Part des femmes ayant eu au moins 4 consultations prénatales.", "cpn4_plus = « oui »", "Femmes suivies",
                 "Indicateur de couverture OMS/Countdown 2030 ; cible EWENE 2025 (90 %). L'OMS 2016 recommande désormais 8 contacts."),
        "TPI3": ("Part des femmes ayant reçu au moins 3 doses de traitement préventif intermittent (SP).", "doses_tpi ≥ 3",
                 "Femmes suivies", "OMS, Lignes directrices paludisme (TPIp-SP, ≥ 3 doses à partir du 2e trimestre)."),
        "ACCFS": ("Part des accouchements ayant eu lieu dans une formation sanitaire.", "lieu = « Formation sanitaire »",
                  "Femmes suivies (accouchements)", "ODD 3.1.2 (naissances assistées par du personnel qualifié) ; cible EWENE 2025 : 90 %."),
        "CES": ("Part des accouchements par césarienne.", "mode = « Césarienne »", "Accouchements",
                "OMS/UNFPA/UNICEF/AMDD (2009), Surveillance des soins obstétricaux d'urgence (5 à 15 %) ; déclaration OMS 2015 sur les taux de césarienne."),
        "RMM": ("Décès maternels pour 100 000 naissances vivantes.", "deces_maternel = « oui »", "Naissances vivantes",
                "ODD 3.1 : RMM mondial < 70 / 100 000 NV d'ici 2030 ; aucun pays > 140. Petits effectifs : intervalle de confiance large."),
        "MORTI": ("Mort-nés (frais + macérés) pour 1 000 naissances totales.", "issue = mort-né frais ou macéré",
                  "Naissances totales (vivantes + mort-nés)", "Plan d'action « Chaque nouveau-né » (ENAP, OMS/UNICEF 2014) : ≤ 12 ‰ en 2030."),
        "FPN": ("Part des naissances vivantes pesées dont le poids est < 2 500 g.", "faible_poids = « oui » parmi les NV",
                "NV pesées (« Non pesé » exclu)", "Cibles mondiales de nutrition AMS 2012 (OMS) : réduction de 30 % du faible poids de naissance d'ici 2025."),
        "CPON": ("Part des femmes ayant eu une consultation postnatale dans les 48 h.", "cpon_48h = « oui »",
                 "Femmes vivantes après l'accouchement (« Sans objet » exclu)", "OMS (2022), Recommandations sur les soins postnatals ; cible EWENE 2025 : 80 %."),
        "PFPP": ("Part des femmes ayant adopté une méthode de planification familiale du post-partum (MAMA incluse).",
                 "pf_post_partum ≠ « Aucune »", "Femmes vivantes après l'accouchement",
                 "OMS (2013), Programmatic strategies for postpartum family planning ; pas de cible chiffrée mondiale."),
        "NN7": ("Décès néonatals précoces (≤ 7 jours) pour 1 000 naissances vivantes.", "deces_neonatal_7j = « oui »",
                "Naissances vivantes", "ODD 3.2 : mortalité néonatale ≤ 12 ‰ NV d'ici 2030 (la mortalité ≤ 7 j en est une partie)."),
    }
    for j, hh in enumerate(hdrs):
        x = nt.cell(3, 2 + j, hh)
        x.font = font(bold=True, color="FFFFFF")
        x.fill = fill(BLEU)
        x.alignment = Alignment(vertical="center", wrap_text=True)
    for i, ind in enumerate(INDIC):
        code, lab, *_ = ind
        r = 4 + i
        defi, num, den, src = NOTES[code]
        pr = r0 + 1 + i
        vals = [lab, defi, num, den, None, src]
        for j, v in enumerate(vals):
            x = nt.cell(r, 2 + j, v)
            x.font = font(size=9)
            x.alignment = Alignment(vertical="top", wrap_text=True)
            x.border = BORD
        f = '"0%"' if ind[4] == 1 else '"0"'
        nt.cell(r, 6).value = (f'=Parametres!$D${pr}&", vert "&TEXT(Parametres!$E${pr},{f})'
                               f'&", rouge "&TEXT(Parametres!$F${pr},{f})')
        nt.row_dimensions[r].height = 48
    rr = 4 + len(INDIC) + 1
    remarques = [
        "Méthode : cohorte de femmes suivies de la CPN1 à l'accouchement et au post-partum ; filtres année et mois = date de CPN1.",
        "Les indicateurs sont des proportions parmi les femmes suivies (données individuelles), et non des couvertures "
        "populationnelles : les grossesses attendues (feuille ref_structures du classeur source) seraient le dénominateur d'une couverture.",
        "Abréviations : CPN = consultation prénatale ; CPoN = consultation postnatale ; TPI = traitement préventif intermittent ; "
        "SP = sulfadoxine-pyriméthamine ; FS = formation sanitaire ; NV = naissance vivante ; PF = planification familiale ; "
        "EWENE = Every Woman Every Newborn Everywhere ; ENAP = Every Newborn Action Plan ; AMS = Assemblée mondiale de la santé.",
        "Données 100 % fictives générées pour un portfolio : aucun chiffre ne décrit une population réelle.",
    ]
    nt.cell(rr, 2, "Remarques").font = font(bold=True, color=BLEU)
    for k, t_ in enumerate(remarques):
        nt.merge_cells(start_row=rr + 1 + k, start_column=2, end_row=rr + 1 + k, end_column=7)
        x = nt.cell(rr + 1 + k, 2, t_)
        x.font = font(size=9)
        x.alignment = Alignment(wrap_text=True, vertical="top")
        nt.row_dimensions[rr + 1 + k].height = 26

    # ======================================================================
    # Mise en page A4 paysage
    # ======================================================================
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.5
        ws.oddFooter.center.text = "&A - page &P / &N"
        ws.oddFooter.center.font = "Arial"
        ws.oddFooter.center.size = 8
    d.page_setup.fitToHeight = 1
    d.print_area = f"A1:{lastL}{rsrc}"
    ws_data.print_title_rows = "1:1"
    ws_data.sheet_properties.pageSetUpPr.fitToPage = False
    ws_data.page_setup.scale = 55
    ws_p.freeze_panes = None
    for ws, colr in zip(wb.worksheets, [BLEU, "C98B2B", "7F7F7F", "7F7F7F", "5B8DB8"]):
        ws.sheet_properties.tabColor = colr
    d["B1"].comment = None
    wb.active = 0
    wb.properties.creator = "Ismaelkodjo"
    wb.properties.lastModifiedBy = "Ismaelkodjo"
    wb.properties.title = "Tableau de bord santé maternelle et néonatale"
    wb.calculation.fullCalcOnLoad = True  # Excel recalcule tout à l'ouverture
    wb.save(SORTIE)
    print(f"Classeur écrit : {SORTIE}")


def FILTERS_SUMIFS() -> str:
    return FILTRES


if __name__ == "__main__":
    main()
