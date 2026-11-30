"""
04_constats.py - Calcule les constats chiffrés cités dans le README.

Entrée  : output/maternite_propre.csv
Sortie  : output/constats.md (tableaux qui justifient chaque constat)

Usage : python scripts/04_constats.py
"""
from pathlib import Path

import pandas as pd

RACINE = Path(__file__).resolve().parents[1]
df = pd.read_csv(RACINE / "output" / "maternite_propre.csv", sep=";", encoding="utf-8-sig",
                 dtype={"annee_cpn1": str})
df["accouch_fs"] = df["lieu_accouchement"] == "Formation sanitaire"
df["cpn4"] = df["cpn4_plus"] == "oui"
df["cpn1_t1"] = df["cpn1_trimestre"] == "1er trimestre"


def pct(x: pd.Series) -> str:
    return f"{x.mean():.1%}".replace(".", ",")


sections = []

# 1. Distance à la formation sanitaire
d = df.dropna(subset=["distance_fs_km"]).copy()
d["distance"] = pd.cut(d["distance_fs_km"], [0, 5, 10, 1000], right=False,
                       labels=["moins de 5 km", "5 à 10 km", "10 km et plus"])
t1 = d.groupby("distance", observed=True).agg(
    effectif=("accouch_fs", "size"), accouch_fs=("accouch_fs", pct), cpn4=("cpn4", pct),
    cpn_moyen=("nombre_cpn", "mean")).round(2)
sections.append(("1. Distance, CPN et lieu d'accouchement", t1,
                 f"{len(df) - len(d)} femmes sans distance renseignée exclues."))

# 2. Nombre de CPN et lieu d'accouchement
g = df.assign(nb_cpn=df["nombre_cpn"].clip(upper=6).astype(int).astype(str).replace({"6": "6 et +"}))
t2 = g.groupby("nb_cpn").agg(effectif=("accouch_fs", "size"), accouch_fs=("accouch_fs", pct),
                             distance_moy_km=("distance_fs_km", "mean")).round(1)
sections.append(("2. Nombre de CPN et accouchement en formation sanitaire", t2, ""))

# 3. Écarts entre districts
t3 = df.groupby("district").agg(effectif=("accouch_fs", "size"), cpn1_t1=("cpn1_t1", pct),
                                cpn4=("cpn4", pct), accouch_fs=("accouch_fs", pct),
                                distance_mediane_km=("distance_fs_km", "median"))
sections.append(("3. Comparaison des districts", t3, ""))

# 4. Adolescentes et faible poids de naissance
nv = df[(df["naissance_vivante"] == "oui") & df["faible_poids_naissance"].isin(["oui", "non"])]
t4 = nv.groupby("tranche_age").agg(nv_pesees=("faible_poids_naissance", "size"),
                                   faible_poids=("faible_poids_naissance", lambda s: pct(s == "oui")))
sections.append(("4. Faible poids de naissance selon l'âge de la mère", t4,
                 "Naissances vivantes pesées uniquement."))

# 5. Mortalité maternelle
nv_tot = int((df["naissance_vivante"] == "oui").sum())
dm = df[df["deces_maternel"] == "oui"]
t5 = dm["complication"].value_counts().rename("deces_maternels").to_frame()
sections.append(("5. Décès maternels selon la complication principale", t5,
                 f"{len(dm)} décès pour {nv_tot} naissances vivantes, soit un RMM de "
                 f"{len(dm) / nv_tot * 1e5:.0f} pour 100 000."))

lignes = ["# Constats chiffrés (données propres, 4 500 femmes)", ""]
for titre, tab, note in sections:
    lignes += [f"## {titre}", "", tab.to_markdown(), ""]
    if note:
        lignes += [note, ""]
(RACINE / "output" / "constats.md").write_text("\n".join(lignes), encoding="utf-8")
print("\n".join(lignes))
