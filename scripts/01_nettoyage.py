"""
01_nettoyage.py — Nettoyage de l'export KoboToolbox brut (suivi des grossesses)
==============================================================================

Entrée  : data/projet2_maternite_brut_kobo.csv  (séparateur « ; », UTF-8 avec BOM)
          data/projet2_maternite.xlsx            (feuilles ref_structures et dictionnaire)
Sorties : output/maternite_propre.csv           (données nettoyées, UTF-8 BOM, « ; »)
          output/journal_corrections.csv        (une ligne par correction appliquée)
          output/rapport_qualite.md             (rapport qualité avant / après)

Règles appliquées (dans cet ordre) :
  1. Doublons : une soumission = un `_uuid`. On garde la première occurrence
     (plus petit `_id`) ; les doublons ne diffèrent que par `_id`/`_index`.
  2. Districts : suppression des espaces, harmonisation casse et accents puis
     rattachement à la liste officielle (ref_structures). Contrôle croisé :
     le district doit correspondre à celui de la structure (`code_fs`).
  3. Valeurs aberrantes (plages de plausibilité biologique) → valeur mise à vide
     et signalée dans `anomalies` (on ne devine jamais la vraie valeur) :
        âge < 12 ou > 55 ans ; hémoglobine hors 3–20 g/dL ;
        poids de naissance hors 400–6000 g.
     Les variables catégorielles saisies séparément (tranche_age, anemie,
     faible_poids_naissance) sont conservées car indépendantes de la valeur
     numérique erronée.
  4. Valeurs manquantes : on distingue
        - le manquant « structurel » (question non posée par le formulaire) →
          modalité explicite : « Non testée », « Sans objet », « Non pesé » ;
        - le vrai manquant (oubli de saisie) → « Non renseigné » pour le
          catégoriel, vide pour le numérique. Aucune imputation.
  5. Variables dérivées pour le tableau de bord Excel : annee_cpn1 (texte),
     mois_cpn1, tpi3_plus, naissance_vivante, mort_ne.

Usage : python scripts/01_nettoyage.py
"""
from __future__ import annotations

import unicodedata
from pathlib import Path

import pandas as pd

RACINE = Path(__file__).resolve().parents[1]
BRUT = RACINE / "data" / "projet2_maternite_brut_kobo.csv"
REF = RACINE / "data" / "projet2_maternite.xlsx"
SORTIE = RACINE / "output"

# Plages de plausibilité (consigne du projet)
PLAGES = {
    "age": (12, 55),
    "hemoglobine_g_dl": (3, 20),
    "poids_naissance_g": (400, 6000),
}
NUMERIQUES = ["age", "gestite", "parite", "distance_fs_km", "age_gestationnel_cpn1_sa",
              "nombre_cpn", "doses_tpi", "doses_td", "hemoglobine_g_dl",
              "poids_naissance_g", "apgar_5min"]
CAT_A_COMPLETER = ["statut_matrimonial", "niveau_instruction"]


def sans_accent(txt: str) -> str:
    """Minuscules, sans espaces superflus ni accents : 'MOKÉLA ' -> 'mokela'."""
    txt = unicodedata.normalize("NFKD", str(txt).strip().casefold())
    return "".join(c for c in txt if not unicodedata.combining(c))


def profil(df: pd.DataFrame) -> dict:
    """Indicateurs de qualité utilisés dans le rapport avant/après."""
    out = {
        "lignes": len(df),
        "doublons_uuid": int(df["_uuid"].duplicated().sum()),
        "districts_distincts": int(df["district"].nunique()),
    }
    for col, (lo, hi) in PLAGES.items():
        v = pd.to_numeric(df[col], errors="coerce")
        out[f"aberrant_{col}"] = int(((v < lo) | (v > hi)).sum())
    out["cellules_vides"] = int(df.isna().sum().sum())
    return out


def main() -> None:
    SORTIE.mkdir(exist_ok=True)
    brut = pd.read_csv(BRUT, sep=";", encoding="utf-8-sig", dtype=str)
    brut = brut.apply(lambda s: s.str.strip() if s.dtype == object else s).replace({"": pd.NA})
    # On garde le district non « strippé » pour mesurer l'anomalie d'origine
    brut["district"] = pd.read_csv(BRUT, sep=";", encoding="utf-8-sig", dtype=str)["district"]
    ref = pd.read_excel(REF, sheet_name="ref_structures")
    avant = profil(brut)
    vides_avant = brut.isna().sum()
    journal: list[dict] = []

    df = brut.copy()
    for c in NUMERIQUES + ["_id"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    # 1. Doublons ----------------------------------------------------------
    df = df.sort_values("_id")
    dup = df[df["_uuid"].duplicated(keep="first")]
    for _, r in dup.iterrows():
        journal.append({"_uuid": r["_uuid"], "variable": "(ligne)", "avant": f"_id={r['_id']}",
                        "apres": "supprimée", "regle": "doublon _uuid"})
    df = df.drop_duplicates("_uuid", keep="first").reset_index(drop=True)

    # 2. Districts ---------------------------------------------------------
    officiels = sorted(ref["district"].unique())
    correspondance = {sans_accent(d): d for d in officiels}
    nouv = df["district"].map(lambda x: correspondance.get(sans_accent(x)))
    if nouv.isna().any():
        raise ValueError(f"District inconnu : {df.loc[nouv.isna(), 'district'].unique()}")
    for i in df.index[df["district"] != nouv]:
        journal.append({"_uuid": df.at[i, "_uuid"], "variable": "district",
                        "avant": repr(df.at[i, "district"]), "apres": nouv[i],
                        "regle": "harmonisation casse/espaces/accents"})
    df["district"] = nouv
    district_fs = df["code_fs"].map(ref.set_index("code_fs")["district"])
    incoherents = int((district_fs != df["district"]).sum())

    # 3. Valeurs aberrantes ------------------------------------------------
    df["anomalies"] = ""
    for col, (lo, hi) in PLAGES.items():
        m = (df[col] < lo) | (df[col] > hi)
        for i in df.index[m]:
            journal.append({"_uuid": df.at[i, "_uuid"], "variable": col, "avant": df.at[i, col],
                            "apres": "vide", "regle": f"hors plage [{lo} ; {hi}]"})
        df.loc[m, "anomalies"] += f"{col} aberrant ; "
        df.loc[m, col] = pd.NA

    # 4. Valeurs manquantes ------------------------------------------------
    # 4a. Manquants structurels (sauts logiques du formulaire Kobo)
    regles_struct = [
        ("resultat_vih", df["test_vih_realise"] == "non", "Non testée"),
        ("allaitement_1ere_heure", df["issue_grossesse"] != "Naissance vivante", "Sans objet"),
        ("deces_neonatal_7j", df["issue_grossesse"] != "Naissance vivante", "Sans objet"),
        ("cpon_48h", df["deces_maternel"] == "oui", "Sans objet"),
        ("pf_post_partum", df["deces_maternel"] == "oui", "Sans objet"),
    ]
    struct_compte = {}
    for col, cond, lab in regles_struct:
        m = df[col].isna() & cond
        struct_compte[col] = (int(m.sum()), lab)
        df.loc[m, col] = lab
    # 4b. Vrais manquants catégoriels → « Non renseigné »
    for col in CAT_A_COMPLETER:
        m = df[col].isna()
        for i in df.index[m]:
            journal.append({"_uuid": df.at[i, "_uuid"], "variable": col, "avant": "vide",
                            "apres": "Non renseigné", "regle": "manquant (saisie)"})
        df.loc[m, col] = "Non renseigné"
    for col in ["distance_fs_km", "hemoglobine_g_dl"]:
        df.loc[df[col].isna() & ~df["anomalies"].str.contains(col), "anomalies"] += f"{col} manquant ; "
    df["anomalies"] = df["anomalies"].str.rstrip(" ;")

    # 5. Variables dérivées ------------------------------------------------
    d1 = pd.to_datetime(df["date_cpn1"])
    df["annee_cpn1"] = d1.dt.year.astype(str)          # texte : filtre « Tous » = joker *
    df["mois_cpn1"] = d1.dt.month
    df["tpi3_plus"] = (df["doses_tpi"] >= 3).map({True: "oui", False: "non"})
    df["naissance_vivante"] = (df["issue_grossesse"] == "Naissance vivante").map({True: "oui", False: "non"})
    df["mort_ne"] = df["issue_grossesse"].str.startswith("Mort-né").map({True: "oui", False: "non"})
    df["_index"] = range(1, len(df) + 1)

    apres = profil(df)
    vides_apres = df.isna().sum()

    # Contrôle externe : comparaison à la version propre fournie dans le classeur
    ref_propre = pd.read_excel(REF, sheet_name="suivi_grossesses").set_index("_uuid")
    cmp = df.set_index("_uuid").loc[ref_propre.index]
    def egal(a: pd.Series, b: pd.Series) -> pd.Series:
        """Égalité numérique si possible (30.0 == 30), textuelle sinon."""
        an, bn = pd.to_numeric(a, errors="coerce"), pd.to_numeric(b, errors="coerce")
        return (an == bn) | (a.astype(str).str.strip() == b.astype(str).str.strip())

    concord = {c: float(egal(cmp[c], ref_propre[c])[cmp[c].notna()].mean())
               for c in ["district", "age", "hemoglobine_g_dl", "poids_naissance_g", "tranche_age"]}

    # Sorties --------------------------------------------------------------
    df.to_csv(SORTIE / "maternite_propre.csv", sep=";", index=False, encoding="utf-8-sig")
    jr = pd.DataFrame(journal)
    jr.to_csv(SORTIE / "journal_corrections.csv", sep=";", index=False, encoding="utf-8-sig")

    lignes = [
        "# Rapport qualité — suivi des grossesses (export KoboToolbox)",
        "",
        "> Données 100 % fictives. Généré par `scripts/01_nettoyage.py`.",
        "",
        "## Synthèse avant / après",
        "",
        "| Contrôle | Avant | Après |",
        "|---|---:|---:|",
        f"| Lignes | {avant['lignes']:,} | {apres['lignes']:,} |".replace(",", " "),
        f"| Doublons sur `_uuid` | {avant['doublons_uuid']} | {apres['doublons_uuid']} |",
        f"| Libellés de district distincts (attendu : 6) | {avant['districts_distincts']} | {apres['districts_distincts']} |",
        f"| Âge hors 12–55 ans | {avant['aberrant_age']} | {apres['aberrant_age']} |",
        f"| Hémoglobine hors 3–20 g/dL | {avant['aberrant_hemoglobine_g_dl']} | {apres['aberrant_hemoglobine_g_dl']} |",
        f"| Poids de naissance hors 400–6000 g | {avant['aberrant_poids_naissance_g']} | {apres['aberrant_poids_naissance_g']} |",
        f"| Cellules vides (toutes colonnes) | {avant['cellules_vides']:,} | {apres['cellules_vides']:,} |".replace(",", " "),
        "",
        f"Contrôle croisé district ↔ structure (`code_fs`, ref_structures) : **{incoherents} incohérence**.",
        "",
        "## 1. Doublons",
        f"{len(dup)} soumissions envoyées deux fois (même `_uuid`, contenu identique hormis `_id`/`_index`). "
        "La première occurrence (plus petit `_id`) est conservée.",
        "",
        "## 2. Districts mal orthographiés",
        "| Libellé brut | Libellé corrigé | Lignes |",
        "|---|---|---:|",
    ]
    dist = jr[jr["variable"] == "district"].groupby(["avant", "apres"]).size().reset_index(name="n")
    lignes += [f"| `{r.avant}` | {r.apres} | {r.n} |" for r in dist.sort_values("n", ascending=False).itertuples()]
    lignes += ["", "## 3. Valeurs aberrantes (mises à vide, signalées dans la colonne `anomalies`)",
               "| Variable | Valeur saisie | Règle |", "|---|---:|---|"]
    ab = jr[jr["regle"].str.startswith("hors plage")]
    lignes += [f"| {r.variable} | {r.avant:g} | {r.regle} |" for r in ab.itertuples()]
    lignes += ["", "## 4. Valeurs manquantes", "",
               "| Variable | Vides avant | Traitement | Vides après |", "|---|---:|---|---:|"]
    trait = {
        "statut_matrimonial": "« Non renseigné »", "niveau_instruction": "« Non renseigné »",
        "distance_fs_km": "laissé vide (pas d'imputation), signalé", "hemoglobine_g_dl": "laissé vide, signalé",
        "poids_naissance_g": "vide = nouveau-né non pesé (cf. `faible_poids_naissance` = « Non pesé »)",
    }
    for col, (n, lab) in struct_compte.items():
        trait[col] = f"structurel → « {lab} » ({n})"
    for col in vides_avant[vides_avant > 0].index:
        lignes.append(f"| {col} | {vides_avant[col]} | {trait.get(col, '')} | {vides_apres.get(col, 0)} |")
    lignes += ["",
               "Les manquants **structurels** proviennent des sauts logiques du formulaire (ex. pas d'allaitement "
               "à évaluer pour un mort-né) : ce ne sont pas des erreurs, ils reçoivent une modalité explicite "
               "pour ne pas fausser les dénominateurs. La colonne « Vides après » inclut les valeurs aberrantes "
               "mises à vide à l'étape 3 et exclut les doublons supprimés. Les autres sont de vrais oublis de saisie (~1,5 %) : "
               "ils sont exclus des calculs concernés, sans imputation.",
               "",
               "## 5. Contrôle de concordance avec la version propre de référence",
               "Sur les valeurs non vides, part identique à la feuille `suivi_grossesses` du classeur fourni :",
               ""]
    lignes += [f"- `{c}` : {v:.1%}" for c, v in concord.items()]
    lignes += ["", f"Journal détaillé : `output/journal_corrections.csv` ({len(jr)} corrections)."]
    (SORTIE / "rapport_qualite.md").write_text("\n".join(lignes) + "\n", encoding="utf-8")
    print(f"OK : {len(df)} lignes propres, {len(jr)} corrections journalisées.")
    print("avant", avant)
    print("apres", apres)
    print("concordance", concord)


if __name__ == "__main__":
    main()
