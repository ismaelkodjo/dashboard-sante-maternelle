"""
03_verification.py — Contrôle croisé Excel (recalculé par LibreOffice) ↔ pandas.

Prérequis : output/lo_resultats.json produit par lo_recalc.py (Python de LibreOffice).
Pour chacun des 4 scénarios de filtres, recalcule les 11 indicateurs en pandas à partir
de output/maternite_propre.csv et compare à la valeur des formules Excel.
Écrit output/verification.md et sort en erreur si un écart > 1e-9 est trouvé.

Usage : python scripts/03_verification.py
"""
import json
import sys
from pathlib import Path

import pandas as pd

RACINE = Path(__file__).resolve().parents[1]
df = pd.read_csv(RACINE / "output" / "maternite_propre.csv", sep=";", encoding="utf-8-sig",
                 dtype={"annee_cpn1": str})
lo = json.loads((RACINE / "output" / "lo_resultats.json").read_text(encoding="utf-8"))


def kpis(s: pd.DataFrame) -> dict:
    nv = s[s.naissance_vivante == "oui"]
    pes = nv[nv.faible_poids_naissance.isin(["oui", "non"])]
    cp = s[s.cpon_48h.isin(["oui", "non"])]
    pf = s[s.pf_post_partum != "Sans objet"]
    return {
        "CPN1T1": (s.cpn1_trimestre == "1er trimestre").mean(),
        "CPN4": (s.cpn4_plus == "oui").mean(),
        "TPI3": (s.doses_tpi >= 3).mean(),
        "ACCFS": (s.lieu_accouchement == "Formation sanitaire").mean(),
        "CES": (s.mode_accouchement == "Césarienne").mean(),
        "RMM": (s.deces_maternel == "oui").sum() / len(nv) * 1e5,
        "MORTI": s.issue_grossesse.str.startswith("Mort-né").mean() * 1000,
        "FPN": (pes.faible_poids_naissance == "oui").mean(),
        "CPON": (cp.cpon_48h == "oui").mean(),
        "PFPP": (pf.pf_post_partum != "Aucune").mean(),
        "NN7": (nv.deces_neonatal_7j == "oui").sum() / len(nv) * 1000,
    }


lignes = ["# Vérification : formules Excel (recalcul LibreOffice) vs pandas", "",
          "| Filtres (district / année / âge) | Indicateur | Excel | pandas | Écart |", "|---|---|---:|---:|---:|"]
ecart_max, n_err = 0.0, 0
for sc in lo:
    d, a, t = sc["filtres"]
    s = df
    if d != "Tous":
        s = s[s.district == d]
    if a != "Tous":
        s = s[s.annee_cpn1 == a]
    if t != "Tous":
        s = s[s.tranche_age == t]
    ref = kpis(s)
    n_err += len(sc["erreurs"])
    for k, v in ref.items():
        e = abs(sc["kpi"][k] - v)
        ecart_max = max(ecart_max, e)
        lignes.append(f"| {d} / {a} / {t} (n={len(s)}) | {k} | {sc['kpi'][k]:.6g} | {v:.6g} | {e:.1e} |")
lignes += ["", f"**Formules évaluées par scénario : {lo[0]['formules']} — erreurs de formule : {n_err} — "
           f"écart maximal Excel/pandas : {ecart_max:.1e}.**"]
(RACINE / "output" / "verification.md").write_text("\n".join(lignes) + "\n", encoding="utf-8")
print(f"erreurs={n_err} ecart_max={ecart_max:.2e}")
sys.exit(0 if n_err == 0 and ecart_max < 1e-9 else 1)
