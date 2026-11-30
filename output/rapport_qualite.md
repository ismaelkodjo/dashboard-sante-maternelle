# Rapport qualité — suivi des grossesses (export KoboToolbox)

> Données 100 % fictives. Généré par `scripts/01_nettoyage.py`.

## Synthèse avant / après

| Contrôle | Avant | Après |
|---|---:|---:|
| Lignes | 4 545 | 4 500 |
| Doublons sur `_uuid` | 45 | 0 |
| Libellés de district distincts (attendu : 6) | 25 | 6 |
| Âge hors 12–55 ans | 5 | 0 |
| Hémoglobine hors 3–20 g/dL | 5 | 0 |
| Poids de naissance hors 400–6000 g | 5 | 0 |
| Cellules vides (toutes colonnes) | 1 761 | 688 |

Contrôle croisé district ↔ structure (`code_fs`, ref_structures) : **0 incohérence**.

## 1. Doublons
45 soumissions envoyées deux fois (même `_uuid`, contenu identique hormis `_id`/`_index`). La première occurrence (plus petit `_id`) est conservée.

## 2. Districts mal orthographiés
| Libellé brut | Libellé corrigé | Lignes |
|---|---|---:|
| `' Bandiala '` | Bandiala | 16 |
| `' Niafara '` | Niafara | 13 |
| `'dabaro'` | Dabaro | 10 |
| `'TIORONSO'` | Tioronso | 9 |
| `'NIAFARA'` | Niafara | 9 |
| `'bandiala'` | Bandiala | 8 |
| `' Dabaro '` | Dabaro | 7 |
| `' Sikoura '` | Sikoura | 7 |
| `'MOKÉLA'` | Mokéla | 7 |
| `'BANDIALA'` | Bandiala | 6 |
| `'DABARO'` | Dabaro | 6 |
| `' Mokéla '` | Mokéla | 5 |
| `'sikoura'` | Sikoura | 5 |
| `'SIKOURA'` | Sikoura | 4 |
| `'niafara'` | Niafara | 4 |
| `'Mokela'` | Mokéla | 3 |
| `' Tioronso '` | Tioronso | 3 |
| `'mokéla'` | Mokéla | 3 |
| `'tioronso'` | Tioronso | 2 |

## 3. Valeurs aberrantes (mises à vide, signalées dans la colonne `anomalies`)
| Variable | Valeur saisie | Règle |
|---|---:|---|
| age | 99 | hors plage [12 ; 55] |
| age | 62 | hors plage [12 ; 55] |
| age | 99 | hors plage [12 ; 55] |
| age | 9 | hors plage [12 ; 55] |
| age | 62 | hors plage [12 ; 55] |
| hemoglobine_g_dl | 45 | hors plage [3 ; 20] |
| hemoglobine_g_dl | 110 | hors plage [3 ; 20] |
| hemoglobine_g_dl | 0 | hors plage [3 ; 20] |
| hemoglobine_g_dl | 45 | hors plage [3 ; 20] |
| hemoglobine_g_dl | 110 | hors plage [3 ; 20] |
| poids_naissance_g | 150 | hors plage [400 ; 6000] |
| poids_naissance_g | 32000 | hors plage [400 ; 6000] |
| poids_naissance_g | 32000 | hors plage [400 ; 6000] |
| poids_naissance_g | 32000 | hors plage [400 ; 6000] |
| poids_naissance_g | 32000 | hors plage [400 ; 6000] |

## 4. Valeurs manquantes

| Variable | Vides avant | Traitement | Vides après |
|---|---:|---|---:|
| statut_matrimonial | 74 | « Non renseigné » | 0 |
| niveau_instruction | 65 | « Non renseigné » | 0 |
| distance_fs_km | 66 | laissé vide (pas d'imputation), signalé | 66 |
| hemoglobine_g_dl | 65 | laissé vide, signalé | 70 |
| resultat_vih | 653 | structurel → « Non testée » (643) | 0 |
| poids_naissance_g | 548 | vide = nouveau-né non pesé (cf. `faible_poids_naissance` = « Non pesé ») | 547 |
| allaitement_1ere_heure | 126 | structurel → « Sans objet » (124) | 0 |
| deces_neonatal_7j | 126 | structurel → « Sans objet » (124) | 0 |
| cpon_48h | 19 | structurel → « Sans objet » (19) | 0 |
| pf_post_partum | 19 | structurel → « Sans objet » (19) | 0 |

Les manquants **structurels** proviennent des sauts logiques du formulaire (ex. pas d'allaitement à évaluer pour un mort-né) : ce ne sont pas des erreurs, ils reçoivent une modalité explicite pour ne pas fausser les dénominateurs. La colonne « Vides après » inclut les valeurs aberrantes mises à vide à l'étape 3 et exclut les doublons supprimés. Les autres sont de vrais oublis de saisie (~1,5 %) : ils sont exclus des calculs concernés, sans imputation.

## 5. Contrôle de concordance avec la version propre de référence
Sur les valeurs non vides, part identique à la feuille `suivi_grossesses` du classeur fourni :

- `district` : 100.0%
- `age` : 100.0%
- `hemoglobine_g_dl` : 100.0%
- `poids_naissance_g` : 100.0%
- `tranche_age` : 100.0%

Journal détaillé : `output/journal_corrections.csv` (324 corrections).
