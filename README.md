# Tableau de bord de la santé maternelle et néonatale (Excel)

**[Ouvrir le tableau de bord interactif](https://ismaelkodjo.github.io/dashboard-sante-maternelle/)** | **[Voir la capture Excel](output/capture_dashboard.png)** | **[Télécharger le classeur Excel](https://github.com/ismaelkodjo/dashboard-sante-maternelle/raw/main/dashboard_maternite.xlsx)**

Projet portfolio : d'un export KoboToolbox brut à un tableau de bord Excel interactif qui suit 11 indicateurs de santé maternelle et néonatale, filtrables par district, année et tranche d'âge.

> Les données sont **100 % fictives**. Districts, structures et personnes sont inventés. Aucun chiffre ne décrit une population réelle.

![Aperçu du tableau de bord](output/capture_dashboard.png)

## Contexte

Six districts sanitaires suivent 4 500 femmes enceintes de leur première consultation prénatale (CPN1, 2024-2025) jusqu'à l'accouchement et au post-partum. Les données sont collectées sur tablette avec KoboToolbox par dix enquêteurs.

L'export brut contient les défauts habituels d'une collecte terrain : soumissions envoyées deux fois, noms de districts saisis de plusieurs façons, valeurs impossibles et cellules vides. L'objectif est de produire un outil que l'équipe de district peut utiliser sans Python : un seul fichier Excel, des filtres en liste déroulante et des indicateurs colorés selon les cibles internationales.

## Contenu du dossier

```
excel/
├── data/
│   ├── projet2_maternite_brut_kobo.csv    export Kobo brut (« ; », UTF-8 BOM)
│   └── projet2_maternite.xlsx             référentiel, dictionnaire, LISEZ_MOI
├── scripts/
│   ├── 01_nettoyage.py                    nettoyage + rapport qualité
│   ├── 02_dashboard.py                    construction du classeur (openpyxl)
│   ├── lo_recalc.py                       recalcul LibreOffice et recherche d'erreurs
│   ├── 03_verification.py                 comparaison Excel / pandas
│   ├── 04_constats.py                     chiffres cités dans ce README
│   └── 05_page_web.py                     version web interactive (docs/index.html)
├── output/
│   ├── maternite_propre.csv               données nettoyées
│   ├── journal_corrections.csv            une ligne par correction
│   ├── rapport_qualite.md                 qualité avant / après
│   ├── verification.md                    44 contrôles Excel vs pandas
│   ├── constats.md                        tableaux des constats
│   └── capture_dashboard.png
├── docs/index.html                        tableau de bord web (GitHub Pages)
├── dashboard_maternite.xlsx               le livrable
├── GUIDE.md                               ajouter un TCD et des segments
└── README.md
```

## Méthode

### 1. Nettoyage (Python, pandas)

`scripts/01_nettoyage.py` applique des règles documentées et journalise chaque correction (`output/journal_corrections.csv`).

| Contrôle | Avant | Après |
|---|---:|---:|
| Lignes | 4 545 | 4 500 |
| Doublons sur `_uuid` | 45 | 0 |
| Libellés de district différents (6 attendus) | 25 | 6 |
| Âge hors 12-55 ans | 5 | 0 |
| Hémoglobine hors 3-20 g/dL | 5 | 0 |
| Poids de naissance hors 400-6 000 g | 5 | 0 |

Choix principaux :

- **Doublons** : on garde la première soumission. Les deux copies ne diffèrent que par `_id`.
- **Districts** : on supprime espaces, majuscules et accents, puis on rattache chaque libellé à la liste officielle. Un contrôle croisé avec le code de la structure (`code_fs`) ne trouve aucune incohérence.
- **Valeurs aberrantes** : elles sont vidées et signalées dans une colonne `anomalies`. On ne devine pas la vraie valeur.
- **Valeurs manquantes** : on sépare les sauts logiques du formulaire (pas d'allaitement à évaluer pour un mort-né, pas de résultat VIH sans test) des vrais oublis. Les premiers reçoivent une modalité explicite (« Sans objet », « Non testée ») pour ne pas fausser les dénominateurs. Les seconds (environ 1,5 %) restent vides ou passent à « Non renseigné », sans imputation.

Le résultat concorde à 100 % avec la version propre de référence fournie dans `projet2_maternite.xlsx`. Le détail est dans `output/rapport_qualite.md`.

### 2. Classeur Excel (openpyxl)

`scripts/02_dashboard.py` génère `dashboard_maternite.xlsx` :

| Onglet | Rôle |
|---|---|
| **Dashboard** | 12 cartes d'indicateurs, 4 graphiques, couleurs vert / orange / rouge selon les seuils |
| **Parametres** | 3 listes déroulantes (district, année, tranche d'âge, avec « Tous ») et la table des seuils, modifiable |
| **Calculs** | uniquement des formules : NB.SI.ENS, SOMME.SI.ENS, SOMMEPROD, INDEX/EQUIV, SIERREUR |
| **Donnees** | les 4 500 lignes propres dans un tableau structuré `tbl_Donnees` |
| **Notes** | définition, numérateur, dénominateur, seuils et source de chaque indicateur |

Quelques choix techniques :

- Le filtre « Tous » est traduit en joker `*` dans les critères de NB.SI.ENS. Une seule formule sert donc pour tous les cas de filtre.
- Les formules lisent le tableau par ses noms de colonnes (`tbl_Donnees[district]`). Ajouter des lignes au tableau met tout le tableau de bord à jour.
- Aucune fonction récente (RECHERCHEX, FILTRE) : le fichier fonctionne aussi sous Excel 2013 et LibreOffice.
- Les couleurs ne sont pas le seul repère : chaque carte affiche aussi le statut en toutes lettres (Atteint, Intermédiaire, Insuffisant). La palette est sobre (bleu ardoise, gris, ocre), la police est Arial et chaque onglet s'imprime en A4 paysage.

### 3. Vérification

- `scripts/lo_recalc.py` ouvre le classeur dans LibreOffice, applique quatre combinaisons de filtres et recalcule. Résultat : **235 formules, 0 erreur** dans chaque cas.
- `scripts/03_verification.py` recalcule les 11 indicateurs en pandas pour ces quatre combinaisons et compare : **44 contrôles, écart nul** (`output/verification.md`).

## Indicateurs

| Indicateur | Valeur (tous filtres) | Cible | Statut |
|---|---:|---|---|
| CPN1 au 1er trimestre | 41,4 % | ≥ 80 % (seuil programmatique) | Insuffisant |
| CPN4+ | 64,1 % | ≥ 90 % (EWENE 2025) | Intermédiaire |
| TPI3+ | 66,5 % | ≥ 80 % (plans paludisme) | Intermédiaire |
| Accouchements en formation sanitaire | 82,5 % | ≥ 90 % (EWENE 2025, ODD 3.1.2) | Intermédiaire |
| Taux de césarienne | 6,4 % | 5 à 15 % (OMS 2009) | Atteint |
| Ratio de mortalité maternelle | 434 / 100 000 NV | < 70 (ODD 3.1) | Insuffisant |
| Mortinatalité | 27,6 ‰ naissances | ≤ 12 ‰ (ENAP 2030) | Insuffisant |
| Faible poids de naissance | 14,5 % | ≤ 10 % (cible AMS 2025) | Intermédiaire |
| CPoN dans les 48 h | 62,9 % | ≥ 80 % (EWENE 2025) | Intermédiaire |
| PF post-partum | 41,7 % | ≥ 60 % (seuil indicatif) | Intermédiaire |
| Mortalité néonatale précoce (≤ 7 j) | 15,1 ‰ NV | ≤ 12 ‰ (ODD 3.2) | Intermédiaire |

Les définitions complètes et les références sont dans l'onglet **Notes**. Les seuils se modifient dans l'onglet **Parametres**.

## Constats

Tous les chiffres viennent de `scripts/04_constats.py` (tableaux complets dans `output/constats.md`). Il s'agit d'associations observées dans une cohorte, pas de liens de cause à effet.

1. **La distance freine à la fois le suivi prénatal et l'accouchement en formation sanitaire.** Les femmes à moins de 5 km accouchent en formation sanitaire dans 85,2 % des cas et 69,4 % ont au moins 4 CPN. Au-delà de 10 km, ces taux tombent à 77,8 % et 52,1 % (815 femmes).

2. **Plus de CPN, plus d'accouchements en formation sanitaire.** Avec une seule CPN, 59,5 % des femmes accouchent en formation sanitaire, contre 95,9 % avec 6 CPN ou plus. Les femmes avec une seule CPN vivent en moyenne à 8,4 km de la structure, contre 4,4 km pour celles qui en ont 6 ou plus. La distance explique donc en partie les deux phénomènes.

3. **Mokéla est le district le plus en retard.** Il a seulement 35,7 % de CPN4+ et 69,7 % d'accouchements en formation sanitaire, contre 81,3 % et 90,9 % à Dabaro. C'est aussi le district où la distance médiane est la plus grande (6,6 km contre 3,7 km).

4. **Les adolescentes ont deux fois plus de bébés de faible poids.** Chez les mères de moins de 18 ans, 27,2 % des naissances vivantes pesées font moins de 2 500 g. Pour les autres tranches d'âge, ce taux est compris entre 12,7 % et 14,6 %.

5. **La mortalité maternelle reste très au-dessus de la cible ODD.** Avec 19 décès pour 4 376 naissances vivantes, le ratio atteint 434 pour 100 000, six fois la cible de 70. Dystocie (7 décès) et hémorragie du post-partum (5) sont les premières complications en cause.

## Limites

- **Données fictives** : les relations observées ont été générées par simulation. Elles illustrent la démarche et ne doivent pas être citées comme résultats.
- **Proportions, pas couvertures** : les taux portent sur les femmes suivies, pas sur toutes les grossesses du district. Les grossesses attendues de `ref_structures` permettraient de calculer de vraies couvertures.
- **Petits effectifs** : 19 décès maternels au total. Avec des filtres, le ratio de mortalité maternelle peut reposer sur 0 ou 1 décès. Il faut le lire avec un intervalle de confiance, que le tableau de bord ne montre pas.
- **Biais de sélection** : seules les femmes venues au moins une fois en CPN sont suivies. Celles qui n'ont jamais consulté, souvent les plus éloignées, manquent.
- **Pas d'ajustement** : les constats sont des comparaisons simples. Distance, milieu, instruction et district sont liés entre eux. Une régression logistique serait nécessaire pour isoler l'effet de chacun.
- **Graphique mensuel** : il compare 2024 et 2025 et ne réagit pas au filtre année.
- **Vérification** : les formules ont été recalculées et contrôlées avec LibreOffice. Le fichier est réglé pour tout recalculer à l'ouverture dans Excel, mais l'affichage peut légèrement différer.

## Compétences mobilisées

- **KoboToolbox** : lecture d'un export brut (`_uuid`, `_submission_time`, sauts logiques du formulaire), contrôle qualité d'une collecte mobile.
- **Python** : pandas pour le nettoyage et les contrôles, openpyxl pour générer un classeur complet (tableau structuré, validation de données, mise en forme conditionnelle, graphiques, mise en page), API UNO de LibreOffice pour le recalcul automatisé.
- **Excel avancé** : NB.SI.ENS avec joker, SOMME.SI.ENS, SOMMEPROD, INDEX/EQUIV, noms définis, références structurées, listes déroulantes, mise en forme conditionnelle par formule, graphiques (courbes, histogrammes groupés et empilés 100 %). Le guide `GUIDE.md` couvre en plus TCD, segments et chronologie.
- **Santé publique** : indicateurs de santé maternelle et néonatale (OMS, ODD 3.1 et 3.2, EWENE, ENAP), choix des dénominateurs, lecture critique des taux sur petits effectifs.

## Reproduire

Prérequis : Python 3 avec pandas, openpyxl et tabulate ; LibreOffice pour l'étape de vérification.

```powershell
python scripts/01_nettoyage.py
```

```powershell
python scripts/02_dashboard.py
```

```powershell
& "C:\Program Files\LibreOffice\program\python.exe" scripts/lo_recalc.py dashboard_maternite.xlsx output/lo_resultats.json output/capture_dashboard.png
```

```powershell
python scripts/03_verification.py
```

```powershell
python scripts/04_constats.py
```

```powershell
python scripts/05_page_web.py
```

La page web recalcule les indicateurs dans le navigateur avec les mêmes définitions et les mêmes seuils que le classeur. Ses résultats ont été comparés aux formules Excel sur les quatre combinaisons de filtres : écart nul.

## Auteur

**SAKPANI Nanliebe**  
LinkedIn : [www.linkedin.com/in/nanliebesakpani](https://www.linkedin.com/in/nanliebesakpani)
