# Guide : ajouter un tableau croisé dynamique et des segments

Le tableau de bord fonctionne avec des formules (onglet Calculs) et des listes déroulantes (onglet Parametres). Ce guide montre comment aller plus loin dans Excel avec un tableau croisé dynamique (TCD), des segments et une chronologie. Toutes les manipulations se font à la souris et ne touchent pas aux onglets existants.

Les noms de menus sont ceux d'Excel en français. Selon la version, l'onglet contextuel s'appelle « Analyse du tableau croisé dynamique » (Microsoft 365) ou « Outils de tableau croisé dynamique > Analyse » (Excel 2013-2019).

## 1. Créer le tableau croisé dynamique

1. Ouvrez `dashboard_maternite.xlsx` et allez dans l'onglet **Donnees**.
2. Cliquez dans n'importe quelle cellule du tableau (il s'appelle `tbl_Donnees`).
3. **Insertion > Tableau croisé dynamique**. Dans la fenêtre :
   - *Tableau/Plage* : `tbl_Donnees` (déjà rempli) ;
   - *Emplacement* : **Nouvelle feuille de calcul**.
4. Renommez la nouvelle feuille, par exemple `TCD`.

Comme la source est un tableau structuré et non une plage fixe, les lignes que vous ajouterez plus tard à `tbl_Donnees` seront prises en compte à l'actualisation.

## 2. Premier exemple : lieu d'accouchement par district

Dans le volet **Champs de tableau croisé dynamique**, faites glisser :

| Zone | Champ |
|---|---|
| Lignes | `district` |
| Colonnes | `lieu_accouchement` |
| Valeurs | `_uuid` (Excel affiche « Nombre de _uuid ») |

Pour obtenir des pourcentages plutôt que des effectifs :

1. Clic droit sur une valeur du TCD > **Afficher les valeurs > % du total de la ligne**.
2. Clic droit > **Format de nombre** > Pourcentage, 1 décimale.

Vous devez retrouver les mêmes valeurs que dans l'onglet Calculs (section 3) quand les filtres de Parametres sont sur « Tous », par exemple 90,9 % d'accouchements en formation sanitaire à Dabaro.

## 3. Ajouter des segments (slicers)

Les segments sont des boutons de filtre cliquables, plus visibles qu'un filtre de rapport.

1. Cliquez dans le TCD.
2. **Analyse du tableau croisé dynamique > Insérer un segment**.
3. Cochez `annee_cpn1`, `tranche_age` et `milieu`, puis **OK**.
4. Pour chaque segment, réglez l'aspect dans l'onglet **Segment** :
   - *Styles de segment* : choisissez un style clair (bleu ou gris) pour rester dans la palette du tableau de bord ;
   - *Colonnes* : 2 ou 3 boutons par ligne pour gagner de la place.
5. Cliquez sur un bouton pour filtrer. Ctrl + clic pour en sélectionner plusieurs. L'icône en forme d'entonnoir barré efface le filtre.

### Relier un segment à plusieurs TCD

Si vous créez un deuxième TCD à partir de `tbl_Donnees` (voir l'exemple 5), un même segment peut piloter les deux :

clic droit sur le segment > **Connexions de rapport** > cochez les deux TCD.

## 4. Ajouter une chronologie sur la date de CPN1

La chronologie est un segment spécial pour les dates.

1. Cliquez dans le TCD > **Analyse du tableau croisé dynamique > Insérer une chronologie**.
2. Cochez `date_cpn1`.
3. En haut à droite de la chronologie, choisissez le niveau **MOIS** ou **TRIMESTRES**, puis faites glisser la barre pour choisir une période.

## 5. Deuxième exemple : taux de CPN4+ par district et par année

Un TCD sait compter et additionner, mais pas calculer directement un taux à partir d'un « oui/non ». L'astuce consiste à ajouter une colonne 0/1 dans le tableau de données.

1. Dans l'onglet **Donnees**, tapez `cpn4_num` dans la première cellule vide à droite de l'en-tête. Le tableau s'agrandit tout seul.
2. Dans la cellule en dessous, tapez :

   ```
   =SI([@cpn4_plus]="oui";1;0)
   ```

   La formule se recopie automatiquement sur toutes les lignes.
3. Créez un nouveau TCD (étapes du point 1), puis :
   - Lignes : `district` ;
   - Colonnes : `annee_cpn1` ;
   - Valeurs : `cpn4_num`, puis clic droit > **Synthétiser les valeurs par > Moyenne**.
4. Format de nombre : Pourcentage. La moyenne d'une colonne 0/1 donne directement le taux.

La même méthode marche pour tous les indicateurs de proportion : `=SI([@lieu_accouchement]="Formation sanitaire";1;0)` pour les accouchements en formation sanitaire, `=SI([@doses_tpi]>=3;1;0)` pour le TPI3+, etc.

Attention : pour le faible poids de naissance, la CPoN et la PF post-partum, le dénominateur exclut certaines femmes (« Non pesé », « Sans objet »). Filtrez ces modalités dans le TCD avant de lire la moyenne, sinon le taux sera faux. Les définitions exactes sont dans l'onglet **Notes**.

## 6. Graphique croisé dynamique

1. Cliquez dans le TCD > **Analyse du tableau croisé dynamique > Graphique croisé dynamique**.
2. Choisissez **Histogramme groupé** (ou **Histogramme empilé 100 %** pour le lieu d'accouchement).
3. Le graphique suit les segments et la chronologie.

## 7. Actualiser après une modification des données

Un TCD ne se met pas à jour tout seul, contrairement aux formules de l'onglet Calculs.

- **Données > Actualiser tout** (ou Ctrl + Alt + F5) ;
- ou clic droit dans le TCD > **Actualiser**.

Pour actualiser à chaque ouverture : clic droit dans le TCD > **Options du tableau croisé dynamique > Données** > cochez **Actualiser les données lors de l'ouverture du fichier**.

## 8. Pour aller plus loin

- **Segments directement sur le tableau** : depuis Excel 2013, on peut aussi poser des segments sur `tbl_Donnees` sans TCD (**Création de tableau > Insérer un segment**). Ils filtrent les lignes visibles de l'onglet Donnees.
- **Mise en page** : regroupez TCD, segments et graphique sur une feuille, puis **Mise en page > Orientation > Paysage** et **Mise à l'échelle > 1 page en largeur** pour garder une impression A4 lisible.
- **Power Pivot** : avec plusieurs tables (par exemple `ref_structures` pour les grossesses attendues), le modèle de données permet de relier les tables par `code_fs` et d'écrire des mesures DAX. C'est l'étape suivante logique vers Power BI.
