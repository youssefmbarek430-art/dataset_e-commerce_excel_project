## Contexte et objectifs

Ce projet académique porte sur les commandes d'une boutique e-commerce tunisienne : 26 commandes, 7 produits répartis en 3 catégories (Clothing, Shoes, Accessories), 6 régions, prix en dinars tunisiens (TND).

Le jeu de données brut contient volontairement des anomalies (doublon, espaces superflus, casse incohérente, cellule vide, identifiant produit inconnu). L'objectif est de :

- **Nettoyer** et fiabiliser les données ;
- **Enrichir** chaque commande (catégorie, prix, chiffre d'affaires, TVA, commission) à l'aide de formules ;
- **Analyser** les ventes par région, par catégorie et par statut ;
- **Visualiser** les résultats avec un tableau croisé dynamique et des graphiques.

## Chiffres clés

| Indicateur | Valeur |
|---|---|
| Commandes analysées | 26 |
| Chiffre d'affaires total | 6 425 TND |
| TVA calculée (19 %) | 1 220,75 TND |
| Commission calculée (5 %) | 321,25 TND |
| Commandes livrées / annulées | 15 / 2 |
| Grosses commandes (≥ 300 TND) | 9 |
| Région en tête | Tunis, 2 715 TND |

## Visualisations

Les graphiques sont construits à partir du tableau croisé dynamique du chiffre d'affaires par région 


## Démarche

| Étape | Description |
|---|---|
| 1. Diagnostic | Repérage des anomalies dans `Raw_Orders` (mise en forme conditionnelle sur les doublons d'identifiant, contrôle des espaces et de la casse) |
| 2. Nettoyage | Fonctions texte (`SUPPRESPACE`, `GAUCHE`, `STXT`, `DROITE`, `CONCAT`) et traitement des valeurs manquantes ; données consolidées dans `Clean_Orders` |
| 3. Enrichissement | Recherche de la catégorie et du prix unitaire avec `RECHERCHEV` et `RECHERCHEX`, calcul du chiffre d'affaires, de la TVA et de la commission |
| 4. Contrôle qualité | Colonne `Validation` (Valid / Check Data) qui signale les lignes à vérifier, `SIERREUR` pour sécuriser les calculs |
| 5. Analyse | Statistiques descriptives, fonctions conditionnelles, tableau croisé dynamique, tris et filtres |
| 6. Visualisation | Courbe, secteurs et histogramme du chiffre d'affaires par région |

## Structure du classeur

| Feuille | Rôle |
|---|---|
| `Instructions` | Énoncé et exercices du projet |
| `Raw_Orders` | Commandes brutes avec anomalies volontaires |
| `Products` | Catalogue : identifiant, nom, catégorie, prix unitaire (TND) |
| `Settings` | Paramètres centralisés : TVA 19 %, commission 5 %, seuil de grosse commande (300 TND), seuil de quantité élevée (5) |
| `Clean_Orders` | Commandes nettoyées et enrichies par formules |
| `Session2_Practice` | Statistiques : `SOMME`, `MOYENNE`, `MIN`, `MAX`, `ARRONDI`, `NB.SI`, `SOMME.SI`, `MOYENNE.SI` |
| `Text_Practice` | Exercices sur les fonctions texte |
| `Feuil1` | Tableau croisé dynamique et trois graphiques |
| `Feuil2`, `Feuil3` | Extraits filtrés des commandes, présentés sous forme de tableaux Excel |

## Formules et fonctions utilisées

```excel
Catégorie        =RECHERCHEV(F2; Products!$A$2:$D$20; 3; FAUX)
Prix unitaire    =RECHERCHEV(F2; Products!$A$2:$D$20; 4; FAUX)
Chiffre d'aff.   =SIERREUR(G2*M2; 0)
Taille commande  =SI(N2>=Settings!$B$4; "Large"; "Small")
Validation       =SI(ET(E2<>""; M2>0); "Valid"; "Check Data")
Priorité         =SI(OU(J2="Processing"; G2>=Settings!$B$5); "Priority"; "Normal")
TVA              =N2*Settings!$B$2
Commission       =N2*Settings!$B$3
```

Les formules sont présentées en syntaxe française. Le classeur peut les afficher en anglais selon la langue d'Excel.

Les taux (TVA 19 %, commission 5 %) sont des valeurs pédagogiques stockées dans `Settings` et référencées en absolu : une modification se répercute sur tout le classeur.

## Compétences démontrées

- **Nettoyage de données** : détection des doublons, des valeurs manquantes et des identifiants inconnus, normalisation du texte
- **Formules** : logiques (`SI`, `ET`, `OU`, `SIERREUR`), de recherche (`RECHERCHEV`, `RECHERCHEX`), conditionnelles (`SOMME.SI`, `NB.SI`, `MOYENNE.SI`), de texte
- **Modélisation** : paramètres centralisés, références absolues, tableaux Excel
- **Analyse et visualisation** : tableau croisé dynamique, graphiques, mise en forme conditionnelle






Projet réalisé par **Youssef Mbarek** dans le cadre d'une formation en analyse de données.


