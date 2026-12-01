# StockManager — Outil de gestion de stock en Excel VBA

Projet VBA · Contrôle de gestion · Clermont School of Business (2026)
Auteur : **Ayoub Boutayeb** — [LinkedIn](https://www.linkedin.com/in/ayoub-boutayeb-b09507263)

## La question de départ
**Combien garder en stock pour bien servir les clients, sans bloquer trop de trésorerie ?**

StockManager est un outil Excel/VBA de gestion de stock pour un commerce de produits de grande consommation :

| Données | Volume |
|---|---:|
| Gammes | 8 |
| Lignes de produits | 24 |
| Références produits | 145 |
| Mouvements (1er juin – 24 nov. 2026) | 7 889 |

## Ce que fait l'outil
Pour chaque produit, l'outil calcule :
- le stock actuel,
- le stock de sécurité et le point de commande,
- la couverture en jours,
- la quantité à commander,
- la classe ABC,
- un statut d'alerte : **RUPTURE**, **CRITIQUE**, **A COMMANDER**, **DORMANT**, **SURSTOCK** ou **NORMAL**.

Il permet aussi de :
- saisir une entrée, une sortie ou un inventaire (avec contrôles de saisie),
- générer puis réceptionner une commande fournisseur,
- suivre un tableau de bord (valeur du stock, produits à traiter, répartition par statut, par gamme et par classe ABC).

## Règles de gestion
- Stock de sécurité = z × σ × √délai (z = 1,645 pour un taux de service de 95 %)
- Point de commande = consommation moyenne × délai + stock de sécurité
- Quantité à commander = point de commande + consommation moyenne × cycle (14 j) − stock actuel − quantités déjà en commande
- Classe ABC : A jusqu'à 80 % de la valeur cumulée, B jusqu'à 95 %, C au-delà
- Surstock : couverture supérieure à 60 jours

Tous les paramètres sont dans la feuille `Parametres` : on peut les changer sans toucher au code.

## Résultats
Sur les 145 références : 73 NORMAL, 23 A COMMANDER, 19 SURSTOCK, 14 DORMANT, 9 CRITIQUE et 7 RUPTURE.

- **39 produits à traiter** en priorité (rupture, critique, à commander)
- **33 produits qui bloquent du stock** sans raison (surstock ou dormant), un vrai sujet de contrôle de gestion

## Tests
- Les 145 produits ont été recalculés en dehors de la macro : 145/145 identiques.
- Calcul vérifié à la main sur un produit (PROD-002).
- Contrôles de saisie testés : stock insuffisant, quantité négative ou décimale, code produit inconnu ou en double.
- Une commande déjà reçue ne peut pas être réceptionnée deux fois.

## Contenu du repo
- `StockManager.xlsm` : le classeur Excel avec les données et les macros
- `StockManager.bas` : le code VBA (environ 1 200 lignes, commenté en français), lisible directement sur GitHub
- `Fiche_methodologique_StockManager.pdf` : la démarche complète, les formules et les tests

## Utiliser l'outil
1. Télécharger `StockManager.xlsm` et l'ouvrir dans Excel (Windows).
2. Activer les macros.
3. Dans la feuille `Accueil`, cliquer sur **Lancer StockManager** et entrer son prénom.

## Outils
Excel · VBA · Gestion des stocks · Analyse ABC
