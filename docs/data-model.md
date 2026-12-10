# Modèle de données logique — GMAO Komax Alpha 355

![Diagramme du modèle de données logique](diagrams/logical-data-model.svg)

**Diagramme Draw.io modifiable :** [logical-data-model.drawio](diagrams/logical-data-model.drawio) — fichier à deux pages : ERD logique et mapping des feuilles Excel. Ouvrir sur [app.diagrams.net](https://app.diagrams.net/) via *File → Open From → Device*.

> **Nature du modèle.** Le classeur Excel utilise les feuilles comme stockage persistant. L'analyse du fichier n'a révélé ni tables structurées Excel (`ListObject`), ni connexion à une base SQL/externe. Le diagramme est une reconstruction logique destinée à rendre les données et leurs liens lisibles ; ce n'est pas un schéma SQL physiquement implémenté.

## Légende du diagramme

- **PK* / KEY* logiques** : champs proposés comme identifiants à partir des colonnes observées. Les clés ne sont pas déclarées ni contrôlées par Excel.
- **FK*** : correspondance possible entre deux feuilles à partir d'une référence commune.
- **Lien bleu continu** : jointure logique fondée sur une référence de pièce commune.
- **Lien orange pointillé** : association basée sur un libellé ou un commentaire texte ; elle n'est pas garantie par une contrainte référentielle.
- **Lien violet en pointillés** : dépendance de calcul (paramètres utilisés pour les calculs de stock).

## Entités et feuilles sources

| Entité logique | Feuille source | Rôle / observations |
|---|---|---|
| `SPARE_PART` | `TB_Stock` | Référentiel des pièces ; le stock actuel, le statut et la quantité à commander sont calculés. |
| `STOCK_POLICY` | `Caracteristiques`, `Parametres` | Historique mensuel exploité pour calculer Z, SS, PC, Qe et le délai. |
| `MONTHLY_CONSUMPTION` | `Data_Conso` | Consommation par référence et par mois. La feuille est physiquement au format large (une colonne par mois) ; le diagramme montre la forme normalisée logique. |
| `STOCK_MOVEMENT` | `Mouvements` | Journal daté des entrées/sorties, quantité, valeur, utilisateur, machine/atelier et commentaire. Aucun identifiant de transaction dédié n'a été observé. |
| `APP_USER` | `Data_Users`; vue `Utilisateurs` | Login, nom, rôle, hash, dernière connexion et statut actif. |
| `APP_PARAMETERS` | `Parametres` | Année, taux de service, coûts, taux de possession, délai, coûts horaires et cadence. |
| `EQUIPMENT_TYPE` | `Equipements` (A8:D22) | Parc agrégé par type de machine, nombre, criticité et action préventive. |
| `MACHINE` | `Equipements` (A25:D47) | Liste individuelle avec identifiant machine, état, dernière MP et observation. Les noms dans `DI` et `MP_Suivi` peuvent être rapprochés par texte, sans clé étrangère. |
| `INTERVENTION_REQUEST` | `DI` | Demandes correctives, avec champs machine, déclarant et intervenant saisis comme texte. Le numéro DI dépend de la ligne. |
| `MAINTENANCE_PLAN` | `MP_Plans` | Section, opération, périodicité et prescriptions ; aucun identifiant de plan indépendant n'a été observé. |
| `PREVENTIVE_EXECUTION` | `MP_Suivi` | Réalisations préventives ; le numéro MP dépend de la ligne et le champ machine est textuel. |
| `MAINTENANCE_KPI` | `KPI` | Indicateurs agrégés par type de machine : nombre de pannes, arrêts, MDT, MTBF et disponibilité. Les événements bruts de panne ne sont pas présents dans une table dédiée. |

## Relations reconstituées

1. Une pièce est référencée dans plusieurs mouvements et plusieurs lignes de consommation ; sa politique de réapprovisionnement est identifiée par la même référence.
2. Le login présent dans `Mouvements` peut être rapproché du login dans `Data_Users` par correspondance textuelle.
3. Le générateur de fiche PDF `modFicheDI` liste les sorties de stock dont le commentaire cite le numéro DI. Cette association sert au rapport PDF ; ce n'est pas une clé étrangère. Le coût PDR stocké dans `DI` est saisi manuellement lors de la clôture par `modDI`.
4. Le plan préventif et ses réalisations peuvent être rapprochés par le libellé d'intervention et la périodicité ; cette correspondance n'est pas sécurisée par un identifiant de plan.
5. `Equipements` contient un parc agrégé par type (`EQUIPMENT_TYPE`) et une liste de machines individuelles (`MACHINE`). Les champs machine de `DI` et `MP_Suivi` peuvent être rapprochés par libellé, mais Excel ne fait respecter aucune clé étrangère.
6. Les KPI sont regroupés par libellé de type machine.

## Limites physiques importantes

- Pas de base de données relationnelle, ni de clés étrangères contrôlées.
- Les liens `MACHINE` ↔ `DI` / `MP_Suivi` reposent sur les libellés texte, sans contrainte référentielle.
- Écart à vérifier : `Equipements` affiche 23 Komax 355 dans le tableau par type, contre 22 identifiants dans la liste individuelle (Komax-34 à Komax-55).
- Pas d'ID de transaction dans `Mouvements`.
- Les numéros DI/MP sont générés à partir de la position des lignes.
- La consommation mensuelle est au format large, et non une ligne par pièce/mois.
- `KPI` contient des agrégats ; la table d'événements de panne nécessaire pour recalculer les KPI n'est pas fournie.

## Fichiers du diagramme

- `diagrams/logical-data-model.svg` : version vectorielle recommandée pour GitHub et les présentations.
- `diagrams/logical-data-model.png` : aperçu raster haute résolution.
- `diagrams/logical-data-model.mmd` : source Mermaid modifiable.
- `diagrams/logical-data-model.dot` : source Graphviz modifiable.
- `data-dictionary/data-dictionary.csv` : dictionnaire de données extrait des feuilles.


- `diagrams/logical-data-model.drawio` : diagramme Draw.io éditable (2 pages).
