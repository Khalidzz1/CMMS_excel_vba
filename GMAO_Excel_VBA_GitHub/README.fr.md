# GMAO Excel / VBA – Gestion de la maintenance et des pièces de rechange

> Extraction anonymisée destinée à un portfolio. Le classeur d’origine et les données opérationnelles sont volontairement exclus.

## Présentation

Application GMAO construite avec Microsoft Excel et VBA, combinant maintenance préventive, demandes d’intervention correctives, gestion de stock des pièces de rechange, suivi des consommations, indicateurs de maintenance et génération de fiches PDF.

Le classeur inspecté comporte 18 feuilles, 3 graphiques Excel, 8 modules VBA standards opérationnels, le module événementiel `ThisWorkbook` et 18 modules de classe de feuille sans code événementiel personnalisé dans la version inspectée. Un second module PDF est conservé dans `src/vba/legacy/` uniquement pour revue.

## Fonctionnalités

- Authentification et gestion de session utilisateur.
- Navigation entre les modules et tableau de bord général.
- Enregistrement des entrées et sorties de pièces dans un journal central.
- Calcul du stock disponible et alertes de réapprovisionnement.
- Calcul du stock de sécurité (SS), du point de commande (PC) et de la quantité économique (Qe).
- Saisie de l’historique mensuel de consommation.
- Plans, calendrier annuel et planning mensuel de maintenance préventive.
- Suivi des réalisations préventives avec état OK/NOK.
- Création, prise en charge et clôture des demandes d’intervention.
- Génération automatique de fiches d’intervention PDF.
- Suivi de KPI : MTBF, MDT, disponibilité et indicateurs de stock / DI.

## Architecture

L’application utilise les feuilles Excel comme couche de données. Les macros VBA portent la logique métier; les formules Excel calculent les indicateurs et trois graphiques visualisent une partie des KPI. Aucune base de données SQL ou connexion externe n’a été détectée.

Voir [`docs/data-model.md`](docs/data-model.md) pour le modèle de données logique et [`docs/diagrams/logical-data-model.mmd`](docs/diagrams/logical-data-model.mmd) pour le diagramme entité-relation.

## Organisation du code

- `modMain` : connexion, déconnexion et navigation.
- `modUtil` : fonctions utilitaires, recherche, protection des feuilles et alertes.
- `modStock` : transactions de stock.
- `modConso` : validation et enregistrement des consommations mensuelles.
- `modDI` : cycle de vie des demandes d’intervention.
- `modMP` : planning et suivi de maintenance préventive.
- `modAdmin` : gestion des utilisateurs.
- `modFicheDI` : génération des fiches PDF.
- `ThisWorkbook` : événements d’ouverture et de fermeture.

Le catalogue détaillé des macros est dans [`docs/macro-inventory.csv`](docs/macro-inventory.csv).

## Modèle de données

![Modèle de données logique](docs/diagrams/logical-data-model.svg)

Le modèle logique distingue le référentiel des pièces, les mouvements de stock, la politique de réapprovisionnement, les demandes correctives, les plans et réalisations préventifs, les utilisateurs, les paramètres et les KPI. `Equipements` contient à la fois le parc agrégé par type (`EQUIPMENT_TYPE`) et la liste des machines individuelles (`MACHINE`). Les champs machine dans `DI` et `MP_Suivi` peuvent être rapprochés de cette liste par texte, mais aucune clé étrangère n’est imposée. Le tableau affiche 23 Komax 355, contre 22 identifiants individuels : cet écart reste à vérifier.

Le rapprochement DI–mouvements par commentaire est utilisé par `modFicheDI` pour lister les pièces sur la fiche PDF. Le coût PDR de la DI est saisi manuellement à la clôture dans `modDI`.

Voir [`docs/data-model.md`](docs/data-model.md), le diagramme SVG/PNG et sa source modifiable Mermaid/Graphviz dans `docs/diagrams/`.

## Limites identifiées

La revue statique a mis en évidence plusieurs points à corriger : hachage de mot de passe non cryptographique, mot de passe de protection historiquement codé en dur, permissions par rôle incomplètes, calcul hebdomadaire du calendrier à revoir, association DI-stock par commentaire libre, plages de KPI limitées et ancien module PDF non aligné avec les feuilles actuelles.

Les macros n’ont pas été exécutées ni compilées dans Excel Desktop pendant cette analyse. Consulter [`docs/technical-audit.md`](docs/technical-audit.md) et [`docs/test-plan.md`](docs/test-plan.md).

## Publication

Le `.xlsm` original n’est pas fourni : il contient des comptes utilisateurs, des empreintes de mots de passe, des références de pièces et des informations opérationnelles. Les sources VBA livrées sont anonymisées; le mot de passe de protection a été remplacé par `CHANGE_ME_BEFORE_USE`.

Vérifie les droits de publication du code et des règles métier avant de rendre le dépôt public. Voir [`docs/publication-checklist.md`](docs/publication-checklist.md). Aucune licence n’est ajoutée automatiquement.

## Modèle de données éditable

Le modèle Draw.io modifiable est disponible dans [`docs/diagrams/logical-data-model.drawio`](docs/diagrams/logical-data-model.drawio). Il contient deux pages : le diagramme ERD logique et le mapping des feuilles Excel vers les entités. Les aperçus pour GitHub sont disponibles en [SVG](docs/diagrams/logical-data-model.svg) et [PNG](docs/diagrams/logical-data-model.png).
