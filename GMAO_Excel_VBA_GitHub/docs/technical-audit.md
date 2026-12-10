# Revue technique statique

## Périmètre inspecté

- Classeur source : fichier Excel macro-compatible (`.xlsm`).
- 18 feuilles de calcul, dont deux feuilles techniques masquées/masquables utilisées pour les données utilisateurs et la consommation.
- Projet VBA extrait : huit modules standard opérationnels, un module PDF supplémentaire ancien, le code `ThisWorkbook` et 18 modules de classe de feuille sans logique événementielle personnalisée.
- Trois graphiques Excel identifiés sur la feuille `KPI`.
- Aucun objet Tableau Excel structuré (`ListObject`) ni connexion à une base externe détecté.

Cette revue est statique : les macros n’ont pas été exécutées ni compilées dans Excel Desktop pendant l’analyse.

## Architecture VBA

| Module | Responsabilité observée |
|---|---|
| `ThisWorkbook` | Initialisation à l’ouverture et remise à l’état initial à la fermeture. |
| `modMain` | Connexion, déconnexion, navigation et variables de session. |
| `modUtil` | Hachage simple, protection des feuilles, recherche de pièces, calcul du stock et alertes. |
| `modStock` | Entrées, sorties et actualisation du stock. |
| `modConso` | Validation et enregistrement de la consommation mensuelle, recalcul SS/PC/Qe. |
| `modDI` | Création, prise en charge et clôture des demandes d’intervention. |
| `modMP` | Génération des calendriers/plannings préventifs et enregistrement des réalisations. |
| `modAdmin` | Création des utilisateurs et changement du mot de passe. |
| `modFicheDI` | Génération de la fiche DI et export PDF à partir du registre et du journal de stock. |
| `Module_RapportDI` | Seconde implémentation de rapport PDF, non reliée au flux principal et incompatible avec la structure actuelle sans adaptation. |

Les affectations de macros des boutons ont été lues dans les métadonnées VML du classeur. Les boutons de connexion, de stock, de consommation, de préventif, de DI et d’administration pointent bien vers les procédures décrites dans le catalogue des macros.

## Constats et risques

| Priorité | Constat | Conséquence / recommandation |
|---|---|---|
| Critique | `HashMDP` est un algorithme artisanal et non cryptographique; les feuilles masquées/VeryHidden et la protection Excel ne constituent pas une authentification forte. | Ne pas utiliser cette authentification pour protéger des données sensibles. Remplacer par une solution d’identité appropriée avant toute utilisation réelle/publication de la logique comme solution sécurisée. |
| Critique | Le code historique contient un mot de passe de protection de feuille codé en dur. | La valeur a été remplacée par `CHANGE_ME_BEFORE_USE` dans l’extraction destinée à GitHub. Ne jamais publier la valeur d’origine ni des empreintes utilisateurs. |
| Élevée | Les droits par rôle sont peu appliqués : le contrôle Administrateur est visible dans `AjouterUtilisateur`, mais les macros métier ne mettent pas en œuvre une matrice complète de permissions. | Définir les permissions par rôle et les vérifier dans chaque commande sensible. |
| Élevée | `GenererCalendrier` traite les périodicités `S` et `M` de la même façon dans sa boucle mensuelle : une seule semaine par mois est marquée pour `S`. | Corriger le calcul hebdomadaire et tester les années à 52/53 semaines. |
| Élevée | Le lien entre une DI et les sorties de stock se fait via la présence du numéro DI dans le commentaire libre d’un mouvement. | Ajouter une colonne `DI_ID` structurée et une clé de mouvement stable. |
| Élevée | `Module_RapportDI` est une seconde implémentation PDF dont les constantes indiquent une feuille `Sorties` et une ligne d’en-tête 1; la version actuelle utilise `Mouvements` (en-tête à la ligne 6) et `DI` (en-tête à la ligne 13). Aucun bouton actif n’a été trouvé pour cette macro. | Archiver ou supprimer ce module, ou le réaligner explicitement avant utilisation. Le flux actuellement appelé par `modDI` est `modFicheDI.GenererFicheDI`. |
| Moyenne | Les résumés de la feuille `DI` s’appuient sur des plages bornées à la zone actuelle des premières demandes, alors que les macros peuvent ajouter des demandes jusqu’à des lignes plus basses. | Remplacer les plages fixes par des tableaux structurés ou des plages dynamiques. |
| Moyenne | Les indicateurs mensuels visibles dans `MP_Suivi` sont liés à une période datée et à une plage limitée de lignes. | Calculer le mois à partir d’un paramètre et étendre automatiquement la plage. |
| Moyenne | `DICloturer` demande manuellement le coût des pièces; le guide utilisateur suggère une proposition automatique basée sur les sorties liées. `modFicheDI` sait agréger ces sorties pour le PDF mais ne renseigne pas automatiquement le coût de la DI. | Unifier le calcul des coûts et la règle de rattachement. |
| Moyenne | Les identifiants DI/MP sont dérivés du numéro de ligne. | Utiliser une séquence dédiée ou un identifiant UUID afin d’éviter toute réutilisation après suppression/réorganisation. |
| Moyenne | Les indicateurs historiques MTBF/MDT/disponibilité de la feuille `KPI` sont des agrégats présents dans le classeur; les événements de panne détaillés correspondants ne sont pas disponibles comme table source. | Présenter ces indicateurs comme un historique importé/saisi, pas comme un calcul entièrement alimenté par les journaux actuels. |
| Moyenne | Le libellé de synthèse des pannes et le total calculé des lignes de la table KPI ne concordent pas dans la version inspectée. | Vérifier les données sources et harmoniser libellés, formules et graphiques avant toute communication de résultats. |
| Faible | Le planning mensuel construit les libellés de 31 jours même lorsque le mois est plus court; les dates hors mois sont filtrées pour le marquage, mais pas pour l’en-tête. | Masquer les colonnes de jours non valides dans les mois de moins de 31 jours. |

## Règles métier repérées

### Stock et réapprovisionnement

- Stock actuel : total des mouvements `ENTREE` moins total des mouvements `SORTIE` pour une référence.
- Statuts : `RUPTURE` si le stock est nul ou négatif; `ROUGE` sous le stock de sécurité; `ORANGE` sous le point de commande; `VERT` sinon.
- Stock de sécurité : `SS = Z × σc`.
- Point de commande : `PC = SS + Cm × Dm`.
- Quantité économique : formule de Wilson alimentée par la demande annuelle, le coût de commande, le prix unitaire et le taux de possession.

### Maintenance préventive

- Le plan comprend des périodicités codées `J`, `S`, `M`, `T`, `SA`.
- Le calendrier annuel généré ne marque actuellement que `S`, `M`, `T`, `SA`; la périodicité `J` n’y est pas représentée.
- Le planning mensuel distribue des groupes d’équipements sur les jours ouvrés de la semaine.
- Une réalisation est enregistrée avec date, machine, opération, périodicité, intervenant, état `OK/NOK` et observations.

### Demandes d’intervention

- Cycle de statut observé : `Ouverte` → `En cours` → `Fermee`.
- La clôture enregistre date, durée et coût des pièces.
- Après la création d’une DI, `modDI` appelle `modFicheDI` pour produire une fiche PDF.

## Confidentialité / publication

Le classeur d’origine contient des données nominatives d’utilisateurs, des empreintes de mots de passe, des références de pièces, des informations opérationnelles et des indicateurs d’atelier. Le fichier `.xlsm` original et ses données n’ont donc **pas** été inclus dans le paquet public. Le code exporté a été anonymisé et le mot de passe de protection a été remplacé par un marqueur.
