# Plan de tests manuels

Exécuter uniquement sur une copie de démonstration sans données réelles.

| Domaine | Scénario | Résultat attendu |
|---|---|---|
| Ouverture | Ouvrir le classeur avec macros activées. | Seule la page de connexion doit être visible. |
| Connexion | Login valide, hash correspondant, compte actif. | Les feuilles applicatives deviennent accessibles et les alertes s’affichent. |
| Connexion | Mot de passe invalide ou compte désactivé. | Connexion refusée sans ouverture de session. |
| Stock | Entrée d’une quantité positive sur une référence connue. | Une ligne `ENTREE` est ajoutée au journal et le stock est recalculé. |
| Stock | Sortie inférieure ou égale au stock disponible. | Une ligne `SORTIE` est ajoutée; le stock et le statut sont recalculés. |
| Stock | Sortie supérieure au stock disponible. | Opération refusée. |
| Consommation | Saisie de valeurs numériques positives ou nulles. | Les historiques sont copiés et SS/PC/Qe sont recalculés. |
| Consommation | Saisie d’une valeur négative ou non numérique. | Validation refusée. |
| Préventif | Générer le calendrier pour une année de test. | Vérifier séparément les fréquences hebdomadaires, mensuelles, trimestrielles et semestrielles. |
| Préventif | Générer un planning mensuel pour février et un mois de 31 jours. | Aucun jour hors mois ne doit être affiché ou planifié. |
| Préventif | Enregistrer une réalisation OK puis NOK. | Chaque réalisation doit obtenir un identifiant stable et être visible dans le suivi. |
| DI | Enregistrer une demande avec priorité 1, 2 ou 3. | DI créée, statut Ouverte, fiche PDF générée. |
| DI | Prendre une demande en cours puis la clôturer. | Statut, intervenant, date, temps et coût sont correctement enregistrés. |
| DI / stock | Enregistrer une sortie liée à une DI. | La fiche PDF doit retrouver le mouvement et totaliser les pièces sans faux positifs. |
| Administration | Ajouter un utilisateur avec rôle autorisé. | Création dans la table cachée et mise à jour de l’annuaire visible. |
| Reporting | Générer une fiche PDF avec plusieurs mouvements liés. | Fichier PDF lisible, complet, dans le dossier prévu; feuille temporaire supprimée. |

Le test de sécurité doit être réalisé séparément : la logique d’authentification présente dans la version extraite n’est pas un contrôle d’accès fort.
