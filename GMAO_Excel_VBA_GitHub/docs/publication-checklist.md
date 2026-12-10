# Checklist avant publication GitHub

- [ ] Confirmer que tu disposes du droit de publier le code, les formules, les processus et les éventuels éléments issus de ton entreprise / site industriel.
- [ ] Ne pas ajouter le classeur `.xlsm` d’origine.
- [ ] Ne pas ajouter de fichiers `.xlsx`, PDF, captures d’écran, exports de `Data_Users`, historiques de mouvements ou KPI industriels réels sans anonymisation et autorisation.
- [ ] Vérifier qu’aucun nom de personne, login, empreinte de mot de passe, référence de pièce, numéro de commande ou nom de site ne subsiste.
- [ ] Remplacer `CHANGE_ME_BEFORE_USE` localement seulement si tu réalises une version de démonstration; ne pas considérer cette valeur comme une protection.
- [ ] Vérifier les droits d’utilisation des logos, photos, schémas constructeur et extraits de documentation technique.
- [ ] Ajouter une licence seulement après avoir confirmé que tu peux accorder ces droits. Aucune licence n’est ajoutée automatiquement dans ce paquet.
- [ ] Tester le projet sur une copie anonymisée dans Excel Desktop avec macros activées.
- [ ] Corriger les constats prioritaires décrits dans `technical-audit.md` avant de présenter le projet comme solution robuste ou sécurisée.

## Publication avec Git

```bash
git init
git add .
git commit -m "Initial commit: anonymized Excel VBA GMAO project"
git branch -M main
git remote add origin https://github.com/USERNAME/REPOSITORY.git
git push -u origin main
```

Créer d’abord le dépôt GitHub vide et remplacer `USERNAME/REPOSITORY` par l’adresse réelle.
