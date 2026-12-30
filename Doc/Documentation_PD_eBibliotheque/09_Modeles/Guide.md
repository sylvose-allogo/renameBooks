# Modèles PowerDesigner 16

Projet eBibliotheque · Version 1.0 · 29 décembre 2026

- eBibliotheque_Architecture.oom représente les composants logiques.
- eBibliotheque_Pipeline.oom représente les étapes 01 à 20 et leurs liens de succession.
- Generer_Modeles_PowerDesigner.vbs crée ces modèles dans PowerDesigner.

Les deux fichiers sont des modèles orientés objet avec diagrammes de classes employés pour représenter les composants Batch. Les liens de succession sont conceptuels. Pour régénérer, adapter outDir dans le script à un dossier vide, puis utiliser Tools > Execute Commands > Edit/Run Script. Dans l’éditeur, exécuter le contenu du script. Le script refuse d’écraser les deux modèles existants.

Sources · eBibliotheque.bat et Doc/Documentation_EA_eBibliotheque/Catalog_eBibliotheque.md.
