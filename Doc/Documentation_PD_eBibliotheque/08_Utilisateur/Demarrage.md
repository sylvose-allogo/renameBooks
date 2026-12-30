# Guide de démarrage et dépannage

DOC-USER-001 · eBibliotheque 1.0 · Documentation 1.0

29 décembre 2026 · Servicegiciel Inc · Brouillon à valider

Responsable du projet · Sylvose Allogo

## Installation et préparation

Disposer du dépôt sur Windows et vérifier la présence de eBibliotheque.bat, des listes Util et des scripts associés. Préparer un dossier de travail contenant des copies de fichiers.

## Premier lancement

Depuis une invite CMD à la racine, lancer `eBibliotheque.bat /SIMULATION` avec les chemins voulus. Examiner le journal. Le profil REAL peut déplacer ou supprimer des éléments selon les règles.

## Dépannage et questions fréquentes

| Question | Vérification |
|---|---|
| Pourquoi le traitement s’arrête-t-il ? | Consulter le code de retour et le journal. |
| Pourquoi un tableau de bord manque-t-il ? | Vérifier les conditions de profil et de version de l’étape 19. |
| Où trouver les fichiers écartés ? | Consulter le répertoire de quarantaine configuré. |

## Sources

ReadMe.md, eBibliotheque.bat
