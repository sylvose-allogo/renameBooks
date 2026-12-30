# Vues et décisions architecturales

DOC-ARCH-001 · eBibliotheque 1.0 · Documentation 1.0

29 décembre 2026 · Servicegiciel Inc · Brouillon à valider

Responsable du projet · Sylvose Allogo

## Contexte et vue logique

L’opérateur lance eBibliotheque.bat. L’orchestrateur utilise les listes Util et les métadonnées du projet. Il coordonne les traitements de fichiers, les tests et la publication.

## Déploiement et données

Le traitement s’exécute sous Windows avec CMD. Les fichiers locaux constituent les entrées et sorties. Les répertoires de bibliothèque, quarantaine, journaux et résultats sont configurables. Aucun serveur de base de données applicative n’est attesté par cette vue.

## Décisions observées

| Identifiant | Décision observée | Conséquence |
|---|---|---|
| ADR-001 | Orchestration en Batch | Les routines partagent des variables de contexte. |
| ADR-002 | Scripts VBScript pour certains artefacts | Les outils associés doivent être disponibles. |
| ADR-003 | Publication conditionnée par le profil et la version | Vérifier la version avant de conclure à une absence de publication. |

## Figures

FIG-001 présente une vue logique simplifiée de eBibliotheque_Architecture.oom. FIG-002 regroupe les étapes du modèle eBibliotheque_Pipeline.oom. Les fichiers modifiables sont dans 09_Modeles.

## Sources

eBibliotheque.bat, 09_Modeles, Doc/Documentation_EA_eBibliotheque/Catalog_eBibliotheque.md
