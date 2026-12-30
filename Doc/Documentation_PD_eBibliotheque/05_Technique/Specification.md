# Spécification technique

DOC-TECH-001 · eBibliotheque 1.0 · Documentation 1.0

29 décembre 2026 · Servicegiciel Inc · Brouillon à valider

Responsable du projet · Sylvose Allogo

## Technologies et dépendances

Le point d’entrée est un fichier Batch pour Windows. Les scripts VBScript associés interviennent notamment dans la génération documentaire et les contrôles. Les modèles livrés nécessitent PowerDesigner 16 pour leur édition.

## Configuration et exécution

Les métadonnées sont dans EA/eBibliotheque/eBibliothequeMetadata.ini. Les listes de règles sont sous Util. Consulter la bannière de eBibliotheque.bat pour les options et les chemins disponibles.

## Codes de retour

| Code annoncé | Signification |
|---|---|
| 0 | Succès |
| 1 | Paramètres invalides |
| 2 | Journal impossible |
| 3 | Dossier d’exécution impossible |
| 4 | Erreurs journalisées |

## Maintenance

Mettre à jour les descriptions des routines, les modèles et les tests concernés après modification. Vérifier les résultats sur une copie de travail dédiée.

## Sources

eBibliotheque.bat, Doc/Conventions.md, EA/eBibliotheque/eBibliothequeMetadata.ini
