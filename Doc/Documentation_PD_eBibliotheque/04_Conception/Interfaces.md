# Conception et interfaces

DOC-DES-001 · eBibliotheque 1.0 · Documentation 1.0

29 décembre 2026 · Servicegiciel Inc · Brouillon à valider

Responsable du projet · Sylvose Allogo

## Interfaces principales

| Élément | Entrée | Sortie |
|---|---|---|
| Orchestrateur | Arguments et configuration | Code de retour et journal |
| Listes Util | Fichiers de règles | Critères de sélection |
| Métadonnées | Fichier INI compatible Batch | Variables de contexte |
| Publication | Éléments retenus et artefacts | Bibliothèque et dossiers de sortie |

## Ordonnancement

Le modèle Pipeline représente les vingt étapes dans l’ordre logique. Certaines étapes sont conditionnelles selon le profil et la version. Le catalogue 02_Exigences détaille chaque étape.

## Limites

Les paramètres détaillés des sous-routines restent définis par les scripts du dépôt. Les modèles conceptuels ne constituent pas une extraction automatique de leurs signatures.

## Sources

eBibliotheque.bat, 09_Modeles/eBibliotheque_Pipeline.oom
