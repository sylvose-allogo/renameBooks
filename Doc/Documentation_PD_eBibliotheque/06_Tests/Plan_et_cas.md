# Plan et cas de tests proposés

DOC-TEST-001 · eBibliotheque 1.0 · Documentation 1.0

29 décembre 2026 · Servicegiciel Inc · Brouillon à valider

Responsable du projet · Sylvose Allogo

## Stratégie

Préparer des copies de fichiers dans un répertoire de test isolé. Vérifier les profils, les règles de sélection, les transformations et les rapports. Les résultats de cette livraison sont NON EXÉCUTÉ.

| Identifiant | Catégorie | Données et procédure | Résultat attendu |
|---|---|---|---|
| TEST-001 | Unitaire | Nom contenant des caractères à normaliser | Nom conforme aux règles |
| TEST-002 | Intégration | Deux copies identiques de même taille | Doublon identifié selon les règles |
| TEST-003 | Régression | Fichiers retenus et exclus dans une arborescence | Classement conforme et journal disponible |
| TEST-004 | Utilisabilité | Prévisualisation avec /SIMULATION | Opérations annoncées et lisibles |
| TEST-005 | Intégrité | Fichier de test invalide et fichier valide | État de contrôle journalisé |

## Rapport d’exécution

Consigner l’identifiant d’exécution, la date, la version, la catégorie, les nombres de réussites et d’échecs, le code de retour et le chemin du rapport. Les anomalies doivent être enregistrées après exécution.

## Sources

Test/eBibliotheque, eBibliotheque.bat. Cas proposés à faire valider.
