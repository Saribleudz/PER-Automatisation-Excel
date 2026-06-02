# PER — Macro VBA Excel

Macro VBA développée pour automatiser l'import et la consolidation des données du **Parcours d'Engagement Responsable (PER)** d'emlyon Business School.

## Contexte

Le PER engage des étudiants dans des associations sur plusieurs niveaux d'engagement. Les données proviennent d'un export Talend (SI universitaire) et doivent être consolidées dans un fichier Excel maître — ligne par ligne, en respectant les corrections manuelles et les règles métier complexes propres au dispositif.

## Fonctionnement

La macro lit deux onglets du fichier Talend et écrit dans la feuille `suivi étudiant.es` :

```
Fichier Talend
    ├── CD (Contrats en démarrage) — données prévisionnelles
    └── CF (Contrats finalisés)    — données réelles, prioritaires
            ↓
        Macro VBA (import incrémental)
            ↓
    Fichier Suivi — une ligne par étudiant
    ├── Colonnes NIV1
    ├── Colonnes NIV1BIS
    └── Colonnes NIV2
```

## Règles métier

**Priorité des sources :**
- CF écrase toujours (source officielle, données réelles)
- CD n'écrit que si la cellule est encore vide (données prévisionnelles)
- Toute cellule colorée en orange est immunisée — jamais écrasée quelle que soit la source

**Détection automatique NIV1 → NIV1BIS :**
- Un second engagement NIV1 avec une association différente et heures < 50h est automatiquement redirigé en NIV1BIS
- En CD, un doublon de numéro étudiant avec signature déjà présente est redirigé en NIV1BIS
- Doublon CD pour le même étudiant sans CF : seul le dernier est conservé

**Gestion des heures :**
- CF : heures réelles extraites du champ dédié du formulaire
- CD : heures estimées d'après le libellé de l'engagement (NIV1 = 50h, NIV1+2 = 100h)
- Plafond à 100h pour les valeurs aberrantes
- NIV1P2 (engagement 1+2 combiné) : tout posé en NIV1, pas de débordement vers NIV2
- CF avec NIV1 déjà rempli : déversement vers NIV1BIS (< 50h) ou NIV2 (≥ 50h) selon les heures

**Mapping dynamique des colonnes :**
- Aucune colonne n'est codée en dur — tout est résolu dynamiquement via `InStr` sur les en-têtes
- Robuste aux espaces, accents et variations de libellés entre exports Talend
- Normalisation `CStr()` systématique pour éviter les type mismatch entre texte Talend et nombres Excel

**Gestion des dates :**
- Conversion unifiée depuis 4 formats possibles : date VBA, numéro de série Excel, `YYYY/MM/DD`, `DD/MM/YYYY`
- Séparateurs `-` et `/` traités indifféremment
- Fallback VBA natif pour les formats régionaux non anticipés

**Protection manuelle (cellules orange) :**
- Corriger une date erronée venue de Talend
- Forcer manuellement un NIV1BIS non détecté automatiquement
- Conserver une donnée historique absente du Talend actuel

## Structure des modules

```
├── Module_main.bas       # Point d'entrée — orchestration de l'import CF puis CD, mise en forme finale
├── Module_mapping.bas    # Mapping dynamique des colonnes, détection des niveaux, index étudiants
├── Module_date.bas       # Conversion unifiée de tous les formats de dates issus du Talend
├── Module_LOG.bas        # Génération du rapport qualité post-import
└── Module_Qualite.bas    # Vérification des écarts Talend / Suivi, détection des anomalies
```

## Rapport qualité (LOG_QUALITE)

Après chaque import, un rapport exhaustif est généré — chaque ligne traitée est tracée, chaque décision est journalisée. Même en cas d'anomalie dans les données source, tout est visible et corrigeable.

| Statut | Signification | Action |
|--------|--------------|--------|
| ✓ OK | Donnée identique entre Talend et Suivi | Aucune |
| ! ÉCART | Valeur mise à jour par la macro (ancien et nouveau affichés) | Vérifier que la mise à jour est voulue |
| × NIV1BIS MANQUANT | Redirection impossible selon les règles automatiques | Décision manuelle requise |
| × EN TROP | Ligne dans le Suivi sans correspondance Talend | Supprimer ou protéger en orange |

**Procédure post-import recommandée :**
1. Ouvrir `LOG_QUALITE` — vérifier qu'il n'y a pas d'erreur critique
2. Traiter les lignes ignorées (erreurs de parsing dans le Talend)
3. Passer en revue les ÉCART et EN TROP
4. Traiter les NIV1BIS MANQUANT et vérifier les NIV1BIS du Suivi
5. Maintenir les cellules orange pour les corrections volontaires

## Cas spécifiques couverts

La macro couvre un large spectre de cas métiers, traités et testés sur jeu de données dédié :

- NIV1 seul, NIV1 + NIV1BIS, NIV1 + NIV2, NIV2 seul
- Engagement combiné NIV1+2 déclaré en une seule ligne Talend
- Étudiant avec CF + 2 CD dont un doublon
- Même association en NIV1 et NIV2
- Dates de signature portées par CD uniquement (engagement initial) vs CF (validation finale)
- Export Talend avec numéros étudiants stockés tantôt en texte, tantôt en nombre
- Lignes Talend avec statut "À archiver" — ignorées à l'import
- Missions terrain et support fusionnées avec séparateur visuel dans une seule cellule Suivi

## Lancement

1. Ouvrir le fichier Excel maître
2. `Alt + F11` → ouvrir l'éditeur VBA
3. Lancer `Import_Talend` depuis `Module_main`
4. Consulter l'onglet `LOG_QUALITE` après exécution

## Contexte

Projet développé durant un stage à **emlyon Business School** (2026).  
Développé par Danee Ayasamy — étudiant ingénieur CESI Lyon.
