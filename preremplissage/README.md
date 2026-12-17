# Données initiales / Pré-remplissage — Étape 3 (fiches)

Cette version conserve les étapes validées précédentes et ajoute l’initialisation réelle des fiches depuis la feuille `FICHES`.

## Initialisation unique
- Les lignes `REPONSES` et `FICHES` sont regroupées par identifiant participant.
- Si aucune réponse active n’existe, le module crée une réponse support et son élément `Principal`.
- Les réponses simples éventuelles sont appliquées au Principal.
- Les lignes `FICHES` créent de vrais `ELEMENTS_REPONSE` avec `Type_element = Fiche`.
- Si une réponse active existait déjà avant l’import, le participant est ignoré intégralement afin de ne pas écraser ni compléter une réponse déjà commencée.
- Un fichier peut donc contenir uniquement `FICHES` : la réponse support est créée automatiquement.

## Valeurs de fiches
Les valeurs utilisent les mécanismes existants `VALEURS_REPONSE` et `SELECTIONS_REPONSE`, avec les mêmes conversions que les réponses simples.

## Pas encore pris en charge
- sous-fiches réelles ;
- application des marqueurs de lecture seule sur les réponses, fiches et sous-fiches ;
- matrices.

## Tables existantes utilisées
- SOURCES_IMPORT
- MAPPINGS_IMPORT
- LIGNES_IMPORTEES
- VALEURS_IMPORTEES
- REPONSES
- ELEMENTS_REPONSE
- VALEURS_REPONSE
- SELECTIONS_REPONSE

Aucune nouvelle table ni colonne Grist n’est requise.

## Correctif V3.1
Une réponse déjà créée par simple ouverture du lien peut désormais être réutilisée si elle est encore réellement vide (Principal uniquement, aucune valeur, aucune fiche/sous-fiche, non validée). Une réponse déjà commencée reste protégée et est ignorée.


## V4 — Sous-fiches préremplies

- Les lignes `SOUS_FICHES` créent désormais de vrais `ELEMENTS_REPONSE` avec `Type_element = Sous-fiche`.
- `CODE_PARENT` référence le `CODE_FICHE` de la fiche/sous-fiche parente du même identifiant importé.
- Le parent réel est enregistré dans `ELEMENTS_REPONSE.Parent_Code`.
- Les réponses de la sous-fiche utilisent `VALEURS_REPONSE` / `SELECTIONS_REPONSE` comme les fiches ordinaires.
- Le contrôle vérifie que le type enfant correspond au type du parent.
- Plusieurs niveaux de sous-fiches sont supportés si la hiérarchie `TYPES_FICHES.Parent_Code` les autorise.
- La lecture seule importée reste prévue pour l'étape suivante et n'est pas encore appliquée.


## V4.4.29 — Ordre des colonnes du modèle et fichier allégé

- Le modèle Excel `Télécharger le modèle` trie les questions selon les pages, les sections, les types de fiches et le champ `Ordre` de la définition. Une question ajoutée puis déplacée dans le Concepteur apparaît maintenant à sa position logique dans l’export, pas en dernière colonne.
- Le fichier importé peut être allégé : **les colonnes de questions sont facultatives**, seules les colonnes d’identification et de rattachement restent obligatoires.
  - `REPONSES` : `IDENTIFIANT` (ou le nom choisi dans l'interface) et toute sélection de variables.
  - `FICHES` : `IDENTIFIANT`, `TYPE_FICHE`, `CODE_FICHE` puis seulement les variables à préremplir.
  - `SOUS_FICHES` : `IDENTIFIANT`, `TYPE_FICHE`, `CODE_FICHE`, `CODE_PARENT` puis seulement les variables à préremplir.
  - Les feuilles non utilisées et les colonnes `__LECTURE_SEULE` sont facultatives. Si une colonne `__LECTURE_SEULE` est supprimée, elle ne force plus la lecture seule importée ; la lecture seule définie dans le Concepteur reste distincte.
- Conserver les codes techniques (`Question_Code` et `TypeFiche_Code`) plutôt que les libellés, les `CODE_FICHE` uniques par participant, et un `CODE_PARENT` existant pour chaque sous-fiche.
- **Prudence** : un import de préremplissage initial n’enrichit pas une réponse déjà commencée ; il est destiné à l'initialisation d'une réponse encore absente ou réellement vide. Après validation de l’analyse et des participants trouvés, n'exécuter l'import qu'une fois pour éviter les doublons en cas d'échec partiel.
- Compatibilité : aucun changement de table, d'ACL ou de logique métier d'initialisation.
