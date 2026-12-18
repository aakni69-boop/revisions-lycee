# Le fichier de données d'une séquence

Un fichier Python qui contient un seul dictionnaire `DATA = {...}`. Le texte peut contenir `<b>…</b>` pour le gras (rendu dans l'appli, le PDF et le Word). Pas d'autre balise HTML. Exemple complet et réel : `exemple-canuts.py`.

## Identité de la séquence

| Champ | Obligatoire | Contenu |
|---|---|---|
| `slug` | oui | identifiant pour le dossier et l'adresse web : minuscules, sans accents, tirets (`chanter-le-travail-canuts`) |
| `classe` | oui | tel que l'élève le lit : `1re Bac Pro AGORA`, `1re année CAP PSR` |
| `niveau` | oui | `CAP`, `2de`, `1re` ou `Tle` (sert à trier la page d'accueil) |
| `matiere` | oui | `Français`, `Histoire`, `Géographie`, `EMC` |
| `sequence` | oui | `Séquence 2` |
| `titre` | oui | titre court de la séquence |
| `question` | oui | la problématique, sans guillemets (ils sont ajoutés) |
| `couleur` | oui | couleur principale `#rrggbb`, foncée (le texte blanc doit rester lisible). Choisir une couleur différente des séquences existantes |
| `accent` | non | couleur claire de surlignage, `#ffcf3f` par défaut |
| `examen` | oui | `CAP` ou `bac` (le « prof de révision » dit « Au CAP… » / « Au bac… ») |
| `evaluation` | oui | 2-3 phrases : forme de l'évaluation finale, parties, barème, ce qui est exigé |

## Contenu de cours

- `essentiel` : 5 à 6 blocs `{"titre", "texte"}`. Chaque texte : 3-4 phrases simples, mots-clés en `<b>`, citations brèves entre « ».
- `reperesTitre` (optionnel, défaut « Les repères ») et `reperes` : liste `{"date", "texte", "k"}`. En histoire : des dates. En français : la structure du texte étudié (« Couplet 1 », « Strophe 2 »…) avec les lignes.
- `notions` : 8 à 12 mots `{"mot", "def", "ex", "k"}`. Définition courte compréhensible par l'élève + un exemple tiré de la séquence. Elles deviennent aussi des cartes mémoire.
- `citationsTitre` + `citations` (surtout en français) : `{"c": "« citation » (l. 3-4)", "s": "ce qu'elle prouve"}`. Toujours le numéro de ligne quand un texte est étudié.
- `pieges` : 4 à 6 erreurs fréquentes, formulées comme on les dirait en classe.
- `cartes` (optionnel) : cartes mémoire en plus des notions `{"q", "r"}`, pour les questions de compréhension et de méthode.

`k` = mots-clés pour le « prof de révision » (le chatbot de l'appli). Écrire en minuscules, sans accents ni apostrophes (`"n irons plus nus"`), plusieurs variantes de ce qu'un élève pourrait taper.

## Quiz (appli + Kahoot)

`quiz` : 14 à 18 questions `{"q", "c", "a", "e", "t"}`.
- `q` : question, **120 caractères maximum** (limite Kahoot).
- `c` : 4 réponses (2 minimum), **75 caractères maximum chacune**. Les mauvaises réponses doivent être plausibles.
- `a` : index de la bonne réponse. Mettre la bonne réponse en premier (`"a": 0`) est normal : l'appli et le fichier Kahoot mélangent l'ordre.
- `e` : explication courte affichée après la réponse.
- `t` (optionnel) : temps Kahoot, parmi 5, 10, 20, 30, 60, 90, 120, 240. Défaut 20.

## Film animé

`film = {"titre", "etapes": [...]}`, 8 à 12 étapes, qui racontent la séquence comme une histoire :
- étape récit : `{"emo": "🧵", "titre", "texte"}` (2-3 phrases au présent, vivantes) ;
- étape question : `{"qcm": {"q", "c": [3 réponses], "a", "e"}}`. En mettre 2 ou 3, réparties.
- La dernière étape s'adresse à l'élève (« Et toi ? ») et prépare l'évaluation.

## Carte (géographie, optionnel)

`carte = {"vb": [lonMin, -latMax, largeur, hauteur], "points": [...]}`. Chaque point : `{"nom", "lon", "lat", "dx", "dy"}`, et en option `"anchor": "end"`, `"col"`, `"via": [[lon, lat], …]` (trajet), `"mode": "mer"` (trait pointillé). Dans le film, `"pt": index` fait avancer la carte jusqu'à ce point (`-1` = carte vide). Exemple : `_build/data/a_geo_produits.py` dans le dépôt.

## Préparer l'évaluation

`methode` :
- `titre` : « Réussir l'évaluation finale » ou plus précis ;
- `sujet` : un sujet type, proche du vrai ;
- `etapes` : 4 à 6 étapes de méthode, concrètes ;
- `faible` : une réponse d'élève trop simple, réaliste (avec ses maladresses) ;
- `pourquoiFaible` : pourquoi elle ne suffit pas, en une phrase ;
- `fort` : une réponse réussie complète, au niveau attendu (pas au-dessus) ;
- `bareme` (conseillé) : le barème détaillé.

- `checklist` : 6 à 8 phrases « Je sais… ».
- `autotest` : 6 questions `{"q", "r"}` avec réponse courte (imprimées en bas de la fiche).

## Prof de révision (chatbot)

- `kb` : 5 à 8 réponses `{"k": [mots-clés], "r": "réponse"}` aux questions probables (comparer, méthode, écrire…). `\n` pour aller à la ligne, un emoji au début. Pour les consignes d'écriture : guider sans écrire à la place de l'élève.
- `suggestions` : 3 boutons de questions proposés à l'élève.

Les notions, les repères et la méthode sont ajoutés automatiquement au chatbot.
