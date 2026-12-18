---
name: sequence-revision-complete
description: Produire le kit de révision complet d'une séquence de lettres-histoire en lycée professionnel (CAP, 2de, 1re, Terminale Bac Pro) - une appli web de révision pour téléphone (essentiel, cartes mémoire, quiz chrono, film animé, chatbot « prof de révision »), une fiche de révision de 3 pages en PDF et en Word avec QR code, et un fichier d'import Kahoot (xlsx). Utiliser ce skill dès que l'enseignant demande des révisions, une fiche de révision, un quiz Kahoot, une appli de révision ou « le kit » pour une séquence, un objet d'étude ou un chapitre de français, d'histoire, de géographie ou d'EMC, même s'il ne demande qu'une partie (la fiche seule, le Kahoot seul) ou ne fournit que ses textes ou son cours.
---

# Séquence de révision complète (lycée professionnel)

Ce skill transforme le contenu d'une séquence (cours, textes étudiés, documents, forme de l'évaluation) en un **kit de révision** pour les élèves :

1. **L'appli** (`index.html`) : une page web pour téléphone, gratuite et sans compte, avec 6 onglets (L'essentiel, Cartes, Quiz chrono, Film animé, L'évaluation, Prof de révision). La progression reste sur le téléphone de l'élève.
2. **La fiche de révision** en PDF et en Word, **3 pages maximum** : essentiel, repères, notions, citations, pièges, méthode avec réponse faible / réponse réussie, autotest, checklist, QR code vers l'appli.
3. **Le fichier Kahoot** (`-kahoot.xlsx`) au format d'import Kahoot.
4. **Le QR code** (`qr-<slug>.png`).

Tout est généré à partir d'**un seul fichier de données**. On n'écrit donc jamais l'appli ou la fiche à la main : on écrit les données, le script fait le reste. Cela garantit que l'appli, la fiche et le Kahoot disent la même chose et gardent la même mise en page d'une séquence à l'autre.

## Étape 1 : rassembler le contenu

Il faut connaître :
- la **classe** (avec la filière : « 1re Bac Pro AGORA », « 1re année CAP PSR »), la **matière**, le **numéro de séquence** ;
- le **titre** et la **problématique** ;
- les **textes ou documents étudiés**, avec la numérotation des lignes si c'est un texte ;
- la **forme de l'évaluation finale** (parties, barème, type de sujet) : la fiche et l'onglet « L'évaluation » sont construits pour y préparer ;
- l'**examen visé** (CAP ou bac).

Prendre ce que l'enseignant a fourni (cours, PDF, photos, textes collés). Ne demander que ce qui manque vraiment et qu'on ne peut pas déduire. S'il ne précise pas l'évaluation, la demander : c'est ce qui rend le kit utile. Ne jamais inventer une citation ou un numéro de ligne : si le texte n'est pas fourni, le demander ou citer seulement ce qui est sûr.

## Étape 2 : écrire le fichier de données

Lire `references/schema-donnees.md` (tous les champs et leurs limites) et s'inspirer de `references/exemple-canuts.py`, une vraie séquence de l'enseignant qui sert de modèle de ton et de niveau.

Ce qui fait un bon kit pour des élèves de lycée pro :
- **Des phrases courtes et des mots simples.** Les élèves révisent seuls, souvent sur téléphone. Un mot difficile doit être soit expliqué, soit dans les notions.
- **Des preuves.** En français : citation entre guillemets + numéro de ligne, puis explication. En histoire-géo : dates, acteurs, lieux, chiffres précis. C'est ce que l'évaluation exige, donc ce que la fiche doit faire répéter.
- **La méthode à partir du vrai sujet.** La réponse « trop faible » doit ressembler à ce qu'un élève écrit vraiment (courte, sans preuve, avec ses maladresses), et « pourquoi » dit précisément ce qui manque. La réponse réussie est au niveau attendu à l'examen, pas une copie de professeur.
- **Un barème cohérent** avec l'évaluation annoncée.
- **Un quiz qui fait réfléchir** : des mauvaises réponses plausibles, pas de pièges absurdes. Respecter les limites Kahoot (question ≤ 120 caractères, réponses ≤ 75).
- **Un film qui raconte** la séquence comme une histoire, avec 2 ou 3 questions en cours de route.
- **Un chatbot qui guide sans faire à la place de l'élève**, surtout pour les consignes d'écriture.
- **Le programme officiel** : les notions et capacités doivent correspondre au programme de la classe (lycée professionnel, réforme en vigueur). En cas de doute sur un repère ou une notion, vérifier sur eduscol.education.gouv.fr.

Enregistrer le fichier sous un nom parlant, par exemple `g_2de_poilus.py`.

## Étape 3 : vérifier puis générer

Dépendances (à installer si elles manquent) : `pip install segno python-docx openpyxl pypdf`, Node + Playwright avec Chromium pour le PDF, LibreOffice (`soffice`) pour vérifier le nombre de pages du Word.

```bash
# 1. Contrôle des données (champs manquants, longueurs Kahoot, etc.)
python3 <skill>/scripts/build_sequence.py donnees.py --check-only
# 2. Génération
python3 <skill>/scripts/build_sequence.py donnees.py --out <dossier>/<slug> --base-url <adresse publique>
```

Corriger toutes les erreurs ❌ avant de générer. Les avertissements ⚠️ signalent un contenu plus mince que d'habitude.

Le script réduit tout seul la taille du texte pour que la fiche tienne en 3 pages. S'il s'arrête avec « fiche trop longue », il faut raccourcir le contenu (textes de l'essentiel, réponse réussie, nombre de notions) : on ne passe pas sous 8 pt, l'élève doit pouvoir lire la fiche.

**Dans le dépôt `revisions-lycee` de l'enseignant**, utiliser plutôt son propre moteur, qui met aussi à jour la page d'accueil :
```bash
cp donnees.py _build/data/ && python3 _build/build.py <slug>
```
L'adresse publique y est `https://aakni69-boop.github.io/revisions-lycee/<slug>/` (GitHub Pages). Penser à commiter le fichier de données ET les fichiers générés.

## Étape 4 : contrôler le résultat

Avant de rendre le travail, vérifier soi-même :
- le PDF fait 3 pages ou moins et rien n'est coupé (regarder les pages en image) ;
- l'appli s'ouvre, le quiz et le film fonctionnent (l'ouvrir avec Playwright et faire une capture en format téléphone si possible) ;
- les citations correspondent exactement au texte fourni.

## Étape 5 : rendre le travail

Donner à l'enseignant les fichiers (PDF, Word, xlsx, QR code) et l'adresse de l'appli, puis rappeler brièvement :
- **Kahoot** : kahoot.com > Créer > Importer depuis un tableur. Si l'import refuse le fichier, télécharger le modèle officiel sur kahoot.com et y copier les lignes à partir de la ligne 9.
- **Le QR code** ne fonctionne qu'une fois l'appli en ligne à l'adresse indiquée.
- Le Word est là pour qu'il puisse modifier la fiche lui-même.

Si l'enseignant ne veut qu'une partie (la fiche seule, le Kahoot seul), écrire quand même le fichier de données complet : c'est ce qui permet de générer cette partie, et le reste sera prêt s'il le veut plus tard. Ne lui donner que ce qu'il a demandé.
