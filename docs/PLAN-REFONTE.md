# InexIA for PowerPoint — Plan de refonte (lots 1 et 2)

> Objectif : à partir d'une problématique utilisateur, produire dans le document PowerPoint ouvert
> une présentation **professionnelle et conforme à la charte**, en s'appuyant sur le masque de
> l'entreprise tel qu'il est *réellement* (et non tel que ses noms le laissent croire).
>
> Lot 2 (hors périmètre ici) : modifier et contrôler les diapositives existantes. Le lot 1 est
> conçu pour le rendre possible (chaque diapositive générée garde la trace de sa spécification).

---

## 1. Ce que nous apprennent les deux fichiers

### 1.1 Le masque `Masque template_Juin2024.potx`

- Format 16:9 : 33,87 × 19,05 cm. Un seul masque, **43 dispositions**, 91 diapositives d'exemple
  (dont une bibliothèque d'environ 380 pictos classés par thème, diapositives 65 à 80).
- Polices : titres **Arial Narrow** (capitales italiques grasses), texte **Arial**.
- Familles de dispositions réellement utiles :

| Rôle réel | Dispositions (noms dans le masque) | Zones clés (idx) |
|---|---|---|
| Couverture (8 illustrations + 7 aplats couleur) | `1_` à `14_Diapositive de titrage SOFT YELLOW` | 0 titre (petit, en bas à gauche), 11 « DATE - AUTEUR » |
| Sommaire | `Disposition Sommaire` | 0 titre, 13 liste des parties, 14 numéros |
| Intercalaire de partie (une couleur par partie) | `Disposition Partie ORANGE / RED / SOFT PURPLE / HOT PINK / BRIGHT BLU / DARK GREEN / SOFT YELLOW` | 0 titre, 10 numéro « 00 » géant |
| Intercalaire de sous-partie | `Disposition personnalisée`, `1_` à `5_Disposition personnalisée`, `1_Disposition Partie SOFT YELLOW` | 0 titre, 10 numéro |
| Contenu pleine largeur | `1_Illustration gauche - contenu droite` | 0 titre, 14 sous-titre, 15 texte |
| Image à gauche + texte | `Illustration gauche - contenu droite` | 13 **image**, 0 titre, 14 sous-titre, 1 contenu |
| Texte + image à droite | `Contenu gauche - Illustration droite` | 13 **image**, 0 titre, 14 sous-titre, 1 contenu |
| 3 colonnes de texte | `Contenu 3 colonnes` | 0 titre, 14/16/18 sous-titres, 1/15/17 contenus |
| 3 images légendées | `Illustrations 3 colonnes` | 0 titre, 14 sous-titre, 18/19/20 **images**, 21/22/23 légendes |
| Verbatim / chiffre clé | `Verbatim 3 colonnes` (+ 5 variantes de couleur) | 14 verbatim, 13 chiffre clé, 15 liste |
| Fin | `Dernière de couv - MERCI`, `1_End slide` | aucune zone |

### 1.2 Les faux amis repérés (l'application ne doit pas s'y fier)

1. **Noms de dispositions trompeurs** : `1_Illustration gauche - contenu droite` ne contient
   *aucune* image (c'est la disposition texte pleine largeur) ; `Disposition personnalisée` est en
   fait un intercalaire de sous-partie ; `1_Disposition Partie SOFT YELLOW` aussi.
2. **Fausses zones d'image** : sur les couvertures, « Espace réservé pour une image 2 » est une
   *image décorative figée*, pas une zone remplaçable.
3. **Noms de zones dupliqués** : dans `Contenu 3 colonnes`, trois zones s'appellent
   « Espace réservé du texte 21 » et trois « Espace réservé du contenu 2 ». Seul l'**idx** (et la
   position) permet de les distinguer, jamais le nom. Les noms sont en français et changent d'une
   diapositive à l'autre (« Titre 1 », « Titre 4 »…).
4. **Thème détourné** : les couleurs « Texte 2 » (dk2) et « Arrière-plan 2 » (lt2), normalement
   foncé et clair, valent ici **orange F58220** et **jaune FFCB05**. Une IA qui s'en sert comme
   couleurs de texte/fond produit de l'orange sur jaune. Palette réelle : rouge EF483E, violet
   8981B5, rose E33E80, bleu 00AADB, vert 6BB989, jaune F9EC00, orange F58220.
5. **Types de zones ambigus** : « DATE - AUTEUR » est une zone de type *contenu* (OBJECT) ;
   le numéro de partie « 00 » est une zone *texte* ; les colonnes du verbatim occupent toute la
   hauteur de la diapositive.
6. **Variantes en série** : 15 couvertures et 7 intercalaires ne diffèrent que par l'illustration
   ou la couleur. Ce sont des *variantes* d'un même rôle, pas des dispositions différentes.
7. Le titre de couverture est un petit texte en bas à gauche : le grand slogan
   (« ENTREPRENEZ L'AVENIR ») fait partie de l'image.

### 1.3 L'exemple `Roadmap DSI 27-31.pptx` (27 diapositives)

- Structure : couverture → synthèse → (intercalaire coloré → 2 à 3 diapositives de contenu) × 3
  → annexes (intercalaire + 9 fiches chantier) → MERCI.
- **20 diapositives sur 27 utilisent `Contenu 3 colonnes` comme simple cadre** : on garde le titre,
  le pied de page et le numéro, on retire les zones de colonnes, et la mise en page est
  **composée de formes** (cartes numérotées, chiffres clés, frise 2027-2031, chevrons de processus,
  tableaux, encadrés « à retenir »).
- Grammaire constante d'une diapositive de contenu :
  - titre « `01 — Point de départ` » (numéro de partie + titre court, rouge, capitales italiques) ;
  - **ligne « message »** juste dessous : la phrase à retenir, en gras ;
  - corps composé, sur un fond blanc, avec une couleur d'accent par partie ;
  - parfois un bandeau de conclusion ou d'indicateur en bas.
- C'est cette grammaire que l'IA doit reproduire. Les dispositions à colonnes du masque restent
  utiles, mais la vraie richesse vient des **compositions**.

---

## 2. Principes de conception

1. **L'IA décide du fond, le code décide de la forme.** Le LLM produit un plan puis, pour chaque
   diapositive, une *spécification* structurée (JSON validé) : quel modèle de mise en page,
   quels textes, quelles données. Il ne fournit **jamais de coordonnées ni de couleurs**. Un moteur
   de rendu déterministe place les formes selon la charte : la conformité est garantie par
   construction.
2. **Le masque est lu, pas codé en dur.** Le masque peut changer : l'application l'analyse au
   démarrage et en tire un *profil de charte*. Aucun identifiant de disposition dans le code.
3. **Se fier à la structure, pas aux noms.** Le rôle d'une zone vient de son type, de son idx, de
   sa position et de sa taille ; les noms ne servent que d'indice.
4. **Toujours valider avec l'utilisateur avant de générer** : plan modifiable, puis génération.
5. **Traçabilité** : chaque diapositive générée porte des *tags* (identifiant, modèle, spécification)
   pour pouvoir la régénérer ou la modifier au lot 2.

---

## 3. Parcours utilisateur

```
┌ Ouverture du volet ──────────────────────────────────────────────────┐
│ 1. Analyse du masque du document ouvert  →  « Charte In Extenso      │
│    détectée · 11 rôles · 43 dispositions »  (cache si déjà connu)    │
│ 2. Brief : l'utilisateur décrit son besoin (chat). L'IA pose 2 ou 3  │
│    questions si nécessaire : public, objectif, durée/nombre de       │
│    diapositives, ton.                                                │
│ 3. Plan : carte interactive (parties, diapositives, message de       │
│    chaque diapositive, modèle proposé). Réordonner, renommer,        │
│    supprimer, changer de modèle, « Régénérer le plan ».              │
│ 4. Génération : diapositive par diapositive, avec progression.       │
│ 5. Visuels : sur les diapositives à zone d'image, propositions       │
│    d'images libres de droits ; l'utilisateur choisit.                │
│ 6. Récapitulatif : alertes (texte trop long, image manquante…).      │
└──────────────────────────────────────────────────────────────────────┘
```

---

## 4. Architecture

```
src/
  office/        Accès PowerPoint (Office.js) : lecture du fichier, slides, formes, tags
  template/      Lecture du masque → profil de charte (analyse + classification + cache)
  llm/           Client LiteLLM (existant), sorties structurées, prompts versionnés
  planner/       Brief → plan → spécifications de diapositives (schémas JSON)
  render/        Moteur de rendu : grille de la zone de contenu + un renderer par modèle
  images/        Recherche d'images (Unsplash, Pexels), crédits
  ui/            Volet de type chat (composants React)
  state/         État de la conversation, persisté dans le document
```

### 4.1 Lecture du masque → profil de charte

**Deux sources combinées :**

- `Office.context.document.getFileAsync(Compressed)` récupère le fichier ouvert ; on le décompresse
  dans le navigateur (JSZip) et on lit le XML des dispositions et du thème. C'est la seule façon
  d'obtenir les couleurs et polices du thème, l'idx et le type exact de chaque zone, et de
  distinguer une vraie zone d'image d'une image décorative.
- L'API PowerPoint (`slideMasters.layouts`) fournit les identifiants à utiliser pour créer les
  diapositives. On rapproche les deux par l'ordre des dispositions dans le masque, en vérifiant
  que les noms concordent.

**Classification en trois temps :**

1. *Heuristiques* sur la structure : nombre et type des zones, zones d'image, position du titre,
   aplat plein cadre, etc. → rôle candidat (couverture, sommaire, intercalaire, sous-intercalaire,
   contenu, colonnes, image gauche/droite, galerie, verbatim, fin).
2. *Regroupement des variantes* : les dispositions de même structure, qui ne diffèrent que par la
   couleur ou l'illustration, deviennent un rôle avec plusieurs variantes.
3. *Contrôle par le LLM*, une seule fois par version du masque : on lui envoie la description
   compacte, il confirme ou corrige les rôles et signale les incohérences. Le résultat est mis en
   cache, indexé par une empreinte du masque : si le masque change, il est réanalysé.

**Extrait du profil produit :**

```json
{
  "templateHash": "…",
  "slide": { "widthCm": 33.87, "heightCm": 19.05 },
  "fonts": { "heading": "Arial Narrow", "body": "Arial" },
  "palette": {
    "accents": ["EF483E", "F58220", "8981B5", "E33E80", "00AADB", "6BB989"],
    "text": "000000", "background": "FFFFFF",
    "warnings": ["dk2/lt2 ne sont pas des couleurs de texte/fond"]
  },
  "contentArea": { "left": 1.7, "top": 5.2, "width": 30.4, "height": 11.6 },
  "roles": {
    "section": {
      "variants": [
        { "layoutId": "2147483…#…", "name": "Disposition Partie ORANGE", "accent": "F58220" }
      ],
      "zones": { "title": { "idx": 0 }, "number": { "idx": 10 } }
    },
    "imageLeft": {
      "variants": [{ "layoutId": "…", "name": "Illustration gauche - contenu droite" }],
      "zones": {
        "image": { "idx": 13, "kind": "picture" }, "title": { "idx": 0 },
        "subtitle": { "idx": 14 }, "body": { "idx": 1 }
      }
    }
  }
}
```

Un écran **« Charte »** (dans les Settings) affiche ce profil : rôles, variantes, zones, alertes.
Il sert à vérifier l'analyse et, si besoin, à corriger un rôle à la main (correction conservée
avec le profil).

### 4.2 Le LLM : du brief aux spécifications

- Sorties **structurées** (outils / JSON schema via LiteLLM), validées côté client (zod). En cas de
  JSON invalide : une relance automatique avec le message d'erreur.
- Trois appels distincts, chacun avec un prompt versionné :
  1. **Brief** (conversation) : clarifier la demande.
  2. **Plan** : `{ titre, sousTitre, parties: [{ titre, diapositives: [{ message, modèle, intention }] }] }`.
     Le prompt contient le *catalogue des modèles disponibles dans ce masque*, et les bonnes pratiques :
     une idée par diapositive, titres-messages, pyramide (synthèse en tête), alternance des modèles.
  3. **Spécification** de chaque diapositive selon le schéma de son modèle, avec des *budgets de
     texte* (nombre de mots ou de caractères par élément) tirés de la taille réelle des zones.
- Le modèle se choisit dans les Settings (déjà en place).

### 4.3 Catalogue de modèles de diapositives (v1)

| Modèle | Rendu | S'appuie sur |
|---|---|---|
| `cover` | titre + date/auteur, variante d'illustration ou de couleur | rôle couverture |
| `agenda` | liste des parties numérotées | rôle sommaire |
| `section` | titre de partie + numéro, couleur tournante | rôle intercalaire |
| `bullets` | titre + message + liste à puces | contenu pleine largeur |
| `columns` | 2 à 3 colonnes titrées | `Contenu 3 colonnes` |
| `imageText` | image gauche ou droite + texte | rôles image gauche/droite |
| `gallery` | 3 images légendées | `Illustrations 3 colonnes` |
| `quote` | verbatim + chiffre clé + liste | `Verbatim 3 colonnes` |
| `cards` | 3 à 5 cartes numérotées (titre + texte) | cadre « titre seul » + formes |
| `kpis` | 2 à 4 chiffres clés + légendes | cadre + formes |
| `process` | 3 à 5 étapes en chevrons + puces sous chaque étape | cadre + formes |
| `timeline` | jalons ou frise par années, lignes de chantiers | cadre + formes |
| `comparison` | tableau 2 ou 3 colonnes (avant/après, options) | cadre + tableau |
| `table` | tableau de données | cadre + tableau |
| `closing` | MERCI / fin | rôle fin |

Les modèles « composés » (cartes, chiffres clés, étapes, frise) reproduisent la grammaire de la
Roadmap DSI : titre `NN — Titre`, ligne message, corps dans la zone de contenu, couleur d'accent
de la partie, bandeau de conclusion optionnel.

### 4.4 Moteur de rendu (Office.js)

- Création des diapositives : `slides.add({ layoutId, slideMasterId })`, puis remplissage des
  zones par **idx/type** (`placeholderFormat`, API 1.8). Les zones restées vides sont supprimées.
- Formes composées : `addGeometricShape`, `addLine`, `addTextBox`, `addTable` (API 1.8), avec
  mise en forme des remplissages, contours et polices. Les couleurs viennent de la palette
  corrigée, les polices du thème, les positions d'une grille calculée sur la zone de contenu
  du masque.
- Ajustement du texte : budgets de texte en amont ; en dernier recours, réduction automatique de
  la police (ajustement de la zone) et alerte dans le récapitulatif.
- Tags sur chaque diapositive et forme (`inexia.slideId`, `inexia.pattern`, `inexia.spec`),
  pour le lot 2.
- Une synchronisation par diapositive, avec la progression affichée et la reprise possible en
  cas d'erreur.

### 4.5 Visuels libres de droits

- Proposés seulement pour les modèles qui ont une vraie zone d'image (`imageText`, `gallery`, et
  la couverture si on la remplace).
- Le LLM fournit 2 ou 3 requêtes en anglais (meilleurs résultats) ; recherche Unsplash et Pexels ;
  vignettes dans le volet ; l'utilisateur choisit.
- Insertion **dans la zone d'image** : remplissage de la zone par l'image (`fill.setImage`) si
  l'API le permet, sinon sélection de la diapositive puis insertion (qui remplace la zone vide).
  Le crédit du photographe va dans les notes de la diapositive (exigence d'Unsplash).
- Les clés Unsplash/Pexels passent dans les Settings (la clé Unsplash actuelle est en clair dans
  le code et sur GitHub : à renouveler).
- Plus tard : réutiliser les illustrations et pictos de la charte, déjà présents dans le masque.

### 4.6 Le volet, façon « Claude for Outlook »

Volet étroit (320 à 450 px), sobre et conversationnel :

```
┌───────────────────────────────┐
│ ◆ InexIA        claude-sonnet ⚙ │  en-tête : logo, modèle, réglages
│ ● Charte In Extenso · 11 rôles │  pastille d'état du masque
├───────────────────────────────┤
│  Bonjour, que voulez-vous     │
│  présenter ?                  │
│  [Nouvelle présentation]      │  suggestions de départ
│  [À partir d'un texte collé]  │
│                               │
│  ▸ message utilisateur        │  fil de conversation
│  ◂ réponse de l'IA            │
│  ┌ Plan proposé ────────────┐ │  carte interactive :
│  │ 01 Point de départ   ⋮   │ │  glisser-déposer, renommer,
│  │   · Synthèse   [cartes]  │ │  changer de modèle
│  │ 02 …                     │ │
│  │ [Modifier] [Générer ▶]   │ │
│  └──────────────────────────┘ │
│  ✓ 1/12  ✓ 2/12  ◌ 3/12 …     │  progression
├───────────────────────────────┤
│ [ Écrire un message…    ] [↑] │  zone de saisie fixe
└───────────────────────────────┘
```

Fond clair, coins arrondis, typographie système, une seule couleur d'accent ; états de chargement
discrets ; mode sombre suivant le thème d'Office ; journaux techniques repliés dans un onglet
« Diagnostic » plutôt qu'en bas de page.

---

## 5. Découpage en étapes

| # | Étape | Livrable | Vérification |
|---|---|---|---|
| 0 | **Vérifications techniques** (1-2 j) | Petit écran de test dans le volet | Versions d'API PowerPoint réellement disponibles (1.8 ? 1.9 ?) ; lecture du fichier ouvert (temps, taille : 35 Mo pour ce masque) ; remplissage d'une zone d'image ; suppression d'une zone ; formes colorées ; tableau ; tags |
| 1 | **Socle et nouveau volet** | Volet conversationnel, Settings et Diagnostic, client LLM à sorties structurées, état persisté dans le document | Échange de chat de bout en bout avec le modèle choisi |
| 2 | **Lecture du masque** | Profil de charte + écran « Charte » + cache | Sur le masque In Extenso : les 11 rôles attendus, les 7 faux amis neutralisés ; sur un document vierge (masque Office par défaut) : rôles minimaux détectés |
| 3 | **Brief et plan** | Plan généré, modifiable dans la carte | 3 sujets tests, dont la Roadmap DSI rejouée à partir de son brief |
| 4 | **Rendu des modèles** | Modèles « zones » (couverture, sommaire, intercalaire, texte, colonnes, image+texte, galerie, verbatim, fin) puis « composés » (cartes, chiffres clés, étapes, frise, tableau) | Comparaison visuelle avec la Roadmap DSI ; pas de débordement ; pied de page et numéros corrects |
| 5 | **Visuels** | Recherche, choix et insertion dans les zones d'image, crédits | Image bien dans la zone et non posée par-dessus |
| 6 | **Finitions** | Récapitulatif et alertes, reprise après erreur, nettoyage du code hérité | Génération d'une présentation de 15 à 25 diapositives sans intervention |

### Résultats de l'étape 0 (21/12/2026, PowerPoint Windows 16.0.20625, document créé depuis le masque)

Les 12 vérifications passent. **PowerPointApi disponible jusqu'à la 1.10** (1.11 et 1.12 absentes).

| Vérification | Résultat | Conséquence pour la suite |
|---|---|---|
| Lecture du document ouvert | 1,5 Mo en 0,3 s ; analyse XML en 44 ms | Analyse du masque à chaque ouverture, sans attente perceptible |
| Dispositions API ↔ XML | 43/43, même ordre, mêmes noms | Rapprochement par position dans le masque, fiable |
| Zones typées | Chaque zone retrouvée par type + position, écart 0 pt | Remplissage par type et position ; **les noms sur la diapositive sont en anglais** (« Title 2 », « Picture Placeholder 1 ») alors qu'ils sont en français dans le masque : 8e faux ami |
| Image par `fill.setImage` | Fonctionne, mais **l'image est étirée** (aucun recadrage) | Recadrer l'image aux proportions de la zone avant de l'envoyer |
| Image par sélection + insertion | Remplace bien la zone, recadrage « remplir » correct | Solution de repli ; inconvénient : change la diapositive affichée |
| Suppression des zones vides | OK | Cadre « titre seul » obtenu à partir de `Contenu 3 colonnes` |
| Formes, couleurs, polices | OK (cartes, chevrons, ligne, zone de texte) | Texte des formes centré par défaut : forcer l'alignement à gauche |
| Ligne horizontale (`addLine`, hauteur 0) | **Rendue en diagonale** | Corriger la hauteur après création, ou utiliser un rectangle fin |
| Tableau | OK, style du thème (rouge) appliqué | Styles de tableau à piloter |
| Tags | OK (clés mises en majuscules) | Traçabilité pour le lot 2 confirmée |
| Export d'une diapositive | OK (~1,1 Mo) | Aperçus et contrôle possibles au lot 2 |
| Pied de page | Affiche « TITRE DE LA PRESENTATION » (texte du masque) | Renseigner le pied de page avec le titre de la présentation |

### Résultats de l'étape 2 (21/12/2026, vérifié dans le navigateur sur les fichiers)

Code : `src/template/` (`ooxml.ts` lecture, `classify.ts` rôles/zones/palette/alertes,
`review.ts` relecture IA, `cache.ts`), `src/office/templateLoader.ts`, écran `CharterView`.

| Critère | Masque In Extenso (43 dispositions) | Masque Office vierge (11 dispositions) |
|---|---|---|
| Rôles | Les 11 rôles attendus ; 15 couvertures, 7 intercalaires, 7 sous-intercalaires, 6 verbatims regroupés en variantes | 6 rôles : couverture, intercalaire, contenu, image à droite, colonnes (2), titre seul ; 3 dispositions non utilisées (texte vertical, contenu avec légende) |
| Faux amis | Noms trompeurs signalés (`1_Illustration gauche…`, `1_Disposition Partie SOFT YELLOW`) ; illustrations figées ; dk2/lt2 écartés du texte et du fond ; « DATE - AUTEUR » de type contenu traité en sous-titre ; noms de zones dupliqués ignorés (idx + position) | Aucun |
| Cadre des mises en page composées | « Contenu 3 colonnes » (pas de « titre seul ») ; zone de contenu 30,4 × 11,8 cm, bande « message » sous le titre | « Titre seul » |
| Contrôles en plus | Le numéro « 00 » des intercalaires dépasse du cadre (alerte automatique) ; l'IA signale le verbatim qui recouvre le pied de page | — |
| Temps | Classification 2 ms ; profil en cache par empreinte du masque | idem |

La relecture par l'IA tourne une fois par version du masque, n'a corrigé aucun rôle sur les
deux masques et ne répète pas les alertes déjà affichées. Les corrections manuelles de rôle
sont gardées en cache et survivent à une réanalyse. **Reste à vérifier dans PowerPoint** : le
rattachement des dispositions à leur identifiant (`layoutId`).

### Résultats de l'étape 3 (21/12/2026, vérifié dans le navigateur avec claude-sonnet-5-5)

Code : `src/planner/` (catalogue des modèles, schéma du plan, génération), `src/prompts/plan.ts`,
carte `src/ui/PlanCard.tsx`.

- **Parcours** : l'assistant cadre la demande (au plus trois questions, deux tours au plus), puis
  écrit un marqueur invisible qui lance la préparation du plan ; un bouton « Préparer le plan »
  permet de ne pas attendre. Le plan arrive en 15 à 27 s, avec une carte d'attente.
- **Partage des rôles** : l'IA ne choisit que le fond (parties, titre, message, modèle, contenu
  prévu). Couverture, sommaire, intercalaires, numérotation « 01 — » et fin sont ajoutés par le code.
- **Carte modifiable** : titres, messages, contenu prévu, modèle de mise en page (limité aux modèles
  possibles avec le masque), intercalaire, sommaire, fin ; monter, descendre, supprimer (avec
  annulation), ajouter. Les modifications sont enregistrées dans le document.
- **Modification par la conversation** : « ajoute une diapositive sur les risques » produit un
  plan v2 qui garde les modifications manuelles ; l'ancienne version est repliée.
- **Trois sujets tests** :
  - *Roadmap DSI rejouée* : 18 diapositives (11 de contenu) : synthèse, point de départ, ce qui
    change, 8 chantiers en 3 vagues (frise), contenu des chantiers, budget par année, coûts / activité,
    risques, décision — même logique que l'original (qui en compte 27).
  - *Baromètre social, CODIR, 10 min* : 13 diapositives (7 de contenu), décision attendue en clôture.
  - *Restitution d'audit cyber, 30 min* : 21 diapositives (14 de contenu), plan d'action en frise.
  - Les chiffres absents du brief sont marqués « [à compléter : …] » au lieu d'être inventés.
- **Demande vague** (« une présentation sur l'IA générative ») : trois questions de cadrage, pas de plan.
- **Limite** : la synthèse d'ouverture sort souvent en « liste à puces » ou « chiffres clés » ;
  la Roadmap utilise un format « libellé | texte » sur 4 lignes, à ajouter comme modèle à l'étape 4.

### Résultats de l'étape 4 (21/12/2026, vérifié dans PowerPoint Windows avec claude-sonnet-5-5)

Code : `src/render/` (`deck.ts` déroulé et choix des dispositions, `content.ts` et `specs.ts`
rédaction par modèle, `office.ts` primitives Office, `compose.ts` compositions, `build.ts`
orchestration), bouton et suivi dans la carte de plan.

- **Déroulé** ajouté par le code : couverture (titre, sous-titre ou mois en cours), sommaire,
  intercalaires numérotés dont la couleur tourne (orange, rouge, violet… ; la couleur de la
  couverture passe en dernier, comme dans la Roadmap), fin « MERCI ». Pied de page = titre de la
  présentation. La première diapositive vide d'une présentation neuve est supprimée.
- **Contenu** : un appel IA par diapositive, quatre en parallèle, avec un schéma propre au modèle et
  des budgets de mots ; les données manquantes restent « [à compléter : …] » et sont listées dans
  le récapitulatif. 17 diapositives (11 rédigées) créées en 10 à 15 s.
- **Modèles à zones** (dispositions du masque) : liste à puces, texte et image (alternance gauche /
  droite, image laissée vide pour l'étape 5), images légendées, verbatim.
- **Modèles composés** sur le cadre « Contenu 3 colonnes » (titre « 01 — … », ligne message en
  zone de texte, corps dans la zone de contenu) : lignes (synthèse, nouveau modèle), cartes
  numérotées, chiffres clés, étapes en chevrons, frise, comparaison, tableau natif, colonnes ;
  bandeau de conclusion facultatif, placé sous le contenu. Taille des textes ajustée à la place.
- **Tags** sur chaque diapositive (`INEXIA_KIND`, `INEXIA_PATTERN`, `INEXIA_PLAN_SLIDE`,
  `INEXIA_SPEC`) pour le lot 2.
- **Écueils Office.js rencontrés** : une bordure de tableau d'épaisseur 0 et de transparence totale
  est refusée (InvalidArgument) ; les lignes sont dessinées en rectangles fins.
- **Voyant de charte** : vert (prête, défauts du masque sans effet), orange (charte partiellement
  couverte : type de diapositive manquant, dispositions introuvables), rouge (bloquant, avec un
  court message). Les défauts du masque sont « à transmettre », sans alerte.
- **Outil de développement** : canal de test (`/__dev/bridge`, serveur de dev uniquement) qui fait
  exécuter un script par le volet ouvert dans PowerPoint, et plan d'essai couvrant tous les modèles
  (`src/dev/fixtures.ts`). Voir `docs/DEV.md`.
- **Reste à faire** : images (étape 5) ; « Recréer » ajoute une nouvelle série à la fin (pas de
  remplacement) ; sur d'autres masques, contrôler la place de la ligne message.

### Résultats de l'étape 5 (21/12/2026, vérifié dans PowerPoint Windows)

Code : `src/images/` (`search.ts` recherche et recadrage, `insert.ts` pose dans la zone),
`src/ui/PhotoPicker.tsx`.

- **Clés** Unsplash et Pexels dans les Réglages (facultatives : sans clé, zones laissées vides et
  signalées). Les anciens services, avec leurs clés en clair, sont supprimés du code, ainsi
  qu'axios. Les clés restent dans l'historique Git et sur GitHub : **à renouveler** chez Unsplash
  et Pexels.
- **Choix automatique** à la création : requête en anglais rédigée par l'IA avec le contenu,
  recherche dans les deux sources (résultats entrelacés, orientation de la zone), une photo
  différente par zone. 4 images en 4 à 5 s en plus.
- **Recadrage** dans le volet aux proportions exactes de la zone (centré, JPEG ≈ 500 Ko), donc
  aucune déformation ni recadrage PowerPoint à reprendre.
- **Pose** : zone vide sélectionnée puis insertion, l'image remplace la zone et reste liée à la
  disposition. Remplacement : supprimer l'image supprime aussi la zone dans PowerPoint ; la
  nouvelle image est posée au même emplacement et aux mêmes dimensions.
- **Crédits** : texte de remplacement (« Photo : auteur sur Unsplash (lien) ») et tag
  `INEXIA_PHOTO` ; signalement d'utilisation à Unsplash (règle de son API).
- **Volet** : vignettes des images dans le récapitulatif ; un clic ouvre la recherche (mots-clés
  modifiables, « Autres photos ») et remplace l'image.
- **Robustesse** : une diapositive refusée par PowerPoint est supprimée puis refaite en texte simple,
  et signalée, au lieu d'arrêter la création (cas vu une fois, non reproduit).
- **Pas encore fait** : couverture illustrée (l'image des couvertures est décorative dans ce
  masque) ; pictos de la charte.

### Résultats de l'étape 6 (21/12/2026, vérifié dans PowerPoint Windows avec claude-sonnet-5-5)

- **Test de bout en bout sans intervention** : brief d'une proposition de modernisation de la
  fonction finance (client BTP fictif), plan rédigé en 32 s, puis 26 diapositives (19 de contenu,
  4 parties, 5 photos) créées en 18,7 s, sans échec. Aucun débordement, couleurs des parties
  respectées, 14 diapositives signalées « à compléter » (budget détaillé, noms, dates absents du
  brief).
- **Série de diapositives** : chaque création est tagguée (`INEXIA_BUILD`) et ses diapositives
  sont mémorisées avec le plan. « Recréer » propose de **remplacer** la série précédente (la
  nouvelle prend sa place, ce qui suit reste après) ou d'**ajouter à la suite**. L'ancienne série
  n'est supprimée que si la nouvelle va au bout.
- **Interruption** (arrêt ou erreur) : les diapositives déjà créées sont gardées et signalées ;
  « Recréer » les remplace, ou un lien les supprime.
- **Récapitulatif** : diapositives à compléter (couverture comprise) et échecs cliquables pour
  afficher la diapositive dans PowerPoint ; zone d'image sans photo signalée ; un clic sur une
  vignette d'image affiche aussi sa diapositive.
- **Nettoyage** : dossier `.bolt` et dernières mentions de Mistral supprimés (nom du paquet,
  fournisseur dans le manifeste) ; lint réparé (ESLint 9, `npm run lint`) et
  `npm run typecheck` ajouté.
- **Pistes d'amélioration vues au test** : sur les modèles composés peu remplis (cartes, chiffres
  clés), le bas de la zone reste vide ; centrer verticalement ou agrandir les blocs. Sous-titre de
  couverture parfois « [à compléter : date] » au lieu du mois en cours.

Le **lot 2** (modifier et contrôler les diapositives) s'appuiera sur les tags et les
spécifications enregistrées : régénérer une diapositive, changer de modèle, raccourcir un texte,
vérifier la conformité d'une présentation existante.

---

## 5 bis. Lot 2 et compléments (nuit du 21 au 22/12/2026, vérifié dans PowerPoint Windows)

Tout est en commits locaux sur `Refonte` (non poussés), testé dans « Baromètre social 2027 ».

### Fichiers joints, recherche web, création directe, connecteurs

- **API Responses** du proxy LiteLLM (`/v1/responses`) à la place de Chat Completions, avec
  repli automatique sur Chat Completions si le modèle ou le proxy la refusent. Vérifié avec
  `claude-sonnet-5-5` et `gpt-6-luna` : recherche web (`web_search`), sources renvoyées et
  affichées sous la réponse. Claude laisse parfois des balises `<invoke name="cite">` dans le
  texte : elles sont retirées.
- **Fichiers joints** (menu « + », glisser-déposer, coller) : PDF et images transmis tels quels
  au modèle ; Word, Excel, PowerPoint, CSV, texte lus dans le volet et transmis en texte. 20 Mo
  au plus par message. Ils servent au plan et à la rédaction de chaque diapositive.
- **Créer directement** (menu « + ») : les diapositives sont créées dès que le plan est rédigé ;
  la carte du plan reste disponible pour modifier et recréer.
- **Connecteurs** (API, MCP) : registre et réglages prêts (nom, type, adresse, clé), aucun appel
  encore ; ils s'afficheront dans le menu « + » et seront offerts au modèle comme outils.

### Visuels de la trame graphique

- `scripts/build_library.py` extrait **20 visuels** de la trame (`Trame graphique nouvelle charte
  MAJ-07-04-2026.pptx`) vers `public/library/visuels.json` : chiffres clés (2), 2 à 7 éléments
  (flèches, pastilles, options, étapes, onglets, colonnes, panneaux, quadrants, six cartes),
  matrice SWOT, pyramide, entonnoir, frises à 4, 5 et 7 dates. Chaque visuel est un groupe de
  formes natives (modifiables) dont les textes d'exemple sont remplacés par des jetons.
- Trois nouveaux modèles proposés au planificateur : **SWOT**, **pyramide**, **entonnoir**.
- À la création, un visuel est retenu s'il a le bon nombre d'éléments et si les textes tiennent
  (réduction de police limitée à 28 %, 8,8 pt au moins) ; sinon la mise en page composée habituelle
  est utilisée. Les visuels sont alternés d'une diapositive à l'autre.
- Insertion : export de la diapositive, ajout du groupe dans son XML, réinsertion à la même place
  (≈ 0,3 s) ; aucune disposition ni masque étranger n'est ajouté au document.
- Réglage « Visuels de la trame graphique » (activé par défaut).
- ⚠ La trame porte la mention « C1 - Restreint (utilisateur habilité) » : `visuels.json` en
  reprend les formes. Vérifier la visibilité du dépôt GitHub avant de pousser.

### Actions sur la diapositive sélectionnée

Barre au-dessus de la zone de saisie, mise à jour quand la sélection change dans PowerPoint :
**Refaire** (nouvelle rédaction), **Modèle** (autre modèle, en reprenant le contenu actuel),
**Visuel** (vignettes des visuels de la trame qui conviennent au contenu, ou « Sans visuel » ;
sans appel au modèle), **Raccourcir**, **Reformuler**, **Modifier…**, puis **Annuler** (la
diapositive d'origine est remise à sa place). Sur une diapositive qui n'a pas été créée par
InexIA, Raccourcir, Reformuler et Modifier agissent texte par texte.

**Modifier une diapositive par une demande** : « @diapo5 ajoute une carte sur la paie » dans la
zone de saisie (taper « @ » ouvre la liste des diapositives ; « @slide5 » et « @d5 » marchent
aussi ; « Modifier… » pose la mention). La demande ne repasse pas par le plan : le contenu actuel
est modifié dans le même modèle (titre et message corrigés seulement s'ils deviennent faux) ; une
demande de modèle (« en frise », « sous forme de tableau ») refait la diapositive dans ce modèle.
La conversation garde la demande et le résultat ; Régénérer refait la modification.
La modification (et « Refaire ») peut consulter les connecteurs de l'utilisateur (Fulll…) : mêmes
outils et consignes que dans la conversation, consultations listées sous la note.

**Cohérence du plan** (diapositive créée à partir d'un plan) : après une action, le plan reprend
le titre, le message, le modèle et le contenu de la diapositive. Après une demande « @diapoN »,
l'IA cherche les autres diapositives du plan que la modification rend fausses ou incomplètes
(chiffre repris, synthèse, conclusion, recommandations qui en découlent ; 5 au plus, souvent
aucune) et les met à jour une à une, avec une consigne précise pour chacune ; la conversation
liste les diapositives touchées et pourquoi. Stop arrête la mise à jour en cours. Code :
`src/edit/impact.ts`.

**Annulation en cascade** : une modification forme un ensemble (diapositive demandée, diapositives
mises à jour par ricochet, plan d'avant). Sous le message de la conversation : « Tout annuler »
(du dernier changement au premier) et « Annuler » par diapositive ; le bouton Annuler de la barre
de diapositive annule aussi tout l'ensemble. Chaque diapositive rétablie reprend sa place et le
plan retrouve son état d'avant pour elle. Une diapositive retouchée depuis (empreinte de ses
textes différente) ou supprimée est laissée telle quelle et signalée (« annulée en partie ») ;
« Annuler quand même » la rétablit en perdant les retouches. Les copies restent en mémoire du
volet : plus d'annulation après un rechargement. Composant : `src/ui/ChangeUndo.tsx`.

**Retouches à la main** : PowerPoint ne signale pas les modifications de contenu, seulement les
changements de sélection. Chaque diapositive InexIA porte l'empreinte de ses textes (étiquette
`INEXIA_PRINT`, textes des groupes et tableaux compris, sans numéro, pied de page ni date), notée après chaque passage d'InexIA (création,
modification, image, annulation). Elle est comparée quand on quitte une diapositive, quand on
revient dans le volet, et pour toutes les diapositives à l'ouverture du volet (retouches faites volet
fermé). Une retouche met à jour le plan (titre, message) et affiche « Diapositive N retouchée à la
main » avec « Vérifier l'impact sur les autres diapositives », qui lance la même cascade que pour
une modification « @diapoN » (annulable). Non détectés : déplacements, couleurs, données d'un
graphique natif. Composant : `src/ui/ManualEdits.tsx`.

**Report dans le plan (étape A)** : à chaque retouche, l'IA compare les textes actuels à ceux notés
au dernier passage (`INEXIA_TEXTS`, sinon à la diapositive du plan) et la classe « forme », « ajout »
ou « changement de sens ». Ajout ou changement : contenu prévu et message du plan mis à jour ; forme :
plan inchangé, report possible sur demande. L'avis donne la décision, avec « Annuler dans le plan ».
Le bouton « Vers le plan » (barre de diapositive) relit une diapositive à la demande. La diapositive
affichée est aussi relue toutes les 3 s, PowerPoint ne signalant pas toujours le changement.
À venir : protection des diapositives (B), structure : ajouts, déplacements, suppressions (C),
propositions de mise en forme (D), graphiques Excel collés (E).
Durées mesurées : changement de visuel < 1 s, raccourcir/reformuler ≈ 3 s, refaire ou changer de
modèle ≈ 6 s.

Protection (étape B) : un changement de sens à la main protège la diapositive dans le plan (cadenas retirable, aussi posable à la main). Un nouveau plan la reprend telle quelle (les identifiants de diapositive se gardent d'un plan à l'autre), « Recréer » la copie au lieu de la réécrire, les actions InexIA et la mise à jour en cascade la laissent de côté. Limite : une diapositive retouchée sans changement de sens n'est pas protégée.

Structure (étape C, `src/edit/structure.ts`) : le plan suit les diapositives ajoutées, déplacées, dupliquées ou supprimées à la main après la couverture, avec « Annuler dans le plan ». Un intercalaire est reconnu à sa disposition de partie. Une diapositive ajoutée reçoit un modèle à la demande (« Appliquer un modèle ») ; tant qu'elle n'en a pas, « Recréer » la copie telle quelle. Limite : les numéros de partie ne sont pas recalculés dans les diapositives existantes.

Une diapositive collée depuis une autre présentation (étiquettes d'une série sans couverture ici) entre aussi dans le plan, sans appel à l'IA ; « Recréer » la copie.

Mise en forme proposée (étape D), au clic seulement : « Proposer une mise en forme » sur une diapositive ajoutée ou portant un tableau. Texte : l'IA propose un modèle (points clés → cartes, dates → frise), appliqué sur accord. Tableau : mis à la charte sur place, contenu inchangé.  Graphiques Excel collés (étape E) : même bouton. Le XML du graphique est réécrit (`src/edit/chartStyle.ts`) par export puis réinsertion de la diapositive : couleurs des séries, polices, quadrillage, fonds ; données, type, formats de nombre et classeur incorporé conservés. Hors champ : graphique collé en image, formats récents (cascade, compartimentage). La proposition choisit d'abord un modèle d'après le contenu (cellules du tableau, données du graphique comprises), et la diapositive est refaite avec le visuel de la trame s'il en existe un qui convient ; « Seulement la charte » garde l'objet tel quel. Un tableau de 9 à 20 lignes (6 colonnes au plus) reçoit le modèle « Tableau » avec ses cellules telles quelles. Au-delà, ou au-delà de 12 catégories ou 3 séries, seule la charte est appliquée, avec un titre et un sous-titre s'ils manquent. Le bouton est offert sur toute diapositive de contenu sans modèle InexIA, avec ou sans plan (hors couverture, sommaire, intercalaires et fin) ; le texte de l'utilisateur est mis en forme sans être complété, et un titre est proposé s'il manque. Sans l'option « Appliquer automatiquement » (menu « + », activée après confirmation), aucun changement du plan n'est fait sans accord (ajout, déplacement, suppression, retouche) ; la protection reste immédiate. Avec l'option, les diapositives ajoutées sont aussi mises en forme, sauf celles qui portent des images. En automatique, les avis vont directement dans « Dernier message », par lequel se rouvrent aussi les messages refermés. Une diapositive mise au modèle a toujours un titre et un sous-titre, reportés dans le plan.

### Vérification de conformité (bouton « Relire la présentation », avec le regard de l'IA)

Diapositives hors masque, polices et couleurs hors charte (une teinte proche d'une couleur du
thème est admise, les gris aussi), mentions « à compléter », textes qui débordent, zones vides.
Carte verte « Présentation conforme » ou orange « N points à revoir », regroupés par type, chacun
avec la marche à suivre et un lien vers la diapositive ; « Appliquer la police de la charte »
corrige les polices en un clic. 55 diapositives vérifiées en 0,2 s.

### Corrections faites en chemin

- **Tableaux** : PowerPoint refusait un tableau (InvalidArgument) dès que la somme des largeurs de
  colonnes différait de la largeur du tableau d'un arrondi ; la largeur est désormais la somme
  exacte. Ce défaut existait au lot 1 (tableaux remplacés par du texte simple).
- **Lecture du masque** : après de nombreuses insertions, PowerPoint a refusé la lecture du
  fichier (`getFileAsync`, erreur interne 5001) ; le masque est alors relu dans l'export d'une
  diapositive.

### Test de bout en bout (plan stratégique d'une coopérative agricole fictive)

Plan rédigé en 24 s, 21 diapositives créées en 8,2 s ; visuels de la trame choisis naturellement
(quatre panneaux, deux flèches, frise à 4 dates, puis SWOT après resserrement des consignes).
Un tableau en échec (défaut ci-dessus, corrigé et refait avec « Refaire »).

### Pistes

- Les deux visuels de chiffres clés sont rarement retenus (textes trop longs pour leurs cases).
- Contraste : sur le visuel « deux flèches », le texte blanc sur jaune est peu lisible (couleur
  de la trame) ; à recolorer avec l'accent de la partie.
- Brancher les connecteurs (outils MCP et API) sur les appels au modèle.

---

## 6. Risques et parades

| Risque | Parade |
|---|---|
| API 1.8 indisponible sur certains postes (Mac, anciennes versions, PowerPoint Web) | Vérification à l'étape 0 ; détection au démarrage et mode dégradé (repérage des zones par position) |
| Fichier ouvert lourd (35 Mo) à lire au démarrage | Lecture en arrière-plan, uniquement les XML utiles ; cache par empreinte |
| Texte qui déborde | Budgets de texte dans les spécifications ; réduction automatique ; alerte |
| Rendu hétérogène d'un modèle à l'autre | Grille commune, constantes de style tirées du profil, revue visuelle avec la Roadmap DSI comme référence |
| Le masque change | Analyse automatique, nouvelle analyse si l'empreinte change, corrections manuelles conservées |
| Confidentialité des contenus envoyés au LLM | Passage par LiteLLM (déjà le cas) ; rien n'est stocké hors du document |

---

## 7. Décisions (21/12/2026)

1. **Postes cibles** : PowerPoint Windows ; PowerPoint Web si cela ne demande pas de modification
   lourde. Pas de Mac.
2. **Document de départ** : les deux cas — nouvelle présentation créée depuis le masque, et ajout
   de diapositives à une présentation existante.
3. **Images** : Unsplash et Pexels conviennent pour l'instant.
4. **Grammaire des titres** : la ligne « message » sous le titre et la numérotation « 01 — » sont
   des **règles de la charte**.
5. **Langue** : français uniquement.

## 8. Lot 3 : relecture visuelle, puis Skills (plan validé le 23/12/2026)

### Relecture visuelle
- **R1 (fait). Mesures, sans IA** (`src/edit/layout.ts`) : textes mesurés avec leur police ; chevauchements, texte hors de son cadre ou de la diapositive, texte trop petit, texte presque invisible. Contrôle d'une diapositive modifiée quand on la quitte, et dans « Relire la présentation ».
- **R2 (fait, `src/edit/review.ts`). Regard de l'IA à la demande** (une diapositive inchangée n'est pas renvoyée au modèle tant que le volet reste ouvert) : image de la diapositive envoyée au modèle. Bouton « Relire » sur la carte de la diapositive ; relecture de la présentation à côté de « Refaire le plan ».
- **R3 (fait, `src/edit/layoutFix.ts`). Corrections** : liste fermée d'actions (déplacer, redimensionner, taille, couleur ou centrage vertical d'un texte, réduction d'un tableau ; suppression d'une zone de texte ajoutée à la main, seulement si une remarque la demande), annulables, un seul nouveau contrôle après correction. Chaque correction est simulée avant d'être écrite et refusée si elle crée ou aggrave un défaut ; les gestes proposés par l'IA sont pris en bloc ou pas du tout. En mode « Auto », seuls les textes qui débordent sont corrigés sans demander.
- **R4. Automatisation de R2** : seulement les diapositives modifiées, jamais deux fois le même état, après un temps sans modification, par lots, plafond réglé dans l'administration.

### Skills
Un Skill est une méthode réutilisable (consignes, fichiers attendus, calculs, trame cible, connecteurs), jamais du code exécutable. Fait dans la nuit du 23 au 24/12/2026.
- **Lot 1. Bibliothèque** (`server/skills.ts`, `src/admin/ui/Skill*.tsx`) : créer, modifier, dupliquer, publier, versions, import d'une archive au format standard (SKILL.md et références ; les scripts sont refusés). Un brouillon s'essaie avec son code « /essai-… ».
- **Lot 2. Choix** : menu « + » → Skills, ou « / » dans la conversation.
- **Lot 3. Trame** (`src/skills/outline.ts`) : ordre, titres et modèles respectés par le plan ; une diapositive facultative sans données est omise et signalée.
- **Lot 4. Chiffres** (`src/data/`) : voir ci-dessous.
- **Lot 5. Assistant de création** (`src/admin/assist.ts`, `server/assist.ts`) : conversation avec le modèle par défaut et la clé de l'application, exemples (Excel, CSV, PDF, Word, PPTX) lus dans le navigateur et jamais enregistrés. Après chaque réponse, le code essaie les formules sur le classeur, compare les chiffres à la présentation d'exemple et renvoie les erreurs à l'IA (deux corrections au plus). Avant publication, `src/skills/sensitive.ts` cherche les données de client (noms et chiffres des exemples, e-mail, SIREN, IBAN, montants).

- **Deux types de Skills** (`SkillContent.mode`) : « Restitution imposée » (diapositives, ordre, tableaux, couverture, dessin et couleurs fixés par la trame ; l'IA n'écrit que les phrases laissées libres) et « Méthode » (règles, vocabulaire et calculs ; forme choisie par l'utilisateur). Un Skill enregistré avant ce choix est « imposé » s'il a une trame.
- **Formes de restitution** (`src/render/compose.ts`) : toutes génériques, choisies par les plans d'après leur description (`src/planner/catalog.ts`) et remplies par l'IA ou par le code :
  - *Analyse d'écart* (`gap`) : une mesure entre deux éléments (réalisé et objectif, sites, personnes, modèles, périodes), ce qui la situe, et la même mesure sur 2 à 8 éléments ;
  - *Analyse comparative empilée* (`stack`) : composition de 1 à 6 ensembles, en montants à la même échelle ou en base 100 %, avec une à trois colonnes par ensemble (ressources et emplois, actif et passif) ; une « famille » donne la même teinte à des composantes de même nature ;
  - *Tuiles d'indicateurs* (`tiles`) : 5 à 8 indicateurs, anneau pour les parts en % ;
  - tableaux à groupes de lignes.
- **Export et import entre environnements** (`src/skills/transfer.ts`, `server/transfer.ts`, `src/admin/ui/SkillImport.tsx`) :
  - un fichier `<id>-v<n>.inexia-skill.json` : contenu complet, version, connecteurs et autres Skills requis (nom et identifiant). Ni code d'essai, ni auteur, ni adresse, ni autres versions ;
  - `uid` : identité du Skill, la même partout. À l'arrivée, le Skill reconnu passe à la version suivante et reste publié ou brouillon comme avant ; sinon il est créé en brouillon ;
  - connecteurs et Skills liés retrouvés par identité puis par nom, corrigeables avant l'import. L'aperçu signale version plus ancienne, modification locale, formule inconnue et données de client possibles ;
  - `PACKAGE_VERSION` : à augmenter quand un nouveau champ ne peut pas être ignoré par une version antérieure de l'application.
- **Connecteurs et recherche web pendant un Skill** (`src/skills/services.ts`, `src/ui/SkillServices.tsx`) :
  - le Skill active, coupe ou laisse au choix chaque connecteur et la recherche web ; `*` dans `connectorsOff` coupe tous ceux qu'il n'active pas. Un connecteur dont il attend une donnée est toujours activé ;
  - rien n'est écrit dans les réglages : `live` (appliqué) est recalculé depuis `settings` (utilisateur, seul enregistré) et le Skill. Skill retiré, conversation changée ou droit perdu : les réglages d'origine s'appliquent aussitôt. Dans le store, enregistrer toujours à partir de `userSettings` ;
  - l'utilisateur lit ce qui change sous le nom du Skill, voit ces réglages verrouillés dans « + », et est prévenu du retour à la normale ;
  - un Skill peut dépendre d'un autre (donnée de type « Autre Skill ») : ses consignes et annexes sont ajoutées, un seul niveau ;
  - droits par personne ou par groupe : à poser dans `server/access.ts`, seul point de passage des listes, des appels d'outils et des Skills. Le volet traite déjà le refus.
- **Données manquantes et services indisponibles** (`src/skills/needs.ts`, `src/ui/NeedsCard.tsx`, `src/connectors/errors.ts`) :
  - chaque donnée attendue (fichier, information, connecteur) porte un contrôle (formule) et une conduite si elle manque : demander, continuer en le signalant, ou ne pas créer ;
  - le code juge si la donnée est là. Avant le plan, une carte montre ce qui manque, les diapositives concernées, la cause, et propose : se connecter, réessayer, joindre un fichier, saisir les valeurs, continuer sans. Le choix est retenu pour la conversation, les absences sont écrites dans les notes du plan ;
  - connecteur ou autre Skill non ouvert à l'utilisateur : distingué d'une simple absence de connexion. On ne propose pas de se connecter, mais de demander l'accès puis de vérifier à nouveau ; connexion faite depuis la carte : la lecture reprend seule ;
  - connecteur saturé ou muet : un nouvel essai automatique ; accès refusé : aucun ; paramètre refusé : l'IA corrige une fois. Un échec rattrapé n'est plus affiché en erreur ;
  - l'assistant de création connaît les connecteurs actifs, prévoit ces cas pour chaque source, et ses contrôles refusent une source sans conduite prévue.

#### Trajet d'un chiffre
1. Le classeur joint est lu en entier dans le volet ; l'IA n'en reçoit qu'un aperçu s'il est volumineux. Une balance est reconnue dans un fichier ou dans la réponse d'un connecteur (un dossier à la fois, appels filtrés écartés).
2. Les calculs du Skill sont évalués par `src/data/formula.ts`, sans exécuter de code. Une donnée absente vaut « manquant », jamais zéro.
3. Les diapositives dont la trame porte des données (tableau, graphique, chiffres clés, cartes…) sont remplies par le code. Les autres sont rédigées par l'IA avec les valeurs calculées.
4. Après la création, tout chiffre rédigé qui ne se retrouve ni dans les données ni dans la conversation est signalé (« Chiffres à vérifier »). Le volet montre chaque calcul et son origine.
Les données restent en mémoire du volet : après une fermeture, le fichier est à rejoindre.

#### Écrire un calcul
| Formule | Sens |
|---|---|
| `-SOLDE("70")`, `SOLDE("601-605 sauf 6094")` | solde des comptes ; `DEBIT`, `CREDIT`, `DEBITEURS`, `CREDITEURS` |
| `ca[-1]`, `EVOL(ca)`, `TENDANCE(ca)`, `POINTS(taux)` | exercice précédent, variation, phrases |
| `SOMME("*";"Coût";"Date";mois;"Service";"<>Total")` | colonne avec critères ; `MOYENNE`, `NB`, `MIN`, `MAX` ; « * » : la feuille qui a ces colonnes |
| `VALEUR("Synthèse";"Total";"2026")`, `CELLULE("Synthèse";"B12")` | tableau croisé, cellule précise |
| `MOIS(DONNEE("Mois");-1)`, `DERNIER_MOIS("*";"Date")` | mois décalé, mois le plus récent |
| `DONNEE("Effectif moyen")` | information donnée par l'utilisateur |
| `INDICATEUR("Nombre d'employés")` | indicateur social lu mois par mois par Fulll : moyenne, ou cumul si les douze mois sont connus |
| `SECTEUR("Achats consommés")`, `SECTEUR("…";"montant")`, `SECTEUR("Échantillon")` | moyenne du secteur, nombre d'entreprises ; vide si l'échantillon est insuffisant |

Données d'une diapositive, une ligne par rangée, cellules séparées par « | » : `Marge | {marge} | {EVOL(marge):+%1}` ; `=` ligne de total ; `?` omise si nulle ; `{ca[-4..0]}` une cellule par exercice ; `~ Service ; 8 | {…element…}` une ligne par service, les 8 plus forts puis « Autres » ; `~ Date (mois) ; 12 ; mois | {…}` les 12 mois finissant au mois présenté ; `* {…} | légende` chiffre à retenir d'un graphique ; `> phrase` conclusion ; `---` ou `--- Titre` sépare deux groupes de lignes.
L'écriture propre à chaque modèle est dans `DATA_HELP` (`src/data/grid.ts`), affichée dans l'éditeur de trame et donnée à l'assistant. Une colonne titrée sans aucune valeur est retirée.

Après chaque lecture d'un connecteur, l'application rappelle à l'IA ce que le Skill attend encore (exercices, indicateurs, secteur), puis lui donne les calculs faits.

#### Vérifications
- Tests : `npm test` (données fictives).
- Skill « Présentation des indicateurs financiers » : 101 calculs repris de son script Python, 370 valeurs identiques sur 5 exercices fictifs. Seule différence voulue : pas de pourcentage quand le signe change.
- Assistant : 22 chiffres sur 22 d'une présentation d'exemple fictive retrouvés au premier essai (gpt-6-luna).
- Fulll jusqu'aux diapositives : essayé sur trois dossiers réels avec claude-haiku-5-5, chiffres comparés aux présentations du cabinet.
- Limites connues : la rémunération du dirigeant n'est isolée que si elle est au compte 644 ; un emprunt repris en brut dans les à-nouveaux gonfle du même montant les nouveaux emprunts et les remboursements ; les délais clients et fournisseurs diffèrent parfois de quelques jours.
- PowerPoint refuse un tableau dont une ligne est moins haute que son texte : la taille du texte suit la hauteur disponible.

### Décisions
1. Relecture automatique par l'IA en option ; mesures gratuites toujours actives.
2. Corrections proposées ; appliquées seules en mode « Auto » pour les cas sûrs seulement.
3. Modèle de relecture dédié, choisi dans l'administration.
4. Skills créés par les administrateurs d'abord.
5. Fichiers d'exemple non conservés.

## 9. Accueil, reprise d'un document et sélection multiple (fait)

- **Accueil** (`src/edit/scan.ts`) : à l'ouverture du volet, scan sans IA (moins d'une seconde) : diapositives créées par InexIA, polices, couleurs et masque. Le masque In Extenso est reconnu aux couleurs du thème. Le message propose la reprise (Oui / Non) ; il n'est pas affiché si la conversation a déjà un plan.
- **Reprise** (`src/edit/convert.ts`) : lecture complète, plan de toute la présentation, réécriture sur place (contenus rédigés trois à la fois). Rien ne se perd : lignes et chiffres absents détectés par le code, second essai, puis texte d'origine dans les commentaires ; commentaires du présentateur et liens conservés (`src/edit/notes.ts`) ; image principale reposée entière. SmartArt, vidéos, objets liés, plusieurs images : diapositive gardée dans sa forme.
- **Sélection multiple** (`src/ui/MultiBar.tsx`) : actions appliquées aux diapositives concernées, les autres boutons sont grisés ; « @diapo2,4-6 … » dans la conversation.
- **Autre masque** (`src/office/charter.ts`, `server/charter.ts`) : le serveur garde le masque In Extenso seul (`server-data/library/charte.pptx`, tiré d'un import de l'administration, sans son contenu). Le volet insère sa diapositive vide avec la mise en forme d'origine : le masque et ses dispositions entrent dans le document, les diapositives sont reprises, puis la diapositive vide est retirée. Les diapositives gardées dans leur forme (SmartArt…) passent aussi sur ce masque. Tout annuler rend le masque d'origine.

## 10. Ajout et modification sans plan (fait)

- L'assistant reçoit la liste des diapositives ouvertes et choisit une action (`src/prompts/system.ts`) : plan (présentation complète, plus de 5 diapositives, ou plan demandé), ajout de 1 à 5 diapositives, modification d'une ou plusieurs diapositives sans écrire « @diapo ».
- **Ajout** (`src/edit/add.ts`) : rédigé et posé après la diapositive affichée ou à l'endroit demandé, sans couverture ni plan, annulable. Si les diapositives viennent d'un plan, il est complété (et non refait) ; l'annulation l'en retire.
- « Recréer » remplace aussi les diapositives refaites ou ajoutées depuis dans la même série.

## 11. Variété des mises en forme (fait)

- **Hors plan** (`src/render/variety.ts`) : modèle, visuel, dessin et couleur les moins employés dans la présentation ; sous un intercalaire, la couleur de la partie.
- **Cartes** : quatre dessins (étiquette `INEXIA_LOOK`) quand aucun visuel de la trame ne convient.
- **Parties** : ordre des couleurs tiré au sort par plan (`PlanDoc.palette`), stable ensuite, sans répétition avant un tour complet. Les anciens plans gardent l'ordre du masque.

## 12. Visuels de la bibliothèque réellement utilisés (fait)

- Le rédacteur reçoit les nombres d'éléments et les longueurs que la bibliothèque active sait présenter (`visualBudgets`, `visualGuide`) ; un texte un peu trop long est resserré une fois, chiffres gardés (`fitToVisuals`). Une reprise « sans perte » n'est jamais resserrée.
- Visuels limités par leur hauteur : les textes de bord s'élargissent dans les marges (`withSides`, `widening`). Un visuel réduit garde ses textes à 10 pt si la place le permet.
- Sans visuel possible aujourd'hui : cartes à plus de 6, lignes à 4 ou 5, chiffres clés à 2 ou 4, étapes à 5, frise à 3 ou 6, tableaux de plus de 5 lignes ou sans colonne mise en avant.
