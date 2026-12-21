# Développement local

## Prérequis

- Node.js 20+ et PowerPoint pour Windows (Microsoft 365).

## Installation

```powershell
npm install
```

### Certificat HTTPS

Les compléments Office exigent un certificat HTTPS approuvé par Windows. Il n'est pas dans le dépôt :
chaque poste génère le sien.

```powershell
npx office-addin-dev-certs install
New-Item -ItemType Directory -Force .cert
Copy-Item "$env:USERPROFILE\.office-addin-dev-certs\localhost.crt" .cert\cert.pem
Copy-Item "$env:USERPROFILE\.office-addin-dev-certs\localhost.key" .cert\key.pem
```

Le certificat est valable 30 jours : relancer ces commandes à expiration.

## Lancer

```powershell
npm run dev
```

Le volet est servi sur https://localhost:3000.

## Charger le complément dans PowerPoint

```powershell
npx office-addin-dev-settings sideload manifest.xml desktop --app powerpoint
```

Puis, dans PowerPoint : Accueil → Compléments → compléments de développement → InexIA.

## Diagnostic

L'icône stéthoscope du volet lance les vérifications techniques (versions d'API, lecture du masque,
zones, images, formes, tableaux, tags). Avec `npm run dev`, le rapport est enregistré dans
`diag/last-report.json` (dossier ignoré par git).

## Tester la lecture du masque hors de PowerPoint

Le serveur de développement sert les fichiers du dossier désigné par la variable
`INEXIA_SAMPLES` (configurée dans `.claude/launch.json`, non versionné). Ouvrir
`https://localhost:3000/?sample=<fichier.pptx|.potx>` charge ce fichier à la place du document
ouvert : la pastille « Charte » et l'écran du même nom fonctionnent alors dans un navigateur.


## Tester le rendu dans PowerPoint (canal de test)

En développement, le volet ouvert dans PowerPoint écoute le serveur de dev : un script envoyé à
`POST https://localhost:3000/__dev/bridge/run` y est exécuté et son résultat renvoyé (JSON).
`GET /__dev/bridge/status` indique si un volet est connecté. Le script reçoit `ctx` :
`{ PowerPoint, Office, load(chemin) }`, où `load('/src/...')` importe un module de l'application.

```sh
curl -sk -X POST --data-binary @script.js https://localhost:3000/__dev/bridge/run
```

Exemple : créer la présentation d'essai qui couvre tous les modèles, sans appel à l'IA.

```js
const { loadTemplate } = await ctx.load('/src/office/templateLoader.ts');
const { buildDeck } = await ctx.load('/src/render/deck.ts');
const { renderItem } = await ctx.load('/src/render/build.ts');
const fx = await ctx.load('/src/dev/fixtures.ts');
const { profile } = await loadTemplate();
const deck = buildDeck(fx.plan, profile);
for (const item of deck.items) await renderItem(item, deck, profile, item.kind === 'content' ? fx.specs[item.slide.pattern] : undefined);
```

Le canal n'existe que sur le serveur de dev (`apply: 'serve'`) et dans le volet lancé en mode
développement : il est absent de la version livrée. Attention, le script agit sur la présentation
ouverte.

## Régénérer la bibliothèque de visuels

Les visuels de la trame graphique sont décrits dans `scripts/build_library.py` (diapositive
source, modèles et nombres d'éléments acceptés, formes à retirer, jetons de texte). Après une
modification de la trame ou du manifeste :

```sh
python scripts/build_library.py "<trame>.pptx" public/library/visuels.json
```

`scripts/library_analyse.py "<trame>.pptx" <numéro>` liste les zones de texte d'une diapositive
de la trame (identifiants, positions) pour écrire une entrée du manifeste. Python 3 avec `lxml`.

## Lecture du masque de secours

Si PowerPoint refuse la lecture du fichier ouvert (erreur interne 5001 de `getFileAsync`,
observée après de nombreuses insertions dans une même session), le masque est relu dans l'export
d'une diapositive (`exportAsBase64`), qui contient le masque, les dispositions et le thème.
