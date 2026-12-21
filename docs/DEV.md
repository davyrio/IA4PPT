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
