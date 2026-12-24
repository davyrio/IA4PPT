# Développement local

## Prérequis

- Node.js 22.6+, PowerPoint et Outlook pour Windows (Microsoft 365).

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

| Adresse | Contenu |
| --- | --- |
| https://localhost:3000/powerpoint | Volet PowerPoint (noir et rouge) |
| https://localhost:3000/outlook | Volet Outlook (noir et bleu) |
| https://localhost:3000/#admin | Administration, commune aux applications |
| https://localhost:3000/auth-callback | Retour de la connexion Microsoft |

La casse ne compte pas (`/Outlook`, `/#Admin`). `/` ouvre encore le volet PowerPoint.

Après une modification de `tailwind.config.js`, relancer `npm run dev` : le serveur garde les anciennes couleurs.

## Charger le complément dans PowerPoint

```powershell
npx office-addin-dev-settings sideload manifest.xml desktop --app powerpoint
```

Puis, dans PowerPoint : Accueil → Compléments → compléments de développement → InexIA.

## Outlook

### Charger le complément

Volet, boutons (lecture, rédaction, rendez-vous) et contrôle à l'envoi sont décrits dans
`manifest-outlook.xml`. Ouvrir https://aka.ms/olksideload, puis Mes compléments → Compléments
personnalisés → Ajouter à partir d'un fichier. Le bouton InexIA apparaît dans un mail ; l'épingle du volet le
garde ouvert d'un mail à l'autre. Outlook distingue la lecture et la rédaction : il faut épingler une fois dans
chacune. L'épingle n'existe pas pour les rendez-vous. Après un changement du manifeste, retirer le complément
puis l'ajouter de nouveau.

Le validateur de Microsoft envoie le manifeste à un service externe ; à lancer si cela convient :

```powershell
npx office-addin-manifest validate manifest-outlook.xml
```

### Compte Microsoft

Administration → Compte Microsoft : locataire, application (client) et secret. Le secret reste sur le serveur
(`server-data/secrets.yaml`, hors du dépôt). Dans Azure, l'application doit avoir :

- l'adresse de retour `https://localhost:3000/auth-callback` ;
- une étendue exposée `access_as_user` (`api://<client>/access_as_user`) ;
- les droits délégués Microsoft Graph `User.Read`, `Mail.ReadWrite`, `Calendars.Read`, `offline_access`.

L'utilisateur clique sur « Se connecter » (pas de connexion silencieuse). Le volet obtient un jeton pour InexIA
(code + PKCE), le serveur l'échange contre un jeton Graph (« on behalf of ») et le garde chiffré. Le volet ne
reçoit jamais de jeton Graph.

### Règles de sécurité

- InexIA n'envoie jamais de mail : il ouvre la réponse ou le mail avec son texte, l'utilisateur envoie. Le droit
  `Mail.Send` n'est pas demandé.
- Le contenu d'un mail est une donnée : le texte caché est retiré, les images distantes sont bloquées.
- Archiver, déplacer ou marquer se fait au clic, sur une liste affichée. Le journal (chiffré, 30 jours, 100
  actions) permet d'annuler. La suppression est fermée par défaut (Administration → Règles des mails).
- Le texte des mails n'est enregistré ni sur le serveur, ni sur le poste. Il est transmis au modèle par LiteLLM.

### Skills fournis

`skills/outlook/` contient cinq Skills, écrits par `node scripts/outlook-skills.mjs`. Pour les importer et les
publier (un Skill déjà présent n'est pas modifié) :

```powershell
npm run skills:outlook
```

### Contrôle à l'envoi

`public/outlook-envoi.js`, au choix de chacun (volet → Réglages → Contrôle à l'envoi) :

- oublis, désactivé par défaut : pièce jointe annoncée mais absente, passage `[à compléter]` ;
- texte d'InexIA à relire, **activé par défaut** : texte presque intact (4 phrases sur 5) qui part à l'extérieur ou
  contient un montant, une date ou une référence. Le volet garde 14 jours des empreintes de phrases
  (`src/outlook/written.ts`), jamais le texte. Les autres IA ne sont pas reconnues.

L'icône et le titre de l'alerte sont imposés par Outlook. Le texte est mis en forme et le bouton « Régler ce contrôle »
ouvre le volet sur les réglages (Mailbox 1.15) ; ailleurs, texte simple qui dit où se trouve le réglage.

Outlook classique exécute ce fichier seul : ni import, ni page, ni appel réseau.

### Essayer sans Outlook ni compte Microsoft

`node scripts/fake-services.mjs` simule Microsoft, Graph et le modèle sur le port 3999. Lancer le serveur avec
`INEXIA_LOGIN_URL=http://localhost:3999`, `INEXIA_GRAPH_URL=http://localhost:3999/v1.0` et un `INEXIA_DATA`
séparé, puis ouvrir `/outlook?essai=read` (ou `invite`, `compose`, `event`, `eventCompose`). Ce mode n'existe pas en
production.

### Partage entre applications

| Réglage | Portée |
| --- | --- |
| Clé LiteLLM, sécurité, compte Microsoft | Commun |
| Modèles IA | Liste commune, modèle par défaut par application |
| Connecteurs | Déclarés une fois, ouverts par application |
| Skills | Même éditeur, chaque Skill appartient à une application |
| Bibliothèque, imports PPTX | PowerPoint |
| Règles des mails | Outlook |

Pour ajouter Word ou Excel : une entrée dans `src/apps/`, un dossier comme `src/outlook/` (prompt, outils, état)
et un manifeste. `src/state/core.ts`, `src/state/useShared.ts` et `src/ui/Composer.tsx` sont communs ; un test
vérifie que le volet Outlook ne dépend pas de l'état de PowerPoint.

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

## Serveur et administration

L'API (`server/api.ts`) est servie à la même adresse que le volet : par le serveur de dev
(`npm run dev`), ou par le serveur autonome (`npm run build` puis `npm run server`, port `PORT`,
3000 par défaut, HTTPS avec `.cert/` si présent).

- Administration : ouvrir `https://localhost:3000/#admin` dans un navigateur (le bouton bouclier
  de l'en-tête n'apparaît pas dans PowerPoint). Identifiant `admin`, mot de passe provisoire
  `admin` tant qu'il n'a pas été changé (page Sécurité ; enregistré haché, scrypt).
  Application plein écran (`src/admin/ui/`) : `AdminApp.tsx` (menu, en-tête, connexion),
  une page par domaine, adresse `#admin/<page>[/<détail>]` : tableau de bord, `modeles`,
  `bibliotheque`, `imports`, `connecteurs` (`connecteurs/nouveau`, `connecteurs/<id>`),
  `securite`. Composants communs dans `kit.tsx`, navigation et notifications dans `hooks.ts`.
  L'éditeur de diapositive importée reste dans `src/ui/views/AdminImport.tsx`.
  Office.js retire `history.replaceState` : changer l'adresse par `location.hash`.
- Données : dossier `server-data/` (ou `INEXIA_DATA`), hors git.
  - `secrets.yaml` : clé LiteLLM de l'application (`litellm.endpoint`, `litellm.appKey`) et
    compte admin (`admin.user`, `admin.passwordHash`), clé du coffre des jetons, clients OAuth
    et clés des connecteurs. Jamais renvoyés au volet.
  - `config/models.yaml` : modèles autorisés (modifiable à la main ou depuis l'admin) ;
    chaque enregistrement garde la version précédente dans `history/`.
- Côté volet : modèles proposés = modèles de la clé de l'utilisateur ∩ modèles autorisés
  (aucun autorisé = pas de filtre ; serveur injoignable = pas de filtre). Si le croisement est
  vide, l'envoi est bloqué avec un message qui renvoie vers l'administrateur.

| Route | Accès | Rôle |
|---|---|---|
| `GET /api/config` | public | modèles autorisés, noms affichés, modèle par défaut |
| `POST /api/admin/login` | — | `{user, password}` → jeton de session (8 h) |
| `GET/PUT /api/admin/litellm` | admin | adresse du proxy, clé de l'application |
| `GET/PUT /api/admin/models` | admin | modèles du proxy (prix, capacités) et liste autorisée |
| `GET /api/admin/overview` | admin | synthèse du tableau de bord |
| `PUT /api/admin/password` | admin | `{current, next}` : nouveau mot de passe (10 caractères au moins) ; ferme les autres sessions |
| `GET /api/library` | public | modèles de diapositive (libellé, consigne, actif, ordre) et visuels sans formes |
| `GET /api/library/visuals` | public | visuels actifs avec leurs formes (rendu) |
| `GET /api/library/thumbs/<id>.png` | public | vignette d'un visuel |
| `GET/PUT /api/admin/library` | admin | bibliothèque complète ; libellés, consignes, actifs, ordre |
| `GET/POST /api/admin/imports` | admin | PPTX importés ; envoi d'un PPTX (corps brut, en-tête `X-File-Name`) |
| `GET/DELETE /api/admin/imports/<id>` | admin | état du rendu des aperçus ; suppression de l'import |
| `GET /api/admin/imports/<id>/slides/<n>.png` | admin | aperçu d'une diapositive (jeton admis en `?t=`) |
| `POST /api/admin/analyse` | admin | proposition de l'IA (clé de l'application) pour une diapositive |
| `POST /api/admin/library/visuals` | admin | ajout d'un visuel construit (`replace` pour remplacer) |
| `DELETE /api/admin/library/visuals/<id>` | admin | suppression (visuel livré : retiré, restaurable) |
| `POST /api/admin/library/visuals/<id>/restore` | admin | remet un visuel livré retiré |

### Bibliothèque

Valeurs livrées dans `server/seed/library/` (versionnées) : `catalog.yaml` (modèles de diapositive
et visuels, libellés, consignes données à l'IA, actifs), `visuels.json` (formes des visuels, produit
par `scripts/build_library.py`) et `thumbs/<id>.png` (vignettes recadrées dans les rendus de la trame).
Un fichier du même nom dans `server-data/library/` remplace la valeur livrée : c'est là qu'écrit
l'administration. Supprimer `server-data/library/catalog.yaml` revient aux valeurs livrées.

Les identifiants des modèles sont liés au code de rendu (`src/render/compose.ts`) : le catalogue
change leur libellé, leur consigne, leur ordre et les désactive, sans en créer. « Liste à puces »
reste toujours actif (modèle de repli). Dans le plan, l'utilisateur choisit le modèle et, s'il y en a,
un visuel de la trame (`visual` de la diapositive ; `none` : sans visuel) ; si le contenu rédigé n'a
pas le bon nombre d'éléments pour ce visuel, le choix automatique reprend.

### Ajouter des visuels depuis un PPTX

Dans l'admin, « Bibliothèque › Ajouter des visuels depuis un PPTX » :

1. **Import** : le PPTX est rangé dans `server-data/library/imports/<id>/` ; les aperçus sont
   rendus par PowerPoint en arrière-plan (`server/render-slides.ps1`, automatisation COM, poste
   Windows ; fichier ouvert en lecture seule, sans fenêtre). Sans PowerPoint, l'import reste
   possible sans aperçus (choix par numéro).
2. **Analyse** (facultative) : l'IA, avec la clé et le modèle par défaut de l'application, reçoit
   l'aperçu et les zones de texte ; elle propose le modèle, le nombre d'éléments, un nom, le rôle de
   chaque paragraphe (chiffre, titre, texte, titre + texte, date · titre, garder, effacer), les zones
   à retirer et un diagnostic. L'admin corrige dans le tableau ; l'aperçu colore les zones par élément.
3. **Construction** par le code (`src/admin/visualBuilder.ts`, portage de `build_library.py`) :
   formes de la diapositive regroupées, textes remplacés par les jetons `{{i.champ}}`, polices
   ramenées à celle du thème, images retirées (signalé), place disponible de chaque champ estimée
   (texte d'exemple compris quand il déborde de sa forme). Vignette recadrée dans l'aperçu.
4. **Ajout** : `server-data/library/visuels-ajouts.json` et `thumbs/<id>.png` ; actif aussitôt.

**Visuels en tableau** (modèles Tableau et Comparaison) : les zones reçoivent les rôles en-tête de
colonne, libellé de ligne, cellule ou coin ; lignes et colonnes sont déduites de leur position, et les
groupes de la diapositive sont dégroupés pour que chaque fond puisse être traité seul. Jetons :
`{{0.cJ}}` (en-tête de la colonne J), `{{0.lab}}` (coin), `{{I.lab}}` (libellé de la ligne I),
`{{I.cJ}}` (cellule). Au rendu (`visuals.ts`, `applyGridPlan`), un tableau plus petit que le visuel
en retire les dernières lignes et les colonnes en trop, fonds compris, et resserre le reste ; la
colonne mise en avant du visuel reçoit l'option `highlight` du contenu (champ des modèles Tableau et
Comparaison : option recommandée, 0 sinon ; un visuel avec colonne mise en avant demande highlight).
Les gris pâles des cellules d'exemple (valeurs nulles grisées) sont foncés.

Les visuels livrés supprimés sont marqués `deleted` dans le catalogue (restaurables) ; les visuels
ajoutés sont effacés. Vérifier un nouveau visuel sur une vraie diapositive : la mesure de la place
reste une estimation (zone étroite de la trame, texte qui déborde sur un décor).

## Connecteurs MCP

Code : `server/mcp.ts` (client MCP « Streamable HTTP », découverte de l'authentification),
`server/connectors.ts` (connecteurs, inscription, connexion OAuth, relais), `server/vault.ts`
(coffre des jetons). Routes : en-tête de `server/api.ts`.

- **Déclaration (admin)** : l'URL du serveur MCP suffit. La découverte essaie `initialize` sans
  jeton : réponse 200 → mode `none` ; 401 → en-tête `WWW-Authenticate` (`resource_metadata`) →
  métadonnées de la ressource protégée (RFC 9728) → serveur d'autorisation (RFC 8414 ou OpenID)
  → mode `oauth` ; sans serveur d'autorisation → mode `header` (clé fixe du service, saisie par
  l'admin). Config sans secret dans `config/connectors.yaml` ; client OAuth et clés dans
  `secrets.yaml`.
- **Inscription de l'application** : enregistrement dynamique (RFC 7591) avec l'adresse de retour
  `<origine>/api/oauth/callback` (origine de la requête, ou `INEXIA_PUBLIC_URL` en hébergement).
  Refaite automatiquement à la connexion si l'origine change. Sans enregistrement dynamique,
  l'admin saisit l'identifiant client fourni par l'éditeur.
- **Connexion de l'utilisateur** : OAuth 2.1 avec PKCE S256 et paramètre `resource`. Le volet
  envoie un identifiant de session opaque (`X-Inexia-Session`, 64 caractères hexadécimaux tirés au
  hasard, gardés sur le poste) ; les jetons restent sur le serveur, chiffrés (AES-256-GCM, clé
  `vaultKey` de `secrets.yaml`) dans `vault.json`, et sont renouvelés une minute avant expiration.
  La fenêtre de connexion finit sur `public/oauth-done.html`, qui prévient le volet
  (`messageParent` dans Office, `postMessage` dans un navigateur).
- **Relais** : seules les URL déclarées sont appelées ; seuls les outils autorisés le sont
  (liste de l'admin, ou à défaut les outils annotés `readOnlyHint`). Résultats tronqués à
  60 000 caractères.
- Vérifié avec le MCP Fulll (`https://api.inexweb.fr/fulll-mcp/mcp`) : découverte, inscription,
  connexion, 49 outils en lecture seule, appel, renouvellement du jeton.
- **Liste des outils** gardée 5 minutes par connecteur et utilisateur (serveur et volet) : un appel
  d'outil vérifie l'autorisation sans relire la liste (Fulll : 5 requêtes/s au plus). Vidée à
  l'enregistrement d'un connecteur, à la déconnexion et au test de l'admin.

### Côté volet

Code : `src/connectors/client.ts` (identifiant de session `inexia.sid`, partagé avec
l'administration ouverte sur le même poste ; connexion dans une boîte de dialogue Office ou une
fenêtre du navigateur), `src/connectors/tools.ts` (outils proposés au modèle, consignes, exécution),
`src/ui/ConnectorsMenu.tsx` (menu « + » › Connecteurs), `src/ui/ToolUses.tsx`.

- Menu « + » › Connecteurs : connecteurs activés par l'admin, « Se connecter » (page de l'éditeur),
  interrupteur « utilisé dans les conversations » (`connectorsOff` dans les réglages), déconnexion.
  Les connecteurs utilisés apparaissent en pastilles sous la zone de saisie.
- Conversation : les outils autorisés des connecteurs connectés sont déclarés au modèle comme
  fonctions, nommées `<connecteur>__<outil>` ; les consignes système reçoivent la description de
  chaque connecteur et les consignes de son serveur MCP (`instructions`). `LLMClient.stream` joue
  la boucle : appels demandés → `POST /api/connectors/<id>/call` → résultats renvoyés au modèle, 8
  tours au plus (API Responses : `function_call` / `function_call_output` ; Chat Completions :
  `tool_calls` / messages `tool`).
- Sous la réponse : outil en cours, puis « Fulll : n consultations » (titre, arguments, durée,
  erreurs). Les résultats restent en mémoire (jamais dans le document) et sont joints au texte de
  la réponse pour les tours suivants et pour le plan (`toolDataOf`, 8 000 caractères par résultat,
  24 000 par réponse). Volet rechargé : le modèle est invité à rappeler l'outil.
- Connexion expirée : le connecteur repasse « à connecter » et le modèle invite l'utilisateur à se
  reconnecter. La liste des connecteurs est relue à chaque réponse (connecteur désactivé par
  l'admin, connexion perdue) ; la liste des outils est gardée une minute dans le volet.
- Fenêtre de connexion Office : code 12006 = fermée par l'utilisateur (« Connexion annulée ») ;
  les autres codes (12002 page introuvable, 12003 non HTTPS, 12007 déjà ouverte, 12009/12011
  bloquée) sont affichés sous le connecteur.
- Vérifié dans PowerPoint (E4) : déconnexion et connexion par la fenêtre Office, question avec
  Fulll, outil bloqué par l'admin (non proposé, l'IA en prend un autre), connecteur désactivé
  (pastille retirée, l'IA dit ne pas pouvoir consulter Fulll), connexion perdue (l'IA invite à se
  reconnecter par « + › Connecteurs »).
- Réponses structurées (`LLMClient.structured`) avec outils : d'abord une collecte en réponse libre
  (boucle d'outils comme en conversation, relevé des données obtenues), puis la réponse JSON sans
  outils, avec le relevé et les résultats bruts. Constaté avec Fulll : en un seul temps, le format
  JSON strict pousse le modèle à conclure après un refus (Datahub 403) ; en deux temps, il passe
  par les outils de comptabilité et trouve les soldes mensuels. Utilisée par les modifications de
  diapositive (« @diapoN », Refaire, mises à jour d'impact). Le plan et la création des
  diapositives n'appellent pas les outils : ils reprennent les données consultées pendant la
  conversation.

## Graphiques et Gantt

- **Graphique** (`chart`) : graphique natif PowerPoint (courbes, colonnes ou barres, 1 à 3 séries),
  écrit en XML (`src/render/chart.ts`) avec son classeur Excel incorporé : les données restent
  modifiables (clic droit › Modifier les données). La diapositive est composée (chiffres à retenir
  à droite, source, bandeau), puis exportée, complétée du graphique et réinsérée (`patchSlide`,
  le même mécanisme que les visuels de la trame). Si PowerPoint refuse le graphique, les valeurs
  sont posées en tableau à la même place.
- **Gantt** (`gantt`) : composé en formes (`compose.ts`) : thèmes regroupés, actions, charge,
  périodes en bandes alternées, barres colorées par étiquette (priorité, statut) avec légende.
  Couleurs : accent de la partie, couleurs des intercalaires, puis une palette de réserve.

## Régénérer la bibliothèque de visuels

Les visuels de la trame graphique sont décrits dans `scripts/build_library.py` (diapositive
source, modèles et nombres d'éléments acceptés, formes à retirer, jetons de texte). Après une
modification de la trame ou du manifeste :

```sh
python scripts/build_library.py "<trame>.pptx" server/seed/library/visuels.json
```

`scripts/library_analyse.py "<trame>.pptx" <numéro>` liste les zones de texte d'une diapositive
de la trame (identifiants, positions) pour écrire une entrée du manifeste. Python 3 avec `lxml`.

## Lecture du masque de secours

Si PowerPoint refuse la lecture du fichier ouvert (erreur interne 5001 de `getFileAsync`,
observée après de nombreuses insertions dans une même session), le masque est relu dans l'export
d'une diapositive (`exportAsBase64`), qui contient le masque, les dispositions et le thème.

## Avancement des réponses longues

Les réponses structurées (plan, rédaction des diapositives, modifications) sont diffusées quand
l'appelant passe `onProgress` (`LLMClient.structured`) : texte produit au fil de l'eau et réflexion
du modèle quand il en fournit une (Responses : `reasoning.summary`, retiré et mémorisé si le modèle
le refuse ; Chat Completions : `reasoning_content`). Affichage :
- préparation du plan : secondes, parties et diapositives déjà écrites (`partialOutline`) ;
- création : dernière pensée sous la barre d'avancement ;
- barre de diapositive : secondes, consultation en cours (« Fulll : … ») ou pensée du modèle ;
- mise à jour par ricochet : étape en italique dans le message d'impact.
Modèles Claude via LiteLLM : la réflexion n'est transmise qu'avec `thinking: {type: 'adaptive',
display: 'summarized'}` (sans `display`, elle arrive vide), en flux sur les deux API
(`reasoning_content` en Chat Completions, `response.reasoning_summary_text.delta` en Responses).
Le résumé est rédigé en anglais par Anthropic, quelle que soit la langue demandée.

