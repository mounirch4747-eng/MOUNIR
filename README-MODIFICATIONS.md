# Suivi Bancaire — documentation

Application web de suivi des **banques, comptes et mouvements**, avec deux rôles (**admin** et **user**), connectée à **n8n** et **LibreChat**.

## Fichiers du projet

| Fichier | Rôle |
|---|---|
| `server.mjs` | API Express (auth JWT, rôles, banques/comptes/mouvements, intégrations n8n et LibreChat, spec OpenAPI) |
| `index.html` | Interface web (tableau de bord, mouvements, comptes, banques, utilisateurs, intégrations) |
| `package.json` / `package-lock.json` | Dépendances : `express`, `jsonwebtoken`, `bcryptjs` (aucune compilation native) |
| `Dockerfile` | Image Node 22 Alpine, utilisateur non-root, healthcheck |
| `.dockerignore` | Exclut `.env`, `node_modules`, `data`, etc. de l'image |
| `.env` / `.env.example` | Variables d'environnement (`.env` contient les secrets générés — ne jamais le publier) |

## Rôles

- **admin** : gère les utilisateurs, les banques, voit et modifie tous les comptes et mouvements, accède à la page Intégrations.
- **user** : voit la liste des banques, crée et gère **ses propres** comptes et mouvements, ne voit pas ceux des autres.
- Le premier administrateur est créé au premier démarrage avec `ADMIN_USERNAME` / `ADMIN_PASSWORD`. Une liste de banques algériennes est pré-remplie (désactivable avec `SEED_BANKS=false`).
- Le dernier administrateur actif ne peut être ni supprimé, ni désactivé, ni rétrogradé.

## Variables d'environnement

| Variable | Obligatoire | Description |
|---|---|---|
| `JWT_SECRET` | oui | Secret de signature des sessions (32 caractères minimum) |
| `ADMIN_USERNAME` | 1er démarrage | Identifiant de l'admin initial (défaut `admin`) |
| `ADMIN_PASSWORD` | 1er démarrage | Mot de passe de l'admin initial (8 caractères min.) — à changer ensuite dans l'interface |
| `PUBLIC_URL` | recommandé | URL publique (ex. `https://banque.mondomaine.com`), utilisée dans la spec OpenAPI |
| `PORT` | non | Port d'écoute (défaut `3000`) |
| `DATA_DIR` | non | Dossier de données (défaut `/data` dans Docker). **À monter en volume** |
| `N8N_API_KEY` | pour n8n | Clé donnée à n8n : lecture **et** écriture via `/api/integrations/*` |
| `N8N_WEBHOOK_URL` | non | URL du webhook n8n qui reçoit les événements (`transaction.created`, `account.low_balance`, `user.created`) |
| `N8N_WEBHOOK_SECRET` | non | Envoyé dans l'en-tête `x-webhook-secret` pour que n8n vérifie l'origine |
| `LIBRECHAT_API_KEY` | pour LibreChat | Clé **lecture seule** donnée à LibreChat |
| `LOW_BALANCE_THRESHOLD` | non | Seuil global d'alerte de solde bas (modifiable par compte) |
| `DEFAULT_CURRENCY` | non | Devise par défaut (`DZD`) |
| `SESSION_HOURS` | non | Durée de session (défaut `12`) |
| `COOKIE_SECURE` | non | `true` derrière HTTPS (recommandé en production) |
| `COOKIE_SAMESITE` | non | `Lax` (défaut). `None` seulement si l'app est affichée en iframe dans LibreChat (impose HTTPS) |
| `FRAME_ANCESTORS` | non | Sites autorisés à afficher l'app en iframe, ex. `'self' https://chat.mondomaine.com` |
| `TRUST_PROXY` | non | `1` derrière un reverse proxy (Traefik, Nginx, Coolify…) pour que la limitation de tentatives de connexion voie la vraie IP |
| `SEED_BANKS` | non | `false` pour ne pas pré-remplir les banques |

Générer un secret : `openssl rand -hex 32`

## Déploiement Docker

```bash
docker build -t suivi-bancaire .
docker run -d --name suivi-bancaire --restart unless-stopped \
  --env-file .env -v suivi-bancaire-data:/data -p 3000:3000 suivi-bancaire
```

Avec docker-compose (sur le même réseau que n8n et LibreChat) :

```yaml
services:
  suivi-bancaire:
    build: .
    restart: unless-stopped
    env_file: .env
    volumes:
      - suivi-bancaire-data:/data
    ports:
      - "3000:3000"
    networks: [shared]
volumes:
  suivi-bancaire-data:
networks:
  shared:
    external: true   # le réseau où tournent n8n et LibreChat
```

Sur le réseau Docker partagé, n8n et LibreChat joignent l'application via `http://suivi-bancaire:3000`. Mettez cette même URL (ou l'URL publique) dans `PUBLIC_URL` selon qui l'appelle.

## Connexion à n8n

1. **n8n → application** : nœud *HTTP Request*, en-tête `x-api-key: <N8N_API_KEY>`.
   - `GET /api/integrations/summary` : soldes par banque / compte
   - `GET /api/integrations/transactions?from=2026-12-01&to=2026-12-31&q=texte`
   - `POST /api/integrations/transactions` : import de mouvements (jusqu'à 1000 par appel)
     ```json
     {"transactions":[{"accountNumber":"00123456","date":"2026-12-01","label":"Virement client","amount":150000,"reference":"VIR-001"}]}
     ```
     `amount` > 0 = crédit, < 0 = débit (ou champs `debit` / `credit`). Un compte est identifié par `accountId` ou `accountNumber`. Une `reference` déjà connue sur le compte est ignorée (anti-doublon).
2. **Application → n8n** : créez un nœud *Webhook* (POST) dans n8n, copiez son URL dans `N8N_WEBHOOK_URL`, et vérifiez l'en-tête `x-webhook-secret`. Corps reçu : `{ "event": "...", "at": "...", "data": {...} }`.

## Connexion à LibreChat

1. Dans LibreChat : **Agents → (votre agent) → Actions → Ajouter**.
2. Importez le schéma depuis `{PUBLIC_URL}/openapi.json`.
3. Authentification : **Bearer**, valeur = `LIBRECHAT_API_KEY`.
4. L'agent peut ensuite interroger soldes et mouvements (opérations `getBankSummary`, `listAccounts`, `searchTransactions`). Cette clé ne permet **aucune écriture**.

## Sécurité

- Mots de passe hachés (bcrypt), sessions en cookie `HttpOnly`, invalidées au changement de mot de passe ou à la désactivation du compte.
- Limitation à 10 tentatives de connexion par IP / 15 min, en-tête anti-CSRF sur les écritures.
- Les clés d'API n'ouvrent que les routes `/api/integrations/*`, jamais l'interface ni la gestion des utilisateurs.
- Placez l'application derrière HTTPS et mettez `COOKIE_SECURE=true`.
- Les données sont dans `DATA_DIR/db.json` : **sauvegardez le volume `/data`** régulièrement.

## Limites connues

Le stockage est un fichier JSON : adapté à un cabinet ou une petite équipe (quelques dizaines de milliers de mouvements). Au-delà, prévoir une migration vers PostgreSQL.
