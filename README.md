# Suivi Bancaire — Gestion des Comptes, Relevés & Archive des Chèques

**Version 1.0.0 — Réalisé par Mounir Chellat**

Application web complète de suivi bancaire, d'analyse de relevés PDF/Excel et d'archivage des chèques par numéro, conçue pour être déployée en un clic sur **Coolify / Docker** ou exécutée **en local** sur votre ordinateur sans aucun service externe.

---

## 1. Choix de la pile technique et justification

| Couche | Technologie choisie | Pourquoi ce choix ? |
|---|---|---|
| **Serveur & API** | **Node.js 22 (ES Modules natifs, `node:http`)** | Un seul service léger, zéro étape de compilation front-end, compatible directement avec votre infrastructure Coolify existante et exécutable localement avec `npm start`. |
| **Base de données** | **SQLite natif (`node:sqlite` / `DatabaseSync`) + compatibilité PostgreSQL (`pg`)** | Stockage 100 % local et confidentiel par défaut dans un fichier `suivi-bancaire.db` (volume `/data` sur Coolify ou `./data` en local), avec bascule automatique sur PostgreSQL dès que `DATABASE_URL` est défini. |
| **Lecture des relevés PDF** | **`unpdf` (`getDocumentProxy` avec regroupement géométrique X/Y)** | 100 % JavaScript pur (zéro binaire natif, zéro dépendance système). Reconstitue les lignes d'un tableau bancaire à partir des coordonnées `(x, y)` de chaque texte, détecte automatiquement les colonnes *Débit / Crédit / Solde* et signale chaque ligne illisible ou ambiguë dans `warnings`. |
| **Lecture & Export Excel / CSV** | **`exceljs` + parseur CSV RFC-4180 intégré** | Lit les classeurs multi-feuilles `.xlsx` (dates série Excel, formules, montants locaux `1 250 000,50`) et génère des exports multi-onglets formatés (`#,##0.00 "DA"`). |
| **Export PDF** | **`pdfkit`** | Génère des rapports financiers PDF propres et paginés côté serveur sans nécessiter Chromium ni serveur externe. |
| **Interface utilisateur** | **SPA légère HTML/CSS/JS (`index.html`)** | Design SaaS moderne (mode clair & sombre, barre latérale réductible, responsive mobile & bureau), zéro latence de chargement. |
| **Sécurité** | **Cookie HttpOnly signé HMAC-SHA256 (30 jours) + clé Bearer `API_KEY`** | Accès protégé par identifiant/mot de passe (`ADMIN_USER` / `ADMIN_PASS`) et compatible automatisations via `Authorization: Bearer <API_KEY>`. |

---

## 2. Modèle de données (SQLite & PostgreSQL)

Les tables sont créées automatiquement au démarrage :

1. **`comptes`** : `id`, `nom`, `banque` (banques algériennes BNA, BEA, CPA, BDL, BADR, CNEP, AGB, SGA, Natixis, Al Baraka, Trust Bank, Housing Bank, BNP Paribas El Djazaïr, Fransabank, Salam Bank, CCP, Autre), `numero_compte` (RIB), `agence`, `devise` (`DZD`), `solde_initial`, `solde_releve`, `solde_releve_date`, `actif`.
2. **`imports`** : historique complet des fichiers importés (`pdf`, `xlsx`, `csv`), nombre de lignes importées, doublons ignorés, nombre d'alertes, solde final extrait, journal `warnings_json`, avec possibilité d'**annuler un import en 1 clic**.
3. **`operations`** : `id`, `compte_id`, `import_id`, `date_op`, `date_valeur`, `libelle`, `reference`, `cheque_numero`, `type_op` (`Chèque`, `Virement`, `Versement`, `Retrait`, `Frais bancaires`, `Prélèvement`, `Effet`, `Autre`), `categorie`, `debit`, `credit`, `solde_ligne`, `rapproche`, `cheque_id`, `dedupe_hash` (SHA-256 anti-doublon).
4. **`cheques`** : `id`, `numero` (indexé), `compte_id`, `banque_emettrice`, `sens` (`emis` / `recu`), `beneficiaire`, `objet`, `montant`, `date_emission`, `date_echeance`, `date_encaissement`, `statut` (`emis`, `presente`, `encaisse`, `rejete`, `annule`), `operation_id`, `scan_filename`, `scan_mime`, `scan_path`, `notes`.
5. **`cheque_historique`** : journal d'audit complet de chaque changement de statut ou rapprochement (`cheque_id`, `ancien_statut`, `nouveau_statut`, `motif`, `source`, `utilisateur`, `created_at`).
6. **`settings`** : paramètres configurables (`entreprise_nom`, `alerte_echeance_jours`, `alerte_ecart_seuil`, `devise_defaut`).

---

## 3. Fonctionnalités principales

- **Importation de relevés bancaires PDF** : extraction multi-pages, détection automatique des colonnes Débit/Crédit/Solde, reconnaissance des numéros de chèques (`CHQ / CHEQUE / N°`), capture du solde final (`Nouveau solde`, `Solde final`, `Solde au ...`), et **alerte explicite** listant chaque ligne illisible ou incertaine avec possibilité de correction manuelle avant validation.
- **Importation Excel (`.xlsx`) & CSV** : sélection de feuille, détection automatique de la ligne d'en-tête, **mappage automatique + manuel des colonnes**, gestion des dates locales (`JJ/MM/AAAA`, série Excel, mois français) et des montants locaux (`1 250 000,50`, `1.250.000,50`, parenthèses comptables), détection anti-doublons et modèles `.xlsx` téléchargeables.
- **Suivi et archive numérique des chèques** : recherche rapide par numéro, filtres par onglets (Tous / Émis / Reçus / En attente / Échus & Rejetés), archivage du scan (JPG/PNG/WebP/PDF), rapprochement automatique ou manuel avec les lignes de relevé, et **chronologie complète de l'historique des statuts**.
- **Tableau de bord & alertes d'écart** : solde actuel total et prévisionnel, valeur totale des chèques en attente, alertes d'échéances proches/en retard, **bannière rouge d'alerte d'écart** dès que `|solde calculé - solde relevé| > seuil`, graphiques SVG des flux mensuels et répartition des chèques.
- **Exports & Confidentialité** : export Excel multi-onglets (`.xlsx`), rapport financier PDF (`.pdf`), sauvegarde complète JSON (`.json`), et données d'exemple fictives chargeables/effaçables en 1 clic dans *Paramètres*.

---

## 4. Installation locale

Prérequis : **Node.js 22** ou supérieur.

```bash
npm install
npm start
```

Ouvrez ensuite `http://localhost:3000` dans votre navigateur.
Identifiants par défaut : **`admin` / `admin`** (modifiables via `ADMIN_USER` et `ADMIN_PASS`).

---

## 5. Déploiement sur Coolify (Docker)

1. Importez ce dossier (ou archive) comme service Dockerfile dans Coolify.
2. Montez un volume persistant sur **`/data`** (stocke `suivi-bancaire.db` et les scans dans `/data/uploads`).
3. Configurez les variables d'environnement :
   - `ADMIN_USER` : votre identifiant de connexion
   - `ADMIN_PASS` : un mot de passe fort
   - `API_KEY` : clé secrète pour les appels API (`Authorization: Bearer ...`)
   - `DATABASE_URL` *(optionnel)* : chaîne de connexion PostgreSQL si vous préférez PostgreSQL à SQLite.
4. Port exposé : **`3000`**, healthcheck : **`GET /health`**.

---

## 6. Principales routes API

- `GET /health` — État du service
- `GET /api/dashboard` — Indicateurs KPI, soldes, écarts, échéances, séries mensuelles
- `GET|POST /api/comptes`, `PUT|DELETE /api/comptes/:id` — Gestion des comptes
- `GET|POST /api/operations`, `PUT|DELETE /api/operations/:id` — Opérations bancaires
- `GET|POST /api/cheques`, `GET|PUT|DELETE /api/cheques/:id` — Archive des chèques + historique
- `POST /api/cheques/:id/statut` — Changement rapide de statut avec motif
- `POST /api/cheques/:id/link` — Lier / délier une opération bancaire
- `POST|GET|DELETE /api/cheques/:id/scan` — Archivage numérique du scan du chèque
- `GET /api/rapprochement`, `POST /api/rapprochement/auto` — Rapprochement chèques ↔ relevés
- `POST /api/import/preview`, `POST /api/import/confirm`, `GET /api/imports`, `DELETE /api/imports/:id` — Import PDF/Excel/CSV & annulation
- `GET /api/templates/operations.xlsx`, `GET /api/templates/cheques.xlsx` — Modèles Excel
- `GET /api/export/excel`, `GET /api/export/pdf`, `GET /api/backup/json` — Exports & sauvegarde
- `POST /api/demo/seed`, `POST /api/demo/clear` — Données d'exemple fictives
