# User Creation Import Automation

Outil d'automatisation RPA pour la création et la configuration en masse d'utilisateurs sur la plateforme **Boseter**.

## Fonctionnement

Le workflow se déroule en trois étapes :

1. **Création des utilisateurs** (`index.js`) — importe les utilisateurs depuis `users.xlsx`
2. **Affectations** (`affectation.js`) — assigne les affectations organisationnelles depuis `encadrants.xlsx`
3. **Encadrants** (`encadrant.js`) — configure les superviseurs depuis `encadrants.xlsx`

Chaque script ouvre un navigateur, attend une connexion manuelle (avec OTP), puis exécute l'automatisation. Les erreurs sont exportées dans des fichiers Excel séparés.

## Prérequis

- [Node.js](https://nodejs.org/) v18+
- Accès à la plateforme Boseter

## Installation

```bash
npm install
npx playwright install chromium
```

## Fichiers d'entrée

| Fichier | Contenu |
|---|---|
| `users.xlsx` | Données utilisateurs : matricule, prénom, nom, email, téléphone, adresse |
| `encadrants.xlsx` | Mapping affectations et superviseurs |

## Utilisation

```bash
# Étape 1 — Créer les utilisateurs
node index.js

# Étape 2 — Ajouter les affectations
node affectation.js

# Étape 3 — Configurer les encadrants
node encadrant.js
```

Chaque script attend que vous vous connectiez manuellement dans le navigateur avant de démarrer l'automatisation.

## Fichiers de sortie

| Fichier | Contenu |
|---|---|
| `erreurs_affectations.xlsx` | Lignes en erreur lors des affectations |
| `erreurs_encadrants.xlsx` | Lignes en erreur lors de l'assignation des encadrants |

## Dépendances

- [Playwright](https://playwright.dev/) — automatisation navigateur
- [xlsx](https://github.com/SheetJS/sheetjs) — lecture/écriture Excel
