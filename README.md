# PortSense

Copilote d'intelligence artificielle pour terminal à conteneurs, développé par AMD Digital (Djibouti).
Préparé pour le SGTD Suppliers' Day du 9 décembre 2026.

> Toutes les données du prototype sont **simulées** (navires, conteneurs, volumes fictifs).

## Contenu

| Dossier | Contenu |
|---|---|
| `prototype/index.html` | Démonstration interactive, un seul fichier, fonctionne hors connexion |
| `documents/` | Profil d'entreprise, proposition de pilote, fiche A4, présentation, guide interne de la journée |
| `build/` | Scripts qui régénèrent les documents (`docs.js`, `deck.js`) et captures d'écran utilisées |

## Lancer la démo

Ouvrir `prototype/index.html` dans Chrome ou Edge (double-clic). Aucun serveur ni connexion requis.
Les polices Google se chargent si Internet est disponible ; sinon les polices système prennent le relais.

Modules : vue d'ensemble, prédiction des arrivées (ETA), planification des postes à quai,
contrôle ISO 6346 au gate, prévision de saturation du parc, assistant FR/EN/AR/SO, calculateur de gains.

## Régénérer les documents

```bash
npm install docx pptxgenjs
node build/docs.js     # documents Word
node build/deck.js     # présentation (thème appliqué si APPLY_THEME pointe vers apply_theme.js)
# PDF : libreoffice --headless --convert-to pdf documents/*.docx documents/*.pptx --outdir documents
```

## À compléter avant diffusion

- Champs surlignés en jaune dans les documents (identité légale, contact, références réelles).
- Conditions financières de la proposition (section 7).
- Relecture des textes en somali et en arabe de l'assistant par un locuteur natif.

## Confidentialité

`documents/05_Guide_de_la_journee_INTERNE.docx` et la proposition commerciale sont internes.
Garder ce dépôt **privé**.
