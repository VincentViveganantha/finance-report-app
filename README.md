# Générateur automatisé de rapport financier

Application Python permettant de générer automatiquement un rapport Excel d’analyse financière à partir d’un ticker Yahoo Finance.

Le projet combine analyse financière, automatisation Python, génération de fichiers Excel et interface web avec Streamlit.

## Objectif du projet

L’objectif est d’automatiser une partie du processus d’analyse financière en générant un rapport structuré à partir de données financières publiques.

L’utilisateur peut sélectionner ou saisir un ticker Yahoo Finance, lancer la génération du rapport, puis télécharger le fichier Excel généré.

## Fonctionnalités principales

- Récupération des états financiers via `yfinance`
- Génération d’un fichier Excel multi-onglets
- Calcul de ratios financiers
- Analyse de rentabilité
- Analyse du patrimoine
- Analyse de la structure financière
- Ratios de rotation
- Ratios d’équilibre financier
- Reconstruction du FCFF analytique
- Valorisation DCF
- Sensibilité DCF WACC / croissance perpétuelle
- Synthèse DCF
- Dashboard Excel
- Football Field Plot
- Contrôle qualité des données
- Interface web avec Streamlit
- Téléchargement du rapport Excel généré

## Méthodologie financière

Le projet intègre notamment :

- ROE et ROA calculés avec moyennes bilancielles
- Rotation des stocks avec stock moyen
- Délai des stocks en jours
- Rotation des créances avec créances moyennes
- Délai de recouvrement en jours
- Ratios d’équilibre financier avec libellés alternatifs
- Structure financière avec dette long terme, dette totale, EBITDA proxy et couverture des intérêts
- FCFF analytique calculé selon la formule :

```text
FCFF = EBIT × (1 - taux d'impôt) + D&A - Capex - variation du BFR
```

Le modèle intègre également :

- un fallback sur le Free Cash Flow yfinance si le FCFF analytique est insuffisant ;
- un contrôle de la volatilité du FCFF ;
- un contrôle de cohérence WACC > croissance perpétuelle ;
- un score de fiabilité DCF.

## Interface Streamlit

L’application Streamlit permet :

- de choisir un ticker par secteur ;
- de saisir manuellement un ticker Yahoo Finance ;
- de générer le rapport depuis une interface web ;
- de télécharger automatiquement le fichier Excel produit.

## Structure du projet

```text
finance-report-app/
│
├── app.py
├── rapport_financier.py
├── requirements.txt
├── README.md
├── .gitignore
│
└── rapports/
    └── .gitkeep
```

## Installation locale

Cloner le projet :

```bash
git clone https://github.com/ton-utilisateur/finance-report-app.git
cd finance-report-app
```

Installer les dépendances :

```bash
pip install -r requirements.txt
```

Lancer l’application Streamlit :

```bash
streamlit run app.py
```

## Dépendances principales

- Python
- Streamlit
- yfinance
- pandas
- numpy
- openpyxl
- matplotlib

## Exemple d’utilisation

1. Lancer l’application avec Streamlit.
2. Choisir un secteur ou saisir un ticker Yahoo Finance.
3. Cliquer sur **Générer le rapport**.
4. Télécharger le fichier Excel généré.

Exemples de tickers :

```text
MC.PA    LVMH
OR.PA    L'Oréal
AIR.PA   Airbus
AAPL     Apple
MSFT     Microsoft
NVDA     Nvidia
```

## Limites

Les données utilisées proviennent de Yahoo Finance via `yfinance`. Elles peuvent être incomplètes, indisponibles ou présenter des différences de libellés selon les entreprises.

Les résultats doivent être interprétés avec prudence, notamment pour :

- les sociétés financières ;
- les entreprises avec peu d’historique disponible ;
- les sociétés déficitaires ;
- les entreprises avec FCFF très volatil ;
- les tickers dont les données financières sont incomplètes.

## Avertissement

Ce projet est développé à des fins pédagogiques et de portfolio.

Les résultats générés ne constituent pas une recommandation d’investissement, un conseil financier ou une opinion d’achat ou de vente sur un titre financier.

## Statut du projet

Projet en développement.

Axes d’amélioration possibles :

- enrichissement de la liste de tickers par secteurs ;
- amélioration de l’interface Streamlit ;
- ajout d’options utilisateur pour certaines hypothèses DCF ;
- déploiement sur Streamlit Cloud ;
- ajout de tests unitaires ;
- modularisation du code financier.