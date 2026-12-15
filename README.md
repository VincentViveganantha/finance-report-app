# Générateur automatisé de rapport financier

[![CI](https://github.com/VincentViveganantha/finance-report-app/actions/workflows/ci.yml/badge.svg)](https://github.com/VincentViveganantha/finance-report-app/actions/workflows/ci.yml)

Application Python qui analyse une société cotée à partir de son ticker Yahoo Finance :
ratios financiers, reconstruction du FCFF, valorisation DCF avec sensibilité, contrôle
qualité des données, et export d'un rapport Excel auditable (formules, dashboard,
football field).

- **Interface Streamlit** pour l'usage quotidien : analyse en un clic, hypothèses DCF
  réglables en direct, aperçu complet dans l'application, comparaison de plusieurs sociétés.
- **Ligne de commande** pour générer des rapports en série.
- **Moteur testé** : 125 tests, dont la vérification que les formules du classeur Excel
  recalculées donnent exactement les valeurs calculées en Python.

## Démarrage rapide

```bash
git clone https://github.com/VincentViveganantha/finance-report-app.git
cd finance-report-app
python -m venv .venv
# Windows : .venv\Scripts\activate    macOS / Linux : source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Saisissez le ticker **`DEMO`** pour essayer l'application sans connexion (société fictive).

## Utilisation au quotidien

### Application

1. Choisissez une société par secteur ou saisissez un ticker Yahoo Finance (`MC.PA`, `AAPL`, `SIE.DE`…).
2. Cliquez sur **Analyser** : prix de marché, valeur DCF par action, marge de sécurité, WACC,
   croissance retenue et score de fiabilité s'affichent immédiatement.
3. Explorez les onglets *Valorisation* (football field, table de sensibilité), *Ratios*,
   *FCFF*, *Contrôles* et *États financiers*.
4. Ajustez les **Hypothèses DCF** dans la barre latérale : l'analyse est recalculée
   instantanément (les données Yahoo Finance sont mises en cache une heure).
5. **Téléchargez le rapport Excel** correspondant aux hypothèses affichées.

L'onglet **Comparaison** met côte à côte plusieurs sociétés (valorisation, rentabilité,
endettement, liquidité) avec les mêmes hypothèses.

### Réutiliser des hypothèses modifiées dans Excel

Chaque rapport contient un onglet **Hypothèses**. Modifiez la colonne *Valeur* dans Excel,
puis réimportez le fichier :

- dans l'application : *Hypothèses DCF → Importer les hypothèses d'un rapport* ;
- en ligne de commande : `--hypotheses chemin/vers/rapport.xlsx`.

### Ligne de commande

```bash
python -m finance_report MC.PA AIR.PA AAPL            # rapports dans ./rapports
python -m finance_report MC.PA --hypotheses rapports/Rapport_Financier_MC.PA_....xlsx
python -m finance_report --help
```

Chaque ticker affiche une ligne de synthèse (prix cible, marge de sécurité, fiabilité) ;
le code de retour vaut 1 si au moins un ticker a échoué.

## Contenu du rapport Excel

| Onglet | Contenu |
| --- | --- |
| Dashboard | Synthèse de la valorisation, conclusion automatique, ratios clés |
| Compte de Résultat, Bilan, Cash Flow | États financiers annuels yfinance |
| Valorisation DCF | Toutes les hypothèses retenues (taux, bêta, croissances, WACC) et le football field |
| DCF Détaillé | Projection année par année **en formules**, à partir d'un bloc d'inputs modifiable |
| Synthèse DCF | Passage de la valeur d'entreprise à la valeur par action |
| Sensibilité DCF | Prix cible et marge de sécurité selon WACC × croissance perpétuelle |
| Contrôle Données | Journal des données manquantes, approximations et points d'attention |
| FCFF Historique | Reconstruction du FCFF exercice par exercice |
| Ratios (5 onglets) | Rentabilité, patrimoine, structure financière, rotation, équilibre |
| Hypothèses | Paramètres du modèle, modifiables et réimportables |

## Méthodologie

- **Ratios** : ROE et ROA sur moyennes bilancielles, rotations sur stocks et créances moyens,
  délais en jours, libellés yfinance alternatifs gérés et tracés.
- **FCFF** : `EBIT × (1 − t) + D&A − Capex − ΔBFR`. Flux normatif = médiane des FCFF positifs,
  avec repli sur le Free Cash Flow publié.
- **WACC** : CAPM (taux sans risque zone euro ou US 10 ans, bêta, prime de risque) et coût de
  la dette après impôt, pondérés par la capitalisation et la dette financière.
- **Croissance explicite** : moyenne pondérée du CAGR historique, du consensus long terme et de
  la croissance fondamentale (ROE × rétention), plafonnée. Une composante indisponible est
  exclue et les poids restants renormalisés.
- **Valeur terminale** : Gordon-Shapiro, avec WACC toujours maintenu au-dessus de g∞.
- **Devises** : si les états financiers ne sont pas dans la devise de cotation (ADR, cotation
  en pence…), le prix cible est converti.
- **Fiabilité** : score sur 100 tenant compte de l'historique, de la volatilité des flux,
  de la méthode de FCF et de l'écart WACC − g∞.

## Architecture

```text
finance-report-app/
├── app.py                     # Interface Streamlit
├── rapport_financier.py       # Ancien point d'entrée (compatibilité)
├── finance_report/
│   ├── donnees.py             # Accès Yahoo Finance (seul module réseau)
│   ├── demo.py                # Société fictive DEMO (hors ligne, tests)
│   ├── controles.py           # Journal de contrôle qualité
│   ├── extraction.py          # Lecture robuste des postes yfinance
│   ├── ratios.py              # Ratios financiers
│   ├── hypotheses.py          # Hypothèses DCF : défauts, conversion, lecture Excel
│   ├── dcf.py                 # FCFF, WACC, croissance, valorisation, sensibilité
│   ├── graphiques.py          # Football field
│   ├── excel/                 # Construction du classeur (formats, onglets en formules)
│   ├── rapport.py             # Orchestration : analyser() puis exporter_excel()
│   ├── affichage.py           # Formatage français pour l'interface
│   └── __main__.py            # Ligne de commande
└── tests/                     # pytest
```

Utilisation depuis Python :

```python
from finance_report import generer_rapport

rapport = generer_rapport("MC.PA", {"croissance_perpetuelle": 0.025})
print(rapport.analyse.dcf.parametres.prix_cible, rapport.chemin)
```

Les erreurs sont explicites : `TickerInvalideError`, `DonneesIndisponiblesError`
(toutes deux dérivées de `RapportFinancierError`).

## Développement

```bash
pip install -r requirements-dev.txt
pytest                 # tests (le test des formules Excel nécessite LibreOffice, sinon il est ignoré)
ruff check . && ruff format --check .
mypy
```

La CI GitHub Actions exécute lint, typage et tests sur Python 3.11, 3.12 et 3.13.

## Limites

Les données Yahoo Finance peuvent être incomplètes ou présenter des libellés différents selon
les sociétés. Le DCF est peu adapté aux banques et assurances, aux sociétés déficitaires et
aux entreprises dont le FCFF est très volatil : le score de fiabilité et l'onglet *Contrôle
Données* le signalent.

## Avertissement

Projet pédagogique et de portfolio. Les résultats ne constituent ni une recommandation
d'investissement, ni un conseil financier.
