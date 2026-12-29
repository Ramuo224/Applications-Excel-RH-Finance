# 📑 Applications & Tableaux de Bord Microsoft Excel — Gestion RH & Suivi Financier

**Conception de deux applications complètes sous Microsoft Excel avec navigation multi-onglets, automatisation des saisies et tableaux de bord décisionnels (réalisées en mise en pratique de la formation de Hassan El Bahi).**

> 💡 *Note : Conformément aux droits d'auteur du formateur qui commercialise les fichiers sources de ses cours, seuls les aperçus visuels et l'architecture des applications sont présentés ici.*

---

## 👥 Projet 1 : Application de Gestion des Ressources Humaines (`Gestion_RH/`)

**Objectif :** Centraliser la base du personnel, piloter les indicateurs RH en temps réel et automatiser l'édition de documents administratifs.

### 📊 Tableau de bord RH (`Dashboard`)
![Tableau de bord Gestion RH](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_RH/Dashboard_Gestion_RH.png)

* **Indicateurs clés (KPIs) :** Effectif global (**110** employés), masse salariale brute (**380 600,00 €**), salaire brut moyen (**3 460,00 €**), âge moyen (**36,6 ans**), ancienneté moyenne (**5,80 ans**) et taux de turnover (**11,71 %**).
* **Analyses visuelles & Alertes :**
  * Pyramide des âges et répartition des effectifs et salaires par département et par genre (H/F).
  * Répartition des types de contrats (CDI, CDD, Alternance, Stage) et tableau d'alerte dynamique des **prochains contrats à échéance**.
  * Filtrage interactif via segments (*Sexe*, *Type de contrat*, *Département*).

### 🗂️ Base du personnel, Paramétrage & Génération de Certificat de Travail

| Base du Personnel (`Personnels`) | Génération d'Attestation (`Attestation`) | Tables de Paramètres (`Paramètres`) |
| :---: | :---: | :---: |
| ![Base Personnel](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_RH/Personnel_Gestion_RH.png) | ![Certificat de travail](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_RH/Attestation_Gestion_RH.png) | ![Paramètres RH](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_RH/Parametre_Gestion_RH.png) |

* **Base de données structurée :** Suivi complet des matricules, statuts d'activité, dates d'embauche/sortie, tranches d'âge et de salaire calculées dynamiquement.
* **Générateur de Certificat de Travail :** Sélection d'un employé par son matricule (`EMP-084`) pour remplir automatiquement l'attestation officielle prête à imprimer.

---

## 💰 Projet 2 : Application de Suivi Financier & Gestion des Dépenses (`Gestion_Depenses/`)

**Objectif :** Piloter un budget annuel, enregistrer les transactions quotidiennes via un formulaire dédié et comparer en direct le réalisé au prévisionnel.

### 📊 Tableau de bord Financier (`Dashboard`)
![Tableau de bord Gestion des Dépenses](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_Depenses/Dashboard_Gestion_Depenses.png)

* **Indicateurs clés (KPIs) :** Suivi mensuel ou global du revenu total, des dépenses variables, des charges fixes, de l'épargne et du solde net.
* **Analyses visuelles :**
  * Graphique en anneau du taux de dépense par rapport au revenu et répartition par poste (*Variables*, *Facture*, *Crédit*, *Épargne*).
  * Barres de progression de l'épargne par objectif (*Urgence*, *Voyage*, *Projet*, *Retraite*) et tableaux comparatifs **Réel vs Budget**.

### 📝 Formulaire de Saisie (`Transaction`) & Planification Annuelle (`Budget`)

| Saisie des Transactions (`Transaction`) | Planification Budgétaire (`Budget`) |
| :---: | :---: |
| ![Formulaire Transactions](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_Depenses/Transaction_Gestion_Depenses.png) | ![Budget Annuel](https://github.com/Ramuo224/Applications-Excel-RH-Finance/blob/main/Gestion_Depenses/Budget_Gestion_Depenses.png) |

* **Interface de saisie interactive :** Formulaire dédié avec boutons d'action (**Ajouter** / **Annuler**) alimentant automatiquement l'historique des transactions.
* **Matrice budgétaire sur 12 mois :** Suivi détaillé de janvier à décembre pour l'ensemble des revenus, dépenses courantes, factures et crédits.

---

## 🛠️ Compétences Excel & Automatisation maîtrisées

* **Architecture & UX :** Menus de navigation multi-pages par icônes, formulaires de saisie automatisés (macros VBA / boutons d'action) et génération de documents prêts à imprimer.
* **Business Intelligence sous Excel :** Tableaux Croisés Dynamiques (TCD), graphiques avancés (pyramide des âges, anneaux de progression) et segments interactifs.
* **Formules & Modélisation :** `RECHERCHEX` / `INDEX-EQUIV`, `SOMME.SI.ENS`, `NB.SI.ENS`, `SI.CONDITIONS`, validation des données et tables de paramétrage centralisées.

---

© 2026 Oumar Keïta ([Ramuo224](https://github.com))
