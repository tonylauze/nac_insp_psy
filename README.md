# Projections de psychiatres, besoins de soins et effectifs cibles

Application Streamlit qui projette, pour les **101 départements français** (métropole et cinq DROM) et jusqu'en **2070** :

1. **l'offre** : le nombre de psychiatres, leur répartition entre salariés et libéraux, et l'effet de politiques publiques (places de formation, arrivées de diplômés à l'étranger) ;
2. **le besoin** : le nombre de personnes présentant un besoin potentiel de soins en santé mentale, à partir des projections de population Insee et de prévalences publiées ;
3. **leur rapprochement** : la capacité théorique de soins de l'offre, le besoin en actes et l'effectif cible de psychiatres qui en découle.

Tout est calculé **en mémoire**, pour chaque session utilisateur, à partir des fichiers versionnés dans le dépôt. Aucun résultat ni paramètre n'est écrit sur le serveur.

```text
 RPPS 2012–2026 ──┐                                   Omphale Insee ──┐
 DREES ProMédI ───┼─► Référence d'offre ─► Modulations    Prévalences ──┼─► Besoin de soins
                  │   (raccord RPPS/DREES)   (scénario)    Politiques ───┘   (personnes avec besoin)
                  │                              │                                 │
                  │                              ▼                                 ▼
                  └──────────────────────► Offre projetée ──► Rapprochement offre / besoin
                                          (effectifs, statuts)  (actes, effectif cible, soldes)
```

L'utilisateur choisit un **scénario** (jeu complet de paramètres), l'applique, puis explore les résultats sur une carte, des courbes et des tableaux.

---

## 1. Installation et lancement

```bash
pip install -r requirements.txt
streamlit run app.py
```

Dépendances (`requirements.txt`) : `streamlit`, `plotly`, `pandas`, `numpy`, `openpyxl`. Sur Streamlit Cloud, committer `requirements.txt` suffit à installer les dépendances. Si `openpyxl` manque, l'application affiche un message explicite au lieu de planter.

Le premier calcul prend quelques secondes. Les tables lues dans les classeurs Excel sont enregistrées dans le dossier `cache/` (module `fast_cache.py`), ce qui évite environ une minute de lecture au démarrage. Chaque fichier du cache est associé à une empreinte des fichiers sources et du code de lecture : si l'un d'eux change, le cache est ignoré et les classeurs sont relus normalement. Pour régénérer le cache après une modification des données, supprimer le dossier `cache/`, lancer l'application une fois en local, puis committer le dossier. Le fichier `.streamlit/config.toml` impose le thème clair : le mode sombre, qui dégradait l'affichage, n'est plus proposé.

Streamlit Community Cloud met l'application en veille après 12 heures sans visite. Le workflow `.github/workflows/keep-alive.yml` la visite toutes les 6 heures avec un navigateur sans interface (script `.github/scripts/keep_alive.py`) et la réveille si besoin. Il peut aussi être lancé à la main depuis l'onglet « Actions » du dépôt. GitHub désactive les tâches planifiées d'un dépôt public après 60 jours sans activité : il faut alors la réactiver dans ce même onglet.

La carte charge le fond de plan [france-geojson](https://github.com/gregoiredavid/france-geojson) (`departements-avec-outre-mer.geojson`) depuis GitHub, et la carte interactive charge Leaflet depuis unpkg. Si ces ressources sont inaccessibles, un avertissement s'affiche ; les tableaux et courbes restent disponibles.

## 2. Contenu du dépôt et données sources

| Élément | Rôle | Obligatoire |
| --- | --- | --- |
| `app.py` | Toute l'application : lecture des sources, moteur d'offre, rapprochement, interface | Oui |
| `Médecins RPPS 2012-2026.xlsx` | Effectifs observés de psychiatres par département et mode d'exercice, matrice lieu de diplôme → région d'exercice, qualifications de pédopsychiatrie | Oui |
| `DREES_projections_medecins_2026.xlsx` | Projections DREES (modèle ProMédI) des médecins actifs et des étudiants de troisième cycle, quatre scénarios | Oui |
| `demand_projection/` | Module de projection du besoin (`run.py`, `outcomes.py`) | Pour le besoin et le rapprochement |
| `dataDemand/` | Onze classeurs Insee Omphale 2022, `prevalence_parameters.csv`, `need_scenarios.csv` ; voir [dataDemand/README.md](dataDemand/README.md) | Pour le besoin et le rapprochement |
| `tests/` | Tests unitaires du module du besoin | Non |

Les chemins des deux classeurs sont fixés par les constantes `RPPS_PATH` et `DREES_PATH` en tête d'`app.py`. Un pointeur Git LFS non résolu n'est pas un classeur : les vrais octets Excel doivent être présents.

Sans `demand_projection/` ou `dataDemand/`, l'offre reste entièrement disponible ; les onglets du besoin et du rapprochement affichent un message.

Deux fichiers **facultatifs** peuvent être chargés depuis la page Scénarios (ou déposés localement) :

- `dataDemand/output/population_totale.csv` : population totale tous âges, si l'on veut remplacer celle calculée à partir des classeurs Insee ;
- `dataSupply/actes_par_psychiatre.csv` : projection d'activité par psychiatre, qui remplace les hypothèses de productivité (section 6.4).

## 3. Organisation de l'application

L'application comporte trois pages, réunies dans le **Tableau de bord** de la barre latérale. La barre latérale rappelle en permanence le **scénario actif** et ses principaux réglages.

| Page | Contenu |
| --- | --- |
| **Projections** (page d'accueil) | Carte et sept onglets de résultats pour le scénario actif |
| **Scénarios** | Choisir un scénario prédéfini, en créer un, l'importer ou l'exporter |
| **Tutoriel** | Prise en main, lecture des onglets et exercice pas à pas |

Principes de fonctionnement :

- **Un seul scénario actif à la fois.** Les paramètres ne sont pris en compte qu'au clic sur « Appliquer ». L'éditeur conserve un brouillon pendant la session, sans effet sur les résultats tant qu'il n'est pas appliqué.
- **Les filtres d'affichage ne relancent pas le calcul.** Changer d'année, d'indicateur ou de projection DREES explore le scénario déjà calculé.
- **Chaque session est isolée.** Une nouvelle session, ou une modification des classeurs ou du code, repart du scénario Base. Il faut exporter ses scénarios pour les retrouver.
- **Un scénario invalide n'écrase pas le précédent.** Si le calcul échoue, l'application revient au dernier scénario valide et affiche l'erreur.

## 4. Projection de l'offre

### 4.1 Observations et champ

Les observations proviennent du seul onglet **`Effectifs`** du classeur RPPS : spécialité Psychiatrie, tous âges et sexes confondus, **2012–2026**, pour les 96 départements métropolitains et les cinq DROM (Guadeloupe, Martinique, Guyane, La Réunion, Mayotte). Les codes comme `075 -Paris` ou `02A -Corse-du-Sud` sont normalisés (`75`, `2A`).

Le total vient de la ligne d'exercice « Ensemble ». Les quatre modes d'exercice détaillés servent à le répartir en deux groupes exclusifs :

```text
Salariés  = Salarié hospitalier + Autre salarié
Libéraux  = Libéral exclusif + Mixte
Part de salariés = Salariés / Ensemble
```

Les quatre modes doivent reconstituer exactement le total publié ; sinon, la lecture échoue. L'exercice mixte est classé avec les libéraux, pour que chaque personne soit comptée une seule fois.

En 2026, la source donne **16 198 psychiatres** (15 777 en métropole et 421 dans les DROM), dont 9 436 salariés et 6 762 libéraux ou mixtes. Paris compte 2 184 psychiatres, dont 863 salariés.

Les effectifs sont des personnes, pas des équivalents temps plein. Les valeurs projetées fractionnaires sont des effectifs attendus.

### 4.2 Trajectoire de référence (DREES)

L'année d'ancrage `b` est la dernière année du RPPS (2026). Après `b`, la trajectoire de référence suit les projections DREES des **médecins en activité** en psychiatrie, pour quatre scénarios : **Scénario tendanciel, Variante 1a, Variante 1b, Variante 2**.

Le lecteur cherche d'abord un onglet DREES région × spécialité contenant la psychiatrie. Le classeur fourni n'en a pas (son onglet régional ne contient que des spécialités agrégées) : l'application bascule alors sur le **repli national**, onglet `Effectif par spécialité` :

```text
Référence[d,t,s] = RPPS[d,b] × DREES_France[t,s] / DREES_France[b,s]
```

Chaque département suit la croissance nationale DREES, à partir de son effectif RPPS réel de 2026. Le raccord à l'ancrage est exact. Si des projections régionales de psychiatrie étaient ajoutées au classeur, elles deviendraient prioritaires, réparties entre départements selon leurs parts dans la région en 2026 ; des données régionales incomplètes ou ambiguës provoquent une erreur explicite.

Le RPPS couvre tous les âges, alors que le champ DREES s'arrête à 70 ans : appliquer la croissance DREES au niveau RPPS suppose que les plus de 70 ans évoluent comme les autres.

### 4.3 Chaîne de modulations

Le scénario modifie la trajectoire de référence par une suite de **modulations**, appliquées dans cet ordre aux seules années projetées :

| Ordre | Modulation (`clé`) | Effet sur l'effectif | Actif dans Base |
| --- | --- | --- | --- |
| 1 | Périmètre de soins (`perimetre`) | Aucun à ce stade ; appliqué en fin de chaîne (4.9) | Non |
| 2 | Correspondance diplôme → exercice (`mobilite`) | Aucun : calibre les routages et la tendance étrangère | — |
| 3 | Dynamiques départementales (`dynamique`) | Redistribue l'effectif entre départements, total France inchangé | Oui |
| 4 | Correction de l'internat (`internat`) | Réduit uniformément l'effectif si le remplissage de l'internat se dégrade | Oui |
| 5 | Tendance des diplômés à l'étranger (`etranger_tendance`) | Ajoute la croissance nette projetée du stock de diplômés à l'étranger | Toujours |
| 6 | Hausse des arrivées étrangères (`immigration`) | Majore ce flux d'un pourcentage choisi | À 0 % |
| 7 | Places de formation (`formation`) | Ajoute des cohortes formées en France | À 0 % |

Viennent ensuite la répartition salariés / libéraux (4.8), puis le périmètre adulte (4.9). Les observations ne sont jamais modifiées. Le moteur vérifie après chaque étape que la structure est intacte et que les effectifs restent finis et positifs.

### 4.4 Dynamiques départementales

Elles prolongent l'écart historique de chaque département à la tendance nationale. Avec `p[d]` la part du département dans l'effectif français en 2026 et `N[t]` le total français observé :

```text
e[d,t]  = n[d,t] − p[d] × N[t]                 écart à la référence nationale, en psychiatres
beta[d] = pente de la régression linéaire de e[d,t] sur l'année (fenêtre choisie)
brut[d,t,s] = p[d] × B[t,s] + beta[d] × (t − b)
```

`B[t,s]` est le total de référence de l'année et du scénario. Les pentes somment à zéro : les dynamiques **redistribuent** les psychiatres sans changer le total français. La projection repart de l'effectif réellement observé en 2026 et agit dès 2027.

La fenêtre d'estimation commence par défaut en 2012 (toute la période). Elle peut démarrer plus tard, avec au moins cinq années, ce qui peut changer fortement les pentes : de 2012 à 2026, Paris perd environ 9,6 psychiatres par an par rapport à la référence nationale et La Réunion en gagne 7,2. Depuis 2022, ces pentes deviennent −6,3 et +14,6.

Pour éviter tout effectif négatif, les valeurs brutes sous un seuil d'un psychiatre (`SMOOTH_FLOOR`) sont lissées par une exponentielle, puis l'ensemble est renormalisé pour conserver le total :

```text
f(x) = x                       si x ≥ 1
f(x) = exp(x − 1)              sinon
dynamique[d,t,s] = f(brut[d,t,s]) × B[t,s] / Σ_d f(brut[d,t,s])
```

Ce mécanisme prolonge mécaniquement les tendances jusqu'en 2070 : il peut faire fortement croître certains départements (DROM notamment) et en vider d'autres (la Creuse passe de 14 à environ 3 psychiatres en 2070). Désactiver les dynamiques revient à garder les parts départementales de 2026.

### 4.5 Correction de l'internat (postes non pourvus)

La série nationale des postes d'internat de psychiatrie non pourvus est intégrée au code (`VACANCY_OBSERVATIONS`, sources dans `VACANCY_SOURCES`) :

| Année | Taux | Source |
| --- | --- | --- |
| 2013–2022 | 2,3 % ; 4,3 % ; 2,9 % ; 1,6 % ; 1,4 % ; 3,6 % ; 17,5 % ; 10,5 % ; 13,2 % ; 6,0 % | [Dossier de presse CNUP, janvier 2024](https://csa.eu/wp-content/uploads/2024/01/DossierPresse_ChoisirPsychiatrie_CNUP_Final_Janv_24.pdf) |
| 2023 | 67 / 547 (12,25 %) | CNUP, janvier 2024 |
| 2024 | 65 / 489 (13,29 %) | [Assemblée nationale, rapport n° 714](https://www.assemblee-nationale.fr/dyn/17/rapports/cion-soc/l17b0714_rapport-information.pdf) |
| 2025 | 86 / 554 (15,52 %) | [Communiqué CNUP, via Santé mentale](https://www.santementale.fr/2025/09/internes-en-psychiatrie-15-des-postes-restent-vacants-en-2025/) |
| 2026 | 37 / 653 (5,67 %) | [Président du CNUP](https://fr.linkedin.com/posts/olivier-bonnot-84804584_choisirpsychiatrie-nuitsdelapsychiatrie-activity-7510984553386209281-GRtp) |

Deux méthodes de projection du taux `v` sont proposées :

- **Extrapolation linéaire** (défaut) : pente des moindres carrés sur la fenêtre choisie (2013–2026 par défaut, au moins cinq années), prolongée depuis le taux observé en 2026, bornée entre 0 et 100 %. Avec la fenêtre complète, la pente vaut **+0,835 point par an** (6,50 % en 2027, 17,36 % en 2040, 42,42 % en 2070). Depuis 2019, elle vaut −0,609 point par an.
- **Plateau au maximum observé** : dès 2027, le taux est fixé au maximum de la fenêtre (17,5 % avec la fenêtre complète).

Le taux est converti en coefficient de remplissage de chaque cohorte d'entrée en internat `a`, relativement au remplissage de 2026 :

```text
c[a] = 1                                     si a ≤ 2026
c[a] = min(1, (1 − v[a]) / (1 − v[2026]))    sinon
```

Le coefficient est plafonné à 1 : une amélioration du remplissage n'ajoute pas de psychiatres, seule une dégradation en retire. Le flux annuel de nouveaux psychiatres formés en France est approché par le stock DREES d'étudiants de troisième cycle en psychiatrie divisé par cinq (durée du DES). Une cohorte entrée en internat l'année `a` arrive l'année `a + 5` :

```text
Flux_référence[t,s] = Étudiants_psy[t,s] / 5
Manque[t,s]         = Flux_référence[t,s] × (1 − c[t − 5])
Facteur[t,s]        = (B[t,s] − Σ_{u≤t} Manque[u,s]) / B[t,s]
```

Le même facteur s'applique à tous les départements. Le manque est cumulé sans sorties ultérieures. Dans le scénario tendanciel, le premier retrait apparaît en 2032 et atteint environ **3 900 psychiatres en 2070** (facteur 0,857). Désactiver la correction fixe tous les coefficients à 1.

Le niveau de non-remplissage déjà intégré par la DREES n'est pas documenté publiquement : la référence constante de 2026 est une convention de scénario, pas un paramètre DREES.

### 4.6 Diplômés à l'étranger

L'onglet `Effectifs par lieu diplome` du RPPS croise la **région de diplôme** (15 origines, dont `99` = diplôme obtenu à l'étranger, ce qui ne désigne pas la nationalité) et la **région d'exercice**. Le modèle en tire :

- une **matrice de correspondance fixe** : la répartition des diplômés de chaque origine entre régions d'exercice, observée en 2026 ;
- une **tendance du stock national** de chaque origine : pente linéaire estimée depuis l'année choisie (2012 par défaut).

**Tendance (toujours active).** Pour l'origine 99, le stock de diplômés à l'étranger exerçant en France passe de 1 151 en 2012 à 2 068 en 2026 ; sa pente est d'environ **+62 psychiatres par an**. Cette variation nette annuelle est ajoutée chaque année et cumulée, répartie selon la correspondance de l'origine 99 (conditionnelle à un exercice en France), puis selon les parts départementales de 2026 dans chaque région. Elle ajoute environ +870 psychiatres en 2040 et +2 730 en 2070 dans le scénario tendanciel. Si la tendance estimée était négative, un retrait qui rendrait un département négatif serait limité à zéro et signalé.

**Hausse supplémentaire (curseur).** Une majoration de `v` % à partir de l'année `h` ajoute, sans délai de formation :

```text
Flux_hausse[t] = (v / 100) × max(0, variation nette du stock 99)     si t ≥ h
```

Ce flux net ne mesure pas les entrées brutes. Le scénario prédéfini « Attractivité internationale » utilise +30 % dès 2027.

### 4.7 Places de formation

Le curseur d'une région de formation représente une **hausse annuelle permanente des places en deuxième année**, reconduite pour chaque cohorte. Le volume de diplômés de chaque région est approché par le flux national (étudiants DREES / 5) pondéré par la part de la région dans les étudiants de troisième cycle **toutes spécialités** en 2026 (la part de la psychiatrie est donc supposée identique entre régions) :

```text
Flux_région[o,t,s] = Étudiants_psy[t,s] / 5 × poids[o,s] × c[t − 5]
Ajout[o,t,s]       = (u[o] / 100) × Flux_région[o,t,s]               si t ≥ rentrée + délai
```

Chaque cohorte ajoutée est répartie selon la matrice diplôme → exercice de son origine, puis entre départements selon les parts de 2026 dans chaque région, et cumulée **sans sorties** jusqu'en 2070. Les destinations hors de France restent au dénominateur.

La rentrée par défaut est 2027 et le délai par défaut est de **10 ans** (cinq ans avant le DES, puis cinq ans de DES ; réglable de 5 à 20 ans) : les premiers effets apparaissent en **2037**. Treize origines sont calibrées : les douze régions métropolitaines hors Corse, et Antilles-Guyane. La Réunion-Mayotte et la Corse n'ont pas de calibration disponible ; leurs curseurs sont désactivés, mais ces territoires peuvent recevoir des psychiatres formés ailleurs.

Le scénario prédéfini « Hausse des places de formation » applique +20 % dans chaque région calibrée : environ +410 psychiatres en 2040 et +3 040 en 2070 (scénario tendanciel). L'onglet « Calibration et hypothèses » détaille l'effet d'une hausse de 1 % par région.

### 4.8 Salariés et libéraux

Pour chaque département, une **régression logistique** de la part de salariés sur l'année est ajustée sur tous les comptes 2012–2026, pondérés par les effectifs (avec une demi-observation ajoutée dans chaque groupe pour stabiliser les petits départements). La pente est conservée, mais la courbe est réancrée sur la part réellement observée en 2026 :

```text
part[d,t] = expit(logit(part[d,2026]) + pente[d] × (t − 2026))
Salariés[d,t,s] = Effectif_final[d,t,s] × part[d,t]
Libéraux[d,t,s] = Effectif_final[d,t,s] − Salariés[d,t,s]
```

Les parts restent entre 0 et 100 % et les deux groupes reconstituent toujours le total. Les nouvelles cohortes reçoivent la même répartition que leur département ; les changements individuels de mode d'exercice ne sont pas modélisés.

### 4.9 Périmètre adulte (exclusion des pédopsychiatres)

Option du scénario, désactivée par défaut. Elle retire de l'offre la part nationale des psychiatres qualifiés en psychiatrie de l'enfant et de l'adolescent (onglet `Effectifs par spécialités` du RPPS) : **4,15 % en 2026** (673 sur 16 199). Le taux observé de chaque année s'applique à l'historique, celui de 2026 est maintenu en projection, uniformément dans tous les départements et statuts. Le besoin des moins de 18 ans est alors également exclu.

### 4.10 Tableau de résultats

Le moteur produit un DataFrame public de cinq colonnes, dans cet ordre :

| Colonne | Contenu |
| --- | --- |
| `dep` | Code département texte (`01`…`95`, `2A`, `2B`, `971`…`976`) |
| `annee` | 2012–2070 |
| `scenario` | Scénario DREES |
| `indicateur` | `Effectif de psychiatres`, `Part de salariés` (en %), `Nombre brut de salariés`, `Nombre brut de libéraux` |
| `valeur` | Valeur non négative |

Soit 101 départements × 59 années × 4 scénarios × 4 indicateurs = **95 344 lignes**. Les observations sont répétées à l'identique dans chaque scénario DREES. Les variables de calibration et la décomposition par effet restent dans des tables internes.

## 5. Besoin de soins

Le besoin est calculé par le module `demand_projection/`, qui n'utilise aucune donnée de recours aux soins (SNDS, PMSI…). La méthode et les sources sont détaillées dans [dataDemand/README.md](dataDemand/README.md).

```text
Personnes_avec_besoin[d,t] = Population_du_champ[d,t] × Prévalence × Multiplicateur_besoin[t] × Multiplicateur_territorial[d]
```

- **Population** : onze scénarios Insee Omphale 2022 (Central, espérance de vie, fécondité, migrations, population haute/basse/âgée/jeune), par département, sexe et tranche d'âge, proratisée par âge.
- **Prévalences** (`prevalence_parameters.csv`) : épisode dépressif caractérisé sur 12 mois (18,2 % des femmes, 12,8 % des hommes, 18–79 ans) et trouble anxieux généralisé (6,3 %, 18–79 ans), Baromètre Santé publique France 2024 ; trouble probable chez l'enfant de 6 à 11 ans (13,0 %, Enabee 2022).
- **Scénarios de besoin** (`need_scenarios.csv`) : `stable`, `besoin_haut` (+0,4 % par an, plafonné à +20 %) et `besoin_bas` (−0,3 % par an, plancher à −15 %), à partir de 2026.
- **Cumul adulte** : `besoin_total_sans_recouvrement` additionne dépression et anxiété des 18–79 ans en supposant l'absence de recouvrement. Il n'inclut pas les enfants et ne doit pas être additionné à ses composantes.
- **Multiplicateurs territoriaux** : fichier facultatif `territorial_modifiers.csv` ; à défaut, ils valent 1.

Avec le scénario Insee Central et un besoin stable, le cumul adulte concerne environ 10,9 millions de personnes en 2026 et 10,3 millions en 2070 ; l'indicateur enfant environ 611 000 en 2026.

### Politiques de prévention

Un scénario peut contenir jusqu'à 100 **politiques nationales**. Chacune cible un trouble (ou tous), une tranche d'âge et une période, avec une baisse relative de prévalence et une montée en charge :

```text
Prévalence_après = Prévalence × Π_politiques (1 − baisse × progression[t])
progression[t]   = min(1, (t − début + 1) / montée)   pendant la période, 0 ensuite
```

Les effets de politiques simultanées se multiplient sur les âges communs (−10 % puis −15 % donnent −23,5 %). Les populations sont découpées aux frontières d'âge des politiques avant agrégation. Une politique visant des âges sans prévalence disponible (12–17 ans, 80 ans et plus…) n'a pas d'effet sur ces âges, et l'interface le signale. Deux règles portant le même nom ne peuvent pas se recouvrir. Les modèles proposés (prévention de l'anxiété à l'école, de la dépression des jeunes adultes, des troubles de l'enfant) sont des **illustrations**, pas des effets évalués.

Le besoin est mis en cache selon la date et la taille des fichiers sources ; il est recalculé seulement si ceux-ci, les politiques ou le périmètre changent.

## 6. Rapprochement offre / besoin

### 6.1 Actes disponibles et actes nécessaires

Pour chaque département, année et scénario DREES, avec un **seul** indicateur de besoin sélectionné :

```text
Actes_totaux        = Libéraux × Activité_libérale + Salariés × Activité_salariée
Actes_disponibles   = Actes_totaux × Part_offre_mobilisable
Personnes_ciblées   = Personnes_avec_besoin × Couverture_cible
Actes_nécessaires   = Personnes_ciblées × Actes_par_personne_ciblée
Solde_par_habitant  = (Actes_disponibles − Actes_nécessaires) / Population_totale
```

Sans projection d'activité externe : `Activité_libérale[t] = Activité_libérale[2026] × (1 + croissance)^(t − 2026)` et `Activité_salariée = Activité_libérale × ratio`.

### 6.2 Effectif cible de psychiatres

L'effectif cible est le nombre de psychiatres nécessaire pour produire les actes requis, avec le mix salariés/libéraux du département :

```text
Capacité_par_psy = ((1 − part_sal) × Activité_libérale + part_sal × Activité_salariée) × Part_offre_mobilisable
Effectif_cible   = Actes_nécessaires / Capacité_par_psy
Fourchette       = [cible / (1 + marge) ; cible / (1 − marge)]
```

La fourchette est une **sensibilité à l'activité** (±10 % par défaut), pas un intervalle de confiance. Si un département n'a aucun psychiatre, le mix observé en 2026 sert de repli.

### 6.3 Indicateurs produits

| Indicateur | Lecture |
| --- | --- |
| Actes annuels par psychiatre | Moyenne pondérée par statut |
| Actes disponibles pour le besoin sélectionné | Capacité affectée au besoin |
| Actes nécessaires pour le besoin sélectionné | Besoin ciblé en actes |
| Solde d'actes par habitant et par an | Négatif = manque théorique ; positif = marge |
| Effectif cible estimé de psychiatres | Voir 6.2 |
| Solde de psychiatres par rapport à la cible | Effectif − cible (signé) |
| Psychiatres manquants / au-dessus de la cible | Parties positives du solde |
| Couverture théorique des actes nécessaires (%) | 100 × actes disponibles / actes nécessaires |
| Habitants par psychiatre | Population totale / effectif |

Ils sont ajoutés au même format de cinq colonnes : 10 indicateurs × 101 départements × 45 années (2026–2070) × 4 scénarios = **181 800 lignes**. Les soldes ne sont jamais tronqués, ni cumulés entre années ; le surplus d'un département ne compense pas le manque d'un autre.

### 6.4 Paramètres et données

| Paramètre | Défaut | Bornes | Nature |
| --- | ---: | --- | --- |
| Scénario démographique Insee | Central | 11 scénarios | Choix |
| Scénario de besoin | stable | stable, besoin_haut, besoin_bas | Choix |
| Besoin de référence | Cumul adulte sans recouvrement | 4 indicateurs | Choix |
| Consultations annuelles par psychiatre libéral ou mixte | 2 515 | 0–20 000 | Calibration approximative [CNAM 2024](https://www.assurance-maladie.ameli.fr/sites/default/files/2024_fiche_psychiatres-et-neuro-psychiatres-liberaux.pdf) : 15,865 millions de consultations pour 6 308 praticiens |
| Activité salariée / activité libérale | 0,65 | 0–2 | Hypothèse |
| Évolution annuelle de l'activité | 0 % | −5 à +5 % | Hypothèse |
| Actes annuels par personne ciblée | 8 | 0–100 | Ordre de grandeur descriptif, pas une recommandation clinique |
| Couverture cible du besoin par un psychiatre | 25 % | 0–100 % | Hypothèse |
| Part des actes mobilisable pour ce besoin | 50 % | 0–100 % | Hypothèse |
| Marge de sensibilité de l'activité | ±10 % | 0–50 % | Hypothèse |

Avec ces valeurs, l'effectif français de 2026 (16 198) est inférieur à la cible (environ 22 200) dans 96 départements sur 101. Ces résultats dépendent directement des hypothèses de couverture, d'actes par personne et de part mobilisable : ce sont des ordres de grandeur de scénario, pas une mesure de l'accès réel aux soins.

**Population totale.** Le dénominateur par habitant est la population totale tous âges du scénario Insee choisi, calculée à partir des classeurs Omphale. Un CSV de population (`dep`, `annee`, `demographic_scenario`, `population_total`) peut la remplacer. La population « à risque » d'un indicateur n'est jamais utilisée comme dénominateur.

**Projection d'activité externe.** Un CSV avec `annee` et soit `actes_liberal` + `actes_salarie`, soit `actes_par_psychiatre` (colonnes `dep` et `scenario` facultatives) remplace l'activité initiale, le ratio salarié et la croissance. Il doit couvrir toute la période du rapprochement.

Le rapprochement porte sur les années communes à l'offre et au besoin à partir de 2026. Tout besoin ou population manquants produit un message explicite : aucun zéro, report ou interpolation n'est substitué.

## 7. Scénarios

Un scénario regroupe **tous** les paramètres : offre (sections 4.3 à 4.9), politiques de prévention (section 5) et rapprochement (section 6.4). Il ne contient aucun résultat.

### Scénarios prédéfinis

| Scénario | Différence avec Base |
| --- | --- |
| **Base** | Dynamiques départementales et correction de l'internat actives ; aucune hausse de places ni d'arrivées étrangères au-delà de la tendance |
| **Hausse des places de formation** | +20 % de places en deuxième année dans chaque région calibrée dès la rentrée 2027 ; premières installations en 2037 |
| **Attractivité internationale** | +30 % d'arrivées de diplômés à l'étranger chaque année dès 2027 |
| **Sans correction de l'internat** | Remplissage de l'internat maintenu au niveau de 2026 |
| **Prévention nationale — illustration** | −10 % de dépression chez les 18–25 ans et −10 % de troubles probables chez les 6–11 ans dès 2027 |

Effectif France dans le scénario DREES tendanciel :

| Scénario | 2040 | 2070 |
| --- | ---: | ---: |
| Base | 20 574 | 26 256 |
| Hausse des places de formation | 20 988 | 29 299 |
| Attractivité internationale | 20 834 | 27 074 |
| Sans correction de l'internat | 20 797 | 30 179 |
| Prévention nationale — illustration | 20 574 | 26 256 |

Le scénario de prévention ne modifie pas l'offre ; il réduit le besoin, donc l'effectif cible.

### Créer, exporter et importer

La page Scénarios propose trois modes :

- **Scénarios prédéfinis** : « Appliquer » l'active, « Personnaliser » le copie dans l'éditeur, « Exporter » télécharge ses paramètres.
- **Créer un scénario** : éditeur en quatre onglets (Paramètres structurels, Politiques publiques, Politiques de prévention, Offre / besoin). Les écarts au scénario Base s'affichent en bas de page. Un bouton copie la même hausse de places dans toutes les régions calibrées.
- **Importer un scénario** : charge un CSV exporté, affiche les valeurs et les éventuels avertissements, puis permet de l'appliquer ou de le modifier.

Format d'export : CSV séparé par des points-virgules, encodé en UTF-8 avec BOM (lisible directement dans Excel), une ligne par paramètre, colonnes `scenario`, `bloc`, `parametre`, `libelle`, `valeur`. Les politiques de prévention sont stockées en JSON dans la ligne `demande / politiques_json` (nom interne conservé pour la compatibilité des fichiers déjà exportés). À l'import, les séparateurs `,` ou `;` et les décimales à virgule sont acceptés ; les paramètres absents prennent la valeur de Base ; les paramètres inconnus, répétés ou hors bornes sont refusés. Les anciens fichiers contenant la méthode « delta + retraites » sont convertis automatiquement avec un avertissement.

Les fichiers facultatifs de population et d'activité ne font pas partie de l'export : ils s'appliquent à tous les scénarios de la session.

## 8. Page Projections

L'en-tête rappelle le scénario actif (détail des paramètres au clic) et donne un lien vers la page Scénarios. Sept onglets suivent.

**Carte et indicateurs.** Sous la carte : thème (Offre, Besoin, Offre / besoin), indicateur, projection DREES et année. Deux vues :

- *Carte interactive* (Leaflet) : zoom, recherche de département, raccourcis vers les DROM, et une fiche par département à trois onglets (Offre, Besoin, Offre-besoin) au survol ou au clic ;
- *Vue d'ensemble* (Plotly) : carte statique avec encarts ultramarins.

Échelles de couleur, fixes d'une année à l'autre : 2e et 98e centiles de toutes les années et projections DREES pour les niveaux ; 0–100 % pour la part salariée ; échelle rouge/vert symétrique autour de zéro (98e centile des valeurs absolues) pour les soldes ; blanc à 100 % pour la couverture. Gris signifie donnée indisponible, jamais zéro. Un tableau donne les valeurs de tous les départements, et un volet « Explorer un département » montre la fiche détaillée et l'évolution de l'effectif face à la cible.

**Dynamiques départementales.** Écart de chaque département à la référence nationale (total national final × part de 2026), en nombre de psychiatres : observations en trait plein, projection en tirets, droite estimée en option. Le tableau donne la pente estimée et la pente appliquée. Une décomposition détaille, pour l'année choisie : référence sans modulation + effet départemental + correction de l'internat + tendance étrangère + hausse étrangère + ajout des places = effectif final.

**Statuts d'exercice.** Parts de salariés observées et extrapolées, effectifs salariés et libéraux des départements choisis.

**Internat national.** Série des postes non pourvus, sa projection, le coefficient de remplissage et le tableau des flux avant et après correction par année d'arrivée.

**Besoin de soins.** Exploration du besoin avec ses propres filtres (scénario Insee, scénario de besoin, indicateur, départements), indépendants de ceux du scénario actif ; export CSV.

**Offre / besoin.** Paramètres validés, courbes de l'effectif cible, du solde de psychiatres, de la couverture ou du solde d'actes, totaux et export CSV du rapprochement annuel.

**Calibration et hypothèses.** Formules, sources, tableau de l'effet de +1 % de places par région de formation, conventions de champ.

## 9. Architecture du code

### Calcul et mémoire

- `load_reference` (cache `st.cache_data`, en mémoire seulement) lit les classeurs et construit la référence non modulée et le contexte de calibration. Sa clé est une empreinte SHA-256 des deux classeurs et d'`app.py` : modifier une source invalide le cache et ramène les sessions au scénario Base.
- `ensure_projections` applique le scénario actif. Le résultat est stocké dans `st.session_state.psy_projection`, propre à la session, et recalculé uniquement si le scénario ou les sources changent. Chaque calcul repart de la référence non modulée : appliquer deux fois le même scénario ne cumule rien.
- `ensure_matching` fait de même pour le rapprochement (`st.session_state.psy_matching`).
- `demand_outcomes` met en cache le besoin selon les fichiers sources, les politiques et le périmètre.

### Principales fonctions

| Fonction | Rôle |
| --- | --- |
| `historical_psychiatry`, `diploma_history`, `pediatric_shares` | Lecture et contrôle du RPPS |
| `regional_psychiatry`, `national_psychiatry`, `training_students` | Lecture et contrôle des projections DREES |
| `national_to_regions`, `assemble_reference` | Raccord RPPS/DREES et trajectoire de référence |
| `build_context`, `estimate_department_trends` | Parts d'ancrage, pentes départementales, calibrations |
| `fit_status_models`, `logistic_fit`, `anchored_logistic` | Parts de salariés |
| `vacancy_projection`, `prepare_national_flows` | Projection des postes non pourvus et facteur de correction |
| `project_diploma_distribution`, `annual_routing` | Correspondance diplôme → exercice et ventilation départementale |
| `foreign_reference_flows`, `prepare_arrivals`, `accumulate_arrivals` | Flux étrangers et cohortes de formation, routés puis cumulés |
| `modulation_registry`, `apply_modulations` | Liste ordonnée des modulations et moteur avec contrôles d'invariants |
| `to_projections_frame` | Tableau public à cinq colonnes |
| `project_policy_demand`, `compute_demand_summary` | Besoin avec politiques de prévention |
| `compute_supply_demand`, `add_psychiatrist_targets` | Rapprochement et effectif cible |
| `predefined_scenarios`, `scenario_csv`, `parse_scenario_file` | Scénarios prédéfinis, export, import |
| `render_projections_page`, `render_scenarios_page`, `render_tutorial_page`, `main` | Interface |

### Ajouter une modulation

Écrire une fonction `ma_modulation(projected, parameters, context)` qui renvoie le même DataFrame en ne modifiant que la colonne `effectif`, puis ajouter une entrée `Modulation` dans `modulation_registry`, à la position voulue dans la chaîne. Les contrôles (`slider`, `checkbox`, `number`, `select`) sont générés automatiquement dans l'éditeur de scénario, validés, exportés et importés. Le moteur refuse toute modification de structure, de clé ou de colonne réservée, ainsi que les valeurs négatives ou non finies.

## 10. Limites et conventions

Ces projections sont des **scénarios exploratoires**, sans intervalle d'incertitude ni validation causale. Les hypothèses doivent accompagner toute présentation des résultats.

- **Extrapolations linéaires sur 44 ans** : écarts départementaux, stock de diplômés à l'étranger, postes non pourvus. Les résultats peuvent être sensibles à la fenêtre d'estimation.
- **Corrections ajoutées à la projection DREES** : la correction de l'internat et la tendance étrangère s'ajoutent à ProMédI, qui intègre déjà ses propres hypothèses de formation et d'arrivées ; leur articulation exacte avec ces hypothèses n'est pas identifiée.
- **Cohortes sans sorties** : les cohortes ajoutées (places, arrivées étrangères) et les cohortes manquantes de l'internat sont cumulées jusqu'en 2070 sans retraite ni départ.
- **Approximations de flux** : le flux de nouveaux diplômés est approché par le stock d'étudiants divisé par cinq ; le flux étranger est une variation nette de stock, pas des entrées brutes.
- **Hypothèses figées** : matrice diplôme → exercice et parts départementales intra-régionales de 2026 ; part de pédopsychiatres uniforme ; même mix de statuts pour les nouvelles cohortes.
- **Champs différents** : RPPS tous âges contre DREES 70 ans ou moins.
- **Besoin** : besoin potentiel, pas recours observé ; âges non couverts (moins de 6 ans, 12–17 ans, 80 ans et plus) ; recouvrement dépression/anxiété ignoré dans le cumul ; prévalence nationale Enabee appliquée aux DROM.
- **Rapprochement** : la couverture cible, les actes par personne et la part mobilisable sont des hypothèses de scénario à calibrer ; l'activité est exprimée en équivalents de consultation.

## 11. Tests

```bash
python -m pytest tests
```

Les tests actuels couvrent le module du besoin (`demand_projection/`). Le moteur d'offre et le rapprochement d'`app.py` n'ont pas encore de tests automatisés.
