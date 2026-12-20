# Vérification de la maquette L3 INFO — Janvier à Juin 2027

Document source : `Maquette 2026 2027 L3 INFO Janvier à Juin (Provisoire) 15 12 2026-1.pdf`
(SHA-256 : `d2e69ad3f1c865831d7d0ffa420a4c0388cfee2874e530982ef42d3bf4378bf3`)

Le PDF est un export Excel d'une page, daté du **18/12/2026 11:16**, marqué « Provisoire ».
Il couvre les semaines du **04/01/2027 au 31/05/2027** (les lundis 07/06, 14/06 et 21/06 sont
présents mais vides). Les points ci-dessous sont les hypothèses et anomalies que nous avons
relevées en le transformant en planning exploitable. Merci de confirmer ou corriger chacun.

## 1. Groupes des options et des projets

Les colonnes `G1` / `G2` des matières de **tronc commun** désignent les groupes TD/TP.
Sur les **options et projets**, un groupe indique un dédoublement de l'option/du projet
(ex. `TP ISI G1` = option `ISI1`, `TP ISI G2` = option `ISI2`).

Dédoublements appliqués :

| Élément PDF | Découpage retenu |
|---|---|
| `ISI` | `ISI1`, `ISI2` |
| `Fairness` (FAI) | `FAI1`, `FAI2` |
| `IA` / `IA Symbolique` | `IA1`, `IA2` |
| `Bio Info` (AIDB) | `AIDB1`, `AIDB2` |
| `ICH` | `ICH1` uniquement (seul G1 est présent dans le PDF) |
| `Prog Web` (projet Web) | `Web1`, `Web2` |

À confirmer :
- `ICH` est-il réellement dédoublé (où est `ICH2`), ou n'y a-t-il qu'un seul groupe `ICH1` ?
- « Bio Info » correspond-il bien à l'option `AIDB` (et non au projet `IBI`) ?
- Le projet `SD` du PDF correspond-il bien à `IBI` (Science des Données en Bioinformatique) ?
- `PFUI` est absent du PDF : est-il bien abandonné cette année ?
- Les projets `GLA`, `PFA`, `PCII`, `IBI`, `CMS` n'ont pas de groupe dans le PDF : non dédoublés.
- `IT`, `JV3D` et `IOC` n'ont pas de groupe dans le PDF : non dédoublés.

## 2. Chevauchement ISI1 / TP BD2

Constat dans le PDF (11 semaines : du 11/01 au 05/04, toutes les semaines d'enseignement sauf
la semaine du 04/01) :

- **Mardi 15:45–17:45** : `TP ISI1` (G1, salle E203) chevauche `TP BD2` pour `G1` (D104),
  `G2` (D202) et `G3` (C206).
- Le PDF contient par ailleurs `TP BD2 G4/E204` et `G4bis/E205` le **mercredi 10:45–12:45**.

Hypothèse retenue : `G4` et `G4bis` ne sont pas de vrais groupes d'étudiants ; ce créneau
sert de TP BD2 de remplacement pour les étudiants `ISI1`.

À confirmer :
- Les étudiants `ISI1` sont-ils bien tous concernés, quel que soit leur groupe de tronc commun ?
- Comment sont-ils répartis entre `E204` et `E205` ?
- **Point bloquant pour G2/G3** : le créneau placeholder `G4/G4bis` du mercredi 10:45–12:45
  chevauche `TD LPC G2/C105` et `G3/B107` du mercredi 10:45–12:45. Les étudiants de `G2`
  et `G3` ne peuvent donc pas suivre `ISI1` : ils doivent nécessairement être en `ISI2`
  (TP le mercredi 08:30–10:30, sans conflit avec BD2/LPC). Merci de confirmer que :
  - `G2` et `G3` sont bien orientés vers `ISI2`,
  - `ISI1` est bien réservé aux `G1` (ou à certains groupes seulement),
  - la répartition `G1 → ISI1` / `G2,G3 → ISI2` est la bonne.

## 3. LPC du jeudi 11/01 à 14:00

Dans le PDF, la semaine du 11/01 comporte côte à côte dans le même bloc « après-midi »
(`14:00–16:30` dans l'en-tête) :

- `Langage de programmation et Compilation — Cours G Amphi`
- `TD LPC G1/B212`

Hypothèse retenue : les deux séances sont **séquentielles** : Cours `14:00–15:30`, pause,
puis TD G1 `15:45–17:45`.

À confirmer :
- Les horaires exacts (l'en-tête indique `14:00–16:30`, ce qui ne correspond pas à 2h de TD
  après 1h30 de cours).
- Pourquoi `TD LPC G1/B212` n'apparaît que cette semaine-là (salle B212 au lieu de B107),
  s'il s'agit d'une séance de rattrapage ou d'une erreur.

## 4. Horaires réels des blocs d'options

Les durées ne sont pas homogènes entre l'en-tête et le texte des cellules :

- `IT` et `Bio Info` indiquent explicitement **13h30–17h45** le mercredi, alors que l'en-tête
  des créneaux indique `14:00–15:30` et `15:45–17:45`.
- `Fairness` (FAI1) le mercredi après-midi et `Fairness` (FAI2) le vendredi matin remplissent
  toute la demi-journée : nous avons utilisé les heures de l'en-tête (`14:00–17:45` et
  `09:00–12:45`). Faut-il aussi commencer à `13:30` comme IT/Bio Info ?
- `IOC` indique `9h30` dans une cellule qui couvre toute la matinée du vendredi :
  nous avons retenu `09:30–12:45`. La fin réelle est-elle `12:45`, `12:30` ou `11:30` ?
- `IA` et `ICH` occupent parfois tout le vendredi après-midi (`14:00–17:45`), et à d'autres
  semaines se dédoublent en Cours `14:00–15:30` + TD/TP `15:45–17:45`.
- `JV3D` le jeudi matin apparaît parfois sur toute la matinée (`09:00–12:45`), parfois en
  Cours `09:00–10:30` + TP `10:45–12:45`, et plus tard en TP seul sur toute la matinée.
- `ISI Cours` est indiqué `09:00–10:30` le jeudi matin (1h30) ; est-ce la vraie durée ?

Merci de préciser les horaires réels (début/fin) de chaque bloc d'option, en particulier
les blocs qui remplissent une demi-journée entière.

## 5. Anglais

Le PDF affiche un seul bloc le lundi matin `8:15–12:30`, `Centre de Langues — Bâtiment Eiffel`,
`Salles 311 - 313 - 315 - 317 (voir liste E-campus)`, sans associer les groupes aux salles
ni aux horaires.

Hypothèse retenue (à confirmer) :
- Groupes `A` et `F` : **08:15–10:15**
- Groupes `B`, `C`, `D`, `E` : **10:30–12:30**
- Salles : `A → 317`, `B → 311`, `C → 315`, `D → 317`, `E → 313`, `F → 315`
- Bâtiment : **Bâtiment Eiffel** (à afficher systématiquement à côté de la salle)

## 6. Projets

Le PDF liste les projets dans une seule cellule du lundi après-midi, sans heure individuelle :
`CMS/E202`, `PCII/E205`, `GLA/C106`, `PFA/E201`, `SD/E203` (IBI), `Prog Web G1/E204, G2 D104`.

Hypothèse retenue : tous les projets ont lieu le **lundi 14:00–17:45** ; `Prog Web` est
dédoublé en `Web1` (E204) et `Web2` (D104).

## 7. Chevauchements entre options (choix de deux options)

Si les étudiants doivent choisir deux options, plusieurs paires se chevauchent :

- **Mercredi après-midi** : `IT`, `AIDB1`, `AIDB2`, `FAI1` se chevauchent tous
  (13:30/14:00–17:45).
- **Vendredi matin** : `IOC` et `FAI2` se chevauchent (09:00/09:30–12:45).
- **Vendredi après-midi** : `IA1`, `IA2` et `ICH1` se chevauchent (14:00–17:45, ainsi que
  leurs TD/TP à 15:45–17:45).
- **Jeudi matin** : le Cours `JV3D` (09:00–12:45 ou 09:00–10:30) chevauche le Cours `ISI`
  (09:00–10:30), pour `ISI1` comme pour `ISI2`.

Ces chevauchements sont-ils voulus (options parallèles parmi lesquelles il faut choisir des
créneaux compatibles), ou certaines paires ne devraient-elles pas se chevaucher ?

## 8. Semaines et événements particuliers

Relevé et interprété tel quel dans le PDF :

- `11/01` mardi 09:30–11:30 : `Examen de Systèmes — Bât. 337, Salle 3, Places 656 à 760`.
- `15/02` semaine : `Vacances d'HIVER` ; `22/02` semaine : `PARTIELS`.
- `29/03` lundi : `Lundi de Pâques` (jour férié).
- `12/04` semaine : `Vacances de PRINTEMPS` ; `19/04` semaine : `EXAMENS`.
- `26/04` : `Réserve` lundi/mardi/mercredi/vendredi, `Jeudi de l'Ascension` jeudi.
- `03/05` semaine : `Réserve` ; `10/05` semaine : `Soutiens semestre 5`.
- `17/05` : `Lundi Pentecôte` lundi, `Soutiens semestre 6` mardi à vendredi.
- `24/05` et `31/05` : `examens 2ème session`.
- `07/06`, `14/06`, `21/06` : semaines vides.

## 9. Libellés et coquilles repérées

Quelques variations de libellés dans le PDF, sans impact sur le sens mais à stabiliser si
possible pour les prochaines versions :

- `IA Symbolique Cours P.Amphi` / `IA Cours P.Amphi` / `IA Cours G.Amphi`
- `Interaction Centrée sur l'Humain Cours B108` / `Cours G.Amphi` / `ICH Cours B108`
- `Programmation Jeux Vidéo 3D Cours` / `TP Program. Jeux Vidéo 3D` / `TP Programmation Jeux Vidéo 3D`
- `Bio Info` pour `AIDB` ; `Fairness` pour `FAI` ; `Int. À la sécurité Info.` pour `ISI` ;
  `Intro. à l'Optimisation Combinatoire` pour `IOC` ; `SD` pour `IBI` ; `Prog Web` pour `Web`
- `G Amphi` / `G.Amphi`, `P.Amphi`
- Le nom du fichier indique « 15 12 2026 » alors que les métadonnées PDF indiquent une
  génération le 18/12/2026 à 11:16 ; le document est marqué « Provisoire ».

## 10. Autres hypothèses de lecture du PDF

- Les cellules fusionnées sur toute une demi-journée sont interprétées comme couvrant toute
  la demi-journée (horaires de l'en-tête, sauf heure explicite dans le texte).
- Les cellules fusionnées sur les deux créneaux d'une demi-journée sont interprétées comme
  couvrant les deux créneaux (ex. `09:00–12:45`).
- Les cellules empilées verticalement dans un même créneau sont interprétées comme des
  cours parallèles simultanés (options ou groupes différents).
- `G4`/`G4bis` ne sont pas affichés comme groupes de tronc commun dans l'application ;
  ils servent uniquement de créneau placeholder pour `ISI1`.
