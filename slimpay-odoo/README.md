# Slimpay → Odoo

Convertit le reporting mensuel Slimpay (.csv) en relevé bancaire **CAMT.053** à importer dans le journal Slimpay d'Odoo (testé sur Odoo 19).

Page en ligne : **https://queenief15.github.io/slimpay-odoo/**

Version : 1.0.0

## Confidentialité

- Le reporting est lu **dans le navigateur**. Rien n'est envoyé : la page n'appelle aucun serveur et n'utilise aucune bibliothèque externe.
- L'identifiant du compte et les correspondances débiteur → partenaire sont mémorisés **dans le navigateur** (stockage local), par marchand Slimpay. Ils ne sont pas dans ce dépôt. Sur un autre PC ou un autre navigateur, il faut les saisir une fois.
- **Ce dépôt est public : n'y déposer aucun reporting réel, aucun relevé, aucun nom de client.** Le fichier `tests/exemple_reporting.csv` est inventé.

## Chaque mois

1. Dans Slimpay, exporter le reporting du mois écoulé (CSV). Plusieurs mois peuvent être traités ensemble : le découpage par mois est automatique.
2. Ouvrir la page et y glisser le fichier. Tous les contrôles doivent être au vert. En cas d'erreur bloquante, l'export est bloqué.
3. Rubrique 3 : vérifier les correspondances **débiteur Slimpay → partenaire Odoo**. Écrire le nom exactement comme sur la fiche partenaire Odoo. Laissé vide, c'est le nom du débiteur Slimpay qui est transmis.
4. Rubrique 4 : vérifier l'**identifiant du compte**. Il doit être identique au numéro de compte du journal Slimpay dans Odoo. La première fois, la page propose « Slimpay-Nom de la société » : le corriger si le journal porte un autre numéro.
5. Télécharger le CAMT.053 et le glisser sur le journal Slimpay du tableau de bord Comptabilité (ou ⋮ → Importer un fichier).
6. Rapprochement bancaire : frais et virements sont pris par les modèles automatisés ; valider les encaissements avec les factures.
7. Journal de la banque : lettrer les virements reçus de Slimpay avec les lignes ouvertes du client Slimpay.
8. Contrôle : solde du journal Slimpay dans Odoo = « Nouveau solde » du reporting.

## Paramétrage Odoo (une fois par dossier)

- **Journal** : un journal de type *Banque* « Slimpay », avec son propre compte de trésorerie et un numéro de compte (par exemple « Slimpay-Nom de la société »), recopié dans la page. Si le journal est nouveau, créer une transaction d'ouverture égale à l'« Ancien solde » du premier reporting importé, à la veille de sa période.
- **Modèle de rapprochement automatisé « Frais Slimpay »** : journal Slimpay, libellé *contient* `SLIMPAY FRAIS`, contrepartie : compte de frais bancaires (650100). Aucune facture Slimpay n'est encodée.
- **Modèle automatisé « Virement Slimpay → banque »** : journal Slimpay, libellé *contient* `SLIMPAY VIREMENT VERS BANQUE`, sans condition « Partenaires correspondants », contrepartie : partenaire Slimpay sur le compte client (400000). Dans le journal de la banque, chaque virement reçu de Slimpay se lettre avec la ligne ouverte du client Slimpay de même montant : le compte du client Slimpay doit revenir à zéro.
- **Encaissements** (`SLIMPAY ENCAISSEMENT SDD`) : le libellé contient le partenaire Odoo (s'il a été indiqué), le nom du débiteur et la référence facture Slimpay. Dans le rapprochement, lettrer avec la facture du client.

## Ce que la page contrôle

- Nombre de lignes lues = nombre annoncé par Slimpay.
- Total des crédits et des débits = ligne TOTAL.
- Ancien solde + crédits − débits = nouveau solde.
- Identifiants de transaction uniques ; une date et un seul montant par ligne.
- Codes opération reconnus (SDD, SCT, FEE-SDD, FEE-SCT). Les autres codes (rejets, remboursements…) sont repris dans le relevé, pour que le solde reste juste, mais signalés en orange : à traiter manuellement.
- Dates dans la période du reporting ; opérations en cours (non reprises, elles viendront dans un relevé suivant).

Les montants sont calculés en centimes entiers : aucun montant n'est arrondi ni modifié.

## Bon à savoir

- Chaque ligne porte l'identifiant de transaction Slimpay comme référence unique.
- Un relevé est créé par mois avec mouvements ; un mois sans mouvement n'en crée pas. Le bouton XML d'une ligne du récapitulatif exporte ce seul mois.
- Si la période est verrouillée dans Odoo (dates de clôture), Odoo ne garde pas la date des lignes importées dans cette période : vérifier les dates après l'import.
- Le **CSV de secours** sert si l'import CAMT est refusé : import CSV du journal, colonnes à mapper (Date, Libellé, Partenaire, Montant), séparateur « ; », décimale « . ».

## Contenu du dépôt

| Fichier | Rôle |
|---|---|
| `index.html` | La page publiée (autonome, construite par `build.py`). |
| `src/page.html` | La page, avec la marque `/*CORE*/` où le moteur est inséré. |
| `src/core.js` | Le moteur : lecture du reporting, contrôles, découpage mensuel, CAMT.053, CSV. |
| `build.py` | Reconstruit `index.html` à partir de `src/`. |
| `tests/test_core.mjs` | Essais du moteur sur `tests/exemple_reporting.csv` (données inventées). |

## Modifier l'outil

1. Modifier `src/page.html` ou `src/core.js`. Changer le numéro de version dans `src/page.html` (balise `meta name="version"` et pied de page) et dans ce fichier.
2. `python3 build.py` reconstruit `index.html` ; `python3 build.py --check` vérifie qu'il est à jour.
3. `node tests/test_core.mjs` : tous les essais doivent réussir.
4. Déposer les fichiers modifiés, `index.html` compris. GitHub Pages publie en quelques minutes (Ctrl + F5 pour voir la nouvelle version).

## Historique

- **1.0.0** (07/12/2026) : première version publiée sur GitHub. Reprise de la version utilisée en novembre 2026, sans les réglages d'un client écrits dans le code : identifiant du compte et correspondances se saisissent dans la page.
