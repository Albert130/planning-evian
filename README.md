# Planning des réservations — maison d'Evian

Page web publique (GitHub Pages) qui affiche, mois par mois, les places libres
chaque nuit dans l'**Appartement** et la **Bibliothèque**, les séjours prévus
(famille, nombre de personnes, commentaire, montant dû) et permet de réserver,
modifier ou annuler un séjour.

- `index.html` : la page.
- `config.js` : l'adresse du script Google qui enregistre les réservations.
- `apps-script/Code.gs` : le script Google, à coller dans l'éditeur Apps Script
  de la Google Sheet « Réservations Evian (base du planning) ».

Les réservations sont stockées dans la Google Sheet (onglet *Réservations*).
Capacités, tarif (5 € par nuit et par personne) et code administrateur se
règlent dans l'onglet *Paramètres*.
