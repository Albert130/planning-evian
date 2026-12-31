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

## Fonctions (version 3, 30/12/2026)
- Calendrier : séjours en barres (arrivée l'après-midi → départ le matin), nuitées en fines lignes A/B.
- Sélection des dates en deux clics, réservation de l'Appartement et/ou de la Bibliothèque en une fois.
- Surbooking autorisé avec alerte, montant dû, RIB, QR code de virement et code de paiement `EVxxxxx`.
- Onglets « À venir » et « Infos » (infos pratiques + historique), ajout à l'agenda.
- Script : coche « Payé » automatique depuis l'onglet *Virements*, récapitulatif e-mail le 1er et le 15.
