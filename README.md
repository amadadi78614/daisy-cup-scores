# Daisy Cup 2026 – Live Scores

Mobile score capture for the Daisy Cup (28 Nov 2026, Padel 24). Writes scores straight into the tournament Google Sheet; the sheet's own formulas calculate standings, seeding and brackets.

- `index.html` – static web app (Vercel). Viewers follow live; scorers unlock with a PIN.
- `apps-script/Code.gs` – Google Apps Script web app (read/write API to the sheet).

Writes only touch input cells: Group Fixtures I:J, Championship/Plate F:K, Standings J and L (tie orders).
