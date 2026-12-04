/**
 * Utilimove — réception des demandes de réservation et lecture de la flotte.
 *
 * Installation (une seule fois) :
 * 1. Créer un Google Sheet "Utilimove — Réservations", puis Extensions > Apps Script.
 * 2. Coller ce fichier, renseigner NOTIFY ci-dessous, enregistrer.
 * 3. Exécuter la fonction setup() une fois (autoriser l'accès) : elle crée les onglets "Demandes" et "Flotte".
 * 4. Déployer > Nouveau déploiement > Application web
 *    - Exécuter en tant que : moi
 *    - Qui a accès : tout le monde
 * 5. Copier l'URL de l'application web dans CONFIG.endpoint de index.html.
 *
 * Après chaque modification du script : Déployer > Gérer les déploiements > modifier > Nouvelle version.
 */

const NOTIFY = ["malick@exemple.fr", "cedric@exemple.fr"]; // e-mails prévenus à chaque demande

const DEMANDES = [
  "Reçue le", "Référence", "Statut", "Société", "SIREN/SIRET", "Adresse professionnelle", "Activité",
  "Véhicule (id)", "Véhicule", "Début souhaité", "Durée (mois)",
  "Signataire", "Fonction", "E-mail", "Téléphone", "Message", "Loyer mensuel HT", "Loyer total HT", "Consentement RGPD", "Page"
];
const FLOTTE = ["id", "modele", "volume", "autonomie", "charge", "statut", "dispo"];

function setup() {
  const ss = SpreadsheetApp.getActive();
  const d = ss.getSheetByName("Demandes") || ss.insertSheet("Demandes");
  if (d.getLastRow() === 0) {
    d.appendRow(DEMANDES);
    d.setFrozenRows(1);
    d.getRange(1, 1, 1, DEMANDES.length).setFontWeight("bold");
    const statut = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Nouvelle", "En cours", "Confirmée", "Contrat envoyé", "Signée", "Refusée"], true).build();
    d.getRange(2, 3, 999, 1).setDataValidation(statut);
  }
  const f = ss.getSheetByName("Flotte") || ss.insertSheet("Flotte");
  if (f.getLastRow() === 0) {
    f.appendRow(FLOTTE);
    f.appendRow(["UM-01", "Renault Kangoo Van E-Tech", "3,3 m³", "≈ 285 km", "≈ 600 kg", "disponible", ""]);
    f.appendRow(["UM-02", "Citroën ë-Berlingo Van", "3,8 m³", "≈ 275 km", "≈ 750 kg", "loue", "2027-03-01"]);
    f.setFrozenRows(1);
    f.getRange(1, 1, 1, FLOTTE.length).setFontWeight("bold");
    f.getRange("G:G").setNumberFormat("@"); // dates en texte AAAA-MM-JJ
    const st = SpreadsheetApp.newDataValidation().requireValueInList(["disponible", "loue"], true).build();
    f.getRange(2, 6, 99, 1).setDataValidation(st);
  }
}

/** Le site lit la flotte : GET ?action=flotte */
function doGet(e) {
  const f = SpreadsheetApp.getActive().getSheetByName("Flotte");
  const rows = f.getDataRange().getDisplayValues();
  const head = rows.shift();
  const flotte = rows.filter(r => r[0]).map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  return json({ flotte: flotte });
}

/** Le site envoie une demande : POST (corps JSON envoyé en text/plain) */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return json({ ok: true }); // pot de miel anti-spam
    const required = ["societe", "siren", "adresse", "vehicule", "debut", "duree", "nom", "fonction", "email", "tel"];
    const missing = required.filter(k => !String(d[k] || "").trim());
    if (missing.length) return json({ ok: false, missing: missing });

    const s = v => String(v || "").slice(0, 1000).replace(/^[=+\-@]/, "'$&"); // évite l'injection de formules
    const duree = Number(d.duree) || 0;
    const loyer = Number(d.loyer_mensuel_ht) || 1300;
    const sheet = SpreadsheetApp.getActive().getSheetByName("Demandes");
    sheet.appendRow([
      new Date(), s(d.reference), "Nouvelle", s(d.societe), "'" + s(d.siren), s(d.adresse), s(d.activite),
      s(d.vehicule), s(d.vehicule_libelle), s(d.debut), duree,
      s(d.nom), s(d.fonction), s(d.email), "'" + s(d.tel), s(d.message), loyer, duree * loyer, s(d.rgpd), s(d.page)
    ]);

    const body = [
      "Nouvelle demande de réservation " + d.reference, "",
      "Société : " + d.societe + " (SIREN " + d.siren + ")",
      "Véhicule : " + d.vehicule_libelle,
      "Début : " + d.debut + " — Durée : " + duree + " mois",
      "Contact : " + d.nom + " (" + d.fonction + "), " + d.email + ", " + d.tel,
      d.message ? "Message : " + d.message : "", "",
      "Fiche complète : " + SpreadsheetApp.getActive().getUrl()
    ].join("\n");
    MailApp.sendEmail({ to: NOTIFY.join(","), subject: "Utilimove — demande " + d.reference + " — " + d.societe, body: body, replyTo: d.email });

    return json({ ok: true, reference: d.reference });
  } finally {
    lock.releaseLock();
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
