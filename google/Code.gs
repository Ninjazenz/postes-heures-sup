/**
 * @OnlyCurrentDoc
 * (la ligne du dessus limite ce script à cette seule feuille : il ne voit rien d'autre dans ton Drive)
 *
 * Reçoit les heures sup de l'appli « Postes et heures sup » et les range dans la feuille :
 *   - Par semaine : le total de chacun, semaine par semaine (à lire)
 *   - Heures      : le détail jour par jour
 *   - Personnes   : les prénoms et les codes de récupération
 * Ne modifie rien à la main dans Heures et Personnes : l'appli s'en sert pour rendre ses heures à chacun.
 */
var MAX_PERSONNES = 60;
var MAX_JOURS = 1500;
var T_HEURES = ["Code", "Prénom", "Équipe", "Date", "Semaine", "Minutes en plus", "Heures sup", "Modifié"];
var T_PERS = ["Code", "Prénom", "Équipe", "Équipe modifiée", "Dernier passage"];
var T_SEM = ["Semaine", "Prénom", "Équipe", "Minutes en plus", "Heures sup"];

function doGet() {
  onglet_("Heures", T_HEURES); onglet_("Personnes", T_PERS); onglet_("Par semaine", T_SEM);
  return ContentService.createTextOutput("Ça marche. Copie l'adresse de cette page et envoie-la à Claude.");
}

function doPost(e) {
  var r;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    r = traiter_(JSON.parse(e.postData.contents));
    SpreadsheetApp.flush();
  } catch (err) {
    r = { ok: false, error: "erreur" };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function traiter_(q) {
  if (!q || typeof q.code !== "string" || !/^[A-HJ-NP-Z2-9]{12}$/.test(q.code)) return { ok: false, error: "code" };
  var fp = onglet_("Personnes", T_PERS), fh = onglet_("Heures", T_HEURES);
  var pers = lignes_(fp, T_PERS.length), heures = lignes_(fh, T_HEURES.length);
  var ip = -1, i;
  for (i = 0; i < pers.length; i++) if (pers[i][0] === q.code) ip = i;

  if (q.action === "supprimer") {
    for (i = heures.length - 1; i >= 0; i--) if (heures[i][0] === q.code) fh.deleteRow(i + 2);
    if (ip >= 0) fp.deleteRow(ip + 2);
    resume_(lignes_(fh, T_HEURES.length));
    return { ok: true };
  }

  var nom = propre_(q.name);
  if (ip < 0) {
    if (!nom) return { ok: false, error: "inconnu" };
    if (pers.length >= MAX_PERSONNES) return { ok: false, error: "plein" };
  }
  var p = ip < 0 ? [q.code, nom, "jaune", 0, ""] : pers[ip];
  var avant = p[1] + "|" + p[2];
  if (nom) p[1] = nom;
  var teamT = Number(q.teamT) || 0;
  if (teamT > (Number(p[3]) || 0)) { p[2] = q.team === 1 ? "bleue" : "jaune"; p[3] = teamT; }
  p[4] = Utilities.formatDate(new Date(), "Europe/Paris", "yyyy-MM-dd HH:mm");
  var renomme = ip >= 0 && avant !== p[1] + "|" + p[2];
  if (ip < 0) ecrire_(fp, pers.length + 2, [p]); else ecrire_(fp, ip + 2, [p]);

  // Pour chaque jour, la saisie la plus récente gagne.
  var parJour = {}, log = {};
  for (i = 0; i < heures.length; i++) if (heures[i][0] === q.code) {
    parJour[heures[i][3]] = i;
    if (renomme) { heures[i][1] = p[1]; heures[i][2] = p[2]; ecrire_(fh, i + 2, [heures[i]]); }
  }
  var recu = q.log && typeof q.log === "object" ? q.log : {}, cles = Object.keys(recu).slice(0, MAX_JOURS), neuves = [];
  cles.forEach(function (d) {
    var x = recu[d];
    if (!/^\d{4}-\d\d-\d\d$/.test(d) || !x || typeof x.m !== "number" || typeof x.t !== "number" || !(Math.abs(x.m) <= 720) || !isFinite(x.t)) return;
    var m = Math.round(x.m), ligne = [q.code, p[1], p[2], d, semaine_(d), m, centiemes_(m), x.t], k = parJour[d];
    if (k === undefined) neuves.push(ligne);
    else if (x.t > Number(heures[k][7])) { heures[k] = ligne; ecrire_(fh, k + 2, [ligne]); }
  });
  if (neuves.length) { ecrire_(fh, heures.length + 2, neuves); heures = heures.concat(neuves); }
  heures.forEach(function (h) { if (h[0] === q.code) log[h[3]] = { m: Number(h[5]), t: Number(h[7]) }; });
  if (cles.length || renomme) resume_(heures);
  return { ok: true, name: p[1], team: p[2] === "bleue" ? 1 : 0, teamT: Number(p[3]) || 0, log: log };
}

function resume_(heures) {
  var f = onglet_("Par semaine", T_SEM), tot = {};
  heures.forEach(function (h) {
    if (!Number(h[5])) return;
    var k = h[4] + "|" + h[0];
    if (!tot[k]) tot[k] = [h[4], h[1], h[2], 0, 0];
    tot[k][3] += Number(h[5]);
    tot[k][4] = Math.round((tot[k][4] + Number(h[6])) * 100) / 100;
  });
  var l = Object.keys(tot).map(function (k) { return tot[k]; });
  l.sort(function (a, b) { return a[0] === b[0] ? String(a[1]).localeCompare(String(b[1])) : (a[0] < b[0] ? 1 : -1); });
  var n = f.getLastRow();
  if (n > 1) f.getRange(2, 1, n - 1, T_SEM.length).clearContent();
  if (l.length) ecrire_(f, 2, l);
}

function onglet_(nom, titres) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), f = ss.getSheetByName(nom);
  if (!f) {
    f = ss.insertSheet(nom);
    f.getRange(1, 1, 1, titres.length).setValues([titres]).setFontWeight("bold");
    f.setFrozenRows(1);
  }
  return f;
}
function lignes_(f, larg) { var n = f.getLastRow(); return n > 1 ? f.getRange(2, 1, n - 1, larg).getValues() : []; }
// Les textes sont écrits en format texte, pour que Google ne transforme pas les dates.
function ecrire_(f, ligne, vals) {
  var manque = ligne + vals.length - 1 - f.getMaxRows();
  if (manque > 0) f.insertRowsAfter(f.getMaxRows(), manque);
  f.getRange(ligne, 1, vals.length, vals[0].length)
    .setNumberFormats(vals.map(function (v) { return v.map(function (c) { return typeof c === "string" ? "@" : "0.##"; }); }))
    .setValues(vals);
}
function propre_(s) { return typeof s === "string" ? s.replace(/[\u0000-\u001f]/g, " ").replace(/^[\s=+\-@']+/, "").trim().slice(0, 30) : ""; }
function centiemes_(m) { return Math.round(m / 60 * 100) / 100; }
function semaine_(d) {
  var a = d.split("-"), t = new Date(Date.UTC(+a[0], a[1] - 1, +a[2]));
  t.setUTCDate(t.getUTCDate() + 3 - (t.getUTCDay() + 6) % 7);
  var an = t.getUTCFullYear(), n = Math.floor((t - Date.UTC(an, 0, 1)) / 6048e5) + 1;
  return an + "-S" + (n < 10 ? "0" : "") + n;
}
