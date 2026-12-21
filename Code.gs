/**
 * AMM Registre – script de synchronisation Google Sheets
 * --------------------------------------------------------
 * À coller dans le Google Sheets « AMM Registre – Base de synchronisation »
 * (menu Extensions > Apps Script), puis à déployer en « Application Web ».
 *
 * Rôle : base commune et sauvegarde de l'application AMM Registre.
 *  - un onglet par base (REGISTRE_AMM, PRODUITS, QUERIES…) : 1 ligne = 1 enregistrement
 *  - ligne 1 = clés techniques (colonnes du classeur Excel d'origine), ligne 2 = libellés
 *  - onglet CONFIG : paramètres, listes et catalogue CTD de l'application
 *
 * SÉCURITÉ – deux clés, à remplacer par des codes secrets de votre choix (différents) :
 *  - CLE_ADMIN    : administrateur – consulte ET modifie (ajout, modification, suppression, import)
 *  - CLE_LECTURE  : autres utilisateurs – consultation uniquement ; toute modification est refusée ici
 * La clé saisie dans l'application (Import / export > Synchronisation) détermine le rôle de l'appareil.
 */
const CLE_ADMIN   = 'ADMIN-CHANGEZ-MOI';
const CLE_LECTURE = 'LECTURE-CHANGEZ-MOI';

const BASES = ['REGISTRE_AMM','WORKFLOW','CHECKLIST_DOCS','ECHANGES_AUTORITE','QUERIES','PAIEMENTS',
  'DECISIONS_AMM','VARIATIONS_RENOUV','ENGAGEMENTS','DEMANDEURS','LABORATOIRES','FABRICANTS',
  'PRODUITS','MANDATS','PAYS','LIENS_DEM_LABO','LIENS_PROD_FAB','JOURNAL'];

function doGet(e) { return traiter_(e && e.parameter ? e.parameter : {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return sortie_({ ok: false, erreur: 'Requête illisible' }); }
  return traiter_(p);
}

function traiter_(p) {
  const cle = String(p.key || '');
  const role = cle === CLE_ADMIN ? 'admin' : (cle === CLE_LECTURE ? 'lecteur' : '');
  if (!role) return sortie_({ ok: false, erreur: 'Clé de synchronisation invalide' });
  if (role !== 'admin' && p.action !== 'ping' && p.action !== 'pull')
    return sortie_({ ok: false, role: role, erreur: 'Accès en consultation : seul l’administrateur peut modifier la base' });
  const verrou = LockService.getScriptLock();
  verrou.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    switch (p.action) {
      case 'ping':
        return sortie_({ ok: true, role: role, nom: ss.getName(), maj: majGlobale_(), cleLecture: role === 'admin' ? CLE_LECTURE : undefined });
      case 'pull':
        return sortie_({ ok: true, role: role, cfg: lireConfig_(ss), data: lireTout_(ss), maj: majGlobale_() });
      case 'upsert':
        ecrireLignes_(ss, p.ent, p.keys, p.labels, [p.rec], false);
        return sortie_({ ok: true, maj: toucher_() });
      case 'delete':
        supprimer_(ss, p.ent, p.id);
        return sortie_({ ok: true, maj: toucher_() });
      case 'cfg':
        ecrireConfig_(ss, p.cfg);
        return sortie_({ ok: true, maj: toucher_() });
      case 'pushAll':
        if (p.cfg) ecrireConfig_(ss, p.cfg);
        (p.bases || []).forEach(function (b) { ecrireLignes_(ss, b.ent, b.keys, b.labels, b.rows, true); });
        return sortie_({ ok: true, maj: toucher_() });
      default:
        return sortie_({ ok: false, erreur: 'Action inconnue' });
    }
  } catch (err) {
    return sortie_({ ok: false, erreur: String(err && err.message || err) });
  } finally {
    verrou.releaseLock();
  }
}

function sortie_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function majGlobale_() { return PropertiesService.getScriptProperties().getProperty('maj') || ''; }
function toucher_() {
  const t = new Date().toISOString();
  PropertiesService.getScriptProperties().setProperty('maj', t);
  return t;
}

/* ---------- Onglets de données ---------- */
function feuille_(ss, ent, keys, labels) {
  if (BASES.indexOf(ent) < 0) throw new Error('Base inconnue : ' + ent);
  let sh = ss.getSheetByName(ent);
  if (!sh) {
    sh = ss.insertSheet(ent);
    sh.getRange(1, 1, 2, keys.length).setValues([keys, labels]);
    sh.setFrozenRows(2);
    sh.getRange(1, 1, 1, keys.length).setFontColor('#8a99a8').setFontSize(8);
    sh.getRange(2, 1, 1, keys.length).setFontWeight('bold').setBackground('#0a2540').setFontColor('#ffffff').setWrap(true);
    sh.hideRows(1);
    return sh;
  }
  // ajoute les colonnes manquantes (nouveaux champs de l'application)
  const enTete = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  keys.forEach(function (k, i) {
    if (enTete.indexOf(k) < 0) {
      const c = enTete.length + 1;
      sh.getRange(1, c).setValue(k);
      sh.getRange(2, c).setValue(labels[i]).setFontWeight('bold').setBackground('#0a2540').setFontColor('#ffffff');
      enTete.push(k);
    }
  });
  return sh;
}

function ecrireLignes_(ss, ent, keys, labels, rows, remplacer) {
  keys = keys.concat(['_maj']); labels = labels.concat(['Mise à jour (auto)']);
  const sh = feuille_(ss, ent, keys, labels);
  const enTete = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const nCol = enTete.length, t = new Date().toISOString();
  const versLigne = function (r) {
    return enTete.map(function (k) { return k === '_maj' ? t : (r[k] === undefined || r[k] === null ? '' : r[k]); });
  };
  if (remplacer) {
    if (sh.getLastRow() > 2) sh.getRange(3, 1, sh.getLastRow() - 2, sh.getMaxColumns()).clearContent();
    if (rows.length) {
      const rg = sh.getRange(3, 1, rows.length, nCol);
      rg.setNumberFormat('@');
      rg.setValues(rows.map(versLigne));
    }
    return;
  }
  const r = rows[0];
  const n = sh.getLastRow();
  let ligne = -1;
  if (n > 2) {
    const ids = sh.getRange(3, 1, n - 2, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(r.A)) { ligne = i + 3; break; }
  }
  if (ligne < 0) ligne = n + 1 < 3 ? 3 : n + 1;
  const rg = sh.getRange(ligne, 1, 1, nCol);
  rg.setNumberFormat('@');
  rg.setValues([versLigne(r)]);
}

function supprimer_(ss, ent, id) {
  const sh = ss.getSheetByName(ent);
  if (!sh || sh.getLastRow() < 3) return;
  const ids = sh.getRange(3, 1, sh.getLastRow() - 2, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 3);
}

function lireTout_(ss) {
  const data = {};
  BASES.forEach(function (ent) {
    const sh = ss.getSheetByName(ent);
    data[ent] = [];
    if (!sh || sh.getLastRow() < 3) return;
    const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    const keys = v[0].map(String);
    for (let i = 2; i < v.length; i++) {
      const rec = {};
      keys.forEach(function (k, j) {
        if (!k || k === '_maj') return;
        let x = v[i][j];
        if (x instanceof Date) x = Utilities.formatDate(x, 'UTC', 'yyyy-MM-dd');
        if (x !== '' && x !== null) {
          if (typeof x === 'string' && /^-?\d+(\.\d+)?$/.test(x) && k !== 'A' && x.length < 15) x = Number(x);
          rec[k] = x;
        }
      });
      if (rec.A) data[ent].push(rec);
    }
  });
  return data;
}

/* ---------- Configuration (paramètres, listes, catalogue) ---------- */
function ecrireConfig_(ss, cfg) {
  let sh = ss.getSheetByName('CONFIG');
  if (!sh) { sh = ss.insertSheet('CONFIG'); sh.getRange('A1:B1').setValues([['Configuration de l’application (ne pas modifier à la main)', 'Mise à jour']]).setFontWeight('bold'); }
  const txt = JSON.stringify(cfg || {});
  const morceaux = [];
  for (let i = 0; i < txt.length; i += 45000) morceaux.push([txt.slice(i, i + 45000)]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
  sh.getRange(2, 1, morceaux.length, 1).setNumberFormat('@').setValues(morceaux);
  sh.getRange('B2').setValue(new Date());
}

function lireConfig_(ss) {
  const sh = ss.getSheetByName('CONFIG');
  if (!sh || sh.getLastRow() < 2) return null;
  const txt = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }).join('');
  try { return JSON.parse(txt); } catch (e) { return null; }
}

/** À lancer une fois depuis l'éditeur (bouton Exécuter) pour autoriser le script. */
function autoriser() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  Logger.log('Autorisation OK – vous pouvez déployer l’application Web.');
}
