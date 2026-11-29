/**
 * Plantes mères — Amaltis
 * Script Google Apps Script autonome, appelé par l'écran hébergé sur GitHub Pages (doPost).
 *
 * Données : Google Sheet « Saisie boutures et végétation »
 *   Mères        : Numéro | Surnom | Lot | Cultivar | Date de création | Source de la date | Mère d'origine |
 *                  Emplacement | Statut | Date de destruction | Notes | Créée par | Créée le | Modifiée par | Modifiée le
 *   Destructions : ID | Date | Numéro | Lot | Cultivar | Poids (g) | Méthode | Raison | Témoin 1 | Témoin 2 |
 *                  RSDC complété | Saisi par | Saisi le | Statut | Annulé par | Annulé le | Motif d'annulation
 *   Destructions plants : ID | Date | Lot | Étape | Salle | Nombre de plants | Raison | Notes | Saisi par | Saisi le |
 *                  Statut | Annulé par | Annulé le | Motif d'annulation   (plants des lots de boutures, pas les mères ;
 *                  depuis mars 2025, Santé Canada n'exige que le nombre de plants détruits : ni poids ni témoins)
 *   Boutures     : (onglet existant, lu par registre_bv.py) + colonne I « ID »
 *   Végétation   : (onglet existant, lu par registre_bv.py) — tenu à jour automatiquement, une ligne par mère
 *   Lots         : Lot | Salle | Round | Cycle | Mise en 4 pouces | Transfert | Plants transférés | Notes |
 *                  Créé par | Créé le | Modifié par | Modifié le
 *                  (rattachement lot de boutures → salle de destination et round ; Cycle = ID du cycle dans le calendrier)
 *   Témoins      : Nom | Habilitation | Actif      (personnes habilitées à témoigner d'une destruction)
 *   Paramètres   : Clé | Valeur
 *   Journal      : Horodatage | Employé | Action | Objet | ID | Détails | Requête   (ajout seulement, jamais modifié)
 *
 * Envoi en arrière-plan : l'écran garde chaque action sur le téléphone avec un identifiant unique (Requête)
 * et la renvoie jusqu'à confirmation. Une Requête déjà inscrite au Journal n'est jamais rejouée (pas de doublon).
 * Les refus de contenu (donnée invalide) sont marqués « definitif » ; tout le reste est réessayé par l'écran.
 *
 * Connexion : mêmes noms et codes que le calendrier (onglet « Employés » du Sheet du calendrier).
 * Dates stockées en texte AAAA-MM-JJ.
 */

const SHEET_ID = '1nxHQQEp1_xw7AuD7OveNNnWZRjncxtjURGZElklWSCw';      // Saisie boutures et végétation
const EMP_SHEET_ID = '1Ur9Kd_wEPs-ERF8cXhqZFm292eFSiot5wp7wrU7zQGk';  // Calendrier de culture — Amaltis (Employés)
const TZ = 'America/Toronto';

const HEAD = {
  'Mères': ['Numéro', 'Surnom', 'Lot', 'Cultivar', 'Date de création', 'Source de la date', "Mère d'origine",
    'Emplacement', 'Statut', 'Date de destruction', 'Notes', 'Créée par', 'Créée le', 'Modifiée par', 'Modifiée le', "Lot d'origine"],
  'Destructions': ['ID', 'Date', 'Numéro', 'Lot', 'Cultivar', 'Poids (g)', 'Méthode', 'Raison', 'Témoin 1', 'Témoin 2',
    'RSDC complété', 'Saisi par', 'Saisi le', 'Statut', 'Annulé par', 'Annulé le', "Motif d'annulation"],
  'Boutures': ['Date de création', 'No. unique du plant mère', 'Nombre de boutures', 'Cultivar', 'Salle', 'No. de lot',
    'Responsable', 'Notes', 'ID'],
  'Végétation': ['Date de création', 'Date de destruction', 'No. unique du plant mère', 'Nombre de plants', 'Cultivar',
    'Responsable', 'Notes'],
  'Destructions plants': ['ID', 'Date', 'Lot', 'Étape', 'Salle', 'Nombre de plants', 'Raison', 'Notes', 'Saisi par', 'Saisi le',
    'Statut', 'Annulé par', 'Annulé le', "Motif d'annulation"],
  'Lots': ['Lot', 'Salle', 'Round', 'Cycle', 'Mise en 4 pouces', 'Transfert', 'Plants transférés', 'Notes',
    'Créé par', 'Créé le', 'Modifié par', 'Modifié le'],
  'Témoins': ['Nom', 'Habilitation', 'Actif'],
  'Paramètres': ['Clé', 'Valeur'],
  'Journal': ['Horodatage', 'Employé', 'Action', 'Objet', 'ID', 'Détails', 'Requête'],
};
// Index des colonnes de l'onglet Mères
const M = { num: 0, surnom: 1, lot: 2, cult: 3, crea: 4, src: 5, parent: 6, empl: 7, statut: 8, destr: 9, notes: 10,
  creePar: 11, creeLe: 12, modPar: 13, modLe: 14, lotOrig: 15 };

/* ====================== Installation (facultatif : les onglets existent déjà) ====================== */

function installer() {
  const ss = SS_();
  Object.keys(HEAD).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const n = HEAD[name].length;
    if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
    const h = sh.getRange(1, 1, 1, n).getDisplayValues()[0];
    HEAD[name].forEach((t, i) => { if (!h[i]) sh.getRange(1, i + 1).setValue(t).setFontWeight('bold'); });
    sh.setFrozenRows(1);
  });
}

/* ====================== Outils ====================== */

let ss_;
const sheets_ = {};
function SS_() { return ss_ || (ss_ = SpreadsheetApp.openById(SHEET_ID)); }
function sheet_(name) {
  const sh = sheets_[name] || (sheets_[name] = SS_().getSheetByName(name));
  if (!sh) throw new Error('Onglet « ' + name + ' » introuvable dans le Sheet.');
  return sh;
}
function rows_(name) {
  const sh = sheet_(name), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD[name].length).getDisplayValues()
    .map((r, i) => ({ r: r.map(v => String(v).trim()), row: i + 2 }))
    .filter(x => x.r.some(v => v !== ''));
}
const fmt_ = v => typeof v !== 'number' ? '@' : Number.isInteger(v) ? '0' : '0.0##';
function append_(name, values) {
  const sh = sheet_(name);
  const r = sh.getLastRow() + 1;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  const rng = sh.getRange(r, 1, 1, values.length);
  rng.setNumberFormats([values.map(fmt_)]);
  rng.setValues([values]);
  return r;
}
function setCells_(name, row, col0, values) {
  const rng = sheet_(name).getRange(row, col0 + 1, 1, values.length);
  rng.setNumberFormats([values.map(fmt_)]);
  rng.setValues([values]);
}
const yes_ = v => /^(oui|o|yes|y|1|vrai|true|x)$/i.test(String(v).trim());
const now_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
const today_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const id_ = () => Utilities.getUuid().replace(/-/g, '').slice(0, 10);
const txt_ = (v, max) => String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, max || 200);
function isDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) return false;
  const [y, m, d] = s.split('-').map(Number), x = new Date(Date.UTC(y, m - 1, d));
  return x.getUTCFullYear() === y && x.getUTCMonth() === m - 1 && x.getUTCDate() === d;
}
/** Date lue dans les 8 premiers chiffres du numéro complet (AAAAMMJJ…), sinon ''. */
function dateDuNumero_(num) {
  const m = /^(\d{4})(\d{2})(\d{2})\d{4}_/.exec(String(num));
  if (!m) return '';
  const s = m[1] + '-' + m[2] + '-' + m[3];
  return isDate_(s) && +m[1] >= 2015 && s <= today_() ? s : '';
}
/** Lot = suffixe après le dernier « _ » du numéro. */
const lotDuNumero_ = num => { const i = String(num).lastIndexOf('_'); return i > 0 ? String(num).slice(i + 1) : ''; };
const FORMAT_NUM_ = /^\d{12}_[0-9A-Za-z]+$/;
const normNum_ = s => txt_(s, 60).replace(/\s+/g, '').toUpperCase();

let req_ = '';  // identifiant de la requête en cours, inscrit au Journal avec l'action
function journal_(nom, action, objet, id, details) {
  append_('Journal', [now_().slice(0, 16), nom, action, objet, String(id || ''), txt_(details, 1000), req_]);
}
/** Refus définitif : la donnée est invalide, renvoyer la même action ne servira à rien. */
function refus_(m) { const e = new Error(m); e.definitif = true; return e; }
/** Requêtes déjà enregistrées (colonne Requête du Journal). */
function requetes_(n) {
  const sh = sheet_('Journal'), last = sh.getLastRow();
  if (last < 2) return [];
  const k = Math.min(last - 1, n || 100000);
  return sh.getRange(last - k + 1, 7, k, 1).getDisplayValues().map(r => String(r[0]).trim()).filter(Boolean);
}
/**
 * Action enregistrée une seule fois par identifiant de requête, même renvoyée plusieurs fois
 * (réseau lent, app fermée puis rouverte). Une requête déjà inscrite au Journal renvoie { deja: true }.
 */
function action_(requestId, fn) {
  const rid = txt_(requestId, 60);
  return unique_(rid, () => withLock_(() => {
    if (rid && requetes_().indexOf(rid) >= 0) return { deja: true };
    req_ = rid;
    try { return fn(); } finally { req_ = ''; }
  }));
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
/** Un même envoi (requestId) relancé après une coupure réseau n'est enregistré qu'une fois. */
function unique_(requestId, fn) {
  const c = CacheService.getScriptCache(), k = requestId ? 'req|' + txt_(requestId, 60) : null;
  if (k) { const hit = c.get(k); if (hit) return JSON.parse(hit); }
  const res = fn();
  if (k) try { c.put(k, JSON.stringify(res == null ? null : res), 3600); } catch (e) {}
  return res;
}

/* ====================== Connexion (Employés du calendrier) ====================== */

function employes_() {
  const c = CacheService.getScriptCache(), hit = c.get('emp');
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(EMP_SHEET_ID).getSheetByName('Employés');
  const n = sh.getLastRow() - 1;
  const v = n < 1 ? [] : sh.getRange(2, 1, n, 4).getDisplayValues()
    .filter(r => String(r[0]).trim() && yes_(r[3]))
    .map(r => ({ nom: String(r[0]).trim(), code: String(r[1]).trim(), role: String(r[2]).trim().toLowerCase() === 'admin' ? 'admin' : 'opérateur' }));
  try { c.put('emp', JSON.stringify(v), 60); } catch (e) {}
  return v;
}
const ESSAIS_MAX_ = 5, BLOCAGE_S_ = 900;  // 5 codes erronés pour un même nom → connexion suspendue 15 minutes
function auth_(nom, code) {
  const cache = CacheService.getScriptCache();
  const cle = 'echecs_' + String(nom || '').trim().toLowerCase().replace(/[^a-z0-9àâäçéèêëîïôöùûüÿ]/g, '_').slice(0, 60);
  const echecs = parseInt(cache.get(cle) || '0', 10);
  if (echecs >= ESSAIS_MAX_) throw new Error("Trop d'essais. Réessayez dans 15 minutes.");
  const e = employes_().find(x => x.nom === String(nom || '').trim() && x.code === String(code || '').trim());
  if (!e) { cache.put(cle, String(echecs + 1), BLOCAGE_S_); throw new Error('Nom ou code invalide.'); }
  if (echecs) cache.remove(cle);
  return { nom: e.nom, role: e.role };
}
function admin_(nom, code) {
  const u = auth_(nom, code);
  if (u.role !== 'admin') throw refus_('Action réservée à un administrateur.');
  return u;
}

/* ====================== Lecture ====================== */

function listerNoms() { return employes_().map(e => e.nom); }

function mereDto_(x) {
  const r = x.r;
  return { numero: r[M.num], surnom: r[M.surnom], lot: r[M.lot], cultivar: r[M.cult], creation: r[M.crea],
    source: r[M.src], parent: r[M.parent], emplacement: r[M.empl], statut: r[M.statut] || 'active',
    destruction: r[M.destr], notes: r[M.notes], creePar: r[M.creePar], creeLe: r[M.creeLe],
    modPar: r[M.modPar], modLe: r[M.modLe], lotOrigine: r[M.lotOrig] || '' };
}
function boutureDto_(x) {
  const r = x.r;
  return { id: r[8], date: normDate_(r[0]), numero: r[1], nb: r[2], cultivar: r[3], salle: r[4], lot: r[5], par: r[6], notes: r[7] };
}
function destructionDto_(x) {
  const r = x.r;
  return { id: r[0], date: r[1], numero: r[2], lot: r[3], cultivar: r[4], poids: r[5], methode: r[6], raison: r[7],
    temoin1: r[8], temoin2: r[9], rsdc: r[10], par: r[11], le: r[12], statut: r[13] || 'valide',
    annulePar: r[14], annuleLe: r[15], motif: r[16] };
}
/** Les anciennes saisies de Boutures sont parfois en JJ/MM/AAAA. */
function normDate_(s) {
  s = String(s || '').trim();
  let m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s;
}
function destructionPlantsDto_(x) {
  const r = x.r;
  return { id: r[0], date: r[1], lot: r[2], etape: r[3], salle: r[4], nombre: r[5], raison: r[6], notes: r[7],
    par: r[8], le: r[9], statut: r[10] || 'valide', annulePar: r[11], annuleLe: r[12], motif: r[13] };
}
function parametres_() {
  const p = {};
  rows_('Paramètres').forEach(x => { if (x.r[0]) p[x.r[0]] = x.r[1]; });
  const liste = s => String(s || '').split(/[,;\n]/).map(t => t.trim()).filter(Boolean);
  return {
    methodes: liste(p['Méthodes de destruction']),
    salles: liste(p['Salles de destination']).length ? liste(p['Salles de destination']) : ['Salle 3', 'Salle 4', 'Salle 5', 'Salle 6', 'Salle 7'],
  };
}

function charger(nom, code) {
  const u = auth_(nom, code);
  const p = parametres_();
  return {
    moi: u.nom, role: u.role, today: today_(),
    meres: rows_('Mères').filter(x => x.r[M.num]).map(mereDto_),
    boutures: rows_('Boutures').map(boutureDto_),   // tout l'historique : la traçabilité d'un lot ancien doit rester complète
    destructions: rows_('Destructions').map(destructionDto_),
    destructionsPlants: rows_('Destructions plants').map(destructionPlantsDto_),
    lots: rows_('Lots').map(lotDto_),
    cycles: cycles_(),
    temoins: rows_('Témoins').filter(x => x.r[0] && (x.r[2] === '' || yes_(x.r[2]))).map(x => ({ nom: x.r[0], habilitation: x.r[1] })),
    employes: employes_().map(e => e.nom),
    methodes: p.methodes, salles: p.salles,
    requetes: requetes_(3000),
  };
}

function journal(nom, code, n) {
  admin_(nom, code);
  const all = rows_('Journal');
  return all.slice(-Math.min(+n || 300, 2000)).reverse()
    .map(x => ({ quand: x.r[0], qui: x.r[1], action: x.r[2], objet: x.r[3], id: x.r[4], details: x.r[5] }));
}

/* ====================== Mères ====================== */

function trouverMere_(numero) {
  const n = normNum_(numero);
  return rows_('Mères').find(x => normNum_(x.r[M.num]) === n) || null;
}

/**
 * Création d'une mère. m = { numero, surnom, lot, cultivar, creation, parent, emplacement, notes, formatLibre }
 */
function creerMere(nom, code, m, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    m = m || {};
    const numero = normNum_(m.numero);
    if (!numero) throw refus_('Le numéro unique est obligatoire.');
    if (!FORMAT_NUM_.test(numero) && !m.formatLibre)
      throw refus_('Le numéro doit être au format complet (12 chiffres, « _ », lot), par exemple 202411020026_036BG.');
    if (trouverMere_(numero)) throw refus_('Ce numéro existe déjà : ' + numero + '.');
    const cultivar = txt_(m.cultivar, 60);
    if (!cultivar) throw refus_('Le cultivar est obligatoire.');
    let creation = txt_(m.creation, 10), source = 'saisie';
    if (!creation) { creation = dateDuNumero_(numero); source = creation ? 'numéro' : 'inconnue'; }
    else if (!isDate_(creation)) throw refus_('Date de création invalide.');
    else if (creation > today_()) throw refus_('La date de création ne peut pas être dans le futur.');
    const lot = txt_(m.lot, 30).toUpperCase() || lotDuNumero_(numero);
    const parent = m.parent ? normNum_(m.parent) : '';
    // Bouture d'un lot gardée pour refaire une mère : le lot compte un plant de moins au transfert
    let lotOrig = '';
    if (m.lotOrigine) {
      const k = normLot_(m.lotOrigine), prises = rows_('Boutures').filter(x => normLot_(x.r[5]) === k);
      if (!prises.length) throw refus_("Lot d'origine inconnu : " + txt_(m.lotOrigine, 40) + '.');
      lotOrig = prises[0].r[5];
      if (prises[0].r[3] && prises.every(x => x.r[3].toLowerCase() !== cultivar.toLowerCase())) throw refus_("Le cultivar ne correspond pas au lot d'origine (" + prises[0].r[3] + ').');
    }
    const row = [numero, txt_(m.surnom, 30), lot, cultivar, creation, source, parent, txt_(m.emplacement, 60),
      'active', '', txt_(m.notes, 500), u.nom, now_(), '', '', lotOrig];
    append_('Mères', row);
    // Registre de végétation : une ligne par mère (date de création ; destruction remplie plus tard)
    append_('Végétation', [creation, '', numero, 1, cultivar, u.nom, txt_(m.notes, 200)]);
    journal_(u.nom, 'création', 'mère', numero,
      [m.surnom && 'surnom ' + txt_(m.surnom, 30), 'lot ' + lot, cultivar, 'créée ' + (creation || 'date inconnue'),
        parent && 'origine ' + parent, lotOrig && 'bouture du lot ' + lotOrig, m.formatLibre && 'format non standard'].filter(Boolean).join(' · '));
    return mereDto_({ r: row });
  });
}

/** Numéro provisoire d'une mère issue d'une bouture pour la salle 2 : le même côté écran et côté serveur. */
function provNum_(date, requestId, k) {
  if (!requestId) requestId = req_ || id_();
  return 'PROV-' + String(date).replace(/-/g, '') + '-' + String(requestId || 'X').replace(/[^0-9A-Za-z]/g, '').slice(-4).toUpperCase() + '-' + k;
}

/** Remplace un numéro provisoire par le numéro définitif, partout où il apparaît. */
function renumeroterMere(nom, code, ancien, nouveau, requestId, formatLibre) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    const a = normNum_(ancien), n = normNum_(nouveau);
    const x = trouverMere_(a);
    if (!x) throw refus_('Mère introuvable : ' + txt_(ancien, 60) + '.');
    if (!/^PROV-/.test(a)) throw refus_('Seul un numéro provisoire peut être remplacé.');
    if (!n) throw refus_('Le numéro est obligatoire.');
    if (!FORMAT_NUM_.test(n) && !formatLibre) throw refus_('Le numéro doit être au format complet (12 chiffres, « _ », lot), par exemple 202411020026_036BG.');
    if (trouverMere_(n)) throw refus_('Ce numéro existe déjà : ' + n + '.');
    const notes = String(x.r[M.notes] || '').replace(/Numéro provisoire : en attente du numéro (définitif|de Marc)\.?\s*/, '').trim();
    setCells_('Mères', x.row, M.num, [n]);
    setCells_('Mères', x.row, M.lot, [lotDuNumero_(n)]);
    setCells_('Mères', x.row, M.notes, [notes]);
    setCells_('Mères', x.row, M.modPar, [u.nom, now_()]);
    const remplacer = (onglet, col) => rows_(onglet).forEach(y => { if (normNum_(y.r[col]) === a) setCells_(onglet, y.row, col, [n]); });
    remplacer('Mères', M.parent); remplacer('Boutures', 1); remplacer('Destructions', 2); remplacer('Végétation', 2);
    journal_(u.nom, 'modification', 'mère', n, 'numéro : ' + a + ' → ' + n);
    return mereDto_({ r: rows_('Mères').find(y => normNum_(y.r[M.num]) === n).r });
  });
}

/** Modification d'une fiche. Tout employé : surnom, emplacement, notes, date de création si inconnue. Admin : tout sauf le numéro et le statut. */
function modifierMere(nom, code, numero, champs, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    const x = trouverMere_(numero);
    if (!x) throw refus_('Mère introuvable.');
    const avant = x.r.slice(), apres = x.r.slice();
    champs = champs || {};
    const set = (k, i, max) => { if (Object.prototype.hasOwnProperty.call(champs, k)) apres[i] = txt_(champs[k], max); };
    set('surnom', M.surnom, 30); set('emplacement', M.empl, 60); set('notes', M.notes, 500);
    const dateInconnue = !avant[M.crea];
    if (Object.prototype.hasOwnProperty.call(champs, 'creation') && (u.role === 'admin' || dateInconnue)) {
      const d = txt_(champs.creation, 10);
      if (d && !isDate_(d)) throw refus_('Date de création invalide.');
      if (d > today_()) throw refus_('La date de création ne peut pas être dans le futur.');
      if (d !== avant[M.crea]) { apres[M.crea] = d; apres[M.src] = d ? 'saisie' : 'inconnue'; }
    }
    if (u.role === 'admin') {
      set('cultivar', M.cult, 60); set('lot', M.lot, 30); set('parent', M.parent, 60);
      if (!apres[M.cult]) throw refus_('Le cultivar est obligatoire.');
    }
    const libelles = { [M.surnom]: 'surnom', [M.empl]: 'emplacement', [M.notes]: 'notes', [M.crea]: 'création',
      [M.cult]: 'cultivar', [M.lot]: 'lot', [M.parent]: 'origine' };
    const diff = Object.keys(libelles).map(Number).filter(i => apres[i] !== avant[i])
      .map(i => libelles[i] + ' : ' + (avant[i] || '∅') + ' → ' + (apres[i] || '∅'));
    if (!diff.length) return mereDto_(x);
    apres[M.modPar] = u.nom; apres[M.modLe] = now_();
    setCells_('Mères', x.row, 0, apres);
    // Végétation : on reporte la date de création et le cultivar sur la ligne de la mère
    const v = rows_('Végétation').find(y => normNum_(y.r[2]) === normNum_(apres[M.num]));
    if (v) { setCells_('Végétation', v.row, 0, [apres[M.crea]]); setCells_('Végétation', v.row, 4, [apres[M.cult]]); }
    journal_(u.nom, 'modification', 'mère', apres[M.num], diff.join(' · '));
    return mereDto_({ r: apres });
  });
}

/** Renomme un cultivar sur toutes les mères qui le portent (admin), et dans le registre de végétation. */
function renommerCultivar(nom, code, ancien, nouveau, requestId) {
  const u = admin_(nom, code);
  return action_(requestId, () => {
    ancien = txt_(ancien, 60); nouveau = txt_(nouveau, 60);
    if (!ancien) throw refus_('Cultivar à renommer manquant.');
    if (!nouveau) throw refus_('Indiquez le nouveau nom du cultivar.');
    if (ancien === nouveau) return { n: 0 };
    const meres = rows_('Mères').filter(x => x.r[M.cult] === ancien);
    if (!meres.length) return { n: 0 };   // déjà renommé (renvoi) : rien à faire
    const nums = {};
    meres.forEach(x => {
      setCells_('Mères', x.row, M.cult, [nouveau]);
      setCells_('Mères', x.row, M.modPar, [u.nom, now_()]);
      nums[normNum_(x.r[M.num])] = 1;
    });
    rows_('Végétation').forEach(y => { if (nums[normNum_(y.r[2])] && y.r[4] === ancien) setCells_('Végétation', y.row, 4, [nouveau]); });
    journal_(u.nom, 'renommage', 'cultivar', ancien, ancien + ' → ' + nouveau + ' · ' + meres.length + ' mère' + (meres.length > 1 ? 's' : ''));
    return { n: meres.length };
  });
}

/* ====================== Prises de boutures ====================== */

/**
 * p = { date, salle, lot, notes, lignes: [{ numero, nb }] } — une ligne par mère dans l'onglet Boutures.
 */
function prendreBoutures(nom, code, p, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    p = p || {};
    const date = txt_(p.date, 10);
    if (!isDate_(date)) throw refus_('Date invalide.');
    if (date > today_()) throw refus_('La date ne peut pas être dans le futur.');
    if (!txt_(p.salle, 30)) throw refus_('Choisissez la salle de destination.');
    const salle = salleDest_(p.salle), lot = normLot_(p.lot);
    if (!lot) throw refus_('Le numéro de lot est obligatoire.');
    // le lot vient de la liste « Lots » ou est construit à partir de la salle (SnRm, ou S2-AAAAMMJJ pour la salle 2)
    const lotEx = rows_('Lots').find(x => normLot_(x.r[0]) === lot);
    const sn = salle.slice(-1);
    if (lotEx) { if (normSalle_(lotEx.r[1]) !== salle) throw refus_('Le lot ' + lot + ' est rattaché à ' + normSalle_(lotEx.r[1]) + ', pas à ' + salle + '.'); }
    else if (!(sn === '2' ? new RegExp('^S2-\\d{8}$') : new RegExp('^S' + sn + 'R\\d+$')).test(lot))
      throw refus_('Numéro de lot invalide pour ' + salle + ' : ' + lot + (sn === '2' ? ' (attendu S2-AAAAMMJJ).' : ' (attendu S' + sn + 'R suivi du numéro de round).'));
    const lignes = (p.lignes || []).map(l => ({ numero: normNum_(l.numero), nb: Math.round(+l.nb) })).filter(l => l.numero && l.nb > 0);
    if (!lignes.length) throw refus_('Indiquez au moins une mère et un nombre de boutures.');
    const meres = rows_('Mères');
    const vus = {};
    const out = lignes.map(l => {
      if (vus[l.numero]) throw refus_('Mère inscrite deux fois : ' + l.numero + '.');
      vus[l.numero] = 1;
      if (l.nb > 5000) throw refus_('Nombre de boutures invraisemblable pour ' + l.numero + '.');
      const x = meres.find(y => normNum_(y.r[M.num]) === l.numero);
      if (!x) throw refus_('Mère inconnue : ' + l.numero + '.');
      if ((x.r[M.statut] || 'active') !== 'active') throw refus_('Mère détruite : ' + l.numero + '.');
      if (x.r[M.crea] && x.r[M.crea] > date) throw refus_('La mère ' + l.numero + " n'existait pas encore à cette date.");
      return { x, nb: l.nb };
    });
    const res = out.map(o => {
      const id = id_();
      append_('Boutures', [date, o.x.r[M.num], o.nb, o.x.r[M.cult], salle, lot, u.nom, txt_(p.notes, 200), id]);
      return { id, date, numero: o.x.r[M.num], nb: String(o.nb), cultivar: o.x.r[M.cult], salle, lot, par: u.nom, notes: txt_(p.notes, 200) };
    });
    const total = res.reduce((s, b) => s + +b.nb, 0);
    journal_(u.nom, 'création', 'boutures', lot, date + ' · ' + salle + ' · ' + total + ' boutures · ' +
      res.map(b => b.numero + ' ×' + b.nb).join(', '));
    // Rattachement du lot à la salle et au round de destination (s'il n'existe pas encore)
    // La prise est déjà enregistrée : un rattachement refusé ne doit pas la faire paraître en échec.
    if (!lotEx) {   // tout lot figure dans l'onglet « Lots », même sans round (salle 2)
      try { lierLot_(u, { lot, salle, round: p.round || '', cycle: p.cycle || '' }); }
      catch (e) { journal_(u.nom, 'rattachement refusé', 'lot', lot, String(e && e.message || e) + ' · à rattacher depuis l\'onglet Boutures'); }
    }
    // Salle 2 : chaque bouture devient tout de suite une mère, avec un numéro provisoire (le numéro définitif s'inscrit plus tard)
    if (normSalle_(salle) === 'Salle 2') {
      let k = 0;
      out.forEach(o => { for (let i = 0; i < o.nb; i++) {
        const num = provNum_(date, requestId, ++k);
        if (trouverMere_(num)) continue;
        append_('Mères', [num, o.x.r[M.surnom], '', o.x.r[M.cult], date, 'saisie', o.x.r[M.num], 'Salle 2', 'active', '',
          'Numéro provisoire : en attente du numéro définitif', u.nom, now_(), '', '', lot]);
        append_('Végétation', [date, '', num, 1, o.x.r[M.cult], u.nom, 'numéro provisoire']);
      } });
      if (k) journal_(u.nom, 'création', 'mère', lot, k + ' mère' + (k > 1 ? 's' : '') + ' à numéro provisoire (boutures pour la salle 2)');
    }
    salle1_(lot, u.nom, ['boutures']);
    return res;
  });
}

/** Suppression d'une ligne de boutures saisie par erreur (admin). L'ancienne valeur reste au journal. */
function supprimerBouture(nom, code, id, motif, requestId) {
  const u = admin_(nom, code);
  return action_(requestId, () => {
    if (!txt_(motif)) throw refus_('Indiquez le motif de la suppression.');
    const x = rows_('Boutures').find(y => y.r[8] && y.r[8] === String(id));
    if (!x) throw refus_('Ligne introuvable.');
    sheet_('Boutures').deleteRow(x.row);
    journal_(u.nom, 'suppression', 'boutures', id,
      'Motif : ' + txt_(motif) + ' · ligne supprimée : ' + x.r.slice(0, 8).join(' | '));
    // Prise pour la salle 2 : les mères à numéro provisoire qu'elle avait créées sont annulées (pas détruites : elles n'ont jamais existé)
    if (normSalle_(x.r[4]) === 'Salle 2') {
      let reste = Math.round(+x.r[2]) || 0, n = 0;
      rows_('Mères').forEach(m => { if (reste <= 0) return;
        if (/^PROV-/.test(normNum_(m.r[M.num])) && (m.r[M.statut] || 'active') === 'active' && normNum_(m.r[M.parent]) === normNum_(x.r[1])
          && normLot_(m.r[M.lotOrig]) === normLot_(x.r[5]) && m.r[M.crea] === x.r[0]) {
          setCells_('Mères', m.row, M.statut, ['annulée']);
          setCells_('Mères', m.row, M.notes, [(m.r[M.notes] ? m.r[M.notes] + ' · ' : '') + 'annulée : prise de boutures supprimée']);
          setCells_('Mères', m.row, M.modPar, [u.nom, now_()]);
          rows_('Végétation').forEach(v => { if (normNum_(v.r[2]) === normNum_(m.r[M.num])) { setCells_('Végétation', v.row, 3, [0]); setCells_('Végétation', v.row, 6, ['annulée : prise de boutures supprimée']); } });
          reste--; n++;
        } });
      if (n) journal_(u.nom, 'annulation', 'mère', x.r[5], n + ' mère' + (n > 1 ? 's' : '') + ' à numéro provisoire annulée' + (n > 1 ? 's' : '') + ' avec la prise');
    }
    salle1_(x.r[5], u.nom, ['boutures']);
    return true;
  });
}

/* ====================== Destructions ====================== */

/**
 * d = { numero, date, poids, methode, raison, temoin1, temoin2, rsdc }
 * Registre officiel : poids net, méthode, deux témoins habilités.
 */
function detruire(nom, code, d, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    d = d || {};
    const x = trouverMere_(d.numero);
    if (!x) throw refus_('Mère introuvable.');
    if ((x.r[M.statut] || 'active') !== 'active') throw refus_('Cette mère est déjà détruite.');
    const date = txt_(d.date, 10);
    if (!isDate_(date)) throw refus_('Date invalide.');
    if (date > today_()) throw refus_('La date ne peut pas être dans le futur.');
    if (x.r[M.crea] && date < x.r[M.crea]) throw refus_('La date de destruction précède la date de création.');
    // poids facultatif : pour des plants entiers, le règlement demande le nombre de plants (un par destruction), pas le poids
    const vide = d.poids === '' || d.poids == null;
    const poids = vide ? '' : parseFloat(String(d.poids).replace(',', '.'));
    if (!vide && (!(poids > 0) || poids > 100000)) throw refus_('Le poids net doit être un nombre de grammes supérieur à 0, ou laissé vide.');
    const methode = txt_(d.methode, 100), raison = txt_(d.raison, 300);
    if (!methode) throw refus_('Indiquez la méthode de destruction.');
    if (!raison) throw refus_('Indiquez la raison de la destruction.');
    const t1 = txt_(d.temoin1, 60), t2 = txt_(d.temoin2, 60);
    const habilites = rows_('Témoins').filter(y => y.r[0] && (y.r[2] === '' || yes_(y.r[2]))).map(y => y.r[0]);
    if (!habilites.length) throw refus_("Aucun témoin habilité n'est inscrit. Demandez à un administrateur de remplir l'onglet « Témoins ».");
    if (!t1 || !t2) throw refus_('Deux témoins habilités sont obligatoires.');
    if (t1 === t2) throw refus_('Les deux témoins doivent être des personnes différentes.');
    [t1, t2].forEach(t => { if (habilites.indexOf(t) < 0) throw refus_(t + " n'est pas inscrit comme témoin habilité."); });
    const id = id_();
    const row = [id, date, x.r[M.num], x.r[M.lot], x.r[M.cult], poids, methode, raison, t1, t2, '',
      u.nom, now_(), 'valide', '', '', ''];
    append_('Destructions', row);
    setCells_('Mères', x.row, M.statut, ['détruite', date]);
    setCells_('Mères', x.row, M.modPar, [u.nom, now_()]);
    const v = rows_('Végétation').find(y => normNum_(y.r[2]) === normNum_(x.r[M.num]) && !y.r[1]);
    if (v) setCells_('Végétation', v.row, 1, [date]);
    journal_(u.nom, 'destruction', 'mère', x.r[M.num],
      date + (poids !== '' ? ' · ' + poids + ' g' : '') + ' · ' + methode + ' · ' + raison + ' · témoins ' + t1 + ', ' + t2 + ' · ID ' + id);
    return { destruction: destructionDto_({ r: row.map(String) }), mere: Object.assign(mereDto_(x), { statut: 'détruite', destruction: date }) };
  });
}

/** Indique après coup que la destruction a été inscrite au RSDC. */
function marquerRsdc(nom, code, id, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    const x = rows_('Destructions').find(y => y.r[0] === String(id));
    if (!x) throw refus_('Destruction introuvable.');
    if (x.r[10] === 'oui') return true;
    setCells_('Destructions', x.row, 10, ['oui']);
    journal_(u.nom, 'RSDC complété', 'destruction', id, x.r[2]);
    return true;
  });
}

/** Annulation d'une destruction saisie par erreur (admin) : la mère redevient active. */
function annulerDestruction(nom, code, id, motif, requestId) {
  const u = admin_(nom, code);
  return action_(requestId, () => {
    if (!txt_(motif)) throw refus_("Indiquez le motif de l'annulation.");
    const x = rows_('Destructions').find(y => y.r[0] === String(id));
    if (!x) throw refus_('Destruction introuvable.');
    if (x.r[13] === 'annulée') return true;
    setCells_('Destructions', x.row, 13, ['annulée', u.nom, now_(), txt_(motif, 300)]);
    const m = trouverMere_(x.r[2]);
    if (m) {
      setCells_('Mères', m.row, M.statut, ['active', '']);
      setCells_('Mères', m.row, M.modPar, [u.nom, now_()]);
      const v = rows_('Végétation').find(y => normNum_(y.r[2]) === normNum_(x.r[2]) && y.r[1] === x.r[1]);
      if (v) setCells_('Végétation', v.row, 1, ['']);
    }
    journal_(u.nom, 'annulation', 'destruction', id, x.r[2] + ' · détruite le ' + x.r[1] + ' · motif : ' + txt_(motif, 300));
    return true;
  });
}

/* ====================== Lots : rattachement salle 1 → salle de destination ====================== */

/** « salle # 4 », « Salle 4 », « S4 » → « Salle 4 » */
// Salles : liste fixe, valeur enregistrée exactement « Salle N » (N de 1 à 7). La salle 1 n'est jamais une destination.
const SALLES_ = ['Salle 1', 'Salle 2', 'Salle 3', 'Salle 4', 'Salle 5', 'Salle 6', 'Salle 7'];
function salleDest_(s) {
  const n = normSalle_(s);
  if (SALLES_.indexOf(n) < 1) throw refus_('Salle de destination invalide : choisissez une salle de 2 à 7.');
  return n;
}
function normSalle_(s) { const m = /(\d+)/.exec(String(s || '')); return m ? 'Salle ' + (+m[1]) : txt_(s, 30); }
function lotDto_(x) {
  const r = x.r;
  return { lot: r[0], salle: r[1], round: r[2], cycle: r[3], date4po: r[4], transfert: r[5], transferes: r[6], notes: r[7],
    creePar: r[8], creeLe: r[9], modPar: r[10], modLe: r[11] };
}
/** Rounds des grandes salles, lus dans l'onglet Cycles du calendrier (lecture seule). */
function cycles_() {
  const c = CacheService.getScriptCache(), hit = c.get('cycles');
  if (hit) return JSON.parse(hit);
  let v = [];
  try {
    const sh = SpreadsheetApp.openById(EMP_SHEET_ID).getSheetByName('Cycles');
    const n = sh ? sh.getLastRow() - 1 : 0;
    if (n > 0) v = sh.getRange(2, 1, n, 15).getDisplayValues()
      .map(r => r.map(x => String(x).trim()))
      .filter(r => r[0] && /^Salle [2-9]$/.test(normSalle_(r[1])) && r[13] !== 'lot' && r[7] !== 'annulé')
      .map(r => ({ id: r[0], salle: normSalle_(r[1]), round: r[14], debut: r[3], floraison: r[4], recolte: r[5], fin: r[6] }));
  } catch (e) { v = []; }   // le calendrier est indisponible : on travaille sans la liste des rounds
  try { c.put('cycles', JSON.stringify(v), 300); } catch (e) {}
  return v;
}
/**
 * Crée ou met à jour le rattachement d'un lot. l = { lot, salle, round, cycle, date4po, transfert, transferes, notes }
 * Seuls les champs présents dans l sont modifiés.
 */
function lierLot_(u, l) {
  l = l || {};
  const lotN = normLot_(l.lot);
  const bout = rows_('Boutures').filter(x => normLot_(x.r[5]) === lotN);
  if (!lotN || !bout.length) throw refus_('Lot inconnu dans les boutures : ' + txt_(l.lot, 40) + '.');
  const lot = lotN;
  const premiere = bout.map(x => normDate_(x.r[0])).filter(isDate_).sort()[0] || '';
  const ex = rows_('Lots').find(x => normLot_(x.r[0]) === lotN);
  const avant = ex ? ex.r.slice() : [lot, normSalle_(bout[0].r[4]), '', '', '', '', '', '', u.nom, now_(), '', ''];
  avant.length = 12; for (let i = 0; i < 12; i++) if (avant[i] == null) avant[i] = '';
  const apres = avant.slice(); apres[0] = lot;
  const has = k => Object.prototype.hasOwnProperty.call(l, k);
  if (has('salle')) apres[1] = l.salle ? salleDest_(l.salle) : '';
  if (has('round')) apres[2] = txt_(l.round, 30);
  if (has('cycle')) apres[3] = txt_(l.cycle, 20);
  if (has('date4po')) apres[4] = txt_(l.date4po, 10);
  if (has('transfert')) apres[5] = txt_(l.transfert, 10);
  if (has('transferes')) apres[6] = String(l.transferes === '' || l.transferes == null ? '' : l.transferes).trim();
  if (has('notes')) apres[7] = txt_(l.notes, 300);
  if (!apres[1]) throw refus_('Choisissez la salle de destination.');
  [[4, 'mise en 4 pouces'], [5, 'transfert']].forEach(([i, nomD]) => {
    if (!apres[i]) return;
    if (!isDate_(apres[i])) throw refus_('Date de ' + nomD + ' invalide.');
    if (apres[i] > today_()) throw refus_('La date de ' + nomD + ' ne peut pas être dans le futur.');
    if (premiere && apres[i] < premiere) throw refus_('La date de ' + nomD + ' précède la prise de boutures du lot (' + premiere + ').');
  });
  if (apres[4] && apres[5] && apres[5] < apres[4]) throw refus_('Le transfert ne peut pas précéder la mise en 4 pouces.');
  if (apres[5] && apres[6] === '') throw refus_('Indiquez le nombre de plants transférés.');
  if (apres[6] !== '') {
    const n = Number(apres[6]);
    if (!Number.isInteger(n) || n < 0) throw refus_('Le nombre de plants transférés doit être un entier positif.');
    const preleves = bout.reduce((s, x) => s + (parseFloat(String(x.r[2]).replace(',', '.')) || 0), 0);
    if (n > preleves) throw refus_('Plus de plants transférés (' + n + ') que de boutures prélevées (' + preleves + ').');
  }
  if (apres[3]) {
    const c = cycles_().find(y => y.id === apres[3]);
    if (c && c.salle !== apres[1]) throw refus_('Ce round appartient à ' + c.salle + ', pas à ' + apres[1] + '.');
    if (c && !apres[2]) apres[2] = c.round;
  }
  const libelles = { 1: 'salle', 2: 'round', 3: 'cycle', 4: 'mise en 4 po', 5: 'transfert', 6: 'transférés', 7: 'notes' };
  const diff = Object.keys(libelles).map(Number).filter(i => apres[i] !== avant[i] || !ex)
    .filter(i => apres[i] !== '' || avant[i] !== '')
    .map(i => libelles[i] + ' : ' + (ex ? (avant[i] || '∅') + ' → ' : '') + (apres[i] || '∅'));
  if (ex && !diff.length) return lotDto_({ r: apres });
  if (ex) { apres[10] = u.nom; apres[11] = now_(); setCells_('Lots', ex.row, 0, apres); }
  else append_('Lots', apres);
  journal_(u.nom, ex ? 'modification' : 'rattachement', 'lot', lot, diff.join(' · '));
  if (ex && (apres[1] !== avant[1] || apres[2] !== avant[2] || apres[4] !== avant[4] || apres[5] !== avant[5])) salle1_(lot, u.nom, ['4po', 'transfert']);
  return lotDto_({ r: apres });
}
/* ====================== Registre de culture — Salle 1 (onglet Journal) ====================== */

const S1_SHEET_ID = '1cwyWBHHihv-IgZ2sBJxmp9Uiqk5y524fZyGTibEJJfk';   // Régistre de culture – Salle 1
const S1_EVTS_ = [
  { cle: 'boutures', stade: 'Boutures', re: /^Prise des boutures/i },
  { cle: '4po', stade: '4 pouces', re: /^Entrée en 4 pouces/i },
  { cle: 'transfert', stade: '4 pouces', re: /^Fin des 4 pouces/i }];
/**
 * Aligne les lignes d'étape du lot dans le Journal de la salle 1 sur l'état de l'app :
 * une ligne par événement (prise de boutures, entrée en 4 pouces, transfert), jamais de doublon.
 * Les lignes saisies à la main (colonne « Fait par » vide) comptent pour le dédoublonnage mais ne sont jamais modifiées.
 * Une étape retirée dans l'app retire la ligne que l'app avait écrite. cles : événements à aligner (ceux que la saisie touche).
 */
function syncSalle1_(lot, nom, cles) {
  const lotN = normLot_(lot);
  if (!lotN) return;
  const bout = rows_('Boutures').filter(x => normLot_(x.r[5]) === lotN);
  const lr = rows_('Lots').find(x => normLot_(x.r[0]) === lotN);
  const salle = normSalle_(lr ? lr.r[1] : (bout[0] ? bout[0].r[4] : ''));
  const rn = (/(\d+)/.exec(lr ? lr.r[2] : '') || [])[1];
  const dest = salle ? salle + (rn ? ' – round ' + rn : '') : '';
  const sx = salle.replace(/^Salle\s*/, '');
  const total = bout.reduce((s, x) => s + (parseFloat(String(x.r[2]).replace(',', '.')) || 0), 0);
  const nMeres = Object.keys(bout.reduce((o, x) => (o[normNum_(x.r[1])] = 1, o), {})).length;
  const dPrise = bout.map(x => normDate_(x.r[0])).filter(isDate_).sort()[0] || '';
  const voulu = {
    boutures: bout.length && dPrise ? { date: dPrise, nb: total, obs: 'Prise des boutures sur ' + nMeres + ' plant' + (nMeres > 1 ? 's' : '') + ' mère' + (nMeres > 1 ? 's' : '') + ' (saisie boutures)' } : null,
    '4po': lr && isDate_(lr.r[4]) ? { date: lr.r[4], nb: '', obs: 'Entrée en 4 pouces' } : null,
    transfert: lr && isDate_(lr.r[5]) ? { date: lr.r[5], nb: '', obs: 'Fin des 4 pouces – transfert en salle ' + sx } : null };
  const sh = SpreadsheetApp.openById(S1_SHEET_ID).getSheetByName('Journal');
  if (!sh) throw new Error('Onglet « Journal » introuvable dans le registre de la salle 1.');
  S1_EVTS_.filter(ev => cles.indexOf(ev.cle) >= 0).forEach(ev => {
    const last = sh.getLastRow();
    const lignes = last < 2 ? [] : sh.getRange(2, 1, last - 1, 10).getDisplayValues()
      .map((r, i) => ({ r: r.map(v => String(v).trim()), row: i + 2 }))
      .filter(x => normLot_(x.r[1]) === lotN && x.r[2] === ev.stade && ev.re.test(x.r[9]));
    const w = voulu[ev.cle], app = lignes.filter(x => x.r[8]);
    if (!w) { app.reverse().forEach(x => sh.deleteRow(x.row)); return; }   // étape annulée dans l'app
    const val = [w.date, lotN, ev.stade, dest, w.nb, '', '', '', nom, w.obs];
    if (!lignes.length) {
      const r = sh.getLastRow() + 1;
      if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
      const rng = sh.getRange(r, 1, 1, 10);
      rng.setNumberFormats([val.map(fmt_)]); rng.setValues([val]);
    } else if (app.length && !lignes.some(x => !x.r[8])) {   // ligne écrite par l'app : on la tient à jour
      const x = app[0], cur = [x.r[0], x.r[1], x.r[2], x.r[3], x.r[4], x.r[9]], neu = [w.date, lotN, ev.stade, dest, String(w.nb), w.obs];
      if (cur.join('|') !== neu.join('|')) {
        const rng = sh.getRange(x.row, 1, 1, 5), v5 = [w.date, lotN, ev.stade, dest, w.nb];
        rng.setNumberFormats([v5.map(fmt_)]); rng.setValues([v5]);
        const ro = sh.getRange(x.row, 10, 1, 1); ro.setNumberFormats([['@']]); ro.setValues([[w.obs]]);
      }
    }
  });
}
/** Mise à jour du registre de la salle 1 sans jamais faire échouer la saisie principale. */
function salle1_(lot, nom, cles) {
  try { syncSalle1_(lot, nom, cles); }
  catch (e) { journal_(nom, 'registre salle 1 non mis à jour', 'lot', normLot_(lot), String(e && e.message || e)); }
}
function lierLot(nom, code, l, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => lierLot_(u, l));
}

/* ====================== Destructions de plants par lot ====================== */

const ETAPES_ = ['Boutures non plantées', '4 pouces', 'En salle'];
const normLot_ = s => String(s || '').replace(/\s+/g, '').toUpperCase();

/**
 * Destruction de plants d'un lot de boutures (surplus de boutures à la mise en 4 pouces, surplus de 4 pouces
 * au transfert, plants retirés en salle). d = { date, lot, etape, nombre, raison, notes }
 * Le total détruit d'un lot ne peut pas dépasser les boutures prélevées pour ce lot (onglet Boutures).
 */
function detruirePlants(nom, code, d, requestId) {
  const u = auth_(nom, code);
  return action_(requestId, () => {
    d = d || {};
    const date = txt_(d.date, 10);
    if (!isDate_(date)) throw refus_('Date invalide.');
    if (date > today_()) throw refus_('La date ne peut pas être dans le futur.');
    const lotN = normLot_(d.lot);
    if (!lotN) throw refus_('Choisissez le lot.');
    const bout = rows_('Boutures').filter(x => normLot_(x.r[5]) === lotN);
    if (!bout.length) throw refus_('Lot inconnu dans les boutures : ' + txt_(d.lot, 40) + '.');
    const etape = txt_(d.etape, 40);
    if (ETAPES_.indexOf(etape) < 0) throw refus_('Étape invalide : choisissez ' + ETAPES_.join(', ') + '.');
    const nombre = Number(String(d.nombre).replace(',', '.'));
    if (!(nombre > 0) || !Number.isInteger(nombre)) throw refus_('Le nombre de plants doit être un entier supérieur à 0.');
    const raison = txt_(d.raison, 200);
    if (!raison) throw refus_('Indiquez la raison de la destruction.');
    const preleves = bout.reduce((s, x) => s + (parseFloat(String(x.r[2]).replace(',', '.')) || 0), 0);
    const premiere = bout.map(x => normDate_(x.r[0])).filter(isDate_).sort()[0];
    if (premiere && date < premiere) throw refus_('La date précède la prise de boutures du lot (' + premiere + ').');
    const deja = rows_('Destructions plants').filter(x => normLot_(x.r[2]) === lotN && (x.r[10] || 'valide') !== 'annulée')
      .reduce((s, x) => s + (parseFloat(x.r[5]) || 0), 0);
    // boutures du lot devenues des mères (salle 2) : elles ne peuvent plus être détruites comme plants du lot
    const enMeres = rows_('Mères').filter(m => normLot_(m.r[M.lotOrig]) === lotN && m.r[M.statut] !== 'annulée').length;
    if (deja + nombre + enMeres > preleves)
      throw refus_('Le total détruit (' + (deja + nombre) + ') dépasserait les ' + (preleves - enMeres) + ' plants disponibles du lot ' + bout[0].r[5] +
        ' (prélevées : ' + preleves + (enMeres ? ', devenues mères : ' + enMeres : '') + ', déjà détruites : ' + deja + ').');
    // salle = lieu réel de la destruction : salle 1 avant le transfert, salle de destination du lot une fois en salle
    const lotRow = rows_('Lots').find(x => normLot_(x.r[0]) === lotN);
    const lot = lotN, salle = etape === 'En salle' ? normSalle_(lotRow ? lotRow.r[1] : bout[0].r[4]) : 'Salle 1';
    const id = id_();
    const row = [id, date, lot, etape, salle, nombre, raison, txt_(d.notes, 300), u.nom, now_(), 'valide', '', '', ''];
    append_('Destructions plants', row);
    journal_(u.nom, 'destruction', 'plants', lot, date + ' · ' + etape + ' · ' + nombre + ' plant' + (nombre > 1 ? 's' : '') +
      ' · ' + raison + ' · lot ' + lot + ' (' + salle + ') · restants ' + (preleves - deja - nombre) + ' / ' + preleves + ' · ID ' + id);
    return destructionPlantsDto_({ r: row.map(String) });
  });
}

/** Annulation d'une destruction de plants saisie par erreur (admin). */
function annulerDestructionPlants(nom, code, id, motif, requestId) {
  const u = admin_(nom, code);
  return action_(requestId, () => {
    if (!txt_(motif)) throw refus_("Indiquez le motif de l'annulation.");
    const x = rows_('Destructions plants').find(y => y.r[0] === String(id));
    if (!x) throw refus_('Destruction introuvable.');
    if (x.r[10] === 'annulée') return true;
    setCells_('Destructions plants', x.row, 10, ['annulée', u.nom, now_(), txt_(motif, 300)]);
    journal_(u.nom, 'annulation', 'destruction plants', id,
      x.r[2] + ' · ' + x.r[3] + ' · ' + x.r[5] + ' plants détruits le ' + x.r[1] + ' · motif : ' + txt_(motif, 300));
    return true;
  });
}

/* ====================== Porte d'entrée (GitHub Pages) ====================== */

const API_ = {
  listerNoms: () => listerNoms(),
  charger: (n, c) => charger(n, c),
  // arguments : ancien, nouveau, hors format (booléen), puis l'identifiant de requête ajouté par la file d'envoi
  renumeroterMere: (n, c, a, b, f, r) => typeof f === 'string' && r === undefined ? renumeroterMere(n, c, a, b, f, false) : renumeroterMere(n, c, a, b, r, f === true),
  journal: (n, c, k) => journal(n, c, k),
  creerMere: (n, c, m, r) => creerMere(n, c, m, r),
  modifierMere: (n, c, num, ch, r) => modifierMere(n, c, num, ch, r),
  renommerCultivar: (n, c, a, b, r) => renommerCultivar(n, c, a, b, r),
  prendreBoutures: (n, c, p, r) => prendreBoutures(n, c, p, r),
  supprimerBouture: (n, c, id, m, r) => supprimerBouture(n, c, id, m, r),
  detruire: (n, c, d, r) => detruire(n, c, d, r),
  marquerRsdc: (n, c, id, r) => marquerRsdc(n, c, id, r),
  annulerDestruction: (n, c, id, m, r) => annulerDestruction(n, c, id, m, r),
  detruirePlants: (n, c, d, r) => detruirePlants(n, c, d, r),
  lierLot: (n, c, l, r) => lierLot(n, c, l, r),
  annulerDestructionPlants: (n, c, id, m, r) => annulerDestructionPlants(n, c, id, m, r),
};
function doPost(e) {
  let rep;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const f = Object.prototype.hasOwnProperty.call(API_, req.fn) ? API_[req.fn] : null;
    if (!f) throw refus_('Action inconnue.');
    rep = { ok: true, data: f.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    rep = { ok: false, error: String(err && err.message || err), definitif: !!(err && err.definitif) };
  }
  return ContentService.createTextOutput(JSON.stringify(rep)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput('Plantes mères — Amaltis : service actif.');
}
