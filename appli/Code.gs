/**
 * RSVP du mariage de Victor & Valiha : un lien (et un QR code) par faire-part.
 * Tous ceux qui scannent le même QR code voient le même questionnaire,
 * déjà rempli si quelqu'un l'a fait, et peuvent le modifier.
 * Les réponses arrivent dans l'onglet « Invités » de ce Google Sheet.
 *
 * Le mode d'emploi complet est dans le fichier « Mode d'emploi ».
 */

// Ton adresse (Proton ou autre) pour recevoir un e-mail à chaque réponse. Laisse '' pour ne rien recevoir.
const EMAIL_ALERTE = '';   // à remplir seulement dans Apps Script, pas sur GitHub

const ONGLET = 'Invités';
const MAX_PAR_DEFAUT = 6;
// Codes des témoins : eux seuls voient l'onglet « Numéros utiles » sur le site
const TEMOINS = ['audr04', 'lall06', 'niri05', 'flor23'];
const ONGLET_NUMEROS = 'Numéros utiles';
// Codes des invités du brunch uniquement
const BRUNCH = ['laur29', 'laur30', 'yaci31', 'kent32', 'paul33', 'greg34', 'isay35', 'vinc36', 'cole37',
  'celi38', 'nath39', 'isce40', 'emel41', 'isma42'];
// « Chefs du mariage » (les mariés) : mêmes infos que les témoins + gestion des onglets Photos et Remerciements
const CHEFS = ['vict02'];
// Mot de passe demandé aux mariés pour modifier Photos / Remerciements depuis le site.
// À remplir seulement dans Apps Script, JAMAIS sur GitHub. Vide = modification impossible.
const MDP_CHEFS = '';
// Après cette date, les invités ne peuvent plus modifier leur réponse (les mariés si)
// Version de ce fichier : le site la compare pour savoir s'il faut recoller Code.gs
const VERSION_CODE = '2027-01-02d';
const DATE_LIMITE = new Date('2027-02-15T23:59:59+01:00');
// Liens des albums photo : le plus simple est de les mettre depuis le site (lien des mariés, onglet Photos).
// Ceux-ci servent seulement de valeur par défaut.
const PHOTOS_MARIAGE = '';
const PHOTOS_BRUNCH = '';
const FUSEAU = 'Europe/Paris';
const ENTETES = ['Code', 'Noms sur le faire-part', 'Personnes max (facultatif)', 'Lien du QR code',
  'Réponse', 'Nombre', 'Personnes, régimes et allergies', 'E-mail', 'Message', 'Rempli par',
  'Mis à jour le', 'Données (ne pas modifier)'];
const C = { code: 1, noms: 2, max: 3, lien: 4, statut: 5, nb: 6, pers: 7, email: 8, msg: 9, par: 10, maj: 11, json: 12 };

// ---------- Menu dans le Google Sheet ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💌 RSVP')
    .addItem('1. Préparer l\'onglet Invités', 'preparerFeuille')
    .addItem('2. Créer les codes et les liens', 'creerLiens')
    .addItem('Changer l\'adresse des liens', 'changerAdresse')
    .addItem('Créer l\'onglet Numéros utiles (témoins)', 'numerosUtiles')
    .addSeparator()
    .addItem('Mettre à jour le récap et la liste du traiteur', 'majRecap')
    .addItem('Remettre en forme l\'onglet Invités', 'styliserInvites')
    .addItem('M\'envoyer un e-mail de test', 'testEmail')
    .addItem('M\'envoyer le point + le fichier Excel', 'envoyerExcel')
    .addSeparator()
    .addItem('Activer le rappel e-mail (une semaine avant)', 'activerRappel')
    .addToUi();
}

function preparerFeuille() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ONGLET);
  if (!sh) sh = ss.insertSheet(ONGLET, 0);
  sh.getRange(1, 1, 1, ENTETES.length).setValues([ENTETES]);
  styliserInvites();
  SpreadsheetApp.getUi().alert('C\'est prêt ! Écris une ligne par faire-part dans la colonne B ' +
    '(ex. « Marie et Paul Dupont »), puis lance « 2. Créer les codes et les liens ».');
}

function creerLiens() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  let url = props.getProperty('URL_APPLI');
  if (!url) {
    const r = ui.prompt('Adresse de l\'application',
      'Colle ici l\'adresse de la page (ex. https://….github.io/rsvp-mariage/) :', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    url = r.getResponseText().trim();
    if (!/^https:\/\/\S+$/.test(url)) {
      ui.alert('Cette adresse doit commencer par https://');
      return;
    }
    props.setProperty('URL_APPLI', url);
  }
  const sh = SpreadsheetApp.getActive().getSheetByName(ONGLET);
  if (!sh) { ui.alert('Lance d\'abord « 1. Préparer l\'onglet Invités ».'); return; }
  const n = sh.getLastRow() - 1;
  if (n < 1) { ui.alert('Ajoute d\'abord tes faire-parts dans la colonne B.'); return; }
  const data = sh.getRange(2, 1, n, C.lien).getValues();
  const pris = new Set(data.map(r => String(r[0])));
  let crees = 0;
  data.forEach(r => {
    if (!String(r[C.noms - 1]).trim()) return;
    if (!r[0]) { let c; do { c = nouveauCode(); } while (pris.has(c)); pris.add(c); r[0] = c; crees++; }
    r[C.lien - 1] = /github\.io/.test(url) ? url.replace(/\/?$/, '/') + r[0] : url + '?id=' + r[0];
    if (!r[C.statut - 1]) r[C.statut - 1] = '';
  });
  sh.getRange(2, 1, n, C.lien).setValues(data.map(r => r.slice(0, C.lien)));
  data.forEach((r, i) => { if (String(r[C.noms - 1]).trim() && !sh.getRange(i + 2, C.statut).getValue())
    sh.getRange(i + 2, C.statut).setValue('Pas encore répondu'); });
  ui.alert(crees + ' nouveau(x) lien(s) créé(s). Les liens sont dans la colonne D.');
}

function changerAdresse() {
  PropertiesService.getScriptProperties().deleteProperty('URL_APPLI');
  creerLiens();   // redemande l'adresse et met à jour tous les liens (les codes ne changent pas)
}

function nouveauCode() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  let c = '';
  for (let i = 0; i < 7; i++) c += a[Math.floor(Math.random() * a.length)];
  return c;
}

// ---------- La page web ----------
function lireFaireP(code) {
  const ligne = trouver(code);
  if (!ligne) return { erreur: true };
  const sh = feuille();
  const v = sh.getRange(ligne, 1, 1, ENTETES.length).getValues()[0];
  let rep = null;
  try { rep = v[C.json - 1] ? JSON.parse(v[C.json - 1]) : null; } catch (err) {}
  if (rep) { rep.par = String(v[C.par - 1] || ''); rep.maj = formatDate(v[C.maj - 1]); }
  const type = typeDe(code), g = reglages();
  const tm = type === 'chef' ? 'temoin' : type, P = g.photos;
  const ph = P.ouvert ? { texte: P.textes[tm], mariage: type === 'brunch' ? '' : P.mariage, brunch: P.brunch,
    apercu: { mariage: type === 'brunch' ? null : P.apercu.mariage, brunch: P.apercu.brunch }, liens: liensDe(P.textes[tm], g.liens) } : {};
  return { code: code, type: type, noms: String(v[C.noms - 1]), max: Number(v[C.max - 1]) || MAX_PAR_DEFAUT, reponse: rep, contact: EMAIL_ALERTE,
    annonce: g.annonce.texte && (type === 'chef' || g.annonce.pour.indexOf(tm) >= 0) ? { texte: g.annonce.texte } : {},
    photos: ph, merci: g.merci.ouvert && g.merci[tm] ? { texte: g.merci[tm], liens: liensDe(g.merci[tm], g.liens) } : {},
    numeros: type === 'temoin' || type === 'chef' ? numerosUtiles() : [], infos: lireInfos() };
}

function typeDe(code) {
  code = String(code || '').toLowerCase();
  return CHEFS.indexOf(code) >= 0 ? 'chef' : TEMOINS.indexOf(code) >= 0 ? 'temoin' : BRUNCH.indexOf(code) >= 0 ? 'brunch' : 'invite';
}

// Réglages des onglets Photos et Remerciements (modifiés par les mariés depuis le site)
function reglages() {
  let g = {};
  try { g = JSON.parse(lireStock('REGLAGES') || PropertiesService.getScriptProperties().getProperty('REGLAGES') || '{}'); } catch (err) {}
  const ph = g.photos || {}, me = g.merci || {}, t = x => String(x || '').slice(0, 4000);
  return {
    photos: { ouvert: !!ph.ouvert, textes: { invite: t((ph.textes || {}).invite || ph.texte), temoin: t((ph.textes || {}).temoin || ph.texte), brunch: t((ph.textes || {}).brunch || ph.texte) },
      mariage: t(ph.mariage || PHOTOS_MARIAGE), brunch: t(ph.brunch || PHOTOS_BRUNCH), apercu: { mariage: (ph.apercu || {}).mariage || null, brunch: (ph.apercu || {}).brunch || null } },
    merci: { ouvert: !!me.ouvert, invite: t(me.invite), temoin: t(me.temoin), brunch: t(me.brunch) },
    annonce: { texte: t((g.annonce || {}).texte), pour: Array.isArray((g.annonce || {}).pour) ? g.annonce.pour : ['invite', 'temoin', 'brunch'] },
    liens: g.liens || {}
  };
}

// Liens écrits dans un texte, avec leur aperçu
function urlsDe(t) { return (String(t || '').match(/https:\/\/[^\s<>"]+/g) || []).map(u => u.replace(/[.,;:!?)»]+$/, '')); }
function liensDe(t, liens) { const o = {}; urlsDe(t).forEach(u => { if (liens && liens[u]) o[u] = liens[u]; }); return o; }

function admin(code, p) {
  if (typeDe(code) !== 'chef' || !trouver(code)) return { erreur: true, message: 'Accès réservé aux mariés' };
  if (!MDP_CHEFS) return { erreur: true, message: 'Aucun mot de passe défini dans Code.gs (MDP_CHEFS)' };
  const cache = CacheService.getScriptCache(), n = Number(cache.get('essais') || 0);
  if (n >= 10) return { erreur: true, message: 'Trop d\'essais, réessayez dans 10 minutes' };
  if (String(p.mdp || '') !== MDP_CHEFS) { cache.put('essais', String(n + 1), 600); return { erreur: true, message: 'Mot de passe incorrect' }; }
  if (p.reglages) {
    const r = p.reglages, url = x => /^https?:\/\//i.test(String(x || '').trim()) ? String(x).trim() : '';
    const rp = r.photos || {}, tx = rp.textes || {}, mar = url(rp.mariage), bru = url(rp.brunch);
    const g = {
      photos: { ouvert: !!rp.ouvert, textes: { invite: String(tx.invite || ''), temoin: String(tx.temoin || ''), brunch: String(tx.brunch || '') },
        mariage: mar, brunch: bru, apercu: { mariage: apercuLien(mar), brunch: apercuLien(bru) } },
      merci: { ouvert: !!(r.merci && r.merci.ouvert), invite: String(r.merci && r.merci.invite || ''), temoin: String(r.merci && r.merci.temoin || ''), brunch: String(r.merci && r.merci.brunch || '') },
      annonce: { texte: String(r.annonce && r.annonce.texte || '').slice(0, 1000), pour: (r.annonce && Array.isArray(r.annonce.pour) ? r.annonce.pour : []).filter(x => ['invite', 'temoin', 'brunch'].indexOf(x) >= 0) }
    };
    g.liens = {};
    [g.photos.textes.invite, g.photos.textes.temoin, g.photos.textes.brunch, g.merci.invite, g.merci.temoin, g.merci.brunch]
      .forEach(t => urlsDe(t).forEach(u => { if (Object.keys(g.liens).length < 20 && !g.liens[u]) g.liens[u] = apercuLien(u); }));
    try { journal('Mariés', 'Photos / Merci modifiés', diffReglages(reglages(), g)); } catch (err) {}
    ecrireStock('REGLAGES', JSON.stringify(g));
  }
  if (p.apercu !== undefined) return { ok: true, apercu: apercuLien(p.apercu) };
  if (p.figer) {   // fige la version actuelle d'Infos pratiques comme « version définitive »
    ecrireStock('INFOS_REF', lireStock('INFOS'));
    ecrireStock('INFOS_REF_DATE', formatDate(new Date()));
    try { journal('Mariés', 'Version définitive enregistrée', 'Infos pratiques'); } catch (err) {}
    return { ok: true, infos: lireInfos(), ref: formatDate(new Date()) };
  }
  if (p.infos !== undefined) {   // textes d'Infos pratiques (null = revenir à la version définitive, sinon aux textes d'origine)
    const j = p.infos ? JSON.stringify(p.infos) : lireStock('INFOS_REF');
    if (j.length > 45000) return { erreur: true, message: 'Textes trop longs' };
    try { journal('Mariés', p.infos ? 'Infos pratiques modifiées' : (lireStock('INFOS_REF') ? 'Retour à la version définitive' : 'Infos pratiques remises comme au départ'), p.infos ? (p.resume ? String(p.resume).slice(0, 500) : diffInfos(lireInfos(), p.infos)) : ''); } catch (err) {}
    ecrireStock('INFOS', j);
    return { ok: true, infos: lireInfos() };
  }
  const out = { ok: true, reglages: reglages(), ref: lireStock('INFOS_REF_DATE') };
  if (p.verif) return { ok: true, verif: verification() };
  if (p.capsule) return { ok: true, capsule: lireCapsule() };
  if (p.jeu) return { ok: true, jeu: statsJeu() };
  if (p.jeuRetirer) {   // retire un joueur (prénom déplacé ou en double) du classement
    const c = String(p.jeuRetirer.code || '').toLowerCase(), k = cleJeu(p.jeuRetirer.prenom), sh = feuilleJeu();
    let n = 0;
    for (let i = sh.getLastRow(); i >= 2; i--) { const r = sh.getRange(i, 2, 1, 3).getValues()[0]; if (String(r[0]) === c && cleJeu(r[2]) === k) { sh.deleteRow(i); n++; } }
    try { journal('Mariés', 'Joueur retiré du jeu', String(p.jeuRetirer.prenom) + ' (' + c.toUpperCase() + ')'); } catch (err) {}
    return { ok: true, retire: n, jeu: statsJeu() };
  }
  if (p.selfieSuppr) {   // supprime un selfie reçu (mis à la corbeille de Drive)
    const id = String(p.selfieSuppr), sh = SpreadsheetApp.getActive().getSheetByName('Selfies');
    if (sh) for (let i = sh.getLastRow(); i >= 2; i--) if (String(sh.getRange(i, 5).getValue()) === id) { const de = sh.getRange(i, 3, 1, 2).getValues()[0]; sh.deleteRow(i); try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {} try { journal('Mariés', 'Selfie supprimé', String(de[1] || de[0])); } catch (err) {} break; }
    return { ok: true, selfies: lireSelfies() };
  }
  if (p.places) {   // nombre de places d'un faire-part (invités de dernière minute)
    const c = String(p.places.code || '').toLowerCase(), n = Math.round(Number(p.places.max));
    const l = trouver(c);
    if (!l) return { erreur: true, message: 'Faire-part introuvable' };
    if (!(n >= 1 && n <= 20)) return { erreur: true, message: 'Nombre de places entre 1 et 20' };
    const sh = feuille(), avant = Number(sh.getRange(l, C.max).getValue()) || MAX_PAR_DEFAUT;
    sh.getRange(l, C.max).setValue(n);
    try { journal('Mariés', 'Places modifiées', String(sh.getRange(l, C.noms).getValue()) + ' (' + c.toUpperCase() + ') : ' + avant + ' → ' + n); } catch (err) {}
    return { ok: true, max: n };
  }
  if (p.rappel) {   // rappel e-mail une semaine avant
    if (p.rappel === 'test') rappelTest(p.version);
    else if (p.rappel === 'activer') { activerRappel(); try { journal('Mariés', 'Rappel e-mail activé', ''); } catch (err) {} }
    else if (p.rappel === 'desactiver') { desactiverRappel(); try { journal('Mariés', 'Rappel e-mail désactivé', ''); } catch (err) {} }
    return { ok: true, rappel: etatRappel() };
  }
  if (p.tableau) { out.tableau = tableau(); out.sheet = SpreadsheetApp.getActive().getUrl(); out.historique = historique(); try { out.rappel = etatRappel(); } catch (err) {} try { out.capsule = lireCapsule(); } catch (err) {} try { out.selfies = lireSelfies(); } catch (err) {} try { out.jeu = statsJeu(); } catch (err) {} }
  return out;
}

// Onglet « Infos techniques » des mariés : tous les faire-parts, leurs liens et leurs réponses
function tableau() {
  const sh = feuille(); if (!sh || sh.getLastRow() < 2) return [];
  const js = sh.getRange(2, C.json, sh.getLastRow() - 1, 1).getValues();
  return sh.getRange(2, 1, sh.getLastRow() - 1, C.maj).getDisplayValues()
    .map((v, i) => ({ personnes: (() => { try { const r = JSON.parse(js[i][0] || 'null'); return r && r.presence === 'Oui' ? r.personnes.map((p, k) => ({ nom: k === 0 ? r.nom : p.nom, age: p.age, regime: p.regime, autre: p.autre, allergie: p.allergie })) : []; } catch (e) { return []; } })(),
      ligne: i + 2, code: v[C.code - 1], noms: v[C.noms - 1], max: v[C.max - 1], lien: v[C.lien - 1], statut: v[C.statut - 1],
      nb: v[C.nb - 1], pers: v[C.pers - 1], email: v[C.email - 1], msg: v[C.msg - 1], par: v[C.par - 1], maj: v[C.maj - 1], type: typeDe(v[C.code - 1]) }))
    .filter(r => String(r.noms).trim());
}

// ---------- Historique des modifications (onglet caché « Historique ») ----------
function journal(qui, quoi, detail) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Historique');
  if (!sh) { sh = ss.insertSheet('Historique'); sh.getRange(1, 1, 1, 4).setValues([['Date', 'Qui', 'Quoi', 'Détail']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.hideSheet(); }
  sh.insertRowAfter(1);
  sh.getRange(2, 1, 1, 4).setValues([[new Date(), sur(qui), sur(quoi), sur(String(detail || '').slice(0, 1000))]]);
}
function historique() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Historique');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, Math.min(sh.getLastRow() - 1, 300), 4).getValues()
    .map(r => ({ date: formatDate(r[0]), qui: String(r[1]), quoi: String(r[2]), detail: String(r[3]) }));
}
function diffReglages(a, b) {
  const d = [], G = { invite: 'invités', temoin: 'témoins', brunch: 'brunch' };
  if (a.photos.ouvert !== b.photos.ouvert) d.push(b.photos.ouvert ? 'Photos ouvertes à tous' : 'Photos refermées');
  Object.keys(G).forEach(k => { if (a.photos.textes[k] !== b.photos.textes[k]) d.push('texte Photos (' + G[k] + ')'); });
  if (a.photos.mariage !== b.photos.mariage) d.push('lien album mariage');
  if (a.photos.brunch !== b.photos.brunch) d.push('lien album brunch');
  if (a.merci.ouvert !== b.merci.ouvert) d.push(b.merci.ouvert ? 'Remerciements ouverts' : 'Remerciements refermés');
  Object.keys(G).forEach(k => { if (a.merci[k] !== b.merci[k]) d.push('texte Merci (' + G[k] + ')'); });
  if (JSON.stringify(a.annonce) !== JSON.stringify(b.annonce)) d.push(b.annonce.texte ? 'Annonce : « ' + b.annonce.texte.slice(0, 60) + ' »' : 'Annonce retirée');
  return d.join(' · ') || 'Aucun changement';
}
function diffInfos(a, b) {
  a = a || {}; b = b || {};
  const d = [], s = x => JSON.stringify(x === undefined ? null : x), G = { invite: 'invités', temoin: 'témoins', brunch: 'brunch' };
  Object.keys(G).forEach(k => { if (s((a.conseils || {})[k]) !== s((b.conseils || {})[k])) d.push('Conseils (' + G[k] + ')'); });
  ['mairie', 'mariage', 'brunch'].forEach(k => { if (s((a.regles || {})[k]) !== s((b.regles || {})[k])) d.push('Règles ' + k); });
  if (s(a.adresses) !== s(b.adresses)) d.push('Adresses');
  return d.join(' · ') || 'Aucun changement';
}

// Petit stockage dans un onglet caché « Réglages site » (colonne A = clé, B = valeur)
function stock() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Réglages site');
  if (!sh) { sh = ss.insertSheet('Réglages site'); sh.getRange(1, 1, 1, 2).setValues([['Clé', 'Valeur (ne pas modifier à la main)']]); sh.hideSheet(); }
  return sh;
}
function lireStock(cle) {
  const sh = stock(), n = sh.getLastRow(); if (n < 2) return '';
  const v = sh.getRange(2, 1, n - 1, 2).getValues().find(r => r[0] === cle);
  return v ? String(v[1] || '') : '';
}
function ecrireStock(cle, val) {
  const sh = stock(), n = sh.getLastRow();
  const keys = n < 2 ? [] : sh.getRange(2, 1, n - 1, 1).getValues().map(r => r[0]);
  const i = keys.indexOf(cle);
  sh.getRange(i >= 0 ? i + 2 : n + 1, 1, 1, 2).setNumberFormat('@').setValues([[cle, val]]);
}
function lireInfos() { try { const j = lireStock('INFOS'); return j ? JSON.parse(j) : null; } catch (err) { return null; } }

// Aperçu d'un lien (photo de couverture + titre), comme dans WhatsApp
function apercuLien(url) {
  url = String(url || '').trim();
  if (!/^https:\/\//i.test(url)) return null;
  const cache = CacheService.getScriptCache(), cle = 'ap2' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, url));
  const c = cache.get(cle); if (c) return JSON.parse(c);
  let res = null;
  const yt = (url.match(/(?:youtube\.com\/(?:watch\?(?:.*&)?v=|shorts\/|embed\/|live\/)|youtu\.be\/)([\w-]{11})/) || [])[1];
  if (yt) {   // YouTube bloque souvent les robots : on passe par son service officiel d'aperçu
    try {
      const o = JSON.parse(UrlFetchApp.fetch('https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent('https://www.youtube.com/watch?v=' + yt), { muteHttpExceptions: true }).getContentText());
      res = { titre: String(o.title || '').slice(0, 150), image: 'https://i.ytimg.com/vi/' + yt + '/hqdefault.jpg' };
    } catch (err) { res = { titre: 'Vidéo YouTube', image: 'https://i.ytimg.com/vi/' + yt + '/hqdefault.jpg' }; }
    cache.put(cle, JSON.stringify(res), 21600);
    return res;
  }
  try {
    const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; facebookexternalhit/1.1)' } });
    const h = r.getContentText().slice(0, 300000);
    const meta = k => { const m = h.match(new RegExp('<meta[^>]+(?:property|name)=["\']' + k + '["\'][^>]*content=["\']([^"\']*)', 'i')) || h.match(new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + k + '["\']', 'i')); return m ? m[1].replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&quot;/g, '"') : ''; };
    const img = meta('og:image'), titre = meta('og:title') || ((h.match(/<title>([^<]*)/i) || [])[1] || '');
    const dec = x => String(x || '').replace(/&amp;/g, '&').replace(/&#39;|&#x27;|&apos;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
    res = { titre: dec(titre).trim().slice(0, 150), image: /^https:\/\//i.test(img) ? img : '' };
  } catch (err) { res = { titre: '', image: '' }; }
  cache.put(cle, JSON.stringify(res), 21600);
  return res;
}

// À lancer une fois depuis l'éditeur (bouton Exécuter) pour autoriser les aperçus de liens
// À exécuter une fois dans l'éditeur : autorise les aperçus de liens, la météo, les e-mails et le rappel automatique
function autoriserApercus() { Logger.log(JSON.stringify(apercuLien('https://www.google.com'))); try { activerRappel(); Logger.log('Rappel activé'); } catch (e) { Logger.log(e); } MailApp.getRemainingDailyQuota(); DriveApp.getRootFolder(); }

// Appelée par la page hébergée sur GitHub (évite le bug Google des comptes multiples)
function doPost(e) {
  let res;
  try {
    const p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const code = String(p.id || '').trim().toLowerCase();
    if (p.action === 'get') res = lireFaireP(code);
    else if (p.action === 'save') res = enregistrer(code, p.reponse || {});
    else if (p.action === 'admin') res = admin(code, p);
    else if (p.action === 'capsule') res = deposerCapsule(code, p);
    else if (p.action === 'selfie') res = deposerSelfie(code, p);
    else if (p.action === 'jeu') {   // une inscription à la fois : deux envois rapprochés ne comptent jamais double
      const v = p.prenom !== undefined ? LockService.getScriptLock() : null;
      if (v) v.waitLock(20000);
      try { res = jeu(code, p); if (v) SpreadsheetApp.flush(); } finally { if (v) v.releaseLock(); }
    }
    else res = { erreur: true, message: 'Action inconnue' };
  } catch (err) {
    res = { erreur: true, message: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const code = String((e && e.parameter && e.parameter.id) || '').trim().toLowerCase();
  const data = lireFaireP(code);
  const t = HtmlService.createTemplateFromFile('Index');
  t.data = JSON.stringify(data).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle('RSVP · Victor & Valiha')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Appelée par la page quand un invité envoie le questionnaire
function enregistrer(code, r) {
  code = String(code || '').trim().toLowerCase();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ligne = trouver(code);
    if (!ligne) throw new Error('Faire-part introuvable');
    if (new Date() > DATE_LIMITE && typeDe(code) !== 'chef') throw new Error('Les réponses sont closes depuis le 15 février. Contactez-nous par e-mail.');
    const sh = feuille();
    const max = Number(sh.getRange(ligne, C.max).getValue()) || MAX_PAR_DEFAUT;
    const t = (s, n) => String(s == null ? '' : s).slice(0, n || 200).trim();
    const oui = r && r.presence === 'Oui';
    const nb = oui ? Math.min(Math.max(parseInt(r.nb, 10) || 1, 1), max) : 0;
    const pers = oui ? (Array.isArray(r.personnes) ? r.personnes : []).slice(0, nb).map(p => ({
      nom: t(p.nom, 120), age: t(p.age, 20), regime: t(p.regime, 40), autre: t(p.autre), allergie: t(p.allergie)
    })) : [];
    const propre = { nom: t(r.nom, 120), presence: oui ? 'Oui' : 'Non', nb: nb, personnes: pers,
      email: oui ? t(r.email, 120) : '', message: t(r.message, 2000) };
    if (!propre.nom) throw new Error('Nom manquant');
    const lignes = pers.map((p, i) => (i === 0 ? propre.nom : p.nom) + (p.age ? ' (' + p.age + ' ans)' : '') +
      ' : ' + (p.regime === 'Autre' ? 'Autre, ' + p.autre : p.regime) + (p.allergie ? ' · ALLERGIE : ' + p.allergie : ''));
    const maintenant = new Date();
    const avant = String(sh.getRange(ligne, C.json).getValue() || '');
    sh.getRange(ligne, C.statut, 1, C.json - C.statut + 1).setValues([[
      oui ? 'Vient' : 'Ne vient pas', oui ? nb : 0, sur(lignes.join('\n')), sur(propre.email),
      sur(propre.message), sur(propre.nom), maintenant, JSON.stringify(propre)
    ]]);
    const noms = String(sh.getRange(ligne, C.noms).getValue());
    try { journal(propre.nom + ' (' + code.toUpperCase() + ')', avant ? 'A modifié sa réponse' : 'A répondu',
      (oui ? 'Vient · ' + nb + ' personne' + (nb > 1 ? 's' : '') : 'Ne vient pas') + ' · faire-part : ' + noms); } catch (err) { console.error(err); }
    try { majRecap(); } catch (err) { console.error(err); }
    if (EMAIL_ALERTE) {
      try { envoyerAlerte(noms, propre); } catch (err) { console.error(err); }   // ne bloque jamais la réponse
    }
    return { maj: formatDate(maintenant) };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Mise en forme ----------
const BLEU = '#1d4fa0', CITRON = '#f6c928', VERT = '#3d7a3a', ENCRE = '#14264d', PALE = '#f5f8fd';

function styliserInvites() {
  const sh = feuille(); if (!sh) return;
  const n = Math.max(sh.getMaxRows(), 2);
  sh.setFrozenRows(1); sh.setFrozenColumns(2);
  sh.getRange(1, 1, 1, ENTETES.length).setFontWeight('bold').setBackground(BLEU).setFontColor('#ffffff')
    .setFontFamily('Montserrat').setFontSize(10).setWrap(true).setVerticalAlignment('middle');
  sh.setRowHeight(1, 44);
  const corps = sh.getRange(2, 1, n - 1, ENTETES.length);
  corps.setFontFamily('Montserrat').setFontSize(10).setFontColor(ENCRE).setVerticalAlignment('top');
  sh.getRange(2, C.pers, n - 1, 1).setWrap(true);
  sh.getRange(2, C.msg, n - 1, 1).setWrap(true);
  sh.getRange(2, C.noms, n - 1, 1).setFontWeight('bold');
  sh.getRange(2, C.code, n - 1, 1).setFontColor('#8a97b0');
  sh.getRange(2, C.nb, n - 1, 1).setHorizontalAlignment('center');
  sh.getRange(2, C.maj, n - 1, 1).setNumberFormat('d/MM/yyyy HH:mm');
  const larg = { 1: 80, 2: 220, 3: 90, 4: 200, 5: 130, 6: 70, 7: 420, 8: 190, 9: 260, 10: 150, 11: 130 };
  Object.keys(larg).forEach(c => sh.setColumnWidth(Number(c), larg[c]));
  sh.hideColumns(C.json);
  // Couleur de la colonne Réponse
  const col = sh.getRange(2, C.statut, n - 1, 1);
  col.setBackground(null).setFontWeight('bold').setHorizontalAlignment('center');
  const regle = (txt, fond, encre) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(txt)
    .setBackground(fond).setFontColor(encre).setRanges([col]).build();
  sh.setConditionalFormatRules([regle('Vient', '#dcefd8', VERT), regle('Ne vient pas', '#f8dada', '#b3261e'),
    regle('Pas encore répondu', '#fff4c9', '#8a6d00')]);
  sh.getBandings().forEach(b => b.remove());
  sh.getRange(1, 1, n, C.maj).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(BLEU).setFirstRowColor('#ffffff').setSecondRowColor(PALE);
}

// ---------- Récap + liste du traiteur ----------
function lignesInvites() {
  const sh = feuille(); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ENTETES.length).getValues()
    .filter(v => String(v[C.noms - 1]).trim())
    .map(v => { let r = null; try { r = v[C.json - 1] ? JSON.parse(v[C.json - 1]) : null; } catch (e) {}
      return { noms: String(v[C.noms - 1]), rep: r }; });
}

function calcStats() {
  const inv = lignesInvites();
  const pers = [];
  inv.forEach(f => { if (f.rep && f.rep.presence === 'Oui') f.rep.personnes.forEach((p, i) => pers.push({
    fp: f.noms, nom: i === 0 ? f.rep.nom : p.nom, age: p.age,
    regime: p.regime === 'Autre' ? 'Autre : ' + p.autre : p.regime, allergie: p.allergie })); });
  const repondu = inv.filter(f => f.rep), oui = repondu.filter(f => f.rep.presence === 'Oui');
  const compte = {}; pers.forEach(p => { const k = p.regime.indexOf('Autre') === 0 ? 'Autre' : p.regime; compte[k] = (compte[k] || 0) + 1; });
  return { inv, pers, repondu, oui, compte, enfants: pers.filter(p => p.age), allergies: pers.filter(p => vraieAllergie(p.allergie)) };
}

// « non », « aucune », « rien »… ne sont pas des allergies
function vraieAllergie(a) {
  a = String(a || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[.!\s]+$/, '');
  return !!a && !/^(non|nan|no|aucune?s?|rien|pas d.?allergies?|-+|\/|x|je mange de tout|ras|neant|0)$/.test(a);
}

function majRecap() {
  const ss = SpreadsheetApp.getActive();
  const st = calcStats(), inv = st.inv, pers = st.pers;

  // --- Liste du traiteur : une ligne par personne ---
  let sl = ss.getSheetByName('Liste traiteur') || ss.insertSheet('Liste traiteur');
  sl.clear(); sl.getBandings().forEach(b => b.remove());
  const t = [['Prénom et nom', 'Faire-part', 'Âge (enfant)', 'Régime alimentaire', 'Allergie grave']]
    .concat(pers.sort((a, b) => a.fp.localeCompare(b.fp)).map(p => [sur(p.nom), sur(p.fp), sur(p.age), sur(p.regime), sur(p.allergie)]));
  sl.getRange(1, 1, t.length, 5).setValues(t).setFontFamily('Montserrat').setFontSize(10).setFontColor(ENCRE).setVerticalAlignment('top');
  sl.getRange(1, 1, 1, 5).setFontWeight('bold').setFontColor('#ffffff').setBackground(BLEU);
  if (t.length > 1) {
    sl.getRange(1, 1, t.length, 5).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
      .setHeaderRowColor(BLEU).setFirstRowColor('#ffffff').setSecondRowColor(PALE);
    t.slice(1).forEach((r, i) => { if (r[4]) sl.getRange(i + 2, 5).setBackground('#f8dada').setFontColor('#b3261e').setFontWeight('bold'); });
  }
  sl.setFrozenRows(1); [200, 220, 90, 180, 260].forEach((w, i) => sl.setColumnWidth(i + 1, w));

  // --- Récap ---
  let sr = ss.getSheetByName('Récap') || ss.insertSheet('Récap', 0);
  sr.getRange(1, 1, sr.getMaxRows(), sr.getMaxColumns()).breakApart();
  sr.clear(); sr.setHiddenGridlines(true);
  const repondu = st.repondu, oui = st.oui, enfants = st.enfants, compte = st.compte, allergies = st.allergies;
  sr.setColumnWidth(1, 24); sr.setColumnWidths(2, 4, 170);
  const all = sr.getRange(1, 1, 60, 6); all.setFontFamily('Montserrat').setFontColor(ENCRE).setVerticalAlignment('middle');
  sr.getRange('B2').setValue('Victor & Valiha · 30 avril 2027').setFontSize(22).setFontWeight('bold').setFontColor(BLEU).setFontFamily('Playfair Display');
  sr.getRange('B3').setValue('Récap des réponses, mis à jour le ' + formatDate(new Date())).setFontColor('#6b7a99').setFontSize(10);
  sr.getRange('B4:E4').setBackground(CITRON); sr.setRowHeight(4, 4);
  const tuiles = [['Personnes attendues', pers.length, BLEU], ['Faire-parts « oui »', oui.length, VERT],
    ['Ne viennent pas', repondu.length - oui.length, '#b3261e'], ['Pas encore répondu', inv.length - repondu.length, '#8a6d00']];
  tuiles.forEach((x, i) => {
    sr.getRange(6, 2 + i).setValue(x[1]).setFontSize(30).setFontWeight('bold').setFontColor(x[2]).setHorizontalAlignment('center').setBackground(PALE);
    sr.getRange(7, 2 + i).setValue(x[0]).setFontSize(10).setFontColor('#4f6182').setHorizontalAlignment('center').setBackground(PALE);
  });
  sr.setRowHeight(6, 56);
  let r = 9;
  const titre = txt => { sr.getRange(r, 2).setValue(txt).setFontSize(13).setFontWeight('bold').setFontColor(VERT); r++; };
  titre('Régimes alimentaires');
  ['Je mange de tout', 'Végétarien', 'Végétalien', 'Vegan', 'Autre'].forEach(k => {
    sr.getRange(r, 2).setValue(k); sr.getRange(r, 3).setValue(compte[k] || 0).setFontWeight('bold'); r++; });
  r++; titre('Allergies graves (' + allergies.length + ')');
  if (!allergies.length) { sr.getRange(r, 2).setValue('Aucune pour l\'instant').setFontColor('#6b7a99'); r++; }
  allergies.forEach(p => { sr.getRange(r, 2).setValue(sur(p.nom)).setFontWeight('bold');
    sr.getRange(r, 3, 1, 2).merge().setValue(sur(p.allergie)).setFontColor('#b3261e'); r++; });
  r++; titre('Enfants (' + enfants.length + ')');
  enfants.forEach(p => { sr.getRange(r, 2).setValue(sur(p.nom)); sr.getRange(r, 3).setValue(sur(p.age) + ' ans'); r++; });
  r++; sr.getRange(r, 2, 1, 4).merge().setValue('Le détail par personne est dans l\'onglet « Liste traiteur », le détail par faire-part dans « Invités ».')
    .setFontColor('#6b7a99').setFontSize(10).setWrap(true);
}

// ---------- E-mail à chaque réponse ----------
function envoyerAlerte(noms, r) {
  const e = x => String(x == null ? '' : x).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const oui = r.presence === 'Oui';
  const lignes = r.personnes.map((p, i) => {
    const reg = p.regime === 'Autre' ? 'Autre : ' + p.autre : p.regime;
    return '<tr><td style="padding:10px 12px;border-bottom:1px solid #e3eaf6"><b>' + e(i === 0 ? r.nom : p.nom) + '</b>' +
      (p.age ? ' <span style="color:#6b7a99">(' + e(p.age) + ' ans)</span>' : '') + '</td>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e3eaf6">' + e(reg) + '</td>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e3eaf6;color:#b3261e;font-weight:bold">' + e(p.allergie || '') + '</td></tr>';
  }).join('');
  const html =
    '<div style="background:#eef3fb;padding:24px 12px;font-family:Helvetica,Arial,sans-serif;color:#14264d">' +
    '<div style="max-width:560px;margin:0 auto;background:#fff;border-radius:10px;overflow:hidden;border-top:6px solid #f6c928">' +
    '<div style="background:#1d4fa0;color:#fff;padding:18px 24px;font-family:Georgia,serif;font-size:22px">Victor <span style="color:#f6c928">&amp;</span> Valiha</div>' +
    '<div style="padding:24px">' +
    '<div style="font-size:13px;color:#6b7a99">Nouvelle réponse pour le faire-part</div>' +
    '<div style="font-size:20px;font-weight:bold;margin:4px 0 14px">' + e(noms) + '</div>' +
    '<span style="display:inline-block;padding:6px 14px;border-radius:999px;font-weight:bold;' +
    (oui ? 'background:#dcefd8;color:#3d7a3a">Vient · ' + r.nb + ' personne' + (r.nb > 1 ? 's' : '') : 'background:#f8dada;color:#b3261e">Ne vient pas') + '</span>' +
    '<p style="margin:14px 0 0;font-size:14px;color:#4f6182">Rempli par <b>' + e(r.nom) + '</b>' + (r.email ? ' · ' + e(r.email) : '') + '</p>' +
    (lignes ? '<table style="width:100%;border-collapse:collapse;margin-top:18px;font-size:14px">' +
      '<tr style="background:#f5f8fd;color:#4f6182;font-size:12px;text-align:left"><th style="padding:8px 12px">Personne</th><th style="padding:8px 12px">Régime</th><th style="padding:8px 12px">Allergie grave</th></tr>' +
      lignes + '</table>' : '') +
    (r.message ? '<div style="margin-top:20px;padding:14px 16px;background:#fff8dc;border-left:4px solid #3d7a3a;border-radius:6px;font-style:italic">« ' + e(r.message) + ' »</div>' : '') +
    recapHtml(e) +
    '<p style="margin:20px 0 0;font-size:13px;color:#6b7a99">📎 Le fichier Excel complet (Récap, Liste traiteur, Invités) est en pièce jointe.</p>' +
    '</div></div></div>';
  const texte = 'Faire-part : ' + noms + '\nRempli par : ' + r.nom + '\n' + (oui ? 'Vient, ' + r.nb + ' personne(s)' : 'Ne vient pas') +
    (r.message ? '\nMessage : ' + r.message : '');
  MailApp.sendEmail({ to: EMAIL_ALERTE, subject: (oui ? '💛 RSVP oui (' + r.nb + ') : ' : 'RSVP non : ') + noms,
    body: texte, htmlBody: html, name: 'RSVP Victor & Valiha', attachments: piecesJointes() });
}

// Récap global, affiché en bas de chaque e-mail
function recapHtml(e) {
  const st = calcStats();
  const tuile = (n, l, c) => '<td style="width:25%;padding:12px 6px;text-align:center;background:#f5f8fd;border-radius:8px">' +
    '<div style="font-size:26px;font-weight:bold;color:' + c + '">' + n + '</div><div style="font-size:11px;color:#4f6182">' + l + '</div></td>';
  const reg = ['Je mange de tout', 'Végétarien', 'Végétalien', 'Vegan', 'Autre']
    .filter(k => st.compte[k]).map(k => e(k) + ' : <b>' + st.compte[k] + '</b>').join(' · ') || 'Aucune réponse pour l\'instant';
  const all = st.allergies.map(p => '<li><b>' + e(p.nom) + '</b> : <span style="color:#b3261e">' + e(p.allergie) + '</span></li>').join('');
  return '<div style="margin-top:28px;padding-top:20px;border-top:2px solid #f6c928">' +
    '<div style="font-family:Georgia,serif;font-size:18px;color:#3d7a3a;margin-bottom:12px">Où on en est</div>' +
    '<table style="width:100%;border-collapse:separate;border-spacing:6px 0"><tr>' +
    tuile(st.pers.length, 'personnes attendues', '#1d4fa0') + tuile(st.oui.length, 'faire-parts oui', '#3d7a3a') +
    tuile(st.repondu.length - st.oui.length, 'non', '#b3261e') + tuile(st.inv.length - st.repondu.length, 'sans réponse', '#8a6d00') +
    '</tr></table>' +
    '<p style="font-size:14px;margin:16px 0 4px"><b>Régimes</b><br>' + reg + '</p>' +
    (all ? '<p style="font-size:14px;margin:12px 0 4px"><b>Allergies graves</b></p><ul style="margin:0;padding-left:18px;font-size:14px">' + all + '</ul>' : '') +
    (st.enfants.length ? '<p style="font-size:14px;margin:12px 0 0"><b>Enfants</b> : ' + st.enfants.length + '</p>' : '') +
    '</div>';
}

// Le Google Sheet exporté en fichier Excel (.xlsx)
let ERREUR_PJ = '';
function piecesJointes() {
  try {
    SpreadsheetApp.flush();
    const id = SpreadsheetApp.getActive().getId();
    DriveApp.getFileById(id);   // demande l'autorisation Google Drive, nécessaire pour l'export
    const rep = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (rep.getResponseCode() !== 200) { ERREUR_PJ = 'export refusé (code ' + rep.getResponseCode() + ')'; return []; }
    return [rep.getBlob().setName('RSVP mariage Victor & Valiha.xlsx')];
  } catch (err) { ERREUR_PJ = String(err && err.message || err); console.error(err); return []; }
}

function envoyerExcel() {
  if (!EMAIL_ALERTE) { SpreadsheetApp.getUi().alert('Écris d\'abord ton adresse tout en haut de Code.gs (EMAIL_ALERTE).'); return; }
  majRecap();
  const pj = piecesJointes();
  const e = x => String(x == null ? '' : x).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  MailApp.sendEmail({ to: EMAIL_ALERTE, subject: 'RSVP : le point + fichier Excel', name: 'RSVP Victor & Valiha',
    body: 'Le fichier Excel des réponses est en pièce jointe.',
    htmlBody: '<div style="font-family:Helvetica,Arial,sans-serif;color:#14264d;max-width:560px">' + recapHtml(e) + '</div>',
    attachments: pj });
  SpreadsheetApp.getUi().alert('Envoyé à ' + EMAIL_ALERTE + (ERREUR_PJ ? '\n\n⚠️ Sans pièce jointe : ' + ERREUR_PJ : ''));
}

function testEmail() {
  if (!EMAIL_ALERTE) { SpreadsheetApp.getUi().alert('Écris d\'abord ton adresse tout en haut de Code.gs (EMAIL_ALERTE).'); return; }
  envoyerAlerte('Marie et Paul Dupont (TEST)', { nom: 'Marie Dupont', presence: 'Oui', nb: 2, email: 'marie@exemple.fr',
    message: 'Trop hâte de faire la fête avec vous !', personnes: [{ regime: 'Vegan', allergie: '' },
    { nom: 'Paul Dupont', age: '', regime: 'Je mange de tout', allergie: 'Noix' }] });
  SpreadsheetApp.getUi().alert('E-mail de test envoyé à ' + EMAIL_ALERTE);
}

// ---------- Outils ----------
// Lit l'onglet « Numéros utiles » (Rôle | Nom | Téléphone | E-mail) ; le crée s'il n'existe pas
function numerosUtiles() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ONGLET_NUMEROS);
  if (!sh) {
    sh = ss.insertSheet(ONGLET_NUMEROS);
    sh.getRange(1, 1, 1, 4).setValues([['Rôle', 'Nom', 'Téléphone', 'E-mail']]).setFontWeight('bold');
    sh.setFrozenRows(1); sh.setColumnWidths(1, 4, 200);
    sh.getRange('C:C').setNumberFormat('@');
    return [];
  }
  if (!sh.getRange(1, 4).getValue()) sh.getRange(1, 4).setValue('E-mail').setFontWeight('bold');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[0] || r[1] || r[2] || r[3])
    .map(r => ({ role: r[0], nom: r[1], tel: r[2], mail: r[3] }));
}

function feuille() { return SpreadsheetApp.getActive().getSheetByName(ONGLET); }
function trouver(code) {
  if (!/^[a-z0-9]{4,12}$/.test(code)) return 0;
  const sh = feuille(); if (!sh || sh.getLastRow() < 2) return 0;
  const codes = sh.getRange(2, C.code, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < codes.length; i++) if (String(codes[i][0]).toLowerCase() === code) return i + 2;
  return 0;
}
// Empêche qu'un texte tapé par un invité soit pris pour une formule
function sur(s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function formatDate(d) {
  return d instanceof Date ? Utilities.formatDate(d, FUSEAU, "d/MM/yyyy 'à' HH'h'mm") : '';
}

// ---------- Rappel par e-mail une semaine avant (programme, adresses, météo) ----------
// Les mariés l'activent depuis l'onglet 🛠️ du site (ou en exécutant activerRappel une fois ici).
const JOUR_MARIAGE = '2027-04-30', JOUR_BRUNCH = '2027-05-01';
const PROG_DEFAUT = {
  jour: [['14h30', 'Il Municipio', 'Cérémonie civile à la mairie de Saint-Chamas'],
    ['16h45', 'Benvenuti', 'Accueil au Domaine du Clos des Eyssauts, rafraîchissements sotto il sole'],
    ['17h00', 'La Promessa', 'Cérémonie laïque, con amore, emozione e ricordi'],
    ['18h00', 'La Festa', 'Cin cin ! On trinque, on dîne, on danse jusqu\'au bout de la nuit']],
  brunch: [['11h00', 'Brunch Al Sole', '451 avenue Adam de Craponne, Saint-Chamas. Pourquoi pas commencer par le marché ?']]
};
const ADR_DEFAUT = [
  { nom: 'Mairie', adr: 'Place de la Mairie, 13250 Saint-Chamas', q: 'Mairie de Saint-Chamas, Place de la Mairie, 13250 Saint-Chamas', pour: ['invite', 'temoin'] },
  { nom: 'Clos des Eyssauts', adr: 'Route de Saint-Chamas, 13450 Grans', q: 'Domaine du Clos des Eyssauts, Grans', pour: ['invite', 'temoin'] },
  { nom: 'Brunch', adr: '451 avenue Adam de Craponne, 13250 Saint-Chamas', q: '451 avenue Adam de Craponne, 13250 Saint-Chamas', pour: ['invite', 'temoin', 'brunch'] }];
const BASE_SITE = 'https://vic-vali.github.io/';

function jourMoins(d, n) { const t = new Date(d + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() - n); return Utilities.formatDate(t, 'UTC', 'yyyy-MM-dd'); }
function dateLongue(d) {
  const t = new Date(d + 'T12:00:00Z'), J = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'],
    M = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  return J[t.getUTCDay()] + ' ' + (t.getUTCDate() === 1 ? '1er' : t.getUTCDate()) + ' ' + M[t.getUTCMonth()] + ' ' + t.getUTCFullYear();
}
function emailValide(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e || '').trim()); }

// Qui reçoit le rappel : les faire-parts qui viennent et ont laissé un e-mail (pas les mariés)
function destinatairesRappel() {
  const sh = feuille(); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ENTETES.length).getValues().map(v => {
    let r = null; try { r = v[C.json - 1] ? JSON.parse(v[C.json - 1]) : null; } catch (e) {}
    const code = String(v[C.code - 1] || '').toLowerCase();
    return { code: code, type: typeDe(code), noms: String(v[C.noms - 1]), lien: String(v[C.lien - 1] || '') || BASE_SITE + code.toUpperCase(), rep: r };
  }).filter(f => f.code && f.type !== 'chef' && f.rep && f.rep.presence === 'Oui' && emailValide(f.rep.email));
}

function meteoPour(lat, lon, d) {
  try {
    const j = JSON.parse(UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=' + lat + '&longitude=' + lon +
      '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max&timezone=Europe%2FParis&start_date=' + d + '&end_date=' + d,
      { muteHttpExceptions: true }).getContentText());
    const D = j.daily; if (!D || !D.time || !D.time.length) return '';
    const c = D.weather_code[0], w = c === 0 ? '☀️ Grand soleil' : c <= 2 ? '🌤️ Plutôt ensoleillé' : c === 3 ? '☁️ Nuageux' : c <= 48 ? '🌫️ Brouillard' : c <= 57 ? '🌦️ Bruine' : c <= 67 ? '🌧️ Pluie' : c <= 77 ? '🌨️ Neige' : c <= 82 ? '🌦️ Averses' : '⛈️ Orages';
    return w + ' · ' + Math.round(D.temperature_2m_max[0]) + '° l\'après-midi, ' + Math.round(D.temperature_2m_min[0]) + '° la nuit' +
      (D.precipitation_probability_max && D.precipitation_probability_max[0] != null ? ' · pluie ' + D.precipitation_probability_max[0] + ' %' : '');
  } catch (e) { return ''; }
}

function emailRappel(f, version) {
  const e = x => String(x == null ? '' : x).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const inf = lireInfos() || {}, P = inf.programme || PROG_DEFAUT, A = Array.isArray(inf.adresses) ? inf.adresses : ADR_DEFAUT;
  const t = f.type === 'chef' ? 'temoin' : f.type, brunchSeul = version === 'brunch';
  const bloc = (titre, d, L, lat, lon, lieu) => {
    if (!L || !L.length) return '';
    const met = meteoPour(lat, lon, d);
    return '<h2 style="font-family:Georgia,serif;font-weight:normal;color:#4d6b26;font-size:21px;margin:26px 0 6px">' + e(titre) + '</h2>' +
      (met ? '<div style="font-size:14px;color:#5b6b48;margin-bottom:10px">Météo prévue à ' + lieu + ' : ' + e(met) + '</div>' : '') +
      '<table style="width:100%;border-collapse:collapse">' + L.map(x =>
        '<tr><td style="vertical-align:top;padding:8px 12px 8px 0;width:64px"><span style="display:inline-block;background:#4d6b26;color:#fff;border-radius:999px;padding:4px 10px;font-weight:bold;font-size:13px">' + e(x[0]) + '</span></td>' +
        '<td style="padding:8px 0;border-bottom:1px solid #eee5cf"><div style="font-family:Georgia,serif;font-style:italic;font-size:18px;color:#1f3010">' + e(x[1]) + '</div>' +
        (x[2] ? '<div style="font-size:14px;color:#3c4630;margin-top:2px">' + e(x[2]) + '</div>' : '') + '</td></tr>').join('') + '</table>';
  };
  const adr = A.filter(a => (a.pour || []).indexOf(t) >= 0 && (!brunchSeul || /brunch/i.test(a.nom)));
  const html = '<div style="background:#f3eedf;padding:24px 12px;font-family:Helvetica,Arial,sans-serif;color:#1f3010">' +
    '<div style="max-width:560px;margin:0 auto;background:#fffdf6;border-radius:12px;overflow:hidden;border-top:6px solid #f3d64a">' +
    '<div style="padding:26px 26px 4px;text-align:center"><div style="font-size:30px">🍋🍋</div>' +
    '<div style="font-family:Georgia,serif;font-size:30px;color:#4d6b26;margin-top:6px">Victor <span style="color:#c9a227">&amp;</span> Valiha</div>' +
    '<div style="font-size:15px;color:#7a6a2a;margin-top:6px;font-weight:bold">' + (brunchSeul ? 'Plus qu\'une semaine avant le brunch !' : 'Plus qu\'une semaine !') + '</div></div>' +
    '<div style="padding:10px 26px 26px;font-size:15px;line-height:1.55">' +
    '<p>Bonjour ' + e(f.rep.nom || f.noms) + ',</p>' +
    '<p>' + (brunchSeul ? 'Nous avons hâte de vous retrouver au brunch, le <b>' + dateLongue(JOUR_BRUNCH) + '</b>.' :
      'Nous avons hâte de vous retrouver le <b>' + dateLongue(JOUR_MARIAGE) + '</b> ! Voici un petit rappel de la journée.') + '</p>' +
    (brunchSeul ? '' : bloc(dateLongue(JOUR_MARIAGE).replace(/^./, c => c.toUpperCase()), JOUR_MARIAGE, P.jour, 43.6083, 5.0631, 'Grans')) +
    bloc(dateLongue(JOUR_BRUNCH).replace(/^./, c => c.toUpperCase()) + (brunchSeul ? '' : ' · le lendemain'), JOUR_BRUNCH, P.brunch, 43.5503, 5.0347, 'Saint-Chamas') +
    (adr.length ? '<h2 style="font-family:Georgia,serif;font-weight:normal;color:#4d6b26;font-size:21px;margin:26px 0 6px">Adresses</h2>' +
      adr.map(a => '<div style="margin:6px 0"><b>' + e(a.nom) + '</b> · <a style="color:#4d6b26" href="https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(a.q || a.adr) + '">' + e(a.adr) + '</a></div>').join('') : '') +
    '<div style="text-align:center;margin:28px 0 8px"><a href="' + e(f.lien) + '" style="display:inline-block;background:#4d6b26;color:#fff;text-decoration:none;border-radius:999px;padding:12px 26px;font-weight:bold">Voir le programme et les infos pratiques</a></div>' +
    '<p style="margin-top:24px">À très vite,<br><span style="font-family:Georgia,serif;font-size:19px;color:#4d6b26">Victor &amp; Valiha</span></p>' +
    '</div></div></div>';
  const texte = 'Bonjour ' + (f.rep.nom || f.noms) + ',\n\nPlus qu\'une semaine ! Retrouvez le programme, les adresses et la météo sur votre lien : ' + f.lien + '\n\nÀ très vite,\nVictor & Valiha';
  return { subject: brunchSeul ? '🍋 Le brunch, c\'est dans une semaine !' : '🍋 Plus qu\'une semaine avant notre mariage !', htmlBody: html, body: texte };
}

// Lancée chaque matin par le déclencheur : envoie une seule fois, 7 jours avant
function envoyerRappels() {
  const auj = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd');
  [['mariage', JOUR_MARIAGE], ['brunch', JOUR_BRUNCH]].forEach(([g, jour]) => {
    if (auj < jourMoins(jour, 7) || auj > jour || lireStock('RAPPEL_' + g)) return;
    let n = 0;
    destinatairesRappel().filter(f => (f.type === 'brunch') === (g === 'brunch')).forEach(f => {
      try { const m = emailRappel(f, g === 'brunch' ? 'brunch' : 'mariage');
        MailApp.sendEmail(Object.assign({ to: String(f.rep.email).trim(), name: 'Victor & Valiha' }, EMAIL_ALERTE ? { replyTo: EMAIL_ALERTE } : {}, m)); n++; } catch (err) {}
    });
    ecrireStock('RAPPEL_' + g, formatDate(new Date()) + ' · ' + n + ' e-mail' + (n > 1 ? 's' : ''));
    try { journal('Site', 'Rappel envoyé (' + g + ')', n + ' e-mail' + (n > 1 ? 's' : '')); } catch (err) {}
  });
}

function activerRappel() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'envoyerRappels').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('envoyerRappels').timeBased().everyDays(1).atHour(9).inTimezone(FUSEAU).create();
  return true;
}
function desactiverRappel() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'envoyerRappels').forEach(t => ScriptApp.deleteTrigger(t));
  return true;
}

function etatRappel() {
  let actif = null;
  try { actif = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'envoyerRappels'); } catch (e) {}
  const d = destinatairesRappel();
  return { actif: actif, mariage: { date: dateLongue(jourMoins(JOUR_MARIAGE, 7)), nb: d.filter(f => f.type !== 'brunch').length, envoye: lireStock('RAPPEL_mariage') || '' },
    brunch: { date: dateLongue(jourMoins(JOUR_BRUNCH, 7)), nb: d.filter(f => f.type === 'brunch').length, envoye: lireStock('RAPPEL_brunch') || '' } };
}

// Exemple envoyé aux mariés (version mariage ou brunch)
function rappelTest(version) {
  if (!EMAIL_ALERTE) throw new Error('Aucune adresse dans EMAIL_ALERTE (Code.gs)');
  const f = { code: 'vict02', type: version === 'brunch' ? 'brunch' : 'invite', noms: 'Marie et Paul Dupont', lien: BASE_SITE + 'VICT02', rep: { nom: 'Marie Dupont' } };
  const m = emailRappel(f, version === 'brunch' ? 'brunch' : 'mariage');
  m.subject = '[Exemple] ' + m.subject;
  MailApp.sendEmail(Object.assign({ to: EMAIL_ALERTE, name: 'Victor & Valiha' }, m));
  return true;
}

// ---------- « Vérifier que tout marche » (onglet 🛠️ du site) ----------
function verification() {
  const r = { version: VERSION_CODE, email: !!EMAIL_ALERTE, faireParts: 0, sansCode: 0, rappel: null, quota: null, internet: null, numeros: false };
  try { const sh = feuille(); if (sh && sh.getLastRow() > 1) { const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().filter(x => String(x[1]).trim()); r.faireParts = v.length; r.sansCode = v.filter(x => !String(x[0]).trim()).length; } } catch (e) {}
  try { r.numeros = !!SpreadsheetApp.getActive().getSheetByName(ONGLET_NUMEROS); } catch (e) {}
  try { r.rappel = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'envoyerRappels'); } catch (e) {}
  try { r.quota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  try { DriveApp.getRootFolder(); r.drive = true; } catch (e) { r.drive = false; }
  try { r.internet = UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=43.6&longitude=5.06&current=temperature_2m', { muteHttpExceptions: true }).getResponseCode() === 200; } catch (e) { r.internet = false; }
  return r;
}

// ---------- Capsule temporelle : mots scellés jusqu'au 30 avril 2028 ----------
const OUVERTURE_CAPSULE = '2028-04-30';
function feuilleCapsule() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Capsule');
  if (!sh) { sh = ss.insertSheet('Capsule'); sh.getRange(1, 1, 1, 5).setValues([['Date', 'Code', 'Faire-part', 'De la part de', 'Message']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.hideSheet(); }
  return sh;
}
function deposerCapsule(code, p) {
  const l = trouver(code); if (!l) return { erreur: true, message: 'Lien inconnu' };
  const texte = String(p.texte || '').trim().slice(0, 3000), de = String(p.de || '').trim().slice(0, 120);
  if (!texte) return { erreur: true, message: 'Le mot est vide' };
  const sh = feuilleCapsule();
  const deja = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().filter(r => String(r[0]) === code).length : 0;
  if (deja >= 20) return { erreur: true, message: 'Vous avez déjà déposé beaucoup de mots 😊' };
  sh.appendRow([new Date(), code, sur(String(feuille().getRange(l, C.noms).getValue())), sur(de), sur(texte)]);
  return { ok: true, ouverture: OUVERTURE_CAPSULE };
}
function lireCapsule() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Capsule');
  const lignes = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
  const ouverte = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd') >= OUVERTURE_CAPSULE;
  return { nb: lignes.length, ouverture: OUVERTURE_CAPSULE, ouverte: ouverte,
    mots: ouverte ? lignes.map(r => ({ date: formatDate(r[0]), noms: String(r[2]), de: String(r[3]), texte: String(r[4]) })) : [] };
}

// ---------- Selfies envoyés par les invités (dossier Drive + vignettes dans l'onglet caché « Selfies ») ----------
const DOSSIER_SELFIES = 'Selfies mariage Victor & Valiha';
function dossierSelfies() {
  const it = DriveApp.getFoldersByName(DOSSIER_SELFIES);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DOSSIER_SELFIES);
}
function feuilleSelfies() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Selfies');
  if (!sh) { sh = ss.insertSheet('Selfies'); sh.getRange(1, 1, 1, 6).setValues([['Date', 'Code', 'Faire-part', 'De la part de', 'Fichier', 'Vignette']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.hideSheet(); }
  return sh;
}
function deposerSelfie(code, p) {
  const l = trouver(code); if (!l) return { erreur: true, message: 'Lien inconnu' };
  const m = String(p.image || '').match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/), v = String(p.vignette || '');
  if (!m || m[1].length > 4000000) return { erreur: true, message: 'Photo illisible ou trop grande' };
  if (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(v) || v.length > 45000) return { erreur: true, message: 'Vignette illisible' };
  const sh = feuilleSelfies();
  const deja = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().filter(r => String(r[0]) === code).length : 0;
  if (deja >= 30) return { erreur: true, message: 'Vous avez déjà envoyé beaucoup de photos 😊' };
  const noms = String(feuille().getRange(l, C.noms).getValue()), de = String(p.de || '').trim().slice(0, 120);
  const nom = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd HH-mm-ss') + ' ' + code.toUpperCase() + '.jpg';
  const f = dossierSelfies().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', nom));
  sh.appendRow([new Date(), code, sur(noms), sur(de), f.getId(), v]);
  try { journal(noms + ' (' + code.toUpperCase() + ')', 'A envoyé un selfie', de); } catch (err) {}
  return { ok: true };
}
function lireSelfies() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Selfies');
  if (!sh || sh.getLastRow() < 2) return { total: 0, liste: [], dossier: '' };
  const n = sh.getLastRow() - 1, debut = Math.max(2, sh.getLastRow() - 59);   // les 60 plus récents
  const v = sh.getRange(debut, 1, sh.getLastRow() - debut + 1, 6).getValues().reverse();
  let dossier = ''; try { dossier = dossierSelfies().getUrl(); } catch (e) {}
  return { total: n, dossier: dossier, liste: v.map(r => ({ date: formatDate(r[0]), noms: String(r[2]), de: String(r[3]), id: String(r[4]), url: 'https://drive.google.com/file/d/' + r[4] + '/view', vignette: String(r[5]) })) };
}

// ---------- Jeu « La parola del giorno » : 5 mots italiens par jour, classements séparés ----------
// Onglet caché « Jeu » : Date | Code | Faire-part | Prénom | Jour | Mot (1 à 5, ou 6 et 7 = jeux tirés à la roulette) | Bon (points, sans le coefficient) | Fini (oui = partie terminée)
const MOTS_PAR_JOUR = 5, MOT_JEU = 6, MOT_JEU2 = 7, MAX_JEU = 10, JEUX_PAR_JOUR = 2;   // mots 6 et 7 = jeux tirés à la roulette, 10 points maximum chacun (une seule ligne chacun par personne et par jour)
function feuilleJeu() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Jeu');
  if (!sh) { sh = ss.insertSheet('Jeu'); sh.getRange(1, 1, 1, 7).setValues([['Date', 'Code', 'Faire-part', 'Prénom', 'Jour', 'Mot', 'Bon']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.hideSheet(); }
  if (!sh.getRange(1, 8).getValue()) sh.getRange(1, 8).setValue('Fini').setFontWeight('bold');
  return sh;
}
// ---------- Coefficient de régularité : plus on joue de jours de suite, plus les points du jour comptent ----------
// [jours de suite, coefficient]. Un jour compte si un des deux jeux est fini ; un jour manqué fait descendre d'un seul palier, au début de ce palier.
// Le Sheet garde les points de base : le coefficient est appliqué ici, au total de chaque jour, arrondi au point le plus proche.
const PALIERS = [[0, 1], [3, 1.2], [7, 1.5], [14, 2]];
function palierJeu(n) { let k = 0; PALIERS.forEach((p, i) => { if (n >= p[0]) k = i; }); return k; }
// Premier jour avec coefficient : le lendemain de la mise en place, pour ne pas changer les points déjà gagnés
function debutCoef(auj) {
  const P = PropertiesService.getScriptProperties(); let d = P.getProperty('COEF_DEBUT');
  if (!d) { d = jourPlus(auj, 1); P.setProperty('COEF_DEBUT', d); }
  return d;
}
function jourPlus(j, n) { const d = new Date(j + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
// L = lignes d'une seule personne (Code | Faire-part | Prénom | Jour | Mot | Bon | Fini) → total avec coefficients et série en cours
function pointsJeu(L, auj, debut) {
  const J = {}; let total = 0, n = 0;
  L.forEach(r => {
    const j = String(r[3]), m = Number(r[4]), x = J[j] = J[j] || { pts: 0, mots: 0, fini: false };
    x.pts += Number(r[5]) || 0;
    if (m <= MOTS_PAR_JOUR) { if (++x.mots >= MOTS_PAR_JOUR) x.fini = true; }
    else if (j < debut || r[6]) x.fini = true;   // avant la mise en place, la fin de partie n'était pas notée
  });
  const coef = j => j < debut || j === JOUR_MARIAGE ? 1 : PALIERS[palierJeu(n + 1)][1];
  const jours = Object.keys(J).filter(j => /^\d{4}-\d\d-\d\d$/.test(j)).sort();
  for (let j = jours[0]; j && j < auj; j = jourPlus(j, 1)) {
    if (J[j]) total += Math.round(J[j].pts * coef(j));
    n = J[j] && J[j].fini ? n + 1 : PALIERS[Math.max(0, palierJeu(n) - 1)][0];
  }
  const t = J[auj], c = coef(auj);
  if (t) total += Math.round(t.pts * c);
  return { total: total, coef: { jour: auj, serie: n, joue: !!(t && t.fini), c: c } };
}
function parJoueur(lignes) { const g = {}; lignes.forEach(r => { const k = String(r[0]) + '|' + cleJeu(r[2]); (g[k] = g[k] || []).push(r); }); return g; }
function cleJeu(s) { return String(s || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' '); }
function jeu(code, p) {
  const l = trouver(code); if (!l) return { erreur: true, message: 'Lien inconnu' };
  const sh = feuilleJeu();
  const lignes = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 7).getValues() : [];   // Code | Faire-part | Prénom | Jour | Mot | Bon | Fini
  let res = { ok: true };
  if (p.prenom !== undefined) {
    const prenom = String(p.prenom || '').trim().slice(0, 40), jour = String(p.jour || ''), mot = Number(p.mot);
    const auj = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd');
    if (!prenom) return { erreur: true, message: 'Indiquez votre prénom' };
    if (jour !== auj) return { erreur: true, message: "Ces mots ne sont plus ceux du jour" };
    if (jour > JOUR_BRUNCH) return { erreur: true, message: 'Le jeu est terminé' };
    if (!(mot >= 1 && mot <= MOT_JEU2) || mot % 1) return { erreur: true, message: 'Mot inconnu' };
    const k = cleJeu(prenom);
    // Deux jeux par personne et par jour : les 5 mots comptent pour un jeu, le mot 6 et le mot 7 pour un jeu chacun
    const jeuDe = m => Math.max(Number(m), MOTS_PAR_JOUR), faits = lignes.filter(r => String(r[0]) === code && cleJeu(r[2]) === k && String(r[3]) === jour).map(r => jeuDe(r[4])).filter((x, i, a) => a.indexOf(x) === i);
    const enTrop = faits.indexOf(jeuDe(mot)) < 0 && faits.length >= JEUX_PAR_JOUR;
    const duJour = lignes.filter(r => String(r[0]) === code && cleJeu(r[2]) === k && String(r[3]) === jour && Number(r[4]) <= MOTS_PAR_JOUR);
    if (enTrop) res = { ok: true, deja: true };
    else if (mot >= MOT_JEU) {   // jeu du jour : le score monte au fil de la partie, on garde le meilleur
      const pts = Math.min(MAX_JEU, Math.max(0, Math.round(Number(p.pts) || 0))) * (jour === JOUR_MARIAGE ? 2 : 1);
      const n = lignes.findIndex(r => String(r[0]) === code && cleJeu(r[2]) === k && String(r[3]) === jour && Number(r[4]) === mot);
      if (n < 0) {
        const noms = String(feuille().getRange(l, C.noms).getValue());
        sh.appendRow([new Date(), code, sur(noms), sur(prenom), "'" + jour, mot, pts, p.fini ? 'oui' : '']);
        lignes.push([code, noms, prenom, jour, mot, pts, p.fini ? 'oui' : '']);
      } else {
        const mieux = pts > (Number(lignes[n][5]) || 0), fin = p.fini && !lignes[n][6];
        if (mieux) { sh.getRange(n + 2, 7).setValue(pts); lignes[n][5] = pts; }
        if (fin) { sh.getRange(n + 2, 8).setValue('oui'); lignes[n][6] = 'oui'; }
        if (!mieux && !fin) res = { ok: true, deja: true };
      }
    }
    else if (duJour.some(r => Number(r[4]) === mot) || duJour.length >= MOTS_PAR_JOUR) res = { ok: true, deja: true };
    else {
      const ligne = [code, String(feuille().getRange(l, C.noms).getValue()), prenom, jour, mot, p.bon ? Math.min(3, Math.max(1, Math.round(Number(p.pts) || 1))) * (jour === JOUR_MARIAGE ? 2 : 1) : 0];   // 1 à 3 points selon la difficulté, double le Jour J
      sh.appendRow([new Date(), code, sur(ligne[1]), sur(prenom), "'" + jour, mot, ligne[5]]);
      lignes.push(ligne);
    }
  }
  if (p.etat) {   // le téléphone a oublié sa partie : on renvoie les mots déjà joués aujourd'hui sous ce prénom
    const k = cleJeu(p.etat), auj = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd');
    res.aujourdhui = lignes.filter(r => String(r[0]) === code && cleJeu(r[2]) === k && String(r[3]) === auj && Number(r[4]) <= MOTS_PAR_JOUR).map(r => ({ mot: Number(r[4]), bon: Number(r[5]) || 0 }));
    [[MOT_JEU, 'jeuDuJour'], [MOT_JEU2, 'jeuDuJour2']].forEach(x => {
      const jj = lignes.find(r => String(r[0]) === code && cleJeu(r[2]) === k && String(r[3]) === auj && Number(r[4]) === x[0]);
      if (jj) res[x[1]] = (Number(jj[5]) || 0) / (auj === JOUR_MARIAGE ? 2 : 1);
    });
    res.jours = lignes.filter(r => String(r[0]) === code && cleJeu(r[2]) === k).map(r => String(r[3])).filter((j, i, a) => a.indexOf(j) === i);
  }
  const qui = p.prenom !== undefined ? p.prenom : p.etat;
  const cejour = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd'), debut = debutCoef(cejour);
  if (qui) { const k = cleJeu(qui), x = pointsJeu(lignes.filter(r => String(r[0]) === code && cleJeu(r[2]) === k), cejour, debut); res.total = x.total; res.coef = x.coef; }   // compteur et série de la personne
  if (p.mesJoueurs) {   // prénoms qui ont déjà joué avec ce faire-part (pour reprendre sa partie sans rien retaper)
    const vus = {};
    lignes.forEach(r => { if (String(r[0]) === code) { const k = cleJeu(r[2]); if (!vus[k]) vus[k] = String(r[2]).trim(); } });
    res.prenoms = Object.keys(vus).map(k => vus[k]);
  }
  res.classement = classementJeu(lignes, code, cejour, debut);
  return res;
}
const MARIES_DEPUIS = '2027-01-01';
function classementJeu(lignes, moi, auj, debut) {
  const g = {}, P = parJoueur(lignes);
  lignes.forEach(r => {
    const code = String(r[0]), t = typeDe(code);
    const k = code + '|' + cleJeu(r[2]);
    if (!g[k]) g[k] = { prenom: String(r[2]).trim(), points: pointsJeu(P[k], auj, debut).total, joues: 0, groupe: t === 'chef' ? 'maries' : t === 'brunch' ? 'brunch' : 'mariage', toi: code === moi, dernier: '' };
    g[k].joues++; if (String(r[3]) > g[k].dernier) g[k].dernier = String(r[3]);
  });
  const L = Object.keys(g).map(k => g[k]).sort((a, b) => b.points - a.points || a.joues - b.joues || a.prenom.localeCompare(b.prenom));
  const top = gr => L.filter(x => x.groupe === gr).slice(0, 30).map(x => ({ prenom: x.prenom, points: x.points, joues: x.joues, toi: x.toi }));
  // chaque groupe ne voit que son propre classement (les mariés voient les deux)
  const t = typeDe(moi);
  const c = t === 'chef' ? { mariage: top('mariage'), brunch: top('brunch') } : t === 'brunch' ? { brunch: top('brunch') } : { mariage: top('mariage') };
  // les mariés sont montrés à tous, hors concours ; les prénoms d'essai de décembre, jamais rejoués depuis, restent cachés
  c.maries = L.filter(x => x.groupe === 'maries' && x.dernier >= MARIES_DEPUIS).map(x => ({ prenom: x.prenom, points: x.points, joues: x.joues }));
  return c;
}
// Pour l'onglet 🛠️ : tous les joueurs (mariés compris), avec leur faire-part
function statsJeu() {
  const sh = feuilleJeu(), g = {};
  const lignes = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 7).getValues() : [];
  const auj = Utilities.formatDate(new Date(), FUSEAU, 'yyyy-MM-dd'), debut = debutCoef(auj), P = parJoueur(lignes);
  lignes.forEach(r => {
    const code = String(r[0]), k = code + '|' + cleJeu(r[2]), t = typeDe(code);
    if (!g[k]) g[k] = { code: code, noms: String(r[1]), prenom: String(r[2]).trim(), points: pointsJeu(P[k], auj, debut).total, joues: 0, dernier: '', groupe: t === 'chef' ? 'maries' : t === 'brunch' ? 'brunch' : 'mariage' };
    g[k].joues++; if (String(r[3]) > g[k].dernier) g[k].dernier = String(r[3]);
  });
  return { joueurs: Object.keys(g).map(k => g[k]).sort((a, b) => b.points - a.points || a.prenom.localeCompare(b.prenom)), reponses: lignes.length };
}
