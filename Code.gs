/**
 * AGORA — brainstorming collaboratif léger
 * Backend Google Apps Script (script lié à un Google Sheets). Voir README.md.
 */

const SCHEMA = {
  Participants: ['id', 'code', 'prenom', 'nom', 'createdAt'],
  Sessions: ['id', 'titre', 'description', 'createurId', 'acces', 'codeAcces', 'aveugle', 'anonyme', 'revele', 'statut', 'createdAt'],
  Membres: ['sessionId', 'participantId', 'createdAt'],
  Propositions: ['id', 'sessionId', 'auteurId', 'texte', 'statut', 'createdAt', 'editedAt', 'extras'],
  Votes: ['propId', 'participantId', 'createdAt'],
  Commentaires: ['id', 'propId', 'auteurId', 'texte', 'createdAt'],
  Medias: ['id', 'propId', 'auteurId', 'nom', 'mime', 'taille', 'driveId', 'createdAt']
};
const STATUTS = ['nouvelle', 'retenue', 'etudier', 'ecartee'];
const MAX = { titre: 120, description: 500, texte: 800, commentaire: 500, nom: 50 };
const MAX_FILES = 5, MAX_BYTES = 50 * 1024 * 1024, MAX_EXTRAS = 10;
const BLOCKED_EXT = ['exe', 'msi', 'bat', 'cmd', 'com', 'scr', 'vbs', 'js', 'jar', 'apk', 'sh', 'ps1', 'dll', 'app', 'dmg', 'php', 'html', 'htm'];
const ALPHA = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
const WRITES = ['register', 'createSession', 'joinByCode', 'updateSession', 'addProposal', 'editProposal',
  'setStatus', 'deleteProposal', 'toggleVote', 'addComment', 'deleteComment', 'initUpload', 'finalizeUpload'];

/* ------------------------------ Entrées web ------------------------------ */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
/** Appelé par le front hébergé (GitHub Pages) via fetch POST en text/plain (évite le preflight CORS). */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = api(String(b.action || ''), b.p || {});
  } catch (err) { out = { ok: false, error: 'Requête invalide.' }; }
  return json_(out);
}
function doGet() { return json_({ ok: true, data: 'Agora API en ligne' }); }

/** Point d'entrée unique appelé par google.script.run. */
function api(action, p) {
  try {
    if (!Object.prototype.hasOwnProperty.call(H, action)) throw new Error('Action inconnue.');
    ensure_();
    p = p || {};
    if (WRITES.indexOf(action) < 0) return { ok: true, data: H[action](p) };
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return { ok: true, data: H[action](p) }; } finally { lock.releaseLock(); }
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  }
}

/** À lancer une fois à la main pour créer les onglets (sinon créés au premier appel). */
function setup() { CacheService.getScriptCache().remove('ready2'); ensure_(); folder_(); }

/* ------------------------------ Accès Sheets ------------------------------ */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function ensure_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('ready2')) return;
  const ss = ss_();
  Object.keys(SCHEMA).forEach(function (name) {
    const cols = SCHEMA[name];
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@'); // tout en texte
      sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
      sh.setFrozenRows(1);
      return;
    }
    // migration : ajoute à la fin les colonnes manquantes d'un ancien schéma
    const have = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].filter(String).length : 0;
    for (let i = have; i < cols.length; i++) {
      sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
      sh.getRange(1, i + 1).setValue(cols[i]).setFontWeight('bold');
    }
  });
  ['Feuille 1', 'Sheet1', 'Feuil1'].forEach(function (n) {
    const d = ss.getSheetByName(n);
    if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  });
  cache.put('ready2', '1', 21600);
}

function table(name) {
  const sh = ss_().getSheetByName(name), cols = SCHEMA[name], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = String(r[j]); });
    return o;
  });
}
function rowOf_(name, o) { return SCHEMA[name].map(function (c) { return o[c] === undefined ? '' : String(o[c]); }); }
function insert(name, o) { ss_().getSheetByName(name).appendRow(rowOf_(name, o)); return o; }
function save(name, o) {
  ss_().getSheetByName(name).getRange(o._row, 1, 1, SCHEMA[name].length).setValues([rowOf_(name, o)]);
}
function removeWhere(name, pred) {
  const sh = ss_().getSheetByName(name);
  table(name).filter(pred).map(function (o) { return o._row; }).sort(function (a, b) { return b - a; })
    .forEach(function (r) { sh.deleteRow(r); });
}

/* ------------------------------ Utilitaires ------------------------------ */

function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function rand_(n) { let s = ''; for (let i = 0; i < n; i++) s += ALPHA.charAt(Math.floor(Math.random() * ALPHA.length)); return s; }
function newCode_() { return 'AGO-' + rand_(4) + '-' + rand_(4); }
function bool_(v) { return v === true || String(v).toLowerCase() === 'true'; }
function clean_(s, max) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, max); }
function text_(s, max) { return String(s == null ? '' : s).replace(/\r/g, '').trim().slice(0, max); }
function cut_(s, n) { s = String(s); return s.length > n ? s.slice(0, n - 1) + '…' : s; }
function parseExtras_(s) { try { const a = JSON.parse(s || '[]'); return Array.isArray(a) ? a.map(String) : []; } catch (e) { return []; } }
function cleanExtras_(a) {
  if (!Array.isArray(a)) return [];
  return a.map(function (t) { return text_(t, MAX.texte); }).filter(function (t) { return t; }).slice(0, MAX_EXTRAS);
}
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('MEDIA_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Agora - médias');
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  props.setProperty('MEDIA_FOLDER', f.getId());
  return f;
}
function dropMedias_(rows) {
  rows.forEach(function (m) { try { DriveApp.getFileById(m.driveId).setTrashed(true); } catch (e) {} });
  const ids = {}; rows.forEach(function (m) { ids[m.id] = 1; });
  removeWhere('Medias', function (m) { return ids[m.id]; });
}
function pub_(u) { return { id: u.id, prenom: u.prenom, nom: u.nom }; }

function auth_(p) {
  const code = String(p.code || '').trim().toUpperCase();
  if (!code) throw new Error('Code personnel requis.');
  const u = table('Participants').filter(function (x) { return x.code.toUpperCase() === code; })[0];
  if (!u) throw new Error('Code inconnu.');
  return u;
}
function session_(id) {
  const s = table('Sessions').filter(function (x) { return x.id === String(id); })[0];
  if (!s) throw new Error('Session introuvable.');
  return s;
}
function isMember_(sid, uid) {
  return table('Membres').some(function (m) { return m.sessionId === sid && m.participantId === uid; });
}
function access_(s, u) {
  if (s.createurId === u.id || s.acces === 'public' || isMember_(s.id, u.id)) return true;
  throw new Error('Accès refusé à cette session.');
}
function master_(s, u) { if (s.createurId !== u.id) throw new Error('Réservé au maître de session.'); }

/* ------------------------------ Vue d'une session ------------------------------ */

/** Construit ce que `u` a le droit de voir (mode aveugle / anonymat appliqués côté serveur). */
function view_(s, u) {
  const master = s.createurId === u.id;
  const blind = bool_(s.aveugle) && !bool_(s.revele);
  const anon = bool_(s.anonyme);
  const open = s.statut !== 'fermee';
  const users = {};
  table('Participants').forEach(function (x) { users[x.id] = x; });
  const name = function (id) { const x = users[id]; return x ? x.prenom + ' ' + x.nom : '?'; };
  const who = function (id) { return id === u.id ? 'Vous' : (anon && !master ? 'Anonyme' : name(id)); };

  const all = table('Propositions').filter(function (x) { return x.sessionId === s.id; });
  const ids = {};
  all.forEach(function (x) { ids[x.id] = 1; });
  const votes = blind ? [] : table('Votes').filter(function (v) { return ids[v.propId]; });
  const comms = blind ? [] : table('Commentaires').filter(function (c) { return ids[c.propId]; });
  const meds = table('Medias').filter(function (m) { return ids[m.propId]; });
  const authors = {};
  all.forEach(function (x) { authors[x.auteurId] = 1; });

  const shown = (blind && !master) ? all.filter(function (x) { return x.auteurId === u.id; }) : all;
  const props = shown.map(function (x) {
    const pv = votes.filter(function (v) { return v.propId === x.id; });
    const mine = x.auteurId === u.id;
    return {
      id: x.id, texte: x.texte, statut: x.statut, auteur: who(x.auteurId), mine: mine,
      createdAt: +x.createdAt, edited: !!x.editedAt,
      extras: parseExtras_(x.extras),
      medias: meds.filter(function (m) { return m.propId === x.id; }).map(function (m) {
        return { id: m.id, nom: m.nom, mime: m.mime, taille: +m.taille, fid: m.driveId };
      }),
      votes: blind ? null : pv.length,
      voted: pv.some(function (v) { return v.participantId === u.id; }),
      comments: comms.filter(function (c) { return c.propId === x.id; })
        .sort(function (a, b) { return a.createdAt - b.createdAt; })
        .map(function (c) {
          return { id: c.id, texte: c.texte, auteur: who(c.auteurId), mine: c.auteurId === u.id,
            createdAt: +c.createdAt, canDelete: c.auteurId === u.id || master };
        }),
      canEdit: master || (mine && open),
      canDelete: master || (mine && open)
    };
  });

  return {
    me: pub_(u),
    session: {
      id: s.id, titre: s.titre, description: s.description, acces: s.acces,
      codeAcces: master ? s.codeAcces : '', aveugle: bool_(s.aveugle), anonyme: anon,
      revele: bool_(s.revele), statut: open ? 'ouverte' : 'fermee', isMaster: master, blindActive: blind,
      createdAt: +s.createdAt, maitre: name(s.createurId),
      nbProps: all.length, nbContributeurs: Object.keys(authors).length
    },
    propositions: props
  };
}

/* ------------------------------ Handlers ------------------------------ */

const H = {};

H.register = function (p) {
  const prenom = clean_(p.prenom, MAX.nom), nom = clean_(p.nom, MAX.nom);
  if (!prenom || !nom) throw new Error('Prénom et nom requis.');
  const key = (prenom + ' ' + nom).toLowerCase();
  const exists = table('Participants').some(function (x) { return (x.prenom + ' ' + x.nom).toLowerCase() === key; });
  if (exists) throw new Error('Un profil existe déjà à ce nom. Utilise ton code (« J\u2019ai déjà un code »), ou précise ton nom (ex. « Martin (Compta) »).');
  const u = { id: uid_(), code: newCode_(), prenom: prenom, nom: nom, createdAt: Date.now() };
  insert('Participants', u);
  return { code: u.code, user: pub_(u) };
};

H.login = function (p) { return { user: pub_(auth_(p)) }; };

H.listSessions = function (p) {
  const u = auth_(p);
  const mem = {}, counts = {};
  table('Membres').forEach(function (m) { if (m.participantId === u.id) mem[m.sessionId] = 1; });
  table('Propositions').forEach(function (x) { counts[x.sessionId] = (counts[x.sessionId] || 0) + 1; });
  return table('Sessions')
    .filter(function (s) { return s.createurId === u.id || s.acces === 'public' || mem[s.id]; })
    .map(function (s) {
      return { id: s.id, titre: s.titre, description: s.description, statut: s.statut === 'fermee' ? 'fermee' : 'ouverte',
        acces: s.acces, aveugle: bool_(s.aveugle), anonyme: bool_(s.anonyme), isMaster: s.createurId === u.id,
        nbProps: counts[s.id] || 0, createdAt: +s.createdAt };
    })
    .sort(function (a, b) { return b.createdAt - a.createdAt; });
};

H.createSession = function (p) {
  const u = auth_(p);
  const titre = clean_(p.titre, MAX.titre);
  if (!titre) throw new Error('Un titre est nécessaire.');
  const acces = p.acces === 'code' ? 'code' : 'public';
  const s = {
    id: uid_(), titre: titre, description: text_(p.description, MAX.description), createurId: u.id, acces: acces,
    codeAcces: acces === 'code' ? rand_(6) : '', aveugle: String(!!p.aveugle), anonyme: String(!!p.anonyme),
    revele: 'false', statut: 'ouverte', createdAt: Date.now()
  };
  insert('Sessions', s);
  insert('Membres', { sessionId: s.id, participantId: u.id, createdAt: Date.now() });
  return view_(s, u);
};

H.joinByCode = function (p) {
  const u = auth_(p);
  const c = String(p.sessionCode || '').trim().toUpperCase();
  if (!c) throw new Error('Code de session requis.');
  const s = table('Sessions').filter(function (x) { return x.acces === 'code' && x.codeAcces.toUpperCase() === c; })[0];
  if (!s) throw new Error('Aucune session avec ce code.');
  if (!isMember_(s.id, u.id)) insert('Membres', { sessionId: s.id, participantId: u.id, createdAt: Date.now() });
  return view_(s, u);
};

H.getSession = function (p) {
  const u = auth_(p), s = session_(p.sessionId);
  access_(s, u);
  return view_(s, u);
};

H.updateSession = function (p) {
  const u = auth_(p), s = session_(p.sessionId);
  master_(s, u);
  const f = p.fields || {};
  if ('titre' in f) {
    const t = clean_(f.titre, MAX.titre);
    if (!t) throw new Error('Un titre est nécessaire.');
    s.titre = t;
  }
  if ('description' in f) s.description = text_(f.description, MAX.description);
  if ('acces' in f) {
    if (f.acces !== 'public' && f.acces !== 'code') throw new Error('Accès invalide.');
    s.acces = f.acces;
    if (s.acces === 'code' && !s.codeAcces) s.codeAcces = rand_(6);
  }
  if ('aveugle' in f) { s.aveugle = String(!!f.aveugle); if (f.aveugle && !('revele' in f)) s.revele = 'false'; }
  if ('anonyme' in f) s.anonyme = String(!!f.anonyme);
  if ('revele' in f) s.revele = String(!!f.revele);
  if ('statut' in f) s.statut = f.statut === 'fermee' ? 'fermee' : 'ouverte';
  if (f.regenCode) s.codeAcces = rand_(6);
  save('Sessions', s);
  return view_(s, u);
};

H.addProposal = function (p) {
  const u = auth_(p), s = session_(p.sessionId);
  access_(s, u);
  if (s.statut === 'fermee') throw new Error('Session fermée.');
  const t = text_(p.texte, MAX.texte);
  if (!t) throw new Error('Proposition vide.');
  const id = uid_();
  insert('Propositions', { id: id, sessionId: s.id, auteurId: u.id, texte: t, statut: 'nouvelle', createdAt: Date.now(), editedAt: '',
    extras: JSON.stringify(cleanExtras_(p.extras)) });
  const v = view_(s, u);
  v.newId = id;
  return v;
};

function ctx_(p, propId) {
  const u = auth_(p);
  const x = table('Propositions').filter(function (r) { return r.id === String(propId); })[0];
  if (!x) throw new Error('Proposition introuvable.');
  const s = session_(x.sessionId);
  access_(s, u);
  return { u: u, x: x, s: s, master: s.createurId === u.id, open: s.statut !== 'fermee',
    blind: bool_(s.aveugle) && !bool_(s.revele) };
}

H.editProposal = function (p) {
  const c = ctx_(p, p.id);
  if (!(c.master || (c.x.auteurId === c.u.id && c.open))) throw new Error('Modification non autorisée.');
  const t = text_(p.texte, MAX.texte);
  if (!t) throw new Error('Proposition vide.');
  c.x.texte = t; c.x.editedAt = Date.now();
  if ('extras' in p) c.x.extras = JSON.stringify(cleanExtras_(p.extras));
  if (Array.isArray(p.removeMedia) && p.removeMedia.length) {
    const rm = {}; p.removeMedia.forEach(function (i) { rm[String(i)] = 1; });
    dropMedias_(table('Medias').filter(function (m) { return m.propId === c.x.id && rm[m.id]; }));
  }
  save('Propositions', c.x);
  return view_(c.s, c.u);
};

H.setStatus = function (p) {
  const c = ctx_(p, p.id);
  if (!c.master) throw new Error('Réservé au maître de session.');
  if (STATUTS.indexOf(p.statut) < 0) throw new Error('Statut invalide.');
  c.x.statut = p.statut;
  save('Propositions', c.x);
  return view_(c.s, c.u);
};

H.deleteProposal = function (p) {
  const c = ctx_(p, p.id);
  if (!(c.master || (c.x.auteurId === c.u.id && c.open))) throw new Error('Suppression non autorisée.');
  const id = c.x.id;
  dropMedias_(table('Medias').filter(function (m) { return m.propId === id; }));
  removeWhere('Votes', function (v) { return v.propId === id; });
  removeWhere('Commentaires', function (m) { return m.propId === id; });
  removeWhere('Propositions', function (r) { return r.id === id; });
  return view_(c.s, c.u);
};

H.toggleVote = function (p) {
  const c = ctx_(p, p.id);
  if (!c.open) throw new Error('Session fermée.');
  if (c.blind) throw new Error('Les votes ouvrent à la révélation.');
  const mine = table('Votes').filter(function (v) { return v.propId === c.x.id && v.participantId === c.u.id; });
  if (mine.length) removeWhere('Votes', function (v) { return v.propId === c.x.id && v.participantId === c.u.id; });
  else insert('Votes', { propId: c.x.id, participantId: c.u.id, createdAt: Date.now() });
  return view_(c.s, c.u);
};

H.addComment = function (p) {
  const c = ctx_(p, p.propId);
  if (!c.open) throw new Error('Session fermée.');
  if (c.blind) throw new Error('Les commentaires ouvrent à la révélation.');
  const t = text_(p.texte, MAX.commentaire);
  if (!t) throw new Error('Commentaire vide.');
  insert('Commentaires', { id: uid_(), propId: c.x.id, auteurId: c.u.id, texte: t, createdAt: Date.now() });
  return view_(c.s, c.u);
};

H.deleteComment = function (p) {
  const u = auth_(p);
  const m = table('Commentaires').filter(function (r) { return r.id === String(p.id); })[0];
  if (!m) throw new Error('Commentaire introuvable.');
  const x = table('Propositions').filter(function (r) { return r.id === m.propId; })[0];
  const s = session_(x.sessionId);
  access_(s, u);
  if (!(m.auteurId === u.id || s.createurId === u.id)) throw new Error('Suppression non autorisée.');
  removeWhere('Commentaires', function (r) { return r.id === m.id; });
  return view_(s, u);
};

/* Upload direct navigateur -> Drive (session reprenable) : le serveur ne fait que l'autoriser puis l'enregistrer. */
H.initUpload = function (p) {
  const c = ctx_(p, p.propId);
  if (!c.open) throw new Error('Session fermée.');
  if (!(c.master || c.x.auteurId === c.u.id)) throw new Error('Réservé à l\u2019auteur de la proposition.');
  const name = clean_(p.name, 120) || 'fichier';
  const size = Number(p.size) || 0;
  const mime = clean_(p.mime, 100) || 'application/octet-stream';
  if (size <= 0 || size > MAX_BYTES) throw new Error('Fichier trop volumineux (50 Mo maximum).');
  const ext = name.indexOf('.') >= 0 ? name.split('.').pop().toLowerCase() : '';
  if (ext && BLOCKED_EXT.indexOf(ext) >= 0) throw new Error('Type de fichier non autorisé (.' + ext + ').');
  if (table('Medias').filter(function (m) { return m.propId === c.x.id; }).length >= MAX_FILES) throw new Error('5 fichiers maximum par proposition.');
  const origin = /^https?:\/\/[\w.\-]+(:\d+)?$/.test(String(p.origin || '')) ? String(p.origin) : '';
  const token = 'up' + uid_() + uid_();
  const headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime, 'X-Upload-Content-Length': String(size) };
  if (origin) headers.Origin = origin;
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
    method: 'post', contentType: 'application/json; charset=UTF-8', headers: headers, muteHttpExceptions: true,
    payload: JSON.stringify({ name: token, parents: [folder_().getId()], mimeType: mime })
  });
  if (res.getResponseCode() >= 300) throw new Error('Envoi impossible (Drive ' + res.getResponseCode() + ').');
  const h = res.getAllHeaders();
  const url = h['Location'] || h['location'];
  if (!url) throw new Error('Envoi impossible (pas d\u2019URL de transfert).');
  CacheService.getScriptCache().put('up_' + token, JSON.stringify({ uid: c.u.id, propId: c.x.id, name: name, mime: mime }), 21600);
  return { url: url, token: token };
};

H.finalizeUpload = function (p) {
  const u = auth_(p), cache = CacheService.getScriptCache();
  const raw = cache.get('up_' + String(p.token));
  if (!raw) throw new Error('Envoi expiré ou inconnu.');
  const m = JSON.parse(raw);
  if (m.uid !== u.id) throw new Error('Envoi non autorisé.');
  const it = folder_().getFilesByName(String(p.token));
  if (!it.hasNext()) throw new Error('Fichier non reçu par Drive.');
  const f = it.next();
  const x = table('Propositions').filter(function (r) { return r.id === m.propId; })[0];
  if (!x) { f.setTrashed(true); throw new Error('Proposition introuvable.'); }
  const s = session_(x.sessionId);
  const have = table('Medias').filter(function (r) { return r.propId === x.id; }).length;
  const size = f.getSize();
  if (size > MAX_BYTES || have >= MAX_FILES) { f.setTrashed(true); throw new Error('Fichier refusé (taille ou nombre maximum).'); }
  try { f.setName(m.name); } catch (e) {}
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  insert('Medias', { id: uid_(), propId: x.id, auteurId: u.id, nom: m.name, mime: m.mime, taille: size, driveId: f.getId(), createdAt: Date.now() });
  cache.remove('up_' + String(p.token));
  return view_(s, u);
};

H.myContributions = function (p) {
  const u = auth_(p);
  const sess = {}, props = {}, vc = {};
  table('Sessions').forEach(function (s) { sess[s.id] = s; });
  table('Propositions').forEach(function (x) { props[x.id] = x; });
  const allVotes = table('Votes');
  allVotes.forEach(function (v) { vc[v.propId] = (vc[v.propId] || 0) + 1; });
  const ttl = function (id) { return sess[id] ? sess[id].titre : '(session supprimée)'; };
  const blindOf = function (id) { const s = sess[id]; return !!s && bool_(s.aveugle) && !bool_(s.revele); };
  const byDate = function (a, b) { return b.createdAt - a.createdAt; };

  const propositions = Object.keys(props).map(function (k) { return props[k]; })
    .filter(function (x) { return x.auteurId === u.id; })
    .map(function (x) {
      return { id: x.id, sessionId: x.sessionId, session: ttl(x.sessionId), texte: x.texte, statut: x.statut,
        votes: blindOf(x.sessionId) ? null : (vc[x.id] || 0), createdAt: +x.createdAt };
    }).sort(byDate).slice(0, 200);

  const commentaires = table('Commentaires').filter(function (c) { return c.auteurId === u.id; })
    .map(function (c) {
      const x = props[c.propId];
      return { id: c.id, sessionId: x ? x.sessionId : '', session: x ? ttl(x.sessionId) : '—',
        propTexte: x ? cut_(x.texte, 90) : '(proposition supprimée)', texte: c.texte, createdAt: +c.createdAt };
    }).sort(byDate).slice(0, 200);

  const votes = allVotes.filter(function (v) { return v.participantId === u.id && props[v.propId]; })
    .map(function (v) {
      const x = props[v.propId];
      return { propId: v.propId, sessionId: x.sessionId, session: ttl(x.sessionId), propTexte: cut_(x.texte, 90), createdAt: +v.createdAt };
    }).sort(byDate).slice(0, 200);

  return { propositions: propositions, commentaires: commentaires, votes: votes };
};