const SHEET_NAMES = {
  USERS: 'Utilisateurs',
  SESSIONS: 'Sessions',
  PROPOSALS: 'Propositions',
  COMMENTS: 'Commentaires',
  VOTES: 'Votes'
};

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || 'bootstrap';
    ensureSchema();

    if (action === 'bootstrap') {
      const userCode = (params.userCode || '').trim().toUpperCase();
      return jsonResponse({
        ok: true,
        data: getBootstrapData(userCode)
      });
    }

    if (action === 'session') {
      const sessionId = (params.sessionId || '').trim();
      const userCode = (params.userCode || '').trim().toUpperCase();
      return jsonResponse({
        ok: true,
        data: getSessionPayload(sessionId, userCode)
      });
    }

    return jsonResponse({ ok: false, error: 'Action GET inconnue.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSchema();
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';
    const userCode = (body.userCode || '').trim().toUpperCase();

    if (action === 'registerUser') {
      const firstName = (body.firstName || '').trim();
      const lastName = (body.lastName || '').trim();
      if (!firstName || !lastName) {
        return jsonResponse({ ok: false, error: 'Le prénom et le nom sont obligatoires.' });
      }
      const user = createUser(firstName, lastName);
      return jsonResponse({ ok: true, user: user, data: getBootstrapData(user.code) });
    }

    if (action === 'loginByCode') {
      if (!userCode) {
        return jsonResponse({ ok: false, error: 'Veuillez renseigner un code de connexion.' });
      }
      const user = findUserByCode(userCode);
      if (!user) {
        return jsonResponse({ ok: false, error: 'Code de connexion introuvable.' });
      }
      return jsonResponse({ ok: true, user: user, data: getBootstrapData(user.code) });
    }

    if (action === 'updateProfile') {
      const user = requireUser(userCode);
      const firstName = (body.firstName || '').trim();
      const lastName = (body.lastName || '').trim();
      if (!firstName || !lastName) {
        return jsonResponse({ ok: false, error: 'Le prénom et le nom sont obligatoires.' });
      }
      const updated = updateUserProfile(user.id, firstName, lastName);
      return jsonResponse({ ok: true, user: updated, data: getBootstrapData(updated.code) });
    }

    if (action === 'createSession') {
      const user = requireUser(userCode);
      const title = (body.title || '').trim();
      const description = (body.description || '').trim();
      if (!title) {
        return jsonResponse({ ok: false, error: 'Le titre du sujet est obligatoire.' });
      }
      const session = createSession(user, body);
      return jsonResponse({ ok: true, session: session, data: getBootstrapData(user.code) });
    }

    if (action === 'updateSession') {
      const user = requireUser(userCode);
      const sessionId = (body.sessionId || '').trim();
      assertSessionMaster(sessionId, user.id);
      const updated = updateSession(sessionId, body);
      return jsonResponse({ ok: true, session: updated, data: getBootstrapData(user.code) });
    }

    if (action === 'createProposal') {
      const user = requireUser(userCode);
      const sessionId = (body.sessionId || '').trim();
      const session = getSessionRecord(sessionId);
      if (!session) return jsonResponse({ ok: false, error: 'Session introuvable.' });
      if (session.status !== 'open' && session.masterId !== user.id) {
        return jsonResponse({ ok: false, error: 'Cette session n\'accepte plus de nouvelles propositions.' });
      }
      const title = (body.title || '').trim();
      const content = (body.content || '').trim();
      if (!title || !content) {
        return jsonResponse({ ok: false, error: 'Le titre et la description de la proposition sont requis.' });
      }
      const proposal = createProposal(sessionId, user, title, content, body.category || 'Général');
      return jsonResponse({ ok: true, proposal: proposal, data: getBootstrapData(user.code) });
    }

    if (action === 'updateProposal') {
      const user = requireUser(userCode);
      const proposalId = (body.proposalId || '').trim();
      const proposal = getProposalRecord(proposalId);
      if (!proposal) return jsonResponse({ ok: false, error: 'Proposition introuvable.' });
      const session = getSessionRecord(proposal.sessionId);
      const isMaster = session && session.masterId === user.id;
      const isAuthor = proposal.authorId === user.id;
      if (!isMaster && !isAuthor) {
        return jsonResponse({ ok: false, error: 'Droits insuffisants pour modifier cette proposition.' });
      }
      const updated = updateProposal(proposalId, body, isMaster);
      return jsonResponse({ ok: true, proposal: updated, data: getBootstrapData(user.code) });
    }

    if (action === 'toggleVote') {
      const user = requireUser(userCode);
      const proposalId = (body.proposalId || '').trim();
      const result = toggleVote(proposalId, user.id);
      return jsonResponse({ ok: true, result: result, data: getBootstrapData(user.code) });
    }

    if (action === 'addComment') {
      const user = requireUser(userCode);
      const proposalId = (body.proposalId || '').trim();
      const content = (body.content || '').trim();
      if (!content) {
        return jsonResponse({ ok: false, error: 'Le commentaire ne peut pas être vide.' });
      }
      const comment = addComment(proposalId, user, content);
      return jsonResponse({ ok: true, comment: comment, data: getBootstrapData(user.code) });
    }

    return jsonResponse({ ok: false, error: 'Action POST inconnue.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSchema() {
  const ss = getSpreadsheet();
  const schemas = {
    [SHEET_NAMES.USERS]: ['id', 'code', 'firstName', 'lastName', 'createdAt'],
    [SHEET_NAMES.SESSIONS]: ['id', 'title', 'description', 'masterId', 'status', 'blindMode', 'anonymousAuthors', 'createdAt'],
    [SHEET_NAMES.PROPOSALS]: ['id', 'sessionId', 'authorId', 'title', 'content', 'category', 'status', 'createdAt', 'updatedAt'],
    [SHEET_NAMES.COMMENTS]: ['id', 'proposalId', 'sessionId', 'authorId', 'content', 'createdAt'],
    [SHEET_NAMES.VOTES]: ['id', 'proposalId', 'sessionId', 'userId', 'createdAt']
  };

  Object.keys(schemas).forEach(function (name) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    const headers = schemas[name];
    const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    const isEmpty = firstRow.every(function (v) { return v === ''; });
    if (isEmpty) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  });
}

function readTable(sheetName) {
  const sheet = getSpreadsheet().getSheetByName(sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0];
  return values.slice(1)
    .filter(function (row) { return row.some(function (cell) { return cell !== ''; }); })
    .map(function (row, idx) {
      const obj = { _rowIndex: idx + 2 };
      headers.forEach(function (h, cIdx) {
        obj[h] = row[cIdx];
      });
      return obj;
    });
}

function generateUniqueCode(existingCodes) {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (let attempt = 0; attempt < 200; attempt++) {
    let part1 = '';
    let part2 = '';
    for (let i = 0; i < 3; i++) {
      part1 += alphabet.charAt(Math.floor(Math.random() * alphabet.length));
      part2 += alphabet.charAt(Math.floor(Math.random() * alphabet.length));
    }
    const code = 'AG-' + part1 + '-' + part2;
    if (existingCodes.indexOf(code) === -1) return code;
  }
  throw new Error('Impossible de générer un code unique.');
}

function createUser(firstName, lastName) {
  const users = readTable(SHEET_NAMES.USERS);
  const existingCodes = users.map(function (u) { return String(u.code).toUpperCase(); });
  const code = generateUniqueCode(existingCodes);
  const user = {
    id: 'usr_' + Utilities.getUuid().slice(0, 8),
    code: code,
    firstName: firstName,
    lastName: lastName,
    createdAt: new Date().toISOString()
  };
  getSpreadsheet().getSheetByName(SHEET_NAMES.USERS).appendRow([
    user.id, user.code, user.firstName, user.lastName, user.createdAt
  ]);
  return user;
}

function findUserByCode(code) {
  const target = String(code || '').trim().toUpperCase();
  const users = readTable(SHEET_NAMES.USERS);
  return users.find(function (u) { return String(u.code).toUpperCase() === target; }) || null;
}

function requireUser(code) {
  const user = findUserByCode(code);
  if (!user) {
    throw new Error('Utilisateur non authentifié ou code invalide.');
  }
  return user;
}

function updateUserProfile(userId, firstName, lastName) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAMES.USERS);
  const users = readTable(SHEET_NAMES.USERS);
  const target = users.find(function (u) { return u.id === userId; });
  if (!target) throw new Error('Utilisateur introuvable.');
  sheet.getRange(target._rowIndex, 3).setValue(firstName);
  sheet.getRange(target._rowIndex, 4).setValue(lastName);
  return Object.assign({}, target, { firstName: firstName, lastName: lastName });
}

function createSession(masterUser, body) {
  const session = {
    id: 'ses_' + Utilities.getUuid().slice(0, 8),
    title: String(body.title).trim(),
    description: String(body.description || '').trim(),
    masterId: masterUser.id,
    status: 'open',
    blindMode: Boolean(body.blindMode),
    anonymousAuthors: Boolean(body.anonymousAuthors),
    createdAt: new Date().toISOString()
  };
  getSpreadsheet().getSheetByName(SHEET_NAMES.SESSIONS).appendRow([
    session.id, session.title, session.description, session.masterId,
    session.status, session.blindMode, session.anonymousAuthors, session.createdAt
  ]);
  return session;
}

function getSessionRecord(sessionId) {
  return readTable(SHEET_NAMES.SESSIONS).find(function (s) { return s.id === sessionId; }) || null;
}

function assertSessionMaster(sessionId, userId) {
  const session = getSessionRecord(sessionId);
  if (!session) throw new Error('Session introuvable.');
  if (session.masterId !== userId) {
    throw new Error('Seul le maître de session peut modifier ces paramètres.');
  }
  return session;
}

function updateSession(sessionId, body) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAMES.SESSIONS);
  const current = assertSessionMaster(sessionId, body.masterId || getSessionRecord(sessionId).masterId);
  const next = {
    title: body.title !== undefined ? String(body.title).trim() : current.title,
    description: body.description !== undefined ? String(body.description).trim() : current.description,
    status: body.status !== undefined ? String(body.status).trim() : current.status,
    blindMode: body.blindMode !== undefined ? Boolean(body.blindMode) : Boolean(current.blindMode),
    anonymousAuthors: body.anonymousAuthors !== undefined ? Boolean(body.anonymousAuthors) : Boolean(current.anonymousAuthors)
  };
  sheet.getRange(current._rowIndex, 2).setValue(next.title);
  sheet.getRange(current._rowIndex, 3).setValue(next.description);
  sheet.getRange(current._rowIndex, 5).setValue(next.status);
  sheet.getRange(current._rowIndex, 6).setValue(next.blindMode);
  sheet.getRange(current._rowIndex, 7).setValue(next.anonymousAuthors);
  return Object.assign({}, current, next);
}

function createProposal(sessionId, author, title, content, category) {
  const now = new Date().toISOString();
  const proposal = {
    id: 'prp_' + Utilities.getUuid().slice(0, 8),
    sessionId: sessionId,
    authorId: author.id,
    title: title,
    content: content,
    category: category || 'Général',
    status: 'pending',
    createdAt: now,
    updatedAt: now
  };
  getSpreadsheet().getSheetByName(SHEET_NAMES.PROPOSALS).appendRow([
    proposal.id, proposal.sessionId, proposal.authorId, proposal.title,
    proposal.content, proposal.category, proposal.status, proposal.createdAt, proposal.updatedAt
  ]);
  return proposal;
}

function getProposalRecord(proposalId) {
  return readTable(SHEET_NAMES.PROPOSALS).find(function (p) { return p.id === proposalId; }) || null;
}

function updateProposal(proposalId, body, isMaster) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAMES.PROPOSALS);
  const current = getProposalRecord(proposalId);
  if (!current) throw new Error('Proposition introuvable.');
  const now = new Date().toISOString();
  const next = {
    title: body.title !== undefined ? String(body.title).trim() : current.title,
    content: body.content !== undefined ? String(body.content).trim() : current.content,
    category: body.category !== undefined ? String(body.category).trim() : current.category,
    status: isMaster && body.status !== undefined ? String(body.status).trim() : current.status,
    updatedAt: now
  };
  sheet.getRange(current._rowIndex, 4).setValue(next.title);
  sheet.getRange(current._rowIndex, 5).setValue(next.content);
  sheet.getRange(current._rowIndex, 6).setValue(next.category);
  sheet.getRange(current._rowIndex, 7).setValue(next.status);
  sheet.getRange(current._rowIndex, 9).setValue(next.updatedAt);
  return Object.assign({}, current, next);
}

function toggleVote(proposalId, userId) {
  const proposal = getProposalRecord(proposalId);
  if (!proposal) throw new Error('Proposition introuvable.');
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAMES.VOTES);
  const votes = readTable(SHEET_NAMES.VOTES);
  const existing = votes.find(function (v) {
    return v.proposalId === proposalId && v.userId === userId;
  });
  if (existing) {
    sheet.deleteRow(existing._rowIndex);
    return { voted: false };
  }
  const voteId = 'vot_' + Utilities.getUuid().slice(0, 8);
  sheet.appendRow([voteId, proposalId, proposal.sessionId, userId, new Date().toISOString()]);
  return { voted: true };
}

function addComment(proposalId, author, content) {
  const proposal = getProposalRecord(proposalId);
  if (!proposal) throw new Error('Proposition introuvable.');
  const comment = {
    id: 'cmt_' + Utilities.getUuid().slice(0, 8),
    proposalId: proposalId,
    sessionId: proposal.sessionId,
    authorId: author.id,
    content: content,
    createdAt: new Date().toISOString()
  };
  getSpreadsheet().getSheetByName(SHEET_NAMES.COMMENTS).appendRow([
    comment.id, comment.proposalId, comment.sessionId,
    comment.authorId, comment.content, comment.createdAt
  ]);
  return comment;
}

function getBootstrapData(userCode) {
  const users = readTable(SHEET_NAMES.USERS);
  const sessions = readTable(SHEET_NAMES.SESSIONS);
  const proposals = readTable(SHEET_NAMES.PROPOSALS);
  const comments = readTable(SHEET_NAMES.COMMENTS);
  const votes = readTable(SHEET_NAMES.VOTES);

  const currentUser = userCode
    ? users.find(function (u) { return String(u.code).toUpperCase() === userCode; }) || null
    : null;

  const userMap = {};
  users.forEach(function (u) {
    userMap[u.id] = {
      id: u.id,
      firstName: u.firstName,
      lastName: u.lastName
    };
  });

  const voteCounts = {};
  const userVotedMap = {};
  votes.forEach(function (v) {
    voteCounts[v.proposalId] = (voteCounts[v.proposalId] || 0) + 1;
    if (currentUser && v.userId === currentUser.id) {
      userVotedMap[v.proposalId] = true;
    }
  });

  const formattedSessions = sessions.map(function (s) {
    const master = userMap[s.masterId] || { firstName: 'Maître', lastName: 'Session' };
    const blindMode = Boolean(s.blindMode);
    const anonymousAuthors = Boolean(s.anonymousAuthors);
    const isMaster = Boolean(currentUser && currentUser.id === s.masterId);

    const sessionProposals = proposals
      .filter(function (p) { return p.sessionId === s.id; })
      .map(function (p) {
        const isAuthor = Boolean(currentUser && currentUser.id === p.authorId);
        const hideContent = blindMode && !isMaster && !isAuthor;
        const hideAuthor = anonymousAuthors && !isMaster && !isAuthor;
        const authorInfo = userMap[p.authorId] || { firstName: 'Membre', lastName: '' };

        const proposalComments = comments
          .filter(function (c) { return c.proposalId === p.id; })
          .map(function (c) {
            const cAuthor = userMap[c.authorId] || { firstName: 'Membre', lastName: '' };
            const hideCommentAuthor = anonymousAuthors && !isMaster && !(currentUser && currentUser.id === c.authorId);
            return {
              id: c.id,
              proposalId: c.proposalId,
              sessionId: c.sessionId,
              authorId: c.authorId,
              authorName: hideCommentAuthor ? 'Participant anonyme' : (cAuthor.firstName + ' ' + cAuthor.lastName).trim(),
              content: c.content,
              createdAt: c.createdAt
            };
          });

        return {
          id: p.id,
          sessionId: p.sessionId,
          authorId: p.authorId,
          authorName: hideAuthor ? 'Participant anonyme' : (authorInfo.firstName + ' ' + authorInfo.lastName).trim(),
          title: hideContent ? 'Proposition masquée (mode aveugle)' : p.title,
          content: hideContent ? 'Le contenu sera révélé lorsque le maître de session désactivera le mode aveugle.' : p.content,
          hiddenInBlindMode: hideContent,
          category: p.category || 'Général',
          status: p.status || 'pending',
          votesCount: voteCounts[p.id] || 0,
          votedByMe: Boolean(userVotedMap[p.id]),
          comments: proposalComments,
          createdAt: p.createdAt,
          updatedAt: p.updatedAt
        };
      });

    return {
      id: s.id,
      title: s.title,
      description: s.description,
      masterId: s.masterId,
      masterName: (master.firstName + ' ' + master.lastName).trim(),
      status: s.status || 'open',
      blindMode: blindMode,
      anonymousAuthors: anonymousAuthors,
      createdAt: s.createdAt,
      proposals: sessionProposals
    };
  });

  return {
    currentUser: currentUser,
    sessions: formattedSessions
  };
}

function getSessionPayload(sessionId, userCode) {
  const data = getBootstrapData(userCode);
  const session = data.sessions.find(function (s) { return s.id === sessionId; }) || null;
  return {
    currentUser: data.currentUser,
    session: session
  };
}
