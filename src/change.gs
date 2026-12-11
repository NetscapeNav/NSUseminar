function pakPost_(book, id, type, entityId, data) {
  const sheet = pakServiceSheet_(book, 'Исходящие');
  const columns = pakMap_(sheet);
  if (pakRows_(sheet).some(({ value }) => value.ID === id)) return;
  const row = new Array(sheet.getLastColumn()).fill('');
  const fields = { ID: id, 'Тип': type, 'ID записи': entityId, 'Данные': pakJson_(data), 'Создано': pakNow_() };
  for (const [header, value] of Object.entries(fields)) row[columns[header] - 1] = pakCell_(value);
  sheet.appendRow(row);
}

function pakApplyIncoming_(book) {
  if (!pakConfig_(book).peerId) return;
  const peer = pakPeer_(book);
  const outbox = peer.getSheetByName('Исходящие');
  if (!outbox) return;
  const applied = new Map(pakJobs_(book, 'APPLIED').map((job) => [job.id, job]));
  const pending = pakRows_(outbox).filter(({ value }) => {
    if (!value.ID) return false;
    const previous = applied.get('APPLIED:' + value.ID);
    return previous?.state !== 'DONE' && (previous?.data.retryAfter || 0) <= Date.now();
  }).slice(0, 10);
  for (const { value } of pending) {
    const key = 'APPLIED:' + value.ID;
    const type = value['Тип'];
    const entityId = value['ID записи'];
    const attempts = (applied.get(key)?.data.attempts || 0) + 1;
    try {
      pakApplyMessage_(book, peer, type, JSON.parse(value['Данные']), value['Создано']);
      pakPut_(book, key, 'APPLIED', entityId, 'DONE', { type, attempts });
    } catch (error) {
      const problem = pakError_(error);
      const retryAfter = attempts < 3 ? 0 : Date.now() + Math.min(attempts, 12) * 5 * 60000;
      pakPut_(book, key, 'APPLIED', entityId, 'ERROR', { type, attempts, retryAfter, error: problem });
      console.warn('Обмен: ' + type + ' — ' + problem);
    }
  }
}

function pakReviveDates_(fields) {
  return Object.fromEntries(Object.entries(fields).map(([field, value]) => [
    field, typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(value) ? new Date(value) : value
  ]));
}

function pakApplyMessage_(book, peer, type, data, created) {
  switch (type) {
    case 'CREATE_EVENT':
      pakAssert_(PAK_ROLE === 'SEMINAR' && data.workBookId === peer.getId(), 'Неверный источник запроса семинара.');
      return pakCreate_(book, data.seminarId, pakReviveDates_(data.fields), 'CREATE:' + data.seminarId, {
        workId: data.workId, workBookId: data.workBookId
      });
    case 'SYNC_APPLICANT': {
      pakAssert_(PAK_ROLE === 'SEMINAR', 'Данные выступления записывает таблица семинаров.');
      const seminar = pakEntity_(book, data.seminarId);
      if (['DONE', 'CANCELLED'].includes(seminar.lifecycle)) return;
      const work = pakEntity_(peer, seminar.workId);
      const identity = pakIdentity_(peer, work.card);
      const fields = Object.fromEntries(Object.entries(identity).map(([key, value]) => [PAK_HEADERS.SEMINAR[key], value]));
      return pakPatch_(book, seminar.id, fields);
    }
    case 'CONFIRM_DATE': {
      pakAssert_(PAK_ROLE === 'SEMINAR', 'Согласование записывает таблица семинаров.');
      const event = pakEntity_(book, data.eventId);
      if (event.proposal?.revision !== data.revision || pakFingerprint_(event) !== data.fingerprint) return;
      event.confirmed = data.revision;
      pakSaveEntity_(book, event);
      return pakPatch_(book, event.id, { [PAK_HEADERS.SEMINAR.approval]: 'Согласовано, версия ' + data.revision });
    }
    case 'SHOW_PROPOSAL':
      return pakApplyPendingProposal_(book, peer, data);
    case 'PROTOCOL_READY':
    case 'VOTE_RESULT':
      return pakReceiveSeminarProtocol_(book, peer, data, created);
    default:
      throw new Error('Неизвестный тип сообщения «' + type + '».');
  }
}

function pakApplyPendingProposal_(book, peer, data) {
  pakAssert_(PAK_ROLE === 'COUNCIL', 'Дату для согласования записывает таблица работ.');
  const h = PAK_HEADERS.COUNCIL;
  const defence = data.proposedHeader === h.proposedDef;
  const kind = defence ? 'Защита перед экспертной комиссией' : 'Предзащита';
  const work = pakEntity_(book, data.workId);
  const link = (work.links || []).filter((item) => item.kind === kind).pop();
  if (!link) return;
  const seminar = pakEntity_(peer, link.id);
  if (!seminar.proposal || seminar.lifecycle === 'CANCELLED') return;
  pakPatch_(book, work.id, {
    [defence ? h.proposedDef : h.proposedPre]: new Date(pakHeaderRow_(pakMain_(book)) === 2
      ? pakDayTimestamp_(seminar.proposal.date) : seminar.proposal.date),
    [defence ? h.approveDef : h.approvePre]: pakApproved_(seminar)
  });
}

function pakQueueSeminarProtocol_(book, seminarId, workId, kind, doc, decision) {
  if (!workId || !['Предзащита', 'Защита перед экспертной комиссией'].includes(kind)) return;
  pakPost_(book, 'PROTOCOL:' + doc.docId, 'PROTOCOL_READY', workId, {
    seminarId, workId, kind, url: doc.url, pdf: doc.pdf, decision,
    counts: decision['Проголосовало'] === '' ? null : {
      yes: Number(decision['За']), no: Number(decision['Против']), abstain: Number(decision['Воздержались'])
    }
  });
}

function pakReceiveSeminarProtocol_(book, peer, data, created) {
  pakAssert_(PAK_ROLE === 'COUNCIL', 'Ссылки на протоколы принимает таблица работ.');
  const work = pakEntity_(book, data.workId);
  const seminar = pakEntity_(peer, data.seminarId);
  pakAssert_(seminar.workId === work.id, 'Протокол привязан к другой работе.');
  const kind = seminar.card[PAK_HEADERS.SEMINAR.kind];
  pakAssert_(['Предзащита', 'Защита перед экспертной комиссией'].includes(kind), 'Неверный этап протокола.');
  const doc = data.url ? data : seminar.lastProtocol;
  pakAssert_(doc?.url, 'В семинаре ещё нет ссылки на протокол.');
  const decision = data.decision || {
    'ID решения': pakExtractId_(doc.url), 'ID работы': work.id, 'ID мероприятия': seminar.id,
    'Этап': kind, 'Способ': data.voteId ? 'ADoodle' : 'открытое',
    'Допущено': data.admitted ?? '', 'Проголосовало': doc.counts?.total ?? '',
    'За': doc.counts?.yes ?? '', 'Против': doc.counts?.no ?? '', 'Воздержались': doc.counts?.abstain ?? '',
    'Ссылка на протокол': doc.url
  };
  pakSaveDecision_(book, decision);

  const sameStage = (work.links || []).filter((link) => link.kind === kind).pop();
  if (sameStage && sameStage.id !== seminar.id) return;
  const previous = work.seminarResults?.[seminar.id];
  if (previous?.receivedAt && String(previous.receivedAt) > String(created)) return;
  const h = PAK_HEADERS.COUNCIL;
  pakWriteLinks_(book, work.id, kind === 'Предзащита' ? h.preProtocol : h.defProtocol, {
    url: doc.url, pdf: doc.pdf || doc.url
  });
  work.seminarResults = work.seminarResults || {};
  work.seminarResults[seminar.id] = {
    ...doc, decision: undefined, receivedAt: created
  };
  pakSaveEntity_(book, work);
}
