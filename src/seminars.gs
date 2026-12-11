function pakRequestPredefence() {
  pakRequestMenu_('Предзащита');
}

function pakRequestDefence() {
  pakRequestMenu_('Защита перед экспертной комиссией');
}

function pakRequestExperts() {
  pakRequestMenu_('Выступление с экспертами');
}

function pakRequestMenu_(kind) {
  pakLock_(function () {
    var book = pakOwn_();
    const config = pakConfig_(book);
    pakAssert_(config.role === 'COUNCIL', 'Семинар запрашивает сторона диссовета.');
    const deferred = pakOwner_() !== config.owner;
    var id = pakSelected_(book, { skipFolder: deferred });
    if (deferred) return pakQueueOperatorAction_(book, 'REQUEST_SEMINAR', id, { kind });
    pakRequest_(book, id, kind);
    pakToast_('Мероприятие создано в таблице семинаров.');
  });
}

function pakRequest_(book, id, kind) {
  var peerBook = pakPeer_(book);
  var work = pakEntity_(book, id);
  var headers = PAK_HEADERS.COUNCIL;
  var seminarHeaders = PAK_HEADERS.SEMINAR;
  var links = work.links || [];
  var current = links
    .filter(function (x) {
      return x.kind === kind;
    })
    .slice(-1)[0];
  pakAssert_(
    !/отклонена|присуждена/i.test(pakText_(work.card[headers.status])),
    'Для завершённой работы сначала оформите новую подачу.'
  );
  if (current) {
    var existing = pakGet_(peerBook, 'E:' + current.id);
    if (existing && ['DONE', 'CANCELLED'].indexOf(existing.data.lifecycle) < 0) {
      pakRepairRequestedDate_(peerBook, current.id);
      return current.id;
    }
  }
  const desired = work.card[
    kind === 'Защита перед экспертной комиссией' ? headers.desiredDef : headers.desiredPre
  ];
  const desiredDate = desired ? new Date(pakDate_(desired)) : '';
  var requestKey = 'REQUEST:' + id + ':' + kind + ':' + links.length;
  var request = pakGet_(book, requestKey);
  const retry = Boolean(request);
  if (!request) {
    request = pakPut_(book, requestKey, 'REQUEST', id, 'PENDING', {
      id: pakUuid_('S'),
      kind: kind
    });
  }
  var identity = pakIdentity_(book, work.card);
  var fields = {};
  Object.keys(identity).forEach(function (k) {
    fields[seminarHeaders[k]] = identity[k];
  });
  fields[seminarHeaders.kind] = kind;
  fields[seminarHeaders.desired] = desiredDate;
  pakCreate_(peerBook, request.data.id, fields, requestKey, {
    workId: id,
    workBookId: book.getId()
  });
  if (retry) pakRepairRequestedDate_(peerBook, request.data.id);
  var entity = pakEntity_(peerBook, request.data.id);
  if (
    !links.some(function (x) {
      return x.id === entity.id;
    })
  ) {
    links.push({ id: entity.id, kind: kind });
  }
  work.links = links;
  pakSaveEntity_(book, work);
  var patch = {};
  patch[headers.links] = pakWorkLinksText_(peerBook, work);
  pakPatch_(book, id, patch);
  pakPut_(book, requestKey, 'REQUEST', id, 'DONE', request.data);
  pakAudit_(book, id, 'SEMINAR_REQUESTED', { id: entity.id, kind: kind });
  return entity.id;
}

function pakRepairRequestedDate_(book, id) {
  const sheet = pakMain_(book);
  const column = pakMap_(sheet)[PAK_HEADERS.SEMINAR.desired];
  const cell = sheet.getRange(pakFindRow_(book, id), column);
  const value = cell.getValue();
  if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(value)) {
    cell.setValue(new Date(pakDate_(value)));
  }
}

function pakSyncWork_(book, id) {
  var work = pakEntity_(book, id);
  var applicant = pakIdentity_(book, work.card);
  pakValidate_(applicant);
  if (!work.links || !work.links.length) {
    return;
  }
  var other = pakPeer_(book);
  var headers = PAK_HEADERS.SEMINAR;
  work.links.forEach(function (link) {
    var seminar = pakEntity_(other, link.id);
    if (['DONE', 'CANCELLED'].indexOf(seminar.lifecycle) >= 0) {
      return;
    }
    var x = {};
    Object.keys(applicant).forEach(function (k) {
      x[headers[k]] = applicant[k];
    });
    pakPatch_(other, link.id, x);
  });
}

function pakFinishSeminar() {
  pakLifecycle_('DONE');
}

function pakCancelSeminar() {
  pakLifecycle_('CANCELLED');
}

function pakLifecycle_(state) {
  pakLock_(function () {
    var book = pakOwn_();
    pakAssert_(pakConfig_(book).role === 'SEMINAR', 'Команда доступна в семинарах.');
    var id = pakSelected_(book, { skipFolder: true });
    var entity = pakEntity_(book, id);
    pakUsePresence_(book, entity);
    entity = pakEntity_(book, id);
    entity.lifecycle = state;
    pakSaveEntity_(book, entity);
    var x = {};
    x[PAK_HEADERS.SEMINAR.status] =
      state === 'DONE' ? 'Проведено' : 'Отменено — отправьте уведомление отдельной командой';
    pakPatch_(book, id, x);
    pakAudit_(book, id, state, {});
    pakToast_(x[PAK_HEADERS.SEMINAR.status]);
  });
}



function pakDate_(value) {
  if (value instanceof Date) {
    value = value.toISOString();
  }
  var m = pakText_(value).match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/);
  if (m) {
    var expected =
      ('0' + m[1]).slice(-2) +
      '.' +
      ('0' + m[2]).slice(-2) +
      '.' +
      m[3] +
      ' ' +
      ('0' + (m[4] || 0)).slice(-2) +
      ':' +
      (m[5] || '00');
    value =
      m[3] +
      '-' +
      ('0' + m[2]).slice(-2) +
      '-' +
      ('0' + m[1]).slice(-2) +
      'T' +
      ('0' + (m[4] || 0)).slice(-2) +
      ':' +
      (m[5] || '00') +
      ':00+07:00';
    pakAssert_(
      Utilities.formatDate(new Date(value), 'Asia/Novosibirsk', 'dd.MM.yyyy HH:mm') === expected,
      'Несуществующая дата.'
    );
  }
  var d = new Date(value);
  pakAssert_(value && !isNaN(d.getTime()), 'Укажите дату и время.');
  return d.toISOString();
}

function pakSeminarDefaults_() {
  const fixed = PAK_OPTIONS.seminarDefaults || {};
  const time = pakText_(fixed.time);
  const room = pakText_(fixed.room);
  const meeting = pakText_(fixed.meeting);
  pakAssert_(!time || /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(time), 'В настройках семинаров укажите время в формате ЧЧ:ММ.');
  pakAssert_(!meeting || /^https:\/\/[^\s<>]+$/i.test(meeting), 'Укажите HTTPS-ссылку на конференцию.');
  return { time, room, meeting };
}

function pakDayTimestamp_(value) {
  const day = Utilities.formatDate(new Date(pakDate_(value)), 'Asia/Novosibirsk', 'yyyy-MM-dd');
  return day + 'T00:00:00.000+07:00';
}

function pakDayLabel_(value) {
  return value ? Utilities.formatDate(new Date(pakDate_(value)), 'Asia/Novosibirsk', 'dd.MM.yyyy') : '';
}

function pakScheduleInput_(card) {
  return PAK_SEMINAR_DAY in card ? card[PAK_SEMINAR_DAY] : card[PAK_HEADERS.SEMINAR.date];
}

function pakPendingScheduleFingerprint_(seminar) {
  const current = pakFingerprint_(seminar);
  return seminar.card[PAK_SEMINAR_DAY] ? JSON.stringify([current, pakDayLabel_(seminar.card[PAK_SEMINAR_DAY])]) : current;
}

function pakScheduleDayMatches_(card) {
  const day = card[PAK_SEMINAR_DAY];
  return !(PAK_SEMINAR_DAY in card) || Boolean(day && card[PAK_HEADERS.SEMINAR.date] &&
    pakDayLabel_(day) === pakDayLabel_(card[PAK_HEADERS.SEMINAR.date]));
}

function pakWhen_(value) {
  return value ? Utilities.formatDate(new Date(value), 'Asia/Novosibirsk', 'dd.MM.yyyy HH:mm') : '';
}

function pakFingerprint_(seminar) {
  var headers = PAK_HEADERS.SEMINAR;
  var c = seminar.card;
  return JSON.stringify([c[headers.date] || '', c[headers.room] || '', c[headers.meeting] || '']);
}

function pakApproved_(seminar) {
  return (
    seminar.proposal &&
    pakScheduleDayMatches_(seminar.card) &&
    seminar.proposal.fingerprint === pakFingerprint_(seminar) &&
    (!seminar.workId || seminar.confirmed === seminar.proposal.revision)
  );
}

function pakPublishDate() {
  const book = pakOwn_();
  const config = pakConfig_(book);
  pakAssert_(config.role === 'SEMINAR', 'Дату предлагает руководитель научного семинара.');
  const row = pakSelectedRow_(book);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(200)) {
    pakDeferPublication_(book, row, pakOwner_());
    return;
  }
  return pakWithAcquiredLock_(lock, () => {
    const deferFolder = pakOwner_() !== config.owner;
    const id = pakRegisterRow_(book, row, { skipFolder: true });
    if (deferFolder) {
      const event = pakEntity_(book, id);
      pakDate_(pakScheduleInput_(event.card));
      if (event.workId && ['Предзащита', 'Защита перед экспертной комиссией'].includes(
        event.card[PAK_HEADERS.SEMINAR.kind]
      ) && !pakCanPublishToWork_(book, event)) {
        return pakQueueOperatorAction_(book, 'PUBLISH_DATE', id, {
          fingerprint: pakPendingScheduleFingerprint_(event)
        });
      }
    }
    pakPublish_(book, id, { deferFolder });
    pakToast_(deferFolder
      ? 'Предложение даты опубликовано. Папку семинара обновит фоновый обработчик.'
      : 'Предложение даты опубликовано.');
  });
}

function pakDateRowIdentity_(book, card) {
  const person = pakIdentity_(book, card);
  return JSON.stringify([person.name, person.email, person.title]);
}

function pakDeferPublication_(book, row, editor) {
  const card = pakRead_(pakMain_(book), row);
  pakDate_(pakScheduleInput_(card));
  const id = card[PAK_ID] || '';
  const fingerprint = pakPendingScheduleFingerprint_({ card });
  PropertiesService.getScriptProperties().setProperty(
    'PAK_PUBLISH:' + pakUuid_('DATE'),
    JSON.stringify({ id, row, editor, fingerprint, identity: pakDateRowIdentity_(book, card) })
  );
  book.toast('Таблица занята. Публикация даты поставлена в очередь.', 'ПАК', 10);
}

function pakDeferDateEdit_(event) {
  if (PAK_ROLE !== 'SEMINAR') return false;
  const range = event.range;
  const sheet = range.getSheet();
  const headers = PAK_HEADERS.SEMINAR;
  if (sheet.getName() !== headers.sheet || range.getRow() < pakFirstDataRow_(sheet) || range.getNumRows() !== 1) return false;
  const edited = sheet.getRange(pakHeaderRow_(sheet), range.getColumn(), 1, range.getNumColumns()).getValues()[0];
  if (!edited.some((header) => [PAK_SEMINAR_DAY, headers.date, headers.room, headers.meeting].includes(header))) return false;
  const book = pakOwn_();
  if (sheet.getParent().getId() !== book.getId()) return false;
  const card = pakRead_(sheet, range.getRow());
  if (!pakScheduleInput_(card)) return false;
  const editor = event.user && event.user.getEmail && event.user.getEmail() || pakOwner_();
  pakAssertEditor_(book, editor);
  pakDeferPublication_(book, range.getRow(), editor);
  return true;
}

function pakRunDeferredPublication_(book, props, key) {
  const request = JSON.parse(props.getProperty(key) || 'null');
  if (!request) return;
  let id = request.id;
  try {
    pakAssertEditor_(book, request.editor);
    if (id) {
      pakAssert_(pakPendingScheduleFingerprint_(pakEntity_(book, id)) === request.fingerprint,
        'Расписание уже изменилось.');
    } else {
      const card = pakRead_(pakMain_(book), request.row);
      pakAssert_(pakDateRowIdentity_(book, card) === request.identity &&
        pakPendingScheduleFingerprint_({ card }) === request.fingerprint, 'Строка расписания изменилась.');
      id = pakRegisterRow_(book, request.row, { skipFolder: true });
    }
  } catch (error) {
    console.warn('Отложенная публикация даты — ' + pakError_(error));
    props.deleteProperty(key);
    return;
  }
  try {
    pakQueueOperatorAction_(book, 'PUBLISH_DATE', id, { fingerprint: request.fingerprint }, request.editor);
    props.deleteProperty(key);
  } catch (error) {
    console.warn('Не удалось перенести публикацию даты в очередь — ' + pakError_(error));
  }
}

function pakCanPublishToWork_(book, event) {
  try {
    const peer = pakPeer_(book);
    if (peer.getId() !== event.workBookId) return false;
    pakAssertEditor_(peer, pakOwner_());
    return true;
  } catch (error) {
    return false;
  }
}

function pakPublish_(book, id, { deferFolder = false } = {}) {
  var entity = pakEntity_(book, id);
  var headers = PAK_HEADERS.SEMINAR;
  pakAssert_(
    ['DONE', 'CANCELLED'].indexOf(entity.lifecycle) < 0,
    'Мероприятие завершено. Повторное выступление оформляется новой строкой.'
  );
  const kind = entity.card[headers.kind];
  const other = entity.workId && ['Предзащита', 'Защита перед экспертной комиссией'].includes(kind)
    ? pakPeer_(book) : null;
  pakAssert_(!other || entity.workBookId === other.getId(), 'Семинар привязан к другой таблице работ.');
  const fixed = pakConfig_(book).seminarDefaults || pakSeminarDefaults_();
  const choice = entity.card[PAK_SEMINAR_DAY];
  const day = choice && pakDayTimestamp_(choice);
  const date = day && fixed.time
    ? pakDate_(day.slice(0, 10) + 'T' + fixed.time + ':00+07:00')
    : pakDate_(pakScheduleInput_(entity.card));
  let patch = { [headers.date]: date };
  if (day && fixed.time) {
    patch[PAK_SEMINAR_DAY] = day;
    patch[headers.room] = fixed.room;
    patch[headers.meeting] = fixed.meeting;
  }
  Object.assign(entity.card, patch);
  pakPatch_(book, id, patch);
  if (!deferFolder) pakEnsureFolder_(book, entity);
  var fp = pakFingerprint_(entity);
  if (!entity.proposal || entity.proposal.fingerprint !== fp) {
    entity.proposal = {
      revision: (entity.proposal ? entity.proposal.revision : 0) + 1,
      fingerprint: fp,
      date: date
    };
    entity.confirmed = 0;
  }
  entity.lifecycle = 'PLANNED';
  entity.snapshot = entity.card;
  pakSaveEntity_(book, entity);
  patch = {};
  patch[headers.approval] = entity.workId
    ? pakApproved_(entity)
      ? 'Согласовано, версия ' + entity.proposal.revision
      : 'Ожидает согласования диссоветом'
    : 'Согласование диссовета не требуется';
  pakPatch_(book, id, patch);
  if (other) {
    var wh = PAK_HEADERS.COUNCIL;
    var def = kind === 'Защита перед экспертной комиссией';
    var x = {};
    x[def ? wh.proposedDef : wh.proposedPre] = pakHeaderRow_(pakMain_(other)) === 2 ? pakDayTimestamp_(date) : date;
    x[def ? wh.approveDef : wh.approvePre] = pakApproved_(entity);
    pakPatch_(other, entity.workId, x);
  }
  pakAudit_(book, id, 'DATE_PROPOSED', { proposal: entity.proposal });
  if (deferFolder) {
    pakPut_(book, 'SCHEDULE_FOLDER:' + id, 'SCHEDULE_FOLDER', id, 'PENDING',
      { revision: entity.proposal.revision });
  }
}

function pakSyncScheduleFolder_(book, id) {
  const job = pakGet_(book, id);
  if (!job || job.state !== 'PENDING') return;
  const data = job.data;
  let state = 'SUPERSEDED';
  try {
    const entity = pakEntity_(book, job.entityId);
    if (entity.proposal?.revision === data.revision &&
      entity.proposal.fingerprint === pakFingerprint_(entity)) {
      pakEnsureFolder_(book, entity);
      state = 'DONE';
    }
    delete data.error;
  } catch (error) {
    state = 'PENDING';
    data.error = pakError_(error);
    console.warn('Папка семинара ' + job.entityId + ' — ' + data.error);
  }
  pakPut_(book, job.id, job.kind, job.entityId, state, data);
}

function pakApprove_(book, id, def) {
  const work = pakEntity_(book, id);
  const kind = def ? 'Защита перед экспертной комиссией' : 'Предзащита';
  const stage = def ? 'Дата защиты' : 'Дата предзащиты';
  const request = def ? 'Запросить защиту перед комиссией' : 'Запросить предзащиту';
  const link = (work.links || []).filter((item) => item.kind === kind).pop();
  if (!link) throw pakApprovalError_(stage + '. Сначала выберите ПАК → ' + request + '.');
  const peerBook = pakPeer_(book);
  const entity = pakEntity_(peerBook, link.id);
  if (entity.workId !== id || entity.card[PAK_HEADERS.SEMINAR.kind] !== kind) {
    throw pakApprovalError_(stage + '. Проверьте связь мероприятия с этой работой на листе «Семинары».');
  }
  const openRow = ' Откройте «' + kind + '» в столбце «Связанные семинары».';
  const publish = ' В этой строке руководитель научного семинара выбирает ПАК → Расписание → Опубликовать дату / перенос. Затем проверьте предложенную дату и снова поставьте флажок.';
  if (entity.lifecycle === 'CANCELLED') {
    throw pakApprovalError_(stage + '. Мероприятие отменено. Выберите ПАК → ' + request + '.');
  }
  if (!entity.proposal || !pakScheduleDayMatches_(entity.card) || entity.proposal.fingerprint !== pakFingerprint_(entity)) {
    throw pakApprovalError_(stage + '. Для этой строки ещё нет актуального предложения.' +
      openRow + publish, pakWorkLinksText_(peerBook, work));
  }
  const wh = PAK_HEADERS.COUNCIL;
  const proposed = work.card[def ? wh.proposedDef : wh.proposedPre];
  if (proposed !== entity.proposal.date) {
    let matches = false;
    try {
      matches = pakHeaderRow_(pakMain_(book)) === 2
        ? pakDayLabel_(proposed) === pakDayLabel_(entity.proposal.date)
        : pakDate_(proposed) === entity.proposal.date;
    } catch (error) {
    }
    if (!matches) {
      throw pakApprovalError_(stage + '. Дата в таблице работ расходится с опубликованной (' +
        pakWhen_(entity.proposal.date) + ').' + openRow + publish, pakWorkLinksText_(peerBook, work));
    }
  }
  pakConfirmProposal_(book, peerBook, id, entity);
}

function pakApprovalError_(message, linksText) {
  const error = new Error(message);
  error.pakApproval = true;
  error.pakLinksText = linksText;
  return error;
}

function pakApproveExpertsDate() {
  const book = pakOwn_();
  pakAssert_(pakConfig_(book).role === 'COUNCIL', 'Дату согласует секретарь диссертационного совета.');
  const id = pakSelected_(book, { skipFolder: true });
  const work = pakEntity_(book, id);
  const link = (work.links || []).filter((item) => item.kind === 'Выступление с экспертами').pop();
  pakAssert_(link, 'Сначала запросите выступление с экспертами для этой работы.');
  const peer = pakPeer_(book);
  const event = pakEntity_(peer, link.id);
  const proposal = event.proposal;
  pakAssert_(
    proposal && proposal.fingerprint === pakFingerprint_(event),
    'Сначала опубликуйте актуальную дату в таблице руководителя научного семинара.'
  );
  const h = PAK_HEADERS.SEMINAR;
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert(
    'Согласовать выступление с экспертами?',
    [event.card[h.title], pakWhen_(proposal.date), event.card[h.room], event.card[h.meeting]]
      .filter(Boolean)
      .join('\n'),
    ui.ButtonSet.YES_NO
  );
  if (ok !== ui.Button.YES) return;
  pakLock_(() => {
    const detail = { eventId: event.id, revision: proposal.revision, fingerprint: proposal.fingerprint };
    if (pakOwner_() !== pakConfig_(book).owner)
      return pakQueueOperatorAction_(book, 'APPROVE_EXPERTS', id, detail);
    pakConfirmExpertsProposal_(book, id, detail);
  });
}

function pakConfirmExpertsProposal_(book, id, detail) {
  const peer = pakPeer_(book);
  const current = pakEntity_(peer, detail.eventId);
  const work = pakEntity_(book, id);
  const latest = (work.links || []).filter((link) => link.kind === 'Выступление с экспертами').pop();
  pakAssert_(latest?.id === current.id && current.workId === id &&
    current.workBookId === book.getId() &&
    current.card[PAK_HEADERS.SEMINAR.kind] === 'Выступление с экспертами' &&
    current.lifecycle === 'PLANNED' && current.proposal?.revision === detail.revision &&
    current.proposal.fingerprint === detail.fingerprint && pakFingerprint_(current) === detail.fingerprint,
    'Предложение изменилось. Проверьте актуальную дату и согласуйте её заново.');
  pakConfirmProposal_(book, peer, id, current);
}

function pakConfirmProposal_(book, peerBook, id, entity) {
  const headers = PAK_HEADERS.SEMINAR;
  var revision = entity.proposal.revision;
  entity.confirmed = revision;
  pakSaveEntity_(peerBook, entity);
  var after = pakEntity_(peerBook, entity.id);
  pakAssert_(
    pakApproved_(after) && after.proposal.revision === revision,
    'Предложение изменилось во время согласования. Подтвердите новую дату.'
  );
  var patch = {};
  patch[headers.approval] = 'Согласовано, версия ' + revision;
  pakPatch_(peerBook, entity.id, patch);
  pakAudit_(book, id, 'DATE_APPROVED', { seminarId: entity.id, revision: revision });
}

function pakMigrateScheduleKeys_(book) {
  for (const kind of ['ENTITY', 'PLAN']) {
    for (const job of pakJobs_(book, kind)) {
      const target = kind === 'ENTITY' ? job.data.proposal : job.data;
      if (!target || !target.fingerprint) continue;
      const fields = JSON.parse(target.fingerprint);
      if (fields.length !== 7) continue;
      target.fingerprint = JSON.stringify(fields.slice(0, 3));
      pakPut_(book, job.id, kind, job.entityId, job.state, job.data);
    }
  }
}
