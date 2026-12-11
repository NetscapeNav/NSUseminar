function pakOnEdit(event) {
  if (!event || !event.range) return;
  const range = event.range;
  try {
    const result = pakHandleEdit_(event);
    if (
      range.getNumRows() === 1 &&
      range.getNumColumns() === 1 &&
      String(range.getNotes()[0][0]).startsWith('ПАК: Ошибка:')
    ) {
      range.setNote('');
    }
    return result;
  } catch (error) {
    if (error.pakLockBusy && (pakDeferCheckedEdit_(event) || pakDeferDateEdit_(event))) return;
    if (error.pakApproval) throw error;
    try {
      const book = pakBook_();
      const headers = PAK_HEADERS[pakConfig_(book).role];
      const sheet = range.getSheet();
      if (
        sheet.getParent().getId() === book.getId() &&
        sheet.getName() === headers.sheet &&
        range.getRow() >= pakFirstDataRow_(sheet) &&
        range.getNumRows() === 1
      ) {
        const header = sheet.getRange(pakHeaderRow_(sheet), range.getColumn()).getValue();
        if (!error.pakKeepRowStatus) {
          const status = pakEditStatusColumn_(headers, header);
          sheet.getRange(range.getRow(), pakMap_(sheet)[status]).setValue('Ошибка: ' + pakError_(error));
        }
        range.setNote('ПАК: Ошибка: ' + pakError_(error));
      }
    } catch (displayError) {
      console.error('Не удалось показать ошибку в строке: ' + pakError_(displayError));
    }
    throw error;
  }
}

function pakEditStatusColumn_(headers, header) {
  if (headers.start && headers.start === header) return headers.voteStatus;
  const stage = Object.values(PAK_VOTES).find((vote) => vote.start === header);
  return stage && headers === PAK_HEADERS.COUNCIL ? stage.status : headers.status;
}

function pakHandleEdit_(event) {
  if (!event || !event.range) return;
  return pakLock_(function () {
    const book = pakOwn_();
    const range = event.range;
    const sheet = range.getSheet();
    const config = pakConfig_(book);
    if (sheet.getParent().getId() !== book.getId()) return;
    if (event.user && event.user.getEmail && event.user.getEmail()) {
      pakAssertEditor_(book, event.user.getEmail());
    }
    if (sheet.getName() !== PAK_HEADERS[config.role].sheet) {
      pakEditParticipantDirectory_(book, config, range);
      return;
    }
    if (range.getRow() >= pakFirstDataRow_(sheet)) pakEditMainRow_(book, config.role, range);
  });
}

function pakEditParticipantDirectory_(book, config, range) {
  const sheet = range.getSheet();
  const name = sheet.getName();
  if (config.role === 'COUNCIL') {
    if (name === 'Состав диссертационного совета' && range.getRow() > 1) pakEnsureParticipantIds_(sheet);
    if (name === 'Состав экспертной комиссии') {
      if (range.getRow() === 1 && range.getNumColumns() === 1 && range.getColumn() === pakWorkSelectorColumn_(sheet)) {
        pakSelectWorkFromSheet_(book, range);
      } else if (range.getRow() > 1 && config.activeWork) {
        pakSaveCommission_(book, config.activeWork);
      }
    }
    return;
  }
  if (range.getRow() < 2) return;
  if (name === PAK_COMMISSION_VIEW) {
    pakEditApprovedCommission_(book, range);
    return;
  }
  if (!['Приглашённые эксперты', 'Диссертационный совет', 'Студенты'].includes(name)) return;
  const marks = [
    'Может голосовать',
    'Приглашены на последний семинар',
    'Присутствует на последнем семинаре',
    'Присутствует'
  ];
  const edited = sheet.getRange(1, range.getColumn(), 1, range.getNumColumns()).getValues()[0];
  if (!edited.some((header) => marks.includes(header))) return;
  pakAssert_(
    config.activeSeminar,
    'Сначала выберите строку семинара и команду «Выбрать семинар для отметок».'
  );
  const seminar = pakEntity_(book, config.activeSeminar);
  if (pakPresenceFrozen_(seminar)) {
    pakLoadPresence_(book, seminar);
    const message =
      'Отметки зафиксированы для семинара «' +
      seminar.card[PAK_HEADERS.SEMINAR.title] +
      '». Выберите текущий семинар для отметок.';
    book.toast(message, 'ПАК', 10);
    throw new Error(message);
  }
  pakSavePresence_(book, config.activeSeminar);
}

function pakEditMainRow_(book, role, range) {
  const sheet = range.getSheet();
  const row = range.getRow();
  const singleCell = range.getNumRows() === 1 && range.getNumColumns() === 1;
  const checked = singleCell && pakBool_(range.getValue());
  const header = sheet.getRange(pakHeaderRow_(sheet), range.getColumn()).getValue();
  const h = PAK_HEADERS[role];
  const seminar = role === 'SEMINAR';
  const voteStage = Object.keys(PAK_VOTES).find((stage) => PAK_VOTES[stage].start === header);
  const approval = !seminar && [h.approvePre, h.approveDef].includes(header);
  const action = seminar ? [h.send, h.start, h.protocol].includes(header) : Boolean(voteStage);
  let id;
  try {
    const columns = pakMap_(sheet);
    const first = range.getColumn();
    const end = first + range.getNumColumns();
    const touches = (...names) =>
      names.some((name) => columns[name] >= first && columns[name] < end);

    if (!seminar && range.getNumRows() === 1 && !checked && touches(h.name, h.email, h.title)) {
      pakAutofillWork_(book, row);
    }
    const card = pakRead_(sheet, row);
    if (!seminar && !card[PAK_ID] && !checked) return;
    const applicant = pakIdentity_(book, card);
    if (!checked && (!applicant.name || !applicant.title || !pakValidEmail_(applicant.email)))
      return;
    const publishDate = seminar && pakScheduleInput_(card) && touches(PAK_SEMINAR_DAY, h.date, h.room, h.meeting);
    id = pakRegisterRow_(book, row, { skipFolder: Boolean(publishDate) });
    const entity = pakEntity_(book, id);
    if (checked && (action || approval)) {
      pakRunRowCheckbox_(book, id, role, header, voteStage);
      return;
    }

    if (seminar) {
      if (publishDate) {
        pakPublish_(book, id);
      }
      if (entity.latestVote && touches(h.yes, h.no, h.abstain)) {
        pakRestoreSecretCounts_(book, entity, h);
      }
    } else if (
      touches(h.name, h.email, h.title, h.annotation, h.organization, h.supervisors, h.materials)
    ) {
      pakSyncWork_(book, id);
    }
    pakAudit_(book, id, 'EDIT', { before: entity.snapshot || {}, after: entity.card });
    const updated = pakEntity_(book, id);
    updated.snapshot = updated.card;
    pakSaveEntity_(book, updated);
  } catch (error) {
    if (error.pakApproval) {
      range.setNote('ПАК: Ошибка: ' + pakError_(error));
      if (error.pakLinksText) {
        const text = error.pakLinksText;
        const linked = SpreadsheetApp.newRichTextValue().setText(text);
        for (const match of text.matchAll(/https?:\/\/[^\s]+/g)) {
          linked.setLinkUrl(match.index, match.index + match[0].length, match[0]);
        }
        sheet.getRange(row, pakMap_(sheet)[h.links]).setRichTextValue(linked.build());
      }
    } else if (id && !error.pakKeepRowStatus) {
      pakPatch_(book, id, { [pakEditStatusColumn_(h, header)]: 'Ошибка: ' + pakError_(error) });
    }
    throw error;
  } finally {
    if (singleCell && action) range.setValue(false);
    if (singleCell && approval) pakShowApprovalCheckbox_(book, id, header === h.approveDef, range);
  }
}

function pakRunRowCheckbox_(book, id, role, header, voteStage) {
  if (role === 'COUNCIL') {
    if (voteStage) return pakStartVote_(book, id, voteStage);
    return pakApprove_(book, id, header === PAK_HEADERS.COUNCIL.approveDef);
  }

  const headers = PAK_HEADERS.SEMINAR;
  if (header === headers.send) return pakAnnounce_(book, id);
  if (header === headers.protocol) return pakSeminarProtocol_(book, id);
  return pakStartVote_(book, id, 'SEMINAR');
}

function pakRestoreSecretCounts_(book, entity, headers) {
  const vote = pakGet_(book, entity.latestVote);
  if (!vote || vote.state === 'CANCELLED') return;
  const patch = {};
  for (const key of ['yes', 'no', 'abstain']) {
    patch[headers[key]] = vote.data.counts ? vote.data.counts[key] : '';
  }
  pakPatch_(book, entity.id, patch);
  throw new Error(
    'Итоги тайного тура заполняет ADoodle. Для ручных открытых результатов создайте отдельное выступление.'
  );
}

function pakShowApprovalCheckbox_(book, id, defence, range) {
  try {
    const work = pakEntity_(book, id);
    const kind = defence ? 'Защита перед экспертной комиссией' : 'Предзащита';
    const link = (work.links || []).filter((item) => item.kind === kind).pop();
    const seminar = link && pakEntity_(pakPeer_(book), link.id);
    range.setValue(Boolean(seminar && seminar.workId === id && seminar.lifecycle !== 'CANCELLED' &&
      seminar.card[PAK_HEADERS.SEMINAR.kind] === kind && pakApproved_(seminar)));
  } catch (error) {
    range.setValue(false);
  }
}

function pakDeferCheckedEdit_(event) {
  const range = event.range;
  const sheet = range.getSheet();
  const book = pakBook_();
  if (
    range.getNumRows() !== 1 ||
    range.getNumColumns() !== 1 ||
    range.getRow() < pakFirstDataRow_(sheet) ||
    sheet.getParent().getId() !== book.getId() ||
    sheet.getName() !== PAK_HEADERS[PAK_ROLE].sheet ||
    !pakBool_(range.getValue())
  )
    return false;
  const email = event.user && event.user.getEmail && event.user.getEmail();
  if (email) pakAssertEditor_(book, email);
  const header = sheet.getRange(pakHeaderRow_(sheet), range.getColumn()).getValue();
  const actions =
    PAK_ROLE === 'SEMINAR'
      ? [PAK_HEADERS.SEMINAR.protocol, PAK_HEADERS.SEMINAR.start, PAK_HEADERS.SEMINAR.send]
      : Object.values(PAK_VOTES).map((stage) => stage.start);
  if (!actions.includes(header)) return false;
  const id = sheet.getRange(range.getRow(), pakMap_(sheet)[PAK_ID]).getValue();
  if (!id) return false;
  PropertiesService.getScriptProperties().setProperty(
    'PAK_EDIT:' + id + ':' + header,
    JSON.stringify({ id, header, email: email || '' })
  );
  book.toast('Команда поставлена в очередь. Таймер проверяет очередь раз в пять минут.', 'ПАК', 8);
  return true;
}

function pakRunDeferredEdit_(book, props, key) {
  const stored = props.getProperty(key);
  if (!stored) return;
  const { id, header, email } = JSON.parse(stored);
  const sheet = pakMain_(book);
  if (pakExistingIds_(book)[id]) {
    const cell = sheet.getRange(pakFindRow_(book, id), pakMap_(sheet)[header]);
    if (pakBool_(cell.getValue())) {
      try {
        if (email) pakAssertEditor_(book, email);
        pakEditMainRow_(book, PAK_ROLE, cell);
      } catch (error) {
        cell.setNote('ПАК: Ошибка: ' + pakError_(error));
      }
    }
  }
  SpreadsheetApp.flush();
  props.deleteProperty(key);
}


const PAK_OPERATOR_ACTIONS = {
  REQUEST_SEMINAR: { role: 'COUNCIL', label: 'Запросить семинар' },
  PUBLISH_DATE: { role: 'SEMINAR', label: 'Опубликовать дату' },
  APPROVE_EXPERTS: { role: 'COUNCIL', label: 'Согласовать дату выступления с экспертами' },
  SEMINAR_PROTOCOL: { role: 'SEMINAR', label: 'Составить протокол семинара' },
  REFRESH_PDF: { label: 'Обновить PDF протокола' },
  COMMISSION_PROTOCOL: { role: 'COUNCIL', label: 'Составить протокол формирования комиссии' },
  REGISTER_ROW: { label: 'Подготовить папку зарегистрированной строки' },
  IMPORT_TALK: { role: 'COUNCIL', label: 'Создать работу из выступления' },
  RESUBMIT: { role: 'COUNCIL', label: 'Оформить повторную подачу' }
};

function pakQueueOperatorAction_(book, action, entityId, detail = {}, editor = pakOwner_()) {
  const key = ['OPERATOR', action, entityId, detail.kind || ''].join(':');
  const previous = pakGet_(book, key);
  if (!previous || previous.state !== 'PENDING' || previous.data.editor !== editor ||
    JSON.stringify(previous.data.detail) !== JSON.stringify(detail)) {
    const retry = previous?.state === 'ERROR' &&
      JSON.stringify(previous.data.detail) === JSON.stringify(detail);
    const requestId = retry ? previous.data.requestId : pakUuid_(
      action === 'RESUBMIT' ? 'W' : 'DOC'
    );
    pakPut_(book, key, 'OPERATOR', entityId, 'PENDING', { action, editor, detail, requestId });
  }
  book.toast('Команда в очереди. Результат появится в меню ПАК → Статусы → Статус фоновых команд.', 'ПАК', 10);
}

function pakShowOperatorActions() {
  const book = pakOwn_();
  const editor = pakOwner_();
  const installer = pakConfig_(book).owner === editor;
  const states = { PENDING: 'В очереди', DONE: 'Выполнено', ERROR: 'Ошибка' };
  const jobs = pakJobs_(book, 'OPERATOR')
    .filter((job) => installer || job.data.editor === editor)
    .sort((a, b) => String(b.updated).localeCompare(String(a.updated)))
    .slice(0, 10);
  const rows = pakExistingIds_(book);
  const lines = jobs.map(({ data, state, entityId, updated }) => {
    const label = PAK_OPERATOR_ACTIONS[data.action]?.label || 'Команда';
    const subject = data.detail.documentId ? data.subject : data.detail.kind || data.subject;
    const result = data.resultId || entityId;
    const row = rows[result] ? ' · строка ' + pakFindRow_(book, result) : '';
    return pakWhen_(updated) + ' · ' + label + (subject ? ' · ' + subject : '') + row +
      ' · ' + states[state] + (data.error ? ' — ' + data.error : '');
  });
  SpreadsheetApp.getUi().alert(lines.length ? lines.join('\n\n') : 'Фоновых команд пока нет.');
}

function pakRunOperatorAction_(book, key) {
  const job = pakGet_(book, key);
  if (!job || job.state !== 'PENDING') return;
  const data = job.data;
  const id = job.entityId;
  let state = 'DONE';
  try {
    pakAssertEditor_(book, data.editor);
    const action = PAK_OPERATOR_ACTIONS[data.action];
    pakAssert_(action && (!action.role || action.role === PAK_ROLE), 'Команда недоступна в этой таблице.');
    const entity = data.action === 'IMPORT_TALK' ? null : pakEntity_(book, id);
    if (entity) data.subject = pakIdentity_(book, entity.card).name;
    pakApplyOperatorAction_(book, id, entity, data);
  } catch (error) {
    data.error = pakError_(error);
    state = 'ERROR';
    console.warn('Фоновая команда ' + data.action + ' — ' + data.error);
  }
  pakPut_(book, job.id, job.kind, id, state, data);
}

function pakApplyOperatorAction_(book, id, entity, data) {
  switch (data.action) {
    case 'REQUEST_SEMINAR':
      pakAssert_(['Предзащита', 'Защита перед экспертной комиссией', 'Выступление с экспертами']
        .includes(data.detail.kind), 'Неизвестный тип семинара.');
      pakRequest_(book, id, data.detail.kind);
      break;
    case 'PUBLISH_DATE':
      pakAssert_(pakPendingScheduleFingerprint_(entity) === data.detail.fingerprint,
        'Расписание изменилось. Повторите публикацию.');
      pakPublish_(book, id);
      break;
    case 'APPROVE_EXPERTS':
      pakConfirmExpertsProposal_(book, id, data.detail);
      break;
    case 'SEMINAR_PROTOCOL':
      pakSeminarProtocol_(book, id, data.requestId);
      break;
    case 'COMMISSION_PROTOCOL':
      if (entity.lastCommissionRequest !== data.requestId)
        pakCommissionDocument_(book, id, data.requestId, data.detail);
      break;
    case 'REFRESH_PDF':
      pakReplaceProtocolPdf_(book, id, data.detail.documentId);
      break;
    case 'REGISTER_ROW':
      pakEnsureFolder_(book, entity);
      break;
    case 'IMPORT_TALK':
      const peer = pakPeer_(book);
      const talk = pakEntity_(peer, id);
      pakAssert_(pakTalkCaption_(talk.card) === data.detail.caption,
        'Выступление изменилось. Повторите выбор.');
      data.resultId = pakImportTalk_(book, id);
      break;
    case 'RESUBMIT':
      data.resultId = pakResubmitWork_(book, id, data.requestId);
      break;
    default:
      throw new Error('Неизвестная фоновая команда.');
  }
}

function pakWorker() {
  const book = pakOwn_();
  if (pakOwner_() !== pakConfig_(book).owner) return;

  const until = Date.now() + 240000;
  function runLocked(action) {
    if (Date.now() >= until) return false;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(100)) return false;
    pakWithAcquiredLock_(lock, action);
    return true;
  }

  if (!runLocked(() => pakReconcileDeletedRows_(book))) return;
  if (!runLocked(() => pakProcessServiceSheets_(book))) return;
  if (!runLocked(() => pakRefreshCouncilRoster_(book))) return;
  const props = PropertiesService.getScriptProperties();

  if (!pakRunScheduledCommands_(book, props, runLocked)) return;
  if (!pakRunPendingInputs_(book, props, runLocked)) return;
  if (!pakRunVoteChecks_(book, until, runLocked)) return;
  pakRunPendingDeliveries_(book, until, runLocked);
}

function pakProcessServiceSheets_(book) {
  try {
    pakApplyIncoming_(book);
    pakRetryRegistryWrites_(book);
    if (pakConfig_(book).registryVersion !== 1) pakBackfillFacts_(book);
    else pakSyncPeople_(book);
  } catch (error) {
    console.warn('Служебные листы: ' + pakError_(error));
  }
}

function pakRefreshCouncilRoster_(book) {
  try {
    if (PAK_ROLE === 'SEMINAR') pakSyncCouncilRoster_(book);
    else {
      pakEnsureParticipantIds_(pakSheet_(book, 'Состав диссертационного совета'));
      pakRefreshWorkSelector_(book);
    }
  } catch (error) {
    console.warn('Состав диссовета: ' + pakError_(error));
  }
}

function pakRefreshApprovedCommissions_(book) {
  try {
    pakSyncApprovedCommissions_(book);
  } catch (error) {
    console.warn('Утверждённая экспертная комиссия: ' + pakError_(error));
  }
}

function pakQueuedPropertyKeys_(props, prefix, limit) {
  return props.getKeys().filter((key) => key.startsWith(prefix)).slice(0, limit);
}

function pakOldestPendingJobs_(book, kind, limit) {
  return pakJobs_(book, kind)
    .filter((job) => job.state === 'PENDING')
    .sort((left, right) => String(left.updated).localeCompare(String(right.updated)))
    .slice(0, limit);
}

function pakRunScheduledCommands_(book, props, runLocked) {
  if (PAK_ROLE === 'SEMINAR') {
    if (!runLocked(() => pakRefreshApprovedCommissions_(book))) return false;
    for (const key of pakQueuedPropertyKeys_(props, 'PAK_PUBLISH:', 10)) {
      if (!runLocked(() => pakRunDeferredPublication_(book, props, key))) return false;
    }
  }

  for (const job of pakOldestPendingJobs_(book, 'OPERATOR', 5)) {
    if (!runLocked(() => pakRunOperatorAction_(book, job.id))) return false;
  }

  if (PAK_ROLE === 'SEMINAR') {
    for (const job of pakOldestPendingJobs_(book, 'SCHEDULE_FOLDER', 5)) {
      if (!runLocked(() => pakSyncScheduleFolder_(book, job.id))) return false;
    }
  }
  if (PAK_ROLE === 'COUNCIL' && !runLocked(() => pakRefreshLinkedSeminars_(book))) return false;
  return true;
}

function pakRunPendingInputs_(book, props, runLocked) {
  const prefix = 'PAK_FORM_RESPONSE:';
  for (const key of pakQueuedPropertyKeys_(props, prefix, 5)) {
    const form = FormApp.openById(props.getProperty(key));
    const response = form.getResponse(key.slice(prefix.length));
    if (!runLocked(() => pakAcceptDeferredResponse_(book, props, key, form, response))) {
      return false;
    }
  }

  if (PAK_ROLE === 'COUNCIL') {
    for (const key of pakQueuedPropertyKeys_(props, 'PAK_COMMISSION:', 10)) {
      if (!runLocked(() => pakRunCommissionRequest_(book, props, key))) return false;
    }
  }
  for (const key of pakQueuedPropertyKeys_(props, 'PAK_EDIT:', 10)) {
    if (!runLocked(() => pakRunDeferredEdit_(book, props, key))) return false;
  }

  const inputs = pakJobs_(book, 'INPUT').filter((job) => job.state === 'PENDING').slice(0, 5);
  for (const input of inputs) {
    if (!runLocked(() => pakRetryPendingInput_(book, input.id))) return false;
  }
  return true;
}

function pakAcceptDeferredResponse_(book, props, key, form, response) {
  try {
    pakAcceptResponse_({ source: form, response });
    props.deleteProperty(key);
  } catch (error) {
    if (pakGet_(book, 'FORM:' + form.getId() + ':' + response.getId())) {
      props.deleteProperty(key);
    }
    console.warn(pakError_(error));
  }
}

function pakRetryPendingInput_(book, id) {
  const current = pakGet_(book, id);
  if (!current || current.state !== 'PENDING') return;
  try {
    pakProcessInput_(book, current);
  } catch (error) {
    console.warn(pakError_(error));
  }
}

function pakRunVoteChecks_(book, until, runLocked) {
  for (const vote of pakPendingVotes_(book).slice(0, 10)) {
    if (Date.now() >= until) return false;
    const observed = pakReadVoteResult_(book, vote);
    if (!runLocked(() => pakApplyVoteCheck_(book, vote, observed))) return false;
  }
  return true;
}

function pakApplyVoteCheck_(book, vote, observed) {
  const current = pakGet_(book, vote.id);
  if (!current || current.state !== vote.state || String(current.updated) !== String(vote.updated)) {
    return;
  }
  if (JSON.stringify(current.data) === observed.before) {
    pakApplyVoteResult_(book, current, observed);
  }
}

function pakRunPendingDeliveries_(book, until, runLocked) {
  const deliveries = pakPendingDeliveries_(book).slice(0, 30);
  if (!pakProcessDeliveries_(book, deliveries, until)) return;
  if (pakConfig_(book).role !== 'SEMINAR') return;
  const announcements = deliveries.filter((job) => job.data.purpose !== PAK_RECEIPT);
  for (const id of new Set(announcements.map((job) => job.entityId))) {
    if (!runLocked(() => pakUpdateDeliveryStatuses_(book, id))) return;
  }
}
