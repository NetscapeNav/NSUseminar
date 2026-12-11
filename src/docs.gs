function pakCounts_(yes, no, abstain) {
  var a = [yes, no, abstain];
  pakAssert_(
    a.every(function (x) {
      return (
        x !== '' &&
        x != null &&
        typeof x !== 'boolean' &&
        Number.isInteger(Number(x)) &&
        Number(x) >= 0
      );
    }),
    'Заполните все три результата неотрицательными целыми числами.'
  );
  return { yes: Number(yes), no: Number(no), abstain: Number(abstain) };
}

function pakWriteLinks_(book, id, column, doc) {
  const sheet = pakMain_(book);
  const cell = sheet.getRange(pakFindRow_(book, id), pakMap_(sheet)[column]);
  const label = 'Протокол · PDF';
  const links = SpreadsheetApp.newRichTextValue()
    .setText(label)
    .setLinkUrl(0, 'Протокол'.length, doc.url)
    .setLinkUrl(label.indexOf('PDF'), label.length, doc.pdf)
    .build();
  cell.setRichTextValue(links);
}

function pakSeminarProtocol_(book, id, requestId) {
  var entity = pakEntity_(book, id);
  if (requestId && entity.lastSeminarProtocolRequest === requestId) return;
  var headers = PAK_HEADERS.SEMINAR;
  const active = pakConfig_(book).activeSeminar;
  if (!entity.presence && !pakReadAttendance_(book, id) && active !== id) {
    const marks = pakPresence_(book);
    if (active || Object.values(marks).some((list) => list.some((person) => person.present))) {
      throw new Error(
        'Выберите эту строку → ПАК → Выбрать семинар для отметок, проверьте присутствующих и повторите.'
      );
    }
  }
  if (entity.card[headers.kind] === 'Защита перед экспертной комиссией' && !pakPresenceFrozen_(entity)) {
    const members = pakDefenceCommission_(book, entity);
    pakSaveCommissionAttendance_(book, entity, pakReadApprovedCommissionAttendance_(book, entity, members));
  }
  var presence = pakUsePresence_(book, entity);
  entity = pakEntity_(book, id);
  if (!entity.pendingProtocol) {
    entity.pendingProtocol = requestId || pakUuid_('DOC');
    pakSaveEntity_(book, entity);
  }
  var counts = null;
  const vote = entity.latestVote ? pakGet_(book, entity.latestVote) : null;
  if (entity.latestVote) {
    pakAssert_(vote && vote.data.counts, 'Тайное голосование ещё не завершено.');
    counts = vote.data.counts;
  } else {
    var a = [entity.card[headers.yes], entity.card[headers.no], entity.card[headers.abstain]];
    if (
      a.some(function (x) {
        return x !== '' && x != null;
      })
    ) {
      counts = pakCounts_(a[0], a[1], a[2]);
    }
    if (entity.card[headers.kind] === 'Предзащита') {
      pakAssert_(counts, 'Для предзащиты введите итоги открытого голосования.');
    }
  }
  var values = pakValues_(
    book,
    entity,
    'Протокол — ' + entity.card[headers.kind],
    counts,
    presence,
    'SEMINAR',
    vote?.data.roster?.length
  );
  values.document_id = entity.pendingProtocol;
  const context = { counts };
  if (vote) {
    context.votingMethod = 'ADoodle';
    context.admitted = vote.data.roster?.length;
    context.round = vote.data.round || 1;
  }
  var doc = pakBuildDocument_(book, entity.pendingProtocol, id, 'seminar', values, context);
  pakWriteLinks_(book, id, headers.protocolUrl, doc);
  entity = pakEntity_(book, id);
  entity.lastProtocol = {
    id: entity.pendingProtocol,
    url: doc.url,
    pdf: doc.pdf,
    counts: doc.context && doc.context.counts !== undefined ? doc.context.counts : counts
  };
  pakQueueSeminarProtocol_(book, id, entity.workId, entity.card[headers.kind], doc,
    pakDocumentDecision_(book, id, doc));
  entity.pendingProtocol = '';
  if (requestId) entity.lastSeminarProtocolRequest = requestId;
  pakSaveEntity_(book, entity);
  pakAudit_(book, id, 'PROTOCOL', { id: values.document_id, counts: counts });
}

function pakMakeProtocol() {
  const book = pakOwn_();
  const headers = PAK_HEADERS.SEMINAR;
  const selection = SpreadsheetApp.getActiveRange();
  pakAssert_(
    PAK_ROLE === 'SEMINAR' &&
      selection &&
      selection.getSheet().getParent().getId() === book.getId() &&
      selection.getSheet().getName() === headers.sheet &&
      selection.getRow() >= pakFirstDataRow_(selection.getSheet()) &&
      selection.getNumRows() === 1,
    'Выберите одну строку семинара.'
  );
  const sheet = selection.getSheet();
  const columns = pakMap_(sheet);
  const id = sheet.getRange(selection.getRow(), columns[PAK_ID]).getValue();
  if (pakOwner_() !== pakConfig_(book).owner) {
    return pakLock_(() => pakQueueOperatorAction_(book, 'SEMINAR_PROTOCOL',
      pakSelected_(book, { skipFolder: true })));
  }
  try {
    pakLock_(() => pakSeminarProtocol_(book, id || pakSelected_(book)));
    pakToast_('Протокол Docs и PDF сохранён.');
  } catch (error) {
    if (!error.pakLockBusy || !id) throw error;
    const cell = sheet.getRange(pakFindRow_(book, id), columns[headers.protocol]);
    cell.setValue(true);
    pakDeferCheckedEdit_({ range: cell, user: Session.getEffectiveUser() });
  }
}

function pakCommissionProtocol() {
  const book = pakOwn_();
  pakAssert_(pakConfig_(book).role === 'COUNCIL', 'Открытое решение о комиссии оформляет диссовет.');
  const row = pakSelectedRow_(book);
  const id = pakRead_(pakMain_(book), row)[PAK_ID];
  pakAssert_(id, 'Сначала выберите работу через ПАК → Выбрать работу для состава комиссии.');
  const draft = pakCommissionInputs_(book, id);
  pakAssert_(draft.hasCheckbox, 'В столбце «Решение о формировании комиссии» нужен флажок. Попросите сопровождающего настроить столбец.');
  const decision = { signature: draft.signature };

  if (pakOwner_() !== pakConfig_(book).owner) {
    return pakLock_(() => pakQueueOperatorAction_(book, 'COMMISSION_PROTOCOL', id, decision));
  }

  const props = PropertiesService.getScriptProperties();
  const key = 'PAK_COMMISSION:' + id;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(200)) {
    if (!props.getProperty(key)) {
      props.setProperty(key, JSON.stringify({
        request: pakUuid_('DOC'), editor: pakOwner_(), ...decision
      }));
    }
    book.toast('Протокол комиссии поставлен в очередь для выбранной работы.', 'ПАК', 8);
    return;
  }
  return pakWithAcquiredLock_(lock, () => {
    if (props.getProperty(key)) return pakRunCommissionRequest_(book, props, key);
    pakCommissionDocument_(book, id, pakUuid_('DOC'), decision);
  });
}

function pakRunCommissionRequest_(book, props, key) {
  const stored = props.getProperty(key);
  if (!stored) return;
  const id = key.slice('PAK_COMMISSION:'.length);
  if (pakExistingIds_(book)[id]) {
    const { request, editor, signature, approval } = JSON.parse(stored);
    try {
      pakAssertEditor_(book, editor);
      if (pakEntity_(book, id).lastCommissionRequest !== request) {
        pakCommissionDocument_(book, id, request, { signature, approval });
      }
    } catch (error) {
      pakPatch_(book, id, {
        [PAK_HEADERS.COUNCIL.status]: 'Ошибка протокола комиссии: ' + pakError_(error)
      });
    }
  }
  SpreadsheetApp.flush();
  if (props.getProperty(key) === stored) props.deleteProperty(key);
}

function pakCommissionInputs_(book, id) {
  const entity = pakEntity_(book, id);
  const headers = PAK_HEADERS.COUNCIL;
  const counts = pakCounts_(
    entity.card[headers.commissionYes],
    entity.card[headers.commissionNo],
    entity.card[headers.commissionAbstain]
  );
  const roster = pakConfig_(book).activeWork === id
    ? pakDirectory_(book, 'Состав экспертной комиссии').map(pakPerson_)
    : entity.commission || [];
  const people = pakRequireVotingEmails_(roster, 'экспертной комиссии')
    .map(({ name, email, degree, ran, expertType }) => ({ name, email, degree, ran, ...(expertType ? { expertType } : {}) }));
  pakAssert_(people.length, 'Выберите работу и заполните состав её комиссии.');

  const value = entity.card[headers.commissionDecision];
  const approved = value === true;
  const hasCheckbox = value === '' || value == null || typeof value === 'boolean';
  const signature = JSON.stringify([people, counts, approved]);
  return { entity, people, counts, approved, hasCheckbox, signature };
}

function pakCommissionDecision_(draft, request) {
  const message = 'Данные комиссии изменились. Проверьте состав, голоса и флажок решения, затем сформируйте протокол ещё раз.';
  if (request.signature) {
    pakAssert_(draft.hasCheckbox && draft.signature === request.signature, message);
    return { approved: draft.approved, decisionSignature: draft.signature };
  }

  if (request.approval) {
    const [people, counts, formerDecision] = JSON.parse(request.approval);
    pakAssert_(JSON.stringify([people, counts]) === JSON.stringify([draft.people, draft.counts]), message);
    const current = draft.entity.card[PAK_HEADERS.COUNCIL.commissionDecision];
    pakAssert_(draft.hasCheckbox || current === formerDecision, message);
  }
  return { approved: Boolean(request.approval), approval: request.approval || '' };
}

function pakCommissionDocument_(book, id, requestId, request) {
  const draft = pakCommissionInputs_(book, id);
  const { people, counts } = draft;
  const outcome = pakCommissionDecision_(draft, request);
  const headers = PAK_HEADERS.COUNCIL;
  let entity = draft.entity;
  const pending = entity.pendingCommissionProtocol && pakGet_(book, entity.pendingCommissionProtocol);
  if (pending) {
    const context = pending.data.context || {};
    const previousDecision = context.decisionSignature || context.approval || '';
    const requestedDecision = outcome.decisionSignature || outcome.approval || '';
    if (previousDecision !== requestedDecision) entity.pendingCommissionProtocol = '';
  }
  if (!entity.pendingCommissionProtocol) {
    entity.pendingCommissionProtocol = requestId;
    pakSaveEntity_(book, entity);
  }

  const values = pakValues_(
    book,
    entity,
    'Формирование экспертной комиссии',
    counts,
    pakCouncilPresence_(pakDirectory_(book, 'Состав диссертационного совета').map(pakPerson_)),
    'COMMISSION'
  );
  values.commission = people
    .map((person) => person.name + (person.degree ? ' — ' + person.degree : '') +
      (person.expertType ? ' (' + person.expertType.toLowerCase() + ' эксперт)' : ''))
    .join('\n');
  values.decision = (outcome.approved
    ? 'Утвердить состав экспертной комиссии.\nСостав экспертной комиссии: '
    : 'Предложенный состав экспертной комиссии не утверждён.\nПредложенный состав: ')
    + values.commission;
  values.document_id = entity.pendingCommissionProtocol;
  const doc = pakBuildDocument_(book, values.document_id, id, 'commission', values, {
    councilOnly: true,
    ...outcome,
    approvedCommission: outcome.approved ? people : null
  });
  pakWriteLinks_(book, id, headers.commissionProtocol, doc);

  entity = pakEntity_(book, id);
  entity.lastCommissionRequest = requestId;
  entity.pendingCommissionProtocol = '';
  if (doc.context?.approvedCommission) {
    entity.approvedCommission = {
      members: doc.context.approvedCommission, protocolId: doc.docId, approvedAt: pakNow_()
    };
  }
  pakSaveEntity_(book, entity);
  pakAudit_(book, id, 'COMMISSION_PROTOCOL', {
    document: values.document_id,
    counts,
    approved: outcome.approved,
    commission: people
  });
  pakToast_(outcome.approved
    ? 'Состав утверждён. Список появится в таблице семинаров после синхронизации.'
    : 'Протокол сохранён. Предложенный состав не утверждён.');
}


function pakVotingSummary_(counts, admitted) {
  if (!counts) return 'Голосование не проводилось.';
  const lines = [
    'Результаты голосования',
    'За: ' + counts.yes + '; против: ' + counts.no + '; воздержались: ' + counts.abstain + '.'
  ];
  if (admitted != null) lines.push('Допущено: ' + admitted);
  return lines.join('\n');
}

function pakProtocolDecision_(stage, counts, confirmed) {
  if (confirmed) return confirmed;
  if (!counts) return 'Доклад заслушан.';
  if (counts.yes + counts.no + counts.abstain === 0) {
    return 'Решение не принято. Голоса не поступили.';
  }
  if (stage === 'DEGREE') return 'Решение о присуждении степени подлежит подтверждению.';
  const supported = counts.yes > counts.no + counts.abstain;
  if (stage === 'ACCEPTANCE') {
    return supported
      ? 'Принять диссертацию к рассмотрению.'
      : 'Предложение о принятии диссертации к рассмотрению не получило большинства голосов.';
  }
  if (stage === 'APPROVAL') {
    return supported
      ? 'Предложение утвердить итоги предзащиты поддержано большинством проголосовавших.'
      : 'Предложение утвердить итоги предзащиты не получило большинства голосов.';
  }
  return supported
    ? 'Предложение поддержано большинством проголосовавших.'
    : 'Предложение не получило большинства голосов.';
}

function pakValues_(book, entity, title, counts, presence, stage, admitted) {
  var config = pakConfig_(book);
  var applicant = pakIdentity_(book, entity.card);
  var headers = PAK_HEADERS.SEMINAR;
  var details = (entity.protocolDetails || {})[stage || 'SEMINAR'] || {};
  var council = presence
    ? presence.council.filter(function (x) {
        return x.present;
      })
    : [];
  var experts = presence
    ? presence.experts.filter(function (x) {
        return x.present;
      })
    : [];
  var students = presence
    ? presence.students.filter(function (x) {
        return x.present;
      })
    : [];
  const seen = new Set();
  function unique(list) {
    return list.filter(function (x) {
      const name = pakMatchText_(x.name);
      if (!name) return false;
      const key = JSON.stringify([name, pakEmail_(x.email)]);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }
  council = unique(council);
  experts = unique(experts);
  students = unique(students);
  var people = council.concat(experts, students);
  const hasDegree = (person) =>
    !!person.degree ||
    /(?:кандидат|доктор|[кд]\s*\.\s*[а-яё.-]+\s*\.\s*н(?=[.\s,)]|$)|ph\.?\s*d\b)/iu.test(
      person.name
    );
  const listenersWithDegree = experts.filter(hasDegree);
  const otherListeners = experts.filter((person) => !hasDegree(person)).concat(students);
  function names(list) {
    return list.length
      ? list
          .map(function (x) {
            return x.name + (x.degree ? ' — ' + x.degree : '') + (x.ran ? ' — ' + x.ran : '');
          })
          .join('; ') + '.'
      : 'Нет.';
  }
  var v = {
    title: title,
    date: entity.card[headers.date] ? pakWhen_(entity.card[headers.date]) : pakWhen_(new Date()),
    room: pakText_(entity.card[headers.room]),
    author: applicant.name,
    theme: applicant.title,
    organization: applicant.organization,
    supervisors: applicant.supervisors,
    attendees: people.length ? names(people) : 'Сведения не внесены.',
    students: students.length ? names(students) : 'Нет отмеченных студентов.',
    commission: 'Не применяется.',
    yes: counts ? String(counts.yes) : '',
    no: counts ? String(counts.no) : '',
    abstain: counts ? String(counts.abstain) : '',
    voting: pakVotingSummary_(counts, admitted),
    decision: pakProtocolDecision_(stage, counts, pakText_(details.decision)),
    materials: DriveApp.getFolderById(entity.folderId).getUrl(),
    video: pakText_(entity.card[headers.video]),
    chair: details.chair || PAK_OPTIONS.chair || '________________',
    secretary: details.secretary || PAK_OPTIONS.secretary || '________________',
    document_id: '',
    meeting_caption:
      config.role === 'SEMINAR'
        ? 'Заседание научного семинара НГУ'
        : 'Заседание диссертационного совета НГУ по техническим наукам',
    signature_body: config.role === 'SEMINAR' ? 'семинара' : 'диссертационного совета',
    participants_count: presence ? String(people.length) : '________',
    council_count: presence ? String(council.length) : '________',
    council_list: presence ? names(council) : 'Сведения не предоставлены.',
    experts_count: presence ? String(listenersWithDegree.length) : '________',
    experts_list: presence ? names(listenersWithDegree) : 'Сведения не предоставлены.',
    other_count: presence ? String(otherListeners.length) : '________',
    other_list: presence ? names(otherListeners) : 'Сведения не предоставлены.',
    counting_committee:
      details.countingCommittee || PAK_OPTIONS.countingCommittee || '________________',
    protocol_number: details.protocolNumber || '________',
    defense_date: entity.card[PAK_HEADERS.COUNCIL.proposedDef]
      ? pakDayLabel_(entity.card[PAK_HEADERS.COUNCIL.proposedDef])
      : '________'
  };
  return pakProtocolAliases_(v);
}



function pakDefaultTemplate_(book, type) {
  const degree = type === 'degree';
  const key = degree ? 'TEMPLATE:DEGREE' : 'TEMPLATE:GENERAL';
  const cached = pakGet_(book, key);
  let file = cached && DriveApp.getFileById(cached.data.id);
  if (file && !file.isTrashed() && cached.state === 'READY') return file.getId();
  const name = degree ? 'ПАК — Шаблон выписки о степени' : 'ПАК — Общий шаблон протокола';
  const doc = file && !file.isTrashed()
    ? DocumentApp.openById(file.getId()) : DocumentApp.create(name);
  const id = doc.getId();
  pakPut_(book, key, 'TEMPLATE', '', 'PREPARING', { id });
  const body = doc.getBody();
  body.clear().setPageWidth(595.3).setPageHeight(841.9);
  if (degree) pakWriteDegreeTemplate_(body);
  else pakWriteGeneralTemplate_(body);
  doc.saveAndClose();
  DriveApp.getFileById(id).moveTo(pakTableFolder_(book));
  pakPut_(book, key, 'TEMPLATE', '', 'READY', { id });
  return id;
}

function pakInstallTemplates_(book) {
  const config = pakConfig_(book);
  const templates = config.templates || {};
  const kinds = config.role === 'COUNCIL' ? ['vote', 'commission', 'degree'] : ['seminar', 'vote'];
  const common = templates[kinds[0]] || templates.vote || templates.seminar || templates.commission;
  for (const type of kinds) {
    if (!templates[type]) {
      templates[type] = (type !== 'degree' && common) || pakDefaultTemplate_(book, type);
    }
  }
  config.templates = templates;
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
}

function pakProtocolFileName_(values) {
  const author = pakText_(values.author).slice(0, 70);
  const day = pakText_(values.date).split(' ')[0];
  return [values.title, author, day].filter(Boolean).join(' — ');
}

function pakBuildDocument_(book, id, entityId, type, values, context) {
  var destination = pakDocumentFolder_(book, entityId);
  var record = pakGet_(book, id);
  var config = pakConfig_(book);
  if (!record) {
    values = pakProtocolAliases_(values);
    var entity = pakEntity_(book, entityId);
    var template = config.templates[type]
      ? pakExtractId_(config.templates[type])
      : pakDefaultTemplate_(book, type);
    record = pakPut_(book, id, 'DOCUMENT', entityId, 'PENDING', {
      values: values,
      context: context || {},
      templateId: template,
      folderId: entity.folderId,
      name: pakProtocolFileName_(values),
      stagingName: '__ПАК_' + id,
      created: pakNow_(),
      mode: config.mode
    });
  }
  var data = record.data;
  if (data.folderId !== destination) {
    var newFolder = DriveApp.getFolderById(destination);
    [data.docId, data.pdfId].filter(Boolean).forEach(function (fileId) {
      DriveApp.getFileById(fileId).moveTo(newFolder);
    });
    data.folderId = destination;
    pakPut_(book, id, 'DOCUMENT', entityId, record.state, data);
  }
  if (record.state === 'DONE') {
    pakSaveDecision_(book, pakDocumentDecision_(book, entityId, data));
    return data;
  }
  const lookupName = data.stagingName || data.name;
  try {
    var folder = DriveApp.getFolderById(data.folderId);
    if (!data.docId) {
      var docs = folder.getFilesByName(lookupName);
      var file = docs.hasNext()
        ? docs.next()
        : DriveApp.getFileById(data.templateId).makeCopy(lookupName, folder);
      data.docId = file.getId();
      pakPut_(book, id, 'DOCUMENT', entityId, 'DOC_CREATED', data);
    }
    if (!data.filled) {
      var doc = DocumentApp.openById(data.docId);
      var body = doc.getBody();
      if (data.context && data.context.councilOnly) {
        pakRemoveGuestSections_(body);
      }
      const includeVotingWithDecision =
        type === 'degree' && !body.findText('\\{(?:voting_summary|voting)\\}');
      var fields = [];
      var found = body.findText('\\{[a-z_]+\\}');
      while (found) {
        fields.push(found);
        found = body.findText('\\{[a-z_]+\\}', found);
      }
      fields.forEach(function (f) {
        var t = f.getElement().asText().getText();
        var k = t.substring(f.getStartOffset() + 1, f.getEndOffsetInclusive());
        pakAssert_(
          Object.prototype.hasOwnProperty.call(data.values, k),
          'Неизвестное поле шаблона {' + k + '}.'
        );
      });
      fields.reverse().forEach(function (f) {
        var text = f.getElement().asText();
        var start = f.getStartOffset();
        var end = f.getEndOffsetInclusive();
        var key = text.getText().substring(start + 1, end);
        let v = String(data.values[key] || '');
        if (includeVotingWithDecision && (key === 'resolution' || key === 'decision')) {
          v = [data.values.voting, v].filter(Boolean).join('\n');
        }
        var attrs = text.getAttributes(start);
        text.deleteText(start, end);
        if (v) {
          text.insertText(start, v);
          text.setAttributes(start, start + v.length - 1, attrs);
        }
      });
      doc.saveAndClose();
      data.filled = true;
      pakPut_(book, id, 'DOCUMENT', entityId, 'PDF_PENDING', data);
    }
    if (!data.pdfId) {
      var pdfs = folder.getFilesByName(lookupName + '.pdf');
      var pdf = pdfs.hasNext()
        ? pdfs.next()
        : folder.createFile(
            DriveApp.getFileById(data.docId)
              .getAs(MimeType.PDF)
              .setName(lookupName + '.pdf')
          );
      data.pdfId = pdf.getId();
      pakPut_(book, id, 'DOCUMENT', entityId, 'PDF_CREATED', data);
    }
    const displayName = pakWithoutDemoPrefix_(data.name);
    if (data.stagingName || displayName !== data.name) {
      DriveApp.getFileById(data.docId).setName(displayName);
      DriveApp.getFileById(data.pdfId).setName(displayName + '.pdf');
    }
    data.name = displayName;
    data.url = 'https://docs.google.com/document/d/' + data.docId + '/edit';
    data.pdf = DriveApp.getFileById(data.pdfId).getUrl();
    pakSaveDecision_(book, pakDocumentDecision_(book, entityId, data));
    delete data.error;
    pakPut_(book, id, 'DOCUMENT', entityId, 'DONE', data);
    return data;
  } catch (error) {
    data.error = pakError_(error);
    pakPut_(book, id, 'DOCUMENT', entityId, 'ERROR', data);
    throw error;
  }
}

function pakRemoveGuestSections_(body) {
  const attendance = /\{(?:students|experts_count|experts_list|other_count|other_list)\}/g;
  const heading = /^(?:студенты|внешние эксперты|другие участники семинара)\s*:?\s*$/i;
  for (const paragraph of body.getParagraphs().reverse()) {
    const text = paragraph.editAsText();
    const original = text.getText();
    const lines = original.split('\n');
    let end = original.length;
    for (let i = lines.length - 1; i >= 0; i--) {
      const line = lines[i];
      const start = end - line.length;
      const remainder = line.replace(attendance, '');
      if (remainder !== line || heading.test(line.trim())) {
        pakAssert_(
          !/\{[a-z_]+\}/.test(remainder),
          'В образце рассмотрения вынесите сведения о присутствии на отдельную строку.'
        );
        if (text.getText() === line) {
          paragraph.clear();
          const parent = paragraph.getParent();
          if (
            parent.getNumChildren() > 1 &&
            parent.getChildIndex(paragraph) < parent.getNumChildren() - 1
          ) {
            paragraph.removeFromParent();
          }
          break;
        }
        if (end < text.getText().length) text.deleteText(start, end);
        else if (start > 0) text.deleteText(start - 1, end - 1);
      }
      end = start - 1;
    }
  }
}



function pakProtocolDetails() {
  var book = pakOwn_();
  var config = pakConfig_(book);
  const sheetName = PAK_HEADERS[config.role].sheet;
  const selection = SpreadsheetApp.getActiveRange();
  pakAssert_(selection && selection.getSheet().getName() === sheetName,
    'Откройте лист «' + sheetName + '» и выберите ячейку в строке нужной работы.');
  var id = pakSelected_(book, { skipFolder: true });
  var entity = pakEntity_(book, id);
  const applicant = pakIdentity_(book, entity.card);
  const workLabel = 'Соискатель: ' + applicant.name + '\nТема: ' + applicant.title;
  var ui = SpreadsheetApp.getUi();
  var stage = 'SEMINAR';
  const stages = [
    ['ACCEPTANCE', 'Рассмотрение диссертационным советом'],
    ['APPROVAL', 'Утверждение итогов предзащиты'],
    ['COMMISSION', 'Формирование экспертной комиссии'],
    ['DEGREE', 'Выписка о присуждении степени']
  ];
  if (config.role === 'COUNCIL') {
    var pick = ui.prompt(
      'Выберите документ для реквизитов',
      workLabel + '\n\n' + stages.map((item, index) => (index + 1) + '. ' + item[1]).join('\n') +
        '\n\nВведите номер варианта слева от названия документа.',
      ui.ButtonSet.OK_CANCEL
    );
    if (pick.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    const number = pakText_(pick.getResponseText());
    pakAssert_(/^[1-4]$/.test(number), 'Выберите номер от 1 до 4.');
    stage = stages[Number(number) - 1][0];
  }
  const documentLabel = stage === 'SEMINAR' ? 'Протокол семинара'
    : stages.find((item) => item[0] === stage)[1];
  var original = (entity.protocolDetails || {})[stage] || {};
  var result = Object.assign({}, original);
  var fields = [
    ['chair', 'Председатель', PAK_OPTIONS.chair || '', 'Введите ФИО председателя для строки подписи.'],
    ['secretary', 'Секретарь', PAK_OPTIONS.secretary || '', 'Введите ФИО секретаря для строки подписи.'],
    ['countingCommittee', 'Счётная комиссия', PAK_OPTIONS.countingCommittee || '',
      'Введите ФИО членов счётной комиссии через запятую, если комиссия назначена.'],
    ['protocolNumber', 'Номер протокола', '', 'Введите номер, который должен стоять в реквизитах документа.'],
    ['decision', 'Подтверждённое решение / заключение', '',
      'Введите утверждённую формулировку решения, которую нужно включить в документ.']
  ];
  if (stage === 'COMMISSION') fields.pop();
  for (const f of fields) {
    var a = ui.prompt(
      f[1],
      workLabel + '\nДокумент: ' + documentLabel + '\n\n' + f[3] +
        (result[f[0]] || f[2] ? '\nТекущее значение: ' + (result[f[0]] || f[2]) : '') +
        '\nНажмите «ОК» с пустым полем, чтобы оставить прежнее значение, или «Отмена», чтобы выйти без сохранения.',
      ui.ButtonSet.OK_CANCEL
    );
    if (a.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    var value = pakText_(a.getResponseText());
    if (value) {
      result[f[0]] = value;
    }
  }
  pakLock_(function () {
    var e = pakEntity_(book, id);
    e.protocolDetails = e.protocolDetails || {};
    e.protocolDetails[stage] = result;
    pakSaveEntity_(book, e);
    pakAudit_(book, id, 'PROTOCOL_DETAILS', { stage: stage, details: result });
  });
  pakToast_('Реквизиты сохранены для следующего протокола.');
}

function pakConfigureTemplates() {
  var book = pakOwnerOnly_();
  var ui = SpreadsheetApp.getUi();
  var config = pakConfig_(book);
  var p = ui.prompt(
    'Общий шаблон протокола',
    'Ссылка на Google Документ, созданный из общего образца. Пусто — оставить прежний.',
    ui.ButtonSet.OK_CANCEL
  );
  if (p.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  var common = pakText_(p.getResponseText());
  var degree = '';
  if (config.role === 'COUNCIL') {
    p = ui.prompt(
      'Шаблон выписки о степени',
      'Ссылка на Google Документ, созданный из образца выписки. Пусто — оставить прежний.',
      ui.ButtonSet.OK_CANCEL
    );
    if (p.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    degree = pakText_(p.getResponseText());
  }
  pakLock_(function () {
    var c = pakConfig_(book);
    c.templates = c.templates || {};
    function native(v) {
      var id = pakExtractId_(v);
      pakAssert_(
        DriveApp.getFileById(id).getMimeType() === 'application/vnd.google-apps.document',
        'Сначала откройте DOCX и выберите «Файл → Сохранить как Google Документ». Нужна ссылка на новый Google Документ.'
      );
      return id;
    }
    var generalId = common ? native(common) : '';
    var degreeId = degree ? native(degree) : '';
    if (generalId) {
      c.templates.seminar = generalId;
      c.templates.vote = generalId;
      c.templates.commission = generalId;
    }
    if (degreeId) {
      c.templates.degree = degreeId;
    }
    pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', c);
  });
  pakToast_('Образцы подключены. Исходные документы не изменены.');
}

function pakProtocolAliases_(v) {
  v.protocol_title = v.title.toUpperCase();
  v.event_subject = v.theme;
  v.location = v.room;
  v.supervisor = v.supervisors;
  v.voting_summary = v.voting;
  v.resolution = v.decision;
  return v;
}

function pakOpenTemplates() {
  const config = pakConfig_(pakOwn_());
  const types = config.role === 'SEMINAR'
    ? { seminar: 'Протокол семинара', vote: 'Тайное голосование' }
    : { vote: 'Рассмотрение и утверждение', commission: 'Решение о комиссии', degree: 'Выписка о степени' };
  const labels = new Map();
  for (const [type, label] of Object.entries(types)) {
    const value = (config.templates || {})[type];
    if (!value) continue;
    const id = pakExtractId_(value);
    labels.set(id, (labels.get(id) || []).concat(label));
  }
  pakAssert_(labels.size, 'Сначала выполните установку или подключите образцы протоколов.');
  const links = Array.from(labels, ([id, names]) =>
    '<p><a target="_blank" rel="noopener" href="https://docs.google.com/document/d/' +
    encodeURIComponent(id) + '/edit">' + names.join(' / ') + '</a></p>');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(links.join('')).setHeight(150),
    'Шаблоны этой таблицы');
}


function pakTemplateParagraph_(body, text, style) {
  const p = body.appendParagraph(text);
  const align = DocumentApp.HorizontalAlignment;
  p.setAlignment(style === 'title' ? align.CENTER : style === 'right' ? align.RIGHT : align.JUSTIFY);
  p.setSpacingBefore(0).setSpacingAfter(style === 'title' ? 12 : 8).setLineSpacing(1);
  if (text) p.editAsText().setFontFamily('Arial').setFontSize(12).setBold(style === 'title' || style === 'bold');
}

function pakWriteGeneralTemplate_(body) {
  body.setMarginTop(56.7);
  body.setMarginBottom(56.7);
  body.setMarginLeft(85.05);
  body.setMarginRight(42.52);
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "{protocol_title}\n{meeting_caption}\n«{author}. {event_subject}»", "title");
  pakTemplateParagraph_(body, "{date}", "right");
  pakTemplateParagraph_(body, "{location}", "right");
  pakTemplateParagraph_(body, "Присутствовало {participants_count} участников.");
  pakTemplateParagraph_(body, "Из них {council_count} членов совета по защите диссертаций по техническим наукам в НГУ:");
  pakTemplateParagraph_(body, "{council_list}");
  pakTemplateParagraph_(body, "И {experts_count} слушателей с учёной степенью.");
  pakTemplateParagraph_(body, "{experts_list}");
  pakTemplateParagraph_(body, "Также {other_count} без учёной степени:");
  pakTemplateParagraph_(body, "{other_list}");
  pakTemplateParagraph_(body, "Счётная комиссия сформирована в составе: {counting_committee}.");
  pakTemplateParagraph_(body, "Представлена диссертация на соискание учёной степени кандидата технических наук. Соискатель: {author}. Тема диссертации: «{theme}». Научный руководитель: {supervisor}.");
  pakTemplateParagraph_(body, "{voting_summary}");
  pakTemplateParagraph_(body, "{resolution}", "bold");
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "Председатель {signature_body} __________________  {chair}");
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "Секретарь {signature_body} __________________  {secretary}");
}

function pakWriteDegreeTemplate_(body) {
  body.setMarginTop(72);
  body.setMarginBottom(72);
  body.setMarginLeft(72);
  body.setMarginRight(72);
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "ВЫПИСКА ИЗ ПРОТОКОЛА № {protocol_number}\nЗАСЕДАНИЯ ДИССЕРТАЦИОННОГО СОВЕТА НГУ\nПО ТЕХНИЧЕСКИМ НАУКАМ", "title");
  pakTemplateParagraph_(body, "{date}", "right");
  pakTemplateParagraph_(body, "На заседании рассмотрена диссертация на соискание учёной степени кандидата технических наук.");
  body.appendTable([
    ["Автор:", "{author}"],
    ["Тема диссертации:", "{theme}"],
    ["Выполнена в организации:", "{organization}"],
    ["Научный руководитель:", "{supervisor}"]
  ]).editAsText().setFontFamily('Arial').setFontSize(12);
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "Рассмотрен вопрос об утверждении результата открытой защиты диссертации, состоявшейся {defense_date}, и о присуждении соискателю {author} учёной степени кандидата технических наук.");
  pakTemplateParagraph_(body, "{voting_summary}");
  pakTemplateParagraph_(body, "{resolution}", "bold");
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "Председатель диссертационного совета НГУ\nпо техническим наукам __________________  {chair}");
  pakTemplateParagraph_(body, "");
  pakTemplateParagraph_(body, "Секретарь диссертационного совета НГУ\nпо техническим наукам __________________  {secretary}");
}

function pakRefreshProtocolPdf() {
  const book = pakOwn_();
  const id = pakRead_(pakMain_(book), pakSelectedRow_(book))[PAK_ID];
  pakAssert_(id, 'Выберите строку с готовым протоколом.');
  const docs = pakJobs_(book, 'DOCUMENT')
    .filter((job) => job.entityId === id && job.state === 'DONE' && job.data.docId && job.data.pdfId)
    .sort((left, right) => String(right.data.created || right.updated).localeCompare(String(left.data.created || left.updated)));
  pakAssert_(docs.length, 'Для этой строки выберите таблицу, в которой выпустили протокол.');
  const chosen = pakChooseProtocolPdf_(docs);
  if (!chosen) return;
  if (pakOwner_() !== pakConfig_(book).owner) {
    return pakLock_(() => pakQueueOperatorAction_(book, 'REFRESH_PDF', id, { documentId: chosen.id, kind: chosen.id }));
  }
  pakLock_(() => pakReplaceProtocolPdf_(book, id, chosen.id));
  pakToast_('PDF обновлён. Ссылка осталась прежней.');
}

function pakChooseProtocolPdf_(docs) {
  if (docs.length === 1) return docs[0];
  const ui = SpreadsheetApp.getUi();
  const list = docs.map(({ data, updated }, index) =>
    (index + 1) + '. ' + data.name + ' · выпущен ' + pakWhen_(data.created || updated)
  );
  const answer = ui.prompt('Какой PDF обновить', list.join('\n') + '\n\nВведите номер.',
    ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return null;
  const number = Number(pakText_(answer.getResponseText()));
  pakAssert_(Number.isInteger(number) && number >= 1 && number <= docs.length, 'Выберите номер протокола из списка.');
  return docs[number - 1];
}

function pakReplaceProtocolPdf_(book, entityId, documentId) {
  const record = pakGet_(book, documentId);
  pakAssert_(record?.kind === 'DOCUMENT' && record.entityId === entityId && record.state === 'DONE',
    'Готовый протокол для этой строки не найден.');
  const { docId, pdfId } = record.data;
  pakAssert_(docId && pdfId && docId !== pdfId, 'У протокола нет пары Google Документ и PDF.');
  pakAssert_(typeof Drive !== 'undefined', 'В проекте Apps Script подключите сервис Drive API v3.');
  const pdf = DriveApp.getFileById(pdfId);
  pakAssert_(pdf.getMimeType() === MimeType.PDF && !pdf.isTrashed(), 'Существующий PDF должен быть доступен.');
  const source = DriveApp.getFileById(docId);
  pakAssert_(!source.isTrashed(), 'Google Документ протокола находится в корзине.');
  Drive.Files.update({}, pdfId, source.getAs(MimeType.PDF), { supportsAllDrives: true, fields: 'id' });
  pakAudit_(book, entityId, 'PDF_REFRESHED', { documentId, pdfId });
}
