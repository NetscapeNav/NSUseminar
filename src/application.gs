function pakIdentity_(book, card) {
  var headers = PAK_HEADERS[pakConfig_(book).role];
  return {
    name: pakText_(card[headers.name]),
    email: pakEmail_(card[headers.email]),
    title: pakText_(card[headers.title]),
    annotation: pakText_(card[headers.annotation]),
    supervisors: pakText_(card[headers.supervisors]),
    organization: pakText_(card[headers.organization]),
    materials: pakText_(card[headers.materials])
  };
}

function pakValidate_(applicant) {
  pakAssert_(applicant.name && applicant.title, 'Заполните ФИО и тему.');
  pakAssert_(pakValidEmail_(applicant.email), 'Укажите корректный email.');
}

function pakCreate_(book, id, fields, source, relation) {
  var main = pakMain_(book);
  var columns = pakMap_(main);
  var record = pakGet_(book, 'E:' + id);
  if (!record) {
    var headers = PAK_HEADERS[pakConfig_(book).role];
    if (!fields[headers.status]) {
      fields[headers.status] = 'Заявка получена';
    }
    var values = new Array(main.getLastColumn()).fill('');
    Object.keys(fields).forEach(function (k) {
      pakAssert_(columns[k], 'Неизвестный столбец «' + k + '».');
      values[columns[k] - 1] = pakCell_(fields[k]);
    });
    values[columns[PAK_ID] - 1] = id;
    const first = pakFirstDataRow_(main);
    var present =
      main.getLastRow() >= first &&
      main
        .getRange(first, columns[PAK_ID], main.getLastRow() - first + 1, 1)
        .getValues()
        .some(function (r) {
          return r[0] === id;
        });
    if (!present) {
      pakAppendMain_(main, values);
    }
    record = {
      data: {
        id: id,
        source: source,
        created: pakNow_(),
        lifecycle: 'DRAFT',
        links: [],
        snapshot: fields
      }
    };
    pakSaveEntity_(book, record.data);
  }
  if (relation) {
    Object.keys(relation).forEach(function (k) {
      record.data[k] = relation[k];
    });
    pakSaveEntity_(book, record.data);
  }
  pakEnsureFolder_(book, record.data);
  return id;
}

function pakRegisterRow_(book, row, { skipFolder = false } = {}) {
  var sheet = pakMain_(book);
  var columns = pakMap_(sheet);
  var card = pakRead_(sheet, row);
  var applicant = pakIdentity_(book, card);
  pakValidate_(applicant);
  var id = card[PAK_ID];
  if (!id) {
    id = pakUuid_(pakConfig_(book).role === 'SEMINAR' ? 'S' : 'W');
    sheet.getRange(row, columns[PAK_ID]).setValue(id);
  }
  if (!pakGet_(book, 'E:' + id)) {
    pakSaveEntity_(book, {
      id: id,
      source: 'MANUAL',
      created: pakNow_(),
      lifecycle: 'DRAFT',
      links: [],
      snapshot: card
    });
  }
  if (!skipFolder) pakEnsureFolder_(book, pakEntity_(book, id));
  return id;
}

function pakResubmit() {
  pakLock_(function () {
    var book = pakOwn_();
    const config = pakConfig_(book);
    pakAssert_(config.role === 'COUNCIL', 'Команда доступна в диссертациях.');
    const deferred = pakOwner_() !== config.owner;
    const id = pakSelected_(book, { skipFolder: deferred });
    if (deferred) return pakQueueOperatorAction_(book, 'RESUBMIT', id);
    pakResubmitWork_(book, id, pakUuid_('W'));
    pakToast_('Создана новая строка и отдельная папка.');
  });
}

function pakResubmitWork_(book, id, fresh) {
  const headers = PAK_HEADERS.COUNCIL;
  const entity = pakEntity_(book, id);
  pakAssert_(
    /отклонена/i.test(pakText_(entity.card[headers.status])),
    'Новая подача оформляется после отклонения старой работы.'
  );
  const existing = pakGet_(book, 'E:' + fresh);
  if (existing?.data.previousId === id) return fresh;
  const fields = {};
  for (const key of ['name', 'email', 'title', 'annotation', 'organization', 'supervisors', 'materials']) {
    fields[headers[key]] = entity.card[headers[key]];
  }
  pakCreate_(book, fresh, fields, 'RESUBMIT:' + id);
  const result = pakEntity_(book, fresh);
  result.previousId = id;
  pakSaveEntity_(book, result);
  pakAudit_(book, fresh, 'RESUBMITTED', { previousId: id });
  return fresh;
}

function pakRegisterSelected() {
  pakLock_(function () {
    var book = pakOwn_();
    const deferred = pakOwner_() !== pakConfig_(book).owner;
    var id = pakSelected_(book, { skipFolder: deferred });
    if (deferred) return pakQueueOperatorAction_(book, 'REGISTER_ROW', id);
    pakToast_('Строка зарегистрирована: ' + id);
  });
}



function pakImportTalk() {
  var ui = SpreadsheetApp.getUi();
  const book = pakOwn_();
  pakAssert_(pakConfig_(book).role === 'COUNCIL', 'Команда доступна в диссертациях.');
  const peer = pakPeer_(book);
  const answer = ui.prompt(
    'Создать работу из выступления',
    'Введите дату семинара в Новосибирске (ДД.ММ.ГГГГ).',
    ui.ButtonSet.OK_CANCEL
  );
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const day = pakText_(answer.getResponseText());
  pakAssert_(/^\d{1,2}\.\d{1,2}\.\d{4}$/.test(day), 'Введите дату в формате ДД.ММ.ГГГГ.');
  const target = pakWhen_(pakDate_(day)).slice(0, 10);
  const h = PAK_HEADERS.SEMINAR;
  const talks = pakRows_(pakMain_(peer)).filter(({ value: card }) =>
    card[PAK_ID] && card[h.date] && pakWhen_(pakDate_(card[h.date])).slice(0, 10) === target
  );
  pakAssert_(talks.length, 'На эту дату нет зарегистрированных выступлений.');
  const selection = pakChooseTalk_(ui, talks.map(({ value: card }) => ({
    id: card[PAK_ID], caption: pakTalkCaption_(card), card
  })), 'Создать работу из выступления',
    'Данные соискателя и ссылка на выступление появятся на листе «Диссертационные работы». Если работа с этим выступлением уже есть, ПАК покажет её.'
  );
  if (!selection) return;
  const talk = selection.card;
  const id = pakLock_(() => {
    const current = pakEntity_(peer, talk[PAK_ID]).card;
    pakAssert_(
      [h.name, h.title, h.kind, h.date].every(
        (key) =>
          current[key] === talk[key] ||
          (key === h.date && pakDate_(current[key]) === pakDate_(talk[key]))
      ),
      'Выступление изменилось. Повторите выбор.'
    );
    if (pakOwner_() !== pakConfig_(book).owner) {
      pakQueueOperatorAction_(book, 'IMPORT_TALK', talk[PAK_ID], { caption: pakTalkCaption_(current) });
      return;
    }
    return pakImportTalk_(book, talk[PAK_ID]);
  });
  if (id) ui.alert('Работа в листе «Диссертационные работы», строка ' + pakFindRow_(book, id) + '.');
}

function pakTalkCaption_(card) {
  const h = PAK_HEADERS.SEMINAR;
  const date = card[h.date];
  const dateLabel = date && Number.isFinite(Date.parse(date))
    ? pakWhen_(date) : pakText_(date) || 'дата не назначена';
  return [card[h.name] + ' — ' + card[h.title], card[h.kind], dateLabel, card[h.room]]
    .map(pakText_).filter(Boolean).join(' · ');
}

function pakChooseTalk_(ui, choices, title, destination) {
  if (choices.length === 1) {
    return ui.alert(title, choices[0].caption + '\n\n' + destination, ui.ButtonSet.YES_NO) === ui.Button.YES
      ? choices[0] : null;
  }
  const counts = new Map();
  for (const { caption } of choices) counts.set(caption, (counts.get(caption) || 0) + 1);
  const list = choices.map(({ id, caption }, index) =>
    (index + 1) + '. ' + caption +
    (counts.get(caption) > 1 ? ' · ' + (id ? 'код ' + id.slice(-12) : 'без регистрации') : '')
  );
  const answer = ui.prompt(title,
    destination + '\n\n' + list.join('\n') + '\n\nВведите номер варианта слева от описания, например 1.',
    ui.ButtonSet.OK_CANCEL
  );
  if (answer.getSelectedButton() !== ui.Button.OK) return null;
  const number = pakText_(answer.getResponseText());
  const picked = /^\d+$/.test(number) && choices[Number(number) - 1];
  pakAssert_(picked, 'Введите номер варианта из списка.');
  return picked;
}

function pakImportTalk_(book, id) {
  var peer = pakPeer_(book);
  var talk = pakEntity_(peer, id);
  var src = 'IMPORT:' + peer.getId() + ':' + id;
  var record = pakGet_(book, src);
  if (record && record.state === 'DONE') {
    return record.data.id;
  }
  const existing = pakWorkForTalk_(book, id);
  if (existing && !record) return existing;
  var headers = PAK_HEADERS.COUNCIL;
  var applicant = pakIdentity_(peer, talk.card);
  var fields = {};
  Object.keys(applicant).forEach(function (k) {
    fields[headers[k]] = applicant[k];
  });
  var newId = record ? record.data.id : pakUuid_('W');
  if (!record) {
    pakPut_(book, src, 'IMPORT', newId, 'PENDING', { id: newId });
  }
  pakCreate_(book, newId, fields, src);
  var work = pakEntity_(book, newId);
  work.sourceSeminarId = id;
  work.sourceFolderId = talk.folderId;
  pakSaveEntity_(book, work);
  var importedLinks = {};
  importedLinks[headers.links] = pakWorkLinksText_(peer, work);
  pakPatch_(book, newId, importedLinks);
  var folder = DriveApp.getFolderById(work.folderId);
  var name = 'Материалы выбранного выступления — ' + id;
  if (!folder.getFilesByName(name).hasNext()) {
    DriveApp.createShortcut(talk.folderId).setName(name).moveTo(folder);
  }
  pakPut_(book, src, 'IMPORT', newId, 'DONE', { id: newId });
  return newId;
}

function pakRefreshLinkedSeminars_(book) {
  if (!pakConfig_(book).peerId) return;
  try {
    pakRefreshWorkLinks_(book, pakPeer_(book));
  } catch (error) {
    console.warn('Связанные семинары: ' + pakError_(error));
  }
}

function pakRefreshWorkLinks_(book, peer) {
  const linksColumn = PAK_HEADERS.COUNCIL.links;
  const rows = new Map(pakRows_(pakMain_(book)).map(({ value }) => [value[PAK_ID], value]));
  const seminarRows = pakSeminarRowsById_(peer);
  for (const { data } of pakJobs_(book, 'ENTITY')) {
    const card = rows.get(data.id);
    if (!card || (!data.links?.length && !data.sourceSeminarId)) continue;
    const links = pakWorkLinksText_(peer, data, seminarRows);
    if (links !== card[linksColumn]) pakPatch_(book, data.id, { [linksColumn]: links });
  }
}

function pakMatchText_(value) {
  return pakText_(value).toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ');
}

function pakSeminarCandidates_(book, card) {
  var headers = PAK_HEADERS.COUNCIL;
  var name = pakMatchText_(card[headers.name]);
  var email = pakEmail_(card[headers.email]);
  var title = pakMatchText_(card[headers.title]);
  if (!name && !email) {
    return [];
  }
  var peer = pakPeer_(book);
  return pakRows_(pakMain_(peer))
    .filter(function (row) {
      var applicant = pakIdentity_(peer, row.value);
      return (
        (!email || pakEmail_(applicant.email) === email) &&
        (!name || pakMatchText_(applicant.name) === name) &&
        (!title || pakMatchText_(applicant.title) === title) &&
        applicant.name &&
        applicant.title &&
        pakValidEmail_(applicant.email)
      );
    })
    .map(function (row) {
      return {
        row: row.row,
        id: row.value[PAK_ID] || '',
        fields: pakIdentity_(peer, row.value),
        caption: pakTalkCaption_(row.value),
        date: row.value[PAK_HEADERS.SEMINAR.date],
        book: peer
      };
    });
}

function pakWorkForTalk_(book, sourceId) {
  const rows = pakExistingIds_(book);
  const works = pakJobs_(book, 'ENTITY').filter(
    (job) => rows[job.entityId] && job.data.sourceSeminarId === sourceId
  );
  pakAssert_(
    works.length < 2,
    'У этого выступления уже несколько работ. Проверьте строки ' +
      works.map((job) => pakFindRow_(book, job.entityId)).join(', ') +
      '.'
  );
  return works.length ? works[0].entityId : '';
}

function pakFillWorkCandidate_(book, row, candidate, preview, { skipFolder = false } = {}) {
  var sheet = pakMain_(book);
  var headers = PAK_HEADERS.COUNCIL;
  var card = pakRead_(sheet, row);
  var patch = {};
  var sourceRow = candidate.id ? pakFindRow_(candidate.book, candidate.id) : candidate.row;
  var fresh = pakRead_(pakMain_(candidate.book), sourceRow);
  var fields = pakIdentity_(candidate.book, fresh);
  pakAssert_(
    JSON.stringify(fields) === JSON.stringify(candidate.fields),
    'Данные выступления изменились. Повторите выбор.'
  );
  var sourceId = candidate.id;
  if (!preview) {
    pakAssert_(sourceId, 'Сначала зарегистрируйте выступление в таблице семинаров.');
    const existing = pakWorkForTalk_(book, sourceId);
    pakAssert_(
      !existing || existing === card[PAK_ID],
      existing
        ? 'По этому выступлению уже есть работа, строка ' + pakFindRow_(book, existing) + '.'
        : ''
    );
    if (card[PAK_ID]) {
      const previous = pakEntity_(book, card[PAK_ID]).sourceSeminarId;
      pakAssert_(
        !previous || previous === sourceId,
        'Эта работа уже связана с другим выступлением.'
      );
    }
  }
  pakAssert_(
    !candidate.id || fresh[PAK_ID] === candidate.id,
    'Строка выступления переместилась. Повторите выбор.'
  );
  Object.keys(fields).forEach(function (key) {
    if (!pakText_(card[headers[key]])) {
      patch[headers[key]] = fields[key];
    }
  });
  var columns = pakMap_(sheet);
  Object.keys(patch).forEach(function (name) {
    sheet.getRange(row, columns[name]).setValue(pakCell_(patch[name]));
  });
  if (preview) {
    sheet
      .getRange(row, columns[headers.status])
      .setValue(
        'Данные подставлены. Для создания работы выберите ПАК → Подтянуть данные из семинаров.'
      );
    return;
  }
  var id = pakRegisterRow_(book, row, { skipFolder });
  var work = pakEntity_(book, id);
  work.sourceSeminarId = sourceId;
  work.sourceSeminarBookId = candidate.book.getId();
  pakSaveEntity_(book, work);
  var update = {};
  update[headers.links] = pakWorkLinksText_(candidate.book, work);
  update[headers.status] = 'Данные подтянуты из выступления; работа зарегистрирована';
  pakPatch_(book, id, update);
  pakAudit_(book, id, 'MANUAL_WORK_FILLED', {
    sourceSeminarId: sourceId,
    filled: Object.keys(patch)
  });
  return id;
}

function pakAutofillWork_(book, row) {
  var sheet = pakMain_(book);
  var card = pakRead_(sheet, row);
  var headers = PAK_HEADERS.COUNCIL;
  if (card[PAK_ID] || (!pakText_(card[headers.name]) && !pakText_(card[headers.email]))) {
    return;
  }
  if (!pakConfig_(book).peerId) {
    sheet
      .getRange(row, pakMap_(sheet)[headers.status])
      .setValue(
        'Таблицы не связаны. Владелец должен выполнить ПАК → Администрирование → Связать со второй таблицей в обоих файлах.'
      );
    return;
  }
  var candidates = pakSeminarCandidates_(book, card);
  if (candidates.length === 1) {
    return pakFillWorkCandidate_(book, row, candidates[0], true);
  }
  if (candidates.length > 1) {
    sheet
      .getRange(row, pakMap_(sheet)[headers.status])
      .setValue('Найдено несколько выступлений: ПАК → Подтянуть данные из семинаров');
  } else {
    sheet
      .getRange(row, pakMap_(sheet)[headers.status])
      .setValue(
        'Совпадений в «Семинарах» нет. Проверьте ФИО/email и тему либо заполните новую работу вручную.'
      );
  }
}

function pakFillSelectedFromSeminars() {
  var book = pakOwn_();
  var headers = PAK_HEADERS.COUNCIL;
  var selection = SpreadsheetApp.getActiveRange();
  pakAssert_(pakConfig_(book).role === 'COUNCIL', 'Команда находится в таблице секретаря диссертационного совета.');
  pakAssert_(
    selection &&
      selection.getSheet().getParent().getId() === book.getId() &&
      selection.getSheet().getName() === headers.sheet &&
      selection.getRow() >= pakFirstDataRow_(selection.getSheet()) &&
      selection.getNumRows() === 1,
    'Выберите одну строку работы, содержащую ФИО или email.'
  );
  var row = selection.getRow();
  var card = pakRead_(pakMain_(book), row);
  let candidates = pakSeminarCandidates_(book, card);
  pakAssert_(
    candidates.length,
    'Совпадений нет. Проверьте ФИО/email или заполните данные новой работы вручную.'
  );
  candidates = candidates.filter((item) => item.id);
  pakAssert_(candidates.length, 'Сначала зарегистрируйте выступление в таблице «Научный семинар».');
  const source = card[PAK_ID] && pakEntity_(book, card[PAK_ID]).sourceSeminarId;
  const candidate = pakChooseWorkSource_(card, headers, candidates, source);
  if (!candidate) return;
  var id = pakLock_(function () {
    pakAssert_(
      JSON.stringify(pakRead_(pakMain_(book), row)) === JSON.stringify(card),
      'Строка работы изменилась. Повторите команду.'
    );
    const deferred = pakOwner_() !== pakConfig_(book).owner;
    const work = pakFillWorkCandidate_(book, row, candidate, false, { skipFolder: deferred });
    if (deferred) pakQueueOperatorAction_(book, 'REGISTER_ROW', work);
    return work;
  });
  pakToast_('Данные заполнены. Источник в «Связанных семинарах» — ' + candidate.caption);
  return id;
}

function pakChooseWorkSource_(card, headers, candidates, source) {
  if (source) {
    const linked = candidates.find((item) => item.id === source);
    pakAssert_(linked, 'Карточка уже связана с другим выступлением. Проверьте «Связанные семинары» и данные соискателя.');
    return linked;
  }
  const first = candidates[0];
  if (candidates.length === 1) return first;
  const differences = Object.keys(first.fields).filter((key) =>
    !pakText_(card[headers[key]]) && candidates.some((item) => item.fields[key] !== first.fields[key])
  );
  if (!differences.length) {
    const time = (item) => Date.parse(item.date) || 0;
    return candidates.reduce((latest, item) => time(item) > time(latest) ? item : latest);
  }
  const choices = candidates.map((item) => {
    const values = differences.map((key) => {
      const value = pakText_(item.fields[key]).replace(/\s+/g, ' ');
      return headers[key] + ': ' + (value ? value.slice(0, 110) + (value.length > 110 ? '…' : '') : 'пусто');
    });
    return { ...item, caption: item.caption + '\n' + values.join(' · '), originalCaption: item.caption };
  });
  const chosen = pakChooseTalk_(SpreadsheetApp.getUi(), choices, 'Выберите источник данных для работы',
    'Выберите, из какого выступления взять данные. Ниже показаны различия только в тех полях работы, которые сейчас пусты. ПАК добавит ссылку на выбранное выступление.');
  return chosen && { ...chosen, caption: chosen.originalCaption };
}

function pakSeminarRowsById_(book) {
  return new Map(pakRows_(pakMain_(book))
    .filter(({ value }) => value[PAK_ID])
    .map(({ row, value }) => [value[PAK_ID], row]));
}

function pakWorkLinksText_(peer, work, rows = pakSeminarRowsById_(peer)) {
  const base = peer.getUrl() + '#gid=' + pakMain_(peer).getSheetId() + '&range=A';
  const seminars = work.links || [];
  const labels = seminars.filter(({ id }) => rows.has(id))
    .map(({ id, kind }) => kind + ': ' + base + rows.get(id));
  if (rows.has(work.sourceSeminarId) && !seminars.some(({ id }) => id === work.sourceSeminarId)) {
    labels.unshift('Исходное выступление: ' + base + rows.get(work.sourceSeminarId));
  }
  return labels.join('\n');
}
