const PAK_PERSON_NAME_COLUMNS = ['ФИО', 'ФИО участника', 'ФИО участника и его ученая степень', 'ФИО студента'];

function pakDirectory_(book, name) {
  return pakRows_(pakSheet_(book, name)).map(function (r) {
    return r.value;
  });
}

function pakPerson_(r) {
  return {
    personId: pakText_(r['_ID участника ПАК']),
    signature: pakText_(r['Подпись для протокола']),
    position: pakText_(r['Должность']),
    ...(r[PAK_EXPERT_TYPE] ? { expertType: pakText_(r[PAK_EXPERT_TYPE]) } : {}),
    ...(r[PAK_EXPERT_SOURCE] ? { expertWorkId: pakText_(r[PAK_EXPERT_SOURCE]) } : {}),
    name: pakText_(PAK_PERSON_NAME_COLUMNS.map((column) => r[column]).find(pakText_)),
    email: pakEmail_(r.Email || r.email),
    degree: pakText_(
      r['Ученая степень'] ||
        r['Учёная степень'] ||
        (/^(?:[кд]\.|кандидат |доктор |ph\.?d)/i.test(pakText_(r['Должность']))
          ? r['Должность']
          : '')
    ),
    ran: pakText_(r['Членство в РАН']),
    organization: pakText_(r['Организация']),
    invited: pakBool_(r['Приглашены на последний семинар']),
    voter: pakBool_(r['Может голосовать']),
    present: pakBool_(r['Присутствует на последнем семинаре'] || r['Присутствует'])
  };
}

function pakDedupe_(people, needEmail) {
  var seen = {};
  var out = [];
  people.forEach(function (p) {
    if (!p.name && !p.email) {
      return;
    }
    if (needEmail) {
      pakAssert_(
        p.name && pakValidEmail_(p.email),
        'Проверьте ФИО и email: ' + (p.name || p.email)
      );
    }
    var key = p.email || p.name.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      out.push(p);
    }
  });
  return out;
}

function pakIdColumn_(sheet, title) {
  let column = pakMap_(sheet)[title];
  if (!column) {
    column = sheet.getLastColumn() + 1;
    if (column > sheet.getMaxColumns()) sheet.insertColumnsAfter(column - 1, 1);
    sheet.getRange(1, column).setValue(title);
  }
  if (!sheet.isColumnHiddenByUser(column)) sheet.hideColumns(column);
  return column;
}

function pakEnsureParticipantIds_(sheet) {
  const title = '_ID участника ПАК';
  const column = pakIdColumn_(sheet, title);
  const seen = new Set();
  for (const row of pakRows_(sheet)) {
    if (!pakPerson_(row.value).name) {
      if (row.value[title] && !pakPerson_(row.value).email &&
          sheet.getName() === 'Состав диссертационного совета') sheet.getRange(row.row, column).clearContent();
      continue;
    }
    let id = row.value[title];
    if (!id || seen.has(id)) {
      id = pakUuid_('P');
      sheet.getRange(row.row, column).setValue(id);
    }
    seen.add(id);
  }
}

function pakPresence_(book) {
  for (const name of ['Приглашённые эксперты', 'Диссертационный совет', 'Студенты']) {
    pakEnsureParticipantIds_(pakSheet_(book, name));
  }
  return {
    experts: pakDirectory_(book, 'Приглашённые эксперты').map(pakPerson_),
    council: pakDirectory_(book, 'Диссертационный совет').map(pakPerson_),
    students: pakDirectory_(book, 'Студенты').map(pakPerson_)
  };
}

function pakPresenceFrozen_(seminar) {
  return Boolean(
    seminar.lastProtocol ||
    seminar.presenceFrozen ||
    ['DONE', 'CANCELLED'].includes(seminar.lifecycle)
  );
}

function pakSavePresence_(book, id) {
  var entity = pakEntity_(book, id);
  if (pakPresenceFrozen_(entity)) {
    return entity.presence || pakReadAttendance_(book, id) || { experts: [], council: [], students: [] };
  }
  entity.presence = pakPresence_(book);
  entity.attendanceRegistryPending = true;
  pakSaveEntity_(book, entity);
  pakSyncAttendanceRegistry_(book, entity);
  return entity.presence;
}

function pakLoadPresence_(book, e) {
  const saved = e.presence || pakReadAttendance_(book, e.id) || { experts: [], council: [], students: [] };
  [
    [
      'Приглашённые эксперты',
      'experts',
      ['Может голосовать', 'Приглашены на последний семинар', 'Присутствует на последнем семинаре']
    ],
    ['Диссертационный совет', 'council', ['Присутствует на последнем семинаре']],
    ['Студенты', 'students', ['Присутствует']]
  ].forEach(function (def) {
    var sheet = pakSheet_(book, def[0]);
    var columns = pakMap_(sheet);
    pakRows_(sheet).forEach(function (r) {
      var person = pakPerson_(r.value);
      const list = saved[def[1]] || [];
      let old = person.personId && list.find((x) => x.personId === person.personId);
      if (!old) {
        const legacy = list.filter(
          (x) =>
            !x.personId &&
            person.name && pakMatchText_(person.name) === pakMatchText_(x.name) &&
            person.email === pakEmail_(x.email)
        );
        if (legacy.length === 1) old = legacy[0];
      }
      def[2].forEach(function (n) {
        var k =
          n === 'Может голосовать'
            ? 'voter'
            : n === 'Приглашены на последний семинар'
              ? 'invited'
              : 'present';
        sheet.getRange(r.row, columns[n]).setValue(!!(old && old[k]));
      });
    });
  });
}

function pakSelectSeminar() {
  pakLock_(function () {
    var book = pakOwn_();
    pakAssert_(pakConfig_(book).role === 'SEMINAR', 'Выберите семинар в таблице руководителя научного семинара.');
    var id = pakSelected_(book, { skipFolder: true });
    var config = pakConfig_(book);
    let rosterWarning = '';
    try {
      pakSyncCouncilRoster_(book);
    } catch (error) {
      if (!error.pakRosterInvalid) throw error;
      rosterWarning = 'Выбран семинар. Состав совета не обновлён. ' + pakError_(error);
    }
    if (config.activeSeminar && config.activeSeminar !== id) {
      pakSavePresence_(book, config.activeSeminar);
    }
    let selected = pakEntity_(book, id);
    if (config.activeSeminar === id && !pakPresenceFrozen_(selected)) {
      pakSavePresence_(book, id);
      selected = pakEntity_(book, id);
    }
    const refreshedExperts = pakLoadWorkExpertsForSeminar_(book, selected);
    if (config.activeSeminar !== id || refreshedExperts) {
      if (!config.activeSeminar && !selected.presence && !pakReadAttendance_(book, id)) pakSavePresence_(book, id);
      else pakLoadPresence_(book, selected);
    }
    const defence = selected.card[PAK_HEADERS.SEMINAR.kind] === 'Защита перед экспертной комиссией';
    if (defence || book.getSheetByName(PAK_COMMISSION_VIEW)) pakSyncApprovedCommissions_(book, id);
    const caption =
      'Отметки семинара · ' +
      pakWhen_(selected.card[PAK_HEADERS.SEMINAR.date]) +
      ' · ' +
      selected.card[PAK_HEADERS.SEMINAR.title] +
      (pakPresenceFrozen_(selected) ? ' · архив' : '');
    for (const name of ['Приглашённые эксперты', 'Диссертационный совет', 'Студенты']) {
      pakSheet_(book, name).getRange(1, 1).setNote(caption);
    }
    config.activeSeminar = id;
    pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
    pakToast_(
      rosterWarning || 'Отметки приглашения и присутствия относятся к выбранному семинару: ' +
        selected.card[PAK_HEADERS.SEMINAR.title] +
        (defence ? '. Явка комиссии — на листе «' + PAK_COMMISSION_VIEW + '».' : '')
    );
  });
}

function pakUsePresence_(book, seminar) {
  var config = pakConfig_(book);
  const presence =
    config.activeSeminar === seminar.id
      ? pakSavePresence_(book, seminar.id)
      : seminar.presence || pakReadAttendance_(book, seminar.id) || { experts: [], council: [], students: [] };
  if (
    seminar.card[PAK_HEADERS.SEMINAR.kind] !== 'Защита перед экспертной комиссией' ||
    !seminar.commissionAttendance ||
    seminar.presenceFrozen
  )
    return presence;
  return Object.assign({}, presence, {
    experts: presence.experts.concat(seminar.commissionAttendance)
  });
}

const PAK_EXPERT_TYPE = 'Тип эксперта';
const PAK_EXPERT_SOURCE = '_ID работы эксперта ПАК';
function pakWorkSelectorColumn_(sheet) {
  const title = pakMap_(sheet)['Выбранная работа ПАК'];
  return title ? title + 1 : 0;
}
const PAK_EXPERT_TYPES = ['Внешний', 'Внутренний'];

function pakPrepareExpertSheet_(book) {
  const sheet = pakSheet_(book, 'Состав экспертной комиссии');
  let typeColumn = pakMap_(sheet)[PAK_EXPERT_TYPE];
  if (!typeColumn) {
    typeColumn = sheet.getLastColumn() + 1;
    if (typeColumn > sheet.getMaxColumns()) sheet.insertColumnsAfter(typeColumn - 1, 1);
    sheet.getRange(1, typeColumn).setValue(PAK_EXPERT_TYPE);
  }
  pakApplyValidation_(sheet.getRange(2, typeColumn, sheet.getMaxRows() - 1, 1),
    SpreadsheetApp.newDataValidation().requireValueInList(PAK_EXPERT_TYPES, true)
      .setAllowInvalid(false).build(), PAK_EXPERT_TYPE);
  if (!pakWorkSelectorColumn_(sheet)) {
    const labelColumn = Math.max(8, sheet.getLastColumn() + 2);
    const needed = labelColumn + 1 - sheet.getMaxColumns();
    if (needed > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), needed);
    sheet.getRange(1, labelColumn).setValue('Выбранная работа ПАК');
  }
  pakRefreshWorkSelector_(book);
  return sheet;
}

function pakWorkChoices_(book) {
  const headers = PAK_HEADERS.COUNCIL;
  const rows = pakRows_(pakMain_(book)).filter(({ value }) => value[PAK_ID] && value[headers.name] && value[headers.title]);
  const counts = new Map();
  function label(value) { return value[headers.name] + ' — ' + value[headers.title]; }
  rows.forEach(({ value }) => counts.set(label(value), (counts.get(label(value)) || 0) + 1));
  const names = new Map();
  for (const { value } of rows) {
    const name = label(value);
    const email = pakEmail_(value[headers.email]);
    const caption = counts.get(name) > 1 && email ? name + ' · ' + email : name;
    if (!names.has(caption)) names.set(caption, []);
    names.get(caption).push(value[PAK_ID]);
  }
  return new Map([...names].flatMap(([caption, ids]) =>
    ids.map((id) => [ids.length > 1 ? caption + ' · ' + id.slice(-8) : caption, id])));
}

function pakRefreshWorkSelector_(book, selectActive = false) {
  const sheet = pakSheet_(book, 'Состав экспертной комиссии');
  const selectorColumn = pakWorkSelectorColumn_(sheet);
  if (!selectorColumn) return;
  const id = pakConfig_(book).activeWork;
  const choices = pakWorkChoices_(book);
  const cell = sheet.getRange(1, selectorColumn);
  if (!choices.size) {
    cell.clearContent().clearDataValidations();
    return;
  }
  const rule = SpreadsheetApp.newDataValidation().requireValueInList([...choices.keys()], true)
    .setAllowInvalid(false).build();
  cell.setDataValidation(rule);
  const selected = [...choices].find(([,candidate]) => candidate === id);
  if (selectActive || !choices.has(pakText_(cell.getValue()))) cell.setValue(selected ? selected[0] : '');
  cell.setNote('Выберите работу. Ниже показан редактируемый список экспертов выбранной работы.');
}

function pakSelectWork() {
  pakLock_(() => {
    const book = pakOwn_();
    pakAssert_(pakConfig_(book).role === 'COUNCIL',
      'Состав комиссии выбирается в таблице диссертаций.');
    const id = pakSelected_(book, { skipFolder: true });
    const main = pakMain_(book);
    const sheet = pakShowWorkExperts_(book, id);
    if (pakWorkSelectorColumn_(sheet)) book.setActiveSheet(sheet);
    else book.setActiveSheet(main);
  });
}

function pakSelectWorkFromSheet_(book, range) {
  const id = pakWorkChoices_(book).get(pakText_(range.getValue()));
  if (!id) {
    pakRefreshWorkSelector_(book, true);
    return;
  }
  pakShowWorkExperts_(book, id);
}

function pakShowWorkExperts_(book, id) {
  const config = pakConfig_(book);
  const sheet = pakSheet_(book, 'Состав экспертной комиссии');
  if (config.activeWork) {
    if (pakExistingIds_(book)[config.activeWork]) pakSaveCommission_(book, config.activeWork);
  }
  const entity = pakEntity_(book, id);
  if (config.activeWork !== id) {
    const existing = pakDirectory_(book, 'Состав экспертной комиссии').map(pakPerson_)
      .filter((person) => person.name || person.email);
    if (!config.activeWork && existing.length && !entity.commission) {
      entity.commission = existing;
      pakSaveEntity_(book, entity);
    } else {
      if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
      }
      const columns = pakMap_(sheet);
      (entity.commission || []).forEach((person) => {
        const row = new Array(sheet.getLastColumn()).fill('');
        const fields = {
          'ФИО': person.name, 'Ученая степень': person.degree, 'Членство в РАН': person.ran,
          Email: person.email, 'Приглашены на последний семинар': !!person.invited,
          [PAK_EXPERT_TYPE]: person.expertType, '_ID участника ПАК': person.personId
        };
        for (const [name,value] of Object.entries(fields)) if (columns[name]) row[columns[name]-1] = pakCell_(value);
        pakAppendMain_(sheet, row);
      });
    }
  }
  config.activeWork = id;
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  pakRefreshWorkSelector_(book, true);
  pakToast_('Эксперты работы: ' + entity.card[PAK_HEADERS.COUNCIL.title]);
  return sheet;
}

function pakSaveCommission_(book, id) {
  var entity = pakEntity_(book, id);
  pakEnsureParticipantIds_(pakSheet_(book, 'Состав экспертной комиссии'));
  entity.commission = pakDirectory_(book, 'Состав экспертной комиссии').map(pakPerson_)
    .filter((person) => person.name || person.email);
  entity.expertRegistryPending = true;
  pakSaveEntity_(book, entity);
  pakSyncExpertRegistry_(book, entity);
}

function pakCouncilPresence_(members) {
  return {
    council: members.map((member) => ({ ...member, present: true })),
    experts: [],
    students: []
  };
}


const PAK_ROSTER_FIELDS = ['ФИО', 'Ученая степень', 'Членство в РАН', 'Email'];

function pakSyncCouncilRoster_(book) {
  const config = pakConfig_(book);
  if (!config.peerId) return;
  const owner = pakPeer_(book);
  const source = pakSheet_(owner, 'Состав диссертационного совета');
  const sheet = pakSheet_(book, 'Диссертационный совет');
  const fields = PAK_ROSTER_FIELDS;
  const sourceColumns = pakMap_(source);
  const columns = pakMap_(sheet);
  const localId = '_ID участника ПАК';
  const sourceId = '_ID совета ПАК';
  const mark = 'Присутствует на последнем семинаре';
  pakAssert_(fields.every(field => sourceColumns[field] && columns[field]) && columns[mark],
    'Проверьте заголовки справочников диссовета в обеих таблицах.');
  const members = pakRows_(source).filter(({ value }) => fields.some(field => pakText_(value[field])));
  const memberKey = (value) => JSON.stringify([pakMatchText_(value['ФИО']), pakEmail_(value.Email)]);
  const sourceKeys = new Map();
  const ids = new Set();
  for (const { row, value: member } of members) {
    const email = pakEmail_(member.Email);
    const id = member[localId];
    let problem = '';
    if (!pakText_(member['ФИО'])) problem = 'укажите ФИО';
    else if (email && !pakValidEmail_(email)) problem = 'проверьте email';
    else if (id && ids.has(id)) problem = 'повторяется служебный ID участника';
    if (problem) {
      const error = new Error('Лист «Состав диссертационного совета», строка ' + row + ' — ' + problem + '.');
      error.pakRosterInvalid = true;
      throw error;
    }
    if (id) ids.add(id);
    const key = memberKey(member);
    sourceKeys.set(key, (sourceKeys.get(key) || 0) + 1);
  }

  const rows = pakRows_(sheet);
  const byId = new Map(), legacyByMember = new Map();
  for (const row of rows) {
    if (row.value[sourceId]) byId.set(row.value[sourceId], row.value);
    else if (pakText_(row.value['ФИО'])) {
      const key = memberKey(row.value);
      legacyByMember.set(key, legacyByMember.has(key) ? null : row.value);
    }
  }

  const sourceFields = Object.keys(sourceColumns)
    .filter((name) => ![localId, sourceId, mark, PAK_COMMISSION_MARK].includes(name))
    .sort((left, right) => sourceColumns[left] - sourceColumns[right]);
  const names = sourceFields.concat([mark, localId, sourceId]);
  pakOrderCouncilColumns_(sheet, names);
  for (const [index, name] of names.entries()) {
    const hidden = name === localId || name === sourceId ||
      (name !== mark && source.isColumnHiddenByUser(sourceColumns[name]));
    const column = index + 1;
    if (hidden && !sheet.isColumnHiddenByUser(column)) sheet.hideColumns(column);
    if (!hidden && sheet.isColumnHiddenByUser(column)) sheet.showColumns(column);
  }

  const sourceRows = source.getLastRow() > 1
    ? source.getRange(2, 1, source.getLastRow() - 1, source.getLastColumn()).getValues() : [];
  const updated = members.map(({ row, value: member }) => {
    const key = memberKey(member);
    const previous = byId.get(member[localId]) || (sourceKeys.get(key) === 1 && legacyByMember.get(key)) || {};
    const fields = sourceFields.map((name) =>
      pakCell_(name === 'Email' ? pakEmail_(member.Email) : sourceRows[row - 2][sourceColumns[name] - 1]));
    return fields.concat([pakBool_(previous[mark]), previous[localId] || member[localId] || pakUuid_('P'), member[localId] || '']);
  });

  const rowCount = Math.max(rows.length ? rows[rows.length - 1].row - 1 : 0, updated.length);
  if (!rowCount) return;
  if (rowCount + 1 > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), rowCount + 1 - sheet.getMaxRows());
  const range = sheet.getRange(2, 1, rowCount, names.length);
  const values = Array.from({ length: rowCount }, (_, index) => updated[index] || new Array(names.length).fill(''));
  if (JSON.stringify(range.getValues()) !== JSON.stringify(values)) range.setValues(values);
}

function pakOrderCouncilColumns_(sheet, names) {
  const current = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(pakText_);
  for (const [index, name] of names.entries()) {
    if (current[index] === name) continue;
    const existing = current.indexOf(name, index + 1);
    if (existing >= 0) {
      sheet.moveColumns(sheet.getRange(1, existing + 1), index + 1);
      current.splice(index, 0, ...current.splice(existing, 1));
    } else {
      if (index < current.length) sheet.insertColumnsBefore(index + 1, 1);
      else if (index >= sheet.getMaxColumns()) sheet.insertColumnsAfter(index, 1);
      sheet.getRange(1, index + 1).setValue(name);
      current.splice(index, 0, name);
    }
  }
  for (let index = names.length; index < current.length; index++) {
    if (!sheet.isColumnHiddenByUser(index + 1)) sheet.hideColumns(index + 1);
  }
}

function pakLoadWorkExpertsForSeminar_(book, seminar) {
  const sheet = pakSheet_(book, 'Приглашённые эксперты');
  let columns = pakMap_(sheet);
  const defence = seminar.card[PAK_HEADERS.SEMINAR.kind] === 'Защита перед экспертной комиссией';
  const workId = defence ? '' : seminar.workId;
  if (!workId && !columns[PAK_EXPERT_SOURCE]) return false;
  const rows = pakRows_(sheet);
  for (const row of rows) {
    if (row.value[PAK_EXPERT_SOURCE]) sheet.getRange(row.row, 1, 1, sheet.getLastColumn()).clearContent();
  }
  if (!workId) return true;
  const council = pakPeer_(book);
  pakAssert_(seminar.workBookId === council.getId(), 'Семинар связан с другой таблицей работ.');
  const work = pakEntity_(council, seminar.workId);
  const separate = new Set(rows.filter(({value}) => !value[PAK_EXPERT_SOURCE]).map(({value}) => pakPersonKey_(pakPerson_(value))));
  const remembered = (seminar.presence?.experts || []).filter((person) => person.expertWorkId === workId);
  const savedIds = new Map(remembered.map((person) => [pakPersonKey_(person), person.personId]));
  const marked = remembered.filter((person) => person.invited || person.voter || person.present);
  const candidates = pakPresenceFrozen_(seminar) ? marked : [...(work.commission || []), ...marked];
  if (!candidates.length) return true;
  if (!columns[PAK_EXPERT_TYPE]) {
    const position = sheet.getLastColumn() + 1;
    if (position > sheet.getMaxColumns()) sheet.insertColumnsAfter(position - 1, 1);
    sheet.getRange(1, position).setValue(PAK_EXPERT_TYPE);
  }
  pakIdColumn_(sheet, '_ID участника ПАК');
  pakIdColumn_(sheet, PAK_EXPERT_SOURCE);
  columns = pakMap_(sheet);
  for (const p of candidates) {
    const key = pakPersonKey_(p);
    if (!p.name || !pakValidEmail_(p.email) || separate.has(key)) continue;
    separate.add(key);
    const values = new Array(sheet.getLastColumn()).fill('');
    const name = PAK_PERSON_NAME_COLUMNS.find((header) => columns[header]);
    const email = columns.Email ? 'Email' : 'email';
    const fields = { [name]: p.name, [email]: p.email, 'Ученая степень': p.degree,
      'Членство в РАН': p.ran, 'Организация': p.organization,
      'Подпись для протокола': p.signature, [PAK_EXPERT_TYPE]: p.expertType,
      [PAK_EXPERT_SOURCE]: seminar.workId, '_ID участника ПАК': savedIds.get(key) || p.personId || '' };
    for (const [key, value] of Object.entries(fields)) if (columns[key]) values[columns[key] - 1] = pakCell_(value);
    pakAppendMain_(sheet, values);
  }
  return true;
}


const PAK_COMMISSION_VIEW = 'Утверждённая экспертная комиссия';
const PAK_COMMISSION_MARK = 'Присутствует на семинаре';
const PAK_COMMISSION_WORK = '_ID работы';
const PAK_COMMISSION_DEFENCE = '_ID защиты';
const PAK_COMMISSION_VIEW_HEADERS = [
  ...PAK_ROSTER_FIELDS,
  PAK_COMMISSION_MARK, PAK_EXPERT_TYPE, PAK_COMMISSION_WORK, PAK_COMMISSION_DEFENCE
];

function pakDefenceCommission_(seminarBook, seminar) {
  pakAssert_(
    seminar.card[PAK_HEADERS.SEMINAR.kind] === 'Защита перед экспертной комиссией' &&
      seminar.workId && seminar.workBookId,
    'Выберите защиту, запрошенную из строки работы в таблице секретаря диссертационного совета.'
  );
  const council = pakPeer_(seminarBook);
  pakAssert_(council.getId() === seminar.workBookId, 'Защита связана с другой таблицей работ.');
  const work = pakEntity_(council, seminar.workId);
  const members = pakRequireVotingEmails_(work.approvedCommission?.members || [], 'экспертной комиссии');
  pakAssert_(members.length, 'Для этой работы нет утверждённой комиссии. Проверьте флажок решения и оформите протокол формирования комиссии.');
  return members;
}

function pakCommissionView_(book) {
  let sheet = book.getSheetByName(PAK_COMMISSION_VIEW);
  if (!sheet) {
    sheet = book.getSheetByName(PAK_COMMISSION_VIEW.slice(0, 31));
    if (sheet) sheet.setName(PAK_COMMISSION_VIEW);
  }
  if (!sheet) {
    sheet = book.insertSheet(PAK_COMMISSION_VIEW);
    sheet.appendRow(PAK_COMMISSION_VIEW_HEADERS);
    sheet.setFrozenRows(1);
    sheet.hideColumns(7, 2);
    pakApplyColumns_(sheet, [PAK_COMMISSION_MARK]);
  }
  return sheet;
}

function pakTransferApprovedCommissions_(book, approvals, sourceId) {
  const previous = new Map(pakJobs_(book, 'APPROVED_COMMISSION')
    .map((record) => [record.entityId, record]));
  for (const { data: work } of approvals) {
    const existing = previous.get(work.id);
    const key = 'APPROVED_COMMISSION:' + work.id;
    const approved = work.approvedCommission;
    const data = { sourceId, protocolId: approved.protocolId, members: approved.members };
    if (approved.approvedAt) data.approvedAt = approved.approvedAt;
    if (existing?.state !== 'READY' || JSON.stringify(existing.data) !== JSON.stringify(data)) {
      pakPut_(book, key, 'APPROVED_COMMISSION', work.id, 'READY', data);
    }
    previous.delete(work.id);
  }
  for (const record of previous.values()) {
    if (record.state === 'READY') {
      pakPut_(book, record.id, record.kind, record.entityId, 'REMOVED', { sourceId: record.data.sourceId });
    }
  }
}

function pakSyncApprovedCommissions_(book, activeId) {
  const sheet = pakCommissionView_(book);
  const config = pakConfig_(book);
  if (!config.peerId) return;
  const council = pakPeer_(book);
  const workRows = new Map(pakRows_(pakMain_(council)).map(({ value }) => [value[PAK_ID], value]));
  const approvals = pakJobs_(council, 'ENTITY')
    .filter(({ data }) => workRows.has(data.id) && data.approvedCommission?.members?.length)
    .sort((left, right) => String(left.data.approvedCommission.approvedAt || left.updated)
      .localeCompare(String(right.data.approvedCommission.approvedAt || right.updated)));
  pakTransferApprovedCommissions_(book, approvals, council.getId());
  const approvedByWork = new Map(approvals.map(({ data }) => [data.id, data.approvedCommission.members]));
  const oldRows = pakRows_(sheet);

  const linked = new Map(pakJobs_(book, 'ENTITY').map(({ entityId, data }) => [entityId, data]));
  pakSaveCommissionViewMarks_(book, oldRows, linked, approvedByWork);

  const seminarId = activeId === undefined ? config.activeSeminar : activeId;
  const active = seminarId && linked.has(seminarId) && pakExistingIds_(book)[seminarId]
    ? pakEntity_(book, seminarId) : null;
  const sh = PAK_HEADERS.SEMINAR;
  const wh = PAK_HEADERS.COUNCIL;
  const defence = active && active.card[sh.kind] === 'Защита перед экспертной комиссией'
    && active.lifecycle !== 'CANCELLED' ? active : null;
  const workId = defence ? defence.workId : approvals[approvals.length - 1]?.data.id;
  const card = workRows.get(workId);
  const members = approvedByWork.get(workId) || [];
  const attended = new Set((defence?.commissionAttendance || []).map(pakPersonKey_));
  const next = members.map((person) => [
    pakCell_(person.name), pakCell_(person.degree || ''), pakCell_(person.ran || ''), person.email,
    attended.has(pakPersonKey_(person)), pakCell_(person.expertType), workId, defence?.id || ''
  ]);
  pakWriteCommissionView_(sheet, next);
  const date = defence && defence.card[sh.date];
  const context = card ? [card[wh.name], card[wh.title], date ? pakWhen_(date) : ''].filter(Boolean).join(' · ') : '';
  const instruction = defence
    ? (pakPresenceFrozen_(defence) ? 'Явка по этой защите зафиксирована.'
      : members.length ? 'Флажки относятся к выбранной защите.' : 'Состав комиссии для этой работы ещё не утверждён.')
    : 'Выберите строку защиты через ПАК → Выбрать семинар для отметок.';
  const note = [context, instruction].filter(Boolean).join('\n');
  const header = sheet.getRange(1, 5);
  if (header.getNotes()[0][0] !== note) header.setNote(note);
}

function pakSaveCommissionViewMarks_(book, oldRows, linked, approvedByWork) {
  const eventIds = new Set(oldRows.map(({ value }) => value[PAK_COMMISSION_DEFENCE]).filter(Boolean));
  for (const id of eventIds) {
    const event = linked.get(id);
    if (!event || pakPresenceFrozen_(event)) continue;
    const members = approvedByWork.get(event.workId);
    if (!members) continue;
    const attendance = pakCommissionAttendanceFromRows_(oldRows, event, members);
    if (JSON.stringify(event.commissionAttendance || []) !== JSON.stringify(attendance)) {
      pakSaveCommissionAttendance_(book, event, attendance);
    }
  }
}

function pakWriteCommissionView_(sheet, next) {
  const length = Math.max(sheet.getLastRow() - 1, 0);
  const layout = sheet.getRange(1, 1, 1, PAK_COMMISSION_VIEW_HEADERS.length).getValues()[0];
  const legacy = layout[0] === 'Соискатель' && layout[3] === 'ФИО эксперта';
  if (legacy || JSON.stringify(layout) !== JSON.stringify(PAK_COMMISSION_VIEW_HEADERS)) {
    pakAssert_(legacy || layout.slice(0, 5).every((header, index) => header === PAK_COMMISSION_VIEW_HEADERS[index]),
      'Проверьте заголовки листа «Утверждённая экспертная комиссия».');
    if (legacy) {
      sheet.getRange(1, 1, length + 1, 10).clearContent();
      sheet.hideColumns(7, 4);
    } else {
      sheet.hideColumns(7, 2);
    }
    sheet.showColumns(6);
    sheet.getRange(1, 1, 1, PAK_COMMISSION_VIEW_HEADERS.length).setValues([PAK_COMMISSION_VIEW_HEADERS]);
    pakApplyColumns_(sheet, [PAK_COMMISSION_MARK]);
  }

  const maxRows = sheet.getMaxRows();
  if (next.length + 1 > maxRows) {
    sheet.insertRowsAfter(maxRows, next.length + 1 - maxRows);
    pakApplyColumns_(sheet, [PAK_COMMISSION_MARK]);
  }
  const width = PAK_COMMISSION_VIEW_HEADERS.length;
  const rowCount = Math.max(length, next.length);
  if (rowCount) {
    const range = sheet.getRange(2, 1, rowCount, width);
    const previous = range.getValues();
    const rows = Array.from({ length: rowCount }, (_, index) => next[index] || new Array(width).fill(''));
    if (JSON.stringify(rows) !== JSON.stringify(previous)) range.setValues(rows);
  }
}

function pakCommissionAttendanceFromRows_(rows, seminar, members) {
  const related = rows.filter(({ value }) =>
    value[PAK_COMMISSION_WORK] === seminar.workId && value[PAK_COMMISSION_DEFENCE] === seminar.id);
  if (!related.length) {
    return (seminar.commissionAttendance || []).filter((person) =>
      members.some((member) => pakPersonKey_(member) === pakPersonKey_(person)));
  }
  const marked = new Set(related.filter(({ value }) =>
    pakBool_(value[PAK_COMMISSION_MARK] ?? value['Присутствует']))
    .map(({ value }) => pakPersonKey_({name: value['ФИО'] || value['ФИО эксперта'], email: value.Email})));
  return members.filter((member) => marked.has(pakPersonKey_(member))).map((member) => ({ ...member, present: true }));
}

function pakReadApprovedCommissionAttendance_(book, seminar, members) {
  const sheet = book.getSheetByName(PAK_COMMISSION_VIEW);
  if (!sheet || pakPresenceFrozen_(seminar)) return seminar.commissionAttendance || [];
  return pakCommissionAttendanceFromRows_(pakRows_(sheet), seminar, members);
}


function pakSaveCommissionAttendance_(book, seminar, attendance) {
  seminar.commissionAttendance = attendance;
  seminar.attendanceRegistryPending = true;
  pakSaveEntity_(book, seminar);
  pakSyncAttendanceRegistry_(book, seminar);
}

function pakEditApprovedCommission_(book, range) {
  const sheet = range.getSheet();
  const edited = sheet.getRange(1, range.getColumn(), 1, range.getNumColumns()).getValues()[0];
  if (!edited.includes(PAK_COMMISSION_MARK)) return;
  const ids = new Set();
  for (let row = range.getRow(); row < range.getRow() + range.getNumRows(); row++) {
    const value = pakRead_(sheet, row);
    if (value[PAK_COMMISSION_DEFENCE]) ids.add(value[PAK_COMMISSION_DEFENCE]);
    else if (value[PAK_COMMISSION_WORK]) {
      sheet.getRange(row, 5).setValue(false);
      book.toast('Выберите нужную защиту через ПАК → Выбрать семинар для отметок.', 'ПАК', 8);
    }
  }
  if (!ids.size) return;
  for (const id of ids) {
    const seminar = pakEntity_(book, id);
    if (pakPresenceFrozen_(seminar) || seminar.lifecycle === 'CANCELLED') {
      pakSyncApprovedCommissions_(book);
      book.toast('Явка уже зафиксирована или защита отменена.', 'ПАК', 8);
      continue;
    }
    const members = pakDefenceCommission_(book, seminar);
    pakSaveCommissionAttendance_(book, seminar, pakReadApprovedCommissionAttendance_(book, seminar, members));
    pakAudit_(book, id, 'COMMISSION_ATTENDANCE', { emails: seminar.commissionAttendance.map((item) => item.email) });
  }
}
