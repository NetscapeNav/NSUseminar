const PAK_INTERNAL_SHEETS = {
  'Исходящие': ['ID', 'Тип', 'ID записи', 'Данные', 'Создано'],
  'Люди': ['ID', 'ФИО', 'Подпись для протокола', 'Ученая степень', 'Организация', 'Должность', 'Email'],
  'Посещаемость': [
    'ID мероприятия', 'ID человека', 'Роль', 'ФИО', 'Email', 'Ученая степень', 'Подпись для протокола',
    'Членство в РАН', 'Присутствовал', 'Мог голосовать', 'Приглашён'
  ],
  'Эксперты работы': ['ID работы', 'ID человека', 'Роль', 'Дата назначения'],
  'Решения': [
    'ID работы', 'Этап', 'Номер тура', 'Способ', 'Допущено', 'Проголосовало',
    'За', 'Против', 'Воздержались', 'Итог', 'Ссылка на протокол', 'ID решения', 'ID мероприятия'
  ]
};

function pakPrepareServiceSheets_(book) {
  for (const name of Object.keys(PAK_INTERNAL_SHEETS)) pakServiceSheet_(book, name).hideSheet();
}

function pakServiceSheet_(book, name) {
  const headers = PAK_INTERNAL_SHEETS[name];
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.hideSheet();
    return sheet;
  }
  const last = sheet.getLastColumn();
  const columns = last ? pakMap_(sheet) : {};
  const missing = headers.filter((header) => !columns[header]);
  if (missing.length) {
    const max = sheet.getMaxColumns();
    if (last + missing.length > max) sheet.insertColumnsAfter(max, last + missing.length - max);
    sheet.getRange(1, last + 1, 1, missing.length).setValues([missing]);
  }
  return sheet;
}

function pakReplaceFactRows_(sheet, matches, replacements) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rows = pakRows_(sheet);
  const former = rows.filter(({ value }) => matches(value));
  const encode = (value) => headers.map((header) => pakCell_(value[header] ?? ''));
  const next = former.map(({ value }, index) => replacements[index] ? encode({
    ...value, ...replacements[index]
  }) : encode({}));
  const added = replacements.slice(former.length).map(encode);
  for (let index = 0; index < former.length; index++) {
    if (JSON.stringify(encode(former[index].value)) !== JSON.stringify(next[index])) {
      sheet.getRange(former[index].row, 1, 1, headers.length).setValues([next[index]]);
    }
  }
  if (added.length) {
    const start = sheet.getLastRow() + 1;
    const max = sheet.getMaxRows();
    if (start + added.length - 1 > max) sheet.insertRowsAfter(max, start + added.length - 1 - max);
    sheet.getRange(start, 1, added.length, headers.length).setValues(added);
  }
}

function pakPersonKey_(person) {
  return JSON.stringify([pakMatchText_(person.name), pakEmail_(person.email)]);
}

function pakRememberPeople_(book, people) {
  const sheet = pakServiceSheet_(book, 'Люди');
  const ids = new Map(), identities = new Map();
  for (const { value } of pakRows_(sheet)) {
    if (!value.ID) continue;
    ids.set(value.ID, value);
    identities.set(pakPersonKey_({name: value['ФИО'], email: value.Email}), value);
  }

  const modified = new Map();
  const resolvedIds = people.map((person) => {
    const key = pakPersonKey_(person);
    let known = ids.get(person.personId) || identities.get(key);
    const id = known?.ID || person.personId || pakUuid_('P');
    const proposed = {
      ID: id, 'ФИО': person.name, Email: pakEmail_(person.email),
      'Подпись для протокола': person.signature,
      'Ученая степень': person.degree,
      'Организация': person.organization, 'Должность': person.position
    };
    const merged = { ...known, ID: id };
    for (const [field, value] of Object.entries(proposed)) {
      if (!merged[field] && value) merged[field] = value;
    }
    if (!known || JSON.stringify(known) !== JSON.stringify(merged)) modified.set(id, merged);
    ids.set(id, merged);
    identities.set(key, merged);
    return id;
  });
  const columns = pakMap_(sheet);
  const width = sheet.getLastColumn();
  const encode = (person) => {
    const cells = new Array(width).fill('');
    for (const [column, pos] of Object.entries(columns)) cells[pos - 1] = pakCell_(person[column] ?? '');
    return cells;
  };
  if (modified.size) {
    for (const { row, value } of pakRows_(sheet)) {
      const updated = modified.get(value.ID);
      if (!updated) continue;
      sheet.getRange(row, 1, 1, width).setValues([encode(updated)]);
      modified.delete(value.ID);
    }
    for (const person of modified.values()) sheet.appendRow(encode(person));
  }
  return resolvedIds;
}

function pakSyncPeople_(book) {
  const people = ['Приглашённые эксперты', 'Диссертационный совет', 'Студенты',
    'Состав диссертационного совета', 'Состав экспертной комиссии']
    .map((name) => book.getSheetByName(name))
    .filter(Boolean)
    .flatMap((sheet) => pakRows_(sheet).map(({ value }) => pakPerson_(value)));
  if (pakConfig_(book).role === 'COUNCIL') {
    for (const { value } of pakRows_(pakMain_(book))) {
      if (value[PAK_ID]) people.push(pakIdentity_(book, value));
    }
  }
  pakRememberPeople_(book, people.filter((person) => person.name || person.email));
}

function pakReadAttendance_(book, id) {
  const sheet = book.getSheetByName('Посещаемость');
  if (!sheet) return null;
  const rows = pakRows_(sheet).filter(({ value }) => value['ID мероприятия'] === id);
  if (!rows.length) return null;
  const grouped = { experts: [], council: [], students: [], commission: [] };
  const roles = {
    'эксперт': 'experts', 'член совета': 'council', 'студент': 'students', 'член комиссии': 'commission'
  };
  for (const { value } of rows) {
    const group = roles[value['Роль']];
    if (!group) continue;
    grouped[group].push({
      ...pakPerson_(value), personId: value['ID человека'],
      present: pakBool_(value['Присутствовал']), voter: pakBool_(value['Мог голосовать']),
      invited: pakBool_(value['Приглашён'])
    });
  }
  return grouped;
}

function pakWriteAttendance_(book, id, presence) {
  const groups = [
    ['experts', 'эксперт'], ['council', 'член совета'], ['students', 'студент'], ['commission', 'член комиссии']
  ];
  const members = groups.flatMap(([group, role]) =>
    (presence[group] || []).filter((person) => person.name || person.email).map((person) => ({person, role}))
  );
  const ids = pakRememberPeople_(book, members.map(({ person }) => person));
  const rows = members.map(({ person, role }, index) => ({
    'ID мероприятия': id, 'ID человека': ids[index], 'Роль': role, 'ФИО': person.name,
    Email: person.email, 'Ученая степень': person.degree, 'Подпись для протокола': person.signature,
    'Членство в РАН': person.ran, 'Присутствовал': Boolean(person.present),
    'Мог голосовать': Boolean(person.voter), 'Приглашён': Boolean(person.invited)
  }));
  pakReplaceFactRows_(pakServiceSheet_(book, 'Посещаемость'), (row) => row['ID мероприятия'] === id, rows);
}

function pakWriteExperts_(book, workId, people) {
  const sheet = pakServiceSheet_(book, 'Эксперты работы');
  const previous = new Map(pakRows_(sheet)
    .filter(({ value }) => value['ID работы'] === workId)
    .map(({ value }) => [value['ID человека'], value['Дата назначения']]));
  const council = new Set(pakDirectory_(book, 'Состав диссертационного совета')
    .map((row) => pakPersonKey_(pakPerson_(row))));
  const ids = pakRememberPeople_(book, people);
  const today = Utilities.formatDate(new Date(), 'Asia/Novosibirsk', 'dd.MM.yyyy');
  const rows = people.map((person, index) => ({
    'ID работы': workId, 'ID человека': ids[index],
    'Роль': person.expertType ? person.expertType.toLowerCase() : council.has(pakPersonKey_(person)) ? 'внутренний' : 'внешний',
    'Дата назначения': previous.get(ids[index]) || previous.get(person.email) || today
  }));
  pakReplaceFactRows_(sheet, (row) => row['ID работы'] === workId, rows);
}

function pakDocumentDecision_(book, entityId, doc) {
  const entity = pakGet_(book, 'E:' + entityId)?.data;
  const context = doc.context || {};
  const values = doc.values || {};
  const votes = [values.yes, values.no, values.abstain];
  const hasCounts = votes.some((value) => value !== '' && value != null);
  const council = pakConfig_(book).role === 'COUNCIL';
  return {
    'ID решения': doc.docId, 'ID работы': council ? entityId : entity?.workId || '',
    'ID мероприятия': council ? '' : entityId,
    'Этап': context.stageLabel || values.title || '', 'Номер тура': context.round || '',
    'Способ': context.votingMethod ||
      (String(values.voting || '').includes('ADoodle') ? 'ADoodle' : hasCounts ? 'открытое' : ''),
    'Допущено': context.admitted ?? '',
    'Проголосовало': hasCounts ? votes.reduce((sum, value) => sum + Number(value || 0), 0) : '',
    'За': values.yes ?? '', 'Против': values.no ?? '', 'Воздержались': values.abstain ?? '',
    'Итог': values.decision || '', 'Ссылка на протокол': doc.url
  };
}

function pakSaveDecision_(book, fields) {
  if (!fields['ID решения'] || !fields['Ссылка на протокол']) return;
  const sheet = pakServiceSheet_(book, 'Решения');
  pakReplaceFactRows_(sheet, (row) =>
    row['ID решения'] === fields['ID решения'] ||
    (!row['ID решения'] && row['Ссылка на протокол'] === fields['Ссылка на протокол']), [fields]);
}

function pakBackfillFacts_(book) {
  const config = pakConfig_(book);
  if (config.registryVersion === 1) return;
  pakSyncPeople_(book);
  for (const { data: entity } of pakJobs_(book, 'ENTITY')) {
    if (entity.presence && !pakReadAttendance_(book, entity.id)) {
      pakWriteAttendance_(book, entity.id, { ...entity.presence, commission: entity.commissionAttendance });
    }
    if (config.role === 'COUNCIL' && entity.commission?.length) {
      pakWriteExperts_(book, entity.id, entity.commission);
    }
  }
  for (const job of pakJobs_(book, 'DOCUMENT')) {
    if (job.state === 'DONE') pakSaveDecision_(book, pakDocumentDecision_(book, job.entityId, job.data));
  }
  config.registryVersion = 1;
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
}

function pakSyncAttendanceRegistry_(book, entity) {
  try {
    const presence = entity.presence || pakReadAttendance_(book, entity.id) || {};
    const commission = entity.commissionAttendance || presence.commission || [];
    pakWriteAttendance_(book, entity.id, { ...presence, commission });
    delete entity.attendanceRegistryPending;
    pakSaveEntity_(book, entity);
  } catch (error) {
    console.warn('Посещаемость: ' + pakError_(error));
  }
}

function pakSyncExpertRegistry_(book, entity) {
  try {
    pakWriteExperts_(book, entity.id, entity.commission);
    delete entity.expertRegistryPending;
    pakSaveEntity_(book, entity);
  } catch (error) {
    console.warn('Эксперты работы: ' + pakError_(error));
  }
}

function pakRetryRegistryWrites_(book) {
  const pending = pakJobs_(book, 'ENTITY').filter(({ data }) =>
    data.attendanceRegistryPending || data.expertRegistryPending).slice(0, 10);
  for (const { data } of pending) {
    if (data.attendanceRegistryPending) pakSyncAttendanceRegistry_(book, data);
    if (data.expertRegistryPending) pakSyncExpertRegistry_(book, data);
  }
}
