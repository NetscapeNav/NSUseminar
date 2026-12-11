const PAK_SEMINAR_DAY = 'Дата семинара';
const PAK_GROUP_HEADERS = {
  SEMINAR: {
    'Заявка': ['name', 'email', 'title', 'annotation', 'supervisors', 'organization'],
    'Расписание': ['kind', 'desired', 'approval', 'day', 'date', 'room', 'meeting'],
    'Рассылка': ['send', 'status'],
    'Материалы': ['materials', 'folder'],
    'Голосование': ['start', 'voteStatus', 'yes', 'no', 'abstain'],
    'Документы': ['protocol', 'protocolUrl', 'video']
  },
  COUNCIL: {
    'Работа': ['name', 'email', 'title', 'annotation', 'organization', 'supervisors', 'materials', 'links'],
    'Итог работы': ['status'],
    'Предзащита': ['desiredPre', 'proposedPre', 'approvePre', 'preProtocol'],
    'Экспертная комиссия': ['commissionYes', 'commissionNo', 'commissionAbstain', 'commissionDecision', 'commissionProtocol'],
    'Защита': ['desiredDef', 'proposedDef', 'approveDef', 'defProtocol']
  }
};

const pakMainHeaderRows_ = new Map();

function pakHeaderRow_(sheet, refresh = false) {
  const name = sheet.getName();
  const headers = Object.values(PAK_HEADERS).find((candidate) => candidate.sheet === name);
  if (!headers) return 1;
  const key = sheet.getParent().getId() + ':' + name;
  if (refresh || !pakMainHeaderRows_.has(key)) {
    const width = Math.max(sheet.getLastColumn(), 1);
    const rows = Math.min(sheet.getMaxRows(), 2);
    const [first, second = []] = sheet.getRange(1, 1, rows, width).getValues().map((row) => row.map(pakText_));
    const grouped = !first.includes(headers.name) && second.includes(headers.name) && second.includes(headers.title);
    pakMainHeaderRows_.set(key, grouped ? 2 : 1);
  }
  return pakMainHeaderRows_.get(key);
}

function pakFirstDataRow_(sheet) {
  return pakHeaderRow_(sheet) + 1;
}

function pakPrepareTableLayout_(book) {
  const role = pakConfig_(book).role;
  const sheet = pakMain_(book);
  if (pakHeaderRow_(sheet) === 1) {
    if (pakJobs_(book, 'VOTE').some(({ state }) => !['DONE', 'CANCELLED'].includes(state))) {
      return ['Оформление основной таблицы будет доступно после завершения голосований. Затем запустите pakSetup.'];
    }
    sheet.insertRowBefore(1);
    pakMainHeaderRows_.set(book.getId() + ':' + sheet.getName(), 2);
  }

  const warnings = [];
  if (role === 'SEMINAR') {
    pakPrepareSeminarDayColumn_(book, sheet, warnings);
    const commission = pakCommissionView_(book);
    const columns = pakMap_(commission);
    for (const name of [PAK_COMMISSION_WORK, PAK_COMMISSION_DEFENCE]) {
      if (columns[name] && !commission.isColumnHiddenByUser(columns[name])) commission.hideColumns(columns[name]);
    }
    try {
      pakInstallAnnouncementTemplates_(book);
    } catch (error) {
      warnings.push('Шаблоны рассылки: ' + pakError_(error) +
        '. Откройте «ПАК → Шаблоны → Открыть шаблоны рассылки».');
    }
  } else {
    const headers = PAK_HEADERS.COUNCIL;
    pakFormatDateColumns_(book, sheet,
      [headers.desiredPre, headers.proposedPre, headers.desiredDef, headers.proposedDef], warnings);
    pakPrepareExpertSheet_(book);
    pakAddLavrentiev_(book);
  }
  pakStyleMainSheet_(sheet, role);
  for (const tab of book.getSheets()) {
    if (/^Ответы на форму(?: \(\d+\))?$/.test(tab.getName()) ||
        ['_ПАК_Голосования_', '_ПАК_Семинары_v2_'].includes(tab.getName())) {
      tab.hideSheet();
    }
  }
  return warnings;
}

function pakStyleMainSheet_(sheet, role) {
  const row = pakHeaderRow_(sheet);
  const columns = pakMap_(sheet);
  const width = sheet.getLastColumn();
  const customGroups = sheet.getRange(1, 1, 1, width).getValues()[0].some(pakText_);
  const headers = sheet.getRange(row, 1, 1, width);
  if (!customGroups) {
    pakWriteGroupHeaders_(sheet, role);
    headers.setBackground(role === 'SEMINAR' ? '#245749' : '#514067').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setRowHeight(1, 29);
    const fields = PAK_HEADERS[role];
    for (const name of [fields.name, fields.title, fields.annotation]) {
      sheet.setColumnWidth(columns[name], name === fields.annotation ? 310 : 220);
    }
    if (columns[PAK_SEMINAR_DAY]) sheet.setColumnWidth(columns[PAK_SEMINAR_DAY], 125);
  }
  headers.setWrap(true).setVerticalAlignment('middle');
  if (sheet.getRowHeight(row) < 56) sheet.setRowHeight(row, 56);
  sheet.setFrozenRows(Math.max(row, sheet.getFrozenRows()));
  if (columns[PAK_ID] && !sheet.isColumnHiddenByUser(columns[PAK_ID])) sheet.hideColumns(columns[PAK_ID]);
}

function pakPrepareSeminarDayColumn_(book, sheet, warnings) {
  const headers = PAK_HEADERS.SEMINAR;
  let columns = pakMap_(sheet);
  const created = !columns[PAK_SEMINAR_DAY];
  if (created) {
    const position = columns[headers.date];
    sheet.insertColumnsBefore(position, 1);
    sheet.getRange(pakHeaderRow_(sheet), position).setValue(PAK_SEMINAR_DAY);
    columns = pakMap_(sheet);
  }
  const first = pakFirstDataRow_(sheet);
  const numberOfRows = sheet.getLastRow() - first + 1;
  if (created && numberOfRows > 0) {
    const range = sheet.getRange(first, columns[PAK_SEMINAR_DAY], numberOfRows, 1);
    const days = range.getValues();
    const times = sheet.getRange(first, columns[headers.date], numberOfRows, 1).getValues();
    let changed = false;
    days.forEach((value, index) => {
      if (value[0] || !times[index][0]) return;
      try {
        value[0] = new Date(pakDayTimestamp_(times[index][0]));
        changed = true;
      } catch (error) {
        warnings.push('Строка ' + (index + first) + ' — проверьте дату прежнего семинара.');
      }
    });
    if (changed) range.setValues(days);
  }
  pakFormatDateColumns_(book, sheet, [headers.desired, PAK_SEMINAR_DAY], warnings);
  [headers.date, headers.room, headers.meeting].forEach((name) => sheet.hideColumns(columns[name]));
}

function pakFormatDateColumns_(book, sheet, names, warnings) {
  const columns = pakMap_(sheet);
  const targets = names.map((name) => columns[name]).filter(Boolean);
  if (typeof Sheets !== 'undefined') {
    try {
      SpreadsheetApp.flush();
      pakSetNativeDateColumnTypes_(book, sheet, targets);
    } catch (error) {
      warnings.push('Для указанных столбцов проверьте тип «Дата» через меню заголовка.');
      console.warn('Типы столбцов: ' + pakError_(error));
    }
  }
  const first = pakFirstDataRow_(sheet);
  for (const name of names) {
    if (!columns[name]) continue;
    try {
      sheet.getRange(first, columns[name], sheet.getMaxRows() - first + 1).setNumberFormat('dd.MM.yyyy');
      SpreadsheetApp.flush();
    } catch (error) {
      warnings.push('«' + name + '» — проверьте тип «Дата» в меню столбца.');
    }
  }
}

function pakSetNativeDateColumnTypes_(book, sheet, targets) {
  const sheetId = sheet.getSheetId();
  const data = Sheets.Spreadsheets.get(book.getId(), {
    fields: 'sheets(properties(sheetId),tables(tableId,range,columnProperties))'
  });
  const tabs = data.sheets.find((entry) => entry.properties.sheetId === sheetId)?.tables || [];
  const requests = [];
  const header = pakHeaderRow_(sheet) - 1;
  for (const table of tabs) {
    if ((table.range.startRowIndex || 0) !== header) continue;
    const start = table.range.startColumnIndex || 0;
    const end = table.range.endColumnIndex;
    const indices = targets.map((column) => column - 1).filter((index) => index >= start && index < end);
    if (!indices.length) continue;
    const properties = new Map((table.columnProperties || []).map((column) => [column.columnIndex || 0, column]));
    let changed = false;
    for (const index of indices) {
      const columnIndex = index - start;
      const column = properties.get(columnIndex);
      if (column?.columnType === 'DATE') continue;
      properties.set(columnIndex, { columnIndex, columnType: 'DATE',
        columnName: sheet.getRange(header + 1, index + 1).getValue() });
      changed = true;
    }
    if (!changed) continue;
    requests.push({ updateTable: {
      table: { tableId: table.tableId, columnProperties: [...properties.values()]
        .sort((left, right) => left.columnIndex - right.columnIndex) },
      fields: 'columnProperties'
    } });
  }
  if (requests.length) Sheets.Spreadsheets.batchUpdate({ requests }, book.getId());
}

function pakWriteGroupHeaders_(sheet, role) {
  const headerRow = pakHeaderRow_(sheet);
  const columns = pakMap_(sheet);
  const headers = { ...PAK_HEADERS[role], day: PAK_SEMINAR_DAY };
  const labels = new Map();
  for (const [label, fields] of Object.entries(PAK_GROUP_HEADERS[role])) {
    fields.forEach((field) => labels.set(headers[field], label));
  }
  if (role === 'COUNCIL') {
    const titles = { ACCEPTANCE: 'Рассмотрение', APPROVAL: 'Итоги предзащиты', DEGREE: 'Присуждение степени' };
    for (const [key, stage] of Object.entries(PAK_VOTES)) {
      [stage.start, stage.status, stage.protocol].forEach((name) => labels.set(name, titles[key]));
    }
  }
  const width = sheet.getLastColumn();
  const range = sheet.getRange(headerRow - 1, 1, 1, width);
  range.breakApart().clearContent();
  const namesByColumn = new Map(Object.entries(columns).map(([name, column]) => [column, name]));
  const frozen = sheet.getFrozenColumns();
  let start = 1;
  while (start <= width) {
    const label = labels.get(namesByColumn.get(start));
    let end = start;
    if (label) {
      while (end < width && end !== frozen && labels.get(namesByColumn.get(end + 1)) === label) end++;
      const part = sheet.getRange(headerRow - 1, start, 1, end - start + 1);
      if (end > start) part.merge();
      sheet.getRange(headerRow - 1, start).setValue(label);
      part.setFontWeight('bold').setBackground('#e4edf6').setHorizontalAlignment('center');
    }
    start = end + 1;
  }
}

function pakAddLavrentiev_(book) {
  const migration = 'MIGRATION:LAVRENTIEV_ROSTER';
  if (pakGet_(book, migration)) return;
  const sheet = pakSheet_(book, 'Состав диссертационного совета');
  const name = 'Лаврентьев Михаил Михайлович';
  const email = 'lavrentiev@iae.nsk.su';
  const found = pakRows_(sheet).some(({ value }) =>
    pakMatchText_(value['ФИО']) === pakMatchText_(name) || pakEmail_(value.Email) === email);
  if (!found) {
    const columns = pakMap_(sheet);
    const values = new Array(sheet.getLastColumn()).fill('');
    const person = { 'ФИО': name, 'Ученая степень': 'д.ф.-м.н.', 'Членство в РАН': 'член-корреспондент РАН', Email: email };
    for (const [key, value] of Object.entries(person)) if (columns[key]) values[columns[key] - 1] = value;
    pakAppendMain_(sheet, values);
    pakEnsureParticipantIds_(sheet);
  }
  pakPut_(book, migration, 'MIGRATION', '', 'DONE', {});
}
