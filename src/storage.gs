function pakAssert_(ok, message) {
  if (!ok) {
    throw new Error(message);
  }
}

function pakText_(value) {
  return String(value == null ? '' : value).trim();
}

function pakEmail_(value) {
  return pakText_(value).toLowerCase();
}

function pakBool_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE';
}

function pakNow_() {
  return new Date().toISOString();
}

function pakUuid_(prefix) {
  return prefix + '-' + Utilities.getUuid();
}

function pakValidEmail_(value) {
  return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(value);
}

function pakCell_(value) {
  return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value;
}

function pakError_(error) {
  var s = pakText_((error && error.message) || error);
  var t = PropertiesService.getScriptProperties().getProperty('PAK_TELEGRAM_TOKEN');
  return (t ? s.split(t).join('[TOKEN]') : s).substring(0, 800);
}

function pakJson_(v) {
  var s = JSON.stringify(v);
  pakAssert_(
    s.length < 44000,
    'Слишком большой объём сведений для одной записи. Сократите текст или состав.'
  );
  return s;
}

var PAK_AFTER_COMMIT = null;

function pakWithAcquiredLock_(lock, fn) {
  const after = [];
  PAK_AFTER_COMMIT = after;
  let result;
  try {
    result = fn();
  } finally {
    PAK_AFTER_COMMIT = null;
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
  after.forEach((action) => action());
  return result;
}

function pakLock_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(30000)) {
    const error = new Error(
      'Таблица занята другой операцией. Повторите команду после её завершения.'
    );
    error.pakLockBusy = true;
    throw error;
  }
  return pakWithAcquiredLock_(l, fn);
}

function pakExtractId_(v) {
  var s = pakText_(v);
  var m = s.match(/\/(?:d|folders)\/([\w-]+)/) || s.match(/[?&]id=([\w-]+)/);
  if (m) {
    return m[1];
  }
  pakAssert_(/^[\w-]+$/.test(s), 'Нужна ссылка или ID файла Google.');
  return s;
}

function pakToast_(m) {
  pakBook_().toast(m, 'ПАК', 10);
}



function pakSheet_(book, name) {
  var s = book.getSheetByName(name);
  pakAssert_(s, 'Нет листа «' + name + '».');
  return s;
}

function pakMap_(sheet) {
  const width = sheet.getLastColumn();
  const header = pakHeaderRow_(sheet);
  let values = sheet.getRange(header, 1, 1, width).getValues()[0];
  const main = Object.values(PAK_HEADERS).find(({ sheet: name }) => name === sheet.getName());
  if (main && !values.some((value) => pakText_(value) === main.name)) {
    const current = pakHeaderRow_(sheet, true);
    if (current !== header) values = sheet.getRange(current, 1, 1, width).getValues()[0];
  }
  var m = {};
  values.forEach(function (h, i) {
    h = pakText_(h);
    if (h) {
      pakAssert_(!m[h], 'Повтор заголовка «' + h + '».');
      m[h] = i + 1;
    }
  });
  return m;
}

function pakMain_(book) {
  return pakSheet_(book, PAK_HEADERS[pakConfig_(book).role].sheet);
}

function pakRead_(sheet, row) {
  var columns = pakMap_(sheet);
  var v = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
  var o = {};
  Object.keys(columns).forEach(function (k) {
    var x = v[columns[k] - 1];
    o[k] = x instanceof Date ? x.toISOString() : x;
  });
  return o;
}

function pakHasData_(values) {
  return values.some(function (v) {
    return v !== false && v !== '' && v != null && !(typeof v === 'string' && !v.trim());
  });
}

function pakRows_(sheet) {
  var last = sheet.getLastRow();
  var first = pakFirstDataRow_(sheet);
  if (last < first) {
    return [];
  }
  var columns = pakMap_(sheet);
  var out = [];
  var values = sheet.getRange(first, 1, last - first + 1, sheet.getLastColumn()).getValues();
  values.forEach(function (row, i) {
    if (!pakHasData_(row)) {
      return;
    }
    var value = {};
    Object.keys(columns).forEach(function (k) {
      var v = row[columns[k] - 1];
      value[k] = v instanceof Date ? v.toISOString() : v;
    });
    out.push({ row: i + first, value: value });
  });
  return out;
}

function pakFirstFreeRow_(sheet) {
  var occupied = {};
  pakRows_(sheet).forEach(function (r) {
    occupied[r.row] = true;
  });
  var row = pakFirstDataRow_(sheet);
  while (occupied[row]) {
    row++;
  }
  return row;
}

function pakAppendMain_(sheet, values) {
  var row = pakFirstFreeRow_(sheet);
  if (row > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  }
  sheet.getRange(row, 1, 1, values.length).setValues([values]);
  return row;
}

function pakFindRow_(book, id) {
  var sheet = pakMain_(book);
  var columns = pakMap_(sheet);
  var found = [];
  pakAssert_(columns[PAK_ID], 'Отсутствует служебный ID. Выполните установку.');
  const first = pakFirstDataRow_(sheet);
  if (sheet.getLastRow() >= first) {
    sheet
      .getRange(first, columns[PAK_ID], sheet.getLastRow() - first + 1, 1)
      .getValues()
      .forEach(function (r, i) {
        if (r[0] === id) {
          found.push(i + first);
        }
      });
  }
  pakAssert_(found.length === 1, found.length ? 'Повтор ID: ' + id : 'Не найдена запись: ' + id);
  return found[0];
}

function pakPatch_(book, id, fields) {
  var sheet = pakMain_(book);
  var columns = pakMap_(sheet);
  var rowNumber = pakFindRow_(book, id);
  Object.keys(fields).forEach(function (k) {
    pakAssert_(columns[k], 'Нет столбца «' + k + '».');
    var v = fields[k];
    if ((k === PAK_SEMINAR_DAY || /^(Дата и время|Предлагаемая дата)/.test(k)) && v) {
      v = new Date(pakDate_(v));
    }
    sheet.getRange(rowNumber, columns[k]).setValue(pakCell_(v));
  });
}

function pakSelected_(book, options) {
  return pakRegisterRow_(book, pakSelectedRow_(book), options);
}

function pakSelectedRow_(book) {
  var selection = SpreadsheetApp.getActiveRange();
  pakAssert_(
    selection &&
      selection.getSheet().getParent().getId() === book.getId() &&
      selection.getSheet().getName() === pakMain_(book).getName() &&
      selection.getRow() >= pakFirstDataRow_(selection.getSheet()) &&
      selection.getNumRows() === 1,
    'Выберите одну строку на основном листе.'
  );
  return selection.getRow();
}



function pakGet_(book, id) {
  var s = book.getSheetByName(PAK_STORE);
  if (!s || s.getLastRow() < 2) {
    return null;
  }
  var a = s.getRange(2, 1, s.getLastRow() - 1, 6).getValues();
  var hit = [];
  a.forEach(function (r, i) {
    if (r[0] === id) {
      hit.push({
        id: r[0],
        kind: r[1],
        entityId: r[2],
        state: r[3],
        data: JSON.parse(r[4] || '{}'),
        updated: r[5],
        row: i + 2
      });
    }
  });
  pakAssert_(hit.length < 2, 'Повтор служебного ID: ' + id);
  return hit[0] || null;
}

function pakPut_(book, id, kind, entityId, state, data) {
  var sheet = pakSheet_(book, PAK_STORE);
  var record = pakGet_(book, id);
  var v = [id, kind, entityId || '', state, pakJson_(data), pakNow_()];
  if (record) {
    sheet.getRange(record.row, 1, 1, 6).setValues([v]);
  } else {
    sheet.appendRow(v);
  }
  return { id: id, kind: kind, entityId: entityId, state: state, data: data };
}

function pakJobs_(book, kind) {
  var sheet = pakSheet_(book, PAK_STORE);
  if (sheet.getLastRow() < 2) {
    return [];
  }
  return sheet
    .getRange(2, 1, sheet.getLastRow() - 1, 6)
    .getValues()
    .filter(function (r) {
      return r[1] === kind;
    })
    .map(function (r) {
      return {
        id: r[0],
        kind: r[1],
        entityId: r[2],
        state: r[3],
        data: JSON.parse(r[4] || '{}'),
        updated: r[5]
      };
    });
}

function pakAudit_(book, id, action, data) {
  pakSheet_(book, PAK_HISTORY).appendRow([pakNow_(), pakOwner_(), id, action, pakJson_(data)]);
}

function pakEntity_(book, id) {
  var record = pakGet_(book, 'E:' + id);
  pakAssert_(record, 'Нет служебной записи: ' + id);
  record.data.card = pakRead_(pakMain_(book), pakFindRow_(book, id));
  return record.data;
}

function pakSaveEntity_(book, entity) {
  const stored = Object.assign({}, entity);
  delete stored.card;
  pakPut_(book, 'E:' + entity.id, 'ENTITY', entity.id, entity.lifecycle || 'ACTIVE', stored);
}

function pakExistingIds_(book) {
  var map = {};
  pakRows_(pakMain_(book)).forEach(function (r) {
    if (r.value[PAK_ID]) {
      map[r.value[PAK_ID]] = true;
    }
  });
  return map;
}

function pakReconcileDeletedRows_(book) {
  var existing = pakExistingIds_(book);
  var config = pakConfig_(book);
  let changed = false;
  if (config.activeSeminar && !existing[config.activeSeminar]) {
    changed = true;
    config.activeSeminar = '';
  }
  if (config.activeWork && !existing[config.activeWork]) {
    changed = true;
    config.activeWork = '';
  }
  if (changed) pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  ['VOTE', 'MAIL', 'TELEGRAM', 'SCHEDULE_FOLDER'].forEach(function (kind) {
    pakJobs_(book, kind).forEach(function (j) {
      if (
        existing[j.entityId] ||
        ['DONE', 'CANCELLED', 'SENT', 'SIMULATED', 'SUPERSEDED'].indexOf(j.state) >= 0
      ) {
        return;
      }
      j.data.error = 'Связанная строка удалена пользователем. Локальная обработка прекращена.';
      pakPut_(book, j.id, kind, j.entityId, 'CANCELLED', j.data);
    });
  });
}
