var PAK_ROLE = 'SEMINAR';
var PAK_OPTIONS = {
  seminarDefaults: {
    time: '18:10',
    room: 'ауд. 2128 НГУ',
    meeting: 'https://telemost.yandex.ru/j/55176664681143'
  },
  mode: 'LIVE',  
  votingMinutes: 15,
  observerEmail: 's.kuchenkov@g.nsu.ru',  
  testEmails: [],  
  telegramEnabled: true,
  telegramChat: '@test_seminar_channel',  
  templates: { seminar: '', vote: '', commission: '', degree: '' },  
  countingCommittee: '',
  chair: '',
  secretary: ''
};



function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('ПАК').addItem('Показать ссылку на форму', 'pakShowForm');
  const seminars = ui.createMenu(PAK_ROLE === 'SEMINAR' ? 'Расписание' : 'Запросы семинаров');
  const protocols = ui.createMenu('Протоколы')
    .addItem('Реквизиты и решение для протокола', 'pakProtocolDetails');
  const statuses = ui.createMenu('Статусы')
    .addItem('Статус фоновых команд', 'pakShowOperatorActions');
  const intake = ui.createMenu('Заявки и материалы')
    .addItem('Открыть папку дела', 'pakShowCaseFolder')
    .addItem('Зарегистрировать выбранную строку', 'pakRegisterSelected')
    .addItem('Сохранить копии материалов / продолжить копирование', 'pakArchiveMaterials');
  const recovery = ui.createMenu('Восстановление')
    .addItem('Проверить / восстановить тур', 'pakResumeVotes')
    .addItem('Закрыть незавершённый локальный тур', 'pakCloseUnfinishedVote')
    .addItem('Повторить обработку заявок после ошибки', 'pakRetryInputs');

  if (PAK_ROLE === 'SEMINAR') {
    menu.addItem('Выбрать семинар для отметок', 'pakSelectSeminar');
    statuses.addItem('Показать адресатов и статусы рассылки', 'pakShowDeliveries');
    seminars
      .addItem('Отметить семинар проведённым', 'pakFinishSeminar')
      .addItem('Отменить семинар', 'pakCancelSeminar');
    protocols.addItem('Составить новую версию протокола', 'pakMakeProtocol');
  } else {
    menu
      .addItem('Подтянуть данные из семинаров', 'pakFillSelectedFromSeminars')
      .addItem('Выбрать работу для состава комиссии', 'pakSelectWork');
    seminars
      .addItem('Запросить выступление с экспертами', 'pakRequestExperts')
      .addItem('Согласовать дату выступления с экспертами', 'pakApproveExpertsDate')
      .addItem('Запросить предзащиту', 'pakRequestPredefence')
      .addItem('Запросить защиту перед комиссией', 'pakRequestDefence');
    protocols.addItem('Составить протокол формирования комиссии', 'pakCommissionProtocol');
    statuses.addItem('Статус письма соискателю', 'pakShowDeliveries');
    intake
      .addItem('Создать работу из выступления по дате', 'pakImportTalk')
      .addItem('Оформить повторную подачу после отклонения', 'pakResubmit');
  }

  recovery.addItem('Разобрать ошибки отправки', 'pakReviewDeliveries');
  statuses.addItem('Проверить готовность', 'pakCheckReady');
  protocols.addItem('Обновить PDF из Google Документа', 'pakRefreshProtocolPdf');

  const templates = ui.createMenu('Шаблоны')
    .addItem('Открыть шаблоны протоколов', 'pakOpenTemplates')
    .addItem('Подключить образцы протоколов', 'pakConfigureTemplates');
  if (PAK_ROLE === 'SEMINAR') {
    templates.addItem('Открыть шаблоны рассылки', 'pakOpenAnnouncementTemplates');
  }

  menu.addSeparator()
    .addSubMenu(statuses)
    .addSubMenu(seminars)
    .addSubMenu(protocols)
    .addSubMenu(intake)
    .addSubMenu(recovery)
    .addSubMenu(templates)
    .addToUi();
}


function pakBook_() {
  var id = PropertiesService.getScriptProperties().getProperty('PAK_BOOK_ID');
  pakAssert_(id, 'Сначала выполните pakSetup.');
  return SpreadsheetApp.openById(id);
}

function pakConfig_(book) {
  var record = pakGet_(book, 'CONFIG');
  pakAssert_(record, 'Таблица ещё не установлена.');
  return record.data;
}

function pakOwner_() {
  return pakEmail_(Session.getEffectiveUser().getEmail());
}

function pakAssertEditor_(book, email) {
  email = pakEmail_(email);
  var config = pakConfig_(book);
  pakAssert_(
    email,
    'Google не сообщил аккаунт пользователя. Откройте таблицу под своим Google-аккаунтом.'
  );
  if (email === config.owner) {
    return;
  }
  var permission = String(DriveApp.getFileById(book.getId()).getAccess(email));
  pakAssert_(
    ['EDIT', 'OWNER', 'ORGANIZER', 'FILE_ORGANIZER'].indexOf(permission) >= 0,
    'Аккаунту ' +
      email +
      ' нужен доступ «Редактор» к этой таблице. Выдайте доступ непосредственно этому адресу; права через Google Group этой проверкой не определяются.'
  );
}

function pakOwn_() {
  var book = pakBook_();
  pakAssertEditor_(book, pakOwner_());
  return book;
}

function pakOwnerOnly_() {
  var book = pakBook_();
  pakAssert_(
    pakConfig_(book).owner === pakOwner_(),
    'Установку и настройки изменяют только под аккаунтом, выполнившим установку.'
  );
  return book;
}

function pakPeer_(book) {
  var config = pakConfig_(book);
  pakAssert_(config.peerId, 'Запустите pakConnect из редактора Apps Script для каждой таблицы.');
  let p;
  try {
    p = SpreadsheetApp.openById(config.peerId);
  } catch (error) {
    const name = config.role === 'SEMINAR' ? 'Диссертационные работы' : 'Научный семинар';
    throw new Error('Не удалось открыть связанную таблицу «' + name + '». ' + pakError_(error));
  }
  var pc = pakConfig_(p);
  pakAssert_(
    pc.version === PAK_VERSION && pc.role !== config.role,
    'Нужна вторая таблица этой версии, другой роли.'
  );
  pakAssert_(pc.peerId === book.getId(), 'Запустите pakConnect из редактора Apps Script для второй таблицы.');
  return p;
}

function pakApplySettings() {
  return pakLock_(function () {
    pakOwnerOnly_();
    pakApplySettings_();
    pakToast_('Настройки применены.');
  });
}

function pakApplySettings_() {
  var book = pakBook_();
  var config = pakConfig_(book);
  pakAssert_(
    ['DRY_RUN', 'TEST', 'LIVE'].indexOf(PAK_OPTIONS.mode) >= 0,
    'В настройках кода указан неизвестный режим работы.'
  );
  config.mode = PAK_OPTIONS.mode;
  config.observerEmail = pakEmail_(PAK_OPTIONS.observerEmail);
  config.testEmails = (PAK_OPTIONS.testEmails || []).map(pakEmail_);
  delete config.demoVoterEmail;
  config.telegramChat = pakText_(PAK_OPTIONS.telegramChat);
  delete config.testTelegramChat;
  config.telegramEnabled = !!PAK_OPTIONS.telegramEnabled;
  config.votingMinutes = Number(PAK_OPTIONS.votingMinutes || 15);
  if (config.role === 'SEMINAR') config.seminarDefaults = pakSeminarDefaults_();
  config.templates = config.templates || {};
  Object.keys(PAK_OPTIONS.templates || {}).forEach(function (k) {
    if (PAK_OPTIONS.templates[k]) {
      config.templates[k] = PAK_OPTIONS.templates[k];
    }
  });
  pakAssert_(
    Number.isInteger(config.votingMinutes) && config.votingMinutes > 0,
    'Длительность голосования должна быть положительным целым числом минут.'
  );
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
}

function pakConnect() {
  var ui = SpreadsheetApp.getUi();
  var v = ui.prompt(
    'Связь двух таблиц',
    'Ссылка на вторую Google-таблицу ПАК:',
    ui.ButtonSet.OK_CANCEL
  );
  if (v.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  pakLock_(function () {
    var book = pakOwnerOnly_();
    var p = SpreadsheetApp.openById(pakExtractId_(v.getResponseText()));
    var config = pakConfig_(book);
    var pc = pakConfig_(p);
    pakAssert_(
      pc.role !== config.role && pc.version === PAK_VERSION,
      'Выберите второе рабочее место этой версии.'
    );
    DriveApp.getFolderById(config.rootId).addEditor(pc.owner);
    config.peerId = p.getId();
    pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  });
  ui.alert('Связь сохранена. Повторите эту команду во втором файле.');
}

function pakEnableLive() {
  var lock = LockService.getScriptLock();
  var message;
  if (!lock.tryLock(30000)) {
    message =
      'Другой обработчик ПАК ещё работает. Режим не изменён. Дождитесь его завершения в разделе «Выполнения» и снова запустите pakEnableLive.';
    SpreadsheetApp.getUi().alert(message);
    return message;
  }
  try {
    var book = pakBook_();
    var config = pakConfig_(book);
    pakAssert_(
      config.owner === pakOwner_(),
      'Включите LIVE под аккаунтом, который устанавливал это рабочее место.'
    );
    var unfinished = pakJobs_(book, 'VOTE').filter(function (j) {
      return j.data.mode !== 'LIVE' && ['DONE', 'CANCELLED'].indexOf(j.state) < 0;
    });
    pakAssert_(
      !unfinished.length,
      'Сначала завершите прежний тур: ' +
        unfinished
          .map(function (j) {
            return j.id + ' (' + j.state + ')';
          })
          .join(', ') +
        '. Режим незавершённого голосования менять нельзя.'
    );
    if (config.role === 'SEMINAR' && config.telegramEnabled) {
      pakAssert_(config.telegramChat, 'Укажите telegramChat и примените настройки.');
      pakAssert_(
        PropertiesService.getScriptProperties().getProperty('PAK_TELEGRAM_TOKEN'),
        'В проекте семинаров отсутствует свойство PAK_TELEGRAM_TOKEN.'
      );
    }
    ['MAIL', 'TELEGRAM'].forEach(function (kind) {
      pakJobs_(book, kind)
        .filter(function (j) {
          return j.data.mode !== 'LIVE' && ['PENDING', 'QUOTA_WAIT'].indexOf(j.state) >= 0;
        })
        .forEach(function (j) {
          j.data.error = 'Отправка из прежнего режима закрыта при переходе в рабочий режим.';
          pakPut_(book, j.id, j.kind, j.entityId, 'SUPERSEDED', j.data);
        });
    });
    config.mode = 'LIVE';
    pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
    PAK_OPTIONS.mode = 'LIVE';
    if (config.role === 'SEMINAR') {
      PAK_OPTIONS.telegramEnabled = config.telegramEnabled;
      PAK_OPTIONS.telegramChat = config.telegramChat;
    }
    pakAudit_(book, book.getId(), 'LIVE_ENABLED', {
      role: config.role,
      telegramChat: config.telegramChat || ''
    });
    message =
      'Рабочий режим: LIVE.\nРабочее место: ' +
      config.role +
      (config.role === 'SEMINAR' ? '\nTelegram: ' + config.telegramChat : '') +
      '\nСуществующие формы, записи и настройки сохранены.\nПриглашения этой командой не отправлялись.';
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
  SpreadsheetApp.getUi().alert(message);
  return message;
}



var PAK_VERSION = '4.2.6';
var PAK_STORE = '_ПАК_Сервис_';
var PAK_HISTORY = '_ПАК_История_';
var PAK_ID = '_ID ПАК';
var PAK_HEADERS = {
  SEMINAR: {
    sheet: 'Семинары',
    name: 'ФИО',
    email: 'Email',
    title: 'Тема',
    annotation: 'Аннотация',
    supervisors: 'Руководители',
    organization: 'Организация',
    desired: 'Желаемая дата',
    materials: 'Исходные материалы',
    kind: 'Тип выступления',
    date: 'Дата и время',
    room: 'Место',
    meeting: 'Ссылка на Телемост',
    approval: 'Согласование даты',
    send: 'Разослать уведомление',
    status: 'Статус',
    folder: 'Ссылка на папку файлов семинара',
    start: 'Начать тайное голосование',
    voteStatus: 'Статус тайного голосования',
    yes: 'За',
    no: 'Против',
    abstain: 'Воздержались',
    protocol: 'Составить протокол',
    protocolUrl: 'Ссылка на протокол',
    video: 'Ссылка на запись'
  },
  COUNCIL: {
    sheet: 'Диссертационные работы',
    name: 'ФИО соискателя',
    email: 'email',
    title: 'Тема диссертации',
    annotation: 'Аннотация',
    organization: 'Университет',
    supervisors: 'Научный руководитель',
    materials: 'Ссылка на документы',
    links: 'Связанные семинары',
    status: 'Статус работы',
    desiredPre: 'Желаемая дата семинара предзащиты',
    proposedPre: 'Предлагаемая дата семинара предзащиты',
    approvePre: 'Согласовать дату семинара предзащиты',
    preProtocol: 'Ссылка на документы по предзащите',
    desiredDef: 'Желаемая дата семинара защиты',
    proposedDef: 'Предлагаемая дата семинара защиты',
    approveDef: 'Согласовать дату семинара защиты',
    defProtocol: 'Ссылка на документы защиты',
    commissionYes: 'Голоса "за" (формирование экспертной комиссии)',
    commissionNo: 'Голоса "против" (формирование экспертной комиссии)',
    commissionAbstain: 'Голоса "воздержались" (формирование экспертной комиссии)',
    commissionDecision: 'Решение о формировании комиссии',
    commissionProtocol: 'Протокол формирования комиссии'
  }
};
var PAK_VOTES = {
  ACCEPTANCE: {
    label: 'Рассмотрение диссоветом',
    start: 'Запустить голосование по рассмотрению',
    status: 'Статус голосования по рассмотрению',
    protocol: 'Ссылка на протокол голосования по рассмотрению'
  },
  APPROVAL: {
    label: 'Утверждение итогов предзащиты',
    start: 'Запустить голосование по утверждению итогов предзащиты',
    status: 'Статус голосования по утверждению итогов предзащиты',
    protocol: 'Ссылка на документы по утверждению итогов предзащиты'
  },
  DEGREE: {
    label: 'Присуждение степени',
    start: 'Запустить голосование по присуждению степени',
    status: 'Статус голосования по присуждению степени',
    protocol: 'Ссылка на протокол присуждения степени'
  }
};



var PAK_SETUP_NOTICES = [];

function pakSetup() {
  PAK_SETUP_NOTICES = [];
  var result = pakLock_(function () {
    var book = SpreadsheetApp.getActiveSpreadsheet();
    var headers = PAK_HEADERS[PAK_ROLE];
    var sheet = pakSheet_(book, headers.sheet);
    var columns = pakMap_(sheet);
    var props = PropertiesService.getScriptProperties();
    Object.keys(headers)
      .filter(function (k) {
        return k !== 'sheet';
      })
      .forEach(function (k) {
        pakAssert_(
          columns[headers[k]],
          'Нет заголовка «' + headers[k] + '». Нужна согласованная таблица.'
        );
      });
    if (PAK_ROLE === 'COUNCIL') {
      Object.keys(PAK_VOTES).forEach(function (k) {
        var v = PAK_VOTES[k];
        [v.start, v.status, v.protocol].forEach(function (n) {
          pakAssert_(columns[n], 'Нет столбца «' + n + '».');
        });
      });
    }
    pakAssert_(
      !props.getProperty('PAK_BOOK_ID') || props.getProperty('PAK_BOOK_ID') === book.getId(),
      'Проект уже обслуживает другую таблицу.'
    );
    pakAssert_(pakOwner_(), 'Google не сообщил email исполнителя. Проверьте разрешения аккаунта.');
    var record = pakGet_(book, 'CONFIG');
    if (record) {
      pakAssert_(
        record.data.owner === pakOwner_() && record.data.role === PAK_ROLE,
        'Неверный аккаунт или роль.'
      );
    }
    [
      [PAK_STORE, ['ID', 'Тип', 'ID записи', 'Состояние', 'Данные JSON', 'Обновлено']],
      [PAK_HISTORY, ['Время', 'Исполнитель', 'ID записи', 'Действие', 'Данные JSON']]
    ].forEach(function (x) {
      var sh = book.getSheetByName(x[0]);
      if (!sh) {
        sh = book.insertSheet(x[0]);
        sh.appendRow(x[1]);
      } else {
        pakAssert_(sh.getRange(1, 1).getValue() === x[1][0], 'Занято имя служебного листа.');
      }
      sh.hideSheet();
    });
    props.setProperty('PAK_BOOK_ID', book.getId());
    if (!record) {
      var rootId = props.getProperty('PAK_ROOT_PENDING');
      if (!rootId) {
        rootId = pakTableFolder_(book).getId();
        props.setProperty('PAK_ROOT_PENDING', rootId);
      }
      pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', {
        version: PAK_VERSION,
        role: PAK_ROLE,
        owner: pakOwner_(),
        rootId: rootId,
        mode: 'DRY_RUN',
        peerId: '',
        activeSeminar: '',
        activeWork: ''
      });
    } else {
      record.data.version = PAK_VERSION;
      pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', record.data);
    }
    if (!columns[PAK_ID]) {
      var col = sheet.getLastColumn() + 1;
      if (col > sheet.getMaxColumns()) {
        sheet.insertColumnsAfter(sheet.getMaxColumns(), col - sheet.getMaxColumns());
      }
      sheet.getRange(pakHeaderRow_(sheet), col).setValue(PAK_ID);
      sheet.hideColumns(col);
    }
    var checks =
      PAK_ROLE === 'SEMINAR'
        ? [headers.send, headers.start, headers.protocol]
        : [headers.approvePre, headers.approveDef, headers.commissionDecision].concat(
            Object.keys(PAK_VOTES).map(function (k) {
              return PAK_VOTES[k].start;
            })
          );
    if (PAK_ROLE === 'COUNCIL') pakMigrateCommissionDecisions_(book, sheet, columns);
    pakApplyColumns_(sheet, checks);
    book.setSpreadsheetTimeZone('Asia/Novosibirsk');
    book.setSpreadsheetLocale('ru_RU');
    if (PAK_ROLE === 'SEMINAR') {
      pakApplyValidation_(
        sheet.getRange(pakFirstDataRow_(sheet), pakMap_(sheet)[headers.kind], sheet.getMaxRows() - pakHeaderRow_(sheet), 1),
        SpreadsheetApp.newDataValidation()
          .requireValueInList(
            [
              'Обычное выступление',
              'Выступление с экспертами',
              'Предзащита',
              'Защита перед экспертной комиссией'
            ],
            true
          )
          .setAllowInvalid(false)
          .build(),
        headers.kind
      );
      pakApplyColumns_(pakSheet_(book, 'Приглашённые эксперты'), [
        'Может голосовать',
        'Приглашены на последний семинар',
        'Присутствует на последнем семинаре'
      ]);
      pakApplyColumns_(pakSheet_(book, 'Диссертационный совет'), [
        'Присутствует на последнем семинаре'
      ]);
      pakApplyColumns_(pakSheet_(book, 'Студенты'), ['Присутствует']);
    } else {
      pakEnsureParticipantIds_(pakSheet_(book, 'Состав диссертационного совета'));
      pakApplyColumns_(pakSheet_(book, 'Состав экспертной комиссии'), [
        'Приглашены на последний семинар'
      ]);
    }
    if (PAK_ROLE === 'SEMINAR') pakMigrateScheduleKeys_(book);
    pakReconcileDeletedRows_(book);
    pakEnsureTrigger_('pakOnEdit', ScriptApp.EventType.ON_EDIT, book.getId(),
      (builder) => builder.forSpreadsheet(book).onEdit().create());
    pakEnsureTrigger_('pakWorker', ScriptApp.EventType.CLOCK, null,
      (builder) => builder.timeBased().everyMinutes(5).create());
    var form = pakEnsureForm_(book);
    pakEnsureFormTrigger_(form);
    if (!record || !pakConfig_(book).templates) {
      pakApplySettings_();
    }
    const layoutNotices = pakPrepareTableLayout_(book);
    pakInstallTemplates_(book);
    pakPrepareServiceSheets_(book);
    pakAudit_(book, book.getId(), 'SETUP', {
      version: PAK_VERSION,
      preservedColumnTypes: PAK_SETUP_NOTICES,
      layoutNotices
    });
    return {
      form: form.getPublishedUrl(),
      edit: form.getEditUrl(),
      folder: pakTableFolder_(book).getUrl(),
      notices: PAK_SETUP_NOTICES.slice(),
      layoutNotices
    };
  });
  console.info(
    'Готово. Приём ответов включён.\n\nФорма для заявителей:\n' +
      result.form +
      '\n\nРедактировать форму:\n' +
      result.edit +
      '\n\nПапка таблицы и формы:\n' +
      result.folder +
      '\n\nРежим: ' +
      pakModeLabel_(pakConfig_(pakBook_()).mode) +
      (result.layoutNotices.length ? '\n\n' + result.layoutNotices.join('\n') : '') +
      (result.notices.length
        ? '\n\nСохранены существующие типы столбцов:\n' +
          result.notices.join('\n') +
          '\nПроверьте, что управляющие столбцы имеют тип «Флажок», а «Тип выступления» — выпадающий список с нужными вариантами.'
        : '')
  );
  return result;
}

function pakMigrateCommissionDecisions_(book, sheet, columns) {
  const decisionColumn = columns[PAK_HEADERS.COUNCIL.commissionDecision];
  const approvals = new Set(pakJobs_(book, 'ENTITY')
    .filter(({ data }) => data.approvedCommission?.members?.length)
    .map(({ entityId }) => entityId));
  const header = sheet.getRange(pakHeaderRow_(sheet), decisionColumn);
  header.setNote(
    'Флажок установлен — состав утверждён. Флажок снят — предложенный состав не утверждён. ' +
    'После голосования оформите протокол через ПАК → Протоколы.'
  );

  for (const { row, value } of pakRows_(sheet)) {
    const decision = value[PAK_HEADERS.COUNCIL.commissionDecision];
    if (typeof decision === 'boolean') continue;
    const former = pakText_(decision);
    const approved = approvals.has(value[PAK_ID]);
    if (!former && !approved) continue;
    const cell = sheet.getRange(row, decisionColumn);
    if (former) {
      const note = cell.getNotes()[0][0];
      const archived = 'Прежний текст решения:\n' + former;
      if (!note.includes(archived)) cell.setNote([note, archived].filter(Boolean).join('\n\n'));
    }
    cell.setValue(approved);
  }
}

function pakEnsureFormTrigger_(form) {
  pakEnsureTrigger_('pakOnFormSubmit', ScriptApp.EventType.ON_FORM_SUBMIT, form.getId(),
    (builder) => builder.forForm(form).onFormSubmit().create());
}

function pakEnsureTrigger_(handler, eventType, sourceId, create) {
  const list = () => ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === handler);
  const matches = (t) => t.getEventType() === eventType && t.getTriggerSourceId() === sourceId;
  let triggers = list();
  let current = triggers.find(matches);
  for (let attempt = 1; !current; attempt++) {
    try {
      current = create(ScriptApp.newTrigger(handler));
    } catch (error) {
      triggers = list();
      current = triggers.find(matches);
      if (current) break;
      const message = pakError_(error);
      const transient = /ошибка сервера|server error|internal error/i.test(message);
      if (attempt >= 2 || !transient) {
        throw new Error('Не удалось создать триггер ' + handler + '. ' + message);
      }
      Utilities.sleep(1000);
      triggers = list();
      current = triggers.find(matches);
    }
  }
  triggers.filter((t) => t.getUniqueId() !== current.getUniqueId())
    .forEach((t) => ScriptApp.deleteTrigger(t));
}

function pakApplyColumns_(sheet, names) {
  const header = pakHeaderRow_(sheet);
  const minimumRows = header + 100;
  if (sheet.getMaxRows() < minimumRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), minimumRows - sheet.getMaxRows());
  }
  var columns = pakMap_(sheet);
  names.forEach(function (n) {
    pakAssert_(columns[n], 'Нет столбца «' + n + '».');
    pakApplyValidation_(
      sheet.getRange(header + 1, columns[n], sheet.getMaxRows() - header, 1),
      SpreadsheetApp.newDataValidation().requireCheckbox().build(),
      n
    );
  });
}

function pakApplyValidation_(range, rule, title) {
  SpreadsheetApp.flush();
  try {
    range.setDataValidation(rule);
    SpreadsheetApp.flush();
    return true;
  } catch (error) {
    var message = pakError_(error).replace(/ё/g, 'е');
    if (
      !/столбц[\s\S]*тип|typed\s+columns?|columns?[\s\S]*(?:specified|defined|data)\s+types?/i.test(
        message
      )
    ) {
      throw error;
    }
    var label = range.getSheet().getName() + ' — ' + title;
    PAK_SETUP_NOTICES.push(label);
    console.warn('ПАК: сохранен тип столбца ' + label + '. ' + message);
    return false;
  }
}



function pakModeLabel_(mode) {
  return { DRY_RUN: 'Без отправки', TEST: 'Демонстрационный', LIVE: 'Рабочий' }[mode] || 'Не задан';
}

function pakWithoutDemoPrefix_(text) {
  return pakText_(text).replace(/^(?:ТЕСТ|TEST)[.:—-]\s*/i, '');
}

function pakCheckReady() {
  var book = pakOwn_();
  var config = pakConfig_(book);
  const installer = pakOwner_() === config.owner;
  var lines = [
    'Версия: ' + PAK_VERSION + (config.version === PAK_VERSION ? '' : ' (выполните pakSetup)'),
    'Рабочее место: ' + config.role,
    'Аккаунт: ' + config.owner,
    'Режим: ' + pakModeLabel_(config.mode),
    'Заявок на основном листе: ' + pakRows_(pakMain_(book)).length
  ];
  if (installer) {
    try {
      var file = DriveApp.getFileById(config.formId);
      pakAssert_(!file.isTrashed(), 'Форма в корзине — запустите pakSetup в Apps Script.');
      var f = FormApp.openById(config.formId);
      lines.push('Форма: ' + f.getPublishedUrl());
      lines.push(
        'Приём ответов: ' +
          (f.isAcceptingResponses() ? 'ВКЛЮЧЁН' : 'ЗАКРЫТ — запустите pakSetup в Apps Script')
      );
      var folder = pakTableFolder_(book);
      var parents = file.getParents();
      var same = false;
      while (parents.hasNext()) {
        if (parents.next().getId() === folder.getId()) {
          same = true;
        }
      }
      lines.push('Форма в папке таблицы: ' + (same ? 'ДА' : 'НЕТ — запустите pakSetup в Apps Script'));
      lines.push('Папка таблицы: ' + folder.getUrl());
    } catch (e) {
      lines.push('Ошибка формы: ' + pakError_(e));
    }
  } else {
    lines.push('Форма для заполнения: ' + (config.formUrl || 'ссылка не сохранена'));
    lines.push('Приём ответов и расположение формы проверяет аккаунт установки.');
  }
  try {
    pakPeer_(book);
    lines.push('Связь двух таблиц: OK');
  } catch (e) {
    lines.push('Связь: ' + pakError_(e));
  }
  if (installer) {
    ['pakOnEdit', 'pakOnFormSubmit', 'pakWorker'].forEach(function (name) {
      lines.push(
        name +
          ': ' +
          ScriptApp.getProjectTriggers().filter(function (t) {
            return t.getHandlerFunction() === name;
          }).length +
          ' триггер(а)'
      );
    });
  } else {
    lines.push(
      'Триггеры проверяет аккаунт установки ' +
        config.owner +
        '. Google не показывает их другому пользователю.'
    );
  }
  lines.push(
    config.mode === 'DRY_RUN'
      ? 'Почта, Telegram и ADoodle отключены; формы, даты и документы работают.'
      : 'Для ADoodle: наблюдатель ' + (config.observerEmail || 'НЕ ЗАДАН')
  );
  if (config.role === 'SEMINAR') {
    lines.push('Telegram: ' + (config.telegramEnabled ? config.telegramChat || 'канал не указан' : 'выключен'));
  }
  var templates = config.templates || {};
  lines.push(
    'Общий образец: ' +
      (templates.seminar || templates.vote
        ? 'подключён'
        : 'будет подключён из комплекта при pakSetup')
  );
  if (config.role === 'COUNCIL') {
    lines.push('Образец выписки о степени: ' + (templates.degree ? 'подключён' : 'не подключён'));
  }
  lines.push('Обновление PDF: ' + (typeof Drive !== 'undefined' ? 'Drive API подключён' : 'подключите Drive API v3'));
  const exchangeErrors = pakJobs_(book, 'APPLIED').filter((job) => job.state === 'ERROR');
  if (exchangeErrors.length) lines.push('Ошибок фонового обмена: ' + exchangeErrors.length);
  var inputs = pakJobs_(book, 'INPUT').filter(function (j) {
    return j.state === 'ERROR';
  });
  if (inputs.length) {
    lines.push('Заявок с ошибкой обработки: ' + inputs.length);
  }
  SpreadsheetApp.getUi().alert(lines.join('\n'));
  return lines;
}
