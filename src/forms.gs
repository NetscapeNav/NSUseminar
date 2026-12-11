function pakEnsureForm_(book) {
  var config = pakConfig_(book);
  var props = PropertiesService.getScriptProperties();
  var destination = pakTableFolder_(book);
  var form = null;
  var formId = config.formId || props.getProperty('PAK_FORM_ID');
  if (formId) {
    var storedFile = DriveApp.getFileById(formId);
    if (storedFile.isTrashed()) {
      pakAudit_(book, book.getId(), 'TRASHED_FORM_REPLACED', { oldFormId: formId });
      formId = '';
      config.formId = '';
      config.formUrl = '';
      config.formEditUrl = '';
      pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
      props.deleteProperty('PAK_FORM_ID');
    } else {
      form = FormApp.openById(formId);
    }
  }
  if (!form) {
    form = FormApp.create(
      PAK_ROLE === 'SEMINAR'
        ? 'Заявка на научный семинар'
        : 'Подача документов в диссертационный совет'
    );
    formId = form.getId();
  }
  config.formId = formId;
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  props.setProperty('PAK_FORM_ID', formId);
  pakPlaceForm_(book, formId, destination);
  form.setDescription('Укажите сведения о работе и приложите материалы или добавьте ссылки, доступные организаторам.');
  var names = form.getItems().map(function (i) {
    return i.getTitle();
  });
  function text(n, required) {
    if (names.indexOf(n) < 0) {
      var item = form.addTextItem().setTitle(n).setRequired(required);
      if (n === 'Email') {
        item.setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
      }
    }
  }
  ['ФИО', 'Email', 'Тема'].forEach(function (n) {
    text(n, true);
  });
  ['Руководители', 'Организация'].forEach(function (n) {
    text(n, false);
  });
  ['Аннотация', 'Ссылки на материалы'].forEach(function (n) {
    if (names.indexOf(n) < 0) {
      form.addParagraphTextItem().setTitle(n).setRequired(false);
    }
  });
  if (PAK_ROLE === 'SEMINAR') {
    if (names.indexOf('Тип выступления') < 0) {
      form
        .addMultipleChoiceItem()
        .setTitle('Тип выступления')
        .setChoiceValues(['Обычное выступление', 'Выступление с экспертами'])
        .setRequired(true);
    }
  }
  if (PAK_ROLE === 'SEMINAR') pakEnsureDateQuestion_(form);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    'Заявка получена. После регистрации мы пришлём письмо со ссылкой на папку «Общие материалы».'
  );
  var supportsPublishing =
    typeof form.supportsAdvancedResponderPermissions === 'function' &&
    form.supportsAdvancedResponderPermissions();
  if (supportsPublishing) {
    form.setPublished(true);
    pakAssert_(
      form.isPublished(),
      'Google не подтвердил публикацию формы. Проверьте ограничения аккаунта.'
    );
  }
  form.setAcceptingResponses(true);
  pakAssert_(form.isAcceptingResponses(), 'Форма не принимает ответы. Установка остановлена.');
  pakAssert_(!DriveApp.getFileById(formId).isTrashed(), 'Форма находится в корзине.');
  config.formUrl = form.getPublishedUrl();
  config.formEditUrl = form.getEditUrl();
  config.formFolderId = destination.getId();
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  return form;
}

function pakTableFolder_(book) {
  var tableFile = DriveApp.getFileById(book.getId());
  pakAssert_(
    !tableFile.isTrashed(),
    'Сама Google-таблица находится в корзине. Сначала восстановите её.'
  );
  var parents = tableFile.getParents();
  pakAssert_(
    parents.hasNext(),
    'Не удалось определить папку Google-таблицы. Откройте её исходный файл на Диске и проверьте расположение.'
  );
  var destination = parents.next();
  pakAssert_(
    !parents.hasNext(),
    'У таблицы несколько родительских папок. Сначала оставьте одну папку для размещения формы.'
  );
  pakAssert_(
    !destination.isTrashed(),
    'Папка самой Google-таблицы находится в корзине. Сначала восстановите или переместите таблицу.'
  );
  return destination;
}

function pakPlaceForm_(book, formId, destination) {
  destination = destination || pakTableFolder_(book);
  var file = DriveApp.getFileById(formId);
  var current = file.getParents();
  var alreadyThere = false;
  pakAssert_(
    !file.isTrashed(),
    'Удалённую форму нельзя использовать. Выполните pakSetup для её замены.'
  );
  while (current.hasNext()) {
    if (current.next().getId() === destination.getId()) {
      alreadyThere = true;
    }
  }
  if (!alreadyThere) {
    file.moveTo(destination);
  }
  var check = file.getParents();
  var verified = false;
  while (check.hasNext()) {
    if (check.next().getId() === destination.getId()) {
      verified = true;
    }
  }
  pakAssert_(verified, 'Google не подтвердил перенос формы в папку таблицы.');
  return destination.getUrl();
}

function pakShowForm() {
  var book = pakOwn_();
  var config = pakConfig_(book);
  if (pakOwner_() !== config.owner) {
    pakAssert_(
      config.formUrl,
      'Ссылка для заполнения ещё не сохранена. Пользователю, который установил ПАК, нужно выполнить «ПАК → Показать ссылку на форму».'
    );
    SpreadsheetApp.getUi().alert('Ссылка на форму для заполнения:\n' + config.formUrl);
    return;
  }
  pakAssert_(
    !DriveApp.getFileById(config.formId).isTrashed(),
    'Форма удалена. Запустите pakSetup из редактора Apps Script под аккаунтом установки.'
  );
  var form = FormApp.openById(config.formId);
  pakAssert_(form.isAcceptingResponses(), 'Форма закрыта. Запустите pakSetup из редактора Apps Script под аккаунтом установки.');
  var folder = pakPlaceForm_(book, config.formId);
  config.formUrl = form.getPublishedUrl();
  config.formEditUrl = form.getEditUrl();
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  SpreadsheetApp.getUi().alert(
    'Форма для заявителей:\n' +
      config.formUrl +
      '\n\nРедактировать:\n' +
      config.formEditUrl +
      '\n\nПапка таблицы и формы:\n' +
      folder
  );
}

function pakEnsureDateQuestion_(form) {
  const title = 'Желаемая дата';
  const archiveTitle = 'Архив прежних ответов ПАК';
  const items = form.getItems();
  const old = items.find(
    (item) =>
      item.getType() === FormApp.ItemType.TEXT &&
      [title, title + ' (архив)'].includes(item.getTitle())
  );
  let date = items.find(
    (item) => item.getTitle() === title && item.getType() === FormApp.ItemType.DATE
  );
  if (!date) date = form.addDateItem().setTitle(title);
  form.getItemById(date.getId()).asDateItem().setIncludesYear(true).setRequired(false);
  if (!old) return;
  let archive = items.find(
    (item) => item.getTitle() === archiveTitle && item.getType() === FormApp.ItemType.PAGE_BREAK
  );
  if (!archive) archive = form.addPageBreakItem().setTitle(archiveTitle);
  form
    .getItemById(archive.getId())
    .asPageBreakItem()
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  if (date.getIndex() > archive.getIndex()) form.moveItem(date.getIndex(), archive.getIndex());
  old.setTitle(title + ' (архив)');
  if (old.getIndex() < archive.getIndex()) form.moveItem(old.getIndex(), archive.getIndex());
}



function pakOnFormSubmit(event) {
  if (!event || !event.response) {
    return;
  }
  try {
    return pakLock_(() => pakAcceptResponse_(event));
  } catch (error) {
    if (!error.pakLockBusy) throw error;
    const formId = event.source.getId();
    const id = event.response.getId();
    pakAssert_(id && formId === pakConfig_(pakOwn_()).formId, 'Неизвестная форма или ответ.');
    PropertiesService.getScriptProperties().setProperty('PAK_FORM_RESPONSE:' + id, formId);
  }
}

function pakAcceptResponse_(event) {
  const book = pakOwn_();
  const config = pakConfig_(book);
  pakAssert_(event.source && event.source.getId() === config.formId, 'Ответ из посторонней формы.');
  const responseId = event.response.getId();
  pakAssert_(responseId, 'У ответа нет ID.');
  const key = 'FORM:' + config.formId + ':' + responseId;
  let input = pakGet_(book, key);
  if (input?.state === 'DONE') return input.data.id;
  if (!input) {
    const response = pakCaptureApplication_(event.response);
    input = pakPut_(book, key, 'INPUT', '', 'PENDING', {
      id: pakUuid_(config.role === 'SEMINAR' ? 'S' : 'W'),
      ...response
    });
  }
  return pakProcessInput_(book, input);
}

function pakCaptureApplication_(response) {
  const answers = {};
  const uploads = new Set();
  for (const itemResponse of response.getItemResponses()) {
    const item = itemResponse.getItem();
    const raw = itemResponse.getResponse();
    if (typeof item.getType === 'function' && String(item.getType()) === 'FILE_UPLOAD') {
      const fileIds = Array.isArray(raw) ? raw : raw ? [raw] : [];
      for (const id of fileIds) {
        pakAssert_(typeof id === 'string' && /^[A-Za-z0-9_-]+$/.test(id), 'Форма вернула неверный ID приложенного файла.');
        uploads.add(id);
      }
    } else {
      answers[item.getTitle()] = raw instanceof Date
        ? Utilities.formatDate(raw, 'Asia/Novosibirsk', 'yyyy-MM-dd') : pakText_(raw);
    }
  }
  const collectedEmail = typeof response.getRespondentEmail === 'function'
    ? pakEmail_(response.getRespondentEmail()) : '';
  if (collectedEmail) answers.Email = collectedEmail;
  return { answers, uploadedFileIds: [...uploads] };
}

function pakProcessInput_(book, input) {
  try {
    const answers = input.data.answers;
    const config = pakConfig_(book);
    const headers = PAK_HEADERS[config.role];
    const applicant = { name: answers['ФИО'], email: pakEmail_(answers.Email), title: answers['Тема'] };
    pakValidate_(applicant);
    const fields = {
      [headers.name]: applicant.name,
      [headers.email]: applicant.email,
      [headers.title]: applicant.title,
      [headers.annotation]: answers['Аннотация'] || '',
      [headers.supervisors]: answers['Руководители'] || '',
      [headers.organization]: answers['Организация'] || '',
      [headers.materials]: answers['Ссылки на материалы'] || ''
    };
    if (headers.kind) {
      fields[headers.kind] = answers['Тип выступления'] || 'Обычное выступление';
      fields[headers.desired] = pakRequestedDay_(answers['Желаемая дата'] || answers['Желаемая дата (архив)']);
    }
    const id = pakCreate_(book, input.data.id, fields, input.id);
    const entity = pakEntity_(book, id);
    const materials = pakEnsureSharedMaterials_(book, entity);
    pakMoveUploadedMaterials_(materials.getId(), input.data.uploadedFileIds || []);
    pakQueueApplicationReceipt_(book, entity, applicant);
    delete input.data.error;
    pakPut_(book, input.id, 'INPUT', id, 'DONE', input.data);
    if (config.role === 'COUNCIL') {
      try { pakRefreshWorkSelector_(book); } catch (error) {
        console.warn('Список работ: ' + pakError_(error));
      }
    }
    return id;
  } catch (error) {
    input.data.error = pakError_(error);
    pakPut_(book, input.id, 'INPUT', input.data.id, 'ERROR', input.data);
    throw error;
  }
}

function pakRetryInputs() {
  pakLock_(() => {
    const book = pakOwn_();
    const jobs = pakJobs_(book, 'INPUT').filter((job) => job.state === 'ERROR');
    if (!jobs.length) return pakToast_('Заявок с ошибками нет.');
    if (pakOwner_() !== pakConfig_(book).owner) {
      for (const job of jobs) {
        delete job.data.error;
        pakPut_(book, job.id, 'INPUT', job.entityId, 'PENDING', job.data);
      }
      return pakToast_('Заявки поставлены в очередь повторной обработки.');
    }
    let restored = 0;
    for (const job of jobs) {
      try {
        pakProcessInput_(book, job);
        restored++;
      } catch (error) {
        console.warn(pakError_(error));
      }
    }
    pakToast_('Обработано: ' + restored + ' из ' + jobs.length + '. Осталось с ошибками: ' + (jobs.length - restored) + '.');
  });
}

function pakRequestedDay_(value) {
  const text = pakText_(value);
  if (!text) return '';
  const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const ru = text.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (!iso && !ru) return text;
  const day = iso ? iso[3] + '.' + iso[2] + '.' + iso[1] : text;
  return new Date(pakDate_(day));
}
