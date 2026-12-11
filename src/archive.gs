function pakShowCaseFolder() {
  const book = pakOwn_();
  const id = pakRead_(pakMain_(book), pakSelectedRow_(book))[PAK_ID];
  pakAssert_(id, 'Выберите строку зарегистрированной работы или семинара.');
  const entity = pakEntity_(book, id);
  pakAssert_(entity.workFolderId,
    'Папка дела ещё готовится. Если её нет, выберите «Зарегистрировать выбранную строку».');
  const folder = DriveApp.getFolderById(entity.workFolderId);
  pakAssert_(!folder.isTrashed(), 'Папка дела находится в корзине.');
  const ui = SpreadsheetApp.getUi();
  ui.alert('Папка дела', folder.getUrl(), ui.ButtonSet.OK);
  return folder.getUrl();
}

function pakFolderName_(value) {
  return (
    pakText_(value)
      .replace(/[\\/:*?"<>|]/g, '_')
      .substring(0, 160) || 'Без названия'
  );
}

function pakArchiveBook_(book) {
  var config = pakConfig_(book);
  if (config.role === 'COUNCIL' || !config.peerId) {
    return book;
  }
  return pakPeer_(book);
}

function pakArchiveRoot_(book) {
  var config = pakConfig_(book);
  if (!config.archiveRootId) {
    config.archiveRootId = pakTableFolder_(book).getId();
    pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  }
  var folder = DriveApp.getFolderById(config.archiveRootId);
  pakAssert_(!folder.isTrashed(), 'Папка архива ПАК находится в корзине.');
  return folder;
}

function pakMoveFolder_(folder, parent) {
  pakAssert_(!folder.isTrashed(), 'Папка ' + folder.getName() + ' находится в корзине.');
  pakAssert_(folder.getId() !== parent.getId(), 'Нельзя поместить папку внутрь самой себя.');
  var it = folder.getParents();
  var same = false;
  while (it.hasNext()) {
    if (it.next().getId() === parent.getId()) {
      same = true;
    }
  }
  if (!same) {
    folder.moveTo(parent);
  }
}

function pakPathFolder_(book, parent, key, name, existingId) {
  var recordId = 'ARCHIVE:' + key;
  var record = pakGet_(book, recordId);
  var folder;
  if (record) {
    folder = DriveApp.getFolderById(record.data.id);
  } else {
    var temporary = '_ПАК_ ' + key;
    var pending = parent.getFoldersByName(temporary);
    folder = existingId
      ? DriveApp.getFolderById(existingId)
      : pending.hasNext()
        ? pending.next()
        : parent.createFolder(temporary);
    pakPut_(book, recordId, 'ARCHIVE_FOLDER', '', 'READY', { id: folder.getId() });
  }
  pakMoveFolder_(folder, parent);
  name = pakFolderName_(name);
  var duplicates = parent.getFoldersByName(name);
  var collision = false;
  while (duplicates.hasNext()) {
    if (duplicates.next().getId() !== folder.getId()) {
      collision = true;
    }
  }
  const targetName = name + (collision ? ' [' + folder.getId().slice(-8) + ']' : '');
  if (folder.getName() !== targetName) folder.setName(targetName);
  return folder;
}

function pakArchiveTopicKey_(personId, title) {
  return 'TOPIC:' + Utilities.base64Encode(
    JSON.stringify([personId, pakMatchText_(title)]), Utilities.Charset.UTF_8
  );
}

function pakArchiveTopicFolders_(book, archive, person, applicant, entity, legacyGeneralId) {
  const personId = person.getId();
  const key = pakArchiveTopicKey_(personId, applicant.title);
  let topic = pakGet_(archive, key);
  if (!topic || topic.state === 'SUPERSEDED') {
    const books = [book];
    if (archive.getId() !== book.getId()) books.push(archive);
    else if (pakConfig_(book).role === 'COUNCIL' && pakConfig_(book).peerId) books.push(pakPeer_(book));
    const known = books.flatMap((item) => pakJobs_(item, 'ENTITY'))
      .map((record) => record.data)
      .filter((item) => item.applicantFolderId === personId && item.workFolderId);
    const previousTitle = (item) => JSON.parse(item.folderFingerprint || '[]')[3];
    const prior = known
      .filter((item) => pakMatchText_(previousTitle(item)) === pakMatchText_(applicant.title))
      .sort((a, b) => String(a.created || '').localeCompare(String(b.created || '')))[0];
    const rename = !prior && entity.workFolderId && entity.applicantFolderId === personId &&
      !known.some((item) => item.id !== entity.id && item.workFolderId === entity.workFolderId);
    const previous = prior || (rename ? entity : null);
    if (rename && previousTitle(entity)) {
      const oldKey = pakArchiveTopicKey_(personId, previousTitle(entity));
      const old = oldKey !== key && pakGet_(archive, oldKey);
      if (old?.data.workFolderId === entity.workFolderId)
        pakPut_(archive, old.id, old.kind, '', 'SUPERSEDED', old.data);
    }
    topic = pakPut_(archive, key, 'ARCHIVE_TOPIC', '', 'PENDING', {
      title: applicant.title,
      workKey: previous?.workFolderId ? 'TOPIC_WORK:' + previous.workFolderId : pakUuid_('TOPIC_WORK'),
      workFolderId: previous?.workFolderId || '',
      generalFolderId: previous?.generalFolderId || legacyGeneralId || ''
    });
  }
  const data = topic.data;
  const work = pakPathFolder_(archive, person, data.workKey, data.title, data.workFolderId);
  const general = pakPathFolder_(archive, work, 'TOPIC_GENERAL:' + work.getId(),
    'Общие документы', data.generalFolderId);
  if (topic.state !== 'READY') {
    data.workFolderId = work.getId();
    data.generalFolderId = general.getId();
    pakPut_(archive, key, 'ARCHIVE_TOPIC', '', 'READY', data);
  }
  return { work, general };
}

function pakEnsureFolder_(book, entity) {
  var config = pakConfig_(book);
  var card = pakRead_(pakMain_(book), pakFindRow_(book, entity.id));
  var applicant = pakIdentity_(book, card);
  var archive = pakArchiveBook_(book);
  var fingerprint = JSON.stringify([
    archive.getId(),
    applicant.name,
    applicant.email,
    applicant.title,
    entity.workId || '',
    entity.workBookId || '',
    card[PAK_HEADERS.SEMINAR.date] || '',
    card[PAK_HEADERS.SEMINAR.kind] || ''
  ]);
  if (entity.folderLayoutVersion === 3 && entity.folderFingerprint === fingerprint) {
    var cached = DriveApp.getFolderById(entity.folderId);
    pakAssert_(!cached.isTrashed(), 'Папка записи находится в корзине.');
    if (config.role === 'SEMINAR' && card[PAK_HEADERS.SEMINAR.folder] !== cached.getUrl()) {
      var cachedLink = {};
      cachedLink[PAK_HEADERS.SEMINAR.folder] = cached.getUrl();
      pakPatch_(book, entity.id, cachedLink);
    }
    return cached;
  }
  var root = pakArchiveRoot_(archive);
  var oldFolder = entity.folderId;
  var person;
  var work;
  var general;
  if (config.role === 'SEMINAR' && entity.workId) {
    pakAssert_(
      entity.workBookId === archive.getId(),
      'Мероприятие связано с другой таблицей работ.'
    );
    var owner = pakEntity_(archive, entity.workId);
    pakEnsureFolder_(archive, owner);
    person = DriveApp.getFolderById(owner.applicantFolderId);
    work = DriveApp.getFolderById(owner.workFolderId);
    general = DriveApp.getFolderById(owner.generalFolderId);
  } else {
    const identity =
      pakText_(applicant.name).toLowerCase().replace(/ё/g, 'е') + '|' + applicant.email;
    const personKey = 'PERSON:' + Utilities.base64Encode(identity, Utilities.Charset.UTF_8);
    let folderId = entity.applicantFolderId;
    if (!folderId && !pakGet_(archive, 'ARCHIVE:' + personKey)) {
      const personId = entity.personId || pakLegacyArchivePersonId_(archive, applicant);
      const legacy = pakGet_(archive, 'ARCHIVE:PERSON:' + Utilities.base64Encode(identity)) ||
        (personId && pakGet_(archive, 'ARCHIVE:PERSONID:' + personId));
      if (legacy) {
        const folder = DriveApp.getFolderById(legacy.data.id);
        if (pakMatchText_(folder.getName()) === pakMatchText_(pakFolderName_(applicant.name))) {
          folderId = legacy.data.id;
        }
      }
    }
    person = pakPathFolder_(archive, root, personKey, applicant.name, folderId);
    const legacyGeneralId = config.role === 'COUNCIL' && (entity.folderLayoutVersion || 0) < 2
      ? oldFolder : '';
    ({ work, general } = pakArchiveTopicFolders_(
      book, archive, person, applicant, entity, legacyGeneralId
    ));
  }
  entity.archiveRootId = root.getId();
  entity.applicantFolderId = person.getId();
  entity.workFolderId = work.getId();
  entity.generalFolderId = general.getId();
  if (config.role === 'SEMINAR') {
    var date = card[PAK_HEADERS.SEMINAR.date];
    var caption =
      (date
        ? Utilities.formatDate(new Date(pakDate_(date)), 'Asia/Novosibirsk', 'dd.MM.yyyy')
        : 'Дата не назначена') +
      ' — ' +
      (pakText_(card[PAK_HEADERS.SEMINAR.kind]) || 'Обычное выступление');
    entity.folderId = pakPathFolder_(
      archive,
      work,
      'EVENT:' + entity.id,
      caption,
      oldFolder
    ).getId();
  } else {
    entity.folderId = general.getId();
  }
  entity.folderLayoutVersion = 3;
  entity.folderFingerprint = fingerprint;
  pakSaveEntity_(book, entity);
  if (config.role === 'SEMINAR') {
    var patch = {};
    patch[PAK_HEADERS.SEMINAR.folder] = DriveApp.getFolderById(entity.folderId).getUrl();
    pakPatch_(book, entity.id, patch);
  }
  return DriveApp.getFolderById(entity.folderId);
}



function pakLegacyArchivePersonId_(book, applicant) {
  const people = book.getSheetByName('Люди');
  if (!people) return '';
  const identity = pakPersonKey_(applicant);
  const legacy = pakRows_(people).find(({ value }) =>
    pakPersonKey_({name: value['ФИО'], email: value.Email}) === identity);
  return legacy?.value.ID || '';
}

function pakDocumentFolder_(book, entityId) {
  var entity = pakEntity_(book, entityId);
  pakEnsureFolder_(book, entity);
  return entity.folderId;
}

function pakRepairArchiveFolders() {
  var message = pakLock_(function () {
    var book = pakOwn_();
    var ids = pakExistingIds_(book);
    var changed = 0;
    var errors = [];
    Object.keys(ids).forEach(function (id) {
      try {
        pakEnsureFolder_(book, pakEntity_(book, id));
        changed++;
      } catch (error) {
        errors.push(id + ': ' + pakError_(error));
      }
    });
    pakJobs_(book, 'DOCUMENT')
      .filter(function (j) {
        return ids[j.entityId];
      })
      .forEach(function (j) {
        try {
          var target = pakDocumentFolder_(book, j.entityId);
          var folder = DriveApp.getFolderById(target);
          [j.data.docId, j.data.pdfId].filter(Boolean).forEach(function (id) {
            DriveApp.getFileById(id).moveTo(folder);
          });
          j.data.folderId = target;
          pakPut_(book, j.id, j.kind, j.entityId, j.state, j.data);
        } catch (error) {
          errors.push(j.id + ': ' + pakError_(error));
        }
      });
    pakJobs_(book, 'MATERIALS')
      .filter(function (j) {
        return ids[j.entityId];
      })
      .forEach(function (j) {
        try {
          var entity = pakEntity_(book, j.entityId);
          var target = DriveApp.getFolderById(entity.generalFolderId);
          var previous = DriveApp.getFolderById(j.data.folderId);
          var versions = previous.getFoldersByName(j.id);
          while (versions.hasNext()) {
            pakMoveFolder_(versions.next(), target);
          }
          j.data.folderId = target.getId();
          pakPut_(book, j.id, j.kind, j.entityId, j.state, j.data);
        } catch (error) {
          errors.push(j.id + ': ' + pakError_(error));
        }
      });
    pakAudit_(book, book.getId(), 'ARCHIVE_REPAIRED', { records: changed, errors: errors });
    return (
      'Обработано записей: ' +
      changed +
      '. Ссылки на документы сохранены.' +
      (errors.length ? '\n\nНе удалось обработать:\n' + errors.join('\n') : '\nОшибок нет.')
    );
  });
  SpreadsheetApp.getUi().alert(message);
  return message;
}



const PAK_SHARED_MATERIALS_FOLDER = 'Общие материалы';

function pakEnsureSharedMaterials_(book, entity) {
  if (!entity.workFolderId) pakEnsureFolder_(book, entity);
  const work = DriveApp.getFolderById(entity.workFolderId);
  const key = 'WORK_MATERIALS:' + work.getId();
  const materials = pakPathFolder_(pakArchiveBook_(book), work, key, PAK_SHARED_MATERIALS_FOLDER);
  if (entity.sharedMaterialsFolderId !== materials.getId()) {
    entity.sharedMaterialsFolderId = materials.getId();
    pakSaveEntity_(book, entity);
  }
  return materials;
}

function pakMoveUploadedMaterials_(folderId, fileIds) {
  if (!fileIds.length) return;
  const folder = DriveApp.getFolderById(folderId);
  pakAssert_(!folder.isTrashed(), 'Папка «Общие материалы» находится в корзине.');
  for (const id of fileIds) {
    const file = DriveApp.getFileById(id);
    pakAssert_(!file.isTrashed(), 'Приложенный файл находится в корзине: ' + file.getName() + '.');
    const parents = file.getParents();
    let alreadyFiled = false;
    while (parents.hasNext() && !alreadyFiled) alreadyFiled = parents.next().getId() === folderId;
    if (!alreadyFiled) file.moveTo(folder);
  }
}

function pakGrantMaterialsRead_(folderId, email) {
  const folder = DriveApp.getFolderById(folderId);
  pakAssert_(!folder.isTrashed(), 'Папка «Общие материалы» находится в корзине.');
  pakAssert_(folder.getName() === PAK_SHARED_MATERIALS_FOLDER, 'Доступ выдаётся только к папке «Общие материалы».');
  const existing = String(folder.getAccess(email));
  if (['VIEW', 'COMMENT', 'EDIT', 'OWNER', 'ORGANIZER', 'FILE_ORGANIZER'].includes(existing)) return;
  pakAssert_(typeof Drive !== 'undefined', 'Для выдачи доступа к материалам подключите Drive API v3.');
  try {
    Drive.Permissions.create({ type: 'user', role: 'reader', emailAddress: email }, folderId, {
      sendNotificationEmail: false, supportsAllDrives: true, fields: 'id'
    });
  } catch (error) {
    throw new Error('Не удалось дать доступ к общим материалам для ' + email + '. ' + pakError_(error));
  }
}

function pakArchiveMaterials() {
  pakLock_(function () {
    var book = pakOwn_();
    const editor = pakOwner_() !== pakConfig_(book).owner;
    var id = pakSelected_(book, { skipFolder: editor });
    var entity = pakEntity_(book, id);
    pakAssert_(entity.generalFolderId || entity.folderId,
      'Папка работы ещё не готова. Выполните ПАК → Заявки и материалы → Зарегистрировать выбранную строку и дождитесь результата.');
    if (!entity.pendingMaterials) {
      entity.pendingMaterials = pakUuid_('MAT');
      pakSaveEntity_(book, entity);
    }
    var key = entity.pendingMaterials;
    var record = pakGet_(book, key);
    if (!record) {
      var applicant = pakIdentity_(book, entity.card);
      var urls =
        applicant.materials.match(/https:\/\/(?:drive|docs)\.google\.com\/[^\s,;<>]+/g) || [];
      var items = [];
      var seen = {};
      pakAssert_(urls.length, 'Для копирования нужны ссылки Google Drive или Google Docs.');
      function add(file) {
        if (seen[file.getId()]) {
          return;
        }
        pakAssert_(
          !/^(video|audio)\//i.test(file.getMimeType()) &&
            file.getMimeType() !== 'application/vnd.google-apps.shortcut',
          'Видео, аудио и ярлыки не копируются этой командой.'
        );
        seen[file.getId()] = true;
        items.push({ id: file.getId(), name: file.getName() });
        pakAssert_(items.length <= 30, 'За один раз копируется не более 30 файлов.');
      }
      urls.forEach(function (url) {
        var target = pakExtractId_(url);
        if (/\/folders\//.test(url)) {
          var files = DriveApp.getFolderById(target).getFiles();
          while (files.hasNext()) {
            add(files.next());
          }
        } else {
          add(DriveApp.getFileById(target));
        }
      });
      pakAssert_(
        items.length,
        'В выбранных папках нет файлов. Укажите папки с файлами непосредственно внутри.'
      );
      record = pakPut_(book, key, 'MATERIALS', id, 'PENDING', {
        items: items,
        copies: {},
        folderId: entity.generalFolderId || entity.folderId
      });
    }
    var data = record.data;
    var parent = DriveApp.getFolderById(data.folderId);
    var folders = parent.getFoldersByName(key);
    var folder = folders.hasNext() ? folders.next() : parent.createFolder(key);
    data.items.forEach(function (item) {
      if (data.copies[item.id]) {
        return;
      }
      var name = item.id + ' — ' + item.name;
      var files = folder.getFilesByName(name);
      var copy = files.hasNext()
        ? files.next()
        : DriveApp.getFileById(item.id).makeCopy(name, folder);
      data.copies[item.id] = copy.getId();
      pakPut_(book, key, 'MATERIALS', id, 'COPYING', data);
    });
    pakPut_(book, key, 'MATERIALS', id, 'DONE', data);
    entity = pakEntity_(book, id);
    entity.pendingMaterials = '';
    pakSaveEntity_(book, entity);
    pakAudit_(book, id, 'MATERIALS_VERSION', {
      id: key,
      url: folder.getUrl(),
      files: data.items.length
    });
    pakToast_('Копии материалов сохранены в отдельной версии.');
  });
}
