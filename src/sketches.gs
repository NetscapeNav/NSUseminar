const PAK_NOTICE_TEMPLATES = {
  council: {
    name: 'Письмо диссовету.md',
    text: 'Тема: {Тема письма}\n\nУважаемый {ФИО}!\n\n{Вступление} {Доклад}\n\n{Реквизиты}\n\n{Аннотация}\n\n{Материалы}\n\nС уважением,\nорганизаторы научного семинара ФИТ НГУ'
  },
  experts: {
    name: 'Письмо экспертам.md',
    text: 'Тема: {Тема письма}\n\nУважаемые коллеги!\n\n{Вступление} {Доклад}\n\n{Реквизиты}\n\n{Аннотация}\n\n{Материалы}\n\nС уважением,\nорганизаторы научного семинара ФИТ НГУ'
  },
  telegram: { name: 'Анонс Telegram.md', text: '{Начало}\n\n{Аннотация}\n\n{Дополнения}' }
};

function pakOpenAnnouncementTemplates() {
  const folder = pakLock_(() => pakInstallAnnouncementTemplates_(pakOwnerOnly_()));
  const ui = SpreadsheetApp.getUi();
  ui.alert('Шаблоны рассылки (Markdown)', folder.getUrl(), ui.ButtonSet.OK);
}

function pakInstallAnnouncementTemplates_(book) {
  const config = pakConfig_(book);
  pakAssert_(config.role === 'SEMINAR', 'Шаблоны рассылки настраиваются в таблице семинаров.');
  const parent = pakTableFolder_(book);
  const name = 'Шаблоны рассылки';
  const existing = parent.getFoldersByName(name);
  const folder = existing.hasNext() ? existing.next() : parent.createFolder(name);
  const ids = { ...config.announcementTemplateIds };
  for (const [key, template] of Object.entries(PAK_NOTICE_TEMPLATES)) {
    if (ids[key]) {
      let file;
      try { file = DriveApp.getFileById(ids[key]); } catch (error) {}
      if (file && !file.isTrashed()) continue;
    }
    const matches = folder.getFilesByName(template.name);
    const file = matches.hasNext()
      ? matches.next() : folder.createFile(template.name, template.text, 'text/markdown');
    ids[key] = file.getId();
  }
  config.announcementTemplateIds = ids;
  pakPut_(book, 'CONFIG', 'CONFIG', '', 'READY', config);
  return folder;
}

function pakCaptureAnnouncementTemplates_(book, plan) {
  if (plan.data.templateSnapshot) return;
  const ids = pakConfig_(book).announcementTemplateIds || {};
  const kinds = plan.data.telegramEnabled ? ['council', 'experts', 'telegram'] : ['council', 'experts'];
  const snapshot = {};
  for (const kind of kinds) {
    const template = PAK_NOTICE_TEMPLATES[kind];
    const file = ids[kind] ? DriveApp.getFileById(ids[kind]) : null;
    pakAssert_(!file || !file.isTrashed(), 'Шаблон «' + template.name + '» находится в корзине.');
    const text = file ? file.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '') : template.text;
    pakAssert_(pakText_(text) && text.length <= 8000, 'Проверьте содержимое шаблона «' + template.name + '».');
    pakRenderNoticeTemplate_(text, pakAnnouncementFields_(plan, kind, '', ''), template.name);
    snapshot[kind] = text;
  }
  plan.data.templateSnapshot = snapshot;
  pakPut_(book, plan.id, plan.kind, plan.entityId, plan.state, plan.data);
}

function pakRenderNoticeTemplate_(template, fields, name) {
  return template.replace(/\{([^{}\n]+)\}/g, (original, key) => {
    pakAssert_(Object.prototype.hasOwnProperty.call(fields, key),
      'В шаблоне «' + name + '» неизвестное поле ' + original + '.');
    return fields[key] || '';
  }).replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

function pakPlainNotice_(markdown) {
  return markdown.replace(/^\s{0,3}#{1,6}\s+/gm, '')
    .replace(/\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)/g, '$1 — $2')
    .replace(/\*\*([^*\n]+)\*\*|__([^_\n]+)__/g, '$1$2')
    .replace(/(^|[\s(])\*([^*\n]+)\*/g, '$1$2')
    .replace(/(^|[\s(])_([^_\n]+)_/g, '$1$2');
}

function pakNoticeHtml_(markdown, telegram) {
  const html = nsuEscapeHtml_(markdown)
    .replace(/^\s{0,3}#{1,6}\s+(.+)$/gm, '<b>$1</b>')
    .replace(/\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2">$1</a>')
    .replace(/\*\*([^*\n]+)\*\*|__([^_\n]+)__/g, '<b>$1$2</b>')
    .replace(/(^|[\s(])\*([^*\n]+)\*/g, '$1<i>$2</i>')
    .replace(/(^|[\s(])_([^_\n]+)_/g, '$1<i>$2</i>');
  return telegram ? html : html.replace(/\n/g, '<br>');
}
