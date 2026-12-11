const PAK_TELEGRAM_CHANNEL_ERROR =
  'Канал этого задания отличается от настроенного или Telegram выключен. Проверьте канал перед повтором.';

const PAK_LEGACY_TELEGRAM_CHANNEL_ERROR =
  'TEST: укажите отдельный testTelegramChat, отличный от рабочего канала.';
const PAK_MAIL_ADDRESS_ERROR = 'Адрес не разрешён для отправки: ';
const PAK_ANNOUNCEMENT_VERSION = 4;
const PAK_MAX_BCC_RECIPIENTS = 49;
const PAK_RECEIPT = 'APPLICATION_RECEIPT';

function pakAnnounce_(book, id) {
  const config = pakConfig_(book);
  const event = pakEntity_(book, id);
  const headers = PAK_HEADERS.SEMINAR;
  pakAssert_(config.role === 'SEMINAR', 'Рассылку запускает руководитель научного семинара.');
  const cancel = event.lifecycle === 'CANCELLED';
  pakAssert_(cancel || pakApproved_(event), 'Сначала предложите и согласуйте актуальную дату.');
  pakSyncCouncilRoster_(book);
  const presence = pakUsePresence_(book, event);
  if (!cancel && !event.presence && config.activeSeminar !== id) {
    const marked = pakDirectory_(book, 'Приглашённые эксперты').some((row) =>
      pakBool_(row['Приглашены на последний семинар']));
    pakAssert_(!marked,
      'Проверьте приглашённых для этой строки: ПАК → Выбрать семинар для отметок, затем разошлите уведомление.');
  }

  const oldPlans = pakJobs_(book, 'PLAN').filter((job) => job.entityId === id && job.data.mode === config.mode);
  const invited = presence.experts.filter((person) => person.invited);
  const commission = event.card[headers.kind] === 'Защита перед экспертной комиссией' && (!cancel || !oldPlans.length)
    ? pakDefenceCommission_(book, event) : [];
  const experts = invited.concat(commission);
  const council = pakDirectory_(book, 'Диссертационный совет').map(pakPerson_);
  const people = pakAnnouncementRecipients_(council, experts, oldPlans.flatMap((job) => job.data.people || []));
  pakAssert_(people.length || config.telegramEnabled, 'Нет адресатов. Заполните состав совета или выберите экспертов.');
  const expertEmails = cancel ? [] : [...new Set(experts.map((person) => person.email))];
  const materialsFolderId = expertEmails.length ? pakEnsureSharedMaterials_(book, event).getId() : '';

  const revision = event.proposal?.revision || 0;
  const key = ['PLAN', id, revision, cancel ? 'CANCEL' : 'ACTIVE', config.mode].join(':');
  let plan = pakGet_(book, key);
  const type = cancel ? 'Отмена' : oldPlans.length ? 'Изменение' : 'Анонс';
  if (!plan) {
    plan = pakPut_(book, key, 'PLAN', id, 'PREPARING', {
      people, expertEmails, materialsFolderId,
      mode: config.mode, telegramEnabled: config.telegramEnabled,
      cancel, fingerprint: pakFingerprint_(event), revision,
      notice: pakAnnouncementNotice_(book, event, type)
    });
  }
  const recipients = pakAnnouncementRecipients_([], people, plan.data.people);
  if (!plan.data.notice) {
    plan.data.notice = pakAnnouncementNotice_(book, event, pakAnnouncementType_(plan));
  }
  plan.data.expertEmails = expertEmails;
  plan.data.materialsFolderId = materialsFolderId;
  if (plan.state !== 'QUEUED' || recipients.length !== plan.data.people.length) {
    plan.data.people = recipients;
    pakPut_(book, key, 'PLAN', id, 'PREPARING', plan.data);
    for (const recipient of recipients) {
      const jobId = key + ':' + recipient.email;
      if (pakGet_(book, jobId)) continue;
      const data = pakAnnouncementDelivery_(plan, 'MAIL', recipient.email);
      pakPut_(book, jobId, 'MAIL', id, 'PENDING', data);
    }
    if (config.telegramEnabled && plan.data.telegramEnabled !== false && !pakGet_(book, key + ':TG')) {
      const data = pakAnnouncementDelivery_(plan, 'TELEGRAM');
      pakPut_(book, key + ':TG', 'TELEGRAM', id, 'PENDING', { ...data, chat: config.telegramChat });
    }
    pakPut_(book, key, 'PLAN', id, 'QUEUED', plan.data);
    pakPatch_(book, id, { [headers.status]: 'Рассылка поставлена в очередь' });
  }
  pakAudit_(book, id, 'ANNOUNCEMENT', { plan: key, recipients: recipients.length });
  if (PAK_AFTER_COMMIT) PAK_AFTER_COMMIT.push(() => pakSendAnnouncementNow_(book, id, key));
}

function pakSendAnnouncementNow_(book, entityId, planId) {
  try {
    const pending = pakPendingDeliveries_(book).filter((job) =>
      job.data.planId === planId && job.state === 'PENDING');
    if (!pending.length) return;
    pakProcessDeliveries_(book, pending, Date.now() + 45000);
    pakLock_(() => pakUpdateDeliveryStatuses_(book, entityId));
  } catch (error) {
    console.warn('Рассылка: ' + pakError_(error));
  }
}

function pakAnnouncementText_(value) {
  return pakText_(value).replace(/(?:https?:\/\/|www\.)[^\s<>]+/gi, '').replace(/[ \t]+/g, ' ').trim();
}

function pakAnnouncementType_(plan) {
  if (plan.data.cancel) return 'Отмена';
  return pakText_(plan.data.title).startsWith('Изменение') ? 'Изменение' : 'Анонс';
}

function pakAnnouncementNotice_(book, event, type) {
  const h = PAK_HEADERS.SEMINAR;
  const applicant = pakIdentity_(book, event.card);
  const rawLink = pakText_(event.card[h.meeting]);
  const link = /^https?:\/\/[^\s<>]+$/i.test(rawLink) &&
    !/^https?:\/\/(?:drive|docs)\.google\.com(?:[/:?#]|$)/i.test(rawLink) ? rawLink : '';
  return {
    type, date: pakWhen_(event.card[h.date]),
    room: pakAnnouncementText_(event.card[h.room]),
    link, name: pakAnnouncementText_(applicant.name),
    topic: pakAnnouncementText_(applicant.title), organization: pakAnnouncementText_(applicant.organization),
    supervisors: pakAnnouncementText_(applicant.supervisors), abstract: pakAnnouncementText_(applicant.annotation),
    kind: pakAnnouncementText_(event.card[h.kind])
  };
}

function pakShortAnnouncementText_(value, limit) {
  return value.length > limit ? value.slice(0, limit - 1).trimEnd() + '…' : value;
}

function pakAnnouncementRecipients_(council, experts, previous) {
  const recipients = new Map();
  function add(person, councilMember, current) {
    const email = pakEmail_(person.email);
    if (!person.name && !email) return;
    pakAssert_(person.name && pakValidEmail_(email), 'Проверьте ФИО и email: ' + (person.name || email));
    const earlier = recipients.get(email);
    if (!earlier) recipients.set(email, { ...person, email, isCouncil: councilMember });
    else if (current && councilMember) earlier.isCouncil = true;
  }
  council.forEach((person) => add(person, true, true));
  experts.forEach((person) => add(person, !!person.isCouncil, true));
  previous.forEach((person) => add(person, !!person.isCouncil, false));
  return [...recipients.values()];
}

function pakAnnouncementFields_(plan, audience, name, materials) {
  const notice = plan.data.notice;
  const cancel = notice.type === 'Отмена';
  const presenter = notice.name + (notice.organization ? ' (' + notice.organization + ')' : '');
  const heading = notice.type === 'Анонс' ? 'Научный семинар ФИТ НГУ' : notice.type + ' научного семинара ФИТ НГУ';
  const invitation = cancel ? 'Сообщаем, что научный семинар ФИТ НГУ отменён.'
    : notice.type === 'Изменение' ? 'Сообщаем об изменении в расписании научного семинара ФИТ НГУ.'
    : 'Приглашаем вас на научный семинар ФИТ НГУ.';
  const talk = cancel ? 'В программе был заявлен доклад «' + notice.topic + '». Докладчик — ' + presenter + '.'
    : 'С докладом «' + notice.topic + '» выступит ' + presenter + '.';
  const link = !cancel ? notice.link : '';
  const fields = {
    'Тема письма': heading + ' — ' + notice.name,
    'Докладчик': notice.name, 'Организация': notice.organization, 'Тема': notice.topic,
    'Вступление': invitation, 'Доклад': talk, 'Дата': notice.date,
    'Аудитория': cancel ? '' : notice.room, 'Ссылка на конференцию': link,
    'Формат': notice.kind, 'Аннотация': !cancel && notice.abstract
      ? (audience === 'telegram' ? notice.abstract : 'Аннотация\n' + notice.abstract) : '',
    'Реквизиты': [
      notice.date && (cancel ? 'Запланированное время: ' : 'Дата и время: ') + notice.date + ' (по Новосибирску)',
      !cancel && notice.room && 'Место проведения: ' + notice.room,
      link && 'Ссылка для подключения: ' + link,
      !cancel && notice.supervisors && 'Научное руководство: ' + notice.supervisors,
      !cancel && notice.kind && 'Формат: ' + notice.kind
    ].filter(Boolean).join('\n')
  };
  if (audience === 'telegram') {
    Object.assign(fields, pakTelegramNoticeFields_(notice));
  } else {
    fields['Материалы'] = materials ? 'Общие материалы работы для экспертизы:\n' + materials : '';
    fields['Ссылка на материалы'] = materials;
    if (audience === 'council') fields['ФИО'] = pakAnnouncementText_(name);
  }
  return fields;
}

function pakAnnouncementDelivery_(plan, kind, email) {
  const notice = plan.data.notice;
  const base = { planId: plan.id, mode: plan.data.mode, announcementVersion: PAK_ANNOUNCEMENT_VERSION };
  const person = (plan.data.people || []).find((candidate) => candidate.email === email);
  const audience = kind === 'TELEGRAM' ? 'telegram' : person?.isCouncil ? 'council' : 'experts';
  const template = PAK_NOTICE_TEMPLATES[audience];
  const materialsFolderId = kind === 'MAIL' && notice.type !== 'Отмена' &&
    (plan.data.expertEmails || []).includes(email) ? plan.data.materialsFolderId : '';
  const materials = materialsFolderId ? DriveApp.getFolderById(materialsFolderId).getUrl() : '';
  const fields = pakAnnouncementFields_(plan, audience, person?.name, materials);
  const markdown = pakRenderNoticeTemplate_(plan.data.templateSnapshot?.[audience] || template.text,
    fields, template.name);
  if (kind === 'TELEGRAM') {
    const formatted = pakNoticeHtml_(markdown, true);
    const text = pakPlainNotice_(markdown);
    if (formatted === nsuEscapeHtml_(text)) return { ...base, text, parseMode: '' };
    return { ...base, text: formatted, plainText: text, parseMode: 'HTML' };
  }

  const subjectLine = markdown.match(/^Тема:[ \t]*([^\n]+)\n*/);
  const body = subjectLine ? markdown.slice(subjectLine[0].length).trim() : markdown;
  return {
    ...base, to: email, audience,
    subject: subjectLine ? pakPlainNotice_(subjectLine[1]) : fields['Тема письма'],
    body: pakPlainNotice_(body), htmlBody: pakNoticeHtml_(body, false),
    materialsFolderId: materialsFolderId || ''
  };
}

function pakTelegramNoticeFields_(notice) {
  const cancel = notice.type === 'Отмена';
  const short = pakShortAnnouncementText_;
  const kind = notice.kind === 'Предзащита' ? 'Предварительная защита диссертации' : notice.kind;
  const schedule = [pakTelegramDate_(notice.date), !cancel && short(notice.room, 180)].filter(Boolean).join(', ');
  const heading = cancel ? 'Семинар отменён' : notice.type === 'Изменение' ? 'Изменение расписания семинара' : '';
  const opening = [
    heading, schedule, short(kind, 90), short(notice.name, 120) +
      (notice.organization ? ' (' + short(notice.organization, 140) + ')' : ''),
    '«' + short(notice.topic, 320) + '»'
  ].filter(Boolean).join('\n');
  const ending = [
    !cancel && notice.supervisors && 'Научное руководство: ' + short(notice.supervisors, 200),
    !cancel && notice.link && 'Ссылка для дистанционного подключения:\n' + notice.link
  ].filter(Boolean).join('\n\n');
  const remaining = Math.max(0, 4096 - opening.length - ending.length - 4);
  const abstract = !cancel && remaining > 1 ? short(notice.abstract, remaining) : '';
  return { 'Начало': opening, 'Аннотация': abstract, 'Дополнения': ending };
}

function pakTelegramDate_(date) {
  const parts = date.match(/^(\d{2})\.(\d{2})\.(\d{4}) (\d{2}:\d{2})$/);
  if (!parts) return date;
  const [, day, month, year, time] = parts;
  const months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
    'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const weekdays = ['воскресенье', 'понедельник', 'вторник', 'среда',
    'четверг', 'пятница', 'суббота'];
  const weekday = new Date(Date.UTC(Number(year), Number(month) - 1, Number(day))).getUTCDay();
  return Number(day) + ' ' + months[Number(month) - 1] + ' (' + weekdays[weekday] + '), ' + time;
}

function pakRefreshAnnouncement_(book, job) {
  if (job.data.purpose === PAK_RECEIPT) return null;
  const plan = pakGet_(book, job.data.planId);
  if (!plan) return null;
  if (!plan.data.notice) {
    const event = pakEntity_(book, job.entityId);
    plan.data.notice = pakAnnouncementNotice_(book, event, pakAnnouncementType_(plan));
  }
  pakCaptureAnnouncementTemplates_(book, plan);
  Object.assign(job.data, pakAnnouncementDelivery_(plan, job.kind, job.data.to));
  return plan;
}

function pakQueueApplicationReceipt_(book, entity, applicant) {
  const config = pakConfig_(book);
  const id = PAK_RECEIPT + ':' + entity.id;
  let job = pakGet_(book, id);
  if (!job) {
    const folderId = entity.sharedMaterialsFolderId;
    pakAssert_(folderId, 'Для заявки не найдена папка «Общие материалы».');
    const url = DriveApp.getFolderById(folderId).getUrl();
    const senderName = config.role === 'COUNCIL' ? 'Диссертационный совет НГУ' : 'Научный семинар ФИТ НГУ';
    const body = [
      'Здравствуйте, ' + applicant.name + '!',
      'Мы получили вашу заявку по теме «' + applicant.title + '».',
      'Общие материалы по этой работе доступны в папке:\n' + url,
      'С уважением,\n' + senderName
    ].join('\n\n');
    job = pakPut_(book, id, 'MAIL', entity.id, 'PENDING', {
      purpose: PAK_RECEIPT, mode: config.mode, to: applicant.email, senderName,
      subject: 'Заявка получена — ' + applicant.title.replace(/[\r\n]+/g, ' '),
      body, materialsFolderId: folderId
    });
  }
  if (job.state === 'PENDING' && PAK_AFTER_COMMIT) {
    PAK_AFTER_COMMIT.push(() => pakProcessDelivery_(book, job));
  }
}

function pakDeliveryCurrent_(book, job) {
  const config = pakConfig_(book);
  if (job.data.purpose === PAK_RECEIPT) {
    const entity = pakGet_(book, 'E:' + job.entityId);
    return config.mode === job.data.mode && entity &&
      entity.data.sharedMaterialsFolderId === job.data.materialsFolderId && pakExistingIds_(book)[job.entityId];
  }
  var plan = pakGet_(book, job.data.planId);
  var entity = pakEntity_(book, job.entityId);
  return (
    config.mode === job.data.mode &&
    plan &&
    plan.data.fingerprint === pakFingerprint_(entity) &&
    (plan.data.cancel
      ? entity.lifecycle === 'CANCELLED'
      : entity.lifecycle !== 'CANCELLED' && pakApproved_(entity))
  );
}

function pakPendingDeliveries_(book) {
  return pakJobs_(book, 'MAIL')
    .concat(pakJobs_(book, 'TELEGRAM'))
    .filter((job) => ['PENDING', 'QUOTA_WAIT', 'SENDING'].includes(job.state))
    .sort(
      (left, right) =>
        Number(left.state === 'QUOTA_WAIT') - Number(right.state === 'QUOTA_WAIT') ||
        String(left.updated).localeCompare(String(right.updated))
    );
}

function pakClaimDeliveryBatch_(book, jobId) {
  const job = pakGet_(book, jobId);
  if (!job || !['SENDING', 'PENDING', 'QUOTA_WAIT'].includes(job.state)) return;
  if (job.state === 'SENDING') {
    if (Date.now() < (job.data.leaseUntil || 0)) return;
    job.data.error = 'Исход предыдущей отправки неизвестен. Проверьте вручную через меню.';
    pakPut_(book, job.id, job.kind, job.entityId, 'REVIEW', job.data);
    return;
  }
  const config = pakConfig_(book);
  try {
    if (!pakDeliveryCurrent_(book, job)) {
      pakPut_(book, job.id, job.kind, job.entityId, 'SUPERSEDED', job.data);
      return;
    }
    if (config.mode === 'DRY_RUN') {
      pakPut_(book, job.id, job.kind, job.entityId, 'SIMULATED', job.data);
      return;
    }
    if (config.mode === 'TEST' && job.kind === 'MAIL') {
      pakAssert_(config.testEmails.includes(job.data.to), PAK_MAIL_ADDRESS_ERROR + job.data.to);
    }
    const quota = job.kind === 'MAIL' ? MailApp.getRemainingDailyQuota() : 0;
    if (job.kind === 'MAIL' && quota < 1) {
      pakPut_(book, job.id, job.kind, job.entityId, 'QUOTA_WAIT', job.data);
      return;
    }
    const plan = pakRefreshAnnouncement_(book, job);
    if (job.kind === 'TELEGRAM') {
      pakAssert_(
        config.telegramEnabled && config.telegramChat && config.telegramChat === job.data.chat,
        PAK_TELEGRAM_CHANNEL_ERROR
      );
      pakAssert_((job.data.plainText || job.data.text).length <= 4096, 'Сообщение Telegram длиннее 4096 символов.');
      pakAssert_(
        PropertiesService.getScriptProperties().getProperty('PAK_TELEGRAM_TOKEN'),
        'Задайте PAK_TELEGRAM_TOKEN в свойствах проекта.'
      );
    }
    const jobs = pakSelectDeliveryBatch_(book, job, config, quota, plan);
    return { jobs: jobs.map((pending) => pakMarkDeliverySending_(book, pending)), sender: config.owner };
  } catch (error) {
    job.data.error = pakError_(error);
    pakPut_(book, job.id, job.kind, job.entityId, 'REVIEW', job.data);
  }
}

function pakMarkDeliverySending_(book, job) {
  const field = job.kind === 'MAIL' ? 'subject' : 'text';
  job.data[field] = pakWithoutDemoPrefix_(job.data[field]);
  job.data.attempt = pakUuid_('SEND');
  job.data.leaseUntil = Date.now() + 10 * 60000;
  return pakPut_(book, job.id, job.kind, job.entityId, 'SENDING', job.data);
}

function pakSelectDeliveryBatch_(book, first, config, quota, plan) {
  const jobs = [first];
  const data = first.data;
  if (first.kind !== 'MAIL' || data.purpose === PAK_RECEIPT || data.audience === 'council' || !plan ||
      data.announcementVersion !== PAK_ANNOUNCEMENT_VERSION) return jobs;

  const allowed = config.mode === 'TEST' ? new Set(config.testEmails) : null;
  if (!config.owner || (allowed && !allowed.has(config.owner))) return jobs;

  const limit = Math.min(PAK_MAX_BCC_RECIPIENTS, quota - 1);
  if (limit < 2) return jobs;
  const matching = pakJobs_(book, 'MAIL').filter((job) => {
    const candidate = job.data;
    return job.id !== first.id && job.entityId === first.entityId &&
      ['PENDING', 'QUOTA_WAIT'].includes(job.state) &&
      candidate.purpose !== PAK_RECEIPT && candidate.planId === data.planId &&
      candidate.mode === data.mode && (!allowed || allowed.has(candidate.to));
  });
  const addresses = new Set([data.to]);
  for (const job of matching) {
    if (jobs.length >= limit) break;
    if (addresses.has(job.data.to)) continue;
    const rendered = pakAnnouncementDelivery_(plan, 'MAIL', job.data.to);
    if (rendered.audience === 'council' || rendered.subject !== data.subject ||
        rendered.body !== data.body || rendered.htmlBody !== data.htmlBody ||
        rendered.materialsFolderId !== data.materialsFolderId) continue;
    Object.assign(job.data, rendered);
    addresses.add(job.data.to);
    jobs.push(job);
  }
  return jobs;
}

function pakSendMailBatch_(jobs, sender, failures) {
  const ready = jobs.filter((job) => {
    try {
      if (job.data.materialsFolderId) pakGrantMaterialsRead_(job.data.materialsFolderId, job.data.to);
      return true;
    } catch (error) {
      failures.set(job.id, pakError_(error));
      return false;
    }
  });
  if (!ready.length) return;
  const first = ready[0].data;
  const message = {
    to: first.to,
    subject: first.subject,
    body: first.body,
    name: first.senderName || 'Научный семинар ФИТ НГУ'
  };
  if (first.htmlBody) message.htmlBody = first.htmlBody;
  if (ready.length > 1) {
    message.to = sender;
    message.bcc = ready.map((job) => job.data.to).filter((email) => email !== sender).join(',');
  }
  try {
    MailApp.sendEmail(message);
  } catch (error) {
    const failure = pakError_(error);
    ready.forEach((job) => failures.set(job.id, failure));
  }
}

function pakProcessDelivery_(book, pending) {
  const batch = pakLock_(() => pakClaimDeliveryBatch_(book, pending.id));
  if (!batch) return [];
  const { jobs, sender } = batch;
  const failures = new Map();
  const first = jobs[0];
  if (first.kind === 'MAIL') {
    pakSendMailBatch_(jobs, sender, failures);
  } else {
    try {
      pakSendTelegram_(first.data);
    } catch (error) {
      failures.set(first.id, pakError_(error));
    }
  }
  pakLock_(() => {
    for (const job of jobs) {
      const current = pakGet_(book, job.id);
      if (!current || current.state !== 'SENDING' || current.data.attempt !== job.data.attempt)
        continue;
      const failure = failures.get(job.id);
      if (failure) current.data.error = failure;
      else delete current.data.error;
      pakPut_(book, job.id, job.kind, job.entityId, failure ? 'REVIEW' : 'SENT', current.data);
    }
  });
  return jobs.map((job) => job.id);
}

function pakProcessDeliveries_(book, deliveries, until) {
  const handled = new Set();
  for (const delivery of deliveries) {
    if (Date.now() >= until) return false;
    if (handled.has(delivery.id)) continue;
    for (const id of pakProcessDelivery_(book, delivery)) handled.add(id);
  }
  return true;
}

function pakReviewDeliveries() {
  var book = pakOwn_();
  var config = pakConfig_(book);
  var id = pakSelected_(book, { skipFolder: true });
  var jobs = pakJobs_(book, 'MAIL')
    .concat(pakJobs_(book, 'TELEGRAM'))
    .filter(function (j) {
      return j.entityId === id && j.state === 'REVIEW';
    });
  var ui = SpreadsheetApp.getUi();
  if (!jobs.length) {
    ui.alert('Неопределённых отправок нет.');
    return;
  }
  jobs.slice(0, 10).forEach(function (job) {
    var a = ui.prompt(
      'Проверка отправки: ' + (job.data.to || 'Telegram ' + job.data.chat),
      pakDeliveryErrorText_(job.data.error) +
        (job.kind === 'TELEGRAM' && config.mode !== 'DRY_RUN' && config.mode === job.data.mode
          ? '\nКанал при повторе: ' + config.telegramChat
          : '') +
        '\nВведите ОТПРАВЛЕНО, ОТМЕНА или ПОВТОР (возможен дубль):',
      ui.ButtonSet.OK_CANCEL
    );
    if (a.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    var state = { ОТПРАВЛЕНО: 'SENT', ОТМЕНА: 'CANCELLED', ПОВТОР: 'PENDING' }[
      pakText_(a.getResponseText())
    ];
    pakAssert_(state, 'Неизвестное решение.');
    pakLock_(function () {
      const current = pakGet_(book, job.id);
      if (!current || current.state !== 'REVIEW') return;
      if (state === 'PENDING' && current.kind === 'TELEGRAM') {
        const settings = pakConfig_(book);
        pakAssert_(
          settings.mode !== 'DRY_RUN' &&
            settings.mode === config.mode &&
            settings.mode === current.data.mode &&
            settings.telegramEnabled &&
            settings.telegramChat &&
            config.telegramChat === settings.telegramChat &&
            pakDeliveryCurrent_(book, current),
          'Параметры рассылки изменились. Проверьте актуальный анонс и канал.'
        );
        current.data.chat = settings.telegramChat;
      }
      pakPut_(book, current.id, current.kind, current.entityId, state, current.data);
    });
  });
}

function pakSendTelegram_(message) {
  var token = PropertiesService.getScriptProperties().getProperty('PAK_TELEGRAM_TOKEN');
  var response = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: message.chat, text: message.text,
      ...(message.parseMode ? { parse_mode: message.parseMode } : {}) }),
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  let reply;
  try {
    reply = JSON.parse(response.getContentText());
  } catch (error) {
    throw new Error('Telegram ' + message.chat + ', HTTP ' + status + ': нечитаемый ответ.');
  }
  pakAssert_(
    status === 200 && reply && reply.ok,
    'Telegram ' +
      message.chat +
      ', HTTP ' +
      status +
      ': ' +
      ((reply && reply.description) || 'доставка не подтверждена')
  );
}

function pakUpdateDeliveryStatuses_(book, entityId) {
  var byEntity = {};
  var existing = pakExistingIds_(book);
  pakJobs_(book, 'MAIL')
    .concat(pakJobs_(book, 'TELEGRAM'))
    .forEach(function (j) {
      if (j.data.purpose === PAK_RECEIPT || (entityId && entityId !== j.entityId) || !existing[j.entityId]) {
        return;
      }
      if (!byEntity[j.entityId]) {
        byEntity[j.entityId] = {};
      }
      byEntity[j.entityId][j.state] = (byEntity[j.entityId][j.state] || 0) + 1;
    });
  Object.keys(byEntity).forEach(function (id) {
    var x = {};
    x[PAK_HEADERS.SEMINAR.status] = Object.keys(byEntity[id])
      .map(function (k) {
        return k + ': ' + byEntity[id][k];
      })
      .join('; ');
    pakPatch_(book, id, x);
  });
}

const PAK_DELIVERY_LABELS = {
  PENDING: 'В очереди',
  QUOTA_WAIT: 'Ожидает лимита отправки',
  SENDING: 'Отправляется',
  SENT: 'Отправлено',
  REVIEW: 'Нужно проверить',
  SUPERSEDED: 'Заменено новым анонсом',
  CANCELLED: 'Отменено',
  SIMULATED: 'Пробный запуск'
};

function pakShowDeliveries() {
  const book = pakOwn_();
  const row = pakSelectedRow_(book);
  const id = pakRead_(pakMain_(book), row)[PAK_ID];
  const jobs = pakJobs_(book, 'MAIL').concat(pakJobs_(book, 'TELEGRAM'))
    .filter((job) => job.entityId === id);
  const plans = new Map(pakJobs_(book, 'PLAN').filter((job) => job.entityId === id)
    .map((job) => [job.id, job.data]));
  const lines = jobs.map((job) => {
    const revision = plans.get(job.data.planId)?.revision ?? '?';
    const destination = job.kind === 'MAIL' ? job.data.to : 'Telegram ' + job.data.chat;
    const status = PAK_DELIVERY_LABELS[job.state] || job.state;
    const label = job.data.purpose === PAK_RECEIPT ? 'Письмо по заявке' : 'Версия ' + revision;
    return label + ' · ' + pakModeLabel_(job.data.mode) + ' · ' + destination + ' — ' + status +
      (job.state === 'REVIEW' && job.data.error ? '\n' + pakDeliveryErrorText_(job.data.error) : '');
  });
  const ui = SpreadsheetApp.getUi();
  ui.alert('Отправки по выбранной строке',
    lines.join('\n\n') || 'Для этой строки ещё нет заданий рассылки.', ui.ButtonSet.OK);
}


function pakDeliveryErrorText_(error) {
  if (error === PAK_LEGACY_TELEGRAM_CHANNEL_ERROR) return PAK_TELEGRAM_CHANNEL_ERROR;
  return pakWithoutDemoPrefix_(error).replace(/^email не разрешён: /, PAK_MAIL_ADDRESS_ERROR);
}

function pakRetryUnsentTestNotifications() {
  var lock = LockService.getScriptLock();
  var message;
  if (!lock.tryLock(30000)) {
    message =
      'Сейчас работает другой обработчик ПАК. Повторная отправка этим запуском не начата. ' +
      'В Apps Script откройте «Выполнения», дождитесь окончания запуска со статусом «Выполняется» ' +
      'и затем запустите эту функцию один раз.';
    SpreadsheetApp.getUi().alert(message);
    return message;
  }
  try {
    var book = pakOwn_();
    var config = pakConfig_(book);
    pakAssert_(config.role === 'SEMINAR', 'Запустите функцию в проекте таблицы семинаров.');
    pakAssert_(config.mode === 'TEST', 'Включите демонстрационный режим и примените настройки.');
    var id = pakSelected_(book);
    const telegramErrors = new Set([PAK_TELEGRAM_CHANNEL_ERROR, PAK_LEGACY_TELEGRAM_CHANNEL_ERROR]);
    var jobs = pakJobs_(book, 'MAIL')
      .concat(pakJobs_(book, 'TELEGRAM'))
      .filter(function (j) {
        if (
          j.entityId !== id ||
          j.data.mode !== 'TEST' ||
          ['REVIEW', 'CANCELLED'].indexOf(j.state) < 0
        ) {
          return false;
        }
        if (
          j.kind === 'MAIL' ? !pakDeliveryErrorText_(j.data.error).startsWith(PAK_MAIL_ADDRESS_ERROR)
            : !telegramErrors.has(j.data.error)
        ) {
          return false;
        }
        return pakDeliveryCurrent_(book, j);
      });
    pakAssert_(
      jobs.length,
      'Для выбранной строки нет отправок, остановленных настройками демонстрационного режима. Уже отправленные и отправки с неизвестным исходом не повторяются.'
    );

    var skipped = [];
    jobs = jobs.filter(function (j) {
      if (j.kind === 'MAIL' && config.testEmails.indexOf(j.data.to) < 0) {
        skipped.push(
          j.data.to + ': ПРОПУЩЕНО — адреса нет в списке разрешённых; письмо не отправлено.'
        );
        return false;
      }
      return true;
    });
    jobs.forEach(function (j) {
      if (j.kind === 'TELEGRAM') {
        pakAssert_(config.telegramEnabled, 'Включите telegramEnabled и примените настройки.');
        pakAssert_(
          config.telegramChat,
          'Задайте telegramChat в таблице семинаров и примените настройки.'
        );
        pakAssert_(
          PropertiesService.getScriptProperties().getProperty('PAK_TELEGRAM_TOKEN'),
          'В свойствах проекта ТАБЛИЦЫ СЕМИНАРОВ нет PAK_TELEGRAM_TOKEN.'
        );
      }
    });
    jobs.forEach(function (j) {
      var previous = { state: j.state, error: j.data.error, chat: j.data.chat || '' };
      if (j.kind === 'TELEGRAM') {
        j.data.chat = config.telegramChat;
      }
      delete j.data.error;
      pakPut_(book, j.id, j.kind, j.entityId, 'PENDING', j.data);
      pakAudit_(book, id, 'TEST_DELIVERY_RETRY', { jobId: j.id, previous: previous });
    });
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
  jobs.forEach((job) => pakProcessDelivery_(book, job));
  pakLock_(() => pakUpdateDeliveryStatuses_(book, id));
  var lines = jobs.map(function (j) {
    var current = pakGet_(book, j.id);
    return (
      (j.kind === 'MAIL' ? j.data.to : 'Telegram ' + current.data.chat) +
      ': ' +
      current.state +
      (current.data.error ? '\n' + pakDeliveryErrorText_(current.data.error) : '')
    );
  });
  message = lines.concat(skipped).join('\n\n');
  SpreadsheetApp.getUi().alert(message);
  return message;
}
