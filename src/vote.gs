function pakStartVote_(book, id, stage) {
  var config = pakConfig_(book);
  var entity = pakEntity_(book, id);
  var headers = PAK_HEADERS.SEMINAR;
  pakAssert_(
    config.mode !== 'DRY_RUN',
    'В режиме без отправки ADoodle отключён. Для прогона включите демонстрационный режим и задайте разрешённые адреса.'
  );
  if (pakUnfinishedVotes_(book, id).some((job) => job.data.stage === stage)) {
    const error = new Error('На этом этапе уже есть тур. Откройте ПАК → Восстановление → Проверить / восстановить тур и выберите этап.');
    error.pakKeepRowStatus = true;
    throw error;
  }
  let { roster, presence } = pakVoteParticipants_(book, config, entity, stage);
  var voteId = pakUuid_('V');
  var start = Math.ceil(Date.now() / 60000) * 60000 + 60000;
  var kind = stage === 'SEMINAR' ? entity.card[headers.kind] : PAK_VOTES[stage].label;
  var snapshot = {
    id: entity.id,
    folderId: entity.folderId,
    workId: entity.workId || '',
    workBookId: entity.workBookId || '',
    card: entity.card,
    protocolDetails: entity.protocolDetails || {}
  };
  roster = roster.map(function (p) {
    return { name: p.name, email: p.email };
  });
  if (presence) {
    var compact = {};
    Object.keys(presence).forEach(function (k) {
      compact[k] = presence[k]
        .filter(function (p) {
          return p.present;
        })
        .map(function (p) {
          return { name: p.name, email: p.email, degree: p.degree, ran: p.ran, present: true };
        });
    });
    presence = compact;
  }
  var vote = {
    stage: stage,
    round: pakJobs_(book, 'VOTE').filter((job) => job.entityId === id && job.data.stage === stage).length + 1,
    mode: config.mode,
    entity: snapshot,
    roster: roster,
    presence: presence,
    marker: 'PAK' + voteId.replace(/-/g, '').slice(-12),
    created: pakNow_(),
    errors: 0
  };
  vote.ad = {
    title: kind + ' · ' +
      pakIdentity_(book, entity.card).name.slice(0, 60) + ' [' + vote.marker + ']',
    author: config.owner,
    question: nsuEscapeHtml_(
      kind +
        ': ' +
        pakIdentity_(book, entity.card).name +
        ' — ' +
        pakIdentity_(book, entity.card).title
    ),
    voters: roster.map(function (p) {
      return p.email;
    }),
    observer:
      config.observerEmail +
      (roster.some(function (p) {
        return p.email === config.owner;
      }) || config.owner === config.observerEmail
        ? ''
        : '\n' + config.owner),
    timezone: 'Asia/Novosibirsk',
    start: new Date(start).toISOString(),
    end: new Date(start + config.votingMinutes * 60000).toISOString(),
    choices: ['За', 'Против', 'Воздержался']
  };
  pakPut_(book, voteId, 'VOTE', id, 'PREPARING', vote);
  if (stage === 'SEMINAR') {
    entity = pakEntity_(book, id);
    entity.latestVote = voteId;
    pakSaveEntity_(book, entity);
    var clear = {};
    [headers.yes, headers.no, headers.abstain].forEach(function (n) {
      clear[n] = '';
    });
    pakPatch_(book, id, clear);
  }
  pakVoteStatus_(book, { id: voteId, entityId: id, data: vote }, 'Подготовка ADoodle');
  const dispatch = () => pakDispatchVote_(book, id, voteId, start, vote);
  if (PAK_AFTER_COMMIT) PAK_AFTER_COMMIT.push(dispatch);
  else dispatch();
  pakAudit_(book, id, 'VOTE_CREATED', {
    voteId: voteId,
    stage: stage,
    roster: roster,
    mode: config.mode
  });
  return voteId;
}

function pakVoteParticipants_(book, config, entity, stage) {
  const headers = PAK_HEADERS.SEMINAR;
  let roster = [];
  let presence = null;
  if (stage === 'SEMINAR') {
    pakAssert_(config.role === 'SEMINAR', 'Голосование семинара запускает руководитель научного семинара.');
    pakAssert_(
      entity.card[headers.kind] !== 'Предзащита',
      'Итоги открытой предзащиты вносит руководитель научного семинара в За / Против / Воздержались. Тайное утверждение запускается в таблице работ.'
    );
    pakSyncCouncilRoster_(book);
    if (entity.card[headers.kind] === 'Защита перед экспертной комиссией') {
      const commission = pakDefenceCommission_(book, entity);
      const attendance = pakReadApprovedCommissionAttendance_(book, entity, commission);
      const attendees = new Set(attendance.map(pakPersonKey_));
      roster = commission.filter((person) => attendees.has(pakPersonKey_(person)));
      pakAssert_(
        roster.length >= Math.ceil((commission.length * 2) / 3),
        'Присутствует менее 2/3 состава комиссии. Проверьте флажки нужной защиты на листе «Утверждённая экспертная комиссия».'
      );
      if (!pakPresenceFrozen_(entity)) {
        pakSaveCommissionAttendance_(book, entity, attendance);
      }
      presence = pakUsePresence_(book, entity);
    } else {
      presence = pakUsePresence_(book, entity);
      roster = presence.council.filter((person) => person.present)
        .concat(presence.experts.filter((person) => person.present && person.voter));
    }
  } else {
    pakAssert_(config.role === 'COUNCIL' && PAK_VOTES[stage], 'Неизвестный этап.');
    roster = pakDirectory_(book, 'Состав диссертационного совета').map(pakPerson_);
    presence = pakCouncilPresence_(roster);
  }
  const voters = pakRequireVotingEmails_(roster, 'тайного голосования');
  roster = [...new Map(voters.map((person) => [person.email, person])).values()];
  pakAssert_(roster.length > 0 && roster.length <= 150, 'Нужно от 1 до 150 голосующих.');
  pakAssert_(
    pakValidEmail_(config.observerEmail),
    'Укажите отдельный observerEmail в PAK_OPTIONS и примените настройки.'
  );
  pakAssert_(
    !roster.some(function (p) {
      return p.email === config.observerEmail;
    }),
    'Наблюдатель не должен входить в состав голосующих.'
  );
  if (config.mode === 'TEST') {
    roster
      .map(function (p) {
        return p.email;
      })
      .concat([config.owner, config.observerEmail])
      .forEach(function (email) {
        pakAssert_(
          config.testEmails.indexOf(email) >= 0,
          'Адрес не разрешён для голосования в демонстрационном режиме: ' + email
        );
      });
  }
  return { roster, presence };
}

function pakRequireVotingEmails_(roster, purpose) {
  const people = roster
    .filter((person) => person.name || person.email)
    .map((person) => ({ ...person, email: pakEmail_(person.email) }));
  const missing = people.filter((person) => !person.email);
  const invalid = people.filter((person) => person.email && !pakValidEmail_(person.email));
  const names = (list) => list.slice(0, 5).map((person) => person.name || 'строка без ФИО').join(', ') +
    (list.length > 5 ? ' и ещё ' + (list.length - 5) : '');
  pakAssert_(!missing.length, 'Укажите email для ' + purpose + ': ' + names(missing) + '.');
  pakAssert_(!invalid.length, 'Исправьте email для ' + purpose + ': ' + names(invalid) + '.');
  for (const person of people) {
    pakAssert_(person.name, 'Укажите ФИО участника для адреса ' + person.email + '.');
  }
  return people;
}

function pakDispatchVote_(book, id, voteId, start, vote) {
  let html;
  let failure = '';
  try {
    GmailApp.search('from:no_reply@adoodle.org', 0, 1);
    vote.ad.title = pakWithoutDemoPrefix_(vote.ad.title);
    const state = nsuADPrepare_(vote.ad);
    const claimed = pakLock_(() => {
      const current = pakGet_(book, voteId);
      if (!current || current.state !== 'PREPARING') return false;
      pakAssert_(pakConfig_(book).mode === vote.mode, 'Режим изменён до отправки приглашений.');
      pakAssert_(Date.now() < start, 'Подготовка завершилась позже запланированного старта.');
      vote.dispatchedAt = pakNow_();
      pakPut_(book, voteId, 'VOTE', id, 'DISPATCHING', vote);
      return true;
    });
    if (!claimed) return;
    html = nsuADPost_(vote.ad, { SDATAEND: state, OK_SendEmails: '' });
  } catch (error) {
    failure = pakError_(error);
  }
  pakLock_(() => {
    const current = pakGet_(book, voteId);
    if (!current || !['PREPARING', 'DISPATCHING'].includes(current.state)) return;
    const accepted = !failure && /The vote has been successfully created/i.test(html);
    const state = accepted ? 'WAITING' : vote.dispatchedAt ? 'DELIVERY_UNKNOWN' : 'ERROR';
    vote.dispatchConfirmed = accepted;
    if (failure) vote.error = failure;
    pakPut_(book, voteId, 'VOTE', id, state, vote);
    pakVoteStatus_(
      book,
      current,
      state === 'ERROR' ? 'Ошибка до отправки: ' + failure : pakVoteWaitingText_(vote, state)
    );
  });
}

function pakVoteWaitingText_(data, state) {
  let reason;
  if (state === 'DELIVERY_UNKNOWN') {
    reason = 'ADoodle не подтвердил отправку. Проверяем письмо со ссылкой на тур';
    if (data.error) reason += ' (' + data.error + ')';
  } else if (!data.resultsUrl) {
    reason = 'Ожидаем письмо ADoodle со ссылкой на тур';
  } else if (Date.now() < Date.parse(data.ad.start)) {
    reason = 'Голосование начнётся ' + pakWhen_(data.ad.start);
  } else if (Date.now() < Date.parse(data.ad.end)) {
    reason = 'Голосование открыто по расписанию';
  } else {
    reason = 'Голосование по расписанию закончилось. Ожидаем итог ADoodle';
  }
  return reason + '. Окончание по расписанию ' + pakWhen_(data.ad.end) +
    (data.lastCheckedAt ? '. Последняя проверка ' + pakWhen_(data.lastCheckedAt) : '');
}


function pakVoteStatus_(book, job, text) {
  var config = pakConfig_(book);
  var column =
    job.data.stage === 'SEMINAR'
      ? PAK_HEADERS.SEMINAR.voteStatus
      : PAK_VOTES[job.data.stage].status;
  if (config.role === 'SEMINAR') {
    var entity = pakEntity_(book, job.entityId);
    if (entity.latestVote && job.id && entity.latestVote !== job.id) {
      return;
    }
  }
  var p = {};
  p[column] = text;
  pakPatch_(book, job.entityId, p);
}

function pakPendingVotes_(book) {
  return pakJobs_(book, 'VOTE')
    .filter((job) => pakVoteNeedsPoll_(job))
    .sort((left, right) => String(left.updated).localeCompare(String(right.updated)));
}

function pakVoteNeedsPoll_(job) {
  if (
    ['PREPARING', 'DISPATCHING'].includes(job.state) &&
    Date.now() < Date.parse(job.updated) + 10 * 60000
  )
    return false;
  return ['PREPARING', 'DISPATCHING', 'WAITING', 'DELIVERY_UNKNOWN', 'RESULTS'].includes(job.state);
}

function pakReadVoteResult_(book, job) {
  const data = job.data;
  const before = JSON.stringify(data);
  try {
    if (data.counts) return { before };
    pakAssert_(
      pakConfig_(book).mode === data.mode,
      'Режим изменён. Верните режим этого тура и продолжите его из меню.'
    );
    pakAssert_(
      data.dispatchedAt,
      'Отправка не началась. Закройте локальный тур и запустите новый.'
    );
    if (!data.resultsUrl) {
      data.resultsUrl = nsuADFindMail_(data);
    }
    if (data.resultsUrl) {
      var result = nsuADParse_(nsuADFetch_(data.resultsUrl), data.resultsUrl);
      pakAssert_(
        result.registered === data.roster.length,
        'Состав ADoodle не совпадает со снимком голосующих.'
      );
      if (result.choices) {
        pakAssert_(
          JSON.stringify(
            result.choices
              .map(function (x) {
                return x.choice;
              })
              .sort()
          ) === JSON.stringify(data.ad.choices.slice().sort()),
          'В ADoodle изменились варианты ответов.'
        );
      }
      if (result.status === 'FINAL') {
        var counts = {};
        result.choices.forEach(function (x) {
          counts[x.choice] = x.votes;
        });
        return {
          before,
          resultsUrl: data.resultsUrl,
          counts: pakCounts_(counts['За'], counts['Против'], counts['Воздержался'])
        };
      }
      pakAssert_(
        result.status !== 'CLOSED_RESULTS_UNAVAILABLE',
        'Голосование завершено, но ADoodle не раскрыл итог.'
      );
    }
    pakAssert_(
      Date.now() < Date.parse(data.ad.end) + 3600000,
      'За час после конца голосования итог не получен. Проверьте служебную почту и ADoodle.'
    );
    return { before, resultsUrl: data.resultsUrl };
  } catch (error) {
    return { before, error: pakError_(error), resultsUrl: data.resultsUrl };
  }
}

function pakApplyVoteResult_(book, job, observed) {
  const data = job.data;
  data.lastCheckedAt = pakNow_();
  if (observed.resultsUrl) data.resultsUrl = observed.resultsUrl;
  try {
    if (observed.error) throw new Error(observed.error);
    if (observed.counts) {
      pakAssert_(pakConfig_(book).mode === data.mode, 'Режим изменился во время чтения итогов.');
      data.counts = observed.counts;
      data.finished = pakNow_();
      pakPut_(book, job.id, 'VOTE', job.entityId, 'RESULTS', data);
    }
    if (data.counts) {
      pakVoteStatus_(book, job, 'Итоги ADoodle получены. Формируем протокол.');
      pakFinishVote_(book, job);
      return;
    }
    data.errors = 0;
    const state = !data.resultsUrl && ['DELIVERY_UNKNOWN', 'DISPATCHING'].includes(job.state)
      ? 'DELIVERY_UNKNOWN' : 'WAITING';
    pakPut_(book, job.id, 'VOTE', job.entityId, state, data);
    pakVoteStatus_(book, job, pakVoteWaitingText_(data, state));
  } catch (error) {
    data.error = pakError_(error);
    data.errors = (data.errors || 0) + 1;
    pakPut_(
      book,
      job.id,
      'VOTE',
      job.entityId,
      data.errors >= 3 || !data.dispatchedAt ? 'ERROR' : data.counts ? 'RESULTS' : job.state,
      data
    );
    const reason = data.counts ? 'Ошибка формирования протокола: ' : 'Ошибка получения итогов: ';
    pakVoteStatus_(book, job, reason + data.error +
      '. Последняя проверка ' + pakWhen_(data.lastCheckedAt));
  }
}

function pakPublishCounts_(book, job) {
  if (job.data.stage !== 'SEMINAR') {
    return;
  }
  var entity = pakEntity_(book, job.entityId);
  if (entity.latestVote !== job.id) {
    return;
  }
  var headers = PAK_HEADERS.SEMINAR;
  var x = {};
  x[headers.yes] = job.data.counts.yes;
  x[headers.no] = job.data.counts.no;
  x[headers.abstain] = job.data.counts.abstain;
  pakPatch_(book, job.entityId, x);
}

function pakFinishVote_(book, job) {
  var data = job.data;
  var e = data.entity;
  var title =
    data.stage === 'SEMINAR'
      ? 'Протокол тайного голосования — ' + e.card[PAK_HEADERS.SEMINAR.kind]
      : PAK_VOTES[data.stage].label;
  pakPublishCounts_(book, job);
  const councilOnly = data.stage !== 'SEMINAR';
  const presence = data.presence || (councilOnly ? pakCouncilPresence_(data.roster) : null);
  const admitted = data.roster.length;
  var v = pakValues_(book, e, title, data.counts, presence, data.stage, admitted);
  v.document_id = 'DOC-' + job.id;
  var doc = pakBuildDocument_(
    book,
    v.document_id,
    job.entityId,
    data.stage === 'DEGREE' ? 'degree' : 'vote',
    v,
    { stage: data.stage, councilOnly, votingMethod: 'ADoodle', admitted, round: data.round || 1 }
  );
  data.document = doc;
  var column =
    data.stage === 'SEMINAR' ? PAK_HEADERS.SEMINAR.protocolUrl : PAK_VOTES[data.stage].protocol;
  pakWriteLinks_(book, job.entityId, column, doc);
  if (data.stage === 'SEMINAR') {
    const seminar = pakEntity_(book, job.entityId);
    seminar.presence = data.presence || seminar.presence;
    seminar.presenceFrozen = true;
    pakSaveEntity_(book, seminar);
  }
  pakVoteStatus_(book, job, 'Завершено');
  if (
    data.stage === 'SEMINAR' &&
    e.workId &&
    e.card[PAK_HEADERS.SEMINAR.kind] === 'Защита перед экспертной комиссией'
  ) {
    pakQueueSeminarProtocol_(book, e.id, e.workId, e.card[PAK_HEADERS.SEMINAR.kind], doc,
      pakDocumentDecision_(book, e.id, doc));
  }
  pakAudit_(book, job.entityId, 'VOTE_FINISHED', { voteId: job.id, counts: data.counts });
  pakPut_(book, job.id, 'VOTE', job.entityId, 'DONE', data);
}

function pakUnfinishedVotes_(book, id) {
  return pakJobs_(book, 'VOTE').filter(
    (job) => job.entityId === id && !['DONE', 'CANCELLED'].includes(job.state)
  );
}

function pakVoteRecoveryAction_(job) {
  if (['PREPARING', 'DISPATCHING'].includes(job.state) && !pakVoteNeedsPoll_(job)) return 'BUSY';
  const { counts, dispatchedAt, resultsUrl } = job.data;
  if (counts || dispatchedAt || resultsUrl) return 'CHECK';
  if (['PREPARING', 'ERROR'].includes(job.state)) return 'CLOSE_UNSENT';
  return 'UNKNOWN';
}

function pakVoteRecoveryLabel_(job) {
  const stage = job.data.stage === 'SEMINAR'
    ? (job.data.entity?.card?.[PAK_HEADERS.SEMINAR.kind] || 'Голосование на семинаре')
    : PAK_VOTES[job.data.stage].label;
  const start = job.data.ad?.start;
  return stage + (start ? ' · ' + pakWhen_(start) : '') + ' · тур ' + job.id.slice(-8);
}

function pakChooseUnfinishedVote_(ui, jobs, title, labels) {
  if (!jobs.length) {
    ui.alert('У выбранной строки нет незавершённых туров.');
    return null;
  }
  if (jobs.length === 1) return jobs[0];
  const list = jobs.map((job, index) => (index + 1) + '. ' + pakVoteRecoveryLabel_(job) +
    ' — ' + labels[pakVoteRecoveryAction_(job)]);
  const answer = ui.prompt(title, list.join('\n') + '\n\nВведите номер варианта слева.',
    ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return null;
  const choice = pakText_(answer.getResponseText());
  const job = /^\d+$/.test(choice) && jobs[Number(choice) - 1];
  pakAssert_(job, 'Выберите номер тура из списка.');
  return job;
}

function pakResumeVotes() {
  pakManageVote_(false);
}

function pakCloseUnfinishedVote() {
  pakManageVote_(true);
}

function pakManageVote_(closeLocally) {
  const book = pakOwn_();
  const id = pakSelected_(book, { skipFolder: true });
  const ui = SpreadsheetApp.getUi();
  const title = closeLocally ? 'Закрыть незавершённый локальный тур' : 'Проверить / восстановить тур';
  const labels = {
    BUSY: 'запуск ещё обрабатывается',
    CLOSE_UNSENT: 'приглашения не отправлены',
    CHECK: 'можно запросить проверку итогов',
    UNKNOWN: 'недостаточно данных об отправке'
  };
  const chosen = pakChooseUnfinishedVote_(ui, pakUnfinishedVotes_(book, id), title, labels);
  if (!chosen) return;
  const action = pakVoteRecoveryAction_(chosen);
  if (action === 'BUSY' || (!closeLocally && action === 'UNKNOWN')) {
    ui.alert(pakVoteRecoveryLabel_(chosen) + '\n' + (action === 'BUSY'
      ? 'Запуск ещё обрабатывается. Проверьте статус позже.'
      : 'Сведения об отправке неполные. Проверьте ADoodle и служебную почту перед новым запуском.'));
    return;
  }
  const close = closeLocally || action === 'CLOSE_UNSENT';
  const message = close
    ? action === 'CLOSE_UNSENT'
      ? 'Приглашения не отправлены. Закрыть запись? Затем можно снова поставить флажок запуска этого этапа.'
      : 'Закрыть обработку в ПАК? Если голосование создано, оно продолжится в ADoodle. Перед новым запуском проверьте его там.'
    : 'Запросить проверку итогов? Её выполнит фоновый обработчик. Повторной рассылки приглашений не будет.';
  const ok = ui.alert(title, pakVoteRecoveryLabel_(chosen) + '\n\n' + message, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  pakLock_(() => {
    const current = pakGet_(book, chosen.id);
    pakAssert_(current && current.kind === 'VOTE' && current.entityId === id &&
      !['DONE', 'CANCELLED'].includes(current.state) && pakVoteRecoveryAction_(current) === action,
      'Статус тура изменился. Откройте команду ещё раз.');
    if (close) {
      pakPut_(book, current.id, 'VOTE', id, 'CANCELLED', current.data);
      pakVoteStatus_(book, current, action === 'CLOSE_UNSENT'
        ? 'Тур закрыт до отправки. Можно запустить заново.' : 'Локальная обработка закрыта');
      return;
    }
    const data = current.data;
    data.errors = 0;
    const next = data.counts ? 'RESULTS' :
      data.resultsUrl || data.dispatchConfirmed || current.state === 'WAITING' ? 'WAITING' : 'DELIVERY_UNKNOWN';
    pakPut_(book, current.id, 'VOTE', id, next, data);
    pakVoteStatus_(book, current, 'Проверка итогов запрошена. Ожидайте фонового обработчика.');
  });
}
