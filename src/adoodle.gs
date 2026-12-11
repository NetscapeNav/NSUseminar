function nsuEscapeHtml_(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function nsuADPrepare_(data) {
  var html = nsuADFetch_(nsuADBase_(data));
  html = nsuADPost_(data, { SDATAEND: nsuADState_(html), OK_CreateVote: '' });
  html = nsuADPost_(data, { SDATAEND: nsuADState_(html), OK_SwapDateEnable: 'Add date limits' });
  var fields = {
    SDATAEND: nsuADState_(html),
    SForm_Title: data.title,
    SForm_Author: data.author,
    SForm_Question: data.question
  };
  data.choices.forEach(function (c, i) {
    fields['SForm_Choices[' + i + ']'] = c;
  });
  for (var i = data.choices.length; i < 5; i++) {
    fields['SForm_Choices[' + i + ']'] = '';
  }
  fields.SForm_VoterList = data.voters.join('\n');
  fields.SForm_ObserverList = data.observer;
  fields.SForm_Date_Enable = '1';
  fields.SForm_Choices_Multiple_Enable = '';
  fields.SForm_Date_Start = '';
  fields.SForm_Date_End = '';
  fields.SForm_ParticipationRates_Enable = 'on';
  fields.SForm_VotersQuorum = '1';
  fields.SForm_OneTimeToken = '';
  fields.checkbox_create = 'on';
  fields.SForm_TimeZone_1 = Utilities.base64Encode(data.timezone);
  ['Start', 'End'].forEach(function (which) {
    [
      ['day', 'dd'],
      ['month', 'MM'],
      ['year', 'yyyy'],
      ['hour', 'HH'],
      ['minute', 'mm']
    ].forEach(function (part) {
      fields['SForm_Date_' + which + '_' + part[0]] = Utilities.base64Encode(
        Utilities.formatDate(new Date(data[which.toLowerCase()]), data.timezone, part[1])
      );
    });
  });
  fields.OK_Previs2 = '';
  html = nsuADPost_(data, fields);
  if (!/The input data are correct/i.test(html) || !/\bname\s*=\s*['"]OK_SendEmails['"]/i.test(html)) {
    const reason = nsuADPreviewError_(html);
    throw new Error((reason ? 'Проверка ADoodle: ' + reason
      : 'ADoodle вернул страницу без подтверждения предпросмотра.') + ' Приглашения не отправлены.');
  }
  return nsuADState_(html);
}

function nsuADPreviewError_(html) {
  const blocks = html.matchAll(/<(p|div)\b[^>]*\bclass\s*=\s*["'][^"']*\bS_ERRORS\b[^"']*["'][^>]*>([\s\S]*?)<\/\1>/gi);
  const reasons = Array.from(blocks, (match) => nsuADText_(match[2])
    .replace(/https?:\/\/\S+/gi, '[ссылка]')
    .replace(/[^\s<>()"';,@]+@[^\s<>()"';,@]+/g, '[email]'));
  if (reasons.length === 1 && /registered voter email list is empty/i.test(reasons[0]))
    return 'список адресов голосующих пуст.';
  return reasons.filter(Boolean).join(' ').slice(0, 480);
}

function nsuADFindMail_(job) {
  var threads = GmailApp.search(
    'in:anywhere from:no_reply@adoodle.org subject:' + job.marker,
    0,
    30
  );
  var urls = [];
  threads.forEach(function (thread) {
    thread.getMessages().forEach(function (message) {
      var from = String(message.getFrom()).trim().toLowerCase();
      var m = from.match(/<([^<>]+)>/);
      if (m) {
        from = m[1];
      }
      if (
        from !== 'no_reply@adoodle.org' ||
        message.getSubject().indexOf(job.marker) < 0 ||
        message.getDate().getTime() < Date.parse(job.dispatchedAt) - 120000
      ) {
        return;
      }
      var body = (message.getPlainBody() + '\n' + message.getBody()).replace(
        /&amp;|&#38;|&#x26;/gi,
        '&'
      );
      (body.match(/https:\/\/(?:www\.)?adoodle\.org\/(?:index\.php)?\?[^\s<>"']+/gi) || []).forEach(
        function (url) {
          try {
            var id = nsuADSurveyId_(url.replace(/[).,;]+$/, ''));
            var canonical =
              'https://adoodle.org/index.php?action=showresults&survey=' +
              id +
              '&language=english&timezone=Asia%2FNovosibirsk';
            if (urls.indexOf(canonical) < 0) {
              urls.push(canonical);
            }
          } catch (ignore) {}
        }
      );
    });
  });
  pakAssert_(urls.length <= 1, 'Несколько голосований с одним маркером. Нужна ручная проверка.');
  return urls[0] || null;
}

function nsuADBase_(data) {
  return (
    'https://adoodle.org/index.php?language=english&timezone=' + encodeURIComponent(data.timezone)
  );
}

function nsuADPost_(data, fields) {
  fields.SForm_Language_0 = Utilities.base64Encode('english');
  fields.SForm_TimeZone_0 = Utilities.base64Encode(data.timezone);
  fields.SForm_SHTMLMenu = '%7B%22AD%22%3A%22void%22%2C%22AD_ClickedTAB%22%3A%22AD_2_Click%22%7D';
  return nsuADFetch_(nsuADBase_(data), {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: Object.keys(fields)
      .map(function (k) {
        return encodeURIComponent(k) + '=' + encodeURIComponent(fields[k]);
      })
      .join('&')
  });
}

function nsuADFetch_(url, options) {
  options = options || {};
  options.muteHttpExceptions = true;
  options.followRedirects = false;
  var r = UrlFetchApp.fetch(url, options);
  pakAssert_(r.getResponseCode() === 200, 'ADoodle: HTTP ' + r.getResponseCode());
  return r.getContentText();
}

function nsuADState_(html) {
  var token = null;
  (html.match(/<input\b[^>]*>/gi) || []).forEach(function (input) {
    if (!/\bname=['"]SDATAEND['"]/i.test(input)) {
      return;
    }
    var value = input.match(/\bvalue=['"]([^'"]+)['"]/i);
    if (value) {
      token = value[1]
        .replace(/&amp;/g, '&')
        .replace(/&#39;/g, "'")
        .replace(/&quot;/g, '"');
    }
  });
  pakAssert_(token, 'ADoodle: отсутствует SDATAEND. Возможно, изменилась разметка.');
  return token;
}

function nsuADSurveyId_(url) {
  pakAssert_(
    /^https:\/\/(?:www\.)?adoodle\.org\/(?:index\.php)?\?/i.test(url) &&
      /[?&]action=showresults(?:&|$)/i.test(url) &&
      !/[?&]ticket=/i.test(url),
    'Нужна служебная ссылка результатов, не личный бюллетень.'
  );
  var m = url.match(/[?&]survey=([a-f0-9]{32})(?:&|$)/i);
  pakAssert_(
    m && m[1].toLowerCase() !== '65c27d9d33d4d7391092e365f29f510f',
    'Отсутствующий или демонстрационный ID голосования.'
  );
  return m[1].toLowerCase();
}

function nsuADParse_(html, url) {
  var id = nsuADSurveyId_(url);
  var block = html.match(
    /<a\b[^>]*\bid=['"]AD_4['"][^>]*>[\s\S]*?(?=<a\b[^>]*\bid=['"]AD_5['"][^>]*>)/i
  );
  pakAssert_(block, 'Не найден раздел Results ADoodle.');
  var section = block[0];
  var text = nsuADText_(section);
  var actual = text.match(/Vote identifier\s+([a-f0-9]{32})\b/i);
  pakAssert_(
    actual && actual[1].toLowerCase() === id,
    'Страница не подтверждает нужное голосование.'
  );
  var registered = null;
  var voted = null;
  var choices = null;
  (section.match(/<table\b[^>]*>[\s\S]*?<\/table>/gi) || []).forEach(function (table) {
    var rows = (table.match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) || []).map(function (row) {
      return (row.match(/<t[dh]\b[^>]*>[\s\S]*?<\/t[dh]>/gi) || []).map(nsuADText_);
    });
    if (!rows.length) {
      return;
    }
    if (rows[0][0] === 'Registered Voters') {
      registered = nsuADInt_(rows[0][1]);
      rows.forEach(function (r) {
        if (r[0] === 'Have voted') {
          voted = nsuADInt_(r[1]);
        }
      });
    }
    if (rows[0][0] === 'Choice' && rows[0][1] === 'Votes') {
      choices = rows.slice(1).map(function (r) {
        pakAssert_(r[0], 'Пустой вариант ответа.');
        return { choice: r[0], votes: nsuADInt_(r[1]) };
      });
    }
  });
  pakAssert_(
    registered !== null && voted !== null && voted <= registered,
    'Не удалось проверить число зарегистрированных и проголосовавших.'
  );
  var ended = /\bThe vote ended\b/i.test(text);
  if (choices !== null) {
    pakAssert_(
      /\bThis is a single choice vote\b/i.test(text),
      'Ожидалось голосование с одним ответом.'
    );
    pakAssert_(
      choices.length &&
        choices.reduce(function (n, c) {
          return n + c.votes;
        }, 0) === voted,
      'Сумма голосов не совпадает с числом проголосовавших.'
    );
  }
  pakAssert_(
    ended ||
      /\bThe vote (?:started|starts|will start|has not started)\b|The results can only be given after the end of the vote/i.test(
        text
      ),
    'Не определено состояние голосования.'
  );
  return {
    status: ended ? (choices === null ? 'CLOSED_RESULTS_UNAVAILABLE' : 'FINAL') : 'WATCHING',
    registered: registered,
    voted: voted,
    notVoted: registered - voted,
    choices: choices
  };
}

function nsuADText_(html) {
  return html
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<(script|style|select|noscript)\b[^>]*>[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;|&#160;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#x([0-9a-f]+);/gi, function (_, n) {
      return String.fromCodePoint(parseInt(n, 16));
    })
    .replace(/&#([0-9]+);/g, function (_, n) {
      return String.fromCodePoint(parseInt(n, 10));
    })
    .replace(/\s+/g, ' ')
    .trim();
}

function nsuADInt_(text) {
  pakAssert_(/^\d+$/.test(text || ''), 'Ожидалось целое число голосов.');
  return Number(text);
}
