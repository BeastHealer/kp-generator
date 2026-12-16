/**
 * Генератор коммерческих предложений.
 * Сотрудники работают через меню «КП» в таблице, а не через список функций редактора.
 */

var KpSheet = (function () {
  var DATA_SHEET = 'Запросы';
  var SETTINGS_SHEET = 'Настройки';
  var PROMPT_SHEET = 'Промпт';
  var TEMPLATES_SHEET = 'Шаблоны';
  var HISTORY_SHEET = 'История';
  var API_KEY_PROP = 'OPENAI_API_KEY';
  var SAMPLE_FLAG = 'SAMPLE_ADDED';
  var INPUT_LIMIT = 8000;
  var BATCH_LIMIT = 20;
  var OPENAI_URL = 'https://api.openai.com/v1/chat/completions';

  var HEADERS = [
    'Название компании',
    'Дата',
    'Категория клиента',
    'Потребности клиента',
    'Вид продукции',
    'Шаблон',
    'К генерации',
    'Текст КП',
    'Ссылка на документ',
    'Статус',
    'Когда сгенерировано',
    'Применён шаблон'
  ];

  var LEGACY_HEADERS = [
    'Название компании',
    'Дата',
    'Потребности клиента',
    'Вид продукции',
    'К генерации',
    'Текст КП',
    'Ссылка на документ',
    'Статус',
    'Когда сгенерировано'
  ];

  var TEMPLATE_HEADERS = [
    'Название',
    'Применять когда',
    'Значение',
    'ID документа',
    'Уточнение для модели',
    'Включён'
  ];

  var HISTORY_HEADERS = [
    'Когда',
    'Строка',
    'Версия',
    'Компания',
    'Категория клиента',
    'Вид продукции',
    'Шаблон',
    'Как выбран',
    'Потребности',
    'Текст КП',
    'Ссылка на документ',
    'Статус'
  ];

  function withUserMessage(fn) {
    var message;
    var failed = false;
    try {
      message = fn();
    } catch (error) {
      failed = true;
      message = 'Ошибка: ' + errorText(error);
      console.error(message);
    }
    toast(firstLine(message), failed);
    return message;
  }

  function errorText(error) {
    if (!error) return 'неизвестная ошибка';
    if (error.message) return String(error.message);
    return String(error);
  }

  function firstLine(message) {
    return String(message || '').split('\n')[0];
  }

  function toast(message, isError) {
    try {
      SpreadsheetApp.getActive().toast(String(message || ''), 'КП', isError ? 15 : 6);
    } catch (ignore) {}
  }

  function withScriptLock(fn) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      return 'Уже идёт другая генерация. Подождите и повторите.';
    }
    try {
      return fn();
    } finally {
      lock.releaseLock();
    }
  }

  function spreadsheet() {
    var ss = SpreadsheetApp.getActive();
    if (!ss) throw new Error('Откройте таблицу, к которой привязан этот скрипт.');
    return ss;
  }

  function getRequiredSheet(name) {
    var sheet = spreadsheet().getSheetByName(name);
    if (!sheet) {
      throw new Error('Нет листа «' + name + '». Откройте КП → Настройки → Первичная настройка листов.');
    }
    return sheet;
  }

  function readKeyValueSheet(sheet) {
    var map = {};
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      var key = String(values[i][0] || '').trim();
      if (!key || map.hasOwnProperty(key)) continue;
      map[key] = values[i][1];
    }
    return map;
  }

  function readSettings() {
    var map = readKeyValueSheet(getRequiredSheet(SETTINGS_SHEET));
    var keys = KpCore.SETTING_KEYS;
    var model = String(map[keys.model] || '').trim() || 'gpt-4o-mini';
    var outputMode = KpCore.normalizeOutputMode(map[keys.output]);
    if (!outputMode) {
      throw new Error('В настройках в строке «Куда сохранять» укажите: ячейка, документ или ячейка и документ.');
    }

    var templateRaw = String(map[keys.template] || '').trim();
    var folderRaw = String(map[keys.folder] || '').trim();
    var templateId = KpCore.extractDriveId(templateRaw);
    var folderId = KpCore.extractDriveId(folderRaw);
    if (templateRaw && !templateId) {
      throw new Error('Не удалось прочитать ID шаблона. Вставьте ссылку на Google Документ или сам ID.');
    }
    if (folderRaw && !folderId) {
      throw new Error('Не удалось прочитать ID папки. Вставьте ссылку на папку Google Drive или сам ID.');
    }

    return {
      model: model,
      outputMode: outputMode,
      templateId: templateId,
      folderId: folderId,
      temperature: KpCore.parseNumber(map[keys.temperature], 0.7, 0, 1.5),
      maxTokens: Math.round(KpCore.parseNumber(map[keys.maxTokens], 2500, 300, 8000)),
      our: {
        company: String(map[keys.company] || '').trim(),
        manager: String(map[keys.manager] || '').trim(),
        role: String(map[keys.role] || '').trim(),
        phone: String(map[keys.phone] || '').trim(),
        email: String(map[keys.email] || '').trim(),
        website: String(map[keys.website] || '').trim()
      }
    };
  }

  function readPromptBlocks() {
    var map = readKeyValueSheet(getRequiredSheet(PROMPT_SHEET));
    var keys = KpCore.PROMPT_KEYS;
    var pairs = [
      ['role', keys.role],
      ['greeting', keys.greeting],
      ['essence', keys.essence],
      ['benefits', keys.benefits],
      ['cta', keys.cta],
      ['extra', keys.extra]
    ];
    var blocks = {};
    for (var i = 0; i < pairs.length; i++) {
      var text = String(map[pairs[i][1]] || '').trim();
      if (!text) {
        throw new Error('На листе «Промпт» пустой блок «' + pairs[i][1] + '». Заполните столбец B или выполните КП → Настройки → Вернуть промпт по умолчанию.');
      }
      blocks[pairs[i][0]] = text;
    }
    return blocks;
  }

  function getApiKey() {
    var key = PropertiesService.getScriptProperties().getProperty(API_KEY_PROP) || '';
    return String(key).trim().replace(/^Bearer\s+/i, '');
  }

  function formatDate(value) {
    var timeZone = Session.getScriptTimeZone() || 'Europe/Moscow';
    if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
      return Utilities.formatDate(value, timeZone, 'dd.MM.yyyy');
    }
    var text = String(value || '').trim();
    if (text) return text;
    return Utilities.formatDate(new Date(), timeZone, 'dd.MM.yyyy');
  }

  function headerMap(sheet) {
    var lastCol = Math.max(sheet.getLastColumn(), 1);
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var map = {};
    for (var i = 0; i < headers.length; i++) {
      var name = String(headers[i] || '').trim();
      if (name && !map[name]) map[name] = i + 1;
    }
    return map;
  }

  function columnOf(sheet, name) {
    return headerMap(sheet)[name] || 0;
  }

  function readRow(sheet, row) {
    var cols = headerMap(sheet);
    var width = Math.max(sheet.getLastColumn(), 1);
    var values = sheet.getRange(row, 1, 1, width).getValues()[0];
    function raw(name) {
      var col = cols[name] || 0;
      return col ? values[col - 1] : '';
    }
    function text(name) {
      return String(raw(name) || '').trim();
    }
    return {
      cols: cols,
      company: text('Название компании'),
      dateValue: raw('Дата'),
      category: text('Категория клиента'),
      needs: text('Потребности клиента'),
      product: text('Вид продукции'),
      templateName: text('Шаблон'),
      text: text('Текст КП')
    };
  }

  function writeByHeader(sheet, cols, row, name, value) {
    var col = cols[name] || 0;
    if (!col) return;
    if (value === '' || value === null || typeof value === 'undefined') {
      sheet.getRange(row, col).clearContent();
      return;
    }
    sheet.getRange(row, col).setValue(value);
  }

  function setStatus(sheet, row, message) {
    var col = columnOf(sheet, 'Статус');
    if (!col) return;
    sheet.getRange(row, col).setValue(message);
    SpreadsheetApp.flush();
  }

  function readTemplates() {
    var sheet = spreadsheet().getSheetByName(TEMPLATES_SHEET);
    if (!sheet || sheet.getLastRow() < 2) return [];
    var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, TEMPLATE_HEADERS.length).getValues();
    var templates = [];
    for (var i = 0; i < values.length; i++) {
      var name = String(values[i][0] || '').trim();
      if (!name) continue;
      var docRaw = String(values[i][3] || '').trim();
      templates.push({
        name: name,
        when: String(values[i][1] || '').trim(),
        value: String(values[i][2] || '').trim(),
        docRaw: docRaw,
        docId: KpCore.extractDriveId(docRaw),
        prompt: String(values[i][4] || '').trim(),
        enabled: values[i][5] === true || String(values[i][5]).toUpperCase() === 'TRUE'
      });
    }
    return templates;
  }

  function chooseTemplate(source) {
    var selection = KpCore.selectTemplate(readTemplates(), {
      templateName: source.templateName,
      category: source.category,
      product: source.product
    });
    if (!selection.ok) return selection;
    if (selection.template && selection.template.docRaw && !selection.template.docId) {
      return {
        ok: false,
        message: 'У шаблона «' + selection.template.name + '» не читается ID документа. Вставьте ссылку на Google Документ или очистите ячейку.'
      };
    }
    return selection;
  }

  function appliedTemplateLabel(selection) {
    if (!selection || !selection.template) return KpCore.selectionReasonLabel('none');
    return selection.template.name + ' (' + KpCore.selectionReasonLabel(selection.reason) + ')';
  }

  function appendHistory(entry) {
    try {
      var sheet = ensureHistorySheet(false);
      var version = nextHistoryVersion(sheet, entry.sourceRow);
      var needs = KpCore.clipText(entry.needs, 8000).text;
      var text = KpCore.clipText(entry.fullText, 45000).text;
      sheet.appendRow([
        new Date(),
        entry.sourceRow,
        version,
        entry.company,
        entry.category,
        entry.product,
        entry.templateName,
        entry.reasonLabel,
        needs,
        text,
        entry.link,
        entry.status
      ]);
      sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('dd.MM.yyyy HH:mm');
      return '';
    } catch (error) {
      return errorText(error);
    }
  }

  function nextHistoryVersion(sheet, sourceRow) {
    var last = sheet.getLastRow();
    if (last < 2) return 1;
    var sourceCol = columnOf(sheet, 'Строка') || 2;
    var values = sheet.getRange(2, sourceCol, last - 1, 1).getValues();
    var count = 0;
    for (var i = 0; i < values.length; i++) {
      if (Number(values[i][0]) === Number(sourceRow)) count++;
    }
    return count + 1;
  }

  function postChat(apiKey, payload) {
    var response = UrlFetchApp.fetch(OPENAI_URL, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    var code = response.getResponseCode();
    var raw = response.getContentText() || '';
    return { ok: code >= 200 && code < 300, code: code, raw: raw };
  }

  function clonePayload(payload) {
    return JSON.parse(JSON.stringify(payload));
  }

  function requestModelText(apiKey, payload) {
    var attempt = postChat(apiKey, payload);
    if (!attempt.ok && attempt.code === 400) {
      var withoutFormat = clonePayload(payload);
      delete withoutFormat.response_format;
      attempt = postChat(apiKey, withoutFormat);
    }
    if (!attempt.ok && attempt.code === 400 && /max_tokens|max_completion_tokens|temperature|unsupported parameter/i.test(attempt.raw)) {
      var compatible = clonePayload(payload);
      delete compatible.response_format;
      delete compatible.temperature;
      compatible.max_completion_tokens = compatible.max_tokens;
      delete compatible.max_tokens;
      attempt = postChat(apiKey, compatible);
    }
    if (!attempt.ok) {
      throw new Error(KpCore.formatOpenAiError(attempt.code, attempt.raw));
    }
    var parsed;
    try {
      parsed = JSON.parse(attempt.raw);
    } catch (ignore) {
      throw new Error('Не удалось разобрать ответ OpenAI.');
    }
    var extracted = KpCore.extractMessageContent(parsed);
    if (extracted.finishReason === 'length') {
      throw new Error('Ответ обрезан по лимиту токенов. Увеличьте «Максимум токенов» на листе «Настройки» и повторите.');
    }
    return extracted.content;
  }

  function generateRow(sheet, row) {
    var source = readRow(sheet, row);
    var check = KpCore.validateRow(source);
    if (!check.ok) {
      setStatus(sheet, row, check.message);
      return { ok: false, message: check.message };
    }

    var apiKey = getApiKey();
    if (!apiKey) {
      var missingKey = 'Не задан API-ключ OpenAI. Меню КП → Настройки → Указать API-ключ.';
      setStatus(sheet, row, 'Ошибка: ' + missingKey);
      return { ok: false, message: missingKey };
    }

    var settings;
    var blocks;
    try {
      settings = readSettings();
      blocks = readPromptBlocks();
    } catch (configError) {
      var configMessage = errorText(configError);
      setStatus(sheet, row, 'Ошибка: ' + configMessage);
      return { ok: false, message: configMessage };
    }

    var selection = chooseTemplate(source);
    if (!selection.ok) {
      setStatus(sheet, row, 'Ошибка: ' + selection.message);
      return { ok: false, message: selection.message };
    }

    var picked = selection.template;
    var templateLabel = appliedTemplateLabel(selection);
    var docSettings = {
      templateId: picked && picked.docId ? picked.docId : settings.templateId,
      folderId: settings.folderId,
      our: settings.our
    };
    var needs = KpCore.clipText(source.needs, INPUT_LIMIT);
    var data = {
      company: source.company,
      dateText: formatDate(source.dateValue),
      category: source.category,
      needs: needs.text,
      product: source.product,
      appliedTemplate: picked ? picked.name : ''
    };
    var fullText = '';
    var link = '';

    function finishGeneration(ok, statusText) {
      if (fullText) {
        var historyError = appendHistory({
          sourceRow: row,
          company: data.company,
          category: data.category,
          product: data.product,
          needs: source.needs,
          fullText: fullText,
          link: link,
          templateName: picked ? picked.name : '',
          reasonLabel: KpCore.selectionReasonLabel(selection.reason),
          status: statusText
        });
        if (historyError) {
          statusText += ' История не записана: ' + historyError;
          ok = false;
        }
      }
      writeByHeader(sheet, source.cols, row, 'Применён шаблон', templateLabel);
      var generatedCol = source.cols['Когда сгенерировано'] || 0;
      if (generatedCol) {
        sheet.getRange(row, generatedCol).setValue(new Date()).setNumberFormat('dd.MM.yyyy HH:mm');
      }
      setStatus(sheet, row, statusText);
      return { ok: ok, message: statusText };
    }

    setStatus(sheet, row, 'Генерация…');
    try {
      var system = KpCore.buildSystemPrompt(blocks.role);
      var user = KpCore.buildUserPrompt(data, blocks, settings.our, picked);
      var payload = KpCore.buildChatPayload(settings.model, settings.temperature, settings.maxTokens, system, user);
      var raw = requestModelText(apiKey, payload);
      var parts = KpCore.parseModelJson(raw);
      fullText = KpCore.composeProposal(data, parts, settings.our);
      var docWarning = '';

      if (settings.outputMode === 'cell' || settings.outputMode === 'both') {
        writeByHeader(sheet, source.cols, row, 'Текст КП', fullText);
      }
      if (settings.outputMode === 'cell') {
        writeByHeader(sheet, source.cols, row, 'Ссылка на документ', '');
      }
      if (settings.outputMode === 'doc' || settings.outputMode === 'both') {
        try {
          link = createProposalDoc(docSettings, data, parts, fullText);
          writeByHeader(sheet, source.cols, row, 'Ссылка на документ', link);
        } catch (docError) {
          link = '';
          writeByHeader(sheet, source.cols, row, 'Ссылка на документ', '');
          if (settings.outputMode === 'doc') throw docError;
          docWarning = 'текст записан в ячейку, но документ не создан: ' + errorText(docError);
        }
      }

      var note = ' Шаблон: ' + templateLabel + '.';
      if (docWarning) {
        var partial = 'Ошибка: ' + docWarning + note;
        if (needs.clipped) partial += ' Потребности длиннее ' + INPUT_LIMIT + ' символов и были сокращены для запроса.';
        return finishGeneration(false, partial);
      }

      var status = 'Готово.' + note;
      if (needs.clipped) status += ' Потребности длиннее ' + INPUT_LIMIT + ' символов и были сокращены для запроса.';
      return finishGeneration(true, status);
    } catch (error) {
      var message = errorText(error);
      if (!fullText) {
        setStatus(sheet, row, 'Ошибка: ' + message);
        return { ok: false, message: message };
      }
      return finishGeneration(false, 'Ошибка: ' + message);
    }
  }

  function createProposalDoc(settings, data, parts, fullText) {
    var name = KpCore.buildDocName(data.company, data.dateText);
    var folder = null;
    if (settings.folderId) {
      folder = DriveApp.getFolderById(settings.folderId);
    }
    if (settings.templateId) {
      return createFromTemplate(settings, data, parts, fullText, name, folder);
    }
    return createPlainDoc(data, parts, settings.our, name, folder);
  }

  function createFromTemplate(settings, data, parts, fullText, name, folder) {
    var template = DriveApp.getFileById(settings.templateId);
    var copy = folder ? template.makeCopy(name, folder) : template.makeCopy(name);
    var doc = DocumentApp.openById(copy.getId());
    try {
      var map = KpCore.buildPlaceholderMap(data, parts, settings.our, fullText);
      fillTemplate(doc, map);
      var url = doc.getUrl();
      doc.saveAndClose();
      return url;
    } catch (error) {
      try { doc.saveAndClose(); } catch (ignore) {}
      try { DriveApp.getFileById(copy.getId()).setTrashed(true); } catch (ignore2) {}
      throw error;
    }
  }

  function createPlainDoc(data, parts, our, name, folder) {
    var doc = DocumentApp.create(name);
    try {
      if (folder) DriveApp.getFileById(doc.getId()).moveTo(folder);
      fillPlainDoc(doc, data, parts, our);
      var url = doc.getUrl();
      doc.saveAndClose();
      return url;
    } catch (error) {
      try { doc.saveAndClose(); } catch (ignore) {}
      try { DriveApp.getFileById(doc.getId()).setTrashed(true); } catch (ignore2) {}
      throw error;
    }
  }

  function fillPlainDoc(doc, data, parts, our) {
    var body = doc.getBody();
    body.clear();
    if (body.getNumChildren() === 0) body.appendParagraph('');
    var title = body.getChild(0).asParagraph();
    title.setText('Коммерческое предложение');
    title.setHeading(DocumentApp.ParagraphHeading.TITLE);

    body.appendParagraph('для ' + data.company);
    body.appendParagraph(data.dateText);
    body.appendParagraph('Продукция: ' + data.product);
    if (our.company) body.appendParagraph('от ' + our.company);

    appendSection(body, 'Обращение', parts.greeting);
    appendSection(body, 'Суть предложения', parts.essence);
    appendSection(body, 'Выгоды', parts.benefits);
    appendSection(body, 'Призыв к действию', parts.cta);

    var signature = KpCore.formatSignatureLines(our);
    if (signature.length) {
      body.appendParagraph('');
      for (var i = 0; i < signature.length; i++) {
        body.appendParagraph(signature[i]);
      }
    }
  }

  function appendSection(body, heading, text) {
    body.appendParagraph(heading).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    var lines = String(text || '').split('\n');
    var wrote = false;
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].trim();
      if (!line) continue;
      wrote = true;
      var bullet = line.match(/^[—\-•]\s+(.*)$/);
      if (bullet) {
        body.appendListItem(bullet[1]).setGlyphType(DocumentApp.GlyphType.BULLET);
      } else {
        body.appendParagraph(line);
      }
    }
    if (!wrote) body.appendParagraph('');
  }

  function fillTemplate(doc, map) {
    fillContainer(doc.getBody(), map);
    var header = null;
    var footer = null;
    try { header = doc.getHeader(); } catch (ignore) {}
    try { footer = doc.getFooter(); } catch (ignore2) {}
    if (header) fillContainer(header, map);
    if (footer) fillContainer(footer, map);
  }

  function fillContainer(container, map) {
    replaceExactPlaceholders(container, map);
    replaceInlinePlaceholders(container, map);
  }

  function replaceExactPlaceholders(container, map) {
    for (var i = container.getNumChildren() - 1; i >= 0; i--) {
      var child = container.getChild(i);
      var type = child.getType();
      if (type === DocumentApp.ElementType.TABLE) {
        var table = child.asTable();
        for (var r = 0; r < table.getNumRows(); r++) {
          var tableRow = table.getRow(r);
          for (var c = 0; c < tableRow.getNumCells(); c++) {
            replaceExactPlaceholders(tableRow.getCell(c), map);
          }
        }
        continue;
      }
      if (type !== DocumentApp.ElementType.PARAGRAPH && type !== DocumentApp.ElementType.LIST_ITEM) {
        continue;
      }
      var current = child.getText().trim();
      if (Object.keys(map).indexOf(current) === -1) continue;
      var lines = String(map[current] == null ? '' : map[current]).replace(/\r\n/g, '\n').split('\n');
      if (!lines.length) lines = [''];
      child.asText().setText(lines[0]);
      for (var n = lines.length - 1; n >= 1; n--) {
        container.insertParagraph(i + 1, lines[n]);
      }
    }
  }

  function replaceInlinePlaceholders(container, map) {
    var keys = Object.keys(map);
    for (var k = 0; k < keys.length; k++) {
      var placeholder = keys[k];
      var inlineValue = String(map[placeholder] == null ? '' : map[placeholder]).replace(/\s*\n\s*/g, ' ');
      var pattern = KpCore.escapeRegExp(placeholder);
      var guard = 0;
      var found = container.findText(pattern);
      while (found && guard < 100) {
        guard++;
        var element = found.getElement().asText();
        var start = found.getStartOffset();
        var end = found.getEndOffsetInclusive();
        var text = element.getText();
        element.setText(text.substring(0, start) + inlineValue + text.substring(end + 1));
        found = container.findText(pattern);
      }
    }
  }

  function dataSheet() {
    return getRequiredSheet(DATA_SHEET);
  }

  function generateActive() {
    return withScriptLock(function () {
      var sheet = SpreadsheetApp.getActiveSheet();
      if (!sheet || sheet.getName() !== DATA_SHEET) {
        return 'Откройте лист «Запросы» и выделите строку клиента.';
      }
      var row = sheet.getActiveRange() ? sheet.getActiveRange().getRow() : 1;
      if (row < 2) return 'Выделите строку с данными, а не заголовок.';
      var textCol = columnOf(sheet, 'Текст КП');
      var existing = textCol ? String(sheet.getRange(row, textCol).getValue() || '').trim() : '';
      if (existing) {
        var ui = SpreadsheetApp.getUi();
        var answer = ui.alert(
          'В этой строке уже есть текст КП',
          'Перезаписать его новым вариантом? Прежний текст останется на листе «История». Новый документ создаётся отдельно, старый файл не удаляется.',
          ui.ButtonSet.YES_NO
        );
        if (answer !== ui.Button.YES) return 'Генерация отменена. Прежний текст на месте.';
      }
      var result = generateRow(sheet, row);
      return result.ok ? 'Строка ' + row + ': ' + result.message : 'Строка ' + row + ': ' + result.message;
    });
  }

  function collectTargets(mode) {
    var sheet = dataSheet();
    var cols = headerMap(sheet);
    var last = sheet.getLastRow();
    var targets = [];
    if (last < 2) return { sheet: sheet, rows: targets, truncated: false, checkCol: cols['К генерации'] || 0 };
    var width = Math.max(sheet.getLastColumn(), 1);
    var values = sheet.getRange(2, 1, last - 1, width).getValues();
    function at(rowValues, name) {
      var col = cols[name] || 0;
      return col ? rowValues[col - 1] : '';
    }
    for (var i = 0; i < values.length; i++) {
      var row = i + 2;
      var checked = at(values[i], 'К генерации') === true || at(values[i], 'К генерации') === 'TRUE';
      var hasInput = String(at(values[i], 'Название компании') || '').trim()
        || String(at(values[i], 'Потребности клиента') || '').trim()
        || String(at(values[i], 'Вид продукции') || '').trim();
      var hasText = String(at(values[i], 'Текст КП') || '').trim();
      if (mode === 'checked' && checked) targets.push(row);
      if (mode === 'empty' && hasInput && !hasText) targets.push(row);
    }
    var truncated = targets.length > BATCH_LIMIT;
    return {
      sheet: sheet,
      rows: targets.slice(0, BATCH_LIMIT),
      truncated: truncated,
      total: targets.length,
      checkCol: cols['К генерации'] || 0
    };
  }

  function runBatch(mode) {
    return withScriptLock(function () {
      var found = collectTargets(mode);
      if (!found.rows.length) {
        if (mode === 'checked') return 'Отметьте галочкой строки в столбце «К генерации».';
        return 'Нет строк, где заполнены данные, а текст КП ещё пустой.';
      }
      var failed = 0;
      for (var i = 0; i < found.rows.length; i++) {
        var row = found.rows[i];
        var result = generateRow(found.sheet, row);
        if (mode === 'checked' && found.checkCol) found.sheet.getRange(row, found.checkCol).setValue(false);
        if (!result.ok) failed++;
      }
      var summary = 'Обработано строк: ' + found.rows.length + '. Ошибок: ' + failed + '. Подробности в столбце «Статус».';
      if (found.truncated) {
        summary += ' За один запуск берётся не больше ' + BATCH_LIMIT + ' строк. Запустите команду ещё раз.';
      }
      return summary;
    });
  }

  function handleEdit(e) {
    if (!e || !e.range) return;
    var range = e.range;
    var sheet = range.getSheet();
    if (sheet.getName() !== DATA_SHEET) return;
    var checkCol = columnOf(sheet, 'К генерации');
    if (!checkCol) return;
    if (range.getColumn() > checkCol || range.getLastColumn() < checkCol) return;

    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      setStatus(sheet, range.getRow(), 'Подождите: уже идёт другая генерация. Поставьте галочку ещё раз.');
      return;
    }
    try {
      var startRow = range.getRow();
      var height = range.getNumRows();
      var processed = 0;
      for (var offset = 0; offset < height; offset++) {
        var row = startRow + offset;
        if (row < 2) continue;
        var checkCell = sheet.getRange(row, checkCol);
        var value = checkCell.getValue();
        if (value !== true && value !== 'TRUE') continue;
        if (processed >= BATCH_LIMIT) {
          setStatus(sheet, row, 'Не обработано: за один раз не больше ' + BATCH_LIMIT + ' строк. Поставьте галочку ещё раз или используйте меню.');
          continue;
        }
        checkCell.setValue(false);
        generateRow(sheet, row);
        processed++;
      }
    } finally {
      lock.releaseLock();
    }
  }

  function ensureSheet(ss, name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    return sheet;
  }

  function styleHeader(sheet, width) {
    var header = sheet.getRange(1, 1, 1, width);
    header.setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff').setWrap(true);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, Math.max(sheet.getMaxRows(), 1), width).setVerticalAlignment('top');
  }

  function upsertKeyRows(sheet, rows, forceValue) {
    var last = Math.max(sheet.getLastRow(), 1);
    var existing = last >= 2 ? sheet.getRange(2, 1, last - 1, 3).getValues() : [];
    var indexByKey = {};
    for (var i = 0; i < existing.length; i++) {
      var key = String(existing[i][0] || '').trim();
      if (key && !indexByKey.hasOwnProperty(key)) indexByKey[key] = i + 2;
    }
    for (var r = 0; r < rows.length; r++) {
      var rowKey = rows[r].key || rows[r][0];
      var rowValue = rows[r].hasOwnProperty('value') ? rows[r].value : rows[r][1];
      var rowHint = rows[r].hint || rows[r][2] || '';
      var foundRow = indexByKey[rowKey];
      if (!foundRow) {
        sheet.appendRow([rowKey, rowValue, rowHint]);
        indexByKey[rowKey] = sheet.getLastRow();
        continue;
      }
      if (forceValue) sheet.getRange(foundRow, 2).setValue(rowValue);
      sheet.getRange(foundRow, 3).setValue(rowHint);
    }
  }

  function colIndex(name) {
    return HEADERS.indexOf(name) + 1;
  }

  function migrateLegacyHeaders(data) {
    var width = Math.max(data.getLastColumn(), 1);
    var current = data.getRange(1, 1, 1, width).getValues()[0].map(function (value) {
      return String(value || '').trim();
    });
    while (current.length && current[current.length - 1] === '') current.pop();
    if (current.length !== LEGACY_HEADERS.length) return;
    for (var i = 0; i < LEGACY_HEADERS.length; i++) {
      if (current[i] !== LEGACY_HEADERS[i]) return;
    }
    data.insertColumnBefore(3);
    data.insertColumnBefore(6);
  }

  function ensureHistorySheet(style) {
    var sheet = ensureSheet(spreadsheet(), HISTORY_SHEET);
    if (sheet.getMaxColumns() < HISTORY_HEADERS.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), HISTORY_HEADERS.length - sheet.getMaxColumns());
    }
    var title = String(sheet.getRange(1, 1).getValue() || '').trim();
    if (title !== HISTORY_HEADERS[0]) {
      sheet.getRange(1, 1, 1, HISTORY_HEADERS.length).setValues([HISTORY_HEADERS]);
    }
    if (style || title !== HISTORY_HEADERS[0]) {
      styleHeader(sheet, HISTORY_HEADERS.length);
      sheet.setColumnWidth(1, 150);
      sheet.setColumnWidth(2, 80);
      sheet.setColumnWidth(3, 80);
      sheet.setColumnWidth(4, 220);
      sheet.setColumnWidth(5, 180);
      sheet.setColumnWidth(6, 180);
      sheet.setColumnWidth(7, 180);
      sheet.setColumnWidth(8, 180);
      sheet.setColumnWidth(9, 320);
      sheet.setColumnWidth(10, 460);
      sheet.setColumnWidth(11, 240);
      sheet.setColumnWidth(12, 280);
      sheet.getRange(1, 9, sheet.getMaxRows(), 2).setWrap(true);
      sheet.getRange(1, 12, sheet.getMaxRows(), 1).setWrap(true);
      sheet.getRange(1, 1).setNote('Каждая успешная генерация добавляет строку. Повторная генерация не стирает предыдущие версии.');
      if (!sheet.getFilter()) sheet.getDataRange().createFilter();
    }
    return sheet;
  }

  function setupTemplateSheet(ss) {
    var sheet = ensureSheet(ss, TEMPLATES_SHEET);
    if (sheet.getMaxColumns() < TEMPLATE_HEADERS.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), TEMPLATE_HEADERS.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, TEMPLATE_HEADERS.length).setValues([TEMPLATE_HEADERS]);
    styleHeader(sheet, TEMPLATE_HEADERS.length);
    sheet.setColumnWidth(1, 220);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(3, 240);
    sheet.setColumnWidth(4, 280);
    sheet.setColumnWidth(5, 460);
    sheet.setColumnWidth(6, 110);
    sheet.getRange(1, 3, sheet.getMaxRows(), 3).setWrap(true);
    sheet.getRange('D:D').setNumberFormat('@');
    sheet.getRange(1, 1).setNote('Название, которое можно выбрать в столбце «Шаблон» на листе «Запросы».');
    sheet.getRange(1, 2).setNote('категория клиента, вид продукции или по умолчанию. Если подходят и категория, и продукция, берётся категория.');
    sheet.getRange(1, 3).setNote('С чем сравнивать поле строки. Несколько значений через запятую. Фраза подходит, если каждое её слово длиннее 3 букв есть в поле. Короткое значение должно совпасть целиком.');
    sheet.getRange(1, 4).setNote('Необязательно. Свой бланк Google Docs. Если пусто, используется общий бланк с листа «Настройки».');
    sheet.getRange(1, 5).setNote('Дополнительные правила для модели именно этого шаблона.');
    sheet.getRange(1, 6).setNote('Снимите галочку, чтобы шаблон не выбирался автоматически и вручную.');
    if (sheet.getLastRow() < 2) {
      KpCore.getDefaultTemplates().forEach(function (item) {
        sheet.appendRow([item.name, item.when, item.value, item.docId, item.prompt, true]);
      });
    }
    var rows = Math.min(200, Math.max(sheet.getMaxRows() - 1, 1));
    var whenRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['категория клиента', 'вид продукции', 'по умолчанию'], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 2, rows, 1).setDataValidation(whenRule);
    sheet.getRange(2, 6, rows, 1).insertCheckboxes();
    return sheet;
  }

  function setup() {
    var ss = spreadsheet();
    var data = ensureSheet(ss, DATA_SHEET);
    migrateLegacyHeaders(data);
    if (data.getMaxColumns() < HEADERS.length) {
      data.insertColumnsAfter(data.getMaxColumns(), HEADERS.length - data.getMaxColumns());
    }
    data.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    styleHeader(data, HEADERS.length);
    data.setColumnWidth(colIndex('Название компании'), 220);
    data.setColumnWidth(colIndex('Дата'), 120);
    data.setColumnWidth(colIndex('Категория клиента'), 180);
    data.setColumnWidth(colIndex('Потребности клиента'), 340);
    data.setColumnWidth(colIndex('Вид продукции'), 200);
    data.setColumnWidth(colIndex('Шаблон'), 180);
    data.setColumnWidth(colIndex('К генерации'), 130);
    data.setColumnWidth(colIndex('Текст КП'), 460);
    data.setColumnWidth(colIndex('Ссылка на документ'), 240);
    data.setColumnWidth(colIndex('Статус'), 280);
    data.setColumnWidth(colIndex('Когда сгенерировано'), 170);
    data.setColumnWidth(colIndex('Применён шаблон'), 220);
    data.getRange(1, colIndex('Дата'), data.getMaxRows(), 1).setNumberFormat('dd.MM.yyyy');
    data.getRange(1, colIndex('Потребности клиента'), data.getMaxRows(), 1).setWrap(true);
    data.getRange(1, colIndex('Текст КП'), data.getMaxRows(), 1).setWrap(true);
    data.getRange(1, colIndex('Статус'), data.getMaxRows(), 1).setWrap(true);
    data.getRange(1, colIndex('Категория клиента')).setNote('Необязательно. Если столбец «Шаблон» пуст, по категории подбирается строка на листе «Шаблоны». Например: дистрибьютор, розница.');
    data.getRange(1, colIndex('Шаблон')).setNote('Необязательно. Пусто — шаблон выбирается сам: сначала категория клиента, затем вид продукции, затем шаблон «по умолчанию».');
    data.getRange(1, colIndex('К генерации')).setNote('Поставьте галочку и выберите «КП → Сгенерировать отмеченные». Если включена автогенерация, текст создаётся сразу по галочке и перезаписывает ячейку. Прошлый вариант остаётся на листе «История».');
    data.getRange(1, colIndex('Текст КП')).setNote('Текст можно править вручную. Повторная генерация спросит подтверждение и заменит текст. Предыдущая версия сохранится на листе «История».');
    data.getRange(1, colIndex('Применён шаблон')).setNote('Заполняется скриптом: какой шаблон сработал и почему. Вручную этот столбец не заполняют.');
    var checkboxRows = Math.min(499, Math.max(data.getMaxRows() - 1, 1));
    data.getRange(2, colIndex('К генерации'), checkboxRows, 1).insertCheckboxes();
    applyStatusColors(data);

    var props = PropertiesService.getScriptProperties();
    if (props.getProperty(SAMPLE_FLAG) !== 'yes' && data.getLastRow() < 2) {
      data.appendRow([
        'ООО «Северная закуска»',
        new Date(),
        'дистрибьютор',
        'Нужна поставка пищевой гибкой упаковки для линейки снеков. Тираж от 10 000 упаковок, важны срок изготовления и допуск к контакту с пищевой продукцией. Сейчас упаковку возят от другого поставщика, сроки срываются.',
        'Пищевая гибкая упаковка',
        '',
        false,
        '',
        '',
        'Пример — можно сгенерировать или удалить',
        '',
        ''
      ]);
      data.getRange(2, 1, 1, HEADERS.length).setBackground('#fff8e7');
      props.setProperty(SAMPLE_FLAG, 'yes');
    }
    if (!data.getFilter()) data.getDataRange().createFilter();

    var settings = ensureSheet(ss, SETTINGS_SHEET);
    settings.getRange(1, 1, 1, 3).setValues([['Параметр', 'Значение', 'Пояснение']]);
    styleHeader(settings, 3);
    settings.setColumnWidth(1, 260);
    settings.setColumnWidth(2, 360);
    settings.setColumnWidth(3, 520);
    settings.getRange('B:B').setNumberFormat('@').setWrap(true);
    settings.getRange('C:C').setWrap(true);
    upsertKeyRows(settings, KpCore.getDefaultSettings(), false);
    var outputCell = findSettingCell(settings, KpCore.SETTING_KEYS.output);
    if (outputCell) {
      var rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(['ячейка', 'документ', 'ячейка и документ'], true)
        .setAllowInvalid(false)
        .build();
      outputCell.setDataValidation(rule);
    }

    var prompt = ensureSheet(ss, PROMPT_SHEET);
    prompt.getRange(1, 1, 1, 3).setValues([['Блок', 'Что писать модели', 'Пояснение']]);
    styleHeader(prompt, 3);
    prompt.setColumnWidth(1, 220);
    prompt.setColumnWidth(2, 640);
    prompt.setColumnWidth(3, 360);
    prompt.getRange('A:A').setBackground('#f3f3f3');
    prompt.getRange(1, 1, 1, 3).setBackground('#1f4e79').setFontColor('#ffffff');
    prompt.getRange('B:C').setWrap(true);
    upsertKeyRows(prompt, KpCore.getDefaultPromptRows().map(function (row) {
      return { key: row[0], value: row[1], hint: row[2] };
    }), false);

    var templates = setupTemplateSheet(ss);
    applyTemplateDropdown(data);
    var history = ensureHistorySheet(true);

    removeEmptyDefaultSheet(ss);
    moveSheet(ss, data, 1);
    moveSheet(ss, settings, 2);
    moveSheet(ss, prompt, 3);
    moveSheet(ss, templates, 4);
    moveSheet(ss, history, 5);
    data.activate();
    return 'Листы готовы. На «Шаблоны» можно задать бланки по категории клиента и виду продукции. Каждая генерация пишется на лист «История». Уже введённые значения не перезаписаны.';
  }

  function applyTemplateDropdown(data) {
    var templateSheet = spreadsheet().getSheetByName(TEMPLATES_SHEET);
    var rows = Math.min(499, Math.max(data.getMaxRows() - 1, 1));
    var range = data.getRange(2, colIndex('Шаблон'), rows, 1);
    if (!templateSheet || templateSheet.getLastRow() < 2) {
      range.clearDataValidations();
      return;
    }
    var endRow = Math.min(templateSheet.getMaxRows(), Math.max(templateSheet.getLastRow() + 15, 2));
    var listRange = templateSheet.getRange(2, 1, endRow - 1, 1);
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(listRange, true)
      .setAllowInvalid(true)
      .build();
    range.setDataValidation(rule);
  }

  function findSettingCell(sheet, key) {
    var values = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0] || '').trim() === key) return sheet.getRange(i + 1, 2);
    }
    return null;
  }

  function moveSheet(ss, sheet, position) {
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(position);
  }

  function removeEmptyDefaultSheet(ss) {
    var names = ['Лист1', 'Sheet1'];
    for (var i = 0; i < names.length; i++) {
      var leftover = ss.getSheetByName(names[i]);
      if (leftover && ss.getSheets().length > 1 && leftover.getLastRow() === 0 && leftover.getLastColumn() === 0) {
        ss.deleteSheet(leftover);
      }
    }
  }

  function applyStatusColors(sheet) {
    var statusCol = colIndex('Статус');
    var rules = sheet.getConditionalFormatRules();
    for (var i = 0; i < rules.length; i++) {
      var ranges = rules[i].getRanges();
      for (var r = 0; r < ranges.length; r++) {
        if (ranges[r].getColumn() <= statusCol && ranges[r].getLastColumn() >= statusCol) return;
      }
    }
    var range = sheet.getRange(2, statusCol, Math.max(sheet.getMaxRows() - 1, 1), 1);
    rules.push(
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Готово').setBackground('#d9ead3').setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Готово').setBackground('#d9ead3').setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Ошибка').setBackground('#f4cccc').setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Генерация…').setBackground('#fff2cc').setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Заполните').setBackground('#fce5cd').setRanges([range]).build()
    );
    sheet.setConditionalFormatRules(rules);
  }

  function resetPrompt() {
    var ui = SpreadsheetApp.getUi();
    var answer = ui.alert(
      'Вернуть промпт по умолчанию',
      'Столбец B на листе «Промпт» будет заменён стандартными формулировками.',
      ui.ButtonSet.YES_NO
    );
    if (answer !== ui.Button.YES) return 'Сброс промпта отменён.';
    var prompt = getRequiredSheet(PROMPT_SHEET);
    upsertKeyRows(prompt, KpCore.getDefaultPromptRows().map(function (row) {
      return { key: row[0], value: row[1], hint: row[2] };
    }), true);
    return 'На листе «Промпт» снова стандартные формулировки. Их можно править.';
  }

  function promptForApiKey() {
    var ui = SpreadsheetApp.getUi();
    var current = getApiKey();
    var hint = current
      ? 'Ключ уже сохранён. Вставьте новый, чтобы заменить его. Старый ключ на экране не показывается.'
      : 'Вставьте ключ OpenAI (обычно начинается с sk-). Он сохранится в свойствах скрипта, не в ячейке таблицы.';
    var result = ui.prompt('API-ключ OpenAI', hint, ui.ButtonSet.OK_CANCEL);
    if (result.getSelectedButton() !== ui.Button.OK) return 'Сохранение ключа отменено.';
    var key = String(result.getResponseText() || '').trim().replace(/^Bearer\s+/i, '');
    if (key.length < 20 || /\s/.test(key)) {
      return 'Ключ не сохранён: вставьте полный ключ одной строкой, без пробелов.';
    }
    PropertiesService.getScriptProperties().setProperty(API_KEY_PROP, key);
    return 'Ключ сохранён. Проверьте его командой КП → Настройки → Проверить подключение.';
  }

  function testConnection() {
    var apiKey = getApiKey();
    if (!apiKey) return 'API-ключ не задан. Меню КП → Настройки → Указать API-ключ.';
    var settings = readSettings();
    var payload = KpCore.buildChatPayload(settings.model, 0, 100, 'Ответь только JSON.', 'Верни {"ok":true}');
    var content = requestModelText(apiKey, payload);
    return 'Подключение работает. Модель ' + settings.model + ' ответила: ' + content.substring(0, 180);
  }

  function installTrigger() {
    var ss = spreadsheet();
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'onEditGenerate') {
        return 'Автогенерация по галочке уже включена. Документы создаются от имени того, кто её включал.';
      }
    }
    ScriptApp.newTrigger('onEditGenerate').forSpreadsheet(ss).onEdit().create();
    return 'Автогенерация включена. Галочка в столбце «К генерации» сразу запускает текст и перезаписывает ячейку без вопроса. Документ принадлежит тому, кто включил эту настройку.';
  }

  function removeTrigger() {
    var triggers = ScriptApp.getProjectTriggers();
    var removed = 0;
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'onEditGenerate') {
        ScriptApp.deleteTrigger(triggers[i]);
        removed++;
      }
    }
    return removed ? 'Автогенерация по галочке выключена.' : 'Автогенерация и так была выключена.';
  }

  function showSidebar() {
    var html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('Генерация КП');
    SpreadsheetApp.getUi().showSidebar(html);
  }

  function showHelp() {
    var html = HtmlService.createHtmlOutputFromFile('Instruction').setWidth(760).setHeight(560);
    SpreadsheetApp.getUi().showModalDialog(html, 'Как пользоваться генератором КП');
  }

  function buildMenu() {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('КП')
      .addItem('Панель генерации', 'showGeneratorSidebar')
      .addItem('Сгенерировать для текущей строки', 'generateActiveRow')
      .addItem('Сгенерировать отмеченные', 'generateCheckedRows')
      .addItem('Сгенерировать все пустые', 'generateEmptyRows')
      .addSeparator()
      .addItem('Как пользоваться', 'showInstruction')
      .addSeparator()
      .addSubMenu(ui.createMenu('Настройки')
        .addItem('Указать API-ключ OpenAI', 'setApiKey')
        .addItem('Проверить подключение', 'testOpenAiConnection')
        .addItem('Первичная настройка листов', 'setupSheets')
        .addItem('Вернуть промпт по умолчанию', 'resetPromptDefaults')
        .addItem('Включить генерацию по галочке', 'installEditTrigger')
        .addItem('Выключить генерацию по галочке', 'removeEditTrigger'))
      .addToUi();
  }

  return {
    withUserMessage: withUserMessage,
    generateActive: generateActive,
    runBatch: runBatch,
    handleEdit: handleEdit,
    setup: setup,
    resetPrompt: resetPrompt,
    promptForApiKey: promptForApiKey,
    testConnection: testConnection,
    installTrigger: installTrigger,
    removeTrigger: removeTrigger,
    showSidebar: showSidebar,
    showHelp: showHelp,
    buildMenu: buildMenu
  };
})();

function onOpen() {
  KpSheet.buildMenu();
}

function showGeneratorSidebar() {
  KpSheet.showSidebar();
}

function showInstruction() {
  KpSheet.showHelp();
}

function generateActiveRow() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.generateActive();
  });
}

function generateCheckedRows() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.runBatch('checked');
  });
}

function generateEmptyRows() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.runBatch('empty');
  });
}

function setupSheets() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.setup();
  });
}

function resetPromptDefaults() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.resetPrompt();
  });
}

function setApiKey() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.promptForApiKey();
  });
}

function testOpenAiConnection() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.testConnection();
  });
}

function installEditTrigger() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.installTrigger();
  });
}

function removeEditTrigger() {
  return KpSheet.withUserMessage(function () {
    return KpSheet.removeTrigger();
  });
}

function onEditGenerate(e) {
  KpSheet.handleEdit(e);
}
