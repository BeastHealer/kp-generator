/**
 * Чистые функции генератора КП: промпт, разбор ответа, текст предложения.
 * Не вызывают сервисы Google. В редакторе Apps Script этот файл не запускают вручную.
 */
var KpCore = (function () {
  var PROMPT_KEYS = {
    role: 'Роль',
    greeting: 'Обращение',
    essence: 'Суть предложения',
    benefits: 'Выгоды',
    cta: 'Призыв к действию',
    extra: 'Дополнительно'
  };

  var SETTING_KEYS = {
    model: 'Модель',
    output: 'Куда сохранять',
    template: 'ID шаблона Google Docs',
    folder: 'ID папки Google Drive',
    company: 'Наша компания',
    manager: 'Менеджер',
    role: 'Должность',
    phone: 'Телефон',
    email: 'Email',
    website: 'Сайт',
    temperature: 'Температура',
    maxTokens: 'Максимум токенов'
  };

  function getDefaultPromptRows() {
    return [
      [PROMPT_KEYS.role,
        'Ты менеджер по продажам и готовишь коммерческие предложения. Тон деловой, тёплый и конкретный: как у человека, который внимательно прочитал запрос, а не как у шаблонной рассылки.',
        'Системная инструкция. Задаёт роль и тон. Название в столбце A не меняйте.'],
      [PROMPT_KEYS.greeting,
        '2–4 предложения. Обратись к компании по названию, поблагодари за интерес и коротко перескажи запрос своими словами, чтобы клиент увидел, что его поняли. Не начинай с «Уважаемые дамы и господа».',
        'Правила блока «Обращение».'],
      [PROMPT_KEYS.essence,
        'Объясни, что именно предлагается по указанному виду продукции и как это закрывает потребности. Сначала 2–3 предложения, затем 3–5 пунктов состава поставки или работ. Каждый пункт с новой строки и начинается с «— ». Бери только то, что следует из вводных и из самого вида продукции, без выдуманных характеристик.',
        'Правила блока «Суть предложения».'],
      [PROMPT_KEYS.benefits,
        '3–5 выгод именно для этого клиента. Каждая с новой строки и начинается с «— ». В строке назови выгоду и поясни, зачем она при такой потребности. Не пиши общих фраз, которые можно поставить в любое письмо.',
        'Правила блока «Выгоды».'],
      [PROMPT_KEYS.cta,
        'Один понятный следующий шаг: созвон или уточнение вводных. Если у отправителя указаны имя, телефон или email, приведи их. Без искусственной срочности и давления.',
        'Правила блока «Призыв к действию».'],
      [PROMPT_KEYS.extra,
        'Объём всего предложения примерно 250–500 слов. Не добавляй внутрь блоков свои заголовки: их поставит шаблон. Не используй markdown, звёздочки и решётки. Валюту и единицы измерения сохраняй такими, как в запросе.',
        'Общие ограничения: объём, формат, тон.']
    ];
  }

  function getDefaultSettings() {
    return [
      { key: SETTING_KEYS.model, value: 'gpt-4o-mini', hint: 'Имя модели OpenAI. Если сервис пишет, что модель не найдена, укажите gpt-4o-mini или gpt-4.1-mini.' },
      { key: SETTING_KEYS.output, value: 'ячейка и документ', hint: 'Одно из значений: ячейка, документ, ячейка и документ.' },
      { key: SETTING_KEYS.template, value: '', hint: 'Общий бланк Google Docs, если у выбранного шаблона на листе «Шаблоны» нет своего ID. Метки вроде {{СУТЬ}} ставьте отдельным абзацем.' },
      { key: SETTING_KEYS.folder, value: '', hint: 'Необязательно. Ссылка на папку Drive или её ID. Папка должна быть доступна тому, кто нажимает генерацию.' },
      { key: SETTING_KEYS.company, value: '', hint: 'Как представляется ваша компания в подписи и в тексте.' },
      { key: SETTING_KEYS.manager, value: '', hint: 'Имя менеджера для подписи и призыва к действию.' },
      { key: SETTING_KEYS.role, value: '', hint: 'Должность менеджера.' },
      { key: SETTING_KEYS.phone, value: '', hint: 'Телефон для подписи.' },
      { key: SETTING_KEYS.email, value: '', hint: 'Email для подписи.' },
      { key: SETTING_KEYS.website, value: '', hint: 'Сайт для подписи.' },
      { key: SETTING_KEYS.temperature, value: '0.7', hint: '0 — более ровно и предсказуемо, 1 — свободнее. Обычно хватает 0,4–0,8.' },
      { key: SETTING_KEYS.maxTokens, value: '2500', hint: 'Верхняя граница длины ответа. Если текст обрывается, увеличьте до 4000.' }
    ];
  }

  function normalizeOutputMode(value) {
    var mode = String(value || '').trim().toLowerCase();
    if (mode === 'ячейка' || mode === 'cell') return 'cell';
    if (mode === 'документ' || mode === 'doc' || mode === 'docs') return 'doc';
    if (mode === 'ячейка и документ' || mode === 'both' || mode === '') return 'both';
    return '';
  }

  function parseNumber(value, fallback, min, max) {
    if (value === '' || value === null || typeof value === 'undefined') return fallback;
    var number = typeof value === 'number'
      ? value
      : parseFloat(String(value).replace(/\s/g, '').replace(',', '.'));
    if (isNaN(number)) return fallback;
    if (number < min) return min;
    if (number > max) return max;
    return number;
  }

  function validateRow(data) {
    var missing = [];
    if (!data || !String(data.company || '').trim()) missing.push('название компании');
    if (!data || !String(data.needs || '').trim()) missing.push('потребности клиента');
    if (!data || !String(data.product || '').trim()) missing.push('вид продукции');
    if (missing.length) {
      return { ok: false, message: 'Заполните: ' + missing.join(', ') + '.' };
    }
    return { ok: true, message: '' };
  }

  function clipText(value, maxLen) {
    var text = String(value || '');
    var limit = maxLen > 0 ? maxLen : text.length;
    if (text.length <= limit) return { text: text, clipped: false };
    return { text: text.substring(0, limit), clipped: true };
  }

  function buildSystemPrompt(roleText) {
    return [
      String(roleText || '').trim(),
      '',
      'Жёсткие правила, их нельзя нарушать:',
      'Не выдумывай цены, скидки, сроки, остатки, сертификаты, кейсы и юридические обещания, если их нет во входных данных.',
      'Не обещай того, чего нет в потребностях клиента и в карточке отправителя.',
      'Пиши по-русски.',
      'Ответ — только JSON-объект с ключами greeting, essence, benefits, cta.'
    ].join('\n');
  }

  function normalizeMatch(value) {
    return String(value || '').trim().toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ');
  }

  function normalizeTemplateWhen(value) {
    var text = normalizeMatch(value);
    if (!text || text === 'по умолчанию' || text === 'умолчанию' || text === 'default') return 'default';
    if (text === 'категория клиента' || text === 'категория' || text === 'клиент' || text === 'category') return 'category';
    if (text === 'вид продукции' || text === 'продукция' || text === 'продукт' || text === 'product') return 'product';
    return '';
  }

  function termMatchesField(field, ruleValue) {
    var hay = normalizeMatch(field);
    var terms = String(ruleValue || '').split(/[,;|/]/);
    if (!hay) return false;
    for (var i = 0; i < terms.length; i++) {
      var term = normalizeMatch(terms[i]);
      if (!term) continue;
      if (hay === term || (term.length >= 4 && hay.indexOf(term) !== -1)) return true;
      var words = term.split(' ').filter(function (word) { return word.length >= 4; });
      if (words.length < 2) continue;
      var allWords = true;
      for (var w = 0; w < words.length; w++) {
        if (hay.indexOf(words[w]) === -1) allWords = false;
      }
      if (allWords) return true;
    }
    return false;
  }

  function getDefaultTemplates() {
    return [
      {
        name: 'Базовый',
        when: 'по умолчанию',
        value: '',
        docId: '',
        prompt: 'Универсальное коммерческое предложение. Тон деловой и конкретный, без отраслевого жаргона, которого нет в запросе.',
        enabled: true
      },
      {
        name: 'Для дистрибьютора',
        when: 'категория клиента',
        value: 'дистрибьютор, оптовик',
        docId: '',
        prompt: 'Пиши для оптового покупателя: регулярные поставки, понятный повторный заказ и логистика. Не называй розничные цены, скидки и отсрочку, если их нет во вводных.',
        enabled: true
      },
      {
        name: 'Для розницы',
        when: 'категория клиента',
        value: 'розница, магазин, сеть',
        docId: '',
        prompt: 'Пиши для розничной точки или сети: полка, оборачиваемость и простота заказа. Не обещай маркетинговую поддержку и выкладку, если их нет во вводных.',
        enabled: true
      },
      {
        name: 'Пищевая упаковка',
        when: 'вид продукции',
        value: 'пищевая упаковка',
        docId: '',
        prompt: 'Это предложение про упаковку для пищевой продукции. Держись вида продукции из запроса. Пищевой допуск, тираж и срок упоминай только если они есть во вводных.',
        enabled: true
      }
    ];
  }

  function selectTemplate(templates, request) {
    var list = templates || [];
    var asked = normalizeMatch(request && request.templateName);
    if (asked) {
      var found = null;
      for (var i = 0; i < list.length; i++) {
        if (normalizeMatch(list[i] && list[i].name) === asked) {
          found = list[i];
          break;
        }
      }
      if (!found) {
        return { ok: false, message: 'Шаблон «' + String(request.templateName).trim() + '» не найден на листе «Шаблоны».' };
      }
      if (!found.enabled) {
        return { ok: false, message: 'Шаблон «' + found.name + '» выключен на листе «Шаблоны». Включите его или очистите столбец «Шаблон».' };
      }
      return { ok: true, template: found, reason: 'explicit' };
    }

    var categoryHit = null;
    var productHit = null;
    var defaultHit = null;
    for (var n = 0; n < list.length; n++) {
      var item = list[n];
      if (!item || !item.enabled || !String(item.name || '').trim()) continue;
      var when = normalizeTemplateWhen(item.when);
      if (!categoryHit && when === 'category' && termMatchesField(request && request.category, item.value)) categoryHit = item;
      if (!productHit && when === 'product' && termMatchesField(request && request.product, item.value)) productHit = item;
      if (!defaultHit && when === 'default') defaultHit = item;
    }
    if (categoryHit) return { ok: true, template: categoryHit, reason: 'category' };
    if (productHit) return { ok: true, template: productHit, reason: 'product' };
    if (defaultHit) return { ok: true, template: defaultHit, reason: 'default' };
    return { ok: true, template: null, reason: 'none' };
  }

  function selectionReasonLabel(reason) {
    if (reason === 'explicit') return 'выбран в строке';
    if (reason === 'category') return 'по категории клиента';
    if (reason === 'product') return 'по виду продукции';
    if (reason === 'default') return 'по умолчанию';
    return 'общий бланк из настроек';
  }

  function buildUserPrompt(data, blocks, our, template) {
    var sender = our || {};
    var lines = [
      'Составь коммерческое предложение по входным данным.',
      '',
      'Входные данные:',
      'Компания клиента: ' + data.company,
      'Дата: ' + data.dateText,
      'Категория клиента: ' + (data.category || 'не указана'),
      'Потребности клиента: ' + data.needs,
      'Вид продукции: ' + data.product,
      '',
      'Отправитель:',
      'Наша компания: ' + (sender.company || 'не указана'),
      'Менеджер: ' + (sender.manager || 'не указан'),
      'Должность: ' + (sender.role || 'не указана'),
      'Телефон: ' + (sender.phone || 'не указан'),
      'Email: ' + (sender.email || 'не указан'),
      'Сайт: ' + (sender.website || 'не указан'),
      '',
      'Требования к блоку «Обращение»:',
      blocks.greeting,
      '',
      'Требования к блоку «Суть предложения»:',
      blocks.essence,
      '',
      'Требования к блоку «Выгоды»:',
      blocks.benefits,
      '',
      'Требования к блоку «Призыв к действию»:',
      blocks.cta,
      '',
      'Дополнительные требования:',
      blocks.extra
    ];
    if (template && String(template.prompt || '').trim()) {
      lines.push('');
      lines.push('Требования шаблона «' + template.name + '»:');
      lines.push(String(template.prompt).trim());
    }
    lines.push('');
    lines.push('Верни только JSON-объект без пояснений и без markdown. Ключи строго такие:');
    lines.push('{"greeting":"...","essence":"...","benefits":"...","cta":"..."}');
    lines.push('Переносы строк внутри значения кодируй как \\n в JSON. Не используй символы markdown ** и #.');
    return lines.join('\n');
  }

  function buildChatPayload(model, temperature, maxTokens, system, user) {
    return {
      model: model,
      temperature: temperature,
      max_tokens: maxTokens,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: system },
        { role: 'user', content: user }
      ]
    };
  }

  function parseJsonLoose(raw) {
    var text = String(raw || '').trim();
    if (!text) {
      throw new Error('Модель вернула пустой ответ. Повторите генерацию.');
    }
    text = text.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
    try {
      return JSON.parse(text);
    } catch (firstError) {
      var start = text.indexOf('{');
      var end = text.lastIndexOf('}');
      if (start === -1 || end <= start) {
        throw new Error('Модель вернула не JSON. Повторите генерацию или упростите текст на листе «Промпт».');
      }
      try {
        return JSON.parse(text.substring(start, end + 1));
      } catch (secondError) {
        throw new Error('Модель вернула не JSON. Повторите генерацию или упростите текст на листе «Промпт».');
      }
    }
  }

  function requirePart(parsed, field, label) {
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      throw new Error('Модель вернула не тот формат JSON.');
    }
    var value = parsed[field];
    if (typeof value !== 'string' || !value.trim()) {
      throw new Error('В ответе модели нет блока «' + label + '». Повторите генерацию.');
    }
    return value.trim();
  }

  function parseModelJson(raw) {
    var parsed = parseJsonLoose(raw);
    return {
      greeting: requirePart(parsed, 'greeting', 'Обращение'),
      essence: requirePart(parsed, 'essence', 'Суть предложения'),
      benefits: requirePart(parsed, 'benefits', 'Выгоды'),
      cta: requirePart(parsed, 'cta', 'Призыв к действию')
    };
  }

  function extractMessageContent(apiJson) {
    if (!apiJson || !apiJson.choices || !apiJson.choices.length) {
      throw new Error('В ответе OpenAI нет текста.');
    }
    var choice = apiJson.choices[0] || {};
    var message = choice.message || {};
    var content = message.content;
    var text = '';
    if (typeof content === 'string') {
      text = content;
    } else if (Array.isArray(content)) {
      text = content.map(function (part) {
        if (!part) return '';
        if (typeof part === 'string') return part;
        return part.text || '';
      }).join('');
    } else {
      throw new Error('Не удалось прочитать текст ответа OpenAI.');
    }
    if (!String(text).trim()) {
      throw new Error('OpenAI вернул пустой текст.');
    }
    return {
      content: text,
      finishReason: choice.finish_reason || ''
    };
  }

  function formatOpenAiError(code, bodyText) {
    var apiMessage = '';
    try {
      var parsed = JSON.parse(bodyText || '');
      if (parsed && parsed.error && parsed.error.message) {
        apiMessage = String(parsed.error.message);
      }
    } catch (ignore) {}

    if (code === 401) {
      return 'Ключ OpenAI отклонён. Укажите действующий ключ: КП → Настройки → Указать API-ключ.';
    }
    if (code === 429) {
      return 'Превышен лимит OpenAI. Подождите и повторите. Если ошибка остаётся, проверьте баланс и лимиты ключа.';
    }
    if (code === 404 || /model_not_found|does not exist|is not found|invalid model/i.test(apiMessage)) {
      return 'Модель не найдена или недоступна этому ключу. Измените параметр «Модель» на листе «Настройки». Ответ сервиса: ' + (apiMessage || String(code));
    }
    return 'OpenAI ответил с кодом ' + code + (apiMessage ? ': ' + apiMessage : '.');
  }

  function formatSignatureLines(our) {
    var sender = our || {};
    var lines = [];
    if (sender.manager) {
      lines.push(sender.manager + (sender.role ? ', ' + sender.role : ''));
    }
    if (sender.company) lines.push(sender.company);
    if (sender.phone) lines.push(sender.phone);
    if (sender.email) lines.push(sender.email);
    if (sender.website) lines.push(sender.website);
    if (!lines.length) return [];
    return ['С уважением,'].concat(lines);
  }

  function composeProposal(data, parts, our) {
    var lines = [
      'Коммерческое предложение',
      'для ' + data.company,
      data.dateText,
      'Продукция: ' + data.product,
      '',
      'Обращение',
      parts.greeting,
      '',
      'Суть предложения',
      parts.essence,
      '',
      'Выгоды',
      parts.benefits,
      '',
      'Призыв к действию',
      parts.cta
    ];
    var signature = formatSignatureLines(our);
    if (signature.length) {
      lines.push('');
      lines = lines.concat(signature);
    }
    return lines.join('\n');
  }

  function buildPlaceholderMap(data, parts, our, fullText) {
    var sender = our || {};
    return {
      '{{КОМПАНИЯ}}': data.company || '',
      '{{ДАТА}}': data.dateText || '',
      '{{ПОТРЕБНОСТИ}}': data.needs || '',
      '{{ПРОДУКЦИЯ}}': data.product || '',
      '{{ОБРАЩЕНИЕ}}': parts.greeting || '',
      '{{СУТЬ}}': parts.essence || '',
      '{{ВЫГОДЫ}}': parts.benefits || '',
      '{{ПРИЗЫВ}}': parts.cta || '',
      '{{КП}}': fullText || '',
      '{{НАША_КОМПАНИЯ}}': sender.company || '',
      '{{МЕНЕДЖЕР}}': sender.manager || '',
      '{{ДОЛЖНОСТЬ}}': sender.role || '',
      '{{ТЕЛЕФОН}}': sender.phone || '',
      '{{EMAIL}}': sender.email || '',
      '{{САЙТ}}': sender.website || '',
      '{{КАТЕГОРИЯ}}': data.category || '',
      '{{ШАБЛОН}}': data.appliedTemplate || ''
    };
  }

  function applyPlaceholders(text, map) {
    var result = String(text == null ? '' : text);
    var keys = Object.keys(map || {});
    for (var i = 0; i < keys.length; i++) {
      var value = map[keys[i]];
      result = result.split(keys[i]).join(value == null ? '' : String(value));
    }
    return result;
  }

  function extractDriveId(value) {
    var source = String(value || '').trim();
    if (!source) return '';
    var fromDoc = source.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
    if (fromDoc) return fromDoc[1];
    var fromFolder = source.match(/\/folders\/([a-zA-Z0-9_-]{20,})/);
    if (fromFolder) return fromFolder[1];
    var fromQuery = source.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
    if (fromQuery) return fromQuery[1];
    if (/^[a-zA-Z0-9_-]{20,}$/.test(source)) return source;
    return '';
  }

  function buildDocName(company, dateText) {
    var base = 'КП — ' + String(company || 'без компании') + ' — ' + String(dateText || '');
    return base.replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 120);
  }

  function escapeRegExp(value) {
    return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  return {
    PROMPT_KEYS: PROMPT_KEYS,
    SETTING_KEYS: SETTING_KEYS,
    getDefaultPromptRows: getDefaultPromptRows,
    getDefaultSettings: getDefaultSettings,
    getDefaultTemplates: getDefaultTemplates,
    selectTemplate: selectTemplate,
    selectionReasonLabel: selectionReasonLabel,
    normalizeTemplateWhen: normalizeTemplateWhen,
    normalizeOutputMode: normalizeOutputMode,
    parseNumber: parseNumber,
    validateRow: validateRow,
    clipText: clipText,
    buildSystemPrompt: buildSystemPrompt,
    buildUserPrompt: buildUserPrompt,
    buildChatPayload: buildChatPayload,
    parseModelJson: parseModelJson,
    extractMessageContent: extractMessageContent,
    formatOpenAiError: formatOpenAiError,
    formatSignatureLines: formatSignatureLines,
    composeProposal: composeProposal,
    buildPlaceholderMap: buildPlaceholderMap,
    applyPlaceholders: applyPlaceholders,
    extractDriveId: extractDriveId,
    buildDocName: buildDocName,
    escapeRegExp: escapeRegExp
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = KpCore;
}
