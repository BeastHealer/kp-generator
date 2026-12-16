var assert = require('assert');
var fs = require('fs');
var path = require('path');
var KpCore = require('../apps-script/kpCore.gs');

var data = {
  company: 'ООО «Северная закуска»',
  dateText: '13.12.2026',
  needs: 'Нужна упаковка, тираж от 10 000.',
  product: 'Пищевая гибкая упаковка'
};

var parts = {
  greeting: 'Здравствуйте.',
  essence: 'Поставим упаковку.\n— Плёнка\n— Печать',
  benefits: '— Срок\n— Допуск',
  cta: 'Давайте созвонимся.'
};

var our = {
  company: 'УпакСнаб',
  manager: 'Анна Смирнова',
  role: 'менеджер',
  phone: '+7 900 000-00-00',
  email: 'anna@example.com',
  website: 'example.com'
};

function test(name, fn) {
  try {
    fn();
    console.log('ok  ' + name);
  } catch (error) {
    console.error('FAIL ' + name);
    throw error;
  }
}

test('в промпте есть все четыре блока и жёсткий запрет выдумывать цены', function () {
  var rows = KpCore.getDefaultPromptRows();
  var names = rows.map(function (row) { return row[0]; });
  Object.keys(KpCore.PROMPT_KEYS).forEach(function (key) {
    assert.ok(names.indexOf(KpCore.PROMPT_KEYS[key]) !== -1, key);
  });
  var system = KpCore.buildSystemPrompt(rows[0][1]);
  assert.ok(system.indexOf('Не выдумывай цены') !== -1);
  var blocks = {
    greeting: 'правило обращения',
    essence: 'правило сути',
    benefits: 'правило выгод',
    cta: 'правило призыва',
    extra: 'коротко'
  };
  var user = KpCore.buildUserPrompt(data, blocks, our);
  assert.ok(user.indexOf(data.company) !== -1);
  assert.ok(user.indexOf(data.needs) !== -1);
  assert.ok(user.indexOf('правило выгод') !== -1);
  assert.ok(user.indexOf('sk-') === -1);
});

test('режим сохранения и числа с запятой', function () {
  assert.strictEqual(KpCore.normalizeOutputMode('ячейка'), 'cell');
  assert.strictEqual(KpCore.normalizeOutputMode('Документ'), 'doc');
  assert.strictEqual(KpCore.normalizeOutputMode('ячейка и документ'), 'both');
  assert.strictEqual(KpCore.normalizeOutputMode(''), 'both');
  assert.strictEqual(KpCore.normalizeOutputMode('почта'), '');
  assert.strictEqual(KpCore.parseNumber('0,7', 0.1, 0, 1.5), 0.7);
  assert.strictEqual(KpCore.parseNumber(3, 0.7, 0, 1.5), 1.5);
  assert.strictEqual(KpCore.parseNumber('', 2500, 300, 8000), 2500);
});

test('пустая строка не уходит в генерацию', function () {
  var result = KpCore.validateRow({ company: 'A', needs: '', product: 'B' });
  assert.strictEqual(result.ok, false);
  assert.ok(result.message.indexOf('потребности клиента') !== -1);
  assert.strictEqual(KpCore.validateRow(data).ok, true);
});

test('JSON модели читается из ограждения и из текста вокруг', function () {
  var raw = '```json\n{"greeting":"А","essence":"Б","benefits":"В","cta":"Г"}\n```';
  var parsed = KpCore.parseModelJson(raw);
  assert.strictEqual(parsed.greeting, 'А');
  var wrapped = 'Вот ответ {"greeting":"А","essence":"Б","benefits":"В","cta":"Г"} спасибо';
  assert.strictEqual(KpCore.parseModelJson(wrapped).cta, 'Г');
  assert.throws(function () {
    KpCore.parseModelJson('{"greeting":"","essence":"Б","benefits":"В","cta":"Г"}');
  }, /Обращение/);
});

test('текст ответа OpenAI и ошибки ключа', function () {
  var extracted = KpCore.extractMessageContent({
    choices: [{
      finish_reason: 'stop',
      message: { content: [{ type: 'text', text: '{"ok":true}' }] }
    }]
  });
  assert.strictEqual(extracted.content, '{"ok":true}');
  assert.strictEqual(
    KpCore.formatOpenAiError(401, '{"error":{"message":"bad"}}').indexOf('отклонён') !== -1,
    true
  );
  assert.ok(KpCore.formatOpenAiError(429, '{}').indexOf('лимит') !== -1);
  assert.ok(KpCore.formatOpenAiError(400, '{"error":{"message":"response_format is not supported for this model"}}').indexOf('не найдена') === -1);
});

test('КП собирается из четырёх блоков, подпись только при контактах', function () {
  var text = KpCore.composeProposal(data, parts, our);
  ['Обращение', 'Суть предложения', 'Выгоды', 'Призыв к действию', 'Анна Смирнова', data.company].forEach(function (piece) {
    assert.ok(text.indexOf(piece) !== -1, piece);
  });
  var bare = KpCore.composeProposal(data, parts, {});
  assert.strictEqual(bare.indexOf('С уважением'), -1);
  assert.deepStrictEqual(KpCore.formatSignatureLines({}), []);
});

test('метки шаблона совпадают с бланком', function () {
  var map = KpCore.buildPlaceholderMap(data, parts, our, 'полный текст');
  var template = fs.readFileSync(path.join(__dirname, '..', 'templates', 'Шаблон_КП.txt'), 'utf8');
  var found = template.match(/\{\{[^{}]+\}\}/g) || [];
  found.forEach(function (token) {
    assert.ok(Object.prototype.hasOwnProperty.call(map, token), token);
  });
  assert.strictEqual(
    KpCore.applyPlaceholders('для {{КОМПАНИЯ}} / {{МЕНЕДЖЕР}}', map),
    'для ' + data.company + ' / ' + our.manager
  );
});

test('ссылки Диска и имя файла', function () {
  assert.strictEqual(
    KpCore.extractDriveId('https://docs.google.com/document/d/abcDEF1234567890abcd/edit'),
    'abcDEF1234567890abcd'
  );
  assert.strictEqual(
    KpCore.extractDriveId('https://drive.google.com/drive/folders/folderID_1234567890abcd'),
    'folderID_1234567890abcd'
  );
  assert.strictEqual(KpCore.extractDriveId('не ссылка'), '');
  var name = KpCore.buildDocName('A/B:C', '13.12.2026');
  assert.ok(name.indexOf('/') === -1);
  assert.ok(name.indexOf(':') === -1);
  assert.ok(KpCore.buildDocName(new Array(200).join('я'), '01.01.2026').length <= 120);
});

test('запрос к модели просит JSON и четыре ключа', function () {
  var payload = KpCore.buildChatPayload('gpt-4o-mini', 0.7, 2500, 'system', 'user');
  assert.strictEqual(payload.messages[0].role, 'system');
  assert.strictEqual(payload.messages[1].content, 'user');
  assert.strictEqual(payload.response_format.type, 'json_object');
  var clipped = KpCore.clipText('abcdef', 3);
  assert.strictEqual(clipped.text, 'abc');
  assert.strictEqual(clipped.clipped, true);
  assert.strictEqual(KpCore.escapeRegExp('{{КП}}'), '\\{\\{КП\\}\\}');
});

test('шаблон выбирается по строке, категории, продукции и умолчанию', function () {
  var templates = KpCore.getDefaultTemplates();
  var byName = KpCore.selectTemplate(templates, {
    templateName: 'для розницы',
    category: 'дистрибьютор',
    product: 'Пищевая гибкая упаковка'
  });
  assert.strictEqual(byName.reason, 'explicit');
  assert.strictEqual(byName.template.name, 'Для розницы');

  var byCategory = KpCore.selectTemplate(templates, {
    templateName: '',
    category: 'Дистрибьютор',
    product: 'Пищевая гибкая упаковка'
  });
  assert.strictEqual(byCategory.reason, 'category');
  assert.strictEqual(byCategory.template.name, 'Для дистрибьютора');

  var byProduct = KpCore.selectTemplate(templates, {
    category: '',
    product: 'Пищевая гибкая упаковка'
  });
  assert.strictEqual(byProduct.reason, 'product');
  assert.strictEqual(byProduct.template.name, 'Пищевая упаковка');

  var byDefault = KpCore.selectTemplate(templates, { category: 'завод', product: 'этикетка' });
  assert.strictEqual(byDefault.reason, 'default');
  assert.strictEqual(byDefault.template.name, 'Базовый');

  var disabled = templates.map(function (item) {
    return item.name === 'Для розницы' ? Object.assign({}, item, { enabled: false }) : item;
  });
  var blocked = KpCore.selectTemplate(disabled, { templateName: 'Для розницы' });
  assert.strictEqual(blocked.ok, false);
  var missing = KpCore.selectTemplate(templates, { templateName: 'Нет такого' });
  assert.ok(missing.message.indexOf('не найден') !== -1);

  var short = [{ name: 'Опт', when: 'категория клиента', value: 'опт', enabled: true }];
  assert.strictEqual(KpCore.selectTemplate(short, { category: 'оптовый' }).reason, 'none');
  assert.strictEqual(KpCore.selectTemplate(short, { category: 'опт' }).template.name, 'Опт');
  assert.strictEqual(KpCore.selectionReasonLabel('product'), 'по виду продукции');
});

test('промпт получает категорию и правила выбранного шаблона', function () {
  var blocks = {
    greeting: 'обращение',
    essence: 'суть',
    benefits: 'выгоды',
    cta: 'призыв',
    extra: 'коротко'
  };
  var plain = KpCore.buildUserPrompt(data, blocks, our);
  assert.ok(plain.indexOf('не указана') !== -1);
  var withTemplate = KpCore.buildUserPrompt(
    Object.assign({}, data, { category: 'розница' }),
    blocks,
    our,
    { name: 'Для розницы', prompt: 'Пиши про полку.' }
  );
  assert.ok(withTemplate.indexOf('розница') !== -1);
  assert.ok(withTemplate.indexOf('Пиши про полку.') !== -1);
  assert.ok(withTemplate.indexOf('Требования шаблона «Для розницы»') !== -1);
});

test('ключи настроек не повторяются', function () {
  var rows = KpCore.getDefaultSettings();
  var seen = {};
  rows.forEach(function (row) {
    assert.ok(!seen[row.key], row.key);
    seen[row.key] = true;
  });
  assert.strictEqual(rows.length, Object.keys(KpCore.SETTING_KEYS).length);
});
