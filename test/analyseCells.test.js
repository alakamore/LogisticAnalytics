import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const SERVICE_PATH = './Services/analyse_cells/index.html';
const serviceHtml = fs.readFileSync(SERVICE_PATH, 'utf8');
const commonCode = fs.readFileSync('./shared/js/common.js', 'utf8');
const idbCode = fs.readFileSync('./shared/js/idb.js', 'utf8');

const scriptMatch = serviceHtml.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'в сервисе не найден встроенный скрипт');

const noop = () => {};
const createFakeElement = () => ({
    innerHTML: '',
    textContent: '',
    value: '',
    style: {},
    dataset: {},
    classList: {
        add: noop,
        remove: noop,
        toggle: noop,
        contains: () => false,
    },
    addEventListener: noop,
    focus: noop,
    click: noop,
    querySelector: () => null,
    querySelectorAll: () => [],
    getContext: () => ({}),
});

const elements = new Map();
const fakeDocument = {
    readyState: 'loading',
    addEventListener: noop,
    getElementById: (id) => {
        if (!elements.has(id)) elements.set(id, createFakeElement());
        return elements.get(id);
    },
    querySelector: () => null,
    querySelectorAll: () => [],
    createElement: () => createFakeElement(),
    contains: () => false,
    body: { style: {} },
};
const fakeWindow = {
    addEventListener: noop,
    removeEventListener: noop,
    dispatchEvent: () => true,
};

const factory = new Function(
    'window',
    'document',
    'XLSX',
    'Chart',
    'console',
    'alert',
    'navigator',
    'setTimeout',
    'clearTimeout',
    `${idbCode}\n${commonCode}\n${scriptMatch[1]}\nreturn {
        parseData,
        getFilterDefs,
        normalizeBooleanValue,
        normalizeBooleanFields,
        itemMatches
    };`
);

const service = factory(
    fakeWindow,
    fakeDocument,
    { read: () => ({}), utils: { sheet_to_json: () => [] } },
    function Chart() {},
    console,
    noop,
    { clipboard: null },
    noop,
    noop
);

const HEADERS = [
    'Код',
    'Код зоны',
    'Линия',
    'Секция',
    'Пусто',
    'Доступно товарное размещение',
    'Без размера',
    'ПОДБОР из КУЧИ',
    'Коррекция доступна',
];

const ROWS = [
    HEADERS,
    ['A1', 'Z1', 'L1', '1', true, false, true, false, true],
    ['A2', 'Z1', 'L1', '2', 1, 0, 1, 0, 1],
    ['A3', 'Z1', 'L1', '3', '1', '0', 'TRUE', 'FALSE', 'True'],
    ['A4', 'Z1', 'L1', '4', 'Нет', 'Да', '0', '1', 'Ложь'],
    ['A5', 'Z1', 'L1', '5', '', '', '', '', ''],
    ['A6', 'Z1', 'L1', '6', 'TRUE', 'FALSE', 'Да', 'Нет', 'Истина'],
];

const parsed = service.parseData(ROWS);
const values = (field) => parsed.map((item) => item[field]);

test('analyse_cells: boolean-колонки приводятся к TRUE/FALSE', () => {
    assert.deepEqual(values('Пусто'), ['TRUE', 'TRUE', 'TRUE', 'FALSE', '', 'TRUE']);
    assert.deepEqual(values('Доступно товарное размещение'), ['FALSE', 'FALSE', 'FALSE', 'TRUE', '', 'FALSE']);
    assert.deepEqual(values('Без размера'), ['TRUE', 'TRUE', 'TRUE', 'FALSE', '', 'TRUE']);
    assert.deepEqual(values('ПОДБОР из КУЧИ'), ['FALSE', 'FALSE', 'FALSE', 'TRUE', '', 'FALSE']);
    assert.deepEqual(values('Коррекция доступна'), ['TRUE', 'TRUE', 'TRUE', 'FALSE', '', 'TRUE']);
});

test('analyse_cells: normalizeBooleanValue понимает true/false, 1/0 и строки', () => {
    for (const value of [true, 1, '1', 'TRUE', 'true', 'Да', 'Yes', 'Y']) {
        assert.equal(service.normalizeBooleanValue(value), 'TRUE', `значение ${String(value)}`);
    }
    for (const value of [false, 0, '0', 'FALSE', 'false', 'Нет', 'No', 'N']) {
        assert.equal(service.normalizeBooleanValue(value), 'FALSE', `значение ${String(value)}`);
    }
    assert.equal(service.normalizeBooleanValue(''), '');
    assert.equal(service.normalizeBooleanValue(null), '');
    assert.equal(service.normalizeBooleanValue('неизвестно'), 'НЕИЗВЕСТНО');
});

test('analyse_cells: фильтр статуса подписывает только «Пустые» и «Занятые»', () => {
    const statusDef = service.getFilterDefs().find((def) => def.id === 'statusFilter');

    assert.equal(statusDef.fmt('TRUE'), 'Пустые');
    assert.equal(statusDef.fmt('FALSE'), 'Занятые');
    assert.equal(statusDef.fmt('1'), 'Пустые');
    assert.equal(statusDef.fmt('0'), 'Занятые');
});

test('analyse_cells: фильтрация статуса работает для «сырых» 0/1', () => {
    const defs = service.getFilterDefs();

    const empty = parsed.filter((item) => service.itemMatches(item, defs, { statusFilter: 'TRUE' }, null, ''));
    const occupied = parsed.filter((item) => service.itemMatches(item, defs, { statusFilter: 'FALSE' }, null, ''));

    assert.deepEqual(empty.map((item) => item['Код']), ['A1', 'A2', 'A3', 'A6']);
    assert.deepEqual(occupied.map((item) => item['Код']), ['A4']);
});

test('analyse_cells: старые сохранения с 0/1 нормализуются при восстановлении', () => {
    const restored = service.normalizeBooleanFields({
        'Код': 'OLD',
        'Пусто': 0,
        'Без размера': '1',
        'ПОДБОР из КУЧИ': 'FALSE',
        'Коррекция доступна': null,
    });

    assert.equal(restored['Пусто'], 'FALSE');
    assert.equal(restored['Без размера'], 'TRUE');
    assert.equal(restored['ПОДБОР из КУЧИ'], 'FALSE');
    assert.equal(restored['Коррекция доступна'], '');
    assert.equal(restored['Код'], 'OLD');
});
