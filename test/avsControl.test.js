import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const SERVICE_PATH = './Services/avs_control/index.html';
const serviceHtml = fs.readFileSync(SERVICE_PATH, 'utf8');
const commonCode = fs.readFileSync('./shared/js/common.js', 'utf8');
const idbCode = fs.readFileSync('./shared/js/idb.js', 'utf8');

const scriptMatch = serviceHtml.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'в сервисе не найден встроенный скрипт');

const noop = () => {};
const createFakeElement = () => ({
    innerHTML: '',
    textContent: '',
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
    querySelector: () => null,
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
        AVS_HEATMAP_RANGES,
        getZoneDetailItems,
        createHeatmap,
        openZoneDetail,
        get avsData() { return avsData; },
        set avsData(value) { avsData = value; }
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

function avsItem(zone, days, lm, overrides = {}) {
    return {
        'АДРЕС': `A-${lm}`,
        'ЗОНА': zone,
        'ОТДЕЛ': '1',
        'ОПИСАНИЕ': `Товар ${lm}`,
        'LM Код': lm,
        'Дата AVS': new Date(2026, 10, 1),
        'Дней до AVS': days,
        'НАЛИЧИЕ': 1,
        'SSCC': `SSCC-${lm}`,
        ...overrides,
    };
}

const sample = [
    avsItem('RM', -5, 'overdue-neg'),
    avsItem('RM', 0, 'overdue-zero'),
    avsItem('RM', 1, 'soon-1'),
    avsItem('RM', 30, 'soon-30'),
    avsItem('RM', 31, 'mid-31'),
    avsItem('RM', 60, 'mid-60'),
    avsItem('RM', 61, 'late-61'),
    avsItem('P', 5, 'p-soon'),
    avsItem('', 5, 'no-zone'),
    avsItem('RM', null, 'no-days'),
];

test('avs: диапазоны тепловой карты покрывают все сроки', () => {
    assert.deepEqual(
        service.AVS_HEATMAP_RANGES.map((range) => range.label),
        ['Просрочено', '< 30 дней', '30-60 дней', '> 60 дней']
    );
});

test('avs: детализация ячейки фильтрует по зоне и диапазону', () => {
    service.avsData = sample;

    assert.deepEqual(
        service.getZoneDetailItems('RM', 'Просрочено').map((item) => item['LM Код']),
        ['overdue-neg', 'overdue-zero']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '< 30 дней').map((item) => item['LM Код']),
        ['soon-1', 'soon-30']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '30-60 дней').map((item) => item['LM Код']),
        ['mid-31', 'mid-60']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '> 60 дней').map((item) => item['LM Код']),
        ['late-61']
    );
    assert.deepEqual(service.getZoneDetailItems('P', 'Просрочено'), []);
    assert.deepEqual(service.getZoneDetailItems('RM', 'Неизвестный диапазон'), []);
});

test('avs: зона без значения попадает в «Не указана»', () => {
    service.avsData = sample;
    assert.deepEqual(
        service.getZoneDetailItems('Не указана', '< 30 дней').map((item) => item['LM Код']),
        ['no-zone']
    );
});

test('avs: товар без срока не попадает ни в одну ячейку', () => {
    service.avsData = sample;
    const labels = service.AVS_HEATMAP_RANGES.map((range) => range.label);
    const found = labels.flatMap((label) =>
        service.getZoneDetailItems('RM', label).map((item) => item['LM Код'])
    );
    assert.ok(!found.includes('no-days'));
    assert.strictEqual(found.length, 7);
});

test('avs: тепловая карта делает кликабельными только заполненные ячейки', () => {
    service.avsData = sample;
    service.createHeatmap();
    const html = fakeDocument.getElementById('heatmapContainer').innerHTML;

    assert.match(html, /data-zone="RM"/);
    assert.match(html, /data-range="Просрочено"/);
    assert.match(html, /role="button"/);
    assert.match(html, /tabindex="0"/);
    assert.match(html, /<td class="heatmap-cell heatmap-empty">-<\/td>/);
    assert.strictEqual((html.match(/heatmap-cell-clickable/g) || []).length, 5);
    assert.strictEqual((html.match(/heatmap-empty/g) || []).length, 3);

    const pRow = html.match(/<tr><td><strong>P<\/strong><\/td>([\s\S]*?)<\/tr>/);
    assert.ok(pRow, 'в тепловой карте нет строки зоны P');
    const pCells = pRow[1].match(/<td[^>]*>/g);
    assert.ok(pCells[1].includes('heatmap-cell-clickable'), 'ячейка «< 30 дней» должна быть кликабельной');
    assert.ok(pCells.filter((cell, index) => index !== 1)
        .every((cell) => cell.includes('heatmap-empty') && !cell.includes('data-zone')));
});

test('avs: модальное окно выводит товары выбранной ячейки', () => {
    service.avsData = sample;
    service.openZoneDetail('RM', 'Просрочено', null);

    assert.strictEqual(
        fakeDocument.getElementById('zoneDetailTitle').textContent,
        '🗺️ RM · Просрочено'
    );
    assert.match(
        fakeDocument.getElementById('zoneDetailMeta').innerHTML,
        /Артикулов: <strong>2<\/strong>/
    );

    const tbody = fakeDocument.getElementById('zoneDetailBody').innerHTML;
    assert.match(tbody, /overdue-neg/);
    assert.match(tbody, /overdue-zero/);
    assert.doesNotMatch(tbody, /soon-1/);
    assert.strictEqual(fakeDocument.getElementById('zoneDetailTableWrap').style.display, 'block');
    assert.strictEqual(fakeDocument.getElementById('zoneDetailEmpty').style.display, 'none');
});

test('avs: пустая ячейка показывает заглушку вместо таблицы', () => {
    service.avsData = sample;
    service.openZoneDetail('P', 'Просрочено', null);

    assert.strictEqual(fakeDocument.getElementById('zoneDetailBody').innerHTML, '');
    assert.match(
        fakeDocument.getElementById('zoneDetailMeta').innerHTML,
        /Артикулов: <strong>0<\/strong>/
    );
    assert.strictEqual(fakeDocument.getElementById('zoneDetailTableWrap').style.display, 'none');
    assert.strictEqual(fakeDocument.getElementById('zoneDetailEmpty').style.display, 'block');
});

test('avs: модальное окно и таблица детализации есть в разметке', () => {
    assert.match(serviceHtml, /id="zoneDetailModal"/);
    assert.match(serviceHtml, /id="zoneDetailTitle"/);
    assert.match(serviceHtml, /id="zoneDetailBody"/);
    assert.match(serviceHtml, /id="zoneDetailTableWrap"/);
    assert.match(serviceHtml, /id="zoneDetailEmpty"/);
});
