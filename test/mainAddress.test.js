import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const SERVICE_PATH = './Services/main_address/index.html';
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
        MAIN_ADDRESS_HEATMAP_RANGES,
        getHeatmapRangeLabel,
        getZoneDetailItems,
        createHeatmap,
        openZoneDetail,
        get uniqueArticles() { return uniqueArticles; },
        set uniqueArticles(value) { uniqueArticles = value; },
        get allStorageLocations() { return allStorageLocations; },
        set allStorageLocations(value) { allStorageLocations = value; }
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

function addressItem(zone, fill, lm, overrides = {}) {
    return {
        'Основной адрес': `A-${lm}`,
        'Отдел': '1',
        'ЛМ': lm,
        'Наименование товара': `Товар ${lm}`,
        'Зона': zone,
        'Кол-во физическое': 4,
        'Кол-во доступное': 3,
        'Макс. Запас': 10,
        'Пополнение': 5,
        'Наполненность %': fill,
        'SSCC': `SSCC-${lm}`,
        ...overrides,
    };
}

const sample = [
    addressItem('RM', 0, 'zero'),
    addressItem('RM', 0.1, 'low-01'),
    addressItem('RM', 30, 'boundary-30'),
    addressItem('RM', 30.1, 'boundary-30-1'),
    addressItem('RM', 60, 'boundary-60'),
    addressItem('RM', 60.1, 'boundary-60-1'),
    addressItem('RM', 75, 'boundary-75'),
    addressItem('RM', 90, 'boundary-90'),
    addressItem('RM', 100, 'boundary-100'),
    addressItem('RM', 100.1, 'over-100'),
    addressItem('P', 50, 'p-50'),
    addressItem('', 50, 'no-zone-50'),
    addressItem('RM', 50, 'max-zero', { 'Макс. Запас': 0 }),
    addressItem('RM', null, 'no-fill'),
    addressItem('RM', 0.05, 'below-first-range'),
];

test('main address: диапазоны тепловой карты не изменились', () => {
    assert.deepEqual(
        service.MAIN_ADDRESS_HEATMAP_RANGES.map((range) => range.label),
        ['0%', '<30%', '30-60%', '60-75%', '75-90%', '90-100%', '100%+']
    );
});

test('main address: диапазон определяется по первому совпадению, как в тепловой карте', () => {
    assert.strictEqual(service.getHeatmapRangeLabel(0), '0%');
    assert.strictEqual(service.getHeatmapRangeLabel(0.1), '<30%');
    assert.strictEqual(service.getHeatmapRangeLabel(30), '<30%');
    assert.strictEqual(service.getHeatmapRangeLabel(30.1), '30-60%');
    assert.strictEqual(service.getHeatmapRangeLabel(60), '30-60%');
    assert.strictEqual(service.getHeatmapRangeLabel(75), '60-75%');
    assert.strictEqual(service.getHeatmapRangeLabel(90), '75-90%');
    assert.strictEqual(service.getHeatmapRangeLabel(100), '90-100%');
    assert.strictEqual(service.getHeatmapRangeLabel(100.1), '100%+');
    assert.strictEqual(service.getHeatmapRangeLabel(0.05), null);
    assert.strictEqual(service.getHeatmapRangeLabel(null), null);
    assert.strictEqual(service.getHeatmapRangeLabel(NaN), null);
});

test('main address: детализация ячейки фильтрует по зоне и диапазону', () => {
    service.uniqueArticles = sample;

    assert.deepEqual(
        service.getZoneDetailItems('RM', '0%').map((item) => item['ЛМ']),
        ['zero']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '<30%').map((item) => item['ЛМ']),
        ['low-01', 'boundary-30']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '30-60%').map((item) => item['ЛМ']),
        ['boundary-30-1', 'boundary-60']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '60-75%').map((item) => item['ЛМ']),
        ['boundary-60-1', 'boundary-75']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '75-90%').map((item) => item['ЛМ']),
        ['boundary-90']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '90-100%').map((item) => item['ЛМ']),
        ['boundary-100']
    );
    assert.deepEqual(
        service.getZoneDetailItems('RM', '100%+').map((item) => item['ЛМ']),
        ['over-100']
    );
    assert.deepEqual(
        service.getZoneDetailItems('P', '30-60%').map((item) => item['ЛМ']),
        ['p-50']
    );
    assert.deepEqual(service.getZoneDetailItems('P', '0%'), []);
    assert.deepEqual(service.getZoneDetailItems('RM', 'Неизвестный диапазон'), []);
});

test('main address: зона без значения попадает в «Не указана»', () => {
    service.uniqueArticles = sample;
    assert.deepEqual(
        service.getZoneDetailItems('Не указана', '30-60%').map((item) => item['ЛМ']),
        ['no-zone-50']
    );
});

test('main address: позиции без макс. запаса и без наполненности не попадают в детализацию', () => {
    service.uniqueArticles = sample;
    const labels = service.MAIN_ADDRESS_HEATMAP_RANGES.map((range) => range.label);
    const found = labels.flatMap((label) =>
        service.getZoneDetailItems('RM', label).map((item) => item['ЛМ'])
    );
    assert.ok(!found.includes('max-zero'));
    assert.ok(!found.includes('no-fill'));
    assert.ok(!found.includes('below-first-range'));
    assert.strictEqual(found.length, 10);
});

test('main address: тепловая карта делает кликабельными только заполненные ячейки', () => {
    service.uniqueArticles = [
        addressItem('RM', 0, 'zero'),
        addressItem('RM', 10, 'low'),
        addressItem('P', 50, 'p'),
        addressItem('', 50, 'no-zone'),
        addressItem('RM', 50, 'max-zero', { 'Макс. Запас': 0 }),
        addressItem('RM', null, 'no-fill'),
    ];
    service.createHeatmap();
    const html = fakeDocument.getElementById('heatmapContainer').innerHTML;

    assert.match(html, /data-zone="RM"/);
    assert.match(html, /data-range="0%"/);
    assert.match(html, /data-range="&lt;30%"/);
    assert.match(html, /role="button"/);
    assert.match(html, /tabindex="0"/);
    assert.strictEqual((html.match(/heatmap-cell-clickable/g) || []).length, 3);

    const rmRow = html.match(/<tr><td><strong>RM<\/strong><\/td>([\s\S]*?)<\/tr>/);
    assert.ok(rmRow, 'в тепловой карте нет строки зоны RM');
    const rmCells = rmRow[1].match(/<td[^>]*>[\s\S]*?<\/td>/g);
    assert.ok(rmCells[0].includes('heatmap-cell-clickable'), 'ячейка «0%» должна быть кликабельной');
    assert.ok(rmCells[1].includes('heatmap-cell-clickable'), 'ячейка «<30%» должна быть кликабельной');
    assert.ok(
        rmCells.slice(2).every((cell) => !cell.includes('heatmap-cell-clickable')),
        'пустые ячейки не должны быть кликабельными'
    );
});

test('main address: количество в каждой ячейке совпадает с числом строк детализации', () => {
    service.uniqueArticles = sample;
    service.createHeatmap();
    const html = fakeDocument.getElementById('heatmapContainer').innerHTML;
    const decode = (value) => value
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&#39;/g, "'")
        .replace(/&amp;/g, '&');
    const cells = [...html.matchAll(/<td class="heatmap-cell heatmap-cell-clickable[^"]*" data-zone="([^"]*)" data-range="([^"]*)"[^>]*>(\d+)<\/td>/g)];

    assert.ok(cells.length > 0, 'в тепловой карте нет кликабельных ячеек');
    for (const [, zone, range, count] of cells) {
        assert.strictEqual(
            service.getZoneDetailItems(decode(zone), decode(range)).length,
            Number(count),
            `несовпадение для ${decode(zone)} · ${decode(range)}`
        );
    }
});

test('main address: модальное окно выводит товары выбранной ячейки', () => {
    service.uniqueArticles = sample;
    service.allStorageLocations = {
        'low-01': [
            { address: 'SRC-1', qty: 4, isMain: false, sscc: 'SRC-SSCC-1' },
        ],
    };
    service.openZoneDetail('RM', '<30%', null);

    assert.strictEqual(
        fakeDocument.getElementById('zoneDetailTitle').textContent,
        '🗺️ RM · <30%'
    );
    assert.match(
        fakeDocument.getElementById('zoneDetailMeta').innerHTML,
        /SKU: <strong>2<\/strong>/
    );

    const tbody = fakeDocument.getElementById('zoneDetailBody').innerHTML;
    assert.match(tbody, /low-01/);
    assert.match(tbody, /boundary-30/);
    assert.doesNotMatch(tbody, /boundary-30-1/);
    assert.match(tbody, /SRC-1/);
    assert.match(tbody, /SRC-SSCC-1/);
    assert.strictEqual(fakeDocument.getElementById('zoneDetailTableWrap').style.display, 'block');
    assert.strictEqual(fakeDocument.getElementById('zoneDetailEmpty').style.display, 'none');
});

test('main address: пустая ячейка показывает заглушку вместо таблицы', () => {
    service.uniqueArticles = sample;
    service.openZoneDetail('P', '0%', null);

    assert.strictEqual(fakeDocument.getElementById('zoneDetailBody').innerHTML, '');
    assert.match(
        fakeDocument.getElementById('zoneDetailMeta').innerHTML,
        /SKU: <strong>0<\/strong>/
    );
    assert.strictEqual(fakeDocument.getElementById('zoneDetailTableWrap').style.display, 'none');
    assert.strictEqual(fakeDocument.getElementById('zoneDetailEmpty').style.display, 'block');
});

test('main address: модальное окно и таблица детализации есть в разметке', () => {
    assert.match(serviceHtml, /id="zoneDetailModal"/);
    assert.match(serviceHtml, /id="zoneDetailTitle"/);
    assert.match(serviceHtml, /id="zoneDetailBody"/);
    assert.match(serviceHtml, /id="zoneDetailTableWrap"/);
    assert.match(serviceHtml, /id="zoneDetailEmpty"/);
});
