import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const SERVICE_PATH = './Services/otif/index.html';
const SAMPLE_PATH = './not indexed/samples_XLSX/OTIF.xlsx';

const serviceHtml = fs.readFileSync(SERVICE_PATH, 'utf8');
const xlsxCode = fs.readFileSync('./shared/js-lib/xlsx.full.min.js', 'utf8');
const idbCode = fs.readFileSync('./shared/js/idb.js', 'utf8');
const commonCode = fs.readFileSync('./shared/js/common.js', 'utf8');

const scriptMatch = serviceHtml.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'в сервисе не найден встроенный скрипт');

const xlsxSandbox = {};
const XLSX = new Function(
    'self', 'window', 'globalThis', 'module', 'exports',
    `${xlsxCode}\nreturn (typeof XLSX !== 'undefined' ? XLSX : self.XLSX);`
)(xlsxSandbox, xlsxSandbox, xlsxSandbox, undefined, undefined);

const noop = () => {};
const fakeDocument = {
    readyState: 'loading',
    addEventListener: noop,
    getElementById: () => null,
    querySelectorAll: () => [],
    querySelector: () => null,
    body: {
        dataset: {},
        classList: { add: noop, remove: noop, toggle: noop },
        insertAdjacentHTML: noop
    },
    createElement: () => ({
        style: {},
        classList: { add: noop, remove: noop, toggle: noop },
        appendChild: noop,
        addEventListener: noop
    })
};
const fakeWindow = {
    addEventListener: noop,
    removeEventListener: noop,
    dispatchEvent: () => true,
    localStorage: { getItem: () => null, setItem: noop }
};
const config = {
    PORTAL_CONFIG: { services: [] },
    PORTAL_VERSION: '1.0.9',
    PORTAL_RELEASE_DATE: '30.11.2026'
};

const factory = new Function(
    'self', 'window', 'document', 'globalThis', 'module', 'exports', 'XLSX', 'Chart',
    `${idbCode}\n${commonCode}\n${scriptMatch[1]}\nreturn {
        OTIF_TABS, OTIF_TARGET, OTIF_REASON_LABELS,
        OTIF_WAREHOUSE_UNIT,
        otifFindHeaderRow, otifValidateHeaders, otifParseRows, otifFlag,
        otifLineSuccess, otifNormalizeRecordFlags,
        otifDateKey, otifAddDays, otifDayDiff, otifPeriodBounds,
        otifPeriodKeyAt, otifPeriodIndexAt, otifFormatDateKey, otifFormatShortDate,
        otifBuildAggregates, otifAggEmployees, otifComputeTotals,
        otifPriorityEmployees, OTIF_PRIORITY_MIN_ORDERS,
        otifFilterOrders, otifSearchOrders, otifSearchEmployees,
        otifBuildDaySeries, otifReasonBreakdown, otifTypeStats, otifPurposeStats,
        otifBuildZoneHeatmap, otifHeatTone, otifBuildDeptStats,
        otifBuildTypePurposeHeatmap, otifBuildTypePurposeCellDetail, otifNonOtifHeatTone,
        otifBuildEmployeeOtifDistribution, otifEmployeeModalOrders,
        otifBuildZoneCellDetail, otifZoneRecordDateKey,
        otifSortList, otifPct, otifAveragePct, otifFmtPct, otifPeriodLabel,
        otifBuildEmployeeExportRows, otifBuildOrderExportRows, otifBuildDayExportRows,
        otifRateTone, otifEmployeeName, otifFmtNumber, otifPlural, state,
        otifEmployeeTargetStats, otifPeriodPresetRange, otifPeriodPresetMatches,
        otifFmtMinutes, otifDelayMinutes, otifIsRefusal, otifBuildPeriodHistogram,
        otifRecompute, otifBuildSummaryKpi, otifWithEmployeeTotals
    };`
);
const api = factory(config, fakeWindow, fakeDocument, config, undefined, undefined, XLSX, undefined);

const workbook = XLSX.read(fs.readFileSync(SAMPLE_PATH), { type: 'buffer', cellDates: true });
const jsonData = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], {
    header: 1,
    defval: '',
    raw: true
});
const parsed = api.otifParseRows(jsonData, { fileName: 'OTIF.xlsx' });
const aggregates = api.otifBuildAggregates(parsed.records);
const orders = aggregates.orders;
const employees = aggregates.employees;
const totals = api.otifComputeTotals(orders);
const days = api.otifBuildDaySeries(orders);

/* ---------- Структура сервиса ---------- */

test('otif: три вкладки и справочный ориентир 98%', () => {
    assert.deepEqual(api.OTIF_TABS.map(tab => tab.key), ['employees', 'orders', 'dynamics']);
    assert.equal(api.OTIF_TARGET, 98);
    assert.ok(serviceHtml.includes('data-version-service="otif"'));
    assert.ok(serviceHtml.includes('id="employeeModal"'));
    assert.ok(serviceHtml.includes('id="orderModal"'));
    assert.ok(serviceHtml.includes('id="infoModal"'));
    assert.ok(serviceHtml.includes('target-chip'));
    assert.ok(serviceHtml.includes('справочно'));
});

test('otif: в разметке нет захардкоженной версии сервиса', () => {
    const withoutConfig = serviceHtml.replace(/data-version-service="[^"]+"/g, '');
    assert.equal(withoutConfig.match(/v\d+\.\d+/), null);
});

test('otif: состояние доступно до первой отрисовки вкладок', () => {
    assert.equal(api.state.tab, 'employees');
    assert.deepEqual(Object.keys(api.state.filters).sort(), ['dateFrom', 'dateTo']);
    assert.equal(api.state.filters.dateFrom, '');
    assert.equal(api.state.filters.dateTo, '');
    assert.equal('warehouseOnly' in api.state.filters, false);
    assert.equal('employee' in api.state.filters, false);
    assert.equal('store' in api.state.filters, false);
    assert.equal('unit' in api.state.filters, false);
    assert.equal('empStatus' in api.state, false);
    assert.equal('orderResult' in api.state, false);
    assert.equal('priorityUnit' in api.state, false);
});

test('otif: подписи количеств согласуются с числом', () => {
    assert.equal(api.otifPlural(1, 'сотрудник', 'сотрудника', 'сотрудников'), 'сотрудник');
    assert.equal(api.otifPlural(2, 'сотрудник', 'сотрудника', 'сотрудников'), 'сотрудника');
    assert.equal(api.otifPlural(11, 'сотрудник', 'сотрудника', 'сотрудников'), 'сотрудников');
    assert.equal(api.otifPlural(21, 'сотрудник', 'сотрудника', 'сотрудников'), 'сотрудник');
});

/* ---------- Заголовки ---------- */

test('otif: строка заголовков находится после применённых фильтров', () => {
    assert.equal(api.otifFindHeaderRow(jsonData), 2);
    assert.equal(parsed.headerRow, 2);
    assert.equal(parsed.indexes.order, 4);
    assert.equal(parsed.indexes.done, 18);
    assert.equal(parsed.indexes.otif, 21);
    assert.equal(parsed.indexes.ldap, 22);
});

test('otif: обязательные колонки проверяются по именам', () => {
    const headers = [...jsonData[2]];
    headers.splice(headers.indexOf('OTIF'), 1);
    const validation = api.otifValidateHeaders(headers);
    assert.equal(validation.ok, false);
    assert.ok(validation.missing.includes('OTIF'));
});

test('otif: без строки заголовков разбор завершается понятной ошибкой', () => {
    assert.throws(() => api.otifParseRows([['нет заголовков']]), /заголовк/i);
});

/* ---------- Разбор и агрегация ---------- */

test('otif: строки и заказы разбираются без потерь', () => {
    assert.equal(parsed.records.length, 4616);
    assert.equal(orders.length, 3372);
    assert.equal(employees.length, 25);
    assert.equal(new Set(orders.map(order => order.id)).size, 3372);
    assert.ok(parsed.records.every(record => record.unit === api.OTIF_WAREHOUSE_UNIT));
    assert.ok(employees.every(employee => employee.unit === api.OTIF_WAREHOUSE_UNIT));
});

test('otif: метаданные отчёта содержат период и объёмы', () => {
    assert.equal(parsed.meta.rowCount, 4616);
    assert.equal(parsed.meta.orderCount, 3372);
    assert.equal(parsed.meta.employeeCount, 25);
    assert.equal(parsed.meta.storeCount, 1);
    assert.equal(parsed.meta.periodFrom, '2026-11-01');
    assert.equal(parsed.meta.periodTo, '2026-11-18');
});

test('otif: строка разобрана в поля с признаками и сотрудником', () => {
    const line = parsed.records[0];
    assert.equal(line.order, '3001426105800665');
    assert.equal(line.ldap, '60095695');
    assert.equal(line.fio, 'Антоненко И. Н.');
    assert.equal(line.onTime, 1);
    assert.equal(line.inFull, 1);
    assert.equal(line.otif, 1);
    assert.ok(Number.isFinite(line.completedAt));
    assert.equal(api.otifDateKey(line.completedAt), '2026-11-03');
});

test('otif: заказ считается OTIF только если OTIF у всех строк', () => {
    for (const order of orders) {
        const isOtif = order.otifLines === order.lines;
        assert.equal(order.otif, isOtif, `заказ ${order.id}`);
        assert.equal(order.reason === 'otif', isOtif, `причина заказа ${order.id}`);
    }
});

test('otif: заказы с несколькими сотрудниками учитываются у каждого', () => {
    const multi = orders.filter(order => order.employeeCount > 1);
    assert.equal(multi.length, 86);
    assert.ok(multi.every(order => order.employeeCount <= 3));
    assert.equal(orders.reduce((sum, order) => sum + order.employeeCount, 0), 3464);
    assert.equal(employees.reduce((sum, employee) => sum + employee.orders, 0), 3464);
});

test('otif: признаки OnTime, InFull и OTIF сохраняются из колонок отчёта', () => {
    assert.equal(parsed.records.filter(line => line.onTime === 1).length, 4575);
    assert.equal(parsed.records.filter(line => line.inFull === 1).length, 4598);
    assert.equal(parsed.records.filter(line => line.otif === 1).length, 4557);
    assert.equal(parsed.records.filter(line => line.onTime === 1 && line.inFull === 0).length, 18);
    assert.equal(parsed.records.filter(line => line.onTime === 0 && line.inFull === 1).length, 41);

    for (const line of parsed.records) {
        assert.ok(line.onTime === 0 || line.onTime === 1, `OnTime строки ${line.rowNumber}`);
        assert.ok(line.inFull === 0 || line.inFull === 1, `InFull строки ${line.rowNumber}`);
        assert.ok(line.otif === 0 || line.otif === 1, `OTIF строки ${line.rowNumber}`);
    }
    for (const order of orders) {
        assert.equal(order.otif, order.otifLines === order.lines, `заказ ${order.id}`);
    }
});

test('otif: OTIF строки берётся из колонки, OTIF сотрудника — среднее OnTime и InFull', () => {
    assert.equal(api.otifLineSuccess({ otif: 1, onTime: 0, inFull: 0 }), true);
    assert.equal(api.otifLineSuccess({ otif: 0, onTime: 1, inFull: 1 }), false);
    assert.equal(api.otifLineSuccess({ onTime: 1, inFull: 1 }), true);

    const kept = api.otifNormalizeRecordFlags({ onTime: 1, inFull: 0, otif: 1 });
    assert.equal(kept.onTime, 1);
    assert.equal(kept.inFull, 0);
    assert.equal(kept.otif, 1);
    const legacy = api.otifNormalizeRecordFlags({ onTime: 1, inFull: 1 });
    assert.equal(legacy.otif, 1);

    assert.equal(api.otifAveragePct(93, 100), 96.5);
    assert.equal(api.otifAveragePct(null, 100), null);

    for (const employee of employees) {
        const own = parsed.records.filter(record => record.ldap === employee.ldap);
        const expected = own.filter(record => record.otif === 1).length;
        assert.equal(employee.lines, own.length, `строки сотрудника ${employee.ldap}`);
        const ownQty = own.reduce((sum, record) => sum + (Number(record.qty) || 0), 0);
        assert.ok(Math.abs(employee.qty - ownQty) < 1e-9, `qty сотрудника ${employee.ldap}`);
        assert.equal(employee.otifLines, expected, `OTIF строк сотрудника ${employee.ldap}`);
        assert.equal(employee.otifLinePct, api.otifPct(expected, own.length));
        assert.equal(employee.onTimeLines, own.filter(record => record.onTime === 1).length);
        assert.equal(employee.inFullLines, own.filter(record => record.inFull === 1).length);
        assert.equal(employee.otifAvgPct, api.otifAveragePct(employee.onTimeLinePct, employee.inFullLinePct));
    }

    const bakumenko = employees.find(employee => employee.ldap === '60234158');
    assert.ok(bakumenko);
    assert.equal(bakumenko.fio, 'Бакуменко А. Ю.');
    assert.equal(bakumenko.lines, 100);
    assert.equal(bakumenko.onTimeLinePct, 93);
    assert.equal(bakumenko.inFullLinePct, 100);
    assert.equal(bakumenko.otifAvgPct, 96.5);
    assert.equal(bakumenko.otifLinePct, 93);
});

test('otif: OTIF сотрудника и OTIF заказов — разные метрики', () => {
    const lines = employees.reduce((sum, employee) => sum + employee.lines, 0);
    const onTimeLines = employees.reduce((sum, employee) => sum + employee.onTimeLines, 0);
    const inFullLines = employees.reduce((sum, employee) => sum + employee.inFullLines, 0);
    const employeeOtifPct = api.otifAveragePct(
        api.otifPct(onTimeLines, lines),
        api.otifPct(inFullLines, lines)
    );
    assert.ok(Math.abs(totals.rowPct - 98.72183708838821) < 1e-9);
    assert.ok(Math.abs(totals.orderPct - 98.84341637010677) < 1e-9);
    assert.ok(Math.abs(employeeOtifPct - 99.3609185441941) < 1e-9);
    assert.notEqual(totals.rowPct, totals.orderPct);
    assert.notEqual(employeeOtifPct, totals.orderPct);
    for (const employee of employees) {
        assert.equal('otifOrders' in employee, false);
        assert.equal('otifPct' in employee, false);
    }
});

/* ---------- Метрики ---------- */

test('otif: итоги по строкам совпадают с исходным отчётом', () => {
    assert.equal(totals.lines, 4616);
    assert.equal(totals.otifLines, 4557);
    assert.equal(totals.onTimeLines, 4575);
    assert.equal(totals.inFullLines, 4598);
    const expectedQty = parsed.records.reduce((sum, record) => sum + (Number(record.qty) || 0), 0);
    assert.ok(Math.abs(totals.qty - expectedQty) < 1e-9, `qty ${totals.qty} vs ${expectedQty}`);
    assert.ok(totals.qty > totals.lines);
});

test('otif: итоги по заказам и доли рассчитаны верно', () => {
    assert.equal(totals.orders, 3372);
    assert.equal(totals.otifOrders, 3333);
    assert.equal(totals.onTimeOrders, 3350);
    assert.equal(totals.inFullOrders, 3355);
    assert.equal(totals.problemOrders, 39);
    assert.ok(Math.abs(totals.orderPct - 98.84341637010677) < 1e-9);
    assert.ok(Math.abs(totals.rowPct - 98.72183708838821) < 1e-9);
    assert.equal(totals.employees, 25);
    assert.equal(totals.stores, 1);
});

test('otif: причины не-OTIF делятся на опоздание и неполноту', () => {
    const breakdown = api.otifReasonBreakdown(orders);
    assert.equal(breakdown.total, 3372);
    assert.equal(breakdown.otif, 3333);
    assert.equal(breakdown.late, 22);
    assert.equal(breakdown.incomplete, 17);
    assert.equal(breakdown.both, 0);
    assert.equal(breakdown.problem, 39);
});

test('otif: топ сотрудника по объёму совпадает с отчётом', () => {
    const top = employees[0];
    assert.equal(top.ldap, '60204725');
    assert.equal(top.fio, 'Макаров М. П.');
    assert.equal(top.orders, 442);
    assert.equal(top.lines, 624);
    assert.equal(top.otifLines, 621);
    assert.equal(top.problemLines, 3);
    assert.ok(Math.abs(top.otifLinePct - 99.51923076923077) < 1e-9);
    assert.ok(Math.abs(top.otifAvgPct - 99.75961538461539) < 1e-9);
    assert.equal('otifOrders' in top, false);
    assert.equal('problemOrders' in top, false);
    assert.equal('otifPct' in top, false);
});

test('otif: метрики сотрудника считаются только по его строкам', () => {
    const top = employees[0];
    assert.equal(top.problemLines, top.lines - top.otifLines);
    assert.ok(Math.abs(top.onTimeLinePct - (top.onTimeLines / top.lines) * 100) < 1e-9);
    assert.ok(Math.abs(top.inFullLinePct - (top.inFullLines / top.lines) * 100) < 1e-9);
    assert.ok(Math.abs(top.otifAvgPct - (top.onTimeLinePct + top.inFullLinePct) / 2) < 1e-9);
    assert.equal(top.lateLines, 1);
    assert.ok(Math.abs(top.avgDelayMin - top.delayMinTotal / top.lateLines) < 1e-9);
    for (const employee of employees) {
        assert.equal('otifOrders' in employee, false);
        assert.equal('onTimeOrders' in employee, false);
        assert.equal('inFullOrders' in employee, false);
        assert.equal('problemOrders' in employee, false);
        assert.equal('delayOrders' in employee, false);
        assert.equal(employee.problemLines, employee.lines - employee.otifLines);
    }
});

test('otif: топ-10 для внимания сортируется по OTIF сотрудника', () => {
    const top = api.otifPriorityEmployees(employees);
    assert.equal(top.length, 10);
    assert.ok(top.every(employee => employee.orders >= api.OTIF_PRIORITY_MIN_ORDERS));
    assert.equal(top[0].ldap, '60234158');
    for (let index = 1; index < top.length; index++) {
        assert.ok(top[index - 1].otifAvgPct <= top[index].otifAvgPct);
        if (top[index - 1].otifAvgPct === top[index].otifAvgPct) {
            assert.ok(top[index - 1].problemLines >= top[index].problemLines);
        }
    }

    const shortened = api.otifPriorityEmployees(employees, 4);
    assert.equal(shortened.length, 4);
    assert.ok(top.every(employee => employee.name === (employee.fio || employee.ldap || 'Без ФИО')));
    assert.ok(top.every(employee => employee.unit === api.OTIF_WAREHOUSE_UNIT));
});

test('otif: топ-10 и таблицы считаются по выбранному периоду', () => {
    const snapshot = {
        orders: api.state.orders,
        filters: { ...api.state.filters },
        filteredOrders: api.state.filteredOrders,
        filteredEmployees: api.state.filteredEmployees,
        priorityEmployees: api.state.priorityEmployees,
        tableOrders: api.state.tableOrders,
        tableEmployees: api.state.tableEmployees,
        tableDays: api.state.tableDays,
        days: api.state.days,
        totals: api.state.totals,
        periodTotals: api.state.periodTotals
    };

    api.state.orders = orders;
    api.state.filters = { dateFrom: '', dateTo: '' };
    api.otifRecompute();

    // Без периода срез совпадает с полным набором данных.
    assert.equal(api.state.filteredOrders.length, orders.length);
    assert.equal(api.state.filteredEmployees.length, employees.length);
    assert.deepEqual(api.state.tableOrders, api.state.filteredOrders);
    assert.deepEqual(api.state.tableEmployees, api.state.filteredEmployees);
    assert.deepEqual(api.state.priorityEmployees, api.state.tableEmployees);
    assert.equal(api.state.priorityEmployees.reduce((sum, employee) => sum + employee.lines, 0), 4616);

    const dayKey = days[0].dateKey;
    api.state.filters = { dateFrom: dayKey, dateTo: dayKey };
    api.otifRecompute();
    const dayEmployees = api.otifAggEmployees(api.otifFilterOrders(orders, { dateFrom: dayKey, dateTo: dayKey }));
    assert.equal(api.state.priorityEmployees.length, dayEmployees.length);
    assert.equal(
        api.state.priorityEmployees.reduce((sum, employee) => sum + employee.lines, 0),
        dayEmployees.reduce((sum, employee) => sum + employee.lines, 0)
    );
    assert.ok(dayEmployees.length < employees.length);
    // Таблицы, графики и топ-10 используют один и тот же срез периода.
    assert.deepEqual(
        api.state.tableEmployees.map(employee => employee.ldap).sort(),
        dayEmployees.map(employee => employee.ldap).sort()
    );
    assert.equal(api.state.tableDays.length, 1);
    assert.equal(api.state.filteredOrders.length, api.state.tableOrders.length);
    assert.equal(api.state.days, api.state.tableDays);

    Object.assign(api.state, snapshot);
});

test('otif: сводные карточки считаются по периоду', () => {
    const periodTotals = api.otifWithEmployeeTotals(api.otifComputeTotals(orders), employees);
    const expected = api.otifBuildSummaryKpi(periodTotals, employees, orders);
    assert.equal(expected.orders, 3372);
    assert.equal(expected.otifOrders, 3333);
    assert.equal(expected.nonOtifOrders, 39);
    assert.ok(Math.abs(expected.employeeOtifPct - 99.36) < 0.01);
    assert.equal(expected.employeeMinPct, 50);
    assert.equal(expected.employeeMaxPct, 100);
    assert.ok(Math.abs(expected.orderPct - 98.84) < 0.01);
    assert.equal(expected.below, 5);
    assert.equal(expected.targetTotal, 25);
    assert.ok(expected.minDelayMin > 0);
    assert.ok(expected.maxDelayMin >= expected.minDelayMin);

    const snapshot = {
        orders: api.state.orders,
        filters: { ...api.state.filters },
        totals: api.state.totals,
        periodTotals: api.state.periodTotals,
        tableOrders: api.state.tableOrders,
        tableEmployees: api.state.tableEmployees,
        tableDays: api.state.tableDays,
        filteredOrders: api.state.filteredOrders,
        filteredEmployees: api.state.filteredEmployees,
        days: api.state.days,
        priorityEmployees: api.state.priorityEmployees
    };
    api.state.orders = orders;
    api.state.filters = { dateFrom: '', dateTo: '' };
    api.otifRecompute();
    const actual = api.otifBuildSummaryKpi(api.state.periodTotals, api.state.tableEmployees, api.state.tableOrders);
    assert.deepEqual(actual, expected);
    assert.deepEqual(api.state.periodTotals, api.state.totals);

    api.state.filters = { dateFrom: days[0].dateKey, dateTo: days[0].dateKey };
    api.otifRecompute();
    const narrower = api.otifBuildSummaryKpi(api.state.periodTotals, api.state.tableEmployees, api.state.tableOrders);
    assert.ok(narrower.orders < expected.orders);
    assert.deepEqual(api.state.periodTotals, api.state.totals);

    Object.assign(api.state, snapshot);
});

test('otif: таблицы, графики и топ-10 используют один срез периода', () => {
    const currentEmployees = serviceHtml.slice(
        serviceHtml.indexOf('function otifCurrentEmployees'),
        serviceHtml.indexOf('function otifUpdateEmployeeSortHeaders')
    );
    assert.ok(currentEmployees.includes('state.tableEmployees'));
    const currentOrders = serviceHtml.slice(
        serviceHtml.indexOf('function otifCurrentOrders'),
        serviceHtml.indexOf('function otifUpdateOrderSortHeaders')
    );
    assert.ok(currentOrders.includes('state.tableOrders'));
    const currentDays = serviceHtml.slice(
        serviceHtml.indexOf('function otifCurrentDays'),
        serviceHtml.indexOf('function otifSortDays')
    );
    assert.ok(currentDays.includes('state.tableDays'));
    assert.ok(serviceHtml.includes('state.tableOrders = orders'));
    assert.ok(serviceHtml.includes('state.tableEmployees = employees'));
    assert.ok(serviceHtml.includes('state.tableDays = otifBuildDaySeries(orders)'));
    assert.ok(serviceHtml.includes('state.days = state.tableDays'));
    assert.ok(serviceHtml.includes('state.periodTotals = state.totals'));
    assert.ok(serviceHtml.includes('state.filteredOrders = orders'));
    assert.ok(serviceHtml.includes('state.filteredEmployees = employees'));
});

test('otif: типы заказов агрегируются с долей OTIF', () => {
    const types = api.otifTypeStats(orders);
    assert.equal(types.length, 3);
    assert.deepEqual(types.map(item => item.type), ['внутренний отзыв', 'оффлайн', 'онлайн']);
    assert.equal(types.reduce((sum, item) => sum + item.orders, 0), 3372);
    assert.equal(types.find(item => item.type === 'онлайн').otif, 355);
});

test('otif: назначение отзыва делится на OTIF и не-OTIF заказы', () => {
    const purposes = api.otifPurposeStats(orders);
    assert.equal(purposes.length, 6);
    assert.deepEqual(purposes.map(item => item.purpose), [
        'Торговый зал', 'Доставка', 'Самовывоз', 'Клиент в торговом зале', 'АТРФ', 'ПВЗ'
    ]);
    assert.equal(purposes.reduce((sum, item) => sum + item.orders, 0), 3372);
    assert.equal(purposes.reduce((sum, item) => sum + item.otif, 0), 3333);
    assert.equal(purposes.reduce((sum, item) => sum + item.nonOtif, 0), 39);
    assert.equal(purposes.reduce((sum, item) => sum + item.lines, 0), 4616);
    assert.equal(purposes.reduce((sum, item) => sum + item.otifLines, 0), 4557);

    const pickup = purposes.find(item => item.purpose === 'Самовывоз');
    assert.equal(pickup.orders, 423);
    assert.equal(pickup.otif, 404);
    assert.equal(pickup.nonOtif, 19);
    assert.ok(Math.abs(pickup.otifPct - 95.50827423167848) < 1e-9);
    assert.ok(Math.abs(pickup.linePct - 96.1251862891207) < 1e-9);
});

test('otif: тепловая карта не-OTIF по типу и назначению заказа', () => {
    const heat = api.otifBuildTypePurposeHeatmap(orders);
    assert.deepEqual(heat.types.map(item => item.type), ['внутренний отзыв', 'оффлайн', 'онлайн']);
    assert.deepEqual(heat.types.map(item => item.orders), [2292, 722, 358]);
    assert.deepEqual(heat.purposes.map(item => item.purpose), [
        'Самовывоз', 'Торговый зал', 'Доставка', 'Клиент в торговом зале', 'АТРФ', 'ПВЗ'
    ]);
    assert.equal(heat.totalOrders, 3372);
    assert.equal(heat.totalNonOtif, 39);
    assert.equal(heat.rows.length, 6);
    assert.equal(heat.rows[0].cells.length, 3);

    const pickup = heat.rows.find(row => row.purpose === 'Самовывоз');
    const pickupOffline = pickup.cells.find(cell => cell.type === 'оффлайн');
    assert.equal(pickupOffline.orders, 374);
    assert.equal(pickupOffline.nonOtif, 19);
    assert.ok(Math.abs(pickupOffline.nonOtifPct - (19 / 374) * 100) < 1e-9);

    const pickupOnline = pickup.cells.find(cell => cell.type === 'онлайн');
    assert.equal(pickupOnline.orders, 49);
    assert.equal(pickupOnline.nonOtif, 0);
    assert.equal(pickupOnline.nonOtifPct, 0);

    const hall = heat.rows.find(row => row.purpose === 'Торговый зал');
    const hallInternal = hall.cells.find(cell => cell.type === 'внутренний отзыв');
    assert.equal(hallInternal.orders, 1999);
    assert.equal(hallInternal.nonOtif, 10);

    const pvz = heat.rows.find(row => row.purpose === 'ПВЗ');
    const pvzOffline = pvz.cells.find(cell => cell.type === 'оффлайн');
    assert.equal(pvzOffline.orders, 1);
    assert.equal(pvzOffline.nonOtif, 0);
    assert.equal(pvzOffline.nonOtifPct, 0);

    const empty = pvz.cells.find(cell => cell.type === 'внутренний отзыв');
    assert.equal(empty.type, 'внутренний отзыв');
    assert.equal(empty.purpose, 'ПВЗ');
    assert.equal(empty.orders, 0);
    assert.equal(empty.nonOtifPct, null);
});

test('otif: детали ячейки типа и назначения содержат заказы и сводку', () => {
    const detail = api.otifBuildTypePurposeCellDetail(orders, 'оффлайн', 'Самовывоз');
    const expected = orders.filter(order => order.type === 'оффлайн' && order.purpose === 'Самовывоз');
    assert.equal(detail.orders, 374);
    assert.equal(detail.orders, expected.length);
    assert.equal(detail.nonOtif, 19);
    assert.equal(detail.otif, 355);
    assert.equal(detail.lines, expected.reduce((sum, order) => sum + order.lines, 0));
    assert.ok(Math.abs(detail.qty - expected.reduce((sum, order) => sum + order.qty, 0)) < 1e-9);
    assert.equal(detail.employees, new Set(expected.flatMap(order => Object.keys(order.empStats))).size);
    assert.equal(detail.list.length, 374);
    assert.equal(detail.list[0].otif, false);
    assert.equal(detail.problems.length, 19);
    assert.ok(detail.problems.every(order =>
        !order.otif && order.type === 'оффлайн' && order.purpose === 'Самовывоз'));
    assert.ok((Number(detail.problems[0].delayMin) || 0) >=
        (Number(detail.problems[detail.problems.length - 1].delayMin) || 0));
    assert.ok(Math.abs(detail.otifPct - (355 / 374) * 100) < 1e-9);

    const purposeOnly = api.otifBuildTypePurposeCellDetail(orders, '', 'Самовывоз');
    assert.equal(purposeOnly.orders, 423);
    assert.equal(purposeOnly.nonOtif, 19);
    assert.equal(purposeOnly.problems.length, 19);
    assert.ok(purposeOnly.problems.every(order => order.purpose === 'Самовывоз'));

    const typeOnly = api.otifBuildTypePurposeCellDetail(orders, 'онлайн', '');
    assert.equal(typeOnly.orders, 358);
    assert.equal(typeOnly.problems.length, typeOnly.nonOtif);
    assert.ok(typeOnly.problems.every(order => order.type === 'онлайн'));

    const all = api.otifBuildTypePurposeCellDetail(orders, '', '');
    assert.equal(all.orders, 3372);
    assert.equal(all.nonOtif, 39);
    assert.equal(all.problems.length, 39);

    const empty = api.otifBuildTypePurposeCellDetail(orders, 'внутренний отзыв', 'ПВЗ');
    assert.equal(empty.orders, 0);
    assert.equal(empty.otifPct, null);
    assert.deepEqual(empty.list, []);
    assert.deepEqual(empty.problems, []);
});

test('otif: тон тепловой карты не-OTIF соответствует порогам', () => {
    assert.equal(api.otifNonOtifHeatTone(null), 'empty');
    assert.equal(api.otifNonOtifHeatTone(undefined), 'empty');
    assert.equal(api.otifNonOtifHeatTone(0), 'best');
    assert.equal(api.otifNonOtifHeatTone(0.5), 'good');
    assert.equal(api.otifNonOtifHeatTone(1), 'good');
    assert.equal(api.otifNonOtifHeatTone(1.01), 'mid');
    assert.equal(api.otifNonOtifHeatTone(2), 'mid');
    assert.equal(api.otifNonOtifHeatTone(2.01), 'warn');
    assert.equal(api.otifNonOtifHeatTone(5), 'warn');
    assert.equal(api.otifNonOtifHeatTone(5.01), 'bad');
    assert.equal(api.otifNonOtifHeatTone(19), 'bad');
});

/* ---------- Фильтры, поиск, сортировка ---------- */

test('otif: анализ ограничен отделом складских операций цепи поставок', () => {
    assert.equal(orders.length, 3372);
    assert.ok(orders.every(order => order.units.every(unit => unit === api.OTIF_WAREHOUSE_UNIT)));
    assert.ok(parsed.records.every(record => record.unit === api.OTIF_WAREHOUSE_UNIT));
});

test('otif: при разборе другие подразделения отбрасываются, флаги не пересчитываются', () => {
    const headers = ['№ заказа', 'Артикул', 'OnTime', 'InFull', 'OTIF', 'ЛДАП', 'ФИО', 'Подразделение', 'Время завершения подбора сборки'];
    const rows = [
        headers,
        ['1001', 'SKU-1', 1, 0, 0, 'IVANOV', 'Иванов И. И.', api.OTIF_WAREHOUSE_UNIT, ''],
        ['1002', 'SKU-2', 1, 1, 1, 'PETROV', 'Петров П. П.', api.OTIF_WAREHOUSE_UNIT, ''],
        ['1003', 'SKU-3', 1, 1, 1, 'SIDOROV', 'Сидоров С. С.', 'дирекция', '']
    ];
    const result = api.otifParseRows(rows, { fileName: 'mini.xlsx' });
    assert.equal(result.records.length, 2);
    assert.equal(result.meta.rowCount, 2);
    assert.equal(result.meta.orderCount, 2);
    assert.equal(result.meta.employeeCount, 2);
    assert.equal(result.records[0].onTime, 1);
    assert.equal(result.records[0].inFull, 0);
    assert.equal(result.records[0].otif, 0);
    assert.equal(result.records[1].otif, 1);
    assert.ok(result.records.every(record => record.unit === api.OTIF_WAREHOUSE_UNIT));
});

test('otif: фильтры по дате и результату работают совместно', () => {
    const byDate = api.otifFilterOrders(orders, { dateFrom: '2026-11-01', dateTo: '2026-11-10' });
    assert.ok(byDate.length > 0);
    assert.ok(byDate.every(order => order.dateKey >= '2026-11-01' && order.dateKey <= '2026-11-10'));
    const late = api.otifFilterOrders(orders, { result: 'late' });
    assert.equal(late.length, 22);
    assert.ok(late.every(order => order.reason === 'late'));
    const problems = api.otifFilterOrders(orders, { result: 'problem' });
    assert.equal(problems.length, 39);
});

test('otif: фильтр по назначению заказа комбинируется с результатом', () => {
    const pickup = api.otifFilterOrders(orders, { purpose: 'Самовывоз' });
    assert.equal(pickup.length, 423);
    assert.ok(pickup.every(order => order.purpose === 'Самовывоз'));
    const pickupProblems = api.otifFilterOrders(orders, { purpose: 'Самовывоз', result: 'problem' });
    assert.equal(pickupProblems.length, 19);
    assert.ok(pickupProblems.every(order => order.purpose === 'Самовывоз' && !order.otif));
});

test('otif: поиск по заказу и сотруднику учитывает несколько слов', () => {
    assert.equal(api.otifSearchOrders(orders, '60204725').length, 442);
    assert.ok(api.otifSearchOrders(orders, 'Макаров').length > 0);
    const employeeList = api.otifSearchEmployees(employees, 'Макаров');
    assert.equal(employeeList.length, 1);
    assert.equal(employeeList[0].ldap, '60204725');
});

test('otif: фильтры по назначению и результату остаются чистой утилитой среза', () => {
    const pickup = api.otifFilterOrders(orders, { purpose: 'Самовывоз' });
    assert.ok(pickup.length > 0);
    assert.ok(pickup.every(order => order.purpose === 'Самовывоз'));
    const problems = api.otifFilterOrders(orders, { result: 'problem' });
    assert.equal(problems.length, 39);
});

test('otif: распределение сотрудников по OTIF покрывает все уровни', () => {
    const distribution = api.otifBuildEmployeeOtifDistribution(employees);
    assert.equal(distribution.total, 25);
    assert.equal(distribution.withoutPct, 0);
    assert.deepEqual(distribution.buckets.map(item => item.label), [
        '< 90%', '90–95%', '95–98%', '98–99,5%', '≥ 99,5%'
    ]);
    assert.equal(distribution.buckets.reduce((sum, item) => sum + item.count, 0), 25);
    assert.equal(distribution.buckets[0].count, 1);
    assert.equal(distribution.buckets[1].count, 0);
    assert.equal(distribution.buckets[2].count, 4);
    assert.equal(distribution.buckets[3].count, 7);
    assert.equal(distribution.buckets[4].count, 13);
});

test('otif: заказы сотрудника для карточки содержат его строки и OTIF', () => {
    const previous = api.state.tableOrders;
    api.state.tableOrders = orders;
    const rows = api.otifEmployeeModalOrders('60234158');
    assert.equal(rows.length, 44);
    assert.equal(rows.reduce((sum, row) => sum + row.lines, 0), 100);
    assert.equal(rows.reduce((sum, row) => sum + row.problemLines, 0), 7);
    assert.ok(rows.every(row => row.otifPct >= 0 && row.otifPct <= 100));
    assert.deepEqual(api.otifSortList(rows, 'lines', -1).map(row => row.lines),
        rows.map(row => row.lines).sort((a, b) => b - a));
    api.state.tableOrders = previous;
});

test('otif: сортировка не меняет исходный список', () => {
    const source = [{ n: 2 }, { n: 1 }, { n: 3 }];
    const sorted = api.otifSortList(source, 'n', 1);
    assert.deepEqual(sorted.map(item => item.n), [1, 2, 3]);
    assert.deepEqual(source.map(item => item.n), [2, 1, 3]);
});

/* ---------- Динамика ---------- */

test('otif: дневная динамика заполняет все 18 дней периода', () => {
    assert.equal(days.length, 18);
    assert.equal(days[0].dateKey, '2026-11-01');
    assert.equal(days[days.length - 1].dateKey, '2026-11-18');
    assert.equal(days.reduce((sum, day) => sum + day.orders, 0), 3372);
    assert.equal(days.reduce((sum, day) => sum + day.lines, 0), 4616);
    assert.equal(days.reduce((sum, day) => sum + day.otifLines, 0), 4557);
    assert.equal(days.reduce((sum, day) => sum + day.late + day.incomplete + day.both, 0), 39);
    const first = days[0];
    assert.equal(first.onTimeLines, 319);
    assert.equal(first.inFullLines, 320);
    assert.ok(Math.abs(first.employeeOtifPct - 99.53271028037383) < 1e-9);
    assert.equal(first.employeeOtifPct, api.otifAveragePct(
        api.otifPct(first.onTimeLines, first.lines),
        api.otifPct(first.inFullLines, first.lines)
    ));
    assert.equal(api.otifPeriodLabel(orders), '01.11.2026 — 18.11.2026');
});

test('otif: дневные проценты не выходят за границы 0–100', () => {
    for (const day of days) {
        for (const value of [day.otifPct, day.onTimePct, day.inFullPct, day.employeeOtifPct]) {
            assert.ok(value >= 0 && value <= 100);
        }
    }
});

test('otif: тепловая карта зон собирает OTIF по зонам и дням', () => {
    const heat = api.otifBuildZoneHeatmap(parsed.records, orders);
    assert.equal(heat.days.length, 15);
    assert.equal(heat.zones.length, 5);
    assert.deepEqual(heat.zones.map(zone => zone.zone), ['RM', 'U', 'EM', 'Y', 'P']);
    assert.equal(heat.totals.lines, 4616);
    assert.equal(heat.totals.otifLines, 4557);

    const rm = heat.zones.find(zone => zone.zone === 'RM');
    assert.equal(rm.lines, 2445);
    assert.equal(rm.otifLines, 2431);
    assert.equal(rm.otifPct, api.otifPct(rm.otifLines, rm.lines));
    const rmNov1 = rm.days.get('2026-11-01');
    assert.equal(rmNov1.lines, 143);
    assert.equal(rmNov1.otifLines, 142);
    assert.ok(rmNov1.qty > 0);

    const em = heat.zones.find(zone => zone.zone === 'EM');
    assert.ok(em.otifPct < api.OTIF_TARGET);
    const emNov8 = em.days.get('2026-11-08');
    assert.equal(emNov8.lines, 64);
    assert.equal(emNov8.otifLines, 56);

    assert.equal(heat.dayTotals.length, 15);
    assert.equal(heat.dayTotals.reduce((sum, day) => sum + day.lines, 0), 4616);
    assert.equal(heat.dayTotals.reduce((sum, day) => sum + day.otifLines, 0), 4557);
    assert.equal(heat.dayTotals[0].dateKey, '2026-11-01');
    assert.equal(heat.dayTotals[0].label, '01.11');

    assert.equal(api.otifHeatTone(89.9), 'bad');
    assert.equal(api.otifHeatTone(94.2), 'warn');
    assert.equal(api.otifHeatTone(97.9), 'mid');
    assert.equal(api.otifHeatTone(98), 'good');
    assert.equal(api.otifHeatTone(99.5), 'best');
    assert.equal(api.otifHeatTone(null), 'empty');
});

test('otif: пустые строки не создают зоны и дни тепловой карты', () => {
    const heat = api.otifBuildZoneHeatmap([], orders);
    assert.deepEqual(heat.zones, []);
    assert.deepEqual(heat.days, []);
    assert.deepEqual(heat.dayTotals, []);
    assert.equal(heat.totals.lines, 0);
    assert.equal(heat.totals.otifLines, 0);
    assert.equal(heat.totals.otifPct, null);
});

test('otif: гистограмма по отделам считает OTIF строк', () => {
    const depts = api.otifBuildDeptStats(parsed.records, orders);
    assert.equal(depts.length, 15);
    assert.equal(depts.reduce((sum, item) => sum + item.lines, 0), 4616);
    assert.equal(depts.reduce((sum, item) => sum + item.otifLines, 0), 4557);
    assert.deepEqual(depts.map(item => item.dept), [
        '1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12', '13', '14', '15'
    ]);

    const first = depts.find(item => item.dept === '1');
    assert.equal(first.lines, 957);
    assert.equal(first.otifLines, 940);
    assert.equal(first.problemLines, 17);
    assert.equal(first.otifPct, api.otifPct(first.otifLines, first.lines));
    assert.ok(first.orders > 0);
    assert.ok(first.employees > 0);

    const last = depts.find(item => item.dept === '15');
    assert.equal(last.lines, 301);
    assert.equal(last.otifLines, 300);
    assert.ok(depts.every(item => item.otifPct >= 0 && item.otifPct <= 100));
});

test('otif: карточка ячейки тепловой карты описывает зону и день', () => {
    const cell = api.otifBuildZoneCellDetail(parsed.records, orders, 'RM', '2026-11-01');
    assert.equal(cell.zone, 'RM');
    assert.equal(cell.dateKey, '2026-11-01');
    assert.equal(cell.lines, 143);
    assert.equal(cell.otifLines, 142);
    assert.equal(cell.problemLines, 1);
    assert.equal(cell.problems.length, 1);
    assert.equal(cell.otifPct, api.otifPct(142, 143));
    assert.ok(cell.orders > 0);
    assert.ok(cell.employees > 0);
    assert.equal(cell.employeeRows.reduce((sum, employee) => sum + employee.lines, 0), 143);
    assert.ok(cell.employeeRows.every(employee => employee.otifPct >= 0 && employee.otifPct <= 100));
    const problemRecord = parsed.records.find(record =>
        record.zone === 'RM' &&
        api.otifZoneRecordDateKey(record, orders.find(order => order.id === record.order)) === '2026-11-01' &&
        !api.otifLineSuccess(record)
    );
    assert.ok(problemRecord);
    assert.equal(cell.problems[0].order, problemRecord.order);
    assert.equal(cell.problems[0].otif, 0);
});

test('otif: итоговые ячейки тепловой карты охватывают день, зону и весь срез', () => {
    const day = api.otifBuildZoneCellDetail(parsed.records, orders, '', '2026-11-08');
    assert.equal(day.zone, '');
    assert.equal(day.lines, 314);
    assert.equal(day.otifLines, 300);
    assert.equal(day.problemLines, 14);

    const zone = api.otifBuildZoneCellDetail(parsed.records, orders, 'RM', '');
    assert.equal(zone.lines, 2445);
    assert.equal(zone.otifLines, 2431);

    const all = api.otifBuildZoneCellDetail(parsed.records, orders, '', '');
    assert.equal(all.lines, 4616);
    assert.equal(all.otifLines, 4557);
    assert.equal(all.problemLines, 59);
    assert.equal(all.employeeRows.reduce((sum, employee) => sum + employee.lines, 0), 4616);
    assert.equal(all.problems.length, 59);
    const bakumenko = all.employeeRows.find(employee => employee.ldap === '60234158');
    assert.ok(bakumenko);
    assert.equal(bakumenko.otifLines, 93);
    assert.equal(bakumenko.otifPct, 96.5);

    const empty = api.otifBuildZoneCellDetail(parsed.records, orders, 'RM', '2020-01-01');
    assert.equal(empty.lines, 0);
    assert.equal(empty.otifLines, 0);
    assert.equal(empty.otifPct, null);
    assert.deepEqual(empty.employeeRows, []);
    assert.deepEqual(empty.problems, []);
});

/* ---------- Форматирование и экспорт ---------- */

test('otif: вспомогательные функции дат и процентов', () => {
    assert.equal(api.otifAddDays('2026-11-30', 1), '2026-12-01');
    assert.equal(api.otifDayDiff('2026-11-01', '2026-11-18'), 17);
    assert.equal(api.otifFormatDateKey('2026-11-05'), '05.11.2026');
    assert.equal(api.otifFormatShortDate('2026-11-05'), '05.11');
    assert.equal(api.otifPct(1, 4), 25);
    assert.equal(api.otifPct(0, 0), null);
    assert.equal(api.otifFmtPct(96.61), '96,6%');
    assert.equal(api.otifRateTone(98), 'good');
    assert.equal(api.otifRateTone(95), 'warn');
    assert.equal(api.otifRateTone(92), 'warn');
    assert.equal(api.otifRateTone(80), 'bad');
});

test('otif: ползунок периода покрывает все календарные дни отчёта', () => {
    const bounds = api.otifPeriodBounds(parsed.records);
    assert.deepEqual(bounds, { minKey: '2026-11-01', maxKey: '2026-11-18', days: 18 });
    assert.equal(api.otifPeriodKeyAt(0, bounds), '2026-11-01');
    assert.equal(api.otifPeriodKeyAt(4, bounds), '2026-11-05');
    assert.equal(api.otifPeriodKeyAt(17, bounds), '2026-11-18');
    assert.equal(api.otifPeriodKeyAt(99, bounds), '2026-11-18');
    assert.equal(api.otifPeriodIndexAt('2026-11-05', 0, bounds), 4);
    assert.equal(api.otifPeriodIndexAt('', 7, bounds), 7);
    assert.equal(api.otifPeriodIndexAt('2026-11-18', 0, bounds), 17);
    assert.deepEqual(api.otifPeriodBounds([]), { minKey: '', maxKey: '', days: 0 });
});

test('otif: гистограмма периода строит все дни и подписи дат', () => {
    const previousPeriod = api.state.period;
    const previousOrders = api.state.orders;
    api.state.period = api.otifPeriodBounds(parsed.records);
    api.state.orders = orders;
    const hist = api.otifBuildPeriodHistogram();
    assert.equal(hist.length, 18);
    assert.equal(hist[0].key, '2026-11-01');
    assert.equal(hist[17].key, '2026-11-18');
    assert.equal(hist.reduce((sum, day) => sum + day.count, 0), orders.length);
    assert.equal(api.otifFormatShortDate(hist[0].key), '01.11');
    api.state.period = previousPeriod;
    api.state.orders = previousOrders;
});

test('otif: без ФИО сотрудник подписывается значением ЛДАП', () => {
    assert.equal(api.otifEmployeeName({ fio: '', ldap: 'WMSAPI' }), 'WMSAPI');
    assert.equal(api.otifEmployeeName({ fio: '   ', ldap: 'AZADOROZHNYY' }), 'AZADOROZHNYY');
    assert.equal(api.otifEmployeeName({ fio: 'Иванов И. И.', ldap: 'IVANOV' }), 'Иванов И. И.');
    assert.equal(api.otifEmployeeName({ fio: '', ldap: '' }), 'Без ФИО');
    assert.ok(employees.every(employee => employee.name === api.otifEmployeeName(employee)));
});

test('otif: признаки распознаются из чисел, строк и булевых значений', () => {
    assert.equal(api.otifFlag(1), 1);
    assert.equal(api.otifFlag('1'), 1);
    assert.equal(api.otifFlag('да'), 1);
    assert.equal(api.otifFlag(true), 1);
    assert.equal(api.otifFlag(0), 0);
    assert.equal(api.otifFlag('нет'), 0);
    assert.equal(api.otifFlag(''), 0);
});

test('otif: экспортные таблицы содержат все строки и заголовки', () => {
    const employeeRows = api.otifBuildEmployeeExportRows(employees);
    const orderRows = api.otifBuildOrderExportRows(orders);
    const dayRows = api.otifBuildDayExportRows(days);
    assert.equal(employeeRows.length, employees.length + 1);
    assert.equal(orderRows.length, orders.length + 1);
    assert.equal(dayRows.length, days.length + 1);
    assert.equal(employeeRows[0][0], 'ФИО');
    assert.equal(orderRows[0][0], '№ заказа');
    assert.equal(dayRows[0][0], 'Дата');
    assert.equal(employeeRows[1][1], '60204725');
    assert.equal(orderRows[1][1].split('.').length, 3);
    assert.ok(employeeRows[0].includes('OTIF сотрудника, %'));
    assert.ok(employeeRows[0].includes('Не-OTIF SKU'));
    assert.ok(employeeRows[0].includes('Собрано, шт.'));
    const bakumenkoRow = employeeRows.find(row => row[1] === '60234158');
    assert.ok(bakumenkoRow);
    const bakumenko = employees.find(item => item.ldap === '60234158');
    assert.ok(bakumenko);
    assert.ok(bakumenko.qty > 0);
    assert.equal(bakumenkoRow[5], bakumenko.qty);
    assert.equal(bakumenkoRow[7], 96.5);
    assert.ok(employeeRows[0].includes('Отказы (ОТКАЗ), шт.'));
    assert.ok(orderRows[0].includes('Частичные сборки, шт.'));
    assert.ok(dayRows[0].includes('Отказы (ОТКАЗ), шт.'));
    assert.ok(dayRows[0].includes('Частичные сборки, шт.'));
    assert.ok(dayRows[0].includes('Частичные заказы'));
    assert.equal(dayRows[0].includes('Неполные'), false);
    assert.equal(employeeRows[0].includes('OTIF строк, %'), false);
    assert.equal(employeeRows[0].includes('OTIF заказов'), false);
    assert.equal(employeeRows[0].includes('Проблемные заказы'), false);
});

/* ---------- Период, опоздания, отмены и модалки ---------- */

test('otif: пресеты периода считаются от последнего дня отчёта', () => {
    const bounds = api.otifPeriodBounds(parsed.records);
    const previous = api.state.period;
    api.state.period = bounds;
    assert.deepEqual(api.otifPeriodPresetRange('all'), [0, 17]);
    assert.deepEqual(api.otifPeriodPresetRange('7'), [11, 17]);
    assert.deepEqual(api.otifPeriodPresetRange('30'), [0, 17]);
    assert.deepEqual(api.otifPeriodPresetRange('month'), [0, 17]);
    assert.equal(api.otifPeriodPresetRange('unknown'), null);

    api.state.filters.dateFrom = '2026-11-12';
    api.state.filters.dateTo = '2026-11-18';
    assert.equal(api.otifPeriodPresetMatches('7'), true);
    assert.equal(api.otifPeriodPresetMatches('all'), false);
    api.state.filters.dateFrom = '2026-11-01';
    api.state.filters.dateTo = '2026-11-18';
    assert.equal(api.otifPeriodPresetMatches('all'), true);

    api.state.period = { minKey: '', maxKey: '', days: 0 };
    assert.deepEqual(api.otifPeriodPresetRange('all'), null);
    api.state.period = previous;
});

test('otif: сотрудники ниже ориентира 98% считаются по OTIF сотрудника', () => {
    const stats = api.otifEmployeeTargetStats(employees);
    assert.equal(stats.total, 25);
    assert.equal(stats.below, 5);
    assert.equal(stats.pct, 20);
    assert.deepEqual(api.otifEmployeeTargetStats([]), { total: 0, below: 0, pct: null });
    assert.deepEqual(api.otifEmployeeTargetStats(null), { total: 0, below: 0, pct: null });
});

test('otif: опоздание считается в минутах и не уходит в минус', () => {
    const plan = Date.UTC(2026, 10, 1, 10, 0, 0);
    assert.equal(api.otifDelayMinutes(plan + 45 * 60000, plan), 45);
    assert.equal(api.otifDelayMinutes(plan - 30 * 60000, plan), 0);
    assert.equal(api.otifDelayMinutes(NaN, plan), 0);
    assert.equal(api.otifDelayMinutes(plan, null), 0);
    assert.equal(api.otifFmtMinutes(0), '—');
    assert.equal(api.otifFmtMinutes(45), '45 мин');
    assert.equal(api.otifFmtMinutes(125.6), '2 ч 6 мин');
    assert.equal(api.otifFmtMinutes(1500), '1 д 1 ч');
});

test('otif: итоги опозданий и отмен совпадают с образцом', () => {
    assert.equal(totals.delayOrders, 22);
    assert.ok(Math.abs(totals.avgDelayMin - 128.9999977272727) < 1e-6);
    assert.ok(Math.abs(totals.delayMinMax - 2017.0000166666666) < 1e-6);
    assert.equal(totals.cancelled, 852);
    assert.equal(totals.cancelledLines, 18);
    assert.equal(totals.cancelledOrders, 17);

    const maxOrder = orders.find(order => order.id === '3001426117418480');
    assert.ok(maxOrder);
    assert.ok(Math.abs(maxOrder.delayMin - 2017.0000166666666) < 1e-6);
    assert.equal(maxOrder.delayLines, 1);

    const topEmployee = employees.find(employee => employee.ldap === '60204725');
    assert.ok(topEmployee);
    assert.equal(topEmployee.lateLines, 1);
    assert.equal(topEmployee.avgDelayMin, 166);
    assert.equal(topEmployee.cancelledLines, 2);
});

test('otif: отказы (ОТКАЗ) отделены от частичных отмен', () => {
    assert.equal(api.otifIsRefusal('Отказ'), true);
    assert.equal(api.otifIsRefusal('  отказ  '), true);
    assert.equal(api.otifIsRefusal('Частично'), false);
    assert.equal(api.otifIsRefusal('Завершено'), false);
    assert.equal(api.otifIsRefusal(''), false);

    const refusedRecords = parsed.records.filter(record => record.refused);
    assert.equal(refusedRecords.length, 4);
    assert.ok(refusedRecords.every(record => record.status === 'Отказ'));
    assert.ok(refusedRecords.every(record => record.refusedQty === record.cancelled));
    assert.ok(refusedRecords.every(record => record.partialCancelQty === 0));
    assert.ok(parsed.records.filter(record => record.partialCancelQty > 0)
        .every(record => record.status === 'Частично'));

    assert.equal(totals.refusedQty, 31);
    assert.equal(totals.refusedLines, 4);
    assert.equal(totals.refusedOrders, 4);
    assert.equal(totals.partialCancelQty, 821);
    assert.equal(totals.partialCancelLines, 14);
    assert.equal(totals.partialCancelOrders, 13);
    assert.ok(Math.abs(totals.refusedQty + totals.partialCancelQty - totals.cancelled) < 1e-9);

    const dayRefused = days.reduce((sum, day) => sum + day.refusedQty, 0);
    const dayPartial = days.reduce((sum, day) => sum + day.partialCancelQty, 0);
    assert.ok(Math.abs(dayRefused - totals.refusedQty) < 1e-9);
    assert.ok(Math.abs(dayPartial - totals.partialCancelQty) < 1e-9);

    const orderRefused = orders.filter(order => order.refusedLines > 0);
    assert.equal(orderRefused.length, 4);
    assert.ok(orderRefused.every(order => order.refused && order.refusedQty > 0));
});

test('otif: отказы и частичные сборки восстанавливаются из статуса в старых записях', () => {
    const legacy = parsed.records.map(record => {
        const copy = { ...record };
        delete copy.refused;
        delete copy.refusedQty;
        delete copy.partialCancelQty;
        return copy;
    });
    assert.equal(legacy.some(record => 'refused' in record), false);
    const rebuilt = api.otifBuildAggregates(legacy);
    const rebuiltTotals = api.otifComputeTotals(rebuilt.orders);
    assert.equal(rebuiltTotals.refusedQty, totals.refusedQty);
    assert.equal(rebuiltTotals.refusedLines, totals.refusedLines);
    assert.equal(rebuiltTotals.partialCancelQty, totals.partialCancelQty);
    assert.equal(rebuiltTotals.partialCancelLines, totals.partialCancelLines);
});

test('otif: опоздание восстанавливается из дат в старых записях IndexedDB', () => {
    const legacy = parsed.records.map(record => {
        const copy = { ...record };
        delete copy.delayMin;
        return copy;
    });
    assert.equal(legacy.some(record => 'delayMin' in record), false);
    const rebuilt = api.otifBuildAggregates(legacy);
    const rebuiltTotals = api.otifComputeTotals(rebuilt.orders);
    assert.equal(rebuiltTotals.delayOrders, totals.delayOrders);
    assert.ok(Math.abs(rebuiltTotals.avgDelayMin - totals.avgDelayMin) < 1e-9);
    assert.equal(rebuiltTotals.delayMinMax, totals.delayMinMax);
});

test('otif: дни содержат опоздания и отмены', () => {
    const first = days.find(day => day.dateKey === '2026-11-01');
    assert.ok(first);
    assert.equal(first.cancelled, 6);
    assert.ok(first.cancelledLines > 0);
    assert.ok(first.delayOrders > 0);
    assert.ok(first.avgDelayMin > 0);
    assert.equal(first.delayMinMax, 7);
    assert.ok(days.every(day => Number.isFinite(day.avgDelayMin)));
});

test('otif: гистограмма периода, подписи дат и модалки слоями есть в разметке', () => {
    assert.ok(serviceHtml.includes('id="periodHist"'));
    assert.ok(serviceHtml.includes('id="periodHistLabels"'));
    for (const preset of ['all', '7', '30']) {
        assert.ok(serviceHtml.includes(`data-period-preset="${preset}"`));
    }
    assert.equal(serviceHtml.includes('data-period-preset="month"'), false);
    assert.equal(serviceHtml.includes('Этот месяц'), false);
    assert.equal(serviceHtml.includes('type="date"'), false);
    assert.equal(serviceHtml.includes('id="fDateFrom"'), false);
    assert.ok(serviceHtml.includes('function otifFilterDay'));
    assert.ok(serviceHtml.includes('otifFilterDay(this.dataset.day)'));
    assert.ok(serviceHtml.includes('id="purposeChart"'));
    assert.ok(serviceHtml.includes('Назначение отзыва по не-OTIF признаку'));
    assert.equal(serviceHtml.includes('Назначение отзыва: OTIF и не-OTIF'), false);
    assert.ok(serviceHtml.includes('function otifPurposeStats'));
    assert.ok(serviceHtml.includes('function otifRenderPurposeChart'));
    assert.equal(serviceHtml.includes('OTIF сотрудника'), true);
    assert.equal(serviceHtml.includes('Общий OTIF'), true);
    assert.equal(serviceHtml.includes('Отказы (ОТКАЗ), шт.'), true);
    assert.equal(serviceHtml.includes('id="fStore"'), false);
    assert.equal(serviceHtml.includes('id="filtersPanel"'), false);
    assert.equal(serviceHtml.includes('id="fPurpose"'), false);
    assert.equal(serviceHtml.includes('id="fType"'), false);
    assert.equal(serviceHtml.includes('id="fResult"'), false);
    assert.equal(serviceHtml.includes('class="btn btn-reset"'), false);
    assert.equal(serviceHtml.includes('filter-hint'), false);
    assert.equal(serviceHtml.includes('otif-filters-inline'), false);
    assert.equal(serviceHtml.includes('id="delayChart"'), false);
    assert.equal(serviceHtml.includes('id="cancelledChart"'), false);
    assert.equal(serviceHtml.includes('id="dailyChart"'), false);
    assert.equal(serviceHtml.includes('id="deptChart"'), false);
    assert.equal(serviceHtml.includes('id="employeeDistChart"'), false);
    assert.ok(serviceHtml.indexOf('id="periodPanel"') < serviceHtml.indexOf('id="priorityCards"'));
    assert.ok(serviceHtml.indexOf('id="priorityCards"') < serviceHtml.indexOf('class="charts-board"'));
    assert.ok(serviceHtml.indexOf('class="charts-board"') < serviceHtml.indexOf('id="mainTabs"'));
    assert.ok(serviceHtml.indexOf('id="mainTabs"') < serviceHtml.indexOf('id="panel-employees"'));
    const boardStart = serviceHtml.indexOf('class="charts-board"');
    const boardEnd = serviceHtml.indexOf('id="mainTabs"');
    const boardCode = serviceHtml.slice(boardStart, boardEnd);
    for (const canvas of ['reasonsChart', 'purposeChart', 'ordersResultChart']) {
        assert.ok(boardCode.includes(`id="${canvas}"`), `график ${canvas} в борде`);
    }
    assert.ok(boardCode.includes('id="zoneHeatmap"'));
    assert.ok(boardCode.includes('id="typePurposeHeatmap"'));
    assert.equal(boardCode.includes('id="ordersTypeChart"'), false);
    assert.equal(serviceHtml.includes('ordersTypeChart'), false);
    assert.ok(boardCode.includes('🗺️ OTIF по зонам сборки'));
    assert.ok(boardCode.includes('Причины не-OTIF'));
    assert.ok(boardCode.includes('Не-OTIF по типу и назначению заказа'));
    assert.equal(boardCode.includes('OTIF по типам заказов'), false);
    assert.ok(boardCode.includes('Структура результатов заказов'));
    for (const panel of ['employees', 'orders', 'dynamics']) {
        const start = serviceHtml.indexOf(`id="panel-${panel}"`);
        const end = serviceHtml.indexOf('</section>', start);
        const slice = serviceHtml.slice(start, end);
        assert.equal(slice.includes('<canvas'), false, `во вкладке ${panel} нет диаграмм`);
    }
    const stickyCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifInitStickyFilters'),
        serviceHtml.indexOf('function otifInit()')
    );
    assert.ok(stickyCode.includes("getElementById('periodPanel')"));
    assert.equal(stickyCode.includes("getElementById('filtersPanel')"), false);
    assert.ok(serviceHtml.indexOf('id="kpiSummary"') > serviceHtml.indexOf('id="periodPanel"'));
    assert.ok(serviceHtml.indexOf('id="kpiSummary"') < serviceHtml.indexOf('id="priorityCards"'));
    assert.equal(serviceHtml.includes('id="kpiEmployees"'), false);
    assert.equal(serviceHtml.includes('id="kpiOrders"'), false);
    assert.equal(serviceHtml.includes('id="kpiDynamics"'), false);
    const summaryKpiCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifBuildSummaryKpi'),
        serviceHtml.indexOf('function otifRenderPriorityCards')
    );
    assert.ok(summaryKpiCode.includes('Общий OTIF сотрудников'));
    assert.ok(summaryKpiCode.includes('Общий OTIF заказов'));
    assert.ok(summaryKpiCode.includes('Количество заказов'));
    assert.ok(summaryKpiCode.includes('Опоздание сборок'));
    assert.ok(summaryKpiCode.includes('Сотрудники ниже ориентира'));
    assert.ok(summaryKpiCode.includes('не-OTIF'));
    assert.ok(summaryKpiCode.includes('OnTime'));
    assert.ok(summaryKpiCode.includes('InFull'));
    assert.ok(serviceHtml.includes('state.periodTotals = state.totals'));
    assert.ok(serviceHtml.includes('📦 Заказы сотрудника'));
    assert.equal(serviceHtml.includes('📦 Последние заказы'), false);
    assert.ok(serviceHtml.includes('function otifSortEmployeeOrders'));
    assert.ok(serviceHtml.includes('function otifRenderEmployeeOrdersTable'));
    assert.ok(serviceHtml.includes('data-emp-order-sort'));
    assert.equal(serviceHtml.includes("otifModalStat(otifFmtMinutes(employee.avgDelayMin), 'Ср. опоздание')"), false);
    assert.ok(serviceHtml.includes('function otifBuildEmployeeOtifDistribution'));
    assert.ok(serviceHtml.includes('function otifRenderChartsBoard'));
    const boardRenderCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifRenderChartsBoard'),
        serviceHtml.indexOf('function otifRenderTabs')
    );
    assert.ok(boardRenderCode.includes('otifRenderZoneHeatmap'));
    assert.ok(boardRenderCode.includes('otifRenderReasonsChart'));
    assert.ok(boardRenderCode.includes('otifRenderPurposeChart'));
    assert.ok(boardRenderCode.includes('otifRenderTypePurposeHeatmap'));
    assert.ok(boardRenderCode.includes('otifRenderOrderCharts'));
    const reasonsCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifRenderReasonsChart'),
        serviceHtml.indexOf('function otifBuildEmployeeDaySeries')
    );
    assert.ok(reasonsCode.includes("type: 'pie'"));
    assert.ok(reasonsCode.includes('breakdown.late'));
    assert.ok(reasonsCode.includes('breakdown.incomplete'));
    assert.ok(reasonsCode.includes('breakdown.both'));
    assert.equal(reasonsCode.includes("type: 'bar'"), false);
    const purposeCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifRenderPurposeChart'),
        serviceHtml.indexOf('function otifRenderReasonsChart')
    );
    assert.ok(purposeCode.includes("type: 'pie'"));
    assert.ok(purposeCode.includes('item.nonOtif'));
    assert.ok(purposeCode.includes('item.otif'));
    assert.equal(purposeCode.includes("type: 'bar'"), false);
    assert.equal(serviceHtml.includes('id="fUnit"'), false);
    assert.equal(serviceHtml.includes('priorityUnitFilter'), false);
    assert.equal(serviceHtml.includes('otifPriorityUnits'), false);
    assert.equal(serviceHtml.includes('priority-dept-filter'), false);
    assert.equal(serviceHtml.includes('id="empStatusFilter"'), false);
    assert.equal(serviceHtml.includes('id="orderResultFilter"'), false);
    assert.equal(serviceHtml.includes('table-filter'), false);
    assert.equal(serviceHtml.includes('function otifFilterEmployeesByStatus'), false);
    assert.equal(serviceHtml.includes('function otifFilterOrdersByResult'), false);
    assert.ok(serviceHtml.includes('id="zoneHeatmap"'));
    assert.ok(serviceHtml.includes('OTIF по зонам сборки'));
    assert.ok(serviceHtml.includes('function otifBuildZoneHeatmap'));
    assert.ok(serviceHtml.includes('function otifRenderZoneHeatmap'));
    assert.ok(serviceHtml.includes('function otifBuildDeptStats'));
    assert.ok(serviceHtml.includes('id="zoneCellModal"'));
    assert.ok(serviceHtml.includes('function otifBuildZoneCellDetail'));
    assert.ok(serviceHtml.includes('function otifOpenZoneCell'));
    assert.ok(serviceHtml.includes('data-heat-zone'));
    assert.ok(serviceHtml.includes("closest('[data-heat-zone]')"));
    const activeTabCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifRenderActiveTab'),
        serviceHtml.indexOf('function otifRenderAll')
    );
    assert.ok(activeTabCode.includes('otifRenderEmployeeTable'));
    assert.ok(activeTabCode.includes('otifRenderOrderTable'));
    assert.ok(activeTabCode.includes('otifRenderDailyTable'));
    assert.equal(activeTabCode.includes('Canvas'), false);
    assert.equal(activeTabCode.includes('otifRenderChartsBoard'), false);
    assert.equal(activeTabCode.includes('otifRenderEmployeeKpi'), false);
    assert.equal(activeTabCode.includes('otifRenderOrderKpi'), false);
    assert.equal(activeTabCode.includes('otifRenderDynamicsKpi'), false);
    assert.ok(serviceHtml.includes("const displayName = cleanValue(employee.name) || otifEmployeeName(employee);"));
    assert.equal(serviceHtml.includes('Неполные'), false);
    assert.ok(serviceHtml.includes('Частичные заказы'));
    assert.equal(serviceHtml.includes('OTIF строк, %'), false);
    assert.equal(serviceHtml.includes('OTIF строк</span>'), false);
    assert.equal(serviceHtml.includes('id="fWarehouseOnly"'), false);
    assert.equal(serviceHtml.includes('Только отдел складских операций цепи поставок'), false);
    assert.equal(serviceHtml.includes('warehouseOnly'), false);
    assert.equal(serviceHtml.includes('filter-toggle'), false);
    assert.equal(serviceHtml.includes('id="fEmployee"'), false);
    assert.ok(serviceHtml.includes('function otifBuildEmployeeDaySeries'));
    assert.ok(serviceHtml.includes('SKU и OTIF сотрудника по дням'));
    assert.ok(serviceHtml.includes('Заказы с не-OTIF SKU'));
    assert.ok(serviceHtml.includes('data-emp-sort="qty"'));
    assert.ok(serviceHtml.includes('Собрано, шт.'));
    assert.ok(serviceHtml.includes('💾 Данные сохранены'));
    assert.ok(serviceHtml.includes('| Дата: '));
    assert.equal(serviceHtml.includes('>Строк '), false);
    assert.equal(serviceHtml.includes('employeeChart'), false);
    assert.equal(serviceHtml.includes('otif-chart-featured'), false);
    assert.equal(serviceHtml.includes('priority-ldap'), false);
    assert.ok(serviceHtml.includes('<span id="dataInfo"></span>'));
    assert.ok(serviceHtml.includes('function otifUpdateModalStack'));
    assert.ok(serviceHtml.includes('function otifCloseTopModal'));
    assert.ok(serviceHtml.includes('otifOpenModal(\'orderModal\')'));
    assert.equal(serviceHtml.includes('setupEscapeToClose('), false);
    assert.ok(serviceHtml.includes('function otifBuildTypePurposeHeatmap'));
    assert.ok(serviceHtml.includes('function otifBuildTypePurposeCellDetail'));
    assert.ok(serviceHtml.includes('function otifNonOtifHeatTone'));
    assert.ok(serviceHtml.includes('function otifRenderTypePurposeHeatmap'));
    assert.ok(serviceHtml.includes('id="typePurposeModal"'));
    assert.ok(serviceHtml.includes('function otifOpenTypePurposeCell'));
    assert.ok(serviceHtml.includes('data-tp-type'));
    assert.ok(serviceHtml.includes('data-tp-purpose'));
    assert.ok(serviceHtml.includes("closest('[data-tp-type]')"));
    assert.ok(serviceHtml.includes('if (!cell.orders || !cell.nonOtif)'));
    assert.ok(serviceHtml.includes('Нет не-OTIF заказов'));
    assert.ok(serviceHtml.includes('detail.problems'));
    assert.ok(serviceHtml.includes('Проблемные заказы'));
    assert.ok(serviceHtml.includes('table.zone-heatmap.type-purpose-heatmap'));
    const heatCss = serviceHtml.slice(
        serviceHtml.indexOf('table.zone-heatmap.type-purpose-heatmap {'),
        serviceHtml.indexOf('table.zone-heatmap.type-purpose-heatmap th {')
    );
    assert.ok(heatCss.includes('min-width: 0'));
    const heatCode = serviceHtml.slice(
        serviceHtml.indexOf('function otifRenderTypePurposeHeatmap'),
        serviceHtml.indexOf('function otifRenderDailyTable')
    );
    assert.ok(heatCode.includes('otifBuildTypePurposeHeatmap'));
    assert.ok(heatCode.includes('otifNonOtifHeatTone'));
    assert.ok(heatCode.includes('heat-tone-'));
    assert.ok(heatCode.includes('Не-OTIF:'));
    assert.equal(heatCode.includes('Все назначения'), false);
    assert.equal(heatCode.includes('zone-total-row'), false);
    assert.equal(heatCode.includes('zone-total-cell'), false);
    assert.ok(heatCode.includes('typePurposeHeatmap'));
});

test('otif: инфо-модалка компактная, без методических формул', () => {
    assert.ok(serviceHtml.includes('id="infoModal"'));
    assert.ok(serviceHtml.includes('Информация и инструкция'));
    assert.ok(serviceHtml.includes('class="important-header"'));
    assert.ok(serviceHtml.includes('class="info-cards"'));
    assert.equal(serviceHtml.includes('🧮 Формулы'), false);
    assert.equal(serviceHtml.includes('Как заказы закрепляются за сотрудниками'), false);
    assert.equal(serviceHtml.includes('📅 Период и дата заказа'), false);
    assert.ok(serviceHtml.includes('(OnTime % + InFull %) / 2'));
});

test('otif: таблица сотрудников по умолчанию показывает не-OTIF строки первыми', () => {
    assert.deepEqual(api.state.empSort, { field: 'problemLines', dir: -1 });
    const sorted = api.otifSortList(employees, 'problemLines', -1);
    assert.ok(sorted[0].problemLines >= sorted[1].problemLines);
    assert.ok(sorted[sorted.length - 1].problemLines <= sorted[0].problemLines);
});
