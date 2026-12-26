const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

global.ExcelJS = require('../docs/vendor/exceljs.min.js');
global.Decimal = require('../docs/vendor/decimal.min.js');
global.JSZip = require('../docs/vendor/jszip.min.js');
const { calculate, readBook, exportBook } = require('../docs/tabulator.js');

function workbook(rows, paid = [], symbols = []) {
    const book = new ExcelJS.Workbook();
    book.addWorksheet('排表').addRows(rows);
    book.addWorksheet('paid').addRows([['cn', '已交'], ...paid]);
    book.addWorksheet('symbol').addRows(symbols);
    return book;
}

test('原模板导入、统计和导出公式', async () => {
    const input = fs.readFileSync(path.join(__dirname, '..', 'input.xlsx'));
    const result = calculate(await readBook(input));
    assert.deepEqual([result.customers.length, result.count, +result.amount, +result.received],
        [19, 83, 917.98, 30]);
    const output = await readBook(await exportBook(result).xlsx.writeBuffer());
    const sheet = output.worksheets[0];
    assert.equal(sheet.getCell('B2').value, '北1;真1;毛1;');
    assert.equal(sheet.getCell('H1').value, '商品明细汇总');
    assert.equal(sheet.getCell('L2').formula, 'ROUND(J2-K2,2)');
    assert.equal(sheet.getCell('L22').result, 887.98);
    assert.equal(sheet.getCell('E22').value, null);
});

test('公式缓存为 0 时按显式零均价处理', async () => {
    const source = workbook([
        ['首盒', '调价', '数量', 10], ['甲', 0, 1, 'a'],
        ['单领', null, null, { formula: '1-1', result: 0 }], ['乙', 2, 1, 'a']
    ]);
    const result = calculate(await readBook(await source.xlsx.writeBuffer()));
    assert.equal(+result.amount, 12);
    assert.equal(result.groups[1].empty, false);
});

test('合并调价后逐件向上进到分，付款先合计再进到分', () => {
    const result = calculate(workbook([
        ['首盒', '调价', '数量', 1.007],
        ['甲', -0.006, 3, '甲', ' 甲 ', '甲'],
        ['乙', -0.007, 1, '乙']
    ], [['甲', 1.001], ['甲', 0.002], ['只付款', 2]]));
    assert.deepEqual(result.customers.map(c => +c.total), [3.03, 1, 0]);
    assert.deepEqual(result.customers.map(c => +c.balance), [2.02, 1, -2]);
});

test('后续分盒沿用第一盒均价，重复名称和保留列不会冲突', () => {
    const rows = [['A', '调价', '数量', 10], ['商品', 0, 1, 'a']];
    for (const name of ['A', 'A_2', 'A总价', '已交', 'B', 'B', 'B', 'B', 'B']) {
        rows.push([name], ['商品', 0, 1, 'a']);
    }
    rows[2][3] = 20;
    const sheet = exportBook(calculate(workbook(rows, [['a', 1]]))).worksheets[0];
    assert.equal(sheet.getCell('AJ2').result, 109);
    assert.equal(sheet.getCell('AK2').result, 109.11);
    assert.equal(new Set(sheet.getRow(1).values.slice(1)).size, 37);
});

test('空均价、旧模板说明、付款读取中断和纯文本 CN', async () => {
    const result = calculate(workbook([
        ['分盒'], ['商品', 1, 3, 'NA', '001', '=1+1']
    ], [['注：cn可重复', 1], ['NA', 2], ['NA', '错误'], ['NA', 3]]));
    assert.equal(result.customers.length, 3);
    assert.equal(+result.received, 2);
    assert.match(result.warnings[0], /paid!B4/);
    const saved = await readBook(await exportBook(result).xlsx.writeBuffer());
    assert.equal(saved.worksheets[0].getCell('A4').value, '=1+1');
});

test('格式错误给出原始位置，简称冲突不合并', () => {
    const first = ['首盒', '调价', '数量', 10];
    for (const [row, location] of [
        [['甲', 0, 2, 'a'], /E3/], [['甲', 0, 1, 'a', 'b'], /E3/],
        [['甲', null, 1, 'a'], /B3/], [['甲', 0, '二', 'a'], /C3/]
    ]) {
        assert.throws(() => calculate(workbook([first, [], row])), location);
    }
    assert.throws(() => calculate(workbook([first, ['甲', 0, 1, 'a'], ['乙', 0, 1, 'a']],
        [], [['甲', '同'], ['乙', '同']])), /简称/);
});

test('微信按个人应补金额加 0.1% 进到分，退款与结清不变，合计逐人求和', async () => {
    const result = calculate(workbook([
        ['A', '调价', '数量', 100],
        ['甲', 0, 5, 'a', 'b', 'c', 'd', 'e']
    ], [['b', 99.99], ['c', 110], ['d', 100], ['e', 99.99], ['f', 1]]));
    const saved = await readBook(await exportBook(result).xlsx.writeBuffer());
    const sheet = saved.worksheets[0];
    const column = sheet.getRow(1).values.indexOf('微信参考金额');
    assert.deepEqual(result.customers.map((c, i) => sheet.getRow(i + 2).getCell(column).result),
        [100.1, 0.02, -10, 0, 0.02, -1]);
    assert.equal(sheet.getRow(9).getCell(column).result, 89.14);
    assert.equal(sheet.getRow(9).getCell(column - 1).result, 89.02);
});

test('商品明细汇总按盒保留简称、件数和仅付款记录，独立于分盒列', async () => {
    const data = calculate(workbook([
        ['A', '调价', '数量', 10], ['小熊', 0, 2, '团员', '团员'], ['兔', 0, 1, '团员'],
        ['商品明细汇总'], ['小熊', 0, 1, '团员']
    ], [['只付款', 1]], [['小熊', '熊']]));
    const options = { details: false, groupCount: false, groupAmount: false, count: false,
        amount: false, paid: false, balance: false, wechat: false };
    const saved = await readBook(await exportBook(data, options).xlsx.writeBuffer());
    const sheet = saved.worksheets[0];
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['cn', '商品明细汇总', 'cn']);
    assert.equal(sheet.getCell('B2').value, 'A · 熊 × 2、兔 × 1\n商品明细汇总_2 · 熊 × 1');
    assert.equal(sheet.getCell('B2').alignment.wrapText, true);
    assert.equal(sheet.getCell('B3').value, '仅有付款记录');
});

test('仅导出汇总，隐藏退补也按真实应补额计算微信金额', () => {
    const data = calculate(workbook([
        ['A', '调价', '数量', 10], ['甲', 0, 1, 'a'],
        ['B'], ['乙', 0, 2, 'a', 'a']
    ], [['a', 15]]));
    const sheet = exportBook(data, { details: false, groupCount: false, groupAmount: false,
        summary: false, paid: false, balance: false }).worksheets[0];
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['cn', '总数', '总价', '微信参考金额', 'cn']);
    assert.deepEqual(sheet.getRow(2).values.slice(1), ['a', 3, 30, 15.02, 'a']);
    assert.equal(sheet.getCell('D4').result, 15.02);
    assert.equal(sheet.conditionalFormattings.length, 0);
});

test('所有盒共用列设置，隐藏汇总后公式和蓝退红补跟随实际列号', () => {
    const data = calculate(workbook([
        ['A', '调价', '数量', 10], ['甲', 0, 1, 'a'],
        ['B'], ['乙', 0, 1, 'a']
    ], [['a', 8]]));
    const sheet = exportBook(data, { details: false, groupCount: false, count: false,
        summary: false, amount: false, wechat: false }).worksheets[0];
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['cn', 'A总价', 'B总价', '已交', '蓝退红补', 'cn']);
    assert.equal(sheet.getCell('E2').result, 12);
    assert.match(sheet.getCell('E2').formula, /SUM\(B2,C2\).*D2/);
    assert.equal(sheet.conditionalFormattings[0].ref, 'E2:E2');
});

test('没有已交数据时微信按总价计算，无有效输出列时提示', () => {
    const data = calculate(workbook([['A'], ['甲', 10.01, 1, 'a']]));
    const options = { details: false, groupCount: false, groupAmount: false, summary: false, count: false };
    const sheet = exportBook(data, options).worksheets[0];
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['cn', '总价', '微信参考金额', 'cn']);
    assert.equal(sheet.getCell('C2').result, 10.03);
    assert.match(sheet.getCell('C2').formula, /B2/);
    assert.throws(() => exportBook(data, { ...options, amount: false, wechat: false }), /至少/);
});
