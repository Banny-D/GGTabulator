'use strict';

Decimal.set({ precision: 28 });
const zero = new Decimal(0);
const cents = amount => amount.toDecimalPlaces(2, Decimal.ROUND_CEIL);
const text = value => String(value ?? '').trim();

function number(value, address) {
    const s = text(value);
    if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(s) || !Number.isFinite(Number(s))) {
        throw new Error(`${address} 必须填写数字，当前值为“${s}”`);
    }
    return new Decimal(s.replace(/^\+/, ''));
}

async function readBook(bytes) {
    try {
        return await new ExcelJS.Workbook().xlsx.load(bytes);
    } catch {
        // 部分工作簿（包括原模板）使用 x: 前缀，ExcelJS 只识别默认命名空间。
        const zip = await JSZip.loadAsync(bytes);
        for (const part of zip.file(/^xl\/(workbook|sharedStrings|styles|worksheets\/sheet\d+)\.xml$/)) {
            const xml = await part.async('string');
            if (xml.includes('xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"')) {
                zip.file(part.name, xml.replace(/<(\/?)x:/g, '<$1').replace('xmlns:x=', 'xmlns='));
            }
        }
        return new ExcelJS.Workbook().xlsx.load(await zip.generateAsync({ type: 'uint8array' }));
    }
}

function values(row) {
    return row.values.map((value, i) => {
        if (value?.richText) return value.richText.map(run => run.text).join('');
        if (value?.hyperlink) return value.text;
        // row.values 会省略值为 0 的公式缓存，直接从单元格读取。
        if (value?.formula || value?.sharedFormula) value = row.getCell(i).result;
        if (value?.error || value == null) {
            throw new Error(`${row.getCell(i).address} 的公式没有有效结果，请用 Excel 重算并保存`);
        }
        return value;
    });
}

function payments(sheet, warnings) {
    const paid = new Map();
    try {
        sheet?.eachRow((row, n) => {
            const [, name, value] = values(row);
            const cn = text(name);
            if ((n === 1 && cn.toLowerCase() === 'cn') || (!cn && !text(value))) return;
            if (['注：cn可重复', '注：paid表可以清空或删除，不影响程序运行'].includes(cn)) return;
            if (!cn) throw new Error(`paid!A${n} 缺少 CN`);
            paid.set(cn, (paid.get(cn) ?? zero).plus(number(value, `paid!B${n} 已交金额`)));
        });
    } catch (error) {
        warnings.push(`退补表读取中断（${error.message}），仅使用此前读到的记录，请核对后再结算。`);
    }
    for (const [cn, amount] of paid) paid.set(cn, cents(amount));
    return paid;
}

function calculate(book) {
    const sheet = book.worksheets[0];
    if (!sheet || ['paid', 'symbol'].includes(sheet.name)) throw new Error('请把排表放在第一个工作表');
    if (!text(sheet.getCell('A1').value)) throw new Error('A1 缺少首盒名称');
    const aliases = new Map();
    book.getWorksheet('symbol')?.eachRow((row, n) => {
        const [, name, alias] = values(row).map(text);
        if (!name || !alias) return;
        if (aliases.has(name) && aliases.get(name) !== alias) {
            throw new Error(`symbol!A${n} 商品“${name}”有多个简称`);
        }
        aliases.set(name, alias);
    });

    const groups = [], warnings = [], orders = new Map();
    const used = new Set(['cn', '商品明细汇总', '总数', '总价', '已交', '蓝退红补', '微信参考金额']);
    let group;
    sheet.eachRow((row, n) => {
        const cells = values(row);
        if (!cells.some(text)) return;
        const name = text(cells[1]);
        if (!name) throw new Error(`A${n} 缺少分盒或商品名称`);
        if (n === 1 || (!text(cells[2]) && !text(cells[3]))) {
            if (n > 1 && cells.slice(5).some(text)) throw new Error(`第 ${n} 行分盒均价后有多余内容，请检查调价、数量和 CN`);
            let title = name, suffix = 1;
            while (['', '总数', '总价'].some(label => used.has(title + label))) title = name + '_' + ++suffix;
            if (title !== name) warnings.push(`A${n} 分盒名冲突，已将“${name}”改为“${title}”。`);
            for (const label of ['', '总数', '总价']) used.add(title + label);
            const empty = !text(cells[4]);
            const price = empty ? (groups[0]?.price ?? zero) : number(cells[4], `D${n} 均价`);
            group = { title, price, row: n, empty, labels: new Map(), count: 0, delta: zero, total: zero };
            groups.push(group);
            return;
        }

        const adjustment = number(cells[2], `B${n} 调价`);
        const count = cells[3];
        if (!Number.isInteger(count) || count < 0) throw new Error(`C${n} 数量必须是非负整数`);
        let label = aliases.get(name) || name;
        if (/^\d|\d$/.test(label)) label = '/' + label + ':';
        if (group.labels.has(label) && group.labels.get(label) !== name) {
            throw new Error(`A${n} 商品“${name}”与“${group.labels.get(label)}”的简称重复`);
        }
        group.labels.set(label, name);
        const unit = cents(group.price.plus(adjustment));
        for (let i = 4; i < Math.max(count + 4, cells.length); i++) {
            const cn = text(cells[i]);
            if (i >= count + 4) {
                if (cn) throw new Error(`${row.getCell(i).address} 多填了 CN，数量为 ${count}`);
                continue;
            }
            if (!cn) throw new Error(`${row.getCell(i).address} 缺少 CN，数量为 ${count}，请从 D 列连续填写`);
            if (!orders.has(cn)) orders.set(cn, new Map());
            const order = orders.get(cn);
            if (!order.has(group)) order.set(group, { items: new Map(), count: 0, amount: zero });
            const part = order.get(group);
            part.items.set(label, (part.items.get(label) || 0) + 1);
            part.count++;
            part.amount = part.amount.plus(unit);
        }
        group.count += count;
        group.total = group.total.plus(unit.times(count));
        group.delta = group.delta.plus(adjustment.times(count));
    });
    for (const g of groups) {
        if (!g.count) throw new Error(`A${g.row} 分盒“${g.title}”没有可统计的商品，请检查调价和数量`);
    }
    const paid = payments(book.getWorksheet('paid'), warnings);
    const customers = [];
    let amount = zero, received = zero, count = 0;
    for (const cn of new Set([...orders.keys(), ...paid.keys()])) {
        const parts = orders.get(cn) || new Map();
        let total = zero, quantity = 0;
        for (const part of parts.values()) {
            part.details = Array.from(part.items, ([label, n]) => label + n + ';').join('');
            total = total.plus(part.amount);
            quantity += part.count;
        }
        const payment = paid.get(cn);
        const balance = total.minus(payment ?? 0);
        const wechat = balance.gt(0) ? cents(balance.times('1.001')) : balance;
        const summary = Array.from(parts, ([g, p]) =>
            g.title + ' · ' + Array.from(p.items, ([name, n]) => name + ' × ' + n).join('、')
        ).join('\n') || '仅有付款记录';
        customers.push({ cn, parts, summary, quantity, total, payment, balance, wechat });
        amount = amount.plus(total);
        received = received.plus(payment ?? 0);
        count += quantity;
    }
    return { groups, customers, count, amount, received, hasPaid: paid.size > 0, warnings };
}

function exportBook(result, options = {}) {
    const { groups, customers, count, amount, received, hasPaid } = result;
    const show = { details: true, groupCount: true, groupAmount: true, summary: true, count: true,
        amount: true, paid: true, balance: true, wechat: true, ...options };
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet('Sheet1', { views: [{ state: 'frozen', ySplit: 1 }] });
    const headers = ['cn'];
    const totals = new Map();
    function addColumn(title, total) {
        const index = headers.push(title);
        if (total !== undefined) totals.set(index, total);
        return index;
    }
    const groupCols = groups.map(g => ({
        details: show.details && addColumn(g.title),
        count: show.groupCount && addColumn(g.title + '总数', g.count),
        amount: show.groupAmount && addColumn(g.title + '总价', g.total)
    }));
    const summaryCol = show.summary && addColumn('商品明细汇总');
    const countCol = show.count && addColumn('总数', count);
    const priceCol = show.amount && addColumn('总价', amount);
    const paidCol = hasPaid && show.paid && addColumn('已交', received);
    const balanceCol = hasPaid && show.balance && addColumn('蓝退红补', amount.minus(received));
    const wechatCol = show.wechat && addColumn('微信参考金额',
        customers.reduce((total, c) => total.plus(c.wechat), zero));
    if (headers.length === 1) throw new Error('请至少勾选一项可用的 Excel 输出列。');
    headers.push('cn');
    if (headers.length > 16384 || customers.length + 6 > 1048576) throw new Error('超过 Excel 行列限制，请分批处理');
    const header = sheet.addRow(headers);
    const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
    const letter = col => sheet.getColumn(col).letter;
    const sum = (refs, value) => value instanceof Decimal
        ? { formula: `ROUND(SUM(${refs}),2)`, result: value.toNumber() }
        : { formula: `SUM(${refs})`, result: value };
    header.eachCell((cell, col) => {
        cell.font = { bold: true };
        cell.fill = fill('FFD7E4BC');
        sheet.getColumn(col).width = col === summaryCol ? 48 : totals.has(col) ? 14 : 22;
    });
    for (const customer of customers) {
        const row = sheet.addRow([customer.cn]);
        const n = row.number;
        const quantities = [], prices = [];
        groups.forEach((group, i) => {
            const col = groupCols[i];
            const part = customer.parts.get(group);
            if (part) {
                if (col.details) row.getCell(col.details).value = part.details;
                if (col.count) row.getCell(col.count).value = part.count;
                if (col.amount) row.getCell(col.amount).value = part.amount.toNumber();
            }
            if (col.count) quantities.push(letter(col.count) + n);
            if (col.amount) prices.push(letter(col.amount) + n);
        });
        if (summaryCol) {
            if (customer.summary.length > 32767) throw new Error(`${customer.cn} 的商品明细汇总超过 Excel 单元格长度限制，请取消勾选该列。`);
            row.getCell(summaryCol).value = customer.summary;
        }
        // 源列未导出时保留原始计算结果，避免公式引用不存在的单元格。
        if (countCol) row.getCell(countCol).value = quantities.length
            ? sum(quantities.join(','), customer.quantity) : customer.quantity;
        if (priceCol) row.getCell(priceCol).value = prices.length
            ? sum(prices.join(','), customer.total) : customer.total.toNumber();
        if (paidCol) row.getCell(paidCol).value = customer.payment?.toNumber() ?? null;

        const gross = priceCol ? letter(priceCol) + n : prices.length && `SUM(${prices.join(',')})`;
        const net = gross && paidCol && `ROUND(${gross}-${letter(paidCol)}${n},2)`;
        if (balanceCol) {
            row.getCell(balanceCol).value = net
                ? { formula: net, result: customer.balance.toNumber() } : customer.balance.toNumber();
        }
        if (wechatCol) {
            const base = balanceCol ? letter(balanceCol) + n : (hasPaid ? net : gross);
            const value = customer.wechat.toNumber();
            // 分位金额乘 1.001 最多五位小数，先消除 Excel 浮点尾差再进位。
            row.getCell(wechatCol).value = base ? {
                formula: `IF(${base}>0,ROUNDUP(ROUND(${base}*1.001,5),2),${base})`,
                result: value
            } : value;
        }
        row.getCell(headers.length).value = customer.cn;
        row.eachCell({ includeEmpty: true }, cell => {
            cell.alignment = { wrapText: true, vertical: 'top' };
            if (n % 2) cell.fill = fill('FFF1F4F4');
        });
    }
    const last = customers.length + 1;
    for (const [col, value] of totals) {
        const ref = letter(col);
        sheet.getRow(last + 2).getCell(col).value = sum(`${ref}2:${ref}${last}`, value);
        if (value instanceof Decimal) sheet.getColumn(col).numFmt = '0.00';
    }
    if (balanceCol) {
        const ref = letter(balanceCol);
        sheet.addConditionalFormatting({
            ref: `${ref}2:${ref}${last}`,
            rules: [['greaterThan', 'FFFFC7CE', 'FF9C0006'], ['lessThanOrEqual', 'FFDCE6F1', 'FF00008B']]
                .map(([operator, bg, fg]) => ({
                    type: 'cellIs', operator, formulae: [0],
                    style: { fill: { ...fill(bg), bgColor: { argb: bg } }, font: { color: { argb: fg } } }
                }))
        });
    }
    sheet.getRow(last + 4).getCell(1).value = 'Generated by GGTabulator beta version';
    sheet.getRow(last + 5).values = ['E-mail:', 'xinyi.bit@qq.com'];
    return book;
}

if (typeof module !== 'undefined') module.exports = { calculate, readBook, exportBook };
