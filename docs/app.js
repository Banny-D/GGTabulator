'use strict';

const $ = selector => document.querySelector(selector);
const money = value => value == null ? '—' : '¥' + value.toFixed(2);
let result, sample, checking, busy = false;

function demoBook() {
    const book = new ExcelJS.Workbook();
    book.addWorksheet('排表').addRows([
        ['吧唧', '调价', '数量', 15],
        ['小熊', 2, 4, '奶油泡芙', '奶油泡芙', '小鱼干', '柚子茶'],
        ['小兔', -2, 4, '小鱼干', '阿橘', '星野', '奶糖'],
        ['小猫', 0, 4, '柚子茶', '阿橘', '星野', '星野'],
        ['拍立得', null, null, 8.5],
        ['春日', 1, 3, '小鱼干', '奶油泡芙', '阿橘'],
        ['夏夜', -1, 3, '柚子茶', '奶糖', '奶糖']
    ]);
    book.addWorksheet('paid').addRows([
        ['cn', '已交'], ['奶油泡芙', 40], ['小鱼干', 45], ['柚子茶', 39.5],
        ['阿橘', 30], ['星野', 50], ['奶糖', 20]
    ]);
    return book;
}

function cell(row, content, className = '') {
    const header = row.parentElement.tagName === 'THEAD';
    const el = document.createElement(header ? 'th' : 'td');
    if (!header) el.dataset.label = $('thead tr').cells[row.cells.length].textContent;
    el.textContent = content;
    el.className = className;
    row.append(el);
}

// 网页与付款图共用同一组列。搜索只过滤网页中的行。
function previewColumns(hasPaid, show) {
    const columns = [{ key: 'cn', title: 'CN', value: c => c.cn }];
    if (show.summary) columns.push({ key: 'details', title: '商品明细汇总', value: c => c.summary });
    if (show.count) columns.push({ key: 'count', title: '数量', value: c => String(c.quantity) });
    if (show.amount) columns.push({ key: 'amount', title: '应收金额', value: c => money(c.total) });
    if (hasPaid && show.paid) columns.push({ key: 'paid', title: '已交金额', value: c => money(c.payment ?? zero) });
    if (hasPaid && show.balance) columns.push({
        key: 'balance', title: '退补金额',
        value: c => c.balance.isZero() ? '已结清' : (c.balance.isPositive() ? '补 ' : '退 ') + money(c.balance.abs()),
        color: c => c.balance.isZero() ? 'green' : c.balance.isPositive() ? 'red' : 'blue'
    });
    if (show.wechat) columns.push({ key: 'wechat', title: '微信参考金额', value: c => money(c.wechat) });
    return columns;
}

function renderTable() {
    $('table').classList.toggle('checking', checking);
    $('#preview').setAttribute('aria-pressed', !checking);
    $('#groups').setAttribute('aria-pressed', checking);
    $('.tools label').hidden = checking;
    $('.scroll').scrollTo(0, 0);
    const head = $('thead'), body = $('tbody');
    head.replaceChildren();
    body.replaceChildren();
    const title = head.insertRow();
    const { groups, customers, hasPaid } = result;
    if (checking) {
        ['分盒', '均价', '数量', '调价和', '分盒总价', '调价校验'].forEach(s => cell(title, s));
        for (const g of groups) {
            const row = body.insertRow();
            const balanced = g.delta.isZero();
            const note = g.empty ? (g.row === 1 ? '（空值按 0）' : '（沿用 D1）') : '';
            cell(row, g.title);
            cell(row, '¥' + g.price.toString() + note);
            cell(row, g.count);
            cell(row, g.delta.toString());
            cell(row, money(g.total));
            cell(row, balanced ? '已配平' : '未配平', balanced ? 'green' : 'red');
        }
        $('#summary').textContent = `共 ${groups.length} 个分盒，调价和按原始调价 × 数量累计。`;
        return;
    }
    const columns = previewColumns(hasPaid, selectedColumns(previewChoices));
    for (const col of columns) cell(title, col.title, col.key);
    const query = $('#searchCN').value.trim().toLowerCase();
    for (const c of customers) {
        if (!c.cn.toLowerCase().includes(query)) continue;
        const row = body.insertRow();
        for (const col of columns) {
            cell(row, col.value(c), col.color ? col.key + ' ' + col.color(c) : col.key);
        }
    }
    const shown = body.rows.length;
    $('#summary').textContent = !shown ? '没有匹配的 CN，请更换关键词。' :
        `显示 ${shown} / ${customers.length} 条记录` +
        (hasPaid ? `　应补净额 ${money(result.amount.minus(result.received))}` : '　未提供已交记录');
}

function showMessage(message, error = false) {
    $('#messageText').textContent = message;
    $('#report').hidden = !error;
    $('#message').hidden = !message;
    $('#message').classList.toggle('error', error);
}

const excelChoices = Array.from(document.querySelectorAll('#exportOptions input'));
const previewRow = $('#personalColumns').cloneNode(true);
previewRow.removeAttribute('id');
previewRow.setAttribute('aria-label', '网页预览个人汇总');
$('#previewColumns').append(previewRow);
const previewChoices = Array.from(previewRow.querySelectorAll('input'));
const columnSettings = [
    ['ggtabulator.exportColumns.v1', excelChoices],
    ['ggtabulator.previewColumns.v1', previewChoices]
];
const selectedColumns = inputs => Object.fromEntries(inputs.map(input => [input.name, input.checked]));

function toggleSettings(open) {
    $('#exportOptions').hidden = !open;
    $('#configure').setAttribute('aria-expanded', open);
}

function checkColumns() {
    const valid = excelChoices.some(input => input.checked && !input.disabled);
    $('#optionError').hidden = valid;
    $('#save').disabled = busy || !valid;
    if (!valid) toggleSettings(true);
}

function saveSettings() {
    checkColumns();
    renderTable();
    try {
        for (const [key, inputs] of columnSettings) {
            localStorage.setItem(key, JSON.stringify(selectedColumns(inputs)));
        }
        $('#storageNote').textContent = '设置已保存到此浏览器。';
    } catch {
        $('#storageNote').textContent = '浏览器禁止存储，设置仅本次有效。';
    }
}

try {
    for (const [key, inputs] of columnSettings) {
        const cached = JSON.parse(localStorage.getItem(key));
        for (const input of inputs) {
            if (typeof cached?.[input.name] === 'boolean') input.checked = cached[input.name];
        }
    }
    $('#storageNote').textContent = '此浏览器会记住勾选项，不保存表格。';
} catch {
    $('#storageNote').textContent = '无法读取本地设置，已使用默认选项。';
}

$('#configure').onclick = () => toggleSettings($('#exportOptions').hidden);
$('#exportOptions').onchange = saveSettings;
$('#defaults').onclick = () => {
    for (const input of [...excelChoices, ...previewChoices]) input.checked = input.defaultChecked;
    saveSettings();
};

function display(book, filename) {
    result = calculate(book);
    sample = !filename;
    checking = false;
    $('.meta').classList.toggle('sample', sample);
    $('#demo').hidden = !sample;
    $('#filename').textContent = filename || '导入排表后，这里将显示你的统计结果';
    $('#reset').hidden = sample;
    $('#pick span').textContent = sample ? '选择排表文件' : '更换排表文件';
    $('#save span').textContent = sample ? '导出示例' : '导出肾表';
    $('#searchCN').value = '';
    $('#peopleCount').textContent = result.customers.filter(c => c.quantity).length;
    $('#quantity').textContent = result.count;
    for (const [selector, unit] of [['#peopleCount', '人'], ['#quantity', '件']]) {
        const small = document.createElement('small');
        small.textContent = unit;
        $(selector).append(small);
    }
    $('#amount').textContent = money(result.amount);
    $('#paid').textContent = result.hasPaid ? money(result.received) : '—';
    for (const input of [...excelChoices, ...previewChoices]) {
        input.disabled = !result.hasPaid && ['paid', 'balance'].includes(input.name);
    }
    const basis = result.hasPaid ? '按应补金额' : '无已交记录，已交和退补列不可用。按总金额';
    $('#paymentNote').textContent = basis + '加 0.1% 后向上进到分，得到微信参考金额。退款和结清不加费。';
    checkColumns();
    const notes = [...result.warnings];
    for (const g of result.groups) {
        if (g.empty) notes.push(`D${g.row} 均价为空，${g.title} ${g.row === 1 ? '按 0 元计算' : '沿用首盒均价 ¥' + g.price.toString()}。`);
    }
    showMessage(notes.join('\n'));
    $('#results').hidden = false;
    renderTable();
}

function setBusy(value) {
    busy = value;
    $('#pick').disabled = $('#reset').disabled = $('#payment').disabled = busy;
    $('#save').disabled = busy || !$('#optionError').hidden;
}

async function loadFile(file) {
    if (busy || !file) return;
    setBusy(true);
    $('#results').hidden = true;
    $('#demo').hidden = true;
    $('.meta').classList.remove('sample');
    $('#filename').textContent = file.name;
    $('#reset').hidden = false;
    showMessage('正在读取排表…');
    try {
        if (!/\.xlsx$/i.test(file.name)) throw new Error('请选择 .xlsx 格式的 Excel 工作簿。');
        const book = await readBook(await file.arrayBuffer()).catch(() => {
            throw new Error('无法读取工作簿，请检查文件是否损坏或设置了密码。');
        });
        display(book, file.name);
    } catch (error) {
        result = null;
        showMessage(error.message, true);
    } finally {
        setBusy(false);
    }
}

$('#pick').onclick = () => $('#file').click();
$('#file').onchange = event => {
    loadFile(event.target.files[0]);
    event.target.value = '';
};
window.ondragover = event => {
    event.preventDefault();
    if ($('#paymentDialog').open) return;
    $('#drop').classList.add('drag');
};
window.ondragleave = event => {
    if (!event.relatedTarget) $('#drop').classList.remove('drag');
};
window.ondrop = event => {
    event.preventDefault();
    $('#drop').classList.remove('drag');
    if (!$('#paymentDialog').open) loadFile(event.dataTransfer.files[0]);
};
$('#reset').onclick = () => display(demoBook());
$('#help').onclick = () => $('#instructions').showModal();
$('#contact').onclick = $('#report').onclick = () => {
    $('#feedbackStatus').textContent = '';
    $('#feedback').showModal();
};

function prepareFeedback() {
    const description = $('#feedbackText').value.trim();
    const email = $('#email').href + '?subject=' + encodeURIComponent('GGTabulator 网页版反馈');
    const issue = 'https://github.com/Banny-D/GGTabulator/issues/new';
    const body = encodeURIComponent(description.replace(/\n/g, '\r\n'));
    // 长描述可能被邮件客户端截断，保留全文供手动复制。
    const tooLong = body.length >= 1800;
    const prefill = body && !tooLong;
    $('#writeMail').href = prefill ? email + '&body=' + body : email;
    $('#issue').href = prefill ? issue + '?body=' + body : issue;
    $('#copyText').disabled = !description;
    $('#longDescription').hidden = !tooLong;
    $('#feedbackStatus').textContent = '';
}

async function copyFeedback(value, label) {
    try {
        await navigator.clipboard.writeText(value);
        $('#feedbackStatus').textContent = label + '已复制。';
    } catch {
        $('#feedbackStatus').textContent = '浏览器未允许复制，请手动选中并复制' + label + '。';
    }
}

$('#feedbackText').oninput = prepareFeedback;
$('#copyEmail').onclick = () => copyFeedback($('#email').textContent, '邮箱');
$('#copyText').onclick = () => copyFeedback($('#feedbackText').value, '描述');
$('#writeMail').onclick = () => {
    $('#feedbackStatus').textContent = '如果没有打开邮件应用，请复制邮箱和描述，前往常用邮箱发送。';
};
prepareFeedback();

$('#searchCN').oninput = renderTable;
$('#groups').onclick = () => { checking = true; renderTable(); };
$('#preview').onclick = () => { checking = false; renderTable(); };
function download(blob, filename) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = filename;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 30000);
}

$('#save').onclick = async () => {
    if (busy || !result) return;
    setBusy(true);
    try {
        const bytes = await exportBook(result, selectedColumns(excelChoices)).xlsx.writeBuffer();
        download(new Blob([bytes], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        }), sample ? '示例肾表.xlsx' : 'output.xlsx');
    } catch (error) {
        showMessage('导出失败，' + error.message, true);
    } finally {
        setBusy(false);
    }
};

display(demoBook());
