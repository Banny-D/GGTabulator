'use strict';

// 按实际字体测量表头和各行内容，只有过长的 CN 和商品明细需要折行。
function drawPayment(canvas, data, show, { project, remarks, qr, sample, placement }) {
    const ctx = canvas.getContext('2d');
    const font = (size, bold = false) => (bold ? '700 ' : '') + size + 'px "Segoe UI","Microsoft YaHei",sans-serif';
    function wrap(value, width) {
        const lines = [];
        for (const part of value.split(/\r\n?|\n/)) {
            if (ctx.measureText(part).width <= width) {
                lines.push(part);
                continue;
            }
            let line = '';
            for (const ch of part) {
                if (ctx.measureText(line + ch).width > width) {
                    lines.push(line);
                    line = '';
                }
                line += ch;
            }
            lines.push(line);
        }
        return lines;
    }

    const columns = previewColumns(data.hasPaid, show);
    const primary = data.hasPaid ? 'balance' : 'amount';
    const margin = 11, padding = 8, lineHeight = 16, header = 27;
    const cellFont = (col, heading) => font(12, heading || col.key === 'cn' || col.key === primary);
    ctx.font = font(12, true);
    const widths = columns.map(col => Math.ceil(ctx.measureText(col.title).width) + 2 * padding);
    const limits = { cn: 132, details: 280 };
    let tableHeight = header;
    const rows = data.customers.map(c => {
        const cells = columns.map((col, j) => {
            const value = col.value(c);
            ctx.font = cellFont(col);
            const lines = limits[col.key] ? wrap(value, limits[col.key]) : [value];
            for (const line of lines) {
                widths[j] = Math.max(widths[j], Math.ceil(ctx.measureText(line).width) + 2 * padding);
            }
            return lines;
        });
        const height = Math.max(...cells.map(lines => lines.length)) * lineHeight + 7;
        tableHeight += height;
        return { cells, height, customer: c };
    });

    const tableWidth = widths.reduce((sum, w) => sum + w, 0);
    const bottom = placement === 'bottom';
    const gap = 12;
    // 收款图单独按比例缩放，避免窄表把二维码挤得太小。
    const qrSize = bottom ? Math.min(240, Math.max(180, tableWidth * 0.4)) :
        Math.min(345, Math.max(180, Math.round(tableHeight * 0.55)));
    const ratio = qr ? qrSize / Math.max(qr.naturalWidth, qr.naturalHeight) : 0;
    const qrWidth = qr ? Math.round(qr.naturalWidth * ratio) : 0;
    const qrHeight = qr ? Math.round(qr.naturalHeight * ratio) : 0;
    let infoWidth = Math.max(qrWidth, bottom ? tableWidth : 0);
    const notes = [];
    for (const [value, size, bold] of [[project, 17, true], [remarks, 14, false]]) {
        if (!value) continue;
        ctx.font = font(size, bold);
        const lines = wrap(value, Math.max(infoWidth, bottom ? 160 : 220) - 24);
        for (const line of lines) infoWidth = Math.max(infoWidth, Math.ceil(ctx.measureText(line).width) + 24);
        const step = Math.round(size * 1.4);
        notes.push({ lines, size, bold, step, height: lines.length * step + 18 });
    }
    const content = notes.reduce((h, note) => h + note.height, qrHeight);
    const blocks = notes.length + (qr ? 1 : 0);
    const infoHeight = content + Math.max(0, blocks - 1) * gap;
    const space = blocks ? gap : 0;
    const width = 2 * margin + (bottom ? Math.max(tableWidth, infoWidth) : tableWidth + space + infoWidth);
    const tableX = bottom ? (width - tableWidth) / 2 : margin;
    const infoX = bottom ? margin : margin + tableWidth + space;
    const top = margin + (sample ? 20 : 0);
    const height = top + (bottom ? tableHeight + space + infoHeight : Math.max(tableHeight, infoHeight)) + margin;
    const scale = Math.min(1.5, 32000 / height, Math.sqrt(16000000 / (width * height)));
    if (scale < 0.45) throw new Error('图片过长，请减少预览列或分批导入排表。');
    canvas.width = Math.ceil(width * scale);
    canvas.height = Math.ceil(height * scale);
    ctx.scale(scale, scale);
    ctx.textBaseline = 'middle';
    ctx.fillStyle = 'white';
    ctx.fillRect(0, 0, width, height);

    function print(lines, x, middle, width, step, color, align = 'center') {
        ctx.textAlign = align;
        ctx.fillStyle = color;
        const start = middle - (lines.length - 1) * step / 2;
        lines.forEach((line, i) => ctx.fillText(line, x, start + i * step, width));
    }
    const ink = '#1d3434', pale = '#e4f7f0';
    const colors = { green: '#107e6d', red: '#cf484d', blue: '#3877ce' };
    if (sample) {
        ctx.font = font(11.5, true);
        print(['示例数据'], tableX, margin + 6, width - 2 * margin, 0, '#996112', 'left');
    }
    let y = top;
    function drawRow(cells, height, customer) {
        let x = tableX;
        columns.forEach((col, j) => {
            const w = widths[j], left = ['cn', 'details'].includes(col.key);
            const color = !customer ? '#516764' : col.color ? colors[col.color(customer)] :
                col.key === 'details' ? '#526664' : col.key === 'cn' ? ink : '#334c4b';
            ctx.font = cellFont(col, !customer);
            print(cells[j], x + (left ? padding : w - padding), y + height / 2, w - 2 * padding, lineHeight,
                color, left ? 'left' : 'right');
            x += w;
        });
        y += height;
        ctx.fillStyle = '#dce8e4';
        ctx.fillRect(tableX, y - 1, tableWidth, 1);
    }
    ctx.fillStyle = '#f1f6f4';
    ctx.fillRect(tableX, top, tableWidth, header);
    drawRow(columns.map(col => [col.title]), header);
    for (const row of rows) drawRow(row.cells, row.height, row.customer);

    y = bottom ? top + tableHeight + space : top;
    for (const note of notes) {
        ctx.fillStyle = pale;
        ctx.fillRect(infoX, y, infoWidth, note.height);
        ctx.font = font(note.size, note.bold);
        print(note.lines, infoX + infoWidth / 2, y + note.height / 2, infoWidth - 24, note.step, ink);
        y += note.height + gap;
    }
    if (qr) ctx.drawImage(qr, infoX + (infoWidth - qrWidth) / 2, y, qrWidth, qrHeight);
}

// 以最终文件的字节数为准。先保留无损 PNG，带照片或人数较多时再压缩。
async function paymentFile(canvas) {
    const limit = 500000;
    const encode = (source, type, quality) => new Promise((resolve, reject) => {
        source.toBlob(blob => blob ? resolve(blob) : reject(new Error('生成图片失败，请减少预览列或分批导入。')), type, quality);
    });
    let file = await encode(canvas, 'image/png');
    if (file.size <= limit) return file;
    file = await encode(canvas, 'image/jpeg', 0.91);
    if (file.size <= limit) return file;
    file = await encode(canvas, 'image/jpeg', 0.79);
    const scaled = document.createElement('canvas');
    let ratio = 1;
    while (file.size > limit) {
        ratio *= Math.min(0.9, Math.sqrt(limit / file.size));
        scaled.width = Math.floor(canvas.width * ratio);
        scaled.height = Math.floor(canvas.height * ratio);
        const ctx = scaled.getContext('2d');
        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(canvas, 0, 0, scaled.width, scaled.height);
        file = await encode(scaled, 'image/jpeg', 0.82);
    }
    return file;
}

const paymentKey = 'ggtabulator.payment.v1';
const paymentDialog = $('#paymentDialog'), paymentImage = $('#paymentImage');
const qrThumb = $('#qrThumb'), remember = $('#rememberPayment');
const placement = () => $('.placement input:checked').value;
const imageStatus = $('#imageStatus'), downloadImage = $('#downloadImage');
let loadingQr = false, previewTimer, imageVersion = 0;

function clearPaymentImage() {
    clearTimeout(previewTimer);
    imageVersion++;
    if (paymentImage.src) URL.revokeObjectURL(paymentImage.src);
    paymentImage.removeAttribute('src');
    paymentImage.hidden = true;
    $('#zoomImage').hidden = true;
    downloadImage.disabled = true;
    downloadImage.onclick = null;
}

function previewPayment() {
    if (!paymentDialog.open) return;
    clearPaymentImage();
    imageStatus.textContent = loadingQr ? '正在读取收款码…' : '正在生成图片…';
    if (loadingQr) return;
    // 快速输入时只展示最后一次生成的文件，下载与预览共用同一份数据。
    const version = imageVersion;
    previewTimer = setTimeout(async () => {
        try {
            const canvas = document.createElement('canvas');
            const project = $('#project').value.trim();
            drawPayment(canvas, result, selectedColumns(previewChoices), {
                project, remarks: $('#remarks').value.trim(), qr: qrThumb.hidden ? null : qrThumb,
                sample, placement: placement()
            });
            const file = await paymentFile(canvas);
            if (version !== imageVersion) return;
            const format = file.type === 'image/png' ? 'PNG' : 'JPG';
            paymentImage.src = URL.createObjectURL(file);
            paymentImage.hidden = false;
            $('#zoomImage').hidden = false;
            downloadImage.disabled = false;
            $('#downloadImage span').textContent = '下载 ' + format;
            const name = project.replace(/[\\/:*?"<>|]/g, '_').slice(0, 64);
            const filename = (name ? name + '-' : '') + (sample ? '示例' : '') + '付款核对单.' + format.toLowerCase();
            downloadImage.onclick = () => download(file, filename);
            imageStatus.textContent = (sample ? '示例数据 · ' : '') + result.customers.length +
                ' 条记录 · ' + (qrThumb.hidden ? '未附收款码' : '已附收款码') + ' · ' + Math.ceil(file.size / 1000) + ' KB';
        } catch (error) {
            if (version === imageVersion) imageStatus.textContent = error.message;
        }
    }, 130);
}

function savePayment() {
    const status = $('#paymentStorage');
    try {
        if (remember.checked) {
            localStorage.setItem(paymentKey, JSON.stringify({
                project: $('#project').value, remarks: $('#remarks').value,
                qr: qrThumb.hidden ? '' : qrThumb.src, placement: placement()
            }));
            status.textContent = '已在本机保存。取消勾选会清除付款图片设置。';
        } else {
            localStorage.removeItem(paymentKey);
            status.textContent = '仅本次使用，不保存到浏览器。';
        }
    } catch {
        remember.checked = false;
        status.textContent = '无法写入缓存，仅本次有效。';
        try {
            localStorage.removeItem(paymentKey);
        } catch {
            status.textContent += '如需清除旧缓存，请清理站点数据。';
        }
    }
}

function updatePayment() {
    if (remember.checked) savePayment();
    previewPayment();
}

async function loadQr(source, cached = false) {
    loadingQr = $('#pickQr').disabled = $('#removeQr').disabled = true;
    $('#qrError').textContent = '';
    previewPayment();
    try {
        if (cached) {
            if (!source.startsWith('data:image/png;base64,')) throw new Error('收款码缓存格式错误，请重新选择图片。');
            qrThumb.src = source;
        } else {
            if (!['image/png', 'image/jpeg', 'image/webp'].includes(source.type)) throw new Error('请选择 PNG、JPG 或 WebP 图片。');
            if (source.size > 10 * 1024 * 1024) throw new Error('图片超过 10 MB，请裁剪后重试。');
            const bitmap = await createImageBitmap(source);
            const scaled = document.createElement('canvas');
            const ratio = Math.min(1, 960 / Math.max(bitmap.width, bitmap.height));
            scaled.width = Math.max(1, Math.round(bitmap.width * ratio));
            scaled.height = Math.max(1, Math.round(bitmap.height * ratio));
            scaled.getContext('2d').drawImage(bitmap, 0, 0, scaled.width, scaled.height);
            bitmap.close();
            qrThumb.src = scaled.toDataURL();
        }
        await qrThumb.decode();
    } catch (error) {
        qrThumb.removeAttribute('src');
        $('#qrError').textContent = (error.name === 'Error' ? error.message : '无法读取图片，请重新选择。') + '当前未附收款码。';
    } finally {
        loadingQr = $('#pickQr').disabled = $('#removeQr').disabled = false;
        showQr(!cached || !qrThumb.hasAttribute('src'));
    }
}

function showQr(changed) {
    qrThumb.hidden = $('#removeQr').hidden = !qrThumb.hasAttribute('src');
    $('#pickQr span').textContent = qrThumb.hidden ? '添加收款码' : '更换收款码';
    if (changed) updatePayment();
    else previewPayment();
}

try {
    const cached = JSON.parse(localStorage.getItem(paymentKey));
    if (cached) {
        remember.checked = true;
        $('#project').value = cached.project || '';
        $('#remarks').value = cached.remarks || '';
        if (cached.placement === 'bottom') $('.placement input[value="bottom"]').checked = true;
        $('#paymentStorage').textContent = '已从本机恢复，请核对本次收款信息。取消勾选可清除缓存。';
        if (cached.qr) loadQr(cached.qr, true);
    }
} catch {
    $('#paymentStorage').textContent = '无法读取本地缓存，仍可生成图片。';
}

$('#payment').onclick = () => {
    paymentDialog.showModal();
    paymentImage.classList.remove('original');
    $('#zoomImage').textContent = '查看原图';
    $('.image-preview').scrollTo(0, 0);
    previewPayment();
};
$('#zoomImage').onclick = () => {
    const original = paymentImage.classList.toggle('original');
    $('#zoomImage').textContent = original ? '适应宽度' : '查看原图';
};
paymentDialog.onclose = clearPaymentImage;
$('#project').oninput = $('#remarks').oninput = updatePayment;
$('.placement').onchange = updatePayment;
remember.onchange = savePayment;
$('#pickQr').onclick = () => $('#qrFile').click();
$('#qrFile').onchange = event => {
    const file = event.target.files[0];
    event.target.value = '';
    if (file) loadQr(file);
};
$('#removeQr').onclick = () => {
    qrThumb.removeAttribute('src');
    $('#qrError').textContent = '';
    showQr(true);
};
