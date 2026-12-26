"""从 docs 和排表模板构建离线单文件版，仅使用 Python 标准库。"""

import base64
import gzip
import hashlib
import re
from pathlib import Path


ROOT = Path(__file__).resolve().parent
WEB = ROOT / 'docs'
DIST = ROOT / 'dist'


def encode(data):
    return base64.b64encode(data).decode('ascii')


def bundle_scripts(paths):
    scripts = {path: (WEB / path).read_text(encoding='utf-8') for path in paths}
    excel = 'vendor/exceljs.min.js'
    jszip = 'vendor/jszip.min.js'
    # ExcelJS 4.4.0 内置 JSZip 3.10.1。仅对已验证的发行文件复用该模块，
    # 任一依赖更新后自动退回独立加载，避免假设新版本的打包结构。
    verified = {
        excel: '7e49da68588e250dbb8bba190d2caa8ab3787cc0284bda1d8b2f805c4df742c9',
        jszip: 'acc7e41455a80765b5fd9c7ee1b8078a6d160bbbca455aeae854de65c947d59e',
    }
    if all(path in scripts and hashlib.sha256(scripts[path].encode()).hexdigest() == digest
           for path, digest in verified.items()):
        scripts[excel] = scripts[excel].replace('e("jszip")', '(globalThis.JSZip=e("jszip"))')
        del scripts[jszip]
    return re.sub(r'^//# sourceMappingURL=.*$', '', '\n;\n'.join(scripts.values()), flags=re.MULTILINE)


def build_html():
    html = (WEB / 'index.html').read_text(encoding='utf-8')
    css = (WEB / 'style.css').read_text(encoding='utf-8')
    pattern = r'<script defer src="([^"]+)"></script>'
    source = bundle_scripts(re.findall(pattern, html))
    html = re.sub(pattern, '', html)
    html = html.replace('<link rel="stylesheet" href="style.css">', '<style></style>')
    for icon in ('logo.svg', 'mascot.svg'):
        html = html.replace(icon, 'data:image/svg+xml;base64,' + encode((WEB / icon).read_bytes()))

    # 保留原页面头部，将静态正文、样式和脚本一起压缩。
    head, body = html.split('<body>')
    body = body.split('</body>')[0].replace(' href="../input.xlsx"', '')
    payload = '\0'.join((css, body, source)).encode('utf-8')
    packed = gzip.compress(payload, compresslevel=9, mtime=0)
    # Base85 每 4 字节只用 5 个字符。将 < 换成 .，避免触发 HTML 解析。
    bundle = base64.b85encode(packed, pad=True).decode('ascii').replace('<', '.')
    template = encode((ROOT / 'input.xlsx').read_bytes())

    licenses = []
    for name in ('exceljs.LICENSE', 'decimal.LICENCE.md', 'jszip.LICENSE.md'):
        license_text = (WEB / 'vendor' / name).read_text(encoding='utf-8')
        # JSZip 在 MIT 与 GPL 之间允许二选一，此处采用 MIT。
        licenses.append(name + '\n' + license_text.partition('\nGPL version 3')[0].strip())

    loader = """<body><script>
(async () => {
    const data = '__BUNDLE__';
    const alphabet = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz!#$%&()*+-;.=>?@^_`{|}~';
    const bytes = new DataView(new ArrayBuffer(data.length / 5 * 4));
    for (let i = 0; i < data.length; i += 5) {
        let word = 0;
        for (let j = 0; j < 5; j++) word = word * 85 + alphabet.indexOf(data[i + j]);
        bytes.setUint32(i / 5 * 4, word);
    }
    const stream = new Blob([bytes]).slice(0, __SIZE__).stream().pipeThrough(new DecompressionStream('gzip'));
    const [css, body, source] = (await new Response(stream).text()).split('\\0');
    document.querySelector('style').textContent = css;
    document.body.innerHTML = body;
    for (const link of document.querySelectorAll('a[download="input.xlsx"]')) {
        link.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,__TEMPLATE__';
    }
    const script = document.createElement('script');
    script.textContent = source;
    document.body.append(script);
})().catch(() => {
    document.body.textContent =
        '无法加载离线版，请使用新版 Chrome、Edge、Firefox 或 Safari 打开完整的 HTML 文件。';
});
</script></body></html>"""
    loader = loader.replace('__SIZE__', str(len(packed))).replace('__TEMPLATE__', template).replace('__BUNDLE__', bundle)
    return (head + '<!--\n' + '\n\n'.join(licenses) + '\n-->\n' + loader).encode('utf-8')


if __name__ == '__main__':
    DIST.mkdir(exist_ok=True)
    page = DIST / 'GGTabulator.html'
    size = page.write_bytes(build_html())
    print(f'{page.name}: {size:,} bytes')
