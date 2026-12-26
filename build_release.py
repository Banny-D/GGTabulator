"""从 docs 和排表模板构建离线单文件版，仅使用 Python 标准库。"""

import base64
import gzip
import re
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


ROOT = Path(__file__).resolve().parent
WEB = ROOT / 'docs'
DIST = ROOT / 'dist'


def encode(data):
    return base64.b64encode(data).decode('ascii')


def build_html():
    html = (WEB / 'index.html').read_text(encoding='utf-8')
    css = (WEB / 'style.css').read_text(encoding='utf-8')
    html = html.replace('<link rel="stylesheet" href="style.css">', f'<style>{css}</style>')
    for icon in ('logo.svg', 'mascot.svg'):
        html = html.replace(icon, 'data:image/svg+xml;base64,' + encode((WEB / icon).read_bytes()))

    # 两个下载入口共用一份模板。
    template = encode((ROOT / 'input.xlsx').read_bytes())
    html = html.replace(' href="../input.xlsx"', '')

    # 依照页面加载顺序合并脚本，移除指向外部调试文件的注释。
    pattern = r'<script defer src="([^"]+)"></script>'
    scripts = [(WEB / src).read_text(encoding='utf-8') for src in re.findall(pattern, html)]
    source = re.sub(r'^//# sourceMappingURL=.*$', '', '\n;\n'.join(scripts), flags=re.MULTILINE)
    bundle = encode(gzip.compress(source.encode('utf-8'), compresslevel=9, mtime=0))
    html = re.sub(pattern, '', html)

    licenses = []
    for name in ('exceljs.LICENSE', 'decimal.LICENCE.md', 'jszip.LICENSE.md'):
        license_text = (WEB / 'vendor' / name).read_text(encoding='utf-8')
        # JSZip 在 MIT 与 GPL 之间允许二选一，此处采用 MIT。
        licenses.append(name + '\n' + license_text.partition('\nGPL version 3')[0].strip())

    loader = """<script>
for (const link of document.querySelectorAll('a[download="input.xlsx"]')) {
    link.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,__TEMPLATE__';
}
(async () => {
    const bytes = Uint8Array.from(atob('__BUNDLE__'), c => c.charCodeAt(0));
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    const script = document.createElement('script');
    script.textContent = await new Response(stream).text();
    document.body.append(script);
})().catch(() => {
    document.querySelector('#message').hidden = false;
    document.querySelector('#messageText').textContent =
        '无法加载离线版，请使用新版 Chrome、Edge、Firefox 或 Safari 打开完整的 HTML 文件。';
});
</script>"""
    loader = loader.replace('__BUNDLE__', bundle).replace('__TEMPLATE__', template)
    footer = '<!--\n' + '\n\n'.join(licenses) + '\n-->\n' + loader
    return html.replace('</body>', footer + '\n</body>').encode('utf-8')


if __name__ == '__main__':
    DIST.mkdir(exist_ok=True)
    page = DIST / 'GGTabulator.html'
    archive = DIST / 'GGTabulator-offline.zip'
    content = build_html()
    page.write_bytes(content)
    with ZipFile(archive, 'w') as release:
        release.writestr(ZipInfo(page.name), content, compress_type=ZIP_DEFLATED, compresslevel=9)
    for output in (page, archive):
        print(f'{output.name}: {output.stat().st_size:,} bytes')
