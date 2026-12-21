"""Pruebas de abrir, autoguardar y guardar en el mismo .docx. Requiere Chrome o Edge y python-docx."""
import base64
import html
import io
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import docx
from docx.oxml import parse_xml
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
# Cuadro de texto: el editor no lo muestra, pero debe seguir en el archivo.
BOX = f'''<w:r {W} xmlns:v="urn:schemas-microsoft-com:vml"><w:pict><v:shape id="c1" style="width:90pt;height:30pt">
<v:textbox><w:txbxContent><w:p><w:r><w:t>Texto del cuadro</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>'''


def fixture(protected=False, sections=False):
    doc = docx.Document()
    doc.core_properties.title = 'Obra'
    doc.add_heading('Informe de obra', 1)
    paragraph = doc.add_paragraph('Avance semanal')
    paragraph.paragraph_format.tab_stops.add_tab_stop(Pt(200))
    doc.add_paragraph('Con cuadro')._p.append(parse_xml(BOX))
    table = doc.add_table(2, 2, style='Light Grid Accent 1')
    table.cell(0, 0).text = 'Partida'
    table.cell(1, 1).text = '0012'
    doc.sections[0].header.paragraphs[0].text = 'Expediente'
    if protected:
        doc.settings.element.insert(0, parse_xml(f'<w:documentProtection {W} w:edit="readOnly" w:enforcement="1"/>'))
    if sections:
        doc.add_section()
        doc.add_paragraph('Segunda sección')
    out = io.BytesIO()
    doc.save(out)
    return base64.b64encode(out.getvalue()).decode('ascii')


def check_docx(data, first):
    """El archivo se abre con otra biblioteca, tiene la edición y conserva lo demás."""
    binary = base64.b64decode(data)
    doc = docx.Document(io.BytesIO(binary))
    assert doc.paragraphs[0].text == first, doc.paragraphs[0].text
    assert doc.paragraphs[0].style.name == 'Heading 1'
    assert len(doc.paragraphs[1].paragraph_format.tab_stops) == 1
    assert doc.tables[0].style.name == 'Light Grid Accent 1'
    assert doc.tables[0].cell(1, 1).text == '0012'
    assert doc.sections[0].header.paragraphs[0].text == 'Expediente'
    with zipfile.ZipFile(io.BytesIO(binary)) as package:
        assert package.testzip() is None
        assert 'Texto del cuadro' in package.read('word/document.xml').decode('utf8')
    print('Mismo .docx verificado con python-docx:', first)


def browsers():
    if os.environ.get('PT_BROWSER'):
        return [os.environ['PT_BROWSER']]
    candidates = [shutil.which(name) for name in ('google-chrome', 'chromium', 'microsoft-edge')]
    for base in (r'C:\Program Files', r'C:\Program Files (x86)'):
        candidates += [base + r'\Google\Chrome\Application\chrome.exe', base + r'\Microsoft\Edge\Application\msedge.exe']
    found = [p for p in candidates if p and Path(p).is_file()]
    if not found:
        raise RuntimeError('Indica la ruta del navegador en PT_BROWSER.')
    return found


# Puente de Android simulado: no sustituye una prueba en el teléfono.
ANDROID = '''if (new URLSearchParams(location.search).get('step') === '4') {
  window.exported = { chunks: [] };
  window.AndroidText = {
    beginExport: () => true, appendExport: c => !!exported.chunks.push(c), abortExport() {},
    finishExport(name) { exported.name = name; setTimeout(() => PT.android.exportResult('saved')); return true; },
  };
}'''


def run(browser, folder):
    for directory in ['js', 'css']:
        shutil.copytree(ROOT / directory, folder / directory)
    shutil.copyfile(ROOT / 'tests/browser.js', folder / 'browser.js')
    shutil.copyfile(ROOT / 'android/web/android-native.js', folder / 'js/android-native.js')
    page = (ROOT / 'index.html').read_text(encoding='utf8')
    data = f'<script>window.fixture="{fixture()}";window.protectedFile="{fixture(True)}";window.sections="{fixture(sections=True)}"</script>'
    target = folder / 'index.html'
    target.write_text(page.replace('</head>', '<script>' + ANDROID + '</script></head>').replace(
        '</body>', '<script src="js/android-native.js"></script>' + data + '<script src="browser.js"></script></body>'), encoding='utf8')

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            path = self.path.split('?')[0].lstrip('/')
            if path == 'incoming-document':  # Android sin archivo pendiente
                self.send_response(204)
                self.end_headers()
                return
            if path in ('index.html', 'browser.js') or path.startswith(('js/', 'css/')):
                file = (folder / path).resolve()
                if file.is_relative_to(folder) and file.is_file() and file.suffix in ('.html', '.css', '.js'):
                    body = file.read_bytes()
                    self.send_response(200)
                    self.send_header('Content-Type', {'.js': 'text/javascript', '.css': 'text/css', '.html': 'text/html'}[file.suffix])
                    self.send_header('Content-Length', str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return
            self.send_error(404)

        def log_message(self, *args):
            pass

    with ThreadingHTTPServer(('127.0.0.1', 0), Handler) as server:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            run_steps(browser, folder, target, server.server_port)
        finally:
            server.shutdown()


def run_steps(browser, folder, target, port):
    for step in range(5):
        url = target.as_uri() if step == 0 else f'http://127.0.0.1:{port}/index.html?step={step}'
        args = [browser, '--headless', '--disable-background-networking', '--no-first-run',
                '--no-default-browser-check', '--disable-extensions', '--disable-gpu',
                '--edge-skip-compat-layer-relaunch',  # sin ella Edge se relanza y se pierde la salida
                '--user-data-dir=' + str(folder / 'profile'), '--window-size=1366,820',
                '--virtual-time-budget=2000000', '--dump-dom', url]
        if sys.platform == 'linux' and os.geteuid() == 0:
            args.insert(1, '--no-sandbox')
        proc = subprocess.run(args, capture_output=True, timeout=60)
        page = proc.stdout.decode('utf8', 'replace')
        match = re.search(r'<pre id="results">(.*?)</pre>', page, re.S)
        if not match:
            print(re.findall(r'<output>(.*?)</output>', page))
            raise RuntimeError('No hubo resultados del navegador. ' + proc.stderr.decode('utf8', 'replace')[:1000])
        result = json.loads(html.unescape(match.group(1)))
        print('Paso', step + 1, '·', ', '.join(result['checks']), flush=True)
        if 'error' in result:
            raise RuntimeError(result['error'])
        assert result['step'] == step
        for data, first in result['files']:
            check_docx(data, first)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf8')
    for browser in browsers():
        print('===', Path(browser).stem, '===', flush=True)
        # Edge puede tardar en soltar su perfil temporal; eso no afecta al resultado.
        with tempfile.TemporaryDirectory(prefix='texto-pruebas-', ignore_cleanup_errors=True) as work:
            run(browser, Path(work).resolve())
