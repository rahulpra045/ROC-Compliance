# PyInstaller recipe:  pyinstaller ROCCompliance.spec
from PyInstaller.utils.hooks import collect_all
_d, _b, _h = [], [], []
for _pkg in ('pdfplumber', 'pdfminer', 'pypdfium2'):      # PDF reading for the Import feature
    _x = collect_all(_pkg); _d += _x[0]; _b += _x[1]; _h += _x[2]
a = Analysis(['app.py'], binaries=_b,
             datas=_d + [('static', 'static'), ('app.ico', '.'), ('default_ca.json', '.'), ('update_config.json', '.'), ('holidays.json', '.')] + [('template/%s.docx' % n, 'template') for n in ('notice_director_report_template', 'directors', 'shareholders', 'dsc', 'index', 'policies', 'mrl', 'shorter_notice')],
             hiddenimports=_h + ['pdfplumber', 'importer', 'pypdf', 'docx2pdf', 'win32com', 'win32com.client', 'pythoncom', 'PIL', 'lxml', 'lxml.etree', 'webview', 'webview.platforms.edgechromium',
                            'webview.platforms.winforms', 'clr'], noarchive=False)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='ROCCompliance', icon='app.ico', console=False, upx=False)
