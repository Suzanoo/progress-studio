import sys
from progress_studio.entrypoints import desktop_main


def proof(fixtures):
    from pathlib import Path
    from tempfile import TemporaryDirectory
    from shutil import copyfile
    from io import BytesIO
    from zipfile import ZipFile
    import hashlib
    from docx import Document
    from openpyxl import load_workbook
    from progress_studio.app.desktop import DesktopRunner, DesktopRunOptions
    from progress_studio.presentation.gui.app import ProgressStudioDesktopApp

    app = ProgressStudioDesktopApp()
    try:
        app.update_idletasks()
        assert app.tk.call('tk', 'windowingsystem') == 'aqua'
        assert '2.4.0' in app.title()
    finally:
        app.destroy()
    Document().save(BytesIO())
    with TemporaryDirectory() as folder:
        for name in ('p6_n8.xml', 'msp_n8.xml'):
            xml = Path(folder) / ('งาน ' + name)
            copyfile(Path(fixtures) / name, xml)
            digest = hashlib.sha256(xml.read_bytes()).digest()
            result = DesktopRunner().run(DesktopRunOptions(xml, '5'))
            with ZipFile(result.output_workbook) as archive:
                assert archive.testzip() is None
                assert sum(n.startswith('xl/charts/chart') and n.endswith('.xml') for n in archive.namelist()) == 4
            book = load_workbook(result.output_workbook, read_only=True)
            try:
                assert {'main', 'main_monthly', 'Weekly Compact', 'Dashboard'} <= set(book.sheetnames)
            finally:
                book.close()
            assert hashlib.sha256(xml.read_bytes()).digest() == digest


if __name__ == '__main__':
    if len(sys.argv) == 3 and sys.argv[1] == '--rel2-proof':
        proof(sys.argv[2])
    else:
        raise SystemExit(desktop_main())
