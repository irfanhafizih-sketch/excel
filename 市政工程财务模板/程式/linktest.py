"""Real two-file link test in LibreOffice (UNO): open the report book on its own, let it pull the entry
book through the external link ('[1]...' references), recalculate, and read cells back."""
import os
import socket
import subprocess
import sys
import tempfile
import time
import uno
from com.sun.star.beans import PropertyValue


def _pv(name, value):
    p = PropertyValue(); p.Name = name; p.Value = value
    return p


class Office:
    def __init__(self, trusted=()):
        self.profile = tempfile.mkdtemp(prefix='lo_link_')
        # same as a user setting Tools > Options > Calc > General > "Update links when opening: Always"
        # and trusting the folder the two books live in
        os.makedirs(os.path.join(self.profile, 'user'), exist_ok=True)
        urls = ''.join(f'<it>{uno.systemPathToFileUrl(os.path.abspath(t))}</it>' for t in trusted)
        with open(os.path.join(self.profile, 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as f:
            f.write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
                    'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
                    '<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>\n'
                    '<item oor:path="/org.openoffice.Office.Calc/Formula/Calculation"><prop oor:name="UseThreadedCalculationForFormulaGroups" oor:op="fuse"><value>false</value></prop></item>\n'
                    '<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="UseOpenCL" oor:op="fuse"><value>false</value></prop></item>\n'
                    '<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>0</value></prop></item>\n'
                    f'<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="SecureURL" oor:op="fuse"><value>{urls}</value></prop></item>\n'
                    '</oor:items>\n')
        s = socket.socket(); s.bind(('127.0.0.1', 0)); self.port = s.getsockname()[1]; s.close()
        env = dict(os.environ, SAL_USE_VCLPLUGIN='svp')
        self.proc = subprocess.Popen(['soffice', f'-env:UserInstallation=file://{self.profile}', '--headless', '--invisible',
                                      '--nologo', '--norestore', '--nodefault', '--nolockcheck',
                                      f'--accept=socket,host=127.0.0.1,port={self.port};urp;'],
                                     env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        for _ in range(120):
            try:
                self.ctx = resolver.resolve(f'uno:socket,host=127.0.0.1,port={self.port};urp;StarOffice.ComponentContext')
                break
            except Exception:
                time.sleep(0.5)
        else:
            raise RuntimeError('soffice did not start')
        self.desktop = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', self.ctx)

    def open(self, path, update=True):
        folder, name = os.path.split(os.path.abspath(path))
        for f in os.listdir(folder):            # stale lock files make a headless load return None
            if f.startswith('.~lock.'):
                os.remove(os.path.join(folder, f))
        url = uno.systemPathToFileUrl(os.path.abspath(path))
        props = (_pv('Hidden', True), _pv('UpdateDocMode', 3 if update else 0))   # 3 = FULL_UPDATE, 0 = NO_UPDATE
        return self.desktop.loadComponentFromURL(url, '_blank', 0, props)

    def close(self):
        try:
            self.desktop.terminate()
        except Exception:
            pass
        self.proc.terminate()
        try:
            self.proc.wait(20)
        except subprocess.TimeoutExpired:
            self.proc.kill()


def cell(doc, sheet, ref):
    c = doc.Sheets.getByName(sheet).getCellRangeByName(ref)
    t = c.Type.value    # EMPTY / VALUE / TEXT / FORMULA
    if c.getError():
        return f'#ERR{c.getError()}'
    if t == 'FORMULA':
        return c.String if c.FormulaResultType2 == 2 else c.Value    # FormulaResult.STRING = 2
    return c.String if t == 'TEXT' else (c.Value if t == 'VALUE' else None)


def refresh(office, doc):
    """re-read every external reference from the file on disk, then recalculate."""
    if hasattr(doc, 'updateLinks'):
        doc.updateLinks()
    disp = office.ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.DispatchHelper', office.ctx)
    disp.executeDispatch(doc.CurrentController.Frame, '.uno:UpdateAllLinks', '', 0, ())
    doc.calculateAll()


def links(doc):
    try:
        el = doc.ExternalDocLinks
        return [n for n in el.ElementNames]
    except Exception as e:
        return f'n/a ({e})'


if __name__ == '__main__':
    report = sys.argv[1]
    args = sys.argv[2:]
    entry = None
    if args and args[0] == '--entry':
        entry, args = args[1], args[2:]
    refs = [a.split('!') for a in args]
    o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
    e = None
    try:
        t0 = time.time()
        if entry:
            e = o.open(entry)
            print('entry opened', round(time.time() - t0, 1), 's')
        d = None
        d = o.open(report)
        if d is None:
            raise RuntimeError('LibreOffice could not open ' + report)
        print('opened', round(time.time() - t0, 1), 's')
        print('external links:', links(d))
        for sh, ref in refs:
            print('  as loaded   ', f'{sh}!{ref} =', cell(d, sh, ref))
        t1 = time.time()
        d.calculateAll()
        print('calculateAll took', round(time.time() - t1, 1), 's')
        for sh, ref in refs:
            print('  calculateAll', f'{sh}!{ref} =', cell(d, sh, ref))
        refresh(o, d)
        print('refreshed', round(time.time() - t0, 1), 's')
        for sh, ref in refs:
            print('  updated     ', f'{sh}!{ref} =', cell(d, sh, ref))
    finally:
        for doc in (d, e):
            try:
                doc.close(True)
            except Exception:
                pass
        o.close()
