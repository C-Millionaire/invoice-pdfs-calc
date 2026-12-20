"""Example invoice (made-up data) for the listing. Usage: make_demo.py  (starts its own headless LibreOffice)"""
import os, sys, time, subprocess as sp, tempfile
H = os.path.dirname(os.path.abspath(__file__)); sys.path[:0] = [H + '/../ext', H + '/../ext/pythonpath']
import uno, invoice_pdf as m
T = tempfile.mkdtemp(); pipe = 'demo%d' % os.getpid()
P = sp.Popen(['soffice', '-env:UserInstallation=file://' + T + '/prof', '--headless', '--norestore', '--nologo', '--accept=pipe,name=%s;urp;' % pipe], stdout=sp.DEVNULL, stderr=sp.DEVNULL)
l = uno.getComponentContext(); r = l.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', l)
for _ in range(400):
    try: ctx = r.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.1)
desk = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
d = desk.loadComponentFromURL('private:factory/scalc', '_blank', 0, m.props(Hidden=True)); a = d.Sheets.getByIndex(0); a.Name = 'Invoices'
for i, row in enumerate((('Invoice #', 'Date', 'Client', 'Description', 'Hours', 'Rate'), ('2026-014', '', 'Aker Bakery', 'Website: home page and menu', 12.0, 65.0), ('2026-014', '', '', 'Photo editing', 3.5, 65.0), ('2026-014', '', '', 'Printed price cards, set of 40', 1.0, 48.0))):
    for c, v in enumerate(row): x = a.getCellByPosition(c, i); (setattr(x, 'Value', v) if isinstance(v, float) else setattr(x, 'String', v))
a.getCellByPosition(1, 1).Formula = '2026-12-14'
s, _ = m.create_settings(d, a)
for k in range(60):
    c = s.getCellByPosition(1, k); n = s.getCellByPosition(0, k).String
    v = {'Business name': 'Lindgren Studio', 'Address': '8 Harbour Street\nExampletown', 'Email, phone, website': 'hello@studio.example', 'How to pay': 'Account 0000 00 00000, marked with the invoice number', 'Note at the bottom': 'Thank you for your business!', 'Logo file': 'logo.png', 'Currency': 'EUR'}.get(n)
    if v: c.String = v
    if n == 'Tax rate (%)': c.Value = 20
    if n == 'Days to pay': c.Value = 14
s.getCellByPosition(5, 1).String = '3 Mill Lane\nExampletown'
sp.run(['convert', '-size', '560x180', 'xc:white', '-fill', '#1f6f5c', '-draw', 'circle 90,90 90,10', '-fill', 'white', '-draw', 'polygon 60,130 60,50 120,130', T + '/logo.png'], check=True)
d.storeAsURL(uno.systemPathToFileUrl(T + '/demo.ods'), ())
q = m.read_settings(d); inv, bad = m.read_invoices(ctx, d, q); made, notes = m.create(ctx, d, q, inv); assert len(made) == 1 and not bad and not notes, (bad, notes)
sp.run(['pdftoppm', '-r', '110', '-png', '-singlefile', made[0], T + '/p'], check=True)
sp.run(['convert', T + '/p.png', '-gravity', 'North', '-crop', 'x860+0+0', '+repage', '-bordercolor', '#bbbbbb', '-border', '1', H + '/1-invoice.png'], check=True)
d.close(True)
try: desk.terminate()
except Exception: pass
P.wait(20)
