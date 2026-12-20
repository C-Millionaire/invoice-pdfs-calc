"""End-to-end checks against a running LibreOffice (started by run_lo.sh). Usage: test_lo.py <pipe> <workdir>"""
import sys, os, time, glob, shutil, subprocess as sp, traceback
H = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [H + '/../ext', H + '/../ext/pythonpath']
import uno
import invoice_pdf as m
pipe, W = sys.argv[1:3]
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
for i in range(400):
    try: ctx = res.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.1)
else: sys.exit('LibreOffice did not start')
desk = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
cfg = ctx.ServiceManager.createInstanceWithContext('com.sun.star.configuration.ConfigurationProvider', ctx).createInstanceWithArguments('com.sun.star.configuration.ConfigurationAccess', m.props(nodepath='/org.openoffice.Setup/Product'))
print('LibreOffice', cfg.getByName('ooSetupVersionAboutBox'))
fails = n = 0
def ok(name, cond, info=''):
    global fails, n; n += 1
    if not cond: fails += 1
    print('ok  ' if cond else 'FAIL', name, '' if cond else info)
def raises(name, part, f):
    try: f(); ok(name, False, 'no error')
    except m.Problem as e: ok(name, part in str(e), str(e))
def pdf(p): return sp.run(['pdftotext', '-layout', p, '-'], capture_output=True, text=True).stdout
def pages(p): return int([l for l in sp.run(['pdfinfo', p], capture_output=True, text=True).stdout.splitlines() if l.startswith('Pages')][0].split()[1])
def fill(s, rows):
    for r, l in enumerate(rows):
        for c, x in enumerate(l):
            cell = s.getCellByPosition(c, r)
            if isinstance(x, (int, float)): cell.Value = x
            elif x.startswith('F:'): cell.Formula = x[2:]
            else: cell.String = x
def put(d, label, v, col=0, at=1):
    s = d.Sheets.getByName(m.SETTINGS)
    for r in range(80):
        if s.getCellByPosition(col, r).String == label:
            c = s.getCellByPosition(at, r)
            if isinstance(v, str): c.String = v
            else: c.Value = v
            return
    raise KeyError(label)
def run(d, **kw):
    s = m.read_settings(d); inv, bad = m.read_invoices(ctx, d, s); return m.create(ctx, d, s, inv, **kw) + (bad, inv)
def count():
    e, c = desk.Components.createEnumeration(), 0
    while e.hasMoreElements(): e.nextElement(); c += 1
    return c
def body():
    global fails
    try:
        # 1. our own tracker, the .xlsx sample
        t = W + '/tracker'; os.makedirs(t)
        shutil.copy(H + '/../../sheet-templates/freelancer-finance/dist/Freelancer-Finance-Tracker-SAMPLE.xlsx', t + '/My tracker.xlsx')
        d = desk.loadComponentFromURL(uno.systemPathToFileUrl(t + '/My tracker.xlsx'), '_blank', 0, ())
        src = d.Sheets.getByName('Income'); before = m.used_range(src).getDataArray()
        s, found = m.create_settings(d, src)
        ok('tracker headings recognised', found == dict(number='Invoice #', date='Date', client='Client', description='Description', amount='Amount ($)'), found)
        st = m.read_settings(d); ok('name and currency taken over', (st['business'], st['currency']) == ('Northwind Design Studio', '$'), st['business'])
        ok('clients listed once', len([k for k in range(1, 30) if s.getCellByPosition(4, k).String]) == 6)
        put(d, 'Acme Corp', '12 Main Street\nSpringfield', 4, 5); put(d, 'Address', '1 Pine Road\nPortland'); put(d, 'How to pay', 'Account 1234 5678')
        c0 = count(); made, notes, bad, inv = run(d)
        ok('one PDF per invoice', len(made) == len(inv) == len({r[3] for r in before[4:] if r[3]}) and not notes and not bad, (len(made), len(inv), notes, bad))
        x = pdf(t + '/Invoices/INV-1001 Acme Corp.pdf'); print(x)
        ok('contents', all(w in x for w in ('Northwind Design Studio', 'INV-1001', 'Acme Corp', 'Springfield', 'Website redesign - phase 1', '2,400.00', 'Account 1234 5678', 'Portland', '1 / 1')), x)
        ok('due date is 30 days later', '2026-02-04' in x or '02/04/2026' in x or '02/04/26' in x, x); ok('no tax lines at 0%', 'Subtotal' not in x)
        ok('invoice list unchanged', m.used_range(src).getDataArray() == before); ok('no hidden documents left open', count() == c0, (c0, count()))
        stamp = os.path.getmtime(made[0]); r2 = run(d); ok('existing PDFs kept', not r2[0] and len(r2[1]) == len(inv) and os.path.getmtime(made[0]) == stamp)
        time.sleep(1.1); ok('replace works', len(run(d, replace=True)[0]) == len(inv) and os.path.getmtime(made[0]) > stamp)
        d.UndoManager.undo(); d.close(True)

        # 2. quantity and price, tax, several lines, another language, logo, awkward names
        sp.run(['convert', '-size', '600x200', 'xc:navy', W + '/logo.png'], check=True)
        d = desk.loadComponentFromURL('private:factory/scalc', '_blank', 0, ()); a = d.Sheets.getByIndex(0); a.Name = 'Liste'
        d.CharLocale = uno.createUnoStruct('com.sun.star.lang.Locale', 'de', 'DE', '')
        fill(a, [['Rechnungsnummer', 'Datum', 'Kunde', 'Beschreibung', 'Menge', 'Einzelpreis', 'Fällig'],
                 [2026001, '2026-03-01', 'Bäckerei Groß & Söhne', 'Entwurf', 7.5, 80, ''], [2026001, '', '', 'Druck ★', 3, 'F:=1000/3', ''],
                 ['R/2', '1. März', 'Łódź "Test" <b>', 'Umlaute\näöü', 1, 1234.5, 'sofort'], ['R/3', '', 'X', 'bad', 'zwei', 5, ''], ['R/4', '', 'X', 'err', 'F:=1/0', 5, ''],
                 ['R/5', '', 'Kredit', 'Gutschrift', -1, 100, '']])
        m.create_settings(d, a); raises('unsaved workbook', 'Save the workbook', lambda: m.folder(d))
        d.storeToURL(uno.systemPathToFileUrl(W + '/liste.ods'), ()); d.storeAsURL(uno.systemPathToFileUrl(W + '/liste.ods'), ())
        raises('business name required', 'business name', lambda: m.read_settings(d))
        put(d, 'Business name', 'Müller Design'); put(d, 'Tax rate (%)', 19); put(d, 'Currency', 'EUR'); put(d, 'Logo file', 'logo.png')
        put(d, 'Word for "invoice"', 'Rechnung'); put(d, 'Word for "tax"', 'MwSt.'); put(d, 'Word for "total"', 'Gesamt')
        made, notes, bad, inv = run(d); print([os.path.basename(p) for p in made], notes, bad)
        x = pdf(made[0]); print(x)
        ok('whole invoice numbers have no decimals', os.path.basename(made[0]).startswith('2026001 '), made[0])
        ok('sums: 600 + 1000 + 19%', all(w in x for w in ('600,00', '1.000,00', '1.600,00', '304,00', '1.904,00')), x)
        ok('other words', all(w in x for w in ('Rechnung', 'MwSt. 19%', 'Gesamt (EUR)'))); ok('names kept', 'Bäckerei Groß & Söhne' in x)
        ok('logo drawn', len(sp.run(['pdfimages', '-list', made[0]], capture_output=True, text=True).stdout.splitlines()) > 2)
        ok('safe file name', os.path.basename(made[1]) == 'R-2 Łódź -Test- -b-.pdf', made[1]); ok('given due date shown', 'sofort' in pdf(made[1]))
        ok('doubtful invoices left out and named', len(bad) == 2 and 'R/3' in bad[0] and 'R/4' in bad[1], bad); ok('credit', '-119,00' in pdf(made[2]), pdf(made[2]))
        put(d, 'Amounts include tax (yes/no)', 'yes'); run(d, replace=True); x = pdf(made[0]); ok('tax included', '1.600,00' in x and '255,46' in x and '1.344,54' in x, x)
        put(d, 'Tax rate (%)', '7,5 %'); ok('rate typed with % sign', str(m.read_settings(d)['rate']) == '7.5', m.read_settings(d)['rate'])
        put(d, 'Tax rate (%)', 'abc'); raises('bad tax rate', 'must be a number', lambda: m.read_settings(d)); put(d, 'Tax rate (%)', 0)
        put(d, 'Logo file', 'gone.png'); raises('missing logo', 'was not found', lambda: run(d)); put(d, 'Logo file', '')
        put(d, 'Column: client', 'Nobody'); raises('missing heading named', 'Nobody', lambda: run(d)); put(d, 'Column: client', 'Kunde')
        put(d, 'Sheet with your invoices', 'Nope'); raises('missing sheet named', 'Nope', lambda: run(d)); put(d, 'Sheet with your invoices', 'Liste')

        # 3. a long invoice over several pages, and many invoices
        a.clearContents(1023); fill(a, [['Invoice #', 'Client', 'Description', 'Amount']] + [['L1', 'Long', 'Line %d with some more words to make it wrap over the width of the column, twice' % i, 10] for i in range(90)])
        for f, v in (('client', 'Client'), ('invoice number', 'Invoice #'), ('description', 'Description'), ('line amount', 'Amount'), ('quantity or hours', ''), ('unit price', ''), ('invoice date', ''), ('due date', '')): put(d, 'Column: ' + f, v)
        made, _, bad, _ = run(d); x = pdf(made[0])
        ok('long invoice', pages(made[0]) > 1 and x.count('Line ') == 90 and '900,00' in x and x.count('Description') == pages(made[0]), (pages(made[0]), x.count('Line '), x.count('Description')))
        a.clearContents(1023); fill(a, [['Invoice #', 'Client', 'Description', 'Amount']] + [['N%d' % i, 'C', 'x', i] for i in range(1, 41)])
        q = time.time(); made, *_ = run(d); print('40 invoices: %.1f s' % (time.time() - q)); ok('many', len(made) == 40)
        put(d, 'Column: invoice date', 'Date'); a.clearContents(1023); a.getCellRangeByName('A1:F99').NumberFormat = 0
        fill(a, [['Invoice #', 'Client', 'Description', 'Amount', 'Date'], ['D1', 'C', 'x', 1, 46370], ['D2', 'C', 'x', 1, 14]]); made, *_ = run(d); x = pdf(made[0])
        ok('date without date format shown as a date', '46370' not in x and '46400' not in x and '14.12.' in x and '13.01.' in x, x); ok('a number that is no date gets no due date', 'Due date' not in pdf(made[1]))
        os.chmod(W + '/Invoices', 0o555); r = run(d, replace=True); ok('folder not writable', not r[0] and 'could not be saved' in r[1][0], r[:2]); os.chmod(W + '/Invoices', 0o755)
        d.close(True)
    except Exception: traceback.print_exc(); fails += 1

body()
print(n, 'checks,', fails, 'failed'); sys.stdout.flush(); os._exit(bool(fails) or n < 33)
