"""Invoice PDFs for Calc. MIT licence, see LICENSE. Reads an invoice list, writes one PDF per invoice number."""
import os, traceback
import uno, unohelper
from com.sun.star.awt.MessageBoxType import INFOBOX, ERRORBOX
from com.sun.star.beans import PropertyValue
from com.sun.star.io import IOException
from com.sun.star.task import XJobExecutor
from com.sun.star.lang import XServiceInfo
import invoice_pdf_core as core

NAME = 'org.plainsheets.InvoicePdf'
TITLE = 'Invoice PDFs'
SETTINGS = 'Invoice settings'
FOLDER = 'Invoices'
SCAN = 30           # heading row must be within the first rows

FIELDS = (('number', 'Invoice number', 'Required. Rows with the same number become one invoice.'),
          ('date', 'Invoice date', ''), ('client', 'Client', 'Required.'), ('description', 'Description', ''),
          ('quantity', 'Quantity or hours', 'Optional.'), ('price', 'Unit price', 'Optional.'),
          ('amount', 'Line amount', 'Can be left empty if you have quantity and unit price.'),
          ('due', 'Due date', 'Optional. If empty, "Days to pay" is used.'))
# key, label, default, hint
DETAILS = (('business', 'Business name', '', 'Required.'),
           ('address', 'Address', '', 'New line inside a cell: Ctrl+Enter.'),
           ('contact', 'Email, phone, website', '', ''),
           ('taxid', 'Company or tax number', '', ''),
           ('payment', 'How to pay', '', 'Bank account and so on.'),
           ('note', 'Note at the bottom', '', ''),
           ('logo', 'Logo file', '', 'Optional. A PNG or JPG in the same folder as this workbook.'),
           ('currency', 'Currency', '', 'For example EUR or $.'),
           ('decimals', 'Decimals', 2.0, ''),
           ('rate', 'Tax rate (%)', 0.0, 'One rate for the whole invoice. 0 leaves the tax lines out.'),
           ('included', 'Amounts include tax (yes/no)', 'no', ''),
           ('days', 'Days to pay', 30.0, 'Empty leaves the due date out.'))
WORDS = (('w_invoice', 'Invoice'), ('w_number', 'Invoice number'), ('w_date', 'Date'), ('w_due', 'Due date'),
         ('w_to', 'Bill to'), ('w_description', 'Description'), ('w_quantity', 'Quantity'), ('w_price', 'Unit price'),
         ('w_amount', 'Amount'), ('w_net', 'Subtotal'), ('w_tax', 'Tax'), ('w_total', 'Total'), ('w_payment', 'Payment'))
YES, NO = ('yes', 'y', 'ja', 'oui', 'sí', 'si', 'true', '1'), ('', 'no', 'n', 'nei', 'nein', 'nej', 'non', 'false', '0')


class Problem(Exception):
    """A message for the user."""


def props(**kw):
    return tuple(PropertyValue(Name=k, Value=v) for k, v in kw.items())


# ---------- reading ----------
def used_range(sheet):
    cur = sheet.createCursor()
    cur.gotoEndOfUsedArea(False)
    a = cur.getRangeAddress()
    return sheet.getCellRangeByPosition(0, 0, min(a.EndColumn, 199), min(a.EndRow, 99999))


def shown(rng, rows):
    n = rng.Columns.Count
    return [[rng.getCellByPosition(c, r).getString() for c in range(n)] for r in range(rows)]


def detect(sheet):
    """First row that looks like the headings of an invoice list -> {field: heading}."""
    rng, best = used_range(sheet), {}
    for row in shown(rng, min(SCAN, rng.Rows.Count)):
        got = core.guess([c.strip() for c in row if c.strip()])
        if 'number' in got and len(got) >= 3 and len(got) > len(best):
            best = got
    return best


def read_settings(doc):
    sheet = doc.Sheets.getByName(SETTINGS)
    rng = used_range(sheet)
    rows = shown(sheet.getCellRangeByPosition(0, 0, 5, rng.Rows.Count - 1), rng.Rows.Count)
    have = {r[0].strip().casefold(): r[1].strip() for r in reversed(rows) if r[0].strip()}
    s = {'sheet': have.get('sheet with your invoices', '')}
    for key, label, default, _ in DETAILS:
        s[key] = have.get(label.casefold(), '')
    for key, label in WORDS:
        s[key] = have.get('word for "%s"' % label.casefold(), '') or label
    s['fields'] = {f: have.get('column: %s' % label.casefold(), '') for f, label, _ in FIELDS}
    s['clients'] = {r[4].strip().casefold(): r[5].strip() for r in reversed(rows[1:]) if r[4].strip()}

    def number(key, lowest, highest, empty):
        text = s[key]
        label = next(d[1] for d in DETAILS if d[0] == key)
        if not text:
            return empty
        r = next(i for i, x in enumerate(rows) if x[0].strip().casefold() == label.casefold())
        cell = sheet.getCellByPosition(1, r)
        v = cell.Value
        if cell.Type.value == 'TEXT' or (cell.Type.value == 'FORMULA' and cell.FormulaResultType2 != 1):
            try:
                v = float(text.rstrip('% ').replace(',', '.'))
            except ValueError:
                v = None
        elif text.endswith('%'):
            v *= 100
        if v is None or cell.getError() or not lowest <= v <= highest:
            raise Problem('"%s" in the sheet "%s" must be a number from %d to %d.' % (label, SETTINGS, lowest, highest))
        return v
    s['decimals'] = int(number('decimals', 0, 4, 2))
    s['rate'] = core.dec(round(number('rate', 0, 100, 0), 6))
    d = number('days', 0, 3650, None)
    s['days'] = None if d is None else int(d)
    inc = s['included'].casefold()
    if inc not in YES + NO:
        raise Problem('"Amounts include tax" in the sheet "%s" must be yes or no.' % SETTINGS)
    s['included'] = inc in YES
    if not s['business']:
        raise Problem('Fill in your business name in the sheet "%s" first.' % SETTINGS)
    if not s['fields']['number'] or not s['fields']['client'] or not (
            s['fields']['amount'] or (s['fields']['quantity'] and s['fields']['price'])):
        raise Problem('In the sheet "%s", fill in which columns hold the invoice number, the client and the amount '
                      '(or quantity and unit price).' % SETTINGS)
    return s


def date_cell(doc, cell, v, ctx):
    """-> (day number or None, text to show, number format). A date in a cell without date format would show as 46370."""
    key, text = cell.NumberFormat, cell.getString().strip()
    if not isinstance(v, float):
        return None, text, key
    formats = doc.getNumberFormats()
    if formats.getByKey(key).Type & 2:
        return v, text, key
    if not 20000 <= v <= 80000:     # not a likely date (1954-2119): show what the cell shows
        return None, text, key
    key = formats.getStandardFormat(2, doc.CharLocale)
    f = ctx.ServiceManager.createInstanceWithContext('com.sun.star.util.NumberFormatter', ctx)
    f.attachNumberFormatsSupplier(doc)
    return v, f.convertNumberToString(key, v), key


def read_invoices(ctx, doc, s):
    if not s['sheet'] or not doc.Sheets.hasByName(s['sheet']):
        raise Problem('There is no sheet called "%s". Correct "Sheet with your invoices" in the sheet "%s".' % (s['sheet'], SETTINGS))
    sheet = doc.Sheets.getByName(s['sheet'])
    rng = used_range(sheet)
    data = rng.getDataArray()
    head, cols, missing = core.locate(shown(rng, min(SCAN, len(data))), s['fields'])
    if head is None or missing:
        raise Problem('These column headings were not found together in the first %d rows of "%s":\n\n%s\n\nCorrect them in the sheet "%s".'
                      % (SCAN, s['sheet'], '\n'.join(missing), SETTINGS))
    text_fields, lines = ('number', 'client', 'description'), []
    for r in range(head + 1, len(data)):
        ln = dict(row=r + 1)
        for f, _, _ in FIELDS:
            c = cols.get(f)
            v = '' if c is None else data[r][c]
            if f in text_fields:
                ln[f] = '' if v == '' else rng.getCellByPosition(c, r).getString().strip()
            elif f in ('date', 'due'):
                if v == '':
                    ln[f] = None
                else:
                    cell = rng.getCellByPosition(c, r)
                    ln[f] = date_cell(doc, cell, v, ctx)
            else:
                ln[f] = v.strip() if isinstance(v, str) else v
        if ln['number'] or ln['amount'] not in ('', 0.0):
            lines.append(ln)
    invoices, problems = core.group(lines, s['decimals'])
    core.unique_names(invoices)
    return invoices, problems


class Numbers:
    """Numbers written the way this workbook's language writes them."""
    def __init__(self, ctx, doc, places):
        self.f = ctx.ServiceManager.createInstanceWithContext('com.sun.star.util.NumberFormatter', ctx)
        self.f.attachNumberFormatsSupplier(doc)
        self.formats, self.loc, self.places = doc.getNumberFormats(), doc.CharLocale, places
        self.keys = {}

    def key(self, places):
        if places not in self.keys:
            code = self.formats.generateFormat(0, self.loc, True, False, places, 1)
            k = self.formats.queryKey(code, self.loc, False)
            self.keys[places] = self.formats.addNew(code, self.loc) if k == -1 else k
        return self.keys[places]

    def money(self, v):
        return self.f.convertNumberToString(self.key(self.places), float(v))

    def plain(self, v, least=0):
        t = core.rounded(core.dec(v), 4).normalize()
        return self.f.convertNumberToString(self.key(max(least, -t.as_tuple().exponent, 0)), float(v))

    def date(self, key, v):
        return self.f.convertNumberToString(key, v)


# ---------- the settings sheet ----------
def create_settings(doc, source):
    found = detect(source)
    clients = []
    if 'client' in found:
        rng = used_range(source)
        head, cols, _ = core.locate(shown(rng, min(SCAN, rng.Rows.Count)), found)
        seen = set()
        for r in rng.getDataArray()[head + 1:]:
            v = r[cols['client']]
            if isinstance(v, str) and v.strip() and v.strip().casefold() not in seen:
                seen.add(v.strip().casefold())
                clients.append(v.strip())
    given = {}
    if doc.Sheets.hasByName('Settings'):        # the Plain Sheets tracker has the name and currency already
        rng = used_range(doc.Sheets.getByName('Settings'))
        for r in shown(rng, min(SCAN, rng.Rows.Count)):
            if len(r) > 1 and r[0].strip() in ('Business name', 'Currency symbol'):
                given[r[0].strip()] = '' if r[1].strip() == 'Your Business Name' else r[1].strip()
    rows, heads = [('Invoice settings', '', '', '', 'Clients', 'Address on the invoice')], [0]

    def section(title):
        rows.append(('',) * 6)
        heads.append(len(rows))
        rows.append((title,) + ('',) * 5)
    section('Your details')
    for key, label, default, hint in DETAILS:
        v = given.get({'business': 'Business name', 'currency': 'Currency symbol'}.get(key), '') or default
        rows.append((label, v, hint, '', '', ''))
    section('Your invoice list')
    rows.append(('Sheet with your invoices', source.Name, '', '', '', ''))
    for f, label, hint in FIELDS:
        rows.append(('Column: ' + label.lower(), found.get(f, ''), hint or 'The heading, exactly as in your sheet.', '', '', ''))
    section('Words on the invoice (change them to use another language)')
    for key, label in WORDS:
        rows.append(('Word for "%s"' % label.lower(), label, '', '', '', ''))
    rows = [list(r) for r in rows]
    while len(rows) < len(clients) + 1:
        rows.append([''] * 6)
    for i, c in enumerate(clients):
        rows[i + 1][4] = c
    undo = doc.getUndoManager()
    undo.enterUndoContext(TITLE)
    try:
        doc.Sheets.insertNewByName(SETTINGS, doc.Sheets.Count)
        sheet = doc.Sheets.getByName(SETTINGS)
        sheet.getCellRangeByPosition(0, 0, 5, len(rows) - 1).setDataArray(tuple(tuple(r) for r in rows))
        for c, w in enumerate((6200, 7500, 9500, 800, 5500, 7500)):
            sheet.Columns.getByIndex(c).Width = w
        sheet.getCellRangeByPosition(0, 0, 5, len(rows) - 1).VertJustify = 1
        for c in (1, 2, 5):
            sheet.getCellRangeByPosition(c, 1, c, len(rows) - 1).IsTextWrapped = True
        for r in heads:
            sheet.getCellByPosition(0, r).CharWeight = 150.0
        sheet.getCellRangeByPosition(4, 0, 5, 0).CharWeight = 150.0
        sheet.getCellRangeByPosition(2, 1, 2, len(rows) - 1).CharColor = 0x595959
        for r, row in enumerate(rows):
            if r and r not in heads and row[0]:
                sheet.getCellByPosition(1, r).CellBackColor = 0xFFF8DC
                sheet.getCellByPosition(1, r).HoriJustify = uno.Enum('com.sun.star.table.CellHoriJustify', 'LEFT')
        sheet.getCellRangeByPosition(5, 1, 5, max(len(clients), 1) + 20).CellBackColor = 0xFFF8DC
        return sheet, found
    finally:
        undo.leaveUndoContext()


# ---------- one invoice ----------
def make_pdf(ctx, inv, s, num, path, base):
    desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    if not ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.ModuleManager', ctx).hasByName('com.sun.star.text.TextDocument'):
        raise Problem('LibreOffice Writer is needed to make the PDFs, and it is not installed.')
    doc = desktop.loadComponentFromURL('private:factory/swriter', '_blank', 0, props(Hidden=True))
    try:
        build(doc, ctx, inv, s, num, base)
        data = uno.Any('[]com.sun.star.beans.PropertyValue', props(UseTaggedPDF=True, ExportBookmarks=False))
        doc.storeToURL(uno.systemPathToFileUrl(path), props(FilterName='writer_pdf_Export', Overwrite=True, FilterData=data))
    finally:
        doc.close(True)


def build(doc, ctx, inv, s, num, base):
    LEFT, RIGHT = (uno.Enum('com.sun.star.style.ParagraphAdjust', x) for x in ('LEFT', 'RIGHT'))
    doc.DocumentProperties.Title = '%s %s' % (s['w_invoice'], inv['number'])
    doc.DocumentProperties.Author = s['business']
    std = doc.StyleFamilies.getByName('ParagraphStyles').getByName('Standard')
    std.CharFontName, std.CharHeight = 'Liberation Sans', 10.0
    std.ParaBottomMargin = std.ParaTopMargin = 0
    page = doc.StyleFamilies.getByName('PageStyles').getByName('Standard')
    page.LeftMargin = page.RightMargin = page.TopMargin = page.BottomMargin = 2000
    page.FooterIsOn = True
    page.FooterBodyDistance = 500
    text = doc.Text
    cur = text.createTextCursor()

    def para(t='', size=10.0, bold=False, before=0, adjust=LEFT, color=-1, keep=False):
        cur.gotoEnd(False)
        for k, v in (('CharHeight', size), ('CharWeight', 150.0 if bold else 100.0), ('ParaTopMargin', before),
                     ('ParaAdjust', adjust), ('CharColor', color), ('ParaKeepTogether', keep)):
            cur.setPropertyValue(k, v)
        text.insertString(cur, t.replace('\r\n', '\n'), False)
        text.insertControlCharacter(cur, 0, False)

    def cell(table, name, t, bold=False, adjust=LEFT):
        c = table.getCellByName(name)
        c.setString(t)
        k = c.createTextCursor()
        k.gotoEnd(True)
        k.ParaAdjust, k.CharWeight, k.CharHeight, k.ParaTopMargin = adjust, 150.0 if bold else 100.0, 10.0, 0

    def table(rows, cols, shares, lines=False):
        t = doc.createInstance('com.sun.star.text.TextTable')
        t.initialize(rows, cols)
        cur.gotoEnd(False)
        cur.ParaTopMargin, cur.ParaKeepTogether = 0, False
        text.insertTextContent(cur, t, False)
        at, seps = 0, t.TableColumnSeparators
        for i, sh in enumerate(shares[:-1]):
            at += sh
            seps[i].Position = int(t.TableColumnRelativeSum * at / sum(shares))
        t.TableColumnSeparators = seps
        none = uno.createUnoStruct('com.sun.star.table.BorderLine2')
        b = t.TableBorder2
        for side in ('TopLine', 'BottomLine', 'LeftLine', 'RightLine', 'HorizontalLine', 'VerticalLine'):
            setattr(b, side, none)
            setattr(b, 'Is%sValid' % side, True)
        if lines:
            line = uno.createUnoStruct('com.sun.star.table.BorderLine2')
            line.OuterLineWidth = line.LineWidth = 18
            line.Color = 0xB0B0B0
            b.HorizontalLine = b.BottomLine = line
        t.TableBorder2 = b
        return t

    if s['logo']:
        add_logo(doc, ctx, text, cur, s['logo'], base)
        text.insertControlCharacter(cur, 0, False)
    para(s['business'], 14.0, True, 300 if s['logo'] else 0)
    for k in ('address', 'contact', 'taxid'):
        if s[k]:
            para(s[k])
    para(s['w_invoice'], 22.0, True, 900)
    facts = [(s['w_number'], inv['number'])]
    if inv['date']:
        facts.append((s['w_date'], inv['date'][1]))
    if inv['due']:
        facts.append((s['w_due'], inv['due'][1]))
    elif s['days'] is not None and inv['date'] and inv['date'][0] is not None:
        facts.append((s['w_due'], num.date(inv['date'][2], inv['date'][0] + s['days'])))
    to = table(1, 2, (50, 50))
    to.TopMargin = 400
    cell(to, 'A1', '\n'.join(x for x in (s['w_to'], inv['client'], s['clients'].get(inv['client'].casefold(), '')) if x))
    cell(to, 'B1', '\n'.join('%s: %s' % f for f in facts))
    k = to.getCellByName('A1').createTextCursor()
    k.gotoStart(False)
    k.goRight(len(s['w_to']), True)
    k.CharWeight = 150.0

    lines, unit = inv['lines'], ' (%s)' % s['currency'] if s['currency'] else ''
    cols = [('description', s['w_description'], 52, LEFT)]
    if any(x['quantity'] != '' for x in lines):
        cols.append(('quantity', s['w_quantity'], 14, RIGHT))
    if any(x['price'] != '' for x in lines):
        cols.append(('price', s['w_price'], 17, RIGHT))
    cols.append(('amount', s['w_amount'] + unit, 20, RIGHT))
    t = table(len(lines) + 1, len(cols), [c[2] for c in cols], True)
    t.TopMargin, t.RepeatHeadline, t.HeaderRowCount = 800, True, 1
    show = {'description': str, 'quantity': num.plain, 'price': lambda v: num.plain(v, s['decimals']), 'amount': num.money}
    for c, (f, title, _, adjust) in enumerate(cols):
        cell(t, chr(65 + c) + '1', title, True, adjust)
        for r, x in enumerate(lines):
            cell(t, '%s%d' % (chr(65 + c), r + 2), '' if x[f] == '' else show[f](x[f]), False, adjust)
    for r in range(len(lines) + 1):
        t.Rows.getByIndex(r).IsSplitAllowed = False

    net, tax, total = core.totals([x['amount'] for x in lines], s['rate'], s['included'], s['decimals'])
    sums = []
    if s['rate']:
        sums = [(s['w_net'], net), ('%s %s%%' % (s['w_tax'], num.plain(s['rate'])), tax)]
    sums.append((s['w_total'] + unit, total))
    f = table(len(sums), 3, (45, 33, 22))
    f.TopMargin, f.Split = 300, False
    for r, (label, v) in enumerate(sums):
        last = r == len(sums) - 1
        cell(f, 'B%d' % (r + 1), label, last, RIGHT)
        cell(f, 'C%d' % (r + 1), num.money(v), last, RIGHT)
    if s['payment']:
        para(s['w_payment'], 10.0, True, 900, keep=True)
        para(s['payment'])
    if s['note']:
        para(s['note'], before=500)
    cur.gotoEnd(False)      # the last, empty paragraph must not need a page of its own
    cur.CharHeight, cur.ParaTopMargin, cur.ParaKeepTogether = 2.0, 0, False

    foot = page.FooterText
    k = foot.createTextCursor()
    k.ParaAdjust, k.CharHeight, k.CharColor = RIGHT, 8.0, 0x595959
    foot.insertString(k, '%s %s   ' % (s['w_invoice'], inv['number']), False)
    number = doc.createInstance('com.sun.star.text.TextField.PageNumber')
    number.NumberingType, number.SubType = 4, uno.Enum('com.sun.star.text.PageNumberType', 'CURRENT')
    foot.insertTextContent(k, number, False)
    foot.insertString(k, ' / ', False)
    count = doc.createInstance('com.sun.star.text.TextField.PageCount')
    count.NumberingType = 4
    foot.insertTextContent(k, count, False)


def logo_path(name, base):
    path = name if os.path.isabs(name) else os.path.join(base, name)
    if name.startswith(('\\\\', '//')) or '://' in name or not os.path.isfile(path):
        raise Problem('The logo file "%s" was not found. Put it in the same folder as the workbook, or empty "Logo file" in the sheet "%s".' % (name, SETTINGS))
    if os.path.splitext(path)[1].lower() not in ('.png', '.jpg', '.jpeg'):
        raise Problem('The logo must be a PNG or JPG file.')
    return path


def add_logo(doc, ctx, text, cur, name, base):
    provider = ctx.ServiceManager.createInstanceWithContext('com.sun.star.graphic.GraphicProvider', ctx)
    graphic = provider.queryGraphic(props(URL=uno.systemPathToFileUrl(logo_path(name, base))))
    if graphic is None or not graphic.SizePixel.Width or not graphic.SizePixel.Height:
        raise Problem('The logo file "%s" could not be read as a picture.' % name)
    w, h = graphic.SizePixel.Width, graphic.SizePixel.Height
    scale = min(6000 / w, 2200 / h)
    g = doc.createInstance('com.sun.star.text.TextGraphicObject')
    g.Graphic = graphic
    g.AnchorType = uno.Enum('com.sun.star.text.TextContentAnchorType', 'AS_CHARACTER')
    g.Width, g.Height = int(w * scale), int(h * scale)
    g.Title = doc.DocumentProperties.Author
    text.insertTextContent(cur, g, False)


# ---------- the command, without dialogs ----------
def folder(doc):
    if not doc.hasLocation() or not doc.URL.startswith('file:'):
        raise Problem('Save the workbook on this computer first. The PDFs go in a folder called "%s" next to it.' % FOLDER)
    base = os.path.dirname(uno.fileUrlToSystemPath(doc.URL))
    return base, os.path.join(base, FOLDER)


def create(ctx, doc, s, invoices, replace=False, progress=None):
    """-> (paths made, messages)"""
    base, out = folder(doc)
    if s['logo']:
        logo_path(s['logo'], base)
    os.makedirs(out, exist_ok=True)
    num, made, notes = Numbers(ctx, doc, s['decimals']), [], []
    for i, inv in enumerate(invoices):
        path = os.path.join(out, inv['file'])
        if progress:
            progress(i)
        if os.path.exists(path) and not replace:
            notes.append('%s: the PDF already exists and was kept' % inv['number'])
            continue
        try:
            make_pdf(ctx, inv, s, num, path, base)
            made.append(path)
        except IOException:
            notes.append('%s: could not be saved. Is the PDF open in another program, or the folder read-only?' % inv['number'])
    return made, notes


def listed(items):
    items = list(items)
    return '\n'.join(items[:12]) + ('\n... and %d more' % (len(items) - 12) if len(items) > 12 else '')


class PickDialog:
    def __init__(self, ctx, parent, labels, chosen, out):
        self.ctx, self.smgr, self.parent, self.chosen = ctx, ctx.ServiceManager, parent, chosen
        self.model = self.smgr.createInstanceWithContext('com.sun.star.awt.UnoControlDialogModel', ctx)
        self.model.Title, self.model.Width, self.model.Height = TITLE, 230, 190
        self.tab = 0
        self.add('FixedText', 'text', 6, 6, 218, 10, Label='~Invoices to create (hold Ctrl to choose several):')
        self.add('ListBox', 'list', 6, 18, 218, 110, MultiSelection=True, StringItemList=tuple(labels))
        self.add('CheckBox', 'replace', 6, 132, 218, 10, State=0, Label='~Replace PDFs that already exist')
        self.add('FixedText', 'where', 6, 146, 218, 20, MultiLine=True, Label='Folder: ' + out)
        self.add('Button', 'ok', 108, 171, 60, 14, Label='~Create PDFs', PushButtonType=1, DefaultButton=True)
        self.add('Button', 'cancel', 172, 171, 52, 14, Label='Cancel', PushButtonType=2)

    def add(self, kind, name, x, y, w, h, **kw):
        m = self.model.createInstance('com.sun.star.awt.UnoControl%sModel' % kind)
        m.PositionX, m.PositionY, m.Width, m.Height, m.Name, m.TabIndex = x, y, w, h, name, self.tab
        self.tab += 1
        for k, v in kw.items():
            setattr(m, k, v)
        self.model.insertByName(name, m)

    def run(self):
        dlg = self.smgr.createInstanceWithContext('com.sun.star.awt.UnoControlDialog', self.ctx)
        dlg.setModel(self.model)
        dlg.setVisible(False)
        dlg.createPeer(self.smgr.createInstanceWithContext('com.sun.star.awt.Toolkit', self.ctx), self.parent)
        dlg.getControl('list').selectItemsPos(tuple(self.chosen), True)
        size, outer = dlg.getPosSize(), self.parent.getPosSize()
        dlg.setPosSize(max(0, (outer.Width - size.Width) // 2), max(0, (outer.Height - size.Height) // 3), 0, 0, 3)
        try:
            if dlg.execute() != 1:
                return None
            return list(dlg.getControl('list').getSelectedItemsPos()), dlg.getControl('replace').State == 1
        finally:
            dlg.dispose()


def preselect(doc, s, invoices, out):
    """Several selected rows in the invoice list win. Otherwise: every invoice without a PDF."""
    sel = doc.getCurrentSelection()
    if sel is not None and sel.supportsService('com.sun.star.sheet.SheetCellRange'):
        a = sel.getRangeAddress()
        if a.EndRow > a.StartRow and doc.Sheets.getByIndex(a.Sheet).Name == s['sheet']:
            hit = [i for i, v in enumerate(invoices) if any(a.StartRow < r <= a.EndRow + 1 for r in v['rows'])]
            if hit:
                return hit
    return [i for i, v in enumerate(invoices) if not os.path.exists(os.path.join(out, v['file']))]


class Main(unohelper.Base, XJobExecutor, XServiceInfo):
    def __init__(self, ctx):
        self.ctx = ctx

    def getImplementationName(self): return NAME
    def supportsService(self, n): return n == NAME
    def getSupportedServiceNames(self): return (NAME,)

    def box(self, kind, text):
        toolkit = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.awt.Toolkit', self.ctx)
        b = toolkit.createMessageBox(self.window, kind, 1, TITLE, text)
        b.execute()
        b.dispose()

    def trigger(self, command):
        desktop = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', self.ctx)
        doc = desktop.getCurrentComponent()
        if doc is None or not doc.supportsService('com.sun.star.sheet.SpreadsheetDocument'):
            return
        self.ctl = doc.getCurrentController()
        self.window = self.ctl.getFrame().getContainerWindow()
        try:
            msg = {'create': self.create, 'settings': self.settings}[command](doc)
            if msg:
                self.box(INFOBOX, msg)
        except Problem as e:
            self.box(ERRORBOX, str(e))
        except Exception:
            self.box(ERRORBOX, 'Something went wrong, sorry. Your invoice list was not changed.\n\n'
                     + traceback.format_exc()[-700:])

    def settings(self, doc):
        if doc.Sheets.hasByName(SETTINGS):
            self.ctl.setActiveSheet(doc.Sheets.getByName(SETTINGS))
            return None
        if doc.isReadonly() or doc.isProtected():
            raise Problem('A settings sheet has to be added first, but this workbook is read-only or its sheet structure is protected.')
        sheet, found = create_settings(doc, self.ctl.getActiveSheet())
        self.ctl.setActiveSheet(sheet)
        if core.usable(found) and 'client' in found:
            more = 'Your columns were recognised. Check them under "Your invoice list".'
        else:
            more = 'Your columns were not all recognised. Fill in their headings under "Your invoice list".'
        return ('A new sheet "%s" has been added. Fill in the yellow cells, and the client addresses on the right.\n\n%s\n\n'
                'Then choose Tools > Add-Ons > %s > Create invoice PDFs.' % (SETTINGS, more, TITLE))

    def create(self, doc):
        if not doc.Sheets.hasByName(SETTINGS):
            return self.settings(doc)
        s = read_settings(doc)
        out = folder(doc)[1]
        invoices, problems = read_invoices(self.ctx, doc, s)
        left = '\n\nLeft out, please check:\n' + listed(problems) if problems else ''
        if not invoices:
            raise Problem('No complete invoices were found in "%s".%s' % (s['sheet'], left))
        num = Numbers(self.ctx, doc, s['decimals'])
        labels = []
        for v in invoices:
            total = core.totals([x['amount'] for x in v['lines']], s['rate'], s['included'], s['decimals'])[2]
            labels.append('%s  |  %s  |  %s' % (v['number'], v['client'], num.money(total)))
        got = PickDialog(self.ctx, self.window, labels, preselect(doc, s, invoices, out), out).run()
        if got is None:
            return None
        if not got[0]:
            raise Problem('No invoices were chosen.')
        chosen = [invoices[i] for i in got[0]]
        bar = self.ctl.getFrame().createStatusIndicator()
        bar.start(TITLE, len(chosen))
        try:
            made, notes = create(self.ctx, doc, s, chosen, got[1], bar.setValue)
        finally:
            bar.end()
        msg = '%d %s created in:\n%s' % (len(made), 'PDF was' if len(made) == 1 else 'PDFs were', out)
        lost = sorted({v['client'] for v in chosen if not s['clients'].get(v['client'].casefold())})
        if lost:
            msg += '\n\nNo address in "%s" for:\n%s' % (SETTINGS, listed(lost))
        if notes:
            msg += '\n\n' + listed(notes)
        return msg + left


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(Main, NAME, (NAME,))
