"""Logic without LibreOffice: headings, grouping, sums and file names."""
import re
from decimal import Decimal, ROUND_HALF_UP

# Field -> headings recognised on the first run (compared without case, punctuation and brackets)
HEADINGS = {
    'number': ('invoice #', 'invoice no', 'invoice number', 'invoice', 'inv no', 'number', 'rechnungsnummer', 'rechnung nr',
               'rechnungsnr', 'numéro de facture', 'n° facture', 'facture', 'número de factura', 'factura', 'numero fattura',
               'fattura', 'fakturanummer', 'fakturanr', 'faktura', 'factuurnummer'),
    'date': ('invoice date', 'date', 'issued', 'issue date', 'rechnungsdatum', 'datum', 'date de facture', 'fecha', 'data',
             'fakturadato', 'fakturadatum', 'dato', 'factuurdatum'),
    'client': ('client', 'customer', 'client name', 'customer name', 'bill to', 'kunde', 'kund', 'cliente', 'klant'),
    'description': ('description', 'item', 'service', 'project', 'details', 'beschreibung', 'leistung', 'désignation',
                    'descripción', 'descrizione', 'beskrivelse', 'beskrivning', 'omschrijving'),
    'quantity': ('quantity', 'qty', 'hours', 'menge', 'stunden', 'quantité', 'cantidad', 'quantità', 'antall', 'antal',
                 'timer', 'aantal'),
    'price': ('unit price', 'price', 'rate', 'hourly rate', 'einzelpreis', 'preis', 'prix unitaire', 'precio', 'prezzo',
              'pris', 'prijs'),
    'amount': ('amount', 'line total', 'total', 'net amount', 'betrag', 'montant', 'importe', 'importo', 'beløp', 'belopp',
               'beløb', 'bedrag'),
    'due': ('due date', 'due', 'payment due', 'fällig', 'fälligkeitsdatum', 'échéance', 'vencimiento', 'scadenza',
            'forfallsdato', 'förfallodatum', 'vervaldatum'),
}


def plain(text):
    text = re.sub(r'\([^)]*\)|\[[^\]]*\]', ' ', text.casefold())
    return ' '.join(re.sub(r'[^\w#°]+', ' ', text).split())


def guess(headings):
    """Headings of one row -> {field: heading}. The earliest synonym in the list wins."""
    have = {}
    for h in headings:
        have.setdefault(plain(h), h)
    found = {}
    for field, names in HEADINGS.items():
        for n in names:
            h = have.get(plain(n))
            if h and h not in found.values():
                found[field] = h
                break
    return found


def usable(fields):
    return 'number' in fields and ('amount' in fields or ('quantity' in fields and 'price' in fields))


def locate(rows, wanted):
    """Find the heading row. wanted: {field: exact heading}. -> (row index, {field: column}, [headings not found])."""
    wanted = {f: h.strip() for f, h in wanted.items() if h.strip()}
    best = None
    for r, row in enumerate(rows):
        low = [c.strip().casefold() for c in row]
        cols = {f: low.index(h.casefold()) for f, h in wanted.items() if h.casefold() in low}
        if 'number' in cols and (best is None or len(cols) > len(best[1])):
            best = r, cols
    if best is None:
        return None, {}, list(wanted.values())
    return best[0], best[1], [h for f, h in wanted.items() if f not in best[1]]


def dec(value):
    return Decimal(repr(float(value)))


def rounded(value, places):
    return value.quantize(Decimal(1).scaleb(-places), ROUND_HALF_UP)


def totals(amounts, rate, included, places):
    """-> (net, tax, total). Amounts are already rounded."""
    s = sum(amounts, Decimal(0))
    if included:
        tax = rounded(s * rate / (100 + rate), places)
        return s - tax, tax, s
    tax = rounded(s * rate / 100, places)
    return s, tax, s + tax


def group(lines, places):
    """lines: dicts with number, client, date, due (value, shown text), description, quantity, price, amount, row.
    -> (invoices in sheet order, problems). An invoice with any doubtful line is left out, never half made."""
    invoices, bad, order = {}, {}, []
    for ln in lines:
        no = ln['number']
        if not no:
            if ln['amount'] not in ('', 0.0) and (ln['client'] or ln['description']):
                bad.setdefault('Row %d' % ln['row'], 'has no invoice number')
            continue
        inv = invoices.get(no)
        if inv is None:
            inv = invoices[no] = dict(number=no, client='', date=None, due=None, lines=[], rows=[])
            order.append(no)
        inv['rows'].append(ln['row'])
        if ln['client']:
            if inv['client'] and inv['client'] != ln['client']:
                bad.setdefault(no, 'is used for two clients (%s and %s)' % (inv['client'], ln['client']))
            inv['client'] = inv['client'] or ln['client']
        for k, what in (('date', 'dates'), ('due', 'due dates')):
            v = ln[k]
            if v and v[1]:
                if inv[k] and inv[k][1] != v[1]:
                    bad.setdefault(no, 'has two different %s (row %d)' % (what, ln['row']))
                inv[k] = inv[k] or v
        q, p, a = ln['quantity'], ln['price'], ln['amount']
        for v, what in ((q, 'quantity'), (p, 'price'), (a, 'amount')):
            if v is None or (isinstance(v, str) and v != ''):
                bad.setdefault(no, 'has a %s that is not a number (row %d)' % (what, ln['row']))
                break
        else:
            if a == '' and q != '' and p != '':
                a = dec(q) * dec(p)
            elif a != '':
                a = dec(a)
            if a == '':
                bad.setdefault(no, 'has no amount (row %d)' % ln['row'])
                continue
            inv['lines'].append(dict(description=ln['description'], quantity=q, price=p, amount=rounded(a, places)))
    good = []
    for no in order:
        if no not in bad and not invoices[no]['client']:
            bad[no] = 'has no client'
        if no not in bad:
            good.append(invoices[no])
    return good, ['%s %s' % x for x in bad.items()]


def file_name(number, client):
    s = re.sub(r'[\x00-\x1f<>:"/\\|?*]+', '-', ('%s %s' % (number, client)).strip())
    s = re.sub(r'\s+', ' ', s)[:100].strip(' .')
    if not s or re.match(r'(?i)(con|prn|aux|nul|com\d|lpt\d)(\.|$)', s):
        s = '_' + s
    return s + '.pdf'


def unique_names(invoices):
    """Two numbers that only differ in forbidden characters or case must not share a file."""
    used = set()
    for inv in invoices:
        base = name = file_name(inv['number'], inv['client'])
        n = 2
        while name.casefold() in used:
            name, n = '%s (%d).pdf' % (base[:-4], n), n + 1
        used.add(name.casefold())
        inv['file'] = name
