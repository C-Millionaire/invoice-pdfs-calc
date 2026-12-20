import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)) + '/../ext/pythonpath')
import invoice_pdf_core as c
from decimal import Decimal as D
def L(no, client='A', amount='', q='', p='', row=1, date=None, due=None, d='x'):
    return dict(number=no, client=client, amount=amount, quantity=q, price=p, row=row, date=date, due=due, description=d)
g = c.guess(['Date', 'Client', 'Description', 'Invoice #', 'Amount ($)', 'Status', 'Date paid', 'Tax set-aside ($)', 'Fiscal month'])
assert g == dict(number='Invoice #', date='Date', client='Client', description='Description', amount='Amount ($)'), g
assert c.guess(['Rechnungsnummer', 'Kunde', 'Betrag (€)', 'Datum'])['amount'] == 'Betrag (€)'
assert not c.usable(c.guess(['Name', 'Amount'])); assert c.usable(dict(number='a', quantity='b', price='c'))
r, cols, miss = c.locate([['Income', ''], ['', ''], ['Invoice #', 'Amount ($)'], ['INV-1', '5']], dict(number='invoice #', amount='Amount ($)', due='Due'))
assert (r, cols, miss) == (2, dict(number=0, amount=1), ['Due'])
assert c.locate([['x']], dict(number='No'))[0] is None
assert c.totals([D('100.00')], D(25), False, 2) == (D('100.00'), D('25.00'), D('125.00'))
assert c.totals([D('100.00')], D(25), True, 2) == (D('80.00'), D('20.00'), D('100.00'))
assert c.totals([D('0.10'), D('0.20')], D(0), False, 2)[2] == D('0.30')
assert c.totals([D('-50.00')], D(25), False, 2)[2] == D('-62.50')
assert c.rounded(c.dec(1.005), 2) == D('1.01') and c.rounded(c.dec(1234.5), 0) == D('1235')
good, bad = c.group([L('1', amount=5.0), L('2', 'B', q=3.0, p=0.335, row=2), L('1', '', amount=2.5, row=3), L('3', amount='abc', row=4), L('4', amount=1.0), L('4', 'B', amount=1.0),
    L('', amount=9.0, row=7), L('5', '', amount=1.0), L('6', row=9), L('7', amount=None), L('', '', row=11, d=''), L('8', amount=1.0, date=(1., 'a')), L('8', amount=1.0, date=(2., 'b')), L('9', amount=0.0)], 2)
assert [i['number'] for i in good] == ['1', '2', '9'], good
assert [x['amount'] for x in good[0]['lines']] == [D('5.00'), D('2.50')] and good[1]['lines'][0]['amount'] == D('1.01')
assert len(bad) == 7, bad
assert c.file_name('2026/1', 'A:B..') == '2026-1 A-B.pdf' and c.file_name('..', '') == '_.pdf' and c.file_name('CON', '') == '_CON.pdf'
i = [dict(number='1/2', client='x'), dict(number='1:2', client='X')]; c.unique_names(i); assert i[1]['file'] == '1-2 X (2).pdf', i
print('core tests pass')
