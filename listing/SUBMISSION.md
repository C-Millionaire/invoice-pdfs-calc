# extensions.libreoffice.org listing

- **Title:** Invoice PDFs for Calc
- **Short description:** Turn an invoice list in Calc into PDF invoices, one for each invoice number, with your logo, client addresses, due date and tax. Your list is not changed.
- **Tags:** Calc, Extensions, Python
- **Homepage:** https://c-millionaire.github.io/calc-invoice-list-to-pdf.html
- **Repository:** https://github.com/C-Millionaire/invoice-pdfs-calc
- **Release:** 1.0.0, MIT, minimum LibreOffice 25.2 in the form (it has no 24.8 option; the file itself allows 24.8)
- **Release description:** First release: PDF invoices from an invoice list.

## Description
Keep your invoices as rows in a spreadsheet, and make the PDFs from there: Tools > Add-Ons > Invoice PDFs.

- **One PDF per invoice number.** Rows with the same number become one invoice with several lines.
- **Works with your own list.** It looks for common headings such as Invoice #, Client, Description and Amount, also in several other languages. If yours are different, type them in the settings.
- **Settings are a normal sheet.** Your business details, logo, client addresses, tax rate and days to pay are on a sheet called Invoice settings. You can also change the words on the invoice to use another language.
- **Make only the ones you need.** Select some rows first, or pick from a list. PDFs that already exist are kept unless you tick Replace.

Good to know:

- The PDFs go in a folder called Invoices next to your workbook. Your invoice list is not changed. The first run adds the settings sheet.
- Amounts can come from one column, or from quantity times unit price. One tax rate is used for the whole invoice, added on top or already included.
- An invoice with something unclear, such as text in the amount column or two different clients, is left out and named in a message.
- It does not make e-invoices (Factur-X, XRechnung, Peppol) and does not check the invoice rules in your country.
- The menus and dialogs are in English. LibreOffice Writer must be installed.
- Works offline. Nothing is sent anywhere.

Made with AI assistance. Tested on Linux with LibreOffice 24.8, 25.2, 25.8 and 26.8. Windows and macOS have not been tested. Free, MIT licence. Published by Plain Sheets.

## Release notes
First release. Tested on Linux with LibreOffice 24.8, 25.2, 25.8 and 26.8. Windows and macOS have not been tested.
