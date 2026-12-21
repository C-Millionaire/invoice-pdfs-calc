# Invoice PDFs for Calc

A free LibreOffice Calc extension that turns an invoice list into PDF invoices, one per invoice number (Tools > Add-Ons > Invoice PDFs).

- Recognises common column headings in several languages, and you can point it at your own
- Rows with the same invoice number become one invoice with several lines
- Your details, client addresses, tax rate, logo and the words on the invoice live in a normal sheet called "Invoice settings"
- Your invoice list is never changed, and existing PDFs are kept unless you ask to replace them

![An invoice made by the extension](listing/1-invoice.png)

**Install:** get it from the [LibreOffice extension gallery](https://extensions.libreoffice.org/en/extensions/show/99926) or download the `.oxt` from the [releases](https://github.com/C-Millionaire/invoice-pdfs-calc/releases), then Tools > Extensions > Add. Needs LibreOffice 24.8 or newer, including Writer. Tested on Linux with 24.8, 25.2, 25.8 and 26.8. Windows and macOS are untested.

**Not included:** e-invoice formats (Factur-X, XRechnung, Peppol), several tax rates on one invoice, sending email. It does not check whether an invoice meets the rules in your country.

**Build:** `./build.sh`. **Test:** `test/all.sh` (needs Xvfb, xdotool, xfwm4, ImageMagick and poppler-utils; uses throwaway profiles; also tests versions unpacked in `~/opt/lo-old`). Some tests use the sample workbook of our own tracker, which is not in this repository.

Made with AI assistance (Claude). MIT licence, see `ext/LICENSE`.
