# Enter formulas in your Excel language

To translate a formula, select its cell and choose **View → Formula language…**. Paste into either box to see the other spelling. Use **Copy** to take it to another spreadsheet. Editing these previews has no effect on the selected cell. **Apply settings** changes entry and display across this workbook. Press **Ctrl+Z** to undo the change.

## Try a ticket order

In a blank sheet choose **Español** and **Decimal comma · semicolon list**. Apply the settings. Enter `12,50` in `A1` and `3,25` in `A2`. Type these formulas in the indicated cells.

| Cell | Formula | Result |
|---|---|---|
| `B1` | `=REDONDEAR(SUMA(A1:A2)*1,16;2)` | The order with tax comes to 18,27. |
| `B2` | `=SI(B1<20;"OK";"Revisar")` | The total is under 20, so this shows OK. |
| `B3` | `=FORMULATEXTO(B1)` | The formula from B1 appears in Spanish. |
| `B4` | `=SUMA({1,5\2;3\4,25})` | A two-by-two array adds up to 10,75. |

Select `B1`. Change just the function language to **Deutsch** in the preview. Check for `=RUNDEN(SUMME(A1:A2)*1,16;2)`. Change the separator setting to **Decimal point · comma list** and switch to **English**. You should see `=ROUND(SUM(A1:A2)*1.16,2)`. Apply. The order still comes to 18.27. The text in `B3` changes to match.

## Choose the two settings independently

Function names are available in English, Spanish, French, German, Brazilian Portuguese, Italian and Dutch. For example, `XLOOKUP` also appears as `BUSCARX`, `RECHERCHEX`, `XVERWEIS`, `PROCX`, `CERCA.X` and `X.ZOEKEN`. **Shift+F3** finds functions by local or English name. The function picker, argument editor, calculated table columns, named functions, validation rules and conditional format formulas use the selected spelling.

| Formula separators | Two arguments | Two columns by two rows |
|---|---|---|
| Decimal point · comma list | `=SUM(1.5,2.5)` | `={1,2;3,4}` |
| Decimal comma · semicolon list | `=SUM(1,5;2,5)` | `={1\2;3\4}` |
| Decimal point · semicolon list | `=SUM(1.5;2.5)` | `={1,2;3,4}` |

With decimal commas, type `1.234,75` or `1 234,75` for a grouped number, or `3,5%` for a rate. Use `1234,75` in an expression. Start a cell with a single quote to keep a code such as `'1,25` as text. Use a separate **Data → Date & region…** setting for ambiguous date order, calendar names and regional text results from `FIXED`.

## Share and reopen

Save a `.khartoum` workbook or a portable HTML copy to keep the settings. Excel files store standard English formulas and separators. Excel displays them according to the recipient’s configuration. On reopening an XLSX in Khartoum, choose your preferred settings again. Macros and programmatic writes use the standard form. A formula that reads other formulas as text can produce different text after a language change.

Names in quotes, sheet references, table selectors, literal format strings and custom function names stay intact. Type the local spelling if it conflicts with another English function. For example, Spanish `DECIMAL` means `FIXED` and Spanish `CONV.DECIMAL` means `DECIMAL`. In French, `TRIM` is the rate function `MIRR`. The text-cleaning function is `SUPPRESPACE`. Try the English preview if you need to disambiguate one.

The worksheet menus, function descriptions, argument labels, error codes, A1 and R1C1 address letters stay in English. This feature covers the built-in catalogue and logical literals. Some newer functions keep their English spelling. It does not implement every regional number format, Excel version, historical alias or evaluation rule.

## References and tests

The design follows Microsoft's [FormulaLocal](https://learn.microsoft.com/en-us/office/vba/api/excel.range.formulalocal) and [list separator guidance](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/excel/formula-errors). Function identifiers were checked using the alphabetical indexes for [English](https://support.microsoft.com/en-us/excel/excel-functions-alphabetical), [Spanish](https://support.microsoft.com/es-es/excel/excel-functions-alphabetical), [French](https://support.microsoft.com/fr-fr/excel/excel-functions-alphabetical), [German](https://support.microsoft.com/de-de/excel/excel-functions-alphabetical), [Portuguese](https://support.microsoft.com/pt-br/excel/excel-functions-alphabetical), [Italian](https://support.microsoft.com/it-it/excel/excel-functions-alphabetical) and [Dutch](https://support.microsoft.com/nl-nl/excel/excel-functions-alphabetical), individual function pages such as [BUSCARX](https://support.microsoft.com/es-es/excel/functions/xlookup-function), and Mourad Louha’s [Excel Translator](https://en.excel-translator.de/functions/). Only identifiers are stored. Translation works offline.

<!-- source checkout -->

See the [local dictionary](../web/function-spellings.js).

The [round-trip tests](../web/formula-language.cjs) cover the catalogue in all 21 combinations, including examples, literals, nested functions and arrays. The [guide test](../web/guide.cjs) types the ticket order above. These tests check consistency within Khartoum. They do not certify every spelling on a localized Excel installation.
