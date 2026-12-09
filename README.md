# SpellNumber for Excel

SpellNumber is a desktop Excel add-in that writes numeric amounts in English and shows a fraction when the rounded amount includes cents.

## Demo
![Demo animation](assets/SpellNumberDemo.gif)

# Support the project if it helps you
[<img src="assets/kofi6.webp" alt="Support this project" width="200">](https://ko-fi.com/bitwraith21)
[<img src="assets/instapay-qr.png" alt="Support this project" width="200">](https://ko-fi.com/bitwraith21)

Enter ` 82,345,678.98 ` as a number in A1, then enter `=SPELLNUMBER(A1)` in another cell. Excel returns **Eighty Two Million Three Hundred Forty Five Thousand Six Hundred Seventy Eight & 98/100**.

| Amount | Result |
| --- | --- |
| `1500` | One Thousand Five Hundred |
| `0.05` | Zero & 05/100 |
| `-25.50` | Negative Twenty Five & 50/100 |
| `12.995` | Thirteen |

The function takes `amount`, `text`, `include_cents`, and `format_option` in that order. Only the amount is required.

- The second argument is optional text. Enter it in quotes or use a cell reference.
- The third argument defaults to `1` or `TRUE`, which shows nonzero cents. Pass `0` or `FALSE` to hide the fraction.
- The fourth argument defaults to `1`, which places text before the cents. Use `2` to place text after the cents.

| Formula | Result |
| --- | --- |
| `=SPELLNUMBER(45.67,"Euros")` | Forty Five Euros & 67/100 |
| `=SPELLNUMBER(45.67,"Euros",1,1)` | Forty Five Euros & 67/100 |
| `=SPELLNUMBER(45.67,"Euros",1,2)` | Forty Five & 67/100 Euros |
| `=SPELLNUMBER(45.67,"Euros",0)` | Forty Five Euros |
| `=SPELLNUMBER(45.67,"",0)` | Forty Five |

When the fraction is hidden or the rounded amount has zero cents, both formats place the text at the end. The same rounding applies with either cents setting. Format values other than `1` and `2` return `#VALUE!`.

The function accepts a number or a reference to a single numeric cell. Blank cells return blank. Nonempty text in the amount argument returns `#VALUE!`. Amounts round to the nearest hundredth, with ties rounding away from zero. The function handles amounts below one quadrillion in magnitude, subject to Excel's numeric precision.

## Install in desktop Excel for Windows

1. Save `SpellNumber.xlam` in a folder where you plan to keep it.
2. In Excel, open **File → Options → Add-ins**.
3. Next to **Manage**, choose **Excel Add-ins**, then select **Go**.
4. Select **Browse**, open `SpellNumber.xlam`, check **SpellNumber**, and select **OK**.

## Install in desktop Excel for Mac

1. Save `SpellNumber.xlam` in a folder where you plan to keep it.
2. In Excel, open **Tools → Excel Add-ins**, select **Browse**, and open `SpellNumber.xlam`.
3. Check **SpellNumber**, then select **OK**.

The add-in uses VBA. [Microsoft's guide to custom Excel functions](https://support.microsoft.com/en-us/excel/create-custom-functions-in-excel) covers loading `.xlam` files.

## Donation reminder

While desktop Excel is open and the add-in is loaded, the reminder can appear at 9:00 a.m. and 3:00 p.m. in the computer's local time. If Excel opens during 9:00 a.m.–noon or 3:00–6:00 p.m., it can show the current slot once. Close the reminder window to dismiss it.

The window includes a link to Ko-fi and a QR code for donations through InstaPay-compatible banking apps.

## Build from source

Use Python 3.11 or later.

```sh
python -m pip install -r requirements.txt
python build_addin.py
```

The builder writes `dist/SpellNumber.xlam` with the formula, reminder window, and embedded QR. It checks that the packaged VBA and QR match the source files. To use the formula by itself in the Excel editor, import `SpellNumberFunctions.bas` into a blank VBA project and save the workbook as an Excel Add-in (`.xlam`).
