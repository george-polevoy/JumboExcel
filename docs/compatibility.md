# XLSX compatibility

JumboExcel targets .NET Standard 2.0 and uses DocumentFormat.OpenXml 2.15.0.
The supported format is ordinary Transitional XLSX. Strict OOXML, legacy
binary XLS and macro preservation are outside the supported scope.

## What a copy retains

The 1.1.12 package writes workbooks. The 1.2 preview adds reading and copying.
Keep the original when importing a file from another application.

| Content | 1.2 preview behavior |
| --- | --- |
| Data | Reads worksheets in order with plain text, numbers, dates, times and Booleans. See [type mapping](reading.md#type-mapping). |
| Layout | Reconstructs gaps up to values and merge endpoints, nested row groups, column widths and frozen panes. Trailing blank space may disappear. |
| Formatting | Copies supported number formats, fonts, solid fills, borders and alignment. [Cell colors](formatting.md#cell-colors) become concrete ARGB values. |
| Formulas, error cells and rich text runs | Can raise `NotSupportedException` during enumeration. Cached formula results are insufficient. |
| Charts, drawings and other unrelated package parts | Can be dropped even when the copy completes successfully. |
| Invalid references or numbers outside the supported range | Can raise `InvalidDataException`. See [handling failures](reading.md#failures). |

## Numeric precision

`DecimalCell` writes the decimal value directly as invariant text inside
the numeric cell. A value such as `90071992547409.93` can survive a direct
JumboExcel round trip. Excel limits numeric precision to 15 significant
digits, so opening and saving the same file in Excel can change the cents.
A number format with two decimal places only controls the display.

Use numeric cells when the recipient needs spreadsheet arithmetic within
that precision. Use text for identifiers, leading zeroes or an exact
sequence of digits. A numeric value that is already rounded in the input
file cannot be recovered by a reader.

## Text boundaries

The preview writer sets `xml:space="preserve"` on inline and shared text
when the first or last character is a space, tab, carriage return or line
feed. Interior spaces alone need no attribute. For instance, `"  A"` and
`"A "` get the attribute, while `"A  B"` does not.

See XML 1.0, fifth edition, [section 2.3](https://www.w3.org/TR/2008/REC-xml-20081126/#sec-common-syn)
and [section 2.10](https://www.w3.org/TR/2008/REC-xml-20081126/#sec-white-space),
and the [serialized XML tests](../JumboExcel.UnitTests/TextBoundaryTests.cs).

## What we tested

The [preview release run](https://github.com/george-polevoy/JumboExcel/actions/runs/52507476978)
copied and reopened [23 public workbooks](../tools/Compatibility/fixtures.json)
and generated a control workbook. Three independent readers opened all 24
outputs. The [checks](../tools/Compatibility/check.py) compare sheet names,
order and nonempty values, with a tolerance for floating-point numbers.
They do not establish visual equivalence or test Microsoft Excel itself.

| Reader | Version tested locally | Coverage |
| --- | --- | --- |
| openpyxl | 3.0.9 | Compose and CI |
| LibreOffice Calc | 7.4.7.2 | Compose and CI |
| Gnumeric | 1.12.60 | Compose and CI |
| Apache OpenOffice Calc | 4.1.17 | Separate local check |

During preview development, 156 of 233 external inputs produced copies in a
larger local run. That collection included unsupported and invalid inputs.
All four readers passed the value and sheet checks on those 156 copies.
The [local verification instructions](../.github/RELEASING.md#local-verification)
use the smaller, pinned public set.

Gnumeric 1.12.55 can skip cells whose addresses are implicit. Gnumeric
1.12.60 includes the [upstream fix](https://gitlab.gnome.org/GNOME/gnumeric/-/issues/804).
openpyxl can warn that it is applying its default style when a workbook
omits a named default style.
