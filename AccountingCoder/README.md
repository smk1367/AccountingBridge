# AccountingCoder

AccountingCoder is a lightweight Windows desktop application for converting Excel-based sales records into accounting-compatible invoice data. It resolves customer and product codes against reference workbooks, groups multi-line invoices, and generates a structured XLSX import file for the target accounting system.

The application is designed for local, offline processing and uses only the Python standard library. No database server, external API, or third-party Python package is required.

## Features

- Customer matching with Persian/Arabic character normalization, title removal, and whitespace normalization.
- Product matching based on complete technical identifiers in catalog descriptions.
- Persistent storage and revalidation of manually approved code mappings.
- Grouping of consecutive invoice lines under a single invoice number without merging or deleting product rows.
- Separate reports for matched and unresolved customers and products.
- Preservation of leading zeros in accounting codes and protection of source workbooks from modification.
- Structured accounting export with invoice-level and line-item-level tags.
- Decimal-based amount reconciliation for supported zero-discount transactions.

## Requirements and installation

- Windows 10 or 11
- Python 3 with Tcl/Tk (Tkinter)
- XLSX input workbooks

Download and extract the repository or release archive, then run `Install.cmd`. The installer creates Desktop and Start menu shortcuts under the current Windows user account. If Python is missing, the installer offers installation through winget, subject to user approval.

The application can also be started directly:

```powershell
python app.py
```

## Input format

The first worksheet of each workbook is used. Row 1 must contain the expected column headers.

| Column | Sales workbook field |
| --- | --- |
| A | Invoice number |
| B | Invoice date |
| C | Customer name |
| D | Product name |
| E | Quantity |
| F | Unit price |
| G | Gross line amount |
| H | Line discount |
| I | Net line amount |
| J | Technical identifier |

Customer and product reference workbooks contain the reference name in column A and the accounting code in column B. The current implementation expects Persian headers in its source templates. Monetary amounts are expected in Iranian rials; no currency conversion is performed.

## Processing workflow

1. Select the original sales workbook and both accounting reference workbooks.
2. Run the matching and validation process.
3. Review the unresolved-item reports and enter approved codes in column F.
4. Reprocess the original sales workbook with the correction files and updated references.
5. Review the final sales workbook and accounting import file before importing into the destination system.

Customer matches must resolve to a unique code. For products with a shared technical identifier, the first matching reference code is selected and the selection method is recorded in the matched-product report. Validated manual mappings take precedence.

## Accounting export

The dedicated import workbook uses a 28-column tagged XLSX layout (A:AB). Its logical hierarchy is:

```xml
<ACC>
  <Faktors>
    <Faktor>
      <Date>1405/01/22</Date>
      <Num1>1</Num1>
      <Grp2>20001</Grp2>
      <CodeFaktorType>1</CodeFaktorType>
      <TypeFaktor>2</TypeFaktor>
      <Articles>
        <Article>
          <Kala>00900001</Kala>
          <Tedad1>10</Tedad1>
          <Gimat>50000</Gimat>
          <Mablag>500000</Mablag>
        </Article>
      </Articles>
    </Faktor>
  </Faktors>
</ACC>
```

This is an illustrative tag hierarchy, not a standalone XML output file. Each invoice produces one `Faktor` element and each product line produces one `Article` element. The generated tag sequence is checked for XML validity and the XLSX output is read back for verification.

The accounting import file is generated only after all customer and product codes have been resolved and the export-specific validation checks pass.

## Implementation

| Component | Responsibility |
| --- | --- |
| `app.py` | GUI, XLSX processing, matching, validation and export |
| `Install.cmd` | Windows installer entry point |
| `Install.ps1` | Python detection, application installation and shortcuts |
| `README.txt` | Persian installation and operating instructions |

XLSX files are processed directly through Office Open XML using `zipfile` and `xml.etree.ElementTree`. The desktop interface uses Tkinter; local settings and approved mappings are stored as JSON under `%LOCALAPPDATA%\AccountingCoder`.

## Current limitations

- Only XLSX files and the first worksheet are supported.
- Lines belonging to the same invoice must be consecutive and have consistent header data.
- The current export schema does not support non-zero discounts.
- Version 2.2.3 permits a gross/net difference of up to one rial when the gross amount equals quantity multiplied by unit price. The exported `Mablag` uses the source net amount.
- Larger gross/net discrepancies block the accounting export and generate a warning report.
- Compatibility with the destination accounting software, including its rounding behavior, must be verified through a controlled test import before production use.

## Version

**2.2.3** — grouped invoice export, tagged accounting workbook generation, and one-rial rounding reconciliation.
