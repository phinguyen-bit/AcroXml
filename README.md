# AcroXml

Export PDF tables to **Microsoft Excel XML** on 64-bit Windows using Adobe Acrobat. Each PDF produces one `.xml` workbook that opens in Microsoft Excel.

**[Download AcroXml.zip](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.zip)** | [Download AcroXml.exe](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.exe) | [User guide](GUIDE.txt)

AcroXml runs each export on a private Windows desktop so Acrobat windows and progress dialogs stay off your screen. It skips a PDF if a document with the same name is already open in Acrobat.

## Export your first workbook

You need .NET Framework 4.8 and an activated copy of Adobe Acrobat with Microsoft Excel XML export enabled. Acrobat Reader alone cannot perform this conversion. Excel is optional for export.

1. Extract the ZIP to a local folder where you can write files.
2. Double-click `AcroXml.exe` and select one or more PDFs, or drag the PDFs onto the EXE.
3. Open the result in Excel. For example, `A.pdf` produces `XML_Output\A\A.xml` next to the EXE.

A second export creates `A (2)\A.xml`, preserving the first copy. If another program opens XML files by default, use **File > Open** in Excel.

## Upgrading from version 1

**Version 2 changes the default XML format.** Existing scripts that parse `TaggedPDF-doc` must add `--tagged`. The file extension and output paths stay the same.

| Option | Acrobat converter | XML root |
| --- | --- | --- |
| Default | Microsoft Excel XML (SpreadsheetML) | `Workbook` |
| `--tagged` | Other Formats > XML 1.0 | `TaggedPDF-doc` |

Excel XML stores worksheets, rows and cells in one file. Acrobat determines how it groups PDF content into tables. It may omit text or images outside tables. Check the workbook against the PDF before relying on the extracted data.

## Run from Command Prompt

Export two PDFs to Excel XML in a local folder.

```bat
start "" /wait AcroXml.exe --silent --out "C:\XML" "C:\PDF\A.pdf" "C:\PDF\B.pdf"
echo %ERRORLEVEL%
```

For a program that still expects the version 1 XML structure, use this command.

```bat
start "" /wait AcroXml.exe --silent --tagged --out "C:\Tagged" "C:\PDF\A.pdf"
```

AcroXml exports on a private Windows desktop. It skips files whose names are already open in Acrobat. Drag and drop and command-line exports run silently. Existing scripts can keep `--silent`. A PDF that requires interaction may time out. When redirected, standard output lists one exported XML path per line and standard error reports failures. Both use UTF-8.

| Exit code | Meaning |
| --- | --- |
| 0 | Success or file selection canceled |
| 1 | At least one file failed or was skipped |
| 2 | Missing arguments |

## Build and test

Run the following commands from the source folder in PowerShell 7. Choose a PDF with a table you have permission to export.

```powershell
.\build.ps1
.\verify.ps1 -Pdf "C:\PDF\A.pdf"
.\verify.ps1 -Pdf "C:\PDF\A.pdf" -Tagged
```

The test exports twice, checks the expected XML structure, compares the results and verifies the original PDF hash. It monitors Acrobat and AcroXml windows throughout both exports, with and without `--silent`. Leave open Acrobat windows unchanged during the test. See the [user guide](GUIDE.txt) for additional checks and limitations.
