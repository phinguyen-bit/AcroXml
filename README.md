# AcroXml

Export one or more PDFs to XML 1.0 using Adobe Acrobat on Windows. Drag files onto the app, choose them in the file picker, or run a batch from the command line.

**[Download AcroXml.zip](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.zip)** | [Download the EXE only](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.exe) | [User guide](GUIDE.txt)

## Requirements

- 64-bit Windows with .NET Framework 4.8
- An activated installation of Adobe Acrobat with XML 1.0 export enabled

Acrobat Reader alone cannot run the export. AcroXml calls the installed Acrobat converter through COM. The download does not include Acrobat.

## Export a PDF

1. Extract the ZIP to a local folder where you can write files.
2. Double-click `AcroXml.exe` to choose PDFs, or drag them onto the EXE.
3. Open `XML_Output` next to the EXE. For example, `A.pdf` produces `XML_Output\A\A.xml`.

If you export the same file again, AcroXml saves the new copy in `A (2)`. If Acrobat creates an `images` folder, keep it beside the XML file when you move the results.

AcroXml skips a PDF if Acrobat already has a document with the same file name open, even in a different folder. It uses `AVDoc` to open each PDF and requests closure only for the document it opened.

## Run from Command Prompt

```bat
start "" /wait AcroXml.exe --silent --out "C:\XML" "C:\PDF\A.pdf" "C:\PDF\B.pdf"
echo %ERRORLEVEL%
```

Use `--out` to choose a local output folder. Use `--silent` to suppress AcroXml dialogs. Acrobat may still prompt you. When redirected, standard output lists one exported XML path per line and standard error contains any errors. Both use UTF-8.

| Exit code | Meaning |
| --- | --- |
| 0 | Success or file selection canceled |
| 1 | At least one file failed or was skipped |
| 2 | Missing arguments |

## Build and test

In PowerShell 7, run these commands from the source folder. Replace the example path with a PDF you have permission to export.

```powershell
.\build.ps1
.\verify.ps1 -Pdf "C:\PDF\A.pdf"
```

The test exports the PDF twice, compares the XML, checks linked images, and verifies that the original PDF hash stays the same. It also checks for new Acrobat windows titled `Progress` after each export.

Acrobat determines the XML structure and image output. AcroXml does not perform its own OCR. Store exported files in a location appropriate for the contents of the PDF.
