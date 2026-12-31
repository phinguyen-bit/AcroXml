param(
    [Parameter(Mandatory=$true)][string]$Pdf,
    [string]$ReferenceXml,
    [int]$ExpectedPages,
    [string]$FindText,
    [string]$TestRoot = (Join-Path $PSScriptRoot 'XML_Output'),
    [switch]$Tagged,
    [int]$ExpectedSheets
)
$ErrorActionPreference = 'Stop'
if ($ExpectedPages -and !$Tagged) {throw 'Use -Tagged with -ExpectedPages.'}
if ($ExpectedSheets -and $Tagged) {throw '-ExpectedSheets requires Excel XML.'}
$ss = 'urn:schemas-microsoft-com:office:spreadsheet'
$formatArgs = @()
if ($Tagged) { $formatArgs = @('--tagged') }
$exe = Join-Path $PSScriptRoot 'AcroXml.exe'
$source = (Get-Item -LiteralPath $Pdf).FullName
$before = (Get-FileHash -LiteralPath $source).Hash
$folder = Join-Path $TestRoot ('verify-' + [guid]::NewGuid().ToString('N'))
$stem = [IO.Path]::GetFileNameWithoutExtension($source)
function Read-AcrobatXml([string]$path) {
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.Load($path)
    if ($doc.FirstChild.Version -ne '1.0') {throw 'Missing XML declaration.'}
    if (!$Tagged) {
        $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
        $ns.AddNamespace('ss', $ss)
        $sheets = $doc.SelectNodes('/ss:Workbook/ss:Worksheet', $ns)
        if (!$sheets.Count) {throw 'Expected a Microsoft Excel XML workbook with worksheets.'}
        if ($ExpectedSheets -and $sheets.Count -ne $ExpectedSheets) {throw 'Wrong worksheet count.'}
        if (!$doc.SelectSingleNode('/ss:Workbook/ss:Worksheet/ss:Table/ss:Row/ss:Cell/ss:Data', $ns)) {
            throw 'No Excel cell data found in the test document.'
        }
        return $doc
    }
    if ($doc.DocumentElement.LocalName -ne 'TaggedPDF-doc') {throw 'Expected tagged PDF XML.'}
    foreach ($image in $doc.SelectNodes('//ImageData[@src]')) {
        $file = Join-Path (Split-Path -Parent $path) ([uri]::UnescapeDataString($image.src))
        if (!(Test-Path -LiteralPath $file -PathType Leaf)) {throw "Missing image: $file"}
    }
    return $doc
}
function Compare-Export([string]$a, [string]$b) {
    $id = '<xmpMM:InstanceID>uuid:[a-fA-F0-9-]{36}</xmpMM:InstanceID>'
    $left = [IO.File]::ReadAllText($a) -creplace $id,''
    $right = [IO.File]::ReadAllText($b) -creplace $id,''
    if ($left -cne $right) {throw 'XML differs outside xmpMM:InstanceID.'}
}
if (-not ('AcroXmlTestWindows' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

public static class AcroXmlTestWindows
{
    delegate bool Visit(IntPtr window, IntPtr arg);
    [DllImport("user32.dll")] static extern bool EnumWindows(Visit visit, IntPtr arg);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out int pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int count);

    public static List<IntPtr> Progress()
    {
        var handles = new List<IntPtr>();
        var title = new StringBuilder(64);
        if (!EnumWindows(delegate(IntPtr window, IntPtr arg) {
            if (!IsWindowVisible(window) || GetWindowText(window, title, title.Capacity) == 0 || title.ToString() != "Progress") return true;
            int pid;
            GetWindowThreadProcessId(window, out pid);
            try {
                using (var process = Process.GetProcessById(pid))
                    if (process.ProcessName.Equals("Acrobat", StringComparison.OrdinalIgnoreCase)) handles.Add(window);
            } catch (ArgumentException) { }
            return true;
        }, IntPtr.Zero)) throw new InvalidOperationException("Cannot enumerate desktop windows.");
        return handles;
    }
}
'@
}

foreach ($suffix in @('', ' (2)')) {
    $file = Join-Path (Join-Path $folder ($stem + $suffix)) ($stem + '.xml')
    $previous = [AcroXmlTestWindows]::Progress()
    $result = & $exe --silent @formatArgs --out $folder $source | Out-String
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $file)) {throw "Export failed: $result"}
    $newProgress = @([AcroXmlTestWindows]::Progress() | Where-Object { !$previous.Contains($_) })
    if ($newProgress.Count) {throw "Acrobat left $($newProgress.Count) new Progress window(s) after export."}
    $xml = Read-AcrobatXml $file
    $sheets = $xml.GetElementsByTagName('Worksheet', $ss)
    $cells = $xml.GetElementsByTagName('Cell', $ss)
    $pages = $xml.GetElementsByTagName('Page')
    if ($ExpectedPages -and $pages.Count -ne $ExpectedPages) {throw 'Wrong page count.'}
    if ($FindText -and !$xml.DocumentElement.InnerText.Contains($FindText)) {throw 'Text missing.'}
    if (!$suffix) {
        $first = $file
        $hash = (Get-FileHash -LiteralPath $file).Hash
        if ($ReferenceXml) {Compare-Export $file (Get-Item -LiteralPath $ReferenceXml).FullName}
    } else {
        if ((Get-FileHash -LiteralPath $first).Hash -ne $hash) {throw 'Previous XML changed.'}
        Compare-Export $first $file
    }
    if (!$Tagged) {
        Write-Output ("PASS {0} | newProgress=0, Worksheet={1}, Cell={2}" -f $file,$sheets.Count,$cells.Count)
        continue
    }
    Write-Output ("PASS {0} | newProgress=0, Page={1}, Table={2}, ImageData={3}" -f $file,$pages.Count,$xml.GetElementsByTagName('Table').Count,$xml.GetElementsByTagName('ImageData').Count)
}
if ((Get-FileHash -LiteralPath $source).Hash -ne $before) {throw 'PDF changed.'}
$missing = Join-Path $folder 'missing.pdf'
& $exe --silent @formatArgs --out $folder $missing 2>&1 | Out-Null
if ($LASTEXITCODE -ne 1 -or (Test-Path -LiteralPath (Join-Path $folder 'missing'))) {throw 'Missing input accepted.'}
Write-Output "PASS source SHA256 $before, repeat export and missing file"
