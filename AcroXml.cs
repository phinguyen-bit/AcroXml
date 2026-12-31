using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml;

internal sealed class ExportJob
{
    enum ExportFormat { ExcelXml, TaggedPdf }

    readonly ExportFormat format;
    readonly string source, root, stage, stem, jobId;
    string XmlName { get { return stem + ".xml"; } }

    static string FormatName(ExportFormat format)
    {
        return format == ExportFormat.ExcelXml ? "Microsoft Excel XML" : "tagged PDF XML";
    }

    ExportJob(string input, string output, Guid id, ExportFormat format)
    {
        this.format = format;
        source = Path.GetFullPath(input);
        root = Path.GetFullPath(output);
        if (root.StartsWith(@"\\") || new DriveInfo(Path.GetPathRoot(root)).DriveType == DriveType.Network)
            throw new IOException("Use --out to choose a folder on a local drive.");
        stem = Path.GetFileNameWithoutExtension(source);
        if (!String.Equals(Path.GetExtension(source), ".pdf", StringComparison.OrdinalIgnoreCase)
            || String.IsNullOrEmpty(stem) || stem != stem.TrimEnd('.', ' ') || stem.Contains(":"))
            throw new IOException("Invalid PDF file name.");
        jobId = id.ToString("N");
        stage = Path.Combine(root, ".acroxml-" + jobId);
    }

    int CheckOpenDocuments(dynamic app)
    {
        int count = app.GetNumAVDocs();
        const string unknown = "AcroXml could not identify the PDFs open in Acrobat.";
        if (count < 0) throw new IOException(unknown);
        for (int i = 0; i < count; i++)
        {
            dynamic view = app.GetAVDoc(i);
            if (view == null) throw new IOException(unknown);
            try
            {
                dynamic pdf = view.GetPDDoc();
                if (pdf == null) throw new IOException(unknown);
                try
                {
                    string name = pdf.GetFileName();
                    if (String.IsNullOrWhiteSpace(name)) throw new IOException(unknown);
                    if (String.Equals(Path.GetFileName(name), Path.GetFileName(source), StringComparison.OrdinalIgnoreCase))
                        throw new IOException("AcroXml skipped this file because Acrobat already has a PDF with the same name open.");
                }
                finally { Marshal.ReleaseComObject(pdf); }
            }
            finally { Marshal.ReleaseComObject(view); }
        }
        return count;
    }

    void SaveXml(dynamic view, string path)
    {
        dynamic pdf = view.GetPDDoc();
        if (pdf == null) throw new IOException("Acrobat could not provide access to the PDF.");
        try
        {
            object js = pdf.GetJSObject();
            if (js == null) throw new IOException("The Acrobat JavaScript interface is unavailable.");
            try
            {
                string converter = format == ExportFormat.ExcelXml
                    ? "com.adobe.acrobat.spreadsheet" : "com.adobe.acrobat.xml-1-00";
                js.GetType().InvokeMember("saveAs", BindingFlags.InvokeMethod, null, js,
                    new object[] { path, converter });
            }
            finally { Marshal.ReleaseComObject(js); }
        }
        finally { Marshal.ReleaseComObject(pdf); }
    }

    void ExportWithAcrobat(string path)
    {
        Type appType = Type.GetTypeFromProgID("AcroExch.App");
        Type viewType = Type.GetTypeFromProgID("AcroExch.AVDoc");
        if (appType == null || viewType == null) throw new InvalidOperationException("AcroXml could not find Adobe Acrobat.");
        dynamic app = Activator.CreateInstance(appType);
        try
        {
            int before = CheckOpenDocuments(app);
            Directory.CreateDirectory(stage);
            dynamic view = Activator.CreateInstance(viewType);
            try
            {
                if (!Convert.ToBoolean(view.Open(source, ""))) throw new IOException("Acrobat could not open the PDF.");
                if (app.GetNumAVDocs() != before + 1)
                    throw new IOException("AcroXml could not identify the new PDF window and left all documents open.");
                try { SaveXml(view, path); }
                finally
                {
                    if (!Convert.ToBoolean(view.Close(1))) throw new IOException("Acrobat could not close the PDF after export.");
                }
            }
            finally { Marshal.ReleaseComObject(view); }
        }
        finally { Marshal.ReleaseComObject(app); }
    }

    void WriteXml()
    {
        if (!File.Exists(source)) throw new FileNotFoundException("The PDF is missing or you do not have permission to read it.");
        if (Directory.Exists(stage) || File.Exists(stage)) throw new IOException("The temporary folder already exists.");
        string xml = Path.Combine(stage, XmlName);
        string path = "/" + xml[0] + xml.Substring(2).Replace('\\', '/');
        ExportWithAcrobat(path);

        if (!File.Exists(xml))
            throw new IOException("Acrobat did not create the file. Check your Acrobat license and support for " + FormatName(format) + " export.");
        ValidateXml(xml, format);
    }

    static void ValidateXml(string xml, ExportFormat format)
    {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null };
        using (var reader = XmlReader.Create(xml, settings))
        {
            if (!reader.Read() || reader.NodeType != XmlNodeType.XmlDeclaration || reader["version"] != "1.0")
                throw new InvalidDataException("The exported file is missing the XML 1.0 declaration.");
            reader.MoveToContent();
            if (format == ExportFormat.ExcelXml)
            {
                const string ns = "urn:schemas-microsoft-com:office:spreadsheet";
                if (!reader.IsStartElement("Workbook", ns))
                    throw new InvalidDataException("Expected a Microsoft Excel XML workbook.");
                string[] path = { "Workbook", "Worksheet", "Table", "Row", "Cell", "Data" };
                bool[] matches = new bool[path.Length];
                matches[0] = true; // Workbook was checked above.
                bool foundData = false;
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.Depth >= path.Length) continue;
                    int depth = reader.Depth;
                    matches[depth] = matches[depth - 1] && reader.IsStartElement(path[depth], ns);
                    if (depth == path.Length - 1 && matches[depth]) foundData = true;
                }
                if (!foundData) throw new InvalidDataException("Acrobat found no cell data. Check that the PDF contains a readable table.");
            }
            else
            {
                if (!reader.IsStartElement("TaggedPDF-doc", ""))
                    throw new InvalidDataException("Expected tagged PDF XML.");
                while (reader.Read()) { }
            }
        }
    }

    string Run()
    {
        string arguments = format == ExportFormat.TaggedPdf ? "--worker --tagged" : "--worker";
        var start = new ProcessStartInfo(Application.ExecutablePath, arguments) {
            UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardError = true, StandardErrorEncoding = Encoding.UTF8
        };
        start.EnvironmentVariables["ACROXML_SOURCE"] = source;
        start.EnvironmentVariables["ACROXML_ROOT"] = root;
        start.EnvironmentVariables["ACROXML_JOB"] = jobId;
        using (var process = Process.Start(start))
        {
            var message = process.StandardError.ReadToEndAsync();
            if (!process.WaitForExit(120000))
            {
                try { process.Kill(); }
                catch (InvalidOperationException) { }
                catch (System.ComponentModel.Win32Exception) { }
                throw new TimeoutException("Export timed out after 120 seconds. Check Acrobat and the temporary folder at " + stage);
            }
            if (process.ExitCode != 0)
            {
                string detail = message.Wait(1000) ? message.Result.Trim() : "";
                throw new IOException(detail.Length == 0 ? "Acrobat did not finish exporting the XML file." : detail);
            }
        }
        for (int n = 1; ; n++)
        {
            string target = Path.Combine(root, n == 1 ? stem : stem + " (" + n + ")");
            try { Directory.Move(stage, target); }
            catch (IOException)
            {
                if (!Directory.Exists(stage) || (!Directory.Exists(target) && !File.Exists(target))) throw;
                continue;
            }
            return Path.Combine(target, XmlName);
        }
    }

    static void WriteLine(Stream stream, string text)
    {
        using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.WriteLine(text);
    }

    static int Worker(ExportFormat format)
    {
        Guid id;
        string input = Environment.GetEnvironmentVariable("ACROXML_SOURCE");
        string root = Environment.GetEnvironmentVariable("ACROXML_ROOT");
        if (String.IsNullOrWhiteSpace(input) || String.IsNullOrWhiteSpace(root)
            || !Guid.TryParseExact(Environment.GetEnvironmentVariable("ACROXML_JOB"), "N", out id)) return 2;
        try
        {
            new ExportJob(input, root, id, format).WriteXml();
            return 0;
        }
        catch (Exception ex)
        {
            WriteLine(Console.OpenStandardError(), ex.GetBaseException().Message);
            return 1;
        }
    }

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--worker")
        {
            if (args.Length == 1) return Worker(ExportFormat.ExcelXml);
            if (args.Length == 2 && args[1] == "--tagged") return Worker(ExportFormat.TaggedPdf);
            return 2;
        }
        var format = ExportFormat.ExcelXml;
        bool silent = false;
        int index = 0;
        string output = Path.Combine(Application.StartupPath, "XML_Output");
        if (args.Length == 0)
        {
            Application.EnableVisualStyles();
            using (var dialog = new OpenFileDialog {
                Multiselect = true, Filter = "PDF files (*.pdf)|*.pdf", Title = "Select PDFs to export as Microsoft Excel XML"
            })
            {
                if (dialog.ShowDialog() != DialogResult.OK) return 0;
                args = dialog.FileNames;
            }
        }
        for (; index < args.Length; index++)
        {
            if (args[index] == "--silent") silent = true;
            else if (args[index] == "--tagged") format = ExportFormat.TaggedPdf;
            else if (args[index] == "--out")
            {
                if (index + 1 == args.Length || args[index + 1].StartsWith("--")) output = null;
                else output = args[++index];
            }
            else break;
        }
        if (index == args.Length || String.IsNullOrWhiteSpace(output))
        {
            const string usage = "AcroXml.exe [--silent] [--tagged] [--out folder] file.pdf ...";
            if (silent) WriteLine(Console.OpenStandardError(), usage);
            else MessageBox.Show(usage, "AcroXml");
            return 2;
        }
        var saved = new List<string>();
        var errors = new List<string>();
        for (; index < args.Length; index++)
        {
            try { saved.Add(new ExportJob(args[index], output, Guid.NewGuid(), format).Run()); }
            catch (Exception ex)
            {
                errors.Add(args[index] + " | " + ex.Message);
                if (ex is TimeoutException) break;
            }
        }
        if (silent)
        {
            if (saved.Count > 0) WriteLine(Console.OpenStandardOutput(), String.Join(Environment.NewLine, saved));
            if (errors.Count > 0) WriteLine(Console.OpenStandardError(), String.Join(Environment.NewLine, errors));
        }
        else
        {
            string summary = "Exported " + saved.Count + (saved.Count == 1 ? " file as " : " files as ") + FormatName(format) + ".";
            if (saved.Count > 0) summary += "\n" + String.Join("\n", saved.GetRange(0, Math.Min(4, saved.Count)));
            if (errors.Count > 0) summary += "\n\nErrors (" + errors.Count + ")\n" +
                String.Join("\n", errors.GetRange(0, Math.Min(4, errors.Count)));
            MessageBox.Show(summary, "AcroXml", MessageBoxButtons.OK,
                errors.Count == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }
        return errors.Count == 0 ? 0 : 1;
    }
}
