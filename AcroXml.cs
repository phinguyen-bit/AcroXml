using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using Microsoft.Win32;

internal static class AcrobatDesktop
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct StartupInfo
    {
        public int cb;
        public string reserved, lpDesktop, title;
        public int x, y, width, height, columns, rows, fill, flags;
        public short show, reservedSize;
        public IntPtr data, input, output, error;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct ProcessInfo
    {
        public IntPtr process, thread;
        public int pid, tid;
    }

    const uint WaitTimeout = 258;
    delegate bool Visit(IntPtr window, IntPtr arg);
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, int flags, int access, IntPtr security);
    [DllImport("user32.dll", SetLastError = true)] static extern bool SetThreadDesktop(IntPtr desktop);
    [DllImport("user32.dll")] static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("user32.dll")] static extern bool EnumDesktopWindows(IntPtr desktop, Visit visit, IntPtr arg);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder name, int size);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out int pid);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcess(string exe, StringBuilder args, IntPtr processAttributes, IntPtr threadAttributes,
        bool inherit, int flags, IntPtr environment, string directory, ref StartupInfo startup, out ProcessInfo info);
    [DllImport("user32.dll")] static extern uint WaitForInputIdle(IntPtr process, int milliseconds);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] static extern uint WaitForSingleObject(IntPtr handle, int milliseconds);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool TerminateProcess(IntPtr process, int code);

    static bool HasWindow(IntPtr desktop, int pid, string windowClass)
    {
        bool found = false;
        var name = new StringBuilder(64);
        bool scanned = EnumDesktopWindows(desktop, delegate(IntPtr window, IntPtr arg) {
            int owner;
            if (GetWindowThreadProcessId(window, out owner) != 0 && (pid == 0 || pid == owner)
                && GetClassName(window, name, name.Capacity) != 0 && name.ToString() == windowClass)
                found = true;
            return !found;
        }, IntPtr.Zero);
        if (!scanned && !found && desktop == IntPtr.Zero)
            throw new IOException("Cannot check open Acrobat windows.");
        return found;
    }

    public static bool AcrobatOpen { get { return HasWindow(IntPtr.Zero, 0, "AcrobatSDIWindow"); } }

    static void WaitForServer(IntPtr desktop, ProcessInfo info)
    {
        var startup = Stopwatch.StartNew();
        while (!HasWindow(desktop, info.pid, "OleDdeWndClass") || !HasWindow(desktop, info.pid, "AcrobatSDIWindow"))
        {
            if (startup.ElapsedMilliseconds >= 20000)
                throw new TimeoutException("Acrobat did not start on the private desktop.");
            if (WaitForSingleObject(info.process, 100) != WaitTimeout)
                throw new IOException("Acrobat exited before the private desktop was ready.");
        }
        if (WaitForInputIdle(info.process, 10000) != 0 || WaitForSingleObject(info.process, 0) != WaitTimeout)
            throw new IOException("The private Acrobat instance is unavailable.");
    }

    static void StopPrivateProcess(IntPtr process)
    {
        if (WaitForSingleObject(process, 500) != WaitTimeout) return;
        if (TerminateProcess(process, 1)) return;
        int error = Marshal.GetLastWin32Error();
        if (WaitForSingleObject(process, 0) == WaitTimeout) throw new Win32Exception(error);
    }

    static string RegisteredServer(Type appType)
    {
        string key = @"HKEY_CLASSES_ROOT\CLSID\" + appType.GUID.ToString("B") + @"\LocalServer32";
        string exe = (Registry.GetValue(key, "", "") as string ?? "").Trim().Trim('"');
        if (exe.Length < 4 || exe[1] != ':' || exe[2] != '\\'
            || !String.Equals(Path.GetFileName(exe), "Acrobat.exe", StringComparison.OrdinalIgnoreCase)
            || !File.Exists(exe)) throw new IOException("Cannot locate the registered Acrobat.exe.");
        return Path.GetFullPath(exe);
    }

    public static void Run(Type appType, Action export)
    {
        string exe = RegisteredServer(appType);
        string name = "AcroXml" + Guid.NewGuid().ToString("N");
        var startup = new StartupInfo { cb = Marshal.SizeOf(typeof(StartupInfo)), lpDesktop = name };
        var args = new StringBuilder("\"" + exe + "\" /n /s -Embedding");
        IntPtr desktop = CreateDesktop(name, IntPtr.Zero, IntPtr.Zero, 0, 0x01ff, IntPtr.Zero);
        if (desktop == IntPtr.Zero) throw new Win32Exception();
        try
        {
            ProcessInfo info;
            if (!CreateProcess(exe, args, IntPtr.Zero, IntPtr.Zero, false, 0, IntPtr.Zero, Path.GetDirectoryName(exe), ref startup, out info))
                throw new Win32Exception();
            CloseHandle(info.thread);
            try
            {
                Exception failure = null;
                var thread = new Thread(delegate() {
                    try
                    {
                        if (!SetThreadDesktop(desktop)) throw new Win32Exception();

                        WaitForServer(desktop, info);
                        export();
                    }
                    catch (Exception ex) { failure = ex; }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(ApartmentState.MTA);
                thread.Start();
                if (!thread.Join(113000))
                    throw new TimeoutException("Acrobat timed out during the private export.");
                if (failure != null) throw failure;

                if (HasWindow(desktop, info.pid, "#32770") && WaitForSingleObject(info.process, 1500) == WaitTimeout
                    && HasWindow(desktop, info.pid, "#32770"))
                    StopPrivateProcess(info.process);
            }
            catch
            {
                StopPrivateProcess(info.process);
                throw;
            }
            finally { CloseHandle(info.process); }
        }
        finally { CloseDesktop(desktop); }
    }
}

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

    void CheckOpenDocuments()
    {
        object app = Activator.CreateInstance(Type.GetTypeFromProgID("AcroExch.App", true));
        try { CheckOpenDocuments(app); }
        finally { Marshal.ReleaseComObject(app); }
    }

    void CheckOpenDocuments(dynamic app)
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

    void ExportWithAcrobat(Type appType, string path)
    {
        Type viewType = Type.GetTypeFromProgID("AcroExch.AVDoc", true);
        dynamic app = Activator.CreateInstance(appType);
        try
        {
            if (app.GetNumAVDocs() != 0) throw new IOException("The private Acrobat instance already has open documents.");
            Directory.CreateDirectory(stage);
            dynamic view = Activator.CreateInstance(viewType);
            try
            {
                if (!Convert.ToBoolean(view.Open(source, ""))) throw new IOException("Acrobat could not open the PDF.");
                if (app.GetNumAVDocs() != 1)
                    throw new IOException("AcroXml could not verify the private PDF window.");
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
        Type appType = Type.GetTypeFromProgID("AcroExch.App");
        if (appType == null) throw new InvalidOperationException("AcroXml could not find Adobe Acrobat.");
        AcrobatDesktop.Run(appType, delegate { ExportWithAcrobat(appType, path); });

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

    void RunWorker(string arguments, int timeout)
    {
        var start = new ProcessStartInfo(Application.ExecutablePath, arguments) {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = Application.StartupPath,
            RedirectStandardError = true, StandardErrorEncoding = Encoding.UTF8
        };
        start.EnvironmentVariables["ACROXML_SOURCE"] = source;
        start.EnvironmentVariables["ACROXML_ROOT"] = root;
        start.EnvironmentVariables["ACROXML_JOB"] = jobId;
        using (var process = Process.Start(start))
        {
            var message = process.StandardError.ReadToEndAsync();
            if (!process.WaitForExit(timeout))
            {
                try { process.Kill(); }
                catch (InvalidOperationException) { }
                catch (System.ComponentModel.Win32Exception) { }
                throw new TimeoutException(arguments == "--check" ? "Acrobat is busy. Finish any pending dialogs and retry." : "Export timed out. Check the temporary folder at " + stage);
            }
            if (process.ExitCode != 0)
            {
                string detail = message.Wait(1000) ? message.Result.Trim() : "";
                if (process.ExitCode == 3) throw new TimeoutException(detail + " Check the temporary folder at " + stage);
                throw new IOException(detail.Length == 0 ? "Acrobat did not finish exporting the XML file." : detail);
            }
        }
    }

    string Run()
    {
        // COM can reuse the interactive Acrobat connection across threads in the same process.
        if (AcrobatDesktop.AcrobatOpen) RunWorker("--check", 10000);
        RunWorker(format == ExportFormat.TaggedPdf ? "--worker --tagged" : "--worker", 120000);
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

    static int Worker(ExportFormat? format)
    {
        Guid id;
        string input = Environment.GetEnvironmentVariable("ACROXML_SOURCE");
        string root = Environment.GetEnvironmentVariable("ACROXML_ROOT");
        if (String.IsNullOrWhiteSpace(input) || String.IsNullOrWhiteSpace(root)
            || !Guid.TryParseExact(Environment.GetEnvironmentVariable("ACROXML_JOB"), "N", out id)) return 2;
        try
        {
            var job = new ExportJob(input, root, id, format.GetValueOrDefault());
            if (format.HasValue) job.WriteXml();
            else job.CheckOpenDocuments();
            return 0;
        }
        catch (Exception ex)
        {
            WriteLine(Console.OpenStandardError(), ex.GetBaseException().Message);
            return ex is TimeoutException ? 3 : 1;
        }
    }

    [MTAThread]
    static int Main(string[] args)
    {
        if (args.Length == 1 && args[0] == "--check") return Worker(null);
        if (args.Length > 0 && args[0] == "--worker")
        {
            if (args.Length == 1) return Worker(ExportFormat.ExcelXml);
            if (args.Length == 2 && args[1] == "--tagged") return Worker(ExportFormat.TaggedPdf);
            return 2;
        }
        var format = ExportFormat.ExcelXml;
        bool interactive = args.Length == 0;
        int index = 0;
        string output = Path.Combine(Application.StartupPath, "XML_Output");
        if (interactive)
        {
            string[] selected = null;
            var pickerThread = new Thread(delegate() {
                Application.EnableVisualStyles();
                using (var dialog = new OpenFileDialog {
                    Multiselect = true, Filter = "PDF files (*.pdf)|*.pdf", Title = "Select PDFs to export as Microsoft Excel XML"
                })
                {
                    if (dialog.ShowDialog() == DialogResult.OK) selected = dialog.FileNames;
                }
            });
            pickerThread.SetApartmentState(ApartmentState.STA);
            pickerThread.Start();
            pickerThread.Join();
            if (selected == null) return 0;
            args = selected;
        }
        for (; index < args.Length; index++)
        {
            if (args[index] == "--silent") continue;
            if (args[index] == "--tagged") format = ExportFormat.TaggedPdf;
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
            WriteLine(Console.OpenStandardError(), usage);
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
        if (!interactive)
        {
            if (saved.Count > 0) WriteLine(Console.OpenStandardOutput(), String.Join(Environment.NewLine, saved));
            if (errors.Count > 0) WriteLine(Console.OpenStandardError(), String.Join(Environment.NewLine, errors));
        }
        else if (errors.Count > 0)
        {
            string summary = "Exported " + saved.Count + (saved.Count == 1 ? " file as " : " files as ") + FormatName(format) + ".";
            if (saved.Count > 0) summary += "\n" + String.Join("\n", saved.GetRange(0, Math.Min(4, saved.Count)));
            summary += "\n\nErrors (" + errors.Count + ")\n" +
                String.Join("\n", errors.GetRange(0, Math.Min(4, errors.Count)));
            MessageBox.Show(summary, "AcroXml", MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        return errors.Count == 0 ? 0 : 1;
    }
}
