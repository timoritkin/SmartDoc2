using System.Runtime.Versioning;
using DocumentFormat.OpenXml.Packaging;
using SmartDoc.SnapshotPoc;

[assembly: SupportedOSPlatform("windows")]

Console.OutputEncoding = System.Text.Encoding.UTF8;

if (args.Contains("--self-test", StringComparer.OrdinalIgnoreCase))
{
    return RunSelfTest();
}

int intervalSeconds = 15;
string snapshotsRoot = Path.Combine(Environment.CurrentDirectory, "poc_snapshots");
string? watchFolder = null;

for (int i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--interval" when i + 1 < args.Length && int.TryParse(args[i + 1], out int sec) && sec > 0:
            intervalSeconds = sec;
            i++;
            break;
        case "--out" when i + 1 < args.Length:
            snapshotsRoot = args[++i];
            break;
        case "--watch" when i + 1 < args.Length:
            watchFolder = args[++i];
            break;
    }
}

Console.WriteLine("SmartDoc v2 - Phase 1 F8 Snapshot PoC");
Console.WriteLine("-------------------------------------");
Console.WriteLine($"Snapshot interval : {intervalSeconds}s");
Console.WriteLine($"Snapshots folder  : {Path.GetFullPath(snapshotsRoot)}");
Console.WriteLine($"Watched folder    : {(watchFolder is null ? "(all open .docx documents)" : Path.GetFullPath(watchFolder))}");
Console.WriteLine("Press 'q' + Enter (or Ctrl+C) to stop.");
Console.WriteLine();

using var monitor = new WordSnapshotMonitor(snapshotsRoot, TimeSpan.FromSeconds(intervalSeconds), watchFolder);
monitor.Log += msg => Console.WriteLine(msg);
monitor.Start();

while (true)
{
    var line = Console.ReadLine();
    if (line is null || line.Trim().Equals("q", StringComparison.OrdinalIgnoreCase))
        break;
}

monitor.Stop();
return 0;

static int RunSelfTest()
{
    string templatePath = Path.GetFullPath(@"..\..\template\Clalit mushlam template.docx");
    if (!File.Exists(templatePath))
    {
        templatePath = Path.GetFullPath(@"template\Clalit mushlam template.docx");
    }

    if (!File.Exists(templatePath))
    {
        Console.WriteLine($"Template not found for self-test: {templatePath}");
        return 1;
    }

    string tempOut = Path.Combine(Path.GetTempPath(), $"smartdoc_roundtrip_{Guid.NewGuid():N}.docx");
    try
    {
        string flatOpc;
        using (var src = WordprocessingDocument.Open(templatePath, false))
        {
            flatOpc = src.ToFlatOpcString();
        }

        using (var mem = WordprocessingDocument.FromFlatOpcString(flatOpc))
        using (var cloned = mem.Clone(tempOut))
        {
        }

        using var verify = WordprocessingDocument.Open(tempOut, false);
        int tables = verify.MainDocumentPart?.Document.Body?.Descendants<DocumentFormat.OpenXml.Wordprocessing.Table>().Count() ?? 0;
        int footers = verify.MainDocumentPart?.FooterParts.Count() ?? 0;
        int images = verify.MainDocumentPart?.ImageParts.Count() ?? 0;

        Console.WriteLine($"Self-test PASS: {new FileInfo(tempOut).Length:N0} bytes | Tables={tables}, Footers={footers}, Images={images}");
        return 0;
    }
    finally
    {
        if (File.Exists(tempOut)) File.Delete(tempOut);
    }
}
