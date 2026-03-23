using System.Runtime.InteropServices;

if (args.Length == 0 || args[0] is "-h" or "--help")
{
    Console.WriteLine("Usage: pptx-meiryo <input.pptx> [--output <out.pptx>] [--no-backup]");
    return 1;
}

string inputArg = args[0];
string? outputArg = null;
bool noBackup = false;

for (int i = 1; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--output" or "-o" when i + 1 < args.Length:
            outputArg = args[++i];
            break;
        case "--no-backup":
            noBackup = true;
            break;
    }
}

string inputPath = ResolveWindowsPath(inputArg);
string outputPath = outputArg is not null ? ResolveWindowsPath(outputArg) : inputPath;

if (!inputPath.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine($"Error: File must be a .pptx file: {inputPath}");
    return 1;
}
if (!File.Exists(inputPath))
{
    Console.Error.WriteLine($"Error: File not found: {inputPath}");
    return 1;
}

if (!noBackup && outputPath.Equals(inputPath, StringComparison.OrdinalIgnoreCase))
{
    string backup = inputPath + ".bak";
    File.Copy(inputPath, backup, overwrite: true);
    Console.WriteLine($"Backup: {backup}");
}

dynamic? app = null;
dynamic? prs = null;
try
{
    var type = Type.GetTypeFromProgID("PowerPoint.Application")
        ?? throw new InvalidOperationException("PowerPoint がインストールされていません。");
    app = Activator.CreateInstance(type)!;

    // WithWindow: 0 = msoFalse (ウィンドウなしで開く)
    prs = app.Presentations.Open(inputPath, 0, 0, 0);

    Patcher.PatchAll(prs);

    if (outputPath.Equals(inputPath, StringComparison.OrdinalIgnoreCase))
        prs.Save();
    else
        prs.SaveAs(outputPath);

    Console.WriteLine($"Done: {outputPath}");
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine($"Error: {ex.Message}");
    return 1;
}
finally
{
    if (prs is not null) { try { prs.Close(); } catch { } Marshal.ReleaseComObject(prs); }
    if (app is not null) { try { app.Quit(); } catch { } Marshal.ReleaseComObject(app); }
}

static string ResolveWindowsPath(string path)
{
    // WSLパス: /mnt/c/Users/... → C:\Users\...
    if (path.StartsWith("/mnt/") && path.Length > 6 && path[6] == '/')
    {
        char drive = char.ToUpper(path[5]);
        string rest = path[6..].Replace('/', '\\');
        return $"{drive}:{rest}";
    }
    // スラッシュ区切りWindowsパス: C:/Users/... → C:\Users\...
    if (path.Length > 2 && path[1] == ':')
        return path.Replace('/', '\\');
    return path;
}
