namespace SheetPdf.Tests;

internal static class TestPaths
{
#if NET10_0_OR_GREATER
    private const string TargetFrameworkFolder = "net10.0";
#else
    private const string TargetFrameworkFolder = "net8.0";
#endif

    public static string GetVisualCheckDir(string repoRoot)
    {
        string dir = Path.Combine(repoRoot, "artifacts", "visual-check", TargetFrameworkFolder);
        Directory.CreateDirectory(dir);
        return dir;
    }

    public static string GetVisualCheckPath(string repoRoot, string fileName) =>
        Path.Combine(GetVisualCheckDir(repoRoot), fileName);
}
