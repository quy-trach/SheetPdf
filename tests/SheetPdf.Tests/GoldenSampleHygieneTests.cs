using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SheetPdf.Tests;

public sealed partial class GoldenSampleHygieneTests
{
    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    private static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private static readonly XNamespace Ep = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    [GeneratedRegex(@"[A-Za-z]:\\", RegexOptions.CultureInvariant)]
    private static partial Regex WindowsDrivePathRegex();

    private static string GetGoldenDirectory()
    {
        DirectoryInfo? dir = new(AppContext.BaseDirectory);
        while (dir is not null)
        {
            string candidate = Path.Combine(dir.FullName, "samples", "golden");
            if (Directory.Exists(candidate))
            {
                return candidate;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate samples/golden directory.");
    }

    [Fact]
    public void GoldenSamples_ExistAndContainZeroWorkstationOrCompanyMetadata()
    {
        string goldenDir = GetGoldenDirectory();
        string[] xlsxFiles = Directory.GetFiles(goldenDir, "*.xlsx", SearchOption.TopDirectoryOnly);

        Assert.Equal(3, xlsxFiles.Length);

        foreach (string filePath in xlsxFiles)
        {
            string fileName = Path.GetFileName(filePath);
            using ZipArchive zip = ZipFile.OpenRead(filePath);

            // 1. Verify docProps/core.xml ownership is strictly "Quy Doan"
            ZipArchiveEntry? coreEntry = zip.GetEntry("docProps/core.xml");
            Assert.NotNull(coreEntry);

            using (Stream coreStream = coreEntry.Open())
            {
                XDocument coreDoc = XDocument.Load(coreStream);
                string creator = coreDoc.Root?.Element(Dc + "creator")?.Value ?? string.Empty;
                string lastModifiedBy = coreDoc.Root?.Element(Cp + "lastModifiedBy")?.Value ?? string.Empty;

                Assert.Equal("Quy Doan", creator);
                Assert.Equal("Quy Doan", lastModifiedBy);
            }

            // 2. Verify docProps/app.xml has empty Company field
            ZipArchiveEntry? appEntry = zip.GetEntry("docProps/app.xml");
            Assert.NotNull(appEntry);

            using (Stream appStream = appEntry.Open())
            {
                XDocument appDoc = XDocument.Load(appStream);
                string company = appDoc.Root?.Element(Ep + "Company")?.Value ?? string.Empty;

                Assert.True(string.IsNullOrWhiteSpace(company),
                    $"Unexpected Company metadata '{company}' in {fileName}.");
            }

            // 3. Scan every XML & .rels part for leaked local file paths (x15ac:absPath, C:\, E:\, \\)
            foreach (ZipArchiveEntry entry in zip.Entries.Where(e =>
                e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            {
                using StreamReader reader = new(entry.Open(), Encoding.UTF8);
                string xmlText = reader.ReadToEnd();

                Assert.DoesNotContain("absPath", xmlText, StringComparison.OrdinalIgnoreCase);
                Assert.DoesNotContain(@"\\", xmlText, StringComparison.Ordinal);
                Assert.False(WindowsDrivePathRegex().IsMatch(xmlText),
                    $"Local Windows drive path detected inside {fileName} -> {entry.FullName}.");
            }

            // 4. Verify printerSettings (if present) contains no UNC paths or corporate printers
            foreach (ZipArchiveEntry entry in zip.Entries.Where(e =>
                e.FullName.StartsWith("xl/printerSettings/", StringComparison.OrdinalIgnoreCase)))
            {
                using MemoryStream ms = new();
                using (Stream s = entry.Open())
                {
                    s.CopyTo(ms);
                }

                string utf16Text = Encoding.Unicode.GetString(ms.ToArray());
                Assert.DoesNotContain(@"\\", utf16Text, StringComparison.Ordinal);
                Assert.Contains("Microsoft Print to PDF", utf16Text, StringComparison.Ordinal);
            }
        }
    }
}
