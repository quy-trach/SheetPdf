using System.Reflection;

namespace SheetPdf.Tests;

public sealed class ArchitectureTests
{
    [Fact]
    public void SheetPdfAssembly_HasZeroExternalDependencies()
    {
        Assembly assembly = typeof(SheetPdfInfo).Assembly;
        AssemblyName[] referenced = assembly.GetReferencedAssemblies();

        List<string> externalDependencies = referenced
            .Select(a => a.Name ?? string.Empty)
            .Where(name =>
                !name.Equals("System.Runtime", StringComparison.Ordinal) &&
                !name.StartsWith("System.", StringComparison.Ordinal) &&
                !name.Equals("netstandard", StringComparison.Ordinal) &&
                !name.Equals("mscorlib", StringComparison.Ordinal))
            .ToList();

        Assert.Empty(externalDependencies);
    }

    [Fact]
    public void PublicApi_IsContainedInRootSheetPdfNamespace()
    {
        // Keep public APIs narrow: callers should only see clean facades in namespace SheetPdf,
        // never internal OpenXml, Template, Bridge, or Pdf implementation types.
        Assembly assembly = typeof(SheetPdfInfo).Assembly;

        List<string> leakedTypes = assembly.GetExportedTypes()
            .Where(t => !string.Equals(t.Namespace, "SheetPdf", StringComparison.Ordinal))
            .Select(t => t.FullName ?? t.Name)
            .ToList();

        Assert.Empty(leakedTypes);
    }

    [Fact]
    public void InternalLayers_FollowOneWayDependencyRules()
    {
        // Enforce a strict one-way dependency graph before splitting large internal files:
        // foundation codecs (OpenXml, Pdf, Pdf.Fonts) must stay independent, while higher layers
        // (Template, Bridge) may depend only downward on OpenXml (and public SheetPdf facades).
        Dictionary<string, HashSet<string>> allowedDependencies = new(StringComparer.Ordinal)
        {
            ["SheetPdf.OpenXml"] = new(StringComparer.Ordinal),
            ["SheetPdf.Pdf"] = new(StringComparer.Ordinal),
            ["SheetPdf.Pdf.Fonts"] = new(StringComparer.Ordinal),
            ["SheetPdf.Template"] = new(StringComparer.Ordinal) { "SheetPdf.OpenXml" },
            ["SheetPdf.Bridge"] = new(StringComparer.Ordinal) { "SheetPdf.OpenXml" }
        };

        string srcDir = Path.Combine(FindRepositoryRoot(), "src", "SheetPdf");
        List<string> violations = [];

        foreach (string file in Directory.EnumerateFiles(srcDir, "*.cs", SearchOption.AllDirectories))
        {
            string relativePath = Path.GetRelativePath(srcDir, file).Replace('\\', '/');
            if (relativePath.StartsWith("bin/", StringComparison.OrdinalIgnoreCase) ||
                relativePath.StartsWith("obj/", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            string[] lines = File.ReadAllLines(file);
            string? declaredNamespace = lines
                .Select(l => l.Trim())
                .FirstOrDefault(l => l.StartsWith("namespace ", StringComparison.Ordinal) && l.EndsWith(';'))
                ?[("namespace ".Length)..^1];

            // Public facade files live in root "SheetPdf" and are allowed to coordinate internal layers.
            if (string.IsNullOrEmpty(declaredNamespace) ||
                string.Equals(declaredNamespace, "SheetPdf", StringComparison.Ordinal))
            {
                continue;
            }

            if (!allowedDependencies.TryGetValue(declaredNamespace, out HashSet<string>? allowed))
            {
                violations.Add($"{relativePath}: unregistered internal namespace '{declaredNamespace}'.");
                continue;
            }

            foreach (string rawLine in lines)
            {
                string line = rawLine.Trim();
                if (line.Length == 0 ||
                    line.StartsWith("//", StringComparison.Ordinal) ||
                    line.StartsWith("namespace ", StringComparison.Ordinal))
                {
                    continue;
                }

                if (line.StartsWith("using ", StringComparison.Ordinal))
                {
                    if (line.StartsWith("using SheetPdf.", StringComparison.Ordinal) && line.EndsWith(';'))
                    {
                        string target = line["using ".Length..^1];
                        if (!string.Equals(target, declaredNamespace, StringComparison.Ordinal) &&
                            !allowed.Contains(target))
                        {
                            violations.Add($"{relativePath} ({declaredNamespace}) must not depend on '{target}'.");
                        }
                    }

                    continue;
                }

                foreach (string layer in allowedDependencies.Keys)
                {
                    if (string.Equals(layer, declaredNamespace, StringComparison.Ordinal) ||
                        allowed.Contains(layer))
                    {
                        continue;
                    }

                    // Avoid flagging "SheetPdf.Pdf." when a file in "SheetPdf.Pdf.Fonts" qualifies its own namespace.
                    if (declaredNamespace.StartsWith(layer + ".", StringComparison.Ordinal) &&
                        line.Contains(declaredNamespace + ".", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    if (line.Contains(layer + ".", StringComparison.Ordinal))
                    {
                        violations.Add($"{relativePath} ({declaredNamespace}) directly references forbidden layer '{layer}'.");
                    }
                }
            }
        }

        Assert.Empty(violations);
    }

    private static string FindRepositoryRoot()
    {
        DirectoryInfo? current = new(AppContext.BaseDirectory);
        while (current is not null)
        {
            if (File.Exists(Path.Combine(current.FullName, "SheetPdf.sln")))
            {
                return current.FullName;
            }

            current = current.Parent;
        }

        throw new InvalidOperationException("Could not locate SheetPdf.sln from test output directory.");
    }
}
