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
}
