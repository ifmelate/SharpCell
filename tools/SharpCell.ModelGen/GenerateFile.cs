using SharpCell.Models;
using SharpCell.Xlsx;

namespace SharpCell.ModelGen;

internal static class GenerateFile
{
    internal static void Write(string workbook, string mapping, string destination)
    {
        if (!destination.EndsWith(".cs", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The generated file must end in .cs.");
        var book = XlsxReader.Load(workbook, new XlsxLoadOptions());
        var code = ModelGenerator.Generate(book, File.ReadAllText(mapping));
        using var stream = new FileStream(destination, FileMode.CreateNew, FileAccess.Write);
        using var writer = new StreamWriter(stream);
        writer.Write(code);
    }
}
