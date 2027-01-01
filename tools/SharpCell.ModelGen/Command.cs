namespace SharpCell.ModelGen;

internal static class Command
{
    public static int Main(string[] args) => Run(args, Console.Error);

    internal static int Run(string[] args, TextWriter errors)
    {
        if (args.Length != 3)
        {
            errors.WriteLine("Usage: SharpCell.ModelGen <workbook.xlsx> <mapping.json> <output.cs>");
            return args is ["--help"] or ["-h"] ? 0 : 2;
        }
        try
        {
            GenerateFile.Write(args[0], args[1], args[2]);
            return 0;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            errors.WriteLine(string.Concat(ex.Message.Select(c => char.IsControl(c) ? ' ' : c)));
            return 2;
        }
    }
}
