using System.IO.Compression;
using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public class CliLoadTests
{
    [Fact]
    public void Every_cli_workbook_uses_the_bounded_loader()
    {
        var path = Path.GetTempFileName();
        try
        {
            string sample = SampleTests.BudgetPath;
            File.Copy(sample, path, true);
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
                for (int i = 0; i < new XlsxLoadOptions().MaxEntries; i++) zip.CreateEntry($"unused/{i}");
            Assert.Equal(2, Cli.Command.Run(["explain", path, "Budget!B6"], TextWriter.Null));
            Assert.Equal(2, Cli.Command.Run(["test", path, Path.ChangeExtension(sample, "cases.json")], TextWriter.Null));
            Assert.Equal(2, Cli.Command.Run(["diff", path, sample], TextWriter.Null));
            Assert.Equal(2, Cli.Command.Run(["diff", sample, path], TextWriter.Null));
        }
        finally { File.Delete(path); }
    }
}
