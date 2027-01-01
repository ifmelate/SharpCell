using SharpCell.Xlsx;

namespace SharpCell.Tests.Xlsx;

public class XlsxLoadOptionsTests
{
    private sealed class ForwardOnly(byte[] data) : MemoryStream(data)
    {
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public long Consumed => base.Position;
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(7, count));
    }

    [Fact]
    public void Stream_is_left_open_and_only_one_extra_byte_is_read()
    {
        using var source = new TestXlsx().Sheet("S", "").Build();
        using var limited = new ForwardOnly(source.ToArray());
        var error = Assert.Throws<InvalidDataException>(() =>
            XlsxReader.Load(limited, new XlsxLoadOptions { MaxInputBytes = 100 }));
        Assert.Contains("100", error.Message);
        Assert.Equal(101, limited.Consumed);
        Assert.True(limited.CanRead);
        using var exact = new ForwardOnly(source.ToArray());
        var book = XlsxReader.Load(exact, new XlsxLoadOptions { MaxInputBytes = (int)source.Length });
        Assert.Single(book.Sheets);
        Assert.True(exact.CanRead);
    }

    [Fact]
    public void Path_load_applies_input_limit_and_closes_file()
    {
        var path = Path.GetTempFileName();
        try
        {
            using var source = new TestXlsx().Sheet("S", "").Build();
            File.WriteAllBytes(path, source.ToArray());
            Assert.Throws<InvalidDataException>(() => XlsxReader.Load(path, new XlsxLoadOptions { MaxInputBytes = 100 }));
            Assert.Single(XlsxReader.Load(path, new XlsxLoadOptions()).Sheets);
            using var exclusive = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Counts_records_across_sheets_and_bounds_shared_strings_and_zip_entries()
    {
        var file = new TestXlsx { SharedStrings = "<si><t>a</t></si><si><t>b</t></si>" }
            .Sheet("One", "<row><c/></row>").Sheet("Two", "<row><c><v>2</v></c></row>");
        void Reject(XlsxLoadOptions options, string reason)
        {
            using var stream = file.Build();
            var error = Assert.Throws<InvalidDataException>(() => XlsxReader.Load(stream, options));
            Assert.Contains(reason, error.Message, StringComparison.OrdinalIgnoreCase);
        }
        Reject(new() { MaxCells = 1 }, "cell");
        Reject(new() { MaxSheets = 1 }, "sheet");
        Reject(new() { MaxSharedStrings = 1 }, "shared string");
        Reject(new() { MaxEntries = 1 }, "entries");
        Reject(new() { MaxPartBytes = 100 }, "part");
        Reject(new() { MaxTotalBytes = 100 }, "package");
        using var exact = file.Build();
        var loaded = XlsxReader.Load(exact, new XlsxLoadOptions { MaxCells = 2, MaxSheets = 2, MaxSharedStrings = 2 });
        Assert.Equal(2, loaded.Sheets.Count);
    }

    [Fact]
    public void Carries_the_spill_budget_into_recalculation()
    {
        using var stream = new TestXlsx().Sheet("S", "<row><c cm='1'><f t='array' ref='A1'>SEQUENCE(4)</f></c></row>").Build();
        var book = XlsxReader.Load(stream, new XlsxLoadOptions { MaxSpillCells = 3 });
        book.Recalculate();
        Assert.Contains(book.Diagnostics, d => d.Kind == DiagnosticKind.LimitExceeded);
        Assert.Equal(CellValue.Empty, book["S"]["A4"].Value);
    }

    [Fact]
    public void Invalid_limits_are_rejected_before_reading()
    {
        using var stream = new ForwardOnly([1, 2]);
        Assert.Throws<ArgumentOutOfRangeException>(() => XlsxReader.Load(stream, new XlsxLoadOptions { MaxCells = -1 }));
        Assert.Equal(0, stream.Consumed);
    }
}
