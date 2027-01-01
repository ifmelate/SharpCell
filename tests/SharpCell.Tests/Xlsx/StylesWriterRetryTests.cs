using SharpCell.Xlsx;

namespace SharpCell.Tests.Xlsx;

public class StylesWriterRetryTests
{
    [Fact]
    public void Failed_validation_does_not_publish_a_partially_loaded_style_sheet()
    {
        using var stream = new TestXlsx { Styles = "<styleSheet/>" }.Sheet("S", "").Build();
        using var package = Package.Open(stream, XlsxLimits.Default);
        var edit = new PackageEdit(package);
        var writer = StylesWriter.Open(edit, "xl/workbook.xml", package.ReadRelationships("xl/workbook.xml"));
        Assert.Throws<InvalidDataException>(() => writer.DxfAt(0));
        Assert.Throws<InvalidDataException>(() => writer.DxfAt(0));
        edit.Parts["xl/styles.xml"] = "<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>"u8.ToArray();
        Assert.Null(writer.DxfAt(0));
        Assert.True(writer.XfFor(0, CellStyle.Default, "General") >= 0);
    }
}
