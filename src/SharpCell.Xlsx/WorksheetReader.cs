using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using SharpCell.Evaluation;
using SharpCell.Parsing;

namespace SharpCell.Xlsx;

/// <summary>Streams the cells of one worksheet part into a sheet.</summary>
internal static class WorksheetReader
{
    // A parsed shared formula, or why it could not be parsed; every cell of the group uses it.
    private sealed record SharedFormula(FormulaNode? Node, string Text, string? Reason);

    internal struct CellXml
    {
        public string? Type;
        public int? Cm;
        public int? Vm;
        public int? Style;
        public string? FormulaType;
        public string? FormulaText;
        public string? FormulaRef;
        public string? SharedIndex;
        public string? Value;
        public string? InlineText;
        public List<(string Text, XElement? Properties)>? InlineRuns;
    }

    public static void Read(Package package, string part, Worksheet sheet, SavedCells saved)
    {
        var loader = new SheetLoader(sheet);
        var shared = new Dictionary<string, SharedFormula>(StringComparer.Ordinal);
        using var reader = package.OpenXml(part);
        var row = 0;
        var column = 0;
        var tableIds = new List<string>();
        var sheetViews = 0;
        var links = new List<HyperlinkElement>();
        var conditionalFormats = new List<(int Priority, Action<Worksheet> Add)>();
        var fitToPage = false;
        var richTexts = new List<(int Row, int Column, RichText Rich)>();
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }

            if (reader.LocalName == "row")
            {
                // Rows and cells may leave out their position; it then follows the previous one.
                row = reader.GetAttribute("r") is { } r ? ParseRow(r, part) : row + 1;
                column = 0;
                if (reader.GetAttribute("hidden") is "1" or "true")
                {
                    // A row without a number follows the previous one and may run past the sheet.
                    if (row > CellAddress.MaxRow)
                        throw new InvalidDataException($"A hidden row in '{part}' lies outside the sheet.");
                    sheet.SetRowHidden(row, true);
                }

                // Excel writes ht for rows grown to fit a larger font too, not only for customHeight.
                if (Size(reader.GetAttribute("ht"), MaxRowHeight) is { } height && row <= CellAddress.MaxRow)
                    sheet.SetRowHeight(row, height);
                if (reader.GetAttribute("customFormat") is "1" or "true" && row <= CellAddress.MaxRow)
                    ReadLineStyle(reader.GetAttribute("s"), saved, sheet, rows: true, row);
                if (row <= CellAddress.MaxRow)
                    ReadOutline(reader, sheet, rows: true, row);
                reader.Read();
                continue;
            }

            // Only the sheet's own element: newer rules (x14) in the extension list stay as the file has them.
            if (reader.Depth == 1 && reader.LocalName == "dataValidations")
            {
                ValidationElements.Read((XElement)XNode.ReadFrom(reader), sheet);
                continue;
            }

            if (reader.Depth == 1 && reader.LocalName == "conditionalFormatting")
            {
                conditionalFormats.AddRange(ConditionalFormatElements.Read((XElement)XNode.ReadFrom(reader), saved.Dxfs));
                continue;
            }

            if (reader.Depth == 1 && reader.LocalName == "autoFilter")
            {
                FilterElements.Read((XElement)XNode.ReadFrom(reader), sheet);
                continue;
            }

            if (reader.Depth == 2 && reader.LocalName == "tabColor")
            {
                sheet.TabColor = saved.Color((XElement)XNode.ReadFrom(reader));
                continue;
            }

            if (reader.Depth == 1 && reader.LocalName == "sheetProtection")
            {
                ProtectionElements.Read((XElement)XNode.ReadFrom(reader), sheet);
                continue;
            }

            if (reader.Depth == 2 && reader.LocalName == "outlinePr")
            {
                sheet.OutlineSummaryBelow = reader.GetAttribute("summaryBelow") is not ("0" or "false");
                sheet.OutlineSummaryRight = reader.GetAttribute("summaryRight") is not ("0" or "false");
            }

            if (reader.Depth == 2 && reader.LocalName == "pageSetUpPr")
                fitToPage = reader.GetAttribute("fitToPage") is "1" or "true";

            if (reader.Depth == 1 && reader.LocalName == "headerFooter")
            {
                ReadHeaderFooter((XElement)XNode.ReadFrom(reader), sheet);
                continue;
            }

            // Page breaks: a break's id is the last row (or column) before it.
            if (reader.Depth == 1 && reader.LocalName is "rowBreaks" or "colBreaks")
            {
                var rows = reader.LocalName == "rowBreaks";
                var breaks = ((XElement)XNode.ReadFrom(reader)).Elements().Where(e => e.Name.LocalName == "brk")
                    .Select(b => int.TryParse((string?)b.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id + 1 : 0).ToList();
                sheet.LoadPageBreaks(rows ? breaks : [], rows ? [] : breaks);
                continue;
            }

            if (reader.Depth == 1)
            {
                switch (reader.LocalName)
                {
                    case "pageMargins":
                        if (PageMarginsOf(reader) is { } margins)
                            sheet.PageMargins = margins;
                        break;
                    case "pageSetup":
                        ReadPageSetup(reader, sheet, fitToPage);
                        break;
                    case "sheetPr":
                        if (reader.GetAttribute("filterMode") is "1" or "true")
                            sheet.FilterMode = true;
                        break;
                    case "sheetFormatPr":
                        sheet.DefaultColumnWidth = Size(reader.GetAttribute("defaultColWidth"), MaxColumnWidth);
                        sheet.DefaultRowHeight = Size(reader.GetAttribute("defaultRowHeight"), MaxRowHeight);
                        break;
                }
            }

            // Only the first view counts: further ones belong to other windows on the workbook.
            if (reader.Depth == 2 && reader.LocalName == "sheetView")
            {
                if (++sheetViews == 1 && reader.GetAttribute("showGridLines") is "0" or "false")
                    sheet.ShowGridlines = false;
                reader.Read();
                continue;
            }

            if (reader.Depth == 3 && reader.LocalName == "pane" && sheetViews == 1)
            {
                // In a frozen pane the splits count rows and columns; in a plain split they are twips.
                if (reader.GetAttribute("state") is "frozen" or "frozenSplit")
                {
                    sheet.FrozenColumns = Count(reader.GetAttribute("xSplit"), CellAddress.MaxColumn);
                    sheet.FrozenRows = Count(reader.GetAttribute("ySplit"), CellAddress.MaxRow);
                }
                reader.Read();
                continue;
            }

            // Column sizes and merged cells only change how the sheet is shown: anything broken in
            // them is skipped rather than refusing the file.
            if (reader.Depth == 2 && reader.LocalName == "col")
            {
                ReadColumns(reader, sheet, saved);
                reader.Read();
                continue;
            }

            if (reader.Depth == 2 && reader.LocalName == "mergeCell")
            {
                if (reader.GetAttribute("ref") is { } merged && ReferenceSyntax.TryParseA1Area(merged, new CellAddress(1, 1), out var parsedArea))
                {
                    var area = Area.Resolve(parsedArea, new CellAddress(1, 1));
                    if (!area.IsSingleCell)
                        sheet.TryMerge(area);
                }
                reader.Read();
                continue;
            }

            if (reader.Depth == 2 && reader.LocalName == "hyperlink")
            {
                links.Add(HyperlinkElement.Read(reader));
                reader.Read();
                continue;
            }

            if (reader.LocalName == "tablePart")
            {
                tableIds.Add(WorkbookReader.RelationshipId(reader) ?? throw new InvalidDataException($"A table part of '{part}' has no relationship id."));
                reader.Read();
                continue;
            }

            if (reader.LocalName != "c")
            {
                reader.Read();
                continue;
            }

            if (reader.GetAttribute("r") is { } address)
            {
                if (!CellAddress.TryParse(address, out var parsed))
                    throw new InvalidDataException($"Cell reference '{address}' in '{part}' is not valid.");
                row = parsed.Row;
                column = parsed.Column;
            }
            else
            {
                column++;
                if (row is < 1 or > CellAddress.MaxRow || column > CellAddress.MaxColumn)
                    throw new InvalidDataException($"A cell in '{part}' lies outside the sheet.");
            }

            package.CountCell();
            var cell = ReadCell(reader);
            var origin = new CellAddress(row, column);
            if (sheet.Store.Get(row, column) is not null)
                throw new InvalidDataException($"Cell {sheet.Name}!{origin} appears twice in '{part}'.");
            var cached = SavedValue(cell, saved, sheet, origin);
            if (cell.FormulaType != "dataTable" && (cell.FormulaText is { Length: > 0 } || cell.FormulaType == "shared"))
                LoadFormula(loader, cell, origin, cached, saved.Metadata, shared);
            else
            {
                loader.SetValue(row, column, cached);
                if (SavedRich(cell, saved) is { } rich)
                    richTexts.Add((row, column, rich));
            }

            // A style the styles part does not have (or no styles part) leaves the cell General with
            // the default style: a style only changes how a cell is shown, so it never stops a file
            // from loading. A cell with the default style keeps none of its own, unless its row or
            // column has a style: the cell's own Normal then still shows instead.
            if ((cell.Style ?? 0) is var style && style < saved.Styles.Count)
            {
                var xf = saved.Styles[style];
                if (xf.Format is { } format)
                    sheet.SetFormat(row, column, format);
                // Only a style unlike the one its row or column gives it is the cell's own; General
                // of its own in a formatted row or column needs one too.
                if (xf.Style != (sheet.ShownStyleAt(row, column) ?? sheet.Workbook.DefaultStyle)
                    || (xf.Format is null && sheet.ShownFormatAt(row, column) is not null))
                    sheet.SetStyle(row, column, xf.Style);
            }
        }

        loader.Complete();

        // Fit to page with no pageSetup element fits to one page each way, its defaults.
        if (fitToPage && sheet.FitToPages is null)
            sheet.FitToPages = new PageFit(1, 1);
        foreach (var (richRow, richColumn, rich) in richTexts)
        {
            if (sheet.Store.Get(richRow, richColumn) is { FormulaText: null } data && data.Value.Kind == CellValueKind.Text)
                data.Rich = rich;
        }

        // Rules go in priority order; OrderBy keeps the file's order for equal priorities.
        foreach (var (_, add) in conditionalFormats.OrderBy(rule => rule.Priority))
            add(sheet);
        if (links.Count > 0)
            ReadHyperlinks(package, part, sheet, links);
        if (tableIds.Count > 0)
            ReadTables(package, part, sheet, tableIds);
    }

    // Like column sizes, links only decorate cells: one that is damaged is skipped, never a reason to refuse the file.
    private static void ReadHyperlinks(Package package, string part, Worksheet sheet, List<HyperlinkElement> links)
    {
        var relationships = links.Exists(link => link.RelationshipId is not null)
            ? package.ReadRelationships(part, includeExternal: true)
            : new Dictionary<string, Relationship>();
        foreach (var modelled in HyperlinkElements.Classify(links, relationships))
        {
            if (modelled is not { } link)
                continue;
            for (var row = link.Area.FirstRow; row <= link.Area.LastRow; row++)
                for (var column = link.Area.FirstColumn; column <= link.Area.LastColumn; column++)
                    sheet.SetHyperlink(row, column, link.Link);
        }
    }

    // Margins only change how the sheet prints: ones Excel would not take are skipped.
    private static void ReadPageSetup(XmlReader reader, Worksheet sheet, bool fitToPage)
    {
        if (reader.GetAttribute("orientation") == "landscape")
            sheet.PageOrientation = PageOrientation.Landscape;
        if (Count(reader.GetAttribute("paperSize")) is >= 1 and var paper)
            sheet.PaperSize = (PaperSize)paper;
        if (Count(reader.GetAttribute("scale")) is { } scale)
            sheet.LoadPrintScale(scale);
        if (fitToPage)
            sheet.FitToPages = new PageFit(Math.Min(Count(reader.GetAttribute("fitToWidth")) ?? 1, 32767), Math.Min(Count(reader.GetAttribute("fitToHeight")) ?? 1, 32767));

        static int? Count(string? text) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : null;
    }

    // A different first or even page shows only what the file gives it: a missing element is blank
    // there. One the same as the odd page's is read as none of its own, the model's null.
    private static void ReadHeaderFooter(XElement element, Worksheet sheet)
    {
        var oddEven = (string?)element.Attribute("differentOddEven") is "1" or "true";
        var first = (string?)element.Attribute("differentFirst") is "1" or "true";
        string[] names = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"];
        var texts = names.Select(name => element.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value).ToArray();
        for (var i = 0; i < names.Length; i++)
        {
            if (i < 2)
            {
                if (texts[i] is { } odd)
                    sheet.LoadHeaderFooter(i, HeaderFooter.Parse(odd));
            }
            else if ((i < 4 ? oddEven : first) && (texts[i] ?? "") != (texts[i % 2] ?? ""))
            {
                sheet.LoadHeaderFooter(i, HeaderFooter.Parse(texts[i] ?? ""));
            }
        }
    }

    private static PageMargins? PageMarginsOf(XmlReader reader)
    {
        var normal = PageMargins.Normal;
        double Margin(string name, double fallback) =>
            double.TryParse(reader.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : fallback;
        try
        {
            return new PageMargins(Margin("left", normal.Left), Margin("right", normal.Right), Margin("top", normal.Top),
                Margin("bottom", normal.Bottom), Margin("header", normal.Header), Margin("footer", normal.Footer));
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    private const double MaxColumnWidth = 255;
    private const double MaxRowHeight = 409;

    private static void ReadColumns(XmlReader reader, Worksheet sheet, SavedCells saved)
    {
        if (!int.TryParse(reader.GetAttribute("min"), NumberStyles.None, CultureInfo.InvariantCulture, out var min)
            || !int.TryParse(reader.GetAttribute("max"), NumberStyles.None, CultureInfo.InvariantCulture, out var max)
            || min < 1 || max > CellAddress.MaxColumn || min > max)
            return;

        var width = Size(reader.GetAttribute("width"), MaxColumnWidth);
        var hidden = reader.GetAttribute("hidden") is "1" or "true";
        var style = reader.GetAttribute("style");
        for (var column = min; column <= max; column++)
        {
            if (width is not null)
                sheet.SetColumnWidth(column, width);
            ReadLineStyle(style, saved, sheet, rows: false, column);
            ReadOutline(reader, sheet, rows: false, column);
            if (hidden)
                sheet.SetColumnHidden(column, true);
        }
    }

    private static void ReadOutline(XmlReader reader, Worksheet sheet, bool rows, int index) =>
        sheet.LoadOutline(rows, index,
            int.TryParse(reader.GetAttribute("outlineLevel"), NumberStyles.None, CultureInfo.InvariantCulture, out var level) ? level : 0,
            reader.GetAttribute("collapsed") is "1" or "true");

    // A row's or column's style index (none for index 0 or one the file lacks): its look and its
    // number format. A format on the default look is the format alone.
    private static void ReadLineStyle(string? index, SavedCells saved, Worksheet sheet, bool rows, int at)
    {
        if (!int.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out var s) || s <= 0 || s >= saved.Styles.Count)
            return;
        var xf = saved.Styles[s];
        if (xf.Format is { } format)
            sheet.LoadLineFormat(rows, at, format);
        if (xf.Format is null || xf.Style != sheet.Workbook.DefaultStyle)
        {
            if (rows)
                sheet.SetRowStyle(at, xf.Style);
            else
                sheet.SetColumnStyle(at, xf.Style);
        }
    }

    // A whole count of frozen rows or columns that leaves some to scroll; 0 for anything else.
    private static int Count(string? text, int max) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var count)
        && count >= 0 && count < max && count == Math.Floor(count) ? (int)count : 0;

    // A size within Excel's limits, or null for one that is missing or is not.
    private static double? Size(string? text, double max) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size >= 0 && size <= max ? size : null;

    private static void ReadTables(Package package, string part, Worksheet sheet, List<string> ids)
    {
        var relationships = package.ReadRelationships(part);
        foreach (var id in ids)
        {
            if (!relationships.TryGetValue(id, out var relationship) || !relationship.Is("table") || !package.Exists(relationship.Target))
                throw new InvalidDataException($"Table part '{id}' of '{part}' is missing.");
            var table = TableReader.Read(package, relationship.Target);
            if (table.Filtered)
                sheet.FilterMode = true;
            try
            {
                sheet.AddTable(table.Name, table.Area, table.HasHeaderRow, table.HasTotalsRow, table.Columns);
            }
            catch (ArgumentException ex)
            {
                throw new InvalidDataException($"Table '{table.Name}' in '{relationship.Target}' is not valid: {ex.Message}", ex);
            }
        }
    }

    private static void LoadFormula(SheetLoader loader, CellXml cell, CellAddress origin, CellValue cached, CellMetadata? metadata,
        Dictionary<string, SharedFormula> shared)
    {
        SharedFormula formula;
        if (cell.FormulaType == "shared" && cell.SharedIndex is { } index)
        {
            if (cell.FormulaText is { Length: > 0 } text)
                shared[index] = formula = Parse(text, origin);
            else if (!shared.TryGetValue(index, out formula!))
                formula = new SharedFormula(null, "", $"Shared formula {index} has no master cell.");
        }
        else if (cell.FormulaText is { Length: > 0 } text)
        {
            formula = Parse(text, origin);
        }
        else
        {
            loader.SetValue(origin.Row, origin.Column, cached);
            return;
        }

        if (formula.Node is null)
        {
            loader.SetUnsupportedFormula(origin.Row, origin.Column, formula.Text, formula.Reason!, cached);
            return;
        }

        var dynamic = cell.Cm is { } cm && (metadata?.IsDynamicArray(cm) ?? true);
        if (cell.FormulaType == "array")
        {
            var area = ParseArea(cell.FormulaRef, origin);

            // An array formula fills its whole area on every calculation, so its area counts against
            // the workbook's spill budget; one that does not fit is not calculated.
            if (!loader.SetFormula(origin.Row, origin.Column, formula.Node,
                    dynamic ? LoadedFormulaKind.Dynamic : LoadedFormulaKind.Array, area, cached))
            {
                loader.SetUnsupportedFormula(origin.Row, origin.Column, formula.Text,
                    $"The array formula covers {area.CellCount} cells, more than this workbook's spill budget leaves.", cached);
            }
        }
        else
        {
            loader.SetFormula(origin.Row, origin.Column, formula.Node,
                dynamic ? LoadedFormulaKind.Dynamic : LoadedFormulaKind.Legacy, null, cached);
        }
    }

    private static SharedFormula Parse(string text, CellAddress origin)
    {
        if (FormulaText.ReferencesOtherWorkbook(text))
            return new SharedFormula(null, text, FormulaText.ExternalReason);
        try
        {
            return new SharedFormula(FormulaParser.Parse("=" + text, origin), text, null);
        }
        catch (FormulaParseException ex)
        {
            return new SharedFormula(null, text, FormulaText.ParseFailure(ex));
        }
    }

    // Reads one <c> element and leaves the reader after it.
    internal static CellXml ReadCell(XmlReader reader)
    {
        var cell = new CellXml
        {
            Type = reader.GetAttribute("t"),
            Cm = int.TryParse(reader.GetAttribute("cm"), NumberStyles.None, CultureInfo.InvariantCulture, out var cm) ? cm : null,
            Vm = int.TryParse(reader.GetAttribute("vm"), NumberStyles.None, CultureInfo.InvariantCulture, out var vm) ? vm : null,
            Style = int.TryParse(reader.GetAttribute("s"), NumberStyles.None, CultureInfo.InvariantCulture, out var s) ? s : null,
        };
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return cell;
        }

        var depth = reader.Depth;
        reader.Read();
        while (!(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth) && !reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }

            switch (reader.LocalName)
            {
                case "f":
                    cell.FormulaType = reader.GetAttribute("t");
                    cell.FormulaRef = reader.GetAttribute("ref");
                    cell.SharedIndex = reader.GetAttribute("si");
                    cell.FormulaText = reader.ReadElementContentAsString();
                    break;
                case "v":
                    cell.Value = reader.ReadElementContentAsString();
                    break;
                case "is":
                    cell.InlineText = XmlText.ReadStringItem(reader, out cell.InlineRuns);
                    break;
                default:
                    reader.Skip();
                    break;
            }
        }

        reader.Read();
        return cell;
    }

    /// <summary>The rich text runs a file saved in a constant's text, inline or shared; null for plain text.</summary>
    internal static RichText? SavedRich(CellXml cell, SavedCells saved)
    {
        if (cell.FormulaText is { Length: > 0 } || cell.FormulaType is not null)
            return null;
        if (cell.Type == "inlineStr")
            return saved.Rich(cell.InlineRuns);
        return cell.Type == "s" && int.TryParse(cell.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var index) ? saved.SharedRich(index) : null;
    }

    /// <summary>The value a file saved in a cell, the newer errors (#SPILL!, #CALC!) included.</summary>
    internal static CellValue SavedValue(CellXml cell, SavedCells saved, Worksheet sheet, CellAddress origin)
    {
        var cached = CachedValue(cell, saved.SharedStrings, sheet.Workbook.DateSystem, sheet, origin);
        if (cached.IsError && cell.Vm is { } vm && saved.Metadata?.RichError(vm) is { } richError)
            cached = CellValue.Error(richError);
        return cached;
    }

    private static CellValue CachedValue(CellXml cell, IReadOnlyList<string> sharedStrings, DateSystem dateSystem, Worksheet sheet, CellAddress origin)
    {
        if (cell.Type == "inlineStr")
            return cell.InlineText is { } inline ? CellValue.Text(inline) : CellValue.Empty;
        if (cell.Value is not { } text)
            return CellValue.Empty;

        switch (cell.Type)
        {
            case "s":
                if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < sharedStrings.Count)
                    return CellValue.Text(sharedStrings[index]);
                throw Invalid(sheet, origin, $"shared string index '{text}' does not exist");
            case "str":
                return CellValue.Text(XmlText.Decode(text));
            case "b":
                return text.Trim() switch
                {
                    "1" or "true" => CellValue.True,
                    "0" or "false" => CellValue.False,
                    _ => throw Invalid(sheet, origin, $"'{text}' is not a boolean"),
                };
            case "e":
                // Errors newer than SharpCell knows (#BLOCKED!, #CONNECT!, ...) read as #VALUE!.
                return CellValue.Error(ErrorKinds.TryParse(text.Trim(), out var error) ? error : ErrorKind.Value);
            case "d":
                if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date))
                    return CellValue.Number(DateSerial.FromDateTime(date, dateSystem));
                throw Invalid(sheet, origin, $"'{text}' is not a date");
            default:
                if (text.Length == 0)
                    return CellValue.Empty;
                if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
                    return CellValue.Number(number);
                throw Invalid(sheet, origin, $"'{text}' is not a number");
        }
    }

    // The area of an array formula starts at its own cell; anything else is taken as just that cell.
    private static Area ParseArea(string? reference, CellAddress origin)
    {
        var single = Area.Cell(origin.Row, origin.Column);
        if (reference is null)
            return single;

        var colon = reference.IndexOf(':');
        var firstText = colon < 0 ? reference.AsSpan() : reference.AsSpan(0, colon);
        var lastText = colon < 0 ? reference.AsSpan() : reference.AsSpan(colon + 1);
        if (!CellAddress.TryParse(firstText, out var first) || !CellAddress.TryParse(lastText, out var last)
            || first.Row != origin.Row || first.Column != origin.Column || last.Row < first.Row || last.Column < first.Column)
            return single;

        return new Area(first.Row, first.Column, last.Row, last.Column);
    }

    private static int ParseRow(string text, string part)
    {
        if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var row) && row is >= 1 and <= CellAddress.MaxRow)
            return row;
        throw new InvalidDataException($"Row number '{text}' in '{part}' is not valid.");
    }

    private static InvalidDataException Invalid(Worksheet sheet, CellAddress origin, string problem) =>
        new($"Cell {sheet.Name}!{origin}: {problem}.");
}
