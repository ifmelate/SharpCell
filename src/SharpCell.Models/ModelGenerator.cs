using System.Text.Json;

namespace SharpCell.Models;

/// <summary>Generates a typed C# calculation API from an explicit workbook mapping.</summary>
public static class ModelGenerator
{
    /// <summary>
    /// Validate the mapping against a calculated copy of the workbook and return C# source.
    /// The JSON object specifies namespace, class, inputs and outputs. Each named member has
    /// a cell (Sheet!A1) and a type (number, text or boolean). Inputs must be writable scalar
    /// cells. Outputs must match the declared type. The original workbook is unchanged.
    /// </summary>
    /// <exception cref="JsonException">The mapping is not valid JSON.</exception>
    /// <exception cref="FormatException">The mapping is invalid or does not match the workbook.</exception>
    public static string Generate(Workbook template, string json)
    {
        ArgumentNullException.ThrowIfNull(template);
        using var document = JsonDocument.Parse(json);
        var root = Object(document.RootElement, "mapping", "namespace", "class", "inputs", "outputs");
        var ns = Text(root["namespace"], "namespace");
        foreach (var part in ns.Split('.')) Identifier(part);
        var name = Identifier(Text(root["class"], "class"));
        var copy = template.Clone();
        copy.Recalculate();
        if (copy.Diagnostics.Count != 0) throw new FormatException(copy.Diagnostics[0].ToString());
        var inputs = Members(copy, root["inputs"], true);
        var outputs = Members(copy, root["outputs"], false);
        if (outputs.Count == 0) throw new FormatException("At least one output is required.");
        return ModelSource.Render(ns, name, inputs, outputs);
    }

    private static List<Member> Members(Workbook book, JsonElement group, bool input)
    {
        var members = new List<Member>();
        var seen = new HashSet<(Worksheet, string)>();
        foreach (var (key, value) in Object(group, input ? "inputs" : "outputs"))
        {
            var name = Identifier(key);
            var fields = Object(value, name, "cell", "type");
            var reference = Text(fields["cell"], "cell");
            var cell = Resolve(book, reference);
            if (!seen.Add((cell.Worksheet, cell.Address))) throw new FormatException($"Duplicate cell {cell}.");
            var kind = Text(fields["type"], "type") switch
            {
                "number" => CellValueKind.Number,
                "text" => CellValueKind.Text,
                "boolean" => CellValueKind.Boolean,
                _ => throw new FormatException($"Unknown type for {name}. Use number, text or boolean.")
            };
            if (input && (cell.Formula is not null || cell.Precedents.Count != 0))
                throw new FormatException($"{cell} is a formula or spill result.");
            if (cell.Value.Kind != kind && !(input && cell.Value.Kind == CellValueKind.Empty))
                throw new FormatException($"{cell} expected {kind}, found {cell.Value.Kind}.");
            members.Add(new Member(name, cell.Worksheet.Name, cell.Address, kind));
        }
        return members;
    }

    private static Cell Resolve(Workbook book, string reference)
    {
        int split = reference.LastIndexOf('!');
        if (split <= 0) throw new FormatException("Expected Sheet!A1.");
        try { return book[reference[..split]][reference[(split + 1)..]]; }
        catch (Exception ex) when (ex is KeyNotFoundException or ArgumentException or FormatException)
        {
            throw new FormatException($"Invalid cell reference '{reference}'.", ex);
        }
    }

    private static Dictionary<string, JsonElement> Object(JsonElement value, string context, params string[] fields)
    {
        if (value.ValueKind != JsonValueKind.Object) throw new FormatException($"{context} must be an object.");
        var map = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        foreach (var item in value.EnumerateObject())
        {
            if (fields.Length != 0 && !fields.Contains(item.Name))
                throw new FormatException($"Unexpected field {item.Name} in {context}.");
            if (!map.TryAdd(item.Name, item.Value)) throw new FormatException($"Duplicate {item.Name} in {context}.");
        }
        foreach (var field in fields)
            if (!map.ContainsKey(field)) throw new FormatException($"Missing {field} in {context}.");
        return map;
    }

    private static string Text(JsonElement value, string key) => value.ValueKind == JsonValueKind.String
        ? value.GetString()! : throw new FormatException($"{key} must be a string.");

    private static string Identifier(string name)
    {
        // Uppercase ASCII excludes C# keywords. Reserve generated and inherited members.
        if (name.Length is 0 or > 128 || !char.IsAsciiLetterUpper(name[0]) ||
            name.Any(c => !char.IsAsciiLetterOrDigit(c) && c != '_') ||
            name is "Inputs" or "Outputs" or "Calculate" or "GetType" or "ToString" or "Equals"
                or "ReferenceEquals" or "GetHashCode" or "MemberwiseClone" or "Finalize")
            throw new FormatException($"Invalid or reserved C# name '{name}'.");
        return name;
    }
}

internal sealed record Member(string Name, string Sheet, string Address, CellValueKind Kind)
{
    internal string Type => Kind switch
    {
        CellValueKind.Number => "double",
        CellValueKind.Text => "string",
        CellValueKind.Boolean => "bool",
        _ => throw new InvalidOperationException()
    };

    internal string Cell => $"copy[{JsonSerializer.Serialize(Sheet)}][\"{Address}\"]";
}
