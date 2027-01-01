using System.Text.Json;

namespace SharpCell.Testing;

/// <summary>A named workbook scenario in the SharpCell CLI JSON format.</summary>
public sealed class ModelCase
{
    private readonly ModelTest test;
    internal (Workbook Book, IReadOnlyList<Mismatch> Failures) Evaluate() => test.Evaluate();

    private ModelCase(string name, ModelTest test) => (Name, this.test) = (name, test);

    /// <summary>The unique name in this case list.</summary>
    public string Name { get; }

    /// <summary>Read a nonempty array of named cases with expect, optional set and numeric tolerance.
    /// Each run uses the current contents of the supplied workbook as its baseline.</summary>
    public static IReadOnlyList<ModelCase> Read(Workbook template, string json)
    {
        ArgumentNullException.ThrowIfNull(template);
        using var doc = JsonDocument.Parse(json);
        if (doc.RootElement.ValueKind != JsonValueKind.Array || doc.RootElement.GetArrayLength() == 0)
            throw new FormatException("Expected a nonempty array of cases.");
        var cases = new List<ModelCase>();
        var names = new HashSet<string>();
        foreach (var item in doc.RootElement.EnumerateArray())
        {
            string? name = null;
            try
            {
                var fields = Fields(item);
                if (!fields.TryGetValue("name", out var field) || string.IsNullOrWhiteSpace(name = field.GetString()) || !names.Add(name))
                    throw new FormatException("Each case needs a unique nonempty name.");
                cases.Add(new ModelCase(name, Parse(template, fields)));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw new FormatException($"Case {cases.Count + 1} ({name}): {ex.Message}", ex);
            }
        }
        return cases;
    }

    /// <summary>Calculate an isolated workbook and return its mismatches. An empty list means the case passed.</summary>
    public IReadOnlyList<Mismatch> Run(CancellationToken cancellationToken = default)
    {
        try { return test.Run(cancellationToken); }
        catch (Exception ex) when (ex is not (OperationCanceledException or OutOfMemoryException))
        {
            throw new InvalidDataException($"{Name}: {ex.Message}", ex);
        }
    }

    private static Dictionary<string, JsonElement> Fields(JsonElement item)
    {
        var fields = new Dictionary<string, JsonElement>();
        foreach (var p in item.EnumerateObject())
        {
            if (p.Name is not ("name" or "set" or "expect" or "tolerance"))
                throw new FormatException($"Unknown field '{p.Name}'.");
            if (!fields.TryAdd(p.Name, p.Value)) throw new FormatException($"Duplicate field '{p.Name}'.");
        }
        return fields;
    }

    private static ModelTest Parse(Workbook book, Dictionary<string, JsonElement> fields)
    {
        var test = new ModelTest(book);
        var tolerance = fields.TryGetValue("tolerance", out var t) ? t.GetDouble() : 0;
        if (fields.TryGetValue("set", out var inputs))
            foreach (var p in inputs.EnumerateObject()) test.Set(p.Name, Value(p.Value));
        if (!fields.TryGetValue("expect", out var expectations) || !expectations.EnumerateObject().Any())
            throw new FormatException("At least one expectation is required.");
        foreach (var p in expectations.EnumerateObject())
            test.Expect(p.Name, Value(p.Value), tolerance);
        return test;
    }

    private static CellValue Value(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.Null => CellValue.Empty,
        JsonValueKind.True or JsonValueKind.False => value.GetBoolean(),
        JsonValueKind.String => value.GetString()!,
        JsonValueKind.Number when double.IsFinite(value.GetDouble()) => value.GetDouble(),
        JsonValueKind.Object when value.EnumerateObject().Count() == 1 &&
            value.TryGetProperty("error", out var error) &&
            ErrorKinds.TryParse(error.GetString(), out var kind) => CellValue.Error(kind),
        _ => throw new FormatException("Use a finite number, boolean, string, null or an Excel error object.")
    };
}
