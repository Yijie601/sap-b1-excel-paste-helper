using System.Text.Json;
using System.Text.RegularExpressions;

namespace SapB1ExcelHelper.Services;

/// <summary>A supplier the user picked in SAP's list for one Excel supplier text.</summary>
public sealed record SupplierChoice(string ExcelText, string Code, string Name, DateTime ChosenAt);

/// <summary>
/// Remembers which SAP supplier the user chose when the Excel supplier text
/// matched several suppliers, so the next invoice with the same text goes
/// straight to that supplier code. Stored in Config\supplier_choices.json.
/// Safe to use from the UI thread and the SAP worker thread.
/// </summary>
public sealed class SupplierChoiceStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true
    };

    private readonly object _sync = new();
    private readonly string _filePath;
    private Dictionary<string, SupplierChoice>? _choices;

    public SupplierChoiceStore(string? filePath = null)
    {
        _filePath = filePath ?? AppPaths.SupplierChoicesFile;
    }

    /// <summary>"  sin   hwa " and "SIN HWA" are the same supplier text.</summary>
    public static string Normalize(string excelText) =>
        Regex.Replace(excelText.Trim(), @"\s+", " ").ToUpperInvariant();

    public SupplierChoice? Find(string excelText)
    {
        lock (_sync)
        {
            return Load().TryGetValue(Normalize(excelText), out var choice) ? choice : null;
        }
    }

    public IReadOnlyList<SupplierChoice> All()
    {
        lock (_sync)
        {
            return Load().Values
                .OrderBy(choice => choice.ExcelText, StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }
    }

    public void Remember(string excelText, string code, string name)
    {
        if (string.IsNullOrWhiteSpace(excelText) || string.IsNullOrWhiteSpace(code))
        {
            throw new ArgumentException("Supplier text and code are required.");
        }

        lock (_sync)
        {
            var choices = Load();
            choices[Normalize(excelText)] = new SupplierChoice(
                Regex.Replace(excelText.Trim(), @"\s+", " "),
                code.Trim(),
                name.Trim(),
                DateTime.Now);
            Save(choices);
        }
    }

    public bool Forget(string excelText)
    {
        lock (_sync)
        {
            var choices = Load();
            if (!choices.Remove(Normalize(excelText)))
            {
                return false;
            }

            Save(choices);
            return true;
        }
    }

    private Dictionary<string, SupplierChoice> Load()
    {
        if (_choices is not null)
        {
            return _choices;
        }

        _choices = new Dictionary<string, SupplierChoice>(StringComparer.Ordinal);
        try
        {
            if (File.Exists(_filePath))
            {
                var file = JsonSerializer.Deserialize<SupplierChoiceFile>(File.ReadAllText(_filePath), JsonOptions);
                foreach (var choice in file?.Choices ?? new List<SupplierChoice>())
                {
                    if (!string.IsNullOrWhiteSpace(choice.ExcelText) && !string.IsNullOrWhiteSpace(choice.Code))
                    {
                        _choices[Normalize(choice.ExcelText)] = choice;
                    }
                }
            }
        }
        catch (Exception exception)
        {
            // A damaged file must not stop invoices: SAP's own list still works.
            AppLogger.Error("SUPPLIER_CHOICES_LOAD_ERROR", exception.Message, exception);
        }

        return _choices;
    }

    private void Save(Dictionary<string, SupplierChoice> choices)
    {
        var directory = Path.GetDirectoryName(_filePath);
        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var content = new SupplierChoiceFile
        {
            Version = 1,
            Choices = choices.Values.OrderBy(choice => choice.ExcelText, StringComparer.OrdinalIgnoreCase).ToList()
        };
        var temporaryFile = _filePath + ".tmp";
        File.WriteAllText(temporaryFile, JsonSerializer.Serialize(content, JsonOptions));
        File.Move(temporaryFile, _filePath, true);
    }

    private sealed class SupplierChoiceFile
    {
        public int Version { get; set; } = 1;
        public List<SupplierChoice> Choices { get; set; } = new();
    }
}
