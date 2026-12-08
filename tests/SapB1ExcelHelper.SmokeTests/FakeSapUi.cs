using System.Globalization;
using SapB1ExcelHelper.Services.Sap;

/// <summary>
/// An in-memory SAP Business One A/P Invoice that behaves like the real one in
/// the ways the writer depends on (seen on the company PC with the UI API
/// write tests):
/// - Name (54) takes supplier text; one supplier whose name starts with it is
///   filled in, several give "Form - Bad Value" and open SAP's supplier list.
/// - Code (4) takes an exact supplier code.
/// - Entering Item No. on the last row adds a new empty row and fills the VAT default.
/// - Amount cells read back formatted ("SGD 7.50", "15.000000").
/// - The VAT cell is a dropdown: it must be selected, not typed.
/// - Data &gt; Find empties an unsaved invoice, optionally after SAP asks; Data &gt; Add
///   is unavailable in Add mode (as on the company PC) and starts a new one from Find mode.
/// - A column hidden by this PC's form settings cannot take values until shown.
/// </summary>
internal sealed class FakeSapUi : ISapUi
{
    public const string InvoiceUid = "F_1";
    public const int FindMode = 0;
    public const string ListUid = "F_LIST";

    public sealed record Supplier(string Code, string Name);

    public List<Supplier> Suppliers { get; } = new();

    public Dictionary<string, string> Header { get; } = new(StringComparer.Ordinal)
    {
        [ApInvoiceLayout.SupplierCode] = string.Empty,
        [ApInvoiceLayout.SupplierName] = string.Empty,
        [ApInvoiceLayout.SupplierRef] = string.Empty,
        [ApInvoiceLayout.PostingDate] = string.Empty,
        [ApInvoiceLayout.Remarks] = string.Empty
    };

    public List<Dictionary<string, string>> Rows { get; } = new() { NewRow() };

    /// <summary>Every write, in order: "set 54=TEXT", "cell 1/11=15", "select 2/18=NTP".</summary>
    public List<string> Operations { get; } = new();

    public string InvoiceType { get; set; } = ApInvoiceLayout.FormType;
    public int InvoiceMode { get; set; } = ApInvoiceLayout.AddMode;

    /// <summary>Another SAP window in front of the invoice, e.g. a system message.</summary>
    public SapFormInfo? OtherWindow { get; set; }

    public bool AddRowAfterItemNo { get; set; } = true;
    public string DefaultVat { get; set; } = "TX7";
    public HashSet<string> VatCodes { get; } = new(StringComparer.Ordinal) { "TX7", "NTP", "ZP" };

    /// <summary>Called after each item cell write with (row, columnUid).</summary>
    public Action<int, string>? AfterCellWrite { get; set; }

    /// <summary>Lets a test make SAP show something other than what was written: (row, columnUid, stored) → shown.</summary>
    public Func<int, string, string, string>? ShowCell { get; set; }

    /// <summary>Lets a test make a header field show something else: (itemUid, written) → shown.</summary>
    public Func<string, string, string>? ShowHeader { get; set; }

    /// <summary>The "user" at SAP's supplier list, called with the poll number on each look at the active window.</summary>
    public Action<int>? WhileListOpen { get; set; }

    public HashSet<string> HiddenColumns { get; } = new(StringComparer.Ordinal);

    /// <summary>Hidden columns SAP refuses to show.</summary>
    public HashSet<string> UnshowableColumns { get; } = new(StringComparer.Ordinal);

    public bool FindDisabled { get; set; }

    /// <summary>SAP ignores Data &gt; Find and keeps the data.</summary>
    public bool FindKeepsData { get; set; }

    /// <summary>Data &gt; Add is unavailable even in Find mode.</summary>
    public bool NewDocumentDisabled { get; set; }

    /// <summary>SAP asks "continue without saving?" before emptying an invoice with data.</summary>
    public bool AskBeforeDiscard { get; set; }

    /// <summary>Called after Data &gt; Find.</summary>
    public Action? AfterFindMode { get; set; }

    /// <summary>How many of the next header reads fail, as SAP can for a moment.</summary>
    public int FailValueReads { get; set; }

    /// <summary>The "user" at SAP's question, called with the poll number.</summary>
    public Action<int>? WhileQuestionOpen { get; set; }

    public bool QuestionOpen { get; private set; }
    private int _questionPolls;

    /// <summary>How many of the next looks at the active window fail, as SAP can for a moment.</summary>
    public int FailActiveFormReads { get; set; }

    public bool ListOpen { get; private set; }
    public int ListOpenedCount { get; private set; }
    public IReadOnlyList<Supplier> ListRows { get; private set; } = Array.Empty<Supplier>();
    private int _listPolls;

    public static Dictionary<string, string> NewRow()
    {
        var row = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var column in ApInvoiceLayout.ItemColumns)
        {
            row[column.ColumnUid] = string.Empty;
        }

        return row;
    }

    public void PickFromList(int index)
    {
        var supplier = ListRows[index];
        Header[ApInvoiceLayout.SupplierCode] = supplier.Code;
        Header[ApInvoiceLayout.SupplierName] = supplier.Name;
        ListOpen = false;
    }

    public void CloseList() => ListOpen = false;

    public void AnswerQuestion(bool discard)
    {
        QuestionOpen = false;
        if (discard)
        {
            ClearInvoice();
            InvoiceMode = FindMode;
        }
    }

    public bool HasData =>
        Header[ApInvoiceLayout.SupplierCode].Length > 0 || Header[ApInvoiceLayout.SupplierName].Length > 0 ||
        Header[ApInvoiceLayout.SupplierRef].Length > 0 || Rows.Count != 1 || Rows[0]["1"].Length > 0;

    public SapFormInfo GetActiveForm()
    {
        if (ListOpen)
        {
            WhileListOpen?.Invoke(++_listPolls);
        }

        if (QuestionOpen)
        {
            WhileQuestionOpen?.Invoke(++_questionPolls);
        }

        if (FailActiveFormReads > 0)
        {
            FailActiveFormReads--;
            throw new SapUiException("Form - Invalid Form");
        }

        if (OtherWindow is not null)
        {
            return OtherWindow;
        }

        if (QuestionOpen)
        {
            return new SapFormInfo("F_MSG", "0", 1, "System Message");
        }

        return ListOpen
            ? new SapFormInfo(ListUid, ApInvoiceLayout.BusinessPartnerListType, 1, "List of Business Partners")
            : new SapFormInfo(InvoiceUid, InvoiceType, InvoiceMode, "A/P Invoice");
    }

    public string GetValue(string formUid, string itemUid)
    {
        RequireInvoice(formUid);
        if (FailValueReads > 0)
        {
            FailValueReads--;
            throw new SapUiException("Form - Invalid Form");
        }

        return Header.TryGetValue(itemUid, out var value) ? value : throw new SapUiException($"Item {itemUid} not found");
    }

    public void SetValue(string formUid, string itemUid, string value)
    {
        RequireInvoice(formUid);
        Operations.Add($"set {itemUid}={value}");
        if (!Header.ContainsKey(itemUid))
        {
            throw new SapUiException($"Item {itemUid} is not an editable field");
        }

        if (itemUid == ApInvoiceLayout.SupplierName)
        {
            var matches = Suppliers
                .Where(supplier => supplier.Name.StartsWith(value, StringComparison.OrdinalIgnoreCase))
                .ToArray();
            if (matches.Length == 1)
            {
                Header[ApInvoiceLayout.SupplierCode] = matches[0].Code;
                Header[ApInvoiceLayout.SupplierName] = matches[0].Name;
                return;
            }

            if (matches.Length > 1)
            {
                OpenList(matches);
            }

            throw new SapUiException("Form - Bad Value", -3051);
        }

        if (itemUid == ApInvoiceLayout.SupplierCode)
        {
            var match = Suppliers.FirstOrDefault(supplier => supplier.Code == value);
            if (match is null)
            {
                OpenList(Array.Empty<Supplier>());
                throw new SapUiException("Form - Bad Value", -3051);
            }

            Header[ApInvoiceLayout.SupplierCode] = match.Code;
            Header[ApInvoiceLayout.SupplierName] = match.Name;
            return;
        }

        Header[itemUid] = ShowHeader?.Invoke(itemUid, value) ?? value;
    }

    public int GetRowCount(string formUid, string matrixUid)
    {
        RequireInvoice(formUid);
        RequireItemTable(matrixUid);
        return Rows.Count;
    }

    public string GetCellValue(string formUid, string matrixUid, string columnUid, int row)
    {
        RequireCell(formUid, matrixUid, columnUid, row);
        RequireVisible(columnUid);
        return Rows[row - 1][columnUid];
    }

    public void SetCellValue(string formUid, string matrixUid, string columnUid, int row, string value)
    {
        RequireCell(formUid, matrixUid, columnUid, row);
        Operations.Add($"cell {row}/{columnUid}={value}");
        RequireVisible(columnUid);
        var column = ApInvoiceLayout.ItemColumns.Single(item => item.ColumnUid == columnUid);
        if (column.Kind == SapValueKind.Choice)
        {
            throw new SapUiException("Item - The value of a combo box cannot be typed");
        }

        var shown = Format(columnUid, value);
        Rows[row - 1][columnUid] = ShowCell?.Invoke(row, columnUid, shown) ?? shown;
        if (columnUid == ApInvoiceLayout.ItemColumns[0].ColumnUid)
        {
            Rows[row - 1]["18"] = DefaultVat;
            if (row == Rows.Count && AddRowAfterItemNo)
            {
                Rows.Add(NewRow());
            }
        }

        AfterCellWrite?.Invoke(row, columnUid);
    }

    public void SelectCellValue(string formUid, string matrixUid, string columnUid, int row, string value)
    {
        RequireCell(formUid, matrixUid, columnUid, row);
        Operations.Add($"select {row}/{columnUid}={value}");
        RequireVisible(columnUid);
        if (!VatCodes.Contains(value))
        {
            throw new SapUiException($"Value \"{value}\" not found in the list");
        }

        Rows[row - 1][columnUid] = ShowCell?.Invoke(row, columnUid, value) ?? value;
        AfterCellWrite?.Invoke(row, columnUid);
    }

    public IReadOnlyList<string> DescribeList(string formUid) =>
        formUid == ListUid
            ? ListRows.Select((supplier, index) => $"{index + 1} | {supplier.Code} | {supplier.Name}").ToArray()
            : Array.Empty<string>();

    public SapColumnInfo? GetColumn(string formUid, string matrixUid, string columnUid)
    {
        RequireInvoice(formUid);
        RequireItemTable(matrixUid);
        var column = ApInvoiceLayout.ItemColumns.SingleOrDefault(item => item.ColumnUid == columnUid);
        return column is null ? null : new SapColumnInfo(column.Title, !HiddenColumns.Contains(columnUid));
    }

    public void ShowColumn(string formUid, string matrixUid, string columnUid)
    {
        RequireInvoice(formUid);
        RequireItemTable(matrixUid);
        Operations.Add($"show {columnUid}");
        if (UnshowableColumns.Contains(columnUid))
        {
            throw new SapUiException("Item - Cannot change this column");
        }

        HiddenColumns.Remove(columnUid);
    }

    public void EnterFindMode()
    {
        Operations.Add("find mode");
        if (FindDisabled)
        {
            throw new SapUiException("SAP's \"Find\" menu (1281) is not available for this window");
        }

        if (!FindKeepsData)
        {
            if (HasData && AskBeforeDiscard)
            {
                QuestionOpen = true;
                _questionPolls = 0;
            }
            else
            {
                ClearInvoice();
                InvoiceMode = FindMode;
            }
        }

        AfterFindMode?.Invoke();
    }

    public void StartNewDocument()
    {
        Operations.Add("new document");
        if (NewDocumentDisabled || InvoiceMode == ApInvoiceLayout.AddMode)
        {
            throw new SapUiException("SAP's \"Add\" menu (1282) is not available for this window");
        }

        ClearInvoice();
        InvoiceMode = ApInvoiceLayout.AddMode;
    }

    private void ClearInvoice()
    {
        foreach (var key in Header.Keys.ToArray())
        {
            Header[key] = string.Empty;
        }

        Rows.Clear();
        Rows.Add(NewRow());
    }

    private void RequireVisible(string columnUid)
    {
        if (HiddenColumns.Contains(columnUid))
        {
            throw new SapUiException("Item - The item is not visible");
        }
    }

    private void OpenList(IReadOnlyList<Supplier> rows)
    {
        ListRows = rows;
        ListOpen = true;
        ListOpenedCount++;
        _listPolls = 0;
    }

    private static string Format(string columnUid, string value)
    {
        if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            return value;
        }

        return columnUid switch
        {
            "21" or "14" => "SGD " + number.ToString("#,##0.00", CultureInfo.InvariantCulture),
            "11" => number.ToString("0.000000", CultureInfo.InvariantCulture),
            "15" => number.ToString("0.0", CultureInfo.InvariantCulture),
            _ => value
        };
    }

    private static void RequireInvoice(string formUid)
    {
        if (formUid != InvoiceUid)
        {
            throw new SapUiException($"Form {formUid} not found");
        }
    }

    private static void RequireItemTable(string matrixUid)
    {
        if (matrixUid != ApInvoiceLayout.ItemTable)
        {
            throw new SapUiException($"Item {matrixUid} is not a matrix");
        }
    }

    private void RequireCell(string formUid, string matrixUid, string columnUid, int row)
    {
        RequireInvoice(formUid);
        RequireItemTable(matrixUid);
        if (row < 1 || row > Rows.Count)
        {
            throw new SapUiException($"Row {row} is out of range");
        }

        if (!Rows[row - 1].ContainsKey(columnUid))
        {
            throw new SapUiException($"Column {columnUid} not found");
        }
    }
}

/// <summary>Collects progress reports synchronously (Progress&lt;T&gt; would post them later).</summary>
internal sealed class ProgressLog<T> : IProgress<T>
{
    public List<T> Items { get; } = new();

    public void Report(T value) => Items.Add(value);
}
