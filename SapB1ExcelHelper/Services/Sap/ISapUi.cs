namespace SapB1ExcelHelper.Services.Sap;

/// <summary>The SAP window that currently has focus inside SAP Business One.</summary>
public sealed record SapFormInfo(string Uid, string Type, int Mode, string Title);

/// <summary>One column of an item table, as this PC's SAP form settings show it.</summary>
public sealed record SapColumnInfo(string Title, bool Visible);

/// <summary>An error SAP returned for one UI API call, for example "Form - Bad Value".</summary>
public sealed class SapUiException : Exception
{
    public SapUiException(string message, int errorCode = 0, Exception? innerException = null)
        : base(message, innerException)
    {
        ErrorCode = errorCode;
    }

    public int ErrorCode { get; }
}

/// <summary>Thrown when the helper cannot reach SAP at all.</summary>
public sealed class SapConnectionException : Exception
{
    public SapConnectionException(string message, Exception? innerException = null) : base(message, innerException)
    {
    }
}

/// <summary>
/// The few SAP Business One UI API operations the invoice writer needs. The real
/// implementation talks to SAP over COM; tests use an in-memory fake.
/// Every call is synchronous and must run on the thread that owns the connection.
/// </summary>
public interface ISapUi
{
    SapFormInfo GetActiveForm();

    string GetValue(string formUid, string itemUid);

    void SetValue(string formUid, string itemUid, string value);

    int GetRowCount(string formUid, string matrixUid);

    string GetCellValue(string formUid, string matrixUid, string columnUid, int row);

    void SetCellValue(string formUid, string matrixUid, string columnUid, int row, string value);

    /// <summary>Selects a dropdown (ComboBox) cell entry by its value.</summary>
    void SelectCellValue(string formUid, string matrixUid, string columnUid, int row, string value);

    /// <summary>Describes the rows a list window shows, for the log. Never throws.</summary>
    IReadOnlyList<string> DescribeList(string formUid);

    /// <summary>The table's column with this id, or null when the table has none.</summary>
    SapColumnInfo? GetColumn(string formUid, string matrixUid, string columnUid);

    /// <summary>Shows a hidden column in this open window only (not in the saved form settings).</summary>
    void ShowColumn(string formUid, string matrixUid, string columnUid);

    /// <summary>
    /// SAP's Data &gt; Find menu (Ctrl+F) on the active window: switches the document
    /// to Find mode, which empties it. It never saves or searches; SAP may first ask
    /// whether to discard unsaved data.
    /// </summary>
    void EnterFindMode();

    /// <summary>
    /// SAP's Data &gt; Add menu (Ctrl+A) on the active window: starts a new, empty
    /// document. It never saves. SAP offers it only when the window is not already
    /// a new document (on the company PC it is unavailable in Add mode).
    /// </summary>
    void StartNewDocument();
}
