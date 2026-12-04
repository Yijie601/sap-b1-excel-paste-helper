using System.Diagnostics;
using SapB1ExcelHelper.Models;

namespace SapB1ExcelHelper.Services.Sap;

public sealed record SapWriteProgress(string Message, bool NeedsUser = false);

public enum SupplierSource
{
    /// <summary>SAP found exactly one supplier for the Excel text.</summary>
    MatchedBySap,

    /// <summary>The user's earlier choice for this Excel text was used.</summary>
    Remembered,

    /// <summary>The user picked the supplier in SAP's list during this run.</summary>
    ChosenInSapList
}

public sealed record SapWriteResult(
    TimeSpan Duration,
    int ItemRows,
    string SupplierCode,
    string SupplierName,
    SupplierSource SupplierSource);

/// <summary>A run stopped on purpose. The message tells the user what happened and what to do.</summary>
public sealed class SapWriteException : Exception
{
    public SapWriteException(string message, Exception? innerException = null) : base(message, innerException)
    {
    }
}

public sealed class SapWriterOptions
{
    public TimeSpan PollInterval { get; init; } = TimeSpan.FromMilliseconds(250);

    /// <summary>How long SAP may take to show a supplier after the supplier text was entered.</summary>
    public TimeSpan SupplierSettleTime { get; init; } = TimeSpan.FromSeconds(2);

    /// <summary>How long the helper waits for the user to choose in SAP's supplier list.</summary>
    public TimeSpan SupplierPickTimeout { get; init; } = TimeSpan.FromMinutes(5);

    public Action<TimeSpan, CancellationToken> Sleep { get; init; } = SleepPumping;

    public Action<string>? Log { get; init; }

    // A wait handle (unlike Thread.Sleep) keeps pumping COM messages on an STA thread.
    private static void SleepPumping(TimeSpan delay, CancellationToken cancellationToken)
    {
        if (cancellationToken.WaitHandle.WaitOne(delay))
        {
            cancellationToken.ThrowIfCancellationRequested();
        }
    }
}

/// <summary>
/// Fills one new, empty SAP A/P Invoice from a validated Excel copy through the
/// SAP UI API, reading every value back. It never clicks Add or Update: the user
/// reviews the invoice and adds it.
/// </summary>
public sealed class SapInvoiceWriter
{
    private readonly ISapUi _sap;
    private readonly SupplierChoiceStore _choices;
    private readonly SapWriterOptions _options;

    public SapInvoiceWriter(ISapUi sap, SupplierChoiceStore choices, SapWriterOptions? options = null)
    {
        _sap = sap;
        _choices = choices;
        _options = options ?? new SapWriterOptions();
    }

    public SapWriteResult Write(
        InvoiceClipboardData invoice,
        IProgress<SapWriteProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        var stopwatch = Stopwatch.StartNew();
        cancellationToken.ThrowIfCancellationRequested();

        progress?.Report(new SapWriteProgress("Checking the SAP window..."));
        var formUid = CheckTarget();
        Log($"Target: new A/P Invoice, SAP window {formUid}.");

        progress?.Report(new SapWriteProgress($"Supplier: {invoice.SupplierName}..."));
        var supplier = FillSupplier(formUid, invoice.SupplierName, progress, cancellationToken);

        cancellationToken.ThrowIfCancellationRequested();
        progress?.Report(new SapWriteProgress("Posting Date..."));
        WriteHeaderField(formUid, ApInvoiceLayout.PostingDate, "Posting Date", invoice.SapPostingDateValue);

        cancellationToken.ThrowIfCancellationRequested();
        progress?.Report(new SapWriteProgress("Supplier Ref. No. and Remarks..."));
        WriteHeaderField(formUid, ApInvoiceLayout.SupplierRef, "Supplier Ref. No.", invoice.DocumentNumber);
        WriteHeaderField(formUid, ApInvoiceLayout.Remarks, "Remarks", invoice.DocumentNumber);

        for (var index = 0; index < invoice.Items.Count; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var row = index + 1;
            progress?.Report(new SapWriteProgress($"Item row {row} of {invoice.Items.Count}..."));
            FillItemRow(formUid, row, invoice.Items[index], cancellationToken);
        }

        CheckItemRowCount(formUid, invoice.Items.Count);
        stopwatch.Stop();
        return new SapWriteResult(stopwatch.Elapsed, invoice.Items.Count, supplier.Code, supplier.Name, supplier.Source);
    }

    private string CheckTarget()
    {
        SapFormInfo form;
        try
        {
            form = _sap.GetActiveForm();
        }
        catch (SapUiException exception)
        {
            throw new SapWriteException(
                "No SAP window is active. Open a new A/P Invoice in SAP, then press the hotkey again.", exception);
        }

        if (form.Type != ApInvoiceLayout.FormType)
        {
            throw new SapWriteException(
                $"The active SAP window is \"{form.Title}\", not an A/P Invoice. Click into a new A/P Invoice in SAP, then press the hotkey again. Nothing was changed.");
        }

        if (form.Mode != ApInvoiceLayout.AddMode)
        {
            throw new SapWriteException(
                "The active A/P Invoice is not a new document. Open a new A/P Invoice, then press the hotkey again. Nothing was changed.");
        }

        var supplierCode = _sap.GetValue(form.Uid, ApInvoiceLayout.SupplierCode).Trim();
        var supplierName = _sap.GetValue(form.Uid, ApInvoiceLayout.SupplierName).Trim();
        var supplierRef = _sap.GetValue(form.Uid, ApInvoiceLayout.SupplierRef).Trim();
        var rowCount = _sap.GetRowCount(form.Uid, ApInvoiceLayout.ItemTable);
        var firstItem = _sap.GetCellValue(form.Uid, ApInvoiceLayout.ItemTable, ApInvoiceLayout.ItemColumns[0].ColumnUid, 1).Trim();
        if (supplierCode.Length > 0 || supplierName.Length > 0 || supplierRef.Length > 0 || rowCount != 1 || firstItem.Length > 0)
        {
            throw new SapWriteException(
                "This A/P Invoice already has data. Open a new, empty A/P Invoice, then press the hotkey again. Nothing was changed.");
        }

        return form.Uid;
    }

    private (string Code, string Name, SupplierSource Source) FillSupplier(
        string formUid,
        string excelText,
        IProgress<SapWriteProgress>? progress,
        CancellationToken cancellationToken)
    {
        var remembered = _choices.Find(excelText);
        var field = remembered is null ? ApInvoiceLayout.SupplierName : ApInvoiceLayout.SupplierCode;
        var value = remembered?.Code ?? excelText;
        Log(remembered is null
            ? $"Supplier: typing \"{excelText}\" into Name; SAP picks the match."
            : $"Supplier: \"{excelText}\" was chosen before as {remembered.Code} {remembered.Name}.");

        SapUiException? writeError = null;
        try
        {
            _sap.SetValue(formUid, field, value);
        }
        catch (SapUiException exception)
        {
            // SAP answers "Bad Value" and opens its supplier list when the text
            // matches several suppliers (or none): handled below.
            writeError = exception;
            Log($"Supplier: SAP answered \"{exception.Message}\".");
        }

        var listShown = false;
        var emptyFor = TimeSpan.Zero;
        var listOpenFor = TimeSpan.Zero;
        var unreadableFor = TimeSpan.Zero;
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            SapFormInfo active;
            var code = string.Empty;
            var name = string.Empty;
            try
            {
                active = _sap.GetActiveForm();
                if (active.Uid == formUid)
                {
                    code = _sap.GetValue(formUid, ApInvoiceLayout.SupplierCode).Trim();
                    if (code.Length > 0)
                    {
                        name = _sap.GetValue(formUid, ApInvoiceLayout.SupplierName).Trim();
                    }
                }
            }
            catch (SapUiException exception)
            {
                // SAP can answer with an error for a moment, for example while its list closes.
                if (unreadableFor == TimeSpan.Zero)
                {
                    Log($"Supplier: SAP did not answer ({exception.Message}); trying again.");
                }

                if (unreadableFor >= (listShown ? _options.SupplierPickTimeout : _options.SupplierSettleTime))
                {
                    throw new SapWriteException(
                        $"SAP did not answer while the helper waited for the supplier ({exception.Message}). The helper stopped before the Posting Date; check SAP.",
                        exception);
                }

                _options.Sleep(_options.PollInterval, cancellationToken);
                unreadableFor += _options.PollInterval;
                continue;
            }

            unreadableFor = TimeSpan.Zero;
            if (active.Uid == formUid)
            {
                if (active.Mode != ApInvoiceLayout.AddMode)
                {
                    throw new SapWriteException("While filling the supplier, the A/P Invoice left Add mode. Check SAP: the helper stopped here.");
                }

                if (code.Length > 0)
                {
                    if (listShown)
                    {
                        RememberChoice(excelText, code, name);
                        return (code, name, SupplierSource.ChosenInSapList);
                    }

                    Log($"Supplier: SAP shows {code} {name}.");
                    return (code, name, remembered is null ? SupplierSource.MatchedBySap : SupplierSource.Remembered);
                }

                if (emptyFor >= _options.SupplierSettleTime)
                {
                    var forgotten = remembered is null ? string.Empty : ForgetRejectedChoice(excelText, remembered);
                    if (listShown)
                    {
                        throw new SapWriteException(
                            $"No supplier was chosen in SAP's list for \"{excelText}\".{forgotten} The helper stopped before the Posting Date; fill in the rest yourself, or open a new A/P Invoice and press the hotkey again.");
                    }

                    var reason = writeError is null ? string.Empty : $" (SAP: {writeError.Message})";
                    throw new SapWriteException(
                        $"SAP did not fill a supplier for \"{excelText}\"{reason}.{forgotten} Check the supplier name in Excel. The helper stopped before the Posting Date.");
                }
            }
            else if (active.Type == ApInvoiceLayout.BusinessPartnerListType || listShown)
            {
                if (!listShown)
                {
                    listShown = true;
                    LogList("SAP's supplier list", active.Uid);
                    progress?.Report(new SapWriteProgress(
                        $"Choose the supplier for \"{excelText}\" in SAP's list. The helper continues by itself and remembers your choice.",
                        NeedsUser: true));
                }
                else if (listOpenFor >= _options.SupplierPickTimeout)
                {
                    throw new SapWriteException(
                        $"No supplier was chosen in SAP's list within {Describe(_options.SupplierPickTimeout)}. The helper stopped before the Posting Date.");
                }

                emptyFor = TimeSpan.Zero;
            }
            else
            {
                LogList($"Unexpected SAP window \"{active.Title}\"", active.Uid);
                throw new SapWriteException(
                    $"After the supplier, SAP opened \"{active.Title}\". Check SAP: the helper stopped here and did not save anything.");
            }

            _options.Sleep(_options.PollInterval, cancellationToken);
            if (listShown)
            {
                listOpenFor += _options.PollInterval;
            }

            if (active.Uid == formUid)
            {
                emptyFor += _options.PollInterval;
            }
        }
    }

    /// <summary>Saving the choice is a convenience: a file error must not stop the invoice.</summary>
    private void RememberChoice(string excelText, string code, string name)
    {
        try
        {
            _choices.Remember(excelText, code, name);
            Log($"Supplier: you chose {code} {name}; remembered for \"{excelText}\".");
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            Log($"Supplier: you chose {code} {name}, but the choice could not be saved: {exception.Message}");
        }
    }

    /// <summary>A remembered code SAP no longer accepts would fail every time: drop it so SAP's list opens next time.</summary>
    private string ForgetRejectedChoice(string excelText, SupplierChoice remembered)
    {
        try
        {
            _choices.Forget(excelText);
            Log($"Supplier: SAP did not accept the remembered code {remembered.Code}; forgot it.");
            return $" The remembered supplier {remembered.Code} was not accepted by SAP and has been forgotten.";
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            Log($"Supplier: could not forget the remembered code {remembered.Code}: {exception.Message}");
            return $" SAP did not accept the remembered supplier {remembered.Code}: forget it in Remembered Suppliers.";
        }
    }

    private void WriteHeaderField(string formUid, string itemUid, string label, string value)
    {
        try
        {
            _sap.SetValue(formUid, itemUid, value);
        }
        catch (SapUiException exception)
        {
            EnsureOnInvoice(formUid, label, exception);
            throw new SapWriteException($"SAP did not accept {label} \"{value}\": {exception.Message}", exception);
        }

        EnsureOnInvoice(formUid, label);
        var shown = _sap.GetValue(formUid, itemUid).Trim();
        if (!string.Equals(shown, value.Trim(), StringComparison.Ordinal))
        {
            throw new SapWriteException($"{label} shows \"{shown}\" in SAP, but Excel has \"{value}\". The helper stopped; check SAP.");
        }

        Log($"{label}: {shown}");
    }

    private void FillItemRow(string formUid, int row, InvoiceItem item, CancellationToken cancellationToken)
    {
        var itemNoColumn = ApInvoiceLayout.ItemColumns[0].ColumnUid;
        var rowCount = _sap.GetRowCount(formUid, ApInvoiceLayout.ItemTable);
        if (rowCount < row)
        {
            throw new SapWriteException(
                $"SAP did not add item row {row}. Rows 1-{row - 1} are filled; check SAP.");
        }

        var existing = _sap.GetCellValue(formUid, ApInvoiceLayout.ItemTable, itemNoColumn, row).Trim();
        if (existing.Length > 0)
        {
            throw new SapWriteException($"Item row {row} in SAP already has \"{existing}\". The helper stopped; check SAP.");
        }

        foreach (var column in ApInvoiceLayout.ItemColumns)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var value = column.ExcelValue(item).Trim();
            if (value.Length == 0)
            {
                continue; // SAP keeps or fills its own default
            }

            var where = $"item row {row} {column.Title} \"{value}\"";
            try
            {
                if (column.Kind == SapValueKind.Choice)
                {
                    var current = _sap.GetCellValue(formUid, ApInvoiceLayout.ItemTable, column.ColumnUid, row).Trim();
                    if (!string.Equals(current, value, StringComparison.OrdinalIgnoreCase))
                    {
                        _sap.SelectCellValue(formUid, ApInvoiceLayout.ItemTable, column.ColumnUid, row, value);
                    }
                }
                else
                {
                    _sap.SetCellValue(formUid, ApInvoiceLayout.ItemTable, column.ColumnUid, row, value);
                }
            }
            catch (SapUiException exception)
            {
                EnsureOnInvoice(formUid, where, exception);
                throw new SapWriteException($"SAP did not accept {where}: {exception.Message}. The helper stopped; check SAP.", exception);
            }

            EnsureOnInvoice(formUid, where);
        }

        var shownValues = new List<string>(ApInvoiceLayout.ItemColumns.Count);
        var differences = new List<string>();
        foreach (var column in ApInvoiceLayout.ItemColumns)
        {
            var expected = column.ExcelValue(item);
            var shown = _sap.GetCellValue(formUid, ApInvoiceLayout.ItemTable, column.ColumnUid, row).Trim();
            shownValues.Add($"{column.Title}={shown}");
            if (!SapValueComparer.Matches(column.Kind, expected, shown))
            {
                differences.Add($"{column.Title}: SAP \"{shown}\", Excel \"{expected.Trim()}\"");
            }
        }

        Log($"Item row {row}: {string.Join(" | ", shownValues)}");
        if (differences.Count > 0)
        {
            throw new SapWriteException(
                $"Item row {row} in SAP does not match Excel: {string.Join("; ", differences)}. The helper stopped; check SAP.");
        }
    }

    private void CheckItemRowCount(string formUid, int expectedRows)
    {
        var itemNoColumn = ApInvoiceLayout.ItemColumns[0].ColumnUid;
        var rowCount = _sap.GetRowCount(formUid, ApInvoiceLayout.ItemTable);
        var filled = 0;
        for (var row = 1; row <= rowCount; row++)
        {
            if (_sap.GetCellValue(formUid, ApInvoiceLayout.ItemTable, itemNoColumn, row).Trim().Length > 0)
            {
                filled++;
            }
        }

        if (filled != expectedRows)
        {
            throw new SapWriteException($"SAP shows {filled} item row(s), but Excel has {expectedRows}. Check the invoice before Add.");
        }
    }

    /// <summary>Stops the run when SAP switched to another window (a popup) or left Add mode.</summary>
    private void EnsureOnInvoice(string formUid, string after, SapUiException? sapError = null)
    {
        var active = _sap.GetActiveForm();
        var said = sapError is null ? string.Empty : $" SAP said: {sapError.Message}.";
        if (active.Uid != formUid)
        {
            LogList($"Unexpected SAP window \"{active.Title}\"", active.Uid);
            throw new SapWriteException(
                $"After {after}, SAP opened \"{active.Title}\".{said} Check SAP: the helper stopped here and did not save anything.",
                sapError);
        }

        if (active.Mode != ApInvoiceLayout.AddMode)
        {
            throw new SapWriteException(
                $"After {after}, the A/P Invoice left Add mode.{said} Check SAP: the helper stopped here.",
                sapError);
        }
    }

    private void LogList(string title, string formUid)
    {
        if (_options.Log is null)
        {
            return;
        }

        var rows = _sap.DescribeList(formUid);
        Log(rows.Count == 0 ? $"{title}: no list rows." : $"{title}:{Environment.NewLine}  {string.Join(Environment.NewLine + "  ", rows)}");
    }

    private void Log(string message) => _options.Log?.Invoke(message);

    private static string Describe(TimeSpan time) => time.TotalMinutes >= 1
        ? $"{time.TotalMinutes:0} minute(s)"
        : $"{time.TotalSeconds:0} second(s)";
}
