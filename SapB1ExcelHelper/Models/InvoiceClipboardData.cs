using System.Globalization;

namespace SapB1ExcelHelper.Models;

public sealed class InvoiceClipboardData
{
    public string SupplierName { get; init; } = string.Empty;
    public DateTime DocumentDate { get; init; }
    public string DocumentNumber { get; init; } = string.Empty;
    public IReadOnlyList<InvoiceItem> Items { get; init; } = Array.Empty<InvoiceItem>();
    public string OriginalClipboardText { get; init; } = string.Empty;

    /// <summary>The date as SAP shows it (dd.MM.yy), for the helper's status line.</summary>
    public string SapDate => DocumentDate.ToString("dd.MM.yy", CultureInfo.InvariantCulture);

    /// <summary>The date as the SAP UI API expects a date field value (yyyyMMdd).</summary>
    public string SapPostingDateValue => DocumentDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture);

    /// <summary>The E:N rows as tab-separated text, in SAP's item column order.</summary>
    public string ItemClipboardBlock => string.Join("\r\n", Items.Select(item => item.ToClipboardRow()));
}
