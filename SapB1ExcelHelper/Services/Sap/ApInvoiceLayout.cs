using SapB1ExcelHelper.Models;

namespace SapB1ExcelHelper.Services.Sap;

public enum SapValueKind
{
    Text,
    Number,
    Choice
}

/// <summary>One item column: where an Excel E:N value goes in the SAP item table.</summary>
public sealed record ItemColumn(string Title, string ColumnUid, SapValueKind Kind, Func<InvoiceItem, string> ExcelValue);

/// <summary>
/// SAP Business One 9.2 A/P Invoice ids, confirmed on the company PC with the
/// UI API probe and write tests (December 2026).
/// </summary>
public static class ApInvoiceLayout
{
    public const string FormType = "141";
    public const int AddMode = 3;
    public const string BusinessPartnerListType = "10001";

    public const string SupplierCode = "4";
    public const string SupplierName = "54";
    public const string SupplierRef = "14";
    public const string PostingDate = "10";
    public const string Remarks = "16";
    public const string ItemTable = "38";

    /// <summary>Excel E:N order, which is also SAP's on-screen column order.</summary>
    public static IReadOnlyList<ItemColumn> ItemColumns { get; } = Array.AsReadOnly(new[]
    {
        new ItemColumn("Item No.", "1", SapValueKind.Text, item => item.ItemNo),
        new ItemColumn("Outlets/Location", "2004", SapValueKind.Text, item => item.Outlet),
        new ItemColumn("Quantity", "11", SapValueKind.Number, item => item.Qty),
        new ItemColumn("Total (LC)", "21", SapValueKind.Number, item => item.Total),
        new ItemColumn("Unit Price", "14", SapValueKind.Number, item => item.UnitPrice),
        new ItemColumn("VAT Code", "18", SapValueKind.Choice, item => item.VatCode),
        new ItemColumn("Department", "2002", SapValueKind.Text, item => item.Department),
        new ItemColumn("Discount %", "15", SapValueKind.Number, item => item.Discount),
        new ItemColumn("UoM Name", "212", SapValueKind.Text, item => item.Uom),
        new ItemColumn("Whse", "24", SapValueKind.Text, item => item.Warehouse)
    });
}
