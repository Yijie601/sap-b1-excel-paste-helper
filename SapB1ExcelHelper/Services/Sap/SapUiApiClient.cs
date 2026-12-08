using System.Globalization;
using System.Runtime.InteropServices;

namespace SapB1ExcelHelper.Services.Sap;

/// <summary>
/// Talks to the running SAP Business One client through its UI API
/// (SAPbouiCOM.SboGuiApi over COM, late bound). Create, use and dispose it on
/// one STA thread: see <see cref="SapUiApiService"/>.
/// </summary>
internal sealed class SapUiApiClient : ISapUi, IDisposable
{
    private const string ProgId = "SAPbouiCOM.SboGuiApi";

    // SAP's published connection string for development add-ons. The company
    // SAP 9.2 client accepts it without an add-on identifier (probe, Dec 2026).
    private const string ConnectionString =
        "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056";

    // Data > Find: switches the active document window to Find mode (empty).
    // Not the window's own "Find" button (item 1 in Find mode), which searches.
    private const string FindMenu = "1281";

    // Data > Add: switches the active document window to a new, empty document.
    // Not the window's own "Add" button (item 1), which saves. Unavailable while
    // the window is already a new document, so clearing goes through Find first.
    private const string NewDocumentMenu = "1282";

    private const int MatrixItemType = 127;
    private const int MaxListRows = 10;
    private const int MaxListColumns = 5;

    // Windows RPC errors that mean SAP closed or restarted.
    private static readonly HashSet<int> DisconnectedErrors = new()
    {
        unchecked((int)0x80010108), // RPC_E_DISCONNECTED
        unchecked((int)0x800706BA), // RPC_S_SERVER_UNAVAILABLE
        unchecked((int)0x800706BE) // RPC_S_CALL_FAILED
    };

    private readonly Dictionary<string, dynamic> _forms = new(StringComparer.Ordinal);
    private readonly Dictionary<string, dynamic> _specifics = new(StringComparer.Ordinal);
    private object? _gui;
    private dynamic? _application;

    /// <summary>Connects on first use and reconnects when SAP was restarted.</summary>
    public void EnsureConnected()
    {
        ClearCache();
        if (_application is not null)
        {
            try
            {
                _ = Number((object)_application.Forms.Count);
                return;
            }
            catch (Exception exception)
            {
                AppLogger.Error("SAP_RECONNECT", exception.Message);
                Disconnect();
            }
        }

        var type = Type.GetTypeFromProgID(ProgId, throwOnError: false)
            ?? throw new SapConnectionException(
                "The SAP Business One UI API is not installed on this PC (SAPbouiCOM.SboGuiApi is not registered).");
        object? gui = null;
        try
        {
            gui = Activator.CreateInstance(type)
                ?? throw new SapConnectionException("Windows could not start the SAP Business One UI API.");
            dynamic api = gui;
            api.Connect(ConnectionString);
            _application = api.GetApplication(-1);
            _gui = gui;
        }
        catch (Exception exception) when (exception is not SapConnectionException)
        {
            Release(gui);
            throw new SapConnectionException(SapConnectionDiagnostics.Explain(exception), exception);
        }
        catch
        {
            Release(gui);
            throw;
        }
    }

    /// <summary>Drops the window and field objects of the finished run.</summary>
    public void EndRun()
    {
        ClearCache();
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    public SapFormInfo GetActiveForm() => Call("reading the active SAP window", () =>
    {
        dynamic form = SapApplication.Forms.ActiveForm;
        var uid = Text((object)form.UniqueID);
        _forms[uid] = form;
        var title = Safe(() => Text((object)form.Title));
        return new SapFormInfo(uid, Text((object)form.TypeEx), Number((object)form.Mode), title);
    });

    public string GetValue(string formUid, string itemUid) =>
        Call($"reading field {itemUid}", () => Text((object)Specific(formUid, itemUid).Value));

    public void SetValue(string formUid, string itemUid, string value) =>
        Call($"setting field {itemUid}", () => { Specific(formUid, itemUid).Value = value; });

    public int GetRowCount(string formUid, string matrixUid) =>
        Call($"counting the rows of table {matrixUid}", () => Number((object)Specific(formUid, matrixUid).RowCount));

    public string GetCellValue(string formUid, string matrixUid, string columnUid, int row) =>
        Call($"reading row {row} column {columnUid}", () =>
            Text((object)Specific(formUid, matrixUid).GetCellSpecific(columnUid, row).Value));

    public void SetCellValue(string formUid, string matrixUid, string columnUid, int row, string value) =>
        Call($"setting row {row} column {columnUid}", () =>
        {
            Specific(formUid, matrixUid).GetCellSpecific(columnUid, row).Value = value;
        });

    public void SelectCellValue(string formUid, string matrixUid, string columnUid, int row, string value) =>
        Call($"choosing row {row} column {columnUid}", () =>
        {
            // One argument: SearchKey defaults to psk_ByValue (SDK: "Optional ByVal SearchKey As
            // BoSearchKey = psk_ByValue"; psk_ByValue = 0, psk_ByDescription = 1, psk_Index = 2).
            // Read-back afterwards catches a wrong entry either way.
            Specific(formUid, matrixUid).GetCellSpecific(columnUid, row).Select(value);
        });

    public IReadOnlyList<string> DescribeList(string formUid)
    {
        var lines = new List<string>();
        try
        {
            dynamic items = GetForm(formUid).Items;
            var itemCount = Number((object)items.Count);
            for (var index = 0; index < itemCount; index++)
            {
                dynamic item = items.Item(index);
                if (Number((object)item.Type) != MatrixItemType)
                {
                    continue;
                }

                dynamic matrix = item.Specific;
                dynamic columns = matrix.Columns;
                var columnCount = Number((object)columns.Count);
                var visibleColumns = new List<dynamic>();
                var titles = new List<string>();
                for (var columnIndex = 0; columnIndex < columnCount && visibleColumns.Count < MaxListColumns; columnIndex++)
                {
                    dynamic column = columns.Item(columnIndex);
                    if (Convert.ToBoolean((object)column.Visible, CultureInfo.InvariantCulture))
                    {
                        visibleColumns.Add(column);
                        titles.Add(Text((object)column.Title));
                    }
                }

                var rowCount = Number((object)matrix.RowCount);
                lines.Add($"{rowCount} row(s): {string.Join(" | ", titles)}");
                for (var row = 1; row <= Math.Min(rowCount, MaxListRows); row++)
                {
                    var values = new List<string>();
                    foreach (var column in visibleColumns)
                    {
                        values.Add(Safe(() => Text((object)column.Cells.Item(row).Specific.Value)));
                    }

                    var selected = Safe(() => Convert.ToBoolean((object)matrix.IsRowSelected(row), CultureInfo.InvariantCulture) ? "*" : " ");
                    lines.Add($"{selected}{row}. {string.Join(" | ", values)}");
                }
            }
        }
        catch (Exception exception)
        {
            lines.Add($"(could not read the list: {exception.Message})");
        }

        return lines;
    }

    public SapColumnInfo? GetColumn(string formUid, string matrixUid, string columnUid) =>
        Call($"reading column {columnUid}", () =>
        {
            dynamic column;
            try
            {
                column = Specific(formUid, matrixUid).Columns.Item(columnUid);
            }
            catch (COMException exception) when (!DisconnectedErrors.Contains(exception.ErrorCode))
            {
                return null; // SAP: no column with this id
            }

            return new SapColumnInfo(
                Safe(() => Text((object)column.Title)),
                Convert.ToBoolean((object)column.Visible, CultureInfo.InvariantCulture));
        });

    public void ShowColumn(string formUid, string matrixUid, string columnUid) =>
        Call($"showing column {columnUid}", () =>
        {
            Specific(formUid, matrixUid).Columns.Item(columnUid).Visible = true;
        });

    public void EnterFindMode() => Call("switching to Find mode", () => ActivateMenu(FindMenu));

    public void StartNewDocument() => Call("starting a new document", () => ActivateMenu(NewDocumentMenu));

    private void ActivateMenu(string menuUid)
    {
        dynamic menus = SapApplication.Menus;
        if (!Convert.ToBoolean((object)menus.Exists(menuUid), CultureInfo.InvariantCulture))
        {
            throw new SapUiException($"SAP has no menu {menuUid}");
        }

        dynamic menu = menus.Item(menuUid);
        var caption = Safe(() => Text((object)menu.String)).Replace("&", string.Empty, StringComparison.Ordinal);
        if (!Convert.ToBoolean((object)menu.Enabled, CultureInfo.InvariantCulture))
        {
            throw new SapUiException($"SAP's \"{caption}\" menu ({menuUid}) is not available for this window");
        }

        try
        {
            SapApplication.ActivateMenuItem(menuUid);
        }
        finally
        {
            // The window may now show a different document.
            ClearCache();
        }
    }

    public void Dispose() => Disconnect();

    private dynamic SapApplication =>
        _application ?? throw new SapConnectionException("The helper is not connected to SAP.");

    private dynamic GetForm(string formUid)
    {
        if (!_forms.TryGetValue(formUid, out var form))
        {
            form = SapApplication.Forms.Item(formUid);
            _forms[formUid] = form;
        }

        return form;
    }

    private dynamic Specific(string formUid, string itemUid)
    {
        var key = formUid + "\u001F" + itemUid;
        if (!_specifics.TryGetValue(key, out var specific))
        {
            specific = GetForm(formUid).Items.Item(itemUid).Specific;
            _specifics[key] = specific;
        }

        return specific;
    }

    private T Call<T>(string action, Func<T> call)
    {
        try
        {
            return call();
        }
        catch (COMException exception)
        {
            if (DisconnectedErrors.Contains(exception.ErrorCode))
            {
                Disconnect();
                throw new SapConnectionException("Lost the connection to SAP (was SAP closed?). Check SAP, then press the hotkey again.", exception);
            }

            throw new SapUiException(exception.Message.Trim(), exception.ErrorCode, exception);
        }
        catch (Exception exception) when (exception is not SapUiException and not SapConnectionException and not OperationCanceledException)
        {
            throw new SapUiException($"Error while {action}: {exception.Message.Trim()}", exception.HResult, exception);
        }
    }

    private void Call(string action, Action call) => Call(action, () =>
    {
        call();
        return true;
    });

    private void ClearCache()
    {
        _forms.Clear();
        _specifics.Clear();
    }

    private void Disconnect()
    {
        ClearCache();
        Release(_application);
        Release(_gui);
        _application = null;
        _gui = null;
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    private static void Release(object? comObject)
    {
        try
        {
            if (comObject is not null && Marshal.IsComObject(comObject))
            {
                _ = Marshal.FinalReleaseComObject(comObject);
            }
        }
        catch
        {
            // Releasing a dead connection must not hide the real error.
        }
    }

    private static string Text(object? value) => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;

    private static int Number(object? value) => Convert.ToInt32(value, CultureInfo.InvariantCulture);

    private static string Safe(Func<string> read)
    {
        try
        {
            return read();
        }
        catch (Exception exception)
        {
            return $"<{exception.Message.Trim()}>";
        }
    }
}
