using SapB1ExcelHelper.Models;

namespace SapB1ExcelHelper.Services.Sap;

/// <summary>
/// The helper's entry point to SAP: keeps one UI API connection on its own STA
/// thread and fills invoices there.
/// </summary>
public sealed class SapUiApiService : IDisposable
{
    private readonly StaWorker _worker = new("SAP UI API");
    private readonly SupplierChoiceStore _choices;
    private SapUiApiClient? _client;
    private bool _disposed;

    public SapUiApiService(SupplierChoiceStore choices)
    {
        _choices = choices;
    }

    /// <summary>
    /// Fills the active, new A/P Invoice in SAP. Progress is reported on the
    /// caller's synchronization context when <paramref name="progress"/> is a
    /// <see cref="Progress{T}"/> created on the UI thread. An unsaved invoice that
    /// already has data stops with <see cref="SapInvoiceHasDataException"/> unless
    /// <paramref name="discardExisting"/> is true.
    /// </summary>
    public Task<SapWriteResult> WriteAsync(
        InvoiceClipboardData invoice,
        IProgress<SapWriteProgress>? progress,
        CancellationToken cancellationToken,
        bool discardExisting = false) =>
        _worker.RunAsync(() =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            _client ??= new SapUiApiClient();
            try
            {
                _client.EnsureConnected();
                var writer = new SapInvoiceWriter(_client, _choices, new SapWriterOptions
                {
                    Log = AppLogger.Detail
                });
                return writer.Write(invoice, progress, cancellationToken, discardExisting);
            }
            finally
            {
                _client.EndRun();
            }
        });

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        try
        {
            _worker.RunAsync(() =>
            {
                _client?.Dispose();
                _client = null;
            }).Wait(TimeSpan.FromSeconds(3));
        }
        catch (Exception exception)
        {
            AppLogger.Error("SAP_DISCONNECT_ERROR", exception.Message, exception);
        }

        _worker.Dispose();
    }
}
