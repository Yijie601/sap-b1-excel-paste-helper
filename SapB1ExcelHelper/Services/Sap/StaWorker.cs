using System.Collections.Concurrent;

namespace SapB1ExcelHelper.Services.Sap;

/// <summary>
/// One background STA thread that owns the SAP UI API COM objects. All SAP
/// calls run here, one job at a time, so the helper window never freezes while
/// SAP is busy and COM objects never cross threads.
/// </summary>
internal sealed class StaWorker : IDisposable
{
    private readonly BlockingCollection<Action> _jobs = new();
    private readonly Thread _thread;

    public StaWorker(string name)
    {
        _thread = new Thread(RunJobs)
        {
            IsBackground = true,
            Name = name
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    public Task<T> RunAsync<T>(Func<T> job)
    {
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            _jobs.Add(() =>
            {
                try
                {
                    completion.SetResult(job());
                }
                catch (Exception exception)
                {
                    completion.SetException(exception);
                }
            });
        }
        catch (InvalidOperationException)
        {
            completion.SetException(new ObjectDisposedException(nameof(StaWorker)));
        }

        return completion.Task;
    }

    public Task RunAsync(Action job) => RunAsync(() =>
    {
        job();
        return true;
    });

    public void Dispose()
    {
        _jobs.CompleteAdding();
        _ = _thread.Join(TimeSpan.FromSeconds(3));
    }

    private void RunJobs()
    {
        // BlockingCollection waits pump COM messages on an STA thread.
        foreach (var job in _jobs.GetConsumingEnumerable())
        {
            job();
        }
    }
}
