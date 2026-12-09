namespace CellTrace.Tests.Presentation;

/// <summary>
/// Runs async test code the way the window's UI thread does: every continuation queues back to one thread,
/// so view model code never runs alongside the test body. Without it, continuations run on the thread pool.
/// </summary>
internal static class SingleThreadedContext
{
    public static void Run(Func<Task> body)
    {
        var previous = SynchronizationContext.Current;
        var context = new QueueContext();
        SynchronizationContext.SetSynchronizationContext(context);
        try
        {
            var task = body();
            task.ContinueWith(_ => context.Complete(), TaskScheduler.Default);
            context.RunUntilComplete();
            task.GetAwaiter().GetResult();
        }
        finally
        {
            SynchronizationContext.SetSynchronizationContext(previous);
        }
    }

    private sealed class QueueContext : SynchronizationContext
    {
        private readonly Queue<(SendOrPostCallback Callback, object? State)> _queue = new();
        private bool _completed;

        public override void Post(SendOrPostCallback d, object? state)
        {
            lock (_queue)
            {
                if (_completed)
                {
                    // Work that outlives the test runs on the thread pool instead.
                    ThreadPool.QueueUserWorkItem(_ => d(state));
                    return;
                }
                _queue.Enqueue((d, state));
                Monitor.Pulse(_queue);
            }
        }

        public override void Send(SendOrPostCallback d, object? state) =>
            throw new NotSupportedException("Tests post to the UI thread; they never block on it.");

        public void Complete()
        {
            lock (_queue)
            {
                _completed = true;
                Monitor.Pulse(_queue);
            }
        }

        public void RunUntilComplete()
        {
            while (true)
            {
                (SendOrPostCallback Callback, object? State) next;
                lock (_queue)
                {
                    while (_queue.Count == 0 && !_completed)
                        Monitor.Wait(_queue);
                    if (_queue.Count == 0)
                        return;
                    next = _queue.Dequeue();
                }
                next.Callback(next.State);
            }
        }
    }
}
