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
        private readonly Queue<(SendOrPostCallback Callback, object? State)> queue = new();
        private bool completed;

        public override void Post(SendOrPostCallback d, object? state)
        {
            lock (queue)
            {
                if (completed)
                {
                    // Work that outlives the test runs on the thread pool instead.
                    ThreadPool.QueueUserWorkItem(_ => d(state));
                    return;
                }
                queue.Enqueue((d, state));
                Monitor.Pulse(queue);
            }
        }

        public override void Send(SendOrPostCallback d, object? state) =>
            throw new NotSupportedException("Tests post to the UI thread; they never block on it.");

        public void Complete()
        {
            lock (queue)
            {
                completed = true;
                Monitor.Pulse(queue);
            }
        }

        public void RunUntilComplete()
        {
            while (true)
            {
                (SendOrPostCallback Callback, object? State) next;
                lock (queue)
                {
                    while (queue.Count == 0 && !completed)
                        Monitor.Wait(queue);
                    if (queue.Count == 0)
                        return;
                    next = queue.Dequeue();
                }
                next.Callback(next.State);
            }
        }
    }
}
