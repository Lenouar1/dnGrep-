using System;
using System.Diagnostics;
using System.Threading.Tasks;

namespace dnGREP.Common
{
    /// <summary>
    /// Runs a per-file extraction with a timeout and honors search cancel while waiting.
    /// The work receives a token that is canceled on timeout or search cancel so cooperative
    /// extractors can stop. Kernel I/O and COM calls cannot always be aborted.
    /// </summary>
    public static class ExtractionGuard
    {
        public static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(60);

        public static T Run<T>(Func<T> work, PauseCancelToken pauseCancelToken, TimeSpan? timeout = null)
        {
            ArgumentNullException.ThrowIfNull(work);
            return Run(_ => work(), pauseCancelToken, timeout);
        }

        public static T Run<T>(Func<PauseCancelToken, T> work, PauseCancelToken pauseCancelToken, TimeSpan? timeout = null)
        {
            ArgumentNullException.ThrowIfNull(work);

            pauseCancelToken.WaitWhilePausedOrThrowIfCancellationRequested();

            TimeSpan limit = timeout ?? DefaultTimeout;
            PauseCancelTokenSource workCancel = new();
            Task<T> task = Task.Run(() => work(workCancel.Token));
            Stopwatch elapsed = Stopwatch.StartNew();

            try
            {
                while (true)
                {
                    SyncPause(pauseCancelToken, workCancel);

                    if (pauseCancelToken.IsCancellationRequested)
                    {
                        workCancel.Cancel();
                        Observe(task);
                        throw new OperationCanceledException(pauseCancelToken.CancellationToken);
                    }

                    TimeSpan remaining = limit - elapsed.Elapsed;
                    if (remaining <= TimeSpan.Zero)
                    {
                        if (task.IsCompleted)
                        {
                            return task.GetAwaiter().GetResult();
                        }

                        workCancel.Cancel();
                        Observe(task);
                        throw new TimeoutException($"Text extraction timed out after {limit.TotalSeconds:0} seconds");
                    }

                    int waitMs = (int)Math.Min(200, Math.Max(1, remaining.TotalMilliseconds));
                    try
                    {
                        if (task.Wait(waitMs))
                        {
                            return task.GetAwaiter().GetResult();
                        }
                    }
                    catch (AggregateException ex)
                    {
                        Exception inner = ex.InnerException ?? ex;
                        throw inner;
                    }
                }
            }
            finally
            {
                // The timed-out or canceled task may still be checking the token.
                task.ContinueWith(_ => workCancel.Dispose(), TaskScheduler.Default);
            }
        }

        private static void SyncPause(PauseCancelToken parent, PauseCancelTokenSource child)
        {
            if (parent.IsPaused && !child.IsPaused)
            {
                child.Pause();
            }
            else if (!parent.IsPaused && child.IsPaused)
            {
                child.Resume();
            }
        }

        private static void Observe<T>(Task<T> task)
        {
            task.ContinueWith(t =>
            {
                _ = t.Exception;
            }, TaskContinuationOptions.ExecuteSynchronously | TaskContinuationOptions.OnlyOnFaulted);
        }
    }
}
