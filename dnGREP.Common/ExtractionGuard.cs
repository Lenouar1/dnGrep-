using System;
using System.Diagnostics;
using System.Threading.Tasks;

namespace dnGREP.Common
{
    /// <summary>
    /// Runs a per-file extraction with a timeout and honors search cancel while waiting.
    /// Kernel I/O and COM calls cannot always be aborted; the waiter stops and the search continues.
    /// </summary>
    public static class ExtractionGuard
    {
        public static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(60);

        public static T Run<T>(Func<T> work, PauseCancelToken pauseCancelToken, TimeSpan? timeout = null)
        {
            ArgumentNullException.ThrowIfNull(work);

            pauseCancelToken.WaitWhilePausedOrThrowIfCancellationRequested();

            TimeSpan limit = timeout ?? DefaultTimeout;
            Task<T> task = Task.Run(work);
            Stopwatch elapsed = Stopwatch.StartNew();

            while (true)
            {
                if (pauseCancelToken.IsCancellationRequested)
                {
                    throw new OperationCanceledException(pauseCancelToken.CancellationToken);
                }

                TimeSpan remaining = limit - elapsed.Elapsed;
                if (remaining <= TimeSpan.Zero)
                {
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
                    if (inner is OperationCanceledException)
                    {
                        throw inner;
                    }

                    throw inner;
                }
            }
        }
    }
}
