using System.Collections.Concurrent;
using System.Collections.Generic;

namespace dnGREP.Common
{
    /// <summary>
    /// Collects folder enumeration failures so a search can keep going and still
    /// show the folders that could not be listed.
    /// </summary>
    public static class EnumerationFailures
    {
        private static readonly ConcurrentQueue<Failure> failures = new();

        public static void Clear()
        {
            while (failures.TryDequeue(out Failure _))
            {
            }
        }

        public static void Record(string path, int errorCode, string errorMessage)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return;
            }

            failures.Enqueue(new Failure(path, errorCode, errorMessage ?? string.Empty));
        }

        public static IReadOnlyList<Failure> Drain()
        {
            List<Failure> drained = [];
            while (failures.TryDequeue(out Failure failure))
            {
                drained.Add(failure);
            }

            return drained;
        }

        public readonly record struct Failure(string Path, int ErrorCode, string ErrorMessage)
        {
            public string ToDisplayMessage()
            {
                if (string.IsNullOrWhiteSpace(ErrorMessage))
                {
                    return $"Failed to enumerate folder '{Path}' (error {ErrorCode})";
                }

                return $"Failed to enumerate folder '{Path}': {ErrorMessage}";
            }
        }
    }
}
