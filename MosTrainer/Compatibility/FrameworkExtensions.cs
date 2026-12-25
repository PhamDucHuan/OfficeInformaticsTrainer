#if NETFRAMEWORK
using System.Text.RegularExpressions;

namespace MosTrainer.Compatibility;

internal static class FrameworkExtensions
{
    public static bool Contains(this string source, string value, StringComparison comparison) => source.IndexOf(value, comparison) >= 0;
    public static bool Contains(this string source, char value) => source.IndexOf(value) >= 0;
    public static HashSet<T> ToHashSet<T>(this IEnumerable<T> source, IEqualityComparer<T> comparer = null) => new(source, comparer);
    public static IOrderedEnumerable<T> Order<T>(this IEnumerable<T> source) => source.OrderBy(value => value);
    public static IEnumerable<T> TakeLast<T>(this IEnumerable<T> source, int count)
    {
        if (count <= 0) yield break;
        var queue = new Queue<T>();
        foreach (T value in source) { queue.Enqueue(value); if (queue.Count > count) queue.Dequeue(); }
        foreach (T value in queue) yield return value;
    }
    public static IEnumerable<T> DistinctBy<T, TKey>(this IEnumerable<T> source, Func<T, TKey> selector, IEqualityComparer<TKey> comparer = null)
    {
        var seen = new HashSet<TKey>(comparer);
        foreach (T value in source) if (seen.Add(selector(value))) yield return value;
    }
    public static TValue GetValueOrDefault<TKey, TValue>(this IReadOnlyDictionary<TKey, TValue> source, TKey key) => source.TryGetValue(key, out var value) ? value : default;
    public static void Deconstruct<TKey, TValue>(this KeyValuePair<TKey, TValue> pair, out TKey key, out TValue value) { key = pair.Key; value = pair.Value; }
    public static IEnumerable<TResult> Select<TResult>(this MatchCollection matches, Func<Match, TResult> selector) => matches.Cast<Match>().Select(selector);
    public static void ReadExactly(this Stream stream, byte[] buffer)
    {
        int offset = 0;
        while (offset < buffer.Length) { int read = stream.Read(buffer, offset, buffer.Length - offset); if (read == 0) throw new EndOfStreamException(); offset += read; }
    }
}

internal sealed class ReferenceEqualityComparer : IEqualityComparer<object>
{
    public static readonly ReferenceEqualityComparer Instance = new();
    public new bool Equals(object left, object right) => ReferenceEquals(left, right);
    public int GetHashCode(object value) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(value);
}
#endif
