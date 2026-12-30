using System.Reflection;
using System.Runtime.InteropServices;
using System.Diagnostics;

namespace MosTrainer.Office;

/// <summary>Tiện ích gọi COM late-binding (dynamic) để không phụ thuộc phiên bản Office.</summary>
public static class Com
{
    private const int RpcCallRejected = unchecked((int)0x80010001);  // Office đang mở hộp thoại
    private const int ExcelBusy = unchecked((int)0x800AC472);        // Excel đang ở chế độ sửa ô
    public static TimeSpan BusyCallTimeout { get; } = TimeSpan.FromSeconds(3);

    /// <summary>Lấy phần tử của collection: thử .Item(i), rồi indexer, rồi IDispatch thuần.</summary>
    public static dynamic Item(object collection, object index)
    {
        dynamic c = collection;
        try { return c.Item(index); }
        catch (Exception ex) when (!IsBusy(ex)) { }
        try { return c[index]; }
        catch (Exception ex) when (!IsBusy(ex)) { }
        return collection.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, collection, new[] { index });
    }

    /// <summary>Đọc thuộc tính qua IDispatch (dùng cho các đối tượng mà dynamic không đọc được, vd DocumentProperties).</summary>
    public static object Get(object obj, string name) =>
        obj.GetType().InvokeMember(name, BindingFlags.GetProperty, null, obj, null);

    /// <summary>Office trả về bool, hoặc MsoTriState (-1 = true), hoặc 9999999 / DBNull khi "hỗn hợp".</summary>
    public static bool True(object v)
    {
        switch (v)
        {
            case null or DBNull: return false;
            case bool b: return b;
            default:
                try
                {
                    var n = Convert.ToInt64(v);
                    return n == -1 || n == 1;
                }
                catch { return false; }
        }
    }

    public static int Int(object v) => v is null or DBNull ? 0 : Convert.ToInt32(v);
    public static double Dbl(object v) => v is null or DBNull ? 0 : Convert.ToDouble(v);
    public static string Str(object v) => v is null or DBNull ? "" : v.ToString();

    public static bool IsBusy(Exception ex)
    {
        if (ex is OfficeBusyTimeoutException) return true;
        for (var e = ex; e != null; e = e.InnerException)
            if (e is COMException c && (c.HResult == RpcCallRejected || c.HResult == ExcelBusy))
                return true;
        return false;
    }

    public static T RetryBusy<T>(Func<T> operation, TimeSpan? timeout = null)
    {
        var limit = timeout ?? BusyCallTimeout;
        if (limit <= TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(timeout));
        var elapsed = Stopwatch.StartNew();
        while (true)
        {
            try { return operation(); }
            catch (Exception ex) when (IsRpcBusy(ex))
            {
                var remaining = limit - elapsed.Elapsed;
                if (remaining <= TimeSpan.Zero) throw new OfficeBusyTimeoutException(limit, ex);
                int delay = Math.Max(1, Math.Min(100, (int)Math.Ceiling(remaining.TotalMilliseconds)));
                Thread.Sleep(delay);
            }
        }
    }

    private static bool IsRpcBusy(Exception ex)
    {
        for (var current = ex; current != null; current = current.InnerException)
            if (current is COMException error && (error.HResult == RpcCallRejected || error.HResult == ExcelBusy))
                return true;
        return false;
    }

    public static void Release(object o)
    {
        if (o != null && Marshal.IsComObject(o))
        {
            try { Marshal.FinalReleaseComObject(o); } catch { }
        }
    }

}

public sealed class OfficeBusyTimeoutException : TimeoutException
{
    public OfficeBusyTimeoutException(TimeSpan timeout, Exception innerException)
        : base($"Office remained busy for {timeout.TotalSeconds:0.#} seconds.", innerException) { }
}
