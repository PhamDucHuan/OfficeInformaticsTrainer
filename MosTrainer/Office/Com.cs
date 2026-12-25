using System.Reflection;
using System.Runtime.InteropServices;

namespace MosTrainer.Office;

/// <summary>Tiện ích gọi COM late-binding (dynamic) để không phụ thuộc phiên bản Office.</summary>
public static class Com
{
    private const int RpcCallRejected = unchecked((int)0x80010001);  // Office đang mở hộp thoại
    private const int ExcelBusy = unchecked((int)0x800AC472);        // Excel đang ở chế độ sửa ô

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
        for (var e = ex; e != null; e = e.InnerException)
            if (e is COMException c && (c.HResult == RpcCallRejected || c.HResult == ExcelBusy))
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
