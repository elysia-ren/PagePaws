using System.Collections;
using System.Runtime.InteropServices;

namespace DocBatchMaster.Engines.Com;

/// <summary>
/// 一次引擎操作里拿到的所有 COM 引用都登记在这里，操作结束后按相反顺序释放。
/// 不释放的话，长批次里这些引用会一直堆着，也是"调用了 Quit 引擎进程却还不退出"的常见原因。
/// </summary>
internal sealed class ComScope
{
    private readonly List<object> _rcws = new();

    /// <summary>登记一个 COM 引用，并原样返回，方便写在表达式里。</summary>
    public T Use<T>(T rcw)
        where T : class
    {
        if (!_rcws.Contains(rcw)) _rcws.Add(rcw);
        return rcw;
    }

    /// <summary>同 <see cref="Use{T}"/>，但允许引擎返回 null（例如 NextStoryRange 走到最后一段）。</summary>
    public T? UseOrNull<T>(T? rcw)
        where T : class
        => rcw is null ? null : Use(rcw);

    /// <summary>枚举 COM 集合，并在枚举结束后释放枚举器自身的 RCW。</summary>
    public IEnumerable<T> Enumerate<T>(IEnumerable collection)
        where T : class
    {
        var enumerator = collection.GetEnumerator();
        try
        {
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is T item) yield return item;
            }
        }
        finally
        {
            try
            {
                if (Marshal.IsComObject(enumerator)) Marshal.FinalReleaseComObject(enumerator);
            }
            catch (Exception)
            {
                // 枚举器可能已经被 GC 或引擎回收
            }
        }
    }

    public void ReleaseAll()
    {
        for (var i = _rcws.Count - 1; i >= 0; i--)
        {
            try { Marshal.FinalReleaseComObject(_rcws[i]); }
            catch (ArgumentException) { /* 不是 COM 引用 */ }
            catch (InvalidOperationException) { /* 已经释放过 */ }
        }
        _rcws.Clear();
    }
}
