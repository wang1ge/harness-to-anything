using System.Collections.Concurrent;

namespace Hta.Core;

/// <summary>
/// 一条常驻的 STA 线程 + 队列：所有 COM 调用都排到它上面执行。
///
/// 为什么必须有它：COM 对象住在创建它的 apartment 里。线程一退出，apartment 就被拆掉，
/// 那个 RCW 随即"分离"，之后每次调用都报
/// "COM object that has been separated from its underlying RCW cannot be used."。
/// 所以持有 Excel 实例的线程必须活到进程结束 —— 这也正是 hta serve 的存活方式。
/// </summary>
public sealed class StaDispatcher
{
    private readonly BlockingCollection<(Func<object?> Work, TaskCompletionSource<object?> Done)> _queue = new();
    private readonly Thread _thread;

    public StaDispatcher(string name = "hta-com-sta")
    {
        _thread = new Thread(Loop) { IsBackground = true, Name = name };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    /// <summary>所有活都跑在这条线程上（用来测"是不是同一条线程"）。</summary>
    public int ThreadId => _thread.ManagedThreadId;

    /// <summary>在 COM 线程上跑一段活并等结果；异常原样抛回调用方。</summary>
    public T Run<T>(Func<T> work)
    {
        var done = new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        _queue.Add((() => work(), done));
        return (T)done.Task.GetAwaiter().GetResult()!;
    }

    private void Loop()
    {
        foreach (var (work, done) in _queue.GetConsumingEnumerable())
        {
            try
            {
                done.TrySetResult(work());
            }
            catch (Exception ex)
            {
                done.TrySetException(ex);
            }
        }
    }
}