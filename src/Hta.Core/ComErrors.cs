using System.Runtime.InteropServices;

namespace Hta.Core;

/// <summary>
/// COM 连接层故障的识别。
///
/// 这些 HRESULT 的共同点是：<b>对端进程已经不在了</b>（被用户关掉、自己崩了、重启了），
/// 本地的 RCW 还在，但每次调用都会立刻失败（实测 5ms）。对这类错误重连一次就能恢复，
/// 而业务错误（0x800A03EC 之类）重试没有意义，不能混为一谈。
/// </summary>
public static class ComErrors
{
    /// <summary>RPC_S_SERVER_UNAVAILABLE：对端进程没了。</summary>
    public const int ServerUnavailable = unchecked((int)0x800706BA);

    /// <summary>RPC_S_CALL_FAILED：调用过程中连接断了。</summary>
    public const int CallFailed = unchecked((int)0x800706BE);

    /// <summary>RPC_S_CALL_FAILED_DNE。</summary>
    public const int CallFailedDne = unchecked((int)0x800706BF);

    /// <summary>RPC_E_SERVER_DIED_DNE / RPC_E_DISCONNECTED：服务端已死。</summary>
    public const int ServerDied = unchecked((int)0x80010108);

    /// <summary>MK_E_UNAVAILABLE：ROT 里登记的实例已经不可用了。</summary>
    public const int NotAvailable = unchecked((int)0x800401E3);

    /// <summary>RPC_E_DISCONNECTED 的另一条路径。</summary>
    public const int Disconnected = unchecked((int)0x8001010E);

    /// <summary>这条异常是不是"连接断了、值得重连一次"。</summary>
    /// <remarks>
    /// 除了 RPC 层错误，还要认 <see cref="InvalidComObjectException"/>：
    /// 对端进程死了以后，再摸本地那个 RCW 会抛
    /// "COM object that has been separated from its underlying RCW cannot be used."，
    /// 它根本不是 COMException——只按 COMException 过滤会漏掉，守护进程就一直坏在这个对象上。
    /// </remarks>
    public static bool IsStale(Exception ex) => ex switch
    {
        InvalidComObjectException => true,
        COMException com => IsStale(com.HResult),
        _ => false,
    };

    /// <summary>这个 HRESULT 是不是"连接断了、值得重连一次"。</summary>
    public static bool IsStale(int hresult) =>
        hresult is ServerUnavailable or CallFailed or CallFailedDne or ServerDied or NotAvailable or Disconnected
            or ObjectDisconnected;

    /// <summary>CO_E_OBJNOTCONNECTED：RCW 已经和它的服务端"分离"。</summary>
    public const int ObjectDisconnected = unchecked((int)0x800401FD);

    /// <summary>RPC_E_CALL_REJECTED：对端 UI 线程正忙（例如上一个实例正在收尾），本次调用<b>没有执行</b>。</summary>
    public const int CallRejected = unchecked((int)0x80010001);

    /// <summary>RPC_E_SERVERCALL_RETRYLATER：服务端明确要求稍后再调。</summary>
    public const int RetryLater = unchecked((int)0x8001010A);

    /// <summary>RPC_E_SERVERCALL_REJECTED：服务端拒绝了这次调用。</summary>
    public const int ServerCallRejected = unchecked((int)0x8001010B);

    /// <summary>
    /// 这条异常是不是"对端忙、隔一会儿再试就好"。
    /// <para>
    /// 和 <see cref="IsStale(Exception)"/> 的区别：连接断了要重连（换实例），对端忙只要等——
    /// 批量跑的时候出现过 <c>excel.open</c> 报 0x80010001「被呼叫方拒绝接收呼叫」，
    /// 等几百毫秒再调就正常了。
    /// </para>
    /// </summary>
    public static bool IsBusy(Exception ex) => ex switch
    {
        COMException com => IsBusy(com.HResult),
        System.Reflection.TargetInvocationException { InnerException: not null } tie => IsBusy(tie.InnerException),
        _ => false,
    };

    /// <summary>这个 HRESULT 是不是"对端忙、可以重试"。</summary>
    public static bool IsBusy(int hresult) =>
        hresult is CallRejected or RetryLater or ServerCallRejected;

    /// <summary>剥到最内层的真实异常（InvokeMember 会套好几层 TargetInvocationException）。</summary>
    public static Exception Unwrap(Exception ex)
    {
        while (ex is System.Reflection.TargetInvocationException && ex.InnerException is not null)
            ex = ex.InnerException;
        while (ex is not COMException && ex.InnerException is not null)
            ex = ex.InnerException;
        return ex;
    }
}