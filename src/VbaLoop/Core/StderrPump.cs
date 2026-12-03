using System.Collections.Concurrent;

namespace VbaLoop.Core;

/// <summary>
/// 감시 루프가 stderr를 직접 쓰지 않게 하는 줄 펌프. 읽는 쪽(에이전트 셸 등)이 파이프 읽기를 멈추면 동기 쓰기가
/// 영원히 반환되지 않고, 같은 루프의 deadline·강제 종료도 함께 멈춘다(이슈 #8, 실측). 줄은 전용 스레드가 쓰고,
/// 큐가 차면 버린다 — 진행 표시는 최선 노력이다.
/// </summary>
public sealed class StderrPump : IDisposable
{
    private readonly BlockingCollection<string> _queue = new(boundedCapacity: 64);
    private readonly Thread _thread;

    public StderrPump(Action<string> write)
    {
        _thread = new Thread(() =>
        {
            foreach (var line in _queue.GetConsumingEnumerable())
                try { write(line); } catch { /* 출력 실패는 감시를 막지 않는다 */ }
        }) { IsBackground = true, Name = "vbaloop-stderr" };
        _thread.Start();
    }

    /// <summary>막히지 않는다. 큐가 차면(쓰기가 막힌 상태) 줄을 버린다.</summary>
    public void Post(string line) => _queue.TryAdd(line);

    /// <summary>남은 줄을 잠시 비워 뒤따르는 출력과 순서를 지킨다. 쓰기가 막혀 있으면 기다리지 않고 넘어간다.</summary>
    public void Dispose()
    {
        _queue.CompleteAdding();
        _thread.Join(1000);
    }
}
