using System.Diagnostics;
using VbaLoop.Core;
using Xunit;

namespace VbaLoop.Tests;

public class StderrPumpTests
{
    [Fact]
    public void BlockedWriter_NeverBlocksPostOrDispose()
    {
        // stderr 읽기가 멈춘 파이프 흉내: 첫 쓰기부터 영원히 반환되지 않는다(이슈 #8)
        using var release = new ManualResetEventSlim(false);
        var pump = new StderrPump(_ => release.Wait());
        var sw = Stopwatch.StartNew();
        for (int i = 0; i < 1000; i++) pump.Post($"line {i}");
        pump.Dispose();
        Assert.True(sw.ElapsedMilliseconds < 5000, $"took {sw.ElapsedMilliseconds}ms");
        release.Set();
    }

    [Fact]
    public void WorkingWriter_GetsLinesInOrderBeforeDisposeReturns()
    {
        var got = new List<string>();
        var pump = new StderrPump(l => { lock (got) got.Add(l); });
        pump.Post("a");
        pump.Post("b");
        pump.Dispose();
        Assert.Equal(new[] { "a", "b" }, got);
    }
}
