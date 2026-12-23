using System.Reflection;

namespace VbaLoop.Core;

/// <summary>
/// 실행 중일 수 있는 exe 교체(설계 §12.5). Windows는 실행 중인 exe를 지우거나 덮어쓸 수 없지만 이름은
/// 바꿀 수 있다 — 대상을 vbaloop.exe.old로 옮기고 새 exe를 원래 이름으로 복사한다. .old는 다음 기동에서
/// 지운다(CleanupOld). 복사가 실패하면 .old를 되돌려 설치본이 비지 않게 한다.
/// </summary>
public static class SelfReplace
{
    public const string OldSuffix = ".old";

    /// <summary>newExe를 target 자리에 설치. target이 없으면 그냥 복사. 실패 시 CliError(원상 복구 후).</summary>
    public static void Replace(string newExe, string target)
    {
        if (Environment.ProcessPath != null && PathDrift.SamePath(Environment.ProcessPath, target))
            LoadReferencedAssemblies();
        Directory.CreateDirectory(Path.GetDirectoryName(target)!);
        string? moved = null;
        if (File.Exists(target))
        {
            moved = target + OldSuffix;
            if (!TryDelete(moved))
                moved = $"{target}.{Guid.NewGuid().ToString("N")[..8]}{OldSuffix}"; // 이전 .old가 아직 실행 중
            try
            {
                File.Move(target, moved);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                throw new CliError($"Could not move the existing exe: {e.Message}", $"Close any program using {target} and retry");
            }
        }
        try
        {
            File.Copy(newExe, target, overwrite: false);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            if (moved != null)
            {
                try { File.Move(moved, target, overwrite: true); } catch { /* 아래 에러가 상황을 말한다 */ }
            }
            throw new CliError($"Failed to copy new exe: {e.Message}", "Retry vbaloop update shortly");
        }
    }

    /// <summary>
    /// 이 exe가 참조하는 어셈블리를 모두 메모리에 올린다. 단일 파일 exe는 어셈블리를 처음 쓸 때 자기 exe
    /// 경로에서 읽으므로, 그 자리를 새 exe로 바꾼 뒤에 처음 쓰면 FileNotFoundException이 난다
    /// (실측 2026-12-23, 0.7.0 -> 0.7.1: 종료 정리의 System.Threading.Thread).
    /// </summary>
    internal static void LoadReferencedAssemblies()
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var queue = new Queue<Assembly>();
        queue.Enqueue(typeof(SelfReplace).Assembly);
        while (queue.TryDequeue(out var assembly))
        {
            foreach (var name in assembly.GetReferencedAssemblies())
            {
                if (!seen.Add(name.Name!)) continue;
                try { queue.Enqueue(Assembly.Load(name)); }
                catch (Exception e) when (e is IOException or BadImageFormatException) { /* 배포에 없는 선택 참조 */ }
            }
        }
    }

    /// <summary>dir의 vbaloop.exe*.old를 best-effort로 지운다(아직 실행 중이면 다음 기회에).</summary>
    public static int CleanupOld(string dir)
    {
        int n = 0;
        try
        {
            foreach (var f in Directory.EnumerateFiles(dir, "*" + OldSuffix))
            {
                var name = Path.GetFileName(f);
                if (!name.StartsWith("vbaloop.exe", StringComparison.OrdinalIgnoreCase)) continue;
                if (TryDelete(f)) n++;
            }
        }
        catch
        {
            // 정리는 부수적 — 실패가 명령을 깨면 안 된다
        }
        return n;
    }

    private static bool TryDelete(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
            return true;
        }
        catch
        {
            return false;
        }
    }
}
