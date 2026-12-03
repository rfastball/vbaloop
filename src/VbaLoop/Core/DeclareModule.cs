using System.Text.RegularExpressions;

namespace VbaLoop.Core;

/// <summary>
/// VBE는 이미 있는 구성 요소에 코드를 다시 넣을 때마다(DeleteLines+AddFromString) Declare 문마다 내부 기록을
/// 한 세대씩 쌓고 지우지 않는다. Declare 수 x 재주입 횟수가 약 2,000에 닿으면 컴파일이 "메모리가 부족합니다"로
/// 실패한다(이슈 #9, 실측: Declare 200개 모듈 10세대째 실패, Declare 없는 모듈은 무관, 새로 만든 구성 요소는 0부터).
/// 그래서 Declare가 있는 표준 모듈은 제자리 교체 대신 구성 요소를 다시 만든다.
/// </summary>
public static class DeclareModule
{
    private static readonly Regex DeclareLine = new(@"^\s*(?:(?:Public|Private|Global)\s+)?Declare\s",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static bool HasDeclare(IEnumerable<string> lines) => lines.Any(DeclareLine.IsMatch);
}
