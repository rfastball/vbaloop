using VbaLoop.Core;
using Xunit;

namespace VbaLoop.Tests;

public class DeclareModuleTests
{
    [Theory]
    [InlineData("Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long")]
    [InlineData("Declare Sub Sleep Lib \"kernel32\" (ByVal ms As Long)")]
    [InlineData("    Public Declare PtrSafe Function OpenClipboard Lib \"user32\" (ByVal h As LongPtr) As Long")]
    [InlineData("global declare function X lib \"y\" () as long")]
    public void DeclareStatement_Detected(string line)
        => Assert.True(DeclareModule.HasDeclare(new[] { "Option Explicit", line }));

    [Theory]
    [InlineData("' Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long")]
    [InlineData("Dim Declared As Boolean")]
    [InlineData("Private DeclareCount As Long")]
    [InlineData("Debug.Print \"Declare\"")]
    public void NonDeclare_NotDetected(string line)
        => Assert.False(DeclareModule.HasDeclare(new[] { line }));
}
