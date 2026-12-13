// Polyfill: lets modern C# features compile on .NET Framework 4.8.
//
// C# 9 `record` types and `init` properties need the compiler to find this marker type.
// .NET 5+ ships it; .NET Framework 4.8 is older and doesn't. Declaring it ourselves (internal,
// so no other assembly sees it) is the standard, Microsoft-endorsed workaround.
// The compiler only checks that the type exists; it never calls it.
namespace System.Runtime.CompilerServices;

internal static class IsExternalInit
{
}
