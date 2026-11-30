using System.Security.Cryptography;

namespace MarkdownWord.Core;

/// <summary>Helpers that exist on modern .NET but not on .NET Framework 4.8 (the Word add-in runtime).</summary>
internal static class Compat
{
    public static int Clamp(int value, int min, int max) => Math.Min(Math.Max(value, min), max);

    public static bool IsAsciiLetter(char c) => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z';

    public static string Sha256Hex(byte[] data)
    {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", string.Empty);
    }
}

#if NETFRAMEWORK
internal static class FrameworkPolyfills
{
    public static bool StartsWith(this string s, char c) => s.Length > 0 && s[0] == c;

    public static bool EndsWith(this string s, char c) => s.Length > 0 && s[s.Length - 1] == c;

    public static bool Contains(this string s, char c) => s.IndexOf(c) >= 0;

    public static bool TryAdd<TKey, TValue>(this Dictionary<TKey, TValue> d, TKey key, TValue value)
        where TKey : notnull
    {
        if (d.ContainsKey(key))
            return false;
        d.Add(key, value);
        return true;
    }

    public static TValue? GetValueOrDefault<TKey, TValue>(this Dictionary<TKey, TValue> d, TKey key)
        where TKey : notnull =>
        d.TryGetValue(key, out var v) ? v : default;
}
#endif
