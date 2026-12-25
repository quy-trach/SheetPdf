using System.Collections;
using System.Collections.Concurrent;
using System.Reflection;

namespace SheetPdf.Template;

/// <summary>
/// Resolves dotted property paths (e.g., <c>Customer.Address.City</c>) across POCOs, records, anonymous objects, and dictionaries.
/// </summary>
internal static class DataBinder
{
    private static readonly ConcurrentDictionary<Type, Dictionary<string, PropertyInfo>> PropertyCache = new();
    private static readonly ConcurrentDictionary<Type, bool> GenericReadOnlyDictCache = new();

    public static bool TryResolvePath(object? rootModel, string path, out object? value)
    {
        value = null;
        if (rootModel is null || string.IsNullOrWhiteSpace(path))
        {
            return false;
        }

        object? current = rootModel;
        ReadOnlySpan<char> remaining = path.AsSpan().Trim();

        while (!remaining.IsEmpty)
        {
            int dotIndex = remaining.IndexOf('.');
            ReadOnlySpan<char> segmentSpan = dotIndex >= 0 ? remaining[..dotIndex] : remaining;
            string segment = segmentSpan.Trim().ToString();
            if (segment.Length == 0)
            {
                return false;
            }

            if (current is null)
            {
                value = null;
                return true;
            }

            if (!TryGetMember(current, segment, out current))
            {
                value = null;
                return false;
            }

            if (dotIndex < 0)
            {
                break;
            }

            remaining = remaining[(dotIndex + 1)..];
        }

        value = current;
        return true;
    }

    public static bool IsRepeatingCollectionRoot(object? rootModel, string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return false;
        }

        int dotIndex = path.IndexOf('.', StringComparison.Ordinal);
        if (dotIndex <= 0)
        {
            return false;
        }

        string tail = path[(dotIndex + 1)..].Trim();
        if (string.Equals(tail, "$index", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        string firstSegment = path[..dotIndex].Trim();
        if (rootModel is null)
        {
            return false;
        }

        return TryGetMember(rootModel, firstSegment, out object? rootValue) &&
               IsRepeatingCollectionValue(rootValue);
    }

    public static bool IsRepeatingCollectionValue(object? candidate)
    {
        if (candidate is null or string or byte[])
        {
            return false;
        }

        if (candidate is IDictionary)
        {
            return false;
        }

        Type type = candidate.GetType();
        if (IsGenericReadOnlyDictionary(type))
        {
            return false;
        }

        return candidate is IEnumerable;
    }

    public static bool TryGetMember(object target, string memberName, out object? value)
    {
        if (target is IDictionary<string, object?> typedDict)
        {
            if (typedDict.TryGetValue(memberName, out value))
            {
                return true;
            }

            foreach (KeyValuePair<string, object?> kvp in typedDict)
            {
                if (string.Equals(kvp.Key, memberName, StringComparison.OrdinalIgnoreCase))
                {
                    value = kvp.Value;
                    return true;
                }
            }

            value = null;
            return false;
        }

        if (target is IDictionary nonGenericDict)
        {
            if (nonGenericDict.Contains(memberName))
            {
                value = nonGenericDict[memberName];
                return true;
            }

            foreach (DictionaryEntry entry in nonGenericDict)
            {
                if (entry.Key is string keyStr &&
                    string.Equals(keyStr, memberName, StringComparison.OrdinalIgnoreCase))
                {
                    value = entry.Value;
                    return true;
                }
            }

            value = null;
            return false;
        }

        Type type = target.GetType();
        if (IsGenericReadOnlyDictionary(type))
        {
            return TryReadFromGenericDictionaryReflection(target, memberName, out value);
        }

        Dictionary<string, PropertyInfo> map = PropertyCache.GetOrAdd(type, BuildPropertyMap);
        if (map.TryGetValue(memberName, out PropertyInfo? prop))
        {
            value = prop.GetValue(target);
            return true;
        }

        value = null;
        return false;
    }

    private static Dictionary<string, PropertyInfo> BuildPropertyMap(Type type)
    {
        PropertyInfo[] props = type.GetProperties(BindingFlags.Instance | BindingFlags.Public);

        // Two-pass insert: exact case wins when a type has case-colliding properties, while lookup stays OrdinalIgnoreCase
        Dictionary<string, PropertyInfo> map = new(props.Length, StringComparer.OrdinalIgnoreCase);
        foreach (PropertyInfo prop in props)
        {
            if (prop.GetIndexParameters().Length == 0 && prop.CanRead)
            {
                map.TryAdd(prop.Name, prop);
            }
        }

        return map;
    }

    private static bool IsGenericReadOnlyDictionary(Type type) =>
        GenericReadOnlyDictCache.GetOrAdd(type, static t =>
            t.GetInterfaces().Any(i =>
                i.IsGenericType &&
                i.GetGenericTypeDefinition() == typeof(IReadOnlyDictionary<,>) &&
                i.GetGenericArguments()[0] == typeof(string)));

    private static bool TryReadFromGenericDictionaryReflection(object dictObj, string key, out object? value)
    {
        if (dictObj is IEnumerable enumerable)
        {
            object? caseInsensitiveVal = null;
            bool foundCaseInsensitive = false;

            foreach (object? item in enumerable)
            {
                if (item is null)
                {
                    continue;
                }

                Type kvpType = item.GetType();
                string? k = kvpType.GetProperty("Key")?.GetValue(item) as string;
                if (k is null)
                {
                    continue;
                }

                if (string.Equals(k, key, StringComparison.Ordinal))
                {
                    value = kvpType.GetProperty("Value")?.GetValue(item);
                    return true;
                }

                if (!foundCaseInsensitive && string.Equals(k, key, StringComparison.OrdinalIgnoreCase))
                {
                    caseInsensitiveVal = kvpType.GetProperty("Value")?.GetValue(item);
                    foundCaseInsensitive = true;
                }
            }

            if (foundCaseInsensitive)
            {
                value = caseInsensitiveVal;
                return true;
            }
        }

        value = null;
        return false;
    }
}
