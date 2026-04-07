using System.Reflection;

namespace Quri.Api.Extensions;

public static class ObjectMapperExtensions
{
    public static Dictionary<string, object?> ToDictionary(this object source)
    {
        var result = new Dictionary<string, object?>();
        var properties = source.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public);

        foreach (var property in properties)
        {
            if (!property.CanRead) continue;
            var value = property.GetValue(source);
            result[ToCamelCase(property.Name)] = NormalizeValue(value);
        }

        return result;
    }

    public static List<Dictionary<string, object?>> ToDictionaryList<T>(this IEnumerable<T> source)
        => source.Select(x => ((object)x!).ToDictionary()).ToList();

    private static object? NormalizeValue(object? value)
    {
        if (value is null) return null;

        var type = value.GetType();

        if (type.IsPrimitive || value is string || value is decimal || value is DateTime || value is DateTime? || value is Guid)
            return value;

        if (type.IsEnum)
            return value.ToString();

        if (value is System.IO.FileInfo fileInfo)
            return fileInfo.FullName;

        if (type.Namespace?.StartsWith("SUAEmisiones.Entidades") == true)
            return value.ToDictionary();

        return value.ToString();
    }

    private static string ToCamelCase(string value)
        => string.IsNullOrWhiteSpace(value) || char.IsLower(value[0])
            ? value
            : char.ToLowerInvariant(value[0]) + value[1..];
}
