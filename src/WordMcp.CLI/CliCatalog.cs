using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using WordMcp.Core.Attributes;
using WordMcp.Core.Commands.Document;

namespace WordMcp.CLI;

internal static partial class CliCatalog
{
    public static IReadOnlyList<CliCategory> Load()
    {
        var assembly = typeof(IDocumentCommands).Assembly;
        var xmlDocs = LoadXmlDocumentation(assembly);
        var categories = new List<CliCategory>();

        foreach (var type in assembly.GetTypes())
        {
            var service = type.GetCustomAttribute<ServiceCategoryAttribute>();
            if (service is null)
            {
                continue;
            }

            var tool = type.GetCustomAttribute<McpToolAttribute>();
            var toolName = tool?.ToolName ?? service.Category;
            var actions = type.GetMethods()
                .Select(method => (Method: method, Action: method.GetCustomAttribute<ServiceActionAttribute>()))
                .Where(item => item.Action is not null)
                .Select(item => BuildAction(toolName, type, item.Method, item.Action!.Action, xmlDocs))
                .OrderBy(action => action.Name, StringComparer.Ordinal)
                .ToArray();

            categories.Add(new CliCategory(
                toolName,
                tool?.Title ?? service.PascalName ?? toolName,
                tool?.Description,
                actions));
        }

        return categories.OrderBy(category => category.Name, StringComparer.Ordinal).ToArray();
    }

    private static CliAction BuildAction(
        string categoryName,
        Type declaringType,
        MethodInfo method,
        string actionName,
        IReadOnlyDictionary<string, XmlMemberDoc> xmlDocs)
    {
        var memberKey = BuildXmlMemberKey(declaringType, method);
        xmlDocs.TryGetValue(memberKey, out var memberDoc);

        var nullability = new NullabilityInfoContext();
        var parameters = method.GetParameters()
            .Where(parameter => parameter.ParameterType.Name != "IWordBatch")
            .Select(parameter =>
            {
                var parameterNullability = nullability.Create(parameter);
                var isNullable = Nullable.GetUnderlyingType(parameter.ParameterType) is not null
                    || (!parameter.ParameterType.IsValueType
                        && parameterNullability.ReadState != NullabilityState.NotNull);

                string? paramDoc = null;
                memberDoc?.Parameters.TryGetValue(parameter.Name!, out paramDoc);

                return new CliParameter(
                    parameter.Name!,
                    ToSnakeCase(parameter.Name!),
                    ToKebabCase(parameter.Name!),
                    parameter.ParameterType,
                    FormatDisplayType(parameter.ParameterType),
                    isNullable,
                    parameter.HasDefaultValue,
                    parameter.DefaultValue,
                    paramDoc);
            })
            .ToArray();

        return new CliAction(categoryName, actionName, memberDoc?.Summary, parameters);
    }

    public static string FormatDisplayType(Type type)
    {
        var underlying = Nullable.GetUnderlyingType(type) ?? type;
        if (underlying == typeof(string))
        {
            return "string";
        }

        if (underlying == typeof(int))
        {
            return "int";
        }

        if (underlying == typeof(double))
        {
            return "double";
        }

        if (underlying == typeof(bool))
        {
            return "bool";
        }

        if (underlying == typeof(IReadOnlyList<string>) || underlying == typeof(string[]))
        {
            return "string[] (JSON)";
        }

        if (underlying == typeof(IReadOnlyList<double>) || underlying == typeof(double[]))
        {
            return "double[] (JSON)";
        }

        return underlying.Name;
    }

    private static Dictionary<string, XmlMemberDoc> LoadXmlDocumentation(Assembly assembly)
    {
        var result = new Dictionary<string, XmlMemberDoc>(StringComparer.Ordinal);
        var location = assembly.Location;
        if (string.IsNullOrWhiteSpace(location))
        {
            return result;
        }

        var xmlPath = Path.ChangeExtension(location, ".xml");
        if (!File.Exists(xmlPath))
        {
            return result;
        }

        try
        {
            var document = XDocument.Load(xmlPath);
            var members = document.Root?.Element("members")?.Elements("member");
            if (members is null)
            {
                return result;
            }

            foreach (var member in members)
            {
                var name = member.Attribute("name")?.Value;
                if (string.IsNullOrWhiteSpace(name) || !name.StartsWith("M:", StringComparison.Ordinal))
                {
                    continue;
                }

                var summary = CleanXmlText(member.Element("summary"));
                var paramDocs = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var paramElement in member.Elements("param"))
                {
                    var paramName = paramElement.Attribute("name")?.Value;
                    var text = CleanXmlText(paramElement);
                    if (!string.IsNullOrWhiteSpace(paramName) && !string.IsNullOrWhiteSpace(text))
                    {
                        paramDocs[paramName] = text;
                    }
                }

                result[name] = new XmlMemberDoc(summary, paramDocs);
            }
        }
        catch (IOException)
        {
            // Optional help enrichment; ignore unreadable XML files.
        }
        catch (System.Xml.XmlException)
        {
            // Optional help enrichment; ignore malformed XML files.
        }

        return result;
    }

    private static string BuildXmlMemberKey(Type declaringType, MethodInfo method)
    {
        var parameters = method.GetParameters();
        if (parameters.Length == 0)
        {
            return $"M:{declaringType.FullName}.{method.Name}";
        }

        var types = string.Join(",", parameters.Select(p => FormatXmlParameterType(p.ParameterType)));
        return $"M:{declaringType.FullName}.{method.Name}({types})";
    }

    private static string FormatXmlParameterType(Type type)
    {
        if (!type.IsGenericType)
        {
            return type.FullName ?? type.Name;
        }

        var definition = type.GetGenericTypeDefinition().FullName ?? type.Name;
        var backtick = definition.IndexOf('`', StringComparison.Ordinal);
        if (backtick >= 0)
        {
            definition = definition[..backtick];
        }

        var arguments = string.Join(",", type.GetGenericArguments().Select(FormatXmlParameterType));
        return $"{definition}{{{arguments}}}";
    }

    private static string? CleanXmlText(XElement? element)
    {
        if (element is null)
        {
            return null;
        }

        var builder = new StringBuilder();
        foreach (var node in element.Nodes())
        {
            switch (node)
            {
                case XText text:
                    builder.Append(text.Value);
                    break;
                case XElement child when child.Name.LocalName is "see" or "paramref":
                    var target = child.Attribute("cref")?.Value ?? child.Attribute("name")?.Value ?? child.Value;
                    var colon = target.IndexOf(':', StringComparison.Ordinal);
                    if (colon >= 0)
                    {
                        target = target[(colon + 1)..];
                    }

                    var lastDot = target.LastIndexOf('.');
                    if (lastDot >= 0)
                    {
                        target = target[(lastDot + 1)..];
                    }

                    builder.Append(target);
                    break;
                case XElement child:
                    builder.Append(child.Value);
                    break;
            }
        }

        var normalized = WhitespaceRegex().Replace(builder.ToString(), " ").Trim();
        return normalized.Length == 0 ? null : normalized;
    }

    [GeneratedRegex(@"\s+")]
    private static partial Regex WhitespaceRegex();

    private sealed record XmlMemberDoc(
        string? Summary,
        IReadOnlyDictionary<string, string> Parameters);

    public static string ToKebabCase(string value)
    {
        var result = new StringBuilder(value.Length + 8);
        for (var i = 0; i < value.Length; i++)
        {
            var character = value[i];
            if (char.IsUpper(character))
            {
                if (i > 0)
                {
                    result.Append('-');
                }

                result.Append(char.ToLowerInvariant(character));
            }
            else
            {
                result.Append(character);
            }
        }

        return result.ToString();
    }

    public static string ToSnakeCase(string value)
    {
        var result = new StringBuilder(value.Length + 8);
        for (var i = 0; i < value.Length; i++)
        {
            var character = value[i];
            if (char.IsUpper(character))
            {
                if (i > 0)
                {
                    result.Append('_');
                }

                result.Append(char.ToLowerInvariant(character));
            }
            else
            {
                result.Append(character);
            }
        }

        return result.ToString();
    }

    public static object? ConvertValue(string raw, Type destinationType)
    {
        var nullable = Nullable.GetUnderlyingType(destinationType);
        if (nullable is not null)
        {
            if (string.Equals(raw, "null", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            destinationType = nullable;
        }

        if (destinationType == typeof(string))
        {
            return raw;
        }

        if (destinationType == typeof(bool))
        {
            return bool.TryParse(raw, out var value)
                ? value
                : throw new CliUsageException($"'{raw}' is not a boolean. Use true or false.");
        }

        if (destinationType == typeof(int))
        {
            return int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value)
                ? value
                : throw new CliUsageException($"'{raw}' is not an integer.");
        }

        if (destinationType == typeof(double))
        {
            return double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
                ? value
                : throw new CliUsageException($"'{raw}' is not a number.");
        }

        try
        {
            return JsonSerializer.Deserialize(raw, destinationType, ServiceJson.Options);
        }
        catch (JsonException ex)
        {
            throw new CliUsageException(
                $"Could not parse '{raw}' as {DescribeType(destinationType)}: {ex.Message}",
                ex);
        }
    }

    private static string DescribeType(Type type)
    {
        if (type == typeof(IReadOnlyList<string>) || type == typeof(string[]))
        {
            return "a JSON string array";
        }

        if (type == typeof(IReadOnlyList<double>) || type == typeof(double[]))
        {
            return "a JSON number array";
        }

        return type.Name;
    }
}

internal sealed record CliCategory(
    string Name,
    string Title,
    string? Description,
    IReadOnlyList<CliAction> Actions)
{
    public CliAction? FindAction(string name)
        => Actions.FirstOrDefault(action => action.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
}

internal sealed record CliAction(
    string CategoryName,
    string Name,
    string? Summary,
    IReadOnlyList<CliParameter> Parameters)
{
    public CliParameter? FindParameter(string option)
        => Parameters.FirstOrDefault(parameter =>
            parameter.CliName.Equals(option, StringComparison.OrdinalIgnoreCase));

    public CliParameter? FindParameterByAnyName(string key)
        => Parameters.FirstOrDefault(parameter =>
            parameter.WireName.Equals(key, StringComparison.OrdinalIgnoreCase)
            || parameter.Name.Equals(key, StringComparison.OrdinalIgnoreCase)
            || parameter.CliName.Equals(key, StringComparison.OrdinalIgnoreCase));
}

internal sealed record CliParameter(
    string Name,
    string WireName,
    string CliName,
    Type Type,
    string DisplayType,
    bool IsNullable,
    bool HasDefaultValue,
    object? DefaultValue,
    string? Description)
{
    public bool IsRequired => !HasDefaultValue && !IsNullable;
}

internal sealed class CliUsageException : Exception
{
    public CliUsageException(string message)
        : base(message)
    {
    }

    public CliUsageException(string message, Exception innerException)
        : base(message, innerException)
    {
    }
}

internal static class ServiceJson
{
    public static JsonSerializerOptions Options { get; } = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };
}
