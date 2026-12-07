using System.Reflection;
using WordMcp.Core.Attributes;
using WordMcp.Core.Commands.Document;
using WordMcp.Service;
using Xunit;

namespace WordMcp.CLI.Tests;

public class CliCatalogTests
{
    public static TheoryData<Type> CommandInterfaces
    {
        get
        {
            var data = new TheoryData<Type>();
            foreach (var type in FindAllCommandInterfaces())
            {
                data.Add(type);
            }

            return data;
        }
    }

    [Fact]
    public void EveryCommandInterfaceInCoreIsExposedByCliCatalog()
    {
        var interfaces = FindAllCommandInterfaces();
        Assert.NotEmpty(interfaces);

        var catalog = CliCatalog.Load();

        foreach (var type in interfaces)
        {
            var serviceAttr = type.GetCustomAttribute<ServiceCategoryAttribute>();
            Assert.NotNull(serviceAttr);

            var mcpAttr = type.GetCustomAttribute<McpToolAttribute>();
            var expectedCategoryName = mcpAttr?.ToolName ?? serviceAttr!.Category;

            Assert.Contains(catalog, category => category.Name == expectedCategoryName);
        }

        Assert.Equal(interfaces.Count, catalog.Count);
    }

    [Theory]
    [MemberData(nameof(CommandInterfaces))]
    public void EveryInterfaceMethodAndParameterMatchesCliCatalog(Type commandInterface)
    {
        var serviceAttr = commandInterface.GetCustomAttribute<ServiceCategoryAttribute>()!;
        var mcpAttr = commandInterface.GetCustomAttribute<McpToolAttribute>();
        var categoryName = mcpAttr?.ToolName ?? serviceAttr.Category;

        var category = Assert.Single(CliCatalog.Load(), item => item.Name == categoryName);
        var methods = commandInterface.GetMethods(BindingFlags.Public | BindingFlags.Instance);

        Assert.Equal(methods.Length, category.Actions.Count);

        foreach (var method in methods)
        {
            var actionAttr = method.GetCustomAttribute<ServiceActionAttribute>();
            Assert.NotNull(actionAttr);

            var cliAction = Assert.Single(category.Actions, a => a.Name == actionAttr!.Action);
            var expectedParams = method.GetParameters()
                .Where(p => p.ParameterType.Name != "IWordBatch")
                .ToArray();

            Assert.Equal(expectedParams.Length, cliAction.Parameters.Count);

            for (var i = 0; i < expectedParams.Length; i++)
            {
                var expected = expectedParams[i];
                var actual = cliAction.Parameters[i];

                Assert.Equal(expected.Name, actual.Name);
                Assert.Equal(CliCatalog.ToSnakeCase(expected.Name!), actual.WireName);
                Assert.Equal(CliCatalog.ToKebabCase(expected.Name!), actual.CliName);
                Assert.Equal(expected.ParameterType, actual.Type);
                Assert.Equal(expected.HasDefaultValue, actual.HasDefaultValue);
            }
        }
    }

    [Fact]
    public async Task EveryCliCatalogActionIsRoutableByWordMcpService()
    {
        using var service = new WordMcpService();
        foreach (var category in CliCatalog.Load())
        {
            foreach (var action in category.Actions)
            {
                var command = $"{category.Name}.{action.Name}";
                var response = await service.ProcessAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = null,
                    Args = "{}"
                });

                Assert.False(response.Success);
                Assert.NotEqual(
                    nameof(NotSupportedException),
                    response.ErrorType);
            }
        }
    }

    [Fact]
    public void DiscoversEveryWordCategory()
    {
        var names = CliCatalog.Load().Select(category => category.Name).ToArray();

        Assert.Equal(
            [
                "bookmark",
                "comment",
                "content-control",
                "document",
                "field",
                "footnote",
                "header-footer",
                "hyperlink",
                "image",
                "list",
                "macro",
                "mail-merge",
                "paragraph",
                "review",
                "revision",
                "screenshot",
                "section",
                "shape",
                "style",
                "table",
                "template",
                "text",
            ],
            names);
    }

    [Fact]
    public void ActionNamesAndOptionsComeFromCoreInterfaces()
    {
        var category = Assert.Single(
            CliCatalog.Load(),
            item => item.Name == "content-control");
        var action = Assert.Single(category.Actions, item => item.Name == "list");

        Assert.NotNull(action);
    }

    [Fact]
    public void RequiredParametersExcludeTheBatchArgument()
    {
        var action = FindAction("text", "replace");

        Assert.DoesNotContain(action.Parameters, parameter => parameter.Name == "batch");
        Assert.Equal(
            ["replace-text", "search-text"],
            action.Parameters
                .Where(parameter => parameter.IsRequired)
                .Select(parameter => parameter.CliName)
                .OrderBy(name => name, StringComparer.Ordinal)
                .ToArray());
    }

    [Fact]
    public void FormatsReadableDisplayTypesAndLoadsXmlDocs()
    {
        var action = FindAction("table", "add-row");
        var valuesParam = Assert.Single(action.Parameters, p => p.CliName == "values");
        var indexParam = Assert.Single(action.Parameters, p => p.CliName == "index");

        Assert.Equal("string[] (JSON)", valuesParam.DisplayType);
        Assert.Equal("int", indexParam.DisplayType);
        Assert.False(string.IsNullOrWhiteSpace(action.Summary));
        Assert.False(string.IsNullOrWhiteSpace(indexParam.Description));
    }

    private static List<Type> FindAllCommandInterfaces()
        => typeof(IDocumentCommands).Assembly.GetTypes()
            .Where(t => t.IsInterface
                && t.Namespace is not null
                && t.Namespace.StartsWith("WordMcp.Core.Commands", StringComparison.Ordinal))
            .OrderBy(t => t.Name, StringComparer.Ordinal)
            .ToList();

    private static CliAction FindAction(string categoryName, string actionName)
    {
        var category = Assert.Single(
            CliCatalog.Load(),
            item => item.Name == categoryName);
        return Assert.Single(category.Actions, item => item.Name == actionName);
    }
}
