using Xunit;

namespace WordMcp.McpServer.Tests;

/// <summary>
/// ServiceBridge is static: one class shutting it down in Dispose, or switching its mode through the
/// environment, would pull it from under another class running in parallel and leave that class's
/// Word session behind. Every class that uses the bridge therefore runs in this one collection.
/// </summary>
[CollectionDefinition(Name)]
public sealed class SharedServiceBridge
{
    public const string Name = "ServiceBridge";
}
