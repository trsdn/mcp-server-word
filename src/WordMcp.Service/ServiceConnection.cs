using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace WordMcp.Service;

// One sequential conversation. Never reconnect after a write: Word may already have applied it.
internal sealed class ServiceConnection(string pipeName) : IDisposable
{
    private readonly NamedPipeClientStream _pipe = ServiceSecurity.CreateClient(pipeName);
    private StreamReader? _reader;

    public bool IsBroken { get; private set; }

    public Task ConnectAsync(TimeSpan timeout, CancellationToken cancellationToken)
        => _pipe.ConnectAsync((int)timeout.TotalMilliseconds, cancellationToken);

    public async Task<ServiceResponse> ExchangeAsync(ServiceRequest request, CancellationToken cancellationToken)
    {
        if (IsBroken)
        {
            throw new InvalidOperationException("The Word service connection is no longer usable.");
        }

        var bytes = Encoding.UTF8.GetBytes(JsonSerializer.Serialize(request, WireJson.Default.ServiceRequest) + "\n");
        IsBroken = true;
        try
        {
            _reader ??= new StreamReader(_pipe, Encoding.UTF8, false, 4096, leaveOpen: true);
            await _pipe.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
            var line = await _reader.ReadLineAsync(cancellationToken).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(line)
                || JsonSerializer.Deserialize(line, WireJson.Default.ServiceResponse) is not { } response)
            {
                return ServiceResponse.Fail(
                    "The Word session service closed the connection without answering. Command outcome unknown.",
                    nameof(IOException));
            }

            IsBroken = false;
            return response;
        }
        catch (Exception ex) when (ex is IOException or JsonException or TimeoutException)
        {
            return ServiceResponse.Fail($"Word command outcome unknown: {ex.Message}", ex.GetType().Name);
        }
    }

    public void Dispose()
    {
        _reader?.Dispose();
        _pipe.Dispose();
    }
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(ServiceRequest))]
[JsonSerializable(typeof(ServiceResponse))]
[JsonSerializable(typeof(string[]))]
internal sealed partial class WireJson : JsonSerializerContext;
