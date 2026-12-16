using System.Runtime.InteropServices;
using WordMcp.Service;

namespace WordMcp.CLI;

internal sealed class CliServiceClient
{
    private static readonly TimeSpan StartupTimeout = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan FastConnectTimeout = TimeSpan.FromSeconds(2);

    public CliServiceClient(string? pipeName = null)
        => PipeName = string.IsNullOrWhiteSpace(pipeName)
            ? Environment.GetEnvironmentVariable("WORDMCP_CLI_PIPE")
              ?? ServiceSecurity.GetServicePipeName()
            : pipeName;

    public string PipeName { get; }

    public async Task<ServiceConnection> ConnectBatchAsync(CancellationToken cancellationToken = default)
    {
        if (PipeExists(PipeName))
        {
            try
            {
                return await OpenPipeAsync(FastConnectTimeout, cancellationToken).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is TimeoutException or IOException)
            {
                // The idle service may have exited between enumeration and connect. Nothing was sent.
            }
        }

        if (!await EnsureStartedAsync(cancellationToken).ConfigureAwait(false))
        {
            throw new TimeoutException($"The Word CLI service did not become ready on '{PipeName}'.");
        }

        return await OpenPipeAsync(new ServiceClientOptions().ConnectTimeout, cancellationToken).ConfigureAwait(false);
    }

    private async Task<ServiceConnection> OpenPipeAsync(TimeSpan timeout, CancellationToken cancellationToken)
    {
        var connection = new ServiceConnection(PipeName);
        try
        {
            await connection.ConnectAsync(timeout, cancellationToken).ConfigureAwait(false);
            return connection;
        }
        catch
        {
            connection.Dispose();
            throw;
        }
    }

    public static bool PipeExists(string pipeName)
    {
        var target = @"\\.\pipe\" + pipeName;
        try
        {
            return Directory.EnumerateFiles(@"\\.\pipe\")
                .Any(existing => string.Equals(existing, target, StringComparison.OrdinalIgnoreCase));
        }
        catch (IOException)
        {
            return false;
        }
    }

    public static bool IsDaemonMutexHeld(string pipeName)
    {
        Mutex? mutex = null;
        try
        {
            mutex = Mutex.OpenExisting($"WordMcp-host-{pipeName}");
            if (mutex.WaitOne(TimeSpan.Zero))
            {
                mutex.ReleaseMutex();
                return false;
            }

            return true;
        }
        catch (AbandonedMutexException)
        {
            try
            {
                mutex?.ReleaseMutex();
            }
            catch (ApplicationException)
            {
                // Already released.
            }

            return false;
        }
        catch (WaitHandleCannotBeOpenedException)
        {
            return false;
        }
        catch (UnauthorizedAccessException)
        {
            return true;
        }
        finally
        {
            mutex?.Dispose();
        }
    }

    public async Task<ServiceResponse> SendAsync(
        ServiceRequest request,
        bool autoStart = true,
        CancellationToken cancellationToken = default)
    {
        if (autoStart && !await PingAsync(cancellationToken).ConfigureAwait(false))
        {
            if (!await EnsureStartedAsync(cancellationToken).ConfigureAwait(false))
            {
                return ServiceResponse.Fail(
                    $"The Word CLI service did not become ready on '{PipeName}'.",
                    nameof(TimeoutException));
            }
        }
        else if (!autoStart && !PipeExists(PipeName))
        {
            return ServiceResponse.Fail(
                $"No Word session service is listening on '{PipeName}'.",
                nameof(IOException));
        }

        using var client = new ServiceClient(PipeName, new ServiceClientOptions { AutoStart = false });
        return await client.SendAsync(request, cancellationToken).ConfigureAwait(false);
    }

    public async Task<bool> PingAsync(CancellationToken cancellationToken = default)
    {
        if (!PipeExists(PipeName))
        {
            return false;
        }

        using var client = new ServiceClient(
            PipeName,
            new ServiceClientOptions
            {
                AutoStart = false,
                ConnectTimeout = FastConnectTimeout
            });
        return await client.PingAsync(cancellationToken).ConfigureAwait(false);
    }

    private async Task<bool> EnsureStartedAsync(CancellationToken cancellationToken)
    {
        using var startupMutex = new Mutex(
            initiallyOwned: false,
            $"WordMcp-cli-startup-{PipeName}",
            out _);

        var acquired = false;
        try
        {
            try
            {
                acquired = startupMutex.WaitOne(StartupTimeout);
            }
            catch (AbandonedMutexException)
            {
                acquired = true;
            }

            if (await PingAsync(cancellationToken).ConfigureAwait(false))
            {
                return true;
            }

            if (!IsDaemonMutexHeld(PipeName) && !StartDetachedDaemon())
            {
                return false;
            }

            return await WaitForServiceAsync(cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            if (acquired)
            {
                try
                {
                    startupMutex.ReleaseMutex();
                }
                catch (ApplicationException)
                {
                    // Mutex is thread-affine across async continuations; safe to ignore on exit.
                }
            }
        }
    }

    private bool StartDetachedDaemon()
    {
        var commandLine = BuildDaemonCommandLine(PipeName);
        if (commandLine is null)
        {
            return false;
        }

        var workingDirectory = AppContext.BaseDirectory;
        return NativeMethods.StartDetachedProcess(commandLine, workingDirectory);
    }

    internal static string? BuildDaemonCommandLine(string pipeName)
    {
        var localExe = Path.Combine(AppContext.BaseDirectory, "wordcli.exe");
        if (File.Exists(localExe))
        {
            return $"\"{localExe}\" service run --pipe-name \"{pipeName}\"";
        }

        var processPath = Environment.ProcessPath;
        if (string.IsNullOrWhiteSpace(processPath) || !File.Exists(processPath))
        {
            return null;
        }

        if (string.Equals(
            Path.GetFileNameWithoutExtension(processPath),
            "dotnet",
            StringComparison.OrdinalIgnoreCase))
        {
            var entryDll = typeof(Program).Assembly.Location;
            if (string.IsNullOrWhiteSpace(entryDll) || !File.Exists(entryDll))
            {
                return null;
            }

            return $"\"{processPath}\" \"{entryDll}\" service run --pipe-name \"{pipeName}\"";
        }

        return $"\"{processPath}\" service run --pipe-name \"{pipeName}\"";
    }

    private async Task<bool> WaitForServiceAsync(CancellationToken cancellationToken)
    {
        var deadline = DateTimeOffset.UtcNow + StartupTimeout;
        while (DateTimeOffset.UtcNow < deadline)
        {
            if (await PingAsync(cancellationToken).ConfigureAwait(false))
            {
                return true;
            }

            await Task.Delay(50, cancellationToken).ConfigureAwait(false);
        }

        return false;
    }
}

internal static partial class NativeMethods
{
    private const uint CreateNoWindow = 0x08000000;
    private const uint DetachedProcess = 0x00000008;

    public static bool StartDetachedProcess(string commandLine, string? workingDirectory)
    {
        var startupInfo = new StartupInfo
        {
            Cb = Marshal.SizeOf<StartupInfo>()
        };

        var commandBuffer = (commandLine + '\0').ToCharArray();
        var started = CreateProcessW(
            null,
            commandBuffer,
            nint.Zero,
            nint.Zero,
            bInheritHandles: false,
            CreateNoWindow | DetachedProcess,
            nint.Zero,
            workingDirectory,
            ref startupInfo,
            out var processInfo);

        if (!started)
        {
            return false;
        }

        _ = CloseHandle(processInfo.HProcess);
        _ = CloseHandle(processInfo.HThread);
        return true;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct StartupInfo
    {
        public int Cb;
        public nint Reserved;
        public nint Desktop;
        public nint Title;
        public int X;
        public int Y;
        public int XSize;
        public int YSize;
        public int XCountChars;
        public int YCountChars;
        public int FillAttribute;
        public int Flags;
        public short ShowWindow;
        public short Reserved2;
        public nint Reserved3;
        public nint StdInput;
        public nint StdOutput;
        public nint StdError;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ProcessInformation
    {
        public nint HProcess;
        public nint HThread;
        public int ProcessId;
        public int ThreadId;
    }

    [LibraryImport("kernel32.dll", SetLastError = true, StringMarshalling = StringMarshalling.Utf16)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool CreateProcessW(
        string? lpApplicationName,
        [In, Out] char[] lpCommandLine,
        nint lpProcessAttributes,
        nint lpThreadAttributes,
        [MarshalAs(UnmanagedType.Bool)] bool bInheritHandles,
        uint dwCreationFlags,
        nint lpEnvironment,
        string? lpCurrentDirectory,
        ref StartupInfo lpStartupInfo,
        out ProcessInformation lpProcessInformation);

    [LibraryImport("kernel32.dll", SetLastError = true)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool CloseHandle(nint hObject);
}
