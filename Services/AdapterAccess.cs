using System.ComponentModel;
using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace NetworkAdapterSwitcher.Services;

internal sealed class AdapterAccess : IAdapterService
{
    private enum Command : byte { Check, Enable, Disable, Exit }
    private const byte Success = 0, Failure = 1;
    private const PipeAccessRights ClientRights = PipeAccessRights.ReadWrite | PipeAccessRights.Synchronize;
    private static readonly string Executable = Environment.ProcessPath!;
    private static readonly int SessionId = GetSessionId();
    private static readonly string PathId = Convert.ToHexString(SHA256.HashData(
        Encoding.Unicode.GetBytes(Executable.ToUpperInvariant())))[..16];
    private readonly WindowsAdapterService adapters = new();
    private readonly SecurityIdentifier user = GetCurrentUser();
    private readonly bool elevated = IsElevated();

    public IReadOnlyList<Models.NetworkAdapterInfo> GetAdapters() => adapters.GetAdapters();

    public void SetEnabled(Guid id, bool enabled)
    {
        if (elevated)
        {
            adapters.SetEnabled(id, enabled);
            return;
        }

        using var pipe = OpenClient(user, 3000);
        Send(pipe, enabled ? Command.Enable : Command.Disable, id);
    }

    internal async Task<bool> RequestAsync()
    {
        if (elevated)
            return true;

        return await Task.Run(() =>
        {
            if (IsReady(user))
                return true;

            var start = new ProcessStartInfo(Executable)
            {
                UseShellExecute = true,
                Verb = "runas",
                WorkingDirectory = Environment.SystemDirectory
            };
            start.ArgumentList.Add("--adapter-access");
            start.ArgumentList.Add(user.Value);

            try
            {
                using var helper = Process.Start(start) ?? throw new InvalidOperationException("Windows did not start adapter access.");
                var elapsed = Stopwatch.StartNew();
                while (elapsed.Elapsed < TimeSpan.FromSeconds(10))
                {
                    if (IsReady(user))
                        return true;
                    if (helper.HasExited)
                        break;
                    Thread.Sleep(100);
                }
                throw new InvalidOperationException("The adapter access helper did not become available.");
            }
            catch (Win32Exception error) when (error.NativeErrorCode == 1223) { return false; }
        });
    }

    private static bool IsReady(SecurityIdentifier sid)
    {
        try
        {
            using var pipe = OpenClient(sid, 200);
            Send(pipe, Command.Check, Guid.Empty);
            return true;
        }
        catch (TimeoutException) { return false; }
    }

    internal static int Retire()
    {
        var caller = GetCurrentUser();
        try
        {
            uint pid;
            using (var pipe = OpenClient(caller, 500))
            {
                if (!GetNamedPipeServerProcessId(pipe.SafePipeHandle, out pid))
                    return 1;
                Send(pipe, Command.Exit, Guid.Empty);
            }
            try
            {
                using var helper = Process.GetProcessById((int)pid);
                return helper.WaitForExit(5000) ? 0 : 1;
            }
            catch (ArgumentException) { return 0; }
        }
        catch (TimeoutException)
        {
            return !WaitNamedPipe(@"\\.\pipe\" + PipeName(caller), 1) && Marshal.GetLastWin32Error() == 2 ? 0 : 1;
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or Win32Exception or
            InvalidOperationException or OperationCanceledException) { return 1; }
    }

    internal static int RunWorker(string userSid)
    {
        if (!IsElevated())
            return 1;

        try
        {
            var caller = new SecurityIdentifier(userSid);
            var administrators = new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null);
            var networkUsers = new SecurityIdentifier(WellKnownSidType.NetworkSid, null);
            var security = new PipeSecurity();
            security.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
            security.SetOwner(administrators);
            security.AddAccessRule(new PipeAccessRule(networkUsers, PipeAccessRights.FullControl, AccessControlType.Deny));
            security.AddAccessRule(new PipeAccessRule(administrators, PipeAccessRights.FullControl, AccessControlType.Allow));
            security.AddAccessRule(new PipeAccessRule(caller, ClientRights, AccessControlType.Allow));
            using var pipe = NamedPipeServerStreamAcl.Create(PipeName(caller), PipeDirection.InOut, 1,
                PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.FirstPipeInstance, 0, 0, security);
            var adapters = new WindowsAdapterService();

            while (true)
            {
                pipe.WaitForConnection();
                try
                {
                    if (!GetNamedPipeClientProcessId(pipe.SafePipeHandle, out uint pid) || !IsAppProcess(pid))
                        continue;

                    bool exit = HandleRequest(pipe, adapters);
                    if (exit)
                        return 0;
                }
                catch (Exception error) when (error is IOException or OperationCanceledException) { }
                finally { pipe.Disconnect(); }
            }
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or Win32Exception or ArgumentException) { return 1; }
    }

    private static bool HandleRequest(PipeStream pipe, IAdapterService adapters)
    {
        byte[] request = new byte[17];
        using var inputTimeout = new CancellationTokenSource(TimeSpan.FromSeconds(3));
        pipe.ReadExactlyAsync(request, inputTimeout.Token).AsTask().GetAwaiter().GetResult();
        var command = (Command)request[0];
        var id = new Guid(request.AsSpan(1));
        if (command is Command.Check or Command.Exit && id == Guid.Empty)
        {
            Reply(pipe, Success);
            return command == Command.Exit;
        }
        if (command is not (Command.Enable or Command.Disable) || id == Guid.Empty)
        {
            Reply(pipe, Failure);
            return false;
        }

        try { adapters.SetEnabled(id, command == Command.Enable); }
        catch
        {
            Reply(pipe, Failure);
            return false;
        }
        Reply(pipe, Success);
        return false;
    }

    private static void Reply(PipeStream pipe, byte result)
    {
        pipe.WriteByte(result);
        // A server-side Disconnect may discard unread data. Wait for the client to read the reply and close.
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(3));
        try { pipe.ReadAsync(new byte[1], timeout.Token).AsTask().GetAwaiter().GetResult(); }
        catch (Exception error) when (error is IOException or OperationCanceledException) { }
    }

    private static NamedPipeClientStream OpenClient(SecurityIdentifier sid, int timeout)
    {
        var pipe = new NamedPipeClientStream(".", PipeName(sid), ClientRights, PipeOptions.Asynchronous,
            TokenImpersonationLevel.Identification, HandleInheritability.None);
        try
        {
            pipe.Connect(timeout);
            if (!GetNamedPipeServerProcessId(pipe.SafePipeHandle, out uint pid) || !IsAppProcess(pid))
                throw new IOException("Unexpected adapter access process.");
            return pipe;
        }
        catch { pipe.Dispose(); throw; }
    }

    private static void Send(PipeStream pipe, Command command, Guid id)
    {
        var request = new byte[17];
        request[0] = (byte)command;
        id.TryWriteBytes(request.AsSpan(1));
        pipe.Write(request);
        byte[] result = new byte[1];
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        pipe.ReadExactlyAsync(result, timeout.Token).AsTask().GetAwaiter().GetResult();
        if (result[0] != Success)
            throw new InvalidOperationException("Windows declined the adapter operation.");
    }

    private static bool IsAppProcess(uint pid)
    {
        if (!ProcessIdToSessionId(pid, out uint session) || session != SessionId)
            return false;
        using var handle = OpenProcess(0x1000, false, pid); // PROCESS_QUERY_LIMITED_INFORMATION
        var path = new StringBuilder(32768);
        int length = path.Capacity;
        return !handle.IsInvalid && QueryFullProcessImageName(handle, 0, path, ref length) &&
            string.Equals(path.ToString(), Executable, StringComparison.OrdinalIgnoreCase);
    }

    private static string PipeName(SecurityIdentifier sid) => $"NetSwitchPro.Adapter.v1.{SessionId}.{sid.Value}.{PathId}";
    private static int GetSessionId()
    {
        using var process = Process.GetCurrentProcess();
        return process.SessionId;
    }
    private static SecurityIdentifier GetCurrentUser()
    {
        using var identity = WindowsIdentity.GetCurrent();
        return identity.User ?? throw new InvalidOperationException("The Windows user could not be identified.");
    }
    private static bool IsElevated()
    {
        using var identity = WindowsIdentity.GetCurrent();
        return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetNamedPipeClientProcessId(SafePipeHandle pipe, out uint processId);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetNamedPipeServerProcessId(SafePipeHandle pipe, out uint processId);
    [DllImport("kernel32.dll")]
    private static extern bool ProcessIdToSessionId(uint processId, out uint sessionId);
    [DllImport("kernel32.dll")]
    private static extern SafeProcessHandle OpenProcess(uint desiredAccess, bool inheritHandle, uint processId);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern bool QueryFullProcessImageName(SafeProcessHandle process, uint flags, StringBuilder path, ref int length);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool WaitNamedPipe(string path, uint timeout);
}
