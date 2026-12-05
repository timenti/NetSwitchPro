using System.Collections.Concurrent;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Windows.Networking.Connectivity;

namespace NetworkAdapterSwitcher.Services;

internal sealed record WifiAdapter(Guid Id, string Description, string[] Profiles, string? ActiveProfile, bool Connected);
internal enum WifiSwitchResult { Connected, NotConfirmed, PreviousRestored, RestoreUnconfirmed, ProfileUnavailable }
internal sealed record WifiSwitchOutcome(WifiSwitchResult Result, string? Diagnostic = null, bool RetryWithoutEthernet = false);

internal interface IWifiProfileService
{
    WifiAdapter? FindAdapter(Guid id);
    Task<WifiSwitchOutcome> ConnectProfileAsync(Guid id, string requested);
}

internal sealed class WifiService : IWifiProfileService, IDisposable
{
    private const uint Acm = 8;
    private const uint ConnectionComplete = 10, ConnectionAttemptFailed = 11, InterfaceRemoval = 14, Disconnected = 21;
    private const int ConnectedState = 1;
    private readonly ConcurrentDictionary<Guid, string> observedProfiles = new();
    private readonly Native.NotificationCallback callback;
    private IntPtr handle;
    private Attempt? pending;

    public WifiService() => callback = ObserveNotification;

    public static string? ChooseTarget(string? first, string? second, string? active) =>
        first is null || second is null || first == second ? null : active == first ? second : first;

    public IReadOnlyList<WifiAdapter> GetAdapters()
    {
        Open();
        Check(Native.WlanEnumInterfaces(handle, IntPtr.Zero, out var data));
        try
        {
            var interfaces = ReadList<InterfaceInfo>(data).ToArray();
            var names = interfaces.Any(item => item.State == ConnectedState && !observedProfiles.ContainsKey(item.Id))
                ? ConnectedSsids() : null;
            return interfaces.Select(item =>
            {
                bool connected = item.State == ConnectedState;
                var profiles = GetProfiles(item.Id);
                string? active = null;
                if (connected && !observedProfiles.TryGetValue(item.Id, out active) &&
                    names?.GetValueOrDefault(item.Id) is { } ssid && profiles.Contains(ssid, StringComparer.Ordinal))
                    active = ssid;
                return new WifiAdapter(item.Id, item.Description, profiles, active, connected);
            }).ToArray();
        }
        finally { Native.WlanFreeMemory(data); }
    }

    // Windows provides the connected SSID through WinRT without requesting location.
    // Only WLAN notifications provide an exact profile name when it differs from the SSID.
    private static Dictionary<Guid, string> ConnectedSsids()
    {
        var result = new Dictionary<Guid, string>();
        try
        {
            foreach (var profile in NetworkInformation.GetConnectionProfiles())
            {
                if (profile.IsWlanConnectionProfile && profile.NetworkAdapter is { } adapter &&
                    profile.WlanConnectionProfileDetails.GetConnectedSsid() is { Length: > 0 } ssid)
                    result.TryAdd(adapter.NetworkAdapterId, ssid);
            }
        }
        catch (Exception ex) when (ex is COMException or UnauthorizedAccessException or InvalidOperationException) { }
        return result;
    }

    private string[] GetProfiles(Guid id)
    {
        uint result = Native.WlanGetProfileList(handle, ref id, IntPtr.Zero, out var data);
        if (result is 5 or 1168 or 5023)
            return [];
        Check(result);
        try { return ReadList<ProfileInfo>(data).Select(info => info.Name).Distinct(StringComparer.Ordinal).ToArray(); }
        finally { Native.WlanFreeMemory(data); }
    }

    public WifiAdapter? FindAdapter(Guid id) => GetAdapters().FirstOrDefault(item => item.Id == id);

    public Task<WifiSwitchOutcome> ConnectProfileAsync(Guid id, string requested)
    {
        var adapter = FindAdapter(id);
        return adapter is not null && adapter.Profiles.Contains(requested, StringComparer.Ordinal)
            ? ConnectSavedAsync(adapter, requested)
            : Task.FromResult(new WifiSwitchOutcome(WifiSwitchResult.ProfileUnavailable));
    }

    private async Task<WifiSwitchOutcome> ConnectSavedAsync(WifiAdapter start, string requested)
    {
        if (start.Connected && observedProfiles.TryGetValue(start.Id, out var known) && known == requested)
            return new(WifiSwitchResult.Connected);
        Guid id = start.Id;
        string? previous = start.ActiveProfile;
        var attempt = await ConnectAsync(id, requested);
        if (attempt.Joined)
            return new(WifiSwitchResult.Connected);

        if (!attempt.Accepted || string.IsNullOrEmpty(previous) || previous == requested || !start.Profiles.Contains(previous))
            return new(WifiSwitchResult.NotConfirmed, attempt.Diagnostic, attempt.Accepted || attempt.Error == 5023);

        var now = GetAdapters().SingleOrDefault(a => a.Id == id);
        if (now?.ActiveProfile == previous)
            return new(WifiSwitchResult.PreviousRestored, attempt.Diagnostic, RetryWithoutEthernet: true);
        if (now is null || (now.Connected && now.ActiveProfile != requested))
            return new(WifiSwitchResult.RestoreUnconfirmed, attempt.Diagnostic);

        var restored = await ConnectAsync(id, previous);
        return new(restored.Joined ? WifiSwitchResult.PreviousRestored : WifiSwitchResult.RestoreUnconfirmed, attempt.Diagnostic, RetryWithoutEthernet: restored.Joined);
    }

    private async Task<(bool Accepted, bool Joined, string? Diagnostic, uint Error)> ConnectAsync(Guid id, string profile)
    {
        var attempt = new Attempt(id, profile);
        Volatile.Write(ref pending, attempt);
        try
        {
            var settings = new ConnectionParameters { Mode = 0, Profile = profile, BssType = 3 };
            var error = Native.WlanConnect(handle, ref id, ref settings, IntPtr.Zero);
            if (error != 0)
                return (false, false, new Win32Exception((int)error).Message, error);

            try
            {
                uint reason = await attempt.Completed.Task.WaitAsync(TimeSpan.FromSeconds(18));
                if (reason == 0 || IsJoined(id, profile))
                    return (true, true, null, 0);
                return (true, false, Reason(reason), 0);
            }
            catch (TimeoutException)
            {
                return IsJoined(id, profile)
                    ? (true, true, null, 0u)
                    : (true, false, Reason(Volatile.Read(ref attempt.LastFailure)), 0u);
            }
        }
        finally { Volatile.Write(ref pending, null); }
    }

    private bool IsJoined(Guid id, string profile) =>
        FindAdapter(id) is { Connected: true, ActiveProfile: var active } && active == profile;

    private void Open()
    {
        if (handle != IntPtr.Zero)
            return;
        Check(Native.WlanOpenHandle(2, IntPtr.Zero, out _, out handle));
        uint result = Native.WlanRegisterNotification(handle, Acm, false, callback, IntPtr.Zero, IntPtr.Zero, out _);
        if (result != 0)
        {
            _ = Native.WlanCloseHandle(handle, IntPtr.Zero);
            handle = IntPtr.Zero;
            Check(result);
        }
    }

    private void ObserveNotification(ref Notification value, IntPtr context)
    {
        if (value.Source != Acm)
            return;

        if (value.Code is InterfaceRemoval or Disconnected)
        {
            observedProfiles.TryRemove(value.InterfaceId, out _);
            return;
        }

        if (value.Code is not ConnectionComplete and not ConnectionAttemptFailed ||
            value.Data == IntPtr.Zero || value.Size < 564)
            return;

        string profile = Marshal.PtrToStringUni(IntPtr.Add(value.Data, 4), 256)?.TrimEnd('\0') ?? "";
        uint reason = unchecked((uint)Marshal.ReadInt32(value.Data, 560));
        if (value.Code == ConnectionComplete && reason == 0 && profile.Length != 0)
            observedProfiles[value.InterfaceId] = profile;

        var attempt = Volatile.Read(ref pending);
        if (attempt is null || attempt.Id != value.InterfaceId || attempt.Profile != profile)
            return;
        if (value.Code == ConnectionComplete)
            attempt.Completed.TrySetResult(reason);
        else
            Volatile.Write(ref attempt.LastFailure, reason);
    }

    private static string? Reason(uint reason)
    {
        if (reason == 0) return null;
        var buffer = new System.Text.StringBuilder(512);
        return Native.WlanReasonCodeToString(reason, buffer.Capacity, buffer, IntPtr.Zero) == 0
            ? buffer.ToString() : $"WLAN 0x{reason:X}";
    }

    private static IEnumerable<T> ReadList<T>(IntPtr data) where T : struct
    {
        int count = Marshal.ReadInt32(data);
        if (count is < 0 or > 4096)
            throw new InvalidDataException("Invalid Windows WLAN list size.");
        int stride = Marshal.SizeOf<T>();
        for (int i = 0; i < count; i++)
            yield return Marshal.PtrToStructure<T>(IntPtr.Add(data, 8 + i * stride));
    }

    private static void Check(uint code)
    {
        if (code != 0) throw new Win32Exception((int)code);
    }

    public void Dispose()
    {
        if (handle == IntPtr.Zero) return;
        _ = Native.WlanRegisterNotification(handle, 0, false, null, IntPtr.Zero, IntPtr.Zero, out _);
        _ = Native.WlanCloseHandle(handle, IntPtr.Zero);
        handle = IntPtr.Zero;
        GC.KeepAlive(callback);
    }

    private sealed class Attempt(Guid id, string profile)
    {
        public Guid Id { get; } = id;
        public string Profile { get; } = profile;
        public TaskCompletionSource<uint> Completed { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public uint LastFailure;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct InterfaceInfo
    {
        public Guid Id;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string Description;
        public int State;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ProfileInfo
    {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string Name;
        public uint Flags;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ConnectionParameters
    {
        public int Mode;
        [MarshalAs(UnmanagedType.LPWStr)] public string Profile;
        public IntPtr Ssid;
        public IntPtr DesiredBssids;
        public int BssType;
        public uint Flags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Notification
    {
        public uint Source, Code;
        public Guid InterfaceId;
        public uint Size;
        public IntPtr Data;
    }

    private static class Native
    {
        [UnmanagedFunctionPointer(CallingConvention.Winapi)]
        internal delegate void NotificationCallback(ref Notification notification, IntPtr context);
        [DllImport("wlanapi.dll")] internal static extern uint WlanOpenHandle(uint version, IntPtr reserved, out uint actual, out IntPtr handle);
        [DllImport("wlanapi.dll")] internal static extern uint WlanCloseHandle(IntPtr handle, IntPtr reserved);
        [DllImport("wlanapi.dll")] internal static extern void WlanFreeMemory(IntPtr data);
        [DllImport("wlanapi.dll")] internal static extern uint WlanEnumInterfaces(IntPtr handle, IntPtr reserved, out IntPtr data);
        [DllImport("wlanapi.dll")] internal static extern uint WlanGetProfileList(IntPtr handle, ref Guid id, IntPtr reserved, out IntPtr data);
        [DllImport("wlanapi.dll")] internal static extern uint WlanConnect(IntPtr handle, ref Guid id, ref ConnectionParameters settings, IntPtr reserved);
        [DllImport("wlanapi.dll")] internal static extern uint WlanRegisterNotification(IntPtr handle, uint source, [MarshalAs(UnmanagedType.Bool)] bool ignoreDuplicates, NotificationCallback? callback, IntPtr context, IntPtr reserved, out uint previous);
        [DllImport("wlanapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)] internal static extern uint WlanReasonCodeToString(uint reason, int size, System.Text.StringBuilder text, IntPtr reserved);
    }
}
