using System.Text.Json;
using System.Diagnostics;
using System.IO;
using System.Security.Principal;
using Microsoft.Win32;

namespace ExcelTurboRunner.Core.Interop;

/// <summary>
/// Temporarily enable programmatic VBA access for the registered Excel version.
/// Create before starting a dedicated Excel instance and dispose as soon as patching ends.
/// This is a per-user setting, shared with other Excel instances.
/// </summary>
public sealed class VbomRegistryScope : IDisposable
{
    private const string ValueName = "AccessVBOM";
    private static readonly string[] Versions = ["16.0", "15.0", "14.0"];
    private static readonly RegistryView[] Views = [RegistryView.Registry64, RegistryView.Registry32];
    private static readonly object Gate = new();
    private static Session? _session;
    private static int _users;
    private bool _disposed;

    public string OfficeVersion { get; }

    static VbomRegistryScope()
    {
        AppDomain.CurrentDomain.ProcessExit += (_, _) =>
        {
            lock (Gate)
            {
                try { _session?.Restore(); }
                catch (Exception ex) { Trace.TraceError($"Failed to restore {ValueName}: {ex}"); }
            }
        };
    }

    public VbomRegistryScope()
    {
        lock (Gate)
        {
            _session ??= new Session(DetectOfficeVersion());
            OfficeVersion = _session.Version;
            _users++;
        }
    }

    /// <summary>Read-only discovery. Prefer the COM server that Excel.Application will activate.</summary>
    public static string DetectOfficeVersion()
    {
        using var curVer = Registry.ClassesRoot.OpenSubKey(@"Excel.Application\CurVer");
        if (curVer?.GetValue(null) is string progId)
        {
            foreach (string version in Versions)
            {
                if (progId.Equals($"Excel.Application.{version[..2]}", StringComparison.OrdinalIgnoreCase))
                    return version;
            }
        }

        // MSI and Click-to-Run can register Excel in different views. Ignore leftover
        // Office preferences or other Office products with no Excel installation.
        foreach (string version in Versions)
        {
            foreach (RegistryView view in Views)
            {
                using var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view);
                using var root = machine.OpenSubKey($@"SOFTWARE\Microsoft\Office\{version}\Excel\InstallRoot");
                if (root?.GetValue("Path") is string path && File.Exists(Path.Combine(path, "EXCEL.EXE")))
                    return version;

                using var config = machine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
                if (config?.GetValue("InstallationPath") is string folder &&
                    File.Exists(Path.Combine(folder, "root", $"Office{version[..2]}", "EXCEL.EXE")))
                    return version;
            }
        }

        throw new InvalidOperationException("未检测到已注册或已安装的 Excel 16.0、15.0 或 14.0。");
    }

    public void Dispose()
    {
        lock (Gate)
        {
            if (_disposed)
                return;

            if (_users == 1)
            {
                // On failure keep the original snapshot for a retry or ProcessExit.
                _session!.Restore();
                _session = null;
            }

            _users--;
            _disposed = true;
        }
    }

    private static void CheckPolicy(string version)
    {
        string path = $@"Software\Policies\Microsoft\Office\{version}\Excel\Security";
        foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
        {
            foreach (RegistryView view in Views)
            {
                using var root = RegistryKey.OpenBaseKey(hive, view);
                using var policy = root.OpenSubKey(path);
                if (policy?.GetValue(ValueName) is { } setting && setting is not 1)
                    throw new UnauthorizedAccessException($"Excel 策略禁止访问 VBA 工程。{policy.Name}\\{ValueName}");
            }
        }
    }

    // The first worker saves the original value. Only the last worker restores it,
    // regardless of the order and threads on which the scopes are disposed.
    internal static string RestoreFile { get; set; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "ExcelTurboRunner", "vbom-restore.json");

    private sealed record Snapshot(int Pid, long Started, string Version, RegistryValueKind Kind, JsonElement Original);

    private static EventWaitHandle Acquire(out bool created)
    {
        using var identity = WindowsIdentity.GetCurrent();
        return new EventWaitHandle(false, EventResetMode.ManualReset,
            $@"Global\ExcelTurboRunner.VBOM.{identity.User!.Value}", out created);
    }

    public static void Recover()
    {
        lock (Gate)
        {
            if (_session != null || !File.Exists(RestoreFile)) return;
            using var owner = Acquire(out bool created);
            if (created) RecoverOwned();
        }
    }

    private static void RecoverOwned()
    {
        if (!File.Exists(RestoreFile)) return;
        var state = JsonSerializer.Deserialize<Snapshot>(File.ReadAllBytes(RestoreFile));
        if (state == null || !Versions.Contains(state.Version) || state.Pid<=0 || state.Started<=0)
            throw new InvalidDataException("Invalid AccessVBOM recovery record");
        try
        {
            using var owner = Process.GetProcessById(state.Pid);
            if (!owner.HasExited && owner.StartTime.ToUniversalTime().Ticks == state.Started)
                throw new InvalidOperationException("AccessVBOM recovery owner is still running.");
        }
        catch (ArgumentException) { /* The recorded PID has exited. */ }
        object? original = state.Kind switch
        {
            RegistryValueKind.Unknown when state.Original.ValueKind == JsonValueKind.Null => null,
            RegistryValueKind.DWord => state.Original.GetInt32(),
            RegistryValueKind.QWord => state.Original.GetInt64(),
            RegistryValueKind.String or RegistryValueKind.ExpandString => state.Original.GetString(),
            RegistryValueKind.MultiString => state.Original.Deserialize<string[]>(),
            RegistryValueKind.Binary or RegistryValueKind.None => state.Original.GetBytesFromBase64(),
            _ => throw new InvalidDataException("Invalid AccessVBOM value type")
        };
        RestoreValue(state.Version, original, state.Kind);
    }

    private static void RestoreValue(string version, object? original, RegistryValueKind kind)
    {
        using var key = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{version}\Excel\Security", true);
        if (key?.GetValue(ValueName) is 1)
        {
            if (original is null) key.DeleteValue(ValueName, false);
            else key.SetValue(ValueName, original, kind);
            key.Flush();
        }
        File.Delete(RestoreFile);
    }

    private static void SaveSnapshot(string version, RegistryValueKind kind, object? original)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(RestoreFile)!);
        using var current = Process.GetCurrentProcess();
        var snapshot = new Snapshot(current.Id, current.StartTime.ToUniversalTime().Ticks, version,
            kind, JsonSerializer.SerializeToElement(original));
        string temp = RestoreFile + "." + Guid.NewGuid().ToString("N");
        using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
        {
            JsonSerializer.Serialize(stream, snapshot);
            stream.Flush(true);
        }
        File.Move(temp, RestoreFile);
    }

    private sealed class Session
    {
        private readonly EventWaitHandle _ownership;
        private readonly string _path;
        private readonly object? _original;
        private readonly RegistryValueKind _kind;

        public string Version { get; }

        public Session(string version)
        {
            Version = version;
            _path = $@"Software\Microsoft\Office\{version}\Excel\Security";
            CheckPolicy(version);

            // A second runner must not snapshot the first runner's temporary value.
            // Named event lifetime is handle-based, unlike thread-affine mutex ownership.
            _ownership = Acquire(out bool created);
            try
            {
                if (!created)
                    throw new InvalidOperationException("另一个 ExcelTurboRunner 实例正在管理 AccessVBOM。");

                RecoverOwned();
                using var key = Registry.CurrentUser.CreateSubKey(_path, writable: true);
                if (key.GetValueNames().Contains(ValueName, StringComparer.OrdinalIgnoreCase))
                {
                    _kind = key.GetValueKind(ValueName);
                    _original = key.GetValue(ValueName, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                    if (_kind == RegistryValueKind.Unknown || _original is null)
                        throw new InvalidDataException($"无法安全备份 {key.Name}\\{ValueName}。");
                }

                if (_original is not 1)
                {
                    SaveSnapshot(version, _kind, _original);
                    try { key.SetValue(ValueName, 1, RegistryValueKind.DWord); }
                    catch { RestoreValue(version, _original, _kind); throw; }
                }
            }
            catch
            {
                _ownership.Dispose();
                throw;
            }
        }

        public void Restore()
        {
            if (_original is not 1) RestoreValue(Version, _original, _kind);
            _ownership.Dispose();
        }
    }
}
