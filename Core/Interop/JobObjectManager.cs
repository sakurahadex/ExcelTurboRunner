using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace ExcelTurboRunner.Core.Interop;

/// <summary>Owns an anonymous job for the lifetime of the application's worker pool.</summary>
public sealed class JobObjectManager : IDisposable
{
    private const uint JobObjectExtendedLimitInformation = 9;
    private const uint JobObjectLimitKillOnJobClose = 0x00002000;
    private const uint ProcessTerminate = 0x0001;
    private const uint ProcessSetQuota = 0x0100;

    private readonly SafeJobHandle _job;
    private readonly object _gate = new();

    public JobObjectManager()
    {
        // The worker must not inherit a handle that would keep its own job alive.
        _job = CreateJobObjectW(0, 0);
        try
        {
            if (_job.IsInvalid)
                throw LastError(nameof(CreateJobObjectW));

            ExtendedLimitInformation limits = default;
            limits.BasicLimits.LimitFlags = JobObjectLimitKillOnJobClose;
            if (!SetInformationJobObject(_job, JobObjectExtendedLimitInformation,
                    in limits, (uint)Marshal.SizeOf<ExtendedLimitInformation>()))
                throw LastError(nameof(SetInformationJobObject));
        }
        catch
        {
            _job.Dispose();
            throw;
        }
    }

    public static int GetProcessIdFromWindow(nint hwnd)
    {
        if (hwnd == 0)
            throw new ArgumentException("A worker window handle is required.", nameof(hwnd));

        if (GetWindowThreadProcessId(hwnd, out uint processId) == 0)
            throw LastError(nameof(GetWindowThreadProcessId));

        return checked((int)processId);
    }

    /// <summary>Pass the Hwnd of a newly created, dedicated Excel.Application instance.</summary>
    public int AssignWindow(nint hwnd)
    {
        int processId = GetProcessIdFromWindow(hwnd);
        AssignProcessCore(processId, hwnd);
        return processId;
    }

    /// <summary>Assign only a worker owned by this application. Closing the job terminates it.</summary>
    public void AssignProcess(int processId) => AssignProcessCore(processId, 0);

    private void AssignProcessCore(int processId, nint hwnd)
    {
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_job.IsClosed, this);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(processId);
            if (processId == Environment.ProcessId)
                throw new ArgumentException("The host cannot join its own worker job.", nameof(processId));

            using var process = OpenProcess(ProcessSetQuota | ProcessTerminate, false, (uint)processId);
            if (process.IsInvalid)
                throw LastError(nameof(OpenProcess), processId);

            // Check the owner again after obtaining a stable handle in case the worker exited.
            if (hwnd != 0 && GetProcessIdFromWindow(hwnd) != processId)
                throw new InvalidOperationException("The worker window changed owners during assignment.");

            if (!AssignProcessToJobObject(_job, process))
                throw LastError(nameof(AssignProcessToJobObject), processId);
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            _job.Dispose();
        }
    }

    private static Win32Exception LastError(string operation, int? processId = null)
    {
        int code = Marshal.GetLastPInvokeError();
        string target = processId.HasValue ? $" (PID {processId})" : "";
        return new Win32Exception(code, $"{operation}{target} failed. {new Win32Exception(code).Message}");
    }

    private sealed class SafeJobHandle : SafeHandleZeroOrMinusOneIsInvalid
    {
        public SafeJobHandle() : base(ownsHandle: true) { }

        protected override bool ReleaseHandle() => CloseHandle(handle);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BasicLimitInformation
    {
        public long PerProcessUserTimeLimit;
        public long PerJobUserTimeLimit;
        public uint LimitFlags;
        public nuint MinimumWorkingSetSize;
        public nuint MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public nuint Affinity;
        public uint PriorityClass;
        public uint SchedulingClass;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct IoCounters
    {
        public ulong ReadOperationCount;
        public ulong WriteOperationCount;
        public ulong OtherOperationCount;
        public ulong ReadTransferCount;
        public ulong WriteTransferCount;
        public ulong OtherTransferCount;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ExtendedLimitInformation
    {
        public BasicLimitInformation BasicLimits;
        public IoCounters IoInfo;
        public nuint ProcessMemoryLimit;
        public nuint JobMemoryLimit;
        public nuint PeakProcessMemoryUsed;
        public nuint PeakJobMemoryUsed;
    }

    [DllImport("kernel32.dll", SetLastError = true, ExactSpelling = true)]
    private static extern SafeJobHandle CreateJobObjectW(nint attributes, nint name);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetInformationJobObject(SafeJobHandle job, uint informationClass,
        in ExtendedLimitInformation limits, uint length);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern SafeProcessHandle OpenProcess(uint access,
        [MarshalAs(UnmanagedType.Bool)] bool inheritHandle, uint processId);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AssignProcessToJobObject(SafeJobHandle job, SafeProcessHandle process);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(nint handle);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint GetWindowThreadProcessId(nint hwnd, out uint processId);
}
