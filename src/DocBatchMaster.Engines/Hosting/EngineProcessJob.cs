using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>
/// 把宿主进程启动的文档引擎（Word / WPS）放进一个 Windows Job Object，并设置
/// JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE：宿主进程即使被外部强杀，句柄关闭时系统也会结束
/// 它拉起的引擎进程，避免遗留 /Automation 进程占用文档。
/// </summary>
public sealed class EngineProcessJob : IDisposable
{
    private const uint ExtendedLimitInformationClass = 9;
    private const uint LimitKillOnJobClose = 0x00002000;
    private const uint ProcessTerminate = 0x0001;
    private const uint ProcessSetQuota = 0x0100;
    private const uint ProcessQueryLimitedInformation = 0x1000;

    private IntPtr _handle;

    public EngineProcessJob()
    {
        if (!OperatingSystem.IsWindows()) return;
        _handle = CreateJobObject(IntPtr.Zero, null);
        if (_handle == IntPtr.Zero) return;

        var information = new JobObjectExtendedLimitInfo
        {
            BasicLimitInformation = new JobObjectBasicLimitInfo
            {
                LimitFlags = LimitKillOnJobClose,
            },
        };
        SetInformationJobObject(_handle, ExtendedLimitInformationClass, ref information,
            (uint)Marshal.SizeOf<JobObjectExtendedLimitInfo>());
    }

    public bool IsAvailable => _handle != IntPtr.Zero;

    /// <summary>把给定的引擎进程 PID 加入 Job；已经加入/已经退出的忽略。</summary>
    public int Assign(IEnumerable<int> processIds)
    {
        if (_handle == IntPtr.Zero) return 0;
        var assigned = 0;
        foreach (var pid in processIds.Distinct())
        {
            var processHandle = OpenProcess(ProcessSetQuota | ProcessTerminate | ProcessQueryLimitedInformation, false, pid);
            if (processHandle == IntPtr.Zero) continue;
            try
            {
                if (AssignProcessToJobObject(_handle, processHandle)) assigned++;
            }
            finally
            {
                CloseHandle(processHandle);
            }
        }
        return assigned;
    }

    /// <summary>把当前宿主进程也放进 Job，让以后创建的子进程自动继承（如果系统允许）。</summary>
    public bool AssignCurrentProcess()
    {
        if (_handle == IntPtr.Zero) return false;
        try
        {
            using var current = Process.GetCurrentProcess();
            return AssignProcessToJobObject(_handle, current.Handle);
        }
        catch (Exception)
        {
            return false;
        }
    }

    public void Dispose()
    {
        var handle = Interlocked.Exchange(ref _handle, IntPtr.Zero);
        if (handle != IntPtr.Zero) CloseHandle(handle);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JobObjectBasicLimitInfo
    {
        public long PerProcessUserTimeLimit;
        public long PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize;
        public UIntPtr MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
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
    private struct JobObjectExtendedLimitInfo
    {
        public JobObjectBasicLimitInfo BasicLimitInformation;
        public IoCounters IoInfo;
        public UIntPtr ProcessMemoryLimit;
        public UIntPtr JobMemoryLimit;
        public UIntPtr PeakProcessMemoryUsed;
        public UIntPtr PeakJobMemoryUsed;
    }

    [DllImport("kernel32.dll", EntryPoint = "CreateJobObjectW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string? lpName);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetInformationJobObject(
        IntPtr hJob, uint infoClass, ref JobObjectExtendedLimitInfo information, uint length);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr OpenProcess(uint desiredAccess, [MarshalAs(UnmanagedType.Bool)] bool inheritHandle, int processId);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(IntPtr hObject);
}
