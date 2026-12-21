using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

// The worker is the sole holder of the unnamed job handle. If it times out or
// exits abnormally, Windows closes the handle and terminates its Excel only.
public sealed class ExcelProcessJob : IDisposable
{
    [StructLayout(LayoutKind.Sequential)]
    struct BasicLimit {
        public long PerProcessTime, PerJobTime;
        public uint Flags;
        public UIntPtr WorkingSetMinimum, WorkingSetMaximum;
        public uint ProcessLimit;
        public UIntPtr Affinity;
        public uint Priority, SchedulingClass;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct ExtendedLimit {
        public BasicLimit Basic;
        public ulong ReadOps, WriteOps, OtherOps, ReadBytes, WriteBytes, OtherBytes;
        public UIntPtr ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
    }
    [DllImport("kernel32.dll",SetLastError=true)]
    static extern SafeFileHandle CreateJobObject(IntPtr security, string name);
    [DllImport("kernel32.dll",SetLastError=true)]
    static extern bool SetInformationJobObject(SafeFileHandle job, int infoClass, ref ExtendedLimit info, int size);
    [DllImport("kernel32.dll",SetLastError=true)]
    static extern bool AssignProcessToJobObject(SafeFileHandle job, IntPtr process);
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
    readonly SafeFileHandle handle;

    public ExcelProcessJob(int pid) {
        handle=CreateJobObject(IntPtr.Zero,null);
        if (handle.IsInvalid) throw new Win32Exception();
        try {
            var limit=new ExtendedLimit();
            limit.Basic.Flags=0x2000; // JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            if (!SetInformationJobObject(handle,9,ref limit,Marshal.SizeOf(typeof(ExtendedLimit)))) throw new Win32Exception();
            using (var process=Process.GetProcessById(pid)) {
                if (!String.Equals(process.ProcessName,"EXCEL",StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The owned process is not Excel.");
                if (!AssignProcessToJobObject(handle,process.Handle)) throw new Win32Exception();
            }
        } catch {handle.Dispose(); throw;}
    }
    public void Dispose() {handle.Dispose();}
}
