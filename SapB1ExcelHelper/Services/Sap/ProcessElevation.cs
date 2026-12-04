using System.Diagnostics;
using System.Runtime.InteropServices;

namespace SapB1ExcelHelper.Services.Sap;

/// <summary>
/// SAP Business One 9.2 refuses a UI API connection from a process whose
/// administrator elevation differs from SAP's. These helpers explain that case.
/// </summary>
internal static class ProcessElevation
{
    private const uint ProcessQueryLimitedInformation = 0x1000;
    private const uint TokenQuery = 0x0008;
    private const int TokenElevation = 20;

    /// <summary>True or false when Windows tells; null when it cannot be read.</summary>
    public static bool? IsElevated(int processId)
    {
        var process = OpenProcess(ProcessQueryLimitedInformation, false, processId);
        if (process == 0)
        {
            return null;
        }

        try
        {
            if (!OpenProcessToken(process, TokenQuery, out var token))
            {
                return null;
            }

            try
            {
                return GetTokenInformation(token, TokenElevation, out var elevated, sizeof(int), out _)
                    ? elevated != 0
                    : null;
            }
            finally
            {
                _ = CloseHandle(token);
            }
        }
        finally
        {
            _ = CloseHandle(process);
        }
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern nint OpenProcess(uint access, bool inheritHandle, int processId);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool OpenProcessToken(nint process, uint access, out nint token);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetTokenInformation(nint token, int informationClass, out int information, int length, out int returned);

    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(nint handle);
}

internal static class SapConnectionDiagnostics
{
    private const string SapProcessName = "SAP Business One";

    /// <summary>Turns a failed UI API connection into advice the user can act on.</summary>
    public static string Explain(Exception exception)
    {
        using var currentProcess = Process.GetCurrentProcess();
        var sessionId = currentProcess.SessionId;
        var sapProcesses = Process.GetProcessesByName(SapProcessName);
        try
        {
            var sap = sapProcesses.FirstOrDefault(process => process.SessionId == sessionId);
            if (sap is null)
            {
                return "SAP Business One is not running in this Windows session. Open SAP and log in, then press the hotkey again.";
            }

            var helperElevated = ProcessElevation.IsElevated(Environment.ProcessId);
            var sapElevated = ProcessElevation.IsElevated(sap.Id);
            if (helperElevated == true && sapElevated == false)
            {
                return "The helper runs as administrator but SAP does not, so SAP refuses the connection. Exit the helper and start it normally (not \"Run as administrator\").";
            }

            if (helperElevated == false && sapElevated == true)
            {
                return "SAP runs as administrator but the helper does not, so SAP refuses the connection. Start SAP normally, or start the helper with \"Run as administrator\" as well.";
            }

            return $"Could not connect to SAP Business One ({exception.Message.Trim()}). Make sure SAP is open and logged in, then press the hotkey again.";
        }
        finally
        {
            foreach (var process in sapProcesses)
            {
                process.Dispose();
            }
        }
    }
}
