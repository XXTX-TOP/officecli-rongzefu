// SPDX-License-Identifier: Apache-2.0

using System.ComponentModel;
using System.Diagnostics;

namespace OfficeCli.Core;

internal static class OfficeIntegrationTools
{
    public static string Executable(string name)
    {
        var win = OperatingSystem.IsWindows();
        var dir = Environment.GetEnvironmentVariable("OFFICECLI_TOOLS_BIN") ??
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                ".local", "share", "officecli-rzf", "engines", win ? "Scripts" : "bin");
        var exe = win ? (name == "python3" ? "python.exe" : name + ".exe") : name;
        var path = Path.Combine(dir, exe);
        return File.Exists(path) ? path : exe;
    }

    public static int Run(string executable, IEnumerable<string> args, Action<string>? captureError = null)
    {
        var start = new ProcessStartInfo(Executable(executable)) { UseShellExecute = false, RedirectStandardError = captureError != null };
        foreach (var arg in args) start.ArgumentList.Add(arg);
        try
        {
            using var process = Process.Start(start) ?? throw new IOException($"Cannot start {executable}");
            if (captureError != null) captureError(process.StandardError.ReadToEnd());
            process.WaitForExit();
            return process.ExitCode;
        }
        catch (Win32Exception ex) when (ex.NativeErrorCode is 2 or 3)
        {
            throw new CliException($"Missing {executable}. Install the integrations described in README.md.")
                { Code = "integration_not_found" };
        }
    }

    public static int RunScript(string resource, List<string> args, Action<string>? captureError = null)
    {
        using var stream = typeof(OfficeIntegrationTools).Assembly.GetManifestResourceStream(resource)
            ?? throw new InvalidDataException($"Missing embedded resource: {resource}");
        using var reader = new StreamReader(stream);
        return Run("python3", ["-X", "utf8", "-c", reader.ReadToEnd(), ..args], captureError);
    }
}
