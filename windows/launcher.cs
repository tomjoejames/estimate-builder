// Estimate Builder - Windows launcher.
//
// Compiled by "Build EXE.bat" into "Estimate Builder.exe" using the C# compiler
// that ships with the .NET Framework, so building needs nothing installed.
//
// The exe starts the app's server with the bundled Node runtime and keeps
// running while you work. Close the window to quit; the server is shut down
// with it rather than left behind.

using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;

static class Launcher
{
    static Process server;

    // Catches the window's close button, so closing it stops the server too.
    delegate bool ConsoleHandler(int signal);
    [DllImport("Kernel32")]
    static extern bool SetConsoleCtrlHandler(ConsoleHandler handler, bool add);
    static ConsoleHandler handlerRef;

    static bool OnConsoleSignal(int signal) { StopServer(); return false; }

    static void StopServer()
    {
        try { if (server != null && !server.HasExited) server.Kill(); }
        catch { }
    }

    static string FindNode(string baseDir)
    {
        string bundled = Path.Combine(baseDir, "runtime", "node", "node.exe");
        if (File.Exists(bundled)) return bundled;

        string[] usual =
        {
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "nodejs", "node.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "nodejs", "node.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "nodejs", "node.exe"),
        };
        foreach (string p in usual) if (File.Exists(p)) return p;

        string path = Environment.GetEnvironmentVariable("PATH") ?? "";
        foreach (string dir in path.Split(';'))
        {
            if (dir.Length == 0) continue;
            try
            {
                string p = Path.Combine(dir.Trim(), "node.exe");
                if (File.Exists(p)) return p;
            }
            catch { }
        }
        return null;
    }

    static int Main(string[] args)
    {
        Console.Title = "Estimate Builder";
        string baseDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
        string appDir = Path.Combine(baseDir, "app");
        string serverJs = Path.Combine(appDir, "server.js");

        if (!File.Exists(serverJs))
        {
            Console.WriteLine();
            Console.WriteLine("  The application files are missing.");
            Console.WriteLine("  Expected: " + serverJs);
            Console.WriteLine();
            Console.WriteLine("  Keep this .exe in its folder, alongside the 'app' folder.");
            Console.WriteLine();
            Console.Write("  Press Enter to close. ");
            Console.ReadLine();
            return 1;
        }

        string node = FindNode(baseDir);
        if (node == null)
        {
            Console.WriteLine();
            Console.WriteLine("  Node.js was not found.");
            Console.WriteLine();
            Console.WriteLine("  Run 'windows\\Setup.bat' once to fetch it automatically,");
            Console.WriteLine("  or install it yourself from https://nodejs.org/ (the LTS version).");
            Console.WriteLine();
            Console.Write("  Press Enter to close. ");
            Console.ReadLine();
            return 1;
        }

        // Data lives outside the program folder so replacing the app never
        // touches saved estimates.
        string data = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Estimate Builder");
        try { Directory.CreateDirectory(data); } catch { }

        var psi = new ProcessStartInfo(node, "\"" + serverJs + "\"");
        psi.WorkingDirectory = appDir;
        psi.UseShellExecute = false;
        psi.EnvironmentVariables["ESTIMATE_DATA_DIR"] = data;

        handlerRef = new ConsoleHandler(OnConsoleSignal);
        SetConsoleCtrlHandler(handlerRef, true);
        AppDomain.CurrentDomain.ProcessExit += delegate { StopServer(); };

        try
        {
            server = Process.Start(psi);
        }
        catch (Exception e)
        {
            Console.WriteLine();
            Console.WriteLine("  Could not start the application: " + e.Message);
            Console.WriteLine();
            Console.Write("  Press Enter to close. ");
            Console.ReadLine();
            return 1;
        }

        server.WaitForExit();
        return server.ExitCode;
    }
}
