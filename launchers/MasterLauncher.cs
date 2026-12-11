using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

[assembly: AssemblyTitle("ACTUALIZAR TODO OVD v4.0")]
[assembly: AssemblyDescription("Botón Maestro Universal OVD v4.0 — Parroquias (SINADRO + 5 Bases Drive) + Actividades (Formulario + Drive)")]
[assembly: AssemblyConfiguration("")]
[assembly: AssemblyCompany("Observatorio Venezolano de Drogas")]
[assembly: AssemblyProduct("OVD Versión 4.0 Cloud")]
[assembly: AssemblyCopyright("Observatorio Venezolano de Drogas")]
[assembly: AssemblyTrademark("OVD")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]

class Program {
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr GetStdHandle(int nStdHandle);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool DeleteFile(string lpFileName);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct CONSOLE_FONT_INFO_EX {
        public uint cbSize;
        public uint nFont;
        public short dwFontSizeX;
        public short dwFontSizeY;
        public int FontFamily;
        public int FontWeight;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string FaceName;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool SetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindow, ref CONSOLE_FONT_INFO_EX lpConsoleCurrentFontEx);

    static readonly object ConsoleLock = new object();

    static void TrySetTrueTypeConsoleFont(IntPtr outHandle) {
        try {
            var info = new CONSOLE_FONT_INFO_EX();
            info.cbSize = (uint)Marshal.SizeOf(typeof(CONSOLE_FONT_INFO_EX));
            info.dwFontSizeX = 0;
            info.dwFontSizeY = 16;
            info.FontFamily = 54;
            info.FontWeight = 400;
            info.FaceName = "Consolas";
            SetCurrentConsoleFontEx(outHandle, false, ref info);
        } catch { }
    }

    static bool ConfigureConsole() {
        bool vtSupported = false;
        try {
            IntPtr handle = GetStdHandle(-11);
            uint mode;
            if (GetConsoleMode(handle, out mode)) {
                if (Environment.GetEnvironmentVariable("OVD_FORCE_WIN8") != "1") {
                    vtSupported = SetConsoleMode(handle, mode | 0x0004);
                }
            }
            if (!vtSupported) {
                TrySetTrueTypeConsoleFont(handle);
            }
            Console.OutputEncoding = Encoding.UTF8;
            Console.InputEncoding = Encoding.UTF8;
            if (Console.BufferWidth < 96) Console.BufferWidth = 96;
            int targetW = Math.Min(96, Console.LargestWindowWidth);
            if (Console.WindowWidth < targetW) Console.WindowWidth = targetW;
        } catch { }
        return vtSupported;
    }

    static void ApplyAnsiCode(string code) {
        if (string.IsNullOrEmpty(code) || code == "0") {
            Console.ResetColor();
            return;
        }
        if (code.Contains("38;2;16;185;129") || code == "92;1") Console.ForegroundColor = ConsoleColor.Green;
        else if (code == "32") Console.ForegroundColor = ConsoleColor.DarkGreen;
        else if (code.Contains("38;2;251;191;36") || code == "93;1") Console.ForegroundColor = ConsoleColor.Yellow;
        else if (code == "33") Console.ForegroundColor = ConsoleColor.DarkYellow;
        else if (code.Contains("38;2;167;139;250")) Console.ForegroundColor = ConsoleColor.Magenta;
        else if (code == "96;1") Console.ForegroundColor = ConsoleColor.Cyan;
        else if (code == "36") Console.ForegroundColor = ConsoleColor.DarkCyan;
        else if (code == "94;1") Console.ForegroundColor = ConsoleColor.Blue;
        else if (code == "34") Console.ForegroundColor = ConsoleColor.DarkBlue;
        else if (code == "91;1" || code == "31") Console.ForegroundColor = ConsoleColor.Red;
        else if (code == "97;1" || code == "1") Console.ForegroundColor = ConsoleColor.White;
        else if (code == "90") Console.ForegroundColor = ConsoleColor.DarkGray;
        else if (code == "37") Console.ForegroundColor = ConsoleColor.Gray;
    }

    static string CleanLegacyText(string s) {
        if (string.IsNullOrEmpty(s)) return s;
        var sb = new StringBuilder(s.Length);
        for (int i = 0; i < s.Length; i++) {
            char ch = s[i];
            if (char.IsHighSurrogate(ch) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) {
                sb.Append("* ");
                i++;
                continue;
            }
            if (ch == '\uFE0F') { sb.Append(' '); continue; }
            if (ch == '\u26A1' || ch == '\u2728' || ch == '\u2601' || ch == '\u2696') { sb.Append('*'); continue; }
            if (ch == '\u23F3' || ch == '\u231B') { sb.Append('>'); continue; }
            if (ch == '\u26A0') { sb.Append('!'); continue; }
            if (ch == '\u2713' || ch == '\u2714') { sb.Append('+'); continue; }
            if (ch == '\u2716' || ch == '\u2718') { sb.Append('x'); continue; }
            if (ch == '\u25B8') { sb.Append('>'); continue; }
            sb.Append(ch);
        }
        return sb.ToString();
    }

    static void PumpAnsiStream(StreamReader reader) {
        char[] buf = new char[512];
        var pending = new StringBuilder();
        try {
            int n;
            while ((n = reader.Read(buf, 0, buf.Length)) > 0) {
                pending.Append(buf, 0, n);
                string data = pending.ToString();
                int pos = 0;
                while (pos < data.Length) {
                    int esc = data.IndexOf('\x1b', pos);
                    if (esc == -1) {
                        int safeEnd = data.Length;
                        if (safeEnd > pos && char.IsHighSurrogate(data[safeEnd - 1])) safeEnd--;
                        if (safeEnd > pos) {
                            string txt = CleanLegacyText(data.Substring(pos, safeEnd - pos));
                            lock (ConsoleLock) { Console.Write(txt); }
                            pos = safeEnd;
                        }
                        break;
                    }
                    if (esc > pos) {
                        string txt = CleanLegacyText(data.Substring(pos, esc - pos));
                        lock (ConsoleLock) { Console.Write(txt); }
                    }
                    if (esc + 1 >= data.Length) break;
                    char next = data[esc + 1];
                    if (next == '[') {
                        int mIdx = data.IndexOf('m', esc + 2);
                        if (mIdx == -1) {
                            if (data.Length - esc > 32) { pos = esc + 2; continue; }
                            break;
                        }
                        string code = data.Substring(esc + 2, mIdx - (esc + 2));
                        lock (ConsoleLock) { ApplyAnsiCode(code); }
                        pos = mIdx + 1;
                    } else if (next == ']') {
                        int bel = data.IndexOf('\x07', esc + 2);
                        if (bel == -1) {
                            if (data.Length - esc > 200) { pos = esc + 2; continue; }
                            break;
                        }
                        pos = bel + 1;
                    } else {
                        pos = esc + 1;
                    }
                }
                pending.Remove(0, pos);
            }
            if (pending.Length > 0) {
                lock (ConsoleLock) { Console.Write(CleanLegacyText(pending.ToString())); }
            }
        } catch { }
    }

    static void UnblockFile(string filePath) {
        try {
            if (File.Exists(filePath)) DeleteFile(filePath + ":Zone.Identifier");
        } catch { }
    }

    static string QuoteArg(string arg) {
        if (string.IsNullOrEmpty(arg)) return "\"\"";
        if (arg.IndexOf(' ') >= 0 || arg.IndexOf('"') >= 0) return "\"" + arg.Replace("\"", "\\\"") + "\"";
        return arg;
    }

    static int RunModule(string appDir, string label, bool vtSupported) {
        string srcDir = Path.Combine(appDir, "codigo_fuente (No Tocar)");
        string motorDir = Path.Combine(srcDir, "motor");
        bool is64 = Environment.Is64BitOperatingSystem;
        string nodeExe = Path.Combine(motorDir, is64 ? "node-x64.exe" : "node-x86.exe");
        if (!File.Exists(nodeExe)) {
            string altExe = Path.Combine(motorDir, "node-x86.exe");
            if (File.Exists(altExe)) nodeExe = altExe;
        }
        string appJs = Path.Combine(srcDir, "build", "app.js");

        if (!File.Exists(nodeExe) || !File.Exists(appJs)) {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine("\n  [X] No se encontró el módulo '" + label + "' en: " + srcDir);
            Console.ResetColor();
            return 1;
        }

        UnblockFile(nodeExe);
        UnblockFile(appJs);

        string heapLimit = (is64 && nodeExe.IndexOf("x64", StringComparison.OrdinalIgnoreCase) >= 0)
            ? "--max-old-space-size=4096"
            : "--max-old-space-size=1400";

        var psi = new ProcessStartInfo {
            FileName = nodeExe,
            Arguments = heapLimit + " " + QuoteArg(appJs),
            WorkingDirectory = appDir,
            UseShellExecute = false,
            RedirectStandardOutput = !vtSupported,
            RedirectStandardError = !vtSupported
        };
        if (!vtSupported) {
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;
        }
        psi.EnvironmentVariables["OVD_APP_DIR"] = appDir;
        psi.EnvironmentVariables["OVD_NO_WAIT"] = "1";
        psi.EnvironmentVariables["NODE_SKIP_PLATFORM_CHECK"] = "1";

        var proc = Process.Start(psi);
        if (!vtSupported) {
            var tOut = new Thread(() => PumpAnsiStream(proc.StandardOutput)) { IsBackground = true };
            var tErr = new Thread(() => PumpAnsiStream(proc.StandardError)) { IsBackground = true };
            tOut.Start();
            tErr.Start();
            proc.WaitForExit();
            tOut.Join(2000);
            tErr.Join(2000);
            Console.ResetColor();
        } else {
            proc.WaitForExit();
        }
        return proc.ExitCode;
    }

    static void PrintSectionBanner(string title) {
        Console.WriteLine("");
        Console.ForegroundColor = ConsoleColor.Yellow;
        Console.WriteLine("  ==============================================================================");
        Console.WriteLine("   >>> " + title);
        Console.WriteLine("  ==============================================================================");
        Console.ResetColor();
    }

    static int Main(string[] args) {
        bool vtSupported = ConfigureConsole();
        try {
            Console.Title = "ACTUALIZAR TODO OVD v4.0 — Parroquias + Actividades (1 Clic)";
        } catch { }

        var sw = Stopwatch.StartNew();
        string rootDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\', '/');
        string dirParr = Path.Combine(rootDir, "1. Fusionador de Parroquias");
        string dirAct = Path.Combine(rootDir, "2. Depurador de Actividades");

        Console.ForegroundColor = ConsoleColor.Cyan;
        Console.WriteLine("");
        Console.WriteLine("  ╔══════════════════════════════════════════════════════════════════════════════╗");
        Console.WriteLine("  ║        ACTUALIZADOR MAESTRO OVD v4.0 • EJECUCIÓN AUTOMÁTICA (1 CLIC)         ║");
        Console.WriteLine("  ║   1) Fusionador de Parroquias (SINADRO + 5 Bases Google Drive + Excel PC)    ║");
        Console.WriteLine("  ║   2) Depurador de Actividades (Formulario Drive + BD Compilada + Excel PC)   ║");
        Console.WriteLine("  ╚══════════════════════════════════════════════════════════════════════════════╝");
        Console.ResetColor();

        PrintSectionBanner("FASE 1 DE 2: INICIANDO FUSIONADOR DE PARROQUIAS OVD v4.0...");
        int code1 = RunModule(dirParr, "1. Fusionador de Parroquias", vtSupported);

        PrintSectionBanner("FASE 2 DE 2: INICIANDO DEPURADOR DE ACTIVIDADES OVD v4.0...");
        int code2 = RunModule(dirAct, "2. Depurador de Actividades", vtSupported);

        sw.Stop();
        Console.WriteLine("");
        Console.ForegroundColor = (code1 == 0 && code2 == 0) ? ConsoleColor.Green : ConsoleColor.Yellow;
        Console.WriteLine("  ╔══════════════════════════════════════════════════════════════════════════════╗");
        Console.WriteLine("  ║                    RESUMEN FINAL — ACTUALIZADOR MAESTRO OVD                  ║");
        Console.WriteLine("  ╠══════════════════════════════════════════════════════════════════════════════╣");
        Console.WriteLine("  ║  • Módulo 1 (Parroquias + 5 Bases Drive) : " + (code1 == 0 ? "COMPLETADO OK               " : ("CON AVISO (código " + code1 + ")       ")).PadRight(34) + "║");
        Console.WriteLine("  ║  • Módulo 2 (Actividades + Base Drive)   : " + (code2 == 0 ? "COMPLETADO OK               " : ("CON AVISO (código " + code2 + ")       ")).PadRight(34) + "║");
        Console.WriteLine("  ║  • Tiempo total de operación             : " + (sw.Elapsed.TotalSeconds.ToString("0.0") + " segundos").PadRight(34) + "║");
        Console.WriteLine("  ╚══════════════════════════════════════════════════════════════════════════════╝");
        Console.ResetColor();

        if (Environment.GetEnvironmentVariable("OVD_NO_WAIT") != "1") {
            Console.WriteLine("\n  Presiona [ENTER] para cerrar la ventana...");
            try { Console.ReadLine(); } catch { }
        }
        return (code1 == 0 && code2 == 0) ? 0 : 1;
    }
}
