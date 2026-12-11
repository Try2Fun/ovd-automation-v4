using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

[assembly: AssemblyTitle("Fusionador OVD v4.0")]
[assembly: AssemblyDescription("Sistema Universal OVD v4.0 (Compatible Windows 7, 8, 8.1, 10 y 11 - 32/64 bits)")]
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
            info.FontFamily = 54; // FF_MODERN | TMPF_TRUETYPE
            info.FontWeight = 400;
            info.FaceName = "Consolas";
            SetCurrentConsoleFontEx(outHandle, false, ref info);
        } catch { }
    }

    static bool ConfigureConsole() {
        bool vtSupported = false;
        try {
            IntPtr handle = GetStdHandle(-11); // STD_OUTPUT_HANDLE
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
            if (ch == '\uFE0F') {
                sb.Append(' ');
                continue;
            }
            if (ch == '\u26A1' || ch == '\u2728' || ch == '\u2601' || ch == '\u2696') {
                sb.Append('*');
                continue;
            }
            if (ch == '\u23F3' || ch == '\u231B') {
                sb.Append('>');
                continue;
            }
            if (ch == '\u26A0') {
                sb.Append('!');
                continue;
            }
            if (ch == '\u2713' || ch == '\u2714') {
                sb.Append('+');
                continue;
            }
            if (ch == '\u2716' || ch == '\u2718') {
                sb.Append('x');
                continue;
            }
            if (ch == '\u25B8') {
                sb.Append('>');
                continue;
            }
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
                        if (safeEnd > pos && char.IsHighSurrogate(data[safeEnd - 1])) {
                            safeEnd--;
                        }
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
                    if (esc + 1 >= data.Length) {
                        break; // wait for rest of escape sequence
                    }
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
                        string osc = data.Substring(esc + 2, bel - (esc + 2));
                        if (osc.StartsWith("0;")) {
                            try { Console.Title = osc.Substring(2); } catch { }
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
            if (File.Exists(filePath)) {
                DeleteFile(filePath + ":Zone.Identifier");
            }
        } catch { }
    }

    static void PauseExit() {
        Console.WriteLine("\n  Presiona [ENTER] para cerrar la ventana...");
        try { Console.ReadLine(); } catch { }
    }

    static string QuoteArg(string arg) {
        if (string.IsNullOrEmpty(arg)) return "\"\"";
        if (arg.IndexOf(' ') >= 0 || arg.IndexOf('"') >= 0) {
            return "\"" + arg.Replace("\"", "\\\"") + "\"";
        }
        return arg;
    }

    static int Main(string[] args) {
        bool vtSupported = ConfigureConsole();
        try {
            Console.Title = "OVD 4.0 - Fusionador de Parroquias y Google Drive Cloud";
        } catch { }

        try {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\', '/');
            string appDir = baseDir;
            string srcDir = Path.Combine(baseDir, "codigo_fuente (No Tocar)");

            if (!Directory.Exists(srcDir)) {
                string subDir = Path.Combine(baseDir, "1. Fusionador de Parroquias");
                string subSrc = Path.Combine(subDir, "codigo_fuente (No Tocar)");
                if (Directory.Exists(subSrc)) {
                    appDir = subDir;
                    srcDir = subSrc;
                } else if (File.Exists(Path.Combine(baseDir, "build", "app.js"))) {
                    srcDir = baseDir;
                    appDir = Directory.GetParent(baseDir) != null ? Directory.GetParent(baseDir).FullName : baseDir;
                }
            }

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
                Console.WriteLine("\n  No se encontraron los archivos del motor universal OVD v4.0 en:");
                Console.WriteLine("  " + srcDir);
                Console.ResetColor();
                Console.WriteLine("\n  Verifica que copiaste la carpeta completa sin omitir 'codigo_fuente (No Tocar)' y que el antivirus no haya movido el motor.");
                PauseExit();
                return 1;
            }

            UnblockFile(nodeExe);
            UnblockFile(appJs);

            string heapLimit = (is64 && nodeExe.IndexOf("x64", StringComparison.OrdinalIgnoreCase) >= 0)
                ? "--max-old-space-size=4096"
                : "--max-old-space-size=1400";

            var sbArgs = new StringBuilder();
            sbArgs.Append(heapLimit).Append(' ').Append(QuoteArg(appJs));
            if (args != null) {
                for (int i = 0; i < args.Length; i++) {
                    sbArgs.Append(' ').Append(QuoteArg(args[i]));
                }
            }

            var psi = new ProcessStartInfo {
                FileName = nodeExe,
                Arguments = sbArgs.ToString(),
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

            if (proc.ExitCode != 0) {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("\n  [!] El sistema se detuvo con código de salida: " + proc.ExitCode);
                Console.ResetColor();
                PauseExit();
            }
            return proc.ExitCode;
        } catch (Exception ex) {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine("\n  Error al iniciar Fusionador OVD v4.0: " + ex.Message);
            Console.ResetColor();
            PauseExit();
            return 1;
        }
    }
}
