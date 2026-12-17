using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace BrowserCacheDoctor
{
    public enum BrowserKind
    {
        Chrome = 0,
        Edge = 1
    }

    public class BrowserSpec
    {
        public BrowserKind Kind;
        public string DisplayName;
        public string ProcessName;
        public string UserDataDir;
        public string UserDataSource;
        public string MainProcessExplicitUserDataDir;
        public string CustomDiskCacheDir;
        public string ExePath;
        public string FlagsQuicUrl;
    }

    public class CleanTarget
    {
        public int CategoryId;
        public string FullPath;
        public string RelativeDisplay;
        public bool IsFile;
        public long Bytes;
        public int FileCount;
    }

    public class CategorySummary
    {
        public int Id;
        public string Title;
        public string PlainDesc;
        public bool DefaultChecked;
        public long TotalBytes;
        public int TotalFiles;
        public List<CleanTarget> Targets;

        public CategorySummary()
        {
            Targets = new List<CleanTarget>();
        }
    }

    public class DiagnosticReport
    {
        public BrowserSpec Browser;
        public bool UserDataExists;
        public int ProfileCount;
        public List<string> ProfileNames;
        public int TotalProcessCount;
        public int VisibleWindowCount;
        public int WebAppWindowCount;
        public int IncognitoWindowCount;
        public int BackgroundProcessCount;
        public string DriveName;
        public double DriveFreeGB;
        public double DriveTotalGB;
        public bool BackgroundModeEnabled;
        public bool BackgroundModeKnown;
        public Dictionary<int, CategorySummary> Categories;
        public int LeftoverTempCount;

        public DiagnosticReport()
        {
            ProfileNames = new List<string>();
            Categories = new Dictionary<int, CategorySummary>();
        }
    }

    internal static class NativeMethods
    {
        internal delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        internal static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        internal static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        internal static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        internal static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        internal static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", SetLastError = true)]
        internal static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        internal static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        internal static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        internal static extern int GetWindowTextLength(IntPtr hWnd);

        [DllImport("user32.dll")]
        internal static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("dwmapi.dll")]
        internal static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);

        internal const int DWMWA_CLOAKED = 14;

        [DllImport("shell32.dll")]
        internal static extern int SHGetPropertyStoreForWindow(
            IntPtr hwnd,
            ref Guid iid,
            [Out, MarshalAs(UnmanagedType.Interface)] out IPropertyStore propertyStore);

        [DllImport("ole32.dll")]
        internal static extern int PropVariantClear(ref PropVariant pvar);

        internal const uint GW_OWNER = 4;
        internal const int GWL_EXSTYLE = -20;
        internal const int WS_EX_TOOLWINDOW = 0x00000080;
        internal const uint WM_CLOSE = 0x0010;

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        internal struct PropertyKey
        {
            public Guid fmtid;
            public uint pid;
        }

        [StructLayout(LayoutKind.Explicit)]
        internal struct PropVariant
        {
            [FieldOffset(0)]
            public ushort vt;
            [FieldOffset(8)]
            public short boolVal;
            [FieldOffset(8)]
            public IntPtr ptrVal;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        internal interface IPropertyStore
        {
            [PreserveSig] int GetCount(out uint cProps);
            [PreserveSig] int GetAt(uint iProp, out PropertyKey pkey);
            [PreserveSig] int GetValue(ref PropertyKey key, out PropVariant pv);
            [PreserveSig] int SetValue(ref PropertyKey key, ref PropVariant pv);
            [PreserveSig] int Commit();
        }

        internal static bool IsWindowPreventPinning(IntPtr hWnd)
        {
            IPropertyStore store = null;
            try
            {
                Guid iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
                int hr = SHGetPropertyStoreForWindow(hWnd, ref iid, out store);
                if (hr != 0 || store == null) return false;

                // PKEY_AppUserModel_PreventPinning: Chromium 为所有无痕/隐私窗口设置该属性
                PropertyKey key = new PropertyKey();
                key.fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
                key.pid = 9;

                PropVariant pv;
                if (store.GetValue(ref key, out pv) == 0)
                {
                    try
                    {
                        // VT_BOOL == 11, VARIANT_TRUE == -1 (non-zero)
                        if (pv.vt == 11 && pv.boolVal != 0)
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        PropVariantClear(ref pv);
                    }
                }
            }
            catch
            {
            }
            finally
            {
                if (store != null)
                {
                    try { Marshal.ReleaseComObject(store); } catch { }
                }
            }
            return false;
        }
    }

    public static class BrowserCore
    {
        private static string GetSavedPathConfigFile()
        {
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "browser_paths.ini");
        }

        public static string LoadRememberedPath(string key)
        {
            try
            {
                string cfg = GetSavedPathConfigFile();
                if (!File.Exists(cfg)) return "";
                string[] lines = File.ReadAllLines(cfg, Encoding.UTF8);
                string prefix = key + "=";
                for (int i = 0; i < lines.Length; i++)
                {
                    if (lines[i].StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    {
                        string val = lines[i].Substring(prefix.Length).Trim();
                        if (Directory.Exists(val)) return val;
                    }
                }
            }
            catch
            {
            }
            return "";
        }

        public static void SaveRememberedPath(string key, string dirPath)
        {
            try
            {
                if (string.IsNullOrEmpty(dirPath) || !Directory.Exists(dirPath)) return;
                string cfg = GetSavedPathConfigFile();
                Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (File.Exists(cfg))
                {
                    string[] lines = File.ReadAllLines(cfg, Encoding.UTF8);
                    for (int i = 0; i < lines.Length; i++)
                    {
                        int eq = lines[i].IndexOf('=');
                        if (eq > 0)
                        {
                            map[lines[i].Substring(0, eq).Trim()] = lines[i].Substring(eq + 1).Trim();
                        }
                    }
                }
                map[key] = dirPath;
                List<string> outLines = new List<string>();
                foreach (KeyValuePair<string, string> kv in map)
                {
                    outLines.Add(kv.Key + "=" + kv.Value);
                }
                File.WriteAllLines(cfg, outLines.ToArray(), Encoding.UTF8);
            }
            catch
            {
            }
        }

        private static List<string> GetShellAppDataRoots()
        {
            List<string> roots = new List<string>();
            AddUniqueString(roots, Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));
            AddUniqueString(roots, Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData));

            // 读取注册表 User Shell Folders / Shell Folders，捕获各种系统迁移工具搬家到 D盘/E盘 的目录
            string[] regPaths = new string[]
            {
                @"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
                @"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders"
            };
            string[] valueNames = new string[] { "Local AppData", "AppData" };

            for (int r = 0; r < regPaths.Length; r++)
            {
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.OpenSubKey(regPaths[r]))
                    {
                        if (k == null) continue;
                        for (int v = 0; v < valueNames.Length; v++)
                        {
                            object raw = k.GetValue(valueNames[v]);
                            if (raw != null)
                            {
                                string expanded = Environment.ExpandEnvironmentVariables(raw.ToString());
                                if (Directory.Exists(expanded))
                                {
                                    AddUniqueString(roots, expanded);
                                    string msSub = Path.Combine(expanded, "Microsoft");
                                    if (Directory.Exists(msSub))
                                    {
                                        AddUniqueString(roots, msSub);
                                    }
                                }
                            }
                        }
                    }
                }
                catch
                {
                }
            }

            // 同时加入 Roaming\Microsoft 变体
            string roaming = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            if (!string.IsNullOrEmpty(roaming))
            {
                string roamingMs = Path.Combine(roaming, "Microsoft");
                if (Directory.Exists(roamingMs))
                {
                    AddUniqueString(roots, roamingMs);
                }
            }

            return roots;
        }

        private static void AddUniqueString(List<string> list, string val)
        {
            if (string.IsNullOrEmpty(val)) return;
            for (int i = 0; i < list.Count; i++)
            {
                if (string.Equals(list[i], val, StringComparison.OrdinalIgnoreCase)) return;
            }
            list.Add(val);
        }

        private static List<string> ScanShortcutUserDataDirs(string targetExeName)
        {
            List<string> found = new List<string>();
            List<string> shortcutFolders = new List<string>();
            AddUniqueString(shortcutFolders, Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory));
            AddUniqueString(shortcutFolders, Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory));
            AddUniqueString(shortcutFolders, Environment.GetFolderPath(Environment.SpecialFolder.StartMenu));
            AddUniqueString(shortcutFolders, Environment.GetFolderPath(Environment.SpecialFolder.CommonStartMenu));
            string roaming = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            if (!string.IsNullOrEmpty(roaming))
            {
                AddUniqueString(shortcutFolders, Path.Combine(roaming, @"Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar"));
            }

            for (int i = 0; i < shortcutFolders.Count; i++)
            {
                string folder = shortcutFolders[i];
                if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) continue;
                try
                {
                    string[] lnks = Directory.GetFiles(folder, "*.lnk", SearchOption.AllDirectories);
                    for (int j = 0; j < lnks.Length; j++)
                    {
                        try
                        {
                            byte[] raw = File.ReadAllBytes(lnks[j]);
                            string uni = Encoding.Unicode.GetString(raw);
                            if (uni.IndexOf(targetExeName, StringComparison.OrdinalIgnoreCase) >= 0 &&
                                uni.IndexOf("--user-data-dir=", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // 清理二进制零字符后提取参数
                                string cleaned = uni.Replace('\0', ' ');
                                string dir = ExtractCmdSwitch(cleaned, "--user-data-dir");
                                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                                {
                                    AddUniqueString(found, dir);
                                }
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                catch
                {
                }
            }
            return found;
        }

        public static BrowserSpec GetBrowserSpec(BrowserKind kind)
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            List<string> appRoots = GetShellAppDataRoots();
            List<string> candidates = new List<string>();

            BrowserSpec spec = new BrowserSpec();
            spec.Kind = kind;
            spec.UserDataSource = "自动定位路径";
            spec.MainProcessExplicitUserDataDir = "";
            spec.CustomDiskCacheDir = "";

            if (kind == BrowserKind.Chrome)
            {
                spec.DisplayName = "Google Chrome";
                spec.ProcessName = "chrome";

                string remembered = LoadRememberedPath("chrome_userdata");
                if (!string.IsNullOrEmpty(remembered)) AddUniqueString(candidates, remembered);

                for (int i = 0; i < appRoots.Count; i++)
                {
                    AddUniqueString(candidates, Path.Combine(appRoots[i], @"Google\Chrome\User Data"));
                }

                List<string> lnkDirs = ScanShortcutUserDataDirs("chrome.exe");
                for (int i = 0; i < lnkDirs.Count; i++) AddUniqueString(candidates, lnkDirs[i]);

                spec.ExePath = FindBrowserExe("chrome.exe", new string[]
                {
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Google\Chrome\Application\chrome.exe"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Google\Chrome\Application\chrome.exe"),
                    Path.Combine(localAppData, @"Google\Chrome\Application\chrome.exe")
                });
                spec.UserDataDir = PickBestUserDataDir(candidates.ToArray(), out spec.UserDataSource);
                spec.FlagsQuicUrl = "chrome://flags/#enable-quic";
                ApplyPolicyPaths(spec, @"SOFTWARE\Policies\Google\Chrome");
            }
            else
            {
                spec.DisplayName = "Microsoft Edge";
                spec.ProcessName = "msedge";

                string remembered = LoadRememberedPath("edge_userdata");
                if (!string.IsNullOrEmpty(remembered)) AddUniqueString(candidates, remembered);

                for (int i = 0; i < appRoots.Count; i++)
                {
                    AddUniqueString(candidates, Path.Combine(appRoots[i], @"Microsoft\Edge\User Data"));
                    AddUniqueString(candidates, Path.Combine(appRoots[i], @"Edge\User Data"));
                }

                List<string> lnkDirs = ScanShortcutUserDataDirs("msedge.exe");
                for (int i = 0; i < lnkDirs.Count; i++) AddUniqueString(candidates, lnkDirs[i]);

                spec.ExePath = FindBrowserExe("msedge.exe", new string[]
                {
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft\Edge\Application\msedge.exe"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft\Edge\Application\msedge.exe"),
                    Path.Combine(localAppData, @"Microsoft\Edge\Application\msedge.exe")
                });
                spec.UserDataDir = PickBestUserDataDir(candidates.ToArray(), out spec.UserDataSource);
                spec.FlagsQuicUrl = "edge://flags/#enable-quic";
                ApplyPolicyPaths(spec, @"SOFTWARE\Policies\Microsoft\Edge");
            }

            // 从正在运行的浏览器进程命令行（如 "--user-data-dir=..."）或绿色版目录自动识别真实活跃目录
            DetectLiveProcessPaths(spec);
            DetectPortableUserDataFallback(spec);

            // 一旦识别到真实有效的数据目录，自动持久化记忆下来，下次即便浏览器关闭也能秒级命中！
            if (HasAnyProfileData(spec.UserDataDir))
            {
                SaveRememberedPath(kind == BrowserKind.Chrome ? "chrome_userdata" : "edge_userdata", spec.UserDataDir);
            }

            return spec;
        }

        private static string PickBestUserDataDir(string[] candidates, out string sourceLabel)
        {
            sourceLabel = "默认系统路径";
            string best = candidates[0];
            DateTime bestTime = DateTime.MinValue;
            int bestScore = -1;

            for (int i = 0; i < candidates.Length; i++)
            {
                string dir = candidates[i];
                if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) continue;

                int score = 0;
                DateTime lastTouch = DateTime.MinValue;
                try
                {
                    string ls = Path.Combine(dir, "Local State");
                    if (File.Exists(ls))
                    {
                        score += 2;
                        lastTouch = File.GetLastWriteTimeUtc(ls);
                    }
                    string[] subs = Directory.GetDirectories(dir);
                    for (int s = 0; s < subs.Length; s++)
                    {
                        string subName = Path.GetFileName(subs[s]);
                        if (string.Equals(subName, "System Profile", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(subName, "Guest Profile", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                        if (Directory.Exists(Path.Combine(subs[s], "Network")) ||
                            Directory.Exists(Path.Combine(subs[s], "Cache")) ||
                            Directory.Exists(Path.Combine(subs[s], "Code Cache")))
                        {
                            score += 5;
                            break;
                        }
                    }
                }
                catch
                {
                }

                if (score > bestScore || (score == bestScore && lastTouch > bestTime))
                {
                    bestScore = score;
                    bestTime = lastTouch;
                    best = dir;
                    sourceLabel = (i == 0) ? "系统默认路径" : "系统重定向路径";
                }
            }

            return best;
        }

        private static void ApplyPolicyPaths(BrowserSpec spec, string policyRegKey)
        {
            try
            {
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                RegistryKey[] roots = new RegistryKey[] { Registry.LocalMachine, Registry.CurrentUser };
                for (int i = 0; i < roots.Length; i++)
                {
                    using (RegistryKey k = roots[i].OpenSubKey(policyRegKey))
                    {
                        if (k != null)
                        {
                            object udd = k.GetValue("UserDataDir");
                            if (udd != null)
                            {
                                string resolved = udd.ToString().Replace("${local_app_data}", localAppData);
                                resolved = Environment.ExpandEnvironmentVariables(resolved);
                                if (Directory.Exists(resolved))
                                {
                                    spec.UserDataDir = resolved;
                                    spec.UserDataSource = "注册表策略路径";
                                }
                            }
                            object dcd = k.GetValue("DiskCacheDir");
                            if (dcd != null)
                            {
                                string resolvedCache = dcd.ToString().Replace("${local_app_data}", localAppData);
                                resolvedCache = Environment.ExpandEnvironmentVariables(resolvedCache);
                                if (Directory.Exists(resolvedCache))
                                {
                                    spec.CustomDiskCacheDir = resolvedCache;
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
            }
        }

        private static void DetectLiveProcessPaths(BrowserSpec spec)
        {
            try
            {
                string query = "SELECT ExecutablePath, CommandLine FROM Win32_Process WHERE Name = '" + spec.ProcessName + ".exe'";
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(query))
                using (ManagementObjectCollection results = searcher.Get())
                {
                    foreach (ManagementObject mo in results)
                    {
                        using (mo)
                        {
                            object exeObj = mo["ExecutablePath"];
                            if (exeObj != null)
                            {
                                string liveExe = exeObj.ToString();
                                if (!string.IsNullOrEmpty(liveExe) && File.Exists(liveExe))
                                {
                                    spec.ExePath = liveExe;
                                }
                            }

                            object cmdObj = mo["CommandLine"];
                            if (cmdObj != null)
                            {
                                string cmd = cmdObj.ToString();
                                bool isMainProc = cmd.IndexOf("--type=", StringComparison.OrdinalIgnoreCase) < 0;
                                string customUdd = ExtractCmdSwitch(cmd, "--user-data-dir");
                                if (!string.IsNullOrEmpty(customUdd) && Directory.Exists(customUdd))
                                {
                                    // 忽略本工具自己启动的临时测试目录
                                    if (customUdd.IndexOf("BrowserDoctor_", StringComparison.OrdinalIgnoreCase) < 0)
                                    {
                                        spec.UserDataDir = customUdd;
                                        spec.UserDataSource = "运行中进程自定义目录";
                                        if (isMainProc)
                                        {
                                            spec.MainProcessExplicitUserDataDir = customUdd;
                                        }
                                    }
                                }

                                string customCache = ExtractCmdSwitch(cmd, "--disk-cache-dir");
                                if (!string.IsNullOrEmpty(customCache) && Directory.Exists(customCache))
                                {
                                    spec.CustomDiskCacheDir = customCache;
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
            }
        }

        private static void DetectPortableUserDataFallback(BrowserSpec spec)
        {
            try
            {
                if (string.IsNullOrEmpty(spec.ExePath) || !File.Exists(spec.ExePath)) return;

                // 如果当前默认目录不存在，或者默认目录下没有有效 Cookies/Preferences，而程序旁边有绿色版 User Data 目录，则自动切换
                bool defaultHasActiveData = HasAnyProfileData(spec.UserDataDir);
                if (defaultHasActiveData) return;

                string exeDir = Path.GetDirectoryName(spec.ExePath);
                if (string.IsNullOrEmpty(exeDir)) return;

                List<string> portableCandidates = new List<string>();
                portableCandidates.Add(Path.Combine(exeDir, "User Data"));
                portableCandidates.Add(Path.Combine(exeDir, @"..\User Data"));
                portableCandidates.Add(Path.Combine(exeDir, @"..\..\User Data"));
                portableCandidates.Add(Path.Combine(exeDir, "Data"));

                for (int i = 0; i < portableCandidates.Count; i++)
                {
                    try
                    {
                        string full = Path.GetFullPath(portableCandidates[i]);
                        if (Directory.Exists(full) && HasAnyProfileData(full))
                        {
                            spec.UserDataDir = full;
                            spec.UserDataSource = "便携版/自定义安装目录";
                            return;
                        }
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }
        }

        private static bool HasAnyProfileData(string userDataDir)
        {
            if (string.IsNullOrEmpty(userDataDir) || !Directory.Exists(userDataDir)) return false;
            try
            {
                string defPref = Path.Combine(userDataDir, @"Default\Preferences");
                string defCookies = Path.Combine(userDataDir, @"Default\Network\Cookies");
                string localState = Path.Combine(userDataDir, "Local State");
                if (File.Exists(defPref) || File.Exists(defCookies)) return true;
                if (File.Exists(localState))
                {
                    string[] subs = Directory.GetDirectories(userDataDir);
                    for (int i = 0; i < subs.Length; i++)
                    {
                        if (File.Exists(Path.Combine(subs[i], "Preferences")))
                        {
                            return true;
                        }
                    }
                }
            }
            catch
            {
            }
            return false;
        }

        public static string ExtractCmdSwitch(string cmdLine, string switchPrefix)
        {
            if (string.IsNullOrEmpty(cmdLine)) return "";
            string key = switchPrefix + "=";
            int idx = cmdLine.IndexOf(key, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return "";

            int valStart = idx + key.Length;
            if (valStart >= cmdLine.Length) return "";

            // 兼容两种引号写法：
            // 1) "--user-data-dir=C:\path with spaces\User Data" （左引号在 -- 前面）
            // 2) --user-data-dir="C:\path with spaces\User Data" （左引号在 = 后面）
            if (idx > 0 && cmdLine[idx - 1] == '"')
            {
                int endOuterQuote = cmdLine.IndexOf('"', valStart);
                if (endOuterQuote > valStart)
                {
                    return cmdLine.Substring(valStart, endOuterQuote - valStart).Trim();
                }
            }

            if (cmdLine[valStart] == '"')
            {
                int endQuote = cmdLine.IndexOf('"', valStart + 1);
                if (endQuote > valStart)
                {
                    return cmdLine.Substring(valStart + 1, endQuote - valStart - 1).Trim();
                }
            }

            int endSpace = cmdLine.IndexOf(' ', valStart);
            if (endSpace < 0)
            {
                return cmdLine.Substring(valStart).Trim().Trim('"');
            }
            return cmdLine.Substring(valStart, endSpace - valStart).Trim().Trim('"');
        }

        private static string FindBrowserExe(string exeName, string[] candidates)
        {
            try
            {
                string regPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" + exeName;
                using (RegistryKey key = Registry.LocalMachine.OpenSubKey(regPath))
                {
                    if (key != null)
                    {
                        object val = key.GetValue(null);
                        if (val != null && File.Exists(val.ToString()))
                        {
                            return val.ToString();
                        }
                    }
                }
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(regPath))
                {
                    if (key != null)
                    {
                        object val = key.GetValue(null);
                        if (val != null && File.Exists(val.ToString()))
                        {
                            return val.ToString();
                        }
                    }
                }
            }
            catch
            {
            }

            for (int i = 0; i < candidates.Length; i++)
            {
                if (!string.IsNullOrEmpty(candidates[i]) && File.Exists(candidates[i]))
                {
                    return candidates[i];
                }
            }
            return "";
        }

        public class BrowserWindowInfo
        {
            public IntPtr Handle;
            public string Title;
            public bool IsIncognito;
            public bool IsWebApp;
        }

        public static List<BrowserWindowInfo> GetBrowserTopWindows(List<Process> browserProcs, BrowserKind kind)
        {
            List<BrowserWindowInfo> windows = new List<BrowserWindowInfo>();
            if (browserProcs == null || browserProcs.Count == 0) return windows;

            HashSet<uint> pids = new HashSet<uint>();
            for (int i = 0; i < browserProcs.Count; i++)
            {
                try { pids.Add((uint)browserProcs[i].Id); } catch { }
            }
            if (pids.Count == 0) return windows;

            NativeMethods.EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
            {
                try
                {
                    if (!NativeMethods.IsWindowVisible(hWnd)) return true;

                    uint pid;
                    NativeMethods.GetWindowThreadProcessId(hWnd, out pid);
                    if (!pids.Contains(pid)) return true;

                    // 排除 DWM 隐藏/虚拟桌面遮蔽的幽灵窗口
                    int cloaked = 0;
                    try
                    {
                        if (NativeMethods.DwmGetWindowAttribute(hWnd, NativeMethods.DWMWA_CLOAKED, out cloaked, 4) == 0 && cloaked != 0)
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }

                    // 排除气泡/附属子窗口与悬浮工具条窗口
                    if (NativeMethods.GetWindow(hWnd, NativeMethods.GW_OWNER) != IntPtr.Zero) return true;
                    int exStyle = NativeMethods.GetWindowLong(hWnd, NativeMethods.GWL_EXSTYLE);
                    if ((exStyle & NativeMethods.WS_EX_TOOLWINDOW) != 0) return true;

                    int textLen = NativeMethods.GetWindowTextLength(hWnd);
                    if (textLen <= 0) return true;

                    StringBuilder cls = new StringBuilder(64);
                    NativeMethods.GetClassName(hWnd, cls, cls.Capacity);
                    string clsName = cls.ToString();
                    if (!clsName.StartsWith("Chrome_WidgetWin_", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }

                    StringBuilder titleSb = new StringBuilder(textLen + 4);
                    NativeMethods.GetWindowText(hWnd, titleSb, titleSb.Capacity);
                    string title = titleSb.ToString().Trim();

                    // 区分标准浏览器窗口 vs 通过该浏览器安装的独立网页应用（PWA / --app，如 DeepSeek 桌面应用）
                    bool isStandardBrowserWin = false;
                    if (kind == BrowserKind.Chrome)
                    {
                        isStandardBrowserWin = title.EndsWith("Google Chrome", StringComparison.OrdinalIgnoreCase) ||
                                               title.IndexOf("- Google Chrome", StringComparison.OrdinalIgnoreCase) >= 0;
                    }
                    else
                    {
                        // 注意 Edge 标题中 Microsoft 与 Edge 之间可能带有零宽字符 \u200B，因此匹配末尾 Edge 或 InPrivate
                        isStandardBrowserWin = title.EndsWith("Edge", StringComparison.OrdinalIgnoreCase) ||
                                               title.IndexOf("InPrivate", StringComparison.OrdinalIgnoreCase) >= 0;
                    }

                    bool incog = false;
                    if (isStandardBrowserWin)
                    {
                        if (title.IndexOf("无痕", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            title.IndexOf("Incognito", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            title.IndexOf("InPrivate", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            incog = true;
                        }
                        else if (NativeMethods.IsWindowPreventPinning(hWnd))
                        {
                            incog = true;
                        }
                    }

                    BrowserWindowInfo info = new BrowserWindowInfo();
                    info.Handle = hWnd;
                    info.Title = title;
                    info.IsIncognito = incog;
                    info.IsWebApp = !isStandardBrowserWin;
                    windows.Add(info);
                }
                catch
                {
                }
                return true;
            }, IntPtr.Zero);

            return windows;
        }

        public static List<Process> GetStrictBrowserProcesses(string exactProcessName)
        {
            List<Process> result = new List<Process>();
            Process[] procs = Process.GetProcessesByName(exactProcessName);
            for (int i = 0; i < procs.Length; i++)
            {
                Process p = procs[i];
                try
                {
                    if (!string.Equals(p.ProcessName, exactProcessName, StringComparison.OrdinalIgnoreCase))
                    {
                        p.Dispose();
                        continue;
                    }
                    result.Add(p);
                }
                catch
                {
                    p.Dispose();
                }
            }
            return result;
        }

        public static void DisposeProcesses(List<Process> list)
        {
            if (list == null) return;
            for (int i = 0; i < list.Count; i++)
            {
                try { list[i].Dispose(); } catch { }
            }
        }

        private static bool IsExcludedRootDirName(string name)
        {
            string[] skip = new string[]
            {
                "System Profile", "Guest Profile", "Crashpad", "BrowserMetrics",
                "ShaderCache", "GrShaderCache", "GraphiteDawnCache", "GPUPersistentCache",
                "Safe Browsing", "Crowd Deny", "CertificateRevocation", "SSLErrorAssistant",
                "Subresource Filter", "OptimizationHints", "Component CRX Cache",
                "component_crx_cache", "extensions_crx_cache", "WidevineCdm",
                "FirstPartySetsPreloaded", "MEIPreload", "PKIMetadata", "PnaclTranslationCache",
                "RecoveryImproved", "SwReporter", "ThirdPartyModuleList64",
                "TrustTokenKeyCommitments", "ZxcvbnData"
            };
            for (int i = 0; i < skip.Length; i++)
            {
                if (string.Equals(name, skip[i], StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        public static DiagnosticReport RunDiagnostic(BrowserKind kind, string manualUserDataOverride)
        {
            BrowserSpec spec = GetBrowserSpec(kind);
            if (!string.IsNullOrEmpty(manualUserDataOverride) && Directory.Exists(manualUserDataOverride))
            {
                spec.UserDataDir = manualUserDataOverride;
                spec.UserDataSource = "手动指定目录";
            }

            DiagnosticReport report = new DiagnosticReport();
            report.Browser = spec;

            report.Categories[1] = new CategorySummary
            {
                Id = 1,
                Title = "① 网页普通缓存 (Cache / Media Cache)",
                PlainDesc = "作用：存网页图片、样式表等静态副本。\r\n坏了症状：排版错乱、旧内容不刷新。【清理影响：安全，不掉登录】",
                DefaultChecked = true
            };
            report.Categories[2] = new CategorySummary
            {
                Id = 2,
                Title = "② 脚本与离线缓存 (Code Cache / Service Worker)",
                PlainDesc = "作用：存网页按钮 JS 逻辑与加速脚本（小文件极多，最易卡死自带清理）。\r\n坏了症状：页面按钮加载不出来、点了没反应。【清理影响：安全，不掉登录】",
                DefaultChecked = true
            };
            report.Categories[3] = new CategorySummary
            {
                Id = 3,
                Title = "③ 显卡与界面渲染缓存 (GPUCache / ShaderCache)",
                PlainDesc = "作用：显卡绘制网页界面缓存（正常模式与无痕模式共用！）。\r\n坏了症状：局部空白、甚至连无痕模式也异常。【清理影响：安全，不掉登录】",
                DefaultChecked = true
            };
            report.Categories[4] = new CategorySummary
            {
                Id = 4,
                Title = "④ 登录通行证与策略 (Cookies / TransportSecurity)",
                PlainDesc = "作用：记录各网站已登录账号与 HTTPS 连接策略。\r\n坏了症状：反复提示需重新登录。【注意：清理会退出网站登录！前会自动备份】",
                DefaultChecked = false
            };

            // 1. 进程与全部顶层窗口检测（区分标准浏览器窗口 vs 网页应用 PWA 窗口）
            List<Process> procs = GetStrictBrowserProcesses(spec.ProcessName);
            try
            {
                report.TotalProcessCount = procs.Count;
                List<BrowserWindowInfo> wins = GetBrowserTopWindows(procs, kind);
                int browserWins = 0;
                int appWins = 0;
                int incogCount = 0;
                for (int i = 0; i < wins.Count; i++)
                {
                    if (wins[i].IsWebApp)
                    {
                        appWins++;
                    }
                    else
                    {
                        browserWins++;
                        if (wins[i].IsIncognito) incogCount++;
                    }
                }
                report.VisibleWindowCount = browserWins;
                report.WebAppWindowCount = appWins;
                report.IncognitoWindowCount = incogCount;
                report.BackgroundProcessCount = (wins.Count == 0) ? report.TotalProcessCount : Math.Max(0, report.TotalProcessCount - 1);
            }
            finally
            {
                DisposeProcesses(procs);
            }

            // 2. 磁盘空间检测
            try
            {
                string root = Path.GetPathRoot(spec.UserDataDir);
                if (!string.IsNullOrEmpty(root))
                {
                    DriveInfo di = new DriveInfo(root);
                    if (di.IsReady)
                    {
                        report.DriveName = di.Name;
                        report.DriveFreeGB = Math.Round(di.AvailableFreeSpace / (1024.0 * 1024.0 * 1024.0), 1);
                        report.DriveTotalGB = Math.Round(di.TotalSize / (1024.0 * 1024.0 * 1024.0), 1);
                    }
                }
            }
            catch
            {
            }

            // 3. 用户数据目录检测
            report.UserDataExists = Directory.Exists(spec.UserDataDir);
            if (!report.UserDataExists)
            {
                return report;
            }

            try
            {
                string localStatePath = Path.Combine(spec.UserDataDir, "Local State");
                if (File.Exists(localStatePath))
                {
                    string content = ReadTextShared(localStatePath);
                    int idx = content.IndexOf("\"background_mode\"", StringComparison.OrdinalIgnoreCase);
                    if (idx >= 0)
                    {
                        int subLen = Math.Min(200, content.Length - idx);
                        string snippet = content.Substring(idx, subLen);
                        if (snippet.IndexOf("\"enabled\":true", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            snippet.IndexOf("\"enabled\": true", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            report.BackgroundModeKnown = true;
                            report.BackgroundModeEnabled = true;
                        }
                        else if (snippet.IndexOf("\"enabled\":false", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                 snippet.IndexOf("\"enabled\": false", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            report.BackgroundModeKnown = true;
                            report.BackgroundModeEnabled = false;
                        }
                    }
                }
            }
            catch
            {
            }

            // 查找所有用户 Profile（包括 Default、Profile *、以及任何含 Preferences/Network/Cache 的自定义配置文件夹）
            List<string> profileDirs = new List<string>();
            HashSet<string> added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 如果用户把 --user-data-dir 直接指向了单个 Profile 目录本身（里面直接有 Cache / Network / Preferences）
            if (File.Exists(Path.Combine(spec.UserDataDir, "Preferences")) &&
                !Directory.Exists(Path.Combine(spec.UserDataDir, "Default")))
            {
                profileDirs.Add(spec.UserDataDir);
                added.Add(spec.UserDataDir);
            }

            string defaultDir = Path.Combine(spec.UserDataDir, "Default");
            if (Directory.Exists(defaultDir) && added.Add(defaultDir))
            {
                profileDirs.Add(defaultDir);
            }

            try
            {
                string[] subDirs = Directory.GetDirectories(spec.UserDataDir);
                for (int i = 0; i < subDirs.Length; i++)
                {
                    string sub = subDirs[i];
                    string name = Path.GetFileName(sub);
                    if (name.IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        report.LeftoverTempCount++;
                        continue;
                    }
                    if (IsExcludedRootDirName(name)) continue;

                    bool isProfile = File.Exists(Path.Combine(sub, "Preferences")) ||
                                     Directory.Exists(Path.Combine(sub, "Network")) ||
                                     Directory.Exists(Path.Combine(sub, @"Cache\Cache_Data"));

                    if (isProfile && added.Add(sub))
                    {
                        profileDirs.Add(sub);
                    }
                }
            }
            catch
            {
            }

            report.ProfileCount = profileDirs.Count;

            for (int pIdx = 0; pIdx < profileDirs.Count; pIdx++)
            {
                string pDir = profileDirs[pIdx];
                string pName = string.Equals(pDir, spec.UserDataDir, StringComparison.OrdinalIgnoreCase)
                    ? "(当前配置)"
                    : Path.GetFileName(pDir);
                report.ProfileNames.Add(pName);

                CountLeftoverInDir(pDir, ref report.LeftoverTempCount);

                // ① 网页普通缓存
                AddDirTargetIfExists(report, 1, Path.Combine(pDir, "Cache"), pName + @"\Cache");
                AddDirTargetIfExists(report, 1, Path.Combine(pDir, "Media Cache"), pName + @"\Media Cache");
                AddDirTargetIfExists(report, 1, Path.Combine(pDir, @"Network\Cache"), pName + @"\Network\Cache");

                // ② 脚本与离线服务缓存
                AddDirTargetIfExists(report, 2, Path.Combine(pDir, "Code Cache"), pName + @"\Code Cache");
                AddDirTargetIfExists(report, 2, Path.Combine(pDir, "Service Worker"), pName + @"\Service Worker");

                // ③ 显卡与界面渲染缓存（Profile 级）
                AddDirTargetIfExists(report, 3, Path.Combine(pDir, "GPUCache"), pName + @"\GPUCache");
                AddDirTargetIfExists(report, 3, Path.Combine(pDir, "DawnCache"), pName + @"\DawnCache");
                AddDirTargetIfExists(report, 3, Path.Combine(pDir, "DawnGraphiteCache"), pName + @"\DawnGraphiteCache");
                AddDirTargetIfExists(report, 3, Path.Combine(pDir, "DawnWebGPUCache"), pName + @"\DawnWebGPUCache");

                // ④ 登录通行证与安全策略（文件级）
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, @"Network\Cookies"), pName + @"\Network\Cookies");
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, @"Network\Cookies-journal"), pName + @"\Network\Cookies-journal");
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, @"Network\TransportSecurity"), pName + @"\Network\TransportSecurity");
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, "Cookies"), pName + @"\Cookies");
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, "Cookies-journal"), pName + @"\Cookies-journal");
                AddFileTargetIfExists(report, 4, Path.Combine(pDir, "TransportSecurity"), pName + @"\TransportSecurity");
            }

            // 如果配置了独立的外部 --disk-cache-dir
            if (!string.IsNullOrEmpty(spec.CustomDiskCacheDir) && Directory.Exists(spec.CustomDiskCacheDir))
            {
                AddDirTargetIfExists(report, 1, Path.Combine(spec.CustomDiskCacheDir, "Cache"), @"(自定义缓存盘)\Cache");
                AddDirTargetIfExists(report, 1, Path.Combine(spec.CustomDiskCacheDir, "Cache_Data"), @"(自定义缓存盘)\Cache_Data");
                AddDirTargetIfExists(report, 2, Path.Combine(spec.CustomDiskCacheDir, "Code Cache"), @"(自定义缓存盘)\Code Cache");
                AddDirTargetIfExists(report, 3, Path.Combine(spec.CustomDiskCacheDir, "GPUCache"), @"(自定义缓存盘)\GPUCache");
            }

            // ③ User Data 根级渲染缓存（正常模式与无痕模式共享）
            AddDirTargetIfExists(report, 3, Path.Combine(spec.UserDataDir, "ShaderCache"), @"(全局共享)\ShaderCache");
            AddDirTargetIfExists(report, 3, Path.Combine(spec.UserDataDir, "GrShaderCache"), @"(全局共享)\GrShaderCache");
            AddDirTargetIfExists(report, 3, Path.Combine(spec.UserDataDir, "GraphiteDawnCache"), @"(全局共享)\GraphiteDawnCache");
            AddDirTargetIfExists(report, 3, Path.Combine(spec.UserDataDir, "GPUPersistentCache"), @"(全局共享)\GPUPersistentCache");

            return report;
        }

        private static void CountLeftoverInDir(string dir, ref int counter)
        {
            try
            {
                string[] subs = Directory.GetDirectories(dir);
                for (int i = 0; i < subs.Length; i++)
                {
                    if (Path.GetFileName(subs[i]).IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        counter++;
                    }
                }
            }
            catch
            {
            }
        }

        private static string ReadTextShared(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (StreamReader sr = new StreamReader(fs, Encoding.UTF8))
            {
                return sr.ReadToEnd();
            }
        }

        private static void AddDirTargetIfExists(DiagnosticReport report, int catId, string fullPath, string display)
        {
            if (!Directory.Exists(fullPath)) return;

            long bytes = 0;
            int files = 0;
            ScanDirectorySafe(fullPath, ref bytes, ref files);

            CleanTarget t = new CleanTarget();
            t.CategoryId = catId;
            t.FullPath = fullPath;
            t.RelativeDisplay = display;
            t.IsFile = false;
            t.Bytes = bytes;
            t.FileCount = files;

            CategorySummary summary = report.Categories[catId];
            summary.Targets.Add(t);
            summary.TotalBytes += bytes;
            summary.TotalFiles += files;
        }

        private static void AddFileTargetIfExists(DiagnosticReport report, int catId, string fullPath, string display)
        {
            if (!File.Exists(fullPath)) return;

            long bytes = 0;
            try
            {
                FileInfo fi = new FileInfo(fullPath);
                bytes = fi.Length;
            }
            catch
            {
            }

            CleanTarget t = new CleanTarget();
            t.CategoryId = catId;
            t.FullPath = fullPath;
            t.RelativeDisplay = display;
            t.IsFile = true;
            t.Bytes = bytes;
            t.FileCount = 1;

            CategorySummary summary = report.Categories[catId];
            summary.Targets.Add(t);
            summary.TotalBytes += bytes;
            summary.TotalFiles += 1;
        }

        public static void ScanDirectorySafe(string rootPath, ref long totalBytes, ref int totalFiles)
        {
            Stack<string> dirs = new Stack<string>();
            dirs.Push(rootPath);

            while (dirs.Count > 0)
            {
                string current = dirs.Pop();
                string name = Path.GetFileName(current);
                if (!string.IsNullOrEmpty(name) && name.IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    continue;
                }

                try
                {
                    DirectoryInfo di = new DirectoryInfo(current);
                    FileInfo[] files = di.GetFiles();
                    for (int i = 0; i < files.Length; i++)
                    {
                        try
                        {
                            totalBytes += files[i].Length;
                            totalFiles++;
                        }
                        catch
                        {
                        }
                    }

                    DirectoryInfo[] subDirs = di.GetDirectories();
                    for (int i = 0; i < subDirs.Length; i++)
                    {
                        dirs.Push(subDirs[i].FullName);
                    }
                }
                catch
                {
                }
            }
        }

        public static string FormatBytes(long bytes)
        {
            if (bytes >= 1024L * 1024L * 1024L)
            {
                return string.Format("{0:0.00} GB", bytes / (1024.0 * 1024.0 * 1024.0));
            }
            if (bytes >= 1024L * 1024L)
            {
                return string.Format("{0:0.0} MB", bytes / (1024.0 * 1024.0));
            }
            if (bytes >= 1024L)
            {
                return string.Format("{0:0.0} KB", bytes / 1024.0);
            }
            return bytes.ToString() + " B";
        }

        public static bool CloseBrowserSafely(BrowserSpec spec, bool preserveMultiWindowSession, Action<string> log)
        {
            List<Process> initial = GetStrictBrowserProcesses(spec.ProcessName);
            if (initial.Count == 0)
            {
                DisposeProcesses(initial);
                log("✔ 检测到 " + spec.DisplayName + " 当前没有任何运行进程，无需关闭窗口。");
                return true;
            }

            List<BrowserWindowInfo> topWins = GetBrowserTopWindows(initial, spec.Kind);
            int totalTopWins = topWins.Count;

            if (totalTopWins >= 2 && preserveMultiWindowSession)
            {
                // 关键多窗口保护：逐个发 WM_CLOSE 会让浏览器以为前 N-1 个窗口被用户主动抛弃，只保留最后 1 个窗口。
                // 直接结束主协调进程可完整冻结当前 Sessions 文件中全部 N 个窗口和所有标签页，随后通过 --restore-last-session 一次性全量恢复！
                log(string.Format("🛡 检测到同时打开了 {0} 个窗口：正在执行“整组会话冻结退出”，防止逐个关窗冲掉前几个窗口的标签页记录...", totalTopWins));
                uint mainPid = 0;
                NativeMethods.GetWindowThreadProcessId(topWins[0].Handle, out mainPid);
                for (int i = 0; i < initial.Count; i++)
                {
                    try
                    {
                        if (mainPid != 0 && (uint)initial[i].Id == mainPid && !initial[i].HasExited)
                        {
                            initial[i].Kill();
                            initial[i].WaitForExit(3000);
                            break;
                        }
                    }
                    catch
                    {
                    }
                }
                DisposeProcesses(initial);
                Thread.Sleep(600);
            }
            else
            {
                int closedWindows = 0;
                try
                {
                    for (int i = 0; i < topWins.Count; i++)
                    {
                        try
                        {
                            if (NativeMethods.PostMessage(topWins[i].Handle, NativeMethods.WM_CLOSE, IntPtr.Zero, IntPtr.Zero))
                            {
                                closedWindows++;
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                finally
                {
                    DisposeProcesses(initial);
                }

                if (closedWindows > 0)
                {
                    log(string.Format("⏳ 已向 {0} 发送正常关闭窗口信号（保存标签页会话），等待退出...", spec.DisplayName));
                }
                else
                {
                    log(string.Format("⏳ {0} 无可见窗口，正在准备清理后台残留进程...", spec.DisplayName));
                }

                Stopwatch sw = Stopwatch.StartNew();
                while (sw.ElapsedMilliseconds < 4000)
                {
                    List<Process> check = GetStrictBrowserProcesses(spec.ProcessName);
                    int count = check.Count;
                    DisposeProcesses(check);
                    if (count == 0)
                    {
                        Thread.Sleep(300);
                        log("✔ " + spec.DisplayName + " 所有进程已正常退出，文件锁已释放。");
                        return true;
                    }
                    Thread.Sleep(250);
                }
            }

            List<Process> remaining = GetStrictBrowserProcesses(spec.ProcessName);
            if (remaining.Count > 0)
            {
                log(string.Format("⚠ 仍有 {0} 个后台残留进程占着文件锁，正在精确结束（仅限 {1}.exe）...", remaining.Count, spec.ProcessName));
                for (int i = 0; i < remaining.Count; i++)
                {
                    try
                    {
                        if (!remaining[i].HasExited)
                        {
                            remaining[i].Kill();
                            remaining[i].WaitForExit(2000);
                        }
                    }
                    catch
                    {
                    }
                }
                DisposeProcesses(remaining);
                Thread.Sleep(500);
            }

            List<Process> finalCheck = GetStrictBrowserProcesses(spec.ProcessName);
            int finalLeft = finalCheck.Count;
            DisposeProcesses(finalCheck);

            if (finalLeft == 0)
            {
                log("✔ 后台残留进程已全部清理，Windows 文件锁已彻底解除。");
                return true;
            }
            else
            {
                log(string.Format("❗ 警告：仍有 {0} 个进程无法结束（可能由其他账户或高权限启动），被占用文件会自动跳过。", finalLeft));
                return false;
            }
        }

        public static string BackupBrowserSessions(DiagnosticReport report, string backupRootDir, Action<string> log)
        {
            try
            {
                BrowserSpec spec = report.Browser;
                if (string.IsNullOrEmpty(spec.UserDataDir) || !Directory.Exists(spec.UserDataDir)) return "";

                string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string sessionBackupDir = Path.Combine(backupRootDir, spec.ProcessName + "_sessions_" + stamp);
                int copiedFiles = 0;

                string localState = Path.Combine(spec.UserDataDir, "Local State");
                if (File.Exists(localState))
                {
                    if (!Directory.Exists(sessionBackupDir)) Directory.CreateDirectory(sessionBackupDir);
                    File.Copy(localState, Path.Combine(sessionBackupDir, "Local State"), true);
                    copiedFiles++;
                }

                for (int i = 0; i < report.ProfileNames.Count; i++)
                {
                    string pName = report.ProfileNames[i];
                    string pDir = string.Equals(pName, "(当前配置)", StringComparison.OrdinalIgnoreCase)
                        ? spec.UserDataDir
                        : Path.Combine(spec.UserDataDir, pName);

                    string sessionsDir = Path.Combine(pDir, "Sessions");
                    if (Directory.Exists(sessionsDir))
                    {
                        string destSessionsDir = Path.Combine(sessionBackupDir, Path.Combine(pName.Replace(":", "_"), "Sessions"));
                        if (!Directory.Exists(destSessionsDir)) Directory.CreateDirectory(destSessionsDir);

                        string[] files = Directory.GetFiles(sessionsDir);
                        for (int f = 0; f < files.Length; f++)
                        {
                            try
                            {
                                string fn = Path.GetFileName(files[f]);
                                File.Copy(files[f], Path.Combine(destSessionsDir, fn), true);
                                copiedFiles++;
                            }
                            catch
                            {
                            }
                        }
                    }
                }

                if (copiedFiles > 0)
                {
                    log(string.Format("💾 [窗口会话保险] 已自动备份 {0} 个窗口/标签页会话文件至：{1}", copiedFiles, sessionBackupDir));
                    return sessionBackupDir;
                }
            }
            catch (Exception ex)
            {
                log("⚠ 备份窗口会话时出现提示：" + ex.Message);
            }
            return "";
        }

        public static bool LaunchRestoreSession(BrowserSpec spec, Action<string> log)
        {
            if (string.IsNullOrEmpty(spec.ExePath) || !File.Exists(spec.ExePath))
            {
                log("⚠ 未找到 " + spec.DisplayName + " 可执行文件，请手动从桌面打开浏览器。");
                return false;
            }

            try
            {
                StringBuilder args = new StringBuilder();
                if (!string.IsNullOrEmpty(spec.MainProcessExplicitUserDataDir))
                {
                    args.AppendFormat("--user-data-dir=\"{0}\" ", spec.MainProcessExplicitUserDataDir);
                }
                args.Append("--restore-last-session --hide-crash-restore-bubble");

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = spec.ExePath;
                psi.Arguments = args.ToString();
                psi.UseShellExecute = false;
                Process.Start(psi);

                log("🔄 [已自动恢复窗口] 已重新启动 " + spec.DisplayName + " 并恢复刚才打开的所有普通窗口和标签页！");
                return true;
            }
            catch (Exception ex)
            {
                log("❗ 启动浏览器恢复会话失败：" + ex.Message);
                return false;
            }
        }

        public static void FlushSystemDns(Action<string> log)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = "ipconfig.exe";
                psi.Arguments = "/flushdns";
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                psi.RedirectStandardOutput = true;
                using (Process p = Process.Start(psi))
                {
                    if (p != null)
                    {
                        p.WaitForExit(3000);
                    }
                }
                log("✔ [网络状态] 已刷新系统 DNS 解析缓存（ipconfig /flushdns）。");
            }
            catch (Exception ex)
            {
                log("⚠ 刷新 DNS 缓存未执行：" + ex.Message);
            }
        }

        public static void ForceDeleteDirectorySafe(string dirPath)
        {
            if (!Directory.Exists(dirPath)) return;

            Stack<string> stack = new Stack<string>();
            List<string> allDirs = new List<string>();
            stack.Push(dirPath);

            while (stack.Count > 0)
            {
                string curr = stack.Pop();
                allDirs.Add(curr);

                try
                {
                    string[] files = Directory.GetFiles(curr);
                    for (int i = 0; i < files.Length; i++)
                    {
                        try
                        {
                            FileAttributes attr = File.GetAttributes(files[i]);
                            if ((attr & FileAttributes.ReadOnly) == FileAttributes.ReadOnly)
                            {
                                File.SetAttributes(files[i], FileAttributes.Normal);
                            }
                            File.Delete(files[i]);
                        }
                        catch
                        {
                        }
                    }
                }
                catch
                {
                }

                try
                {
                    string[] subs = Directory.GetDirectories(curr);
                    for (int i = 0; i < subs.Length; i++)
                    {
                        stack.Push(subs[i]);
                    }
                }
                catch
                {
                }
            }

            for (int i = allDirs.Count - 1; i >= 0; i--)
            {
                try
                {
                    if (Directory.Exists(allDirs[i]))
                    {
                        Directory.Delete(allDirs[i], true);
                    }
                }
                catch
                {
                }
            }
        }

        public static List<string> FindLeftoverCleaningDirs(string userDataDir)
        {
            List<string> leftovers = new List<string>();
            if (!Directory.Exists(userDataDir)) return leftovers;

            try
            {
                string[] top = Directory.GetDirectories(userDataDir);
                for (int i = 0; i < top.Length; i++)
                {
                    string name = Path.GetFileName(top[i]);
                    if (name.IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        leftovers.Add(top[i]);
                    }
                    else if (!IsExcludedRootDirName(name))
                    {
                        try
                        {
                            string[] subs = Directory.GetDirectories(top[i]);
                            for (int j = 0; j < subs.Length; j++)
                            {
                                if (Path.GetFileName(subs[j]).IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    leftovers.Add(subs[j]);
                                }
                            }
                            string netDir = Path.Combine(top[i], "Network");
                            if (Directory.Exists(netDir))
                            {
                                string[] netSubs = Directory.GetDirectories(netDir);
                                for (int k = 0; k < netSubs.Length; k++)
                                {
                                    if (Path.GetFileName(netSubs[k]).IndexOf("._cleaning_", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        leftovers.Add(netSubs[k]);
                                    }
                                }
                            }
                        }
                        catch
                        {
                        }
                    }
                }
            }
            catch
            {
            }

            return leftovers;
        }
    }

    public class MainForm : Form
    {
        private float dpiScale = 1.0f;

        private RadioButton rbChrome;
        private RadioButton rbEdge;
        private Button btnPickDir;
        private Button btnDiagnose;

        private Label lblProcStatus;
        private Label lblDiskStatus;
        private Label lblCacheStatus;
        private TextBox txtDiagnosisAdvice;

        private SplitContainer mainSplit;

        private CheckBox[] chkCategories;
        private Label[] lblCatStats;
        private Label[] lblCatDesc;

        private CheckBox chkAutoRestore;
        private Button btnClean;
        private Button btnRestoreSession;
        private Button btnOpenBackup;

        private TextBox txtTestUrl;
        private Button btnTestPure;
        private Button btnTestNoQuic;

        private TextBox txtLog;

        private DiagnosticReport currentReport;
        private string manualChromeDir = "";
        private string manualEdgeDir = "";
        private bool isBusy;
        private int activeBgDeleteTasks;
        private List<string> sessionTempTestDirs;
        private string appBaseDir;
        private string backupRootDir;

        public MainForm()
        {
            sessionTempTestDirs = new List<string>();
            appBaseDir = AppDomain.CurrentDomain.BaseDirectory;
            backupRootDir = Path.Combine(appBaseDir, "backups");
            chkCategories = new CheckBox[5];
            lblCatStats = new Label[5];
            lblCatDesc = new Label[5];

            DetectDpiScale();
            InitializeUi();
        }

        private void DetectDpiScale()
        {
            try
            {
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    dpiScale = g.DpiX / 96.0f;
                    if (dpiScale < 1.0f) dpiScale = 1.0f;
                }
            }
            catch
            {
                dpiScale = 1.0f;
            }
        }

        private int S(int logicalPx)
        {
            return (int)Math.Round(logicalPx * dpiScale);
        }

        private void InitializeUi()
        {
            this.Text = "留窗清 TabSafe Cleaner —— 浏览器缓存诊断与无损透明清理工具（保登录 / 自动恢复全部窗口）";
            try
            {
                Icon exeIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (exeIcon != null)
                {
                    this.Icon = exeIcon;
                }
            }
            catch
            {
            }
            this.Font = new Font("Microsoft YaHei UI", 9.0F, FontStyle.Regular);
            this.AutoScaleMode = AutoScaleMode.None;

            Rectangle workArea = Screen.PrimaryScreen.WorkingArea;
            int initW = Math.Min(S(1120), workArea.Width - S(30));
            int initH = Math.Min(S(780), workArea.Height - S(30));
            int minW = Math.Min(S(820), workArea.Width - S(40));
            int minH = Math.Min(S(600), workArea.Height - S(40));

            this.Size = new Size(initW, initH);
            this.MinimumSize = new Size(minW, minH);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(245, 247, 250);

            // 根布局：全部采用百分比与 DPI 缩放高度，绝不使用 AutoSize 撑破横向宽度
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.AutoSize = false;
            root.Padding = new Padding(S(10));
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(76)));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(156)));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            // ==================== 1. 顶部栏 ====================
            Panel topCard = CreateCardPanel();
            topCard.Padding = new Padding(S(10), S(6), S(10), S(6));
            topCard.Margin = new Padding(0, 0, 0, S(8));

            TableLayoutPanel topGrid = new TableLayoutPanel();
            topGrid.Dock = DockStyle.Fill;
            topGrid.AutoSize = false;
            topGrid.ColumnCount = 3;
            topGrid.RowCount = 2;
            topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(130)));
            topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(140)));
            topGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(32)));
            topGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            FlowLayoutPanel browserFlow = new FlowLayoutPanel();
            browserFlow.Dock = DockStyle.Fill;
            browserFlow.AutoSize = false;
            browserFlow.FlowDirection = FlowDirection.LeftToRight;
            browserFlow.WrapContents = false;
            browserFlow.Margin = new Padding(0);

            Label lblPick = new Label();
            lblPick.Text = "选择要检查的浏览器：";
            lblPick.Font = new Font(this.Font, FontStyle.Bold);
            lblPick.AutoSize = true;
            lblPick.Margin = new Padding(0, S(6), S(8), 0);

            rbChrome = new RadioButton();
            rbChrome.Text = "Google Chrome";
            rbChrome.Font = new Font(this.Font, FontStyle.Bold);
            rbChrome.AutoSize = true;
            rbChrome.Checked = true;
            rbChrome.Margin = new Padding(0, S(4), S(16), 0);
            rbChrome.CheckedChanged += OnBrowserRadioChanged;

            rbEdge = new RadioButton();
            rbEdge.Text = "Microsoft Edge";
            rbEdge.Font = new Font(this.Font, FontStyle.Bold);
            rbEdge.AutoSize = true;
            rbEdge.Margin = new Padding(0, S(4), S(8), 0);
            rbEdge.CheckedChanged += OnBrowserRadioChanged;

            browserFlow.Controls.Add(lblPick);
            browserFlow.Controls.Add(rbChrome);
            browserFlow.Controls.Add(rbEdge);

            btnPickDir = new Button();
            btnPickDir.Text = "手动选数据目录";
            btnPickDir.Dock = DockStyle.Fill;
            btnPickDir.Margin = new Padding(0, 0, S(8), 0);
            btnPickDir.Cursor = Cursors.Hand;
            btnPickDir.Click += OnPickDirClick;

            btnDiagnose = new Button();
            btnDiagnose.Text = "第一步：重新诊断";
            btnDiagnose.Font = new Font(this.Font, FontStyle.Bold);
            btnDiagnose.Dock = DockStyle.Fill;
            btnDiagnose.Margin = new Padding(0);
            btnDiagnose.BackColor = Color.FromArgb(37, 99, 235);
            btnDiagnose.ForeColor = Color.White;
            btnDiagnose.FlatStyle = FlatStyle.Flat;
            btnDiagnose.FlatAppearance.BorderSize = 0;
            btnDiagnose.Cursor = Cursors.Hand;
            btnDiagnose.Click += OnDiagnoseClick;

            Label lblSafety = new Label();
            lblSafety.Text = "安全承诺：仅精确匹配所选浏览器进程（chrome.exe 或 msedge.exe），绝不关闭其他软件或另一个浏览器；绝不触碰书签、密码与历史记录。";
            lblSafety.ForeColor = Color.FromArgb(75, 85, 99);
            lblSafety.AutoSize = false;
            lblSafety.Dock = DockStyle.Fill;
            lblSafety.TextAlign = ContentAlignment.MiddleLeft;
            lblSafety.AutoEllipsis = true;
            lblSafety.Margin = new Padding(0, S(2), 0, 0);

            topGrid.Controls.Add(browserFlow, 0, 0);
            topGrid.Controls.Add(btnPickDir, 1, 0);
            topGrid.Controls.Add(btnDiagnose, 2, 0);
            topGrid.Controls.Add(lblSafety, 0, 1);
            topGrid.SetColumnSpan(lblSafety, 3);
            topCard.Controls.Add(topGrid);
            root.Controls.Add(topCard, 0, 0);

            // ==================== 2. 诊断结果卡片 ====================
            Panel diagCard = CreateCardPanel();
            diagCard.Padding = new Padding(S(10), S(8), S(10), S(8));
            diagCard.Margin = new Padding(0, 0, 0, S(8));

            TableLayoutPanel diagGrid = new TableLayoutPanel();
            diagGrid.Dock = DockStyle.Fill;
            diagGrid.AutoSize = false;
            diagGrid.ColumnCount = 3;
            diagGrid.RowCount = 3;
            diagGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35F));
            diagGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 31F));
            diagGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34F));
            diagGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(22)));
            diagGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(28)));
            diagGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblDiagHeader = new Label();
            lblDiagHeader.Text = "【诊断结果】帮你判断为什么打不开、该清理哪一项：";
            lblDiagHeader.Font = new Font(this.Font, FontStyle.Bold);
            lblDiagHeader.AutoSize = false;
            lblDiagHeader.Dock = DockStyle.Fill;
            lblDiagHeader.Margin = new Padding(0);
            diagGrid.Controls.Add(lblDiagHeader, 0, 0);
            diagGrid.SetColumnSpan(lblDiagHeader, 3);

            lblProcStatus = CreateStatusBadge("进程与文件锁：正在检测...", true);
            lblDiskStatus = CreateStatusBadge("数据盘空间：正在检测...", true);
            lblCacheStatus = CreateStatusBadge("安全可清缓存：正在检测...", false);

            diagGrid.Controls.Add(lblProcStatus, 0, 1);
            diagGrid.Controls.Add(lblDiskStatus, 1, 1);
            diagGrid.Controls.Add(lblCacheStatus, 2, 1);

            txtDiagnosisAdvice = new TextBox();
            txtDiagnosisAdvice.Multiline = true;
            txtDiagnosisAdvice.ReadOnly = true;
            txtDiagnosisAdvice.ScrollBars = ScrollBars.Vertical;
            txtDiagnosisAdvice.WordWrap = true;
            txtDiagnosisAdvice.BackColor = Color.FromArgb(254, 252, 232);
            txtDiagnosisAdvice.ForeColor = Color.FromArgb(31, 41, 55);
            txtDiagnosisAdvice.BorderStyle = BorderStyle.FixedSingle;
            txtDiagnosisAdvice.Dock = DockStyle.Fill;
            txtDiagnosisAdvice.Margin = new Padding(0, S(6), 0, 0);

            diagGrid.Controls.Add(txtDiagnosisAdvice, 0, 2);
            diagGrid.SetColumnSpan(txtDiagnosisAdvice, 3);
            diagCard.Controls.Add(diagGrid);
            root.Controls.Add(diagCard, 0, 1);

            // ==================== 3. 下半部分：自适应可拖拽左右分栏 ====================
            mainSplit = new SplitContainer();
            mainSplit.Dock = DockStyle.Fill;
            mainSplit.Orientation = Orientation.Vertical;
            mainSplit.SplitterWidth = S(8);
            mainSplit.FixedPanel = FixedPanel.None; // 窗口缩放时左右两侧按比例同步缩放！
            mainSplit.Margin = new Padding(0);
            root.Controls.Add(mainSplit, 0, 2);

            // ---------- 左栏：4 项清理勾选 ----------
            Panel leftCard = CreateCardPanel();
            leftCard.Padding = new Padding(S(10), S(8), S(10), S(8));
            leftCard.Margin = new Padding(0);

            TableLayoutPanel leftLayout = new TableLayoutPanel();
            leftLayout.Dock = DockStyle.Fill;
            leftLayout.AutoSize = false;
            leftLayout.ColumnCount = 1;
            leftLayout.RowCount = 7;
            leftLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, S(24)));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 25F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 25F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 25F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 25F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, S(26)));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, S(44)));

            Label lblLeftTitle = new Label();
            lblLeftTitle.Text = "【第二步：勾选要清理的内容】（每项作用与后果如下）";
            lblLeftTitle.Font = new Font(this.Font, FontStyle.Bold);
            lblLeftTitle.AutoSize = false;
            lblLeftTitle.Dock = DockStyle.Fill;
            lblLeftTitle.AutoEllipsis = true;
            lblLeftTitle.Margin = new Padding(0);
            leftLayout.Controls.Add(lblLeftTitle, 0, 0);

            for (int id = 1; id <= 4; id++)
            {
                Panel itemBox = BuildCategoryItemPanel(id);
                leftLayout.Controls.Add(itemBox, 0, id);
            }

            chkAutoRestore = new CheckBox();
            chkAutoRestore.Text = "🛡 窗口防丢保险：清理前备份会话，清理完立即原样恢复所有普通窗口和页面";
            chkAutoRestore.Font = new Font(this.Font, FontStyle.Bold);
            chkAutoRestore.ForeColor = Color.FromArgb(21, 128, 61);
            chkAutoRestore.Checked = true;
            chkAutoRestore.AutoSize = false;
            chkAutoRestore.Dock = DockStyle.Fill;
            chkAutoRestore.AutoEllipsis = true;
            chkAutoRestore.Margin = new Padding(S(2), S(2), 0, 0);
            leftLayout.Controls.Add(chkAutoRestore, 0, 5);

            TableLayoutPanel cleanActionRow = new TableLayoutPanel();
            cleanActionRow.Dock = DockStyle.Fill;
            cleanActionRow.AutoSize = false;
            cleanActionRow.ColumnCount = 3;
            cleanActionRow.RowCount = 1;
            cleanActionRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            cleanActionRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(108)));
            cleanActionRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(104)));
            cleanActionRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            cleanActionRow.Margin = new Padding(0, S(4), 0, 0);

            btnClean = new Button();
            btnClean.Text = "按勾选项开始安全清理";
            btnClean.Font = new Font(this.Font.FontFamily, 9.5F, FontStyle.Bold);
            btnClean.Dock = DockStyle.Fill;
            btnClean.Margin = new Padding(0, 0, S(6), 0);
            btnClean.BackColor = Color.FromArgb(22, 163, 74);
            btnClean.ForeColor = Color.White;
            btnClean.FlatStyle = FlatStyle.Flat;
            btnClean.FlatAppearance.BorderSize = 0;
            btnClean.Cursor = Cursors.Hand;
            btnClean.Click += OnCleanClick;

            btnRestoreSession = new Button();
            btnRestoreSession.Text = "恢复上次窗口";
            btnRestoreSession.Dock = DockStyle.Fill;
            btnRestoreSession.Margin = new Padding(0, 0, S(6), 0);
            btnRestoreSession.Cursor = Cursors.Hand;
            btnRestoreSession.Click += OnRestoreSessionClick;

            btnOpenBackup = new Button();
            btnOpenBackup.Text = "打开备份目录";
            btnOpenBackup.Dock = DockStyle.Fill;
            btnOpenBackup.Margin = new Padding(0);
            btnOpenBackup.Cursor = Cursors.Hand;
            btnOpenBackup.Click += OnOpenBackupClick;

            cleanActionRow.Controls.Add(btnClean, 0, 0);
            cleanActionRow.Controls.Add(btnRestoreSession, 1, 0);
            cleanActionRow.Controls.Add(btnOpenBackup, 2, 0);
            leftLayout.Controls.Add(cleanActionRow, 0, 6);

            leftCard.Controls.Add(leftLayout);
            mainSplit.Panel1.Controls.Add(leftCard);

            // ---------- 右栏：活体测试（严格 50%:50% 不溢出） + 透明日志 ----------
            TableLayoutPanel rightSplit = new TableLayoutPanel();
            rightSplit.Dock = DockStyle.Fill;
            rightSplit.AutoSize = false;
            rightSplit.Margin = new Padding(0);
            rightSplit.ColumnCount = 1;
            rightSplit.RowCount = 2;
            rightSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            rightSplit.RowStyles.Add(new RowStyle(SizeType.Absolute, S(148)));
            rightSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            mainSplit.Panel2.Controls.Add(rightSplit);

            Panel labCard = CreateCardPanel();
            labCard.Padding = new Padding(S(10), S(8), S(10), S(8));
            labCard.Margin = new Padding(0, 0, 0, S(8));

            TableLayoutPanel labGrid = new TableLayoutPanel();
            labGrid.Dock = DockStyle.Fill;
            labGrid.AutoSize = false;
            labGrid.ColumnCount = 2;
            labGrid.RowCount = 4;
            labGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            labGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            labGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(22)));
            labGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(34)));
            labGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(30)));
            labGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblLabTitle = new Label();
            lblLabTitle.Text = "【辅助排查】连无痕模式也打不开？10 秒对照实验：";
            lblLabTitle.Font = new Font(this.Font, FontStyle.Bold);
            lblLabTitle.AutoSize = false;
            lblLabTitle.Dock = DockStyle.Fill;
            lblLabTitle.AutoEllipsis = true;
            lblLabTitle.Margin = new Padding(0);
            labGrid.Controls.Add(lblLabTitle, 0, 0);
            labGrid.SetColumnSpan(lblLabTitle, 2);

            Label lblLabHint = new Label();
            lblLabHint.Text = "粘贴打不开的网址（不关现有窗口、不改原有数据，独立沙盒启动）：";
            lblLabHint.ForeColor = Color.FromArgb(75, 85, 99);
            lblLabHint.AutoSize = false;
            lblLabHint.Dock = DockStyle.Fill;
            lblLabHint.Margin = new Padding(0);
            labGrid.Controls.Add(lblLabHint, 0, 1);
            labGrid.SetColumnSpan(lblLabHint, 2);

            txtTestUrl = new TextBox();
            txtTestUrl.Text = "https://";
            txtTestUrl.Dock = DockStyle.Fill;
            txtTestUrl.Margin = new Padding(0, S(2), 0, S(4));
            labGrid.Controls.Add(txtTestUrl, 0, 2);
            labGrid.SetColumnSpan(txtTestUrl, 2);

            btnTestPure = new Button();
            btnTestPure.Text = "测试A：纯净无插件打开";
            btnTestPure.Dock = DockStyle.Fill;
            btnTestPure.Margin = new Padding(0, 0, S(4), 0);
            btnTestPure.Cursor = Cursors.Hand;
            btnTestPure.Click += OnTestPureClick;

            btnTestNoQuic = new Button();
            btnTestNoQuic.Text = "测试B：禁 QUIC 协议打开";
            btnTestNoQuic.Dock = DockStyle.Fill;
            btnTestNoQuic.Margin = new Padding(S(4), 0, 0, 0);
            btnTestNoQuic.Cursor = Cursors.Hand;
            btnTestNoQuic.Click += OnTestNoQuicClick;

            labGrid.Controls.Add(btnTestPure, 0, 3);
            labGrid.Controls.Add(btnTestNoQuic, 1, 3);
            labCard.Controls.Add(labGrid);
            rightSplit.Controls.Add(labCard, 0, 0);

            // 右下：全程透明日志
            Panel logCard = CreateCardPanel();
            logCard.Padding = new Padding(S(10), S(8), S(10), S(8));
            logCard.Margin = new Padding(0);

            TableLayoutPanel logGrid = new TableLayoutPanel();
            logGrid.Dock = DockStyle.Fill;
            logGrid.AutoSize = false;
            logGrid.ColumnCount = 1;
            logGrid.RowCount = 2;
            logGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            logGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(24)));
            logGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblLogTitle = new Label();
            lblLogTitle.Text = "【全程透明记录】诊断明细、数据目录与清理路径（可拖拽中间分隔条调整宽度）：";
            lblLogTitle.Font = new Font(this.Font, FontStyle.Bold);
            lblLogTitle.AutoSize = false;
            lblLogTitle.Dock = DockStyle.Fill;
            lblLogTitle.AutoEllipsis = true;
            lblLogTitle.Margin = new Padding(0);
            logGrid.Controls.Add(lblLogTitle, 0, 0);

            txtLog = new TextBox();
            txtLog.Multiline = true;
            txtLog.ReadOnly = true;
            txtLog.WordWrap = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            txtLog.Dock = DockStyle.Fill;
            txtLog.BackColor = Color.FromArgb(17, 24, 39);
            txtLog.ForeColor = Color.FromArgb(229, 231, 235);
            txtLog.Font = new Font("Consolas", 9.0F, FontStyle.Regular);
            txtLog.BorderStyle = BorderStyle.FixedSingle;
            txtLog.Margin = new Padding(0, S(4), 0, 0);
            logGrid.Controls.Add(txtLog, 0, 1);

            logCard.Controls.Add(logGrid);
            rightSplit.Controls.Add(logCard, 0, 1);

            this.Load += OnFormLoad;
            this.Shown += OnFormShown;
            this.FormClosing += OnMainFormClosing;
        }

        private void OnFormLoad(object sender, EventArgs e)
        {
            try
            {
                mainSplit.Panel1MinSize = S(320);
                mainSplit.Panel2MinSize = S(300);
                int targetSplit = (int)(mainSplit.Width * 0.52);
                if (targetSplit >= mainSplit.Panel1MinSize && targetSplit <= mainSplit.Width - mainSplit.Panel2MinSize)
                {
                    mainSplit.SplitterDistance = targetSplit;
                }
            }
            catch
            {
            }
        }

        private Panel CreateCardPanel()
        {
            Panel p = new Panel();
            p.BackColor = Color.White;
            p.BorderStyle = BorderStyle.FixedSingle;
            p.AutoSize = false;
            p.Dock = DockStyle.Fill;
            return p;
        }

        private Label CreateStatusBadge(string text, bool rightGap)
        {
            Label lbl = new Label();
            lbl.Text = text;
            lbl.AutoSize = false;
            lbl.Dock = DockStyle.Fill;
            lbl.AutoEllipsis = true;
            lbl.TextAlign = ContentAlignment.MiddleLeft;
            lbl.Padding = new Padding(S(6), 0, S(6), 0);
            lbl.Margin = new Padding(0, 0, rightGap ? S(6) : 0, 0);
            lbl.BackColor = Color.FromArgb(243, 244, 246);
            lbl.ForeColor = Color.FromArgb(31, 41, 55);
            return lbl;
        }

        private Panel BuildCategoryItemPanel(int id)
        {
            Panel box = new Panel();
            box.Dock = DockStyle.Fill;
            box.AutoSize = false;
            box.Margin = new Padding(0, S(2), 0, S(2));
            box.Padding = new Padding(S(8), S(4), S(8), S(4));
            box.BackColor = (id == 4) ? Color.FromArgb(254, 242, 242) : Color.FromArgb(248, 250, 252);
            box.BorderStyle = BorderStyle.FixedSingle;

            TableLayoutPanel grid = new TableLayoutPanel();
            grid.Dock = DockStyle.Fill;
            grid.AutoSize = false;
            grid.ColumnCount = 2;
            grid.RowCount = 2;
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, S(24)));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            CheckBox chk = new CheckBox();
            chk.Text = "加载中...";
            chk.Font = new Font(this.Font, FontStyle.Bold);
            chk.AutoSize = false;
            chk.Dock = DockStyle.Fill;
            chk.AutoEllipsis = true;
            chk.Checked = (id != 4);
            chk.Margin = new Padding(0);
            if (id == 4)
            {
                chk.ForeColor = Color.FromArgb(185, 28, 28);
            }

            Label stat = new Label();
            stat.Text = "待扫描";
            stat.Font = new Font(this.Font, FontStyle.Bold);
            stat.ForeColor = Color.FromArgb(37, 99, 235);
            stat.AutoSize = true;
            stat.Anchor = AnchorStyles.Right;
            stat.TextAlign = ContentAlignment.MiddleRight;
            stat.Margin = new Padding(S(6), 0, 0, 0);

            Label desc = new Label();
            desc.Text = "";
            desc.AutoSize = false;
            desc.Dock = DockStyle.Fill;
            desc.ForeColor = Color.FromArgb(55, 65, 81);
            desc.Margin = new Padding(S(18), S(2), 0, 0);

            chkCategories[id] = chk;
            lblCatStats[id] = stat;
            lblCatDesc[id] = desc;

            grid.Controls.Add(chk, 0, 0);
            grid.Controls.Add(stat, 1, 0);
            grid.Controls.Add(desc, 0, 1);
            grid.SetColumnSpan(desc, 2);

            box.Controls.Add(grid);
            return box;
        }

        private BrowserKind GetSelectedBrowserKind()
        {
            return rbEdge.Checked ? BrowserKind.Edge : BrowserKind.Chrome;
        }

        private string GetCurrentManualOverride()
        {
            return (GetSelectedBrowserKind() == BrowserKind.Edge) ? manualEdgeDir : manualChromeDir;
        }

        private void AppendLog(string line)
        {
            if (this.IsDisposed) return;
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<string>(AppendLog), line);
                return;
            }
            string time = DateTime.Now.ToString("HH:mm:ss");
            txtLog.AppendText("[" + time + "] " + line + "\r\n");
        }

        private void SetBusy(bool busy)
        {
            isBusy = busy;
            rbChrome.Enabled = !busy;
            rbEdge.Enabled = !busy;
            btnPickDir.Enabled = !busy;
            btnDiagnose.Enabled = !busy;
            btnClean.Enabled = !busy;
            btnRestoreSession.Enabled = !busy;
            chkAutoRestore.Enabled = !busy;
            btnTestPure.Enabled = !busy;
            btnTestNoQuic.Enabled = !busy;
        }

        private async void OnFormShown(object sender, EventArgs e)
        {
            AppendLog("欢迎使用！工具正在为你做首次无损体检（不会关闭任何窗口、不会修改任何文件）...");
            await ExecuteDiagnosticAsync(true);
        }

        private async void OnBrowserRadioChanged(object sender, EventArgs e)
        {
            RadioButton rb = sender as RadioButton;
            if (rb == null || !rb.Checked || isBusy) return;
            await ExecuteDiagnosticAsync(true);
        }

        private async void OnDiagnoseClick(object sender, EventArgs e)
        {
            if (isBusy) return;
            await ExecuteDiagnosticAsync(false);
        }

        private async void OnPickDirClick(object sender, EventArgs e)
        {
            if (isBusy) return;
            BrowserKind kind = GetSelectedBrowserKind();
            string name = (kind == BrowserKind.Edge) ? "Microsoft Edge" : "Google Chrome";

            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                fbd.Description = "如果你的 " + name + " 把用户数据改到了自定义盘（如 D 盘），请选择它的 User Data 目录（可在浏览器地址栏输入 chrome://version 查看“个人资料路径”的上一级目录）：";
                if (currentReport != null && Directory.Exists(currentReport.Browser.UserDataDir))
                {
                    fbd.SelectedPath = currentReport.Browser.UserDataDir;
                }
                if (fbd.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(fbd.SelectedPath))
                {
                    if (kind == BrowserKind.Edge)
                    {
                        manualEdgeDir = fbd.SelectedPath;
                        BrowserCore.SaveRememberedPath("edge_userdata", fbd.SelectedPath);
                    }
                    else
                    {
                        manualChromeDir = fbd.SelectedPath;
                        BrowserCore.SaveRememberedPath("chrome_userdata", fbd.SelectedPath);
                    }

                    AppendLog("📂 已手动切换 " + name + " 数据目录为：" + fbd.SelectedPath);
                    await ExecuteDiagnosticAsync(true);
                }
            }
        }

        private async Task ExecuteDiagnosticAsync(bool resetDefaultChecks)
        {
            SetBusy(true);
            BrowserKind kind = GetSelectedBrowserKind();
            string manualDir = GetCurrentManualOverride();
            txtDiagnosisAdvice.Text = "正在自动定位浏览器真实数据目录并扫描缓存，请稍候...";

            try
            {
                DiagnosticReport report = await Task.Run(delegate()
                {
                    return BrowserCore.RunDiagnostic(kind, manualDir);
                });

                currentReport = report;
                RenderReportToUi(report, resetDefaultChecks);
            }
            catch (Exception ex)
            {
                AppendLog("❗ 诊断过程发生异常：" + ex.Message);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void RenderReportToUi(DiagnosticReport r, bool resetChecks)
        {
            for (int id = 1; id <= 4; id++)
            {
                CategorySummary cat = r.Categories[id];
                chkCategories[id].Text = cat.Title;
                lblCatDesc[id].Text = cat.PlainDesc;
                lblCatStats[id].Text = string.Format("{0} ({1}文件)", BrowserCore.FormatBytes(cat.TotalBytes), cat.TotalFiles);
                if (resetChecks)
                {
                    chkCategories[id].Checked = cat.DefaultChecked;
                }
            }

            if (r.TotalProcessCount == 0)
            {
                lblProcStatus.Text = "进程锁：已完全退出（0 个进程）";
                lblProcStatus.BackColor = Color.FromArgb(220, 252, 231);
                lblProcStatus.ForeColor = Color.FromArgb(22, 101, 52);
            }
            else if (r.VisibleWindowCount == 0 && r.WebAppWindowCount == 0)
            {
                lblProcStatus.Text = string.Format("进程锁：无窗口，后台残留 {0} 进程！", r.BackgroundProcessCount);
                lblProcStatus.BackColor = Color.FromArgb(254, 226, 226);
                lblProcStatus.ForeColor = Color.FromArgb(153, 27, 27);
            }
            else
            {
                if (r.WebAppWindowCount > 0)
                {
                    lblProcStatus.Text = string.Format("状态：{0} 浏览器窗口 + {1} 网页应用（{2}进程）",
                        r.VisibleWindowCount, r.WebAppWindowCount, r.TotalProcessCount);
                }
                else if (r.IncognitoWindowCount > 0)
                {
                    lblProcStatus.Text = string.Format("状态：打开 {0} 窗口（含 {1} 无痕，共 {2} 进程）",
                        r.VisibleWindowCount, r.IncognitoWindowCount, r.TotalProcessCount);
                }
                else
                {
                    lblProcStatus.Text = string.Format("进程状态：打开 {0} 个浏览器窗口（{1}进程）",
                        r.VisibleWindowCount, r.TotalProcessCount);
                }
                lblProcStatus.BackColor = Color.FromArgb(219, 234, 254);
                lblProcStatus.ForeColor = Color.FromArgb(30, 64, 175);
            }

            if (!string.IsNullOrEmpty(r.DriveName))
            {
                if (r.DriveFreeGB < 5.0)
                {
                    lblDiskStatus.Text = string.Format("磁盘报警：{0} 仅剩 {1} GB！", r.DriveName, r.DriveFreeGB);
                    lblDiskStatus.BackColor = Color.FromArgb(254, 226, 226);
                    lblDiskStatus.ForeColor = Color.FromArgb(153, 27, 27);
                }
                else if (r.DriveFreeGB < 15.0)
                {
                    lblDiskStatus.Text = string.Format("磁盘偏紧：{0} 剩余 {1} GB", r.DriveName, r.DriveFreeGB);
                    lblDiskStatus.BackColor = Color.FromArgb(254, 243, 199);
                    lblDiskStatus.ForeColor = Color.FromArgb(146, 64, 14);
                }
                else
                {
                    lblDiskStatus.Text = string.Format("数据盘空间：{0} 剩余 {1} GB（充足）", r.DriveName, r.DriveFreeGB);
                    lblDiskStatus.BackColor = Color.FromArgb(220, 252, 231);
                    lblDiskStatus.ForeColor = Color.FromArgb(22, 101, 52);
                }
            }
            else
            {
                lblDiskStatus.Text = "数据盘空间：未获取到";
            }

            long safeBytes = r.Categories[1].TotalBytes + r.Categories[2].TotalBytes + r.Categories[3].TotalBytes;
            int safeFiles = r.Categories[1].TotalFiles + r.Categories[2].TotalFiles + r.Categories[3].TotalFiles;
            long allBytes = safeBytes + r.Categories[4].TotalBytes;
            lblCacheStatus.Text = string.Format("安全可清(①②③)：{0} / {1} 文件", BrowserCore.FormatBytes(safeBytes), safeFiles);
            if (safeFiles > 10000 || safeBytes > 500L * 1024L * 1024L)
            {
                lblCacheStatus.BackColor = Color.FromArgb(254, 243, 199);
                lblCacheStatus.ForeColor = Color.FromArgb(146, 64, 14);
            }
            else
            {
                lblCacheStatus.BackColor = Color.FromArgb(243, 244, 246);
                lblCacheStatus.ForeColor = Color.FromArgb(31, 41, 55);
            }

            StringBuilder advice = new StringBuilder();
            if (!r.UserDataExists)
            {
                advice.Append("未在默认位置找到 " + r.Browser.DisplayName + " 的数据目录。如使用了绿色版或改过位置，请点右上角【手动选数据目录】。");
            }
            else if (allBytes == 0 && r.TotalProcessCount > 0)
            {
                advice.AppendFormat("⚠ 注意：检测到 {0} 正在运行，但默认目录（{1}）中缓存与 Cookies 均为 0 B！\r\n", r.Browser.DisplayName, r.Browser.UserDataDir);
                advice.Append("这说明你当前运行的浏览器使用了其他自定义数据位置：请在浏览器地址栏输入 chrome://version（Edge 输入 edge://version）查看【个人资料路径】，然后点右上角【手动选数据目录】指向该目录即可。");
            }
            else
            {
                List<string> findings = new List<string>();

                if (r.VisibleWindowCount == 0 && r.TotalProcessCount > 0)
                {
                    findings.Add(string.Format("发现【后台僵尸进程锁死】：窗口虽已关闭，但后台仍有 {0} 个 {1}.exe 进程占着文件锁！这正是自带“清除缓存”一直转圈清不完的原因。", r.TotalProcessCount, r.Browser.ProcessName));
                }

                if (!string.IsNullOrEmpty(r.DriveName) && r.DriveFreeGB < 5.0)
                {
                    findings.Add(string.Format("发现【{0} 盘空间严重不足（仅剩 {1} GB）】：空间不足会导致写不进新凭证并乱删数据，引起“反复重新登录 + 按钮加载不出”，请先腾出磁盘空间！", r.DriveName, r.DriveFreeGB));
                }

                int scriptFiles = r.Categories[2].TotalFiles;
                long scriptBytes = r.Categories[2].TotalBytes;
                if (scriptFiles > 3000 || scriptBytes > 150L * 1024L * 1024L)
                {
                    findings.Add(string.Format("发现【② 脚本与离线缓存较臃肿（{0} / {1} 个小文件）】：大量零散 JS 缓存极易卡死自带清理，且一旦损坏就会导致“页面按钮加载不出来”。", BrowserCore.FormatBytes(scriptBytes), scriptFiles));
                }

                if (r.BackgroundModeKnown && r.BackgroundModeEnabled)
                {
                    findings.Add("提示：该浏览器开启了“关闭后继续运行后台应用”，建议在浏览器「设置 → 系统」中关掉它，防止关窗后进程仍常驻锁死文件。");
                }

                if (findings.Count == 0)
                {
                    advice.AppendFormat("已扫描 {0} 的 {1} 个用户配置（{2}）：共发现 {3}（{4} 个文件）可安全清理缓存。\r\n",
                        r.Browser.DisplayName, r.ProfileCount, string.Join(", ", r.ProfileNames.ToArray()),
                        BrowserCore.FormatBytes(safeBytes), safeFiles);
                }
                else
                {
                    for (int i = 0; i < findings.Count; i++)
                    {
                        advice.AppendFormat("• {0}\r\n", findings[i]);
                    }
                }

                advice.Append("👉 操作指导：解决“清不完 / 按钮加载不出 / 页面异常”保持默认勾选【① ② ③】点下方绿色按钮即可（不会掉登录）；若连无痕也打不开，可先点右侧【测试A / 测试B】定位原因。");
            }
            txtDiagnosisAdvice.Text = advice.ToString();

            AppendLog("--------------------------------------------------");
            AppendLog(string.Format("【诊断完成】目标：{0}（共 {1} 个配置：{2}）",
                r.Browser.DisplayName, r.ProfileCount, r.ProfileCount > 0 ? string.Join(", ", r.ProfileNames.ToArray()) : "无"));
            AppendLog(string.Format("  数据目录({0})：{1}", r.Browser.UserDataSource, r.Browser.UserDataDir));
            if (!string.IsNullOrEmpty(r.Browser.CustomDiskCacheDir))
            {
                AppendLog("  独立缓存盘目录：" + r.Browser.CustomDiskCacheDir);
            }
            string pwaNote = r.WebAppWindowCount > 0
                ? string.Format("，另有 {0} 个通过该浏览器安装的独立网页应用(PWA)窗口共用进程", r.WebAppWindowCount)
                : "";
            AppendLog(string.Format("  窗口与进程：浏览器窗口 {0} 个{1}（共 {2} 个 {3}.exe 进程）",
                r.VisibleWindowCount, pwaNote, r.TotalProcessCount, r.Browser.ProcessName));
            for (int id = 1; id <= 4; id++)
            {
                CategorySummary c = r.Categories[id];
                AppendLog(string.Format("  {0}：{1}，共 {2} 个文件", c.Title, BrowserCore.FormatBytes(c.TotalBytes), c.TotalFiles));
            }
        }

        private async void OnCleanClick(object sender, EventArgs e)
        {
            if (isBusy || currentReport == null) return;

            List<int> selectedIds = new List<int>();
            for (int id = 1; id <= 4; id++)
            {
                if (chkCategories[id].Checked)
                {
                    selectedIds.Add(id);
                }
            }

            if (selectedIds.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一项需要清理的内容（推荐勾选 ① ② ③）。", "未勾选项目", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!currentReport.UserDataExists)
            {
                MessageBox.Show(this, "未检测到 " + currentReport.Browser.DisplayName + " 的数据目录，无需清理。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            BrowserSpec spec = currentReport.Browser;
            string manualOverride = GetCurrentManualOverride();
            bool cleanLoginCookies = selectedIds.Contains(4);
            bool autoRestoreWindows = chkAutoRestore.Checked;

            List<Process> liveProcs = BrowserCore.GetStrictBrowserProcesses(spec.ProcessName);
            int totalLive = liveProcs.Count;
            List<BrowserCore.BrowserWindowInfo> liveWinList = BrowserCore.GetBrowserTopWindows(liveProcs, spec.Kind);
            int liveBrowserWins = 0;
            int liveAppWins = 0;
            List<string> appNames = new List<string>();
            for (int i = 0; i < liveWinList.Count; i++)
            {
                if (liveWinList[i].IsWebApp)
                {
                    liveAppWins++;
                    appNames.Add(liveWinList[i].Title);
                }
                else
                {
                    liveBrowserWins++;
                }
            }
            BrowserCore.DisposeProcesses(liveProcs);

            StringBuilder confirmMsg = new StringBuilder();
            confirmMsg.AppendFormat("即将清理【{0}】中已勾选的 {1} 类项目。\r\n数据目录：{2}\r\n\r\n", spec.DisplayName, selectedIds.Count, spec.UserDataDir);

            if (totalLive > 0)
            {
                if (liveBrowserWins > 0 || liveAppWins > 0)
                {
                    confirmMsg.AppendFormat("⚠ 检测到 {0} 当前打开了 {1} 个浏览器窗口", spec.DisplayName, liveBrowserWins);
                    if (liveAppWins > 0)
                    {
                        confirmMsg.AppendFormat("，以及 {0} 个网页应用窗口（{1}）", liveAppWins, string.Join(" / ", appNames.ToArray()));
                    }
                    confirmMsg.AppendFormat("（共 {0} 进程）。\r\n", totalLive);
                    if (autoRestoreWindows)
                    {
                        confirmMsg.Append("🛡 已启用【窗口防丢保险】：工具会整组冻结并备份当前窗口会话，清理完立即自动为你原样恢复所有普通窗口和标签页！（注：无痕窗口页面与未点击保存的输入框文字不会保留，请先留意）\r\n");
                    }
                    else
                    {
                        confirmMsg.AppendFormat("为了解除文件锁，上述同属 {0} 的窗口都会关闭。\r\n", spec.DisplayName);
                    }
                }
                else
                {
                    confirmMsg.AppendFormat("• 检测到 {0} 有 {1} 个残留后台进程，清理前会自动结束它们以解除文件锁。\r\n", spec.DisplayName, totalLive);
                }
                confirmMsg.Append("• 绝对不会关闭其他任何软件或另一个浏览器的窗口！\r\n\r\n");
            }
            else
            {
                confirmMsg.AppendFormat("• {0} 当前未运行，可直接安全清理。\r\n\r\n", spec.DisplayName);
            }

            if (cleanLoginCookies)
            {
                confirmMsg.Append("❗ 你勾选了【④ 登录通行证（Cookies）】：清理后各网站需要重新登录！（工具会自动为你备份原文件到 backups 目录）\r\n\r\n");
            }
            else
            {
                confirmMsg.Append("✔ 未勾选 ④ 登录项：你的网站登录状态、书签、密码都会完好保留。\r\n\r\n");
            }

            confirmMsg.Append("确认现在开始清理吗？");

            DialogResult dr = MessageBox.Show(
                this,
                confirmMsg.ToString(),
                "清理前安全确认 - " + spec.DisplayName,
                MessageBoxButtons.YesNo,
                cleanLoginCookies ? MessageBoxIcon.Warning : MessageBoxIcon.Question);

            if (dr != DialogResult.Yes)
            {
                return;
            }

            SetBusy(true);
            AppendLog("==================================================");
            AppendLog("▶ 开始执行【" + spec.DisplayName + "】透明清理流程...");

            try
            {
                DiagnosticReport freshReport = await Task.Run(delegate()
                {
                    return BrowserCore.RunDiagnostic(spec.Kind, manualOverride);
                });

                List<string> dirsForAsyncDelete = new List<string>();
                long freedBytes = 0;
                int freedFiles = 0;

                bool hadWindowsBeforeClean = (liveBrowserWins + liveAppWins) > 0;

                await Task.Run(delegate()
                {
                    BrowserCore.CloseBrowserSafely(freshReport.Browser, autoRestoreWindows, AppendLog);

                    // 进程退出释放锁后，立即备份全部打开窗口与标签页会话（Sessions + Local State）
                    BrowserCore.BackupBrowserSessions(freshReport, backupRootDir, AppendLog);

                    if (cleanLoginCookies && freshReport.Categories[4].Targets.Count > 0)
                    {
                        string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                        string thisBackupDir = Path.Combine(backupRootDir, freshReport.Browser.ProcessName + "_" + stamp);
                        int backedUp = 0;
                        for (int i = 0; i < freshReport.Categories[4].Targets.Count; i++)
                        {
                            CleanTarget ct = freshReport.Categories[4].Targets[i];
                            if (ct.IsFile && File.Exists(ct.FullPath))
                            {
                                try
                                {
                                    string safeRel = ct.RelativeDisplay.Replace(":", "_").TrimStart('\\');
                                    string destPath = Path.Combine(thisBackupDir, safeRel);
                                    string destParent = Path.GetDirectoryName(destPath);
                                    if (!Directory.Exists(destParent))
                                    {
                                        Directory.CreateDirectory(destParent);
                                    }
                                    File.Copy(ct.FullPath, destPath, true);
                                    backedUp++;
                                }
                                catch (Exception ex)
                                {
                                    AppendLog("⚠ 备份失败 (" + ct.RelativeDisplay + ")：" + ex.Message);
                                }
                            }
                        }
                        if (backedUp > 0)
                        {
                            AppendLog(string.Format("💾 [自动备份] 已备份 {0} 个登录/安全策略文件至：{1}", backedUp, thisBackupDir));
                        }
                    }

                    string tickTag = "._cleaning_" + DateTime.Now.Ticks.ToString();
                    for (int s = 0; s < selectedIds.Count; s++)
                    {
                        int catId = selectedIds[s];
                        CategorySummary cat = freshReport.Categories[catId];
                        if (cat.Targets.Count == 0)
                        {
                            AppendLog("• " + cat.Title + "：当前为空，无需清理。");
                            continue;
                        }

                        for (int tIdx = 0; tIdx < cat.Targets.Count; tIdx++)
                        {
                            CleanTarget target = cat.Targets[tIdx];
                            if (target.IsFile)
                            {
                                if (File.Exists(target.FullPath))
                                {
                                    try
                                    {
                                        File.SetAttributes(target.FullPath, FileAttributes.Normal);
                                        File.Delete(target.FullPath);
                                        freedBytes += target.Bytes;
                                        freedFiles += target.FileCount;
                                        AppendLog(string.Format("✔ [已清理文件] {0} （{1}）",
                                            target.RelativeDisplay, BrowserCore.FormatBytes(target.Bytes)));
                                    }
                                    catch (Exception ex)
                                    {
                                        AppendLog(string.Format("❗ [文件占用跳过] {0}：{1}", target.RelativeDisplay, ex.Message));
                                    }
                                }
                            }
                            else
                            {
                                if (Directory.Exists(target.FullPath))
                                {
                                    string isolatedPath = target.FullPath + tickTag + "_" + tIdx.ToString();
                                    try
                                    {
                                        Directory.Move(target.FullPath, isolatedPath);
                                        dirsForAsyncDelete.Add(isolatedPath);
                                        freedBytes += target.Bytes;
                                        freedFiles += target.FileCount;
                                        AppendLog(string.Format("✔ [已秒级隔离] {0} （释放 {1}，共 {2} 个文件）",
                                            target.RelativeDisplay, BrowserCore.FormatBytes(target.Bytes), target.FileCount));
                                    }
                                    catch
                                    {
                                        BrowserCore.ForceDeleteDirectorySafe(target.FullPath);
                                        freedBytes += target.Bytes;
                                        freedFiles += target.FileCount;
                                        AppendLog(string.Format("✔ [已直接清理] {0} （处理 {1}，约 {2} 个文件）",
                                            target.RelativeDisplay, BrowserCore.FormatBytes(target.Bytes), target.FileCount));
                                    }
                                }
                            }
                        }
                    }

                    List<string> oldLeftovers = BrowserCore.FindLeftoverCleaningDirs(freshReport.Browser.UserDataDir);
                    for (int i = 0; i < oldLeftovers.Count; i++)
                    {
                        if (!dirsForAsyncDelete.Contains(oldLeftovers[i]))
                        {
                            dirsForAsyncDelete.Add(oldLeftovers[i]);
                        }
                    }

                    BrowserCore.FlushSystemDns(AppendLog);
                });

                AppendLog(string.Format("🎉 【前台清理已完成！】共解除/隔离 {0}（{1} 个文件）。",
                    BrowserCore.FormatBytes(freedBytes), freedFiles));
                AppendLog("👉 你现在已经可以立刻重新打开 " + spec.DisplayName + " 使用了！无需等待旧碎片销毁。");

                if (dirsForAsyncDelete.Count > 0)
                {
                    Interlocked.Increment(ref activeBgDeleteTasks);
                    AppendLog(string.Format("⏳ 后台正在静默彻底粉碎 {0} 个旧缓存废目录...", dirsForAsyncDelete.Count));
                    ThreadPool.QueueUserWorkItem(delegate(object state)
                    {
                        try
                        {
                            List<string> toRemove = (List<string>)state;
                            for (int i = 0; i < toRemove.Count; i++)
                            {
                                BrowserCore.ForceDeleteDirectorySafe(toRemove[i]);
                            }
                            AppendLog("✔ [后台粉碎完毕] 所有已隔离的旧缓存碎片均已从硬盘彻底删除干净！");
                        }
                        finally
                        {
                            Interlocked.Decrement(ref activeBgDeleteTasks);
                        }
                    }, dirsForAsyncDelete);
                }

                await ExecuteDiagnosticAsync(true);

                // 如果开启了自动恢复保险，且清理前确实打开了窗口，现在缓存已秒级隔离完毕，立即拉起浏览器恢复所有窗口！
                bool restoredNow = false;
                if (autoRestoreWindows && hadWindowsBeforeClean)
                {
                    restoredNow = BrowserCore.LaunchRestoreSession(freshReport.Browser, AppendLog);
                }

                MessageBox.Show(
                    this,
                    string.Format("{0} 清理完成！\r\n\r\n共清理：{1}（{2} 个文件）\r\n{3}",
                        spec.DisplayName,
                        BrowserCore.FormatBytes(freedBytes),
                        freedFiles,
                        restoredNow
                            ? "已自动为你重新打开浏览器，并恢复刚才的所有普通窗口和标签页！"
                            : "你现在可以打开浏览器（或点“恢复上次窗口”按钮）继续使用了。"),
                    "清理完成",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                AppendLog("❗ 清理过程出现错误：" + ex.Message);
                MessageBox.Show(this, "清理时遇到错误：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void OnRestoreSessionClick(object sender, EventArgs e)
        {
            BrowserSpec spec = (currentReport != null)
                ? currentReport.Browser
                : BrowserCore.GetBrowserSpec(GetSelectedBrowserKind());

            List<Process> running = BrowserCore.GetStrictBrowserProcesses(spec.ProcessName);
            List<BrowserCore.BrowserWindowInfo> wins = BrowserCore.GetBrowserTopWindows(running, spec.Kind);
            int winCount = wins.Count;
            BrowserCore.DisposeProcesses(running);

            if (winCount > 0)
            {
                MessageBox.Show(this,
                    spec.DisplayName + " 当前已经有打开的窗口了。\r\n如需恢复之前最近关闭的窗口或标签页，可直接在浏览器中按快捷键 Ctrl + Shift + T（可连按多次恢复多个窗口）。",
                    "浏览器已在运行",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            BrowserCore.LaunchRestoreSession(spec, AppendLog);
        }

        private void OnOpenBackupClick(object sender, EventArgs e)
        {
            try
            {
                if (!Directory.Exists(backupRootDir))
                {
                    Directory.CreateDirectory(backupRootDir);
                }
                Process.Start("explorer.exe", backupRootDir);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "打开备份文件夹失败：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnTestPureClick(object sender, EventArgs e)
        {
            LaunchDiagnosticSandbox(false);
        }

        private void OnTestNoQuicClick(object sender, EventArgs e)
        {
            LaunchDiagnosticSandbox(true);
        }

        private void LaunchDiagnosticSandbox(bool disableQuic)
        {
            BrowserSpec spec = BrowserCore.GetBrowserSpec(GetSelectedBrowserKind());
            if (string.IsNullOrEmpty(spec.ExePath) || !File.Exists(spec.ExePath))
            {
                MessageBox.Show(this, "未找到 " + spec.DisplayName + " 的安装程序路径，无法启动测试窗口。", "未找到浏览器", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string url = (txtTestUrl.Text ?? "").Trim();
            if (string.IsNullOrEmpty(url) || string.Equals(url, "https://", StringComparison.OrdinalIgnoreCase) || string.Equals(url, "http://", StringComparison.OrdinalIgnoreCase))
            {
                url = "about:blank";
            }
            else if (!url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                     !url.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                url = "https://" + url;
            }

            string tag = disableQuic ? "NoQuic_" : "Pure_";
            string tempProfile = Path.Combine(Path.GetTempPath(), "BrowserDoctor_" + tag + DateTime.Now.ToString("HHmmss_fff"));
            try
            {
                Directory.CreateDirectory(tempProfile);
                sessionTempTestDirs.Add(tempProfile);

                StringBuilder args = new StringBuilder();
                args.AppendFormat("--user-data-dir=\"{0}\" ", tempProfile);
                args.Append("--disable-extensions --no-first-run --no-default-browser-check ");
                if (disableQuic)
                {
                    args.Append("--disable-quic ");
                }
                args.AppendFormat("\"{0}\"", url);

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = spec.ExePath;
                psi.Arguments = args.ToString();
                psi.UseShellExecute = false;
                Process.Start(psi);

                AppendLog("--------------------------------------------------");
                if (!disableQuic)
                {
                    AppendLog("🧪 已启动【测试A：纯净无插件测试窗口】（不影响你现有的浏览器窗口）");
                    AppendLog("👉 判断方法：");
                    AppendLog("  1) 如果弹出的测试窗口【能正常打开、按钮也正常】→ 说明网络没问题，100% 是你原浏览器的缓存或插件坏了！关掉测试窗口，直接清理左侧 ①②③ 即可。");
                    AppendLog("  2) 如果测试窗口【依然打不开】→ 请关掉测试窗口，再点旁边【测试B：禁 QUIC 协议打开】。");
                }
                else
                {
                    AppendLog("🧪 已启动【测试B：禁用 QUIC(UDP) 协议测试窗口】（不影响你现有的浏览器窗口）");
                    AppendLog("👉 判断方法：");
                    AppendLog("  1) 如果测试A打不开，但【测试B能打开了】→ 破案了！根本不是缓存问题，而是你当前网络/代理与浏览器的 QUIC 协议冲突！");
                    AppendLog("     根治办法：在原浏览器地址栏输入 " + spec.FlagsQuicUrl + " 将 Experimental QUIC protocol 设为 Disabled 重启即可。");
                    AppendLog("  2) 如果测试B也打不开 → 请检查当前电脑的代理工具规则、安全软件 HTTPS 拦截、或网站本身对该版本浏览器的兼容问题。");
                }
            }
            catch (Exception ex)
            {
                AppendLog("❗ 启动测试窗口失败：" + ex.Message);
                MessageBox.Show(this, "启动测试窗口失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnMainFormClosing(object sender, FormClosingEventArgs e)
        {
            if (activeBgDeleteTasks > 0)
            {
                DialogResult dr = MessageBox.Show(
                    this,
                    "后台正在做最后几秒的废缓存碎片彻底删除。\r\n建议稍等几秒日志提示“[后台粉碎完毕]”再关闭。\r\n\r\n确定现在直接退出吗？（未删完的临时目录下次清理时也会自动收尾）",
                    "后台正在收尾",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);
                if (dr != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
            }

            for (int i = 0; i < sessionTempTestDirs.Count; i++)
            {
                try
                {
                    if (Directory.Exists(sessionTempTestDirs[i]))
                    {
                        Directory.Delete(sessionTempTestDirs[i], true);
                    }
                }
                catch
                {
                }
            }
        }
    }

    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && string.Equals(args[0], "--self-test", StringComparison.OrdinalIgnoreCase))
            {
                DiagnosticReport c = BrowserCore.RunDiagnostic(BrowserKind.Chrome, "");
                DiagnosticReport e = BrowserCore.RunDiagnostic(BrowserKind.Edge, "");
                if (c == null || e == null) return 1;
                string summaryPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest_last.txt");
                long cSafe = c.Categories[1].TotalBytes + c.Categories[2].TotalBytes + c.Categories[3].TotalBytes;
                long eSafe = e.Categories[1].TotalBytes + e.Categories[2].TotalBytes + e.Categories[3].TotalBytes;
                string reportText = string.Format(
                    "Chrome: BrowserWins={0}, WebApps={1}, Procs={2}, Source={3}, Dir={4}\r\n" +
                    "Edge: BrowserWins={5}, WebApps={6}, Procs={7}, Source={8}, Dir={9}\r\n",
                    c.VisibleWindowCount, c.WebAppWindowCount, c.TotalProcessCount, c.Browser.UserDataSource, c.Browser.UserDataDir,
                    e.VisibleWindowCount, e.WebAppWindowCount, e.TotalProcessCount, e.Browser.UserDataSource, e.Browser.UserDataDir);
                File.WriteAllText(summaryPath, reportText, Encoding.UTF8);
                return 0;
            }

            try
            {
                NativeMethods.SetProcessDPIAware();
            }
            catch
            {
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }
    }
}
