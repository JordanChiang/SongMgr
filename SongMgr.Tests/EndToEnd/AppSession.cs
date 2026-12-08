using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Automation;
using CrazyKTV_SongMgr;
using SongMgr.Tests.Support;
using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// The real CrazyKTV_SongMgr.exe in a sandbox folder: its own CrazySong.mdb (a copy of CrazySongEmpty.mdb),
    /// its own CrazyKTV_SongMgr.cfg, and a 歌庫監視 folder of tiny ffmpeg-made songs. Driven through UI Automation
    /// the way a user would, then checked by reading the sandbox's database and 設定檔.
    /// Needs an interactive desktop; set SONGMGR_SKIP_E2E=1 to skip these tests.
    /// </summary>
    internal sealed class AppSession : IDisposable
    {
        public static readonly List<string> Langs = new List<string> { "國語", "台語", "粵語", "日語", "英語", "客語", "原住民語", "韓語", "兒歌", "其它" };
        public const string Code5 = "00000,40000,70000,75000,80000,85000,88000,90000,97000,98000";
        public const string Code6 = "000000,300000,500000,550000,600000,650000,700000,750000,850000,900000";

        static readonly string[] AppFiles =
        {
            "CrazyKTV_SongMgr.exe", "CrazyKTV_SongMgr.dll", "CrazyKTV_SongMgr.runtimeconfig.json", "CrazyKTV_SongMgr.deps.json",
            "HtmlAgilityPack.dll", "Newtonsoft.Json.dll", "System.Data.OleDb.dll", "System.Data.SQLite.dll",
        };
        static readonly string[] AppFolders = { "runtimes", "SongMgr", "Tools" };

        public readonly string Root;
        public readonly string AppDir;
        public readonly string MonitorDir;
        public string Database => Path.Combine(AppDir, "CrazySong.mdb");
        public string SettingsPath => Path.Combine(AppDir, "CrazyKTV_SongMgr.cfg");

        Process process;
        AutomationElement main;
        readonly List<string> tabLog = new List<string>();
        int shots;

        /// <summary>
        /// With SONGMGR_E2E_EVIDENCE set to a folder, each session keeps its proof there, in a folder named after its
        /// sandbox: a screenshot before every <see cref="Click"/>, one when it ends, and the 歌庫 and 設定檔 it ended
        /// with. The sandbox itself is deleted; this folder is not.
        /// </summary>
        public static string EvidenceRoot => Environment.GetEnvironmentVariable("SONGMGR_E2E_EVIDENCE") is string s && s.Length > 0 ? s : null;

        public string EvidenceDir => EvidenceRoot == null ? null : Path.Combine(EvidenceRoot, Path.GetFileName(Root));

        public static string SkipReason =>
            Environment.GetEnvironmentVariable("SONGMGR_SKIP_E2E") == "1" ? "SONGMGR_SKIP_E2E=1" :
            !Environment.UserInteractive ? "no interactive desktop" : null;

        public AppSession(string name)
        {
            Root = TestEnv.NewTempDir("e2e_" + name);
            AppDir = Path.Combine(Root, "app");
            MonitorDir = Path.Combine(Root, "監視");
            Directory.CreateDirectory(AppDir);
            Directory.CreateDirectory(MonitorDir);

            string bin = AppContext.BaseDirectory;
            foreach (string f in AppFiles) File.Copy(Path.Combine(bin, f), Path.Combine(AppDir, f));
            foreach (string d in AppFolders) CopyDir(Path.Combine(bin, d), Path.Combine(AppDir, d));
            File.Copy(Path.Combine(TestEnv.FixtureDir, "CrazySongEmpty.mdb"), Database);
            File.SetAttributes(Database, FileAttributes.Normal);
        }

        static void CopyDir(string from, string to)
        {
            Directory.CreateDirectory(to);
            foreach (string f in Directory.GetFiles(from)) File.Copy(f, Path.Combine(to, Path.GetFileName(f)));
            foreach (string d in Directory.GetDirectories(from)) CopyDir(d, Path.Combine(to, Path.GetFileName(d)));
        }

        // ---------- setting up the 歌庫 ----------

        /// <summary>Writes the 設定檔. 自動更新 is off: no network, no prompts.</summary>
        public void WriteSettings(int digits, params (string Name, string Value)[] more)
        {
            var settings = new List<(string, string)>
            {
                ("CrazyktvDatabaseFile", Database),
                ("SongMgrMaxDigitCode", digits == 5 ? "1" : "2"),
                ("SongMgrLangCode", digits == 5 ? Code5 : Code6),
                ("MainCfgEnableAutoUpdate", "False"),
            };
            foreach (var s in more)
            {
                settings.RemoveAll(x => x.Item1 == s.Name);
                settings.Add(s);
            }
            SettingsFile.Create(SettingsPath, settings);
        }

        public void WatchMonitorFolder(int digits)
        {
            WriteSettings(digits, ("SongMgrSongAddMode", "4"), ("SongMgrEnableMonitorFolders", "True"), ("SongMgrMonitorFolders", MonitorDir + ",,,,"));
        }

        public string Setting(string name) => SettingsFile.Load(SettingsPath)[name];

        /// <summary>A 3-second song file in the 歌庫監視 folder, at <paramref name="relative"/> (語系 folder + 歌手_歌名).</summary>
        public string MakeSongFile(string relative)
        {
            string path = Path.Combine(MonitorDir, relative + ".mpg");
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            var psi = new ProcessStartInfo(Path.Combine(AppDir, "Tools", "ffmpeg.exe"),
                "-loglevel error -y -f lavfi -i testsrc=duration=3:size=320x240:rate=25 -f lavfi -i sine=frequency=440:duration=3 -ac 2 -c:v mpeg2video -c:a mp2 -shortest \"" + path + "\"")
            { UseShellExecute = false, CreateNoWindow = true };
            using (Process p = Process.Start(psi))
            {
                Assert.True(p.WaitForExit(60000) && p.ExitCode == 0, "ffmpeg could not make " + path);
            }
            return path;
        }

        public void InsertSong(string id, string lang, string singer, string name, string file = null)
        {
            file = file ?? Path.Combine(MonitorDir, lang, singer + "_" + name + ".mpg");
            Execute("insert into ktv_Song (Song_Id, Song_Lang, Song_SingerType, Song_Singer, Song_SongName, Song_Track, Song_SongType, Song_Volume, Song_WordCount, Song_PlayCount, Song_MB, Song_CreatDate, Song_FileName, Song_Path, Song_Spell, Song_SpellNum, Song_SongStroke, Song_PenStyle, Song_PlayState) values (@a,@b,@c,@d,@e,@f,@g,@h,@i,@j,@k,@l,@m,@n,@o,@p,@q,@r,@s)",
                id, lang, "0", singer, name, "1", "", "100", name.Length.ToString(), "0", "0.5", "2024/01/02 03:04:05", Path.GetFileName(file), Path.GetDirectoryName(file) + @"\", "ㄍㄇ", "42", "12", "丨一", "0");
        }

        public void InsertFavorite(string userId, string songId) => Execute("insert into ktv_Favorite (User_Id, Song_Id) values (@a, @b)", userId, songId);

        public void Execute(string sql, params string[] values)
        {
            using (var conn = DbHelper.Access.OpenConn(Database))
            using (var cmd = new OleDbCommand(sql, conn))
            {
                foreach (string v in values) cmd.Parameters.AddWithValue("@p", v);
                cmd.ExecuteNonQuery();
            }
        }

        public List<(string Id, string Lang, string Singer, string Name)> Songs()
        {
            using (DataTable dt = Db.GetDataTable(Database, "select Song_Id, Song_Lang, Song_Singer, Song_SongName from ktv_Song order by Song_Id", ""))
            {
                return dt.AsEnumerable().Select(r => (r.Field<string>(0), r.Field<string>(1), r.Field<string>(2), r.Field<string>(3))).ToList();
            }
        }

        public List<string> Favorites()
        {
            using (DataTable dt = Db.GetDataTable(Database, "select User_Id, Song_Id from ktv_Favorite order by Song_Id", ""))
            {
                return dt.AsEnumerable().Select(r => r.Field<string>(0) + ":" + r.Field<string>(1)).ToList();
            }
        }

        // ---------- driving the program ----------

        public void Start()
        {
            process = Process.Start(new ProcessStartInfo(Path.Combine(AppDir, "CrazyKTV_SongMgr.exe")) { WorkingDirectory = AppDir, UseShellExecute = false });
            WaitUntil(() =>
            {
                // A machine without VMR9 warns before the main window opens.
                AnswerIfShown("顯示環境檢查", "確定");
                main = TopWindows().FirstOrDefault(w => w.Current.ClassName != "#32770" && w.Current.Name.StartsWith("CrazyKTV"));
                return main != null;
            }, 60, "the SongMgr window to open");
        }

        IEnumerable<AutomationElement> TopWindows()
        {
            var cond = new PropertyCondition(AutomationElement.ProcessIdProperty, process.Id);
            return AutomationElement.RootElement.FindAll(TreeScope.Children, cond).Cast<AutomationElement>();
        }

        /// <summary>
        /// Answers a MessageBox of SongMgr's by its title, with Win32 rather than UI Automation: while the button that
        /// opened it is still being invoked, UI Automation calls into SongMgr queue behind that one.
        /// </summary>
        bool AnswerIfShown(string title, string button)
        {
            int command = button.StartsWith("是") ? IDYES : button.StartsWith("否") ? IDNO : IDOK;
            IntPtr found = DialogWindows().Where(d => d.Title.Contains(title)).Select(d => d.Handle).FirstOrDefault();
            if (found == IntPtr.Zero) return false;
            PostMessage(found, WM_COMMAND, new IntPtr(command), IntPtr.Zero);
            return true;
        }

        /// <summary>The titles of SongMgr's MessageBoxes on screen.</summary>
        public List<string> Dialogs() => DialogWindows().Select(d => d.Title).ToList();

        List<(IntPtr Handle, string Title)> DialogWindows()
        {
            var found = new List<(IntPtr, string)>();
            EnumWindows((hwnd, _) =>
            {
                GetWindowThreadProcessId(hwnd, out int pid);
                if (pid != process.Id || !IsWindowVisible(hwnd)) return true;
                var cls = new System.Text.StringBuilder(64);
                var text = new System.Text.StringBuilder(256);
                GetClassName(hwnd, cls, cls.Capacity);
                GetWindowText(hwnd, text, text.Capacity);
                if (cls.ToString() == "#32770") found.Add((hwnd, text.ToString()));
                return true;
            }, IntPtr.Zero);
            return found;
        }

        /// <summary>Waits for the MessageBox titled <paramref name="title"/> and presses <paramref name="button"/>.</summary>
        public void Answer(string title, string button) => WaitUntil(() => AnswerIfShown(title, button), 30, "the 「" + title + "」 dialog");

        static AutomationElement ByName(AutomationElement root, string name, ControlType type = null)
        {
            var all = root.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, name)).Cast<AutomationElement>().ToList();
            return all.FirstOrDefault(e => type == null || e.Current.ControlType == type) ?? (type == null ? null : all.FirstOrDefault());
        }

        AutomationElement ById(string id)
        {
            AutomationElement e = null;
            WaitUntil(() => (e = main.FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.AutomationIdProperty, id))) != null, 20, id);
            return e;
        }

        /// <summary>
        /// Selects a tab, presses a button or toggles a check box, by its caption. With <paramref name="onTab"/>, that
        /// tab is selected again until the control shows up: SongMgr switches tabs itself while it starts.
        /// </summary>
        public void Click(string name, string onTab = null)
        {
            try
            {
                ClickOrTimeout(name, onTab);
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(ex.Message + Environment.NewLine + Diagnose(), ex);
            }
        }

        /// <summary>The last tab moves, a screenshot (outside the sandbox, which is deleted) and the buttons and tabs on screen.</summary>
        string Diagnose()
        {
            string shot = Path.Combine(Path.GetTempPath(), "SongMgrTests", "e2e-" + Path.GetFileName(Root) + ".png");
            try
            {
                SaveScreenshot(shot);
            }
            catch (Exception ex)
            {
                shot = "(no screenshot: " + ex.Message + ")";
            }
            Snap("timeout");
            var seen = main.FindAll(TreeScope.Descendants, Condition.TrueCondition).Cast<AutomationElement>()
                .Where(x => x.Current.ControlType == ControlType.Button || x.Current.ControlType == ControlType.TabItem)
                .Select(x => x.Current.ControlType.ProgrammaticName.Replace("ControlType.", "") + ":" + x.Current.Name + (x.Current.IsEnabled ? "" : "(disabled)"));
            return "Tabs: " + string.Join(" / ", tabLog.Skip(Math.Max(0, tabLog.Count - 8))) + Environment.NewLine + "Screenshot: " + shot + Environment.NewLine + "On screen: " + string.Join(", ", seen);
        }

        /// <summary>The main window as it is on screen, as a PNG at <paramref name="path"/>.</summary>
        void SaveScreenshot(string path)
        {
            IntPtr previous = SetThreadDpiAwarenessContext(new IntPtr(-4)); // per-monitor v2: same pixels as the bounding rectangle
            try
            {
                System.Windows.Rect r = main.Current.BoundingRectangle;
                using (var bmp = new System.Drawing.Bitmap((int)r.Width, (int)r.Height))
                using (var g = System.Drawing.Graphics.FromImage(bmp))
                {
                    g.CopyFromScreen((int)r.X, (int)r.Y, 0, 0, bmp.Size);
                    bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                }
            }
            finally
            {
                SetThreadDpiAwarenessContext(previous);
            }
        }

        /// <summary>
        /// With <see cref="EvidenceRoot"/> set, a numbered screenshot of the main window in <see cref="EvidenceDir"/>;
        /// otherwise nothing. Never fails the test.
        /// </summary>
        public void Snap(string label)
        {
            if (EvidenceDir == null || main == null) return;
            try
            {
                Directory.CreateDirectory(EvidenceDir);
                string safe = new string(label.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c).ToArray());
                SaveScreenshot(Path.Combine(EvidenceDir, (++shots).ToString("D2") + "-" + safe + ".png"));
            }
            catch (Exception) { } // a window that has just closed has nothing to show
        }

        void ClickOrTimeout(string name, string onTab)
        {
            AutomationElement e = null;
            WaitUntil(() =>
            {
                if (onTab != null) SelectTab(onTab);
                return (e = ByName(main, name, ControlType.Button) ?? ByName(main, name)) != null && e.Current.IsEnabled;
            }, 30, "「" + name + "」");
            Snap("click-" + name);
            if (e.Current.ControlType == ControlType.Button && e.Current.NativeWindowHandle != 0)
            {
                // Posted, not invoked: a Click handler that opens a MessageBox would hold an Invoke until it closes.
                PostMessage(new IntPtr(e.Current.NativeWindowHandle), BM_CLICK, IntPtr.Zero, IntPtr.Zero);
            }
            else if (e.TryGetCurrentPattern(InvokePattern.Pattern, out object p)) ((InvokePattern)p).Invoke();
            else if (e.TryGetCurrentPattern(SelectionItemPattern.Pattern, out p)) ((SelectionItemPattern)p).Select();
            else if (e.TryGetCurrentPattern(TogglePattern.Pattern, out p)) ((TogglePattern)p).Toggle();
            else throw new InvalidOperationException("「" + name + "」 cannot be clicked");
        }

        /// <summary>Where control <paramref name="id"/> is on screen.</summary>
        public System.Windows.Rect Bounds(string id) => ById(id).Current.BoundingRectangle;

        /// <summary>Where the main window is on screen.</summary>
        public System.Windows.Rect WindowBounds => main.Current.BoundingRectangle;

        /// <summary>
        /// Clicks the header of the main tab captioned <paramref name="name"/> until control <paramref name="idOnTab"/>
        /// shows: for a tab after the fixed ones (such as 音量正規化), which <see cref="GoToTab"/> cannot count to.
        /// UI Automation lists it because it comes after whichever tab is selected; when it does not, the tabs are
        /// stepped through with Ctrl+PageDown.
        /// </summary>
        public void ShowTab(string name, string idOnTab)
        {
            try
            {
                WaitUntil(() =>
                {
                    AutomationElement shown = main.FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.AutomationIdProperty, idOnTab));
                    if (shown != null && !shown.Current.IsOffscreen) return true;
                    AutomationElement tab = ByName(main, name, ControlType.TabItem);
                    if (tab != null)
                    {
                        tabLog.Add("click 「" + name + "」");
                        ClickAt(tab);
                    }
                    else
                    {
                        // UI Automation does not always list a tab added after the designer's ones: move one tab on
                        // with Ctrl+PageDown, which wraps around, until the control shows.
                        AutomationElement tabs = ById("MainTabControl");
                        IntPtr handle = new IntPtr(tabs.Current.NativeWindowHandle);
                        int current = (int)SendMessage(handle, TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero);
                        tabLog.Add("no 「" + name + "」 tab item, Ctrl+PageDown from tab " + current);
                        SetForegroundWindow(new IntPtr(main.Current.NativeWindowHandle));
                        tabs.SetFocus();
                        PressCtrl(VK_NEXT);
                        try { WaitUntil(() => (int)SendMessage(handle, TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero) != current, 3, "the tab to move"); } catch (TimeoutException) { }
                    }
                    Thread.Sleep(300);
                    return false;
                }, 30, "the 「" + name + "」 tab");
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(ex.Message + Environment.NewLine + Diagnose(), ex);
            }
        }

        public bool IsEnabled(string id) => ById(id).Current.IsEnabled;

        public string Value(string id)
        {
            AutomationElement e = ById(id);
            return e.TryGetCurrentPattern(ValuePattern.Pattern, out object p) ? ((ValuePattern)p).Current.Value : e.Current.Name;
        }

        /// <summary>
        /// Every text a label shows until <paramref name="until"/> is true of one, polled quickly: for a message the
        /// program shows only briefly before the next one replaces it.
        /// </summary>
        public List<string> Watch(string id, Func<string, bool> until, int seconds)
        {
            var seen = new List<string>();
            AutomationElement e = null;
            try
            {
                Poll();
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(ex.Message + "; it showed: " + string.Join(" / ", seen), ex);
            }
            return seen;

            void Poll() => WaitUntil(() =>
            {
                for (int i = 0; i < 10; i++)
                {
                    try
                    {
                        e ??= ById(id);
                        string text = e.Current.Name;
                        if (seen.Count == 0 || seen[seen.Count - 1] != text) seen.Add(text);
                        if (until(text)) return true;
                    }
                    catch (ElementNotAvailableException) { e = null; } // its tab was switched away; find it again
                    Thread.Sleep(20);
                }
                return false;
            }, seconds, "「" + id + "」");
        }

        public void Choose(string comboId, string item)
        {
            AutomationElement combo = ById(comboId);
            var expand = (ExpandCollapsePattern)combo.GetCurrentPattern(ExpandCollapsePattern.Pattern);
            expand.Expand();
            AutomationElement option = null;
            WaitUntil(() => (option = combo.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, item)).Cast<AutomationElement>()
                .FirstOrDefault(o => o.Current.ControlType == ControlType.ListItem)) != null, 10, item + " in " + comboId);
            ((SelectionItemPattern)option.GetCurrentPattern(SelectionItemPattern.Pattern)).Select();
            expand.Collapse();
        }

        /// <summary>
        /// Chooses <paramref name="item"/> of a drop-down list the way the keyboard does: focus, Home, then Down until
        /// it shows. For a combo box whose items UI Automation selects without SongMgr noticing (歌庫查詢's 類型). It is
        /// focused again before each key: choosing an item can move the focus away (類型 focuses 條件).
        /// </summary>
        public void ChooseWithKeys(string comboId, string item)
        {
            ById(comboId).SetFocus();
            Press(VK_HOME);
            WaitUntil(() =>
            {
                if (Value(comboId) == item) return true;
                ById(comboId).SetFocus();
                Press(VK_DOWN);
                Thread.Sleep(100);
                return Value(comboId) == item;
            }, 10, item + " in " + comboId);
        }

        static void Press(byte key)
        {
            keybd_event(key, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, KEYEVENTF_KEYUP, IntPtr.Zero);
        }

        /// <summary>Clicks the row of grid <paramref name="gridId"/> whose first column reads <paramref name="firstCell"/>.</summary>
        public void ClickRow(string gridId, string firstCell) => ClickAt(FindRowCell(gridId, firstCell));

        /// <summary>Right-clicks the row of grid <paramref name="gridId"/> whose first column reads <paramref name="firstCell"/>, opening its 右鍵選單.</summary>
        public void RightClickRow(string gridId, string firstCell)
        {
            Snap("rightclick-" + firstCell);
            ClickAt(FindRowCell(gridId, firstCell), right: true);
        }

        /// <summary>
        /// Clicks through an open 右鍵選單: each name but the last opens a submenu, the last is the command. Clicked with
        /// the mouse like a user, since invoking a menu item whose handler opens a MessageBox would wait for it to close.
        /// </summary>
        public void ClickMenu(params string[] path)
        {
            foreach (string name in path)
            {
                AutomationElement item = null;
                try
                {
                    WaitUntil(() => (item = MenuItems().FirstOrDefault(e => e.Current.Name == name)) != null, 20, "menu item 「" + name + "」");
                }
                catch (TimeoutException ex)
                {
                    string seen = string.Join(", ", AutomationElement.RootElement.FindAll(TreeScope.Children, new PropertyCondition(AutomationElement.ProcessIdProperty, process.Id)).Cast<AutomationElement>()
                        .Select(w => w.Current.ClassName + "「" + w.Current.Name + "」[" + string.Join("|", w.FindAll(TreeScope.Descendants, Condition.TrueCondition).Cast<AutomationElement>()
                            .Take(30).Select(d => d.Current.ControlType.ProgrammaticName.Replace("ControlType.", "") + ":" + d.Current.Name)) + "]"));
                    throw new TimeoutException(ex.Message + Environment.NewLine + "Windows: " + seen, ex);
                }
                Snap("menu-" + name);
                ClickAt(item, foreground: false);
            }
        }

        /// <summary>
        /// The items of SongMgr's open 右鍵選單 and their submenus. UI Automation puts a ContextMenuStrip under the main
        /// window, a submenu possibly in a window of its own, so every window of the process is searched.
        /// </summary>
        IEnumerable<AutomationElement> MenuItems()
        {
            return TopWindows().SelectMany(w => w.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.MenuItem)).Cast<AutomationElement>());
        }

        /// <summary>
        /// Selects the tab <paramref name="name"/> of the tab control <paramref name="tabControlId"/> inside a main tab, whose
        /// tabs are <paramref name="order"/>, with Ctrl+PageDown / Ctrl+PageUp as a user can.
        /// </summary>
        public void SelectSubTab(string tabControlId, string name, params string[] order)
        {
            int index = Array.IndexOf(order, name);
            if (index < 0) throw new ArgumentException("not one of the tabs: " + name, nameof(name));
            // Ctrl+PageDown does not reach a tab control inside a tab page, and UI Automation shows neither the other tabs
            // nor where the tab headers are (a TabItem's rectangle is its page). So click along the header strip from the
            // left, like a user looking for the tab, until the wanted one is selected.
            AutomationElement tabs = ById(tabControlId);
            IntPtr handle = new IntPtr(tabs.Current.NativeWindowHandle);
            int Current() => (int)SendMessage(handle, TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero);
            if (Current() == index) return;

            System.Windows.Rect strip = tabs.Current.BoundingRectangle;
            AutomationElement page = tabs.FindAll(TreeScope.Children, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem)).Cast<AutomationElement>().FirstOrDefault();
            double pageTop = (page != null && page.Current.BoundingRectangle.Top > strip.Top + 8) ? page.Current.BoundingRectangle.Top : strip.Top + 24 * (strip.Height > 0 ? 1 : 0);
            double y = (strip.Top + pageTop) / 2;
            for (double x = strip.Left + 10; x < strip.Right - 5; x += 15)
            {
                ClickAtPoint(x, y);
                Thread.Sleep(250);
                if (Current() == index) return;
                if (Current() > index) break; // went past it
            }
            throw new TimeoutException("could not reach the 「" + name + "」 tab of " + tabControlId + " (now tab " + Current() + ")");
        }

        void ClickAtPoint(double x, double y)
        {
            IntPtr previous = SetThreadDpiAwarenessContext(new IntPtr(-4));
            try
            {
                SetForegroundWindow(new IntPtr(main.Current.NativeWindowHandle));
                SetCursorPos((int)x, (int)y);
                Thread.Sleep(150);
                mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
                mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
            }
            finally
            {
                SetThreadDpiAwarenessContext(previous);
            }
        }

        /// <summary>
        /// One Ctrl+PageDown / Ctrl+PageUp at a time, each waited for, until tab <paramref name="index"/> is on show and stays
        /// there for a second (SongMgr switches tabs itself while it starts). Keys sent faster than the tab control
        /// takes them would overshoot.
        /// </summary>
        void MoveTabTo(AutomationElement tabs, int index, string name)
        {
            IntPtr handle = new IntPtr(tabs.Current.NativeWindowHandle);
            int Current() => (int)SendMessage(handle, TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero);
            var settled = Stopwatch.StartNew();
            WaitUntil(() =>
            {
                int current = Current();
                tabLog.Add("tab " + current + " -> " + index);
                if (current == index) return settled.Elapsed.TotalSeconds >= 1;
                tabs.SetFocus();
                PressCtrl((byte)(current < index ? VK_NEXT : VK_PRIOR));
                try { WaitUntil(() => Current() != current, 3, "the tab to move"); } catch (TimeoutException) { }
                settled.Restart();
                return false;
            }, 30, "the 「" + name + "」 tab");
        }

        static void PressCtrl(byte key)
        {
            keybd_event(VK_CONTROL, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, KEYEVENTF_KEYUP, IntPtr.Zero);
            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, IntPtr.Zero);
        }

        /// <summary>Gives the control keyboard focus, as clicking into it does (some SongMgr handlers act only on a focused control).</summary>
        public void Focus(string id) => ById(id).SetFocus();

        /// <summary>
        /// Puts <paramref name="text"/> in text box <paramref name="id"/> and presses Enter in it, so the program's own
        /// Enter handling and the validation that runs when the focus leaves the box take their course.
        /// </summary>
        public void EnterText(string id, string text)
        {
            AutomationElement box = ById(id);
            box.SetFocus();
            ((ValuePattern)box.GetCurrentPattern(ValuePattern.Pattern)).SetValue(text);
            box.SetFocus();
            Press(VK_RETURN);
        }

        /// <summary>Focuses list box <paramref name="listId"/> and selects its item <paramref name="item"/>.</summary>
        public void SelectListItem(string listId, string item)
        {
            AutomationElement list = ById(listId);
            list.SetFocus();
            AutomationElement option = null;
            WaitUntil(() => (option = list.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, item)).Cast<AutomationElement>()
                .FirstOrDefault(o => o.Current.ControlType == ControlType.ListItem)) != null, 10, item + " in " + listId);
            ((SelectionItemPattern)option.GetCurrentPattern(SelectionItemPattern.Pattern)).Select();
        }

        /// <summary>
        /// Edits the cell under column <paramref name="header"/> of the row whose first column reads <paramref name="firstCell"/>
        /// as a user does in a grid that edits on F2: clicks the cell, presses F2, puts <paramref name="text"/> in the
        /// editing box and presses Enter, so the grid's own commit and CellValueChanged run.
        /// </summary>
        public void EditCell(string gridId, string firstCell, string header, string text)
        {
            AutomationElement row = TreeWalker.ControlViewWalker.GetParent(FindRowCell(gridId, firstCell));
            AutomationElement cell = row.FindAll(TreeScope.Children, Condition.TrueCondition).Cast<AutomationElement>()
                .First(c => c.Current.Name.StartsWith(header + " ", StringComparison.Ordinal));
            ClickAt(cell);
            Press(VK_F2);
            AutomationElement box = null;
            WaitUntil(() => (box = AutomationElement.FocusedElement) != null && box.Current.ControlType == ControlType.Edit, 10, "the editing box of " + header);
            ((ValuePattern)box.GetCurrentPattern(ValuePattern.Pattern)).SetValue(text);
            Press(VK_RETURN);
        }

        /// <summary>Right-clicks the cell under column <paramref name="header"/> that reads <paramref name="value"/>, for a row whose first column does not tell it apart.</summary>
        public void RightClickCell(string gridId, string header, string value)
        {
            Snap("rightclick-" + value);
            ClickAt(FindCell(gridId, header, value), right: true);
        }

        /// <summary>Clicks the cell under column <paramref name="header"/> that reads <paramref name="value"/>.</summary>
        public void ClickCell(string gridId, string header, string value) => ClickAt(FindCell(gridId, header, value));

        /// <summary>Clicks the header of column <paramref name="header"/>, which sorts a grid by it.</summary>
        public void ClickColumnHeader(string gridId, string header)
        {
            AutomationElement grid = ById(gridId);
            AutomationElement cell = null;
            WaitUntil(() => (cell = grid.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, header)).Cast<AutomationElement>().FirstOrDefault()) != null, 20, "the 「" + header + "」 column header");
            ClickAt(cell);
        }

        /// <summary>The items of the 右鍵選單 on screen, once it shows.</summary>
        public List<string> MenuNames()
        {
            List<string> names = null;
            WaitUntil(() => (names = MenuItems().Select(e => e.Current.Name).ToList()).Count > 0, 20, "a 右鍵選單");
            return names;
        }

        /// <summary>Closes the 右鍵選單 on screen without choosing anything.</summary>
        public void CloseMenu() => Press(VK_ESCAPE);

        /// <summary>Whether grid <paramref name="gridId"/> shows <paramref name="value"/> under column <paramref name="header"/>.</summary>
        public bool HasCell(string gridId, string header, string value) => CellsUnder(gridId, header).Any(c => CellValue(c) == value);

        AutomationElement FindCell(string gridId, string header, string value)
        {
            AutomationElement cell = null;
            WaitUntil(() => (cell = CellsUnder(gridId, header).FirstOrDefault(c => CellValue(c) == value)) != null, 30, value + " under " + header + " in " + gridId);
            return cell;
        }

        IEnumerable<AutomationElement> CellsUnder(string gridId, string header)
        {
            return ById(gridId).FindAll(TreeScope.Children, Condition.TrueCondition).Cast<AutomationElement>()
                .SelectMany(row => row.FindAll(TreeScope.Children, Condition.TrueCondition).Cast<AutomationElement>())
                .Where(c => c.Current.Name.StartsWith(header + " ", StringComparison.Ordinal));
        }

        static string CellValue(AutomationElement cell) => cell.TryGetCurrentPattern(ValuePattern.Pattern, out object v) ? ((ValuePattern)v).Current.Value : null;

        /// <summary>SongMgr's own window titled <paramref name="title"/> (a Form of its own, not a MessageBox).</summary>
        AutomationElement OwnWindow(string title)
        {
            AutomationElement window = null;
            WaitUntil(() => (window = TopWindows().SelectMany(w => new[] { w }.Concat(w.FindAll(TreeScope.Children, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Window)).Cast<AutomationElement>()))
                .FirstOrDefault(w => w.Current.Name == title)) != null, 20, "the 「" + title + "」 window");
            return window;
        }

        /// <summary>Puts <paramref name="text"/> in the box <paramref name="boxId"/> of SongMgr's window <paramref name="title"/>.</summary>
        public void TypeInWindow(string title, string boxId, string text)
        {
            AutomationElement box = OwnWindow(title).FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.AutomationIdProperty, boxId));
            ((ValuePattern)box.GetCurrentPattern(ValuePattern.Pattern)).SetValue(text);
        }

        /// <summary>Clicks the button <paramref name="button"/> of SongMgr's window <paramref name="title"/> with the mouse.</summary>
        public void ClickInWindow(string title, string button)
        {
            Snap("window-" + title + "-" + button);
            ClickAt(ByName(OwnWindow(title), button, ControlType.Button), foreground: false);
        }

        /// <summary>The text of the control <paramref name="id"/> in SongMgr's window <paramref name="title"/>.</summary>
        public string WindowText(string title, string id)
        {
            AutomationElement e = OwnWindow(title).FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.AutomationIdProperty, id));
            return e == null ? null : e.Current.Name;
        }

        /// <summary>Whether SongMgr's window <paramref name="title"/> is open.</summary>
        public bool WindowShown(string title) => TopWindows().SelectMany(w => new[] { w }.Concat(w.FindAll(TreeScope.Children, new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Window)).Cast<AutomationElement>()))
            .Any(w => w.Current.Name == title);

        AutomationElement FindRowCell(string gridId, string firstCell)
        {
            AutomationElement grid = ById(gridId);
            AutomationElement cell = null;
            WaitUntil(() =>
            {
                foreach (AutomationElement row in grid.FindAll(TreeScope.Children, Condition.TrueCondition))
                {
                    var cells = row.FindAll(TreeScope.Children, Condition.TrueCondition);
                    if (cells.Count > 1 && cells[1].TryGetCurrentPattern(ValuePattern.Pattern, out object v) && ((ValuePattern)v).Current.Value == firstCell)
                    {
                        cell = cells[1];
                        return true;
                    }
                }
                return false;
            }, 30, "row " + firstCell + " in " + gridId);

            // UI Automation has no way to select a DataGridView row, so the caller clicks it like a user.
            return cell;
        }

        // MainTabControl's first tabs, in MainForm.Designer.cs order; SongMgr never hides these. (UI Automation lists
        // only the selected tab and those after it, so it cannot tell a tab's index.)
        static readonly string[] MainTabs = { "歌庫查詢", "加歌頁面", "歌手管理", "歌庫設定", "歌庫維護", "錢櫃資料", "程式設定" };

        /// <summary>Selects one of the main tabs and waits until it is the one on show.</summary>
        public void GoToTab(string name)
        {
            int index = Array.IndexOf(MainTabs, name);
            if (index < 0) throw new InvalidOperationException("not a fixed main tab: " + name);
            MoveTabTo(ById("MainTabControl"), index, name);
        }

        /// <summary>
        /// Moves the main tab control one tab towards <paramref name="name"/> with Ctrl+PageDown / Ctrl+PageUp, as a
        /// user can; the caller repeats until it gets there. UI Automation's TabItem cannot be used to pick a tab here.
        /// </summary>
        void SelectTab(string name)
        {
            AutomationElement tabs = ById("MainTabControl");
            int index = Array.IndexOf(MainTabs, name);
            if (index < 0) throw new InvalidOperationException("not a fixed main tab: " + name);
            int current = (int)SendMessage(new IntPtr(tabs.Current.NativeWindowHandle), TCM_GETCURSEL, IntPtr.Zero, IntPtr.Zero);
            tabLog.Add("tab " + current + " -> " + index);
            if (current == index) return;

            tabs.SetFocus();
            byte key = (byte)(current < index ? VK_NEXT : VK_PRIOR);
            keybd_event(VK_CONTROL, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, 0, IntPtr.Zero);
            keybd_event(key, 0, KEYEVENTF_KEYUP, IntPtr.Zero);
            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, IntPtr.Zero);
        }

        /// <param name="foreground">Bring the main window to the front first; not for a 右鍵選單, which would close.</param>
        void ClickAt(AutomationElement target, bool right = false, bool foreground = true)
        {
            IntPtr previous = SetThreadDpiAwarenessContext(new IntPtr(-4)); // per-monitor v2: same pixels as the bounding rectangle
            try
            {
                if (foreground) SetForegroundWindow(new IntPtr(main.Current.NativeWindowHandle));
                System.Windows.Rect r = target.Current.BoundingRectangle;
                SetCursorPos((int)(r.X + r.Width / 2), (int)(r.Y + r.Height / 2));
                Thread.Sleep(150);
                mouse_event(right ? MOUSEEVENTF_RIGHTDOWN : MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
                mouse_event(right ? MOUSEEVENTF_RIGHTUP : MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
            }
            finally
            {
                SetThreadDpiAwarenessContext(previous);
            }
        }

        public static void WaitUntil(Func<bool> done, int seconds, string what)
        {
            var sw = Stopwatch.StartNew();
            while (true)
            {
                try
                {
                    if (done()) return;
                }
                catch (ElementNotAvailableException) { }
                catch (COMException) { } // SongMgr's UI thread was busy; ask again
                if (sw.Elapsed.TotalSeconds > seconds) throw new TimeoutException("Gave up waiting for " + what + " after " + seconds + " s");
                Thread.Sleep(250);
            }
        }

        public void Dispose()
        {
            try
            {
                if (process != null && !process.HasExited)
                {
                    Snap("end");
                    process.CloseMainWindow();
                    if (!process.WaitForExit(10000)) process.Kill();
                    process.WaitForExit();
                }
            }
            finally
            {
                process?.Dispose();
                KeepEvidence();
                try { TestEnv.DeleteDir(Root); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }

        /// <summary>Copies the 歌庫, 設定檔 and backups the program left in the sandbox to <see cref="EvidenceDir"/>.</summary>
        void KeepEvidence()
        {
            if (EvidenceDir == null) return;
            try
            {
                Directory.CreateDirectory(EvidenceDir);
                foreach (string f in new[] { Database, SettingsPath })
                {
                    if (File.Exists(f)) File.Copy(f, Path.Combine(EvidenceDir, Path.GetFileName(f)), true);
                }
                string backup = Path.Combine(AppDir, "SongMgr", "Backup");
                if (Directory.Exists(backup)) CopyDir(backup, Path.Combine(EvidenceDir, "Backup"));
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        const int MOUSEEVENTF_LEFTDOWN = 0x02, MOUSEEVENTF_LEFTUP = 0x04, MOUSEEVENTF_RIGHTDOWN = 0x08, MOUSEEVENTF_RIGHTUP = 0x10, TCM_GETCURSEL = 0x130B, KEYEVENTF_KEYUP = 0x2;
        const byte VK_RETURN = 0x0D, VK_CONTROL = 0x11, VK_PRIOR = 0x21, VK_NEXT = 0x22, VK_HOME = 0x24, VK_DOWN = 0x28, VK_F2 = 0x71, VK_ESCAPE = 0x1B;
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);
        [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr hWnd, out int pid);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder name, int max);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr hWnd, System.Text.StringBuilder text, int max);
        const int WM_COMMAND = 0x111, BM_CLICK = 0xF5, IDOK = 1, IDYES = 6, IDNO = 7;
        [DllImport("user32.dll")] static extern void keybd_event(byte key, byte scan, int flags, IntPtr extra);
        [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] static extern void mouse_event(int flags, int dx, int dy, int data, IntPtr extra);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    }
}
