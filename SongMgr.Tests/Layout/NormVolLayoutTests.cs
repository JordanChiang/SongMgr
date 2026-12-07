using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using CrazyKTV_SongMgr;
using Xunit;

namespace SongMgr.Tests.Layout
{
    /// <summary>
    /// The 音量正規化 tab at Windows scalings other than 100%. The tab is built in code after MainForm's own DPI
    /// auto-scaling, so its fonts follow the Windows scaling but nothing scales its sizes for it.
    ///
    /// The tests run at 96 DPI and emulate the scaling: a point font at 150% is 1.5 times the pixels, which at 96 DPI
    /// is a font 1.5 times the size. Then, as MainUIScale_UIScale does when the program's 界面縮放 is on or when the
    /// window would not fit the screen (1024x768 at 150% is taller than a 1080p screen, so it shrinks by 1/1.5), every
    /// control's location, size and font is scaled once more, parent first.
    /// </summary>
    public class NormVolLayoutTests
    {
        public static IEnumerable<object[]> Scalings => new[]
        {
            new object[] { "100%", 1f, 1f },
            new object[] { "Windows 125%, shrunk to fit", 1.25f, 1 / 1.25f },
            new object[] { "Windows 150%", 1.5f, 1f },
            new object[] { "Windows 150%, shrunk to fit", 1.5f, 1 / 1.5f },
            new object[] { "Windows 175%", 1.75f, 1f },
            new object[] { "界面縮放 150%", 1f, 1.5f },
            new object[] { "界面縮放 67%", 1f, 96f / 144 },
        };

        [Theory]
        [MemberData(nameof(Scalings))]
        public void Every_control_shows_its_text_and_none_overlap(string label, float windowsScale, float uiScale)
        {
            OnStaThread(() =>
            {
                NormVolView view = new NormVolView("50");
                view.Grid.Rows.Add("國語", "晴天", "周杰倫", "1", "100", "92", "100001", @"D:\KTV\", "晴天.mkv", "1", "");

                using (Form form = Host(view, windowsScale, uiScale))
                {
                    Snap(form, label);
                    var problems = new List<string>();

                    foreach (Button b in new[] { view.Search, view.Start, view.Cancel, view.Write })
                    {
                        foreach (string text in ButtonTexts(b))
                        {
                            int need = TextRenderer.MeasureText(text, b.Font).Width + b.Font.Height / 4;
                            if (b.Width < need) problems.Add($"{b.Name} 「{text}」 needs {need}px, has {b.Width}");
                        }
                        if (b.Height < b.Font.Height + 4) problems.Add($"{b.Name} height {b.Height} < font {b.Font.Height}");
                    }

                    foreach (Control c in new Control[] { view.BaseVolTitle, view.BaseVol, view.FastMode })
                    {
                        Size need = c.GetPreferredSize(Size.Empty);
                        if (c.Width < need.Width || c.Height < need.Height) problems.Add($"{c.Name} {c.Size} < preferred {need}");
                    }

                    int widestItem = view.SearchType.Items.Cast<object>().Max(i => TextRenderer.MeasureText(i.ToString(), view.SearchType.Font).Width);
                    if (view.SearchType.Width < widestItem + SystemInformation.VerticalScrollBarWidth)
                        problems.Add($"{view.SearchType.Name} width {view.SearchType.Width} < item {widestItem} + arrow");
                    if (view.Keyword.Width < view.Keyword.Font.Height * 6) problems.Add($"{view.Keyword.Name} width {view.Keyword.Width} is too narrow");
                    if (view.Keyword.Height < view.Keyword.PreferredHeight) problems.Add($"{view.Keyword.Name} height {view.Keyword.Height} < {view.Keyword.PreferredHeight}");
                    if (view.Status.Height < view.Status.Font.Height) problems.Add($"{view.Status.Name} height {view.Status.Height} < font {view.Status.Font.Height}");

                    Font header = view.Grid.ColumnHeadersDefaultCellStyle.Font;
                    if (Math.Abs(header.Size - view.Grid.Font.Size) > 0.01) problems.Add($"column headers {header.Size}pt, cells {view.Grid.Font.Size}pt");
                    foreach (DataGridViewColumn col in view.Grid.Columns.Cast<DataGridViewColumn>().Where(c => c.Visible))
                    {
                        int need = TextRenderer.MeasureText(col.HeaderText, header).Width;
                        if (col.Width < need) problems.Add($"column 「{col.HeaderText}」 needs {need}px, has {col.Width}");
                    }
                    if (view.Grid.Rows[0].Height < view.Grid.Font.Height) problems.Add($"row height {view.Grid.Rows[0].Height} < font {view.Grid.Font.Height}");
                    if (view.Grid.ColumnHeadersHeight < header.Height) problems.Add($"header height {view.Grid.ColumnHeadersHeight} < font {header.Height}");

                    // Everything inside the tab, nothing on top of anything else.
                    Rectangle page = view.Page.ClientRectangle;
                    Control[] parts = { view.SearchType, view.Keyword, view.Search, view.BaseVolTitle, view.BaseVol, view.FastMode,
                                        view.Status, view.Grid, view.Log, view.Start, view.Cancel, view.Write };
                    var rects = parts.ToDictionary(c => c, c => view.Page.RectangleToClient(c.RectangleToScreen(c.ClientRectangle)));
                    foreach (var r in rects)
                        if (!page.Contains(r.Value)) problems.Add($"{r.Key.Name} {r.Value} is outside the tab {page}");
                    for (int i = 0; i < parts.Length; i++)
                        for (int j = i + 1; j < parts.Length; j++)
                            if (rects[parts[i]].IntersectsWith(rects[parts[j]])) problems.Add($"{parts[i].Name} {rects[parts[i]]} overlaps {parts[j].Name} {rects[parts[j]]}");

                    if (view.Grid.Height < view.Grid.Font.Height * 5) problems.Add($"grid only {view.Grid.Height}px tall");

                    Assert.True(problems.Count == 0, label + ":\n" + string.Join("\n", problems));
                }
            });
        }

        static IEnumerable<string> ButtonTexts(Button b)
        {
            if (b.Name == "NormVol_Start_Button") return new[] { "開始分析", "停止分析" };
            if (b.Name == "NormVol_Cancel_Button") return new[] { "取消", "暫停分析", "繼續分析" };
            return new[] { b.Text };
        }

        /// <summary>The tab in a main-window-sized form, scaled as described on the class, shown off screen.</summary>
        static Form Host(NormVolView view, float windowsScale, float uiScale)
        {
            Form form = new Form
            {
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.Manual,
                Location = new Point(-20000, -20000),
                ShowInTaskbar = false,
                Font = new Font("微軟正黑體", 12F, FontStyle.Regular, GraphicsUnit.Point, 136),
                // MainForm.Designer.cs ClientSize; the designer's own controls are DPI auto-scaled with the form.
                ClientSize = new Size((int)(1008 * windowsScale), (int)(729 * windowsScale)),
            };
            TabControl tabs = new TabControl { Dock = DockStyle.Fill };
            tabs.TabPages.Add(view.Page);
            form.Controls.Add(tabs);

            // Windows scaling: only the fonts grow, the tab's own sizes are whatever it makes of them.
            foreach (Control c in Descendants(form).Prepend(form)) c.Font = Scaled(c.Font, windowsScale);

            if (uiScale != 1)
            {
                // MainUIScale_UIScale: the form, then each control's location, size and font, parent before child.
                form.ClientSize = new Size((int)(form.ClientSize.Width * uiScale), (int)(form.ClientSize.Height * uiScale));
                form.Font = Scaled(form.Font, uiScale);
                foreach (Control c in Descendants(form))
                {
                    c.Location = new Point((int)(c.Location.X * uiScale), (int)(c.Location.Y * uiScale));
                    c.Size = new Size((int)(c.Size.Width * uiScale), (int)(c.Size.Height * uiScale));
                    c.Font = Scaled(c.Font, uiScale);
                }
            }

            form.Show();
            form.PerformLayout();
            Application.DoEvents();
            return form;
        }

        static Font Scaled(Font f, float by) => new Font(f.FontFamily, f.Size * by, f.Style, GraphicsUnit.Point, f.GdiCharSet);

        static IEnumerable<Control> Descendants(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                yield return c;
                foreach (Control d in Descendants(c)) yield return d;
            }
        }

        /// <summary>With SONGMGR_E2E_EVIDENCE set, a picture of the tab in that folder.</summary>
        static void Snap(Form form, string label)
        {
            string root = Environment.GetEnvironmentVariable("SONGMGR_E2E_EVIDENCE");
            if (string.IsNullOrEmpty(root)) return;
            string dir = Path.Combine(root, "normvol-layout");
            Directory.CreateDirectory(dir);
            using (Bitmap bmp = new Bitmap(form.Width, form.Height))
            {
                form.DrawToBitmap(bmp, new Rectangle(Point.Empty, form.Size));
                string safe = new string(label.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c).ToArray());
                bmp.Save(Path.Combine(dir, safe + ".png"));
            }
        }

        static void OnStaThread(Action action)
        {
            Exception failure = null;
            Thread t = new Thread(() =>
            {
                try { action(); }
                catch (Exception e) { failure = e; }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join();
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }
}
