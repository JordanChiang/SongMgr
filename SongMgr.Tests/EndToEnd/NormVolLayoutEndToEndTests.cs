using System.Collections.Generic;
using System.Linq;
using Xunit;

namespace SongMgr.Tests.EndToEnd
{
    /// <summary>
    /// The 音量正規化 tab in the running program with 界面縮放 on, which scales every control after the tab is built
    /// (as the program also does by itself when a scaled Windows makes the window too big for the screen). Each control
    /// has to stay inside the window and clear of the others. Text fitting inside its control is checked by
    /// Layout.NormVolLayoutTests; here the screenshot shows it.
    /// </summary>
    [Trait("Category", "EndToEnd")]
    public class NormVolLayoutEndToEndTests
    {
        static readonly string[] Parts =
        {
            "NormVol_SearchType_ComboBox", "NormVol_Singer_TextBox", "NormVol_Search_Button", "NormVol_BaseVol_TextBox",
            "NormVol_FastMode_CheckBox", "NormVol_DataGridView", "NormVol_Log_TextBox",
            "NormVol_Start_Button", "NormVol_Cancel_Button", "NormVol_Write_Button",
        };

        // MainCfgUIScale values: "4" is 125%, "1" is 67% (a 1024x768 window at 150% would not fit a 1080p screen).
        [DesktopTheory]
        [InlineData("4")]
        [InlineData("1")]
        public void 音量正規化_controls_stay_inside_the_window_when_the_UI_is_scaled(string uiScale)
        {
            using (var app = new AppSession("normvol" + uiScale))
            {
                app.WriteSettings(6, ("MainCfgEnableUIScale", "True"), ("MainCfgUIScale", uiScale), ("MainCfgUIFont", "微軟正黑體"));
                app.Start();
                app.ShowTab("音量正規化", "NormVol_Search_Button");
                app.Snap("音量正規化");

                System.Windows.Rect window = app.WindowBounds;
                var rects = Parts.ToDictionary(id => id, app.Bounds);
                var problems = new List<string>();
                foreach (var r in rects)
                {
                    if (r.Value.IsEmpty || r.Value.Width < 1 || r.Value.Height < 1) problems.Add(r.Key + " is not shown");
                    else if (!window.Contains(r.Value)) problems.Add($"{r.Key} {r.Value} is outside the window {window}");
                }
                for (int i = 0; i < Parts.Length; i++)
                    for (int j = i + 1; j < Parts.Length; j++)
                    {
                        System.Windows.Rect overlap = System.Windows.Rect.Intersect(rects[Parts[i]], rects[Parts[j]]);
                        if (!overlap.IsEmpty && overlap.Width > 0 && overlap.Height > 0) problems.Add($"{Parts[i]} overlaps {Parts[j]}");
                    }
                Assert.True(problems.Count == 0, string.Join("\n", problems));
            }
        }
    }
}
