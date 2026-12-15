using System.Drawing;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Light palette from MatrixViewControl.MatrixColorSettings / Office2013 (v2.3).
    /// Dark palette tuned for Classic Outlook dark gray chrome (~#454545).
    /// </summary>
    internal static class MatrixColors
    {
        static bool Dark
        {
            get
            {
                try { return AppSettings.Inst.UseDarkTheme; }
                catch { return false; }
            }
        }

        // Row area gradients (High / Medium / Low)
        public static Color High1 { get { return Dark ? Color.FromArgb(90, 45, 45) : Color.FromArgb(255, 198, 198); } }
        public static Color High2 { get { return Dark ? Color.FromArgb(95, 75, 40) : Color.FromArgb(255, 243, 201); } }
        public static Color Normal1 { get { return Dark ? Color.FromArgb(85, 75, 30) : Color.FromArgb(255, 250, 113); } }
        public static Color Normal2 { get { return Dark ? Color.FromArgb(55, 80, 45) : Color.FromArgb(237, 255, 181); } }
        public static Color Low1 { get { return Dark ? Color.FromArgb(40, 75, 50) : Color.FromArgb(194, 247, 194); } }
        public static Color Low2 { get { return Dark ? Color.FromArgb(35, 70, 55) : Color.FromArgb(110, 211, 147); } }

        public static Color ItemBlue { get { return Dark ? Color.FromArgb(45, 70, 90) : Color.FromArgb(225, 242, 250); } }
        public static Color ItemBlueOver { get { return Dark ? Color.FromArgb(55, 85, 110) : Color.FromArgb(234, 246, 252); } }
        public static Color ItemBlueBorder { get { return Dark ? Color.FromArgb(80, 120, 150) : Color.FromArgb(164, 198, 222); } }

        public static Color HighItem { get { return Dark ? Color.FromArgb(100, 55, 55) : Color.FromArgb(249, 194, 194); } }
        public static Color HighItemOver { get { return Dark ? Color.FromArgb(120, 65, 65) : Color.FromArgb(251, 212, 212); } }
        public static Color HighItemBorder { get { return Dark ? Color.FromArgb(180, 90, 90) : Color.FromArgb(213, 114, 114); } }

        public static Color NormalItem { get { return ItemBlue; } }
        public static Color NormalItemOver { get { return ItemBlueOver; } }
        public static Color NormalItemBorder { get { return ItemBlueBorder; } }

        public static Color LowItem { get { return Dark ? Color.FromArgb(50, 80, 45) : Color.FromArgb(223, 243, 187); } }
        public static Color LowItemOver { get { return Dark ? Color.FromArgb(60, 95, 55) : Color.FromArgb(233, 247, 208); } }
        public static Color LowItemBorder { get { return Dark ? Color.FromArgb(100, 140, 80) : Color.FromArgb(156, 181, 110); } }

        public static Color SelectionBorder { get { return Dark ? Color.FromArgb(80, 160, 255) : Color.FromArgb(0, 120, 215); } }
        public static Color OverdueText { get { return Dark ? Color.FromArgb(255, 120, 120) : Color.Red; } }
        public static Color Text { get { return Dark ? Color.FromArgb(230, 230, 230) : Color.FromArgb(40, 40, 40); } }
        public static Color HeaderText { get { return Dark ? Color.FromArgb(210, 210, 210) : Color.FromArgb(50, 50, 50); } }
        public static Color HeaderTextWip { get { return Dark ? Color.FromArgb(255, 140, 140) : Color.FromArgb(180, 40, 40); } }
        public static Color HeaderBack { get { return Dark ? Color.FromArgb(55, 55, 55) : Color.FromArgb(248, 248, 248); } }
        public static Color GridLine { get { return Dark ? Color.FromArgb(70, 70, 70) : Color.FromArgb(220, 220, 220); } }
        public static Color TodayHeader { get { return Dark ? Color.FromArgb(75, 70, 45) : Color.FromArgb(255, 250, 220); } }
        public static Color OverdueHeader { get { return Dark ? Color.FromArgb(85, 50, 50) : Color.FromArgb(253, 233, 233); } }
        public static Color EarlierHeader { get { return Dark ? Color.FromArgb(58, 58, 58) : Color.FromArgb(245, 245, 245); } }

        public static Color EisenhowerDo { get { return Dark ? Color.FromArgb(90, 45, 45) : Color.FromArgb(255, 220, 220); } }
        public static Color EisenhowerSchedule { get { return Dark ? Color.FromArgb(80, 70, 40) : Color.FromArgb(255, 245, 200); } }
        public static Color EisenhowerDelegate { get { return Dark ? Color.FromArgb(40, 70, 50) : Color.FromArgb(220, 240, 220); } }
        public static Color EisenhowerEliminate { get { return Dark ? Color.FromArgb(40, 50, 75) : Color.FromArgb(220, 230, 245); } }

        public static Color CanceledItem { get { return Dark ? Color.FromArgb(90, 50, 50) : Color.FromArgb(249, 194, 194); } }

        // Category accents stay vivid in both themes
        public static readonly Color CatA = Color.FromArgb(220, 60, 60);
        public static readonly Color CatB = Color.FromArgb(230, 200, 40);
        public static readonly Color CatC = Color.FromArgb(60, 160, 70);
        public static readonly Color CatD = Color.FromArgb(40, 120, 200);
        public static readonly Color CatProjects = Color.FromArgb(140, 80, 180);

        public static Color AccentHigh { get { return Dark ? Color.FromArgb(230, 100, 100) : Color.FromArgb(200, 60, 60); } }
        public static Color AccentNormal { get { return Dark ? Color.FromArgb(100, 160, 230) : Color.FromArgb(50, 110, 190); } }
        public static Color AccentLow { get { return Dark ? Color.FromArgb(100, 190, 120) : Color.FromArgb(60, 150, 80); } }

        public static Color ChromeBack { get { return Dark ? Color.FromArgb(69, 69, 69) : Color.FromArgb(245, 245, 245); } }
        public static Color PaneBack { get { return Dark ? Color.FromArgb(50, 50, 50) : Color.White; } }
        public static Color FilterBack { get { return Dark ? Color.FromArgb(58, 58, 58) : Color.FromArgb(250, 250, 250); } }
        public static Color FunnelIdle { get { return Dark ? Color.FromArgb(80, 80, 80) : Color.FromArgb(236, 236, 236); } }
        public static Color FunnelActive { get { return Dark ? Color.FromArgb(55, 85, 130) : Color.FromArgb(200, 220, 255); } }
        public static Color ButtonBorder { get { return Dark ? Color.FromArgb(110, 110, 110) : Color.FromArgb(200, 200, 200); } }
        public static Color ViewBtnOff { get { return Dark ? Color.FromArgb(62, 62, 62) : Color.FromArgb(250, 250, 250); } }
        public static Color ViewBtnOn { get { return Dark ? Color.FromArgb(120, 100, 40) : Color.FromArgb(255, 242, 157); } }
        public static Color ViewBtnBorderOff { get { return Dark ? Color.FromArgb(100, 100, 100) : Color.FromArgb(180, 180, 180); } }
        public static Color ViewBtnBorderOn { get { return Dark ? Color.FromArgb(200, 170, 60) : Color.FromArgb(200, 170, 60); } }
        public static Color ViewBtnHover { get { return Dark ? Color.FromArgb(95, 85, 50) : Color.FromArgb(255, 250, 200); } }
        public static Color ViewBtnDown { get { return Dark ? Color.FromArgb(110, 95, 45) : Color.FromArgb(255, 235, 140); } }
        public static Color SearchBack { get { return Dark ? Color.FromArgb(40, 40, 40) : Color.White; } }
        public static Color StatusText { get { return Dark ? Color.FromArgb(180, 180, 180) : Color.FromArgb(70, 70, 70); } }
        public static Color Link { get { return Dark ? Color.FromArgb(120, 180, 255) : Color.FromArgb(0, 102, 204); } }
        public static Color ScrollTrack { get { return Dark ? Color.FromArgb(40, 255, 255, 255) : Color.FromArgb(40, 0, 0, 0); } }
        public static Color ScrollThumb { get { return Dark ? Color.FromArgb(160, 140, 140, 140) : Color.FromArgb(160, 180, 180, 180); } }
        public static Color ScrollThumbHot { get { return Dark ? Color.FromArgb(200, 180, 180, 180) : Color.FromArgb(200, 120, 120, 120); } }
        public static Color LabelFg { get { return Text; } }
    }
}
