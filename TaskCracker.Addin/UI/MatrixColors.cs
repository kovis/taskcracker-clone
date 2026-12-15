using System.Drawing;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Colors from MatrixViewControl.MatrixColorSettings / Office2013 renderers (v2.3)
    /// plus TaskCracker importance item tints matching screenshots.
    /// </summary>
    internal static class MatrixColors
    {
        // Row area gradients (High / Medium / Low) — MatrixColorSettings ctor
        public static readonly Color High1 = Color.FromArgb(255, 198, 198);
        public static readonly Color High2 = Color.FromArgb(255, 243, 201);
        public static readonly Color Normal1 = Color.FromArgb(255, 250, 113);
        public static readonly Color Normal2 = Color.FromArgb(237, 255, 181);
        public static readonly Color Low1 = Color.FromArgb(194, 247, 194);
        public static readonly Color Low2 = Color.FromArgb(110, 211, 147);

        // Default MatrixColorSettings item blues (alpha 180) — used as Medium base
        public static readonly Color ItemBlue = Color.FromArgb(225, 242, 250);
        public static readonly Color ItemBlueOver = Color.FromArgb(234, 246, 252);
        public static readonly Color ItemBlueBorder = Color.FromArgb(164, 198, 222);

        // Importance-tinted chips (screenshot parity)
        public static readonly Color HighItem = Color.FromArgb(249, 194, 194);
        public static readonly Color HighItemOver = Color.FromArgb(251, 212, 212);
        public static readonly Color HighItemBorder = Color.FromArgb(213, 114, 114);

        public static readonly Color NormalItem = ItemBlue;
        public static readonly Color NormalItemOver = ItemBlueOver;
        public static readonly Color NormalItemBorder = ItemBlueBorder;

        public static readonly Color LowItem = Color.FromArgb(223, 243, 187);
        public static readonly Color LowItemOver = Color.FromArgb(233, 247, 208);
        public static readonly Color LowItemBorder = Color.FromArgb(156, 181, 110);

        public static readonly Color SelectionBorder = Color.FromArgb(0, 120, 215);
        public static readonly Color OverdueText = Color.Red;
        public static readonly Color Text = Color.FromArgb(40, 40, 40);
        public static readonly Color HeaderBack = Color.FromArgb(248, 248, 248);
        // Original Office2013 matrix separators — light single-pixel hairlines
        public static readonly Color GridLine = Color.FromArgb(220, 220, 220);
        public static readonly Color TodayHeader = Color.FromArgb(255, 250, 220);
        public static readonly Color OverdueHeader = Color.FromArgb(253, 233, 233);
        public static readonly Color EarlierHeader = Color.FromArgb(245, 245, 245);

        // Original filter swatches: A red, B yellow, C green, D blue, Projects purple
        public static readonly Color CatA = Color.FromArgb(220, 60, 60);
        public static readonly Color CatB = Color.FromArgb(230, 200, 40);
        public static readonly Color CatC = Color.FromArgb(60, 160, 70);
        public static readonly Color CatD = Color.FromArgb(40, 120, 200);
        public static readonly Color CatProjects = Color.FromArgb(140, 80, 180);

        public static readonly Color AccentHigh = Color.FromArgb(200, 60, 60);
        public static readonly Color AccentNormal = Color.FromArgb(50, 110, 190);
        public static readonly Color AccentLow = Color.FromArgb(60, 150, 80);

        public static readonly Color ChromeBack = Color.White;
        public static readonly Color FunnelIdle = Color.FromArgb(236, 236, 236);
        public static readonly Color FunnelActive = Color.FromArgb(200, 220, 255);
    }
}
