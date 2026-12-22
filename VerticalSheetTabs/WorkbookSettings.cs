using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace VerticalSheetTabs
{
    public enum TabMode
    {
        HorizontalOnly, // A
        Both            // C
    }

    // How a selected folder or sheet looks.
    public enum SelectStyle
    {
        Standard,   // Excel's own look: white, with a thin border and (the active sheet) an underline
        DoubleFrame, // a shadow, a double frame and, on the active sheet, a triangle at each end
        FrostedGlass, // a pane of frosted glass whose edges glow from inside
        GlossyGlass,  // a pane of glass with a reflection on its upper half
        FrostedGlass2, // frosted glass tinted with the row's color
        Inset,         // pressed in: a darker body with a shadow inside its upper and left edges
        Stripes,       // diagonal stripes with an outline
        Crystal        // diagonal cut faces: a light one and a dark one, the light color fading out into the dark one
    }

    // The mark of the active sheet, drawn with every look of SelectStyle.
    public enum ActiveMarker
    {
        None,
        Underline, // a line under the name
        Triangle,  // a small triangle at each end
        EdgeBars,  // a thick bar at each end
        CheckBadge // a round check mark at the left of the name
    }

    // The small marks drawn at the right end of a row; each one is shown only when it is chosen.
    [Flags]
    public enum BadgeKinds
    {
        None = 0,
        Error = 1, // the sheet has formulas that show an error (#REF!, #DIV/0!, ...)
        Memo = 2,  // the sheet has notes or comments
        Protect = 4, // the sheet is protected
        Progress = 8 // the progress of the sheet (not started, in progress, done), set by the user
    }

    // Where a sheet goes in the window when the comment list's "go to the cell" is used.
    public enum CommentJump
    {
        Center,    // the cell is centered in the visible rows and columns (as far as possible)
        TopLeft,   // Excel's own: the cell is at the top left
        TopCenter  // the row is the first one shown, the column is centered
    }

    // How the first width of the vertical tabs is given: by half-width characters or by pixels (each keeps its own value).
    public enum InitialWidthMode
    {
        Chars,
        Px
    }

    public enum TabSide
    {
        Left,
        Right
    }

    // The settings of one window. Two of them belong to the workbook, stored as custom document properties:
    //   VTab.Width    (number)  pane content width in device-independent pixels (96 dpi)
    //   VTab.NameRule (string)  "On" / "Off"
    // The others (the display mode, the side, the looks, the animations, the badges) belong to the PC: see PcSettings. The
    // properties with those names that older versions wrote into the workbook are ignored, and deleted when it is saved.
    public class WorkbookSettings
    {
        public const string ModeName = "VTab.Mode";
        public const string SideName = "VTab.Side";
        public const string WidthName = "VTab.Width";
        public const string OutlineName = "VTab.Outline";           // string "On" / "Off"
        public const string OutlineLevelName = "VTab.OutlineLevel"; // number 1..9
        public const string NameRuleName = "VTab.NameRule";         // string "On" / "Off"
        public const string WobbleName = "VTab.Wobble";       // string "None" / "Shake" / "Wobble" / "Jelly" / "Bounce" / "Pulse" / "Swing" / "Random" (default "None")
        public const string WobbleAmpName = "VTab.WobbleAmp"; // number, percent (40 to 200, default 100)
        public const string WobbleDurName = "VTab.WobbleDur"; // number, milliseconds (300 to 1200, default 600)
        public const string WobbleSoundName = "VTab.WobbleSound";   // string "On" / "Off" (default "Off")
        public const string WobbleVolumeName = "VTab.WobbleVolume"; // number 0 to 100 (default 60)
        public const string DoneAnimName = "VTab.DoneAnim";       // string "On" / "Off" (default "On"; the burst when a sheet is marked done)
        public const string RowAnimName = "VTab.RowAnim";         // string "On" / "Off" (default "On"; the add and delete animation of the rows)
        public const string WobbleSampleStyleName = "VTab.WobbleSampleStyle"; // string "On" / "Off" (default "Off")
        public const string ActiveMarkerName = "VTab.ActiveMarker"; // string "None" / "Underline" / "Triangle" / "EdgeBars" / "CheckBadge" (default "Underline")
        public const string BadgesName = "VTab.Badges";           // string "None", or "Error", "Memo", "Protect" joined by commas (default "None")
        public const string SelectStyleName = "VTab.SelectStyle";   // string "Standard" / "DoubleFrame" / "FrostedGlass" / "GlossyGlass" / "FrostedGlass2" / "Inset" / "Stripes" / "Crystal"

        // Office.MsoDocProperties values.
        private const int PropTypeNumber = 1;
        private const int PropTypeString = 4;

        // The workbook was saved by an older version in the "vertical only" mode (VTab.Mode = "B"): its horizontal tabs are hidden.
        public bool LegacyVerticalOnly { get; private set; }

        // The display mode of this window: the PC's mode, or "horizontal only" for a window whose pane the user closed.
        public TabMode Mode { get; set; }
        public TabSide Side { get; set; }
        public CommentJump CommentJump { get; set; }
        // How the rows are laid out in the pane (kept for the whole PC).
        public RowLayout RowLayout { get; set; }
        // The width of the vertical tabs for a workbook that has no stored width. Chars: 12 to 64; Px: 0 (= the width of 12 characters) or up to 2000.
        public InitialWidthMode InitialWidthMode { get; set; }
        public int InitialWidthChars { get; set; }
        public int InitialWidthPx { get; set; }
        public const int InitialCharsMin = 12, InitialCharsMax = 64, InitialPxMax = 2000;
        // 0 means "not stored": the caller uses the default (12 half-width characters).
        public int WidthDip { get; set; }
        // The dashed outline around an open folder: shown or not, and its color level (1..9, 5 = middle).
        public bool OutlineVisible { get; set; }
        public int OutlineLevel { get; set; }
        // The sheet-name rule: a sheet "A | B" is the sheet B in the folder A (default: not used).
        public bool NameRule { get; set; }
        // The look of selected folders and sheets (default: the standard type).
        public SelectStyle SelectStyle { get; set; }
        // The mark of the active sheet (default: the underline).
        public ActiveMarker ActiveMarker { get; set; }
        // The badges at the right end of the rows (default: none).
        public BadgeKinds Badges { get; set; }

        public WobbleType Wobble { get; set; }

        public int WobbleAmp { get; set; }

        public int WobbleDur { get; set; }

        public bool WobbleSound { get; set; }

        public int WobbleVolume { get; set; }

        // the sample of the wobble in the settings dialog follows the chosen look and marker
        public bool WobbleSampleStyle { get; set; }

        // The rows of added sheets and folders appear and the rows of deleted ones shrink away (default: on).
        public bool RowAnim { get; set; }

        // The progress mark bursts when a sheet is marked as done (default: on).
        public bool DoneAnim { get; set; }

        // The wallpaper of the vertical tabs (kept for the whole PC; no picture by default).
        public WallpaperOptions Wallpaper { get; set; }

        // How much the folder and sheet rows let the wallpaper show through: 0 (not at all) to 90 percent, in steps of 5.
        public int RowTransparency { get; set; }

        // The names of the rows get an outline (readable on the wallpaper); only used while the rows are transparent.
        public bool TextOutline { get; set; }

        public const int TransparencyMax = RowTransparencyScale.Max, TransparencyStep = RowTransparencyScale.Step;

        public static int ClampTransparency(int v)
        {
            return RowTransparencyScale.Clamp(v);
        }

        public WorkbookSettings()
        {
            Mode = TabMode.Both;
            Side = TabSide.Left;
            CommentJump = CommentJump.TopLeft;
            RowLayout = RowLayout.Hanging;
            InitialWidthMode = InitialWidthMode.Chars;
            InitialWidthChars = InitialCharsMin;
            InitialWidthPx = 0;
            WidthDip = 0;
            OutlineVisible = true;
            OutlineLevel = 5;
            NameRule = false;
            SelectStyle = SelectStyle.Standard;
            ActiveMarker = ActiveMarker.Underline;
            Badges = BadgeKinds.None;
            Wobble = WobbleType.None;
            WobbleAmp = WobbleMotion.AmpDefault;
            WobbleDur = WobbleMotion.DurDefault;
            WobbleSound = false;
            WobbleVolume = WobbleSounds.VolumeDefault;
            WobbleSampleStyle = false;
            RowAnim = true;
            DoneAnim = true;
            Wallpaper = new WallpaperOptions();
            RowTransparency = 0;
            TextOutline = true;
        }

        public static WorkbookSettings Load(Excel.Workbook wb)
        {
            var s = new WorkbookSettings();
            PcSettings.ApplyTo(s);
            s.BookUnread = !s.ReadBook(wb);
            return s;
        }

        // Excel could not give the workbook's own settings (it was busy): they are read again later, and not written until then.
        public bool BookUnread { get; set; }

        // Reads the settings kept in the workbook; false when Excel could not be asked now.
        public bool ReadBook(Excel.Workbook wb)
        {
            try
            {
                dynamic props = wb.CustomDocumentProperties;
                dynamic mode = Find(props, ModeName);
                LegacyVerticalOnly = mode != null && (string)mode.Value == "B";
                dynamic nameRule = Find(props, NameRuleName);
                if (nameRule != null) NameRule = (string)nameRule.Value == "On";
                dynamic width = Find(props, WidthName);
                if (width != null)
                {
                    int w = Convert.ToInt32((object)width.Value);
                    if (w > 0) WidthDip = w;
                }
            }
            catch (Exception ex)
            {
                AddInLog.Error("WorkbookSettings.ReadBook", ex);
                // (a property of another kind than ours is malformed: the defaults stay, and reading it again would not help)
                return !(ex is System.Runtime.InteropServices.COMException);
            }
            return true;
        }

        // The properties older versions kept in the workbook; the PC holds them now.
        private static readonly string[] ObsoleteNames =
        {
            ModeName, SideName, OutlineName, OutlineLevelName, SelectStyleName, ActiveMarkerName, BadgesName,
            WobbleName, WobbleAmpName, WobbleDurName, WobbleSoundName, WobbleVolumeName, WobbleSampleStyleName, RowAnimName, DoneAnimName
        };

        public void Save(Excel.Workbook wb)
        {
            try
            {
                dynamic props = wb.CustomDocumentProperties;
                if (WidthDip > 0) Write(props, WidthName, PropTypeNumber, WidthDip);
                Write(props, NameRuleName, PropTypeString, NameRule ? "On" : "Off");
                foreach (string name in ObsoleteNames)
                {
                    dynamic old = Find(props, name);
                    if (old != null) old.Delete();
                }
            }
            catch (Exception ex)
            {
                AddInLog.Error("WorkbookSettings.Save", ex);
                // Read-only or protected workbook: skip silently, nothing else depends on it.
            }
        }

        internal static BadgeKinds ParseBadges(string value)
        {
            var kinds = BadgeKinds.None;
            if (string.IsNullOrEmpty(value)) return kinds;
            foreach (string part in value.Split(','))
            {
                string p = part.Trim();
                if (p == "Error") kinds |= BadgeKinds.Error;
                else if (p == "Memo") kinds |= BadgeKinds.Memo;
                else if (p == "Protect") kinds |= BadgeKinds.Protect;
                else if (p == "Progress") kinds |= BadgeKinds.Progress;
            }
            return kinds;
        }

        internal static string BadgesToString(BadgeKinds kinds)
        {
            if (kinds == BadgeKinds.None) return "None";
            var parts = new System.Collections.Generic.List<string>();
            if ((kinds & BadgeKinds.Error) != 0) parts.Add("Error");
            if ((kinds & BadgeKinds.Memo) != 0) parts.Add("Memo");
            if ((kinds & BadgeKinds.Protect) != 0) parts.Add("Protect");
            if ((kinds & BadgeKinds.Progress) != 0) parts.Add("Progress");
            return string.Join(",", parts);
        }

        internal static SelectStyle ParseSelectStyle(string value)
        {
            switch (value)
            {
                case "DoubleFrame": return SelectStyle.DoubleFrame;
                case "FrostedGlass": return SelectStyle.FrostedGlass;
                case "GlossyGlass": return SelectStyle.GlossyGlass;
                case "FrostedGlass2": return SelectStyle.FrostedGlass2;
                case "Inset": return SelectStyle.Inset;
                case "Stripes": return SelectStyle.Stripes;
                case "Crystal":
                case "GradientFrame": return SelectStyle.Crystal; // (GradientFrame, in v1.1.50 to v1.1.52, became the crystal look)
                default: return SelectStyle.Standard;
            }
        }

        internal static string SelectStyleToString(SelectStyle style)
        {
            switch (style)
            {
                case SelectStyle.DoubleFrame: return "DoubleFrame";
                case SelectStyle.FrostedGlass: return "FrostedGlass";
                case SelectStyle.GlossyGlass: return "GlossyGlass";
                case SelectStyle.FrostedGlass2: return "FrostedGlass2";
                case SelectStyle.Inset: return "Inset";
                case SelectStyle.Stripes: return "Stripes";
                case SelectStyle.Crystal: return "Crystal";
                default: return "Standard";
            }
        }

        private static dynamic Find(dynamic props, string name)
        {
            foreach (dynamic p in props)
            {
                if (string.Equals((string)p.Name, name, StringComparison.OrdinalIgnoreCase)) return p;
            }
            return null;
        }

        private static void Write(dynamic props, string name, int type, object value)
        {
            dynamic existing = Find(props, name);
            if (existing != null)
            {
                existing.Value = value;
            }
            else
            {
                props.Add(name, false, type, value);
            }
        }
    }
}
