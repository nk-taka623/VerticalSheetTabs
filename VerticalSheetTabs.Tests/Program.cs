using System;
using System.Collections.Generic;
using System.Linq;

namespace VerticalSheetTabs.Tests
{
    // A small test runner: each Test(...) runs one check and prints the failures. The exit code is the number of failures.
    internal static class Program
    {
        private static int _run;
        private static int _failed;

        private static void Test(string name, Action body)
        {
            _run++;
            try
            {
                body();
            }
            catch (Exception e)
            {
                _failed++;
                Console.WriteLine("FAIL " + name + ": " + e.Message);
            }
        }

        private static void Equal<T>(T expected, T actual)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual)) throw new Exception("expected <" + expected + "> but was <" + actual + ">");
        }

        private static void Seq(IEnumerable<string> expected, IEnumerable<string> actual)
        {
            string e = string.Join(",", expected), a = string.Join(",", actual);
            if (e != a) throw new Exception("expected [" + e + "] but was [" + a + "]");
        }

        private static void True(bool value, string what)
        {
            if (!value) throw new Exception(what);
        }

        private static void Throws(Action body, string what)
        {
            try { body(); }
            catch (Exception) { return; }
            throw new Exception(what + " did not throw");
        }

        private static int Main()
        {
            // ---- NameRule
            Test("TryParse splits at the first separator", () =>
            {
                string f, s;
                True(NameRule.TryParse("A | B | C", out f, out s), "parse");
                Equal("A", f); Equal("B | C", s);
            });
            Test("TryParse rejects an empty side", () =>
            {
                string f, s;
                True(!NameRule.TryParse(" | B", out f, out s), "empty folder");
                True(!NameRule.TryParse("A | ", out f, out s), "empty sheet");
                True(!NameRule.TryParse("A|B", out f, out s), "no spaces");
                True(!NameRule.TryParse(null, out f, out s), "null");
            });
            Test("Compose and BaseOf", () =>
            {
                Equal("A | B", NameRule.Compose("A", "B"));
                Equal("B", NameRule.BaseOf("A | B"));
                Equal("plain", NameRule.BaseOf("plain"));
            });
            Test("GroupingMoves puts a stray sheet next to its folder", () =>
            {
                var names = new List<string> { "A | 1", "x", "A | 2" };
                var moves = NameRule.GroupingMoves(names);
                Seq(new[] { "A | 1", "A | 2", "x" }, names);
                Equal(1, moves.Count);
                Equal(2, moves[0].Key); Equal(1, moves[0].Value);
            });
            Test("GroupingMoves leaves a grouped order alone", () =>
            {
                var names = new List<string> { "A | 1", "A | 2", "x", "B | 1" };
                Equal(0, NameRule.GroupingMoves(names).Count);
            });
            Test("BuildModel makes folders from names and keeps the old identity", () =>
            {
                var old = new FolderModel();
                FolderNode a = FolderModel.NewFolder("A");
                a.Expanded = false;
                old.Nodes.Add(a);
                var model = NameRule.BuildModel(new[] { "A | 1", "A | 2", "x" }, new[] { "k1", "k2", "k3" }, old);
                Equal(2, model.Nodes.Count);
                True(model.Nodes[0].IsFolder, "folder first");
                Equal(a.FolderId, model.Nodes[0].FolderId);
                True(!model.Nodes[0].Expanded, "state kept");
                Seq(new[] { "k1", "k2" }, model.Nodes[0].Sheets);
                Equal("k3", model.Nodes[1].SheetCode);
            });

            // ---- FolderModel
            Test("FolderModel XML round trip", () =>
            {
                var m = new FolderModel();
                FolderNode f = FolderModel.NewFolder("Folder 1");
                f.Sheets.Add("s1"); f.Sheets.Add("s2"); f.Expanded = false; f.SyncColor = true;
                m.Nodes.Add(f);
                m.Nodes.Add(new FolderNode { SheetCode = "s3" });
                FolderModel back = FolderModel.Parse(m.ToXml());
                True(!back.Unreadable, "readable");
                Equal(2, back.Nodes.Count);
                Equal("Folder 1", back.Nodes[0].Name);
                True(!back.Nodes[0].Expanded && back.Nodes[0].SyncColor, "flags");
                Seq(new[] { "s1", "s2" }, back.Nodes[0].Sheets);
                Equal("s3", back.Nodes[1].SheetCode);
                Equal(m.ToXml(), back.ToXml());
            });
            Test("FolderModel.Parse marks garbage as unreadable", () =>
            {
                True(FolderModel.Parse("<not xml").Unreadable, "broken xml");
                True(FolderModel.Parse("<other xmlns=\"urn:x\"/>").Unreadable, "wrong root");
                True(!FolderModel.Parse("").Unreadable, "empty is no folders");
                True(!FolderModel.Parse("").HasFolders, "empty has no folders");
            });
            Test("FolderModel.Parse refuses a DTD", () =>
            {
                string xml = "<!DOCTYPE x [<!ENTITY e \"a\">]><folders xmlns=\"" + FolderModel.Namespace + "\"/>";
                True(FolderModel.Parse(xml).Unreadable, "DTD");
            });
            Test("FolderModel.Parse drops duplicate sheets", () =>
            {
                string xml = "<folders xmlns=\"" + FolderModel.Namespace + "\"><sheet code=\"a\"/><sheet code=\"a\"/><folder id=\"f\" name=\"F\"><sheet code=\"b\"/></folder></folders>";
                Equal(2, FolderModel.Parse(xml).Nodes.Count);
            });
            Test("Reconcile follows the order of the workbook", () =>
            {
                var m = new FolderModel();
                FolderNode f = FolderModel.NewFolder("F");
                f.Sheets.Add("a"); f.Sheets.Add("b");
                m.Nodes.Add(f);
                m.Nodes.Add(new FolderNode { SheetCode = "c" });
                m.Reconcile(new[] { "c", "a", "b" });
                Seq(new[] { "c", "a", "b" }, m.Flatten());
                Seq(new[] { "a", "b" }, m.FolderOf("a").Sheets);
            });
            Test("Reconcile adds new sheets and drops deleted ones", () =>
            {
                var m = new FolderModel();
                FolderNode f = FolderModel.NewFolder("F");
                f.Sheets.Add("a"); f.Sheets.Add("gone");
                m.Nodes.Add(f);
                m.Reconcile(new[] { "a", "new" });
                Seq(new[] { "a", "new" }, m.Flatten());
                Seq(new[] { "a" }, m.FindFolder(f.FolderId).Sheets);
            });
            Test("CreateFolder and RemoveFolder keep the sheets", () =>
            {
                var m = new FolderModel();
                m.Nodes.Add(new FolderNode { SheetCode = "a" });
                m.Nodes.Add(new FolderNode { SheetCode = "b" });
                FolderNode f = m.CreateFolder("F", new[] { "b" });
                Seq(new[] { "b" }, f.Sheets);
                True(m.RemoveFolder(f.FolderId), "removed");
                Seq(new[] { "a", "b" }, m.Flatten().OrderBy(x => x));
            });

            // ---- SafeXml
            Test("SafeXml parses plain XML", () =>
            {
                Equal("r", SafeXml.Parse("<r><c/></r>", 1000).Root.Name.LocalName);
            });
            Test("SafeXml refuses a DTD", () =>
            {
                Throws(() => SafeXml.Parse("<!DOCTYPE r [<!ENTITY e \"a\">]><r>&e;</r>", 1000), "DTD");
            });
            Test("SafeXml refuses a too long document", () =>
            {
                string big = "<r>" + new string('x', 5000) + "</r>";
                Throws(() => SafeXml.Parse(big, 1000), "long document");
            });


            // ---- Wallpaper layout (picture 90 x 120 in an area of 150 x 200)
            Func<WallpaperFit, bool, bool, WallpaperHAlign, WallpaperVAlign, WallpaperLayout> lay = (fit, keep, tile, h, v) =>
                Wallpaper.Layout(90, 120, 150, 200, new WallpaperOptions { Fit = fit, KeepRatio = keep, Tile = tile, HAlign = h, VAlign = v });
            Test("Wallpaper original size is centered", () =>
            {
                WallpaperLayout l = lay(WallpaperFit.Original, true, false, WallpaperHAlign.Center, WallpaperVAlign.Center);
                Equal(90, l.Width); Equal(120, l.Height); Equal(30, l.X); Equal(40, l.Y);
            });
            Test("Wallpaper original size at the right bottom", () =>
            {
                WallpaperLayout l = lay(WallpaperFit.Original, true, false, WallpaperHAlign.Right, WallpaperVAlign.Bottom);
                Equal(60, l.X); Equal(80, l.Y);
            });
            Test("Wallpaper fit width keeps the ratio and places only vertically", () =>
            {
                WallpaperLayout l = lay(WallpaperFit.FitWidth, true, false, WallpaperHAlign.Right, WallpaperVAlign.Top);
                Equal(150, l.Width); Equal(200, l.Height); Equal(0, l.X); Equal(0, l.Y);
                l = Wallpaper.Layout(90, 120, 150, 120, new WallpaperOptions { Fit = WallpaperFit.FitWidth, VAlign = WallpaperVAlign.Bottom });
                Equal(200, l.Height); Equal(-80, l.Y);
            });
            Test("Wallpaper fit height keeps the ratio and places only horizontally", () =>
            {
                WallpaperLayout l = Wallpaper.Layout(90, 120, 100, 200, new WallpaperOptions { Fit = WallpaperFit.FitHeight, HAlign = WallpaperHAlign.Center, VAlign = WallpaperVAlign.Bottom });
                Equal(150, l.Width); Equal(200, l.Height); Equal(-25, l.X); Equal(0, l.Y);
            });
            Test("Wallpaper stretch fills the area", () =>
            {
                WallpaperLayout l = lay(WallpaperFit.FitBoth, false, true, WallpaperHAlign.Right, WallpaperVAlign.Bottom);
                Equal(150, l.Width); Equal(200, l.Height); Equal(0, l.X); Equal(0, l.Y); True(!l.Tile, "no tile when fitting both");
            });
            Test("Wallpaper cover keeps the ratio and can be placed", () =>
            {
                WallpaperLayout l = Wallpaper.Layout(90, 120, 150, 120, new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = true, HAlign = WallpaperHAlign.Left, VAlign = WallpaperVAlign.Center });
                Equal(150, l.Width); Equal(200, l.Height); Equal(0, l.X); Equal(-40, l.Y);
            });
            Test("Wallpaper tile only applies to the fits that allow it", () =>
            {
                True(lay(WallpaperFit.Original, true, true, WallpaperHAlign.Left, WallpaperVAlign.Top).Tile, "original tiles");
                True(!lay(WallpaperFit.FitBoth, true, true, WallpaperHAlign.Left, WallpaperVAlign.Top).Tile, "cover does not tile");
            });
            Test("Wallpaper settings that do not apply are disabled", () =>
            {
                True(!WallpaperOptions.HAlignApplies(WallpaperFit.FitWidth, true), "width: no horizontal");
                True(!WallpaperOptions.VAlignApplies(WallpaperFit.FitHeight, true), "height: no vertical");
                True(!WallpaperOptions.HAlignApplies(WallpaperFit.FitBoth, false), "stretch: no position");
                True(WallpaperOptions.HAlignApplies(WallpaperFit.FitBoth, true) && WallpaperOptions.VAlignApplies(WallpaperFit.FitBoth, true), "cover: both");
                True(WallpaperOptions.KeepRatioApplies(WallpaperFit.FitBoth) && !WallpaperOptions.KeepRatioApplies(WallpaperFit.Original), "ratio only for fit both");
            });
            Test("Wallpaper accepts jpg and png files only", () =>
            {
                True(Wallpaper.IsSupportedFile("a.JPG") && Wallpaper.IsSupportedFile("b.jpeg") && Wallpaper.IsSupportedFile("c.png"), "supported");
                True(!Wallpaper.IsSupportedFile("d.gif") && !Wallpaper.IsSupportedFile("") && !Wallpaper.IsSupportedFile(null), "unsupported");
                True(Wallpaper.Load(@"C:\no\such\file.png") == null, "missing file");
            });
            // ---- Wallpaper cropping
            Test("WallpaperCrop reads and writes the text", () =>
            {
                Equal("0.1,0.2,0.9,0.8", WallpaperCrop.Parse("0.1,0.2,0.9,0.8").Format());
                Equal("0.1235,0,1,1", WallpaperCrop.Parse("0.12346, 0, 1, 1").Format());
                Equal("0,0,1,1", WallpaperCrop.Parse("abc").Format());
                Equal("0,0,1,1", WallpaperCrop.Parse("0,0,1").Format());
                Equal("0,0,1,1", WallpaperCrop.Parse("").Format());
                Equal("0,0,1,1", WallpaperCrop.Parse(null).Format());
                Equal("0,0,1,1", WallpaperCrop.Parse("0,0,1,1,1").Format());
                var old = System.Threading.Thread.CurrentThread.CurrentCulture;
                try
                {
                    System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("de-DE");
                    Equal("0.25,0.5,0.75,1", new WallpaperCrop(0.25, 0.5, 0.75, 1).Format());
                    Equal("0.25,0.5,0.75,1", WallpaperCrop.Parse("0.25,0.5,0.75,1").Format());
                }
                finally { System.Threading.Thread.CurrentThread.CurrentCulture = old; }
            });
            Test("WallpaperCrop treats a value that is not a part as no cropping", () =>
            {
                True(default(WallpaperCrop).IsFull, "default");
                True(WallpaperCrop.Full.IsFull, "full");
                True(!WallpaperCrop.Parse("-1,-1,2,2").IsFull, "a frame outside the picture is kept");
                True(!WallpaperCrop.Parse("-1,-1,2,2").WithinPicture, "outside");
                True(WallpaperCrop.Parse("0.1,0.1,0.9,0.9").WithinPicture, "inside");
                Equal("-16,0,17,1", WallpaperCrop.Parse("-99,0,99,1").Format());
                True(WallpaperCrop.Parse("0.5,0,0.51,1").IsFull, "too narrow");
                True(WallpaperCrop.Parse("0,0.5,1,0.505").IsFull, "too low");
                True(WallpaperCrop.Parse("0.5,0.5,0.4,0.9").IsFull, "turned inside out");
                True(new WallpaperCrop(double.NaN, 0, 1, 1).IsFull, "NaN");
                True(!WallpaperCrop.Parse("0.1,0,1,1").IsFull, "a real part");
                True(new WallpaperCrop(0.1, 0.1, 0.9, 0.9).SameAs(WallpaperCrop.Parse("0.1,0.1,0.9,0.9")), "same");
                True(!new WallpaperCrop(0.1, 0.1, 0.9, 0.9).SameAs(WallpaperCrop.Full), "different");
            });
            Test("WallpaperCrop pixels are rounded outwards and stay in the picture", () =>
            {
                Equal(new System.Drawing.Rectangle(0, 0, 100, 50), default(WallpaperCrop).ToPixels(100, 50));
                Equal(new System.Drawing.Rectangle(10, 5, 80, 40), new WallpaperCrop(0.1, 0.1, 0.9, 0.9).ToPixels(100, 50));
                Equal(new System.Drawing.Rectangle(33, 0, 34, 50), new WallpaperCrop(0.333, 0, 0.667, 1).ToPixels(100, 50));
                Equal(new System.Drawing.Rectangle(0, 0, 1, 1), new WallpaperCrop(0.1, 0.1, 0.9, 0.9).ToPixels(1, 1));
                System.Drawing.Rectangle r = new WallpaperCrop(0.98, 0.98, 1, 1).ToPixels(7, 7);
                True(r.Right <= 7 && r.Bottom <= 7 && r.Width >= 1 && r.Height >= 1, "inside");
            });
            Test("CropDrag finds what the pointer holds", () =>
            {
                var f = new System.Drawing.RectangleF(100, 100, 200, 100);
                Func<float, float, CropHandle> hit = (x, y) => CropDrag.HitTest(f, new System.Drawing.PointF(x, y), 8, true);
                Equal(CropHandle.NW, hit(100, 100)); Equal(CropHandle.NW, hit(104, 96));
                Equal(CropHandle.NE, hit(300, 100)); Equal(CropHandle.SW, hit(100, 200)); Equal(CropHandle.SE, hit(300, 200));
                Equal(CropHandle.N, hit(200, 100)); Equal(CropHandle.S, hit(200, 204)); Equal(CropHandle.W, hit(96, 150)); Equal(CropHandle.E, hit(300, 150));
                Equal(CropHandle.Move, hit(150, 120));
                Equal(CropHandle.None, hit(50, 50)); Equal(CropHandle.None, hit(200, 250)); Equal(CropHandle.None, hit(320, 150));
                Equal(CropHandle.None, CropDrag.HitTest(f, new System.Drawing.PointF(150, 120), 8, false));
                Equal(CropHandle.NW, CropDrag.HitTest(f, new System.Drawing.PointF(100, 100), 8, false));
                // a small frame: the grab is narrowed (to a third of the short side)
                var small = new System.Drawing.RectangleF(0, 0, 12, 12);
                Equal(CropHandle.Rotate, CropDrag.HitTest(small, new System.Drawing.PointF(6, 6), 8, true));
                var medium = new System.Drawing.RectangleF(0, 0, 60, 60);
                Equal(CropHandle.Move, CropDrag.HitTest(medium, new System.Drawing.PointF(15, 15), 8, true));
                Equal(CropHandle.NW, CropDrag.HitTest(small, new System.Drawing.PointF(1, 1), 8, true));
            });
            Test("CropDrag moves and sizes the frame inside the picture", () =>
            {
                var bounds = new System.Drawing.RectangleF(0, 0, 400, 300);
                var start = new System.Drawing.RectangleF(100, 100, 200, 100);
                Func<CropHandle, float, float, System.Drawing.RectangleF> drag = (h, x, y) => CropDrag.Drag(h, start, new System.Drawing.PointF(0, 0), new System.Drawing.PointF(x, y), bounds, 24, 24);
                Equal(new System.Drawing.RectangleF(50, 60, 250, 140), drag(CropHandle.NW, -50, -40));
                Equal(new System.Drawing.RectangleF(0, 0, 300, 200), drag(CropHandle.NW, -500, -500));
                Equal(new System.Drawing.RectangleF(100, 100, 300, 200), drag(CropHandle.SE, 500, 500));
                Equal(new System.Drawing.RectangleF(100, 100, 220, 100), drag(CropHandle.E, 20, 99));
                Equal(new System.Drawing.RectangleF(100, 80, 200, 120), drag(CropHandle.N, 99, -20));
                Equal(new System.Drawing.RectangleF(100, 100, 200, 120), drag(CropHandle.S, 99, 20));
                Equal(new System.Drawing.RectangleF(120, 100, 180, 100), drag(CropHandle.W, 20, 99));
                // it does not turn inside out: the least size stays
                Equal(new System.Drawing.RectangleF(276, 176, 24, 24), drag(CropHandle.NW, 900, 900));
                Equal(new System.Drawing.RectangleF(100, 100, 24, 24), drag(CropHandle.SE, -900, -900));
                // moving keeps the size and stays in the picture
                Equal(new System.Drawing.RectangleF(150, 130, 200, 100), drag(CropHandle.Move, 50, 30));
                Equal(new System.Drawing.RectangleF(200, 0, 200, 100), drag(CropHandle.Move, 500, -500));
                // a small picture: the least size is at most half of it
                System.Drawing.RectangleF tiny = CropDrag.Drag(CropHandle.SE, new System.Drawing.RectangleF(0, 0, 30, 30), new System.Drawing.PointF(0, 0), new System.Drawing.PointF(-50, -50), new System.Drawing.RectangleF(0, 0, 30, 30), 24, 24);
                Equal(new System.Drawing.RectangleF(0, 0, 15, 15), tiny);
            });
            Test("CropPreviewMath fits the picture and converts the frame", () =>
            {
                System.Drawing.RectangleF r = CropPreviewMath.FitRect(400, 300, 100, 200, 12);
                True(Math.Abs(r.Height - 276) < 0.01 && Math.Abs(r.Width - 138) < 0.01 && Math.Abs(r.X - 131) < 0.01 && Math.Abs(r.Y - 12) < 0.01, "tall picture");
                r = CropPreviewMath.FitRect(400, 300, 10, 10, 12);
                True(Math.Abs(r.Width - 276) < 0.01 && Math.Abs(r.Height - 276) < 0.01, "a small picture is enlarged");
                r = CropPreviewMath.FitRect(400, 300, 800, 100, 12);
                True(Math.Abs(r.Width - 376) < 0.01 && Math.Abs(r.Height - 47) < 0.01 && Math.Abs(r.X - 12) < 0.01, "wide picture");
                True(CropPreviewMath.FitRect(400, 300, 0, 10, 12).IsEmpty && CropPreviewMath.FitRect(20, 20, 10, 10, 12).IsEmpty, "nothing to show");
                var bounds = new System.Drawing.RectangleF(131, 12, 138, 276);
                var crop = new WallpaperCrop(0.25, 0.1, 0.75, 0.6);
                System.Drawing.RectangleF f = CropPreviewMath.ToFrame(crop, bounds);
                True(Math.Abs(f.Left - (131 + 34.5)) < 0.01 && Math.Abs(f.Top - (12 + 27.6)) < 0.01 && Math.Abs(f.Width - 69) < 0.01 && Math.Abs(f.Height - 138) < 0.01, "frame in pixels");
                True(CropPreviewMath.FromFrame(f, bounds).SameAs(crop), "and back");
                True(CropPreviewMath.FromFrame(bounds, bounds).IsFull, "whole picture");
            });
            Test("Wallpaper.Render draws only the part that is used", () =>
            {
                using (var src = new System.Drawing.Bitmap(4, 2))
                {
                    for (int y = 0; y < 2; y++)
                        for (int x = 0; x < 4; x++)
                            src.SetPixel(x, y, x < 2 ? System.Drawing.Color.FromArgb(255, 0, 0) : System.Drawing.Color.FromArgb(0, 0, 255));
                    var o = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false };
                    using (var whole = Wallpaper.Render(src, 8, 4, o))
                    {
                        True(whole.GetPixel(1, 2).R > 200 && whole.GetPixel(6, 2).B > 200, "no cropping: red on the left, blue on the right");
                    }
                    o.Crop = new WallpaperCrop(0.5, 0, 1, 1);
                    using (var right = Wallpaper.Render(src, 8, 4, o))
                    {
                        bool allBlue = true;
                        string bad = "";
                        for (int y = 0; y < 4; y++)
                            for (int x = 0; x < 8; x++)
                            {
                                System.Drawing.Color c = right.GetPixel(x, y);
                                if (c.R > 8 || c.B < 247) { allBlue = false; bad += " (" + x + "," + y + ")=" + c.R + "," + c.G + "," + c.B + "," + c.A; }
                            }
                        True(allBlue, "the right half only, with no red on the edges:" + bad);
                    }
                    // tiles and the original size use the part too
                    var t = new WallpaperOptions { Fit = WallpaperFit.Original, Tile = true, Crop = new WallpaperCrop(0.5, 0, 1, 1) };
                    using (var tiled = Wallpaper.Render(src, 6, 4, t))
                    {
                        bool allBlue = true;
                        for (int y = 0; y < 4; y++)
                            for (int x = 0; x < 6; x++) if (tiled.GetPixel(x, y).B < 247 || tiled.GetPixel(x, y).R > 8) allBlue = false;
                        True(allBlue, "tiles of the part");
                    }
                    // a whole-picture frame draws what no frame draws
                    var a = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = true };
                    var b = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = true, Crop = WallpaperCrop.Full };
                    using (var ra = Wallpaper.Render(src, 9, 7, a))
                    using (var rb = Wallpaper.Render(src, 9, 7, b))
                    {
                        bool same = true;
                        for (int y = 0; y < 7; y++)
                            for (int x = 0; x < 9; x++) if (ra.GetPixel(x, y) != rb.GetPixel(x, y)) same = false;
                        True(same, "the same pixels");
                    }
                    True(!new WallpaperOptions().SameAs(new WallpaperOptions { Crop = new WallpaperCrop(0.1, 0.1, 0.9, 0.9) }), "options differ by the part");
                }
            });
            // ---- Wallpaper rotation
            Test("WallpaperRotation reads and writes the text", () =>
            {
                Equal("28.5,0.6", WallpaperRotation.Parse("28.5, 0.6").Format());
                Equal("28.5,1", WallpaperRotation.Parse("28.5").Format());
                Equal("0,1", WallpaperRotation.Parse("abc").Format());
                Equal("0,1", WallpaperRotation.Parse("1,2,3").Format());
                Equal("0,1", WallpaperRotation.Parse("").Format());
                Equal("0,1", WallpaperRotation.Parse(null).Format());
                Equal("0.13,1", WallpaperRotation.Parse("0.12999,1").Format());
                Equal("10,0.1", WallpaperRotation.Parse("10,0.01").Format());
                var old = System.Threading.Thread.CurrentThread.CurrentCulture;
                try
                {
                    System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("de-DE");
                    Equal("12.5,0.5", new WallpaperRotation(12.5, 0.5).Format());
                    Equal("12.5,0.5", WallpaperRotation.Parse("12.5,0.5").Format());
                }
                finally { System.Threading.Thread.CurrentThread.CurrentCulture = old; }
            });
            Test("WallpaperRotation normalizes the angle and the zoom", () =>
            {
                True(default(WallpaperRotation).IsIdentity, "default");
                True(WallpaperRotation.None.IsIdentity, "none");
                Equal(0.0, new WallpaperRotation(360, 1).Normalize().Degrees);
                Equal(179.0, new WallpaperRotation(-181, 1).Normalize().Degrees);
                Equal(180.0, new WallpaperRotation(180, 1).Normalize().Degrees);
                Equal(180.0, new WallpaperRotation(-180, 1).Normalize().Degrees);
                Equal(-90.0, new WallpaperRotation(270, 1).Normalize().Degrees);
                Equal(1.0, new WallpaperRotation(0, 5).Normalize().Zoom);
                Equal(WallpaperRotation.MinZoom, new WallpaperRotation(0, 0.001).Normalize().Zoom);
                Equal(1.0, new WallpaperRotation(30, 0).Normalize().Zoom);
                True(new WallpaperRotation(double.NaN, 1).IsIdentity, "NaN");
                True(new WallpaperRotation(720, 1).IsIdentity, "two turns");
                True(!new WallpaperRotation(0, 0.8).IsIdentity, "smaller only");
                True(!new WallpaperRotation(10, 1).IsIdentity, "turned");
                True(new WallpaperRotation(10.001, 1).SameAs(new WallpaperRotation(10, 1)), "same after rounding");
                True(!new WallpaperRotation(10.5, 1).SameAs(new WallpaperRotation(10, 1)), "different");
                True(!new WallpaperRotation(10, 0.9).SameAs(new WallpaperRotation(10, 1)), "different zoom");
            });
            Test("RotationMath angles", () =>
            {
                var mid = new System.Drawing.PointF(300, 150);
                // the angle of a point: right = 0, down = 90 (clockwise is positive)
                True(Math.Abs(RotationMath.AngleOf(mid, new System.Drawing.PointF(400, 150))) < 1e-9, "right");
                True(Math.Abs(RotationMath.AngleOf(mid, new System.Drawing.PointF(300, 250)) - 90) < 1e-9, "down");
                True(Math.Abs(RotationMath.AngleOf(mid, new System.Drawing.PointF(200, 150)) - 180) < 1e-9, "left");
                // the difference passes over 180 degrees
                True(Math.Abs(RotationMath.Delta(170, -170) - 20) < 1e-9, "over 180");
                True(Math.Abs(RotationMath.Delta(-170, 170) + 20) < 1e-9, "over -180");
            });
            Test("RotationMath.SnapDegrees puts the angle on steps of 5", () =>
            {
                True(RotationMath.SnapDegrees(0, 5) == 0, "0");
                True(RotationMath.SnapDegrees(2.4, 5) == 0, "2.4 down");
                True(RotationMath.SnapDegrees(2.5, 5) == 5, "2.5 goes away from 0");
                True(RotationMath.SnapDegrees(-2.5, 5) == -5, "-2.5 goes away from 0");
                True(RotationMath.SnapDegrees(37, 5) == 35, "37");
                True(RotationMath.SnapDegrees(38, 5) == 40, "38");
                True(RotationMath.SnapDegrees(-37, 5) == -35, "-37");
                True(RotationMath.SnapDegrees(89.9, 5) == 90, "89.9");
                True(RotationMath.SnapDegrees(179, 5) == 180, "179 is 180");
                True(RotationMath.SnapDegrees(-179, 5) == 180, "-179 is 180 (the range is -180 excluded to 180 included)");
                True(RotationMath.SnapDegrees(-180, 5) == 180, "-180 is 180");
                True(BitConverter.DoubleToInt64Bits(RotationMath.SnapDegrees(-1, 5)) == 0, "no negative zero");
                True(RotationMath.SnapDegrees(33.3, 0) == 33.3, "a step of 0 does not change the angle");
            });
            Test("RotationMath: a landscape picture turned by 90 degrees limits the frame by the turned picture only", () =>
            {
                // the picture 400 x 200 at (100, 100); turned by 90 degrees (zoom 1) it is 200 wide and 400 high (the area is larger than the picture)
                var bounds = new System.Drawing.RectangleF(100, 100, 400, 200);
                var turned = new WallpaperRotation(90, 1.0);
                System.Drawing.PointF[] corners = RotationMath.Corners(turned, bounds);
                // a frame inside the turned picture, but above the place the picture had before the turn (y < 100)
                var inside = new System.Drawing.RectangleF(270, 20, 60, 60);
                True(RotationMath.FrameInside(corners, inside, 0), "inside the turned picture");
                True(!bounds.Contains(inside), "outside the old bounds");
                System.Drawing.RectangleF fitted;
                True(RotationMath.FitFrame(inside, corners, 0, out fitted) && fitted.Equals(inside), "kept as it is (not fitted against the old bounds)");
                // a frame beyond the turned picture is made smaller to fit it
                var outside = new System.Drawing.RectangleF(150, 150, 200, 100);
                True(!RotationMath.FrameInside(corners, outside, 0), "outside the turned picture");
                True(RotationMath.FitFrame(outside, corners, 0, out fitted) && RotationMath.FrameInside(corners, fitted, 0), "fitted inside the turned picture");
            });
            Test("RotationMath.FitZoom keeps the corners of the turned picture inside the area", () =>
            {
                // the picture 400 x 200 in an area 600 x 200: the picture is as high as the area
                Equal(1.0, RotationMath.FitZoom(0, 400, 200, 600, 200));
                Equal(1.0, RotationMath.FitZoom(180, 400, 200, 600, 200));
                // a little turn sticks out at the top and bottom: smaller
                double z10 = RotationMath.FitZoom(10, 400, 200, 600, 200);
                True(z10 < 1.0 && z10 > 0.7, "10 degrees: " + z10);
                // the corners are inside (they touch a side)
                for (int d = -360; d <= 360; d += 7)
                {
                    double z = RotationMath.FitZoom(d, 400, 200, 600, 200);
                    System.Drawing.PointF[] c = RotationMath.Corners(new WallpaperRotation(d, z), new System.Drawing.RectangleF(100, 0, 400, 200));
                    foreach (System.Drawing.PointF q in c) True(q.X >= -0.05 && q.X <= 600.05 && q.Y >= -0.05 && q.Y <= 200.05, "inside at " + d + ": " + q.X + "," + q.Y);
                }
                // a quarter turn: 200 wide, 400 high, so it is made 0.5 times
                Equal(0.5, Math.Round(RotationMath.FitZoom(90, 400, 200, 600, 200), 6));
                // it is the same again every 180 degrees, and it grows again when the angle goes on (and is smaller again after that)
                True(Math.Abs(RotationMath.FitZoom(30, 400, 200, 600, 200) - RotationMath.FitZoom(210, 400, 200, 600, 200)) < 1e-9, "every 180 degrees");
                True(Math.Abs(RotationMath.FitZoom(-30, 400, 200, 600, 200) - RotationMath.FitZoom(30, 400, 200, 600, 200)) < 1e-9, "the same both ways");
                True(RotationMath.FitZoom(120, 400, 200, 600, 200) < RotationMath.FitZoom(160, 400, 200, 600, 200), "grows again after 120");
                Equal(1.0, RotationMath.FitZoom(180, 400, 200, 600, 200));
                True(RotationMath.FitZoom(170, 400, 200, 600, 200) < 1.0, "smaller again before 180");
                // a picture that is not wider than the area (the area is wide): the same rule, and a limit
                Equal(WallpaperRotation.MinZoom, RotationMath.FitZoom(90, 4000, 10, 100, 10));
                Equal(1.0, RotationMath.FitZoom(33, 0, 0, 100, 100));
            });            Test("RotationMath finds the corners and what is inside", () =>
            {
                var bounds = new System.Drawing.RectangleF(100, 50, 400, 200);
                System.Drawing.PointF[] c = RotationMath.Corners(WallpaperRotation.None, bounds);
                True(Math.Abs(c[0].X - 100) < 1e-3 && Math.Abs(c[0].Y - 50) < 1e-3 && Math.Abs(c[2].X - 500) < 1e-3 && Math.Abs(c[2].Y - 250) < 1e-3, "not turned");
                c = RotationMath.Corners(new WallpaperRotation(90, 1), bounds);
                // a quarter turn: the top left corner goes to the top right, and the picture is 200 wide and 400 high
                True(Math.Abs(c[0].X - 400) < 1e-3 && Math.Abs(c[0].Y - (-50)) < 1e-3 && Math.Abs(c[2].X - 200) < 1e-3 && Math.Abs(c[2].Y - 350) < 1e-3, "quarter turn " + c[0].X + "," + c[0].Y);
                True(RotationMath.Inside(c, new System.Drawing.PointF(300, 150), 0), "middle");
                True(!RotationMath.Inside(c, new System.Drawing.PointF(150, 150), 0), "left of the turned picture");
                True(RotationMath.Inside(c, new System.Drawing.PointF(250, 150), 0), "just inside");
                True(!RotationMath.Inside(c, new System.Drawing.PointF(201, 150), 2), "inset");
                // the middle is the middle of the preview, and a zoom makes the picture smaller round it
                System.Drawing.PointF q = RotationMath.Center(bounds);
                True(Math.Abs(q.X - 300) < 1e-3 && Math.Abs(q.Y - 150) < 1e-3, "middle");
                c = RotationMath.Corners(new WallpaperRotation(0, 0.5), bounds);
                True(Math.Abs(c[0].X - 200) < 1e-3 && Math.Abs(c[0].Y - 100) < 1e-3 && Math.Abs(c[2].X - 400) < 1e-3 && Math.Abs(c[2].Y - 200) < 1e-3, "zoom");
            });
            Test("RotationMath.FitFrame makes a frame smaller until it is inside", () =>
            {
                var bounds = new System.Drawing.RectangleF(0, 0, 400, 200);
                var frame = new System.Drawing.RectangleF(50, 40, 300, 120);
                System.Drawing.RectangleF res;
                System.Drawing.PointF[] none = RotationMath.Corners(WallpaperRotation.None, bounds);
                True(RotationMath.FitFrame(frame, none, 0, out res) && res == frame, "inside: not changed");
                System.Drawing.PointF[] turned = RotationMath.Corners(new WallpaperRotation(30, 1), bounds);
                True(RotationMath.FitFrame(frame, turned, 0, out res), "fits");
                True(res.Width < frame.Width && res.Height < frame.Height, "smaller");
                True(Math.Abs(res.Width / res.Height - frame.Width / frame.Height) < 1e-3, "same ratio");
                True(Math.Abs((res.Left + res.Right) / 2 - 200) < 1e-3 && Math.Abs((res.Top + res.Bottom) / 2 - 100) < 1e-3, "same middle");
                True(RotationMath.FrameInside(turned, res, 0), "corners inside");
                // the corners touch the sides: a little larger is not inside
                var bigger = new System.Drawing.RectangleF(res.Left - 1, res.Top - 1 * res.Height / res.Width, res.Width + 2, res.Height + 2 * res.Height / res.Width);
                True(!RotationMath.FrameInside(turned, bigger, 0), "tight");
                // with an inset the frame is smaller
                System.Drawing.RectangleF res2;
                True(RotationMath.FitFrame(frame, turned, 3, out res2) && res2.Width < res.Width, "inset");
                // a middle outside the picture cannot be fitted
                True(!RotationMath.FitFrame(new System.Drawing.RectangleF(-500, -500, 100, 100), turned, 0, out res), "middle outside");
            });
            Test("RotationMath.LimitFrame keeps a frame inside and lets it slide", () =>
            {
                var bounds = new System.Drawing.RectangleF(0, 0, 400, 200);
                System.Drawing.PointF[] turned = RotationMath.Corners(new WallpaperRotation(20, 1), bounds);
                var valid = new System.Drawing.RectangleF(160, 80, 80, 40);
                True(RotationMath.FrameInside(turned, valid, 0), "valid to begin with");
                // far outside: the result is inside, and it is not the start
                System.Drawing.RectangleF moved = RotationMath.LimitFrame(valid, new System.Drawing.RectangleF(700, 80, 80, 40), turned, 0, true);
                True(RotationMath.FrameInside(turned, moved, -0.3), "moved: inside");
                True(moved.Left > valid.Left + 10, "moved: went on to the side");
                True(Math.Abs(moved.Width - 80) < 1e-3 && Math.Abs(moved.Height - 40) < 1e-3, "moved: the size is kept");
                // slides: a frame that touches the right side, asked to go right and down, goes down but not right
                System.Drawing.PointF[] shifted = RotationMath.Corners(new WallpaperRotation(0, 0.5), bounds); // x from 100 to 300, y from 50 to 150
                var atSide = new System.Drawing.RectangleF(220, 70, 80, 40);
                System.Drawing.RectangleF slid = RotationMath.LimitFrame(atSide, new System.Drawing.RectangleF(860, 100, 80, 40), shifted, 0, true);
                True(Math.Abs(slid.Left - 220) < 0.5 && Math.Abs(slid.Top - 100) < 0.5, "slid: " + slid);
                // a frame a hair outside (it was rounded) is still limited, not set free
                System.Drawing.RectangleF hair = RotationMath.LimitFrame(new System.Drawing.RectangleF(220.5f, 70, 80, 40), new System.Drawing.RectangleF(860, 100, 80, 40), shifted, 0, true);
                True(hair.Left < 221 && Math.Abs(hair.Top - 100) < 0.5, "hair: " + hair);
                // a corner pulled out stops at the side
                System.Drawing.RectangleF grown = RotationMath.LimitFrame(valid, new System.Drawing.RectangleF(0, 0, 400, 200), turned, 0, false);
                True(RotationMath.FrameInside(turned, grown, -0.3), "grown: inside");
                True(grown.Width > valid.Width, "grown: larger");
                // a frame that is not inside to begin with is not limited
                System.Drawing.RectangleF outside = RotationMath.LimitFrame(new System.Drawing.RectangleF(0, 0, 400, 200), new System.Drawing.RectangleF(5, 5, 100, 100), turned, 0, true);
                Equal(new System.Drawing.RectangleF(5, 5, 100, 100), outside);
            });
            Test("CropDrag finds the dotted lines through the middle of the frame", () =>
            {
                var f = new System.Drawing.RectangleF(100, 100, 200, 100);
                Func<float, float, CropHandle> hit = (x, y) => CropDrag.HitTest(f, new System.Drawing.PointF(x, y), 8, true);
                Equal(CropHandle.Rotate, hit(200, 150));      // the crossing
                Equal(CropHandle.Rotate, hit(204, 120));      // near the vertical line
                Equal(CropHandle.Rotate, hit(130, 146));      // near the horizontal line
                Equal(CropHandle.Move, hit(150, 120));        // inside, away from the lines
                Equal(CropHandle.N, hit(200, 100));           // the end of the line is on the edge: the edge is held
                Equal(CropHandle.NW, hit(100, 100));
                Equal(CropHandle.None, hit(200, 250));
                // the whole picture: it cannot be moved, but it can be turned
                Equal(CropHandle.Rotate, CropDrag.HitTest(f, new System.Drawing.PointF(200, 150), 8, false));
                Equal(CropHandle.None, CropDrag.HitTest(f, new System.Drawing.PointF(150, 120), 8, false));
            });
            Test("Wallpaper: a part that is kept draws what Render draws, for every size", () =>
            {
                using (var src = new System.Drawing.Bitmap(12, 8))
                {
                    for (int y = 0; y < 8; y++)
                        for (int x = 0; x < 12; x++) src.SetPixel(x, y, System.Drawing.Color.FromArgb(x * 20, y * 30, (x * y * 7) % 256));
                    var plain = new WallpaperOptions();
                    var flipped = new WallpaperOptions { Flip = true };
                    var cut = new WallpaperOptions { Flip = true, Crop = new WallpaperCrop(0.25, 0.1, 0.8, 0.9), Rotation = new WallpaperRotation(30, 0.8) };
                    foreach (WallpaperOptions o in new[] { plain, flipped, cut })
                    {
                        using (Wallpaper.Part part = Wallpaper.CutPart(src, o))
                        {
                            foreach (var size in new[] { new System.Drawing.Size(20, 14), new System.Drawing.Size(9, 30) })
                            {
                                using (var a = Wallpaper.Render(src, size.Width, size.Height, o))
                                using (var b = Wallpaper.Render(part, size.Width, size.Height, o, false))
                                using (var rough = Wallpaper.Render(part, size.Width, size.Height, o, true))
                                {
                                    bool same = true;
                                    for (int y = 0; y < size.Height; y++)
                                        for (int x = 0; x < size.Width; x++) if (a.GetPixel(x, y) != b.GetPixel(x, y)) same = false;
                                    True(same, "the same pixels");
                                    True(rough.Size == size, "the rough one has the same size");
                                }
                            }
                        }
                    }
                    True(src.GetPixel(1, 0).R == 20, "the picture itself is still there, and unchanged");
                }
            });
            Test("Wallpaper.Render turns the picture before it cuts the part out", () =>
            {
                // a square picture: red on the left half, blue on the right half
                using (var src = new System.Drawing.Bitmap(40, 40))
                {
                    for (int y = 0; y < 40; y++)
                        for (int x = 0; x < 40; x++)
                            src.SetPixel(x, y, x < 20 ? System.Drawing.Color.FromArgb(255, 0, 0) : System.Drawing.Color.FromArgb(0, 0, 255));
                    // not turned: the same as before
                    var plain = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false };
                    var zero = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Rotation = new WallpaperRotation(0, 1) };
                    using (var a = Wallpaper.Render(src, 20, 20, plain))
                    using (var b = Wallpaper.Render(src, 20, 20, zero))
                    {
                        bool same = true;
                        for (int y = 0; y < 20; y++)
                            for (int x = 0; x < 20; x++) if (a.GetPixel(x, y) != b.GetPixel(x, y)) same = false;
                        True(same, "not turned: the same pixels");
                    }
                    // a quarter turn clockwise: the left half (red) goes to the top
                    var o = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Rotation = new WallpaperRotation(90, 1) };
                    using (var r = Wallpaper.Render(src, 20, 20, o))
                    {
                        True(r.GetPixel(10, 3).R > 200 && r.GetPixel(10, 3).B < 60, "top is red: " + r.GetPixel(10, 3));
                        True(r.GetPixel(10, 16).B > 200 && r.GetPixel(10, 16).R < 60, "bottom is blue: " + r.GetPixel(10, 16));
                        bool opaque = true;
                        for (int y = 0; y < 20; y++)
                            for (int x = 0; x < 20; x++) if (r.GetPixel(x, y).A < 250) opaque = false;
                        True(opaque, "no transparent pixel");
                    }
                    // a part of the turned picture: the top left quarter of the turned picture is red
                    var p = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Rotation = new WallpaperRotation(90, 1), Crop = new WallpaperCrop(0, 0, 0.5, 0.5) };
                    using (var r = Wallpaper.Render(src, 10, 10, p))
                    {
                        bool allRed = true;
                        for (int y = 0; y < 8; y++)
                            for (int x = 0; x < 10; x++) { var c = r.GetPixel(x, y); if (c.R < 245 || c.B > 10) allRed = false; }
                        True(allRed, "the part is red");
                    }
                    True(!new WallpaperOptions().SameAs(new WallpaperOptions { Rotation = new WallpaperRotation(5, 1) }), "options differ by the rotation");
                    // the picture was made smaller in the preview (zoom 0.5): the frame in the middle half of the preview is the whole picture
                    var zoomed = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Rotation = new WallpaperRotation(90, 0.5), Crop = new WallpaperCrop(0.25, 0.25, 0.75, 0.75) };
                    using (var r = Wallpaper.Render(src, 20, 20, zoomed))
                    {
                        True(r.GetPixel(10, 3).R > 200 && r.GetPixel(10, 3).B < 60, "zoom: top is red: " + r.GetPixel(10, 3));
                        True(r.GetPixel(10, 16).B > 200 && r.GetPixel(10, 16).R < 60, "zoom: bottom is blue: " + r.GetPixel(10, 16));
                    }
                    // the frame is the whole preview: with the zoom the picture is 40 px (the middle half), the rest is transparent
                    var wide = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Rotation = new WallpaperRotation(90, 0.5) };
                    using (var r = Wallpaper.Render(src, 20, 20, wide))
                    {
                        True(r.GetPixel(10, 10).A > 250 && r.GetPixel(1, 1).A < 5, "zoom: the corner is outside the picture: " + r.GetPixel(1, 1));
                    }
                    // a frame that reaches outside the picture: transparent there
                    var outside = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Crop = new WallpaperCrop(-0.5, 0, 1, 1), LimitCrop = false };
                    using (var r = Wallpaper.Render(src, 30, 20, outside))
                    {
                        System.Drawing.Color g0 = r.GetPixel(2, 10), c0 = r.GetPixel(25, 10);
                        True(g0.A < 5, "outside is transparent: " + g0);
                        True(c0.A > 250, "inside is the picture: " + c0);
                    }
                }
            });
            Test("Wallpaper flip", () =>
            {
                // the frame and the turn on the turned-over picture
                Equal("0.6,0.1,0.9,0.8", WallpaperCrop.Parse("0.1,0.1,0.4,0.8").Mirror().Format());
                Equal("0,0,1,1", WallpaperCrop.Full.Mirror().Format());
                Equal("0.1,0.1,0.4,0.8", WallpaperCrop.Parse("0.1,0.1,0.4,0.8").Mirror().Mirror().Format());
                Equal("-0.5,0,1.2,1", WallpaperCrop.Parse("-0.2,0,1.5,1").Mirror().Format());
                True(new WallpaperRotation(40, 0.8).Mirror().SameAs(new WallpaperRotation(-40, 0.8)), "the angle goes the other way");
                True(new WallpaperRotation(180, 0.7).Mirror().SameAs(new WallpaperRotation(180, 0.7)), "180 stays");
                True(WallpaperRotation.None.Mirror().IsIdentity, "not turned stays");
                // the wallpaper is made from the turned-over picture: left red, right blue becomes left blue, right red
                using (var src = new System.Drawing.Bitmap(20, 20))
                {
                    for (int y = 0; y < 20; y++)
                        for (int x = 0; x < 20; x++)
                            src.SetPixel(x, y, x < 10 ? System.Drawing.Color.Red : System.Drawing.Color.Blue);
                    var plain = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false };
                    using (var r = Wallpaper.Render(src, 20, 20, plain))
                        True(r.GetPixel(2, 10).R > 200 && r.GetPixel(17, 10).B > 200, "not turned over");
                    var flipped = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Flip = true };
                    using (var r = Wallpaper.Render(src, 20, 20, flipped))
                        True(r.GetPixel(2, 10).B > 200 && r.GetPixel(17, 10).R > 200, "turned over: " + r.GetPixel(2, 10) + " " + r.GetPixel(17, 10));
                    True(src.GetPixel(2, 10).R > 200, "the source picture is not changed");
                    // the frame is on the turned-over picture: the right half of it is the red part
                    var part = new WallpaperOptions { Fit = WallpaperFit.FitBoth, KeepRatio = false, Flip = true, Crop = new WallpaperCrop(0.5, 0, 1, 1) };
                    using (var r = Wallpaper.Render(src, 20, 20, part))
                        True(r.GetPixel(10, 10).R > 200 && r.GetPixel(10, 10).B < 60, "right half of the turned-over picture is red");
                    True(!plain.SameAs(flipped), "the flip is part of the options");
                }
            });
            Test("Row transparency steps", () =>
            {
                Equal(0, RowTransparencyScale.Clamp(-5)); Equal(45, RowTransparencyScale.Clamp(47)); Equal(90, RowTransparencyScale.Clamp(200));
            });

            // ---- RowPlacement (area 100 px high, rows 32 px)
            Test("StackOffset is 0 when hanging", () => Equal(0, RowPlacement.StackOffset(false, 100, 1, 32)));
            Test("StackOffset pushes the rows to the bottom", () =>
            {
                Equal(68, RowPlacement.StackOffset(true, 100, 1, 32));
                Equal(4, RowPlacement.StackOffset(true, 100, 3, 32));
                Equal(100, RowPlacement.StackOffset(true, 100, 0, 32));
            });
            Test("StackOffset is 0 when the rows fill or exceed the area", () =>
            {
                Equal(0, RowPlacement.StackOffset(true, 96, 3, 32));
                Equal(0, RowPlacement.StackOffset(true, 100, 4, 32));
                Equal(0, RowPlacement.StackOffset(true, 0, 1, 32));
            });
            Test("RowTop adds the offset and subtracts the scroll", () =>
            {
                Equal(0 + 4 + 64, RowPlacement.RowTop(0, 4, 2, 32, 0));
                Equal(62 + 0 + 64 - 10, RowPlacement.RowTop(62, 0, 2, 32, 10));
            });
            Test("stacked: the last row ends where the area ends", () =>
            {
                int off = RowPlacement.StackOffset(true, 100, 3, 32);
                Equal(100, RowPlacement.RowTop(0, off, 2, 32, 0) + 32);
            });
            Test("IndexFromY inside the rows", () =>
            {
                Equal(0, RowPlacement.IndexFromY(62, 62, 300, 0, 0, 32, 5));
                Equal(1, RowPlacement.IndexFromY(94, 62, 300, 0, 0, 32, 5));
                Equal(2, RowPlacement.IndexFromY(94, 62, 300, 0, 32, 32, 5));
            });
            Test("IndexFromY: the space above the first stacked row is not a row", () =>
            {
                // 3 rows at the bottom of an area 0..100 (offset 4): y 0..3 is empty, y 4 is the first row
                Equal(-1, RowPlacement.IndexFromY(0, 0, 100, 4, 0, 32, 3));
                Equal(-1, RowPlacement.IndexFromY(3, 0, 100, 4, 0, 32, 3));
                Equal(0, RowPlacement.IndexFromY(4, 0, 100, 4, 0, 32, 3));
                Equal(2, RowPlacement.IndexFromY(99, 0, 100, 4, 0, 32, 3));
                Equal(-1, RowPlacement.IndexFromY(-1, 0, 100, 4, 0, 32, 3));
                Equal(-1, RowPlacement.IndexFromY(10, 0, 100, 40, 0, 32, 2)); // a gap of 40 above: y 10 is in it, not in row 0 (a division on -30 would give 0)
            });
            Test("IndexFromY: below the area, below the last row, no rows", () =>
            {
                Equal(-1, RowPlacement.IndexFromY(100, 0, 100, 4, 0, 32, 3));
                Equal(-1, RowPlacement.IndexFromY(150, 62, 300, 0, 0, 32, 2));
                Equal(-1, RowPlacement.IndexFromY(70, 62, 300, 0, 0, 32, 0));
                Equal(-1, RowPlacement.IndexFromY(70, 62, 300, 0, 0, 0, 3));
            });
            Test("MaxScroll", () =>
            {
                Equal(0, RowPlacement.MaxScroll(3, 32, 100));
                Equal(28, RowPlacement.MaxScroll(4, 32, 100));
                Equal(0, RowPlacement.MaxScroll(0, 32, 100));
            });
            Test("FromBottom and ScrollFromBottom go back and forth", () =>
            {
                // 10 rows, area 100: max scroll 220
                Equal(0, RowPlacement.FromBottom(220, 10, 32, 100));
                Equal(220, RowPlacement.FromBottom(0, 10, 32, 100));
                Equal(100, RowPlacement.FromBottom(120, 10, 32, 100));
                Equal(120, RowPlacement.ScrollFromBottom(100, 10, 32, 100));
                // one row more: the same distance from the bottom keeps the view of the bottom rows
                Equal(152, RowPlacement.ScrollFromBottom(100, 11, 32, 100));
                // clamps
                Equal(0, RowPlacement.ScrollFromBottom(9999, 10, 32, 100));
                Equal(220, RowPlacement.ScrollFromBottom(-5, 10, 32, 100));
                Equal(0, RowPlacement.ScrollFromBottom(0, 2, 32, 100));
            });
            Test("OldRowTop", () => Equal(10 + 3 * 32, RowPlacement.OldRowTop(10, 3, 32)));
            Test("WallpaperSpan hanging", () =>
            {
                int t, b;
                RowPlacement.WallpaperSpan(false, false, 62, 300, 62, 3, 32, 0, out t, out b);
                Equal(62 + 96, t); Equal(300, b);
                RowPlacement.WallpaperSpan(false, true, 62, 300, 62, 3, 32, 0, out t, out b);
                Equal(62, t); Equal(300, b);
                RowPlacement.WallpaperSpan(false, false, 62, 300, 62 - 500, 30, 32, 500, out t, out b);
                True(b <= t, "no wallpaper when the rows fill the area");
            });
            Test("WallpaperSpan stacked", () =>
            {
                int t, b;
                RowPlacement.WallpaperSpan(true, false, 0, 200, 104, 3, 32, 0, out t, out b);
                Equal(0, t); Equal(104, b);
                RowPlacement.WallpaperSpan(true, true, 0, 200, 104, 3, 32, 0, out t, out b);
                Equal(0, t); Equal(200, b);
                RowPlacement.WallpaperSpan(true, false, 0, 200, -50, 10, 32, 0, out t, out b);
                True(b <= t, "no wallpaper when the rows fill the area");
            });

            // ---- sheets that could not be read, and folders that could not be read
            Func<FolderModel> twoFolders = () =>
            {
                var m = new FolderModel();
                m.Reconcile(new[] { "a", "b", "c", "d" });
                m.CreateFolder("F", new[] { "b", "c" });
                return m;
            };
            Test("FillUnreadKeys: an unread sheet keeps the key it is known by, wherever it is now", () =>
            {
                var keys = new List<string> { "u:1", "a", "u:3" };
                var unread = new HashSet<int> { 0, 2 };
                FolderModel.FillUnreadKeys(keys, new[] { "C", "A", "New" }, unread, new[] { "a", "b", "c" }, new[] { "A", "B", "C" });
                Seq(new[] { "c", "a", "u:3" }, keys);
                Seq(new[] { "2" }, unread.Select(i => i.ToString()));
            });
            Test("FillUnreadKeys: a guess, or a key in use, is not taken over", () =>
            {
                var keys = new List<string> { "u:1", "u:2", "b" };
                var unread = new HashSet<int> { 0, 1 };
                FolderModel.FillUnreadKeys(keys, new[] { "A", "B", "X" }, unread, new[] { "u:1", "b" }, new[] { "A", "B" });
                Seq(new[] { "u:1", "u:2", "b" }, keys);
                Equal(2, unread.Count);
            });
            Test("WouldLoseMembers looks at the sheets in folders only", () =>
            {
                FolderModel m = twoFolders();
                True(!m.WouldLoseMembers(new[] { "a", "b", "c", "d" }), "all there");
                True(!m.WouldLoseMembers(new[] { "u:1", "b", "c", "d" }), "a sheet outside any folder");
                True(m.WouldLoseMembers(new[] { "a", "b", "u:3", "d" }), "a sheet of a folder");
                True(!new FolderModel().WouldLoseMembers(new[] { "u:1" }), "no folders");
            });
            Test("NotRead is not the same as no folders", () =>
            {
                True(FolderModel.NotRead().Unreadable, "unreadable");
                True(!FolderModel.NotRead().HasFolders, "empty");
                True(!FolderModel.Parse("").Unreadable, "no part");
            });

            // ---- the log
            string logFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "vtab_log_" + Guid.NewGuid().ToString("N"));
            string realLog = AddInLog.Folder;
            AddInLog.Folder = logFolder;
            try
            {
                Test("The log writes the same trouble once a minute, with the number left out, and no message text", () =>
                {
                    var t0 = new DateTime(2026, 1, 1);
                    AddInLog.Note("sync", "X", t0);
                    AddInLog.Note("sync", "X", t0.AddSeconds(10));
                    AddInLog.Note("sync", "X", t0.AddSeconds(59));
                    AddInLog.Note("other", "X", t0.AddSeconds(59));
                    AddInLog.Note("sync", "X", t0.AddSeconds(61));
                    AddInLog.Error("save", new InvalidOperationException("secret name"));
                    string[] lines = System.IO.File.ReadAllLines(AddInLog.FilePath);
                    Equal(4, lines.Length);
                    True(lines[2].EndsWith("! sync: X (+2)"), lines[2]);
                    True(lines[3].Contains("InvalidOperationException 0x") && !lines[3].Contains("secret"), lines[3]);
                });
                Test("A log that has grown too large begins again", () =>
                {
                    System.IO.File.WriteAllText(AddInLog.FilePath, new string('x', 600 * 1024));
                    AddInLog.Info("new");
                    Equal(1, System.IO.File.ReadAllLines(AddInLog.FilePath).Length);
                    True(System.IO.File.Exists(System.IO.Path.Combine(logFolder, "addin_log.old.txt")), "old file");
                });
                Test("A log that cannot be written disturbs nobody", () =>
                {
                    AddInLog.Folder = "?:\\nowhere";
                    AddInLog.Info("x");
                });
            }
            finally
            {
                AddInLog.Folder = realLog;
                try { System.IO.Directory.Delete(logFolder, true); } catch (Exception) { }
            }

            Console.WriteLine(_run + " tests, " + _failed + " failed");
            return _failed;
        }
    }
}
