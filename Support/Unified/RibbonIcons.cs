using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace OfficeTools.Unified
{
    // Original Office Tools glyphs, drawn at logical 32 units. Pale interiors
    // preserve contrast on Office's light/dark ribbon; high contrast uses system ink.
    internal static class RibbonIcons
    {
        private sealed class PictureAdapter : AxHost
        {
            private PictureAdapter() : base("") {}
            internal static object Convert(Image image) { return GetIPictureDispFromPicture(image); }
        }
        internal static object Load(string id)
        {
            using (var bitmap = Render(id, 32))
                return bitmap == null ? null : PictureAdapter.Convert(bitmap);
        }
        internal static Bitmap Render(string id, int size)
        {
            if (size < 16 || size > 96) throw new ArgumentOutOfRangeException("size");
            var bitmap = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            bool high = SystemInformation.HighContrast;
            Color ink = high ? SystemColors.WindowText : Color.FromArgb(32,38,46);
            Color paper = high ? SystemColors.Window : Color.FromArgb(250,251,253);
            Color blue = high ? ink : Color.FromArgb(39,112,186);
            Color amber = high ? ink : Color.FromArgb(206,139,32);
            Color green = high ? ink : Color.FromArgb(0,132,115);
            using (var g = Graphics.FromImage(bitmap))
            using (var p = new Pen(ink, 2.2f))
            using (var accent = new Pen(blue, 2.6f))
            using (var fill = new SolidBrush(paper))
            using (var yellow = new SolidBrush(high ? paper : Color.FromArgb(252,219,141)))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(size/32f,size/32f);
                p.LineJoin = accent.LineJoin = LineJoin.Round;
                p.StartCap = p.EndCap = accent.StartCap = accent.EndCap = LineCap.Round;
                switch(id)
                {
                    case "OfficeTools1C":
                        // Linked capsules; amber marks the business-system link.
                        g.FillEllipse(fill,3,7,17,11); g.DrawEllipse(p,3,7,17,11);
                        g.FillEllipse(fill,12,14,17,11); accent.Color=amber; g.DrawEllipse(accent,12,14,17,11);
                        g.DrawLine(p,11,16,19,16); break;
                    case "OfficeToolsFile":
                        var page=new[]{new PointF(6,3),new PointF(19,3),new PointF(26,10),new PointF(26,29),new PointF(6,29)};
                        g.FillPolygon(fill,page);g.DrawPolygon(p,page);
                        g.DrawLines(p,new[]{new PointF(19,3),new PointF(19,10),new PointF(26,10)});
                        g.DrawLine(accent,10,16,22,16);g.DrawLine(accent,10,21,19,21);break;
                    case "OfficeToolsFolder":
                        var folder=new[]{new PointF(3,8),new PointF(12,8),new PointF(15,12),new PointF(29,12),new PointF(27,27),new PointF(3,27)};
                        g.FillPolygon(yellow,folder);g.DrawPolygon(p,folder);g.DrawLine(p,4,16,27,16);break;
                    case "OfficeToolsTree":
                        g.DrawLines(accent,new[]{new PointF(8,10),new PointF(8,24),new PointF(16,24)});
                        g.DrawLine(accent,8,17,16,17);
                        Envelope(g,p,fill,3,3,18,9);
                        Envelope(g,p,fill,16,13,13,8);
                        Envelope(g,p,fill,16,23,13,7);break;
                    case "OfficeToolsAgenda":
                        g.FillRectangle(fill,4,7,24,22);g.DrawRectangle(p,4,7,24,22);g.DrawLine(accent,5,13,27,13);
                        g.DrawLine(p,10,3,10,9);g.DrawLine(p,22,3,22,9);
                        using(var b=new SolidBrush(blue)) { g.FillRectangle(b,9,17,4,4);g.FillRectangle(b,17,17,4,4);g.FillRectangle(b,9,23,4,3); }
                        break;
                    case "OfficeToolsSettings":
                        g.FillRectangle(fill,5,3,22,26);g.DrawRectangle(p,5,3,22,26);
                        foreach(int y in new[]{9,16,23})g.DrawLine(p,9,y,23,y);
                        accent.Color=green;
                        g.DrawLine(accent,13,6,13,12);g.DrawLine(accent,20,13,20,19);g.DrawLine(accent,15,20,15,26);break;
                    case "TreeExpand":
                    case "TreeCollapse":
                        // Branch controls use shape as well as color.
                        g.FillRectangle(fill,4,4,24,24);g.DrawRectangle(p,4,4,24,24);
                        g.DrawLine(accent,9,16,23,16);
                        if(id=="TreeExpand")g.DrawLine(accent,16,9,16,23);
                        break;
                    case "TreeRefresh":
                        g.FillEllipse(fill,3,3,26,26);g.DrawArc(accent,6,6,20,20,35,285);
                        g.DrawLines(accent,new[]{new PointF(26,4),new PointF(26,13),new PointF(17,13)});break;
                    default: bitmap.Dispose(); return null;
                }
            }
            return bitmap;
        }
        private static void Envelope(Graphics g, Pen p, Brush fill, int x,int y,int w,int h)
        {
            g.FillRectangle(fill,x,y,w,h);g.DrawRectangle(p,x,y,w,h);
            g.DrawLines(p,new[]{new PointF(x,y),new PointF(x+w/2f,y+h*0.57f),new PointF(x+w,y)});
        }
    }
}
