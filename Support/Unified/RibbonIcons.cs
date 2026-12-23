using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace OfficeTools.Unified
{
    // Original lightweight Office Tools outline glyphs, logical 32 units.
    // Transparent interiors; high contrast uses system ink.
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
            Color ink = high ? SystemColors.WindowText : Color.FromArgb(78,88,102);
            Color paper = high ? SystemColors.Window : Color.Transparent;
            Color blue = high ? ink : Color.FromArgb(64,124,170);
            Color amber = high ? ink : Color.FromArgb(168,127,59);
            Color green = high ? ink : Color.FromArgb(50,130,117);
            using (var g = Graphics.FromImage(bitmap))
            using (var p = new Pen(ink, 1.35f))
            using (var accent = new Pen(blue, 1.6f))
            using (var fill = new SolidBrush(paper))
            using (var yellow = new SolidBrush(high ? paper : Color.Transparent))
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
                        break;
                    case "OfficeToolsFile":
                        var page=new[]{new PointF(6,3),new PointF(19,3),new PointF(26,10),new PointF(26,29),new PointF(6,29)};
                        g.FillPolygon(fill,page);g.DrawPolygon(p,page);
                        g.DrawLines(p,new[]{new PointF(19,3),new PointF(19,10),new PointF(26,10)});
                        g.DrawLine(accent,10,16,22,16);g.DrawLine(accent,10,21,19,21);break;
                    case "OfficeToolsFolder":
                        var folder=new[]{new PointF(3,8),new PointF(12,8),new PointF(15,12),new PointF(29,12),new PointF(27,27),new PointF(3,27)};
                        accent.Color=amber;g.DrawPolygon(accent,folder);g.DrawLine(p,4,16,27,16);break;
                    case "OfficeToolsTree":
                        Envelope(g,p,fill,3,4,17,10);
                        g.DrawLines(accent,new[]{new PointF(8,16),new PointF(8,24),new PointF(14,24)});
                        Envelope(g,p,fill,15,19,14,9);break;
                    case "OfficeToolsAgenda":
                        g.FillRectangle(fill,4,7,24,22);g.DrawRectangle(p,4,7,24,22);g.DrawLine(accent,5,13,27,13);
                        g.DrawLine(p,10,3,10,9);g.DrawLine(p,22,3,22,9);
                        using(var b=new SolidBrush(blue)) { g.FillEllipse(b,9,17,3,3);g.FillEllipse(b,18,17,3,3);g.FillEllipse(b,9,23,3,3); }
                        break;
                    case "OfficeToolsSettings":
                        
                        foreach(int y in new[]{9,16,23})g.DrawLine(p,4,y,28,y);
                        accent.Color=green;
                        g.DrawLine(accent,13,6,13,12);g.DrawLine(accent,20,13,20,19);g.DrawLine(accent,15,20,15,26);break;
                    case "TreeExpand":
                    case "TreeCollapse":
                        // A directional arrow beside a schematic branch, not +/- on a single node.
                        bool expand=id=="TreeExpand";
                        g.DrawLine(accent,7,5,7,27);
                        if(expand)
                            g.DrawLines(accent,new[]{new PointF(3,22),new PointF(7,27),new PointF(11,22)});
                        else
                            g.DrawLines(accent,new[]{new PointF(3,10),new PointF(7,5),new PointF(11,10)});
                        g.DrawLine(p,15,7,28,7);
                        g.DrawLine(p,18,14,28,14);
                        if(expand) {
                            g.DrawLine(p,21,21,28,21);
                            g.DrawLine(p,21,27,28,27);
                        }
                        break;
                    case "TreeAttachments":
                        // One continuous curve with nested turns: no disconnected arc ends.
                        using(var clip=new GraphicsPath()){
                            clip.StartFigure();clip.AddLine(21,10,10,21);
                            clip.AddBezier(10,21,5,26,12,31,17,26);
                            clip.AddLine(17,26,28,15);
                            clip.AddBezier(28,15,34,8,24,0,18,6);
                            clip.AddLine(18,6,7,17);
                            clip.AddBezier(7,17,4,20,8,24,11,21);
                            clip.AddLine(11,21,23,9);
                            p.Width=2.2f;g.DrawPath(p,clip);
                        }break;
                    case "TreeExportMail":
                        Envelope(g,p,fill,3,7,21,14);
                        ExportArrow(g,accent,20,23);break;
                    case "TreeExportBranch":
                        Envelope(g,p,fill,3,3,15,10);
                        g.DrawLines(p,new[]{new PointF(7,14),new PointF(7,22),new PointF(12,22)});
                        Envelope(g,p,fill,13,17,13,9);
                        ExportArrow(g,accent,22,27);break;
                    case "TreeExportAll":
                        g.DrawRectangle(p,3,3,19,12);g.DrawRectangle(p,5,7,19,12);
                        Envelope(g,p,fill,7,11,19,12);
                        ExportArrow(g,accent,20,26);break;
                    case "TreeExportArchive":
                        // Zip archive: folded page with recognisable zipper.
                        g.DrawPolygon(p,new[]{new PointF(6,3),new PointF(19,3),new PointF(26,10),new PointF(26,29),new PointF(6,29)});
                        g.DrawLines(p,new[]{new PointF(19,3),new PointF(19,10),new PointF(26,10)});
                        accent.Color=amber;
                        foreach(int y in new[]{6,10,14,18})g.DrawLine(accent,12+(y%8==6?0:3),y,16+(y%8==6?0:3),y);
                        g.DrawRectangle(accent,13,22,5,4);break;
                    case "TreeRefresh":
                        g.DrawArc(accent,6,6,20,20,35,285);
                        g.DrawLines(accent,new[]{new PointF(26,4),new PointF(26,13),new PointF(17,13)});break;
                    default: bitmap.Dispose(); return null;
                }
            }
            return bitmap;
        }
        private static void ExportArrow(Graphics g,Pen pen,int x,int y)
        {
            g.DrawLine(pen,x-7,y,x+7,y);
            g.DrawLines(pen,new[]{new PointF(x+3,y-4),new PointF(x+7,y),new PointF(x+3,y+4)});
        }
        private static void Envelope(Graphics g, Pen p, Brush fill, int x,int y,int w,int h)
        {
            g.FillRectangle(fill,x,y,w,h);g.DrawRectangle(p,x,y,w,h);
            g.DrawLines(p,new[]{new PointF(x,y),new PointF(x+w/2f,y+h*0.57f),new PointF(x+w,y)});
        }
    }
}
