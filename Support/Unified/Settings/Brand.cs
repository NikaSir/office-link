using System;
using System.Drawing;
using System.IO;
using System.Reflection;

namespace OfficeTools
{
    internal static class Brand
    {
        internal static Bitmap Artwork(string ignored,int size)
        {
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icon"))
            using(var reader=new BinaryReader(stream))
            {
                reader.ReadUInt16();reader.ReadUInt16();int count=reader.ReadUInt16(),chosen=0,offset=0,length=0;
                for(int i=0;i<count;i++){
                    int w=reader.ReadByte();if(w==0)w=256;reader.ReadBytes(7);
                    int len=reader.ReadInt32(),at=reader.ReadInt32();
                    if(chosen==0||(chosen<size&&w>chosen)||(chosen>=size&&w>=size&&w<chosen)){chosen=w;offset=at;length=len;}
                }
                stream.Position=offset;
                using(var data=new MemoryStream(reader.ReadBytes(length)))using(var image=new Bitmap(data)){
                    var result=new Bitmap(size,size,System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                    using(var graphics=Graphics.FromImage(result)){graphics.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;graphics.DrawImage(image,0,0,size,size);}
                    return result;
                }
            }
        }
        internal static Icon WindowIcon()
        {
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icon"))
            using(var icon=new Icon(stream,32,32))return (Icon)icon.Clone();
        }
    }

}
