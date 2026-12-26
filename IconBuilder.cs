using System;
using System.IO;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
class IconBuilder {
 static GraphicsPath Box(int x,int y,int w,int h,int r) {
  var p=new GraphicsPath();int d=2*r;
  p.AddArc(x,y,d,d,180,90);p.AddArc(x+w-d,y,d,d,270,90);
  p.AddArc(x+w-d,y+h-d,d,d,0,90);p.AddArc(x,y+h-d,d,d,90,90);p.CloseFigure();return p;
 }
 static byte[] Draw(int size){
  using(var b=new Bitmap(size,size,PixelFormat.Format32bppArgb))
  using(var g=Graphics.FromImage(b)){
   g.SmoothingMode=SmoothingMode.AntiAlias;
   g.ScaleTransform(size/256f,size/256f);
   using(var baseBox=Box(8,8,240,240,55))
   using(var blue=new LinearGradientBrush(new Point(42,8),new Point(190,245),Color.FromArgb(25,145,250),Color.FromArgb(15,44,144)))g.FillPath(blue,baseBox);
   using(var envelope=Box(34,60,188,138,20))
   using(var white=new LinearGradientBrush(new Point(0,65),new Point(0,194),Color.White,Color.FromArgb(190,225,255))){
    g.FillPath(white,envelope);
    g.SetClip(envelope);
    using(var pen=new Pen(Color.FromArgb(28,91,188),size<32?15:11)){
     pen.LineJoin=LineJoin.Round;
     g.DrawLines(pen,new[]{new Point(24,72),new Point(128,146),new Point(234,72)});
    }
    g.ResetClip();
   }
   using(var rim=new SolidBrush(Color.FromArgb(14,57,148)))g.FillEllipse(rim,123,123,133,133);
   using(var green=new LinearGradientBrush(new Point(190,134),new Point(190,246),Color.FromArgb(28,224,190),Color.FromArgb(0,146,153)))g.FillEllipse(green,133,133,113,113);
   using(var p=new Pen(Color.White,size<32?18:14)){
    p.StartCap=LineCap.Round;p.EndCap=LineCap.Round;p.LineJoin=LineJoin.Round;
    g.DrawLine(p,189,159,189,212);
    g.DrawLines(p,new[]{new Point(164,189),new Point(189,214),new Point(214,189)});
   }
   using(var stream=new MemoryStream()){b.Save(stream,ImageFormat.Png);return stream.ToArray();}
  }
 }
 static void Main(){
  int[] dims={16,20,24,32,40,48,64,96,128,256};
  var data=Array.ConvertAll(dims,Draw);
  using(var w=new BinaryWriter(File.Create("OutlookMCP.ico"))){
   w.Write((ushort)0);w.Write((ushort)1);w.Write((ushort)dims.Length);int offset=6+16*dims.Length;
   for(int i=0;i<dims.Length;i++){
    w.Write((byte)dims[i]);w.Write((byte)dims[i]);w.Write((ushort)0);w.Write((ushort)1);w.Write((ushort)32);
    w.Write(data[i].Length);w.Write(offset);offset+=data[i].Length;
   }
   foreach(var d in data)w.Write(d);
  }
  File.WriteAllBytes("preview.png",data[data.Length-1]);
 }
}
