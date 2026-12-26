using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OutlookMCP {
 internal class ThemedWindow:Form {
  const string Key=@"HKEY_CURRENT_USER\Software\OutlookMCP";
  enum Role {Base,Surface,Soft,Ink,Muted,Line,Accent,Violet,Amber,Red}
  readonly Color[] palette=new Color[10];
  readonly List<Action> bindings=new List<Action>();
  internal Color Tone(string name){return palette[(int)Enum.Parse(typeof(Role),name)];}
  internal Label State;
  string stateTone="Accent";
  internal void Status(string text,string tone){
   stateTone=tone;State.Text=text;State.ForeColor=Tone(tone);
  }
  internal bool Dark;
  readonly ActionButton theme;
  [System.Runtime.InteropServices.DllImport("dwmapi.dll")]
  static extern int DwmSetWindowAttribute(IntPtr hwnd,int attr,ref int value,int size);
  void CaptionColor(){
   if(!IsHandleCreated)return;
   try{int n=Dark?1:0;DwmSetWindowAttribute(Handle,20,ref n,4);}catch(ExternalException){}
  }
  internal void Apply(bool dark){
   Dark=dark;
   var colors=(dark?"101722 192435 263549 EDF4FF A7B8CF 35475F 62E1C5 BBA8FF FFBE69 FF9399":
    "EFF3F8 FFFFFF E8EEF6 18283E 53667D CEDAE7 006D60 6445AB 965200 B02B42").Split();
   for(int i=0;i<colors.Length;i++)palette[i]=ColorTranslator.FromHtml("#"+colors[i]);
   BackColor=Tone("Base");ForeColor=Tone("Ink");
   foreach(var update in bindings)update();
   State.ForeColor=Tone(stateTone);
   theme.Text=dark?"☀   Светлая тема":"☾   Тёмная тема";
   CaptionColor();Invalidate(true);
  }
  internal ThemedWindow(int width,int height,string subtitle,string status){
   SuspendLayout();DoubleBuffered=true;
   Font=Face(10.5f);AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
   StartPosition=FormStartPosition.CenterScreen;FormBorderStyle=FormBorderStyle.FixedSingle;
   MaximizeBox=false;ClientSize=new Size(width,height);
   using(var stream=typeof(ThemedWindow).Assembly.GetManifestResourceStream("OutlookMCP.Logo.png"))
   using(var original=Image.FromStream(stream)){
    var logo=new Bitmap(original);
    var mark=Put(this,new PictureBox{Image=logo,SizeMode=PictureBoxSizeMode.Zoom},23,21,44,44);
    mark.Disposed+=delegate{logo.Dispose();};
   }
   Caption(this,76,12,205,37,"OutlookMCP",19,"Ink",true);
   Caption(this,77,49,204,23,subtitle,10.5f,"Muted",false,true);
   State=Caption(this,width-319,21,130,43,status,11.5f,"Accent",true);
   State.TextAlign=ContentAlignment.MiddleRight;
   theme=ButtonAt(this,width-171,25,147,36,"");
   theme.Click+=delegate{
    Apply(!Dark);
    try{Registry.SetValue(Key,"Dark",Dark?1:0);}
    catch(Exception){MessageBox.Show(this,"Тема изменена только для этого окна.");}
   };
   bool night=true;
   try{night=Convert.ToInt32(Registry.GetValue(Key,"Dark",1)??1)!=0;}catch(Exception){}
   HandleCreated+=delegate{CaptionColor();};
   Apply(night);
  }
  internal void Ready(){
   ResumeLayout(true);
   int max=Screen.FromControl(this).WorkingArea.Height;
   if(Height>max){AutoScroll=true;AutoScrollMinSize=ClientSize;Size=new Size(Width+SystemInformation.VerticalScrollBarWidth,max);}
  }
  internal static Font Face(float size,bool bold=false){return new Font(bold?"Segoe UI Semibold":"Segoe UI",size);}
  internal static T Put<T>(Control parent,T c,int x,int y,int w,int h,string text="") where T:Control{
   c.Bounds=new Rectangle(x,y,w,h);c.Text=text;parent.Controls.Add(c);return c;
  }
  internal void Colors(Control c,string bg,string fg="Ink"){
   Action update=delegate{c.BackColor=Tone(bg);c.ForeColor=Tone(fg);};
   bindings.Add(update);update();
  }
  internal Label Caption(Control parent,int x,int y,int w,int h,string text,float size=10.5f,string tone="Ink",bool bold=false,bool mono=false){
   var label=Put(parent,new Label{Font=mono?new Font("Consolas",size):Face(size,bold),UseMnemonic=false,
    TextAlign=ContentAlignment.MiddleLeft,BackColor=Color.Transparent},x,y,w,h,text);
   Action update=delegate{label.ForeColor=Tone(tone);};bindings.Add(update);update();return label;
  }
  internal Panel Card(Control parent,int x,int y,int w,int h,string bg="Surface"){
   var card=Put(parent,new Panel(),x,y,w,h);Colors(card,bg);
   card.Paint+=delegate(object sender,PaintEventArgs e){
    e.Graphics.Clear(parent.BackColor);Round(e.Graphics,card.ClientRectangle,card.BackColor,card.BackColor,12);
   };
   return card;
  }
  internal void Rule(Control parent,int y,int width){
   Colors(Put(parent,new Panel(),16,y,width-32,1),"Line");
  }
  internal ActionButton ButtonAt(Control parent,int x,int y,int w,int h,string text,bool primary=false){
   return Put(parent,new ActionButton{Owner=this,Primary=primary},x,y,w,h,text);
  }
  internal Choice Option(Control parent,int x,int y,int w,int h,string name){
   return Put(parent,new Choice{Owner=this},x,y,w,h,name);
  }
  static void Round(Graphics g,Rectangle bounds,Color fill,Color border,int radius){
   using(var path=new GraphicsPath()){
    int d=radius*2,x=bounds.Left,y=bounds.Top,r=bounds.Right-1,b=bounds.Bottom-1;
    path.AddArc(x,y,d,d,180,90);path.AddArc(r-d,y,d,d,270,90);
    path.AddArc(r-d,b-d,d,d,0,90);path.AddArc(x,b-d,d,d,90,90);path.CloseFigure();
    g.SmoothingMode=SmoothingMode.AntiAlias;
    using(var brush=new SolidBrush(fill))g.FillPath(brush,path);
    using(var pen=new Pen(border))g.DrawPath(pen,path);
   }
  }
  internal class ActionButton:Button{
   internal ThemedWindow Owner;
   internal bool Primary,Active=false;
   bool hover,down;
   internal ActionButton(){
    FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;Cursor=Cursors.Hand;DoubleBuffered=true;Font=Face(10.5f,true);
   }
   protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hover=true;Invalidate();}
   protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hover=down=false;Invalidate();}
   protected override void OnMouseDown(MouseEventArgs e){base.OnMouseDown(e);down=true;Invalidate();}
   protected override void OnMouseUp(MouseEventArgs e){down=false;Invalidate();base.OnMouseUp(e);}
   protected override void OnPaint(PaintEventArgs e){
    var g=e.Graphics;g.Clear(Parent.BackColor);
    bool main=Primary&&Enabled;
    var bg=Owner.Tone(main?"Accent":"Soft");
    var fg=Owner.Tone(!Enabled?"Muted":main?"Base":Active?"Accent":"Ink");
    var edge=Focused&&ShowFocusCues?Owner.Tone("Ink"):Active||hover&&Enabled?Owner.Tone("Accent"):bg;
    Round(g,ClientRectangle,down?Owner.Tone("Line"):bg,edge,7);
    TextRenderer.DrawText(g,Text,Font,ClientRectangle,down?Owner.Tone("Ink"):fg,
     TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPrefix);
   }
  }
  internal class Choice:CheckBox{
   internal ThemedWindow Owner;
   internal Choice(){DoubleBuffered=true;Cursor=Cursors.Hand;AutoSize=false;Font=Face(11,true);}
   protected override void OnCheckedChanged(EventArgs e){base.OnCheckedChanged(e);Invalidate();}
   protected override void OnPaint(PaintEventArgs e){
    var g=e.Graphics;g.Clear(Parent.BackColor);
    int d=(int)(Font.Height*.95),y=(Height-d)/2;
    Color accent=Owner.Tone("Accent");
    Round(g,new Rectangle(3,y,d,d),Checked?accent:Owner.Tone("Soft"),Checked?accent:Owner.Tone("Muted"),4);
    if(Checked)using(var pen=new Pen(Owner.Tone("Base"),2))g.DrawLines(pen,new[]{new Point(3+d/5,y+d/2),new Point(3+d*2/5,y+d*3/4),new Point(3+d*4/5,y+d/4)});
    TextRenderer.DrawText(g,Text,Font,new Rectangle(d+14,0,Width-d-16,Height),Owner.Tone(!Enabled?"Muted":Checked?"Accent":"Ink"),
     TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|TextFormatFlags.SingleLine);
    if(Focused&&ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(ClientRectangle,-1,-1));
   }
  }
 }
}


