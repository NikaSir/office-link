using System;
using System.Drawing;
using System.Windows.Forms;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Security.Principal;
using Microsoft.Win32;
using OfficeTools.Unified;

[assembly: AssemblyTitle("Office Tools Add-in Settings")]
[assembly: AssemblyProduct("Office Tools Add-in")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyInformationalVersion("1.0.0-beta004")]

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

    internal static class SettingsProgram
    {
        [STAThread] static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                if(args.Length==2 && args[0]=="--ui-check")
                {
                    AddinSettings.Check();
                    string path=Path.Combine(Path.GetTempPath(),"OfficeToolsUI-"+Guid.NewGuid().ToString("N"),"settings.v1.txt");
                    try
                    {
                        using(var window=new SettingsWindow(path,false))
                        {
                            window.Show();Application.DoEvents();
                            window.VerifyUi(args[1]);
                            window.Close();
                        }
                        if(AddinSettings.ReadRaw(path)!=null || Directory.Exists(Path.GetDirectoryName(path)))throw new Exception("Cancel changed settings");
                    }
                    finally{if(Directory.Exists(Path.GetDirectoryName(path)))Directory.Delete(Path.GetDirectoryName(path),true);}
                    return;
                }
                if(args.Length!=0)return;
                using(var identity=WindowsIdentity.GetCurrent())
                {
                    bool first;
                    using(var gate=new Mutex(true,@"Local\OfficeTools.Addin.SettingsWindow."+identity.User.Value,out first))
                    {
                        if(!first){MessageBox.Show("Окно настроек уже открыто.","Office Tools");return;}
                        try{using(var window=new SettingsWindow(AddinSettings.SettingsPath,true))Application.Run(window);}
                        finally{gate.ReleaseMutex();}
                    }
                }
            }
            catch(Exception ex)
            {
                if(args.Length>0){if(args.Length==2&&args[0]=="--ui-check")File.WriteAllText(args[1]+".error.txt",ex.ToString());Console.Error.WriteLine(ex);Environment.ExitCode=1;return;}
                MessageBox.Show("Не удалось открыть настройки. Проверьте конфигурацию Office Tools.\n"+ex.Message,
                    "Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
    }

    internal sealed class SettingsWindow : NikaSWindow
    {
        readonly string file, original;
        readonly NikaSSettingsPages pages=new NikaSSettingsPages{Dock=DockStyle.Fill};
        readonly NikaSSettingsTabStrip tabs;
        readonly NikaSSettingsCheckBox outlook1c=Check("Ссылка 1С"),outlookFiles=Check("Ссылки на файлы и папки"),
            word1c=Check("Ссылка 1С"),wordFiles=Check("Ссылки на файлы и папки"),
            agenda=Check("Календарь Office Agenda"),tree=Check("Показывать команду «Дерево переписки»");
        readonly NikaSSettingsChoice theme=new NikaSSettingsChoice{DropDownStyle=ComboBoxStyle.DropDownList,Width=250,Margin=new Padding(0,0,0,8),AccessibleName="Цветовой режим"};
        readonly NikaSSettingsButton save=new NikaSSettingsButton{Text="Сохранить",Name="SaveSettings",Kind=NikaSSettingsButtonKind.Primary,MinimumSize=new Size(108,36),AutoSize=true};
        readonly NikaSSettingsButton cancel=new NikaSSettingsButton{Text="Отмена",Name="CancelSettings",DialogResult=DialogResult.Cancel,MinimumSize=new Size(94,36),AutoSize=true};
        readonly Label status=new Label{AutoSize=true,Text="Версия 1.0.0-beta004",Name="Version"};
        readonly Icon ownedIcon;

        internal SettingsWindow(string path,bool remember)
        {
            file=path;original=AddinSettings.ReadRaw(path);var initial=AddinSettings.Parse(original);
            Text="Настройки Office Tools";ownedIcon=Brand.WindowIcon();Icon=ownedIcon;
            Font=new Font("Segoe UI",10f);Size=new Size(720,500);MinimumSize=new Size(570,410);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterScreen;
            MinimizeBox=false;MaximizeBox=false;
            outlook1c.Checked=initial.Outlook1C;outlookFiles.Checked=initial.OutlookFiles;
            word1c.Checked=initial.Word1C;wordFiles.Checked=initial.WordFiles;
            agenda.Checked=initial.Agenda;tree.Checked=initial.Tree;
            theme.Items.AddRange(new object[]{"Системная","Светлая","Тёмная"});
            theme.SelectedIndex=initial.Theme=="dark"?2:initial.Theme=="light"?1:0;
            AddPage("Общее",Heading("Office Tools Add-in"),Note("Настройки общие для Word и Outlook. Изменения состава вкладки применяются после перезапуска соответствующего приложения."),
                Note("Установка, обновление и удаление расширений выполняются отдельно через Office Launcher."));
            AddPage("Outlook",Heading("Команды Outlook"),outlook1c,outlookFiles,agenda);
            AddPage("Word",Heading("Команды Word"),word1c,wordFiles);
            AddPage("Дерево переписки",Heading("Дерево переписки"),tree,
                Note("Экспериментальный режим Mail Ticker включается отдельно. Эта настройка не изменяет разрешения и переменные среды Outlook."));
            AddPage("Оформление",Heading("Оформление NikaS"),Note("Цветовой режим"),theme);
            tabs=new NikaSSettingsTabStrip(pages);
            var footer=new TableLayoutPanel{Dock=DockStyle.Bottom,AutoSize=true,ColumnCount=2,Padding=new Padding(16,8,16,8)};
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            status.Anchor=AnchorStyles.Left;footer.Controls.Add(status,0,0);
            var actions=new FlowLayoutPanel{AutoSize=true,WrapContents=false,Margin=Padding.Empty,Anchor=AnchorStyles.Right};
            actions.Controls.Add(cancel);actions.Controls.Add(save);footer.Controls.Add(actions,1,0);
            footer.Paint+=(sender,args)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(IsDark()?DarkColors.Border:NikaSColors.Border))args.Graphics.DrawLine(pen,0,0,footer.ClientSize.Width,0);};
            Controls.Add(pages);Controls.Add(tabs);Controls.Add(footer);
            AcceptButton=save;CancelButton=cancel;cancel.Click+=(s,e)=>Close();
            save.Click+=(s,e)=>{
                try{AddinSettings.Save(file,original,Draft());DialogResult=DialogResult.OK;Close();}
                catch(Exception ex){MessageBox.Show(this,ex.Message,"Настройки Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
            };
            InitializeNikaSChrome();ApplyTheme();
            theme.SelectedIndexChanged+=(s,e)=>ApplyTheme();
            if(remember)RememberPlacement("settings-window.txt");
            Shown+=(s,e)=>FitWorkArea();DpiChanged+=(s,e)=>BeginInvoke((Action)FitWorkArea);
        }

        static NikaSSettingsCheckBox Check(string text){return new NikaSSettingsCheckBox{Text=text,AutoSize=true,Margin=new Padding(0,0,0,10),Styled=true};}
        static Label Heading(string text){return new Label{Text=text,AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,0,0,12)};}
        static Label Note(string text){return new Label{Text=text,AutoSize=true,Margin=new Padding(0,0,0,12),MaximumSize=new Size(470,0)};}
        void AddPage(string title,params Control[] controls)
        {
            var page=new TabPage(title){AutoScroll=true,Padding=new Padding(22,16,22,12)};
            var rows=new TableLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Top,ColumnCount=1,Margin=Padding.Empty};
            rows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            foreach(var control in controls){int row=rows.RowCount++;rows.RowStyles.Add(new RowStyle(SizeType.AutoSize));rows.Controls.Add(control,0,row);
                var choice=control as ComboBox;
                if(choice!=null){int index=row;Action fit=()=>{rows.RowStyles[index].SizeType=SizeType.Absolute;rows.RowStyles[index].Height=choice.PreferredHeight+choice.Margin.Vertical+Math.Max(2,(int)Math.Round(2*DeviceDpi/96f));};fit();choice.FontChanged+=(sender,args)=>fit();DpiChanged+=(sender,args)=>BeginInvoke(fit);}}
            page.Controls.Add(rows);pages.TabPages.Add(page);
            page.SizeChanged+=(s,e)=>{foreach(Control child in rows.Controls)if(child is Label)child.MaximumSize=new Size(Math.Max(100,page.ClientSize.Width-page.Padding.Horizontal-12),0);};
        }
        AddinSettings Draft(){return new AddinSettings{Outlook1C=outlook1c.Checked,OutlookFiles=outlookFiles.Checked,
            Word1C=word1c.Checked,WordFiles=wordFiles.Checked,Tree=tree.Checked,Agenda=agenda.Checked,
            Theme=theme.SelectedIndex==2?"dark":theme.SelectedIndex==1?"light":"system"};}
        bool IsDark()
        {
            if(theme.SelectedIndex==2)return true;
            if(theme.SelectedIndex==1)return false;
            try{return Convert.ToInt32(Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize","AppsUseLightTheme",1))==0;}
            catch{return false;}
        }
        void ApplyTheme()
        {
            bool styled=!SystemInformation.HighContrast,dark=styled&&IsDark();
            ApplyColors(this,styled,dark);
            pages.Styled=styled;tabs.Visible=styled;tabs.Dark=dark;
            ApplyNikaSChrome(styled,dark,dark?DarkColors.Border:NikaSColors.Border);
            Invalidate(true);
        }
        void ApplyColors(Control c,bool styled,bool dark)
        {
            // The approved NikaSWindow owns all caption colors and z-order.
            if(c.Name=="NikaSHeader"||c.Name=="NikaSHeaderUnderlay")return;
            if(!(c is NikaSSettingsTabStrip))
            {
                c.BackColor=styled?(dark?DarkColors.Surface:NikaSColors.Surface):SystemColors.Control;
                c.ForeColor=styled?(dark?DarkColors.Ink:NikaSColors.Ink):SystemColors.ControlText;
            }
            var b=c as NikaSSettingsButton;if(b!=null){b.Dark=dark;b.Styled=styled;}
            var k=c as NikaSSettingsCheckBox;if(k!=null){k.Dark=dark;k.Styled=styled;}
            var combo=c as NikaSSettingsChoice;if(combo!=null){combo.Dark=dark;combo.Styled=styled;}
            if(c==status&&styled)c.ForeColor=dark?DarkColors.Secondary:NikaSColors.Secondary;
            foreach(Control child in c.Controls)ApplyColors(child,styled,dark);
        }
        void FitWorkArea()
        {
            Rectangle area=Screen.FromControl(this).WorkingArea;
            if(area.IsEmpty)return;
            MinimumSize=new Size(Math.Min((int)Math.Round(570*DeviceDpi/96f),area.Width),Math.Min((int)Math.Round(410*DeviceDpi/96f),area.Height));
            Bounds=new Rectangle(Math.Max(area.Left,Math.Min(Left,area.Right-Math.Min(Width,area.Width))),
                Math.Max(area.Top,Math.Min(Top,area.Bottom-Math.Min(Height,area.Height))),Math.Min(Width,area.Width),Math.Min(Height,area.Height));
        }
        internal void VerifyUi(string output)
        {
            if(pages.TabCount!=5||!outlook1c.Checked||!word1c.Checked)throw new Exception("Default controls");
            pages.SelectedIndex=1;outlook1c.Checked=false;pages.SelectedIndex=2;wordFiles.Checked=false;
            pages.SelectedIndex=4;theme.SelectedIndex=2;Application.DoEvents();
            if(Draft().Outlook1C||Draft().WordFiles||Draft().Theme!="dark")throw new Exception("Draft lost on navigation");
            theme.SelectedIndex=1;Application.DoEvents();
            if(theme.Bottom+Math.Max(2,(int)Math.Round(2*DeviceDpi/96f))>theme.Parent.ClientSize.Height)
                throw new Exception("Appearance choice must have a visible bottom border and breathing room");
            if(status.Text!="Версия 1.0.0-beta004")throw new Exception("Settings footer must report the current candidate version");
            pages.SelectedIndex=1;Application.DoEvents();
            var header=Controls.Find("NikaSHeader",true)[0];var underlay=Controls.Find("NikaSHeaderUnderlay",true)[0];
            if(!SystemInformation.HighContrast && (!header.Visible || header.BackColor!=Color.FromArgb(255,233,168)||underlay.BackColor!=header.BackColor||underlay.Bottom!=header.Bottom||underlay.Width!=ClientSize.Width))throw new Exception("NikaS header style");
            using(var bitmap=new Bitmap(Width,Height)){
                bool live=false;
                try{
                    Activate();Application.DoEvents();Thread.Sleep(120);Application.DoEvents();
                    using(var g=Graphics.FromImage(bitmap))g.CopyFromScreen(Location,Point.Empty,bitmap.Size);
                    var colors=new System.Collections.Generic.HashSet<int>();for(int y=0;y<bitmap.Height;y+=5)for(int x=0;x<bitmap.Width;x+=5)colors.Add(bitmap.GetPixel(x,y).ToArgb());
                    live=colors.Count>16;
                }catch(System.ComponentModel.Win32Exception){}
                if(!live)DrawToBitmap(bitmap,new Rectangle(0,0,Width,Height));
                if(live&&!SystemInformation.HighContrast){
                    int x=Math.Max(2,(int)Math.Round(3*DeviceDpi/96f)),y=Math.Max(4,(int)Math.Round(25*DeviceDpi/96f));
                    Color expected=Color.FromArgb(255,233,168);
                    if(!Near(bitmap.GetPixel(x,y),expected)||!Near(bitmap.GetPixel(bitmap.Width-1-x,y),expected))throw new Exception("Live header margin mismatch");
                }
                bitmap.Save(output);File.WriteAllText(output+".txt",live?"screen capture":"control render (nonclient frame not verified)");
            }
            // DrawToBitmap of Form can show the stock frame on a headless runner; separately capture the actual heading control.
            using(var image=new Bitmap(header.Width,header.Height)){header.DrawToBitmap(image,new Rectangle(0,0,image.Width,image.Height));image.Save(Path.Combine(Path.GetDirectoryName(output),"Settings-Header.png"));}
            if(save.Bottom>save.Parent.ClientSize.Height||!save.Visible||!cancel.Visible)throw new Exception("Footer clipped");
        }
        static bool Near(Color c, Color expected){return Math.Abs(c.R-expected.R)<=4&&Math.Abs(c.G-expected.G)<=4&&Math.Abs(c.B-expected.B)<=4;}
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing&&ownedIcon!=null)ownedIcon.Dispose();}
    }
}
