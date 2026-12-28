using OfficeTools.Unified.Tree;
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
[assembly: AssemblyFileVersion(SettingsLayout.FileVersion)]
[assembly: AssemblyInformationalVersion(SettingsLayout.Version)]

namespace OfficeTools
{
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
                        string dir=Path.GetDirectoryName(path);
                        Directory.CreateDirectory(dir);
                        string legacyPath=Path.Combine(dir,"ticker-options.txt");
                        const string legacy="ConversationFieldOrder=Subject,Received,Sender";
                        File.WriteAllText(legacyPath,legacy);
                        using(var window=new SettingsWindow(path,false,legacyPath))
                        {
                            window.Show();Application.DoEvents();
                            window.VerifyTreeMigration();
                        }
                        var order=ConversationFields.ReadEffectiveOrder(Path.Combine(dir,ConversationFields.AddinFileName),
                            ConversationFields.ReadSavedOrder(legacyPath));
                        if(order[0]!=ConversationField.Received || File.ReadAllText(legacyPath)!=legacy)
                            throw new Exception("Migrated tree order did not round-trip or modified Ticker settings.");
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
        readonly string file, original, ribbonFile, originalRibbon, originalTreeOrder;
        readonly CheckedListBox treeOrder = new CheckedListBox { Name="TreeFieldOrder", AccessibleName="Порядок полей в дереве переписки",
            CheckOnClick=true, IntegralHeight=false, Height=110, Dock=DockStyle.Fill };
        readonly NikaSSettingsButton treeUp = new NikaSSettingsButton { Text="↑", AccessibleName="Переместить поле выше", Size=new Size(38,35) };
        readonly NikaSSettingsButton treeDown = new NikaSSettingsButton { Text="↓", AccessibleName="Переместить поле ниже", Size=new Size(38,35) };
        readonly NikaSSettingsPages pages=new NikaSSettingsPages{Dock=DockStyle.Fill};
        readonly NikaSSettingsTabStrip tabs;
        readonly NikaSSettingsCheckBox outlook1c=Check("Ссылка 1С"),outlookFiles=Check("Ссылки на файлы и папки"),
            word1c=Check("Ссылка 1С"),wordFiles=Check("Ссылки на файлы и папки"),
            agenda=Check("Календарь Office Agenda"),tree=Check("Включить дерево переписки");
        readonly NikaSSettingsCheckBox mainReply=Check("Ответить"),mainAll=Check("Ответить всем"),mainForward=Check("Переслать"),
            readReply=Check("Ответить"),readAll=Check("Ответить всем"),readForward=Check("Переслать");
        readonly NikaSSettingsChoice theme=new NikaSSettingsChoice{DropDownStyle=ComboBoxStyle.DropDownList,Width=250,Margin=new Padding(0,0,0,8),AccessibleName="Цветовой режим"};
        readonly NikaSSettingsButton save=new NikaSSettingsButton{Text="Сохранить",Name="SaveSettings",Kind=NikaSSettingsButtonKind.Primary,MinimumSize=new Size(108,36),AutoSize=true};
        readonly NikaSSettingsButton cancel=new NikaSSettingsButton{Text="Отмена",Name="CancelSettings",DialogResult=DialogResult.Cancel,MinimumSize=new Size(94,36),AutoSize=true};
        readonly Label status=new Label{AutoSize=true,Text="Версия "+SettingsLayout.Version,Name="Version"};
        readonly Icon ownedIcon;

        internal SettingsWindow(string path,bool remember,string legacyTreePath=null)
        {
            file=path;original=AddinSettings.ReadRaw(path);var initial=path==AddinSettings.SettingsPath&&original==null?AddinSettings.FromLegacy(AddinSettings.ReadRaw(AddinSettings.LegacySettingsPath)):AddinSettings.Parse(original);
            ribbonFile=Path.Combine(Path.GetDirectoryName(file),NativeRibbonPreferences.FileName);
            originalRibbon=AddinSettings.ReadRaw(ribbonFile);
            originalTreeOrder=AddinSettings.ReadRaw(Path.Combine(Path.GetDirectoryName(file),ConversationFields.AddinFileName));
            if (legacyTreePath==null && path==AddinSettings.SettingsPath)
                legacyTreePath=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookMailTicker","options.txt");
            var initialOrder=originalTreeOrder!=null ? ConversationFields.ParseLayout(originalTreeOrder) :
                legacyTreePath==null ? ConversationFields.Normalize(null) : ConversationFields.ReadSavedOrder(legacyTreePath);
            SetTreeOrder(initialOrder);
            bool invalidRibbon=false;
            NativeRibbonPreferences native;
            try{native=NativeRibbonPreferences.Parse(originalRibbon);}
            catch(InvalidDataException){native=new NativeRibbonPreferences();invalidRibbon=true;}
            mainReply.Checked=native.ExplorerReply;mainAll.Checked=native.ExplorerReplyAll;mainForward.Checked=native.ExplorerForward;
            readReply.Checked=native.ReadReply;readAll.Checked=native.ReadReplyAll;readForward.Checked=native.ReadForward;
            mainReply.AccessibleName="Главное окно: Ответить";mainAll.AccessibleName="Главное окно: Ответить всем";mainForward.AccessibleName="Главное окно: Переслать";
            readReply.AccessibleName="Окно письма: Ответить";readAll.AccessibleName="Окно письма: Ответить всем";readForward.AccessibleName="Окно письма: Переслать";
            Text="Настройки Office Tools";ownedIcon=Brand.WindowIcon();Icon=ownedIcon;
            Font=new Font("Segoe UI",10f);Size=new Size(720,500);MinimumSize=new Size(570,410);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterScreen;
            MinimizeBox=false;MaximizeBox=false;
            outlook1c.Checked=initial.Outlook1C;outlookFiles.Checked=initial.OutlookFiles;
            word1c.Checked=initial.Word1C;wordFiles.Checked=initial.WordFiles;
            agenda.Checked=initial.Agenda;tree.Checked=initial.Tree;
            theme.Items.AddRange(new object[]{"Системная","Светлая","Тёмная"});
            theme.SelectedIndex=initial.Theme=="dark"?2:initial.Theme=="light"?1:0;
            AddPage("Общие",Heading("Office Tools Add-in"),Note("Настройки общие для Word и Outlook. Изменения состава вкладки применяются после перезапуска соответствующего приложения."),
                Note("Установка, обновление и удаление расширений выполняются отдельно через Office Launcher."),Heading("Внешний вид"),Note("Цветовой режим"),theme);
            var nativeColumns=new TableLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Fill,ColumnCount=2,Margin=new Padding(0,0,0,8)};
            nativeColumns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,50));
            nativeColumns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,50));
            nativeColumns.Controls.Add(Heading("Главное окно"),0,0);
            nativeColumns.Controls.Add(Heading("Окно письма"),1,0);
            nativeColumns.Controls.Add(mainReply,0,1);nativeColumns.Controls.Add(readReply,1,1);
            nativeColumns.Controls.Add(mainAll,0,2);nativeColumns.Controls.Add(readAll,1,2);
            nativeColumns.Controls.Add(mainForward,0,3);nativeColumns.Controls.Add(readForward,1,3);
            AddPage("Outlook",Heading("Команды Outlook"),outlook1c,outlookFiles,agenda,Heading("Штатные команды ленты"),nativeColumns,
                Note(invalidRibbon?"Настройки ленты повреждены. Показаны штатные команды; сохранение восстановит настройки.":
                    "Изменения вступят в силу после перезапуска Outlook. Остальные команды Outlook сохранены."));
            AddPage("Word",Heading("Команды Word"),word1c,wordFiles);
            AddPage("Дерево переписки",Heading("Дерево переписки"),tree,
                Note("Включение и отключение дерева применяется после перезапуска Outlook."),
                Heading("Порядок полей"), BuildTreeOrdering(), Note("Снимите отметку, чтобы скрыть поле. Дата и время и тема показываются всегда."));
            var settingsTabFont=new Font("Segoe UI",12f);
            pages.Font=settingsTabFont;
            tabs=new NikaSSettingsTabStrip(pages);
            tabs.Disposed+=(s,e)=>settingsTabFont.Dispose();
            var footer=new TableLayoutPanel{Dock=DockStyle.Bottom,AutoSize=true,ColumnCount=2,RowCount=2,Padding=new Padding(15,8,15,8)};
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var versionFont=new Font("Segoe UI",9f);
            status.Font=versionFont;status.Disposed+=(s,e)=>versionFont.Dispose();
            status.Anchor=AnchorStyles.Left;status.Padding=new Padding(3,0,3,3);
            footer.Controls.Add(status,0,0);footer.SetColumnSpan(status,2);
            var actions=new FlowLayoutPanel{AutoSize=true,WrapContents=false,Margin=Padding.Empty,Anchor=AnchorStyles.Right};
            var reset=new NikaSSettingsButton{Text="Сбросить…",Name="ResetSettings",AutoSize=true,MinimumSize=new Size(96,36)};
            reset.Click+=(s,e)=>{
                if (MessageBox.Show(this, "Восстановить настройки надстройки по умолчанию? Изменения вступят в силу после сохранения.",
                    "Сброс настроек", MessageBoxButtons.OKCancel, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.OK) return;
                outlook1c.Checked=outlookFiles.Checked=agenda.Checked=tree.Checked=word1c.Checked=wordFiles.Checked=true;
                mainReply.Checked=mainAll.Checked=mainForward.Checked=readReply.Checked=readAll.Checked=readForward.Checked=true;
                theme.SelectedIndex=0;
                SetTreeOrder(ConversationFields.Normalize(null));
            };
            reset.Anchor=AnchorStyles.Left;footer.Controls.Add(reset,0,1);
            var saveFont = new Font("Segoe UI", 11f, FontStyle.Bold, GraphicsUnit.Point);
            save.Font = saveFont;
            save.Disposed += (s, e) => saveFont.Dispose();
            actions.Controls.Add(cancel);actions.Controls.Add(save);footer.Controls.Add(actions,1,1);
            footer.Paint+=(sender,args)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(IsDark()?DarkColors.Border:NikaSColors.Border))args.Graphics.DrawLine(pen,0,0,footer.ClientSize.Width,0);};
            Controls.Add(pages);Controls.Add(tabs);Controls.Add(footer);
            AcceptButton=save;CancelButton=cancel;cancel.Click+=(s,e)=>Close();
            save.Click+=(s,e)=>{
                try{AddinSettings.SaveWithNativeRibbon(file,original,ribbonFile,originalRibbon,Draft(),originalTreeOrder,SerializeTreeOrder());DialogResult=DialogResult.OK;Close();}
                catch(Exception ex){MessageBox.Show(this,ex.Message,"Настройки Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
            };
            InitializeNikaSChrome();ApplyTheme();
            theme.SelectedIndexChanged+=(s,e)=>ApplyTheme();
            if(remember)RememberPlacement("settings-window.txt");
            Shown+=(s,e)=>FitWorkArea();DpiChanged+=(s,e)=>BeginInvoke((Action)FitWorkArea);
        }

        Control BuildTreeOrdering()
        {
            var buttons = new FlowLayoutPanel { FlowDirection=FlowDirection.TopDown, WrapContents=false,
                AutoSize=true, Dock=DockStyle.Fill };
            buttons.Controls.Add(treeUp);
            buttons.Controls.Add(treeDown);
            var row = new TableLayoutPanel { ColumnCount=2, RowCount=1, Height=110, Dock=DockStyle.Top };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.Controls.Add(treeOrder,0,0);
            row.Controls.Add(buttons,1,0);
            treeOrder.SelectedIndexChanged+=(s,e)=>UpdateTreeButtons();
            treeOrder.ItemCheck+=(s,e)=>{
                var field=((TreeField)treeOrder.Items[e.Index]).Field;
                if(field==ConversationField.Received || field==ConversationField.Subject)
                    e.NewValue=CheckState.Checked;
            };
            treeUp.Click+=(s,e)=>MoveTreeField(-1);
            treeDown.Click+=(s,e)=>MoveTreeField(1);
            UpdateTreeButtons();
            return row;
        }

        void SetTreeOrder(ConversationField[] order)
        {
            string[] labels = { "Отправитель", "Дата и время (обязательно)", "Тема (обязательно)", "Папка" };
            treeOrder.Items.Clear();
            foreach (var field in ConversationFields.NormalizeLayout(order))
            {
                var visible=ConversationFields.VisibleField(field);
                treeOrder.Items.Add(new TreeField(visible,labels[(int)visible]),visible==field);
            }
            treeOrder.SelectedIndex=0;
        }

        void UpdateTreeButtons()
        {
            int index=treeOrder.SelectedIndex;
            treeUp.Enabled=index>0;
            treeDown.Enabled=index>=0 && index<treeOrder.Items.Count-1;
        }

        void MoveTreeField(int offset)
        {
            int index=treeOrder.SelectedIndex, target=index+offset;
            if(index<0 || target<0 || target>=treeOrder.Items.Count)return;
            object field=treeOrder.Items[index];
            bool visible=treeOrder.GetItemChecked(index);
            treeOrder.Items.RemoveAt(index);
            treeOrder.Items.Insert(target,field);
            treeOrder.SetItemChecked(target,visible);
            treeOrder.SelectedIndex=target;
        }

        string SerializeTreeOrder()
        {
            var values=new string[treeOrder.Items.Count];
            for(int i=0;i<values.Length;i++)
            {
                var field=((TreeField)treeOrder.Items[i]).Field;
                if(!treeOrder.GetItemChecked(i))
                {
                    if(field==ConversationField.Sender)field=ConversationField.HiddenSender;
                    if(field==ConversationField.Folder)field=ConversationField.HiddenFolder;
                }
                values[i]=field.ToString();
            }
            return string.Join(",",values)+"\n";
        }

        sealed class TreeField
        {
            internal readonly ConversationField Field;
            readonly string label;
            internal TreeField(ConversationField field,string text){Field=field;label=text;}
            public override string ToString(){return label;}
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
            Theme=theme.SelectedIndex==2?"dark":theme.SelectedIndex==1?"light":"system",
            NativeRibbon=new NativeRibbonPreferences{ExplorerReply=mainReply.Checked,ExplorerReplyAll=mainAll.Checked,ExplorerForward=mainForward.Checked,
                ReadReply=readReply.Checked,ReadReplyAll=readAll.Checked,ReadForward=readForward.Checked}};}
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
        internal void VerifyTreeMigration()
        {
            pages.SelectedIndex=3;Application.DoEvents();
            if(SerializeTreeOrder()!="Subject,Received,Sender,Folder\n")
                throw new Exception("Saved Ticker order was not loaded.");
            treeDown.PerformClick();
            save.PerformClick();
            if(DialogResult!=DialogResult.OK)throw new Exception("Tree order was not saved.");
        }

        internal void VerifyUi(string output)
        {
            if(pages.TabCount!=4||!outlook1c.Checked||!word1c.Checked||!tree.Checked||!Draft().NativeRibbon.IsDefault)throw new Exception("Default controls");
            pages.SelectedIndex=3;Application.DoEvents();
            SetTreeOrder(ConversationFields.Parse("Subject,Sender,Received"));
            treeDown.PerformClick();
            if(SerializeTreeOrder()!="Sender,Subject,Received,Folder\n" || treeOrder.SelectedIndex!=1)
                throw new Exception("Tree order editor navigation");
            treeOrder.SetItemChecked(0,false);
            treeOrder.SetItemChecked(2,false);
            treeOrder.SetItemChecked(3,false);
            treeOrder.SelectedIndex=3;
            treeUp.PerformClick();
            if(SerializeTreeOrder()!="HiddenSender,Subject,HiddenFolder,Received\n")
                throw new Exception("Optional visibility must survive moving a field; time and subject are required.");
            pages.SelectedIndex=1;outlook1c.Checked=false;
            pages.SelectedIndex=1;mainReply.Checked=false;readForward.Checked=false;
            pages.SelectedIndex=2;wordFiles.Checked=false;
            pages.SelectedIndex=3;tree.Checked=false;pages.SelectedIndex=0;theme.SelectedIndex=2;Application.DoEvents();
            if(Draft().Outlook1C||Draft().WordFiles||Draft().Tree||Draft().Theme!="dark"||Draft().NativeRibbon.ExplorerReply||
                Draft().NativeRibbon.ReadForward||!Draft().NativeRibbon.ExplorerReplyAll||!Draft().NativeRibbon.ReadReply)throw new Exception("Draft lost on navigation");
            theme.SelectedIndex=1;Application.DoEvents();
            if(theme.Bottom+Math.Max(2,(int)Math.Round(2*DeviceDpi/96f))>theme.Parent.ClientSize.Height)
                throw new Exception("Appearance choice must have a visible bottom border and breathing room");
            var resetButton=Controls.Find("ResetSettings",true)[0];
            if(status.Parent!=resetButton.Parent || status.Top<=0 || status.Bottom>resetButton.Top || status.PreferredSize.Width>status.Width)
                throw new Exception("Version must fit below divider and above Reset");
            if(status.Text!="Версия "+SettingsLayout.Version)throw new Exception("Settings footer must report the current candidate version");
            pages.SelectedIndex=1;pages.SelectedTab.ScrollControlIntoView(readForward);Application.DoEvents();
            foreach(var check in new[]{mainReply,mainAll,mainForward,readReply,readAll,readForward})
                if(!check.Visible||check.Right>check.Parent.ClientSize.Width||check.Bottom>check.Parent.ClientSize.Height)
                    throw new Exception("Native ribbon checkbox clipped: "+check.AccessibleName);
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
            if(save.Font.SizeInPoints != 11f || !save.Font.Bold) throw new Exception("Save must use the shared primary button font");
            if(save.Bottom>save.Parent.ClientSize.Height||!save.Visible||!cancel.Visible)throw new Exception("Footer clipped");
        }
        static bool Near(Color c, Color expected){return Math.Abs(c.R-expected.R)<=4&&Math.Abs(c.G-expected.G)<=4&&Math.Abs(c.B-expected.B)<=4;}
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing&&ownedIcon!=null)ownedIcon.Dispose();}
    }
}
