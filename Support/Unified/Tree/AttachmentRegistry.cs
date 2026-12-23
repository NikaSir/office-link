using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using OfficeTools;
using Microsoft.Win32;

namespace OfficeTools.Unified.Tree
{
    // On-demand read-only registry. Group only confirmed identical content;
    // a name match alone never hides a revision or a file without a digest.
    internal sealed class AttachmentRegistry : NikaSWindow
    {
        private readonly PaneConversation conversation;
        private readonly Dictionary<int,PaneMessage> messages;
        private readonly TextBox filter=new TextBox { Name="AttachmentFilter", Width=220, AccessibleName="Поиск по вложениям" };
        private readonly NikaSSettingsCheckBox dedup=new NikaSSettingsCheckBox { Name="HideDuplicates", Text="Скрыть точные дубликаты", AutoSize=true, Checked=true };
        private readonly ListView list=new ListView { Name="AttachmentList", Dock=DockStyle.Fill, View=View.Details,
            FullRowSelect=true, MultiSelect=true, HideSelection=false, BorderStyle=BorderStyle.FixedSingle, AccessibleName="Вложения переписки" };
        private readonly Label summary=new Label { Dock=DockStyle.Top, AutoSize=true, Padding=new Padding(8,4,8,4) };
        private readonly NikaSSettingsButton open=new NikaSSettingsButton { Name="OpenSource", Text="Открыть исходное письмо", AutoSize=true, Enabled=false, Kind=NikaSSettingsButtonKind.Primary, MinimumSize=new Size(220,36) };
        private readonly NikaSSettingsButton exportSelected=new NikaSSettingsButton{Name="ExportSelected",Text="Выгрузить выбранные",AutoSize=true,MinimumSize=new Size(160,34),Enabled=false};
        private readonly NikaSSettingsButton exportAll=new NikaSSettingsButton{Name="ExportAll",Text="Выгрузить все",AutoSize=true,MinimumSize=new Size(125,34)};
        private readonly Dictionary<ListViewItem,PaneAttachment> rowAttachments=new Dictionary<ListViewItem,PaneAttachment>();
        internal ExportRequest Export {get;private set;}
        private readonly Icon ownedIcon;
        private readonly string colorMode;
        private bool dark, styled;
        private bool sizing;
        private readonly Label searchLabel=new Label{Text="Поиск",AutoSize=true,Margin=new Padding(0,7,8,0)};
        private int sortColumn=2;
        private bool descending=true;
        internal PaneMessage Source {get;private set;}

        internal AttachmentRegistry(PaneConversation conversation)
            : this(conversation, AddinSettings.RibbonSettings().Theme, true) {}

        internal AttachmentRegistry(PaneConversation conversation,string mode,bool remember)
        {
            this.conversation=conversation;
            colorMode=mode;
            messages=conversation.Nodes.ToDictionary(n=>n.Id);
            Text="Вложения переписки";ownedIcon=Brand.WindowIcon();Icon=ownedIcon;
            Font=new Font("Segoe UI",10f);
            StartPosition=FormStartPosition.CenterParent;AutoScaleMode=AutoScaleMode.Dpi;
            Size=new Size(1000,480);MinimumSize=new Size(570,340);MinimizeBox=false;
            var body=new TableLayoutPanel{ Dock=DockStyle.Fill, ColumnCount=1, RowCount=4, Padding=new Padding(16,12,16,12) };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            body.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var header=new FlowLayoutPanel { Dock=DockStyle.Fill, AutoSize=true, WrapContents=true, Margin=Padding.Empty, Padding=new Padding(0,0,0,8) };
            filter.Width=230;filter.Margin=new Padding(0,4,16,4);
            dedup.Margin=new Padding(0,4,0,4);
            header.Controls.Add(searchLabel);header.Controls.Add(filter);header.Controls.Add(dedup);
            header.Controls.Add(exportSelected);header.Controls.Add(exportAll);
            summary.Name="AttachmentSummary";summary.Dock=DockStyle.Fill;summary.Margin=Padding.Empty;summary.Padding=new Padding(0,4,0,8);
            list.Margin=Padding.Empty;list.ShowItemToolTips=true;
            list.Columns.Add("Имя файла",245);list.Columns.Add("Размер, КБ",90,HorizontalAlignment.Right);
            list.Columns.Add("Дата письма",145);list.Columns.Add("Отправитель",160);
            list.Columns.Add("Количество копий",155,HorizontalAlignment.Right);
            var footer=new FlowLayoutPanel{ Dock=DockStyle.Fill, AutoSize=true, WrapContents=false, FlowDirection=FlowDirection.RightToLeft, Margin=Padding.Empty, Padding=new Padding(0,10,6,0) };
            var close=new NikaSSettingsButton {Name="CloseRegistry",Text="Закрыть",AutoSize=true,MinimumSize=new Size(100,36),DialogResult=DialogResult.Cancel};
            footer.Controls.Add(close);footer.Controls.Add(open);
            footer.Paint+=(sender,args)=>{if(styled)using(var pen=new Pen(dark?DarkColors.Border:NikaSColors.Border))args.Graphics.DrawLine(pen,0,0,footer.ClientSize.Width,0);};
            body.Controls.Add(header,0,0);body.Controls.Add(summary,0,1);body.Controls.Add(list,0,2);body.Controls.Add(footer,0,3);
            Controls.Add(body);
            CancelButton=close;
            filter.TextChanged+=delegate{Rebuild();};dedup.CheckedChanged+=delegate{Rebuild();};
            list.ColumnClick+=(sender,args)=>{if(sortColumn==args.Column)descending=!descending;else{sortColumn=args.Column;descending=false;}Rebuild();};
            list.SelectedIndexChanged+=delegate{open.Enabled=Selected()!=null;exportSelected.Enabled=list.SelectedItems.Count>0;list.Invalidate();};
            open.Click+=delegate{OpenSelected();};list.DoubleClick+=delegate{OpenSelected();};
            exportSelected.Click+=delegate{ChooseExport(false);};exportAll.Click+=delegate{ChooseExport(true);};
            list.DrawColumnHeader+=DrawHeader;
            list.DrawItem+=(sender,args)=>{if(!styled)args.DrawDefault=true;};
            list.DrawSubItem+=DrawCell;
            list.SizeChanged+=delegate{FitColumns();};
            InitializeNikaSChrome();ApplyTheme();
            if(remember)RememberPlacement("attachments-window.txt");
            Shown+=delegate{FitWorkArea();FitColumns();};
            DpiChanged+=delegate{BeginInvoke((Action)(()=>{FitWorkArea();FitColumns();}));};
            Rebuild();
        }
        private void ApplyTheme()
        {
            styled=!SystemInformation.HighContrast;
            dark=styled&&colorMode=="dark";
            if(styled&&colorMode=="system")
                try{dark=Convert.ToInt32(Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize","AppsUseLightTheme",1))==0;}catch{dark=false;}
            ApplyColors(this);
            list.OwnerDraw=styled;
            summary.ForeColor=styled?(dark?DarkColors.Secondary:NikaSColors.Secondary):SystemColors.ControlText;
            ApplyNikaSChrome(styled,dark,dark?DarkColors.Border:NikaSColors.Border);
            Invalidate(true);
        }
        private void ApplyColors(Control c)
        {
            if(c.Name=="NikaSHeader"||c.Name=="NikaSHeaderUnderlay"||c.Name=="resizeGrip")return;
            c.BackColor=styled?(dark?DarkColors.Surface:NikaSColors.Surface):SystemColors.Control;
            c.ForeColor=styled?(dark?DarkColors.Ink:NikaSColors.Ink):SystemColors.ControlText;
            if(!styled&&(c is TextBox||c is ListView)){c.BackColor=SystemColors.Window;c.ForeColor=SystemColors.WindowText;}
            var button=c as NikaSSettingsButton;if(button!=null){button.Dark=dark;button.Styled=styled;}
            var check=c as NikaSSettingsCheckBox;if(check!=null){check.Dark=dark;check.Styled=styled;}
            foreach(Control child in c.Controls)ApplyColors(child);
        }
        private void DrawHeader(object sender,DrawListViewColumnHeaderEventArgs e)
        {
            if(!styled){e.DrawDefault=true;return;}
            using(var fill=new SolidBrush(dark?DarkColors.Canvas:NikaSColors.Canvas))e.Graphics.FillRectangle(fill,e.Bounds);
            using(var pen=new Pen(dark?DarkColors.Border:NikaSColors.Border))e.Graphics.DrawLine(pen,e.Bounds.Left,e.Bounds.Bottom-1,e.Bounds.Right,e.Bounds.Bottom-1);
            DrawText(e.Graphics,e.Header.Text,e.Bounds,list.ForeColor,e.Header.TextAlign);
        }
        private void DrawCell(object sender,DrawListViewSubItemEventArgs e)
        {
            if(!styled){e.DrawDefault=true;return;}
            Color fill=e.Item.Selected?(dark?DarkColors.Selected:NikaSColors.Selected):list.BackColor;
            using(var brush=new SolidBrush(fill))e.Graphics.FillRectangle(brush,e.Bounds);
            DrawText(e.Graphics,e.SubItem.Text,e.Bounds,list.ForeColor,e.Header.TextAlign);
            if(e.Item.Selected&&e.Item.Focused&&list.Focused)ControlPaint.DrawFocusRectangle(e.Graphics,e.Bounds,list.ForeColor,fill);
        }
        private void DrawText(Graphics g,string value,Rectangle bounds,Color ink,HorizontalAlignment align)
        {
            bounds.Inflate(-Math.Max(3,Scale(6)),0);
            if(bounds.Width<=0)return;
            var flags=TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix;
            if(align==HorizontalAlignment.Right)flags|=TextFormatFlags.Right;
            TextRenderer.DrawText(g,value,list.Font,bounds,ink,flags);
        }
        private int Scale(int value){return (int)Math.Round(value*DeviceDpi/96f);}
        private void FitColumns()
        {
            if(sizing||list.Columns.Count!=5||list.ClientSize.Width<=0)return;
            sizing=true;
            try{
                int available=list.ClientSize.Width;
                int[] minimum={Scale(180),Scale(92),Scale(145),Scale(150),Scale(150)};
                for(int i=1;i<5;i++){
                    minimum[i]=Math.Max(minimum[i],TextRenderer.MeasureText(list.Columns[i].Text,list.Font).Width+Scale(14));
                    if(i==4)minimum[i]=Math.Max(minimum[i],TextRenderer.MeasureText("Не подтверждён",list.Font).Width+Scale(14));
                }
                int senderWidth=minimum[3];
                foreach(ListViewItem item in list.Items)senderWidth=Math.Max(senderWidth,Math.Min(Scale(250),TextRenderer.MeasureText(item.SubItems[3].Text,list.Font).Width+Scale(14)));
                minimum[3]=senderWidth;
                int total=minimum.Sum();
                if(available>total)minimum[0]+=available-total;
                for(int i=0;i<5;i++)if(list.Columns[i].Width!=minimum[i])list.Columns[i].Width=minimum[i];
            }finally{sizing=false;}
        }
        private void FitWorkArea()
        {
            var area=Screen.FromControl(this).WorkingArea;if(area.IsEmpty)return;
            MinimumSize=new Size(Math.Min(Scale(570),area.Width),Math.Min(Scale(340),area.Height));
            if(WindowState!=FormWindowState.Normal)return;
            int width=Math.Min(Width,area.Width),height=Math.Min(Height,area.Height);
            Bounds=new Rectangle(Math.Max(area.Left,Math.Min(Left,area.Right-width)),Math.Max(area.Top,Math.Min(Top,area.Bottom-height)),width,height);
        }
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing&&ownedIcon!=null)ownedIcon.Dispose();}
        private void ChooseExport(bool all)
        {
            IEnumerable<PaneAttachment> rows=all?(IEnumerable<PaneAttachment>)conversation.Attachments:
                list.SelectedItems.Cast<ListViewItem>().Where(i=>rowAttachments.ContainsKey(i)).Select(i=>rowAttachments[i]);
            var requested=rows.ToArray();
            var records=ExportUi.AttachmentRecords(requested,messages);
            Export=ExportUi.Choose(this,records,dedup.Checked,conversation.IsPartial||conversation.AttachmentsPartial||records.Length!=requested.Length);
            if(Export!=null){DialogResult=DialogResult.OK;Close();}
        }
        private PaneMessage Selected()
        {
            if(list.SelectedItems.Count!=1)return null;
            var source=list.SelectedItems[0].Tag as PaneMessage;
            return source!=null&&OutlookPaneProtocol.IsValidId(source.EntryId)&&OutlookPaneProtocol.IsValidId(source.StoreId)?source:null;
        }
        private void OpenSelected()
        {
            Source=Selected();
            if(Source!=null){DialogResult=DialogResult.OK;Close();}
        }
        private void Rebuild()
        {
            var counts=conversation.Attachments.Where(a=>a.Hash.Length==64)
                .GroupBy(a=>a.Hash,StringComparer.OrdinalIgnoreCase).ToDictionary(g=>g.Key,g=>g.Count(),StringComparer.OrdinalIgnoreCase);
            var rows=conversation.Attachments.Where(a=>messages.ContainsKey(a.NodeId)&&
                (a.Name.IndexOf(filter.Text,StringComparison.CurrentCultureIgnoreCase)>=0 ||
                (messages[a.NodeId].Sender??"").IndexOf(filter.Text,StringComparison.CurrentCultureIgnoreCase)>=0)).ToList();
            rows.Sort((a,b)=>{
                int result;
                switch(sortColumn){
                    case 0:result=StringComparer.CurrentCultureIgnoreCase.Compare(a.Name,b.Name);break;
                    case 1:result=a.Size.CompareTo(b.Size);break;
                    case 3:result=StringComparer.CurrentCultureIgnoreCase.Compare(messages[a.NodeId].Sender,messages[b.NodeId].Sender);break;
                    case 4:result=Count(counts,a).CompareTo(Count(counts,b));break;
                    default:result=messages[a.NodeId].Date.CompareTo(messages[b.NodeId].Date);break;
                }
                if(result==0)result=a.NodeId.CompareTo(b.NodeId);
                return descending?-result:result;
            });
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            list.BeginUpdate();try{
                rowAttachments.Clear();list.Items.Clear();
                foreach(var a in rows){
                    if(dedup.Checked&&a.Hash.Length==64&&!seen.Add(a.Hash))continue;
                    var m=messages[a.NodeId];
                    var item=new ListViewItem(a.Name){Tag=m,ToolTipText=m.Subject};
                    item.SubItems.Add((a.Size/1024.0).ToString("0.0"));
                    item.SubItems.Add(m.Date.ToString("dd.MM.yyyy HH:mm"));
                    item.SubItems.Add(m.Sender??"");
                    item.SubItems.Add(a.Hash.Length==64?Count(counts,a).ToString():"Не подтверждён");
                    rowAttachments[item]=a;list.Items.Add(item);
                }
            }finally{list.EndUpdate();}
            open.Enabled=false;exportSelected.Enabled=false;exportAll.Enabled=conversation.Attachments.Any(a=>a.Index>0);
            summary.Text="Показано "+list.Items.Count+" из "+conversation.Attachments.Length+
                (conversation.AttachmentsPartial||conversation.IsPartial?" · Неполные данные или SHA-256 недоступен":"")+
                " · Встроенные изображения исключены";
            FitColumns();
        }
        private static int Count(Dictionary<string,int> counts,PaneAttachment attachment)
        {int count;return counts.TryGetValue(attachment.Hash,out count)?count:0;}
    }
}
