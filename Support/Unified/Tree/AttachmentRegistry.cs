using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OfficeTools.Unified.Tree
{
    // On-demand read-only registry. Group only confirmed identical content;
    // a name match alone never hides a revision or a file without a digest.
    internal sealed class AttachmentRegistry : Form
    {
        private readonly PaneConversation conversation;
        private readonly Dictionary<int,PaneMessage> messages;
        private readonly TextBox filter=new TextBox { Name="AttachmentFilter", Width=220, AccessibleName="Поиск по вложениям" };
        private readonly CheckBox dedup=new CheckBox { Name="HideDuplicates", Text="Скрыть точные дубликаты", AutoSize=true, Checked=true };
        private readonly ListView list=new ListView { Name="AttachmentList", Dock=DockStyle.Fill, View=View.Details,
            FullRowSelect=true, MultiSelect=false, HideSelection=false, BorderStyle=BorderStyle.FixedSingle, AccessibleName="Вложения переписки" };
        private readonly Label summary=new Label { Dock=DockStyle.Top, AutoSize=true, Padding=new Padding(8,4,8,4) };
        private readonly Button open=new Button { Name="OpenSource", Text="Открыть исходное письмо", AutoSize=true, Enabled=false };
        private int sortColumn=2;
        private bool descending=true;
        internal PaneMessage Source {get;private set;}

        internal AttachmentRegistry(PaneConversation conversation)
        {
            this.conversation=conversation;
            messages=conversation.Nodes.ToDictionary(n=>n.Id);
            Text="Вложения переписки";Font=SystemFonts.MessageBoxFont;
            StartPosition=FormStartPosition.CenterParent;AutoScaleMode=AutoScaleMode.Dpi;
            Size=new Size(850,450);MinimumSize=new Size(450,300);MinimizeBox=false;
            var header=new FlowLayoutPanel { Dock=DockStyle.Top, AutoSize=true, WrapContents=true, Padding=new Padding(8) };
            header.Controls.Add(new Label {Text="Поиск",AutoSize=true,Margin=new Padding(0,6,6,0)});
            header.Controls.Add(filter);header.Controls.Add(dedup);
            list.Columns.Add("Имя файла",245);list.Columns.Add("Размер, КБ",90);
            list.Columns.Add("Дата письма",145);list.Columns.Add("Отправитель",160);
            list.Columns.Add("Совпадения SHA-256",155);
            var footer=new FlowLayoutPanel{ Dock=DockStyle.Bottom, AutoSize=true, FlowDirection=FlowDirection.RightToLeft, Padding=new Padding(8) };
            var close=new Button {Text="Закрыть",AutoSize=true,DialogResult=DialogResult.Cancel};
            footer.Controls.Add(close);footer.Controls.Add(open);
            Controls.Add(list);Controls.Add(summary);Controls.Add(header);Controls.Add(footer);
            CancelButton=close;
            filter.TextChanged+=delegate{Rebuild();};dedup.CheckedChanged+=delegate{Rebuild();};
            list.ColumnClick+=(sender,args)=>{if(sortColumn==args.Column)descending=!descending;else{sortColumn=args.Column;descending=false;}Rebuild();};
            list.SelectedIndexChanged+=delegate{open.Enabled=Selected()!=null;};
            open.Click+=delegate{OpenSelected();};list.DoubleClick+=delegate{OpenSelected();};
            Rebuild();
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
                list.Items.Clear();
                foreach(var a in rows){
                    if(dedup.Checked&&a.Hash.Length==64&&!seen.Add(a.Hash))continue;
                    var m=messages[a.NodeId];
                    var item=new ListViewItem(a.Name){Tag=m,ToolTipText=m.Subject};
                    item.SubItems.Add((a.Size/1024.0).ToString("0.0"));
                    item.SubItems.Add(m.Date.ToString("dd.MM.yyyy HH:mm"));
                    item.SubItems.Add(m.Sender??"");
                    item.SubItems.Add(a.Hash.Length==64?Count(counts,a).ToString():"Не подтверждён");
                    list.Items.Add(item);
                }
            }finally{list.EndUpdate();}
            open.Enabled=false;
            summary.Text="Показано "+list.Items.Count+" из "+conversation.Attachments.Length+
                (conversation.AttachmentsPartial||conversation.IsPartial?" · Неполные данные или SHA-256 недоступен":"")+
                " · Встроенные изображения исключены";
        }
        private static int Count(Dictionary<string,int> counts,PaneAttachment attachment)
        {int count;return counts.TryGetValue(attachment.Hash,out count)?count:0;}
    }
}
