using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Collections.Generic;

namespace OfficeTools.Unified.Tree
{
    internal static class ExportUi
    {
        internal static ExportRecord[] MessageRecords(IEnumerable<PaneMessage> messages)
        {
            return messages.Where(m=>m!=null&&OutlookPaneProtocol.IsValidId(m.EntryId)&&OutlookPaneProtocol.IsValidId(m.StoreId))
                .GroupBy(m=>m.StoreId+":"+m.EntryId,StringComparer.OrdinalIgnoreCase).Select(g=>g.First())
                .Select(m=>new ExportRecord(m.EntryId,m.StoreId,0,"",0,"",Clip(m.Subject),m.Date,Clip(m.Sender),Direction(m.Direction))).ToArray();
        }
        internal static ExportRecord[] AttachmentRecords(IEnumerable<PaneAttachment> rows,Dictionary<int,PaneMessage> messages)
        {
            return rows.Where(a=>a.Index>0&&messages.ContainsKey(a.NodeId))
                .Select(a=>new {A=a,M=messages[a.NodeId]})
                .Where(x=>OutlookPaneProtocol.IsValidId(x.M.EntryId)&&OutlookPaneProtocol.IsValidId(x.M.StoreId))
                .GroupBy(x=>x.M.StoreId+":"+x.M.EntryId+":"+x.A.Index,StringComparer.OrdinalIgnoreCase).Select(g=>g.First())
                .Select(x=>new ExportRecord(x.M.EntryId,x.M.StoreId,x.A.Index,x.A.Name,x.A.Size,x.A.Hash,Clip(x.M.Subject),x.M.Date,Clip(x.M.Sender),Direction(x.M.Direction))).ToArray();
        }
        private static string Direction(PaneDirection value){return value==PaneDirection.Incoming?"Входящее":value==PaneDirection.Outgoing?"Исходящее":"Не определено";}
        internal static ExportRecord[] ArchiveRecords(PaneConversation conversation)
        {
            var messages=conversation.Nodes.ToDictionary(m=>m.Id);
            return MessageRecords(conversation.Nodes.OrderBy(m=>m.Date)).Concat(AttachmentRecords(conversation.Attachments,messages).OrderBy(a=>a.Date)).ToArray();
        }
        private static string Clip(string value){return value==null?"":value.Length>4096?value.Substring(0,4096):value;}
        internal static ExportRequest Choose(IWin32Window owner,ExportRecord[] rows,bool dedup,bool partial,bool archive=false)
        {
            if(rows.Length==0||(archive&&!rows.Any(r=>r.Index==0))){MessageBox.Show(owner,"Нет доступных записей для выгрузки.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);return null;}
            if(rows.Length>ExportRequest.MaximumRecords||rows.Count(r=>r.Index==0)>ExportRequest.MaximumMessages){
                MessageBox.Show(owner,"За одну операцию можно сохранить до 200 писем и не более 1024 записей суммарно. Выберите меньшую область.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);return null;}
            using(var folder=new FolderBrowserDialog{Description="Выберите локальную папку. Office Tools создаст новую подпапку.",ShowNewFolderButton=true}){
                if(folder.ShowDialog(owner)!=DialogResult.OK)return null;
                string path=folder.SelectedPath;
                if(path.Length<3||path[1]!=':'||path[2]!='\\'){
                    MessageBox.Show(owner,"Выберите локальный диск Windows.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Warning);return null;}
                string text=(archive?"Создать ZIP выбранного дерева: "+rows.Count(r=>r.Index==0)+" писем, "+rows.Count(r=>r.Index>0)+" вложений.\nХронология Word и реестр Excel/CSV.\nПапка: ":"Сохранить "+rows.Length+" записей в новую подпапку:\n")+path+
                    (dedup?"\nТочные дубликаты вложений будут исключены.":"")+
                    (partial?"\nВнимание: исходные данные неполные; будут выгружены только доступные записи.":"")+
                    "\nОригиналы писем не изменяются.";
                if(MessageBox.Show(owner,text,"Выгрузка Office Tools",MessageBoxButtons.OKCancel,MessageBoxIcon.Question)!=DialogResult.OK)return null;
                var request=new ExportRequest(path,dedup,partial,rows,archive);
                try{ExportWire.Validate(request);}catch(InvalidDataException){MessageBox.Show(owner,"Некоторые записи недоступны для безопасной выгрузки.","Office Tools");return null;}
                return request;
            }
        }
    }
}
