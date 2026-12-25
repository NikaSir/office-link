using System;
using System.IO;
using System.Windows.Forms;
using NikaS.OfficeLinkText;

namespace OfficeTools.Unified
{
    internal static class FileLinks
    {
        internal static Link Choose(bool folder, IWin32Window owner)
        {
            if (folder)
            {
                using (var dialog = new FolderBrowserDialog { Description = "Выберите папку для ссылки", ShowNewFolderButton = false })
                {
                    if (dialog.ShowDialog(owner) != DialogResult.OK) return null;
                    return FromPath(dialog.SelectedPath, true, true);
                }
            }
            using (var dialog = new OpenFileDialog { Title = "Выберите файл для ссылки", CheckFileExists = true, CheckPathExists = true, Multiselect = false, DereferenceLinks = false })
            {
                if (dialog.ShowDialog(owner) != DialogResult.OK) return null;
                return FromPath(dialog.FileName, false, true);
            }
        }

        internal static Link FromPath(string path, bool folder, bool checkExists)
        {
            if (String.IsNullOrEmpty(path) || path.StartsWith(@"\\?\", StringComparison.Ordinal) ||
                path.StartsWith(@"\\.\", StringComparison.Ordinal) || path.IndexOfAny(new[] {'\r','\n','\0'}) >= 0)
                throw new InputError("Выберите обычный файл или папку.");
            bool unc = path.StartsWith(@"\\", StringComparison.Ordinal);
            bool drive = path.Length >= 3 && ((path[0] >= 'A' && path[0] <= 'Z') || (path[0] >= 'a' && path[0] <= 'z')) &&
                path[1] == ':' && path[2] == '\\';
            if (!unc && !drive) throw new InputError("Нужен абсолютный путь к файлу или папке.");
            if (path.IndexOf(':', drive ? 2 : 0) >= 0 || path.IndexOfAny(new[] {'?','*','"','<','>','|'}) >= 0)
                throw new InputError("Недопустимый путь.");
            string full = Path.GetFullPath(path);
            if (unc && full.TrimStart('\\').Split('\\').Length < 2)
                throw new InputError("Выберите сетевую папку или файл, а не только сервер.");
            if (checkExists && !(folder ? Directory.Exists(full) : File.Exists(full)))
                throw new InputError("Выбранный объект недоступен.");
            // Word/Outlook Hyperlinks.Add expects a native Unicode Windows path.
            // Pre-encoded UTF-8 file URLs can be decoded using the legacy ANSI code page.
            string caption = Path.GetFileName(full.TrimEnd('\\'));
            return new Link(full, String.IsNullOrEmpty(caption) ? full : caption);
        }

        internal static string Ribbon(string host)
        {
            return Ribbon(host, AddinSettings.RibbonSettings());
        }

        // A built-in group cannot have individual children removed. Replace it
        // only after explicit user opt-out, using native Office control clones.
        // Control identifiers: Microsoft Office Fluent UI Command Identifiers,
        // Microsoft 365 / Current Channel, Outlook explorer and mail-read sheets.
        private static string NativeControl(string id)
        {
            return "<control idMso=\""+id+"\"/>";
        }

        internal static string NativeRibbonMarkup(string host, NativeRibbonPreferences p)
        {
            bool explorer=host=="Microsoft.Outlook.Explorer",read=host=="Microsoft.Outlook.Mail.Read";
            if(!explorer&&!read)return "";
            bool reply=explorer?p.ExplorerReply:p.ReadReply;
            bool replyAll=explorer?p.ExplorerReplyAll:p.ReadReplyAll;
            bool forward=explorer?p.ExplorerForward:p.ReadForward;
            if(reply&&replyAll&&forward)return "";
            string tab=explorer?"TabMail":"TabReadMessage";
            string group=explorer?"GroupMailRespond":"GroupRespond";
            string controls=explorer?NativeControl("PostReply"):
                NativeControl("VoteMenu")+NativeControl("ApproveApprovalRequest")+NativeControl("RejectApprovalRequest");
            if(reply)controls+=NativeControl("Reply");
            if(replyAll)controls+=NativeControl("ReplyAll");
            if(forward)controls+=NativeControl("Forward");
            controls+=NativeControl("ReplyWithMeeting")+NativeControl("PersonaSendIMMenu")+NativeControl("RespondActionsMenu");
            return "<tab idMso=\""+tab+"\"><group idMso=\""+group+"\" visible=\"false\"/>"+
                "<group id=\"OfficeToolsNativeRespond\" label=\"Ответ\" insertBeforeMso=\""+group+"\">"+
                controls+"</group></tab>";
        }

        internal static string Ribbon(string host, AddinSettings settings)
        {
            bool word = host == "Microsoft.Word.Document";
            bool compose = host == "Microsoft.Outlook.Mail.Compose";
            bool explorer = host == "Microsoft.Outlook.Explorer";
            bool read = host == "Microsoft.Outlook.Mail.Read";
            if (!word && !compose && !explorer && !read) return null;
            bool one = word ? settings.Word1C : settings.Outlook1C;
            bool files = word ? settings.WordFiles : settings.OutlookFiles;
            string links = (one ? "<button id=\"OfficeTools1C\" label=\"Вставить ссылку 1С\" image=\"OfficeTools1C\" size=\"large\" onAction=\"Paste1CLink\"/>" : "") +
                (files ? "<button id=\"OfficeToolsFile\" label=\"Ссылка на файл\" image=\"OfficeToolsFile\" size=\"large\" onAction=\"PasteFileLink\"/>" +
                "<button id=\"OfficeToolsFolder\" label=\"Ссылка на папку\" image=\"OfficeToolsFolder\" size=\"large\" onAction=\"PasteFolderLink\"/>" : "");
            string modules = ((explorer || read) ? "<button id=\"OfficeToolsTree\" label=\"Дерево переписки\" image=\"OfficeToolsTree\" size=\"large\" onAction=\"ShowConversation\"/>" : "") +
                (!word && settings.Agenda ? "<button id=\"OfficeToolsAgenda\" label=\"Календарь\" image=\"OfficeToolsAgenda\" size=\"large\" onAction=\"OpenAgenda\"/>" : "");
            if (explorer || read)
                modules += "<button id=\"OfficeToolsForward\" label=\"Переслать\" imageMso=\"Forward\" size=\"large\" onAction=\"ForwardMessage\"/>";
#if OFFICE_TOOLS_SETTINGS
            modules += "<button id=\"OfficeToolsSettings\" label=\"Настройки\" image=\"OfficeToolsSettings\" size=\"large\" onAction=\"OpenSettings\"/>";
#endif
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" loadImage=\"LoadImage\"><ribbon><tabs>" +
                "<tab id=\"OfficeToolsTab\" label=\"Office Tools\">" +
                (read || links.Length == 0 ? "" : "<group id=\"OfficeToolsLinks\" label=\"Ссылки\">" + links + "</group>") +
                (modules.Length == 0 ? "" : "<group id=\"OfficeToolsModules\" label=\"Office Tools\">" + modules + "</group>") +
                "</tab>"+NativeRibbonMarkup(host,settings.NativeRibbon)+"</tabs></ribbon></customUI>";
        }

        // Shared Word/Outlook cursor handling uses the same Office Range contract.
        internal static void CompleteInsertion(dynamic added)
        {
            dynamic after = added.Range.Duplicate;
            after.Collapse(0);
            after.InsertAfter(" ");
            after.Collapse(0);
            after.Select();
        }

        // COM is not available on the CI runner. This double models the observable
        // Range operations only; real Word/Outlook opening remains a manual test.
        public sealed class CursorProbe
        {
            public CursorProbe Range { get { return this; } }
            public CursorProbe Duplicate { get { return this; } }
            public string Tail = "";
            public bool Collapsed, Selected;
            public void Collapse(int direction) { if (direction != 0) throw new Exception("Expected collapse end"); Collapsed = true; }
            public void InsertAfter(string text) { if (!Collapsed || Selected) throw new Exception("Separator must follow collapsed hyperlink"); Tail += text; Collapsed = false; }
            public void Select() { if (!Collapsed) throw new Exception("Cursor must be collapsed"); Selected = true; }
        }

        internal static void Check()
        {
            var cursor = new CursorProbe();
            CompleteInsertion(cursor);
            if (cursor.Tail != " " || !cursor.Selected) throw new Exception("Adjacent links must be separated and caret must be after the separator");
            var none = new AddinSettings { Outlook1C=false, OutlookFiles=false, Word1C=false, WordFiles=false, Tree=false, Agenda=false };
            string ribbon = Ribbon("Microsoft.Outlook.Explorer",none);
            if(ribbon.Contains("Paste1CLink")||ribbon.Contains("OpenAgenda"))throw new Exception("Disabled command shown");
            // A standard tree command stays discoverable even if a migrated preference
            // disables execution. The click handler still enforces the saved preference.
            foreach(var host in new[]{"Microsoft.Outlook.Explorer","Microsoft.Outlook.Mail.Read"})
            {
                foreach(var settings in new[]{none,new AddinSettings()})
                {
                    var xml=Ribbon(host,settings);
                    if(!xml.Contains("id=\"OfficeToolsTree\"")||!xml.Contains("onAction=\"ShowConversation\""))
                        throw new Exception("Tree command missing from supported ribbon: "+host);
                    if (!xml.Contains("id=\"OfficeToolsForward\"") || !xml.Contains("onAction=\"ForwardMessage\""))
                        throw new Exception("Forward command missing from supported ribbon: " + host);
                }
            }
            foreach(var host in new[]{"Microsoft.Outlook.Mail.Compose","Microsoft.Word.Document"})
                {
                    var xml = Ribbon(host, new AddinSettings());
                    if (xml.Contains("ShowConversation") || xml.Contains("ForwardMessage"))
                        throw new Exception("Unexpected mail reading command: " + host);
                }
            // Run against generated XML, including native control IDs and isolation
            // of each Outlook ribbon. No command handler or send behavior is replaced.
            foreach(bool explorer in new[]{true,false}){
                string host=explorer?"Microsoft.Outlook.Explorer":"Microsoft.Outlook.Mail.Read";
                string other=explorer?"Microsoft.Outlook.Mail.Read":"Microsoft.Outlook.Explorer";
                string group=explorer?"GroupMailRespond":"GroupRespond";
                for(int mask=0;mask<8;mask++){
                    var opts=new NativeRibbonPreferences();
                    bool reply=(mask&1)!=0, all=(mask&2)!=0, forward=(mask&4)!=0;
                    if(explorer){opts.ExplorerReply=reply;opts.ExplorerReplyAll=all;opts.ExplorerForward=forward;}
                    else{opts.ReadReply=reply;opts.ReadReplyAll=all;opts.ReadForward=forward;}
                    var xml=NativeRibbonMarkup(host,opts);
                    if(mask==7){if(xml!="")throw new Exception("Default must preserve native ribbon");}
                    else{
                        if(!xml.Contains("idMso=\""+group+"\" visible=\"false\"")||
                            xml.Contains("idMso=\"Reply\"")!=reply||
                            xml.Contains("idMso=\"ReplyAll\"")!=all||
                            xml.Contains("idMso=\"Forward\"")!=forward||
                            !xml.Contains("idMso=\"ReplyWithMeeting\"")||!xml.Contains("idMso=\"PersonaSendIMMenu\"")||
                            !xml.Contains("idMso=\"RespondActionsMenu\"")||xml.Contains("onAction")||
                            (!explorer&&(!xml.Contains("VoteMenu")||!xml.Contains("ApproveApprovalRequest")||!xml.Contains("RejectApprovalRequest")))||
                            (explorer&&!xml.Contains("PostReply")))throw new Exception("Unexpected native ribbon selection");
                    }
                    if(NativeRibbonMarkup(other,opts)!=""||NativeRibbonMarkup("Microsoft.Word.Document",opts)!=""||
                        NativeRibbonMarkup("Microsoft.Outlook.Mail.Compose",opts)!="")throw new Exception("Native settings leaked to another window");
                    var full=Ribbon(host,new AddinSettings{NativeRibbon=opts});
                    if(!full.Contains("OfficeToolsTab")||!full.Contains("OfficeToolsTree")||
                        (mask!=7)!=full.Contains("OfficeToolsNativeRespond"))throw new Exception("Native ribbon integration");
                }
            }
            var local = FromPath(@"C:\Docs\Отчёт #1%20.docx", false, false);
            if (local.Address != @"C:\Docs\Отчёт #1%20.docx" || local.Caption != "Отчёт #1%20.docx") throw new Exception("Office hyperlink must receive original Unicode local path and caption");
            var unc = FromPath(@"\\server\share\Папка", true, false);
            if (unc.Address != @"\\server\share\Папка" || unc.Caption != "Папка") throw new Exception("Office hyperlink must receive original Unicode UNC path and caption");
            foreach (var bad in new[] { "relative.txt", "C:relative", @"\\?\C:\foo", @"\\.\pipe\foo", @"C:\file:stream", "https://example.com" })
            {
                bool failed = false;
                try { FromPath(bad, false, false); } catch (InputError) { failed = true; }
                if (!failed) throw new Exception("Unexpected accepted path");
            }
        }
    }
}
