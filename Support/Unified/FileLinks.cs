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
#if OFFICE_TOOLS_SETTINGS
            modules += "<button id=\"OfficeToolsSettings\" label=\"Настройки\" image=\"OfficeToolsSettings\" size=\"large\" onAction=\"OpenSettings\"/>";
#endif
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" loadImage=\"LoadImage\"><ribbon><tabs>" +
                "<tab id=\"OfficeToolsTab\" label=\"Office Tools\">" +
                (read || links.Length == 0 ? "" : "<group id=\"OfficeToolsLinks\" label=\"Ссылки\">" + links + "</group>") +
                (modules.Length == 0 ? "" : "<group id=\"OfficeToolsModules\" label=\"Office Tools\">" + modules + "</group>") +
                "</tab></tabs></ribbon></customUI>";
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
                }
            }
            foreach(var host in new[]{"Microsoft.Outlook.Mail.Compose","Microsoft.Word.Document"})
                if(Ribbon(host,new AddinSettings()).Contains("ShowConversation"))throw new Exception("Unexpected tree command: "+host);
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
