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
            // Encode segments independently: literal percent sequences and # must not become URI syntax.
            string[] parts = full.Split('\\');
            for (int i = unc ? 3 : 1; i < parts.Length; i++) parts[i] = Uri.EscapeDataString(parts[i]);
            string address = unc ? "file://" + parts[2] + "/" + String.Join("/", parts, 3, parts.Length - 3)
                : "file:///" + String.Join("/", parts);
            Uri parsed;
            if (!Uri.TryCreate(address, UriKind.Absolute, out parsed) || !parsed.IsFile || parsed.UserInfo.Length != 0)
                throw new InputError("Не удалось сформировать ссылку на выбранный объект.");
            string caption = Path.GetFileName(full.TrimEnd('\\'));
            return new Link(address, String.IsNullOrEmpty(caption) ? full : caption);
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
            string links = (one ? "<button id=\"OfficeTools1C\" label=\"Вставить ссылку 1С\" imageMso=\"HyperlinkInsert\" size=\"large\" onAction=\"Paste1CLink\"/>" : "") +
                (files ? "<button id=\"OfficeToolsFile\" label=\"Ссылка на файл\" imageMso=\"FileOpen\" size=\"large\" onAction=\"PasteFileLink\"/>" +
                "<button id=\"OfficeToolsFolder\" label=\"Ссылка на папку\" imageMso=\"FileOpen\" size=\"large\" onAction=\"PasteFolderLink\"/>" : "");
            string modules = ((explorer || read) && settings.Tree ? "<button id=\"OfficeToolsTree\" label=\"Дерево переписки\" imageMso=\"ArrangeByConversation\" size=\"large\" onAction=\"ShowConversation\"/>" : "") +
                (!word && settings.Agenda ? "<button id=\"OfficeToolsAgenda\" label=\"Календарь\" imageMso=\"CalendarViewDay\" size=\"large\" onAction=\"OpenAgenda\"/>" : "");
#if OFFICE_TOOLS_SETTINGS
            modules += "<button id=\"OfficeToolsSettings\" label=\"Настройки\" imageMso=\"ApplicationOptionsDialog\" size=\"large\" onAction=\"OpenSettings\"/>";
#endif
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"><ribbon><tabs>" +
                "<tab id=\"OfficeToolsTab\" label=\"Office Tools\">" +
                (read || links.Length == 0 ? "" : "<group id=\"OfficeToolsLinks\" label=\"Ссылки\">" + links + "</group>") +
                (modules.Length == 0 ? "" : "<group id=\"OfficeToolsModules\" label=\"Office Tools\">" + modules + "</group>") +
                "</tab></tabs></ribbon></customUI>";
        }

        internal static void Check()
        {
            var none = new AddinSettings { Outlook1C=false, OutlookFiles=false, Word1C=false, WordFiles=false, Tree=false, Agenda=false };
            string ribbon = Ribbon("Microsoft.Outlook.Explorer",none);
            if(ribbon.Contains("Paste1CLink")||ribbon.Contains("ShowConversation")||ribbon.Contains("OpenAgenda"))throw new Exception("Disabled command shown");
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
