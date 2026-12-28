// NikaS.WordLinks -- .NET Framework 4.x x64, C# 4.0, no Office PIAs required.
using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NikaS.OfficeLinkText;

#if OFFICE_TOOLS_ADDIN
[assembly: AssemblyTitle("Office Tools Add-in for Word")]
[assembly: AssemblyProduct("Office Tools Add-in")]
#else
[assembly: AssemblyTitle("Office Link for Word")]
[assembly: AssemblyProduct("Office Link")]
#endif
[assembly: AssemblyCompany("Office Tools")]
#if OFFICE_TOOLS_ADDIN
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion(OfficeTools.Unified.SettingsLayout.FileVersion)]
[assembly: AssemblyInformationalVersion(OfficeTools.Unified.SettingsLayout.Version)]
#else
[assembly: AssemblyVersion("1.0.2.0")]
[assembly: AssemblyFileVersion("1.0.2.0")]
#endif
[assembly: ComVisible(false)]

namespace NikaS.WordLinks
{
    // The two Office contracts use the standard dual interface vtables.
    [ComVisible(true), ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int mode,
            [MarshalAs(UnmanagedType.IDispatch)] object addIn,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), ComImport, Guid("000C0396-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

#if OFFICE_TOOLS_ADDIN
    [ComVisible(true), Guid("C3F7A69E-62BC-4CED-8476-20E5935B8C42"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
#else
    [ComVisible(true), Guid("EDF655AE-F1B4-4A47-A7E6-F0AB1735E771"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
#endif
    public interface INikaSRibbonCallbacks
    {
        [DispId(1)] void Paste1CLink([MarshalAs(UnmanagedType.IDispatch)] object control);
#if OFFICE_TOOLS_ADDIN
        [DispId(7)] [return: MarshalAs(UnmanagedType.IDispatch)] object LoadImage([MarshalAs(UnmanagedType.BStr)] string imageId);
        [DispId(2)] void PasteFileLink([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void PasteFolderLink([MarshalAs(UnmanagedType.IDispatch)] object control);
#if OFFICE_TOOLS_SETTINGS
        [DispId(6)] void OpenSettings([MarshalAs(UnmanagedType.IDispatch)] object control);
#endif
#endif
    }

#if OFFICE_TOOLS_ADDIN
    [ComVisible(true), Guid("9432D97B-45C0-49CA-8772-5B5E4F6F8137"),
     ProgId("OfficeTools.Addin.Word"), ClassInterface(ClassInterfaceType.None),
     ComDefaultInterface(typeof(INikaSRibbonCallbacks))]
#else
    [ComVisible(true), Guid("813F6C4B-5B01-4393-A103-6DDA480A945C"),
     ProgId("NikaS.WordLinks"), ClassInterface(ClassInterfaceType.None),
     ComDefaultInterface(typeof(INikaSRibbonCallbacks))]
#endif
    public sealed class Connect : INikaSRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility
    {
        #if OFFICE_TOOLS_ADDIN
        public object LoadImage(string imageId) { return OfficeTools.Unified.RibbonIcons.Load(imageId); }
        #endif
        private object host;
        private bool working;

        public void OnConnection(object application, int mode, object addIn, ref Array custom) { host = application; }
        public void OnDisconnection(int mode, ref Array custom) { host = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { host = null; }

        public string GetCustomUI(string ribbonId)
        {
#if OFFICE_TOOLS_ADDIN
            if (ribbonId != "Microsoft.Word.Document") return null;
            return OfficeTools.Unified.FileLinks.Ribbon(ribbonId);
#else
            if (!String.Equals(ribbonId, "Microsoft.Word.Document", StringComparison.OrdinalIgnoreCase))
                return null;
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"><ribbon><tabs>" +
                "<tab idMso=\"TabHome\"><group id=\"NikaSWordLinksGroup\" label=\"1С\">" +
                "<button id=\"NikaSWordPaste1CLink\" label=\"Вставить ссылку 1С\" size=\"large\" " +
                "screentip=\"Вставить ссылку 1С\" supertip=\"Скопируйте ссылку в 1С, поставьте курсор в текст документа и нажмите эту кнопку.\" " +
                "imageMso=\"HyperlinkInsert\" onAction=\"Paste1CLink\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
#endif
        }

        public void Paste1CLink(object control) { InsertLink(control, 0); }
#if OFFICE_TOOLS_ADDIN
        public void PasteFileLink(object control) { InsertLink(control, 1); }
        public void PasteFolderLink(object control) { InsertLink(control, 2); }
#if OFFICE_TOOLS_SETTINGS
        public void OpenSettings(object control)
        {
            if (working) return;
            working = true;
            try
            {
                if (host == null || control == null) throw new InputError("Откройте активное окно Office.");
                if (!Same((object)((dynamic)control).Context, (object)((dynamic)host).ActiveWindow))
                    throw new InputError("Откройте активное окно Office.");
                OfficeTools.Unified.ModuleCommands.OpenSettings();
            }
            catch (Exception) { MessageBox.Show("Не удалось открыть настройки. Проверьте согласованный комплект Office Tools.", "Office Tools", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            finally { working = false; }
        }
#endif
#endif
        private void InsertLink(object control, int kind)
        {
            if (working) return;
            working = true;
            string stage = "Определение окна";
            bool inserted = false;
            IWin32Window owner = null;
            try
            {
                if (host == null || control == null) throw new InputError("Откройте документ Word и щёлкните в тексте.");
                dynamic button = control;
                object window = button.Context;
                if (window == null) throw new InputError("Щёлкните в документе Word и нажмите кнопку на вкладке «Главная».");
                owner = WordWindowHandle.For(window);
                Target first = Locate(window, ref stage);
                Link link;
#if OFFICE_TOOLS_ADDIN
                OfficeTools.Unified.AddinSettings.Require(kind == 0 ? "word1c" : "wordFiles");
                if (kind != 0)
                {
                    stage = "Выбор файла или папки";
                    link = OfficeTools.Unified.FileLinks.Choose(kind == 2, owner);
                    if (link == null) return;
                }
                else
#endif
                {
                stage = "Чтение буфера обмена";
                IDataObject data = Clipboard.GetDataObject();
                string text = data == null ? null : data.GetData(DataFormats.UnicodeText, false) as string;
                link = LinkParser.Parse(text);
                }

                // The OLE clipboard can pump messages. Recheck the same Word window, document, story and cursor.
                Target target = Locate(window, ref stage);
                if (!Same(first.Document, target.Document) || first.Start != target.Start ||
                    !(bool)((dynamic)first.Anchor).InStory(target.Anchor))
                    throw new InputError("Положение курсора изменилось. Щёлкните в нужном месте документа и снова нажмите кнопку.");

                stage = "Вставка гиперссылки";
                dynamic document = target.Document;
                dynamic added = document.Hyperlinks.Add(target.Anchor, link.Address, "", "", link.Caption, Type.Missing);
                inserted = true;
                stage = "Установка курсора после ссылки";
#if OFFICE_TOOLS_ADDIN
                OfficeTools.Unified.FileLinks.CompleteInsertion(added);
#else
                dynamic after = added.Range.Duplicate;
                after.Collapse(0); // wdCollapseEnd
                after.Select();
#endif
            }
            catch (InputError ex) { Notify(owner, ex.Message); }
            catch (Exception ex)
            {
                Notify(owner, ErrorMessage(ex, stage, inserted));
            }
            finally { working = false; }
        }

        private static string ErrorMessage(Exception error, string stage, bool inserted)
        {
            Exception cause = error.GetBaseException();
            ExternalException external = cause as ExternalException;
            int code = external != null ? external.ErrorCode : Marshal.GetHRForException(cause);
            string message;
            if (inserted)
                message = "Ссылка вставлена. Щёлкните после неё, чтобы продолжить ввод.";
            else if (code == unchecked((int)0x800401D0))
                message = "Не удалось открыть буфер обмена. Скопируйте ссылку в 1С ещё раз и повторите вставку.";
            else
                message = "Word не завершил вставку ссылки. Проверьте документ и положение курсора перед повторной попыткой.";
            return message + "\r\nЭтап — " + stage + "\r\nКод ошибки 0x" + code.ToString("X8", CultureInfo.InvariantCulture);
        }

        private sealed class WordWindowHandle : IWin32Window
        {
            public IntPtr Handle { get; private set; }

            // Word owns the dialog. In some builds the window object does not expose Hwnd.
            internal static IWin32Window For(object context)
            {
                try
                {
                    int hwnd = (int)((dynamic)context).Hwnd;
                    return hwnd == 0 ? null : new WordWindowHandle { Handle = new IntPtr(hwnd) };
                }
                catch (COMException) { return null; }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return null; }
            }
        }

        private static void Notify(IWin32Window owner, string text)
        {
            MessageBox.Show(owner, text, "Ссылки 1С для Word", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private sealed class Target
        {
            internal object Document, Anchor;
            internal int Start;
        }

        private Target Locate(object context, ref string stage)
        {
            dynamic app = host;
            dynamic window = context;
            stage = "Проверка активного окна Word";
            if ((int)app.ProtectedViewWindows.Count > 0 && (object)app.ActiveProtectedViewWindow != null)
                throw new InputError("Документ открыт в режиме защищённого просмотра.");
            if ((int)app.Documents.Count == 0)
                throw new InputError("Откройте документ Word и щёлкните в тексте.");
            if (!Same(context, (object)app.ActiveWindow))
                throw new InputError("Щёлкните в нужном документе и нажмите кнопку в его окне.");

            stage = "Проверка документа";
            dynamic document = window.Document;
            if (!Same((object)document, (object)app.ActiveDocument))
                throw new InputError("Активный документ изменился. Щёлкните в нужном окне и повторите вставку.");
            if ((bool)document.ReadOnly || (int)document.ProtectionType != -1)
                throw new InputError("Документ защищён от редактирования.");

            stage = "Проверка положения курсора";
            dynamic selection = window.Selection;
            dynamic anchor = selection.Range.Duplicate;
            int start = (int)anchor.Start;
            if (!Same((object)document, (object)anchor.Document) || (int)selection.Type != 1 ||
                    start != (int)anchor.End)
                throw new InputError("Щёлкните один раз в тексте без выделения и нажмите кнопку.");

            // wdAtEndOfRowMarker, wdInFieldCode, wdInFieldResult, wdInContentControl
            foreach (int information in new int[] { 31, 44, 45, 46 })
            {
                if (Convert.ToBoolean(IndexedProperty((object)selection, "Information", information)))
                    throw new InputError("Поставьте курсор в обычный текст вне поля, ссылки или элемента управления.");
            }
            if (AtCellEnd((object)anchor))
                throw new InputError("Поставьте курсор перед концом ячейки.");
            return new Target { Document = document, Anchor = anchor, Start = start };
        }

        private static bool AtCellEnd(object anchor)
        {
            dynamic range = ((dynamic)anchor).Duplicate;
            range.MoveEnd(1, 1); // wdCharacter
            string next = (string)range.Text;
            return next != null && next.IndexOf('\a') >= 0;
        }

        private static object IndexedProperty(object source, string name, int index)
        {
            try
            {
                return source.GetType().InvokeMember(name, BindingFlags.GetProperty, null, source,
                    new object[] { index }, CultureInfo.InvariantCulture);
            }
            catch (TargetInvocationException ex)
            {
                if (ex.InnerException == null) throw;
                throw ex.InnerException;
            }
        }

        private static bool Same(object left, object right)
        {
            if (left == null || right == null) return false;
            if (Object.ReferenceEquals(left, right)) return true;
            IntPtr p = Marshal.GetIUnknownForObject(left);
            try
            {
                IntPtr q = Marshal.GetIUnknownForObject(right);
                try { return p == q; }
                finally { Marshal.Release(q); }
            }
            finally { Marshal.Release(p); }
        }
    }

    [ComVisible(false)]
    public static class Checks
    {
        public static void Run() {
            LinkParser.Check();
#if OFFICE_TOOLS_ADDIN
            OfficeTools.Unified.FileLinks.Check();
#endif
        }
    }
}
