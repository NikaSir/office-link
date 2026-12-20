// NikaS.OfficeLinks -- .NET Framework 4.x x64, C# 4.0, no Office PIAs required.
using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NikaS.OfficeLinkText;
using Microsoft.CSharp.RuntimeBinder;

[assembly: AssemblyTitle("Office Link for Outlook")]
[assembly: AssemblyProduct("Office Link")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.2.0")]
[assembly: AssemblyFileVersion("1.0.2.0")]
[assembly: ComVisible(false)]

namespace NikaS.OfficeLinks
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

    [ComVisible(true), Guid("1329A264-46DF-433E-A371-162330905E4B"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface INikaSRibbonCallbacks
    {
        [DispId(1)] void Paste1CLink([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("72C76ACA-46D4-48D3-B894-896BA7C21B77"),
     ProgId("NikaS.OfficeLinks"), ClassInterface(ClassInterfaceType.None),
     ComDefaultInterface(typeof(INikaSRibbonCallbacks))]
    public sealed class Connect : INikaSRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility
    {
        private object host;
        private bool working;

        public void OnConnection(object application, int mode, object addIn, ref Array custom) { host = application; }
        public void OnDisconnection(int mode, ref Array custom) { host = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { host = null; }

        public string GetCustomUI(string ribbonId)
        {
            string tab;
            switch (ribbonId)
            {
                case "Microsoft.Outlook.Mail.Compose": tab = "TabNewMailMessage"; break;
                case "Microsoft.Outlook.Explorer": tab = "TabMail"; break;
                default: return null;
            }
            // The Outlook Mail Ticker add-in uses the same qualified group on TabMail.
            string group = ribbonId == "Microsoft.Outlook.Explorer"
                ? "<group idQ=\"nikas:OutlookService\" label=\"Сервис\">"
                : "<group id=\"NikaSLinksGroup\" label=\"1С\">";
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" " +
                "xmlns:nikas=\"urn:nikas:outlook:service\"><ribbon><tabs>" +
                "<tab idMso=\"" + tab + "\">" + group +
                "<button id=\"NikaSPaste1CLink\" label=\"Вставить ссылку 1С\" size=\"large\" " +
                "screentip=\"Вставить ссылку 1С\" supertip=\"Скопируйте ссылку в 1С, поставьте курсор в текст письма и нажмите эту кнопку.\" " +
                "imageMso=\"HyperlinkInsert\" onAction=\"Paste1CLink\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }

        public void Paste1CLink(object control)
        {
            if (working) return;
            working = true;
            string stage = "Определение окна";
            bool inserted = false;
            try
            {
                if (host == null || control == null) throw new InputError("Откройте черновик и щёлкните в тексте письма.");
                dynamic button = control;
                object window = button.Context;
                if (window == null) throw new InputError("Откройте черновик и нажмите кнопку на вкладке «Сообщение».");
                Target first = Locate(window, ref stage);
                stage = "Чтение буфера обмена";
                IDataObject data = Clipboard.GetDataObject();
                string text = data == null ? null : data.GetData(DataFormats.UnicodeText, false) as string;
                Link link = LinkParser.Parse(text);

                // The OLE clipboard can pump messages. Recheck the same window, draft and cursor.
                Target target = Locate(window, ref stage);
                if (!Same(first.Document, target.Document) || !Same(first.Item, target.Item) ||
                    first.Start != target.Start || first.Story != target.Story)
                    throw new InputError("Положение курсора изменилось. Щёлкните в нужном месте письма и снова нажмите кнопку.");

                stage = "Вставка гиперссылки";
                dynamic document = target.Document;
                dynamic added = document.Hyperlinks.Add(target.Anchor, link.Address, "", "", link.Caption, Type.Missing);
                inserted = true;
                stage = "Установка курсора после ссылки";
                dynamic after = added.Range.Duplicate;
                after.Collapse(0); // wdCollapseEnd
                after.Select();
            }
            catch (InputError ex) { Notify(ex.Message); }
            catch (Exception ex)
            {
                Notify(ErrorMessage(ex, stage, inserted));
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
                message = "Outlook не завершил вставку ссылки. Проверьте текст письма и положение курсора перед повторной попыткой.";
            return message + "\r\nЭтап — " + stage + "\r\nКод ошибки 0x" + code.ToString("X8", CultureInfo.InvariantCulture);
        }

        private static void Notify(string text)
        {
            MessageBox.Show(text, "Вставить ссылку 1С", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private sealed class Target
        {
            internal object Document, Item, Anchor;
            internal int Start, Story;
        }

        private Target Locate(object context, ref string stage)
        {
            dynamic app = host;
            dynamic window = context;
            stage = "Проверка активного окна";
            if (!Same(context, (object)app.ActiveWindow()))
                throw new InputError("Нажмите кнопку в окне нужного черновика.");
            int kind = (int)window.Class;
            if (kind != 35 && kind != 34)
                throw new InputError("Создайте письмо или откройте ответ.");
            stage = "Проверка черновика Outlook";
            dynamic mail = kind == 35 ? window.CurrentItem : window.ActiveInlineResponse;
            if (mail == null || (int)mail.Class != 43 || (bool)mail.Sent)
                throw new InputError("Создайте новое письмо или ответ и щёлкните в тексте сообщения.");
            int format = (int)mail.BodyFormat;
            if (format != 2 && format != 3)
                throw new InputError("Для гиперссылки выберите формат HTML или RTF на вкладке «Формат текста».");
            stage = "Получение редактора письма Outlook";
            dynamic doc = kind == 35 ? window.WordEditor : window.ActiveInlineResponseWordEditor;
            if (doc == null) throw new InputError("Откройте ответ в отдельном окне и щёлкните в тексте.");
            stage = "Получение курсора в редакторе письма";
            dynamic selection = MailSelection((object)doc);
            stage = "Проверка положения курсора";
            dynamic anchor = selection.Range.Duplicate;
            int start = (int)anchor.Start;
            int story = (int)anchor.StoryType;
            if (!Same((object)doc, (object)anchor.Document) || (int)selection.Type != 1 ||
                start != (int)anchor.End || story != 1)
                throw new InputError("Щёлкните один раз в тексте без выделения и нажмите кнопку.");
            if (Probe(() => (bool)doc.ReadOnly) ||
                Probe(() => (int)doc.ProtectionType != -1))
                throw new InputError("Документ защищён от редактирования.");
            foreach (int info in new int[] { 31, 44, 45, 46 })
            {
                int index = info;
                if (Probe(() => Convert.ToBoolean(IndexedProperty((object)selection, "Information", index))))
                    throw new InputError("Поставьте курсор в обычный текст вне поля, ссылки или элемента управления.");
            }
            if (Probe(() => AtCellEnd((object)anchor)))
                throw new InputError("Поставьте курсор перед концом ячейки.");
            return new Target { Document = doc, Item = mail, Anchor = anchor, Start = start, Story = story };
        }

        private static object MailSelection(object document)
        {
            dynamic editor = document;
            Func<object>[] routes = {
                () => (object)editor.Windows.Item(1).Selection,
                () => (object)editor.ActiveWindow.Selection,
                () => (object)editor.Application.Selection
            };
            foreach (Func<object> route in routes)
            {
                try
                {
                    dynamic cursor = route();
                    if (cursor != null && Same(document, (object)cursor.Range.Document))
                        return cursor;
                }
                catch (COMException) { }
                catch (RuntimeBinderException) { }
            }
            throw new InputError("Не удалось определить положение курсора в письме. Щёлкните в тексте и повторите вставку. Если вы отвечаете в области чтения, откройте ответ в отдельном окне.");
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

        // Known unsupported WordMail properties are optional, Office still enforces all
        // actual edit restrictions on Hyperlinks.Add. The draft and cursor checks are mandatory.
        private static bool Probe(Func<bool> query)
        {
            try { return query(); }
            catch (RuntimeBinderException) { return false; }
            catch (MissingMemberException) { return false; }
            catch (COMException ex)
            {
                int h = ex.ErrorCode;
                if (h == unchecked((int)0x800A180E) || h == unchecked((int)0x800A01B6) ||
                    h == unchecked((int)0x800A01BD) || h == unchecked((int)0x80020003) ||
                    h == unchecked((int)0x80020006)) return false;
                throw;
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
        public static void Run() { LinkParser.Check(); }
    }
}
