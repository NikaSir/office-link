using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Threading;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Office Link для Word — установка")]
[assembly: AssemblyProduct("Office Link")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.2.0")]

internal static class WordSetup
{
    const string Id = "{813F6C4B-5B01-4393-A103-6DDA480A945C}";
    const string Prog = "NikaS.WordLinks";
    const string Cls = "NikaS.WordLinks.Connect";
    const string Mark = "NikaSWordLinksOwner";
    const string Template = "NikaS_1C_Word.dotm";
    const string PayloadName = "NikaS.WordLinks.dll";
    const string Title = "Ссылки 1С для Word";
    const string ComKey = @"Software\Classes\CLSID\" + Id;
    const string ProgKey = @"Software\Classes\" + Prog;
    const string AddinKey = @"Software\Microsoft\Office\Word\Addins\" + Prog;
    static readonly string[] Keys = { ComKey, ProgKey, AddinKey };
    static readonly RegistryKey User = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64);
    static readonly string Data = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NikaS", "WordLinks");
    static string stage = "Запуск установщика";
    static bool reportMode;
    static string reportPath;
    static string statusPath;
    static bool reportWritten;
    static bool hasWarnings;
    static readonly Encoding ReportEncoding = new UTF8Encoding(false);
    static readonly List<string> history = new List<string>();
    static readonly List<string> notes = new List<string>();

    [STAThread]
    static int Main(string[] args) {
        if (args.Length == 1 && String.Equals(args[0], "/verify-component", StringComparison.OrdinalIgnoreCase))
            return VerifyInstalledComponent();
        bool remove = args.Length > 0 && String.Equals(args[0], "/uninstall", StringComparison.OrdinalIgnoreCase);
        try {
            ReadReportArgument(args, remove);
            Begin(stage);
            Application.EnableVisualStyles();
            string mutexName = @"Local\NikaS.OfficeLinks.Setup." + WindowsIdentity.GetCurrent().User.Value;
            string message;
            using (var mutex = new Mutex(false, mutexName)) {
                bool acquired;
                try { acquired = mutex.WaitOne(0); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired) throw new Exception("Уже открыт другой установщик ссылок 1С.");
                try {
                    Begin("Проверка открытых окон Word");
                    RequireClosed("WINWORD");
                    if (remove) {
                        if (MessageBox.Show("Удалить установленную кнопку 1С из Word?", Title,
                            MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                            throw new OperationCanceledException();
                        message = Configure(true, null);
                    } else {
                        Begin("Проверка версии Word");
                        RequireOffice64("Word", "WINWORD.EXE");
                        Record("Найден настольный Word x64.");
                        Begin("Выбор папки автозагрузки Word");
                        string startup = WordStartup();
                        Record("Папка автозагрузки Word: " + startup);
                        RequireClosed("WINWORD");
                        message = Configure(false, startup);
                    }
                } finally { mutex.ReleaseMutex(); }
            }
            return Finish(0, message, Data);
        } catch (OperationCanceledException) {
            return reportMode ? Finish(2, remove ? "Удаление отменено пользователем." : "Установка отменена пользователем.", Data) : 0;
        } catch (Exception e) {
            var cause = e.GetBaseException();
            return Finish(1, "Установка или удаление прерваны.\r\nЭтап — " + stage +
                "\r\n" + cause.Message + "\r\nКод 0x" + Marshal.GetHRForException(cause).ToString("X8"), Data);
        }
    }

    static void ReadReportArgument(string[] args, bool removing) {
        int index = removing ? 1 : 0;
        if (args.Length == index) return;
        if (!String.Equals(args[index], "/report", StringComparison.OrdinalIgnoreCase))
            throw new Exception("Неизвестный параметр запуска.");
        reportMode = true;
        if (args.Length == index + 4 && String.Equals(args[index + 2], "/status", StringComparison.OrdinalIgnoreCase))
            statusPath = ExistingTextPath(args[index + 3]);
        else if (args.Length != index + 2)
            throw new Exception("Неизвестный параметр запуска.");

        string path = ExistingTextPath(args[index + 1]);
        if (String.Equals(statusPath, path, StringComparison.OrdinalIgnoreCase)) {
            statusPath = null;
            throw new Exception("Укажи разные файлы для отчёта и служебного статуса.");
        }
        reportPath = path;
        reportWritten = true;
    }

    static string ExistingTextPath(string value) {
        if (String.IsNullOrWhiteSpace(value) || !Path.IsPathRooted(value))
            throw new Exception("Укажи полный путь к текстовому отчёту установки.");
        string path = Path.GetFullPath(value);
        if (!String.Equals(Path.GetExtension(path), ".txt", StringComparison.OrdinalIgnoreCase) || !File.Exists(path))
            throw new Exception("Файл отчёта не найден. Запусти установку из распакованной папки.");
        return path;
    }

    static void Begin(string operation) {
        stage = operation;
        Record("Этап — " + stage);
    }

    static void Record(string line) {
        history.Add(line);
        if (reportPath == null || !reportWritten) return;
        try { File.AppendAllText(reportPath, line + Environment.NewLine, ReportEncoding); }
        catch (IOException) { reportWritten = false; }
        catch (UnauthorizedAccessException) { reportWritten = false; }
    }

    static void Warn(string message) {
        hasWarnings = true;
        notes.Add("Предупреждение — " + message);
    }

    static string ResultLine(int code, string message) {
        string result = code == 0 ? "Успех" : code == 2 ? "Отмена" : code == 3 ? "Завершено с предупреждениями" : "Ошибка";
        return "Итог — " + result + ". " + message;
    }

    static bool WriteToStandardOutput(string message) {
        try {
            var output = Console.OpenStandardOutput();
            if (ReferenceEquals(output, Stream.Null) || !output.CanWrite) return false;
            byte[] data = ReportEncoding.GetBytes(message + Environment.NewLine);
            output.Write(data, 0, data.Length);
            output.Flush();
            return true;
        } catch (IOException) { return false; }
          catch (UnauthorizedAccessException) { return false; }
    }

    static bool ReportStatus(string message) {
        if (statusPath != null) {
            try {
                File.AppendAllText(statusPath, message + Environment.NewLine, ReportEncoding);
                return true;
            } catch (IOException) { }
              catch (UnauthorizedAccessException) { }
        }
        return WriteToStandardOutput(message);
    }

    static int Finish(int code, string message, string folder) {
        foreach (var note in notes) Record(note);

        if (code == 0 && hasWarnings) code = 3;
        Record(ResultLine(code, message));
        string reportIssue = null;
        if (reportMode && !reportWritten) {
            reportIssue = reportPath == null ? "Основной отчёт Word недоступен."
                : "Основной отчёт Word не удалось дописать: " + reportPath;
            if (code == 0) code = 3;
            history.Insert(history.Count - 1, "Предупреждение — " + reportIssue);
            history[history.Count - 1] = ResultLine(code, message);
        }

        bool persisted = false;
        string fallback = Path.Combine(folder, "last-setup.txt");
        try {
            Directory.CreateDirectory(folder);
            if (!(reportWritten && String.Equals(reportPath, fallback, StringComparison.OrdinalIgnoreCase)))
                File.WriteAllText(fallback, String.Join(Environment.NewLine, history.ToArray()) + Environment.NewLine, ReportEncoding);
            persisted = true;
        } catch (IOException) { }
          catch (UnauthorizedAccessException) { }

        if (!reportWritten && !persisted) {
            if (code == 0) code = 3;
            if (reportIssue != null) reportIssue += Environment.NewLine;
            reportIssue += "Резервный отчёт Word не удалось сохранить: " + fallback;
        } else if (reportIssue != null) {
            reportIssue += Environment.NewLine + "Полный отчёт Word сохранён в " + fallback;
        }

        if (!reportMode || (reportIssue != null && !ReportStatus(reportIssue))) {
            if (notes.Count != 0) message += "\r\n\r\n" + String.Join("\r\n", notes.ToArray());
            if (reportIssue != null) message += "\r\n\r\n" + reportIssue;
            else if (persisted) message += "\r\n\r\nОтчёт сохранён в " + fallback;
            MessageBox.Show(message, Title, MessageBoxButtons.OK,
                code == 1 || code == 3 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }
        return code;
    }

    static string Hash(string path) {
        using (var s = File.OpenRead(path))
        using (var h = SHA256.Create()) return BitConverter.ToString(h.ComputeHash(s)).Replace("-", "");
    }
    static void RequireClosed(string name) {
        int session = Process.GetCurrentProcess().SessionId;
        foreach (var process in Process.GetProcessesByName(name)) using (process) {
            if (process.SessionId == session)
                throw new Exception("Сохрани открытые документы, полностью закрой Word и снова запусти установщик.");
        }
    }
    static string ExeFromCommand(string raw, string name) {
        if (String.IsNullOrWhiteSpace(raw)) return null;
        string expanded = Environment.ExpandEnvironmentVariables(raw.Trim()).TrimStart(new char[] { '"' });
        int end = expanded.IndexOf(name, StringComparison.OrdinalIgnoreCase);
        if (end < 0) return null;
        string p = expanded.Substring(0,end + name.Length);
        return Path.IsPathRooted(p) && String.Equals(Path.GetFileName(p),name,StringComparison.OrdinalIgnoreCase) && File.Exists(p) ? p : null;
    }
    static void RequireOffice64(string app, string exe) {
        Type type = Type.GetTypeFromProgID(app + ".Application");
        if (type == null) throw new Exception("Не найдено настольное приложение " + app + ".");
        string executable = null;
        foreach (var view in new RegistryView[]{RegistryView.Registry64, RegistryView.Registry32}) {
            using (var classes = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot,view))
            using (var server = classes.OpenSubKey(@"CLSID\" + type.GUID.ToString("B") + @"\LocalServer32"))
                if (server != null) executable = ExeFromCommand(server.GetValue(null) as string, exe);
            if (executable != null) break;
        }
        if (executable == null) {
            foreach (var hive in new RegistryHive[]{RegistryHive.CurrentUser, RegistryHive.LocalMachine}) {
                foreach (var view in new RegistryView[]{RegistryView.Registry64, RegistryView.Registry32}) {
                    using (var root = RegistryKey.OpenBaseKey(hive,view))
                    using (var path = root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\" + exe))
                        if (path != null) executable = ExeFromCommand(path.GetValue(null) as string, exe);
                    if (executable != null) break;
                }
                if (executable != null) break;
            }
        }
        if (executable == null) throw new Exception("Не удалось найти " + exe + " для проверки разрядности.");
        using (var f = File.OpenRead(executable)) using (var reader = new BinaryReader(f)) {
            if (reader.ReadUInt16() != 0x5A4D) throw new IOException("Неизвестный формат " + exe);
            f.Position = 0x3C;
            int offset = reader.ReadInt32();
            if (offset <= 0 || offset > f.Length-6) throw new IOException("Повреждён заголовок " + exe);
            f.Position = offset;
            if (reader.ReadUInt32() != 0x4550 || reader.ReadUInt16() != 0x8664)
                throw new Exception("Для этого комплекта нужен " + app + " для Windows x64.");
        }
    }
    static string WordStartup() {
        string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Word", "STARTUP");
        foreach (string version in new string[]{"16.0","15.0","14.0"}) {
            using (var options = User.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\Word\Options")) {
                if (options == null) continue;
                string configured = options.GetValue("STARTUP-PATH") as string;
                if (configured != null) configured = Environment.ExpandEnvironmentVariables(configured);
                if (!String.IsNullOrWhiteSpace(configured) && Path.IsPathRooted(configured))
                    path = Path.GetFullPath(configured);
                break;
            }
        }
        var answer = MessageBox.Show("Установить кнопку «Вставить ссылку 1С» в Word для этого пользователя?\r\n\r\nПапка автозагрузки Word:\r\n" + path + "\r\n\r\nУстановщик переместит прежний штатный шаблон из этой папки в резервную копию." +
            "\r\n\r\nЕсли в Word настроена другая папка, нажми «Нет» и выбери её.",
            "Ссылки 1С", MessageBoxButtons.YesNoCancel);
        if (answer == DialogResult.Cancel) throw new OperationCanceledException();
        if (answer == DialogResult.Yes) return path;
        using (var browser = new FolderBrowserDialog()) {
            browser.Description = "Папка автозагрузки, указанная в параметрах Word";
            browser.SelectedPath = path;
            if (browser.ShowDialog() != DialogResult.OK) throw new OperationCanceledException();
            return browser.SelectedPath;
        }
    }
    // Each snapshot covers one product-owned subtree. No shared Office key is removed.
    sealed class Tree {
        internal readonly Dictionary<string, object> Values = new Dictionary<string, object>();
        internal readonly Dictionary<string, RegistryValueKind> Kinds = new Dictionary<string, RegistryValueKind>();
        internal readonly Dictionary<string, Tree> Children = new Dictionary<string, Tree>();
        internal Tree(RegistryKey k) {
            foreach (string v in k.GetValueNames()) {
                Values[v] = k.GetValue(v, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                Kinds[v] = k.GetValueKind(v);
            }
            foreach (string n in k.GetSubKeyNames()) using (var sub = k.OpenSubKey(n)) Children[n] = new Tree(sub);
        }
        internal void Write(RegistryKey k) {
            foreach (var v in Values) k.SetValue(v.Key, v.Value, Kinds[v.Key]);
            foreach (var sub in Children) using (var child = k.CreateSubKey(sub.Key)) sub.Value.Write(child);
        }
    }
    static Tree Snapshot(string name) {
        using (var k = User.OpenSubKey(name)) {
            if (k == null) return null;
            if (!String.Equals(k.GetValue(Mark) as string, Id, StringComparison.Ordinal))
                throw new Exception("Найдена существующая регистрация другого установщика. " + name);
            return new Tree(k);
        }
    }
    static RegistryKey Owned(string name) {
        var k = User.CreateSubKey(name);
        k.SetValue(Mark, Id);
        return k;
    }
    static void DeleteOwned(string name) {
        using (var k = User.OpenSubKey(name)) {
            if (k == null) return;
            if (!String.Equals(k.GetValue(Mark) as string, Id, StringComparison.Ordinal))
                throw new Exception("Отмена удаления записи без метки NikaS. " + name);
        }
        User.DeleteSubKeyTree(name);
    }

    static void RegisterClass(string dll) {
        string fullname = AssemblyName.GetAssemblyName(dll).FullName;
        using (var k = Owned(ComKey)) {
            k.SetValue("", Cls);
            using (var p = k.CreateSubKey("ProgId")) p.SetValue("", Prog);
            using (var p = k.CreateSubKey("InprocServer32")) {
                p.SetValue("", "mscoree.dll");
                p.SetValue("ThreadingModel", "Both");
                p.SetValue("Class", Cls);
                p.SetValue("Assembly", fullname);
                p.SetValue("RuntimeVersion", "v4.0.30319");
                p.SetValue("CodeBase", new Uri(dll).AbsoluteUri);
            }
        }
        using (var k = Owned(ProgKey)) {
            k.SetValue("", Cls);
            using (var p = k.CreateSubKey("CLSID")) p.SetValue("", Id);
        }
    }

    static void CheckClass(string dll) {
        Type t = Type.GetTypeFromProgID(Prog, true);
        if (t.GUID != new Guid(Id)) throw new Exception("ProgID указывает на другой класс.");
        object o = Activator.CreateInstance(t);
        var dispatchPtr = IntPtr.Zero;
        var p = Marshal.GetIUnknownForObject(o);
        try {
            foreach (Guid iid0 in new Guid[] { new Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
                    new Guid("000C0396-0000-0000-C000-000000000046"),
                    new Guid("EDF655AE-F1B4-4A47-A7E6-F0AB1735E771") }) {
                var iid = iid0;
                IntPtr q;
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(p, ref iid, out q));
                Marshal.Release(q);
            }
            // Invoke GetIDsOfNames on the default IDispatch vtable, as Office does for ribbon callbacks.
            Guid dispatchIid = new Guid("00020400-0000-0000-C000-000000000046");
            Marshal.ThrowExceptionForHR(Marshal.QueryInterface(p, ref dispatchIid, out dispatchPtr));
            var table = Marshal.ReadIntPtr(dispatchPtr);
            var getIds = (NamesDelegate)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(table, 5 * IntPtr.Size), typeof(NamesDelegate));
            Guid nullIid = Guid.Empty;
            var ids = new int[1];
            Marshal.ThrowExceptionForHR(getIds(dispatchPtr, ref nullIid, new string[]{"Paste1CLink"}, 1, 0, ids));
            if (ids[0] != 1) throw new Exception("Кнопка 1С не привязана к ожидаемой команде.");
            var asm = Assembly.LoadFrom(dll);
            if (!String.Equals(Path.GetFullPath(asm.Location), Path.GetFullPath(dll), StringComparison.OrdinalIgnoreCase))
                throw new Exception("CLR загрузила другую версию модуля.");
            asm.GetType("NikaS.WordLinks.Checks", true).GetMethod("Run", BindingFlags.Public|BindingFlags.Static).Invoke(null, null);
        } finally {
            if (dispatchPtr != IntPtr.Zero) Marshal.Release(dispatchPtr);
            Marshal.Release(p);
        }
    }

    static int VerifyInstalledComponent() {
        try {
            string digest = PayloadHash(EmbeddedPayload());
            string dll = PayloadPath(digest);
            VerifyPayload(dll, digest);
            if (!HasRegisteredPath(dll)) throw new IOException("COM указывает на другую сборку Word.");
            CheckClass(dll);
            return 0;
        } catch (Exception e) {
            var cause = e.GetBaseException();
            // Keep the worker's diagnostic below the size of its redirected output pipe.
            string message = cause.Message;
            if (message.Length > 800) message = message.Substring(0, 800);
            WriteToStandardOutput(message + " (0x" + Marshal.GetHRForException(cause).ToString("X8") + ")");
            return 1;
        }
    }

    static void CheckClassInWorker() {
        // COM activation can lock the DLL until this worker exits. The installer can then roll back safely.
        var startInfo = new ProcessStartInfo(typeof(WordSetup).Assembly.Location, "/verify-component") {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            StandardOutputEncoding = ReportEncoding,
            CreateNoWindow = true
        };
        using (var worker = Process.Start(startInfo)) {
            if (!worker.WaitForExit(30000)) {
                try { worker.Kill(); worker.WaitForExit(5000); }
                catch (InvalidOperationException) { }
                throw new TimeoutException("Проверка надстройки Word не завершилась за 30 секунд.");
            }
            if (worker.ExitCode == 0) return;
            string details = worker.StandardOutput.ReadToEnd().Trim();
            throw new IOException("Проверка надстройки Word завершилась с ошибкой. " + details);
        }
    }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    delegate int NamesDelegate(IntPtr self, ref Guid iid,
        [MarshalAs(UnmanagedType.LPArray, ArraySubType=UnmanagedType.LPWStr, SizeParamIndex=3)] string[] names,
        uint count, uint locale, [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex=3)] int[] ids);


    static readonly string[] KnownHashes = {
        "005920F274434DE69357B94F70DCB24AD0711302DCB1E3DFE9D33E4AEB0F006E",
        "E346935826D685F4DDEED99913CA9455B2EB0564EA4A624B99F904B687A9F083",
        "222E1237163BB8A822FAC6B45E146D0D6BB8694EA75FBE8AC9159CC8B8970DB4",
        "98DE3C9ED0F0039F584B8BB8DC30C487C97C85573A6237668E09F24BBAF8493B"
    };

    static readonly string[] ReleasedPayloadHashes = {
        "E4DC4F9491E8C2AEFE1D194138236A8633CEDC0C425ACDC8F8A608D1DC4740DE",
        "189D73B2AE7CDC836C85EEAF88A89FA2A0B53B5C16D8C83E5330069405B5A143"
    };

    static bool IsKnownTemplate(string digest) {
        return Array.IndexOf(KnownHashes, digest) >= 0;
    }

    static bool IsReparse(string path) {
        return (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0;
    }

    // A verified copy is written first, independently of whether the two paths share a volume.
    // Renaming the source in its directory permits a second identity check before final removal.
    internal static void ArchiveTemplate(string startup, string backups) {
        string input = Path.Combine(startup, Template);
        if (!File.Exists(input)) {
            string status = "Прежний шаблон отсутствует в папке автозагрузки: " + input;
            foreach (string known in KnownHashes) {
                string copy = Path.Combine(backups, known + "-" + Template);
                if (File.Exists(copy)) status += Environment.NewLine + "Ранее сохранённая копия: " + copy;
            }
            notes.Add(status);
            return;
        }
        if (IsReparse(input)) {
            Warn("В папке автозагрузки осталась ссылка на прежний шаблон. Проверь её в Word: " + input);
            return;
        }
        string digest = Hash(input);
        if (!IsKnownTemplate(digest)) {
            Warn("В папке автозагрузки остался прежний шаблон с неизвестным содержимым. Проверь его в Word: " + input);
            return;
        }
        string folder = Path.GetFullPath(backups).TrimEnd(new char[] { Path.DirectorySeparatorChar }) + Path.DirectorySeparatorChar;
        string startupPrefix = Path.GetFullPath(startup).TrimEnd(new char[] { Path.DirectorySeparatorChar }) + Path.DirectorySeparatorChar;
        if (folder.StartsWith(startupPrefix, StringComparison.OrdinalIgnoreCase))
            throw new IOException("Папка резервных копий должна находиться вне автозагрузки Word.");
        Directory.CreateDirectory(folder);
        string target = Path.Combine(folder, digest + "-" + Template);
        if (!File.Exists(target)) {
            string stageFile = Path.Combine(folder, ".copy-" + Guid.NewGuid().ToString("N"));
            try {
                File.Copy(input, stageFile, false);
                if (Hash(stageFile) != digest) throw new IOException("Шаблон изменился во время копирования.");
                File.Move(stageFile, target);
            } finally { if (File.Exists(stageFile)) File.Delete(stageFile); }
        }
        if (IsReparse(target) || Hash(target) != digest)
            throw new IOException("Проверь существующую резервную копию: " + target);
        string temp = Path.Combine(startup, ".NikaS-1C-" + Guid.NewGuid().ToString("N") + ".saved");
        File.Move(input, temp);
        try {
            if (IsReparse(temp) || Hash(temp) != digest)
                throw new IOException("Файл шаблона изменился во время установки.");
            File.Delete(temp);
        } catch {
            if (!File.Exists(input)) File.Move(temp, input);
            else Warn("Файл изменился. Сохранённая копия находится в " + temp);
            throw;
        }
        notes.Add("Прежний шаблон перемещён из " + input + Environment.NewLine + "Резервная копия прежнего шаблона: " + target);
    }

    static byte[] EmbeddedPayload() {
        using (var stream = typeof(WordSetup).Assembly.GetManifestResourceStream(PayloadName)) {
            if (stream == null) throw new IOException("В установщике отсутствует компонент Word.");
            using (var bytes = new MemoryStream()) { stream.CopyTo(bytes); return bytes.ToArray(); }
        }
    }

    static string PayloadHash(byte[] bytes) {
        using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
    }

    static string PayloadPath(string digest) {
        return Path.Combine(Data, "Assemblies", digest, PayloadName);
    }

    static void RequireOrdinaryPayloadDirectories(string dll) {
        string versionFolder = Path.GetDirectoryName(dll);
        foreach (string folder in new string[] { Data, Path.GetDirectoryName(versionFolder), versionFolder })
            if (Directory.Exists(folder) && IsReparse(folder))
                throw new IOException("Папка компонентов Word указывает на другой путь: " + folder);
    }

    static void VerifyPayload(string dll, string digest) {
        RequireOrdinaryPayloadDirectories(dll);
        if (!File.Exists(dll) || IsReparse(dll) || Hash(dll) != digest || AssemblyName.GetAssemblyName(dll).Name != "NikaS.WordLinks")
            throw new IOException("Установленный компонент отсутствует или изменён. Проверь " + dll);
    }

    static bool HasRegisteredPath(string dll) {
        using (var key = User.OpenSubKey(ComKey + @"\InprocServer32")) {
            return key != null && String.Equals(new Uri(dll).AbsoluteUri, key.GetValue("CodeBase") as string,
                StringComparison.OrdinalIgnoreCase);
        }
    }

    static void RequireKnownRemovalPath(string currentDigest) {
        using (var key = User.OpenSubKey(ComKey + @"\InprocServer32")) {
            if (key == null) return;
            string codebase = key.GetValue("CodeBase") as string;
            if (String.Equals(new Uri(PayloadPath(currentDigest)).AbsoluteUri, codebase, StringComparison.OrdinalIgnoreCase))
                return;
            foreach (string released in ReleasedPayloadHashes)
                if (String.Equals(new Uri(PayloadPath(released)).AbsoluteUri, codebase, StringComparison.OrdinalIgnoreCase))
                    return;
        }
        throw new Exception("Зарегистрирована другая версия. Открой установщик этой версии для удаления.");
    }

    static void PlacePayload(byte[] bytes, string dll, string digest, out bool created) {
        created = false;
        RequireOrdinaryPayloadDirectories(dll);
        string folder = Path.GetDirectoryName(dll);
        Directory.CreateDirectory(folder);
        if (!File.Exists(dll)) {
            string temp = Path.Combine(folder, ".copy-" + Guid.NewGuid().ToString("N"));
            try {
                File.WriteAllBytes(temp, bytes);
                if (Hash(temp) != digest) throw new IOException("Не удалось проверить копию компонента Word.");
                File.Move(temp, dll);
                created = true;
            } finally { if (File.Exists(temp)) File.Delete(temp); }
        }
        VerifyPayload(dll, digest);
    }

    static void RemovePayload(string dll, string digest) {
        RequireOrdinaryPayloadDirectories(dll);
        if (!File.Exists(dll)) return;
        VerifyPayload(dll, digest);
        File.Delete(dll);
    }

    static void RemoveEmptyPayloadDirectory(string dll) {
        RequireOrdinaryPayloadDirectories(dll);
        string folder = Path.GetDirectoryName(dll);
        if (Directory.Exists(folder) && Directory.GetFileSystemEntries(folder).Length == 0) Directory.Delete(folder);
    }

    static void CleanupPayload(string dll, string digest) {
        try {
            if (HasRegisteredPath(dll)) {
                Warn("Компонент оставлен на диске, поскольку на него ещё указывает регистрация Word: " + dll);
                return;
            }
            RemovePayload(dll, digest);
            RemoveEmptyPayloadDirectory(dll);
        } catch (Exception e) {
            Warn("Не удалось убрать оставшиеся файлы Word: " + dll + ". " + e.Message);
        }
    }

    static string Configure(bool remove, string startup) {
        byte[] bytes = EmbeddedPayload();
        string digest = PayloadHash(bytes);
        string dll = PayloadPath(digest);
        Begin("Проверка предыдущей регистрации");
        var before = new Dictionary<string, Tree>();
        foreach (var name in Keys) before[name] = Snapshot(name);
        if (remove) RequireKnownRemovalPath(digest);
        var touched = new List<string>();
        bool created = false;
        try {
            if (remove) {
                Begin("Удаление регистрации Word");
                foreach (string name in new string[]{AddinKey, ProgKey, ComKey}) {
                    if (before[name] == null) continue;
                    touched.Add(name);
                    DeleteOwned(name);
                }
            } else {
                Begin("Проверка файла надстройки");
                PlacePayload(bytes, dll, digest, out created);
                Begin("Регистрация компонента для Word");
                touched.Add(ComKey); touched.Add(ProgKey);
                RegisterClass(dll);
                Begin("Проверка компонента и команды вставки");
                CheckClassInWorker();
                Record("Компонент надстройки и обработчик кнопки проверены.");
                Begin("Добавление кнопки в Word");
                touched.Add(AddinKey);
                using (var key = Owned(AddinKey)) {
                    key.SetValue("FriendlyName", "NikaS — Ссылки 1С для Word");
                    key.SetValue("Description", "Вставляет внешнюю ссылку 1С в текущий документ Word по кнопке.");
                    var load = key.GetValue("LoadBehavior");
                    if (load == null) key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    else if (!3.Equals(load)) Warn("Сохранено состояние загрузки надстройки (LoadBehavior: " + load + "). Если кнопка отсутствует, проверь список надстроек COM в параметрах Word.");
                }
                Record("Создана или подтверждена регистрация для Word в профиле текущего пользователя.");
                Begin("Сохранение прежнего шаблона");
                RequireClosed("WINWORD");
                ArchiveTemplate(startup, Path.Combine(Data, "Backup"));
            }
        } catch {
            if (touched.Count > 0) Record("После ошибки установщик восстанавливает прежние записи регистрации.");
            touched.Reverse();
            foreach (string name in touched) {
                try {
                    DeleteOwned(name);
                    if (before[name] != null) using (var k = User.CreateSubKey(name)) before[name].Write(k);
                } catch (Exception e) { Warn("Не удалось восстановить запись: " + name + ". " + e.Message); }
            }
            if (created) CleanupPayload(dll, digest);
            throw;
        }
        if (remove) {
            CleanupPayload(dll, digest);
            foreach (string released in ReleasedPayloadHashes)
                if (released != digest) CleanupPayload(PayloadPath(released), released);
        }
        return remove ? "Кнопка 1С удалена из Word. Резервные копии шаблонов доступны в " + Path.Combine(Data, "Backup")
            : "Надстройка зарегистрирована. Открой Word, создай пустой документ и нажми «Главная» → «1С» → «Вставить ссылку 1С».";
    }
}
