using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32;

[assembly: AssemblyTitle("Office Link для Outlook — установка")]
[assembly: AssemblyProduct("Office Link")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.2.0")]

internal static class Setup
{
    const string Id = "{72C76ACA-46D4-48D3-B894-896BA7C21B77}";
    const string Prog = "NikaS.OfficeLinks";
    const string Cls = "NikaS.OfficeLinks.Connect";
    const string DllName = "NikaS.OfficeLinks.dll";
    const string ReceiptName = "installed.sha256";
    const string Mark = "NikaSOfficeLinksOwner";
    const string ComKey = @"Software\Classes\CLSID\" + Id;
    const string ProgKey = @"Software\Classes\" + Prog;
    const string AddinKey = @"Software\Microsoft\Office\Outlook\Addins\" + Prog;
    const string HashPattern = "[0-9A-F]{64}";
    static readonly string[] Keys = { ComKey, ProgKey, AddinKey };
    static readonly Regex BuildHash = new Regex(@"\A" + HashPattern + @"\z");
    static readonly Regex BuildDirectory = new Regex(@"\A" + HashPattern + @"(?:-[0-9A-F]{32})?\z");
    static readonly string Data = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NikaS", "OfficeLinks", "Outlook");
    static readonly RegistryKey User = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64);

    [STAThread]
    static int Main(string[] args)
    {
        try {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length == 2 && args[0] == "/verify-component") { VerifyRegisteredComponent(args[1]); return 0; }
            if (args.Length != 1 || (args[0] != "install" && args[0] != "remove"))
                throw new Exception("Запустите нужный CMD из распакованной папки комплекта.");
            bool remove = args[0] == "remove";
            string mutexName;
            using (var identity = WindowsIdentity.GetCurrent()) {
                mutexName = @"Local\NikaS.OfficeLinks.Setup." + identity.User.Value;
            }
            using (var gate = new Mutex(false, mutexName)) {
                bool acquired;
                try { acquired = gate.WaitOne(0); } catch (AbandonedMutexException) { acquired = true; }
                if (!acquired) throw new Exception("Другой установщик NikaS уже работает.");
                try { return Outlook(remove) ? 3 : 0; }
                finally { gate.ReleaseMutex(); }
            }
        } catch (Exception ex) {
            Console.Error.WriteLine("Установщик остановлен. " + ex.GetBaseException().Message);
            return 1;
        }
    }

    static string Hash(string path) {
        using (var stream = File.OpenRead(path)) return Hash(stream);
    }
    static string Hash(Stream stream) {
        using (var sha256 = SHA256.Create())
            return BitConverter.ToString(sha256.ComputeHash(stream)).Replace("-", "");
    }
    static void RequireClosed(string name) {
        int session = Process.GetCurrentProcess().SessionId;
        foreach (var process in Process.GetProcessesByName(name)) using (process) {
            if (process.SessionId == session)
                throw new Exception("Сохрани открытые документы или черновики, закрой " + name + " и снова запусти этот файл.");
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

    static bool HasRegisteredPath(string dll) {
        using (var key = User.OpenSubKey(ComKey + @"\InprocServer32"))
            return key != null && String.Equals(new Uri(dll).AbsoluteUri, key.GetValue("CodeBase") as string,
                StringComparison.OrdinalIgnoreCase);
    }

    static void VerifyRegisteredComponent(string dll) {
        string directory = Path.GetDirectoryName(Path.GetFullPath(dll));
        if (!String.Equals(Path.GetDirectoryName(directory), Data, StringComparison.OrdinalIgnoreCase) ||
            !BuildDirectory.IsMatch(Path.GetFileName(directory)) || !String.Equals(Path.GetFileName(dll), DllName, StringComparison.OrdinalIgnoreCase))
            throw new IOException("Недопустимый путь компонента Outlook.");
        string hash;
        using (var payload = Assembly.GetExecutingAssembly().GetManifestResourceStream(DllName)) hash = Hash(payload);
        if (!HasDataDirectory()) throw new IOException("Папка Outlook отсутствует.");
        VerifyFiles(directory, hash);
        if (!HasRegisteredPath(dll)) throw new IOException("COM указывает на другую сборку Outlook.");
        CheckClass(dll);
    }

    static void CheckClassInWorker(string dll) {
        var start = new ProcessStartInfo(Assembly.GetExecutingAssembly().Location, "/verify-component \"" + dll + "\"") {
            UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8, CreateNoWindow = true
        };
        using (var worker = Process.Start(start)) {
            var stdout = worker.StandardOutput.ReadToEndAsync();
            var stderr = worker.StandardError.ReadToEndAsync();
            if (!worker.WaitForExit(30000)) {
                try { worker.Kill(); worker.WaitForExit(5000); } catch (InvalidOperationException) { }
                throw new TimeoutException("Проверка надстройки Outlook не завершилась за 30 секунд.");
            }
            stdout.GetAwaiter().GetResult();
            if (worker.ExitCode != 0) throw new IOException("Проверка надстройки Outlook завершилась с ошибкой. " + stderr.Result.Trim());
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
                    new Guid("000C0396-0000-0000-C000-000000000046") }) {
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
            asm.GetType("NikaS.OfficeLinks.Checks", true).GetMethod("Run", BindingFlags.Public|BindingFlags.Static).Invoke(null, null);
        } finally {
            if (dispatchPtr != IntPtr.Zero) Marshal.Release(dispatchPtr);
            Marshal.Release(p);
        }
    }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    delegate int NamesDelegate(IntPtr self, ref Guid iid,
        [MarshalAs(UnmanagedType.LPArray, ArraySubType=UnmanagedType.LPWStr, SizeParamIndex=3)] string[] names,
        uint count, uint locale, [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex=3)] int[] ids);

    static string EnsureBuild(out bool created) {
        created = false;
        using (var payload = Assembly.GetExecutingAssembly().GetManifestResourceStream(DllName)) {
            if (payload == null) throw new IOException("В установщике отсутствует надстройка Outlook.");
            string hash = Hash(payload);
            string folder = Path.Combine(Data, hash);
            string dll = Path.Combine(folder, DllName);
            if (!HasDataDirectory()) Directory.CreateDirectory(Data);
            if (EntryExists(folder)) {
                string existing = FindVerifiedBuild(hash);
                if (existing != null) return Path.Combine(existing, DllName);
                // Preserve damaged cache entries and install the verified copy beside them.
                folder += "-" + Guid.NewGuid().ToString("N").ToUpperInvariant();
                dll = Path.Combine(folder, DllName);
            }

            string staging = Path.Combine(Data, ".build-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(staging);
            try {
                payload.Position = 0;
                using (var target = new FileStream(Path.Combine(staging, DllName), FileMode.CreateNew, FileAccess.Write)) {
                    payload.CopyTo(target);
                }
                File.WriteAllText(Path.Combine(staging, ReceiptName), hash);
                VerifyFiles(staging, hash);
                Directory.Move(staging, folder);
                created = true;
            } finally {
                if (Directory.Exists(staging)) {
                    try {
                        File.Delete(Path.Combine(staging, DllName));
                        File.Delete(Path.Combine(staging, ReceiptName));
                        Directory.Delete(staging);
                    } catch (Exception ex) { WarnRemaining(staging, ex); }
                }
            }
            return dll;
        }
    }

    static string FindVerifiedBuild(string hash) {
        foreach (string directory in Directory.GetDirectories(Data, hash + "*")) {
            if (!BuildDirectory.IsMatch(Path.GetFileName(directory))) continue;
            try {
                VerifyFiles(directory, hash);
                return directory;
            } catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            catch (BadImageFormatException) { }
        }
        return null;
    }
    static bool HasDataDirectory() {
        var directory = new DirectoryInfo(Data);
        foreach (var path in new[] { directory.Parent.Parent.FullName, directory.Parent.FullName, directory.FullName }) {
            if (!EntryExists(path)) return false;
            RequireLocalEntry(path);
            if (!Directory.Exists(path)) throw new IOException("Ожидалась папка надстройки Outlook — " + path);
        }
        return true;
    }
    static bool EntryExists(string path) {
        try { File.GetAttributes(path); return true; }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }
    }
    static void RequireLocalEntry(string path) {
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
            throw new IOException("Ссылки на другие файлы или папки пропущены.");
    }
    static string ReadReceipt(string directory) {
        RequireLocalEntry(directory);
        string receipt = Path.Combine(directory, ReceiptName);
        RequireLocalEntry(receipt);
        // Both earlier source-hash folder names and new DLL-hash folder names store the DLL hash here.
        if (new FileInfo(receipt).Length != 64) throw new IOException("Некорректный файл контрольной суммы.");
        string hash = File.ReadAllText(receipt);
        if (!BuildHash.IsMatch(hash)) throw new IOException("Некорректная контрольная сумма.");
        return hash;
    }
    static void VerifyDll(string dll, string hash) {
        RequireLocalEntry(dll);
        if (!String.Equals(hash, Hash(dll), StringComparison.Ordinal) ||
            !String.Equals(AssemblyName.GetAssemblyName(dll).Name, Prog, StringComparison.Ordinal))
            throw new IOException("Установленная копия надстройки отличается от ожидаемой.");
    }
    static void VerifyFiles(string directory, string expectedHash) {
        string hash = ReadReceipt(directory);
        if (!String.Equals(expectedHash, hash, StringComparison.Ordinal))
            throw new IOException("Контрольная сумма установленной копии отличается. Папка — " + directory);
        VerifyDll(Path.Combine(directory, DllName), hash);
    }
    static void CleanBuild(string directory) {
        string hash = ReadReceipt(directory);
        string dll = Path.Combine(directory, DllName);
        if (EntryExists(dll)) {
            VerifyDll(dll, hash);
            File.Delete(dll);
        }
        File.Delete(Path.Combine(directory, ReceiptName));
        if (Directory.GetFileSystemEntries(directory).Length == 0) Directory.Delete(directory);
        else throw new IOException("Посторонние файлы сохранены.");
    }
    static void WarnRemaining(string directory, Exception error) {
        Console.WriteLine("Внимание. В папке могут оставаться файлы — " + directory + ". " + error.Message);
    }
    static bool CleanOldBuilds(string keep) {
        bool warning = false;
        try {
            if (!HasDataDirectory()) return false;
            foreach (string directory in Directory.GetDirectories(Data)) {
                if (!BuildDirectory.IsMatch(Path.GetFileName(directory)) ||
                    String.Equals(directory, keep, StringComparison.OrdinalIgnoreCase)) continue;
                try { CleanBuild(directory); }
                catch (Exception ex) { WarnRemaining(directory, ex); warning = true; }
            }
            if (keep == null) {
                if (Directory.GetFileSystemEntries(Data).Length == 0) Directory.Delete(Data);
                else {
                    Console.WriteLine("Внимание. В папке Outlook остались файлы или папки — " + Data + ".");
                    warning = true;
                }
            }
        } catch (Exception ex) { WarnRemaining(Data, ex); warning = true; }
        return warning;
    }

    static bool Outlook(bool remove) {
        RequireClosed("OUTLOOK");
        if (!remove) RequireOffice64("Outlook", "OUTLOOK.EXE");
        var previous = new Dictionary<string, Tree>();
        foreach (var k in Keys) previous[k] = Snapshot(k);
        bool warning = false;
        bool created = false;
        string dll = null;
        var touched = new List<string>();
        try {
            if (remove) {
                foreach (var k in new string[]{AddinKey, ProgKey, ComKey}) {
                    if (previous[k] == null) continue;
                    touched.Add(k); DeleteOwned(k);
                }
            } else {
                dll = EnsureBuild(out created);
                RequireClosed("OUTLOOK");
                touched.Add(ComKey); touched.Add(ProgKey); RegisterClass(dll);
                CheckClassInWorker(dll);
                touched.Add(AddinKey);
                using (var k = Owned(AddinKey)) {
                    k.SetValue("FriendlyName", "NikaS — Ссылки 1С");
                    k.SetValue("Description", "Вставляет внешнюю ссылку 1С в текущее письмо по кнопке.");
                    var load = k.GetValue("LoadBehavior");
                    if (load == null) k.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    else if (!(load is int) || (int)load != 3) {
                        Console.WriteLine("Внимание. Сохранена прежняя настройка загрузки Outlook. Если кнопка «1С» не появится, проверьте состояние надстройки в Outlook.");
                        warning = true;
                    }
                }
            }
        } catch {
            touched.Reverse();
            foreach (var k in touched) {
                try {
                    DeleteOwned(k);
                    if (previous[k] != null) using (var dest=User.CreateSubKey(k)) previous[k].Write(dest);
                } catch (Exception e) { Console.Error.WriteLine("Не удалось восстановить запись " + k + ". " + e.Message); }
            }
            // COM can keep the DLL mapped until Setup exits. The next run can clean it up.
            if (created && dll != null) {
                try {
                    if (HasRegisteredPath(dll))
                        Console.Error.WriteLine("Новый файл сохранён, поскольку на него ещё указывает регистрация — " + dll);
                    else CleanBuild(Path.GetDirectoryName(dll));
                } catch (Exception ex) { WarnRemaining(Path.GetDirectoryName(dll), ex); }
            }
            throw;
        }
        string activeBuild = remove ? null : Path.GetDirectoryName(dll);
        if (remove) Console.WriteLine("Регистрация надстройки NikaS удалена.");
        else {
            Console.WriteLine("Надстройка зарегистрирована. Откройте классический Outlook и создайте новое письмо.");
            if (!BuildHash.IsMatch(Path.GetFileName(activeBuild))) {
                Console.WriteLine("Внимание. Для установки использована отдельная проверенная папка — " + activeBuild + ".");
                warning = true;
            }
        }
        if (CleanOldBuilds(activeBuild)) warning = true;
        return warning;
    }
}
