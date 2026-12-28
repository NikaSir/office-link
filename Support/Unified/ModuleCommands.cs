using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Security.Principal;
using System.Globalization;
using System.Threading.Tasks;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;
using NikaS.OfficeLinkText;

namespace OfficeTools.Unified
{
    // Candidate allowlist derived from the accepted Office Tools distribution.
    // A changed package must be reviewed before its hashes are added; never trust a
    // user-editable checksum file or a key supplied by the package itself.
    internal static class ModuleCommands
    {
        internal const string UnifiedRibbon = AddinSettings.UnifiedRibbon;
        internal const string UnifiedOwner = AddinSettings.UnifiedOwner;
        private const string Ticker = "Office Mail Ticker";
        private const string Agenda = "Office Agenda";
        internal const string TickerExe = "922ad3a5a10f34b2c29c3408672fdddbb30921e2e104e4dbb504569ab7a7e652";
        internal const string TickerConfig = "ce32e00b8702583f5b9254aa0589af6327b2b0ad78a1c96530c5cbb59ebcd25d";
        internal const string TickerAddin = "9f64612d7c7fbca1ec73808471d3c738631b718640a7f2494116478f1138d248";
        internal const string TickerIntegrity = "c2d5d0743f41234ff9581549f22f0b1335c9966b05b6b2ea62e83624a65c2d92";
        internal const string AgendaExe = "54763d4bb4b3bd31bd97d3c2b767a21c043821c60754947440c60f907cd0f079";

        internal static bool TreeEnabled()
        {
            try
            {
                using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                    return TreeEnabled(user,AddinSettings.RibbonSettings().Tree) && !LegacyTreeExists();
            }
            catch (Exception) { return false; }
        }

        internal static bool TreeEnabled(RegistryKey root,bool preference)
        {
            using (var key = root.OpenSubKey(UnifiedRibbon))
                return key != null && Equals(key.GetValue("OfficeToolsAddinOwner"), UnifiedOwner) &&
                    Equals(key.GetValue("LoadBehavior"), 3) && preference;
        }

        private static bool LegacyTreeExists(){
        foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine})
        foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
        using(var root=RegistryKey.OpenBaseKey(hive,view))
        foreach(var path in new[]{@"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin",
            @"Software\Classes\CLSID\{18BB805B-78F9-46FB-81B9-B52BF73BDA16}",@"Software\Classes\CLSID\{7A3AB40E-9844-4D0A-AB88-EEC48ECB3685}",
            @"Software\Classes\NikaS.OutlookMailTicker.Addin",@"Software\Classes\NikaS.OutlookMailTicker.TreePane",@"Software\NikaS\OutlookMailTicker\OutlookAddin"})
            using(var key=root.OpenSubKey(path))if(key!=null)return true;
            return false;
        }

        internal static bool IsMapiId(string value)
        {
            if (String.IsNullOrEmpty(value) || value.Length > 4096 || value.Length % 2 != 0) return false;
            foreach (char c in value)
                if (!(c >= '0' && c <= '9') && !(c >= 'a' && c <= 'f') && !(c >= 'A' && c <= 'F')) return false;
            return true;
        }

        private static bool IsClass(string value, string prefix)
        {
            return value != null && value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                (value.Length == prefix.Length || value[prefix.Length] == '.');
        }

        internal static bool IsConversationItem(int kind, string messageClass)
        {
            return kind == 43 ? IsClass(messageClass, "IPM.Note") :
                (kind == 26 || kind == 181 || (kind >= 53 && kind <= 57)) &&
                (IsClass(messageClass, "IPM.Appointment") || IsClass(messageClass, "IPM.Schedule.Meeting"));
        }

        internal static string ConversationArguments(string entry, string store)
        {
            if (!IsMapiId(entry) || !IsMapiId(store)) throw new InputError("Выберите сохранённое письмо или встречу Outlook.");
            return "--outlook-conversation " + entry + " " + store;
        }

        internal static void OpenTree(string entry, string store)
        {
            if (!TreeEnabled())
                throw new InputError("Дерево переписки отключено или обнаружена конфликтующая регистрация. Проверьте настройки Office Tools и расширения.");
            VerifyTreePackage();
            SendManagedCommand(ManagedConversation(entry,store));
        }

        internal static string TickerPath() { return Path.Combine(ModuleDirectory(Ticker), "OfficeMailTicker.exe"); }
        internal static string[][] TickerFiles()
        {
            return new[] {
                new[] {"OfficeMailTicker.exe", TickerExe},
                new[] {"OfficeMailTicker.exe.config", TickerConfig},
                new[] {"OfficeMailTicker.Addin.dll", TickerAddin},
                new[] {"OfficeMailTicker.integrity", TickerIntegrity}
            };
        }

        internal static void VerifyTreePackage()
        {
            VerifyTreePackageAt(ModuleDirectory(Ticker));
        }

        // The release gate calls the same verifier on the actual staged distribution.
        internal static void VerifyTreePackageAt(string directory)
        {
            var streams=new List<FileStream>();
            try{foreach(var file in TickerFiles())streams.Add(OpenVerified(Path.Combine(directory,file[0]),file[1]));}
            finally{foreach(var stream in streams)stream.Dispose();}
        }

        internal static void VerifyAgendaPackageAt(string directory)
        {
            using(var stream=OpenVerified(Path.Combine(directory,"OfficeAgenda.exe"),AgendaExe)) { }
        }

        internal static void OpenAgenda()
        {
            VerifyAgendaPackageAt(ModuleDirectory(Agenda));
            SendManagedCommand("agenda");
        }

        internal static string ManagedConversation(string entry,string store)
        {
            ConversationArguments(entry,store); // strict MAPI validation
            return "tree\n"+entry+"\n"+store;
        }

        // All user-facing Agenda/Ticker launches belong to Launcher. No fallback
        // Process.Start here; the separate headless worker is still Add-in-owned.
        internal static void SendManagedCommand(string command)
        {
            string name;
            using(var user=WindowsIdentity.GetCurrent())
            using(var current=Process.GetCurrentProcess())
                name="OfficeTools.Launcher.Commands.v1."+user.User.Value+"."+current.SessionId.ToString(CultureInfo.InvariantCulture);
            try
            {
                using(var pipe=new NamedPipeClientStream(".",name,PipeDirection.InOut,PipeOptions.Asynchronous,TokenImpersonationLevel.Identification))
                {
                    var clock=Stopwatch.StartNew();
                    pipe.Connect(1500);
                    byte[] data=Encoding.ASCII.GetBytes(command);
                    if(data.Length==0||data.Length>8200)throw new IOException("Invalid managed request");
                    byte[] packet=new byte[data.Length+4];
                    Buffer.BlockCopy(BitConverter.GetBytes(data.Length),0,packet,0,4);
                    Buffer.BlockCopy(data,0,packet,4,data.Length);
                    Task write=pipe.WriteAsync(packet,0,packet.Length);
                    if(!write.Wait(Math.Max(1,2500-(int)clock.ElapsedMilliseconds)))throw new TimeoutException();
                    var result=new byte[1];
                    Task<int> read=pipe.ReadAsync(result,0,1);
                    if(!read.Wait(Math.Max(1,2500-(int)clock.ElapsedMilliseconds))||read.Result!=1||result[0]!=1)throw new IOException("Launcher did not accept the request");
                }
            }
            catch(Exception ex)
            {
                if(!(ex is IOException)&&!(ex is TimeoutException)&&!(ex is UnauthorizedAccessException)&&!(ex is AggregateException))throw;
                throw new InputError("Не удалось передать команду. Запустите совместимый Office Launcher и повторите.");
            }
        }

#if OFFICE_TOOLS_SETTINGS
        internal static void VerifySettingsAt(string directory)
        {
            using(var exe=OpenVerified(Path.Combine(directory,SettingsLayout.Executable),SettingsCandidatePin.Executable))
            using(var config=OpenVerified(Path.Combine(directory,SettingsLayout.Configuration),SettingsCandidatePin.Configuration)) { }
        }
        internal static void OpenSettings()
        {
            string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (String.IsNullOrEmpty(documents)) throw new InputError("Системная папка «Документы» недоступна.");
            Start(SettingsLayout.DirectoryFor(documents),SettingsLayout.Executable,"",new[]{
                new[]{SettingsLayout.Executable,SettingsCandidatePin.Executable},
                new[]{SettingsLayout.Configuration,SettingsCandidatePin.Configuration}
            });
        }
#endif

        private static string ModuleDirectory(string module)
        {
            string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (String.IsNullOrEmpty(documents)) throw new InputError("Системная папка «Документы» недоступна.");
            return Path.Combine(documents, "Office Tools", "Apps", module);
        }

        private static void Start(string directory, string executable, string args, string[][] files)
        {
            var held = new List<FileStream>();
            Process process = null;
            bool handedOff = false;
            try
            {
                foreach (string[] file in files)
                    held.Add(OpenVerified(Path.Combine(directory, file[0]), file[1]));
                process = Process.Start(new ProcessStartInfo(Path.Combine(directory, executable), args)
                {
                    WorkingDirectory = directory,
                    UseShellExecute = false
                });
                if (process == null) throw new IOException("Не удалось запустить приложение.");
                // As in the original Ticker add-in, hold the verified files while the
                // started child can load them. Do not retain Office COM objects here.
                process.Exited += delegate(object sender, EventArgs e)
                {
                    foreach (FileStream stream in held) stream.Dispose();
                    ((Process)sender).Dispose();
                };
                process.EnableRaisingEvents = true;
                handedOff = true;
            }
            finally
            {
                if (!handedOff)
                {
                    if (process != null) process.Dispose();
                    foreach (FileStream stream in held) stream.Dispose();
                }
            }
        }

        private static string Hex(byte[] value)
        {
            return BitConverter.ToString(value).Replace("-", "").ToLowerInvariant();
        }

        internal static FileStream OpenVerified(string path, string expected)
        {
            try { return OpenVerifiedCore(path, expected); }
            catch (InputError error) { throw new InputError(Path.GetFileName(path) + ": " + error.Message); }
            catch (IOException error) { throw new InputError(Path.GetFileName(path) + ": " + error.Message); }
            catch (UnauthorizedAccessException error) { throw new InputError(Path.GetFileName(path) + ": " + error.Message); }
        }

        private static FileStream OpenVerifiedCore(string path, string expected)
        {
            string full = Path.GetFullPath(path);
            if (!String.Equals(full, path, StringComparison.OrdinalIgnoreCase) || full.Length < 4 ||
                full[1] != ':' || full[2] != '\\' || full.IndexOf(':', 2) >= 0 ||
                new DriveInfo(Path.GetPathRoot(full)).DriveType != DriveType.Fixed)
                throw new InputError("Комплект должен находиться на локальном диске в штатной папке Office Tools.");
            for (int i = full.IndexOf('\\', 3); i >= 0; i = full.IndexOf('\\', i + 1))
                CheckAttributes(full.Substring(0, i));
            CheckAttributes(full);
            var file = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.Read);
            try
            {
                var target = new StringBuilder(32768);
                uint length = GetFinalPathNameByHandle(file.SafeFileHandle, target, (uint)target.Capacity, 0);
                if (length == 0 || length >= target.Capacity ||
                    !String.Equals(target.ToString(), @"\\?\" + full, StringComparison.OrdinalIgnoreCase))
                    throw new InputError("Не удалось подтвердить путь к модулю Office Tools.");
                using (var sha = SHA256.Create())
                    if (!String.Equals(expected, Hex(sha.ComputeHash(file)), StringComparison.Ordinal))
                        throw new InputError("Версия или целостность модуля не подтверждена. Используйте согласованный комплект Office Tools.");
                file.Position = 0;
                return file;
            }
            catch { file.Dispose(); throw; }
        }

        private static void CheckAttributes(string path)
        {
            if ((File.GetAttributes(path) & (FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0)
                throw new InputError("Модуль Office Tools нельзя запускать через перенаправленную папку.");
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint size, uint flags);

        internal static void Check()
        {
            using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                string keyname = @"Software\OfficeTools\Tests\" + Guid.NewGuid().ToString("N");
                try
                {
                    using (var root = user.CreateSubKey(keyname))
                    {
                        if (TreeEnabled(root,true)) throw new Exception("Unified tree must be disabled initially");
                        using (var ribbon = root.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook"))
                        {
                            ribbon.SetValue("OfficeToolsAddinOwner", "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}");
                            ribbon.SetValue("LoadBehavior", 3);
                            ribbon.SetValue("TreeExperimentEnabled", 0);
                            if(TreeEnabled(root,false))throw new Exception("Disabled preference must block tree");
                            if (!TreeEnabled(root,true)) throw new Exception("Unified tree must accept explicit owned registration");
                            ribbon.SetValue("LoadBehavior", 0);
                            if (TreeEnabled(root,true)) throw new Exception("Disabled unified registration must refuse tree");
                            ribbon.SetValue("LoadBehavior", 3);
                            ribbon.SetValue("OfficeToolsAddinOwner", "foreign");
                            if (TreeEnabled(root,true)) throw new Exception("Foreign registration must refuse tree");
                        }
                    }
                }
                finally { user.DeleteSubKeyTree(keyname, false); }
            }
            if (!IsConversationItem(43, "IPM.Note") || !IsConversationItem(26, "IPM.Appointment") ||
                !IsConversationItem(53, "IPM.Schedule.Meeting.Request") || IsConversationItem(43, "IPM.Notebook") ||
                IsConversationItem(48, "IPM.Note") || IsConversationItem(26, "IPM.AppointmentFake"))
                throw new Exception("Conversation class validation");
            if (ManagedConversation("AA01", "abFF") != "tree\nAA01\nabFF" || ConversationArguments("AA01", "abFF") != "--outlook-conversation AA01 abFF")
                throw new Exception("Conversation args");
            foreach (string invalid in new[] { null, "", "A", "A ", "AA --demo", new string('A', 4098) })
                if (IsMapiId(invalid)) throw new Exception("Invalid MAPI id accepted");
            string path = Path.Combine(Path.GetTempPath(), "OfficeToolsVerify-" + Guid.NewGuid().ToString("N"));
            try
            {
                byte[] sample = Encoding.ASCII.GetBytes("candidate");
                File.WriteAllBytes(path, sample);
                string digest;
                using (var sha = SHA256.Create()) digest = Hex(sha.ComputeHash(sample));
                using (var stream = OpenVerified(path, digest))
                    if (stream.ReadByte() != sample[0]) throw new Exception("Verified stream position");
                bool rejected = false;
                try { using (OpenVerified(path, new string('0', 64))) {} }
                catch (InputError error) { rejected = error.Message.Contains(Path.GetFileName(path)); }
                if (!rejected) throw new Exception("Untrusted package accepted");
            }
            finally { File.Delete(path); }
        }
    }
}
