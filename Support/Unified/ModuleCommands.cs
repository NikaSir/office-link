using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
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
        internal const string TickerExe = "13e564c6853f542ebddb7ad514e0d91ac28ad7dc9e28822694dc33f4dd4ea4f2";
        internal const string TickerConfig = "ce32e00b8702583f5b9254aa0589af6327b2b0ad78a1c96530c5cbb59ebcd25d";
        internal const string TickerAddin = "411b5af8d77bddab217f01f8f4ddf4ee49b3b177725a5a5ede4d542ac74eb876";
        internal const string TickerIntegrity = "5884ec1d14aaf678f6a41432a6fb9d522af295d8ee0287afe7db4f163b7a2c08";
        internal const string AgendaExe = "6ef21e9f0dff0fd7319cc5519f7f3761e9c52e2dde32a567203e71cc3f01df29";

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
            string args = ConversationArguments(entry, store);
            string directory = ModuleDirectory(Ticker);
            Start(directory, "OfficeMailTicker.exe", args, TickerFiles());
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
            string directory = ModuleDirectory(Agenda);
            string root = Directory.GetParent(directory).Parent.FullName;
            var info = AgendaStartInfo(directory, root, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "dotnet"));
            Start(directory, "OfficeAgenda.exe", "", new[] {
                new[] {"OfficeAgenda.exe", AgendaExe}
            }, info);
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

        // Same contract as Launcher RuntimeLocator: prefer the newest complete local
        // .NET Desktop 10 x64 (10.0.15+), then the system root. Child environment only.
        internal static ProcessStartInfo AgendaStartInfo(string directory, string root, string systemRoot)
        {
            string local = Path.Combine(root, "Runtime", "dotnet");
            string chosen = null;
            Version newest = null;
            try
            {
                if (Directory.Exists(local))
                    foreach (string candidate in Directory.GetDirectories(local))
                    {
                        if ((File.GetAttributes(candidate) & FileAttributes.ReparsePoint) != 0) continue;
                        Version version = InspectAgendaRuntime(candidate);
                        if (version != null && String.Equals(Path.GetFileName(candidate), version + "-x64", StringComparison.OrdinalIgnoreCase) &&
                            (newest == null || version > newest))
                        { chosen = candidate; newest = version; }
                    }
            }
            catch (IOException) {}
            catch (UnauthorizedAccessException) {}
            if (chosen == null && !String.IsNullOrEmpty(systemRoot) && InspectAgendaRuntime(systemRoot) != null)
                chosen = systemRoot;
            if (chosen == null) throw new InputError("Требуется .NET Desktop Runtime 10 x64 (10.0.15+). Проверьте раздел Runtime в Office Launcher.");
            var info = new ProcessStartInfo(Path.Combine(directory, "OfficeAgenda.exe")) { WorkingDirectory=directory, UseShellExecute=false };
            var keys = new List<string>();
            foreach (string key in info.EnvironmentVariables.Keys)
                if (key.StartsWith("DOTNET_ROOT", StringComparison.OrdinalIgnoreCase)) keys.Add(key);
            foreach (string key in keys) info.EnvironmentVariables.Remove(key);
            info.EnvironmentVariables["DOTNET_ROOT"] = chosen;
            return info;
        }

        private static Version InspectAgendaRuntime(string root)
        {
            try
            {
                if (!X64RuntimeImage(Path.Combine(root,"dotnet.exe"))) return null;
                string desktop = Path.Combine(root,"shared","Microsoft.WindowsDesktop.App");
                if (!Directory.Exists(desktop)) return null;
                Version newest = null;
                foreach (string path in Directory.GetDirectories(desktop))
                {
                    Version version;
                    if (!Version.TryParse(Path.GetFileName(path), out version) || version.Major != 10 ||
                        version.Minor != 0 || version < new Version(10,0,15) || version.Revision != -1) continue;
                    if (File.Exists(Path.Combine(path,"System.Windows.Forms.dll")) &&
                        X64RuntimeImage(Path.Combine(root,"shared","Microsoft.NETCore.App",version.ToString(),"coreclr.dll")) &&
                        X64RuntimeImage(Path.Combine(root,"host","fxr",version.ToString(),"hostfxr.dll")) &&
                        (newest == null || version > newest)) newest=version;
                }
                return newest;
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
        }

        private static bool X64RuntimeImage(string path)
        {
            try
            {
                using (var stream=File.OpenRead(path))
                using (var reader=new BinaryReader(stream))
                {
                    if (stream.Length<64 || reader.ReadUInt16()!=0x5a4d) return false;
                    stream.Position=60; int offset=reader.ReadInt32();
                    if (offset<0 || offset>stream.Length-6) return false;
                    stream.Position=offset;
                    return reader.ReadUInt32()==0x4550 && reader.ReadUInt16()==0x8664;
                }
            }
            catch (IOException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }

        private static void Start(string directory, string executable, string args, string[][] files, ProcessStartInfo prepared = null)
        {
            var held = new List<FileStream>();
            Process process = null;
            bool handedOff = false;
            try
            {
                foreach (string[] file in files)
                    held.Add(OpenVerified(Path.Combine(directory, file[0]), file[1]));
                process = Process.Start(prepared ?? new ProcessStartInfo(Path.Combine(directory, executable), args)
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
            if (ConversationArguments("AA01", "abFF") != "--outlook-conversation AA01 abFF")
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
