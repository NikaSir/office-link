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
        internal const string UnifiedRibbon = @"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook";
        internal const string UnifiedOwner = "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}";
        private const string Ticker = "Office Mail Ticker";
        private const string Agenda = "Office Agenda";
        internal const string TickerExe = "00107c0b97ec77c3dc0c47dac012c32b63293555b47dd66b35f7547be9fc4e88";
        internal const string TickerConfig = "ce32e00b8702583f5b9254aa0589af6327b2b0ad78a1c96530c5cbb59ebcd25d";
        internal const string TickerAddin = "58740bc47b630430530e7e01548d84f8913c3e02a43399ad96337fb0e9de677f";
        internal const string TickerIntegrity = "e2ff7308d942adef5390c672ce7657b7245dc9f13012b7a07b1864842a335d0e";
        internal const string AgendaExe = "6dcd40bf095e5f12f30841b6a9629b05d0e3689d847ce8c4d9596bd10aa02e8d";

        internal static bool TreeEnabled()
        {
            try
            {
                using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                    return TreeEnabled(user);
            }
            catch (Exception) { return false; }
        }

        internal static bool TreeEnabled(RegistryKey root)
        {
            using (var key = root.OpenSubKey(UnifiedRibbon))
                return key != null && Equals(key.GetValue("OfficeToolsAddinOwner"), UnifiedOwner) &&
                    Equals(key.GetValue("LoadBehavior"), 3) && Equals(key.GetValue("TreeExperimentEnabled"), 1);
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
                throw new InputError("Дерево переписки пока экспериментальное. Включите согласованный режим испытаний Mail Ticker.");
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
            var streams=new List<FileStream>();
            try{foreach(var file in TickerFiles())streams.Add(OpenVerified(Path.Combine(ModuleDirectory(Ticker),file[0]),file[1]));}
            finally{foreach(var stream in streams)stream.Dispose();}
        }

        internal static void OpenAgenda()
        {
            // Approved compact 0.1.1-beta004 host (CI 51076107241) resolves the shared local Desktop Runtime
            // relative to its own location. No shell, PATH, registry or global .NET changes.
            Start(ModuleDirectory(Agenda), "OfficeAgenda.exe", "", new[] {
                new[] {"OfficeAgenda.exe", AgendaExe}
            });
        }

#if OFFICE_TOOLS_SETTINGS
        internal static void OpenSettings()
        {
            string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (String.IsNullOrEmpty(documents)) throw new InputError("Системная папка «Документы» недоступна.");
            Start(Path.Combine(documents,"Office Tools","Extensions","Settings",SettingsCandidatePin.Executable+"-"+SettingsCandidatePin.Configuration),"OfficeToolsAddinSettings.exe","",new[]{
                new[]{"OfficeToolsAddinSettings.exe",SettingsCandidatePin.Executable},
                new[]{"OfficeToolsAddinSettings.exe.config",SettingsCandidatePin.Configuration}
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
                        if (TreeEnabled(root)) throw new Exception("Unified experiment must be disabled initially");
                        using (var ribbon = root.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook"))
                        {
                            ribbon.SetValue("OfficeToolsAddinOwner", "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}");
                            ribbon.SetValue("LoadBehavior", 3);
                            ribbon.SetValue("TreeExperimentEnabled", 1);
                            if (!TreeEnabled(root)) throw new Exception("Unified experiment must accept explicit owned registration");
                            ribbon.SetValue("LoadBehavior", 0);
                            if (TreeEnabled(root)) throw new Exception("Disabled unified registration must refuse experiment");
                            ribbon.SetValue("LoadBehavior", 3);
                            ribbon.SetValue("OfficeToolsAddinOwner", "foreign");
                            if (TreeEnabled(root)) throw new Exception("Foreign registration must refuse experiment");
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
                catch (InputError) { rejected = true; }
                if (!rejected) throw new Exception("Untrusted package accepted");
            }
            finally { File.Delete(path); }
        }
    }
}
