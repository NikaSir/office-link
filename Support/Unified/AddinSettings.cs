using System;
using System.IO;
using Microsoft.Win32;
using System.Text;
using System.Threading;
using System.Security.Principal;
using System.Collections.Generic;

namespace OfficeTools.Unified
{
    internal sealed class AddinSettings
    {
        internal bool Outlook1C = true, OutlookFiles = true, Word1C = true, WordFiles = true, Tree = true, Agenda = true;
        internal string Theme = "system";
        internal const string Version = "1";
        internal const string UnifiedRibbon = @"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook";
        internal const string UnifiedOwner = "{6C1AE129-55C6-46DA-95D2-41DC4AED5360}";
        internal static string DirectoryPath
        {
            get
            {
                string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                if (String.IsNullOrEmpty(documents)) throw new IOException("Системная папка «Документы» недоступна.");
                return Path.Combine(documents, "Office Tools", "Config", "Add-in");
            }
        }
        internal static string SettingsPath { get { return Path.Combine(DirectoryPath, "settings.v2.txt"); } }
        internal static string LegacySettingsPath { get { return Path.Combine(DirectoryPath, "settings.v1.txt"); } }
        internal static string Serialize(AddinSettings s)
        {
            return "version=1\noutlook1c=" + Flag(s.Outlook1C) + "\noutlookFiles=" + Flag(s.OutlookFiles) +
                "\nword1c=" + Flag(s.Word1C) + "\nwordFiles=" + Flag(s.WordFiles) + "\ntree=" + Flag(s.Tree) +
                "\nagenda=" + Flag(s.Agenda) + "\ntheme=" + s.Theme + "\n";
        }
        private static string Flag(bool value) { return value ? "1" : "0"; }
        private static bool ReadFlag(Dictionary<string,string> values, string key)
        {
            if (values[key] == "1") return true;
            if (values[key] == "0") return false;
            throw new InvalidDataException("Недопустимый параметр настроек.");
        }
        internal static AddinSettings Parse(string raw)
        {
            if (raw == null) return new AddinSettings();
            if (raw.Length > 4096) throw new InvalidDataException("Файл настроек слишком большой.");
            var values = new Dictionary<string,string>(StringComparer.Ordinal);
            foreach (string line in raw.Replace("\r\n","\n").TrimEnd('\n').Split('\n'))
            {
                int i = line.IndexOf('=');
                if (i <= 0 || values.ContainsKey(line.Substring(0,i))) throw new InvalidDataException("Некорректный файл настроек.");
                values.Add(line.Substring(0,i),line.Substring(i+1));
            }
            if (values.Count != 8 || values["version"] != Version) throw new InvalidDataException("Неизвестная версия настроек.");
            var theme = values["theme"];
            if (theme != "system" && theme != "light" && theme != "dark") throw new InvalidDataException("Неизвестное оформление.");
            return new AddinSettings { Outlook1C=ReadFlag(values,"outlook1c"), OutlookFiles=ReadFlag(values,"outlookFiles"),
                Word1C=ReadFlag(values,"word1c"), WordFiles=ReadFlag(values,"wordFiles"), Tree=ReadFlag(values,"tree"),
                Agenda=ReadFlag(values,"agenda"), Theme=theme };
        }
        internal static string ReadRaw(string path)
        {
            try
            {
                using (var stream = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete))
                {
                    if(stream.Length>4096)throw new InvalidDataException("Файл настроек слишком большой.");
                    using(var reader=new StreamReader(stream,new UTF8Encoding(false,true))) return reader.ReadToEnd();
                }
            }
            catch(FileNotFoundException){return null;}
            catch(DirectoryNotFoundException){return null;}
        }
        internal static AddinSettings FromLegacy(string raw)
        {
            // Validate and preserve every other legacy preference. The experiment
            // was opt-in; its old disabled default is not a standard user choice.
            var result=Parse(raw);
            result.Tree=true;
            return result;
        }
        internal static AddinSettings ReadFromDirectory(string directory)
        {
            string raw=ReadRaw(Path.Combine(directory,"settings.v2.txt"));
            return raw==null?FromLegacy(ReadRaw(Path.Combine(directory,"settings.v1.txt"))):Parse(raw);
        }
        internal static AddinSettings Read()
        {
            return ReadFromDirectory(DirectoryPath);
        }
        internal static AddinSettings RibbonSettings()
        {
            try { return Read(); }
            catch { return new AddinSettings { Outlook1C=false, OutlookFiles=false, Word1C=false, WordFiles=false, Tree=false, Agenda=false }; }
        }
        internal static void Require(string key)
        {
            AddinSettings s;
            try { s=Read(); } catch { throw new NikaS.OfficeLinkText.InputError("Не удалось прочитать настройки Office Tools. Проверьте их перед повторной попыткой."); }
            bool allowed = key=="outlook1c"?s.Outlook1C:key=="outlookFiles"?s.OutlookFiles:key=="word1c"?s.Word1C:
                key=="wordFiles"?s.WordFiles:key=="tree"?s.Tree:key=="agenda"&&s.Agenda;
            if(!allowed)throw new NikaS.OfficeLinkText.InputError("Команда отключена в настройках Office Tools.");
        }
        // Save is an optimistic transaction: cancellation never calls Save; concurrent
        // changes are detected before replacement. Prior bytes are not silently discarded.
        internal static void Save(string path,string original,AddinSettings draft)
        {
            string serialized=Serialize(draft);
            Parse(serialized);
            string directory=Path.GetDirectoryName(path);
            using(var identity=WindowsIdentity.GetCurrent())
            using(var gate=new Mutex(false,@"Local\OfficeTools.Addin.Settings."+identity.User.Value))
            {
                bool acquired=false;
                try
                {
                    try {acquired=gate.WaitOne(3000);}catch(AbandonedMutexException){acquired=true;}
                    if(!acquired)throw new IOException("Настройки уже сохраняются в другом окне.");
                    if(!String.Equals(ReadRaw(path),original,StringComparison.Ordinal))
                        throw new IOException("Настройки изменились в другом окне. Откройте их повторно.");
                    Directory.CreateDirectory(directory);
                    string temp=Path.Combine(directory,"settings-"+Guid.NewGuid().ToString("N")+".tmp");
                    try
                    {
                        using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                        {
                            byte[] data=new UTF8Encoding(false).GetBytes(serialized);
                            stream.Write(data,0,data.Length);stream.Flush(true);
                        }
                        if(original==null)File.Move(temp,path);else File.Replace(temp,path,null);
                    }
                    finally{if(File.Exists(temp))File.Delete(temp);}
                }
                finally{if(acquired)gate.ReleaseMutex();}
            }
        }
        internal static void Check()
        {
            var defaults=Parse(null);if(!defaults.Word1C||!defaults.Tree||defaults.Theme!="system")throw new Exception("Defaults");
            if(!FromLegacy(null).Tree)throw new Exception("Fresh standard tree must default on");
            var migrated=FromLegacy(Serialize(new AddinSettings{Tree=false,Theme="dark",WordFiles=false}));
            if(!migrated.Tree||migrated.Theme!="dark"||migrated.WordFiles)throw new Exception("Standard migration must enable tree and preserve other settings");
            var sample=new AddinSettings { WordFiles=false, Outlook1C=false, Tree=false, Theme="dark" };
            var copy=Parse(Serialize(sample));
            if(copy.WordFiles||copy.Outlook1C||copy.Tree||copy.Theme!="dark"||!copy.Agenda)throw new Exception("Roundtrip");
            string directory=Path.Combine(Path.GetTempPath(),"OfficeToolsSettings-"+Guid.NewGuid().ToString("N"));
            string path=Path.Combine(directory,"settings.v1.txt");
            try{
                if(ReadRaw(path)!=null || Directory.Exists(directory))throw new Exception("Read created settings");
                Save(path,null,sample);
                if(!ReadFromDirectory(directory).Tree||ReadFromDirectory(directory).WordFiles)throw new Exception("Legacy off cannot disable standard tree");
                string current=Path.Combine(directory,"settings.v2.txt");
                Save(current,null,sample);
                if(ReadFromDirectory(directory).Tree)throw new Exception("Explicit current opt-out must persist");
                File.Delete(current);
                string original=ReadRaw(path);
                Save(path,original,defaults);
                bool conflict=false;try{Save(path,original,sample);}catch(IOException){conflict=true;}
                if(!conflict||ReadRaw(path)!=Serialize(defaults))throw new Exception("Conflict handling");
            }finally{if(Directory.Exists(directory))Directory.Delete(directory,true);}
        }
    }
}
