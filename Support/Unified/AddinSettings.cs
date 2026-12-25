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
        // Separate file: Mail Ticker and the previous stable Add-in still consume
        // the exact eight-key settings.v2.txt contract, including Tree.
        internal NativeRibbonPreferences NativeRibbon = new NativeRibbonPreferences();
        internal const string Version = "1";
        internal const string TreeOrderFileName = "conversation-fields.v1.txt";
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
            AddinSettings settings;
            try { settings=Read(); }
            catch { settings=new AddinSettings { Outlook1C=false, OutlookFiles=false, Word1C=false, WordFiles=false, Tree=false, Agenda=false }; }
            // Never make native controls disappear due to a damaged preferences file.
            try { settings.NativeRibbon=NativeRibbonPreferences.Parse(ReadRaw(Path.Combine(DirectoryPath,NativeRibbonPreferences.FileName))); }
            catch { settings.NativeRibbon=new NativeRibbonPreferences(); }
            return settings;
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
        private static void WithGate(Action action)
        {
            using(var identity=WindowsIdentity.GetCurrent())
            using(var gate=new Mutex(false,@"Local\OfficeTools.Addin.Settings."+identity.User.Value))
            {
                bool acquired=false;
                try
                {
                    try {acquired=gate.WaitOne(3000);}catch(AbandonedMutexException){acquired=true;}
                    if(!acquired)throw new IOException("Настройки уже сохраняются в другом окне.");
                    action();
                }
                finally{if(acquired)gate.ReleaseMutex();}
            }
        }
        private static void CheckOriginal(string path,string original)
        {
            if(!String.Equals(ReadRaw(path),original,StringComparison.Ordinal))
                throw new IOException("Настройки изменились в другом окне. Откройте их повторно.");
        }
        private static void WriteRaw(string path,string oldValue,string newValue)
        {
            if(String.Equals(oldValue,newValue,StringComparison.Ordinal))return;
            if(newValue==null){File.Delete(path);return;}
            string directory=Path.GetDirectoryName(path);
            Directory.CreateDirectory(directory);
            string temp=Path.Combine(directory,"settings-"+Guid.NewGuid().ToString("N")+".tmp");
            try
            {
                using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                {
                    byte[] data=new UTF8Encoding(false).GetBytes(newValue);
                    stream.Write(data,0,data.Length);stream.Flush(true);
                }
                if(oldValue==null)File.Move(temp,path);else File.Replace(temp,path,null);
            }
            finally{if(File.Exists(temp))File.Delete(temp);}
        }
        internal static void Save(string path,string original,AddinSettings draft)
        {
            string serialized=Serialize(draft);
            Parse(serialized);
            WithGate(()=>{CheckOriginal(path,original);WriteRaw(path,original,serialized);});
        }
        internal static void SaveWithNativeRibbon(string path,string original,string ribbonPath,string originalRibbon,AddinSettings draft,
            string originalTreeOrder = null, string treeOrder = null)
        {
            if(!String.Equals(Path.GetDirectoryName(path),Path.GetDirectoryName(ribbonPath),StringComparison.OrdinalIgnoreCase)||
               !String.Equals(Path.GetFileName(ribbonPath),NativeRibbonPreferences.FileName,StringComparison.Ordinal))
                throw new IOException("Недопустимый путь настроек ленты.");
            string serialized=Serialize(draft),ribbon=NativeRibbonPreferences.Serialize(draft.NativeRibbon);
            Parse(serialized);NativeRibbonPreferences.Parse(ribbon);
            // Do not create the optional file for an unchanged, unmodified native ribbon.
            if(originalRibbon==null&&draft.NativeRibbon.IsDefault)ribbon=null;
            string treePath=Path.Combine(Path.GetDirectoryName(path),TreeOrderFileName);
            WithGate(()=>{
                CheckOriginal(path,original);CheckOriginal(ribbonPath,originalRibbon);
                if(treeOrder!=null)CheckOriginal(treePath,originalTreeOrder);
                WriteRaw(path,original,serialized);
                try
                {
                    WriteRaw(ribbonPath,originalRibbon,ribbon);
                    try
                    {
                        if(treeOrder!=null)WriteRaw(treePath,originalTreeOrder,treeOrder);
                    }
                    catch
                    {
                        WriteRaw(ribbonPath,ribbon,originalRibbon);
                        throw;
                    }
                }
                catch{
                    // Preserve the existing shared v2 preferences if the optional file fails.
                    if(!String.Equals(original,serialized,StringComparison.Ordinal))WriteRaw(path,serialized,original);
                    throw;
                }
            });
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
                var custom=new NativeRibbonPreferences{ExplorerReply=false,ReadForward=false};
                var restored=NativeRibbonPreferences.Parse(NativeRibbonPreferences.Serialize(custom));
                if(restored.ExplorerReply||restored.ReadForward||!restored.ExplorerReplyAll||!restored.ReadReply)throw new Exception("Native ribbon preference roundtrip");
                if(!NativeRibbonPreferences.Parse(null).IsDefault)throw new Exception("Native defaults");
                foreach(string invalid in new[]{"version=1",NativeRibbonPreferences.Serialize(custom).Replace("explorerReply=0","explorerReply=2"),NativeRibbonPreferences.Serialize(custom)+"extra=1\n"}){
                    bool denied=false;try{NativeRibbonPreferences.Parse(invalid);}catch(InvalidDataException){denied=true;}
                    if(!denied)throw new Exception("Unexpected native ribbon preference");
                }
                string shared=Path.Combine(directory,"settings.v2.txt"),native=Path.Combine(directory,NativeRibbonPreferences.FileName);
                sample.NativeRibbon=custom;
                SaveWithNativeRibbon(shared,null,native,null,sample);
                if(ReadRaw(shared)!=Serialize(sample)||ReadRaw(shared).Contains("explorerReply")||ReadFromDirectory(directory).Tree)
                    throw new Exception("Shared Ticker settings format changed");
                if(NativeRibbonPreferences.Parse(ReadRaw(native)).ExplorerReply)throw new Exception("Native save");
                string beforeShared=ReadRaw(shared),beforeNative=ReadRaw(native);
                bool stale=false;try{SaveWithNativeRibbon(shared,beforeShared,native,null,defaults);}catch(IOException){stale=true;}
                if(!stale||ReadRaw(shared)!=beforeShared||ReadRaw(native)!=beforeNative)throw new Exception("Native conflict altered shared settings");

            }finally{if(Directory.Exists(directory))Directory.Delete(directory,true);}
        }
    }

    internal sealed class NativeRibbonPreferences
    {
        internal const string FileName="outlook-ribbon.v1.txt";
        internal bool ExplorerReply=true, ExplorerReplyAll=true, ExplorerForward=true;
        internal bool ReadReply=true, ReadReplyAll=true, ReadForward=true;
        internal bool IsDefault {get{return ExplorerReply&&ExplorerReplyAll&&ExplorerForward&&ReadReply&&ReadReplyAll&&ReadForward;}}

        private static string Flag(bool value){return value?"1":"0";}
        internal static string Serialize(NativeRibbonPreferences s)
        {
            return "version=1\nexplorerReply="+Flag(s.ExplorerReply)+"\nexplorerReplyAll="+Flag(s.ExplorerReplyAll)+
                "\nexplorerForward="+Flag(s.ExplorerForward)+"\nreadReply="+Flag(s.ReadReply)+
                "\nreadReplyAll="+Flag(s.ReadReplyAll)+"\nreadForward="+Flag(s.ReadForward)+"\n";
        }
        private static bool Flag(Dictionary<string,string> values,string key)
        {
            string v;
            if(values.TryGetValue(key,out v)&&(v=="1"||v=="0"))return v=="1";
            throw new InvalidDataException("Недопустимый параметр ленты Outlook.");
        }
        internal static NativeRibbonPreferences Parse(string raw)
        {
            if(raw==null)return new NativeRibbonPreferences();
            if(raw.Length>4096)throw new InvalidDataException("Файл настроек ленты слишком большой.");
            var values=new Dictionary<string,string>(StringComparer.Ordinal);
            foreach(string line in raw.Replace("\r\n","\n").TrimEnd('\n').Split('\n')){
                int i=line.IndexOf('=');
                if(i<=0||values.ContainsKey(line.Substring(0,i)))throw new InvalidDataException("Некорректный файл настроек ленты.");
                values.Add(line.Substring(0,i),line.Substring(i+1));
            }
            string version;
            if(values.Count!=7||!values.TryGetValue("version",out version)||version!="1")throw new InvalidDataException("Неизвестная версия настроек ленты.");
            return new NativeRibbonPreferences{
                ExplorerReply=Flag(values,"explorerReply"),ExplorerReplyAll=Flag(values,"explorerReplyAll"),ExplorerForward=Flag(values,"explorerForward"),
                ReadReply=Flag(values,"readReply"),ReadReplyAll=Flag(values,"readReplyAll"),ReadForward=Flag(values,"readForward")};
        }
    }

}
