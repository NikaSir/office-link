using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Threading;
using Microsoft.Win32;
using OfficeTools.Unified;
using System.Text;

[assembly: AssemblyTitle("Office Tools Add-in Setup")]
[assembly: AssemblyProduct("Office Tools Add-in")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion(SettingsLayout.FileVersion)]
[assembly: AssemblyInformationalVersion(SettingsLayout.Version)]

internal static class AddinSetup {
    const string Version = SettingsLayout.Version;
    const string Owner = "OfficeToolsAddinOwner";
    const string PaneId = "{A1B3B76E-4102-4A90-9F4B-5C412C20527B}";
    const string PaneProg = "OfficeTools.Addin.Outlook.TreePane";
    const string PaneClass = "OfficeTools.Unified.Tree.OutlookPaneControl";
    const string PaneCom = @"Software\Classes\CLSID\"+PaneId;
    const string PaneProgKey = @"Software\Classes\"+PaneProg;
    sealed class Legacy {
        internal readonly string Prog, Id, Mark;
        internal Legacy(string prog,string id,string mark){Prog=prog;Id=id;Mark=mark;}
    }
    sealed class Host {
        internal readonly string Name, ProcessName, Id, ClassName, Prog;
        internal readonly Legacy[] Old;
        internal Host(bool word){
            Name=word?"Word":"Outlook"; ProcessName=word?"WINWORD":"OUTLOOK";
            Prog="OfficeTools.Addin."+Name;
            Id=word?"{9432D97B-45C0-49CA-8772-5B5E4F6F8137}":"{6C1AE129-55C6-46DA-95D2-41DC4AED5360}";
            ClassName=word?"NikaS.WordLinks.Connect":"NikaS.OfficeLinks.Connect";
            Old=word?new[]{new Legacy("NikaS.WordLinks","{813F6C4B-5B01-4393-A103-6DDA480A945C}","NikaSWordLinksOwner")}:
                new[]{new Legacy("NikaS.OfficeLinks","{72C76ACA-46D4-48D3-B894-896BA7C21B77}","NikaSOfficeLinksOwner"),new Legacy("NikaS.OutlookMailTicker.Addin","{18BB805B-78F9-46FB-81B9-B52BF73BDA16}","NikaSOutlookMailTickerOwner")};
        }
        internal string Addin(string prog){return @"Software\Microsoft\Office\"+Name+@"\Addins\"+prog;}
        internal string Com {get{return @"Software\Classes\CLSID\"+Id;}}
        internal string ProgKey {get{return @"Software\Classes\"+Prog;}}
        internal string Ribbon {get{return Addin(Prog);}}
        internal string Journal {get{return @"Software\OfficeTools\Addin\Transaction\"+Name;}}
        internal string[] Paths(){
            var paths=new List<string>{Com,ProgKey,Ribbon};
            foreach(var l in Old)paths.Add(Addin(l.Prog));
            if(Name=="Outlook"){paths.Add(PaneCom);paths.Add(PaneProgKey);}
            return paths.ToArray();
        }
        internal string Mark(int i){return i<3||i>=3+Old.Length?Owner:Old[i-3].Mark;}
        internal string Expected(int i){return i<3||i>=3+Old.Length?Id:Old[i-3].Id;}
    }

    // Only host-specific, product-owned subtrees can be changed. Unknown state fails closed.
    static bool Owned(RegistryKey k,string mark,string id){
        return k!=null && String.Equals(k.GetValue(mark) as string,id,StringComparison.Ordinal);
    }
    static void CheckOwned(RegistryKey root,string path,string mark,string id){
        using(var k=root.OpenSubKey(path))if(k!=null&&!Owned(k,mark,id))throw new IOException("Чужая регистрация: "+path);
    }
    static void Delete(RegistryKey root,string path){
        if(Exists(root,path))root.DeleteSubKeyTree(path);
    }
    static bool Exists(RegistryKey root,string path){using(var k=root.OpenSubKey(path))return k!=null;}
    static void Copy(RegistryKey from,RegistryKey to){
        foreach(var n in from.GetValueNames())to.SetValue(n,from.GetValue(n,null,RegistryValueOptions.DoNotExpandEnvironmentNames),from.GetValueKind(n));
        foreach(var n in from.GetSubKeyNames())using(var a=from.OpenSubKey(n))using(var b=to.CreateSubKey(n))Copy(a,b);
    }
    static int ReadLoad(RegistryKey k){
        if(k==null)return -2; // absent registration
        var v=k.GetValue("LoadBehavior");
        if(v==null)return -1; // absent value
        if(!(v is int)||k.GetValueKind("LoadBehavior")!=RegistryValueKind.DWord||(int)v<0)throw new IOException("Неизвестный LoadBehavior.");
        return (int)v;
    }
    static void SetLoad(RegistryKey k,int value){
        if(value==-1)k.DeleteValue("LoadBehavior",false);else k.SetValue("LoadBehavior",value,RegistryValueKind.DWord);
    }
    static void Snapshot(RegistryKey root,Host h){
        var paths=h.Paths();
        if(Exists(root,h.Journal))throw new IOException("Незавершённая операция. Выполните recover "+h.Name+".");
        using(var j=root.CreateSubKey(h.Journal)){
            j.SetValue(Owner,h.Id);j.SetValue("Phase","preparing");j.SetValue("PathCount",paths.Length);
            for(int i=0;i<paths.Length;i++)using(var key=root.OpenSubKey(paths[i]))using(var entry=j.CreateSubKey(i.ToString())){
                entry.SetValue("Present",key==null?0:1);
                if(key!=null)using(var saved=entry.CreateSubKey("Snapshot"))Copy(key,saved);
            }
            j.SetValue("Phase","ready");j.Flush();
        }
    }
    static void Recover(RegistryKey root,Host h){
        if(!Exists(root,h.Journal))return;
        using(var j=root.OpenSubKey(h.Journal)){
            if(!Owned(j,Owner,h.Id))throw new IOException("Неизвестный журнал операции.");
            string phase=j.GetValue("Phase") as string;
            if(phase=="ready"){
                var paths=h.Paths();
                // Older journals do not contain the two pane keys. Preserve their original scope.
                object count=j.GetValue("PathCount");
                if(count==null)Array.Resize(ref paths,3+h.Old.Length);
                else if(!(count is int)||(int)count!=paths.Length)throw new IOException("Неизвестная версия журнала.");
                // Validate all journal data and current ownership BEFORE writing anything.
                for(int i=0;i<paths.Length;i++){
                    CheckOwned(root,paths[i],h.Mark(i),h.Expected(i));
                    using(var entry=j.OpenSubKey(i.ToString())){
                        if(entry==null||!(entry.GetValue("Present") is int))throw new IOException("Неполный журнал.");
                        int present=(int)entry.GetValue("Present");
                        using(var saved=entry.OpenSubKey("Snapshot"))
                            if((present!=0&&present!=1)||(present==1&&!Owned(saved,h.Mark(i),h.Expected(i)))||(present==0&&saved!=null))throw new IOException("Повреждён журнал.");
                    }
                }
                // Restore in order: remove candidate ribbon first; then prior values, then its prior ribbon.
                Delete(root,h.Ribbon);
                foreach(int i in RecoveryOrder(paths.Length)){
                    using(var entry=j.OpenSubKey(i.ToString()))using(var saved=entry.OpenSubKey("Snapshot")){
                        Delete(root,paths[i]);
                        if(saved!=null)using(var dest=root.CreateSubKey(paths[i]))Copy(saved,dest);
                    }
                }
                root.Flush();
            }else if(phase!="preparing"&&phase!="committed")throw new IOException("Неизвестное состояние журнала.");
        }
        Delete(root,h.Journal);root.Flush();
    }
    static IEnumerable<int> RecoveryOrder(int length){
        yield return 0;yield return 1;for(int i=3;i<length;i++)yield return i;yield return 2;
    }
    static RegistryKey CreateOwned(RegistryKey root,string path,Host h){
        var k=root.CreateSubKey(path);k.SetValue(Owner,h.Id);return k;
    }
    static void Register(RegistryKey root,Host h,string dll,string assembly){
        using(var k=CreateOwned(root,h.Com,h)){
            k.SetValue("",h.ClassName);
            using(var p=k.CreateSubKey("ProgId"))p.SetValue("",h.Prog);
            using(var p=k.CreateSubKey("InprocServer32")){
                p.SetValue("","mscoree.dll");p.SetValue("ThreadingModel","Both");p.SetValue("Class",h.ClassName);
                p.SetValue("Assembly",assembly);p.SetValue("RuntimeVersion","v4.0.30319");p.SetValue("CodeBase",new Uri(dll).AbsoluteUri);
            }
        }
        using(var k=CreateOwned(root,h.ProgKey,h)){
            k.SetValue("",h.ClassName);using(var p=k.CreateSubKey("CLSID"))p.SetValue("",h.Id);
        }
    }
    static void RegisterPane(RegistryKey root,Host h,string dll,string assembly){
        using(var k=CreateOwned(root,PaneCom,h)){
            k.SetValue("",PaneClass);
            using(var control=k.CreateSubKey("Control")){}
            using(var p=k.CreateSubKey("ProgId"))p.SetValue("",PaneProg);
            using(var p=k.CreateSubKey("InprocServer32")){
                p.SetValue("","mscoree.dll");p.SetValue("ThreadingModel","Both");p.SetValue("Class",PaneClass);
                p.SetValue("Assembly",assembly);p.SetValue("RuntimeVersion","v4.0.30319");p.SetValue("CodeBase",new Uri(dll).AbsoluteUri);
            }
        }
        using(var k=CreateOwned(root,PaneProgKey,h)){k.SetValue("",PaneClass);using(var p=k.CreateSubKey("CLSID"))p.SetValue("",PaneId);}
    }
    static int[] Validate(RegistryKey root,Host h,out bool installed,out int load){
        if(Exists(root,h.Journal))throw new IOException("Незавершённая операция. Выполните recover "+h.Name+".");
        var paths=h.Paths();int count=0;
        for(int i=0;i<paths.Length;i++){CheckOwned(root,paths[i],h.Mark(i),h.Expected(i));if(i<3&&Exists(root,paths[i]))count++;}
        if(count!=0&&count!=3)throw new IOException("Неполная регистрация Office Tools Add-in.");
        installed=count==3;
        if(h.Name=="Outlook"&&(!installed&&(Exists(root,PaneCom)||Exists(root,PaneProgKey))||Exists(root,PaneCom)!=Exists(root,PaneProgKey)))throw new IOException("Неполная регистрация панели Outlook.");
        var previous=new int[h.Old.Length];load=3;
        using(var ribbon=root.OpenSubKey(h.Ribbon)){
            if(installed){load=ReadLoad(ribbon);if(load<0)throw new IOException("Неизвестное состояние загрузки.");}
            for(int i=0;i<previous.Length;i++)using(var old=root.OpenSubKey(paths[i+3])){
                int current=ReadLoad(old);
                if(!installed)previous[i]=current;
                else{
                    object saved=ribbon.GetValue("Previous"+i);
                    if(!(saved is int)||(int)saved< -2)throw new IOException("Нет сохранённого состояния прежней надстройки.");
                    previous[i]=(int)saved;
                    if(current!=(previous[i]==-2?-2:0))throw new IOException("Прежняя регистрация изменена. Сначала устраните конфликт.");
                }
            }
        }
        // Do not turn a previously disabled Office Link into an enabled add-in by migration.
        if(!installed&&previous[0]>=0)load=previous[0];
        if(!installed&&previous[0]==-1)load=0;
        return previous;
    }
    static void Change(RegistryKey root,Host h,bool remove,string dll,string assembly,Action verify,Action closed){
        bool installed;int load;int[] previous=Validate(root,h,out installed,out load);
        if(remove&&!installed)return;
        closed();Snapshot(root,h);
        try{
            closed();
            // Hide both ribbons during changes; only legacy LoadBehavior is modified.
            if(installed)using(var r=root.OpenSubKey(h.Ribbon,true))SetLoad(r,0);
            if(remove){
                Delete(root,h.Ribbon);Delete(root,h.ProgKey);Delete(root,h.Com);
                if(h.Name=="Outlook"){Delete(root,PaneProgKey);Delete(root,PaneCom);}
                for(int i=0;i<previous.Length;i++)if(previous[i]!=-2)
                    using(var k=root.OpenSubKey(h.Addin(h.Old[i].Prog),true))SetLoad(k,previous[i]);
            }else{
                for(int i=0;i<previous.Length;i++)if(previous[i]!=-2)
                    using(var k=root.OpenSubKey(h.Addin(h.Old[i].Prog),true))SetLoad(k,0);
                Register(root,h,dll,assembly);
                if(h.Name=="Outlook")RegisterPane(root,h,dll,assembly);
                verify();closed();
                using(var k=CreateOwned(root,h.Ribbon,h)){
                    k.SetValue("FriendlyName","Office Tools Add-in");
                    k.SetValue("Description","Office Tools: ссылки и согласованные команды.");
                    k.SetValue("PackageVersion",Version);
                    if(h.Name=="Outlook"){
                        // Capability identifies standard v2 preferences independently
                        // of future package versions. The old experiment flag is retired.
                        k.SetValue("TreePreferenceSchema",2,RegistryValueKind.DWord);
                        k.SetValue("TreeExperimentEnabled",1,RegistryValueKind.DWord);
                    }
                    for(int i=0;i<previous.Length;i++)k.SetValue("Previous"+i,previous[i],RegistryValueKind.DWord);
                    SetLoad(k,load);
                }
            }
            closed();
            using(var j=root.OpenSubKey(h.Journal,true)){j.SetValue("Phase","committed");j.Flush();}
        }catch(Exception error){
            try{Recover(root,h);}
            catch(Exception rollback){throw new IOException("Не удалось восстановить регистрацию. Не открывайте Office; выполните recover "+h.Name+". "+rollback.Message,error);}
            throw;
        }
        Recover(root,h);
    }

    static void RequireClosed(Host h){
        var processes=Process.GetProcessesByName(h.ProcessName);
        try{if(processes.Length!=0)throw new IOException("Сохраните работу и полностью закройте "+h.Name+".");}
        finally{foreach(var p in processes)p.Dispose();}
    }
    static void CheckMachine(Host h){
        foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
        using(var machine=RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,view)){
            foreach(var path in h.Paths())if(Exists(machine,path))throw new IOException("Обнаружена машинная регистрация. Автоматический переход не поддерживается.");
            foreach(var old in h.Old)if(Exists(machine,h.Addin(old.Prog)))throw new IOException("Обнаружена машинная надстройка.");
        }
    }
    static void RequireOffice64(Host h){
        Type type=Type.GetTypeFromProgID(h.Name+".Application");
        if(type==null)throw new IOException("Не найдено классическое приложение "+h.Name+".");
        string exe=h.ProcessName+".EXE", path=null;
        foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32}){
            using(var classes=RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot,view))
            using(var server=classes.OpenSubKey(@"CLSID\"+type.GUID.ToString("B")+@"\LocalServer32"))
                if(server!=null)path=ExePath(server.GetValue(null) as string,exe);
            if(path!=null)break;
        }
        if(path==null)foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine}){
            foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
            using(var root=RegistryKey.OpenBaseKey(hive,view))
            using(var key=root.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\"+exe))
                if(key!=null){path=ExePath(key.GetValue(null) as string,exe);if(path!=null)break;}
            if(path!=null)break;
        }
        if(path==null)throw new IOException("Не удалось проверить разрядность "+h.Name+".");
        using(var f=File.OpenRead(path))using(var r=new BinaryReader(f)){
            if(r.ReadUInt16()!=0x5a4d)throw new IOException("Неизвестный формат Office.");
            f.Position=0x3c;int offset=r.ReadInt32();
            if(offset<=0||offset>f.Length-6)throw new IOException("Повреждён заголовок Office.");
            f.Position=offset;if(r.ReadUInt32()!=0x4550||r.ReadUInt16()!=0x8664)throw new IOException("Поддерживается только Office x64.");
        }
    }
    static string ExePath(string command,string exe){
        if(String.IsNullOrWhiteSpace(command))return null;
        string raw=Environment.ExpandEnvironmentVariables(command.Trim()).TrimStart(new[]{'"'});
        int end=raw.IndexOf(exe,StringComparison.OrdinalIgnoreCase);
        if(end<0)return null;
        string p=raw.Substring(0,end+exe.Length);
        return Path.IsPathRooted(p)&&String.Equals(Path.GetFileName(p),exe,StringComparison.OrdinalIgnoreCase)&&File.Exists(p)?p:null;
    }
    static void CheckWordTemplate(RegistryKey root){
        var dirs=new List<string>{Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),"Microsoft","Word","STARTUP")};
        foreach(var version in new[]{"16.0","15.0","14.0"})using(var k=root.OpenSubKey(@"Software\Microsoft\Office\"+version+@"\Word\Options")){
            string p=k==null?null:k.GetValue("STARTUP-PATH") as string;if(!String.IsNullOrWhiteSpace(p))dirs.Add(Environment.ExpandEnvironmentVariables(p));
        }
        foreach(var dir in dirs)if(File.Exists(Path.Combine(dir,"NikaS_1C_Word.dotm")))throw new IOException("Обнаружен старый шаблон Word. Сначала удалите его штатным установщиком Office Link.");
    }
    static string Hash(Stream s){using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(s)).Replace("-","").ToLowerInvariant();}
    static byte[] Payload(string name){
        using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream(name)){
            if(s==null)throw new IOException("Неполный комплект: "+name);
            using(var m=new MemoryStream()){s.CopyTo(m);return m.ToArray();}
        }
    }
    static string Hash(byte[] bytes){using(var m=new MemoryStream(bytes))return Hash(m);}
    static void SafeDirectory(string path){
        if(!Path.IsPathRooted(path)||path.StartsWith(@"\\")||new DriveInfo(Path.GetPathRoot(path)).DriveType!=DriveType.Fixed)throw new IOException("Нужна локальная папка.");
        var parent=Path.GetDirectoryName(path);if(!String.IsNullOrEmpty(parent))SafeDirectory(parent);
        if(!Directory.Exists(path))Directory.CreateDirectory(path);
        if((File.GetAttributes(path)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)throw new IOException("Недопустимый путь установки.");
    }
    static void VerifyFile(string path,string hash){
        if((File.GetAttributes(path)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)throw new IOException("Недопустимый файл.");
        using(var s=File.OpenRead(path))if(Hash(s)!=hash)throw new IOException("Контрольная сумма не совпадает.");
    }
    static void Deploy(string directory,string[] names,byte[][] payload){
        SafeDirectory(directory);
        for(int i=0;i<names.Length;i++){
            string path=Path.Combine(directory,names[i]),hash=Hash(payload[i]);
            if(!File.Exists(path)){
                string temp=Path.Combine(directory,Guid.NewGuid().ToString("N")+".tmp");
                try{
                    using(var f=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){f.Write(payload[i],0,payload[i].Length);f.Flush(true);}
                    File.Move(temp,path);
                }finally{if(File.Exists(temp))File.Delete(temp);}
            }
            VerifyFile(path,hash);
        }
    }
    static void DeploySettings(string docs){
        byte[] exe=Payload(SettingsLayout.Executable),config=Payload(SettingsLayout.Configuration);
        byte[] manifest=Encoding.ASCII.GetBytes(SettingsLayout.ManifestText(Hash(exe),Hash(config)));
        // Verify all already present files before writing missing ones. A conflicting
        // version never overwrites existing bytes or changes the host registration.
        string target=SettingsLayout.DirectoryFor(docs);
        SafeDirectory(target);
        string[] names={SettingsLayout.Executable,SettingsLayout.Configuration,SettingsLayout.Manifest};
        byte[][] payload={exe,config,manifest};
        for(int i=0;i<names.Length;i++){
            string path=Path.Combine(target,names[i]);
            if(File.Exists(path))VerifyFile(path,Hash(payload[i]));
        }
        Deploy(target,names,payload);
    }
    static void CheckSettingsDeployment(){
        string docs=Path.Combine(Path.GetTempPath(),"OfficeToolsDeployment-"+Guid.NewGuid().ToString("N"));
        try{
            string exeHash=Hash(Payload(SettingsLayout.Executable)),configHash=Hash(Payload(SettingsLayout.Configuration));
            string legacy=Path.Combine(docs,"Office Tools","Extensions","Settings",exeHash+"-"+configHash);
            SafeDirectory(legacy);
            string sentinel=Path.Combine(legacy,"previous.txt");File.WriteAllText(sentinel,"preserve");
            string target=SettingsLayout.DirectoryFor(docs);
            Assert(target==Path.Combine(docs,"Office Tools","Extensions","Office Tools Add-in","Settings",Version),"readable version directory");
            DeploySettings(docs);DeploySettings(docs);
            Assert(File.ReadAllText(sentinel)=="preserve","legacy retained");
            Assert(File.ReadAllText(Path.Combine(target,SettingsLayout.Manifest))==SettingsLayout.ManifestText(exeHash,configHash),"audit digests");
            foreach(string name in new[]{SettingsLayout.Executable,SettingsLayout.Configuration,SettingsLayout.Manifest}){
                string path=Path.Combine(target,name);byte[] good=File.ReadAllBytes(path);
                File.WriteAllBytes(path,new byte[]{1,2,3});
                bool rejected=false;try{DeploySettings(docs);}catch(IOException){rejected=true;}
                Assert(rejected&&File.ReadAllBytes(path).Length==3,"immutable path collision: "+name);
                File.WriteAllBytes(path,good);
                File.Delete(path);DeploySettings(docs);
                Assert(Hash(File.ReadAllBytes(path))==Hash(good),"verified missing payload repaired: "+name);
            }
        }finally{if(Directory.Exists(docs))Directory.Delete(docs,true);}
    }
    static string DeployHost(Host h){
        string dll=h.Prog+".dll";byte[] bytes=Payload(dll);
        string local=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string docs=Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if(String.IsNullOrEmpty(local)||String.IsNullOrEmpty(docs))throw new IOException("Системная папка недоступна.");
        string directory=Path.Combine(local,"OfficeTools","Addin",h.Name,Hash(bytes));
        DeploySettings(docs);
        Deploy(directory,new[]{dll},new[]{bytes});return Path.Combine(directory,dll);
    }
    static void VerifyWorker(Host h,string dll){
        var start=new ProcessStartInfo(Assembly.GetExecutingAssembly().Location,"verify "+h.Name+" \""+dll+"\""){
            UseShellExecute=false,CreateNoWindow=true,RedirectStandardError=true
        };
        using(var p=Process.Start(start)){
            var error=p.StandardError.ReadToEndAsync();
            if(!p.WaitForExit(30000)){p.Kill();p.WaitForExit();throw new IOException("Истекло время проверки COM.");}
            if(p.ExitCode!=0)throw new IOException("Проверка COM: "+error.Result);
        }
    }
    static void Verify(Host h,string dll){
        VerifyFile(dll,Hash(Payload(h.Prog+".dll")));
        var t=Type.GetTypeFromProgID(h.Prog,true);
        if(t.GUID!=new Guid(h.Id))throw new IOException("Неверный COM-класс.");
        object o=Activator.CreateInstance(t);
        IntPtr ptr=Marshal.GetIUnknownForObject(o);
        try{
            foreach(var id in new[]{new Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),new Guid("000C0396-0000-0000-C000-000000000046")}){
                Guid iid=id;IntPtr q;Marshal.ThrowExceptionForHR(Marshal.QueryInterface(ptr,ref iid,out q));Marshal.Release(q);
            }
            if(h.Name=="Outlook"){
                Guid iid=new Guid("000C033E-0000-0000-C000-000000000046");IntPtr q;Marshal.ThrowExceptionForHR(Marshal.QueryInterface(ptr,ref iid,out q));Marshal.Release(q);
                var pane=Type.GetTypeFromProgID(PaneProg,true);
                if(pane.GUID!=new Guid(PaneId))throw new IOException("Неверный COM-класс панели.");
                using(var control=(IDisposable)Activator.CreateInstance(pane)){}
            }
            var asm=Assembly.LoadFrom(dll);
            if(!String.Equals(Path.GetFullPath(asm.Location),Path.GetFullPath(dll),StringComparison.OrdinalIgnoreCase))throw new IOException("CLR загрузила другую сборку.");
            asm.GetType(h.ClassName.Substring(0,h.ClassName.LastIndexOf('.'))+".Checks",true).GetMethod("Run").Invoke(null,null);
        }finally{Marshal.Release(ptr);}
    }
    static void Status(RegistryKey root,Host h){
        bool installed;int load;Validate(root,h,out installed,out load);
        if(!installed){Console.WriteLine("not-registered");return;}
        using(var k=root.OpenSubKey(h.Ribbon))using(var p=root.OpenSubKey(h.Com+@"\InprocServer32")){
            var code=p==null?null:p.GetValue("CodeBase") as string;
            Uri uri;bool matching=Uri.TryCreate(code,UriKind.Absolute,out uri)&&uri.IsFile&&File.Exists(uri.LocalPath);
            if(matching)try{VerifyFile(uri.LocalPath,Hash(Payload(h.Prog+".dll")));}catch{matching=false;}
            if(h.Name=="Outlook")matching=matching&&PaneMatches(root,code);
            Console.WriteLine(matching&&Equals(k.GetValue("PackageVersion"),Version)?"current":"other-owned");
            if(load!=3)Console.WriteLine("load-disabled");
        }
    }
    static bool PaneMatches(RegistryKey root,string code){
        using(var pane=root.OpenSubKey(PaneCom+@"\InprocServer32"))
        using(var prog=root.OpenSubKey(PaneProgKey+@"\CLSID"))
            return pane!=null&&prog!=null&&Equals(pane.GetValue("CodeBase"),code)&&Equals(pane.GetValue("Class"),PaneClass)&&Equals(prog.GetValue(""),PaneId);
    }
    static void RequireNoLegacyTree(){
        foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine})
        foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
        using(var root=RegistryKey.OpenBaseKey(hive,view))
        foreach(var path in new[]{@"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin",
            @"Software\Classes\CLSID\{18BB805B-78F9-46FB-81B9-B52BF73BDA16}",@"Software\Classes\CLSID\{7A3AB40E-9844-4D0A-AB88-EEC48ECB3685}",
            @"Software\Classes\NikaS.OutlookMailTicker.Addin",@"Software\Classes\NikaS.OutlookMailTicker.TreePane",@"Software\NikaS\OutlookMailTicker\OutlookAddin"})
            if(Exists(root,path))throw new IOException("Сначала удалите прежнее отдельное дерево через Расширения.");
    }
    static void WithLock(string name,Action action){
        using(var gate=new Mutex(false,name)){
            bool acquired;try{acquired=gate.WaitOne(0);}catch(AbandonedMutexException){acquired=true;}
            if(!acquired)throw new IOException("Уже выполняется установка.");
            try{action();}finally{gate.ReleaseMutex();}
        }
    }
    [STAThread] static int Main(string[] args){
        try{
            Console.OutputEncoding=new System.Text.UTF8Encoding(false);
            if(args.Length==1&&args[0]=="self-test"){SelfTest();return 0;}
            if(args.Length<2||(args[1]!="Word"&&args[1]!="Outlook"))throw new IOException("install|remove|status|recover Word|Outlook");
            var h=new Host(args[1]=="Word");string verb=args[0];
            if(verb=="verify"&&args.Length==3){Verify(h,args[2]);return 0;}
            if(args.Length!=2|| (verb!="install"&&verb!="remove"&&verb!="status"&&verb!="recover"))throw new IOException("Неизвестная команда.");
            string sid=WindowsIdentity.GetCurrent().User.Value;
            WithLock(@"Local\OfficeTools.Addin.Setup."+sid,()=>WithLock(@"Local\NikaS.OfficeLinks.Setup."+sid,()=>WithLock(@"Global\NikaS.OutlookMailTicker.Addin."+sid,()=>{
                using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64)){
                    CheckMachine(h);
                    if(verb=="status"){Status(root,h);return;}
                    RequireClosed(h);
                    if(verb=="recover"){Recover(root,h);Console.WriteLine("Журнал обработан.");return;}
                    bool existing;int load;Validate(root,h,out existing,out load);
                    if(verb=="remove")Change(root,h,true,null,null,()=>{},()=>RequireClosed(h));
                    else{
                        RequireOffice64(h);if(h.Name=="Word")CheckWordTemplate(root);else RequireNoLegacyTree();
                        string dll=DeployHost(h);
                        Change(root,h,false,dll,AssemblyName.GetAssemblyName(dll).FullName,()=>VerifyWorker(h,dll),()=>RequireClosed(h));
                    }
                    Console.WriteLine(verb=="remove"?"Надстройка снята; прежнее состояние восстановлено.":"Надстройка зарегистрирована; откройте Office для проверки.");
                }
            })));
            return 0;
        }catch(Exception e){Console.Error.WriteLine(e.Message);return 1;}
    }

    static void Assert(bool value,string label){if(!value)throw new Exception("Test failed: "+label);}
    static void SelfTest(){
        CheckSettingsDeployment();
        using(var user=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64)){
            string prefix=@"Software\OfficeTools\Tests\"+Guid.NewGuid().ToString("N");
            try{using(var root=user.CreateSubKey(prefix)){
                foreach(bool word in new[]{true,false}){
                    var h=new Host(word);
                    var old=h.Old[0];string oldPath=h.Addin(old.Prog);
                    using(var k=root.CreateSubKey(oldPath)){k.SetValue(old.Mark,old.Id);k.SetValue("LoadBehavior",3);k.SetValue("Other",new byte[]{1,2});}
                    if(!word)using(var k=root.CreateSubKey(h.Addin(h.Old[1].Prog))){k.SetValue(h.Old[1].Mark,h.Old[1].Id);}
                    string dll=Path.Combine(Path.GetTempPath(),h.Prog+".dll");
                    Action install=()=>Change(root,h,false,dll,"test",()=>{},()=>{});
                    try{Change(root,h,false,dll,"test",()=>{throw new IOException("injected");},()=>{});throw new Exception("Missing exception");}catch(IOException){}
                    using(var k=root.OpenSubKey(oldPath))Assert(ReadLoad(k)==3&&((byte[])k.GetValue("Other"))[1]==2,"failure rollback");
                    Assert(!Exists(root,h.Ribbon)&&!Exists(root,h.Journal),"rollback candidate");
                    install();install();
                    if(!word){
                        using(var pane=root.OpenSubKey(@"Software\Classes\OfficeTools.Addin.Outlook.TreePane\CLSID"))
                            Assert(pane!=null&&Equals(pane.GetValue(""),"{A1B3B76E-4102-4A90-9F4B-5C412C20527B}"),"unified pane control registered");
                        Assert(!Exists(root,@"Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook.TreePane"),"pane is not a second Outlook add-in");
                        using(var k=root.OpenSubKey(h.Ribbon))Assert(Equals(k.GetValue("TreeExperimentEnabled"),1)&&Equals(k.GetValue("TreePreferenceSchema"),2),"new standard tree enabled");
                        using(var k=root.OpenSubKey(h.Ribbon,true))k.SetValue("TreeExperimentEnabled",0,RegistryValueKind.DWord);
                        install();
                        using(var k=root.OpenSubKey(h.Ribbon))Assert(Equals(k.GetValue("TreeExperimentEnabled"),1)&&Equals(k.GetValue("TreePreferenceSchema"),2),"upgrade retires old experiment flag");
                        using(var k=root.OpenSubKey(h.Ribbon,true))k.SetValue("TreeExperimentEnabled",1,RegistryValueKind.DWord);
                        install();
                        using(var k=root.OpenSubKey(h.Ribbon))Assert(Equals(k.GetValue("TreeExperimentEnabled"),1),"enabled choice survives update");
                    }
                    bool updateFailed=false;
                    try{Change(root,h,false,dll,"different",()=>{throw new IOException("injected update");},()=>{});}catch(IOException){updateFailed=true;}
                    using(var k=root.OpenSubKey(h.Com+@"\InprocServer32"))Assert(updateFailed&&Equals(k.GetValue("Assembly"),"test"),"update rollback");
                    using(var k=root.OpenSubKey(oldPath))Assert(ReadLoad(k)==0,"legacy disabled");
                    using(var k=root.OpenSubKey(h.Ribbon))Assert(ReadLoad(k)==3&&Equals(k.GetValue("Previous0"),3),"candidate installed and migration retained");
                    Snapshot(root,h);using(var k=root.OpenSubKey(oldPath,true))SetLoad(k,2);Recover(root,h);
                    using(var k=root.OpenSubKey(oldPath))Assert(ReadLoad(k)==0,"interrupted transaction recovery");
                    Change(root,h,true,null,null,()=>{},()=>{});
                    using(var k=root.OpenSubKey(oldPath))Assert(ReadLoad(k)==3,"remove restores previous");
                    Assert(!Exists(root,h.Ribbon)&&!Exists(root,h.Com),"remove candidate");
                    if(!word){Assert(!Exists(root,PaneCom)&&!Exists(root,PaneProgKey),"pane removed with host");using(var k=root.OpenSubKey(h.Addin(h.Old[1].Prog)))Assert(ReadLoad(k)==-1,"tree missing value restored");}
                    using(var k=root.OpenSubKey(oldPath,true))SetLoad(k,0);
                    install();
                    using(var k=root.OpenSubKey(h.Ribbon))Assert(ReadLoad(k)==0,"disabled remains disabled");
                    Change(root,h,true,null,null,()=>{},()=>{});
                    using(var k=root.OpenSubKey(oldPath,true))SetLoad(k,3);
                    using(var k=root.OpenSubKey(oldPath,true))k.DeleteValue(old.Mark);
                    bool rejected=false;try{install();}catch(IOException){rejected=true;}Assert(rejected&&!Exists(root,h.Ribbon),"foreign registration blocked");
                    Delete(root,oldPath);
                }
            }}finally{Delete(user,prefix);}
        }
        Console.WriteLine("Migration registry tests passed.");
    }
}
