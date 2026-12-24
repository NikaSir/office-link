using System;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using OfficeTools.Unified.Tree;
internal static class PaneTrialChecks {
    private const BindingFlags Internal = BindingFlags.Instance | BindingFlags.NonPublic;
    private static void Require(bool ok, string detail) { if (!ok) throw new Exception(detail); }
    private sealed class Factory : ICTPFactory {
        public string Title;
        public IOfficeTaskPane CreateCTP(string controlId, string title, object window) { Title=title; return new Pane(); }
    }
    private sealed class Pane : IOfficeTaskPane {}
    private static object New(Type t, params object[] args) {
        return Activator.CreateInstance(t, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, args, null);
    }
    private static void VerifyRegistry(Form registry,ListView list,bool dark,string output) {
        registry.Show();Application.DoEvents();
        var header=registry.Controls.Find("NikaSHeader",true).Single();
        var close=registry.Controls.Find("CloseRegistry",true).Single();
        var open=registry.Controls.Find("OpenSource",true).Single();
        Require(list.Columns[4].Text=="Количество копий","Plain Russian column header");
        if(!SystemInformation.HighContrast) {
            Require(header.Controls.OfType<Label>().Any(l=>l.Text==registry.Text&&l.Visible),"Visible NikaS title");
            Require(header.Visible&&header.BackColor==(dark?Color.FromArgb(0x49,0x3A,0x18):Color.FromArgb(255,233,168)),"NikaS header and theme");
            Require(list.OwnerDraw&&list.BackColor==(dark?Color.FromArgb(0x20,0x26,0x2E):Color.White),"Registry surface and header theme");
        }
        registry.Size=new Size(1100,480);Application.DoEvents();
        int old=list.Columns[0].Width;
        registry.Size=new Size(900,400);Application.DoEvents();
        Require(list.Columns[0].Width<old,"File column adapts to width");
        registry.Size=registry.MinimumSize;Application.DoEvents();
        Require(close.Visible&&open.Visible&&close.Right<=close.Parent.ClientSize.Width&&open.Left>=0,"Footer commands fit minimum width");
        Require(list.Height>20&&list.Top>=0,"List remains visible");
        registry.Size=new Size(1000,480);Application.DoEvents();
        using(var image=new Bitmap(registry.Width,registry.Height)){
            if(list.Items.Count>0)list.Items[0].Selected=true;
            registry.Activate();Application.DoEvents();System.Threading.Thread.Sleep(120);Application.DoEvents();
            bool live=false;
            try{
                using(var g=Graphics.FromImage(image))g.CopyFromScreen(registry.Location,Point.Empty,image.Size);
                var colors=new System.Collections.Generic.HashSet<int>();
                for(int y=0;y<image.Height;y+=5)for(int x=0;x<image.Width;x+=5)colors.Add(image.GetPixel(x,y).ToArgb());
                live=colors.Count>16;
            }catch(System.ComponentModel.Win32Exception){}
            if(!live)registry.DrawToBitmap(image,new Rectangle(0,0,image.Width,image.Height));
            string name=dark?"Registry-Dark.png":"Registry-Light.png";
            image.Save(System.IO.Path.Combine(output,name));
            System.IO.File.WriteAllText(System.IO.Path.Combine(output,name+".txt"),live?"screen capture":"control render (nonclient frame not verified)");
            if(live&&!SystemInformation.HighContrast){
                var expected=header.BackColor;
                var pixel=image.GetPixel(3,25);
                Require(Math.Abs(pixel.R-expected.R)<=4&&Math.Abs(pixel.G-expected.G)<=4&&Math.Abs(pixel.B-expected.B)<=4,"Live registry header reaches left margin");
            }
        }
        registry.Close();
    }
    [STAThread] static int Main(string[] args) {
        Application.EnableVisualStyles();
        var asm=typeof(OutlookPaneControl).Assembly;
        if(args[0]=="caption") {
            var f=new Factory();
            asm.GetType("OfficeTools.Unified.Tree.OutlookPaneController",true).GetMethod("CreateNativePane",BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,new object[]{f,new object()});
            Require(f.Title=="Дерево переписки","Native pane must have a readable caption");
            return 0;
        }
        using(var pane=new OutlookPaneControl())
        using(var form=new Form{ClientSize=new Size(360,340)}) {
            pane.Dock=DockStyle.Fill;form.Controls.Add(pane);form.Show();Application.DoEvents();
            var bar=pane.Controls.Find("TreeCommands",true).OfType<ToolStrip>().SingleOrDefault();
            Require(bar!=null,"Conversation pane needs working command bar");
            var tree=pane.Controls.Find("conversationTree",true).OfType<TreeView>().Single();
            var type=asm.GetType("OfficeTools.Unified.Tree.PaneMessage",true);
            var dir=asm.GetType("OfficeTools.Unified.Tree.PaneDirection");var meeting=asm.GetType("OfficeTools.Unified.Tree.ConversationMeetingStatus");
            var nodes=Array.CreateInstance(type,2);
            for(int i=0;i<2;i++)nodes.SetValue(New(type,i+1,i==0?(int?)null:1,"AA","CC","Анна","Письмо","Входящие",new DateTime(2026,12,23),Enum.Parse(dir,"Incoming"),false,false,false,false,Enum.Parse(meeting,"None")),i);
            var c=New(asm.GetType("OfficeTools.Unified.Tree.PaneConversation"),"",nodes,1,null,Enum.Parse(asm.GetType("OfficeTools.Unified.Tree.PaneReplyStatus"),"None"),false);
            typeof(OutlookPaneControl).GetMethod("SetConversation",Internal).Invoke(pane,new[]{c});Application.DoEvents();
            var root=tree.Nodes[0];
            var imageFor=typeof(OutlookPaneControl).GetMethod("ImageFor",BindingFlags.Static|BindingFlags.NonPublic);
            var incoming=Enum.Parse(dir,"Incoming");var outgoing=Enum.Parse(dir,"Outgoing");var none=Enum.Parse(meeting,"None");
            Func<string,object,object> msg=(subject,direction)=>New(type,1,null,"AA","CC","Анна",subject,"Входящие",new DateTime(2026,12,23),direction,false,false,false,false,none);
            int i0=(int)imageFor.Invoke(null,new[]{msg("Письмо",incoming)});
            int i1=(int)imageFor.Invoke(null,new[]{msg("RE: Письмо",incoming)});
            int i2=(int)imageFor.Invoke(null,new[]{msg("FW: Письмо",incoming)});
            int i3=(int)imageFor.Invoke(null,new[]{msg("Письмо",outgoing)});
            Require(i0==i1&&i0==i2&&i0!=i3&&tree.ImageList.Images.Count==7,"Subject prefixes must not override direction glyphs");
            Require(new[]{i0,i1,i2,i3}.All(i=>i>=0&&i<tree.ImageList.Images.Count),"Every glyph index is rendered");
            for(int i=0;i<tree.ImageList.Images.Count;i++){
                using(var bitmap=new Bitmap(tree.ImageList.Images[i]))bitmap.Save(System.IO.Path.Combine(args[1],"Tree-Glyph-"+i+".png"));
            }
            root.Collapse();Require(!root.IsExpanded,"Collapsed initial state");
            bar.Items["TreeExpand"].PerformClick();Require(root.IsExpanded && bar.Items["TreeExpand"].ToolTipText=="Развернуть все ветви","Down-arrow expands collapsed branches");
            bar.Items["TreeCollapse"].PerformClick();Require(!root.IsExpanded && bar.Items["TreeCollapse"].ToolTipText=="Свернуть все ветви","Up-arrow collapses expanded branches");
            bar.Items["TreeExpand"].PerformClick();Require(root.IsExpanded,"Repeated down-arrow expands again");
            var refresh=typeof(OutlookPaneControl).GetEvent("RefreshRequested",Internal);
            int requested=0;Action callback=()=>requested++;
            refresh.GetAddMethod(true).Invoke(pane,new object[]{callback});
            // Start with two independently expandable roots and a selected child.
            // Worker IDs deliberately change on the next read, while MAPI keys remain.
            var conversationType=asm.GetType("OfficeTools.Unified.Tree.PaneConversation");
            var replyNone=Enum.Parse(asm.GetType("OfficeTools.Unified.Tree.PaneReplyStatus"),"None");
            Func<int,int?,string,object> mail=(id,parent,key)=>New(type,id,parent,key,"CC","Анна","Письмо","Входящие",new DateTime(2026,12,23),incoming,false,false,false,false,none);
            var fixture=Array.CreateInstance(type,4);
            fixture.SetValue(mail(1,null,"AA"),0);fixture.SetValue(mail(2,1,"AB"),1);
            fixture.SetValue(mail(3,null,"AC"),2);fixture.SetValue(mail(4,3,"AD"),3);
            var setConversation=typeof(OutlookPaneControl).GetMethod("SetConversation",Internal);
            setConversation.Invoke(pane,new[]{New(conversationType,"",fixture,2,null,replyNone,false)});
            tree.Nodes[0].Expand();tree.Nodes[1].Collapse();tree.SelectedNode=tree.Nodes[0].Nodes[0];tree.TopNode=tree.Nodes[0];
            bar.Items["TreeRefresh"].PerformClick();Require(requested==1,"Refresh must request a new read");
            Require(tree.Nodes[0].IsExpanded&&!tree.Nodes[1].IsExpanded,"Refresh must not clear current branches while loading");
            var updated=Array.CreateInstance(type,5);
            updated.SetValue(mail(20,null,"AA"),0);updated.SetValue(mail(21,20,"AB"),1);
            updated.SetValue(mail(22,null,"AC"),2);updated.SetValue(mail(23,22,"AD"),3);
            updated.SetValue(mail(24,22,"AE"),4);
            // The Outlook-selected mail is in the collapsed branch; refresh must not reveal it.
            setConversation.Invoke(pane,new[]{New(conversationType,"",updated,23,null,replyNone,false)});
            Application.DoEvents();
            Require(tree.Nodes[0].IsExpanded&&!tree.Nodes[1].IsExpanded&&tree.Nodes[1].Nodes.Count==2,"Refresh preserves mixed expansion and displays the newly fetched message");
            Require(tree.SelectedNode==tree.Nodes[0].Nodes[0]&&tree.TopNode==tree.Nodes[0],"Refresh preserves selected mail and scroll anchor by MAPI identity");
            bar.Items["TreeCollapse"].PerformClick();bar.Items["TreeRefresh"].PerformClick();
            setConversation.Invoke(pane,new[]{New(conversationType,"",updated,23,null,replyNone,false)});
            Require(tree.Nodes.Cast<TreeNode>().All(n=>!n.IsExpanded),"Refresh must not expand an explicitly collapsed tree");
            bar.Items["TreeExpand"].PerformClick();bar.Items["TreeRefresh"].PerformClick();
            setConversation.Invoke(pane,new[]{New(conversationType,"",updated,23,null,replyNone,false)});
            Require(tree.Nodes.Cast<TreeNode>().All(n=>n.IsExpanded),"Refresh must not collapse expanded branches");
            bar.Items["TreeRefresh"].PerformClick();
            setConversation.Invoke(pane,new[]{New(conversationType,"Ошибка чтения",Array.CreateInstance(type,0),null,null,replyNone,true)});
            Require(tree.Nodes.Count==2&&tree.Nodes.Cast<TreeNode>().All(n=>n.IsExpanded),"Failed refresh keeps previous view");
            // Restore initial data for the remaining command and attachment tests.
            setConversation.Invoke(pane,new[]{c});
            Require(bar.Items.OfType<ToolStripButton>().All(item=>item.Image!=null),"Every pane command needs distinct own icon");
            Require(bar.Items["TreeAttachments"]!=null && bar.Items["TreeAttachments"].Enabled,"Attachment registry must be available for a populated tree");
            var expected=new[]{"TreeExpand","TreeCollapse","TreeRefresh","TreeGroupAttachments","TreeAttachments","TreeGroupExport","TreeExportMail","TreeExportBranch","TreeExportAll","TreeExportArchive"};
            Require(bar.Items.Cast<ToolStripItem>().Select(item=>item.Name).SequenceEqual(expected),"Three groups in approved order");
            Require(bar.Items.OfType<ToolStripSeparator>().Count()==2 && !bar.Items.OfType<ToolStripDropDownButton>().Any() && !bar.CanOverflow,"No export dropdown or overflow menu");
            Require(new[]{"TreeExportMail","TreeExportBranch","TreeExportAll","TreeExportArchive"}.All(name=>bar.Items[name] is ToolStripButton && bar.Items[name].Enabled && !String.IsNullOrEmpty(bar.Items[name].ToolTipText)),"Four independently accessible export commands");
            var archiveEvent=typeof(OutlookPaneControl).GetEvent("ArchiveRequested",Internal);
            int archiveRequests=0;Action archiveCallback=()=>archiveRequests++;
            archiveEvent.GetAddMethod(true).Invoke(pane,new object[]{archiveCallback});
            bar.Items["TreeExportArchive"].PerformClick();Require(archiveRequests==1,"ZIP button must trigger an explicit archive request");
            // Direct buttons must remain in the main toolstrip at narrower pane widths.
            foreach(int width in new[]{360,180}){
                form.ClientSize=new Size(width,340);Application.DoEvents();bar.PerformLayout();Application.DoEvents();
                Require(bar.Items.OfType<ToolStripButton>().All(item=>item.Placement==ToolStripItemPlacement.Main&&item.Bounds.Right<=bar.ClientSize.Width&&item.Bounds.Bottom<=bar.ClientSize.Height),"No hidden or clipped toolbar command at width "+width);
                using(var picture=new Bitmap(form.ClientSize.Width,form.ClientSize.Height)){
                    pane.DrawToBitmap(picture,new Rectangle(Point.Empty,picture.Size));
                    picture.Save(System.IO.Path.Combine(args[1],"Tree-Toolbar-"+width+".png"));
                }
            }
            form.ClientSize=new Size(360,340);Application.DoEvents();
            var attachmentEvent=typeof(OutlookPaneControl).GetEvent("AttachmentsRequested",Internal);
            int attachmentRequests=0;Action attachmentCallback=()=>attachmentRequests++;
            attachmentEvent.GetAddMethod(true).Invoke(pane,new object[]{attachmentCallback});
            bar.Items["TreeAttachments"].PerformClick();Require(attachmentRequests==1,"Registry button must trigger an explicit attachment request");
            var attachmentType=asm.GetType("OfficeTools.Unified.Tree.PaneAttachment",true);
            var records=Array.CreateInstance(attachmentType,4);
            records.SetValue(New(attachmentType,1,"Документ.pdf",100L,new string('a',64),1),0);
            records.SetValue(New(attachmentType,2,"Документ.pdf",100L,new string('a',64),1),1);
            records.SetValue(New(attachmentType,2,"Документ.pdf",100L,new string('b',64),2),2);
            records.SetValue(New(attachmentType,1,"Другой.pdf",100L,"",2),3);
            c.GetType().GetField("Attachments",Internal).SetValue(c,records);
            using(var registry=(Form)New(asm.GetType("OfficeTools.Unified.Tree.AttachmentRegistry"),c,"light",false)){
                var list=registry.Controls.Find("AttachmentList",true).OfType<ListView>().Single();
                Require(list.Items.Count==3,"Only identical confirmed SHA-256 may be hidden");
                Require(registry.Controls.Find("ExportAll",true).OfType<Button>().Single().Enabled,"Indexed attachment export command");
                Require(list.MultiSelect,"Multiple attachment rows may be selected");
                registry.Controls.Find("HideDuplicates",true).OfType<CheckBox>().Single().Checked=false;
                Require(list.Items.Count==4,"All original sources must be available");
                registry.Controls.Find("AttachmentFilter",true).OfType<TextBox>().Single().Text="Другой";
                Require(list.Items.Count==1,"Registry filtering must find the file");
                registry.Controls.Find("AttachmentFilter",true).OfType<TextBox>().Single().Text="";
                VerifyRegistry(registry,list,false,args[1]);
            }
            using(var registry=(Form)New(asm.GetType("OfficeTools.Unified.Tree.AttachmentRegistry"),c,"dark",false)){
                VerifyRegistry(registry,registry.Controls.Find("AttachmentList",true).OfType<ListView>().Single(),true,args[1]);
            }
        }
        return 0;
    }
}
