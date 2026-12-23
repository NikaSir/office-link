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
    [STAThread] static int Main(string[] args) {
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
            bar.Items["TreeExpand"].PerformClick();Require(root.IsExpanded,"Expand command must expand branches");
            bar.Items["TreeCollapse"].PerformClick();Require(!root.IsExpanded,"Collapse command must collapse branches");
            var refresh=typeof(OutlookPaneControl).GetEvent("RefreshRequested",Internal);
            int requested=0;Action callback=()=>requested++;
            refresh.GetAddMethod(true).Invoke(pane,new object[]{callback});
            bar.Items["TreeRefresh"].PerformClick();Require(requested==1,"Refresh must request a new read");
            Require(bar.Items.Cast<ToolStripItem>().All(item=>item.Image!=null),"Every pane command needs distinct own icon");
            Require(bar.Items["TreeAttachments"]!=null && bar.Items["TreeAttachments"].Enabled,"Attachment registry must be available for a populated tree");
            var attachmentEvent=typeof(OutlookPaneControl).GetEvent("AttachmentsRequested",Internal);
            int attachmentRequests=0;Action attachmentCallback=()=>attachmentRequests++;
            attachmentEvent.GetAddMethod(true).Invoke(pane,new object[]{attachmentCallback});
            bar.Items["TreeAttachments"].PerformClick();Require(attachmentRequests==1,"Registry button must trigger an explicit attachment request");
            var attachmentType=asm.GetType("OfficeTools.Unified.Tree.PaneAttachment",true);
            var records=Array.CreateInstance(attachmentType,4);
            records.SetValue(New(attachmentType,1,"Документ.pdf",100L,new string('a',64)),0);
            records.SetValue(New(attachmentType,2,"Документ.pdf",100L,new string('a',64)),1);
            records.SetValue(New(attachmentType,2,"Документ.pdf",100L,new string('b',64)),2);
            records.SetValue(New(attachmentType,1,"Другой.pdf",100L,""),3);
            c.GetType().GetField("Attachments",Internal).SetValue(c,records);
            using(var registry=(Form)New(asm.GetType("OfficeTools.Unified.Tree.AttachmentRegistry"),c)){
                var list=registry.Controls.Find("AttachmentList",true).OfType<ListView>().Single();
                Require(list.Items.Count==3,"Only identical confirmed SHA-256 may be hidden");
                registry.Controls.Find("HideDuplicates",true).OfType<CheckBox>().Single().Checked=false;
                Require(list.Items.Count==4,"All original sources must be available");
                registry.Controls.Find("AttachmentFilter",true).OfType<TextBox>().Single().Text="Другой";
                Require(list.Items.Count==1,"Registry filtering must find the file");
            }
        }
        return 0;
    }
}
