// Derived from Office Mail Ticker, MIT, commit c5a749363a7d424a6ce104e57e73472d58d380cb.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace OfficeTools.Unified.Tree
{
    [ComVisible(true), Guid("A1B3B76E-4102-4A90-9F4B-5C412C20527B"),
        ProgId(OutlookPaneControl.ProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class OutlookPaneControl : UserControl
    {
        internal const string ProgId = "OfficeTools.Addin.Outlook.TreePane";
        private const int NeutralEnvelope = 0;
        private const int Incoming = 1;
        private const int Outgoing = 2;
        private const int ReadConfirmed = 3;
        private const int IconWidth = 28;
        private const int IncomingRead = 7;
        private const int Delivered = 8;
        private const int MessageGlyphCount = 9;
        private const int IconHeight = 18;
        private const int PaneInset = 6;
        private const int DockLeft = 0;
        private const int DockTop = 1;
        private const int DockRight = 2;
        private const int WmHorizontalScroll = 0x0114;
        private const int ScrollLeft = 6;

        private readonly Panel content = new Panel
        {
            Name = "conversationContent", Dock = DockStyle.Fill, Margin = Padding.Empty
        };
        private readonly ConversationTreeView tree = new ConversationTreeView
        {
            Name = "conversationTree", AccessibleName = "Дерево переписки",
            AccessibleDescription = "Двойной щелчок показывает письмо в списке Outlook. Правый щелчок или Shift+F10 открывает меню письма. Enter открывает письмо в отдельном окне.",
            Dock = DockStyle.Fill, HideSelection = false, ShowNodeToolTips = true,
            Margin = Padding.Empty, BorderStyle = BorderStyle.None, RightToLeft = RightToLeft.No,
            DrawMode = TreeViewDrawMode.OwnerDrawText
        };
        private readonly ContextMenuStrip mailMenu = new ContextMenuStrip { Name = "conversationMenu" };
        private readonly Label status = new Label
        {
            Name = "conversationStatus", Dock = DockStyle.Top, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft, Height = 27, Padding = new Padding(6, 0, 6, 0)
        };
        private readonly ToolStrip commands = new ToolStrip { Name = "TreeCommands", Dock = DockStyle.Top,
            GripStyle = ToolStripGripStyle.Hidden, RenderMode = ToolStripRenderMode.System, TabStop = true,
            AccessibleName = "Команды дерева переписки", LayoutStyle = ToolStripLayoutStyle.Flow, CanOverflow = false, AutoSize = true };
        private readonly ToolStripButton expand = Command("TreeExpand", "Развернуть все ветви");
        private readonly ToolStripButton collapse = Command("TreeCollapse", "Свернуть все ветви");
        private readonly ToolStripButton refresh = Command("TreeRefresh", "Обновить переписку");
        private readonly ToolStripButton attachments = Command("TreeAttachments", "Вложения переписки");
        private readonly ToolStripButton exportMail = Command("TreeExportMail", "Выгрузить выбранное письмо (MSG)");
        private readonly ToolStripButton exportBranch = Command("TreeExportBranch", "Выгрузить выбранную ветвь (MSG)");
        private readonly ToolStripButton exportTree = Command("TreeExportAll", "Выгрузить всё дерево (MSG)");
        private readonly ToolStripButton exportArchive = Command("TreeExportArchive", "Архив переписки по вопросу (ZIP)");
        private bool exportPartial;
        private readonly ToolTip tips = new ToolTip();
        private readonly Dictionary<int, TreeNode> nodes = new Dictionary<int, TreeNode>();
        private readonly Timer optionsPoll = new Timer { Interval = 1000 };
        private readonly string optionsPath;
        private readonly string addinOrderPath;
        private readonly Font unreadFont;
        private ConversationField[] fieldOrder = ConversationFields.Normalize(null);
        private DateTime? lastOptionsWrite;
        private DateTime? lastAddinOrderWrite;
        private TreeNode menuNode;
        private string conversationStatusText;
        private ImageList icons;
        private int dockPosition = DockRight;
        // Worker-assigned numeric IDs are valid only within a single response.
        // Store/Entry IDs survive reordering; inaccessible messages are matched only
        // when their metadata fingerprint is unique in both snapshots.
        private sealed class RefreshView
        {
            internal Dictionary<Tuple<string,string,string,string,string,long,PaneDirection>, bool> Expanded;
            internal Tuple<string,string,string,string,string,long,PaneDirection> Selected, Top;
        }
        private RefreshView refreshView;

        private static Tuple<string,string,string,string,string,long,PaneDirection> MessageKey(TreeNode node)
        {
            var m = node == null ? null : node.Tag as PaneMessage;
            if (m == null) return null;
            if (!String.IsNullOrEmpty(m.EntryId) && !String.IsNullOrEmpty(m.StoreId))
                return Tuple.Create(m.EntryId.ToUpperInvariant(), m.StoreId.ToUpperInvariant(), "", "", "", 0L, default(PaneDirection));
            return Tuple.Create("", "", m.Sender ?? "", m.Subject ?? "", m.Folder ?? "", m.Date.Ticks, m.Direction);
        }

        private Dictionary<Tuple<string,string,string,string,string,long,PaneDirection>, TreeNode> UniqueMessages()
        {
            return nodes.Values.GroupBy(MessageKey).Where(g => g.Key != null && g.Count() == 1)
                .ToDictionary(g => g.Key, g => g.Single());
        }

        private void CaptureRefreshView()
        {
            if (nodes.Count == 0) { refreshView = null; return; }
            var unique = UniqueMessages();
            refreshView = new RefreshView
            {
                Expanded = unique.ToDictionary(pair => pair.Key, pair => pair.Value.IsExpanded),
                Selected = MessageKey(tree.SelectedNode), Top = MessageKey(tree.TopNode)
            };
            if (refreshView.Selected != null && !unique.ContainsKey(refreshView.Selected)) refreshView.Selected = null;
            if (refreshView.Top != null && !unique.ContainsKey(refreshView.Top)) refreshView.Top = null;
        }

        internal void CaptureNavigationView() { CaptureRefreshView(); }

        internal bool HasRefreshView { get { return refreshView != null; } }

        internal bool FailRefresh(string message)
        {
            if (refreshView == null) return false;
            refreshView = null;
            ShowNavigationError(message + " Показаны предыдущие данные.");
            return true;
        }

        private static bool IsBranchVisible(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                if (!ancestor.IsExpanded) return false;
            return true;
        }

        private TreeNode RestoreRefreshView(RefreshView saved)
        {
            var unique = UniqueMessages();
            // A new or ambiguous branch remains collapsed. Expand parents first,
            // then enforce collapsed parents without erasing their children's state.
            foreach (var pair in unique.OrderBy(pair => pair.Value.Level))
            {
                bool expanded;
                if (saved.Expanded.TryGetValue(pair.Key, out expanded) && expanded)
                    pair.Value.Expand();
            }
            foreach (var node in nodes.Values.OrderByDescending(n => n.Level))
            {
                var key = MessageKey(node);
                bool expanded;
                if (!unique.ContainsKey(key) || !saved.Expanded.TryGetValue(key, out expanded) || !expanded)
                    node.Collapse(true);
            }
            TreeNode selected, top;
            if (saved.Selected != null && unique.TryGetValue(saved.Selected, out selected))
            {
                while (selected != null && !IsBranchVisible(selected)) selected = selected.Parent;
                if (selected != null) tree.SelectedNode = selected;
            }
            if (saved.Top != null && unique.TryGetValue(saved.Top, out top) && IsBranchVisible(top))
                return top;
            return null;
        }

        internal event Action<string, string> OpenMail;
        internal event Action<string, string> SelectMail;
        internal event Action RefreshRequested;
        internal event Action AttachmentsRequested;
        internal event Action ArchiveRequested;
        internal event Action<ExportRequest> ExportRequested;

        internal Color SelectionBackground
        {
            get
            {
                return tree.BackColor.GetBrightness() < 0.4f
                    ? Color.FromArgb(0x24, 0x4C, 0x67)
                    : Color.FromArgb(0xC5, 0xE3, 0xF7);
            }
        }

        public OutlookPaneControl() : this(SettingsFile.GetPath(SettingsFile.OptionsFileName), ConversationFields.AddinPath)
        {
        }

        internal OutlookPaneControl(string optionsPath, string addinOrderPath = null)
        {
            this.optionsPath = optionsPath;
            this.addinOrderPath = addinOrderPath;
            optionsPoll.Tick += delegate { RefreshFieldOrder(); };
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            AccessibleName = "Дерево переписки Outlook";
            Font = SystemFonts.MessageBoxFont;
            unreadFont = new Font(Font, FontStyle.Bold);

            content.Controls.Add(tree);
            content.Controls.Add(status);
            ((FlowLayoutSettings)commands.LayoutSettings).WrapContents = true;
            commands.Items.AddRange(new ToolStripItem[] { expand, collapse, refresh,
                new ToolStripSeparator {Name="TreeGroupAttachments"}, attachments,
                new ToolStripSeparator {Name="TreeGroupExport"}, exportMail, exportBranch, exportTree, exportArchive });
            expand.Click += delegate { tree.ExpandAll(); };
            collapse.Click += delegate { tree.CollapseAll(); };
            refresh.Click += delegate { var handler = RefreshRequested; if(handler != null) { CaptureRefreshView(); handler(); } };
            attachments.Click += delegate { var handler = AttachmentsRequested; if(handler != null) handler(); };
            exportMail.Click += delegate{ChooseMessageExport(0);};
            exportBranch.Click += delegate{ChooseMessageExport(1);};
            exportTree.Click += delegate{ChooseMessageExport(2);};
            exportArchive.Click += delegate{var handler=ArchiveRequested;if(handler!=null)handler();};
            tree.AfterSelect += delegate { UpdateExportCommands(); };
            content.Controls.Add(commands);
            Controls.Add(content);

            tree.DrawNode += DrawTreeNode;
            mailMenu.Items.Add(new ToolStripMenuItem("Показать в списке Outlook", null,
                delegate { InvokeMailAction(menuNode, SelectMail); }) { Name = "selectInOutlook" });
            mailMenu.Items.Add(new ToolStripMenuItem("Открыть в отдельном окне", null,
                delegate { InvokeMailAction(menuNode, OpenMail); }) { Name = "openInWindow" });
            tree.NodeMouseClick += delegate(object sender, TreeNodeMouseClickEventArgs args)
            {
                if (args.Button == MouseButtons.Right)
                    ShowMailMenu(args.Node, args.Location);
            };
            tree.MailDoubleClicked += delegate(TreeNode node)
            {
                if (OpenableMessage(node) == null)
                    return;
                tree.SelectedNode = node;
                InvokeMailAction(node, SelectMail);
            };
            tree.PreviewKeyDown += delegate(object sender, PreviewKeyDownEventArgs args)
            {
                if (args.KeyData == Keys.Enter || IsMenuKey(args.KeyData))
                    args.IsInputKey = true;
            };
            tree.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                {
                    args.Handled = true;
                    args.SuppressKeyPress = true;
                    InvokeMailAction(tree.SelectedNode, OpenMail);
                }
                else if (IsMenuKey(args.KeyData))
                {
                    args.SuppressKeyPress = true;
                    TreeNode node = tree.SelectedNode;
                    if (node != null && node.IsVisible)
                    {
                        Rectangle row = node.Bounds;
                        int left = Math.Max(0, Math.Min(tree.ClientSize.Width - 1, row.Left));
                        ShowMailMenu(node, new Point(left, row.Bottom));
                    }
                }
            };
            UpdateInset();
            ApplySystemColors();
            SetStatus("Выделите письмо или встречу в Outlook.");
        }

        private static ToolStripButton Command(string name, string label)
        {
            return new ToolStripButton { Name=name, Text=label, AccessibleName=label, ToolTipText=label,
                DisplayStyle=ToolStripItemDisplayStyle.Image, ImageTransparentColor=Color.Transparent, Overflow=ToolStripItemOverflow.Never };
        }

        private void UpdateCommandImages()
        {
#if OFFICE_TOOLS_MONO_CHECK
            int size=20;
#else
            int size=Math.Max(16,(int)Math.Round(20*DeviceDpi/96f));
#endif
            commands.ImageScalingSize=new Size(size,size);
            foreach(ToolStripItem button in new ToolStripItem[]{expand,collapse,refresh,attachments,exportMail,exportBranch,exportTree,exportArchive})
            {
                var old=button.Image;
                button.Image=OfficeTools.Unified.RibbonIcons.Render(button.Name,size);
                if(old!=null)old.Dispose();
            }
        }

        internal void SetFieldOrderTracking(bool active)
        {
            optionsPoll.Enabled = active;
            if (active)
            {
                lastOptionsWrite = null;
                RefreshFieldOrder();
            }
        }

        internal void RefreshFieldOrder()
        {
            if (string.IsNullOrEmpty(optionsPath))
                return;

            ConversationField[] next;
            try
            {
                DateTime stamp = File.GetLastWriteTimeUtc(optionsPath);
                DateTime? addinStamp = addinOrderPath == null ? (DateTime?)null : File.GetLastWriteTimeUtc(addinOrderPath);
                if (stamp == lastOptionsWrite && addinStamp == lastAddinOrderWrite)
                    return;
                next = ConversationFields.ReadEffectiveOrder(addinOrderPath, ConversationFields.ReadSavedOrder(optionsPath));
                lastAddinOrderWrite = addinStamp;
                lastOptionsWrite = stamp;
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error) && !(error is DecoderFallbackException))
                    throw;
                return;
            }

            if (fieldOrder.SequenceEqual(next))
                return;

            fieldOrder = next;
            tree.BeginUpdate();
            try
            {
                foreach (TreeNode node in nodes.Values)
                {
                    var message = (PaneMessage)node.Tag;
                    node.Text = DescribeMessage(message);
                    node.ToolTipText = MessageTip(message, node.Text);
                }
            }
            finally
            {
                tree.EndUpdate();
            }
        }

        internal void SetDockPosition(int position)
        {
            dockPosition = position;
            UpdateInset();
        }

        private void UpdateInset()
        {
            #if OFFICE_TOOLS_MONO_CHECK
            int gap = PaneInset;
            #else
            int gap = LogicalToDeviceUnits(PaneInset);
            #endif
            switch (dockPosition)
            {
                case DockLeft: Padding = new Padding(0, 0, gap, 0); break;
                case DockTop: Padding = new Padding(0, 0, 0, gap); break;
                case DockRight: Padding = new Padding(gap, 0, 0, 0); break;
                default: Padding = new Padding(0, gap, 0, 0); break;
            }
            Invalidate();
        }

        internal void SetStatus(string text)
        {
            refreshView = null;
            ShowConversation(null, text ?? "");
        }

        internal void SetConversation(PaneConversation value)
        {
            string statusText = value == null ? "" : value.Status ?? "";
            if (statusText.Length == 0)
            {
                if (value == null || value.Nodes.Length == 0)
                    statusText = "Переписка не найдена.";
                else if (value.IsPartial)
                    statusText = "Outlook не подтвердил полноту переписки.";
            }
            if (HasRefreshView && (value == null || value.Nodes.Length == 0))
            {
                FailRefresh(statusText.Length == 0 ? "Не удалось обновить переписку." : statusText);
                return;
            }
            ShowConversation(value, statusText);
        }

        private void ShowConversation(PaneConversation value, string statusText)
        {
            mailMenu.Close();
            menuNode = null;
            conversationStatusText = statusText;
            exportPartial=value!=null&&value.IsPartial;
            ShowNavigationError(null);
            RefreshView saved = refreshView;
            refreshView = null;
            TreeNode restoredTop = null;
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                nodes.Clear();
                if (value != null)
                {
                    var ordered = new List<TreeNode>(value.Nodes.Length);
                    foreach (PaneMessage message in value.Nodes)
                    {
                        if (nodes.ContainsKey(message.Id))
                            continue;
                        int icon = ImageFor(message);
                        string description = DescribeMessage(message);
                        var node = new TreeNode(description)
                        {
                            Name = message.Id.ToString(CultureInfo.InvariantCulture), Tag = message,
                            ImageIndex = icon, SelectedImageIndex = icon,
                            NodeFont = message.IsUnread ? unreadFont : null,
                            ToolTipText = MessageTip(message, description)
                        };
                        nodes.Add(message.Id, node);
                        ordered.Add(node);
                    }
                    // The provider can return an original after its reply.
                    foreach (TreeNode node in ordered)
                    {
                        var message = (PaneMessage)node.Tag;
                        TreeNode parent;
                        if (message.ParentId.HasValue && nodes.TryGetValue(message.ParentId.Value, out parent) &&
                            !WouldCreateCycle(node, parent))
                            parent.Nodes.Add(node);
                        else
                            tree.Nodes.Add(node);
                    }
                    tree.Visible = nodes.Count > 0;
                    TreeNode selected;
                    if (saved != null)
                        restoredTop = RestoreRefreshView(saved);
                    else if (value.SelectedId.HasValue && nodes.TryGetValue(value.SelectedId.Value, out selected))
                        SelectNode(selected);
                }
            }
            finally
            {
                tree.EndUpdate();
            }
            tree.Visible = nodes.Count > 0;
            expand.Enabled = collapse.Enabled = attachments.Enabled = nodes.Count > 0;
            UpdateExportCommands();
            if (restoredTop != null && tree.IsHandleCreated) tree.TopNode = restoredTop;
            if (saved == null && tree.IsHandleCreated)
                SendMessage(tree.Handle, WmHorizontalScroll, new IntPtr(ScrollLeft), IntPtr.Zero);
        }

        private void UpdateExportCommands()
        {
            exportMail.Enabled = exportBranch.Enabled = tree.SelectedNode != null && nodes.Count > 0;
            exportTree.Enabled = exportArchive.Enabled = nodes.Count > 0;
        }

        private static IEnumerable<PaneMessage> Branch(TreeNode node)
        {
            if(node==null)yield break;
            var message=node.Tag as PaneMessage;if(message!=null)yield return message;
            foreach(TreeNode child in node.Nodes)foreach(var m in Branch(child))yield return m;
        }
        private void ChooseMessageExport(int scope)
        {
            var handler=ExportRequested;if(handler==null)return;
            IEnumerable<PaneMessage> selected;
            if(scope==2)selected=nodes.Values.Select(n=>n.Tag as PaneMessage);
            else if(scope==1)selected=Branch(tree.SelectedNode);
            else selected=new[]{tree.SelectedNode==null?null:tree.SelectedNode.Tag as PaneMessage};
            var requested=selected.Where(m=>m!=null).OrderBy(m=>m.Date).ToArray();
            var records=ExportUi.MessageRecords(requested);
            var request=ExportUi.Choose(this,records,false,exportPartial||records.Length!=requested.Length);
            if(request!=null)handler(request);
        }
        internal void ShowArchive(PaneConversation conversation)
        {
            var records=ExportUi.ArchiveRecords(conversation);
            var request=ExportUi.Choose(this,records,true,conversation.IsPartial||conversation.AttachmentsPartial||records.Length!=conversation.Nodes.Length+conversation.Attachments.Length,true);
            var handler=ExportRequested;if(request!=null&&handler!=null)handler(request);
        }
        internal void ShowAttachments(PaneConversation conversation)
        {
            using(var dialog=new AttachmentRegistry(conversation))
            {
                if(dialog.ShowDialog(this)==DialogResult.OK)
                {
                    if(dialog.Export!=null){var handler=ExportRequested;if(handler!=null)handler(dialog.Export);}
                    else if(dialog.Source!=null){var handler=OpenMail;if(handler!=null)handler(dialog.Source.EntryId,dialog.Source.StoreId);}
                }
            }
        }

        private static bool WouldCreateCycle(TreeNode node, TreeNode parent)
        {
            for (TreeNode ancestor = parent; ancestor != null; ancestor = ancestor.Parent)
                if (ReferenceEquals(node, ancestor))
                    return true;
            return false;
        }

        private void SelectNode(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                ancestor.Expand();
            tree.SelectedNode = node;
            node.EnsureVisible();
        }

        internal void ShowNavigationError(string message)
        {
            string text = string.IsNullOrEmpty(message) ? conversationStatusText ?? "" : message;
            status.Text = text;
            status.Visible = text.Length > 0;
            tips.SetToolTip(status, text);
        }

        private static bool IsMenuKey(Keys key)
        {
            return key == Keys.Apps || key == (Keys.Shift | Keys.F10);
        }

        private void ShowMailMenu(TreeNode node, Point location)
        {
            if (OpenableMessage(node) == null)
                return;

            menuNode = node;
            mailMenu.Show(tree, location);
        }

        private static void InvokeMailAction(TreeNode node, Action<string, string> handler)
        {
            var message = OpenableMessage(node);
            if (handler != null && message != null)
                handler(message.EntryId, message.StoreId);
        }

        private static PaneMessage OpenableMessage(TreeNode node)
        {
            var message = node == null ? null : node.Tag as PaneMessage;
            return message != null && !string.IsNullOrEmpty(message.EntryId) && !string.IsNullOrEmpty(message.StoreId)
                ? message : null;
        }

        private static int ImageFor(PaneMessage message)
        {
            int meetingImage = ConversationMeeting.ImageIndex(message.MeetingStatus);
            if (meetingImage != 0)
                return meetingImage;
            int direction=message.Direction==PaneDirection.Incoming?(message.IsUnread?Incoming:IncomingRead):
                message.Direction==PaneDirection.Outgoing?(message.IsReadConfirmed?ReadConfirmed:message.IsDeliveryConfirmed?Delivered:Outgoing):NeutralEnvelope;
            return direction;
        }

        private string DescribeMessage(PaneMessage message)
        {
            return ConversationFields.Format(fieldOrder, message.Sender, message.Date, message.Subject, message.Folder);
        }

        private static string MessageTip(PaneMessage message, string description)
        {
            var parts = new List<string>();
            string meeting = ConversationMeeting.Describe(message.MeetingStatus);
            if (meeting.Length > 0)
                parts.Add(meeting);
            if (message.Direction == PaneDirection.Incoming)
                parts.Add(message.IsUnread ? "Входящее, не прочитано" : "Входящее, прочитано");
            else if (message.Direction == PaneDirection.Outgoing)
                parts.Add(meeting.Length == 0 && message.IsReadConfirmed
                    ? "Исходящее, прочтение подтверждено" : message.IsDeliveryConfirmed
                        ? "Исходящее, доставка подтверждена" : "Исходящее, нет подтверждения доставки");
            else if (meeting.Length == 0)
                parts.Add("Направление письма не определено");
            if (message.IsUnread && message.Direction != PaneDirection.Incoming)
                parts.Add("Непрочитанное");
            if (message.ParentInferred)
                parts.Add("Вероятная связь с исходным письмом");
            parts.Add(description);
            return string.Join(" · ", parts);
        }

        private void DrawTreeNode(object sender, DrawTreeNodeEventArgs args)
        {
            if (SystemInformation.HighContrast || args.Node != tree.SelectedNode || args.Bounds.Width <= 0 ||
                args.Bounds.Height <= 0)
            {
                args.DrawDefault = true;
                return;
            }

            Color background = SelectionBackground;
            using (var fill = new SolidBrush(background))
                args.Graphics.FillRectangle(fill, args.Bounds);
            Color ink = tree.ForeColor;
            TextRenderer.DrawText(args.Graphics, args.Node.Text, args.Node.NodeFont ?? tree.Font, args.Bounds, ink,
                TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine |
                TextFormatFlags.VerticalCenter | TextFormatFlags.PreserveGraphicsClipping);
            if (tree.Focused)
                ControlPaint.DrawFocusRectangle(args.Graphics, args.Bounds, ink, background);
        }

        #if !OFFICE_TOOLS_MONO_CHECK
        protected override void OnDpiChangedAfterParent(EventArgs args)
        {
            base.OnDpiChangedAfterParent(args);
            if(commands != null) UpdateCommandImages();
            UpdateInset();
            if (tree != null)
                UpdateIcons();
        }

        #endif
        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (tree != null)
                ApplySystemColors();
        }

        private void ApplySystemColors()
        {
            BackColor = content.BackColor = tree.BackColor = SystemColors.Window;
            ForeColor = tree.ForeColor = SystemColors.WindowText;
            commands.BackColor=SystemColors.Window;
            commands.ForeColor=SystemColors.WindowText;
            UpdateCommandImages();
            UpdateIcons();
            Invalidate();
        }

        private void UpdateIcons()
        {
            #if OFFICE_TOOLS_MONO_CHECK
            float scale = 1f;
            #else
            float scale = DeviceDpi / 96f;
            #endif
            var size = new Size((int)Math.Round(IconWidth * scale), (int)Math.Round(IconHeight * scale));
            tree.Indent = (int)Math.Round(18 * scale);
            tree.ItemHeight = Math.Max(tree.Font.Height + 4, (int)Math.Round(24 * scale));
            bool highContrast = SystemInformation.HighContrast;
            bool dark = tree.BackColor.GetBrightness() < 0.4f;
            Color incoming = highContrast ? tree.ForeColor : dark ? Color.FromArgb(104, 239, 254) : Color.FromArgb(35,124,158);
            Color outgoing = highContrast ? tree.ForeColor : dark ? Color.FromArgb(116,218,162) : Color.FromArgb(54,132,90);
            Color confirmed = highContrast ? tree.ForeColor : dark ? Color.FromArgb(93, 219, 145) : Color.FromArgb(17, 129, 63);
            Color declined = highContrast ? tree.ForeColor : dark ? Color.FromArgb(255, 139, 137) : Color.FromArgb(179, 46, 49);
            var next = new ImageList { ColorDepth = ColorDepth.Depth32Bit, ImageSize = size };
            try
            {
                using (var strip = new Bitmap(MessageGlyphCount * size.Width, size.Height, PixelFormat.Format32bppArgb))
                using (var graphics = Graphics.FromImage(strip))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.ScaleTransform(size.Width / (float)IconWidth, size.Height / (float)IconHeight);
                    for(int i=0;i<4;i++)DrawMessageGlyph(graphics,i,i,tree.ForeColor,incoming,outgoing,confirmed);
                    DrawMessageGlyph(graphics, IncomingRead, IncomingRead, tree.ForeColor, incoming, outgoing, confirmed);
                    DrawMessageGlyph(graphics, Delivered, Delivered, tree.ForeColor, incoming, outgoing, confirmed);
                    ConversationMeeting.DrawGlyphs(graphics, tree.ForeColor, confirmed, declined);
                    // Force creation of the native list so it copies pixels before the bitmap is disposed.
                    if (next.Handle != IntPtr.Zero)
                        next.Images.AddStrip(strip);
                }
                tree.ImageList = next;
            }
            catch
            {
                next.Dispose();
                throw;
            }
            if (icons != null)
                icons.Dispose();
            icons = next;
        }

        private static void DrawMessageGlyph(Graphics g,int index,int direction,Color ink,Color incoming,Color outgoing,Color confirmed)
        {
            var state=g.Save();
            g.TranslateTransform(index*IconWidth,0);
            using(var pen=GlyphPen(direction==IncomingRead?confirmed:direction==Incoming?incoming:direction>=Outgoing?outgoing:ink))
            {
                if(direction>=Outgoing && direction!=IncomingRead){
                    // Outgoing: contour paper plane.
                    g.DrawLines(pen,new[]{new PointF(2,7),new PointF(16,2),new PointF(11,16),new PointF(8,10),new PointF(2,7)});
                    g.DrawLine(pen,8,10,16,2);
                }else{
                    // Incoming: contour envelope; unknown remains neutral gray.
                    if (direction == IncomingRead)
                    {
                        g.DrawLines(pen, new[] { new Point(5, 9), new Point(5, 2),
                            new Point(15, 2), new Point(15, 9) });
                        g.DrawLine(pen, 8, 5, 12, 5);
                    }
                    g.DrawLines(pen, new[] { new Point(2, 7), new Point(2, 16),
                        new Point(18, 16), new Point(18, 7), new Point(10, 12), new Point(2, 7) });
                    // Unread mail is a closed envelope, with a top edge above the V-fold.
                    if (direction == Incoming)
                        g.DrawLine(pen, 2, 7, 18, 7);
                }
                if(direction==ReadConfirmed || direction==Delivered){
                    pen.Color=confirmed;
                    float x=18;
                    float y=9;
                    g.DrawLines(pen,new[]{new PointF(x,y),new PointF(x+2,y+2),new PointF(x+5,y-3)});
                    if (direction==ReadConfirmed) g.DrawLines(pen,new[]{new PointF(x+4,y),new PointF(x+6,y+2),new PointF(x+9,y-3)});
                }
            }
            g.Restore(state);
        }

        private static Pen GlyphPen(Color color)
        {
            return new Pen(color, 1.15f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) foreach(ToolStripItem button in new ToolStripItem[]{expand,collapse,refresh,attachments,exportMail,exportBranch,exportTree,exportArchive}) { var image=button.Image;button.Image=null;if(image!=null)image.Dispose(); }
            base.Dispose(disposing);
            if (disposing)
            {
                optionsPoll.Dispose();
                mailMenu.Dispose();
                if (icons != null)
                    icons.Dispose();
                tips.Dispose();
                if (unreadFont != null)
                    unreadFont.Dispose();
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);
    }

    internal sealed class ConversationTreeView : TreeView
    {
        private const int WmLeftButtonDoubleClick = 0x0203;
        private const int WmLeftButtonUp = 0x0202;
        private TreeNode pendingMail;
        internal event Action<TreeNode> MailDoubleClicked;

        private TreeViewHitTestInfo HitAt(IntPtr coordinates)
        {
            long position = coordinates.ToInt64();
            return HitTest(unchecked((short)position), unchecked((short)(position >> 16)));
        }

        private static bool IsMailHit(TreeViewHitTestInfo hit)
        {
            return hit.Node != null &&
                (hit.Location & (TreeViewHitTestLocations.Label | TreeViewHitTestLocations.Image)) != 0;
        }

        protected override void OnMouseCaptureChanged(EventArgs e)
        {
            if (!Capture) pendingMail = null;
            base.OnMouseCaptureChanged(e);
        }

        protected override void WndProc(ref Message message)
        {
            if (message.Msg == WmLeftButtonDoubleClick)
            {
                var hit = HitAt(message.LParam);
                // Do not pass a message-row double-click to native TVM expansion.
                // Wait for the second button release before transferring keyboard focus.
                if (IsMailHit(hit))
                {
                    pendingMail = hit.Node;
                    Capture = true;
                    return;
                }
            }
            if (message.Msg == WmLeftButtonUp && pendingMail != null)
            {
                var node = pendingMail;
                pendingMail = null;
                Capture = false;
                var hit = HitAt(message.LParam);
                var handler = MailDoubleClicked;
                if (handler != null && node.TreeView == this && IsMailHit(hit) && hit.Node == node)
                    handler(node);
                return;
            }
            base.WndProc(ref message);
        }
    }
}
