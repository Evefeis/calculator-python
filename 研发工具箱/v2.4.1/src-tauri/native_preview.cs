// Read-only Windows Shell preview host. Office/WPS owns workbook rendering.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace ToolboxPreview {
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)] public struct Point { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] public struct Msg { public IntPtr Window; public uint Message; public UIntPtr WParam; public IntPtr LParam; public uint Time; public Point Point; public uint Private; }
    [StructLayout(LayoutKind.Sequential)] public struct FrameInfo { public IntPtr Accelerator; public uint Entries; }
    [ComImport, Guid("8895b1c6-b41f-4c1c-a562-0d564250836f"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPreviewHandler {
        void SetWindow(IntPtr window, ref Rect rect);
        void SetRect(ref Rect rect);
        void DoPreview();
        void Unload();
        void SetFocus();
        void QueryFocus(out IntPtr window);
        [PreserveSig] int TranslateAccelerator(ref Msg msg);
    }
    [ComImport, Guid("b7d14566-0509-4cce-a71f-0a554233bd9b"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IInitializeWithFile { void Initialize([MarshalAs(UnmanagedType.LPWStr)] string path, uint mode); }
    [ComImport, Guid("b824b49d-22ac-4161-ac8a-9916e8fa3f7f"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IInitializeWithStream { void Initialize(IStream stream, uint mode); }
    [ComImport, Guid("7f73be3f-fb79-493c-a6c7-7ee14e245841"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IInitializeWithItem { void Initialize([MarshalAs(UnmanagedType.IUnknown)] object item, uint mode); }
    [ComImport, Guid("fc4801a3-2ba9-11cf-a229-00aa003d7352"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IObjectWithSite {
        void SetSite([MarshalAs(UnmanagedType.IUnknown)] object site);
        void GetSite(ref Guid iid, out IntPtr site);
    }
    [ComVisible(true), Guid("fec87aaf-35f9-447a-adb7-20234491401a"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPreviewHandlerFrame {
        [PreserveSig] int GetWindowContext(out FrameInfo info);
        [PreserveSig] int TranslateAccelerator(ref Msg msg);
    }
    public sealed class Layout {
        public int x { get; set; } public int y { get; set; } public int width { get; set; } public int height { get; set; }
        public int clipX { get; set; } public int clipY { get; set; } public int clipWidth { get; set; } public int clipHeight { get; set; } public bool visible { get; set; }
    }
    public sealed class Manifest {
        public string[] files { get; set; } public string selected { get; set; }
        public bool embedded { get; set; } public long parent { get; set; }
        public Layout layout { get; set; } public bool shutdown { get; set; }
        public long revision { get; set; }
        public bool directLayout { get; set; }
        public bool slotLayout { get; set; }
    }
    public sealed class FileEntry {
        public string Path;
        public override string ToString() { return System.IO.Path.GetFileName(Path); }
    }
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class PreviewWindow : Form, IPreviewHandlerFrame {
        const string HandlerKey = "ShellEx\\{8895b1c6-b41f-4c1c-a562-0d564250836f}";
        readonly ListBox files = new ListBox();
        readonly Panel surface = new Panel();
        readonly Label status = new Label();
        readonly Label error = new Label();
        object instance;
        object shellItem;
        IStream stream;
        IPreviewHandler handler;
        public bool LoadedPreview;
        public string Failure = "";
        public string HandlerId = "";
        bool embedded;
        IntPtr embeddedParent;
        string embeddedPath;
        long embeddedRevision = -1;
        bool initialLayoutApplied;
        Timer layoutTimer;
        Timer sizeTimer;
        int previewWidth = -1, previewHeight = -1, sizeSettles;
        public string StatePath;
        readonly JavaScriptSerializer serializer = new JavaScriptSerializer();
        const int ReloadPreview = 0x8001;
        [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr window, out Rect rect);
        [DllImport("user32.dll")] static extern IntPtr SetParent(IntPtr child, IntPtr parent);
        [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr child);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr window, int command);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")] static extern int GetWindowLong(IntPtr window, int index);
        [DllImport("user32.dll")] static extern int SetWindowLong(IntPtr window, int index, int value);
        [DllImport("gdi32.dll")] static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("user32.dll")] static extern int SetWindowRgn(IntPtr window, IntPtr region, bool redraw);
        [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr obj);

        [DllImport("ole32.dll", PreserveSig = false)]
        static extern void CoCreateInstance(ref Guid clsid, IntPtr outer, uint context, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        static extern void SHCreateStreamOnFileEx(string path, uint mode, uint attributes, [MarshalAs(UnmanagedType.Bool)] bool create, IStream template, out IStream result);
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        static extern void SHCreateItemFromParsingName(string path, IntPtr context, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);

        public PreviewWindow(Manifest manifest) {
            if (manifest.embedded) {
                embedded = true;
                embeddedParent = new IntPtr(manifest.parent);
                TopLevel = false;
                FormBorderStyle = FormBorderStyle.None;
                ShowInTaskbar = false;
                AutoScaleMode = AutoScaleMode.None;
                MinimumSize = Size.Empty;
                BackColor = Color.White;
                surface.Dock = DockStyle.Fill;
                error.Dock = DockStyle.Fill;
                error.TextAlign = ContentAlignment.MiddleCenter;
                error.Padding = new Padding(20);
                error.Visible = false;
                surface.Controls.Add(error);
                Controls.Add(surface);
                surface.Resize += delegate { sizeSettles = 2; };
                sizeTimer = new Timer { Interval = 45 };
                sizeTimer.Tick += delegate {
                    if (!LoadedPreview || handler == null) return;
                    Rect bounds = BoundsRect();
                    if (bounds.Right != previewWidth || bounds.Bottom != previewHeight) sizeSettles = 3;
                    if (sizeSettles > 0) ResizePreview();
                };
                sizeTimer.Start();
                FormClosed += delegate {
                    if (sizeTimer != null) sizeTimer.Dispose();
                    if (layoutTimer != null) layoutTimer.Dispose();
                    ReleasePreview();
                    if (StatePath != null) try { File.Delete(StatePath); } catch { }
                    if (StatePath != null) try { File.Delete(StatePath + ".hwnd"); } catch { }
                };
                Shown += delegate {
                    if (!ReadState()) ApplyEmbedded(manifest);
                };
                layoutTimer = new Timer { Interval = manifest.slotLayout ? 500 : 100 };
                layoutTimer.Tick += delegate { ReadState(); };
                layoutTimer.Start();
                return;
            }
            Text = "研发工具箱 · Excel / WPS 原样预览";
            Size = new Size(1240, 820);
            MinimumSize = new Size(800, 500);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = Color.White;
            var split = new SplitContainer { Dock = DockStyle.Fill, SplitterWidth = 6, FixedPanel = FixedPanel.Panel1 };
            split.Size = ClientSize;
            split.SplitterDistance = 240;
            split.Panel1MinSize = 160;
            split.Panel2MinSize = 300;
            files.Dock = DockStyle.Fill;
            files.BorderStyle = BorderStyle.None;
            files.IntegralHeight = false;
            files.ItemHeight = 27;
            files.HorizontalScrollbar = true;
            var caption = new Label { Text = "本次输出文件", Dock = DockStyle.Top, Height = 34, Padding = new Padding(10, 8, 0, 0) };
            split.Panel1.Controls.Add(files);
            split.Panel1.Controls.Add(caption);
            surface.Dock = DockStyle.Fill;
            error.Dock = DockStyle.Fill;
            error.TextAlign = ContentAlignment.MiddleCenter;
            error.Padding = new Padding(30);
            error.Visible = false;
            surface.Controls.Add(error);
            split.Panel2.Controls.Add(surface);
            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 39, Padding = new Padding(6, 3, 0, 0) };
            var open = new Button { Text = "用 Excel / WPS 打开", AutoSize = true };
            var locate = new Button { Text = "定位文件", AutoSize = true };
            open.Click += delegate { Launch(false); };
            locate.Click += delegate { Launch(true); };
            toolbar.Controls.Add(open);
            toolbar.Controls.Add(locate);
            status.Dock = DockStyle.Bottom;
            status.Height = 30;
            status.Padding = new Padding(10, 6, 0, 0);
            status.AutoEllipsis = true;
            Controls.Add(split);
            Controls.Add(toolbar);
            Controls.Add(status);
            foreach (string path in manifest.files ?? new string[0]) files.Items.Add(new FileEntry { Path = path });
            files.SelectedIndexChanged += delegate { LoadSelected(); };
            surface.Resize += delegate { sizeSettles = 3; ResizePreview(); };
            FormClosed += delegate { ReleasePreview(); };
            Shown += delegate {
                int index = 0;
                for (int i = 0; i < files.Items.Count; i++) if (((FileEntry)files.Items[i]).Path == manifest.selected) index = i;
                if (files.Items.Count > 0) files.SelectedIndex = index;
            };
        }
        public int GetWindowContext(out FrameInfo info) { info = new FrameInfo(); return 0; }
        public int TranslateAccelerator(ref Msg msg) { return 1; }
        public void SelectFile(int index) { files.SelectedIndex = index; }
        protected override void OnHandleCreated(EventArgs e) {
            base.OnHandleCreated(e);
            if (!embedded) return;
            int style = GetWindowLong(Handle, -16);
            SetWindowLong(Handle, -16, (style & ~unchecked((int)0x80000000)) | 0x40000000 | 0x04000000);
            SetParent(Handle, embeddedParent);
        }
        bool ReadState() {
            if (!IsWindow(embeddedParent)) { Close(); return true; }
            if (StatePath == null) return false;
            try {
                using (var input = new FileStream(StatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var reader = new StreamReader(input)) {
                    var state = serializer.Deserialize<Manifest>(reader.ReadToEnd());
                    if (state == null) return false;
                    ApplyEmbedded(state);
                    return true;
                }
            } catch (IOException) { return false; }
              catch (ArgumentException) { return false; }
              catch (InvalidOperationException) { return false; }
        }
        protected override void WndProc(ref Message message) {
            if (embedded && message.Msg == ReloadPreview) {
                ReadState();
                return;
            }
            base.WndProc(ref message);
        }
        public void ApplyEmbedded(Manifest state) {
            if (state.shutdown || !IsWindow(embeddedParent)) { Close(); return; }
            var layout = state.layout;
            if (state.slotLayout && !initialLayoutApplied) {
                if (layout == null) return;
                SetWindowPos(Handle, IntPtr.Zero, 0, 0, Math.Max(1, layout.width), Math.Max(1, layout.height), 0x0010);
                ShowWindow(Handle, 5);
                File.WriteAllText(StatePath + ".hwnd", Handle.ToInt64().ToString());
                initialLayoutApplied = true;
            } else if (!state.slotLayout && (!state.directLayout || !initialLayoutApplied)) {
            if (layout == null || !layout.visible || layout.clipWidth <= 0 || layout.clipHeight <= 0) {
                ShowWindow(Handle, 0); return;
            }
            SetWindowPos(Handle, IntPtr.Zero, layout.x, layout.y, Math.Max(1, layout.width), Math.Max(1, layout.height), 0x0010);
            IntPtr region = CreateRectRgn(layout.clipX, layout.clipY, layout.clipX + layout.clipWidth, layout.clipY + layout.clipHeight);
            if (SetWindowRgn(Handle, region, true) == 0) DeleteObject(region);
            ShowWindow(Handle, 5);
            initialLayoutApplied = true;
            if (state.directLayout && StatePath != null) File.WriteAllText(StatePath + ".hwnd", Handle.ToInt64().ToString());
            }
            if ((embeddedPath != state.selected || embeddedRevision != state.revision) && !String.IsNullOrEmpty(state.selected)) {
                embeddedPath = state.selected;
                embeddedRevision = state.revision;
                error.Text = "正在加载原样预览…";
                error.Visible = true;
                error.Update();
                BeginInvoke(new MethodInvoker(LoadSelected));
            }
        }
        public bool IsEmbeddedChild { get { return GetParent(Handle) == embeddedParent && (GetWindowLong(Handle, -16) & 0x40000000) != 0 && (GetWindowLong(Handle, -16) & 0x00C00000) == 0; } }
        static string ReadValue(RegistryKey root, string key) {
            using (var sub = root.OpenSubKey(key)) { return sub == null ? null : sub.GetValue("") as string; }
        }
        static string FindHandler(string path) {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 }) {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view)) {
                    string id = ReadValue(root, ext + "\\" + HandlerKey);
                    if (!String.IsNullOrEmpty(id)) return id;
                    string prog = ReadValue(root, ext);
                    if (!String.IsNullOrEmpty(prog)) id = ReadValue(root, prog + "\\" + HandlerKey);
                    if (!String.IsNullOrEmpty(id)) return id;
                    id = ReadValue(root, "SystemFileAssociations\\" + ext + "\\" + HandlerKey);
                    if (!String.IsNullOrEmpty(id)) return id;
                }
            }
            throw new InvalidOperationException("未找到此类工作簿的系统预览组件。请检查 Office/WPS 的预览组件安装情况。");
        }
        Rect BoundsRect() { Rect rect; GetClientRect(surface.Handle, out rect); return rect; }
        void ResizePreview() {
            if (handler == null || !LoadedPreview) return;
            try {
                Rect rect = BoundsRect();
                handler.SetRect(ref rect);
                previewWidth = rect.Right; previewHeight = rect.Bottom;
                if (sizeSettles > 0) sizeSettles--;
            } catch { sizeSettles = 3; }
        }
        void LoadSelected() {
            ReleasePreview();
            var selected = embedded ? new FileEntry { Path = embeddedPath } : files.SelectedItem as FileEntry;
            if (selected == null) return;
            status.Text = "正在加载原样预览：" + selected.Path;
            UseWaitCursor = true;
            try {
                if (!File.Exists(selected.Path)) throw new FileNotFoundException("结果文件已移动或删除。", selected.Path);
                HandlerId = FindHandler(selected.Path);
                Guid clsid = new Guid(HandlerId), iid = new Guid("00000000-0000-0000-C000-000000000046");
                // CLSCTX_LOCAL_SERVER: keep provider code outside the toolbox process.
                CoCreateInstance(ref clsid, IntPtr.Zero, 4, ref iid, out instance);
                handler = (IPreviewHandler)instance;
                var site = instance as IObjectWithSite;
                if (site != null) site.SetSite(this);
                var withStream = instance as IInitializeWithStream;
                var withFile = instance as IInitializeWithFile;
                var withItem = instance as IInitializeWithItem;
                if (withStream != null) {
                    SHCreateStreamOnFileEx(selected.Path, 0x40, 0x80, false, null, out stream);
                    withStream.Initialize(stream, 0);
                } else if (withFile != null) {
                    withFile.Initialize(selected.Path, 0);
                } else if (withItem != null) {
                    Guid itemId = new Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe");
                    SHCreateItemFromParsingName(selected.Path, IntPtr.Zero, ref itemId, out shellItem);
                    withItem.Initialize(shellItem, 0);
                } else throw new InvalidOperationException("此预览组件不支持工作簿初始化。");
                Rect rect = BoundsRect();
                handler.SetWindow(surface.Handle, ref rect);
                handler.DoPreview();
                error.Visible = false;
                LoadedPreview = true;
                previewWidth = -1; previewHeight = -1; sizeSettles = 3;
                ResizePreview();
                Failure = "";
                status.Text = "原样预览 · " + selected.Path;
                Text = Path.GetFileName(selected.Path) + " · 研发工具箱原样预览";
            } catch (Exception ex) {
                Failure = ex.Message + " (0x" + ex.HResult.ToString("X8") + ")";
                ReleasePreview();
                error.Text = "系统预览组件无法显示此文件。\n\n" + Failure + "\n\n可切回数据预览继续核对。";
                error.Visible = true;
                status.Text = "原样预览不可用 · " + selected.Path;
            } finally { UseWaitCursor = false; }
        }
        void Launch(bool locate) {
            var file = files.SelectedItem as FileEntry;
            if (file == null) return;
            try {
                if (locate) System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + file.Path + "\"");
                else System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(file.Path) { UseShellExecute = true });
            } catch (Exception ex) { MessageBox.Show(this, ex.Message, "打开失败"); }
        }
        void ReleasePreview() {
            LoadedPreview = false;
            if (handler != null) { try { handler.Unload(); } catch { } }
            handler = null;
            if (instance != null) {
                try { var site = instance as IObjectWithSite; if (site != null) site.SetSite(null); } catch { }
                try { Marshal.FinalReleaseComObject(instance); } catch { }
                instance = null;
            }
            if (stream != null) { try { Marshal.FinalReleaseComObject(stream); } catch { } stream = null; }
            if (shellItem != null) { try { Marshal.FinalReleaseComObject(shellItem); } catch { } shellItem = null; }
        }
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumChild callback, IntPtr data);
        delegate bool EnumChild(IntPtr window, IntPtr data);
        public int ChildWindows() { int count = 0; EnumChildWindows(surface.Handle, delegate(IntPtr w, IntPtr d) { count++; return true; }, IntPtr.Zero); return count; }
    }
    static class Program {
        [DllImport("user32.dll")] static extern bool SetProcessDpiAwarenessContext(IntPtr context);
        [STAThread] static int Main(string[] args) {
            string manifestPath = args.Length == 1 ? args[0] : null;
            bool embeddedProbe = args.Length >= 3 && args[0] == "--embed-probe";
            bool probe = args.Length >= 3 && (args[0] == "--probe" || embeddedProbe);
            try {
                try { SetProcessDpiAwarenessContext(new IntPtr(-4)); } catch { }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.OleRequired();
                Manifest manifest = probe ? new Manifest { files = args.Length > 3 ? new[] { args[1], args[3] } : new[] { args[1] }, selected = args[1] }
                    : new JavaScriptSerializer().Deserialize<Manifest>(File.ReadAllText(manifestPath));
                if (embeddedProbe) {
                    using (var parent = new Form { Opacity = 0, ShowInTaskbar = false, Size = new Size(1000, 750) }) {
                        manifest.embedded = true; manifest.parent = parent.Handle.ToInt64();
                        manifest.layout = new Layout { x = 20, y = 40, width = 700, height = 500, clipX = 0, clipY = 50, clipWidth = 650, clipHeight = 400, visible = true };
                        using (var child = new PreviewWindow(manifest)) {
                            int stage = 0;
                            var timer = new Timer { Interval = 2500 };
                            parent.Shown += delegate { child.Show(); timer.Start(); };
                            timer.Tick += delegate {
                                if (stage++ == 0) { manifest.layout.visible = false; child.ApplyEmbedded(manifest); return; }
                                if (stage == 2) {
                                    manifest.layout.visible = true; manifest.layout.width = 600;
                                    if (args.Length > 3) manifest.selected = args[3];
                                    child.ApplyEmbedded(manifest); return;
                                }
                                File.WriteAllText(args[2], new JavaScriptSerializer().Serialize(new { loaded = child.LoadedPreview, embedded = child.IsEmbeddedChild, children = child.ChildWindows(), error = child.Failure }));
                                timer.Stop(); child.Close(); parent.Close();
                            };
                            Application.Run(parent);
                            timer.Dispose();
                        }
                    }
                    return 0;
                }
                using (var window = new PreviewWindow(manifest)) {
                    if (manifest.embedded) window.StatePath = manifestPath;
                    Timer timer = null;
                    if (probe) {
                        int probeStage = 0;
                        window.Opacity = 0;
                        window.ShowInTaskbar = false;
                        timer = new Timer { Interval = 3000 };
                        timer.Tick += delegate {
                            if (probeStage == 0 && manifest.files.Length > 1) {
                                probeStage++;
                                window.SelectFile(1);
                                window.Size = new Size(960, 640);
                                return;
                            }
                            File.WriteAllText(args[2], new JavaScriptSerializer().Serialize(new { loaded = window.LoadedPreview, handler = window.HandlerId, children = window.ChildWindows(), error = window.Failure }));
                            timer.Stop(); window.Close();
                        };
                        timer.Start();
                    }
                    Application.Run(window);
                    if (timer != null) timer.Dispose();
                }
                return 0;
            } catch (Exception ex) {
                if (probe) File.WriteAllText(args[2], new JavaScriptSerializer().Serialize(new { loaded = false, error = ex.ToString() }));
                else MessageBox.Show(ex.Message, "无法启动原样预览");
                return 1;
            }
        }
    }
}
