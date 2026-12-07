using System;
using System.IO;
using System.Text;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Globalization;

namespace PptFigureExporter {
    internal static class L {
        public static bool Chinese { get; set; }
        public static string Text(string english, string chinese) { return Chinese ? chinese : english; }
    }

    public sealed class SlideImage : IDisposable {
        public Bitmap Bitmap;
        public int SlideCount;
        public double WidthPoints, HeightPoints;
        public void Dispose() { if (Bitmap != null) { Bitmap.Dispose(); Bitmap = null; } }
    }

    public static class Engine {
        public const long MaxPixels = 80000000;
        public static Size PixelSize(double widthPoints, double heightPoints, int dpi) {
            if (dpi < 72 || dpi > 2400) throw new ArgumentException(L.Text("Enter a DPI between 72 and 2400.", "DPI 应在 72 到 2400 之间。"));
            int w = checked((int)Math.Round(widthPoints / 72.0 * dpi));
            int h = checked((int)Math.Round(heightPoints / 72.0 * dpi));
            if (w < 1 || h < 1) throw new ArgumentException(L.Text("The slide has invalid dimensions.", "幻灯片尺寸无效。"));
            if ((long)w * h > MaxPixels) {
                int limit = (int)Math.Floor(Math.Sqrt(MaxPixels / ((widthPoints / 72.0) * (heightPoints / 72.0))));
                throw new ArgumentException(L.Text("The full slide exceeds the 80-million-pixel limit. Use ", "这一页在所选 DPI 下超过工具的 8000 万像素上限。请把 DPI 降到 ") + limit + L.Text(" DPI or lower (600 recommended).", " 或更低（建议 600）。"));
            }
            return new Size(w, h);
        }
        static void Release(object o) { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); }

        // Called only on a dedicated STA thread. Open an untitled, read-only copy.
        // Never change application-wide preferences, the source file, or another user's presentation.
        public static SlideImage Render(string path, int page, int dpi, bool preview) {
            if (!File.Exists(path)) throw new FileNotFoundException(L.Text("The PPTX file could not be found.", "找不到 PPTX 文件。"), path);
            if (!String.Equals(Path.GetExtension(path), ".pptx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException(L.Text("Save the presentation as a .pptx file in PowerPoint first.", "请先在 PowerPoint 中另存为 .pptx 格式。"));
            object appObject = null, presentationsObject = null, deckObject = null;
            object slidesObject = null, slideObject = null, setupObject = null;
            bool createdApplication = false;
            string temporaryFile = Path.Combine(Path.GetTempPath(), "ppt-crop-" + Guid.NewGuid().ToString("N") + ".png");
            try {
                try { appObject = Marshal.GetActiveObject("PowerPoint.Application"); }
                catch (COMException) {
                    Type t = Type.GetTypeFromProgID("PowerPoint.Application");
                    if (t == null) throw new InvalidOperationException(L.Text("Microsoft PowerPoint was not found. This app requires the Windows desktop edition.", "未找到 Microsoft PowerPoint。此工具需要 Windows 桌面版 PowerPoint。"));
                    appObject = Activator.CreateInstance(t); createdApplication = true;
                }
                dynamic app = appObject;
                presentationsObject = app.Presentations;
                dynamic presentations = presentationsObject;
                deckObject = presentations.Open(Path.GetFullPath(path), -1, -1, 0);
                dynamic deck = deckObject;
                slidesObject = deck.Slides;
                dynamic slides = slidesObject;
                int count = (int)slides.Count;
                if (page < 1 || page > count) throw new ArgumentException(L.Text("Slide number out of range. This presentation contains ", "页码超出范围。这个 PPT 共 ") + count + L.Text(" slides.", " 页。"));
                setupObject = deck.PageSetup;
                dynamic setup = setupObject;
                double wp = (double)setup.SlideWidth, hp = (double)setup.SlideHeight;
                Size size;
                if (preview) {
                    double scale = 1800.0 / Math.Max(wp, hp);
                    size = new Size(Math.Max(1, (int)Math.Round(wp * scale)), Math.Max(1, (int)Math.Round(hp * scale)));
                } else size = PixelSize(wp, hp, dpi);
                slideObject = slides.Item(page);
                dynamic slide = slideObject;
                slide.Export(temporaryFile, "PNG", size.Width, size.Height);
                Bitmap bitmap;
                using (Bitmap fromFile = new Bitmap(temporaryFile)) {
                    if (fromFile.Width != size.Width || fromFile.Height != size.Height)
                        throw new InvalidOperationException(L.Text("PowerPoint returned dimensions that differ from the requested size. Try a lower DPI.", "PowerPoint 实际导出的像素尺寸与请求不一致（可能是旧版限制）。已停止，未将低清图冒充高 DPI 输出。"));
                    bitmap = fromFile.Clone(new Rectangle(0, 0, fromFile.Width, fromFile.Height), PixelFormat.Format32bppArgb);
                }
                return new SlideImage { Bitmap = bitmap, SlideCount = count, WidthPoints = wp, HeightPoints = hp };
            } finally {
                Release(slideObject); Release(setupObject); Release(slidesObject);
                if (deckObject != null) { try { ((dynamic)deckObject).Close(); } catch { } Release(deckObject); }
                if (createdApplication && appObject != null && presentationsObject != null) {
                    try { if ((int)((dynamic)presentationsObject).Count == 0) ((dynamic)appObject).Quit(); } catch { }
                }
                Release(presentationsObject); Release(appObject);
                try { if (File.Exists(temporaryFile)) File.Delete(temporaryFile); } catch { }
            }
        }

        public static Rectangle CropPixels(RectangleF normalized, Size size) {
            if (normalized.Width <= 0 || normalized.Height <= 0) throw new ArgumentException(L.Text("The crop selection is empty.", "裁剪区域为空。"));
            int l = Math.Max(0, Math.Min(size.Width - 1, (int)Math.Floor(normalized.Left * size.Width + 0.00001)));
            int t = Math.Max(0, Math.Min(size.Height - 1, (int)Math.Floor(normalized.Top * size.Height + 0.00001)));
            int r = Math.Max(l + 1, Math.Min(size.Width, (int)Math.Ceiling(normalized.Right * size.Width - 0.00001)));
            int b = Math.Max(t + 1, Math.Min(size.Height, (int)Math.Ceiling(normalized.Bottom * size.Height - 0.00001)));
            return Rectangle.FromLTRB(l, t, r, b);
        }

        public static Rectangle FindContent(Bitmap bitmap, Rectangle search, int tolerance, int margin) {
            search.Intersect(new Rectangle(Point.Empty, bitmap.Size));
            if (search.IsEmpty) return search;
            Color background;
            if (!TryFindBackground(bitmap, search, tolerance, out background)) return Rectangle.Empty;
            int left = search.Right, top = search.Bottom, right = -1, bottom = -1;
            BitmapData data = bitmap.LockBits(search, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try {
                byte[] row = new byte[search.Width * 4];
                for (int y = 0; y < search.Height; y++) {
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, row.Length);
                    for (int x = 0; x < search.Width; x++) {
                        int k = x * 4;
                        if (row[k + 3] > 10 && (Math.Abs(row[k] - background.B) > tolerance ||
                            Math.Abs(row[k + 1] - background.G) > tolerance || Math.Abs(row[k + 2] - background.R) > tolerance)) {
                            left = Math.Min(left, x + search.X); right = Math.Max(right, x + search.X);
                            top = Math.Min(top, y + search.Y); bottom = Math.Max(bottom, y + search.Y);
                        }
                    }
                }
            } finally { bitmap.UnlockBits(data); }
            if (right < 0) return Rectangle.Empty;
            return Rectangle.FromLTRB(Math.Max(search.Left, left - margin), Math.Max(search.Top, top - margin),
                Math.Min(search.Right, right + 1 + margin), Math.Min(search.Bottom, bottom + 1 + margin));
        }

        static bool TryFindBackground(Bitmap bitmap, Rectangle search, int tolerance, out Color background) {
            const int samplesPerEdge = 64;
            Color[] samples = new Color[samplesPerEdge * 4];
            int[] reds = new int[samples.Length], greens = new int[samples.Length], blues = new int[samples.Length];
            for (int i = 0; i < samplesPerEdge; i++) {
                int x = search.Left + i * (search.Width - 1) / (samplesPerEdge - 1);
                int y = search.Top + i * (search.Height - 1) / (samplesPerEdge - 1);
                samples[4 * i] = bitmap.GetPixel(x, search.Top);
                samples[4 * i + 1] = bitmap.GetPixel(x, search.Bottom - 1);
                samples[4 * i + 2] = bitmap.GetPixel(search.Left, y);
                samples[4 * i + 3] = bitmap.GetPixel(search.Right - 1, y);
            }
            for (int i = 0; i < samples.Length; i++) {
                reds[i] = samples[i].R;
                greens[i] = samples[i].G;
                blues[i] = samples[i].B;
            }
            Array.Sort(reds);
            Array.Sort(greens);
            Array.Sort(blues);
            int middle = samples.Length / 2;
            background = Color.FromArgb(reds[middle], greens[middle], blues[middle]);
            int matching = 0;
            foreach (Color sample in samples) {
                if (sample.A > 10 && Math.Abs(sample.R - background.R) <= tolerance &&
                    Math.Abs(sample.G - background.G) <= tolerance && Math.Abs(sample.B - background.B) <= tolerance) matching++;
            }
            return matching >= samples.Length * 3 / 4;
        }

        public static ImageFormat FormatForPath(string filename) {
            switch (Path.GetExtension(filename).ToLowerInvariant()) {
                case ".png": return ImageFormat.Png;
                case ".tif":
                case ".tiff": return ImageFormat.Tiff;
                case ".jpg":
                case ".jpeg": return ImageFormat.Jpeg;
                case ".bmp": return ImageFormat.Bmp;
                default: throw new ArgumentException(L.Text("Use a PNG, TIFF, JPEG, or BMP extension.", "请选择 PNG、TIFF、JPEG 或 BMP 文件扩展名。"));
            }
        }

        static void WriteImage(Bitmap bitmap, string path, ImageFormat format, int dpi) {
            if (format.Guid == ImageFormat.Jpeg.Guid) {
                ImageCodecInfo jpeg = Array.Find(ImageCodecInfo.GetImageEncoders(), codec => codec.FormatID == ImageFormat.Jpeg.Guid);
                using (EncoderParameters parameters = new EncoderParameters(1)) {
                    parameters.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 95L);
                    bitmap.Save(path, jpeg, parameters);
                }
            } else bitmap.Save(path, format);
            if (format.Guid == ImageFormat.Bmp.Guid) {
                // GDI+ may omit BMP's physical resolution. Set the two DIB pixels/metre fields.
                using (BinaryWriter writer = new BinaryWriter(File.Open(path, FileMode.Open, FileAccess.Write))) {
                    writer.Seek(38, SeekOrigin.Begin);
                    int pixelsPerMetre = (int)Math.Round(dpi / 0.0254);
                    writer.Write(pixelsPerMetre);
                    writer.Write(pixelsPerMetre);
                }
            }
        }

        public static void SaveCrop(Bitmap source, Rectangle crop, int dpi, int padding, string filename) {
            ImageFormat format = FormatForPath(filename);
            crop.Intersect(new Rectangle(Point.Empty, source.Size));
            if (crop.IsEmpty) throw new ArgumentException(L.Text("There is no area to export.", "没有可导出的区域。"));
            if (padding < 0 || padding > 1000) throw new ArgumentException(L.Text("Padding must be between 0 and 1000 pixels.", "留边必须在 0 到 1000 像素之间。"));
            int width = checked(crop.Width + 2 * padding), height = checked(crop.Height + 2 * padding);
            if ((long)width * height > MaxPixels) throw new ArgumentException(L.Text("The image with padding is too large. Reduce DPI or padding.", "加上留边后图像过大，请降低 DPI 或留边。"));
            string target = Path.GetFullPath(filename);
            if (File.Exists(target)) throw new IOException(L.Text("A file with this name already exists. Choose a different name.", "同名文件已存在，请换一个文件名。"));
            string tmp = Path.Combine(Path.GetDirectoryName(target), ".ppt-crop-" + Guid.NewGuid().ToString("N") + ".tmp");
            try {
                using (Bitmap cropped = source.Clone(crop, PixelFormat.Format32bppArgb)) {
                    cropped.SetResolution(dpi, dpi);
                    if (padding == 0) WriteImage(cropped, tmp, format, dpi);
                    else using (Bitmap result = new Bitmap(width, height, PixelFormat.Format32bppArgb)) {
                        result.SetResolution(dpi, dpi);
                        using (Graphics g = Graphics.FromImage(result)) {
                            g.Clear(Color.White); g.CompositingMode = CompositingMode.SourceCopy;
                            g.DrawImageUnscaled(cropped, padding, padding);
                        }
                        WriteImage(result, tmp, format, dpi);
                    }
                }
                using (Image verify = Image.FromFile(tmp)) {
                    if (verify.Width != width || verify.Height != height || Math.Abs(verify.HorizontalResolution - dpi) > 1 || Math.Abs(verify.VerticalResolution - dpi) > 1)
                        throw new IOException(L.Text("The exported dimensions or DPI could not be verified.", "导出文件的尺寸或 DPI 校验失败。"));
                }
                File.Move(tmp, target);
            } finally { if (File.Exists(tmp)) File.Delete(tmp); }
        }

        public static Task<T> StaTask<T>(Func<T> action) {
            TaskCompletionSource<T> completion = new TaskCompletionSource<T>();
            Thread thread = new Thread(delegate() {
                try { completion.SetResult(action()); } catch (Exception ex) { completion.SetException(ex); }
            });
            // Foreground worker finishes its COM cleanup even if the parent window closes.
            thread.SetApartmentState(ApartmentState.STA); thread.Start(); return completion.Task;
        }
    }

    public sealed class CropCanvas : Control {
        public Bitmap Image;
        RectangleF selection = new RectangleF(0, 0, 1, 1);
        public RectangleF Selection { get { return selection; } private set { selection = value; } }
        public event EventHandler SelectionChanged;
        bool dragging, moving;
        int handle = -1;
        PointF start;
        RectangleF initial;
        public CropCanvas() {
            DoubleBuffered = true; ResizeRedraw = true; BackColor = Color.FromArgb(226, 230, 237); TabStop = true;
            SetStyle(ControlStyles.Selectable, true);
        }
        public RectangleF DisplayRect {
            get {
                if (Image == null) return RectangleF.Empty;
                float scale = Math.Min((ClientSize.Width - 32f) / Image.Width, (ClientSize.Height - 32f) / Image.Height);
                scale = Math.Max(0.001f, scale);
                float w = Image.Width * scale, h = Image.Height * scale;
                return new RectangleF((ClientSize.Width - w) / 2, (ClientSize.Height - h) / 2, w, h);
            }
        }
        RectangleF Box { get { RectangleF d = DisplayRect; return new RectangleF(d.Left + Selection.Left * d.Width, d.Top + Selection.Top * d.Height, Selection.Width * d.Width, Selection.Height * d.Height); } }
        PointF[] Handles() {
            RectangleF b = Box; float x = (b.Left + b.Right) / 2, y = (b.Top + b.Bottom) / 2;
            return new PointF[] { new PointF(b.Left,b.Top),new PointF(x,b.Top),new PointF(b.Right,b.Top),new PointF(b.Right,y),new PointF(b.Right,b.Bottom),new PointF(x,b.Bottom),new PointF(b.Left,b.Bottom),new PointF(b.Left,y) };
        }
        public void SetSelection(RectangleF r) { Selection = r; Changed(); }
        void Changed() { Invalidate(); if (SelectionChanged != null) SelectionChanged(this, EventArgs.Empty); }
        PointF Normalized(Point p) { RectangleF d = DisplayRect; return new PointF(Math.Max(0,Math.Min(1,(p.X-d.Left)/d.Width)),Math.Max(0,Math.Min(1,(p.Y-d.Top)/d.Height))); }
        protected override void OnPaint(PaintEventArgs e) {
            base.OnPaint(e);
            if (Image == null) {
                TextRenderer.DrawText(e.Graphics,L.Text("Open or drop a PPTX to preview it", "选择或拖入 PPTX，自动预览"),Font,ClientRectangle,Color.FromArgb(95,108,127),TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter); return;
            }
            RectangleF d = DisplayRect, b = Box;
            e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
            e.Graphics.DrawImage(Image,d);
            using (SolidBrush shade = new SolidBrush(Color.FromArgb(125,25,33,49))) {
                e.Graphics.FillRectangle(shade,d.Left,d.Top,d.Width,Math.Max(0,b.Top-d.Top));
                e.Graphics.FillRectangle(shade,d.Left,b.Bottom,d.Width,Math.Max(0,d.Bottom-b.Bottom));
                e.Graphics.FillRectangle(shade,d.Left,b.Top,Math.Max(0,b.Left-d.Left),b.Height);
                e.Graphics.FillRectangle(shade,b.Right,b.Top,Math.Max(0,d.Right-b.Right),b.Height);
            }
            using(Pen pen = new Pen(Color.FromArgb(36,104,221),2)) {
                e.Graphics.DrawRectangle(pen,b.X,b.Y,b.Width,b.Height);
                foreach (PointF p in Handles()) { e.Graphics.FillRectangle(Brushes.White,p.X-4,p.Y-4,8,8); e.Graphics.DrawRectangle(pen,p.X-4,p.Y-4,8,8); }
            }
        }
        protected override void OnMouseDown(MouseEventArgs e) {
            base.OnMouseDown(e); if(Image == null || e.Button != MouseButtons.Left || !DisplayRect.Contains(e.Location))return;
            Focus(); start=Normalized(e.Location); initial=Selection; handle=-1;
            PointF[] hs=Handles(); for(int i=0;i<hs.Length;i++)if(Math.Abs(e.X-hs[i].X)<8 && Math.Abs(e.Y-hs[i].Y)<8){handle=i;break;}
            moving=handle<0 && Box.Contains(e.Location) && (ModifierKeys & Keys.Shift)==0 && (Selection.Width<0.999f || Selection.Height<0.999f);
            dragging=true; Capture=true;
        }
        protected override void OnMouseMove(MouseEventArgs e) {
            base.OnMouseMove(e); if(Image == null)return;
            if(!dragging){ Cursor=Box.Contains(e.Location)?Cursors.SizeAll:Cursors.Cross;return; }
            PointF p=Normalized(e.Location);
            if(moving)Selection=new RectangleF(Math.Max(0,Math.Min(1-initial.Width,initial.X+p.X-start.X)),Math.Max(0,Math.Min(1-initial.Height,initial.Y+p.Y-start.Y)),initial.Width,initial.Height);
            else if(handle>=0){
                float l=initial.Left,t=initial.Top,r=initial.Right,b=initial.Bottom;
                if(handle==0||handle==6||handle==7)l=p.X;
                if(handle==2||handle==3||handle==4)r=p.X;
                if(handle==0||handle==1||handle==2)t=p.Y;
                if(handle==4||handle==5||handle==6)b=p.Y;
                Selection=RectangleF.FromLTRB(Math.Min(l,r),Math.Min(t,b),Math.Max(l,r),Math.Max(t,b));
            } else Selection=RectangleF.FromLTRB(Math.Min(start.X,p.X),Math.Min(start.Y,p.Y),Math.Max(start.X,p.X),Math.Max(start.Y,p.Y));
            Changed();
        }
        protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(e);if(!dragging)return;dragging=false;Capture=false;if(Selection.Width<0.002 || Selection.Height<0.002)Selection=initial;Changed(); }
        protected override bool IsInputKey(Keys keyData) { if((keyData & Keys.KeyCode)>=Keys.Left && (keyData & Keys.KeyCode)<=Keys.Down)return true;return base.IsInputKey(keyData); }
        protected override void OnKeyDown(KeyEventArgs e) {
            base.OnKeyDown(e);if(Image==null)return;
            if(e.KeyCode==Keys.Escape){SetSelection(new RectangleF(0,0,1,1));return;}
            float dx=(e.Shift?10f:1f)/Image.Width,dy=(e.Shift?10f:1f)/Image.Height,x=Selection.X,y=Selection.Y;
            if(e.KeyCode==Keys.Left)x-=dx;else if(e.KeyCode==Keys.Right)x+=dx;else if(e.KeyCode==Keys.Up)y-=dy;else if(e.KeyCode==Keys.Down)y+=dy;else return;
            SetSelection(new RectangleF(Math.Max(0,Math.Min(1-Selection.Width,x)),Math.Max(0,Math.Min(1-Selection.Height,y)),Selection.Width,Selection.Height));e.Handled=true;
        }
    }

    public sealed class ExporterForm : Form {
        TextBox pathBox=new TextBox(); NumericUpDown pageBox=new NumericUpDown(),dpiBox=new NumericUpDown(),paddingBox=new NumericUpDown();
        Button browse=new Button(),load=new Button(),trim=new Button(),reset=new Button(),export=new Button(),whole=new Button(),folder=new Button();
        ComboBox format=new ComboBox(), language=new ComboBox();
        readonly System.Collections.Generic.List<Action> translations = new System.Collections.Generic.List<Action>(); Label meta=new Label(),estimate=new Label(),status=new Label();
        CropCanvas canvas=new CropCanvas(); PictureBox resultPreview=new PictureBox();
        TableLayoutPanel top=new TableLayoutPanel(),settings=new TableLayoutPanel();
        readonly System.Windows.Forms.Timer previewTimer = new System.Windows.Forms.Timer { Interval = 350 };
        SlideImage preview; string loadedPath,lastOutput; int loadedPage; DateTime loadedModified; long loadedLength; bool busy;
        public ExporterForm(string initialPath) {
            Bind(this, () => L.Text("PPT Figure Exporter", "PPT 高清裁图")); Font=new Font("Microsoft YaHei UI",10); BackColor=Color.White;
            ClientSize=new Size(1220,800); MinimumSize=new Size(1050,720); StartPosition=FormStartPosition.CenterScreen; AutoScaleMode=AutoScaleMode.Dpi;
            TableLayoutPanel root=new TableLayoutPanel { Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(20,14,20,10) };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,48));root.RowStyles.Add(new RowStyle(SizeType.Absolute,88));root.RowStyles.Add(new RowStyle(SizeType.Absolute,38));root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.Absolute,40));Controls.Add(root);
            Label title=Localized(new Label {Font=new Font(Font.FontFamily,21,FontStyle.Bold),Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft }, () => L.Text("PPT Figure Exporter", "PPT 高清裁图"));root.Controls.Add(title,0,0);
            top.Dock=DockStyle.Fill;top.ColumnCount=6;top.RowCount=2;
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,124));top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,52));top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,75));top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,168));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,110));
            top.RowStyles.Add(new RowStyle(SizeType.Absolute,42));top.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            pathBox.Dock=DockStyle.Fill;pathBox.Margin=new Padding(0,6,8,3);pathBox.ReadOnly=true;pathBox.AllowDrop=true;
            Bind(browse, () => L.Text("Open", "选择 PPTX"));browse.Dock=DockStyle.Fill;pageBox.Minimum=1;pageBox.Maximum=9999;pageBox.Dock=DockStyle.Fill;pageBox.Margin=new Padding(0,6,8,3);
            Bind(load, () => L.Text("Refresh", "刷新预览"));load.Dock=DockStyle.Fill;
            top.Controls.Add(pathBox,0,0);top.Controls.Add(browse,1,0);top.Controls.Add(Localized(new Label {Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter, Margin=Padding.Empty }, () => L.Text("Page", "页码")),2,0);top.Controls.Add(pageBox,3,0);top.Controls.Add(load,4,0);
            language.DropDownStyle = ComboBoxStyle.DropDownList;
            language.AccessibleName = "Language / 语言";
            language.Items.AddRange(new object[] { "English", "简体中文" });
            language.SelectedIndex = 0;
            language.Dock = DockStyle.Fill;
            top.Controls.Add(language, 5, 0);
            meta.Text=L.Text("Save your changes in PowerPoint before previewing.", "读取文件中已保存的内容。请先在 PowerPoint 中保存你的修改。");meta.Dock=DockStyle.Fill;meta.ForeColor=Color.DimGray;meta.TextAlign=ContentAlignment.MiddleLeft;top.Controls.Add(meta,0,1);top.SetColumnSpan(meta,6);root.Controls.Add(top,0,1);
            Label hint=Localized(new Label {Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,ForeColor=Color.FromArgb(57,76,104) }, () => L.Text("Drag to select or move · Resize with handles · Shift+drag to redraw · Arrow keys to nudge · Esc to reset", "拖动框选 · 拖动边角调整 · 框内拖动移动 · Shift + 拖动重新画框 · 方向键微调 · Esc 恢复整页"));root.Controls.Add(hint,0,2);
            TableLayoutPanel middle=new TableLayoutPanel { Dock=DockStyle.Fill,ColumnCount=2,RowCount=1 };
            middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));middle.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,310));
            canvas.Dock=DockStyle.Fill;canvas.Margin=new Padding(0,0,16,0);middle.Controls.Add(canvas,0,0);
            settings.Dock=DockStyle.Fill;settings.ColumnCount=2;settings.RowCount=11;
            settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,42));settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,58));
            float[] rows={30,42,42,42,42,64,30,0,46,42,38};
            for(int i=0;i<rows.Length;i++)settings.RowStyles.Add(i==7?new RowStyle(SizeType.Percent,100):new RowStyle(SizeType.Absolute,rows[i]));
            AddWide(Localized(new Label {Font=new Font(Font,FontStyle.Bold),Dock=DockStyle.Fill }, () => L.Text("Export settings", "导出设置")),0);
            dpiBox.Minimum=72;dpiBox.Maximum=2400;dpiBox.Increment=100;dpiBox.Value=600;
            paddingBox.Minimum=0;paddingBox.Maximum=1000;paddingBox.Value=0;
            format.DropDownStyle=ComboBoxStyle.DropDownList;
            UpdateFormats();
            format.SelectedIndex=0;
            AddSetting(() => "DPI",dpiBox,1);AddSetting(() => L.Text("Padding (px)", "额外白边 px"),paddingBox,2);AddSetting(() => L.Text("Format", "格式"),format,3);
            Bind(trim, () => L.Text("Trim edges", "自动去纯色边"));Bind(reset, () => L.Text("Reset crop", "恢复整页"));trim.Dock=reset.Dock=DockStyle.Fill;settings.Controls.Add(trim,0,4);settings.Controls.Add(reset,1,4);
            estimate.Dock=DockStyle.Fill;estimate.ForeColor=Color.FromArgb(36,86,164);estimate.TextAlign=ContentAlignment.MiddleLeft;AddWide(estimate,5);
            AddWide(Localized(new Label {Dock=DockStyle.Fill }, () => L.Text("Crop preview", "裁剪结果预览")),6);
            resultPreview.Dock=DockStyle.Fill;resultPreview.BackColor=Color.FromArgb(235,238,243);resultPreview.SizeMode=PictureBoxSizeMode.Zoom;AddWide(resultPreview,7);
            Bind(export, () => L.Text("Export crop", "导出裁剪图片"));export.BackColor=Color.FromArgb(36,104,221);export.ForeColor=Color.White;export.FlatStyle=FlatStyle.Flat;export.Dock=DockStyle.Fill;AddWide(export,8);
            Bind(whole, () => L.Text("Export full slide", "导出整页"));whole.Dock=DockStyle.Fill;AddWide(whole,9);Bind(folder, () => L.Text("Open output folder", "打开输出文件夹"));folder.Dock=DockStyle.Fill;folder.Enabled=false;AddWide(folder,10);
            middle.Controls.Add(settings,1,0);root.Controls.Add(middle,0,3);
            status.Dock=DockStyle.Fill;status.Text=L.Text("Default: 600 DPI. Select the figure, then trim solid edges if needed.", "默认 600 DPI。先框住配图，再按需去除纯色边。");status.TextAlign=ContentAlignment.MiddleLeft;root.Controls.Add(status,0,4);
            browse.Click+=delegate { ChooseFile(); };
            load.Click+=async delegate { previewTimer.Stop(); await LoadPreview(); };
            previewTimer.Tick+=async delegate {
                previewTimer.Stop();
                int requestedPage;
                if (!busy && int.TryParse(pageBox.Text, out requestedPage) && requestedPage >= pageBox.Minimum &&
                    requestedPage <= pageBox.Maximum && (preview == null || loadedPage != requestedPage)) await LoadPreview();
            };
            pageBox.TextChanged+=delegate { SchedulePreview(); };
            pageBox.ValueChanged+=delegate { SchedulePreview(); };
            pageBox.KeyDown+=delegate(object sender, KeyEventArgs e) {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SchedulePreview(); }
            };
            trim.Click+=delegate { AutoTrim(); };reset.Click+=delegate { canvas.SetSelection(new RectangleF(0,0,1,1)); };
            export.Click+=async delegate { await Export(false); };whole.Click+=async delegate { await Export(true); };
            folder.Click+=delegate { if(lastOutput!=null)System.Diagnostics.Process.Start("explorer.exe",Path.GetDirectoryName(lastOutput)); };
            canvas.SelectionChanged+=delegate { UpdatePreview(); };dpiBox.ValueChanged+=delegate { UpdateEstimate(); };paddingBox.ValueChanged+=delegate { UpdateEstimate(); };
            pathBox.DragEnter+=delegate(object s,DragEventArgs e){if(e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};
            pathBox.DragDrop+=delegate(object s,DragEventArgs e){string[] files=(string[])e.Data.GetData(DataFormats.FileDrop);if(files.Length>0)SelectPath(files[0]);};
            FormClosing+=delegate(object s,FormClosingEventArgs e){if(busy){e.Cancel=true;status.Text=L.Text("Wait for the current operation to finish before closing.", "正在处理，请等当前步骤完成后再关闭。");}};
            FormClosed+=delegate { previewTimer.Dispose();if(preview!=null)preview.Dispose();if(resultPreview.Image!=null)resultPreview.Image.Dispose(); };
            language.SelectedIndexChanged += delegate { ChangeLanguage(); };
            SetBusy(false);
            if(!String.IsNullOrEmpty(initialPath)) Shown+=delegate { SelectPath(initialPath); };
        }
        void Bind(Control control, Func<string> text) {
            translations.Add(() => control.Text = text());
            control.Text = text();
        }
        Label Localized(Label label, Func<string> text) { Bind(label, text); return label; }
        void UpdateFormats() {
            int previous = Math.Max(0, format.SelectedIndex);
            format.Items.Clear();
            format.Items.AddRange(new object[]{L.Text("PNG (lossless)", "PNG（无损）"),L.Text("TIFF (lossless)", "TIFF（无损）"),L.Text("JPEG (high quality)", "JPEG（高质量）"),L.Text("BMP (lossless)", "BMP（无损）")});
            format.SelectedIndex = previous;
        }
        void UpdateMeta() {
            if (preview == null) {
                meta.Text = L.Text("Save your changes in PowerPoint before previewing.", "读取文件中已保存的内容。请先在 PowerPoint 中保存你的修改。");
                return;
            }
                meta.Text=String.Format(L.Text("Slide {0} of {1} · {2:0.##} × {3:0.##} cm · The slide will be rendered again on export.", "第 {0} / {1} 页    页面 {2:0.##} × {3:0.##} cm    预览仅用于框选，导出将重新渲染原页"),loadedPage,preview.SlideCount,preview.WidthPoints/72*2.54,preview.HeightPoints/72*2.54);
        }
        void ChangeLanguage() {
            L.Chinese = language.SelectedIndex == 1;
            foreach (Action translate in translations) translate();
            UpdateFormats();
            UpdateMeta();
            status.Text = preview == null ? L.Text("Open a PPTX to get started.", "请选择 PPTX 文件。") : L.Text("Preview ready.", "预览已就绪。");
            if (preview == null) estimate.Text = L.Text("No slide loaded", "尚未载入预览");
            else UpdateEstimate();
            canvas.Invalidate();
        }
        void AddWide(Control c,int row){settings.Controls.Add(c,0,row);settings.SetColumnSpan(c,2);}
        void AddSetting(Func<string> text,Control c,int row){settings.Controls.Add(Localized(new Label{Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft},text),0,row);c.Dock=DockStyle.Fill;settings.Controls.Add(c,1,row);}
        void SelectPath(string path) {
            if (!String.Equals(Path.GetExtension(path), ".pptx", StringComparison.OrdinalIgnoreCase)) {
                MessageBox.Show(this, L.Text("Choose a .pptx file. Save older .ppt files as .pptx first.", "请选择 .pptx 文件。旧版 .ppt 请先另存为 .pptx。"), L.Text("File format", "文件格式"));
                return;
            }
            pathBox.Text = Path.GetFullPath(path);
            pageBox.Maximum = 9999;
            pageBox.Value = 1;
            meta.Text = L.Text("Preparing preview…", "正在准备预览…");
            ClearPreview();
            SchedulePreview();
        }
        void SchedulePreview() {
            if (busy || String.IsNullOrWhiteSpace(pathBox.Text)) return;
            previewTimer.Stop();
            previewTimer.Start();
        }
        void ChooseFile(){using(OpenFileDialog dlg=new OpenFileDialog{Filter=L.Text("PowerPoint presentations (*.pptx)|*.pptx", "PowerPoint 演示文稿 (*.pptx)|*.pptx"),Title=L.Text("Open a PowerPoint presentation", "选择要裁图的 PPTX")})if(dlg.ShowDialog(this)==DialogResult.OK)SelectPath(dlg.FileName);}
        void ClearPreview(){canvas.Image=null;if(preview!=null){preview.Dispose();preview=null;}if(resultPreview.Image!=null){resultPreview.Image.Dispose();resultPreview.Image=null;}canvas.Invalidate();estimate.Text=L.Text("No slide loaded", "尚未载入预览");SetBusy(false);}
        void SetBusy(bool value){busy=value;browse.Enabled=load.Enabled=pageBox.Enabled=pathBox.Enabled=language.Enabled=!value;canvas.Enabled=!value;dpiBox.Enabled=paddingBox.Enabled=format.Enabled=!value;trim.Enabled=reset.Enabled=export.Enabled=whole.Enabled=!value&&preview!=null;UseWaitCursor=value;}
        async Task LoadPreview(){
            if (busy || String.IsNullOrWhiteSpace(pathBox.Text)) return;
            int n;
            if (!int.TryParse(pageBox.Text, out n) || n < pageBox.Minimum || n > pageBox.Maximum) return;
            string p=pathBox.Text;SetBusy(true);status.Text=String.Format(L.Text("Rendering slide {0} in PowerPoint…", "正在用 PowerPoint 渲染第 {0} 页…"), n);
            SlideImage next=null;
            try {
                FileInfo before=new FileInfo(p);DateTime stamp=before.LastWriteTimeUtc;long length=before.Length;
                next=await Engine.StaTask(delegate{return Engine.Render(p,n,150,true);});
                FileInfo after=new FileInfo(p);if(after.LastWriteTimeUtc!=stamp||after.Length!=length)throw new IOException(L.Text("The presentation changed while loading. Refresh the preview.", "载入过程中 PPT 已改变，请重新载入预览。"));
                canvas.Image=null;if(preview!=null)preview.Dispose();preview=next;next=null;
                loadedPath=p;loadedPage=n;loadedModified=stamp;loadedLength=length;
                pageBox.Maximum=preview.SlideCount;canvas.Image=preview.Bitmap;canvas.SetSelection(new RectangleF(0,0,1,1));
                UpdateMeta();
                status.Text=L.Text("Preview ready. Select the figure and trim solid edges as needed.", "预览已就绪。框住所需配图，再按需去除纯色边。");
            }catch(Exception ex){status.Text=L.Text("Preview failed", "载入失败");ShowError(ex);}finally{if(next!=null)next.Dispose();SetBusy(false);}
        }
        void AutoTrim(){if(preview==null)return;Rectangle search=Engine.CropPixels(canvas.Selection,preview.Bitmap.Size);Rectangle found=Engine.FindContent(preview.Bitmap,search,6,2);
            if(found.IsEmpty){status.Text=L.Text("No clear solid border and content found. Try a larger selection or adjust it manually.", "当前框内未找到明确的纯色边与内容。可放宽框选范围或手动调整。");return;}
            canvas.SetSelection(new RectangleF((float)found.X/preview.Bitmap.Width,(float)found.Y/preview.Bitmap.Height,(float)found.Width/preview.Bitmap.Width,(float)found.Height/preview.Bitmap.Height));
            status.Text=L.Text("Trimmed by border color. Check the crop preview or adjust the handles.", "已按边缘颜色裁剪。可在右侧查看结果或拖动框线微调。");
        }
        void UpdatePreview(){if(preview==null||canvas.Selection.Width<=0||canvas.Selection.Height<=0)return;Rectangle crop=Engine.CropPixels(canvas.Selection,preview.Bitmap.Size);
            // A small thumbnail avoids cloning the entire preview on every mouse movement.
            int w=250,h=Math.Max(1,(int)Math.Round(250.0*crop.Height/crop.Width));if(h>220){w=Math.Max(1,(int)Math.Round(w*220.0/h));h=220;}
            Bitmap thumb=new Bitmap(w,h);using(Graphics g=Graphics.FromImage(thumb)){g.InterpolationMode=InterpolationMode.HighQualityBicubic;g.DrawImage(preview.Bitmap,new Rectangle(0,0,w,h),crop,GraphicsUnit.Pixel);}
            Image old=resultPreview.Image;resultPreview.Image=thumb;if(old!=null)old.Dispose();UpdateEstimate();
        }
        void UpdateEstimate(){if(preview==null||canvas.Selection.Width<=0||canvas.Selection.Height<=0)return;try{Size sz=Engine.PixelSize(preview.WidthPoints,preview.HeightPoints,(int)dpiBox.Value);Rectangle r=Engine.CropPixels(canvas.Selection,sz);int p=(int)paddingBox.Value;estimate.Text=String.Format(L.Text("Output: {0} × {1} px\n{3:0.##} × {4:0.##} cm at {2} DPI", "成品：{0} × {1} 像素\n{2} DPI · 约 {3:0.##} × {4:0.##} cm"),r.Width+2*p,r.Height+2*p,dpiBox.Value,(r.Width+2*p)/(double)dpiBox.Value*2.54,(r.Height+2*p)/(double)dpiBox.Value*2.54);}catch(Exception ex){estimate.Text=ex.Message;}}
        async Task Export(bool full){
            if(preview==null)return;
            if(pathBox.Text!=loadedPath||(int)pageBox.Value!=loadedPage){MessageBox.Show(this,L.Text("The file or slide number changed. Refresh the preview before exporting.", "文件或页码已改变，请先载入对应整页预览。"),L.Text("Refresh preview", "需要更新预览"));return;}
            FileInfo info=new FileInfo(loadedPath);if(!info.Exists||info.LastWriteTimeUtc!=loadedModified||info.Length!=loadedLength){MessageBox.Show(this,L.Text("The presentation changed. Refresh the preview and check the crop.", "PPT 文件已改变，请先重新载入预览，再确认裁剪位置。"),L.Text("Refresh preview", "需要更新预览"));return;}
            int dpi=(int)dpiBox.Value,padding=(int)paddingBox.Value;
            RectangleF region=full?new RectangleF(0,0,1,1):canvas.Selection;
            try{Engine.PixelSize(preview.WidthPoints,preview.HeightPoints,dpi);}catch(Exception ex){ShowError(ex);return;}
            string[] extensions = { "png", "tif", "jpg", "bmp" };
            string[] filters = { L.Text("PNG image|*.png", "PNG 图片|*.png"), L.Text("TIFF image|*.tif;*.tiff", "TIFF 图片|*.tif;*.tiff"), L.Text("JPEG image|*.jpg;*.jpeg", "JPEG 图片|*.jpg;*.jpeg"), L.Text("BMP image|*.bmp", "BMP 图片|*.bmp") };
            int selectedFormat = format.SelectedIndex;
            string extension = extensions[selectedFormat], target;
            using(SaveFileDialog dialog=new SaveFileDialog{Title=L.Text("Save high-resolution image", "保存高清图片"),Filter=filters[selectedFormat],DefaultExt=extension,AddExtension=true,OverwritePrompt=false,InitialDirectory=Path.GetDirectoryName(loadedPath),FileName=Path.GetFileNameWithoutExtension(loadedPath)+String.Format(L.Text("_slide{0}_{1}_{2}dpi", "_第{0}页_{1}_{2}dpi"), loadedPage, full ? L.Text("full", "整页") : L.Text("crop", "裁剪"), dpi)}) {
                if(dialog.ShowDialog(this)!=DialogResult.OK)return;target=dialog.FileName;
            }
            try {
                if (Engine.FormatForPath(target).Guid != Engine.FormatForPath("image." + extension).Guid)
                    throw new ArgumentException(L.Text("The extension does not match the selected export format.", "文件扩展名与所选导出格式不一致。"));
            } catch (ArgumentException ex) { ShowError(ex); return; }
            if(File.Exists(target)){MessageBox.Show(this,L.Text("The file already exists. Choose a different name.", "文件已存在，请重新导出并使用不同名称。"),L.Text("File already exists", "保留已有文件"));return;}
            SetBusy(true);status.Text=String.Format(L.Text("Rendering at {0} DPI…", "正在以 {0} DPI 渲染…"), dpi);
            string source=loadedPath;int page=loadedPage;DateTime stamp=loadedModified;long length=loadedLength;double wp=preview.WidthPoints,hp=preview.HeightPoints;
            try{
                Size result=await Engine.StaTask(delegate{
                    using(SlideImage high=Engine.Render(source,page,dpi,false)){
                        FileInfo current=new FileInfo(source);if(current.LastWriteTimeUtc!=stamp||current.Length!=length||Math.Abs(high.WidthPoints-wp)>0.01||Math.Abs(high.HeightPoints-hp)>0.01)throw new IOException(L.Text("The source presentation changed during export. Refresh the preview.", "导出期间源 PPT 已改变，请重新载入预览。"));
                        Rectangle crop=Engine.CropPixels(region,high.Bitmap.Size);Engine.SaveCrop(high.Bitmap,crop,dpi,padding,target);return new Size(crop.Width+2*padding,crop.Height+2*padding);
                    }
                });
                lastOutput=target;folder.Enabled=true;status.Text=String.Format(L.Text("Saved {0} ({1} × {2}, {3} DPI)", "已保存 {0}（{1} × {2}，{3} DPI）"), Path.GetFileName(target), result.Width, result.Height, dpi);
                MessageBox.Show(this,String.Format(L.Text("Exported {0} × {1} px at {2} DPI.\n\n{3}", "已导出 {0} × {1} 像素，{2} DPI。\n\n{3}"), result.Width, result.Height, dpi, target), L.Text("Export complete", "导出完成"),MessageBoxButtons.OK,MessageBoxIcon.Information);
            }catch(Exception ex){status.Text=L.Text("Export failed", "导出失败，未覆盖已有图片");ShowError(ex);}finally{SetBusy(false);}
        }
        void ShowError(Exception ex){MessageBox.Show(this,ex.Message+L.Text("\n\nIf PowerPoint has a dialog open, close it and try again.", "\n\n如 PowerPoint 正显示对话框，请先处理该对话框再重试。"),L.Text("PPT Figure Exporter", "PPT 高清裁图"),MessageBoxButtons.OK,MessageBoxIcon.Warning);}
    }

    public static class Program {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [STAThread] public static int Main(string[] args) {
            try {
                if(args.Length>0 && args[0]=="--render") {
                    if(args.Length<5)throw new ArgumentException("--render <pptx> <page> <dpi> <output.png|tif|jpg|bmp> [x,y,w,h in 0..1]");
                    string outpath=Path.GetFullPath(args[4]);int page=int.Parse(args[2]),dpi=int.Parse(args[3]);RectangleF crop=new RectangleF(0,0,1,1);
                    if(args.Length>5){string[] a=args[5].Split(',');if(a.Length!=4)throw new ArgumentException("Crop requires x,y,width,height.");float[] v=Array.ConvertAll(a,s=>float.Parse(s,CultureInfo.InvariantCulture));if(v[0]<0||v[1]<0||v[2]<=0||v[3]<=0||v[0]+v[2]>1.00001||v[1]+v[3]>1.00001)throw new ArgumentException("Crop outside slide.");crop=new RectangleF(v[0],v[1],v[2],v[3]);}
                    Engine.FormatForPath(outpath);
                    using(SlideImage slide=Engine.Render(args[1],page,dpi,false)){Engine.SaveCrop(slide.Bitmap,Engine.CropPixels(crop,slide.Bitmap.Size),dpi,0,outpath);}
                    return 0;
                }
                if(args.Length>0 && args[0]=="--self-test"){SelfTest(args[1]);return 0;}
                SetProcessDPIAware();Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);Application.Run(new ExporterForm(args.Length>0?args[0]:null));return 0;
            }catch(Exception ex){
                if(args.Length>0&&args[0]=="--render"&&args.Length>4)File.WriteAllText(args[4]+".error.txt",ex.ToString(),Encoding.UTF8);
                else if(args.Length>1&&args[0]=="--self-test")File.WriteAllText(Path.Combine(args[1],"test-error.txt"),ex.ToString(),Encoding.UTF8);
                else MessageBox.Show(ex.ToString(),L.Text("Startup failed", "启动失败"));return 1;
            }
        }
        static void Check(bool ok,string why){if(!ok)throw new Exception("Self test failed: "+why);}
        static void SelfTest(string dir){
            Directory.CreateDirectory(dir);
            Check(Engine.PixelSize(960,540,600)==new Size(8000,4500),"DPI dimensions");
            bool blocked=false;try{Engine.PixelSize(960,540,2400);}catch(ArgumentException){blocked=true;}Check(blocked,"pixel limit");
            Check(Engine.CropPixels(new RectangleF(0.25f,0.2f,0.5f,0.6f),new Size(1000,500))==new Rectangle(250,100,500,300),"crop coordinate mapping");
            using(Bitmap b=new Bitmap(320,240,PixelFormat.Format32bppArgb)){
                using(Graphics g=Graphics.FromImage(b)){g.Clear(Color.White);g.FillRectangle(Brushes.Black,80,60,120,90);}
                Rectangle r=Engine.FindContent(b,new Rectangle(0,0,320,240),6,0);Check(r==new Rectangle(80,60,120,90),"white trim");
                Check(Engine.FindContent(b,new Rectangle(0,0,20,20),6,0).IsEmpty,"blank crop");
                foreach(string ext in new string[]{"png","tif","jpg","bmp"}){
                    string p=Path.Combine(dir,"self-test."+ext);Engine.SaveCrop(b,r,600,4,p);
                    using(Bitmap v=new Bitmap(p)){Check(v.Size==new Size(128,98),"padding size");Check(v.RawFormat.Guid==Engine.FormatForPath(p).Guid,"file format");Check(v.GetPixel(40,40).R<3 && v.GetPixel(0,0).R>250,"unscaled pixels");Check(Math.Abs(v.HorizontalResolution-600)<1,"DPI metadata");}
                }
                blocked=false;try{Engine.SaveCrop(b,r,600,0,Path.Combine(dir,"self-test.png"));}catch(IOException){blocked=true;}Check(blocked,"no overwrite");
                using(Graphics g=Graphics.FromImage(b)){g.Clear(Color.MidnightBlue);g.FillRectangle(Brushes.Orange,80,60,120,90);}
                Check(Engine.FindContent(b,new Rectangle(0,0,320,240),6,0)==r,"colored trim");
                using(Graphics g=Graphics.FromImage(b))g.FillRectangle(Brushes.White,0,0,160,240);
                Check(Engine.FindContent(b,new Rectangle(0,0,320,240),6,0).IsEmpty,"mixed border");
            }
            File.WriteAllText(Path.Combine(dir,"self-test.txt"),"PASS: crop mapping, white and colored borders, mixed and blank input, padding, pixel fidelity, PNG/TIFF/JPEG/BMP DPI, no overwrite",Encoding.UTF8);
        }
    }
}
