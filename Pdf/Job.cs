using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using iText.Kernel.Colors;
using iText.Kernel.Geom;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf.Canvas;
using iText.Kernel.Pdf.Canvas.Parser;
using iText.Kernel.Pdf.Canvas.Parser.Data;
using iText.Kernel.Pdf.Canvas.Parser.Listener;
using SummaBarcodeCreater;
using Path = System.IO.Path;
using GPoint = iText.Kernel.Geom.Point;

namespace SummaAcrobat {
public sealed class Curve {
    public List<(double X,double Y)> Points = new List<(double,double)>();
    public bool Closed;
}
// Собирает геометрию обводок с указанными именами спотовых цветов.
internal sealed class SpotReader : IEventListener {
    readonly HashSet<string> names;
    readonly iText.Kernel.Geom.Rectangle bounds;
    internal readonly Dictionary<string,List<Curve>> Curves = new Dictionary<string,List<Curve>>(StringComparer.Ordinal);
    internal SpotReader(IEnumerable<string> names, iText.Kernel.Geom.Rectangle bounds = null) {
        this.names = new HashSet<string>(names,StringComparer.Ordinal); this.bounds = bounds;
    }
    public ICollection<EventType> GetSupportedEvents() => new HashSet<EventType>{EventType.RENDER_PATH};
    public void EventOccurred(IEventData data, EventType type) {
        if (type != EventType.RENDER_PATH) return;
        var info = (PathRenderInfo)data;
        if ((info.GetOperation() & PathRenderInfo.STROKE) == 0) return;
        Color color = info.GetStrokeColor();
        var space = color?.GetColorSpace()?.GetPdfObject() as PdfArray;
        if (space == null || space.Size()<2 || !PdfName.Separation.Equals(space.GetAsName(0))) return;
        string name = space.GetAsName(1)?.GetValue();
        if (name == null || !names.Contains(name)) return;
        if (!Curves.ContainsKey(name)) Curves[name] = new List<Curve>();
        var ctm = info.GetCtm();
        foreach (var sub in info.GetPath().GetSubpaths()) {
            if (sub.IsEmpty()) continue;
            var curve = new Curve { Closed = sub.IsClosed() };
            foreach (GPoint p in sub.GetPiecewiseLinearApproximation()) {
                var v = new iText.Kernel.Geom.Vector((float)p.GetX(),(float)p.GetY(),1).Cross(ctm);
                curve.Points.Add((v.Get(0),v.Get(1)));
            }
            if (curve.Points.Count>1) AddClipped(Curves[name],curve);
        }
    }
    // Обрезаем отрезки по границе страницы, сохраняя непрерывные части контура.
    void AddClipped(List<Curve> output, Curve curve) {
        bool Inside((double X,double Y) p) => bounds == null ||
            (p.X >= bounds.GetLeft() && p.X <= bounds.GetRight() &&
             p.Y >= bounds.GetBottom() && p.Y <= bounds.GetTop());
        if (curve.Points.All(Inside)) { output.Add(curve); return; }
        var points = curve.Points.ToList();
        if (curve.Closed && points[0] != points[points.Count-1]) points.Add(points[0]);
        Curve part = null;
        bool Same((double X,double Y) a, (double X,double Y) b) =>
            Math.Abs(a.X-b.X)<1e-6 && Math.Abs(a.Y-b.Y)<1e-6;
        for (int i=1;i<points.Count;i++) {
            var start=points[i-1]; var end=points[i];
            double dx=end.X-start.X, dy=end.Y-start.Y, lo=0, hi=1;
            bool Edge(double p,double q) {
                if (p == 0) return q >= 0;
                double v=q/p;
                if (p < 0) { if(v>hi) return false; if(v>lo) lo=v; }
                else { if(v<lo) return false; if(v<hi) hi=v; }
                return true;
            }
            if (!Edge(-dx,start.X-bounds.GetLeft()) || !Edge(dx,bounds.GetRight()-start.X) ||
                !Edge(-dy,start.Y-bounds.GetBottom()) || !Edge(dy,bounds.GetTop()-start.Y)) {
                part=null; continue;
            }
            var a=(start.X+lo*dx,start.Y+lo*dy); var b=(start.X+hi*dx,start.Y+hi*dy);
            if (Same(a,b)) continue;
            if (part == null || !Same(part.Points[part.Points.Count-1],a)) {
                part=new Curve(); part.Points.Add(a); output.Add(part);
            }
            part.Points.Add(b);
        }
    }
}
// Bounds of the visible artwork, in PDF points. Corel positions the document
// name relative to the shape range, rather than to the page origin.
// Границы видимого содержимого нужны для размещения имени документа.
internal sealed class ArtworkBounds : IEventListener {
    readonly iText.Kernel.Geom.Rectangle page;
    internal double Left = double.PositiveInfinity, Bottom = double.PositiveInfinity;
    internal double Right = double.NegativeInfinity, Top = double.NegativeInfinity;
    internal ArtworkBounds(iText.Kernel.Geom.Rectangle page) { this.page = page; }
    void Add(double x, double y) {
        if (double.IsNaN(x) || double.IsNaN(y)) return;
        Left=Math.Min(Left,Math.Max(page.GetLeft(),Math.Min(page.GetRight(),x)));
        Right=Math.Max(Right,Math.Max(page.GetLeft(),Math.Min(page.GetRight(),x)));
        Bottom=Math.Min(Bottom,Math.Max(page.GetBottom(),Math.Min(page.GetTop(),y)));
        Top=Math.Max(Top,Math.Max(page.GetBottom(),Math.Min(page.GetTop(),y)));
    }
    public ICollection<EventType> GetSupportedEvents() => new HashSet<EventType>{EventType.RENDER_PATH,EventType.RENDER_TEXT,EventType.RENDER_IMAGE};
    public void EventOccurred(IEventData data, EventType type) {
        if (data is PathRenderInfo path) {
            if ((path.GetOperation() & (PathRenderInfo.STROKE | PathRenderInfo.FILL)) == 0) return;
            foreach (var sub in path.GetPath().GetSubpaths())
            foreach (GPoint p in sub.GetPiecewiseLinearApproximation()) {
                var v = new iText.Kernel.Geom.Vector((float)p.GetX(),(float)p.GetY(),1).Cross(path.GetCtm());
                Add(v.Get(0),v.Get(1));
            }
        } else if (data is TextRenderInfo text) {
            foreach (var line in new[]{text.GetAscentLine(),text.GetDescentLine()})
            foreach (var point in new[]{line.GetStartPoint(),line.GetEndPoint()}) Add(point.Get(0),point.Get(1));
        } else if (data is ImageRenderInfo img) {
            foreach (var point in new[]{(0f,0f),(0f,1f),(1f,0f),(1f,1f)}) {
                var v = new iText.Kernel.Geom.Vector(point.Item1,point.Item2,1).Cross(img.GetImageCtm());
                Add(v.Get(0),v.Get(1));
            }
        }
    }
}
internal static class Job {
    const double Pt = 72.0/25.4;
    static float F(double x) => (float)(x*Pt);
    static string BoxValues(iText.Kernel.Geom.Rectangle box) {
        return "[" + string.Join(" ", new[]{box.GetLeft(),box.GetBottom(),box.GetRight(),box.GetTop()}
            .Select(v => v.ToString("R",CultureInfo.InvariantCulture))) + "]";
    }
    // Normalize the visible page into points with a zero origin. The source PDF is never modified.
    internal static byte[] Normalize(string source, int index, bool corelExport = false) {
        using (var reader = new PdfReader(source))
        using (var pdf = new PdfDocument(reader)) {
            if (reader.IsEncrypted()) throw new Exception("Зашифрованные PDF не поддерживаются.");
            if (index < 0 || index >= pdf.GetNumberOfPages()) throw new Exception("Страница не найдена.");
            var page = pdf.GetPage(index+1);
            var media = page.GetMediaBox(); var crop = page.GetCropBox();
            int rotation = ((page.GetRotation()%360)+360)%360;
            float unit = page.GetPdfObject().GetAsNumber(PdfName.UserUnit)?.FloatValue() ?? 1;
            if (rotation%90 != 0 || float.IsNaN(unit) || float.IsInfinity(unit) || unit <= 0)
                throw new Exception("Некорректные Rotate или UserUnit страницы.");
            float l = Math.Max(media.GetLeft(),crop.GetLeft()), b = Math.Max(media.GetBottom(),crop.GetBottom());
            float r = Math.Min(media.GetRight(),crop.GetRight()), t = Math.Min(media.GetTop(),crop.GetTop());
            // Corel adds 0.7 mm in total to its exported page dimensions.
            if (corelExport) { float margin = (float)(0.35 * Pt); l += margin; b += margin; r -= margin; t -= margin; }
            if (r <= l || t <= b) throw new Exception("CropBox не пересекается с MediaBox.");
            if (!corelExport && rotation == 0 && unit == 1 && media.GetLeft() == 0 && media.GetBottom() == 0 &&
                crop.GetLeft() == 0 && crop.GetBottom() == 0 &&
                crop.GetRight() == media.GetRight() && crop.GetTop() == media.GetTop()) return null;

            float width = (r-l)*unit, height = (t-b)*unit;
            if (rotation == 90 || rotation == 270) { float tmp = width; width = height; height = tmp; }
            float a=unit, m=0, c=0, d=unit, e=-l*unit, f=-b*unit;
            switch (rotation) {
                case 90:  a=0; m=-unit; c=unit; d=0; e=-b*unit; f=r*unit; break;
                case 180: a=-unit; m=0; c=0; d=-unit; e=r*unit; f=t*unit; break;
                case 270: a=0; m=unit; c=-unit; d=0; e=t*unit; f=-l*unit; break;
            }
            using (var buffer = new MemoryStream()) {
                using (var writer = new PdfWriter(buffer))
                using (var result = new PdfDocument(writer)) {
                    var dest = result.AddNewPage(new PageSize(width,height));
                    var form = page.CopyAsFormXObject(result);
                    // CopyAsFormXObject copies the content in the original page coordinate system.
                    form.GetPdfObject().Remove(PdfName.Matrix);
                    form.GetPdfObject().Put(PdfName.BBox,new PdfArray(new float[]{l,b,r,t}));
                    var canvas = new PdfCanvas(dest);
                    canvas.AddXObjectWithTransformationMatrix(form,a,m,c,d,e,f);
                    canvas.Release();
                }
                return buffer.ToArray();
            }
        }
    }
    // Сначала пишем результаты во временный каталог, затем переносим их в выбранный каталог.
    internal static string Run(string source, int index, Settings s, Action<Settings,List<CuttingLayer>,SpotReader,string,bool,double,double,double,double> exportPlx = null, bool corelExport = false, string documentName = null) {
        string destination = Path.GetFullPath(s.path_plt);
        Directory.CreateDirectory(destination);
        string staging = Path.Combine(destination, ".summa_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(staging);
        string previous = s.path_plt;
        var moved = new List<string>();
        try {
            s.path_plt = staging;
            byte[] normalized = Normalize(source,index,corelExport);
            string result = RunInFolder(source,normalized == null ? index : 0,s,exportPlx,normalized,documentName);
            foreach(string file in Directory.GetFiles(staging)) {
                string target = Path.Combine(destination,Path.GetFileName(file));
                File.Move(file,target); moved.Add(target);
            }
            return Path.Combine(destination,Path.GetFileName(result));
        } catch {
            foreach(string file in moved) File.Delete(file);
            throw;
        } finally {
            s.path_plt = previous;
            foreach(string file in Directory.GetFiles(staging)) File.Delete(file);
            Directory.Delete(staging);
        }
    }
    // Читаем контуры, формируем печатную страницу и экспортируем файлы резки.
    static string RunInFolder(string source, int index, Settings s, Action<Settings,List<CuttingLayer>,SpotReader,string,bool,double,double,double,double> exportPlx, byte[] normalized, string documentName) {
        if (s.CuttingLayers == null || s.CuttingLayers.Count < 2)
            throw new Exception("Добавьте слой резки после первого служебного слоя в настройках.");
        if (s.plx && exportPlx == null) throw new Exception("Экспорт PLX недоступен.");
            var layers = s.CuttingLayers.Skip(1).ToList();
        var names = layers.SelectMany(l=>l.color_name).ToList();
        if (names.Distinct(StringComparer.Ordinal).Count()!=names.Count) throw new Exception("Имена спотов повторяются.");
        using (var reader = normalized == null ? new PdfReader(source) : new PdfReader(new MemoryStream(normalized)))
        using (var pdf = new PdfDocument(reader)) {
            if (pdf.GetReader().IsEncrypted()) throw new Exception("Зашифрованные PDF не поддерживаются.");
            if (index < 0 || index >= pdf.GetNumberOfPages()) throw new Exception("Страница не найдена.");
            var page = pdf.GetPage(index+1);
            var box = page.GetMediaBox(); var crop = page.GetCropBox();
            int rotation = page.GetRotation();
            float userUnit = page.GetPdfObject().GetAsNumber(PdfName.UserUnit)?.FloatValue() ?? 1;
            bool shifted = box.GetX()!=0 || box.GetY()!=0;
            bool differentBoxes = box.GetX()!=crop.GetX() || box.GetY()!=crop.GetY() ||
                box.GetWidth()!=crop.GetWidth() || box.GetHeight()!=crop.GetHeight();
            if (rotation%360 != 0 || shifted || differentBoxes || userUnit != 1)
                throw new Exception("Не удалось нормализовать страницу: MediaBox " + BoxValues(box) +
                    ", CropBox " + BoxValues(crop) + ", Rotate " + rotation + ", UserUnit " + userUnit);
            var listener = new SpotReader(names,box);
            new PdfCanvasProcessor(listener).ProcessPageContent(page);
            if (!listener.Curves.Values.Any(v=>v.Count>0)) throw new Exception("Контур резки со спотовой обводкой не найден.");
            var artwork = new ArtworkBounds(box);
            if (s.doc_name) new PdfCanvasProcessor(artwork).ProcessPageContent(page);
            double w = box.GetWidth()/Pt, h = box.GetHeight()/Pt, z = Math.Max(0,255-w);
            double b2 = s.barc2 ? 9.53 : 0;
            double artTop = double.IsNegativeInfinity(artwork.Top) ? h : artwork.Top/Pt;
            double extra = s.doc_name && s.barc2 ? Math.Max(0,artTop+22.53-(h+6)) : 0;
            int n = (int)Math.Ceiling((h+18.53+b2+extra)/400);
            double step = (h+18.53+b2+extra)/n;
            double left = -13-z, right = w+13, bottom = -15.53, top = bottom+n*step+3;
            double lowerMargin = Math.Max(s.doc_name && !s.barc2 ? 12 : 4,s.down_bleed), upperMargin = Math.Max(s.barc2 ? 4 : 0,s.up_bleed);
            double dx = s.left_bleed-left, dy = lowerMargin-bottom;
            double width = right-left+s.left_bleed+s.right_bleed, height = top-bottom+lowerMargin+upperMargin;
            Directory.CreateDirectory(s.path_plt);
            string baseNum = new Random().Next(1000000,10000000).ToString(CultureInfo.InvariantCulture) + new Random(Guid.NewGuid().GetHashCode()).Next(1000).ToString("D3",CultureInfo.InvariantCulture);
            string down = "9"+baseNum, up = "6"+baseNum;
            string output = Path.Combine(s.path_plt, (string.IsNullOrWhiteSpace(documentName) ? Path.GetFileNameWithoutExtension(source) : Path.GetFileNameWithoutExtension(documentName))+"_Summa_"+down+".pdf");
            if (File.Exists(output) || File.Exists(Path.Combine(s.path_plt,down+".plt")) ||
                (s.barc2 && File.Exists(Path.Combine(s.path_plt,up+".plt")))) throw new Exception("Файл с таким номером уже существует. Повторите запуск.");
            using (var writer = new PdfWriter(output))
            using (var result = new PdfDocument(writer)) {
                var dest = result.AddNewPage(new PageSize(F(width),F(height)));
                var canvas = new PdfCanvas(dest);
                var form = page.CopyAsFormXObject(result);
                // Убираем спотовую обводку из печатного содержимого после извлечения геометрии.
                var remover = new CutStrokeRemover(names);
                remover.Rewrite(form.GetPdfObject());
                if (remover.Removed == 0) throw new Exception("Не удалось удалить спотовую обводку из печатного содержимого.");
                canvas.AddXObjectWithTransformationMatrix(form,1,0,0,1,F(dx),F(dy));
                Action<double,double,double,double> rect = (x,y,a,b) => canvas.Rectangle(F(x+dx),F(y+dy),F(a),F(b)).Fill();
                // Метки и штрихкоды печатаем чистым чёрным CMYK.
                canvas.SetFillColor(new DeviceCmyk(0f,0f,0f,1f));
                for(int i=0;i<=n;i++) {
                    rect(left,bottom+i*step,3,3); rect(w+10,bottom+i*step,3,3);
                }
                rect(-z,bottom,w+z,3);
                if (s.barc2) rect(-z,top-3,w+z,3);
                PdfBarcode.Draw(rect, down, false, -z, w, bottom, top);
                if (s.barc2) PdfBarcode.Draw(rect, up, true, -z, w, bottom, top);
                var labelFont = iText.Kernel.Font.PdfFontFactory.CreateFont(System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "arial.ttf"), iText.IO.Font.PdfEncodings.IDENTITY_H);
                canvas.SetFillColor(new DeviceGray(0.6f));
                // Match CreateBarcode.cs: artistic text starts 245 mm left of
                // the barcode's right edge. The second label remains upright.
                canvas.BeginText().SetFontAndSize(labelFont,12)
                    .MoveText(F(dx+w-245),F(dy+bottom+6)).ShowText(down).EndText();
                if(s.barc2) {
                    canvas.BeginText().SetFontAndSize(labelFont,12)
                        .MoveText(F(dx-z+220),F(dy+top-9)).ShowText(up).EndText();
                }
                    canvas.SetFillColor(new DeviceGray(0.6f));
                if(s.doc_name) {
                    var font = iText.Kernel.Font.PdfFontFactory.CreateFont(System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "arial.ttf"), iText.IO.Font.PdfEncodings.IDENTITY_H);
                    string name = Path.GetFileNameWithoutExtension(string.IsNullOrWhiteSpace(documentName) ? source : documentName);
                    double rightPt = double.IsNegativeInfinity(artwork.Right) ? box.GetRight() : artwork.Right;
                    double topPt = double.IsNegativeInfinity(artwork.Top) ? box.GetTop() : artwork.Top;
                    // Align the right edge to the artwork and the bottom of
                    // the text 2 mm above it, as in LayerAndSearchContour.cs.
                    float x = F(dx) + (float)rightPt - font.GetWidth(name,12);
                    float y = s.barc2
                        ? F(dy+top-12.53-3) - font.GetAscent(name,12)
                        : F(dy+bottom-3) - font.GetAscent(name,12);
                    canvas.BeginText().SetFontAndSize(font,12).MoveText(x,y).ShowText(name).EndText();
                }
                canvas.Release();
            }
            // Координаты экспорта учитывают смещение исходной страницы на новом листе.
            WritePlt(s, layers, listener, down, false, right-left, top-bottom, -left, -bottom, step, n);
            if (s.barc2) WritePlt(s,layers,listener,up,true,right-left,top-bottom,-left,-bottom,step,n);
            if (s.pdf_contour) { WriteContourPdf(s, layers, listener, down, false, right-left, top-bottom, -left, -bottom, step, n); if(s.barc2) WriteContourPdf(s,layers,listener,up,true,right-left,top-bottom,-left,-bottom,step,n); }
            if (s.plx) { exportPlx(s,layers,listener,down,false,right-left,top-bottom,-left,-bottom); if(s.barc2) exportPlx(s,layers,listener,up,true,right-left,top-bottom,-left,-bottom); }
            return output;
        }
    }
    static void WriteContourPdf(Settings s,List<CuttingLayer> layers,SpotReader reader,string number,bool rotate,double width,double height,double dx,double dy,double step,int n) {
        using(var writer = new PdfWriter(Path.Combine(s.path_plt,number+"_contour.pdf")))
        using(var pdf = new PdfDocument(writer)) {
            var canvas = new PdfCanvas(pdf.AddNewPage(new PageSize(F(width),F(height))));
            canvas.SetFillColor(ColorConstants.BLACK);
            Action<double,double,double,double> mark = (x,y,w,h) => {
                if(rotate) { x=width-x-w; y=height-y-h; }
                canvas.Rectangle(F(x),F(y),F(w),F(h)).Fill();
            };
            for(int i=0;i<=n;i++) { mark(0,i*step,3,3); mark(width-3,i*step,3,3); }
            mark(13,0,width-26,3);
            if(s.barc2) mark(13,height-3,width-26,3);
            foreach(var layer in layers) foreach(var name in layer.color_name) {
                if(!reader.Curves.TryGetValue(name,out var curves)) continue;
                var fn = new PdfDictionary();
                fn.Put(PdfName.FunctionType,new PdfNumber(2)); fn.Put(PdfName.Domain,new PdfArray(new float[]{0,1}));
                fn.Put(PdfName.C0,new PdfArray(new float[]{0,0,0,0})); fn.Put(PdfName.C1,new PdfArray(new float[]{0,1,0,0}));
                fn.Put(PdfName.N,new PdfNumber(1));
                var space = new iText.Kernel.Pdf.Colorspace.PdfSpecialCs.Separation(name,new iText.Kernel.Pdf.Colorspace.PdfDeviceCs.Cmyk(),new iText.Kernel.Pdf.Function.PdfType2Function(fn));
                canvas.SetStrokeColor(new Separation(space,1)).SetLineWidth(0.25f);
                foreach(var c in curves) {
                    for(int i=0;i<c.Points.Count;i++) {
                        double x=c.Points[i].X/Pt+dx, y=c.Points[i].Y/Pt+dy;
                        if(rotate) { x=width-x; y=height-y; }
                        if(i==0) canvas.MoveTo(F(x),F(y)); else canvas.LineTo(F(x),F(y));
                    }
                    if(c.Closed) canvas.ClosePath();
                    canvas.Stroke();
                }
            }
            canvas.Release();
        }
    }
    static void WritePlt(Settings s,List<CuttingLayer> layers,SpotReader reader,string number,bool rotate,double width,double height,double dx,double dy,double step,int n) {
        var b = new StringBuilder();
        int U(double mm) => (int)Math.Round(mm*40);
        b.AppendLine("\u001b;@:").AppendLine("SET MARKER_X_DIS="+U(step)+".")
         .AppendLine("SET MARKER_Y_DIS="+(U(width)-120)+".")
         .AppendLine("SET MARKER_X_SIZE=120.").AppendLine("SET MARKER_Y_SIZE=120.")
         .AppendLine("SET MARKER_X_N="+(n+1)+".").AppendLine("SET SPECIAL_LOAD=OPOS_XY.");
        if(s.velosity!=-1) b.AppendLine("SET VELOCITY="+s.velosity+".");
        if(s.overcut!=-1) b.AppendLine("SET OVERCUT="+s.overcut+".");
        b.AppendLine("SET SMOOTHING="+(s.smothing?"ON":"OFF")+".").AppendLine("LOAD_MARKERS.")
         .AppendLine("END.").AppendLine("IN;").AppendLine("PA;");
        foreach(var layer in layers) {
            b.AppendLine("SP"+layer.tool+";");
            var paths = new StringBuilder();
            foreach(var name in layer.color_name) {
                if(!reader.Curves.TryGetValue(name,out var curves)) continue;
                foreach(var c in curves) {
                    var pts = new List<(int,int)>();
                    foreach(var p in c.Points) {
                        double x = p.X/Pt+dx, y = p.Y/Pt+dy;
                        if(rotate) { x=width-x; y=height-y; }
                        // A 180 degree rotation needs only the negated longitudinal coordinate.
                        var v=(U(y),U(width-x));
                        if(pts.Count==0 || pts[pts.Count-1]!=v) pts.Add(v);
                    }
                    if(pts.Count<2) continue;
                    paths.AppendLine("PU"+pts[0].Item1+" "+pts[0].Item2+";");
                    foreach(var p in pts.Skip(1)) paths.AppendLine("PD"+p.Item1+" "+p.Item2+";");
                    if(c.Closed && pts[pts.Count-1]!=pts[0]) paths.AppendLine("PD"+pts[0].Item1+" "+pts[0].Item2+";");
                    paths.AppendLine("PU;");
                }
            }
            b.AppendLine(new SummaBarcodeCreater.Order().Process(paths.ToString()));
        }
        b.AppendLine("PG;");
        File.WriteAllText(Path.Combine(s.path_plt,number+".plt"),b.ToString(),Encoding.ASCII);
    }
}
}










