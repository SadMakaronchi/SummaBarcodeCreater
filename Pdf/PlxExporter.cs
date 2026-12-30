using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using SummaBarcodeCreater;

namespace SummaAcrobat {
internal static class PlxExporter {
    static readonly XNamespace Ns = "urn:schemas-colorgate-com:cutjobinformation";
    static string Num(double n) => n.ToString("0.000",CultureInfo.InvariantCulture);
    static string[] Colors = {"","#FF0000","#FFFF00","#7FFF00","#000000","#1E90FF","#00FFFF","#FF1493"};
    internal static void Export(Settings s,List<CuttingLayer> layers,SpotReader reader,string number,bool rotate,double width,double height,double dx,double dy) {
        using (var stream = typeof(PlxExporter).Assembly.GetManifestResourceStream("ColorGateData.xml") ?? typeof(PlxExporter).Assembly.GetManifestResourceStream("SummaBarcodeCreater.plx_create.ColorGateData.xml")) {
            var xml = XDocument.Load(stream);
            var job = xml.Root.Element(Ns+"JobInfo");
            var now = DateTimeOffset.Now.ToString("yyyy-MM-ddTHH:mm:sszzz",CultureInfo.InvariantCulture);
            job.Element(Ns+"JobName").Value = number;
            job.Element(Ns+"JobUniqueID").Value = Guid.NewGuid().ToString();
            job.Element(Ns+"CutJobID").Value = number;
            job.Element(Ns+"Printed").Value = now; job.Element(Ns+"Created").Value = now;
            var page = xml.Root.Element(Ns+"PreviewData").Element(Ns+"PreviewPage");
            page.SetAttributeValue("Width",Num(width)); page.SetAttributeValue("Height",Num(height));
            var paths = page.Element(Ns+"Paths");
            foreach(var layer in layers) foreach(var name in layer.color_name) {
                if(!reader.Curves.TryGetValue(name,out var curves) || curves.Count==0) continue;
                var path = new XElement(Ns+"Path",new XAttribute("Name",name),new XAttribute("Color",Colors[Math.Max(1,Math.Min(7,layer.tool))]),
                    new XAttribute("X",Num(-height)),new XAttribute("Y",Num(-width)));
                foreach(var c in curves) {
                    var points = c.Points.ToList();
                    if(c.Closed && points.Count>0 && points[0]!=points[points.Count-1]) points.Add(points[0]);
                    for(int i=0;i<points.Count;i++) {
                        double x=points[i].X/(72.0/25.4)+dx, y=points[i].Y/(72.0/25.4)+dy;
                        if(rotate) { x=width-x; y=height-y; }
                        path.Add(new XElement(Ns+"Curve",new XAttribute("Type",i==0?"Move":"Line"),
                            new XElement(Ns+"Coordinate",new XAttribute("X",Num(y)),new XAttribute("Y",Num(width-x)))));
                    }
                }
                paths.Add(path);
            }
            // Preview shows the actual cutting paths, with the same orientation as the PLT.
            double scale = 1200/Math.Max(width,height);
            int pxw=Math.Max(1,(int)Math.Ceiling(width*scale)), pxh=Math.Max(1,(int)Math.Ceiling(height*scale));
            byte[] jpeg;
            using(var bmp=new Bitmap(pxw,pxh))
            using(var g=Graphics.FromImage(bmp))
            using(var pen=new Pen(Color.Black,1))
            using(var mem=new MemoryStream()) {
                g.Clear(Color.White);
                foreach(var curves in reader.Curves.Values) foreach(var c in curves) {
                    PointF[] pts=c.Points.Select(p=>{
                        double x=p.X/(72.0/25.4)+dx, y=p.Y/(72.0/25.4)+dy;
                        if(rotate) { x=width-x; y=height-y; }
                        return new PointF((float)(x*scale),(float)((height-y)*scale));
                    }).ToArray();
                    if(pts.Length>1) { g.DrawLines(pen,pts); if(c.Closed) g.DrawLine(pen,pts[pts.Length-1],pts[0]); }
                }
                bmp.Save(mem,ImageFormat.Jpeg); jpeg=mem.ToArray();
            }
            string data=Convert.ToBase64String(jpeg);
            job.Element(Ns+"Thumbnail").SetAttributeValue("Data",data);
            var image=page.Element(Ns+"Images").Element(Ns+"Image");
            image.SetAttributeValue("Data",data);
            image.Element(Ns+"Position").SetAttributeValue("Width",Num(width));
            image.Element(Ns+"Position").SetAttributeValue("Height",Num(height));
            xml.Save(Path.Combine(s.path_plt,number+".plx"));
        }
    }
}
}
