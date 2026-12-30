using System;
using System.Collections.Generic;
using System.IO;
using iText.IO.Source;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf.Canvas.Parser.Util;

namespace SummaAcrobat {
// Rewrite only painting operators whose stroke uses a configured separation.
// The imported form belongs to the output document, never to the source PDF.
internal sealed class CutStrokeRemover {
    readonly HashSet<string> names;
    int serial;
    internal int Removed { get; private set; }
    internal CutStrokeRemover(IEnumerable<string> names) {
        this.names = new HashSet<string>(names, StringComparer.Ordinal);
    }
    internal void Rewrite(PdfStream form) {
        Rewrite(form, null, null, 0);
    }
    static PdfDictionary CopyDictionary(PdfDictionary source) {
        var copy = new PdfDictionary();
        if (source != null) foreach (var key in source.KeySet()) copy.Put(key,source.Get(key,false));
        return copy;
    }
    string Spot(PdfName name, PdfDictionary resources) {
        var cs = resources?.GetAsDictionary(PdfName.ColorSpace)?.Get(name);
        var a = cs as PdfArray;
        if (a == null || a.Size()<2 || !PdfName.Separation.Equals(a.GetAsName(0))) return null;
        return a.GetAsName(1)?.GetValue();
    }
    void Rewrite(PdfStream form, PdfDictionary inherited, string inheritedStroke, int depth) {
        if (depth > 32) throw new Exception("Слишком глубокая вложенность PDF Form.");
        var resources = form.GetAsDictionary(PdfName.Resources) ?? inherited;
        var localResources = CopyDictionary(resources);
        var xobjects = CopyDictionary(resources?.GetAsDictionary(PdfName.XObject));
        var stack = new Stack<string>();
        string stroke = inheritedStroke;
        byte[] content = form.GetBytes();
        var source = new RandomAccessFileOrArray(new RandomAccessSourceFactory().CreateSource(content));
        try {
            var tokenizer = new PdfTokenizer(source);
            var parser = new PdfCanvasParser(tokenizer,new PdfResources(resources ?? new PdfDictionary()));
            using (var buffer = new MemoryStream()) {
                var output = new PdfOutputStream(buffer);
                var operands = new List<PdfObject>();
                while (true) {
                    long start = tokenizer.GetPosition();
                    IList<PdfObject> parsed;
                    try { parsed = parser.Parse(operands); }
                    catch (Exception e) { throw new Exception("Ошибка разбора PDF в позиции " + start, e); }
                    if (parsed == null || parsed.Count == 0) break;
                    var op = operands[operands.Count-1].ToString();
                    if (op == "EI" && operands[0] is PdfStream) {
                        long end = tokenizer.GetPosition();
                        if (start < 0 || end <= start || end > content.Length)
                            throw new Exception("Не удалось сохранить встроенное изображение PDF.");
                        buffer.Write(content,(int)start,(int)(end-start));
                        buffer.WriteByte((byte)'\n');
                        operands.Clear();
                        continue;
                    }
                    if (op == "q") stack.Push(stroke);
                    else if (op == "Q") {
                        if (stack.Count == 0) throw new Exception("Некорректный стек графического состояния PDF.");
                        stroke = stack.Pop();
                    } else if (op == "CS" && operands.Count >= 2) stroke = Spot(operands[0] as PdfName,resources);
                    else if (op == "G" || op == "RG" || op == "K") stroke = null;
                    else if (op == "Do" && operands.Count >= 2) {
                        var key = operands[0] as PdfName;
                        var child = key == null ? null : xobjects.GetAsStream(key);
                        if (child != null && PdfName.Form.Equals(child.GetAsName(PdfName.Subtype))) {
                            var clone = new PdfStream(child.GetBytes());
                            foreach (var k in child.KeySet())
                                if (!PdfName.Length.Equals(k) && !PdfName.Filter.Equals(k) && !PdfName.DecodeParms.Equals(k))
                                    clone.Put(k,child.Get(k,false));
                            Rewrite(clone,resources,stroke,depth+1);
                            PdfName alias;
                            do { alias = new PdfName("SummaForm"+(++serial)); } while (xobjects.ContainsKey(alias));
                            xobjects.Put(alias,clone);
                            operands[0] = alias;
                        }
                    }
                    if (stroke != null && names.Contains(stroke)) {
                        string replacement = null;
                        if (op == "S" || op == "s") replacement = "n";
                        else if (op == "B" || op == "b") replacement = "f";
                        else if (op == "B*" || op == "b*") replacement = "f*";
                        if (replacement != null) {
                            operands[operands.Count-1] = new PdfLiteral(replacement);
                            Removed++;
                        }
                    }
                    foreach (var obj in operands) { output.Write(obj); buffer.WriteByte((byte)' '); }
                    buffer.WriteByte((byte)'\n');
                    operands.Clear();
                }
                form.SetData(buffer.ToArray());
            }
        } finally { source.Close(); }
        localResources.Put(PdfName.XObject,xobjects);
        form.Put(PdfName.Resources,localResources);
    }
}
}
