using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using NovaOffice.Pdf.Engine.Pdfium;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using static NovaOffice.Pdf.Engine.Editing.SharpHelpers;

namespace NovaOffice.Pdf.Engine.Editing;

public enum PdfFieldKind { Text, CheckBox, Radio, ComboBox, ListBox, PushButton, Signature }

public enum PdfButtonAction { None, ResetForm, Print }

/// <summary>Un widget de formulario (una casilla de un grupo de opciones es un widget propio).</summary>
public sealed record PdfFormField(
    string Name,
    PdfFieldKind Kind,
    int PageIndex,
    int AnnotIndex,
    Rect Bounds,
    string Value,
    IReadOnlyList<string> Options,
    bool Checked,
    string OnState,
    bool ReadOnly,
    bool Multiline,
    double FontSize,
    string Label);

/// <summary>
/// Formularios AcroForm: leer, rellenar (generando la apariencia de cada campo para que se vea
/// igual en cualquier visor) y crear campos de texto, casillas, listas desplegables, listas y botones.
/// </summary>
public static class PdfForms
{
    private const int FlagReadOnly = 1, FlagMultiline = 1 << 12, FlagRadio = 1 << 15, FlagPushButton = 1 << 16, FlagCombo = 1 << 17;

    public static IReadOnlyList<PdfFormField> Read(byte[] bytes, PdfiumDocument mapper)
    {
        var doc = Open(bytes, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import);
        var result = new List<PdfFormField>();
        for (var p = 0; p < doc.PageCount; p++)
        {
            var annots = Array(doc.Pages[p].Elements["/Annots"]);
            if (annots is null) continue;
            for (var i = 0; i < annots.Elements.Count; i++)
            {
                var widget = Dict(annots.Elements[i]);
                if (widget is null || widget.Elements.GetName("/Subtype") != "/Widget") continue;
                var field = FieldOf(widget);
                var ft = Text(Inherited(widget, "/FT"));
                var flags = Inherited(widget, "/Ff") is PdfInteger fi ? fi.Value : 0;
                var kind = ft switch
                {
                    "Tx" => PdfFieldKind.Text,
                    "Ch" => (flags & FlagCombo) != 0 ? PdfFieldKind.ComboBox : PdfFieldKind.ListBox,
                    "Sig" => PdfFieldKind.Signature,
                    "Btn" => (flags & FlagPushButton) != 0 ? PdfFieldKind.PushButton : (flags & FlagRadio) != 0 ? PdfFieldKind.Radio : PdfFieldKind.CheckBox,
                    _ => (PdfFieldKind?)null,
                };
                if (kind is null) continue;
                var rect = widget.Elements.GetRectangle("/Rect");
                var a = mapper.PdfToDisplay(p, new Point(rect.X1, rect.Y1));
                var b = mapper.PdfToDisplay(p, new Point(rect.X2, rect.Y2));
                var options = new List<string>();
                if (Array(Inherited(widget, "/Opt")) is { } opt)
                    foreach (var o in opt.Elements)
                        options.Add(Deref(o) is PdfArray pair && pair.Elements.Count > 1 ? Text(pair.Elements[1]) : Text(o));
                var onState = OnState(widget);
                var asState = Text(widget.Elements["/AS"]);
                var value = Inherited(widget, "/V") is PdfArray multi ? string.Join("\n", multi.Elements.Select(Text)) : Text(Inherited(widget, "/V"));
                var isChecked = kind is PdfFieldKind.CheckBox or PdfFieldKind.Radio && onState.Length > 0 && (asState == onState || asState.Length == 0 && value == onState);
                var da = Text(Inherited(widget, "/DA"));
                var size = Regex.Match(da, @"([\d.]+)\s+Tf") is { Success: true } m ? double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
                var label = Dict(widget.Elements["/MK"]) is { } mk ? Text(mk.Elements["/CA"]) : "";
                result.Add(new PdfFormField(FullName(field), kind.Value, p, i, new Rect(a, b), value, options, isChecked, onState,
                    (flags & FlagReadOnly) != 0, (flags & FlagMultiline) != 0, size, label));
            }
        }
        return result;
    }

    private static PdfDictionary FieldOf(PdfDictionary widget) =>
        widget.Elements.ContainsKey("/T") || Dict(widget.Elements["/Parent"]) is not { } parent ? widget : parent;

    private static string FullName(PdfDictionary field)
    {
        var parts = new List<string>();
        for (var d = field; d is not null; d = Dict(d.Elements["/Parent"]))
            if (d.Elements.ContainsKey("/T")) parts.Insert(0, Text(d.Elements["/T"]));
        return string.Join('.', parts);
    }

    private static string OnState(PdfDictionary widget)
    {
        var normal = Dict(Dict(widget.Elements["/AP"])?.Elements["/N"]);
        if (normal is null) return "";
        return normal.Elements.Keys.Select(k => k.TrimStart('/')).FirstOrDefault(k => k != "Off") ?? "";
    }

    // ───────────────────────────── Rellenar ─────────────────────────────

    /// <summary>
    /// Asigna valores. Clave: (página, índice de la anotación). Casillas y opciones: "true"/"false";
    /// listas: el texto de la opción (varias separadas por saltos de línea en listas múltiples).
    /// </summary>
    public static byte[] SetValues(byte[] bytes, IReadOnlyDictionary<(int Page, int Annot), string> values)
    {
        var doc = Open(bytes);
        var font = Helvetica(doc);
        foreach (var ((pageIndex, annotIndex), value) in values)
        {
            var widget = Dict(Array(doc.Pages[pageIndex].Elements["/Annots"])?.Elements[annotIndex]);
            if (widget is null) continue;
            var field = FieldOf(widget);
            var ft = Text(Inherited(widget, "/FT"));
            var flags = Inherited(widget, "/Ff") is PdfInteger fi ? fi.Value : 0;
            if (ft == "Btn" && (flags & FlagPushButton) == 0)
            {
                var on = OnState(widget);
                if (on.Length == 0) continue;
                var check = value is "true" or "1" || value == on;
                if ((flags & FlagRadio) != 0)
                {
                    // Grupo de opciones: el valor vive en el padre y cada hermano muestra su estado.
                    var group = Dict(widget.Elements["/Parent"]) ?? field;
                    if (check)
                    {
                        group.Elements["/V"] = new PdfName("/" + on);
                        var kids = Array(group.Elements["/Kids"])?.Elements.Select(Dict).OfType<PdfDictionary>().ToList() ?? new List<PdfDictionary> { widget };
                        foreach (var kid in kids)
                            kid.Elements["/AS"] = new PdfName(ReferenceEquals(kid, widget) ? "/" + on : "/Off");
                    }
                    else
                    {
                        widget.Elements["/AS"] = new PdfName("/Off");
                        if (Text(group.Elements["/V"]) == on) group.Elements["/V"] = new PdfName("/Off");
                    }
                }
                else
                {
                    field.Elements["/V"] = new PdfName(check ? "/" + on : "/Off");
                    widget.Elements["/AS"] = new PdfName(check ? "/" + on : "/Off");
                }
                continue;
            }
            if (ft == "Ch" && (flags & FlagCombo) == 0 && value.Contains('\n'))
            {
                var array = new PdfArray(doc);
                foreach (var v in value.Split('\n')) array.Elements.Add(new PdfString(v, PdfStringEncoding.Unicode));
                field.Elements["/V"] = array;
            }
            else if (ft is "Tx" or "Ch") field.Elements["/V"] = new PdfString(value, PdfStringEncoding.Unicode);
            else continue;
            BuildTextAppearance(doc, widget, font, value);
        }
        EnsureAcroForm(doc, font);
        return Save(doc);
    }

    private static (double R, double G, double B)? MkColor(PdfDictionary widget, string key)
    {
        if (Array(Dict(widget.Elements["/MK"])?.Elements[key]) is not { } arr) return null;
        double V(int i) => Deref(arr.Elements[i]) switch { PdfReal r => r.Value, PdfInteger n => n.Value, _ => 0 };
        return arr.Elements.Count switch
        {
            1 => (V(0), V(0), V(0)),
            3 => (V(0), V(1), V(2)),
            4 => (1 - Math.Min(1, V(0) + V(3)), 1 - Math.Min(1, V(1) + V(3)), 1 - Math.Min(1, V(2) + V(3))),
            _ => null,
        };
    }

    private static string N(double v) => v.ToString("0.###", CultureInfo.InvariantCulture);

    /// <summary>Apariencia de campos de texto y listas: fondo, borde y texto en Helvetica.</summary>
    private static void BuildTextAppearance(PdfDocument doc, PdfDictionary widget, PdfDictionary font, string value)
    {
        var rect = widget.Elements.GetRectangle("/Rect");
        var w = Math.Abs(rect.X2 - rect.X1);
        var h = Math.Abs(rect.Y2 - rect.Y1);
        var flags = Inherited(widget, "/Ff") is PdfInteger fi ? fi.Value : 0;
        var ft = Text(Inherited(widget, "/FT"));
        var da = Text(Inherited(widget, "/DA"));
        var size = Regex.Match(da, @"([\d.]+)\s+Tf") is { Success: true } m ? double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
        var multiline = (flags & FlagMultiline) != 0;
        var isList = ft == "Ch" && (flags & FlagCombo) == 0;
        if (size <= 0) size = multiline || isList ? 10 : Math.Clamp(h * 0.62, 6, 12);
        var color = Regex.Match(da, @"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg") is { Success: true } c
            ? $"{c.Groups[1].Value} {c.Groups[2].Value} {c.Groups[3].Value} rg"
            : Regex.Match(da, @"([\d.]+)\s+g\b") is { Success: true } g ? $"{g.Groups[1].Value} g" : "0 g";

        var sb = new StringBuilder("/Tx BMC\nq\n");
        if (MkColor(widget, "/BG") is { } bg) sb.Append($"{N(bg.R)} {N(bg.G)} {N(bg.B)} rg 0 0 {N(w)} {N(h)} re f\n");
        if (MkColor(widget, "/BC") is { } bc) sb.Append($"{N(bc.R)} {N(bc.G)} {N(bc.B)} RG 1 w 0.5 0.5 {N(w - 1)} {N(h - 1)} re S\n");
        sb.Append($"1 1 {N(w - 2)} {N(h - 2)} re W n\n");
        if (isList)
        {
            var options = new List<string>();
            if (Array(Inherited(widget, "/Opt")) is { } opt)
                foreach (var o in opt.Elements) options.Add(Deref(o) is PdfArray pair && pair.Elements.Count > 1 ? Text(pair.Elements[1]) : Text(o));
            var selected = value.Split('\n').ToHashSet();
            var y = h - 2 - size * 1.15;
            foreach (var option in options)
            {
                if (selected.Contains(option)) sb.Append($"0.6 0.75 0.95 rg 1 {N(y - size * 0.25)} {N(w - 2)} {N(size * 1.15)} re f\n");
                sb.Append($"BT /Helv {N(size)} Tf {color} 3 {N(y)} Td {WinAnsiLiteral(option)} Tj ET\n");
                y -= size * 1.15;
                if (y < 0) break;
            }
        }
        else
        {
            sb.Append($"BT /Helv {N(size)} Tf {color}\n");
            var lines = multiline ? PdfAnnotator.Wrap(value, "Helvetica", size, Math.Max(10, w - 6)) : new List<string> { value.Replace("\n", " ") };
            var startY = multiline ? h - 2 - size : (h - size) / 2 + size * 0.22;
            var quad = Inherited(widget, "/Q") is PdfInteger q ? q.Value : 0;
            var lastX = 0.0;
            var lastY = 0.0;
            for (var i = 0; i < lines.Count; i++)
            {
                var lw = PdfAnnotator.MeasureStandard("Helvetica", lines[i], size);
                var x = quad switch { 1 => (w - lw) / 2, 2 => w - 3 - lw, _ => 3.0 };
                var y = startY - i * size * 1.15;
                sb.Append($"{N(x - lastX)} {N(y - lastY)} Td {WinAnsiLiteral(lines[i])} Tj\n");
                lastX = x;
                lastY = y;
            }
            sb.Append("ET\n");
        }
        sb.Append("Q\nEMC\n");
        var resources = new PdfDictionary(doc);
        var fonts = new PdfDictionary(doc);
        fonts.Elements["/Helv"] = font.Reference;
        resources.Elements["/Font"] = fonts;
        var ap = Form(doc, w, h, sb.ToString(), resources);
        var apDict = new PdfDictionary(doc);
        apDict.Elements["/N"] = ap.Reference;
        widget.Elements["/AP"] = apDict;
    }

    private static PdfDictionary EnsureAcroForm(PdfDocument doc, PdfDictionary font)
    {
        var catalog = doc.Internals.Catalog;
        var acro = Dict(catalog.Elements["/AcroForm"]);
        if (acro is null)
        {
            acro = new PdfDictionary(doc);
            doc.Internals.AddObject(acro);
            catalog.Elements["/AcroForm"] = acro.Reference;
        }
        if (Array(acro.Elements["/Fields"]) is null) acro.Elements["/Fields"] = new PdfArray(doc);
        if (!acro.Elements.ContainsKey("/DA")) acro.Elements["/DA"] = new PdfString("/Helv 0 Tf 0 g");
        var dr = Dict(acro.Elements["/DR"]);
        if (dr is null)
        {
            dr = new PdfDictionary(doc);
            acro.Elements["/DR"] = dr;
        }
        var fonts = Dict(dr.Elements["/Font"]);
        if (fonts is null)
        {
            fonts = new PdfDictionary(doc);
            dr.Elements["/Font"] = fonts;
        }
        if (!fonts.Elements.ContainsKey("/Helv")) fonts.Elements["/Helv"] = font.Reference;
        // Los visores que lo admiten regeneran las apariencias con su propio estilo.
        acro.Elements["/NeedAppearances"] = new PdfBoolean(true);
        return acro;
    }

    // ───────────────────────────── Crear y eliminar campos ─────────────────────────────

    public static byte[] AddField(byte[] bytes, PdfiumDocument mapper, int pageIndex, Rect display, PdfFieldKind kind, string name,
        IReadOnlyList<string>? options = null, string label = "", PdfButtonAction action = PdfButtonAction.None, bool multiline = false)
    {
        var doc = Open(bytes);
        var font = Helvetica(doc);
        var acro = EnsureAcroForm(doc, font);
        var existing = new HashSet<string>(Read(bytes, mapper).Select(f => f.Name), StringComparer.Ordinal);
        var unique = name;
        for (var n = 2; existing.Contains(unique); n++) unique = name + n;

        var page = doc.Pages[pageIndex];
        var a = mapper.DisplayToPdf(pageIndex, display.TopLeft);
        var b = mapper.DisplayToPdf(pageIndex, display.BottomRight);
        var w = Math.Abs(b.X - a.X);
        var h = Math.Abs(b.Y - a.Y);

        var field = new PdfDictionary(doc);
        field.Elements["/Type"] = new PdfName("/Annot");
        field.Elements["/Subtype"] = new PdfName("/Widget");
        field.Elements["/T"] = new PdfString(unique, PdfStringEncoding.Unicode);
        field.Elements["/Rect"] = RectArray(doc, a.X, a.Y, b.X, b.Y);
        field.Elements["/F"] = new PdfInteger(4);
        field.Elements["/P"] = page.Reference;
        field.Elements["/DA"] = new PdfString(kind is PdfFieldKind.CheckBox ? "/Helv 0 Tf 0 g" : "/Helv 0 Tf 0 g");
        var mk = new PdfDictionary(doc);
        mk.Elements["/BC"] = new PdfArray(doc, new PdfReal(0.45), new PdfReal(0.45), new PdfReal(0.5));
        mk.Elements["/BG"] = kind == PdfFieldKind.PushButton
            ? new PdfArray(doc, new PdfReal(0.88), new PdfReal(0.88), new PdfReal(0.9))
            : new PdfArray(doc, new PdfReal(0.93), new PdfReal(0.95), new PdfReal(1));
        field.Elements["/MK"] = mk;
        doc.Internals.AddObject(field);

        switch (kind)
        {
            case PdfFieldKind.Text:
                field.Elements["/FT"] = new PdfName("/Tx");
                field.Elements["/V"] = new PdfString("", PdfStringEncoding.Unicode);
                if (multiline) field.Elements["/Ff"] = new PdfInteger(FlagMultiline);
                BuildTextAppearance(doc, field, font, "");
                break;
            case PdfFieldKind.ComboBox:
            case PdfFieldKind.ListBox:
            {
                field.Elements["/FT"] = new PdfName("/Ch");
                if (kind == PdfFieldKind.ComboBox) field.Elements["/Ff"] = new PdfInteger(FlagCombo);
                var opt = new PdfArray(doc);
                foreach (var o in options ?? System.Array.Empty<string>()) opt.Elements.Add(new PdfString(o, PdfStringEncoding.Unicode));
                field.Elements["/Opt"] = opt;
                var first = options is { Count: > 0 } ? options[0] : "";
                field.Elements["/V"] = new PdfString(kind == PdfFieldKind.ComboBox ? first : "", PdfStringEncoding.Unicode);
                BuildTextAppearance(doc, field, font, kind == PdfFieldKind.ComboBox ? first : "");
                break;
            }
            case PdfFieldKind.CheckBox:
            {
                field.Elements["/FT"] = new PdfName("/Btn");
                field.Elements["/V"] = new PdfName("/Off");
                field.Elements["/AS"] = new PdfName("/Off");
                var border = $"0.93 0.95 1 rg 0 0 {N(w)} {N(h)} re f 0.45 0.45 0.5 RG 1 w 0.5 0.5 {N(w - 1)} {N(h - 1)} re S\n";
                var check = $"0.1 0.1 0.1 RG {N(Math.Max(1.2, Math.Min(w, h) * 0.12))} w 1 J 1 j {N(w * 0.22)} {N(h * 0.52)} m {N(w * 0.42)} {N(h * 0.28)} l {N(w * 0.8)} {N(h * 0.76)} l S\n";
                var on = Form(doc, w, h, "q " + border + check + "Q");
                var off = Form(doc, w, h, "q " + border + "Q");
                var normal = new PdfDictionary(doc);
                normal.Elements["/Yes"] = on.Reference;
                normal.Elements["/Off"] = off.Reference;
                var ap = new PdfDictionary(doc);
                ap.Elements["/N"] = normal;
                field.Elements["/AP"] = ap;
                mk.Elements["/CA"] = new PdfString("4");
                break;
            }
            case PdfFieldKind.PushButton:
            {
                field.Elements["/FT"] = new PdfName("/Btn");
                field.Elements["/Ff"] = new PdfInteger(FlagPushButton);
                var text = label.Length > 0 ? label : unique;
                mk.Elements["/CA"] = new PdfString(text, PdfStringEncoding.Unicode);
                var size = Math.Clamp(h * 0.45, 6, 14);
                var tw = PdfAnnotator.MeasureStandard("Helvetica-Bold", text, size);
                var bold = new PdfDictionary(doc);
                bold.Elements["/Type"] = new PdfName("/Font");
                bold.Elements["/Subtype"] = new PdfName("/Type1");
                bold.Elements["/BaseFont"] = new PdfName("/Helvetica-Bold");
                bold.Elements["/Encoding"] = new PdfName("/WinAnsiEncoding");
                doc.Internals.AddObject(bold);
                var resources = new PdfDictionary(doc);
                var fonts = new PdfDictionary(doc);
                fonts.Elements["/HeBo"] = bold.Reference;
                resources.Elements["/Font"] = fonts;
                var content = $"q 0.88 0.88 0.9 rg 0 0 {N(w)} {N(h)} re f 0.45 0.45 0.5 RG 1 w 0.5 0.5 {N(w - 1)} {N(h - 1)} re S BT /HeBo {N(size)} Tf 0.1 0.1 0.15 rg {N((w - tw) / 2)} {N((h - size) / 2 + size * 0.22)} Td {WinAnsiLiteral(text)} Tj ET Q";
                var ap = new PdfDictionary(doc);
                ap.Elements["/N"] = Form(doc, w, h, content, resources).Reference;
                field.Elements["/AP"] = ap;
                if (action != PdfButtonAction.None)
                {
                    var act = new PdfDictionary(doc);
                    act.Elements["/Type"] = new PdfName("/Action");
                    if (action == PdfButtonAction.ResetForm) act.Elements["/S"] = new PdfName("/ResetForm");
                    else
                    {
                        act.Elements["/S"] = new PdfName("/Named");
                        act.Elements["/N"] = new PdfName("/Print");
                    }
                    field.Elements["/A"] = act;
                }
                break;
            }
            default:
                throw new NotSupportedException("Ese tipo de campo no se puede crear.");
        }

        var annots = Array(page.Elements["/Annots"]);
        if (annots is null)
        {
            annots = new PdfArray(doc);
            page.Elements["/Annots"] = annots;
        }
        annots.Elements.Add(field.Reference!);
        Array(acro.Elements["/Fields"])!.Elements.Add(field.Reference!);
        return Save(doc);
    }

    public static byte[] RemoveField(byte[] bytes, int pageIndex, int annotIndex)
    {
        var doc = Open(bytes);
        var annots = Array(doc.Pages[pageIndex].Elements["/Annots"]);
        if (annots is null || annotIndex >= annots.Elements.Count) return bytes;
        var widget = Dict(annots.Elements[annotIndex]);
        annots.Elements.RemoveAt(annotIndex);
        if (widget is not null && Dict(doc.Internals.Catalog.Elements["/AcroForm"]) is { } acro && Array(acro.Elements["/Fields"]) is { } fields)
        {
            var field = FieldOf(widget);
            RemoveReference(fields, field);
            if (Dict(widget.Elements["/Parent"]) is { } parent && Array(parent.Elements["/Kids"]) is { } kids)
            {
                RemoveReference(kids, widget);
                if (kids.Elements.Count == 0) RemoveReference(fields, parent);
            }
        }
        return Save(doc);
    }

    private static void RemoveReference(PdfArray array, PdfDictionary target)
    {
        for (var i = array.Elements.Count - 1; i >= 0; i--)
            if (ReferenceEquals(Dict(array.Elements[i]), target)) array.Elements.RemoveAt(i);
    }
}
