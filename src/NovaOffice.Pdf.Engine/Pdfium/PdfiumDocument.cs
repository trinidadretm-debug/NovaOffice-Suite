using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.Pdf.Engine.Pdfium;

/// <summary>El PDF está protegido y la contraseña falta o no es correcta.</summary>
public sealed class PdfPasswordException(string message) : Exception(message);

/// <summary>Punto de entrada a PDFium: inicialización única y cerrojo global (PDFium no es seguro entre hilos).</summary>
public static class Pdfium
{
    public static readonly object Sync = new();
    private static bool _initialized;

    internal static void EnsureInitialized()
    {
        lock (Sync)
        {
            if (_initialized) return;
            Native.FPDF_InitLibrary();
            _initialized = true;
        }
    }

    internal static unsafe byte[] Ascii(string s)
    {
        var bytes = new byte[Encoding.UTF8.GetByteCount(s) + 1];
        Encoding.UTF8.GetBytes(s, 0, s.Length, bytes, 0);
        return bytes;
    }

    /// <summary>Lee una cadena UTF-16LE que PDFium devuelve con el patrón "pedir tamaño y luego copiar".</summary>
    internal static unsafe string ReadUtf16(Func<IntPtr, uint, uint> call)
    {
        var length = call(IntPtr.Zero, 0);
        if (length <= 2) return "";
        var buffer = new byte[length];
        fixed (byte* p = buffer) call((IntPtr)p, length);
        return Encoding.Unicode.GetString(buffer, 0, (int)length - 2);
    }
}

/// <summary>Carácter de una página con su caja en coordenadas de visualización (puntos, origen arriba a la izquierda).</summary>
public readonly record struct PdfChar(char Value, Rect Box, double FontSize, string FontName, bool Bold, bool Italic, Color Color, bool Generated);

public sealed record PdfBookmark(string Title, int PageIndex, double? Top, IReadOnlyList<PdfBookmark> Children);

public sealed record PdfLink(int? PageIndex, string? Uri);

public sealed record PdfSearchHit(int PageIndex, int CharIndex, int Length, IReadOnlyList<Rect> Rects);

/// <summary>Documento abierto en PDFium. Las páginas usan coordenadas de visualización: puntos, origen arriba a la izquierda, con el giro aplicado.</summary>
public sealed unsafe class PdfiumDocument : IDisposable
{
    private IntPtr _handle;
    private IntPtr _memory;

    private PdfiumDocument(IntPtr handle, IntPtr memory)
    {
        _handle = handle;
        _memory = memory;
    }

    internal IntPtr Handle => _handle != IntPtr.Zero ? _handle : throw new ObjectDisposedException(nameof(PdfiumDocument));

    public static PdfiumDocument Load(byte[] data, string? password = null)
    {
        Pdfium.EnsureInitialized();
        var memory = Marshal.AllocHGlobal(Math.Max(1, data.Length));
        Marshal.Copy(data, 0, memory, data.Length);
        lock (Pdfium.Sync)
        {
            IntPtr handle;
            fixed (byte* pw = password is null ? null : Pdfium.Ascii(password))
                handle = Native.FPDF_LoadMemDocument64(memory, (nuint)data.Length, pw);
            if (handle != IntPtr.Zero) return new PdfiumDocument(handle, memory);
            var error = Native.FPDF_GetLastError();
            Marshal.FreeHGlobal(memory);
            throw error switch
            {
                Native.FPDF_ERR_PASSWORD => new PdfPasswordException(password is null ? "El documento está protegido con contraseña." : "La contraseña no es correcta."),
                5 => new NotSupportedException("El PDF usa un sistema de seguridad que no se admite."),
                _ => new InvalidDataException("El archivo no es un PDF válido o está dañado."),
            };
        }
    }

    public static PdfiumDocument CreateNew()
    {
        Pdfium.EnsureInitialized();
        lock (Pdfium.Sync) return new PdfiumDocument(Native.FPDF_CreateNewDocument(), IntPtr.Zero);
    }

    /// <summary>¿Hace falta contraseña para abrir estos bytes?</summary>
    public static bool NeedsPassword(byte[] data)
    {
        try
        {
            using var _ = Load(data);
            return false;
        }
        catch (PdfPasswordException)
        {
            return true;
        }
    }

    public int PageCount
    {
        get { lock (Pdfium.Sync) return Native.FPDF_GetPageCount(Handle); }
    }

    public bool IsEncrypted
    {
        get { lock (Pdfium.Sync) return Native.FPDF_GetSecurityHandlerRevision(Handle) >= 0; }
    }

    /// <summary>Permisos del documento (bits de la norma PDF). Abierto con la contraseña de propietario: todos.</summary>
    public uint Permissions
    {
        get { lock (Pdfium.Sync) return Native.FPDF_GetDocPermissions(Handle); }
    }

    /// <summary>Permisos que el autor da a quien lo abre sin la contraseña de propietario.</summary>
    public uint UserPermissions
    {
        get { lock (Pdfium.Sync) return Native.FPDF_GetDocUserPermissions(Handle); }
    }

    /// <summary>¿El autor permite modificar el contenido? (bit 4 de los permisos).</summary>
    public bool CanModify => !IsEncrypted || (Permissions & 0x8) != 0;

    public string GetMetadata(string tag)
    {
        lock (Pdfium.Sync)
        {
            var key = Pdfium.Ascii(tag);
            fixed (byte* k = key)
            {
                var kp = k;
                return Pdfium.ReadUtf16((buf, len) => Native.FPDF_GetMetaText(Handle, kp, (void*)buf, len));
            }
        }
    }

    // ───────────────────────────── Páginas ─────────────────────────────

    internal PageHandle OpenPage(int index)
    {
        var page = Native.FPDF_LoadPage(Handle, index);
        if (page == IntPtr.Zero) throw new InvalidDataException($"No se pudo leer la página {index + 1}.");
        return new PageHandle(page);
    }

    internal readonly struct PageHandle(IntPtr page) : IDisposable
    {
        public IntPtr Page { get; } = page;
        public void Dispose() => Native.FPDF_ClosePage(Page);
    }

    /// <summary>Tamaño visible de la página en puntos (con el giro aplicado).</summary>
    public Size GetPageSize(int index)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(index);
            return new Size(Native.FPDF_GetPageWidthF(page.Page), Native.FPDF_GetPageHeightF(page.Page));
        }
    }

    public IReadOnlyList<Size> GetPageSizes()
    {
        var list = new List<Size>();
        for (var i = 0; i < PageCount; i++) list.Add(GetPageSize(i));
        return list;
    }

    /// <summary>Giro de la página en cuartos de vuelta (0–3, sentido horario).</summary>
    public int GetRotation(int index)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(index);
            return Native.FPDFPage_GetRotation(page.Page);
        }
    }

    public void SetRotation(int index, int quarterTurns)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(index);
            Native.FPDFPage_SetRotation(page.Page, ((quarterTurns % 4) + 4) % 4);
        }
    }

    public void DeletePage(int index)
    {
        lock (Pdfium.Sync) Native.FPDFPage_Delete(Handle, index);
    }

    public void InsertBlankPage(int index, double widthPt, double heightPt)
    {
        lock (Pdfium.Sync)
        {
            var page = Native.FPDFPage_New(Handle, index, widthPt, heightPt);
            Native.FPDFPage_GenerateContent(page);
            Native.FPDF_ClosePage(page);
        }
    }

    /// <summary>Mueve las páginas indicadas (en ese orden) para que empiecen en <paramref name="destIndex"/> del documento resultante.</summary>
    public void MovePages(int[] indices, int destIndex)
    {
        lock (Pdfium.Sync)
            fixed (int* p = indices)
                if (Native.FPDF_MovePages(Handle, p, (uint)indices.Length, destIndex) == 0)
                    throw new InvalidOperationException("No se pudieron mover las páginas.");
    }

    /// <summary>Copia páginas de otro documento (índices de origen) en la posición <paramref name="at"/>.</summary>
    public void ImportPages(PdfiumDocument source, int[] indices, int at)
    {
        lock (Pdfium.Sync)
            fixed (int* p = indices)
                if (Native.FPDF_ImportPagesByIndex(Handle, source.Handle, p, (uint)indices.Length, at) == 0)
                    throw new InvalidDataException("No se pudieron copiar las páginas.");
    }

    public void CopyViewerPreferences(PdfiumDocument source)
    {
        lock (Pdfium.Sync) Native.FPDF_CopyViewerPreferences(Handle, source.Handle);
    }

    // ───────────────────────────── Renderizado ─────────────────────────────

    /// <summary>Dibuja una página a <paramref name="scale"/> píxeles por punto (1 = 72 ppp).</summary>
    public BitmapSource Render(int index, double scale, bool annotations = true, bool printing = false, Color? background = null)
    {
        var (pixels, width, height, stride) = RenderBgra(index, scale, annotations, printing, background ?? Colors.White);
        var bitmap = BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, pixels, stride);
        bitmap.Freeze();
        return bitmap;
    }

    public (byte[] Pixels, int Width, int Height, int Stride) RenderBgra(int index, double scale, bool annotations, bool printing, Color background)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(index);
            var w = Math.Max(1, (int)Math.Round(Native.FPDF_GetPageWidthF(page.Page) * scale));
            var h = Math.Max(1, (int)Math.Round(Native.FPDF_GetPageHeightF(page.Page) * scale));
            var bitmap = Native.FPDFBitmap_CreateEx(w, h, Native.FPDFBitmap_BGRA, IntPtr.Zero, 0);
            if (bitmap == IntPtr.Zero) throw new OutOfMemoryException("No hay memoria para dibujar la página.");
            try
            {
                var argb = (uint)(background.A << 24 | background.R << 16 | background.G << 8 | background.B);
                Native.FPDFBitmap_FillRect(bitmap, 0, 0, w, h, argb);
                var flags = (annotations ? Native.FPDF_ANNOT : 0) | (printing ? Native.FPDF_PRINTING : 0);
                Native.FPDF_RenderPageBitmap(bitmap, page.Page, 0, 0, w, h, 0, flags);
                var stride = Native.FPDFBitmap_GetStride(bitmap);
                var pixels = new byte[stride * h];
                Marshal.Copy(Native.FPDFBitmap_GetBuffer(bitmap), pixels, 0, pixels.Length);
                return (pixels, w, h, stride);
            }
            finally
            {
                Native.FPDFBitmap_Destroy(bitmap);
            }
        }
    }

    // ───────────────────────────── Coordenadas ─────────────────────────────

    private const int Precision = 64;

    /// <summary>Punto de PDF (espacio de usuario de la página) → coordenadas de visualización.</summary>
    internal static Point ToDisplay(IntPtr page, double x, double y)
    {
        var w = (int)Math.Round(Native.FPDF_GetPageWidthF(page) * Precision);
        var h = (int)Math.Round(Native.FPDF_GetPageHeightF(page) * Precision);
        Native.FPDF_PageToDevice(page, 0, 0, w, h, 0, x, y, out var dx, out var dy);
        return new Point(dx / (double)Precision, dy / (double)Precision);
    }

    /// <summary>Coordenadas de visualización → espacio de usuario de la página.</summary>
    internal static Point ToPdf(IntPtr page, Point display)
    {
        var w = (int)Math.Round(Native.FPDF_GetPageWidthF(page) * Precision);
        var h = (int)Math.Round(Native.FPDF_GetPageHeightF(page) * Precision);
        Native.FPDF_DeviceToPage(page, 0, 0, w, h, 0, (int)Math.Round(display.X * Precision), (int)Math.Round(display.Y * Precision), out var px, out var py);
        return new Point(px, py);
    }

    internal static Rect ToDisplay(IntPtr page, double left, double bottom, double right, double top)
    {
        var a = ToDisplay(page, left, bottom);
        var b = ToDisplay(page, right, top);
        return new Rect(a, b);
    }

    public Point DisplayToPdf(int pageIndex, Point display)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(pageIndex);
            return ToPdf(page.Page, display);
        }
    }

    public Point PdfToDisplay(int pageIndex, Point pdf)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(pageIndex);
            return ToDisplay(page.Page, pdf.X, pdf.Y);
        }
    }

    // ───────────────────────────── Texto ─────────────────────────────

    public IReadOnlyList<PdfChar> GetChars(int pageIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(pageIndex);
            var text = Native.FPDFText_LoadPage(page.Page);
            if (text == IntPtr.Zero) return Array.Empty<PdfChar>();
            try
            {
                var count = Native.FPDFText_CountChars(text);
                var result = new List<PdfChar>(Math.Max(0, count));
                var nameBuffer = new byte[256];
                for (var i = 0; i < count; i++)
                {
                    var code = Native.FPDFText_GetUnicode(text, i);
                    var ch = code is > 0 and < 0x10000 ? (char)code : '�';
                    Native.RectF r;
                    Native.FPDFText_GetLooseCharBox(text, i, &r);
                    var box = ToDisplay(page.Page, r.Left, r.Bottom, r.Right, r.Top);
                    var size = Native.FPDFText_GetFontSize(text, i);
                    int flags;
                    uint len;
                    fixed (byte* nb = nameBuffer) len = Native.FPDFText_GetFontInfo(text, i, nb, (uint)nameBuffer.Length, &flags);
                    var name = len > 1 ? Encoding.UTF8.GetString(nameBuffer, 0, (int)Math.Min(len - 1, nameBuffer.Length)) : "";
                    var weight = Native.FPDFText_GetFontWeight(text, i);
                    var bold = weight >= 600 || name.Contains("Bold", StringComparison.OrdinalIgnoreCase);
                    var italic = (flags & 0x40) != 0 || name.Contains("Italic", StringComparison.OrdinalIgnoreCase) || name.Contains("Oblique", StringComparison.OrdinalIgnoreCase);
                    var color = Native.FPDFText_GetFillColor(text, i, out var cr, out var cg, out var cb, out var ca) != 0
                        ? Color.FromArgb((byte)ca, (byte)cr, (byte)cg, (byte)cb) : Colors.Black;
                    result.Add(new PdfChar(ch, box, size, name, bold, italic, color, Native.FPDFText_IsGenerated(text, i) == 1));
                }
                return result;
            }
            finally
            {
                Native.FPDFText_ClosePage(text);
            }
        }
    }

    public string GetPageText(int pageIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(pageIndex);
            var text = Native.FPDFText_LoadPage(page.Page);
            if (text == IntPtr.Zero) return "";
            try
            {
                var count = Native.FPDFText_CountChars(text);
                if (count <= 0) return "";
                var buffer = new ushort[count + 1];
                fixed (ushort* b = buffer) Native.FPDFText_GetText(text, 0, count, b);
                var chars = new char[count];
                for (var i = 0; i < count; i++) chars[i] = (char)buffer[i];
                return new string(chars).Replace("\0", "");
            }
            finally
            {
                Native.FPDFText_ClosePage(text);
            }
        }
    }

    public IReadOnlyList<PdfSearchHit> Search(string query, bool matchCase, bool wholeWord)
    {
        var hits = new List<PdfSearchHit>();
        if (string.IsNullOrEmpty(query)) return hits;
        var flags = (matchCase ? Native.FPDF_MATCHCASE : 0) | (wholeWord ? Native.FPDF_MATCHWHOLEWORD : 0);
        var pages = PageCount;
        for (var p = 0; p < pages; p++)
        {
            lock (Pdfium.Sync)
            {
                using var page = OpenPage(p);
                var text = Native.FPDFText_LoadPage(page.Page);
                if (text == IntPtr.Zero) continue;
                try
                {
                    fixed (char* q = query + "\0")
                    {
                        var handle = Native.FPDFText_FindStart(text, (ushort*)q, flags, 0);
                        if (handle == IntPtr.Zero) continue;
                        try
                        {
                            while (Native.FPDFText_FindNext(handle) != 0)
                            {
                                var start = Native.FPDFText_GetSchResultIndex(handle);
                                var count = Native.FPDFText_GetSchCount(handle);
                                hits.Add(new PdfSearchHit(p, start, count, LineRects(page.Page, text, start, count)));
                            }
                        }
                        finally
                        {
                            Native.FPDFText_FindClose(handle);
                        }
                    }
                }
                finally
                {
                    Native.FPDFText_ClosePage(text);
                }
            }
        }
        return hits;
    }

    /// <summary>Rectángulos (uno por línea) que cubren un tramo de caracteres.</summary>
    private static List<Rect> LineRects(IntPtr page, IntPtr text, int start, int count)
    {
        var rects = new List<Rect>();
        Rect? current = null;
        for (var i = start; i < start + count; i++)
        {
            Native.RectF r;
            if (Native.FPDFText_GetLooseCharBox(text, i, &r) == 0) continue;
            var box = ToDisplay(page, r.Left, r.Bottom, r.Right, r.Top);
            if (box.Width <= 0 && box.Height <= 0) continue;
            if (current is { } c && Math.Abs(c.Top - box.Top) < c.Height * 0.5 && box.Left >= c.Left - 2)
                current = Rect.Union(c, box);
            else
            {
                if (current is { } done) rects.Add(done);
                current = box;
            }
        }
        if (current is { } last) rects.Add(last);
        return rects;
    }

    // ───────────────────────────── Marcadores y vínculos ─────────────────────────────

    public IReadOnlyList<PdfBookmark> GetBookmarks()
    {
        lock (Pdfium.Sync)
        {
            var guard = new HashSet<IntPtr>();
            return ReadBookmarks(IntPtr.Zero, guard, 0);
        }
    }

    private List<PdfBookmark> ReadBookmarks(IntPtr parent, HashSet<IntPtr> guard, int depth)
    {
        var list = new List<PdfBookmark>();
        if (depth > 32) return list;
        var item = Native.FPDFBookmark_GetFirstChild(Handle, parent);
        while (item != IntPtr.Zero && guard.Add(item))
        {
            var bm = item;
            var title = Pdfium.ReadUtf16((buf, len) => Native.FPDFBookmark_GetTitle(bm, (void*)buf, len));
            var dest = Native.FPDFBookmark_GetDest(Handle, item);
            if (dest == IntPtr.Zero)
            {
                var action = Native.FPDFBookmark_GetAction(item);
                if (action != IntPtr.Zero) dest = Native.FPDFAction_GetDest(Handle, action);
            }
            var page = dest == IntPtr.Zero ? -1 : Native.FPDFDest_GetDestPageIndex(Handle, dest);
            double? top = null;
            if (dest != IntPtr.Zero && page >= 0 && Native.FPDFDest_GetLocationInPage(dest, out _, out var hasY, out _, out _, out var y, out _) != 0 && hasY != 0)
            {
                using var p = OpenPage(page);
                top = ToDisplay(p.Page, 0, y).Y;
            }
            list.Add(new PdfBookmark(title, page, top, ReadBookmarks(item, guard, depth + 1)));
            item = Native.FPDFBookmark_GetNextSibling(Handle, item);
        }
        return list;
    }

    public PdfLink? GetLinkAt(int pageIndex, Point display)
    {
        lock (Pdfium.Sync)
        {
            using var page = OpenPage(pageIndex);
            var pdf = ToPdf(page.Page, display);
            var link = Native.FPDFLink_GetLinkAtPoint(page.Page, pdf.X, pdf.Y);
            if (link == IntPtr.Zero) return null;
            var dest = Native.FPDFLink_GetDest(Handle, link);
            if (dest != IntPtr.Zero) return new PdfLink(Native.FPDFDest_GetDestPageIndex(Handle, dest), null);
            var action = Native.FPDFLink_GetAction(link);
            if (action == IntPtr.Zero) return null;
            switch (Native.FPDFAction_GetType(action))
            {
                case Native.PDFACTION_GOTO:
                    var d = Native.FPDFAction_GetDest(Handle, action);
                    return d == IntPtr.Zero ? null : new PdfLink(Native.FPDFDest_GetDestPageIndex(Handle, d), null);
                case Native.PDFACTION_URI:
                    var len = Native.FPDFAction_GetURIPath(Handle, action, null, 0);
                    if (len <= 1) return null;
                    var buffer = new byte[len];
                    fixed (byte* b = buffer) Native.FPDFAction_GetURIPath(Handle, action, b, len);
                    return new PdfLink(null, Encoding.UTF8.GetString(buffer, 0, (int)len - 1));
                default:
                    return null;
            }
        }
    }

    // ───────────────────────────── Guardar ─────────────────────────────

    private static MemoryStream? _saveTarget;
    private static readonly Native.WriteBlockFn WriteBlock = (_, data, size) =>
    {
        var buffer = new byte[size];
        Marshal.Copy(data, buffer, 0, (int)size);
        _saveTarget!.Write(buffer, 0, buffer.Length);
        return 1;
    };

    /// <summary>Guarda una copia completa. Con <paramref name="removeSecurity"/> se quita el cifrado.</summary>
    public byte[] Save(bool removeSecurity = false)
    {
        lock (Pdfium.Sync)
        {
            using var ms = new MemoryStream();
            _saveTarget = ms;
            try
            {
                var fw = new Native.FileWrite { Version = 1, WriteBlock = Marshal.GetFunctionPointerForDelegate(WriteBlock) };
                if (Native.FPDF_SaveAsCopy(Handle, &fw, removeSecurity ? Native.FPDF_REMOVE_SECURITY : Native.FPDF_NO_INCREMENTAL) == 0)
                    throw new IOException("PDFium no pudo guardar el documento.");
            }
            finally
            {
                _saveTarget = null;
            }
            return ms.ToArray();
        }
    }

    public void Dispose()
    {
        lock (Pdfium.Sync)
        {
            if (_handle != IntPtr.Zero) Native.FPDF_CloseDocument(_handle);
            _handle = IntPtr.Zero;
            if (_memory != IntPtr.Zero) Marshal.FreeHGlobal(_memory);
            _memory = IntPtr.Zero;
        }
    }
}
