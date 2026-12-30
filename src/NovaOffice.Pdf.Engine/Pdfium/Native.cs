using System.Runtime.InteropServices;

namespace NovaOffice.Pdf.Engine.Pdfium;

/// <summary>
/// Declaraciones de la API C de PDFium (pdfium.dll del paquete bblanchon.PDFium.Win32).
/// Sólo se declara lo que usa la suite. PDFium no es seguro entre hilos: todas las llamadas
/// pasan por <see cref="Pdfium.Sync"/>.
/// </summary>
internal static unsafe class Native
{
    private const string Dll = "pdfium";
    private const CallingConvention Conv = CallingConvention.StdCall;

    // ── Biblioteca y documento ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDF_InitLibrary();
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDF_GetLastError();
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDF_LoadMemDocument64(IntPtr data, nuint size, byte* password);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDF_CreateNewDocument();
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDF_CloseDocument(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_GetPageCount(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_GetSecurityHandlerRevision(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDF_GetDocPermissions(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDF_GetDocUserPermissions(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDF_GetMetaText(IntPtr doc, byte* tag, void* buffer, uint buflen);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_SaveAsCopy(IntPtr doc, FileWrite* fileWrite, uint flags);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_ImportPagesByIndex(IntPtr dest, IntPtr src, int* indices, uint length, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_MovePages(IntPtr doc, int* indices, uint length, int destIndex);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_CopyViewerPreferences(IntPtr dest, IntPtr src);

    // ── Páginas ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDF_LoadPage(IntPtr doc, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDF_ClosePage(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern float FPDF_GetPageWidthF(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern float FPDF_GetPageHeightF(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_GetRotation(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPage_SetRotation(IntPtr page, int rotate);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPage_New(IntPtr doc, int index, double width, double height);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPage_Delete(IntPtr doc, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_GenerateContent(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_DeviceToPage(IntPtr page, int startX, int startY, int sizeX, int sizeY, int rotate, int deviceX, int deviceY, out double pageX, out double pageY);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDF_PageToDevice(IntPtr page, int startX, int startY, int sizeX, int sizeY, int rotate, double pageX, double pageY, out int deviceX, out int deviceY);

    // ── Mapas de bits y renderizado ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBitmap_CreateEx(int width, int height, int format, IntPtr firstScan, int stride);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFBitmap_Destroy(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFBitmap_FillRect(IntPtr bitmap, int left, int top, int width, int height, uint color);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFBitmap_GetWidth(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFBitmap_GetHeight(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFBitmap_GetStride(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFBitmap_GetFormat(IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page, int startX, int startY, int sizeX, int sizeY, int rotate, int flags);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDF_RenderPageBitmapWithMatrix(IntPtr bitmap, IntPtr page, Matrix* matrix, RectF* clipping, int flags);

    // ── Texto ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFText_LoadPage(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFText_ClosePage(IntPtr textPage);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_CountChars(IntPtr textPage);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFText_GetUnicode(IntPtr textPage, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_IsGenerated(IntPtr textPage, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetLooseCharBox(IntPtr textPage, int index, RectF* rect);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetCharBox(IntPtr textPage, int index, out double left, out double right, out double bottom, out double top);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetCharOrigin(IntPtr textPage, int index, out double x, out double y);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetCharIndexAtPos(IntPtr textPage, double x, double y, double xTolerance, double yTolerance);
    [DllImport(Dll, CallingConvention = Conv)] public static extern double FPDFText_GetFontSize(IntPtr textPage, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFText_GetFontInfo(IntPtr textPage, int index, void* buffer, uint buflen, int* flags);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetFontWeight(IntPtr textPage, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetFillColor(IntPtr textPage, int index, out uint r, out uint g, out uint b, out uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetText(IntPtr textPage, int start, int count, ushort* result);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFText_GetTextObject(IntPtr textPage, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFText_FindStart(IntPtr textPage, ushort* findWhat, uint flags, int startIndex);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_FindNext(IntPtr handle);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetSchResultIndex(IntPtr handle);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFText_GetSchCount(IntPtr handle);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFText_FindClose(IntPtr handle);

    // ── Marcadores, destinos y vínculos ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBookmark_GetFirstChild(IntPtr doc, IntPtr bookmark);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBookmark_GetNextSibling(IntPtr doc, IntPtr bookmark);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFBookmark_GetTitle(IntPtr bookmark, void* buffer, uint buflen);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBookmark_GetDest(IntPtr doc, IntPtr bookmark);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFBookmark_GetAction(IntPtr bookmark);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFAction_GetDest(IntPtr doc, IntPtr action);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFAction_GetType(IntPtr action);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFAction_GetURIPath(IntPtr doc, IntPtr action, void* buffer, uint buflen);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFDest_GetDestPageIndex(IntPtr doc, IntPtr dest);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFDest_GetLocationInPage(IntPtr dest, out int hasX, out int hasY, out int hasZoom, out float x, out float y, out float zoom);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFLink_GetLinkAtPoint(IntPtr page, double x, double y);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFLink_GetDest(IntPtr doc, IntPtr link);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFLink_GetAction(IntPtr link);

    // ── Objetos de página ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_CountObjects(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPage_GetObject(IntPtr page, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPage_InsertObject(IntPtr page, IntPtr obj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_RemoveObject(IntPtr page, IntPtr obj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_InsertObjectAtIndex(IntPtr page, IntPtr obj, nuint index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPageObj_Destroy(IntPtr obj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_GetType(IntPtr obj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_GetBounds(IntPtr obj, out float left, out float bottom, out float right, out float top);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPageObj_Transform(IntPtr obj, double a, double b, double c, double d, double e, double f);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_GetMatrix(IntPtr obj, Matrix* matrix);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_SetMatrix(IntPtr obj, Matrix* matrix);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_SetFillColor(IntPtr obj, uint r, uint g, uint b, uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_GetFillColor(IntPtr obj, out uint r, out uint g, out uint b, out uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_SetStrokeColor(IntPtr obj, uint r, uint g, uint b, uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_SetStrokeWidth(IntPtr obj, float width);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPageObj_CreateNewRect(float x, float y, float w, float h);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPageObj_CreateNewPath(float x, float y);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPath_LineTo(IntPtr path, float x, float y);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPath_BezierTo(IntPtr path, float x1, float y1, float x2, float y2, float x3, float y3);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPath_Close(IntPtr path);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPath_SetDrawMode(IntPtr path, int fillMode, int stroke);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPageObj_NewTextObj(IntPtr doc, byte* font, float size);
    [DllImport(Dll, CallingConvention = Conv, CharSet = CharSet.Unicode)] public static extern int FPDFText_SetText(IntPtr textObj, string text);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFTextObj_GetText(IntPtr textObj, IntPtr textPage, void* buffer, uint length);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFTextObj_GetFontSize(IntPtr textObj, out float size);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFTextObj_GetFont(IntPtr textObj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFTextObj_SetTextRenderMode(IntPtr textObj, int mode);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFTextObj_GetTextRenderMode(IntPtr textObj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern nuint FPDFFont_GetBaseFontName(IntPtr font, byte* buffer, nuint length);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFFont_GetIsEmbedded(IntPtr font);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFFont_GetFlags(IntPtr font);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFFont_GetGlyphWidth(IntPtr font, uint glyph, float fontSize, out float width);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFText_LoadStandardFont(IntPtr doc, byte* font);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFText_LoadFont(IntPtr doc, byte* data, uint size, int fontType, int cid);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPageObj_CreateTextObj(IntPtr doc, IntPtr font, float fontSize);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFFont_Close(IntPtr font);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPageObj_NewImageObj(IntPtr doc);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFImageObj_SetBitmap(IntPtr* pages, int count, IntPtr imageObj, IntPtr bitmap);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFImageObj_LoadJpegFileInline(IntPtr* pages, int count, IntPtr imageObj, FileAccess* fileAccess);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFImageObj_SetMatrix(IntPtr imageObj, double a, double b, double c, double d, double e, double f);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFImageObj_GetBitmap(IntPtr imageObj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFImageObj_GetRenderedBitmap(IntPtr doc, IntPtr page, IntPtr imageObj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFImageObj_GetImagePixelSize(IntPtr imageObj, out uint width, out uint height);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPageObj_HasTransparency(IntPtr obj);

    // ── Anotaciones ──
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_GetAnnotCount(IntPtr page);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPage_GetAnnot(IntPtr page, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern void FPDFPage_CloseAnnot(IntPtr annot);
    [DllImport(Dll, CallingConvention = Conv)] public static extern IntPtr FPDFPage_CreateAnnot(IntPtr page, int subtype);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFPage_RemoveAnnot(IntPtr page, int index);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_GetSubtype(IntPtr annot);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_SetRect(IntPtr annot, RectF* rect);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_GetRect(IntPtr annot, RectF* rect);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_SetColor(IntPtr annot, int type, uint r, uint g, uint b, uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_GetColor(IntPtr annot, int type, out uint r, out uint g, out uint b, out uint a);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_AppendAttachmentPoints(IntPtr annot, QuadPoints* quad);
    [DllImport(Dll, CallingConvention = Conv)] public static extern nuint FPDFAnnot_CountAttachmentPoints(IntPtr annot);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_GetAttachmentPoints(IntPtr annot, nuint index, QuadPoints* quad);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_AddInkStroke(IntPtr annot, PointF* points, nuint count);
    [DllImport(Dll, CallingConvention = Conv, CharSet = CharSet.Unicode)] public static extern int FPDFAnnot_SetStringValue(IntPtr annot, byte* key, string value);
    [DllImport(Dll, CallingConvention = Conv)] public static extern uint FPDFAnnot_GetStringValue(IntPtr annot, byte* key, void* buffer, uint buflen);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_AppendObject(IntPtr annot, IntPtr obj);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_SetFlags(IntPtr annot, int flags);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_SetBorder(IntPtr annot, float horizontalRadius, float verticalRadius, float borderWidth);
    [DllImport(Dll, CallingConvention = Conv, CharSet = CharSet.Unicode)] public static extern int FPDFAnnot_SetAP(IntPtr annot, int appearanceMode, string? value);
    [DllImport(Dll, CallingConvention = Conv)] public static extern int FPDFAnnot_HasKey(IntPtr annot, byte* key);

    [StructLayout(LayoutKind.Sequential)]
    public struct Matrix { public float A, B, C, D, E, F; }

    [StructLayout(LayoutKind.Sequential)]
    public struct RectF { public float Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential)]
    public struct PointF { public float X, Y; }

    [StructLayout(LayoutKind.Sequential)]
    public struct QuadPoints { public float X1, Y1, X2, Y2, X3, Y3, X4, Y4; }

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    public delegate int WriteBlockFn(FileWrite* self, IntPtr data, uint size);

    [StructLayout(LayoutKind.Sequential)]
    public struct FileWrite
    {
        public int Version;
        public IntPtr WriteBlock;
    }

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    public delegate int GetBlockFn(IntPtr param, uint position, byte* buffer, uint size);

    [StructLayout(LayoutKind.Sequential)]
    public struct FileAccess
    {
        public uint FileLen;
        public IntPtr GetBlock;
        public IntPtr Param;
    }

    public const int FPDF_ANNOT = 0x01;
    public const int FPDF_LCD_TEXT = 0x02;
    public const int FPDF_PRINTING = 0x800;
    public const int FPDF_REVERSE_BYTE_ORDER = 0x10;

    public const int FPDFBitmap_BGRA = 4;

    public const uint FPDF_ERR_PASSWORD = 4;

    public const int FPDF_PAGEOBJ_TEXT = 1;
    public const int FPDF_PAGEOBJ_PATH = 2;
    public const int FPDF_PAGEOBJ_IMAGE = 3;
    public const int FPDF_PAGEOBJ_SHADING = 4;
    public const int FPDF_PAGEOBJ_FORM = 5;

    public const uint FPDF_MATCHCASE = 0x1;
    public const uint FPDF_MATCHWHOLEWORD = 0x2;

    public const uint FPDF_NO_INCREMENTAL = 2;
    public const uint FPDF_REMOVE_SECURITY = 3;

    public const uint PDFACTION_GOTO = 1;
    public const uint PDFACTION_URI = 3;
}
