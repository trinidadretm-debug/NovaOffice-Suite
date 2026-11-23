using System.Globalization;
using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using NovaOffice.Pdf.Engine.Pdfium;
using PdfSharp.Drawing;
using PdfSharp.Pdf.Annotations;
using PdfSharp.Pdf.Signatures;
using static NovaOffice.Pdf.Engine.Editing.SharpHelpers;

namespace NovaOffice.Pdf.Engine.Editing;

/// <summary>Permisos al proteger un PDF.</summary>
public sealed record PdfProtection(string UserPassword, string OwnerPassword, bool AllowPrint, bool AllowCopy, bool AllowEdit, bool AllowAnnotations, bool AllowForms);

public sealed record PdfSignatureRequest(X509Certificate2 Certificate, int PageIndex, System.Windows.Rect DisplayRect, string Reason, string Location, string Contact, bool Visible);

/// <summary>Resultado de verificar una firma digital.</summary>
public sealed record PdfSignatureInfo(
    string Signer,
    DateTime? SignedAt,
    bool IntegrityValid,
    bool CoversWholeDocument,
    bool CertificateTrusted,
    string CertificateDetails,
    string Reason,
    string Error);

/// <summary>Contraseñas, permisos y firmas digitales.</summary>
public static class PdfSecurity
{
    /// <summary>Cifra con AES-256 (PDF 2.0 / Acrobat X+) y los permisos elegidos.</summary>
    public static byte[] Protect(byte[] bytes, PdfProtection protection)
    {
        if (string.IsNullOrEmpty(protection.UserPassword) && string.IsNullOrEmpty(protection.OwnerPassword))
            throw new ArgumentException("Indique al menos una contraseña.");
        var doc = Open(bytes);
        var settings = doc.SecuritySettings;
        settings.UserPassword = protection.UserPassword ?? "";
        // Sin contraseña de propietario, los permisos no protegerían nada: se genera una aleatoria.
        settings.OwnerPassword = string.IsNullOrEmpty(protection.OwnerPassword)
            ? (string.IsNullOrEmpty(protection.UserPassword) ? Convert.ToHexString(RandomNumberGenerator.GetBytes(16)) : protection.UserPassword + "#" + Convert.ToHexString(RandomNumberGenerator.GetBytes(8)))
            : protection.OwnerPassword;
        settings.PermitPrint = protection.AllowPrint;
        settings.PermitFullQualityPrint = protection.AllowPrint;
        settings.PermitExtractContent = protection.AllowCopy;
        settings.PermitModifyDocument = protection.AllowEdit;
        settings.PermitAssembleDocument = protection.AllowEdit;
        settings.PermitAnnotations = protection.AllowAnnotations;
        settings.PermitFormsFill = protection.AllowForms || protection.AllowAnnotations;
        doc.SecurityHandler.SetEncryptionToV5();
        return Save(doc);
    }

    /// <summary>Quita la contraseña y los permisos (hace falta haber abierto el documento con ella).</summary>
    public static byte[] RemoveProtection(byte[] bytes, string? password)
    {
        using var doc = PdfiumDocument.Load(bytes, password);
        return doc.Save(removeSecurity: true);
    }

    // ───────────────────────────── Firma digital ─────────────────────────────

    /// <summary>Certificados personales de Windows con clave privada (los que sirven para firmar).</summary>
    public static IReadOnlyList<X509Certificate2> SigningCertificates()
    {
        using var store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
        store.Open(OpenFlags.ReadOnly);
        var now = DateTime.Now;
        return store.Certificates.Where(c => c.HasPrivateKey && c.NotAfter > now && c.NotBefore < now).ToList();
    }

    /// <summary>
    /// Firma el documento (CMS/PKCS#7 desprendido, SHA-256). La firma debe ser el último cambio:
    /// cualquier edición posterior la invalida.
    /// </summary>
    public static async Task<byte[]> SignAsync(byte[] bytes, PdfSignatureRequest request)
    {
        var doc = Open(bytes);
        using var mapper = PdfiumDocument.Load(bytes);
        var pageHeight = doc.Pages[request.PageIndex].Height.Point;
        var a = mapper.DisplayToPdf(request.PageIndex, request.DisplayRect.TopLeft);
        var b = mapper.DisplayToPdf(request.PageIndex, request.DisplayRect.BottomRight);
        var left = Math.Min(a.X, b.X);
        var top = pageHeight - Math.Max(a.Y, b.Y);
        var signer = new CmsSigner(request.Certificate);
        var options = new DigitalSignatureOptions
        {
            PageIndex = request.PageIndex,
            Reason = request.Reason,
            Location = request.Location,
            ContactInfo = request.Contact,
            AppName = "NovaOffice Suite",
            Rectangle = request.Visible ? new XRect(left, top, Math.Abs(b.X - a.X), Math.Abs(b.Y - a.Y)) : new XRect(0, 0, 0, 0),
            AppearanceHandler = new Appearance(signer.CertificateName, request.Reason, request.Location),
        };
        DigitalSignatureHandler.ForDocument(doc, signer, options);
        using var ms = new MemoryStream();
        await doc.SaveAsync(ms, false);
        return ms.ToArray();
    }

    private sealed class CmsSigner(X509Certificate2 certificate) : IDigitalSigner
    {
        public string CertificateName => certificate.GetNameInfo(X509NameType.SimpleName, false);

        public Task<int> GetSignatureSizeAsync()
        {
            // Tamaño real de una firma de prueba (cadena incluida) con margen para el sello de tiempo.
            var sample = Sign(new MemoryStream(new byte[] { 1, 2, 3 }));
            return Task.FromResult(sample.Length + 4096);
        }

        public Task<byte[]> GetSignatureAsync(Stream stream) => Task.FromResult(Sign(stream));

        private byte[] Sign(Stream stream)
        {
            // El flujo de PDFsharp (RangedStream) no admite CopyTo: se lee a mano.
            using var ms = new MemoryStream();
            stream.Position = 0;
            var buffer = new byte[81920];
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) ms.Write(buffer, 0, read);
            var content = new ContentInfo(ms.ToArray());
            var cms = new SignedCms(content, detached: true);
            var signer = new System.Security.Cryptography.Pkcs.CmsSigner(SubjectIdentifierType.IssuerAndSerialNumber, certificate)
            {
                DigestAlgorithm = new Oid("2.16.840.1.101.3.4.2.1"), // SHA-256
                IncludeOption = X509IncludeOption.WholeChain,
            };
            signer.SignedAttributes.Add(new Pkcs9SigningTime(DateTime.UtcNow));
            cms.ComputeSignature(signer, silent: false);
            return cms.Encode();
        }
    }

    /// <summary>Apariencia visible de la firma: nombre, fecha, motivo y lugar.</summary>
    private sealed class Appearance(string name, string reason, string location) : IAnnotationAppearanceHandler
    {
        public void DrawAppearance(XGraphics gfx, XRect rect)
        {
            var accent = XColor.FromArgb(0xB4, 0x12, 0x3A);
            gfx.DrawRectangle(new XPen(accent, 1), new XSolidBrush(XColor.FromArgb(0xFF, 0xFB, 0xF3, 0xF5)), rect);
            var big = new XFont("Segoe UI", Math.Clamp(rect.Height * 0.22, 6, 14), XFontStyleEx.Bold);
            var small = new XFont("Segoe UI", Math.Clamp(rect.Height * 0.13, 5, 9), XFontStyleEx.Regular);
            var x = rect.X + 6;
            var y = rect.Y + 4;
            gfx.DrawString("Firmado digitalmente por", small, XBrushes.DimGray, new XRect(x, y, rect.Width - 12, small.Height), XStringFormats.TopLeft);
            y += small.Height + 1;
            gfx.DrawString(name, big, new XSolidBrush(accent), new XRect(x, y, rect.Width - 12, big.Height), XStringFormats.TopLeft);
            y += big.Height + 1;
            var details = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.GetCultureInfo("es-DO"));
            if (reason.Length > 0) details += " · " + reason;
            if (location.Length > 0) details += " · " + location;
            gfx.DrawString(details, small, XBrushes.DimGray, new XRect(x, y, rect.Width - 12, small.Height), XStringFormats.TopLeft);
        }
    }

    /// <summary>Verifica todas las firmas: integridad (hash), alcance (si se modificó después) y confianza del certificado.</summary>
    public static IReadOnlyList<PdfSignatureInfo> Verify(byte[] bytes)
    {
        var result = new List<PdfSignatureInfo>();
        var text = Encoding.Latin1.GetString(bytes);
        foreach (Match m in Regex.Matches(text, @"/ByteRange\s*\[\s*(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*\]"))
        {
            long a = long.Parse(m.Groups[1].Value), b = long.Parse(m.Groups[2].Value), c = long.Parse(m.Groups[3].Value), d = long.Parse(m.Groups[4].Value);
            if (a != 0 || b <= 0 || c <= b || c + d > bytes.Length)
            {
                result.Add(new PdfSignatureInfo("(desconocido)", null, false, false, false, "", "", "El rango de bytes de la firma no es válido."));
                continue;
            }
            // /Contents <hex> ocupa exactamente el hueco entre los dos rangos.
            var hex = text.Substring((int)b, (int)(c - b)).Trim('<', '>', ' ', '\r', '\n');
            byte[] der;
            try
            {
                der = Convert.FromHexString(hex.Length % 2 == 0 ? hex : hex + "0");
            }
            catch (FormatException)
            {
                result.Add(new PdfSignatureInfo("(desconocido)", null, false, false, false, "", "", "El contenido de la firma está dañado."));
                continue;
            }
            der = TrimDer(der);
            var signed = new byte[b + d];
            Buffer.BlockCopy(bytes, 0, signed, 0, (int)b);
            Buffer.BlockCopy(bytes, (int)c, signed, (int)b, (int)d);
            var whole = c + d >= bytes.Length - 2 || IsOnlyTrailer(bytes, c + d);
            var reason = Regex.Match(text.Substring(Math.Max(0, m.Index - 600), Math.Min(1200, text.Length - Math.Max(0, m.Index - 600))), @"/Reason\s*\(([^)]*)\)") is { Success: true } rm ? rm.Groups[1].Value : "";
            try
            {
                var cms = new SignedCms(new ContentInfo(signed), detached: true);
                cms.Decode(der);
                var info = cms.SignerInfos[0];
                var cert = info.Certificate;
                var valid = true;
                var error = "";
                try
                {
                    info.CheckSignature(verifySignatureOnly: true);
                }
                catch (CryptographicException ex)
                {
                    valid = false;
                    error = "La firma no coincide con el contenido: el documento se modificó. " + ex.Message;
                }
                var trusted = false;
                var details = "";
                if (cert is not null)
                {
                    using var chain = new X509Chain();
                    chain.ChainPolicy.RevocationMode = X509RevocationMode.NoCheck; // sin conexión
                    chain.ChainPolicy.ExtraStore.AddRange(cms.Certificates);
                    trusted = chain.Build(cert);
                    details = $"Emitido por: {cert.GetNameInfo(X509NameType.SimpleName, true)}\nVálido del {cert.NotBefore:d} al {cert.NotAfter:d}\nHuella: {cert.Thumbprint}";
                    if (!trusted && chain.ChainStatus.Length > 0) details += "\n" + string.Join("; ", chain.ChainStatus.Select(s => s.StatusInformation.Trim()).Distinct());
                }
                DateTime? when = null;
                foreach (var attr in info.SignedAttributes)
                    if (attr.Oid.Value == "1.2.840.113549.1.9.5" && attr.Values.Count > 0)
                        when = new Pkcs9SigningTime(attr.Values[0].RawData).SigningTime.ToLocalTime();
                result.Add(new PdfSignatureInfo(cert?.GetNameInfo(X509NameType.SimpleName, false) ?? "(desconocido)", when, valid, whole, trusted, details, reason, error));
            }
            catch (CryptographicException ex)
            {
                result.Add(new PdfSignatureInfo("(desconocido)", null, false, whole, false, "", reason, "No se pudo leer la firma: " + ex.Message));
            }
        }
        return result;
    }

    private static bool IsOnlyTrailer(byte[] bytes, long from)
    {
        // Tras la firma sólo puede venir el final de su propia revisión (xref, trailer, %%EOF).
        var tail = Encoding.Latin1.GetString(bytes, (int)from, bytes.Length - (int)from);
        var eof = tail.IndexOf("%%EOF", StringComparison.Ordinal);
        return eof >= 0 && tail[(eof + 5)..].Trim().Length == 0;
    }

    /// <summary>Recorta el relleno de ceros tras la estructura DER.</summary>
    private static byte[] TrimDer(byte[] der)
    {
        if (der.Length < 2 || der[0] != 0x30) return der;
        int length, header;
        if (der[1] < 0x80) { length = der[1]; header = 2; }
        else
        {
            var n = der[1] & 0x7F;
            if (n == 0 || n > 4 || der.Length < 2 + n) return der;
            length = 0;
            for (var i = 0; i < n; i++) length = (length << 8) | der[2 + i];
            header = 2 + n;
        }
        var total = header + length;
        return total <= der.Length ? der[..total] : der;
    }
}
