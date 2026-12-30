using System.Formats.Asn1;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Windows;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;

namespace NovaOffice.Pdf.Tests;

/// <summary>Contraseñas, permisos, firmas y sellos de tiempo: nada se pierde al guardar.</summary>
public class SecurityTests
{
    private static X509Certificate2 Certificate(string name, bool timestamping = false)
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=" + name, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        if (timestamping) request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(new OidCollection { new Oid("1.3.6.1.5.5.7.3.8") }, critical: true));
        return request.CreateSelfSigned(DateTimeOffset.Now.AddDays(-1), DateTimeOffset.Now.AddYears(1));
    }

    [Fact]
    public async Task Firmar_un_pdf_protegido_conserva_la_contrasena_y_la_firma()
    {
        using var cert = Certificate("Ana");
        var protection = new PdfProtection("leer", "mandar", true, false, true, true, true);
        var file = await PdfSecurity.SignAsync(EditingTests.Sample(1), new PdfSignatureRequest(cert, 0, new Rect(100, 100, 200, 60), "Motivo", "", "", true), protection);

        Assert.Throws<PdfPasswordException>(() => PdfiumDocument.Load(file));
        using (var doc = PdfiumDocument.Load(file, "leer")) Assert.Equal(1, doc.PageCount);
        var info = Assert.Single(PdfSecurity.Verify(file));
        Assert.True(info.IntegrityValid, info.Error);
        Assert.True(info.CoversWholeDocument);
        Assert.Equal("Ana", info.Signer);
    }

    [Fact]
    public void Abrir_con_la_contrasena_de_propietario_no_cambia_la_de_los_lectores()
    {
        var file = PdfSecurity.Protect(EditingTests.Sample(1), new PdfProtection("leer", "mandar", true, false, false, true, true));

        var known = PdfProtection.FromFile(file, "mandar", "leer")!;
        Assert.Equal(("leer", "mandar", false, false, false), (known.UserPassword, known.OwnerPassword, known.AllowCopy, known.AllowEdit, known.ReaderPasswordUnknown));

        Assert.True(PdfProtection.FromFile(file, "mandar")!.ReaderPasswordUnknown);

        var saved = PdfSecurity.Protect(PdfSecurity.RemoveProtection(file, "mandar"), known);
        using var reader = PdfiumDocument.Load(saved, "leer");
        Assert.False(reader.CanModify);
        using var owner = PdfiumDocument.Load(saved, "mandar");
        Assert.True(owner.CanModify);
    }

    [Fact]
    public void Un_pdf_sin_contrasena_pero_con_restricciones_las_conserva()
    {
        var file = PdfSecurity.Protect(EditingTests.Sample(1), new PdfProtection("", "mandar", true, false, true, true, true));
        var protection = PdfProtection.FromFile(file, null)!;
        Assert.Equal("", protection.UserPassword);
        Assert.False(protection.AllowCopy);
        var saved = PdfSecurity.Protect(PdfSecurity.RemoveProtection(file, null), protection);
        Assert.False(PdfProtection.FromFile(saved, null)!.AllowCopy);
    }

    [Fact]
    public void La_contrasena_de_lectura_no_levanta_las_restricciones()
    {
        var file = PdfSecurity.Protect(EditingTests.Sample(1), new PdfProtection("leer", "mandar", true, false, true, true, true));
        var protection = PdfProtection.FromFile(file, "leer")!;
        Assert.Equal("leer", protection.UserPassword);
        Assert.NotEqual("leer", protection.OwnerPassword);
    }

    [Theory]
    [InlineData("/ByteRange [0 99999999999999999999999 5 5]")]
    [InlineData("/ByteRange [0 10 9223372036854775807 9223372036854775807]")]
    [InlineData("/ByteRange [0 5 40 2] <3003020100>")]
    public void Una_firma_absurda_no_impide_abrir(string content)
    {
        var info = Assert.Single(PdfSecurity.Verify(Encoding.Latin1.GetBytes(content + new string(' ', 30))));
        Assert.False(info.IntegrityValid);
    }

    [Fact]
    public async Task La_firma_lleva_el_sello_de_tiempo_de_la_autoridad()
    {
        using var cert = Certificate("Ana");
        using var authority = Certificate("Autoridad de prueba", timestamping: true);
        using var http = new HttpClient(new FakeAuthority(authority));
        var file = await PdfSecurity.SignAsync(EditingTests.Sample(1), new PdfSignatureRequest(cert, 0, Rect.Empty, "", "", "", false) { TimestampServer = "http://sello.prueba/" }, null, http);
        var info = Assert.Single(PdfSecurity.Verify(file));
        Assert.True(info.IntegrityValid, info.Error);
        Assert.Equal(SealedAt.LocalDateTime, info.TimestampedAt);
        Assert.Equal("Autoridad de prueba", info.TimestampAuthority);

        using var broken = new HttpClient(new FakeAuthority(null));
        await Assert.ThrowsAsync<InvalidOperationException>(() => PdfSecurity.SignAsync(EditingTests.Sample(1),
            new PdfSignatureRequest(cert, 0, Rect.Empty, "", "", "", false) { TimestampServer = "http://sello.prueba/" }, null, broken));
    }

    private static readonly DateTimeOffset SealedAt = new(DateTime.UtcNow.Date, TimeSpan.Zero);

    /// <summary>Autoridad de sellado de mentira: responde como un servidor RFC 3161, sin red.</summary>
    private sealed class FakeAuthority(X509Certificate2? certificate) : HttpMessageHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage message, CancellationToken cancellationToken)
        {
            if (certificate is null) return new HttpResponseMessage(HttpStatusCode.InternalServerError);
            Assert.True(Rfc3161TimestampRequest.TryDecode(await message.Content!.ReadAsByteArrayAsync(cancellationToken), out var request, out _));
            var info = new Rfc3161TimestampTokenInfo(new Oid("1.2.3.4"), request!.HashAlgorithmId, request.GetMessageHash(), new byte[] { 1 },
                SealedAt, nonce: request.GetNonce());
            var cms = new SignedCms(new ContentInfo(new Oid("1.2.840.113549.1.9.16.1.4"), info.Encode()));
            var signer = new CmsSigner(SubjectIdentifierType.IssuerAndSerialNumber, certificate) { DigestAlgorithm = new Oid("2.16.840.1.101.3.4.2.1"), IncludeOption = X509IncludeOption.EndCertOnly };
            var id = new AsnWriter(AsnEncodingRules.DER); // signingCertificateV2, con SHA-256 implícito
            using (id.PushSequence())
            using (id.PushSequence())
            using (id.PushSequence())
                id.WriteOctetString(SHA256.HashData(certificate.RawData));
            signer.SignedAttributes.Add(new AsnEncodedData("1.2.840.113549.1.9.16.2.47", id.Encode()));
            cms.ComputeSignature(signer);
            var reply = new AsnWriter(AsnEncodingRules.DER);
            using (reply.PushSequence())
            {
                using (reply.PushSequence()) reply.WriteInteger(0);
                reply.WriteEncodedValue(cms.Encode());
            }
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(reply.Encode()) };
        }
    }
}
