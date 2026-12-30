using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace NovaOffice.Calc.Engine;

/// <summary>
/// Contraseña de «Proteger hoja», con el mismo cálculo que Excel (SHA-512 con sal y repeticiones; y el resumen
/// antiguo de 16 bits al comprobar archivos viejos). Evita cambios por descuido; no cifra el contenido.
/// </summary>
public static class SheetPassword
{
    private const int SpinCount = 100_000;

    /// <summary>Atributos de la protección para guardar en la hoja. Sin contraseña, cualquiera puede quitarla.</summary>
    public static IReadOnlyDictionary<string, string> Create(string password)
    {
        var attributes = new Dictionary<string, string>();
        if (password.Length > 0)
        {
            var salt = RandomNumberGenerator.GetBytes(16);
            attributes["algorithmName"] = "SHA-512";
            attributes["hashValue"] = Convert.ToBase64String(Hash(HashAlgorithmName.SHA512, password, salt, SpinCount));
            attributes["saltValue"] = Convert.ToBase64String(salt);
            attributes["spinCount"] = SpinCount.ToString(CultureInfo.InvariantCulture);
        }
        attributes["sheet"] = "1";
        attributes["objects"] = "1";
        attributes["scenarios"] = "1";
        return attributes;
    }

    public static bool HasPassword(IReadOnlyDictionary<string, string> protection) =>
        protection.ContainsKey("hashValue") || protection.ContainsKey("password");

    public static bool Verify(IReadOnlyDictionary<string, string> protection, string password)
    {
        if (!HasPassword(protection)) return true;
        if (protection.TryGetValue("password", out var legacy))
            return int.TryParse(legacy, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var expected) && expected == LegacyHash(password);
        try
        {
            var algorithm = protection.GetValueOrDefault("algorithmName", "SHA-512").ToUpperInvariant() switch
            {
                "SHA-512" => HashAlgorithmName.SHA512, "SHA-384" => HashAlgorithmName.SHA384, "SHA-256" => HashAlgorithmName.SHA256, "SHA-1" => HashAlgorithmName.SHA1,
                _ => throw new FormatException(),
            };
            var spins = int.TryParse(protection.GetValueOrDefault("spinCount"), out var n) ? Math.Clamp(n, 0, 10_000_000) : 0;
            var hash = Hash(algorithm, password, Convert.FromBase64String(protection.GetValueOrDefault("saltValue", "")), spins);
            return CryptographicOperations.FixedTimeEquals(hash, Convert.FromBase64String(protection["hashValue"]));
        }
        catch (FormatException) { return false; }
    }

    private static byte[] Hash(HashAlgorithmName algorithm, string password, byte[] salt, int spins)
    {
        using var hasher = IncrementalHash.CreateHash(algorithm);
        hasher.AppendData(salt);
        hasher.AppendData(Encoding.Unicode.GetBytes(password));
        var hash = hasher.GetHashAndReset();
        for (var i = 0; i < spins; i++)
        {
            hasher.AppendData(hash);
            hasher.AppendData(BitConverter.GetBytes(i));
            hash = hasher.GetHashAndReset();
        }
        return hash;
    }

    private static int LegacyHash(string password)
    {
        var hash = 0;
        for (var i = password.Length - 1; i >= 0; i--)
        {
            hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
            hash ^= password[i];
        }
        hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
        return hash ^ password.Length ^ 0xCE4B;
    }
}
