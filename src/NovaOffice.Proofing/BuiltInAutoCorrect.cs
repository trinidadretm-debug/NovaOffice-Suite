namespace NovaOffice.Proofing;

/// <summary>
/// Lista integrada de reemplazos. Sólo incluye errores inequívocos (palabras que no existen),
/// para no "corregir" algo que el usuario escribió a propósito. El usuario puede editarla.
/// </summary>
public static class BuiltInAutoCorrect
{
    /// <summary>Súbelo al añadir entradas: se cargarán una vez sin pisar cambios del usuario.</summary>
    public const int Version = 1;

    public static readonly IReadOnlyDictionary<string, string> Entries = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        // Símbolos
        ["(c)"] = "©", ["(r)"] = "®", ["(tm)"] = "™", ["-->"] = "→", ["<--"] = "←", ["=>"] = "⇒",
        ["1/2"] = "½", ["1/4"] = "¼", ["3/4"] = "¾",

        // Español: errores frecuentes
        ["haiga"] = "haya", ["haigan"] = "hayan", ["nadien"] = "nadie", ["porfavor"] = "por favor", ["osea"] = "o sea",
        ["aveces"] = "a veces", ["talvez"] = "tal vez", ["enserio"] = "en serio", ["sinembargo"] = "sin embargo",
        ["atravez"] = "a través", ["através"] = "a través", ["deacuerdo"] = "de acuerdo", ["nosé"] = "no sé",
        ["hechar"] = "echar", ["vallan"] = "vayan",
        ["aprovar"] = "aprobar", ["ojala"] = "ojalá", ["quizas"] = "quizás", ["tambien"] = "también",
        ["despues"] = "después", ["aqui"] = "aquí", ["ahi"] = "ahí", ["asi"] = "así", ["ademas"] = "además",
        ["atras"] = "atrás", ["jamas"] = "jamás", ["detras"] = "detrás", ["dificil"] = "difícil", ["facil"] = "fácil",
        ["util"] = "útil", ["arbol"] = "árbol", ["lapiz"] = "lápiz", ["tecnico"] = "técnico", ["tecnica"] = "técnica",
        ["electrico"] = "eléctrico", ["electrica"] = "eléctrica", ["telefono"] = "teléfono", ["musica"] = "música",
        ["rapido"] = "rápido", ["basicamente"] = "básicamente", ["practicamente"] = "prácticamente",
        ["unicamente"] = "únicamente", ["informacion"] = "información", ["educacion"] = "educación",
        ["atencion"] = "atención", ["direccion"] = "dirección", ["relacion"] = "relación", ["solucion"] = "solución",
        ["situacion"] = "situación", ["reparacion"] = "reparación", ["instalacion"] = "instalación",
        ["cotizacion"] = "cotización", ["facturacion"] = "facturación", ["garantia"] = "garantía", ["dias"] = "días",
        ["numeros"] = "números", ["energia"] = "energía", ["compañia"] = "compañía", ["economico"] = "económico",
        ["Republica"] = "República",

        // Inglés
        ["teh"] = "the", ["adn"] = "and", ["recieve"] = "receive", ["wich"] = "which", ["seperate"] = "separate",
        ["definately"] = "definitely", ["occured"] = "occurred", ["untill"] = "until", ["dont"] = "don't",
        ["doesnt"] = "doesn't", ["thier"] = "their", ["becuase"] = "because",
    };
}
