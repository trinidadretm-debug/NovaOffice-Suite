using NovaOffice.Proofing;

namespace NovaOffice.Writer.Tests;

public class ProofingFixture
{
    public static readonly string DictionariesFolder = Path.Combine(AppContext.BaseDirectory, "Dictionaries");
    public SpellChecker EsDo { get; } = SpellChecker.Load(DictionariesFolder, ProofingLanguage.Find("es-DO"));
    public SpellChecker EnUs { get; } = SpellChecker.Load(DictionariesFolder, ProofingLanguage.Find("en-US"));
}

public class ProofingTests : IClassFixture<ProofingFixture>
{
    private readonly ProofingFixture _f;

    public ProofingTests(ProofingFixture f) => _f = f;

    private AutoCorrectEngine Engine(AutoCorrectOptions? options = null)
    {
        var replacements = new Dictionary<string, string>(BuiltInAutoCorrect.Entries);
        return new AutoCorrectEngine(_f.EsDo.IsCorrect, w => _f.EsDo.Suggest(w, 6), () => replacements,
            options ?? new AutoCorrectOptions());
    }

    [Theory]
    [InlineData("reparación", true)]
    [InlineData("Dominicana", true)]
    [InlineData("computadora", true)]
    [InlineData("recomendó", true)]
    [InlineData("recomendo", false)]
    [InlineData("ermano", false)]
    [InlineData("Ayer", true)]
    public void Ortografia_espanol(string word, bool expected) => Assert.Equal(expected, _f.EsDo.IsCorrect(word));

    [Fact]
    public void Sugerencias_y_diccionario_personal()
    {
        Assert.Contains("hermano", _f.EsDo.Suggest("ermano"));
        Assert.Contains("Hermano", _f.EsDo.Suggest("Ermano"));
        Assert.False(_f.EsDo.IsCorrect("Juanillo"));
        _f.EsDo.AddPersonalWord("Juanillo");
        Assert.True(_f.EsDo.IsCorrect("Juanillo"));
        Assert.True(_f.EnUs.IsCorrect("receive"));
        Assert.False(_f.EnUs.IsCorrect("recieve"));
    }

    [Fact]
    public void Tokenizador_omite_urls_numeros_y_siglas()
    {
        var words = TextTokenizer.Words("Visite www.ejemplo.com o escriba a ana@correo.do; la ONU tiene 3x4 sedes d'Artagnan bien-estar")
            .Select(w => w.Text).ToList();
        Assert.Equal(new[] { "Visite", "o", "escriba", "a", "la", "tiene", "sedes", "d'Artagnan", "bien-estar" }, words);
    }

    [Fact]
    public void Autocorrige_tildes_comunes()
    {
        var c = Engine().OnWordCompleted("Ayer el técnico recomendo");
        Assert.NotNull(c);
        Assert.Equal("recomendó", c!.Replacement);
        Assert.Equal("recomendo", c.Original);
        Assert.Equal(16, c.Start);
    }

    [Fact]
    public void Mayuscula_al_inicio_de_oracion_pero_no_tras_abreviaturas()
    {
        var engine = Engine();
        Assert.Equal("Hola", engine.OnWordCompleted("hola")!.Replacement);
        Assert.Equal("Mañana", engine.OnWordCompleted("Listo. mañana")!.Replacement);
        Assert.Equal("Dónde", engine.OnWordCompleted("¿dónde")!.Replacement);
        Assert.Null(engine.OnWordCompleted("El Sr. pérez"));
        Assert.Null(engine.OnWordCompleted("Compré pan, leche, etc. luego"));
        Assert.Null(engine.OnWordCompleted("Hoy es un buen día"));
    }

    [Fact]
    public void Lista_de_reemplazos_y_simbolos()
    {
        var engine = Engine();
        Assert.Equal("haya", engine.OnWordCompleted("No creo que haiga")!.Replacement);
        Assert.Equal("Haya", engine.OnWordCompleted("Haiga")!.Replacement);
        Assert.Equal("©", engine.OnWordCompleted("Todos los derechos (c)")!.Replacement);
        Assert.Equal("También", engine.OnWordCompleted("Bien. tambien")!.Replacement);
    }

    [Fact]
    public void Dos_mayusculas_iniciales_y_doble_espacio()
    {
        var engine = Engine();
        Assert.Equal("Santo", engine.OnWordCompleted("SAnto")!.Replacement);
        Assert.True(engine.ShouldSuppressSpace("Hola "));
        Assert.False(engine.ShouldSuppressSpace("Hola"));
    }

    [Fact]
    public void No_toca_urls_ni_numeros_y_respeta_opciones()
    {
        var engine = Engine();
        Assert.Null(engine.OnWordCompleted("Visite www.novaoffice.do"));
        Assert.Null(engine.OnWordCompleted("Son 25kg"));
        var off = Engine(new AutoCorrectOptions { Enabled = false });
        Assert.Null(off.OnWordCompleted("hola recomendo"));
        Assert.False(off.ShouldSuppressSpace("a "));
        var noCaps = Engine(new AutoCorrectOptions { CapitalizeSentences = false });
        Assert.Null(noCaps.OnWordCompleted("hola"));
    }

    [Fact]
    public void Gramatica_local_espanol()
    {
        var checker = new LocalGrammarChecker();
        var es = ProofingLanguage.Find("es-DO");
        var issues = checker.Check("Fui a el mercado de el pueblo y y compré pan ,leche. Que hora es?", es);
        Assert.Contains(issues, i => i.Text == "a el" && i.Suggestions[0] == "al");
        Assert.Contains(issues, i => i.Text == "de el" && i.Suggestions[0] == "del");
        Assert.Contains(issues, i => i.Text == "y y");
        Assert.Contains(issues, i => i.Message.Contains("espacio antes"));
        Assert.Contains(issues, i => i.Message.Contains("Falta un espacio"));
        Assert.Contains(issues, i => i.Message.Contains("«¿»"));
        Assert.Empty(checker.Check("El precio es 1,5 millones. ¿Qué hora es? De él depende.", es));
    }

    [Fact]
    public void Gramatica_local_ingles()
    {
        var issues = new LocalGrammarChecker().Check("i bought a apple and a university book.", ProofingLanguage.Find("en-US"));
        Assert.Contains(issues, i => i.Suggestions.Contains("an apple"));
        Assert.Contains(issues, i => i.Suggestions.Contains("I"));
        Assert.DoesNotContain(issues, i => i.Text.Contains("university"));
    }
}
