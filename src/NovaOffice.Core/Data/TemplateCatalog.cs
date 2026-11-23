using NovaOffice.Core.Modules;

namespace NovaOffice.Core.Data;

public sealed record TemplateInfo(string Id, string Name, string ModuleId, string Category, string Description,
    string? FilePath, bool IsBuiltIn, int SortOrder);

/// <summary>
/// Galería de plantillas. Las integradas se registran aquí con su metadato; el contenido
/// de cada una lo genera su módulo (por ejemplo NovaWriter genera el currículum .docx).
/// El usuario puede añadir plantillas propias desde un archivo.
/// </summary>
public sealed class TemplateCatalog
{
    private readonly NovaDatabase _db;

    public static readonly IReadOnlyList<TemplateInfo> BuiltIn = new[]
    {
        new TemplateInfo("writer.curriculum", "Currículum", KnownModules.WriterId, "Personal", "Currículum moderno de una página", null, true, 10),
        new TemplateInfo("writer.carta", "Carta formal", KnownModules.WriterId, "Personal", "Carta con membrete y firma", null, true, 20),
        new TemplateInfo("writer.contrato", "Contrato de servicios", KnownModules.WriterId, "Negocios", "Contrato con cláusulas y firmas", null, true, 30),
        new TemplateInfo("calc.factura", "Factura", KnownModules.CalcId, "Negocios", "Factura con ITBIS y totales en RD$", null, true, 40),
        new TemplateInfo("calc.presupuesto", "Presupuesto", KnownModules.CalcId, "Negocios", "Cotización de materiales y mano de obra", null, true, 50),
        new TemplateInfo("calc.calendario", "Calendario", KnownModules.CalcId, "Personal", "Calendario anual imprimible", null, true, 60),
        new TemplateInfo("calc.presupuesto-familiar", "Presupuesto familiar", KnownModules.CalcId, "Personal", "Ingresos, gastos y ahorro del mes", null, true, 70),
        new TemplateInfo("slides.negocio", "Presentación de negocio", KnownModules.SlidesId, "Negocios", "Propuesta de servicios en 8 diapositivas", null, true, 80),
    };

    public TemplateCatalog(NovaDatabase db)
    {
        _db = db;
        SeedBuiltIn();
    }

    public IReadOnlyList<TemplateInfo> GetAll(string? moduleId = null) =>
        _db.Query("""
            SELECT Id, Name, ModuleId, Category, Description, FilePath, IsBuiltIn, SortOrder FROM Templates
            WHERE $m IS NULL OR ModuleId = $m ORDER BY SortOrder, Name
            """,
            r => new TemplateInfo(r.GetString(0), r.GetString(1), r.GetString(2), r.GetString(3), r.GetString(4),
                r.IsDBNull(5) ? null : r.GetString(5), r.GetInt64(6) != 0, (int)r.GetInt64(7)),
            ("$m", moduleId));

    /// <summary>Registra un archivo del usuario como plantilla. Devuelve la plantilla creada.</summary>
    public TemplateInfo AddUserTemplate(string name, string filePath, string templatesFolder)
    {
        var module = KnownModules.FindByExtension(Path.GetExtension(filePath))
                     ?? throw new NotSupportedException("Tipo de archivo no compatible con ninguna aplicación de la suite.");
        Directory.CreateDirectory(templatesFolder);
        var id = "user." + Guid.NewGuid().ToString("N");
        var target = Path.Combine(templatesFolder, id + Path.GetExtension(filePath));
        File.Copy(filePath, target);
        var info = new TemplateInfo(id, name, module.Id, "Mis plantillas", Path.GetFileName(filePath), target, false, 1000);
        _db.Execute("""
            INSERT INTO Templates(Id, Name, ModuleId, Category, Description, FilePath, IsBuiltIn, SortOrder)
            VALUES($i, $n, $m, $c, $d, $f, 0, $s)
            """,
            ("$i", info.Id), ("$n", info.Name), ("$m", info.ModuleId), ("$c", info.Category),
            ("$d", info.Description), ("$f", info.FilePath), ("$s", info.SortOrder));
        return info;
    }

    public void RemoveUserTemplate(string id)
    {
        var template = GetAll().FirstOrDefault(t => t.Id == id);
        if (template is null || template.IsBuiltIn) return;
        _db.Execute("DELETE FROM Templates WHERE Id = $i", ("$i", id));
        if (template.FilePath is not null && File.Exists(template.FilePath)) File.Delete(template.FilePath);
    }

    private void SeedBuiltIn()
    {
        using var connection = _db.Open();
        using var tx = connection.BeginTransaction();
        foreach (var t in BuiltIn)
        {
            using var cmd = NovaDatabase.Create(connection, """
                INSERT INTO Templates(Id, Name, ModuleId, Category, Description, FilePath, IsBuiltIn, SortOrder)
                VALUES($i, $n, $m, $c, $d, NULL, 1, $s)
                ON CONFLICT(Id) DO UPDATE SET Name = excluded.Name, ModuleId = excluded.ModuleId,
                    Category = excluded.Category, Description = excluded.Description, SortOrder = excluded.SortOrder
                """,
                ("$i", t.Id), ("$n", t.Name), ("$m", t.ModuleId), ("$c", t.Category), ("$d", t.Description),
                ("$s", t.SortOrder));
            cmd.Transaction = tx;
            cmd.ExecuteNonQuery();
        }
        tx.Commit();
    }
}
