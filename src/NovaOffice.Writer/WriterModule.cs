using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Templates;

namespace NovaOffice.Writer;

/// <summary>Registro de NovaWriter en la suite.</summary>
public sealed class WriterModule : IDocumentModule
{
    private readonly WriterServices _services;

    public WriterModule(WriterServices services) => _services = services;

    public ModuleDescriptor Descriptor => KnownModules.Writer;

    public IDocumentTab CreateNew(TemplateInfo? template)
    {
        if (template?.FilePath is { } file)
        {
            // Plantilla del usuario: se abre una copia sin título para no sobrescribirla.
            var model = WriterDocument.Load(File.ReadAllBytes(file), Path.GetExtension(file));
            return new WriterDocument(model, null, _services, startDirty: true, displayName: template.Name);
        }

        if (template is not null)
            return new WriterDocument(WriterTemplates.Create(template.Id), null, _services, startDirty: true, displayName: template.Name);

        return new WriterDocument(WriterDocumentModel.CreateBlank(), null, _services);
    }

    public async Task<IDocumentTab> OpenAsync(string path, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(path, cancellationToken);
        var extension = Path.GetExtension(path);
        var model = WriterDocument.Load(bytes, extension);

        // Una plantilla .dotx se abre como documento nuevo basado en ella.
        if (extension.Equals(".dotx", StringComparison.OrdinalIgnoreCase))
            return new WriterDocument(model, null, _services, startDirty: true, displayName: Path.GetFileNameWithoutExtension(path));
        return new WriterDocument(model, path, _services);
    }

    public async Task<IDocumentTab> OpenRecoveredAsync(string snapshotPath, string? originalPath, string displayName,
        CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(snapshotPath, cancellationToken);
        var model = WriterDocument.Load(bytes, ".docx");
        return new WriterDocument(model, originalPath, _services, startDirty: true, displayName: displayName);
    }
}
