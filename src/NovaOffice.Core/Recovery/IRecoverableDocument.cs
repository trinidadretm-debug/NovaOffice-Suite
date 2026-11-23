namespace NovaOffice.Core.Recovery;

/// <summary>
/// Contrato que implementa cada documento abierto (de cualquier módulo) para participar
/// en el autoguardado. La instantánea debe estar en el formato nativo del módulo
/// (.docx, .xlsx, .pptx, .pdf) para que pueda abrirse incluso fuera de la suite.
/// </summary>
public interface IRecoverableDocument
{
    /// <summary>Identificador estable mientras el documento esté abierto.</summary>
    Guid DocumentId { get; }

    /// <summary>Identificador del módulo (ver <see cref="Modules.KnownModules"/>).</summary>
    string ModuleId { get; }

    /// <summary>Nombre visible ("Informe de reparaciones.docx" o "Documento 1").</summary>
    string DisplayName { get; }

    /// <summary>Ruta del archivo original, o null si aún no se ha guardado nunca.</summary>
    string? FilePath { get; }

    /// <summary>Extensión con punto de la instantánea, por ejemplo ".docx".</summary>
    string SnapshotExtension { get; }

    /// <summary>
    /// Contador que aumenta con cada edición. El autoguardado sólo escribe cuando cambia,
    /// así no se gasta disco ni batería en documentos sin cambios.
    /// </summary>
    long ChangeStamp { get; }

    /// <summary>
    /// Escribe el contenido completo del documento en <paramref name="destination"/>.
    /// Se llama desde un hilo en segundo plano: la implementación debe capturar su estado
    /// en el hilo de la interfaz si lo necesita (por ejemplo con Dispatcher.InvokeAsync).
    /// </summary>
    Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken);
}
