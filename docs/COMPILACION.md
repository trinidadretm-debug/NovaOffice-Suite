# Compilación, ejecución e instalación

## Requisitos

- Windows 10 (1809 o posterior) u 11, 64 bits.
- **Visual Studio 2026** con la carga de trabajo **“Desarrollo de escritorio de .NET”**,
  o sólo el **.NET 10 SDK** si prefieres la línea de comandos.
- Para el instalador: **Inno Setup 6.3+** (gratuito).

`global.json` pide el SDK 10.0.302 o una revisión posterior de .NET 10 (`rollForward: latestFeature`).
Visual Studio 2022 no puede compilar para .NET 10.

## Visual Studio 2026

1. Abre `NovaOffice.sln`.
2. Clic derecho en **NovaOffice.App** → *Establecer como proyecto de inicio*.
3. **F5** para depurar o **Ctrl+F5** para ejecutar.
4. Pruebas: menú *Prueba → Ejecutar todas las pruebas* (Explorador de pruebas).

## Línea de comandos

```powershell
dotnet build NovaOffice.sln
```

```powershell
dotnet test tests\NovaOffice.Core.Tests
```

```powershell
dotnet run --project src\NovaOffice.App
```

### Carpeta de datos alternativa (modo portátil o pruebas)

Por defecto los datos están en `%LOCALAPPDATA%\NovaOffice`. Para usar otra carpeta (por ejemplo
en una memoria USB o para probar sin tocar tus datos reales):

```powershell
$env:NOVAOFFICE_DATA_DIR = "D:\NovaOfficeDatos"; dotnet run --project src\NovaOffice.App
```

## Licencias de terceros incluidas

| Componente | Uso | Licencia |
|---|---|---|
| DocumentFormat.OpenXml | Leer y guardar .docx | MIT |
| WeCantSpell.Hunspell | Corrector ortográfico | MPL 1.1 / GPL 2 / LGPL 2.1 (se usa bajo MPL) |
| Diccionarios RLA-ES (es_DO, es_ES) | Ortografía en español | GPL 3 / LGPL 3 / MPL 1.1 (se usa bajo MPL) |
| Diccionario SCOWL (en_US) | Ortografía en inglés | Licencia permisiva de SCOWL (ver README_en_US.txt) |
| CommunityToolkit.Mvvm, Microsoft.Data.Sqlite | MVVM y base de datos | MIT |
| PDFium (binarios bblanchon.PDFium.Win32) | Dibujo y edición de PDF | BSD-3 / Apache 2.0 (binarios MIT) |
| PDFsharp 6 | Estructura, formularios, cifrado y firma de PDF | MIT |
| System.Security.Cryptography.Pkcs / ProtectedData | Firma digital y clave de IA cifrada | MIT |

Los textos de licencia de los diccionarios se copian junto a ellos en `Dictionaries\`.

## Generar el instalador

```powershell
.\installer\build-installer.ps1
```

El script ejecuta las pruebas, publica la aplicación **self-contained** (incluye .NET 10, por lo que
el equipo de destino no necesita internet ni instalar nada más), la precompila con ReadyToRun y
compila `installer\NovaOffice.iss`. El resultado queda en `installer\output\NovaOffice-Setup-<versión>.exe`.

La versión se escribe sólo en `Directory.Build.props`.

**Firma (opcional).** Sin firmar, Windows SmartScreen avisa al instalar. Con un certificado de firma de código en el
almacén de Windows y el SDK de Windows instalado, su huella firma la aplicación, el instalador y el desinstalador:

```powershell
.\installer\build-installer.ps1 -CertificateThumbprint <huella>
```

**Comprobación automática.** `.github/workflows/ci.yml` compila y pasa todas las pruebas en cada cambio de `main`.

El instalador:
- Se instala por usuario sin permisos de administrador (o para todos, si se elige).
- Crea acceso directo en Inicio y, opcionalmente, en el escritorio, con el icono de la suite.
- Registra NovaOffice para `.docx/.dotx/.rtf/.odt`, `.xlsx/.xltx/.csv/.ods`, `.pptx/.potx/.odp` y `.pdf` (casillas
  opcionales), cada tipo con su propio icono, y lo da de alta en **Configuración > Aplicaciones >
  Aplicaciones predeterminadas**. Si una extensión no tiene programa asignado, NovaOffice queda como
  predeterminado; si ya hay otro (por ejemplo Office), Windows 10/11 no permite imponerlo: al final del
  asistente se puede marcar «Elegir NovaOffice como aplicación predeterminada», que abre esa página.
- Los iconos se generan con `tools\icongen` (`dotnet run -- <carpeta>`), y quedan en `src\NovaOffice.App\Assets`.
- Al desinstalar **no** borra `%LOCALAPPDATA%\NovaOffice` (configuración, recuperación e historial).

## Asistente de IA local con Ollama o LM Studio

La suite habla con cualquier servidor compatible con la API de OpenAI en `localhost`. Ollama es el
recomendado porque funciona sin internet una vez descargado el modelo.

1. Descarga e instala Ollama para Windows desde https://ollama.com/download (con internet, una sola vez).
2. Descarga un modelo según la memoria del equipo:

| RAM del equipo | Modelo recomendado | Comando |
|---|---|---|
| 8 GB | Qwen3 4B (buen español, rápido) | `ollama pull qwen3:4b` |
| 16 GB | Qwen3 8B o Gemma 3 12B | `ollama pull qwen3:8b` |
| 32 GB o GPU con 12 GB+ | Qwen3 14B / Gemma 3 27B | `ollama pull qwen3:14b` |

   Si existe una versión más reciente de estas familias, usa la equivalente en tamaño.

3. Comprueba que responde:

```powershell
ollama run qwen3:4b "Corrige: ayer recomendo el libro a mi ermano"
```

4. En NovaOffice → Configuración → **Asistente de IA**: proveedor **Ollama** (la dirección
   `http://localhost:11434/v1` se rellena sola), pulse **Probar y listar modelos**, elija el modelo y **Guardar**.
5. Abra un documento y pulse **Alt+A** (o el botón del asistente en la barra de pestañas, o la pestaña **IA**).

**LM Studio** también sirve: activa su servidor local (pestaña *Developer → Start server*) y usa
`http://localhost:1234/v1`.

Si no hay ningún modelo disponible, la suite muestra un aviso y todas las demás funciones siguen
funcionando con normalidad.

**Proveedores en la nube (opcionales)**: OpenAI, Anthropic, OpenRouter u otro compatible. Escriba su clave en
Configuración (se guarda cifrada para su usuario de Windows). Con la nube, el texto que envíe al asistente sale del
equipo y necesita internet; la gramática mientras se escribe sólo funciona con proveedores locales.

**Velocidad**: en un equipo sin tarjeta gráfica, un modelo de 4–8 mil millones de parámetros tarda de segundos a
un par de minutos por respuesta (la primera vez, más, porque se carga en memoria). El panel muestra el texto a medida
que llega y tiene botón **Detener**. Los modelos más grandes corrigen y traducen mejor.
