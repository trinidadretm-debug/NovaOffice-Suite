# Arquitectura de NovaOffice Suite

Aplicación de escritorio para Windows 10/11 en **C# / .NET 10 / WPF** con patrón **MVVM**.
Funciona 100 % sin conexión. Todo el estado del usuario vive en `%LOCALAPPDATA%\NovaOffice`.

## Estructura de carpetas

```
NovaOffice Suite/
├─ NovaOffice.sln
├─ global.json                     Fija el SDK .NET 10 (Visual Studio 2026 o línea de comandos)
├─ Directory.Build.props           Opciones comunes (C# latest, nullable, versión)
├─ src/
│  ├─ NovaOffice.Core/             Núcleo compartido, sin dependencias de interfaz
│  │  ├─ Storage/                  AtomicFileWriter (guardado a prueba de apagones), AppPaths, AppLog
│  │  ├─ Recovery/                 AutoSaveService, RecoveryStore, SessionGuard, IRecoverableDocument
│  │  ├─ Versioning/               VersionHistoryService (últimas 20 versiones por documento)
│  │  ├─ Data/                     SQLite: configuración, recientes, plantillas, diccionario personal
│  │  ├─ Modules/                  Contratos de módulo (IDocumentModule, IDocumentTab) y registro
│  │  ├─ Undo/                     UndoRedoManager ilimitado, común a todos los módulos
│  │  ├─ Localization/             Localizer (idiomas en archivos JSON)
│  │  ├─ Platform/                 SingleInstance (una instancia + paso de archivos por tubería)
│  │  └─ CoreServices.cs           Raíz de composición y ciclo "guardar" completo
│  ├─ NovaOffice.Proofing/         Revisión compartida por todos los módulos (sin interfaz)
│  │  ├─ SpellChecker.cs           Hunspell (WeCantSpell) + diccionario personal
│  │  ├─ AutoCorrectEngine.cs      Autocorrección (lógica pura, probada)
│  │  ├─ GrammarChecker.cs         Reglas locales de gramática/estilo (IGrammarChecker; IA en fase 6)
│  │  ├─ ProofingService.cs        Une todo y se sincroniza con Configuración
│  │  └─ Dictionaries/             es_DO, es_ES, en_US (.dic/.aff) con sus licencias
│  ├─ NovaOffice.Writer/           NovaWriter
│  │  ├─ Model/                    WriterDocumentModel, estilos, página, encabezado/pie, comentarios, notas
│  │  ├─ IO/                       DocxWriter/DocxReader (Open XML SDK), RTF y TXT
│  │  ├─ Editing/                  EditorController, control de cambios, comentarios, ortografía al vuelo,
│  │  │                            tabla de contenido, notas al pie, formas, mapa texto↔posición
│  │  ├─ Printing/                 Paginación con encabezado/pie, impresión, vista previa XPS
│  │  ├─ Templates/                Currículum, carta formal, contrato
│  │  ├─ ViewModels/ y Views/      Cinta (Inicio, Insertar, Diseño, Formato, Revisar, Vista), diálogos
│  │  └─ WriterModule/Document     Registro en la suite e IDocumentTab
│  ├─ NovaOffice.UI/               Componentes WPF compartidos: estilos de cinta (color por módulo) y DialogBuilder
│  ├─ NovaOffice.Calc.Engine/      Motor de NovaCalc sin interfaz (probado sin WPF)
│  │  ├─ Model.cs                  Libro, hojas dispersas, celdas, estilos, formato condicional, validación, gráficos
│  │  ├─ Formulas/                 Analizador (español/inglés), evaluador matricial, motor con dependencias
│  │  ├─ Functions/                ~200 funciones por categoría con ayuda en español
│  │  ├─ NumberFormat.cs           Formatos estilo Excel (RD$, %, fechas, secciones y colores) e interpretación de lo escrito
│  │  ├─ Operations.cs             Filas/columnas, copiar/pegar, series, ordenar, filtrar, dinámicas, buscar, CSV
│  │  └─ IO/                       XlsxWriter/XlsxReader (Open XML SDK) y gráficos DrawingML
│  ├─ NovaOffice.Calc/             Interfaz de NovaCalc
│  │  ├─ Views/SheetGrid.cs        Cuadrícula virtualizada dibujada a mano (paneles inmovilizados, combinadas…)
│  │  ├─ Views/ChartView.cs        Dibujo de los 6 tipos de gráfico
│  │  ├─ Views/CalcView.xaml       Cinta, barra de fórmulas, editor con autocompletado, pestañas de hojas
│  │  ├─ ViewModels/               Comandos con deshacer (cambio de rango o copia del libro)
│  │  └─ CalcDocument/Templates    IDocumentTab, módulo y plantillas
│  ├─ NovaOffice.Slides.Engine/    Motor de NovaSlides sin interfaz (probado sin WPF)
│  │  ├─ Model.cs                  Presentación, tema, diapositivas, formas, texto, imágenes, tablas, gráficos,
│  │  │                            multimedia, grupos, animaciones y transiciones (unidades en puntos)
│  │  ├─ Themes.cs                 8 temas integrados y fábrica de diseños/marcadores
│  │  ├─ SlidesTemplates.cs        Plantilla «Presentación de negocio»
│  │  └─ IO/                       PptxWriter/PptxReader (PresentationML con herencia diseño→patrón) y AnimationXml
│  ├─ NovaOffice.Slides/           Interfaz de NovaSlides
│  │  ├─ Rendering/                SlideRenderer (un solo dibujo para editor, miniaturas, presentación, PNG e
│  │  │                            impresión), geometrías de las formas, imágenes y portadas
│  │  ├─ Views/SlideCanvas.cs      Lienzo: selección, asas, giro, guías inteligentes, inserción y edición de texto
│  │  ├─ Views/FlowConvert.cs      Texto del modelo ↔ FlowDocument editable (con la revisión de NovaWriter)
│  │  ├─ Views/SlidesView.xaml     Cinta, miniaturas, clasificador, notas, panel de animación
│  │  ├─ Show/                     Escenario con transiciones y animaciones, ventana a pantalla completa,
│  │  │                            vista del moderador, monitores y vistas previas
│  │  └─ SlidesDocument.cs         IDocumentTab, deshacer por copias y módulo
│  ├─ NovaOffice.Pdf.Engine/       Motor PDF (net10.0-windows)
│  │  ├─ Writing/                  Escritor PDF propio: árbol visual de WPF → PDF vectorial (texto con fuentes
│  │  │                            TrueType incrustadas en subconjunto, degradados, transparencias, imágenes),
│  │  │                            marcadores, vínculos, notas, PDF/A-2b (perfil sRGB y XMP)
│  │  ├─ Pdfium/                   P/Invoke de PDFium: dibujo, texto, búsqueda, marcadores, vínculos, objetos de
│  │  │                            página, anotaciones, sellos, marcas de agua, ocultación, OCR invisible
│  │  └─ Editing/                  Con PDFsharp: formularios AcroForm, contraseñas AES-256, firma digital CMS y
│  │                               verificación, marcadores, metadatos; combinar/dividir; PDF/A desde PDF
│  ├─ NovaOffice.Pdf/              Interfaz de NovaPDF (net10.0-windows10.0.19041: OCR de Windows)
│  │  ├─ Views/PdfViewer.cs        Visor continuo, dibujo en segundo plano, herramientas, edición en línea
│  │  ├─ Views/PdfView.xaml        Cinta, panel lateral (páginas, índice, notas, búsqueda)
│  │  ├─ Conversion/               PDF → Word/Excel/PowerPoint, OCR (Windows.Media.Ocr), escáner (WIA)
│  │  └─ PdfDocument.cs            IDocumentTab: los bytes del PDF son el estado; deshacer por copias
│  ├─ NovaOffice.AI/               Asistente de IA (sin interfaz)
│  │  ├─ Providers.cs              API compatible con OpenAI (Ollama, LM Studio, OpenAI, OpenRouter) y Anthropic,
│  │  │                            con respuesta en flujo y filtro del razonamiento <think>
│  │  ├─ AiService.cs              Proveedor configurado, comprobación y modelos; clave cifrada con DPAPI
│  │  ├─ AiTasks.cs                Instrucciones (redactar, corregir, traducir por lotes, fórmulas, diapositivas,
│  │  │                            notas, chat) y lectura tolerante del JSON de los modelos
│  │  └─ AiGrammarChecker.cs       Gramática con IA en segundo plano (cola, pausa, sólo proveedores locales)
│  └─ NovaOffice.App/              Shell WPF (ejecutable NovaOffice.exe)
│     ├─ Themes/                   Light.xaml, Dark.xaml (mismas claves) y Controls.xaml (estilos); el contraste alto
│     │                            de Windows lo pinta ThemeService con los colores del sistema
│     ├─ Languages/                es.json (base), en.json — añadir un idioma = añadir un JSON
│     ├─ Services/                 ThemeService, DialogService, TrExtension ({s:Tr Clave}), conversores
│     ├─ Assistant/                Panel del asistente (Redactar, Corregir, Traducir, Preguntar, Fórmulas/Diapositivas)
│     ├─ ViewModels/               MainViewModel (shell), HomePage, Recovery, Settings, pestañas
│     └─ Views/                    HomeTabView, HomePageView, RecoveryView/Window, SettingsView
├─ tests/
│  ├─ NovaOffice.Core.Tests/       xUnit: guardado atómico, recuperación, versiones, SQLite, deshacer
│  ├─ NovaOffice.Writer.Tests/     xUnit: .docx validado con OpenXmlValidator, ida y vuelta, ortografía,
│  │                               autocorrección y control de cambios tecleando en un RichTextBox real
│  ├─ NovaOffice.Calc.Tests/       xUnit: fórmulas frente a Excel, .xlsx validado, operaciones, plantillas
│  ├─ NovaOffice.Slides.Tests/     xUnit: .pptx/.potx validado, ida y vuelta, herencia de marcadores,
│  │                               edición de texto, dibujo en todos los temas, lógica de la presentación
│  ├─ NovaOffice.AI.Tests/         xUnit: formato de cada API, errores, JSON tolerante, traducción por lotes,
│  │                               gramática y lo que el asistente aplica (y deshace) en los cuatro módulos
│  ├─ NovaOffice.Pdf.Tests/        xUnit: escritor PDF/PDF-A, edición, anotaciones, formularios, firma, cifrado,
│  │                               ocultación, conversiones y exportación desde los otros módulos
│  └─ NovaOffice.PowerLossSimulator/  Proceso que se "apaga" a la fuerza durante el guardado
├─ installer/                      NovaOffice.iss (Inno Setup) y build-installer.ps1
└─ docs/                           Esta documentación
```

### Proyectos que se añaden en las fases siguientes

| Fase | Proyecto | Contenido |
|---|---|---|
| 2 ✅ | `NovaOffice.Writer` | Procesador de textos + `NovaOffice.Proofing` (Hunspell, autocorrección) |
| 3 ✅ | `NovaOffice.Calc` + `NovaOffice.Calc.Engine` | Hoja de cálculo, motor de fórmulas, gráficos |
| 4 ✅ | `NovaOffice.Slides` + `NovaOffice.Slides.Engine` | Presentaciones, animaciones, modo presentador |
| 5 ✅ | `NovaOffice.Pdf` + `NovaOffice.Pdf.Engine` | Visor/editor PDF (PDFium + PDFsharp), OCR (Windows), exportación PDF/PDF-A |
| 6 ✅ | `NovaOffice.AI` + panel en `NovaOffice.App` | Proveedores Ollama / LM Studio / nube, panel lateral y gramática con IA |

Cada módulo implementa `IDocumentModule` y se registra en `CoreServices.Modules` al arrancar.
El shell ya contiene todo el flujo (crear, abrir, restaurar, guardar, cerrar, deshacer) contra
esos contratos, por lo que añadir un módulo no exige cambiar el núcleo.

## Protección contra cortes de energía (requisito crítico)

```
Edición ─► ChangeStamp++ ─► AutoSaveService (cada 30 s, sólo si hubo cambios)
                                │
                                ▼
                     RecoveryStore: Recovery\{id}\
                        1. instantánea .docx/.xlsx… (escritura atómica)
                        2. manifest.json con SHA-256 (escritura atómica)

Ctrl+S ─► CoreServices.SaveDocumentAsync
             1. módulo.SaveToAsync  → AtomicFileWriter (temporal + flush + MoveFileEx)
             2. VersionHistoryService → copia en Versions\{hash}\ (máx. 20)
             3. borra la recuperación de ese documento
             4. actualiza Recientes
```

**AtomicFileWriter**
1. Escribe el contenido completo en `.<nombre>.<guid>.novatmp` en la misma carpeta.
2. Fuerza el vaciado a disco (`FileOptions.WriteThrough` + `Flush(true)`).
3. Sustituye el original con `MoveFileEx(MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH)`,
   que en NTFS es una operación atómica registrada en el diario del sistema de archivos.

Si la luz se va en el paso 1 o 2, el original no se ha tocado; el temporal huérfano se borra al
volver a abrir la suite o la carpeta. Si se va durante el paso 3, NTFS deja el archivo viejo o el
nuevo completo, nunca una mezcla.

**Detección de cierre inesperado**: `SessionGuard` crea `session.lock` al arrancar y lo borra al
salir con normalidad. Si al arrancar existe (y el proceso que lo creó ya no vive), la sesión
anterior terminó de golpe y se muestra el diálogo *“La aplicación se cerró inesperadamente”*.
Las instantáneas se verifican con SHA-256: una copia dañada se descarta y se ofrece la anterior.

**SQLite** usa `journal_mode=WAL` y `synchronous=FULL`: una transacción confirmada sobrevive
a un apagón y una a medias se descarta sin corromper la base.

**Apagado de Windows / errores**: `OnSessionEnding` y los manejadores de excepciones no
controladas fuerzan una última ronda de autoguardado (con límite de tiempo) antes de salir.

## NovaWriter: decisiones de diseño

- **Editor**: `RichTextBox` de WPF con `FlowDocument`. Deshacer/rehacer ilimitado (`UndoLimit = -1`), adaptado al
  contrato `IUndoRedo` del shell. Cada operación de la cinta va dentro de `BeginChange/EndChange`: un solo Ctrl+Z.
- **Formato .docx**: `DocxWriter`/`DocxReader` traducen entre el FlowDocument y Open XML. Los estilos se
  reconocen por su nombre interno de Word ("heading 1"), así abren bien documentos creados con Word en español
  (cuyo id es "Ttulo1"). Comentarios, control de cambios, notas al pie, encabezados con campos PAGE/NUMPAGES,
  listas multinivel (numbering.xml), tablas e imágenes se escriben como Word los espera. Las formas se guardan
  como imagen PNG con sus datos en la descripción alternativa, para que Word las muestre y NovaWriter las
  recupere como formas editables.
- **Impresión**: se pagina una copia del documento (ida y vuelta por .docx, así se imprime exactamente lo que se
  guarda) y un `DocumentPaginator` añade encabezado, pie y número de página. La tabla de contenido usa esa misma
  paginación para calcular los números de página. Limitación conocida: WPF no reparte notas al pie por página;
  al imprimir se agrupan al final del documento (en el .docx sí son notas al pie reales).
- **Revisión al vuelo**: `ProofingController` revisa en lotes de 150 párrafos con prioridad baja y guarda el
  resultado por párrafo; un `Adorner` dibuja las ondas rojas/azules y el resaltado de comentarios.
- **Autocorrección**: se decide en el evento `TextChanged`, a partir de lo que ya se insertó. El RichTextBox
  encola las pulsaciones rápidas y la barra espaciadora no genera `PreviewTextInput`, así que decidir en el evento
  de tecla daba resultados erróneos al escribir deprisa. Las tildes sólo se corrigen cuando la palabra no existe
  y hay una única sugerencia que difiere sólo en tildes (recomendo → recomendó).
- **Control de cambios**: cada `Run` insertado o eliminado lleva un `TrackedChange` en `Tag`; aceptar o rechazar
  quita la marca o el texto. Se exporta como `w:ins`/`w:del` con autor y fecha.

## NovaCalc: decisiones de diseño

- **Motor separado de la interfaz** (`NovaOffice.Calc.Engine`, net10.0 sin WPF): se prueba rápido y lo podrá usar
  NovaPDF para convertir y la IA para generar fórmulas.
- **Fórmulas**: se guardan como árbol sintáctico. Se muestran en español (`=SI(SUMA(A1:A3)>0,…)`) y se escriben en
  el .xlsx en inglés con el prefijo `_xlfn.` cuando Excel lo exige. El separador de argumentos es «,» (en República
  Dominicana el decimal es el punto) y también se acepta «;».
- **Recálculo**: cada fórmula registra sus precedentes; al cambiar una celda se recalcula sólo la cadena
  dependiente (más las volátiles HOY, AHORA, ALEATORIO, DESREF, INDIRECTO). Los ciclos se marcan con #CIRC!.
- **Operaciones con rangos**: los operadores trabajan elemento a elemento, lo que permite
  `SUMAPRODUCTO((A2:A9="Norte")*C2:C9)`.
- **Cuadrícula**: un `FrameworkElement` que dibuja sólo las filas y columnas visibles con posiciones acumuladas
  dispersas (`Axis`), por lo que una hoja de un millón de filas no consume más que una pequeña.
- **Deshacer ilimitado**: los cambios en celdas guardan sólo esas celdas; los estructurales (insertar filas,
  ordenar, hojas, gráficos) guardan una copia del libro.
- **Tablas dinámicas**: resumen estático en una hoja nueva con su definición guardada (parte XML personalizada
  del .xlsx) para poder «Actualizar». Excel muestra el resumen como celdas normales.

## NovaSlides: decisiones de diseño

- **Motor separado** (`NovaOffice.Slides.Engine`, net10.0): el modelo usa puntos (16:9 = 960 × 540 pt, igual que
  PowerPoint; 1 pt = 12 700 EMU) y colores que pueden ser del tema (`accent1`, `tx1`…), por eso cambiar de tema
  recolorea toda la presentación y el .pptx conserva las referencias al tema.
- **Un único dibujo**: `SlideRenderer` construye la diapositiva con controles WPF; lo usan el lienzo, las
  miniaturas, la presentación, la vista del moderador, la exportación PNG y la impresión, así que todo se ve igual.
- **Edición de texto**: se abre un RichTextBox encima de la forma con el texto convertido a FlowDocument (viñetas
  reales); se reutiliza el `ProofingController` de NovaWriter, por lo que la ortografía, la gramática y la
  autocorrección se comportan igual que en el procesador de textos. Al salir se guarda como un cambio deshacible.
- **Deshacer ilimitado** por copias de la presentación (las imágenes y los videos se comparten entre copias, no se
  duplican). Mientras se escribe, Ctrl+Z usa la pila del editor de texto.
- **.pptx**: un patrón con siete diseños, tema propio, notas con su patrón, tablas DrawingML, gráficos con libro
  .xlsx incrustado (generado por el motor de NovaCalc, editable en PowerPoint), video/audio con extensión p14:media
  y línea de tiempo `p:timing` para las animaciones. Al abrir archivos de PowerPoint se heredan posición, tamaño,
  alineación, viñetas y colores desde el diseño y el patrón; lo que no se reconoce (SmartArt, OLE) se omite.
- **Presentación**: un controlador compartido (diapositiva y grupo de animación) y un escenario por ventana; la del
  público y la del moderador animan a la vez. Los monitores se detectan con la API de Windows.
- **Autoguardado**: la copia de recuperación incluye el texto que se está escribiendo y las notas sin confirmar.

## NovaPDF y exportación: decisiones de diseño

- **Bibliotecas (licencias libres)**: PDFium (BSD-3/Apache-2.0, binarios de `bblanchon.PDFium.Win32`, MIT) para
  dibujar, extraer texto y editar contenido; PDFsharp 6 (MIT) para estructura, formularios, cifrado y firma.
  iText se descartó por su licencia AGPL.
- **Exportación propia**: cada módulo produce las mismas páginas que imprime (DocumentPage/Visual de WPF) y
  `PdfDocumentBuilder` recorre el árbol visual traduciéndolo a operadores PDF. Los textos son GlyphRun: el código
  del PDF es el identificador de glifo (Identity-H) con ToUnicode, así se respeta exactamente el interletrado y el
  texto es buscable. El subconjunto de fuente lo calcula WPF y se le quitan tablas innecesarias. Lo que el PDF no
  expresa (efectos como sombras) se rasteriza sólo en esa zona.
- **Marcadores y vínculos**: el constructor indexa cada carácter con su caja; NovaWriter localiza en la página el
  texto de cada título, hipervínculo y comentario para colocar marcadores, vínculos y notas.
- **El estado del PDF son sus bytes**: cada edición crea un PDF nuevo (PDFium o PDFsharp) y el deshacer guarda el
  antes y el después. El autoguardado escribe los bytes actuales: un apagón no pierde nada.
- **Degradados**: PDFium reescribe la página entera al editar contenido y no sabe reescribir rellenos con patrón,
  por eso el escritor propio pone cada degradado en su Form XObject (que PDFium copia tal cual). En PDF de otros
  programas se avisa antes de editar una página que use patrones.
- **Editar texto**: se cambia el objeto de texto con su fuente; si el subconjunto incrustado no contiene los
  caracteres nuevos, se usa la fuente estándar más parecida y se informa al usuario (nunca se muestran huecos).
- **Ocultar datos**: la página se rasteriza con las zonas en negro y se reconstruye con el texto restante como capa
  invisible; no queda nada recuperable bajo las zonas ni en las anotaciones que las tocan.
- **PDF/A desde NovaPDF**: las páginas se reproducen como imagen (resolución según la calidad) con capa de texto
  invisible y marcadores; así el resultado cumple aunque el original no incruste fuentes. Desde los otros módulos
  el PDF/A es vectorial.
- **OCR**: `Windows.Media.Ocr` (incluido en Windows 10/11, sin descargas ni conexión). Se eligió en lugar de
  Tesseract para no distribuir ~30 MB de datos de idioma; usa los idiomas instalados en Windows.
- **Firma digital**: CMS desprendido SHA-256 con `SignedCms` y el manejador de PDFsharp; la verificación recalcula
  el resumen del rango firmado y comprueba la cadena del certificado sin conexión (sin revocación).
- **PDF protegidos**: se abren con la contraseña y se trabajan sin cifrar en memoria; al guardar se vuelve a
  proteger. Si el autor no permite modificar y no se da la contraseña de propietario, se abren sólo para lectura.

## Asistente de IA: decisiones de diseño

- **Contratos en Core** (`IAssistantTarget` y los específicos de NovaCalc, NovaSlides y NovaPDF): cada módulo expone
  su texto, la selección, insertar/reemplazar, aplicar correcciones y aplicar traducciones. El panel es común y
  vive en el shell; los módulos no dependen del proyecto de IA. Cada aplicación es un único paso de deshacer
  (BeginChange/EndChange en NovaWriter, `Change` en NovaCalc, `Commit` en NovaSlides, `Apply` en NovaPDF).
- **Nada cambia sin confirmación**: el resultado se muestra (editable) y sólo se aplica con un botón.
- **Traducir conservando el formato**: cada párrafo se envía con sus tramos marcados (`<r0>…</r0><r1>…</r1>`) y la
  traducción se reparte entre los mismos tramos. Si el modelo pierde las marcas, se reintenta ese fragmento y, si
  vuelve a fallar, el texto traducido se conserva entero en el primer tramo (puede simplificarse el formato dentro
  del párrafo, nunca se pierde texto). Los lotes que no vuelven como JSON se traducen fragmento a fragmento.
- **Modelos locales pequeños**: las respuestas se leen con tolerancia (texto alrededor, bloques ```json, comas
  sobrantes), las correcciones cuyo original no existe en el texto se descartan y se filtra el razonamiento
  `<think>` de los modelos que lo muestran.
- **Gramática en segundo plano**: el revisor de IA se suma al local; devuelve al instante lo que ya sabe de cada
  párrafo y encola el resto. Un único trabajo procesa la cola con pausas y, al llegar resultados, se repintan los
  subrayados. Sólo con proveedores locales: mientras se escribe no sale texto del equipo.
- **Privacidad**: la clave de los proveedores en la nube se guarda cifrada con DPAPI del usuario de Windows; la
  configuración avisa de que con la nube el texto sale del equipo.

## Interfaz

- Pestaña fija **Inicio** con barra lateral (Inicio, Abrir, Recuperados, Configuración) y
  pestañas de documentos con la franja de color de cada módulo
  (azul NovaWriter, verde NovaCalc, naranja NovaSlides, carmesí NovaPDF).
- Tema claro/oscuro/según Windows en caliente (`DynamicResource`), barra de título oscura nativa.
- Traducción en caliente: `{s:Tr Clave}` se enlaza al `Localizer`.
- Atajos: Ctrl+O, Ctrl+N, Ctrl+S, Ctrl+Mayús+S/F12, Ctrl+W/Ctrl+F4, Ctrl+Tab, Ctrl+Z, Ctrl+Y, Ctrl+,.
- Arrastrar y soltar archivos, instancia única (doble clic en un archivo abre una pestaña en la
  ventana existente) y paso de la ruta por línea de comandos (asociación de archivos).

## Rendimiento en equipos modestos

- Publicación ReadyToRun (código precompilado) y TieredPGO.
- La ventana se pinta primero; la recuperación y los archivos pasados por argumento se procesan
  con prioridad `ApplicationIdle`.
- El autoguardado sólo escribe documentos con cambios y trabaja fuera del hilo de la interfaz.
