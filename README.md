# NovaOffice Suite

Suite ofimática nativa para Windows 10/11 (C# · .NET 10 · WPF · MVVM) pensada para funcionar
**sin internet** y **resistir cortes de energía**.

| Aplicación | Color | Estado |
|---|---|---|
| Inicio, núcleo y protección de datos | Índigo | ✅ Fase 1 |
| NovaWriter — procesador de textos + autocorrección | Azul | ✅ Fase 2 |
| NovaCalc — hoja de cálculo | Verde | ✅ Fase 3 |
| NovaSlides — presentaciones | Naranja | ✅ Fase 4 |
| NovaPDF — editor PDF + exportación PDF/PDF-A | Carmesí | ✅ Fase 5 |
| Asistente de IA local (Ollama / LM Studio) | — | ✅ Fase 6 |

## Capturas

### Inicio

Creación rápida, plantillas y documentos recientes.

![Inicio](docs/capturas/inicio.png)

### NovaWriter

Procesador de textos (.docx).

![NovaWriter](docs/capturas/novawriter.png)

### NovaCalc

Hoja de cálculo con fórmulas, formato condicional y gráficos (.xlsx).

![NovaCalc](docs/capturas/novacalc.png)

### NovaSlides

Presentaciones con notas, transiciones y animaciones (.pptx).

![NovaSlides](docs/capturas/novaslides.png)

### NovaPDF

Lectura, comentarios, edición, formularios y firma de PDF.

![NovaPDF](docs/capturas/novapdf.png)

## Qué incluye la fase 1

- **Guardado a prueba de apagones**: temporal → vaciado a disco → reemplazo atómico NTFS.
- **Autoguardado** cada 30 s (configurable) en una carpeta de recuperación, sólo si hubo cambios.
- **Documentos recuperados** con fecha y hora de cada versión tras un cierre inesperado.
- **Historial local** de las últimas 20 versiones por documento.
- **SQLite** (WAL + synchronous=FULL) para configuración, recientes, plantillas y diccionario.
- **Pantalla de inicio**: creación rápida, galería de plantillas, recientes con búsqueda y fijado.
- Tema claro/oscuro, interfaz en español (idiomas extra en JSON), atajos, arrastrar y soltar,
  instancia única, deshacer/rehacer ilimitado común, instalador con asociación de archivos.

## Qué incluye la fase 2 (NovaWriter)

- Abrir y guardar **.docx** compatible con Word (validado con el esquema oficial de Office), **.dotx**, **.rtf** y **.txt**.
- Formato de caracteres y párrafos, listas multinivel, estilos editables (Normal, Título, Título 1-3, Cita).
- Insertar imágenes, tablas, formas, saltos de página, hipervínculos, encabezado/pie con número de página,
  notas al pie, fecha y **tabla de contenido automática con números de página**.
- Configurar página (Carta, A4, Legal; márgenes; orientación; columnas), buscar y reemplazar, contar palabras.
- **Control de cambios** (aceptar/rechazar) y **comentarios**, que Word reconoce.
- Vista de impresión con zoom, modo lectura, vista previa e impresión directa.
- **Revisión sin internet**: ortografía Hunspell (español RD/España, inglés) en rojo, gramática y estilo en azul,
  menú con sugerencias, autocorrección al escribir (tildes, mayúsculas, dobles espacios, lista de reemplazos)
  y diccionario personal. Se activa o desactiva desde la barra de estado.

## Qué incluye la fase 3 (NovaCalc)

- Cuadrícula virtualizada (1.048.576 filas × 16.384 columnas; sólo se dibuja lo visible), varias hojas
  (agregar, renombrar, mover, duplicar, eliminar) y zoom.
- Motor de fórmulas con **~200 funciones** en español e inglés (SUMA/SUM, BUSCARV, BUSCARX, CONTAR.SI.CONJUNTO,
  SUMAPRODUCTO, PAGO, TIR, SIFECHA, DIAS.LAB…), referencias relativas, absolutas ($A$1), entre hojas
  ('Hoja 2'!A1) y columnas completas, recálculo por dependencias y detección de referencias circulares.
- Barra de fórmulas con autocompletado de funciones, selección de referencias con el ratón y resaltado de
  rangos; controlador de relleno con series (números, fechas, meses, «Factura 001»…).
- Formatos: número, moneda **RD$**, US$, €, porcentaje, fecha, científico y personalizados; fuente, relleno,
  bordes, alineación, ajustar texto, combinar celdas.
- Formato condicional, ordenar, autofiltro, inmovilizar paneles, validación de datos con listas desplegables,
  tablas dinámicas básicas y gráficos (columnas, barras, líneas, circular, área, dispersión).
- **.xlsx compatible con Excel** (validado con el esquema oficial, incluidos gráficos), plantillas .xltx,
  importar/exportar **CSV**, impresión y vista previa.
- Plantillas: factura con ITBIS, presupuesto, calendario y presupuesto familiar.
- Ortografía y autocorrección en las celdas de texto (subrayado rojo y revisión desde Revisar → Ortografía).

## Qué incluye la fase 4 (NovaSlides)

- Panel de miniaturas (arrastrar para reordenar, copiar, duplicar, ocultar), vista Normal y Clasificador de diapositivas.
- 7 diseños (título, título y objetos, encabezado de sección, dos objetos, comparación, sólo título, en blanco) y
  **8 temas** (Nova, Océano, Bosque, Grafito, Arena, Medianoche, Simple, Caribe) con colores y fuentes que se
  aplican a toda la presentación; fondo por diapositiva y tamaño 16:9 o 4:3.
- Insertar cuadros de texto, imágenes, 22 formas, tablas, gráficos (6 tipos, con editor de datos), iconos,
  video y audio incrustados.
- Mover, cambiar tamaño, girar y voltear con el ratón, **guías inteligentes** de alineación, alinear y distribuir,
  agrupar/desagrupar, orden (traer al frente/enviar al fondo), copiar/pegar y duplicar.
- Texto con formato (fuente, tamaño, negrita, cursiva, color, viñetas, numeración, niveles, alineación,
  interlineado) y **ortografía y autocorrección mientras se escribe** (también en las notas).
- **Transiciones** (desvanecer, empujar, barrido, división, cubrir, zoom) con duración y avance automático, y
  **animaciones de entrada** (aparecer, desvanecer, desplazar, barrido, zoom) con inicio al clic, con la anterior o
  después de la anterior, retraso, orden y panel de animación. Vista previa en el editor.
- **Notas del orador** y **presentación a pantalla completa** (teclado, rueda, clic, pantalla negra/blanca, ir a la
  diapositiva n.º), con **vista del moderador** en el segundo monitor (actual, siguiente, notas, cronómetro) o en la
  misma pantalla para ensayar.
- **.pptx compatible con PowerPoint** (validado con el esquema oficial, incluidas animaciones, transiciones, notas,
  gráficos con su libro de Excel incrustado y multimedia), plantillas .potx, exportar **PNG** (1920 × 1080),
  impresión de diapositivas, páginas de notas y documentos de 6 por página.
- Plantilla «Presentación de negocio» de 8 diapositivas con tabla, gráfico, animaciones y notas.

## Qué incluye la fase 5 (NovaPDF y exportación a PDF)

- **Exportar desde NovaWriter, NovaCalc y NovaSlides**: «Guardar como» ofrece **PDF** y **PDF/A** (y hay un botón
  «Exportar a PDF» en la barra de pestañas). Opciones: calidad (estándar, alta para imprenta, tamaño mínimo),
  intervalo de páginas, marcadores desde los títulos, hipervínculos, comentarios, contraseña y permisos, y
  «Abrir en NovaPDF al terminar». NovaCalc: hoja actual, todas las hojas o selección, ajustar a una página y
  horizontal. NovaSlides: diapositivas, diapositivas con notas o documento para el público (1–9 por página).
- El PDF es **vectorial con texto real** (seleccionable y buscable), fuentes incrustadas en subconjunto, degradados,
  transparencias e imágenes recomprimidas según la calidad. PDF/A-2b con perfil sRGB y metadatos XMP.
- **NovaPDF**: visor continuo con miniaturas (arrastrar para reordenar), marcadores, comentarios y búsqueda;
  zoom, mano, selección y copia de texto, vínculos.
- **Comentar**: resaltar, subrayar, tachar, notas adhesivas, cuadros de texto, sellos (APROBADO, BORRADOR…),
  dibujo libre, rectángulos, elipses, líneas y flechas; mover y eliminar comentarios.
- **Editar**: cambiar textos existentes conservando la fuente (o la estándar más parecida si el subconjunto
  incrustado no tiene los caracteres, con aviso), mover, redimensionar y borrar imágenes y textos, añadir texto e
  imágenes, marca de agua, encabezado y pie, numeración de páginas.
- **Páginas**: insertar en blanco o desde archivo (PDF, imágenes, documentos de la suite), duplicar, eliminar,
  girar, mover, extraer, dividir y combinar.
- **Formularios**: rellenar (texto, casillas, opciones, listas) y crear campos de texto, casillas, listas
  desplegables, listas y botones (borrar formulario / imprimir).
- **Proteger**: firma dibujada, escrita o desde imagen; **firma digital** con certificado de Windows o .pfx y
  verificación (integridad, cambios posteriores, confianza); contraseña AES-256 con permisos; **ocultar datos de
  forma permanente**.
- **Convertir**: a Word, Excel, PowerPoint, imágenes y texto; **PDF/A**; comprimir; **OCR** con el reconocimiento
  de texto integrado de Windows (español e inglés, sin conexión) que hace buscables los escaneos.
- **Crear PDF**: en blanco, desde imágenes, desde el escáner (WIA) o desde cualquier documento de la suite.
- El PDF abierto se autoguarda como los demás documentos y el deshacer es ilimitado.

## Qué incluye la fase 6 (asistente de IA y traducción)

- **Panel del asistente** en los cuatro módulos (botón de la barra de pestañas o **Alt+A**) y una pestaña
  **IA** en cada cinta, con las pestañas **Redactar**, **Corregir**, **Traducir** y **Preguntar** (chat).
- **Redactar**: borrador, continuar, resumir, ampliar, tono formal, amigable o persuasivo y esquemas, con
  **Insertar**, **Reemplazar** y **Otra versión**. El texto llega a medida que el modelo lo escribe y se puede
  detener.
- **Corregir**: gramática, estilo y claridad de la selección o del documento; cada cambio se marca para
  aceptarlo o rechazarlo antes de aplicarlo.
- **Traducir**: la selección (vista previa para insertar o reemplazar) o todo el documento **conservando el
  formato** (negritas, colores y estilos de cada tramo), entre español, inglés y otros idiomas.
- **NovaCalc**: fórmulas a partir de una descripción («suma las ventas de noviembre»), explicar la fórmula de la
  celda y analizar los datos seleccionados.
- **NovaSlides**: crear una presentación completa a partir de un tema o de otro documento abierto, y redactar
  las notas del orador.
- **NovaPDF**: resumir, preguntar sobre el contenido y traducir **conservando el diseño** (cada texto se sustituye
  en su sitio); lo que escribe la IA se guarda como nota.
- **Gramática con IA mientras se escribe**, en segundo plano y sin bloquear (subrayado azul), sólo con modelos locales.
- **Proveedores**: Ollama y LM Studio (locales, sin internet) y, opcionalmente, OpenAI, Anthropic, OpenRouter o
  cualquier servidor compatible, con la clave propia guardada cifrada (DPAPI). Selector de modelo y «Probar».
- Sin modelo disponible, el panel lo explica y todo lo demás sigue funcionando. **La IA nunca cambia el documento
  sin que el usuario pulse Insertar, Reemplazar o Aplicar**, y cada cambio se deshace con Ctrl+Z.

## Qué añade la versión 0.7

- **Documentos de LibreOffice**: abre .odt, .ods y .odp (se guardan como .docx, .xlsx y .pptx).
- **Aviso antes de perder nada**: al abrir un archivo de Office con contenido que la suite no conserva (macros,
  SmartArt…), lo dice; antes de guardar encima pregunta, y el original queda en el historial de versiones.
- **NovaCalc**: nombres definidos, proteger hojas, matrices dinámicas (FILTRAR, UNICOS, ORDENAR, SECUENCIA), buscar
  objetivo, minigráficos, imágenes y área de impresión.
- **NovaWriter**: celdas combinadas, notas al final, citas y bibliografía, y combinar correspondencia.
- **NovaSlides**: patrón de diapositivas, temas personalizados, pie de página y número.
- **NovaPDF**: conserva contraseña y permisos al guardar y añade sello de tiempo a las firmas.
- Puede reabrir los documentos de la última sesión y avisar de versiones nuevas (se activan en Configuración), guarda una clave de
  IA por proveedor y respeta el contraste alto de Windows.

## Limitaciones conocidas

- **OpenDocument**: sólo se abre, no se guarda. Los gráficos, los comentarios y el control de cambios de esos archivos
  no se importan; de los cuadros de texto de un .odt queda el texto.

- **Compatibilidad con Microsoft Office y Google**: se guarda en los formatos estándar .docx, .xlsx, .pptx y .pdf, que
  Word, Excel, PowerPoint y Google Docs, Hojas de cálculo y Presentaciones abren directamente. Los archivos pasan
  el validador oficial de Open XML, pero no se han abierto en esos programas durante el desarrollo (ver «Pruebas
  recomendadas»).
- **NovaPDF**: al editar el contenido de una página de un PDF de otro programa que use degradados, estos pueden verse
  como color sólido (se avisa antes). Ocultar datos y la exportación a PDF/A desde NovaPDF convierten las páginas en
  imagen con el texto como capa invisible. La conversión a Word, Excel y PowerPoint es aproximada. El OCR usa el de
  Windows (en lugar de Tesseract) y depende de los idiomas instalados. El editor de texto de NovaPDF autocorrige,
  pero no subraya errores ortográficos.
- **Asistente de IA**: la calidad depende del modelo; con modelos locales pequeños las sugerencias pueden ser
  discutibles (por eso cada cambio se confirma) y al traducir puede simplificarse el formato dentro de un párrafo.
  Sin tarjeta gráfica, una respuesta tarda de segundos a unos minutos. Los cambios que aplica la IA en NovaWriter se
  deshacen con Ctrl+Z, pero no quedan registrados en el control de cambios.
- **Sin verificar con hardware real**: dos monitores en el modo presentador, escáner WIA y firma con un certificado
  de una autoridad certificadora. La validación PDF/A con veraPDF queda como prueba manual.

## Empezar

```powershell
dotnet test NovaOffice.sln
```

```powershell
dotnet run --project src\NovaOffice.App
```

Documentación:
- [Arquitectura](docs/ARQUITECTURA.md)
- [Compilación, instalador y Ollama](docs/COMPILACION.md)
- [Cambios de cada versión](CHANGELOG.md)
- [Pruebas recomendadas (incluida la del apagón)](docs/PRUEBAS.md)
