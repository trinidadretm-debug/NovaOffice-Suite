# Pruebas recomendadas

## Automáticas (fase 1) — `dotnet test tests\NovaOffice.Core.Tests`

| Área | Prueba | Qué garantiza |
|---|---|---|
| **Apagón** | `El_documento_sobrevive_a_20_apagones_durante_el_guardado` | Un proceso aparte reescribe un archivo de 8 MB en bucle y se mata de golpe 20 veces en momentos aleatorios. Tras cada “apagón” el archivo es íntegro (SHA-256), nunca retrocede de versión y los temporales huérfanos se limpian. |
| Guardado atómico | `Si_la_escritura_falla_el_original_queda_intacto…` | Un fallo a mitad de escritura no toca el original ni deja basura. |
| Guardado atómico | `La_cancelacion_no_toca_el_original`, `Archivo_de_solo_lectura…` | Cancelación y archivos protegidos se manejan sin pérdida. |
| Guardado atómico | `Limpia_temporales_huerfanos` | Restos `.novatmp` se borran, el resto no. |
| Recuperación | `Tras_un_cierre_inesperado_el_documento_aparece_como_recuperable` | `session.lock` detecta el cierre brusco y el documento aparece en “Recuperados”. |
| Recuperación | `Autoguardado_solo_escribe_documentos_con_cambios` | No se gasta disco en documentos sin cambios. |
| Recuperación | `Instantanea_danada_se_descarta_y_se_usa_la_anterior` | Una copia corrupta se detecta por SHA-256 y se ofrece la anterior. |
| Recuperación | `Respeta_el_limite_de_instantaneas…`, `Cerrar_normalmente_borra_la_recuperacion` | Limpieza correcta. |
| Recuperación | `Un_error_de_disco_se_informa_sin_detener_el_resto` | Un documento que falla no impide guardar los demás; el error llega a la barra de estado. |
| Recuperación | `El_temporizador_guarda_automaticamente` | El ciclo periódico funciona solo. |
| Versiones | `Historial_conserva_las_ultimas_20_versiones_y_permite_restaurar` | Máximo 20; restaurar archiva antes el estado actual (se puede deshacer). |
| Núcleo | `Guardar_crea_version_limpia_recuperacion_y_agrega_a_recientes` | Ciclo completo de Ctrl+S. |
| SQLite | `Configuracion_se_guarda_y_se_normaliza`, `Recientes_…`, `Diccionario_…` | Persistencia y validación. |
| Deshacer | `Deshacer_rehacer_y_transacciones`, `Ilimitado_por_defecto` | Pila ilimitada y agrupación. |

## Automáticas (fase 2) — `dotnet test tests\NovaOffice.Writer.Tests`

| Área | Prueba | Qué garantiza |
|---|---|---|
| Compatibilidad | `El_docx_generado_es_valido_segun_el_esquema_de_Office` | Un documento con todas las funciones pasa `OpenXmlValidator` (Office 2019) sin errores. |
| .docx | `Ida_y_vuelta_conserva_contenido_y_formato` | Estilos, negrita/cursiva/color/resaltado/tamaño, vínculos, justificado e interlineado, listas multinivel, tablas, imagen, forma, salto de página, cambios, comentario, nota al pie, tabla de contenido, A4 horizontal a 2 columnas, encabezado y pie. |
| .docx de Word | `Abre_documentos_de_Word_con_estilos_localizados_y_campos` | Estilo "Ttulo1" de Word en español → Título 1; campo PAGE complejo en el pie. |
| Formatos | `Plantilla_dotx_y_formatos_txt_rtf`, `Archivo_danado_da_un_error_claro` | .dotx, .txt (UTF-8 y Windows-1252), .rtf; error comprensible con archivos dañados. |
| Ortografía | `Ortografia_espanol`, `Sugerencias_y_diccionario_personal`, `Tokenizador_…` | Hunspell es-DO/en-US, sugerencias con mayúsculas, diccionario personal; no revisa URL, correos ni siglas. |
| Autocorrección | `Autocorrige_tildes_comunes`, `Mayuscula_…`, `Lista_de_reemplazos_…`, `Dos_mayusculas_…`, `No_toca_urls_…` | recomendo→recomendó, mayúscula tras punto pero no tras «Sr.» o «etc.», «haiga»→«haya», (c)→©, doble espacio. |
| Gramática | `Gramatica_local_espanol`, `Gramatica_local_ingles` | «a el»→«al», «de el»→«del», palabras repetidas, espacios y signos ¿?; sin falsos positivos con «1,5» o «de él». |
| Escritura real | `Autocorreccion_al_escribir`, `Control_de_cambios_al_escribir_y_borrar`, `Buscar_reemplazar_y_estadisticas` | Tecleo carácter a carácter en un RichTextBox con los controladores reales. |

## Automáticas (fase 3) — `dotnet test tests\NovaOffice.Calc.Tests` (104 pruebas)

| Área | Qué se comprueba |
|---|---|
| Funciones | 60+ fórmulas con resultados de referencia de Excel: SUMAR.SI(.CONJUNTO), CONTAR.SI con comodines, BUSCARV/BUSCARX, SUMAPRODUCTO matricial, REDONDEAR (alejándose de cero), RESIDUO negativo, fechas (DIASEM, SIFECHA, DIAS.LAB, FIN.MES), texto, SI.CONJUNTO, CAMBIAR. |
| Financieras | PAGO, PAGOINT, PAGOPRIN, VF, TASA, NPER, TIR, SLN, INT.EFECTIVO frente a valores de Excel (préstamo de RD$500.000 al 12 % a 60 meses). |
| Errores | #¡DIV/0!, #N/D, #¿NOMBRE?, #¡VALOR!, #¡NUM!, referencia circular, fórmula mal escrita (la celda no cambia). |
| Recálculo | Dependencias en cadena y entre hojas ('Resumen 2026'!A1), volátiles (HOY). |
| Referencias | Copiar ajusta relativas y respeta $; insertar/eliminar filas ajusta fórmulas y produce #¡REF! al borrar lo referenciado. |
| Formatos | RD$, contabilidad con [Red], %, fechas en español (21-nov-26, noviembre 2026), horas, científico, General. |
| Entrada | 1,234.56 · 15% · RD$1,500 · (300) · 21/11/2026 · '00123 como texto. |
| .xlsx | Validación con OpenXmlValidator (Office 2019) de un libro con estilos, combinadas, filtro, 3 reglas condicionales, validaciones, **6 tipos de gráfico** y tabla dinámica; ida y vuelta sin pérdida. |
| Operaciones | Ordenar con fórmulas, autofiltro, series (meses, 5-10-15, «Factura 007»), copiar/pegar, pegar valores, tabla dinámica con totales y actualización, formato condicional, validación, CSV con acentos y RD$. |
| Plantillas | Las 4 plantillas calculan sin errores, generan .xlsx válido; la factura calcula ITBIS y total. |

## Automáticas (fase 4) — `dotnet test tests\NovaOffice.Slides.Tests` (21 pruebas)

| Área | Qué se comprueba |
|---|---|
| .pptx | OpenXmlValidator (Office 2019) sobre una presentación con todos los tipos de elemento, transiciones y animaciones; la plantilla como .potx; los 8 temas × 7 diseños. |
| Ida y vuelta | Texto con formato (negrita, cursiva, color del tema y RGB, tamaño, fuente, viñetas, numeración, niveles, salto de línea), notas, fondo, diapositiva oculta, formas giradas, imagen, tabla con rellenos, gráfico, video, audio y grupo. |
| Animaciones | Efecto, inicio (clic / con la anterior / después), duración y retraso; agrupación por clics. |
| Gráficos | El libro de Excel incrustado contiene los datos (PowerPoint puede editarlos). |
| Herencia | Un marcador sin posición ni tamaño de letra (como los guarda PowerPoint) toma los del diseño y el patrón. |
| Modelo | Cambiar de diseño conserva el contenido; copiar y restaurar (deshacer) es independiente; grupos; colores del tema claro/oscuro. |
| Editor | El texto pasa al editor y vuelve sin perder formato ni colores del tema. |
| Dibujo | Las 8 diapositivas de la plantilla se dibujan en los 8 temas; PNG de 1920 × 1080; iconos y portadas. |
| Presentación | Avance por clics con animaciones, diapositivas ocultas, volver atrás, fin, «6 + Entrar», pantalla negra. |

## Automáticas (fase 5) — `dotnet test tests\NovaOffice.Pdf.Tests` (34 pruebas)

| Área | Qué se comprueba |
|---|---|
| Escritor PDF | Página WPF con texto, degradados, transparencia, arcos, imagen con alfa y efecto → PDF que PDFium lee con el texto exacto, posiciones, negrita, marcadores, vínculos y búsqueda. |
| PDF/A | Perfil sRGB válido, OutputIntent, XMP con pdfaid 2B coherente con /Info, fuentes incrustadas, /ID, sin cifrado; PDFsharp lo abre. |
| Páginas | Girar, mover, insertar, eliminar, extraer, combinar, dividir, intervalos «1-3, 5». |
| Contenido | Editar texto conservando la fuente o sustituyéndola; añadir texto e imagen; mover, redimensionar, borrar; los degradados sobreviven a la edición. |
| Anotaciones | Resaltar, tachar, nota, dibujo, rectángulo, flecha, sello, cuadro de texto y firma como imagen: se guardan con apariencia, se listan, se mueven y se borran. |
| Sellos de página | Marca de agua con opacidad, encabezado y pie con {n}/{total}/{archivo}. |
| Ocultar datos | El texto oculto desaparece del archivo (ni en el texto ni en los bytes); el resto sigue buscable; se eliminan las anotaciones de la zona. |
| Formularios | Crear texto, casilla, lista desplegable, lista y botón; rellenar y volver a leer los valores; eliminar. |
| Seguridad | Contraseña AES-256 (contraseña mala rechazada), quitar contraseña; firma digital válida que detecta un byte cambiado. |
| Conversiones | PDF/A desde PDF (texto buscable y marcadores), PDF desde imágenes, PDF → Word, Excel (números reconocidos) y PowerPoint. |
| Exportación | NovaWriter (marcadores por niveles, hipervínculos, comentarios, intervalo, PDF/A), NovaCalc (todas las hojas, ajustar a una página), NovaSlides (diapositivas a 960 × 540 pt, notas, documento). |
| Documento | Deshacer/rehacer de NovaPDF; un PDF abierto con contraseña se guarda protegido de nuevo. |

## Automáticas (fase 6) — `dotnet test tests\NovaOffice.AI.Tests` (18 pruebas)

| Área | Qué se comprueba |
|---|---|
| Proveedores | Flujo de la API compatible con OpenAI (Ollama/LM Studio) y de Anthropic; el razonamiento `<think>` se filtra aunque llegue partido; sin clave en los locales. |
| Errores | Clave incorrecta, servidor apagado y modelo sin configurar dan mensajes claros (sin cerrar nada). |
| Respuestas | JSON con texto alrededor y comas sobrantes; correcciones inexistentes descartadas; esquema de diapositivas en JSON o en texto; fórmula extraída. |
| Traducción | Lotes, alternativa fragmento a fragmento si el JSON llega roto, fragmentos sin letras no se envían, marcas de formato y espacios conservados. |
| Gramática | No bloquea (vacío al instante), el resultado llega después y se avisa para repintar; tras un tiempo de espera agotado el trabajo en segundo plano sigue funcionando. |
| Chat | Sólo se envían los últimos 12 turnos (contexto corto de los modelos locales). |
| Clave | Se guarda cifrada (DPAPI) y no aparece en texto plano. |
| Módulos | NovaWriter (corrige y traduce conservando la negrita, Ctrl+Z), NovaCalc (fórmula en la celda activa, fórmula errónea rechazada, traducción de celdas, Ctrl+Z), NovaSlides (crear diapositivas, notas, traducir, Ctrl+Z), NovaPDF (traducir en su sitio, nota, Ctrl+Z). |

## Manuales (fase 1)

### 1. Apagón real (la prueba más importante)
Hazla en una máquina virtual (Hyper-V o VirtualBox) para poder “quitar la corriente” sin riesgo.
1. Instala NovaOffice en la VM.
2. Ejecuta el simulador escribiendo sobre un archivo:
   `NovaOffice.PowerLossSimulator.exe escribir C:\prueba\doc.bin 32`
3. Mientras escribe, **apaga la VM de golpe** (Hyper-V: *Desactivar*; VirtualBox: *Apagar la máquina*).
4. Enciende la VM y verifica:
   `NovaOffice.PowerLossSimulator.exe verificar C:\prueba\doc.bin` → debe decir `OK`.
5. Repite 10 veces. Ninguna debe dar `DAÑADO`.

### 2. Cierre inesperado de la aplicación
1. Abre NovaOffice y espera 5 s.
2. Termínala desde el Administrador de tareas (*Finalizar tarea*).
3. Vuelve a abrirla: si había documentos con cambios, aparece *“La aplicación se cerró inesperadamente”*
   con fecha y hora de cada versión; en Inicio se ve el aviso naranja y el contador en “Recuperados”.
4. Prueba *Guardar copia…*: el archivo se guarda y desaparece de la lista.
5. Prueba *Descartar*: pide confirmación y se borra.
6. Cierra con normalidad y vuelve a abrir: ya no debe salir el aviso.

### 3. Pantalla de inicio
- Saludo según la hora, banda verde con el intervalo de autoguardado configurado.
- Tarjetas *Nuevo* con su color; las de módulos de fases futuras muestran “Fase N” y explican cuándo llegan.
- *Agregar plantilla desde archivo…* añade la plantilla en “Mis plantillas”; clic derecho → *Eliminar plantilla*.
- Recientes: buscar, fijar/desfijar (los fijados arriba), quitar, abrir ubicación; un archivo movido
  aparece como “No encontrado” y ofrece quitarlo.

### 4. Configuración
- Cambia el tema a Oscuro/Claro/Igual que Windows: se aplica al instante, incluida la barra de título.
- Cambia el idioma a English: toda la interfaz cambia sin reiniciar.
- Pon el autoguardado en 2 s y guarda: se corrige a 5 s (mínimo) y la barra de estado lo refleja.

### 5. Integración con Windows
- Con la suite abierta, haz doble clic en un `.docx` (asociado por el instalador): no se abre una
  segunda ventana; la existente lo recibe.
- Arrastra varios archivos a la ventana: aparece el indicador “Suelta los archivos para abrirlos”.
- Apaga o cierra sesión en Windows con la suite abierta: al volver, los documentos con cambios
  aparecen en “Recuperados”.

## Manuales (fase 2: NovaWriter)

1. **Compatibilidad con Word**: crea un documento con títulos, lista, tabla, imagen, comentario, nota al pie,
   control de cambios y número de página; guárdalo y ábrelo en Microsoft Word (o LibreOffice). Vuelve a guardarlo
   desde Word y ábrelo en NovaWriter.
2. **Escritura**: escribe «ayer el tecnico recomendo cambiar el inversor  porque. fui a el taller y y compre» →
   debe quedar «Ayer el técnico recomendó cambiar el inversor porque. Fui…», con «a el» e «y y» en azul.
   Ctrl+Z deshace cada corrección automática.
3. **Clic derecho** sobre una palabra en rojo: sugerencias, Ignorar, Agregar al diccionario, Autocorregir siempre.
4. **Barra de estado**: desactiva «ABC✓» y «Autocorrección» y comprueba que dejan de actuar; cambia el idioma a inglés.
5. **Apagón con un documento abierto**: escribe, espera 35 s, termina el proceso; al abrir, «Restaurar» devuelve el texto.
6. **Impresión**: vista previa con encabezado, pie y números; imprime a «Microsoft Print to PDF» un intervalo de páginas.
7. **Rendimiento**: pega unas 200 páginas de texto; la escritura debe seguir fluida (la revisión trabaja en lotes).

## Manuales (fase 3: NovaCalc)

1. **Compatibilidad con Excel**: abre la plantilla de factura, añade un gráfico y un formato condicional, guarda
   como .xlsx y ábrelo en Excel (o LibreOffice Calc). Modifícalo allí y vuelve a abrirlo en NovaCalc.
2. **Escritura de fórmulas**: escribe `=sumar` y elige SUMAR.SI con Tab; haz clic en celdas para insertar
   referencias; confirma con Entrar (los paréntesis que falten se cierran solos).
3. **Relleno**: escribe «Enero» y arrastra el cuadrito de la esquina de la selección: debe continuar con los meses.
4. **Rendimiento**: pega 100 000 filas desde un CSV y desplázate con la rueda y Ctrl+Fin: debe ser fluido.
5. **Apagón**: edita un libro, espera 35 s, termina el proceso; al abrir, «Restaurar» recupera los cambios.
6. **Filtro y lista**: activa Filtro en una tabla, oculta un valor; crea una validación de lista y elige un valor con la flecha.

## Manuales (fase 4: NovaSlides)

1. **Compatibilidad con PowerPoint**: crea una presentación desde la plantilla de negocio, guarda como .pptx y ábrela
   en PowerPoint (o LibreOffice Impress): transiciones, animaciones, notas, tabla y gráfico (Editar datos) deben
   funcionar. Modifícala allí y vuelve a abrirla en NovaSlides.
2. **Dos monitores**: conecta un proyector o una segunda pantalla, deja marcada «Usar vista del moderador» y pulsa F5:
   el público ve la presentación y tú la vista del moderador con notas, siguiente diapositiva y cronómetro.
3. **Ensayo**: Alt+F5 abre la vista del moderador en la misma pantalla.
4. **Video y audio**: inserta un .mp4 y un .mp3, preséntalos y haz clic sobre ellos para reproducir/pausar.
5. **Edición**: arrastra una forma cerca del centro (aparece la guía rosa), gírala con el asa redonda, cambia su
   tamaño con Mayús (mantiene proporción), agrupa dos formas con Ctrl+G y deshaz todo con Ctrl+Z.
6. **Autocorrección**: escribe «hola. esto es una prueba de mision» en un cuadro de texto: mayúscula tras el punto y
   «misión» con tilde; la palabra desconocida aparece subrayada en rojo y el menú contextual ofrece sugerencias.
7. **Apagón**: edita una presentación, espera 35 s, termina el proceso; al abrir, «Restaurar» la recupera completa.
8. **PNG**: Presentación → Exportar PNG → Todas las diapositivas crea una carpeta con una imagen por diapositiva.

## Manuales (fase 5: NovaPDF y exportación)

1. **Guardar como PDF**: en NovaWriter, NovaCalc y NovaSlides, «Guardar como» → tipo PDF (o el botón de la barra de
   pestañas). Con «Abrir en NovaPDF» marcado, el resultado se abre solo. Comprueba marcadores, vínculos y que el
   texto se puede seleccionar.
2. **PDF/A**: guarda como «PDF/A para archivo» y valídalo con veraPDF (https://verapdf.org, sin conexión una vez
   instalado): perfil PDF/A-2B.
3. **Abrir en otros visores**: abre los PDF exportados y editados en Edge, Acrobat Reader o SumatraPDF: anotaciones,
   formularios y firmas deben verse igual.
4. **OCR**: abre un escaneo (o crea un PDF desde una foto de un texto) → Convertir → Reconocer texto; después busca
   una palabra. Requiere el idioma español instalado en Windows.
5. **Escáner**: Inicio → Crear PDF → Desde el escáner (con un escáner WIA conectado).
6. **Ocultar datos**: marca zonas sobre una cifra, aplica, guarda y busca la cifra en el archivo con un editor de
   texto o con la búsqueda: no debe aparecer.
7. **Firma digital**: con un certificado personal (por ejemplo, el de su organización) firma, guarda, abre en
   Acrobat Reader y comprueba el panel de firmas; modifica el PDF en NovaPDF y verifica que la firma deja de ser válida.
8. **Contraseña**: protege con contraseña de apertura y permisos; abre en otro visor y comprueba que pide la
   contraseña y respeta «no copiar».
9. **Apagón**: edita un PDF (gira una página, añade un comentario), espera 35 s, termina el proceso; al abrir,
   «Restaurar» lo recupera con los cambios.

## Manuales (fase 6: asistente de IA)

1. **Sin IA**: con Ollama cerrado, abra el asistente (Alt+A): debe decir que no se pudo conectar y todo lo demás
   sigue funcionando. Desconecte la red: con Ollama o LM Studio el asistente sigue respondiendo.
2. **Redactar**: en NovaWriter seleccione un párrafo → Resumir → Insertar; después Ctrl+Z.
3. **Corregir**: escriba «ayer los niño jugo mucho y me recomendo un libro» → Corregir → desmarque una sugerencia
   → Aplicar: sólo cambian las marcadas.
4. **Traducir**: un documento con negritas → Traducir → Todo el documento → Aplicar traducción: el formato se
   conserva (con modelos pequeños puede simplificarse dentro de algún párrafo).
5. **NovaCalc**: «suma las ventas de noviembre» → Generar fórmula → Escribir en la celda activa.
6. **NovaSlides**: Crear presentación sobre un tema → Crear diapositivas; Redactar notas → Usar como notas.
7. **NovaPDF**: Resumir el PDF → Guardar como nota; Traducir conservando el diseño.
8. **Gramática con IA**: escriba «Ayer fuimos a la playa y los niño jugaron mucho.»; unos segundos después aparece el
   subrayado azul con la sugerencia «los niños».
9. **Nube** (opcional): con una clave de OpenAI/Anthropic, compruebe que el aviso de privacidad aparece en Configuración.

## Para las fases siguientes

Las seis fases del plan están entregadas. Pruebas recomendadas antes de distribuir: veraPDF sobre los PDF/A,
abrir los documentos en Microsoft Office, dos monitores en NovaSlides y el instalador en un equipo limpio sin internet.
- **IA**: sin Ollama → aviso y todo sigue funcionando; con Ollama → cada cambio se acepta o rechaza
  y se puede deshacer con Ctrl+Z; prueba desconectando la red.
