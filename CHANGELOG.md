# Cambios

## 0.6.1 — auditoría completa

**Protección de los documentos**
- Al apagarse Windows o producirse un error grave, la copia de emergencia ahora sí se escribe (antes la suite se
  esperaba a sí misma y la copia no llegaba al disco).
- Lo que se escribe mientras se está guardando sigue marcado como pendiente.
- Cerrar o guardar en pleno autoguardado ya no deja documentos «recuperados» fantasma.
- Si se cancela el cierre a mitad de las preguntas, todos los documentos siguen protegidos.
- Un índice de recuperación dañado se rehace a partir de las copias, en vez de borrarlas.
- Si la configuración local se daña, se aparta y la suite arranca con una nueva.
- Guardar reintenta si el antivirus retiene el archivo un instante.
- No se puede guardar encima de un archivo abierto en otra pestaña.
- Un PDF con contraseña recuperado tras un apagón no sobrescribe el original sin protección.

**Archivos dañados y fórmulas**
- Los .docx, .xlsx y .pptx dañados muestran un mensaje claro. Un .pptx manipulado podía agotar la memoria del equipo.
- Las cadenas de miles de fórmulas dependientes y las fórmulas con anidado extremo ya no cierran la aplicación.
- Los libros grandes se abren sin congelar la ventana.

- NovaCalc: los importes negativos se ven como «-RD$1,500.00» (salía un signo de más), las letras grandes hacen
  crecer su fila y la leyenda de los gráficos ya no se sale del marco.
- NovaPDF: los documentos se abren desde el principio y ajustados al ancho, y las páginas ya no quedan borrosas al
  cambiar el zoom.

**Otros**
- SQLite actualizado (vulnerabilidad GHSA-2m69-gcr7-jv3q).
- Los botones y las pestañas tienen nombre para el Narrador y otros lectores de pantalla.
- NovaSlides: «Duplicar» sin nada seleccionado duplica la diapositiva.
- Asistente de IA: compatible con modelos recientes que rechazan `max_tokens` o `temperature`.
