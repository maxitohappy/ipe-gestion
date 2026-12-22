# Gestión IPE

Aplicación web para la gestión mensual de **ingresos percibidos en exceso (IPE)** a partir del Excel de control.

**Privacidad:** el Excel se procesa solo en el navegador y no se envía a internet. Solo salen del navegador las **imágenes de correos** que el usuario sube y, en *Carpetas externas*, los antecedentes que la app no puede leer por sí misma (imágenes, PDF escaneados o tablas con otro formato): pasan por el backend en Google Apps Script hacia Claude (Anthropic) para leerlos, y el backend no los guarda. Nada de esto queda en este repositorio.

## Navegación

- **Inicio:** dos secciones, **Gestión de ingresos** y **Ventas** (en construcción).
- **Gestión de ingresos:** menú con **1) Gestión del mes: aplicaciones y devoluciones** (actualización de la gestión del mes, resumen, memos, devoluciones e historiales) y **2) Carpetas externas** (aplicación con devengo + Mayor Aux, o devolución con informe de deuda + Mayor Aux).
- Arriba se muestra la ubicación (*Inicio › Gestión de ingresos › …*) para volver atrás. Cada vista tiene su propio enlace: `#ingresos`, `#ingresos/aplicaciones` (el enlace anterior `#ingresos/actualizar` lleva a la misma vista), `#ingresos/carpetas/aplicaciones`, `#ingresos/carpetas/devoluciones`, `#ventas`.

## Gestión del mes: aplicaciones y devoluciones

1. Sube el **Excel sin actualizar** y el **Excel actualizado**. La app busca en ambos la columna **"Gestión realizada durante el mes …"** (Diciembre, Enero, Febrero…), esté en la columna que esté.
2. Compara los registros por **RUT** (`COD. AUX.`), **cliente** (`RAZÓN SOCIAL`), **DOC.** y **NRO.** (y `COMPROB.` si un documento se repite), solo los del **responsable** elegido (por defecto **Yanina**), y muestra los cambios.
3. **Generar casos de aplicación y devolución** escribe esos cambios en una copia del Excel sin actualizar (conserva hojas, formato y fórmulas) y prepara los casos solo con los registros del responsable. **Descargar Excel actualizado** baja ese Excel resultante.

Según lo que diga la columna:

- **APLICAR** → memo de aplicación (pestaña *Memos*).
- **DEVOLVER** → devolución (pestaña *Devoluciones*).
- **FINALIZADO** → no se cuenta en *Empresas (total, por razón social)* ni se muestra.
- Cualquier otro texto (o vacío) → **empresa pendiente**, contada por RUT.

Si ya tienes el Excel actualizado, puedes cargarlo directamente en la casilla de abajo. El selector **Responsable de los casos** (en *Datos de los documentos*) permite ver los de otro responsable o de todos.

## Carpetas externas

En *Gestión de ingresos › Carpetas externas* se elige **Aplicaciones** o **Devoluciones** y se suben solo dos antecedentes del cliente, cada uno en **Excel, PDF o imagen**:

| Opción | 1.er antecedente | 2.º antecedente |
| --- | --- | --- |
| Aplicaciones | **Devengo** (devengamiento o devengaciones): documentos de cobro | **Mayor Aux** (MAYOR AUX o MAYOR AUXILIAR): ingresos anticipados |
| Devoluciones | **Informe de deuda** | **Mayor Aux** |

Con **Generar caso a aplicar / a devolver**, la app muestra las mismas tarjetas de **Memos** o **Devoluciones**, con un recuadro **Antecedentes** que indica qué se revisó y qué falta:

- **Aplicación:** los documentos del devengo con saldo se asignan, en orden, a los IPE del Mayor Aux (*Pagar* o *Abonar*), igual que con **Leer correo (imagen)**. Avisa si el saldo del Mayor Aux no alcanza o si sobra.
- **Devolución:** si la deuda total del informe es **$0**, procede la devolución; si hay deuda, la tarjeta indica *No procede* y los IPE quedan sin marcar. Los datos bancarios se completan en la tarjeta, como siempre.

Los Excel del Mayor Aux con el formato del sistema y los PDF del sistema (devengo, informe de deuda RAC000INF07) se leen en el navegador, con un lector de PDF propio ([js/pdftexto.js](js/pdftexto.js)). Las imágenes, los PDF escaneados y las tablas con otro formato se leen con Claude. Generar un caso reemplaza los datos del Excel del mes que estén cargados; antes de hacerlo, la app pide confirmación. El historial se comparte.

## Estructura del Excel

Hoja de trabajo con, entre otras, las columnas: `Responsable`, `Gestión realizada durante el mes …`, `TIPO DE IPE`, `MI GESTION`, `C.F.`, `COD. AUX.`, `DV`, `RAZÓN SOCIAL`, `DOC.`, `NRO.`, `COMPROB.`, `FECHA`, `SALDO`, `XX` (ACREEDOR/DEUDOR), `Justificación Ingreso anticipado` y `Gestión realizada`.

- Las columnas se reconocen por su nombre: el orden y el nombre de la hoja pueden cambiar.
- `Gestión realizada durante el mes …` indica el estado; en planillas sin esa columna, `MI GESTION`. También se acepta el nombre anterior `MIS APUNTES`. Si contiene *aplicar* o *aplicación* el registro va a **Memos**; si contiene *devolver* o *devolución* va a **Devoluciones** (si nombra ambas, queda pendiente). Si dice *finalizado*, no se considera en los totales ni se muestra.
- `TIPO DE IPE` debe coincidir con un tipo del documento GLOSAS: *Pago en exceso, Pago duplicado, Depósito sin identificar, Nota de Crédito, Error en pago, Regularización, Anulación RLE*. "Error en pago" tiene tres redacciones: `Error en pago` (o `Error en pago 1`), `Error en pago 2` y `Error en pago 3`. Si el tipo está vacío, el MOTIVO usa la columna *Justificación*.
- Si el libro trae varias hojas (por ejemplo, el mayor contable), la app usa la hoja de trabajo IPE; se puede cambiar con el selector **Hoja del Excel**.
- La columna ACREEDOR/DEUDOR se reconoce aunque venga sin el encabezado `XX`.
- Cuando un mismo IPE (empresa + documento + número) tiene saldo deudor y acreedor, se muestra **un solo registro** con el saldo acreedor menos el deudor.

## Pestañas

- **Resumen y alertas:** empresas en total (por razón social, sin las FINALIZADO), en Memos, en Devoluciones y **pendientes por RUT** (las que tienen algún ingreso que no dice APLICAR, DEVOLVER ni FINALIZADO), y el listado de esos ingresos, numerado, con su gestión del mes y **categoría** (bandera): 🟥 años anteriores, 🟨 primer semestre del año en curso, 🟩 segundo semestre.
- **Memos (APLICAR):** un **anexo de aplicación** en Word por empresa (con buscador por RUT o empresa). El formato se elige solo según la fecha del IPE: **año en curso** o **años anteriores** (si una empresa tiene IPE de ambos, se generan dos anexos). El **MOTIVO** se redacta con la glosa del TIPO DE IPE de la planilla; los datos a completar aparecen como **[N° factura]**, **[fecha factura]**, etc., con fondo amarillo. Cada IPE puede aplicarse a varios documentos; si se aplica una parte (por ejemplo $20 de $100), lo aplicado pasa al historial y **el resto ($80) sigue pendiente**, con la Nota de diferencia. En el anexo siguiente del mismo IPE, el MOTIVO agrega *"Asimismo, con fecha …, se aplicaron $20, según MEMO N°[N° memo], de fecha …"*.
- **Devoluciones:** un **anexo de devolución** en Word por empresa, con el formato de **año en curso** o **años anteriores** según la fecha del IPE (con buscador por RUT o empresa). **OBSERVACIONES** usa la glosa del TIPO DE IPE; en la app se completan el tipo de cuenta, el N° de cuenta, el **banco** (lista de bancos de Chile u "Otro") y los correos. Lo que falte queda resaltado en el Word. Se puede devolver el total o una parte.
- **Historial de memos** e **Historial de devoluciones:** cada documento descargado queda registrado; se puede volver a descargar, devolver a pendientes, exportar a Excel y respaldar/importar.

### Lectura de imágenes de correos

Usa la misma herramienta de Lector de Boletas: Claude a través de un backend en Google Apps Script ([backend/LEEME.md](backend/LEEME.md)). Lo leído siempre queda editable, con la imagen a la vista y advertencias cuando algo no cuadra.

- **Memos:** con **Leer correo (imagen)** (arriba o en la tarjeta), la app identifica al cliente por RUT o razón social, recorre sus IPE incluidos y asigna los documentos en el orden del correo: *Pagar* si el saldo cubre el documento y *Abonar* si cubre una parte. Advierte si el saldo o el RUT del correo difieren del Excel.
- **Devoluciones:** con **Leer datos bancarios (imagen)** se completan tipo de cuenta, número, banco y correos (excluye los de la DGAC). Advierte si el beneficiario tiene otro RUT.
- **Datos bancarios guardados:** al descargar el Word quedan guardados por RUT en este navegador (se incluyen en el respaldo). Siguen disponibles al cargar el Excel de otro mes. Si queda saldo pendiente tras una devolución parcial, o surge una devolución futura, aparece *"Este cliente registra los siguientes datos bancarios… ¿Confirma?"*: **Sí** los pasa a la tarjeta y al Word; **No** pide subir la imagen.

### Saldo pendiente entre meses

Cada movimiento del historial guarda el saldo que tenía el IPE en el Excel. Al cargar un Excel nuevo, los movimientos aún no reflejados (mismo saldo) se descuentan; si el saldo del Excel ya cambió, se toma el saldo del Excel. Un IPE desaparece de Memos/Devoluciones cuando su saldo pendiente llega a cero.

## Uso mensual

1. Entra a la página publicada, ve a *Gestión de ingresos › Gestión del mes*, sube el Excel sin actualizar y el actualizado, y presiona **Generar casos de aplicación y devolución** (o carga directamente un Excel ya actualizado).
2. Si la hoja no tiene la columna de gestión del mes ni `MI GESTION`, usa **Copiar desde el Excel del mes anterior** (copia MI GESTION y TIPO DE IPE de los registros que ya existían). Opcional: **Descargar hoja de trabajo** para completar los nuevos en Excel y volver a cargarla.
3. Revisa **Resumen y alertas**.
4. En **Memos** y **Devoluciones**: revisa fecha e iniciales, elige el TIPO DE IPE, completa los datos y descarga los Word.
5. Completa en Word los datos resaltados en amarillo.
6. En los **historiales**: descarga un respaldo periódicamente (el historial se guarda en el navegador).

## Uso sin internet (respaldo)

1. Descarga la versión local desde **"Descargar versión sin internet"** (o https://github.com/maxitohappy/ipe-gestion/archive/refs/heads/main.zip).
2. Descomprime el .zip y abre **index.html** con doble clic (Chrome o Edge). Arriba aparecerá *"Modo sin internet"*. La lectura de imágenes sí necesita internet; sin conexión, los datos se completan a mano.

El historial y los datos bancarios se guardan por separado en cada modo; para pasarlo de uno a otro usa **Descargar respaldo** e **Importar respaldo**.

## Desarrollo

Sitio estático (HTML + JavaScript), sin compilación. Librerías incluidas en `vendor/`: SheetJS 0.20.3, PizZip 3.1.7, docxtemplater 3.60.0, FileSaver 2.0.5.

```bash
# probar: basta abrir index.html; o con servidor local
npx http-server .
# si cambia alguna plantilla de templates/, regenerar las plantillas incrustadas
python scripts/embed_template.py
# pruebas
node --test tests/*.test.js
```

Plantillas (`templates/`), editables en Word conservando los marcadores:

Los textos con datos a completar se pasan como listas de partes `{#campo}{#n}{t}{/n}{#m}{t}{/m}{/campo}` (`m` = resaltado).

- `aplicacion_actual.docx` / `aplicacion_anterior.docx` (memorando de aplicación, año en curso / años anteriores): `{razon_social}`, `{rut}`, párrafos `{#motivos}{#primero}MOTIVO{/primero} {#primero}:{/primero} {doc} {nro}: {justificacion…}{/motivos}`, fila `{#items}{doc} {nro} {monto} {docto_aplicar} {monto_aplicar}{/items}`, párrafos `{#notas}… {doc} {nro} por {remanente}…{/notas}` y `ERS/…/ {razon_social}` en el pie. El N° de memorando queda en blanco.
- `devolucion_actual.docx` / `devolucion_anterior.docx` (oficio de devolución): `{rut}`, `{razon_social}`, fila `{#items}{cf} {tipo_docto} {monto} {observaciones…}{/items}`, `{tipo_cuenta…}`, `{numero_cuenta…}`, `{banco…}`, `{monto_total}`, correos (`{#correos}{correo}{/correos}` en año en curso; `{correos_linea}` en años anteriores) y `ERS/…/ {razon_social}` en el pie. En *REF.* quedan `[correo]`, `[fecha]` y `[hora]` resaltados para completar en Word; el N° de oficio queda en blanco.

Las glosas por tipo de IPE están en `js/glosas.js`.
