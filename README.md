# Gestión IPE

Aplicación web para la gestión mensual de **ingresos percibidos en exceso (IPE)** a partir del Excel de control.

**Privacidad:** el Excel se procesa solo en el navegador y no se envía a internet. Solo las **imágenes de correos que el usuario sube** salen del navegador: pasan por el backend en Google Apps Script hacia Claude (Anthropic) para leerlas, y el backend no las guarda. Nada de esto queda en este repositorio.

## Navegación

- **Inicio:** dos secciones, **Gestión de ingresos** y **Ventas** (en construcción).
- **Gestión de ingresos:** menú con **1) Actualizar gestión realizada**, **2) Aplicaciones y devoluciones** (carga del Excel del mes, resumen, memos, devoluciones e historiales) y **3) Carpetas externas** (aplicaciones o devoluciones a partir de la carpeta de un cliente).
- Arriba se muestra la ubicación (*Inicio › Gestión de ingresos › …*) para volver atrás. Cada vista tiene su propio enlace: `#ingresos`, `#ingresos/actualizar`, `#ingresos/aplicaciones`, `#ingresos/carpetas/aplicaciones`, `#ingresos/carpetas/devoluciones`, `#ventas`.

## Carpetas externas

En *Gestión de ingresos › Carpetas externas* se elige **Aplicaciones** o **Devoluciones** y se sube la carpeta del cliente (o varias carpetas, una por cliente, o los archivos sueltos; también se pueden arrastrar). La app lee los archivos, revisa las reglas y muestra las mismas tarjetas de **Memos** o **Devoluciones**, con un recuadro **Antecedentes de la carpeta** que indica qué se revisó y qué falta.

Archivos que reconoce:

| Antecedente | Formato | Qué se lee |
| --- | --- | --- |
| Mayor Aux | Excel | Los IPE del cliente (base de la aplicación o devolución). Un Excel con varios clientes no se usa. |
| Informe de deuda | PDF (reporte RAC000INF07) | Fecha, RUT, documentos pendientes y total. |
| Correo | PDF impreso del correo, o imagen | Quién autoriza, el monto y la tabla de documentos; datos bancarios. |
| Devengo | PDF | Documento, saldo y estado. |
| Memo / oficio anterior | PDF o Word | Número, fecha y firma; datos bancarios del oficio. |

Reglas:

- **Aplicación (prioridad 1):** el correo en que el cliente (no la DGAC) autoriza la aplicación. Se toma la autorización más reciente y la tabla de documentos de la solicitud que responde. La tabla se lee con Claude, y los IPE se asignan en orden (*Pagar* o *Abonar*), igual que con **Leer correo (imagen)**.
- **Devolución (prioridad 1):** Mayor Aux e informe de deuda. Si la deuda total es **$0**, procede la devolución. Si hay deuda, la tarjeta indica *No procede* y los IPE quedan sin marcar.
- **Prioridad 2:** el resto de los antecedentes complementa la revisión: los documentos del correo se cruzan con el informe de deuda y los devengos; se avisa si el monto autorizado difiere del saldo del Mayor Aux o si la carpeta ya trae un memo u oficio; y los datos bancarios se toman del oficio o del correo para que se verifiquen.

Los PDF se leen en el navegador con un lector propio ([js/pdftexto.js](js/pdftexto.js)), sin bibliotecas externas. Solo las **imágenes** de los correos (la tabla de documentos o los datos bancarios) se envían a Claude. Un PDF escaneado, sin texto, se indica en la lista de archivos para revisarlo a mano. Cargar una carpeta reemplaza los datos del Excel del mes que estén cargados; antes de hacerlo, la app pide confirmación. El historial se comparte.

## Estructura del Excel

Hoja de trabajo con, entre otras, las columnas: `TIPO DE IPE` (B), `MI GESTION` (C), `C.F.`, `COD. AUX.`, `DV`, `RAZÓN SOCIAL`, `DOC.`, `NRO.`, `COMPROB.`, `FECHA`, `SALDO`, `XX` (ACREEDOR/DEUDOR), `Justificación Ingreso anticipado` y `Gestión realizada`.

- Las columnas se reconocen por su nombre: el orden y el nombre de la hoja pueden cambiar.
- `MI GESTION` indica el estado. También se acepta el nombre anterior `MIS APUNTES`. Si contiene *aplicar* o *aplicación* el registro va a **Memos**; si contiene *devolver* o *devolución* va a **Devoluciones** (si nombra ambas, queda pendiente). Si dice *finalizado*, no se considera en los totales ni se muestra.
- `TIPO DE IPE` debe coincidir con un tipo del documento GLOSAS: *Pago en exceso, Pago duplicado, Depósito sin identificar, Nota de Crédito, Error en pago, Regularización, Anulación RLE*. "Error en pago" tiene tres redacciones: `Error en pago` (o `Error en pago 1`), `Error en pago 2` y `Error en pago 3`. Si el tipo está vacío, el MOTIVO usa la columna *Justificación*.
- Si el libro trae varias hojas (por ejemplo, el mayor contable), la app usa la hoja de trabajo IPE; se puede cambiar con el selector **Hoja del Excel**.
- La columna ACREEDOR/DEUDOR se reconoce aunque venga sin el encabezado `XX`.
- Cuando un mismo IPE (empresa + documento + número) tiene saldo deudor y acreedor, se muestra **un solo registro** con el saldo acreedor menos el deudor.

## Pestañas

- **Resumen y alertas:** empresas en total (por razón social), en Memos, en Devoluciones y pendientes (las que no están en ninguna de las dos), y el listado de los ingresos anticipados de las **empresas pendientes**, numerado, con su MI GESTION y **categoría** (bandera): 🟥 años anteriores, 🟨 primer semestre del año en curso, 🟩 segundo semestre.
- **Memos (APLICAR):** un **anexo de aplicación** en Word por empresa (con buscador por RUT o empresa). El formato se elige solo según la fecha del IPE: **año en curso** o **años anteriores** (si una empresa tiene IPE de ambos, se generan dos anexos). El **MOTIVO** se redacta con la glosa del TIPO DE IPE de la planilla; los datos a completar aparecen como **[N° factura]**, **[fecha factura]**, etc., con fondo amarillo. Cada IPE puede aplicarse a varios documentos; si se aplica una parte (por ejemplo $20 de $100), lo aplicado pasa al historial y **el resto ($80) sigue pendiente**, con la Nota de diferencia. En el anexo siguiente del mismo IPE, el MOTIVO agrega *"Asimismo, con fecha …, se aplicaron $20, según MEMO N°[N° memo], de fecha …"*.
- **Devoluciones:** un **anexo de devolución** en Word por empresa, con el formato de **año en curso** o **años anteriores** según la fecha del IPE (con buscador por RUT o empresa). **OBSERVACIONES** usa la glosa del TIPO DE IPE; en la app se completan el tipo de cuenta, el N° de cuenta, el **banco** (lista de bancos de Chile u "Otro") y los correos. Lo que falte queda resaltado en el Word. Se puede devolver el total o una parte.
- **Historial de memos** e **Historial de devoluciones:** cada documento descargado queda registrado; se puede volver a descargar, devolver a pendientes, exportar a Excel y respaldar/importar.

### Lectura de imágenes de correos

Usa la misma herramienta de Lector de Boletas: Claude a través de un backend en Google Apps Script ([backend/LEEME.md](backend/LEEME.md)). Lo leído siempre queda editable, con la imagen a la vista y advertencias cuando algo no cuadra.

- **Memos:** con **Leer correo (imagen)** (arriba o en la tarjeta), la app identifica al cliente por RUT o razón social, recorre sus IPE incluidos y asigna los documentos en el orden del correo: *Pagar* si el saldo cubre el documento y *Abonar* si cubre una parte. Advierte si el saldo o el RUT del correo difieren del Excel.
- **Devoluciones:** con **Leer datos bancarios (imagen)** se completan tipo de cuenta, número, banco y correos (excluye los de la DGAC). Advierte si el beneficiario tiene otro RUT.
- **Datos bancarios guardados:** al descargar el Word quedan guardados por RUT en este navegador (se incluyen en el respaldo). Siguen disponibles al cargar el Excel de otro mes. Si queda saldo pendiente tras una devolución parcial, o surge una devolución futura, aparece *"Este cliente registra los siguientes datos bancarios… ¿Confirma?"*: **Sí** los pasa a la tarjeta y al Word; **No** pide subir la imagen.

### Actualizar "Gestión realizada" desde el Excel de un responsable

Opcional, antes de cargar el Excel del mes (*Gestión de ingresos › Actualizar gestión realizada*):

1. **Excel por actualizar:** el Excel IPE del mes (por ejemplo, la hoja *CF.0 al 07 de octubre*). Se proponen las hojas que tienen las columnas `Responsable` y `Gestión realizada`.
2. **Excel actualizado:** el Excel que devolvió el responsable, con su columna `Gestión realizada` al día.
3. **Responsable:** se propone el del Excel actualizado (por ejemplo, Yanina). Solo se actualizan los registros de ese responsable.

Los registros se emparejan por `COD. AUX.` + `DOC.` + `NRO.`; si el documento se repite en varias filas, se distinguen por `COMPROB.`. Antes de descargar se muestra cada cambio (último paso antes y después) y los registros que quedan como estaban: los que no están en el Excel actualizado, los que vienen vacíos y los que no se pueden distinguir. El Excel descargado es una copia del original en la que solo cambian esas celdas, y conserva las otras hojas, el formato y las fórmulas. Con **Descargar y cargarlo en la app** además queda cargado para seguir trabajando.

### Saldo pendiente entre meses

Cada movimiento del historial guarda el saldo que tenía el IPE en el Excel. Al cargar un Excel nuevo, los movimientos aún no reflejados (mismo saldo) se descuentan; si el saldo del Excel ya cambió, se toma el saldo del Excel. Un IPE desaparece de Memos/Devoluciones cuando su saldo pendiente llega a cero.

## Uso mensual

1. Entra a la página publicada, ve a *Gestión de ingresos › Aplicaciones y devoluciones* y arrastra el Excel del mes.
2. Si la hoja no tiene `MI GESTION`, usa **Copiar desde el Excel del mes anterior** (copia MI GESTION y TIPO DE IPE de los registros que ya existían). Opcional: **Descargar hoja de trabajo** para completar los nuevos en Excel y volver a cargarla.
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
