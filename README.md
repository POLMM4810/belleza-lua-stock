# Belleza Lua: ingresos, gastos y stock

App web (HTML/JS) en GitHub Pages + Firebase (Authentication + Realtime Database, **plan gratuito Spark**).
Herramienta interna: **no emite facturas ni tickets**.

## Qué hace

| Pestaña | Función |
|---|---|
| **Ingresos** | Hojas del talonario por foto (con IA gratuita) o a mano, **con los productos vendidos** (descuentan stock en el mismo paso). Total, base, IVA, cremas y colonias del mes. Avisa de números de hoja sin registrar. Exporta el Excel del mes con el formato de Declarando |
| **Gastos** | Facturas en PDF (se leen sin IA y sin coste) o en foto (con IA). El documento se guarda con el gasto (PDF hasta 1,5 MB o foto reducida, 📄 en la lista) y se ve al abrirlo. Recibos de autónomos y pagos de modelos 115/130/303 del banco en PDF. Gastos sin factura a mano. Totales por categoría |
| **Stock** | Catálogo, escáner de código de barras, pedido, historial. Las facturas de Germaine y de Yodeyma dan entrada en stock automáticamente y las hojas del talonario descuentan lo vendido |
| **Gestoría** | Lo de cada mes para Declarando y la gestoría: selector de mes (por defecto, el anterior), **Excel de ingresos del mes** (formato de siempre, serie FS editable antes de descargar) y **Gastos del mes con facturas (ZIP)**: Excel con la lista de gastos y el PDF o la foto de cada factura (`AAAA-MM-DD_Proveedor_Numero.pdf`); los que no tienen documento salen como «sin factura» |
| **Resumen** | Resultado del mes y del año, gastos por categoría y botón **Actualizar Excel anual** (explicado y con gráficas) |
| **Ajustes** | Clave de IA, NIF del negocio, próximo nº de Declarando, factor PVP, copia de seguridad (descargar y restaurar), histórico de años anteriores y proveedores aprendidos |

### Excel del mes (Declarando)
Se genera sobre `plantilla_mes.xlsx` (el Excel mensual de siempre, vacío de datos) con las mismas reglas:
- Hojas "INGRESOS A+ B" y "FACTURAS GASTOS.", mismos anchos, bordes, colores y formatos (fechas como fecha `DD/MM/YYYY`).
- Una fila por hoja del talonario; una factura de Declarando por día (NIF `2026-000xx` encadenado); si el día llega a 400 €, las hojas se reparten en varias facturas que quedan por debajo de 400 € (factura simplificada).
- Cremas en amarillo, colonias en verde, comisiones SumUp en rojo.
- Gastos: una fila por gasto con su concepto (automático o el que escribas en "Concepto en el Excel").
- La columna M y las filas de TOTAL B quedan vacías / con fórmula: la app no las rellena.
- Nombre del archivo: `MES_<MES>_<AÑO>_MIRIAM_LORENZO.xlsx`.

### Excel anual (para entender cómo va el negocio)
**Resumen → Actualizar Excel anual** genera `Belleza_Lua_Anual_<AÑO>.xlsx` del año que se ve arriba. Se puede sacar cuantas veces quieras: siempre sale con lo último apuntado. Lo hace `excel_anual.js` en el propio móvil, sin librerías ni internet, y se ve bien en la vista previa del iPhone (números y gráficas).

| Hoja | Qué tiene |
|---|---|
| EMPIEZA AQUÍ | Instrucciones, qué significa cada palabra (beneficio, margen, base, IVA…), colores y de dónde sale cada dato |
| RESUMEN | Las cifras clave del año, cuánto hay que facturar al mes y al día para cubrir gastos (los días de trabajo se pueden cambiar en la casilla amarilla), gráficas de ingresos/gastos y de en qué se va el dinero |
| MES A MES | Ingresos, gastos, beneficio, margen y beneficio acumulado de cada mes |
| GASTOS POR CATEGORÍA | 22 categorías en 5 grupos (el local, producto para vender, trabajo y equipo, impuestos y autónomo, servicios y otros), con gráfica |
| HISTÓRICO | Los años comparados desde 2023 |
| GASTOS DETALLE | Cada gasto apuntado en la app |

**Histórico de años anteriores:** los meses de antes de usar la app salen del Excel antiguo. Se cargan una sola vez en **Ajustes → Histórico de años anteriores → Cargar histórico…** con el archivo `historico.json` (se guarda en Firebase, en `config/historico`; no está en este repositorio porque son cifras del negocio). El archivo dice desde qué mes cuenta la app (`"desde": "2026-11"`): antes de ese mes, histórico; desde ese mes, lo apuntado en la app.
- Si un mes anterior a `desde` no está en el histórico pero sí en la app, el Excel anual lo toma de la app (cada mes sale de una sola fuente: nunca se suman las dos).
- Si un mes no está ni en el histórico ni en la app, **Ajustes → Histórico** avisa («⚠ Sin datos…: septiembre 2026, octubre 2026») y ese mes sale vacío en el Excel anual. Se arregla volviendo a cargar un `historico.json` que incluya esos meses.

## Archivos (súbelos todos a la raíz del repositorio)

`index.html`, `lector.js`, `excel_anual.js`, `plantilla_mes.xlsx`, `catalogo.json`, `database.rules.json`, `manifest.json`, `icon-180.png`, `icon-512.png`, `README.md` y la carpeta `vendor/` (contiene `exceljs.min.js`, licencia MIT, y `pdf.worker.min.js` de pdf.js 3.11.174, licencia Apache-2.0)

## Puesta en marcha (unos 30 minutos)

### 1. Firebase (gratis)
1. console.firebase.google.com → **Añadir proyecto** → `belleza-lua-stock` (sin Analytics).
2. **Authentication** → Comenzar → **Correo electrónico/contraseña** → Habilitar.
3. Authentication → **Users** → *Add user*: Miriam y tú.
4. Authentication → **Settings** → *User actions*: desmarca **Enable create (sign-up)**.
5. Authentication → Settings → **Authorized domains** → añade `polmm4810.github.io`.
6. **Realtime Database** → Crear base de datos → **Bélgica (europe-west1)** → modo bloqueado.
7. Realtime Database → **Reglas**: pega `database.rules.json` → Publicar.
8. Realtime Database → **Datos**: crea `usuarios` con un hijo por usuario: clave = **UID** (Authentication → Users → *User UID*), valor = `true`.
9. Configuración del proyecto → **Tus apps** → icono web `</>` → registra "Belleza Lua" → copia `firebaseConfig`.

### 2. `index.html`
Busca `PEGA AQUÍ LA CONFIGURACIÓN` y sustituye el bloque `FIREBASE_CONFIG`. Comprueba que `databaseURL` coincide con la de tu base de datos.

### 3. GitHub Pages
1. Repositorio nuevo `belleza-lua-stock` (POLMM4810) y sube todos los archivos, incluida la carpeta `vendor`.
2. Settings → Pages → *Deploy from a branch* → `main` / `root`.
3. Disponible en `https://polmm4810.github.io/belleza-lua-stock/`.

### 4. IA gratuita para las fotos (opcional pero recomendado)
1. aistudio.google.com → **Get API key** → *Create API key* (no pide tarjeta).
2. En la app: **Ajustes → Clave API** → pega la clave → Guardar → **Probar**.
3. Recomendado: en console.cloud.google.com → *APIs y servicios → Credenciales* → la clave → *Restricciones de aplicaciones: sitios web* → `polmm4810.github.io/*`.

La clave se guarda en tu base de datos de Firebase (solo la leen los dos usuarios autorizados), no en el código público.
Si el modelo deja de existir, en Ajustes → Modelo prueba `gemini-2.5-flash`.

### 5. Primer uso
1. Entra, ve a **Ajustes**: NIF del negocio y próximo nº de Declarando (p. ej. `2026-00183`).
2. **Stock → Cargar catálogo inicial** (solo una vez).
3. iPhone: Safari → Compartir → **Añadir a pantalla de inicio**.

## Modo sencillo (móvil del centro)
**Ajustes → Modo sencillo en este móvil.** Deja a la vista solo **Ingresos** (fotos del talonario y hojas a mano) y **Stock** (buscar, escanear, venta, cabina e historial). Oculta gastos, Excel, copias, ajustes, alta de productos y pedido. Se guarda en ese móvil, no afecta a los demás. Para volver a verlo todo: Ingresos → abajo del todo → **Ver todas las opciones (Paulo)**.

## Productos vendidos en la hoja del talonario
Al dar de alta, revisar (foto) o editar una hoja hay una sección **Productos vendidos**:
- **+ Producto**: busca por nombre, código de barras o referencia, o pulsa **📷 Escanear** (el mismo escáner de Stock).
- Cada línea: producto, unidades (1 por defecto), precio por unidad **con IVA** (el PVP por defecto, se puede cambiar) y ✕ para quitarla. Si añades dos veces el mismo producto, se suman las unidades.
- **Cremas** y **Colonias** se rellenan solas con la suma de las líneas: lo de **Yodeyma** va a Colonias y el resto a Cremas (mientras haya líneas, esos dos campos no se escriben a mano). Sin líneas, se escriben a mano como siempre.
- Cremas + colonias no pueden superar el total de la hoja.
- Para que una colonia cuente como colonia, tiene que tener el proveedor **Yodeyma** (las que se dan de alta solas desde la factura ya lo tienen).
- Si vendes más unidades de las que hay en stock (el stock quedaría en negativo), avisa al guardar: «X tiene 0 en stock; ¿guardar igualmente?». Lo mismo con **− Venta** y **− Cabina** en la ficha del producto.

Al guardar:
- La hoja guarda sus productos y, por cada línea, se registra una **venta** en el historial de stock con la referencia `Hoja Nº X`.
- **Editar** la hoja deshace sus ventas anteriores y aplica las nuevas (solo se mueve la diferencia). **Eliminar** la hoja devuelve las unidades al stock.
- Esas ventas **no se deshacen desde el Historial**: al tocarlas se abre la hoja para corregirla allí.
- **− Venta** en la ficha del producto sigue disponible para ventas sueltas.

Con foto y IA: si la IA lee las líneas de la hoja, propone el producto del catálogo más parecido como **sugerencia** («¿DUO COMFORT SKIN?») con botón **Añadir**. Nada se descuenta sin que lo confirmes.

El Excel de Declarando no cambia: sigue usando el total de cada hoja y las cifras de cremas y colonias.

## Facturas de Yodeyma: colonias en stock
Al subir el PDF de una factura de Yodeyma, la pantalla de revisión ofrece **Dar entrada en stock** (igual que con Germaine):
- Cada colonia de la factura que no exista se da de alta sola: proveedor Yodeyma, uso Venta, coste = precio de la factura sin IVA y PVP = coste × factor PVP (Ajustes). Si ya existe, suma unidades y actualiza el coste.
- Las facturas de Yodeyma no traen código de barras ni referencia: la colonia se reconoce por su descripción («EAU TOILET. POUR FEMME 100 ML»). Por eso el stock va **por tipo y tamaño**, no por fragancia.
- Las líneas a 0 € (probadores, expositores, kits promocionales) no entran en stock. Un producto regalado (precio con descuento total) entra como bonificado.
- **Separar por fragancia:** en Stock, abre la colonia → **Separar por fragancia** → escribe la fragancia y cuántas unidades son. Se crea una ficha para esa fragancia (mismo coste y PVP) y las unidades pasan a ella; si la fragancia ya existe, se suman. Queda en el historial como «Separación» y se puede deshacer el mismo día (se deshacen las dos partes a la vez).
- Para usar el escáner con una colonia: en Stock, abre la colonia → Editar datos del producto → escribe su código de barras.

## Facturas en PDF de proveedores
- Se leen en el móvil sin IA: proveedor, NIF, nº, fecha, base, IVA, retención y total. Siempre hay pantalla de revisión antes de guardar, con el botón **📄 Ver la factura (PDF)** para comparar los datos con el documento.
- Reconoce de serie a los proveedores habituales (empresas): Germaine de Capuccini, Yodeyma, The Beauty Corner (Postquam), Factoría Cosmética, Estética Directo, Yosemite (láser), O2, la luz, AXA, SumUp, Declarando, Ubeira, Alcampo, Mercadona, Leroy Merlin, IKEA y otros. Los particulares (por ejemplo, el casero) se aprenden al guardar su primera factura con «Recordar este proveedor».
- Abonos (facturas rectificativas) en negativo; facturas con suplidos sin IVA; importes con 4 decimales (O2).
- Cuando la factura trae «TOTAL FACTURA» y «TOTAL A PAGAR» distintos (Germaine con bonificaciones o pagos a cuenta), se toma el total de la factura (base + IVA) y se avisa del importe a pagar.
- Justificantes del banco (ING): los **recibos de autónomos** y los **pagos de modelos 115/130/303** se registran como gasto sin factura con su importe, fecha y periodo. Los **adeudos y transferencias** que pagan una factura, los extractos y las declaraciones presentadas muestran un aviso ⚠ porque no son facturas (guardarlos contaría el gasto dos veces).
- Fechas en formato AAAA-MM-DD (Vistaprint, Amazon…) se leen bien.
- Si los importes se leen sin IA pero falta el proveedor, el NIF, el nº o la fecha, y hay clave de IA, la IA rellena **solo los huecos** (no toca importes) y lo indica en la pantalla de revisión.
- En Gastos, el buscador de arriba busca en **todos los meses y años** por proveedor, nº de factura, NIF o importe (sirve para encontrar un gasto guardado con la fecha mal).
- Probado con las 511 facturas en PDF del chat de facturas (2022-2026): en las 413 facturas, el total sale en el 94 % y base + IVA cuadran en el 92 %; los 19 recibos de autónomos y los 4 pagos de modelos salen completos.

## Importar un recuento desde Excel (Stock → Productos → «Importar recuento desde Excel»)
- Hoja **Recuento**: columnas `EAN | Producto | Unidades` (las demás columnas se ignoran). La hoja de testers no se lee.
- Hoja **Altas** (opcional): `EAN | Producto | Proveedor | Categoría | Uso | Unidades`, con los datos de los productos que aún no están en la app.
- Se empareja por código de barras y, si no hay, por el nombre exacto. Antes de aplicar sale una vista previa: los encontrados por código, los encontrados por nombre (revisar) y los que no están, con un desplegable para cada uno: **crear nuevo**, **es este producto** (parecidos) o **no importar**.
- El stock de cada línea pasa a ser el del Excel; lo que no está en el Excel no se toca. Si un producto de la app no tiene código de barras y el Excel sí, se le añade.
- Todo queda en Historial como un solo recuento: tocando cualquiera de sus líneas el mismo día se deshace la importación entera (los productos creados por ella se borran si no se han usado).
- Haz una copia de seguridad antes de importar.

## Consejos para las fotos del talonario
- Una hoja por foto, de frente y con buena luz (la foto oscura o movida falla).
- Que se vean el número rojo, la fecha y el total.
- Siempre aparece una pantalla de revisión antes de guardar: comprueba el total.
- Se pueden seleccionar varias fotos a la vez desde la galería.
- La foto se guarda reducida (≈100-150 KB) junto a la hoja: al abrir la hoja sale arriba (tócala para verla en grande) y en la lista la 📷 indica que tiene foto. Al eliminar la hoja se borra su foto. Las hojas guardadas antes de esta versión no tienen foto. **Requiere publicar las reglas** (`database.rules.json`, nodo `fotos`) en Realtime Database → Reglas.
- Mientras lee, deja la app abierta y en pantalla: si el móvil cambia de app o se bloquea, el iPhone corta la conexión («Load failed»). La app reintenta una vez sola y, si vuelve a fallar, lo explica.

## Copia de seguridad
- **Ajustes → Copia de seguridad → Descargar copia**: un archivo `COPIA_BELLEZA_LUA_AAAA-MM-DD.json` con ingresos, gastos, stock, movimientos, proveedores y ajustes (sin la clave de IA). En el iPhone: Guardar en Archivos / iCloud.
- Hazla una vez al mes, después de sacar el Excel. Si pasan más de 30 días sin copia, la pestaña Ingresos avisa.
- El plan gratuito de Firebase no hace copias automáticas: este archivo es la única copia.

### Restaurar una copia
**Ajustes → Copia de seguridad → Restaurar una copia…** → elige el archivo `COPIA_BELLEZA_LUA_….json`.
1. La app enseña de qué fecha es la copia y cuántas hojas, gastos y productos tiene frente a los de ahora.
2. Al confirmar, **primero descarga una copia de lo que hay ahora** (`ANTES_DE_RESTAURAR_BELLEZA_LUA_….json`), por si te equivocas de archivo.
3. Después sustituye todos los datos (hojas, gastos, stock, movimientos, proveedores y ajustes) por los de la copia. Lo apuntado después de la fecha de la copia se pierde.

La clave de IA y el histórico se conservan si la copia no los trae. Los usuarios no se tocan nunca.

⚠ Si restauras a mano desde la consola de Firebase (Importar JSON), hazlo nodo a nodo y **nunca en la raíz** (`/`): borraría el nodo `usuarios` y nadie podría entrar.

## Numeración de Declarando
- La app guarda qué números ha usado cada mes exportado. Si al exportar un mes los números se pisan con otro mes ya exportado (p. ej. al volver a sacar un mes con una hoja olvidada), avisa antes de generar y propone el siguiente número libre.

## Notas
- Las devoluciones (abonos de Germaine) restan stock y quedan en el historial como «Devolución».
- Las facturas en PDF con texto se leen en el propio móvil, sin IA y sin enviar nada fuera.
- Las fotos se envían a Google solo si hay clave de IA. Con usuarios del EEE, Google aplica a los datos el trato de los servicios de pago (no se usan para entrenar); compruébalo en las condiciones de la API de Gemini.
- La app no guarda las fotos: conserva el talonario y las facturas originales.
- Los proveedores no reconocidos de serie se aprenden al guardar la primera factura (Ajustes → Proveedores aprendidos).

## Gastos fijos y facturas que faltan
- **Letra de la máquina** (sin factura, se paga cada mes): la app la apunta sola el día 1 de cada mes, desde que empieza la app, como gasto «LETRA MÁQUINA» marcado *fijo, sin factura*. El importe se cambia en **Ajustes → Letra de la máquina** (vacío = ya no se paga). Si ese mes ya hay una letra apuntada, no la duplica. Si se borra a propósito, no vuelve a apuntarla ese mes. Cuenta en Gastos, Resumen, Excel anual y en la lista del ZIP de la gestoría («sin factura (pago fijo)», sin marcar como falta).
- **Gastos de cada mes** (teléfono/internet, comisiones de SumUp y cuota de autónomo): si un mes cerrado no tiene ninguno apuntado, **Gastos** lo avisa («Falta apuntar: …»).
- **Amarillo en el Excel anual**: en **GASTOS POR CATEGORÍA** sale en amarillo fuerte solo lo que falta **apuntar** (teléfono / SumUp / cuota de autónomo en un mes cerrado), y EMPIEZA AQUÍ lo lista. Los gastos apuntados sin el PDF en la app no se marcan en el Excel; Gastos los cuenta aparte (sin 📄) como recordatorio.
- **NIF de Declarando**: si no hay ninguno guardado, propone `FSAAAA-0001`, salvo en **2026**, que sigue el talonario anterior y empieza en **`FS2026-0041`**: en 2026 nunca propone un número menor y avisa antes de generar con uno anterior. Luego la app sigue la serie los meses siguientes.

## Hojas B, láser y cremas
- **Láser**: «Depilación» y «Láser» son lo mismo (en el centro toda la depilación es láser). Las hojas antiguas con «Depilación» cuentan como láser y el lector de fotos ya lo apunta como «Láser».
- **Hoja B** (efectivo sin factura): se marca con la casilla **«Hoja B»** al crear o editar la hoja (queda con `origen` «B», nº 0 y **sin clienta**: al marcarla se vacía el campo Clienta; desmarcarla la devuelve a hoja normal). Cuenta como ingreso, pero **nunca como factura**: en el Excel de ingresos va a la columna B (TOTAL B), sumada al último grupo de su día (o al anterior si ese día no hay facturas). Base e IVA se calculan solo con lo facturado.
- **Láser**: tratamiento propio en la hoja. «Depilación láser» = lo cobrado en las hojas con tratamiento Láser, sin contar cremas ni colonias. Sale en Ingresos, en Resumen, en el Excel del mes («DEPILACIÓN LÁSER» y total en azul) y en el Excel anual (MES A MES).
- **Cremas, colonias y láser** por separado en Ingresos, Resumen y Excel anual.
- **Aviso de cremas**: si en el mes hay hojas con cremas escritas a mano que no corresponden a productos vendidos (no descuentan stock), Ingresos lo avisa con los números de hoja.

## Clientas (nombre, tratamiento y cómo nos conoció)
- Cada hoja guarda `clienta` (nombre y apellido) y `servicios` (Facial, Corporal, Masaje, Depilación, Manos y pies, Aparatología, Otro). La IA los propone desde la foto; Miriam los confirma.
- Al escribir el nombre, la app propone la clienta que ya existe si se parece («Marga Saenz» → «Margarita Sáenz») para no duplicarla.
- Ingresos → 👥 Clientas: última visita, visitas, gasto, tratamientos y filtros «más de 60 / 90 días sin venir» (ordenadas por gasto).
- **Cómo nos conoció** (`origenCli` en la hoja): Google, Instagram, Recomendación, Abogados, Calle u Otro. Se pregunta solo cuando el nombre es de una **clienta nueva** (en hojas a mano y en la revisión de fotos). Si no se marca, avisa antes de guardar («¿Guardar sin origen?»). El origen se guarda en la **primera hoja** de la clienta: al editar esa hoja se puede corregir o rellenar (también en clientas antiguas); en las demás hojas no se pregunta. Si se borra la primera hoja, el origen pasa a la siguiente.
- Ingresos → 👥 Clientas → **Clientas nuevas por mes**: cuántas clientas nuevas hubo cada mes (mes de su primera hoja, últimos 12 meses de calendario, los vacíos con 0) y por qué vía llegaron. Las anteriores a esta opción salen como «Sin indicar». La ficha de cada clienta muestra «nos conoció por …».
- Solo nombre y categoría de tratamiento: no guardar notas de piel, alergias ni salud. Informar a las clientas en recepción; para promociones, su permiso.
- El Excel de Declarando no cambia.

## Versión de la app
- Al final de **Ajustes** sale «Versión AAAA-MM-DD · #nº»: la fecha y el nº del último cambio (PR) publicado. Para saber si el móvil tiene la última versión, compárala con el último PR fusionado en GitHub. Si sale una anterior: cerrar la app del todo y volver a abrirla (o recargar en Safari).
- **En cada PR** hay que actualizar esa línea (`id="appVer"` en `index.html`) con la fecha y el nº del PR.
