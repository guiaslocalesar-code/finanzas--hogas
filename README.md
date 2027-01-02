# A Finanzas Hogar Worker

Migracion de una app de finanzas personales desde Google Apps Script a Cloudflare Workers con Hono + TypeScript, manteniendo Google Sheets como base de datos.

## Que incluye

- API REST sobre Cloudflare Workers
- Frontend estatico servido por el mismo Worker
- Integracion con Google Sheets API v4 por HTTP directo
- OAuth2 con Service Account y JWT firmado manualmente
- Deploy automatico con GitHub Actions en cada push a `main`
- Modulo adicional para tarjetas, resumenes, cuotas y reintegros del negocio

## Inicio, historial y asignaciones

`GET /api/overview?yearMonth=AAAA-MM` requiere la sesión de la app. Devuelve los movimientos, las métricas de tarjetas, los vencimientos, el resumen de presupuestos y las personas activas. El Worker obtiene las hojas que necesita en una lectura agrupada de Google Sheets. Las otras secciones cargan sus datos al abrirse.

En el MCP, `consultar_presupuestos` recibe `mes` en formato `AAAA-MM` y devuelve metas, avance y gastos por categoría. `guardar_presupuestos` recibe `mes` y `metas: [{ categoria, limite, titular? }]` para crear o actualizar límites en ARS por categoría y titular. El titular por defecto es Hogar. Los cambios se reflejan en Presupuestos de la app.

Los movimientos se pueden filtrar por mes, tipo y persona. Los gastos e ingresos antiguos aparecen como **Sin asignar** hasta que se editen. Al guardar la primera asignación, la app agrega la columna opcional `assignedUserId` al final de los encabezados de `Transacciones`. Esta migración aditiva conserva los encabezados y filas existentes. Los endpoints de alta y edición aceptan `assignedUserId`. Para quitar una asignación, enviá una cadena vacía.

La navegación usa una barra lateral en escritorio y una barra inferior en celular. **Preferencias → Apariencia** conserva el tema claro u oscuro en el navegador. **Reportes** usa los ingresos y gastos registrados para mostrar el flujo de seis meses, la evolución del balance y la comparación con el mes anterior.

## Objetivos personales

En **Más → Objetivos**, cada cuenta puede crear metas de ahorro en ARS o USD, límites de gasto y metas personales. El ahorro se completa al alcanzar el importe. Un límite muestra el gasto acumulado y cuánto queda disponible o cuánto se excedió. El usuario lo cierra cuando termina de seguirlo. Las metas personales usan un porcentaje de avance de 0 a 100 y pueden tener una fecha opcional. Los importes de los objetivos se actualizan manualmente en su ficha. Este registro es independiente de los movimientos.

- `GET /api/goals` lista los objetivos de la cuenta autenticada.
- `POST /api/goals` acepta `id` UUID, `name`, `kind` (`saving`, `spending` o `personal`) y `targetDate` (fecha ISO o cadena vacía). Ahorro y límites requieren `currency` y `targetAmount`. El campo acumulado es `savedAmount` para ahorro o `spentAmount` para gasto. En gasto, `completed` indica que el usuario cerró el seguimiento. Una meta personal usa `progressPercent`.
- `PATCH /api/goals/:id` acepta cambios a los campos del tipo registrado. La moneda y el tipo se fijan al crear el objetivo. Enviá el acumulado total para actualizar un monto.
- Los registros anteriores de `ObjetivosPersonales` se leen como metas de ahorro. Los campos nuevos se agregan al final de la hoja.

## Contraseñas del hogar

**Contraseñas** está en el menú principal de escritorio y en **Más** en el celular. Cada cuenta tiene su propia caja. Al crearla se establece una clave maestra distinta de la clave de ingreso. La clave maestra se usa solo en el navegador y no tiene recuperación mediante la app.

El navegador cifra nombres, usuarios, contraseñas, referencias y notas con Web Crypto. Deriva una clave AES-GCM de 256 bits con PBKDF2-HMAC-SHA256, 600.000 iteraciones y una sal aleatoria de 16 bytes. Cada guardado usa un IV aleatorio de 12 bytes. El Worker guarda solo el sobre cifrado en un Durable Object por cuenta. No se utiliza Google Sheets ni se exponen accesos por MCP. La caja se bloquea al salir de la página, al ocultarla o después de tres minutos de inactividad.

- `GET /api/vault` exige sesión y devuelve únicamente el sobre cifrado y su revisión de la cuenta autenticada.
- `PUT /api/vault` exige la misma sesión y origen, y recibe `owner`, `revision` y `sealed`. Una revisión que cambió en otro dispositivo devuelve 409 para evitar sobrescrituras.

## Tareas personales

En **Tareas** (celular: **Más → Tareas**) podés elegir un día del calendario, agregar tareas, editarlas desde la derecha y marcarlas o reabrirlas. Cada sesión ve únicamente su lista. El módulo agrega al final de la hoja TareasPersonales las columnas dueTime, reminderMinutes, notifiedAt y deletedAt. Las filas anteriores conservan sus datos y quedan sin horario ni aviso. Cada hora se expresa en hora argentina (UTC−03:00).

- GET /api/tasks lista las tareas de la sesión.
- POST /api/tasks acepta id UUID, title, notes, dueDate (AAAA-MM-DD), dueTime (HH:mm) y reminderMinutes (cadena vacía, "0", "5", "10", "15", "30", "60" o "1440"). Solo el identificador y el título son obligatorios. Reutilizá el UUID para reintentos.
- PATCH /api/tasks/:id admite esos campos salvo id, y completed booleano. Quitar la fecha limpia la hora y el aviso. Quitar la hora desactiva el aviso.
- DELETE /api/tasks/:id quita la tarea y el aviso, borra su contenido y conserva el ID con fecha de baja para evitar recreaciones por reintentos.

### Seguimiento con Cabeza

En /mcp/cabeza, OAuth identifica al administrador. Para el acceso privado por Bearer en /mcp se requiere configurar DOT_TASK_USER_ID con el ID de un superadmin activo. Sin esa vinculación, el token compartido queda fuera de las tareas personales.

- `listar_tareas` filtra por `tareaId`, `estado`, `responsableId` y `prioridad`. `crear_tarea` y `actualizar_tarea` aceptan `responsableId` de `listar_personas` y prioridad `baja`, `normal`, `alta` o `urgente`. El responsable indica a quién le toca la tarea. La lista y los avisos siguen vinculados a la cuenta titular. Las filas anteriores toman como responsable al titular y prioridad normal. La API de Tareas expone los mismos campos como `assigneeId` y `priority`.
- Usá `actualizar_tarea` con `fechaLimite`, `hora` y `minutosAntes` para reprogramar. El valor 0 avisa a la hora exacta y -1 desactiva el aviso. Con `completada: true` se completa por ID y con `completada: false` se reabre.
- Con `consultar_recordatorios` pasá un `entregaId` UUID estable por revisión. El Worker reserva los avisos listos durante diez minutos. Reutilizá `entregaId` al reintentar la consulta. Usá `claveEntrega` como clave de deduplicación en el cliente o canal de envío. Después del envío, confirmá con `confirmar_recordatorio` y el par `avisoId`, `entregaId`. El Worker guarda la confirmación y acepta repetirla. Si el cliente pierde conexión antes de confirmarla, debe consultar su clave de entrega antes de reenviar. `incluirFuturos=true` incluye avisos de referencia sin reservar.
- Los clientes anteriores pueden consultar tareas con `consultar_recordatorios` sin reserva y confirmar con `tareaId` y `avisoUTC` exactos. Para deduplicar los avisos de todas las secciones usá la conexión con reserva. Reprogramar o completar una tarea cancela el horario anterior.
- En Tareas → Recordatorios hay una instrucción copiable para solicitar la revisión. Activá y verificá la programación en Cabeza para recibir notificaciones con la aplicación cerrada.

## Notificaciones del hogar

La campana abre los avisos de vencimientos, presupuestos, tareas con aviso, objetivos, reportes de Mercado Pago y operaciones pendientes agrupadas por cuenta. Las metas y tareas son privadas de su titular. Los avisos de Mercado Pago respetan el permiso de administrador de la bandeja. Los datos y estados se mantienen en el Worker de Finanzas Hogar, con su propio Durable Object y una separación por cuenta. Se reutilizan las hojas existentes. Archivar o leer un aviso no modifica su fuente, mientras que confirmar un pago o terminar una tarea desde su módulo resuelve el aviso cuando se vuelve a consultar.

- `GET /api/notifications` devuelve avisos, preferencias y fuentes temporalmente no disponibles.
- `PATCH /api/notifications` recibe `avisoId`, `accion` (`leer`, `no_leido`, `postergar`, `reactivar`, `archivar`) y `hastaUTC` al postergar. El horario se elige en hora argentina en la app.
- `PUT /api/notifications/preferences` guarda categorías activas, umbral de presupuesto, anticipación de vencimientos y hora del resumen. Los valores iniciales son 80%, 3 días y 08:00 de Argentina.
- `GET /api/notifications/push` provee la clave pública de suscripción. `PUT /api/notifications/push` vincula `deviceId` UUID y la suscripción del navegador o la quita con `subscription: null`. La suscripción se solicita desde la campana. En iPhone usá la app agregada a la pantalla de inicio. El aviso de pantalla bloqueada contiene solo un texto genérico.
- `listar_notificaciones` admite filtro por grupo y estado resuelto. `actualizar_notificacion` cambia el estado del aviso con los mismos campos que la API. Ninguna de estas herramientas registra gastos ni inicia pagos.

Cloudflare revisa push cada cinco minutos aunque la app esté cerrada. Se conservan los recibos por dispositivo y se reintentan los envíos que el proveedor no aceptó. Cabeza y push coordinan reservas y confirmaciones para evitar avisar dos veces por el mismo evento. Un navegador puede reemplazar notificaciones repetidas con la misma etiqueta si se interrumpe el proceso después de enviar y antes de guardar el recibo.

## Conectar un agente privado por MCP

La ruta HTTPS `/mcp` usa Streamable HTTP sin estado. Está deshabilitada hasta que el Worker tenga el secret `DOT_API_TOKEN`. Configurá una clave aleatoria de uso exclusivo con `npx wrangler secret put DOT_API_TOKEN` y guardala en el gestor de secretos del cliente. El cliente debe poder enviar `Authorization: Bearer <clave>`. Para un cliente privado de Codex, se puede usar una entrada como esta, con el dominio real del Worker:

```toml
[mcp_servers.finanzas_hogas]
url = "https://<dominio-del-worker>/mcp"
bearer_token_env_var = "FINANZAS_HOGAS_MCP_TOKEN"
```

El agente puede listar personas, consultar y registrar movimientos, asignarlos y corregir importe, fecha o categoría con `actualizar_movimiento`. Cada alta o corrección recibe una `solicitudId` estable. Los reintentos deben conservar ese ID y los datos originales. Las correcciones registran el valor anterior y el nuevo en `AuditoriaMovimientos`.

Los movimientos pueden guardar `paymentMethod` y `paymentCardId` en las columnas opcionales de `Transacciones`. En MCP son `medioPago` y `tarjetaId`. Los medios admitidos son `cash`, `transfer`, `mercado_pago`, `credit_card`, `debit_card`, `prepaid_card` y `other`. El saldo o pago del resumen se muestra a partir de la conciliación con un consumo bancario. Elegir la tarjeta como medio de pago no registra un pago del resumen.

### Tarjetas y resúmenes desde MCP

| Herramienta | Operación |
|---|---|
| `listar_tarjetas`, `crear_tarjeta` | Consultar o crear tarjetas por alias, entidad, tipo, titular y últimos cuatro dígitos. |
| `consultar_resumenes`, `registrar_resumen`, `actualizar_resumen_tarjeta` | Consultar y registrar el resumen por tarjeta y mes de vencimiento, con saldos, mínimo y ajustes por moneda. |
| `importar_resumen_tarjeta` | Previsualizar o importar un archivo PDF en `pdfBase64`, CSV en `csv` o filas estructuradas en `entries`. |
| `registrar_consumos_resumen`, `actualizar_consumo` | Registrar lotes, distribuir importes y vincular operaciones al movimiento existente. |
| `buscar_movimientos_para_conciliar` | Sugerir movimientos compatibles antes de confirmar un vínculo. |
| `consultar_cuotas`, `proyectar_tarjetas` | Ver compras financiadas, cuotas pendientes, detalle histórico y baja mensual del compromiso por tarjeta, titular y clasificación. |
| `registrar_pago_resumen` | Confirmar pagos totales o parciales y registrar devoluciones. El saldo bancario se mantiene separado de los gastos. |

Usá el `cardId` provisto por `listar_tarjetas` y el período `AAAA-MM` del vencimiento. Cada escritura usa `requestId`, cada consumo debería tener su propia `reference` y las cuotas de una misma compra deberían conservar `planReference` entre meses. Las operaciones y su auditoría se guardan de forma aditiva en `OperacionesTarjeta`. Un resumen con detalle incompleto queda marcado como parcial y sus diferencias se muestran para conciliación.

Para PDF revisá `previewOnly: true` antes de guardar. La extracción puede requerir revisión según el banco y la calidad del archivo. CSV admite coma, punto y coma o tabulador. Las columnas obligatorias son `comercio` e `importe`. También admite `fecha`, `titulo`, `moneda`, `tipo`, `cuota`, `cuotas`, `referencia`, `plan_id`, `vencimiento`, `cierre`, `total_resumen` y `pago_minimo`. Las monedas se muestran por separado. Un pago de tarjeta, saldo anterior o transferencia no crea un movimiento de gasto. El campo `link` de `actualizar_consumo` vincula una operación al ID de un movimiento compatible que ya existe.

### Vencimientos, categorías y transferencias internas

- `consultar_vencimientos` acepta `mes` (AAAA-MM), `concepto`, `cuenta`, `estado` (`pendiente`, `parcial`, `pagado`, `atrasado`) y `origen` (`cuenta`, `tarjeta`, `movimiento`). Devuelve el ID y la moneda de cada registro.
- `crear_vencimiento` y `actualizar_vencimiento` usan CuentasPorPagar. Al crear, reutilizá el UUID de `solicitudId` en los reintentos. `cuenta` guarda el alias de la cuenta o servicio y es independiente de `titular`. Para corregir un resumen usá `actualizar_resumen_tarjeta`. Para cambiar la fecha límite de un gasto existente usá `actualizar_movimiento` con `vencimiento`.
- `registrar_pago_vencimiento` registra un pago ya realizado con el ID, el origen y un UUID estable. En una cuenta por pagar, indicar `importe` registra un abono y omitirlo liquida el saldo. Para tarjetas indicá importe, moneda y fecha. Los movimientos con vencimiento de la modalidad anterior admiten confirmar el pago completo en el registro existente. Los recibos de CuentasPorPagar se guardan junto al importe pagado en la misma fila. La API existente acepta `requestId` al registrar un pago.
- `listar_categorias` usa el catálogo que se muestra en la app y devuelve ingresos y gastos por separado. Podés filtrar con `tipo: income` o `tipo: expense`.
- Para conciliar una transferencia desde la bandeja de Mercado Pago, enviá `clasificacion: transferencia_interna` y `destinoInterno: { tipo: "efectivo" }` o `destinoInterno: { tipo: "cuenta_propia", cuenta: "Alias de destino" }`. El destino queda en la decisión de la bandeja y la transferencia entra en el registro neutral, fuera de ingresos y gastos. Usá el ID de la operación de origen y un alias de cuenta confirmado por el usuario.

`GET /api/settings/mcp-status` permite que un administrador con sesión valide el listado y las consultas del MCP instalado en el Worker. Devuelve nombres de herramientas y resultados de verificación sin exponer tokens, tareas, importes ni otros registros.

El frontend consulta `GET /api/cards/workspace`. Las escrituras autenticadas se realizan en `/api/cards/workspace/import`, `/statement`, `/entry`, `/reconcile` y `/payment` bajo ese prefijo. La búsqueda de candidatos usa `GET /api/cards/workspace/matches/:id`. Los diseños de flujo, clasificación y proyección comparten la misma lógica de negocio con el MCP.

Esta configuración es para clientes privados con soporte de token Bearer. Un cliente que solo admita OAuth requiere configurar un proveedor de OAuth. La clave no se comparte en el repositorio, la planilla ni los mensajes al agente.

En la app, **Ajustes → Conectar DOT** permite copiar la URL y el token desde una cuenta superadmin. El botón de copia consulta `POST /api/settings/dot-token` con la sesión de la app. La respuesta lleva `Cache-Control: private, no-store`.

## Estructura

```text
.
|-- .github/workflows/deploy.yml
|-- AGENT.md
|-- README.md
|-- package.json
|-- tsconfig.json
|-- wrangler.toml
`-- src
    |-- index.ts
    |-- lib
    |   |-- finance-modules.ts
    |   |-- google-auth.ts
    |   |-- sheets.ts
    |   `-- types.ts
    `-- static
        `-- index.html
```

## Requisitos previos

- Node.js 20 o superior
- Cuenta de Cloudflare con Workers habilitado
- Un Google Sheet existente con una pestana llamada `Transacciones`
- Una Google Service Account con acceso al Google Sheet

## Hojas y headers esperados

La pestana `Transacciones` usa estos headers:

```text
id,type,amount,category,description,date,createdAt,dueDate
```

Si la hoja esta vacia, el Worker crea esos headers automaticamente en la primera fila.

La ampliacion modular de tarjetas usa estas hojas adicionales:

- `Tarjetas`
  - `cardId,issuer,brand,bank,holder,last4,closeDay,dueDay,active,createdAt,creditLimit`
  - `creditLimit` es un importe opcional en ARS. La columna se agrega al final de la hoja existente y se puede configurar desde el formulario de la tarjeta.
- `ResumenesTarjeta`
  - `summaryId,cardId,issuer,bank,holder,fileName,statementDate,closingDate,dueDate,nextDueDate,totalAmount,minimumPayment,currency,rawText,parseStatus,createdAt`
- `CuotasProyectadas`
  - `projectionId,summaryId,cardId,issuer,monthLabel,yearMonth,amount,sourceType,confirmed,createdAt`
- `CuotasDetalle`
  - `installmentId,summaryId,cardId,purchaseDate,merchant,installmentNumber,installmentTotal,amount,dueMonth,dueDate,ownerType,businessPercent,businessAmount,personalAmount,reimbursementStatus,notes,createdAt`
- `ReintegrosNegocio`
  - `reimbursementId,sourceType,sourceId,cardId,concept,totalPaid,businessAmount,personalAmount,reimbursementStatus,reimbursementDueDate,reimbursedAmount,reimbursedDate,notes,createdAt`

Estas hojas se crean o migran en forma aditiva con `POST /api/setup/modules` o al usar por primera vez los endpoints nuevos.

## Instalacion local

1. Instalar dependencias:

   ```bash
   npm install
   ```

2. Configurar variables del Worker.

   En Cloudflare defini:

   - `SPREADSHEET_ID`
   - `SERVICE_ACCOUNT_EMAIL`

3. Configurar el secret privado en Cloudflare:

   ```bash
   npx wrangler secret put PRIVATE_KEY
   ```

   Pega la private key completa de la Service Account. Si la guardas con `\n`, el codigo la normaliza.

4. Levantar el entorno local:

   ```bash
   npm run dev
   ```

## Variables y secretos necesarios

### En Cloudflare Workers

- `SPREADSHEET_ID`
- `SERVICE_ACCOUNT_EMAIL`
- `PRIVATE_KEY`

### En GitHub Actions

Agregar estos repository secrets:

- `CLOUDFLARE_ACCOUNT_ID`
- `CLOUDFLARE_API_TOKEN`
- `PRIVATE_KEY`
- `SPREADSHEET_ID`
- `SERVICE_ACCOUNT_EMAIL`

## Como obtener y compartir la Service Account

1. Crear una Service Account en Google Cloud.
2. Habilitar la Google Sheets API en el proyecto.
3. Generar una clave privada tipo JSON.
4. Copiar:
   - `client_email` como `SERVICE_ACCOUNT_EMAIL`
   - `private_key` como `PRIVATE_KEY`
5. Compartir el Google Sheet con el email de la Service Account con permisos de editor.

Importante:

- No subir el JSON de credenciales al repositorio.
- No hardcodear la `PRIVATE_KEY`.

## Como configurar GitHub Actions

1. Ir a `Settings > Secrets and variables > Actions`.
2. Crear los secrets:
   - `CLOUDFLARE_ACCOUNT_ID`
   - `CLOUDFLARE_API_TOKEN`
   - `PRIVATE_KEY`
   - `SPREADSHEET_ID`
   - `SERVICE_ACCOUNT_EMAIL`
3. Hacer push a la rama `main`.

El workflow ejecuta:

- `npm ci`
- `npm run typecheck`
- `wrangler deploy`
- sincronizacion del secret `PRIVATE_KEY` en Cloudflare

## Como configurar Cloudflare

1. Crear el Worker.
2. Actualizar `wrangler.toml` con el `name` final.
3. Definir `SPREADSHEET_ID` y `SERVICE_ACCOUNT_EMAIL` como variables del Worker.
4. Cargar el secret:

   ```bash
   npx wrangler secret put PRIVATE_KEY
   ```

5. Desplegar:

   ```bash
   npm run deploy
   ```

## Endpoints

- `GET /`
- `GET /health`
- `GET /api/transactions`
- `POST /api/transactions`
- `PATCH /api/transactions`
- `DELETE /api/transactions/:id`
- `GET /debug/sheets`
- `POST /api/setup/modules`
- `GET /api/cards`
- `POST /api/cards`
- `PATCH /api/cards`
- `GET /api/card-summaries`
- `POST /api/card-summaries`
- `POST /api/card-summaries/import`
- `GET /api/installments/projections`
- `GET /api/installments/detail`
- `PATCH /api/installments/detail`
- `GET /api/installments/outlook`
- `GET /api/reimbursements`
- `POST /api/reimbursements`
- `PATCH /api/reimbursements`
- `GET /api/mercado-pago/reports?accountId=mp-leandro` lista los reportes CSV listos de la cuenta configurada.
- `POST /api/mercado-pago/import/preview` devuelve una vista previa sin guardar movimientos.
- `POST /api/mercado-pago/import/commit` guarda hasta 100 movimientos elegidos en la vista previa.

## Contrato de datos base

Cada transaccion responde este formato:

```json
{
  "id": "1712500000000",
  "type": "expense",
  "amount": 12500,
  "category": "Supermercado",
  "description": "Compra semanal",
  "date": "2026-04-08",
  "createdAt": "2026-04-08T14:30:00.000Z",
  "dueDate": ""
}
```

Notas:

- `amount` sale siempre como numero.
- `dueDate` se conserva aunque este vacio.
- Las fechas vacias se devuelven como string vacio.
- Si existen columnas extra en el sheet, no se rompen las operaciones de update.
- `paymentAccountId` identifica a la cuenta usada para pagar. Puede ser `mp-leandro`, `mp-johana` o vacío. La columna se agrega al final de `Transacciones` en el primer registro asociado con una cuenta.

## Mercado Pago

En **Configuración → Mercado Pago**, un superadmin puede importar un CSV del reporte **Todas las transacciones** para **Leandro Mercado** o **Johana Zamudio**. La vista previa usa el neto en ARS y la fecha de aprobación en hora argentina. Hace falta seleccionar los movimientos antes de guardarlos. Los egresos con tarjeta, las transferencias identificables y las operaciones que requieren otra conciliación quedan fuera de la importación. Las devoluciones importables conservan el signo del neto. El importador marca posibles coincidencias por fecha, importe y tipo y bloquea reimportaciones con la misma identidad de Mercado Pago.

Para consultar reportes directamente, configurá estas variables o secretos en Cloudflare para las cuentas que quieras conectar:

| Cuenta | Secret del Worker | ID de usuario en Mercado Pago |
| --- | --- | --- |
| Leandro Mercado | `MERCADO_PAGO_LEANDRO_TOKEN` | `MERCADO_PAGO_LEANDRO_USER_ID` |
| Johana Zamudio | `MERCADO_PAGO_JOHANA_TOKEN` | `MERCADO_PAGO_JOHANA_USER_ID` |

Usá una credencial de producción autorizada para reportes de cada cuenta. El Worker verifica la identidad y el país antes de consultar la API. Podés omitir estas variables y usar CSV. La consulta directa lee reportes ya generados. Cada cuenta puede programar su generación en Mercado Pago.

Las rutas de importación requieren una sesión de superadmin. La vista previa recibe `{ accountId, source }`, con `source` de tipo `{ kind: "csv", csv }` o `{ kind: "report", fileName }`. Para confirmar, enviá el mismo origen con `selection: [{ id, category, confirmSimilar? }]`. Los movimientos confirmados aparecen en Inicio y Movimientos con su cuenta. También podés indicar la cuenta manualmente al elegir Mercado Pago como medio de pago.

### Revisar pagos y transferencias desde Cabeza

Las herramientas usan el mismo MCP autenticado por Bearer en `/mcp`.

Para escribir desde Cabeza, seleccioná la conexión **Finanzas Hogar** y habilitá sus herramientas de escritura si el espacio de trabajo pide configurarlas. Refrescá el catálogo de herramientas si la conexión fue agregada antes del último despliegue. La edición de movimientos y la clasificación se hacen mediante el MCP. Google Sheets es el almacenamiento interno de la app.

Para crear el complemento privado de ChatGPT, usá la URL `https://afinanzas-hogar-worker.guiaslocalesar.workers.dev/mcp/cabeza` con autenticación OAuth. La conexión requiere iniciar sesión como administrador de Finanzas Hogar y autorizar la lectura y escritura. El Worker guarda las autorizaciones OAuth en el binding `OAUTH_KV`. Los clientes existentes con Bearer siguen usando `/mcp`.

- `consultar_mercado_pago` consulta las dos cuentas o una `cuentaId` (`mp-leandro`, `mp-johana`). Lee hasta los tres reportes más recientes por cuenta al pedir la consulta. Se puede enviar `archivo` para un reporte específico o `csv` con el archivo oficial y su cuenta. Admite filtro `tipo` (`pago`, `transferencia`) y paginación.
- `guardar_movimientos_mercado_pago` recibe `cuentaId`, `origen` (misma estructura que `source`) y `seleccion` con los IDs elegidos por el usuario y sus categorías. Usa el mismo identificador de cada operación en reintentos. Una coincidencia por fecha e importe requiere `confirmSimilar` si el usuario la verificó como otro gasto.
- `consultar_transferencias_mercado_pago` lista las transferencias salientes elegidas, con filtro de cuenta y paginación. Se guardan en `TransferenciasMercadoPago` con cuenta, ID de origen, título, fecha, importe y fecha de registro. Los pagos elegidos van a `Transacciones`. Una transferencia guardada queda fuera de los totales de ingresos y gastos.

Activá la generación periódica de **Todas las transacciones** en cada cuenta para que Cabeza encuentre nuevos reportes sin subir archivos. La consulta depende de las operaciones aprobadas y de los tipos que Mercado Pago entregue para esa cuenta. El filtro excluye cobros entrantes, devoluciones y extracciones en efectivo. Los consumos con tarjeta siguen el circuito de Tarjetas. El MCP lee reportes y registra operaciones existentes.

### Bandeja diaria de Mercado Pago

El Worker descarga los reportes disponibles a las **6:00 de Argentina**, con una segunda consulta a las **7:00** para incorporar los que Mercado Pago publique más tarde. Examina hasta siete reportes recientes de las cuentas conectadas y agrega los pagos y transferencias salientes aprobados de los últimos siete días a `BandejaMercadoPago`, sin duplicar operaciones. Los pendientes permanecen en la bandeja hasta que se clasifican.

La bandeja conserva la descripción, la referencia y el canal de los reportes de transacciones cuando están disponibles. El Worker consulta los reportes de Retiros de cada cuenta y solicita el del día anterior si todavía falta. El cruce exige la misma cuenta, número de operación e importe. El reporte de Retiros puede aportar titular enmascarado, banco, últimos cuatro dígitos, motivo y enlace a Actividad. Retiros debe tener una configuración de columnas en Mercado Pago que incluya `withdraw_id` y `amount`. Una demora en estos reportes permite seguir revisando las operaciones que ya llegaron.

- `revisar_bandeja_mercado_pago` devuelve los pendientes de ambas cuentas por defecto, con datos del reporte y del comprobante. Admite cuenta, fechas, estado, paginación y `soloSinDetalle`.
- En **Configuración → Mercado Pago → Ver bandeja** se puede subir el CSV de **Resumen de cuenta** de Mercado Pago para la cuenta en pesos seleccionada. `POST /api/mercado-pago/import/account-statement` e `importar_resumen_cuenta_mercado_pago` usan el mismo importador. `GET /api/mercado-pago/inbox` muestra los pendientes. El resumen aporta la descripción por número de operación e importe y deja los pagos y transferencias nuevos pendientes de clasificación.
- `vincular_comprobantes_mercado_pago` completa el comercio o destinatario en lote. Usa `cuentaId`, `operacionId`, `monto` y `destinatario`, con `concepto` y `tipo` opcionales. Vincula solo coincidencias únicas de la bandeja. Los datos del comprobante se conservan como un evento separado de la clasificación.
- `clasificar_bandeja_mercado_pago` recibe los IDs de bandeja elegidos por el usuario, una clasificación (`hogar`, `aparte` o `descartar`) y, si corresponde, `concepto` y `categoria`. Los pagos de hogar se guardan como gastos. Una transferencia de hogar se guarda sin sumar a los gastos, salvo que el usuario indique explícitamente `registrarComo: "gasto"`, por ejemplo al haber pagado un sueldo. Aparte y descartar quedan registrados únicamente en la bandeja.
- `sincronizar_bandeja_mercado_pago` adelanta la lectura de reportes sin registrar gastos.

La bandeja conserva la referencia al reporte y a la operación original. La clasificación y su eventual fila en el registro financiero se guardan en la misma operación de Google Sheets. Las coincidencias con egresos manuales requieren confirmación de que son operaciones distintas.

[Reportes de Todas las transacciones de Mercado Pago](https://www.mercadopago.com.ar/developers/es/docs/reports/account-money/introduction)

## Como funciona la autenticacion Google

El Worker:

1. Construye un JWT manualmente.
2. Lo firma con `RS256` usando `crypto.subtle`.
3. Lo intercambia por un access token en `https://oauth2.googleapis.com/token`.
4. Usa ese token contra Google Sheets API v4.
5. Cachea el token en memoria del runtime cuando es posible.

## Notas de despliegue

- El primer despliegue puede requerir verificar que el nombre del Worker este libre.
- El tab `Transacciones` debe existir dentro del spreadsheet.
- Si el sheet ya tiene datos, la primera fila se interpreta como headers.
- Las hojas nuevas del modulo de tarjetas se crean sin tocar la estructura de `Transacciones`.

## Referencias usadas

- [Cloudflare Workers configuration](https://developers.cloudflare.com/workers/wrangler/configuration/)
- [Cloudflare assets binding](https://developers.cloudflare.com/workers/static-assets/binding/)
- [Cloudflare GitHub Actions deploy](https://developers.cloudflare.com/workers/ci-cd/external-cicd/github-actions/)
- [Hono on Cloudflare Workers](https://hono.dev/getting-started/cloudflare-workers)
