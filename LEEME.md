# Gatekeeper v3.0 — Auditoría Pre-Visado de DUEE (multiusuario)

Versión plataforma del Gatekeeper v2.3. La lógica de auditoría (`extractor.py`, `validador.py`) es la misma; lo que cambió es dónde se guardan los datos:

| Antes (v2.3, en cada compu) | Ahora (v3.0, compartido) |
|---|---|
| `registro_firmantes.json` en la carpeta de cada uno | tabla `firmantes` en la base: suma lo que audita todo el equipo |
| CSV de SUAF guardado en disco | tabla `suaf_filas`: lo carga una persona y lo ven todos |
| Historial en memoria (se perdía al cerrar) | tabla `auditorias`: permanente, con el Excel para volver a bajar |
| Resultados por 1 hora | el Excel de cualquier auditoría se regenera cuando sea |
| Sin usuarios | login; queda registrado quién auditó y quién cargó cada SUAF |

## Archivos

- `app.py`: la aplicación web (rutas, Excel, consumo de 30 días).
- `db.py`: conexión a la base y definición de tablas.
- `auth.py`: login, cambio de contraseña y pantalla `/usuarios` (solo administradores).
- `suaf.py`: lectura del Reporte de Devengado y búsqueda de facturas.
- `notas_pedido.py`: tabla `notas_de_pedido`, seguimiento de cambios de estado, cálculo de días hábiles, API para bot local y alertas por mail (SMTP).
- `registro.py`: registro de firmantes por N° de devengado.
- `usuarios.py`: crear usuarios desde la terminal (para el primer administrador).
- `importar_local.py`: pasa a la base los datos guardados por la v2.3.

## Probar en la compu

```powershell
cd gatekeeper
.venv\Scripts\python usuarios.py crear juan --admin --nombre "Juan"
.venv\Scripts\python app.py
```

Abrir http://127.0.0.1:5000. Sin `DATABASE_URL` usa `gatekeeper_local.db` y un archivo separado `gatekeeper_local_padron.db`.

## Base de datos en Supabase

1. Configurá dos bases PostgreSQL distintas: una para Gatekeeper y otra para el padrón. Copiá la conexión de cada una desde Supabase **Connect** → **Session pooler**. Render requiere *Session pooler* y no *Direct connection*.
2. Definí `DATABASE_URL` con la primera conexión y `PADRON_DATABASE_URL` con la segunda. La aplicación requiere esta segunda URL para producción y verifica que no sea la misma base.
3. Las tablas de cada base se crean solas al iniciar. Si existe la tabla anterior `solicitantes_notas` en la base principal, se copia al padrón aparte y se elimina de la principal.
4. Para crear el primer administrador y pasar los datos de la v2.3, desde la compu:

```powershell
$env:DATABASE_URL = "postgresql://...(la cadena de Supabase)..."
$env:PADRON_DATABASE_URL = "postgresql://...(la cadena de la otra base)..."
.venv\Scripts\python usuarios.py crear juan --admin --nombre "Juan"
.venv\Scripts\python importar_local.py "G:\Mi unidad\...\v2.3_suaf" --usuario juan
```

## Render

Ver `render.yaml`. Variables de entorno: `DATABASE_URL` (base principal), `PADRON_DATABASE_URL` (base aparte para el padrón) y `SECRET_KEY` (cualquier texto largo al azar; Render la puede generar). En el plan gratis el servicio se duerme a los 15 minutos sin uso: el primer ingreso del día tarda alrededor de un minuto.

## Notas de pedido (Bot local y alertas por mail)

- El padrón de contactos (`solicitantes_notas`) vive en la base indicada por `PADRON_DATABASE_URL`; en la base principal de notas solo se guarda `solicitante_cuit` para relacionarlos. El bot debe enviar ese campo al sincronizar (`POST /api/notas-pedido/sync`).
- El padrón de solicitantes se administra por API (solo administradores): `GET /api/notas-pedido/solicitantes` lista contactos y `POST /api/notas-pedido/solicitantes` crea o actualiza por CUIT. El POST acepta un contacto o `{ "solicitantes": [...] }`, con los campos `cuit`, `dni`, `nombre`, `apellido` y `mail`. Las tablas y la columna nueva se crean/migran al iniciar la aplicación.
- En Render (variables de entorno opcionales):
  - `BOT_API_KEY`: clave secreta que tu bot local envía en el header `X-Bot-Token` (o `Authorization: Bearer ...`) para usar las rutas `/api/notas-pedido/*` sin login de navegador.
  - `SMTP_HOST`, `SMTP_PORT` (`587`), `SMTP_USER`, `SMTP_PASS` (contraseña de aplicación) y opcionalmente `SMTP_FROM` para enviar alertas por correo.
- Los destinatarios de alertas los configura un administrador desde el módulo **Notas de pedido → Alertas por mail**.
- Reglas de alerta (en **días hábiles**, lunes a viernes):
  - Estado **A autorizar** con más de **1 día hábil** → alerta por mail.
  - Estado **Autorizado** con más de **2 días hábiles** → alerta por mail para **anular**.
