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
- `registro.py`: registro de firmantes por N° de devengado.
- `usuarios.py`: crear usuarios desde la terminal (para el primer administrador).
- `importar_local.py`: pasa a la base los datos guardados por la v2.3.

## Probar en la compu

```powershell
cd gatekeeper
.venv\Scripts\python usuarios.py crear juan --admin --nombre "Juan"
.venv\Scripts\python app.py
```

Abrir http://127.0.0.1:5000. Sin `DATABASE_URL` usa una base local (`gatekeeper_local.db`).

## Base de datos en Supabase

1. En Supabase: **Connect** → **Session pooler** → copiar la cadena `postgresql://...` (reemplazar `[YOUR-PASSWORD]` por la contraseña de la base). Usar *Session pooler* y no *Direct connection*: Render gratis no se conecta por IPv6.
2. Las tablas se crean solas la primera vez que arranca la aplicación.
3. Para crear el primer administrador y pasar los datos de la v2.3, desde la compu:

```powershell
$env:DATABASE_URL = "postgresql://...(la cadena de Supabase)..."
.venv\Scripts\python usuarios.py crear juan --admin --nombre "Juan"
.venv\Scripts\python importar_local.py "G:\Mi unidad\...\v2.3_suaf" --usuario juan
```

## Render

Ver `render.yaml`. Variables de entorno: `DATABASE_URL` (la de Supabase) y `SECRET_KEY` (cualquier texto largo al azar; Render la puede generar). En el plan gratis el servicio se duerme a los 15 minutos sin uso: el primer ingreso del día tarda alrededor de un minuto.
