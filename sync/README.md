# Sincronización de inventarios

`sync.py` descarga el Control de Ventas de cada proyecto (Excel en Dropbox), valida la pestaña oficial y publica el inventario cifrado en `datos/<proyecto>.enc.json`. Lo ejecuta GitHub Actions (`.github/workflows/sincronizar.yml`) cada 15 minutos en horario laboral de Guatemala.

- `proyectos.json`: configuración pública por proyecto (pestaña oficial, columnas, parámetros del Tablero de Control, número de unidades).
- Secreto `SYNC_SECRETOS` (Settings → Secrets and variables → Actions): JSON con la contraseña del cotizador y el enlace de Dropbox de cada proyecto. Nunca debe escribirse en el repositorio.

## Cambios frecuentes
- Pestaña nueva del mes: cambiar `PESTANA` del proyecto en `proyectos.json`.
- Unidades agregadas o quitadas: actualizar `UNIDADES_ESPERADAS`.
- Cambio de un parámetro del Tablero de Control: actualizar `P` y `TABLERO`.
- Cambio de contraseña: actualizar la `clave` en el secreto `SYNC_SECRETOS`.

Si un proyecto no pasa las validaciones, no se publica nada de ese proyecto, el cotizador conserva el último inventario válido y la corrida queda marcada como fallida (GitHub avisa por correo al dueño de la cuenta).
