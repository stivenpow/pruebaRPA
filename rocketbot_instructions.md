# Instrucciones para integrar con Rocketbot

Variables que Rocketbot debe exponer (recomiendo mantener credenciales como secretos):
- `excel_path` -> Ruta al `clientes.xlsx` (ej: `C:\stiven\pruebaRPA\clientes.xlsx`)
- `log_path` -> Ruta al `log.txt` (ej: `C:\stiven\pruebaRPA\log.txt`)
- `smtp_host`, `smtp_port`, `smtp_user`, `smtp_password`, `email_from`, `email_to`, `subject_template`

Flujo sugerido en Rocketbot:
1. Verificar que `excel_path` existe (If / Exists).
2. Ejecutar script Python:
   - Comando: `python C:\stiven\pruebaRPA\main.py "{{excel_path}}" "{{log_path}}"`
3. Esperar código de salida; si es distinto de 0, leer `log_path` y notificar error.
4. (Opcional) Archivar `log.txt` o adjuntar a ticket.

Notas:
- Mantener `.env` fuera del repositorio; usar variables secretas de Rocketbot.
- El script escribe en `log.txt` por append; rotar/archivar logs según política.
