# Proyecto RPA - Procesamiento de clientes

Este proyecto contiene un script Python para procesar un archivo `clientes.xlsx`, filtrar clientes activos, calcular totales, generar una tabla HTML y enviar un correo con el reporte.

## Requisitos

- Python 3.13.7

## Configuración

1. Copia `.env.example` a `.env` y completa las variables.
2. Coloca el archivo `clientes.xlsx` en la ruta indicada en `.env` o pásalo como argumento.
3. crea el entorno virtual

```bash
   python -m venv venv
```

4. activa el entorno virtual

```bash
   .\venv\Scripts\Activate.ps1
```

5. Instalar dependencias: `pip install -r requirements.txt`

## Ejecución

- Ejecutar desde la línea de comando:

```
python main.py
```

- Opcionalmente puedes pasar rutas por argumento:

```
python main.py C:\ruta\clientes.xlsx C:\ruta\log.txt
```

## Integración con Rocketbot

- Usar una acción que verifique existencia del archivo (variable `excel_path`).
- Ejecutar comando: `python C:\stiven\pruebaRPA\main.py "{{excel_path}}" "{{log_path}}"`
- Evaluar el código de salida y leer `log.txt` para detalles.

## Archivos generados

- `log.txt` (append) con inicio/fin, cantidad procesada y errores.
