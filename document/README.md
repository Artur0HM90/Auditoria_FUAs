# Auditoría de FUAs

Script en Python que revisa el **Reporte - Registro de Atenciones** (archivo Excel) y detecta FUAs que podrían estar duplicadas u observadas. Muestra los resultados con colores en la terminal y genera un Excel, también con colores, listo para revisar.

## ¿Qué revisa?

### 1. Mismo ID Servicio, misma fecha y mismo paciente
Busca FUAs del **mismo paciente** con el **mismo ID Servicio** en la **misma fecha** y las separa en dos grupos:

| Color | Caso |
|-------|------|
| 🔴 Rojo | Las atenciones las registró el **mismo profesional** |
| 🟡 Amarillo | Las atenciones las registraron **diferentes profesionales** |

### 2. Combinación de ID Servicio 056 + 071
Busca pacientes que tengan el **ID 056** y el **ID 071** en la **misma fecha**:

| Color | Caso |
|-------|------|
| 🟣 Magenta / lila | El 056 y el 071 los registró el **mismo profesional** |
| 🔵 Cian / celeste | El 056 y el 071 los registraron **diferentes profesionales** |

> Cuando una FUA no tiene profesional registrado en el reporte, aparece como **"SIN PROFESIONAL"**.

## Instalación

Para que el script funcione sin problemas necesitas **Python 3.8 o superior** y dos librerías: **pandas** y **openpyxl**.

### Paso 1: Instalar Python

**macOS**
1. Abre la **Terminal**.
2. Revisa si ya tienes Python:
   ```bash
   python3 --version
   ```
3. Si aparece `Python 3.8` o un número mayor, ya lo tienes y puedes pasar al Paso 2.
4. Si no lo tienes, descárgalo de https://www.python.org/downloads/ e instálalo. Si macOS te pide instalar las "herramientas de desarrollo de línea de comandos", acepta.

**Windows**
1. Descarga Python desde https://www.python.org/downloads/
2. Al instalarlo, **marca la casilla "Add Python to PATH"** antes de presionar *Install Now*. Si no la marcas, la terminal no va a reconocer Python.
3. Abre **Símbolo del sistema** (cmd) o **PowerShell** y verifica la instalación:
   ```bash
   python --version
   ```

> En Windows los comandos usan `python` y `pip`. En macOS y Linux usan `python3` y `pip3`.

### Paso 2: Instalar las librerías

Abre la terminal **dentro de la carpeta del script** y ejecuta:

**macOS / Linux**
```bash
pip3 install -r document/requirements.txt
```

**Windows**
```bash
pip install -r document/requirements.txt
```

También puedes instalarlas una por una:
```bash
pip3 install pandas openpyxl
```

| Librería | Para qué sirve |
|----------|----------------|
| `pandas` | Leer el Excel del reporte y buscar las coincidencias |
| `openpyxl` | Crear el Excel `AUDITORIA FUAS.xlsx` con colores |

### Paso 3: Verificar que todo esté instalado

```bash
python3 -c "import pandas, openpyxl; print('Todo instalado correctamente')"
```

Si aparece **"Todo instalado correctamente"**, ya puedes usar el script.

### Problemas comunes

| Error | Solución |
|-------|----------|
| `ModuleNotFoundError: No module named 'pandas'` (o `'openpyxl'`) | Faltan librerías. Repite el **Paso 2**. |
| `command not found: python3` o `"python" no se reconoce...` | Python no está instalado o no está en el PATH. Repite el **Paso 1**. En Windows, reinstálalo marcando **"Add Python to PATH"**. |
| `command not found: pip3` | Usa `python3 -m pip install -r document/requirements.txt` (en Windows: `python -m pip install -r document/requirements.txt`). |
| `Permission denied` al instalar | Agrega `--user` al final: `pip3 install --user -r document/requirements.txt` |
| `externally-managed-environment` (Linux / Homebrew) | Crea un entorno virtual: `python3 -m venv venv`, luego `source venv/bin/activate` y después `pip install -r document/requirements.txt` |
| `can't find '__main__' module in '...Auditoria_FUAs'` | Le pasaste a Python una **carpeta** en vez del archivo. Escribe el nombre completo con `.py`: `python Auditoria_FUAs.py`. Si `Auditoria_FUAs` es una carpeta (por ejemplo, porque descomprimiste el proyecto ahí), entra primero con `cd Auditoria_FUAs` y vuelve a ejecutar el script. |
| `FileNotFoundError: No such file or directory` | El Excel no está en la carpeta del script o el nombre está mal escrito. Usa **TAB** para autocompletarlo. |
| `PermissionError` al guardar `AUDITORIA FUAS.xlsx` | El Excel de resultados está abierto. Ciérralo y vuelve a ejecutar el script. |
| Los colores salen como `[1;31m` | La terminal no soporta colores. En Windows usa **Windows Terminal** o **PowerShell**. |

> **Nota:** el autocompletado con **TAB** solo funciona en macOS y Linux. En Windows tienes que escribir el nombre completo del archivo.

## Uso

1. Pon el Excel del reporte en la misma carpeta que el script.
2. Ejecuta:

```bash
python3 Auditoria_FUAs.py
```

3. Escribe el nombre del archivo cuando el script lo pida. Puedes usar la tecla **TAB** para autocompletarlo.

```
Ingresa el nombre del archivo de Excel: RAtenciones_10-12-2026_19-37-10.xlsx
```

## Resultados

### En la terminal
- Cada caso encontrado, agrupado por fecha y paciente, con el número de FUA, el profesional y el puesto de salud.
- Un resumen con el total de casos de cada tipo.
- El conteo de filas duplicadas por puesto y por profesional.

### En el Excel `AUDITORIA FUAS.xlsx`

| Hoja | Contenido |
|------|-----------|
| **Todos** | Todos los ID Servicio repetidos (rojo y amarillo) |
| **Mismo profesional** | Solo los repetidos por el mismo profesional |
| **Diferente profesional** | Solo los repetidos por diferentes profesionales |
| **056+071 Mismo prof** | Combinación 056 + 071 hecha por el mismo profesional |
| **056+071 Diferente prof** | Combinación 056 + 071 hecha por diferentes profesionales |

Columnas: `Tipo_Duplicado`, `FUA`, `Fecha`, `Beneficiario`, `ID_Servicio`, `Profesional`, `Puesto`.

## Formato esperado del reporte

El script busca automáticamente la fila de encabezados, que es la que empieza con **"FUA"**, y lee estas columnas:

| Columna | Dato |
|---------|------|
| A | FUA |
| C | Fecha |
| D | Beneficiario |
| H | EESS (Puesto de salud) |
| I | ID Servicio |
| K | Profesional |

Si el formato del reporte cambia, hay que ajustar estas posiciones en el script.

## Licencia

Este proyecto está bajo la licencia **Creative Commons Atribución-NoComercial-CompartirIgual 4.0 Internacional (CC BY-NC-SA 4.0)**.

Esto significa que:

- ✅ **Puedes usarlo gratis**, copiarlo y compartirlo.
- ✅ **Puedes modificarlo** y adaptarlo a tus necesidades.
- 📝 **Debes dar crédito** al autor original e indicar si hiciste cambios.
- 🚫 **No puedes usarlo con fines comerciales**, es decir, no puedes venderlo ni cobrar por él.
- 🔁 **Si lo modificas, debes compartir tu versión con la misma licencia**, para que también sea libre y no comercial.

El texto legal completo está en el archivo [LICENSE](LICENSE) y en https://creativecommons.org/licenses/by-nc-sa/4.0/deed.es

© 2026 HURTADO MENDEZ Arturo
# Auditoria_FUAs
