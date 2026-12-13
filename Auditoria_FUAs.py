# Auditoria_FUAs.py - Auditoría de FUAs duplicadas y combinación 056 + 071
# © 2026 HURTADO MENDEZ Arturo
# Licencia: CC BY-NC-SA 4.0 - https://creativecommons.org/licenses/by-nc-sa/4.0/
# Ver README.md y LICENSE para más detalles.

import warnings
import pandas as pd
import glob

warnings.filterwarnings("ignore", category=UserWarning)

import os
import sys

# Activar colores ANSI en la terminal de Windows
if os.name == "nt":
    os.system("")


# ---- AUTOCOMPLETADO DE NOMBRES DE ARCHIVO CON TAB ----
def opciones_archivo(texto):
    """Archivos y carpetas que empiezan con el texto escrito (carpetas con / al final)."""
    opciones = sorted(glob.glob(glob.escape(texto) + "*"))
    return [o + os.sep if os.path.isdir(o) else o for o in opciones]


def prefijo_comun(opciones):
    prefijo = os.path.commonprefix(opciones)
    if os.name == "nt":
        # En Windows los nombres no distinguen mayúsculas: comparar sin ellas
        bajos = os.path.commonprefix([o.lower() for o in opciones])
        prefijo = opciones[0][:len(bajos)]
    return prefijo


def input_windows(mensaje):
    """input() con autocompletado por TAB para la consola de Windows (usa msvcrt)."""
    import msvcrt

    sys.stdout.write(mensaje)
    sys.stdout.flush()
    texto = ""
    ultimo_tab = False
    while True:
        tecla = msvcrt.getwch()
        if tecla in ("\r", "\n"):
            sys.stdout.write("\n")
            return texto
        if tecla == "\x03":  # Ctrl+C
            raise KeyboardInterrupt
        if tecla in ("\x00", "\xe0"):  # flechas / teclas especiales: ignorar
            msvcrt.getwch()
            continue
        if tecla == "\b":
            if texto:
                texto = texto[:-1]
                sys.stdout.write("\b \b")
        elif tecla == "\t":
            opciones = opciones_archivo(texto)
            if len(opciones) == 1:
                agregado = opciones[0]
            elif opciones:
                agregado = prefijo_comun(opciones)
                if ultimo_tab or len(agregado) <= len(texto):
                    # Segundo TAB: mostrar las opciones posibles
                    sys.stdout.write("\n" + "    ".join(opciones) + "\n" + mensaje + texto)
            else:
                agregado = texto
            if len(agregado) > len(texto):
                # Reescribir la línea con el nombre completado
                sys.stdout.write("\b \b" * len(texto) + agregado)
                texto = agregado
            ultimo_tab = True
            sys.stdout.flush()
            continue
        elif tecla.isprintable():
            texto += tecla
            sys.stdout.write(tecla)
        ultimo_tab = False
        sys.stdout.flush()


def pedir_archivo(mensaje):
    if os.name == "nt" and sys.stdin.isatty():
        return input_windows(mensaje)
    try:
        import readline

        def completar(texto, estado):
            opciones = opciones_archivo(texto)
            return opciones[estado] if estado < len(opciones) else None

        readline.set_completer_delims("")  # permitir nombres con espacios
        readline.set_completer(completar)
        if "libedit" in (readline.__doc__ or ""):
            readline.parse_and_bind("bind ^I rl_complete")  # Python de Apple (libedit)
        else:
            readline.parse_and_bind("tab: complete")
    except ImportError:
        pass
    return input(mensaje)
# ------------------------------------------------------

# Pedir nombre del archivo
archivo = pedir_archivo("Ingresa el nombre del archivo de Excel: ").strip().strip('"')

# Leer Excel sin encabezado y ubicar la fila donde empieza la tabla ("FUA")
crudo = pd.read_excel(archivo, header=None, dtype=str)
fila_encabezado = crudo.index[crudo.iloc[:, 0].astype(str).str.strip() == "FUA"][0]
df = crudo.iloc[fila_encabezado + 1:].reset_index(drop=True)
df = df[df.iloc[:, 0].notna()]

# Seleccionar columnas:
# A = FUA, C = Fecha, D = Beneficiario, H = EESS, I = ID Servicio, K = Profesional
df_sel = df.iloc[:, [0, 2, 3, 7, 8, 10]].copy()
df_sel.columns = [
    "FUA",
    "Fecha",
    "Beneficiario",
    "Puesto",
    "ID_Servicio",
    "Profesional",
]
df_sel["Profesional"] = df_sel["Profesional"].fillna("SIN PROFESIONAL")
for col in df_sel.columns:
    df_sel[col] = df_sel[col].fillna("").astype(str).str.strip()
# Normalizar espacios dobles en el nombre del profesional
df_sel["Profesional"] = df_sel["Profesional"].str.replace(r"\s+", " ", regex=True)

clave = ["Fecha", "Beneficiario", "ID_Servicio"]

# Todas las filas donde el mismo ID Servicio se repite en la misma fecha y paciente
repetidos = df_sel[df_sel.duplicated(subset=clave, keep=False)].copy()

# Cuántos profesionales distintos hay en cada grupo repetido
n_prof = repetidos.groupby(clave)["Profesional"].transform("nunique")
mismo_prof = repetidos.duplicated(subset=clave + ["Profesional"], keep=False)

def clasificar(i):
    if mismo_prof[i] and n_prof[i] == 1:
        return "MISMO PROFESIONAL"
    if mismo_prof[i]:
        return "MISMO PROFESIONAL (y también otro profesional)"
    return "DIFERENTE PROFESIONAL"

repetidos["Tipo_Duplicado"] = [clasificar(i) for i in repetidos.index]

repetidos = repetidos.sort_values(by=["Fecha", "Beneficiario", "ID_Servicio", "Profesional"])
repetidos = repetidos[["Tipo_Duplicado", "FUA", "Fecha", "Beneficiario",
                       "ID_Servicio", "Profesional", "Puesto"]]

grupo_mismo = repetidos[n_prof.loc[repetidos.index] == 1]
grupo_diferente = repetidos[n_prof.loc[repetidos.index] > 1]

# ---- COMBINACIÓN 056 + 071 (mismo paciente, misma fecha) ----
clave_combo = ["Fecha", "Beneficiario"]
combo = df_sel[df_sel["ID_Servicio"].str.zfill(3).isin(["056", "071"])].copy()
combo["ID_Servicio"] = combo["ID_Servicio"].str.zfill(3)

def tipo_combo(g):
    prof_056 = set(g.loc[g["ID_Servicio"] == "056", "Profesional"])
    prof_071 = set(g.loc[g["ID_Servicio"] == "071", "Profesional"])
    if not prof_056 or not prof_071:
        return None  # no tiene las dos
    if prof_056 & prof_071:
        return "056+071 MISMO PROFESIONAL"
    return "056+071 DIFERENTE PROFESIONAL"

tipos = combo.groupby(clave_combo)[["ID_Servicio", "Profesional"]].apply(tipo_combo)
tipos = tipos.dropna().rename("Tipo_Duplicado").reset_index()
combo = combo.merge(tipos, on=clave_combo)
combo = combo.sort_values(by=["Fecha", "Beneficiario", "ID_Servicio", "Profesional"])
combo = combo[["Tipo_Duplicado", "FUA", "Fecha", "Beneficiario",
               "ID_Servicio", "Profesional", "Puesto"]]

combo_mismo = combo[combo["Tipo_Duplicado"] == "056+071 MISMO PROFESIONAL"]
combo_diferente = combo[combo["Tipo_Duplicado"] == "056+071 DIFERENTE PROFESIONAL"]

# ---- COLORES PARA LA TERMINAL ----
ROJO = "\033[1;31m"
AMARILLO = "\033[1;33m"
VERDE = "\033[1;32m"
MAGENTA = "\033[1;35m"
CIAN = "\033[1;36m"
RESET = "\033[0m"

# ---- MOSTRAR EN TERMINAL ----
def mostrar(titulo, datos, color):
    print("\n" + color + "=" * 90)
    print(titulo)
    print("=" * 90 + RESET)
    if datos.empty:
        print(VERDE + "  Sin coincidencias." + RESET)
        return
    for (fecha, benef, id_serv), g in datos.groupby(clave, sort=False):
        print(f"\n{color}Fecha: {fecha} | Paciente: {benef} | ID Servicio: {id_serv}{RESET}")
        for _, fila in g.iterrows():
            print(f"{color}   FUA {fila['FUA']}  ->  {fila['Profesional']}  ({fila['Puesto']}){RESET}")

def mostrar_combo(titulo, datos, color):
    print("\n" + color + "=" * 90)
    print(titulo)
    print("=" * 90 + RESET)
    if datos.empty:
        print(VERDE + "  Sin coincidencias." + RESET)
        return
    for (fecha, benef), g in datos.groupby(clave_combo, sort=False):
        print(f"\n{color}Fecha: {fecha} | Paciente: {benef}{RESET}")
        for _, fila in g.iterrows():
            print(f"{color}   ID {fila['ID_Servicio']}  FUA {fila['FUA']}  ->  "
                  f"{fila['Profesional']}  ({fila['Puesto']}){RESET}")

mostrar("MISMO ID SERVICIO, MISMA FECHA, MISMO PROFESIONAL", grupo_mismo, ROJO)
mostrar("MISMO ID SERVICIO, MISMA FECHA, DIFERENTES PROFESIONALES", grupo_diferente, AMARILLO)
mostrar_combo("ID 056 + 071, MISMO PACIENTE, MISMA FECHA, MISMO PROFESIONAL", combo_mismo, MAGENTA)
mostrar_combo("ID 056 + 071, MISMO PACIENTE, MISMA FECHA, DIFERENTES PROFESIONALES", combo_diferente, CIAN)

print("\n" + "=" * 90)
print(f"{ROJO}Grupos con mismo profesional:       {grupo_mismo.groupby(clave).ngroups}{RESET}")
print(f"{AMARILLO}Grupos con diferentes profesionales: {grupo_diferente.groupby(clave).ngroups}{RESET}")
print(f"{MAGENTA}056+071 con mismo profesional:       {combo_mismo.groupby(clave_combo).ngroups}{RESET}")
print(f"{CIAN}056+071 con diferentes profesionales: {combo_diferente.groupby(clave_combo).ngroups}{RESET}")

print("\nCantidad de filas duplicadas por puesto:\n")
for puesto, cantidad in repetidos["Puesto"].value_counts().items():
    print(f"{puesto}: {cantidad}")

print("\nCantidad de filas duplicadas por profesional:\n")
for prof, cantidad in repetidos["Profesional"].value_counts().items():
    print(f"{prof}: {cantidad}")

# ---- GUARDAR EXCEL ----
from openpyxl.styles import PatternFill, Font

RELLENO_ROJO = PatternFill("solid", fgColor="F8CBAD")      # mismo profesional
RELLENO_AMARILLO = PatternFill("solid", fgColor="FFE699")  # diferente profesional
RELLENO_ENCABEZADO = PatternFill("solid", fgColor="1F4E78")
FUENTE_ENCABEZADO = Font(bold=True, color="FFFFFF")
RELLENO_MAGENTA = PatternFill("solid", fgColor="E4C1F9")   # 056+071 mismo profesional
RELLENO_CIAN = PatternFill("solid", fgColor="B4E5F2")      # 056+071 diferente profesional
RELLENOS = {
    "DIFERENTE PROFESIONAL": RELLENO_AMARILLO,
    "056+071 MISMO PROFESIONAL": RELLENO_MAGENTA,
    "056+071 DIFERENTE PROFESIONAL": RELLENO_CIAN,
}

def dar_formato(hoja):
    # Encabezado azul con letras blancas
    for celda in hoja[1]:
        celda.fill = RELLENO_ENCABEZADO
        celda.font = FUENTE_ENCABEZADO
    # Cada fila según su tipo (columna A = Tipo_Duplicado)
    for fila in hoja.iter_rows(min_row=2):
        tipo = str(fila[0].value)
        relleno = RELLENOS.get(tipo, RELLENO_ROJO)
        for celda in fila:
            celda.fill = relleno
    # Ancho de columnas automático
    for columna in hoja.columns:
        ancho = max(len(str(c.value)) if c.value is not None else 0 for c in columna)
        hoja.column_dimensions[columna[0].column_letter].width = ancho + 2
    hoja.freeze_panes = "A2"

with pd.ExcelWriter("AUDITORIA FUAS.xlsx", engine="openpyxl") as writer:
    repetidos.to_excel(writer, sheet_name="Todos", index=False)
    grupo_mismo.to_excel(writer, sheet_name="Mismo profesional", index=False)
    grupo_diferente.to_excel(writer, sheet_name="Diferente profesional", index=False)
    combo_mismo.to_excel(writer, sheet_name="056+071 Mismo prof", index=False)
    combo_diferente.to_excel(writer, sheet_name="056+071 Diferente prof", index=False)
    writer.book["056+071 Mismo prof"].sheet_properties.tabColor = "7030A0"
    writer.book["056+071 Diferente prof"].sheet_properties.tabColor = "00B0F0"
    for hoja in writer.book.worksheets:
        dar_formato(hoja)
    writer.book["Mismo profesional"].sheet_properties.tabColor = "C00000"
    writer.book["Diferente profesional"].sheet_properties.tabColor = "FFC000"

print("\nAUDITORIA FUAS.xlsx creado correctamente.")
