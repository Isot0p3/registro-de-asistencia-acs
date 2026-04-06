# -*- coding: utf-8 -*-
"""
Registro de Asistencia - ACS UNAM
==================================
Estructura de carpetas generada:
  RegistroAsistenciasACS/
  ├── Asistentes/   DDMMYY-RACS-Asistentes.csv
  ├── Faltistas/    DDMMYY-RACS-Faltistas.csv
  └── Reportes/     DDMMYY-RACS-Asistencia.png
                    reporte_historico.csv
                    reporte_historico.png
"""


import re
import time
import functools
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import seaborn as sns
from pathlib import Path
from datetime import datetime
from unidecode import unidecode
from rapidfuzz import process, fuzz


# ─────────────────────────────────────────
#  CONFIGURACIÓN
# ─────────────────────────────────────────

RUTA_EXCEL       = "C:\\Users\\gibra\\venvs\\RegistroAsistenciasACS\\dataRaw\\Asistencia3.xlsx"
CARPETA_RAIZ     = Path("ContenidoAsistenciaACS")
CARPETA_ASIST    = CARPETA_RAIZ / "Asistentes"
CARPETA_FALT     = CARPETA_RAIZ / "Faltistas"
CARPETA_REPORTES = CARPETA_RAIZ / "Reportes"

PADRON = [
    'Aguilar Mendoza Fernanda',
    'Becerra Ortiz Ricardo',
    'Camacho Reyes Daniela',
    'Cruz Navarro Emilio',
    'Delgado Soto Mariana',
    'Espinoza Vargas Tomás',
    'Fuentes Herrera Alejandra',
    'García Lozano Iván',
    'Gutiérrez Peña Natalia',
    'Herrera Castillo Rodrigo',
    'Ibarra Flores Camila',
    'Jiménez Núñez Pablo',
    'León Morales Valeria',
    'López Ramírez Carlos',
    'Medina Torres Sofía',
    'Mejía Ávila Bruno',
    'Mendoza Quiroz Lucía',
    'Moreno Vega Diego',
    'Núñez Salazar Andrea',
    'Ochoa Paredes Sebastián',
    'Ortega Rivas Paola',
    'Pérez Guzmán Alejandro',
    'Ríos Carrasco Elena',
    'Romero Fuentes Óscar',
    'Ruiz Castañeda Ximena',
    'Sánchez Téllez Miguel',
    'Torres Villanueva Gabriela',
    'Vega Montes Adrián'
]

UMBRAL_PREMIO   = 0.85
UMBRAL_DEPURAR  = 0.50
UMBRAL_FUZZY    = 88   # similitud mínima (0-100) para aceptar coincidencia


# ─────────────────────────────────────────
#  DECORADOR
# ─────────────────────────────────────────

def medir_tiempo(func):
    """Decorador que mide e imprime el tiempo de ejecución de una función."""
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        inicio    = time.perf_counter()
        resultado = func(*args, **kwargs)
        fin       = time.perf_counter()
        elapsed   = fin - inicio
        if elapsed < 60:
            tiempo_str = f"{elapsed:.2f} s"
        else:
            m, s = divmod(elapsed, 60)
            tiempo_str = f"{int(m)} min {s:.2f} s"
        sep = "─" * 50
        print(f"\n{sep}")
        print(f"  ⏱  {func.__name__} completado en {tiempo_str}")
        print(f"{sep}\n")
        return resultado
    return wrapper


# ─────────────────────────────────────────
#  NORMALIZACIÓN
# ─────────────────────────────────────────

def normalizar(nombre: str) -> str:
    """
    Normalización robusta:
      1. Strip y lowercase
      2. Elimina acentos y diacríticos (unidecode)
      3. Colapsa espacios múltiples
      4. Elimina caracteres no alfabéticos excepto espacios
    """
    s = nombre.strip().lower()
    s = unidecode(s)                          # café → cafe, ñ → n
    s = re.sub(r"[^a-z\s]", "", s)           # quita puntuación
    s = re.sub(r"\s+", " ", s).strip()
    return s


def buscar_en_padron(nombre_form: str, padron_norm: list, umbral: int = UMBRAL_FUZZY) -> str | None:
    """
    Busca el nombre normalizado del form dentro del padrón normalizado.
    Usa token_sort_ratio para tolerar orden de palabras distinto
    (ej. 'Juan García' vs 'García Juan').
    Retorna el nombre normalizado del padrón si supera el umbral, o None.
    """
    if not padron_norm:
        return None
    resultado = process.extractOne(
        nombre_form,
        padron_norm,
        scorer=fuzz.token_sort_ratio
    )
    if resultado and resultado[1] >= umbral:
        return resultado[0]
    return None


# ─────────────────────────────────────────
#  FUNCIONES — SESIÓN
# ─────────────────────────────────────────

def cargar_datos(ruta: str) -> pd.DataFrame:
    try:
        return pd.read_excel(ruta)
    except FileNotFoundError:
        raise FileNotFoundError(f"Archivo no encontrado: {ruta}")
    except Exception as e:
        raise RuntimeError(f"Error al leer el archivo: {e}")


def limpiar_datos(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.sort_index(inplace=True)
    df.drop_duplicates(inplace=True)
    df.dropna(inplace=True)

    cols = {
        "Marca temporal": "Timestamp",
        "Ingresa tu nombre completo": "NombreCompleto",
    }
    df.rename(columns={k: v for k, v in cols.items() if k in df.columns}, inplace=True)

    if "Timestamp" in df.columns:
        df.drop(columns=["Timestamp"], inplace=True)

    # Guardar versión normalizada para cruces; conservar original para mostrar
    df["NombreCompleto"] = df["NombreCompleto"].str.strip()
    df["_norm"] = df["NombreCompleto"].apply(normalizar)
    return df


def identificar_faltistas(df_asistentes: pd.DataFrame, padron: list) -> tuple:
    """
    Cruza asistentes contra el padrón usando matching difuso.
    Retorna (df_asistentes_canónico, df_faltistas, df_advertencias).

    - df_asistentes_canónico: asistentes con nombre canonizado del padrón
    - df_faltistas: miembros del padrón sin match
    - df_advertencias: filas del form que no matchearon con nadie del padrón
    """
    if not padron:
        print("⚠  Padrón vacío.")
        faltistas_df = pd.DataFrame(columns=["NombreCompleto"])
        advertencias_df = pd.DataFrame(columns=["NombreCompleto", "NombreForm"])
        return df_asistentes[["NombreCompleto"]].copy(), faltistas_df, advertencias_df

    padron_norm   = [normalizar(n) for n in padron]
    padron_canon  = {normalizar(n): n.strip().title() for n in padron}  # norm → display

    matcheados    = set()   # normas del padrón ya matcheadas
    advertencias  = []      # nombres del form que no matchearon
    nombres_canon = []      # nombre canónico para cada fila del form

    for _, row in df_asistentes.iterrows():
        match = buscar_en_padron(row["_norm"], padron_norm)
        if match:
            matcheados.add(match)
            nombres_canon.append(padron_canon[match])
        else:
            advertencias.append(row["NombreCompleto"])
            nombres_canon.append(row["NombreCompleto"].title())   # conservar tal cual

    df_out = df_asistentes.copy()
    df_out["NombreCompleto"] = nombres_canon
    df_out = df_out[["NombreCompleto"]]

    faltistas = [padron_canon[n] for n in padron_norm if n not in matcheados]
    df_faltistas     = pd.DataFrame({"NombreCompleto": faltistas})
    df_advertencias  = pd.DataFrame({"NombreForm": advertencias}) if advertencias else pd.DataFrame()

    return df_out, df_faltistas, df_advertencias


def calcular_metricas(df_asistentes: pd.DataFrame, df_faltistas: pd.DataFrame) -> dict:
    total      = len(df_asistentes) + len(df_faltistas)
    asistentes = len(df_asistentes)
    faltistas  = len(df_faltistas)
    porcentaje = (asistentes / total * 100) if total > 0 else 0
    return {"total_miembros": total, "asistentes": asistentes,
            "faltistas": faltistas, "porcentaje": porcentaje}


def generar_nombre_archivo(prefijo: str, fecha: datetime = None) -> str:
    if fecha is None:
        fecha = datetime.today()
    return f"{fecha.strftime('%d%m%y')}-RACS-{prefijo}.csv"


def guardar_csvs(df_asistentes, df_faltistas,
                 carpeta_asist, carpeta_falt, fecha=None):
    
    carpeta_asist.mkdir(parents=True, exist_ok=True)
    carpeta_falt.mkdir(parents=True, exist_ok=True)
    r_a = carpeta_asist / generar_nombre_archivo("Asistentes", fecha)
    r_f = carpeta_falt  / generar_nombre_archivo("Faltistas",  fecha)
    df_asistentes.to_csv(r_a, index=False, encoding="utf-8-sig")
    df_faltistas.to_csv(r_f,  index=False, encoding="utf-8-sig")
    return r_a, r_f


def imprimir_reporte(metricas, df_faltistas, df_advertencias=None):
    '''Se encarga de imprimir el reporte rápido en la terminal'''
    sep = "=" * 50
    print(f"\n{sep}")
    print("  REPORTE DE ASISTENCIA — ACS UNAM")
    print(sep)
    print(f"  Total miembros    : {metricas['total_miembros']}")
    print(f"  Asistentes        : {metricas['asistentes']}")
    print(f"  Faltistas         : {metricas['faltistas']}")
    print(f"  % Asistencia      : {metricas['porcentaje']:.1f} %")
    print(sep)
    if not df_faltistas.empty:
        print("\n  Miembros ausentes:")
        for nombre in df_faltistas["NombreCompleto"]:
            print(f"    · {nombre}")
    if df_advertencias is not None and not df_advertencias.empty:
        print("\n  ⚠  Respuestas sin match en el padrón (revisar manualmente):")
        for nombre in df_advertencias["NombreForm"]:
            print(f"    ? {nombre}")
    


def graficar_asistencia(metricas, carpeta_reportes, fecha=None):
    if fecha is None:
        fecha = datetime.today()
    carpeta_reportes.mkdir(parents=True, exist_ok=True)

    VERDE     = "#2E7D32"
    ROJO      = "#C62828"
    GRIS_TEXT = "#546E7A"

    asistentes = metricas["asistentes"]
    faltistas  = metricas["faltistas"]
    total      = asistentes + faltistas
    pct_asist  = metricas["porcentaje"]

    sns.set_theme(style="white")
    fig, ax = plt.subplots(figsize=(5.5, 5.5))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    wedges, _, autotexts = ax.pie(
        [asistentes, faltistas] if total > 0 else [1, 0],
        colors=[VERDE, ROJO],
        startangle=90,
        counterclock=False,
        wedgeprops={"edgecolor": "white", "linewidth": 3, "width": 0.45},
        autopct=lambda p: f"{p:.1f}%" if p > 0 else "",
        pctdistance=0.78,
    )
    for at, color in zip(autotexts, [VERDE, ROJO]):
        at.set_fontsize(15)
        at.set_fontweight("bold")
        at.set_color(color)

    ax.text(0,  0.10, f"{pct_asist:.1f}%",
            ha="center", va="center", fontsize=26, fontweight="bold", color=VERDE)
    ax.text(0, -0.15, "asistencia",
            ha="center", va="center", fontsize=11, color=GRIS_TEXT)

    ax.text(-0.72, -1.22, f"● {asistentes} asistentes",
            ha="left",  va="center", fontsize=11, color=VERDE, fontweight="bold")
    ax.text( 0.72, -1.22, f"{faltistas} inasistentes ●",
            ha="right", va="center", fontsize=11, color=ROJO,  fontweight="bold")

    ax.set_title(f"Asistencia — {fecha.strftime('%d/%m/%Y')}",
                 fontsize=14, fontweight="bold", color="#263238", pad=16)
    ax.set(aspect="equal")
    plt.tight_layout()

    ruta = carpeta_reportes / f"{fecha.strftime('%d%m%y')}-RACS-Asistencia.png"
    fig.savefig(ruta, bbox_inches="tight", dpi=150, facecolor="white")
    plt.close(fig)
    print(f"  Gráfica sesión guardada: {ruta}")


# ─────────────────────────────────────────
#  FUNCIONES — HISTÓRICO
# ─────────────────────────────────────────

def leer_historico_asistentes(carpeta_asist: Path, padron: list) -> pd.DataFrame:
    """
    Lee todos los CSVs *-RACS-Asistentes.csv de Asistentes/.
    Canoniza cada nombre contra el padrón con fuzzy matching para eliminar
    duplicados por variaciones de acentos/mayúsculas entre sesiones.
    """
    archivos = sorted(carpeta_asist.glob("*-RACS-Asistentes.csv"))
    if not archivos:
        return pd.DataFrame(columns=["NombreCompleto", "Sesion"])

    padron_norm  = [normalizar(n) for n in padron] if padron else []
    padron_canon = {normalizar(n): n.strip().title() for n in padron} if padron else {}

    frames = []
    for ruta in archivos:
        df = pd.read_csv(ruta, encoding="utf-8-sig")
        df["NombreCompleto"] = df["NombreCompleto"].str.strip()
        nombre = ruta.stem
        stamp  = nombre.split("-")[0]
        try:
            fecha = datetime.strptime(stamp, "%d%m%y").strftime("%d/%m/%Y")
        except ValueError:
            fecha = stamp

        # Canonizar cada nombre contra el padrón para unificar variantes
        def canonizar(n):
            if not padron_norm:
                return n.title()
            match = buscar_en_padron(normalizar(n), padron_norm)
            return padron_canon[match] if match else n.title()

        df["NombreCompleto"] = df["NombreCompleto"].apply(canonizar)
        df["Sesion"] = fecha

        # Desduplicar por sesión: si un nombre aparece dos veces en el mismo CSV, contar solo una vez
        df = df.drop_duplicates(subset=["NombreCompleto"])
        frames.append(df[["NombreCompleto", "Sesion"]])

    return pd.concat(frames, ignore_index=True)


def analizar_historico(carpeta_asist, carpeta_reportes, padron,
                       umbral_premio=UMBRAL_PREMIO,
                       umbral_depurar=UMBRAL_DEPURAR):
    df_hist  = leer_historico_asistentes(carpeta_asist, padron)
    sesiones = df_hist["Sesion"].nunique() if not df_hist.empty else 0

    if sesiones == 0:
        print("⚠  No se encontraron CSVs históricos.")
        return pd.DataFrame()

    conteo = (df_hist.groupby("NombreCompleto")["Sesion"]
                     .nunique().reset_index()
                     .rename(columns={"Sesion": "sesiones_asistidas"}))

    if padron:
        padron_norm = [n.strip().title() for n in padron]
        df_padron   = pd.DataFrame({"NombreCompleto": padron_norm})
        conteo      = df_padron.merge(conteo, on="NombreCompleto", how="left").fillna(0)
        conteo["sesiones_asistidas"] = conteo["sesiones_asistidas"].astype(int)

    conteo["total_sesiones"]        = sesiones
    conteo["porcentaje_asistencia"] = (conteo["sesiones_asistidas"] / sesiones * 100).round(1)

    def clasificar(pct):
        if pct >= umbral_premio * 100:  return "Premio"
        elif pct < umbral_depurar * 100: return "Depurar"
        else:                            return "Regular"

    conteo["estado"] = conteo["porcentaje_asistencia"].apply(clasificar)
    conteo.sort_values("porcentaje_asistencia", ascending=False, inplace=True)
    conteo.reset_index(drop=True, inplace=True)

    carpeta_reportes.mkdir(parents=True, exist_ok=True)
    ruta_csv = carpeta_reportes / "reporte_historico.csv"
    conteo.to_csv(ruta_csv, index=False, encoding="utf-8-sig")
    print(f"\n✓ Reporte histórico → {ruta_csv}")

    _imprimir_historico(conteo, sesiones, umbral_premio, umbral_depurar)
    graficar_historico(conteo, carpeta_reportes, sesiones, umbral_premio, umbral_depurar)
    return conteo


def _imprimir_historico(df, sesiones, umbral_premio, umbral_depurar):
    sep = "=" * 55
    print(f"\n{sep}")
    print(f"  ANÁLISIS HISTÓRICO — {sesiones} sesiones registradas")
    print(sep)
    for estado, emoji in [("Premio","🏅"), ("Regular","✅"), ("Depurar","⚠ ")]:
        sub = df[df["estado"] == estado]
        print(f"\n  {emoji} {estado}: {len(sub)} miembro(s)")
        for _, r in sub.iterrows():
            print(f"     · {r['NombreCompleto']:<30} {r['sesiones_asistidas']}/{sesiones}  ({r['porcentaje_asistencia']}%)")
    print(f"\n{sep}\n")


def graficar_historico(df, carpeta_reportes, sesiones, umbral_premio, umbral_depurar):
    from matplotlib.lines import Line2D
    from matplotlib.gridspec import GridSpec

    sns.set_theme(style="white", font_scale=1.0)
    plt.rcParams["font.family"] = "sans-serif"

    VERDE_FUERTE  = "#2E7D32"
    VERDE_LIGHT   = "#81C784"
    GRIS          = "#B0BEC5"
    ROJO_FUERTE   = "#C62828"
    ROJO_LIGHT    = "#EF9A9A"

    df = df.copy()
    df["estado"] = df["estado"].fillna("Regular")
    df = df.sort_values("porcentaje_asistencia", ascending=False).reset_index(drop=True)

    n = len(df)
    pct_premio  = round(len(df[df["estado"] == "Premio"]) / n * 100)
    pct_depurar = round(len(df[df["estado"] == "Depurar"]) / n * 100)
    promedio    = round(df["porcentaje_asistencia"].mean(), 1)

    # ── Posiciones posicionales (iloc) tras reset_index ──────────────────────
    # df ya tiene índice 0..n-1 tras reset_index, así que iloc == index.
    # Se usan las posiciones de fila dentro del DataFrame ordenado.
    pos_premio  = df.index[df["estado"] == "Premio"].tolist()   # filas con Premio
    pos_depurar = df.index[df["estado"] == "Depurar"].tolist()  # filas con Depurar

    # Top 3 premiados (los primeros del DataFrame ordenado desc) → verde intenso
    # Bottom 3 en riesgo (los últimos del DataFrame ordenado desc) → rojo intenso
    top3    = set(pos_premio[:3])
    bottom3 = set(pos_depurar[-3:])

    # ── Construir lista de colores por posición ───────────────────────────────
    colores = []
    for i in df.index:
        estado = df.at[i, "estado"]
        if estado == "Premio":
            colores.append(VERDE_FUERTE if i in top3 else VERDE_LIGHT)
        elif estado == "Depurar":
            colores.append(ROJO_FUERTE if i in bottom3 else ROJO_LIGHT)
        else:
            colores.append(GRIS)

    # ── Layout: KPI banner + gráfica ──────────────────────────────────────────
    alto_grafica = max(5, n * 0.48)
    fig = plt.figure(figsize=(12, alto_grafica + 1.8))
    gs  = GridSpec(2, 1, height_ratios=[1, alto_grafica], hspace=0.12, figure=fig)

    # ── Panel KPI ─────────────────────────────────────────────────────────────
    ax_kpi = fig.add_subplot(gs[0])
    ax_kpi.set_xlim(0, 1)
    ax_kpi.set_ylim(0, 1)
    ax_kpi.axis("off")
    ax_kpi.set_facecolor("#F5F5F5")
    fig.patch.set_facecolor("white")

    kpis = [
        (f"{pct_premio}%",  "cumplen meta",        VERDE_FUERTE, 1/6),
        (f"{promedio}%",    "asistencia\npromedio", "#37474F",    3/6),
        (f"{pct_depurar}%", "en riesgo",            ROJO_FUERTE,  5/6),
    ]
    for valor, label, color, x in kpis:
        ax_kpi.text(x, 0.68, valor, ha="center", va="center",
                    fontsize=24, fontweight="bold", color=color)
        ax_kpi.text(x, 0.20, label, ha="center", va="center",
                    fontsize=9, color="#607D8B")

    # Separadores verticales centrados entre los tres KPIs
    for xsep in [2/6, 4/6]:
        ax_kpi.axvline(xsep, color="#CFD8DC", linewidth=1, ymin=0.1, ymax=0.9)

    ax_kpi.set_title(
        f"Asistencia Acumulada — ACS UNAM  "
        f"({sesiones} {'sesiones' if sesiones != 1 else 'sesión'})",
        fontsize=13, fontweight="bold", color="#263238", pad=10, loc="left",
    )

    # ── Panel gráfica ─────────────────────────────────────────────────────────
    ax = fig.add_subplot(gs[1])

    # Barras de fondo (100%) como referencia visual
    ax.barh(df["NombreCompleto"], [100] * n,
            color="#ECEFF1", height=0.72, zorder=1)

    # Barras de datos
    ax.barh(df["NombreCompleto"], df["porcentaje_asistencia"],
            color=colores, height=0.72, zorder=2)

    # Etiquetas: solo extremos y casos críticos
    etiqueta_idx = set(pos_premio[:3]) | set(pos_depurar[-3:]) | set(pos_depurar)
    for i, (_, row) in enumerate(df.iterrows()):
        pct = row["porcentaje_asistencia"]
        if i in etiqueta_idx:
            ax.text(
                pct + 1, i,
                f"{int(row['sesiones_asistidas'])}/{sesiones}  ({pct:.0f}%)",
                va="center", ha="left", fontsize=8.5,
                color=ROJO_FUERTE if row["estado"] == "Depurar" else VERDE_FUERTE,
                fontweight="bold", zorder=3,
            )

    # Umbrales protagonistas
    ax.axvline(umbral_premio * 100, color=VERDE_FUERTE, linewidth=2.0,
               linestyle="-", zorder=4, alpha=0.85)
    ax.axvline(umbral_depurar * 100, color=ROJO_FUERTE, linewidth=2.0,
               linestyle="-", zorder=4, alpha=0.85)

    ymax = n - 0.3
    ax.text(umbral_premio * 100 + 0.8,  ymax, f"Meta ({umbral_premio*100:.0f}%)",
            fontsize=8, color=VERDE_FUERTE, fontweight="bold", va="top")
    ax.text(umbral_depurar * 100 + 0.8, ymax, f"Riesgo ({umbral_depurar*100:.0f}%)",
            fontsize=8, color=ROJO_FUERTE,  fontweight="bold", va="top")

    # Separadores visuales entre categorías (líneas horizontales sutiles)
    for estado_a, estado_b in [("Premio", "Regular"), ("Regular", "Depurar")]:
        idx_a = df[df["estado"] == estado_a].index
        idx_b = df[df["estado"] == estado_b].index
        if len(idx_a) and len(idx_b):
            corte = (max(idx_a) + min(idx_b)) / 2
            ax.axhline(corte, color="#CFD8DC", linewidth=1.2, linestyle="--", zorder=1)
            label_map = {"Premio": "🏅 Premio", "Regular": "✅ Regular", "Depurar": "⚠ Riesgo"}
            ax.text(101, corte + 0.3, label_map[estado_b],
                    fontsize=7.5, color="#78909C", va="bottom")

    ax.set_xlim(0, 120)
    ax.set_xlabel("% Asistencia", fontsize=10, color="#546E7A")
    ax.set_ylabel("")
    ax.tick_params(axis="y", labelsize=9, colors="#37474F")
    ax.tick_params(axis="x", colors="#90A4AE")

    # Quitar bordes innecesarios
    for spine in ["top", "right", "left"]:
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#CFD8DC")
    ax.xaxis.grid(False)
    ax.set_facecolor("white")

    # Leyenda compacta
    leyenda = [
        mpatches.Patch(color=VERDE_FUERTE, label=f"Premio ≥ {umbral_premio*100:.0f}%"),
        mpatches.Patch(color=GRIS,         label="Regular"),
        mpatches.Patch(color=ROJO_FUERTE,  label=f"Riesgo < {umbral_depurar*100:.0f}%"),
    ]
    ax.legend(handles=leyenda, loc="lower right", fontsize=8.5,
              framealpha=0.9, edgecolor="#CFD8DC")

    fig.tight_layout()
    ruta = carpeta_reportes / "reporte_historico.png"
    fig.savefig(ruta, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"✓ Gráfica histórica → {ruta}")



def main():
    fecha_sesion  = datetime.today()

    df_raw        = cargar_datos(RUTA_EXCEL)
    df_limpio     = limpiar_datos(df_raw)

    df_asistentes, df_faltistas, df_advertencias = identificar_faltistas(df_limpio, PADRON)
    
    metricas      = calcular_metricas(df_asistentes, df_faltistas)

    r_a, r_f      = guardar_csvs(df_asistentes, df_faltistas,CARPETA_ASIST, CARPETA_FALT, fecha_sesion)
    
    print(f"\n✓ CSV asistentes → {r_a}")
    print(f"✓ CSV faltistas  → {r_f}")

    imprimir_reporte(metricas, df_faltistas, df_advertencias)
    graficar_asistencia(metricas, CARPETA_REPORTES, fecha_sesion)
    analizar_historico(CARPETA_ASIST, CARPETA_REPORTES, PADRON)


if __name__ == "__main__":
    main()
