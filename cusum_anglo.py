"""
CUSUM (Plantilla V) para sesgos mensuales de Anglo American.

Replica lo que hoy se hace manualmente en Minitab:
  Estadisticas -> Graficas de control -> Graficas de tiempo ponderado -> CUSUM
  Tamano de subgrupo = 1
  Objetivo = Expected Value (columna J del Excel de CCLAS)
  Plan/Tipo = Plantilla V  (h = 4, k = 0.5 por defecto)

Uso rapido
----------
1) Un solo archivo -> muestra el grafico:
       python cusum_anglo.py "Data CDN-MPC-2301AAS642D_V1_AS Chagres.xlsx"

2) Una carpeta con todos los Excel del mes -> genera un xlsx por division
   con todas las graficas pegadas (una hoja por metodo):
       python cusum_anglo.py --carpeta "C:/.../CL-MIN-labdocs - Data Mensual Cliente/Chagres" \
                             --division Chagres \
                             --salida "SESGO CHAGRES JUNIO 2026.xlsx"

Requisitos: pandas, numpy, matplotlib, openpyxl, xlsxwriter
    pip install pandas numpy matplotlib openpyxl xlsxwriter
"""

from __future__ import annotations

import argparse
import io
from dataclasses import dataclass
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


# ---------------------------------------------------------------------------
# 1. CUSUM con V-Mask (equivalente a "Plantilla V" de Minitab)
# ---------------------------------------------------------------------------
@dataclass
class VMaskResult:
    values: np.ndarray          # observaciones originales
    cusum: np.ndarray           # suma acumulada de (x - target)
    target: float
    sigma: float
    h: float                    # decision interval en unidades de sigma (Minitab default = 4)
    k: float                    # allowance en unidades de sigma (Minitab default = 0.5)
    out_of_control: np.ndarray  # indices que violan la V-Mask


def vmask_cusum(
    values: np.ndarray,
    target: float,
    sigma: float | None = None,
    h: float = 4.0,
    k: float = 0.5,
) -> VMaskResult:
    """
    CUSUM con V-Mask (Minitab "Plantilla V").

    - Subgrupo 1: sigma se estima con MR-bar / 1.128 (moving range) si no se pasa.
    - h y k estan en unidades de sigma (defaults de Minitab: h=4, k=0.5).
    - Un punto i queda fuera de control si, poniendo el vertice de la V a la
      derecha del ultimo punto graficado, alguno de los puntos anteriores queda
      por encima del brazo superior o por debajo del brazo inferior.
    """
    x = np.asarray(values, dtype=float)
    if sigma is None:
        # MR-bar / d2 con d2 = 1.128 para n=2 (Minitab por defecto)
        mr = np.abs(np.diff(x))
        sigma = mr.mean() / 1.128 if len(mr) > 0 and mr.mean() > 0 else x.std(ddof=1)

    cusum = np.cumsum(x - target)

    # V-Mask: para cada punto graficado i (vertice a la derecha, a distancia d=h/k),
    # los brazos tienen pendiente +/- k*sigma. Verificamos si algun punto j<=i
    # cae fuera de la mascara centrada en el ultimo punto graficado.
    n = len(x)
    ooc = np.zeros(n, dtype=bool)
    d = h / k  # distancia horizontal del vertice, en muestras
    slope = k * sigma
    for i in range(n):
        # vertice en (i + d, cusum[i]); brazo superior baja hacia atras con pendiente -slope
        for j in range(i + 1):
            dist = (i + d) - j
            upper = cusum[i] + slope * dist
            lower = cusum[i] - slope * dist
            if cusum[j] > upper or cusum[j] < lower:
                ooc[i] = True
                break

    return VMaskResult(
        values=x, cusum=cusum, target=target, sigma=sigma,
        h=h, k=k, out_of_control=np.where(ooc)[0],
    )


# ---------------------------------------------------------------------------
# 2. Grafico estilo Minitab
# ---------------------------------------------------------------------------
def plot_vmask(res: VMaskResult, titulo: str, ax=None):
    if ax is None:
        _, ax = plt.subplots(figsize=(8, 4.5))

    idx = np.arange(1, len(res.cusum) + 1)
    ax.axhline(0, color="black", linewidth=0.8)
    ax.plot(idx, res.cusum, marker="o", color="#1f4e79", linewidth=1.2, markersize=4)

    if len(res.out_of_control):
        ooc = res.out_of_control
        ax.scatter(idx[ooc], res.cusum[ooc], color="red", zorder=5, s=45,
                   label="Fuera de control")

    # Dibuja la V-Mask apoyada en el ultimo punto
    last = len(res.cusum) - 1
    d = res.h / res.k
    slope = res.k * res.sigma
    x_vertex = idx[last] + d
    xs = np.array([1, x_vertex])
    upper = res.cusum[last] + slope * (x_vertex - xs)
    lower = res.cusum[last] - slope * (x_vertex - xs)
    ax.plot(xs, upper, "r--", linewidth=1)
    ax.plot(xs, lower, "r--", linewidth=1)

    ax.set_title(titulo)
    ax.set_xlabel("Muestra")
    ax.set_ylabel("Suma acumulada")
    ax.grid(True, alpha=0.3)
    if len(res.out_of_control):
        ax.legend(loc="best", fontsize=8)
    return ax


# ---------------------------------------------------------------------------
# 3. Carga del Excel de CCLAS
# ---------------------------------------------------------------------------
COLS = ["CUID", "Job", "QC Type", "QC code", "Scheme", "Analyte",
        "Units", "date", "Value", "Expected Value", "Client Code"]


def leer_cclas(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path)
    # Normaliza nombres (por si vienen con espacios/mayusculas raras)
    df.columns = [c.strip() for c in df.columns]
    faltan = [c for c in ("Value", "Expected Value", "Analyte", "Scheme", "QC code") if c not in df.columns]
    if faltan:
        raise ValueError(f"{path.name}: faltan columnas {faltan}. Columnas encontradas: {list(df.columns)}")
    df["Value"] = pd.to_numeric(df["Value"], errors="coerce")
    df["Expected Value"] = pd.to_numeric(df["Expected Value"], errors="coerce")
    df = df.dropna(subset=["Value", "Expected Value"])
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        df = df.sort_values("date").reset_index(drop=True)
    return df


# ---------------------------------------------------------------------------
# 4. Un archivo -> un CUSUM por combinacion (Analito, Scheme, QC code)
# ---------------------------------------------------------------------------
def procesar_archivo(path: Path) -> list[tuple[str, VMaskResult, io.BytesIO]]:
    """Devuelve [(titulo, resultado, png_en_memoria), ...] por cada combinacion."""
    df = leer_cclas(path)
    salidas = []
    grupos = df.groupby(["Analyte", "Scheme", "QC code"], sort=False)
    for (analyte, scheme, qc), g in grupos:
        target = float(g["Expected Value"].iloc[0])
        res = vmask_cusum(g["Value"].to_numpy(), target=target)
        titulo = f"{analyte}  {scheme}  {qc}    (n={len(g)}, objetivo={target:g})"

        buf = io.BytesIO()
        fig, ax = plt.subplots(figsize=(8, 4.5))
        plot_vmask(res, titulo, ax=ax)
        fig.tight_layout()
        fig.savefig(buf, format="png", dpi=140)
        plt.close(fig)
        buf.seek(0)
        salidas.append((titulo, res, buf))
    return salidas


# ---------------------------------------------------------------------------
# 5. Exportar a un Excel al estilo "SESGO CHAGRES JUNIO 2026" (una hoja por metodo)
# ---------------------------------------------------------------------------
def exportar_excel(salidas_por_archivo: dict[Path, list], destino: Path, division: str):
    """Una hoja por Scheme; dentro va cada Analito+QC con su grafico."""
    # Agrupa graficas por Scheme para ordenar en hojas
    por_scheme: dict[str, list[tuple[str, io.BytesIO]]] = {}
    for _, salidas in salidas_por_archivo.items():
        for titulo, res, png in salidas:
            scheme = titulo.split()[1]  # "Analito  Scheme  QC"
            por_scheme.setdefault(scheme, []).append((titulo, png))

    with pd.ExcelWriter(destino, engine="xlsxwriter") as writer:
        wb = writer.book
        # Hoja resumen
        resumen = wb.add_worksheet("Resumen")
        resumen.write(0, 0, f"Sesgos {division}")
        resumen.write(1, 0, "Metodo"); resumen.write(1, 1, "Combinaciones")
        for i, (scheme, items) in enumerate(sorted(por_scheme.items()), start=2):
            resumen.write(i, 0, scheme); resumen.write(i, 1, len(items))

        for scheme, items in sorted(por_scheme.items()):
            ws = wb.add_worksheet(scheme[:31])   # limite de Excel
            fila = 0
            for titulo, png in items:
                ws.write(fila, 0, titulo)
                ws.insert_image(fila + 1, 0, "chart.png",
                                {"image_data": png, "x_scale": 0.9, "y_scale": 0.9})
                fila += 26   # deja espacio suficiente para la imagen siguiente
    print(f"Guardado: {destino}")


# ---------------------------------------------------------------------------
# 6. CLI
# ---------------------------------------------------------------------------
def main():
    p = argparse.ArgumentParser(description="CUSUM Plantilla V estilo Minitab para sesgos Anglo American.")
    p.add_argument("archivo", nargs="?", type=Path, help="Un Excel de CCLAS (modo demo, muestra el grafico).")
    p.add_argument("--carpeta", type=Path, help="Carpeta con todos los Excel del mes de una division.")
    p.add_argument("--division", type=str, default="", help="Nombre de la division (para el titulo del reporte).")
    p.add_argument("--salida", type=Path, help="Ruta del Excel de salida (modo carpeta).")
    args = p.parse_args()

    if args.carpeta:
        if not args.salida:
            args.salida = args.carpeta.parent / f"SESGO_{args.division or 'REPORTE'}.xlsx"
        salidas = {}
        for xls in sorted(args.carpeta.glob("*.xlsx")):
            try:
                salidas[xls] = procesar_archivo(xls)
                print(f"OK  {xls.name}: {len(salidas[xls])} graficas")
            except Exception as e:
                print(f"ERROR en {xls.name}: {e}")
        exportar_excel(salidas, args.salida, division=args.division or "Reporte")
        return

    if args.archivo:
        for titulo, res, _ in procesar_archivo(args.archivo):
            print(f"\n{titulo}")
            print(f"  sigma estimado (MR/1.128) = {res.sigma:.4g}")
            print(f"  puntos fuera de control   = {list(res.out_of_control + 1)}")
        # Muestra la primera
        salidas = procesar_archivo(args.archivo)
        if salidas:
            _, res, _ = salidas[0]
            plot_vmask(res, salidas[0][0])
            plt.tight_layout()
            plt.show()
        return

    p.print_help()


if __name__ == "__main__":
    main()
