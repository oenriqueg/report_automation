from pathlib import Path

import pandas as pd


def consolidar(carpeta):
    archivos = sorted(Path(carpeta).rglob("*.csv"))
    if not archivos:
        raise FileNotFoundError(f"No se encontraron CSV en {carpeta}")
    columnas = ["Email", "First Name", "Last Name", "Department", "Content", "Status"]
    datos = pd.concat(
        [pd.read_csv(ruta, usecols=columnas) for ruta in archivos],
        ignore_index=True,
    )
    datos["Full Name"] = (
        datos["First Name"].fillna("").astype(str) + " " +
        datos["Last Name"].fillna("").astype(str)
    ).str.strip()
    datos["Department"] = datos["Department"].str.upper()
    datos["Status"] = datos["Status"].str.title().replace({
        "In_Progress": "In Progress", "Not_Started": "Not Started",
    })
    return datos.set_index(["Department", "Full Name", "Email", "Content"])[["Status"]]


if __name__ == "__main__":
    reporte = consolidar("reportes")
    reporte.to_excel("resultado_reporte.xlsx", sheet_name="Status", engine="xlsxwriter")
