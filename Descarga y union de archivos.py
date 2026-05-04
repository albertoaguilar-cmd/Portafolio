import pandas as pd
import re
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import statsmodels.api as sm
from statsmodels.tsa.seasonal import seasonal_decompose
from statsmodels.tsa.stattools import adfuller
from statsmodels.graphics.tsaplots import plot_acf, plot_pacf
from statsmodels.tsa.statespace.sarimax import SARIMAX
from openpyxl import load_workbook
from openpyxl.drawing.image import Image

URL_RECAUDACION = "https://www.anam.gob.mx/wp-content/uploads/Recaudacion_0126.xlsx"
URL_OPER_PED = "https://www.anam.gob.mx/wp-content/uploads/Operaciones-y-Pedimentos_0126.xlsx"


def limpiar_texto(texto):
    texto = str(texto).strip().lower()
    texto = (
        texto.replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
        .replace("ñ", "n")
    )
    texto = re.sub(r"\s+", "_", texto)
    return texto


def limpiar_columnas(df):
    df = df.copy()
    df.columns = [limpiar_texto(c) for c in df.columns]
    return df


def detectar_header(url, keywords, max_rows=10):
    vista = pd.read_excel(url, header=None, nrows=max_rows)

    for i in range(len(vista)):
        fila = [limpiar_texto(x) for x in vista.iloc[i].tolist()]
        coincidencias = sum(1 for kw in keywords if kw in fila)
        if coincidencias >= 2:
            return i

    raise ValueError(f"No se pudo detectar el encabezado automáticamente para {url}")


def procesar_recaudacion(url):
    header_row = detectar_header(
        url,
        keywords=["año", "ano", "mes", "aduana", "total"]
    )

    df = pd.read_excel(url, header=header_row)
    df = limpiar_columnas(df)

    df["ano"] = pd.to_numeric(df["ano"], errors="coerce")
    df["mes"] = pd.to_numeric(df["mes"], errors="coerce")
    df["total"] = pd.to_numeric(df["total"], errors="coerce")

    df = df.dropna(subset=["ano", "mes", "total"])

    df["fecha"] = pd.to_datetime(
        dict(year=df["ano"].astype(int), month=df["mes"].astype(int), day=1),
        errors="coerce"
    )

    df_mensual = (
        df.groupby("fecha", as_index=False)["total"]
        .sum()
        .rename(columns={"total": "recaudacion"})
        .sort_values("fecha")
    )

    return df_mensual


def procesar_operaciones_pedimentos(url):
    header_row = detectar_header(
        url,
        keywords=["año", "ano", "mes", "aduana", "operaciones", "pedimentos"]
    )

    df = pd.read_excel(url, header=header_row)
    df = limpiar_columnas(df)

    posibles_ops = [c for c in df.columns if "operacion" in c]
    posibles_ped = [c for c in df.columns if "pedimento" in c]

    col_operaciones = posibles_ops[0]
    col_pedimentos = posibles_ped[0]

    df["ano"] = pd.to_numeric(df["ano"], errors="coerce")
    df["mes"] = pd.to_numeric(df["mes"], errors="coerce")

    df["fecha"] = pd.to_datetime(
        dict(year=df["ano"].astype(int), month=df["mes"].astype(int), day=1),
        errors="coerce"
    )

    df_mensual = (
        df.groupby("fecha", as_index=False)
        .agg(
            operaciones=(col_operaciones, "sum"),
            pedimentos=(col_pedimentos, "sum")
        )
        .sort_values("fecha")
    )

    return df_mensual


def unir_bases(df_rec, df_ops):
    df_final = (
        df_rec.merge(df_ops, on="fecha", how="outer")
        .sort_values("fecha")
        .reset_index(drop=True)
    )

    df_final["rec_por_operacion"] = df_final["recaudacion"] / df_final["operaciones"]
    df_final["rec_por_pedimento"] = df_final["recaudacion"] / df_final["pedimentos"]
    df_final["post_anam"] = (df_final["fecha"] >= pd.Timestamp("2022-01-01")).astype(int)
    df_final["ano"] = df_final["fecha"].dt.year
    df_final["mes"] = df_final["fecha"].dt.month

    return df_final


def prueba_adf(serie, nombre):
    resultado = adfuller(serie.dropna())
    return {
        "serie": nombre,
        "p_value": resultado[1],
        "conclusion": "Estacionaria" if resultado[1] < 0.05 else "No estacionaria"
    }


def guardar_graficas(df_final):
    serie = df_final.set_index("fecha")["recaudacion"].asfreq("MS")
    serie_diff = serie.diff().dropna()

    plt.figure(figsize=(12, 5))
    plt.plot(df_final["fecha"], df_final["recaudacion"], label="Recaudación")
    plt.title("Recaudación mensual nacional")
    plt.xlabel("Fecha")
    plt.ylabel("Recaudación")
    plt.legend()
    plt.tight_layout()
    plt.savefig("grafica_recaudacion.png", dpi=150, bbox_inches="tight")
    plt.close()

    plt.figure(figsize=(12, 5))
    plt.plot(df_final["fecha"], df_final["operaciones"], label="Operaciones")
    plt.plot(df_final["fecha"], df_final["pedimentos"], label="Pedimentos")
    plt.title("Operaciones y pedimentos mensuales")
    plt.xlabel("Fecha")
    plt.ylabel("Total mensual")
    plt.legend()
    plt.tight_layout()
    plt.savefig("grafica_operaciones_pedimentos.png", dpi=150, bbox_inches="tight")
    plt.close()

    estacionalidad_mes = df_final.groupby("mes")["recaudacion"].mean()

    plt.figure(figsize=(10, 5))
    plt.plot(estacionalidad_mes.index, estacionalidad_mes.values, marker="o")
    plt.title("Promedio de recaudación por mes")
    plt.xlabel("Mes")
    plt.ylabel("Recaudación promedio")
    plt.xticks(range(1, 13))
    plt.tight_layout()
    plt.savefig("grafica_estacionalidad_recaudacion.png", dpi=150, bbox_inches="tight")
    plt.close()

    plt.figure(figsize=(12, 5))
    plt.plot(serie_diff.index, serie_diff.values, label="Diferencia de recaudación")
    plt.title("Recaudación diferenciada de primer orden")
    plt.xlabel("Fecha")
    plt.ylabel("Diferencia")
    plt.legend()
    plt.tight_layout()
    plt.savefig("grafica_recaudacion_diferenciada.png", dpi=150, bbox_inches="tight")
    plt.close()

    descomposicion = seasonal_decompose(serie, model="additive", period=12)
    fig = descomposicion.plot()
    fig.set_size_inches(12, 8)
    plt.tight_layout()
    plt.savefig("grafica_descomposicion_estacional.png", dpi=150, bbox_inches="tight")
    plt.close()

    return estacionalidad_mes


def guardar_acf_pacf(serie_diff):
    fig, ax = plt.subplots(figsize=(12, 5))
    plot_acf(serie_diff.dropna(), lags=24, ax=ax)
    ax.set_title("ACF - Recaudación diferenciada")
    plt.tight_layout()
    plt.savefig("grafica_acf_recaudacion.png", dpi=150, bbox_inches="tight")
    plt.close()

    fig, ax = plt.subplots(figsize=(12, 5))
    plot_pacf(serie_diff.dropna(), lags=24, ax=ax, method="ywm")
    ax.set_title("PACF - Recaudación diferenciada")
    plt.tight_layout()
    plt.savefig("grafica_pacf_recaudacion.png", dpi=150, bbox_inches="tight")
    plt.close()

    criterios = pd.DataFrame({
        "elemento": [
            "Serie usada",
            "Rezagos evaluados",
            "Frecuencia",
            "Criterio p",
            "Criterio q",
            "Criterio P",
            "Criterio Q"
        ],
        "descripcion": [
            "Recaudacion diferenciada de primer orden",
            "24",
            "Mensual",
            "Se orienta con cortes o rezagos significativos en PACF",
            "Se orienta con cortes o rezagos significativos en ACF",
            "Se revisan rezagos estacionales 12, 24, ... en PACF",
            "Se revisan rezagos estacionales 12, 24, ... en ACF"
        ]
    })

    return criterios


def insertar_graficas_en_excel(ruta_excel):
    wb = load_workbook(ruta_excel)

    if "graficas" in wb.sheetnames:
        del wb["graficas"]

    ws = wb.create_sheet("graficas")
    ws["A1"] = "Gráficas del análisis ANAM"

    imagenes = [
        ("A3", "grafica_recaudacion.png"),
        ("A28", "grafica_operaciones_pedimentos.png"),
        ("A53", "grafica_estacionalidad_recaudacion.png"),
        ("A78", "grafica_recaudacion_diferenciada.png"),
        ("A103", "grafica_descomposicion_estacional.png"),
        ("A138", "grafica_acf_recaudacion.png"),
        ("A163", "grafica_pacf_recaudacion.png"),
        ("A188", "grafica_proyeccion_2026.png"),
    ]

    for celda, archivo in imagenes:
        img = Image(archivo)
        img.width = 900
        img.height = 360
        ws.add_image(img, celda)

    wb.save(ruta_excel)


def calcular_regresiones(df_final):
    df_model = df_final.copy()
    df_model["tendencia"] = range(len(df_model))

    y = df_model["recaudacion"]

    X1 = sm.add_constant(df_model[["post_anam"]])
    m1 = sm.OLS(y, X1).fit()

    X2 = sm.add_constant(df_model[["post_anam", "operaciones", "pedimentos"]])
    m2 = sm.OLS(y, X2).fit()

    X3 = sm.add_constant(df_model[["post_anam", "operaciones", "pedimentos", "tendencia"]])
    m3 = sm.OLS(y, X3).fit()

    resultados = []

    for nombre, modelo in zip(
        ["modelo1", "modelo2", "modelo3"],
        [m1, m2, m3]
    ):
        for var in modelo.params.index:
            resultados.append({
                "modelo": nombre,
                "variable": var,
                "coef": modelo.params[var],
                "p_value": modelo.pvalues[var]
            })

    return pd.DataFrame(resultados).round(4)


def ajustar_sarima_y_proyectar(df_final):
    serie = df_final.set_index("fecha")["recaudacion"].asfreq("MS")

    candidatos = [
        ((0, 1, 1), (0, 1, 1, 12)),
        ((1, 1, 0), (0, 1, 1, 12)),
        ((1, 1, 1), (0, 1, 1, 12)),
        ((1, 1, 1), (1, 1, 0, 12)),
        ((1, 1, 1), (1, 1, 1, 12)),
        ((0, 1, 1), (1, 1, 1, 12)),
        ((1, 1, 0), (1, 1, 1, 12)),
    ]

    resultados = []

    mejor_modelo = None
    mejor_res = None
    mejor_aic = float("inf")
    mejor_orden = None
    mejor_orden_est = None

    for order, seasonal_order in candidatos:
        try:
            modelo = SARIMAX(
                serie,
                order=order,
                seasonal_order=seasonal_order,
                enforce_stationarity=False,
                enforce_invertibility=False
            )
            ajuste = modelo.fit(disp=False)

            resultados.append({
                "order": str(order),
                "seasonal_order": str(seasonal_order),
                "aic": ajuste.aic,
                "bic": ajuste.bic
            })

            if ajuste.aic < mejor_aic:
                mejor_aic = ajuste.aic
                mejor_modelo = modelo
                mejor_res = ajuste
                mejor_orden = order
                mejor_orden_est = seasonal_order

        except Exception as e:
            resultados.append({
                "order": str(order),
                "seasonal_order": str(seasonal_order),
                "aic": None,
                "bic": None
            })

    df_modelos = pd.DataFrame(resultados).sort_values(
        by="aic",
        na_position="last"
    ).reset_index(drop=True)

    pred = mejor_res.get_forecast(steps=12)
    pred_mean = pred.predicted_mean
    pred_ci = pred.conf_int()

    df_forecast = pd.DataFrame({
        "fecha": pred_mean.index,
        "proyeccion_recaudacion": pred_mean.values,
        "limite_inferior": pred_ci.iloc[:, 0].values,
        "limite_superior": pred_ci.iloc[:, 1].values
    })

    plt.figure(figsize=(12, 5))
    plt.plot(serie.index, serie.values, label="Histórico")
    plt.plot(df_forecast["fecha"], df_forecast["proyeccion_recaudacion"], label="Proyección 2026")
    plt.fill_between(
        df_forecast["fecha"],
        df_forecast["limite_inferior"],
        df_forecast["limite_superior"],
        alpha=0.2
    )
    plt.title(
        f"Proyección de recaudación 2026 - Mejor SARIMA {mejor_orden} x {mejor_orden_est}"
    )
    plt.xlabel("Fecha")
    plt.ylabel("Recaudación")
    plt.legend()
    plt.tight_layout()
    plt.savefig("grafica_proyeccion_2026.png", dpi=150, bbox_inches="tight")
    plt.close()

    resumen_modelo = pd.DataFrame({
        "mejor_order": [str(mejor_orden)],
        "mejor_seasonal_order": [str(mejor_orden_est)],
        "mejor_aic": [mejor_res.aic],
        "mejor_bic": [mejor_res.bic]
    })

    return df_modelos.round(4), df_forecast.round(4), resumen_modelo.round(4)


def main():
    print("Procesando recaudación...")
    df_rec = procesar_recaudacion(URL_RECAUDACION)

    print("Procesando operaciones y pedimentos...")
    df_ops = procesar_operaciones_pedimentos(URL_OPER_PED)

    print("Uniendo bases...")
    df_final = unir_bases(df_rec, df_ops)

    df_exportar = df_final[
        [
            "ano",
            "mes",
            "post_anam",
            "recaudacion",
            "operaciones",
            "pedimentos",
            "rec_por_operacion",
            "rec_por_pedimento",
        ]
    ].sort_values(["ano", "mes"]).reset_index(drop=True)

    df_exportar = df_exportar.round(4)

    serie_rec = df_final.set_index("fecha")["recaudacion"].asfreq("MS")
    serie_rec_diff = serie_rec.diff().dropna()

    serie_ops = df_final.set_index("fecha")["operaciones"].asfreq("MS")
    serie_ops_diff = serie_ops.diff().dropna()

    serie_ped = df_final.set_index("fecha")["pedimentos"].asfreq("MS")
    serie_ped_diff = serie_ped.diff().dropna()

    resultado_adf_rec = prueba_adf(serie_rec, "recaudacion en niveles")
    resultado_adf_rec_diff = prueba_adf(serie_rec_diff, "recaudacion diferenciada")

    resultado_adf_ops = prueba_adf(serie_ops, "operaciones en niveles")
    resultado_adf_ops_diff = prueba_adf(serie_ops_diff, "operaciones diferenciada")

    resultado_adf_ped = prueba_adf(serie_ped, "pedimentos en niveles")
    resultado_adf_ped_diff = prueba_adf(serie_ped_diff, "pedimentos diferenciada")

    estacionalidad_mes = guardar_graficas(df_final)
    criterios_acf_pacf = guardar_acf_pacf(serie_rec_diff)
    df_regresion = calcular_regresiones(df_final)

    df_adf = pd.DataFrame([
        resultado_adf_rec,
        resultado_adf_rec_diff,
        resultado_adf_ops,
        resultado_adf_ops_diff,
        resultado_adf_ped,
        resultado_adf_ped_diff
    ])

    df_estacionalidad = estacionalidad_mes.reset_index()
    df_estacionalidad.columns = ["mes", "promedio_recaudacion"]

    print("Ajustando modelos SARIMA...")
    df_sarima_modelos, df_proyeccion_2026, df_sarima_resumen = ajustar_sarima_y_proyectar(df_final)

    salida = "tabla_final_anam.xlsx"

    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_exportar.to_excel(writer, sheet_name="datos", index=False)
        df_adf.to_excel(writer, sheet_name="adf", index=False)
        df_estacionalidad.to_excel(writer, sheet_name="estacionalidad", index=False)
        criterios_acf_pacf.to_excel(writer, sheet_name="acf_pacf", index=False)
        df_regresion.to_excel(writer, sheet_name="regresion", index=False)
        df_sarima_modelos.to_excel(writer, sheet_name="sarima_modelos", index=False)
        df_proyeccion_2026.to_excel(writer, sheet_name="proyeccion_2026", index=False)
        df_sarima_resumen.to_excel(writer, sheet_name="sarima_resumen", index=False)

    insertar_graficas_en_excel(salida)

    print(f"\nArchivo generado: {salida}")
    print("Hojas creadas: datos, adf, estacionalidad, acf_pacf, graficas, regresion, sarima_modelos, proyeccion_2026, sarima_resumen")


if __name__ == "__main__":
    main()