# -*- coding: utf-8 -*-
"""
Selecciona un subconjunto de productos del catálogo farmacéutico y genera
un Excel listo para que el bot Java de scraping lo lea directamente.

Columnas de salida:
  A  Cod_Prod
  B  Nom_Prod
  C  Concent
  D  Nom_Form_Farm
  E  Presentac
  F  Query_Bot   ← lo que el bot escribe en el buscador (Nom_Prod + Concent)
  G  Estado      ← Activo / Inactivo (filtro para el bot)
  H  Num_RegSan
  I  Nom_Titular
  J  Nom_Rubro
"""
from __future__ import annotations

import re
import unicodedata
import pandas as pd

EXCEL_PATH = r"C:\SCRIPTEXCEL\catalogoproductos (1).xlsx"
OUT_XLSX   = r"C:\SCRIPTEXCEL\productos_seleccionados_1500.xlsx"
OUT_CSV    = r"C:\SCRIPTEXCEL\productos_seleccionados_1500.csv"
TARGET_N   = 1500

VAGUE_PATTERNS = re.compile(
    r"(?i)\b(varios|otros|miscelaneo|misceláneo|sin nombre|no aplica|n/?a|"
    r"producto\s+vari|descripcion\s+generica|genérico\s+sin|^\s*\.+\s*$)\b"
)

MAX_PER_TITULAR = 45

RUBRO_QUOTAS = {
    "ESPECIALIDAD FARMACEUTICA":     1227,
    "PRODUCTO DE ORIGEN BIOLOGICO":   180,
    "MEDICAMENTO DE MARCA":            90,
    "MEDICAMENTO GENERICO":             3,
}


# ---------------------------------------------------------------------------
# Normalización
# ---------------------------------------------------------------------------

def normalize_key(s: str) -> str:
    if not isinstance(s, str):
        s = str(s) if s is not None else ""
    s = s.strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"\s+", " ", s)
    return s


def build_query_bot(nombre: str, concentracion: str, forma: str = "") -> str:
    """
    Construye la cadena que el bot escribe en el buscador de la farmacia.
    Ejemplo: "EVAKUA 2.5 mg PERLAS"
    """
    nombre = str(nombre).strip() if nombre else ""
    concent = str(concentracion).strip() if concentracion else ""
    forma_v = str(forma).strip() if forma else ""
    
    # Evitar repeticiones nulas
    partes = []
    for p in [nombre, concent, forma_v]:
        if p and p.lower() not in ("nan", "none", "", "null"):
            partes.append(p)
            
    return " ".join(partes)


# ---------------------------------------------------------------------------
# Carga
# ---------------------------------------------------------------------------

def load_catalog(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=0, skiprows=6, header=0)
    for col in ("Nom_Prod", "Nom_Titular", "Nom_Rubro", "Nom_Form_Farm",
                "Presentac", "Concent"):
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
        else:
            df[col] = ""
    df["Num_RegSan"] = df["Num_RegSan"].apply(
        lambda x: "" if pd.isna(x) else str(x).strip()
    )
    df["nom_key"] = df["Nom_Prod"].map(normalize_key)
    df["concent_key"] = df["Concent"].map(normalize_key)
    return df


# ---------------------------------------------------------------------------
# Agregación
# ---------------------------------------------------------------------------

def pick_registro_sanitario_mas_comercial(series: pd.Series) -> str:
    s = series.astype(str).str.strip()
    s = s[(s != "") & (s.str.lower() != "nan")]
    if s.empty:
        return ""
    vc = s.value_counts()
    max_n = int(vc.max())
    tied = sorted([str(x) for x in vc[vc == max_n].index.tolist()], key=str)
    return tied[0]


def aggregate_products(df: pd.DataFrame) -> pd.DataFrame:
    # Clave de agrupación: Registro Sanitario + Concentración Normalizada
    df["reg_san_key"] = df["Num_RegSan"].astype(str).str.strip().str.upper()

    # Agrupamos por Registro Sanitario y Concentración (normalizada para evitar duplicados por minúsculas/espacios)
    g = df.groupby(["reg_san_key", "concent_key"], sort=False)
    
    agg = g.agg(
        filas            =("Cod_Prod",      "count"),
        cod_prod         =("Cod_Prod",      "first"),
        nombre_muestra   =("Nom_Prod",      lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
        nom_key_muestra  =("nom_key",       "first"),
        Concent          =("Concent",       lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
        forma_mode       =("Nom_Form_Farm", lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
        presentac_mode   =("Presentac",     lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
        titular_mode     =("Nom_Titular",   lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
        rubro_mode       =("Nom_Rubro",     lambda s: s.mode().iloc[0] if len(s.mode()) else s.iloc[0]),
    ).reset_index()

    # Re-calculamos Num_RegSan final
    agg["reg_san_mas_comercial"] = agg["reg_san_key"]

    titular_counts = df["Nom_Titular"].value_counts()
    agg["titular_freq_cat"] = agg["titular_mode"].map(lambda t: titular_counts.get(t, 0))
    return agg


# ---------------------------------------------------------------------------
# Scoring
# ---------------------------------------------------------------------------

def score_row(r: pd.Series) -> float:
    filas    = float(r["filas"])
    nombre   = str(r["nombre_muestra"])
    rubro    = str(r["rubro_mode"])
    titular_f = float(r["titular_freq_cat"])

    rubro_w = {
        "MEDICAMENTO DE MARCA":           2.2,
        "PRODUCTO DE ORIGEN BIOLOGICO":   1.6,
        "ESPECIALIDAD FARMACEUTICA":      1.0,
        "MEDICAMENTO GENERICO":           0.35,
    }.get(rubro, 0.5)

    L = len(nombre)
    len_bonus = min(L / 40.0, 1.2)
    # Aumentamos significativamente el peso de 'filas' para priorizar los productos más repetidos
    # Usamos un exponente mayor (1.4) para que la frecuencia domine el score
    freq = (filas ** 1.4) * rubro_w
    lab  = (titular_f ** 0.25) * 0.15

    if VAGUE_PATTERNS.search(nombre) or len(nombre.strip()) < 3:
        freq *= 0.05

    return freq * (1.0 + len_bonus) + lab


# ---------------------------------------------------------------------------
# Selección con cuotas
# ---------------------------------------------------------------------------

def select_with_quotas_and_caps(agg: pd.DataFrame) -> pd.DataFrame:
    agg = agg.copy()
    agg["score"] = agg.apply(score_row, axis=1)

    picked: list[str] = []
    titular_counts_pick: dict[str, int] = {}
    picked_set: set[str] = set()

    def try_take_row(r: pd.Series, cap: int) -> bool:
        # Clave única: RegSan + Concent Normalizada
        k = (r["reg_san_key"], r["concent_key"])
        if k in picked_set:
            return False
        t = r["titular_mode"]
        if titular_counts_pick.get(t, 0) >= cap:
            return False
        picked.append(k)
        picked_set.add(k)
        titular_counts_pick[t] = titular_counts_pick.get(t, 0) + 1
        return True

    remaining: dict[str, int] = dict(RUBRO_QUOTAS)

    for rubro, quota in RUBRO_QUOTAS.items():
        sub = agg[agg["rubro_mode"] == rubro].sort_values("score", ascending=False)
        taken = 0
        for _, r in sub.iterrows():
            if taken >= quota:
                break
            if try_take_row(r, MAX_PER_TITULAR):
                taken += 1
        remaining[rubro] = quota - taken

    for rubro, short in list(remaining.items()):
        if short <= 0:
            continue
        sub = agg[agg["rubro_mode"] == rubro].sort_values("score", ascending=False)
        for _, r in sub.iterrows():
            if remaining[rubro] <= 0:
                break
            if try_take_row(r, MAX_PER_TITULAR + 20):
                remaining[rubro] -= 1

    deficit = TARGET_N - len(picked)
    if deficit > 0:
        pool = agg.sort_values("score", ascending=False)
        for _, r in pool.iterrows():
            if len(picked) >= TARGET_N:
                break
            try_take_row(r, MAX_PER_TITULAR + 35)

    result = agg.copy()
    # Filtramos por las claves elegidas
    result["_tmp_key"] = list(zip(result["reg_san_key"], result["concent_key"]))
    result = result[result["_tmp_key"].isin(picked)].copy()
    
    order  = {k: i for i, k in enumerate(picked)}
    result["_ord"] = result["_tmp_key"].map(order)
    result = result.sort_values("_ord").drop(columns=["_ord", "_tmp_key"])
    return result


# ---------------------------------------------------------------------------
# Tabla de salida → optimizada para el bot Java
# ---------------------------------------------------------------------------

def build_output_table(sel: pd.DataFrame) -> pd.DataFrame:
    """
    Genera el DataFrame con la columna Query_Bot en posición F (índice 5)
    y Estado en posición G (índice 6), tal como los lee el bot Java:

        row.getCell(5).getStringCellValue()  // Query_Bot
        row.getCell(6).getStringCellValue()  // Estado
    """
    query_bot = sel.apply(
        lambda r: build_query_bot(r["nombre_muestra"], r["Concent"], r["forma_mode"]),
        axis=1
    )

    out = pd.DataFrame({
        "Cod_Prod":      sel["cod_prod"],
        "Nom_Prod":      sel["nombre_muestra"],
        "Concent":       sel["Concent"],
        "Nom_Form_Farm": sel["forma_mode"],
        "Presentac":     sel["presentac_mode"],
        "Query_Bot":     query_bot,          # ← col F (índice 5) para el bot
        "Estado":        "Activo",           # ← col G (índice 6) para filtrar
        "Num_RegSan":    sel["reg_san_mas_comercial"],
        "Nom_Titular":   sel["titular_mode"],
        "Nom_Rubro":     sel["rubro_mode"],
    })
    return out


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def main() -> None:
    print("Cargando catálogo...")
    df  = load_catalog(EXCEL_PATH)
    agg = aggregate_products(df)
    sel = select_with_quotas_and_caps(agg)
    out = build_output_table(sel)

    # Guardar CSV
    out.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")

    # Guardar Excel
    try:
        out.to_excel(OUT_XLSX, index=False)
        xlsx_dest = OUT_XLSX
    except PermissionError:
        alt = OUT_XLSX.replace(".xlsx", "_copia.xlsx")
        out.to_excel(alt, index=False)
        xlsx_dest = alt
        print("ADVERTENCIA: cierra el Excel abierto. Copia guardada en:", alt)

    print(f"\nFilas catálogo:   {len(df)}")
    print(f"Nombres únicos:   {len(agg)}")
    print(f"Seleccionados:    {len(out)}")
    print(f"\nDistribución por rubro:")
    print(out["Nom_Rubro"].value_counts().to_string())
    print(f"\nTitulares únicos: {out['Nom_Titular'].nunique()}")
    print(f"\nEjemplo Query_Bot (primeras 5 filas):")
    print(out[["Nom_Prod", "Concent", "Query_Bot"]].head().to_string(index=False))
    print(f"\nGuardado Excel: {xlsx_dest}")
    print(f"Guardado CSV:   {OUT_CSV}")

    print("\n--- CÓDIGO JAVA PARA LEER ESTE EXCEL (Apache POI) ---")
    print("""
FileInputStream fis = new FileInputStream("productos_seleccionados_1500.xlsx");
Workbook wb = new XSSFWorkbook(fis);
Sheet sheet = wb.getSheetAt(0);

for (Row row : sheet) {
    if (row.getRowNum() == 0) continue;  // saltar cabecera

    String estado = row.getCell(6).getStringCellValue();  // col G
    if (!estado.equalsIgnoreCase("Activo")) continue;

    String queryBot = row.getCell(5).getStringCellValue(); // col F
    # -> queryBot = "EVAKUA PERLAS 2.5 mg" -> úsalo en pruebaEscritura()
    scraperService.pruebaEscritura(queryBot);
}
wb.close();
""")


if __name__ == "__main__":
    main()