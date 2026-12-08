import io
import hashlib
import re

import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from extractor import extract, COLS

st.set_page_config(page_title="PDF a Excel", page_icon="📄", layout="wide")

CORE = ["ISBN / Código", "Descripción", "Cantidad"]
OPTIONAL = [
    "Editorial", "Unidad", "Código de barras", "Código interno",
    "Precio unitario", "Descuento %", "Descuento importe", "Importe",
    "Impuesto", "Moneda",
]
NUMERIC = {"Cantidad", "Precio unitario", "Descuento %", "Descuento importe", "Importe", "Impuesto"}
CODES = {"ISBN / Código", "Código de barras", "Código interno"}


def nonempty(s):
    return s.notna() & s.astype("string").str.strip().ne("").fillna(False)


def clean_materials(items):
    """Keep business fields only; omit completely empty and redundant columns."""
    d = items.reindex(columns=COLS).copy()
    primary = d["Código"].astype("string").where(nonempty(d["Código"]), d["ISBN"].astype("string"))
    primary = primary.where(nonempty(primary), d["Código de barras"].astype("string"))
    d["ISBN / Código"] = primary
    # A barcode or internal code is useful only when it adds information.
    for c in ("Código de barras", "Código interno"):
        values = d[c].astype("string").str.strip()
        different = values.ne(primary.str.strip()).fillna(True)
        d[c] = values.where(different & nonempty(values))
    for c in CORE + OPTIONAL:
        if c in NUMERIC:
            d[c] = pd.to_numeric(d[c], errors="coerce").astype(float)
        else:
            d[c] = d[c].astype("string").str.strip()
            d[c] = d[c].mask(d[c].str.lower().isin(["", "null", "none", "nan"]))
    return d[CORE + [c for c in OPTIONAL if nonempty(d[c]).any()]].reset_index(drop=True)


def sheet_name(filename, used):
    name = re.sub(r"(?i)\.pdf$", "", filename)
    name = re.sub(r"[\[\]:*?/\\]", "_", name).strip().strip("'").strip() or "Materiales"
    base = name[:31].rstrip("'") or "Materiales"
    name = base
    i = 2
    while name.casefold() in used:
        suffix = f" ({i})"
        name = base[:31-len(suffix)] + suffix
        i += 1
    used.add(name.casefold())
    return name


def excel_bytes(documents):
    stream = io.BytesIO()
    used = set()
    with pd.ExcelWriter(stream, engine="openpyxl") as writer:
        for filename, items in documents:
            name = "Materiales" if len(documents) == 1 else sheet_name(filename, used)
            items.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.fill = PatternFill("solid", fgColor="25364B")
                c.font = Font(color="FFFFFF", bold=True)
            for idx, title in enumerate(items.columns, 1):
                width = max(14, len(title)+3)
                for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
                    c = row[0]
                    if isinstance(c.value, str):
                        c.data_type = "s"
                    if title in CODES:
                        c.number_format = "@"
                    elif title in NUMERIC - {"Cantidad"}:
                        c.number_format = "#,##0.00"
                    elif title == "Cantidad":
                        c.number_format = "#,##0.##"
                    width = max(width, min(75, len(str(c.value or ""))+2))
                ws.column_dimensions[get_column_letter(idx)].width = min(75, width)
    return stream.getvalue()


st.title("PDF a Excel")
st.caption("Convierte facturas y órdenes de compra en listas de materiales.")

files = st.file_uploader(
    "Selecciona tus archivos PDF",
    type=["pdf"],
    accept_multiple_files=True,
)
if not files:
    st.info("Carga uno o varios PDF para comenzar.")
    st.caption("Los documentos se procesan en el servidor de la aplicación. No cargues información confidencial sin autorización.")
    st.stop()

blobs = [(f.name, f.getvalue()) for f in files]
key = tuple((name, hashlib.sha256(data).hexdigest()) for name, data in blobs)

if st.button("Extraer materiales", type="primary"):
    st.session_state.pop("simple_result", None)
    results = []
    progress = st.progress(0, text="Procesando documentos…")
    for i, (name, data) in enumerate(blobs):
        try:
            items, logs, _ = extract(data, name, ocr="auto", lang="spa+eng")
            warnings = []
            for row in logs.to_dict("records"):
                if row.get("Observación") or row.get("Partidas", 0) == 0:
                    warnings.append(f"Página {row.get('Página', '?')}: revisar si faltan materiales o datos.")
            flagged = int(items["Alertas"].fillna("").ne("").sum())
            results.append({
                "name": name, "items": clean_materials(items),
                "warnings": warnings, "flagged": flagged, "error": False,
            })
        except Exception:
            results.append({
                "name": name, "items": pd.DataFrame(columns=CORE),
                "warnings": ["No se pudo leer este documento. Comprueba que el PDF sea válido y no esté protegido."],
                "flagged": 0, "error": True,
            })
        progress.progress((i+1)/len(blobs), text=f"Procesando documentos: {i+1} de {len(blobs)}")
    progress.empty()
    st.session_state["simple_result"] = (key, results)
    st.session_state["simple_run"] = st.session_state.get("simple_run", 0)+1

result = st.session_state.get("simple_result")
if not result or result[0] != key:
    st.stop()

results = result[1]
count = sum(len(r["items"]) for r in results)
pieces = sum(r["items"]["Cantidad"].sum() for r in results)
a, b, c = st.columns(3)
a.metric("Documentos", len(results))
b.metric("Partidas", count)
c.metric("Piezas", f"{pieces:,.2f}".rstrip("0").rstrip("."))

needs_review = any(r["warnings"] or r["flagged"] or r["items"].empty for r in results)
if needs_review:
    st.warning("Algunos datos necesitan revisión. Compara los materiales con el PDF antes de descargar.")
    with st.expander("Ver observaciones"):
        for r in results:
            if r["warnings"] or r["flagged"] or r["items"].empty:
                st.markdown("**"+r["name"]+"**")
                if r["flagged"]:
                    st.write(f"{r['flagged']} partidas requieren comprobar códigos, cantidades o importes.")
                for warning in r["warnings"]:
                    st.write(warning)
                if r["items"].empty and not r["error"]:
                    st.write("No se encontraron materiales.")
else:
    st.success("Extracción terminada. Revisa la tabla antes de descargar.")

st.subheader("Materiales")
st.caption("Puedes corregir las celdas, agregar filas o eliminar partidas antes de exportar.")

documents = []
run = st.session_state["simple_run"]
containers = st.tabs([r["name"] for r in results]) if len(results)>1 else [st.container()]
for i, (r, area) in enumerate(zip(results, containers)):
    with area:
        if r["error"]:
            st.error("No se pudo procesar este archivo.")
            continue
        if r["items"].empty:
            st.info("No se encontraron materiales automáticamente. Puedes añadirlos manualmente.")
        edited = st.data_editor(
            r["items"], hide_index=True, use_container_width=True,
            num_rows="dynamic", key=f"materials_{run}_{i}",
            column_config={c: st.column_config.TextColumn(c) for c in CODES if c in r["items"]},
        )
        documents.append((r["name"], edited))

if documents:
    if len(documents)>1:
        st.caption("El Excel tendrá una hoja por documento para no mezclar pedidos ni facturas.")
    st.download_button(
        "Descargar Excel", excel_bytes(documents),
        file_name="materiales.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
