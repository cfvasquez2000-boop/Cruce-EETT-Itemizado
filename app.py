import io
import re
import pandas as pd
import streamlit as st
import pdfplumber

st.set_page_config(page_title="Cruce Itemizado + EETT", layout="wide")
st.title("Cruce automático: Itemizado (Excel) + EETT (PDF)")
st.write("Sube tu **Excel** y tu **PDF**. La app genera un Excel con Resumen EETT, Proveedores, Página, Urgencia y Motivo.")

WBS_RE = re.compile(r"^\s*(\d+(?:\.\d+)+|\d+\.)\s*$")
LINE_WBS_RE = re.compile(r"^\s*(\d+(?:\.\d+)+|\d+\.)\s+(.+)$")

def detect_table_start(df: pd.DataFrame) -> int:
    for i in range(min(120, len(df))):
        row = df.iloc[i].astype(str).str.lower().tolist()
        if any("item" in c and "eett" in c for c in row) and any("partidas" in c for c in row):
            return i
    return 0

def normalize_wbs(x: str) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    if s.lower() == "nan":
        return ""
    if re.fullmatch(r"\d+", s):
        return s + "."
    return s

def parse_eett_pdf(pdf_bytes: bytes):
    sections = {}
    current_wbs = None

    def add_line(wbs, page_no, line):
        if not wbs:
            return
        if wbs not in sections:
            sections[wbs] = {"text": [], "pages": set(), "providers": set()}
        sections[wbs]["pages"].add(page_no)
        sections[wbs]["text"].append(line)

        prov_hits = re.findall(
            r"(marca|modelo|fabricante|proveedor)\s*[:\-]\s*([A-Za-z0-9ÁÉÍÓÚÑÜáéíóúñü\.\-\/\s]{2,80})",
            line, flags=re.IGNORECASE
        )
        for _, v in prov_hits:
            v = v.strip().strip(".")
            if len(v) >= 2:
                sections[wbs]["providers"].add(v)

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for idx, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            for raw_line in text.splitlines():
                line = raw_line.strip()
                if not line:
                    continue
                m = LINE_WBS_RE.match(line)
                if m:
                    current_wbs = normalize_wbs(m.group(1))
                    title = m.group(2).strip()
                    add_line(current_wbs, idx, title)
                    continue
                add_line(current_wbs, idx, line)

    out = {}
    for wbs, data in sections.items():
        full_text = " ".join(data["text"]).strip()
        words = full_text.split()
        summary = " ".join(words[:90]).strip()
        if len(words) > 90:
            summary += "…"
        score = 0
        reason_parts = []
        patterns = [
            (r"\b(importad|plazo de entrega|lead time|fabricaci[oó]n|a medida)\b", "Importación / fabricación / plazos"),
            (r"\b(certificaci[oó]n|ensayo|norma|iso|nfpa|ul|fm approved)\b", "Certificación / normativa"),
            (r"\b(exclusiv|proveedor\s+único|únic[oa]|solo\s+marca|marca\s+obligatoria)\b", "Proveedor específico / cerrado"),
            (r"\b(puesta en marcha|servicio t[eé]cnico|autorizad[oa])\b", "Requiere ST / puesta en marcha"),
        ]
        for pat, why in patterns:
            if re.search(pat, full_text, flags=re.IGNORECASE):
                score += 1
                reason_parts.append(why)

        if score >= 3:
            urgency = "Alta"
        elif score == 2:
            urgency = "Media"
        else:
            urgency = "Baja"

        reason = "; ".join(dict.fromkeys(reason_parts)) if reason_parts else "Sin indicador especial"

        out[wbs] = {
            "summary": summary if summary else "No encontrado",
            "pages": sorted(list(data["pages"])) if data["pages"] else [],
            "providers": sorted(list(data["providers"])) if data["providers"] else [],
            "urgency": urgency,
            "reason": reason,
        }
    return out

def build_output_excel(item_df: pd.DataFrame, eett_map: dict) -> bytes:
    df = item_df.copy()

    col_item = "ITEM EETT"

    new_cols = [
        "Resumen EETT",
        "Proveedor(es) según EETT",
        "Página EETT",
        "Urgencia de cotización",
        "Motivo urgencia / Observación",
    ]
    for c in new_cols:
        if c not in df.columns:
            df[c] = ""

    def fmt_pages(pages):
        return ", ".join(str(p) for p in pages) if pages else "No encontrado"

    for i in range(len(df)):
        wbs = normalize_wbs(df.at[i, col_item]) if col_item in df.columns else ""
        if not wbs:
            continue

        hit = eett_map.get(wbs)
        if not hit:
            df.at[i, "Resumen EETT"] = "No encontrado"
            df.at[i, "Proveedor(es) según EETT"] = "No encontrado"
            df.at[i, "Página EETT"] = "No encontrado"
            df.at[i, "Urgencia de cotización"] = "No encontrado"
            df.at[i, "Motivo urgencia / Observación"] = "No encontrado"
            continue

        df.at[i, "Resumen EETT"] = hit["summary"] or "No encontrado"
        df.at[i, "Proveedor(es) según EETT"] = ", ".join(hit["providers"]) if hit["providers"] else "No encontrado"
        df.at[i, "Página EETT"] = fmt_pages(hit["pages"])
        df.at[i, "Urgencia de cotización"] = hit["urgency"] or "No encontrado"
        df.at[i, "Motivo urgencia / Observación"] = hit["reason"] or "No encontrado"

    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Itemizado + EETT")
    return bio.getvalue()

col1, col2 = st.columns(2)
with col1:
    excel_file = st.file_uploader("Sube el Excel del itemizado", type=["xlsx"])
with col2:
    pdf_file = st.file_uploader("Sube el PDF de EETT", type=["pdf"])

run = st.button("Procesar y generar Excel", type="primary", disabled=not (excel_file and pdf_file))

if run:
    with st.spinner("Leyendo Excel…"):
        raw_df = pd.read_excel(excel_file, sheet_name=0, header=None)
        start_row = detect_table_start(raw_df)
        item_df = pd.read_excel(excel_file, sheet_name=0, header=start_row).dropna(how="all")

    with st.spinner("Leyendo PDF y armando mapa por WBS…"):
        eett_map = parse_eett_pdf(pdf_file.read())

    with st.spinner("Generando archivo…"):
        out_bytes = build_output_excel(item_df, eett_map)

    st.success("Listo. Descarga el Excel resultante.")
    st.download_button(
        "Descargar Excel cruzado",
        data=out_bytes,
        file_name="Itemizado_con_EETT.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
