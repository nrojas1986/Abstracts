#!/usr/bin/env python3
"""
Script para revisión de texto completo en revisiones sistemáticas/metaanálisis.

Qué hace:
1) Crea una plantilla de extracción (multi-hoja) alineada con el formulario solicitado.
2) Lee artículos en .txt o .pdf y genera una pre-codificación heurística inicial.
3) Exporta resultados a Excel (.xlsx) si openpyxl está disponible; si no, exporta CSV por hoja.

Uso:
  python extraction_full_text_review.py --articles ./articulos --out ./salida
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Tuple


FIELD_GROUPS: Dict[str, List[Tuple[str, str]]] = {
    "SECCION_A_IDENTIFICACION": [
        ("id_interno_estudio", "num"),
        ("autores", "text"),
        ("anio_publicacion", "num"),
        ("pais_region", "text"),
        ("revista_fuente", "text"),
        ("diseno_estudio", "cat"),
        ("contexto_clinico", "cat"),
        ("tipo_documento", "cat"),
        ("clase_farmacologica", "text"),
        ("era_terapeutica", "cat"),
        ("edad_media", "num"),
        ("bmi_basal", "num"),
        ("comorbilidades_relevantes", "text"),
    ],
    "SECCION_B_DEFINICION_FAILURE": [
        ("termino_utilizado", "text"),
        ("definicion_explicita", "bool"),
        ("definicion_implicita", "bool"),
        ("cita_textual_exacta", "longtext"),
        ("incluye_criterios_medibles", "bool"),
    ],
    "SECCION_C_MAGNITUD": [
        ("umbral_perdida_peso_pct", "num"),
        ("cambio_absoluto_peso_kg", "num"),
        ("criterio_bmi", "text"),
        ("comparacion_objetivo_esperado", "bool"),
        ("modelo_binario_vs_continuo", "cat"),
    ],
    "SECCION_D_TIEMPO": [
        ("momento_evaluacion", "text"),
        ("regla_respuesta_temprana", "bool"),
        ("definicion_plateau", "text"),
        ("tiempo_hasta_fracaso", "num"),
    ],
    "SECCION_E_DURABILIDAD": [
        ("definicion_weight_regain", "text"),
        ("umbral_regain_pct", "num"),
        ("relapse_definido_formalmente", "bool"),
        ("fracaso_mantenimiento", "bool"),
        ("discontinuacion_por_perdida_efecto", "bool"),
    ],
    "SECCION_F_REGLAS_DECISION": [
        ("criterio_discontinuar", "text"),
        ("criterio_cambiar_terapia", "text"),
        ("criterio_escalar_dosis", "text"),
        ("uso_terapia_combinada", "bool"),
        ("algoritmo_formal_decision", "bool"),
    ],
    "SECCION_G_MECANISTICOS_MODIFICADORES": [
        ("no_respuesta_biologica", "bool"),
        ("consideracion_adherencia", "bool"),
        ("tolerabilidad_causa_fracaso", "bool"),
        ("optimizacion_dosis_discutida", "bool"),
        ("fenotipo_biologia_considerada", "bool"),
        ("comorbilidades_influyen_definicion", "bool"),
        ("marco_conductual_vs_farmacologico", "cat"),
    ],
    "SECCION_H_MARCO_CONCEPTUAL": [
        ("modelo_fracaso", "cat"),
        ("multidimensional", "bool"),
        ("historicamente_anclado", "bool"),
        ("alineado_terapias_modernas", "bool"),
        ("consistencia_interna_documento", "cat"),
    ],
    "SECCION_I_CALIDAD_METODOLOGICA": [
        ("herramienta_usada", "cat"),
        ("riesgo_global_sesgo", "cat"),
        ("definicion_basada_analisis_primario", "bool"),
        ("umbrales_evidencia_robusta", "bool"),
    ],
    "SECCION_J_NOTAS_SINTESIS": [
        ("supuestos_conceptuales", "longtext"),
        ("ambiguedades_identificadas", "longtext"),
        ("inconsistencias_detectadas", "longtext"),
        ("vacios_terapias_altamente_efectivas", "longtext"),
        ("relevancia_clinica_actual", "cat"),
    ],
}

KEYWORDS = {
    "diseno_estudio": {
        "rct": ["randomized", "randomised", "rct", "double-blind", "placebo-controlled"],
        "observacional": ["cohort", "observational", "registry", "real-world"],
        "guideline": ["guideline", "recommendation", "consensus"],
    },
    "failure_terms": ["failure", "non-response", "nonresponse", "inadequate response", "suboptimal response"],
    "early_response": ["early response", "early non-response", "week 12", "week 16"],
    "plateau": ["plateau", "weight plateau"],
    "regain": ["weight regain", "regain", "relapse"],
    "adherence": ["adherence", "compliance", "persistence"],
    "tolerability": ["adverse event", "tolerability", "side effect"],
}


@dataclass
class ArticleResult:
    article_id: int
    file_name: str
    values: Dict[str, str]


def read_txt(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="ignore")


def read_pdf_pypdf(path: Path) -> str:
    from pypdf import PdfReader  # type: ignore

    reader = PdfReader(str(path))
    chunks: List[str] = []
    for page in reader.pages:
        chunks.append(page.extract_text() or "")
    return "\n".join(chunks)


def read_pdf_pdftotext(path: Path) -> str:
    if shutil.which("pdftotext") is None:
        return ""
    cmd = ["pdftotext", "-layout", str(path), "-"]
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if proc.returncode != 0:
        return ""
    return proc.stdout


def read_article_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".txt":
        return read_txt(path)
    if suffix == ".pdf":
        try:
            text = read_pdf_pypdf(path)
            if text.strip():
                return text
        except Exception:
            pass

        text = read_pdf_pdftotext(path)
        if text.strip():
            return text

        raise RuntimeError(
            f"No se pudo extraer texto de PDF '{path.name}'. "
            "Instala 'pypdf' o la utilidad 'pdftotext', y evita PDFs escaneados sin OCR."
        )

    raise ValueError(f"Formato no soportado: {path.name}. Use .txt o .pdf")


def first_match(pattern: str, text: str) -> str:
    m = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
    return m.group(1).strip() if m else ""


def bool_from_keywords(text: str, kws: List[str]) -> str:
    t = text.lower()
    return "Sí" if any(k.lower() in t for k in kws) else "No"


def detect_study_design(text: str) -> str:
    t = text.lower()
    for label, kws in KEYWORDS["diseno_estudio"].items():
        if any(k in t for k in kws):
            return label.upper()
    return "No identificado"


def extract_percentage_threshold(text: str) -> str:
    patterns = [
        r"(?:<|<=|less than)\s*(\d+(?:\.\d+)?)\s*%",
        r"(\d+(?:\.\d+)?)\s*%\s*(?:weight\s*loss|body\s*weight\s*loss)",
    ]
    for p in patterns:
        m = re.search(p, text, flags=re.IGNORECASE)
        if m:
            return m.group(1)
    return ""


def extract_timepoint(text: str) -> str:
    m = re.search(r"(\d+)\s*(weeks|week|months|month)", text, flags=re.IGNORECASE)
    return f"{m.group(1)} {m.group(2)}" if m else ""


def extract_failure_quote(text: str) -> str:
    sentences = re.split(r"(?<=[.!?])\s+", text)
    for s in sentences:
        low = s.lower()
        if any(term in low for term in KEYWORDS["failure_terms"]):
            return s.strip()[:1000]
    return ""


def evaluate_article(article_id: int, path: Path) -> ArticleResult:
    txt = read_article_text(path)

    vals: Dict[str, str] = {
        "id_interno_estudio": str(article_id),
        "autores": first_match(r"^([A-Z][A-Za-z\-]+\s+et\s+al\.?)(?:\n|$)", txt),
        "anio_publicacion": first_match(r"\b(19\d{2}|20\d{2})\b", txt),
        "pais_region": "",
        "revista_fuente": "",
        "diseno_estudio": detect_study_design(txt),
        "contexto_clinico": "Real-world" if "real-world" in txt.lower() else "No especificado",
        "tipo_documento": "Guideline/Consensus" if "guideline" in txt.lower() or "consensus" in txt.lower() else "Empírico",
        "clase_farmacologica": "GLP-1/dual agonist" if "glp-1" in txt.lower() or "agonist" in txt.lower() else "",
        "era_terapeutica": "Alta eficacia contemporánea" if "semaglutide" in txt.lower() or "tirzepatide" in txt.lower() else "No especificada",
        "edad_media": first_match(r"mean\s+age[^\d]{0,15}(\d+(?:\.\d+)?)", txt),
        "bmi_basal": first_match(r"baseline\s+bmi[^\d]{0,15}(\d+(?:\.\d+)?)", txt),
        "comorbilidades_relevantes": "DM2" if "type 2 diabetes" in txt.lower() or "dm2" in txt.lower() else "",
        "termino_utilizado": next((k for k in KEYWORDS["failure_terms"] if k in txt.lower()), ""),
        "definicion_explicita": "Sí" if re.search(r"defined\s+as", txt, flags=re.IGNORECASE) else "No",
        "definicion_implicita": "Sí" if "failure" in txt.lower() else "No",
        "cita_textual_exacta": extract_failure_quote(txt),
        "incluye_criterios_medibles": "Sí" if "%" in txt or "kg" in txt.lower() else "No",
        "umbral_perdida_peso_pct": extract_percentage_threshold(txt),
        "cambio_absoluto_peso_kg": first_match(r"(\d+(?:\.\d+)?)\s*kg", txt),
        "criterio_bmi": "Sí" if "bmi" in txt.lower() else "",
        "comparacion_objetivo_esperado": bool_from_keywords(txt, ["target", "goal", "expected"]),
        "modelo_binario_vs_continuo": "Binario" if "responder" in txt.lower() or "non-responder" in txt.lower() else "Escalar",
        "momento_evaluacion": extract_timepoint(txt),
        "regla_respuesta_temprana": bool_from_keywords(txt, KEYWORDS["early_response"]),
        "definicion_plateau": "Mencionado" if bool_from_keywords(txt, KEYWORDS["plateau"]) == "Sí" else "",
        "tiempo_hasta_fracaso": first_match(r"failure[^\d]{0,20}(\d+)\s*(?:weeks|months)", txt),
        "definicion_weight_regain": "Mencionado" if bool_from_keywords(txt, KEYWORDS["regain"]) == "Sí" else "",
        "umbral_regain_pct": first_match(r"regain[^\d]{0,20}(\d+(?:\.\d+)?)\s*%", txt),
        "relapse_definido_formalmente": "Sí" if "relapse" in txt.lower() and "defined" in txt.lower() else "No",
        "fracaso_mantenimiento": bool_from_keywords(txt, ["maintenance failure", "failure to maintain"]),
        "discontinuacion_por_perdida_efecto": bool_from_keywords(txt, ["discontinued due to lack of efficacy", "loss of effect"]),
        "criterio_discontinuar": "",
        "criterio_cambiar_terapia": "",
        "criterio_escalar_dosis": "",
        "uso_terapia_combinada": bool_from_keywords(txt, ["combination therapy", "add-on"]),
        "algoritmo_formal_decision": bool_from_keywords(txt, ["algorithm", "decision tree"]),
        "no_respuesta_biologica": bool_from_keywords(txt, ["biological non-response", "pharmacodynamic"]),
        "consideracion_adherencia": bool_from_keywords(txt, KEYWORDS["adherence"]),
        "tolerabilidad_causa_fracaso": bool_from_keywords(txt, KEYWORDS["tolerability"]),
        "optimizacion_dosis_discutida": bool_from_keywords(txt, ["dose optimization", "dose escalation"]),
        "fenotipo_biologia_considerada": bool_from_keywords(txt, ["phenotype", "biomarker"]),
        "comorbilidades_influyen_definicion": bool_from_keywords(txt, ["comorbidity", "diabetes", "sleep apnea"]),
        "marco_conductual_vs_farmacologico": "Farmacológico" if "pharmac" in txt.lower() else "Conductual/No claro",
        "modelo_fracaso": "Composite" if all(x in txt.lower() for x in ["early", "plateau", "regain"]) else "Binary/No claro",
        "multidimensional": "Sí" if sum(1 for k in ["early", "plateau", "regain"] if k in txt.lower()) >= 2 else "No",
        "historicamente_anclado": bool_from_keywords(txt, ["5%", "fda"]),
        "alineado_terapias_modernas": bool_from_keywords(txt, ["semaglutide", "tirzepatide", "high efficacy"]),
        "consistencia_interna_documento": "Media",
        "herramienta_usada": "RoB2" if "rob2" in txt.lower() else ("ROBINS-I" if "robins-i" in txt.lower() else "N/A"),
        "riesgo_global_sesgo": "No reportado",
        "definicion_basada_analisis_primario": bool_from_keywords(txt, ["primary analysis", "primary endpoint"]),
        "umbrales_evidencia_robusta": bool_from_keywords(txt, ["meta-analysis", "systematic review", "high certainty"]),
        "supuestos_conceptuales": "",
        "ambiguedades_identificadas": "",
        "inconsistencias_detectadas": "",
        "vacios_terapias_altamente_efectivas": "",
        "relevancia_clinica_actual": "Media",
    }
    return ArticleResult(article_id=article_id, file_name=path.name, values=vals)


def build_rows(results: List[ArticleResult]) -> List[Dict[str, str]]:
    flat_fields = [field for fields in FIELD_GROUPS.values() for field, _ in fields]
    rows: List[Dict[str, str]] = []
    for r in results:
        row = {"archivo": r.file_name}
        for f in flat_fields:
            row[f] = r.values.get(f, "")
        rows.append(row)
    return rows


def write_csv(path: Path, rows: List[Dict[str, str]]) -> None:
    if not rows:
        return
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


def export_excel_or_csv(outdir: Path, rows: List[Dict[str, str]]) -> None:
    outdir.mkdir(parents=True, exist_ok=True)
    data_extraction = outdir / "data_extraction.xlsx"
    try:
        from openpyxl import Workbook  # type: ignore

        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Data extraction"
        headers = list(rows[0].keys()) if rows else ["archivo"]
        ws1.append(headers)
        for row in rows:
            ws1.append([row.get(h, "") for h in headers])

        ws2 = wb.create_sheet("Coding domains")
        ws2.append(["dominio", "campo", "tipo"])
        for domain, items in FIELD_GROUPS.items():
            for field, typ in items:
                ws2.append([domain, field, typ])

        ws3 = wb.create_sheet("Taxonomy classification")
        ws3.append(["archivo", "modelo_fracaso", "multidimensional", "alineado_terapias_modernas"])
        for row in rows:
            ws3.append([
                row.get("archivo", ""),
                row.get("modelo_fracaso", ""),
                row.get("multidimensional", ""),
                row.get("alineado_terapias_modernas", ""),
            ])

        ws4 = wb.create_sheet("Risk of bias summary")
        ws4.append(["archivo", "herramienta_usada", "riesgo_global_sesgo", "definicion_basada_analisis_primario", "umbrales_evidencia_robusta"])
        for row in rows:
            ws4.append([
                row.get("archivo", ""),
                row.get("herramienta_usada", ""),
                row.get("riesgo_global_sesgo", ""),
                row.get("definicion_basada_analisis_primario", ""),
                row.get("umbrales_evidencia_robusta", ""),
            ])

        wb.save(data_extraction)
        print(f"[OK] Excel generado: {data_extraction}")
    except Exception as exc:
        print(f"[WARN] No se pudo generar XLSX ({exc}). Exportando CSVs...")
        write_csv(outdir / "sheet1_data_extraction.csv", rows)

        coding_rows = []
        for domain, items in FIELD_GROUPS.items():
            for field, typ in items:
                coding_rows.append({"dominio": domain, "campo": field, "tipo": typ})
        write_csv(outdir / "sheet2_coding_domains.csv", coding_rows)

        tax_rows = [{
            "archivo": r.get("archivo", ""),
            "modelo_fracaso": r.get("modelo_fracaso", ""),
            "multidimensional": r.get("multidimensional", ""),
            "alineado_terapias_modernas": r.get("alineado_terapias_modernas", ""),
        } for r in rows]
        write_csv(outdir / "sheet3_taxonomy_classification.csv", tax_rows)

        rob_rows = [{
            "archivo": r.get("archivo", ""),
            "herramienta_usada": r.get("herramienta_usada", ""),
            "riesgo_global_sesgo": r.get("riesgo_global_sesgo", ""),
            "definicion_basada_analisis_primario": r.get("definicion_basada_analisis_primario", ""),
            "umbrales_evidencia_robusta": r.get("umbrales_evidencia_robusta", ""),
        } for r in rows]
        write_csv(outdir / "sheet4_risk_of_bias_summary.csv", rob_rows)


def main() -> None:
    p = argparse.ArgumentParser(description="Extracción estructurada para full-text review")
    p.add_argument("--articles", type=Path, required=True, help="Carpeta con artículos (.pdf y/o .txt)")
    p.add_argument("--out", type=Path, default=Path("output_extraction"), help="Carpeta de salida")
    p.add_argument("--json", action="store_true", help="También exporta JSON con resultados")
    args = p.parse_args()

    files = sorted(list(args.articles.glob("*.pdf")) + list(args.articles.glob("*.txt")))
    if not files:
        raise SystemExit("No se encontraron archivos .pdf o .txt en --articles")

    results: List[ArticleResult] = []
    for i, f in enumerate(files, start=1):
        try:
            results.append(evaluate_article(i, f))
        except Exception as exc:
            print(f"[WARN] Se omitió {f.name}: {exc}")

    if not results:
        raise SystemExit("No se pudo procesar ningún archivo. Revisa extracción de texto en PDFs.")

    rows = build_rows(results)
    export_excel_or_csv(args.out, rows)

    if args.json:
        args.out.mkdir(parents=True, exist_ok=True)
        payload = [dict(article_id=r.article_id, file_name=r.file_name, values=r.values) for r in results]
        (args.out / "results.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[OK] JSON generado: {args.out / 'results.json'}")


if __name__ == "__main__":
    main()
