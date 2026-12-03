import re
import shutil
from datetime import datetime
from typing import List, Optional
from pathlib import Path

from fastapi import FastAPI, File, Form, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field

# Librerías para Excel real (.xlsx) y lectura de PDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from pypdf import PdfReader

# ==============================================================================
# CONFIGURACIÓN DE RUTAS REALES (ONEDRIVE LOCAL / CARPETA EN TU COMPUTADORA)
# ==============================================================================
# Cambia esta ruta por la carpeta real de tu OneDrive corporativo sincronizado en tu PC:
# Ejemplo Windows: r"C:\Users\TuUsuario\OneDrive - Calidda\ComExterna_2026"
BASE_ONEDRIVE_DIR = Path("./Calidda_OneDrive_ComExterna_2026").resolve()
EXCEL_MASTER_PATH = BASE_ONEDRIVE_DIR / "Excel_Maestro_SAP_Calidda_2026.xlsx"

# Crear carpeta raíz si no existe
BASE_ONEDRIVE_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(
    title="Cálidda Agent API - Gestión Presupuestal y Documental",
    description=(
        "API Backend para el Agente IA de Comunicación Externa y Reputación. "
        "Permite subir documentos PDF, clasificarlos, ordenarlos en carpetas reales de OneDrive, "
        "actualizar el Excel Maestro (.xlsx) y consultar estados por RUC desde Copilot Studio o Web."
    ),
    version="1.0.0"
)

# Habilitar CORS para conexiones externas
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ==============================================================================
# MODELOS DE DATOS (PYDANTIC - IDEAL PARA COPILOT STUDIO ACTIONS)
# ==============================================================================
class BudgetConfig(BaseModel):
    initial_budget: float = Field(250000.0, description="Presupuesto Inicio de Año (S/)")
    transfers: float = Field(35000.0, description="Traslados Presupuestales (S/)")

class RecordCreate(BaseModel):
    category: str = Field(..., example="Prensa y Medios")
    ruc: str = Field(..., min_length=11, max_length=11, example="20512348901")
    provider: str = Field(..., example="Agencia Impulso Comunicaciones S.A.C.")
    concept: str = Field(..., example="Campaña Reputación Q4")
    description: str = Field(..., example="Difusión en medios digitales y prensa")
    currency: str = Field("S/", example="S/")
    amount: float = Field(..., gt=0, example=16500.0)
    sap_status: str = Field("Por comprometer", description="Por comprometer | Comprometido | Liberado | Anulado")
    process_status: str = Field("Cotización Recibida")
    observations: Optional[str] = Field("-")
    solped_num: Optional[str] = Field("")
    solped_date: Optional[str] = Field("")
    cm_num: Optional[str] = Field("")
    cm_start: Optional[str] = Field("")
    cm_end: Optional[str] = Field("")
    oe_num: Optional[str] = Field("")
    oe_date: Optional[str] = Field("")
    hes_num: Optional[str] = Field("")
    hes_date: Optional[str] = Field("")
    manager: Optional[str] = Field("Jefatura Comunicación Externa")
    file_name: Optional[str] = Field("Documento.pdf")

class AgentQuery(BaseModel):
    prompt: str = Field(..., description="Pregunta del usuario o RUC de 11 dígitos en Teams / Web")

# ==============================================================================
# GESTIÓN DEL ARCHIVO EXCEL MAESTRO REAL (.XLSX)
# ==============================================================================
EXCEL_HEADERS = [
    "ID", "Categoría", "RUC", "Proveedor", "Concepto", "Descripción",
    "Moneda", "Monto", "Estatus del SAP", "Estatus del Proceso", "Observación",
    "SOLPED", "Fecha SOLPED", "CM", "Inicio CM", "Final CM",
    "OE", "Fecha OE", "HES", "Fecha HES", "Jefe Solicitante", "Ruta OneDrive"
]

def init_excel_file():
    """Crea el archivo Excel Maestro real con formato corporativo Cálidda si no existe."""
    if EXCEL_MASTER_PATH.exists():
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Excel_Maestro_SAP"

    # Escribir encabezados con estilo corporativo azul Cálidda
    header_fill = PatternFill(start_color="003A70", end_color="003A70", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)

    ws.append(EXCEL_HEADERS)
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(EXCEL_MASTER_PATH)

def read_all_records_from_excel() -> List[dict]:
    """Lee todas las filas registradas en el Excel Maestro real."""
    init_excel_file()
    wb = openpyxl.load_workbook(EXCEL_MASTER_PATH, data_only=True)
    ws = wb["Excel_Maestro_SAP"]

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        records.append({
            "id": row[0],
            "category": row[1] or "",
            "ruc": str(row[2] or ""),
            "provider": row[3] or "",
            "concept": row[4] or "",
            "description": row[5] or "",
            "currency": row[6] or "S/",
            "amount": float(row[7] or 0.0),
            "sapStatus": row[8] or "Por comprometer",
            "processStatus": row[9] or "",
            "observations": row[10] or "-",
            "solpedNum": str(row[11] or ""),
            "solpedDate": str(row[12] or ""),
            "cmNum": str(row[13] or ""),
            "cmStart": str(row[14] or ""),
            "cmEnd": str(row[15] or ""),
            "oeNum": str(row[16] or ""),
            "oeDate": str(row[17] or ""),
            "hesNum": str(row[18] or ""),
            "hesDate": str(row[19] or ""),
            "manager": row[20] or "",
            "oneDrivePath": row[21] or ""
        })
    return list(reversed(records))  # Más recientes primero

def append_record_to_excel(rec: dict) -> dict:
    """Agrega una fila nueva al Excel Maestro real (.xlsx)."""
    init_excel_file()
    wb = openpyxl.load_workbook(EXCEL_MASTER_PATH)
    ws = wb["Excel_Maestro_SAP"]

    new_id = int(datetime.now().timestamp() * 1000)
    rec["id"] = new_id

    row_values = [
        rec["id"], rec["category"], rec["ruc"], rec["provider"], rec["concept"],
        rec["description"], rec["currency"], rec["amount"], rec["sapStatus"],
        rec["processStatus"], rec["observations"], rec["solpedNum"], rec["solpedDate"],
        rec["cmNum"], rec["cmStart"], rec["cmEnd"], rec["oeNum"], rec["oeDate"],
        rec["hesNum"], rec["hesDate"], rec["manager"], rec["oneDrivePath"]
    ]
    ws.append(row_values)
    wb.save(EXCEL_MASTER_PATH)
    return rec

# ==============================================================================
# EXTRACTOR INTELIGENTE DE PDF (MOTOR DE CLASIFICACIÓN DOCUMENTAL)
# ==============================================================================
def extract_metadata_from_pdf(file_path: Path, original_filename: str) -> dict:
    """
    Lee el texto real de un PDF (si tiene capa de texto) y detecta automáticamente:
    - Tipo de documento (Cotización, SOLPED, CM, OE, HES)
    - RUC de 11 dígitos (empezando con 10 o 20)
    - Códigos SAP (SOLPED 100..., CM 460..., OE 450..., HES 500...)
    - Monto referencial
    """
    extracted_text = ""
    try:
        reader = PdfReader(str(file_path))
        for page in reader.pages[:3]:  # Analizar primeras 3 páginas
            extracted_text += (page.extract_text() or "") + "\n"
    except Exception:
        extracted_text = ""

    combined = f"{original_filename}\n{extracted_text}"
    lower = combined.lower()

    # 1. Detectar tipo de documento
    doc_type = "Cotización"
    sap_status = "Por comprometer"
    process_status = "Cotización Recibida"

    if "hes" in lower or "hoja de entrada" in lower:
        doc_type = "HES"
        sap_status = "Liberado"
        process_status = "HES Emitida"
    elif "4600" in lower or "contrato marco" in lower or re.search(r"\bcm\b", lower):
        doc_type = "CM"
        sap_status = "Comprometido"
        process_status = "En Ejecución (OE/OC)"
    elif "4500" in lower or "orden de ejecucion" in lower or "orden de ejecución" in lower:
        doc_type = "OE"
        sap_status = "Comprometido"
        process_status = "En Ejecución (OE/OC)"
    elif "1004" in lower or "solped" in lower:
        doc_type = "SOLPED"
        sap_status = "Comprometido"
        process_status = "En Aprobación Compras"

    # 2. Buscar RUC peruano (11 dígitos que empiezan con 20 o 10)
    ruc_match = re.search(r"\b(20\d{9}|10\d{9})\b", combined)
    detected_ruc = ruc_match.group(1) if ruc_match else "20512348901"

    # 3. Buscar códigos SAP específicos
    solped_match = re.search(r"\b(100\d{5})\b", combined)
    cm_match = re.search(r"\b(4600\d{6})\b", combined)
    oe_match = re.search(r"\b(4500\d{5})\b", combined)
    hes_match = re.search(r"\b(5000\d{4})\b", combined)

    # 4. Buscar monto numérico
    amount_match = re.search(r"(?:S/|USD|\$)\s?([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{2})?)", combined)
    detected_amount = float(amount_match.group(1).replace(",", "")) if amount_match else 0.0

    return {
        "detectedDocType": doc_type,
        "ruc": detected_ruc,
        "sapStatus": sap_status,
        "processStatus": process_status,
        "solpedNum": solped_match.group(1) if solped_match else "",
        "cmNum": cm_match.group(1) if cm_match else "",
        "oeNum": oe_match.group(1) if oe_match else "",
        "hesNum": hes_match.group(1) if hes_match else "",
        "amount": detected_amount
    }

# ==============================================================================
# ENDPOINTS REST API (PARA COPILOT STUDIO / POWER AUTOMATE / WEB)
# ==============================================================================

@app.get("/", tags=["Estado"])
def health_check():
    return {
        "status": "online",
        "service": "Cálidda Agent Backend",
        "onedrive_folder": str(BASE_ONEDRIVE_DIR),
        "excel_file": str(EXCEL_MASTER_PATH)
    }

@app.post("/api/upload-and-classify", tags=["Documentos & OneDrive"])
async def upload_and_classify_document(
    file: UploadFile = File(...),
    category: str = Form("Prensa y Medios"),
    provider: str = Form("Proveedor por Validar"),
    concept: str = Form("Servicio Comunicación Externa"),
    description: str = Form("Documento subido vía Agente IA"),
    currency: str = Form("S/"),
    amount: Optional[float] = Form(None),
    ruc: Optional[str] = Form(None),
    sap_status: Optional[str] = Form(None),
    observations: str = Form("-"),
    manager: str = Form("Jefatura Comunicación Externa")
):
    """
    Recibe un archivo real (PDF/DOCX), extrae sus metadatos SAP con IA,
    lo guarda físicamente ordenado en la carpeta de OneDrive y lo registra en el Excel Maestro.
    """
    try:
        temp_path = BASE_ONEDRIVE_DIR / f"_temp_{file.filename}"
        with open(temp_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)

        ai_data = extract_metadata_from_pdf(temp_path, file.filename)

        final_ruc = ruc if (ruc and len(ruc) == 11) else ai_data["ruc"]
        final_amount = amount if (amount is not None and amount > 0) else ai_data["amount"]
        final_sap = sap_status or ai_data["sapStatus"]

        # Construir carpeta ordenada en OneDrive: /2026/<Categoría>/<RUC_Proveedor>/
        safe_cat = re.sub(r"[^a-zA-Z0-9_-]", "_", category)
        safe_prov = re.sub(r"[^a-zA-Z0-9_-]", "_", provider[:25])
        target_folder = BASE_ONEDRIVE_DIR / "2026" / safe_cat / f"{final_ruc}_{safe_prov}"
        target_folder.mkdir(parents=True, exist_ok=True)

        final_file_path = target_folder / file.filename
        shutil.move(str(temp_path), str(final_file_path))

        today_str = datetime.now().strftime("%Y-%m-%d")
        record = {
            "category": category,
            "ruc": final_ruc,
            "provider": provider,
            "concept": concept,
            "description": description,
            "currency": currency,
            "amount": final_amount,
            "sapStatus": final_sap,
            "processStatus": ai_data["processStatus"],
            "observations": observations,
            "solpedNum": ai_data["solpedNum"],
            "solpedDate": today_str if ai_data["solpedNum"] else "",
            "cmNum": ai_data["cmNum"],
            "cmStart": today_str if ai_data["cmNum"] else "",
            "cmEnd": "2026-12-31" if ai_data["cmNum"] else "",
            "oeNum": ai_data["oeNum"],
            "oeDate": today_str if ai_data["oeNum"] else "",
            "hesNum": ai_data["hesNum"],
            "hesDate": today_str if ai_data["hesNum"] else "",
            "manager": manager,
            "oneDrivePath": str(final_file_path.relative_to(BASE_ONEDRIVE_DIR))
        }

        saved_record = append_record_to_excel(record)
        return {
            "message": "Archivo guardado físicamente en OneDrive y registrado en Excel Maestro.",
            "ai_detected": ai_data,
            "record": saved_record
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando archivo: {str(e)}")

@app.post("/api/records", tags=["Excel Maestro"])
def create_record_json(payload: RecordCreate):
    """Endpoint JSON puro ideal para conectarse directamente desde Copilot Studio / Power Automate."""
    safe_cat = re.sub(r"[^a-zA-Z0-9_-]", "_", payload.category)
    safe_prov = re.sub(r"[^a-zA-Z0-9_-]", "_", payload.provider[:25])
    rel_path = f"2026/{safe_cat}/{payload.ruc}_{safe_prov}/{payload.file_name}"

    record = {
        "category": payload.category,
        "ruc": payload.ruc,
        "provider": payload.provider,
        "concept": payload.concept,
        "description": payload.description,
        "currency": payload.currency,
        "amount": payload.amount,
        "sapStatus": payload.sap_status,
        "processStatus": payload.process_status,
        "observations": payload.observations,
        "solpedNum": payload.solped_num,
        "solpedDate": payload.solped_date,
        "cmNum": payload.cm_num,
        "cmStart": payload.cm_start,
        "cmEnd": payload.cm_end,
        "oeNum": payload.oe_num,
        "oeDate": payload.oe_date,
        "hesNum": payload.hes_num,
        "hesDate": payload.hes_date,
        "manager": payload.manager,
        "oneDrivePath": rel_path
    }
    return append_record_to_excel(record)

@app.get("/api/records", tags=["Excel Maestro"])
def list_all_records(sap_status: Optional[str] = None):
    """Devuelve todos los registros del Excel Maestro (con filtro opcional por Estatus SAP)."""
    records = read_all_records_from_excel()
    if sap_status and sap_status != "Todos":
        records = [r for r in records if r["sapStatus"].lower() == sap_status.lower()]
    return {"total": len(records), "records": records}

@app.get("/api/provider/{ruc}", tags=["Consultas Agente"])
def get_provider_status_by_ruc(ruc: str):
    """
    Acción principal para Copilot Studio:
    Dado un RUC de 11 dígitos, devuelve su último movimiento, estado de SOLPED, CM, OE, HES
    y recomienda automáticamente el siguiente paso operativo.
    """
    clean_ruc = re.sub(r"\D", "", ruc)
    if len(clean_ruc) != 11:
        raise HTTPException(status_code=400, detail="El RUC debe tener exactamente 11 dígitos.")

    records = [r for r in read_all_records_from_excel() if r["ruc"] == clean_ruc]
    if not records:
        return {
            "ruc": clean_ruc,
            "found": False,
            "next_step": "Subir cotización aprobada con estatus SAP 'Por comprometer' para generar su SOLPED."
        }

    latest = records[0]
    status = latest["sapStatus"]

    if status == "Por comprometer":
        next_step = "Crear la SOLPED en SAP con su fecha y actualizar el estatus a 'Comprometido'."
    elif status == "Comprometido" and not latest["oeNum"]:
        next_step = "Solicitar a Compras la emisión de la OE (Orden de Ejecución) vinculada a la SOLPED o CM."
    elif status == "Comprometido" and latest["oeNum"] and not latest["hesNum"]:
        next_step = "Emitir la HES (Hoja de Entrada de Servicio) tras la conformidad del servicio para pasar a 'Liberado'."
    elif status == "Liberado":
        next_step = "HES liberada. Enviar el código de HES al proveedor para que emita su factura."
    else:
        next_step = "Registro Anulado. No requiere gestión adicional."

    return {
        "ruc": clean_ruc,
        "found": True,
        "provider": latest["provider"],
        "latest_concept": latest["concept"],
        "sap_status": status,
        "solped": f"{latest['solpedNum']} ({latest['solpedDate']})" if latest["solpedNum"] else "Pendiente",
        "cm": f"{latest['cmNum']} ({latest['cmStart']} al {latest['cmEnd']})" if latest["cmNum"] else "Sin CM",
        "oe": f"{latest['oeNum']} ({latest['oeDate']})" if latest["oeNum"] else "Por emitir",
        "hes": f"{latest['hesNum']} ({latest['hesDate']})" if latest["hesNum"] else "Pendiente",
        "onedrive_path": latest["oneDrivePath"],
        "next_step": next_step,
        "history_count": len(records)
    }

@app.post("/api/agent/ask", tags=["Consultas Agente"])
def ask_agent_next_step(query: AgentQuery):
    """Endpoint conversacional para Copilot Studio / Microsoft Teams."""
    q = query.prompt.lower()
    ruc_match = re.search(r"\b\d{11}\b", q)
    if ruc_match:
        info = get_provider_status_by_ruc(ruc_match.group(0))
        if not info["found"]:
            return {"reply": f"No hay registros para el RUC {info['ruc']}. Siguiente movimiento: {info['next_step']}"}
        return {
            "reply": (
                f"Proveedor: {info['provider']} | Estatus SAP: {info['sap_status']}. "
                f"Siguiente movimiento recomendado: {info['next_step']}"
            ),
            "data": info
        }

    if "por comprometer" in q or "cotizacion" in q or "cotización" in q:
        pending = [r for r in read_all_records_from_excel() if r["sapStatus"] == "Por comprometer"]
        return {
            "reply": f"Tienes {len(pending)} servicio(s) 'Por comprometer'. El siguiente movimiento es generar su SOLPED en SAP."
        }

    if "hes" in q or "liberado" in q:
        return {
            "reply": "Cuando el servicio concluye conforme, genera la HES con su fecha para pasar a 'Liberado' y autorizar la factura."
        }

    return {
        "reply": "Flujo operativo Cálidda: 1. Por comprometer (Cotización) -> 2. Comprometido (SOLPED + CM + OE) -> 3. Liberado (HES). Indícame un RUC de 11 dígitos para darte el detalle exacto."
    }

@app.get("/api/excel/download", tags=["Excel Maestro"])
def download_real_xlsx():
    """Descarga el archivo Excel Maestro real (.xlsx) actualizado."""
    init_excel_file()
    return FileResponse(
        path=str(EXCEL_MASTER_PATH),
        filename=f"Excel_Maestro_SAP_Calidda_{datetime.now().strftime('%Y%m%d')}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )