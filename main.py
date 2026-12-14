from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import Optional
import openpyxl
from openpyxl.styles import PatternFill
import os

app = FastAPI(title="API Inventario Municipal Tarma", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

EXCELS_DIR = "excels_oficinas"
OFICINAS = {
    "medio_ambiente": {
        "id": "medio_ambiente",
        "nombre": "Subgerencia de Medio Ambiente y Limpieza Pública",
        "area": "Gerencia de Servicios a la Comunidad",
        "archivo": "medio_ambiente.xlsx"
    }
}

FILL_VERIFICADO = PatternFill(start_color="D1E7DD", end_color="D1E7DD", fill_type="solid")
FILL_REPORTADO = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
FILL_PENDIENTE = PatternFill(fill_type=None)

class VerificarRequest(BaseModel):
    oficina_id: str
    codigo_patrimonial: str
    estado_fisico: str
    uso: str
    nombre: Optional[str] = None
    marca: Optional[str] = None
    modelo: Optional[str] = None
    serie: Optional[str] = None

class ReportarRequest(BaseModel):
    oficina_id: str
    codigo_patrimonial: str
    motivo_reporte: str

class NuevoBienRequest(BaseModel):
    oficina_id: str
    codigo_patrimonial: str
    categoria: str
    nombre: str
    marca: str = "S/M"
    modelo: str = "S/M"
    tipo: str = "GENERAL"
    color: str = "S/C"
    serie: str = "S/S"
    estado_fisico: str = "BUENO"
    uso: str = "OFICINA"
    valor_libros: float = 0.0

def get_excel_path(oficina_id: str) -> str:
    if oficina_id not in OFICINAS:
        raise HTTPException(status_code=404, detail="Oficina no encontrada")
    path = os.path.join(EXCELS_DIR, OFICINAS[oficina_id]["archivo"])
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="Archivo Excel no encontrado")
    return path

def leer_bienes_excel(path: str):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    bienes = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[1]:
            continue
        bienes.append({
            "item": row[0],
            "codigo_patrimonial": str(row[1]),
            "qr_code": str(row[2] or ""),
            "categoria": str(row[3] or "GENERAL"),
            "nombre": str(row[4] or ""),
            "marca": str(row[5] or ""),
            "modelo": str(row[6] or ""),
            "tipo": str(row[7] or ""),
            "color": str(row[8] or ""),
            "serie": str(row[9] or ""),
            "cantidad": row[10] or 1,
            "estado_fisico": str(row[11] or "BUENO"),
            "uso": str(row[12] or ""),
            "valor_libros": float(row[13] or 0.0),
            "estado_inventario": str(row[14] or "PENDIENTE"),
            "motivo_reporte": str(row[15] or "")
        })
    return bienes

@app.get("/")
def root():
    return {"status": "online", "sistema": "Inventario Municipal Tarma"}

@app.get("/oficinas")
def listar_oficinas():
    resultado = []
    for key, info in OFICINAS.items():
        path = os.path.join(EXCELS_DIR, info["archivo"])
        bienes = leer_bienes_excel(path) if os.path.exists(path) else []
        verificados = sum(1 for b in bienes if b["estado_inventario"] == "VERIFICADO")
        reportados = sum(1 for b in bienes if b["estado_inventario"] == "REPORTADO")
        pendientes = sum(1 for b in bienes if b["estado_inventario"] == "PENDIENTE")
        resultado.append({
            **info,
            "total_bienes": len(bienes),
            "verificados": verificados,
            "pendientes": pendientes,
            "reportados": reportados
        })
    return resultado

@app.get("/oficinas/{oficina_id}/bienes")
def obtener_bienes(oficina_id: str):
    path = get_excel_path(oficina_id)
    return leer_bienes_excel(path)

@app.get("/escanear/{codigo}")
def escanear_codigo(codigo: str):
    codigo_clean = codigo.strip().upper()
    for of_id, info in OFICINAS.items():
        path = os.path.join(EXCELS_DIR, info["archivo"])
        if not os.path.exists(path):
            continue
        for bien in leer_bienes_excel(path):
            if bien["qr_code"].upper() == codigo_clean or bien["codigo_patrimonial"].upper() == codigo_clean:
                return {"encontrado": True, "oficina_id": of_id, "oficina_nombre": info["nombre"], "bien": bien}
    raise HTTPException(status_code=404, detail="Bien patrimonial no encontrado")

@app.post("/bienes/verificar")
def verificar_bien(req: VerificarRequest):
    path = get_excel_path(req.oficina_id)
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    encontrado = False
    for row_idx in range(2, ws.max_row + 1):
        if str(ws.cell(row=row_idx, column=2).value).strip() == req.codigo_patrimonial.strip():
            if req.nombre: ws.cell(row=row_idx, column=5).value = req.nombre
            if req.marca: ws.cell(row=row_idx, column=6).value = req.marca
            if req.modelo: ws.cell(row=row_idx, column=7).value = req.modelo
            if req.serie: ws.cell(row=row_idx, column=10).value = req.serie
            ws.cell(row=row_idx, column=12).value = req.estado_fisico
            ws.cell(row=row_idx, column=13).value = req.uso
            ws.cell(row=row_idx, column=15).value = "VERIFICADO"
            ws.cell(row=row_idx, column=16).value = ""
            for col in range(1, 17):
                ws.cell(row=row_idx, column=col).fill = FILL_VERIFICADO
            encontrado = True
            break
    if not encontrado:
        raise HTTPException(status_code=404, detail="Bien no encontrado en el Excel")
    wb.save(path)
    return {"status": "ok", "mensaje": "Bien verificado y actualizado en Excel"}

@app.post("/bienes/reportar")
def reportar_bien(req: ReportarRequest):
    path = get_excel_path(req.oficina_id)
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    encontrado = False
    for row_idx in range(2, ws.max_row + 1):
        if str(ws.cell(row=row_idx, column=2).value).strip() == req.codigo_patrimonial.strip():
            ws.cell(row=row_idx, column=15).value = "REPORTADO"
            ws.cell(row=row_idx, column=16).value = req.motivo_reporte
            for col in range(1, 17):
                ws.cell(row=row_idx, column=col).fill = FILL_REPORTADO
            encontrado = True
            break
    if not encontrado:
        raise HTTPException(status_code=404, detail="Bien no encontrado")
    wb.save(path)
    return {"status": "ok", "mensaje": "Incidencia registrada en Excel"}

@app.post("/bienes/nuevo")
def agregar_bien(req: NuevoBienRequest):
    path = get_excel_path(req.oficina_id)
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    nuevo_item = ws.max_row
    qr_gen = f"QR-TARMA-NEW-{str(nuevo_item).zfill(4)}"
    ws.append([
        nuevo_item, req.codigo_patrimonial, qr_gen, req.categoria, req.nombre,
        req.marca, req.modelo, req.tipo, req.color, req.serie, 1,
        req.estado_fisico, req.uso, req.valor_libros, "VERIFICADO", ""
    ])
    for col in range(1, 17):
        ws.cell(row=ws.max_row, column=col).fill = FILL_VERIFICADO
    wb.save(path)
    return {"status": "ok", "qr_code": qr_gen}

@app.get("/excel/{oficina_id}/descargar")
def descargar_excel(oficina_id: str):
    path = get_excel_path(oficina_id)
    return FileResponse(
        path=path,
        filename=f"REPORTE_PATRIMONIO_{oficina_id.upper()}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
