import re
from pathlib import Path
from docx import Document
from pypdf import PdfReader
import pandas as pd

# Patrones RegEx adaptados a la normativa y formatos de España
PATRONES_RGPD = {
    "DNI_NIE": r"\b([0-9]{8}[A-Za-z]|[XYZxyz][0-9]{7}[A-Za-z])\b",
    "CIF": r"\b([ABCDEFGHJNPQRSUVWabcdefghjnpqrsuvw][0-9]{7}[0-9A-Ja-j])\b",
    "IBAN": r"\bES\d{2}(?:[\s-]?\d{4}){5}\b",
    "EMAIL": r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b",
    "TELEFONO": r"\b(?:\+34[\s-]?)?[6789]\d{2}[\s-]?\d{3}[\s-]?\d{3}\b"
}

def anonimizar_texto(texto, nombres_personalizados=None, registro_auditoria=None):
    if registro_auditoria is None:
        registro_auditoria = {k: 0 for k in PATRONES_RGPD}
        registro_auditoria["NOMBRES_PARTES"] = 0

    texto_limpio = texto

    # 1. Reemplazar datos estructurados mediante RegEx
    for tipo, patron in PATRONES_RGPD.items():
        coincidencias = re.findall(patron, texto_limpio)
        if coincidencias:
            registro_auditoria[tipo] += len(coincidencias)
            texto_limpio = re.sub(patron, f"[{tipo}_ANONIMIZADO]", texto_limpio)

    # 2. Reemplazar nombres propios o empresas indicados por el usuario
    if nombres_personalizados:
        for idx, nombre in enumerate(nombres_personalizados, start=1):
            if nombre.strip():
                patron_nombre = re.compile(re.escape(nombre.strip()), re.IGNORECASE)
                coincidencias_nom = len(patron_nombre.findall(texto_limpio))
                if coincidencias_nom > 0:
                    registro_auditoria["NOMBRES_PARTES"] += coincidencias_nom
                    texto_limpio = patron_nombre.sub(f"[PARTE_{idx}_ANONIMIZADA]", texto_limpio)

    return texto_limpio, registro_auditoria

def procesar_docx(ruta_entrada, ruta_salida, nombres_personalizados=None):
    doc = Document(ruta_entrada)
    auditoria = {k: 0 for k in PATRONES_RGPD}
    auditoria["NOMBRES_PARTES"] = 0

    # Anonimizar párrafos manteniendo el formato base
    for parrafo in doc.paragraphs:
        if parrafo.text.strip():
            parrafo.text, auditoria = anonimizar_texto(parrafo.text, nombres_personalizados, auditoria)

    # Anonimizar tablas (muy habitual en contratos, escrituras y nóminas)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                if celda.text.strip():
                    celda.text, auditoria = anonimizar_texto(celda.text, nombres_personalizados, auditoria)

    doc.save(ruta_salida)
    return auditoria

def procesar_pdf_a_docx(ruta_entrada, ruta_salida, nombres_personalizados=None):
    lector = PdfReader(ruta_entrada)
    doc_salida = Document()
    auditoria = {k: 0 for k in PATRONES_RGPD}
    auditoria["NOMBRES_PARTES"] = 0

    for num_pag, pagina in enumerate(lector.pages, start=1):
        texto_pag = pagina.extract_text() or ""
        texto_limpio, auditoria = anonimizar_texto(texto_pag, nombres_personalizados, auditoria)
        doc_salida.add_heading(f"--- Página {num_pag} ---", level=2)
        doc_salida.add_paragraph(texto_limpio)

    doc_salida.save(ruta_salida)
    return auditoria

if __name__ == "__main__":
    # Ejemplo de ejecución multiplataforma usando pathlib
    carpeta_actual = Path(__file__).parent
    archivo_ejemplo = carpeta_actual / "contrato_prueba.docx" # También admite .pdf

    # Crea un documento de prueba automáticamente si no existe
    if not archivo_ejemplo.exists():
        doc_demo = Document()
        doc_demo.add_heading("CONTRATO DE ARRENDAMIENTO", level=1)
        doc_demo.add_paragraph(
            "En Madrid, comparecen D. Carlos Mendoza Ruiz, con DNI 12345678Z, correo cmendoza@ejemplo.es "
            "y teléfono 612345678, y la mercantil Inversiones Pozuelo S.L., con CIF B87654321. "
            "El pago se realizará en la cuenta ES91 2100 0418 4502 0005 1332."
        )
        doc_demo.save(archivo_ejemplo)
        print(f"Archivo de demostración creado: {archivo_ejemplo.name}")

    # Lista de nombres de clientes/empresas a ocultar
    partes_a_ocultar = ["Carlos Mendoza Ruiz", "Inversiones Pozuelo S.L."]
    salida_docx = carpeta_actual / f"ANONIMIZADO_{archivo_ejemplo.stem}.docx"

    if archivo_ejemplo.suffix.lower() == ".docx":
        resumen = procesar_docx(archivo_ejemplo, salida_docx, partes_a_ocultar)
    elif archivo_ejemplo.suffix.lower() == ".pdf":
        resumen = procesar_pdf_a_docx(archivo_ejemplo, salida_docx, partes_a_ocultar)

    # Exportar informe de cumplimiento RGPD a Excel
    df_auditoria = pd.DataFrame(list(resumen.items()), columns=["Categoria_Dato_Sensible", "Total_Ocultados"])
    df_auditoria.to_excel(carpeta_actual / "informe_auditoria_rgpd.xlsx", index=False)

    print("\n✅ Proceso completado con éxito:")
    print(f"📄 Documento seguro generado: {salida_docx.name}")
    print("📊 Informe de trazabilidad RGPD: informe_auditoria_rgpd.xlsx")
    print(df_auditoria)