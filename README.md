# ⚖️ Anonimizador Jurídico RGPD (Word y PDF)

Herramienta de automatización legal desarrollada en **Python** que detecta, oculta y audita datos personales y confidenciales en documentos jurídicos (`.docx` y `.pdf`), permitiendo reutilizar contratos, escrituras o escritos judiciales y preparar documentación segura antes de utilizar herramientas de Inteligencia Artificial (Microsoft Copilot, Google Gemini, LLMs).

## 🎯 Problema Jurídico que Resuelve
En despachos de abogados, notarías y asesorías jurídicas de empresa, anonimizar manualmente un contrato o escritura para crear una plantilla o realizar una consulta con IA consume tiempo operativo y conlleva el riesgo de omitir datos sensibles, comprometiendo el **secreto profesional** y el **Reglamento General de Protección de Datos (RGPD)**.

## ✨ Funcionalidades Principales
* **Detección automática mediante RegEx (adaptada a España):** Identifica y sustituye DNI, NIE, CIF societarios, cuentas bancarias IBAN (con o sin espacios), correos electrónicos y teléfonos.
* **Anonimización de partes intervinientes:** Permite indicar un listado personalizado de personas físicas o jurídicas para reemplazarlas por etiquetas neutras (`[PARTE_1_ANONIMIZADA]`).
* **Lectura integral en Word (`.docx`):** Procesa tanto los párrafos del cuerpo del documento como las **tablas** (habituales en encabezados de contratos, escrituras notariales y anexos).
* **Soporte para PDF (`.pdf`):** Extrae el texto por páginas y genera un documento Word limpio y anonimizado.
* **Informe de Trazabilidad (Accountability RGPD):** Exporta automáticamente un archivo Excel (`informe_auditoria_rgpd.xlsx`) con el desglose exacto de datos ocultados por categoría.
* **100 % Local, Gratuito y Multiplataforma:** Funciona sin conexión a internet (ningún dato sale del equipo) y es compatible con **macOS** y **Windows**.

## 🛠️ Tecnologías Utilizadas
* **Python 3** (`re`, `pathlib`)
* **python-docx** (manipulación de párrafos y tablas en Word)
* **pypdf** (extracción de texto en documentos PDF)
* **pandas & openpyxl** (generación de informes de auditoría en Excel)

## 🚀 Instalación y Uso (macOS y Windows)

1. **Clonar el repositorio:**
   ```bash
   git clone https://github.com/Christian-Legaltech/anonimizador-juridico-rgpd.git
   cd anonimizador-juridico-rgpd
   ```

2. **Crear y activar entorno virtual:**
   * **macOS / Linux:**
     ```bash
     python3 -m venv venv
     source venv/bin/activate
     ```
   * **Windows (PowerShell):**
     ```powershell
     python -m venv venv
     .\venv\Scripts\Activate.ps1
     ```

3. **Instalar dependencias:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Ejecutar el script:**
   ```bash
   python anonimizador.py
   ```
   *(Si no existe un documento previo, el script genera automáticamente un `contrato_prueba.docx` para demostrar su funcionamiento).*

## 📄 Licencia
Proyecto desarrollado con fines profesionales y educativos en el ámbito de *Legal Operations & Legal Engineering*.
