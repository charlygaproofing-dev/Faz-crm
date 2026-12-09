# Faz Crm

CRM de Faz Management Consulting LLC para proyectos de construcción: control de proyectos, draws/invoices, gastos, pagos a cuadrilla y documentos.

**Arquitectura** (misma fórmula del Gap Crm):
- **Datos:** Google Sheet "Faz Crm" (pestañas Proyectos, Draws, Gastos, PagosCuadrilla, Documentos).
- **Backend:** Apps Script en `backend/Code.gs` (web app con token; acciones list/get/create/update/delete por pestaña).
- **Frontend:** `index.html` (esta página, GitHub Pages) — lista de proyectos con totales por proyecto (contrato, facturado, cobrado, por cobrar, gastos, cuadrilla y margen = facturado − gastos − cuadrilla), detalle por proyecto y formularios de captura.

**Puesta en marcha del backend:**
1. En script.google.com crear el proyecto y pegar `backend/Code.gs` (con `backend/appsscript.json` como manifiesto).
2. Project Settings → Script Properties: agregar `FAZ_API_TOKEN` con el mismo token del CFG del frontend.
3. Deploy → Web app (Execute as: Me · Access: Anyone) y pegar la URL en el CFG de `index.html` (o en el botón **Config** de la app, que la guarda en el navegador).
