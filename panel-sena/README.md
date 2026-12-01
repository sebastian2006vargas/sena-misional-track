# SENA-Misional Track — Sistema Piloto de Gestión de Comunicaciones y PQRS

Aplicación web desarrollada en **React + Tailwind CSS** diseñada para centralizar, asignar y controlar los tiempos de respuesta de las comunicaciones oficiales (PQRS, Derechos de Petición, Tutelas y Oficios) de la Coordinación Misional y de Formación Profesional Integral (FPI) del **SENA — Regional Norte de Santander (Centro CIES)**.

---

## 🎯 Problema que Resuelve

En la gestión administrativa de correspondencia institucional, llevar el control en hojas de cálculo manuales dificulta vigilar los plazos legales (8 días hábiles), coordinar devoluciones entre subcoordinaciones y mantener un formato uniforme en las respuestas. Este piloto ofrece un flujo digital completo de principio a fin:

- **Tablero Analítico en Tiempo Real:** Indicadores de casos en gestión, alertas de vencimiento, carga operativa por responsable y gráficos estadísticos por tipo de solicitud y estado.
- **Separación Estricta de Bandejas:** Gestión independiente entre *Coordinación Misional* (incluyendo subcoordinaciones) y *Comunicaciones FPI* dentro de un mismo entorno.
- **Asignación Rápida en 1 Clic:** Enrutamiento inmediato mediante botones directos hacia `Misional`, `FPI`, `Articula`, `SGVA`, `Industria`, `MTT` y `SOVA`.
- **Flujo Bidireccional con Notificaciones (`🔔`):** Las subcoordinaciones reciben alertas de casos asignados, proyectan su propuesta de respuesta y la devuelven a Coordinación bajo el estado *"Respuesta en Revisión"* para su aprobación final.
- **Semáforo Predictivo y Filtro de Urgentes:** Cálculo automático de días hábiles restantes con alertas visuales para casos críticos o próximos a vencer (`≤ 3 días`).
- **Estudio de Redacción Oficial (Código 549537-4) y Exportación PDF:** Plantillas institucionales preconfiguradas, vista previa tipo hoja carta SENA y descarga directa en PDF con membrete y firma.
- **Interoperabilidad con Excel (`.xlsx` / `.csv`):** Importación masiva mediante identificadores únicos internos (`UID`) por fila para evitar conflictos con radicados repetidos o alcances, y exportación del reporte actualizado.

---

## 🛠️ Tecnologías Utilizadas

- **Frontend:** React + Vite
- **Estilos:** Tailwind CSS (Paleta institucional SENA: `#39A900`, `#007832`, `#FF6C00`, `#00324D`)
- **Procesamiento Excel:** `xlsx` (SheetJS)
- **Generación de Documentos PDF:** `jspdf`
- **Persistencia:** `localStorage` (estructura lista para conectarse a API REST / MySQL o fuentes en la nube)

---

## 🚀 Cómo Ejecutarlo en Local

1. **Clonar este repositorio:**
   ```bash
   git clone [https://github.com/TU-USUARIO/sena-misional-track.git](https://github.com/TU-USUARIO/sena-misional-track.git)
   cd sena-misional-track