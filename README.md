# Control de Asistencia Operativa (LyD)

Aplicación web interna desarrollada en **Google Apps Script** (HTML/CSS/JS + SVG) para el control diario de asistencia de couriers, seguimiento de rutas y cumplimiento por proveedor y hub operativo.

## Sobre este proyecto
Esta versión corresponde a una **adaptación y mejora operativa** sobre una base previa, utilizando **datos 100% ficticios** para demostración de portafolio:
- **Cruce automatizado:** Integración entre nómina oficial (`Nomina`), rangos de ruta por hub (`RANGO RUTA`) y extractos diarios de gestión (`Extracto 1`).
- **Indicadores clave (KPIs):** Cálculo de cumplimiento, trazabilidad, personal fuera de nómina, ausencias por clasificación (Titular / Barrido) y productividad de órdenes de servicio (OS) por ruta.
- **Alertas y reincidencias:** Ranking semanal de ausencias y seguimiento de proveedores con cumplimiento bajo el 80% en semanas consecutivas.
- **Visualización y exportación:** Gráficos SVG dinámicos y vista optimizada para impresión / PDF.
