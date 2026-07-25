# 📘 Documentación Técnica: Sistema de Conciliación de Inventarios

---

## 🎯 Arquitectura del Flujo de Datos

El sistema opera en tres fases secuenciales que garantizan la integridad de los datos desde las tablas crudas hasta el reporte final de auditoría:

```text
[ Base de Datos ERP ]
       │
       ├─► Tabla: stg_inventario_fisico  ──┐
       └─► Tabla: stg_despachos_sistema  ──┼─► [ Script SQL (01_conciliacion.sql) ]
                                           │   - Limpieza y TRIM de texto
                                           │   - Agregación diaria por Planta / SKU
                                           │   - Cálculo de diferencia (kg) y variaciones (%)
                                           │
                                           ▼
                                 [ Exportación a Excel ]
                                           │
                                           ▼
                                [ Macro VBA (mod_Conciliacion.bas) ]
                                           │   - Evaluación contra Umbrales de Tolerancia
                                           │   - Aplicación de Formato Condicional Dinámico
                                           │   - Generación de Dictamen de Auditoría
                                           │
                                           ▼
                               [ Dashboard / Reporte Final ]
