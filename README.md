# 📦 Sistema Analítico de Conciliación de Inventarios y Control de Mermas

---

> ### 🛡️ Aviso de Confidencialidad y Uso de Datos
> Este repositorio presenta una **simulación técnica y un caso de estudio** basado en una solución real desarrollada por el autor para la empresa **Global Gas**.
>
> Dada la sensibilidad comercial y la confidencialidad de la información operativa, **todos los datos, nombres de plantas, rutas, productos y volúmenes presentados en este repositorio son sintéticos, anonimizados y generados exclusivamente para fines demostrativos**.
>
> El objetivo de este proyecto es exhibir la **metodología analítica, la arquitectura de la solución y el dominio técnico** en SQL y VBA para resolver problemas complejos de reconciliación masiva de datos.

---

## 🎯 Objetivo del Proyecto
Desarrollar un sistema automatizado de conciliación analítica para auditar y cuadrar volúmenes masivos de registros operativos de cargas e inventarios (gas LP), reduciendo los tiempos de validación manual y detectando discrepancias (mermas/sobrantes) en origen.

---

## 🛠️ Tecnologías Utilizadas
* **SQL:** Extracción, limpieza (ETL) y consolidación de datos relacionales.
* **Excel & VBA (Macros):** Automatización de reglas de negocio, lógica de reconciliación y generación de reportes de auditoría.
* **Análisis de Operaciones:** Auditoría de variaciones físicas vs. teóricas en inventarios.

## 📐 Arquitectura de la Solución

[ Registros Operativos ] ──> [ Pipeline de Limpieza SQL ] ──> [ Macros VBA / Reconciliación ] ──> [ Reporte de Auditoría ]

---

## 📊 Vista Previa de la Herramienta en Excel

A continuación se muestra la interfaz del reporte automatizado tras ejecutar la consulta SQL y la Macro en VBA. El sistema aplica formato condicional dinámico para identificar mermas y sobrantes fuera de tolerancia:

![Vista Previa del Reporte de Conciliación en Excel](docs/assets/reporte_excel.png)

*Figura 1: Reporte de conciliación diaria con alertas visuales de mermas críticas (rojo) y sobrantes atípicos (amarillo).*

---

## 📂 Contenido del Repositorio
* `/scripts/`: Consultas SQL anonimizadas para la estructuración de datos operativos.
* `/macros/`: Módulo VBA con la lógica de reconciliación automatizada.
* `/docs/`: Documentación visual del proceso y vistas previas del reporte final (con datos simulados).

---

## 📈 Impacto y Resultados (Simulados)
La implementación de esta metodología permitió:
* **Automatización:** Reducción del tiempo de procesamiento semanal de horas a minutos.
* **Precisión:** Eliminación de errores manuales en los cuadres analíticos.
* **Control:** Visibilidad inmediata de desviaciones críticas para la toma de decisiones.
