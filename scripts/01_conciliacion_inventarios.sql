-- =============================================================================
-- PROYECTO: Conciliación Analítica de Inventarios y Control de Mermas
-- ARCHIVO: 01_conciliacion_inventarios.sql
-- DESCRIPCIÓN: Extracción, limpieza y consolidación de lecturas teóricas vs. físicas
-- AUTOR: Edwin Contreras
-- =============================================================================

-- 1. Limpieza y preparación de la tabla de inventario físico diario
WITH inventario_fisico_clean AS (
    SELECT 
        CAST(fecha_registro AS DATE) AS fecha,
        UPPER(TRIM(id_planta)) AS id_planta,
        UPPER(TRIM(id_producto)) AS id_producto,
        SUM(cantidad_kg) AS kg_fisicos_reportados,
        COUNT(DISTINCT id_conteo) AS num_lecturas
    FROM stg_inventario_fisico
    WHERE fecha_registro IS NOT NULL
      AND cantidad_kg >= 0
    GROUP BY CAST(fecha_registro AS DATE), UPPER(TRIM(id_planta)), UPPER(TRIM(id_producto))
),

-- 2. Consolidación de salidas y cargas teóricas del sistema
despachos_teoricos AS (
    SELECT 
        CAST(fecha_despacho AS DATE) AS fecha,
        UPPER(TRIM(id_planta)) AS id_planta,
        UPPER(TRIM(id_producto)) AS id_producto,
        SUM(kg_despachados) AS kg_teoricos_despachados
    FROM stg_despachos_sistema
    WHERE estado_transaccion = 'COMPLETADO'
    GROUP BY CAST(fecha_despacho AS DATE), UPPER(TRIM(id_planta)), UPPER(TRIM(id_producto))
)

-- 3. Cruce relacional y cálculo inicial de discrepancias (Mermas / Excedentes)
SELECT 
    f.fecha,
    f.id_planta,
    f.id_producto,
    f.kg_fisicos_reportados,
    COALESCE(t.kg_teoricos_despachados, 0) AS kg_teoricos_despachados,
    
    -- Diferencia bruta en Kilogramos (Físico - Teórico)
    (f.kg_fisicos_reportados - COALESCE(t.kg_teoricos_despachados, 0)) AS diferencia_kg,
    
    -- Porcentaje de variación
    ROUND(
        CASE 
            WHEN COALESCE(t.kg_teoricos_despachados, 0) = 0 THEN 0
            ELSE ((f.kg_fisicos_reportados - t.kg_teoricos_despachados) / t.kg_teoricos_despachados) * 100
        END, 2
    ) AS variacion_pct,

    -- Clasificación inicial de auditoría (Tolerancia estándar del ±1.5%)
    CASE 
        WHEN ABS((f.kg_fisicos_reportados - COALESCE(t.kg_teoricos_despachados, 0))) <= 50 THEN 'NORMAL'
        WHEN (f.kg_fisicos_reportados - COALESCE(t.kg_teoricos_despachados, 0)) < -50 THEN 'ALERTA: MERMA CRÍTICA'
        ELSE 'ALERTA: SOBRANTE NO REGISTRADO'
    END AS estatus_auditoria

FROM inventario_fisico_clean f
LEFT JOIN despachos_teoricos t 
    ON f.fecha = t.fecha 
   AND f.id_planta = t.id_planta 
   AND f.id_producto = t.id_producto
ORDER BY f.fecha DESC, diferencia_kg ASC;
