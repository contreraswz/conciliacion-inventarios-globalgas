-- =============================================================================
-- PROYECTO: Conciliación Analítica de Inventarios (Caso de Estudio)
-- ARCHIVO: 01_conciliacion_inventarios.sql
-- DESCRIPCIÓN: Extracción, limpieza y cruce entre inventarios físicos vs. teóricos
-- AUTOR: Edwin Contreras
-- =============================================================================

-- 1. Agregación de lecturas de inventario físico por planta y producto
WITH inventario_fisico_clean AS (
    SELECT 
        CAST(fecha_registro AS DATE) AS fecha,
        UPPER(TRIM(id_planta)) AS id_planta,
        UPPER(TRIM(id_producto)) AS id_producto,
        SUM(cantidad_kg) AS kg_fisicos_reportados
    FROM stg_inventario_fisico
    WHERE fecha_registro IS NOT NULL
      AND cantidad_kg >= 0
    GROUP BY CAST(fecha_registro AS DATE), UPPER(TRIM(id_planta)), UPPER(TRIM(id_producto))
),

-- 2. Consolidación de salidas y cargas teóricas registradas en el sistema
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

-- 3. Salida Final: Estructura de 8 columnas lista para consumo en Excel/VBA
SELECT 
    f.fecha,                                                  -- Columna 1
    f.id_planta,                                              -- Columna 2
    f.id_producto,                                            -- Columna 3
    f.kg_fisicos_reportados,                                  -- Columna 4
    COALESCE(t.kg_teoricos_despachados, 0) AS kg_teoricos,    -- Columna 5
    
    -- Columna 6: Diferencia en Kilogramos (Físico - Teórico)
    (f.kg_fisicos_reportados - COALESCE(t.kg_teoricos_despachados, 0)) AS diferencia_kg,
    
    -- Columna 7: Porcentaje de variación relativo
    ROUND(
        CASE 
            WHEN COALESCE(t.kg_teoricos_despachados, 0) = 0 THEN 0
            ELSE ((f.kg_fisicos_reportados - t.kg_teoricos_despachados) / t.kg_teoricos_despachados) * 100
        END, 2
    ) AS variacion_pct,

    -- Columna 8: Campo base que será sobrescrito/auditado por la Macro VBA
    'PENDIENTE_EVALUACION' AS estatus_auditoria

FROM inventario_fisico_clean f
LEFT JOIN despachos_teoricos t 
    ON f.fecha = t.fecha 
   AND f.id_planta = t.id_planta 
   AND f.id_producto = t.id_producto
ORDER BY f.fecha DESC, diferencia_kg ASC;
