# Prueba de cobertura de Financial Data Studio | 18-dic-2026

Se consultaron reportes oficiales SEC EDGAR y BMV para fechas de cierre de 2026. Se comprobó que cada fila **reportada** del conjunto homologado coincide exactamente con una fila fuente (concepto, fechas, unidad, etiqueta, valor, origen), y se revisó la ecuación de balance cuando se encontraron los tres conceptos consolidados. No es auditoría contra los PDF oficiales independientes. La cobertura 8/8 significa que cada una de las ocho partidas de la prueba (ingresos, EBIT, utilidad de accionistas, activos, pasivos, capital de accionistas, CFO y CAPEX de PP&E) tiene al menos una observación durante 2026; no demuestra que todas estén disponibles en todos los trimestres. Las fechas de cierre son fiscales. El motor incorporó después dos etiquetas adicionales separadas (pasivo más capital reportado y CAPEX de activos productivos) sin cambiar ni sustituir los ocho conceptos examinados.

| Mercado | Ticker | Moneda | Registros | Campos (de 8) | Faltantes | Último cierre | Trazabilidad |
|---|---|---|---:|---:|---|---|---|
| US | AAPL | USD | 100 | 8 | Ninguno | 2026-09-26 | OK |
| US | AMZN | USD | 95 | 6 | Pasivos, CAPEX_PP&E | 2026-09-30 | OK |
| US | COST | USD | 83 | 8 | Ninguno | 2026-11-22 | OK |
| US | GOOGL | USD | 79 | 8 | Ninguno | 2026-09-30 | OK |
| US | KO | USD | 92 | 7 | Pasivos | 2026-10-02 | OK |
| US | MCD | USD | 74 | 7 | Pasivos | 2026-09-30 | OK |
| US | MSFT | USD | 88 | 8 | Ninguno | 2026-09-30 | OK |
| US | NVDA | USD | 110 | 7 | CAPEX_PP&E | 2026-10-25 | OK |
| US | PEP | USD | 76 | 7 | CAPEX_PP&E | 2026-09-05 | OK |
| US | WMT | USD | 110 | 7 | Pasivos | 2026-10-31 | OK |
| MX | AC | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | AMX | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | ASUR | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | BIMBO | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | CEMEX | USD | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | FEMSA | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | GAP | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | GMEXICO | USD | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | KOF | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |
| MX | WALMEX | MXN | 102 | 8 | Ninguno | 2026-09-30 | OK |

Los faltantes se mantienen como no disponibles. CAPEX de activos productivos se incorpora como dato separado; no equivale automáticamente a propiedades, planta y equipo. La ecuación contable solo se evaluó donde se identificó el capital consolidado, no se imputaron pasivos usando un saldo parcial. Para uso profesional, revisar las cuentas sensibles directamente en los estados financieros de cada empresa. No se probó todavía el ejecutable Windows ni la interfaz gráfica.
