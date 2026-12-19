# Financial Data Studio 0.3 — comprobaciones
Pruebas locales con datos sintéticos y magnitudes del estado de resultados 10-K 2026 de Disney, consultado en https://www.sec.gov/Archives/edgar/data/1744489/000174448926000066/dis-20261003.htm.
- Identidades contables, protección del histórico, trimestres derivados, Excel reabierto: correctos.
- Lectura iXBRL de costos de servicios y productos en contextos explícitos y suma 63,430 millones USD: correcta en fixture sintético. Se rechazan pares incompletos y entidades distintas.
- ReceivablesNetCurrent y AdjustmentsForDepreciationAndAmortisationExpense: reconocidos en fixtures sintéticos.
- Se deriva utilidad bruta y pasivos residuales, con trazabilidad y advertencias.
- Self-test de Tcl, SSL y exportación XLSX en Linux: correcto.
Pendiente: descargar reportes SEC/BMV en vivo (el entorno bloquea el acceso directo); compilar y ejecutar binarios de Windows y macOS. No se certifica cobertura universal de compañías.

0.3.1: se cambia Windows a --onedir para evitar la extracción temporal que produjo el error de permisos. Windows debe probarse en la computadora destino; no se ejecutó el binario aquí.

0.3.2: se probaron directamente documentos oficiales descargados:
- DIS 10-K 2026: costo 63,430; EBIT consolidado calculado 15,041; 2024-2026 coherentes. 10-Q 2026-06-27: EBIT trimestral 3,860 y acumulado 11,285.
- DIS 10-K 2023: CFO operaciones continuas año 2021 = 5,566 y 2022 = 6,002, costo de ventas completo y EBIT desde estado consolidado.
- BMV ALSEA 3T26: otros pasivos financieros CP 2,670.134, LP 32,618.218; arrendamientos CP 3,066.051, LP 12,264.204. No se da por hecho que otros pasivos financieros equivalgan a deuda en todas las emisoras.
- Consistencia del balance: si datos de períodos reexpresados no cuadran, se selecciona el último estado de situación financiera completo y coherente, conservando la trazabilidad.
- Pruebas parciales con reportes originales; descarga integral y compilación Windows/macOS aún pendientes.

Fuentes: https://www.sec.gov/Archives/edgar/data/1744489/000174448926000066/dis-20261003.htm
https://www.sec.gov/Archives/edgar/data/1744489/000174448923000216/dis-20230930.htm
https://www.sec.gov/Archives/edgar/data/1744489/000174448926000057/dis-20260627.htm
https://www.bmv.com.mx/docs-pub/ifrsxbrl/ifrsxbrl_1596499_2026-03_1.zip
