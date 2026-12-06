# Auditoría multi-mes
1. `generar_fuerza_laboral.py`: crea fuerzas laborales de prueba de noviembre, diciembre 2026 y enero 2027 a partir de octubre (sale una empresa, entra una nueva con trabajadores de comunidad, provincias, extranjero y sin sexo).
2. `cadena_meses_e2e.py`: corre la app en el navegador mes a mes; cada mes usa como "mes anterior" los entregables del mes previo.
3. `audit.py` + `oracle.py`: cálculo independiente (no usa el código del sistema) y comparación de Anexo A, horas hombre del mes y acumuladas, títulos, empresas nuevas, indicadores y CPI.
Resultado (06/12/2026): 0 fallos en noviembre, diciembre y enero (cambio de año).
