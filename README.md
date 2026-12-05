# Informes de Seguridad · U.M. Pallancata – Selene

Panel web (HTML + JS, sin compilación) que genera los **reportes semanales dominicales** y el **informe mensual** de Seguridad Industrial, con el mismo diseño del portal (negro, dorado y crema · Oswald + Montserrat). Se conecta a Supabase (proyecto *OPT control*) y luego se acoplará al portal de seguridad.

## Informe semanal
1. Subes el **ConsultaEvento** de Safety HOC (acumulado del año).
2. La **sección 5 · Resumen Safety HOC** se calcula sola: hallazgos por área de compañía (según el área de cada persona, editable en Configuración) y por contratista, abiertos por nivel de riesgo y abiertos fuera de plazo. Los gráficos del Excel se actualizan.
3. Llenas en pantalla lo manual: pendientes, accidentes/incidentes (se precargan los de la semana), **actividades críticas con foto** (hasta 2 por actividad), visitas de autoridad, % OTO/OPT/IG y DNV. Si una sección necesita más filas, el sistema las inserta en el formato.
4. Descargas el Excel en el formato oficial (`templates/semanal.xlsx`). Si subes el reporte de la semana anterior, lo que quedó *En proceso* pasa a pendientes.

## Informe mensual (por unidad y para cualquier mes)
Archivos (se reconocen solos, en cualquier orden):

| Archivo | Para qué |
|---|---|
| Fuerza laboral del mes (obligatorio) | Anexo A, trabajadores y horas hombre |
| Anexos del mes anterior (recomendado) | acumulados del año. Si no, se usan el mes guardado en Supabase o la plantilla |
| ConsultaEvento | accidentes e incidentes del mes (Anexos 24–28, 30) |
| INPListaExcel | inspecciones **planeadas** y observaciones (líneas numeradas de la celda PROBLEMA) |
| CPI de cada área y/o CPI consolidado | CPI ponderado por población + gráficos |
| Informe de salud e higiene (.docx), fotos de higiene | sección de salud ocupacional del informe mensual |

### Reglas que aplica
- **Clasificación (Anexo A):** LOCAL = pertenece a comunidad; REGIONAL = nacido en el departamento de la unidad (Ayacucho para Pallancata, Apurímac para Selene; también reconoce provincias como Andahuaylas); EXTRANJERO = otro país; NACIONAL = el resto. Se usa la primera columna *DEPARTAMENTO* (lugar de nacimiento). Compañía: solo empleados y obreros (los practicantes no van al Anexo A).
- **Horas hombre:** (empleados + obreros) × 8 h × días del mes + días de eventuales y visitas × 8 h. Los practicantes cuentan como empleados. Las visitas de fiscalización (OSINERGMIN, ANA, SENACE…) no suman (lista editable).
- **Índices (Anexo 28):** IF = (incapacitantes + mortales) × 10⁶ / HH; IS = días perdidos × 10⁶ / HH; IA = IF × IS / 1000. Mes y acumulado.
- **CPI:** puntajes I–IV de cada área, total por área y promedio ponderado por la población de cada área (Geología no suma).
- Los nombres de empresa entre la fuerza laboral, las visitas y el cuadro acumulado se emparejan solos (con reasignación manual en la revisión) y los RUC salen de Configuración.

Entregables: `1.- Inf. Ejecutivo`, `2.- Inf. Mensual` (Word), `3.- Indicadores de Seguridad`, `4.- Anexos A, A-II, 24–30` (Excel) y el `CPI consolidado`. Se descargan por separado o en un `.zip`.

Validado con octubre 2026: Anexo A idéntico empresa por empresa en ambas unidades; HH Selene 57 760 (exacto) y Pallancata 190 704 (el original 190 720 contó 31 días a 2 policías con 30 días registrados); IF 5.24 / 0.86, IS 52.4 / 8.60; CPI 94.9993 %.

## Supabase
- `supabase/informes.sql`: `inf_config`, `inf_informes` (semanal) y funciones.
- `supabase/informes_mensual.sql`: `inf_mensual` + `inf_mensual_guardar/listar/detalle/borrar`; agrega claves `cortos` y `mensual` a `inf_config_set`.
- Solo objetos `inf_`. Usa la misma cuenta del panel de evaluaciones (`eval_admin_login`, `eval_pin_ok`).

## Estructura
```
index.html            interfaz
js/xlsxpatch.js       edita .xlsx a nivel XML (conserva formato, formas, imágenes y gráficos; inserta filas)
js/hoc-engine.js      motor Safety HOC (áreas, empresas, plazos)
js/semanal.js         cálculo y escritura del reporte semanal
js/mensual.js         fuerza laboral, Anexo A, HH, eventos, inspecciones, CPI
js/mensual-xlsx.js    escribe Anexos, Indicadores y CPI sobre las plantillas oficiales
js/docgen.js          informes Word (docxtemplater) y reemplazo de imágenes
js/charts.js          gráficos del CPI
templates/            plantillas oficiales (generadas con tools/build_templates.py desde los entregables de octubre)
```

## Despliegue
Sitio estático: en Vercel, *Add New → Project → Import* `Armandex1216/Informes-Seguridad`, framework **Other**, sin comando de build. Para acoplarlo al portal basta copiar la carpeta como `/informes/`.
