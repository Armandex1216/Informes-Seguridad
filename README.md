# Informes de Seguridad · U.M. Pallancata – Selene

Panel web (HTML + JS, sin compilación) que genera los **reportes semanales dominicales** y el **informe mensual** de Seguridad Industrial, con el mismo diseño del portal (negro, dorado y crema · Oswald + Montserrat). Se conecta a Supabase (proyecto *OPT control*) y luego se acoplará al portal de seguridad.

## Informe semanal
1. Subes el **ConsultaEvento** de Safety HOC (acumulado del año).
2. La **sección 5 · Resumen Safety HOC** se calcula sola: hallazgos por área de compañía (según el área de cada persona, editable en Configuración) y por contratista, abiertos por nivel de riesgo y abiertos fuera de plazo. Los gráficos del Excel se actualizan.
3. Llenas en pantalla lo manual: pendientes, accidentes/incidentes (se precargan los de la semana), **actividades críticas con foto** (hasta 2 por actividad), visitas de autoridad, % OTO/OPT/IG y DNV. Si una sección necesita más filas, el sistema las inserta en el formato.
4. Descargas el Excel en el formato oficial (`templates/semanal.xlsx`). Si subes el reporte de la semana anterior, lo que quedó *En proceso* pasa a pendientes.

## Informe mensual (Pallancata y Selene a la vez, cualquier mes)
Se arrastra la carpeta **DOCUMENTACION REQUERIDA** completa (o los archivos sueltos); cada documento y su unidad se reconocen solos.

| Carpeta | Se carga | Se obtiene |
|---|---|---|
| ANEXOS MEM | Fuerza laboral de Pallancata y de Selene | `4.- Anexos A, A-II, 24,25,26,27,28,29,30` de cada unidad |
| CPI | Los 10 «CPI - ÁREA - MES» | `COF-DGG14-07 CPI Pallancata - Selene` (consolidado) |
| INDICADORES | Fuerza laboral + INPListaExcel | `3.- Indicadores de Seguridad` de cada unidad |
| Informe de salud e higiene | Informe Word + PPT | sección de salud ocupacional e higiene (tablas de gases del PPT) |
| — | (todo lo anterior) | `1.- Inf. Ejecutivo` y `2.- Inf. Mensual` de cada unidad |

Opcionales: ConsultaEvento (accidentes e incidentes del mes; si no, se agregan a mano) y los anexos/indicadores/CPI del mes anterior (si no, se usan el mes guardado en Supabase o la plantilla). El .zip sale ordenado en las carpetas ANEXOS MEM, CPI, INDICADORES e INFORMES.

### Reglas que aplica
- **Clasificación (Anexo A):** LOCAL = pertenece a comunidad; REGIONAL = nacido en el departamento de la unidad (Ayacucho para Pallancata, Apurímac para Selene; también reconoce provincias como Andahuaylas); EXTRANJERO = otro país; NACIONAL = el resto. Se usa la primera columna *DEPARTAMENTO* (lugar de nacimiento). Compañía: solo empleados y obreros (los practicantes no van al Anexo A).
- **Horas hombre:** (empleados + obreros) × 8 h × días del mes + días de eventuales y visitas × 8 h. Los practicantes cuentan como empleados. Las visitas de fiscalización (OSINERGMIN, ANA, SENACE…) no suman (lista editable).
- **Índices (Anexo 28):** IF = (incapacitantes + mortales) × 10⁶ / HH; IS = días perdidos × 10⁶ / HH; IA = IF × IS / 1000. Mes y acumulado.
- **CPI:** de cada archivo de área se toma su hoja resumen del mes, que ya pondera el área con su contratista (p. ej. Mantenimiento 90 % + MITTA 10 %). El consolidado pondera cada área por la tabla de población del CPI (550 personas, editable; Geología no suma).
- Los nombres de empresa entre la fuerza laboral, las visitas y el cuadro acumulado se emparejan solos (con reasignación manual en la revisión) y los RUC salen de Configuración.

Entregables: `1.- Inf. Ejecutivo`, `2.- Inf. Mensual` (Word), `3.- Indicadores de Seguridad`, `4.- Anexos A, A-II, 24–30` (Excel) y el `CPI consolidado`. Se descargan por separado o en un `.zip`.

Validado con octubre 2026: Anexos A y 24–27 idénticos celda por celda en ambas unidades; CPI por área idéntico al consolidado; HH Selene 57 760 (exacto) y Pallancata 190 704 (el original 190 720 contó 31 días a 2 policías con 30 días registrados); IF 5.24 / 0.86, IS 52.4 / 8.60; CPI 94.9993 %.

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
