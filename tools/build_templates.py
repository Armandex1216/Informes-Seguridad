"""Genera las plantillas del sistema a partir de los entregables reales de octubre 2026.
Uso: python3 tools/build_templates.py <carpeta con los archivos de octubre>
- Word: reemplaza los datos variables por etiquetas de docxtemplater y convierte las listas en bucles.
- Guarda en templates/mensual_defaults.json los textos originales (para prellenar el formulario).
- Copia los Excel oficiales (Anexos, Indicadores, CPI) como plantillas.
"""
import sys, os, json, shutil, re, copy
from docx import Document
from docx.oxml.ns import qn

SRC = sys.argv[1] if len(sys.argv) > 1 else '/home/claude/m'
OUT = os.path.join(os.path.dirname(__file__), '..', 'templates')
os.makedirs(OUT, exist_ok=True)


def set_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ''


def cell_set(cell, text):
    ps = cell.paragraphs
    set_text(ps[0], text)
    for p in ps[1:]:
        p._element.getparent().remove(p._element)


def uniq_cells(row):
    out, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            continue
        seen.add(id(c._tc))
        out.append(c)
    return out


def group(doc, idxs, gid, title, store):
    ps = doc.paragraphs
    items = [ps[i].text.strip() for i in idxs]
    first = ps[idxs[0]]
    set_text(first, '{.}')
    for i in idxs[1:]:
        e = ps[i]._element
        e.getparent().remove(e)
    # párrafos de apertura y cierre del bucle (docxtemplater los elimina con paragraphLoop)
    a = copy.deepcopy(first._element)
    b = copy.deepcopy(first._element)
    first._element.addprevious(a)
    first._element.addnext(b)
    from docx.text.paragraph import Paragraph
    set_text(Paragraph(a, first._parent), '{#%s}' % gid)
    set_text(Paragraph(b, first._parent), '{/%s}' % gid)
    store['grupos'].append({'id': gid, 'titulo': title, 'items': items})


def img_target(doc, p):
    blips = p._element.findall('.//' + qn('a:blip'))
    if not blips:
        return None
    rid = blips[0].get(qn('r:embed'))
    return 'word/' + doc.part.rels[rid].target_ref


def row_loop(table, keep_from, tag, fields, store_rows):
    rows = table.rows
    data = []
    for r in rows[keep_from:]:
        cs = uniq_cells(r)
        data.append({f: (cs[i].text.strip() if i < len(cs) else '') for i, f in enumerate(fields)})
    store_rows.extend(data)
    tpl = rows[keep_from]
    cs = uniq_cells(tpl)
    for i, f in enumerate(fields):
        t = '{%s}' % f
        if i == 0:
            t = '{#%s}' % tag + t
        if i == len(fields) - 1:
            t = t + '{/%s}' % tag
        cell_set(cs[i], t)
    for r in rows[keep_from + 1:]:
        r._tr.getparent().remove(r._tr)


ACC = ['am', 'atp', 'al', 'inc', 'incp', 'dap', 'eol', 'eo']


def ejecutivo(unit, fname, p_res, p_cpi, p_firm):
    d = Document(os.path.join(SRC, fname))
    ps = d.paragraphs
    set_text(ps[p_res], '{resumen}')
    set_text(ps[p_cpi], '{cpiTexto}')
    set_text(ps[p_firm], '{firmante}')
    set_text(ps[p_firm + 1], '{cargo}')
    for s in d.sections:
        for p in s.header.paragraphs:
            if 'INFORME EJECUTIVO DE SEGURIDAD' in p.text:
                set_text(p, (' ' if p.text.startswith(' ') else '') + 'INFORME EJECUTIVO DE SEGURIDAD – {MESANIO}')
    t0, t1, t2 = d.tables[:3]
    for i, k in enumerate(ACC):
        cs = uniq_cells(t0.rows[1 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    for i, k in enumerate(['if', 'is', 'ia']):
        cs = uniq_cells(t1.rows[1 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    for i, k in enumerate(['ef', 'es']):
        cs = uniq_cells(t2.rows[1 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    d.save(os.path.join(OUT, 'ejecutivo_%s.docx' % unit))


def mensual_pallancata():
    d = Document(os.path.join(SRC, '2.- Inf. Mensual Pallancata Octubre 2026 (3).docx'))
    st = {'grupos': [], 'lecc': [], 'aud': [], 'valores': {}, 'imagenes': {}}
    ps = d.paragraphs
    # imágenes (antes de borrar párrafos)
    st['imagenes'] = {'hig1': img_target(d, ps[124]), 'hig2': img_target(d, ps[127]), 'cpi_mes': img_target(d, ps[196]), 'cpi_anio': img_target(d, ps[198])}
    st['valores']['capTexto'] = ps[54].text.strip()
    # textos simples
    set_text(ps[16], '{firmante}')
    set_text(ps[17], '{cargo}')
    set_text(ps[21], '{MesCap} - {anio}')
    set_text(ps[54], '{capTexto}')
    set_text(ps[194], '{cpiTexto}')
    set_text(ps[195], 'CPI – {MES}')
    set_text(ps[197], 'CPI  - {anio}')
    # tablas
    t = d.tables
    for i, k in enumerate(ACC):
        cs = uniq_cells(t[0].rows[1 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    for i, k in enumerate(['if', 'is', 'ia']):
        cs = uniq_cells(t[0].rows[10 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    rl = [c.text.strip() for c in uniq_cells(t[1].rows[1])]
    st['valores'].update({'rl_c': rl[0], 'rl_nc': rl[1], 'rl_na': rl[2], 'rl_t': rl[3]})
    for c, k in zip(uniq_cells(t[1].rows[1]), ['rl_c', 'rl_nc', 'rl_na', 'rl_t']):
        cell_set(c, '{%s}' % k)
    # salud: exámenes, capacitación, ausentismo
    for r in range(1, 4):
        cs = uniq_cells(t[4].rows[r])
        for c in range(1, 5):
            k = 'ex_%d_%d' % (r, c)
            st['valores'][k] = cs[c].text.strip()
            cell_set(cs[c], '{%s}' % k)
    for r in range(2, 5):
        cs = uniq_cells(t[5].rows[r])
        for c in range(1, 5):
            k = 'cap_%d_%d' % (r, c)
            st['valores'][k] = cs[c].text.strip()
            cell_set(cs[c], '{%s}' % k)
    for r in range(1, 4):
        cs = uniq_cells(t[6].rows[r])
        k = 'aus_%d' % r
        st['valores'][k] = cs[1].text.strip()
        cell_set(cs[1], '{%s}' % k)
    row_loop(t[2], 1, 'lecc', ['evento', 'impl', 'proc', 'total'], st['lecc'])
    row_loop(t[3], 1, 'aud', ['auditoria', 'pend', 'impl', 'total'], st['aud'])
    # grupos de viñetas (de abajo hacia arriba para no mover índices)
    G = [
        ([201, 202, 203, 204], 'conclusiones', 'Conclusiones y recomendaciones'),
        ([192], 'p15', 'Proceso 15: Resultados y revisión'),
        (list(range(181, 191)), 'p14', 'Proceso 14: Monitoreo de riesgos'),
        ([177, 178, 179], 'p13', 'Proceso 13: Aprender de los eventos'),
        ([172, 173, 174, 175], 'p12', 'Proceso 12: Preparación ante emergencias'),
        ([169, 170], 'p11', 'Proceso 11: Gestión de contratistas y compras'),
        ([163, 164, 165, 166, 167], 'p10', 'Proceso 10: Control de activos'),
        ([158, 159, 160, 161], 'p9', 'Proceso 9: Control de riesgos'),
        ([153, 154, 155, 156], 'p8', 'Proceso 8: Comunicaciones y promoción'),
        ([149, 150, 151], 'p7', 'Proceso 7: Entrenamiento y competencias'),
        ([145, 146, 147], 'p5', 'Proceso 5: Aseguramiento del cumplimiento'),
        ([141, 142, 143], 'p3', 'Proceso 3: Evaluación de riesgos'),
        ([137, 138, 139], 'p2', 'Proceso 2: Planificación y gestión'),
        ([132, 133, 134, 135], 'p1', 'Proceso 1: Liderazgo'),
        ([115, 116, 117, 118], 'salud_concl', 'Salud ocupacional · conclusiones'),
        ([79, 80], 'salud_realizo', 'Salud ocupacional · "Se realizó"'),
        (list(range(66, 79)), 'salud_resumen', 'Salud ocupacional · resumen ejecutivo'),
        (list(range(31, 47)), 'ejecutivo', 'Informe ejecutivo · actividades del mes'),
    ]
    for idxs, gid, title in G:
        group(d, idxs, gid, title, st)
    st['grupos'].reverse()
    d.save(os.path.join(OUT, 'mensual_PALLANCATA.docx'))
    return st


def mensual_selene():
    d = Document(os.path.join(SRC, '2.- Inf. Mensual Selene Octubre 2026 (3).docx'))
    st = {'grupos': [], 'lecc': [], 'aud': [], 'valores': {}, 'imagenes': {}}
    ps = d.paragraphs
    st['imagenes'] = {'cpi_mes': img_target(d, ps[129]), 'cpi_anio': img_target(d, ps[131])}
    st['valores']['capTexto'] = ps[60].text.strip()
    st['valores']['saludTexto'] = ps[72].text.strip()
    set_text(ps[19], '{firmante}')
    set_text(ps[20], '{cargo}')
    set_text(ps[29], '{MesCap} - {anio}')
    set_text(ps[60], '{capTexto}')
    set_text(ps[72], '{saludTexto}')
    set_text(ps[125], '{cpiTexto}')
    set_text(ps[128], 'CPI – {MES}')
    set_text(ps[130], 'CPI  - {anio}')
    t = d.tables
    keys = ['am', 'atp', 'al', 'inc', 'incp', 'dap', 'eo']
    for i, k in enumerate(keys):
        cs = uniq_cells(t[0].rows[1 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    for i, k in enumerate(['if', 'is', 'ia']):
        cs = uniq_cells(t[0].rows[9 + i])
        cell_set(cs[-2], '{%s_m}' % k)
        cell_set(cs[-1], '{%s_a}' % k)
    rl = [c.text.strip() for c in uniq_cells(t[1].rows[1])]
    st['valores'].update({'rl_c': rl[0], 'rl_nc': rl[1], 'rl_t': rl[2]})
    for c, k in zip(uniq_cells(t[1].rows[1]), ['rl_c', 'rl_nc', 'rl_t']):
        cell_set(c, '{%s}' % k)
    row_loop(t[2], 1, 'lecc', ['evento', 'impl', 'proc', 'total'], st['lecc'])
    row_loop(t[3], 1, 'aud', ['auditoria', 'pend', 'impl', 'total'], st['aud'])
    G = [
        ([134, 135, 136], 'conclusiones', 'Conclusiones y recomendaciones'),
        ([123], 'p15', 'Proceso 15: Resultados y revisión'),
        ([117, 118, 119, 120, 121], 'p14', 'Proceso 14: Monitoreo de riesgos'),
        ([115], 'p13', 'Proceso 13: Aprender de los eventos'),
        ([110, 111, 112, 113], 'p12', 'Proceso 12: Preparación ante emergencias'),
        ([105, 106, 107, 108], 'p10', 'Proceso 10: Gestión de activos'),
        ([100, 101, 102, 103], 'p9', 'Proceso 9: Control de riesgos'),
        ([95, 96, 97, 98], 'p8', 'Proceso 8: Comunicación y campañas de promoción'),
        ([92, 93], 'p7', 'Proceso 7: Entrenamiento y competencias'),
        ([90], 'p6', 'Proceso 6: Gestión de proyectos'),
        ([87, 88], 'p5', 'Proceso 5: Aseguramiento del cumplimiento'),
        ([84, 85], 'p3', 'Proceso 3: Evaluación de riesgos'),
        ([80, 81, 82], 'p2', 'Proceso 2: Planificación y gestión'),
        ([76, 77, 78], 'p1', 'Proceso 1: Liderazgo'),
        (list(range(40, 53)), 'ejecutivo', 'Informe ejecutivo · actividades del mes'),
    ]
    for idxs, gid, title in G:
        group(d, idxs, gid, title, st)
    st['grupos'].reverse()
    d.save(os.path.join(OUT, 'mensual_SELENE.docx'))
    return st


if __name__ == '__main__':
    ejecutivo('PALLANCATA', '1.- Inf. Ejecutivo Pallancata Octubre 2026 (2).docx', 3, 15, 26)
    ejecutivo('SELENE', '1.- Inf. Ejecutivo Selene Octubre 2026 (2).docx', 3, 20, 30)
    defaults = {'PALLANCATA': mensual_pallancata(), 'SELENE': mensual_selene()}
    with open(os.path.join(OUT, 'mensual_defaults.json'), 'w', encoding='utf-8') as f:
        json.dump(defaults, f, ensure_ascii=False, indent=1)
    cp = {
        'anexos_PALLANCATA.xlsx': '4.- Anexos A, A-II, 24,25,26,27,28,29,30 Pallancata Octubre 2026 (2).xlsx',
        'anexos_SELENE.xlsx': '4.- Anexos A, A-II, 24,25,26,27,28,29,30 Selene Octubre 2026 (2).xlsx',
        'indicadores_PALLANCATA.xlsx': '3.-Indicadores de Seguridad Pallancata Octubre 2026 (3).xlsx',
        'indicadores_SELENE.xlsx': '3.-Indicadores de Seguridad Selene Octubre 2026 (3).xlsx',
        'cpi.xlsx': 'COF-DGG14-07 CPI Pallancata - Selene OCTUBRE (4).xlsx',
    }
    for dst, src in cp.items():
        shutil.copy(os.path.join(SRC, src), os.path.join(OUT, dst))
    print('ok', os.listdir(OUT))
