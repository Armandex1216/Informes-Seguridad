import openpyxl, copy, sys
SRC='/home/claude/m/'
def ren(wb, old, new):
    for ws in wb.worksheets:
        if old in ws.title: ws.title=ws.title.replace(old,new)
def hdr(ws):
    for r in range(1,15):
        vals=[str(c.value or '').upper() for c in ws[r]]
        if any('APELLIDOS Y NOMBRES' in v for v in vals): return r,vals
def col(vals,name,start=0):
    for i,v in enumerate(vals):
        if i>=start and v.strip().startswith(name): return i+1
def gen(mes_tag, mes_nom, anio, out_suffix, extra_new=True):
    # PALLANCATA
    wb=openpyxl.load_workbook(SRC+'Fuerza Laboral PALLANCATA - Octubre 2026 (4).xlsx')
    ren(wb,'OCT',mes_tag)
    ws=[w for w in wb.worksheets if w.title.startswith('HC EECC')][0]
    h,vals=hdr(ws); cE=col(vals,'EMPRESA'); cN=col(vals,'APELLIDOS'); cS=col(vals,'SEXO'); cC=col(vals,'CATEGORIA'); cCom=col(vals,'COMUNIDAD'); cD=col(vals,'DEPARTAMENTO')
    # quitar AUSENCO
    last=ws.max_row
    for r in range(last,h,-1):
        if str(ws.cell(r,cE).value or '').upper().startswith('AUSENCO'):
            ws.delete_rows(r,1)
    # un trabajador de COMIN pasa a comunidad
    for r in range(h+1,ws.max_row+1):
        if str(ws.cell(r,cE).value or '').upper().startswith('COMIN') and str(ws.cell(r,cCom).value or '').upper()=='NO':
            ws.cell(r,cCom).value='SI'; break
    last=max(r for r in range(h+1,ws.max_row+1) if ws.cell(r,cN).value)
    nuevos=[('SI','HUANTA','Obrero','MASCULINO'),('SI','LIMA','Empleado','FEMENINO'),('NO','HUANTA','Obrero','MASCULINO'),('NO','Ayacucho','Obrero','FEMENINO'),('NO','VENEZUELA','Empleado','MASCULINO'),('NO','LIMA','Obrero',None)] if extra_new else []
    for i,(com,dep,cat,sx) in enumerate(nuevos):
        r=last+1+i
        for c in range(1,ws.max_column+1):
            src=ws.cell(last,c); dst=ws.cell(r,c); dst._style=copy.copy(src._style)
        ws.cell(r,cE).value='MINERA PRUEBA NUEVA S.A.C.'; ws.cell(r,cN).value='PRUEBA APELLIDO NOMBRE%d'%i; ws.cell(r,cS).value=sx; ws.cell(r,cC).value=cat; ws.cell(r,cCom).value=com; ws.cell(r,cD).value=dep
        ws.cell(r,cD+1).value=dep
    wb.save(f'Fuerza Laboral PALLANCATA - {mes_nom} {anio}{out_suffix}.xlsx')
    # SELENE
    wb=openpyxl.load_workbook(SRC+'Fuerza Laboral SELENE Octubre-  2026 (4).xlsx')
    ren(wb,'OCT',mes_tag)
    ws=[w for w in wb.worksheets if w.title.startswith('HC EECC')][0]
    h,vals=hdr(ws); cE=col(vals,'EMPRESA'); cN=col(vals,'APELLIDOS'); cS=col(vals,'SEXO'); cC=col(vals,'CATEGORIA'); cCom=col(vals,'COMUNIDAD'); cD=col(vals,'DEPARTAMENTO')
    last=max(r for r in range(h+1,ws.max_row+1) if ws.cell(r,cN).value)
    for i,(com,dep,cat,sx) in enumerate([('NO','ANDAHUAYLAS','Obrero','MASCULINO'),('NO','CUSCO','Empleado','FEMENINO'),('SI','APURIMAC','Obrero','MASCULINO')]):
        r=last+1+i
        for c in range(1,ws.max_column+1): ws.cell(r,c)._style=copy.copy(ws.cell(last,c)._style)
        ws.cell(r,cE).value='EPICA'; ws.cell(r,cN).value='SEL PRUEBA %d'%i; ws.cell(r,cS).value=sx; ws.cell(r,cC).value=cat; ws.cell(r,cCom).value=com; ws.cell(r,cD).value=dep
    wb.save(f'Fuerza Laboral SELENE {mes_nom}- {anio}{out_suffix}.xlsx')
gen('NOV','Noviembre',2026,'')
gen('DIC','Diciembre',2026,'',extra_new=True)
gen('ENE','Enero',2027,'',extra_new=True)
print('ok')
