import openpyxl, glob, calendar, sys
sys.path.insert(0,'.'); from oracle import *
MESES=['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SETIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE']
casos=[('NOV',11,2026,'Noviembre'),('DIC',12,2026,'Diciembre'),('ENE',1,2027,'Enero')]
fallos=0
def ok(c,msg):
    global fallos
    if not c: fallos+=1; print('   ✗',msg)
prevHH={}
for tag,mes,anio,mn in casos:
    dias=calendar.monthrange(anio,mes)[1]
    print('=====',tag,mes,anio)
    for U,reg,fl in [('Pallancata','AYACUCHO',f'Fuerza Laboral PALLANCATA - {mn} {anio}.xlsx'),('Selene','APURIMAC',f'Fuerza Laboral SELENE {mn}- {anio}.xlsx')]:
        o=leer(fl,reg,dias)
        ax=openpyxl.load_workbook(glob.glob(f'rc_{tag}/4.-*{U}*.xlsx')[0],data_only=True)
        A=ax['Anexo A']
        rows=[]; r=8
        while not str(A.cell(r,2).value or '').upper().startswith('TOTAL'): 
            if A.cell(r,4).value: rows.append((A.cell(r,4).value,[A.cell(r,c).value or 0 for c in range(5,21)],A.cell(r,21).value,A.cell(r,23).value))
            r+=1
        tot=[A.cell(r,c).value for c in range(5,21)]
        # titular
        ok(rows[0][1]==o['cia'],f'{U} Anexo A titular {rows[0][1]} vs {o["cia"]}')
        # contratistas: comparar por empresa (emparejando por total y conteos)
        gen={K(n):v for n,v,_,_ in rows[1:]}
        for e,v in o['A'].items():
            base=v[:16]; extra=v[16:]
            cand=[n for n in gen if all(g>=b for g,b in zip(gen[n],base)) and sum(gen[n])==sum(base)+len(extra)]
            ok(len(cand)>=1,f'{U} empresa {e} conteos {base}+{len(extra)} sin coincidencia en Anexo A')
        ok(len(rows)-1==len(o['A']),f'{U} N° empresas Anexo A {len(rows)-1} vs {len(o["A"])}')
        ok(sum(tot)==sum(sum(v[:16])+len(v[16:]) for v in o['A'].values())+sum(o['cia']),f'{U} total Anexo A')
        ok(all(abs((u or 0)-(w or 0)*dias*8)<0.5 for _,_,u,w in rows),f'{U} HH Anexo A con {dias} días')
        # horas hombre
        H=ax['HORAS H. ACUM']; r=10
        while not str(H.cell(r,2).value or '').upper().startswith('TOTAL'): r+=1
        hhmes=H.cell(r,2+mes).value; hhacum=H.cell(r,15).value
        ok(abs(hhmes-o['hh'])<0.5,f'{U} HH mes {hhmes} vs oráculo {o["hh"]}')
        esp_acum=(prevHH.get(U,0) if mes!=1 else 0)+o['hh']
        if U in prevHH or mes==1: ok(abs(hhacum-esp_acum)<0.5,f'{U} HH acumulada {hhacum} vs {esp_acum}')
        prevHH[U]=hhacum
        ok(MESES[mes-1] in str(H.cell(7,2+mes).value or '').upper(),f'{U} encabezado de mes HH')
        ok(str(anio) in str(H['B4'].value),f'{U} año en HH B4: {H["B4"].value}')
        # meses posteriores vacíos y, en enero, meses del año anterior limpios
        ok(all(not H.cell(r,2+k).value for k in range(mes+1,13)),f'{U} meses posteriores vacíos')
        # Anexo 28: totales vs HH y títulos
        S=ax['Anexo 28']; t=next(rr for rr in range(15,200) if str(S.cell(rr,2).value or '').upper()=='TOTAL')
        ok(abs(S.cell(t,20).value-hhmes)<0.5,f'{U} Anexo 28 HH mes')
        ok(abs(S.cell(t,21).value-hhacum)<0.5,f'{U} Anexo 28 HH acum {S.cell(t,21).value} vs {hhacum}')
        ok(MESES[mes-1] in str(S['D7'].value).upper() and str(anio) in str(S['D7'].value),f'{U} título Anexo 28: {S["D7"].value}')
        bad=[S.cell(16,c).value for c in range(18,27) if S.cell(16,c).value and K(S.cell(16,c).value) in MESES+['AGSOTO'] and K(S.cell(16,c).value)!=MESES[mes-1]]
        ok(not bad,f'{U} títulos fila 16 Anexo 28 {bad}')
        emp_tot=S.cell(t,3).value+S.cell(t,4).value
        # empresas nuevas presentes en todos los anexos
        for sh in ['Anexo 24','Anexo 25','Anexo 26','Anexo 27','Anexo 28']:
            names=[K(S2.value) for S2 in ax[sh]['B'] if S2.value]
            ok(any('PRUEBA NUEVA' in n for n in names)==any('PRUEBA NUEVA' in e for e in o['A']),f'{U} empresa nueva en {sh}')
        for sh in ['Anexo 24','Anexo 25','Anexo 26','Anexo 27']:
            ok(MESES[mes-1] in str(ax[sh]['E7'].value).upper(),f'{U} título {sh}: {ax[sh]["E7"].value}')
        # Indicadores
        I=openpyxl.load_workbook(glob.glob(f'rc_{tag}/3.-*{U}*.xlsx')[0],data_only=True).active
        ok(str(anio) in str(I['B1'].value),f'{U} Indicadores B1 {I["B1"].value}')
        ok(abs((I.cell(8,2+mes).value or 0)-hhmes)<0.5,f'{U} Indicadores HHT {MESES[mes-1]} {I.cell(8,2+mes).value}')
        if mes==1: ok(all(not I.cell(8,2+k).value for k in range(2,13)),f'{U} Indicadores: año nuevo limpio')
        else: ok(all(I.cell(8,2+k).value for k in range(1,mes+1)),f'{U} Indicadores: historial de meses previos presente')
        ok(I['B28'].value==MESES[mes-1],f'{U} Indicadores B28 {I["B28"].value}')
        print(f'  {U}: Anexo A {len(rows)-1} empresas · HH mes {hhmes:,.0f} (oráculo {o["hh"]:,.0f}) · HH acum {hhacum:,.0f} · trabajadores {emp_tot}')
    C=openpyxl.load_workbook(glob.glob(f'rc_{tag}/COF*.xlsx')[0],data_only=True)
    ok(MESES[mes-1] in C.sheetnames,f'CPI hoja del mes {C.sheetnames}')
    R=C['RESUMEN ']; vals=[R.cell(4+m,3).value for m in range(1,13)]
    # población del mes = la de cada CPI de área (octubre como insumo: 20,31,49,8,65,300,24,5,14,0,2 = 518)
    ok(vals[mes-1] and abs(vals[mes-1]-95.03243243)<0.001,f'CPI RESUMEN mes {vals}')
    hs=C[MESES[mes-1]]; pobs=[hs.cell(r,3).value for r in range(39,50)]
    ok(pobs==[20,31,49,8,65,300,24,2,14,0,5],f'CPI población por área {pobs}')
    if mes==1: ok(all(v in (None,0) for v in vals[1:]),f'CPI año nuevo limpio {vals}')
    else: ok(all(v for v in vals[:mes]),f'CPI historial {vals}')
    print('  CPI', [round(v,2) if v else None for v in vals])
print('FALLOS:',fallos)
