# Cálculo independiente (no usa el código del sistema) para auditar los entregables generados
import openpyxl, unicodedata, calendar, glob, re
def K(s): return unicodedata.normalize('NFKD',' '.join(str(s or '').split()).upper()).encode('ascii','ignore').decode()
PROV={'AYACUCHO':{'AYACUCHO','HUAMANGA','HUANTA','LUCANAS','PARINACOCHAS','CORACORA','PUQUIO'},'APURIMAC':{'APURIMAC','ANDAHUAYLAS','ABANCAY','CHALHUANCA','AYMARAES','ANTABAMBA','GRAU','COTABAMBAS','CHINCHEROS'}}
PAIS={'VENEZUELA','CHILE','COLOMBIA','BOLIVIA','ECUADOR','ARGENTINA'}
FISC={'OSINERGMIN','SUNAFIL','OEFA','ANA','SENACE','MINEM','DREM','DIRESA','SUCAMEC','DIGESA'}
def cls(com,dep,reg):
    if K(com)=='SI': return 'L'
    d=K(dep)
    if d in PROV[reg]: return 'R'
    if d in PAIS: return 'X'
    return 'N'
def leer(f,reg,dias):
    wb=openpyxl.load_workbook(f,data_only=True)
    res={'A':{},'hh':0,'cia':[0]*16,'emp':0,'obr':0}
    idx=lambda cat,sx,c: ['O','E'].index(cat)*8+['M','F'].index(sx)*4+'LRNX'.index(c)
    for ws in wb.worksheets:
        t=K(ws.title)
        rows=list(ws.iter_rows(values_only=True))
        h=next((i for i,r in enumerate(rows[:15]) if any('APELLIDOS Y NOMBRES' in K(x) for x in r)),None)
        if t.startswith('HC EECC') and h is not None:
            H=[K(x) for x in rows[h]]
            cE=H.index('EMPRESA'); cN=next(i for i,x in enumerate(H) if x.startswith('APELLIDOS')); cS=H.index('SEXO'); cC=next(i for i,x in enumerate(H) if x.startswith('CATEGORIA')); cCo=H.index('COMUNIDAD'); cD=H.index('DEPARTAMENTO')
            last=''
            for r in rows[h+1:]:
                if not r[cN]: continue
                e=K(r[cE]) or last; last=e
                cat='O' if K(r[cC]).startswith('OBR') else 'E'; sx='F' if K(r[cS]).startswith('F') else 'M'
                if not K(r[cS]):  # sin sexo: mismo criterio de nombre del sistema no se replica; se cuenta aparte
                    sx='?'
                res['A'].setdefault(e,[0]*16)
                if sx!='?': res['A'][e][idx(cat,sx,cls(r[cCo],r[cD],reg))]+=1
                else: res['A'][e].append(('?',cat,cls(r[cCo],r[cD],reg)))
                res['emp' if cat=='E' else 'obr']+=1
        if (t.startswith('CIA')) and h is not None:
            H=[K(x) for x in rows[h]]
            cT=H.index('TIPO (EMPLEADO U OBRERO)'); cS=H.index('SEXO'); cCo=next(i for i,x in enumerate(H) if 'COMUNIDAD' in x); cD=H.index('DEPARTAMENTO'); cN=next(i for i,x in enumerate(H) if x.startswith('APELLIDOS'))
            for r in rows[h+1:]:
                if not r[cN]: continue
                tp=K(r[cT]); cat='O' if tp.startswith('OBR') else 'E'
                res['emp' if cat=='E' else 'obr']+=1
                if tp.startswith('PRACT'): continue
                sx='F' if K(r[cS]).startswith('F') else 'M'
                res['cia'][idx(cat,sx,cls(r[cCo],r[cD],reg))]+=1
        if ('VISITA' in t or 'EVENTUAL' in t):
            hh=next((i for i,r in enumerate(rows[:15]) if 'EMPRESA' in [K(x) for x in r] and any(K(x)=='DIAS' for x in r)),None)
            if hh is None: continue
            H=[K(x) for x in rows[hh]]; cE=H.index('EMPRESA'); cD=H.index('DIAS')
            for r in rows[hh+1:]:
                if not K(r[cE]): continue
                if any(w in FISC for w in re.split(r'[^A-Z]+',K(r[cE]))): continue
                d=r[cD]; d=round(d) if isinstance(d,(int,float)) and d>0 else 1
                res['hh']+=d*8
    res['hh']+=(res['emp']+res['obr'])*8*dias
    return res
