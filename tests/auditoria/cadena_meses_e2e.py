import asyncio, os, glob, zipfile, shutil
from playwright.async_api import async_playwright
B='/mnt/user-data/uploads/INFORME MENSUAL LOGICA/DOCUMENTACION REQUERIDA/'
AU='/home/claude/audit/'
comunes=glob.glob(B+'CPI/CPIs OCTUBRE/*.xlsx')+[B+'INDICADORES/DOCUMENTOS QUE SE NECESITA/INPListaExcel (1).xls',B+'Informe de salud e higiene/INFORMEE SEGURIDAD OCTUBRE.docx',B+'Informe de salud e higiene/PPT_INFORMEE_OCTUBRE (1).pptx']
async def mes(pg, files, out, atp=False):
    await pg.goto('http://localhost:8765/index.html'); await pg.wait_for_timeout(500)
    await pg.click('button[data-t=mensual]')
    await pg.set_input_files('#mFile',files)
    await pg.wait_for_function("!document.querySelector('#mLoading')",timeout=300000); await pg.wait_for_timeout(400)
    print(out,'| mes',await pg.input_value('#mMes'),await pg.input_value('#mAnio'),'|',await pg.inner_text('#mFalta'))
    await pg.click('#mGo1'); await pg.wait_for_selector('#m2:not(.hide)',timeout=180000); await pg.wait_for_timeout(800)
    if atp:
        await pg.click('#mEvAdd'); await pg.wait_for_timeout(300)
        await pg.select_option('#mEv select[data-k=clase]','ATP'); await pg.wait_for_timeout(300)
        await pg.select_option('#mEv select[data-k=empresa]',index=1); await pg.wait_for_timeout(300)
        await pg.select_option('#mEv select[data-k=tipoTabla]','5'); await pg.wait_for_timeout(300)
        await pg.fill('#mEv input[data-k=dias]','5'); await pg.press('#mEv input[data-k=dias]','Tab'); await pg.wait_for_timeout(500)
    for u in ['PALLANCATA','SELENE']:
        await pg.click(f'#mUni button[data-u={u}]'); await pg.wait_for_timeout(500)
        print('  ',u,(await pg.inner_text('#mKpis')).replace('\n',' '))
        w=await pg.inner_text('#mWarn'); print('   avisos:',w.replace('\n',' | ')[:600])
    await pg.click('#mSteps button[data-s="4"]'); await pg.wait_for_timeout(1200)
    async with pg.expect_download(timeout=300000) as d: await pg.click('#mZip')
    dl=await d.value; p=AU+out+'.zip'; await dl.save_as(p)
    d2=AU+out; shutil.rmtree(d2,ignore_errors=True); zipfile.ZipFile(p).extractall(d2)
    return glob.glob(d2+'/**/*.*',recursive=True)
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(executable_path='/usr/bin/google-chrome',args=['--no-sandbox'])
        pg=await b.new_page(viewport={'width':1400,'height':1000},accept_downloads=True)
        errs=[]; pg.on('pageerror',lambda e: errs.append(str(e)))
        nov=await mes(pg,[AU+'Fuerza Laboral PALLANCATA - Noviembre 2026.xlsx',AU+'Fuerza Laboral SELENE Noviembre- 2026.xlsx']+comunes,'NOV',atp=True)
        prev=[f for f in nov if '/ANEXOS MEM/' in f or '/INDICADORES/' in f or '/CPI/' in f]
        dic=await mes(pg,[AU+'Fuerza Laboral PALLANCATA - Diciembre 2026.xlsx',AU+'Fuerza Laboral SELENE Diciembre- 2026.xlsx']+comunes+prev,'DIC')
        prev=[f for f in dic if '/ANEXOS MEM/' in f or '/INDICADORES/' in f or '/CPI/' in f]
        ene=await mes(pg,[AU+'Fuerza Laboral PALLANCATA - Enero 2027.xlsx',AU+'Fuerza Laboral SELENE Enero- 2027.xlsx']+comunes+prev,'ENE')
        print('ERRS',errs); await b.close()
asyncio.run(main())
