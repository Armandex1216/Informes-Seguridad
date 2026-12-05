import asyncio, os, glob, zipfile
from playwright.async_api import async_playwright
B='/mnt/user-data/uploads/INFORME MENSUAL LOGICA/DOCUMENTACION REQUERIDA/'
files=[f for f in glob.glob(B+'**/*',recursive=True) if os.path.isfile(f)]
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(executable_path='/usr/bin/google-chrome',args=['--no-sandbox'])
        pg=await b.new_page(viewport={'width':1400,'height':1000},accept_downloads=True)
        errs=[]; pg.on('pageerror',lambda e: errs.append(str(e))); pg.on('console',lambda m: errs.append('c:'+m.text) if m.type=='error' else None)
        await pg.goto('http://localhost:8765/index.html'); await pg.wait_for_timeout(600)
        await pg.click('button[data-t=mensual]')
        await pg.set_input_files('#mFile',files)
        await pg.wait_for_function("!document.querySelector('#mLoading')",timeout=240000)
        await pg.wait_for_timeout(500)
        print('FALTA:',await pg.inner_text('#mFalta')); print('MES',await pg.input_value('#mMes'),await pg.input_value('#mAnio'))
        await pg.screenshot(path='/tmp/u1.png',full_page=True)
        await pg.click('#mGo1'); await pg.wait_for_selector('#m2:not(.hide)',timeout=120000); await pg.wait_for_timeout(1500)
        await pg.screenshot(path='/tmp/u2.png',full_page=True)
        await pg.click('#mUni button[data-u=SELENE]'); await pg.wait_for_timeout(800)
        print('SEL kpis',(await pg.inner_text('#mKpis')).replace('\n',' | '))
        await pg.click('#mSteps button[data-s="3"]'); await pg.wait_for_timeout(800)
        await pg.click('#mUni button[data-u=PALLANCATA]'); await pg.wait_for_timeout(800)
        await pg.screenshot(path='/tmp/u3.png',full_page=True)
        await pg.click('#mSteps button[data-s="4"]'); await pg.wait_for_timeout(1500)
        await pg.screenshot(path='/tmp/u4.png',full_page=True)
        async with pg.expect_download(timeout=180000) as d: await pg.click('#mZip')
        dl=await d.value; await dl.save_as('/tmp/entregables.zip'); print(dl.suggested_filename)
        print('ERRS',errs[:8]); await b.close()
asyncio.run(main())
