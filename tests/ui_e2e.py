import asyncio, os
from playwright.async_api import async_playwright
M='/home/claude/m/'
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(executable_path='/usr/bin/google-chrome',args=['--no-sandbox'])
        pg=await b.new_page(viewport={'width':1400,'height':1000}, accept_downloads=True)
        errs=[]; pg.on('pageerror',lambda e: errs.append(str(e))); pg.on('console',lambda m: errs.append('console:'+m.text) if m.type=='error' else None)
        await pg.goto('http://localhost:8765/index.html'); await pg.wait_for_timeout(800)
        # semanal
        await pg.set_input_files('#sFile',['/home/claude/data/evento.xlsx'])
        await pg.wait_for_timeout(2500)
        await pg.screenshot(path='/tmp/ui_sem.png',full_page=False)
        async with pg.expect_download() as d: await pg.click('#sGo')
        dl=await d.value; await dl.save_as('/tmp/ui_semanal.xlsx'); print('semanal',dl.suggested_filename)
        # mensual
        await pg.click('button[data-t=mensual]')
        await pg.select_option('#mMes','10')
        files=[M+'Fuerza Laboral PALLANCATA - Octubre 2026 (4).xlsx','/home/claude/data/evento.xlsx',M+'INPListaExcel (1).xls',M+'1. CPI - SSCC - OCTUBRE (1).xlsx',M+'6. CPI - SALUD E HIGIENE- OCTUBRE..xlsx',M+'COF-DGG14-07 CPI Pallancata - Selene OCTUBRE (4).xlsx',M+'INFORMEE SEGURIDAD OCTUBRE.docx']
        await pg.set_input_files('#mFile',files)
        await pg.wait_for_function("!document.querySelector('#mLoading')",timeout=120000)
        pg.on('dialog',lambda d: asyncio.ensure_future(d.accept()))
        await pg.wait_for_timeout(500)
        print(await pg.inner_text('#mSlots'))
        await pg.click('#mGoIgual' if await pg.is_disabled('#mGo1') else '#mGo1'); await pg.wait_for_timeout(4000)
        await pg.screenshot(path='/tmp/ui_m2.png',full_page=True)
        await pg.click('#mSteps button[data-s="3"]'); await pg.wait_for_timeout(800)
        await pg.screenshot(path='/tmp/ui_m3.png',full_page=True)
        await pg.click('#mSteps button[data-s="4"]'); await pg.wait_for_timeout(1500)
        await pg.screenshot(path='/tmp/ui_m4.png',full_page=True)
        for k in ['ej','me','in','ax','cpi']:
            async with pg.expect_download(timeout=60000) as d: await pg.click(f'[data-dl={k}]')
            dl=await d.value; await dl.save_as('/tmp/ui_'+k+os.path.splitext(dl.suggested_filename)[1]); print(k, dl.suggested_filename)
        print('ERRS',errs[:10])
        await b.close()
asyncio.run(main())
