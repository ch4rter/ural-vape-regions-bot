"""Optional local-only browser smoke test with disposable demo data; no real API/token."""
import asyncio
import json
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from aiohttp import web
from playwright.async_api import async_playwright, expect
from salary import SalaryDB, now
from salary_web import create_app
from tests.test_salary import signed


async def main():
    base=Path(__file__).resolve().parents[1]
    class Materials:
        def authorize_user(self,user,username=None):return user==10
        def user_sales_channel(self,user):return ('Валера','channel-a') if user==10 else None
        def list_access_users(self):return []
    with tempfile.TemporaryDirectory() as temp:
        root=Path(temp); (root/'classifications').mkdir()
        categories=['OGGO','Космо','Эльфлик + LM','Разки','Железо']
        settings={name:{'plan':str(plan),'rate':str(rate)} for name,plan,rate in zip(categories,[2000000,1000000,1500000,500000,1500000],[4,3,3,3,2])}
        month=now()[:7]
        (root/'classifications'/f'{month}.json').write_text(json.dumps({'categories':categories+['Не учитывать'],'folders':{'folder':'OGGO'}}),encoding='utf-8')
        db=SalaryDB(root/'salary.sqlite3')
        db.update(10,month,10,'settings',settings=settings)
        db.update(10,month,10,'refresh',snapshot=dict(amounts=dict(zip(categories,map(str,[1500000,750000,1200000,450000,1300000]))),revenue='5200000',updated_at=now(),channel_href='channel-a',documents=[],unknown=[]))
        for i in range(6):
            m=f'2026-{6+i:02d}'
            db.update(10,m,10,'settings',settings=settings)
            db.update(10,m,10,'actual',actual=str(128000+i*6000),closed=None)
        app=create_app(Materials(),db,'test-token','',root,{99},base/'salary_static')
        runner=web.AppRunner(app);await runner.setup();site=web.TCPSite(runner,'127.0.0.1',18765);await site.start()
        try:
            async with async_playwright() as p:
                binary=Path(os.environ['LOCALAPPDATA'])/'ms-playwright/chromium-1181/chrome-win/chrome.exe'
                browser=await p.chromium.launch(executable_path=str(binary),headless=True)
                page=await browser.new_page(viewport={'width':390,'height':844},device_scale_factor=1)
                await page.route('https://telegram.org/**',lambda route:route.abort())
                await page.add_init_script('window.Telegram={WebApp:{initData:'+json.dumps(signed())+',ready(){},expand(){},BackButton:{hide(){},show(){},onClick(){}},enableClosingConfirmation(){},disableClosingConfirmation(){}}}')
                errors=[];page.on('pageerror',lambda error:errors.append(str(error)))
                await page.goto('http://127.0.0.1:18765')
                await page.wait_for_selector('#app:not([hidden])')
                assert await page.locator('#salary').inner_text()=='158\u00a0000 ₽'
                for width in [320,390,430,900]:
                    await page.set_viewport_size({'width':width,'height':844})
                    for tab in ['overview','categories','history']:
                        await page.locator(f'.salary-tabs [data-tab="{tab}"]').click()
                        assert await page.evaluate('document.documentElement.scrollWidth <= innerWidth'),(width,tab)
                await page.set_viewport_size({'width':390,'height':844})
                assert await page.locator('nav button').count()==1
                await page.locator('.salary-tabs [data-tab="overview"]').click()
                overview=await page.locator('#overview').inner_text()
                assert all(text not in overview.lower() for text in ['цель','гаранти','до цели'])
                await page.locator('#month-next').click()
                year,month_number=map(int,month.split('-'))
                next_month=f'{year+month_number//12:04d}-{month_number%12+1:02d}'
                await expect(page.locator('#month')).to_have_value(next_month)
                await expect(page.locator('#salary')).to_have_text('80\u00a0000 ₽')
                await page.locator('#month-prev').click()
                await expect(page.locator('#month')).to_have_value(month)
                await expect(page.locator('#salary')).to_have_text('158\u00a0000 ₽')
                await page.locator('.salary-tabs [data-tab="categories"]').click()
                await page.locator('.rate-input').first.fill('5')
                await page.locator('#save-settings').click()
                await expect(page.locator('#notice')).to_contain_text('сохранены')
                await page.locator('#salary-home').click()
                assert '173' in await page.locator('#salary').inner_text()
                await page.locator('#actual-open').click()
                await page.locator('#actual-input').fill('170000')
                await page.locator('#actual-form button[type=submit]').click()
                await page.wait_for_selector('#actual-dialog:not([open])',state='attached')
                assert await page.locator('#refresh').is_disabled()
                out=base/'output'/'salary-tma';out.mkdir(parents=True,exist_ok=True)
                for tab in ['overview','categories','history']:
                    await page.locator(f'.salary-tabs [data-tab="{tab}"]').click()
                    await page.screenshot(path=str(out/f'{tab}.png'),full_page=True)
                assert not errors,errors
                await browser.close()
                print('Browser smoke OK: auth, 4 widths x 3 tabs, settings, calculation, actual salary, freeze. Screenshots: output/salary-tma')
        finally:
            await runner.cleanup()


if __name__=='__main__':asyncio.run(main())
