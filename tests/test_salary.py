import asyncio
import hashlib
import hmac
import json
import time
from urllib.parse import urlencode

import pytest
from aiohttp import web
from aiohttp.test_utils import TestClient, TestServer

from salary import SalaryDB, calculate, number
from salary_web import create_app, validate_init_data
from moysklad_bonus import _document_positions


def signed(user=10, token='test-token', stamp=None):
    values={'user':json.dumps({'id':user,'first_name':'Тест'}),'auth_date':str(stamp or int(time.time()))}
    check='\n'.join(f'{k}={v}' for k,v in sorted(values.items()))
    secret=hmac.new(b'WebAppData',token.encode(),hashlib.sha256).digest()
    values['hash']=hmac.new(secret,check.encode(),hashlib.sha256).hexdigest()
    return urlencode(values)


def test_auth_rejects_tampering_expiry_and_duplicate_fields():
    assert validate_init_data(signed(), 'test-token')['id']==10
    for raw in [signed().replace('10','11',1), signed(stamp=int(time.time())-50000),
                signed()+'&auth_date=1',signed(stamp=int(time.time())+600)]:
        with pytest.raises(web.HTTPUnauthorized):
            validate_init_data(raw,'test-token')


def test_salary_guarantee_decimal_and_plan_are_independent():
    settings={'A':{'plan':'1000000','rate':'2'},'B':{'plan':'500000','rate':'4'}}
    low=calculate(settings,{'amounts':{'A':'1000000','B':'1000000'}},['A','B'])
    assert low['premium']=='60000.00'
    assert low['salary']=='80000'
    assert low['top_up']=='20000.00'
    high=calculate(settings,{'amounts':{'A':'5000000','B':'1000000'}},['A','B'])
    assert high['salary']=='140000.00'
    settings['A']['plan']='99999999'
    assert calculate(settings,{'amounts':{'A':'5000000','B':'1000000'}},['A','B'])['salary']=='140000.00'
    assert number('1,005')=='1.01'
    for value in ['NaN','Infinity','-1',True]:
        with pytest.raises(ValueError):number(value)


def test_frozen_month_preserves_snapshot_and_versions(tmp_path):
    db=SalaryDB(tmp_path/'salary.sqlite3')
    db.update(10,'2026-11',10,'settings',0,settings={'A':{'rate':'2','plan':'500000'}})
    with pytest.raises(ValueError):db.update(10,'2026-11',10,'settings',0,settings={})
    db.update(10,'2026-11',10,'actual',1,actual='95000',closed={'salary':'80000'})
    with pytest.raises(ValueError):db.update(10,'2026-11',10,'refresh',snapshot={})
    assert db.get(10,'2026-11')['closed']['salary']=='80000'
    assert db.previous_settings(10,'2026-12')['A']['rate']=='2'
    db.update(10,'2026-11',10,'reopen',2,closed=None)
    assert db.get(10,'2026-11')['actual']=='95000'
    assert db.get(99,'2026-11')['actual'] is None
    with db.connect() as conn:assert conn.execute('select count(*) from salary_audit').fetchone()[0]==3


def test_document_positions_reads_all_pages():
    class Client:
        def _get_json(self,url,params):
            return {'rows':[{'quantity':1}], 'meta':{'nextHref':'page2'} if url=='page1' else {}}
    assert len(_document_positions({'positions':{'meta':{'href':'page1'}}},Client()))==2


def test_api_isolation_settings_and_freezing(tmp_path):
    class Materials:
        def authorize_user(self,user,username=None):return user in (10,20)
        def user_sales_channel(self,user):return ('Валера','channel-a') if user==10 else ('Вадим','channel-b') if user==20 else None
        def list_access_users(self):return []
    folder=tmp_path/'classifications';folder.mkdir()
    (folder/'2026-11.json').write_text(json.dumps({'categories':['A','Не учитывать'],'folders':{'folder':'A'}}),encoding='utf-8')
    db=SalaryDB(tmp_path/'salary.sqlite3')
    async def scenario():
        app=create_app(Materials(),db,'test-token','',tmp_path,{99},tmp_path)
        async with TestClient(TestServer(app)) as client:
            r=await client.get('/api/month');assert r.status==401
            headers={'Authorization':'tma '+signed()}
            r=await client.get('/api/month?owner=20&month=2026-11',headers=headers);assert r.status==403
            r=await client.get('/api/month?month=../../etc',headers=headers);assert r.status==400
            r=await client.post('/api/settings',headers=headers,json={'month':'2026-11','version':0,'settings':{'A':{'plan':'1000000','rate':'2'}}});assert r.status==200
            r=await client.post('/api/actual',headers=headers,json={'month':'2026-11','version':1,'actual':'85000','comment':'Итог'});assert r.status==200
            result=await r.json();assert result['closed'];assert result['actual']=='85000.00'
            r=await client.post('/api/settings',headers=headers,json={'month':'2026-11','version':2,'settings':{'A':{'rate':'3'}}});assert r.status==400
            r=await client.get('/api/history',headers=headers);result=await r.json();assert len(result['rows'])==1
            r=await client.get('/api/history',headers={'Authorization':'tma '+signed(20)});assert (await r.json())['rows']==[]
            r=await client.get('/api/history',headers={'Authorization':'tma '+signed(30)});assert r.status==403
    asyncio.run(scenario())


def test_refresh_deduplicates_and_preserves_a_closed_month(tmp_path, monkeypatch):
    import threading
    import salary_web
    class Materials:
        def authorize_user(self,user,username=None):return user==10
        def user_sales_channel(self,user):return ('Валера','channel-a')
    folder=tmp_path/'classifications';folder.mkdir()
    (folder/'2026-11.json').write_text(json.dumps({'categories':['A','Не учитывать'],'folders':{'folder':'A'}}),encoding='utf-8')
    db=SalaryDB(tmp_path/'salary.sqlite3')
    release=threading.Event();calls=[]
    def fetch(*args):
        calls.append(1)
        release.wait(5)
        return {'amounts':{'A':'1000'},'channel_href':'channel-a'}
    monkeypatch.setattr(salary_web,'fetch_snapshot',fetch)
    async def scenario():
        app=create_app(Materials(),db,'test-token','test-ms-token',tmp_path,{99},tmp_path)
        async with TestClient(TestServer(app)) as client:
            h={'Authorization':'tma '+signed()}
            for _ in range(2):
                r=await client.post('/api/refresh',headers=h,json={'month':'2026-11'})
                assert r.status in (200,202)
            r=await client.post('/api/actual',headers=h,json={'month':'2026-11','version':0,'actual':'90000'})
            assert r.status==200
            release.set()
            for _ in range(50):
                r=await client.get('/api/month?month=2026-11',headers=h)
                if not (await r.json())['refreshing']: break
                await asyncio.sleep(.02)
            assert len(calls)==1
            assert db.get(10,'2026-11')['snapshot'] is None
            assert db.get(10,'2026-11')['actual']=='90000.00'
    asyncio.run(scenario())
