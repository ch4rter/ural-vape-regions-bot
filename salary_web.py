"""Same-origin Mini App API, authenticated by Telegram initData on every request."""
from __future__ import annotations

import asyncio
import hashlib
import hmac
import json
import logging
import time
from pathlib import Path
from urllib.parse import parse_qsl

from aiohttp import web

from salary import SalaryDB, calculate, categories_for, fetch_snapshot, month_value, now, number


def validate_init_data(raw: str, token: str, clock: float | None = None) -> dict:
    try:
        pairs = parse_qsl(raw, strict_parsing=True)
        data = dict(pairs)
        if len(pairs) != len(data) or len(raw) > 16000:
            raise ValueError()
        signature = data.pop('hash')
        check = '\n'.join(f'{key}={value}' for key,value in sorted(data.items()))
        secret = hmac.new(b'WebAppData', token.encode(), hashlib.sha256).digest()
        expected = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(signature, expected):
            raise ValueError()
        age = (time.time() if clock is None else clock) - int(data['auth_date'])
        if age < -30 or age > 43200:
            raise ValueError()
        user = json.loads(data['user'])
        if not isinstance(user.get('id'), int) or isinstance(user['id'], bool) or user['id'] <= 0:
            raise ValueError()
        return user
    except (ValueError, KeyError, TypeError):
        raise web.HTTPUnauthorized(text='Откройте приложение заново из бота.') from None


def create_app(materials, db: SalaryDB, token: str, ms_token: str, root: Path,
               admin_ids: set[int], static: Path) -> web.Application:
    jobs = {}
    limiter = asyncio.Semaphore(1)

    @web.middleware
    async def guard(request, handler):
        try:
            if request.path.startswith('/api/'):
                raw = request.headers.get('Authorization', '')
                if not raw.startswith('tma '):
                    raise web.HTTPUnauthorized(text='Откройте «Моя зарплата» в личном чате с ботом.')
                user = validate_init_data(raw[4:], token)
                if user['id'] not in admin_ids and not materials.authorize_user(user['id'], user.get('username')):
                    raise web.HTTPForbidden(text='Доступ разрешён только сотрудникам.')
                request['actor'] = user
            response = await handler(request)
        except web.HTTPException as error:
            response = web.json_response({'error': error.text}, status=error.status)
        except ValueError as error:
            response = web.json_response({'error': str(error)}, status=400)
        except Exception:
            logging.exception('Salary API request failed: %s', request.path)
            response = web.json_response({'error': 'Не удалось выполнить действие. Повторите позже.'}, status=500)
        response.headers['Cache-Control'] = 'no-store'
        response.headers['X-Content-Type-Options'] = 'nosniff'
        response.headers['Referrer-Policy'] = 'no-referrer'
        response.headers['Content-Security-Policy'] = (
            "default-src 'self'; script-src 'self' https://telegram.org; "
            "style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; "
            "object-src 'none'; base-uri 'none'; form-action 'none'"
        )
        return response

    app = web.Application(middlewares=[guard], client_max_size=65536)

    def owner(request, values):
        actor = request['actor']
        try:
            target = int(values.get('owner', actor['id']))
        except (ValueError, TypeError):
            raise web.HTTPBadRequest(text='Некорректный сотрудник.')
        if target != actor['id'] and actor['id'] not in admin_ids:
            raise web.HTTPForbidden(text='Доступен только ваш расчёт.')
        channel = materials.user_sales_channel(target)
        if not channel:
            raise web.HTTPForbidden(text='Администратор должен привязать вам канал продаж в разделе «Сотрудники и команды».')
        return target, channel

    def view(target, month, channel):
        record = db.get(target, month)
        cats = categories_for(root, month)
        settings = record['settings']
        inherited = False
        if record['version'] == 0:
            settings = {k:v for k,v in db.previous_settings(target, month).items() if k in cats}
            inherited = bool(settings)
        snapshot = record['snapshot']
        if snapshot and snapshot['channel_href'] != channel[1] and not record['closed']:
            snapshot = None
        result = record['closed'] or calculate(settings, snapshot, cats)
        job = jobs.get((target,month))
        return dict(month=month, owner=target, channel=channel[0], version=record['version'],
                    result=result, actual=record['actual'], comment=record['comment'],
                    closed=bool(record['closed']), inherited=inherited,
                    classification=bool(cats),
                    refreshing=bool(job and not job['task'].done()),
                    refresh_error=job.get('error') if job else None)

    async def bootstrap(request):
        actor = request['actor']
        users = []
        if actor['id'] in admin_ids:
            users = [dict(id=u.telegram_id, name=u.sales_channel_name)
                     for u in materials.list_access_users() if u.telegram_id and u.sales_channel_href]
        channel = materials.user_sales_channel(actor['id'])
        return web.json_response(dict(user=dict(id=actor['id'], name=actor.get('first_name', 'Сотрудник')),
                                      users=users, has_channel=bool(channel), month=now()[:7]))

    async def get_month(request):
        target, channel = owner(request, request.query)
        month = month_value(request.query.get('month', now()[:7]))
        return web.json_response(view(target,month,channel))

    async def history(request):
        target, channel = owner(request,request.query)
        rows = []
        for month in db.months(target)[-120:]:
            record = db.get(target,month)
            snapshot = record['snapshot']
            result = record['closed'] or calculate(record['settings'], snapshot, list(record['settings']))
            rows.append(dict(month=month, actual=record['actual'], comment=record['comment'],
                             salary=result['salary'] if result['updated_at'] else None,
                             plan=result['plan_total'] if record['settings'] else None,
                             revenue=result['revenue'] if result['updated_at'] else None,
                             closed=bool(record['closed'])))
        return web.json_response({'rows':rows})

    async def mutate(request):
        values = await request.json()
        if not isinstance(values,dict):
            raise ValueError('Ожидался объект настроек.')
        target, channel = owner(request,values)
        month = month_value(values.get('month'))
        action = request.match_info['action']
        actor = request['actor']['id']
        version = values.get('version')
        if not isinstance(version,int):
            raise ValueError('Обновите страницу перед сохранением.')
        current = view(target,month,channel)
        if action == 'settings':
            settings = values.get('settings')
            cats = categories_for(root,month)
            if not isinstance(settings,dict) or not cats:
                raise ValueError('Для месяца нужна классификация из премиального отчёта.')
            checked = {}
            for name, config in settings.items():
                if name not in cats or not isinstance(config,dict):
                    raise ValueError('Неизвестная категория.')
                rate = number(config.get('rate',0), '100', 4)
                if name == 'Не классифицировано' and float(rate):
                    raise ValueError('Сначала классифицируйте товары без категории.')
                checked[name] = dict(plan=number(config.get('plan',0)),rate=rate)
            db.update(target,month,actor,action,version,settings=checked)
        elif action == 'actual':
            if month > now()[:7]:
                raise ValueError('Нельзя зафиксировать зарплату за будущий месяц.')
            comment = str(values.get('comment','')).strip()
            if len(comment)>1000:
                raise ValueError('Комментарий — до 1000 символов.')
            db.update(target,month,actor,action,version,actual=number(values.get('actual')),
                      comment=comment,closed=current['result'])
        elif action == 'reopen':
            db.update(target,month,actor,action,version,closed=None)
        else:
            raise web.HTTPNotFound()
        return web.json_response(view(target,month,channel))

    async def refresh(request):
        values = await request.json()
        target,channel = owner(request,values)
        month = month_value(values.get('month'))
        record = db.get(target,month)
        if record['closed']:
            raise ValueError('Месяц зафиксирован. Откройте его для пересчёта.')
        if not categories_for(root,month):
            raise ValueError('Загрузите классификацию этого месяца в премиальном отчёте бота.')
        if month > now()[:7]:
            raise ValueError('Отгрузки за будущий месяц ещё недоступны.')
        if not ms_token:
            raise ValueError('Не настроено подключение к МоемуСкладу.')
        key=(target,month)
        job=jobs.get(key)
        if job and (not job['task'].done() or time.monotonic()-job['started']<60):
            return web.json_response(view(target,month,channel))
        # Bound the queue and the actual API workload independently of user count.
        if sum(not j['task'].done() for j in jobs.values()) >= 8:
            raise web.HTTPTooManyRequests(text='Несколько расчётов уже выполняются. Повторите чуть позже.')
        for old in [k for k,j in jobs.items() if j['task'].done() and time.monotonic()-j['started']>3600]:
            del jobs[old]
        job={'started':time.monotonic(),'error':None}

        async def run():
            try:
                async with limiter:
                    snapshot=await asyncio.to_thread(fetch_snapshot,ms_token,root,month,channel)
                # The employee might have saved settings/closed the month while loading.
                if materials.user_sales_channel(target) != channel:
                    raise ValueError('Канал продаж изменился. Обновите страницу.')
                latest=db.get(target,month)
                if latest['closed']:
                    raise ValueError('Месяц зафиксирован во время загрузки. Снимок сохранён без изменений.')
                changes={'snapshot':snapshot}
                if latest['version']==0:
                    changes['settings']={k:v for k,v in db.previous_settings(target,month).items()
                                         if k in categories_for(root,month)}
                db.update(target,month,request['actor']['id'],'refresh',latest['version'],**changes)
            except Exception:
                logging.exception('Salary refresh failed for user=%s month=%s',target,month)
                job['error']='Не удалось обновить отгрузки. Предыдущий расчёт сохранён. Повторите позже.'
        job['task']=asyncio.create_task(run())
        jobs[key]=job
        return web.json_response(view(target,month,channel),status=202)

    async def page(request):
        name=request.match_info.get('name','index.html')
        if name not in {'index.html','app.js','style.css','logo.svg'}:
            raise web.HTTPNotFound()
        return web.FileResponse(static/name)

    async def cleanup(app):
        tasks=[job['task'] for job in jobs.values() if not job['task'].done()]
        for task in tasks:
            task.cancel()
        await asyncio.gather(*tasks,return_exceptions=True)

    app.on_cleanup.append(cleanup)
    async def health(request):
        return web.json_response({'ok':True})

    app.router.add_get('/health',health)
    app.router.add_get('/api/bootstrap',bootstrap)
    app.router.add_get('/api/month',get_month)
    app.router.add_get('/api/history',history)
    app.router.add_post('/api/refresh',refresh)
    app.router.add_post('/api/{action:settings|actual|reopen}',mutate)
    app.router.add_get('/',page)
    app.router.add_get('/{name}',page)
    return app


async def start_salary_web(materials, token, ms_token, root, admin_ids, base, host, port):
    db=SalaryDB(base/'data'/'salary.sqlite3')
    runner=web.AppRunner(create_app(materials,db,token,ms_token,root,admin_ids,base/'salary_static'), access_log=None)
    await runner.setup()
    await web.TCPSite(runner,host,port).start()
    logging.info('Salary Mini App started on port %s',port)
    return runner
