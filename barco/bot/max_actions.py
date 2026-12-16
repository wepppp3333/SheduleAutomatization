"""Human-confirmed MAX proposals. Never submit automatically or retry uncertain POSTs."""
import asyncio
import logging
from uuid import UUID

import httpx

from barco.paths import config_path
from barco.observer.agent import load_config
from barco.observer.policy import configured_target, PROFILE_ACTIONS, confirmation_is_dry_run
from barco.observer.store import ObserverStore, DATABASE
from barco.observer.rules import Decision

logger = logging.getLogger('barco-max-confirmations')
ROUTES = {'current': ('/player/shutdown-and-schedule', 'shutdown-and-schedule'),
          'pause15': ('/player/stop-and-resume-later', 'stop-and-resume-later'),
          'queue_on': ('/player/enable-schedule', 'enable-schedule'),
          'stop_off': ('/player/stop-and-disable-schedule', 'stop-and-disable-schedule')}


async def handle_confirmation(update, credentials, allowed_users, path=DATABASE):
    query = update.callback_query
    user = update.effective_user
    # Buttons are delivered only to allowlisted private Telegram recipients.
    if (not user or user.id not in allowed_users or not query.message
            or query.message.chat.id != user.id or query.message.chat.type != 'private'):
        await query.answer('Нет доступа', show_alert=True)
        return
    await query.answer()
    parts = query.data.split(':')
    if len(parts) != 3 or parts[:2] not in (['mx', 'yes'], ['mx', 'no']):
        await query.edit_message_text('Неизвестное подтверждение.')
        return
    token = parts[2]
    store = ObserverStore(path)
    submitted = False
    try:
        proposal = store.proposal(token=token)
        if not proposal:
            raise ValueError('Предложение не найдено.')
        if parts[1] == 'no':
            store.claim(token, user.id, cancel=True)
            await query.edit_message_text('Предложение отменено. Запрос к проектору не отправлялся.')
            return
        store.claim(token, user.id, check_only=True)
        config = load_config(config_path('max_observer_config.json'))
        profile = config.get('chat_profiles', {}).get(proposal['chat'], 'lukoyanov')
        if (configured_target(config, proposal['chat']) != proposal['cinema']
                or profile != proposal['profile']
                or proposal['action'] not in PROFILE_ACTIONS.get(profile, set())):
            raise ValueError('Ручное выполнение отключено или привязка чата изменилась.')
        dry_run = confirmation_is_dry_run(config, proposal['chat'])
        if bool(proposal['dry_run']) != dry_run:
            raise ValueError('Режим подтверждения изменился. Требуется новое предложение.')
        if dry_run:
            store.claim(token, user.id)
            store.finish_attempt(token, 'simulated')
            await query.edit_message_text(f'ТЕСТ подтверждения — {config["chats"][proposal["chat"]]}\n'
                                          + Decision(proposal['action']).description
                                          + '\nКоманда управления НЕ отправлялась. Проектор не затронут.')
            return
        cinema, api_token = credentials(proposal['cinema'])
        base = cinema['api_url'].rstrip('/')
        route, action = ROUTES[proposal['action']]
        headers = {'X-API-Key': api_token}
        async with httpx.AsyncClient(timeout=15, trust_env=False) as client:
            capabilities = await client.get(base + '/capabilities', headers=headers)
            if capabilities.status_code != 200:
                raise ValueError('Сначала обновите и перезапустите API кинотеатра: /capabilities недоступен.')
            caps = capabilities.json()
            if (type(caps.get('manual_confirmation_protocol')) is not int
                    or caps['manual_confirmation_protocol'] != 1
                    or not isinstance(caps.get('actions'), list) or action not in caps['actions']):
                raise ValueError('API не подтвердил поддержку этой команды. Требуется обновление.')
            status = await client.get(base + '/status', headers=headers)
            status.raise_for_status()
            if status.json().get('status') not in ('idle', 'success', 'failed', 'cancelled'):
                raise ValueError('API занят или его состояние неизвестно. Команда не отправлена.')
            # Commit the attempt BEFORE POST; no second click or restart can repeat it.
            store.claim(token, user.id, api_url=base)
            submitted = True
            response = await asyncio.wait_for(client.post(base + route, headers=headers), timeout=20)
            if response.status_code != 202:
                store.finish_attempt(token, 'unknown')
                await query.edit_message_text(f'Ответ API: HTTP {response.status_code}. '
                                              'Автоповтора нет. Проверьте «Статус» кинотеатра.')
                return
            payload = response.json()
            job_id = str(UUID(payload['job_id']))
            if payload.get('action') != action:
                raise ValueError('Unexpected API action')
            store.finish_attempt(token, 'accepted', job_id)
        await query.edit_message_text(f'Команда принята: {cinema["label"]}\nJob ID: {job_id}\n'
                                      'Выполнение ещё не подтверждено. Результат придёт отдельным уведомлением.')
    except Exception as error:
        logger.warning('MAX confirmation stopped (%s)', type(error).__name__)
        if submitted:
            store.finish_attempt(token, 'unknown')
            text = ('Результат отправки не подтверждён. Команда могла дойти до API. '
                    'Повторная отправка запрещена; проверьте «Статус» кинотеатра.')
        elif isinstance(error, ValueError):
            # Only local validation messages; never display raw HTTP/session errors.
            text = 'Не отправлено: ' + str(error)
        else:
            text = 'Команда не отправлена: проверьте доступ и настройки API.'
        await query.edit_message_text(text)
    finally:
        store.close()


async def poll_results_once(credentials, path=DATABASE):
    if not path.exists():
        return
    store = ObserverStore(path)
    try:
        store.recover_uncertain_attempts()
        for proposal in store.accepted_jobs():
            try:
                cinema, token = credentials(proposal['cinema'])
                base = cinema['api_url'].rstrip('/')
                if base != proposal['api_url']:
                    store.job_result(proposal['token'], 'interrupted',
                                     f'Результат MAX — {cinema["label"]}\nАдрес API изменён. '
                                     'Результат предыдущей команды требует ручной проверки.')
                    continue
                async with httpx.AsyncClient(timeout=10, trust_env=False) as client:
                    response = await client.get(base + '/status', headers={'X-API-Key': token})
                    response.raise_for_status()
                    payload = response.json()
                expected = ROUTES[proposal['action']][1]
                if payload.get('job_id') != proposal['job_id'] or payload.get('action') != expected:
                    state, text = 'interrupted', 'Результат не подтверждён: API перезапущен или появилось другое задание.'
                elif payload.get('status') == 'success' and payload.get('exit_code') == 0:
                    state, text = 'success', 'API подтвердил успешное завершение команды.'
                elif payload.get('status') in ('failed', 'cancelled', 'interrupted'):
                    state, text = payload['status'], 'Команда завершилась ошибкой или отменена. Проверьте «Статус».'
                else:
                    continue  # Including the 15-minute waiting state; no early success report.
                store.job_result(proposal['token'], state,
                                 f'Результат MAX — {cinema["label"]}\nJob ID: {proposal["job_id"]}\n{text}')
            except Exception as error:
                logger.warning('MAX job status unavailable (%s)', type(error).__name__)
    finally:
        store.close()


async def poll_results(credentials):
    while True:
        try:
            await poll_results_once(credentials)
        except Exception as error:
            logger.warning('MAX result polling stopped for this pass (%s)', type(error).__name__)
        await asyncio.sleep(20)
