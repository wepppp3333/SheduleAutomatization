import asyncio
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, patch

import httpx
from fastapi.testclient import TestClient

import barco.api.server as automation_server
import barco.bot.telegram as telegram_bot
from barco.mail.agent import Store, acknowledge_event, pending_events


class EventApiTests(unittest.TestCase):
    def test_auth_and_acknowledgment(self):
        with tempfile.TemporaryDirectory() as folder:
            db = Path(folder)/'state.sqlite3'
            store = Store(db)
            store.event('example','test event')
            store.close()
            with patch.object(automation_server,'API_TOKEN','test-token'), \
                 patch.object(automation_server,'pending_events',side_effect=lambda:pending_events(db)), \
                 patch.object(automation_server,'acknowledge_event',side_effect=lambda i:acknowledge_event(i,db)):
                client = TestClient(automation_server.app)
                self.assertEqual(client.get('/mail/events').status_code,401)
                self.assertEqual(client.post('/mail/events/1/ack').status_code,401)
                headers={'X-API-Key':'test-token'}
                events=client.get('/mail/events',headers=headers).json()['events']
                self.assertEqual(len(events),1)
                self.assertEqual(client.post(f"/mail/events/{events[0]['id']}/ack",headers=headers).status_code,200)
                self.assertEqual(client.get('/mail/events',headers=headers).json()['events'],[])


class FakeClient:
    def __init__(self,events=None):
        self.acks=[]
        self.events=events if events is not None else [{'id':1,'text':'delivery'}]
    async def __aenter__(self): return self
    async def __aexit__(self,*args): pass
    async def get(self,url,**kwargs):
        return httpx.Response(200,request=httpx.Request('GET',url),json={'events':self.events})
    async def post(self,url,**kwargs):
        self.acks.append(url)
        return httpx.Response(200,request=httpx.Request('POST',url),json={'status':'ok'})


class NotificationTests(unittest.IsolatedAsyncioTestCase):
    async def run_poll(self, fail=False, events=None):
        client=FakeClient(events)
        application=SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock()))
        if fail: application.bot.send_message.side_effect=RuntimeError('delivery failed')
        cinema={'label':'Test','api_url':'http://localhost:8080','mail_events_enabled':True,'api_token_env':'TEST'}
        with patch.object(telegram_bot,'CINEMAS',{'test':cinema}), \
             patch.object(telegram_bot,'ALLOWED_USER_IDS',{123}), \
             patch.object(telegram_bot,'get_cinema_credentials',return_value=(cinema,'token')), \
             patch.object(telegram_bot.httpx,'AsyncClient',return_value=client), \
             patch.object(telegram_bot.asyncio,'sleep',side_effect=asyncio.CancelledError):
            with self.assertRaises(asyncio.CancelledError):
                await telegram_bot.poll_mail_events(application)
        return client,application

    async def test_ack_only_after_delivery(self):
        client,application=await self.run_poll()
        application.bot.send_message.assert_awaited_once()
        self.assertEqual(client.acks,['http://localhost:8080/mail/events/1/ack'])

    async def test_failed_delivery_is_not_acknowledged(self):
        client,_=await self.run_poll(fail=True)
        self.assertEqual(client.acks,[])

    async def test_events_arrive_as_one_text_summary(self):
        events=[{'id':1,'text':'Test: Сохранён KDM: Film'},
                {'id':2,'text':'Test: Уже есть в qBittorrent: Film'},
                {'id':3,'text':'Test: В письме «Доп» есть ссылки на дополнительные материалы (drive.google.com); проверьте вручную.'}]
        client,app=await self.run_poll(events=events)
        app.bot.send_message.assert_awaited_once()
        summary=app.bot.send_message.call_args.args[1]
        self.assertIn('Ключи KDM',summary)
        self.assertIn('Фильмы',summary)
        self.assertIn('Дополнительные материалы — проверьте вручную',summary)
        self.assertIn('drive.google.com',summary)
        self.assertEqual(len(client.acks),3)

    async def test_long_summary_stays_text_and_preserves_contents(self):
        events=[{'id':1,'text':'Test: Сохранён KDM: ' + 'Film detail ' * 800}]
        client,app=await self.run_poll(events=events)
        expected,_=telegram_bot.mail_digest('Test',events)
        messages=[c.args[1] for c in app.bot.send_message.call_args_list]
        self.assertGreater(len(messages),1)
        self.assertTrue(all(len(m.encode('utf-16-le'))//2<=4096 for m in messages))
        self.assertEqual(''.join(m.split('\n',1)[1] for m in messages),expected)
        self.assertEqual(len(client.acks),1)


class DigestTests(unittest.TestCase):
    def test_duplicate_text_is_compacted_without_losing_warning(self):
        events=[{'text':'Test: Сохранён KDM: Film'}]*2
        text,count=telegram_bot.mail_digest('Test',events)
        self.assertEqual(text.count('Сохранён KDM: Film'),1)
        self.assertEqual(count,0)

    def test_wait_for_adjacent_events_but_not_forever_on_clock_skew(self):
        from datetime import datetime,timezone
        now=datetime(2026,10,21,20,0,30,tzinfo=timezone.utc)
        self.assertTrue(telegram_bot.mail_events_settling([{'created_at':'2026-10-21T20:00:20+00:00'}],now))
        self.assertFalse(telegram_bot.mail_events_settling([{'created_at':'2026-10-21T20:00:00+00:00'}],now))
        self.assertFalse(telegram_bot.mail_events_settling([{'created_at':'2026-10-21T21:00:00+00:00'}],now))

    def test_split_preserves_unicode_and_all_text(self):
        text='Text\n' + '\U0001f3ac'*3000 + '\nAdditional material'
        parts=telegram_bot.split_mail_digest(text)
        self.assertEqual(''.join(parts),text)
        self.assertTrue(all(len(p.encode('utf-16-le'))//2<=3900 for p in parts))


if __name__=='__main__': unittest.main()
