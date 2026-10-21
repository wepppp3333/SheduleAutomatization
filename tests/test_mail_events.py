import asyncio
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, patch

import httpx
from fastapi.testclient import TestClient

import automation_server
import telegram_bot
from mail_agent import Store, acknowledge_event, pending_events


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
    def __init__(self): self.acks=[]
    async def __aenter__(self): return self
    async def __aexit__(self,*args): pass
    async def get(self,url,**kwargs):
        return httpx.Response(200,request=httpx.Request('GET',url),json={'events':[{'id':1,'text':'delivery'}]})
    async def post(self,url,**kwargs):
        self.acks.append(url)
        return httpx.Response(200,request=httpx.Request('POST',url),json={'status':'ok'})


class NotificationTests(unittest.IsolatedAsyncioTestCase):
    async def run_poll(self, fail=False):
        client=FakeClient()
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


if __name__=='__main__': unittest.main()
