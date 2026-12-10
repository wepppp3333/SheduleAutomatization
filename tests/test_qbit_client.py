from pathlib import Path
import unittest
from unittest.mock import patch

import httpx

from barco.mail.agent import Qbit, load_config


class QbitClientTests(unittest.TestCase):
    def test_version_login_add_and_delete_contract(self):
        requests=[]
        def handler(request):
            requests.append(request)
            if request.url.path.endswith('/auth/login'): return httpx.Response(200,text='Ok.')
            if request.url.path.endswith('/app/version'): return httpx.Response(200,text='v4.6.5')
            if request.url.path.endswith('/torrents/info'): return httpx.Response(200,json=[])
            return httpx.Response(200,text='Ok.')
        client=httpx.Client(base_url='http://127.0.0.1:8081/api/v2/',transport=httpx.MockTransport(handler))
        with patch('barco.mail.agent.httpx.Client',return_value=client), \
             patch('barco.mail.agent.credentials',return_value=('user','secret')):
            qbit=Qbit(load_config('config/examples/mail_agent_config.example.json'))
            self.assertEqual(qbit.all(),[])
            qbit.add('delivery.torrent',b'dummy',Path('films'))
            qbit.delete('abc')
            qbit.close()
        addition=next(r for r in requests if r.url.path.endswith('/torrents/add'))
        self.assertIn(b'name="autoTMM"',addition.content)
        self.assertIn(b'name="contentLayout"',addition.content)
        deletion=requests[-1]
        self.assertEqual(deletion.method,'POST')
        self.assertIn(b'deleteFiles=true',deletion.content)

    def test_unsupported_version_fails_before_mutation(self):
        requests=[]
        def handler(request):
            requests.append(request)
            return httpx.Response(200,text='Ok.' if request.url.path.endswith('login') else 'v5.0.0')
        client=httpx.Client(base_url='http://127.0.0.1:8081/api/v2/',transport=httpx.MockTransport(handler))
        with patch('barco.mail.agent.httpx.Client',return_value=client), \
             patch('barco.mail.agent.credentials',return_value=('user','secret')):
            with self.assertRaises(ValueError): Qbit(load_config('config/examples/mail_agent_config.example.json'))
        self.assertFalse(any('/torrents/' in r.url.path for r in requests))


if __name__=='__main__': unittest.main()
