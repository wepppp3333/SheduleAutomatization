import hashlib
import io
from email.message import EmailMessage
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
import zipfile

from barco.mail.agent import (Agent, Store, acknowledge_event, cleanup_candidates, ensure_space,
                        load_config, pending_events, required_space, sender_allowed)
from barco.mail.content import archive_kdms, safe_parts, torrent_metadata

XML = b'''<DCinemaSecurityMessage xmlns="http://www.smpte-ra.org/schemas/430-3/2006/ETM">
<ContentTitleText>Film_OV</ContentTitleText><CompositionPlaylistId>urn:uuid:example</CompositionPlaylistId>
<ContentKeysNotValidBefore>2026-10-22T00:00:00+03:00</ContentKeysNotValidBefore>
<ContentKeysNotValidAfter>2026-11-01T00:00:00+03:00</ContentKeysNotValidAfter>
</DCinemaSecurityMessage>'''


def bencode(value):
    if isinstance(value, int): return b'i' + str(value).encode() + b'e'
    if isinstance(value, bytes): return str(len(value)).encode() + b':' + value
    if isinstance(value, list): return b'l' + b''.join(bencode(x) for x in value) + b'e'
    return b'd' + b''.join(bencode(k) + bencode(v) for k, v in sorted(value.items())) + b'e'


def torrent(name=b'film', path=b'ASSETMAP'):
    return bencode({b'info': {b'name': name, b'files': [{b'length': 100, b'path': [path]}],
                              b'piece length': 100, b'pieces': b'x' * 20}})


def archive(name='key.xml', data=XML):
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w') as z: z.writestr(name, data)
    return buffer.getvalue()


def email(*attachments, auth=True, sender='kdm@kinoplaneta.ru'):
    message = EmailMessage()
    message['From'] = sender
    message['Subject'] = 'Test delivery'
    if auth:
        message['Authentication-Results'] = 'mail-nwsmtp-mxfront-production-main-1; dkim=pass header.i=@kinoplaneta.ru'
    message.set_content('Ordinary text')
    for name, data in attachments:
        message.add_attachment(data, maintype='application', subtype='octet-stream', filename=name)
    return message.as_bytes()


class ContentTests(unittest.TestCase):
    def test_torrent_size_and_hash(self):
        raw = torrent()
        metadata = torrent_metadata(raw)
        self.assertEqual(metadata['size'], 100)
        self.assertEqual(metadata['infohash'], hashlib.sha1(bencode({b'name': b'film',
                         b'files': [{b'length': 100, b'path': [b'ASSETMAP']}],
                         b'piece length': 100, b'pieces': b'x' * 20})).hexdigest())

    def test_rejects_unsafe_paths(self):
        for path in ('../key.xml', 'C:\\key.xml', '/key.xml', 'folder/../../key.xml', 'key.xml:stream', 'CON.xml'):
            with self.subTest(path=path), self.assertRaises(ValueError): safe_parts(path)
        with self.assertRaises(ValueError): torrent_metadata(torrent(path=b'../escape'))

    def test_piece_count(self):
        bad = bencode({b'info': {b'name': b'film', b'length': 101, b'piece length': 100, b'pieces': b'x'*20}})
        with self.assertRaises(ValueError): torrent_metadata(bad)

    def test_zip_validation(self):
        keys = archive_kdms(archive(), 'keys.zip')
        self.assertEqual(keys[0][1], XML)
        with self.assertRaises(ValueError): archive_kdms(archive('../key.xml'), 'keys.zip')
        with self.assertRaises(ValueError): archive_kdms(archive(data=b'<ordinary/>'), 'keys.zip')

    def test_xml_entities_rejected(self):
        data=b'<!DOCTYPE x [<!ENTITY a SYSTEM "file:///etc/passwd">]><x>&a;</x>'
        with self.assertRaises(Exception): archive_kdms(archive(data=data), 'keys.zip')

    def test_external_7z_bounded_and_validated(self):
        listing=b'Path = key.xml\nSize = ' + str(len(XML)).encode() + b'\nEncrypted = -\nFolder = -\n'
        with patch('barco.mail.content._bounded_run', side_effect=[listing, XML]) as run:
            result=archive_kdms(b"7z\xbc\xaf\x27\x1c" + b'dummy', 'keys.7z', '/fake/7z')
            self.assertEqual(result[0][1], XML)
            self.assertIn('-spd', run.call_args_list[1].args[0])
        with patch('barco.mail.content._bounded_run', return_value=b'Path = ../bad.xml\nSize = 1\n'):
            with self.assertRaises(ValueError): archive_kdms(b'Rar!\x1a\x07fake', 'keys.rar', '/fake/7z')


class AgentTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.store = Store(self.root / 'state.sqlite3')
        self.config = load_config('config/examples/mail_agent_config.example.json')
        self.config.update(keys_dir=str(self.root/'keys'), films_dir=str(self.root/'films'))
        (self.root/'films').mkdir()

    def tearDown(self):
        self.store.close()
        self.temp.cleanup()

    def test_unknown_and_ordinary_mail_ignored(self):
        agent=Agent(self.config, self.store)
        for i, raw in enumerate([email(), email(('film.torrent',torrent()),auth=False),
                                 email(('film.torrent',torrent()),sender='unknown@example.com')]):
            agent.process(raw, str(i))
        self.assertEqual(pending_events(self.root/'state.sqlite3'), [])

    def test_sender_domain_alignment(self):
        from email import policy
        from email.parser import BytesParser
        message=BytesParser(policy=policy.default).parsebytes(email(('a.torrent',torrent())))
        self.assertTrue(sender_allowed(message,self.config))
        message.replace_header('Authentication-Results','attacker.example; dkim=pass header.i=@kinoplaneta.ru')
        self.assertFalse(sender_allowed(message,self.config))

    def test_report_dedup_and_no_file_writes(self):
        agent=Agent(self.config,self.store)
        raw=email(('film.torrent',torrent()),('keys.zip',archive()))
        agent.process(raw,'one')
        agent.process(raw,'two')
        self.assertEqual(len(pending_events(self.root/'state.sqlite3')),2)
        self.assertFalse((self.root/'keys').exists())
        self.assertEqual(list((self.root/'films').iterdir()),[])

    def test_archive_applied_even_after_invalid_attachment(self):
        agent=Agent(self.config,self.store,apply=True)
        self.assertFalse(agent.process(email(('bad.torrent',b'invalid'),('keys.zip',archive())),'one'))
        self.assertEqual(len(list((self.root/'keys').rglob('*.xml'))),1)
        self.assertFalse(self.store.has('apply:message:one'))
        agent.process(email(('keys.zip',archive())),'two')
        self.assertEqual(len(list((self.root/'keys').rglob('*.xml'))),1)

    def test_report_does_not_mark_apply_done(self):
        raw=email(('keys.zip',archive()))
        Agent(self.config,self.store).process(raw,'one')
        Agent(self.config,self.store,apply=True).process(raw,'one')
        self.assertEqual(len(list((self.root/'keys').rglob('*.xml'))),1)

    def test_outbox_ack_survives_reopen(self):
        self.store.event('one','hello')
        self.store.event('one','duplicate')
        events=pending_events(self.root/'state.sqlite3')
        self.assertEqual(len(events),1)
        acknowledge_event(events[0]['id'],self.root/'state.sqlite3')
        self.assertEqual(pending_events(self.root/'state.sqlite3'),[])

    def test_kdm_conflict_is_not_overwritten(self):
        data=archive()
        directory=self.root/'keys'/hashlib.sha256(data).hexdigest()[:20]
        directory.mkdir(parents=True)
        target=directory/'key.xml'
        target.write_bytes(b'existing key')
        self.assertFalse(Agent(self.config,self.store,apply=True).process(email(('keys.zip',data)),'one'))
        self.assertEqual(target.read_bytes(),b'existing key')

    def make_torrent(self, key, age, path='film.mxf', complete=True):
        return dict(hash=key,name=key,added_on=age,save_path=str(self.root/'films'),
                    progress=1 if complete else .5,amount_left=0 if complete else 50,
                    completion_on=1 if complete else 0,state='pausedUP' if complete else 'downloading')

    def test_cleanup_oldest_only_complete_contained_not_shared(self):
        torrents=[self.make_torrent('new',20), self.make_torrent('old',10),
                  self.make_torrent('active',1,complete=False),self.make_torrent('outside',2)]
        torrents[-1]['save_path']=str(self.root/'elsewhere')
        qbit=Mock()
        qbit.files.side_effect=lambda key:[{'name': key+'.mxf'}]
        safe=cleanup_candidates(qbit,torrents,self.root/'films')
        self.assertEqual([x['hash'] for x in safe],['old','new'])
        qbit.files.side_effect=lambda key:[{'name':'shared.mxf'}]
        self.assertEqual(cleanup_candidates(qbit,torrents,self.root/'films'),[])

    def test_keep_tag_excludes_cleanup(self):
        torrents=[self.make_torrent('keep',1)]
        torrents[0]['tags']='keep'
        qbit=Mock()
        self.assertEqual(cleanup_candidates(qbit,torrents,self.root/'films'),[])
    def test_symlink_escape_excludes_cleanup(self):
        torrents=[self.make_torrent('link',1)]
        qbit=Mock()
        outside=self.root/'outside'; outside.mkdir()
        try:
            (self.root/'films'/'link').symlink_to(outside,target_is_directory=True)
        except OSError as error:
            if getattr(error, 'winerror', None) == 1314:
                self.skipTest('Windows user cannot create symlinks; no elevation required for normal operation')
            raise
        qbit.files.return_value=[{'name':'link/film.mxf'}]
        self.assertEqual(cleanup_candidates(qbit,torrents,self.root/'films'),[])

    def test_reservation_includes_pending_downloads(self):
        torrent=self.make_torrent('active',1,complete=False)
        self.assertEqual(required_space([torrent],self.root/'films',120,100),270)

    def test_unknown_pending_size_blocks_addition(self):
        torrent=self.make_torrent('active',1,complete=False)
        torrent['amount_left']=0
        with self.assertRaises(ValueError):
            required_space([torrent],self.root/'films',120,100)
        torrent['total_size']=200
        self.assertEqual(required_space([torrent],self.root/'films',120,100),420)

    def test_report_never_calls_delete(self):
        qbit=Mock()
        qbit.all.return_value=[self.make_torrent('old',1)]
        qbit.files.return_value=[{'name':'old.mxf'}]
        with patch('barco.mail.agent.shutil.disk_usage',return_value=Mock(free=0,total=10000)):
            self.assertFalse(ensure_space(qbit,self.root/'films',120,100,False,self.store,'one'))
        qbit.delete.assert_not_called()

    def test_impossible_capacity_does_not_delete_anything(self):
        qbit=Mock()
        qbit.all.return_value=[]
        with patch('barco.mail.agent.shutil.disk_usage',return_value=Mock(free=50,total=100)):
            self.assertFalse(ensure_space(qbit,self.root/'films',120,100,True,self.store,'one'))
        qbit.delete.assert_not_called()

    def test_unconfirmed_delete_stops_before_next_candidate(self):
        qbit=Mock()
        qbit.all.return_value=[self.make_torrent('old',1),self.make_torrent('new',2)]
        qbit.files.side_effect=lambda key:[{'name':key+'.mxf'}]
        with patch('barco.mail.agent.shutil.disk_usage',return_value=Mock(free=0,total=1000)), \
             patch('barco.mail.agent.time.monotonic',side_effect=[0,31]):
            with self.assertRaises(ValueError):
                ensure_space(qbit,self.root/'films',120,100,True,self.store,'one')
        qbit.delete.assert_called_once_with('old')
        self.assertFalse(any('удалён старый' in e['text'] for e in pending_events(self.root/'state.sqlite3')))

    def test_cleanup_stops_once_space_is_reclaimed(self):
        old=self.make_torrent('old',1)
        newer=self.make_torrent('new',2)
        qbit=Mock()
        remaining=[old,newer]
        qbit.all.side_effect=lambda:list(remaining)
        qbit.files.side_effect=lambda key:[{'name':key+'.mxf'}]
        qbit.delete.side_effect=lambda key:remaining.remove(next(x for x in remaining if x['hash']==key))
        with patch('barco.mail.agent.shutil.disk_usage',side_effect=lambda _:Mock(free=0 if len(remaining)==2 else 500,total=1000)):
            self.assertTrue(ensure_space(qbit,self.root/'films',120,100,True,self.store,'one'))
        qbit.delete.assert_called_once_with('old')


class FakeIMAP:
    def __init__(self, raw, search=b'1'):
        self.raw,self.search=raw,search
        self.readonly=None
        self.fetches=[]
    def __enter__(self): return self
    def __exit__(self,*args): pass
    def login(self,*args): return 'OK',[]
    def select(self,folder,readonly=False): self.readonly=readonly; return 'OK',[b'1']
    def response(self,name): return 'UIDVALIDITY',[b'55']
    def uid(self,command,*args):
        if command=='search': return 'OK',[self.search]
        self.fetches.append(args[-1])
        if args[-1]=='(RFC822.SIZE)': return 'OK',[f'1 (UID 1 RFC822.SIZE {len(self.raw)})'.encode()]
        return 'OK',[(b'1 (BODY...)',self.raw),b')']


class RetryTests(unittest.TestCase):
    def test_retry_survives_lookback_and_kdm_does_not_depend_on_qbit(self):
        with tempfile.TemporaryDirectory() as folder:
            store=Store(Path(folder)/'state.sqlite3')
            try:
                config=load_config('config/examples/mail_agent_config.example.json')
                config['keys_dir']=str(Path(folder)/'keys')
                raw=email(('film.torrent',torrent()),('keys.zip',archive()))
                first=FakeIMAP(raw)
                agent=Agent(config,store,apply=True)
                with patch('barco.mail.agent.credentials',return_value=('test','secret')), \
                     patch('barco.mail.agent.imaplib.IMAP4_SSL',return_value=first):
                    self.assertFalse(agent.check_mail())
                self.assertTrue(first.readonly)
                self.assertIn('(BODY.PEEK[])',first.fetches)
                self.assertEqual(len(list((Path(folder)/'keys').rglob('*.xml'))),1)
                self.assertEqual(store.db.execute('SELECT count(*) FROM retries').fetchone()[0],1)
                second=FakeIMAP(raw,search=b'')
                qbit=Mock()
                qbit.all.return_value=[{'hash':torrent_metadata(torrent())['infohash']}]
                with patch('barco.mail.agent.credentials',return_value=('test','secret')), \
                     patch('barco.mail.agent.imaplib.IMAP4_SSL',return_value=second):
                    self.assertTrue(Agent(config,store,apply=True,qbit=qbit).check_mail())
                self.assertEqual(store.db.execute('SELECT count(*) FROM retries').fetchone()[0],0)
                qbit.add.assert_not_called()
            finally:
                store.close()


if __name__ == '__main__':
    unittest.main()
