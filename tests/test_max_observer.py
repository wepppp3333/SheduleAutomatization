import asyncio
import ast
import importlib
import json
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, patch

from barco.observer.rules import classify
from barco.observer.store import ObserverStore
from barco.observer.notifications import deliver
from barco.observer.agent import (load_config, NoQR, observe, history_message, validation_summary,
                                  save_session_config, new_session_directory, LocalQR)
from barco.observer.compat import normalize_payload, observation_client, UNSUPPORTED_KEYBOARD, filter_metadata
from barco.observer.labels import dialog_labels, terminal_label, profile_name


def message(mid, text='никого', stamp=1000, chat=-10, **kwargs):
    return SimpleNamespace(id=mid, text=text, time=int(stamp*1000), chat_id=chat, **kwargs)


class RuleTests(unittest.TestCase):
    def test_explicit_current(self):
        for text in ('Никого', 'НИКОГО!', '  никого.  ', 'Нет зрителей', 'нет людей'):
            with self.subTest(text=text):
                self.assertEqual(classify(text).kind, 'current')

    def test_approved_current_variants_and_explicit_switch_off(self):
        for text in ('Выключай', 'ВЫКЛЮЧАЙ!', 'Илья, выключай',
                     'У нас никого', 'Илья, у нас никого', 'Никого нет выключай',
                     'Здравствуйте  никого нет,  выключай', 'Илья,никого нет!',
                     'Добрый день, у нас никого', 'Здравствуйте, Илья, выключай'):
            with self.subTest(text=text):
                self.assertEqual(classify(text).kind, 'current')

    def test_approved_time_separators_hour_only_and_salutations(self):
        examples = {
            'Добрый день, на 15.00 никого': '15:00',
            'Доброе утро, на 10.00 никого': '10:00',
            'На 13,25 никого': '13:25', 'На 17 20 никого': '17:20',
            'Здравствуйте на 15ч  никого': '15:00',
            'Доброе утро на 10ч никого': '10:00',
            'На 12 ч никого': '12:00', 'На 11,30 ч никого': '11:30',
            'На 11,40 никого  выключай': '11:40',
            'На 11.никого': '11:00', 'На 9.никого!': '09:00',
        }
        for text, mentioned_time in examples.items():
            with self.subTest(text=text):
                decision = classify(text)
                self.assertEqual(decision.kind, 'pause15')
                self.assertEqual(decision.mentioned_time, mentioned_time)

    def test_negations_dates_uncertainty_and_multiple_sessions_remain_review(self):
        for text in ('Не выключай', 'Илья, не выключай', 'Выключай?', 'Выключай завтра',
                     'Добрый день, пока никого', 'Здравствуйте, никого ещё нет, ждём',
                     'На 13,25 никого, но не выключай', 'На 13,25 никого, ждём людей',
                     'Завтра на 15ч никого', 'Вчера, никого', 'Может, выключай',
                     'На 13,25 никого, на 15.00 есть люди', 'На 25ч никого',
                     'На 11,99 никого', 'На 11, никого'):
            with self.subTest(text=text):
                self.assertEqual(classify(text).kind, 'review')

    def test_past_tense_and_other_equipment_reports_are_not_commands(self):
        for text in ('Выключил', 'Включил', 'По графику выключили',
                     'Проектор выключали сегодня', 'Добрый день, интернет отключило?',
                     'На 10.00 нужно поставить доп сеанс'):
            with self.subTest(text=text):
                self.assertIsNone(classify(text))

    def test_time_is_immediate_pause_not_scheduled_time(self):
        for text in ('На 13.20 никого', 'на 13:20 нет зрителей!', 'на 9:05 никого'):
            with self.subTest(text=text):
                self.assertEqual(classify(text).kind, 'pause15')
        self.assertEqual(classify('на 9:05 никого').mentioned_time, '09:05')
        self.assertIn('не является временем', classify('на 13:20 никого').description)

    def test_ambiguity_is_never_an_action(self):
        for text in ('Пока никого, ждём', 'Вчера никого не было', 'Никого?',
                     '«никого»', 'На 25:99 никого', 'На 13:20 никого, на 15 есть',
                     'Не выключать, никого пока', 'никого\nно ждём'):
            with self.subTest(text=text):
                self.assertEqual(classify(text).kind, 'review')

    def test_ordinary_messages_ignored(self):
        for text in ('Добрый день', 'Фильм начался', '', None, 'a'*4001):
            self.assertIsNone(classify(text))


class StoreTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / 'state.sqlite3'
        self.store = ObserverStore(self.path)

    def tearDown(self):
        self.store.close()
        self.temp.cleanup()

    def baseline(self):
        self.store.ingest(-10, 'Test', [message('old')], now=1000)
        self.assertEqual(self.store.pending(123), [])

    def test_restart_deduplicates_and_preserves_outbox(self):
        self.baseline()
        self.store.ingest(-10, 'Test', [message('new', stamp=1001)], now=1002)
        self.store.close()
        self.store = ObserverStore(self.path)
        self.store.ingest(-10, 'Test', [message('new', stamp=1001)], now=1003)
        self.assertEqual(len(self.store.pending(123)), 1)
        self.assertIn('сразу', self.store.pending(123)[0][1])

    def test_dedup_is_per_chat_and_message_not_text_or_sender(self):
        self.baseline()
        self.store.ingest(-20, 'Other', [], now=1000)
        self.store.ingest(-10, 'Test', [message('same', sender=1)], now=1001)
        self.store.ingest(-20, 'Other', [message('same', chat=-20, sender=2)], now=1001)
        self.assertEqual(len(self.store.pending(123)), 2)

    def test_foreign_chat_fails_closed(self):
        with self.assertRaises(ValueError):
            self.store.ingest(-10, 'Test', [message('x', chat=-20)], now=1001)
        self.assertEqual(self.store.pending(123), [])

    def test_old_edited_quoted_and_future_are_review_only(self):
        self.baseline()
        for item in (message('old', 'на 13:20 никого'),
                     message('stale', stamp=1), message('future', stamp=9000),
                     message('quote', link=object()), message('file', attaches=[object()])):
            self.store.ingest(-10, 'Test', [item], now=1001)
        events = self.store.pending(123)
        self.assertEqual(len(events), 5)
        for _, text in events:
            self.assertIn('требуется ручная проверка', text)
            self.assertIn('НЕ выполнялись', text)

    def test_delivery_is_acknowledged_per_recipient(self):
        self.baseline()
        self.store.ingest(-10, 'Test', [message('new')], now=1001)
        event = self.store.pending(123)[0][0]
        self.store.acknowledge(event, 123)
        self.assertEqual(self.store.pending(123), [])
        self.assertEqual(len(self.store.pending(456)), 1)

    def test_gap_is_reported_without_selecting_action(self):
        self.baseline()
        self.store.ingest(-10, 'Test', [message('1', stamp=1001), message('2', stamp=1002)],
                          now=1003, limit=2)
        texts = [text for _, text in self.store.pending(123)]
        self.assertIn('Возможен пропуск', texts[0])
        self.assertTrue(all('требуется ручная проверка' in text for text in texts[1:]))

    def test_unknown_message_time_is_not_classified(self):
        self.baseline()
        item = message('bad')
        item.time = None
        self.store.ingest(-10, 'Test', [item], now=1001)
        self.assertEqual(self.store.pending(123), [])

    def test_chat_profile_selects_distinct_scenarios_without_replaying_history(self):
        self.store.ingest(-10, 'Новоспасское', [], now=1000, profile='novospasskoye')
        self.store.ingest(-10, 'Новоспасское', [message('on', 'Включите в 10 00', stamp=1001)],
                          now=1002, profile='novospasskoye')
        self.store.ingest(-10, 'Новоспасское', [message('off', 'Выключила', stamp=1003)],
                          now=1004, profile='novospasskoye')
        events = self.store.pending(123)
        self.assertEqual(len(events), 2)
        self.assertIn('Сразу включить очередь', events[0][1])
        self.assertIn('Очередь оставить выключенной', events[1][1])
        self.store.ingest(-10, 'Новоспасское', [message('off', 'Выключила', stamp=1003)],
                          now=1005, profile='novospasskoye')
        self.assertEqual(len(self.store.pending(123)), 2)
        self.assertTrue(all('НЕ выполнялись' in text for _, text in events))

    def test_shikhazany_notification_and_context_guard(self):
        self.store.ingest(-10, 'Шихазаны', [], now=1000, profile='shikhazany')
        self.store.ingest(-10, 'Шихазаны', [message('stop', 'Нет никого🤷‍♀️', stamp=1001)],
                          now=1002, profile='shikhazany')
        self.store.ingest(-10, 'Шихазаны', [message('quote', 'Выключите', stamp=1003, link=object())],
                          now=1004, profile='shikhazany')
        events = self.store.pending(123)
        self.assertEqual(len(events), 2)
        self.assertIn('включить очередь сразу', events[0][1])
        self.assertIn('требуется ручная проверка', events[1][1])
        self.assertTrue(all('НЕ выполнялись' in text for _, text in events))


class NovospasskoyeRuleTests(unittest.TestCase):
    def test_enable_abbreviation_with_optional_dispatch_stamp(self):
        for text in ('Илья добрый день вкл 12.00', 'Илья добрый день вкл 12.00 10 24 отправка', 'Вкл. в 12:00'):
            self.assertEqual(classify(text, 'novospasskoye').mentioned_time, '12:00')
            self.assertEqual(classify(text, 'novospasskoye').kind, 'queue_on')
        self.assertEqual(classify('Илья вкл', 'novospasskoye').kind, 'queue_on')
        self.assertEqual(classify('Илья выкл', 'novospasskoye').kind, 'stop_off')
        self.assertEqual(classify('Илья вкл17.35', 'novospasskoye').mentioned_time, '17:35')
        for text in ('Не вкл 12.00', 'Выкл?', 'Вкл 12.00?', 'Вкл 12.00 10 24',
                     'Вкл 12.00 99 24 отправка', 'Завтра вкл 12.00'):
            self.assertEqual(classify(text, 'novospasskoye').kind, 'review')

    def test_enable_variants_choose_immediate_queue_only(self):
        for text in ('Здравствуйте, включите пожалуйста в 17:05',
                     'Илья включите пожалуйста в 17-05',
                     'Доброе утро Илья включите пожалуйста в 10-05',
                     'Илья включите пожалуйста 11-50',
                     'Добрый вечер Илья включите пожалуйста в 20-00',
                     'В 20:00 включите пожалуйста', 'Привет. Илья. Включи. Пожалуйста. 19:30',
                     'Включите 10 00', 'Включите', 'Включи пожалуйста'):
            with self.subTest(text=text):
                result = classify(text, profile='novospasskoye')
                self.assertEqual(result.kind, 'queue_on')
                self.assertIn('времени не ждать', result.description)
        self.assertEqual(classify('Включите 10 00', 'novospasskoye').mentioned_time, '10:00')

    def test_stopping_and_self_reports_leave_queue_off(self):
        for text in ('Выключайте', 'Выключай', 'Выключаю', 'Выключила', 'Выключили',
                     'Всё выключаю', 'Здравствуйте, выключайте зрителей нет',
                     'Илья выключайте зрители не пришли', 'Выключайте, зрителей нет',
                     'Привет. Илья все. Выключила',
                     'Привет. Илья. Все. Выключай. И. Выключаю',
                     'Илья выключайте что то не пришли , а билеты куплены',
                     'Никого', 'У нас никого', 'Зрителей нет', 'На 13:20 никого'):
            with self.subTest(text=text):
                result = classify(text, 'novospasskoye')
                self.assertEqual(result.kind, 'stop_off')
                self.assertIn('Очередь оставить выключенной', result.description)

    def test_negative_historical_quoted_mixed_and_uncertain_are_review_only(self):
        for text in ('Не выключайте', 'Не включайте', 'Илья не включите пока',
                     'Выключили вчера', 'Завтра включите в 10:00', 'Выключаю?',
                     'Включите если люди придут', 'Пока никого', '«Выключайте»',
                     'Включите в 25:99', 'Включите в 1105',
                     'Включите в 10:00 и выключайте в 12:00',
                     'Если никого не будет, выключайте'):
            with self.subTest(text=text):
                self.assertEqual(classify(text, 'novospasskoye').kind, 'review')

    def test_unrelated_mail_and_network_messages_are_ignored(self):
        for text in ('Доброе утро не пришел ещё ключик ?', 'А у нас интернет отключило ?',
                     'Автоматически отключилось', 'Фильм начался'):
            self.assertIsNone(classify(text, 'novospasskoye'))

    def test_profiles_cannot_change_each_other_semantics(self):
        self.assertEqual(classify('Выключай').kind, 'current')
        self.assertEqual(classify('Выключай', 'novospasskoye').kind, 'stop_off')
        self.assertEqual(classify('На 13:20 никого').kind, 'pause15')
        self.assertEqual(classify('На 13:20 никого', 'novospasskoye').kind, 'stop_off')
        self.assertIsNone(classify('Выключила'))
        self.assertIsNone(classify('Включите в 17-05'))
        with self.assertRaises(ValueError):
            classify('Никого', 'unknown')


class ShikhazanyRuleTests(unittest.TestCase):
    def test_approved_phrases_restore_queue_immediately(self):
        for text in ('Нет никого', 'Никого нет', 'Никого', 'Нет никого, выключайте',
                     'Здравствуйте !Нет никого', 'Здравствуйте! Никого нет, выключите',
                     'Можно выключить', 'Здравствуйте! Можно выключить', 'Выключите',
                     'Остановите фильм, пожалуйста', 'Никто не пришёл', 'Все ушли',
                     'Добрый день! Нет никого, можно выключить'):
            with self.subTest(text=text):
                result = classify(text, 'shikhazany')
                self.assertEqual(result.kind, 'current')
                self.assertIn('включить очередь сразу', result.description)
                self.assertNotIn('через 15 минут', result.description)

    def test_supported_emotional_emoji_do_not_hide_intent(self):
        for text in ('Нет никого😞', 'Здравствуйте! Нет никого🤷‍♀️',
                     'Нет никого 🤷🏽‍♀️', 'Нет никого😞🤷‍♂️'):
            self.assertEqual(classify(text, 'shikhazany').kind, 'current')

    def test_questions_negations_and_mixed_context_require_review(self):
        for text in ('Можно выключить?', 'Нет никого❓', 'Нет никого❔', 'Нет никого⁉️',
                     'Нет никого🤔', 'Нет никого, не выключайте', 'Никто пока не пришёл',
                     'Все ушли, но ждём других', '«Выключите»', 'Если никого, выключайте',
                     'Вообще-то нет никого. Но на 14:45 должны прийти',
                     'Люди не пришли еще, можно в 25 минут включить?'):
            with self.subTest(text=text):
                self.assertEqual(classify(text, 'shikhazany').kind, 'review')

    def test_reports_lighting_network_and_schedule_are_not_stop_commands(self):
        for text in ('Я выключил', 'Не выключается', 'Выключили', 'Выключаю',
                     'Свет в зале не включайте пожалуйста',
                     'После завершения фильма свет не включайте, пожалуйста',
                     'Добрый день да все по расписанию',
                     '27го ноября фильм отменить попросили', 'Интернет отключило?'):
            with self.subTest(text=text):
                self.assertIsNone(classify(text, 'shikhazany'))

    def test_profiles_keep_distinct_queue_restoration_rules(self):
        self.assertEqual(classify('Выключите', 'shikhazany').kind, 'current')
        self.assertIsNone(classify('Выключите', 'lukoyanov'))
        self.assertEqual(classify('Выключила', 'novospasskoye').kind, 'stop_off')
        self.assertIsNone(classify('Выключила', 'shikhazany'))
        self.assertNotEqual(classify('На 13:20 никого', 'shikhazany').kind, 'pause15')


class AdapterTests(unittest.IsolatedAsyncioTestCase):
    async def test_personal_short_title_does_not_skip_full_profile_lookup(self):
        client = SimpleNamespace(me=SimpleNamespace(contact=SimpleNamespace(id=1)),
                                 get_users=AsyncMock(return_value=[SimpleNamespace(
                                     id=2, names=[SimpleNamespace(name='Иван', first_name='Иван',
                                                                 last_name='Петров')])]))
        chat = SimpleNamespace(id=-10, type='DIALOG', title='Иван', participants={1: 0, 2: 0})
        self.assertEqual((await dialog_labels(client, [chat]))[-10], 'Иван Петров')

    async def test_names_use_participants_not_chat_id_or_phone(self):
        client = SimpleNamespace(me=SimpleNamespace(contact=SimpleNamespace(id=1)),
                                 get_users=AsyncMock(return_value=[SimpleNamespace(
                                     id=2, names=[SimpleNamespace(first_name='Иван', last_name='Петров')],
                                     phone='PRIVATE_PHONE')]))
        chats = [SimpleNamespace(id=-10, type='DIALOG', title='', participants={1: 0, 2: 0}),
                 SimpleNamespace(id=-20, type='CHAT', title='Кинотеатр', participants={1: 0, 3: 0}),
                 SimpleNamespace(id=0, type='DIALOG', title='', participants={})]
        labels = await dialog_labels(client, chats)
        self.assertEqual(labels[-10], 'Иван Петров')
        self.assertEqual(labels[-20], 'Кинотеатр')
        self.assertIn('имя недоступно', labels[0])
        self.assertNotIn('PRIVATE_PHONE', str(labels))
        client.get_users.assert_awaited_once_with([2])

    async def test_profile_failure_does_not_hide_chat_list(self):
        client = SimpleNamespace(me=SimpleNamespace(contact=SimpleNamespace(id=1)),
                                 get_users=AsyncMock(side_effect=RuntimeError('PRIVATE_ERROR')))
        chat = SimpleNamespace(id=-10, type='DIALOG', title='', participants={1: 0, 2: 0})
        with patch('builtins.print') as output:
            labels = await dialog_labels(client, [chat])
        self.assertIn('имя недоступно', labels[-10])
        self.assertNotIn('PRIVATE_ERROR', str(output.call_args_list))

    async def test_terminal_names_cannot_inject_commands_or_control_sequences(self):
        self.assertEqual(terminal_label('\x1b[31mИван\x1b[0m\n\t'), 'Иван')

    async def test_authorize_cannot_reuse_existing_session(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder)
            (path / 'web.db').write_text('must not change', encoding='utf-8')
            factory = unittest.mock.Mock()
            with patch('barco.observer.agent.check_library', return_value=(factory, unittest.mock.Mock())):
                with self.assertRaises(ValueError):
                    await observe({'session_dir': path}, authorize=True)
            factory.assert_not_called()
            self.assertEqual((path / 'web.db').read_text(encoding='utf-8'), 'must not change')

    async def test_qr_is_only_enabled_for_new_explicit_authorization(self):
        with tempfile.TemporaryDirectory() as folder:
            client = SimpleNamespace(connect=AsyncMock(), close=AsyncMock(),
                                     fetch_chats=AsyncMock(return_value=[]))
            factory = unittest.mock.Mock(return_value=client)
            config = {'session_dir': Path(folder), 'chats': {}}
            with patch('barco.observer.agent.check_library', return_value=(factory, unittest.mock.Mock())), \
                 patch('barco.observer.agent.ObserverStore') as store:
                await observe(config, list_chats=True, authorize=True)
            self.assertIsInstance(factory.call_args.kwargs['qr_provider'], LocalQR)
            store.assert_not_called()

    async def test_keyboard_compatibility_is_local_and_preserves_original_response(self):
        from pydantic import BaseModel

        class Frame(BaseModel):
            payload: dict

        original = Frame(payload={'messages': [{'text': 'никого', 'attaches': [
            {'_type': 'INLINE_KEYBOARD', 'callbackId': 'private'}]}]})
        app = SimpleNamespace(invoke=AsyncMock(return_value=original))

        class Base:
            def _build_app(self):
                return app

        client = observation_client(Base)()
        result = await client._build_app().invoke('test')
        self.assertEqual(original.payload['messages'][0]['attaches'][0]['_type'], 'INLINE_KEYBOARD')
        self.assertEqual(result.payload['messages'][0]['attaches'], [{'_type': UNSUPPORTED_KEYBOARD}])
        self.assertNotEqual(Base._build_app, type(client)._build_app)
        self.assertEqual(client.observer_compat_stats, {'responses': 1, 'keyboards': 1})

    async def test_history_without_chat_id_binds_to_explicit_request_only(self):
        item = message('example', chat=None)
        self.assertEqual(history_message(item, -10).chat_id, -10)
        with self.assertRaises(ValueError):
            history_message(message('foreign', chat=-20), -10)

    async def test_no_qr_fallback(self):
        with self.assertRaises(RuntimeError):
            await NoQR().show_qr('secret')

    async def test_selected_chats_only_and_no_mark_read(self):
        with tempfile.TemporaryDirectory() as folder:
            directory = Path(folder)
            (directory / 'web.db').touch()
            client = SimpleNamespace(connect=AsyncMock(), close=AsyncMock(),
                                     get_chat=AsyncMock(return_value=SimpleNamespace(id=-10)),
                                     fetch_history=AsyncMock(return_value=[]))
            factory = unittest.mock.Mock(return_value=client)
            store = unittest.mock.Mock()
            config = dict(session_dir=directory, chats={'-10': 'Test'}, max_age_seconds=300)
            with patch('barco.observer.agent.check_library', return_value=(factory, unittest.mock.Mock())), \
                 patch('barco.observer.agent.ObserverStore', return_value=store):
                await observe(config, once=True)
            client.fetch_history.assert_awaited_once_with(chat_id=-10, backward=100, interactive=False)
            client.close.assert_awaited_once()
            self.assertIsInstance(factory.call_args.kwargs['qr_provider'], NoQR)

    async def test_failed_telegram_send_keeps_outbox(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'state.sqlite3'
            store = ObserverStore(path)
            store.ingest(-10, 'Test', [], now=1000)
            store.ingest(-10, 'Test', [message('new')], now=1001)
            store.close()
            app = SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock(side_effect=RuntimeError)))
            await deliver(app, {123}, path)
            store = ObserverStore(path)
            self.assertEqual(len(store.pending(123)), 1)
            store.close()
            app.bot.send_message.side_effect = None
            await deliver(app, {123}, path)
            store = ObserverStore(path)
            self.assertEqual(store.pending(123), [])
            store.close()

    async def test_no_sdk_import_for_rules_or_bot_notifications(self):
        import sys
        self.assertNotIn('pymax', sys.modules)
        importlib.import_module('barco.observer.notifications')
        self.assertNotIn('pymax', sys.modules)


class ConfigTests(unittest.TestCase):
    def test_profile_mapping_is_explicit_and_limited_to_allowed_chats(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'config.json'
            config = {'mode': 'observe', 'session_dir': folder, 'chats': {'-10': 'Test'},
                      'chat_profiles': {'-10': 'novospasskoye'}}
            path.write_text(json.dumps(config), encoding='utf-8')
            self.assertEqual(load_config(path)['chat_profiles'], {'-10': 'novospasskoye'})
            for profiles in ({'-20': 'novospasskoye'}, {'-10': 'unknown'}, {'-10': []}, []):
                path.write_text(json.dumps(dict(config, chat_profiles=profiles)), encoding='utf-8')
                with self.assertRaises(ValueError):
                    load_config(path)

    def test_explicit_surname_wins_over_short_display_name(self):
        for entry in (SimpleNamespace(name='Иван', first_name='Иван', last_name='Петров'),
                      SimpleNamespace(name='Иван', last_name='Петров'),
                      SimpleNamespace(name='Иван Петров', last_name='Петров')):
            self.assertEqual(profile_name(SimpleNamespace(names=[entry])), 'Иван Петров')

    def test_later_complete_name_is_used_without_mixing_profile_entries(self):
        user = SimpleNamespace(names=[SimpleNamespace(name='Ваня'),
                                      SimpleNamespace(first_name='Иван', last_name='Петров')])
        self.assertEqual(profile_name(user), 'Иван Петров')
        self.assertEqual(profile_name(SimpleNamespace(names=[SimpleNamespace(name='Ваня')])), 'Ваня')

    def test_metadata_filter_discards_foreign_chats_and_all_login_history(self):
        data = {'chats': [{'id': -10, 'title': 'allowed', 'lastMessage': {'bad': True}},
                          {'id': -20, 'last_message': {'bad': True}}],
                'messages': {'-20': [{'bad': True}]}, 'profile': {'test': 'unchanged'}}
        result = filter_metadata(data, {'-10'}, login=True)
        self.assertEqual(result['chats'], [{'id': -10, 'title': 'allowed'}])
        self.assertNotIn('messages', result)
        self.assertEqual(result['profile'], data['profile'])
        self.assertIn('lastMessage', data['chats'][0])
        discovery = filter_metadata(data, None, login=True)
        self.assertEqual(len(discovery['chats']), 2)
        self.assertTrue(all('lastMessage' not in chat and 'last_message' not in chat
                            for chat in discovery['chats']))
        self.assertEqual(filter_metadata(data, set(), login=True)['chats'], [])

    def test_history_response_messages_are_not_removed(self):
        data = {'messages': [{'text': 'никого', 'attaches': []}]}
        self.assertEqual(filter_metadata(data, {'-10'}, login=False), data)

    def test_new_session_config_preserves_mapping_and_keeps_backup(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'config.json'
            original = {'mode': 'observe', 'session_dir': 'old', 'chats': {'-10': 'Test'}}
            path.write_text(json.dumps(original), encoding='utf-8')
            save_session_config(path, Path(folder) / 'new')
            updated = json.loads(path.read_text(encoding='utf-8'))
            self.assertEqual(updated['chats'], original['chats'])
            backups = list(Path(folder).glob('config.json.backup-*'))
            self.assertEqual(len(backups), 1)
            self.assertEqual(json.loads(backups[0].read_text(encoding='utf-8')), original)

    def test_new_session_directory_never_reuses_existing_one(self):
        with tempfile.TemporaryDirectory() as folder, patch('barco.observer.agent.PROJECT_ROOT', Path(folder)):
            first, second = new_session_directory(), new_session_directory()
            self.assertNotEqual(first, second)
            self.assertTrue(first.is_dir())
            self.assertTrue(second.is_dir())

    def test_nested_or_tuple_keyboard_payload_is_normalized(self):
        payload = {'chats': ({'lastMessage': {'attaches': (
            {'_type': 'INLINE_KEYBOARD'},)}},)}
        result = normalize_payload(payload)
        self.assertEqual(result['chats'][0]['lastMessage']['attaches'],
                         [{'_type': UNSUPPORTED_KEYBOARD}])
    def test_only_missing_keyboard_is_normalized_not_other_malformed_data(self):
        good = {'_type': 'INLINE_KEYBOARD', 'keyboard': {'buttons': []}, 'callbackId': 'x'}
        bad = {'_type': 'INLINE_KEYBOARD', 'keyboard': None}
        other = {'_type': 'PHOTO'}
        payload = {'chats': [{'lastMessage': {'id': 'not-valid', 'text': 'никого',
                    'attaches': [good, bad, other, {'type': 'INLINE_KEYBOARD'}]}}], 'token': 'private'}
        result = normalize_payload(payload)
        self.assertEqual(result['chats'][0]['lastMessage']['id'], 'not-valid')
        self.assertEqual(result['token'], 'private')
        self.assertEqual(result['chats'][0]['lastMessage']['attaches'],
                         [good, bad, other, {'_type': UNSUPPORTED_KEYBOARD}])
        self.assertEqual(payload['chats'][0]['lastMessage']['attaches'][-1], {'type': 'INLINE_KEYBOARD'})

    def test_validation_diagnostics_never_include_input_context_or_raw_error(self):
        from pydantic import BaseModel, ValidationError

        class Payload(BaseModel):
            count: int

        try:
            Payload(count='PRIVATE_TOKEN_AND_MESSAGE')
        except ValidationError as error:
            summary = '\n'.join(validation_summary(error))
        self.assertIn('count: int_parsing', summary)
        self.assertNotIn('PRIVATE_TOKEN_AND_MESSAGE', summary)
        self.assertEqual(validation_summary(RuntimeError('SECRET')), [])

    def test_observer_has_no_control_network_or_browser_imports(self):
        root = Path(__file__).resolve().parents[1] / 'barco' / 'observer'
        forbidden = ('barco.api', 'barco.player', 'barco.scheduler', 'barco.ingest',
                     'selenium', 'httpx', 'requests', 'subprocess')
        for path in root.glob('*.py'):
            tree = ast.parse(path.read_text(encoding='utf-8'))
            imports = []
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    imports.extend(item.name for item in node.names)
                elif isinstance(node, ast.ImportFrom):
                    imports.append(node.module or '')
            self.assertFalse(any(name == prefix or name.startswith(prefix + '.')
                                 for name in imports for prefix in forbidden), path.name)

    def test_only_observe_mode_and_signed_chat_ids(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'config.json'
            data = dict(mode='observe', session_dir=folder, chats={'-10': 'Test'})
            path.write_text(json.dumps(data), encoding='utf-8')
            self.assertEqual(load_config(path)['chats'], {'-10': 'Test'})
            for field, value in (('mode', 'apply'), ('chats', {'-010': 'Test'}),
                                 ('interval_seconds', 1), ('session_dir', 'relative')):
                invalid = dict(data, **{field: value})
                path.write_text(json.dumps(invalid), encoding='utf-8')
                with self.assertRaises(ValueError):
                    load_config(path)
