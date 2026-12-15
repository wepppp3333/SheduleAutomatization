"""Deliver observation-only notices through the existing bot, without cinema API calls."""
import asyncio
import logging
import time
from telegram import InlineKeyboardButton, InlineKeyboardMarkup
from barco.observer.store import DATABASE, ObserverStore

logger = logging.getLogger('barco-max-notifications')


async def deliver(application, recipients, path=DATABASE):
    if not recipients or not path.exists():
        return
    store = ObserverStore(path)
    try:
        for recipient in sorted(recipients):
            for event, text in store.pending(recipient):
                try:
                    proposal = store.proposal(event=event)
                    keyboard = None
                    if proposal and proposal['status'] == 'pending' and proposal['expires'] > time.time():
                        keyboard = InlineKeyboardMarkup([[
                            InlineKeyboardButton('Подтвердить (тест)' if proposal['dry_run'] else 'Подтвердить действие',
                                                 callback_data='mx:yes:' + proposal['token']),
                            InlineKeyboardButton('Отмена', callback_data='mx:no:' + proposal['token']),
                        ]])
                    await application.bot.send_message(chat_id=recipient, text=text,
                                                       parse_mode=None, disable_web_page_preview=True,
                                                       reply_markup=keyboard)
                except Exception as error:
                    logger.warning('MAX notice delivery failed (%s)', type(error).__name__)
                    break
                store.acknowledge(event, recipient)
    finally:
        store.close()


async def poll_observer(application, recipients):
    while True:
        try:
            await deliver(application, recipients)
        except Exception as error:
            logger.warning('MAX outbox unavailable (%s)', type(error).__name__)
        await asyncio.sleep(20)
