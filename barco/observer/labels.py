"""Private terminal labels; never use phone numbers or derive users from chat IDs."""
import re
import unicodedata


def terminal_label(value):
    value = re.sub(r'\x1b\[[0-?]*[ -/]*[@-~]', '', str(value or ''))
    return ''.join(c for c in value if not unicodedata.category(c).startswith('C')).strip()


def profile_name(user):
    fallback = ''
    for entry in getattr(user, 'names', []) or []:
        full = terminal_label(getattr(entry, 'name', None))
        first = terminal_label(getattr(entry, 'first_name', None))
        last = terminal_label(getattr(entry, 'last_name', None))
        if first and last:
            return f'{first} {last}'
        if full and last:
            return full if full.casefold().endswith(last.casefold()) else f'{full} {last}'
        if not fallback:
            fallback = full or first or last
    return fallback


async def dialog_labels(client, chats):
    own_id = getattr(getattr(getattr(client, 'me', None), 'contact', None), 'id', None)
    peers, labels = {}, {}
    for chat in chats:
        title = terminal_label(getattr(chat, 'title', None))
        kind = getattr(chat, 'type', None)
        kind = getattr(kind, 'value', kind)
        labels[chat.id] = title or {'DIALOG': 'Личный диалог — имя недоступно',
                           'CHAT': 'Группа без названия',
                           'CHANNEL': 'Канал без названия'}.get(kind, 'Без названия')
        if kind == 'DIALOG' and own_id is not None:
            others = [uid for uid in (getattr(chat, 'participants', None) or {}) if uid != own_id]
            if len(others) == 1:
                peers[chat.id] = others[0]
    if peers:
        try:
            names = {}
            ids = sorted(set(peers.values()))
            for start in range(0, len(ids), 50):
                users = await client.get_users(ids[start:start + 50])
                names.update({user.id: profile_name(user) for user in users})
            for chat_id, peer in peers.items():
                if names.get(peer):
                    labels[chat_id] = names[peer]
        except Exception:
            # SDK error bodies can include private profile/session data.
            print('Часть имён недоступна; список чатов будет показан без них.')
    return labels
