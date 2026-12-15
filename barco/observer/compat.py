"""Narrow PyMax 2.5.0 compatibility, local to the observation client's responses."""
from collections.abc import Mapping

UNSUPPORTED_KEYBOARD = 'OBSERVER_INLINE_KEYBOARD_WITHOUT_LAYOUT'
ADAPTER_VERSION = 3


def filter_metadata(payload, allowed_chats, login=False):
    """Discard unneeded login history and chat previews before SDK validation.

    The server may still send them; this is local filtering, not server permissions.
    None means explicit chat-list discovery, not permission to monitor all chats.
    """
    if not isinstance(payload, Mapping):
        return payload
    result = dict(payload)

    def selected(chat):
        return (allowed_chats is None or isinstance(chat, Mapping)
                and str(chat.get('id')) in allowed_chats)

    def metadata(chat):
        if not isinstance(chat, Mapping):
            return chat
        return {key: value for key, value in chat.items()
                if key not in ('lastMessage', 'last_message')}

    if isinstance(result.get('chats'), (list, tuple)):
        result['chats'] = [metadata(chat) for chat in result['chats'] if selected(chat)]
    if isinstance(result.get('chat'), Mapping):
        result['chat'] = metadata(result['chat']) if selected(result['chat']) else None
    if login:
        # History is fetched separately from explicitly allowed chats, never from login sync.
        result.pop('messages', None)
    return result


def normalize_payload(value, stats=None):
    """Keep malformed keyboard as an unsupported attachment, not a plain text message.

    Never invent a keyboard or remove the attachment: observation must still require
    manual review. Other missing/invalid SDK fields remain validation errors.
    """
    if isinstance(value, (list, tuple)):
        return [normalize_payload(item, stats) for item in value]
    if not isinstance(value, Mapping):
        return value
    if (value.get('_type', value.get('type')) == 'INLINE_KEYBOARD'
            and 'keyboard' not in value):
        if stats is not None:
            stats['keyboards'] += 1
        return {'_type': UNSUPPORTED_KEYBOARD}
    return {key: normalize_payload(item, stats) for key, item in value.items()}


def observation_client(base):
    """Do not patch installed PyMax, global models, other clients or the Hub session."""
    class ObservationClient(base):
        def _build_app(self):
            app = super()._build_app()
            invoke = app.invoke
            self.observer_compat_stats = {'responses': 0, 'keyboards': 0}

            async def normalized_invoke(*args, **kwargs):
                # Normalize at the API boundary, immediately before typed response parsing.
                response = await invoke(*args, **kwargs)
                self.observer_compat_stats['responses'] += 1
                payload = filter_metadata(response.payload,
                                          getattr(self, 'observer_allowed_chats', None),
                                          login=getattr(response, 'opcode', None) == 19)
                return response.model_copy(update={
                    'payload': normalize_payload(payload, self.observer_compat_stats)})

            app.invoke = normalized_invoke
            return app

    return ObservationClient
