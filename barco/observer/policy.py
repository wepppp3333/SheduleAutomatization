"""Explicit manual-confirmation policy. No networking or hardware operations."""

CINEMA_PROFILES = {'lukoyanov': 'lukoyanov', 'novospasskoye': 'novospasskoye',
                   'shikhazany': 'shikhazany'}
PROFILE_ACTIONS = {'lukoyanov': {'current', 'pause15'},
                   'novospasskoye': {'queue_on', 'stop_off'}, 'shikhazany': {'current'}}


def configured_target(config, chat):
    if config.get('confirmations_enabled') is not True:
        return None
    cinema = config.get('chat_cinemas', {}).get(str(chat))
    profile = config.get('chat_profiles', {}).get(str(chat), 'lukoyanov')
    if str(chat) not in config.get('chats', {}) or CINEMA_PROFILES.get(cinema) != profile:
        return None
    return cinema


def confirmation_is_dry_run(config, chat):
    """Legacy global mode plus an explicit per-cinema live allowlist."""
    cinema = configured_target(config, chat)
    return config.get('confirmation_dry_run', True) and cinema not in config.get('confirmation_live_cinemas', [])
