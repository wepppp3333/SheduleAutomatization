"""Conservative text classification. Decisions are descriptions, never commands."""
from dataclasses import dataclass
import re
import unicodedata

PROFILES = {'lukoyanov', 'novospasskoye', 'shikhazany'}

@dataclass(frozen=True)
class Decision:
    kind: str
    mentioned_time: str | None = None

    @property
    def description(self):
        return {
            'current': 'Текущий сеанс: выключить очередь, остановить фильм, если идёт, '
                       'выключить лампу и закрыть заслонку; включить очередь сразу.',
            'pause15': 'Сразу выключить очередь, остановить фильм, если идёт, выключить '
                       'лампу и закрыть заслонку; включить очередь через 15 минут. '
                       'Указанное время не является временем запуска действия.',
            'review': 'Неоднозначное сообщение: требуется ручная проверка, сценарий не выбран.',
            'queue_on': 'Сразу включить очередь, только если она выключена. Если уже включена, '
                        'ничего не переключать. Указанного времени не ждать; отдельные команды '
                        'Play, лампы и заслонки не отправлять.',
            'stop_off': 'Сразу выключить очередь, остановить фильм, если идёт, выключить лампу '
                        'и закрыть заслонку. Очередь оставить выключенной; таймер включения не создавать.',
        }[self.kind]


def classify(text, profile='lukoyanov'):
    if profile not in PROFILES:
        raise ValueError('Unknown observer rules profile')
    if not isinstance(text, str) or len(text) > 4000:
        return None
    value = ' '.join(unicodedata.normalize('NFKC', text).lower().replace('ё', 'е').split())
    if profile == 'novospasskoye':
        return classify_novospasskoye(value)
    if profile == 'shikhazany':
        return classify_shikhazany(value)
    # Strip only explicitly supported salutations/addresses, not arbitrary words.
    # An address is not a sender filter; every author in an allowed chat is accepted.
    prefix = r'(?:(?:доброе утро|добрый день|здравствуйте)(?:\s*[,!.]\s*|\s+)|илья\s*,\s*)'
    for _ in range(2):
        value, removed = re.subn(r'^' + prefix, '', value, count=1)
        if not removed:
            break
    absence = r'(?:у\s+нас\s+)?(?:никого(?:\s+нет)?|нет\s+(?:людей|зрителей))'
    ending = r'(?:(?:\s*[,!.]\s*|\s+)выключай)?[.!]*'
    if re.fullmatch(r'выключай[.!]*', value) or re.fullmatch(absence + ending, value):
        return Decision('current')
    clock = (r'на\s+(?P<hour>[01]?\d|2[0-3])'
             r'(?:(?:\s*[:.,]\s*|\s+)(?P<minute>[0-5]\d))?'
             r'(?:\s*ч)?(?:\s*\.\s*|\s+)')
    match = re.fullmatch(clock + absence + ending, value)
    if match:
        return Decision('pause15', f'{int(match["hour"]):02d}:{int(match["minute"] or 0):02d}')
    if re.search(r'\b(?:никого|зрителей|людей|выключай)\b', value):
        # Questions, qualifications, past tense, quotes and mixed session reports are not commands.
        return Decision('review')
    return None


def classify_novospasskoye(value):
    related = re.search(r'\b(?:вкл(?=\d)|(?:вкл|выкл|включ(?:и(?:те)?|ай(?:те)?)|выключ\w*|никого|зрител\w*|людей)\b)', value)
    if not related:
        return None
    # Keep separators inside clock values, but allow punctuation between command words.
    value = ' '.join(re.sub(r'(?<!\d)[.,!]+|[.,!]+(?!\d)', ' ', value).split())
    if (re.search(r'[?«»"<>„“”]', value)
            or re.search(r'\b(?:пока|завтра|вчера|ждем|может|если)\b', value)
            or re.search(r'\bне\s+(?:выключ\w*|включ\w*|надо|нужно)\b', value)):
        return Decision('review')
    prefix = r'(?:(?:доброе утро|добрый день|добрый вечер|здравствуйте|привет|илья)\s+)'
    for _ in range(3):
        value, removed = re.subn(r'^' + prefix, '', value, count=1)
        if not removed:
            break
    clock = (r'(?P<hour>[01]?\d|2[0-3])'
             r'(?:(?:\s*[:.,-]\s*|\s+)(?P<minute>[0-5]\d))?(?:\s*ч)?')
    for pattern in (
        r'включи(?:те)?(?:\s+пожалуйста)?(?:\s+(?:(?:в|на)\s+)?' + clock + r')?',
        r'(?:(?:в|на)\s+)?' + clock + r'\s+включи(?:те)?(?:\s+пожалуйста)?',
        r'вкл(?:\s*(?:(?:в|на)\s+)?' + clock
        + r'(?:\s+(?:[01]?\d|2[0-3])\s+[0-5]\d\s+отправка)?)?',
    ):
        match = re.fullmatch(pattern, value)
        if match:
            mentioned = (f'{int(match["hour"]):02d}:{int(match["minute"] or 0):02d}'
                         if match['hour'] else None)
            return Decision('queue_on', mentioned)
    stop = r'(?:выкл|выключай(?:те)?|выключаю|выключила|выключили)'
    reason = r'(?:зрителей нет|зрители не пришли|что[- ]то не пришли\s+а билеты куплены)'
    if re.fullmatch(r'(?:все\s+)?' + stop + r'(?:\s+и\s+выключаю)?(?:\s+' + reason + r')?', value):
        return Decision('stop_off')
    absence = r'(?:у нас )?(?:никого(?: нет)?|нет (?:людей|зрителей)|зрителей нет|зрители не пришли)'
    if re.fullmatch(absence + r'(?:\s+' + stop + r')?', value):
        return Decision('stop_off')
    match = re.fullmatch(r'на\s+' + clock + r'\s+' + absence + r'(?:\s+' + stop + r')?', value)
    if match:
        return Decision('stop_off', f'{int(match["hour"]):02d}:{int(match["minute"] or 0):02d}')
    return Decision('review')


def classify_shikhazany(value):
    # Strip only observed emotional emoji suffixes, never question/negation symbols.
    emotional = set('😞🤷♀♂\u200d\ufe0f')
    while value and (value[-1].isspace() or value[-1] in emotional
                     or '\U0001f3fb' <= value[-1] <= '\U0001f3ff'):
        value = value[:-1]
    related = re.search(r'\b(?:никого|никто|зрител\w*|люд\w*|выключ\w*|отключ\w*|'
                        r'останов\w*|ушли|включ\w*)\b', value)
    if not related:
        return None
    value = ' '.join(re.sub(r'[,.!]+', ' ', value).split())
    if re.search(r'\b(?:свет|интернет|ключик)\b', value):
        return None
    prefix = r'(?:(?:доброе утро|добрый день|добрый вечер|здравствуйте|привет|илья)\s+)'
    for _ in range(3):
        value, removed = re.subn(r'^' + prefix, '', value, count=1)
        if not removed:
            break
    if re.fullmatch(r'(?:я\s+)?(?:выключил|выключила|выключили|выключаю|отключился|не выключается)', value):
        return None
    if (re.search(r'[?❓❔⁉«»"<>„“”]', value)
            or re.search(r'\b(?:пока|еще|ждем|может|если|вчера|завтра|должны|после|перед)\b', value)
            or re.search(r'\bне\s+(?:выключ\w*|отключ\w*|остан\w*|надо|нужно)\b', value)):
        return Decision('review')
    absence = r'(?:нет никого|никого(?: нет)?|нет зрителей|зрителей нет|никто не пришел|все ушли)'
    request = r'(?:выключи(?:те)?|выключай(?:те)?|можно выключить|останови(?:те)? фильм)(?:\s+пожалуйста)?'
    if (re.fullmatch(absence + r'(?:\s+' + request + r')?', value)
            or re.fullmatch(request + r'(?:\s+' + absence + r')?', value)):
        return Decision('current')
    return Decision('review')
