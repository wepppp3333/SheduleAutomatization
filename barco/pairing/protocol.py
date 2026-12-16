"""One-use pairing over the existing Tailscale guardian port; no control calls."""
import base64
import hashlib
import hmac
import json
import re
import secrets
import time

from cryptography.hazmat.primitives.ciphers.aead import AESGCM


def new_code():
    value=base64.b32encode(secrets.token_bytes(20)).decode()
    return 'BC1-'+'-'.join(value[i:i+4] for i in range(0,32,4))


def material(code):
    if not isinstance(code,str) or len(code)>128:raise ValueError('Неверный формат кода сопряжения.')
    compact=re.sub(r'[\s-]','',code.upper())
    if not re.fullmatch(r'BC1[A-Z2-7]{32}',compact):
        raise ValueError('Неверный формат кода сопряжения.')
    secret=base64.b32decode(compact[3:])
    identifier=hmac.new(secret,b'barco-pair-id-v1',hashlib.sha256).hexdigest()[:32]
    auth=hmac.new(secret,b'barco-pair-read-v1',hashlib.sha256).hexdigest()
    key=hmac.new(secret,b'barco-pair-encryption-v1',hashlib.sha256).digest()
    return identifier,auth,key


def seal(code,payload,now=None):
    identifier,auth,key=material(code)
    expiry=int((time.time() if now is None else now)+300)
    aad=f'barco-pair-v1:{identifier}:{expiry}'.encode()
    nonce=secrets.token_bytes(12)
    encrypted=AESGCM(key).encrypt(nonce,json.dumps(payload).encode(),aad)
    return {'version':1,'id':identifier,'expires':expiry,'nonce':base64.b64encode(nonce).decode(),
            'ciphertext':base64.b64encode(encrypted).decode(),
            'auth_digest':hashlib.sha256(auth.encode()).hexdigest()}


def unseal(code,offer,now=None):
    identifier,_,key=material(code)
    now=time.time() if now is None else now
    if (offer.get('version')!=1 or offer.get('id')!=identifier or type(offer.get('expires')) is not int
            or not now<offer['expires']<=now+330):
        raise ValueError('Предложение сопряжения устарело или не совпадает с кодом.')
    try:
        nonce=base64.b64decode(offer['nonce'],validate=True)
        ciphertext=base64.b64decode(offer['ciphertext'],validate=True)
        if len(nonce)!=12 or len(ciphertext)>8192:raise ValueError()
        aad=f"barco-pair-v1:{identifier}:{offer['expires']}".encode()
        value=AESGCM(key).decrypt(nonce,ciphertext,aad)
        payload=json.loads(value)
        if not isinstance(payload,dict):raise ValueError()
        return payload
    except Exception:
        raise ValueError('Не удалось проверить зашифрованные данные сопряжения.') from None
