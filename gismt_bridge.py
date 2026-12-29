"""UPDCHZ ↔ GIS MT True API (read-only), adapted from ScanFlashMark.

Windows CryptoPro/CAdESCOM for JWT authentication, verified hierarchical
SSCC → SSCC → KI expansion, each KI status & owner from its own True API reply.
No documents, aggregation changes, PostgreSQL, or writes to GIS MT.
Python 3.10+; dependencies: Windows PowerShell and CryptoPro CAdESCOM.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable, Any
import re
import threading
import time

import json
import os
import subprocess
from http.client import HTTPSConnection
from urllib.parse import urlsplit, urlencode

PROD = "https://markirovka.crpt.ru"
SANDBOX = "https://markirovka.sandbox.crptech.ru"
GS = "\x1d"
STATUS_RU = {
    "INTRODUCED": "В обороте", "IN_CIRCULATION": "В обороте",
    "EMITTED": "Эмитирован", "APPLIED": "Нанесён",
    "DISAGGREGATION": "Расформирован", "RETIRED": "Выбыл из оборота",
    "WRITTEN_OFF": "Списан", "WITHDRAWN": "Отозван",
    "FORMED": "Сформирован", "RESERVED": "Зарезервирован",
    "CANCELLED": "Аннулирован", "NOT_FOUND": "Не найден в ГИС МТ",
}


class GisMtError(RuntimeError):
    pass


class RequestError(GisMtError):
    def __init__(self, status):
        self.status = status
        super().__init__(f"True API вернул HTTP {status}")


# Recognize only a complete 91/92 tail after a bounded serial. Do not cut
# at a literal "91" inside an ordinary serial. A 44/88-character signature
# is checked structurally, not cryptographically.
_CRYPTO = re.compile(r"91[A-Za-z0-9]{4}\x1d?92([A-Za-z0-9+/]+={0,2})\Z")
_BRACKET_CRYPTO = re.compile(r"\(91\)[A-Za-z0-9]{4}\(92\)([A-Za-z0-9+/]+={0,2})\Z")
_BRACKET_93 = re.compile(r"\(93\)[A-Za-z0-9+/]{4}\Z")


def normalize_code(code: str) -> tuple[str, bool]:
    """Return canonical identification code and whether a crypto tail was removed."""
    if not isinstance(code, str):
        raise ValueError("Код должен быть строкой (не числом Excel).")
    if re.search(r"[А-Яа-яЁё]", code):
        raise ValueError("SFM-SCAN-041: кириллица в коде; переключите раскладку на EN.")
    value = code.strip().replace("<GS>", GS).replace("[GS]", GS).replace("\\x1d", GS)
    if value.startswith(("]d2", "]C1")):
        value = value[3:]
    if value.startswith("(00)"):
        value = re.sub(r"\(([0-9]{2,4})\)", r"\1", value)
    if value.startswith("(01)"):
        value = value.replace("(01)", "01", 1).replace("(21)", "21", 1)
    if re.fullmatch(r"[0-9]{18}", value):
        value = "00" + value
    if value.startswith("00"):
        if len(value) < 20 or not re.fullmatch(r"[0-9]{18}", value[2:20]):
            raise ValueError("У транспортной упаковки должно быть 18 цифр после AI 00.")
        digits = value[2:20]
        expected = (-sum(int(d) * (3 if i % 2 == 0 else 1)
                         for i, d in enumerate(reversed(digits[:17])))) % 10
        if int(digits[-1]) != expected:
            raise ValueError("Неверная контрольная цифра транспортной упаковки по GS1 Mod10.")
        return value, False
    if not value.startswith("01"):
        raise ValueError("Поддерживаются только КИЗ (01) и Транспортные упаковки (00).")
    if len(value) < 19 or not re.fullmatch(r"[0-9]{14}", value[2:16]) or value[16:18] != "21":
        raise ValueError("КИ должен начинаться с 01 + GTIN14 + 21 + серийный номер.")
    body = value[18:]
    serial, sep, remainder = body.partition(GS)
    removed = bool(sep and remainder.startswith(("91", "93", "(91)", "(93)")))
    # Some scanners omit the FIRST GS but preserve the key/signature separator.
    # A full recognizable suffix must begin within the maximum serial length.
    if len(serial) > 20 or (sep and remainder.startswith("92")) or (code.lstrip().startswith(("(01)", "]d2(01)", "]C1(01)")) and "(" in serial):
        candidates = set()
        for pos in range(1, min(20, len(body)-1)+1):
            if GS in body[:pos]:
                break
            tail = body[pos:]
            m = _CRYPTO.fullmatch(tail) or _BRACKET_CRYPTO.fullmatch(tail)
            if (m and len(m[1]) in (44,88)) or _BRACKET_93.fullmatch(tail):
                candidates.add(body[:pos])
        if len(candidates)==1:
            serial = candidates.pop()
            removed = True
        elif len(candidates)>1 or (sep and remainder.startswith('92')):
            raise ValueError("Неоднозначная граница криптохвоста.")
    if not serial:
        raise ValueError("КИ не содержит серийный номер.")
    if len(serial) > 20:
        raise ValueError("Серийный номер КИ длиннее 20 символов; криптохвост не распознан.")
    return value[:18] + serial, removed


def clean_code(code: str) -> str:
    return normalize_code(code)[0]


def _base_sscc(code: str) -> str | None:
    return code[:20] if code.startswith("00") and len(code) >= 20 else None


# The script is constant. Neither the challenge nor certificate data are
# interpolated into PowerShell code or passed via command-line arguments.
_CADES = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$stage = 'input'
try {
    $request = [Console]::In.ReadToEnd() | ConvertFrom-Json
    if (!$request.thumb) {
        $stage = 'windows'
        $available = @()
        $now = Get-Date
        foreach ($cert in (Get-ChildItem Cert:\CurrentUser\My)) {
            if ($cert.HasPrivateKey -and $cert.NotBefore -le $now -and $cert.NotAfter -gt $now) {
                $available += @{thumbprint=$cert.Thumbprint; subject=$cert.Subject}
            }
        }
        ConvertTo-Json -InputObject $available -Compress
        return
    }
    $stage = 'com'
    $store = New-Object -ComObject CAdESCOM.Store
    $stage = 'store'
    # Open CurrentUser/My read-only. Some COM adapters fail when
    # PowerShell supplies optional parameters through the normal binder.
    try {
        $null = $store.Open(2, 'My', 0)
    } catch {
        $stage = 'com'
        $store = New-Object -ComObject CAdESCOM.Store
        $stage = 'store'
        $null = $store.GetType().InvokeMember('Open',
            [Reflection.BindingFlags]::InvokeMethod, $null, $store, [object[]]@())
    }
    try {
        $stage = 'find'
        $found = $store.Certificates.Find(0, $request.thumb, $false)
        if ($found.Count -lt 1) { throw 'Missing' }
        $cert = $found.Item(1)
        if ($cert.Thumbprint -ne $request.thumb) { throw 'Mismatch' }
        $stage = 'signer'
        $signer = New-Object -ComObject CAdESCOM.CPSigner
        $signer.Certificate = $cert
        $signed = New-Object -ComObject CAdESCOM.CadesSignedData
        $signed.ContentEncoding = 1
        $signed.Content = $request.data
        $stage = 'sign'
        $signature = $signed.SignCades($signer, 1, $false)
        ConvertTo-Json -InputObject $signature -Compress
    } finally { $null = $store.Close() }
} catch {
    $err = $_.Exception.GetBaseException()
    @{stage=$stage; code=('0x{0:X8}' -f $err.HResult)} | ConvertTo-Json -Compress
}
"""

_STAGES = {
    'input': 'Чтение параметров PowerShell',
    'windows': 'Чтение личных сертификатов Windows',
    'com': 'КриптоПро CAdESCOM недоступен. Проверьте установку КриптоПро ЭЦП Browser plug-in',
    'store': 'Открытие хранилища КриптоПро',
    'find': 'Выбранный сертификат не найден в КриптоПро',
    'signer': 'Подключение ключа к КриптоПро',
    'sign': 'Подпись не выполнена. Проверьте токен и подтверждение PIN в КриптоПро',
}


def _crypto(**request):
    if os.name != 'nt':
        raise GisMtError('Для УКЭП требуются Windows и КриптоПро CAdESCOM.')
    failures = []
    for folder in ('System32', 'SysWOW64'):
        exe = os.path.join(os.environ['SystemRoot'], folder, 'WindowsPowerShell',
                           'v1.0', 'powershell.exe')
        if folder == 'SysWOW64' and not os.path.isfile(exe):
            break
        try:
            process = subprocess.run([exe, '-STA', '-NoProfile', '-NonInteractive', '-Command', _CADES],
                input=json.dumps(request).encode('ascii'), capture_output=True,
                creationflags=subprocess.CREATE_NO_WINDOW, timeout=120, check=True)
            result = json.loads(process.stdout)
        except subprocess.TimeoutExpired:
            raise GisMtError('Время ожидания КриптоПро истекло (120 с).') from None
        except subprocess.CalledProcessError as exc:
            raise GisMtError(f'PowerShell завершился с кодом {exc.returncode}.') from None
        except OSError as exc:
            raise GisMtError(f'Запуск PowerShell: ошибка Windows {exc.winerror}.') from None
        except ValueError:
            raise GisMtError('Не удалось прочитать ответ PowerShell.') from None
        if not isinstance(result, dict):
            return result
        stage = result.get('stage')
        message = _STAGES.get(stage, 'Ошибка КриптоПро')
        failures.append(f"{message} ({folder}, {result.get('code')}).")
        if stage not in ('com', 'store', 'find'):
            break
    raise GisMtError(' '.join(failures))


def list_certificates():
    return _crypto(thumb='', data='')


def _com_module():
    import sys
    from pathlib import Path
    from importlib.machinery import ExtensionFileLoader
    from importlib.util import module_from_spec, spec_from_loader
    # The standalone Windows distribution carries the two pywin32 DLLs.
    base = Path(getattr(sys, '_MEIPASS', ''))
    if getattr(sys, '_MEIPASS', None) and (base / 'pythoncom312.dll').is_file():
        for name in ('pywintypes','pythoncom'):
            if name not in sys.modules:
                loader = ExtensionFileLoader(name, str(base / (name+'312.dll')))
                module = module_from_spec(spec_from_loader(name,loader))
                loader.exec_module(module)
                sys.modules[name] = module
    import pythoncom
    import win32com.client  # pythoncom needs VARIANT during Invoke
    return pythoncom


def _com_hresult(error):
    info = getattr(error, 'excepinfo', None)
    value = (info[5] if info and len(info) > 5 else None) or getattr(error, 'hresult', None)
    return value & 0xffffffff if isinstance(value, int) else None


def _direct_sign(data, thumb):
    """Call CAdESCOM in the worker's own apartment, without PowerShell."""
    import contextlib
    stage = 'com'
    operation = 'pythoncom'
    initialized = opened = False
    try:
        com = _com_module()
        com.CoInitialize()
        initialized = True

        def create(name):
            nonlocal operation
            operation = 'CAdESCOM.' + name
            return com.CoCreateInstance(operation, None, com.CLSCTX_SERVER, com.IID_IDispatch)

        def invoke(obj, name, flags, result, *args):
            nonlocal operation
            operation = name
            return obj.Invoke(obj.GetIDsOfNames(0,name),0,flags,result,*args)

        store = create('Store')
        stage = 'store'
        # Request a result VARIANT even for Open. Some COM adapters reject
        # a null output pointer. Only retry E_POINTER before signing.
        try:
            invoke(store,'Open',com.DISPATCH_METHOD,1,2,'My',0)
        except com.com_error as error:
            if _com_hresult(error) != 0x80004003:
                raise
            store = create('Store')
            invoke(store,'Open',com.DISPATCH_METHOD,1)
        opened = True
        stage = 'find'
        certs = invoke(store,'Certificates',com.DISPATCH_PROPERTYGET,1)
        found = invoke(certs,'Find',com.DISPATCH_METHOD,1,0,thumb,False)
        if not invoke(found,'Count',com.DISPATCH_PROPERTYGET,1):
            raise GisMtError(_STAGES['find'])
        cert = invoke(found,'Item',com.DISPATCH_PROPERTYGET,1,1)
        actual = invoke(cert,'Thumbprint',com.DISPATCH_PROPERTYGET,1)
        if actual.replace(' ','').upper() != thumb.replace(' ','').upper():
            raise GisMtError('Отпечаток выбранной УКЭП не совпал.')
        stage = 'signer'
        signer = create('CPSigner')
        try:
            invoke(signer,'Certificate',com.DISPATCH_PROPERTYPUTREF,0,cert)
        except com.com_error as error:
            if error.hresult not in (-2147352573, -2147352571):
                raise
            invoke(signer,'Certificate',com.DISPATCH_PROPERTYPUT,0,cert)
        signed = create('CadesSignedData')
        invoke(signed,'ContentEncoding',com.DISPATCH_PROPERTYPUT,0,1)
        invoke(signed,'Content',com.DISPATCH_PROPERTYPUT,0,data)
        stage = 'sign'
        return invoke(signed,'SignCades',com.DISPATCH_METHOD,1,signer,1,False,0)
    except GisMtError:
        raise
    except Exception as exc:
        hr = _com_hresult(exc)
        reason = f'0x{hr & 0xffffffff:08X}' if hr else type(exc).__name__
        if isinstance(exc,(AttributeError,ModuleNotFoundError)) and getattr(exc,'name',None):
            reason += ': ' + exc.name
        message = f'КриптоПро напрямую: {operation} ({reason})'
        if stage == 'sign':
            raise GisMtError(message) from None
        raise _SetupFailure(message) from None
    finally:
        if opened:
            with contextlib.suppress(Exception):
                invoke(store,'Close',com.DISPATCH_METHOD,1)
        if initialized:
            com.CoUninitialize()


class _SetupFailure(Exception):
    pass


def sign_auth_challenge(data_b64, thumbprint):
    if not thumbprint or not isinstance(data_b64, str) or not data_b64:
        raise GisMtError('Требуются сертификат и данные для подписи.')
    try:
        signature = _direct_sign(data_b64, thumbprint)
    except _SetupFailure as setup:
        try:
            signature = _crypto(thumb=thumbprint, data=data_b64)
        except GisMtError as other:
            raise GisMtError(f'{setup}. {other}') from None
    if not isinstance(signature, str) or not signature.strip():
        raise GisMtError('Нет подписи КриптоПро.')
    return ''.join(signature.split())


class _Response:
    def __init__(self, status, body):
        self.status_code, self.body = status, body

    def raise_for_status(self):
        if not 200 <= self.status_code < 300:
            raise GisMtError(f'True API вернул HTTP {self.status_code}')

    def json(self):
        return json.loads(self.body)


class _Transport:
    def __init__(self):
        self.lock = threading.Lock()
        self.idle = []

    def close(self):
        with self.lock:
            while self.idle:
                self.idle.pop().close()

    # HTTPSConnection uses system trust and does not follow redirects.
    def _send(self, url, timeout, body=None, headers=None):
        target = urlsplit(url)
        if 'https://' + target.netloc not in (PROD, SANDBOX) or target.scheme != 'https':
            raise GisMtError('Недопустимый адрес True API.')
        with self.lock:
            connection = self.idle.pop() if self.idle else None
        if connection and connection.host != target.hostname:
            connection.close()
            connection = None
        connection = connection or HTTPSConnection(target.hostname, timeout=timeout)
        connection.timeout = timeout
        try:
            if connection.sock:
                connection.sock.settimeout(timeout)
            path = target.path + ('?' + target.query if target.query else '')
            connection.request('GET' if body is None else 'POST', path, body,
                               {'Content-Type': 'application/json', **(headers or {})})
            response = connection.getresponse()
            result = _Response(response.status, response.read())
            result.retry_after = response.getheader('Retry-After')
            if response.will_close or '/auth/' in path:
                connection.close()
            else:
                with self.lock:
                    self.idle.append(connection)
            return result
        except Exception:
            connection.close()
            raise

    def get(self, url, timeout, headers=None):
        return self._send(url, timeout, headers=headers)

    def post(self, url, timeout, params=None, headers=None, **kwargs):
        if params:
            url += '?' + urlencode(params)
        return self._send(url, timeout, json.dumps(kwargs['json']).encode() if 'json' in kwargs else b'', headers)


class AuthSession:
    """In-memory JWT cache. Does not log/store tokens, keys, or PINs."""
    def __init__(self, inn: str, thumbprint: str, *, base_url: str = PROD,
                 http: Any = None, signer: Callable[[str, str], str] = sign_auth_challenge):
        if not re.fullmatch(r"(?:[0-9]{10}|[0-9]{12})", inn):
            raise ValueError("ИНН должен состоять из 10 или 12 цифр.")
        if base_url not in (PROD, SANDBOX):
            raise ValueError("Разрешены только официальные адреса True API.")
        self.inn, self.thumbprint = inn, thumbprint
        self.base_url = base_url.rstrip("/")
        self.http = http if http is not None else _Transport()
        self.signer = signer
        self._lock = threading.RLock()
        self._token: str | None = None
        self._expires_at = 0.0
        self.generation = 0

    def authorized(self, rejected=None):
        with self._lock:
            token = self.token(force=rejected == self.generation)
            return token, self.generation

    def _login(self) -> str:
        base = self.base_url + "/api/v3/true-api"
        reply = self.http.get(base + "/auth/key", timeout=20)
        reply.raise_for_status()
        challenge = reply.json()
        if not isinstance(challenge, dict) or not challenge.get("uuid") or not challenge.get("data"):
            raise GisMtError("/auth/key не вернул uuid/data.")
        signed = self.signer(challenge["data"], self.thumbprint)
        reply = self.http.post(base + "/auth/simpleSignIn", json={
            "uuid": challenge["uuid"], "data": signed,
            "inn": self.inn, "unitedToken": False,
        }, timeout=25)
        reply.raise_for_status()
        data = reply.json()
        token = data.get("token") if isinstance(data, dict) else None
        if not isinstance(token, str) or not token:
            raise GisMtError("/auth/simpleSignIn не вернул JWT.")
        self.generation += 1
        self._token = token
        # Same conservative in-memory TTL as ScanFlashMark: refresh 5 min early.
        self._expires_at = time.monotonic() + 10 * 3600
        return token

    def token(self, *, force: bool = False) -> str:
        with self._lock:
            if force or not self._token or time.monotonic() >= self._expires_at - 300:
                return self._login()
            return self._token


@dataclass(frozen=True)
class CodeState:
    code: str
    status: str | None
    status_ru: str
    owner_inn: str | None
    owner_name: str | None
    parent: str | None
    children: tuple[str, ...] | None  # None means API did NOT confirm composition
    gtin: str | None
    note: str = ""
    product: str = ""
    group: str = ""
    pack: str = ""


@dataclass
class HierarchyResult:
    root_sscc: str
    marks: list[dict] = field(default_factory=list)
    packages: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


class TrueApiReader:
    """Read-only True API. Status/owner ONLY from the code's own matched reply."""
    def __init__(self, auth: AuthSession, *, pg: str = "radio", batch_size: int = 1000):
        if not re.fullmatch(r"[a-z0-9_-]{1,32}", pg):
            raise ValueError("Недопустимый код товарной группы.")
        if not 1 <= batch_size <= 1000:
            raise ValueError("Лимит True API: до 1000 кодов за запрос.")
        self.auth, self.pg, self.batch_size = auth, pg, batch_size
        self.serial = threading.Lock()
        self.throttled = False
        self.pause_until = 0
        self._cache: dict[str, CodeState] = {}

    @staticmethod
    def _items(reply: Any) -> list[dict]:
        if isinstance(reply, dict):
            reply = reply.get("result")
        if not isinstance(reply, list):
            raise GisMtError("True API вернул неожиданный формат списка КИ.")
        return reply

    @staticmethod
    def _identities(row: dict) -> list[str]:
        info = row.get("cisInfo") if isinstance(row.get("cisInfo"), dict) else row
        fields = [row.get("requestedCis"), info.get("requestedCis"), info.get("cis")]
        ids = []
        for item in fields:
            if isinstance(item, str) and item:
                try:
                    ids.append(clean_code(item))
                except ValueError:
                    continue
        return list(dict.fromkeys(ids))

    @staticmethod
    def _state(code: str, row: dict | None, *, reason: str = "") -> CodeState:
        if row is None:
            return CodeState(code, None, "Статус не подтверждён", None, None,
                             None, None, None, reason or "Нет однозначного ответа от True API")
        if row.get("error") or row.get("errorMessage") or row.get("errorCode"):
            explicit_not_found = str(row.get("errorCode", "")).lower() == "cis_not_found"
            return CodeState(code, "NOT_FOUND" if explicit_not_found else None,
                             "Не найден в ГИС МТ" if explicit_not_found else "Статус не подтверждён",
                             None, None, None, None, None,
                             "Точный ответ cis_not_found" if explicit_not_found else "Ошибка ответа API")
        info = row.get("cisInfo") if isinstance(row.get("cisInfo"), dict) else row
        status = str(info.get("status") or "").strip().upper() or None
        if status in {"UNKNOWN", "NULL", "NONE", "?", "N/A"}:
            status = None
        children = None
        if "child" in info or "children" in info or "child" in row or "children" in row:
            value = (info.get("child") if "child" in info else info.get("children")
                     if "children" in info else row.get("child") if "child" in row else row.get("children"))
            if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
                return CodeState(code, status, STATUS_RU.get(status, status or "Статус не подтверждён"),
                                 info.get("ownerInn"), info.get("ownerName"),
                                 info.get("parent"), None, info.get("gtin"),
                                 "True API вернул недостоверный список вложений")
            try:
                children = tuple(clean_code(x) for x in value)
            except ValueError:
                children = None
        parent = info.get("parent", row.get("parent"))
        if isinstance(parent, str) and parent:
            try:
                parent = clean_code(parent)
            except ValueError:
                parent = None
        return CodeState(code=code, status=status,
                         status_ru=STATUS_RU.get(status, status or "Статус не подтверждён"),
                         owner_inn=info.get("ownerInn") or None,
                         owner_name=info.get("ownerName") or None,
                         parent=parent, children=children,
                         gtin=info.get("gtin") or None,
                         group=str(info.get("productGroup") or ""), pack=str(info.get("packageType") or ""),
                         product=str(info.get("productName") or row.get("productName") or "").strip(),
                         note="" if status else "В ответе нет подтверждённого статуса")

    def _request(self, batch: list[str]) -> list[dict]:
        url = self.auth.base_url + "/api/v3/true-api/cises/info"
        reply = self.request_json(url, params={"pg":self.pg}, json=batch)
        return self._items(reply)

    def request_json(self, url, *, get=False, missing_ok=False, **kwargs):
        """Authenticated read with the same retry policy for codes and documents."""
        from contextlib import nullcontext
        from http.client import HTTPException
        refreshed = False
        attempts = 0
        while True:
            token, generation = self.auth.authorized()
            try:
                with self.serial if self.throttled else nullcontext():
                    delay = self.pause_until - time.monotonic()
                    if delay > 0:
                        time.sleep(delay)
                    send = self.auth.http.get if get else self.auth.http.post
                    reply = send(url, headers={"Authorization":"Bearer "+token,
                                               "Accept":"application/json"},
                                 timeout=40, **kwargs)
            except (OSError, HTTPException):
                if attempts >= 2:
                    raise GisMtError("ГИС МТ не отвечает после трёх попыток.") from None
                attempts += 1
                time.sleep(attempts)
                continue
            if reply.status_code == 401 and not refreshed:
                self.auth.authorized(generation)
                refreshed = True
                continue
            if reply.status_code in (429,500,502,503,504) and attempts < 2:
                attempts += 1
                delay = 2 ** attempts
                if reply.status_code == 429:
                    self.throttled = True
                    header = getattr(reply,'retry_after',None)
                    if header and header.isdigit():
                        delay = max(delay,int(header))
                    if delay > 120:
                        raise GisMtError(f"Лимит ГИС МТ. Повторите через {delay} с.")
                    self.pause_until = time.monotonic()+delay
                else:
                    time.sleep(delay)
                continue
            if missing_ok and reply.status_code == 404:
                try:
                    error = reply.json()
                    if isinstance(error, dict) and error.get("error_message") == "Не найдены операции по запрашиваемому КИ":
                        return []
                except (ValueError, TypeError):
                    pass
            if reply.status_code >= 400:
                raise RequestError(reply.status_code)
            reply.raise_for_status()
            return reply.json()

    def read(self, codes: list[str], on_batch=None) -> dict[str, CodeState]:
        normalized = list(dict.fromkeys(clean_code(code) for code in codes))
        missing = [c for c in normalized if c not in self._cache]
        if not missing:
            return {code:self._cache[code] for code in normalized}
        batches = [missing[i:i+self.batch_size] for i in range(0,len(missing),self.batch_size)]
        if len(batches)==1:
            self._accept(missing,self._request(missing))
            if on_batch:
                on_batch(len(missing))
        else:
            from concurrent.futures import ThreadPoolExecutor, as_completed
            with ThreadPoolExecutor(max_workers=2) as pool:
                i = 0
                while i < len(batches):
                    step = 1 if self.throttled else 2
                    jobs = {pool.submit(self._request,b): b for b in batches[i:i+step]}
                    i += step
                    for job in as_completed(jobs):
                        self._accept(jobs[job],job.result())
                        if on_batch:
                            on_batch(len(jobs[job]))
        return {code:self._cache[code] for code in normalized}

    def _accept(self,batch,rows):
        # Explicit identities must match the queried code; never match by GTIN alone.
        matches: dict[str, list[dict]] = {c: [] for c in batch}
        bases = {}
        for c in batch:
            if c.startswith("00"):
                bases.setdefault(_base_sscc(c), []).append(c)
        for row in rows:
            if not isinstance(row, dict):
                continue
            ids = self._identities(row)
            hits = []
            candidates = {c for c in ids if c in matches}
            for key in ids:
                if len(bases.get(key,())) == 1:
                    candidates.add(bases[key][0])
            for c in candidates:
                if c in ids:
                    # A different explicit identifier cannot be silently ignored.
                    if all(x == c or (c.startswith("00") and
                                      x == _base_sscc(c)) for x in ids):
                        hits.append(c)
                elif (c.startswith("00") and len(c) > 20 and
                      len(bases.get(_base_sscc(c), [])) == 1 and
                      ids and all(x == _base_sscc(c) for x in ids)):
                    # Unique base-only SSCC response to one extended barcode.
                    hits.append(c)
            if len(hits) == 1:
                matches[hits[0]].append(row)
        for c in batch:
            rows_c = matches[c]
            self._cache[c] = (self._state(c, rows_c[0]) if len(rows_c) == 1 else
                              self._state(c, None, reason=(
                                  "Неоднозначный ответ True API" if len(rows_c) > 1 else
                                  "Ответ не сопоставлен с КИЗ или транспортной упаковкой")))

    def check_code(self, code):
        code = clean_code(code)
        if code.startswith('00'):
            return self.expand_sscc(code)
        state = self.read([code])[code]
        result = HierarchyResult(code)
        self._mark(result, code, state, state.parent, [state.parent] if state.parent else [])
        return self._finish(result)

    def expand_sscc(self, root: str, *, max_depth: int = 8,
                    max_items: int = 20000) -> HierarchyResult:
        """Breadth-first hierarchy. Queries every SSCC AND EVERY leaf KI directly."""
        if max_depth < 1 or max_items < 1:
            raise ValueError("Установите положительные ограничения обхода.")
        root = clean_code(root)
        if not root.startswith("00"):
            raise ValueError("Для раскрытия требуется транспортная упаковка.")
        result = HierarchyResult(root)
        frontier = [(root, (root,))]
        visited_packages: set[str] = set()
        seen_children: dict[str, str] = {}
        leaf_paths: dict[str, tuple[str, ...]] = {}
        for depth in range(max_depth + 1):
            if not frontier:
                break
            requested = [code for code, _ in frontier if code not in visited_packages]
            pkg_infos = self.read(requested) if requested else {}
            next_level = []
            for package, path in frontier:
                if package in visited_packages:
                    continue
                visited_packages.add(package)
                state = pkg_infos[package]
                result.packages.append({"sscc": package, "depth": depth,
                                        "path": list(path), "status": state.status,
                                        "status_ru": state.status_ru,
                                        "owner_inn": state.owner_inn,
                                        "owner_name": state.owner_name,
                                        "children_count": len(state.children) if state.children is not None else None})
                if state.children is None:
                    result.warnings.append("Не подтверждён состав транспортной упаковки на уровне " + str(depth))
                    continue
                if state.status == "DISAGGREGATION":
                    result.warnings.append("Агрегат расформирован: состав может быть историческим")
                for child in state.children:
                    if len(seen_children) >= max_items:
                        raise GisMtError("Достигнут лимит элементов при раскрытии упаковки.")
                    if child in path:
                        result.warnings.append("Циклическая вложенность транспортных упаковок обнаружена")
                        continue
                    previous = seen_children.get(child)
                    if previous is not None:
                        if previous != package:
                            result.warnings.append("Код встречается у нескольких транспортных упаковок")
                        else:
                            result.warnings.append("Повтор одного кода внутри упаковки")
                        continue
                    seen_children[child] = package
                    if child.startswith("00"):
                        if depth == max_depth:
                            result.warnings.append("Превышена глубина вложенности: не все КМ извлечены")
                        else:
                            next_level.append((child, path + (child,)))
                    else:
                        leaf_paths.setdefault(child, path)
            frontier = next_level
        if leaf_paths:
            leaves = list(leaf_paths)
            for start in range(0, len(leaves), self.batch_size):
                codes = leaves[start:start + self.batch_size]
                for code, state in self.read(codes).items():
                    declared_parent = seen_children[code]
                    if state.parent and state.parent != declared_parent:
                        result.warnings.append("Parent из ответа КМ не совпал с составом упаковки")
                    self._mark(result, code, state, declared_parent, list(leaf_paths[code]))
        return self._finish(result)

    @staticmethod
    def _mark(result, code, state, parent, path):
        result.marks.append(dict(km=code, gtin=code[2:16], product=state.product, group=state.group, pack=state.pack, status=state.status,
            status_ru=state.status_ru, owner_inn=state.owner_inn, owner_name=state.owner_name,
            parent_sscc=parent, path=path, verified=state.status not in (None, "NOT_FOUND"),
            note=state.note))

    def _finish(self, result):
        for mark in result.marks:
            owner = str(mark['owner_inn'] or '')
            mark['owner_verified'] = bool(re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', owner))
            mark['matches_inn'] = ('Да' if owner == self.auth.inn else 'Нет') if mark['owner_verified'] else 'Неизвестно'
        for label, count in (
            ('Статус не подтверждён', sum(not m['verified'] for m in result.marks)),
            ('ИНН не подтверждён', sum(not m['owner_verified'] for m in result.marks)),
            ('Другой владелец', sum(m['matches_inn'] == 'Нет' for m in result.marks)),
        ):
            if count:
                result.warnings.append(f'{label}, КМ: {count}')
        return result
