"""Оновлення FoilCast (фаза 8): джерела `folder` і `github`, підписаний маніфест Ed25519, перевірка пакета.

Налаштування (`settings.json` → `update`), адрес у коді немає:
    "update": {"mode": "off" | "folder" | "github", "folder_path": "\\\\<server>\\<share>\\FoilCast", "github_repo": "owner/name"}

Реліз = три файли (однакові для GitHub Release і для папки; папка може бути дзеркалом релізу GitHub):
    latest.json          маніфест: {"format": 1, "app": "FoilCast", "version", "summary", "package", "sha256", "size"}
                         + необов'язкові (0.1.0): "signed_at", "expires_at" (UTC, РРРР-ММ-ДДTГГ:ХХ:ССZ), "min_supported_version"
    latest.json.sig      підпис:   {"format": 1, "key_id", "signature"} — Ed25519 над точними байтами latest.json
    FoilCast-<v>.zip     пакет (у папці також підтримується старий шлях releases/<v>/FoilCast.zip)

Довірені відкриті ключі — foilcast/update_keys.json (кілька ключів = ротація). Без ключа або з неправильним підписом оновлення
не пропонується. Встановлення — лише після показу номера версії й згоди користувача (GUI), файли міняє окремий FoilCastUpdater.exe."""
import base64
import hashlib
import json
import os
import re
import tempfile
import time
from pathlib import PurePosixPath

from foilcast.i18n import _L

MODES = ("off", "folder", "github")
MANIFEST = "latest.json"
SIGNATURE = "latest.json.sig"
APP = "FoilCast"
MAX_MANIFEST_BYTES = 64 * 1024
MAX_PACKAGE_BYTES = 1024 * 1024 * 1024
GITHUB_API = "https://api.github.com"          # публічний API GitHub (не адреса проєкту: репозиторій — у налаштуваннях)
GITHUB_WEB = "https://github.com"
# Кінцеві хости після переадресації GitHub для завантаження активів (цілісність додатково — SHA-256 з підписаного маніфесту)
_GITHUB_HOSTS = ("github.com", "api.github.com")
_GITHUB_HOST_SUFFIX = ".githubusercontent.com"
KEYS_FILE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "update_keys.json")
_VERSION_RE = re.compile(r"^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")
_SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")
_REPO_RE = re.compile(r"^[A-Za-z0-9](?:[A-Za-z0-9-]{0,38})/[A-Za-z0-9._-]{1,100}$")
_PKG_RE = re.compile(r"^[A-Za-z0-9._-]{1,120}\.zip$")
DEFAULT_MANIFEST_PATH = ""                     # сумісність: старий виклик get_available_update(version) без джерела -> None


class UpdateError(Exception):
    """Оновлення неможливо безпечно перевірити або завантажити (текст — для користувача)."""


# ------------------------------------------------------------------------------------------------ версії, ключі, підпис
def version_key(version):
    match = _VERSION_RE.fullmatch(str(version))
    if not match:
        raise UpdateError(_L("Некоректний номер версії: {version!r}", version=version))
    return tuple(int(part) for part in match.groups())


def key_id(public_raw):
    return hashlib.sha256(public_raw).hexdigest()[:16]


LOCAL_KEYS_NAME = "update_keys.local.json"


def local_keys_file():
    """0.1.0: додаткові довірені ключі адміністратора установки — <папка програми>/update_keys.local.json.
    Перевірку підпису не вимикає: лише додає відкриті ключі (напр. ключ власної папки оновлень)."""
    import sys
    if getattr(sys, "frozen", False):
        root = os.path.dirname(os.path.abspath(sys.executable))
    else:
        root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(root, LOCAL_KEYS_NAME)


def load_trusted_keys(path=None):
    """-> {key_id: bytes(32)}. Без path: вбудований foilcast/update_keys.json + update_keys.local.json поруч із програмою.
    Немає файлів / ключів -> {}."""
    if path is None:
        out = _load_keys_file(KEYS_FILE)
        out.update(_load_keys_file(local_keys_file()))
        return out
    return _load_keys_file(path)


def _load_keys_file(path):
    try:
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    except FileNotFoundError:
        return {}
    except (OSError, ValueError) as exc:
        raise UpdateError(_L("Файл довірених ключів оновлень пошкоджений: {exc}", exc=exc)) from exc
    out = {}
    for k in (data.get("keys") or []) if isinstance(data, dict) else []:
        try:
            raw = base64.b64decode(k["public_key"], validate=True)
        except (KeyError, TypeError, ValueError):
            continue
        if len(raw) == 32:
            out[key_id(raw)] = raw
    return out


def verify_signature(manifest_bytes, sig_bytes, keys):
    """Перевіряє Ed25519-підпис маніфесту. -> key_id. Будь-яка невідповідність -> UpdateError."""
    if not keys:
        raise UpdateError(_L("У програмі немає довірених ключів оновлень (foilcast/update_keys.json): оновлення не перевіряються й "
                             "не встановлюються. Ключ додає видавець програми (tools/gen_keys.py)."))
    try:
        sig = json.loads(sig_bytes.decode("utf-8-sig"))
        kid = sig["key_id"]
        signature = base64.b64decode(sig["signature"], validate=True)
    except (ValueError, KeyError, TypeError, UnicodeDecodeError, AttributeError) as exc:
        raise UpdateError(_L("Файл підпису оновлення пошкоджений")) from exc
    if kid not in keys:
        raise UpdateError(_L("Оновлення підписане невідомим ключем ({kid}): установлення заборонено", kid=str(kid)[:32]))
    from cryptography.exceptions import InvalidSignature
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    try:
        Ed25519PublicKey.from_public_bytes(keys[kid]).verify(signature, manifest_bytes)
    except (InvalidSignature, ValueError) as exc:
        raise UpdateError(_L("Підпис оновлення недійсний: маніфест змінено або підроблено. Оновлення скасовано.")) from exc
    return kid


def parse_manifest(manifest_bytes):
    """Маніфест (байти) -> dict. Перевіряє обов'язкові поля."""
    if len(manifest_bytes) > MAX_MANIFEST_BYTES:
        raise UpdateError(_L("Маніфест оновлень завеликий"))
    try:
        m = json.loads(manifest_bytes.decode("utf-8-sig"))
    except (ValueError, UnicodeDecodeError) as exc:
        raise UpdateError(_L("Маніфест оновлень пошкоджений (не JSON)")) from exc
    if not isinstance(m, dict):
        raise UpdateError(_L("Маніфест оновлень має бути JSON-об'єктом"))
    if m.get("app", APP) != APP:
        raise UpdateError(_L("Маніфест належить іншій програмі: {p1}", p1=str(m.get("app"))[:40]))
    version_key(m.get("version"))
    checksum = m.get("sha256")
    if not isinstance(checksum, str) or not _SHA256_RE.fullmatch(checksum):
        raise UpdateError(_L("У маніфесті вказано некоректну SHA-256 контрольну суму"))
    summary = m.get("summary", "")
    if not isinstance(summary, str) or len(summary) > 500:
        raise UpdateError(_L("У маніфесті вказано некоректний короткий опис оновлення"))
    size = m.get("size")
    if size is not None and (not isinstance(size, int) or isinstance(size, bool) or not 0 < size <= MAX_PACKAGE_BYTES):
        raise UpdateError(_L("У маніфесті вказано некоректний розмір пакета"))
    package = m.get("package")
    if not isinstance(package, str) or not package:
        raise UpdateError(_L("Некоректний шлях до пакета оновлення"))
    out = {"version": m["version"], "sha256": checksum.lower(), "summary": summary.strip(), "size": size, "package": package}
    # 0.1.0 (план 2.4): дата підпису, строк дії, мінімальна версія, з якої дозволено автооновлення — необов'язкові
    for key in ("signed_at", "expires_at"):
        if m.get(key) is not None:
            out[key] = parse_utc(m[key], key)
    if out.get("signed_at") and out.get("expires_at") and out["expires_at"] <= out["signed_at"]:
        raise UpdateError(_L("У маніфесті строк дії (expires_at) не пізніший за дату підпису (signed_at)"))
    if m.get("min_supported_version") is not None:
        try:
            version_key(m["min_supported_version"])
        except UpdateError as exc:
            raise UpdateError(_L("У маніфесті некоректна min_supported_version")) from exc
        out["min_supported_version"] = m["min_supported_version"]
    return out


UTC_FMT = "%Y-%m-%dT%H:%M:%SZ"
CLOCK_SKEW_SEC = 24 * 3600              # допуск годинника ПК для signed_at «у майбутньому»


def parse_utc(value, key="signed_at"):
    """Рядок UTC РРРР-ММ-ДДTГГ:ХХ:ССZ -> секунди епохи (int)."""
    import calendar
    try:
        return calendar.timegm(time.strptime(value, UTC_FMT))
    except (TypeError, ValueError) as exc:
        raise UpdateError(_L("У маніфесті поле {key} має бути датою UTC у форматі РРРР-ММ-ДДTГГ:ХХ:ССZ", key=key)) from exc


def fmt_utc(sec):
    return time.strftime(UTC_FMT, time.gmtime(sec))


# ------------------------------------------------------------------------------------------------ джерела
class Source:
    """Інтерфейс джерела: маніфест + підпис (байти) і завантаження пакета у файл."""
    name = "base"

    def read_release(self):
        """-> (manifest_bytes, signature_bytes)."""
        raise NotImplementedError

    def fetch_package(self, package, target, expected_size=None, progress=None):
        """Записує пакет у файл target; повертає SHA-256 (hex) і кількість байтів."""
        raise NotImplementedError

    def describe(self):
        return self.name


def _copy_stream(source, target, expected_size=None, progress=None, limit=MAX_PACKAGE_BYTES):
    digest = hashlib.sha256()
    n = 0
    while True:
        block = source.read(1024 * 1024)
        if not block:
            break
        n += len(block)
        if n > limit:
            raise UpdateError(_L("Пакет оновлення завеликий"))
        digest.update(block)
        target.write(block)
        if progress:
            progress(n, expected_size)
    if expected_size is not None and n != expected_size:
        raise UpdateError(_L("Завантаження обірвалось: отримано {n} з {total} байтів. Спробуйте ще раз.", n=n, total=expected_size))
    return digest.hexdigest(), n


class FolderSource(Source):
    """Локальна або мережева папка (\\\\<server>\\<share>\\…): дзеркало релізу без доступу до інтернету."""
    name = "folder"

    def __init__(self, folder):
        if not folder:
            raise UpdateError(_L("Режим оновлень «folder»: не вказано update.folder_path у налаштуваннях"))
        self.folder = os.path.abspath(folder)

    def describe(self):
        return self.folder

    def _read(self, name, limit):
        p = os.path.join(self.folder, name)
        try:
            with open(p, "rb") as fh:
                data = fh.read(limit + 1)
        except FileNotFoundError as exc:
            raise UpdateError(_L("У папці оновлень немає файла {name} ({folder})", name=name, folder=self.folder)) from exc
        except OSError as exc:
            raise UpdateError(_L("Папка оновлень недоступна ({folder}): {exc}", folder=self.folder, exc=exc)) from exc
        if len(data) > limit:
            raise UpdateError(_L("Файл {name} у папці оновлень завеликий", name=name))
        return data

    def read_release(self):
        return self._read(MANIFEST, MAX_MANIFEST_BYTES), self._read(SIGNATURE, 4096)

    def package_path(self, package):
        if "\\" in package:
            raise UpdateError(_L("Некоректний шлях до пакета оновлення"))
        rel = PurePosixPath(package)
        if rel.is_absolute() or any(part in ("", ".", "..") for part in rel.parts) or ":" in package:
            raise UpdateError(_L("Шлях до пакета має бути відносним і залишатися в папці оновлень"))
        path = os.path.abspath(os.path.join(self.folder, *rel.parts))
        try:
            common = os.path.commonpath((self.folder, path))
        except ValueError as exc:
            raise UpdateError(_L("Шлях до пакета виходить за межі папки оновлень")) from exc
        if os.path.normcase(common) != os.path.normcase(self.folder):
            raise UpdateError(_L("Шлях до пакета виходить за межі папки оновлень"))
        return path

    def fetch_package(self, package, target, expected_size=None, progress=None):
        path = self.package_path(package)
        try:
            with open(path, "rb") as src, open(target, "wb") as dst:
                return _copy_stream(src, dst, expected_size, progress)
        except UpdateError:
            raise
        except OSError as exc:
            raise UpdateError(_L("Не вдалося скопіювати пакет оновлення: {exc}", exc=exc)) from exc


def _github_url_ok(url):
    import urllib.parse
    parts = urllib.parse.urlsplit(str(url))
    host = (parts.hostname or "").lower()
    return parts.scheme == "https" and (host in _GITHUB_HOSTS or host.endswith(_GITHUB_HOST_SUFFIX))


class GithubSource(Source):
    """Останній реліз репозиторію GitHub (без токена, HTTPS). Активи мають належати саме цьому репозиторію."""
    name = "github"

    def __init__(self, repo, urlopen=None, timeout=20):
        if not repo or not _REPO_RE.fullmatch(str(repo)):
            raise UpdateError(_L("Режим оновлень «github»: update.github_repo має бути у вигляді «власник/репозиторій»"))
        self.repo = repo
        self.timeout = timeout
        if urlopen is None:
            import urllib.request
            urlopen = urllib.request.urlopen
        self._urlopen = urlopen
        self._assets = None

    def describe(self):
        return f"github:{self.repo}"

    def _open(self, url, accept):
        import urllib.error
        import urllib.parse
        import urllib.request
        if not url.startswith("https://"):
            raise UpdateError(_L("Дозволено лише HTTPS"))
        req = urllib.request.Request(url, headers={"Accept": accept, "User-Agent": f"{APP}-updater",
                                                   "X-GitHub-Api-Version": "2022-11-28"})
        try:
            resp = self._urlopen(req, timeout=self.timeout)
        except urllib.error.HTTPError as exc:
            hdr = exc.headers or {}
            if exc.code in (403, 429) and (str(hdr.get("X-RateLimit-Remaining", "")) == "0" or exc.code == 429):
                reset = hdr.get("X-RateLimit-Reset")
                when = ""
                try:
                    when = time.strftime("%H:%M", time.localtime(int(reset)))
                except (TypeError, ValueError):
                    pass
                raise UpdateError(_L("GitHub тимчасово обмежив кількість запитів без входу. Спробуйте пізніше{p1}.",
                                     p1=(_L(" (після {when})", when=when) if when else ""))) from exc
            if exc.code == 404:
                raise UpdateError(_L("На GitHub немає опублікованого релізу для {repo}", repo=self.repo)) from exc
            raise UpdateError(_L("GitHub повернув помилку HTTP {code}", code=exc.code)) from exc
        except urllib.error.URLError as exc:
            raise UpdateError(_L("Немає з'єднання з GitHub: {exc}", exc=getattr(exc, "reason", exc))) from exc
        except OSError as exc:
            raise UpdateError(_L("Немає з'єднання з GitHub: {exc}", exc=exc)) from exc
        final = getattr(resp, "geturl", lambda: url)() or url
        if not _github_url_ok(final):
            try:
                resp.close()
            except Exception:
                pass
            raise UpdateError(_L("GitHub переадресував завантаження на сторонній сервер ({host}): оновлення скасовано",
                                 host=urllib.parse.urlsplit(final).hostname or "?"))
        return resp

    def _release_assets(self):
        if self._assets is None:
            with self._open(f"{GITHUB_API}/repos/{self.repo}/releases/latest", "application/vnd.github+json") as r:
                try:
                    rel = json.loads(r.read(2 * 1024 * 1024).decode("utf-8"))
                except (ValueError, UnicodeDecodeError) as exc:
                    raise UpdateError(_L("GitHub повернув некоректну відповідь")) from exc
            if not isinstance(rel, dict) or rel.get("draft") or rel.get("prerelease"):
                raise UpdateError(_L("Останній реліз GitHub — чернетка або попередній випуск: не пропонується"))
            prefix = f"{GITHUB_WEB}/{self.repo}/releases/download/".lower()
            assets = {}
            for a in rel.get("assets") or []:
                url = str(a.get("browser_download_url") or "")
                if not url.lower().startswith(prefix):
                    raise UpdateError(_L("Актив «{name}» релізу не належить репозиторію {repo}: оновлення скасовано",
                                         name=str(a.get("name"))[:60], repo=self.repo))
                assets[a.get("name")] = {"url": url, "size": a.get("size")}
            self._assets = assets
        return self._assets

    def _download_small(self, name, limit):
        a = self._release_assets().get(name)
        if not a:
            raise UpdateError(_L("У релізі GitHub немає файла {name}", name=name))
        with self._open(a["url"], "application/octet-stream") as r:
            data = r.read(limit + 1)
        if len(data) > limit:
            raise UpdateError(_L("Файл {name} у релізі завеликий", name=name))
        return data

    def read_release(self):
        return self._download_small(MANIFEST, MAX_MANIFEST_BYTES), self._download_small(SIGNATURE, 4096)

    def fetch_package(self, package, target, expected_size=None, progress=None):
        if not _PKG_RE.fullmatch(package):
            raise UpdateError(_L("Некоректна назва пакета в маніфесті: {p1}", p1=package[:80]))
        a = self._release_assets().get(package)
        if not a:
            raise UpdateError(_L("У релізі GitHub немає файла {name}", name=package))
        if expected_size is not None and a.get("size") not in (None, expected_size):
            raise UpdateError(_L("Розмір пакета в релізі GitHub не збігається з підписаним маніфестом"))
        try:
            with self._open(a["url"], "application/octet-stream") as r, open(target, "wb") as dst:
                return _copy_stream(r, dst, expected_size, progress)
        except UpdateError:
            raise
        except OSError as exc:
            raise UpdateError(_L("Завантаження обірвалось: {exc}. Спробуйте ще раз.", exc=exc)) from exc


def source_from_settings(settings, urlopen=None):
    """`settings["update"]` -> джерело або None (оновлення вимкнено). Некоректне налаштування -> UpdateError."""
    u = (settings or {}).get("update") or {}
    mode = str(u.get("mode") or "off").strip().lower()
    if mode not in MODES:
        raise UpdateError(_L("Невідомий режим оновлень «{mode}» (дозволено: off, folder, github)", mode=mode))
    if mode == "off":
        return None
    if mode == "folder":
        return FolderSource(u.get("folder_path"))
    return GithubSource(u.get("github_repo"), urlopen=urlopen)


# ------------------------------------------------------------------------------------------------ перевірка і завантаження
def check(current_version, source, keys=None, now=None):
    """-> {"update": dict|None, "message": текст}. Підпис і маніфест перевіряються до порівняння версій. now — секунди епохи
    (для тестів); строк дії і дата підпису порівнюються з годинником ПК."""
    if source is None:
        return {"update": None, "message": _L("Оновлення вимкнено (update.mode = off)")}
    keys = load_trusted_keys() if keys is None else keys
    mb, sb = source.read_release()
    kid = verify_signature(mb, sb, keys)
    m = parse_manifest(mb)
    if isinstance(source, FolderSource):
        source.package_path(m["package"])             # перевірка шляху ще до пропозиції
    elif not _PKG_RE.fullmatch(m["package"]):
        raise UpdateError(_L("Некоректна назва пакета в маніфесті: {p1}", p1=m["package"][:80]))
    now = time.time() if now is None else now
    if m.get("expires_at") is not None and now > m["expires_at"]:
        raise UpdateError(_L("Маніфест оновлень прострочений (дійсний до {p1} UTC). Видавець має опублікувати новий підписаний "
                             "маніфест; якщо дата на ПК неправильна — виправте її.", p1=fmt_utc(m["expires_at"])))
    if m.get("signed_at") is not None and m["signed_at"] > now + CLOCK_SKEW_SEC:
        raise UpdateError(_L("Дата підпису маніфесту ({p1} UTC) у майбутньому — перевірте дату на ПК", p1=fmt_utc(m["signed_at"])))
    cur, new = version_key(current_version), version_key(m["version"])
    if new > cur and m.get("min_supported_version") and cur < version_key(m["min_supported_version"]):
        return {"update": None, "manual_required": True,
                "message": _L("Доступна версія {new}, але автоматичне оновлення з {current} не підтримується (мінімум {p1}). "
                              "Завантажте й установіть {new} вручну.", new=m["version"], current=current_version,
                              p1=m["min_supported_version"])}
    if new <= cur:
        return {"update": None, "message": _L("Установлено актуальну версію {current} (опублікована — {published})",
                                               current=current_version, published=m["version"])}
    m.update({"key_id": kid, "source": source})
    return {"update": m, "message": _L("Доступна версія {new} (поточна {current})", new=m["version"], current=current_version)}


def download(update, staging_dir=None, progress=None):
    """Завантажує пакет у тимчасову папку, перевіряє розмір і SHA-256 з підписаного маніфесту. -> шлях до ZIP."""
    staging_dir = staging_dir or os.path.join(os.environ.get("LOCALAPPDATA", tempfile.gettempdir()), APP, "updates")
    os.makedirs(staging_dir, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix="foilcast-update-", suffix=".part", dir=staging_dir)
    os.close(fd)
    target = os.path.join(staging_dir, f"{APP}-{update['version']}.zip")
    try:
        digest, _n = update["source"].fetch_package(update["package"], tmp, update.get("size"), progress)
        if digest != update["sha256"]:
            raise UpdateError(_L("Контрольна сума пакета не збігається з підписаним маніфестом. Оновлення скасовано."))
        os.replace(tmp, target)
        return target
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def install_dir_writable(path):
    """Чи можна писати в папку програми (Program Files без прав адміністратора — ні). -> (bool, повідомлення)."""
    try:
        fd, p = tempfile.mkstemp(prefix=".foilcast-write-test-", dir=path)
        os.close(fd)
        os.remove(p)
        return True, ""
    except OSError:
        return False, _L("Немає права запису в папку програми ({path}). Якщо програму встановлено в «Program Files», запустіть "
                         "FoilCast від імені адміністратора для встановлення оновлення або перенесіть portable-папку в каталог "
                         "користувача.", path=path)


# ------------------------------------------------------------------------------------------------ сумісність зі старим API
def get_available_update(current_version, manifest_path=DEFAULT_MANIFEST_PATH, keys=None):
    """Старий виклик (папка = каталог маніфесту). Без шляху -> None. Повертає update або None."""
    if not manifest_path:
        return None
    return check(current_version, FolderSource(os.path.dirname(os.path.abspath(manifest_path))), keys)["update"]


def download_update(update, staging_dir=None):
    return download(update, staging_dir)
