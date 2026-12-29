"""Фаза 8: підписані оновлення (Ed25519), джерела folder/github, публікація, безпека встановлення.

Усі дані синтетичні; мережа не використовується (GitHub імітується підміною urlopen)."""
import base64
import io
import json
import os
import re
import sys
import tempfile
import unittest
import urllib.error
import zipfile
from unittest.mock import patch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

from cryptography.hazmat.primitives import serialization  # noqa: E402
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey  # noqa: E402

from foilcast.engine import VERSION  # noqa: E402
from foilcast.engine import updates as U  # noqa: E402
from foilcast.engine.history import HISTORY, release_summary  # noqa: E402
from foilcast.updater import _install, _validated_members, apply_update  # noqa: E402
from tools import gen_keys, publish_release, sign_release  # noqa: E402

PKG = f"FoilCast-1.12.8.zip"


def _raw(pub):
    return pub.public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)


class _Resp(io.BytesIO):
    def __init__(self, data, url, fail_after=None):
        super().__init__(data)
        self._url, self._fail_after, self._got = url, fail_after, 0

    def geturl(self):
        return self._url

    def read(self, n=-1):
        if self._fail_after is not None and self._got >= self._fail_after:
            raise ConnectionResetError("connection reset")
        chunk = super().read(n if self._fail_after is None or n < 0 else min(n, self._fail_after - self._got))
        self._got += len(chunk)
        return chunk


class FakeGithub:
    """Імітація api.github.com + завантаження активів (без мережі)."""

    def __init__(self, repo, files, owner_repo_in_urls=None, redirect_host=None, fail_package_after=None,
                 latest_status=None, release_extra=None):
        self.repo, self.files = repo, files
        self.url_repo = owner_repo_in_urls or repo
        self.redirect_host, self.fail_after = redirect_host, fail_package_after
        self.latest_status, self.extra = latest_status, release_extra or {}
        self.calls = []
        self.headers = []

    def __call__(self, req, timeout=None):
        url = req.full_url
        self.calls.append(url)
        self.headers.append({key.lower(): value for key, value in req.header_items()})
        if url.endswith("/releases/latest"):
            if self.latest_status:
                code, hdrs = self.latest_status
                raise urllib.error.HTTPError(url, code, "err", hdrs, None)
            rel = {"tag_name": "v1.12.8", "draft": False, "prerelease": False,
                   "assets": [{"name": n, "size": len(b),
                               "browser_download_url": f"https://github.com/{self.url_repo}/releases/download/v1.12.8/{n}"}
                              for n, b in self.files.items()]}
            rel.update(self.extra)
            return _Resp(json.dumps(rel).encode(), url)
        name = url.rsplit("/", 1)[-1]
        final = f"https://{self.redirect_host or 'objects.githubusercontent.com'}/x/{name}"
        fail = self.fail_after if name.endswith(".zip") else None
        return _Resp(self.files[name], final, fail)


def publish_release_excluded(rel):
    sys.path.insert(0, os.path.join(ROOT, "tools"))
    import make_source_zip
    return make_source_zip.excluded(rel)


class SignedUpdateTests(unittest.TestCase):
    def setUp(self):
        import warnings
        warnings.simplefilter("ignore", ResourceWarning)              # короткі open(...).read() у перевірках
        self.temp = tempfile.TemporaryDirectory(prefix="foilcast_update_test_")
        self.root = self.temp.name
        self.keys_dir = os.path.join(self.root, "keys")
        self.keys_file = os.path.join(self.root, "update_keys.json")
        self.kid, self.key_path = gen_keys.generate(self.keys_dir, keys_file=self.keys_file)
        self.trusted = U.load_trusted_keys(self.keys_file)
        self.package_dir = os.path.join(self.root, "build")
        os.makedirs(os.path.join(self.package_dir, "_internal"))
        for name, data in (("FoilCast.exe", b"gui-exe"), ("FoilCast_DEBUG.exe", b"debug-exe"),
                           ("FoilCastUpdater.exe", b"updater-exe"), (os.path.join("_internal", "runtime.bin"), b"runtime")):
            with open(os.path.join(self.package_dir, name), "wb") as fh:
                fh.write(data)
        self.out = os.path.join(self.root, "release")
        self.share = os.path.join(self.root, "share")

    def tearDown(self):
        self.temp.cleanup()

    def publish(self, version="1.12.8", folder=True, key=None, keys=None):
        return publish_release.publish(key or self.key_path, self.package_dir, self.out,
                                       self.share if folder else None, version,
                                       keys=self.trusted if keys is None else keys, summary=f"test release {version}")

    def check(self, current="1.12.7", source=None):
        return U.check(current, source or U.FolderSource(self.share), self.trusted)

    def files_of(self, rel_dir):
        return {n: open(os.path.join(rel_dir, n), "rb").read() for n in os.listdir(rel_dir)}

    # ------------------------------------------------------------------ версія, налаштування, відсутність адрес
    def test_current_version_matches_latest_history_entry(self):
        self.assertEqual(VERSION, HISTORY[0][0])
        self.assertTrue(release_summary(VERSION))

    def test_existing_signing_key_check_does_not_modify_keyring(self):
        before = open(self.keys_file, "rb").read()
        self.assertEqual(gen_keys.verify_existing(self.key_path, keys_file=self.keys_file), self.kid)
        self.assertEqual(open(self.keys_file, "rb").read(), before)
        other_file = os.path.join(self.root, "other_keys.json")
        _other_id, other_key = gen_keys.generate(os.path.join(self.root, "other"), keys_file=other_file)
        with self.assertRaises(ValueError):
            gen_keys.verify_existing(other_key, keys_file=self.keys_file)
        self.assertEqual(open(self.keys_file, "rb").read(), before)

    def test_default_update_source_uses_public_github(self):
        from foilcast.engine.settings import DEFAULTS
        self.assertEqual(DEFAULTS["update"], {
            "mode": "github",
            "folder_path": "",
            "github_repo": "slove4ick-git/FoilCast",
            "auto_check": True,
        })
        source = U.source_from_settings(DEFAULTS, urlopen=lambda *_a, **_kw: self.fail("unexpected network request"))
        self.assertIsInstance(source, U.GithubSource)
        self.assertEqual(source.repo, "slove4ick-git/FoilCast")
        self.assertIsNone(U.source_from_settings({}))
        self.assertIsNone(U.check("0.0.1", None)["update"])
        for rel in ("foilcast/engine/updates.py", "foilcast/updater.py", "foilcast/gui/main_window.py"):
            text = open(os.path.join(ROOT, rel), encoding="utf-8").read()
            urls = set(re.findall(r"https?://[^\s\"'{}]+", text))
            self.assertTrue(urls <= {"https://api.github.com", "https://github.com"}, (rel, urls))
        keys_path = os.path.join(ROOT, "foilcast", "update_keys.json")
        registry = json.load(open(keys_path, encoding="utf-8"))
        self.assertIsInstance(registry, dict)
        entries = registry.get("keys")
        self.assertIsInstance(entries, list)
        self.assertTrue(entries)
        trusted = U.load_trusted_keys(keys_path)
        self.assertEqual(len(trusted), len(entries))
        for entry in entries:
            self.assertIsInstance(entry, dict)
            self.assertRegex(entry.get("id", ""), r"^[0-9a-f]{16}$")
            raw = base64.b64decode(entry["public_key"], validate=True)
            self.assertEqual(len(raw), 32)
            self.assertEqual(entry["id"], U.key_id(raw))
            self.assertEqual(trusted[entry["id"]], raw)

    def test_clean_settings_use_default_github_channel(self):
        from foilcast.engine import settings as S

        eff, _warnings, _path = S.load_effective(os.path.join(self.root, "not-created-settings.json"))
        self.assertEqual(eff["update"]["mode"], "github")
        self.assertEqual(eff["update"]["github_repo"], "slove4ick-git/FoilCast")
        self.assertTrue(eff["update"]["auto_check"])
        fake = FakeGithub("slove4ick-git/FoilCast", {}, latest_status=(404, {}))
        source = U.source_from_settings(eff, urlopen=fake)
        self.assertIsInstance(source, U.GithubSource)
        self.assertEqual(source.repo, "slove4ick-git/FoilCast")
        with self.assertRaisesRegex(U.UpdateError, "немає опублікованого релізу"):
            U.check(VERSION, source, self.trusted)
        self.assertEqual(fake.calls, ["https://api.github.com/repos/slove4ick-git/FoilCast/releases/latest"])
        self.assertNotIn("authorization", fake.headers[0])

    def test_explicit_off_uses_no_network_requests(self):
        from foilcast.engine import settings as S

        path = os.path.join(self.root, "settings.json")
        with open(path, "w", encoding="utf-8") as fh:
            json.dump({"update": {"mode": "off"}}, fh)
        eff, _warnings, _path = S.load_effective(path)
        fake = FakeGithub("slove4ick-git/FoilCast", {}, latest_status=(404, {}))
        self.assertIsNone(U.source_from_settings(eff, urlopen=fake))
        self.assertEqual(fake.calls, [])

    def test_mode_switching(self):
        self.assertIsNone(U.source_from_settings({"update": {"mode": "off", "folder_path": self.share}}))
        self.assertIsInstance(U.source_from_settings({"update": {"mode": "folder", "folder_path": self.share}}),
                              U.FolderSource)
        self.assertIsInstance(U.source_from_settings({"update": {"mode": "github", "github_repo": "acme/foilcast"}}),
                              U.GithubSource)
        for bad, text in (({"mode": "ftp"}, "Невідомий режим"), ({"mode": "folder"}, "folder_path"),
                          ({"mode": "github", "github_repo": "https://evil/x"}, "власник/репозиторій")):
            with self.assertRaisesRegex(U.UpdateError, text):
                U.source_from_settings({"update": bad})
        from foilcast.engine import settings as S
        path = os.path.join(self.root, "settings.json")
        S.save_user({("update", "mode"): "github", ("update", "github_repo"): " acme/foilcast ",
                     ("update", "folder_path"): ""}, path)
        self.assertEqual(json.load(open(path, encoding="utf-8"))["update"],
                         {"mode": "github", "github_repo": "acme/foilcast", "folder_path": ""})
        with self.assertRaisesRegex(ValueError, "folder_path"):
            S.save_user({("update", "mode"): "folder", ("update", "folder_path"): "", ("update", "github_repo"): ""}, path)
        S.save_user({("update", "mode"): "folder", ("update", "folder_path"): self.share,
                     ("update", "github_repo"): ""}, path)
        self.publish()
        src = U.source_from_settings(json.load(open(path, encoding="utf-8")))
        self.assertEqual(U.check("1.12.7", src, self.trusted)["update"]["version"], "1.12.8")

    # ------------------------------------------------------------------ позитивний сценарій
    def test_publish_folder_check_download_install_with_backup(self):
        rel = self.publish()
        self.assertEqual(sorted(os.listdir(rel)), sorted(["latest.json", "latest.json.sig", PKG]))
        self.assertEqual(self.files_of(rel), {n: open(os.path.join(self.share, n), "rb").read() for n in os.listdir(rel)})
        res = self.check()
        upd = res["update"]
        self.assertEqual((upd["version"], upd["key_id"], upd["summary"]), ("1.12.8", self.kid, "test release 1.12.8"))
        self.assertIn("1.12.8", res["message"])
        staged = U.download(upd, os.path.join(self.root, "staged"))
        install = os.path.join(self.root, "installed")
        os.makedirs(os.path.join(install, "_internal"))
        for name in ("FoilCast.exe", "FoilCast_DEBUG.exe", "FoilCastUpdater.exe"):
            with open(os.path.join(install, name), "wb") as fh:
                fh.write(b"old-" + name.encode())
        with open(os.path.join(install, "_internal", "runtime.bin"), "wb") as fh:
            fh.write(b"old-runtime")
        with open(os.path.join(install, "settings.json"), "w", encoding="utf-8") as fh:
            fh.write('{"keep": true}')
        with patch("foilcast.updater.wait_for_process"), patch("foilcast.updater.subprocess.Popen") as launch:
            apply_update(1234, install, staged, upd["sha256"], os.path.join(install, "FoilCast.exe"))
        self.assertEqual(open(os.path.join(install, "_internal", "runtime.bin"), "rb").read(), b"runtime")
        self.assertEqual(open(os.path.join(install, "FoilCast.exe"), "rb").read(), b"gui-exe")
        self.assertEqual(open(os.path.join(install, "settings.json"), encoding="utf-8").read(), '{"keep": true}')
        backups = [d for d in os.listdir(install) if d.startswith(".foilcast-update-backup-")]
        self.assertEqual(len(backups), 1)
        b = os.path.join(install, backups[0])
        self.assertEqual(open(os.path.join(b, "_internal", "runtime.bin"), "rb").read(), b"old-runtime")
        self.assertEqual(open(os.path.join(b, "FoilCast.exe"), "rb").read(), b"old-FoilCast.exe")
        self.assertTrue(launch.called)

    def test_package_is_reproducible(self):
        a = self.files_of(self.publish(folder=False))[PKG]
        b = self.files_of(self.publish(folder=False))[PKG]
        self.assertEqual(a, b)

    def test_key_rotation_accepts_any_trusted_key(self):
        kid2, key2 = gen_keys.generate(os.path.join(self.root, "keys2"), keys_file=self.keys_file)
        self.trusted = U.load_trusted_keys(self.keys_file)
        self.assertEqual(set(self.trusted), {self.kid, kid2})
        self.publish(key=key2)
        self.assertEqual(self.check()["update"]["key_id"], kid2)

    # ------------------------------------------------------------------ негативні сценарії
    def test_forged_package_sha_is_rejected(self):
        self.publish()
        pkg = os.path.join(self.share, PKG)
        data = bytearray(open(pkg, "rb").read())
        data[-30] ^= 0xFF
        open(pkg, "wb").write(bytes(data))
        upd = self.check()["update"]
        with self.assertRaisesRegex(U.UpdateError, "Контрольна сума пакета не збігається"):
            U.download(upd, os.path.join(self.root, "staged"))
        self.assertFalse(os.path.exists(os.path.join(self.root, "staged", "FoilCast-1.12.8.zip")))

    def test_manifest_sha_edited_without_resigning_is_rejected(self):
        self.publish()
        p = os.path.join(self.share, "latest.json")
        m = json.load(open(p, encoding="utf-8"))
        m["sha256"] = "0" * 64
        json.dump(m, open(p, "w", encoding="utf-8"), indent=2)
        with self.assertRaisesRegex(U.UpdateError, "Підпис оновлення недійсний"):
            self.check()

    def test_forged_signature_is_rejected(self):
        self.publish()
        sig_path = os.path.join(self.share, "latest.json.sig")
        manifest = open(os.path.join(self.share, "latest.json"), "rb").read()
        rogue = Ed25519PrivateKey.generate()
        # 1) підпис чужим ключем
        open(sig_path, "wb").write(sign_release.sign_bytes(manifest, rogue))
        with self.assertRaisesRegex(U.UpdateError, "невідомим ключем"):
            self.check()
        # 2) чужий підпис з ідентифікатором довіреного ключа
        fake = {"format": 1, "key_id": self.kid, "signature": base64.b64encode(rogue.sign(manifest)).decode()}
        open(sig_path, "w").write(json.dumps(fake))
        with self.assertRaisesRegex(U.UpdateError, "Підпис оновлення недійсний"):
            self.check()
        # 3) пошкоджений файл підпису і його відсутність
        open(sig_path, "w").write("not json")
        with self.assertRaisesRegex(U.UpdateError, "Файл підпису оновлення пошкоджений"):
            self.check()
        os.remove(sig_path)
        with self.assertRaisesRegex(U.UpdateError, "немає файла latest.json.sig"):
            self.check()

    def test_no_trusted_keys_rejects_everything(self):
        self.publish()
        with self.assertRaisesRegex(U.UpdateError, "немає довірених ключів"):
            U.check("1.12.7", U.FolderSource(self.share), {})
        with self.assertRaisesRegex(U.UpdateError, "немає довірених ключів"):
            self.publish(version="1.12.9", keys={})                     # публікація ключем, не вшитим у програму

    def test_broken_manifest_is_rejected_even_if_signed(self):
        os.makedirs(self.share)
        key = sign_release.load_private_key(self.key_path, repo_root=ROOT)
        cases = ((b"{not json", "не JSON"),
                 (b'{"app":"FoilCast","version":"1.12.8","sha256":"xyz","package":"a.zip"}', "SHA-256"),
                 (b'{"app":"Other","version":"1.12.8","sha256":"' + b"a" * 64 + b'","package":"a.zip"}', "іншій програмі"),
                 (b'{"app":"FoilCast","version":"1.12","sha256":"' + b"a" * 64 + b'","package":"a.zip"}', "номер версії"),
                 (b'{"app":"FoilCast","version":"1.12.8","sha256":"' + b"a" * 64 + b'","package":"../a.zip"}', "відносним"),
                 (b'{"app":"FoilCast","version":"1.12.8","sha256":"' + b"a" * 64 + b'","package":"C:/a.zip"}', "відносним"))
        for data, text in cases:
            open(os.path.join(self.share, "latest.json"), "wb").write(data)
            open(os.path.join(self.share, "latest.json.sig"), "wb").write(sign_release.sign_bytes(data, key))
            with self.assertRaisesRegex(U.UpdateError, text, msg=data):
                self.check()

    def test_older_or_same_version_is_not_offered_and_not_published(self):
        self.publish()
        for cur in ("1.12.8", "1.13.0", "2.0.0"):
            res = self.check(cur)
            self.assertIsNone(res["update"])
            self.assertIn("актуальну версію", res["message"])
        with self.assertRaisesRegex(ValueError, "новішу версію 1.12.8"):
            self.publish(version="1.12.7")

    def test_interrupted_download_is_rejected_and_cleaned(self):
        self.publish()
        upd = self.check()["update"]
        pkg = os.path.join(self.share, PKG)
        data = open(pkg, "rb").read()
        open(pkg, "wb").write(data[: len(data) // 2])                  # обірвана копія на спільному ресурсі
        staged = os.path.join(self.root, "staged")
        with self.assertRaisesRegex(U.UpdateError, "обірвалось"):
            U.download(upd, staged)
        self.assertEqual([n for n in os.listdir(staged)], [])

    def test_updater_rejects_zip_path_traversal(self):
        archive_path = os.path.join(self.root, "unsafe.zip")
        with zipfile.ZipFile(archive_path, "w") as archive:
            archive.writestr("../outside.txt", "unsafe")
            archive.writestr("FoilCast.exe", "gui")
            archive.writestr("FoilCast_DEBUG.exe", "debug")
            archive.writestr("_internal/runtime.bin", "runtime")
        with zipfile.ZipFile(archive_path) as archive:
            with self.assertRaises(ValueError):
                _validated_members(archive)

    def test_install_failure_restores_old_runtime_and_exe(self):
        install_dir = os.path.join(self.root, "installed")
        stage_dir = os.path.join(self.root, "stage")
        os.makedirs(os.path.join(install_dir, "_internal"))
        os.makedirs(stage_dir)
        for folder, contents in ((install_dir, b"old"), (stage_dir, b"new")):
            for name in ("FoilCast.exe", "FoilCast_DEBUG.exe", "FoilCastUpdater.exe"):
                with open(os.path.join(folder, name), "wb") as fh:
                    fh.write(contents)
        with open(os.path.join(install_dir, "_internal", "runtime.bin"), "wb") as fh:
            fh.write(b"old-runtime")
        with self.assertRaises(OSError):
            _install(stage_dir, install_dir)
        self.assertEqual(open(os.path.join(install_dir, "_internal", "runtime.bin"), "rb").read(), b"old-runtime")
        self.assertEqual(open(os.path.join(install_dir, "FoilCast.exe"), "rb").read(), b"old")

    def test_install_dir_not_writable_is_reported(self):
        with patch("foilcast.engine.updates.tempfile.mkstemp", side_effect=PermissionError("denied")):
            ok, msg = U.install_dir_writable(self.root)
        self.assertFalse(ok)
        self.assertIn("Program Files", msg)
        self.assertEqual(U.install_dir_writable(self.root), (True, ""))

    def test_private_key_inside_repository_is_refused(self):
        with self.assertRaisesRegex(ValueError, "поза репозиторієм"):
            gen_keys.generate(os.path.join(ROOT, "keys_tmp"), keys_file=self.keys_file)
        self.assertFalse(os.path.exists(os.path.join(ROOT, "keys_tmp")))
        with self.assertRaisesRegex(ValueError, "вихідного коду"):
            sign_release.load_private_key(self.key_path, repo_root=os.path.dirname(self.key_path))

    # ------------------------------------------------------------------ GitHub (імітація, без мережі)
    def _github(self, **kw):
        rel = self.publish(folder=False)
        fake = FakeGithub("acme/foilcast", self.files_of(rel), **kw)
        return U.GithubSource("acme/foilcast", urlopen=fake), fake

    def test_github_positive_check_and_download(self):
        src, fake = self._github()
        upd = U.check("1.12.7", src, self.trusted)["update"]
        staged = U.download(upd, os.path.join(self.root, "staged"))
        self.assertEqual(open(staged, "rb").read(), open(os.path.join(self.out, "1.12.8", PKG), "rb").read())
        self.assertTrue(fake.calls[0].startswith("https://api.github.com/repos/acme/foilcast/releases/latest"))
        self.assertTrue(all(c.startswith("https://") for c in fake.calls))

    def test_github_assets_of_other_repository_are_rejected(self):
        src, _ = self._github(owner_repo_in_urls="evil/foilcast")
        with self.assertRaisesRegex(U.UpdateError, "не належить репозиторію"):
            U.check("1.12.7", src, self.trusted)

    def test_github_redirect_to_foreign_host_is_rejected(self):
        src, _ = self._github(redirect_host="evil.example.com")
        with self.assertRaisesRegex(U.UpdateError, "сторонній сервер"):
            U.check("1.12.7", src, self.trusted)

    def test_github_rate_limit_and_missing_release(self):
        src, _ = self._github(latest_status=(403, {"X-RateLimit-Remaining": "0", "X-RateLimit-Reset": "1767225600"}))
        with self.assertRaisesRegex(U.UpdateError, "обмежив кількість запитів"):
            U.check("1.12.7", src, self.trusted)
        src, _ = self._github(latest_status=(404, {}))
        with self.assertRaisesRegex(U.UpdateError, "немає опублікованого релізу") as missing:
            U.check("1.12.7", src, self.trusted)
        self.assertNotIn("актуальну версію", str(missing.exception))

    def test_github_timeout_is_reported_as_unavailable(self):
        requests = []

        def timeout(req, timeout=None):
            requests.append((req.full_url, timeout))
            raise TimeoutError("simulated timeout")

        src = U.GithubSource("acme/foilcast", urlopen=timeout)
        with self.assertRaisesRegex(U.UpdateError, "Немає з'єднання з GitHub") as unavailable:
            U.check("1.12.7", src, self.trusted)
        self.assertNotIn("актуальну версію", str(unavailable.exception))
        self.assertEqual(requests, [("https://api.github.com/repos/acme/foilcast/releases/latest", 20)])

    def test_github_invalid_signature_blocks_update_offer(self):
        src, fake = self._github()
        manifest = json.loads(fake.files["latest.json"])
        manifest["sha256"] = "0" * 64
        fake.files["latest.json"] = json.dumps(manifest, ensure_ascii=False, indent=2).encode("utf-8")
        with self.assertRaisesRegex(U.UpdateError, "Підпис оновлення недійсний"):
            U.check("1.12.7", src, self.trusted)
        self.assertFalse(any(url.endswith(f"/{PKG}") for url in fake.calls))

    def test_github_hash_mismatch_blocks_staging(self):
        src, fake = self._github()
        damaged = bytearray(fake.files[PKG])
        damaged[-1] ^= 0xFF
        fake.files[PKG] = bytes(damaged)
        update = U.check("1.12.7", src, self.trusted)["update"]
        staged = os.path.join(self.root, "staged")
        with self.assertRaisesRegex(U.UpdateError, "Контрольна сума пакета не збігається"):
            U.download(update, staged)
        self.assertEqual(os.listdir(staged), [])

    def test_github_draft_or_prerelease_is_not_offered(self):
        src, _ = self._github(release_extra={"prerelease": True})
        with self.assertRaisesRegex(U.UpdateError, "попередній випуск"):
            U.check("1.12.7", src, self.trusted)

    def test_github_interrupted_download(self):
        src, _ = self._github(fail_package_after=100)
        upd = U.check("1.12.7", src, self.trusted)["update"]
        staged = os.path.join(self.root, "staged")
        with self.assertRaisesRegex(U.UpdateError, "обірвалось"):
            U.download(upd, staged)
        self.assertEqual(os.listdir(staged), [])


    def test_foreign_manifest_in_folder_is_not_overwritten(self):
        os.makedirs(self.share)
        foreign = json.dumps({"version": "1.33.3", "package": "Other.zip", "sha256": "0" * 64}).encode()
        open(os.path.join(self.share, "latest.json"), "wb").write(foreign)
        with self.assertRaisesRegex(FileExistsError, "іншої програми"):
            self.publish()
        self.assertEqual(open(os.path.join(self.share, "latest.json"), "rb").read(), foreign)

    # ------------------------------------------------------------------ 0.1.0: ключі адміністратора установки
    def test_local_keys_file_adds_trust_without_disabling_check(self):
        from unittest import mock
        local = os.path.join(self.root, "update_keys.local.json")
        with mock.patch.object(U, "KEYS_FILE", os.path.join(self.root, "missing.json")), \
                mock.patch.object(U, "local_keys_file", return_value=local):
            self.assertEqual(U.load_trusted_keys(), {})                   # немає жодного ключа -> усе відхиляється
            kid, _ = gen_keys.generate(os.path.join(self.root, "k2"), keys_file=local)
            self.assertIn(kid, U.load_trusted_keys())
            self.assertNotIn(kid, U.load_trusted_keys(self.keys_file))     # явний шлях — лише цей файл
        self.assertTrue(publish_release_excluded("update_keys.local.json"))

    # ------------------------------------------------------------------ 0.1.0: signed_at / expires_at / min_supported_version
    def resign(self, **fields):
        """Переписує опублікований маніфест у папці з полями fields і заново підписує довіреним ключем."""
        mp = os.path.join(self.share, "latest.json")
        m = json.load(open(mp, encoding="utf-8"))
        for k, v in fields.items():
            if v is None:
                m.pop(k, None)
            else:
                m[k] = v
        mb = (json.dumps(m, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
        key = sign_release.load_private_key(self.key_path, None, self.root + "_none")
        open(mp, "wb").write(mb)
        open(os.path.join(self.share, "latest.json.sig"), "wb").write(sign_release.sign_bytes(mb, key))

    def test_publish_writes_signed_at_and_optional_fields(self):
        self.publish()
        m = json.load(open(os.path.join(self.share, "latest.json"), encoding="utf-8"))
        self.assertRegex(m["signed_at"], r"^[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}Z$")
        self.assertNotIn("expires_at", m)
        self.assertNotIn("min_supported_version", m)
        mb = publish_release.make_manifest("1.2.0", "s", "FoilCast-1.2.0.zip", "0" * 64, 10, signed_at=0,
                                           expires_days=30, min_supported="1.0.0")
        m2 = U.parse_manifest(mb)
        self.assertEqual((m2["signed_at"], m2["expires_at"], m2["min_supported_version"]), (0, 30 * 86400, "1.0.0"))
        with self.assertRaises(ValueError):
            publish_release.make_manifest("1.2.0", "s", "p.zip", "0" * 64, 10, min_supported="1.3.0")

    def test_expired_manifest_is_rejected(self):
        self.publish()
        self.resign(signed_at="2026-01-01T00:00:00Z", expires_at="2026-02-01T00:00:00Z")
        now = U.parse_utc("2026-03-01T00:00:00Z")
        with self.assertRaisesRegex(U.UpdateError, "прострочений"):
            U.check("1.12.7", U.FolderSource(self.share), self.trusted, now=now)
        ok = U.check("1.12.7", U.FolderSource(self.share), self.trusted, now=U.parse_utc("2026-01-15T00:00:00Z"))
        self.assertIsNotNone(ok["update"])

    def test_signed_in_future_and_bad_dates_are_rejected(self):
        self.publish()
        self.resign(signed_at="2030-01-01T00:00:00Z")
        with self.assertRaisesRegex(U.UpdateError, "у майбутньому"):
            U.check("1.12.7", U.FolderSource(self.share), self.trusted, now=U.parse_utc("2026-12-27T00:00:00Z"))
        self.resign(signed_at="27.12.2026")
        with self.assertRaisesRegex(U.UpdateError, "signed_at"):
            self.check()
        self.resign(signed_at="2026-12-27T00:00:00Z", expires_at="2026-12-26T00:00:00Z")
        with self.assertRaisesRegex(U.UpdateError, "expires_at"):
            self.check()
        self.resign(signed_at=None, expires_at=None, min_supported_version="x.y")
        with self.assertRaisesRegex(U.UpdateError, "min_supported_version"):
            self.check()

    def test_min_supported_version_requires_manual_install(self):
        self.publish()                                       # 1.12.8
        self.resign(min_supported_version="1.12.5")
        r = U.check("1.12.4", U.FolderSource(self.share), self.trusted)
        self.assertIsNone(r["update"])
        self.assertTrue(r.get("manual_required"))
        self.assertIn("вручну", r["message"])
        self.assertIsNotNone(self.check("1.12.5")["update"])
        self.assertIsNone(self.check("1.12.8")["update"])     # уже актуальна — не «вручну»


if __name__ == "__main__":
    unittest.main()
