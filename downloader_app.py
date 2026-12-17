import threading
import json
import os
import sys
import subprocess
import shutil
import re
import platform
import time
import random
import math
from email.utils import parsedate_to_datetime
import urllib.error
import urllib.request
import urllib.parse
import tempfile
import zipfile
import stat
import shlex
import ssl
from pathlib import Path

try:
    import certifi
    SSL_CONTEXT = ssl.create_default_context(cafile=certifi.where())
except Exception:
    # Fall back to the system trust store if certifi isn't available —
    # on some Macs (esp. python.org installs without the cert-install
    # script run) that store has no local issuer certificate, causing
    # urlopen to fail with CERTIFICATE_VERIFY_FAILED. certifi's bundled
    # CA list sidesteps that entirely and works the same on every machine.
    SSL_CONTEXT = None

import webview

try:
    import yt_dlp
except ImportError:
    pass

IS_WINDOWS     = platform.system() == "Windows"
IS_MACOS       = platform.system() == "Darwin"
PRORES_PROFILE = "1"
PRORES_EXT     = ".mov"
DEFAULT_TRANSCODE_MODE = "mp4"
YOUTUBE_PAUSE_SECONDS = 15 * 60
VERSION_FALLBACK = "dev"
RELEASE_API_URL = "https://api.github.com/repos/massardtheotime-arch/gandalf-osint/releases/latest"

# On Windows, hide console windows spawned by subprocess
SUBPROCESS_FLAGS = subprocess.CREATE_NO_WINDOW if IS_WINDOWS else 0


def parse_version(tag):
    match = re.match(r"^v?(\d+)(?:\.(\d+))?(?:\.(\d+))?$", str(tag or "").strip())
    if not match:
        return None
    return tuple(int(part or 0) for part in match.groups())


def is_newer_version(candidate, current):
    candidate_version = parse_version(candidate)
    current_version = parse_version(current)
    if not candidate_version or not current_version:
        return False
    return candidate_version > current_version


def is_intel_mac():
    return IS_MACOS and platform.machine() == "x86_64"


def select_release_asset(assets):
    candidates = assets or []
    if IS_WINDOWS:
        preferred_names = ("gandalfosint-setup.exe", "gandalfosint.exe")
        extensions = (".exe",)
    elif IS_MACOS:
        preferred_names = ("gandalfosint-intel.zip",) if is_intel_mac() else ("gandalfosint.zip",)
        extensions = (".zip", ".dmg")
    else:
        preferred_names = ()
        extensions = ()
    for preferred in preferred_names:
        for asset in candidates:
            name = asset.get("name", "")
            if name.lower() == preferred and asset.get("browser_download_url"):
                return {
                    "name": name,
                    "url": asset["browser_download_url"],
                    "size": asset.get("size") or 0,
                }
    for ext in extensions:
        for asset in candidates:
            name = asset.get("name", "")
            if IS_MACOS and ("intel" in name.lower()) != is_intel_mac():
                continue
            if name.lower().endswith(ext) and asset.get("browser_download_url"):
                return {
                    "name": name,
                    "url": asset["browser_download_url"],
                    "size": asset.get("size") or 0,
                }
    return None


def current_app_bundle_path():
    if not IS_MACOS or not getattr(sys, "frozen", False):
        return None
    executable = Path(sys.executable).resolve()
    for path in (executable, *executable.parents):
        if path.suffix == ".app":
            return str(path)
    return None


def current_windows_exe_path():
    if not IS_WINDOWS or not getattr(sys, "frozen", False):
        return None
    executable = Path(sys.executable).resolve()
    if executable.suffix.lower() == ".exe":
        return str(executable)
    return None


def app_data_dir():
    if IS_WINDOWS:
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
        path = os.path.join(base, "GandalfOSINT")
    elif IS_MACOS:
        path = os.path.expanduser("~/Library/Application Support/GandalfOSINT")
    else:
        path = os.path.expanduser("~/.gandalf-osint")
    os.makedirs(path, exist_ok=True)
    return path


def pending_update_file():
    return os.path.join(app_data_dir(), "pending_update.json")


def update_download_dir():
    path = os.path.join(app_data_dir(), "updates")
    os.makedirs(path, exist_ok=True)
    return path


def write_pending_update(update, path):
    payload = {
        "version": update.get("latest_version", ""),
        "asset_name": (update.get("asset") or {}).get("name", os.path.basename(path)),
        "path": path,
    }
    with open(pending_update_file(), "w", encoding="utf-8") as f:
        json.dump(payload, f)


def read_pending_update():
    try:
        with open(pending_update_file(), "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError):
        return None


def pending_update_status():
    pending = read_pending_update()
    if not pending:
        return None
    version = pending.get("version", "")
    path = pending.get("path", "")
    if not path or not os.path.isfile(path):
        clear_pending_update()
        return None
    if not is_newer_version(version, APP_VERSION):
        clear_pending_update()
        return None
    return {
        "state": "ready",
        "latest_version": version,
        "name": pending.get("asset_name") or os.path.basename(path),
        "path": path,
    }


def clear_pending_update():
    try:
        os.remove(pending_update_file())
    except OSError:
        pass


def resource_path(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def get_app_version():
    env_version = os.environ.get("GANDALF_VERSION", "").strip()
    if env_version:
        return env_version
    try:
        with open(resource_path("version.txt"), "r", encoding="utf-8") as f:
            version = f.read().strip()
        return version or VERSION_FALLBACK
    except OSError:
        pass
    try:
        repo_dir = os.path.dirname(os.path.abspath(__file__))
        version = subprocess.check_output(
            ["git", "describe", "--tags", "--exact-match", "HEAD"],
            cwd=repo_dir, stderr=subprocess.DEVNULL, text=True,
            creationflags=SUBPROCESS_FLAGS).strip()
        return version or VERSION_FALLBACK
    except Exception:
        return VERSION_FALLBACK


APP_VERSION = get_app_version()


def install_pending_update_on_startup():
    pending = pending_update_status()
    if not pending:
        return False
    destination = pending.get("path", "")
    if IS_MACOS and destination.lower().endswith(".zip"):
        started = start_macos_zip_install(destination)
    elif IS_WINDOWS and destination.lower().endswith(".exe"):
        asset_name = (pending.get("name") or "").lower()
        if "setup" in asset_name or "installer" in asset_name:
            started = start_windows_installer_update(destination)
        else:
            started = start_windows_exe_install(destination)
    else:
        started = False
    if started:
        return True
    return False


def _extract_zip_preserving_unix_metadata(zf, extract_dir):
    """zipfile.extractall() neither restores permission bits nor recreates
    symlinks (it writes their target path as a plain text file instead),
    which corrupts a macOS .app bundle — PyInstaller relies on symlinks in
    Contents/Frameworks. Extract manually like ditto/unzip would."""
    for info in zf.infolist():
        target = os.path.join(extract_dir, info.filename)
        mode = (info.external_attr >> 16) & 0xFFFF
        if info.is_dir():
            os.makedirs(target, exist_ok=True)
            continue
        os.makedirs(os.path.dirname(target), exist_ok=True)
        if stat.S_ISLNK(mode):
            link_target = zf.read(info).decode("utf-8")
            if os.path.lexists(target):
                os.remove(target)
            os.symlink(link_target, target)
        else:
            with zf.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
            perm = mode & 0o777
            if perm:
                try:
                    os.chmod(target, perm)
                except OSError:
                    pass


def start_macos_zip_install(destination):
    current_app = current_app_bundle_path()
    if not current_app:
        return False
    try:
        extract_dir = tempfile.mkdtemp(prefix="gandalf-update-")
        with zipfile.ZipFile(destination) as zf:
            _extract_zip_preserving_unix_metadata(zf, extract_dir)
        new_app = None
        for root, dirs, _files in os.walk(extract_dir):
            for dirname in dirs:
                if dirname == "GandalfOSINT.app":
                    new_app = os.path.join(root, dirname)
                    break
            if new_app:
                break
        if not new_app:
            shutil.rmtree(extract_dir, ignore_errors=True)
            return False

        script_path = os.path.join(extract_dir, "install_update.sh")
        pid = os.getpid()
        script = f"""#!/bin/bash
set -e
APP_SRC={shlex.quote(new_app)}
APP_DST={shlex.quote(current_app)}
BACKUP="$APP_DST.previous-update"
PENDING={shlex.quote(pending_update_file())}
UPDATE_FILE={shlex.quote(destination)}
PID={pid}
while kill -0 "$PID" 2>/dev/null; do
  sleep 0.2
done
rm -rf "$BACKUP"
mv "$APP_DST" "$BACKUP"
if ditto "$APP_SRC" "$APP_DST"; then
  xattr -dr com.apple.quarantine "$APP_DST" 2>/dev/null || true
  rm -rf "$BACKUP"
  rm -f "$PENDING" "$UPDATE_FILE"
  open "$APP_DST"
  rm -rf {shlex.quote(extract_dir)}
else
  rm -rf "$APP_DST"
  mv "$BACKUP" "$APP_DST"
  open "$APP_DST"
  exit 1
fi
"""
        with open(script_path, "w", encoding="utf-8") as f:
            f.write(script)
        os.chmod(script_path, 0o755)
        subprocess.Popen(["/bin/bash", script_path], stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, start_new_session=True)
        return True
    except Exception:
        return False


def start_windows_exe_install(destination):
    current_exe = current_windows_exe_path()
    if not current_exe:
        return False
    try:
        temp_dir = tempfile.mkdtemp(prefix="gandalf-update-")
        script_path = os.path.join(temp_dir, "install_update.cmd")
        pid = os.getpid()
        script = f"""@echo off
set "APP_SRC={destination}"
set "APP_DST={current_exe}"
set "PENDING={pending_update_file()}"
set "PID={pid}"
set "COPIED="
:wait
tasklist /FI "PID eq %PID%" | find "%PID%" >nul
if not errorlevel 1 (
  timeout /t 1 /nobreak >nul
  goto wait
)
for /L %%i in (1,1,20) do (
  copy /Y "%APP_SRC%" "%APP_DST%" >nul 2>nul
  if not errorlevel 1 (
    set "COPIED=1"
    goto copied
  )
  timeout /t 1 /nobreak >nul
)
:copied
if defined COPIED (
  start "" "%APP_DST%"
  del "%APP_SRC%" >nul 2>nul
  del "%PENDING%" >nul 2>nul
) else (
  start "" "%APP_DST%"
)
rmdir /S /Q "{temp_dir}" >nul 2>nul
"""
        with open(script_path, "w", encoding="utf-8") as f:
            f.write(script)
        subprocess.Popen(["cmd", "/c", "start", "", script_path],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=SUBPROCESS_FLAGS)
        return True
    except Exception:
        return False


def start_windows_installer_update(destination):
    current_exe = current_windows_exe_path()
    if not current_exe:
        return False
    try:
        temp_dir = tempfile.mkdtemp(prefix="gandalf-update-")
        script_path = os.path.join(temp_dir, "install_update.cmd")
        pid = os.getpid()
        script = f"""@echo off
set "INSTALLER={destination}"
set "CURRENT_EXE={current_exe}"
set "PENDING={pending_update_file()}"
set "PID={pid}"
:wait
tasklist /FI "PID eq %PID%" | find "%PID%" >nul
if not errorlevel 1 (
  timeout /t 1 /nobreak >nul
  goto wait
)
"%INSTALLER%" /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /CLOSEAPPLICATIONS
if errorlevel 1 (
  start "" "%CURRENT_EXE%"
  exit /b 1
)
del "%PENDING%" >nul 2>nul
del "%INSTALLER%" >nul 2>nul
if exist "%LOCALAPPDATA%\\Programs\\GandalfOSINT\\GandalfOSINT.exe" (
  start "" "%LOCALAPPDATA%\\Programs\\GandalfOSINT\\GandalfOSINT.exe"
) else (
  start "" "%CURRENT_EXE%"
)
rmdir /S /Q "{temp_dir}" >nul 2>nul
"""
        with open(script_path, "w", encoding="utf-8") as f:
            f.write(script)
        subprocess.Popen(["cmd", "/c", "start", "", script_path],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=SUBPROCESS_FLAGS)
        return True
    except Exception:
        return False


def find_deno():
    """Return path to deno binary — bundled inside .app first, then system."""
    # 1. Bundled binary (works on any Mac, no installation required)
    bundled = resource_path("deno")
    if os.path.isfile(bundled):
        try:
            os.chmod(bundled, 0o755)
        except OSError:
            pass
        return bundled
    # 2. System-installed deno (fallback for dev runs)
    if not IS_WINDOWS:
        for d in ["/opt/homebrew/bin", "/usr/local/bin",
                  os.path.expanduser("~/.deno/bin")]:
            candidate = os.path.join(d, "deno")
            if os.path.isfile(candidate):
                return candidate
    return None


# Make deno available to yt-dlp (needed to solve YouTube EJS anti-bot challenges)
_deno_bin  = find_deno()
_DENO_FOUND = _deno_bin is not None
_DENO_PATH  = _deno_bin or ""
if _deno_bin:
    _deno_dir = os.path.dirname(_deno_bin)
    if _deno_dir:
        os.environ["PATH"] = _deno_dir + ":" + os.environ.get("PATH", "")


def find_ffmpeg():
    # On Windows the bundled binary is ffmpeg.exe
    for name in ("ffmpeg.exe", "ffmpeg"):
        bundled = resource_path(name)
        if os.path.isfile(bundled):
            if sys.platform != "win32":
                os.chmod(bundled, 0o755)
            return bundled
    ff = shutil.which("ffmpeg")
    if ff:
        return ff
    if IS_WINDOWS:
        for p in [
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "ffmpeg", "bin", "ffmpeg.exe"),
            os.path.join(os.environ.get("ProgramFiles", ""), "ffmpeg", "bin", "ffmpeg.exe"),
            r"C:\ffmpeg\bin\ffmpeg.exe",
        ]:
            if os.path.isfile(p):
                return p
    else:
        for p in ["/opt/homebrew/bin/ffmpeg", "/usr/local/bin/ffmpeg", "/usr/bin/ffmpeg"]:
            if os.path.isfile(p):
                return p
    return None


def find_ffprobe(ffmpeg_path):
    """Derive ffprobe path from ffmpeg path, handling .exe on Windows."""
    if not ffmpeg_path:
        return None
    d = os.path.dirname(ffmpeg_path)
    probe = "ffprobe.exe" if IS_WINDOWS else "ffprobe"
    candidate = os.path.join(d, probe)
    if os.path.isfile(candidate):
        return candidate
    return shutil.which("ffprobe")


BROWSER_DATA_DIRS = {
    "chrome": "~/Library/Application Support/Google/Chrome",
    "firefox": "~/Library/Application Support/Firefox",
    "safari": "~/Library/Containers/com.apple.Safari/Data/Library/Cookies",
}
BROWSER_NAMES = {"chrome": "Chrome", "firefox": "Firefox", "safari": "Safari"}


def browser_cookie_access_problem(browser):
    """macOS blocks reading another app's data folder unless this app has Full Disk
    Access; yt-dlp then reports a misleading 'could not find ... cookies database'
    (surfaced as 'failed to load cookies'). Detect that up front.
    Returns (message, needs_full_disk_access) or None."""
    if not IS_MACOS or not browser:
        return None
    name = BROWSER_NAMES.get(browser, browser)
    path = os.path.expanduser(BROWSER_DATA_DIRS.get(browser, ""))
    if not os.path.isdir(path):
        return (f"Aucun profil {name} trouvé sur ce Mac : {name} n'est pas installé ou n'a jamais été ouvert.", False)
    try:
        os.listdir(path)
        return None
    except PermissionError:
        # An entry left over from an older (ad-hoc signed) version stays ticked but no
        # longer matches this app, and re-ticking it doesn't help: it must be re-added.
        return (f"macOS bloque l'accès aux cookies de {name}. Ouvrez Réglages Système › "
                "Confidentialité et sécurité › Accès complet au disque. Si GandalfOSINT est déjà "
                "dans la liste, sélectionnez-le et retirez-le avec « – ». Puis ajoutez-le avec « + » "
                "(dossier Applications), vérifiez qu'il est coché et relancez l'app.", True)


# File names are capped at 255 bytes, and a Cyrillic or Arabic letter takes 2 (a
# Telegram "title" is the whole post). Keep well under it: yt-dlp adds the id,
# extension and temporary suffixes, and transcoding adds "_premiere" etc.
TITLE_MAX_BYTES = 140
XLSX_NAME_MAX_BYTES = 200


def shorten_name(name, max_bytes=TITLE_MAX_BYTES):
    """Cut a file name to max_bytes of UTF-8, between words when possible."""
    encoded = name.encode("utf-8")
    if len(encoded) <= max_bytes:
        return name
    cut = encoded[:max_bytes].decode("utf-8", "ignore")
    space = cut.rfind(" ")
    if space > len(cut) * 0.6:
        cut = cut[:space]
    return cut.rstrip(" .-_")


def remove_with_retry(path, attempts=8, delay=0.4):
    """os.remove() that tolerates Windows briefly holding a lock on a file
    right after the process writing it (ffmpeg, yt-dlp) exits — without
    this, cleanup silently no-ops there and both the original and the
    transcoded file end up on disk."""
    for i in range(attempts):
        try:
            os.remove(path)
            return True
        except FileNotFoundError:
            return True
        except OSError:
            if i == attempts - 1:
                return False
            time.sleep(delay)
    return False


def fmt_dur(secs):
    if not secs: return ""
    secs = int(secs)
    h, m, s = secs // 3600, (secs % 3600) // 60, secs % 60
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"


def fmt_views(n):
    if not n: return ""
    if n >= 1_000_000: return f"{n/1_000_000:.1f}M vues"
    if n >= 1_000:     return f"{n/1_000:.0f}K vues"
    return f"{n} vues"


def fmt_size(b):
    if not b: return ""
    if b >= 1_000_000_000: return f"{b/1e9:.1f} GB"
    return f"{b/1_000_000:.0f} MB"


def media_site(url):
    try:
        parsed = urllib.parse.urlsplit(url)
        host = parsed.hostname or ""
    except ValueError:
        return ""
    if parsed.scheme not in ("http", "https") or parsed.username is not None:
        return ""
    if host in ("t.me", "telegram.me", "www.t.me"):
        return "Telegram"
    if host in ("youtu.be", "www.youtu.be", "youtube.com", "youtube-nocookie.com") or host.endswith(
            (".youtube.com", ".youtube-nocookie.com")):
        return "YouTube"
    if host == "tiktok.com" or host.endswith(".tiktok.com"):
        return "TikTok"
    if host in ("x.com", "www.x.com", "twitter.com", "www.twitter.com"):
        return "X"
    return ""


class YouTubeDiagnostics:
    """Keep only the reason for a failed extraction, without retaining yt-dlp logs."""

    def __init__(self):
        self.limited = False
        self.retry_after = None
        self.login = False
        self.private = False

    def debug(self, message):
        pass

    def warning(self, message):
        text = message.lower()
        self.limited |= bool(re.search(r"\bhttp(?: error)?[: ]+429\b|too many requests|rate limit exceeded", text))
        self.login |= "sign in to confirm" in text or "login required" in text
        self.private |= "private video" in text

    error = warning

    def record_exception(self, error):
        """yt-dlp can wrap an HTTP error, including the server's Retry-After."""
        seen = set()
        while isinstance(error, BaseException) and id(error) not in seen:
            seen.add(id(error))
            self.warning(str(error))
            if getattr(error, "status", None) == 429 or getattr(error, "code", None) == 429:
                self.limited = True
                response = getattr(error, "response", None)
                headers = getattr(error, "headers", None) or getattr(response, "headers", None) or {}
                value = str(headers.get("Retry-After", "")).strip()
                try:
                    seconds = int(value) if value.isdecimal() else (
                        parsedate_to_datetime(value).timestamp() - time.time())
                    if seconds > 0:
                        self.retry_after = math.ceil(seconds)
                except (ValueError, TypeError, OverflowError, OSError):
                    pass
            wrapped = getattr(error, "exc_info", None)
            error = ((wrapped[1] if wrapped else None) or error.__cause__
                     or getattr(error, "cause", None) or error.__context__)

    def explain(self, browser):
        if self.private:
            return ("Cette vidéo YouTube est privée.",
                    "Vérifiez que votre compte a accès à la vidéo avant de réessayer.")
        if self.limited and self.login:
            reason = "YouTube limite les requêtes et demande une connexion."
        elif self.limited:
            return ("YouTube limite temporairement les requêtes (429).",
                    "Patientez avant de réessayer.")
        elif self.login:
            reason = "YouTube demande une connexion pour lire cette vidéo."
        else:
            return ("YouTube ne fournit aucune piste lisible.",
                    "Vérifiez que la vidéo est disponible sur YouTube, puis réessayez.")
        if browser:
            help_text = f"Vérifiez votre connexion à YouTube dans {BROWSER_NAMES.get(browser, browser)}."
        else:
            help_text = ("Dans « Cookies du navigateur », sélectionnez le navigateur "
                         "où vous êtes connecté à YouTube.")
        if self.limited:
            help_text += " Patientez avant de réessayer (erreur 429)."
        return reason, help_text


def telegram_unavailable_reason(url):
    # Check the message itself before attributing a missing URL to a size limit.
    post = re.fullmatch(r"/(?:s/)?([A-Za-z0-9_]+/\d+)/?", urllib.parse.urlsplit(url).path)
    if post:
        try:
            embed = f"https://t.me/{post[1]}?embed=1"
            with urllib.request.urlopen(embed, timeout=8, context=SSL_CONTEXT) as response:
                page = response.read(512_000)
            if re.search(rb'message_media_not_supported_label[^>]*>\s*Media is too big', page, re.I):
                return "Cette vidéo est trop volumineuse pour le lecteur public de Telegram."
        except OSError:
            pass
    return "Le lecteur public de Telegram ne fournit pas de vidéo pour ce lien."


def video_format(fmt):
    # Telegram often identifies a video by its container, without codecs.
    codec = fmt.get("vcodec")
    if codec:
        return codec != "none"
    return fmt.get("ext") in ("mp4", "webm", "mov", "mkv", "m4v", "flv", "avi")


def require_video(info, *, incomplete=False):
    """Reject audio-only responses before writing a file, including Excel imports."""
    if info.get("formats") and not any(video_format(f) for f in info["formats"] if isinstance(f, dict)):
        raise yt_dlp.utils.DownloadError(
            "Aucune piste vidéo disponible. Choisissez Audio MP3 pour récupérer le son.")


def tiktok_qualities(videos):
    # Deduplicate CDN variants. The short edge is the quality for vertical clips.
    sizes = {}
    for fmt in videos:
        w, h = fmt.get("width"), fmt.get("height")
        if not w or not h or fmt.get("format_note") == "UNPLAYABLE":
            continue
        # Keep the best bitrate for a given short edge, including rotated copies.
        quality = min(w, h)
        if quality not in sizes or (fmt.get("tbr") or 0) > (sizes[quality].get("tbr") or 0):
            sizes[quality] = fmt
    choices = []
    for quality in sorted(sizes, reverse=True):
        fmt = sizes[quality]
        dimensions = f"[width={fmt['width']}][height={fmt['height']}]"
        choices.append({
            "label": f"{quality}p", "badge": "VIDÉO", "audio": False,
            "spec": (f"best{dimensions}/bestvideo{dimensions}+bestaudio/"
                     f"bestvideo{dimensions}"),
            "size": fmt_size(fmt.get("filesize") or fmt.get("filesize_approx")),
        })
    return choices


class VideoInfo:
    def __init__(self, url, raw, entry_index=None):
        self.url         = url
        self.entry_index = entry_index
        self.id        = raw.get("id", "")
        self.title     = raw.get("title") or url[:60]
        self.local_path = None
        self.dur       = fmt_dur(raw.get("duration"))
        self.views     = fmt_views(raw.get("view_count"))
        self.channel   = raw.get("channel") or raw.get("uploader", "")
        self.thumb_url = raw.get("thumbnail", "")
        self.formats   = self._parse(raw)
        self.sel       = 0
        self.completed = False

    def _parse(self, raw):
        out = []
        formats = [f for f in raw.get("formats") or [] if isinstance(f, dict)]
        videos = [f for f in formats if video_format(f)]
        audio = [f for f in formats if not video_format(f)
                 and f.get("acodec") not in ("none", None, "")]
        site = media_site(self.url)
        if site == "TikTok":
            out = tiktok_qualities(videos)
        heights = [] if out else [2160, 1440, 1080, 720, 480, 360, 240, 144]
        for h in heights:
            vids = [f for f in videos if f.get("height") == h]
            if vids:
                best = max(vids, key=lambda f: f.get("tbr") or 0)
                sz = best.get("filesize") or best.get("filesize_approx")
                out.append({"label": f"{h}p", "badge": "VIDÉO",
                            "spec": f"bestvideo[height<={h}]+bestaudio/bestvideo[height<={h}]/best[height<={h}]/best",
                            "size": fmt_size(sz), "audio": False})
        if not out and videos:
            out.append({"label": "Meilleure", "badge": "VIDÉO",
                        "spec": "bestvideo+bestaudio/best", "size": "", "audio": False})
        # A YouTube thumbnail can survive a login challenge or rate limit.
        youtube = site == "YouTube" or raw.get("extractor") == "youtube" or raw.get("extractor_key") == "Youtube"
        if not videos and not audio and not youtube and site not in ("Telegram", "TikTok"):
            images = [f for f in formats if f.get("ext") in ("jpg", "jpeg", "png", "webp", "avif")]
            if images:
                best = max(images, key=lambda f: (f.get("width") or 0) * (f.get("height") or 0))
                out.append({"label": "Image", "badge": "IMAGE", "spec": "best",
                            "size": fmt_size(best.get("filesize") or best.get("filesize_approx")),
                            "audio": False})
            elif raw.get("thumbnail") and not formats:
                # Photo entries in Instagram carousels have no playable formats.
                out.append({"label": "Image", "badge": "IMAGE",
                            "spec": "", "size": "", "audio": False,
                            "direct_url": raw["thumbnail"]})
        if audio or (site in ("Telegram", "X", "TikTok") and
                     any(f.get("acodec") != "none" for f in videos)):
            out.append({"label": "Audio MP3", "badge": "AUDIO",
                        "spec": "bestaudio/best", "size": "", "audio": True})
        return out

    def to_dict(self):
        return {"url": self.url, "title": self.title, "dur": self.dur,
                "views": self.views, "channel": self.channel,
                "thumb_url": self.thumb_url, "formats": self.formats, "sel": self.sel,
                "completed": self.completed,
                "youtube": not self.local_path and media_site(self.url) == "YouTube"}


class MediaProgress:
    """Estimate progress across equally weighted items, including any conversion."""

    def __init__(self, emit, index, total, convert=False):
        self.emit = emit
        self.index, self.total = index, total
        self.download_share = 0.7 if convert else 1.0
        self.split_tracks = False
        self.fraction = 0
        self.stage = None
        self.sent_at = 0

    def report(self, stage, fraction=None, detail="", *, force=False):
        # A revised size estimate or a second stream must not rewind the bar.
        if fraction is not None:
            self.fraction = max(self.fraction, min(fraction, 1))
        now = time.monotonic()
        if not force and stage == self.stage and now - self.sent_at < 0.1:
            return  # Limit synchronous calls into the webview.
        self.stage, self.sent_at = stage, now
        percent = 100 * (self.index - 1 + self.fraction) / self.total
        self.emit("progress", {
            "index": self.index, "total": self.total, "stage": stage, "detail": detail,
            "percent": min(99, int(percent)), "indeterminate": fraction is None,
        })

    def download(self, data):
        if data.get("status") not in ("downloading", "finished"):
            return
        size = data.get("total_bytes") or data.get("total_bytes_estimate")
        received = data.get("downloaded_bytes")
        fraction = None
        if data["status"] == "finished":
            fraction = 1
        elif size and received is not None:
            fraction = min(1, received / size)
        elif data.get("fragment_count") and data.get("fragment_index") is not None:
            fraction = data["fragment_index"] / data["fragment_count"]

        # yt-dlp can report separate 0–100% sequences for video and audio.
        info = data.get("info_dict") or {}
        if info.get("acodec") == "none" and info.get("vcodec") != "none":
            self.split_tracks = True
        audio = info.get("vcodec") == "none"
        stage = "Téléchargement audio" if audio else "Téléchargement"
        if fraction is not None:
            if self.split_tracks:
                fraction = 0.9 + 0.1 * fraction if audio else 0.9 * fraction
            fraction *= self.download_share
        details = []
        speed = data.get("speed")
        if speed:
            rate = f"{speed / 1e6:.1f} Mo/s" if speed >= 1e6 else f"{speed / 1e3:.0f} ko/s"
            details.append(rate.replace(".", ","))
        if data.get("eta"):
            details.append(f"Reste ≈ {fmt_dur(data['eta'])}")
        self.report(stage, fraction, "  ·  ".join(details), force=data["status"] == "finished")


class Api:
    def __init__(self):
        self._window        = None
        self.output_dir     = os.path.expanduser("~/Downloads")
        self.ffmpeg_path    = find_ffmpeg()
        self._video_infos   = []
        self._unavailable   = []
        self._xlsx_rows     = []
        self._youtube_next_download = 0
        self._youtube_pause_until = 0
        self._latest_update = None
        self._update_checking = False
        self._update_downloading = False
        self.running        = False
        self.analysing      = False
        self._last_file     = None
        self.transcode_mode = DEFAULT_TRANSCODE_MODE
        self.xlsx_quality   = "bestvideo+bestaudio/best"
        self.cookies_file    = ""
        self.cookies_browser = ""   # "safari", "chrome", "firefox"

    # ── JS → Python ──────────────────────────────────────────────────────────

    def get_initial_state(self):
        import threading
        def _startup_log():
            import time; time.sleep(0.6)
            if _DENO_FOUND:
                self._emit("log", f"✓ deno : {_DENO_PATH}")
            else:
                self._emit("log", "⚠️  deno introuvable — YouTube risque d'échouer")
            if self.ffmpeg_path:
                self._emit("log", f"✓ ffmpeg : {self.ffmpeg_path}")
            else:
                self._emit("log", "⚠️  ffmpeg introuvable")
        threading.Thread(target=_startup_log, daemon=True).start()
        return {
            "output_dir":        self.output_dir,
            "ffmpeg_available":  bool(self.ffmpeg_path),
            "transcode_mode":    self.transcode_mode,
            "cookies_browser":   self.cookies_browser,
            "youtube_pause_until": self._youtube_pause_until,
            "app_version":       APP_VERSION,
            "pending_update":    pending_update_status(),
        }

    def check_for_update(self, manual=False):
        if self._update_checking:
            return {"state": "checking"}
        self._update_checking = True
        self._emit("update_check_started", {"manual": bool(manual)})
        threading.Thread(target=self._check_update_worker, args=(bool(manual),), daemon=True).start()
        return {"state": "checking"}

    def download_update(self):
        if self._update_downloading:
            return {"state": "downloading"}
        pending = pending_update_status()
        if pending:
            self._emit("update_download_done", pending)
            return pending
        if not self._latest_update or not self._latest_update.get("asset"):
            return {"state": "error", "message": "Aucune mise a jour disponible."}
        self._update_downloading = True
        self._emit("update_download_started", self._latest_update)
        threading.Thread(target=self._download_update_worker, daemon=True).start()
        return {"state": "downloading"}

    def install_update_now(self):
        if self.running or self.analysing:
            return {"state": "busy", "message": "Terminez les telechargements avant d'installer la mise a jour."}
        pending = pending_update_status()
        if not pending:
            return {"state": "error", "message": "Aucune mise a jour prete a installer."}
        started = install_pending_update_on_startup()
        if not started:
            release_url = (self._latest_update or {}).get("release_url", "")
            return {
                "state": "error",
                "message": "Installation automatique impossible. Ouvrez la release pour installer manuellement.",
                "release_url": release_url,
            }
        self._emit("update_installing", pending)

        def _quit():
            import time
            time.sleep(0.25)
            os._exit(0)

        threading.Thread(target=_quit, daemon=True).start()
        return {"state": "installing"}

    def set_cookies_browser(self, browser):
        # browser = "safari" | "chrome" | "firefox" | ""
        self.cookies_browser = browser
        problem = browser_cookie_access_problem(browser)
        if not problem:
            return {}
        message, needs_settings = problem
        return {"warning": message, "settings": needs_settings}

    def open_privacy_settings(self):
        if IS_MACOS:
            subprocess.Popen(["open", "x-apple.systempreferences:com.apple.preference.security?Privacy_AllFiles"])

    def analyse_urls(self, urls_text):
        if self.analysing or self.running:
            return
        # Deduplicate sources before extraction, never the entries of a carousel.
        queued = {info.url for info in self._video_infos}
        urls = [url for url in dict.fromkeys(line.strip() for line in urls_text.splitlines())
                if url and url not in queued]
        if not urls:
            return 0
        self.analysing = True
        threading.Thread(target=self._fetch_all, args=(urls,), daemon=True).start()
        return len(urls)

    def clear_results(self):
        if self.analysing or self.running:
            return False
        self._video_infos.clear()
        self._unavailable.clear()
        return True

    def remove_media(self, index):
        if self.analysing or self.running or not 0 <= index < len(self._video_infos):
            return False
        del self._video_infos[index]
        return True

    def resolve_media(self, index, audio=False):
        """Add only the item explicitly chosen by the user after an unavailable link."""
        if self.running or self.analysing or not 0 <= index < len(self._unavailable):
            return None
        item = self._unavailable[index]
        if not item:
            return None
        url, info = item
        if audio:
            if not info or not info.formats or not info.formats[0]["audio"]:
                return None
        else:
            selected = self._window.create_file_dialog(
                webview.OPEN_DIALOG, file_types=("Vidéos (*.mp4;*.mov;*.mkv;*.webm;*.m4v)",))
            if not selected:
                return None
            path = selected[0]
            if not self._has_video(path, strict=True):
                return {"error": "Choisissez un fichier contenant une piste vidéo lisible."}
            info = VideoInfo(url, {"title": os.path.basename(path), "duration": self._get_duration(path)})
            info.local_path = path
            info.formats = [{"label": "Vidéo locale", "badge": "VIDÉO", "audio": False,
                             "size": fmt_size(os.path.getsize(path))}]
        self._unavailable[index] = None
        self._video_infos.append(info)
        return {"info": info.to_dict()}

    def set_quality(self, card_idx, fmt_idx):
        card_idx, fmt_idx = int(card_idx), int(fmt_idx)
        if 0 <= card_idx < len(self._video_infos) and not self._video_infos[card_idx].completed:
            self._video_infos[card_idx].sel = fmt_idx

    def set_transcode(self, mode):
        self.transcode_mode = mode

    def set_xlsx_quality(self, spec):
        self.xlsx_quality = spec

    def download_all(self):
        # Keep the original card indices, even when a carousel shares one URL.
        pending = [(i, info) for i, info in enumerate(self._video_infos) if not info.completed]
        self._start_batch(pending)

    def import_xlsx(self):
        result = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            file_types=('Excel files (*.xlsx;*.xls)', 'All files (*.*)')
        )
        if not result:
            return None
        path = result[0]
        try:
            import openpyxl
        except ImportError:
            return {"error": "openpyxl manquant — pip install openpyxl"}
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            header_row = None
            for i, row in enumerate(ws.iter_rows(max_row=15, values_only=True), 1):
                vals = [str(v).strip().lower() if v else "" for v in row]
                if "key" in vals and "link" in vals:
                    header_row = i
                    headers = [str(v).strip() if v else "" for v in row]
                    break
            if not header_row:
                return {"error": "En-têtes introuvables (key + link requis)"}
            norm = [h.lower() for h in headers]
            self._xlsx_rows = []
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                d = {norm[i]: row[i] for i in range(len(norm)) if i < len(row)}
                if d.get("link") and str(d["link"]).startswith("http"):
                    self._xlsx_rows.append(d)
            return {"filename": os.path.basename(path), "count": len(self._xlsx_rows),
                    "youtube_count": sum(self._uses_youtube(row, True) for row in self._xlsx_rows)}
        except Exception as e:
            return {"error": str(e)}

    def download_xlsx(self):
        self._start_batch(list(enumerate(self._xlsx_rows)), xlsx=True)

    def _start_batch(self, entries, xlsx=False):
        if not entries or self.running or self.analysing:
            return
        if self._youtube_paused():
            entries = [(i, item) for i, item in entries if not self._uses_youtube(item, xlsx)]
            if not entries:
                return
        self.running = True
        self._emit("download_started", len(entries))
        threading.Thread(target=self._batch, args=(entries, xlsx), daemon=True).start()

    def choose_dir(self):
        result = self._window.create_file_dialog(
            webview.FOLDER_DIALOG, directory=self.output_dir)
        if result:
            self.output_dir = result[0]
            return result[0]
        return ""

    def open_link(self, url):
        if sys.platform == "win32":
            os.startfile(url)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", url])
        else:
            subprocess.Popen(["xdg-open", url])

    # ── Internal ─────────────────────────────────────────────────────────────

    def _emit(self, event, data=None):
        payload = json.dumps(data) if data is not None else "null"
        if self._window:
            self._window.evaluate_js(f"window.onEvent('{event}', {payload})")

    def _check_update_worker(self, manual):
        try:
            pending = pending_update_status()
            if pending:
                pending["manual"] = manual
                self._emit("update_check_result", pending)
                self._emit("update_download_done", pending)
                return
            request = urllib.request.Request(
                RELEASE_API_URL,
                headers={
                    "Accept": "application/vnd.github+json",
                    "User-Agent": f"GandalfOSINT/{APP_VERSION}",
                },
            )
            with urllib.request.urlopen(request, timeout=10, context=SSL_CONTEXT) as response:
                release = json.loads(response.read().decode("utf-8"))

            latest_tag = release.get("tag_name", "")
            if not parse_version(latest_tag):
                result = {"state": "error", "message": "Version GitHub invalide."}
            elif not is_newer_version(latest_tag, APP_VERSION):
                self._latest_update = None
                result = {
                    "state": "up_to_date",
                    "current_version": APP_VERSION,
                    "latest_version": latest_tag,
                    "manual": manual,
                }
            else:
                asset = select_release_asset(release.get("assets", []))
                if not asset:
                    result = {
                        "state": "error",
                        "message": "Aucun installateur compatible trouve dans la release.",
                        "latest_version": latest_tag,
                        "release_url": release.get("html_url", ""),
                    }
                else:
                    result = {
                        "state": "available",
                        "current_version": APP_VERSION,
                        "latest_version": latest_tag,
                        "release_name": release.get("name") or latest_tag,
                        "release_url": release.get("html_url", ""),
                        "asset": asset,
                        "manual": manual,
                    }
                    self._latest_update = result
            self._emit("update_check_result", result)
            if result.get("state") == "available":
                self._emit("update_available", result)
                self.download_update()
        except urllib.error.URLError as e:
            self._emit("update_check_result", {
                "state": "error",
                "message": f"Impossible de contacter GitHub: {e.reason}",
                "manual": manual,
            })
        except Exception as e:
            self._emit("update_check_result", {
                "state": "error",
                "message": str(e),
                "manual": manual,
            })
        finally:
            self._update_checking = False

    def _download_update_worker(self):
        update = self._latest_update or {}
        asset = update.get("asset") or {}
        url = asset.get("url")
        name = asset.get("name") or "GandalfOSINT-update"
        destination = os.path.join(update_download_dir(), name)
        try:
            request = urllib.request.Request(
                url,
                headers={"User-Agent": f"GandalfOSINT/{APP_VERSION}"},
            )
            with urllib.request.urlopen(request, timeout=30, context=SSL_CONTEXT) as response:
                total = int(response.headers.get("Content-Length") or asset.get("size") or 0)
                downloaded = 0
                with open(destination, "wb") as f:
                    while True:
                        chunk = response.read(1024 * 256)
                        if not chunk:
                            break
                        f.write(chunk)
                        downloaded += len(chunk)
                        pct = int(downloaded * 100 / total) if total else 0
                        self._emit("update_download_progress", {
                            "percent": pct,
                            "downloaded": downloaded,
                            "total": total,
                            "name": name,
                        })
            write_pending_update(update, destination)
            self._emit("update_download_done", {
                "state": "ready",
                "path": destination,
                "name": name,
                "latest_version": update.get("latest_version", ""),
            })
        except Exception as e:
            self._emit("update_download_done", {
                "state": "error",
                "message": str(e),
                "name": name,
            })
        finally:
            self._update_downloading = False

    def _cookie_opts(self):
        if not self.cookies_browser:
            return {}
        return {"cookiesfrombrowser": (self.cookies_browser,)}

    def _youtube_paused(self):
        return self._youtube_pause_until > time.time()

    @staticmethod
    def _uses_youtube(item, xlsx):
        if xlsx:
            return media_site(str(item.get("link", "")).strip()) == "YouTube"
        return not item.local_path and media_site(item.url) == "YouTube"

    def _check_youtube_limit(self, diagnostics, error=None):
        if diagnostics is None:
            return False
        if error is not None:
            diagnostics.record_exception(error)
        if not diagnostics.limited:
            return False
        seconds = diagnostics.retry_after or YOUTUBE_PAUSE_SECONDS
        self._youtube_pause_until = max(self._youtube_pause_until, time.time() + seconds)
        self._emit("youtube_pause", self._youtube_pause_until)
        self._emit("log", f"⏸ YouTube limite les requêtes. Pause de {fmt_dur(seconds)} avant un nouvel essai.")
        return True

    def _wait_for_youtube(self, n, total):
        # Only the batch worker waits. Work on other sites counts towards the gap.
        remaining = self._youtube_next_download - time.monotonic()
        if remaining <= 0:
            return
        progress = MediaProgress(self._emit, n, total)
        for seconds in range(math.ceil(remaining), 0, -1):
            progress.report(f"YouTube dans {seconds} s", 0, force=True)
            delay = self._youtube_next_download - time.monotonic()
            if delay <= 0:
                break
            time.sleep(min(1, delay))

    def _missing_media(self, url, info=None, diagnostics=None, deferred=False):
        site = media_site(url)
        audio_only = bool(info and info.formats and info.formats[0]["audio"])
        help_text = ""
        if deferred:
            reason = "Analyse YouTube en attente."
            help_text = "Réessayez ce lien à la fin de la pause."
        elif site == "YouTube":
            reason, help_text = (diagnostics or YouTubeDiagnostics()).explain(self.cookies_browser)
        elif site == "Telegram":
            reason = telegram_unavailable_reason(url)
        elif site == "TikTok":
            reason = ("TikTok ne fournit que le son pour ce lien." if audio_only
                      else "TikTok ne fournit pas de vidéo pour ce lien.")
        else:
            self._emit("log", f"✗ Aucun média exploitable pour {url[:100]}")
            return
        self._unavailable.append((url, info))
        self._emit("media_unavailable", {"index": len(self._unavailable) - 1, "site": site,
                                        "url": url, "message": reason, "audio": audio_only,
                                        "title": info.title if info else "", "help": help_text})
        self._emit("log", f"⚠ {url[:100]} — {reason}")

    def _fetch_all(self, urls):
        self._emit("log", f"🍪 Cookies: {self.cookies_browser or 'aucun'}")
        problem = browser_cookie_access_problem(self.cookies_browser)
        if problem:
            self._emit("log", f"✗ {problem[0]}")
            self.analysing = False
            self._emit("analyse_done", len(self._video_infos))
            self._emit("status", "Cookies inaccessibles — voir le message ci-dessus.")
            return
        # Retry unavailable links without invalidating other cards' import buttons.
        retrying = set(urls)
        waiting = set()
        for index, item in enumerate(self._unavailable):
            if item and item[0] in retrying:
                if self._youtube_paused() and media_site(item[0]) == "YouTube":
                    waiting.add(item[0])
                    continue
                self._unavailable[index] = None
                self._emit("media_retry", index)
        cookie_opts = self._cookie_opts()
        ydl_opts = {"quiet": False, "no_warnings": False, "skip_download": True,
                    "ignoreerrors": True, "ignore_no_formats_error": True,
                    "remote_components": ["ejs:github"]}
        if self.ffmpeg_path:
            ydl_opts["ffmpeg_location"] = os.path.dirname(self.ffmpeg_path)
        ydl_opts.update(cookie_opts)
        for i, url in enumerate(urls):
            if url in waiting:
                continue
            self._emit("status", f"Analyse [{i+1}/{len(urls)}] {url[:60]}")
            try:
                diagnostics = YouTubeDiagnostics() if media_site(url) == "YouTube" else None
                if diagnostics and self._youtube_paused():
                    self._missing_media(url, deferred=True)
                    continue
                options = dict(ydl_opts, logger=diagnostics) if diagnostics else ydl_opts
                try:
                    with yt_dlp.YoutubeDL(options) as ydl:
                        raw = ydl.extract_info(url, download=False)
                except Exception as exc:
                    if not self._check_youtube_limit(diagnostics, exc):
                        raise
                    self._missing_media(url, diagnostics=diagnostics)
                    continue
                self._check_youtube_limit(diagnostics)
                if not isinstance(raw, dict) or not raw:
                    self._missing_media(url, diagnostics=diagnostics)
                    continue
                playlist = raw.get("_type") in ("playlist", "multi_video")
                entries = list(raw.get("entries") or []) if playlist else [raw]
                if not entries:
                    self._missing_media(url, diagnostics=diagnostics)
                    continue
                for idx, entry in enumerate(entries, 1):
                    if not isinstance(entry, dict) or not entry:
                        self._emit("log", f"✗ Élément {idx} inaccessible pour {url[:100]}")
                        continue
                    info = VideoInfo(url, entry, entry_index=idx if playlist else None)
                    if not info.formats or (info.formats[0]["audio"] and media_site(url) == "TikTok"):
                        self._missing_media(url, info, diagnostics)
                        continue
                    if len(entries) > 1:
                        info.title = f"{info.title} ({idx}/{len(entries)})"
                    self._video_infos.append(info)
                    self._emit("video_analysed", info.to_dict())
            except Exception as e:
                self._emit("log", f"✗ Erreur d’analyse pour {url[:100]} — {e}")
        self.analysing = False
        self._emit("analyse_done", len(self._video_infos))

    def _batch(self, entries, xlsx=False):
        total = len(entries)
        removed_rows = 0
        paused = 0
        try:
            for n, (index, item) in enumerate(entries, 1):
                try:
                    youtube = self._uses_youtube(item, xlsx)
                    if youtube:
                        if self._youtube_paused():
                            paused += 1
                            continue
                        self._wait_for_youtube(n, total)
                    try:
                        if xlsx:
                            url = str(item.get("link", "")).strip()
                            success = self._run_named(n, url, self._build_name(item), total)
                        else:
                            success = self._run(n, item, total)
                    finally:
                        if youtube:
                            self._youtube_next_download = time.monotonic() + random.randint(5, 10)
                    if youtube and not success and self._youtube_paused():
                        paused += 1
                except Exception as e:
                    self._emit("log", f"[{n}/{total}] ✗ {e}")
                    success = False
                if not success:
                    continue
                if xlsx:
                    self._xlsx_rows.pop(index - removed_rows)
                    removed_rows += 1
                    self._emit("xlsx_remaining", {"count": len(self._xlsx_rows), "youtube": youtube})
                else:
                    item.completed = True
                    self._emit("media_completed", index)
        finally:
            self.running = False
            self._emit("download_done", {"paused": paused} if paused else None)

    def _run(self, n, info, total):
        self._last_file = None
        fmt = info.formats[info.sel]
        if info.local_path:
            try:
                return self._export_local(n, info.local_path, total)
            except OSError as e:
                self._emit("log", f"[{n}/{total}] ✗ {e}")
                return False
        convert = self.transcode_mode != "none" and not fmt["audio"] and fmt["badge"] == "VIDÉO"
        progress = MediaProgress(self._emit, n, total, convert)
        if fmt.get("direct_url"):
            return self._download_image(n, info, fmt, total, progress)
        progress.report("Préparation")
        try:
            opts = self._ydl_opts(fmt["spec"], progress, entry_index=info.entry_index)
            if not fmt["audio"] and media_site(info.url) in ("TikTok", "YouTube"):
                opts["match_filter"] = require_video
            self._emit("log", f"[{n}/{total}] {info.title[:60]}")
            return self._download_file(info.url, opts, progress, convert)
        except Exception as e:
            self._emit("log", f"[{n}/{total}] ✗ {e}")
            return False

    def _download_file(self, url, opts, progress, convert, final_name=None):
        n, total = progress.index, progress.total
        diagnostics = None
        if media_site(url) == "YouTube":
            if self._youtube_paused():
                return False
            diagnostics = YouTubeDiagnostics()
            opts["logger"] = diagnostics
        try:
            with yt_dlp.YoutubeDL(opts) as ydl:
                if ydl.download([url]):
                    raise OSError("Le téléchargement a échoué.")
        except Exception as exc:
            if self._check_youtube_limit(diagnostics, exc):
                return False
            raise
        self._check_youtube_limit(diagnostics)
        dl = self._last_file
        if not dl or not os.path.isfile(dl) or not os.path.getsize(dl) or Path(dl).suffix in (".part", ".ytdl"):
            raise OSError("Fichier téléchargé absent ou incomplet.")
        if convert:
            if not self._has_video(dl):
                raise OSError("Aucune piste vidéo à convertir.")
            return self._transcode(n, dl, total, self.transcode_mode, final_name=final_name, progress=progress)
        self._emit("log", f"[{n}/{total}] ✓ {os.path.basename(dl)}")
        return True

    def _download_image(self, n, info, fmt, total, progress):
        url = fmt["direct_url"]
        try:
            progress.report("Téléchargement de l’image")
            self._emit("log", f"[{n}/{total}] {info.title[:60]}")
            ext = os.path.splitext(url.split("?", 1)[0])[1] or ".jpg"
            safe_title = re.sub(r'[\\/:*?"<>|]', "_", info.title).strip() or "image"
            dest = os.path.join(self.output_dir, f"{shorten_name(safe_title)}_{info.id}{ext}")
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30, context=SSL_CONTEXT) as resp, open(dest, "wb") as f:
                length = resp.headers.get("Content-Length", "")
                size = int(length) if length.isdecimal() else 0
                while chunk := resp.read(256 * 1024):
                    f.write(chunk)
                    if size:
                        progress.report("Téléchargement de l’image", f.tell() / size)
                if not f.tell() or (size and f.tell() != size):
                    raise OSError("Image téléchargée incomplète.")
            self._last_file = dest
            self._emit("log", f"[{n}/{total}] ✓ {os.path.basename(dest)}")
            return True
        except Exception as e:
            self._emit("log", f"[{n}/{total}] ✗ {e}")
            return False

    def _ydl_opts(self, spec, progress, entry_index=None):
        out = os.path.join(self.output_dir, f"%(title).{TITLE_MAX_BYTES}B_%(id).60B.%(ext)s")
        pp  = []
        if spec == "bestaudio/best":
            pp = [{"key": "FFmpegExtractAudio", "preferredcodec": "mp3", "preferredquality": "192"}]
        opts = {
            "format": spec, "outtmpl": out, "postprocessors": pp,
            "progress_hooks":      [progress.download],
            "postprocessor_hooks": [lambda d: self._pp_hook(d, progress)],
            "quiet": True, "no_warnings": False, "merge_output_format": "mp4",
            "remote_components": ["ejs:github"],
        }
        if entry_index is not None:
            opts["playlist_items"] = str(entry_index)
        if self.ffmpeg_path:
            opts["ffmpeg_location"] = os.path.dirname(self.ffmpeg_path)
        opts.update(self._cookie_opts())
        return opts

    def _pp_hook(self, d, progress):
        if d["status"] == "started":
            name = d.get("postprocessor", "")
            if "Merger" in name:
                progress.report("Fusion audio et vidéo")
            elif "ExtractAudio" in name:
                progress.report("Conversion MP3")
        if d["status"] == "finished":
            fp = (d.get("info_dict") or {}).get("filepath") or d.get("filename")
            if fp:
                self._last_file = fp

    def _has_video(self, path, strict=False):
        ffprobe = find_ffprobe(self.ffmpeg_path)
        if not ffprobe:
            return not strict
        try:
            out = subprocess.check_output(
                [ffprobe, "-v", "error", "-select_streams", "V:0",
                 "-show_entries", "stream=codec_type",
                 "-of", "default=noprint_wrappers=1:nokey=1", path],
                stderr=subprocess.DEVNULL, text=True, timeout=20,
                creationflags=SUBPROCESS_FLAGS)
            return "video" in out
        except Exception:
            return not strict

    def _get_duration(self, path):
        ffprobe = find_ffprobe(self.ffmpeg_path)
        if not ffprobe:
            return None
        try:
            out = subprocess.check_output(
                [ffprobe, "-v", "error", "-show_entries", "format=duration",
                 "-of", "default=noprint_wrappers=1:nokey=1", path],
                stderr=subprocess.DEVNULL, text=True,
                creationflags=SUBPROCESS_FLAGS)
            return float(out.strip())
        except Exception:
            return None

    def _export_local(self, n, src, total):
        # Reserve a new destination. Never delete or overwrite the user's original.
        original = Path(src)
        if not original.is_file() or not original.stat().st_size:
            raise OSError("Fichier local absent ou vide.")
        mode = self.transcode_mode
        if mode == "none":
            MediaProgress(self._emit, n, total).report("Copie du fichier")
        if mode == "none" and original.parent.resolve() == Path(self.output_dir).resolve():
            self._emit("log", f"[{n}/{total}] ✓ {original.name} est déjà dans le dossier.")
            return True
        ext = {"none": original.suffix, "prores": "_prores.mov", "mp4": "_premiere.mp4"}[mode]
        stem = shorten_name(original.stem)
        for k in range(1000):
            suffix = f" ({k})" if k else ""
            dest = Path(self.output_dir) / f"{stem}{suffix}{ext}"
            try:
                dest.touch(exist_ok=False)
                break
            except FileExistsError:
                continue
        else:
            raise FileExistsError("Aucun nom de fichier disponible.")
        try:
            if mode == "none":
                shutil.copyfile(src, dest)
                self._emit("log", f"[{n}/{total}] ✓ {dest.name}")
            elif not self._transcode(n, src, total, mode, local_target=str(dest)):
                dest.unlink(missing_ok=True)
                return False
            return True
        except OSError:
            dest.unlink(missing_ok=True)
            raise

    def _transcode(self, n, src, total, mode=DEFAULT_TRANSCODE_MODE, final_name=None, local_target=None, progress=None):
        # A local import starts directly at conversion, with no transfer to count.
        progress = progress or MediaProgress(self._emit, n, total)
        start = progress.download_share if progress.download_share < 1 else 0
        stage = "Conversion ProRes" if mode == "prores" else "Conversion MP4"
        progress.report(stage, start)
        folder = os.path.dirname(src)
        base   = os.path.splitext(src)[0]
        if mode == "prores":
            dst = (base + "_prores" + PRORES_EXT) if src.endswith(PRORES_EXT) else (base + PRORES_EXT)
            if final_name:
                dst = os.path.join(folder, final_name + PRORES_EXT)
            dst = local_target or dst
            self._emit("log", f"[{n}/{total}] ProRes 422 LT → {os.path.basename(dst)}")
            cmd = [self.ffmpeg_path, "-y", "-i", src,
                   "-c:v", "prores_ks", "-profile:v", PRORES_PROFILE,
                   "-vendor", "apl0", "-bits_per_mb", "8000", "-pix_fmt", "yuv422p10le",
                   "-c:a", "pcm_s24le", dst]
        else:
            dst = base + "_premiere.mp4" if src.endswith(".mp4") else base + ".mp4"
            if final_name:
                dst = os.path.join(folder, final_name + ".mp4")
            dst = local_target or dst
            self._emit("log", f"[{n}/{total}] MP4 H.264 → {os.path.basename(dst)}")
            cmd = [self.ffmpeg_path, "-y", "-i", src,
                   "-c:v", "libx264", "-preset", "slow", "-crf", "18",
                   "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "320k",
                   "-movflags", "+faststart", dst]

        if os.path.abspath(src) == os.path.abspath(dst):
            tmp = src + ".tmp_tc" + os.path.splitext(dst)[1]
            cmd[-1] = tmp
        else:
            tmp = None

        duration = self._get_duration(src)
        cmd[1:1] = ["-nostats", "-loglevel", "error", "-progress", "pipe:2"]
        try:
            proc = subprocess.Popen(cmd, stderr=subprocess.PIPE,
                                    text=True, errors="replace", bufsize=1,
                                    creationflags=SUBPROCESS_FLAGS)
            for line in proc.stderr:
                key, _, value = line.strip().partition("=")
                if key == "out_time_us" and value.isdigit():
                    elapsed = int(value) / 1e6
                    if duration and duration > 0:
                        detail = f"{fmt_dur(elapsed) or '0:00'} / {fmt_dur(duration)}"
                        progress.report(stage, start + (1 - start) * elapsed / duration, detail)
                    else:
                        progress.report(stage, detail=fmt_dur(elapsed))
            proc.wait()
            if proc.returncode == 0:
                if not os.path.isfile(tmp or dst) or not os.path.getsize(tmp or dst):
                    self._emit("log", f"[{n}/{total}] ✗ Fichier converti absent ou vide.")
                    return False
                if tmp:
                    os.replace(tmp, dst)
                self._last_file = dst
                if not local_target and os.path.abspath(src) != os.path.abspath(dst):
                    if not remove_with_retry(src):
                        self._emit("log", f"[{n}/{total}] ⚠️  Fichier source non supprimé (verrouillé) : {os.path.basename(src)}")
                lbl = "ProRes 422 LT" if mode == "prores" else "MP4 Premiere"
                self._emit("log", f"[{n}/{total}] ✓ {lbl} : {os.path.basename(dst)}")
                return True
            else:
                self._emit("log", f"[{n}/{total}] ✗ ffmpeg erreur {proc.returncode}")
        except FileNotFoundError:
            self._emit("log", "✗ ffmpeg introuvable.")
        return False

    def _build_name(self, row):
        def s(v):
            if v is None: return ""
            if hasattr(v, "strftime"): v = v.strftime("%Y-%m-%d")
            return re.sub(r'[\\/:*?"<>|]', "-", str(v).strip())
        return shorten_name(f"{s(row.get('key'))}_{s(row.get('publication_localdate'))}_"
                            f"{s(row.get('description_short'))}", XLSX_NAME_MAX_BYTES)

    def _run_named(self, n, url, custom_name, total):
        self._last_file = None
        is_audio = self.xlsx_quality == "bestaudio/best"
        convert = self.transcode_mode != "none" and not is_audio
        progress = MediaProgress(self._emit, n, total, convert)
        progress.report("Préparation")
        try:
            # "%" in a description must not be read as a yt-dlp template field
            out  = os.path.join(self.output_dir, custom_name.replace("%", "%%") + ".%(ext)s")
            pp   = [{"key": "FFmpegExtractAudio", "preferredcodec": "mp3",
                     "preferredquality": "192"}] if is_audio else []
            opts = {
                "format": self.xlsx_quality, "outtmpl": out, "postprocessors": pp,
                "progress_hooks":      [progress.download],
                "postprocessor_hooks": [lambda d: self._pp_hook(d, progress)],
                "quiet": True, "no_warnings": False,
                "merge_output_format": "mp4", "restrictfilenames": False,
            }
            if self.ffmpeg_path:
                opts["ffmpeg_location"] = os.path.dirname(self.ffmpeg_path)
            if media_site(url) == "YouTube":
                opts.update(self._cookie_opts())
                opts["remote_components"] = ["ejs:github"]
            if not is_audio and media_site(url) in ("TikTok", "YouTube"):
                opts["match_filter"] = require_video
            self._emit("log", f"[{n}/{total}] {url[:70]}")
            return self._download_file(url, opts, progress, convert, final_name=custom_name)
        except Exception as e:
            self._emit("log", f"[{n}/{total}] ✗  {e}")
            return False


if __name__ == "__main__":
    if install_pending_update_on_startup():
        sys.exit(0)

    api = Api()
    html_path = resource_path("app.html")
    icon_path = resource_path("icon.icns")

    # Convert to a proper file:// URI (handles Windows drive letters & backslashes)
    from pathlib import Path
    html_uri = Path(html_path).as_uri()

    window = webview.create_window(
        "Gandalf OSINT",
        html_path,
        js_api=api,
        width=960,
        height=880,
        min_size=(700, 600),
        background_color="#0a0a0d",
    )
    api._window = window
    webview.start()
