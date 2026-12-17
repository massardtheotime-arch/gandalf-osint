"""Weekly health check: runs the app's real analyse+download code path on a
set of sample URLs (one per source) and reports pass/fail per source.

Usage: python3 tools/health_check.py [--cookies chrome|firefox|safari]
With --cookies, also checks that the browser's cookies can be read (macOS
privacy access, keychain key, decryption) and runs one analysis with them,
like the app's "Utiliser Chrome" option.
Exit code 0 = everything passed, 1 = at least one source failed.
"""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import downloader_app as app  # noqa: E402

SAMPLES = [
    ("TikTok", "https://www.tiktok.com/@itamar_ben_gvir/video/7568955923486477576"),
    ("YouTube", "https://youtu.be/NFnTWw83ae8?si=40IfevzUEFd_qlwD"),
    ("X", "https://x.com/FabulasGuy/status/2092611204309229929"),
    ("Facebook", "https://www.facebook.com/share/r/1DRSnBUVdk/"),
    ("Instagram post", "https://www.instagram.com/p/DciTNggDWZX"),
    ("Instagram reel", "https://www.instagram.com/reels/DcpT69wAGXH/"),
    ("Instagram carousel", "https://www.instagram.com/p/DbTUIqOjAWb/"),
    ("TikTok vertical", "https://www.tiktok.com/@litte_nature/video/7612341541704666390"),
    ("Telegram", "https://t.me/wetruegun/323"),
]
COOKIE_SAMPLE = "https://www.instagram.com/p/DciTNggDWZX"

# Runs in a child process so a keychain prompt nobody answers can't hang the check.
_READ_COOKIES = """
import sys, yt_dlp.cookies as c
jar = c.extract_cookies_from_browser(sys.argv[1])
print(len(jar), sum(1 for k in jar if 'instagram.com' in k.domain))
"""


def verify_output(api, info, expect_photos=False):
    path = Path(api._last_file) if api._last_file else None
    if not path or not path.is_file() or not path.stat().st_size or path.suffix in (".part", ".ytdl"):
        raise ValueError("fichier final absent ou incomplet")
    if expect_photos:
        from PIL import Image
        with Image.open(path) as image:
            image.verify()
    elif info.formats[info.sel]["badge"] != "VIDÉO" or not api._has_video(str(path), strict=True):
        raise ValueError("piste vidéo absente ou illisible (vérifier ffprobe)")
    return path


def check(label, url, browser=""):
    out = tempfile.mkdtemp(prefix="gandalf-health-")
    try:
        api = app.Api()
        api.cookies_browser = browser
        api.output_dir = out
        api.transcode_mode = "none"
        api._fetch_all([url])
        if not api._video_infos:
            if any(info and info.formats and info.formats[0]["audio"]
                   for _, info in api._unavailable):
                return False, "audio seul, aucune piste vidéo"
            return False, "analyse: aucun résultat"
        total = len(api._video_infos)
        files = set()
        for n, info in enumerate(api._video_infos, 1):
            api._run(n, info, total)
            files.add(verify_output(api, info, expect_photos=label == "Instagram carousel"))
        if len(files) != total or set(Path(out).iterdir()) != files:
            return False, f"{len(files)} fichier(s) pour {total} élément(s)"
        return True, f"{len(files)} fichier(s)"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"
    finally:
        shutil.rmtree(out, ignore_errors=True)


def check_cookie_read(browser):
    problem = app.browser_cookie_access_problem(browser)
    if problem:
        return False, problem[0]
    try:
        r = subprocess.run([sys.executable, "-c", _READ_COOKIES, browser],
                           capture_output=True, text=True, timeout=90)
    except subprocess.TimeoutExpired:
        return False, "lecture bloquée : une fenêtre du trousseau macOS attend probablement une réponse"
    errors = [l for l in r.stderr.splitlines() if "ERROR" in l or "failed" in l.lower()]
    if r.returncode or not r.stdout.strip():
        return False, (errors or r.stderr.strip().splitlines() or ["erreur inconnue"])[-1]
    total, insta = map(int, r.stdout.split()[-2:])
    if total == 0 or errors:
        return False, f"{total} cookie(s) lus ; {(errors or ['aucun cookie'])[-1]}"
    note = "" if insta else " (aucun cookie Instagram : pas connecté à Instagram dans ce navigateur ?)"
    return True, f"{total} cookies lus, dont {insta} Instagram{note}"


def main():
    import yt_dlp
    print(f"yt-dlp {yt_dlp.version.__version__}\n")
    failed = 0
    for label, url in SAMPLES:
        ok, detail = check(label, url)
        failed += not ok
        print(f"{'OK  ' if ok else 'FAIL'}  {label}: {detail}")
    total = len(SAMPLES)
    if "--cookies" in sys.argv:
        idx = sys.argv.index("--cookies") + 1
        browser = sys.argv[idx] if idx < len(sys.argv) else "chrome"
        name = app.BROWSER_NAMES.get(browser, browser)
        steps = [(f"Cookies {name} (lecture)", lambda: check_cookie_read(browser))]
        steps.append((f"Cookies {name} (analyse Instagram)", lambda: check("", COOKIE_SAMPLE, browser)))
        for label, run in steps:
            ok, detail = run()
            total += 1
            failed += not ok
            print(f"{'OK  ' if ok else 'FAIL'}  {label}: {detail}")
            if not ok:
                break
    print(f"\n{total - failed}/{total} OK")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
