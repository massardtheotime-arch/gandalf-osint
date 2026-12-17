"""Offline regression tests for the media list, downloads and weekly checks."""
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, call, patch

from tools.health_check import app, verify_output


TIKTOK = "https://www.tiktok.com/@user/video/123"
TELEGRAM = "https://t.me/channel/123"
AUDIO = {"ext": "mp3", "vcodec": "none", "acodec": "mp3"}


class ProgressTests(unittest.TestCase):
    def setUp(self):
        self.events = []
        self.clock = self.enterContext(patch.object(app.time, "monotonic", side_effect=range(100)))

    def emit(self, event, data):
        self.assertEqual(event, "progress")
        self.events.append(data)

    def test_global_percent_includes_completed_items_and_optional_conversion(self):
        state = {"status": "downloading", "downloaded_bytes": 50, "total_bytes": 100,
                 "speed": 2_500_000, "eta": 78}
        app.MediaProgress(self.emit, 2, 2).download(state)
        self.assertEqual(self.events[-1]["percent"], 75)
        self.assertIn("2,5 Mo/s", self.events[-1]["detail"])
        self.assertIn("1:18", self.events[-1]["detail"])
        progress = app.MediaProgress(self.emit, 2, 2, convert=True)
        progress.download(state)
        progress.download({"status": "finished"})
        self.assertEqual([e["percent"] for e in self.events[1:]], [67, 85])
        self.assertEqual(self.events[-1]["index"], 2)

    def test_separate_tracks_and_changing_size_estimate_do_not_rewind(self):
        progress = app.MediaProgress(self.emit, 1, 1)
        state = {"status": "downloading", "downloaded_bytes": 50, "total_bytes_estimate": 100,
                 "info_dict": {"acodec": "none", "vcodec": "avc1"}}
        progress.download(state)
        progress.download(dict(state, total_bytes_estimate=150))
        progress.download(dict(state, status="finished"))
        progress.download(dict(state, info_dict=AUDIO))
        progress.download({"status": "finished", "info_dict": AUDIO})
        self.assertEqual([e["percent"] for e in self.events], [45, 45, 90, 95, 99])

    def test_unknown_size_and_fragments(self):
        progress = app.MediaProgress(self.emit, 1, 1)
        progress.download({"status": "downloading", "downloaded_bytes": 123})
        self.assertTrue(self.events[-1]["indeterminate"])
        progress.download({"status": "downloading", "fragment_count": 8, "fragment_index": 2})
        self.assertFalse(self.events[-1]["indeterminate"])
        self.assertEqual(self.events[-1]["percent"], 25)

    def test_throttle_does_not_drop_final_event(self):
        self.clock.side_effect = None
        self.clock.return_value = 10
        progress = app.MediaProgress(self.emit, 1, 1)
        for received in range(1, 101):
            progress.download({"status": "downloading", "total_bytes": 100, "downloaded_bytes": received})
        progress.download({"status": "finished"})
        self.assertEqual([e["percent"] for e in self.events], [1, 99])


class MediaQueueTests(unittest.TestCase):
    def setUp(self):
        self.api = app.Api()
        self.api._emit = Mock()
        # Run the same worker synchronously, without network or scheduling delays.
        self.enterContext(patch.object(app.threading.Thread, "start", app.threading.Thread.run))
        dl = self.enterContext(patch.object(app.yt_dlp, "YoutubeDL"))
        self.extract = dl.return_value.__enter__.return_value.extract_info
        self.video = {"formats": [{"ext": "mp4", "height": h} for h in (1080, 720)]}
        self.extract.return_value = self.video

    def test_successive_analyses_keep_order_quality_and_carousel_entries(self):
        api = self.api
        api.analyse_urls(TELEGRAM)
        api.set_quality(0, 1)
        album = "https://www.instagram.com/p/example/"
        self.extract.return_value = {"_type": "playlist", "entries": [self.video, self.video]}
        api.analyse_urls(f"{TELEGRAM}\n {album} \n{album}")
        self.assertEqual(api.analyse_urls(album), 0)
        self.assertEqual(self.extract.call_count, 2)
        self.assertEqual([(v.url, v.entry_index, v.sel) for v in api._video_infos],
                         [(TELEGRAM, None, 1), (album, 1, 0), (album, 2, 0)])
        queued = api._video_infos.copy()
        api._run = Mock(return_value=True)
        api.download_all()
        self.assertEqual([c.args[1] for c in api._run.call_args_list], queued)
        self.assertEqual(api._video_infos, queued)
        self.assertTrue(all(info.completed for info in queued))
        self.assertEqual(api.analyse_urls(TELEGRAM), 0)
        self.assertTrue(api.remove_media(0))
        self.assertEqual(api.analyse_urls(TELEGRAM), 1)
        self.assertFalse(api._video_infos[-1].completed)

    def test_completed_items_remain_visible_but_next_batch_only_downloads_new_items(self):
        api = self.api
        api._run = Mock(return_value=True)
        api.analyse_urls(TELEGRAM)
        api.set_quality(0, 1)
        api.download_all()
        first = api._video_infos[0]
        self.assertTrue(first.to_dict()["completed"])
        api.set_quality(0, 0)
        self.assertEqual(first.sel, 1)
        api._emit.reset_mock()
        api.download_all()
        api._emit.assert_not_called()
        self.assertEqual(api.analyse_urls(f"{TELEGRAM}\n{TIKTOK}"), 1)
        second = api._video_infos[1]
        api.download_all()
        self.assertEqual(api._run.call_args_list, [call(1, first, 1), call(1, second, 1)])
        api._emit.assert_any_call("download_started", 1)
        api._emit.assert_any_call("media_completed", 1)
        self.assertEqual(api._video_infos, [first, second])
        self.assertTrue(all(info.completed for info in api._video_infos))
        api.clear_results()
        self.assertFalse(api._video_infos)

    def test_mixed_batch_only_retries_failures(self):
        api = self.api
        api.analyse_urls(f"{TIKTOK}\n{TELEGRAM}\n{TIKTOK}4\n{TIKTOK}5")
        a, b, c, d = api._video_infos
        api.set_quality(1, 1)
        api._run = Mock(side_effect=[True, False, True, OSError("test")])
        api.download_all()
        self.assertEqual(api._run.call_args_list, [call(1, a, 4), call(2, b, 4), call(3, c, 4), call(4, d, 4)])
        self.assertEqual(api._video_infos, [a, b, c, d])
        self.assertEqual([i.completed for i in api._video_infos], [True, False, True, False])
        self.assertEqual(b.sel, 1)
        completed = [c.args[1] for c in api._emit.call_args_list if c.args[0] == "media_completed"]
        self.assertEqual(completed, [0, 2])
        api.remove_media(0)
        api._emit.reset_mock()
        api._run = Mock(return_value=True)
        api.download_all()
        self.assertEqual(api._run.call_args_list, [call(1, b, 2), call(2, d, 2)])
        self.assertEqual([c.args[1] for c in api._emit.call_args_list if c.args[0] == "media_completed"], [0, 2])
        self.assertTrue(all(i.completed for i in api._video_infos))
        self.assertEqual(api._video_infos, [b, c, d])

    def test_album_retries_one_entry_even_if_the_other_has_the_same_link(self):
        api = self.api
        self.extract.return_value = {"_type": "playlist", "entries": [self.video, self.video]}
        api.analyse_urls("https://www.instagram.com/p/example/")
        first, second = api._video_infos
        api._run = Mock(side_effect=[True, False, True])
        api.download_all()
        api.download_all()
        self.assertEqual(api._run.call_args_list, [call(1, first, 2), call(2, second, 2), call(1, second, 1)])
        self.assertTrue(first.completed and second.completed)

    def test_downloaded_source_does_not_count_as_success_if_conversion_fails(self):
        api = self.api
        api.analyse_urls(TELEGRAM)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "source.mp4"
            path.write_bytes(b"original")
            def download(urls):
                api._last_file = str(path)
                return 0
            app.yt_dlp.YoutubeDL.return_value.__enter__.return_value.download.side_effect = download
            with patch.object(api, "_has_video", return_value=True), patch.object(api, "_transcode", return_value=False):
                api.download_all()
            self.assertEqual(len(api._video_infos), 1)
            self.assertFalse(api._video_infos[0].completed)
            self.assertEqual(path.read_bytes(), b"original")
            api.transcode_mode = "none"
            api.download_all()
            self.assertTrue(api._video_infos[0].completed)
            self.assertEqual(path.read_bytes(), b"original")

    def test_xlsx_and_manual_lists_are_independent(self):
        api = self.api
        api.analyse_urls(TELEGRAM)
        first = api._video_infos[0]
        rows = [{"link": TIKTOK, "key": str(n)} for n in range(3)]
        api._xlsx_rows = rows.copy()
        api._run_named = Mock(side_effect=[True, False, True])
        api.download_xlsx()
        self.assertEqual(api._xlsx_rows, [rows[1]])
        self.assertEqual(api._video_infos, [first])
        api._emit.assert_has_calls([call("xlsx_remaining", {"count": 2, "youtube": False}),
                                    call("xlsx_remaining", {"count": 1, "youtube": False})])
        api._run_named = Mock(return_value=True)
        api.download_xlsx()
        api._emit.assert_any_call("xlsx_remaining", {"count": 0, "youtube": False})
        self.assertFalse(api._xlsx_rows)
        self.assertEqual(api._video_infos, [first])

    def test_failure_and_retry_leave_other_media_intact(self):
        api = self.api
        api.analyse_urls(TELEGRAM)
        first = api._video_infos[0]
        with patch.object(app, "browser_cookie_access_problem", return_value=("Accès refusé", True)):
            api.analyse_urls(TIKTOK)
        api._emit.assert_any_call("analyse_done", 1)
        self.extract.return_value = None
        api.analyse_urls(TIKTOK)
        self.assertEqual(api._video_infos, [first])
        self.extract.return_value = self.video
        api.analyse_urls(TIKTOK)
        api._emit.assert_any_call("media_retry", 0)
        self.assertIsNone(api.resolve_media(0, audio=True))
        self.assertIs(api._video_infos[0], first)
        self.assertEqual(api._video_infos[1].url, TIKTOK)

    def test_removing_and_clearing_allow_readding_and_protect_busy_queue(self):
        api = self.api
        api.analyse_urls(f"{TIKTOK}\n{TELEGRAM}")
        for flag in ("running", "analysing"):
            setattr(api, flag, True)
            self.assertFalse(api.remove_media(0))
            self.assertFalse(api.clear_results())
            setattr(api, flag, False)
        self.assertFalse(api.remove_media(-1))
        self.assertTrue(api.remove_media(0))
        api.set_quality(0, 1)
        api.analyse_urls(TIKTOK)
        self.assertEqual([(v.url, v.sel) for v in api._video_infos], [(TELEGRAM, 1), (TIKTOK, 0)])
        api._missing_media(TIKTOK + "0")
        self.assertTrue(api.clear_results())
        self.assertFalse(api._unavailable)
        self.assertFalse(api._video_infos)
        api.analyse_urls(TELEGRAM)
        self.assertEqual([v.url for v in api._video_infos], [TELEGRAM])


class YouTubePacingTests(unittest.TestCase):
    def setUp(self):
        self.api = app.Api()
        self.api._emit = Mock()
        self.api.transcode_mode = "none"
        self.now = 1000
        self.enterContext(patch.object(app.threading.Thread, "start", app.threading.Thread.run))
        self.enterContext(patch.object(app.time, "time", side_effect=lambda: self.now))
        self.enterContext(patch.object(app.time, "monotonic", side_effect=lambda: self.now))
        self.sleep = self.enterContext(patch.object(app.time, "sleep", side_effect=self.advance))
        self.delay = self.enterContext(patch.object(app.random, "randint", return_value=7))
        self.urls = ["https://youtu.be/abc", "https://www.youtube.com/watch?v=def"]
        self.video = {"formats": [{"ext": "mp4", "height": 720}]}

    def advance(self, seconds):
        self.now += seconds

    def test_delay_is_between_downloads_even_across_batches(self):
        api = self.api
        api._video_infos = [app.VideoInfo(url, self.video) for url in self.urls]
        api._run = Mock(return_value=True)
        api.download_all()
        self.assertEqual(self.now, 1007)
        self.delay.assert_called_with(5, 10)
        countdown = [c.args[1]["stage"] for c in api._emit.call_args_list if c.args[0] == "progress"]
        self.assertEqual(countdown, [f"YouTube dans {s} s" for s in range(7, 0, -1)])
        self.advance(3)
        api._xlsx_rows = [{"link": TIKTOK}, {"link": self.urls[0]}]
        started = []
        api._run_named = lambda *args: started.append(self.now) or True
        api.download_xlsx()
        self.assertEqual(started, [1010, 1014])
        self.assertFalse(api._xlsx_rows)
        api.download_all()
        self.assertEqual(api._run.call_count, 2)

    def test_429_keeps_pending_media_and_finishes_other_platforms(self):
        api = self.api
        api._video_infos = [app.VideoInfo(url, self.video) for url in [*self.urls, TIKTOK]]
        with patch.object(app.yt_dlp, "YoutubeDL") as dl, tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "test.mp4"
            path.write_bytes(b"sample")
            def download(urls):
                if urls[0] == self.urls[0]:
                    dl.call_args.args[0]["logger"].error("HTTP Error 429: Too Many Requests")
                    return 1
                api._last_file = str(path)
                return 0
            handler = dl.return_value.__enter__.return_value.download
            handler.side_effect = download
            api.download_all()
            self.assertEqual(handler.call_args_list, [call([self.urls[0]]), call([TIKTOK])])
            self.assertEqual([i.completed for i in api._video_infos], [False, False, True])
            api._emit.assert_any_call("youtube_pause", 1000 + app.YOUTUBE_PAUSE_SECONDS)
            api._emit.assert_any_call("download_done", {"paused": 2})
            self.assertFalse(api.running)
            self.sleep.assert_not_called()
            api.download_all()
            self.assertEqual(handler.call_count, 2)
            self.advance(app.YOUTUBE_PAUSE_SECONDS)
            api._run = Mock(return_value=True)
            api.download_all()
            self.assertEqual([c.args[1].url for c in api._run.call_args_list], self.urls)

    def test_excel_respects_server_retry_after_and_keeps_failed_rows(self):
        api = self.api
        api._xlsx_rows = [{"link": u} for u in [*self.urls, TELEGRAM]]
        error = OSError("HTTP Error 429")
        error.status = 429
        error.response = Mock(headers={"Retry-After": "120"})
        with patch.object(app.yt_dlp, "YoutubeDL") as dl:
            dl.return_value.__enter__.return_value.download.side_effect = error
            api.download_xlsx()
            self.assertEqual(dl.call_count, 2)
        self.assertEqual(api._youtube_pause_until, 1120)
        self.assertEqual(len(api._xlsx_rows), 3)
        api._run_named = Mock(return_value=True)
        api.download_xlsx()
        self.assertEqual([r["link"] for r in api._xlsx_rows], self.urls)
        self.advance(120)
        api.download_xlsx()
        self.assertFalse(api._xlsx_rows)
        self.assertEqual(self.now, 1127)

    def test_login_or_unrelated_http_error_does_not_trigger_pause(self):
        diag = app.YouTubeDiagnostics()
        diag.warning("Sign in to confirm your age")
        self.assertFalse(self.api._check_youtube_limit(diag, OSError("HTTP Error 403")))
        self.assertFalse(self.api._check_youtube_limit(None, OSError("HTTP Error 429")))
        self.assertFalse(self.api._youtube_paused())


class YouTubeTests(unittest.TestCase):
    def test_youtube_thumbnails_and_storyboards_are_never_offered_as_photos(self):
        for url in ("https://youtu.be/89I6ep8xkRA", "https://www.youtube.com/watch?v=8l_HUPzW8tY",
                    "https://m.youtube.com/shorts/abc", "https://www.youtube-nocookie.com/embed/abc"):
            for formats in ([], [{"ext": "jpg"}], [{"ext": "mhtml", "vcodec": "none", "acodec": "none"}]):
                with self.subTest(url=url, formats=formats):
                    info = app.VideoInfo(url, {"thumbnail": "cover.jpg", "formats": formats})
                    self.assertFalse(info.formats)
        self.assertFalse(app.VideoInfo("https://example.org/video",
                                      {"extractor": "youtube", "thumbnail": "cover.jpg"}).formats)
        self.assertEqual(app.media_site("https://notyoutube.com/abc"), "")
        photo = app.VideoInfo("https://www.instagram.com/p/example/", {"thumbnail": "photo.jpg"})
        self.assertEqual(photo.formats[0]["direct_url"], "photo.jpg")

    def test_login_and_rate_limit_are_explained_and_retry_can_recover(self):
        url = "https://youtu.be/89I6ep8xkRA"
        api = app.Api()
        api._emit = Mock()
        with patch.object(app.yt_dlp, "YoutubeDL") as dl:
            extract = dl.return_value.__enter__.return_value.extract_info
            def blocked(url, download):
                logger = dl.call_args.args[0]["logger"]
                logger.warning("HTTP Error 429: Too Many Requests")
                logger.warning("Sign in to confirm you’re not a bot.")
                return {"title": "Essai", "thumbnail": "preview.jpg", "formats": []}
            extract.side_effect = blocked
            api._fetch_all([url])
            self.assertFalse(api._video_infos)
            card, = [c.args[1] for c in api._emit.call_args_list if c.args[0] == "media_unavailable"]
            self.assertIn("429", card["help"])
            self.assertIn("Cookies du navigateur", card["help"])
            self.assertEqual(card["site"], "YouTube")
            self.assertNotIn("cookiesfrombrowser", dl.call_args.args[0])
            extract.side_effect = None
            extract.return_value = {"formats": [{"vcodec": "avc1", "height": 1080}, AUDIO]}
            api._fetch_all([url])
            self.assertEqual(extract.call_count, 1)
            self.assertEqual(len(api._unavailable), 1)
            with patch.object(app.time, "time", return_value=api._youtube_pause_until + 1):
                api._fetch_all([url])
        api._emit.assert_any_call("media_retry", card["index"])
        self.assertEqual([f["label"] for f in api._video_infos[0].formats], ["1080p", "Audio MP3"])

    def test_analysis_defers_youtube_links_and_allows_unrelated_links_during_pause(self):
        api = app.Api()
        api._emit = Mock()
        with patch.object(app.yt_dlp, "YoutubeDL") as dl:
            def unavailable(url, download):
                if "youtu.be" in url:
                    dl.call_args.args[0]["logger"].error("HTTP Error 429: Too Many Requests")
                return None
            dl.return_value.__enter__.return_value.extract_info.side_effect = unavailable
            api._fetch_all(["https://youtu.be/8l_HUPzW8tY", "https://youtube.com/watch?v=abc", TIKTOK])
            self.assertEqual(dl.call_count, 2)
            self.assertNotIn("logger", dl.call_args.args[0])
        first, second, other = [c.args[1] for c in api._emit.call_args_list if c.args[0] == "media_unavailable"]
        self.assertEqual(other["site"], "TikTok")
        self.assertIn("en attente", second["message"])
        self.assertIn("429", first["message"])
        self.assertNotIn("429", second["message"])
        self.assertNotIn("connexion", second["message"])


class MediaTests(unittest.TestCase):
    def test_premiere_mp4_is_default_and_format_changes_apply_to_current_session(self):
        api = app.Api()
        self.assertEqual(api.transcode_mode, "mp4")
        for mode in ("none", "prores"):
            api.set_transcode(mode)
            self.assertEqual(api.transcode_mode, mode)
        self.assertEqual(app.Api().transcode_mode, "mp4")

    def test_tiktok_short_edge_exact_quality_and_no_duplicate_buttons(self):
        variants = [{"width": w, "height": h, "vcodec": "h264", "acodec": "aac"}
                    for w, h in [(576, 1024), (720, 1280), (720, 1280), (1080, 1920)]]
        info = app.VideoInfo(TIKTOK, {"formats": [None, AUDIO, *variants]})
        self.assertEqual([f["label"] for f in info.formats], ["1080p", "720p", "576p", "Audio MP3"])
        self.assertIn("[width=720][height=1280]", info.formats[1]["spec"])
        self.assertNotIn("1080", info.formats[1]["spec"])

    def test_telegram_without_codec_is_video(self):
        info = app.VideoInfo(TELEGRAM, {"formats": [{"ext": "mp4"}]})
        self.assertEqual([f["badge"] for f in info.formats], ["VIDÉO", "AUDIO"])

    def test_tiktok_audio_requires_explicit_choice(self):
        api = app.Api()
        raw = {"formats": [AUDIO], "thumbnail": "cover.jpg"}
        with patch.object(app.yt_dlp, "YoutubeDL") as dl:
            dl.return_value.__enter__.return_value.extract_info.return_value = raw
            api._fetch_all([TIKTOK])
        self.assertFalse(api._video_infos)
        self.assertEqual(api.resolve_media(0, audio=True)["info"]["formats"][0]["badge"], "AUDIO")
        self.assertIsNone(api.resolve_media(0, audio=True))
        with self.assertRaises(app.yt_dlp.utils.DownloadError):
            app.require_video(raw)

    def test_missing_item_does_not_shift_playlist_or_hide_next_url(self):
        api = app.Api()
        api._emit = Mock()
        embed = io.BytesIO(b'<div class="message_media_not_supported_label">Media is too big</div>')
        playlist = {"_type": "playlist", "entries": [None, {"thumbnail": "photo.jpg"}]}
        with patch.object(app.urllib.request, "urlopen", return_value=embed), \
             patch.object(app.yt_dlp, "YoutubeDL") as dl:
            dl.return_value.__enter__.return_value.extract_info.side_effect = [None, playlist]
            api._fetch_all([TELEGRAM, "https://www.instagram.com/p/example/"])
        self.assertIn("trop volumineuse", str(api._emit.call_args_list))
        self.assertEqual(len(api._video_infos), 1)
        self.assertEqual(api._video_infos[0].entry_index, 2)
        self.assertEqual(api._video_infos[0].formats[0]["direct_url"], "photo.jpg")

    def test_weekly_check_rejects_unplayable_file(self):
        api = app.Api()
        info = app.VideoInfo(TELEGRAM, {"formats": [{"ext": "mp4"}]})
        with tempfile.TemporaryDirectory() as folder:
            file = Path(folder) / "example.mp4"
            file.write_bytes(b"not a video")
            api._last_file = str(file)
            with patch.object(api, "_has_video", return_value=False):
                with self.assertRaisesRegex(ValueError, "piste vidéo"):
                    verify_output(api, info)


if __name__ == "__main__":
    unittest.main()
