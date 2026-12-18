import contextlib
import io
import json
import unittest
from unittest.mock import Mock, patch

from subtitle_tool import build_parser, run_cli_action


class CliTests(unittest.TestCase):
    methods = {
        "scan": "scan_videos",
        "remove": "remove_embedded_subtitles",
        "include": "include_subtitles",
        "extract": "extract_embedded_subtitles",
        "tag-audio-language": "detect_and_tag_audio_languages",
        "sync-subtitles": "sync_subtitles",
    }

    def invoke(self, mode, options, failed=0, dependencies=True, error=None):
        processor = Mock()
        processor.check_dependencies.return_value = {
            "ffmpeg_found": dependencies,
            "ffprobe_found": dependencies,
        }
        summary = Mock(failed=failed)
        summary.to_dict.return_value = {"action": mode, "failed": failed}

        def operation(*args, **kwargs):
            processor.log_callback("operation log")
            print("third-party output")
            if error is not None:
                raise error
            return [] if mode == "scan" else summary

        getattr(processor, self.methods[mode]).side_effect = operation

        def factory(**kwargs):
            processor.log_callback = kwargs["log_callback"]
            print("constructor output")
            return processor

        args = build_parser().parse_args([mode, *options])
        stdout, stderr = io.StringIO(), io.StringIO()
        with patch("subtitle_tool.SubtitleProcessor", side_effect=factory):
            with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
                code = run_cli_action(args)
        return code, stdout.getvalue(), stderr.getvalue(), processor

    def test_targets_and_json_for_every_mode(self):
        selections = [
            (["--file", "Movie.mkv"], [], ["Movie.mkv"]),
            (["--files", "Movie.mkv", "Other.mkv"], [], ["Movie.mkv", "Other.mkv"]),
            (["--folders", "Videos"], ["Videos"], []),
            (["--file", "Movie.mkv", "--files", "Other.mkv"], [], ["Movie.mkv", "Other.mkv"]),
        ]
        for mode, method in self.methods.items():
            for options, folders, files in selections:
                for failed in (0, 1):
                    with self.subTest(mode=mode, options=options, failed=failed):
                        code, stdout, stderr, processor = self.invoke(mode, [*options, "--json"], failed=failed)
                        self.assertEqual(code, 0 if mode == "scan" else failed)
                        self.assertEqual(json.loads(stdout)["action"], mode)
                        self.assertIn("[log] operation log", stderr)
                        self.assertIn("third-party output", stderr)
                        self.assertIn("constructor output", stderr)
                        called = getattr(processor, method).call_args
                        self.assertEqual(called.kwargs["target_files"], files)
                        self.assertEqual(called.args[0] if mode == "scan" else called.kwargs["folders"], folders)

    def test_json_errors(self):
        for dependencies, error, expected in [(False, None, 2), (True, RuntimeError("test failure"), 1)]:
            with self.subTest(dependencies=dependencies, error=error):
                code, stdout, stderr, _ = self.invoke(
                    "scan", ["--file", "Movie.mkv", "--json"], dependencies=dependencies, error=error
                )
                self.assertEqual(code, expected)
                self.assertTrue(json.loads(stdout)["error"])
                self.assertTrue(stderr)

    def test_human_logs_stay_on_stdout(self):
        code, stdout, _, _ = self.invoke("scan", ["--file", "Movie.mkv"])
        self.assertEqual(code, 0)
        self.assertIn("[log] operation log", stdout)

    def test_target_selection_is_required(self):
        for mode in self.methods:
            for options in ([], ["--files"], ["--folders", "Videos", "--files", "Movie.mkv"]):
                with self.subTest(mode=mode, options=options):
                    with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as caught:
                        build_parser().parse_args([mode, *options])
                    self.assertEqual(caught.exception.code, 2)


if __name__ == "__main__":
    unittest.main()