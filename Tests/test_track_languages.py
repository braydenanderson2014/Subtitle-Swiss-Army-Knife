import shutil
import struct
import subprocess
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

import subtitle_tool
from subtitle_tool import SubtitleProcessor


class TrackLanguageTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.video = self.root / "video.mkv"
        self.video.touch()
        self.processor = SubtitleProcessor(temp_workspace_dir=str(self.root))

    @unittest.skipUnless(subtitle_tool.pysubs2, "pysubs2 unavailable")
    def test_generated_subtitle_provenance_matches_chosen_content(self):
        segments = [{"start": 0.0, "end": 1.0, "text": "Hello"}]
        cases = [
            ([], "", False, None, "openai-whisper", True, "transcription:openai-whisper"),
            ([], "", False, None, "text-to-timestamps", True, "transcription:text-to-timestamps"),
            (segments, "ocr", False, None, "openai-whisper", False, "script:ocr"),
            (segments, "ocr", True, "generated:openai-whisper", "openai-whisper", True,
             "transcription:openai-whisper"),
        ]
        for script, source, compare, chosen, backend, expected_ai, expected_source in cases:
            with self.subTest(source=expected_source):
                output = self.video.with_suffix(".srt")
                if output.exists():
                    output.unlink()
                with patch.object(self.processor, "_resolve_transcription_backend",
                                  return_value=(backend, "test")), \
                     patch.object(self.processor, "_build_script_segments_from_existing_subtitles",
                                  return_value=(script, source, None)), \
                     patch.object(self.processor, "_transcribe_with_backend", return_value=(segments, "")), \
                     patch.object(self.processor, "_choose_better_segment_source",
                                  return_value=(segments, chosen)):
                    result = self.processor.generate_subtitles([], False, [str(self.video)],
                                                               compare_existing_with_generated=compare)
                self.assertEqual(result.processed, 1)
                self.assertEqual(result.details[0]["ai_generated"], expected_ai)
                self.assertEqual(result.details[0]["generation_source"], expected_source)

    @unittest.skipUnless(subtitle_tool.pysubs2, "pysubs2 unavailable")
    def test_english_translation_uses_supported_local_backend_not_existing_script(self):
        segments = [{"start": 0.0, "end": 1.0, "text": "Hello"}]
        with patch.object(self.processor, "_detect_installed_transcription_backends",
                          return_value={"whisperx", "stable-ts"}), \
             patch.object(self.processor, "_build_script_segments_from_existing_subtitles") as script, \
             patch.object(self.processor, "_translate_to_english_with_backend",
                          return_value=(segments, "en")) as translate:
            result = self.processor.generate_subtitles([], False, [str(self.video)], translate_to_english=True)
        script.assert_not_called()
        self.assertEqual(translate.call_args.kwargs["backend"], "stable-ts")
        self.assertEqual(result.processed, 1)
        self.assertEqual(result.details[0]["generation_source"], "translation:stable-ts")
        self.assertTrue(result.details[0]["ai_generated"])
        self.assertEqual(result.details[0]["language"], "en")
        self.assertIn("Hello", self.video.with_suffix(".srt").read_text(encoding="utf-8-sig"))

    @unittest.skipUnless(subtitle_tool.pysubs2, "pysubs2 unavailable")
    def test_english_translation_fails_when_backend_is_unavailable_or_not_english(self):
        with patch.object(self.processor, "_detect_installed_transcription_backends", return_value={"whisperx"}):
            unavailable = self.processor.generate_subtitles([], False, [str(self.video)], translate_to_english=True)
        self.assertEqual(unavailable.failed, 1)
        self.assertIn("no supported local English translation", unavailable.details[0]["reason"])
        with patch.object(self.processor, "_detect_installed_transcription_backends", return_value={"openai-whisper"}), \
             patch.object(self.processor, "_translate_to_english_with_backend",
                          return_value=([{"start": 0.0, "end": 1.0, "text": "Hola"}], "es")):
            wrong_language = self.processor.generate_subtitles([], False, [str(self.video)], translate_to_english=True)
        self.assertEqual(wrong_language.failed, 1)
        self.assertIn("did not report English", wrong_language.details[0]["reason"])
        self.assertFalse(self.video.with_suffix(".srt").exists())

    def test_audio_und_is_detected_but_known_language_is_preserved(self):
        audio = [
            {"index": 0, "tags": {"language": "und"}},
            {"index": 1, "tags": {"language": "spa"}},
            {"index": 2, "tags": {}},
        ]
        whisper = Mock()
        with patch.object(subtitle_tool, "whisper", whisper), \
             patch.object(self.processor, "_probe_audio_streams", return_value=audio), \
             patch.object(self.processor, "_probe_media_duration_seconds", return_value=30), \
             patch.object(self.processor, "_detect_language_for_audio_stream",
                          side_effect=[("eng", 0.93, 2), ("fra", 0.6, 1)]) as detect:
            result = self.processor.detect_and_tag_audio_languages(
                [], False, [str(self.video)], detect_only=True, min_confidence=0.8)
        entries = result.details[0]["detected_streams"]
        self.assertEqual([(item["stream_index"], item["language"]) for item in entries],
                         [(0, "eng"), (2, "unknown")])
        self.assertEqual(detect.call_count, 2)

    def test_audio_confidence_retains_the_sample_probability(self):
        with patch.object(self.processor, "_extract_audio_sample", return_value=True), \
             patch.object(self.processor, "_detect_language_from_audio_sample", return_value=("eng", 0.62)):
            language, confidence, samples = self.processor._detect_language_for_audio_stream(
                Mock(), self.video, 0, "snippets", 1, 5, duration_seconds=10)
        self.assertEqual((language, samples), ("eng", 1))
        self.assertAlmostEqual(confidence, 0.62)

    def test_image_subtitle_tries_three_distinct_batches_and_reports_failure(self):
        streams = [{"index": 4, "codec_name": "hdmv_pgs_subtitle", "tags": {"language": "unknown"}},
                   {"index": 5, "codec_name": "subrip", "tags": {"language": "eng"}}]
        with patch.object(self.processor, "_probe_subtitle_streams", return_value=streams), \
             patch.object(self.processor, "_probe_media_duration_seconds", return_value=100), \
             patch.object(self.processor, "_subtitle_ocr_batch", return_value="") as ocr, \
             patch.object(self.processor, "_detect_subtitle_text_language", return_value=("", 0.0)):
            result = self.processor.detect_subtitle_languages([], False, [str(self.video)])
        self.assertEqual([call.args[2] for call in ocr.call_args_list], [47.5, 22.5, 72.5])
        entries = result.details[0]["detected_streams"]
        self.assertEqual(len(entries), 1)
        self.assertEqual(entries[0]["language"], "unknown")
        self.assertIn("reliable", entries[0]["reason"])

    def test_ocr_stitches_frames_from_selected_track(self):
        if subtitle_tool.Image is None:
            self.skipTest("Pillow unavailable")
        def run(command, **kwargs):
            self.assertIn("[blank][0:s:2]overlay", command[command.index("-filter_complex") + 1])
            for index in range(3):
                image = subtitle_tool.Image.new("RGB", (20, 10), "black")
                image.save(self.root / f"frame_{index:03d}.png")
                image.close()
            return SimpleNamespace(returncode=0, stderr="")
        ocr = Mock()
        ocr.get_languages.return_value = ["eng", "spa"]
        ocr.image_to_string.side_effect = lambda image, **kwargs: f"{image.width}x{image.height}"
        with patch.object(subtitle_tool, "pytesseract", ocr), \
             patch.object(self.processor, "_prepare_tesseract"), \
             patch.object(self.processor, "_run_command", side_effect=run):
            self.assertEqual(self.processor._subtitle_ocr_batch(self.video, 2, 20, self.root), "20x30")
        self.assertEqual(ocr.image_to_string.call_args.kwargs["lang"], "eng+spa")
        self.assertEqual(list(self.root.glob("frame_*.png")), [])

    @unittest.skipUnless(shutil.which("ffmpeg") and subtitle_tool.Image, "FFmpeg or Pillow unavailable")
    def test_real_bitmap_subtitles_are_rendered_on_black_for_ocr(self):
        def segment(seconds, kind, data):
            timestamp = int(seconds * 90000)
            return b"PG" + struct.pack(">IIBH", timestamp, timestamp, kind, len(data)) + data
        from PIL import ImageDraw, ImageFont
        width, height = 600, 70
        image = subtitle_tool.Image.new("1", (width, height), 0)
        try:
            font = ImageFont.truetype("arial.ttf", 24)
        except OSError:
            font = ImageFont.load_default()
        ImageDraw.Draw(image).text((5, 5), "This is the story of the people who live in this house",
                                   font=font, fill=1)
        bitmap = bytearray()
        for y in range(height):
            x = 0
            while x < width:
                if image.getpixel((x, y)):
                    bitmap.append(1)
                    x += 1
                else:
                    count = 0
                    while x < width and not image.getpixel((x, y)):
                        x += 1
                        count += 1
                    bitmap.extend([0, count] if count < 64 else [0, 0x40 + (count >> 8), count & 255])
            bitmap.extend([0, 0])
        image.close()
        composition = (struct.pack(">HHBHBBBB", 640, 200, 0x10, 0, 0x80, 0, 0, 1)
                       + struct.pack(">HBBHH", 0, 0, 0, 20, 110))
        window = struct.pack(">BBHHHH", 1, 0, 0, 0, 640, 200)
        palette = bytes([0, 0, 0, 16, 128, 128, 0, 1, 235, 128, 128, 255])
        obj = (struct.pack(">HBB", 0, 0, 0xc0) + (len(bitmap) + 4).to_bytes(3, "big")
               + struct.pack(">HH", width, height) + bitmap)
        clear = struct.pack(">HHBHBBBB", 640, 200, 0x10, 1, 0, 0, 0, 0)
        bitmap_file = self.root / "sample.sup"
        bitmap_file.write_bytes(
            segment(.5, 0x16, composition) + segment(.5, 0x17, window) +
            segment(.5, 0x14, palette) + segment(.5, 0x15, obj) + segment(.5, 0x80, b"") +
            segment(4, 0x16, clear) + segment(4, 0x80, b""))
        self.video.unlink()
        subprocess.run([shutil.which("ffmpeg"), "-v", "error", "-f", "lavfi", "-i",
                        "color=blue:size=640x200:rate=5", "-f", "sup", "-i", str(bitmap_file),
                        "-t", "5", "-map", "0:v", "-map", "1:s", "-c:v", "mpeg4",
                        "-c:s", "copy", str(self.video)], check=True, timeout=60)
        ocr = Mock()
        ocr.get_languages.return_value = ["eng"]
        def inspect_image(image, **kwargs):
            self.assertEqual(image.getpixel((0, 0)), (0, 0, 0))
            self.assertIsNotNone(image.getbbox())
            return "visible subtitle"
        ocr.image_to_string.side_effect = inspect_image
        with patch.object(subtitle_tool, "pytesseract", ocr), patch.object(self.processor, "_prepare_tesseract"):
            text = self.processor._subtitle_ocr_batch(self.video, 0, 2, self.root)
        self.assertEqual(text, "visible subtitle")
        tesseract = shutil.which("tesseract") or Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe").is_file()
        if tesseract and subtitle_tool.pytesseract and subtitle_tool.detect_langs:
            result = self.processor.detect_subtitle_languages([], False, [str(self.video)])
            self.assertEqual(result.details[0]["detected_streams"][0]["language"], "eng")

    @unittest.skipUnless(shutil.which("ffmpeg") and shutil.which("ffprobe")
                         and subtitle_tool.pysubs2 and subtitle_tool.detect_langs, "Subtitle test dependencies unavailable")
    def test_text_track_detected_from_real_embedded_subtitles(self):
        subtitle = self.root / "english.srt"
        subtitle.write_text(
            "1\n00:00:00,000 --> 00:00:01,500\n"
            "This is the story of the people who live in this house and everything they know about the world.\n\n",
            encoding="utf-8")
        self.video.unlink()
        subprocess.run([shutil.which("ffmpeg"), "-v", "error", "-f", "lavfi", "-i",
                        "testsrc2=size=128x72:rate=5", "-i", str(subtitle), "-t", "2",
                        "-map", "0:v", "-map", "1:s", "-c:v", "mpeg4", "-c:s", "srt", str(self.video)],
                       check=True, timeout=60)
        result = self.processor.detect_subtitle_languages([], False, [str(self.video)])
        self.assertEqual(result.details[0]["detected_streams"][0]["language"], "eng")


if __name__ == "__main__":
    unittest.main()
