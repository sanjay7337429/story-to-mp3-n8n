#!/usr/bin/env python3
"""
Excel story -> Claude translation -> ElevenLabs voice + SFX -> timestamps -> MP3

Usage examples:
    python story_to_audio.py --excel story_template.xlsx                    # English
    python story_to_audio.py --excel story_template.xlsx --lang Hindi       # translated
    python story_to_audio.py --excel story_template.xlsx --lang English Hindi Spanish
    python story_to_audio.py --excel story_template.xlsx --lang Hindi --translate-only
"""
import argparse
import hashlib
import json
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path

import requests
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pydub import AudioSegment, effects

load_dotenv()

# ----------------------------- configuration -----------------------------
ELEVEN_KEY = os.getenv("ELEVENLABS_API_KEY")
CLAUDE_MODEL = os.getenv("CLAUDE_MODEL", "claude-sonnet-5-5")
TTS_MODEL = os.getenv("ELEVEN_TTS_MODEL", "eleven_multilingual_v2")
ELEVEN_BASE = "https://api.elevenlabs.io/v1"

SFX_UNDER_NARRATION_DB = -14   # SFX volume change when it plays under narration
SFX_STANDALONE_DB = -4         # SFX volume when it plays on its own (before/after)
BEFORE_OVERLAP_MS = 500        # narration starts this early before a "before" SFX ends
FINAL_FADE_MS = 1500

CACHE_DIR = Path("cache")
OUT_DIR = Path("output")


# ----------------------------- data model -----------------------------
@dataclass
class Scene:
    number: int
    voice: str
    text: str
    sfx_prompt: str
    sfx_mode: str
    sfx_seconds: float
    pause: float
    translated: str = ""


@dataclass
class Event:
    scene: int
    kind: str          # "narration" or "sfx"
    start: float       # seconds
    end: float
    text: str = ""


# ----------------------------- reading the Excel -----------------------------
def read_story(path):
    wb = load_workbook(path, data_only=False)
    ws = wb["Story"]
    head = {str(c.value).split(" (")[0].strip().lower(): i for i, c in enumerate(ws[1])}

    def get(row, key, default=""):
        v = row[head[key]].value
        return default if v is None else v

    scenes = []
    for row in ws.iter_rows(min_row=2):
        if row[head["scene"]].value in (None, ""):
            continue
        scenes.append(Scene(
            number=int(get(row, "scene")),
            voice=str(get(row, "voice", "Narrator")).strip() or "Narrator",
            text=str(get(row, "narration")).strip(),
            sfx_prompt=str(get(row, "sfx prompt")).strip(),
            sfx_mode=(str(get(row, "sfx mode", "with")).strip().lower() or "with"),
            sfx_seconds=float(get(row, "sfx seconds", 0) or 0),
            pause=float(get(row, "pause after", 0) or 0),
        ))

    voices = {}
    for r in wb["Voices"].iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            voices[str(r[0]).strip()] = str(r[1]).strip()

    target = 120
    try:
        target = float(wb["Settings"]["B2"].value or 120)
    except Exception:
        pass
    return scenes, voices, target


# ----------------------------- Claude translation -----------------------------
def translate_scenes(scenes, language):
    """Translate narration with Claude. Results are cached on disk."""
    items = {str(s.number): s.text for s in scenes if s.text}
    key = hashlib.sha256((language + CLAUDE_MODEL + json.dumps(items, sort_keys=True)).encode()).hexdigest()[:16]
    cache_file = CACHE_DIR / f"translation_{key}.json"
    if cache_file.exists():
        result = json.loads(cache_file.read_text(encoding="utf-8"))
    else:
        import anthropic
        client = anthropic.Anthropic()  # reads ANTHROPIC_API_KEY
        system = (
            "You are a professional script translator for audio storytelling. "
            f"Translate each narration line into natural, spoken {language}. "
            "Rules: keep the meaning, tone and emotion; keep roughly the same length as the original "
            "so the audio stays near the same duration; keep proper names; write numbers as words; "
            "no stage directions, notes or quotation marks around the whole line. "
            "Return ONLY a JSON object mapping each id to its translated text."
        )
        msg = client.messages.create(
            model=CLAUDE_MODEL,
            max_tokens=4000,
            system=system,
            messages=[{"role": "user", "content": json.dumps(items, ensure_ascii=False)}],
        )
        raw = "".join(b.text for b in msg.content if b.type == "text").strip()
        raw = re.sub(r"^```(?:json)?|```$", "", raw, flags=re.MULTILINE).strip()
        result = json.loads(raw)
        missing = set(items) - set(result)
        if missing:
            raise RuntimeError(f"Claude did not return translations for scenes: {sorted(missing)}")
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        cache_file.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    for s in scenes:
        s.translated = result.get(str(s.number), "") if s.text else ""


# ----------------------------- ElevenLabs -----------------------------
def _post_with_retry(url, **kwargs):
    for attempt in range(4):
        r = requests.post(url, timeout=120, **kwargs)
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(2 * (attempt + 1))
            continue
        if not r.ok:
            raise RuntimeError(f"ElevenLabs error {r.status_code}: {r.text[:300]}")
        return r.content
    raise RuntimeError("ElevenLabs request failed after retries")


def _cached_audio(prefix, payload, producer):
    key = hashlib.sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:20]
    path = CACHE_DIR / f"{prefix}_{key}.mp3"
    if not path.exists():
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        path.write_bytes(producer())
    return AudioSegment.from_file(path, format="mp3")


def make_speech(text, voice_id):
    body = {
        "text": text,
        "model_id": TTS_MODEL,
        "voice_settings": {"stability": 0.5, "similarity_boost": 0.75, "style": 0.2, "use_speaker_boost": True},
    }
    return _cached_audio(
        "tts", {"v": voice_id, **body},
        lambda: _post_with_retry(
            f"{ELEVEN_BASE}/text-to-speech/{voice_id}?output_format=mp3_44100_128",
            headers={"xi-api-key": ELEVEN_KEY}, json=body),
    )


def make_sfx(prompt, seconds):
    seconds = min(max(seconds or 5, 0.5), 30)  # API limit: 0.5 to 30 s
    body = {"text": prompt, "duration_seconds": seconds, "prompt_influence": 0.4}
    return _cached_audio(
        "sfx", body,
        lambda: _post_with_retry(
            f"{ELEVEN_BASE}/sound-generation?output_format=mp3_44100_128",
            headers={"xi-api-key": ELEVEN_KEY}, json=body),
    )


# ----------------------------- timeline + mixing -----------------------------
def api_speech(scene, text, voices):
    """Default speech provider: calls ElevenLabs."""
    voice_id = voices.get(scene.voice) or voices.get("Narrator")
    if not voice_id:
        sys.exit(f"No voice_id found for '{scene.voice}'. Fill the Voices sheet.")
    print(f"  scene {scene.number}: voice ...")
    return make_speech(text, voice_id)


def api_sfx(scene):
    """Default SFX provider: calls ElevenLabs."""
    print(f"  scene {scene.number}: sfx ...")
    return make_sfx(scene.sfx_prompt, scene.sfx_seconds)


def build_mix(scenes, speech_fn, sfx_fn):
    """Place every narration/SFX clip on a timeline, return (AudioSegment, events).

    speech_fn(scene, text) and sfx_fn(scene) return an AudioSegment (or None).
    """
    placed = []   # (start_ms, AudioSegment, Event)
    t = 0         # running cursor in ms

    for s in scenes:
        text = s.translated or s.text
        narr = speech_fn(s, text) if text else None
        sfx = sfx_fn(s) if s.sfx_prompt else None

        scene_end = t
        if narr and sfx:
            if s.sfx_mode == "before":
                sfx_start = t
                narr_start = t + max(0, len(sfx) - BEFORE_OVERLAP_MS)
                sfx_clip = sfx + SFX_STANDALONE_DB
            elif s.sfx_mode == "after":
                narr_start = t
                sfx_start = t + len(narr)
                sfx_clip = sfx + SFX_STANDALONE_DB
            else:  # "with": SFX under narration, trimmed to fit
                narr_start = sfx_start = t
                sfx_clip = (sfx[: len(narr) + 600] + SFX_UNDER_NARRATION_DB).fade_in(300).fade_out(600)
            placed.append((narr_start, narr, Event(s.number, "narration", narr_start / 1000, (narr_start + len(narr)) / 1000, text)))
            placed.append((sfx_start, sfx_clip, Event(s.number, "sfx", sfx_start / 1000, (sfx_start + len(sfx_clip)) / 1000, s.sfx_prompt)))
            scene_end = max(narr_start + len(narr), sfx_start + len(sfx_clip))
        elif narr:
            placed.append((t, narr, Event(s.number, "narration", t / 1000, (t + len(narr)) / 1000, text)))
            scene_end = t + len(narr)
        elif sfx:
            clip = sfx + SFX_STANDALONE_DB
            placed.append((t, clip, Event(s.number, "sfx", t / 1000, (t + len(clip)) / 1000, s.sfx_prompt)))
            scene_end = t + len(clip)

        t = scene_end + int(s.pause * 1000)

    total = max(start + len(seg) for start, seg, _ in placed) + 500
    master = AudioSegment.silent(duration=total, frame_rate=44100)
    for start, seg, _ in placed:
        master = master.overlay(seg, position=start)
    master = effects.normalize(master, headroom=1.0).fade_out(FINAL_FADE_MS)
    events = sorted((e for _, _, e in placed), key=lambda e: (e.start, e.kind))
    return master, events


# ----------------------------- outputs: timestamps -----------------------------
def fmt_ts(sec):
    m, s = divmod(sec, 60)
    return f"{int(m):02d}:{s:06.3f}"


def fmt_srt(sec):
    ms = int(round(sec * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def write_timeline_xlsx(events, path, total):
    wb = Workbook()
    ws = wb.active
    ws.title = "Timeline"
    ws.append(["Scene", "Type", "Start (mm:ss.ms)", "End (mm:ss.ms)", "Start (s)", "End (s)", "Duration (s)", "Text / SFX prompt"])
    for i, e in enumerate(events, start=2):
        ws.append([e.scene, e.kind, fmt_ts(e.start), fmt_ts(e.end), round(e.start, 3), round(e.end, 3),
                   f"=F{i}-E{i}", e.text])
        ws[f"G{i}"].number_format = "0.00"
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="1F3864")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10)
        row[7].alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGH", [7, 12, 16, 16, 10, 10, 12, 90]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    n = len(events) + 3
    ws[f"A{n}"] = "Total length (s)"
    ws[f"E{n}"] = round(total, 3)
    ws[f"A{n}"].font = Font(name="Arial", bold=True)
    wb.save(path)


def write_srt(events, path):
    narr = [e for e in events if e.kind == "narration"]
    with open(path, "w", encoding="utf-8") as f:
        for i, e in enumerate(narr, start=1):
            f.write(f"{i}\n{fmt_srt(e.start)} --> {fmt_srt(e.end)}\n{e.text}\n\n")


# ----------------------------- main -----------------------------
def slug(name):
    return re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")


def main():
    ap = argparse.ArgumentParser(description="Excel story to a translated MP3 with voice, SFX and timestamps")
    ap.add_argument("--excel", default="story_template.xlsx")
    ap.add_argument("--lang", nargs="+", default=["English"], help="e.g. English Hindi Spanish")
    ap.add_argument("--translate-only", action="store_true", help="only translate, do not spend ElevenLabs credits")
    ap.add_argument("--estimate", action="store_true", help="show the ElevenLabs credits this story will use, then exit")
    ap.add_argument("--out-dir", default="output", help="folder for the MP3, timeline and SRT files")
    ap.add_argument("--cache-dir", default=None, help="folder for cached audio/translations (default: <out-dir>/../cache)")
    args = ap.parse_args()

    global OUT_DIR, CACHE_DIR
    OUT_DIR = Path(args.out_dir)
    CACHE_DIR = Path(args.cache_dir) if args.cache_dir else OUT_DIR.parent / "cache"
    stem = slug(Path(args.excel).stem)

    if args.estimate:
        scenes, _, _ = read_story(args.excel)
        chars = sum(len(s.text) for s in scenes)
        sfx_secs = sum(min(max(s.sfx_seconds or 5, 0.5), 30) for s in scenes if s.sfx_prompt)
        rate = 0.5 if any(k in TTS_MODEL for k in ("flash", "turbo")) else 1
        tts = chars * rate
        sfx = sfx_secs * 40
        n = len(args.lang)
        print(f"Voice: {chars} characters x {rate} credit = {tts:.0f} credits per language (model {TTS_MODEL})")
        print(f"SFX:   {sfx_secs:.0f} seconds x 40 credits = {sfx:.0f} credits (once, reused for every language)")
        print(f"Total for {n} language(s): about {tts * n + sfx:.0f} credits. Free plan = 10,000 per month.")
        print("(Translated text can be a bit longer or shorter than English, so treat this as approximate.)")
        return

    if not args.translate_only and not ELEVEN_KEY:
        sys.exit("Set ELEVENLABS_API_KEY in your .env file.")

    scenes, voices, target = read_story(args.excel)
    print(f"Loaded {len(scenes)} scenes. Target length: {target:.0f}s")
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    for language in args.lang:
        print(f"\n=== {language} ===")
        if language.lower() == "english":
            for s in scenes:
                s.translated = ""
        else:
            print("  translating with Claude ...")
            translate_scenes(scenes, language)

        if args.translate_only:
            for s in scenes:
                if s.text:
                    print(f"  [{s.number}] {s.translated or s.text}")
            continue

        master, events = build_mix(scenes, lambda sc, tx: api_speech(sc, tx, voices), api_sfx)
        total = len(master) / 1000
        tag = slug(language)
        mp3 = OUT_DIR / f"{stem}_{tag}.mp3"
        master.export(mp3, format="mp3", bitrate="192k")
        write_timeline_xlsx(events, OUT_DIR / f"{stem}_{tag}_timeline.xlsx", total)
        write_srt(events, OUT_DIR / f"{stem}_{tag}.srt")

        diff = total - target
        print(f"  saved {mp3}  ({fmt_ts(total)}, {diff:+.1f}s vs target)")
        if abs(diff) > 10:
            print("  TIP: adjust narration length or the 'Pause after' column in the Excel, then re-run "
                  "(cached audio makes re-runs cheap).")


if __name__ == "__main__":
    main()
