#!/usr/bin/env python3
"""
Mixer for the n8n workflow.

n8n has already created, inside --work-dir:
    <scene>_voice.mp3   narration for each scene (ElevenLabs text-to-speech)
    <scene>_sfx.mp3     sound effect for each scene that has an SFX prompt
This script reads the Excel (for SFX mode and pauses), places everything on a timeline,
and writes the final MP3 plus a timestamp sheet and subtitles.

    python mix_audio.py --excel story.xlsx --work-dir C:/n8n_story/work --out-dir C:/n8n_story/output --lang Hindi --clean
"""
import argparse
import json
import sys
from pathlib import Path

from pydub import AudioSegment

import story_to_audio as core


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--excel", required=True)
    ap.add_argument("--work-dir", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--lang", default="English")
    ap.add_argument("--manifest", help="optional JSON file: [{\"scene\": 1, \"text\": \"translated text\"}, ...] (used for subtitles)")
    ap.add_argument("--clean", action="store_true", help="delete the work files after a successful mix")
    args = ap.parse_args()

    work = Path(args.work_dir)
    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)

    scenes, _, target = core.read_story(args.excel)
    print(f"Loaded {len(scenes)} scenes from {args.excel}. Target length: {target:.0f}s")

    if args.manifest and Path(args.manifest).exists():
        texts = {int(m["scene"]): m["text"] for m in json.loads(Path(args.manifest).read_text(encoding="utf-8"))}
        for s in scenes:
            s.translated = texts.get(s.number, "")

    def speech(scene, text):
        f = work / f"{scene.number}_voice.mp3"
        if not f.exists():
            sys.exit(f"Missing voice file for scene {scene.number}: {f}")
        return AudioSegment.from_file(f, format="mp3")

    def sfx(scene):
        f = work / f"{scene.number}_sfx.mp3"
        if not f.exists():
            print(f"  warning: no SFX file for scene {scene.number}, continuing without it")
            return None
        return AudioSegment.from_file(f, format="mp3")

    master, events = core.build_mix(scenes, speech, sfx)
    total = len(master) / 1000

    stem = core.slug(Path(args.excel).stem)
    tag = core.slug(args.lang)
    mp3 = out / f"{stem}_{tag}.mp3"
    master.export(mp3, format="mp3", bitrate="192k")
    core.write_timeline_xlsx(events, out / f"{stem}_{tag}_timeline.xlsx", total)
    core.write_srt(events, out / f"{stem}_{tag}.srt")

    diff = total - target
    print(f"Saved {mp3}  ({core.fmt_ts(total)}, {diff:+.1f}s vs target)")
    if abs(diff) > 10:
        print("TIP: edit the narration length or 'Pause after' column in the Excel to get closer to the target.")

    if args.clean:
        for f in list(work.glob("*_voice.mp3")) + list(work.glob("*_sfx.mp3")):
            f.unlink()


if __name__ == "__main__":
    main()
