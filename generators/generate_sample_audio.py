"""Generate synthetic claim audio for the audio-transcription pattern, plus the
expected output and the reference transcripts used to score word error rate.

Two-voice calls are rendered with macOS `say` (one voice per speaker) and joined
with short pauses by ffmpeg, so every file's exact words are known.

| File | Case |
|---|---|
| 01_fnol_call_en.mp3 | English two-voice first-notice-of-loss call (direct) |
| 02_recorded_statement_en.m4a | English recorded statement, M4A/AAC (direct) |
| 03_llamada_reclamo_es.mp3 | Spanish two-voice claim call (direct) |
| 04_voicemail_en.wav | English single-voice voicemail, WAV (direct) |
| 05_adjuster_dictation.aiff | AIFF, not accepted by ai_transcribe (transcoded to FLAC) |
| 06_long_followup_call_en.mp3 | ~80-second call; with the test threshold of 60 s it's split into 2 parts |
| 07_corrupt_audio.mp3 | Not decodable (error, recorded on the manifest row) |

The split case uses ``max_part_seconds = 60`` in the test run, so the same split
and stitch code runs on under 2 minutes instead of more than an hour of audio.

Run (from repo root; macOS with `say` and ffmpeg):
    uv run --with av python generators/generate_sample_audio.py

Outputs:
    audio-transcription/sample_data/landing/...   (gitignored)
    audio-transcription/sample_data/expected_output.json
"""

from __future__ import annotations

import io
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import av

from _repo import REPO  # noqa: E402
OUT = REPO / "audio-transcription" / "sample_data"
LANDING = OUT / "landing"
TEST_MAX_PART_SECONDS = 60

EN_A, EN_B = "Samantha", "Daniel"
ES_A, ES_B = "Paulina", "Eddy (Spanish (Mexico))"

FILES: dict[str, bytes] = {}
EXPECTED: dict[str, dict] = {}


def render(turns: list[tuple[str, str]], ext: str) -> bytes:
    """Render (voice, text) turns with `say`, join with 0.4 s pauses, encode by extension."""
    codec = {"mp3": ["-c:a", "libmp3lame", "-q:a", "5"], "m4a": ["-c:a", "aac", "-b:a", "64k"],
             "wav": ["-c:a", "pcm_s16le"], "aiff": ["-c:a", "pcm_s16be"]}[ext]
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        parts = []
        for i, (voice, text) in enumerate(turns):
            p = tmp / f"t{i}.aiff"
            subprocess.run(["say", "-v", voice, "-o", str(p), text], check=True)
            parts.append(p)
        lst = tmp / "list.txt"
        silence = tmp / "pause.aiff"
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "lavfi", "-i", "anullsrc=r=22050:cl=mono",
                        "-t", "0.4", str(silence)], check=True)
        lst.write_text("".join(f"file '{p}'\nfile '{silence}'\n" for p in parts))
        out = tmp / f"out.{ext}"
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(lst),
                        "-ac", "1", "-ar", "22050", *codec, "-map_metadata", "-1", str(out)], check=True)
        return out.read_bytes()


def duration(data: bytes) -> float:
    with av.open(io.BytesIO(data)) as c:
        return round(float(c.duration / av.time_base), 2)


def add(name, turns, *, ext, language, action, n_parts=1, speakers, max_wer):
    data = render(turns, ext)
    FILES[name] = data
    EXPECTED[name] = {"route": "transcribe", "action": action, "n_parts": n_parts, "language": language,
                      "speakers": speakers, "duration_s": duration(data), "max_wer": max_wer,
                      "reference": " ".join(t for _, t in turns)}


add("01_fnol_call_en.mp3", [
    (EN_A, "Summit Ridge Casualty claims, this is Dana. How can I help you today?"),
    (EN_B, "Hi Dana. My car was hit from behind at a red light on Route nine yesterday afternoon."),
    (EN_A, "I'm sorry to hear that. Was anyone hurt, and is the car drivable?"),
    (EN_B, "Nobody was hurt. The car is drivable, but the rear bumper and the left tail lamp are broken."),
    (EN_A, "Thank you. I'll open the claim now and send you a link to upload photos."),
    (EN_B, "Great, thanks for your help."),
], ext="mp3", language="en", action="direct", speakers=2, max_wer=0.15)

add("02_recorded_statement_en.m4a", [
    (EN_A, "This is a recorded statement. Please describe what happened."),
    (EN_B, "I stopped at the light, and the other driver didn't brake in time. "
           "The police came and wrote a report. The other driver said it was his fault."),
    (EN_A, "Thank you. Do you agree to this call being recorded?"),
    (EN_B, "Yes, I agree."),
], ext="m4a", language="en", action="direct", speakers=2, max_wer=0.15)

add("03_llamada_reclamo_es.mp3", [
    (ES_A, "Buenos días, habla con el departamento de reclamos. ¿En qué le puedo ayudar?"),
    (ES_B, "Buenos días. Era pasajera en el carro de mi esposo cuando nos chocaron por detrás."),
    (ES_A, "Lo siento mucho. ¿Alguien resultó herido?"),
    (ES_B, "Me duele un poco el cuello. Fui a la clínica y tengo el informe médico."),
    (ES_A, "Muy bien. Le voy a enviar un correo para que adjunte el informe."),
], ext="mp3", language="es", action="direct", speakers=2, max_wer=0.25)

add("04_voicemail_en.wav", [
    (EN_B, "Hi, this is Marcus calling back about my claim. The repair shop sent the estimate this morning. "
           "Please call me back when you can. Thanks."),
], ext="wav", language="en", action="direct", speakers=1, max_wer=0.15)

add("05_adjuster_dictation.aiff", [
    (EN_A, "Adjuster notes. Inspected the vehicle at Ridgeview Auto Body. Damage is consistent with a rear "
           "impact at low speed. Recommend approving the estimate as written."),
], ext="aiff", language="en", action="transcode", speakers=1, max_wer=0.15)

LONG = [
    (EN_A, "Hi Marcus, it's Dana from Summit Ridge, following up on your claim."),
    (EN_B, "Hi Dana, thanks for calling. I wanted to ask about the rental car."),
    (EN_A, "Your policy covers a rental for up to ten days while the car is in the shop."),
    (EN_B, "That's good. The shop says the parts will arrive next Tuesday."),
    (EN_A, "Then the repairs should take about four more days after that."),
    (EN_B, "Okay. Will you pay the shop directly, or do I pay and get reimbursed?"),
    (EN_A, "We pay the shop directly once they send the final invoice."),
    (EN_B, "And what about my deductible?"),
    (EN_A, "Your deductible is five hundred dollars. We will try to recover it from the other driver's insurer."),
    (EN_B, "How long does that usually take?"),
    (EN_A, "Usually two to three months. I will send you a letter when it's done."),
    (EN_B, "That sounds fine. One more thing, my neck is still a little sore."),
    (EN_A, "Please keep any medical bills. Your policy has medical payments coverage."),
    (EN_B, "I went to urgent care on Friday. I have the visit summary."),
    (EN_A, "Great. You can upload it with the link I sent you earlier."),
    (EN_B, "I will do that tonight. Is there anything else you need from me?"),
    (EN_A, "Just the medical records and a copy of the police report if you have one."),
    (EN_B, "I already sent the police report. I'll send the medical records too."),
    (EN_A, "Perfect. I'll review everything and call you by the end of the week."),
    (EN_B, "Thank you, Dana. Have a good day."),
    (EN_A, "You too, Marcus. Goodbye."),
]
add("06_long_followup_call_en.mp3", LONG, ext="mp3", language="en", action="split", speakers=2, max_wer=0.15)

FILES["07_corrupt_audio.mp3"] = b"ID3\x04\x00\x00\x00\x00\x00\x00" + b"this is not audio data " * 40
EXPECTED["07_corrupt_audio.mp3"] = {"route": "transcribe", "action": "error", "n_parts": 0, "language": None,
                                    "speakers": 0, "duration_s": None, "max_wer": None, "reference": None}

# The long call's part count follows from its duration and the test threshold.
EXPECTED["06_long_followup_call_en.mp3"]["n_parts"] = -(-int(EXPECTED["06_long_followup_call_en.mp3"]["duration_s"]) // TEST_MAX_PART_SECONDS)
EXPECTED["06_long_followup_call_en.mp3"]["note"] = (
    f"split with max_part_seconds={TEST_MAX_PART_SECONDS}; speakers are labelled per part (p1:1, p2:1, ...)")


def main() -> None:
    if not (shutil.which("say") and shutil.which("ffmpeg")):
        sys.exit("needs macOS `say` and ffmpeg")
    for name, exp in EXPECTED.items():
        if exp["duration_s"] and exp["action"] == "direct" and exp["duration_s"] >= TEST_MAX_PART_SECONDS:
            sys.exit(f"{name} is {exp['duration_s']} s: keep direct samples under {TEST_MAX_PART_SECONDS} s")
    if LANDING.exists():
        shutil.rmtree(LANDING)
    LANDING.mkdir(parents=True)
    for name, data in FILES.items():
        (LANDING / name).write_bytes(data)
    (OUT / "expected_output.json").write_text(json.dumps(EXPECTED, indent=2, ensure_ascii=False) + "\n")
    print(f"wrote {len(FILES)} audio files to {LANDING.relative_to(REPO)}")
    for n, e in EXPECTED.items():
        print(f"  {n}: {e['duration_s']} s, {e['action']}, parts={e['n_parts']}")


if __name__ == "__main__":
    main()
