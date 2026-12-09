"""Makes Assets/Voice/Capture voice.zip - what "Capture from oscilloscope pin-by-pin" says out loud in a round going by the probe.

Every clip is spoken by Kokoro-82M (https://huggingface.co/hexgrad/Kokoro-82M, Apache 2.0) in its "af_heart" voice, US English,
through kokoro-onnx (https://github.com/thewh1teagle/kokoro-onnx, MIT). CRT plays the clips; it holds no speech engine.

    "Pin 1.wav" ... "Pin 208.wav"   "Pin 1." to "Pin 208." - QFP-208, the largest case ComponentVocabulary names
    "Redo.wav"                      "Redo." - before the pin's own clip, when the same pin must be probed again
    "Done.wav"                      "Done." - the round, or a single capture, is over

Each clip is cut to its sound with a few milliseconds either side, as 16-bit mono PCM WAV at Kokoro's 24 kHz, and the zip is
written with the same bytes for the same clips (sorted names, a fixed date), so making it again changes nothing in git.

To make it again (some 600 MB, a few minutes):

    python -m venv <folder>\\venv
    <folder>\\venv\\Scripts\\python -m pip install kokoro-onnx soundfile numpy
    download kokoro-v1.0.onnx and voices-v1.0.bin from https://github.com/thewh1teagle/kokoro-onnx/releases (model-files-v1.0)
    into <folder>, then
    <folder>\\venv\\Scripts\\python -I "Assets/Voice/make-capture-voice.py" <folder> "Assets/Voice/Capture voice.zip"
"""
import io
import os
import sys
import wave
import zipfile

import numpy as np
from kokoro_onnx import Kokoro

VOICE = "af_heart"
LANGUAGE = "en-us"
HIGHEST_PIN = 208

# What is left of the quiet either side of a clip, in seconds, and how loud a sample must be to count as sound.
EDGE_SECONDS = 0.03
QUIET = 0.01


def clip_of(kokoro, text):
    samples, rate = kokoro.create(text, voice=VOICE, speed=1.0, lang=LANGUAGE)
    loud = np.nonzero(np.abs(samples) > QUIET)[0]

    if len(loud) == 0:
        raise SystemExit(f"Kokoro said nothing for [{text}]")

    edge = int(rate * EDGE_SECONDS)
    first = max(0, loud[0] - edge)
    last = min(len(samples), loud[-1] + edge + 1)
    pcm = np.clip(samples[first:last], -1.0, 1.0)
    pcm = (pcm * 32767.0).round().astype("<i2")

    buffer = io.BytesIO()

    with wave.open(buffer, "wb") as wav:
        wav.setnchannels(1)
        wav.setsampwidth(2)
        wav.setframerate(rate)
        wav.writeframes(pcm.tobytes())

    return buffer.getvalue()


def main():
    root, target = sys.argv[1], sys.argv[2]
    kokoro = Kokoro(os.path.join(root, "kokoro-v1.0.onnx"), os.path.join(root, "voices-v1.0.bin"))

    clips = {f"Pin {pin}.wav": f"Pin {pin}." for pin in range(1, HIGHEST_PIN + 1)}
    clips["Redo.wav"] = "Redo."
    clips["Done.wav"] = "Done."

    written = 0

    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        for name in sorted(clips):
            data = clip_of(kokoro, clips[name])
            entry = zipfile.ZipInfo(name, date_time=(2026, 12, 8, 0, 0, 0))
            entry.compress_type = zipfile.ZIP_DEFLATED
            entry.external_attr = 0o644 << 16
            archive.writestr(entry, data, compresslevel=9)
            written += len(data)

    print(f"{len(clips)} clips, {written:,} bytes of WAV, {os.path.getsize(target):,} bytes zipped in [{target}]")


if __name__ == "__main__":
    main()
