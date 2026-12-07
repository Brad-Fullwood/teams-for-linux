#!/usr/bin/env python3
"""Local speech to text fallback for live captions, no Teams change needed.

Writes the same JSON lines as liveCaptions.enabled ({at, speaker, text,
final}) from two PipeWire captures: the microphone (speaker "me") and the
monitor of the sink Teams plays to (speaker "others"). Each capture is cut into
fixed chunks and passed to whisper.cpp (whisper-cli). Every line is final.
Names of other attendees are not known on this route.

  live-captions-whisper.py --mic <source> --monitor <sink>.monitor [--out FILE]
  live-captions-whisper.py --file sample.wav --speaker others   (test mode)

List sources with: pactl list short sources
Needs whisper-cli and a ggml model (default ~/.local/share/whisper/ggml-base.en.bin).
"""
import argparse
import datetime as dt
import json
import os
import queue
import re
import signal
import subprocess
import sys
import tempfile
import threading
import wave

import numpy as np

RATE = 16000
NOISE = re.compile(r"^(\s*[\[(][^\])]*[\])]\s*)+$")  # only tags such as [BLANK_AUDIO] or (static) (static)


def default_out():
    base = os.environ.get("XDG_RUNTIME_DIR") or tempfile.gettempdir()
    return os.path.join(base, "teams-for-linux", "live-captions.jsonl")


def transcribe(samples, model, threads):
    """Returns the text whisper-cli finds in int16 mono samples at 16 kHz."""
    with tempfile.NamedTemporaryFile(suffix=".wav") as tmp:
        with wave.open(tmp.name, "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(RATE)
            w.writeframes(samples.tobytes())
        result = subprocess.run(
            ["whisper-cli", "-m", model, "-t", str(threads), "-nt", "-np", "-f", tmp.name],
            capture_output=True, text=True, check=False,
        )
    text = " ".join(line.strip() for line in result.stdout.splitlines() if line.strip())
    return "" if NOISE.match(text) else text


def capture(source, speaker, chunk_s, out_q):
    """Reads raw audio from one PipeWire source and queues fixed-length chunks."""
    proc = subprocess.Popen(
        ["pw-record", "--target", source, "--rate", str(RATE), "--channels", "1", "--format", "s16", "-"],
        stdout=subprocess.PIPE,
    )
    size = RATE * 2 * chunk_s
    assert proc.stdout is not None
    while True:
        started = dt.datetime.now(dt.timezone.utc)
        data = proc.stdout.read(size)
        if not data:
            break
        out_q.put((started, speaker, np.frombuffer(data, dtype=np.int16)))


def file_chunks(path, speaker, chunk_s):
    with wave.open(path, "rb") as w:
        if w.getframerate() != RATE or w.getnchannels() != 1 or w.getsampwidth() != 2:
            sys.exit("test file must be 16 kHz mono 16-bit wav (ffmpeg -ar 16000 -ac 1)")
        samples = np.frombuffer(w.readframes(w.getnframes()), dtype=np.int16)
    start = dt.datetime.now(dt.timezone.utc)
    step = RATE * chunk_s
    for i in range(0, len(samples), step):
        yield start + dt.timedelta(seconds=i / RATE), speaker, samples[i:i + step]


def stop(_signum, _frame):
    raise KeyboardInterrupt


def main():
    signal.signal(signal.SIGTERM, stop)
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--mic", help="PipeWire source for the microphone")
    ap.add_argument("--monitor", help="PipeWire monitor source of the sink Teams plays to")
    ap.add_argument("--file", help="test mode: transcribe a 16 kHz mono wav instead of capturing")
    ap.add_argument("--speaker", default="others", help="speaker label in test mode")
    ap.add_argument("--out", default=default_out())
    ap.add_argument("--model", default=os.path.expanduser("~/.local/share/whisper/ggml-base.en.bin"))
    ap.add_argument("--chunk", type=int, default=6, help="seconds per chunk")
    ap.add_argument("--threads", type=int, default=4)
    ap.add_argument("--silence", type=float, default=200.0, help="RMS below which a chunk is skipped")
    args = ap.parse_args()

    os.makedirs(os.path.dirname(args.out), mode=0o700, exist_ok=True)
    fd = os.open(args.out, os.O_WRONLY | os.O_APPEND | os.O_CREAT, 0o600)

    if args.file:
        chunks = file_chunks(args.file, args.speaker, args.chunk)
    else:
        if not (args.mic and args.monitor):
            ap.error("--mic and --monitor are needed unless --file is given")
        q = queue.Queue()
        for source, speaker in ((args.mic, "me"), (args.monitor, "others")):
            threading.Thread(target=capture, args=(source, speaker, args.chunk, q), daemon=True).start()
        chunks = iter(q.get, None)

    try:
        run(chunks, args, fd)
    except KeyboardInterrupt:
        pass
    finally:
        os.close(fd)


def run(chunks, args, fd):
    for started, speaker, samples in chunks:
        if len(samples) == 0 or np.sqrt(np.mean(samples.astype(np.float64) ** 2)) < args.silence:
            continue
        text = transcribe(samples, args.model, args.threads)
        if text:
            line = {"at": started.isoformat(timespec="milliseconds").replace("+00:00", "Z"),
                    "speaker": speaker, "text": text, "final": True}
            os.write(fd, (json.dumps(line) + "\n").encode())


if __name__ == "__main__":
    main()
