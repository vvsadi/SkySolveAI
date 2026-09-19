import pyaudio
import numpy as np
from faster_whisper import WhisperModel

model = WhisperModel("small", device="cpu")

RATE = 16000
CHUNK = 4000

p = pyaudio.PyAudio()

stream = p.open(format=pyaudio.paInt16,
                channels=1,
                rate=RATE,
                input=True,
                frames_per_buffer=CHUNK)

print("Listening...")

buffer = []

while True:
    data = stream.read(CHUNK)
    audio_data = np.frombuffer(data, dtype=np.int16).astype(np.float32)/32768.0
    buffer.extend(audio_data)

    if len(buffer) > RATE * 5: # Process every 5 seconds
        segment = np.array(buffer[:RATE * 5])
        segments, _ = model.transcribe(segment,language="en",beam_size=5)

        transcript_text = ""
        for seg in segments:
            print(f"[{seg.start:.2f} -> {seg.end:.2f}]{seg.text}")
            transcript_text += seg.text + " "
        buffer = buffer[RATE * 5]
        break # For demo, stop after 5 seconds. Remove break for continuous