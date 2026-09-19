import pyaudio
import struct
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

CHUNK = 1024*4 # How many audio samples per frame are going to be processed at a time
FORMAT = pyaudio.paInt16 # Bytes per sample
CHANNELS = 1 # How many input channels to record the sound
RATE = 44100 # Samples per second - Common is 44.1 KHz

p = pyaudio.PyAudio()
stream = p.open(
    format = FORMAT,
    channels = CHANNELS,
    rate = RATE,
    input = True,
    output = True,
    frames_per_buffer=CHUNK
)

# data = stream.read(CHUNK)
# data_int = np.array(struct.unpack(str(2*CHUNK)+'B',data), dtype='b')[::2] + 127
# print(data_int)

fig, ax = plt.subplots()

x = np.arange(0, 2 * CHUNK,2)
line, = ax.plot(x,np.random.rand(CHUNK))
ax.set_xlim(0,CHUNK)
ax.set_ylim(0,255)
while True:
    data = stream.read(CHUNK)
    data_int = np.array(struct.unpack(str(2 * CHUNK) + 'B',data), dtype='uint8')[::2] + 127
    line.set_ydata(data_int)
    fig.canvas.draw()
    fig.canvas.flush_events()