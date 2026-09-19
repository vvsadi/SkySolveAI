import openai
import assemblyai as aai
import time
import threading
import sys
import signal
from docx import Document
from dotenv import load_dotenv
import os

# Load API keys from .env file
load_dotenv()
aai.settings.api_key = os.getenv("ASSEMBLYAI_API_KEY")
client = openai.OpenAI(api_key=os.getenv("OPENAI_API_KEY"))

# Store the full transcript and final summary
full_transcript = ""
final_summary = ""
stream_thread = None
exit_requested = False  # Flag to indicate exit

# Function to summarize using OpenAI GPT
def openai_summarize(transcript, prev_responses):
    prompt = f"""
    Summarize the transcript into bullet points.
    Previous bullet points:
    {prev_responses}
    New transcript:
    {transcript}
    Also, perform basic sentiment analysis.
    """
    try:
        response = client.chat.completions.create(
            model="gpt-3.5-turbo",
            messages=[
                {"role": "system", "content": "You are a summarization assistant."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=500,
            temperature=0.5
        )
        result = response.choices[0].message.content
        print("\n\n📋 OpenAI Summary:\n", result)
        return result
    except Exception as e:
        print("\n❌ OpenAI Error:", e)
        return "Error"

# Export full transcript + summary to Word
def export_to_word(transcript_text, summary_text):
    doc = Document()
    doc.add_heading('Full Conversation Transcript', 0)
    doc.add_paragraph(transcript_text.strip())
    doc.add_heading('Summary', level=1)
    doc.add_paragraph(summary_text.strip())
    file_name = f"Conversation_Full_{int(time.time())}.docx"
    doc.save(file_name)
    print(f"\n📄 Full transcript and summary saved to {file_name}")

# Accumulate transcript and trigger summary every 5s
class TranscriptAccumulator:
    def __init__(self):
        self.transcript = ""
        self.prev_responses = ""
        self.last_update_time = time.time()

    def add_transcript(self, transcript_segment):
        global full_transcript
        if not self.transcript.endswith(transcript_segment.strip()):
            self.transcript += " " + transcript_segment
            full_transcript += " " + transcript_segment
        current_time = time.time()
        if current_time - self.last_update_time >= 5:
            self.summarize()

    def summarize(self):
        global final_summary
        if self.transcript.strip():
            cleaned_transcript = " ".join(dict.fromkeys(self.transcript.split()))
            summary = openai_summarize(cleaned_transcript, self.prev_responses)
            if summary != "Error":
                self.prev_responses = summary
                final_summary += "\n" + summary
            self.transcript = ""
            self.last_update_time = time.time()

transcript_accumulator = TranscriptAccumulator()

# AssemblyAI event handlers
def on_open(session_opened: aai.RealtimeSessionOpened):
    print("🔗 Session opened with ID:", session_opened.session_id)

def on_error(error: aai.RealtimeError):
    print("\n❌ AssemblyAI Error:", error)

def on_close():
    print("\n🔒 Session closed")

def on_data(transcript: aai.RealtimeTranscript):
    if not transcript.text:
        return
    if isinstance(transcript, aai.RealtimeTranscript):
        print(f"\r🗣️ {transcript.text} ", end="", flush=True)
        if transcript.message_type == 'FinalTranscript':
            transcript_accumulator.add_transcript(transcript.text)

# Streaming function runs in a separate thread
def stream_audio():
    microphone_stream = aai.extras.MicrophoneStream(sample_rate=16_000)
    transcriber.stream(microphone_stream)

# Ctrl+C handler to stop stream, summarize last bits, save doc
def signal_handler(sig, frame):
    global exit_requested
    print("\n👋 Ctrl+C detected. Stopping stream...")
    exit_requested = True
    try:
        transcriber.stop()
    except Exception:
        pass
    transcript_accumulator.summarize()  # Flush remaining transcript
    if full_transcript.strip() or final_summary.strip():
        export_to_word(full_transcript, final_summary)
    print("\n🚪 Session ended and saved.")
    os._exit(0)

# Assign Ctrl+C handler
signal.signal(signal.SIGINT, signal_handler)

# Setup AssemblyAI transcriber
transcriber = aai.RealtimeTranscriber(
    sample_rate=16_000,
    on_data=on_data,
    on_error=on_error,
    on_open=on_open,
    on_close=on_close
)

print("🔌 Connecting to AssemblyAI...")
transcriber.connect()

print("🎙️ Streaming audio... Speak now.")
# Start streaming in a thread
stream_thread = threading.Thread(target=stream_audio)
stream_thread.start()

# Main loop keeps running until Ctrl+C
try:
    while not exit_requested:
        time.sleep(0.1)
except KeyboardInterrupt:
    pass
