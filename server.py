import openai
import assemblyai as aai
import time
import threading
import sys
import signal
from docx import Document
from dotenv import load_dotenv
import os
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from email.message import EmailMessage
import base64
from flask import Flask, jsonify, request
from flask_cors import CORS

# Load API keys and email
load_dotenv()
aai.settings.api_key = os.getenv("ASSEMBLYAI_API_KEY")
openai.api_key = os.getenv("OPENAI_API_KEY")
EMAIL_RECEIVER = os.getenv("EMAIL_RECEIVER")

# Gmail API scope
SCOPES = ['https://www.googleapis.com/auth/gmail.send']

# Policies (unchanged, including travel_documents)
SOUTHWEST_POLICIES = {
    "cancellation_policy": "Southwest Airlines allows customers to cancel flights without a fee. Funds can be used towards future travel for up to one year. Refundable tickets can be refunded to the original form of payment.",
    "baggage_policy": "Southwest Airlines allows two free checked bags per passenger. Each bag must not exceed 50 lbs and 62 inches (L+W+H). Carry-on allowance: One bag + one personal item.",
    "change_policy": "No change fees apply. Passengers may change flights up to 10 minutes before scheduled departure. Fare differences may apply.",
    "rewards": "Rapid Rewards points do not expire. Points can be used for any seat, no blackout dates.",
    "id_requirements": "Valid government-issued photo ID is required for travel. For children under 18, ID is not required when traveling with an adult.",
    "travel_documents": """
    Essential Travel Documents Checklist:
    - Passport (Book): Required for international travel. Valid for at least 6 months beyond return date. Passport card is NOT valid for international flights.
    - Visa/Electronic Authorization: Obtain visas/e-visas as required. Carry printed proof.
    - Flight Itinerary: Carry printed or digital copies. Proof of return/onward travel may be required.
    - Accommodation Details: Immigration forms may require your first night’s hotel address.
    - Travel Insurance Info: Some countries require proof. Recommended for all travelers.
    - Health Certificates: Yellow Fever, COVID-19 documentation if required.
    - Prescription Medications: Bring doctor’s note for controlled substances.
    - Identification for Minors: Passports, consent letters if traveling with one parent.
    - Miscellaneous Docs: Student/work letters, full itineraries, emergency contacts.
    - Copies: Photocopies/digital backups of all critical documents.
    
    Re-entry to the U.S.:
    - U.S. citizens: Passport book required. Green card holders need passport + green card.
    - Customs Declaration: Declare goods, avoid fruits/meats. Keep receipts for expensive items.
    - Mobile Passport Control App: Optional tool for U.S. citizens for expedited entry.
    
    Exceptions:
    - Closed-loop cruises: Birth certificate + photo ID allowed.
    - Land crossings: Passport card/enhanced driver’s license valid for Canada/Mexico.
    - Emergency Passport: Accepted for boarding if original lost abroad.
    - Multiple Passports: Use correct passport for entry/exit. U.S. citizens must use U.S. passport.
    - COVID-era Forms: Some countries still require digital health declarations.

    Tips:
    - Stay Organized: Use a document holder for passports, visas, etc.
    - Make Copies: Keep separate copies or store in secure cloud.
    - Cash for Fees: Some countries require cash for visa/tax on arrival.
    - Pen for Forms: Always carry a pen for filling customs forms.
    - Enroll in STEP: Register with U.S. Embassies for safety updates.
    - Notify Banks: Ensure credit cards work abroad. Carry some USD cash.

    Combined Scenarios:
    - Example: Changing a Rapid Rewards booking with 2 checked bags.
      - No change fees; points adjusted.
      - 2 free bags remain valid.
      - EarlyBird Check-In transfers if booking changed (not canceled).
      - Avoid no-show forfeiture by changing flights in advance.
      - Southwests customer-friendly policies work together for flexibility.
    """
}

# Transcript and summary storage
full_transcript = ""
exit_requested = False

app = Flask(__name__)
CORS(app)

# Summarize + Auto Map Policy using OpenAI
def openai_summarize(transcript):
    policy_list = "\n".join([f"- {key.replace('_', ' ').title()}" for key in SOUTHWEST_POLICIES.keys()])

    prompt = f"""
    You are an expert assistant for Southwest Airlines. Below is a list of available policies:

    {policy_list}

    Based on the transcript, determine which policy from the list is most relevant. Then:
    1. Summarize the transcript into bullet points.
    2. Provide specific recommendations or key information based on the selected policy.

    Transcript:
    {transcript}

    Format:
    Policy: <policy_name>
    Summary:
    - bullet 1
    - bullet 2
    Recommendations:
    - recommendation 1
    - recommendation 2
    """

    try:
        response = openai.chat.completions.create(
            model="gpt-3.5-turbo",
            messages=[
                {"role": "system", "content": "You are a smart airline assistant."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=800,
            temperature=0.3
        )
        result = response.choices[0].message.content
        print("\n\n📋 OpenAI Summary + Recommendation:\n", result)

        # Extract policy from result
        lines = result.splitlines()
        detected_policy_key = None
        for line in lines:
            if line.lower().startswith("policy:"):
                policy_name = line.split(":", 1)[1].strip().lower().replace(" ", "_")
                if policy_name in SOUTHWEST_POLICIES:
                    detected_policy_key = policy_name
                break

        return result, detected_policy_key
    except Exception as e:
        print("\n❌ OpenAI Error:", str(e))
        return f"⚠️ Could not generate AI summary.", None

# Export to Word
def export_to_word(transcript_text, ai_output):
    doc = Document()
    doc.add_heading('Full Conversation Transcript', 0)
    doc.add_paragraph(transcript_text.strip())

    parts = ai_output.strip().split("\nRecommendations:", 1)
    summary_part = parts[0].replace("Summary:", "").strip() if len(parts) > 0 else "No summary available."
    recommendation_part = parts[1].strip() if len(parts) > 1 else "No recommendations or additional information provided."

    doc.add_heading('Summary Generated', level=1)
    doc.add_paragraph(summary_part.strip())

    doc.add_heading('Recommendations / Information Provided', level=1)
    doc.add_paragraph(recommendation_part.strip())

    file_name = f"Conversation_Full_{int(time.time())}.docx"
    doc.save(file_name)
    print(f"\n📄 Document saved as {file_name}")
    return file_name

# Email Function (unchanged)
def send_email_with_gmail_api(file_path, subject, body_text):
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    else:
        flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
        creds = flow.run_local_server(port=0)
        with open('token.json', 'w') as token:
            token.write(creds.to_json())

    service = build('gmail', 'v1', credentials=creds)

    message = EmailMessage()
    message.set_content(body_text)
    message['To'] = EMAIL_RECEIVER
    message['From'] = "me"
    message['Subject'] = subject

    with open(file_path, 'rb') as f:
        file_data = f.read()
        file_name = os.path.basename(file_path)

    message.add_attachment(file_data, maintype='application', subtype='vnd.openxmlformats-officedocument.wordprocessingml.document', filename=file_name)

    encoded_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
    send_message = {'raw': encoded_message}
    service.users().messages().send(userId="me", body=send_message).execute()
    print(f'📧 Email sent successfully.')

# Transcript accumulation
class TranscriptAccumulator:
    def __init__(self):
        self.transcript = ""

    def add_transcript(self, transcript_segment):
        global full_transcript
        self.transcript += " " + transcript_segment
        full_transcript += " " + transcript_segment

transcript_accumulator = TranscriptAccumulator()

# AssemblyAI event handlers (unchanged)
def on_open(session_opened: aai.RealtimeSessionOpened):
    print("🔗 Session opened with ID:", session_opened.session_id)

def on_error(error: aai.RealtimeError):
    print("\n❌ AssemblyAI Error:", error)

def on_close():
    print("\n🔒 Session closed")

def on_data(transcript: aai.RealtimeTranscript):
    if transcript.text:
        print(f"\r🗣️ {transcript.text} ", end="", flush=True)
        if transcript.message_type == 'FinalTranscript':
            transcript_accumulator.add_transcript(transcript.text)

# Streaming function (unchanged)
def stream_audio():
    microphone_stream = aai.extras.MicrophoneStream(sample_rate=16_000)
    transcriber.stream(microphone_stream)

# # Setup AssemblyAI transcriber
# transcriber = aai.RealtimeTranscriber(
#     sample_rate=16_000,
#     on_data=on_data,
#     on_error=on_error,
#     on_open=on_open,
#     on_close=on_close
# )

# @app.route('/start-listening', methods=['POST'])
# def start_listening():
#     global exit_requested
#     print("📥 Received Start Listening Request!")
#     exit_requested = False
#     print("🎙️ Starting microphone stream...")
#     stream_thread = threading.Thread(target=stream_audio)
#     stream_thread.start()
#     return jsonify({"message": "Started listening."}), 200

# @app.route('/stop-listening', methods=['POST'])
# def stop_listening():
#     global exit_requested
#     exit_requested = True
#     print("\n🛑 Stopping microphone stream...")

#     try:
#         transcriber.stop()
#     except Exception as e:
#         print("Error stopping transcriber:", e)

#     if full_transcript.strip():
#         ai_output, policy_key = openai_summarize(full_transcript)
#         file_path = export_to_word(full_transcript, ai_output)
#         subject = f"Your {policy_key.replace('_', ' ').title()} Inquiry" if policy_key else "Your Inquiry Summary"
#         body_text = f"Dear Customer,\n\nPlease find the summary and recommendations regarding your inquiry attached.\n\nBest regards,\nSouthwest Airlines Support Team"
#         send_email_with_gmail_api(file_path, subject, body_text)

#     return jsonify({"message": "Stopped listening and sent email."}), 200

# if __name__ == "__main__":
#     print("🔌 Connecting to AssemblyAI...")
#     transcriber.connect()
#     print("✅ Server is ready on http://localhost:5000")
#     app.run(host="127.0.0.1", port=5000)

# -----------------------------------------------------------

# Ctrl+C handler
def signal_handler(sig, frame):
    global exit_requested
    print("\n👋 Ctrl+C detected. Stopping stream...")
    exit_requested = True
    try:
        transcriber.stop()
    except Exception:
        pass
    if full_transcript.strip():
        ai_output, policy_key = openai_summarize(full_transcript)
        file_path = export_to_word(full_transcript, ai_output)
        subject = f"Your {policy_key.replace('_', ' ').title()} Inquiry" if policy_key else "Your Inquiry Summary"
        body_text = f"Dear Customer,\n\nPlease find the summary and recommendations regarding your inquiry attached.\n\nBest regards,\nSouthwest Airlines Support Team"
        send_email_with_gmail_api(file_path, subject, body_text)
    print("\n🚪 Session ended and saved.")
    os._exit(0)

# Setup signal handling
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

# Start streaming
stream_thread = threading.Thread(target=stream_audio)
stream_thread.start()

# Keep running until Ctrl+C
try:
    while not exit_requested:
        time.sleep(0.1)
except KeyboardInterrupt:
    pass

