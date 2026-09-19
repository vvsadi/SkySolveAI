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
import pandas as pd
from datetime import datetime
from datetime import date
from dateutil import parser as dateparser
import re
import uuid

# Load API keys and email
load_dotenv()
aai.settings.api_key = os.getenv("ASSEMBLYAI_API_KEY")
openai.api_key = os.getenv("OPENAI_API_KEY")
EMAIL_RECEIVER = os.getenv("EMAIL_RECEIVER")
EXCEL_FILE = "available_flights.xlsx"
ITINERARY_FILE = "customer_itineraries.xlsx"

# Gmail API scope
SCOPES = ['https://www.googleapis.com/auth/gmail.send']

# Policies (unchanged, including travel_documents)
SOUTHWEST_POLICIES = {
    "cancellation_policy": "American Airlines allows customers to cancel flights without a fee. Funds can be used towards future travel for up to one year. Refundable tickets can be refunded to the original form of payment.",
    "baggage_policy": "American Airlines allows two free checked bags per passenger. Each bag must not exceed 50 lbs and 62 inches (L+W+H). Carry-on allowance: One bag + one personal item. If baggage is damaged due to airlines, full refund on the ticket will be provided.",
    "change_policy": "No change fees apply. Passengers may change flights up to 10 minutes before scheduled departure. Fare differences may apply. For seat change, you can request through our AI assistant and based on the availability on the day of travel, we will proceed further.",
    "rewards": "Rapid Rewards points do not expire. Points can be used for any seat, no blackout dates.",
    "id_requirements": "Valid government-issued photo ID is required for travel. For children under 18, ID is not required when traveling with an adult.",
    "staff_complaints": "We are sorry for your experience. Please reach out to staff@americanairlinesdup.com. The issue will be investigated from our end and compensation percentages will be decided based on the severity of the issue. We request your cooperation wherever required.",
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
    You are an expert assistant for American Airlines. Based on the transcript, identify the customer's intent. 
    The intent can be:
    1) policy_info (customer asks about a policy)
    2) booking (customer asks to book a new flight for travel and requests for the itinerary to be sent to the email)
    3) rebooking (customers requests to update the existing itinerary and asks to receive the new itinerary in email)
    4) complaint (customers express dissatiscation or issues)
    5) feedback (customer shares a positive experience or compliment)

    Important:
    - If the customer expresses anger, frustration, delay, rudeness, confusion, or dissatisfaction, **classify it as a complaint** even if they mention policies.
    - Prioritize emotional language or service issues as complaints, even if the customer asks a policy related question.
    - Do not assume the intent is policy_info unless the question is **only informational and neutral**

    Transcript:
    {transcript}

    If the intent is **booking** or **rebooking**, extract:
    - Passenger Name
    - Email
    - From City
    - To City
    - Travel Date (for booking)
    - Current Date and New Date (for rebooking)

    If the intent is **policy_info** identify the most relevant policy from the list below:

    {policy_list}

     If the intent is **complaint**, classify it into one of the following:
    - delayed flight
    - baggage issues
    - rude staff
    - long wait times
    - seat comfort
    - cancellation
    - other

    If the intent is **complaint**, you must include:
    - Complaint Category: <category from the list>

    If the intent is complaint, infer and include the most relevant policy from the list below that addresses the issue (e.g., 'change_policy' for delays, 'baggage_policy' for lost bags).
    If none clearly apply, write 'Policy: N/A'.

    Then generate:
    - A short empathetic response (1–2 sentences)
    - Sentiment label: Positive, Negative, or Neutral
    - Sentiment score (1 to 5, where 1 = very negative, 5 = very positive)

    If the email address is spelled letter by letter (e.g., "j o h n dot d o e at g m a i l dot com"), reconstruct it properly as "john.doe@gmail.com".

    - If the customer shares praise, satisfaction, compliments, or generally positive feedback without requesting a service, classify the intent as **feedback**.

    Return your output exactly in this format (no deviations):

    Format:
    Intent: <policy_name | booking | rebooking | complaint>
    Policy: <policy_name> (if applicable)
    Summary:
    - bullet 1
    - bullet 2
    Recommendations:
    - recommendation 1
    - recommendation 2
    Extracted fields:
    - Name:
    - Email:
    - From City:
    - To City:
    - Travel Date:
    - Current Date:
    - New Date:
    - Sentiment:
    - Sentiment Score:
    - Empathy Response:
    - Complaint Category:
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

        # Parse Results
        parsed = {
            "intent":None,
            "policy":None,
            "complaint_category":None,
            "empathy_response":None,
            "sentiment":None,
            "sentiment_score":None,
            "name":None,
            "email":None,
            "from_city":None,
            "to_city":None,
            "travel_date":None,
            "current_date":None,
            "new_date":None,
            "raw":result
        }
        # # Extract policy from result
        # lines = result.splitlines()
        # detected_policy_key = None
        # for line in lines:
        #     if line.lower().startswith("policy:"):
        #         policy_name = line.split(":", 1)[1].strip().lower().replace(" ", "_")
        #         if policy_name in SOUTHWEST_POLICIES:
        #             detected_policy_key = policy_name
        #         break

        # return result, detected_policy_key
        # intent = None
        # policy = None
        # name = email = from_city = to_city = travel_date = current_date = new_date = None
        key_map = {
                    "intent": "intent",
                    "policy": "policy",
                    "complaint category": "complaint_category",
                    "category": "complaint_category",
                    "complaint": "complaint_category",
                    "empathy response": "empathy_response",
                    "name": "name",
                    "email": "email",
                    "customer email": "email",
                    "from": "from_city",
                    "from city": "from_city",
                    "to": "to_city",
                    "to city": "to_city",
                    "travel date": "travel_date",
                    "current date": "current_date",
                    "new date": "new_date",
                    "sentiment": "sentiment",
                    "sentiment score": "sentiment_score"
                }

        for line in result.splitlines():
            if ":" in line:
                key, value = line.split(":", 1)
                #key = key.strip().lower().lstrip("- ").replace("_", " ")
                # Normalize both key and value extraction
                key = key.strip().lower().replace("-", "").replace("_", " ").strip()

                value = value.strip()
                mapped_key = key_map.get(key)
                # if key == "intent":
                #     parsed["intent"] = value
                # elif key == "policy":
                #     parsed["policy"] = value.replace(" ", "_").lower()
                # elif key == "name":
                #     parsed["name"] = value
                # elif key in ["email", "customer email", "customer_email"]:
                #     parsed["email"] = value
                # elif key in ["from", "from city", "from_city"]:
                #     parsed["from_city"] = value
                # elif key in ["to", "to city","to_city"]:
                #     parsed["to_city"] = value
                # elif key == "travel date":
                #     parsed["travel_date"] = value
                # elif key == "current date":
                #     parsed["current_date"] = value
                # elif key == "new date":
                #     parsed["new_date"] = value
                if mapped_key:
                    parsed[mapped_key] = value
        # parsed["raw"] = result
        if parsed["intent"] == "policy_info" and (not parsed["policy"] or parsed["policy"].lower() == "n/a"):
            for line in result.splitlines():
                if "baggage" in line.lower():
                    parsed["policy"] = "baggage_policy"
                elif "luggage" in line.lower():
                    parsed["policy"] = "baggage_policy"
                elif "bags" in line.lower():
                    parsed["policy"] = "baggage_policy"
                elif "bag" in line.lower():
                    parsed["policy"] = "baggage_policy"
                elif "cancellation" in line.lower():
                    parsed["policy"] = "cancellation_policy"
                elif "cancel" in line.lower():
                    parsed["policy"] = "cancellation_policy"
                elif "reschedule" in line.lower():
                    parsed["policy"] = "change_policy"
                elif "change" in line.lower():
                    parsed["policy"] = "change_policy"
                elif "travel" in line.lower():
                    parsed["policy"] = "travel_documents"
                elif "documents" in line.lower():
                    parsed["policy"] = "travel_documents"
                # add other known policy keywords if needed
        if parsed["intent"] == "feedback":
            parsed["complaint_category"] = "praise"

        return parsed

    except Exception as e:
        print("\n❌ OpenAI Error:", str(e))
        return {"intent": None, "error": str(e)}

def handle_booking(parsed):
    print("✈️ Booking intent detected. Processing...")
    try:
        df = pd.read_excel(EXCEL_FILE)
        travel_date = dateparser.parse(parsed['travel_date']).date()
        today = date.today()

        if travel_date < today:
            print("❌ Cannot book flights for past dates.")
            return

        matches = df[
            (df['from_city'].str.lower() == parsed['from_city'].lower()) &
            (df['to_city'].str.lower() == parsed['to_city'].lower()) &
            (pd.to_datetime(df['date']).dt.date == travel_date)
        ]

        for _, row in matches.iterrows():
            if row['booked_seats'] < row['total_seats']:
                print(f"✅ Booking flight {row['flight_id']} for {parsed['name']}")
                doc_path = generate_itinerary_doc(parsed['from_city'], parsed['to_city'], travel_date, row['flight_id'], parsed['name'])
                send_email_with_gmail_api(doc_path, f"Flight Booking Confirmation - {row['flight_id']}", "Your itinerary is attached.")
                
                new_row = {
                    "passenger_name": parsed['name'],
                    "email": parsed['email'],
                    "flight_id": row['flight_id'],
                    "from_city": parsed['from_city'],
                    "to_city": parsed['to_city'],
                    "travel_date": travel_date
                }

                # Append to itinerary file
                if os.path.exists(ITINERARY_FILE):
                    itineraries = pd.read_excel(ITINERARY_FILE)
                    itineraries = pd.concat([itineraries, pd.DataFrame([new_row])], ignore_index=True)
                else:
                    itineraries = pd.DataFrame([new_row])

                itineraries.to_excel(ITINERARY_FILE, index=False)
                return

        print("❌ No flights available for booking.")
    except Exception as e:
        print(f"❌ Error in handle_booking: {e}")

def handle_rebooking(parsed):
    print("🔁 Rebooking intent detected. Processing...")
    try:
        itineraries = pd.read_excel(ITINERARY_FILE)
        if isinstance(parsed['current_date'], str):
            current_date = dateparser.parse(parsed['current_date']).date()
        else:
            current_date = parsed['current_date'].date()

        today = date.today()

        if current_date < today:
            print("❌ Cannot change past itineraries.")
            return
        
        match = itineraries[
            (itineraries['passenger_name'].str.lower() == parsed['name'].lower()) &
            #(itineraries['email'].str.lower() == parsed['email'].lower())
            (itineraries['from_city'].str.lower() == parsed['from_city'].lower()) &
            (itineraries['to_city'].str.lower() == parsed['to_city'].lower()) &
            (pd.to_datetime(itineraries['travel_date']).dt.date == current_date)
        ]

        if match.empty:
            print("❌ No matching passenger found in itinerary file.")
            return
        
        # Extract the passenger's email if not present in parsed
        if not parsed.get("email"):
            parsed["email"] = match.iloc[0]["email"]

        df = pd.read_excel(EXCEL_FILE)
        # Fix: Convert new_date only if it's a string
        if isinstance(parsed['new_date'], str):
            new_date = dateparser.parse(parsed['new_date']).date()
        else:
            new_date = parsed['new_date'].date()
        #new_date = dateparser.parse(parsed['new_date']).date()

        available = df[
            (df['from_city'].str.lower() == parsed['from_city'].lower()) &
            (df['to_city'].str.lower() == parsed['to_city'].lower()) &
            (pd.to_datetime(df['date']).dt.date == new_date)
        ]

        for _, row in available.iterrows():
            if row['booked_seats'] < row['total_seats']:
                print(f"✅ Rebooking on flight {row['flight_id']}")
                doc_path = generate_itinerary_doc(parsed['from_city'], parsed['to_city'], new_date, row['flight_id'], parsed['name'])
                send_email_with_gmail_api(doc_path, f"Flight Rebooking Confirmation - {row['flight_id']}", "Your updated itinerary is attached.")
                
                itineraries.loc[match.index, ['flight_id', 'from_city', 'to_city', 'travel_date']] = [row['flight_id'], parsed['from_city'], parsed['to_city'], new_date]
                itineraries.to_excel(ITINERARY_FILE, index=False)
                return

        print("❌ No available flights for rebooking.")
    except Exception as e:
        print(f"❌ Error in handle_rebooking: {e}")

def generate_itinerary_doc(from_city, to_city, date, flight_id, passenger_name):
    doc = Document()
    doc.add_heading("Flight Booking Confirmation", 0)
    doc.add_paragraph(f"Passenger: {passenger_name}")
    doc.add_paragraph(f"Flight ID: {flight_id}")
    doc.add_paragraph(f"From: {from_city}")
    doc.add_paragraph(f"To: {to_city}")
    doc.add_paragraph(f"Date: {date.strftime('%B %d, %Y')}")
    file_path = f"itinerary_booking_{flight_id}_{int(time.time())}.docx"
    doc.save(file_path)
    return file_path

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

    match = re.search(r"Policy:\s*([a-zA-Z_ ]+)", ai_output)
    policy_key = match.group(1).strip().lower().replace(" ", "_") if match else None
    if policy_key and policy_key in SOUTHWEST_POLICIES:
        doc.add_heading('Relevant Policy Information', level=1)
        doc.add_paragraph(SOUTHWEST_POLICIES[policy_key])
    else:
        doc.add_heading('Relevant Policy Information', level=1)
        doc.add_paragraph("Contact the airlines for more policy information")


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
# def stream_audio(exit_flag):
#     microphone_stream = aai.extras.MicrophoneStream(sample_rate=16_000)
#     #with microphone_stream as stream:
#         #while not exit_flag["value"]:
#             #try:
#     transcriber.stream(microphone_stream)
#             #except Exception as e:
#                 #print("🎤 Error streaming audio:", e)
#                 #break
#     while not exit_flag["value"]:
#         time.sleep(0.2)  # wait for stop signal
#     transcriber.close()  # stop streaming
#     print("🎤 Microphone stream closed.")
#     #transcriber.stream(microphone_stream)

def stream_audio(exit_flag):
    microphone_stream = aai.extras.MicrophoneStream(sample_rate=16_000)
    transcriber.stream(microphone_stream)
    transcriber.close()

    print("🎤 Microphone stream closed.")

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
def is_invalid(value):
    """Returns True if the value is empty, placeholder, or clearly invalid."""
    if not value or not isinstance(value, str):
        return True
    cleaned = value.strip().lower()
    return cleaned in {"", "n/a", "na", "none", "null", "-", "not provided", "(not provided)", "[customer's email]", "[to be provided by the customer]"}

def enrich_from_excel(parsed):
    if not parsed["name"]:
        return parsed

    try:
        df = pd.read_excel(ITINERARY_FILE)
        name = parsed.get("name")
        if not name:
            return parsed

        # query = df["passenger_name"].str.lower() == name.lower()


        # email = parsed.get("email")
        # if not is_invalid(email):
        #     query &= df["email"].str.lower() == email.strip().lower()

        # match = df[query]

        # if match.empty:
        #     print(f"❌ No matching itinerary for: {parsed['name']}")
        #     return parsed

        # if len(match) > 1:
        #     print(f"⚠️ Multiple matches found for {parsed['name']}, refine input.")
        #     return parsed  # avoid ambiguity
        # Refined matching using more fields
        query = (df["passenger_name"].str.lower() == name.lower())

        email = parsed.get("email")
        if not is_invalid(email):
            query &= df["email"].str.lower() == email.strip().lower()

        from_city = parsed.get("from_city")
        if not is_invalid(from_city):
            query &= df["from_city"].str.lower() == from_city.strip().lower()

        to_city = parsed.get("to_city")
        if not is_invalid(to_city):
            query &= df["to_city"].str.lower() == to_city.strip().lower()

        travel_date = parsed.get("travel_date")
        if not is_invalid(travel_date):
            try:
                travel_date_parsed = pd.to_datetime(travel_date).date()
                query &= pd.to_datetime(df["travel_date"]).dt.date == travel_date_parsed
            except:
                pass

        match = df[query]
        if match.empty:
            print(f"❌ No matching itinerary for: {parsed['name']}")
            return parsed

        if len(match) > 1:
            print(f"⚠️ Still multiple matches for {parsed['name']}, consider clarifying further.")
            return parsed  # still ambiguous

        row = match.iloc[0]
        print("✅ Match found in Excel:", row.to_dict())
        # parsed["email"] = parsed["email"] or row.get("email")
        # parsed["from_city"] = parsed["from_city"] or row.get("from_city")
        # parsed["to_city"] = parsed["to_city"] or row.get("to_city")
        # parsed["travel_date"] = parsed["travel_date"] or row.get("travel_date")
        # parsed["current_date"] = parsed["current_date"] or row.get("travel_date")
        for field in ["email", "from_city", "to_city", "travel_date", "current_date"]:
            if is_invalid(parsed[field]):
                parsed[field] = row.get(field if field != "current_date" else "travel_date")

    except Exception as e:
        print("❌ Excel enrichment failed:", e)

    return parsed

def append_complaint_to_excel(parsed):
    try:
        complaint_file = "Cleaned__Classified_American_Airlines_Reviews.csv"
        df = pd.read_csv(complaint_file) if os.path.exists(complaint_file) else pd.DataFrame(columns=["unique_id","AirlineName","OverallScore","Review","sentiment","category"])

        review_text = parsed["raw"]
        complaint_category = parsed.get("complaint_category", "other")
        sentiment = parsed.get("sentiment","").capitalize() or "Neutral"

        # Simple score: 1 (bad) for now; in future can use model scoring
        try:
            score = int(parsed.get("sentiment_score")) if parsed.get("sentiment_score") else 3
        except:
            score = 3

        # Calculate overallscore by category
        col_name = "OverallScore" if "OverallScore" in df.columns else "OverallScc"
        category_df = df[df["category"] == complaint_category]
        #overall_score = category_df["OverallScore"].mean() if not category_df.empty else score
        overall_score = category_df[col_name].mean() if not category_df.empty else score


        new_row = {
            "unique_id":str(uuid.uuid4()),
            "AirlineName":"American Airlines",
            "OverallScore":round(overall_score,2),
            "Review": review_text,
            "sentiment": sentiment,
            "category":complaint_category
        }

        updated_df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        updated_df.to_csv(complaint_file, index=False)
        print(f"✅ {'Feedback' if sentiment == 'Positive' else 'Complaint'} added to Excel under category: {complaint_category}.")

    except Exception as e:
        print("❌ Error appending complaint to Excel:", e)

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
        parsed = openai_summarize(full_transcript)
        parsed = enrich_from_excel(parsed)
        # Replace N/A fields in raw output with enriched values
        for key in ["email", "from_city", "to_city", "travel_date", "current_date"]:
            enriched_val = parsed.get(key)
            if enriched_val and isinstance(enriched_val, str):
                parsed["raw"] = parsed["raw"].replace(f"{key.replace('_', ' ').title()}: N/A", f"{key.replace('_', ' ').title()}: {enriched_val}")
        print("final parsed object: ",parsed)
        print("🧩 Parsed after enrichment:", parsed, flush=True)
        intent = parsed["intent"]

        if intent == "policy_info":
            file_path = export_to_word(full_transcript, parsed["raw"])
            subject = f"Your {parsed['policy'].replace('_', ' ').title()} Policy Information"
            body = f"Dear Customer,\n\nHere’s the summary of the policy information you requested.\n\nPlease find the document attached.\n\nRegards,\nAmerican Airlines"
            send_email_with_gmail_api(file_path, subject, body)

        elif intent == "booking":
            handle_booking(parsed)

        elif intent == "rebooking":
            handle_rebooking(parsed)
        
        elif intent == "complaint":
            empathy = parsed.get("empathy_response") or "We're sorry to hear about your experience."
            # Fallback if OpenAI didn't return a policy, try mapping from complaint category
            policy_key = parsed.get("policy")
            if policy_key:
                parsed["raw"] = re.sub(r"(?i)Policy:\s*.*", f"Policy: {policy_key}", parsed["raw"])
            if (not policy_key or policy_key.lower() == "n/a") and parsed.get("complaint_category"):
                category_map = {
                    "delayed flight": "change_policy",
                    "baggage issues": "baggage_policy",
                    "rude staff": "staff_complaints",
                    "long wait times": "change_policy",
                    "seat comfort": "change_policy",
                    "cancellation": "cancellation_policy",
                    "other": "rewards"
                }
                policy_key = category_map.get(parsed["complaint_category"].lower())
                parsed["policy"] = policy_key
                parsed["raw"] = parsed["raw"].replace("Policy: N/A", f"Policy: {policy_key}")
                # Ensure the "Policy:" line exists in raw for export_to_word() to pick it up
                # if "Policy:" in parsed["raw"]:
                #     parsed["raw"] = re.sub(r"(?i)Policy:\s*.*", f"Policy: {policy_key}", parsed["raw"])
                # else:
                #     insert_index = parsed["raw"].find("Summary:")
                #     if insert_index != -1:
                #         parsed["raw"] = parsed["raw"][:insert_index] + f"Policy: {policy_key}\n" + parsed["raw"][insert_index:]

            policy_text = SOUTHWEST_POLICIES.get(policy_key, "We will review your concern and get back to you shortly.")


            append_complaint_to_excel(parsed)

            # Format content
            message = f"""Dear {parsed.get('name', 'Customer')},

            Thank you for sharing your experience with us.

            {empathy}

            As per our policy, here is what you need to know:
            {policy_text}

            We value your feedback and are committed to improving your travel experience.

            Sincerely,
            American Airlines Support Team
            """
            # Export conversation summary
            # file_path = export_to_word(full_transcript, parsed["raw"])
            # send_email_with_gmail_api(file_path, "We’re Sorry About Your Experience", message)
            # Determine email subject based on sentiment
            sentiment = parsed.get("sentiment", "").strip().lower()
            if sentiment == "positive":
                subject = "Thank You for Your Positive Feedback"
            else:
                subject = "We’re Sorry About Your Experience"

            # Export conversation summary
            file_path = export_to_word(full_transcript, parsed["raw"])
            send_email_with_gmail_api(file_path, subject, message)
        
        elif intent == "feedback":
            subject = "Thank You for Your Positive Feedback"
            message = f"""Dear {parsed.get('name', 'Customer')},

            Thank you for your kind words and for flying with us. We’re thrilled to hear you had a great experience.

            Best regards,
            American Airlines Support Team
            """
            file_path = export_to_word(full_transcript, parsed["raw"])
            send_email_with_gmail_api(file_path, subject, message)
            append_complaint_to_excel(parsed)

        else:
            print("⚠️ Could not determine intent or incomplete info.")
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

if __name__ == "__main__":
    signal.signal(signal.SIGINT, signal_handler)
    print("🔌 Connecting to AssemblyAI...")
    transcriber.connect()
    print("🎙️ Streaming audio... Speak now.")

    stream_thread = threading.Thread(target=stream_audio)
    stream_thread.start()

    try:
        while not exit_requested:
            time.sleep(0.1)
    except KeyboardInterrupt:
        pass


