from flask import Flask, request, jsonify
from flask_cors import CORS
import threading
import time
import signal
import os
import re
from transcription import (
    transcriber, stream_audio, transcript_accumulator,
    signal_handler, openai_summarize, enrich_from_excel,
    handle_booking, handle_rebooking, export_to_word,
    send_email_with_gmail_api, append_complaint_to_excel
)

app = Flask(__name__)
CORS(app)

stream_thread = None
exit_flag = {"value": False}

@app.route("/start", methods=["POST"])
def start_listening():
    global stream_thread
    transcript_accumulator.transcript = ""
    exit_flag["value"] = False
    transcriber.connect()
    stream_thread = threading.Thread(target=stream_audio, args=(exit_flag,))
    stream_thread.start()
    return jsonify({"message": "Listening started"}), 200

@app.route("/stop", methods=["POST"])
def stop_listening():
    global stream_thread
    exit_flag["value"] = True
    try:
        transcriber.stop()
    except Exception:
        pass
    time.sleep(1)

    transcript = transcript_accumulator.transcript.strip()
    if not transcript:
        return jsonify({"message": "No speech detected."}), 200

    parsed = openai_summarize(transcript)
    parsed = enrich_from_excel(parsed)

    for key in ["email", "from_city", "to_city", "travel_date", "current_date"]:
        enriched_val = parsed.get(key)
        if enriched_val and isinstance(enriched_val, str):
            parsed["raw"] = parsed["raw"].replace(f"{key.replace('_', ' ').title()}: N/A", f"{key.replace('_', ' ').title()}: {enriched_val}")

    intent = parsed.get("intent")

    if intent == "policy_info":
        file_path = export_to_word(transcript, parsed["raw"])
        subject = f"Your {parsed['policy'].replace('_', ' ').title()} Policy Information"
        body = f"Dear Customer,\n\nHere’s the summary of the policy information you requested.\n\nPlease find the document attached.\n\nRegards,\nAmerican Airlines"
        send_email_with_gmail_api(file_path, subject, body)

    elif intent == "booking":
        handle_booking(parsed)

    elif intent == "rebooking":
        handle_rebooking(parsed)

    elif intent == "complaint":
        empathy = parsed.get("empathy_response") or "We're sorry to hear about your experience."
        if not parsed.get("policy") or parsed["policy"].lower() == "n/a":
            category_map = {
                "delayed flight": "change_policy",
                "baggage issues": "baggage_policy",
                "rude staff": "staff_complaints",
                "long wait times": "change_policy",
                "seat comfort": "change_policy",
                "cancellation": "cancellation_policy",
                "other": "rewards"
            }
            complaint_cat = parsed.get("complaint_category", "").lower()
            policy_key = category_map.get(complaint_cat)
            if policy_key:
                parsed["policy"] = policy_key
                # 🧩 Insert it into the raw OpenAI output if missing
                if "Policy:" in parsed["raw"]:
                    parsed["raw"] = re.sub(r"(?i)Policy:\s*.*", f"Policy: {policy_key}", parsed["raw"])
                else:
                    insert_index = parsed["raw"].find("Summary:")
                    if insert_index != -1:
                        parsed["raw"] = parsed["raw"][:insert_index] + f"Policy: {policy_key}\n" + parsed["raw"][insert_index:]
        append_complaint_to_excel(parsed)
        file_path = export_to_word(transcript, parsed["raw"])
        send_email_with_gmail_api(file_path, "We’re Sorry About Your Experience", empathy)

    print("\n✅ Stopped listening. Returning to prompt...")
    os._exit(0)  # clean exit

@app.route("/live-transcript", methods=["GET"])
def get_transcript():
    return jsonify({"transcript": transcript_accumulator.transcript.strip()}), 200

if __name__ == "__main__":
    signal.signal(signal.SIGINT, signal_handler)
    app.run(host="0.0.0.0", port=5000)
