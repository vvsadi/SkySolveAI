import streamlit as st
import requests
import time

st.set_page_config(page_title="Airline Voice Assistant", layout="centered")
st.title("🎤 Airline Voice Assistant")

if "listening" not in st.session_state:
    st.session_state.listening = False
if "transcript" not in st.session_state:
    st.session_state.transcript = ""
if "stop_triggered" not in st.session_state:
    st.session_state.stop_triggered = False

col1, col2 = st.columns([1, 4])
with col1:
    if st.button("🎙️ Start Listening"):
        res = requests.post("http://localhost:5000/start")
        if res.ok:
            st.session_state.listening = True
            st.session_state.transcript = ""
            st.session_state.stop_triggered = False
            st.success("✅ Listening started... Speak now.")
        else:
            st.error("Failed to start backend listener.")

    if st.button("⏹️ Stop Listening"):
        res = requests.post("http://localhost:5000/stop")
        if res.ok:
            st.session_state.listening = False
            st.session_state.stop_triggered = True
            st.success("✅ Assistant has processed your request.")
        else:
            st.error("Failed to stop backend listener.")

with col2:
    st.markdown("##### 📝 Live Transcription")
    transcript_box = st.empty()

if st.session_state.listening:
    placeholder = st.empty()
    while True:
        try:
            res = requests.get("http://localhost:5000/live-transcript")
            if res.ok:
                text = res.json().get("transcript", "")
                st.session_state.transcript = text
                transcript_box.markdown(f"**🗣️ {text}**")
            else:
                st.error("❌ Failed to fetch transcript.")
            time.sleep(1)

            # Check if the stop button has been pressed
            if st.session_state.stop_triggered:
                break
        except:
            st.error("❌ Backend not reachable.")
            break


if st.session_state.stop_triggered:
    st.info("📧 Please check your email for further communication.")
