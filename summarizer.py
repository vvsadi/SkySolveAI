import openai
from db_config import get_db_connection
from docx import Document
import os
from dotenv import load_dotenv

load_dotenv()
openai.api_key = os.getenv("OPENAI_API_KEY")

def summarize_conversation(conversation_id, convo_text):
    prompt = f"Conversation:\n{convo_text}\nSummarize with: Problem Statement, Solution Provided, Customer Feedback."
    response = openai.ChatCompletion.create(
        model="gpt-3.5-turbo",
        messages=[{"role": "system", "content": "You summarize customer support chats."},
                  {"role": "user", "content": prompt}],
        max_tokens=200,
        temperature=0.5
    )
    summary = response.choices[0].message.content.strip()

    db = get_db_connection()
    cursor = db.cursor()
    cursor.execute("UPDATE conversations SET summary=%s WHERE conversation_id=%s", (summary, conversation_id))

    doc = Document()
    doc.add_heading('Conversation Summary', 0)
    doc.add_paragraph(summary)
    doc.save(f"conversation_{conversation_id}_summary.docx")

    print(f"[SUMMARY] Saved for conversation {conversation_id}")
