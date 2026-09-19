from transformers import pipeline as summarizer_pipeline
from docx import Document

# Summarizer
summarizer = summarizer_pipeline("summarization", model="facebook/bart-large-cnn")

def summarize_text(text):
    summary = summarizer(text, max_length=130, min_length=30, do_sample=False)
    return summary[0]['summary_text']

def save_to_word(problem, solution, feedback, file_name="conversation_summary.docx"):
    doc = Document()
    doc.add_heading('Conversation Summary', 0)
    doc.add_heading('Problem:', level=1)
    doc.add_paragraph(problem)
    doc.add_heading('Solution:', level=1)
    doc.add_paragraph(solution)
    doc.add_heading('Customer Feedback:', level=1)
    doc.add_paragraph(feedback)
    doc.save(file_name)
