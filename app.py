import streamlit as st
import joblib
import PyPDF2
from docx import Document
import re
import nltk
from nltk.corpus import stopwords
import win32com.client
import os
import tempfile

st.set_page_config(
    page_title="Resume Classification System",
    page_icon="📄",
    layout="wide"
)

st.sidebar.title("Project Information")

st.sidebar.write("**Project:** Resume Classification")

st.sidebar.write("**Model:** Linear Support Vector Machine")

st.sidebar.write("**Features:** TF-IDF")

st.sidebar.write("**Supported Files:** PDF, DOCX, DOC")

st.title("📄 Resume Classification System")

st.markdown(
    "### Intelligent Resume Screening and Classification"
)

st.info(
    "Upload a candidate's resume to automatically identify the most suitable job category."
)

# Load the trained model
model = joblib.load("resume_svm_model.pkl")

# Load the TF-IDF vectorizer
tfidf = joblib.load("tfidf_vectorizer.pkl")

st.success("Model and vectorizer loaded successfully!")


st.subheader("Upload Candidate Resume")

uploaded_file = st.file_uploader(
    "Choose a resume file",
    type=["pdf", "docx", "doc"],
    help="Supported formats: PDF, DOCX, and DOC"
)

def extract_text(uploaded_file):

    if uploaded_file.name.lower().endswith(".pdf"):
        pdf_reader = PyPDF2.PdfReader(uploaded_file)

        text = ""

        for page in pdf_reader.pages:
            text += page.extract_text() or ""

        return text

    elif uploaded_file.name.lower().endswith(".docx"):
        document = Document(uploaded_file)

        text = ""

        for paragraph in document.paragraphs:
            text += paragraph.text + " "

        return text

    elif uploaded_file.name.lower().endswith(".doc"):

        with tempfile.NamedTemporaryFile(delete=False, suffix=".doc") as temp_file:
            temp_file.write(uploaded_file.getvalue())
            temp_path = temp_file.name

        word = win32com.client.DispatchEx("Word.Application")

        try:
            document = word.Documents.Open(temp_path, ReadOnly=True)
            text = document.Content.Text
            document.Close(False)
            return text

        finally:
            word.Quit()
            os.remove(temp_path)

stop_words = set(stopwords.words('english'))


def clean_text(text):

    text = text.lower()

    text = re.sub(r'[^a-zA-Z0-9\s]', ' ', text)

    text = re.sub(r'\s+', ' ', text).strip()

    text = ' '.join(
        word for word in text.split()
        if word not in stop_words
    )

    return text


if uploaded_file is not None:

    resume_text = extract_text(uploaded_file)

    st.subheader("Extracted Resume Text")

    st.write(resume_text)

    if not resume_text.strip():
        st.error("No text found in this resume. Please upload another file.")
        st.stop()
    
    cleaned_resume = clean_text(resume_text)

    resume_vector = tfidf.transform([cleaned_resume])

    prediction = model.predict(resume_vector)

    st.divider()

    st.subheader("Classification Result")

    st.success(f"Predicted Category: {prediction[0]}")

    st.balloons()

    st.divider()

    st.caption("Resume Classification System | Powered by Python, TF-IDF and Linear SVM")



