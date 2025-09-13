import streamlit as st
import openpyxl
import tempfile
import os
import json
import re
from openai import OpenAI
from dotenv import load_dotenv

# Load environment variables
load_dotenv()
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
client = OpenAI(api_key=OPENAI_API_KEY)

st.set_page_config(page_title="Gradr: Voice Excel Marker", layout="centered")
st.title("Gradr: Voice Excel Marker")

# Step 1: Upload Excel
uploaded_file = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
if not uploaded_file:
    st.stop()

# Load workbook and select sheet
wb = openpyxl.load_workbook(uploaded_file)
sheets = wb.sheetnames
selected_sheet = st.selectbox("Select sheet", sheets)
assessment_number = st.number_input("Assessment number (1 = first assessment)", min_value=1, max_value=3, step=1)

ws = wb[selected_sheet]
st.write("Loaded sheet preview:")
preview = [[cell.value for cell in row[:7]] for row in ws.iter_rows(min_row=4, max_row=8)]
st.dataframe(preview)

# Initialize session state for tracking updates
if "updates_log" not in st.session_state:
    st.session_state.updates_log = []

if "excel_saved" not in st.session_state:
    st.session_state.excel_saved = False

while True:
    st.info("Record your instruction like: 'Set 24L-3018 to 9'")
    audio = st.audio_input("Speak now (max 10s)")
    if audio is None:
        break

    # Save audio to temp file
    with tempfile.NamedTemporaryFile(delete=False, suffix=".wav") as tmp_audio:
        tmp_audio.write(audio.getvalue())
        tmp_audio_path = tmp_audio.name

    # Transcribe
    with open(tmp_audio_path, "rb") as f:
        transcript = client.audio.transcriptions.create(
            model="whisper-1",
            file=f
        ).text

    st.write("You said:", transcript)

    # Parse
    parse_prompt = f"""
    You are a strict parser. 
    Your only job is to output valid JSON with keys \"roll_number\" and \"marks\".
    Rules:
    - Normalize roll_number to format like \"24L-3018\" (two digits, one capital letter, dash, four digits).
    - Always return JSON only, no text outside JSON.
    - If information is missing, set its value to null.

    Input: \"{transcript}\"
    Output format: {{"roll_number":"24L-3018","marks":10}}
    """

    chat = client.chat.completions.create(
        model="gpt-4",
        messages=[{"role": "user", "content": parse_prompt}]
    )

    parsed_json = json.loads(re.search(r"\{.*\}", chat.choices[0].message.content).group())
    roll = parsed_json["roll_number"]
    marks = parsed_json["marks"]

    if not roll or marks is None:
        st.error("Roll number or marks missing.")
        break

    st.write(f"Parsed → Roll: {roll}, Marks: {marks}")

    # Step 3: Update Excel (hardcoded structure)
    roll_col_idx = 1  # Column B
    mark_col_idx = 4 + (assessment_number - 1)  # E, F, G => 4,5,6
    updated = False

    for row in ws.iter_rows(min_row=5):
        cell_value = str(row[roll_col_idx].value).strip()
        if cell_value == roll:
            row[mark_col_idx].value = marks
            updated = True
            st.session_state.updates_log.append(f"✅ {roll} → {marks}")
            break

    if updated:
        st.success(f"Updated {roll} with marks {marks}")
    else:
        st.error("Roll number not found")

    if not st.button("Mark another", key=f"mark_{len(st.session_state.updates_log)}"):
        break

# Show all updates
if st.session_state.updates_log:
    st.write("### Updates made so far:")
    for item in st.session_state.updates_log:
        st.write(item)

    # Save Excel and offer download
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_out:
        wb.save(tmp_out.name)
        with open(tmp_out.name, "rb") as f:
            st.download_button("Download updated Excel", f, file_name="updated_marks.xlsx")