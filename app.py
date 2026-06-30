import os
import sys
import datetime
from dotenv import load_dotenv
from pypdf import PdfReader
import pandas as pd
from crewai import Agent, Task, Crew, Process, LLM

# 1. Environment aur API Keys load karein
load_dotenv()

# 2. Gemini LLM Configure karein
gemini_llm = LLM(
    model="gemini/gemini-2.5-flash",
    temperature=0.2,
    api_key=os.getenv("GEMINI_API_KEY")
)

# --------------------------------------------------------
# Helper Function: PDF Se Text Extract Karne Ke Liye
# --------------------------------------------------------
def extract_text_from_pdf(pdf_path):
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"Oops! '{pdf_path}' file nahi mili. Please check karein ke file isi folder me hai ya nahi.")
    
    reader = PdfReader(pdf_path)
    extracted_text = ""
    for page in reader.pages:
        text = page.extract_text()
        if text:
            extracted_text += text + "\n"
    return extracted_text

# --------------------------------------------------------
# Helper Function: Central Tracker (Excel .xlsx) Me Save/Format Karne Ke Liye
# --------------------------------------------------------
def log_meeting_to_central_tracker(meeting_title, summary_text):
    tracker_file = "all_meetings_tracker.xlsx"
    current_date = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    
    # Naya data format (Bullet points aur paragraphs ke sath save hoga)
    new_entry = {
        "Date & Time": [current_date],
        "Meeting Title": [meeting_title],
        "Summary Highlights": [summary_text.strip()]
    }
    df_new = pd.DataFrame(new_entry)
    
    # Agar file pehle se maujood hai toh load karein, warna nayi banayein
    if os.path.exists(tracker_file):
        df_existing = pd.read_excel(tracker_file)
        df_updated = pd.concat([df_existing, df_new], ignore_index=True)
    else:
        df_updated = df_new

    # Excel file write karein aur automatic styling apply karein
    with pd.ExcelWriter(tracker_file, engine="openpyxl") as writer:
        df_updated.to_excel(writer, index=False, sheet_name="Meetings Log")
        
        workbook = writer.book
        worksheet = writer.sheets["Meetings Log"]
        
        # Excel Column Formatting (Wrap Text aur Automatic Width adjustment)
        for col in worksheet.columns:
            max_len = 0
            col_letter = col[0].column_letter
            for cell in col:
                if cell.value:
                    # Column C (Summary Highlights) ko Wrap Text aur fix width 60 dena hai
                    if col_letter == 'C': 
                        cell.alignment = cell.alignment.copy(wrap_text=True, vertical="top")
                        worksheet.column_dimensions[col_letter].width = 60
                    else:
                        cell.alignment = cell.alignment.copy(vertical="top")
                        max_len = max(max_len, len(str(cell.value)))
            
            if col_letter != 'C':
                worksheet.column_dimensions[col_letter].width = max(max_len + 3, 15)

    print(f"\n📊 Central Excel tracker '{tracker_file}' me beautifully formatted record save ho gaya hai!")

# --------------------------------------------------------
# 3. CrewAI Agents Definition
# --------------------------------------------------------
analyst_agent = Agent(
    role="Senior Meeting Analyst",
    goal="Meticulously analyze raw meeting transcripts to extract core discussion points, decisions, and assigned responsibilities.",
    backstory=(
        "You are an expert at reading between the lines of messy, conversational text. "
        "Your job is to sift through raw transcripts extracted from PDFs, filter out small talk, "
        "and precisely track who promised to do what."
    ),
    llm=gemini_llm,
    verbose=True,
    allow_delegation=False
)

manager_agent = Agent(
    role="Executive Project Manager",
    goal="Transform raw analytical findings into a highly polished, professional executive summary and a clear action-item matrix.",
    backstory=(
        "You are a seasoned corporate leader who values clarity and brevity. "
        "You take raw analytical insights and structure them into corporate-grade summaries."
    ),
    llm=gemini_llm,
    verbose=True,
    allow_delegation=False
)

# --------------------------------------------------------
# 4. CrewAI Tasks Definition
# ---------------------------------------------------/-----
analysis_task = Task(
    description=(
        "Analyze the following raw meeting transcript text extracted from the PDF:\n\n"
        "--- START OF TRANSCRIPT ---\n"
        "{meeting_transcript}\n"
        "--- END OF TRANSCRIPT ---\n\n"
        "Identify all major topics discussed, key decisions made, and tasks assigned to individuals."
    ),
    expected_output="A detailed internal breakdown structured by topic, including a raw list of commitments.",
    agent=analyst_agent
)

summarization_task = Task(
    description=(
        "Review the analysis provided by the Senior Meeting Analyst. "
        "Transform it into a formal, corporate-grade executive summary. "
        "Followed by the summary, create an 'Action Items' section using clear bullet points. "
        "Format: [Owner] - [Task Description]."
    ),
    expected_output=(
        "A professionally formatted markdown document containing:\n"
        "1. ## Executive Summary\n"
        "2. ## Key Decisions Made\n"
        "3. ## Action Items"
    ),
    agent=manager_agent,
    output_file="meeting_minutes.md"
)

meeting_crew = Crew(
    agents=[analyst_agent, manager_agent],
    tasks=[analysis_task, summarization_task],
    process=Process.sequential,
    verbose=True
)

# --------------------------------------------------------
# 5. Main Execution (Dynamic Inputs via Terminal)
# --------------------------------------------------------
if __name__ == "__main__":
    
    # Agar user terminal me direct details de: python app.py file.pdf "Title"
    if len(sys.argv) > 1:
        pdf_filename = sys.argv[1]
        meeting_topic = sys.argv[2] if len(sys.argv) > 2 else "Untitled Meeting"
    else:
        # Agar terminal arguments khali hain, toh user se prompt poochega
        print("--- 🛠️ AI Meeting Summarizer Setup ---")
        pdf_filename = input("📝 PDF File ka naam enter karein (e.g., D:\\file.pdf): ").strip()
        meeting_topic = input("📌 Meeting ka Title/Agenda kya hai?: ").strip()
        if not meeting_topic:
            meeting_topic = "Untitled Meeting"

    print(f"\n📖 PDF '{pdf_filename}' se text extract ho raha hai...")
    
    try:
        # Step 1: Extract Text from PDF Path
        raw_transcript = extract_text_from_pdf(pdf_filename)
        
        print(f"🚀 Gemini Crew processing start for: '{meeting_topic}'")
        
        # Step 2: Run CrewAI Workflow
        crew_output = meeting_crew.kickoff(inputs={"meeting_transcript": raw_transcript})
        final_result_text = str(crew_output)

        # Step 3: Central Excel tracker me entry save/format karein
        log_meeting_to_central_tracker(meeting_topic, final_result_text)
        
        print("\n✅ Process Finished! 'meeting_minutes.md' and central Excel tracker (.xlsx) are successfully updated.")
        
    except Exception as e:
        print(f"\n❌ Error encountered: {e}")