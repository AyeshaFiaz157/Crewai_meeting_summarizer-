# 🤖 AI Smart Meeting Summarizer & Action Item Generator

An automated, enterprise-grade multi-agent system built using **CrewAI** and **Google Gemini (gemini-2.5-flash)**. This tool extracts raw conversational text directly from meeting transcript PDFs, processes it through specialized AI agents, generates structured meeting minutes, and maintains a centralized, beautifully formatted Excel database tracker without overlapping historical data.

---

## 🌟 Key Features

* **PDF Transcript Parsing:** Automatically extracts unstructured conversational text from any local PDF file.
* **Multi-Agent Architecture (CrewAI):**
  * **The Analyst Agent:** Sifts through messy chat/transcripts, filters out small talk, and extracts core decisions and commitments.
  * **The Manager Agent:** Polishes analytical insights into corporate-grade Markdown summaries.
* **Centralized Excel Logging:** Appends dynamic records line-by-line into a single `all_meetings_tracker.xlsx` file.
* **Auto-Styling Formatting:** Implements automated cell alignment, column auto-fitting, and `Wrap Text` configurations using the `openpyxl` engine.
* **GitHub Secure:** Fully isolated architecture utilizing environment variables to ensure zero leakage of private API keys.

---

## 🛠️ Tech Stack & Libraries

* **Language:** Python 3.10+
* **AI Framework:** [CrewAI](https://github.com/crewAIInc/crewAI)
* **LLM Engine:** Google Gemini (via CrewAI LLM Component)
* **Data Core:** Pandas & Openpyxl (For advanced Excel compilation)
* **PDF Engine:** PyPDF

---

## 🚀 Installation & Setup Instructions

### 1. Clone the Repository
```bash
git clone [https://github.com/your-username/ai-meeting-summarizer.git](https://github.com/your-username/ai-meeting-summarizer.git)
cd ai-meeting-summarizer