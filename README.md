# PPTX Inconsistency Checker

A Python tool that uses **Google Gemini 2.0 Flash** to detect **factual and logical inconsistencies** across PowerPoint slides.

## Features
- Detects:
  - Conflicting numerical data
  - Contradictory textual claims
  - Timeline mismatches
- Works on `.pptx` files (images in slides included as OCR-ready text if extracted before)
- Outputs a **clear, structured report** in the terminal

## Requirements
- Python 3.8+
- Google Gemini API key ([get one here](https://aistudio.google.com/app/apikey))

## Setup
1. Clone this repository:
   ```bash
   git clone https://github.com/yourusername/pptx-inconsistency-checker.git
   cd pptx-inconsistency-checker

2. Install dependencies:

pip install -r requirements.txt


3. Create a .env file:

cp .env.example .env
Edit .env and add your API key:

GEMINI_API_KEY=your_real_key_here

4.Run
python analyze_pptx.py path_to_your_presentation.pptx
