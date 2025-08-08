import sys
import re
import json
import requests
import os
from pptx import Presentation
from dotenv import load_dotenv  

# Load environment variables
load_dotenv()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
if not GEMINI_API_KEY:
    raise ValueError("GEMINI_API_KEY not found. Please set it in a .env file or environment variable.")

GEMINI_MODEL = "gemini-2.0-flash"
GEMINI_URL = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}"

# Gemini API Call
def call_gemini(prompt_text):
    headers = {"Content-Type": "application/json"}
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt_text}
                ]
            }
        ]
    }

    try:
        resp = requests.post(GEMINI_URL, headers=headers, data=json.dumps(payload))
        resp.raise_for_status()
        data = resp.json()
        return data["candidates"][0]["content"]["parts"][0]["text"]
    except Exception as e:
        print(f"Gemini API error: {e}")
        return None

# Extract text and numbers
def extract_text_and_numbers(pptx_path):
    prs = Presentation(pptx_path)
    slides_data = []
    for i, slide in enumerate(prs.slides, start=1):
        slide_text = []
        slide_numbers = []
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.strip()
                if text:
                    slide_text.append(text)
                    nums = re.findall(r"\d+(?:\.\d+)?", text)
                    slide_numbers.extend([float(n) for n in nums])
        slides_data.append({
            "slide_number": i,
            "text": " ".join(slide_text),
            "numbers": slide_numbers
        })
    return slides_data

# Find numeric inconsistencies
def find_numeric_issues(slides_data):
    issues = []
    number_map = {}
    for slide in slides_data:
        for num in slide["numbers"]:
            number_map.setdefault(num, []).append(slide["slide_number"])
    for num, slides in number_map.items():
        if len(slides) > 1 and len(set(slides)) > 1:
            issues.append(f"Number {num} appears on slides {slides}")
    return issues

# Main Analysis
def analyze_pptx(pptx_path):
    slides_data = extract_text_and_numbers(pptx_path)

    # Numeric checks
    numeric_issues = find_numeric_issues(slides_data)

    # Textual checks via Gemini
    all_text = "\n".join([f"Slide {s['slide_number']}: {s['text']}" for s in slides_data])
    prompt = f"""
    You are an AI that detects factual or logical inconsistencies across a PowerPoint deck.

    Presentation content:
    {all_text}

    Identify:
    - Conflicting numbers
    - Contradictory statements
    - Timeline mismatches
    Give a clear list with slide references.
    """
    gemini_result = call_gemini(prompt)

    # Output
    print("==== PPTX INCONSISTENCY REPORT ====")
    print(f"File: {pptx_path}")
    print(f"Slides parsed: {len(slides_data)}")
    print("\n---- Numeric Issues ----")
    if numeric_issues:
        for issue in numeric_issues:
            print("-", issue)
    else:
        print("No numeric issues found.")

    print("\n---- Textual Issues (Gemini) ----")
    if gemini_result:
        print(gemini_result)
    else:
        print("No textual issues detected or Gemini call failed.")

# Entry Point
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python analyze_pptx.py <path_to_pptx>")
        sys.exit(1)
    pptx_file = sys.argv[1]
    analyze_pptx(pptx_file)
