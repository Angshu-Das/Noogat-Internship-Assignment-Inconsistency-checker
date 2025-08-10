import argparse
from pptx import Presentation
import google.generativeai as genai

# Configure Gemini
GEMINI_API_KEY = "api-key"
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel('gemini-1.5-flash')

def extract_text_from_slide(slide):
    """Gets all text from a PowerPoint slide"""
    text = []
    for shape in slide.shapes:
        if hasattr(shape, "text"):
            text.append(shape.text.strip())
    return "\n".join(text)

def analyze_text(text):
    """Uses Gemini to check for inconsistencies"""
    prompt = """Analyze this PowerPoint text and identify exactly:
    1. NUMERICAL: Conflicting numbers/calculations
    2. TEXTUAL: Contradictory statements
    3. TIMELINE: Date mismatches
    Format findings as:
    - [ISSUE TYPE] Description (Slide X vs Slide Y)
    - [CONFIDENCE] High/Medium/Low
    Return "No issues found" if nothing detected."""
    response = model.generate_content(prompt + text)
    return response.text

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("pptx_file", help="Path to PowerPoint file")
    args = parser.parse_args()
    
    print(f"\n?? Analyzing {args.pptx_file}...\n")
    presentation = Presentation(args.pptx_file)
    
    for i, slide in enumerate(presentation.slides):
        text = extract_text_from_slide(slide)
        if text:  # Only analyze slides with text
            print(f"=== Slide {i+1} ===")
            analysis = analyze_text(text)
            print(analysis + "\n")

if __name__ == "__main__":
    main()