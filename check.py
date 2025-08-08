
import os
import argparse
import glob
from dotenv import load_dotenv
from PIL import Image
from pptx import Presentation
import requests
import base64


def configure_api():
    """Loads and configures the Google API key."""
    load_dotenv()
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        print("❌ ERROR: GEMINI_API_KEY not found.")
        print("Please create a .env file and add your key: GEMINI_API_KEY='your_key_here'")
        exit(1)
    return api_key



def extract_text_from_pptx(pptx_path):
    if not os.path.exists(pptx_path):
        print("f Warning: PPTX file not found at {pptx_path}. Skipping.")
        return {}
    try:
        prs = Presentation(pptx_path)
        slide_texts = {}
        for i, slide in enumerate(prs.slides):
            slide_number = i + 1
            text_runs = []
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    text_runs.append(" ".join(run.text for run in paragraph.runs))
            slide_texts[slide_number] = "\n".join(filter(None, text_runs))
        print(f" Extracted text from {len(slide_texts)} slides in the .pptx file.")
        return slide_texts
    except Exception as e:
        print(f" Error processing .pptx file '{pptx_path}': {e}")
        return {}

def extract_text_from_images(image_dir, api_key):
    image_files = sorted(glob.glob(os.path.join(image_dir, '*.png')) + 
                         glob.glob(os.path.join(image_dir, '*.jpg')))
    if not image_files:
        print(" No images (.png, .jpg) found in the specified directory. Skipping image analysis.")
        return {}

    print(" Analyzing slide images with Gemini Vision for additional text...")
    slide_texts = {}
    for i, image_path in enumerate(image_files):
        slide_number = i + 1
        try:
            with open(image_path, "rb") as img_file:
                image_base64 = base64.b64encode(img_file.read()).decode('utf-8')

            prompt = {
                "contents": [
                    {
                        "parts": [
                            {"text": "Extract all text you can see in this image. List every piece of text clearly and concisely."},
                            {"inline_data": {
                                "mime_type": "image/png" if image_path.endswith(".png") else "image/jpeg",
                                "data": image_base64
                            }}
                        ]
                    }
                ]
            }

            headers = {
                "Content-Type": "application/json",
                "X-goog-api-key": api_key
            }

            response = requests.post(
                "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent",
                headers=headers,
                json=prompt
            )

            if response.status_code == 200:
                result = response.json()
                text = result['candidates'][0]['content']['parts'][0]['text']
                slide_texts[slide_number] = text
                print(f"  - Processed image for Slide {slide_number}")
            else:
                print(f"Error {response.status_code} for image {image_path}: {response.text}")
                slide_texts[slide_number] = ""

        except Exception as e:
            print(f"Could not process image {image_path}: {e}")
            slide_texts[slide_number] = ""

    print(f" Extracted text from {len(slide_texts)} slide images.")
    return slide_texts

def combine_text_sources(pptx_text, image_text):
    combined_texts = {}
    all_slide_numbers = sorted(set(pptx_text.keys()) | set(image_text.keys()))
    for slide_number in all_slide_numbers:
        text_from_pptx = pptx_text.get(slide_number, "").strip()
        text_from_image = image_text.get(slide_number, "").strip()
        parts = []
        if text_from_pptx:
            parts.append(f"Text directly from slide:\n{text_from_pptx}")
        if text_from_image:
            parts.append(f"Text from slide image analysis:\n{text_from_image}")
        combined_texts[slide_number] = "\n\n".join(parts)
    return combined_texts

def build_analysis_prompt(all_slides_content):
    prompt_header = """
You are a meticulous assistant auditor named 'DeckChecker'. Your task is to analyze the content of a multi-slide presentation and identify any factual or logical inconsistencies *within the provided text*.

Analyze the following content, which is extracted from a presentation. Each slide's content is separated by '--- SLIDE [n] ---'.

Identify these specific types of inconsistencies:
1.  **Conflicting Numerical Data:** Different numbers for the same metric.
2.  **Contradictory Textual Claims:** Statements that directly contradict each other.
3.  **Timeline Mismatches:** Conflicting dates, phases, or sequences.

**Output Rules:**
- Your response **MUST** be in clean markdown format.
- Use this structure:
### ❗ Inconsistency Found: [Title]
* **Location 1 (Slide X):** Quote the exact text.
* **Location 2 (Slide Y):** Quote the exact text.
* **Conflict:** Explain the inconsistency.
- If no inconsistencies found, respond: ' No internal inconsistencies were found.'
---
"""
    content_string = "\n\n".join(
        f"--- SLIDE {num} ---\n{text}" for num, text in all_slides_content.items()
    )
    return prompt_header + content_string

def analyze_with_gemini(full_prompt, api_key):
    print("\nSubmitting full presentation text to Gemini for inconsistency analysis...")
    try:
        payload = {
            "contents": [
                {"parts": [{"text": full_prompt}]}
            ]
        }
        headers = {
            "Content-Type": "application/json",
            "X-goog-api-key": api_key
        }
        response = requests.post(
            "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent",
            headers=headers,
            json=payload
        )
        if response.status_code == 200:
            result = response.json()
            return result['candidates'][0]['content']['parts'][0]['text']
        else:
            return f" API Error {response.status_code}: {response.text}"
    except Exception as e:
        return f" An error occurred during Gemini API call: {e}"



def main():
    parser = argparse.ArgumentParser(description="DeckChecker AI: Analyze PowerPoint decks for inconsistencies.")
    parser.add_argument("pptx_file", help="Path to the .pptx file")
    parser.add_argument("image_dir", help="Path to the directory containing slide images")
    args = parser.parse_args()

    api_key = configure_api()
    pptx_text = extract_text_from_pptx(args.pptx_file)
    image_text = extract_text_from_images(args.image_dir, api_key)

    if not pptx_text and not image_text:
        print(" No content extracted. Aborting.")
        return

    all_content = combine_text_sources(pptx_text, image_text)
    full_prompt = build_analysis_prompt(all_content)
    result = analyze_with_gemini(full_prompt, api_key)

    print("\n" + "="*60)
    print("           DeckChecker AI Analysis Report")
    print("="*60 + "\n")
    print(result)
    print("\n" + "="*60)

if __name__ == "__main__":
    main()
