# 📊 DeckChecker AI

DeckChecker AI is a Python-based tool that uses **Gemini AI** to automatically detect factual or logical inconsistencies in PowerPoint presentations. It combines text extraction from `.pptx` files and image-based slide analysis to identify issues such as conflicting numbers, timeline mismatches, and contradictory claims.

---

## Features

-  Extracts text from PowerPoint slides (.pptx)
-  Analyzes slide images using Gemini Vision
- Identifies inconsistencies like:
  - Conflicting data (numbers, metrics)
  - Timeline mismatches
  - Contradictory textual claims
-  Outputs a detailed markdown-style report

---


- Python 3.8 or higher
- Google Gemini API Key
- The following Python libraries:
  - `python-pptx`
  - `python-dotenv`
  - `pillow`
  - `requests`

---



1. **Clone or download this repo**:
   ```bash
   cd D:\deck_checker
