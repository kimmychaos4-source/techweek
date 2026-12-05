STUDYDASH AI REVIEWER - SETUP
============================

REQUIREMENTS
- Node.js 18 or newer
- An OpenAI API key with API billing/credits enabled
- Internet connection for AI generation and the existing CDN libraries

SETUP
1. Extract the complete ZIP into a new folder.
2. Install Node.js 18+ if it is not already installed.
3. Open the extracted folder in VS Code.
4. Copy .env.example and rename the copy to .env
5. Open .env and replace your_api_key_here with your own OpenAI API key.
   Do not share your key or upload the .env file publicly.
6. Open the VS Code terminal in this folder.
7. Run: npm start
8. Open: http://localhost:3000

HOW IT WORKS
- Add PDF, DOCX, PPTX, TXT, MD, CSV, TSV, JSON, or HTML files using the
  existing upload area. The app extracts readable text in your browser.
- After the file selection/drop finishes, StudyDash automatically sends the
  extracted text to the local server for AI reviewer generation.
- You can also click "Generate AI Reviewer" to generate again.
- The AI returns multiple-choice questions with answer keys and explanations.
- The generated questions replace the local draft and are used by the runner.

IMPORTANT
- This app sends extracted file text to the OpenAI API for processing. Do not
  upload private, confidential, or sensitive documents.
- Scanned/image-only PDFs may not contain extractable text; use OCR first.
- The server accepts up to 450,000 extracted characters per generation.
- AI generation requires API usage and may incur charges. The API key is kept
  on the local server and is never placed in browser JavaScript.
- Do not open index.html directly or use Live Server for AI mode. Run npm start
  and open http://localhost:3000 so the /api endpoint is available.
