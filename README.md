# STAR AI

**STAR AI** is a full-stack AI chatbot web application built with **HTML5**, **CSS3**, **Vanilla JavaScript** (combined into a single `public/index.html` file), **Node.js**, **Express.js**, and the **Google Gemini API**.

## Features

- **Chat & Streaming**: Real-time SSE streaming responses, Stop generating, Regenerate, Edit user messages, Enter to send (`Shift + Enter` for new line), Copy response, and Download conversation (`.txt`).
- **Interface**: Dark navy, yellow, and white palette with Dark and Light modes, custom star logo, collapsible desktop sidebar / mobile drawer, searchable chat history, inline rename, delete, and confirmation-guarded clear all.
- **Settings Panel**: Theme, font size, model selector (fetched from `/api/models`), response style (`Simple`, `Professional`, `Detailed`, `Exam`), response language, voice input language, text-to-speech toggle, clear/delete actions, and reset settings (saved in `localStorage`).
- **Image Analysis**: Attach or drag-and-drop JPG, JPEG, PNG, and WebP images (up to 5 MB) with live previews, remove controls, visual Q&A, and text extraction.
- **Document Processing**: Real backend parsing for PDF (up to 10 MB, analyzed natively), Word `.docx`, Excel `.xlsx`, `.csv`, and `.txt` files with upload status indicators and automatic temporary file cleanup.
- **Voice Features**: Browser speech-to-text microphone input (English, Telugu, Hindi) with recording indicator and editable transcript, plus text-to-speech read-aloud and stop controls.
- **Formatting & Security**: Safe HTML-escaped Markdown renderer, syntax-highlighted code blocks with copy button, tables, lists, server-side API key protection, rate limiting, MIME/magic-byte upload validation, and strict path confinement.

## Project Structure

```text
star-ai/
├── public/
│   └── index.html
├── server.js
├── package.json
├── .env.example
├── .gitignore
└── README.md
```

## Setup & Running Locally

1. **Install dependencies**

   ```bash
   npm install
   ```

2. **Configure environment variables**

   Copy `.env.example` to `.env` and add your Gemini API key:

   ```env
   GEMINI_API_KEY=YOUR_API_KEY
   GEMINI_MODEL=gemini-3.5-flash-lite
   PORT=3000
   ```

3. **Start the server**

   ```bash
   npm start
   ```

4. **Open in your browser**

   Visit `http://localhost:3000`.

## API Endpoints

- `GET /api/health` — Service health check
- `GET /api/models` — Lists available Gemini models and the active default
- `POST /api/upload` — Validates, verifies file signatures, parses uploaded images/documents, deletes temp files immediately, and returns attachment metadata
- `DELETE /api/upload/:id` — Removes a staged attachment from server memory
- `POST /api/chat` — Handles multi-turn chat, multimodal attachments, style/language instructions, and real-time SSE streaming (`stream: true`)
