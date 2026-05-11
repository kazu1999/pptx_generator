# PptxGenJS Playground

A browser-based PowerPoint generation tool powered by [PptxGenJS](https://gitbrent.github.io/PptxGenJS/) and Claude AI (Anthropic). Chat with Claude to design your presentation, upload a reference `.pptx` to mimic its style, and preview & download slides — all in the browser.

## Features

- **AI Chat** — conversational interface that gathers your requirements, then auto-generates PptxGenJS code
- **PPTX Reference Upload** — upload any `.pptx` file; the app extracts its design (colors, fonts, layout, tables, images) and uses it as a style template while chatting for content
- **Live Preview** — slides render in-browser via HTML Canvas
- **Code Editor** — view and manually edit the generated JS before downloading
- **Pictet Brand Mode** — toggle to enforce Pictet brand guidelines (A4 landscape, Lardy fonts, exact color palette)
- **Japanese / CJK support** — prompts instruct Claude to use Meiryo font for CJK text in tables

## Project Structure

```
slide_playground/
├── server.js              # Express server + Claude API endpoints
├── package.json
├── .env                   # ANTHROPIC_API_KEY (not committed)
├── public/
│   ├── index.html
│   ├── css/
│   │   └── style.css
│   └── js/
│       ├── init.js        # App initialization, code pane toggle
│       ├── chat.js        # Chat UI, PPTX upload & mimic flow
│       ├── stream.js      # SSE stream consumer
│       ├── template.js    # Prompt mode state (General / Pictet)
│       ├── runner.js      # Executes generated PptxGenJS code
│       ├── preview.js     # Canvas slide preview renderer
│       ├── console.js     # In-browser console output
│       └── fix.js         # (legacy) code fix helpers
```

## API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/api/has-key` | Check if server has an API key configured |
| POST | `/api/chat` | Conversational slide requirements gathering |
| POST | `/api/generate` | Generate PptxGenJS code from a summary |
| POST | `/api/parse-pptx` | Parse a `.pptx` file → extract design JSON |
| POST | `/api/mimic-pptx` | Generate code matching an extracted design |
| POST | `/api/fix` | Fix / patch broken generated code |

## Setup

### 1. Install dependencies

```bash
npm install
```

### 2. Configure API key

Create a `.env` file:

```
ANTHROPIC_API_KEY=sk-ant-...
```

Or enter your key directly in the browser UI (it is never stored).

### 3. Start the server

```bash
node server.js
```

Open [http://localhost:3456](http://localhost:3456).

## Usage

### Generate from chat
1. Type what kind of presentation you want in the chat
2. Claude asks focused questions (topic, audience, key points)
3. Once enough info is gathered, code is generated and previewed automatically

### Mimic a reference PPTX
1. Click the 📎 button and upload any `.pptx` file
2. The app parses its design (colors, fonts, layout, tables, images, all slides)
3. Chat proceeds normally for content — style questions are skipped
4. Generated slides follow the reference design with your content

### Pictet mode
Toggle **General / Pictet** in the header to switch between free-form generation and strict Pictet brand guidelines.

## Requirements

- Node.js 18+
- Anthropic API key (Claude claude-opus-4-5)
