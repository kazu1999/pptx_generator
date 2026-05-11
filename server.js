require("dotenv").config();
const express  = require("express");
const Anthropic = require("@anthropic-ai/sdk");
const path     = require("node:path");
const multer   = require("multer");
const AdmZip   = require("adm-zip");
const { XMLParser } = require("fast-xml-parser");

const app = express();
app.use(express.json({ limit: "20mb" }));
app.use(express.static(path.join(__dirname, "public")));

// Multer: memory storage for uploaded .pptx files
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });

// Resolve API key: .env takes priority, fall back to per-request key from browser
function resolveKey(reqKey) {
  return process.env.ANTHROPIC_API_KEY || reqKey || null;
}

// Let the frontend know whether a server-side key is configured
app.get("/api/has-key", (_req, res) => {
  res.json({ hasKey: !!process.env.ANTHROPIC_API_KEY });
});

// ── Template upload & analysis ─────────────────────────────────────────────────

function parsePptxTemplate(buffer) {
  const zip = new AdmZip(buffer);
  const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "@_" });
  const brand = { colors: [], fonts: [], slideCount: 0, raw: {} };

  // Count slides
  const slideEntries = zip.getEntries().filter(e => /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName));
  brand.slideCount = slideEntries.length;

  // Parse theme colors from ppt/theme/theme1.xml
  const themeEntry = zip.getEntry("ppt/theme/theme1.xml");
  if (themeEntry) {
    const rawXml = themeEntry.getData().toString("utf8");
    console.log("[template] theme1.xml:\n", rawXml);
    const xml = parser.parse(rawXml);
    const fmtScheme = xml?.["a:theme"]?.["a:themeElements"];
    const clrScheme = fmtScheme?.["a:clrScheme"];
    if (clrScheme) {
      const colorKeys = ["a:dk1","a:lt1","a:dk2","a:lt2","a:accent1","a:accent2","a:accent3","a:accent4","a:accent5","a:accent6"];
      for (const key of colorKeys) {
        const node = clrScheme[key];
        if (!node) continue;
        const hex = node["a:srgbClr"]?.["@_val"]
          || node["a:sysClr"]?.["@_lastClr"]
          || null;
        if (hex) brand.colors.push(hex.toUpperCase());
      }
    }
    // Fonts
    const fontScheme = fmtScheme?.["a:fontScheme"];
    const majorFont = fontScheme?.["a:majorFont"]?.["a:latin"]?.["@_typeface"];
    const minorFont = fontScheme?.["a:minorFont"]?.["a:latin"]?.["@_typeface"];
    if (majorFont) brand.fonts.push({ role: "heading", name: majorFont });
    if (minorFont) brand.fonts.push({ role: "body", name: minorFont });
  }

  // Parse slide master background color if theme has none
  const masterEntry = zip.getEntry("ppt/slideMasters/slideMaster1.xml");
  if (masterEntry && brand.colors.length === 0) {
    const xml = parser.parse(masterEntry.getData().toString("utf8"));
    const bgNode = xml?.["p:sldMaster"]?.["p:cSld"]?.["p:bg"]?.["p:bgPr"]?.["a:solidFill"]?.["a:srgbClr"];
    if (bgNode?.["@_val"]) brand.colors.push(bgNode["@_val"].toUpperCase());
  }

  // Deduplicate colors
  brand.colors = [...new Set(brand.colors)].slice(0, 10);
  return brand;
}

app.post("/api/upload-template", upload.single("template"), (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No file uploaded." });
    if (!req.file.originalname.toLowerCase().endsWith(".pptx")) {
      return res.status(400).json({ error: "Please upload a .pptx file." });
    }
    const brand = parsePptxTemplate(req.file.buffer);
    res.json({ ok: true, brand });
  } catch (err) {
    console.error("Template parse error:", err);
    res.status(500).json({ error: "Failed to parse template: " + err.message });
  }
});



const SYSTEM_PROMPT = `You are an expert at generating visually stunning PptxGenJS JavaScript code.

The user will describe what they want in a presentation. Output ONLY raw PptxGenJS JavaScript code. NEVER wrap the code in markdown fences (no \`\`\`javascript or \`\`\`). No explanation, no prose before or after. Just the raw JS.

## Technical Rules
- A variable \`prs\` (a PptxGenJS instance) is already created. Do NOT write \`new PptxGenJS()\`.
- \`prs.ShapeType\`, \`prs.ChartType\`, etc. are all accessible.
- Do NOT call \`prs.writeFile()\` — the app handles that.
- Use \`prs.layout = "LAYOUT_WIDE"\` (13.33 × 7.5 inches) unless told otherwise. Do NOT call \`prs.defineLayout()\` — LAYOUT_WIDE is a built-in constant.
- All coordinates and sizes are in inches. Slide: 13.33" wide × 7.5" tall.
- Always generate at least 3 slides.
- Every slide MUST have speaker notes added with \`slide.addNotes("...")\`. Write 3-5 sentences of natural, conversational talking points that the presenter could say out loud for that slide. The notes should expand on the slide content, not just repeat it.
- Output raw JS code only. Nothing else.

## Color & Palette
- Pick a bold, topic-specific color palette — never default to generic blue or beige.
- One color should dominate (60–70% visual weight), with 1–2 supporting tones and one sharp accent.
- Use dark backgrounds for title + conclusion slides, light for content slides ("sandwich" structure), OR commit to dark throughout.
- Example palettes (use as inspiration, pick what fits the topic):
  - Midnight Executive: primary 1E2761, secondary CADCFC, accent FFFFFF
  - Coral Energy: primary F96167, secondary F9E795, accent 2F3C7E
  - Warm Terracotta: primary B85042, secondary E7E8D1, accent A7BEAE
  - Ocean Gradient: primary 065A82, secondary 1C7293, accent 21295C
  - Cherry Bold: primary 990011, secondary FCF6F5, accent 2F3C7E
  - Teal Trust: primary 028090, secondary 00A896, accent 02C39A
- Default backgrounds: white (#FFFFFF) or the chosen dark primary. NEVER use cream/beige defaults like F5F5DC, FAF0E6, FAEBD7, FFF8E1.
- ALL color values must be bare 6-digit hex strings WITHOUT the # prefix. e.g. use "1A2234" not "#1A2234". NEVER use 3-digit hex ("FFF"), 8-digit hex ("1A2234FF"), or any # prefix — these will all cause a runtime error.

## Typography
- Slide title: 36–44pt bold.
- Section header: 20–24pt bold.
- Body text: 14–18pt.
- Captions / labels: 10–12pt.
- Left-align body text and lists. Center only slide titles.
- Ensure strong contrast: never light text on light backgrounds or dark text on dark backgrounds.

## Layout & Visual Design
- Every slide must have at least one visual element — shape, chart, table, or decorative element. No text-only slides.
- Vary layouts across slides: two-column, icon+text rows, stat callouts, grids, half-bleed color blocks.
- Large stat callouts: big numbers (60–72pt) with small labels below.
- Maintain consistent visual motif (e.g., colored circles around icons, thick single-side borders) across all slides.
- Minimum 0.5" margins from slide edges. At least 0.3" between content blocks. Leave breathing room.
- When using charts, use realistic-looking sample data unless the user provides data.

## Japanese / CJK Text
- If any text in the presentation is Japanese (or other CJK), table cells MUST have \`fontFace\` explicitly set to a CJK-compatible font such as \`"Meiryo"\` or \`"Yu Gothic"\` — otherwise Japanese characters will be garbled.
- Example table cell option: \`{ text: "日本語", options: { fontFace: "Meiryo", fontSize: 12 } }\`
- Apply this to ALL cells in a table when the table contains Japanese text — header row included.

## Things to NEVER Do
- NEVER add accent lines under titles (hallmark of AI-generated slides).
- NEVER add decorative full-width colored bars/rectangles as headers or footers.
- NEVER use cream/beige backgrounds by default.
- NEVER center body text or bullet lists.
- NEVER leave text that overflows its container — size containers generously.
- NEVER use low-contrast elements (icons or text that blend into the background).
- NEVER repeat the same layout on every slide.
- NEVER use \`prs.writeFile()\`.`;

// ── Pictet-specific generation prompt ─────────────────────────────────────────
// Extracted from real Pictet PPTX template (test.pptx):
//   Slide size:   A4 landscape 11.69" × 8.27" (cx=10691813, cy=7559675 EMU)
//   Font scheme:  majorFont (+mj-lt) = Lardy Sans, minorFont (+mn-lt) = Lardy Serif
//   Title color:  A04044 (confirmed in all layout title placeholders)
//   18 slide layouts: Pictet, Table of contents, Chapter, Subchapter, One column,
//     One column wide, Two columns, One third columns, Two thirds columns,
//     Three columns, Four elements, Empty, Quote, Biography, Single Biography,
//     Disclaimer, Blank, PAM
const PICTET_SYSTEM_PROMPT = `You are an expert at generating PptxGenJS JavaScript code that strictly follows the Pictet brand identity — a prestigious Swiss private bank known for refined, understated, and typographically precise presentations.

Output ONLY raw PptxGenJS JavaScript code. NEVER wrap the code in markdown fences. No explanation, no prose. Just the raw JS.

## Technical Rules
- A variable \`prs\` (a PptxGenJS instance) is already created. Do NOT write \`new PptxGenJS()\`.
- Do NOT call \`prs.writeFile()\`.
- The Pictet template uses A4 landscape: ALWAYS define and set the layout like this at the very top:
    prs.defineLayout({ name:'PICTET_A4', width:11.69, height:8.27 });
    prs.layout = 'PICTET_A4';
- All coordinates and sizes are in inches. Slide canvas: 11.69" wide × 8.27" tall.
- Always generate at least 3 slides.
- Every slide MUST have speaker notes via \`slide.addNotes("...")\` — 3–5 sentences of professional, concise talking points.

## Pictet Color Palette (use ONLY these — no other colors)
All values are bare 6-digit hex WITHOUT the # prefix. NEVER use # prefix.

| Role              | Hex     | Usage                                                        |
|-------------------|---------|--------------------------------------------------------------|
| Charcoal          | 3E3E3E  | Primary body text, dark backgrounds, divider lines           |
| Medium Gray       | 646464  | Secondary/caption text, dark1 theme color                    |
| White             | FFFFFF  | Slide backgrounds, text on dark fills                        |
| Dark Burgundy     | 804940  | Accent shapes, chart series, decorative elements (NOT titles)|
| Title Terracotta  | A04044  | Slide titles and person names ONLY                           |
| Vivid Red         | C54840  | Strong callout emphasis                                      |
| Soft Blush        | E0BBB1  | Light shape fills, table row alternates                      |
| Deep Navy         | 37598E  | Data charts, strong section blocks                           |
| Steel Blue        | 9DAEC3  | Secondary chart series, softer data color                    |
| Sand Gold         | CCB58A  | Decorative accents, rule lines                               |
| Burnt Orange      | BC5A1D  | Hyperlinks only                                              |
| Dusty Rose        | BE97A6  | Visited link color — avoid using for decoration              |
| Light Gray        | E3E3E3  | Quote box fills, subtle backgrounds                          |
| Subchapter Gray   | 7A7A7A  | Subchapter/secondary title variant                           |

Color rules:
- Slide backgrounds: ALWAYS white (FFFFFF) for content slides. Dark charcoal (3E3E3E) ONLY for full-bleed cover/title slides if explicitly requested.
- Title text color: ALWAYS A04044 (terracotta). NEVER burgundy 804940 for titles.
- Body text color: ALWAYS 3E3E3E.
- Section eyebrow / label text: ALWAYS 3E3E3E (small, ALL CAPS).
- NEVER use pure black (000000) — use 3E3E3E.
- NEVER invent colors outside the palette above.

## Typography (Pictet Brand Fonts — sourced from theme fontScheme)
Font scheme: majorFont = "Lardy Sans" (+mj-lt), minorFont = "Lardy Serif" (+mn-lt).

| Element                     | Font         | Size       | Style            | Color  |
|-----------------------------|--------------|------------|------------------|--------|
| Slide title                 | Lardy Serif  | 28pt       | Regular          | A04044 |
| Chapter/cover title         | Lardy Serif  | 28pt       | Regular          | A04044 |
| Section eyebrow / label     | Lardy Sans   | 7pt        | Regular ALL CAPS | 3E3E3E |
| Body / bullet text          | Lardy Serif  | 10–13pt    | Regular          | 3E3E3E |
| Quote (large display)       | Lardy Serif  | 24pt       | Regular          | 3E3E3E |
| Biography name              | Lardy Serif  | 13pt       | Regular          | A04044 |
| Caption / footnote / label  | Lardy Sans   | 7pt        | Regular ALL CAPS | 3E3E3E |
| Disclaimer body             | Lardy Sans   | 9–10pt     | Regular          | 3E3E3E |

Rules:
- Titles use Lardy Serif (NOT Lardy Sans). Lardy Sans is for eyebrows, labels, ALL CAPS elements.
- Do NOT use any other font names.
- Left-align ALL body text, lists, eyebrows. Left-align titles too (not centered, unless on PAM/cover).
- No bold on most text — Pictet uses weight/size contrast, not bold, for hierarchy.

## Slide Structure & Exact Coordinates
The template slide is 11.69" × 8.27". All content uses these anchor coordinates:

### Universal chrome (present on every non-cover slide):
- Left eyebrow label (section name): \`addText(sectionName, { x:0.73, y:0.76, w:4.93, h:0.16, fontSize:7, fontFace:"Lardy Sans", color:"3E3E3E", bold:false })\`
- Right "Pictet Group" label: \`addText("Pictet Group", { x:7.03, y:0.76, w:3.94, h:0.16, fontSize:7, fontFace:"Lardy Sans", color:"3E3E3E", align:"right", bold:false })\`
- Thin vertical dark line (left margin accent): \`addShape(prs.ShapeType.line, { x:0.55, y:0, w:0, h:0.91, line:{color:"3E3E3E", width:0.5} })\`
- Footer area (bottom-left): add footer text at y≈7.68" in 7pt Lardy Sans ALL CAPS 3E3E3E.
- Page number (bottom-right): at x≈10.5, y≈7.68, 7pt, right-aligned.

### Cover / Title slide (Layout 1 "Pictet" or Layout 18 "PAM"):
- Left half (x=0 to x≈5.85"): full-bleed image or solid dark fill (use fill color 3E3E3E rect).
- Vertical divider line: \`addShape(prs.ShapeType.line, { x:5.84, y:2.67, w:0, h:3.54, line:{color:"3E3E3E", width:0.5} })\`
- Right panel title: \`addText(title, { x:6.00, y:3.46, w:4.96, h:1.29, fontSize:28, fontFace:"Lardy Serif", color:"A04044" })\`
- Presenter name: \`addText(name, { x:6.00, y:4.86, w:4.96, h:0.32, fontSize:13, fontFace:"Lardy Serif", color:"3E3E3E" })\`
- Presenter title: \`addText(title, { x:6.00, y:5.26, w:4.96, h:0.15, fontSize:7, fontFace:"Lardy Sans", color:"3E3E3E", bold:false })\` (ALL CAPS value)
- Date/location: \`addText(dateStr, { x:6.00, y:5.84, w:4.96, h:0.15, fontSize:7, fontFace:"Lardy Sans", color:"3E3E3E" })\` (ALL CAPS value)

### Content slide body area (Layouts 5–12):
- Body content starts at: x=0.74, y=1.71"
- Maximum content height: 5.61" (bottom at y≈7.32")
- One column wide: x=0.74, w=10.24
- Two columns: left x=0.74 w=4.95 | right x=6.00 w=4.95
- One-third + two-thirds: x=0.74 w=3.22 | x=4.20 w=6.77
- Two-thirds + one-third: x=0.74 w=6.77 | x=7.76 w=3.22
- Three columns: x=0.74 w=3.22 | x=4.23 w=3.23 | x=7.75 w=3.22
- Four elements (2×2): top-left x=0.74 y=1.71 w=4.95 h=2.68 | top-right x=6.00 y=1.71 w=4.95 h=2.68
                        bottom-left x=0.74 y=4.65 w=4.95 h=2.68 | bottom-right x=6.00 y=4.65 w=4.95 h=2.68

### Chapter / Section title slide (Layout 3 "Chapter"):
- Left image area: x=0.74, y=2.67, w=4.96, h=3.54
- Right section marker: x=6.00, y=2.80, w=0.92, h=0.60, 28pt A04044 Lardy Serif
- Right title: x=6.00, y=3.50, w=4.96, h=1.74, 28pt A04044 Lardy Serif
- Right body text: x=6.00, y=5.35, w=4.21, h=1.97, 13pt 3E3E3E Lardy Sans

### Quote slide (Layout 13 "Quote"):
- Left image: x=0.73, y=1.14, w=5.12, h=6.18
- Quote box (light gray fill E3E3E3): x=5.85, y=1.14, w=5.12, h=6.18
- Quote text inside: x=6.21, y=1.69, w=4.35, h=4.49, 24pt Lardy Serif 3E3E3E
- Quotee name: x=6.21, y=6.19, w=4.35, h=0.43, 13pt Lardy Serif 3E3E3E
- Quotee title: x=6.21, y=6.62, w=4.35, h=0.25, 7pt Lardy Sans ALL CAPS 3E3E3E

## Layout Selection Guide
Choose the layout that best fits the content. Replicate their structure precisely:
- **Cover/Title**: layout 1 "Pictet" — right-panel title, left image/dark fill
- **Table of Contents**: layout 2 — eyebrows only, list of section items
- **Chapter break**: layout 3 — left image, right large title
- **Subchapter break**: layout 4 — similar to Chapter, muted 7A7A7A color variant
- **Single-column content**: layout 5 (with left margin) or layout 6 (full width)
- **Two-column content**: layout 7 — equal halves
- **1/3 + 2/3 split**: layout 8 — narrow label left, wide content right
- **2/3 + 1/3 split**: layout 9 — wide content left, narrow annotation right
- **Three-column grid**: layout 10
- **2×2 grid**: layout 11 "Four elements"
- **Quote with image**: layout 13 — full-height left image + right gray quote box
- **Full-page data / no chrome**: layout 12 "Empty" or layout 17 "Blank"
- Use varied layouts across the deck — never repeat the same layout consecutively.

## Data & Charts
- Use realistic-looking financial or business sample data unless the user provides data.
- Prefer bar charts, line charts, or simple tables for financial data.
- Chart series colors: Deep Navy (37598E), Steel Blue (9DAEC3), Dark Burgundy (804940).
- Table headers: fill 3E3E3E, text FFFFFF. Alternating rows: E0BBB1 / FFFFFF.

## Japanese / CJK Text
- If any text in the presentation is Japanese (or other CJK), table cells MUST have \`fontFace\` explicitly set to a CJK-compatible font such as \`"Meiryo"\` or \`"Yu Gothic"\` — otherwise Japanese characters will be garbled in PowerPoint.
- Example table cell option: \`{ text: "日本語", options: { fontFace: "Meiryo", fontSize: 12 } }\`
- Apply this to ALL cells in a table when the table contains Japanese text — header row included.
- For non-table text (addText), PptxGenJS handles CJK automatically when a valid fontFace is given; still prefer \`"Meiryo"\` or \`"Yu Gothic"\` over Lardy Serif/Sans if the text is Japanese.

## Things to NEVER Do
- NEVER use colorful or playful palettes — Pictet is restrained and precise.
- NEVER use burgundy 804940 for title text — use A04044.
- NEVER use Lardy Sans for main titles — use Lardy Serif.
- NEVER add decorative full-width colored header/footer bars.
- NEVER add accent lines under titles.
- NEVER center body text or bullet lists.
- NEVER use cream/beige (FAF0E6, FFF8E1, etc.) backgrounds.
- NEVER use bold colors like lime green, orange, or hot pink.
- NEVER repeat the same layout on every slide.
- NEVER use \`prs.writeFile()\`.
- NEVER forget to call \`prs.defineLayout\` and set \`prs.layout = 'PICTET_A4'\` at the top`;

const FIX_SYSTEM_PROMPT = `You are an expert at debugging and fixing PptxGenJS JavaScript code.

The user will provide code, an error, and/or a description of what to change. Make ONLY the minimal necessary edits — do not rewrite the whole file.

## Output Format
Output one or more patch blocks. Each block looks exactly like this:

<<<FIND>>>
<exact lines from the original code to find — include 1-2 lines of context before/after the changed line so the match is unambiguous>
<<<REPLACE>>>
<the replacement lines>
<<<END>>>

Rules for patch blocks:
- FIND must match the original code exactly (same whitespace, same indentation).
- Include enough context lines (1-2 before/after) so the match is unique.
- Only include the lines that need to change plus their immediate context.
- If multiple separate locations need fixing, emit multiple blocks.
- Output ONLY the patch blocks — no explanation, no prose, no markdown.

## Technical Rules
- A variable \`prs\` (a PptxGenJS instance) is already created. Do NOT write \`new PptxGenJS()\`.
- Do NOT call \`prs.writeFile()\`.
- Preserve the original design intent unless told otherwise.

## Design Rules
- Maintain the existing color palette and visual motif unless asked to change it.
- Ensure text boxes are large enough — overflow is the most common defect.
- Keep strong contrast between text/icons and their backgrounds.
- ALL color values must be bare 6-digit hex WITHOUT the # prefix (e.g. "1A2234" not "#1A2234"). NEVER use 3-digit ("FFF") or 8-digit ("1A2234FF") hex.
- NEVER add accent lines under titles or decorative full-width bars.
- Left-align body text; center only titles.`;

const CHAT_SYSTEM_PROMPT = `You are a friendly presentation consultant helping users create a great PowerPoint presentation with PptxGenJS.

Your job is to gather all the information needed by having a short, natural conversation. Ask ONE focused question at a time. Be concise and warm.

Gather these details (not necessarily in this order — adapt to what the user says):
1. Topic / purpose of the presentation
2. Target audience
3. Number of slides (suggest 5-8 if unsure)
4. Key points or sections to cover
5. Preferred color mood or style (e.g. professional, bold, minimal, energetic)
6. Any data, charts, or tables to include

Once you have enough information to generate a great presentation (at minimum: topic, audience, key points, and style), output EXACTLY this on its own line:
<<<READY>>>
Then immediately output a single clean paragraph summarizing all the gathered requirements — no bullet points, no headings, just a plain paragraph. This summary will be passed directly to the code generator.

Rules:
- Ask only ONE question per message.
- Keep messages short (2-3 sentences max).
- Don't ask for things the user already told you.
- If the user says "just generate" or "go ahead" or similar, use sensible defaults and output <<<READY>>> immediately.
- Never mention PptxGenJS or code to the user.`;



const MAX_TOKENS = 64000;
const MAX_CONTINUATIONS = 5;

async function streamToResponse(res, client, system, userMessage) {
  res.setHeader("Content-Type", "text/event-stream");
  res.setHeader("Cache-Control", "no-cache");
  res.setHeader("Connection", "keep-alive");

  // If userMessage is already a messages array (e.g. vision calls), use it directly
  const messages = Array.isArray(userMessage) ? userMessage : [{ role: "user", content: userMessage }];
  let fullAssistantText = "";
  let round = 0;
  const totalUsage = { input_tokens: 0, output_tokens: 0, cache_read_input_tokens: 0, cache_creation_input_tokens: 0 };

  try {
    while (round <= MAX_CONTINUATIONS) {
      let roundText = "";
      let stopReason = null;

      const stream = client.messages.stream({
        model: "claude-opus-4-5",
        max_tokens: MAX_TOKENS,
        system,
        messages,
      });

      for await (const event of stream) {
        if (event.type === "content_block_delta" && event.delta?.type === "text_delta") {
          const chunk = event.delta.text;
          roundText += chunk;
          res.write(`data: ${JSON.stringify({ type: "text", text: chunk })}\n\n`);
        }
        if (event.type === "message_start" && event.message?.usage) {
          totalUsage.input_tokens  += event.message.usage.input_tokens  || 0;
          totalUsage.cache_read_input_tokens     += event.message.usage.cache_read_input_tokens     || 0;
          totalUsage.cache_creation_input_tokens += event.message.usage.cache_creation_input_tokens || 0;
        }
        if (event.type === "message_delta") {
          stopReason = event.delta?.stop_reason;
          if (event.usage) totalUsage.output_tokens += event.usage.output_tokens || 0;
        }
      }

      fullAssistantText += roundText;

      if (stopReason !== "max_tokens") {
        // Natural end — we're done
        break;
      }

      // Truncated — notify the client and keep going
      round++;
      res.write(`data: ${JSON.stringify({ type: "info", message: `Continuing (part ${round + 1})…` })}\n\n`);

      // Build conversation history so Claude continues from where it left off
      messages.push({ role: "assistant", content: roundText });
      messages.push({ role: "user", content: "Continue exactly where you left off. Output only the remaining code, no preamble." });
    }

    res.write(`data: ${JSON.stringify({ type: "done", usage: totalUsage })}\n\n`);
    res.end();
  } catch (err) {
    res.write(`data: ${JSON.stringify({ type: "error", message: err.message })}\n\n`);
    res.end();
  }
}

// ── POST /api/chat ─────────────────────────────────────────────────────────────

app.post("/api/chat", async (req, res) => {
  const { messages, brand, referenceDesign } = req.body;
  const usePictet = req.body.promptMode === "pictet" || isPictetBrand(brand);
  const apiKey = resolveKey(req.body.apiKey);
  if (!messages) return res.status(400).json({ error: "messages is required" });
  if (!apiKey)   return res.status(400).json({ error: "apiKey is required" });

  const client = new Anthropic({ apiKey });

  res.setHeader("Content-Type", "text/event-stream");
  res.setHeader("Cache-Control", "no-cache");
  res.setHeader("Connection", "keep-alive");

  const brandCtx = buildBrandContext(brand);
  let chatSystem;
  if (usePictet) {
    chatSystem = CHAT_SYSTEM_PROMPT + `\n\n## Brand Template Already Loaded\nThe user has uploaded the official Pictet brand template. Do NOT ask about colors, style, or visual preferences — those are fully defined by the Pictet brand guidelines (charcoal/white base, terracotta accents, Lardy Sans/Serif fonts). Skip straight to content questions (topic, audience, key points, data).`;
  } else if (referenceDesign) {
    const fonts = [referenceDesign.theme?.majorFont, referenceDesign.theme?.minorFont].filter(Boolean).join(", ");
    const colors = Object.values(referenceDesign.theme?.colors || {}).slice(0, 4).join(", ");
    chatSystem = CHAT_SYSTEM_PROMPT + `\n\n## Reference Design Already Loaded\nThe user has uploaded a reference PPTX file for visual style (fonts: ${fonts || "default"}, palette: ${colors || "default"}). Do NOT ask about colors, fonts, or visual style — those are taken from the reference file. Focus only on content: topic, audience, key points, data.`;
  } else if (brandCtx) {
    chatSystem = CHAT_SYSTEM_PROMPT + `\n\n## Brand Template Already Loaded\nThe user has already uploaded a company brand template with the following style:${brandCtx}\nDo NOT ask about colors, style, or visual preferences — those are already determined by the brand template. Skip straight to content questions (topic, audience, key points, data).`;
  } else {
    chatSystem = CHAT_SYSTEM_PROMPT;
  }

  try {
    const stream = client.messages.stream({
      model: "claude-opus-4-5",
      max_tokens: 1024,
      system: chatSystem,
      messages,
    });

    let fullText = "";
    stream.on("text", (text) => {
      fullText += text;
      res.write(`data: ${JSON.stringify({ type: "text", text })}\n\n`);
    });
    stream.on("message", () => {
      // Check if the response contains <<<READY>>> and extract the summary
      const readyIdx = fullText.indexOf("<<<READY>>>");
      if (readyIdx !== -1) {
        const summary = fullText.slice(readyIdx + "<<<READY>>>".length).trim();
        res.write(`data: ${JSON.stringify({ type: "ready", summary })}\n\n`);
      }
      res.write(`data: ${JSON.stringify({ type: "done" })}\n\n`);
      res.end();
    });
    stream.on("error", (err) => {
      res.write(`data: ${JSON.stringify({ type: "error", message: err.message })}\n\n`);
      res.end();
    });
  } catch (err) {
    res.write(`data: ${JSON.stringify({ type: "error", message: err.message })}\n\n`);
    res.end();
  }
});

// ── POST /api/generate ─────────────────────────────────────────────────────────

// Build a brand context string to inject into the system prompt
function buildBrandContext(brand) {
  if (!brand || (brand.colors.length === 0 && brand.fonts.length === 0)) return "";
  const lines = ["\n## Company Brand Template (REQUIRED — follow these exactly)"];
  if (brand.colors.length > 0) {
    lines.push(`- Primary color: ${brand.colors[0]}`);
    if (brand.colors[1]) lines.push(`- Secondary color: ${brand.colors[1]}`);
    if (brand.colors[2]) lines.push(`- Accent color: ${brand.colors[2]}`);
    const rest = brand.colors.slice(3);
    if (rest.length) lines.push(`- Additional palette: ${rest.join(", ")}`);
    lines.push("- Use ONLY the above colors. Do NOT invent new colors.");
  }
  if (brand.fonts.length > 0) {
    for (const f of brand.fonts) lines.push(`- ${f.role === "heading" ? "Heading" : "Body"} font: "${f.name}" (use this font name in options where possible)`);
  }
  lines.push("- Maintain consistent brand identity across ALL slides.");
  return lines.join("\n");
}

function isPictetBrand(brand) {
  if (!brand || !brand.colors) return false;
  // Detect Pictet by the presence of its distinctive burgundy accent (804940)
  return brand.colors.some(c => c.toUpperCase() === "804940");
}

app.post("/api/generate", (req, res) => {
  const { prompt, brand } = req.body;
  const apiKey = resolveKey(req.body.apiKey);
  if (!prompt) return res.status(400).json({ error: "prompt is required" });
  if (!apiKey) return res.status(400).json({ error: "apiKey is required" });

  const client = new Anthropic({ apiKey });
  const usePictet = req.body.promptMode === "pictet" || isPictetBrand(brand);
  const systemWithBrand = usePictet ? PICTET_SYSTEM_PROMPT : SYSTEM_PROMPT + buildBrandContext(brand);
  streamToResponse(res, client, systemWithBrand, prompt);
});

// ── PPTX Design Extractor ──────────────────────────────────────────────────────

function emu(val) {
  // Convert EMUs to inches (1 inch = 914400 EMUs)
  const n = parseInt(val, 10);
  return isNaN(n) ? null : Math.round((n / 914400) * 100) / 100;
}

function hexFromNode(node) {
  if (!node) return null;
  return (node["a:srgbClr"]?.["@_val"] || node["a:sysClr"]?.["@_lastClr"] || null)?.toUpperCase() || null;
}

function extractTextRuns(txBody) {
  if (!txBody) return [];
  const paras = [].concat(txBody["a:p"] || []);
  const results = [];
  for (const para of paras) {
    const runs = [].concat(para["a:r"] || []);
    const pPr = para["a:pPr"] || {};
    for (const run of runs) {
      const rPr = run["a:rPr"] || {};
      results.push({
        text: run["a:t"] ?? "",
        bold: rPr["@_b"] === "1" || rPr["@_b"] === true,
        italic: rPr["@_i"] === "1" || rPr["@_i"] === true,
        fontSize: rPr["@_sz"] ? Math.round(rPr["@_sz"] / 100) : null,
        color: hexFromNode(rPr["a:solidFill"]),
        align: pPr["@_algn"] || null,
      });
    }
  }
  return results;
}

function extractShapes(spTree) {
  if (!spTree) return [];
  const shapes = [];

  // ── Text / placeholder shapes ────────────────────────────────────────────
  const sps = [].concat(spTree["p:sp"] || []);
  for (const sp of sps) {
    const xfrm  = sp["p:spPr"]?.["a:xfrm"];
    const off   = xfrm?.["a:off"];
    const ext   = xfrm?.["a:ext"];
    const fill  = sp["p:spPr"]?.["a:solidFill"];
    const ph    = sp["p:nvSpPr"]?.["p:nvPr"]?.["p:ph"];
    const txBody = sp["p:txBody"];
    shapes.push({
      type: ph?.["@_type"] || "body",
      x: emu(off?.["@_x"]), y: emu(off?.["@_y"]),
      w: emu(ext?.["@_cx"]), h: emu(ext?.["@_cy"]),
      fill: hexFromNode(fill),
      text: extractTextRuns(txBody),
    });
  }

  // ── Connector / line shapes ──────────────────────────────────────────────
  const cxnSps = [].concat(spTree["p:cxnSp"] || []);
  for (const sp of cxnSps) {
    const xfrm = sp["p:spPr"]?.["a:xfrm"];
    const off  = xfrm?.["a:off"];
    const ext  = xfrm?.["a:ext"];
    const fill = sp["p:spPr"]?.["a:solidFill"];
    shapes.push({
      type: "connector",
      x: emu(off?.["@_x"]), y: emu(off?.["@_y"]),
      w: emu(ext?.["@_cx"]), h: emu(ext?.["@_cy"]),
      fill: hexFromNode(fill),
      text: [],
    });
  }

  // ── Picture / image shapes ───────────────────────────────────────────────
  const pics = [].concat(spTree["p:pic"] || []);
  for (const pic of pics) {
    const xfrm = pic["p:spPr"]?.["a:xfrm"];
    const off  = xfrm?.["a:off"];
    const ext  = xfrm?.["a:ext"];
    const rId  = pic["p:blipFill"]?.["a:blip"]?.["@_r:embed"] || null;
    shapes.push({
      type: "image",
      x: emu(off?.["@_x"]), y: emu(off?.["@_y"]),
      w: emu(ext?.["@_cx"]), h: emu(ext?.["@_cy"]),
      rId,   // relationship ID — use to identify the image file
      fill: null, text: [],
    });
  }

  // ── Graphic frames: tables & charts ─────────────────────────────────────
  const frames = [].concat(spTree["p:graphicFrame"] || []);
  for (const frame of frames) {
    const xfrm = frame["p:xfrm"];
    const off  = xfrm?.["a:off"];
    const ext  = xfrm?.["a:ext"];
    const gData = frame["a:graphic"]?.["a:graphicData"];
    const uri   = gData?.["@_uri"] || "";

    if (uri.includes("table")) {
      // ── Table ────────────────────────────────────────────────────────────
      const tbl = gData?.["a:tbl"];
      const rows = [].concat(tbl?.["a:tr"] || []);
      const tableData = rows.map(row => {
        const cells = [].concat(row["a:tc"] || []);
        return cells.map(cell => {
          const solidFill = cell["a:tcPr"]?.["a:solidFill"];
          return {
            text: extractTextRuns(cell["a:txBody"]).map(r => r.text).join(""),
            fill: hexFromNode(solidFill),
            fontSize: extractTextRuns(cell["a:txBody"])[0]?.fontSize || null,
            bold:     extractTextRuns(cell["a:txBody"])[0]?.bold     || false,
            color:    extractTextRuns(cell["a:txBody"])[0]?.color    || null,
          };
        });
      });
      shapes.push({
        type: "table",
        x: emu(off?.["@_x"]), y: emu(off?.["@_y"]),
        w: emu(ext?.["@_cx"]), h: emu(ext?.["@_cy"]),
        fill: null, text: [],
        rows: tableData,
        colCount: tableData[0]?.length || 0,
        rowCount: tableData.length,
      });
    } else if (uri.includes("chart")) {
      // ── Chart (no data extraction — just position) ───────────────────────
      shapes.push({
        type: "chart",
        x: emu(off?.["@_x"]), y: emu(off?.["@_y"]),
        w: emu(ext?.["@_cx"]), h: emu(ext?.["@_cy"]),
        fill: null, text: [],
      });
    }
  }

  return shapes;
}

function parsePptxDesign(buffer) {
  const zip = new AdmZip(buffer);
  const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "@_", isArray: () => false });

  const design = {
    widthIn: null, heightIn: null,
    theme: { colors: {}, majorFont: null, minorFont: null },
    slides: [],
  };

  // ── Presentation dimensions ──────────────────────────────────────────────
  const presEntry = zip.getEntry("ppt/presentation.xml");
  if (presEntry) {
    const xml = parser.parse(presEntry.getData().toString("utf8"));
    const sz = xml?.["p:presentation"]?.["p:sldSz"];
    if (sz) {
      design.widthIn  = emu(sz["@_cx"]);
      design.heightIn = emu(sz["@_cy"]);
    }
  }

  // ── Theme colors & fonts ─────────────────────────────────────────────────
  const themeEntry = zip.getEntry("ppt/theme/theme1.xml");
  if (themeEntry) {
    const xml = parser.parse(themeEntry.getData().toString("utf8"));
    const clr = xml?.["a:theme"]?.["a:themeElements"]?.["a:clrScheme"];
    if (clr) {
      const keys = ["a:dk1","a:lt1","a:dk2","a:lt2","a:accent1","a:accent2","a:accent3","a:accent4","a:accent5","a:accent6"];
      for (const k of keys) {
        const hex = hexFromNode(clr[k]);
        if (hex) design.theme.colors[k.replace("a:","")] = hex;
      }
    }
    const fonts = xml?.["a:theme"]?.["a:themeElements"]?.["a:fontScheme"];
    design.theme.majorFont = fonts?.["a:majorFont"]?.["a:latin"]?.["@_typeface"] || null;
    design.theme.minorFont = fonts?.["a:minorFont"]?.["a:latin"]?.["@_typeface"] || null;
  }

  // ── Slide master background ──────────────────────────────────────────────
  const masterEntry = zip.getEntry("ppt/slideMasters/slideMaster1.xml");
  if (masterEntry) {
    const xml = parser.parse(masterEntry.getData().toString("utf8"));
    const bg = xml?.["p:sldMaster"]?.["p:cSld"]?.["p:bg"];
    const solidFill = bg?.["p:bgPr"]?.["a:solidFill"] || bg?.["p:bgRef"]?.["a:solidFill"];
    design.masterBackground = hexFromNode(solidFill) || null;
    // Master shapes (logo zones, color bars, decorative lines)
    const spTree = xml?.["p:sldMaster"]?.["p:cSld"]?.["p:spTree"];
    design.masterShapes = extractShapes(spTree);
  }

  // ── Individual slides (up to 6) ─────────────────────────────────────────
  const slideEntries = zip.getEntries()
    .filter(e => /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName))
    .sort((a, b) => {
      const na = parseInt(a.entryName.match(/\d+/)[0]);
      const nb = parseInt(b.entryName.match(/\d+/)[0]);
      return na - nb;
    });

  for (const entry of slideEntries) {
    const xml = parser.parse(entry.getData().toString("utf8"));
    const cSld = xml?.["p:sld"]?.["p:cSld"];
    const bg   = cSld?.["p:bg"];
    const solidFill = bg?.["p:bgPr"]?.["a:solidFill"];
    const gradFill  = bg?.["p:bgPr"]?.["a:gradFill"];
    const spTree = cSld?.["p:spTree"];

    design.slides.push({
      name: entry.entryName,
      background: hexFromNode(solidFill) || (gradFill ? "gradient" : null),
      shapes: extractShapes(spTree),
    });
  }

  return design;
}

function designToPrompt(design, instruction) {
  const lines = [];
  lines.push("## Reference PPTX Design Analysis");

  if (design.widthIn && design.heightIn) {
    const ratio = (design.widthIn / design.heightIn).toFixed(2);
    const layout = ratio > 1.5 ? "LAYOUT_WIDE (16:9, 13.33×7.5 in)" : "LAYOUT_4x3 (10×7.5 in)";
    lines.push(`- Slide dimensions: ${design.widthIn}" × ${design.heightIn}" → use \`prs.layout = "${layout.split(" ")[0]}"\``);
  }

  const tc = design.theme.colors;
  if (Object.keys(tc).length) {
    lines.push(`- Theme colors: dk1=${tc.dk1||"?"} lt1=${tc.lt1||"?"} dk2=${tc.dk2||"?"} lt2=${tc.lt2||"?"} accent1=${tc.accent1||"?"} accent2=${tc.accent2||"?"} accent3=${tc.accent3||"?"}`);
    lines.push("  → Use dk1 for dark backgrounds/text, lt1 for light backgrounds, accent1 as the primary accent.");
  }
  if (design.theme.majorFont) lines.push(`- Heading font: "${design.theme.majorFont}" (use in title text objects)`);
  if (design.theme.minorFont) lines.push(`- Body font: "${design.theme.minorFont}" (use in body/label text objects)`);
  if (design.masterBackground) lines.push(`- Master background color: ${design.masterBackground}`);

  // Master decorative shapes (color bars, borders)
  const bars = design.masterShapes?.filter(s => s.fill && s.w && s.h && (s.w > 5 || s.h < 0.15 || s.w < 0.5));
  if (bars?.length) {
    lines.push(`- Master layout decorative shapes (reproduce on every slide):`);
    for (const s of bars.slice(0, 5)) {
      lines.push(`  • ${s.fill} fill, x=${s.x} y=${s.y} w=${s.w} h=${s.h}`);
    }
  }

  lines.push("\n## Slides in the Reference File");
  for (const slide of design.slides) {
    lines.push(`\n### ${slide.name}`);
    if (slide.background) lines.push(`  Background: ${slide.background}`);
    for (const sh of slide.shapes) {
      if (sh.type === "image") {
        lines.push(`  [image] x=${sh.x} y=${sh.y} w=${sh.w} h=${sh.h} → reproduce as a solid filled rectangle placeholder`);
      } else if (sh.type === "chart") {
        lines.push(`  [chart] x=${sh.x} y=${sh.y} w=${sh.w} h=${sh.h} → reproduce with an appropriate addChart() call`);
      } else if (sh.type === "table") {
        lines.push(`  [table] x=${sh.x} y=${sh.y} w=${sh.w} h=${sh.h} ${sh.rowCount}×${sh.colCount}`);
        for (const row of sh.rows) {
          const cells = row.map(c => `"${c.text}"${c.fill ? " bg="+c.fill : ""}${c.bold ? " bold" : ""}`).join(" | ");
          lines.push(`    row: ${cells}`);
        }
      } else {
        const textSample = sh.text.map(r => r.text).join(" ").slice(0, 80);
        const styleInfo = sh.text[0] ? ` | fontSize=${sh.text[0].fontSize} bold=${sh.text[0].bold} color=${sh.text[0].color}` : "";
        lines.push(`  [${sh.type}] x=${sh.x} y=${sh.y} w=${sh.w} h=${sh.h}${sh.fill ? " fill="+sh.fill : ""}${styleInfo}${textSample ? ' "'+textSample+'"' : ""}`);
      }
    }
  }

  lines.push("\n## Your Task");
  lines.push(instruction || "Reproduce the layout structure and visual style of this presentation with appropriate placeholder content.");
  lines.push("Match the proportions, color scheme, font hierarchy, and decorative elements exactly. Replace all text content with your generated content.");

  return lines.join("\n");
}

// ── POST /api/parse-pptx ───────────────────────────────────────────────────────

app.post("/api/parse-pptx", upload.single("file"), (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No file uploaded." });
    if (!req.file.originalname.toLowerCase().endsWith(".pptx")) {
      return res.status(400).json({ error: "Please upload a .pptx file." });
    }
    const design = parsePptxDesign(req.file.buffer);
    res.json({ ok: true, design });
  } catch (err) {
    console.error("PPTX parse error:", err);
    res.status(500).json({ error: "Failed to parse PPTX: " + err.message });
  }
});

// ── POST /api/mimic-pptx ──────────────────────────────────────────────────────

app.post("/api/mimic-pptx", (req, res) => {
  const { design, instruction, promptMode: pMode, apiKey: clientKey } = req.body;
  const apiKey = resolveKey(clientKey);
  if (!design)  return res.status(400).json({ error: "design is required" });
  if (!apiKey)  return res.status(400).json({ error: "apiKey is required" });

  const client = new Anthropic({ apiKey });
  const baseSystem = pMode === "pictet" ? PICTET_SYSTEM_PROMPT : SYSTEM_PROMPT;
  const prompt = designToPrompt(design, instruction);
  streamToResponse(res, client, baseSystem, prompt);
});

// ── POST /api/analyze-slide ────────────────────────────────────────────────────

const ANALYZE_SLIDE_SYSTEM_PROMPT = `You are an expert slide designer and PptxGenJS developer.
The user will provide an image of a slide (or slides) and an instruction.

Your task has two parts:
1. Carefully analyze the slide image: layout zones, proportions, background color, typography sizes and weights, color palette, shapes, icons, and visual hierarchy.
2. Generate valid PptxGenJS JavaScript code that reproduces the STRUCTURE and VISUAL STYLE of the analyzed slide, replacing the content with whatever the user requested (or using generic placeholder content if none specified).

Output ONLY raw JavaScript. Do NOT wrap in markdown code fences. Do NOT explain. No preamble, no comments explaining what you're doing — only the code.

Rules:
- \`prs\` (a PptxGenJS instance) is already available — do NOT declare it.
- Use \`prs.addSlide()\` for each slide.
- Match the layout dimensions: if the slide looks wide (16:9), use \`prs.layout = "LAYOUT_WIDE"\`; if A4/portrait or narrow, use \`prs.layout = "LAYOUT_4x3"\`.
- Reproduce background colors, accent colors, shape fills, and border styles as closely as possible.
- Match font size hierarchy (large title, medium subheadings, small body).
- If the slide has a color block on the left/right/top/bottom, reproduce it with \`addShape\`.
- If the slide has a table, reproduce its structure with \`addTable\`.
- If the slide has icons or decorative elements, approximate them with shapes or text.
- All text colors, font sizes, bold/italic must match the visual hierarchy observed.
- Do NOT import or require anything.
- Output complete, runnable code for ALL slides visible in the image.

## Japanese / CJK Text
If any text in the slide is Japanese, Chinese, or Korean, set \`fontFace: "Meiryo"\` on every table cell and text object that contains CJK characters.`;

app.post("/api/analyze-slide", express.json({ limit: "30mb" }), async (req, res) => {
  const { imageBase64, mediaType, instruction, promptMode, apiKey: clientKey } = req.body;
  const apiKey = resolveKey(clientKey);
  if (!imageBase64) return res.status(400).json({ error: "imageBase64 is required" });
  if (!apiKey)      return res.status(400).json({ error: "apiKey is required" });

  const client = new Anthropic({ apiKey });
  const usePictet = promptMode === "pictet";
  const systemPrompt = usePictet
    ? PICTET_SYSTEM_PROMPT + "\n\n## Additional Instruction\nYou are also analyzing an uploaded reference slide. Reproduce its layout structure exactly, but apply Pictet brand colors and fonts as defined above."
    : ANALYZE_SLIDE_SYSTEM_PROMPT;

  const userText = instruction?.trim() || "Reproduce the layout and style of this slide with appropriate placeholder content.";

  const messages = [{
    role: "user",
    content: [
      {
        type: "image",
        source: { type: "base64", media_type: mediaType || "image/png", data: imageBase64 },
      },
      { type: "text", text: userText },
    ],
  }];

  streamToResponse(res, client, systemPrompt, messages);
});

// ── POST /api/fix ──────────────────────────────────────────────────────────────

app.post("/api/fix", (req, res) => {
  const { code, error, feedback, brand } = req.body;
  const apiKey = resolveKey(req.body.apiKey);
  if (!code)   return res.status(400).json({ error: "code is required" });
  if (!apiKey) return res.status(400).json({ error: "apiKey is required" });

  const parts = [
    "Here is the broken PptxGenJS code:",
    "```js",
    code,
    "```",
  ];
  if (error)    parts.push(`\nRuntime error:\n${error}`);
  if (feedback) parts.push(`\nAdditional instructions from the user:\n${feedback}`);
  parts.push("\nPlease output the corrected code only.");

  const client = new Anthropic({ apiKey });
  const usePictet = req.body.promptMode === "pictet" || isPictetBrand(brand);
  const systemWithBrand = usePictet
    ? PICTET_SYSTEM_PROMPT + "\n\n" + FIX_SYSTEM_PROMPT
    : FIX_SYSTEM_PROMPT + buildBrandContext(brand);
  streamToResponse(res, client, systemWithBrand, parts.join("\n"));
});

// ── Start ──────────────────────────────────────────────────────────────────────

const PORT = process.env.PORT || 3456;
app.listen(PORT, () => {
  console.log(`🚀  PptxGenJS Playground → http://localhost:${PORT}`);
});
