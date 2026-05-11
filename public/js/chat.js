// ── Chat state ───────────────────────────────────────────────────────────────
let chatHistory = [];
let chatBusy = false;
let serverHasKey = false;

// ── Slide attachment state ───────────────────────────────────────────────────
let attachedPptxFile = null;  // raw File object (before parsing)
let attachedDesign   = null;  // parsed design JSON (set after /api/parse-pptx)

function handleSlideImageSelect(input) {
  const file = input.files[0];
  if (!file) return;
  attachedPptxFile = file;

  // Show preview strip
  document.getElementById("slide-image-thumb").style.display = "none";
  document.getElementById("slide-image-label").textContent = file.name;
  document.getElementById("slide-image-preview").style.display = "flex";

  input.value = "";
}

function clearSlideImage() {
  attachedPptxFile = null;
  document.getElementById("slide-image-preview").style.display = "none";
  document.getElementById("slide-image-thumb").src = "";
  document.getElementById("slide-image-label").textContent = "";
}

function getApiKey() {
  return document.getElementById("api-key-input").value.trim();
}

function requireApiKey() {
  if (serverHasKey) return "__server__";
  const k = getApiKey();
  if (!k) { addBubble("system", "⚠ Enter your Anthropic API key at the top first."); return null; }
  return k;
}

function addBubble(role, text) {
  const wrap = document.getElementById("chat-messages");
  const div = document.createElement("div");
  div.className = "chat-bubble " + role;
  div.textContent = text;
  wrap.appendChild(div);
  wrap.scrollTop = wrap.scrollHeight;
  return div;
}

function addTypingIndicator() {
  const wrap = document.getElementById("chat-messages");
  const div = document.createElement("div");
  div.className = "chat-bubble assistant";
  div.id = "typing-indicator";
  div.innerHTML = `<span class="typing"><span></span><span></span><span></span></span>`;
  wrap.appendChild(div);
  wrap.scrollTop = wrap.scrollHeight;
  return div;
}

function removeTypingIndicator() {
  const el = document.getElementById("typing-indicator");
  if (el) el.remove();
}

async function sendChat() {
  const input   = document.getElementById("chat-input");
  const userMsg = input.value.trim();

  // If a PPTX is attached, route to the mimic flow
  if (attachedPptxFile) {
    await analyzeAndMimicSlide(userMsg, attachedPptxFile);
    return;
  }

  if (!userMsg || chatBusy) return;
  const apiKey = requireApiKey();
  if (!apiKey) return;

  input.value = "";
  chatBusy = true;
  document.getElementById("chat-send-btn").disabled = true;

  addBubble("user", userMsg);
  chatHistory.push({ role: "user", content: userMsg });
  addTypingIndicator();

  try {
    const res = await fetch("/api/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        messages: chatHistory,
        apiKey: apiKey === "__server__" ? undefined : apiKey,
        promptMode,
        referenceDesign: attachedDesign || undefined,
      }),
    });

    removeTypingIndicator();
    if (!res.ok) { const e = await res.json(); throw new Error(e.error || res.statusText); }

    const reader  = res.body.getReader();
    const decoder = new TextDecoder();
    let buffer = "", fullText = "";
    const bubble = addBubble("assistant", "");

    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split("\n");
      buffer = lines.pop();
      for (const line of lines) {
        if (!line.startsWith("data: ")) continue;
        const payload = JSON.parse(line.slice(6));
        if (payload.type === "text") {
          fullText += payload.text;
          bubble.textContent = fullText.split("<<<READY>>>")[0].trimEnd() || "…";
          document.getElementById("chat-messages").scrollTop = 9999;
        } else if (payload.type === "ready") {
          setTimeout(() => generateFromSummary(payload.summary, apiKey), 300);
        } else if (payload.type === "error") {
          throw new Error(payload.message);
        }
      }
    }

    chatHistory.push({ role: "assistant", content: fullText });
  } catch (err) {
    removeTypingIndicator();
    addBubble("system", "Error: " + err.message);
  } finally {
    chatBusy = false;
    document.getElementById("chat-send-btn").disabled = false;
  }
}

async function generateFromSummary(summary, apiKey) {
  addBubble("system", "✦ Generating your presentation…");
  const statusBox = document.getElementById("claude-status");
  separator();
  const keyToSend = apiKey === "__server__" ? undefined : apiKey;
  if (attachedDesign) {
    log("Generating slides using reference design + conversation…", "info");
    await consumeStream("/api/mimic-pptx", { design: attachedDesign, instruction: summary, promptMode, apiKey: keyToSend }, statusBox);
  } else {
    log("Generating slides from conversation…", "info");
    await consumeStream("/api/generate", { prompt: summary, apiKey: keyToSend, promptMode }, statusBox);
  }
}

function resetChat() {
  chatHistory = [];
  attachedDesign = null;
  clearSlideImage();
  document.getElementById("chat-messages").innerHTML = "";
  document.getElementById("claude-status").className = "status-box";
  document.getElementById("claude-status").textContent = "";
  startChat();
}

function startChat() {
  chatHistory = [];
  const apiKey = requireApiKey();
  if (!apiKey) return;
  chatHistory.push({ role: "user", content: "Hello, I'd like to create a presentation." });
  sendGreeting(apiKey);
}

async function sendGreeting(apiKey) {
  chatBusy = true;
  document.getElementById("chat-send-btn").disabled = true;
  addTypingIndicator();
  try {
    const res = await fetch("/api/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        messages: chatHistory,
        apiKey: apiKey === "__server__" ? undefined : apiKey,
        promptMode,
        referenceDesign: attachedDesign || undefined,
      }),
    });
    removeTypingIndicator();
    if (!res.ok) { const e = await res.json(); throw new Error(e.error || res.statusText); }
    const reader = res.body.getReader();
    const decoder = new TextDecoder();
    let buffer = "", fullText = "";
    const bubble = addBubble("assistant", "");
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split("\n"); buffer = lines.pop();
      for (const line of lines) {
        if (!line.startsWith("data: ")) continue;
        const payload = JSON.parse(line.slice(6));
        if (payload.type === "text") {
          fullText += payload.text;
          bubble.textContent = fullText;
          document.getElementById("chat-messages").scrollTop = 9999;
        }
      }
    }
    chatHistory.push({ role: "assistant", content: fullText });
  } catch (_err) {
    removeTypingIndicator();
    addBubble("assistant", "Hi! Tell me about the presentation you'd like to create.");
  } finally {
    chatBusy = false;
    document.getElementById("chat-send-btn").disabled = false;
  }
}
// ── Load PPTX as style reference, then chat for content ──────────────────────
async function analyzeAndMimicSlide(instruction, pptxFile) {
  if (chatBusy) return;
  const apiKey = requireApiKey();
  if (!apiKey) return;

  document.getElementById("chat-input").value = "";
  chatBusy = true;
  document.getElementById("chat-send-btn").disabled = true;

  const statusBox = document.getElementById("claude-status");
  statusBox.textContent = "Parsing PPTX…";
  statusBox.style.display = "block";

  try {
    // Parse the PPTX to extract design info
    const form = new FormData();
    form.append("file", pptxFile);
    const parseRes = await fetch("/api/parse-pptx", { method: "POST", body: form });
    if (!parseRes.ok) {
      const e = await parseRes.json();
      throw new Error(e.error || parseRes.statusText);
    }
    const { design } = await parseRes.json();
    attachedDesign = design;

    const slideCount = design.slides.length;
    const fonts = [design.theme.majorFont, design.theme.minorFont].filter(Boolean).join(", ");
    const colors = Object.values(design.theme.colors).slice(0, 3).join(", ");

    // Clear file UI and show confirmation
    clearSlideImage();
    addBubble("user", "📎 " + pptxFile.name + (instruction ? " — " + instruction : ""));
    addBubble("system",
      "✓ Reference design loaded (" + slideCount + " slides" +
      (fonts ? ", fonts: " + fonts : "") +
      (colors ? ", colors: " + colors : "") +
      "). Style will be applied to your final slides — now let's work on the content."
    );
    statusBox.style.display = "none";

    // Start (or restart) chat, injecting the reference into the first message
    chatHistory = [];
    const firstMsg = instruction
      ? "I'd like to create a presentation. I've uploaded a reference file for the design style. " + instruction
      : "I'd like to create a presentation. I've uploaded a reference file for the design style.";
    chatHistory.push({ role: "user", content: firstMsg });
    sendGreeting(apiKey);

  } catch (err) {
    addBubble("system", "Error: " + err.message);
    statusBox.style.display = "none";
    chatBusy = false;
    document.getElementById("chat-send-btn").disabled = false;
  }
}