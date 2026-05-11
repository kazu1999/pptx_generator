// ── Code pane toggle ─────────────────────────────────────────────────────────
let codePaneVisible = false;

function toggleCodePane() {
  codePaneVisible = !codePaneVisible;
  document.querySelectorAll('.code-pane').forEach(el => {
    el.classList.toggle('hidden', !codePaneVisible);
  });
  const btn = document.getElementById('code-toggle-btn');
  btn.classList.toggle('active', codePaneVisible);
}

// Start collapsed
document.querySelectorAll('.code-pane').forEach(el => el.classList.add('hidden'));

// ── Keyboard shortcuts ───────────────────────────────────────────────────────
document.getElementById("editor").addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); runCode(); }
  if (e.key === "Tab") {
    e.preventDefault();
    const ta = e.target, start = ta.selectionStart;
    ta.value = ta.value.slice(0, start) + "  " + ta.value.slice(ta.selectionEnd);
    ta.selectionStart = ta.selectionEnd = start + 2;
  }
});

document.getElementById("chat-input").addEventListener("keydown", (e) => {
  if (e.key === "Enter" && !e.shiftKey && !e.isComposing) { e.preventDefault(); sendChat(); }
});

// Auto-resize chat input
document.getElementById("chat-input").addEventListener("input", function() {
  this.style.height = "38px";
  this.style.height = Math.min(this.scrollHeight, 100) + "px";
});

// Start chat when API key is entered
document.getElementById("api-key-input").addEventListener("change", () => {
  if (chatHistory.length === 0) startChat();
});

// ── Startup ──────────────────────────────────────────────────────────────────
log("Ready. Chat with Claude on the left to build your slides.", "info");
log("⌘+Enter in editor = Run & Download", "info");

fetch("/api/has-key").then(r => r.json()).then(({ hasKey }) => {
  serverHasKey = hasKey;
  if (hasKey) {
    document.getElementById("api-key-bar").style.display = "none";
    startChat();
  } else {
    addBubble("assistant", "👋 Hi! I'm here to help you create a great presentation. Enter your Anthropic API key above, and I'll guide you through the process.");
  }
});
