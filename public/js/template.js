// ── Prompt mode state ────────────────────────────────────────────────────────
let promptMode = "normal"; // "normal" | "pictet"

function setPromptMode(mode) {
  promptMode = mode;
  document.querySelectorAll(".toggle-btn").forEach(btn => {
    btn.classList.toggle("active", btn.dataset.mode === mode);
  });
  log(`Prompt mode: ${mode === "pictet" ? "Pictet brand" : "General"}.`, "info");
}
