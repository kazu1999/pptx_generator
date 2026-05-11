// ── Fix with Claude ──────────────────────────────────────────────────────────
async function fixWithClaude() {
  const apiKey = requireApiKey();
  if (!apiKey) return;

  const code       = document.getElementById("editor").value;
  const feedback   = document.getElementById("fix-feedback").value.trim();
  const statusBox  = document.getElementById("claude-status");
  const fixBtn     = document.getElementById("fix-btn");
  const keyToSend  = apiKey === "__server__" ? undefined : apiKey;

  if (!code)     { statusBox.className = "status-box error"; statusBox.textContent = "The editor is empty — nothing to fix."; return; }
  if (!feedback) { statusBox.className = "status-box error"; statusBox.textContent = "Describe what to fix or change."; return; }

  separator();
  log("Asking Claude to fix the code…", "info");

  const fixFeedbackEl  = document.getElementById("fix-feedback");
  const isAutoFilled   = fixFeedbackEl.dataset.autoFilled === "true";
  const errorText      = isAutoFilled ? feedback : undefined;
  const userFeedback   = isAutoFilled ? undefined : feedback;

  await consumeStream(
    "/api/fix",
    { code, error: errorText, feedback: userFeedback, apiKey: keyToSend, brand: currentBrand, promptMode },
    statusBox,
    fixBtn,
    "patch"
  );

  fixFeedbackEl.value = "";
  fixFeedbackEl.dataset.autoFilled = "false";
}
