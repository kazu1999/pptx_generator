// ── Console helpers ──────────────────────────────────────────────────────────
const output = document.getElementById("console-output");

function log(msg, type) {
  const line = document.createElement("div");
  const typeMap = { error: "error", success: "success", info: "info" };
  line.className = "log-line " + (typeMap[type] || "");
  const prefix = document.createElement("span");
  prefix.className = "prefix";
  const prefixMap = { error: "✖", success: "✔", info: "ℹ" };
  prefix.textContent = prefixMap[type] || "›";
  line.appendChild(prefix);
  line.appendChild(document.createTextNode(msg));
  output.appendChild(line);
  output.scrollTop = output.scrollHeight;
}

function clearConsole() { output.innerHTML = ""; }

function separator() {
  const line = document.createElement("div");
  line.className = "log-line dim";
  line.textContent = "─".repeat(32);
  output.appendChild(line);
}
