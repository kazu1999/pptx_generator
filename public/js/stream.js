// ── Patch application ────────────────────────────────────────────────────────
function applyPatches(original, patchText) {
  const blockRe = /<<<FIND>>>\n([\s\S]*?)<<<REPLACE>>>\n([\s\S]*?)<<<END>>>/g;
  let result = original;
  let applied = 0;
  let failed = 0;
  let match;
  while ((match = blockRe.exec(patchText)) !== null) {
    const find    = match[1].replace(/\n$/, "");
    const replace = match[2].replace(/\n$/, "");
    if (result.includes(find)) {
      result = result.replace(find, replace);
      applied++;
    } else {
      failed++;
      log(`Patch #${applied + failed}: could not find exact match — skipped.`, "error");
      log(`  Looking for: ${find.split("\n")[0].trim()}…`, "error");
    }
  }
  return { result, applied, failed };
}

// ── Shared SSE stream consumer ───────────────────────────────────────────────
async function consumeStream(endpoint, body, statusBox, _unused, mode) {
  statusBox.style.display = "";
  statusBox.className = "status-box streaming";
  statusBox.innerHTML = "Generating… <span class='cursor'></span>";

  let generatedCode = "";
  try {
    const res = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });

    if (!res.ok) {
      const err = await res.json();
      throw new Error(err.error || res.statusText);
    }

    const reader  = res.body.getReader();
    const decoder = new TextDecoder();
    let buffer = "";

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
          generatedCode += payload.text;
          if (mode !== "patch") {
            const ed = document.getElementById("editor");
            ed.value = generatedCode;
            ed.scrollTop = ed.scrollHeight;
          }
          const lineCount = generatedCode.split("\n").length;
          statusBox.innerHTML = `Streaming… ${lineCount} lines <span class='cursor'></span>`;
        } else if (payload.type === "info") {
          log(payload.message, "info");
        } else if (payload.type === "done") {
          if (payload.usage) {
            const u = payload.usage;
            const total = u.input_tokens + u.output_tokens;
            log(`Tokens — in: ${u.input_tokens.toLocaleString()}  out: ${u.output_tokens.toLocaleString()}  total: ${total.toLocaleString()}`, "info");
            if (u.cache_read_input_tokens) {
              log(`  cache read: ${u.cache_read_input_tokens.toLocaleString()}  cache write: ${(u.cache_creation_input_tokens||0).toLocaleString()}`, "info");
            }
          }
          if (mode === "patch") {
            const original = document.getElementById("editor").value;
            const { result, applied, failed } = applyPatches(original, generatedCode);
            document.getElementById("editor").value = result;
            if (failed === 0) {
              statusBox.className = "status-box done";
              statusBox.textContent = `✔ Applied ${applied} patch${applied !== 1 ? "es" : ""}.`;
              log(`Applied ${applied} patch${applied !== 1 ? "es" : ""} successfully.`, "success");
            } else {
              statusBox.className = "status-box error";
              statusBox.textContent = `⚠ ${applied} patch${applied !== 1 ? "es" : ""} applied, ${failed} failed to match.`;
              log(`${failed} patch(es) could not be applied — try again or edit manually.`, "error");
            }
          } else {
            statusBox.className = "status-box done";
            statusBox.textContent = `✔ Done — ${generatedCode.split("\n").length} lines. Review & click Run & Download.`;
            log(`Generated ${generatedCode.split("\n").length} lines.`, "success");
          }
        } else if (payload.type === "error") {
          throw new Error(payload.message);
        }
      }
    }
  } catch (err) {
    statusBox.className = "status-box error";
    statusBox.textContent = "Error: " + (err.message || String(err));
    log(err.message || String(err), "error");
  } finally {
    setTimeout(() => { statusBox.style.display = "none"; }, 4000);
  }
}
