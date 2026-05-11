// ── Run & Download ───────────────────────────────────────────────────────────
const AsyncFunction = Object.getPrototypeOf(async function(){}).constructor;

/**
 * Pre-process generated code before execution:
 *   - Strip markdown fences
 *   - Remove # prefixes from hex color strings
 *   - Remove require("pptxgenjs") lines
 *   - Remove lines that re-create the prs instance
 */
function sanitizeColors(code) {
  // Strip markdown code fences
  let result = code.trim()
    .replace(/^```[a-z]*\n?/i, "")
    .replace(/\n?```\s*$/i, "");

  // Strip # prefixes from hex color string variants (8, 6, 3 digit)
  result = result
    .replace(/"#([0-9A-Fa-f]{8})"/g, '"$1"')
    .replace(/'#([0-9A-Fa-f]{8})'/g, "'$1'")
    .replace(/"#([0-9A-Fa-f]{6})"/g, '"$1"')
    .replace(/'#([0-9A-Fa-f]{6})'/g, "'$1'")
    .replace(/"#([0-9A-Fa-f]{3})"/g,  '"$1"')
    .replace(/'#([0-9A-Fa-f]{3})'/g,  "'$1'");

  // Remove require("pptxgenjs") lines — not valid in browser
  result = result.replace(/^.*require\(['"]pptxgenjs['"]\).*$\n?/gm, "");

  // Remove lines that re-create prs/pptx/pptxgen instance — already provided
  result = result.replace(
    /^.*\b(prs|pptx|pptxgen)\s*=\s*new\s+(PptxGenJS|pptxgen)\s*\(.*\).*$\n?/gim,
    ""
  );

  return result;
}

function extractErrorLine(err, code) {
  const match = (err.stack || "").match(/anonymous>?:(\d+):(\d+)/);
  if (!match) return null;
  const line = Number.parseInt(match[1], 10);
  const col  = Number.parseInt(match[2], 10);
  const codeLine = code.split("\n")[line - 1];
  return { line, col, codeLine: codeLine ? codeLine.trim() : null };
}

async function runCode() {
  separator();
  log("Running…", "info");

  if (typeof PptxGenJS !== "function") {
    log("PptxGenJS library not loaded — check your internet connection and reload.", "error");
    return;
  }

  const rawCode = document.getElementById("editor").value;
  const code = sanitizeColors(rawCode);
  const colorsFixed = code !== rawCode;

  try {
    const prs = new PptxGenJS();
    if (colorsFixed) log("Auto-fixed # prefixes in color values.", "info");
    const fn = new AsyncFunction("prs", "PptxGenJS", "pptxgen", "pptx", code);
    await fn(prs, PptxGenJS, PptxGenJS, prs);
    log("Generating .pptx…", "info");
    renderPreview(prs);
    await prs.writeFile({ fileName: "presentation.pptx" });
    log("presentation.pptx downloaded!", "success");
    const fixFeedback = document.getElementById("fix-feedback");
    if (fixFeedback.dataset.autoFilled === "true") {
      fixFeedback.value = "";
      fixFeedback.dataset.autoFilled = "false";
    }
  } catch (err) {
    const msg = err.message || String(err);
    const loc = extractErrorLine(err, code);
    if (loc) {
      log(`${err.constructor.name}: ${msg}`, "error");
      log(`  → Line ${loc.line}, col ${loc.col}`, "error");
      const codeLines = code.split("\n");
      const start = Math.max(0, loc.line - 3);
      const end   = Math.min(codeLines.length - 1, loc.line + 1);
      for (let i = start; i <= end; i++) {
        const marker = i === loc.line - 1 ? "▶" : " ";
        log(`  ${marker} ${i + 1}: ${codeLines[i].trim()}`, i === loc.line - 1 ? "error" : "");
      }
    } else {
      log(msg, "error");
    }
    log("→ Describe the fix in the left panel and click 'Fix with Claude'", "info");
    console.error(err);
    const fixFeedback = document.getElementById("fix-feedback");
    const locationHint = loc
      ? ` (line ${loc.line}, col ${loc.col}: ${code.split("\n")[loc.line - 1]?.trim() || ""})`
      : "";
    fixFeedback.value = `Fix this error${locationHint}: ${msg}`;
    fixFeedback.dataset.autoFilled = "true";
  }
}
