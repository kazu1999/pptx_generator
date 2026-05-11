// ── Slide Preview & Modal ────────────────────────────────────────────────────
const CANVAS_W = 236;
const CANVAS_H = Math.round(CANVAS_W * 7.5 / 13.33);
let _previewCanvases = [];
let _modalIdx = 0;

function extractText(textArr) {
  if (!textArr) return "";
  if (typeof textArr === "string") return textArr;
  if (Array.isArray(textArr)) {
    return textArr.map(item => {
      if (typeof item === "string") return item;
      if (item && typeof item.text === "string") return item.text;
      if (item && Array.isArray(item.text)) return item.text.map(s => s.text || "").join("");
      return "";
    }).join("");
  }
  return "";
}

function drawSlideToCanvas(slide, canvas) {
  const cw = canvas.width, ch = canvas.height, sc = cw / 13.33;
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = (slide.background && slide.background.color) ? "#" + slide.background.color : "#FFFFFF";
  ctx.fillRect(0, 0, cw, ch);
  for (const obj of (slide._slideObjects || [])) {
    const o = obj.options || {};
    const x = (o.x || 0) * sc, y = (o.y || 0) * sc;
    const w = (o.w || 0) * sc, h = (o.h || 0) * sc;
    if (obj.text === null || obj.text === undefined) {
      if (o.fill && o.fill.color && o.fill.type !== "none") {
        ctx.fillStyle = "#" + o.fill.color; ctx.fillRect(x, y, w, h);
      }
      if (o.line && o.line.color && o.line.type !== "none") {
        ctx.strokeStyle = "#" + o.line.color;
        ctx.lineWidth = Math.max(0.5, ((o.line.width || 1) / 72) * sc);
        ctx.strokeRect(x, y, w, h);
      }
    } else {
      if (o.fill && o.fill.color && o.fill.type !== "none") {
        ctx.fillStyle = "#" + o.fill.color; ctx.fillRect(x, y, w, h);
      }
      const raw = extractText(obj.text);
      if (!raw.trim()) continue;
      const to = Array.isArray(obj.text) && obj.text[0] ? (obj.text[0].options || {}) : {};
      const color = (to.color || o.color) ? "#" + (to.color || o.color) : "#000";
      const fsz = Math.max(4, (to.fontSize || o.fontSize || 14) * sc / 72 * 1.33);
      ctx.save();
      if (w > 0 && h > 0) { ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip(); }
      ctx.fillStyle = color;
      ctx.font = `${(to.bold || o.bold) ? "bold " : ""}${fsz.toFixed(1)}px -apple-system,sans-serif`;
      ctx.textBaseline = "top";
      const align = to.align || o.align || "left";
      ctx.textAlign = align === "center" ? "center" : align === "right" ? "right" : "left";
      const tx = align === "center" ? x + w / 2 : align === "right" ? x + w - 2 : x + 3;
      let ly = y + (h > 0 ? h * 0.1 : 3);
      for (const line of raw.split("\n")) {
        if (h > 0 && ly > y + h) break;
        ctx.fillText(line, tx, ly, w > 0 ? w : cw);
        ly += fsz * 1.3;
      }
      ctx.restore();
    }
  }
}

function renderPreview(prs) {
  const container = document.getElementById("preview-container");
  container.innerHTML = "";
  _previewCanvases = [];
  (prs.slides || []).forEach((slide, idx) => {
    const canvas = document.createElement("canvas");
    canvas.width = CANVAS_W; canvas.height = CANVAS_H;
    drawSlideToCanvas(slide, canvas);
    _previewCanvases.push({ canvas, slide });
    const label = document.createElement("div");
    label.className = "preview-slide-label";
    label.textContent = `slide ${idx + 1}`;
    const wrap = document.createElement("div");
    wrap.className = "preview-slide-wrap";
    wrap.title = `Click to expand slide ${idx + 1}`;
    wrap.appendChild(canvas); wrap.appendChild(label);
    wrap.addEventListener("click", () => openModal(idx));
    container.appendChild(wrap);
  });
}

function openModal(idx) {
  if (!_previewCanvases.length) return;
  _modalIdx = idx;
  renderModalSlide();
  document.getElementById("slide-modal").classList.add("open");
  document.addEventListener("keydown", onModalKey);
}

function renderModalSlide() {
  const { slide } = _previewCanvases[_modalIdx];
  const mc = document.getElementById("slide-modal-canvas");
  const mw = Math.min(window.innerWidth * 0.88, 1200);
  mc.width = mw; mc.height = Math.round(mw * 7.5 / 13.33);
  mc.style.width = mw + "px"; mc.style.height = mc.height + "px";
  drawSlideToCanvas(slide, mc);
  document.getElementById("slide-modal-label").textContent =
    `slide ${_modalIdx + 1} / ${_previewCanvases.length}`;
  document.getElementById("modal-prev").disabled = _modalIdx === 0;
  document.getElementById("modal-next").disabled = _modalIdx === _previewCanvases.length - 1;
}

function closeModal(e) {
  if (e && e.target !== document.getElementById("slide-modal") &&
      e.target !== document.getElementById("slide-modal-close")) return;
  document.getElementById("slide-modal").classList.remove("open");
  document.removeEventListener("keydown", onModalKey);
}

function modalNav(dir) {
  _modalIdx = Math.max(0, Math.min(_previewCanvases.length - 1, _modalIdx + dir));
  renderModalSlide();
}

function onModalKey(e) {
  if (e.key === "Escape") {
    document.getElementById("slide-modal").classList.remove("open");
    document.removeEventListener("keydown", onModalKey);
  } else if (e.key === "ArrowRight" || e.key === "ArrowDown") {
    modalNav(1);
  } else if (e.key === "ArrowLeft" || e.key === "ArrowUp") {
    modalNav(-1);
  }
}
