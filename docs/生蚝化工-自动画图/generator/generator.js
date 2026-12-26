(() => {
  "use strict";

  const MAX_WORK_SIDE = 720;
  const MAX_FPS_POINTS = 8000;
  const templateCache = new Map();
  const $ = (id) => document.getElementById(id);

  const ui = {};
  const state = {
    image: null,
    imageName: "image",
    sourceUrl: null,
    base: null,
    result: null,
    busy: false,
    debounceTimer: 0,
    downloadUrl: null,
  };

  const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
  const tick = () => new Promise((resolve) => setTimeout(resolve, 16));

  function initElements() {
    const ids = [
      "fileInput", "dropZone", "dropTitle", "dropSub", "sampleBtn", "nInput", "templateHint",
      "sizingMode", "sizingHint", "spacingField", "widthField", "spacingInput", "widthInput",
      "centerXInput", "centerYInput", "generateBtn", "downloadAgain", "statusBox", "progressWrap",
      "progressText", "progressValue", "progressBar", "algoBadge", "sourceCanvas", "planCanvas",
      "statCount", "statPixels", "statWidth", "statHeight",
    ];
    for (const id of ids) ui[id] = $(id);
  }

  function hasUi() {
    return Boolean(ui.dropZone && ui.fileInput && ui.planCanvas && ui.generateBtn);
  }

  function setStatus(kind, title, detail) {
    if (!ui.statusBox) return;
    ui.statusBox.className = `status-box ${kind || ""}`.trim();
    ui.statusBox.innerHTML = "";
    const strong = document.createElement("strong");
    strong.textContent = title;
    const span = document.createElement("span");
    span.textContent = detail || "";
    ui.statusBox.append(strong, span);
  }

  function setProgress(percent, text) {
    if (!ui.progressWrap) return;
    if (percent == null) {
      ui.progressWrap.classList.add("is-hidden");
      return;
    }
    const p = clamp(Math.round(percent), 0, 100);
    ui.progressWrap.classList.remove("is-hidden");
    ui.progressBar.style.width = `${p}%`;
    ui.progressValue.textContent = `${p}%`;
    ui.progressText.textContent = text || "正在处理";
  }

  function updateTemplateHint() {
    const n = clamp(parseInt(ui.nInput?.value || "30", 10) || 30, 2, 3000);
    const templateCount = n > 2000 ? 3000 : 2000;
    if (ui.templateHint) {
      ui.templateHint.textContent = `将使用 ${templateCount} 模块模板；N 大于 2000 时自动改用 3000 模板。`;
    }
    document.querySelectorAll(".chip[data-n]").forEach((el) => {
      el.classList.toggle("active", Number(el.dataset.n) === n);
    });
  }

  function updateSizingFields() {
    if (!ui.sizingMode) return;
    const spacingMode = ui.sizingMode.value === "spacing";
    ui.spacingField.classList.toggle("is-hidden", !spacingMode);
    ui.widthField.classList.toggle("is-hidden", spacingMode);
    ui.sizingHint.textContent = spacingMode
      ? "保证相邻模块按指定间隙排队，2000/3000 模块时不容易叠在一起。"
      : "直接指定图案在 Aspen 里的总宽度，适合 N 较少时快速调整大小。";
  }

  function markDownloadStale() {
    if (!ui.downloadAgain) return;
    ui.downloadAgain.classList.add("is-hidden");
  }

  function fitRect(srcW, srcH, dstW, dstH) {
    const scale = Math.min(dstW / srcW, dstH / srcH);
    return {
      x: (dstW - srcW * scale) / 2,
      y: (dstH - srcH * scale) / 2,
      w: srcW * scale,
      h: srcH * scale,
      scale,
    };
  }

  function drawSourcePreview(image) {
    if (!ui.sourceCanvas) return;
    const canvas = ui.sourceCanvas;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    const rect = fitRect(image.naturalWidth || image.width, image.naturalHeight || image.height, canvas.width, canvas.height);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = "high";
    ctx.drawImage(image, rect.x, rect.y, rect.w, rect.h);
  }

  function makeWorkCanvas(image) {
    const sw = image.naturalWidth || image.width;
    const sh = image.naturalHeight || image.height;
    if (!sw || !sh) throw new Error("图片尺寸无效");
    const scale = Math.min(1, MAX_WORK_SIDE / Math.max(sw, sh));
    const w = Math.max(2, Math.round(sw * scale));
    const h = Math.max(2, Math.round(sh * scale));
    const canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, w, h);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = "high";
    ctx.drawImage(image, 0, 0, w, h);
    return { canvas, w, h };
  }

  function boxBlur(src, w, h, radius) {
    if (radius <= 0) return new Float32Array(src);
    const integral = new Float64Array((w + 1) * (h + 1));
    for (let y = 0; y < h; y++) {
      let row = 0;
      const rowOff = (y + 1) * (w + 1);
      const prevOff = y * (w + 1);
      for (let x = 0; x < w; x++) {
        row += src[y * w + x];
        integral[rowOff + x + 1] = integral[prevOff + x + 1] + row;
      }
    }
    const out = new Float32Array(w * h);
    for (let y = 0; y < h; y++) {
      const y0 = Math.max(0, y - radius);
      const y1 = Math.min(h - 1, y + radius);
      for (let x = 0; x < w; x++) {
        const x0 = Math.max(0, x - radius);
        const x1 = Math.min(w - 1, x + radius);
        const a = y0 * (w + 1) + x0;
        const b = y0 * (w + 1) + x1 + 1;
        const c = (y1 + 1) * (w + 1) + x0;
        const d = (y1 + 1) * (w + 1) + x1 + 1;
        const sum = integral[d] - integral[b] - integral[c] + integral[a];
        out[y * w + x] = sum / ((x1 - x0 + 1) * (y1 - y0 + 1));
      }
    }
    return out;
  }

  function quantileFromSamples(values, q) {
    if (!values.length) return 0;
    const sorted = values.slice().sort((a, b) => a - b);
    return sorted[clamp(Math.floor((sorted.length - 1) * q), 0, sorted.length - 1)];
  }

  function sobelMagnitude(gray, w, h) {
    const mag = new Float32Array(w * h);
    const samples = [];
    const sampleStep = Math.max(1, Math.floor((w * h) / 70000));
    for (let y = 1; y < h - 1; y++) {
      for (let x = 1; x < w - 1; x++) {
        const i = y * w + x;
        const a = gray[i - w - 1];
        const b = gray[i - w];
        const c = gray[i - w + 1];
        const d = gray[i - 1];
        const f = gray[i + 1];
        const g = gray[i + w - 1];
        const hh = gray[i + w];
        const k = gray[i + w + 1];
        const gx = -a + c - 2 * d + 2 * f - g + k;
        const gy = -a - 2 * b - c + g + 2 * hh + k;
        const m = Math.hypot(gx, gy) * 0.25;
        mag[i] = m;
        if (i % sampleStep === 0) samples.push(m);
      }
    }
    return { mag, samples };
  }

  function cannyMask(gray, w, h, mode) {
    const photo = mode === "photo";
    const blurRadius = photo ? 2 : 1;
    const smooth = boxBlur(gray, w, h, blurRadius);
    const { mag, samples } = sobelMagnitude(smooth, w, h);
    const highRaw = quantileFromSamples(samples, photo ? 0.97 : 0.95);
    const high = clamp(highRaw, photo ? 36 : 28, photo ? 130 : 108);
    const low = high * (photo ? 0.55 : 0.58);
    const mask = new Uint8Array(w * h);
    const queue = new Int32Array(w * h);
    let tail = 0;
    for (let i = 0; i < mag.length; i++) {
      if (mag[i] >= high) {
        mask[i] = 1;
        queue[tail++] = i;
      }
    }
    let head = 0;
    while (head < tail) {
      const i = queue[head++];
      const x = i % w;
      const y = Math.floor(i / w);
      const y0 = Math.max(1, y - 1);
      const y1 = Math.min(h - 2, y + 1);
      const x0 = Math.max(1, x - 1);
      const x1 = Math.min(w - 2, x + 1);
      for (let yy = y0; yy <= y1; yy++) {
        for (let xx = x0; xx <= x1; xx++) {
          const j = yy * w + xx;
          if (!mask[j] && mag[j] >= low) {
            mask[j] = 1;
            queue[tail++] = j;
          }
        }
      }
    }
    return mask;
  }

  function blackhatLocalMask(gray, w, h) {
    const localMean = boxBlur(gray, w, h, 9);
    const diff = new Uint8Array(w * h);
    const hist = new Uint32Array(256);
    for (let i = 0; i < diff.length; i++) {
      const v = clamp(Math.round((localMean[i] - gray[i]) * 1.75), 0, 255);
      diff[i] = v;
      hist[v]++;
    }
    const total = w * h;
    let sum = 0;
    for (let i = 0; i < 256; i++) sum += i * hist[i];
    let sumB = 0;
    let wB = 0;
    let bestVar = -1;
    let threshold = 28;
    for (let t = 0; t < 256; t++) {
      wB += hist[t];
      if (!wB) continue;
      const wF = total - wB;
      if (!wF) break;
      sumB += t * hist[t];
      const mB = sumB / wB;
      const mF = (sum - sumB) / wF;
      const between = wB * wF * (mB - mF) * (mB - mF);
      if (between > bestVar) {
        bestVar = between;
        threshold = t;
      }
    }
    threshold = clamp(threshold + 5, 14, 95);
    const mask = new Uint8Array(w * h);
    for (let i = 0; i < diff.length; i++) mask[i] = diff[i] >= threshold ? 1 : 0;
    return mask;
  }

  function dropSmallBlobs(mask, w, h, minArea, minSpan) {
    const seen = new Uint8Array(w * h);
    const stack = new Int32Array(w * h);
    const comp = new Int32Array(w * h);
    for (let start = 1; start < mask.length - 1; start++) {
      if (!mask[start] || seen[start]) continue;
      let sp = 0;
      let cp = 0;
      stack[sp++] = start;
      seen[start] = 1;
      let minX = w;
      let maxX = 0;
      let minY = h;
      let maxY = 0;
      while (sp) {
        const p = stack[--sp];
        comp[cp++] = p;
        const x = p % w;
        const y = Math.floor(p / w);
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
        const y0 = Math.max(0, y - 1);
        const y1 = Math.min(h - 1, y + 1);
        const x0 = Math.max(0, x - 1);
        const x1 = Math.min(w - 1, x + 1);
        for (let yy = y0; yy <= y1; yy++) {
          for (let xx = x0; xx <= x1; xx++) {
            const q = yy * w + xx;
            if (mask[q] && !seen[q]) {
              seen[q] = 1;
              stack[sp++] = q;
            }
          }
        }
      }
      const span = Math.max(maxX - minX + 1, maxY - minY + 1);
      if (cp < minArea && span < minSpan) {
        for (let i = 0; i < cp; i++) mask[comp[i]] = 0;
      }
    }
  }

  function countMask(mask) {
    let count = 0;
    for (let i = 0; i < mask.length; i++) count += mask[i];
    return count;
  }

  function extractLineMask(imageData, w, h) {
    const data = imageData.data;
    const total = w * h;
    const gray = new Float32Array(total);
    let nearBW = 0;
    let whiteCount = 0;
    let saturationSum = 0;
    for (let i = 0, p = 0; i < total; i++, p += 4) {
      const r = data[p];
      const g = data[p + 1];
      const b = data[p + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      gray[i] = lum;
      if (lum > 200 || lum < 55) nearBW++;
      if (r >= 245 && g >= 245 && b >= 245) whiteCount++;
      const maxc = Math.max(r, g, b);
      const minc = Math.min(r, g, b);
      saturationSum += maxc ? (maxc - minc) / maxc : 0;
    }
    const nearRatio = nearBW / total;
    const whiteRatio = whiteCount / total;
    const avgSat = saturationSum / total;
    let mask;
    let mode;
    let label;

    if (nearRatio > 0.93) {
      mask = new Uint8Array(total);
      for (let i = 0; i < total; i++) mask[i] = gray[i] < 127 ? 1 : 0;
      mode = "binary";
      label = "黑白图直取反";
    } else if (avgSat <= 0.30 && whiteRatio <= 0.16) {
      mask = blackhatLocalMask(gray, w, h);
      dropSmallBlobs(mask, w, h, 12, 14);
      mode = "sketch";
      label = "手绘稿局部黑帽";
    } else {
      mode = avgSat > 0.34 ? "photo" : "fine";
      mask = cannyMask(gray, w, h, mode);
      dropSmallBlobs(mask, w, h, mode === "photo" ? 8 : 5, mode === "photo" ? 10 : 8);
      label = mode === "photo" ? "照片多阈值边缘" : "细边缘提线";
    }

    let pixelCount = countMask(mask);
    if (pixelCount < 20 && nearRatio > 0.80) {
      mask = new Uint8Array(total);
      for (let i = 0; i < total; i++) mask[i] = gray[i] < 165 ? 1 : 0;
      pixelCount = countMask(mask);
      mode = "binary-fallback";
      label = "浅对比度线稿";
    }
    if (pixelCount < 2) throw new Error("没有提取到足够线条，请换一张对比度更高、背景更干净的图片。");
    return { mask, mode, label, pixelCount, nearRatio, whiteRatio, avgSat };
  }

  function thinMask(mask, w, h) {
    const img = new Uint8Array(mask);
    const remove = new Int32Array(w * h);
    let changed = true;
    let guard = 0;
    while (changed && guard < 60) {
      changed = false;
      guard++;
      for (let step = 0; step < 2; step++) {
        let rn = 0;
        for (let y = 1; y < h - 1; y++) {
          let i = y * w + 1;
          for (let x = 1; x < w - 1; x++, i++) {
            if (!img[i]) continue;
            const p2 = img[i - w];
            const p3 = img[i - w + 1];
            const p4 = img[i + 1];
            const p5 = img[i + w + 1];
            const p6 = img[i + w];
            const p7 = img[i + w - 1];
            const p8 = img[i - 1];
            const p9 = img[i - w - 1];
            const nb = p2 + p3 + p4 + p5 + p6 + p7 + p8 + p9;
            if (nb < 2 || nb > 6) continue;
            const trans = (!p2 && p3) + (!p3 && p4) + (!p4 && p5) + (!p5 && p6)
              + (!p6 && p7) + (!p7 && p8) + (!p8 && p9) + (!p9 && p2);
            if (trans !== 1) continue;
            const cond = step === 0
              ? (p2 * p4 * p6 === 0 && p4 * p6 * p8 === 0)
              : (p2 * p4 * p8 === 0 && p2 * p6 * p8 === 0);
            if (cond) remove[rn++] = i;
          }
        }
        if (!rn) continue;
        changed = true;
        for (let j = 0; j < rn; j++) img[remove[j]] = 0;
      }
    }
    return img;
  }

  function collectSkeletonInfo(skeleton, mask, w, h) {
    let count = 0;
    let perimeter = 0;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const i = y * w + x;
        if (!skeleton[i]) continue;
        count++;
        if (x + 1 < w && skeleton[i + 1]) perimeter += 1;
        if (y + 1 < h && skeleton[i + w]) perimeter += 1;
        if (y + 1 < h && x + 1 < w && skeleton[i + w + 1]) perimeter += 1.41421356;
        if (y + 1 < h && x > 0 && skeleton[i + w - 1]) perimeter += 1.41421356;
      }
    }
    if (!count) {
      skeleton = mask;
      count = countMask(mask);
      perimeter = Math.max(1, count * 1.15);
    }
    const step = Math.max(1, Math.ceil(count / MAX_FPS_POINTS));
    const xs = new Float32Array(Math.ceil(count / step));
    const ys = new Float32Array(xs.length);
    let k = 0;
    let ordinal = 0;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        if (!skeleton[y * w + x]) continue;
        if (ordinal % step === 0 && k < xs.length) {
          xs[k] = x;
          ys[k] = y;
          k++;
        }
        ordinal++;
      }
    }
    return {
      count,
      perimeter: Math.max(1, perimeter),
      xs: xs.subarray(0, k),
      ys: ys.subarray(0, k),
    };
  }

  function farthestPoints(xs, ys, n) {
    const total = xs.length;
    if (!total) throw new Error("线稿骨架为空，无法采样。");
    const wanted = Math.min(Math.max(1, n), total);
    const chosen = new Int32Array(wanted);
    let first = 0;
    let bestScore = -Infinity;
    for (let i = 0; i < total; i++) {
      const score = xs[i] + 0.3 * ys[i];
      if (score > bestScore) {
        bestScore = score;
        first = i;
      }
    }
    chosen[0] = first;
    const dist = new Float32Array(total);
    dist.fill(Infinity);
    for (let step = 1; step < wanted; step++) {
      const last = chosen[step - 1];
      const lx = xs[last];
      const ly = ys[last];
      let pick = 0;
      let far = -1;
      for (let i = 0; i < total; i++) {
        const dx = xs[i] - lx;
        const dy = ys[i] - ly;
        const d = dx * dx + dy * dy;
        if (d < dist[i]) dist[i] = d;
        if (dist[i] > far) {
          far = dist[i];
          pick = i;
        }
      }
      chosen[step] = pick;
    }
    const out = new Array(wanted);
    for (let i = 0; i < wanted; i++) out[i] = [xs[chosen[i]], ys[chosen[i]]];
    return out;
  }

  async function analyzeImage(image) {
    const { canvas, w, h } = makeWorkCanvas(image);
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    const imageData = ctx.getImageData(0, 0, w, h);
    const line = extractLineMask(imageData, w, h);
    await tick();
    const skeleton = thinMask(line.mask, w, h);
    await tick();
    const skeletonInfo = collectSkeletonInfo(skeleton, line.mask, w, h);
    return {
      w,
      h,
      mask: line.mask,
      skeleton,
      maskPixels: line.pixelCount,
      skeletonPixels: skeletonInfo.count,
      perimeter: skeletonInfo.perimeter,
      xs: skeletonInfo.xs,
      ys: skeletonInfo.ys,
      mode: line.mode,
      label: line.label,
    };
  }

  function readLayoutOptions() {
    const n = clamp(parseInt(ui.nInput.value || "30", 10) || 30, 2, 3000);
    const sizingMode = ui.sizingMode.value;
    const spacing = clamp(parseFloat(ui.spacingInput.value || "2.5") || 2.5, 0.1, 100);
    const width = clamp(parseFloat(ui.widthInput.value || "36") || 36, 1, 5000);
    const cx = parseFloat(ui.centerXInput.value || "0") || 0;
    const cy = parseFloat(ui.centerYInput.value || "0") || 0;
    return { n, sizingMode, spacing, width, cx, cy };
  }

  function computeLayout(base, options) {
    const raw = farthestPoints(base.xs, base.ys, options.n);
    if (raw.length < 1) throw new Error("没有提取到可采样的点。");
    let minX = Infinity;
    let maxX = -Infinity;
    let minY = Infinity;
    let maxY = -Infinity;
    for (const [x, y] of raw) {
      if (x < minX) minX = x;
      if (x > maxX) maxX = x;
      if (y < minY) minY = y;
      if (y > maxY) maxY = y;
    }
    const spanX = maxX - minX;
    const spanY = maxY - minY;
    let scale;
    if (options.sizingMode === "width") {
      scale = options.width / (spanX > 1e-9 ? spanX : 1);
    } else {
      const avgPathStep = base.perimeter / raw.length;
      scale = options.spacing / Math.max(avgPathStep, 1e-9);
    }
    const midX = minX + spanX / 2;
    const midY = minY + spanY / 2;
    const points = raw.map(([x, y]) => [
      Number(((x - midX) * scale + options.cx).toFixed(4)),
      Number((-((y - midY) * scale) + options.cy).toFixed(4)),
    ]);
    return {
      raw,
      points,
      meta: {
        requested: options.n,
        actual: points.length,
        widthUnits: spanX * scale,
        heightUnits: spanY * scale,
        actualSpacing: base.perimeter / raw.length * scale,
        scale,
        skeletonPixels: base.maskPixels,
        label: base.label,
      },
    };
  }

  function drawPlanPreview(base, layout) {
    if (!ui.planCanvas) return;
    const canvas = ui.planCanvas;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    const rect = fitRect(base.w, base.h, canvas.width, canvas.height);

    const off = document.createElement("canvas");
    off.width = base.w;
    off.height = base.h;
    const offCtx = off.getContext("2d");
    const pixels = offCtx.createImageData(base.w, base.h);
    for (let i = 0, p = 0; i < base.mask.length; i++, p += 4) {
      const value = base.mask[i] ? 0 : 255;
      pixels.data[p] = value;
      pixels.data[p + 1] = value;
      pixels.data[p + 2] = value;
      pixels.data[p + 3] = 255;
    }
    offCtx.putImageData(pixels, 0, 0);
    ctx.imageSmoothingEnabled = false;
    ctx.drawImage(off, rect.x, rect.y, rect.w, rect.h);

    const count = layout.raw.length;
    const dense = count > 650;
    const radius = dense ? Math.max(1.2, Math.min(2.0, 1650 / count)) : 5.0;
    ctx.fillStyle = dense ? "rgba(232,65,45,.92)" : "#e8412d";
    if (!dense) {
      ctx.strokeStyle = "rgba(255,255,255,.9)";
      ctx.lineWidth = 1;
    }
    for (let i = 0; i < count; i++) {
      const [x, y] = layout.raw[i];
      const px = rect.x + x * rect.scale;
      const py = rect.y + y * rect.scale;
      ctx.beginPath();
      ctx.arc(px, py, radius, 0, Math.PI * 2);
      if (!dense) ctx.stroke();
      ctx.fill();
    }
  }

  function refreshResultView() {
    if (!state.base) return;
    const options = readLayoutOptions();
    const layout = computeLayout(state.base, options);
    state.result = layout;
    drawPlanPreview(state.base, layout);
    if (ui.algoBadge) ui.algoBadge.textContent = state.base.label;
    if (ui.statCount) ui.statCount.textContent = `${layout.meta.actual}${layout.meta.actual < options.n ? ` / ${options.n}` : ""}`;
    if (ui.statPixels) ui.statPixels.textContent = state.base.maskPixels.toLocaleString("zh-CN");
    if (ui.statWidth) ui.statWidth.textContent = layout.meta.widthUnits.toFixed(1);
    if (ui.statHeight) ui.statHeight.textContent = layout.meta.heightUnits.toFixed(1);
    if (ui.generateBtn) ui.generateBtn.disabled = state.busy;
    markDownloadStale();
    return layout;
  }

  function schedulePreview() {
    updateTemplateHint();
    updateSizingFields();
    markDownloadStale();
    if (!state.base || state.busy) return;
    clearTimeout(state.debounceTimer);
    state.debounceTimer = setTimeout(() => {
      try {
        refreshResultView();
      } catch (err) {
        setStatus("error", "预览更新失败", err.message || String(err));
      }
    }, 130);
  }

  async function processLoadedImage(image, name) {
    if (state.busy) return;
    state.busy = true;
    if (ui.generateBtn) ui.generateBtn.disabled = true;
    setProgress(8, "正在读取图片");
    setStatus("", "正在分析图片", "先提取黑白线稿，再做骨架细化和均匀采样。");
    try {
      await tick();
      state.image = image;
      state.imageName = name || "image";
      drawSourcePreview(image);
      setProgress(24, "正在提取黑白线稿");
      await tick();
      state.base = await analyzeImage(image);
      setProgress(68, "正在做骨架采样");
      await tick();
      refreshResultView();
      setProgress(100, "处理完成");
      setTimeout(() => setProgress(null), 550);
      setStatus("ok", "预览已生成", `${state.base.label} · 线稿 ${state.base.maskPixels.toLocaleString("zh-CN")} 像素 · 实际采样 ${state.result.points.length} 个点`);
    } catch (err) {
      state.base = null;
      state.result = null;
      setProgress(null);
      setStatus("error", "图片处理失败", err.message || String(err));
    } finally {
      state.busy = false;
      if (ui.generateBtn) ui.generateBtn.disabled = !state.result;
    }
  }

  function loadFromFile(file) {
    if (!file) return;
    if (!file.type.startsWith("image/") && !/\.(png|jpe?g|webp|gif|bmp)$/i.test(file.name)) {
      setStatus("error", "文件格式不支持", "请选择 JPG、PNG、WebP、GIF 或 BMP 图片。");
      return;
    }
    if (state.sourceUrl) URL.revokeObjectURL(state.sourceUrl);
    const url = URL.createObjectURL(file);
    state.sourceUrl = url;
    const image = new Image();
    image.onload = () => {
      if (ui.dropTitle) ui.dropTitle.textContent = file.name;
      if (ui.dropSub) ui.dropSub.textContent = `${image.naturalWidth} × ${image.naturalHeight} · 点击可重新选择`;
      ui.dropZone.classList.add("has-file");
      processLoadedImage(image, file.name);
    };
    image.onerror = () => setStatus("error", "图片打不开", "这个文件可能已损坏，或者不是浏览器支持的图片格式。");
    image.src = url;
  }

  function loadSampleImage() {
    const image = new Image();
    image.onload = () => {
      if (ui.dropTitle) ui.dropTitle.textContent = "anime-src.jpg（示例）";
      if (ui.dropSub) ui.dropSub.textContent = `${image.naturalWidth} × ${image.naturalHeight} · 点击可重新选择`;
      ui.dropZone.classList.add("has-file");
      processLoadedImage(image, "anime-example.jpg");
    };
    image.onerror = () => setStatus("error", "示例加载失败", "assets/anime-src.jpg 不存在，请直接选择本地图片。");
    image.src = "assets/anime-src.jpg";
  }

  async function getTemplateBytes(templateCount) {
    if (templateCache.has(templateCount)) return templateCache.get(templateCount);
    if (!window.DecompressionStream) {
      throw new Error("当前浏览器不支持在线解压模板，请使用新版 Chrome 或 Edge。");
    }
    const b64 = templateCount === 3000 ? window.TPL_B64_3000 : window.TPL_B64_2000;
    if (!b64) throw new Error(`找不到 ${templateCount} 模块内嵌模板。`);
    const task = (async () => {
      const bin = atob(b64);
      const packed = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) packed[i] = bin.charCodeAt(i);
      const stream = new Blob([packed]).stream().pipeThrough(new DecompressionStream("gzip"));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    })();
    templateCache.set(templateCount, task);
    try {
      return await task;
    } catch (err) {
      templateCache.delete(templateCount);
      throw err;
    }
  }

  function bytesToBinaryString(bytes) {
    let out = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      out += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(bytes.length, i + chunk)));
    }
    return out;
  }

  function binaryStringToBytes(text) {
    const out = new Uint8Array(text.length);
    for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) & 0xff;
    return out;
  }

  function modifyBkpBytes(templateBytes, points) {
    const source = bytesToBinaryString(templateBytes);
    const eol = source.includes("\r\n") ? "\r\n" : source.includes("\n") ? "\n" : "\r";
    const lines = source.split(/\r\n|\n|\r/);
    const pfsStart = lines.findIndex((line) => line.trim() === "PFSVData");
    if (pfsStart < 0) throw new Error("模板里找不到 PFSVData 段。");

    const blocks = [];
    let current = null;
    let sizeLine = -1;
    let pfsEnd = lines.length;
    for (let i = pfsStart + 1; i < lines.length; i++) {
      const trimmed = lines[i].trim();
      if (trimmed.startsWith("$_") || trimmed.startsWith("_$") || trimmed === "LEGEND") {
        pfsEnd = i;
        break;
      }
      if (sizeLine < 0 && /^SIZE\s+/.test(trimmed)) sizeLine = i;
      if (trimmed === "BLOCK") {
        current = { id: null, idLine: -1, atLine: -1, unplaced: [] };
        blocks.push(current);
      } else if (trimmed === "STREAM") {
        current = null;
      } else if (current) {
        if (trimmed.startsWith("ID:") && !current.id) {
          current.id = trimmed.slice(3).trim();
          current.idLine = i;
        } else if (trimmed === "Unplaced") {
          current.unplaced.push(i);
        } else if (current.atLine < 0 && /^At\s+[-+0-9.eE]+\s+[-+0-9.eE]+\s*$/.test(trimmed)) {
          current.atLine = i;
        }
      }
    }
    if (!blocks.length) throw new Error("模板的 PFSVData 段里没有找到 BLOCK 记录。");
    if (!points.length) throw new Error("没有可写入的模块坐标。");
    const used = Math.min(points.length, blocks.length);
    const replacements = new Map();
    const remove = new Set();
    const insertions = new Map();
    let minX = Infinity;
    let maxX = -Infinity;
    let minY = Infinity;
    let maxY = -Infinity;

    for (let i = 0; i < blocks.length; i++) {
      const block = blocks[i];
      if (block.atLine < 0) {
        if (block.idLine < 0) throw new Error(`第 ${i + 1} 个 BLOCK 缺少 ID 和 At 坐标。`);
        block.atLine = -1;
        block.insertAfter = block.idLine;
      }
      let x;
      let y;
      if (i < used) {
        x = points[i][0];
        y = points[i][1];
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      } else {
        x = 500 + (i % 100) * 0.01;
        y = 500 + Math.floor((i % 1000) / 100) * 0.01;
      }
      const atText = `At ${x.toFixed(6)} ${y.toFixed(6)}`;
      if (block.atLine >= 0) replacements.set(block.atLine, atText);
      if (block.insertAfter >= 0) {
        if (!insertions.has(block.insertAfter)) insertions.set(block.insertAfter, []);
        insertions.get(block.insertAfter).push(atText);
      }
      for (const line of block.unplaced) remove.add(line);
    }
    if (sizeLine >= 0) {
      const margin = 2;
      replacements.set(sizeLine, `SIZE ${(minX - margin).toFixed(6)} ${(maxX + margin).toFixed(6)} ${(minY - margin).toFixed(6)} ${(maxY + margin).toFixed(6)}`);
    }

    const outLines = [];
    for (let i = 0; i < lines.length; i++) {
      if (remove.has(i)) continue;
      outLines.push(replacements.has(i) ? replacements.get(i) : lines[i]);
      if (insertions.has(i)) outLines.push(...insertions.get(i));
    }
    return {
      bytes: binaryStringToBytes(outLines.join(eol)),
      blockCount: blocks.length,
      usedCount: used,
      pfsStart,
      pfsEnd,
    };
  }

  function safeStem(name) {
    return String(name || "image").replace(/\.[^.]+$/, "").replace(/[\\/:*?"<>|]+/g, "_").trim() || "image";
  }

  function triggerDownload(url, fileName) {
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
  }

  async function generateBkp() {
    if (state.busy || !state.base) return;
    state.busy = true;
    ui.generateBtn.disabled = true;
    markDownloadStale();
    try {
      setProgress(8, "正在重新计算坐标");
      await tick();
      const options = readLayoutOptions();
      const layout = computeLayout(state.base, options);
      if (layout.raw.length < options.n * 0.55 && options.n > 200) {
        setStatus("", "线条像素偏少", `目标 ${options.n} 个点，目前只能采到 ${layout.raw.length} 个。会按实际数量生成。`);
      }
      const templateCount = options.n > 2000 ? 3000 : 2000;
      setProgress(25, `正在解压 ${templateCount} 模块模板`);
      await tick();
      const templateBytes = await getTemplateBytes(templateCount);
      setProgress(68, "正在改写 PFSVData 坐标");
      await tick();
      if (layout.points.length > templateCount) {
        throw new Error(`当前模板只有 ${templateCount} 个模块，无法写入 ${layout.points.length} 个点。`);
      }
      const modified = modifyBkpBytes(templateBytes, layout.points);
      setProgress(88, "正在封装 bkp 文件");
      await tick();
      const blob = new Blob([modified.bytes], { type: "application/octet-stream" });
      if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
      state.downloadUrl = URL.createObjectURL(blob);
      const fileName = `${safeStem(state.imageName)}_${layout.points.length}点_${templateCount}模板.bkp`;
      ui.downloadAgain.href = state.downloadUrl;
      ui.downloadAgain.download = fileName;
      ui.downloadAgain.classList.remove("is-hidden");
      triggerDownload(state.downloadUrl, fileName);
      setProgress(100, "bkp 已生成");
      setTimeout(() => setProgress(null), 900);
      setStatus("ok", "bkp 已生成并开始下载", `${fileName} · ${(blob.size / 1024).toFixed(0)} KB · 写入 ${modified.usedCount} 个模块，其余 ${modified.blockCount - modified.usedCount} 个已移到画布外。`);
    } catch (err) {
      setProgress(null);
      setStatus("error", "生成失败", err.message || String(err));
    } finally {
      state.busy = false;
      ui.generateBtn.disabled = !state.result;
    }
  }

  function bindUi() {
    ui.dropZone.addEventListener("click", () => ui.fileInput.click());
    ui.dropZone.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        ui.fileInput.click();
      }
    });
    ui.fileInput.addEventListener("change", () => loadFromFile(ui.fileInput.files && ui.fileInput.files[0]));
    for (const eventName of ["dragenter", "dragover"]) {
      ui.dropZone.addEventListener(eventName, (event) => {
        event.preventDefault();
        ui.dropZone.classList.add("dragging");
      });
    }
    ui.dropZone.addEventListener("dragleave", () => ui.dropZone.classList.remove("dragging"));
    ui.dropZone.addEventListener("drop", (event) => {
      event.preventDefault();
      ui.dropZone.classList.remove("dragging");
      const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
      loadFromFile(file);
    });
    ui.sampleBtn.addEventListener("click", loadSampleImage);
    document.querySelectorAll(".chip[data-n]").forEach((el) => {
      el.addEventListener("click", () => {
        ui.nInput.value = el.dataset.n;
        schedulePreview();
      });
    });
    for (const input of [ui.nInput, ui.spacingInput, ui.widthInput, ui.centerXInput, ui.centerYInput, ui.sizingMode]) {
      input.addEventListener("input", schedulePreview);
      input.addEventListener("change", schedulePreview);
    }
    ui.generateBtn.addEventListener("click", generateBkp);
    updateTemplateHint();
    updateSizingFields();
    if (!window.DecompressionStream) {
      setStatus("error", "浏览器版本太旧", "在线解压模板需要 DecompressionStream，请使用新版 Chrome 或 Edge。");
    }
  }

  async function runSelfTest() {
    const params = new URLSearchParams(window.location.search);
    const sample = params.get("sample") || "anime-src.jpg";
    const testN = clamp(parseInt(params.get("n") || "30", 10) || 30, 2, 3000);
    const started = performance.now();
    const image = new Image();
    const loaded = new Promise((resolve, reject) => {
      image.onload = resolve;
      image.onerror = () => reject(new Error("样例图片加载失败"));
    });
    image.src = `assets/${sample}`;
    await loaded;
    const base = await analyzeImage(image);
    const layout = computeLayout(base, { n: testN, sizingMode: "spacing", spacing: 2.5, width: 36, cx: 0, cy: 0 });
    const templateCount = testN > 2000 ? 3000 : 2000;
    const templateBytes = await getTemplateBytes(templateCount);
    const modified = modifyBkpBytes(templateBytes, layout.points);
    const head = bytesToBinaryString(modified.bytes.subarray(0, Math.min(modified.bytes.length, 520000)));
    const ok = base.maskPixels > 500 && layout.points.length >= 20 && modified.usedCount === layout.points.length
      && modified.bytes.length > 500000 && head.includes("PFSVData") && head.includes("At ");
    const payload = {
      ok,
      mode: base.mode,
      label: base.label,
      sample,
      maskPixels: base.maskPixels,
      skeletonPixels: base.skeletonPixels,
      points: layout.points.length,
      templateCount,
      firstPoint: layout.points[0],
      bkpBytes: modified.bytes.length,
      blocks: modified.blockCount,
      elapsedMs: Math.round(performance.now() - started),
    };
    document.body.dataset.selftest = ok ? "ok" : "failed";
    const pre = document.createElement("pre");
    pre.id = "selftest-result";
    pre.hidden = true;
    pre.textContent = JSON.stringify(payload);
    document.body.appendChild(pre);
    return payload;
  }

  window.AutoDrawGenerator = {
    analyzeImage,
    computeLayout,
    getTemplateBytes,
    modifyBkpBytes,
    runSelfTest,
  };

  document.addEventListener("DOMContentLoaded", () => {
    initElements();
    if (hasUi()) bindUi();
    const params = new URLSearchParams(window.location.search);
    if (params.has("demo") && hasUi()) loadSampleImage();
    if (params.has("selftest")) {
      runSelfTest().catch((err) => {
        document.body.dataset.selftest = "error";
        const pre = document.createElement("pre");
        pre.id = "selftest-result";
        pre.hidden = true;
        pre.textContent = JSON.stringify({ ok: false, error: err.message || String(err) });
        document.body.appendChild(pre);
      });
    }
  });
})();
