import express from "express";
import path from "path";
import dns from "dns/promises";
import net from "net";
import puppeteer from "puppeteer";
import { ZipArchive } from "archiver";

function isPrivateOrLoopbackIp(ip: string): boolean {
  const normalized = ip.toLowerCase().replace(/^::ffff:/, "");
  if (net.isIPv4(normalized)) {
    const parts = normalized.split(".").map(Number);
    if (parts[0] === 127 || parts[0] === 10 || parts[0] === 0) return true;
    if (parts[0] === 169 && parts[1] === 254) return true;
    if (parts[0] === 172 && parts[1] >= 16 && parts[1] <= 31) return true;
    if (parts[0] === 192 && parts[1] === 168) return true;
    if (parts[0] === 100 && parts[1] >= 64 && parts[1] <= 127) return true;
    return false;
  }
  if (net.isIPv6(normalized)) {
    if (normalized === "::1" || normalized === "::") return true;
    if (normalized.startsWith("fc") || normalized.startsWith("fd") || normalized.startsWith("fe80")) {
      return true;
    }
    return false;
  }
  return false;
}

async function assertSafePublicUrl(rawUrl: string): Promise<URL> {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error("Invalid URL format");
  }
  if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
    throw new Error("Only http and https URLs are supported");
  }
  const hostname = parsed.hostname.toLowerCase().replace(/^\[|\]$/g, "");
  if (
    !hostname ||
    hostname === "localhost" ||
    hostname.endsWith(".localhost") ||
    hostname.endsWith(".local") ||
    hostname.endsWith(".internal") ||
    isPrivateOrLoopbackIp(hostname)
  ) {
    throw new Error("Access to private or local network addresses is not permitted");
  }
  try {
    const records = await dns.lookup(hostname, { all: true });
    for (const rec of records) {
      if (isPrivateOrLoopbackIp(rec.address)) {
        throw new Error("Access to private or local network addresses is not permitted");
      }
    }
  } catch (err: any) {
    if (err?.message?.includes("not permitted")) {
      throw err;
    }
    // Let Chromium surface DNS resolution errors naturally if lookup fails
  }
  return parsed;
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  // Increase JSON payload limit for large documents (e.g. 30MB+ PDF/Word base64)
  app.use(express.json({ limit: "250mb" }));

  // In-memory store for serving documents internally to Puppeteer with zero serialization overhead
  const tempDocuments = new Map<string, { buffer: Buffer; mime: string; expires: number }>();

  setInterval(() => {
    const now = Date.now();
    for (const [id, item] of tempDocuments.entries()) {
      if (item.expires < now) {
        tempDocuments.delete(id);
      }
    }
  }, 60000);

  app.get("/api/internal-doc/:id", (req, res) => {
    const remoteIp = (req.socket.remoteAddress || "").replace(/^::ffff:/, "");
    if (remoteIp !== "127.0.0.1" && remoteIp !== "::1") {
      return res.status(403).send("Forbidden");
    }
    const doc = tempDocuments.get(req.params.id);
    if (!doc) {
      return res.status(404).send("Document not found");
    }
    res.setHeader("Content-Type", doc.mime);
    res.setHeader("Content-Length", doc.buffer.length);
    res.end(doc.buffer);
  });

  // Serve internal Word renderer page directly from Express (avoids inline base64 injection & huge setContent payloads)
  app.get("/word-renderer.html", (req, res) => {
    const remoteIp = (req.socket.remoteAddress || "").replace(/^::ffff:/, "");
    if (remoteIp !== "127.0.0.1" && remoteIp !== "::1") {
      return res.status(403).send("Forbidden");
    }
    res.setHeader("Content-Type", "text/html; charset=utf-8");
    res.send(`<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>Word Renderer</title>
  <link rel="icon" href="data:,">
  <script src="https://unpkg.com/jszip/dist/jszip.min.js"></script>
  <script src="https://unpkg.com/docx-preview/dist/docx-preview.min.js"></script>
  <style>
    body { background: white; margin: 0; padding: 0; }
    #container { width: 100%; margin: 0; padding: 0; }
    .docx-wrapper { background: #fff !important; padding: 0 !important; }
    section.docx {
      box-shadow: none !important;
      margin: 0 auto !important;
    }
  </style>
</head>
<body>
  <div id="container"></div>
  <script>
    window.renderWordFromUrl = async function(docUrl) {
      const response = await fetch(docUrl);
      if (!response.ok) {
        throw new Error('Failed to fetch Word document: ' + response.status);
      }
      const arrayBuffer = await response.arrayBuffer();
      await docx.renderAsync(arrayBuffer, document.getElementById('container'), null, {
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        useBase64URL: true
      });
      return true;
    };
  </script>
</body>
</html>`);
  });

  // Serve internal PDF renderer page directly from Express (independent of public/ directory)
  app.get("/pdf-renderer.html", (req, res) => {
    res.setHeader("Content-Type", "text/html; charset=utf-8");
    res.send(`<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>PDF Renderer</title>
  <link rel="icon" href="data:,">
  <script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
</head>
<body style="margin: 0; background: white;">
  <canvas id="pdf-canvas"></canvas>
  <script>
    if (typeof pdfjsLib !== 'undefined') {
      pdfjsLib.GlobalWorkerOptions.workerSrc = '';
    }

    function drawPageNumber(context, width, height, pageNum, totalPages) {
      const label = pageNum + ' / ' + totalPages;
      const fontSize = Math.max(12, Math.round(Math.min(width, height) * 0.018));
      const bottomOffset = Math.max(16, Math.round(height * 0.022));

      context.save();
      context.font = '500 ' + fontSize + 'px -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif';
      context.textAlign = 'center';
      context.textBaseline = 'middle';

      const metrics = context.measureText(label);
      const padX = Math.round(fontSize * 0.55);
      const padY = Math.round(fontSize * 0.28);
      const boxW = metrics.width + padX * 2;
      const boxH = fontSize + padY * 2;
      const centerX = width / 2;
      const centerY = height - bottomOffset;

      context.fillStyle = 'rgba(255, 255, 255, 0.88)';
      context.fillRect(centerX - boxW / 2, centerY - boxH / 2, boxW, boxH);

      context.fillStyle = '#374151';
      context.fillText(label, centerX, centerY);
      context.restore();
    }

    window.renderPdfStreaming = async function(docUrl, options) {
      const showPageNumbers = options && options.showPageNumbers !== undefined ? Boolean(options.showPageNumbers) : true;
      const response = await fetch(docUrl);
      if (!response.ok) {
        throw new Error('Failed to fetch document: ' + response.status + ' ' + response.statusText);
      }
      const arrayBuffer = await response.arrayBuffer();
      const doc = await pdfjsLib.getDocument({
        data: arrayBuffer,
        cMapUrl: 'https://unpkg.com/pdfjs-dist@3.11.174/cmaps/',
        cMapPacked: true,
        standardFontDataUrl: 'https://unpkg.com/pdfjs-dist@3.11.174/standard_fonts/',
        disableAutoFetch: true,
        disableStream: true
      }).promise;

      const numPages = doc.numPages;
      const canvas = document.getElementById('pdf-canvas');
      const context = canvas.getContext('2d', { willReadFrequently: true });

      for (let i = 1; i <= numPages; i++) {
        const page = await doc.getPage(i);
        const unscaledViewport = page.getViewport({ scale: 1.0 });
        const maxDim = Math.max(unscaledViewport.width, unscaledViewport.height);
        // Use crisp print-grade scale (up to 3.0x / ~216 DPI) while stepping down smoothly for very large docs
        let scale = 3.0;
        if (maxDim > 2500) {
          scale = 1.0;
        } else if (maxDim > 1600) {
          scale = 1.5;
        } else if (maxDim > 1100 || numPages > 40) {
          scale = 2.0;
        } else if (numPages > 20) {
          scale = 2.5;
        }
        const viewport = page.getViewport({ scale: scale });

        canvas.width = viewport.width;
        canvas.height = viewport.height;

        context.imageSmoothingEnabled = true;
        context.imageSmoothingQuality = 'high';
        context.fillStyle = '#ffffff';
        context.fillRect(0, 0, canvas.width, canvas.height);

        await page.render({
          canvasContext: context,
          viewport: viewport
        }).promise;

        if (showPageNumbers) {
          drawPageNumber(context, canvas.width, canvas.height, i, numPages);
        }

        const dataUrl = canvas.toDataURL('image/png');
        if (window.onPageRendered) {
          await window.onPageRendered(i, numPages, dataUrl.split(',')[1]);
        }

        page.cleanup();
        context.clearRect(0, 0, canvas.width, canvas.height);
      }

      return numPages;
    };
  </script>
</body>
</html>`);
  });

  const uploadChunks = new Map<string, { chunks: string[]; totalChunks: number; expires: number }>();

  setInterval(() => {
    const now = Date.now();
    for (const [id, item] of uploadChunks.entries()) {
      if (item.expires < now) {
        uploadChunks.delete(id);
      }
    }
  }, 60000);

  app.post("/api/upload/chunk", (req, res) => {
    const { uploadId, chunkIndex, totalChunks, data } = req.body;
    if (
      typeof uploadId !== "string" ||
      !uploadId ||
      uploadId.length > 128 ||
      !Number.isInteger(chunkIndex) ||
      !Number.isInteger(totalChunks) ||
      totalChunks < 1 ||
      totalChunks > 200 ||
      chunkIndex < 0 ||
      chunkIndex >= totalChunks ||
      typeof data !== "string" ||
      !data
    ) {
      return res.status(400).json({ error: "Invalid chunk parameters" });
    }

    let item = uploadChunks.get(uploadId);
    if (!item) {
      item = { chunks: new Array(totalChunks), totalChunks, expires: Date.now() + 600000 };
      uploadChunks.set(uploadId, item);
    } else if (item.totalChunks !== totalChunks) {
      return res.status(400).json({ error: "Mismatched chunk count" });
    }
    item.chunks[chunkIndex] = data;
    item.expires = Date.now() + 600000;

    res.json({ success: true, chunkIndex });
  });

  const GOOGLE_FONTS_HREF =
    "https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@400;500;700&family=Noto+Serif+SC:wght@400;600;700&family=Noto+Sans+TC:wght@400;500;700&family=Noto+Serif+TC:wght@400;600;700&family=Noto+Sans+JP:wght@400;500;700&family=Noto+Serif+JP:wght@400;600;700&family=Noto+Sans+KR:wght@400;500;700&family=Carlito:ital,wght@0,400;0,700;1,400;1,700&family=Caladea:ital,wght@0,400;0,700;1,400;1,700&display=swap";

  // Build a pure browser-side JS script string so tsx/esbuild never inject Node-only helpers (e.g. __name)
  // into page.evaluate(). Ensures URL, HTML, and Word exports render with crisp vector CJK & metric-aligned
  // Office webfonts (never falling back to Linux 16x16 bitmap Unifont) and fully decoded high-res images.
  function buildQualityEnhancementScript(fontsHref: string, eagerScrollImages: boolean): string {
    return `(async function(fontsHref, eagerScrollImages) {
      // 0. Record any custom @font-face families already provided by the source document
      var injectedFontFamilies = new Set([
        "noto sans sc", "noto serif sc", "noto sans tc", "noto serif tc",
        "noto sans jp", "noto serif jp", "noto sans kr", "carlito", "caladea"
      ]);
      var docDefinedFonts = new Set();
      try {
        if (document.fonts) {
          document.fonts.forEach(function(face) {
            var fam = String(face.family || "").replace(/^["']|["']$/g, "").trim().toLowerCase();
            if (fam && !injectedFontFamilies.has(fam)) {
              docDefinedFonts.add(fam);
            }
          });
        }
      } catch (e) {}

      // 1. Load crisp vector webfonts (Noto Sans/Serif SC/TC/JP/KR + Carlito + Caladea)
      if (!document.getElementById("converter-vector-fonts")) {
        var link = document.createElement("link");
        link.id = "converter-vector-fonts";
        link.rel = "stylesheet";
        link.href = fontsHref;
        var linkReady = new Promise(function(resolve) {
          link.onload = function() { resolve(); };
          link.onerror = function() { resolve(); };
          setTimeout(resolve, 8000);
        });
        (document.head || document.documentElement).appendChild(link);
        await linkReady;
      }

      // 2. Map missing Windows/macOS Office & CJK font names directly to metric/style-aligned vector fonts
      //    so Linux fontconfig cannot hijack them with mismatched Latin fonts or 16x16 bitmap Unifont.
      var fontReplacements = {
        "calibri": ['"Carlito"'],
        "calibri light": ['"Carlito"'],
        "aptos": ['"Carlito"'],
        "aptos display": ['"Carlito"'],
        "segoe ui": ['"Carlito"', '"Liberation Sans"'],
        "cambria": ['"Caladea"'],
        "cambria math": ['"Caladea"'],
        "times new roman": ['"Liberation Serif"'],
        "times": ['"Liberation Serif"'],
        "georgia": ['"Caladea"', '"Liberation Serif"'],
        "arial": ['"Liberation Sans"'],
        "helvetica": ['"Liberation Sans"'],
        "helvetica neue": ['"Liberation Sans"'],
        "consolas": ['"JetBrains Mono"', '"Liberation Mono"'],
        "menlo": ['"JetBrains Mono"', '"Liberation Mono"'],
        "monaco": ['"JetBrains Mono"', '"Liberation Mono"'],
        "courier new": ['"Liberation Mono"'],
        "courier": ['"Liberation Mono"'],
        // Simplified Chinese Serif (Songti / FangSong / KaiTi)
        "simsun": ['"Noto Serif SC"', '"Noto Serif TC"', '"Noto Serif JP"'],
        "nsimsun": ['"Noto Serif SC"', '"Noto Serif TC"', '"Noto Serif JP"'],
        "宋体": ['"Noto Serif SC"', '"Noto Serif TC"', '"Noto Serif JP"'],
        "新宋体": ['"Noto Serif SC"', '"Noto Serif TC"', '"Noto Serif JP"'],
        "stsong": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "songti sc": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "fangsong": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "仿宋": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "stfangsong": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "kaiti": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "楷体": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "stkaiti": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "source han serif": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "source han serif sc": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "source han serif cn": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "noto serif cjk sc": ['"Noto Serif SC"', '"Noto Serif TC"'],
        "noto serif cjk": ['"Noto Serif SC"', '"Noto Serif TC"'],
        // Traditional Chinese Serif
        "pmingliu": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "mingliu": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "新細明體": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "細明體": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "songti tc": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "dfkai-sb": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "標楷體": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "source han serif tc": ['"Noto Serif TC"', '"Noto Serif SC"'],
        "noto serif cjk tc": ['"Noto Serif TC"', '"Noto Serif SC"'],
        // Japanese Serif
        "ms mincho": ['"Noto Serif JP"', '"Noto Serif SC"'],
        "ms pmincho": ['"Noto Serif JP"', '"Noto Serif SC"'],
        "yu mincho": ['"Noto Serif JP"', '"Noto Serif SC"'],
        "yumincho": ['"Noto Serif JP"', '"Noto Serif SC"'],
        "hiragino mincho pron": ['"Noto Serif JP"', '"Noto Serif SC"'],
        "noto serif cjk jp": ['"Noto Serif JP"', '"Noto Serif SC"'],
        // Simplified Chinese Sans (YaHei / PingFang / DengXian / SimHei)
        "microsoft yahei": ['"Noto Sans SC"', '"Noto Sans TC"', '"Noto Sans JP"'],
        "microsoft yahei ui": ['"Noto Sans SC"', '"Noto Sans TC"', '"Noto Sans JP"'],
        "微软雅黑": ['"Noto Sans SC"', '"Noto Sans TC"', '"Noto Sans JP"'],
        "pingfang sc": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "苹方": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "dengxian": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "等线": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "simhei": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "黑体": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "hiragino sans gb": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "heiti sc": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "stheiti": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "source han sans": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "source han sans sc": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "source han sans cn": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "noto sans cjk sc": ['"Noto Sans SC"', '"Noto Sans TC"'],
        "noto sans cjk": ['"Noto Sans SC"', '"Noto Sans TC"'],
        // Traditional Chinese Sans
        "microsoft jhenghei": ['"Noto Sans TC"', '"Noto Sans SC"'],
        "microsoft jhenghei ui": ['"Noto Sans TC"', '"Noto Sans SC"'],
        "微軟正黑體": ['"Noto Sans TC"', '"Noto Sans SC"'],
        "pingfang tc": ['"Noto Sans TC"', '"Noto Sans SC"'],
        "heiti tc": ['"Noto Sans TC"', '"Noto Sans SC"'],
        "noto sans cjk tc": ['"Noto Sans TC"', '"Noto Sans SC"'],
        // Japanese Sans
        "yu gothic": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "yugothic": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "meiryo": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "meiryo ui": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "ms gothic": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "ms pgothic": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "hiragino kaku gothic pron": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "hiragino sans": ['"Noto Sans JP"', '"Noto Sans SC"'],
        "noto sans cjk jp": ['"Noto Sans JP"', '"Noto Sans SC"'],
        // Korean
        "malgun gothic": ['"Noto Sans KR"', '"Noto Sans SC"'],
        "맑은 고딕": ['"Noto Sans KR"', '"Noto Sans SC"'],
        "apple sd gothic neo": ['"Noto Sans KR"', '"Noto Sans SC"'],
        "gulim": ['"Noto Sans KR"', '"Noto Sans SC"'],
        "dotum": ['"Noto Sans KR"', '"Noto Sans SC"'],
        "batang": ['"Noto Serif SC"', '"Noto Sans KR"'],
        "noto sans cjk kr": ['"Noto Sans KR"', '"Noto Sans SC"']
      };

      var serifHints = new Set([
        "serif", "ui-serif", "cambria", "cambria math", "caladea", "times new roman", "times",
        "georgia", "garamond", "palatino", "palatino linotype", "book antiqua", "liberation serif",
        "noto serif", "simsun", "nsimsun", "宋体", "新宋体", "stsong", "songti sc", "songti tc",
        "fangsong", "仿宋", "stfangsong", "kaiti", "楷体", "stkaiti", "pmingliu", "mingliu",
        "新細明體", "細明體", "ms mincho", "ms pmincho", "yu mincho", "yumincho",
        "hiragino mincho pron", "noto serif sc", "noto serif tc", "noto serif jp", "batang"
      ]);
      var genericFamilies = new Set([
        "serif", "sans-serif", "monospace", "cursive", "fantasy",
        "system-ui", "ui-sans-serif", "ui-serif", "ui-monospace"
      ]);
      var vectorCjkSet = new Set([
        "noto sans sc", "noto serif sc", "noto sans tc", "noto serif tc",
        "noto sans jp", "noto serif jp", "noto sans kr"
      ]);

      function enhanceFontFamilyValue(rawValue) {
        if (!rawValue || !rawValue.trim()) return rawValue;
        var parts = rawValue.split(",").map(function(p) { return p.trim(); }).filter(Boolean);
        var result = [];
        var seen = new Set();
        var genericTail = [];
        var prefersSerif = false;
        var hasVectorCjk = false;

        function pushUnique(family) {
          var norm = family.replace(/^["']|["']$/g, "").trim().toLowerCase();
          if (!norm || seen.has(norm)) return;
          seen.add(norm);
          result.push(family);
          if (vectorCjkSet.has(norm)) {
            hasVectorCjk = true;
          }
        }

        for (var i = 0; i < parts.length; i++) {
          var part = parts[i];
          var norm = part.replace(/^["']|["']$/g, "").trim().toLowerCase();
          if (serifHints.has(norm)) {
            prefersSerif = true;
          }
          if (genericFamilies.has(norm)) {
            genericTail.push(part);
            continue;
          }
          if (docDefinedFonts.has(norm)) {
            pushUnique(part);
            continue;
          }
          var mapped = fontReplacements[norm];
          if (mapped) {
            for (var m = 0; m < mapped.length; m++) {
              pushUnique(mapped[m]);
            }
          } else {
            pushUnique(part);
          }
        }

        if (!hasVectorCjk) {
          if (prefersSerif) {
            pushUnique('"Noto Serif SC"');
            pushUnique('"Noto Serif TC"');
            pushUnique('"Noto Serif JP"');
            pushUnique('"Noto Sans KR"');
          } else {
            pushUnique('"Noto Sans SC"');
            pushUnique('"Noto Sans TC"');
            pushUnique('"Noto Sans JP"');
            pushUnique('"Noto Sans KR"');
          }
        } else {
          // Ensure cross-CJK scripts (SC/TC/JP/KR) also have crisp vector fallbacks instead of Unifont
          pushUnique(prefersSerif ? '"Noto Serif SC"' : '"Noto Sans SC"');
          pushUnique(prefersSerif ? '"Noto Serif TC"' : '"Noto Sans TC"');
          pushUnique(prefersSerif ? '"Noto Serif JP"' : '"Noto Sans JP"');
          pushUnique('"Noto Sans KR"');
        }

        for (var g = 0; g < genericTail.length; g++) {
          pushUnique(genericTail[g]);
        }
        return result.join(", ");
      }

      function processCssRules(rules) {
        if (!rules) return;
        for (var i = 0; i < rules.length; i++) {
          var rule = rules[i];
          if (rule.type === 1 && rule.style && rule.style.fontFamily) {
            var priority = rule.style.getPropertyPriority("font-family");
            rule.style.setProperty("font-family", enhanceFontFamilyValue(rule.style.fontFamily), priority);
          } else if (rule.cssRules) {
            processCssRules(rule.cssRules);
          }
        }
      }

      for (var s = 0; s < document.styleSheets.length; s++) {
        try {
          processCssRules(document.styleSheets[s].cssRules);
        } catch (e) {
          // Cross-origin stylesheet; handled below via computed style pass
        }
      }

      var inlineStyledEls = document.querySelectorAll("[style*='font-family']");
      for (var idx = 0; idx < inlineStyledEls.length; idx++) {
        var el = inlineStyledEls[idx];
        if (el.style && el.style.fontFamily) {
          var prio = el.style.getPropertyPriority("font-family");
          el.style.setProperty("font-family", enhanceFontFamilyValue(el.style.fontFamily), prio);
        }
      }

      // Apply computed-style alignment for elements styled via cross-origin stylesheets or CSS custom properties
      if (document.body) {
        var bodyComputedFF = window.getComputedStyle(document.body).fontFamily;
        var enhancedBodyFF = enhanceFontFamilyValue(bodyComputedFF || '"Carlito", "Noto Sans SC", sans-serif');
        if (!document.getElementById("converter-quality-style")) {
          var qStyle = document.createElement("style");
          qStyle.id = "converter-quality-style";
          qStyle.textContent = [
            "html, body {",
            "  -webkit-font-smoothing: antialiased;",
            "  text-rendering: geometricPrecision;",
            "}",
            "body {",
            "  font-family: " + enhancedBodyFF + ";",
            "}",
            "img {",
            "  image-rendering: auto;",
            "}"
          ].join("\\n");
          (document.head || document.documentElement).appendChild(qStyle);
        }

        var allEls = document.body.querySelectorAll("*");
        var maxInspect = Math.min(allEls.length, 4000);
        for (var k = 0; k < maxInspect; k++) {
          var node = allEls[k];
          if (!node || node.tagName === "SCRIPT" || node.tagName === "STYLE" || node.tagName === "SVG" || node.tagName === "PATH") continue;
          var csFF = window.getComputedStyle(node).fontFamily;
          if (!csFF) continue;
          var parentFF = node.parentElement ? window.getComputedStyle(node.parentElement).fontFamily : "";
          if (csFF === parentFF) continue;
          var lowerFF = csFF.toLowerCase();
          var hasCjkVec = lowerFF.indexOf("noto sans sc") !== -1 || lowerFF.indexOf("noto serif sc") !== -1 ||
                          lowerFF.indexOf("noto sans tc") !== -1 || lowerFF.indexOf("noto serif tc") !== -1 ||
                          lowerFF.indexOf("noto sans jp") !== -1 || lowerFF.indexOf("noto serif jp") !== -1 ||
                          lowerFF.indexOf("noto sans kr") !== -1;
          var needsRemap = !hasCjkVec;
          if (!needsRemap) {
            var tokens = lowerFF.split(",");
            for (var t = 0; t < tokens.length; t++) {
              var tok = tokens[t].replace(/^["']|["']$/g, "").trim();
              if (fontReplacements[tok] && !docDefinedFonts.has(tok)) {
                needsRemap = true;
                break;
              }
            }
          }
          if (needsRemap) {
            node.style.fontFamily = enhanceFontFamilyValue(csFF);
          }
        }
      }

      // 3. Promote lazy-loaded & responsive high-resolution images and wait for full decoding
      var imgs = Array.prototype.slice.call(document.querySelectorAll("img"));
      for (var im = 0; im < imgs.length; im++) {
        var img = imgs[im];
        if (img.loading === "lazy") {
          img.loading = "eager";
        }
        img.decoding = "sync";
        var dataSrcset = img.getAttribute("data-srcset") || img.getAttribute("data-lazy-srcset");
        if (dataSrcset && !img.getAttribute("srcset")) {
          img.setAttribute("srcset", dataSrcset);
        }
        var dataSrc = img.getAttribute("data-src") || img.getAttribute("data-original") || img.getAttribute("data-lazy-src") || img.getAttribute("data-url");
        if (dataSrc && (!img.getAttribute("src") || img.getAttribute("src").indexOf("data:image/svg+xml") === 0 || img.naturalWidth <= 2)) {
          img.src = dataSrc;
        }
      }

      if (eagerScrollImages && document.body) {
        var totalH = Math.min(document.body.scrollHeight, 25000);
        var step = Math.max(600, window.innerHeight || 800);
        for (var y = 0; y < totalH; y += step) {
          window.scrollTo(0, y);
          await new Promise(function(r) { setTimeout(r, 40); });
        }
        window.scrollTo(0, 0);
        // Re-collect images in case scroll observers added new img nodes
        imgs = Array.prototype.slice.call(document.querySelectorAll("img"));
      }

      await Promise.race([
        Promise.all(imgs.map(function(img) {
          if (img.complete && img.naturalWidth > 0) {
            return typeof img.decode === "function" ? img.decode().catch(function() {}) : Promise.resolve();
          }
          return new Promise(function(resolve) {
            var done = function() {
              if (typeof img.decode === "function") {
                img.decode().catch(function() {}).finally(resolve);
              } else {
                resolve();
              }
            };
            img.addEventListener("load", done, { once: true });
            img.addEventListener("error", function() { resolve(); }, { once: true });
          });
        })),
        new Promise(function(resolve) { setTimeout(resolve, 10000); })
      ]);

      // 4. Force layout & explicitly preload EVERY unicode-range subset needed by ALL text (including offscreen pages!)
      if (document.body) {
        void document.body.offsetHeight;
      }

      try {
        var rawText = (document.body ? (document.body.innerText || document.body.textContent || "") : "");
        var seenChars = new Set();
        var uniqueNonAscii = [];
        for (var c = 0; c < rawText.length; c++) {
          var code = rawText.charCodeAt(c);
          if (code > 127) {
            var ch = rawText[c];
            if (!seenChars.has(ch)) {
              seenChars.add(ch);
              uniqueNonAscii.push(ch);
            }
          }
        }
        var sampleCjk = uniqueNonAscii.join("");

        // Determine which of our vector webfonts are actually referenced by elements on the page
        var usedFamilies = new Set();
        if (document.body) {
          var checkEls = [document.body].concat(Array.prototype.slice.call(document.body.querySelectorAll("*")).slice(0, 2000));
          for (var u = 0; u < checkEls.length; u++) {
            var ffVal = (window.getComputedStyle(checkEls[u]).fontFamily || "").toLowerCase();
            if (ffVal.indexOf("carlito") !== -1) usedFamilies.add("Carlito");
            if (ffVal.indexOf("caladea") !== -1) usedFamilies.add("Caladea");
            if (ffVal.indexOf("noto sans sc") !== -1) usedFamilies.add("Noto Sans SC");
            if (ffVal.indexOf("noto serif sc") !== -1) usedFamilies.add("Noto Serif SC");
            if (ffVal.indexOf("noto sans tc") !== -1) usedFamilies.add("Noto Sans TC");
            if (ffVal.indexOf("noto serif tc") !== -1) usedFamilies.add("Noto Serif TC");
            if (ffVal.indexOf("noto sans jp") !== -1) usedFamilies.add("Noto Sans JP");
            if (ffVal.indexOf("noto serif jp") !== -1) usedFamilies.add("Noto Serif JP");
            if (ffVal.indexOf("noto sans kr") !== -1) usedFamilies.add("Noto Sans KR");
          }
        }

        var loadPromises = [];
        if (usedFamilies.has("Carlito")) {
          loadPromises.push(document.fonts.load('400 16px "Carlito"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
          loadPromises.push(document.fonts.load('700 16px "Carlito"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
          loadPromises.push(document.fonts.load('italic 400 16px "Carlito"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
        }
        if (usedFamilies.has("Caladea")) {
          loadPromises.push(document.fonts.load('400 16px "Caladea"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
          loadPromises.push(document.fonts.load('700 16px "Caladea"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
          loadPromises.push(document.fonts.load('italic 400 16px "Caladea"', "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"));
        }
        if (sampleCjk.length > 0) {
          var cjkFamilies = ["Noto Sans SC", "Noto Serif SC", "Noto Sans TC", "Noto Serif TC", "Noto Sans JP", "Noto Serif JP", "Noto Sans KR"];
          for (var cf = 0; cf < cjkFamilies.length; cf++) {
            var famName = cjkFamilies[cf];
            if (usedFamilies.has(famName)) {
              loadPromises.push(document.fonts.load('400 16px "' + famName + '"', sampleCjk));
              loadPromises.push(document.fonts.load('700 16px "' + famName + '"', sampleCjk));
            }
          }
        }

        await Promise.race([
          Promise.allSettled(loadPromises),
          new Promise(function(resolve) { setTimeout(resolve, 12000); })
        ]);
      } catch (e) {}

      await Promise.race([
        document.fonts.ready,
        new Promise(function(resolve) { setTimeout(resolve, 6000); })
      ]);
      await new Promise(function(resolve) {
        requestAnimationFrame(function() {
          requestAnimationFrame(function() { resolve(); });
        });
      });
    })(${JSON.stringify(fontsHref)}, ${JSON.stringify(eagerScrollImages)});`;
  }

  async function enhancePageQualityForExport(
    page: import("puppeteer").Page,
    options: { eagerScrollImages?: boolean } = {},
  ) {
    try {
      await page.evaluate(
        buildQualityEnhancementScript(GOOGLE_FONTS_HREF, Boolean(options.eagerScrollImages)),
      );
    } catch (err) {
      console.warn("enhancePageQualityForExport warning:", err);
    }
  }

  // API Route to convert to PDF or Image
  app.post("/api/convert", async (req, res) => {
    req.setTimeout(600000);
    res.setTimeout(600000);

    let { type, payload, uploadId, format = "pdf" } = req.body;

    if (uploadId) {
      const item = uploadChunks.get(uploadId);
      if (!item || item.chunks.some((c) => !c)) {
        return res.status(400).json({ error: "Missing or incomplete chunk upload" });
      }
      payload = item.chunks.join("");
      uploadChunks.delete(uploadId);
    }

    if (!type || !payload || typeof type !== "string" || typeof payload !== "string") {
      return res.status(400).json({ error: "Missing type or payload" });
    }

    if (type === "url") {
      try {
        await assertSafePublicUrl(payload);
      } catch (urlErr: any) {
        return res.status(400).json({ error: urlErr?.message || "Invalid URL" });
      }
    }

    let browser;
    let docId: string | null = null;
    let htmlDocId: string | null = null;
    let wordDocId: string | null = null;
    try {
      browser = await puppeteer.launch({
        args: [
          "--no-sandbox",
          "--disable-setuid-sandbox",
          "--disable-dev-shm-usage",
          "--disable-gpu",
          "--disable-web-security",
        ],
        headless: true,
      });

      let pdfBuffer: Buffer | null = null;

      if (type === "pdf") {
        pdfBuffer = Buffer.from(payload, "base64");
      } else {
        const page = await browser.newPage();

        // Configure desktop viewport with 2x HiDPI scaling so responsive images/layouts render sharply
        await page.setViewport({
          width: 1440,
          height: 900,
          deviceScaleFactor: 2,
        });

        let wordPdfOptions: Partial<import("puppeteer").PDFOptions> = {};

        if (type === "url") {
          // Block subrequests or redirects targeting loopback/private/link-local addresses
          await page.setRequestInterception(true);
          page.on("request", (interceptedReq) => {
            const reqUrl = interceptedReq.url();
            if (reqUrl.startsWith("data:") || reqUrl.startsWith("blob:")) {
              interceptedReq.continue();
              return;
            }
            try {
              const parsedReq = new URL(reqUrl);
              const h = parsedReq.hostname.toLowerCase().replace(/^\[|\]$/g, "");
              if (
                (parsedReq.protocol !== "http:" && parsedReq.protocol !== "https:") ||
                h === "localhost" ||
                h.endsWith(".localhost") ||
                h.endsWith(".local") ||
                h.endsWith(".internal") ||
                isPrivateOrLoopbackIp(h)
              ) {
                interceptedReq.abort("blockedbyclient");
                return;
              }
            } catch {
              interceptedReq.abort("blockedbyclient");
              return;
            }
            interceptedReq.continue();
          });

          // payload is a validated public URL
          await page.goto(payload.trim(), { waitUntil: "domcontentloaded", timeout: 60000 });
          await page.waitForNetworkIdle({ idleTime: 500, concurrency: 2, timeout: 15000 }).catch(() => {});
          await enhancePageQualityForExport(page, { eagerScrollImages: true });
          // Cancel any lingering stalled/polling network requests so page.pdf() never hangs waiting on them
          await page.evaluate(() => window.stop()).catch(() => {});
        } else if (type === "html") {
          // Serve uploaded HTML locally to avoid CDP setContent limits and prevent
          // hanging external subresources/trackers from causing 90s timeouts.
          htmlDocId = `html-${Date.now()}-${Math.random().toString(36).slice(2)}`;
          tempDocuments.set(htmlDocId, {
            buffer: Buffer.from(payload, "utf-8"),
            mime: "text/html; charset=utf-8",
            expires: Date.now() + 600000,
          });
          const htmlInternalUrl = `http://127.0.0.1:${PORT}/api/internal-doc/${htmlDocId}`;

          let blockExternalSubresources = false;
          await page.setRequestInterception(true);
          page.on("request", (interceptedReq) => {
            const reqUrl = interceptedReq.url();
            if (
              reqUrl === htmlInternalUrl ||
              reqUrl.startsWith("data:") ||
              reqUrl.startsWith("blob:") ||
              reqUrl.startsWith("https://fonts.googleapis.com/") ||
              reqUrl.startsWith("https://fonts.gstatic.com/")
            ) {
              interceptedReq.continue();
              return;
            }
            // Prevent relative links inside uploaded HTML from hitting our own app routes
            if (
              reqUrl.startsWith(`http://127.0.0.1:${PORT}/`) ||
              reqUrl.startsWith(`http://localhost:${PORT}/`)
            ) {
              interceptedReq.abort("failed");
              return;
            }
            if (blockExternalSubresources) {
              interceptedReq.abort("blockedbyclient");
              return;
            }
            interceptedReq.continue();
          });

          try {
            await page.goto(htmlInternalUrl, {
              waitUntil: "domcontentloaded",
              timeout: 20000,
            });
            // Allow reachable external stylesheets, fonts, and images to settle without
            // failing if a broken/slow external asset or tracker never finishes.
            await page
              .waitForNetworkIdle({ idleTime: 500, concurrency: 2, timeout: 8000 })
              .catch(() => {});
          } catch (navErr: any) {
            if (navErr?.name === "TimeoutError") {
              // A parser-blocking external script/stylesheet in <head> stalled DOM parsing.
              // Reload with external subresources blocked so the uploaded HTML still renders.
              blockExternalSubresources = true;
              await page.goto(htmlInternalUrl, {
                waitUntil: "domcontentloaded",
                timeout: 30000,
              });
            } else {
              throw navErr;
            }
          }

          await enhancePageQualityForExport(page, { eagerScrollImages: false });

          // Cancel any remaining stalled external subresources so Chromium's printToPDF proceeds immediately
          blockExternalSubresources = true;
          await page.evaluate(() => window.stop()).catch(() => {});

          if (htmlDocId) {
            tempDocuments.delete(htmlDocId);
            htmlDocId = null;
          }
        } else if (type === "word") {
          // Serve Word document binary via internal loopback endpoint (avoids inline base64 script injection and large setContent payloads)
          wordDocId = `word-${Date.now()}-${Math.random().toString(36).slice(2)}`;
          tempDocuments.set(wordDocId, {
            buffer: Buffer.from(payload, "base64"),
            mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            expires: Date.now() + 600000,
          });

          await page.goto(`http://127.0.0.1:${PORT}/word-renderer.html`, {
            waitUntil: "networkidle2",
            timeout: 90000,
          });

          const wordInternalUrl = `/api/internal-doc/${wordDocId}`;
          try {
            await page.evaluate(
              async (docUrl: string) => {
                return await (window as any).renderWordFromUrl(docUrl);
              },
              wordInternalUrl,
            );
          } catch (wordErr: any) {
            throw new Error("Failed to render Word document: " + (wordErr?.message || String(wordErr)));
          } finally {
            if (wordDocId) {
              tempDocuments.delete(wordDocId);
              wordDocId = null;
            }
          }

          // Extract the Word document's actual page dimensions & margins before normalizing
          // section.docx for multi-page Chromium print pagination.
          // Without moving top/bottom padding into PDF page margins, continuous multi-page
          // sections only receive top padding on page 1 and bottom padding on the final page.
          const wordMetrics = await page.evaluate(() => {
            const PX_TO_PT = 0.75; // 96px = 72pt = 1in
            const sections = Array.from(document.querySelectorAll("section.docx")) as HTMLElement[];
            const firstSection = sections[0];

            let widthPt = 0;
            let minHeightPt = 0;
            let paddingTopPt = 0;
            let paddingBottomPt = 0;

            if (firstSection) {
              const cs = window.getComputedStyle(firstSection);
              widthPt = (parseFloat(cs.width) || 0) * PX_TO_PT;
              minHeightPt = (parseFloat(cs.minHeight) || 0) * PX_TO_PT;
              paddingTopPt = (parseFloat(cs.paddingTop) || 0) * PX_TO_PT;
              paddingBottomPt = (parseFloat(cs.paddingBottom) || 0) * PX_TO_PT;
            }

            // Ensure every section has safe horizontal blank edges if the document omitted them
            for (const sec of sections) {
              const cs = window.getComputedStyle(sec);
              const leftPt = (parseFloat(cs.paddingLeft) || 0) * PX_TO_PT;
              const rightPt = (parseFloat(cs.paddingRight) || 0) * PX_TO_PT;
              if (leftPt < 28) {
                sec.style.paddingLeft = leftPt > 0 ? "28pt" : "54pt";
              }
              if (rightPt < 28) {
                sec.style.paddingRight = rightPt > 0 ? "28pt" : "54pt";
              }
            }

            // Apply print-pagination normalization:
            // 1. Switch wrapper & sections from flex/hidden to block/visible for reliable Chromium pagination.
            // 2. Remove vertical padding and min-height from section.docx so PDF @page margins apply
            //    uniformly to EVERY page (first, middle, and last) without forcing blank overflow pages.
            // 3. Neutralize docx-preview negative header/footer offsets that relied on section vertical padding.
            const style = document.createElement("style");
            style.id = "word-print-pagination-fix";
            style.textContent = `
              .docx-wrapper {
                display: block !important;
                background: #fff !important;
                padding: 0 !important;
              }
              section.docx {
                display: block !important;
                overflow: visible !important;
                box-shadow: none !important;
                margin: 0 auto !important;
                padding-top: 0 !important;
                padding-bottom: 0 !important;
                min-height: 0 !important;
                height: auto !important;
                max-width: 100% !important;
                box-sizing: border-box !important;
                page-break-after: always;
                break-after: page;
              }
              section.docx:last-child {
                page-break-after: auto;
                break-after: auto;
              }
              section.docx > header {
                margin-top: 0 !important;
              }
              section.docx > footer {
                margin-bottom: 0 !important;
              }
              .docx tr, .docx img, .docx figure {
                break-inside: avoid;
                page-break-inside: avoid;
              }
              .docx thead {
                display: table-header-group;
              }
              .docx h1, .docx h2, .docx h3, .docx h4, .docx h5, .docx h6 {
                break-after: avoid;
                page-break-after: avoid;
              }
              .docx p {
                orphans: 2;
                widows: 2;
              }
            `;
            document.head.appendChild(style);

            return { widthPt, minHeightPt, paddingTopPt, paddingBottomPt };
          });

          const DEFAULT_MARGIN_PT = 54; // ~19mm fallback when doc has no vertical margin
          const MIN_MARGIN_PT = 28; // ~10mm minimum safe blank edge
          const MAX_MARGIN_PT = 144; // 2in upper bound

          const normalizeVerticalMargin = (pt: number) =>
            pt > 0 ? Math.min(Math.max(pt, MIN_MARGIN_PT), MAX_MARGIN_PT) : DEFAULT_MARGIN_PT;

          const PT_TO_MM = 25.4 / 72;
          const ptToMm = (pt: number) => `${(pt * PT_TO_MM).toFixed(2)}mm`;

          const topMarginPt = normalizeVerticalMargin(wordMetrics.paddingTopPt);
          const bottomMarginPt = normalizeVerticalMargin(wordMetrics.paddingBottomPt);

          const hasValidPageSize =
            wordMetrics.widthPt >= 200 && wordMetrics.minHeightPt >= 200;

          wordPdfOptions = {
            ...(hasValidPageSize
              ? {
                  width: ptToMm(wordMetrics.widthPt),
                  height: ptToMm(wordMetrics.minHeightPt),
                }
              : { format: "A4" }),
            margin: {
              top: ptToMm(topMarginPt),
              right: 0,
              bottom: ptToMm(bottomMarginPt),
              left: 0,
            },
          };

          // Load crisp vector CJK & metric-aligned Office webfonts and decode all embedded Word images
          await enhancePageQualityForExport(page, { eagerScrollImages: false });
        } else {
          await browser.close();
          return res
            .status(400)
            .json({ error: "Invalid type. Must be 'url', 'html', 'word', or 'pdf'" });
        }

        // Emulate print media type for best layout.
        await page.emulateMediaType("screen");

        const pdfOptions: import("puppeteer").PDFOptions =
          type === "word"
            ? {
                printBackground: true,
                timeout: 120000,
                ...wordPdfOptions,
              }
            : {
                format: "A4",
                printBackground: true,
                timeout: 120000,
                margin: { top: "1cm", right: "1cm", bottom: "1cm", left: "1cm" },
              };

        pdfBuffer = await page.pdf(pdfOptions);
        await page.close();
      }

      if (format === "image" && pdfBuffer) {
        docId = `doc-${Date.now()}-${Math.random().toString(36).slice(2)}`;
        tempDocuments.set(docId, {
          buffer: pdfBuffer,
          mime: "application/pdf",
          expires: Date.now() + 600000,
        });

        // Convert PDF to images using streaming pipeline inside Chromium
        const imgPage = await browser.newPage();
        imgPage.setDefaultNavigationTimeout(300000);
        imgPage.setDefaultTimeout(300000);

        imgPage.on("console", (msg) => console.log("RENDERER LOG:", msg.text()));
        imgPage.on("pageerror", (err) => console.error("RENDERER ERROR:", err));

        // Prepare zip stream immediately
        res.setHeader("Content-Type", "application/zip");
        res.setHeader("Content-Disposition", "attachment; filename=document-images.zip");

        const archive = new ZipArchive({
          zlib: { level: 6 }, // Level 6 offers fast compression and low CPU overhead
        });

        archive.on("error", function (err) {
          console.error("Archive streaming error:", err);
          throw err;
        });

        archive.pipe(res);

        // Stream each rendered page directly into the zip archive as soon as it completes
        await imgPage.exposeFunction("onPageRendered", (pageNumber: number, _totalPages: number, base64Png: string) => {
          const imgBuffer = Buffer.from(base64Png, "base64");
          archive.append(imgBuffer, { name: `page-${pageNumber}.png` });
        });

        // Open local renderer page (same origin) to prevent CORS, CSP and serialization limits
        await imgPage.goto(`http://127.0.0.1:${PORT}/pdf-renderer.html`, {
          waitUntil: "networkidle2",
          timeout: 60000,
        });

        const internalUrl = `/api/internal-doc/${docId}`;
        await imgPage.evaluate(
          async (url: string) => {
            return await (window as any).renderPdfStreaming(url, { showPageNumbers: true });
          },
          internalUrl,
        );

        if (docId) {
          tempDocuments.delete(docId);
          docId = null;
        }

        await browser.close();
        archive.finalize();

      } else {
        await browser.close();
        
        res.setHeader("Content-Type", "application/pdf");
        res.setHeader("Content-Disposition", `attachment; filename=document.pdf`);
        res.end(pdfBuffer);
      }
    } catch (err: any) {
      console.error("Conversion Error:", err);
      if (docId) {
        tempDocuments.delete(docId);
      }
      if (htmlDocId) {
        tempDocuments.delete(htmlDocId);
      }
      if (wordDocId) {
        tempDocuments.delete(wordDocId);
      }
      if (browser) browser.close().catch(() => {});
      if (!res.headersSent) {
        res
          .status(500)
          .json({
            error: "Failed to generate file",
            details: err?.message || String(err),
          });
      }
    }
  });

  // Vite middleware for development or Static serve for production
  if (process.env.NODE_ENV !== "production") {
    // Dynamic import to avoid esbuild complaining when building the server for production
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    // The Vite build and bundled server are both emitted under project-root dist/.
    const clientDistPath = path.join(process.cwd(), "dist");
    app.use(express.static(clientDistPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(clientDistPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
