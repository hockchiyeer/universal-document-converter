import express from "express";
import path from "path";
import puppeteer from "puppeteer";
import { ZipArchive } from "archiver";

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
    const doc = tempDocuments.get(req.params.id);
    if (!doc) {
      return res.status(404).send("Document not found");
    }
    res.setHeader("Content-Type", doc.mime);
    res.setHeader("Content-Length", doc.buffer.length);
    res.setHeader("Access-Control-Allow-Origin", "*");
    res.end(doc.buffer);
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
        const scale = maxDim > 2500 ? 1.0 : (maxDim > 1400 ? 1.5 : 2.0);
        const viewport = page.getViewport({ scale: scale });

        canvas.width = viewport.width;
        canvas.height = viewport.height;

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
    if (!uploadId || chunkIndex === undefined || !totalChunks || !data) {
      return res.status(400).json({ error: "Invalid chunk parameters" });
    }

    let item = uploadChunks.get(uploadId);
    if (!item) {
      item = { chunks: new Array(totalChunks), totalChunks, expires: Date.now() + 600000 };
      uploadChunks.set(uploadId, item);
    }
    item.chunks[chunkIndex] = data;
    item.expires = Date.now() + 600000;

    res.json({ success: true, chunkIndex });
  });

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

    if (!type || !payload) {
      return res.status(400).json({ error: "Missing type or payload" });
    }

    let browser;
    let docId: string | null = null;
    let htmlDocId: string | null = null;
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

        // Configure viewport
        await page.setViewport({
          width: 1200,
          height: 800,
          deviceScaleFactor: 2,
        });

        let wordPdfOptions: Partial<import("puppeteer").PDFOptions> = {};

        if (type === "url") {
          // payload is a URL
          await page.goto(payload, { waitUntil: "domcontentloaded", timeout: 60000 });
          await page.waitForNetworkIdle({ idleTime: 500, concurrency: 2, timeout: 15000 }).catch(() => {});
          await page
            .evaluate(() => Promise.race([document.fonts.ready, new Promise((r) => setTimeout(r, 3000))]))
            .catch(() => {});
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
              reqUrl.startsWith("blob:")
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

          await page
            .evaluate(() => Promise.race([document.fonts.ready, new Promise((r) => setTimeout(r, 3000))]))
            .catch(() => {});

          // Cancel any remaining stalled external subresources so Chromium's printToPDF proceeds immediately
          blockExternalSubresources = true;
          await page.evaluate(() => window.stop()).catch(() => {});

          if (htmlDocId) {
            tempDocuments.delete(htmlDocId);
            htmlDocId = null;
          }
        } else if (type === "word") {
          // payload is base64 word file (.docx)
          const htmlContent = `
          <!DOCTYPE html>
          <html>
          <head>
              <meta charset="utf-8">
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
                  async function renderDoc() {
                      try {
                          const base64Data = "${payload}";
                          const binaryString = window.atob(base64Data);
                          const len = binaryString.length;
                          const bytes = new Uint8Array(len);
                          for (let i = 0; i < len; i++) {
                              bytes[i] = binaryString.charCodeAt(i);
                          }
                          
                          await docx.renderAsync(bytes, document.getElementById("container"), null, {
                              inWrapper: true,
                              ignoreWidth: false,
                              ignoreHeight: false,
                              ignoreFonts: false,
                              breakPages: true,
                              useBase64URL: true
                          });
                          
                          const el = document.createElement('div');
                          el.id = 'docx-render-done';
                          document.body.appendChild(el);
                      } catch (e) {
                          console.error(e);
                          const errorEl = document.createElement('div');
                          errorEl.id = 'docx-render-error';
                          errorEl.innerText = e.message;
                          document.body.appendChild(errorEl);
                      }
                  }
                  renderDoc();
              </script>
          </body>
          </html>
          `;
          await page.setContent(htmlContent, {
            waitUntil: "networkidle0",
            timeout: 90000,
          });

          // Wait for rendering to complete or fail
          await page.waitForFunction(
            "document.getElementById('docx-render-done') || document.getElementById('docx-render-error')",
            { timeout: 90000 },
          );

          const errorMessage = await page.evaluate(() => {
            const errEl = document.getElementById("docx-render-error");
            return errEl ? errEl.innerText : null;
          });

          if (errorMessage) {
            throw new Error("Failed to render Word document: " + errorMessage);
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
