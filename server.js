/* myTOOLS Backend - Advanced PDF Tools
   Notes:
   - Windows-friendly paths and LibreOffice integration
   - Placeholder comments for AI features and dashboard integration
*/
const express = require("express");
const cors = require("cors");
const multer = require("multer");
const fs = require("fs");
const path = require("path");
const PDFMergerImport = require("pdf-merger-js");
const PDFMerger = PDFMergerImport.default || PDFMergerImport;
const { PDFDocument } = require("pdf-lib");
const { execFile } = require("child_process");
const libre = require("libreoffice-convert");

const app = express();
const PORT = process.env.PORT || 3001;

// --- Paths ---
const ROOT_DIR = __dirname;
const UPLOADS_DIR = path.join(ROOT_DIR, "uploads");
const OUTPUTS_DIR = path.join(ROOT_DIR, "outputs");

// Windows-friendly LibreOffice binary path (adjust if needed)
const DEFAULT_SOFFICE =
  "C:\\\\Program Files\\\\LibreOffice\\\\program\\\\soffice.exe";
const SOFFICE_PATH = process.env.SOFFICE_PATH || DEFAULT_SOFFICE;
const SOFFICE_COM_PATH = path.join(path.dirname(SOFFICE_PATH), "soffice.com");
const SOFFICE_PATHS = [SOFFICE_COM_PATH, SOFFICE_PATH];

// --- Ensure folders exist ---
if (!fs.existsSync(UPLOADS_DIR)) fs.mkdirSync(UPLOADS_DIR, { recursive: true });
if (!fs.existsSync(OUTPUTS_DIR)) fs.mkdirSync(OUTPUTS_DIR, { recursive: true });

app.use(cors());
app.use(express.json());

// Serve frontend when running locally (avoids file:// CORS issues)
const FRONTEND_DIR = path.join(ROOT_DIR, "..", "frontend");
app.use(express.static(FRONTEND_DIR));

// Multer storage: keep original name, but use timestamped files to avoid collisions
const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, UPLOADS_DIR),
  filename: (_req, file, cb) => {
    const safeName = file.originalname.replace(/\s+/g, "_");
    cb(null, `${Date.now()}-${safeName}`);
  },
});
const upload = multer({ storage });

// libreoffice-convert expects: (document, format, filter, options, callback)
function convertAsync(inputBuf, ext, extra = {}) {
  const defaultFormat = ext.startsWith(".") ? ext.slice(1) : ext;
  const format = typeof extra.format === "string" ? extra.format : defaultFormat;
  const filter = typeof extra.filter === "string" ? extra.filter : "";
  const baseArgs = ["--norestore", "--nofirststartwizard"];
  const extraArgs = extra.options?.sofficeAdditionalArgs || [];
  const options = {
    sofficeBinaryPaths: SOFFICE_PATHS,
    fileName: extra.fileName,
    ...extra.options,
    sofficeAdditionalArgs: [...baseArgs, ...extraArgs],
  };

  return new Promise((resolve, reject) => {
    libre.convertWithOptions(inputBuf, format, filter, options, (err, done) => {
      if (err) return reject(err);
      resolve(done);
    });
  });
}

function execFileAsync(cmd, args, options = {}) {
  return new Promise((resolve, reject) => {
    execFile(cmd, args, options, (err, stdout, stderr) => {
      if (err) {
        err.stdout = stdout;
        err.stderr = stderr;
        return reject(err);
      }
      resolve({ stdout, stderr });
    });
  });
}

async function convertPdfWithPython(inputPath, outputPath) {
  const candidates = [];
  if (process.env.PYTHON_PATH) {
    candidates.push({
      cmd: process.env.PYTHON_PATH,
      args: ["-m", "pdf2docx", "convert", inputPath, outputPath],
    });
  }
  candidates.push(
    { cmd: "pdf2docx", args: ["convert", inputPath, outputPath] },
    { cmd: "py", args: ["-m", "pdf2docx", "convert", inputPath, outputPath] },
    { cmd: "python", args: ["-m", "pdf2docx", "convert", inputPath, outputPath] }
  );

  for (const c of candidates) {
    try {
      console.log(`PDF -> DOCX python fallback: ${c.cmd} ${c.args.join(" ")}`);
      await execFileAsync(c.cmd, c.args);
      if (fs.existsSync(outputPath)) return true;
    } catch (err) {
      console.error("Python fallback failed:", err.message);
    }
  }
  return false;
}

function safeUnlink(filePath) {
  if (fs.existsSync(filePath)) {
    try {
      fs.unlinkSync(filePath);
    } catch (err) {
      console.error("Cleanup error:", err.message);
    }
  }
}

function sendAndCleanup(res, filePath, downloadName) {
  res.download(filePath, downloadName, (err) => {
    if (err) console.error("Download error:", err.message);
    // Cleanup output and any temporary uploads after download attempt
    safeUnlink(filePath);
  });
}

// Health check
app.get("/api/health", (_req, res) => {
  res.json({ status: "ok", time: new Date().toISOString() });
});

function handleSingleUpload(req, res, next) {
  upload.single("file")(req, res, (err) => {
    if (err) {
      console.error("Upload error:", err);
      return res.status(400).json({ error: "Upload failed." });
    }
    next();
  });
}

// Word -> PDF
app.post("/api/word-to-pdf", handleSingleUpload, async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded." });

  const inputPath = req.file.path;
  const outputPath = path.join(
    OUTPUTS_DIR,
    `${path.parse(req.file.filename).name}.pdf`
  );

  try {
    const docxBuf = fs.readFileSync(inputPath);
    const pdfBuf = await convertAsync(docxBuf, "pdf");

    fs.writeFileSync(outputPath, pdfBuf);
    sendAndCleanup(res, outputPath, "converted.pdf");
  } catch (err) {
    console.error("Word -> PDF error:", err);
    res.status(500).json({ error: "Conversion failed." });
  } finally {
    safeUnlink(inputPath);
  }
});


// Merge PDFs (custom middleware to surface multer errors)
app.post("/api/merge-pdf", (req, res) => {
  upload.array("files", 10)(req, res, async (err) => {
    if (err) {
      console.error("Upload error:", err);
      return res.status(400).json({ error: "Upload failed." });
    }

    if (!req.files || req.files.length < 2) {
      return res.status(400).json({ error: "Upload at least 2 PDF files." });
    }

    const outputPath = path.join(OUTPUTS_DIR, `merged-${Date.now()}.pdf`);
    const merger = new PDFMerger();

    try {
      for (const file of req.files) {
        const absPath = path.resolve(file.path);
        await merger.add(absPath);
      }
      await merger.save(outputPath);
      sendAndCleanup(res, outputPath, "merged.pdf");
    } catch (mergeErr) {
      console.error("Merge error:", mergeErr);
      res.status(500).json({ error: "Merge failed." });
    } finally {
      req.files.forEach((f) => safeUnlink(f.path));
    }
  });
});

// Compress PDF (basic re-save)
app.post("/api/compress-pdf", handleSingleUpload, async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded." });

  const inputPath = req.file.path;
  const outputPath = path.join(
    OUTPUTS_DIR,
    `compressed-${Date.now()}.pdf`
  );

  try {
    const pdfBytes = fs.readFileSync(inputPath);
    const pdfDoc = await PDFDocument.load(pdfBytes);

    // Re-save to potentially reduce size (placeholder for advanced compression)
    const newBytes = await pdfDoc.save({ useObjectStreams: true });
    fs.writeFileSync(outputPath, newBytes);

    sendAndCleanup(res, outputPath, "compressed.pdf");
  } catch (err) {
    console.error("Compress error:", err);
    res.status(500).json({ error: "Compression failed." });
  } finally {
    safeUnlink(inputPath);
  }
});

// Image -> PDF (PNG/JPG to PDF)
app.post("/api/image-to-pdf", (req, res) => {
  upload.array("files", 20)(req, res, async (err) => {
    if (err) {
      console.error("Upload error:", err);
      return res.status(400).json({ error: "Upload failed." });
    }

    if (!req.files || req.files.length === 0) {
      return res.status(400).json({ error: "Upload at least 1 image." });
    }

    const outputPath = path.join(OUTPUTS_DIR, `images-${Date.now()}.pdf`);

    try {
      const pdfDoc = await PDFDocument.create();

      for (const file of req.files) {
        const imgBytes = fs.readFileSync(file.path);
        const ext = path.extname(file.originalname).toLowerCase();

        let img;
        if (ext === ".png") {
          img = await pdfDoc.embedPng(imgBytes);
        } else {
          // default to jpg for .jpg/.jpeg and others
          img = await pdfDoc.embedJpg(imgBytes);
        }

        const page = pdfDoc.addPage([img.width, img.height]);
        page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
      }

      const pdfBytes = await pdfDoc.save();
      fs.writeFileSync(outputPath, pdfBytes);
      sendAndCleanup(res, outputPath, "images.pdf");
    } catch (imgErr) {
      console.error("Image -> PDF error:", imgErr);
      res.status(500).json({ error: "Conversion failed." });
    } finally {
      req.files.forEach((f) => safeUnlink(f.path));
    }
  });
});

// Split PDF (by page range)
app.post("/api/split-pdf", handleSingleUpload, async (req, res) => {
  if (!req.file) return res.status(400).json({ error: "No file uploaded." });

  const range = String(req.body.range || "").trim();
  if (!range) {
    return res.status(400).json({ error: "Page range required (e.g. 1-3)." });
  }

  const inputPath = req.file.path;
  const outputPath = path.join(OUTPUTS_DIR, `split-${Date.now()}.pdf`);

  try {
    const pdfBytes = fs.readFileSync(inputPath);
    const srcDoc = await PDFDocument.load(pdfBytes);
    const totalPages = srcDoc.getPageCount();

    const [startStr, endStr] = range.split("-").map((s) => s.trim());
    const start = parseInt(startStr, 10);
    const end = parseInt(endStr || startStr, 10);

    if (
      Number.isNaN(start) ||
      Number.isNaN(end) ||
      start < 1 ||
      end < 1 ||
      start > end ||
      end > totalPages
    ) {
      return res
        .status(400)
        .json({ error: `Invalid range. Document has ${totalPages} pages.` });
    }

    const outDoc = await PDFDocument.create();
    const pages = await outDoc.copyPages(
      srcDoc,
      Array.from({ length: end - start + 1 }, (_, i) => start - 1 + i)
    );
    pages.forEach((p) => outDoc.addPage(p));

    const outBytes = await outDoc.save();
    fs.writeFileSync(outputPath, outBytes);
    sendAndCleanup(res, outputPath, "split.pdf");
  } catch (err) {
    console.error("Split error:", err);
    res.status(500).json({ error: "Split failed." });
  } finally {
    safeUnlink(inputPath);
  }
});

// Future endpoints: AI-based OCR, smart compression, dashboard
// TODO: Add user accounts, usage analytics, and premium limits.

app.listen(PORT, () => {
  console.log(`myTOOLS backend running on http://localhost:${PORT}`);
  console.log(`Using LibreOffice path: ${SOFFICE_PATH}`);
  console.log(`Using LibreOffice CLI path: ${SOFFICE_COM_PATH}`);
});
