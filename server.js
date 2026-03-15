const express = require("express");
const cors = require("cors");
const multer = require("multer");
const { generateDocx } = require("./generate");

const app = express();
const PORT = process.env.PORT || 3000;
const API_KEY = process.env.API_KEY || "change-me-to-a-secret";

// ─── Middleware ───────────────────────────────────────────────────
app.use(cors());
app.use(express.json({ limit: "50mb" }));

// Store uploaded logos in memory
const upload = multer({ storage: multer.memoryStorage() });

// Simple API key auth
function authenticate(req, res, next) {
  const key = req.headers["x-api-key"];
  if (key !== API_KEY) {
    return res.status(401).json({ error: "Invalid API key" });
  }
  next();
}

// ─── Health Check ────────────────────────────────────────────────
app.get("/health", (req, res) => {
  res.json({ status: "ok", service: "arabic-docx-api" });
});

// ─── Upload Logos (one-time setup) ───────────────────────────────
// Logos are stored in memory. On Render free tier, they'll reset on
// redeploy, so you can also store them as base64 in env vars.
let logoLeft = null;   // Ministry logo
let logoRight = null;  // Municipality logo

app.post("/upload-logo", authenticate, upload.single("logo"), (req, res) => {
  const side = req.query.side; // "left" or "right"
  if (!req.file) return res.status(400).json({ error: "No file uploaded" });
  if (side === "left") {
    logoLeft = req.file.buffer;
    console.log(`Left logo uploaded: ${req.file.size} bytes`);
  } else if (side === "right") {
    logoRight = req.file.buffer;
    console.log(`Right logo uploaded: ${req.file.size} bytes`);
  } else {
    return res.status(400).json({ error: 'Specify ?side=left or ?side=right' });
  }
  res.json({ success: true, side, size: req.file.size });
});

// ─── Set Logos via Base64 (alternative to file upload) ───────────
app.post("/set-logos-base64", authenticate, (req, res) => {
  const { left, right } = req.body;
  if (left) {
    logoLeft = Buffer.from(left, "base64");
    console.log(`Left logo set from base64: ${logoLeft.length} bytes`);
  }
  if (right) {
    logoRight = Buffer.from(right, "base64");
    console.log(`Right logo set from base64: ${logoRight.length} bytes`);
  }
  res.json({
    success: true,
    leftSet: !!logoLeft,
    rightSet: !!logoRight,
  });
});

// ─── Generate DOCX ──────────────────────────────────────────────
app.post("/generate", authenticate, async (req, res) => {
  try {
    const { structuredContent, diagramsSvg, fileName, headerTitle } = req.body;

    if (!structuredContent) {
      return res.status(400).json({ error: "structuredContent is required" });
    }

    console.log(`Generating DOCX for: ${fileName || "document"}`);
    console.log(`Content length: ${structuredContent.length} chars`);
    console.log(`Diagrams: ${diagramsSvg ? "yes" : "no"}`);
    console.log(`Logos: left=${!!logoLeft}, right=${!!logoRight}`);

    // Check for logos from environment variables as fallback
    let leftLogoBuffer = logoLeft;
    let rightLogoBuffer = logoRight;

    if (!leftLogoBuffer && process.env.LOGO_LEFT_BASE64) {
      leftLogoBuffer = Buffer.from(process.env.LOGO_LEFT_BASE64, "base64");
    }
    if (!rightLogoBuffer && process.env.LOGO_RIGHT_BASE64) {
      rightLogoBuffer = Buffer.from(process.env.LOGO_RIGHT_BASE64, "base64");
    }

    const buffer = await generateDocx({
      structuredContent,
      diagramsSvg: diagramsSvg || "",
      fileName: fileName || "document",
      headerTitle: headerTitle || "",
      logoLeft: leftLogoBuffer,
      logoRight: rightLogoBuffer,
    });

    res.set({
      "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "Content-Disposition": `attachment; filename="${encodeURIComponent(fileName || "document")}.docx"`,
      "Content-Length": buffer.length,
    });

    res.send(buffer);
    console.log(`DOCX generated: ${buffer.length} bytes`);
  } catch (err) {
    console.error("Generate error:", err);
    res.status(500).json({ error: err.message });
  }
});

// ─── Start Server ────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`Arabic DOCX API running on port ${PORT}`);
  console.log(`Health check: http://localhost:${PORT}/health`);
});
