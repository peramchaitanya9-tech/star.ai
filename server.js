import "dotenv/config";
import crypto from "crypto";
import fs from "fs";
import fsp from "fs/promises";
import os from "os";
import path from "path";
import { fileURLToPath } from "url";
import express from "express";
import rateLimit from "express-rate-limit";
import multer from "multer";
import mammoth from "mammoth";
import ExcelJS from "exceljs";
import { GoogleGenAI } from "@google/genai";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const DEFAULT_GEMINI_MODEL = "gemini-3.5-flash-lite";

const MAX_MESSAGE_LENGTH = 16000;
const MAX_HISTORY_TURNS = 30;
const MAX_HISTORY_ITEM_LENGTH = 16000;
const MAX_TOTAL_HISTORY_CHARS = 64000;
const MAX_ATTACHMENTS_PER_MESSAGE = 6;

const MAX_IMAGE_BYTES = 5 * 1024 * 1024; // 5 MB
const MAX_DOC_BYTES = 10 * 1024 * 1024; // 10 MB
const MAX_UPLOAD_BYTES = Math.max(MAX_IMAGE_BYTES, MAX_DOC_BYTES);
const MAX_DOC_TEXT_CHARS = 80000;
const MAX_XLSX_SHEETS = 15;
const MAX_XLSX_ROWS = 500;
const MAX_XLSX_COLS = 40;

const ATTACHMENT_TTL_MS = 2 * 60 * 60 * 1000; // 2 hours
const MAX_ATTACHMENT_STORE_BYTES = 80 * 1024 * 1024; // 80 MB total in memory

const UPLOAD_DIR = path.resolve(os.tmpdir(), "star-ai-uploads");
fs.mkdirSync(UPLOAD_DIR, { recursive: true });

// Purge stale temp files from any previous run
for (const entry of fs.readdirSync(UPLOAD_DIR)) {
  const full = path.resolve(UPLOAD_DIR, entry);
  if (full.startsWith(UPLOAD_DIR + path.sep)) {
    fs.unlink(full, () => {});
  }
}

const AVAILABLE_MODELS = [
  {
    id: "gemini-3.5-flash-lite",
    label: "Gemini 3.5 Flash Lite",
    description: "Fast, higher-quota default for everyday chat, files, images, and exam help",
  },
  {
    id: "gemini-helium",
    label: "Gemini Helium",
    description: "Balanced responses for chat, code, images, and documents (lower Free Tier limit)",
  },
  {
    id: "gemini-4-hydrogen",
    label: "Gemini 4 Hydrogen",
    description: "Stronger reasoning for complex coding, math, and detailed analysis",
  },
];

const ALLOWED_STYLES = {
  simple:
    "Use plain, easy-to-understand language, short sentences, and clear everyday examples.",
  professional:
    "Use a polished, clear, concise, and professional tone with well-structured formatting.",
  detailed:
    "Provide thorough, comprehensive, step-by-step explanations covering nuances, edge cases, and examples.",
  exam:
    "Write crisp, high-scoring exam-style answers. Start with a clear definition or direct statement, organize key points with numbered or bulleted headings, include examples or formulas when relevant, and end with a concise conclusion. Match the requested length (for example, 2-mark, 5-mark, or 10-mark answers).",
};

const ALLOWED_LANGUAGES = new Set([
  "Auto",
  "English",
  "Telugu",
  "Hindi",
  "Spanish",
  "French",
  "German",
  "Tamil",
  "Kannada",
  "Malayalam",
  "Arabic",
  "Japanese",
  "Chinese",
]);

const IMAGE_MIME_BY_EXT = {
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".png": "image/png",
  ".webp": "image/webp",
};

const DOC_MIME_BY_EXT = {
  ".pdf": "application/pdf",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".txt": "text/plain",
  ".csv": "text/csv",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};

const ALLOWED_EXTENSIONS = new Set([
  ...Object.keys(IMAGE_MIME_BY_EXT),
  ...Object.keys(DOC_MIME_BY_EXT),
]);

const ALLOWED_MIME_TYPES = new Set([
  "image/jpeg",
  "image/png",
  "image/webp",
  "application/pdf",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  "text/plain",
  "text/csv",
  "application/csv",
  "text/x-csv",
  "application/vnd.ms-excel",
  "application/octet-stream",
]);

function resolveDefaultModel() {
  const candidate = (process.env.GEMINI_MODEL || "").trim();
  if (/^gemini-[a-z0-9.-]+$/i.test(candidate)) {
    return candidate;
  }
  return DEFAULT_GEMINI_MODEL;
}

function getModelCatalog() {
  const models = [...AVAILABLE_MODELS];
  const envDefault = resolveDefaultModel();
  if (!models.some((m) => m.id === envDefault)) {
    models.unshift({
      id: envDefault,
      label: envDefault,
      description: "Configured default model",
    });
  }
  return { defaultModel: envDefault, models };
}

function resolveRequestedModel(requested) {
  const { defaultModel, models } = getModelCatalog();
  const allowedIds = new Set(models.map((m) => m.id));
  if (typeof requested === "string" && allowedIds.has(requested.trim())) {
    return requested.trim();
  }
  return defaultModel;
}

function buildSystemInstruction(styleKey, language) {
  const styleRule = ALLOWED_STYLES[styleKey] || ALLOWED_STYLES.professional;
  const langRule =
    language && language !== "Auto" && ALLOWED_LANGUAGES.has(language)
      ? `Respond strictly in ${language} unless the user explicitly asks to translate or switch languages.`
      : "Respond in the same language the user writes in.";

  return [
    "You are STAR AI, a helpful, accurate, and clear AI assistant.",
    "When asked your name or identity, identify yourself as STAR AI without mentioning internal model codenames.",
    "Give direct, accurate, well-structured answers in your own simple, natural words without filler or generic introductions.",
    "Remember and build naturally on follow-up questions and context from the current conversation.",
    "When analyzing images, read visible text accurately — including handwritten notes when legible — and clearly explain diagrams, charts, flowcharts, and tables.",
    "When analyzing documents or spreadsheets (PDF, DOCX, TXT, XLSX, CSV), read their actual contents rather than relying on file names, and use the uploaded content as your primary source.",
    "Support summarizing long documents, answering questions from study notes, giving helpful examples, and generating exam-style answers (such as 2-mark, 5-mark, or 10-mark answers) grounded in the uploaded file.",
    "If an answer is not found in the uploaded file, say so explicitly and clearly separate what is **From the uploaded file** from any **Additional general knowledge**.",
    "Never invent facts, quotes, statistics, or page numbers.",
    "If an uploaded image or document is unreadable, blurry, corrupted, or lacks enough legible content, explain the problem plainly instead of guessing.",
    "For programming questions, provide complete, clean, working code inside properly tagged Markdown code blocks (e.g., ```javascript, ```python, ```sql).",
    "Use Markdown headings, tables, and lists whenever they improve readability.",
    styleRule,
    langRule,
  ].join(" ");
}

// In-memory bounded attachment store (auto-expiring, no leftover disk files)
const attachmentStore = new Map();
let totalStoreBytes = 0;

function estimateEntryBytes(entry) {
  let bytes = 0;
  if (entry.base64) bytes += entry.base64.length;
  if (entry.extractedText) bytes += entry.extractedText.length * 2;
  return bytes;
}

function evictExpiredAttachments() {
  const now = Date.now();
  for (const [id, entry] of attachmentStore.entries()) {
    if (now - entry.createdAt > ATTACHMENT_TTL_MS) {
      totalStoreBytes = Math.max(0, totalStoreBytes - entry.bytes);
      attachmentStore.delete(id);
    }
  }
  while (totalStoreBytes > MAX_ATTACHMENT_STORE_BYTES && attachmentStore.size > 0) {
    const oldestKey = attachmentStore.keys().next().value;
    const oldest = attachmentStore.get(oldestKey);
    if (oldest) {
      totalStoreBytes = Math.max(0, totalStoreBytes - oldest.bytes);
    }
    attachmentStore.delete(oldestKey);
  }
}

setInterval(evictExpiredAttachments, 10 * 60 * 1000).unref();

function saveAttachmentRecord(record) {
  evictExpiredAttachments();
  const bytes = estimateEntryBytes(record);
  const full = { ...record, bytes, createdAt: Date.now() };
  attachmentStore.set(record.id, full);
  totalStoreBytes += bytes;
  evictExpiredAttachments();
  return full;
}

function isConfinedToUploadDir(targetPath) {
  const resolved = path.resolve(targetPath);
  return resolved.startsWith(UPLOAD_DIR + path.sep);
}

async function safeDeleteFile(filePath) {
  if (!filePath) return;
  try {
    if (isConfinedToUploadDir(filePath)) {
      await fsp.unlink(filePath);
    }
  } catch (_err) {
    // Already deleted or missing
  }
}

function verifyMagicBytes(buffer, ext) {
  if (!buffer || buffer.length < 4) return false;
  if (ext === ".jpg" || ext === ".jpeg") {
    return buffer[0] === 0xff && buffer[1] === 0xd8 && buffer[2] === 0xff;
  }
  if (ext === ".png") {
    return (
      buffer.length >= 8 &&
      buffer[0] === 0x89 &&
      buffer[1] === 0x50 &&
      buffer[2] === 0x4e &&
      buffer[3] === 0x47 &&
      buffer[4] === 0x0d &&
      buffer[5] === 0x0a &&
      buffer[6] === 0x1a &&
      buffer[7] === 0x0a
    );
  }
  if (ext === ".webp") {
    return (
      buffer.length >= 12 &&
      buffer.slice(0, 4).toString("ascii") === "RIFF" &&
      buffer.slice(8, 12).toString("ascii") === "WEBP"
    );
  }
  if (ext === ".pdf") {
    return buffer.length >= 5 && buffer.slice(0, 5).toString("ascii") === "%PDF-";
  }
  if (ext === ".docx" || ext === ".xlsx") {
    return (
      buffer[0] === 0x50 &&
      buffer[1] === 0x4b &&
      (buffer[2] === 0x03 || buffer[2] === 0x05 || buffer[2] === 0x07) &&
      (buffer[3] === 0x04 || buffer[3] === 0x06 || buffer[3] === 0x08)
    );
  }
  if (ext === ".txt" || ext === ".csv") {
    // Reject obvious binary files containing null bytes
    const checkLen = Math.min(buffer.length, 4096);
    for (let i = 0; i < checkLen; i++) {
      if (buffer[i] === 0x00) return false;
    }
    return true;
  }
  return false;
}

function formatExcelCell(value) {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toISOString().split("T")[0];
  if (typeof value === "object") {
    if ("text" in value && typeof value.text === "string") return value.text;
    if ("result" in value) return formatExcelCell(value.result);
    if (Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text || "").join("");
    }
    return String(value.hyperlink || "");
  }
  return String(value);
}

function sanitizeDisplayFilename(rawName) {
  const base = path.basename(String(rawName || "file"));
  return base.replace(/[^\w.\-() ]+/g, "_").slice(0, 120) || "file";
}

function truncateText(text) {
  const normalized = String(text || "").replace(/\r\n/g, "\n").trim();
  if (normalized.length <= MAX_DOC_TEXT_CHARS) {
    return { text: normalized, truncated: false, charCount: normalized.length };
  }
  return {
    text: normalized.slice(0, MAX_DOC_TEXT_CHARS),
    truncated: true,
    charCount: normalized.length,
  };
}

async function parseUploadedFile(filePath, originalName, ext) {
  const buffer = await fsp.readFile(filePath);
  if (buffer.length === 0) {
    throw Object.assign(new Error("The uploaded file is empty."), { status: 400 });
  }

  if (!verifyMagicBytes(buffer, ext)) {
    throw Object.assign(
      new Error(`The file content does not match the expected ${ext.toUpperCase()} format.`),
      { status: 400 }
    );
  }

  const displayName = sanitizeDisplayFilename(originalName);
  const id = crypto.randomUUID();

  if (IMAGE_MIME_BY_EXT[ext]) {
    if (buffer.length > MAX_IMAGE_BYTES) {
      throw Object.assign(new Error("Images must be 5 MB or smaller."), { status: 400 });
    }
    const mimeType = IMAGE_MIME_BY_EXT[ext];
    const base64 = buffer.toString("base64");
    const saved = saveAttachmentRecord({
      id,
      kind: "image",
      name: displayName,
      mimeType,
      size: buffer.length,
      base64,
    });
    return {
      id: saved.id,
      kind: saved.kind,
      name: saved.name,
      mimeType: saved.mimeType,
      size: saved.size,
      status: "ready",
    };
  }

  if (buffer.length > MAX_DOC_BYTES) {
    throw Object.assign(new Error("Documents must be 10 MB or smaller."), { status: 400 });
  }

  if (ext === ".pdf") {
    // Detect password-protected / encrypted PDFs cleanly before calling the model
    if (buffer.includes(Buffer.from("/Encrypt"))) {
      throw Object.assign(
        new Error(
          "This PDF appears to be password-protected or encrypted and cannot be read. Please remove the password and upload it again."
        ),
        { status: 400 }
      );
    }
    const saved = saveAttachmentRecord({
      id,
      kind: "pdf",
      name: displayName,
      mimeType: "application/pdf",
      size: buffer.length,
      base64: buffer.toString("base64"),
    });
    return {
      id: saved.id,
      kind: saved.kind,
      name: saved.name,
      mimeType: saved.mimeType,
      size: saved.size,
      status: "ready",
    };
  }

  if (ext === ".docx") {
    const result = await mammoth.extractRawText({ path: filePath });
    const rawText = (result && result.value) || "";
    if (!rawText.trim()) {
      throw Object.assign(new Error("No readable text was found inside this Word document."), {
        status: 400,
      });
    }
    const { text, truncated, charCount } = truncateText(rawText);
    const saved = saveAttachmentRecord({
      id,
      kind: "document",
      name: displayName,
      mimeType: DOC_MIME_BY_EXT[ext],
      size: buffer.length,
      extractedText: text,
      charCount,
      truncated,
    });
    return {
      id: saved.id,
      kind: saved.kind,
      name: saved.name,
      mimeType: saved.mimeType,
      size: saved.size,
      charCount: saved.charCount,
      truncated: saved.truncated,
      status: "ready",
    };
  }

  if (ext === ".xlsx") {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const sheetChunks = [];
    let sheetCount = 0;

    workbook.eachSheet((worksheet) => {
      if (sheetCount >= MAX_XLSX_SHEETS) return;
      sheetCount++;
      const rows = [];
      let rowCounter = 0;
      worksheet.eachRow({ includeEmpty: false }, (row) => {
        if (rowCounter >= MAX_XLSX_ROWS) return;
        rowCounter++;
        const values = [];
        const maxCol = Math.min(row.cellCount || 0, MAX_XLSX_COLS);
        for (let c = 1; c <= maxCol; c++) {
          const val = formatExcelCell(row.getCell(c).value).replace(/\s+/g, " ").trim();
          values.push(val);
        }
        if (values.some((v) => v !== "")) {
          rows.push(values.join(" | "));
        }
      });
      if (rows.length > 0) {
        sheetChunks.push(`Sheet: ${worksheet.name}\n${rows.join("\n")}`);
      }
    });

    if (sheetChunks.length === 0) {
      throw Object.assign(new Error("No readable rows were found inside this Excel file."), {
        status: 400,
      });
    }

    const { text, truncated, charCount } = truncateText(sheetChunks.join("\n\n"));
    const saved = saveAttachmentRecord({
      id,
      kind: "document",
      name: displayName,
      mimeType: DOC_MIME_BY_EXT[ext],
      size: buffer.length,
      extractedText: text,
      charCount,
      sheetCount,
      truncated,
    });
    return {
      id: saved.id,
      kind: saved.kind,
      name: saved.name,
      mimeType: saved.mimeType,
      size: saved.size,
      charCount: saved.charCount,
      sheetCount: saved.sheetCount,
      truncated: saved.truncated,
      status: "ready",
    };
  }

  // .txt and .csv
  const rawText = buffer.toString("utf8");
  if (!rawText.trim()) {
    throw Object.assign(new Error("The text file does not contain readable content."), {
      status: 400,
    });
  }
  const { text, truncated, charCount } = truncateText(rawText);
  const saved = saveAttachmentRecord({
    id,
    kind: "document",
    name: displayName,
    mimeType: DOC_MIME_BY_EXT[ext],
    size: buffer.length,
    extractedText: text,
    charCount,
    truncated,
  });
  return {
    id: saved.id,
    kind: saved.kind,
    name: saved.name,
    mimeType: saved.mimeType,
    size: saved.size,
    charCount: saved.charCount,
    truncated: saved.truncated,
    status: "ready",
  };
}

// Express setup
const app = express();
app.disable("x-powered-by");
app.set("trust proxy", 1);

app.use((_req, res, next) => {
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("Referrer-Policy", "no-referrer");
  res.setHeader("Permissions-Policy", "camera=(), geolocation=()");
  next();
});

app.use(express.json({ limit: "2mb" }));

// Rate limiters
const apiLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 180,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many requests. Please wait a few minutes and try again." },
});

const chatLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 40,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "You are sending messages too quickly. Please pause briefly and try again." },
});

const uploadLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 20,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many file uploads. Please wait a minute and try again." },
});

app.use("/api", apiLimiter);

// Multer config with strict disk confinement and random filenames
const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, UPLOAD_DIR),
  filename: (_req, file, cb) => {
    const ext = path.extname(file.originalname || "").toLowerCase();
    const safeExt = ALLOWED_EXTENSIONS.has(ext) ? ext : ".tmp";
    cb(null, `${crypto.randomUUID()}${safeExt}`);
  },
});

const upload = multer({
  storage,
  limits: {
    fileSize: MAX_UPLOAD_BYTES,
    files: 1,
    fields: 5,
  },
  fileFilter: (_req, file, cb) => {
    const ext = path.extname(file.originalname || "").toLowerCase();
    if (!ALLOWED_EXTENSIONS.has(ext)) {
      return cb(
        Object.assign(
          new Error(
            "Unsupported file type. Allowed: JPG, JPEG, PNG, WebP, PDF, DOCX, TXT, CSV, XLSX."
          ),
          { status: 400 }
        )
      );
    }
    const mime = String(file.mimetype || "").toLowerCase();
    if (mime && !ALLOWED_MIME_TYPES.has(mime)) {
      return cb(
        Object.assign(new Error("Unsupported file MIME type."), { status: 400 })
      );
    }
    return cb(null, true);
  },
});

function getGeminiClient() {
  const apiKey = (process.env.GEMINI_API_KEY || "").trim();
  if (!apiKey || apiKey === "YOUR_API_KEY" || apiKey === "MY_GEMINI_API_KEY") {
    return null;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { "User-Agent": "aistudio-build" } },
  });
}

function sanitizeHistory(rawHistory) {
  if (!Array.isArray(rawHistory)) return [];

  const valid = [];
  for (const entry of rawHistory) {
    if (!entry || typeof entry !== "object") continue;
    const role = entry.role === "user" ? "user" : entry.role === "assistant" ? "assistant" : null;
    if (!role || typeof entry.content !== "string") continue;

    const content = entry.content.trim();
    if (!content) continue;

    valid.push({
      role,
      content: content.slice(0, MAX_HISTORY_ITEM_LENGTH),
    });
  }

  const trimmed = [];
  let totalChars = 0;
  for (let i = valid.length - 1; i >= 0 && trimmed.length < MAX_HISTORY_TURNS; i--) {
    const item = valid[i];
    if (totalChars + item.content.length > MAX_TOTAL_HISTORY_CHARS && trimmed.length > 0) {
      break;
    }
    trimmed.unshift(item);
    totalChars += item.content.length;
  }

  while (trimmed.length > 0 && trimmed[0].role !== "user") {
    trimmed.shift();
  }

  return trimmed;
}

function resolveAttachmentRecords(ids) {
  if (!Array.isArray(ids) || ids.length === 0) return { records: [], missing: [] };
  evictExpiredAttachments();
  const unique = [...new Set(ids.filter((id) => typeof id === "string" && id.length <= 80))].slice(
    0,
    MAX_ATTACHMENTS_PER_MESSAGE
  );
  const records = [];
  const missing = [];
  for (const id of unique) {
    const found = attachmentStore.get(id);
    if (found) {
      records.push(found);
    } else {
      missing.push(id);
    }
  }
  return { records, missing };
}

function buildUserContentBlocks(messageText, attachments) {
  const blocks = [];
  for (const att of attachments) {
    if (att.kind === "image") {
      blocks.push({
        type: "image",
        mime_type: att.mimeType,
        data: att.base64,
      });
    } else if (att.kind === "pdf") {
      blocks.push({
        type: "document",
        mime_type: "application/pdf",
        data: att.base64,
      });
      blocks.push({
        type: "text",
        text: `[Attached PDF document: ${att.name}]`,
      });
    } else if (att.kind === "document") {
      const note = att.truncated
        ? `\n[Note: Content truncated to first ${MAX_DOC_TEXT_CHARS.toLocaleString()} characters of ${att.charCount.toLocaleString()}.]`
        : "";
      blocks.push({
        type: "text",
        text: `[Attached document: ${att.name}]${note}\n---\n${att.extractedText}\n---`,
      });
    }
  }

  blocks.push({
    type: "text",
    text: messageText,
  });

  return blocks;
}

function extractReplyText(interaction) {
  if (!interaction) return "";
  if (typeof interaction.output_text === "string" && interaction.output_text.trim()) {
    return interaction.output_text.trim();
  }
  if (Array.isArray(interaction.steps)) {
    const chunks = [];
    for (const step of interaction.steps) {
      if (step?.type === "model_output" && Array.isArray(step.content)) {
        for (const block of step.content) {
          if (block?.type === "text" && typeof block.text === "string") {
            chunks.push(block.text);
          }
        }
      }
    }
    if (chunks.length > 0) return chunks.join("").trim();
  }
  return "";
}

function mapApiError(err, activeModel = DEFAULT_GEMINI_MODEL) {
  const status = Number(err?.status || err?.statusCode || err?.response?.status) || 0;
  const rawMessage = String(err?.message || "");
  const lower = rawMessage.toLowerCase();

  if (status === 400 && (lower.includes("api key") || lower.includes("api_key_invalid"))) {
    return {
      status: 400,
      message: "The Gemini API key is invalid. Please check GEMINI_API_KEY in your environment settings.",
    };
  }
  if (status === 401 || status === 403 || lower.includes("permission_denied")) {
    return {
      status: 403,
      message: "Access to the Gemini API was denied. Please check your GEMINI_API_KEY in Settings > Secrets.",
    };
  }
  if (status === 404 || lower.includes("not_found")) {
    return {
      status: 404,
      message: `The selected model "${activeModel}" is unavailable. Try switching models in Settings.`,
    };
  }
  if (status === 429 || lower.includes("resource_exhausted") || lower.includes("quota") || lower.includes("rate limit")) {
    const retryMatch = rawMessage.match(/retry in\s+([0-9hms.\s]+)/i);
    const retryHint = retryMatch ? ` Retry in ${retryMatch[1].trim()},` : "";
    return {
      status: 429,
      message: `Daily or rate limit reached for "${activeModel}".${retryHint} switch to Gemini 3.5 Flash Lite in Settings, or select a billing-enabled API key in Settings > Secrets.`,
    };
  }
  if (status >= 500 || lower.includes("service_unavailable") || lower.includes("high demand")) {
    return {
      status: 503,
      message:
        "The selected model is temporarily experiencing high demand. Please retry shortly or switch models in Settings.",
    };
  }
  if (lower.includes("fetch failed") || lower.includes("enotfound") || lower.includes("network")) {
    return {
      status: 503,
      message: "Could not reach the Gemini API. Check your internet connection and try again.",
    };
  }
  return {
    status: 500,
    message: "STAR AI could not generate a response right now. Please try again.",
  };
}

function isRetryableError(err) {
  const status = Number(err?.status || err?.statusCode || err?.response?.status);
  if (status === 500 || status === 502 || status === 503 || status === 504) return true;
  const msg = String(err?.message || "").toLowerCase();
  return msg.includes("fetch failed") || msg.includes("econnreset") || msg.includes("timeout");
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

// Routes
app.get("/api/health", (_req, res) => {
  res.json({ status: "ok" });
});

app.get("/api/models", (_req, res) => {
  res.json(getModelCatalog());
});

app.post("/api/upload", uploadLimiter, (req, res) => {
  upload.single("file")(req, res, async (uploadErr) => {
    const tempPath = req.file?.path;
    try {
      if (uploadErr) {
        if (uploadErr.code === "LIMIT_FILE_SIZE") {
          return res.status(413).json({
            error: "File is too large. Max size is 5 MB for images and 10 MB for documents.",
          });
        }
        return res.status(uploadErr.status || 400).json({
          error: uploadErr.message || "Could not process the uploaded file.",
        });
      }

      if (!req.file || !tempPath) {
        return res.status(400).json({ error: "No file was uploaded." });
      }

      if (!isConfinedToUploadDir(tempPath)) {
        return res.status(400).json({ error: "Invalid upload path." });
      }

      const ext = path.extname(req.file.originalname || "").toLowerCase();
      const parsed = await parseUploadedFile(tempPath, req.file.originalname, ext);
      return res.json({ file: parsed });
    } catch (err) {
      console.error("[STAR AI /api/upload error]", err?.message || err);
      return res.status(err?.status || 500).json({
        error: err?.status ? err.message : "Failed to read the uploaded file. Please try another file.",
      });
    } finally {
      await safeDeleteFile(tempPath);
    }
  });
});

app.delete("/api/upload/:id", (req, res) => {
  const id = String(req.params.id || "");
  const entry = attachmentStore.get(id);
  if (entry) {
    totalStoreBytes = Math.max(0, totalStoreBytes - entry.bytes);
    attachmentStore.delete(id);
  }
  return res.json({ ok: true });
});

app.post("/api/chat", chatLimiter, async (req, res) => {
  const body = req.body;
  if (!body || typeof body !== "object") {
    return res.status(400).json({ error: "Invalid JSON request body." });
  }

  const rawMessage = typeof body.message === "string" ? body.message : "";
  const trimmedMessage = rawMessage.trim();
  const attachmentIds = Array.isArray(body.attachmentIds) ? body.attachmentIds : [];
  const contextAttachmentIds = Array.isArray(body.contextAttachmentIds)
    ? body.contextAttachmentIds
    : [];
  const wantsStream = body.stream === true;
  const activeModel = resolveRequestedModel(body.model);
  const styleKey =
    typeof body.style === "string" && ALLOWED_STYLES[body.style] ? body.style : "professional";
  const language =
    typeof body.language === "string" && ALLOWED_LANGUAGES.has(body.language)
      ? body.language
      : "Auto";

  if (!trimmedMessage && attachmentIds.length === 0) {
    return res.status(400).json({ error: "Please enter a message or attach a file." });
  }
  if (trimmedMessage.length > MAX_MESSAGE_LENGTH) {
    return res.status(400).json({
      error: `Message is too long. Please keep it under ${MAX_MESSAGE_LENGTH.toLocaleString()} characters.`,
    });
  }

  const ai = getGeminiClient();
  if (!ai) {
    return res.status(500).json({
      error:
        "GEMINI_API_KEY is not configured on the server. Add it to your .env file or Settings > Secrets.",
    });
  }

  const { records: currentAttachments, missing } = resolveAttachmentRecords(attachmentIds);
  if (attachmentIds.length > 0 && missing.length > 0 && currentAttachments.length === 0) {
    return res.status(400).json({
      error: "One or more attached files expired on the server. Please re-attach them and try again.",
    });
  }

  // Optionally attach still-cached files from earlier in the conversation for seamless follow-ups
  const currentIdSet = new Set(currentAttachments.map((a) => a.id));
  const { records: contextAttachments, missing: missingContext } = resolveAttachmentRecords(
    contextAttachmentIds.filter((id) => !currentIdSet.has(id))
  );
  const expiredContextNotice =
    missingContext.length > 0 && currentAttachments.length === 0 && contextAttachments.length === 0
      ? " Earlier file(s) referenced in this conversation are no longer cached on the server; if the user asks for exact contents from those files, ask them to re-attach the file rather than guessing."
      : "";

  const effectiveMessage =
    trimmedMessage || "Please analyze the attached file(s) and highlight the key details.";

  const history = sanitizeHistory(body.history);
  const systemInstruction = buildSystemInstruction(styleKey, language) + expiredContextNotice;

  let inputPayload;
  if (
    history.length === 0 &&
    currentAttachments.length === 0 &&
    contextAttachments.length === 0
  ) {
    inputPayload = effectiveMessage;
  } else {
    const steps = [];
    // Include still-cached context files once at the start of the turn history if present
    if (contextAttachments.length > 0) {
      steps.push({
        type: "user_input",
        content: buildUserContentBlocks(
          "Reference file(s) uploaded earlier in this conversation:",
          contextAttachments
        ),
      });
      steps.push({
        type: "model_output",
        content: [{ type: "text", text: "Understood, I have reviewed the attached file(s)." }],
      });
    }

    for (const item of history) {
      steps.push({
        type: item.role === "user" ? "user_input" : "model_output",
        content: [{ type: "text", text: item.content }],
      });
    }

    steps.push({
      type: "user_input",
      content: buildUserContentBlocks(effectiveMessage, currentAttachments),
    });
    inputPayload = steps;
  }

  const baseRequestOptions = {
    model: activeModel,
    input: inputPayload,
    system_instruction: systemInstruction,
    store: false,
  };
  if (activeModel === "gemini-helium") {
    baseRequestOptions.generation_config = { thinking_level: "low" };
  }

  // Streaming SSE path
  if (wantsStream) {
    res.setHeader("Content-Type", "text/event-stream; charset=utf-8");
    res.setHeader("Cache-Control", "no-cache, no-transform");
    res.setHeader("Connection", "keep-alive");
    res.setHeader("X-Accel-Buffering", "no");
    res.flushHeaders?.();

    let clientClosed = false;
    req.on("close", () => {
      clientClosed = true;
    });

    const writeEvent = (payload) => {
      if (!clientClosed && !res.writableEnded) {
        res.write(`data: ${JSON.stringify(payload)}\n\n`);
      }
    };

    try {
      let emittedChars = 0;
      let streamError = null;

      for (let attempt = 1; attempt <= 2 && !clientClosed; attempt++) {
        streamError = null;
        try {
          const stream = await ai.interactions.create({
            ...baseRequestOptions,
            stream: true,
          });

          for await (const event of stream) {
            if (clientClosed) break;
            if (
              event.event_type === "step.delta" &&
              event.delta?.type === "text" &&
              event.delta.text
            ) {
              emittedChars += event.delta.text.length;
              writeEvent({ type: "delta", text: event.delta.text });
            } else if (event.event_type === "error") {
              const code = String(event.error?.code || "");
              const msg = String(event.error?.message || "Upstream streaming error.");
              streamError = Object.assign(new Error(msg), {
                code,
                status: code === "service_unavailable" ? 503 : code === "resource_exhausted" ? 429 : 500,
              });
              break;
            }
          }
        } catch (err) {
          streamError = err;
        }

        if (!streamError || emittedChars > 0) break;
        if (attempt < 2 && isRetryableError(streamError)) {
          await sleep(600);
          continue;
        }
        break;
      }

      if (streamError) {
        throw streamError;
      }

      if (!clientClosed) {
        if (emittedChars === 0) {
          writeEvent({
            type: "error",
            error: "STAR AI returned an empty response. Please try rephrasing your message.",
          });
        } else {
          writeEvent({ type: "done", model: activeModel });
        }
        res.end();
      }
    } catch (err) {
      console.error("[STAR AI /api/chat stream error]", err?.status || "", err?.message || err);
      const mapped = mapApiError(err, activeModel);
      writeEvent({ type: "error", error: mapped.message });
      if (!res.writableEnded) res.end();
    }
    return;
  }

  // Non-streaming JSON path
  try {
    let interaction = null;
    let lastError = null;
    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        interaction = await ai.interactions.create(baseRequestOptions);
        break;
      } catch (err) {
        lastError = err;
        if (attempt < 3 && isRetryableError(err)) {
          await sleep(400 * Math.pow(2, attempt - 1));
          continue;
        }
        throw err;
      }
    }

    if (!interaction) throw lastError || new Error("Empty response from Gemini API.");
    const reply = extractReplyText(interaction);
    if (!reply) {
      return res.status(502).json({
        error: "STAR AI returned an empty response. Please try rephrasing your message.",
      });
    }
    return res.json({ reply, model: activeModel });
  } catch (err) {
    console.error("[STAR AI /api/chat error]", err?.status || "", err?.message || err);
    const mapped = mapApiError(err, activeModel);
    return res.status(mapped.status).json({ error: mapped.message });
  }
});

// Unknown API routes return clean JSON 404
app.use("/api", (_req, res) => {
  res.status(404).json({ error: "API endpoint not found." });
});

// Express JSON / payload error handler
app.use((err, _req, res, next) => {
  if (err && err.type === "entity.parse.failed") {
    return res.status(400).json({ error: "Malformed JSON payload." });
  }
  if (err && err.type === "entity.too.large") {
    return res.status(413).json({ error: "Request payload is too large." });
  }
  return next(err);
});

const publicDir = path.join(__dirname, "public");
app.use(express.static(publicDir, { extensions: ["html"] }));

app.get("*", (_req, res) => {
  res.sendFile(path.join(publicDir, "index.html"));
});

app.listen(PORT, "0.0.0.0", () => {
  console.log(`STAR AI server running at http://localhost:${PORT}`);
});
