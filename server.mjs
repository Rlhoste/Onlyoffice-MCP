#!/usr/bin/env node

import fs from "node:fs";
import crypto from "node:crypto";
import http from "node:http";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { WebSocketServer, WebSocket } from "ws";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import * as z from "zod/v4";
import { createSerialQueue } from "./serial-queue.mjs";

const HOST = "127.0.0.1";
const PORT = Number.parseInt(process.env.ONLYOFFICE_BRIDGE_PORT || "2021", 10);
const TOKEN_FILE = new URL("./bridge-token", import.meta.url);
const REQUEST_TIMEOUT_MS = 10_000;
const INTERNAL_PROTOCOL_VERSION = 1;
const INTERNAL_REQUEST_TIMEOUT_MS = REQUEST_TIMEOUT_MS + 2_000;
const execFileAsync = promisify(execFile);

function readToken() {
  const token = fs.readFileSync(TOKEN_FILE, "utf8").trim();
  if (!/^[a-f0-9]{64}$/.test(token)) {
    throw new Error("bridge-token must contain exactly 32 random bytes encoded as lowercase hexadecimal");
  }
  return token;
}

const token = readToken();
let plugin = null;
let connectedAt = null;
const pending = new Map();
const enqueueCommand = createSerialQueue();
let ownsHttpServer = false;
let ownershipAttempt = null;

function closePending(message) {
  for (const { reject, timer } of pending.values()) {
    clearTimeout(timer);
    reject(new Error(message));
  }
  pending.clear();
}

function isAuthorized(req) {
  const supplied = req.headers.authorization?.replace(/^Bearer\s+/i, "") || "";
  return supplied.length === token.length &&
    crypto.timingSafeEqual(Buffer.from(supplied), Buffer.from(token));
}

function writeJson(res, statusCode, value) {
  const body = JSON.stringify(value);
  res.writeHead(statusCode, {
    "content-type": "application/json",
    "content-length": Buffer.byteLength(body),
    "cache-control": "no-store",
  });
  res.end(body);
}

function localStatus() {
  return {
    protocolVersion: INTERNAL_PROTOCOL_VERSION,
    connected: Boolean(plugin && plugin.readyState === WebSocket.OPEN),
    connectedAt,
    endpoint: `ws://${HOST}:${PORT}/plugin`,
    mode: "read-write-confirmed",
  };
}

async function readJsonBody(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > 1024 * 1024) throw new Error("Request body is too large");
    chunks.push(chunk);
  }
  return JSON.parse(Buffer.concat(chunks).toString("utf8"));
}

const httpServer = http.createServer(async (req, res) => {
  let url;
  try {
    url = new URL(req.url, `http://${HOST}:${PORT}`);
  } catch {
    writeJson(res, 400, { error: "Invalid URL" });
    return;
  }

  if (url.pathname === "/bridge/status" && req.method === "GET") {
    if (!isAuthorized(req)) {
      writeJson(res, 401, { error: "Unauthorized" });
      return;
    }
    writeJson(res, 200, localStatus());
    return;
  }

  if (url.pathname === "/bridge/command" && req.method === "POST") {
    if (!isAuthorized(req)) {
      writeJson(res, 401, { error: "Unauthorized" });
      return;
    }
    try {
      const body = await readJsonBody(req);
      if (!body || typeof body.method !== "string" || !body.params || typeof body.params !== "object") {
        throw new Error("Invalid bridge command");
      }
      const value = await enqueueCommand(() => sendCommandToPlugin(body.method, body.params));
      writeJson(res, 200, { result: value });
    } catch (error) {
      writeJson(res, 502, { error: error instanceof Error ? error.message : String(error) });
    }
    return;
  }

  writeJson(res, 404, { error: "Not found" });
});

const wss = new WebSocketServer({ noServer: true, maxPayload: 2 * 1024 * 1024 });

httpServer.on("upgrade", (req, socket, head) => {
  let url;
  try {
    url = new URL(req.url, `http://${HOST}:${PORT}`);
  } catch {
    socket.destroy();
    return;
  }
  const supplied = url.searchParams.get("token") || "";
  const valid = url.pathname === "/plugin" && supplied.length === token.length &&
    crypto.timingSafeEqual(Buffer.from(supplied), Buffer.from(token));
  if (!valid) {
    socket.write("HTTP/1.1 401 Unauthorized\r\nConnection: close\r\n\r\n");
    socket.destroy();
    return;
  }
  wss.handleUpgrade(req, socket, head, ws => wss.emit("connection", ws));
});

wss.on("connection", ws => {
  if (plugin && plugin.readyState === WebSocket.OPEN) plugin.close(1008, "replaced");
  plugin = ws;
  connectedAt = new Date().toISOString();
  console.error("ONLYOFFICE presentation plugin connected");

  ws.on("message", raw => {
    let message;
    try {
      message = JSON.parse(raw.toString("utf8"));
    } catch {
      return;
    }
    if (!message || typeof message.id !== "string") return;
    const request = pending.get(message.id);
    if (!request) return;
    pending.delete(message.id);
    clearTimeout(request.timer);
    if (message.error) request.reject(new Error(String(message.error)));
    else request.resolve(message.result);
  });

  ws.on("close", () => {
    if (plugin === ws) {
      plugin = null;
      connectedAt = null;
      closePending("ONLYOFFICE plugin disconnected");
    }
  });
  ws.on("error", error => console.error(`Plugin WebSocket error: ${error.message}`));
});

function sendCommandToPlugin(method, params = {}) {
  return new Promise((resolve, reject) => {
    if (!plugin || plugin.readyState !== WebSocket.OPEN) {
      reject(new Error("ONLYOFFICE plugin is not connected. Open a presentation after installing the bridge."));
      return;
    }
    const id = crypto.randomUUID();
    const timer = setTimeout(() => {
      pending.delete(id);
      reject(new Error(`Timeout while waiting for ONLYOFFICE method ${method}`));
    }, REQUEST_TIMEOUT_MS);
    pending.set(id, { resolve, reject, timer });
    plugin.send(JSON.stringify({ id, method, params }), error => {
      if (!error) return;
      clearTimeout(timer);
      pending.delete(id);
      reject(error);
    });
  });
}

async function requestOwner(path, options = {}) {
  const response = await fetch(`http://${HOST}:${PORT}${path}`, {
    ...options,
    headers: {
      authorization: `Bearer ${token}`,
      ...(options.body ? { "content-type": "application/json" } : {}),
      ...options.headers,
    },
    signal: AbortSignal.timeout(INTERNAL_REQUEST_TIMEOUT_MS),
  });
  const value = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(value.error || `Bridge owner returned HTTP ${response.status}`);
  return value;
}

async function verifyOwner() {
  const status = await requestOwner("/bridge/status");
  if (status.protocolVersion !== INTERNAL_PROTOCOL_VERSION) {
    throw new Error(`Incompatible bridge owner protocol on ${HOST}:${PORT}`);
  }
  return status;
}

function tryOwnHttpServer() {
  return new Promise((resolve, reject) => {
    function cleanup() {
      httpServer.off("error", onError);
      httpServer.off("listening", onListening);
    }
    function onError(error) {
      cleanup();
      if (error.code === "EADDRINUSE") resolve(false);
      else reject(error);
    }
    function onListening() {
      cleanup();
      resolve(true);
    }
    httpServer.once("error", onError);
    httpServer.once("listening", onListening);
    httpServer.listen(PORT, HOST);
  });
}

async function initializeOwnership() {
  if (ownsHttpServer) return "owner";
  if (ownershipAttempt) return ownershipAttempt;
  ownershipAttempt = (async () => {
    if (await tryOwnHttpServer()) {
      ownsHttpServer = true;
      console.error(`ONLYOFFICE loopback bridge listening on ${HOST}:${PORT}`);
      return "owner";
    }
    await verifyOwner();
    console.error(`ONLYOFFICE loopback bridge reusing owner on ${HOST}:${PORT}`);
    return "proxy";
  })();
  try {
    return await ownershipAttempt;
  } finally {
    ownershipAttempt = null;
  }
}

async function sendCommand(method, params = {}) {
  await initializeOwnership();
  if (ownsHttpServer) return enqueueCommand(() => sendCommandToPlugin(method, params));
  try {
    const response = await requestOwner("/bridge/command", {
      method: "POST",
      body: JSON.stringify({ method, params }),
    });
    return response.result;
  } catch (error) {
    if (!(error instanceof TypeError) && error?.cause?.code !== "ECONNREFUSED") throw error;
    await initializeOwnership();
    if (ownsHttpServer) return enqueueCommand(() => sendCommandToPlugin(method, params));
    throw error;
  }
}

async function connectionStatus() {
  await initializeOwnership();
  if (ownsHttpServer) return { ...localStatus(), bridgeProcess: "owner" };
  return { ...(await verifyOwner()), bridgeProcess: "proxy" };
}

function result(value) {
  return { content: [{ type: "text", text: JSON.stringify(value, null, 2) }], structuredContent: value };
}

function failure(error) {
  return { isError: true, content: [{ type: "text", text: error instanceof Error ? error.message : String(error) }] };
}

async function captureOnlyOfficeWindow() {
  const { stdout } = await execFileAsync("xwininfo", ["-root", "-tree"], {
    encoding: "utf8",
    maxBuffer: 4 * 1024 * 1024,
  });
  const candidates = [];
  for (const line of stdout.split("\n")) {
    const match = line.match(/^\s*(0x[0-9a-f]+)\s+"([^"]*ONLYOFFICE[^"]*)".*?\s(\d+)x(\d+)[+-]/i);
    if (!match) continue;
    const width = Number(match[3]);
    const height = Number(match[4]);
    if (width < 800 || height < 500) continue;
    candidates.push({ id: match[1], title: match[2], width, height, area: width * height });
  }
  if (!candidates.length) {
    throw new Error("No visible ONLYOFFICE presentation window was found on the X11 desktop");
  }
  candidates.sort((a, b) => {
    const aPresentation = /presentation|\.pptx/i.test(a.title) ? 1 : 0;
    const bPresentation = /presentation|\.pptx/i.test(b.title) ? 1 : 0;
    return bPresentation - aPresentation || b.area - a.area;
  });
  const window = candidates[0];
  const { stdout: png } = await execFileAsync("import", ["-window", window.id, "png:-"], {
    encoding: "buffer",
    maxBuffer: 32 * 1024 * 1024,
  });
  if (!Buffer.isBuffer(png) || png.length < 1000) {
    throw new Error("ONLYOFFICE window capture returned no usable PNG image");
  }
  return { ...window, png };
}

function imageResult(metadata, png) {
  return {
    content: [
      { type: "text", text: JSON.stringify(metadata, null, 2) },
      { type: "image", data: png.toString("base64"), mimeType: "image/png" },
    ],
    structuredContent: metadata,
  };
}

const mcp = new McpServer({ name: "onlyoffice-presentation-bridge", version: "0.1.0" });

const hexColor = z.string().regex(/^[0-9A-Fa-f]{6}$/).describe("Six-digit RGB color without #");
const textParagraph = z.object({
  text: z.string().max(5000),
  fontSizePt: z.number().min(6).max(96).default(18),
  fontColorHex: hexColor.default("111111"),
  fontFamily: z.string().min(1).max(100).default("Calibri"),
  bold: z.boolean().default(false),
  italic: z.boolean().default(false),
  align: z.enum(["left", "center", "right", "justify"]).default("left"),
  bulletChar: z.string().min(1).max(2).optional(),
  spacingBeforePt: z.number().min(0).max(100).default(0),
  spacingAfterPt: z.number().min(0).max(100).default(0),
  lineSpacing: z.number().min(0.8).max(3).default(1),
});
const tableData = z.array(
  z.array(z.string().max(1000)).min(1).max(12)
).min(1).max(30);
const nativeTableStyle = {
  fontFamily: z.string().min(1).max(100).default("Arial"),
  headerFontSizePt: z.number().min(6).max(48).default(11),
  bodyFontSizePt: z.number().min(6).max(48).default(11),
  headerFillColorHex: hexColor.default("B56A10"),
  headerFontColorHex: hexColor.default("FFFFFF"),
  bodyFillColorHex: hexColor.default("FFFFFF"),
  bodyFontColorHex: hexColor.default("202433"),
  highlightFillColorHex: hexColor.default("F8EBCF"),
  highlightFontColorHex: hexColor.default("B56A10"),
  borderColorHex: hexColor.default("D9DCE6"),
  borderWidthMm: z.number().min(0).max(5).default(0.2),
  cellPaddingMm: z.number().min(0).max(10).default(1.5),
  rowHeightsMm: z.array(z.number().positive().max(100)).min(1).max(30).optional()
    .describe("Optional explicit height for each table row, in millimetres"),
  headerRows: z.number().int().min(0).max(5).default(1),
  highlightRows: z.array(z.number().int().min(0).max(29)).max(10).default([]),
  firstColumnAlign: z.enum(["left", "center", "right"]).default("left"),
  otherColumnsAlign: z.enum(["left", "center", "right"]).default("center"),
};

mcp.registerTool("connection_status", {
  description: "Check whether the local ONLYOFFICE Desktop presentation plugin is connected. Read-only.",
  inputSchema: {},
}, async () => {
  try { return result(await connectionStatus()); }
  catch (error) { return failure(error); }
});

mcp.registerTool("presentation_inspect", {
  description: "Inspect the presentation currently open in ONLYOFFICE Desktop. Returns only metadata and drawing counts. Read-only.",
  inputSchema: {},
}, async () => {
  try { return result(await sendCommand("presentation_inspect")); }
  catch (error) { return failure(error); }
});

mcp.registerTool("slide_inspect", {
  description: "Inspect one slide in the presentation currently open in ONLYOFFICE Desktop. Uses a zero-based slide index. Read-only.",
  inputSchema: { slideIndex: z.number().int().min(0).optional().describe("Zero-based slide index; omit for the current slide") },
}, async ({ slideIndex }) => {
  try { return result(await sendCommand("slide_inspect", { slideIndex })); }
  catch (error) { return failure(error); }
});

mcp.registerTool("render_slide", {
  description: "Visually inspect a slide by activating it in ONLYOFFICE Desktop and returning a PNG capture of the actual editor window. Read-only; the active slide changes but presentation content is not modified.",
  inputSchema: {
    slideIndex: z.number().int().min(0).describe("Zero-based slide index to display and capture"),
  },
}, async ({ slideIndex }) => {
  try {
    const activation = await sendCommand("activate_slide", { slideIndex });
    if (!activation?.ok) throw new Error(activation?.error || "ONLYOFFICE did not activate the requested slide");
    await new Promise(resolve => setTimeout(resolve, 750));
    const capture = await captureOnlyOfficeWindow();
    return imageResult({
      ok: true,
      slideIndex,
      currentSlideIndex: activation.currentSlideIndex,
      windowTitle: capture.title,
      widthPx: capture.width,
      heightPx: capture.height,
      capture: "actual ONLYOFFICE Desktop editor window",
    }, capture.png);
  } catch (error) {
    return failure(error);
  }
});

mcp.registerTool("copy_drawing", {
  description: "Copy an inspected native drawing from one slide to another while preserving its exact style and content. Exact source geometry is required as a safety fingerprint. The copy may be repositioned without recreating it. Requires confirm=true.",
  inputSchema: {
    sourceSlideIndex: z.number().int().min(0),
    sourceDrawingIndex: z.number().int().min(0),
    expectedX: z.number().finite(),
    expectedY: z.number().finite(),
    expectedWidth: z.number().finite().positive(),
    expectedHeight: z.number().finite().positive(),
    targetSlideIndex: z.number().int().min(0),
    targetXMm: z.number().min(0).max(500).optional(),
    targetYMm: z.number().min(0).max(500).optional(),
    name: z.string().min(1).max(200).optional(),
    confirm: z.literal(true).describe("Must be true to authorize creation of the copied drawing"),
  },
}, async params => {
  try { return result(await sendCommand("copy_drawing", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("add_textbox", {
  description: "Add one editable text box to a slide in the presentation currently open in ONLYOFFICE Desktop. Requires confirm=true.",
  inputSchema: {
    text: z.string().min(1).max(5000),
    slideIndex: z.number().int().min(0).optional().describe("Zero-based slide index; omit for the current slide"),
    xMm: z.number().min(0).max(500).default(20),
    yMm: z.number().min(0).max(500).default(20),
    widthMm: z.number().positive().max(500).default(120),
    heightMm: z.number().positive().max(500).default(20),
    fontSizePt: z.number().min(6).max(96).default(24),
    fontColorHex: hexColor.default("111111"),
    fontFamily: z.string().min(1).max(100).default("Calibri"),
    bold: z.boolean().default(false),
    italic: z.boolean().default(false),
    align: z.enum(["left", "center", "right", "justify"]).default("left"),
    verticalAlign: z.enum(["top", "center", "bottom"]).default("top"),
    paddingLeftMm: z.number().min(0).max(50).default(0),
    paddingTopMm: z.number().min(0).max(50).default(0),
    paddingRightMm: z.number().min(0).max(50).default(0),
    paddingBottomMm: z.number().min(0).max(50).default(0),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("add_textbox", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("add_styled_shape", {
  description: "Add a fully styled native shape with optional multi-paragraph text to the open presentation. Supports geometry, fill, outline, transparency, rotation, padding, alignment, bullets, font family, size, weight, italics, spacing, and semantic metadata. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0).optional().describe("Zero-based slide index; omit for the current slide"),
    shapeType: z.string().min(1).max(80).regex(/^[A-Za-z0-9]+$/).default("rect").describe("ONLYOFFICE preset shape type such as rect, roundRect, ellipse, chevron, or line"),
    xMm: z.number().min(0).max(500),
    yMm: z.number().min(0).max(500),
    widthMm: z.number().positive().max(500),
    heightMm: z.number().positive().max(500),
    fillColorHex: hexColor.optional().describe("Omit for no fill"),
    fillTransparency: z.number().min(0).max(1).default(0).describe("0 is opaque and 1 is fully transparent"),
    strokeColorHex: hexColor.optional().describe("Omit for no outline"),
    strokeWidthPt: z.number().min(0).max(20).default(0),
    rotationDeg: z.number().min(-360).max(360).default(0),
    verticalAlign: z.enum(["top", "center", "bottom"]).default("top"),
    paddingLeftMm: z.number().min(0).max(50).default(0),
    paddingTopMm: z.number().min(0).max(50).default(0),
    paddingRightMm: z.number().min(0).max(50).default(0),
    paddingBottomMm: z.number().min(0).max(50).default(0),
    paragraphs: z.array(textParagraph).max(20).default([]),
    name: z.string().min(1).max(200).default("OpenCode styled shape"),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("add_styled_shape", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("add_native_table", {
  description: "Add a fully editable native ONLYOFFICE table to a slide. Supports exact data, geometry, column widths, typography, fills, borders, alignment, header rows, and highlighted rows. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    xMm: z.number().min(0).max(500),
    yMm: z.number().min(0).max(500),
    widthMm: z.number().positive().max(500),
    heightMm: z.number().positive().max(500),
    data: tableData.describe("Rectangular matrix of cell text, including header rows"),
    columnWidthsMm: z.array(z.number().positive().max(500)).min(1).max(12).optional(),
    ...nativeTableStyle,
    name: z.string().min(1).max(200).default("OpenCode native table"),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("add_native_table", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("update_native_table", {
  description: "Replace the contents and styling of an inspected native ONLYOFFICE table while preserving the table object. The row and column count must remain unchanged. Exact geometry is required as a safety fingerprint. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    drawingIndex: z.number().int().min(0),
    expectedX: z.number().finite(),
    expectedY: z.number().finite(),
    expectedWidth: z.number().finite().positive(),
    expectedHeight: z.number().finite().positive(),
    xMm: z.number().min(0).max(500).optional(),
    yMm: z.number().min(0).max(500).optional(),
    widthMm: z.number().positive().max(500).optional(),
    heightMm: z.number().positive().max(500).optional(),
    data: tableData.describe("Rectangular matrix matching the table's existing dimensions"),
    columnWidthsMm: z.array(z.number().positive().max(500)).min(1).max(12).optional(),
    ...nativeTableStyle,
    name: z.string().min(1).max(200).optional(),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("update_native_table", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("update_drawing", {
  description: "Update an inspected drawing's geometry, fill, outline, rotation, name, and optional complete text content while preserving the object. Exact current geometry is required as a safety fingerprint. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    drawingIndex: z.number().int().min(0),
    expectedX: z.number().finite(),
    expectedY: z.number().finite(),
    expectedWidth: z.number().finite().positive(),
    expectedHeight: z.number().finite().positive(),
    xMm: z.number().min(0).max(500).optional(),
    yMm: z.number().min(0).max(500).optional(),
    widthMm: z.number().positive().max(500).optional(),
    heightMm: z.number().positive().max(500).optional(),
    fillColorHex: hexColor.nullable().optional().describe("Use null for no fill"),
    fillTransparency: z.number().min(0).max(1).optional(),
    strokeColorHex: hexColor.nullable().optional().describe("Use null for no outline"),
    strokeWidthPt: z.number().min(0).max(20).optional(),
    rotationDeg: z.number().min(-360).max(360).optional(),
    verticalAlign: z.enum(["top", "center", "bottom"]).optional(),
    paddingLeftMm: z.number().min(0).max(50).optional(),
    paddingTopMm: z.number().min(0).max(50).optional(),
    paddingRightMm: z.number().min(0).max(50).optional(),
    paddingBottomMm: z.number().min(0).max(50).optional(),
    paragraphs: z.array(textParagraph).max(20).optional().describe("When supplied, replaces all text in the drawing"),
    name: z.string().min(1).max(200).optional(),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("update_drawing", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("set_slide_background", {
  description: "Set a slide background to a solid RGB color with optional transparency, or clear it to inherit the layout background. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    colorHex: hexColor.nullable().describe("Six-digit RGB color, or null to clear the slide background"),
    transparency: z.number().min(0).max(1).default(0),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("set_slide_background", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("add_slide_notes", {
  description: "Append speaker notes text to a slide. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    text: z.string().min(1).max(20000),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("add_slide_notes", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("replace_shape_text", {
  description: "Replace the text of one existing shape while preserving the native formatting of its first editable text run. The mutation is cancelled when formatting cannot be preserved. Uses zero-based slide and drawing indexes and requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    drawingIndex: z.number().int().min(0),
    text: z.string().min(1).max(5000),
    confirm: z.literal(true).describe("Must be true to authorize this visible mutation"),
  },
}, async params => {
  try { return result(await sendCommand("replace_shape_text", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("duplicate_slide", {
  description: "Duplicate one existing slide in the open ONLYOFFICE presentation and insert the copy at a zero-based position. Requires confirm=true.",
  inputSchema: {
    sourceSlideIndex: z.number().int().min(0).describe("Zero-based index of the slide to duplicate"),
    insertAtIndex: z.number().int().min(0).describe("Zero-based position where the duplicate will be inserted; may equal the current slide count"),
    confirm: z.literal(true).describe("Must be true to authorize creating the duplicate slide"),
  },
}, async params => {
  try { return result(await sendCommand("duplicate_slide", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("delete_slide", {
  description: "Delete one slide from the open ONLYOFFICE presentation by zero-based index. Requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    confirm: z.literal(true).describe("Must be true to authorize deletion of the slide"),
  },
}, async params => {
  try { return result(await sendCommand("delete_slide", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("delete_drawing", {
  description: "Delete one drawing from the open ONLYOFFICE presentation only when its exact inspected geometry still matches. Uses zero-based indexes and requires confirm=true.",
  inputSchema: {
    slideIndex: z.number().int().min(0),
    drawingIndex: z.number().int().min(0),
    expectedX: z.number().finite(),
    expectedY: z.number().finite(),
    expectedWidth: z.number().finite().positive(),
    expectedHeight: z.number().finite().positive(),
    confirm: z.literal(true).describe("Must be true to authorize deletion of this exact drawing"),
  },
}, async params => {
  try { return result(await sendCommand("delete_drawing", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("undo", {
  description: "Safely roll back the most recent object added by this bridge to the presentation currently open in ONLYOFFICE Desktop. Requires confirm=true.",
  inputSchema: { confirm: z.literal(true).describe("Must be true to authorize rollback of the latest bridge edit") },
}, async params => {
  try { return result(await sendCommand("undo", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("save_presentation", {
  description: "Ask ONLYOFFICE Desktop to persist all current changes in the open presentation by calling the official Api.Save method. Requires confirm=true.",
  inputSchema: {
    confirm: z.literal(true).describe("Must be true to authorize saving the open presentation"),
  },
}, async params => {
  try { return result(await sendCommand("save_presentation", params)); }
  catch (error) { return failure(error); }
});

mcp.registerTool("disable_all_text_autofit", {
  description: "Disable AutoFit for every shape in the open ONLYOFFICE presentation, including slide, layout, and master shapes. Existing font sizes and text are preserved. Requires confirm=true.",
  inputSchema: {
    confirm: z.literal(true).describe("Must be true to authorize disabling AutoFit throughout the open presentation"),
  },
}, async params => {
  try { return result(await sendCommand("disable_all_text_autofit", params)); }
  catch (error) { return failure(error); }
});

async function main() {
  await initializeOwnership();
  const transport = new StdioServerTransport();
  await mcp.connect(transport);
}

main().catch(error => {
  console.error(error);
  process.exit(1);
});

function shutdown() {
  closePending("Bridge shutting down");
  if (plugin) plugin.close(1001, "server shutdown");
  if (ownsHttpServer) {
    wss.close();
    httpServer.close(() => process.exit(0));
  } else {
    process.exit(0);
  }
  setTimeout(() => process.exit(0), 500).unref();
}

process.on("SIGINT", shutdown);
process.on("SIGTERM", shutdown);
