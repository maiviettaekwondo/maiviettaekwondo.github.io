var __create = Object.create;
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __getProtoOf = Object.getPrototypeOf;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(
  // If the importer is in node compatibility mode or this is not an ESM
  // file that has been converted to a CommonJS file using a Babel-
  // compatible transform (i.e. "__esModule" has not been set), then set
  // "default" to the CommonJS "module.exports" for node compatibility.
  isNodeMode || !mod || !mod.__esModule ? __defProp(target, "default", { value: mod, enumerable: true }) : target,
  mod
));

// server.ts
var import_express = __toESM(require("express"), 1);
var import_path = __toESM(require("path"), 1);
var import_vite = require("vite");
async function startServer() {
  const app = (0, import_express.default)();
  const PORT = 3e3;
  app.use(import_express.default.json({ limit: "10mb" }));
  app.use(import_express.default.urlencoded({ extended: true, limit: "10mb" }));
  app.get("/api/health", (_req, res) => {
    res.json({ status: "ok", time: (/* @__PURE__ */ new Date()).toISOString() });
  });
  app.get("/api/sheets", async (req, res) => {
    try {
      const targetUrl = req.query.url || "";
      const sheetName = req.query.sheet || "";
      if (!targetUrl || targetUrl.trim().length < 10) {
        return res.status(400).json({
          status: "error",
          message: "C\u1EA7n cung c\u1EA5p URL Google Apps Script Web App h\u1EE3p l\u1EC7 (?url=...)"
        });
      }
      let fetchUrl = targetUrl.trim();
      if (sheetName) {
        fetchUrl += (fetchUrl.includes("?") ? "&" : "?") + `sheet=${encodeURIComponent(sheetName)}`;
      }
      const response = await fetch(fetchUrl, {
        method: "GET",
        headers: { "Accept": "application/json, text/plain, */*" }
      });
      if (!response.ok) {
        return res.status(response.status).json({
          status: "error",
          message: `L\u1ED7i k\u1EBFt n\u1ED1i t\u1EEB Google Sheet Web App: HTTP ${response.status}`
        });
      }
      const text = await response.text();
      let jsonData;
      try {
        jsonData = JSON.parse(text);
      } catch {
        jsonData = { status: "success", rawText: text };
      }
      return res.json({
        status: "success",
        sheet: sheetName,
        data: jsonData
      });
    } catch (error) {
      console.error("Error in GET /api/sheets:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi k\u1EBFt n\u1ED1i Google Sheet API"
      });
    }
  });
  app.post("/api/sheets/write", async (req, res) => {
    try {
      const { url, ...otherBody } = req.body;
      if (!url || typeof url !== "string" || url.trim().length < 10) {
        return res.status(400).json({
          status: "error",
          message: "C\u1EA7n cung c\u1EA5p API URL Google Sheet h\u1EE3p l\u1EC7"
        });
      }
      const payload = {
        sheetName: req.body.sheetName || "DANGNHAP",
        action: req.body.action || "write",
        rowData: req.body.rowData || [],
        rowIndex: req.body.rowIndex !== void 0 ? req.body.rowIndex : -1,
        rowId: req.body.rowId || "",
        items: req.body.items || [],
        timestamp: (/* @__PURE__ */ new Date()).toISOString(),
        ...otherBody
      };
      const response = await fetch(url.trim(), {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify(payload)
      });
      let responseData = {};
      try {
        const resText = await response.text();
        try {
          responseData = JSON.parse(resText);
        } catch {
          responseData = { raw: resText };
        }
      } catch {
        responseData = { status: "sent" };
      }
      return res.json({
        status: "success",
        message: "\u0110\xE3 g\u1EEDi d\u1EEF li\u1EC7u c\u1EADp nh\u1EADt th\xE0nh c\xF4ng l\xEAn Google Sheet",
        result: responseData
      });
    } catch (error) {
      console.error("Error in POST /api/sheets/write:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi ghi d\u1EEF li\u1EC7u l\xEAn Google Sheet"
      });
    }
  });
  const normalizeFirebaseRtdbEndpoint = (rawUrl, node, auth) => {
    if (!rawUrl || typeof rawUrl !== "string") return null;
    let clean = rawUrl.trim();
    const consoleMatch = clean.match(/console\.firebase\.google\.com\/project\/[^/]+\/database\/([^/]+)\/data(?:\/(.+))?/i);
    if (consoleMatch) {
      const dbName = consoleMatch[1];
      const rawPath = (consoleMatch[2] || "").replace(/~2F/gi, "/").replace(/^\/+|\/+$/g, "");
      clean = `https://${dbName}.firebaseio.com${rawPath ? "/" + rawPath : ""}`;
    }
    clean = clean.replace(/\.json(\?.*)?$/i, "").replace(/\/+$/, "");
    let parsed;
    try {
      parsed = new URL(clean);
    } catch {
      return null;
    }
    const host = parsed.hostname.toLowerCase();
    if (!host.endsWith(".firebaseio.com") && !host.endsWith(".firebasedatabase.app")) {
      return null;
    }
    const cleanNode = (node || "").trim().replace(/^\/+|\/+$/g, "");
    const basePath = parsed.pathname.replace(/\/+$/, "");
    const fullPath = cleanNode ? `${basePath}/${cleanNode}` : basePath;
    const jsonUrl = `${parsed.origin}${fullPath}.json`;
    if (auth && auth.trim()) {
      return `${jsonUrl}?auth=${encodeURIComponent(auth.trim())}`;
    }
    return jsonUrl;
  };
  app.get("/api/firebase/rtdb", async (req, res) => {
    try {
      const rawUrl = req.query.url || "";
      const node = req.query.node || "";
      const auth = req.query.auth || "";
      const targetUrl = normalizeFirebaseRtdbEndpoint(rawUrl, node, auth);
      if (!targetUrl) {
        return res.status(400).json({
          status: "error",
          message: "URL Firebase Realtime Database kh\xF4ng h\u1EE3p l\u1EC7 (c\u1EA7n d\u1EA1ng https://*.firebaseio.com/...)"
        });
      }
      const response = await fetch(targetUrl, {
        method: "GET",
        headers: { "Accept": "application/json" }
      });
      const text = await response.text();
      let parsedData = null;
      try {
        parsedData = JSON.parse(text);
      } catch {
        parsedData = text;
      }
      if (!response.ok) {
        const errMsg = parsedData?.error || `HTTP ${response.status}`;
        return res.status(response.status).json({
          status: "error",
          httpStatus: response.status,
          permissionDenied: response.status === 401 || response.status === 403 || String(errMsg).toLowerCase().includes("permission denied"),
          message: errMsg,
          data: parsedData
        });
      }
      return res.json({
        status: "success",
        httpStatus: response.status,
        data: parsedData
      });
    } catch (error) {
      console.error("Error in GET /api/firebase/rtdb:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi \u0111\u1ECDc Firebase Realtime Database"
      });
    }
  });
  app.post("/api/firebase/rtdb", async (req, res) => {
    try {
      const { url, node, auth, method = "PUT", data } = req.body || {};
      const targetUrl = normalizeFirebaseRtdbEndpoint(url, node, auth);
      if (!targetUrl) {
        return res.status(400).json({
          status: "error",
          message: "URL Firebase Realtime Database kh\xF4ng h\u1EE3p l\u1EC7"
        });
      }
      const allowedMethods = ["PUT", "PATCH", "POST", "DELETE"];
      const upperMethod = String(method || "PUT").toUpperCase();
      if (!allowedMethods.includes(upperMethod)) {
        return res.status(400).json({
          status: "error",
          message: `Ph\u01B0\u01A1ng th\u1EE9c kh\xF4ng h\u1EE3p l\u1EC7: ${upperMethod}`
        });
      }
      const fetchOptions = {
        method: upperMethod,
        headers: { "Content-Type": "application/json" }
      };
      if (upperMethod !== "DELETE") {
        fetchOptions.body = JSON.stringify(data ?? null);
      }
      const response = await fetch(targetUrl, fetchOptions);
      const text = await response.text();
      let parsedData = null;
      try {
        parsedData = JSON.parse(text);
      } catch {
        parsedData = text;
      }
      if (!response.ok) {
        const errMsg = parsedData?.error || `HTTP ${response.status}`;
        return res.status(response.status).json({
          status: "error",
          httpStatus: response.status,
          permissionDenied: response.status === 401 || response.status === 403 || String(errMsg).toLowerCase().includes("permission denied"),
          message: errMsg,
          data: parsedData
        });
      }
      return res.json({
        status: "success",
        httpStatus: response.status,
        data: parsedData
      });
    } catch (error) {
      console.error("Error in POST /api/firebase/rtdb:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi ghi Firebase Realtime Database"
      });
    }
  });
  if (process.env.NODE_ENV !== "production") {
    const vite = await (0, import_vite.createServer)({
      server: { middlewareMode: true },
      appType: "spa"
    });
    app.use(vite.middlewares);
  } else {
    const distPath = import_path.default.join(process.cwd(), "dist");
    app.use(import_express.default.static(distPath));
    app.get("*", (_req, res) => {
      res.sendFile(import_path.default.join(distPath, "index.html"));
    });
  }
  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server is running on http://0.0.0.0:${PORT}`);
  });
}
startServer();
//# sourceMappingURL=server.cjs.map
