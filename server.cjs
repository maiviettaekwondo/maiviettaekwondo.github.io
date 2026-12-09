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
var import_crypto = __toESM(require("crypto"), 1);
var import_path = __toESM(require("path"), 1);
var import_vite = require("vite");

// src/lib/sheetParsers.ts
var DEFAULT_GOOGLE_SHEET_API_URL = "https://script.google.com/macros/s/AKfycbx-Z8zm02z4XkB8YY9mDhKZLjCwaKKokKU2Dt2qJCgSgUuFeWJkpaUXzQ0CFuTbTuT9Mg/exec";
function getCellByIndexCol(row, indexCol, fallback = "") {
  if (!row) return fallback;
  if (Array.isArray(row)) {
    return row[indexCol] !== void 0 && row[indexCol] !== null ? String(row[indexCol]).trim() : fallback;
  }
  if (typeof row === "object") {
    if (row[indexCol] !== void 0 && row[indexCol] !== null) {
      return String(row[indexCol]).trim();
    }
    const colLetter = String.fromCharCode(65 + indexCol);
    if (row[`col${colLetter}`] !== void 0 && row[`col${colLetter}`] !== null) {
      return String(row[`col${colLetter}`]).trim();
    }
    if (row[`col${colLetter.toLowerCase()}`] !== void 0 && row[`col${colLetter.toLowerCase()}`] !== null) {
      return String(row[`col${colLetter.toLowerCase()}`]).trim();
    }
    if (indexCol === 0 && (row.user || row.maVs)) return String(row.user || row.maVs).trim();
    if (indexCol === 1 && (row.thoiGian || row.thoi_gian)) return String(row.thoiGian || row.thoi_gian).trim();
    if (indexCol === 2 && (row.fullname || row.hoTen || row.fullName)) return String(row.fullname || row.hoTen || row.fullName).trim();
    if (indexCol === 3 && (row.coSo || row.voDuong || row.unit)) return String(row.coSo || row.voDuong || row.unit).trim();
    if (indexCol === 4 && row.nhanXet) return String(row.nhanXet).trim();
  }
  return fallback;
}
function parseCSVToRows(csvText) {
  const lines = csvText.split(/\r?\n/);
  const rows = [];
  for (const line of lines) {
    if (!line.trim()) continue;
    const cells = [];
    let insideQuotes = false;
    let currentCell = "";
    for (let i = 0; i < line.length; i++) {
      const char = line[i];
      if (char === '"') {
        insideQuotes = !insideQuotes;
      } else if (char === "," && !insideQuotes) {
        cells.push(currentCell.trim());
        currentCell = "";
      } else {
        currentCell += char;
      }
    }
    cells.push(currentCell.trim());
    rows.push(cells);
  }
  return rows;
}
function parseUserRole(roleStr) {
  if (!roleStr) return "user";
  const r = roleStr.toLowerCase().trim();
  if (r.includes("v\xF5 sinh") || r.includes("h\u1ECDc vi\xEAn") || r.includes("\u0111ai ")) return "user";
  if (r === "admin" || r === "admin t\u1ED5ng" || r.includes("admin t\u1ED5ng") || r === "admin1" || r === "admin 1" || r.includes("admin c\u1EA5p 1") || r === "c\u1EA5p 1") {
    return "admin";
  }
  if (r.includes("hlv") || r.includes("hu\u1EA5n luy\u1EC7n vi\xEAn") || r.includes("admin2") || r.includes("admin 2") || r.includes("admin c\u1EA5p 2") || r === "c\u1EA5p 2" || r.includes("c\u01A1 s\u1EDF")) {
    return "admin2";
  }
  if (r === "admin3" || r === "admin 3" || r.includes("admin3") || r.includes("admin 3") || r.includes("admin c\u1EA5p 3") || r.includes("qu\u1EA3n l\xFD")) {
    return "admin3";
  }
  return "user";
}
function cleanFormattedDate(val) {
  if (val === void 0 || val === null) return "";
  const str = String(val).trim();
  if (!str || str === "\u2014" || str === "(R\u1ED7ng)" || str === "null" || str === "undefined") {
    return str === "\u2014" ? "\u2014" : "";
  }
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(str)) {
    return str;
  }
  if (/^\d{4}$/.test(str)) {
    return str;
  }
  const cleanedStr = str.replace(/\s*\([^)]*\)/g, "").trim();
  const d = new Date(cleanedStr);
  if (!isNaN(d.getTime())) {
    const year = d.getFullYear();
    if (year >= 1900 && year <= 2100) {
      const day = String(d.getDate()).padStart(2, "0");
      const month = String(d.getMonth() + 1).padStart(2, "0");
      return `${day}/${month}/${year}`;
    }
  }
  return str;
}
function parseRawDataToUsers(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) {
      rows = rawData.data;
    } else if (Array.isArray(rawData.users)) {
      rows = rawData.users;
    } else if (Array.isArray(rawData.rows)) {
      rows = rawData.rows;
    } else if (rawData.documents && Array.isArray(rawData.documents)) {
      return rawData.documents.map((doc) => {
        const fields = doc.fields || {};
        const user = fields.user?.stringValue || fields.User?.stringValue || "";
        const password = fields.password?.stringValue || fields.Password?.stringValue || "";
        const fullname = fields.fullname?.stringValue || fields.Fullname?.stringValue || "";
        const dateBirth = fields.dateBirth?.stringValue || fields.Date?.stringValue || "";
        const roleStr = fields.role?.stringValue || fields.Role?.stringValue || "user";
        const unit = fields.unit?.stringValue || fields["C\u01A0 S\u1EDE"]?.stringValue || fields.coSo?.stringValue || "";
        return {
          user,
          password,
          fullname: fullname || user,
          dateBirth,
          role: parseUserRole(roleStr),
          unit
        };
      }).filter((u) => u.user && u.password);
    }
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToUsers(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const users = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let password = "";
    let fullname = "";
    let dateBirth = "";
    let roleStr = "";
    let unit = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 hv" || col0 === "m\xE3 h\u1ECDc vi\xEAn") {
        continue;
      }
      user = String(r[0] || "").trim();
      password = String(r[1] || "").trim();
      fullname = String(r[2] || "").trim();
      dateBirth = String(r[3] || "").trim();
      roleStr = String(r[4] || "").trim();
      unit = String(r[5] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r.username || r.colA || r[0] || "").trim();
      password = String(r.password || r.Password || r.pass || r.colB || r[1] || "").trim();
      fullname = String(r.fullname || r.Fullname || r.name || r.colC || r[2] || "").trim();
      dateBirth = String(r.dateBirth || r.date || r.Date || r.colD || r[3] || "").trim();
      roleStr = String(r.role || r.Role || r.colE || r[4] || "").trim();
      unit = String(r.unit || r["C\u01A0 S\u1EDE"] || r.coSo || r.CoSo || r.colF || r[5] || "").trim();
      if (user.toLowerCase() === "user" || user.toLowerCase() === "t\xEAn \u0111\u0103ng nh\u1EADp") {
        continue;
      }
    }
    if (user && password) {
      const role = parseUserRole(roleStr);
      users.push({
        user,
        password,
        fullname: fullname || user,
        dateBirth,
        role,
        rawRole: roleStr || void 0,
        unit: unit || (role === "admin" ? "To\xE0n h\u1EC7 th\u1ED1ng" : "")
      });
    }
  }
  return users;
}
function parseRawDataToLichHoc(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.lichHoc)) rows = rawData.lichHoc;
    else if (Array.isArray(rawData.lich_hoc)) rows = rawData.lich_hoc;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (rawData.documents && Array.isArray(rawData.documents)) {
      return rawData.documents.map((doc, idx) => {
        const fields = doc.fields || {};
        const user = fields.user?.stringValue || fields.User?.stringValue || fields.colA?.stringValue || "";
        const thoiGian = fields.thoiGian?.stringValue || fields.ThoiGian?.stringValue || fields.colB?.stringValue || "";
        const nhanXet = fields.nhanXet?.stringValue || fields.NhanXet?.stringValue || fields.colC?.stringValue || "";
        const coSo = fields.coSo?.stringValue || fields.CoSo?.stringValue || fields.colD?.stringValue || "";
        return {
          id: doc.name || `lh-${idx}`,
          user: user || `hocvien${idx + 1}`,
          thoiGian: thoiGian || "Th\u1EE9 2 - Th\u1EE9 4 - Th\u1EE9 6 (18:00 - 19:30)",
          nhanXet: nhanXet || "",
          coSo: coSo || "C\u01A1 s\u1EDF 1 - Qu\u1EADn 1"
        };
      }).filter((item) => item.thoiGian || item.user);
    }
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToLichHoc(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const items = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let thoiGian = "";
    let fullname = "";
    let nhanXet = "";
    let coSo = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 h\u1ECDc vi\xEAn" || col0 === "stt" || col0 === "m\xE3 v\xF5 sinh" || col1 === "th\u1EDDi gian" || col1 === "th\u1EDDi gian h\u1ECDc" || col1 === "lichhoc" || col1 === "l\u1ECBch h\u1ECDc") {
        continue;
      }
      user = String(r[0] || "").trim();
      thoiGian = String(r[1] || "").trim();
      fullname = String(r[2] || "").trim();
      coSo = String(r[3] || "").trim();
      nhanXet = String(r[4] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r.username || r["M\xE3 h\u1ECDc vi\xEAn"] || r["T\xEAn \u0111\u0103ng nh\u1EADp"] || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      thoiGian = String(r.thoiGian || r.ThoiGian || r.thoi_gian || r["Th\u1EDDi gian"] || r["Th\u1EDDi gian h\u1ECDc"] || r["L\u1ECBch h\u1ECDc"] || r.colB || r[1] || "").trim();
      fullname = String(r.fullname || r.Fullname || r.name || r.hoTen || r["Fullname"] || r["H\u1ECD t\xEAn"] || r.colC || r[2] || "").trim();
      coSo = String(r.coSo || r.CoSo || r.co_so || r["C\u01A0 S\u1EDE"] || r["C\u01A1 s\u1EDF"] || r["V\xF5 \u0111\u01B0\u1EDDng"] || r["\u0110\u01A1n v\u1ECB"] || r.colD || r[3] || "").trim();
      nhanXet = String(r.nhanXet || r.NhanXet || r.nhan_xet || r["Nh\u1EADn x\xE9t"] || r["Ghi ch\xFA"] || r.colE || r[4] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || userLower === "m\xE3 h\u1ECDc vi\xEAn") {
        continue;
      }
    }
    if (user || thoiGian || coSo) {
      items.push({
        id: `lh-${idx}-${(user || "u").toLowerCase()}`,
        user: user || `hocvien${idx + 1}`,
        thoiGian: thoiGian || "",
        fullname: fullname || user || "",
        nhanXet: nhanXet || "",
        coSo: coSo || ""
      });
    }
  }
  return items;
}
function isDateLikeString(val) {
  const s = (val || "").trim();
  if (!s) return false;
  return /^\d{1,2}\/\d{1,2}\/\d{2,4}(?:\s.*)?$/.test(s) || /^\d{4}-\d{1,2}-\d{1,2}(?:\s.*)?$/.test(s);
}
function extractBeltFromDangNhapRole(rawRole) {
  const s = (rawRole || "").trim();
  if (!s) return "";
  const lower = s.toLowerCase();
  if (lower.includes("\u0111ai")) {
    const stripped = s.replace(/^(?:võ\s*sinh|học\s*viên)\s+/i, "").trim();
    return stripped || s;
  }
  return "";
}
var CAPDAI_COL_BELTS = [
  { idx: 11, label: "\u0110ai \u0111\u1ECF c\u1EA5p 1" },
  { idx: 10, label: "\u0110ai \u0111\u1ECF c\u1EA5p 2" },
  { idx: 9, label: "\u0110ai n\xE2u c\u1EA5p 3" },
  { idx: 8, label: "\u0110ai xanh lam c\u1EA5p 4" },
  { idx: 7, label: "\u0110ai xanh lam c\u1EA5p 5" },
  { idx: 6, label: "\u0110ai xanh l\xE1 c\u1EA5p 6" },
  { idx: 5, label: "\u0110ai v\xE0ng c\u1EA5p 7" },
  { idx: 4, label: "\u0110ai tr\u1EAFng c\u1EA5p 8" }
];
function inferBeltFromCapDaiCols(rawCols) {
  if (!Array.isArray(rawCols)) return "";
  const colE = String(rawCols[4] || "").trim();
  if (colE && !isDateLikeString(colE) && colE.toLowerCase().includes("\u0111ai")) {
    return colE;
  }
  for (const entry of CAPDAI_COL_BELTS) {
    const cellVal = String(rawCols[entry.idx] || "").trim();
    if (cellVal) {
      return entry.label;
    }
  }
  return "";
}
function parseRawDataToCapDai(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.capDai)) rows = rawData.capDai;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (rawData.documents && Array.isArray(rawData.documents)) {
      return rawData.documents.map((doc, idx) => {
        const fields = doc.fields || {};
        const user = fields.user?.stringValue || fields.User?.stringValue || fields.colA?.stringValue || "";
        const fullname = fields.fullname?.stringValue || fields.Fullname?.stringValue || fields.hoTen?.stringValue || fields.colB?.stringValue || "";
        const dateBirth = fields.dateBirth?.stringValue || fields.Date?.stringValue || fields.ngaySinh?.stringValue || fields.colC?.stringValue || "";
        const linkGCN = fields.linkGCN?.stringValue || fields.LinkGCN?.stringValue || fields.colD?.stringValue || "";
        const capDaiHienTai = fields.capDaiHienTai?.stringValue || fields.CapDai?.stringValue || fields.capDai?.stringValue || fields.colE?.stringValue || "";
        const voDuong = fields.voDuong?.stringValue || fields.VoDuong?.stringValue || fields.coSo?.stringValue || fields.colO?.stringValue || "";
        return {
          id: doc.name || `cd-${idx}`,
          user: user || `hocvien${idx + 1}`,
          fullname: fullname || user || "V\xF5 sinh",
          dateBirth: dateBirth || "",
          linkGCN: linkGCN && linkGCN.startsWith("http") ? linkGCN : "https://images.unsplash.com/photo-1589829545856-d10d557cf95f?auto=format&fit=crop&w=800&q=80",
          capDaiHienTai: isDateLikeString(capDaiHienTai) ? "" : capDaiHienTai,
          voDuong: voDuong || ""
        };
      }).filter((item) => item.fullname || item.user);
    }
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToCapDai(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const items = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let fullname = "";
    let dateBirth = "";
    let linkGCN = "";
    let capDaiHienTai = "";
    let voDuong = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 h\u1ECDc vi\xEAn" || col0 === "stt" || col0 === "m\xE3 v\xF5 sinh" || col1 === "fullname" || col1 === "h\u1ECD v\xE0 t\xEAn" || col1 === "h\u1ECD t\xEAn") {
        continue;
      }
      user = String(r[0] || "").trim();
      fullname = String(r[1] || "").trim();
      dateBirth = String(r[2] || "").trim();
      linkGCN = String(r[3] || "").trim();
      const rawColE = String(r[4] || "").trim();
      if (rawColE && !isDateLikeString(rawColE)) {
        capDaiHienTai = rawColE;
      } else {
        capDaiHienTai = inferBeltFromCapDaiCols(r.map((x) => String(x || "")));
      }
      voDuong = String(r[14] || r[13] || r[15] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r.username || r["M\xE3 h\u1ECDc vi\xEAn"] || r["T\xEAn \u0111\u0103ng nh\u1EADp"] || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      fullname = String(r.fullname || r.Fullname || r.name || r.hoTen || r["H\u1ECD v\xE0 t\xEAn"] || r["H\u1ECD t\xEAn"] || r["H\u1ECC V\xC0 T\xCAN"] || r["H\u1ECC T\xCAN"] || r.colB || r[1] || "").trim();
      dateBirth = String(r.dateBirth || r.Date || r.ngaySinh || r["Ng\xE0y sinh"] || r["N\u0103m sinh"] || r["NG\xC0Y SINH"] || r["N\u0102M SINH"] || r["Ng\xE0y c\u1EA5p"] || r.colC || r[2] || "").trim();
      linkGCN = String(r.linkGCN || r.LinkGCN || r.gcn || r["Link GCN"] || r["Gi\u1EA5y ch\u1EE9ng nh\u1EADn"] || r.colD || r[3] || "").trim();
      const rawObjCap = String(r.capDaiHienTai || r.CapDai || r.capDai || r.cap_dai || r["C\u1EA5p \u0111ai"] || r["C\u1EA4P \u0110AI"] || r.colE || r[4] || "").trim();
      capDaiHienTai = isDateLikeString(rawObjCap) ? "" : rawObjCap;
      voDuong = String(r.voDuong || r.VoDuong || r.coSo || r.CoSo || r.unit || r.Unit || r["C\u01A0 S\u1EDE / V\xD5 \u0110\u01AF\u1EDCNG"] || r["C\u01A1 s\u1EDF / V\xF5 \u0111\u01B0\u1EDDng"] || r["C\u01A0 S\u1EDE"] || r["C\u01A1 s\u1EDF"] || r["V\xD5 \u0110\u01AF\u1EDCNG"] || r["V\xF5 \u0111\u01B0\u1EDDng"] || r["\u0110\u01A1n v\u1ECB"] || r.colO || r[14] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || userLower === "m\xE3 h\u1ECDc vi\xEAn") {
        continue;
      }
    }
    if (user || fullname || linkGCN || capDaiHienTai || voDuong) {
      items.push({
        id: `cd-${idx}-${(user || "u").toLowerCase()}`,
        user: user || `hocvien${idx + 1}`,
        fullname: fullname || user || "V\xF5 sinh",
        dateBirth: dateBirth || "",
        linkGCN: linkGCN && linkGCN.startsWith("http") ? linkGCN : "https://images.unsplash.com/photo-1589829545856-d10d557cf95f?auto=format&fit=crop&w=800&q=80",
        capDaiHienTai,
        voDuong: voDuong || "",
        _rawCols: Array.isArray(r) ? r.map((x) => String(x || "")) : void 0
      });
    }
  }
  return items;
}
function parseRawDataToDonDangKy(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.donDangKy)) rows = rawData.donDangKy;
    else if (Array.isArray(rawData.don_dang_ky)) rows = rawData.don_dang_ky;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (rawData.documents && Array.isArray(rawData.documents)) {
      return rawData.documents.map((doc, idx) => {
        const fields = doc.fields || {};
        const user = fields.user?.stringValue || fields.User?.stringValue || fields.colA?.stringValue || "";
        const linkDon = fields.linkDon?.stringValue || fields.LinkDon?.stringValue || fields.colB?.stringValue || "";
        const tieuDe = fields.tieuDe?.stringValue || fields.TieuDe?.stringValue || fields.colC?.stringValue || "";
        const voDuong = fields.voDuong?.stringValue || fields.VoDuong?.stringValue || fields.coSo?.stringValue || fields.colD?.stringValue || "";
        const ngayTao = fields.ngayTao?.stringValue || fields.NgayTao?.stringValue || fields.colE?.stringValue || "";
        return {
          id: doc.name || `ddk-${idx}`,
          user: user || `hocvien${idx + 1}`,
          linkDon: linkDon && linkDon.startsWith("http") ? linkDon : "https://docs.google.com/forms/",
          tieuDe: tieuDe || "Phi\u1EBFu \u0110\u0103ng K\xFD H\u1ECDc Vi\xEAn",
          voDuong: voDuong || "",
          ngayTao: ngayTao || ""
        };
      }).filter((item) => item.linkDon || item.user);
    }
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToDonDangKy(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const items = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let linkDon = "";
    let tieuDe = "";
    let voDuong = "";
    let ngayTao = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 h\u1ECDc vi\xEAn" || col0 === "stt" || col0 === "m\xE3 v\xF5 sinh" || col1 === "link" || col1 === "link \u0111\u01A1n" || col1 === "link form" || col1 === "linkdon") {
        continue;
      }
      user = String(r[0] || "").trim();
      linkDon = String(r[1] || "").trim();
      tieuDe = String(r[2] || "").trim();
      voDuong = String(r[3] || "").trim();
      ngayTao = String(r[4] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r.username || r["M\xE3 h\u1ECDc vi\xEAn"] || r["T\xEAn \u0111\u0103ng nh\u1EADp"] || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      linkDon = String(r.linkDon || r.LinkDon || r.link || r.Link || r.linkForm || r["Link \u0111\u01A1n"] || r["Link \u0110\u01A1n"] || r["Link Form"] || r["Gi\u1EA5y t\u1EDD"] || r.colB || r[1] || "").trim();
      tieuDe = String(r.tieuDe || r.TieuDe || r.title || r.Title || r["Ti\xEAu \u0111\u1EC1"] || r["T\xEAn \u0111\u01A1n"] || r.colC || r[2] || "").trim();
      voDuong = String(r.voDuong || r.VoDuong || r.coSo || r.CoSo || r["V\xF5 \u0111\u01B0\u1EDDng"] || r["V\u1ED0 \u0110\u01AF\u1EDCNG"] || r["V\xF5 \u0111\u01B0\u1EDDng ph\u1EE5 tr\xE1ch"] || r["C\u01A1 s\u1EDF"] || r["\u0110\u01A1n v\u1ECB"] || r.colD || r[3] || "").trim();
      ngayTao = String(r.ngayTao || r.NgayTao || r.date || r.Date || r["Ng\xE0y t\u1EA1o"] || r["Ng\xE0y \u0111\u0103ng k\xFD"] || r.colE || r[4] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || userLower === "m\xE3 h\u1ECDc vi\xEAn") {
        continue;
      }
    }
    if (user || linkDon || tieuDe || voDuong) {
      items.push({
        id: `ddk-${idx}-${(user || "u").toLowerCase()}`,
        user: user || `hocvien${idx + 1}`,
        linkDon: linkDon && linkDon.startsWith("http") ? linkDon : linkDon || "https://docs.google.com/forms/",
        tieuDe: tieuDe || "Phi\u1EBFu \u0110\u0103ng K\xFD H\u1ECDc Vi\xEAn",
        voDuong: voDuong || "",
        ngayTao: ngayTao || ""
      });
    }
  }
  return items;
}
function parseRawDataToDonXinPhep(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.donXinPhep)) rows = rawData.donXinPhep;
    else if (Array.isArray(rawData.don_xin_phep)) rows = rawData.don_xin_phep;
    else if (Array.isArray(rawData.don)) rows = rawData.don;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (rawData.documents && Array.isArray(rawData.documents)) {
      return rawData.documents.map((doc, idx) => {
        const fields = doc.fields || {};
        const user = fields.user?.stringValue || fields.User?.stringValue || fields.colA?.stringValue || "";
        const ngayGui = fields.ngayGui?.stringValue || fields.NgayGui?.stringValue || fields.colB?.stringValue || "";
        const loaiDon = fields.loaiDon?.stringValue || fields.LoaiDon?.stringValue || fields.colC?.stringValue || "";
        const lyDo = fields.lyDo?.stringValue || fields.LyDo?.stringValue || fields.colD?.stringValue || "";
        const trangThai = fields.trangThai?.stringValue || fields.TrangThai?.stringValue || fields.colE?.stringValue || "Ch\u1EDD duy\u1EC7t";
        const coSo = fields.coSo?.stringValue || fields.CoSo?.stringValue || fields.voDuong?.stringValue || fields.colF?.stringValue || "";
        const hoTen = fields.hoTen?.stringValue || fields.HoTen?.stringValue || fields.fullname?.stringValue || fields.colG?.stringValue || "";
        return {
          id: doc.name || `don-${idx}`,
          user: user || `hocvien${idx + 1}`,
          ngayGui: cleanFormattedDate(ngayGui) || (/* @__PURE__ */ new Date()).toISOString().split("T")[0],
          loaiDon: loaiDon || "Xin ngh\u1EC9 ph\xE9p",
          lyDo: lyDo || "",
          trangThai: trangThai || "Ch\u1EDD duy\u1EC7t",
          coSo: coSo || "",
          hoTen: hoTen || ""
        };
      }).filter((item) => item.user || item.lyDo);
    }
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToDonXinPhep(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const items = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let ngayGui = "";
    let loaiDon = "";
    let lyDo = "";
    let trangThai = "";
    let coSo = "";
    let hoTen = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 h\u1ECDc vi\xEAn" || col0 === "stt" || col0 === "m\xE3 v\xF5 sinh" || col1 === "ng\xE0y g\u1EEDi" || col1 === "ngaygui" || col1 === "ng\xE0y t\u1EA1o") {
        continue;
      }
      user = String(r[0] || "").trim();
      ngayGui = cleanFormattedDate(r[1]);
      loaiDon = String(r[2] || "").trim();
      lyDo = String(r[3] || "").trim();
      trangThai = String(r[4] || "").trim();
      coSo = String(r[5] || "").trim();
      hoTen = String(r[6] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r.username || r["M\xE3 h\u1ECDc vi\xEAn"] || r["T\xEAn \u0111\u0103ng nh\u1EADp"] || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      ngayGui = cleanFormattedDate(r.ngayGui || r.NgayGui || r.ngay_gui || r["Ng\xE0y g\u1EEDi"] || r["Ng\xE0y t\u1EA1o"] || r.colB || r[1]);
      loaiDon = String(r.loaiDon || r.LoaiDon || r.loai_don || r["Lo\u1EA1i \u0111\u01A1n"] || r.colC || r[2] || "").trim();
      lyDo = String(r.lyDo || r.LyDo || r.ly_do || r["L\xFD do"] || r["L\xFD do g\u1EEDi"] || r.colD || r[3] || "").trim();
      trangThai = String(r.trangThai || r.TrangThai || r.trang_thai || r["Tr\u1EA1ng th\xE1i"] || r.colE || r[4] || "").trim();
      coSo = String(r.coSo || r.CoSo || r.co_so || r.voDuong || r["C\u01A1 s\u1EDF"] || r["V\xF5 \u0111\u01B0\u1EDDng"] || r["\u0110\u01A1n v\u1ECB"] || r.colF || r[5] || "").trim();
      hoTen = String(r.hoTen || r.HoTen || r.fullname || r.ho_ten || r["H\u1ECD t\xEAn"] || r["H\u1ECD v\xE0 t\xEAn"] || r.colG || r[6] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || userLower === "m\xE3 h\u1ECDc vi\xEAn") {
        continue;
      }
    }
    if (user || lyDo || loaiDon) {
      items.push({
        id: `don-${idx}-${(user || "u").toLowerCase()}`,
        user: user || `hocvien${idx + 1}`,
        ngayGui: ngayGui || (/* @__PURE__ */ new Date()).toISOString().split("T")[0],
        loaiDon: loaiDon || "Xin ngh\u1EC9 ph\xE9p",
        lyDo: lyDo || "",
        trangThai: trangThai || "Ch\u1EDD duy\u1EC7t",
        coSo: coSo || "",
        hoTen: hoTen || ""
      });
    }
  }
  return items;
}
function parseRawDataToHocPhi(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.hocPhi)) rows = rawData.hocPhi;
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToHocPhi(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const result = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let thang = "";
    let soTien = "";
    let trangThai = "";
    let linkPhieu = "";
    let hanDong = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 v\xF5 sinh" || col0 === "m\xE3 hv" || col0 === "stt" || col1 === "th\xE1ng") {
        continue;
      }
      user = String(r[0] || "").trim();
      thang = String(r[1] || "").trim();
      soTien = String(r[2] || "").trim();
      trangThai = String(r[3] || "").trim();
      linkPhieu = String(r[4] || "").trim();
      hanDong = String(r[5] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r["User"] || r.maVs || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      thang = String(r.thang || r.Thang || r["Th\xE1ng"] || r.colB || r[1] || "").trim();
      soTien = String(r.soTien || r.SoTien || r["S\u1ED1 ti\u1EC1n"] || r.colC || r[2] || "").trim();
      trangThai = String(r.trangThai || r.TrangThai || r["Tr\u1EA1ng th\xE1i n\u1ED9p"] || r["Tr\u1EA1ng th\xE1i"] || r.colD || r[3] || "").trim();
      linkPhieu = String(r.linkPhieu || r.LinkPhieu || r["Link phi\u1EBFu"] || r["Link phi\u1EBFu thu"] || r.linkPhieuThu || r.colE || r[4] || "").trim();
      hanDong = String(r.hanDong || r.HanDong || r["H\u1EA1n \u0111\xF3ng"] || r["Th\u1EDDi gian \u0111\xF3ng"] || r.colF || r[5] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || thang.toLowerCase() === "th\xE1ng") {
        continue;
      }
    }
    if (user || thang || soTien || trangThai || linkPhieu || hanDong) {
      result.push({
        id: `hp-${idx}-${(user || "u").toLowerCase()}-${(thang || "t").toLowerCase()}`,
        user,
        thang,
        soTien,
        trangThai,
        linkPhieu,
        hanDong
      });
    }
  }
  return result;
}
function parseRawDataToTienThi(rawData) {
  let rows = [];
  if (!rawData) return [];
  if (Array.isArray(rawData)) {
    rows = rawData;
  } else if (typeof rawData === "object") {
    if (Array.isArray(rawData.data)) rows = rawData.data;
    else if (Array.isArray(rawData.rows)) rows = rawData.rows;
    else if (Array.isArray(rawData.items)) rows = rawData.items;
    else if (Array.isArray(rawData.tienThi)) rows = rawData.tienThi;
  } else if (typeof rawData === "string") {
    try {
      const parsed = JSON.parse(rawData);
      return parseRawDataToTienThi(parsed);
    } catch {
      rows = parseCSVToRows(rawData);
    }
  }
  const result = [];
  for (let idx = 0; idx < rows.length; idx++) {
    const r = rows[idx];
    if (!r) continue;
    let user = "";
    let thi = "";
    let soTien = "";
    let soPhieu = "";
    let linkPhieu = "";
    let donVi = "";
    if (Array.isArray(r)) {
      const col0 = String(r[0] || "").trim().toLowerCase();
      const col1 = String(r[1] || "").trim().toLowerCase();
      if (col0 === "user" || col0 === "t\xEAn \u0111\u0103ng nh\u1EADp" || col0 === "m\xE3 v\xF5 sinh" || col0 === "m\xE3 hv" || col0 === "stt" || col1 === "thi") {
        continue;
      }
      user = String(r[0] || "").trim();
      thi = String(r[1] || "").trim();
      soTien = String(r[2] || "").trim();
      soPhieu = String(r[3] || "").trim();
      linkPhieu = String(r[4] || "").trim();
      donVi = String(r[5] || "").trim();
    } else if (typeof r === "object") {
      user = String(r.user || r.User || r["User"] || r.maVs || r["M\xE3 v\xF5 sinh"] || r.colA || r[0] || "").trim();
      thi = String(r.thi || r.Thi || r["Thi"] || r["K\u1EF3 thi"] || r.colB || r[1] || "").trim();
      soTien = String(r.soTien || r.SoTien || r["S\u1ED1 ti\u1EC1n"] || r.colC || r[2] || "").trim();
      soPhieu = String(r.soPhieu || r.SoPhieu || r["S\u1ED1 phi\u1EBFu"] || r.colD || r[3] || "").trim();
      linkPhieu = String(r.linkPhieu || r.LinkPhieu || r["Link phi\u1EBFu"] || r["Link phi\u1EBFu thu"] || r.linkPhieuThu || r.colE || r[4] || "").trim();
      donVi = String(r.donVi || r.DonVi || r["\u0110\u01A1n v\u1ECB"] || r.voDuong || r["V\xF5 \u0111\u01B0\u1EDDng"] || r.coSo || r.colF || r[5] || "").trim();
      const userLower = user.toLowerCase();
      if (userLower === "user" || userLower === "t\xEAn \u0111\u0103ng nh\u1EADp" || thi.toLowerCase() === "thi") {
        continue;
      }
    }
    if (user || thi || soTien || soPhieu || linkPhieu || donVi) {
      result.push({
        id: `tt-${idx}-${(user || "u").toLowerCase()}-${(thi || "t").toLowerCase()}`,
        user,
        thi,
        soTien,
        soPhieu,
        linkPhieu,
        donVi
      });
    }
  }
  return result;
}
function isUnitMatch(adminUnitStr, targetUnitStr) {
  const rawAdmin = (adminUnitStr || "").trim().toLowerCase();
  if (!rawAdmin || rawAdmin === "to\xE0n h\u1EC7 th\u1ED1ng" || rawAdmin === "t\u1EA5t c\u1EA3" || rawAdmin === "all") {
    return true;
  }
  const rawTarget = (targetUnitStr || "").trim().toLowerCase();
  if (!rawTarget) return false;
  const normalizeForComparison = (s) => s.replace(/võ\s*đường/gi, "").replace(/vđ/gi, "").replace(/cơ\s*sở/gi, "").replace(/cs/gi, "").replace(/\s+/g, " ").trim();
  const adminNorm = normalizeForComparison(rawAdmin);
  const targetNorm = normalizeForComparison(rawTarget);
  if (rawTarget === rawAdmin || rawTarget.includes(rawAdmin) || rawAdmin.includes(rawTarget) || adminNorm && targetNorm && (targetNorm === adminNorm || targetNorm.includes(adminNorm) || adminNorm.includes(targetNorm))) {
    return true;
  }
  const splitUnits = rawAdmin.split(/[,;/|]+/).map((s) => s.trim()).filter(Boolean);
  return splitUnits.some((u) => {
    const uNorm = normalizeForComparison(u);
    return rawTarget.includes(u) || u.includes(rawTarget) || uNorm && targetNorm && (targetNorm.includes(uNorm) || uNorm.includes(targetNorm));
  });
}

// server.ts
var DEFAULT_RTDB_URL = "https://manage-multiple-accounts-default-rtdb.firebaseio.com/mai_viet_taekwondo";
var DEFAULT_RTDB_NODE = "accounts";
var SERVER_GOOGLE_SHEET_URL = (process.env.MVT_GOOGLE_SHEET_URL || DEFAULT_GOOGLE_SHEET_API_URL).trim();
var SERVER_RTDB_URL = (process.env.MVT_FIREBASE_RTDB_URL || DEFAULT_RTDB_URL).trim();
var SERVER_RTDB_NODE = process.env.MVT_FIREBASE_RTDB_NODE !== void 0 ? process.env.MVT_FIREBASE_RTDB_NODE : DEFAULT_RTDB_NODE;
var SERVER_FIREBASE_AUTH_TOKEN = (process.env.MVT_FIREBASE_AUTH_TOKEN || "").trim();
var SERVER_GAS_KEY = (process.env.MVT_GAS_SERVER_KEY || "").trim();
var AUTH_SECRET = process.env.MVT_AUTH_SECRET || import_crypto.default.randomBytes(32).toString("hex");
var TOKEN_TTL_MS = 12 * 60 * 60 * 1e3;
var OUTBOUND_FETCH_TIMEOUT_MS = 12e3;
var revokedTokens = /* @__PURE__ */ new Map();
var userTokenVersions = /* @__PURE__ */ new Map();
var userGasTokens = /* @__PURE__ */ new Map();
var serverAccountOverrides = /* @__PURE__ */ new Map();
var serverSheetOverlays = /* @__PURE__ */ new Map();
async function fetchWithTimeout(url, init = {}, timeoutMs = OUTBOUND_FETCH_TIMEOUT_MS) {
  const signal = AbortSignal.timeout(timeoutMs);
  return fetch(url, { ...init, signal });
}
function revokeToken(token, expMs) {
  if (!token) return;
  const expiry = expMs && expMs > Date.now() ? expMs : Date.now() + TOKEN_TTL_MS;
  revokedTokens.set(token, expiry);
  if (revokedTokens.size > 500) {
    const now = Date.now();
    for (const [tok, exp] of revokedTokens.entries()) {
      if (now > exp) revokedTokens.delete(tok);
    }
  }
}
function getUserGasToken(username) {
  const key = username.trim().toLowerCase();
  const entry = userGasTokens.get(key);
  if (!entry) return "";
  if (Date.now() > entry.exp) {
    userGasTokens.delete(key);
    return "";
  }
  return entry.token;
}
function setUserGasToken(username, gasToken) {
  if (!username || !gasToken) return;
  const key = username.trim().toLowerCase();
  userGasTokens.set(key, { token: gasToken, exp: Date.now() + TOKEN_TTL_MS });
  if (userGasTokens.size > 500) {
    const now = Date.now();
    for (const [k, v] of userGasTokens.entries()) {
      if (now > v.exp) userGasTokens.delete(k);
    }
  }
}
function createRateLimiter(options) {
  const hits = /* @__PURE__ */ new Map();
  return (req, res, next) => {
    const now = Date.now();
    const cutoff = now - options.windowMs;
    const ipKey = String(req.ip || req.socket?.remoteAddress || "unknown");
    const prev = (hits.get(ipKey) || []).filter((ts) => ts > cutoff);
    if (prev.length >= options.max) {
      return res.status(429).json({
        status: "error",
        message: options.message
      });
    }
    prev.push(now);
    hits.set(ipKey, prev);
    if (hits.size > 2e3) {
      for (const [k, list] of hits.entries()) {
        const fresh = list.filter((ts) => ts > cutoff);
        if (fresh.length === 0) hits.delete(k);
        else hits.set(k, fresh);
      }
    }
    next();
  };
}
function sha256HexServer(input) {
  return import_crypto.default.createHash("sha256").update(input, "utf8").digest("hex");
}
function getTokenVersion(username) {
  return userTokenVersions.get(username.trim().toLowerCase()) || 0;
}
function bumpTokenVersion(username) {
  const key = username.trim().toLowerCase();
  const next = getTokenVersion(key) + 1;
  userTokenVersions.set(key, next);
  userGasTokens.delete(key);
  return next;
}
function signAuthToken(user) {
  const payload = {
    user: user.user,
    role: user.role,
    unit: user.unit || "",
    fullname: user.fullname || user.user,
    tokenVersion: getTokenVersion(user.user),
    exp: Date.now() + TOKEN_TTL_MS
  };
  const encoded = Buffer.from(JSON.stringify(payload), "utf8").toString("base64url");
  const sig = import_crypto.default.createHmac("sha256", AUTH_SECRET).update(encoded).digest("base64url");
  return `${encoded}.${sig}`;
}
function verifyAuthToken(token) {
  if (!token) return null;
  const revokedExp = revokedTokens.get(token);
  if (revokedExp !== void 0) {
    if (Date.now() <= revokedExp) return null;
    revokedTokens.delete(token);
  }
  const parts = token.split(".");
  if (parts.length !== 2) return null;
  const [encoded, sig] = parts;
  const expectedSig = import_crypto.default.createHmac("sha256", AUTH_SECRET).update(encoded).digest("base64url");
  const sigBuf = Buffer.from(sig);
  const expBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expBuf.length || !import_crypto.default.timingSafeEqual(sigBuf, expBuf)) {
    return null;
  }
  try {
    const claims = JSON.parse(Buffer.from(encoded, "base64url").toString("utf8"));
    if (!claims || !claims.user || !claims.exp || Date.now() > claims.exp) {
      return null;
    }
    if ((claims.tokenVersion || 0) !== getTokenVersion(claims.user)) {
      return null;
    }
    return claims;
  } catch {
    return null;
  }
}
function extractBearerToken(req) {
  const header = req.headers.authorization;
  if (!header || typeof header !== "string") return null;
  const match = header.match(/^Bearer\s+(.+)$/i);
  return match ? match[1].trim() : null;
}
function requireAuth(req, res, next) {
  const token = extractBearerToken(req);
  if (!token) {
    return res.status(401).json({
      status: "error",
      message: "Vui l\xF2ng \u0111\u0103ng nh\u1EADp \u0111\u1EC3 truy c\u1EADp d\u1EEF li\u1EC7u n\xE0y."
    });
  }
  const claims = verifyAuthToken(token);
  if (!claims) {
    return res.status(401).json({
      status: "error",
      message: "Phi\xEAn \u0111\u0103ng nh\u1EADp \u0111\xE3 h\u1EBFt h\u1EA1n ho\u1EB7c kh\xF4ng h\u1EE3p l\u1EC7. Vui l\xF2ng \u0111\u0103ng nh\u1EADp l\u1EA1i."
    });
  }
  req.authUser = claims;
  next();
}
function requireRoles(...roles) {
  return (req, res, next) => {
    if (!req.authUser) {
      return res.status(401).json({ status: "error", message: "Ch\u01B0a x\xE1c th\u1EF1c." });
    }
    if (!roles.includes(req.authUser.role)) {
      return res.status(403).json({
        status: "error",
        message: "B\u1EA1n kh\xF4ng c\xF3 quy\u1EC1n th\u1EF1c hi\u1EC7n thao t\xE1c n\xE0y."
      });
    }
    next();
  };
}
function sanitizeUserForClient(u) {
  return {
    user: u.user,
    password: "",
    fullname: u.fullname || u.user,
    dateBirth: u.dateBirth || "",
    role: u.role,
    ...u.rawRole ? { rawRole: u.rawRole } : {},
    unit: u.unit || "",
    ...u.avatar ? { avatar: u.avatar } : {},
    ...u.firebaseKey ? { firebaseKey: u.firebaseKey } : {},
    ...u.updatedAt ? { updatedAt: u.updatedAt } : {}
  };
}
function isValidSheetUrl(rawUrl) {
  try {
    const parsed = new URL(rawUrl.trim());
    if (parsed.protocol !== "https:") return false;
    const host = parsed.hostname.toLowerCase();
    return host === "script.google.com" || host === "script.googleusercontent.com" || host === "docs.google.com" || host === "sheets.googleapis.com";
  } catch {
    return false;
  }
}
function normalizeFirebaseRtdbEndpoint(rawUrl, node, auth) {
  if (!rawUrl || typeof rawUrl !== "string") return null;
  let clean = rawUrl.trim();
  const consoleMatch = clean.match(
    /console\.firebase\.google\.com\/project\/[^/]+\/database\/([^/]+)\/data(?:\/(.+))?/i
  );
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
}
function parseFirebaseAccountsObject(raw) {
  if (!raw || typeof raw !== "object") return [];
  const entries = Array.isArray(raw) ? raw.map((val, idx) => [String(idx), val]) : Object.entries(raw);
  const list = [];
  for (const [key, item] of entries) {
    if (!item || typeof item !== "object") continue;
    if (item.active === false) continue;
    const username = String(item.user || item.username || item.User || "").trim();
    if (!username) continue;
    const role = parseUserRole(String(item.role || item.Role || "user"));
    const plainPassword = String(item.password ?? item.Password ?? item.matkhau ?? item.pass ?? "").trim();
    const passwordHash = String(item.passwordHash ?? item.password_hash ?? item.hash ?? "").trim() || void 0;
    list.push({
      user: username,
      password: plainPassword,
      ...passwordHash ? { passwordHash } : {},
      firebaseKey: key,
      fullname: String(item.fullname || item.Fullname || item.name || username).trim(),
      dateBirth: String(item.dateBirth || item.Date || "").trim(),
      role,
      unit: String(item.unit || item.coSo || item["C\u01A0 S\u1EDE"] || (role === "admin" ? "To\xE0n h\u1EC7 th\u1ED1ng" : "")).trim(),
      avatar: String(item.avatar || "").trim() || void 0,
      updatedAt: item.updatedAt ? String(item.updatedAt) : void 0
    });
  }
  return list;
}
async function fetchSheetText(sheetUrl, sheetName, authContext) {
  const base = (sheetUrl && sheetUrl.trim().length > 10 ? sheetUrl.trim() : SERVER_GOOGLE_SHEET_URL).split("?")[0];
  if (!isValidSheetUrl(base)) {
    throw new Error("URL Google Sheet kh\xF4ng h\u1EE3p l\u1EC7.");
  }
  if (SERVER_GAS_KEY) {
    try {
      const resp = await fetchWithTimeout(base, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "server_sheet_read",
          serverKey: SERVER_GAS_KEY,
          sheetName
        })
      });
      if (resp.ok) {
        const text2 = await resp.text();
        try {
          const parsed = JSON.parse(text2);
          if (parsed && parsed.status === "success" && Array.isArray(parsed.data)) {
            return text2;
          }
        } catch {
        }
      }
    } catch {
    }
  }
  if (authContext?.gasToken && (authContext.role === "admin" || authContext.role === "admin2")) {
    try {
      const resp = await fetchWithTimeout(base, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "auth_sheet_read",
          token: authContext.gasToken,
          sheetName
        })
      });
      if (resp.ok) {
        const text2 = await resp.text();
        try {
          const parsed = JSON.parse(text2);
          if (parsed && parsed.status === "success" && Array.isArray(parsed.data)) {
            return text2;
          }
        } catch {
        }
      }
    } catch {
    }
  }
  const url = `${base}?sheet=${encodeURIComponent(sheetName)}`;
  const response = await fetchWithTimeout(url, {
    method: "GET",
    headers: { Accept: "application/json, text/plain, */*" }
  });
  if (!response.ok) {
    throw new Error(`Google Sheet ph\u1EA3n h\u1ED3i HTTP ${response.status}`);
  }
  const text = await response.text();
  try {
    const parsed = JSON.parse(text);
    if (parsed && parsed.status === "error" && parsed.httpStatus === 401) {
      throw new Error(parsed.message || "Google Apps Script t\u1EEB ch\u1ED1i truy c\u1EADp GET ch\u01B0a x\xE1c th\u1EF1c.");
    }
  } catch (err) {
    if (err?.message?.includes("t\u1EEB ch\u1ED1i")) throw err;
  }
  return text;
}
async function fetchGasFilteredData(sheetUrl, sheetName, gasToken) {
  if (!gasToken) return null;
  const base = (sheetUrl && sheetUrl.trim().length > 10 ? sheetUrl.trim() : SERVER_GOOGLE_SHEET_URL).split("?")[0];
  if (!isValidSheetUrl(base)) return null;
  try {
    const response = await fetchWithTimeout(base, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        action: "auth_get_data",
        token: gasToken,
        sheetName
      })
    });
    const text = await response.text();
    const parsed = JSON.parse(text);
    if (parsed && parsed.status === "success" && Array.isArray(parsed.items)) {
      return parsed;
    }
    return null;
  } catch {
    return null;
  }
}
async function loadAuthoritativeUsers(options) {
  const sheetBaseUrl = SERVER_GOOGLE_SHEET_URL;
  const rtdbUrl = SERVER_RTDB_URL;
  const rtdbNode = SERVER_RTDB_NODE;
  const rtdbAuth = SERVER_FIREBASE_AUTH_TOKEN;
  const [sheetUsers, fbUsers] = await Promise.all([
    options?.includeSheetUsers === false ? Promise.resolve([]) : fetchSheetText(sheetBaseUrl, "DANGNHAP", { gasToken: options?.gasToken, role: "admin" }).then((text) => parseRawDataToUsers(text)).catch(() => []),
    (async () => {
      const endpoint = normalizeFirebaseRtdbEndpoint(rtdbUrl, rtdbNode, rtdbAuth);
      if (!endpoint) return [];
      const resp = await fetchWithTimeout(endpoint, { method: "GET", headers: { Accept: "application/json" } });
      if (!resp.ok) return [];
      const data = await resp.json();
      return parseFirebaseAccountsObject(data);
    })().catch(() => [])
  ]);
  const map = /* @__PURE__ */ new Map();
  for (const u of sheetUsers) {
    if (u.user) map.set(u.user.trim().toLowerCase(), { ...u });
  }
  for (const fb of fbUsers) {
    const key = fb.user.trim().toLowerCase();
    const base = map.get(key);
    if (base && (base.role === "user" || base.role === "admin3")) {
      map.set(key, {
        ...base,
        avatar: fb.avatar || base.avatar
      });
      continue;
    }
    if (!base && (fb.role === "user" || fb.role === "admin3")) {
      continue;
    }
    map.set(key, {
      ...base || {},
      ...fb,
      rawRole: fb.rawRole || base?.rawRole,
      password: fb.password || (!fb.passwordHash ? base?.password : "") || "",
      passwordHash: fb.passwordHash || base?.passwordHash,
      avatar: fb.avatar || base?.avatar
    });
  }
  for (const [key, ov] of serverAccountOverrides.entries()) {
    if (ov.deleted) {
      map.delete(key);
    } else if (ov.account) {
      const base = map.get(key);
      map.set(key, {
        ...base || {},
        ...ov.account,
        password: ov.account.password || base?.password || "",
        passwordHash: ov.account.passwordHash || base?.passwordHash
      });
    }
  }
  return Array.from(map.values());
}
function verifyPasswordServer(account, plainPassword) {
  const input = (plainPassword || "").trim();
  if (!input) return false;
  if (account.password && account.password === input) {
    return true;
  }
  if (account.passwordHash) {
    const hashed = sha256HexServer(input);
    return hashed.toLowerCase() === account.passwordHash.trim().toLowerCase();
  }
  return false;
}
function recordSheetMutation(sheetType, action, item) {
  const key = sheetType.toUpperCase();
  const list = serverSheetOverlays.get(key) || [];
  list.push({ action, item, timestamp: Date.now() });
  if (list.length > 200) list.shift();
  serverSheetOverlays.set(key, list);
}
function getOverlayMatchKey(sheetType, item) {
  const u = String(item?.user || "").trim().toLowerCase();
  switch (sheetType) {
    case "HOCPHI":
      return `${u}::${String(item?.thang || "").trim().toLowerCase()}`;
    case "THIDAI":
      return `${u}::${String(item?.thi || "").trim().toLowerCase()}`;
    case "CAPDAI":
      return `${u}::${String(item?.fullname || "").trim().toLowerCase()}`;
    case "DONDANGKY":
      return `${u}::${String(item?.tieuDe || "").trim().toLowerCase()}`;
    case "DON":
      return `${u}::${String(item?.ngayGui || "").trim()}::${String(item?.loaiDon || "").trim().toLowerCase()}::${String(item?.lyDo || "").trim().toLowerCase()}`;
    case "LICHHOC":
      return `${u}::${String(item?.thoiGian || "").trim().toLowerCase()}`;
    default:
      return String(item?.id || u);
  }
}
function applyOverlay(sheetType, items) {
  const mutations = serverSheetOverlays.get(sheetType.toUpperCase());
  if (!mutations || mutations.length === 0) return items;
  let result = [...items];
  for (const m of mutations) {
    const targetKey = getOverlayMatchKey(sheetType, m.item);
    const matches = (row) => m.item?.id && row.id === m.item.id || getOverlayMatchKey(sheetType, row) === targetKey;
    if (m.action === "delete") {
      result = result.filter((r) => !matches(r));
    } else if (m.action === "update") {
      const idx = result.findIndex(matches);
      if (idx !== -1) {
        result[idx] = { ...result[idx], ...m.item };
      } else {
        result.unshift(m.item);
      }
    } else if (m.action === "add") {
      const idx = result.findIndex(matches);
      if (idx !== -1) {
        result[idx] = { ...result[idx], ...m.item };
      } else {
        result.unshift(m.item);
      }
    }
  }
  return result;
}
function buildSheetWritePayload(sheetType, action, item) {
  switch (sheetType) {
    case "HOCPHI":
      return {
        sheetName: "HOCPHI",
        action,
        keyA: item.user || "",
        keyB: item.thang || "",
        rowData: [
          item.user || "",
          item.thang || "",
          item.soTien || "",
          item.trangThai || "",
          item.linkPhieu || "",
          item.hanDong || ""
        ],
        item
      };
    case "THIDAI":
      return {
        sheetName: "THIDAI",
        action,
        keyA: item.user || "",
        keyB: item.thi || "",
        rowData: [
          item.user || "",
          item.thi || "",
          item.soTien || "",
          item.soPhieu || "",
          item.linkPhieu || "",
          item.donVi || ""
        ],
        item
      };
    case "CAPDAI":
      return {
        sheetName: "CAPDAI",
        action,
        keyA: item.user || "",
        keyB: item.fullname || "",
        rowData: [
          item.user || "",
          item.fullname || "",
          item.dateBirth || "",
          item.linkGCN || "",
          item.capDaiHienTai || "",
          item.voDuong || ""
        ],
        item
      };
    case "DONDANGKY":
      return {
        sheetName: "DONDANGKY",
        action,
        keyA: item.user || "",
        rowData: [
          item.user || "",
          item.linkDon || "",
          item.tieuDe || "",
          item.voDuong || "",
          item.ngayTao || (/* @__PURE__ */ new Date()).toISOString().split("T")[0]
        ],
        item
      };
    case "DON":
      return {
        sheetName: "DON",
        action: action === "add" ? "append" : action,
        keyA: item.user || "",
        keyB: item.ngayGui || "",
        rowData: [
          item.user || "",
          item.ngayGui || (/* @__PURE__ */ new Date()).toISOString().split("T")[0],
          item.loaiDon || "",
          item.lyDo || "",
          item.trangThai || "Ch\u1EDD duy\u1EC7t",
          item.coSo || "",
          item.hoTen || ""
        ],
        item
      };
    case "LICHHOC":
      return {
        sheetName: "LICHHOC",
        action,
        keyA: item.user || "",
        rowData: [
          item.user || "",
          item.thoiGian || "",
          item.fullname || item.user || "",
          item.coSo || "",
          item.nhanXet || ""
        ],
        item
      };
    default:
      return null;
  }
}
async function postToGoogleSheet(sheetUrl, payload) {
  const base = (sheetUrl && sheetUrl.trim().length > 10 ? sheetUrl.trim() : SERVER_GOOGLE_SHEET_URL).split("?")[0];
  if (!isValidSheetUrl(base)) {
    throw new Error("URL Google Sheet kh\xF4ng h\u1EE3p l\u1EC7.");
  }
  const bodyPayload = {
    ...payload,
    ...SERVER_GAS_KEY ? { serverKey: SERVER_GAS_KEY } : {},
    timestamp: (/* @__PURE__ */ new Date()).toISOString()
  };
  const response = await fetchWithTimeout(base, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(bodyPayload)
  });
  const text = await response.text();
  try {
    return JSON.parse(text);
  } catch {
    return { raw: text };
  }
}
var PUBLIC_FIREBASE_NODES = /* @__PURE__ */ new Set([
  "branding",
  "subpages",
  "menus",
  "news_posts",
  "trang_vang_donors",
  "thu_khen"
]);
function isPublicFirebaseNode(node) {
  const clean = (node || "").trim().replace(/^\/+|\/+$/g, "").toLowerCase();
  if (!clean) return false;
  const top = clean.split("/")[0];
  return PUBLIC_FIREBASE_NODES.has(top);
}
function buildAllowedOrigins() {
  const origins = /* @__PURE__ */ new Set([
    "https://maiviettaekwondo.github.io",
    "https://voduongmaiviet.github.io",
    "http://localhost:3000",
    "http://127.0.0.1:3000"
  ]);
  const rawEnv = [process.env.ALLOWED_ORIGINS || "", process.env.APP_URL || ""].join(",").split(",");
  for (const entry of rawEnv) {
    const clean = entry.trim();
    if (!clean) continue;
    try {
      const u = new URL(clean);
      if (u.protocol === "https:" || u.hostname === "localhost" || u.hostname === "127.0.0.1") {
        origins.add(u.origin);
      }
    } catch {
    }
  }
  return origins;
}
async function startServer() {
  const app = (0, import_express.default)();
  app.set("trust proxy", 1);
  const PORT = 3e3;
  const allowedOrigins = buildAllowedOrigins();
  const authRateLimiter = createRateLimiter({
    windowMs: 5 * 60 * 1e3,
    max: 15,
    message: "Qu\xE1 nhi\u1EC1u l\u1EA7n th\u1EED \u0111\u0103ng nh\u1EADp ho\u1EB7c \u0111\u1ED5i m\u1EADt kh\u1EA9u. Vui l\xF2ng th\u1EED l\u1EA1i sau 5 ph\xFAt."
  });
  const apiRateLimiter = createRateLimiter({
    windowMs: 60 * 1e3,
    max: 150,
    message: "H\u1EC7 th\u1ED1ng \u0111ang nh\u1EADn qu\xE1 nhi\u1EC1u y\xEAu c\u1EA7u. Vui l\xF2ng th\u1EED l\u1EA1i sau \xEDt ph\xFAt."
  });
  app.use("/api", apiRateLimiter, (req, res, next) => {
    res.setHeader("X-Content-Type-Options", "nosniff");
    res.setHeader("X-Frame-Options", "SAMEORIGIN");
    const origin = req.headers.origin;
    if (typeof origin === "string" && origin) {
      const host = req.headers.host;
      let isSameOrigin = false;
      try {
        isSameOrigin = Boolean(host && new URL(origin).host === host);
      } catch {
        isSameOrigin = false;
      }
      if (isSameOrigin || allowedOrigins.has(origin)) {
        res.setHeader("Access-Control-Allow-Origin", origin);
        res.setHeader("Vary", "Origin");
        res.setHeader("Access-Control-Allow-Credentials", "true");
        res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
        res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");
      }
    }
    if (req.method === "OPTIONS") {
      return res.sendStatus(204);
    }
    next();
  });
  app.use(import_express.default.json({ limit: "10mb" }));
  app.use(import_express.default.urlencoded({ extended: true, limit: "10mb" }));
  app.get("/api/health", (_req, res) => {
    res.json({ status: "ok", time: (/* @__PURE__ */ new Date()).toISOString() });
  });
  app.post("/api/auth/login", authRateLimiter, async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    try {
      const username = String(req.body?.username || "").trim().toLowerCase();
      const password = String(req.body?.password || "").trim();
      if (!username || !password) {
        return res.status(400).json({
          status: "error",
          message: "Vui l\xF2ng nh\u1EADp \u0111\u1EA7y \u0111\u1EE7 T\xEAn \u0111\u0103ng nh\u1EADp v\xE0 M\u1EADt kh\u1EA9u."
        });
      }
      const [allUsers, gasAuthResult] = await Promise.all([
        loadAuthoritativeUsers(),
        postToGoogleSheet(SERVER_GOOGLE_SHEET_URL, {
          action: "auth_login",
          username,
          password
        }).catch(() => null)
      ]);
      const candidates = allUsers.filter((u) => u.user.trim().toLowerCase() === username);
      let matched;
      for (const candidate of candidates) {
        if (verifyPasswordServer(candidate, password)) {
          matched = candidate;
          break;
        }
      }
      if (!matched && gasAuthResult && gasAuthResult.status === "success" && gasAuthResult.token && gasAuthResult.user) {
        matched = {
          ...gasAuthResult.user,
          password: ""
        };
      }
      if (!matched) {
        return res.status(401).json({
          status: "error",
          message: "T\xEAn \u0111\u0103ng nh\u1EADp ho\u1EB7c m\u1EADt kh\u1EA9u kh\xF4ng ch\xEDnh x\xE1c. Vui l\xF2ng ki\u1EC3m tra l\u1EA1i th\xF4ng tin t\xE0i kho\u1EA3n."
        });
      }
      if (gasAuthResult && gasAuthResult.status === "success" && gasAuthResult.token) {
        setUserGasToken(matched.user, String(gasAuthResult.token));
      }
      const token = signAuthToken(matched);
      return res.json({
        status: "success",
        token,
        user: sanitizeUserForClient(matched),
        message: `\u0110\u0103ng nh\u1EADp th\xE0nh c\xF4ng! Ch\xE0o m\u1EEBng ${matched.fullname || matched.user}`
      });
    } catch (error) {
      console.error("Error in POST /api/auth/login:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i m\xE1y ch\u1EE7 khi \u0111\u0103ng nh\u1EADp."
      });
    }
  });
  app.post("/api/auth/logout", (req, res) => {
    const token = extractBearerToken(req);
    if (token) {
      const claims = verifyAuthToken(token);
      revokeToken(token, claims?.exp);
      if (claims?.user) userGasTokens.delete(claims.user.trim().toLowerCase());
    }
    return res.json({ status: "success" });
  });
  app.get("/api/auth/me", requireAuth, (req, res) => {
    return res.json({
      status: "success",
      user: req.authUser
    });
  });
  app.post("/api/auth/change-password", authRateLimiter, requireAuth, async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    try {
      const authUser = req.authUser;
      const oldPassword = String(req.body?.oldPassword || "").trim();
      const newPassword = String(req.body?.newPassword || "").trim();
      if (!oldPassword || !newPassword) {
        return res.status(400).json({
          status: "error",
          message: "Vui l\xF2ng nh\u1EADp \u0111\u1EA7y \u0111\u1EE7 m\u1EADt kh\u1EA9u hi\u1EC7n t\u1EA1i v\xE0 m\u1EADt kh\u1EA9u m\u1EDBi."
        });
      }
      if (newPassword.length < 3) {
        return res.status(400).json({
          status: "error",
          message: "M\u1EADt kh\u1EA9u m\u1EDBi ph\u1EA3i c\xF3 \xEDt nh\u1EA5t 3 k\xFD t\u1EF1."
        });
      }
      const key = authUser.user.trim().toLowerCase();
      const existingGasToken = getUserGasToken(key);
      const allUsers = await loadAuthoritativeUsers({ gasToken: existingGasToken });
      let currentAccount = allUsers.find((u) => u.user.trim().toLowerCase() === key);
      let verifiedLocally = Boolean(currentAccount && verifyPasswordServer(currentAccount, oldPassword));
      let gasChangedOk = false;
      let nextGasToken = existingGasToken;
      if (existingGasToken && (!verifiedLocally || currentAccount?.role === "user" || currentAccount?.role === "admin3")) {
        try {
          const gasCp = await postToGoogleSheet(SERVER_GOOGLE_SHEET_URL, {
            action: "auth_change_password",
            token: existingGasToken,
            oldPassword,
            newPassword
          });
          if (gasCp && gasCp.status === "success") {
            gasChangedOk = true;
            verifiedLocally = true;
            if (gasCp.token) nextGasToken = String(gasCp.token);
            if (!currentAccount) {
              currentAccount = {
                user: authUser.user,
                password: "",
                fullname: authUser.fullname,
                dateBirth: "",
                role: authUser.role,
                unit: authUser.unit
              };
            }
          } else if (gasCp && gasCp.status === "error" && !verifiedLocally) {
            return res.status(400).json({
              status: "error",
              message: gasCp.message || "M\u1EADt kh\u1EA9u hi\u1EC7n t\u1EA1i kh\xF4ng \u0111\xFAng."
            });
          }
        } catch {
        }
      }
      if (!currentAccount || !verifiedLocally) {
        return res.status(400).json({
          status: "error",
          message: "M\u1EADt kh\u1EA9u hi\u1EC7n t\u1EA1i kh\xF4ng \u0111\xFAng."
        });
      }
      const newHash = sha256HexServer(newPassword);
      const updatedAccount = {
        ...currentAccount,
        password: newPassword,
        passwordHash: newHash,
        updatedAt: (/* @__PURE__ */ new Date()).toISOString()
      };
      serverAccountOverrides.set(key, { account: updatedAccount });
      let firebaseSynced = false;
      if (currentAccount.role === "admin" || currentAccount.role === "admin2") {
        const fbKey = currentAccount.firebaseKey || key.replace(/[.#$\[\]/]/g, "_");
        const fullNode = SERVER_RTDB_NODE ? `${SERVER_RTDB_NODE}/${fbKey}` : fbKey;
        const endpoint = normalizeFirebaseRtdbEndpoint(SERVER_RTDB_URL, fullNode, SERVER_FIREBASE_AUTH_TOKEN);
        if (endpoint) {
          try {
            const fbResp = await fetchWithTimeout(endpoint, {
              method: "PATCH",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({
                user: currentAccount.user,
                username: currentAccount.user,
                passwordHash: newHash,
                fullname: currentAccount.fullname,
                dateBirth: currentAccount.dateBirth || "",
                role: currentAccount.role,
                unit: currentAccount.unit || "",
                active: true,
                updatedAt: updatedAccount.updatedAt
              })
            });
            firebaseSynced = fbResp.ok;
          } catch {
            firebaseSynced = false;
          }
        }
      }
      if (!gasChangedOk) {
        try {
          if (existingGasToken) {
            const gasCp = await postToGoogleSheet(SERVER_GOOGLE_SHEET_URL, {
              action: "auth_change_password",
              token: existingGasToken,
              oldPassword,
              newPassword
            });
            if (gasCp?.token) nextGasToken = String(gasCp.token);
          } else {
            await postToGoogleSheet(SERVER_GOOGLE_SHEET_URL, {
              sheetName: "DANGNHAP",
              action: "update_password",
              user: currentAccount.user,
              newPassword
            });
          }
        } catch {
        }
      }
      const oldToken = extractBearerToken(req);
      if (oldToken) revokeToken(oldToken, authUser.exp);
      bumpTokenVersion(authUser.user);
      if (nextGasToken) setUserGasToken(authUser.user, nextGasToken);
      const nextToken = signAuthToken(updatedAccount);
      return res.json({
        status: "success",
        firebaseSynced,
        token: nextToken,
        message: firebaseSynced ? "\u0110\u1ED5i m\u1EADt kh\u1EA9u th\xE0nh c\xF4ng! \u0110\xE3 l\u01B0u l\xEAn Firebase Realtime Database & H\u1EC7 th\u1ED1ng." : "\u0110\u1ED5i m\u1EADt kh\u1EA9u th\xE0nh c\xF4ng!"
      });
    } catch (error) {
      console.error("Error in POST /api/auth/change-password:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi \u0111\u1ED5i m\u1EADt kh\u1EA9u."
      });
    }
  });
  const SUPPORTED_DATA_SHEETS = /* @__PURE__ */ new Set(["HOCPHI", "THIDAI", "CAPDAI", "DONDANGKY", "DON", "LICHHOC"]);
  app.get("/api/data/:sheetType", requireAuth, async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    try {
      const sheetType = String(req.params.sheetType || "").trim().toUpperCase();
      if (!SUPPORTED_DATA_SHEETS.has(sheetType)) {
        return res.status(400).json({ status: "error", message: `Sheet kh\xF4ng \u0111\u01B0\u1EE3c h\u1ED7 tr\u1EE3: ${sheetType}` });
      }
      const authUser = req.authUser;
      const targetSheetUrl = SERVER_GOOGLE_SHEET_URL;
      const myGasToken = getUserGasToken(authUser.user);
      if (!SERVER_GAS_KEY && myGasToken) {
        const gasData = await fetchGasFilteredData(targetSheetUrl, sheetType, myGasToken);
        if (gasData && gasData.status === "success" && Array.isArray(gasData.items)) {
          const items = applyOverlay(sheetType, gasData.items);
          return res.json({
            status: "success",
            items,
            count: items.length,
            ...Array.isArray(gasData.userProfiles) ? { userProfiles: gasData.userProfiles } : {}
          });
        }
      }
      const isRoleAdmin = authUser.role === "admin";
      const isRoleAdmin2 = authUser.role === "admin2";
      const isRoleUser = !isRoleAdmin && !isRoleAdmin2;
      const myUsernameLower = authUser.user.trim().toLowerCase();
      const myFullnameLower = (authUser.fullname || "").trim().toLowerCase();
      const myUnitLower = (authUser.unit || "").trim().toLowerCase();
      const admin2HasAllUnits = !myUnitLower || myUnitLower === "to\xE0n h\u1EC7 th\u1ED1ng" || myUnitLower === "t\u1EA5t c\u1EA3" || myUnitLower === "all";
      const [rawText, allUsers] = await Promise.all([
        fetchSheetText(targetSheetUrl, sheetType, { gasToken: myGasToken, role: authUser.role }),
        loadAuthoritativeUsers({ gasToken: myGasToken })
      ]);
      const userLookup = /* @__PURE__ */ new Map();
      for (const u of allUsers) {
        if (u.user) userLookup.set(u.user.trim().toLowerCase(), u);
      }
      if (sheetType === "HOCPHI") {
        const parsed = applyOverlay("HOCPHI", parseRawDataToHocPhi(rawText));
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter((item) => item.user.trim().toLowerCase() === myUsernameLower);
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const matched = userLookup.get(item.user.trim().toLowerCase());
            return matched ? isUnitMatch(authUser.unit, matched.unit) : false;
          });
        } else {
          filtered = parsed;
        }
        const userProfiles = isRoleUser ? [] : allUsers.filter((u) => isRoleAdmin || admin2HasAllUnits || isUnitMatch(authUser.unit, u.unit)).map((u) => ({ user: u.user, fullname: u.fullname, unit: u.unit }));
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length,
          userProfiles
        });
      }
      if (sheetType === "THIDAI") {
        const parsed = applyOverlay("THIDAI", parseRawDataToTienThi(rawText));
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter((item) => item.user.trim().toLowerCase() === myUsernameLower);
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const matched = userLookup.get(item.user.trim().toLowerCase());
            const targetUnit = (item.donVi || matched?.unit || "").trim();
            return targetUnit ? isUnitMatch(authUser.unit, targetUnit) : false;
          });
        } else {
          filtered = parsed;
        }
        const userProfiles = isRoleUser ? [] : allUsers.filter((u) => isRoleAdmin || admin2HasAllUnits || isUnitMatch(authUser.unit, u.unit)).map((u) => ({ user: u.user, fullname: u.fullname, unit: u.unit }));
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length,
          userProfiles
        });
      }
      if (sheetType === "CAPDAI") {
        const parsedRaw = applyOverlay("CAPDAI", parseRawDataToCapDai(rawText));
        const parsed = parsedRaw.map((item) => {
          const itemUser = (item.user || item._rawCols?.[0] || "").trim().toLowerCase();
          const matchedUser = itemUser ? userLookup.get(itemUser) : void 0;
          const explicitColEBelt = item._rawCols && item._rawCols[4] && !isDateLikeString(item._rawCols[4]) && item._rawCols[4].toLowerCase().includes("\u0111ai") ? item._rawCols[4].trim() : "";
          const beltFromDangNhap = extractBeltFromDangNhapRole(matchedUser?.rawRole);
          const beltFromCapDaiCols = inferBeltFromCapDaiCols(item._rawCols);
          const resolvedBelt = explicitColEBelt || beltFromDangNhap || beltFromCapDaiCols || (!isDateLikeString(item.capDaiHienTai || "") ? item.capDaiHienTai : "") || "";
          const cleanItem = {
            ...item,
            capDaiHienTai: resolvedBelt,
            voDuong: (item.voDuong || item._rawCols?.[14] || item._rawCols?.[13] || "").trim()
          };
          return cleanItem;
        });
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter(
            (item) => (item.user || item._rawCols?.[0] || "").trim().toLowerCase() === myUsernameLower
          );
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const itemVoDuong = (item.voDuong || item._rawCols?.[14] || item._rawCols?.[13] || "").trim();
            const itemUnitLower = itemVoDuong.toLowerCase();
            return isUnitMatch(authUser.unit, itemVoDuong) || Boolean(itemUnitLower && (itemUnitLower.includes(myUnitLower) || myUnitLower.includes(itemUnitLower)));
          });
        } else {
          filtered = parsed;
        }
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length
        });
      }
      if (sheetType === "DONDANGKY") {
        const parsed = applyOverlay("DONDANGKY", parseRawDataToDonDangKy(rawText));
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter(
            (item) => getCellByIndexCol(item, 0, item.user).trim().toLowerCase() === myUsernameLower
          );
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const itemUser = getCellByIndexCol(item, 0, item.user).trim();
            const itemVoDuong = getCellByIndexCol(item, 3, item.voDuong || "").trim();
            if (itemVoDuong) return isUnitMatch(authUser.unit, itemVoDuong);
            if (itemUser) {
              const matched = userLookup.get(itemUser.toLowerCase());
              if (matched?.unit) return isUnitMatch(authUser.unit, matched.unit);
            }
            return false;
          });
        } else {
          filtered = parsed;
        }
        const userProfiles = isRoleUser ? [] : allUsers.filter((u) => isRoleAdmin || admin2HasAllUnits || isUnitMatch(authUser.unit, u.unit)).map((u) => ({ user: u.user, fullname: u.fullname, unit: u.unit }));
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length,
          userProfiles
        });
      }
      if (sheetType === "DON") {
        const parsed = applyOverlay("DON", parseRawDataToDonXinPhep(rawText));
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter((item) => {
            const itemUserLower = getCellByIndexCol(item, 0, item.user).trim().toLowerCase();
            const itemHoTenLower = getCellByIndexCol(item, 6, item.hoTen || "").trim().toLowerCase();
            return itemUserLower === myUsernameLower || Boolean(myFullnameLower && itemUserLower === myFullnameLower) || Boolean(myFullnameLower && itemHoTenLower === myFullnameLower);
          });
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const itemCoSo = getCellByIndexCol(item, 5, item.coSo || "").trim().toLowerCase();
            return itemCoSo.includes(myUnitLower) || isUnitMatch(authUser.unit, itemCoSo);
          });
        } else {
          filtered = parsed;
        }
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length
        });
      }
      if (sheetType === "LICHHOC") {
        const parsed = applyOverlay("LICHHOC", parseRawDataToLichHoc(rawText));
        let filtered;
        if (isRoleUser) {
          filtered = parsed.filter((item) => {
            const itemUserLower = getCellByIndexCol(item, 0, item.user || "").trim().toLowerCase();
            const itemFullnameLower = getCellByIndexCol(item, 2, item.fullname || item.user || "").trim().toLowerCase();
            const itemNhanXetLower = getCellByIndexCol(item, 4, item.nhanXet || "").trim().toLowerCase();
            const isDirectMatch = itemUserLower === myUsernameLower || Boolean(myFullnameLower && itemUserLower === myFullnameLower) || Boolean(itemFullnameLower && (itemFullnameLower.includes(myUsernameLower) || myFullnameLower && itemFullnameLower.includes(myFullnameLower))) || Boolean(itemNhanXetLower && (itemNhanXetLower.includes(myUsernameLower) || myFullnameLower && itemNhanXetLower.includes(myFullnameLower)));
            const isGeneralMatch = itemUserLower === "all" || itemUserLower === "chung" || itemUserLower === "to\xE0n v\xF5 \u0111\u01B0\u1EDDng" || itemFullnameLower === "all" || itemFullnameLower === "chung" || itemFullnameLower === "to\xE0n v\xF5 \u0111\u01B0\u1EDDng";
            return isDirectMatch || isGeneralMatch;
          });
        } else if (isRoleAdmin2 && !admin2HasAllUnits) {
          filtered = parsed.filter((item) => {
            const itemUserLower = getCellByIndexCol(item, 0, item.user || "").trim().toLowerCase();
            const itemCoSoLower = getCellByIndexCol(item, 3, item.coSo || "").trim().toLowerCase();
            return itemCoSoLower.includes(myUnitLower) || itemUserLower.includes(myUnitLower) || isUnitMatch(authUser.unit, itemCoSoLower);
          });
        } else {
          filtered = parsed;
        }
        return res.json({
          status: "success",
          items: filtered,
          count: filtered.length
        });
      }
      return res.status(400).json({ status: "error", message: "Sheet kh\xF4ng h\u1EE3p l\u1EC7" });
    } catch (error) {
      console.error(`Error in GET /api/data/${req.params.sheetType}:`, error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i m\xE1y ch\u1EE7 khi t\u1EA3i d\u1EEF li\u1EC7u."
      });
    }
  });
  app.post("/api/data/:sheetType", requireAuth, async (req, res) => {
    try {
      const sheetType = String(req.params.sheetType || "").trim().toUpperCase();
      if (!SUPPORTED_DATA_SHEETS.has(sheetType)) {
        return res.status(400).json({ status: "error", message: `Sheet kh\xF4ng \u0111\u01B0\u1EE3c h\u1ED7 tr\u1EE3: ${sheetType}` });
      }
      const authUser = req.authUser;
      const action = String(req.body?.action || "update").trim().toLowerCase();
      if (!["add", "update", "delete"].includes(action)) {
        return res.status(400).json({ status: "error", message: "Thao t\xE1c kh\xF4ng h\u1EE3p l\u1EC7." });
      }
      const rawItem = req.body?.item;
      if (!rawItem || typeof rawItem !== "object") {
        return res.status(400).json({ status: "error", message: "Thi\u1EBFu d\u1EEF li\u1EC7u item." });
      }
      const targetSheetUrl = SERVER_GOOGLE_SHEET_URL;
      const myGasToken = getUserGasToken(authUser.user);
      const isRoleAdmin = authUser.role === "admin";
      const isRoleAdmin2 = authUser.role === "admin2";
      const isRoleUser = !isRoleAdmin && !isRoleAdmin2;
      const myUnitLower = (authUser.unit || "").trim().toLowerCase();
      const admin2HasAllUnits = !myUnitLower || myUnitLower === "to\xE0n h\u1EC7 th\u1ED1ng" || myUnitLower === "t\u1EA5t c\u1EA3" || myUnitLower === "all";
      let safeItem = { ...rawItem };
      if (isRoleUser) {
        if (sheetType !== "DON" || action !== "add") {
          return res.status(403).json({
            status: "error",
            message: "B\u1EA1n kh\xF4ng c\xF3 quy\u1EC1n ch\u1EC9nh s\u1EEDa ho\u1EB7c x\xF3a d\u1EEF li\u1EC7u n\xE0y."
          });
        }
        safeItem = {
          ...safeItem,
          id: safeItem.id || `don-${Date.now()}`,
          user: authUser.user,
          hoTen: authUser.fullname || authUser.user,
          coSo: authUser.unit || "",
          trangThai: "Ch\u1EDD duy\u1EC7t",
          ngayGui: safeItem.ngayGui || (/* @__PURE__ */ new Date()).toISOString().split("T")[0]
        };
      } else if (isRoleAdmin2) {
        if (sheetType === "LICHHOC" && action === "delete") {
          return res.status(403).json({
            status: "error",
            message: "Admin C\u1EA5p 2 kh\xF4ng c\xF3 quy\u1EC1n x\xF3a l\u1ECBch h\u1ECDc."
          });
        }
        if (!admin2HasAllUnits) {
          const allUsers = await loadAuthoritativeUsers({ gasToken: myGasToken });
          const targetUser = String(safeItem.user || "").trim().toLowerCase();
          const matchedUser = allUsers.find((u) => u.user.trim().toLowerCase() === targetUser);
          const itemUnit = String(
            matchedUser?.unit || safeItem.donVi || safeItem.coSo || safeItem.voDuong || ""
          ).trim();
          if (!itemUnit || !isUnitMatch(authUser.unit, itemUnit)) {
            return res.status(403).json({
              status: "error",
              message: "B\u1EA1n ch\u1EC9 \u0111\u01B0\u1EE3c thao t\xE1c d\u1EEF li\u1EC7u thu\u1ED9c c\u01A1 s\u1EDF m\xECnh ph\u1EE5 tr\xE1ch."
            });
          }
        }
      }
      const writePayload = buildSheetWritePayload(sheetType, action, safeItem);
      if (!writePayload) {
        return res.status(400).json({ status: "error", message: "Kh\xF4ng th\u1EC3 t\u1EA1o payload ghi Google Sheet." });
      }
      recordSheetMutation(sheetType, action, safeItem);
      let sheetResult = null;
      try {
        if (myGasToken && !SERVER_GAS_KEY) {
          sheetResult = await postToGoogleSheet(targetSheetUrl, {
            action: "auth_save_data",
            token: myGasToken,
            sheetName: sheetType,
            subAction: action,
            item: safeItem
          });
        } else {
          sheetResult = await postToGoogleSheet(targetSheetUrl, writePayload);
        }
      } catch (err) {
        console.warn(`Sheet write warning (${sheetType}):`, err?.message);
      }
      return res.json({
        status: "success",
        item: safeItem,
        result: sheetResult,
        message: "\u0110\xE3 l\u01B0u d\u1EEF li\u1EC7u th\xE0nh c\xF4ng tr\xEAn m\xE1y ch\u1EE7!"
      });
    } catch (error) {
      console.error(`Error in POST /api/data/${req.params.sheetType}:`, error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i server khi l\u01B0u d\u1EEF li\u1EC7u."
      });
    }
  });
  app.get("/api/users", requireAuth, requireRoles("admin"), async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    try {
      const myGasToken = getUserGasToken(req.authUser.user);
      if (myGasToken && !SERVER_GAS_KEY) {
        try {
          const gasUsersRes = await postToGoogleSheet(SERVER_GOOGLE_SHEET_URL, {
            action: "auth_get_users",
            token: myGasToken
          });
          if (gasUsersRes && gasUsersRes.status === "success" && Array.isArray(gasUsersRes.users)) {
            const safeUsers = gasUsersRes.users.map(sanitizeUserForClient);
            return res.json({
              status: "success",
              count: safeUsers.length,
              users: safeUsers
            });
          }
        } catch {
        }
      }
      const allUsers = await loadAuthoritativeUsers({ gasToken: myGasToken });
      return res.json({
        status: "success",
        count: allUsers.length,
        users: allUsers.map(sanitizeUserForClient)
      });
    } catch (error) {
      console.error("Error in GET /api/users:", error);
      return res.status(500).json({
        status: "error",
        message: error?.message || "L\u1ED7i m\xE1y ch\u1EE7 khi t\u1EA3i danh s\xE1ch t\xE0i kho\u1EA3n."
      });
    }
  });
  app.post("/api/users/sync-overlay", requireAuth, requireRoles("admin"), (req, res) => {
    const action = String(req.body?.action || "").trim().toLowerCase();
    if (action === "delete") {
      const username = String(req.body?.username || "").trim().toLowerCase();
      if (!username) {
        return res.status(400).json({ status: "error", message: "Thi\u1EBFu t\xEAn \u0111\u0103ng nh\u1EADp." });
      }
      serverAccountOverrides.set(username, { deleted: true });
      bumpTokenVersion(username);
      return res.json({ status: "success" });
    }
    if (action === "upsert") {
      const account = req.body?.account;
      const originalUsername = String(req.body?.originalUsername || "").trim().toLowerCase();
      if (!account || !account.user) {
        return res.status(400).json({ status: "error", message: "Thi\u1EBFu th\xF4ng tin t\xE0i kho\u1EA3n." });
      }
      const newKey = account.user.trim().toLowerCase();
      if (originalUsername && originalUsername !== newKey) {
        serverAccountOverrides.set(originalUsername, { deleted: true });
        bumpTokenVersion(originalUsername);
      }
      const existing = serverAccountOverrides.get(newKey)?.account;
      const passwordHash = account.password ? sha256HexServer(String(account.password)) : account.passwordHash || existing?.passwordHash;
      serverAccountOverrides.set(newKey, {
        account: {
          ...account,
          user: account.user.trim(),
          password: account.password || "",
          ...passwordHash ? { passwordHash } : {},
          updatedAt: (/* @__PURE__ */ new Date()).toISOString()
        }
      });
      if (account.password) {
        bumpTokenVersion(newKey);
      }
      return res.json({ status: "success" });
    }
    return res.status(400).json({ status: "error", message: "Action kh\xF4ng h\u1EE3p l\u1EC7." });
  });
  app.get("/api/sheets", requireAuth, requireRoles("admin", "admin2"), async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    try {
      const targetUrl = String(req.query.url || "").trim();
      const sheetName = String(req.query.sheet || "").trim();
      if (req.authUser?.role === "admin2" && (sheetName.toUpperCase() === "DANGNHAP" || sheetName.toUpperCase() === "USERS")) {
        return res.status(403).json({
          status: "error",
          message: "Admin C\u1EA5p 2 kh\xF4ng \u0111\u01B0\u1EE3c ph\xE9p \u0111\u1ECDc b\u1EA3ng t\xE0i kho\u1EA3n."
        });
      }
      if (!targetUrl || !isValidSheetUrl(targetUrl.split("?")[0])) {
        return res.status(400).json({
          status: "error",
          message: "C\u1EA7n cung c\u1EA5p URL Google Apps Script Web App h\u1EE3p l\u1EC7 (?url=...)"
        });
      }
      const myGasToken = getUserGasToken(req.authUser.user);
      const base = targetUrl.split("?")[0];
      let text = "";
      if (SERVER_GAS_KEY || myGasToken) {
        try {
          const postResp = await fetchWithTimeout(base, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(
              SERVER_GAS_KEY ? { action: "server_sheet_read", serverKey: SERVER_GAS_KEY, sheetName: sheetName || "DANGNHAP" } : { action: "auth_sheet_read", token: myGasToken, sheetName: sheetName || "DANGNHAP" }
            )
          });
          if (postResp.ok) {
            text = await postResp.text();
          }
        } catch {
          text = "";
        }
      }
      if (!text) {
        let fetchUrl = targetUrl;
        if (sheetName) {
          fetchUrl += (fetchUrl.includes("?") ? "&" : "?") + `sheet=${encodeURIComponent(sheetName)}`;
        }
        const response = await fetchWithTimeout(fetchUrl, {
          method: "GET",
          headers: { Accept: "application/json, text/plain, */*" }
        });
        if (!response.ok) {
          return res.status(response.status).json({
            status: "error",
            message: `L\u1ED7i k\u1EBFt n\u1ED1i t\u1EEB Google Sheet Web App: HTTP ${response.status}`
          });
        }
        text = await response.text();
      }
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
  app.post("/api/sheets/write", requireAuth, requireRoles("admin", "admin2"), async (req, res) => {
    try {
      const { url, ...otherBody } = req.body || {};
      if (!url || typeof url !== "string" || !isValidSheetUrl(url.split("?")[0])) {
        return res.status(400).json({
          status: "error",
          message: "C\u1EA7n cung c\u1EA5p API URL Google Sheet h\u1EE3p l\u1EC7"
        });
      }
      const sheetName = String(req.body?.sheetName || "").trim().toUpperCase();
      const rawAction = String(req.body?.action || "write").trim().toLowerCase();
      if (req.authUser?.role === "admin2" && (sheetName === "DANGNHAP" || sheetName === "USERS" || rawAction === "update_password")) {
        return res.status(403).json({
          status: "error",
          message: "Admin C\u1EA5p 2 kh\xF4ng \u0111\u01B0\u1EE3c ph\xE9p ch\u1EC9nh s\u1EEDa b\u1EA3ng t\xE0i kho\u1EA3n ho\u1EB7c m\u1EADt kh\u1EA9u."
        });
      }
      const safeOtherBody = { ...otherBody };
      delete safeOtherBody.token;
      delete safeOtherBody.serverKey;
      delete safeOtherBody.action;
      delete safeOtherBody.subAction;
      const myGasToken = getUserGasToken(req.authUser.user);
      const payload = myGasToken && !SERVER_GAS_KEY ? {
        ...safeOtherBody,
        action: "auth_sheet_write",
        subAction: rawAction,
        token: myGasToken,
        sheetName: req.body.sheetName || "DANGNHAP",
        rowData: req.body.rowData || [],
        rowIndex: req.body.rowIndex !== void 0 ? req.body.rowIndex : -1,
        rowId: req.body.rowId || "",
        items: req.body.items || [],
        timestamp: (/* @__PURE__ */ new Date()).toISOString()
      } : {
        ...safeOtherBody,
        sheetName: req.body.sheetName || "DANGNHAP",
        action: rawAction,
        rowData: req.body.rowData || [],
        rowIndex: req.body.rowIndex !== void 0 ? req.body.rowIndex : -1,
        rowId: req.body.rowId || "",
        items: req.body.items || [],
        timestamp: (/* @__PURE__ */ new Date()).toISOString()
      };
      const responseData = await postToGoogleSheet(url.trim(), payload);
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
  app.get("/api/firebase/rtdb", async (req, res) => {
    try {
      const node = String(req.query.node || "").trim().replace(/^\/+|\/+$/g, "");
      if (node.includes("..")) {
        return res.status(400).json({ status: "error", message: "Node kh\xF4ng h\u1EE3p l\u1EC7." });
      }
      if (!isPublicFirebaseNode(node)) {
        const token = extractBearerToken(req);
        const claims = token ? verifyAuthToken(token) : null;
        if (!claims) {
          return res.status(401).json({ status: "error", message: "Y\xEAu c\u1EA7u \u0111\u0103ng nh\u1EADp." });
        }
        if (claims.role !== "admin") {
          return res.status(403).json({ status: "error", message: "Ch\u1EC9 Admin T\u1ED5ng \u0111\u01B0\u1EE3c ph\xE9p \u0111\u1ECDc node n\xE0y." });
        }
      }
      const targetUrl = normalizeFirebaseRtdbEndpoint(
        SERVER_RTDB_URL,
        node || SERVER_RTDB_NODE,
        SERVER_FIREBASE_AUTH_TOKEN
      );
      if (!targetUrl) {
        return res.status(400).json({
          status: "error",
          message: "URL Firebase Realtime Database kh\xF4ng h\u1EE3p l\u1EC7 (c\u1EA7n d\u1EA1ng https://*.firebaseio.com/...)"
        });
      }
      const response = await fetchWithTimeout(targetUrl, {
        method: "GET",
        headers: { Accept: "application/json" }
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
  app.post("/api/firebase/rtdb", requireAuth, requireRoles("admin"), async (req, res) => {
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
      const response = await fetchWithTimeout(targetUrl, fetchOptions);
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
