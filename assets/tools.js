/* tools.js —— 五个落地页共用的纯函数（浏览器 window.Tools / Node module.exports）
 * 全部在本地内存里算，不发任何网络请求。 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Tools = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // ---------------- CSV ----------------
  function parseCSV(text) {
    text = String(text).replace(/^\uFEFF/, "");
    var rows = [], row = [], cell = "", i = 0, q = false, ch;
    while (i < text.length) {
      ch = text[i];
      if (q) {
        if (ch === '"') {
          if (text[i + 1] === '"') { cell += '"'; i += 2; continue; }
          q = false; i++; continue;
        }
        cell += ch; i++; continue;
      }
      if (ch === '"') { q = true; i++; continue; }
      if (ch === ",") { row.push(cell); cell = ""; i++; continue; }
      if (ch === "\r") { i++; continue; }
      if (ch === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; i++; continue; }
      cell += ch; i++;
    }
    if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
    rows = rows.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ""; }); });
    if (!rows.length) return { header: [], rows: [] };
    var header = rows[0].map(function (h) { return String(h == null ? "" : h).trim(); });
    return { header: header, rows: rows.slice(1).map(function (r) {
      var out = r.slice(0, header.length);
      while (out.length < header.length) out.push("");
      return out;
    }) };
  }

  function csvCell(v) {
    var s = v == null ? "" : String(v);
    return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  function toCSV(header, rows) {
    var lines = [header.map(csvCell).join(",")];
    rows.forEach(function (r) { lines.push(r.map(csvCell).join(",")); });
    return "\uFEFF" + lines.join("\r\n");
  }

  // ---------------- 清洗基元 ----------------
  function toHalfWidth(s) {
    var out = "";
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c === 0x3000) out += " ";
      else if (c >= 0xff01 && c <= 0xff5e) out += String.fromCharCode(c - 0xfee0);
      else out += s[i];
    }
    return out;
  }

  function normKey(v) {
    if (v == null) return "";
    return toHalfWidth(String(v).replace(/\u3000/g, " ")).trim().replace(/\s+/g, " ").toUpperCase();
  }

  function toNum(v) {
    if (v == null || v === "") return null;
    if (typeof v === "number") return isFinite(v) ? v : null;
    var s = toHalfWidth(String(v)).replace(/[\s,]/g, "");
    s = s.replace(/[¥￥$元人民币RMBrmb]/g, "").trim();
    if (!s) return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }

  function isBlankRow(r) {
    return !r || !r.some(function (c) { return c != null && String(c).trim() !== ""; });
  }

  // ---------------- ① merge ----------------
  function mergeTables(tables, opt) {
    opt = opt || {};
    var columns = [], perFile = [];
    tables.forEach(function (t) {
      var header = t.header, rows = t.rows;
      header.forEach(function (h) { if (columns.indexOf(h) === -1) columns.push(h); });
      perFile.push({ name: t.name, header: header, rows: rows });
    });
    var out = [];
    perFile.forEach(function (t) {
      var idx = {}; t.header.forEach(function (h, i) { idx[h] = i; });
      t.rows.forEach(function (r) {
        if (isBlankRow(r)) return;
        var line = columns.map(function (c) {
          var i = idx.hasOwnProperty(c) ? idx[c] : -1;
          return i >= 0 && i < r.length ? r[i] : "";
        });
        line.push(t.name);
        out.push(line);
      });
    });
    var header = columns.concat(["来源文件"]);
    var inputRows = perFile.reduce(function (s, t) { return s + t.rows.filter(function (r) { return !isBlankRow(r); }).length; }, 0);
    var deduped = 0;
    if (opt.dedupeOn) {
      var keys = String(opt.dedupeOn).split(",").map(function (s) { return s.trim(); }).filter(Boolean);
      var kidx = keys.map(function (k) { return header.indexOf(k); }).filter(function (i) { return i >= 0; });
      var seen = {}, kept = [];
      out.forEach(function (r) {
        var sig = kidx.map(function (i) { return normKey(r[i]); }).join("\u0001");
        if (seen[sig]) { deduped++; return; }
        seen[sig] = 1; kept.push(r);
      });
      out = kept;
    }
    return {
      header: header, rows: out,
      stats: { files: tables.length, inputRows: inputRows, outputRows: out.length, columns: header.length, deduped: deduped, perFile: perFile.map(function (t) { return { name: t.name, rows: t.rows.filter(function (r) { return !isBlankRow(r); }).length }; }) }
    };
  }

  // ---------------- ② dedupe ----------------
  function dedupe(header, rows, keys) {
    var kidx;
    if (keys && keys.length) {
      kidx = keys.map(function (k) { return header.indexOf(k); }).filter(function (i) { return i >= 0; });
      if (!kidx.length) throw new Error("找不到判重列：" + keys.join(","));
    } else {
      kidx = header.map(function (_, i) { return i; });
    }
    var seen = {}, kept = [], dup = [];
    rows.forEach(function (r, n) {
      if (isBlankRow(r)) return;
      var sig = kidx.map(function (i) { return normKey(r[i]); }).join("\u0001");
      if (seen.hasOwnProperty(sig)) { dup.push(r.concat([n + 2, seen[sig]])); return; }
      seen[sig] = n + 2; kept.push(r.slice());
    });
    return {
      header: header, kept: kept, dup: dup,
      dupHeader: header.concat(["重复行号", "首次出现行号"]),
      stats: { input: rows.filter(function (r) { return !isBlankRow(r); }).length, output: kept.length, removed: dup.length, keys: keys && keys.length ? keys.join(",") : "全部列" }
    };
  }

  // ---------------- ③ recon ----------------
  function recon(left, right, key, amount, tol) {
    tol = typeof tol === "number" ? tol : 0.01;
    if (left.header.indexOf(key) < 0) throw new Error("左表没有「" + key + "」列");
    if (right.header.indexOf(key) < 0) throw new Error("右表没有「" + key + "」列");
    if (left.header.indexOf(amount) < 0) throw new Error("左表没有「" + amount + "」列");
    if (right.header.indexOf(amount) < 0) throw new Error("右表没有「" + amount + "」列");
    function build(t) {
      var ki = t.header.indexOf(key), ai = t.header.indexOf(amount), d = {};
      t.rows.forEach(function (r) {
        var k = normKey(r[ki]); if (!k) return;
        var v = toNum(r[ai]); if (v == null) v = 0;
        if (d[k]) { d[k][0] += v; d[k][1]++; } else d[k] = [v, 1];
      });
      return d;
    }
    var L = build(left), R = build(right);
    var allKeys = Object.keys(L).concat(Object.keys(R)).filter(function (k, i, a) { return a.indexOf(k) === i; }).sort();
    var rows = [], counts = { "一致": 0, "金额不符": 0, "仅左侧有": 0, "仅右侧有": 0 };
    allKeys.forEach(function (k) {
      if (L[k] && R[k]) {
        var d = Math.round((L[k][0] - R[k][0]) * 100) / 100;
        if (Math.abs(d) <= tol) { counts["一致"]++; rows.push([k, "一致", r2(L[k][0]), r2(R[k][0]), 0]); }
        else { counts["金额不符"]++; rows.push([k, "金额不符", r2(L[k][0]), r2(R[k][0]), d]); }
      } else if (L[k]) { counts["仅左侧有"]++; rows.push([k, "仅左侧有", r2(L[k][0]), "—", "—"]); }
      else { counts["仅右侧有"]++; rows.push([k, "仅右侧有", "—", r2(R[k][0]), "—"]); }
    });
    function r2(x) { return Math.round(x * 100) / 100; }
    return { header: [key, "差异类型", "左侧" + amount, "右侧" + amount, "差额(左-右)"], rows: rows, counts: counts, stats: { leftKeys: Object.keys(L).length, rightKeys: Object.keys(R).length, diffRows: rows.length } };
  }

  // ---------------- ④ clean ----------------
  function clean(header, rows, opt) {
    opt = opt || {};
    var full2half = opt.fullToHalf !== false;
    var collapse = opt.collapseSpaces !== false;
    var dropBlank = opt.dropBlankRows !== false;
    var numCols = (opt.numCols || []).map(function (k) { return header.indexOf(k); }).filter(function (i) { return i >= 0; });
    function fix(v) {
      if (v == null) return "";
      var s = String(v);
      if (full2half) s = toHalfWidth(s);
      s = s.replace(/^[\s\u3000]+|[\s\u3000]+$/g, "");
      if (collapse) s = s.replace(/[\s\u3000]{2,}/g, " ");
      return s;
    }
    var out = [], dropped = 0, cellFixed = 0;
    rows.forEach(function (r) {
      if (dropBlank && isBlankRow(r)) { dropped++; return; }
      var line = r.map(function (v) { var f = fix(v); if (f !== (v == null ? "" : String(v))) cellFixed++; return f; });
      numCols.forEach(function (ci) { var n = toNum(line[ci]); if (n != null) line[ci] = n; });
      out.push(line);
    });
    // 去掉全空列
    var keepCols = [], colDropped = [];
    header.forEach(function (h, i) {
      var any = out.some(function (r) { return r[i] != null && String(r[i]).trim() !== ""; });
      if (any || (h && String(h).trim() !== "")) keepCols.push(i); else colDropped.push(h || ("列" + (i + 1)));
    });
    var header2 = keepCols.map(function (i) { return header[i]; });
    var rows2 = out.map(function (r) { return keepCols.map(function (i) { return r[i]; }); });
    return { header: header2, rows: rows2, stats: { input: rows.length, output: rows2.length, blankRowsDropped: dropped, cellsNormalized: cellFixed, emptyColsDropped: colDropped.length } };
  }

  // ---------------- ⑤ mask ----------------
  var RE_ID = /(^|\D)(\d{17}[\dXx])(?=\D|$)/;
  var RE_PHONE = /(^|\D)(1[3-9]\d{9})(?=\D|$)/;

  function maskId(s) { return s.length !== 18 ? s : s.slice(0, 6) + "********" + s.slice(14); }
  function maskPhone(s) { return s.length !== 11 ? s : s.slice(0, 3) + "****" + s.slice(7); }

  function detectMaskColumns(header, rows) {
    var res = [];
    header.forEach(function (h, ci) {
      var idHits = 0, phHits = 0, nonEmpty = 0;
      rows.forEach(function (r) {
        var v = toHalfWidth(String(r[ci] == null ? "" : r[ci])).trim();
        if (!v) return;
        nonEmpty++;
        if (RE_ID.test(v)) idHits++;
        else if (RE_PHONE.test(v)) phHits++;
      });
      if (idHits > 0 && idHits >= phHits) res.push({ index: ci, name: h, type: "身份证", hits: idHits, nonEmpty: nonEmpty });
      else if (phHits > 0) res.push({ index: ci, name: h, type: "手机号", hits: phHits, nonEmpty: nonEmpty });
    });
    return res;
  }

  function maskRows(header, rows, columns) {
    var cols = columns || detectMaskColumns(header, rows).map(function (c) { return c.index; });
    var masked = 0, per = {};
    var out = rows.map(function (r) {
      return r.map(function (v, ci) {
        if (cols.indexOf(ci) === -1) return v;
        var s = toHalfWidth(String(v == null ? "" : v)).trim();
        if (!s) return v;
        var nv = s;
        if (RE_ID.test(s)) { nv = s.replace(RE_ID, function (m, p1, id) { return p1 + maskId(id); }); }
        else if (RE_PHONE.test(s)) { nv = s.replace(RE_PHONE, function (m, p1, ph) { return p1 + maskPhone(ph); }); }
        if (nv !== s) { masked++; per[header[ci]] = (per[header[ci]] || 0) + 1; }
        return nv;
      });
    });
    return { header: header, rows: out, stats: { masked: masked, columns: cols.map(function (i) { return header[i]; }), per: per } };
  }

  // 自由文本脱敏（用于「粘贴一段文字」模式）
  function maskText(text) {
    var n = 0;
    var out = String(text).replace(/(\d{17}[\dXx])/g, function (m) { n++; return maskId(m); })
                         .replace(/(1[3-9]\d{9})/g, function (m) { n++; return maskPhone(m); });
    return { text: out, count: n };
  }

  return {
    parseCSV: parseCSV, toCSV: toCSV, normKey: normKey, toNum: toNum, toHalfWidth: toHalfWidth,
    isBlankRow: isBlankRow,
    mergeTables: mergeTables, dedupe: dedupe, recon: recon, clean: clean,
    detectMaskColumns: detectMaskColumns, maskRows: maskRows, maskText: maskText
  };
});
