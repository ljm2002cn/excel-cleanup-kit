/* ui.js —— 页面共用：读文件 / 下载 / 预览表格。全部本地，不联网。 */
(function () {
  "use strict";

  function readFile(file) {
    return new Promise(function (resolve, reject) {
      var name = file.name || "table";
      var ext = (name.split(".").pop() || "").toLowerCase();
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error("读文件失败：" + name)); };
      if (ext === "csv" || ext === "txt" || ext === "tsv") {
        reader.onload = function () {
          var text = String(reader.result || "");
          if (ext === "tsv") text = text.replace(/\t/g, ",");
          var t = Tools.parseCSV(text);
          t.name = name; resolve(t);
        };
        reader.readAsText(file, "utf-8");
      } else if (ext === "xlsx" || ext === "xls" || ext === "xlsm") {
        reader.onload = function () {
          try {
            var data = new Uint8Array(reader.result);
            var wb = XLSX.read(data, { type: "array" });
            var ws = wb.Sheets[wb.SheetNames[0]];
            var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
            aoa = aoa.filter(function (r) { return r.some(function (c) { return c !== "" && c != null; }); });
            if (!aoa.length) { resolve({ header: [], rows: [], name: name }); return; }
            var header = aoa[0].map(function (h) { return String(h == null ? "" : h).trim(); });
            var rows = aoa.slice(1).map(function (r) {
              var o = r.slice(0, header.length);
              while (o.length < header.length) o.push("");
              return o;
            });
            resolve({ header: header, rows: rows, name: name });
          } catch (e) { reject(new Error("无法解析 Excel：" + name + "（" + e.message + "）")); }
        };
        reader.readAsArrayBuffer(file);
      } else {
        reject(new Error("不支持的文件类型：." + ext + "（支持 xlsx / xls / csv）"));
      }
    });
  }

  function downloadXLSX(header, rows, filename, sheetName, extraSheets) {
    var wb = XLSX.utils.book_new();
    var aoa = [header].concat(rows);
    var ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = header.map(function (h, i) {
      var w = String(h).length * 2 + 4;
      rows.slice(0, 200).forEach(function (r) { var l = String(r[i] == null ? "" : r[i]).length * 1.6 + 2; if (l > w) w = l; });
      return { wch: Math.max(8, Math.min(42, w)) };
    });
    XLSX.utils.book_append_sheet(wb, ws, (sheetName || "结果").slice(0, 30));
    (extraSheets || []).forEach(function (s) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([s.header].concat(s.rows)), s.name.slice(0, 30));
    });
    XLSX.writeFile(wb, filename);
  }

  function downloadCSV(header, rows, filename) {
    var blob = new Blob([Tools.toCSV(header, rows)], { type: "text/csv;charset=utf-8" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }

  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }

  function renderTable(container, header, rows, opts) {
    opts = opts || {};
    var max = opts.max || 50;
    var markCol = opts.markCol; // function(row) -> "" | cssClass
    var h = "<table class='pv'><thead><tr>" + header.map(function (x) { return "<th>" + esc(x) + "</th>"; }).join("") + "</tr></thead><tbody>";
    rows.slice(0, max).forEach(function (r) {
      var cls = markCol ? markCol(r) : "";
      h += "<tr" + (cls ? " class='" + cls + "'" : "") + ">" + header.map(function (_, i) { return "<td>" + esc(r[i]) + "</td>"; }).join("") + "</tr>";
    });
    h += "</tbody></table>";
    if (rows.length > max) h += "<p class='more'>仅预览前 " + max + " 行，共 " + rows.length + " 行；下载的完整文件包含全部。</p>";
    container.innerHTML = h;
  }

  function showErr(el, msg) { el.className = "msg err"; el.textContent = "⚠ " + msg; el.style.display = "block"; }
  function showOK(el, msg) { el.className = "msg ok"; el.textContent = "✓ " + msg; el.style.display = "block"; }

  window.UI = { readFile: readFile, downloadXLSX: downloadXLSX, downloadCSV: downloadCSV, renderTable: renderTable, esc: esc, showErr: showErr, showOK: showOK };
})();
