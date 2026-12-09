/* 非油盘点在线网页 · 交互层 */
(function () {
  "use strict";
  var C = window.PDCore;
  var DATA = window.PANDIAN_DATA;
  var $ = function (id) { return document.getElementById(id); };

  var S = {
    site: DATA.sites[0].short,
    startDate: "2026-11-26",
    endDate: "",
    files: { open: [], flow: [], pur: [] },
    parsed: { opening: {}, flowRows: [], purRows: [], flowMaxDate: "" },
    rows: [],          // 计算结果
    sum: null,
    actual: {},        // 用户录入的实盘 {barcode:qty}
    openingEdit: {},   // 用户覆盖的期初 {barcode:qty}
    errFlag: {},       // 手工勾选为「有误差」的行 {barcode:true} → 打印标红
    onlineOpening: null, // 金山在线表同步来的期初 {站点:{条码:数量}}
    onlineMeta: null,    // {generatedAt, source}
    page: 0,
    pageSize: 200
  };

  function status(msg, type) {
    var el = $("status");
    el.textContent = msg;
    el.className = "status show " + (type || "ok");
  }
  function hideStatus() { $("status").className = "status"; }

  function siteMeta(short) { return DATA.sites.find(function (s) { return s.short === short; }); }

  // ---------- 初始化站点下拉 ----------
  function initSites() {
    var sel = $("site");
    var groups = {};
    DATA.sites.forEach(function (s) { (groups[s.line] = groups[s.line] || []).push(s); });
    Object.keys(groups).forEach(function (line) {
      var og = document.createElement("optgroup");
      og.label = line + "线";
      groups[line].forEach(function (s) {
        var o = document.createElement("option");
        o.value = s.short;
        o.textContent = s.short + "（" + s.n + " SKU）";
        og.appendChild(o);
      });
      sel.appendChild(og);
    });
    sel.value = S.site;
    updateSiteInfo();
  }
  function updateSiteInfo() {
    var m = siteMeta(S.site);
    $("siteInfo").innerHTML = m ? ("线路：<b>" + m.line + "</b>　全称：" + m.full) : "";
  }

  // ---------- 上传绑定 ----------
  function bindDrop(dropId, inputId, key, label) {
    var drop = $(dropId), input = $(inputId);
    drop.addEventListener("click", function () { input.click(); });
    drop.addEventListener("dragover", function (e) { e.preventDefault(); drop.classList.add("over"); });
    drop.addEventListener("dragleave", function () { drop.classList.remove("over"); });
    drop.addEventListener("drop", function (e) {
      e.preventDefault(); drop.classList.remove("over");
      addFiles(e.dataTransfer.files, key, label);
    });
    input.addEventListener("change", function () {
      addFiles(input.files, key, label);
      input.value = "";
    });
  }
  function addFiles(fileList, key, label) {
    var arr = Array.prototype.slice.call(fileList);
    arr.forEach(function (f) {
      if (!/\.(xlsx|xls)$/i.test(f.name)) { status("只支持 .xlsx / .xls 文件", "err"); return; }
      S.files[key].push(f);
    });
    renderFileList(key);
    hideStatus();
  }
  function renderFileList(key) {
    var ids = { open: "fOpen", flow: "fFlow", pur: "fPur" };
    var drops = { open: "dropOpen", flow: "dropFlow", pur: "dropPur" };
    var el = $(ids[key]);
    el.textContent = S.files[key].map(function (f) { return f.name; }).join("、");
    $(drops[key]).classList.toggle("has", S.files[key].length > 0);
  }

  function readWorkbook(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function (e) {
        try {
          var wb = XLSX.read(new Uint8Array(e.target.result), { type: "array", cellDates: true });
          resolve(wb);
        } catch (err) { reject(err); }
      };
      reader.onerror = reject;
      reader.readAsArrayBuffer(file);
    });
  }

  // ---------- 核心：计算 ----------
  async function calc() {
    try {
      status("正在解析数据…");
      var sites = DATA.sites;

      // 1) 期初：上传表 > 金山在线同步数据 > 空
      var opening = {};
      var openSrc = "未录入";
      if (S.files.open.length) {
        var wb = await readWorkbook(S.files.open[0]);
        var sheet = wb.SheetNames.find(function (n) { return n.indexOf(S.site) >= 0; });
        if (!sheet) sheet = wb.SheetNames.find(function (n) { return n !== "总表" && n !== "填表说明"; });
        if (sheet) {
          opening = C.parseOpeningSheet(wb.Sheets[sheet], XLSX, S.site);
          openSrc = "上传表 " + S.files.open[0].name;
        }
      } else if (S.onlineOpening) {
        opening = Object.assign({}, S.onlineOpening[S.site] || {});
        openSrc = "金山在线表" + (S.onlineMeta && S.onlineMeta.generatedAt ? "（" + S.onlineMeta.generatedAt + "）" : "");
      }
      S.openSrc = openSrc;
      // 用户手工覆盖优先（键：站点|条码）
      Object.keys(S.openingEdit).forEach(function (k) {
        var p = k.indexOf("|");
        if (p > 0 && k.slice(0, p) === S.site) opening[k.slice(p + 1)] = S.openingEdit[k];
      });

      // 2) 流水
      var flowSheets = [];
      for (var i = 0; i < S.files.flow.length; i++) {
        var wbf = await readWorkbook(S.files.flow[i]);
        wbf.SheetNames.forEach(function (n) { flowSheets.push(wbf.Sheets[n]); });
      }
      var flowRows = C.parseFlowSheets(flowSheets, XLSX, sites);
      var flowMax = C.maxDate(flowRows);
      var endDate = S.endDate || flowMax;
      // RC-3 去重 + 财务月区间 + 当前站
      var salesAll = C.dedupRC3(flowRows);
      var sales = C.filterRange(salesAll, S.startDate, endDate).filter(function (x) { return x.site === S.site; });

      // 3) 购进
      var purSheets = [];
      for (var j = 0; j < S.files.pur.length; j++) {
        var wbp = await readWorkbook(S.files.pur[j]);
        wbp.SheetNames.forEach(function (n) { purSheets.push(wbp.Sheets[n]); });
      }
      var purRows = C.parsePurchaseSheets(purSheets, XLSX, sites);
      var purchase = C.filterRange(purRows, S.startDate, endDate).filter(function (x) { return !x.site || x.site === S.site; });

      // 4) 主数据（当前站）
      var skuArr = DATA.sku[S.site] || [];
      var master = {};
      skuArr.forEach(function (x) { master[x[0]] = { cat: x[1], name: x[2], spec: x[3], cost: x[4] }; });

      // 保存解析态
      S.parsed = { opening: opening, flowRows: flowRows, purRows: purRows, flowMaxDate: flowMax };
      S.endDate = endDate;
      $("endDate").value = endDate;

      // 5) 计算
      // 实盘按站点隔离（键：站点|条码），避免切换站点时串数
      var actualForSite = {};
      Object.keys(S.actual).forEach(function (k) {
        var p = k.indexOf("|");
        if (p > 0 && k.slice(0, p) === S.site) actualForSite[k.slice(p + 1)] = S.actual[k];
      });
      S.rows = C.computeStock(master, opening, purchase, sales, actualForSite);
      // 盘点作业表：实盘栏默认带出理论库存数（账面应盘数）→ 默认「无误差」
      // 现场核对发现不符时，手工勾选该行标红并改成实际数量
      S.rows.forEach(function (r) {
        if (r.actual == null) {
          r.actual = r.theory;
          S.actual[S.site + "|" + r.barcode] = r.theory;
        }
        r.diff = C.round(r.actual - r.theory, 0);
        r.diffAmt = C.round(r.diff * r.cost, 2);
      });
      S.sum = C.summarize(S.rows);
      S.page = 0;
      renderSummary();
      renderTable();
      var errN = S.rows.filter(function (r) { return !!S.errFlag[r.barcode] || r.diff !== 0; }).length;
      status("计算完成：SKU " + S.sum.sku + " · 期初来源 " + S.openSrc + " · 出表日 " + endDate + " · 流水原始 " + flowRows.length + " 行（去重后 " + salesAll.length + " 行）" + (errN ? " · 有误差 " + errN + " 项" : " · 默认无误差"), "ok");
    } catch (err) {
      console.error(err);
      status("计算失败：" + err.message, "err");
    }
  }

  function renderSummary() {
    var s = S.sum;
    var items = [
      ["SKU 品项数", s.sku, ""],
      ["期初库存合计", s.opening, ""],
      ["购进合计", s.purchase, ""],
      ["销售合计", s.sales, ""],
      ["理论库存合计", s.theory, "hl"],
      ["实盘合计", s.actual, ""],
      ["数量差异合计", s.diff, "df"],
      ["差异金额合计(元)", s.diffAmt.toFixed(2), "df"]
    ];
    $("sumBox").innerHTML = items.map(function (x) {
      return '<div class="sum ' + x[2] + '"><div class="k">' + x[0] + '</div><div class="v">' + x[1] + '</div></div>';
    }).join("");
    $("cntBadge").textContent = S.sum.sku + " 个 SKU · 期初/实盘已录 " + s.actualFilled;
  }

  function renderTable() {
    var wrap = $("tblwrap");
    if (!S.rows.length) { wrap.innerHTML = '<div class="empty">无数据</div>'; $("nav").innerHTML = ""; return; }
    var total = S.rows.length, pages = Math.ceil(total / S.pageSize);
    var start = S.page * S.pageSize, slice = S.rows.slice(start, start + S.pageSize);
    var html = '<table><thead><tr>' +
      ['误差','序号','分类','品名','条码','规格','成本','期初','购进','销售','理论库存','实盘','差异','差异金额','备注']
        .map(function (h) { return '<th>' + h + '</th>'; }).join('') + '</tr></thead><tbody>';
    slice.forEach(function (r, i) {
      var idx = start + i + 1;
      var dcls = r.diff == null ? '' : (r.diff < 0 ? 'neg' : (r.diff > 0 ? 'pos' : ''));
      var err = !!S.errFlag[r.barcode] || (r.diff != null && r.diff !== 0);
      html += '<tr class="' + (err ? 'row-err' : '') + '">' +
        '<td class="errcell"><input type="checkbox" class="errflag" data-b="' + esc(r.barcode) + '" ' + (S.errFlag[r.barcode] ? 'checked' : '') + ' title="勾选＝本行有误差，打印时标红"></td>' +
        '<td>' + idx + '</td>' +
        '<td class="txt">' + esc(r.cat) + '</td>' +
        '<td class="txt">' + esc(r.name) + '</td>' +
        '<td>' + esc(r.barcode) + '</td>' +
        '<td>' + esc(r.spec) + '</td>' +
        '<td>' + r.cost.toFixed(2) + '</td>' +
        '<td class="in"><input class="cell" type="number" min="0" step="1" data-k="open" data-b="' + esc(r.barcode) + '" value="' + r.opening + '"></td>' +
        '<td class="calc">' + r.purchase + '</td>' +
        '<td class="calc">' + r.sales + '</td>' +
        '<td class="calc"><b>' + r.theory + '</b></td>' +
        '<td class="in"><input class="cell" type="number" min="0" step="1" data-k="act" data-b="' + esc(r.barcode) + '" value="' + (r.actual == null ? '' : r.actual) + '" placeholder="实盘"></td>' +
        '<td class="' + dcls + '">' + (r.diff == null ? '—' : r.diff) + '</td>' +
        '<td class="' + dcls + '">' + (r.diffAmt == null ? '—' : r.diffAmt.toFixed(2)) + '</td>' +
        '<td></td></tr>';
    });
    html += '</tbody></table>';
    wrap.innerHTML = html;

    // 更新某行的标红状态（勾选 OR 差异≠0）
    function refreshRowFlag(tr, row) {
      var err = !!S.errFlag[row.barcode] || (row.diff != null && row.diff !== 0);
      tr.classList.toggle("row-err", err);
      var cb = tr.querySelector("input.errflag");
      if (cb) cb.checked = !!S.errFlag[row.barcode];
    }

    // 绑定「误差」勾选框
    wrap.querySelectorAll("input.errflag").forEach(function (cb) {
      cb.addEventListener("change", function () {
        var b = this.getAttribute("data-b");
        if (this.checked) S.errFlag[b] = true; else delete S.errFlag[b];
        var tr = this.closest("tr");
        var row = S.rows.find(function (x) { return x.barcode === b; });
        if (row) refreshRowFlag(tr, row);
      });
    });

    // 绑定输入变更
    wrap.querySelectorAll("input.cell").forEach(function (inp) {
      inp.addEventListener("change", function () {
        var b = this.getAttribute("data-b"), k = this.getAttribute("data-k");
        var v = this.value === "" ? "" : C.num(this.value);
        var skey = S.site + "|" + b;
        if (k === "act") S.actual[skey] = v; else S.openingEdit[skey] = v;
        // 只重算当前行，避免整表刷新
        var row = S.rows.find(function (x) { return x.barcode === b; });
        if (row) {
          if (k === "open") row.opening = v === "" ? 0 : v; else row.actual = v;
          row.theory = row.opening + row.purchase - row.sales;
          row.diff = row.actual == null || row.actual === "" ? null : row.actual - row.theory;
          row.diffAmt = row.diff == null ? null : C.round(row.diff * row.cost, 2);
          S.sum = C.summarize(S.rows);
          renderSummary();
          var tr = this.closest("tr");
          tr.children[10].innerHTML = '<b>' + row.theory + '</b>';
          tr.children[12].textContent = row.diff == null ? '—' : row.diff;
          tr.children[12].className = row.diff == null ? '' : (row.diff < 0 ? 'neg' : 'pos');
          tr.children[13].textContent = row.diffAmt == null ? '—' : row.diffAmt.toFixed(2);
          tr.children[13].className = tr.children[12].className;
          refreshRowFlag(tr, row);
        }
      });
    });

    // 分页
    $("nav").innerHTML = '第 ' + (S.page + 1) + ' / ' + pages + ' 页（共 ' + total + ' 条）　' +
      '<button class="btn ghost sm" id="prev" ' + (S.page === 0 ? 'disabled' : '') + '>上一页</button> ' +
      '<button class="btn ghost sm" id="next" ' + (S.page >= pages - 1 ? 'disabled' : '') + '>下一页</button>';
    var pv = $("prev"), nx = $("next");
    if (pv) pv.onclick = function () { if (S.page > 0) { S.page--; renderTable(); } };
    if (nx) nx.onclick = function () { if (S.page < pages - 1) { S.page++; renderTable(); } };
  }

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c];
    });
  }

  // ---------- 打印 & 导出：统一走 v5 模板 ----------
  function tplCtx() {
    return {
      site: siteMeta(S.site) || { short: S.site, full: S.site, line: "" },
      startDate: S.startDate, endDate: S.endDate,
      rows: S.rows, sum: S.sum, errFlag: S.errFlag
    };
  }
  function buildPrint() {
    if (!S.rows.length) { status("请先计算理论库存", "err"); return false; }
    $("printArea").innerHTML = window.PDTemplate.buildPrintHTML(tplCtx());
    return true;
  }

  // ---------- 导出 Excel（v5 模板样式）----------
  function exportExcel() {
    if (!S.rows.length) { status("请先计算理论库存", "err"); return; }
    try {
      var wb = window.PDTemplate.buildWorkbook(tplCtx(), XLSX);
      XLSX.writeFile(wb, "非油年度盘点表_" + S.site + "_" + S.endDate + ".xlsx");
      status("已导出 v5 模板格式 Excel（盘点主表 + 明细附表）", "ok");
    } catch (e) {
      console.error(e);
      status("导出失败：" + e.message, "err");
    }
  }

  function reset() {
    S.files = { open: [], flow: [], pur: [] };
    S.parsed = { opening: {}, flowRows: [], purRows: [], flowMaxDate: "" };
    S.rows = []; S.sum = null; S.actual = {}; S.openingEdit = {}; S.errFlag = {}; S.endDate = ""; S.page = 0;
    renderFileList("open"); renderFileList("flow"); renderFileList("pur");
    $("endDate").value = ""; $("sumBox").innerHTML = "";
    $("cntBadge").textContent = "尚未计算";
    $("tblwrap").innerHTML = '<div class="empty">上传数据并点击「计算理论库存」后显示</div>';
    $("nav").innerHTML = "";
    hideStatus();
  }

  // ---------- 自动加载金山在线期初数据 ----------
  function loadOnlineOpening() {
    if (typeof fetch !== "function") return Promise.resolve(); // 老环境无 fetch：静默降级
    return fetch("./opening.json?t=" + Date.now(), { cache: "no-store" })
      .then(function (r) { if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function (j) {
        if (j && j.sites) {
          S.onlineOpening = j.sites;
          S.onlineMeta = { generatedAt: j.generatedAt, source: j.source };
          var n = Object.keys(j.sites[S.site] || {}).length;
          var badge = $("openBadge");
          if (badge) {
            badge.textContent = "在线期初已同步：" + (j.generatedAt || "") + " · 本站在线 " + n + " 项";
            badge.style.display = "block";
          }
        }
      })
      .catch(function () { /* 无 opening.json 时静默降级为手动上传 */ });
  }

  // ---------- 事件 ----------
  initSites();
  loadOnlineOpening();
  bindDrop("dropOpen", "inOpen", "open", "期初");
  bindDrop("dropFlow", "inFlow", "flow", "流水");
  bindDrop("dropPur", "inPur", "pur", "购进");
  $("site").addEventListener("change", function () {
    S.site = this.value; S.page = 0; updateSiteInfo();
    if (S.rows.length) calc();   // 已有数据时按新站重算
  });
  $("startDate").addEventListener("change", function () { S.startDate = this.value; if (S.rows.length) calc(); });
  $("endDate").addEventListener("change", function () { S.endDate = this.value; if (S.rows.length) calc(); });
  $("btnCalc").addEventListener("click", calc);
  $("btnPrint").addEventListener("click", function () { if (buildPrint()) window.print(); });
  $("btnExport").addEventListener("click", exportExcel);
  $("btnReset").addEventListener("click", reset);
})();
