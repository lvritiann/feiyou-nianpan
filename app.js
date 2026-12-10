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
    stockTime: "2026-12-10T00:00",  // 库存导出/盘点时点（用户可改）
    stockTimeTouched: false,        // 用户是否改过时点（改过才覆盖旧口径起止日）
    stockMode: false,               // true=系统实时库存快照口径
    stockInfo: null,                // {count,sumQty,sumSold,file}
    files: { open: [], flow: [], pur: [] },
    parsed: { opening: {}, flowRows: [], purRows: [], flowMaxDate: "" },
    rows: [],          // 计算结果
    sum: null,
    actual: {},        // 用户录入的实盘 {barcode:qty}
    openingEdit: {},   // 用户覆盖的期初 {barcode:qty}
    errFlag: {},       // 手工勾选为「有误差」的行 {barcode:true} → 打印标红
    onlineOpening: null, // 金山在线表同步来的期初 {站点:{条码:数量}}
    onlineMeta: null,    // {generatedAt, source}
    search: "",          // 明细模糊查找关键字（品名/条码/分类，空格分隔多词AND）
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
      var st = $("stockTime").value || S.stockTime || "";
      S.stockTime = st;
      if (st && S.stockTimeTouched) {
        var d = st.slice(0, 10);
        S.startDate = d; S.endDate = d;
        $("startDate").value = d; $("endDate").value = d;
      }

      // 1) 账面库存：优先「系统实时库存导出表」；无则回退旧口径（期初+购进−销售）
      var opening = {}, master = {}, openSrc = "未录入";
      var stockMode = false, stockInfo = null, siteHint = "";
      if (S.files.open.length) {
        var fileName = S.files.open[0].name;
        var autoSite = C.detectSiteFromFileName(fileName, sites);
        if (autoSite && autoSite !== S.site) {
          S.site = autoSite; $("site").value = autoSite; updateSiteInfo();
        } else if (!autoSite) {
          siteHint = "；文件名未含完整站名，已按当前下拉「" + S.site + "」解析，请确认";
        }
        var wb = await readWorkbook(S.files.open[0]);
        var best = null, bestN = 0;
        wb.SheetNames.forEach(function (n) {
          var parsed = C.parseSystemStockSheet(wb.Sheets[n], XLSX);
          if (parsed && parsed.count > bestN) { best = parsed; bestN = parsed.count; }
        });
        if (best) {
          opening = best.stock;
          master = best.skus;
          stockMode = true;
          stockInfo = {
            count: best.count, sumQty: best.sumQty, sumSold: best.sumSold,
            totalRows: best.totalRows || best.count, zeroSkipped: best.zeroSkipped || 0,
            file: fileName, time: st
          };
          openSrc = "系统实时库存 " + fileName + "（" + best.count + " SKU）";
        } else {
          var sheet = wb.SheetNames.find(function (n) { return n.indexOf(S.site) >= 0; });
          if (!sheet) sheet = wb.SheetNames.find(function (n) { return n !== "总表" && n !== "填表说明"; });
          if (sheet) {
            opening = C.parseOpeningSheet(wb.Sheets[sheet], XLSX, S.site);
            openSrc = "上传期初表 " + fileName;
          }
        }
      } else if (S.onlineOpening) {
        opening = Object.assign({}, S.onlineOpening[S.site] || {});
        openSrc = "金山在线表" + (S.onlineMeta && S.onlineMeta.generatedAt ? "（" + S.onlineMeta.generatedAt + "）" : "");
      }
      S.stockMode = stockMode; S.stockInfo = stockInfo; S.openSrc = openSrc;
      // 用户手工覆盖优先（键：站点|条码）
      Object.keys(S.openingEdit).forEach(function (k) {
        var p = k.indexOf("|");
        if (p > 0 && k.slice(0, p) === S.site) opening[k.slice(p + 1)] = S.openingEdit[k];
      });

      // 2) 流水（系统库存口径下仅做核对，不参与扣减）
      var flowSheets = [];
      for (var i = 0; i < S.files.flow.length; i++) {
        var wbf = await readWorkbook(S.files.flow[i]);
        wbf.SheetNames.forEach(function (n) { flowSheets.push(wbf.Sheets[n]); });
      }
      var flowRows = C.parseFlowSheets(flowSheets, XLSX, sites);
      var flowMax = C.maxDate(flowRows);
      var salesAll = C.dedupRC3(flowRows);
      var endDate = S.endDate || (stockMode && st ? st.slice(0, 10) : flowMax);
      var sales = stockMode ? [] : C.filterRange(salesAll, S.startDate, endDate).filter(function (x) { return x.site === S.site; });

      // 3) 购进（系统库存已含历史购进，默认不参与计算）
      var purSheets = [];
      for (var j = 0; j < S.files.pur.length; j++) {
        var wbp = await readWorkbook(S.files.pur[j]);
        wbp.SheetNames.forEach(function (n) { purSheets.push(wbp.Sheets[n]); });
      }
      var purRows = C.parsePurchaseSheets(purSheets, XLSX, sites);
      var purchase = stockMode ? [] : C.filterRange(purRows, S.startDate, endDate).filter(function (x) { return !x.site || x.site === S.site; });

      // 4) 主数据：系统库存表自带全量 SKU；否则用内置 30 站主数据
      if (!stockMode) {
        var skuArr = DATA.sku[S.site] || [];
        master = {};
        skuArr.forEach(function (x) { master[x[0]] = { cat: x[1], name: x[2], spec: x[3], cost: x[4] }; });
      }

      // 保存解析态
      S.parsed = { opening: opening, flowRows: flowRows, purRows: purRows, flowMaxDate: flowMax };
      S.endDate = endDate;
      $("endDate").value = endDate;

      // 5) 计算
      var actualForSite = {};
      Object.keys(S.actual).forEach(function (k) {
        var p = k.indexOf("|");
        if (p > 0 && k.slice(0, p) === S.site) actualForSite[k.slice(p + 1)] = S.actual[k];
      });
      S.rows = C.computeStock(master, opening, purchase, sales, actualForSite);
      if (stockMode) {
        // 系统快照口径：账面库存 = 系统实际库存量；系统累计售出仅展示，不再扣减
        S.rows.forEach(function (r) {
          var m = master[r.barcode] || {};
          r.sales = C.num(m.sold);
          r.theory = r.opening;
        });
      }
      // 盘点作业表：实盘栏默认带出账面数 → 默认「无误差」；现场不符勾选标红并改数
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
      if (stockMode) {
        status("盘点表已生成：" + S.site + " · 时点 " + (st || "未填") + " · 系统库存 " + stockInfo.count + " SKU / 合计 " + stockInfo.sumQty +
          (stockInfo.zeroSkipped ? " · 已剔除零库存 " + stockInfo.zeroSkipped + " 项" : "") +
          " · 账面库存即系统实际库存量（售出/购进已含，不重复扣减）" + siteHint + (errN ? " · 有误差 " + errN + " 项" : " · 默认无误差"), "ok");
      } else {
        status("盘点表已生成：SKU " + S.sum.sku + " · 期初来源 " + S.openSrc + " · 出表日 " + endDate + " · 流水原始 " + flowRows.length + " 行（去重后 " + salesAll.length + " 行）" + (errN ? " · 有误差 " + errN + " 项" : " · 默认无误差"), "ok");
      }
    } catch (err) {
      console.error(err);
      status("计算失败：" + err.message, "err");
    }
  }

  function renderSummary() {
    var s = S.sum;
    var items = S.stockMode ? [
      ["SKU 品项数", s.sku, ""],
      ["系统库存合计", s.opening, ""],
      ["系统售出(核对)", s.sales, ""],
      ["账面库存合计", s.theory, "hl"],
      ["实盘合计", s.actual, ""],
      ["数量差异合计", s.diff, "df"],
      ["差异金额合计(元)", s.diffAmt.toFixed(2), "df"]
    ] : [
      ["SKU 品项数", s.sku, ""],
      ["期初库存合计", s.opening, ""],
      ["购进合计", s.purchase, ""],
      ["销售合计", s.sales, ""],
      ["账面库存合计", s.theory, "hl"],
      ["实盘合计", s.actual, ""],
      ["数量差异合计", s.diff, "df"],
      ["差异金额合计(元)", s.diffAmt.toFixed(2), "df"]
    ];
    $("sumBox").innerHTML = items.map(function (x) {
      return '<div class="sum ' + x[2] + '"><div class="k">' + x[0] + '</div><div class="v">' + x[1] + '</div></div>';
    }).join("");
    $("cntBadge").textContent = S.sum.sku + " 个 SKU · 账面/实盘已录 " + s.actualFilled;
  }

  // 模糊查找：多关键字空格分隔，AND 匹配；字段＝品名/条码/分类/规格，大小写不敏感
  function filteredRows() {
    var terms = String(S.search || "").toLowerCase().split(/\s+/).filter(Boolean);
    if (!terms.length) return S.rows;
    return S.rows.filter(function (r) {
      var hay = [r.name, r.barcode, r.cat, r.spec].join(" ").toLowerCase();
      for (var i = 0; i < terms.length; i++) if (hay.indexOf(terms[i]) < 0) return false;
      return true;
    });
  }

  function renderTable() {
    var wrap = $("tblwrap");
    if (!S.rows.length) { wrap.innerHTML = '<div class="empty">无数据</div>'; $("nav").innerHTML = ""; updateSearchStat(0, 0); return; }
    var view = filteredRows();
    var total = view.length, pages = Math.max(1, Math.ceil(total / S.pageSize));
    if (S.page >= pages) S.page = pages - 1;
    var start = S.page * S.pageSize, slice = view.slice(start, start + S.pageSize);
    updateSearchStat(total, S.rows.length);
    var heads = S.stockMode
      ? ['误差','序号','分类','品名','条码','规格','成本','系统库存','售出(核对)','购进','账面库存','实盘','差异','差异金额','备注']
      : ['误差','序号','分类','品名','条码','规格','成本','期初','购进','销售','账面库存','实盘','差异','差异金额','备注'];
    var html = '<table><thead><tr>' +
      heads.map(function (h) { return '<th>' + h + '</th>'; }).join('') + '</tr></thead><tbody>';
    slice.forEach(function (r, i) {
      // 序号＝在全量表中的原始行号，搜索/分页都不改变，便于与打印表逐行对照
      var idx = S.rows.indexOf(r) + 1;
      var dcls = r.diff == null ? '' : (r.diff < 0 ? 'neg' : (r.diff > 0 ? 'pos' : ''));
      var err = !!S.errFlag[r.barcode] || (r.diff != null && r.diff !== 0);
      html += '<tr class="' + (err ? 'row-err' : '') + '">' +
        '<td class="errcell"><input type="checkbox" class="errflag" data-b="' + esc(r.barcode) + '" ' + (S.errFlag[r.barcode] ? 'checked' : '') + ' title="勾选＝本行有误差，打印时标红"></td>' +
        '<td>' + idx + '</td>' +
        '<td class="txt">' + hl(r.cat) + '</td>' +
        '<td class="txt">' + hl(r.name) + '</td>' +
        '<td>' + hl(r.barcode) + '</td>' +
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

  // 命中关键字高亮：先按关键字切段，未命中段 esc，命中段包 <mark>（安全不注入）
  function hl(s) {
    var text = String(s == null ? "" : s);
    var terms = String(S.search || "").toLowerCase().split(/\s+/).filter(Boolean);
    if (!terms.length || !text) return esc(text);
    var low = text.toLowerCase(), ranges = [];
    terms.forEach(function (t) {
      var from = 0, p;
      while ((p = low.indexOf(t, from)) >= 0) { ranges.push([p, p + t.length]); from = p + t.length; }
    });
    if (!ranges.length) return esc(text);
    ranges.sort(function (a, b) { return a[0] - b[0] || a[1] - b[1]; });
    var merged = [];
    ranges.forEach(function (m) {
      var last = merged[merged.length - 1];
      if (last && m[0] <= last[1]) last[1] = Math.max(last[1], m[1]);
      else merged.push([m[0], m[1]]);
    });
    var out = "", at = 0;
    merged.forEach(function (m) {
      out += esc(text.slice(at, m[0])) + '<mark>' + esc(text.slice(m[0], m[1])) + '</mark>';
      at = m[1];
    });
    return out + esc(text.slice(at));
  }

  function updateSearchStat(shown, total) {
    var el = $("searchStat");
    if (!el) return;
    if (!String(S.search || "").trim()) {
      el.textContent = "共 " + total + " 条";
      el.className = "search-stat";
    } else {
      el.textContent = "命中 " + shown + " / " + total + " 条";
      el.className = "search-stat hit";
    }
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
    if (!S.rows.length) { status("请先生成盘点表", "err"); return false; }
    $("printArea").innerHTML = window.PDTemplate.buildPrintHTML(tplCtx());
    return true;
  }

  // ---------- 导出 Excel（v5 模板样式）----------
  function exportExcel() {
    if (!S.rows.length) { status("请先生成盘点表", "err"); return; }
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
    S.stockMode = false; S.stockInfo = null; S.openSrc = "未录入"; S.search = "";
    if ($("skuSearch")) $("skuSearch").value = "";
    renderFileList("open"); renderFileList("flow"); renderFileList("pur");
    $("endDate").value = ""; $("sumBox").innerHTML = "";
    $("cntBadge").textContent = "尚未计算";
    $("tblwrap").innerHTML = '<div class="empty">上传数据并点击「生成盘点表」后显示</div>';
    $("nav").innerHTML = "";
    updateSearchStat(0, 0);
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
  $("stockTime").addEventListener("change", function () {
    S.stockTime = this.value; S.stockTimeTouched = true; if (S.rows.length) calc();
  });
  $("startDate").addEventListener("change", function () { S.startDate = this.value; if (S.rows.length) calc(); });
  $("endDate").addEventListener("change", function () { S.endDate = this.value; if (S.rows.length) calc(); });
  $("btnCalc").addEventListener("click", calc);
  // 明细模糊查找：只过滤屏幕显示，不动 S.rows，打印/导出仍为全量
  $("skuSearch").addEventListener("input", function () {
    S.search = this.value; S.page = 0;
    if (S.rows.length) renderTable(); else updateSearchStat(0, 0);
  });
  $("btnSearchClear").addEventListener("click", function () {
    S.search = ""; $("skuSearch").value = ""; S.page = 0;
    if (S.rows.length) renderTable(); else updateSearchStat(0, 0);
    $("skuSearch").focus();
  });
  $("btnPrint").addEventListener("click", function () { if (buildPrint()) window.print(); });
  $("btnExport").addEventListener("click", exportExcel);
  $("btnReset").addEventListener("click", reset);
})();
